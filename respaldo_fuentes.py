#!/usr/bin/env python3
"""Respaldo de fuentes de licitaciones, MODO PRUEBA (solo lectura).

Busca licitaciones por vías independientes del feed de sindicación de perfiles de PLACSP (buscador web de PLACSP,
portal de la Junta de Andalucía y API de TED), las compara con lo que ya tiene el monitor y escribe un informe de
las que cumplen los filtros y NO están recogidas. No modifica históricos, filtros ni ningún otro archivo del
repositorio: el único resultado es el informe (stdout y GITHUB_STEP_SUMMARY, más --salida si se indica).

Uso:  python respaldo_fuentes.py --dias 14 [--max-fichas 300] [--control control_recuperacion.json] [--salida informe.md]
"""
import argparse
import html
import json
import os
import re
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone

from placsp_buscador import BASE, Buscador, UA

JUNTA_URL = ("https://www.juntadeandalucia.es/haciendayadministracionpublica/apl/pdc-front-publico/elastic/"
             "sirec_pdc_expedientes_details/_search")
TED_URL = "https://api.ted.europa.eu/v3/notices/search"

PROVINCIAS_AND = {"almeria", "cadiz", "cordoba", "granada", "huelva", "jaen", "malaga", "sevilla", "andalucia"}
REGIONES = {"ES61": PROVINCIAS_AND, "ES617": {"malaga"},
            "ES6": PROVINCIAS_AND | {"murcia", "region de murcia", "ceuta", "melilla"},
            "ES3": {"madrid", "comunidad de madrid"}}
PROCEDIMIENTOS = {"abierto": "1", "abierto simplificado": "9", "abierto simplificado abreviado": "9",
                  "restringido": "2", "negociado sin publicidad": "3", "negociado con publicidad": "4",
                  "dialogo competitivo": "5", "contrato menor": "6", "basado en acuerdo marco": "7",
                  "concurso de proyectos": "8", "licitacion con negociacion": "10",
                  "asociacion para la innovacion": "11", "basado en sistema dinamico de adquisicion": "13",
                  "sistema dinamico de adquisicion": "14", "normas internas": "100", "otros": "999"}
TIPOS = {"servicios": "2", "obras": "3", "suministros": "1"}


T_INICIO = time.time()
MAX_SEGUNDOS = 35 * 60


def norm(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]", "", s)


def palabras(s):
    s = unicodedata.normalize("NFKD", s or "").encode("ascii", "ignore").decode().lower()
    return {w for w in re.findall(r"[a-z]{4,}", s)} - {"ayuntamiento", "alcaldia", "presidencia", "junta", "gobierno",
                                                       "local", "consejo", "pleno", "delegada", "direccion"}


def idevl_de(url):
    m = re.search(r"idEvl=([^&'\"]+)", url or "")
    return urllib.parse.unquote(m.group(1)) if m else None


def numero(s):
    s = re.sub(r"[^\d,.]", "", s or "")
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def texto_ted(campo):
    """Los campos de texto de TED son {idioma: texto o [textos]}; se prefiere el español."""
    if not isinstance(campo, dict):
        return str(campo or "")
    for idioma in ("spa", "cat", "eus", "glg", "eng"):
        v = campo.get(idioma)
        if v:
            return v if isinstance(v, str) else " ".join(str(x) for x in v)
    v = next(iter(campo.values()), "")
    return v if isinstance(v, str) else " ".join(str(x) for x in v)


def post_json(url, cuerpo, intentos=3):
    for i in range(intentos):
        try:
            req = urllib.request.Request(url, data=json.dumps(cuerpo).encode(), headers={
                "Content-Type": "application/json", "Accept": "application/json", "User-Agent": UA})
            with urllib.request.urlopen(req, timeout=120) as r:
                return json.loads(r.read().decode("utf-8", "replace"))
        except Exception:
            if i == intentos - 1:
                raise
            time.sleep(3 * (i + 1))


# ---------------------------------------------------------------- estado del monitor
class Monitor:
    """Lo que ya tiene el monitor: filtros y licitaciones guardadas (de la copia del repositorio)."""

    def __init__(self, raiz):
        with open(os.path.join(raiz, "filtros.json"), encoding="utf-8") as f:
            manifiesto = json.load(f)["filtros"]
        self.cfg, self.ids_evl, self.por_exp, self.por_plazo = {}, set(), {}, {}
        for fi in manifiesto:
            carpeta = os.path.join(raiz, fi["carpeta"])
            try:
                with open(os.path.join(carpeta, "config.json"), encoding="utf-8") as f:
                    self.cfg[fi["id"]] = json.load(f)
                with open(os.path.join(carpeta, "historico.json"), encoding="utf-8") as f:
                    historico = json.load(f)
            except FileNotFoundError:
                continue
            for h in historico:
                if h.get("fecha_limite"):
                    self.por_plazo.setdefault(str(h["fecha_limite"])[:10], []).append(palabras(h.get("organo")))
                e = idevl_de(h.get("link"))
                if e:
                    self.ids_evl.add(e)
                for k in (h.get("folder_id"), h.get("clave_unica")):
                    if k:
                        self.por_exp.setdefault(norm(k), []).append(palabras(h.get("organo")))
        self.ultima_lectura = None
        try:
            with open(os.path.join(raiz, "filtros", "1", "ultima_lectura.json"), encoding="utf-8") as f:
                self.ultima_lectura = json.load(f).get("fecha_hora")
        except (OSError, ValueError):
            pass
        self.cpv_todos = {c for cfg in self.cfg.values() for c in (cfg.get("cpv_permitidos") or [])}

    def esta(self, idevl=None, expediente=None, organo=None):
        if idevl and idevl in self.ids_evl:
            return True
        k = norm(expediente)
        if k and k in self.por_exp:
            o = palabras(organo)
            if not o:       # sin órgano (Junta): los expedientes CONTR son únicos, basta el número
                return True
            return any((o & x) or not x for x in self.por_exp[k])
        return False

    def coincide_ted(self, comprador, plazos):
        """Un aviso de TED no trae el número de expediente de PLACSP: se da por conocido si el monitor tiene una
        licitación con el mismo plazo y algún término del órgano en común (aproximado)."""
        o = palabras(comprador)
        for p in plazos:
            for x in self.por_plazo.get(str(p)[:10], []):
                if o & x:
                    return True
        return False

    def plan_cpv(self):
        """CPV a consultar en el buscador (la búsqueda es jerárquica: un código incluye los de debajo). Se agrupa por
        las tres primeras cifras; los códigos de división (p. ej. 90000000) se omiten por demasiado amplios, salvo
        71000000, que es el sector principal."""
        codigos = set()
        for c in self.cpv_todos:
            if c.endswith("00000") and not c.endswith("000000"):
                codigos.add(c)
            elif c.endswith("000000"):
                if c.startswith("71"):
                    codigos.add(c)
            else:
                codigos.add(c[:3] + "00000")
        # si está el 71000000, cubre todos los 71xxxxxx
        if "71000000" in codigos:
            codigos = {c for c in codigos if not c.startswith("71")} | {"71000000"}
        return sorted(codigos, key=lambda c: (c != "71000000", c))

    def evaluar(self, cpvs, lugar_norm, tipo, valor, procedimiento):
        """Devuelve los ids de filtro que cumple, y los que cumpliría si se ignora el procedimiento."""
        ok, ok_sin_proc = [], []
        for fid, c in self.cfg.items():
            prefijo = c.get("nuts_prefix") or ""
            region = (not prefijo) or (prefijo in REGIONES and bool(REGIONES[prefijo] & lugar_norm))
            cpv = bool(set(cpvs) & set(c.get("cpv_permitidos") or [])) if c.get("cpv_permitidos") else True
            tip = (not c.get("tipos_contrato_permitidos")) or tipo in c["tipos_contrato_permitidos"]
            imp = True
            if valor:
                if c.get("importe_min") is not None and valor < c["importe_min"]:
                    imp = False
                if c.get("importe_max") is not None and valor > c["importe_max"]:
                    imp = False
            proc = (procedimiento is None or not c.get("procedimientos_permitidos")
                    or procedimiento in c["procedimientos_permitidos"])
            if region and cpv and tip and imp:
                ok_sin_proc.append(fid)
                if proc:
                    ok.append(fid)
        return ok, ok_sin_proc


# ---------------------------------------------------------------- ficha de PLACSP
def leer_ficha(idevl):
    url = f"{BASE}/wps/poc?uri=deeplink:detalle_licitacion&idEvl={urllib.parse.quote(idevl, safe='')}"
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Language": "es-ES,es;q=0.9",
                                               "Referer": BASE + "/"})
    with urllib.request.urlopen(req, timeout=90) as r:
        t = r.read().decode("utf-8", "replace")
    campos = {}
    for m in re.finditer(r'<span id="[^"]*:(text_[A-Za-z0-9_]+)"[^>]*>(.*?)</span>', t, re.S):
        campos[m.group(1)] = re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", m.group(2)))).strip()
    if "text_Expediente" not in campos:
        return None
    lugar = campos.get("text_LugarEjecucion", "")
    lugar_norm = {re.sub(r"[^a-z ]", "", unicodedata.normalize("NFKD", p).encode("ascii", "ignore").decode().lower()).strip()
                  for p in re.split(r" - |,", lugar)}
    proc_txt = re.sub(r"[^a-z ]", "", unicodedata.normalize("NFKD", campos.get("text_Procedimiento", "")).encode(
        "ascii", "ignore").decode().lower()).strip()
    return {
        "expediente": campos.get("text_Expediente"), "organo": campos.get("text_OC_con"),
        "objeto": campos.get("text_ObjetoContrato", ""), "estado": campos.get("text_Estado"),
        "tipo": TIPOS.get(campos.get("text_TipoContrato", "").lower(), "?"),
        "cpvs": re.findall(r"\b(\d{8})-", campos.get("text_CPV", "")),
        "lugar": lugar, "lugar_norm": lugar_norm,
        "procedimiento_txt": campos.get("text_Procedimiento", ""), "procedimiento": PROCEDIMIENTOS.get(proc_txt, "?"),
        "valor": numero(campos.get("text_ValorContrato")), "presupuesto": numero(campos.get("text_Presupuesto")),
        "plazo": campos.get("text_FechaPresentacionOfertaConHora", ""), "url": url,
    }


# ---------------------------------------------------------------- fuentes
def fuente_buscador(mon, dias, max_fichas, log):
    hoy = datetime.now()
    desde, hasta = (hoy - timedelta(days=dias)).strftime("%d-%m-%Y"), hoy.strftime("%d-%m-%Y")
    plan = mon.plan_cpv()
    log(f"Buscador PLACSP: ventana {desde} a {hasta}; consultas por CPV: {plan}")
    vistas, filas_total = {}, 0
    t0 = time.time()
    for cpv in plan:
        if time.time() - T_INICIO > MAX_SEGUNDOS:
            log(f"  tiempo máximo alcanzado: se omiten las consultas restantes desde {cpv}")
            break
        b = Buscador()
        try:
            b.abrir_formulario()
            b.anyadir_cpv(cpv)
            b.buscar(desde, hasta, "PUB")
            n = 0
            for _ in range(60):
                if time.time() - T_INICIO > MAX_SEGUNDOS:
                    log("  tiempo máximo alcanzado dentro de una consulta")
                    break
                for f in b.resultados_pagina():
                    if f["idEvl"] and f["idEvl"] not in vistas:
                        vistas[f["idEvl"]] = dict(f, cpv_consulta=cpv)
                    n += 1
                if not b.siguiente():
                    break
            filas_total += n
            log(f"  CPV {cpv}: {n} filas ({round(time.time() - t0)} s acumulados)")
        except Exception as e:
            log(f"  CPV {cpv}: FALLO {type(e).__name__}: {str(e)[:100]}")
    nuevas = {k: v for k, v in vistas.items() if not mon.esta(k)}
    log(f"  {len(vistas)} licitaciones distintas; {len(nuevas)} cuyo enlace no está en el monitor")
    # descartes baratos antes de leer la ficha: solo servicios y obras (los filtros usan tipos 2 y 3)
    pendientes = [(k, v) for k, v in nuevas.items() if v["tipo"].split()[0].lower() in ("servicios", "obras")]
    log(f"  {len(pendientes)} de ellas son de servicios u obras; se leerán hasta {max_fichas} fichas")
    candidatas, leidas = [], 0
    for k, v in pendientes[:max_fichas]:
        if time.time() - T_INICIO > MAX_SEGUNDOS + 600:
            log("  tiempo máximo alcanzado: se dejan sin leer las fichas restantes")
            break
        try:
            fi = leer_ficha(k)
        except Exception as e:
            log(f"    ficha {v['expediente_texto'][:25]}: FALLO {type(e).__name__}")
            continue
        leidas += 1
        time.sleep(0.3)
        if not fi:
            continue
        if mon.esta(None, fi["expediente"], fi["organo"]):    # ya estaba con otro enlace (p. ej. clave propia)
            continue
        ok, ok_sp = mon.evaluar(fi["cpvs"], fi["lugar_norm"], fi["tipo"], fi["valor"], fi["procedimiento"])
        candidatas.append(dict(fi, idEvl=k, filtros=ok, filtros_sin_procedimiento=ok_sp, fuente="buscador"))
    return {"vistas": set(vistas), "nuevas": len(nuevas), "leidas": leidas, "candidatas": candidatas,
            "sin_leer": max(0, len(pendientes) - max_fichas)}


def fuente_junta(mon, log):
    docs, total, pagina = [], None, 40
    while total is None or len(docs) < total:
        d = post_json(JUNTA_URL, {"from": len(docs), "size": pagina, "track_total_hits": True,
                                  "sort": [{"fechaPublicacion": "desc"}], "query": {"match": {"estado.codigo": "PUB"}}})
        total = d["hits"]["total"]["value"]
        lote = [dict(h["_source"], _id=h["_id"]) for h in d["hits"]["hits"]]
        if not lote:
            break
        docs.extend(lote)
    docs = list({x["_id"]: x for x in docs}.values())
    log(f"Junta: {len(docs)} documentos abiertos (PUB)")
    prov = {"04": "almeria", "11": "cadiz", "14": "cordoba", "18": "granada", "21": "huelva", "23": "jaen", "29": "malaga",
            "41": "sevilla"}
    candidatas = []
    for x in docs:
        cpvs = [str(c.get("codigo", ""))[:8] for c in (x.get("codigosCpv") or [])]
        lugar = {prov.get(str(p.get("codigo")), "") for p in (x.get("provinciasEjecucion") or [])} | {"andalucia"}
        tipo_txt = norm(str((x.get("tipoContrato") or {}).get("nombre", x.get("tipoContrato"))))
        tipo = "2" if "servicio" in tipo_txt else "3" if "obra" in tipo_txt else "1" if "suministro" in tipo_txt else "?"
        valor = x.get("valorEstimado") or x.get("importeLicitacion")
        valor = float(valor) if isinstance(valor, (int, float)) else numero(str(valor))
        ok, ok_sp = mon.evaluar(cpvs, lugar, tipo, valor, None)
        if not ok_sp:
            continue
        exp = x.get("numeroExpediente") or ""
        if mon.esta(None, exp, ""):
            continue
        candidatas.append({"expediente": exp, "organo": (x.get("perfilContratante") or {}).get("descripcion", ""),
                           "objeto": x.get("titulo", ""), "valor": valor, "plazo": str(x.get("fechaLimitePresentacion", "")),
                           "filtros": ok, "filtros_sin_procedimiento": ok_sp, "fuente": "junta", "idEvl": None,
                           "publicado": str(x.get("fechaPublicacion", ""))[:10],
                           "url": x.get("enlaceLicitacionElectronica") or "", "cpvs": cpvs, "lugar": "Andalucía",
                           "procedimiento_txt": str((x.get("procedimiento") or {}).get("nombre", ""))})
    log(f"  Junta: {len(candidatas)} cumplen filtros (sin contar procedimiento) y no están en el monitor")
    return {"candidatas": candidatas, "total": len(docs)}


def fuente_ted(mon, dias, log):
    desde = (datetime.now() - timedelta(days=dias)).strftime("%Y%m%d")
    q = ("(place-of-performance=ES6* OR place-of-performance=ES3*) AND "
         "(classification-cpv=71* OR classification-cpv=90* OR classification-cpv=73* OR classification-cpv=77* OR "
         f"classification-cpv=79*) AND publication-date>={desde}")
    avisos, pag = [], 1
    while pag <= 10:
        d = post_json(TED_URL, {"query": q, "limit": 100, "page": pag, "fields": [
            "publication-number", "buyer-name", "notice-title", "publication-date", "classification-cpv",
            "deadline-receipt-tender-date-lot", "place-of-performance"]})
        lote = d.get("notices", [])
        avisos.extend(lote)
        if len(lote) < 100:
            break
        pag += 1
    log(f"TED: {len(avisos)} avisos en el sur de España/Madrid con CPV 71/90/73/77/79 desde {desde}")
    candidatas, conocidas = [], 0
    for n in avisos:
        cpvs = sorted({str(c)[:8] for c in (n.get("classification-cpv") or [])})
        lugares = n.get("place-of-performance") or []
        lugar = set()
        for p in lugares:
            p = str(p)
            if p.startswith("ES61"):
                lugar |= {"andalucia"} | ({"malaga"} if p.startswith("ES617") else set())
            elif p.startswith("ES62") or p.startswith("ES63") or p.startswith("ES64"):
                lugar |= {"murcia", "ceuta", "melilla"}
            elif p.startswith("ES3"):
                lugar |= {"madrid"}
        ok, ok_sp = mon.evaluar(cpvs, lugar, "2", None, None)
        if not ok_sp:
            continue
        comprador = texto_ted(n.get("buyer-name"))
        if mon.coincide_ted(comprador, n.get("deadline-receipt-tender-date-lot") or []):
            conocidas += 1
            continue
        titulo = texto_ted(n.get("notice-title"))
        candidatas.append({"expediente": n["publication-number"], "organo": comprador, "objeto": titulo, "valor": None,
                           "plazo": ", ".join(n.get("deadline-receipt-tender-date-lot") or []), "filtros": ok,
                           "filtros_sin_procedimiento": ok_sp, "fuente": "ted", "idEvl": None, "cpvs": cpvs,
                           "publicado": str(n.get("publication-date", ""))[:10],
                           "url": f"https://ted.europa.eu/es/notice/-/detail/{n['publication-number']}",
                           "lugar": ",".join(str(x) for x in lugares), "procedimiento_txt": "(TED)"})
    log(f"  TED: {len(candidatas)} cumplen CPV y región de algún filtro y no coinciden con nada del monitor "
        f"({conocidas} coinciden por plazo y órgano; comparación aproximada)")
    return {"candidatas": candidatas, "total": len(avisos), "conocidas": conocidas}


# ---------------------------------------------------------------- informe
def fila_md(c):
    obj = (c.get("objeto") or "")[:90].replace("|", "/")
    imp = f"{c['valor']:,.0f}".replace(",", ".") if c.get("valor") else ""
    f = ",".join(c["filtros"]) or "(solo si se ignora el procedimiento: " + ",".join(c["filtros_sin_procedimiento"]) + ")"
    return (f"| {c['fuente']} | {c['expediente']} | {(c.get('organo') or '')[:45]} | {obj} | {imp} | "
            f"{c.get('publicado', '')} | {c.get('plazo', '')[:16]} | {f} | {c.get('procedimiento_txt', '')} | {c.get('url', '')} |")


def construir_informe(args, mon, res, control):
    L = [f"# Respaldo de fuentes, modo prueba ({datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')})", "",
         f"Ventana: {args.dias} días. Solo lectura: no se ha modificado ningún archivo.",
         f"Última lectura del monitor: {mon.ultima_lectura or 'desconocida'}. Lo publicado después aún no ha podido "
         "recogerlo el monitor: no es un fallo.", ""]
    b = res.get("buscador")
    if b:
        L += ["## Buscador de PLACSP", f"- Licitaciones distintas vistas: {len(b['vistas'])}",
              f"- No presentes en el monitor: {b['nuevas']}",
              f"- Fichas leídas: {b['leidas']} (pendientes por el tope: {b['sin_leer']})",
              f"- De las leídas, cumplen algún filtro: {sum(1 for c in b['candidatas'] if c['filtros'])}", ""]
    if res.get("junta"):
        L += ["## Portal de la Junta", f"- Documentos abiertos: {res['junta']['total']}",
              f"- Cumplen filtros y no están en el monitor: {len(res['junta']['candidatas'])}", ""]
    if res.get("ted"):
        L += ["## TED", f"- Avisos revisados: {res['ted']['total']}",
              f"- Ya en el monitor (coinciden por plazo y órgano, aproximado): {res['ted']['conocidas']}",
              f"- Cumplen CPV y región y no coinciden con nada: {len(res['ted']['candidatas'])}", ""]
    todas = [c for k in ("buscador", "junta", "ted") if res.get(k) for c in res[k]["candidatas"]]
    cumplen = [c for c in todas if c["filtros"]]
    L += ["## Candidatas que cumplen filtros y no están en el monitor", "",
          "| Fuente | Expediente | Órgano | Objeto | Valor est. (€) | Publicada | Plazo | Filtros | Procedimiento | Enlace |",
          "|---|---|---|---|---|---|---|---|---|---|"]
    L += [fila_md(c) for c in sorted(cumplen, key=lambda c: (c["fuente"], c["expediente"]))]
    if not cumplen:
        L.append("| (ninguna) | | | | | | | | | |")
    dudosas = [c for c in todas if not c["filtros"] and c["filtros_sin_procedimiento"]]
    if dudosas:
        L += ["", "## Cumplirían los filtros si se ignora el procedimiento (revisar)", "",
              "| Fuente | Expediente | Órgano | Objeto | Valor est. (€) | Publicada | Plazo | Filtros | Procedimiento | Enlace |",
              "|---|---|---|---|---|---|---|---|---|---|"] + [fila_md(c) for c in dudosas[:80]]
    if control:
        vistas = res.get("buscador", {}).get("vistas", set())
        cand_exp = {norm(c["expediente"]) for c in todas}
        L += ["", "## Control: las 18 licitaciones que el monitor no recogió", "",
              "Se lee la ficha de cada una y se aplican los filtros del monitor con sus datos reales; así se ve cuáles "
              "debería haber recogido de verdad (el cruce inicial usaba la clasificación de un tercero).", "",
              "| Expediente | Órgano | Publicada | Procedimiento | Tipo / lugar según la ficha | Filtros que cumple | Resultado |",
              "|---|---|---|---|---|---|---|"]
        hallado = reales = reales_halladas = 0
        for c in control:
            r = None
            if c.get("idEvl") and c["idEvl"] in vistas:
                r = "vista en el buscador"
            elif norm(c["expediente"]) in cand_exp:
                r = "encontrada como candidata (Junta/TED)"
            elif c.get("url_ted"):
                r = "solo TED: no comparable por número de aviso"
            else:
                r = "NO encontrada"
            filtros, detalle = "", ""
            if c.get("idEvl"):
                try:
                    fi = leer_ficha(c["idEvl"])
                    if fi:
                        ok, _ = mon.evaluar(fi["cpvs"], fi["lugar_norm"], fi["tipo"], fi["valor"], fi["procedimiento"])
                        filtros = ",".join(ok) or "ninguno"
                        detalle = f"tipo {fi['tipo']}, {fi['lugar'][:40]}"
                        reales += bool(ok)
                        reales_halladas += bool(ok) and r.startswith(("vista", "encontrada"))
                except Exception:
                    detalle = "(ficha no disponible)"
            hallado += r.startswith(("vista", "encontrada"))
            L.append(f"| {c['expediente']} | {c['organo'][:45]} | {c.get('publicacion')} | {c.get('forma')} | "
                     f"{detalle} | {filtros} | {r} |")
        L += ["", f"**Vistas por estas vías: {hallado} de {len(control)}. De las que cumplen filtros según su ficha "
              f"({reales}), se ven {reales_halladas}.**"]
    return "\n".join(L) + "\n"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dias", type=int, default=14)
    ap.add_argument("--max-fichas", type=int, default=300)
    ap.add_argument("--raiz", default=".")
    ap.add_argument("--control", default="")
    ap.add_argument("--salida", default="")
    ap.add_argument("--fuentes", default="buscador,junta,ted")
    ap.add_argument("--max-minutos", type=int, default=35)
    args = ap.parse_args()
    global MAX_SEGUNDOS
    MAX_SEGUNDOS = args.max_minutos * 60

    def log(m):
        print(m, flush=True)

    mon = Monitor(args.raiz)
    log(f"Monitor: {len(mon.cfg)} filtros, {len(mon.ids_evl)} enlaces conocidos, {len(mon.cpv_todos)} CPV en total")
    res = {}
    for nombre, fn in (("junta", lambda: fuente_junta(mon, log)), ("ted", lambda: fuente_ted(mon, args.dias, log)),
                       ("buscador", lambda: fuente_buscador(mon, args.dias, args.max_fichas, log))):
        if nombre in args.fuentes.split(","):
            try:
                res[nombre] = fn()
            except Exception as e:
                log(f"{nombre}: FALLO {type(e).__name__}: {str(e)[:200]}")
    control = json.load(open(args.control, encoding="utf-8")) if args.control and os.path.exists(args.control) else []
    informe = construir_informe(args, mon, res, control)
    if args.salida:
        with open(args.salida, "w", encoding="utf-8") as f:
            f.write(informe)
    resumen = os.environ.get("GITHUB_STEP_SUMMARY")
    if resumen:
        with open(resumen, "a", encoding="utf-8") as f:
            f.write(informe[:900000])
    print("\n" + informe)


if __name__ == "__main__":
    main()
