#!/usr/bin/env python3
"""Diagnóstico de fuentes de licitaciones desde GitHub Actions (solo lectura).

Comprueba, desde el runner, si responden las fuentes que se estudian como respaldo del feed de perfiles de
PLACSP: API del portal de la Junta de Andalucía, API de TED (UE), ficha de PLACSP por enlace directo, portal del
buscador de PLACSP y el propio feed de perfiles (para ver hasta qué fecha llega).

No escribe en el repositorio ni toca históricos o filtros. Deja una tabla en el resumen de la ejecución
(GITHUB_STEP_SUMMARY) y en el log. Termina siempre con código 0: es un diagnóstico, no un control.
"""
import http.cookiejar
import json
import os
import re
import time
import urllib.error
import urllib.request
from datetime import datetime, timedelta, timezone

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/124.0.0.0 Safari/537.36")
TIMEOUT = 90

JUNTA_URL = ("https://www.juntadeandalucia.es/haciendayadministracionpublica/apl/pdc-front-publico/elastic/"
             "sirec_pdc_expedientes_details/_search")
TED_URL = "https://api.ted.europa.eu/v3/notices/search"
PLACSP = "https://contrataciondelestado.es"
# Ficha pública de ejemplo (contrato menor de Benaoján, 329-2026) y portal del buscador de licitaciones
FICHA_URL = (PLACSP + "/wps/poc?uri=deeplink:detalle_licitacion&idEvl=2CENVgnRMpH%2Fa9DgO%2BoYKQ%3D%3D")
BUSCADOR_URL = PLACSP + "/wps/portal/plataforma/buscadores/licitaciones"
FEED_PERFILES = PLACSP + "/sindicacion/sindicacion_643/licitacionesPerfilesContratanteCompleto3.atom"

hoy = datetime.now(timezone.utc)
hace7 = (hoy - timedelta(days=7))


def abrir(req, jar=None):
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar)) if jar is not None \
        else urllib.request.build_opener()
    return opener.open(req, timeout=TIMEOUT)


def post_json(url, cuerpo):
    req = urllib.request.Request(url, data=json.dumps(cuerpo).encode(), headers={
        "Content-Type": "application/json", "Accept": "application/json", "User-Agent": UA})
    with abrir(req) as r:
        return r.status, json.loads(r.read().decode("utf-8", "replace"))


def get_texto(url, max_bytes=None):
    jar = http.cookiejar.CookieJar()
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Language": "es-ES,es;q=0.9",
                                               "Referer": PLACSP + "/"})
    with abrir(req, jar) as r:
        datos = r.read(max_bytes) if max_bytes else r.read()
        return r.status, r.geturl(), datos.decode("utf-8", "replace")


def sonda_junta_abiertos():
    """El servicio ignora los filtros de rango y prefijo (devuelve todo el índice), pero respeta 'match' sobre
    el estado. Los expedientes abiertos (PUB) son unos cientos: se piden todos y se filtra aquí por CPV y fecha."""
    estado, d = post_json(JUNTA_URL, {
        "size": 500, "track_total_hits": True, "sort": [{"fechaPublicacion": "desc"}],
        "query": {"match": {"estado.codigo": "PUB"}},
        "_source": ["numeroExpediente", "fechaPublicacion", "codigosCpv", "lugarEjecucion"]})
    total = d["hits"]["total"]["value"]
    docs = [h["_source"] for h in d["hits"]["hits"]]
    con71 = [x for x in docs if any(str(c.get("codigo", "")).startswith("71") for c in (x.get("codigosCpv") or []))]
    limite = hace7.strftime("%Y-%m-%d")
    recientes = [x for x in docs if str(x.get("fechaPublicacion", ""))[:10] >= limite]
    ult = docs[0].get("fechaPublicacion") if docs else None
    ok = estado == 200 and 0 < total and len(docs) == total
    return ok, (f"{total} expedientes abiertos (PUB), {len(docs)} descargados; {len(con71)} con algún CPV 71*; "
                f"{len(recientes)} publicados/actualizados en 7 días; el más reciente: {ult}")


def sonda_ted():
    estado, d = post_json(TED_URL, {
        "query": (f"place-of-performance=ES61* AND classification-cpv=71* AND "
                  f"publication-date>={hace7.strftime('%Y%m%d')}"),
        "fields": ["publication-number", "buyer-name", "publication-date"], "limit": 5, "page": 1})
    total = d.get("totalNoticeCount")
    nums = [n.get("publication-number") for n in d.get("notices", [])][:3]
    return estado == 200, f"{total} avisos en Andalucía con CPV 71* en 7 días; ejemplos: {nums}"


def sonda_ficha():
    estado, url, html = get_texto(FICHA_URL)
    ok = estado == 200 and "329-2026" in html
    docs = html.count("GetDocumentByIdServlet")
    return ok, f"HTTP {estado}, {len(html)//1024} KB, expediente 329-2026 {'presente' if ok else 'AUSENTE'}, {docs} enlaces de descarga"


def sonda_buscador():
    estado, url, html = get_texto(BUSCADOR_URL)
    marcas = {"Buscadores": "Buscadores" in html, "Licitaciones": "Licitaciones" in html,
              "ViewState": "ViewState" in html, "captcha": bool(re.search(r"captcha|recaptcha", html, re.I))}
    ok = estado == 200 and marcas["Licitaciones"] and not marcas["captcha"]
    return ok, f"HTTP {estado}, {len(html)//1024} KB, marcas: {marcas}"


def sonda_feed_perfiles():
    estado, url, txt = get_texto(FEED_PERFILES, max_bytes=60000)
    ups = re.findall(r"<updated>([^<]+)</updated>", txt)
    return estado == 200 and bool(ups), f"HTTP {estado}, entrada más reciente del feed: {ups[1] if len(ups) > 1 else ups[:1]}"


SONDAS = [
    ("Junta: expedientes abiertos (PUB)", sonda_junta_abiertos),
    ("TED: Andalucía + CPV 71* (7 días)", sonda_ted),
    ("PLACSP: ficha por enlace directo", sonda_ficha),
    ("PLACSP: portal del buscador", sonda_buscador),
    ("PLACSP: feed de perfiles (referencia)", sonda_feed_perfiles),
]


def main():
    filas = []
    for nombre, fn in SONDAS:
        t0 = time.time()
        try:
            ok, detalle = fn()
        except urllib.error.HTTPError as e:
            ok, detalle = False, f"HTTP {e.code} {e.reason}"
        except Exception as e:  # diagnóstico: cualquier fallo se anota y se sigue
            ok, detalle = False, f"{type(e).__name__}: {str(e)[:160]}"
        seg = round(time.time() - t0, 1)
        filas.append((nombre, "OK" if ok else "FALLA", seg, detalle))
        print(f"[{'OK' if ok else 'FALLA'}] {nombre} ({seg} s): {detalle}", flush=True)

    resumen = os.environ.get("GITHUB_STEP_SUMMARY")
    if resumen:
        with open(resumen, "a", encoding="utf-8") as f:
            f.write(f"## Diagnóstico de fuentes ({hoy.strftime('%Y-%m-%d %H:%M UTC')})\n\n")
            f.write("| Fuente | Resultado | Tiempo (s) | Detalle |\n|---|---|---|---|\n")
            for nombre, res, seg, detalle in filas:
                f.write(f"| {nombre} | {res} | {seg} | {detalle.replace('|', '/')} |\n")
            f.write("\nSolo lectura: no se ha modificado ningún archivo del repositorio.\n")


if __name__ == "__main__":
    main()
