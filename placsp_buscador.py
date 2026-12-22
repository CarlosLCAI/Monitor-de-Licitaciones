"""Cliente HTTP del buscador de licitaciones de PLACSP (sin navegador).

El buscador es una aplicación JSF (MyFaces): cada clic es un POST del formulario con el estado de la vista. Este
módulo reproduce ese diálogo con la biblioteca estándar: abre el formulario, añade los CPV, envía la búsqueda y
recorre las páginas de resultados. Cada fila trae el enlace directo (idEvl) de la ficha de la licitación.

Sirve de respaldo cuando el feed de sindicación de perfiles está parado. NO devuelve contratos menores en plazo:
esos no figuran en ningún buscador público de la Plataforma.
"""
import html
import http.cookiejar
import re
import time
import urllib.parse
import urllib.request
from html.parser import HTMLParser

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/124.0.0.0 Safari/537.36")
BASE = "https://contrataciondelestado.es"
START = BASE + "/wps/portal/plataforma/buscadores/licitaciones"
# Parámetros que acompaña el enlace «Añadir» del código CPV (se ven en su onclick)
PARAMS_ANYADIR_CPV = [
    ("parametroAnyadir", "cpvMultiple"), ("idFoco", "text7"),
    ("beanIdFoco", "beanPliegoPrescripcionesTecnicas.beanPliegoPrescripcionesTecnicasView.idFoco"),
    ("idScroll", "text7"),
    ("beanIdScroll", "beanPliegoPrescripcionesTecnicas.beanPliegoPrescripcionesTecnicasView.idScroll")]


class _Pagina(HTMLParser):
    """Lee del formulario principal los campos a reenviar y, de la tabla de resultados, las filas y sus idEvl."""

    def __init__(self):
        super().__init__()
        self.en_form = False
        self.action = None
        self.fid = None
        self.campos = []
        self._sel = None
        self.filas = []
        self._fila = None
        self._celda = None
        self._idevl = None

    def handle_starttag(self, tag, a):
        a = dict(a)
        if tag == "form" and (a.get("id") or "").endswith(":form1"):
            self.en_form, self.action, self.fid = True, a.get("action"), a.get("id")
        if self.en_form:
            if tag == "input":
                t = (a.get("type") or "text").lower()
                n = a.get("name")
                if n and t in ("hidden", "text", "password"):
                    self.campos.append((n, a.get("value") or ""))
            elif tag == "select":
                self._sel = {"name": a.get("name"), "multiple": "multiple" in a, "opts": [], "sel": []}
            elif tag == "option" and self._sel is not None:
                v = a.get("value") or ""
                self._sel["opts"].append(v)
                if "selected" in a:
                    self._sel["sel"].append(v)
        if tag == "tr":
            self._fila, self._idevl = [], None
        if tag == "td" and self._fila is not None:
            self._celda = []
        if tag == "a" and self._fila is not None:
            m = re.search(r"idEvl=([^&'\"]+)", html.unescape(a.get("href") or ""))
            if m:
                self._idevl = urllib.parse.unquote(m.group(1))

    def handle_endtag(self, tag):
        if tag == "select" and self._sel is not None:
            s = self._sel
            if s["name"]:
                if s["name"].endswith("cpv"):
                    valores = s["opts"]            # lista de CPV elegidos: se envían todos
                elif s["sel"]:
                    valores = s["sel"]
                else:
                    valores = s["opts"][:1]        # sin selección explícita: la primera, como hace el navegador
                for v in valores:
                    self.campos.append((s["name"], v))
            self._sel = None
        if tag == "td" and self._celda is not None and self._fila is not None:
            self._fila.append(re.sub(r"\s+", " ", "".join(self._celda)).strip())
            self._celda = None
        if tag == "tr" and self._fila is not None:
            if len(self._fila) >= 6:
                self.filas.append((self._fila, self._idevl))
            self._fila = None
        if tag == "form":
            self.en_form = False

    def handle_data(self, d):
        if self._celda is not None:
            self._celda.append(d)


class Buscador:
    def __init__(self, pausa=0.4):
        self.jar = http.cookiejar.CookieJar()
        self.op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(self.jar))
        self.url = None
        self.page = ""
        self.pausa = pausa

    def _abrir(self, req):
        with self.op.open(req, timeout=120) as r:
            self.url = r.geturl()
            return r.read().decode("utf-8", "replace")

    def abrir_formulario(self):
        self.page = self._abrir(urllib.request.Request(START, headers={
            "User-Agent": UA, "Referer": BASE + "/", "Accept-Language": "es-ES,es;q=0.9"}))
        self.enviar(clic_enlace="linkFormularioBusqueda")

    def enviar(self, campos=None, clic_enlace=None, clic_boton=None, extra=None):
        p = _Pagina()
        p.feed(self.page)
        campos = campos or {}
        datos = [(k, v) for k, v in p.campos
                 if not k.endswith(tuple(campos)) and not k.endswith(":_idcl")]
        for sufijo, valor in campos.items():
            nombre = next((k for k, _ in p.campos if k.endswith(sufijo)), p.fid + ":" + sufijo)
            datos.append((nombre, valor))
        datos.append((p.fid + "_SUBMIT", "1"))
        datos.extend(extra or [])
        if clic_enlace:
            datos.append((p.fid + ":_idcl", p.fid + ":" + clic_enlace))
        if clic_boton:
            datos.append((p.fid + ":" + clic_boton, "x"))
        time.sleep(self.pausa)
        self.page = self._abrir(urllib.request.Request(
            urllib.parse.urljoin(BASE, html.unescape(p.action)), data=urllib.parse.urlencode(datos).encode(),
            headers={"User-Agent": UA, "Content-Type": "application/x-www-form-urlencoded",
                     "Referer": self.url, "Origin": BASE}))

    def anyadir_cpv(self, codigo):
        self.enviar({"codigoCpv": codigo}, clic_enlace="cpvMultiplebuttonAnyadirMultiple", extra=PARAMS_ANYADIR_CPV)

    def buscar(self, desde, hasta, estado="PUB", organo=""):
        campos = {"estadoLici": estado, "textMinFecAnuncioMAQ2": desde, "textMaxFecAnuncioMAQ": hasta}
        if organo:
            campos["texoorganoMAQ"] = organo
        self.enviar(campos, clic_boton="button1")

    def resultados_pagina(self):
        p = _Pagina()
        p.feed(self.page)
        filas = []
        for celdas, idevl in p.filas:
            if not celdas[0] or celdas[0].startswith("Expediente"):
                continue
            filas.append({"expediente_texto": celdas[0], "tipo": celdas[1], "estado": celdas[2],
                          "importe": celdas[3], "presentacion": celdas[4], "organo": celdas[5], "idEvl": idevl,
                          "url": (f"{BASE}/wps/poc?uri=deeplink:detalle_licitacion&idEvl="
                                  f"{urllib.parse.quote(idevl, safe='')}" if idevl else None)})
        return filas

    def total(self):
        txt = html.unescape(re.sub(r"<[^>]+>", " ", self.page))
        m = re.search(r"P.gina\s+(\d+)\s+de\s+(\d+)\s+Total:\s*(\d+)", re.sub(r"\s+", " ", txt))
        return tuple(int(x) for x in m.groups()) if m else None

    def siguiente(self):
        m = (re.search(r'name="([^"]*:bt_[^"]*)"[^>]*value="Siguiente', self.page)
             or re.search(r'value="Siguiente[^"]*"[^>]*name="([^"]*:bt_[^"]*)"', self.page))
        if not m:
            return False
        self.enviar(clic_boton=m.group(1).split(":")[-1])
        return True


def buscar_licitaciones(cpvs, desde, hasta, estado="PUB", max_paginas=15):
    """Devuelve la lista de licitaciones publicadas entre dos fechas (formato DD-MM-AAAA) con alguno de los CPV.
    Cada elemento: expediente_texto, tipo, estado, importe, presentacion, organo, idEvl, url."""
    b = Buscador()
    b.abrir_formulario()
    for c in cpvs:
        b.anyadir_cpv(c)
    b.buscar(desde, hasta, estado)
    todas, paginas = [], 0
    while True:
        todas.extend(b.resultados_pagina())
        paginas += 1
        if paginas >= max_paginas or not b.siguiente():
            break
    return todas, paginas, b.total()
