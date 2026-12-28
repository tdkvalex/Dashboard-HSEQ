#!/usr/bin/env python3
"""
Revisa la suite armada antes de enviarla.  python3 verificar_suite.py

Corre los chequeos que si no se hacen a mano se olvidan, y que ya atraparon
errores reales: desbordes horizontales, errores de consola dentro de los
iframes, PPT que no descarga, láminas con texto montado sobre el pie y
etiquetas de gráfico ilegibles.

Sale con código 1 si algo falla, así se puede encadenar.

Opcional:
    --anchos 1366,1920,2560   anchos de ventana a probar (por defecto esos tres)
    --rapido                  solo 1920, para una pasada corta
"""

import argparse
import contextlib
import io
import os
import re
import sys
import zipfile
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
SUITE = RAIZ / "suite_qaqc" / "Suite_QAQC.html"
PPTS = [RAIZ / "panel_control_TOP_P1" / "Panel_Control_TOP_P1.pptx",
        RAIZ / "modulo_nc" / "Panel_No_Conformidades.pptx",
        RAIZ / "suite_qaqc" / "Informe_Protocolos.pptx"]
# Qué PPT debe entregar el botón de cada módulo de la suite. Los tres se
# generan aquí y se embeben ya revisados: lo que descarga el usuario tiene que
# ser byte a byte el archivo que pasó por este verificador.
PPT_DE_MODULO = {"cierre": PPTS[0], "nc": PPTS[1], "protocolos": PPTS[2]}
# Protocolos llega de otro equipo y su botón se llama distinto.
BOTON_INFORME = "#pptBtn, #reportBtn"
TABLAS_CORTADAS = """[...document.querySelectorAll('table')].filter(t => t.offsetParent && !t.closest('details'))
  .some(t => { const c = t.parentElement; return c.scrollWidth > c.clientWidth + 2; })"""
def chromium():
    """El Chromium instalado, buscándolo por el NOMBRE DEL BINARIO.

    La ruta estaba escrita a mano (`chromium-1194/chrome-linux/chrome`) y el
    contenedor la movió dos veces: cambió la versión —hoy 1243— y además la
    carpeta, de `chrome-linux` a `chrome-linux64`. Cada vez el verificador caía
    con el cartel de «playwright install» en lugar de revisar nada. Buscar el
    binario por su nombre sobrevive a los dos cambios.
    """
    raiz = Path(os.environ.get("PLAYWRIGHT_BROWSERS_PATH", "/opt/pw-browsers"))
    if not raiz.is_dir():
        return None
    for nombre, prefijo in (("chrome", "chromium-"),
                            ("headless_shell", "chromium_headless_shell-"),
                            ("chrome-headless-shell", "chromium_headless_shell-")):
        hallados = [r for r in raiz.glob(f"{prefijo}*/**/{nombre}")
                    if r.is_file() and os.access(r, os.X_OK)]
        if hallados:                      # el build más nuevo primero
            return str(sorted(hallados, reverse=True)[0])
    return None


CHROMIUM = chromium()

VERDE, ROJO, AMBAR, GRIS, FIN = "\033[32m", "\033[31m", "\033[33m", "\033[90m", "\033[0m"
OK, MAL, AV = f"{VERDE}✓{FIN}", f"{ROJO}✕{FIN}", f"{AMBAR}▲{FIN}"

fallos = []


def falla(msg):
    fallos.append(msg)
    print(f"  {MAL} {msg}")


def bien(msg):
    print(f"  {OK} {msg}")


# =============================================================================
# 1) La PPT: numeración, logo, desbordes y contraste de las etiquetas
# =============================================================================
def lum(hexa):
    def c(v):
        v /= 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hexa[i:i + 2], 16) for i in (0, 2, 4))
    return .2126 * c(r) + .7152 * c(g) + .0722 * c(b)


def contraste_blanco(hexa):
    return (1.05) / (lum(hexa) + 0.05)


def revisar_ppt(ruta):
    print(f"\n{ruta.name}")
    if not ruta.exists():
        return falla(f"No existe {ruta.name} — ¿se corrió gen_ppt.js?")
    try:
        from pptx import Presentation
    except ImportError:
        print(f"  {AV} python-pptx no está instalado; se omite la revisión de la PPT")
        return

    p = Presentation(str(ruta))
    n = len(p.slides)
    alto = p.slide_height / 914400
    bien(f"{n} láminas")

    # Numeración correlativa: el pie la escribe con nSlide, así que si falta una
    # es que una lámina se agregó sin footer().
    nums = []
    for i, s in enumerate(p.slides, 1):
        vistos = [sh.text_frame.text.strip() for sh in s.shapes
                  if sh.has_text_frame and sh.text_frame.text.strip().isdigit()
                  and sh.left / 914400 > 12.0 and sh.top / 914400 > 7.0]
        nums.append(int(vistos[0]) if vistos else None)
    if nums != list(range(1, n + 1)):
        faltan = [i for i, v in enumerate(nums, 1) if v != i]
        falla(f"Numeración de láminas rota en: {faltan}")
    else:
        bien("Numeración correlativa")

    sin_logo = [i for i, s in enumerate(p.slides, 1)
                if not any(sh.shape_type == 13 for sh in s.shapes)]
    if sin_logo:
        falla(f"Láminas sin logo: {sin_logo}")
    else:
        bien("Logo en todas las láminas")

    # Texto que se sale de la lámina o se monta sobre el pie (que empieza en 7.08").
    desbordes = []
    for i, s in enumerate(p.slides, 1):
        for sh in s.shapes:
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            fin = (sh.top + sh.height) / 914400
            if fin > alto + 0.02:
                desbordes.append(f"lámina {i}: «{sh.text_frame.text.strip()[:24]}» "
                                 f"termina en {fin:.2f}\"")
    if desbordes:
        for d in desbordes[:6]:
            falla(d)
    else:
        bien("Ningún texto se sale de la lámina")

    # Las etiquetas de los gráficos van en blanco encima del segmento, así que
    # el RELLENO DE LA SERIE debe dar >=4,5:1. Solo se miran los rellenos dentro
    # de un <c:ser>: el resto de los colores del XML son ejes y rejilla (el gris
    # 888888 de pptxgenjs), que no llevan número encima.
    malos = set()
    with zipfile.ZipFile(ruta) as z:
        for nom in z.namelist():
            if not re.match(r"ppt/charts/chart\d+\.xml", nom):
                continue
            xml = z.read(nom).decode("utf-8", "ignore")
            for ser in xml.split("<c:ser>")[1:]:
                ser = ser.split("</c:ser>")[0]
                if "<c:showVal val=\"1\"" not in ser and "<c:showVal val=\"1\"" not in xml:
                    continue
                m = re.search(r"<c:spPr>.*?<a:solidFill>\s*<a:srgbClr val=\"([0-9A-Fa-f]{6})\"",
                              ser, re.S)
                if not m:
                    continue
                col = m.group(1).upper()
                if col in ("FFFFFF", "000000"):
                    continue
                if contraste_blanco(col) < 4.5:
                    malos.add(col)
    if malos:
        falla(f"Rellenos de serie con menos de 4,5:1 contra el número blanco: "
              f"{', '.join(sorted(malos))}")
    else:
        bien("Etiquetas de gráficos legibles (≥4,5:1)")


# =============================================================================
# 2) La suite en el navegador
# =============================================================================

# El error que motivó esto: una tarjeta decía «1.148/1.988» y debajo «830
# abiertos». 1.988 − 1.148 = 840, no 830 — faltaban 10 «en trámite» que la
# tarjeta no nombraba. No era un cálculo malo sino un desglose incompleto, y no
# hay forma de que un chequeo de datos lo vea: hay que leer lo que se publica.
#
# Un desglose se escribe de dos maneras, y las dos se revisan:
#   · sobre el RESTO       «27/135 entregadas · 108 pendientes»   → suma 135−27
#   · sobre el NUMERADOR   «27/135 entregadas · 12 rechazadas…»   → suma 27
RESTO = ("abiertos", "abiertas", "pendientes", "pendiente", "sin entregar", "en falta",
         "por programar", "próximas", "no cerrados", "por caminar", "en trámite")
NUMERADOR = ("aprobadas", "rechazadas", "en revisión", "observadas", "realizadas")
# Ojo con la diferencia: «en trámite» es una PARTE —cerrados + abiertos + trámite
# = total— y por eso suma. «Vencidos» y «atrasados» son un SUBCONJUNTO de los
# abiertos, ya contados: sumarlos los contaría dos veces.
SUBCONJUNTO = ("vencidos", "vencidas", "atrasados", "atrasadas",
               "quedan fuera", "sin fecha requerida", "en preparación")

_FRAC = re.compile(r"^(\d[\d.]*)\s*/\s*(\d[\d.]*)$")
# Hasta tres palabras de solo letras. El límite importa: la etiqueta suele venir
# pegada al indicador de variación («1 observadas▲ +1 vs. 16-07»), y exigir un
# separador hacía que se perdiera justo la parte que faltaba declarar.
_ETIQ = re.compile(r"(\d[\d.]*)\s+([a-záéíóúñ]+(?:\s+[a-záéíóúñ]+){0,2})", re.I)


def _n(t):
    return int(t.replace(".", ""))


def _desgloses(vecinos):
    """(resto_declarado, numerador_declarado, etiquetas) de un grupo de textos."""
    r = n = None
    etiquetas = []
    for t in vecinos:
        for val, etq in _ETIQ.findall(t):
            e = " ".join(etq.lower().split())
            if any(e.startswith(k) for k in SUBCONJUNTO):
                continue
            if any(e.startswith(k) for k in RESTO):
                r = (r or 0) + _n(val); etiquetas.append(f"{val} {e}")
            elif any(e.startswith(k) for k in NUMERADOR):
                n = (n or 0) + _n(val); etiquetas.append(f"{val} {e}")
    return r, n, etiquetas


# «Faltan 22: 6 en revisión · 7 rechazadas · 3 en preparación · 6 sin entregar».
# Aquí las partes suman lo que FALTA y no el numerador, así que se revisan solas y
# se sacan del cruce con la fracción de la tarjeta.
_FALTAN = re.compile(r"faltan?\s+(\d[\d.]*)\s*:\s*(.*)$", re.I)


# «294 abiertos: 168 por ejecutar y 126 en revisión del cliente»: las dos partes
# suman los ABIERTOS, no el numerador de la tarjeta.
_ABIERTOS = re.compile(r"(\d[\d.]*) abiertos?: (\d[\d.]*) por ejecutar y (\d[\d.]*) en revisión del cliente", re.I)


def _partes_faltan(resto):
    """Suma de «N etiqueta» separados por «·»; el paréntesis y lo que sigue a un
    punto son comentario, no una parte."""
    tramo = re.split(r"\.\s", re.sub(r"\([^)]*\)", "", resto))[0]
    return sum(_n(m.group(1)) for q in tramo.split("·") if (m := re.match(r"\s*(\d[\d.]*)\s+\S", q)))


def revisar_desgloses(ruta):
    """Cada tarjeta con una fracción: lo que dice debajo tiene que cuadrar."""
    from pptx import Presentation
    EMU = 914400
    malos = []
    for i, lam in enumerate(Presentation(ruta).slides, 1):
        cajas = [(sh.left / EMU, sh.top / EMU, (sh.left + sh.width) / EMU,
                  sh.width / EMU, " ".join(sh.text_frame.text.split()))
                 for sh in lam.shapes
                 if sh.has_text_frame and sh.text_frame.text.strip()
                 and sh.left is not None and sh.width is not None]
        for x0, y0, x1, w0, txt in cajas:
            m = _FRAC.match(txt)
            if not m:
                continue
            c, tot = _n(m.group(1)), _n(m.group(2))
            if tot <= 0:
                continue
            # La misma tarjeta: se solapa en horizontal, va debajo y no es la
            # caja ancha del texto narrativo, que cruza las cuatro columnas.
            vecinos = [v[4] for v in cajas
                       if v[0] < x1 and v[2] > x0 and 0 <= v[1] - y0 <= 2.2 and v[3] < w0 * 1.6]
            limpios = []
            for v in vecinos:
                # «▲ +79 abiertos vs. 14-12» es la variación semanal, no una parte.
                v = re.split(r"[▲▼]", v)[0]
                a = _ABIERTOS.search(v)
                if a:
                    if _n(a.group(2)) + _n(a.group(3)) != _n(a.group(1)):
                        malos.append(f"lámina {i}: «{a.group(0)}» → las dos partes no suman los abiertos")
                    v = v[:a.start()] + a.group(1) + " abiertos" + v[a.end():]
                f = _FALTAN.search(v)
                if f:
                    suma = _partes_faltan(f.group(2))
                    if suma != _n(f.group(1)):
                        malos.append(f"lámina {i}: «{v[:80]}» → las partes suman {suma}")
                    v = v[:f.start()]
                limpios.append(v)
            resto, numer, etq = _desgloses(limpios)
            if resto is not None and resto != tot - c:
                malos.append(f"lámina {i}: «{txt}» → el resto es {tot - c} pero el "
                             f"desglose suma {resto} ({' · '.join(etq)})")
            if numer is not None and numer != c:
                malos.append(f"lámina {i}: «{txt}» → el desglose suma {numer}, "
                             f"pero arriba dice {c} ({' · '.join(etq)})")
    if malos:
        for x in malos:
            falla(x)
    else:
        bien("Los desgloses cuadran con su fracción")
    revisar_foco(ruta)


# La lámina «Dónde poner el esfuerzo» no puede pedir trabajo sobre algo que ya
# está terminado. Antes la lista de acciones era fija y se imprimía con la cifra
# que tocara: al corte 21-12-2026 Arqueros pedía «recuperar los 0 P1 vencidos» y
# Talabre «completar la caminata 2» con 218/218. Un informe que recomienda
# trabajar sobre ceros pierde credibilidad entera, así que se comprueba.
RE_CERO = re.compile(
    r"\b(?:los|las)\s+0\s+\w"            # «recuperar los 0 P1 vencidos»
    r"|\b0\s+(?:subsistemas|caminatas|carpetas|abiertos|pendientes)\b"
    r"|\bninguno\b.*\b0\b", re.I)


# Lo mismo para el análisis del resto de las láminas, pero con un patrón más
# estrecho: ahí «0 abiertos» es una afirmación legítima —el frente está
# cerrado— y no una acción. Lo que nunca puede estar bien es una proporción
# sobre cero o una concentración de cero, que es lo que imprimía Arqueros:
# «0 de 0 P1 abiertos (0%) están en el área 2000».
RE_SINSENTIDO = re.compile(
    r"\b0\s+de\s+0\b"
    r"|\bconcentra\s+0\b"
    r"|\(0%\)\s*est", re.I)


def revisar_foco(ruta):
    """Ninguna acción propuesta puede referirse a una cantidad cero, y ninguna
    lámina puede traer una proporción calculada sobre cero."""
    from pptx import Presentation
    pr = Presentation(ruta)
    malos = []
    for n, s in enumerate(pr.slides, 1):
        txt = "\n".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame)
        for sh in s.shapes:      # los gráficos también nombran prioridades
            if sh.has_chart:
                g = sh.chart
                if "BAR" in str(g.chart_type):
                    malos.append(f"Lámina {n} trae un gráfico de barras nativo: en los segmentos angostos "
                                 f"el número se pierde. Usar `B.barras`, que los pone en columnas")
                txt += "\n" + (g.chart_title.text_frame.text if g.has_title else "") + "\n" + "\n".join(x.name or "" for x in g.series)
        accion = "esfuerzo" in txt.lower()
        for linea in (l.strip() for l in txt.split("\n") if l.strip()):
            if accion and RE_CERO.search(linea):
                malos.append(f"Lámina {n} propone trabajo sobre una cantidad cero: "
                             f"«{linea[:90]}»")
            elif "Panel_Control_TOP" in str(ruta) and re.search(r"\bP[034]\b", linea):
                malos.append(f"Lámina {n} nombra P0, P3 o P4: la PPT de Cierre QAQC trae solo "
                             f"P1 y P2: «{linea[:90]}»")
            elif accion and re.search(r"\bP[34]\b", linea) and not re.search(r"\bfuera de", linea, re.I):
                malos.append(f"Lámina {n} propone trabajo de P3 o P4, que no se abordan sin "
                             f"formalización del cliente: «{linea[:90]}»")
            elif RE_SINSENTIDO.search(linea):
                malos.append(f"Lámina {n} calcula una proporción sobre cero: "
                             f"«{linea[:90]}»")
    if malos:
        for x in malos:
            falla(x)
    else:
        bien("Ninguna lámina propone trabajo sobre ceros ni calcula proporciones sobre cero")


# =============================================================================
# 1b) Lo que solo se ve mirando la lámina
# =============================================================================
# El 24-12-2026 se dibujaron por primera vez las tres PPT y aparecieron defectos
# que llevaban meses saliendo: el logo azul sobre fondo azul y tapado por un
# círculo, una tabla con dos meses fuera de la lámina, otra detrás de un panel,
# textos montados. Ninguno se ve leyendo el texto del XML. Estas comprobaciones
# los calculan desde la geometría, sin tener que dibujar nada.
_METR = None


def _metricas():
    """Ancho de cada letra, el mismo archivo con que ppt_comun.js mide antes de
    escribir: el que dibuja y el que revisa no pueden medir distinto."""
    global _METR
    if _METR is None:
        import json
        _METR = json.loads((RAIZ / "ppt_metricas.json").read_text(encoding="utf-8"))
    return _METR


def _ancho(txt, pt, fuente, negrita):
    M = _metricas()
    t = M.get(f"{fuente}{'-b' if negrita else ''}") or M.get(fuente) or next(iter(M.values()))
    medio = sum(t.values()) / len(t)
    return sum(t.get(c, medio) for c in txt) / 1000 * pt / 72 * (M.get("_holgura") or {}).get(fuente, 1)


def _tinta(sh):
    """Rectángulo que ocupa de verdad el texto de una caja y el alto que necesita."""
    E = 914400
    x, y, w, h = sh.left / E, sh.top / E, sh.width / E, sh.height / E
    tf = sh.text_frame
    ml = (tf.margin_left or 0) / E if tf.margin_left is not None else .1
    util, alto, ancho_max, al = max(.05, w - 2 * ml), 0.0, 0.0, None
    for p in tf.paragraphs:
        rs = [r for r in p.runs if r.text]
        pt = max([r.font.size.pt for r in rs if r.font.size] or [12])
        al = al or p.alignment
        linea, n = 0.0, 1
        for r in rs:
            f = (r.font.name or "Calibri")
            for pal in re.findall(r"\S+\s*|\s+", r.text):
                a = _ancho(pal.rstrip(), pt, f, bool(r.font.bold))
                if linea and linea + a > util * 1.015:
                    n += 1
                    ancho_max = max(ancho_max, util)
                    linea = 0.0
                linea += _ancho(pal, pt, f, bool(r.font.bold))
        ancho_max = max(ancho_max, min(linea, util) if n > 1 else linea)
        alto += n * pt * 1.2 / 72
    xi = x + ml if al in (None, 1) else x + w - ml - ancho_max if al == 3 else x + (w - ancho_max) / 2
    anc = str(tf.vertical_anchor or "")
    yi = y if "TOP" in anc or not anc else y + h - alto if "BOTTOM" in anc else y + (h - alto) / 2
    return (xi, yi, xi + ancho_max, yi + alto), alto, h


def _relleno(sh):
    try:
        return str(sh.fill.fore_color.rgb) if sh.fill.type == 1 else None
    except Exception:
        return None


def _color_logo(img):
    """Luminancia mediana de los píxeles opacos de un logo: la media la sube el
    amarillo del «80 años» y daba por visible el logo azul sobre fondo azul."""
    import io
    from PIL import Image
    im = Image.open(io.BytesIO(img)).convert("RGBA").resize((160, 40))
    b = im.tobytes()
    px = [b[k:k + 4] for k in range(0, len(b), 4) if b[k + 3] > 128]
    return sorted(lum("%02X%02X%02X" % tuple(q[:3])) for q in px)[len(px) // 2] if px else None


def revisar_diseno(ruta):
    from pptx import Presentation
    E = 914400
    p = Presentation(str(ruta))
    W, H = p.slide_width / E, p.slide_height / E
    malos, luces = [], {}
    for i, s in enumerate(p.slides, 1):
        fondo = "FFFFFF"
        try:
            fondo = str(s.background.fill.fore_color.rgb)
        except Exception:
            pass
        sh_ = list(s.shapes)
        caja = lambda q: (q.left / E, q.top / E, (q.left + q.width) / E, (q.top + q.height) / E)
        cruza = lambda a, b, m=0.03: min(a[2], b[2]) - max(a[0], b[0]) > m and min(a[3], b[3]) - max(a[1], b[1]) > m
        # Lo que puede tapar a otro: rellenos sin texto y de un tamaño visible. Se
        # calcula una vez por lámina; antes se repetía para cada par de objetos.
        tapas = [(k, caja(z_)) for k, z_ in enumerate(sh_)
                 if z_.width / E > .2 and z_.height / E > .1 and _relleno(z_)
                 and not (z_.has_text_frame and z_.text_frame.text.strip())]
        textos_ = []
        for k, q in enumerate(sh_):
            tabla = getattr(q, "has_table", False) and q.has_table
            con_txt = q.has_text_frame and q.text_frame.text.strip()
            # Fuera de la lámina. Los círculos decorativos de las portadas se
            # salen a propósito y no llevan nada escrito.
            if tabla or con_txt or q.shape_type == 13 or getattr(q, "has_chart", False):
                a = caja(q)
                if tabla:
                    ancho = sum(c.width for c in q.table.columns) / E
                    a = (a[0], a[1], a[0] + ancho, a[1] + sum(r.height for r in q.table.rows) / E)
                    if a[3] > 7.08:
                        malos.append(f"lámina {i}: una tabla llega a {a[3]:.2f}\" y pisa el pie")
                if a[0] < -.02 or a[2] > W + .02 or a[3] > H + .02:
                    malos.append(f"lámina {i}: {'tabla' if tabla else 'objeto'} fuera de la lámina "
                                 f"(llega a {a[2]:.2f}\" de {W:.2f}\")")
                # Tapado por un relleno dibujado después.
                if (tabla or q.shape_type == 13 or con_txt) and any(j > k and cruza(a, z_, .06) for j, z_ in tapas):
                    que = "el logo" if q.shape_type == 13 else "una tabla" if tabla else f"«{con_txt[:30]}»"
                    malos.append(f"lámina {i}: {que} queda detrás de un relleno")
            if q.shape_type == 13:
                b = q.image.blob
                l_ = luces.setdefault(q.image.sha1, _color_logo(b))
                if l_ is not None:
                    f_ = lum(fondo)
                    c = (max(l_, f_) + .05) / (min(l_, f_) + .05)
                    if c < 2.5:
                        malos.append(f"lámina {i}: el logo casi no se distingue del fondo ({c:.1f}:1)")
            if con_txt:
                t_, alto, h = _tinta(q)
                if alto > h + .09 and alto > h * 1.12:
                    malos.append(f"lámina {i}: «{con_txt[:40]}» necesita {alto:.2f}\" y su caja mide {h:.2f}\"")
                textos_.append((t_, con_txt))
                for m in re.finditer(r"(?<![\d.])\d+\.\d{1,2}(?![\d.])", con_txt):
                    malos.append(f"lámina {i}: «{m.group(0)}» lleva punto decimal — va con coma")
            if tabla:
                for r in q.table.rows:
                    for c in r.cells:
                        if re.search(r"(?<![\d.])\d+\.\d{1,2}(?![\d.])", c.text):
                            malos.append(f"lámina {i}: «{c.text[:20]}» lleva punto decimal — va con coma")
        for a in range(len(textos_)):
            for b in range(a + 1, len(textos_)):
                if cruza(textos_[a][0], textos_[b][0], .05):
                    malos.append(f"lámina {i}: «{textos_[a][1][:28]}» y «{textos_[b][1][:28]}» se montan")
    if malos:
        for x in malos[:12]:
            falla(x)
        if len(malos) > 12:
            falla(f"… y {len(malos) - 12} defectos de diseño más")
    else:
        bien("Diseño: nada fuera de la lámina, tapado, montado ni con punto decimal")


def revisar_peso():
    print(f"\n{SUITE.name}")
    if not SUITE.exists():
        return falla("No existe Suite_QAQC.html — ¿se corrió armar_suite.js?")
    mb = SUITE.stat().st_size / 1e6
    # Pesaba 14 MB por PPT sin comprimir y restos de un generador que no se usa.
    if mb > 5:
        print(f"  {AV} {mb:.1f} MB: lo normal son unos 3. Algo volvió a viajar sin comprimir "
              f"o el dashboard de Protocolos cambió y no se pudo aligerar")
    else:
        bien(f"{mb:.1f} MB")


def revisar_ancho(W, descargas):
    """Recorre la suite entera a un ancho de ventana, como la vería el usuario."""
    if not SUITE.exists():
        return                      # ya lo dijo revisar_peso
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print(f"  {AV} playwright no está instalado; se omite la revisión en navegador")
        return

    url = SUITE.as_uri()
    with sync_playwright() as pw:
        nav = pw.chromium.launch(executable_path=CHROMIUM) if CHROMIUM \
            else pw.chromium.launch()
        pg = nav.new_page(viewport={"width": W, "height": 1000}, accept_downloads=True)
        errs = []
        pg.on("pageerror", lambda e: errs.append(str(e)))
        pg.goto(url)
        pg.wait_for_timeout(250)

        problemas = []
        if pg.evaluate("document.documentElement.scrollWidth") > W:
            problemas.append("la portada desborda")
        # Una tabla más ancha que su recuadro no desborda la página: se corre
        # por dentro y las últimas columnas quedan escondidas. Así salió la de
        # «Detalle por proyecto», sin No Conformidades a la vista en 1366 px.
        if pg.evaluate(TABLAS_CORTADAS):
            problemas.append("la portada tiene una tabla con columnas escondidas")

        for mod, etq, vista in (("protocolos", "Protocolos", "vProtocolos"),
                                ("cierre", "Cierre QAQC", "vCierre"), ("nc", "No Conformidades", "vNc")):
            pg.click(f'button[data-v="{mod}"]')
            # Se espera a que el módulo termine de cargar, no un tiempo fijo.
            try:
                fr = pg.wait_for_selector(f"#{vista} iframe", timeout=8000).content_frame()
                fr.wait_for_load_state("load", timeout=15000)
            except Exception:
                problemas.append(f"{etq} no montó su iframe")
                continue
            pg.wait_for_timeout(350)
            pest = fr.locator("button[data-p]")
            for i in range(pest.count()):
                try:
                    pest.nth(i).click()
                    pg.wait_for_timeout(260)
                except Exception:
                    pass
                if fr.evaluate("document.documentElement.scrollWidth") > W:
                    problemas.append(f"{etq} desborda en una pestaña")
                    break
                if mod != "protocolos" and fr.evaluate(TABLAS_CORTADAS):
                    problemas.append(f"{etq}: una tabla esconde columnas")
                    break
            # La PPT tiene que descargar de verdad Y ser la vigente. Que sea
            # un .pptx no basta: si se corre `gen_ppt.js` antes que el script
            # de Python, el botón entrega una PPT anterior mientras las
            # pestañas ya muestran el corte nuevo, y nada lo delata.
            if descargas and fr.locator(BOTON_INFORME).count():
                try:
                    with pg.expect_download(timeout=15000) as dl:
                        fr.locator(BOTON_INFORME).first.click()
                    d = dl.value
                    if not d.suggested_filename.endswith(".pptx"):
                        problemas.append(f"{etq}: la descarga no es un .pptx")
                    else:
                        bajado = Path(d.path()).read_bytes()
                        enDisco = PPT_DE_MODULO.get(mod)
                        if enDisco and enDisco.exists() and bajado != enDisco.read_bytes():
                            problemas.append(
                                f"{etq}: la PPT embebida NO es la de {enDisco.name} — "
                                f"se corrió gen_ppt.js antes que el script de datos")
                except Exception:
                    problemas.append(f"{etq}: el botón de informe no descargó")
            pg.click('button[data-v="home"]')
            pg.wait_for_timeout(300)

        if errs:
            problemas.append(f"errores de consola: {errs[0][:90]}")
        if problemas:
            for x in problemas:
                falla(f"{W}px — {x}")
        else:
            bien(f"{W}px — 3 módulos, todas las pestañas, sin desbordes ni errores")
        pg.close()
        nav.close()


# =============================================================================
# 3) Coherencia de los datos publicados
# =============================================================================
def revisar_datos():
    import json
    print("\nDatos publicados")
    kp = RAIZ / "suite_qaqc" / "kpis_suite.json"
    if not kp.exists():
        return falla("Falta kpis_suite.json")
    k = json.loads(kp.read_text(encoding="utf-8"))
    m = k["modulos"]

    for nom in ("protocolos", "cierre", "noConformidades"):
        if not m.get(nom, {}).get("activo"):
            falla(f"El módulo {nom} quedó fuera de la suite")
    if all(m.get(n, {}).get("activo") for n in ("protocolos", "cierre", "noConformidades")):
        bien("Los tres módulos están en la suite")

    # Los subsistemas y los detalles tienen que sumar lo mismo que los proyectos.
    suma = sum(p["cierre"]["det"]["total"] for p in k["proyectos"] if p.get("cierre"))
    if suma != m["cierre"]["detalles"]:
        falla(f"Los detalles no suman: proyectos {suma} vs consolidado {m['cierre']['detalles']}")
    else:
        bien(f"Detalles cuadran ({suma:,})".replace(",", "."))

    # Una copia en modulos/ le gana al archivo en vivo: el módulo se congela en
    # ese corte y nada avisa. Solo protocolos.html debe vivir ahí —llega de otro
    # equipo y no se genera aquí—; los otros dos se leen de donde se generan.
    sombras = [f for f in ("cierre_qaqc.html", "no_conformidades.html")
               if (RAIZ / "suite_qaqc" / "modulos" / f).exists()]
    if sombras:
        falla(f"Hay copia(s) en suite_qaqc/modulos/: {', '.join(sombras)} — "
              f"le ganan al módulo en vivo y lo dejan congelado. Bórralas y rearma")
    else:
        bien("Sin copias que congelen un módulo en modulos/")

    # El HTML que llega de otro equipo es el único insumo que no se puede
    # regenerar desde el repositorio: si falta, no hay corte que valga.
    if not (RAIZ / "suite_qaqc" / "modulos" / "protocolos.html").exists():
        falla("Falta suite_qaqc/modulos/protocolos.html — pídelo al equipo de Protocolos")

    cortes = sorted({p["cierre"]["corte"] for p in k["proyectos"] if p.get("cierre")})
    if len(cortes) > 1:
        print(f"  {AV} Cortes mixtos en Cierre QAQC: {', '.join(cortes)} "
              f"{GRIS}(la suite lo declara, pero conviene saberlo){FIN}")
    else:
        bien(f"Cierre QAQC a un solo corte ({cortes[0] if cortes else '—'})")


def revisar_mazo(ruta):
    revisar_ppt(ruta)
    if ruta.exists():               # si falta, revisar_ppt ya lo dijo en una línea
        revisar_desgloses(ruta)
        revisar_diseno(ruta)


def _aparte(tarea):
    """Corre una revisión en su propio proceso y devuelve lo que escribió y sus
    fallos. Si revienta, eso también es un fallo: no puede pasar por revisada."""
    fallos.clear()
    salida = io.StringIO()
    with contextlib.redirect_stdout(salida):
        try:
            tarea[0](*tarea[1:])
        except Exception as e:
            falla(f"{tarea[0].__name__}{tarea[1:]} se cayó: {type(e).__name__}: {str(e)[:160]}")
    return salida.getvalue(), list(fallos)


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--anchos", default="1366,1920,2560")
    ap.add_argument("--rapido", action="store_true")
    args = ap.parse_args()
    anchos = [1920] if args.rapido else [int(x) for x in args.anchos.split(",")]

    print("=" * 74)
    print("  VERIFICACIÓN DE LA SUITE QAQC")
    print("=" * 74)

    # Cada parte es independiente: corren a la vez y se imprimen en orden.
    tareas = [(revisar_datos,), *((revisar_mazo, r) for r in PPTS), (revisar_peso,),
              *((revisar_ancho, w, i == 0) for i, w in enumerate(anchos))]
    with ProcessPoolExecutor(min(len(tareas), os.cpu_count() or 2)) as ex:
        for texto, malos in ex.map(_aparte, tareas):
            print(texto, end="")
            fallos.extend(malos)

    print("\n" + "=" * 74)
    if fallos:
        print(f"  {MAL} {len(fallos)} problema(s) — NO enviar hasta resolverlos")
        print("=" * 74)
        sys.exit(1)
    print(f"  {OK} Todo en orden. La suite se puede enviar.")
    print("=" * 74)


if __name__ == "__main__":
    main()
