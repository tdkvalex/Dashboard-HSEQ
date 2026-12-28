#!/usr/bin/env python3
"""Lectura a fondo del corte: qué dicen los archivos, más allá de las cifras.

    python3 lectura.py <carpeta del corte> --corte AAAA-MM-DD

`auditoria_datos.py` responde si la cifra publicada es la del archivo. Esto
responde otra cosa: si estamos mirando el dato correcto y qué significa. Nació de
errores que ninguna auditoría podía ver, porque la cifra estaba «bien leída»:

  · el punch traía dos listados y se publicó el antiguo (28-12-2026);
  · «Recepción Listado Llaves» pasó de 110 a 218 y nadie leía esa columna;
  · el atraso bajó de 200 a 12 porque cambiaron las fechas, no por cierres;
  · seis NC tenían =HOY() como fecha de cierre;
  · 12 NC figuraban esperando a MASA, y en una MASA ya había respondido.

Hace cinco preguntas, cada una contra la semana anterior:

  1. ¿Qué trae el archivo que antes no traía, o que cambió y no usamos?
  2. ¿Qué se movió, ítem a ítem? (cerrado, nuevo, reabierto, re-fechado, recategorizado)
  3. ¿A este ritmo, cuándo termina? ¿Alcanza para la fecha comprometida?
  4. ¿Qué se contradice entre una fuente y otra?
  5. ¿Quién tiene la pelota, y hace cuánto?

No cambia ninguna cifra publicada. Guarda la foto de cada corte, comprimida, en
`historico/AAAA-MM-DD.lectura.json.gz`, para poder comparar el siguiente.
"""
import argparse
import contextlib
import functools
import io
import re
import statistics
import sys
import warnings
import zipfile
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path

warnings.filterwarnings("ignore")
RAIZ = Path(__file__).resolve().parent
for r in (RAIZ, RAIZ / "panel_control_TOP_P1", RAIZ / "modulo_nc"):
    sys.path.insert(0, str(r))

import historico  # noqa: E402
from actualizar_semana import ROLES, explorar  # noqa: E402
from qaqc_excel import libro  # noqa: E402

GESTION = ("P1", "P2")
NIVEL = {1: "CAMBIA CÓMO SE LEE UNA CIFRA", 2: "HAY QUE GESTIONARLO", 3: "CONFIRMAR CON EL PROYECTO",
         4: "EL ARCHIVO CAMBIÓ"}


# ----------------------------------------------------------------- utilidades
def n(v):
    return " ".join(str(v if v is not None else "").split()).lower()


def fecha(v):
    """Fecha de verdad o escrita como texto; None si no lo es."""
    if isinstance(v, datetime):
        return v.replace(hour=0, minute=0, second=0, microsecond=0)
    for pat, fmt in ((r"\d{4}-\d\d-\d\d", "%Y-%m-%d"), (r"\d{1,2}[-/]\d{1,2}[-/]\d{4}", "%d-%m-%Y")):
        m = re.match(pat, str(v or "").strip())
        if m:
            try:
                return datetime.strptime(m.group(0).replace("/", "-"), fmt)
            except ValueError:
                return None
    return None


iso = lambda d: d.strftime("%Y-%m-%d") if d else ""
dmy = lambda t: f"{t[8:10]}-{t[5:7]}-{t[:4]}" if t else "sin fecha"
pl = lambda k, uno, varios: f"{historico.nf(k)} {uno if k == 1 else varios}"
med = lambda xs: int(statistics.median(xs)) if xs else None


@functools.lru_cache(maxsize=None)
def abrir(ruta):
    return libro(ruta)


@functools.lru_cache(maxsize=None)
def filas_de(ruta, hoja):
    """Una hoja se lee una sola vez, aunque la miren tres preguntas."""
    return list(abrir(ruta)[hoja].iter_rows(values_only=True))


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def tabla(ruta, hoja, claves, max_filas=15):
    """Filas como diccionario, con el encabezado buscado por su contenido. Los
    nombres repetidos llevan #2, #3… en el orden en que aparecen."""
    filas = filas_de(ruta, hoja)
    for i, f in enumerate(filas[:max_filas]):
        h = [n(v) for v in f]
        if all(any(c in x for x in h) for c in claves):
            vistos, nombres = Counter(), []
            for x in h:
                vistos[x] += 1
                nombres.append(x if vistos[x] == 1 else f"{x}#{vistos[x]}")
            return [(i + 2 + k, dict(zip(nombres, q))) for k, q in enumerate(filas[i + 1:])
                    if any(v not in (None, "") for v in q)]
    return []


def busca(fila, *partes):
    """Valor de la primera columna cuyo nombre contiene todas las partes."""
    return next((v for k, v in fila.items() if all(p in k for p in partes)), None)


def callado(f, *a):
    """Llama a un lector de módulo sin su salida: lo que importa aquí es el dato."""
    with contextlib.redirect_stdout(io.StringIO()):
        return f(*a)


# =============================================================================
# La foto del corte: cada ítem con lo que hace falta para seguirlo
# =============================================================================
def foto(arch, hoy):
    """{fuente: {clave: {...}}}. Reutiliza los lectores de cada módulo —una sola
    definición de qué es un P1 o un abierto— y agrega lo que ellos no leen."""
    F = {}
    if "des_punch" in arch:
        import desaladora as D
        its = callado(D.leer_punch, arch["des_punch"], hoy)
        hj = callado(D.hoja_punch, abrir(arch["des_punch"]), arch["des_punch"])
        hj = hj[0] if isinstance(hj, tuple) else hj
        titulo = hj.title if hasattr(hj, "title") else str(hj)
        cer = {str(f.get(next((k for k in f if k.startswith("número de punch")), ""), "")).strip():
               fecha(busca(f, "fecha cierre contratista"))
               for _, f in tabla(arch["des_punch"], titulo, ["número de punch"])}
        F["punch"] = {i["num"]: {"p": i["cat"], "ab": i["estado"] == "Abierto", "vence": i["freq"] or "",
                                 "nace": iso(i["det"]), "cierra": iso(cer.get(i["num"])), "sub": i["sub"],
                                 "cam": i["cam"], "disc": i["disc"],
                                 # Excepción acordada: abierto, pero aceptado así por el cliente.
                                 "exc": n(i["seg"]).startswith("excep")} for i in its if i["num"]}
    if "des_reporte" in arch:
        import desaladora as D
        F["des_sub"], F["meta"] = {}, {"reporte": iso(callado(D.leer_reporte, arch["des_reporte"])[0])}
        for _, f in tabla(arch["des_reporte"], "REPORTE GERENCIAL", ["subsistema-facility", "tarjeta verde"]):
            if n(f.get("tipo")) not in ("operable", "facility"):
                continue
            c = str(f.get("comentarios crp") or "")
            fs = [fecha(x) for x in re.findall(r"\d{1,2}-\d{1,2}-\d{4}", c)]
            F["des_sub"][str(f["subsistema-facility"]).strip()] = {
                "tipo": n(f["tipo"]), "crp": n(f.get("estatus")), "top": n(f.get("estatus#2")),
                "c2": n(f.get("caminata 2")), "c3": n(f.get("caminata 3")), "azul": n(f.get("tarjeta azul")) == "si",
                "nota": " ".join(c.split())[:160], "ult": iso(max([x for x in fs if x], default=None))}
    if "arqueros" in arch:
        import actualizar as A
        corte, cam, det = callado(A.leer, arch["arqueros"])
        if "arq_p1" in arch:
            callado(A.aplicar_pendientes, arch["arq_p1"], det, hoy)
        extra = {str(f.get("item") or "").strip(): f for _, f in
                 tabla(arch["arqueros"], "BD Detalles Terminación", ["especialidad", "estatus"])}
        if "arq_p1" in arch:
            for _, f in tabla(arch["arq_p1"], "Punch list", ["especialidad", "estatus"]):
                extra[str(f.get("#") or "").strip()] = f
        F["arq_dt"] = {d["item"]: {"p": d["tipo"], "ab": d["grupo"] == "abierto", "vence": iso(d["vence"]),
                                   "est": d["estado"], "area": d["area"], "disc": d["especialidad"],
                                   "cierra": iso(fecha(busca(extra.get(d["item"], {}), "fecha de cierre"))),
                                   "listo": iso(fecha(busca(extra.get(d["item"], {}), "listo para")))}
                       for d in det if d["item"]}
        F["arq_sub"] = {c["subsistema"]: {"ctop": c["ctop"], "area": c["area"]} for c in cam}
    if "tal_status" in arch:
        F["tal_sub"] = {}
        F["tal_top"] = {str(f["sistema top"]): {"pct": num(busca(f, "% ultima")), "ult": iso(fecha(busca(f, "envío")))}
                        for _, f in (tabla(arch["tal_status"], "TOP", ["sistema top"]) if "TOP" in abrir(arch["tal_status"]).sheetnames else [])
                        if f.get("sistema top") and n(f["sistema top"]) != "total"}
        for _, f in tabla(arch["tal_status"], "STATUS", ["subsistemas", "% pec"]):
            if not f.get("subsistemas"):
                continue
            pec = num(f.get("% pec"))
            F["tal_sub"][str(f["subsistemas"]).strip()] = {
                "pec": round(pec * 100 if pec <= 1.0001 else pec, 2), "tiene": n(busca(f, "responsable revis")),
                "ult": iso(fecha(busca(f, "ltima entrega"))),
                "cerr": num(f.get("protocolos cerrados")), "pend": num(f.get("protocolos pendientes")),
                "dt": num(f.get("dt p1")) + num(f.get("dt p2")),
                "acta": busca(f, "recepción acta definitiva") is True}
    if "nc_data" in arch:
        import no_conformidades as N
        its = callado(N.leer, arch["nc_data"], hoy) + \
            (callado(N.leer_externas, arch["nc_externas"], hoy) if "nc_externas" in arch else [])
        F["nc"] = {f"{i['proy']} {i['n']}": {"ab": i["estado"] == N.ABIERTA, "nace": iso(i["creada"]),
                                            "cierra": iso(i["cerradaEl"]), "est": i["estatus"],
                                            "turno": i.get("turno"), "desde": i.get("turnoDesde") or "",
                                            "tit": i["titulo"][:70]} for i in its}
    return F


# =============================================================================
# 1 · La forma del archivo: qué trae y qué cambió
# =============================================================================
# Hojas donde vive el dato y columnas que el panel ya usa. Lo que cambia en esas
# hojas y NO está aquí es justamente lo que se nos pasaba.
PRINCIPALES = {
    "des_reporte": {"REPORTE GERENCIAL": "area subsistema-facility tipo descripción caminata fecha a c total estatus tarjeta comentarios dias"},
    "des_punch": {"LISTADO PUNCH": "número punch caminata fecha sistema código descripcion subsistema disciplina categoría tag descripción contratista verificación estado status comentario n° observación foto columna1 validación"},
    "tal_status": {"STATUS": "área subsistemas caminata alcance % protocolos dt última responsable", "PEC": "subsistemas % últ. pendiente días", "TOP": ""},
    "arqueros": {"BD Caminatas-CTOP": "item clasificación area subsistema estatus", "BD Detalles Terminación": "item área subsistema descripción tipo especialidad persona estatus fecha n°"},
    "arq_p1": {"Punch list": "# descripción tipo especialidad estatus fecha n° atrasado ubicación persona"},
    "nc_data": {"Observaciones": "nombre # tipo código especialidad personas fecha título costo estatus creado comentarios"},
    "nc_externas": {"Disposición NC-Externas": "n° nc° interna disciplina detalle ttal fecha status días"},
}


# Columnas que se usan por su nombre completo: sus vecinas de nombre parecido no.
COMPLETAS = {"recepción listado llaves"}


def forma(arch):
    """Hojas, columnas, cuánto viene lleno y qué valores toma cada una."""
    out = {}
    for rol, ruta in arch.items():
        if ruta.suffix.lower() not in (".xlsx", ".xlsm"):
            continue
        out[rol] = hojas = {}
        z = zipfile.ZipFile(ruta)
        wbx = z.read("xl/workbook.xml").decode("utf-8", "ignore")
        ocultas = {m.group(1) for m in re.finditer(r'<sheet [^>]*?name="([^"]+)"[^>]*?>', wbx)
                   if re.search(r'state="\w*[hH]idden"', m.group(0))}
        for ws in abrir(ruta).worksheets:
            if ws.title in ocultas:
                hojas[ws.title] = {"oculta": True}      # de trabajo del proyecto: basta saber que está
                continue
            filas = [f for f in filas_de(ruta, ws.title) if any(v not in (None, "") for v in f)]
            if not filas:
                continue
            k = max(range(min(15, len(filas))),
                    key=lambda i: len({str(v) for v in filas[i] if isinstance(v, str) and len(v) < 60}))
            cols, vistos = {}, Counter()
            for j, h in enumerate(filas[k]):
                if h in (None, "") or isinstance(h, (int, float, datetime)):
                    continue
                nom = n(h)
                vistos[nom] += 1
                vals = [n(f[j]) for f in filas[k + 1:] if j < len(f) and f[j] not in (None, "")]
                c = Counter(vals)
                cols[nom if vistos[nom] == 1 else f"{nom}#{vistos[nom]}"] = {
                    "n": len(vals), **({"v": dict(c.most_common(12))} if len(c) <= 12 and vals
                                       and max(map(len, c)) < 40 else {"d": len(c)})}
            hojas[ws.title] = {"filas": len(filas) - k - 1, "cols": cols}
    return out


def cambios_de_forma(antes, ahora):
    H = []
    for rol, hojas in ahora.items():
        prev, etq = antes.get(rol), ROLES[rol]
        grandes = [(t, set(h["cols"]), h["filas"]) for t, h in hojas.items() if h.get("cols") and h["filas"] > 100]
        for i, (t, c, f) in enumerate(grandes):
            for t2, c2, f2 in grandes[i + 1:]:
                if rol == "des_punch" and len(c & c2) >= 5 and min(f, f2) > 0.5 * max(f, f2):
                    H.append((1, f"{etq}: trae DOS listados parecidos, «{t}» ({f} filas) y «{t2}» ({f2}). "
                                 f"Mirar en el aviso del módulo cuál se leyó."))
        if not prev:
            continue
        nuevas = [t for t in hojas if t not in prev and not hojas[t].get("oculta")]
        idas = [t for t in prev if t not in hojas and not prev[t].get("oculta")]
        if nuevas:
            H.append((4, f"{etq}: hoja nueva {', '.join('«' + t + '»' for t in nuevas)}"
                         + (f"; ya no viene {', '.join('«' + t + '»' for t in idas)}" if idas else "") + "."))
        elif idas:
            H.append((4, f"{etq}: ya no trae {', '.join('«' + t + '»' for t in idas)}."))
        for t, h in hojas.items():
            usa = next((u for q, u in PRINCIPALES.get(rol, {}).items() if t.startswith(q)), None)
            p = prev.get(t, {})
            if usa is None or not h.get("cols") or not p.get("cols"):
                continue
            conocidas = usa.split()
            for c in h["cols"].keys() - p["cols"].keys():
                H.append((4, f"{etq} · «{t}»: columna nueva «{c}», con {h['cols'][c]['n']} datos."))
            for c in p["cols"].keys() - h["cols"].keys():
                H.append((4, f"{etq} · «{t}»: desapareció la columna «{c}»."))
            for c in h["cols"].keys() & p["cols"].keys():
                a, b = p["cols"][c], h["cols"][c]
                # Un número o una fecha distinta no es una categoría nueva.
                otros = [v for v in b.get("v", {}) if a.get("v") and v not in a["v"] and re.search(r"[a-záéíóú]{2}", v)]
                if otros and len(a["v"]) >= 2:
                    lista = ", ".join(f"«{v}» ({b['v'][v]})" for v in otros[:4])
                    H.append((4, f"{etq} · «{t}» · «{c}»: valor que no existía, {lista}."))
                elif not (c in COMPLETAS or any(c.startswith(u) for u in conocidas)):
                    va, vb = a.get("v") or {}, b.get("v") or {}
                    mueve = sum(abs(vb.get(k, 0) - va.get(k, 0)) for k in {*va, *vb}) / 2 if va and vb else 0
                    crece = (b["n"] - a["n"]) - (h["filas"] - p["filas"])     # más allá de las filas nuevas
                    if abs(crece) >= max(5, 0.1 * a["n"]) or mueve >= max(5, 0.1 * b["n"]):
                        tres = lambda x: ", ".join(f"«{k}» {v}" for k, v in list(x["v"].items())[:3])
                        det = f"de {a['n']} a {b['n']} datos" if a["n"] != b["n"] else f"{tres(b)} (antes {tres(a)})"
                        H.append((1, f"{etq} · «{t}»: cambió «{c}», que el panel NO usa: {det}."))
    return H


# =============================================================================
# 2 · Qué se movió
# =============================================================================
def movimiento(antes, ahora, corte, previo):
    H, T = [], []
    for fuente, nom in (("punch", "Desaladora"), ("arq_dt", "Arqueros")):
        a, b = antes.get(fuente), ahora.get(fuente)
        if not a or not b:
            continue
        for p in GESTION:
            com = [k for k in b if k in a]
            cer = [k for k in com if a[k]["p"] == p and a[k]["ab"] and not b[k]["ab"]]
            rea = [k for k in com if b[k]["p"] == p and not a[k]["ab"] and b[k]["ab"]]
            nue = [k for k in b if k not in a and b[k]["p"] == p]
            sal = [k for k in com if a[k]["p"] == p != b[k]["p"]]
            ent = [k for k in com if b[k]["p"] == p != a[k]["p"]]
            ref = [k for k in com if b[k]["p"] == p and a[k]["ab"] and b[k]["ab"] and a[k]["vence"] != b[k]["vence"]]
            T.append((f"{nom} {p}", len(cer), len(nue), len(rea), len(ref), len(ent) - len(sal)))
            if rea:
                H.append((2, f"{nom}: {pl(len(rea), 'ítem cerrado volvió', 'ítems cerrados volvieron')} a abrirse en {p} ({', '.join(rea[:5])})."))
            if len(sal) >= 5:
                d = Counter(b[k]["p"] for k in sal).most_common(1)[0][0]
                H.append((1, f"{nom}: {len(sal)} ítems pasaron de {p} a {d}. El total de {p} baja sin que se haya cerrado nada."))
        fuera = [k for k in a if k not in b and a[k]["ab"] and a[k]["p"] in GESTION]
        if fuera:
            H.append((3, f"{nom}: {len(fuera)} P1 y P2 abiertos ya no vienen en el listado: ¿se cerraron o se sacaron?"))
        ref = [k for k in b if k in a and a[k]["ab"] and b[k]["ab"] and b[k]["p"] in GESTION
               and a[k]["vence"] and a[k]["vence"] < previo and b[k]["vence"] >= corte]
        cer = [k for k in b if k in a and a[k]["ab"] and not b[k]["ab"] and b[k]["p"] in GESTION
               and a[k]["vence"] and a[k]["vence"] < previo]
        if len(ref) > len(cer):
            H.append((1, f"{nom}: a {len(ref)} atrasados se les movió la fecha al futuro y solo {len(cer)} se cerraron. "
                         f"La baja del atraso no es avance."))
    # Protocolos que salen del conteo sin aparecer como cerrados.
    a, b = antes.get("tal_sub"), ahora.get("tal_sub")
    if a and b:
        dp = sum(x["pend"] for x in b.values()) - sum(x["pend"] for x in a.values())
        dc = sum(x["cerr"] for x in b.values()) - sum(x["cerr"] for x in a.values())
        if dp < 0 and dc < -dp * 0.5:
            H.append((3, f"Talabre: el libro baja {-dp} protocolos pendientes y sube {dc} cerrados. "
                         f"{-dp - dc} salieron del conteo: ¿se cerraron o se sacaron del alcance?"))
        atras = [k for k in b if k in a and a[k]["pec"] >= 99.999 > b[k]["pec"]]
        if atras:
            H.append((2, f"Talabre: {pl(len(atras), 'carpeta que estaba', 'carpetas que estaban')} al 100% "
                         f"{'retrocedió' if len(atras) == 1 else 'retrocedieron'}: {', '.join(atras[:6])}."))
    a, b = antes.get("nc"), ahora.get("nc")
    if a and b:
        rea = [k for k in b if k in a and not a[k]["ab"] and b[k]["ab"]]
        if rea:
            H.append((2, f"No Conformidades: volvieron a abrirse {', '.join(rea[:5])}."))
    return H, T


# =============================================================================
# 3 · Ritmo y proyección
# =============================================================================
def semanas(hoy, k=4):
    """Las últimas k semanas de lunes a domingo ya cerradas antes del corte."""
    fin = hoy - timedelta(days=hoy.weekday())
    return iso(fin - timedelta(days=7 * k)), iso(fin)


def flujo(fuente, ahora, hoy, k=4):
    """(cierran, entran) por semana, cruzando ítem a ítem los últimos cortes.

    Es más fiel que contar por fecha de detección: un ítem detectado hace un mes
    puede entrar recién hoy al listado. Al 14-12-2026 la fecha decía 61 ingresos
    por semana y al listado habían entrado 94: con eso el pendiente parecía bajar,
    y lo que hizo fue subir de 401 a 568 en dos semanas. None con menos de 3 cortes.
    """
    ant = sorted(p for p in historico.CARPETA.glob("*.lectura.json.gz") if p.name[:10] < iso(hoy))[-k:]
    fotos = [historico.desempaquetar(p.read_bytes())["items"].get(fuente) for p in ant] + [ahora]
    fotos = [f for f in fotos if f]
    if len(fotos) < 3:
        return None
    g = lambda i: i["p"] in GESTION
    pares = list(zip(fotos, fotos[1:]))
    sale = sum(1 for a, b in pares for i, v in b.items() if i in a and g(v) and a[i]["ab"] and not v["ab"])
    entra = sum(1 for a, b in pares for i, v in b.items() if i not in a and g(v))
    return round(sale / len(pares), 1), round(entra / len(pares), 1)


def plazo(semanas_):
    return "más de un año" if semanas_ > 52 else f"unas {max(1, round(semanas_))} semanas" if semanas_ >= 1.5 else "cerca de una semana"


def ritmo(F, hoy):
    H, T = [], []
    ini, fin = semanas(hoy)
    cuenta = lambda xs: round(sum(ini <= x < fin for x in xs) / 4, 1)
    q = [i for i in F.get("punch", {}).values() if i["p"] in GESTION]
    if q:
        ab = [i for i in q if i["ab"]]
        c = cuenta(i["cierra"] for i in q if not i["ab"])
        e = cuenta(i["nace"] for i in q)
        c, e = flujo("punch", F["punch"], hoy) or (c, e)
        ult = sum(iso(hoy - timedelta(days=hoy.weekday() + 7)) <= i["cierra"] < fin for i in q if not i["ab"])
        T.append(("Desaladora · P1 y P2", len(ab), c, e))
        if c <= e:
            H.append((1, f"Desaladora no converge: en las últimas 4 semanas cerró {historico.nf(c)} P1 y P2 por semana y entraron "
                         f"{historico.nf(e)}. Con {len(ab)} abiertos, a este ritmo el pendiente crece. La última semana cerró {ult}."))
        else:
            H.append((2, f"Desaladora: a este ritmo ({historico.nf(c)} cierres y {historico.nf(e)} ingresos por semana) los {len(ab)} "
                         f"P1 y P2 abiertos toman {plazo(len(ab) / (c - e))}."))
        fechas = Counter(i["vence"] for i in ab if i["vence"] >= iso(hoy))
        if fechas:
            f, m = fechas.most_common(1)[0]
            hasta = sum(1 for i in ab if i["vence"] and i["vence"] <= f)
            sem = max((datetime.strptime(f, "%Y-%m-%d") - hoy).days / 7, 0.15)
            if m >= 0.2 * len(ab) and hasta / sem > 1.3 * max(c, 0.1):
                H.append((1, f"Desaladora: {m} P1 y P2 están comprometidos al {dmy(f)}. Para cumplir hay que cerrar {hasta} de aquí a esa "
                             f"fecha, {round(hasta / sem)} por semana, y el ritmo real es {historico.nf(c)}: van a volver a figurar atrasados."))
        exc = Counter(i["p"] for i in ab if i["exc"])
        if exc["P1"] >= 0.1 * sum(i["p"] == "P1" for i in ab):
            tot = sum(i["p"] == "P1" for i in ab)
            H.append((1, f"Desaladora: {exc['P1']} de los {tot} P1 abiertos son excepciones ya acordadas con el cliente. "
                         f"Los que de verdad traban son {tot - exc['P1']}."))
        viejos = [i for i in ab if i["nace"] and (hoy - fecha(i["nace"])).days > 90]
        atr = sum(1 for i in ab if i["vence"] and i["vence"] < iso(hoy))
        if len(viejos) > 2 * max(atr, 1):
            H.append((1, f"Desaladora: figuran {atr} P1 y P2 atrasados, pero {len(viejos)} llevan más de 90 días abiertos desde que se "
                         f"detectaron y {sum((hoy - fecha(i['nace'])).days > 180 for i in viejos)}, más de 180. Esa es la deuda real."))
        etapa = Counter((i["p"], i["cam"]) for i in ab)
        if etapa[("P2", 3)] > 0.5 * sum(v for (p, _), v in etapa.items() if p == "P2"):
            p2 = sum(v for (p, _), v in etapa.items() if p == "P2")
            H.append((1, f"Desaladora: {etapa[('P2', 3)]} de los {p2} P2 abiertos vienen de la "
                         f"Caminata 3 (precomisionamiento). Son de la etapa siguiente, no atraso de construcción."))
    q = [i for i in F.get("arq_dt", {}).values() if i["p"] in GESTION]
    if q:
        ab, c = [i for i in q if i["ab"]], cuenta(i["cierra"] for i in q if not i["ab"])
        ej = [i for i in ab if not n(i["est"]).startswith("listo")]
        c, e = flujo("arq_dt", F["arq_dt"], hoy) or (c, None)
        T.append(("Arqueros · P1 y P2", len(ab), c, e))
        if c and ej:
            H.append((2, f"Arqueros: cierra {historico.nf(c)} P1 y P2 por semana. Los {len(ej)} por ejecutar toman {plazo(len(ej) / c)}, "
                         f"si no entran más. Lo que los hace subir son las caminatas nuevas, no la falta de cierre."))
    # Carpetas: con lo publicado cada semana.
    cs = [x for x in historico.cortes() if x <= iso(hoy)][-5:]
    if len(cs) >= 3:
        V = [historico.leer(x) for x in cs]
        for nom, r, tot in (("Desaladora", "des.carpetas.aprobadas", "des.carpetas.total"),
                            ("Desaladora (TOP)", "des.etapa2.carpetas.aprobadas", "des.etapa2.total"),
                            ("Talabre", "tal.carpetas.en100", "tal.carpetas.total"),
                            ("Arqueros", "arq.ctop.global.aprob", "arq.ctop.global.total")):
            try:
                a, b, t = historico.saca(V[0], r), historico.saca(V[-1], r), historico.saca(V[-1], tot)
            except (KeyError, TypeError):
                continue
            v, falta = (b - a) / (len(cs) - 1), t - b
            T.append((f"{nom} · carpetas", falta, round(v, 1), None))
            if falta and falta / max(v, 0.01) > 26:
                H.append((2, f"{nom}: en {len(cs) - 1} semanas terminó {pl(b - a, 'carpeta', 'carpetas') if b > a else 'cero carpetas'} "
                             f"y le faltan {falta}: a este ritmo {'no termina' if v <= 0 else 'toma ' + plazo(falta / v)}."))
            elif falta:
                H.append((2, f"{nom}: termina {historico.nf(round(v, 1))} carpetas por semana; las {falta} que faltan toman {plazo(falta / v)}."))
        # La segunda etapa de Desaladora avanza por caminatas: sin ellas no hay carpeta.
        try:
            e = V[-1]["des"]["etapa2"]["caminata"]
            v = (e["realizada"] - V[0]["des"]["etapa2"]["caminata"]["realizada"]) / (len(cs) - 1)
            H.append((2, f"Desaladora, segunda etapa: hace {historico.nf(round(v, 1))} Caminatas 3 por semana y faltan {e['pendiente']}"
                         + (f", que toman {plazo(e['pendiente'] / v)}" if v > 0 else "") + f". {e['listas']} se pueden caminar ya: tienen tarjeta verde."))
            if e["enPunch"]:
                H.append((3, f"Desaladora: {pl(e['enPunch'], 'subsistema tiene', 'subsistemas tienen')} su punch de Caminata 3 levantado y el reporte "
                             f"gerencial todavía no la da por hecha. Pedir que la registren."))
        except (KeyError, TypeError):
            pass
    return H, T


# =============================================================================
# 4 · Lo que se contradice   ·   5 · Quién tiene la pelota
# =============================================================================
def cruces(F, hoy):
    H = []
    pun, sub = F.get("punch", {}), F.get("des_sub", {})
    if pun and sub:
        en = [i for i in pun.values() if i["ab"] and i["p"] == "P1" and sub.get(i["sub"], {}).get("crp", "").startswith("aprobada")]
        sin = Counter(i["sub"] for i in en if not i["exc"])
        if sin:
            H.append((3, f"Desaladora: hay {len(en)} P1 abiertos en carpetas ya aprobadas; {len(en) - sum(sin.values())} son excepciones "
                         f"acordadas y {sum(sin.values())} no declaran ninguna ({', '.join(f'{k}: {v}' for k, v in sin.most_common(5))})."))
        rec = {k: (hoy - fecha(v["ult"])).days for k, v in sub.items() if v["crp"] == "rechazada" and v["ult"]}
        viejas = {k: d for k, d in rec.items() if d > 30}
        if viejas:
            H.append((2, f"Desaladora: {len(viejas)} carpetas rechazadas llevan entre {min(viejas.values())} y {max(viejas.values())} días "
                         f"sin reingresar, según el reporte del {dmy(F.get('meta', {}).get('reporte'))}: "
                         f"{', '.join(sorted(viejas, key=lambda k: -viejas[k]))}."))
    malas = [k for k, i in pun.items() if i["cierra"] > iso(hoy) or (i["cierra"] and i["nace"] and i["cierra"] < i["nace"])]
    if malas:
        H.append((3, f"Desaladora: {len(malas)} ítems de punch con fecha de cierre imposible, futura o anterior a su detección "
                     f"({', '.join(malas[:4])}…)."))
    tal = F.get("tal_sub", {})
    if tal:
        x = [k for k, v in tal.items() if v["pec"] >= 99.999 and v["dt"]]
        if x:
            H.append((1, f"Talabre: {len(x)} carpetas al 100% tienen P1 o P2 abiertos ({', '.join(x[:4])})."))
        tt = F.get("tal_top", {})
        if tt:
            ok = sum(v["pct"] >= 0.99999 for v in tt.values())
            H.append((1, f"Talabre: el libro trae además {len(tt)} carpetas TOP, por sistema, y {'todas están' if ok == len(tt) else f'{ok} están'} "
                         f"al 100% (último envío {dmy(max(v['ult'] for v in tt.values()))}). El panel no las muestra."))
        falta = {k: v for k, v in tal.items() if v["pec"] < 99.999}
        act = [k for k, v in falta.items() if v["acta"]]
        if act:
            H.append((3, f"Talabre: el libro marca acta definitiva recibida en {'las' if len(act) == len(falta) else len(act)} "
                         f"{len(falta) if len(act) == len(falta) else 'de las ' + str(len(falta))} carpetas que todavía no están al 100%. "
                         f"Confirmar si el acta no depende de la carpeta o si la casilla viene marcada por defecto."))
        for q, nom in (("cliente", "Codelco"), ("besalco", "Besalco")):
            d = [(hoy - fecha(v["ult"])).days for v in falta.values() if v["tiene"] == q and v["ult"]]
            if d and med(d) > 14:
                H.append((2, f"Talabre: {pl(len(d), 'carpeta', 'carpetas')} que según el libro tiene {nom}, sin movimiento hace {med(d)} días "
                             f"(la mediana; la que más, {max(d)})."))
    arq = [i for i in F.get("arq_dt", {}).values() if i["ab"] and i["p"] in GESTION]
    d = [(hoy - fecha(i["listo"])).days for i in arq if n(i["est"]).startswith("listo") and i["listo"]]
    if d:
        H.append((2, f"Arqueros: los {len(d)} detalles en revisión llevan {med(d)} días de mediana en MASA y el más antiguo {max(d)}. "
                     + ("El cliente no es el cuello de botella: responde rápido." if med(d) <= 7 else "Conviene pedir respuesta.")))
    sf = [i for i in arq if not n(i["est"]).startswith("listo") and not i["vence"]]
    if len(sf) > 0.3 * max(len(arq), 1):
        H.append((2, f"Arqueros: {len(sf)} P1 y P2 por ejecutar no tienen fecha comprometida, así que nunca van a figurar atrasados."))
    nc = {k: i for k, i in F.get("nc", {}).items() if i["ab"]}
    bes = {k: i for k, i in nc.items() if i["turno"] == "besalco"}
    cli = {k: (hoy - fecha(i["desde"])).days for k, i in nc.items() if i["turno"] == "cliente" and i["desde"]}
    if bes:
        u = len(bes) == 1
        H.append((1, f"NC de MASA: {', '.join(k.split()[-1] for k in bes)} {'figura' if u else 'figuran'} «Listo para revisión», pero MASA ya "
                     f"{'la' if u else 'las'} observó y Besalco no ha vuelto a responder. {'Le' if u else 'Les'} toca a Besalco."))
    if cli:
        top = sorted(cli.items(), key=lambda x: -x[1])
        H.append((2, f"NC de MASA: {len(cli)} esperan su respuesta hace {med(list(cli.values()))} días de mediana. Las más antiguas: "
                     f"{', '.join(f'{k.split()[-1]} ({v} días)' for k, v in top[:3])}."))
    return H


# =============================================================================
def analizar(carpeta, corte):
    hoy = datetime.strptime(corte, "%Y-%m-%d")
    arch = {r: x[0] for r, x in explorar(Path(carpeta))[0].items()}
    ahora = {"items": foto(arch, hoy), "forma": forma(arch)}
    previos = sorted(p.name[:10] for p in historico.CARPETA.glob("*.lectura.json.gz") if p.name[:10] < corte)
    previo = previos[-1] if previos else None
    antes = historico.desempaquetar((historico.CARPETA / f"{previo}.lectura.json.gz").read_bytes()) if previo else {"items": {}, "forma": {}}
    H, mov = movimiento(antes["items"], ahora["items"], corte, previo or "")
    r, rit = ritmo(ahora["items"], hoy)
    H += r + cruces(ahora["items"], hoy) + cambios_de_forma(antes["forma"], ahora["forma"])
    historico.CARPETA.mkdir(exist_ok=True)
    (historico.CARPETA / f"{corte}.lectura.json.gz").write_bytes(historico.empaquetar(ahora))
    # Bastan los últimos ocho cortes: lo publicado de cada semana queda en su propio archivo.
    for viejo in sorted(historico.CARPETA.glob("*.lectura.json.gz"))[:-8]:
        viejo.unlink()
    return H, mov, rit, previo


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("carpeta")
    ap.add_argument("--corte", default=datetime.now().strftime("%Y-%m-%d"))
    a = ap.parse_args()
    H, mov, rit, previo = analizar(a.carpeta, a.corte)
    print("=" * 74 + f"\n  LECTURA DEL CORTE {dmy(a.corte)}" + (f" · contra el {dmy(previo)}" if previo else " · sin corte anterior guardado")
          + "\n" + "=" * 74)
    if mov:
        print(f"\n  {'ÍTEM A ÍTEM':22s}{'cierran':>9s}{'nuevos':>9s}{'reabren':>9s}{'re-fechan':>11s}{'cambian prioridad':>19s}")
        for nom, *v in mov:
            print(f"  {nom:22s}{v[0]:>9d}{v[1]:>9d}{v[2]:>9d}{v[3]:>11d}{v[4]:>+19d}")
    if rit:
        print(f"\n  {'RITMO (4 semanas)':36s}{'faltan':>8s}{'salen/sem':>11s}{'entran/sem':>12s}")
        for nom, f, c, e in rit:
            print(f"  {nom:36s}{f:>8d}{historico.nf(c):>11s}{'—' if e is None else historico.nf(e):>12s}")
    g = defaultdict(list)
    for nivel, t in H:
        g[nivel].append(t)
    for k in sorted(g):
        print(f"\n  {NIVEL[k]}")
        for t in dict.fromkeys(g[k]):
            print(f"   • {t}")


if __name__ == "__main__":
    main()
