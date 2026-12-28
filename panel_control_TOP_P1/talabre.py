#!/usr/bin/env python3
"""
Procesa el proyecto TALABRE (Codelco) y escribe datos_talabre.json, que alimenta
la pestaña Talabre del panel y la PPT.

Uso (cada semana, con los dos archivos del corte):

    python3 talabre.py \
        --status /ruta/STATUS_SUBSISTEMAS_TALABRE.xlsx \
        --dt     /ruta/Detalle_de_TerminacionesBesalco.xlsx

Opcional:
    --hoy 2026-08-03     fecha de referencia para verificar los atrasos
                         (por defecto, el día en que se corre el script)

------------------------------------------------------------------------------
DE DÓNDE SALE CADA DATO
------------------------------------------------------------------------------
Las columnas se resuelven POR NOMBRE DE ENCABEZADO, no por posición, y la fila
del encabezado se detecta sola. Los dos archivos ya cambiaron de layout una vez
—el de subsistemas insertó tres columnas de protocolos y el de DT pasó su
encabezado a la fila 9—, así que fijar índices los volvería a romper.

STATUS · hoja «STATUS» — se buscan estos encabezados:
    ÁREA · SUBSISTEMAS · RESPONSABLE · CAMINATA 1 · CAMINATA 2 · ALCANCE ·
    % PEC · DT P1 · DT P2 · PENDIENTES CONSTRUCTIVO
    La columna ÁREA viene con celdas combinadas: el valor se arrastra hacia
    abajo hasta que aparece otro.
STATUS · hoja «RESUMEN» — totales que declara el propio archivo, contra los que
    se contrasta el cálculo. Es OPCIONAL: si no viene, se pierde ese contraste
    y el script avisa.

DT · hoja «DT» — se buscan estos encabezados:
    N° SUBSISTEMA · NOMBRE SISTEMA · ÁREA · PRIORIDADES · FECHA DE EMISION ·
    FECHA DE COMPROMISO DE CIERRE · FECHA DE CIERRE · ID EXTERNO · CAMINATA ·
    DISC.   (y, si el archivo las trae, STATUS y DIAS ATRASO)

------------------------------------------------------------------------------
REGLAS DE CLASIFICACIÓN
------------------------------------------------------------------------------
ESTADO del DT — se calcula con la MISMA regla que el resto de los proyectos:
        Cerrado  = tiene fecha de cierre
        Atrasado = sin fecha de cierre y con fecha de compromiso ya vencida
        Abierto  = el resto
    Los abiertos sin fecha de compromiso no se dan por atrasados: se informan
    aparte. Si el archivo trae su propia columna STATUS (el registro anterior la
    traía), manda esa y el script avisa de los registros donde no coincidan.

ÁREAS — el panel trabaja con las 9 áreas del proyecto. Los dos archivos abren
    los pozos uno a uno (PBO-15, PBBR-02, TB-01…): se agrupan en POZOS, igual
    que hacía la hoja STATUS antes de abrirlos. «ADUCCIÓN» se rotula
    «IMPULSIÓN ADUCCIÓN». LÍNEAS IMPULSIÓN y PQS son áreas propias aunque
    cuelguen del sistema «Pozos Barrera Hidráulica»: agruparlas en POZOS —como
    hacía la versión anterior, que leía el sistema y no el área— escondía 296
    detalles bajo un área que no es la suya.

CAMINATAS — se identifican por NÚMERO. En la hoja STATUS:
    «SI» = realizada · «NO» o vacío = sin programar
    una fecha AÚN POR LLEGAR = programada en plazo
    una fecha YA PASADA = vencida (se agendó y no se hizo: sí es incumplimiento)
    OJO: la hoja RESUMEN publica «C1/C2 Prog.», que suma las realizadas MÁS las
    programadas de la semana. Este panel las informa por separado, porque una
    caminata agendada no es una caminata hecha. El contraste queda documentado
    en el control de calidad del dato.

CARPETAS — Talabre no maneja estados de aprobación como los otros proyectos:
    lleva un % de avance por subsistema (% PEC). Se reporta como avance, con la
    distribución por tramos, y NO se traduce a «entregadas» para no inventar un
    concepto que el proyecto no usa. El propio archivo declara además cuántas
    están en revisión del cliente.

DISCIPLINAS — se unifican los nombres del proyecto con los del resto:
    CANERIAS -> Piping · CIVIL y MOVIMIENTO DE TIERRAS -> Obras Civiles
    ELECTRICOS -> Eléctrica · INSTRUMENTACION -> Instrumentación y Control
"""

import argparse
import hashlib
import json
import re
import sys
import unicodedata
import warnings
from collections import Counter, defaultdict
from datetime import datetime
from math import floor
from pathlib import Path

import historial_cierre

warnings.filterwarnings("ignore")

# La apertura de los Excel vive en `qaqc_excel.py`, en la raíz del repositorio:
# descarta los estilos con nombre —que en el REPORTE_GERENCIAL son 11 de sus 12
# MB— y abre en modo read_only, con lo que un corte pasa de ~30 s a ~5 s. Si el
# módulo se copia suelto a otra parte, se cae a la apertura normal de openpyxl y
# todo sigue funcionando, solo que más lento.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
try:
    from qaqc_excel import libro, hoja        # noqa: F401
except ImportError:
    try:
        from openpyxl import load_workbook
    except ImportError:
        sys.exit("Falta openpyxl.  Instálalo con:  pip install openpyxl")

    def libro(ruta, **kw):
        kw.setdefault("data_only", True)
        p = Path(ruta)
        if not p.exists():
            sys.exit(f"No existe el archivo: {p}")
        return load_workbook(p, **kw)

    def hoja(wb, nombre, ruta):
        if nombre not in wb.sheetnames:
            sys.exit(f"«{Path(ruta).name}» no trae la hoja «{nombre}». "
                     f"Trae: {', '.join(wb.sheetnames[:8])}")
        return wb[nombre]


AQUI = Path(__file__).resolve().parent

PROYECTO = {
    "id": "TALABRE",
    "nombre": "Talabre",
    "descripcion": "Captación de agua, pozos y estaciones de bombeo",
    # Código y cliente tal como los escribe el módulo de Protocolos.
    "codigo": "P2407",
    "cliente": "CODELCO",
    "contrato": "4600029355",
}

DISCIPLINAS = ["Obras Civiles", "Piping", "Eléctrica",
               "Instrumentación y Control", "Estructura"]
DISC_CORTA = {"Instrumentación y Control": "Instr. y Control"}

DISC_MAP = {
    "civil": "Obras Civiles",
    "movimiento de tierras": "Obras Civiles",
    "oo.cc": "Obras Civiles",
    "canerias": "Piping",
    "piping": "Piping",
    "electricos": "Eléctrica",
    "electrica": "Eléctrica",
    "instrumentacion": "Instrumentación y Control",
    "instrumentacion y control": "Instrumentación y Control",
    "estructura": "Estructura",
}

# Estados que trae la propia columna STATUS del cuadro de DT.
CERRADO, ABIERTO, ATRASADO = "Cerrado", "Abierto", "Atrasado"

# Tramos del % PEC de la carpeta.
TRAMOS_PEC = [("95% o más", 0.95), ("80% a 95%", 0.80), ("Bajo 80%", 0.0)]

avisos = []


def norm(v):
    """Minúsculas, sin tildes, sin espacios sobrantes."""
    if v is None:
        return ""
    s = str(v).strip().lower()
    s = "".join(c for c in unicodedata.normalize("NFD", s)
                if unicodedata.category(c) != "Mn")
    return " ".join(s.split())


def disciplina(v):
    d = DISC_MAP.get(norm(v))
    if d:
        return d
    if v not in (None, ""):
        avisos.append(f"Disciplina no reconocida: «{v}» — se agrupa en «Otras»")
    return "Otras"


def prioridad(v):
    """Acepta «P1», «P1A»… y también el dígito suelto («1», 1) del registro nuevo."""
    s = norm(v).upper().replace(" ", "")
    m = re.match(r"^P?(\d)", s)
    if m:
        return "P" + m.group(1)
    if s in ("", "SINASIGNAR"):
        return "Sin asignar"
    avisos.append(f"Prioridad no reconocida: «{v}» — se agrupa en «Sin asignar»")
    return "Sin asignar"


def pct1(a, b):
    """Porcentaje con 1 decimal, redondeando .5 hacia arriba (igual que el panel)."""
    if not b:
        return 0.0
    return floor(1000.0 * a / b + 0.5) / 10.0


def as_fecha(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, str) and v.strip():
        for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d"):
            try:
                return datetime.strptime(v.strip(), fmt)
            except ValueError:
                pass
    return None


# Las dos fuentes abren los pozos uno a uno (PBO-15, PBBR-02, PBN-01, TB-01…).
# El panel los agrupa en POZOS, que es el área con la que siempre se reportó.
POZOS_RE = re.compile(r"^(pbo|pbbr|pbn|tb)[\s-]")


def area_canon(v):
    """Área tal como la reporta el panel: pozos agrupados y rótulos unificados."""
    if v in (None, ""):
        return "Sin área"
    a = str(v).strip()
    na = norm(a)
    if na == "aduccion":
        return "IMPULSIÓN ADUCCIÓN"
    if POZOS_RE.match(na):
        return "POZOS"
    return a


def encabezado(ws, requeridas, max_filas=15):
    """Busca la fila que contiene todas las columnas requeridas y devuelve
    (n_fila, {nombre_norm: índice}). Los dos archivos ya movieron su encabezado
    de fila una vez; fijarlo a mano los volvería a romper."""
    for nf, fila in enumerate(ws.iter_rows(min_row=1, max_row=max_filas,
                                           values_only=True), 1):
        cols = {}
        for i, v in enumerate(fila):
            if v not in (None, ""):
                cols[norm(v).rstrip(".")] = i
        if all(r in cols for r in requeridas):
            return nf, cols
    sys.exit(f"No se encontró el encabezado con {requeridas} en la hoja «{ws.title}»")


def _pendientes_dt(ws, subs, avisos):
    """Pendientes de DT que declara la hoja «DT» del libro de PROTOCOLIZACIÓN.

    Es el ÚNICO corte de DT que llega todas las semanas: el registro
    (`Detalle_de_Terminaciones`) no se emite desde el 02-11-2026 y su bloque se
    conserva. Esta hoja trae solo los PENDIENTES, con subsistema y prioridad, así
    que de aquí sale el abierto por área y por prioridad al día del corte,
    mientras que total y cerrados siguen saliendo del registro.

    El subsistema viene con el prefijo del sistema —«SWP-1-3716E-06-001» contra
    «3716E-06-001» en la hoja STATUS—: se cruza por el código, y si no cruza se
    cae a la UBICACIÓN, que para los pozos trae el pozo (PBO-17) y `area_canon`
    agrupa en POZOS. Lo que no cruza por ninguna de las dos vías se declara.
    """
    nf, c = encabezado(ws, ["subsistema", "prioridades"], max_filas=10)
    iSub, iPrio = c["subsistema"], c["prioridades"]
    iUbic = next((c[n] for n in ("ubicacion", "ubicación") if n in c), None)

    mapa = {norm(s["id"]): s["area"] for s in subs}

    def area_de(v, ubic):
        k = norm(v)
        if k in mapa:
            return mapa[k]
        k2 = re.sub(r"^swp[\s-]*\d*[\s-]*", "", k)
        if k2 in mapa:
            return mapa[k2]
        if ubic not in (None, ""):
            return area_canon(ubic)
        return None

    porArea, porPrio, sin, total = {}, {}, [], 0
    for f in ws.iter_rows(min_row=nf + 1, values_only=True):
        if f[iSub] in (None, ""):
            continue
        total += 1
        pr = prioridad(f[iPrio])
        porPrio[pr] = porPrio.get(pr, 0) + 1
        a = area_de(f[iSub], f[iUbic] if iUbic is not None else None)
        if a is None:
            sin.append(str(f[iSub]).strip())
            a = "Sin área"
        d = porArea.setdefault(a, {})
        d[pr] = d.get(pr, 0) + 1
    if sin:
        avisos.append(
            f"{len(set(sin))} subsistemas de la hoja «DT» no cruzan con el listado de "
            f"STATUS ni traen ubicación: su pendiente queda en «Sin área» "
            f"({', '.join(sorted(set(sin))[:3])})")
    return {"total": total, "porPrioridad": porPrio, "porArea": porArea,
            "sinMapear": sorted(set(sin))}


# =============================================================================
# 1) STATUS — subsistemas, caminatas y avance de carpeta
# =============================================================================
def _ffill(fila):
    """Encabezado combinado: el grupo solo está en la primera columna del tramo."""
    out, ult = [], ""
    for v in fila:
        if v not in (None, ""):
            ult = norm(v)
        out.append(ult)
    return out


def leer_resumen_nuevo(ws):
    """Hoja «Resumen» del libro de PROTOCOLIZACIÓN, por encabezado.

    Desde el corte 23-11-2026 el proyecto manda un solo libro y su hoja de
    resumen cambió de nombre y de estructura: ahora declara C1 / C2 / C1+C2 con
    Total · Realizadas · Pendiente · %Realizado por área, más un bloque de PEC.
    Se resuelve por encabezado, no por posición: leerla por columna fija dio en
    Desaladora un panel con las 95 carpetas «Sin entregar».
    """
    filas = list(ws.iter_rows(values_only=True))
    nf = next((i for i, f in enumerate(filas)
               if any(norm(v) == "area" for v in f) and
                  any(norm(v) == "realizadas" for v in f)), None)
    if nf is None:
        return None
    grupos = _ffill(filas[nf - 1]) if nf else []
    iArea = next(i for i, v in enumerate(filas[nf]) if norm(v) == "area")
    campos = {}
    for i, v in enumerate(filas[nf]):
        g = grupos[i] if i < len(grupos) else ""
        if v not in (None, ""):
            campos[f"{g}|{norm(v)}"] = i
    val = lambda f, k: (f[campos[k]] if k in campos and campos[k] < len(f) else None)
    out = {"areas": {}, "total": None}
    for f in filas[nf + 1:]:
        a = str(f[iArea]).strip() if iArea < len(f) and f[iArea] else ""
        if not a:
            break
        fila = {"subs": val(f, "c1|total"),
                "c1Real": val(f, "c1|realizadas"), "c1Total": val(f, "c1|total"),
                "c2Real": val(f, "c2|realizadas"), "c2Total": val(f, "c2|total")}
        if norm(a) == "total":
            out["total"] = fila
        else:
            out["areas"][a] = fila

    # Bloque de PEC: su encabezado es la fila con «Total PEC» y los valores van
    # en la siguiente. El bloque de TOP, más abajo, tiene los mismos rótulos:
    # se distingue por «Total PEC» y no por su posición.
    for i, f in enumerate(filas):
        if not any(norm(v) == "total pec" for v in f):
            continue
        idx = {norm(v): j for j, v in enumerate(f) if v not in (None, "")}
        if i + 1 >= len(filas):
            break
        vf = filas[i + 1]
        g = lambda k: (vf[idx[k]] if k in idx and idx[k] < len(vf) else None)
        pec = {
            "totalPec": g("total pec"),
            "enRevision": g("carpetas en rev. codelco"),
            "enRevisionBsmt": g("carpeta en rev. bsmt"),
            "diasRevPromedio": g("promedio dias en rev. codelco"),
            "diasRevMaximo": g("mayor cant. dias en rev. codelco"),
            "sobre95": g("carpetas >= 95%") or g("carpetas ≥ 95%"),
            "en100": g("carpetas 100%"),
        }
        if out["total"] is None:
            out["total"] = {}
        out["total"].update({k: v for k, v in pec.items() if v is not None})
        break
    return out


def leer_status(ruta, hoy):
    wb = libro(ruta)
    ws = hoja(wb, "STATUS", ruta)
    nf, c = encabezado(ws, ["area", "subsistemas", "caminata 1", "caminata 2", "% pec"])
    col = lambda *nombres: next((c[n] for n in nombres if n in c), None)
    iSub, iArea = c["subsistemas"], c["area"]
    iC1, iC2, iPec = c["caminata 1"], c["caminata 2"], c["% pec"]
    iResp = col("responsable revision", "responsable revisión", "responsable")
    iAlc = col("alcance")
    # Recepción del listado de llaves: hito del traspaso, uno por subsistema.
    # Opcional —si el libro deja de traerlo, el panel lo omite en vez de
    # publicar ceros, que se leerían como un retroceso.
    iLlaves = col("recepcion listado llaves", "recepción listado llaves")
    iP1, iP2 = col("dt p1"), col("dt p2")
    iObs = col("pendientes constructivo", "observaciones")

    def estado_cam(v):
        """SI = realizada · fecha por llegar = programada en plazo ·
        fecha ya pasada = vencida (se agendó y no se hizo) · NO o vacío = sin programar."""
        f = v if isinstance(v, datetime) else as_fecha(v)
        if f:
            return ("Programada", f) if f >= hoy else ("Vencida", f)
        s = norm(v)
        if s in ("si", "sí"):
            return "Realizada", None
        if s in ("no", ""):
            return "Pendiente", None
        avisos.append(f"Estado de caminata no reconocido: «{v}» — se cuenta como pendiente")
        return "Pendiente", None

    subs, corte, area = [], None, "Sin área"
    for f in ws.iter_rows(min_row=nf + 1, values_only=True):
        if f[iSub] in (None, ""):
            continue
        if f[iArea] not in (None, ""):        # la columna viene con celdas combinadas
            area = area_canon(f[iArea])
        e1, d1 = estado_cam(f[iC1])
        e2, d2 = estado_cam(f[iC2])
        for d in (d1, d2):
            if d and (corte is None or d > corte):
                corte = d
        subs.append({
            "id": str(f[iSub]).strip(),
            "area": area,
            "resp": str(f[iResp]).strip() if iResp is not None and f[iResp] else "",
            "alcance": str(f[iAlc]).strip() if iAlc is not None and f[iAlc] else "",
            "cam": {1: e1, 2: e2},
            "fechaCam": {1: d1.strftime("%d-%m-%Y") if d1 else None,
                         2: d2.strftime("%d-%m-%Y") if d2 else None},
            "pec": f[iPec] if isinstance(f[iPec], (int, float)) else None,
            "dtP1": int(f[iP1]) if iP1 is not None and isinstance(f[iP1], (int, float)) else 0,
            "dtP2": int(f[iP2]) if iP2 is not None and isinstance(f[iP2], (int, float)) else 0,
            "obs": str(f[iObs]).strip() if iObs is not None and f[iObs] else "",
            # El libro lo trae como booleano; «SI»/«X» se aceptan por si cambia.
            "llaves": (None if iLlaves is None
                       else (f[iLlaves] is True
                             or norm(f[iLlaves]) in ("si", "x", "verdadero", "true"))),
        })

    # Totales que declara el propio archivo, para contrastarlos. La hoja RESUMEN
    # dejó de venir en el archivo nuevo: si no está, se pierde ese contraste.
    declarado = {"areas": {}, "total": None}
    hRes = next((n for n in wb.sheetnames if norm(n) == "resumen"), None)
    nuevo = None
    if hRes is not None:
        nuevo = leer_resumen_nuevo(wb[hRes])
    if nuevo is not None:
        declarado = nuevo
    elif hRes is not None:
        for r in wb[hRes].iter_rows(min_row=3, max_row=12, values_only=True):
            vals = [r[i] for i in range(2, 8)]
            if not any(isinstance(v, (int, float)) for v in vals):
                continue
            fila = {"subs": r[2], "c1": r[3], "c2": r[4],
                    "sobre80": r[5], "sobre95": r[6], "enRevision": r[7]}
            if r[1]:
                declarado["areas"][str(r[1]).strip()] = fila
            else:
                declarado["total"] = fila
    if hRes is None:
        avisos.append("El archivo de STATUS no trae la hoja «Resumen»: se pierde "
                      "el contraste contra los totales que declaraba el proyecto")

    # La hoja «DT» del mismo archivo es el extracto de pendientes: contrasta
    # cuántos abiertos declara el proyecto Y, desglosado por área y prioridad, es
    # la única vía de publicar el abierto al día del corte mientras el registro
    # de detalles no se emite (ver `_pendientes_dt`).
    declarado["dtAbiertos"] = None
    declarado["dtPend"] = None
    hDT = next((n for n in wb.sheetnames if norm(n) == "dt"), None)
    if hDT is not None:
        declarado["dtPend"] = _pendientes_dt(wb[hDT], subs, avisos)
        declarado["dtAbiertos"] = declarado["dtPend"]["total"]
    else:
        avisos.append("El libro no trae la hoja «DT»: se pierde el pendiente por "
                      "área y prioridad al día del corte")
    return corte, subs, declarado


# =============================================================================
# 2) Registro de DT — detalles de terminación
# =============================================================================
def leer_dt(ruta, hoy):
    wb = libro(ruta)
    ws = hoja(wb, "DT", ruta)
    nf, c = encabezado(ws, ["n° subsistema", "prioridades", "caminata", "disc",
                            "fecha de compromiso de cierre", "fecha de cierre"])
    col = lambda *nombres: next((c[n] for n in nombres if n in c), None)
    iSub, iPrio, iCam, iDisc = c["n° subsistema"], c["prioridades"], c["caminata"], c["disc"]
    iComp, iCierre = c["fecha de compromiso de cierre"], c["fecha de cierre"]
    iArea, iId = col("área", "area"), col("id externo")
    iSt, iDias = col("status"), col("dias atraso")
    iEmi = col("fecha de emision", "fecha de emisión")
    ultimaEmision = None
    if iSt is None:
        avisos.append("El registro de DT no trae columna STATUS: el estado se calcula "
                      "con la regla homologada (cerrado = con fecha de cierre; "
                      "atrasado = abierto con compromiso vencido)")

    items, incoherentes = [], []
    for f in ws.iter_rows(min_row=nf + 1, values_only=True):
        if f[iSub] in (None, "") and (iId is None or f[iId] in (None, "")):
            continue
        comp, cierre = as_fecha(f[iComp]), as_fecha(f[iCierre])

        if iSt is not None:
            # El archivo trae su STATUS: manda él, pero se verifica que respete
            # la misma regla que usamos en los otros proyectos.
            st = str(f[iSt]).strip() if f[iSt] else ""
            if st not in (CERRADO, ABIERTO, ATRASADO):
                avisos.append(f"STATUS de DT no reconocido: «{f[iSt]}» — se cuenta como abierto")
                st = ABIERTO
            rid = str(f[iId]) if iId is not None else str(f[iSub])
            if st == ATRASADO and not (cierre is None and comp and comp < hoy):
                incoherentes.append(("marcado Atrasado sin compromiso vencido", rid))
            if st == ABIERTO and cierre is None and comp and comp < hoy:
                incoherentes.append(("abierto con compromiso vencido pero no marcado", rid))
            if st == CERRADO and cierre is None:
                incoherentes.append(("marcado Cerrado sin fecha de cierre", rid))
        else:
            st = CERRADO if cierre else (ATRASADO if comp and comp < hoy else ABIERTO)

        if iDias is not None and isinstance(f[iDias], (int, float)) and st == ATRASADO:
            dias = int(f[iDias])
        else:
            dias = (hoy - comp).days if st == ATRASADO and comp else None

        # La emisión más reciente del registro: es lo que permite detectar que
        # el archivo del corte viene más viejo que el de la semana pasada.
        if iEmi is not None:
            e = as_fecha(f[iEmi])
            if e and (ultimaEmision is None or e > ultimaEmision):
                ultimaEmision = e

        cam = re.sub(r"\D", "", str(f[iCam] or ""))
        items.append({
            "id": str(f[iId]).strip() if iId is not None and f[iId] else str(f[iSub]),
            "sub": str(f[iSub]).strip() if f[iSub] else "",
            "area": area_canon(f[iArea]) if iArea is not None else "Sin área",
            "disc": disciplina(f[iDisc]),
            "prio": prioridad(f[iPrio]),
            "estado": st,
            "cam": int(cam) if cam and int(cam) in (1, 2, 3) else 0,
            "diasAtraso": dias,
            "sinCompromiso": st in (ABIERTO, ATRASADO) and comp is None,
        })

    if incoherentes:
        c = Counter(m for m, _ in incoherentes)
        for m, n in c.items():
            avisos.append(f"{n} DT con estado inconsistente: {m}")
    return items, incoherentes, iSt is not None, ultimaEmision


# =============================================================================
# 3) Agregaciones
# =============================================================================
def resumir(items):
    ab = [i for i in items if i["estado"] in (ABIERTO, ATRASADO)]
    atr = [i for i in ab if i["estado"] == ATRASADO]
    return {
        "total": len(items),
        "cerrados": sum(1 for i in items if i["estado"] == CERRADO),
        "abiertos": len(ab),
        "atrasados": len(atr),
        "enPlazo": len(ab) - len(atr),
        "sinCompromiso": sum(1 for i in ab if i["sinCompromiso"]),
    }


def construir(corte, subs, declarado, items, incoherentes, hoy, estado_propio,
              ultima_emision=None, previo=None, conservar=()):
    """Arma el JSON del panel.

    `previo` es el JSON de la corrida anterior y `conservar` dice qué bloques
    salen de ahí en vez de recalcularse, porque su archivo no llegó:

      «status» — sin el archivo de STATUS se conservan subsistemas, caminatas
                 y avance PEC, y el resto se recalcula con el registro.
      «dt»     — sin el registro de detalles se conserva el bloque de DT, y
                 subsistemas, caminatas y avance PEC se recalculan con el
                 STATUS de este corte.

    Lo que se conserva queda declarado en `meta`, nunca presentado como dato de
    hoy. Ni una regla se duplica: desde aquí el código es el mismo para los
    tres caminos.
    """
    if "status" in conservar:
        areas = previo["areas"]
        caminatas, camArea = previo["caminatas"], previo["caminatasPorArea"]
        pendientes, carpetas = previo["caminatasPendientes"], previo["carpetas"]
        subsistemas = previo["subsistemas"]
        return _armar(corte, subsistemas, areas, caminatas, camArea, pendientes,
                      carpetas, declarado, items, incoherentes, hoy, estado_propio,
                      ultima_emision, previo, None, status_conservado=True,
                      llaves=previo.get("llaves"))

    areas = sorted({s["area"] for s in subs})

    # ---------- caminatas ----------
    # «Programada» es solo la agendada a una fecha AÚN POR LLEGAR. La que se
    # agendó y la fecha ya pasó sin marcarse realizada queda «Vencida»: esa sí
    # es exigible, porque descontarla escondería un incumplimiento real.
    caminatas = {}
    for n in (1, 2):
        caminatas[str(n)] = {
            "total": len(subs),
            "realizada": sum(1 for s in subs if s["cam"][n] == "Realizada"),
            "programada": sum(1 for s in subs if s["cam"][n] == "Programada"),
            "vencida": sum(1 for s in subs if s["cam"][n] == "Vencida"),
            "pendiente": sum(1 for s in subs if s["cam"][n] == "Pendiente"),
        }
        c = caminatas[str(n)]
        c["pct"] = pct1(c["realizada"], c["total"])
        # Avance sobre lo EXIGIBLE: se descuentan las agendadas a fecha futura,
        # que no son un incumplimiento al corte. Se guardan las dos cifras —la
        # del universo y la de lo exigible— porque miden cosas distintas y el
        # panel las muestra juntas: descontar no es esconder.
        c["exigible"] = c["total"] - c["programada"]
        c["pctExigible"] = pct1(c["realizada"], c["exigible"]) if c["exigible"] else 100.0

    camArea = {}
    for a in areas:
        sa = [s for s in subs if s["area"] == a]
        camArea[a] = {"subs": len(sa)}
        for n in (1, 2):
            camArea[a][str(n)] = {
                "total": len(sa),
                "realizada": sum(1 for s in sa if s["cam"][n] == "Realizada"),
                "programada": sum(1 for s in sa if s["cam"][n] == "Programada"),
                "vencida": sum(1 for s in sa if s["cam"][n] == "Vencida"),
                "pendiente": sum(1 for s in sa if s["cam"][n] == "Pendiente"),
                "exigible": len(sa) - sum(1 for s in sa if s["cam"][n] == "Programada"),
            }

    pendientes = sorted(
        [{"id": s["id"], "area": s["area"], "alcance": s["alcance"],
          "cam": n, "estado": s["cam"][n], "fecha": s["fechaCam"][n], "pec": s["pec"]}
         for s in subs for n in (2, 1) if s["cam"][n] != "Realizada"],
        key=lambda x: (x["cam"], x["estado"], x["area"], x["id"]))

    # ---------- carpetas (% PEC) ----------
    pecs = [s["pec"] for s in subs if isinstance(s["pec"], (int, float))]
    tramos = {}
    for i, (nom, piso) in enumerate(TRAMOS_PEC):
        techo = TRAMOS_PEC[i - 1][1] if i else 1.01
        tramos[nom] = sum(1 for p in pecs if piso <= p < techo)
    carpetas = {
        "tipo": "avance",
        "total": len(subs),
        "conDato": len(pecs),
        "promedio": pct1(sum(pecs), len(pecs)) if pecs else 0,
        # Carpetas TERMINADAS. Es el equivalente en Talabre de «aprobadas» en
        # Desaladora y Arqueros: el tramo «sobre 95%» dice cuántas están cerca,
        # no cuántas están listas, y sin esta cifra no se podía responder
        # cuántas hay al 100%. *Pedida por el usuario (01-12-2026).*
        "en100": sum(1 for p in pecs if p >= 1 - 1e-9),
        "sobre95": sum(1 for p in pecs if p >= 0.95),
        # El proyecto cuenta este tramo por el porcentaje REDONDEADO: un 94,6%
        # entra a su «≥95%». El panel publica el estricto, que es el que no
        # adelanta avance; el redondeado se guarda solo para contrastar con la
        # cifra que declara la hoja Resumen y que no cuadre no sea un misterio.
        # Umbral 94,5%: el proyecto redondea hacia arriba, como Excel. No se usa
        # round() de Python, que redondea 94,5 a 94 —al par más cercano— y dejaba
        # 3 subsistemas fuera, ni p*100+0.5, que en coma flotante da 94,99… para
        # un 0,945 exacto y los deja fuera igual.
        "sobre95Redondeado": sum(1 for p in pecs if p >= 0.945 - 1e-9),
        "sobre80": sum(1 for p in pecs if p >= 0.80),
        "bajo80": sum(1 for p in pecs if p < 0.80),
        "tramos": tramos,
        "enRevisionCliente": (declarado.get("total") or {}).get("enRevision"),
    }
    # De quién depende cada carpeta que falta, según «Responsable Revisión» del
    # detalle. Solo se publica si el libro lo trae para alguna: sin la columna,
    # un cero se leería como «nada en manos del cliente».
    porCerrar = [(s["area"], norm(s["resp"])) for s in subs
                 if isinstance(s["pec"], (int, float)) and s["pec"] < 1 - 1e-9]
    depende = lambda rs: {
        "cliente": sum(1 for r in rs if r == "cliente"),
        "besalco": sum(1 for r in rs if r == "besalco"),
        "sinResponsable": sum(1 for r in rs if r not in ("cliente", "besalco"))}
    if any(r in ("cliente", "besalco") for _, r in porCerrar):
        carpetas["porCerrarDe"] = depende([r for _, r in porCerrar])
        carpetas["porCerrarDeArea"] = {a: depende([r for x, r in porCerrar if x == a])
                                       for a in areas}
    carpetas["porArea"] = {}
    for a in areas:
        pa = [s["pec"] for s in subs if s["area"] == a and isinstance(s["pec"], (int, float))]
        carpetas["porArea"][a] = {
            "subs": sum(1 for s in subs if s["area"] == a),
            "promedio": pct1(sum(pa), len(pa)) if pa else 0,
            "en100": sum(1 for p in pa if p >= 1 - 1e-9),
            "sobre95": sum(1 for p in pa if p >= 0.95),
            "sobre80": sum(1 for p in pa if p >= 0.80),
            "bajo80": sum(1 for p in pa if p < 0.80),
        }
    carpetas["rezagados"] = sorted(
        [{"id": s["id"], "area": s["area"], "pec": round(100 * s["pec"], 1), "obs": s["obs"]}
         for s in subs if isinstance(s["pec"], (int, float)) and s["pec"] < 0.80],
        key=lambda x: x["pec"])

    # ---------- recepción del listado de llaves ----------
    # Es un hito de subsistema, no de carpeta: va en su propio bloque. El panel
    # lo omite si el libro no trae la columna. *Pedido del usuario
    # (21-12-2026): el 21-12 el proyecto completó los 108 que faltaban —las
    # ocho áreas de planta— y ninguna cifra publicada lo mostraba.*
    llaves = None
    if any(s["llaves"] is not None for s in subs):
        llaves = {"total": len(subs),
                  "recibidas": sum(1 for s in subs if s["llaves"]),
                  "porArea": {a: {"subs": sum(1 for s in subs if s["area"] == a),
                                  "recibidas": sum(1 for s in subs
                                                   if s["area"] == a and s["llaves"])}
                              for a in areas}}
        llaves["pct"] = pct1(llaves["recibidas"], llaves["total"])

    subsistemas = {"total": len(subs),
                   "porArea": {a: sum(1 for s in subs if s["area"] == a) for a in areas}}
    dtStatus = {"P1": sum(s["dtP1"] for s in subs),
                "P2": sum(s["dtP2"] for s in subs)}
    # `previo` viaja incluso por este camino: aquí el STATUS sí llegó, pero el
    # registro de DT puede no haber llegado y entonces su bloque se conserva.
    return _armar(corte, subsistemas, areas, caminatas, camArea, pendientes,
                  carpetas, declarado, items, incoherentes, hoy, estado_propio,
                  ultima_emision, previo, dtStatus, llaves=llaves)


def _bloque_dt(items):
    """Todo lo que sale del registro de detalles de terminación.

    Vive aparte para que el camino que CONSERVA este bloque —cuando el
    registro no llega— no tenga que repetir ni una de sus reglas.
    """
    prios = ["P1", "P2", "P3", "P4", "Sin asignar"]
    p1 = [i for i in items if i["prio"] == "P1"]
    p2 = [i for i in items if i["prio"] == "P2"]
    areasDT = sorted({i["area"] for i in items})

    dt = {
        "global": resumir(items),
        "porPrioridad": {p: resumir([i for i in items if i["prio"] == p]) for p in prios},
        "porDisciplina": {d: resumir([i for i in items if i["disc"] == d])
                          for d in DISCIPLINAS + ["Otras"] if any(i["disc"] == d for i in items)},
        "p1PorDisciplina": {d: resumir([i for i in p1 if i["disc"] == d])
                            for d in DISCIPLINAS + ["Otras"] if any(i["disc"] == d for i in p1)},
        "p1PorArea": {a: resumir([i for i in p1 if i["area"] == a]) for a in areasDT},
        # P2 en paralelo a P1: se gestionan las dos, con plazos distintos.
        # *Pedido del usuario (21-12-2026).*
        "p2PorArea": {a: resumir([i for i in p2 if i["area"] == a]) for a in areasDT},
        "p2PorDisciplina": {d: resumir([i for i in p2 if i["disc"] == d])
                            for d in DISCIPLINAS + ["Otras"] if any(i["disc"] == d for i in p2)},
        "porArea": {a: resumir([i for i in items if i["area"] == a]) for a in areasDT},
        "porCaminata": {},
        "prioridades": [p for p in prios if any(i["prio"] == p for i in items)],
    }
    for n in (1, 2, 3):
        sub = [i for i in items if i["cam"] == n]
        if sub:
            dt["porCaminata"][str(n)] = resumir(sub)

    # heatmap: abiertos (P1) por disciplina × caminata
    dt["heatmap"] = {
        "disc": [d for d in DISCIPLINAS + ["Otras"] if any(i["disc"] == d for i in p1)],
        "cam": [str(n) for n in (1, 2, 3) if any(i["cam"] == n for i in p1)],
    }
    dt["heatmap"]["vals"] = [
        [sum(1 for i in p1 if i["disc"] == d and i["cam"] == int(c)
             and i["estado"] in (ABIERTO, ATRASADO))
         for c in dt["heatmap"]["cam"]]
        for d in dt["heatmap"]["disc"]]

    # matriz disciplina × área de DT abiertos (alimenta el heatmap del panel)
    dt["matriz"] = {
        d: {a: sum(1 for i in items if i["disc"] == d and i["area"] == a
                   and i["estado"] in (ABIERTO, ATRASADO))
            for a in areasDT}
        for d in dt["porDisciplina"]}

    dias = sorted(i["diasAtraso"] for i in items if i["diasAtraso"])
    tr = Counter(">180 días" if d > 180 else "91-180 días" if d > 90
                 else "31-90 días" if d > 30 else "1-30 días" for d in dias)
    dt["antiguedad"] = {
        "tramos": {k: tr.get(k, 0) for k in
                   ["1-30 días", "31-90 días", "91-180 días", ">180 días"]},
        "max": dias[-1] if dias else 0,
        "mediana": dias[len(dias) // 2] if dias else 0,
    }

    porsub = defaultdict(list)
    for i in items:
        if i["estado"] in (ABIERTO, ATRASADO):
            porsub[i["sub"]].append(i)
    top = sorted(((s, resumir(v)) for s, v in porsub.items()),
                 key=lambda x: (-x[1]["atrasados"], -x[1]["abiertos"]))[:12]
    dt["topSubsistemas"] = [{"sub": s, **r} for s, r in top]
    return dt


def _envejecer(previo, hoy):
    """Antigüedad del atraso al día del corte cuando el registro de DT se conserva.

    El bloque conservado trae la antigüedad medida el día en que llegó el
    registro, y el informe la rotulaba con la fecha del corte: «el más antiguo
    lleva 150 días» se publicó igual cinco cortes seguidos, del 23-11 al 21-12.
    Un ítem que sigue abierto envejece un día por día, así que la mediana y el
    máximo se corren exactamente lo transcurrido. Eso vale mientras ningún
    abierto con fecha comprometida esté en plazo —si lo hubiera, podría haber
    vencido entre medio y faltaría en la cuenta—: en ese caso se conserva la
    medición original y se declara su fecha.

    Los tramos no se pueden correr sin el ítem a ítem: se dejan de publicar.
    """
    a = dict(previo["dt"]["antiguedad"])
    base = a.get("base") or {"mediana": a["mediana"], "max": a["max"],
                             "tramos": a["tramos"], "medidaAl": previo["meta"].get("corteDT")}
    g = previo["dt"]["global"]
    enPlazoConFecha = g["abiertos"] - g["atrasados"] - g.get("sinCompromiso", 0)
    if not base["max"] or not base["medidaAl"] or enPlazoConFecha:
        return {**base, "base": base}
    paso = (hoy - datetime.strptime(base["medidaAl"], "%d-%m-%Y")).days
    return {"mediana": base["mediana"] + paso, "max": base["max"] + paso,
            "tramos": base["tramos"] if paso == 0 else {}, "base": base}


def _armar(corte, subsistemas, areas, caminatas, camArea, pendientes, carpetas,
           declarado, items, incoherentes, hoy, estado_propio, ultima_emision,
           previo, dtStatus, status_conservado=False, llaves=None):
    """DT, control y semáforo. Único camino para los modos de carga."""
    # ---------- DT ----------
    # `items is None` = el corte llegó SIN el registro de detalles. El bloque de
    # DT se conserva del corte anterior y todo lo demás se recalcula con el
    # STATUS nuevo. No es un dato a ciegas: la hoja «DT» del libro de STATUS
    # declara cuántos pendientes tiene el proyecto HOY y el contraste de más
    # abajo la compara contra lo conservado. Si el proyecto cierra un DT, ese
    # contraste falla y avisa que el registro ya hace falta de verdad.
    dt_conservado = items is None
    if dt_conservado:
        dt = dict(previo["dt"])
        dt["antiguedad"] = _envejecer(previo, hoy)
    else:
        dt = _bloque_dt(items)

    # Pendientes al día del corte, por área y por prioridad, leídos de la hoja
    # «DT» del libro semanal. Viven APARTE de `dt`, que sale del registro:
    # mientras el registro no se emite, el lado abierto del registro envejece y
    # este es el único que se mueve cada semana. Por eso el panel publica el
    # abierto por área desde aquí y el total/cerrado desde el registro, diciendo
    # de dónde viene cada mitad en vez de mezclarlas en una sola cifra.
    dt["abiertosVivos"] = declarado.get("dtPend")

    # ---------- control de calidad del dato ----------
    # estadoPropio: si el registro trae su columna STATUS, la regla de atraso es
    # una VERIFICACIÓN; si no la trae, el estado se calcula con la regla y el
    # panel lo declara en vez de presentar un chequeo que no puede fallar.
    cprev = (previo or {}).get("control", {}) if dt_conservado else {}
    control = {
        "contraste": [],
        "dtConservado": dt_conservado,
        "incoherentes": cprev.get("incoherentes", 0) if dt_conservado else len(incoherentes),
        "estadoPropio": (cprev.get("estadoPropio", False) if dt_conservado
                         else estado_propio),
        # Fecha del DT más nuevo del registro. La usa actualizar_semana.py
        # para avisar si el archivo del corte trae datos más viejos que el
        # de la semana pasada.
        "ultimaEmisionDT": (cprev.get("ultimaEmisionDT") if dt_conservado
                            else (ultima_emision.strftime("%d-%m-%Y")
                                  if ultima_emision else None)),
    }
    tot = declarado.get("total") or {}
    if tot.get("subs") is not None:
        control["contraste"].append({
            "que": "Subsistemas", "declarado": str(tot["subs"]),
            "calculado": str(subsistemas["total"]),
            "ok": tot["subs"] == subsistemas["total"]})
    for n, key in ((1, "c1Real"), (2, "c2Real")):
        if tot.get(key) is not None:
            real = caminatas[str(n)]["realizada"]
            control["contraste"].append({
                "que": f"Caminata {n} realizadas", "declarado": str(tot[key]),
                "calculado": str(real), "ok": tot[key] == real})
    for n, key in ((1, "c1"), (2, "c2")):
        if tot.get(key) is not None:
            real = caminatas[str(n)]["realizada"]
            prog = caminatas[str(n)]["programada"]
            control["contraste"].append({
                "que": f"Caminata {n} — el RESUMEN publica «programadas»",
                "declarado": f"{tot[key]} programadas",
                "calculado": f"{real} realizadas + {prog} programadas",
                "ok": tot[key] <= real + prog,
                "nota": "el RESUMEN suma las agendadas de la semana; el panel las separa"})
    if tot.get("en100") is not None:
        control["contraste"].append({
            "que": "Carpetas al 100%", "declarado": str(tot["en100"]),
            "calculado": str(carpetas["en100"]),
            "ok": tot["en100"] == carpetas["en100"]})
        if tot["en100"] != carpetas["en100"]:
            avisos.append(f"Carpetas al 100%: la hoja Resumen declara {tot['en100']} "
                          f"y el detalle da {carpetas['en100']} — revisar")
    if tot.get("enRevision") is not None and carpetas.get("porCerrarDe"):
        mio = carpetas["porCerrarDe"]["cliente"]
        control["contraste"].append({
            "que": "Carpetas en revisión del cliente", "declarado": str(tot["enRevision"]),
            "calculado": str(mio), "ok": tot["enRevision"] == mio})
    if tot.get("sobre95") is not None:
        red = carpetas.get("sobre95Redondeado", carpetas["sobre95"])
        ok = tot["sobre95"] in (carpetas["sobre95"], red)
        control["contraste"].append({
            "que": "Carpetas sobre 95%", "declarado": str(tot["sobre95"]),
            "calculado": (f'{red} redondeando como el proyecto · '
                          f'{carpetas["sobre95"]} estricto, que es el que publica el panel'
                          if red != carpetas["sobre95"] else str(carpetas["sobre95"])),
            "ok": ok,
            "nota": ("el proyecto cuenta el tramo por el porcentaje redondeado; "
                     "el panel usa el valor estricto para no adelantar avance"
                     if red != carpetas["sobre95"] else None)})
        if not ok:
            avisos.append(f"Carpetas sobre 95%: la hoja Resumen declara {tot['sobre95']} "
                          f"y el detalle da {carpetas['sobre95']} estricto / {red} "
                          f"redondeado — revisar")
    if tot.get("sobre80") is not None:
        ok = tot["sobre80"] == carpetas["sobre80"]
        control["contraste"].append({
            "que": "Carpetas sobre 80%", "declarado": str(tot["sobre80"]),
            "calculado": str(carpetas["sobre80"]), "ok": ok})
        if not ok:
            avisos.append(f"Carpetas sobre 80%: el RESUMEN declara {tot['sobre80']} "
                          f"y el detalle da {carpetas['sobre80']} — revisar")

    # La hoja «DT» del archivo de STATUS es el extracto de pendientes del
    # proyecto: debe cuadrar con los abiertos del registro completo.
    if declarado.get("dtAbiertos") is not None:
        control["contraste"].append({
            "que": "DT abiertos (hoja DT del archivo de STATUS)",
            "declarado": str(declarado["dtAbiertos"]),
            "calculado": str(dt["global"]["abiertos"]),
            "ok": declarado["dtAbiertos"] == dt["global"]["abiertos"]})
        if declarado["dtAbiertos"] != dt["global"]["abiertos"]:
            avisos.append(f"El extracto de pendientes trae {declarado['dtAbiertos']} DT y el "
                          f"registro completo da {dt['global']['abiertos']} abiertos — revisar "
                          "si los archivos son del mismo corte")

    # El mismo extracto, desglosado: cada área y cada prioridad contra lo que da
    # el registro. Con el registro conservado este es el contraste que detecta
    # que el proyecto cerró algo y el bloque conservado ya no sirve.
    viv = declarado.get("dtPend")
    if viv:
        for pr in ("P1", "P2", "P3", "P4"):
            rv = dt["porPrioridad"].get(pr, {}).get("abiertos")
            if rv is None:
                continue
            sv = viv["porPrioridad"].get(pr, 0)
            control["contraste"].append({
                "que": f"DT {pr} abiertos — extracto del libro vs registro",
                "declarado": str(sv), "calculado": str(rv), "ok": sv == rv})
        areasViv = sorted(set(viv["porArea"]) | set(dt.get("porArea", {})))
        malas = []
        for a in areasViv:
            sv = sum(viv["porArea"].get(a, {}).values())
            rv = (dt.get("porArea", {}).get(a) or {}).get("abiertos", 0)
            if sv != rv:
                malas.append(f"{a} ({sv} contra {rv})")
        control["contraste"].append({
            "que": "DT abiertos por área — extracto del libro vs registro",
            "declarado": f"{len(areasViv)} áreas",
            "calculado": ("cuadran todas" if not malas else "; ".join(malas)),
            "ok": not malas})
        if malas:
            avisos.append("El pendiente por área del libro no cuadra con el registro en: "
                          + "; ".join(malas) + " — el registro de DT ya hace falta")

    # DT abiertos: la hoja STATUS lleva su propio conteo por subsistema.
    # Si cuadra con el registro se muestra como contraste OK; si no, va en
    # difDT, que el panel pinta como advertencia con su explicación.
    # Sin el archivo de STATUS no hay contra qué contrastar: `dtStatus` llega en
    # None y el contraste se omite en vez de inventar un cero que parecería un
    # descuadre de 36 y 63.
    rP1 = dt["porPrioridad"]["P1"]["abiertos"]
    rP2 = dt["porPrioridad"]["P2"]["abiertos"]
    control["difDT"] = []
    pares = () if dtStatus is None else (("P1", dtStatus["P1"], rP1),
                                         ("P2", dtStatus["P2"], rP2))
    for nom, sv, rv in pares:
        if sv != rv:
            control["difDT"].append({"prio": nom, "status": sv, "registro": rv})
        else:
            control["contraste"].append({
                "que": f"DT {nom} abiertos: hoja STATUS vs. registro",
                "declarado": str(sv), "calculado": str(rv), "ok": True})
    if control["difDT"]:
        avisos.append("La hoja STATUS y el registro de DT no cuadran en "
                      + ", ".join(d["prio"] for d in control["difDT"])
                      + " — el panel usa el registro de DT, que es la fuente ítem a ítem")

    control["subsEnStatus"] = subsistemas["total"]
    control["areasStatus"] = len(areas)
    # Las áreas que aparecen en el registro de DT salen del bloque de DT, que
    # puede venir conservado del corte anterior: se cuentan desde ahí.
    control["areasDT"] = len(dt.get("porArea", {}))
    control["dtSinCompromiso"] = dt["global"]["sinCompromiso"]

    # ---------- semáforo por área ----------
    # El avance de caminata se mide sobre lo EXIGIBLE, no sobre el universo: una
    # caminata con fecha agendada todavía por llegar no es un incumplimiento hoy.
    # Las agendadas se descuentan del denominador y se informan aparte, para que
    # descontarlas no equivalga a esconderlas.
    #   exigible = total − agendadas   (realizadas + las que ya debieron estar)
    # Regla pedida por Mauricio Rocha (31-07-2026) y aprobada por el usuario.
    # Un área SIN BASE —sin ningún detalle levantado y sin ninguna caminata
    # vigente realizada— no se puntúa: no hay nada medido todavía y pintarla del
    # mismo rojo que un frente con atrasos reales desinforma.
    semaforo = {}
    for a in areas:
        c2 = camArea[a]["2"]
        r = dt["p1PorArea"].get(a) or resumir([])
        cp = carpetas["porArea"][a]
        agendadas = c2.get("programada", 0)
        exigible = c2["total"] - agendadas
        avanceCam = pct1(c2["realizada"], exigible) if exigible else 100.0
        cierre = pct1(r["cerrados"], r["total"]) if r["total"] else 100.0
        # P2 puntúa con el mismo umbral que P1, sobre el peor de los dos.
        # *Cambio pedido por el usuario (21-12-2026), el mismo que en Arqueros.*
        # El registro conservado no trae `p2PorArea`, así que mientras no llegue
        # uno nuevo el P2 se mide por los abiertos del extracto del libro: hoy
        # son 0 en las nueve áreas y el semáforo no se mueve, pero un P2 abierto
        # que no se puede medir no puede seguir leyéndose «Al día».
        r2 = (dt.get("p2PorArea") or {}).get(a)
        cierre2 = pct1(r2["cerrados"], r2["total"]) if r2 and r2["total"] else 100.0
        atr2 = r2["atrasados"] if r2 else 0
        ab2 = ((dt.get("abiertosVivos") or {}).get("porArea", {}).get(a) or {}).get("P2", 0)
        peorCierre, peorAtr = min(cierre, cierre2), max(r["atrasados"], atr2)
        if r["total"] == 0 and c2["realizada"] == 0:
            est = ["nd", "Sin base al corte"]
        elif avanceCam < 60 or peorCierre < 50 or peorAtr > 20:
            est = ["crit", "Crítico"]
        elif (avanceCam < 90 or peorCierre < 90 or peorAtr > 5 or cp["bajo80"]
              or (r2 is None and ab2 > 0)):
            est = ["warn", "Atención"]
        else:
            est = ["good", "Al día"]
        semaforo[a] = est + [r, {"exigible": exigible, "agendadas": agendadas,
                                 "avanceExigible": avanceCam}]

    return {
        "meta": {
            **PROYECTO,
            # El corte de Talabre es la fecha de referencia con la que se
            # calculan los atrasos. La caminata agendada más lejana se guarda
            # aparte: es una fecha futura y no debe confundirse con el corte.
            "corte": hoy.strftime("%Y-%m-%d"),
            "corteTexto": hoy.strftime("%d-%m-%Y"),
            "hoy": hoy.strftime("%d-%m-%Y"),
            "ultimaAgenda": corte.strftime("%d-%m-%Y") if corte else None,
            # Cuando el corte llega sin el archivo de STATUS, los subsistemas,
            # las caminatas y el avance PEC conservan el dato de este corte
            # anterior. Se declara para que nadie lo lea como si fuera de hoy.
            "corteStatus": ((previo or {}).get("meta", {}).get("corteStatus")
                            or (previo or {}).get("meta", {}).get("corteTexto")
                            ) if status_conservado else None,
            # Y cuando llega sin el registro de detalles, es el bloque de DT el
            # que conserva el dato de este corte anterior.
            "corteDT": ((previo or {}).get("meta", {}).get("corteDT")
                        or (previo or {}).get("meta", {}).get("corteTexto")
                        ) if dt_conservado else None,
            "generado": datetime.now().strftime("%Y-%m-%d %H:%M"),
        },
        "subsistemas": subsistemas,
        "llaves": llaves,
        "areas": areas,
        "caminatas": caminatas,
        "caminatasPorArea": camArea,
        "caminatasPendientes": pendientes,
        "carpetas": carpetas,
        "dt": dt,
        "semaforo": semaforo,
        "control": control,
        "disciplinas": DISCIPLINAS,
        "discCorta": DISC_CORTA,
    }


MARCA_INI = "<!-- === TALABRE:INICIO ==="
MARCA_FIN = "<!-- === TALABRE:FIN === -->"


def inyectar_en_html(ruta_html, datos):
    """Reemplaza el bloque de datos de Talabre dentro de index.html."""
    if not ruta_html.exists():
        avisos.append(f"No se encontró {ruta_html.name}; solo se escribió el JSON.")
        return False
    html = ruta_html.read_text(encoding="utf-8")
    i, f = html.find(MARCA_INI), html.find(MARCA_FIN)
    if i == -1 or f == -1 or f < i:
        avisos.append(f"No se encontraron las marcas TALABRE en {ruta_html.name}; "
                      f"el panel quedó con los datos anteriores.")
        return False
    bloque = (
        MARCA_INI + " (bloque generado por talabre.py — no editar a mano) -->\n"
        "<script>\nconst TAL = "
        + json.dumps(datos, ensure_ascii=False, indent=1)
        + ";\n</script>\n"
    )
    ruta_html.write_text(html[:i] + bloque + html[f:], encoding="utf-8")
    return True


# =============================================================================
def aplicar_ajuste(datos, ruta_status):
    """Reparto cliente/BSMT de las carpetas por cerrar informado a mano.

    Vive en `ajustes_informados.json`, atado a la huella del libro que corrige:
    cuando llega un libro distinto deja de aplicarse solo, sin que nadie tenga que
    acordarse de borrarlo. Cambia QUIÉN tiene las carpetas, nunca cuántas faltan,
    y el reparto por área se retira porque el que trae el libro ya no suma.
    *Pedido por el usuario (28-12-2026).*
    """
    f = AQUI / "ajustes_informados.json"
    a = json.loads(f.read_text(encoding="utf-8")).get("talabre_carpetas") if f.exists() else None
    if not a or not ruta_status:
        return
    cp, faltan = datos["carpetas"], datos["carpetas"]["total"] - datos["carpetas"]["en100"]
    if hashlib.md5(Path(ruta_status).read_bytes()).hexdigest() != a["archivo_md5"]:
        print(f"\n  i  El ajuste de carpetas informado el {a['informado']} ya no se aplica: "
              f"llegó otro libro de Talabre y manda el libro")
        return
    if a["cliente"] + a["besalco"] != faltan:
        sys.exit(f"El ajuste informado de Talabre suma {a['cliente'] + a['besalco']} carpetas "
                 f"y faltan {faltan}: corregir ajustes_informados.json")
    libro = cp.get("porCerrarDe") or {}
    cp["ajuste"] = {"informado": a["informado"], "libro": libro}
    cp["porCerrarDe"] = {"cliente": a["cliente"], "besalco": a["besalco"], "sinResponsable": 0}
    cp.pop("porCerrarDeArea", None)
    for c in datos["control"]["contraste"]:
        if c["que"] == "Carpetas en revisión del cliente":
            c["calculado"] = f"{a['cliente']} publicado"
            c["nota"] = (f"reparto informado el {a['informado']}, a la espera del libro actualizado; "
                         f"el libro de este corte trae {libro.get('cliente')} y {libro.get('besalco')} en BSMT")
    texto = (f"Carpetas por cerrar: se publica el reparto informado el {a['informado']} "
             f"({a['cliente']} en revisión del cliente y {a['besalco']} en BSMT) y no el del libro "
             f"({libro.get('cliente')} y {libro.get('besalco')}). Se retira solo cuando llegue otro libro")
    avisos.append(texto)
    print(f"\n⚠  {texto}")


def main():
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    # El proyecto deja de emitir el STATUS por semanas enteras mientras sigue
    # mandando el registro de DT, que es la fuente ítem a ítem y la que mueve el
    # indicador. Sin este archivo el módulo se negaba a correr y el frente
    # quedaba con el corte viejo completo; ahora procesa el registro y conserva
    # —declarándolo— lo que solo sale del STATUS.
    ap.add_argument("--status", help="STATUS_SUBSISTEMAS_TALABRE.xlsx (si no llega, "
                                     "los subsistemas, caminatas y avance PEC "
                                     "conservan el corte anterior)")
    ap.add_argument("--dt", help="Detalle_de_TerminacionesBesalco.xlsx (si no llega, "
                                 "el bloque de DT conserva el del corte anterior)")
    ap.add_argument("--hoy", help="Fecha de referencia AAAA-MM-DD (por defecto, hoy)")
    args = ap.parse_args()

    hoy = datetime.strptime(args.hoy, "%Y-%m-%d") if args.hoy else \
        datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

    destino = AQUI / "datos_talabre.json"
    if not args.status and not args.dt:
        sys.exit("No se pasó ni --status ni --dt: no hay nada nuevo que cargar.")

    # Cualquiera de los dos archivos puede no llegar. El que falta conserva su
    # bloque del corte anterior y queda DECLARADO en meta; el que llega se
    # recalcula completo. Lo que no puede pasar es presentar lo conservado como
    # si fuera dato de hoy.
    previo, conservar = None, []
    if not args.status or not args.dt:
        if not destino.exists():
            sys.exit(f"Falta {'--status' if not args.status else '--dt'} y no hay "
                     f"datos_talabre.json previo: no hay de dónde conservar ese bloque.")
        previo = json.loads(destino.read_text(encoding="utf-8"))

    if not args.status:
        if "areas" not in previo or "caminatas" not in previo:
            sys.exit("El datos_talabre.json previo no tiene el esquema que genera este "
                     "script: pasa --status para rearmarlo completo.")
        conservar.append("status")
        corte, subs, declarado = None, [], {"areas": {}, "total": None}
        desde = previo["meta"].get("corteStatus") or previo["meta"].get("corteTexto")
        avisos.append(f"No se pasó --status: los subsistemas, las caminatas y el avance "
                      f"PEC conservan el dato del corte {desde}. Los DT, el control y el "
                      f"semáforo se calcularon con el registro de este corte.")
    else:
        corte, subs, declarado = leer_status(args.status, hoy)

    if not args.dt:
        if "dt" not in previo:
            sys.exit("El datos_talabre.json previo no trae el bloque de DT: pasa --dt "
                     "para rearmarlo.")
        conservar.append("dt")
        items, incoherentes, estado_propio, ultima_emision = None, [], False, None
        desdeDT = previo["meta"].get("corteDT") or previo["meta"].get("corteTexto")
        avisos.append(f"No se pasó --dt: el bloque de detalles de terminación conserva "
                      f"el dato del corte {desdeDT}. Si el libro de STATUS trae su hoja "
                      f"«DT», el control de cruce compara sus pendientes contra lo "
                      f"conservado: si no cuadran, el registro ya hace falta.")
    else:
        items, incoherentes, estado_propio, ultima_emision = leer_dt(args.dt, hoy)

    datos = construir(corte, subs, declarado, items, incoherentes, hoy, estado_propio,
                      ultima_emision, previo, conservar)
    q, cp0 = datos["dt"]["porPrioridad"], datos["carpetas"]
    aplicar_ajuste(datos, args.status)
    datos["historia"], datos["previo"] = historial_cierre.registrar(
        "TALABRE", hoy.strftime("%Y-%m-%d"), q.get("P1"), q.get("P2"),
        cp0.get("en100"), cp0["total"])

    destino.write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")
    inyectado = inyectar_en_html(AQUI / "index.html", datos)

    # ---------------- resumen en pantalla ----------------
    pc = lambda a, b: f"{pct1(a, b):.1f}%".replace(".", ",") if b else "—"
    m, S, C, CP, T = (datos["meta"], datos["subsistemas"], datos["caminatas"],
                      datos["carpetas"], datos["dt"])

    print("=" * 70)
    print(f"  {m['nombre'].upper()} — {m['descripcion']}")
    print(f"  {m['cliente']}   ·   contrato {m['contrato']}")
    print(f"  Corte: {m['corteTexto']}   ·   última caminata agendada: {m['ultimaAgenda'] or '—'}")
    print("=" * 70)

    print(f"\nSUBSISTEMAS: {S['total']} en {len(datos['areas'])} áreas")
    for a, n in sorted(S["porArea"].items(), key=lambda x: -x[1]):
        print(f"    {a:26s} {n:4d}")

    print("\nCAMINATAS")
    for n in ("1", "2"):
        c = C[n]
        print(f"  Caminata {n}: {c['realizada']}/{c['exigible']} exigibles ({pc(c['realizada'], c['exigible'])})"
              f" · {pc(c['realizada'], c['total'])} del universo · {c['programada']} programadas en plazo"
              f" · {c['vencida']} con agenda vencida · {c['pendiente']} sin programar")

    print(f"\nCARPETAS — avance PEC (Talabre no usa estados de aprobación)")
    print(f"  Promedio: {CP['promedio']}%".replace(".", ","))
    if CP.get("en100") is not None:
        print(f"  Al 100% (terminadas): {CP['en100']}/{CP['total']} "
              f"({pc(CP['en100'], CP['total'])})")
    for k, v in CP["tramos"].items():
        print(f"    {k:12s} {v:4d}")
    if CP["enRevisionCliente"] is not None:
        print(f"  En revisión del cliente (según el archivo): {CP['enRevisionCliente']}")
    if CP.get("porCerrarDe"):
        d = CP["porCerrarDe"]
        print(f"  Por cerrar: {d['cliente']} en revisión del cliente · {d['besalco']} en "
              f"manos de Besalco · {d['sinResponsable']} sin responsable")

    g = T["global"]
    L = datos.get("llaves")
    if L:
        print(f"\nRECEPCIÓN DEL LISTADO DE LLAVES: {L['recibidas']}/{L['total']} "
              f"({pc(L['recibidas'], L['total'])})")
        faltan = {a: v for a, v in L["porArea"].items() if v["recibidas"] < v["subs"]}
        if faltan:
            print("  pendientes por área: " +
                  " · ".join(f"{a} {v['subs']-v['recibidas']}" for a, v in sorted(faltan.items())))
    print(f"\nDETALLES DE TERMINACIÓN — {g['total']} registros")
    print(f"  Cerrados  {g['cerrados']:5d}  ({pc(g['cerrados'], g['total'])})")
    print(f"  Abiertos  {g['abiertos']:5d}  →  atrasados {g['atrasados']} · "
          f"en plazo {g['enPlazo']} ({g['sinCompromiso']} sin fecha de compromiso)")
    print(f"\n  {'':12s} {'total':>6s} {'cerr.':>6s} {'abie.':>6s} {'atras.':>7s} {'% cierre':>9s}")
    for p in T["prioridades"]:
        r = T["porPrioridad"][p]
        print(f"  {p:12s} {r['total']:6d} {r['cerrados']:6d} {r['abiertos']:6d} "
              f"{r['atrasados']:7d} {pc(r['cerrados'], r['total']):>9s}")
    print("\n  P1 por disciplina:")
    for d, r in sorted(T["p1PorDisciplina"].items(), key=lambda x: -x[1]["atrasados"]):
        print(f"    {d:26s} {r['total']:4d} tot · {r['abiertos']:3d} abiertos · "
              f"{r['atrasados']:3d} atrasados")
    a = T["antiguedad"]
    if a["max"]:
        print(f"\n  Antigüedad de los atrasados: mediana {a['mediana']} días · máximo {a['max']} días")
        print("   ", " · ".join(f"{k}: {v}" for k, v in a["tramos"].items() if v))

    K = datos["control"]
    print("\nCONTROL DE CRUCE")
    for c in K["contraste"]:
        print(f"  {'OK ' if c['ok'] else '≠  '} {c['que']}: declara {c['declarado']} · "
              f"calculado {c['calculado']}")
    for d in K["difDT"]:
        print(f"  ⚠  DT {d['prio']} abiertos: hoja STATUS {d['status']} · "
              f"registro DT {d['registro']} (el panel usa el registro)")
    if not K["estadoPropio"]:
        print("  i   El registro no trae columna STATUS: el estado se calculó con la regla "
              "homologada (atrasado = abierto con compromiso vencido)")
    elif K["incoherentes"]:
        print(f"  ⚠  {K['incoherentes']} registros con estado inconsistente respecto de sus fechas")
    else:
        print("  OK  Todos los DT respetan la regla: atrasado = abierto con compromiso vencido")

    if avisos:
        print("\n⚠  AVISOS — revisar antes de publicar:")
        for x in sorted(set(avisos))[:20]:
            print(f"   · {x}")

    print(f"\nEscritos: {destino.name}" + (", index.html (pestaña Talabre)" if inyectado else ""))


if __name__ == "__main__":
    main()
