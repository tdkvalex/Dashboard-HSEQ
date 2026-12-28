#!/usr/bin/env python3
"""
Procesa el proyecto DESALADORA (PV3 Ampliación Desaladora — AMSA/MLP) y escribe
datos_desaladora.json, que alimenta la pestaña Desaladora del panel y la PPT.

Uso (cada semana, con los dos archivos del corte):

    python3 desaladora.py \
        --reporte /ruta/REPORTE_GERENCIAL_AAAAMMDD.xlsx \
        --punch   /ruta/Listado_Puntos_Punch_Consolidado_AAAA_MM_DD.xlsx

Opcional:
    --hoy 2026-07-27     fecha de referencia para calcular atrasos
                         (por defecto, el día en que se corre el script)

------------------------------------------------------------------------------
DE DÓNDE SALE CADA DATO
------------------------------------------------------------------------------
REPORTE GERENCIAL · hoja «REPORTE GERENCIAL» (encabezado fila 10, datos fila 11+)
    col B  Subsistema/Facility        col D  Tipo (Operable/Facility/Componente)
    col E  Zona (Desaladora / EB-2)   col G  Caminata 1   col I  Caminata 2
    col K  Caminata 3                 col AG Estatus del certificado (carpeta)

PUNCH LIST · la hoja y las columnas se resuelven por NOMBRE de encabezado:
             el archivo ya cambió de formato una vez (ver COLS_PUNCH)
    col B  Nº Caminata      col G  Subsistema      col H  Disciplina
    col J  Categoría        col P  Fecha Requerida Cierre     col W  STATUS

------------------------------------------------------------------------------
REGLAS DE CLASIFICACIÓN
------------------------------------------------------------------------------
CATEGORÍA  — se homologa al dígito para poder comparar entre proyectos:
    P1A -> P1     P2B -> P2     P3C -> P3     P0 -> P0

ESTADO del punch — tres estados excluyentes:
    Cerrado    STATUS = CERRADO
    Atrasado   STATUS = ABIERTO  y  Fecha Requerida Cierre < hoy
    En plazo   STATUS = ABIERTO  y  Fecha Requerida Cierre >= hoy
    (los abiertos sin fecha requerida se informan aparte, no se dan por atrasados)

CAMINATA — el archivo trae el número con y sin ceros ('001' y '1'): se unifica
    al entero. En las caminatas del reporte gerencial, «Ejecutada» = realizada,
    «N/A» = no aplica a ese tipo de subsistema, vacío o «…...» = pendiente.

UNIVERSO — los subsistemas del proyecto son los Operables y los Facility (95 al
    corte: 80 + 15, tal como los declara la hoja «Resumen general»). Los
    «Componente» son entregas parciales de un subsistema que ya está contado, así
    que NO suman al universo: se informan aparte, con su estado. Ver
    FUERA_DEL_UNIVERSO.

CARPETA — estatus del Certificado de Entrega de Término de Construcción:
    Aprobada CC / Aprobada -> Aprobada        En Rev. AMSA -> En revisión
    Rechazada -> Rechazada                    Proceso BSMT -> En preparación
    vacío -> Sin entregar
    Se considera ENTREGADA al cliente desde que entra a revisión (o sea todas
    menos «En preparación» y «Sin entregar»).
"""

import argparse
import json
import re
import sys
import unicodedata
import warnings
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path

import historial_cierre
import movimiento_punch
import p1_uno_a_uno as p1x

warnings.filterwarnings("ignore")

# Abrir los Excel y publicar en el HTML es igual en los cuatro módulos: vive en la
# raíz, en `qaqc_excel.py` y `qaqc_html.py`.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import historico  # noqa: E402
from qaqc_excel import hoja, libro  # noqa: E402
from qaqc_html import inyectar  # noqa: E402

AQUI = Path(__file__).resolve().parent

PROYECTO = {
    "id": "DESALADORA",
    "nombre": "Desaladora",
    "descripcion": "PV3 Montaje Electromecánico — Ampliación Desaladora",
    # Código y cliente tal como los escribe el módulo de Protocolos, que es la
    # referencia de identidad de la suite. El mandante directo es Minera Los
    # Pelambres, del grupo Antofagasta Minerals.
    "codigo": "P2416",
    "cliente": "ANTOFAGASTA MINERALS",
    "contrato": "VPP-1001-03-CC-088",
}

# Orden fijo de disciplinas para gráficos y heatmap
DISCIPLINAS = ["Eléctrica", "Piping", "Obras Civiles",
               "Mecánica", "Estructura", "Instrumentación y Control"]
# «Otras» se publica cuando trae ítems: sin ella el desglose por disciplina
# sumaba menos que el total (218 de 219 P2 abiertos al 21-12-2026).
DISC_CORTA = {"Instrumentación y Control": "Instr. y Control",
              "Obras Civiles": "Obras Civiles"}

DISC_MAP = {
    "electrica": "Eléctrica",
    # El export nuevo del punch escribe la disciplina en masculino plural y
    # mete «ESTRUCTURAL» junto a «ESTRUCTURA». Sin estas dos, 221 ítems caían
    # en «Otras» y Eléctrica aparecía con 915 en vez de 1.135.
    "electricos": "Eléctrica",
    "electrico": "Eléctrica",
    "estructural": "Estructura",
    "piping": "Piping",
    "canerias": "Piping",
    "oo.cc": "Obras Civiles",
    "oocc": "Obras Civiles",
    "obras civiles": "Obras Civiles",
    "civil": "Obras Civiles",
    "mecanica": "Mecánica",
    "estructura": "Estructura",
    "instrumentacion": "Instrumentación y Control",
    "instrumentacion y control": "Instrumentación y Control",
}

CARPETA_MAP = {
    "": "Sin entregar",
    "aprobada": "Aprobada",
    "aprobada cc": "Aprobada",
    "en rev. amsa": "En revisión",
    "en rev amsa": "En revisión",
    "en revision amsa": "En revisión",
    "rechazada": "Rechazada",
    "proceso bsmt": "En preparación",
}
# Una carpeta cuenta como ENTREGADA al cliente desde que entra a revisión.
CARPETA_ENTREGADAS = {"En revisión", "Aprobada", "Rechazada"}
CARPETA_ORDEN = ["Aprobada", "En revisión", "Rechazada",
                 "En preparación", "Sin entregar"]

# Segunda etapa —precomisionamiento—: Caminata 3 y certificado PRECOM, que el
# proyecto llama carpeta TOP. La llevan solo los Operables, y la carpeta nace con
# la caminata: mientras no se camina no hay nada que iniciar.
# *Pedida por el usuario (28-12-2026).* Va APARTE de las carpetas de construcción:
# son dos certificados del mismo subsistema y sumarlos lo contaría dos veces.
TOP_ORDEN = ["Aprobada", "En revisión", "Rechazada", "En preparación", "Sin iniciar"]
TOP_MAP = {**CARPETA_MAP, "": "Sin iniciar", "n/a": None, "na": None, "no aplica": None}

ZONA_NOMBRES = {"Desaladora": "Planta Desaladora", "EB-2": "Estación de Bombeo 2"}

# Tipos que NO son subsistemas del universo. Un «Componente» es una entrega
# parcial de un subsistema que ya está en la lista —«0587-ESL-201 Comp 1» cuelga
# de «0587-ESL-201»—, así que contarlo suma dos veces el mismo alcance físico e
# infla el universo. Quedan fuera del conteo y se informan aparte, con su estado.
# Regla validada por el jefe de calidad del proyecto (30-07-2026) y respaldada
# por la hoja «Resumen general» del propio archivo, que declara 80 operables y
# 15 facility: el universo es 95, no 97.
FUERA_DEL_UNIVERSO = {"Componente"}

# Un componente se reconoce TAMBIÉN por su código, no solo por su tipo. En el
# reporte del 18-08-2026 los tres componentes seguían ahí —«0587-ESL-201 Comp 1»
# y compañía— pero el proyecto les cambió el tipo de «Componente» a «Operable»:
# la regla, que miraba solo el tipo, dejó de verlos y el universo pasó de 95 a
# 98 sin que nada avisara. El código es lo que no cambia, así que manda él y el
# reetiquetado se informa.
RE_COMPONENTE = re.compile(r"[\s\-_]+comp\.?\s*\d*\s*$", re.I)

avisos = []


def norm(v):
    """Minúsculas, sin tildes, sin espacios sobrantes."""
    if v is None:
        return ""
    s = str(v).strip().lower()
    s = "".join(c for c in unicodedata.normalize("NFD", s)
                if unicodedata.category(c) != "Mn")
    return " ".join(s.split())


# «En revisión» mezcla dos situaciones que no son lo mismo: la carpeta que está
# corrigiendo un rechazo y la que ya tenía una revisión aprobada y entró una
# nueva. El reporte solo lo distingue en el comentario del certificado, con una
# forma estable: «Rev <X> <Aprobada|Rechazada>. Se ingresa Rev <Y> <fecha>». Se
# mira lo que está ANTES de «se ingresa», que es el destino de la revisión
# anterior. El estatus publicado NO cambia —manda el documento, que es lo que ve
# el cliente—: esto se declara aparte, como subcondición.
# Criterio elegido por el usuario (23-11-2026).
RE_INGRESA = re.compile(r"\bse\s+ingresa\b")

REV_ANTERIOR_ORDEN = ["Aprobada", "Rechazada", "Sin declarar"]


def antecedente_revision(comentario):
    """Qué pasó con la revisión anterior de una carpeta que hoy está en revisión."""
    txt = norm(comentario)
    if not txt or not RE_INGRESA.search(txt):
        return "Sin declarar"
    antes = RE_INGRESA.split(txt)[0]
    if "aprobada" in antes:
        return "Aprobada"
    if "rechazada" in antes:
        return "Rechazada"
    return "Sin declarar"


def disciplina(v):
    d = DISC_MAP.get(norm(v))
    if d:
        return d
    if v not in (None, ""):
        avisos.append(f"Disciplina no reconocida: «{v}» — se agrupa en «Otras»")
    return "Otras"


def categoria(v):
    """P1A->P1, P2B->P2, P3C->P3, P0->P0."""
    s = norm(v).upper().replace(" ", "")
    m = re.match(r"^P(\d)", s)
    if m:
        return "P" + m.group(1)
    if s:
        avisos.append(f"Categoría no reconocida: «{v}» — se agrupa en «Sin categoría»")
    return "Sin categoría"


def num_caminata(v):
    """'001' y '1' son la misma caminata."""
    s = re.sub(r"\D", "", str(v or ""))
    return int(s) if s and int(s) in (1, 2, 3) else 0


def pct1(a, b):
    """Porcentaje con 1 decimal, redondeando .5 hacia arriba.

    Se evita round() de Python, que usa redondeo bancario (round(51.25,1) da
    51.2): el panel calcula en JavaScript con Math.round y daría 51,3. Así el
    panel, el JSON y la PPT muestran siempre la misma cifra.
    """
    if not b:
        return 0.0
    from math import floor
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


# =============================================================================
# 1) REPORTE GERENCIAL — subsistemas, caminatas y carpetas
# =============================================================================
# El REPORTE GERENCIAL tiene el encabezado en tres pisos —bloque (fila 8),
# grupo (fila 9) y campo (fila 10)— y el proyecto le agrega columnas: en el
# corte 15-09-2026 sumó un «RESUMEN TOTALES» al punch de la Caminata 1-2 y dos
# columnas al certificado, con lo que el estatus de carpeta se corrió de la 32 a
# la 35. Leído por posición, la 32 pasó a ser un total numérico: las 95 carpetas
# —36 de ellas aprobadas— aparecieron como «Sin entregar» y el panel habría
# publicado 0% de entrega. Por eso las columnas se resuelven por su encabezado.
FILAS_ENCABEZADO = (8, 9, 10)
# (clave «bloque|grupo|campo», cuál de sus apariciones). «AREA» —el código de
# área— y «Area» —la zona— tienen el mismo encabezado: se distinguen por orden.
COLS_REPORTE = {
    "area": ("||area", 0),          "sub":  ("||subsistema-facility", 0),
    "tipo": ("||tipo", 0),          "zona": ("||area", 1),
    "desc": ("||descripcion", 0),
    "cam1": ("||caminata 1", 0),
    "cam2": ("||caminata 2", 0),
    "cam3": ("||caminata 3", 0),
    "carpeta": ("|construccion|estatus", 0),
    "tarjeta": ("|construccion|tarjeta verde", 0),
}
# Opcionales: no entran en ningún cálculo, así que su ausencia se avisa y se
# sigue. Por eso van aparte de COLS_REPORTE, cuya falta detiene la lectura.
COLS_REPORTE_OPC = {
    "comentario": ("|construccion|comentarios crp", 0),
    "top": ("|precom|estatus", 0),
    "azul": ("|precom|tarjeta azul", 0),
    "comentarioTop": ("|precom|comentarios top", 0),
}


def _ffill(fila):
    """Encabezado combinado: el valor solo está en la primera columna del grupo."""
    out, ult = [], ""
    for v in fila:
        if v not in (None, ""):
            ult = norm(v)
        out.append(ult)
    return out


def cols_reporte(ws):
    """Columnas del REPORTE por encabezado. Devuelve None si falta alguna."""
    f8, f9, f10 = (next(ws.iter_rows(min_row=r, max_row=r, values_only=True), ())
                   for r in FILAS_ENCABEZADO)
    b8, b9 = _ffill(f8), _ffill(f9)
    # El bloque solo se usa para el punch; para lo demás basta grupo|campo, que
    # ya distingue CONSTRUCCIÓN de PRECOM sin depender de cómo titulen el bloque.
    llaves = {}
    for i, v in enumerate(f10):
        if v in (None, ""):
            continue
        llaves.setdefault(f"|{b9[i] if i < len(b9) else ''}|{norm(v)}", []).append(i)
    cols, faltan = {}, []
    for k, (llave, n) in COLS_REPORTE.items():
        idx = llaves.get(llave, [])
        if len(idx) > n:
            cols[k] = idx[n]
        else:
            faltan.append(f"{k} ({llave})")
    for k, (llave, n) in COLS_REPORTE_OPC.items():
        idx = llaves.get(llave, [])
        cols[k] = idx[n] if len(idx) > n else None
        if cols[k] is None:
            avisos.append(f"El REPORTE GERENCIAL no trae la columna {k} ({llave}): "
                          f"se sigue sin ella")
    if faltan:
        avisos.append("El REPORTE GERENCIAL no trae las columnas " + ", ".join(faltan) +
                      f" en el encabezado de las filas {FILAS_ENCABEZADO}; no se leyó")
        return None
    # Punch declarado por el reporte: cada bloque «PUNCH LIST …» con sus cuatro
    # categorías. Los «RESUMEN TOTALES» quedan fuera porque su grupo es «totales».
    CAT = {"p1a": "P1", "p2b": "P2", "p3c": "P3", "p0": "P0"}
    cols["punch"] = {c: {"a": [], "c": []} for c in CAT.values()}
    for i, v in enumerate(f10):
        g = b9[i] if i < len(b9) else ""
        b = b8[i] if i < len(b8) else ""
        if norm(v) in ("a", "c") and g in CAT and b.startswith("punch list"):
            cols["punch"][CAT[g]][norm(v)].append(i)
    return cols


def leer_reporte(ruta):
    wb = libro(ruta)
    ws = hoja(wb, "REPORTE GERENCIAL", ruta)

    corte = None
    for f in ws.iter_rows(min_row=1, max_row=9, values_only=True):
        for i, c in enumerate(f):
            if isinstance(c, str) and norm(c) == "fecha":
                for sig in f[i + 1:]:
                    if isinstance(sig, datetime):
                        corte = sig
                        break
    if corte is None:
        avisos.append("No se encontró la fecha de corte en el REPORTE GERENCIAL.")

    def estado_cam(v):
        s = norm(v)
        if s == "ejecutada":
            return "Realizada"
        if s in ("n/a", "na", "no aplica"):
            return "No aplica"
        if s == "" or s.startswith("…") or set(s) <= {".", "…", " "}:
            return "Pendiente"
        avisos.append(f"Estado de caminata no reconocido: «{v}» — se cuenta como pendiente")
        return "Pendiente"

    C = cols_reporte(ws)
    if C is None:
        sys.exit("El REPORTE GERENCIAL cambió de formato: revisar el encabezado.")
    col = lambda f, k: (f[C[k]] if C[k] is not None and C[k] < len(f) else None)

    subs, no_reconocidas = [], []
    for f in ws.iter_rows(min_row=max(FILAS_ENCABEZADO) + 1, max_row=181, values_only=True):
        if col(f, "sub") in (None, ""):
            continue
        est = norm(col(f, "carpeta"))
        carp = CARPETA_MAP.get(est)
        if carp is None:
            carp = "Sin entregar"
            no_reconocidas.append(str(col(f, "carpeta")).strip())
            bruto = col(f, "carpeta")
            avisos.append(f"Estatus de carpeta no reconocido: "
                          f"«{str(bruto).strip() if bruto not in (None, '') else ''}» "
                          f"— se cuenta como sin entregar")
        top = TOP_MAP.get(norm(col(f, "top")), "?") if C["top"] is not None else None
        if top == "?":
            top = "Sin iniciar"
            avisos.append(f"Estatus de carpeta TOP no reconocido: «{str(col(f, 'top')).strip()}» "
                          f"en {str(col(f, 'sub')).strip()} — se cuenta como sin iniciar")
        subs.append({
            "id": str(col(f, "sub")).strip(),
            "top": top, "tarjetaAzul": norm(col(f, "azul")) == "si",
            "revAnteriorTop": (antecedente_revision(col(f, "comentarioTop"))
                               if top == "En revisión" else None),
            "area": str(col(f, "area")).strip(),
            "tipo": (str(col(f, "tipo")).strip() if col(f, "tipo") else "Sin tipo"),
            "zona": (str(col(f, "zona")).strip() if col(f, "zona") else "Sin zona"),
            "desc": (str(col(f, "desc")).strip() if col(f, "desc") else ""),
            "cam": {1: estado_cam(col(f, "cam1")), 2: estado_cam(col(f, "cam2")),
                    3: estado_cam(col(f, "cam3"))},
            "carpeta": carp,
            "tarjetaVerde": norm(col(f, "tarjeta")) == "si",
            "revAnterior": (antecedente_revision(col(f, "comentario"))
                            if carp == "En revisión" else None),
        })

    # Un estatus raro suelto es un dato del proyecto; que no se reconozca ninguno
    # significa que se está leyendo la columna equivocada. Antes de este corte el
    # panel habría publicado las 95 carpetas «Sin entregar» —36 de ellas
    # aprobadas— sin más señal que un aviso por fila.
    if len(no_reconocidas) > max(3, len(subs) // 10):
        sys.exit(f"El estatus de carpeta no se reconoce en {len(no_reconocidas)} de "
                 f"{len(subs)} subsistemas (ej.: "
                 f"{', '.join(repr(x) for x in no_reconocidas[:4])}). "
                 f"Se está leyendo la columna equivocada: revisar el encabezado del "
                 f"REPORTE GERENCIAL antes de publicar.")

    # El propio archivo declara sus totales en «Resumen  general»: se leen para
    # contrastarlos con lo que calculamos y avisar si algo dejó de cuadrar.
    declarado = {}
    if "Resumen  general" in wb.sheetnames:
        rg = list(wb["Resumen  general"].iter_rows(min_row=1, max_row=45, values_only=True))
        etiqueta = None
        for fila in rg:
            txt = " ".join(norm(c) for c in fila if isinstance(c, str))
            if "caminatas 2 subsistemas" in txt:
                etiqueta = "Operable"
            elif "caminatas facility" in txt:
                etiqueta = "Facility"
            elif etiqueta and sum(1 for c in fila if isinstance(c, int)) >= 3:
                nums = [c for c in fila if isinstance(c, int)]
                declarado[etiqueta] = {"total": nums[0], "ejecutadas": nums[1]}
                etiqueta = None

    # Lo mismo para la segunda etapa, en «Resumen  TOP». Trae una caminata por zona
    # y los estatus como «etiqueta, número».
    if "Resumen  TOP" in wb.sheetnames:
        r, cam3 = Counter(), False
        for fila in wb["Resumen  TOP"].iter_rows(min_row=1, max_row=45, values_only=True):
            v = [c for c in fila if c not in (None, "")]
            for a, b in zip(v, v[1:]):
                if isinstance(a, str) and isinstance(b, int) and TOP_MAP.get(re.sub(r"\s*aprobadas cc$", "", norm(a))):
                    r[TOP_MAP[re.sub(r"\s*aprobadas cc$", "", norm(a))]] += b
            nums = [c for c in v if isinstance(c, int)]
            if any("caminatas 3 subsistemas" in norm(c) for c in v if isinstance(c, str)):
                cam3 = True
            elif cam3 and len(nums) >= 3 and nums[0] == nums[1] + nums[2]:
                r["cam3"] += nums[1]
                cam3 = False
        if r:
            declarado["_top"] = dict(r)

    # El reporte gerencial también lleva su propio conteo de punch por subsistema,
    # en un bloque por caminata. Se totaliza para contrastarlo con el punch list,
    # que es la fuente ítem a ítem. Los «RESUMEN TOTALES» del propio archivo no
    # entran: sumarían dos veces lo mismo.
    filas = [f for f in ws.iter_rows(min_row=max(FILAS_ENCABEZADO) + 1, max_row=181,
                                     values_only=True)
             if col(f, "sub") not in (None, "")]
    suma = lambda f, ix: sum(f[i] for i in ix if i < len(f) and isinstance(f[i], (int, float)))
    punch_rep = {}
    for cat, ix in C["punch"].items():
        punch_rep[cat] = {"abiertos": int(sum(suma(f, ix["a"]) for f in filas)),
                          "cerrados": int(sum(suma(f, ix["c"]) for f in filas))}
    declarado["_punch"] = punch_rep
    return corte, subs, declarado


# =============================================================================
# 2) PUNCH LIST — detalles de terminación
# =============================================================================
# Nombres con que cada columna del punch ha llegado hasta ahora. El primero que
# aparezca gana. Se buscan por nombre y no por posición porque el archivo YA
# cambió de formato: el export del 17-08-2026 22:13 llega con la hoja
# «Worksheet» en vez de «LISTADO PUNCH ITEMS», sin la columna «Foto» ni las de
# número de proyecto, y con sistema, subsistema, disciplina, categoría y fecha
# requerida corridas una o dos columnas. Con índices fijos, ese archivo se leía
# entero pero con los datos cambiados de sitio, sin que nada avisara.
COLS_PUNCH = {
    "num":   ("numero de punch sgc pao", "numero de punch"),
    "item":  ("punch item", "punch items", "punch itms"),
    "cam":   ("caminata", "nº caminata", "n° caminata", "no caminata", "n caminata"),
    "area":  ("sistema / facility", "sistema/facility", "sistema"),
    "sub":   ("subsistema", "codigo subsistema"),
    "disc":  ("disciplina",),
    "cat":   ("categoria",),
    "freq":  ("fecha requerida cierre", "fecha requerida de cierre"),
    "resp":  ("contratista responsable", "responsable"),
    "estado": ("status", "estado"),
    # Un ítem abierto con «Fecha Cierre Contratista» es el que Besalco ya ejecutó
    # y mandó a validar: falta la firma del cliente. Es lo que separa «en
    # revisión del cliente» de «en poder de BSMT».
    "cierreC": ("fecha cierre contratista",),
}
# Solo para el listado P1 uno a uno: si el formato no las trae, la celda va vacía.
COLS_DETALLE = {
    "desc": ("descripcion detalle de terminacion",), "tag": ("tag equipo",),
    "det": ("fecha deteccion",), "subNom": ("descripcion subsistema",), "seg": ("comentario seguimiento",),
}
# Sin estas no se puede leer la hoja; el resto se puede echar de menos y seguir.
PUNCH_MINIMO = ("item", "sub", "disc", "cat", "estado")


def hoja_punch(wb, ruta, max_filas=15):
    """Encuentra la hoja del punch y su encabezado por CONTENIDO.

    Devuelve (hoja, nº de fila del encabezado, {clave: índice}). Si hay VARIAS
    hojas con las columnas mínimas gana la emisión más nueva —la que declara la
    «Fecha de Emisión» más reciente— y, a igualdad, la que trae más ítems. Al
    corte 28-12-2026 el libro trajo la consolidada de siempre (3.598 ítems, sin
    fecha) y además «LISTADO PUNCH ITEMS 27.12», la emisión del 27-12 con 3.704:
    quedarse con la primera publicó una semana sin ítems nuevos cuando había 106.
    """
    halladas = []
    for ws in wb.worksheets:
        emision, hallada = None, None
        for nf, fila in enumerate(ws.iter_rows(min_row=1, max_row=max_filas,
                                               values_only=True), 1):
            enc = {norm(v).rstrip(".:"): i for i, v in enumerate(fila) if v not in (None, "")}
            if not enc:
                continue
            if any(k.startswith("fecha de emision") for k in enc):
                emision = next((as_fecha(v) for v in fila if as_fecha(v)), None)
            c = {}
            enc = {" ".join(k.split()): i for k, i in enc.items()}
            for clave, nombres in {**COLS_PUNCH, **COLS_DETALLE}.items():
                for n in nombres:
                    if n in enc:
                        c[clave] = enc[n]
                        break
            if all(k in c for k in PUNCH_MINIMO):
                hallada = (nf, c)
                break
        if hallada:
            nf, c = hallada
            n = sum(1 for f in ws.iter_rows(min_row=nf + 1, values_only=True)
                    if c["item"] < len(f) and f[c["item"]] not in (None, ""))
            halladas.append((emision or datetime.min, n, ws, nf, c))
    if halladas:
        halladas.sort(key=lambda x: (x[0], x[1]), reverse=True)
        emision, n, ws, nf, c = halladas[0]
        if len(halladas) > 1:
            fuera = ", ".join(f"«{h[2].title}» ({h[1]} ítems)" for h in halladas[1:])
            avisos.append(f"El libro de punch trae {len(halladas)} listados: se lee «{ws.title}» "
                          f"({n} ítems" + (f", emitido el {emision:%d-%m-%Y}" if emision != datetime.min else "")
                          + f") por ser el más nuevo y queda fuera {fuera}")
        faltan = [k for k in COLS_PUNCH if k not in c]
        if faltan:
            avisos.append(f"El punch list no trae columna para {', '.join(faltan)}: "
                          f"esos campos quedan vacíos")
        return ws, nf, c
    sys.exit(f"«{Path(ruta).name}» no parece un listado de punch: ninguna hoja trae "
             f"las columnas {', '.join(PUNCH_MINIMO)}. "
             f"Hojas: {', '.join(wb.sheetnames[:8])}")


def codigo(v, vacio):
    """Código de subsistema o área, sin la descripción que lo sigue.

    El export nuevo escribe «0583-WR-206 PRE-FILTROS UF 3» donde el anterior
    ponía solo «0583-WR-206», y el REPORTE GERENCIAL usa el código pelado: sin
    recortar, NINGÚN subsistema del punch cruzaba con el reporte y los 98
    aparecían como huérfanos. El código es el primer token; en el formato
    viejo el valor entero ya era el código, así que recortar no le hace nada.
    """
    t = str(v).strip() if v not in (None, "") else ""
    return t.split()[0] if t else vacio


# Un área es cuatro dígitos y una letra: «8280A». Al corte 30-11-2026 el punch
# trajo el MISMO sistema escrito también «8280-A SISTEMA SUBESTACIÓN
# ALIMENATCIÓN EB2» —con guion y con dos erratas— junto a «8280A SISTEMA DE
# SUBESTACIÓN ALIMENTACIÓN EB2». Sin unificar, el panel publicaba DOS áreas
# donde hay una: 8280A con 28 P1 y una «8280-A» recién aparecida con 23, que se
# lee como un área nueva del proyecto. El guion se quita; los códigos de
# SUBSISTEMA no pasan por aquí, que sí llevan guiones legítimos (8280-ESC-201).
RE_AREA_GUION = re.compile(r"^(\d+)-([A-Za-z])$")
_areas_unificadas = set()


def codigo_area(v, vacio):
    c = codigo(v, vacio)
    m = RE_AREA_GUION.match(c)
    if m:
        _areas_unificadas.add(c)
        return m.group(1) + m.group(2).upper()
    return c


def nombre_area(v):
    """Descripción que sigue al código del área: «0583A PLANTA PRETRATAMIENTO»."""
    t = str(v or "").strip().split(None, 1)
    if len(t) < 2:
        return ""
    s = t[1].lower().replace("electrica", "eléctrica").replace("alimenatción", "alimentación")
    s = re.sub(r"\beb-?(\d)", r"EB-\1", s).replace("(pcs)", "(PCS)")
    return s[:1].upper() + s[1:]


# Los dos archivos de Desaladora NO son del mismo día y no tienen por qué serlo:
# el proyecto emite el REPORTE GERENCIAL los martes y el estatus de punch list
# los lunes. El corte bueno es el reporte del martes actualizado con el punch
# del lunes siguiente, así que el panel declara las DOS fechas en vez de dar a
# entender que hay una sola. El punch no trae su fecha dentro: viene en el
# nombre, que el proyecto escribe de tres formas.
_FECHAS_PUNCH = ((r"(\d{4})[-_](\d{2})[-_](\d{2})", (0, 1, 2)),      # 2026_09_20
                 (r"(\d{2})-(\d{2})-(\d{4})", (2, 1, 0)),            # 31-08-2026
                 (r"(\d{2})(\d{2})(\d{4})", (2, 1, 0)))              # 25082026


def fecha_de_nombre(ruta):
    """Fecha del punch list, tomada de su nombre; None si no la trae."""
    nombre = Path(ruta).stem
    for patron, (a, m, d) in _FECHAS_PUNCH:
        for g in re.findall(patron, nombre):
            try:
                return datetime(int(g[a]), int(g[m]), int(g[d]))
            except ValueError:
                continue
    return None


def leer_punch(ruta, hoy):
    wb = libro(ruta)
    ws, nf, c = hoja_punch(wb, ruta)
    val = lambda f, k: (f[c[k]] if k in c and c[k] < len(f) else None)

    items = []
    for f in ws.iter_rows(min_row=nf + 1, values_only=True):
        if val(f, "item") in (None, ""):
            continue
        crudo = val(f, "estado")
        st = norm(crudo)
        if st == "cerrado":
            estado, atrasado = "Cerrado", False
        elif st == "abierto":
            estado, atrasado = "Abierto", False
        elif st == "atrasado":
            # Desde el corte 31-08-2026 el archivo trae un tercer estado y
            # declara él mismo el atraso. Se respeta: son ítems abiertos que el
            # proyecto ya marcó fuera de plazo. Al corte los 10 tenían además la
            # fecha vencida, así que la cifra no cambia —pero si mañana llega uno
            # marcado ATRASADO con fecha futura, la regla de la fecha lo daría
            # en plazo y contradiría al propio archivo.
            estado, atrasado = "Abierto", True
        else:
            estado, atrasado = "Abierto", False
            avisos.append(f"STATUS de punch no reconocido: «{crudo}» — se cuenta como abierto")

        freq = as_fecha(val(f, "freq"))
        dias = None
        if estado == "Abierto" and freq:
            # Regla del proyecto: abierto con fecha requerida ya vencida = atrasado.
            if freq < hoy:
                atrasado = True
                dias = (hoy - freq).days

        texto = lambda k, vacio="": (str(val(f, k)).strip() if val(f, k) else vacio)
        items.append({
            "id": texto("item"),
            "num": texto("num"),
            "nomArea": nombre_area(val(f, "area")),
            "desc": p1x.limpio(val(f, "desc")), "tag": p1x.limpio(val(f, "tag")),
            "subNom": p1x.limpio(val(f, "subNom")), "seg": p1x.seguimiento(val(f, "seg")),
            "det": as_fecha(val(f, "det")),
            "cam": num_caminata(val(f, "cam")),
            "area": codigo_area(val(f, "area"), "Sin área"),
            "sub": codigo(val(f, "sub"), "Sin subsistema"),
            "disc": disciplina(val(f, "disc")),
            "cat": categoria(val(f, "cat")),
            "estado": estado,
            "atrasado": atrasado,
            "sinFecha": estado == "Abierto" and freq is None,
            # None = el archivo no trae la columna: no se sabe, que no es «ninguno».
            "enRevision": (None if "cierreC" not in c else
                           estado == "Abierto" and val(f, "cierreC") not in (None, "")),
            "diasAtraso": dias,
            # Todavía en plazo, pero vence antes del próximo corte semanal.
            "porVencer": bool(estado == "Abierto" and not atrasado and freq
                              and freq < hoy + timedelta(days=7)),
            "resp": texto("resp"),
            "freq": freq.strftime("%Y-%m-%d") if freq else None,
        })

    # Recompromiso en bloque: cuando una misma fecha requerida concentra buena
    # parte de los abiertos, el atraso cae de golpe sin que se haya cerrado
    # nada. Al corte 30-11-2026 pasó a lo grande —275 de 504 abiertos quedaron
    # con fecha 30-11, el día del corte, y el atraso bajó de 341 a 63 con sólo
    # 16 ítems cerrados—: la cifra es fiel al archivo, pero leída sola dice lo
    # contrario de lo que ocurrió, y al día siguiente vuelve atrás. Se declara.
    if _areas_unificadas:
        avisos.append(
            f"El punch trae el mismo código de área escrito con guion: "
            f"{', '.join(sorted(repr(x) for x in _areas_unificadas))}. Se unificó al "
            f"código sin guion para no publicar dos áreas donde hay una; conviene "
            f"pedirle al proyecto que lo corrija en el origen")

    abiertos = [i for i in items if i["estado"] == "Abierto" and i["freq"]]
    if abiertos:
        cnt = Counter(i["freq"] for i in abiertos)
        f_top, n_top = cnt.most_common(1)[0]
        if n_top >= max(20, len(abiertos) // 5):
            cats = Counter(i["cat"] for i in abiertos if i["freq"] == f_top)
            d = datetime.strptime(f_top, "%Y-%m-%d")
            desglose = " · ".join(f"{c} {k}" for k, c in sorted(cats.items()))
            if d.date() < hoy.date():
                # La fecha compartida YA pasó: esos ítems están atrasados, y como
                # el atraso se cuenta DESDE la fecha requerida, moverlos todos a
                # una fecha reciente rejuvenece la antigüedad sin cerrar nada. Al
                # corte 14-12-2026 pasó: 178 ítems que arrastraban fechas de
                # julio a octubre quedaron todos en el 30-11, y la mediana del
                # atraso cayó de 57 a 14 días con solo 15 cierres.
                avisos.append(
                    f"{n_top} de los {len(abiertos)} ítems de punch abiertos con fecha "
                    f"comparten la MISMA fecha requerida ({d.strftime('%d-%m-%Y')}), que "
                    f"YA VENCIÓ: {desglose}. Están atrasados, y como la antigüedad del "
                    f"atraso se mide desde la fecha requerida, concentrarlos en una fecha "
                    f"reciente la rejuvenece sin que se haya cerrado nada: las cifras de "
                    f"antigüedad de este corte dicen menos de lo que el ítem lleva abierto")
            else:
                # Con la fecha en el futuro hay DOS lecturas y este archivo no
                # permite distinguirlas: pueden ser ítems recién levantados en
                # una misma caminata, que es normal, o ítems que ya estaban
                # atrasados y se movieron en bloque, que no es avance. El
                # 14-12-2026 fue lo segundo; el 21-12-2026, lo primero —158 de
                # los 160 eran nuevos—. Se declara el hecho y cómo distinguirlo,
                # en vez de afirmar la lectura que toca más veces.
                avisos.append(
                    f"{n_top} de los {len(abiertos)} ítems de punch abiertos con fecha "
                    f"comparten la MISMA fecha requerida ({d.strftime('%d-%m-%Y')}"
                    f"{' — el día del corte' if d.date() == hoy.date() else ''}): "
                    f"{desglose}. Si son ítems recién levantados con un plazo común, es "
                    f"normal; si son ítems que ya estaban atrasados y se movieron a esa "
                    f"fecha, es un recompromiso en bloque y el atraso baja sin cierres, "
                    f"para volver a subir cuando la fecha pase. Para distinguirlo hay que "
                    f"cruzar por «Número de Punch» contra el punch del corte anterior")
    return items


# =============================================================================
# 3) Agregaciones
# =============================================================================
def resumir(items):
    ab = [i for i in items if i["estado"] == "Abierto"]
    atr = [i for i in ab if i["atrasado"]]
    rev = [i for i in ab if i.get("enRevision")]
    return {
        "total": len(items),
        "cerrados": sum(1 for i in items if i["estado"] == "Cerrado"),
        "abiertos": len(ab),
        "atrasados": len(atr),
        "enPlazo": len(ab) - len(atr) - sum(1 for i in ab if i["sinFecha"]),
        "sinFecha": sum(1 for i in ab if i["sinFecha"]),
        "porVencer": sum(1 for i in ab if i["porVencer"]),
        # De quién dependen los abiertos: lo enviado a validar y lo que sigue en
        # poder de BSMT. Suman los abiertos. Mismos nombres que Arqueros.
        "esperandoCliente": len(rev),
        "porEjecutar": len(ab) - len(rev),
        "vencidosEnCliente": sum(1 for i in rev if i["atrasado"]),
        "sinFechaPorEjecutar": sum(1 for i in ab if i["sinFecha"] and not i.get("enRevision")),
    }


def padre_de(id_comp):
    """Subsistema del que cuelga un componente: «4515-ESL-201-Comp 1» -> «4515-ESL-201»."""
    return re.sub(r"[\s\-_]*comp\.?\s*\d*\s*$", "", id_comp, flags=re.I).strip()


def segunda_etapa(subs, items, zonas, hoy):
    """Caminata 3 y carpeta TOP de los Operables; None si el reporte no las trae."""
    op = [s for s in subs if s["top"] is not None and s["cam"][3] != "No aplica"]
    if not op:
        return None
    # Cada Operable está en uno de cuatro puntos. El punch se emite días después
    # del reporte: al 28-12-2026, 8 subsistemas que el reporte daba por caminar ya
    # tenían su punch de Caminata 3 levantado, todo en un mismo día. Darlos por
    # «listos» era mandar a caminar lo ya caminado. Lo demás está listo si tiene
    # tarjeta verde: la tenían las 37 caminatas registradas, sin excepción.
    zona = {s["id"]: s["zona"] for s in subs}
    c3 = [i for i in items if i["cam"] == 3]
    con_punch = {i["sub"] for i in c3}

    def paso(s):
        return ("realizada" if s["cam"][3] == "Realizada" else "enPunch" if s["id"] in con_punch
                else "listas" if s["tarjetaVerde"] else "esperan")
    ab = Counter((i["sub"], i["cat"]) for i in c3 if i["estado"] == "Abierto")

    def cam(q):
        c = Counter(map(paso, q))
        return {"aplica": len(q), "pendiente": len(q) - c["realizada"],
                **{k: c[k] for k in ("realizada", "enPunch", "listas", "esperan")}}

    def est(q):
        c = Counter(s["top"] for s in q)
        return {k: c.get(k, 0) for k in TOP_ORDEN}

    e, rev = est(op), [s for s in op if s["top"] == "En revisión"]
    prev = historico.anterior(hoy.strftime("%Y-%m-%d"))
    antes = (historico.leer(prev).get("des") or {}).get("etapa2") if prev else None
    return {
        "total": len(op),
        "caminata": {**cam(op), "porZona": {z: cam([s for s in op if s["zona"] == z]) for z in zonas}},
        "carpetas": {"estados": e, "aprobadas": e["Aprobada"], "enRevision": e["En revisión"],
                     "tarjetaAzul": sum(s["tarjetaAzul"] for s in op),
                     "enRevisionDesde": {k: sum(s["revAnteriorTop"] == k for s in rev) for k in REV_ANTERIOR_ORDEN},
                     "porZona": {z: est([s for s in op if s["zona"] == z]) for z in zonas}},
        "punch": {p: {**resumir([i for i in c3 if i["cat"] == p]),
                      "porZona": {z: resumir([i for i in c3 if i["cat"] == p and zona.get(i["sub"]) == z]) for z in zonas}}
                  for p in ("P1", "P2")},
        "previo": {"corte": f"{prev[8:]}-{prev[5:7]}-{prev[:4]}", "realizada": antes["caminata"]["realizada"],
                   "aprobadas": antes["carpetas"]["aprobadas"]} if antes else None,
        "detalle": sorted([{"id": s["id"], "zona": s["zona"], "desc": s["desc"], "crp": s["carpeta"],
                            "verde": s["tarjetaVerde"], "paso": paso(s),
                            "top": s["top"], "azul": s["tarjetaAzul"], "P1": ab[(s["id"], "P1")], "P2": ab[(s["id"], "P2")]}
                           for s in op],
                          key=lambda x: (("listas", "enPunch", "realizada", "esperan").index(x["paso"]), -TOP_ORDEN.index(x["top"]), x["id"])),
    }


def construir(corte, todos, items, hoy, declarado, cortePunch=None):
    # ---------- universo del proyecto ----------
    # Los componentes salen del universo (ver FUERA_DEL_UNIVERSO) pero no se
    # pierden: van a su propio bloque con el estado de cada uno.
    def es_componente(s):
        por_tipo = s["tipo"] in FUERA_DEL_UNIVERSO
        por_codigo = bool(RE_COMPONENTE.search(s["id"]))
        if por_codigo and not por_tipo:
            avisos.append(
                f"«{s['id']}» tiene código de componente pero el reporte lo declara "
                f"«{s['tipo']}»: se mantiene FUERA del universo por su código "
                f"—si el proyecto lo reclasificó a propósito, hay que confirmarlo—")
        elif por_tipo and not por_codigo:
            avisos.append(
                f"«{s['id']}» está declarado «{s['tipo']}» pero su código no lo parece: "
                f"queda fuera del universo igual, conviene revisarlo")
        return por_tipo or por_codigo

    fuera = [s for s in todos if es_componente(s)]
    ids_fuera_comp = {s["id"] for s in fuera}
    subs = [s for s in todos if s["id"] not in ids_fuera_comp]

    ids_univ = {s["id"] for s in subs}
    componentes = {
        "total": len(fuera),
        "entregados": sum(1 for s in fuera if s["carpeta"] in CARPETA_ENTREGADAS),
        "detalle": [{
            "id": s["id"], "tipo": s["tipo"], "zona": s["zona"],
            "padre": padre_de(s["id"]) if padre_de(s["id"]) in ids_univ else None,
            "carpeta": s["carpeta"], "tarjetaVerde": s["tarjetaVerde"],
            "caminatas": [n for n in (1, 2, 3) if s["cam"][n] == "Realizada"],
        } for s in sorted(fuera, key=lambda x: x["id"])],
    }
    for c in componentes["detalle"]:
        if c["padre"] is None:
            avisos.append(
                f"Componente «{c['id']}» no tiene un subsistema padre en el reporte: "
                f"queda fuera del universo igual, pero conviene revisarlo con el proyecto")
        if c["carpeta"] not in CARPETA_ENTREGADAS:
            avisos.append(
                f"Componente «{c['id']}» está fuera del universo pero su carpeta sigue "
                f"«{c['carpeta']}»: no está entregado — confirmar el tratamiento")

    # ---------- subsistemas ----------
    tipos = Counter(s["tipo"] for s in subs)
    zonas = Counter(s["zona"] for s in subs)

    # ---------- caminatas ----------
    caminatas = {}
    for n in (1, 2, 3):
        aplica = [s for s in subs if s["cam"][n] != "No aplica"]
        real = sum(1 for s in aplica if s["cam"][n] == "Realizada")
        caminatas[str(n)] = {
            "aplica": len(aplica),
            "realizada": real,
            "pendiente": len(aplica) - real,
            "noAplica": len(subs) - len(aplica),
            "pct": pct1(real, len(aplica)),
        }

    # Caminatas por tipo de subsistema: el proyecto NO mide lo mismo en cada tipo
    # (Operables van por Caminata 2; Facility por Caminata 1), así que se informa
    # separado en vez de promediar cosas distintas.
    camPorTipo = {}
    for t in tipos:
        st = [s for s in subs if s["tipo"] == t]
        camPorTipo[t] = {"subs": len(st)}
        for n in (1, 2, 3):
            ap = [s for s in st if s["cam"][n] != "No aplica"]
            r = sum(1 for s in ap if s["cam"][n] == "Realizada")
            camPorTipo[t][str(n)] = {
                "aplica": len(ap), "realizada": r, "pendiente": len(ap) - r,
                "pct": pct1(r, len(ap)) if ap else None,
            }

    # Caminata que el proyecto usa como indicador de cada tipo de subsistema.
    # No se infiere: el archivo lo declara en «Resumen general» — los Operables
    # se miden por la Caminata 2 y los Facility por la Caminata 1 — y más abajo
    # se contrasta el cálculo contra esos totales declarados.
    VIGENTE = {"Operable": "2", "Componente": "2", "Facility": "1"}
    for t, v in camPorTipo.items():
        vig = VIGENTE.get(t)
        if vig is None:                       # tipo nuevo: se usa la mayor que aplique
            vig = next((n for n in ("3", "2", "1") if v[n]["aplica"]), None)
            avisos.append(f"Tipo de subsistema nuevo «{t}» — se asumió la caminata {vig} "
                          f"como indicador; confirmar con el proyecto")
        v["vigente"] = vig

    camPorZona = {}
    for z in zonas:
        sz = [s for s in subs if s["zona"] == z]
        camPorZona[z] = {"subs": len(sz)}
        for n in (1, 2, 3):
            ap = [s for s in sz if s["cam"][n] != "No aplica"]
            r = sum(1 for s in ap if s["cam"][n] == "Realizada")
            camPorZona[z][str(n)] = {"aplica": len(ap), "realizada": r,
                                     "pendiente": len(ap) - r}

    pendientes_cam = []
    for s in subs:
        vig = camPorTipo[s["tipo"]]["vigente"]
        if vig and s["cam"][int(vig)] == "Pendiente":
            pendientes_cam.append({"id": s["id"], "tipo": s["tipo"], "zona": s["zona"],
                                   "desc": s["desc"], "caminata": int(vig)})

    # Caminata VIGENTE por zona: cada subsistema se mide con la de su tipo
    # —Operables por la 2, Facility por la 1—. La tabla por zona mostraba solo la
    # 2 y dejaba fuera a los 15 Facility: sumaba 80 subsistemas, no 95.
    for z in zonas:
        vigs = [(s, camPorTipo[s["tipo"]]["vigente"]) for s in subs if s["zona"] == z]
        est = [s["cam"][int(v)] for s, v in vigs if v]
        aplica = [e for e in est if e in ("Realizada", "Pendiente")]
        camPorZona[z]["vigente"] = {
            "aplica": len(aplica), "realizada": aplica.count("Realizada"),
            "pendiente": aplica.count("Pendiente")}

    # ---------- carpetas ----------
    cnt = Counter(s["carpeta"] for s in subs)
    carpetas = {
        "total": len(subs),
        "estados": {k: cnt.get(k, 0) for k in CARPETA_ORDEN},
        "entregadas": sum(cnt.get(k, 0) for k in CARPETA_ENTREGADAS),
        "aprobadas": cnt.get("Aprobada", 0),
        "rechazadas": cnt.get("Rechazada", 0),
        "enRevision": cnt.get("En revisión", 0),
        "enPreparacion": cnt.get("En preparación", 0),
        "sinEntregar": cnt.get("Sin entregar", 0),
        "tarjetaVerde": sum(1 for s in subs if s["tarjetaVerde"]),
    }
    carpetas["porZona"] = {
        z: {k: sum(1 for s in subs if s["zona"] == z and s["carpeta"] == k)
            for k in CARPETA_ORDEN} for z in zonas}
    carpetas["detalle"] = sorted(
        [{"id": s["id"], "zona": s["zona"], "tipo": s["tipo"], "estado": s["carpeta"]}
         for s in subs if s["carpeta"] != "Sin entregar"],
        key=lambda x: (CARPETA_ORDEN.index(x["estado"]), x["id"]))
    # Subcondición de «En revisión»: de dónde viene cada una. Una que vuelve a
    # revisión tras una revisión aprobada no es una aprobación perdida, y una
    # que corrige un rechazo no es lo mismo que la anterior.
    enrev = [s for s in subs if s["carpeta"] == "En revisión"]
    carpetas["enRevisionDesde"] = {
        k: sum(1 for s in enrev if s["revAnterior"] == k) for k in REV_ANTERIOR_ORDEN}
    carpetas["enRevisionDetalle"] = sorted(
        [{"id": s["id"], "zona": s["zona"], "desde": s["revAnterior"]} for s in enrev],
        key=lambda x: (REV_ANTERIOR_ORDEN.index(x["desde"]), x["id"]))

    etapa2 = segunda_etapa(subs, items, zonas, hoy)

    # ---------- punch ----------
    cats = ["P0", "P1", "P2", "P3"]
    if any(i["cat"] == "Sin categoría" for i in items):
        cats.append("Sin categoría")
        avisos.append(f"{sum(1 for i in items if i['cat'] == 'Sin categoría')} ítem(s) de punch "
                      f"sin categoría asignada — no entran en el conteo de P1")
    p1 = [i for i in items if i["cat"] == "P1"]
    p2 = [i for i in items if i["cat"] == "P2"]
    areas = sorted({i["area"] for i in items})

    punch = {
        "global": resumir(items),
        "porCategoria": {c: resumir([i for i in items if i["cat"] == c]) for c in cats},
        "porDisciplina": {d: resumir([i for i in items if i["disc"] == d])
                          for d in DISCIPLINAS + ["Otras"] if any(i["disc"] == d for i in items)},
        "p1PorDisciplina": {d: resumir([i for i in p1 if i["disc"] == d])
                            for d in DISCIPLINAS + ["Otras"] if any(i["disc"] == d for i in p1)},
        "p1PorArea": {a: resumir([i for i in p1 if i["area"] == a]) for a in areas},
        # P2 por área, en paralelo a P1. Las dos prioridades se gestionan, pero
        # con plazos y responsables distintos, y mirarlas juntas escondía en qué
        # área está cada una. *Pedido del usuario (21-12-2026).*
        "p2PorArea": {a: resumir([i for i in p2 if i["area"] == a]) for a in areas},
        "p2PorDisciplina": {d: resumir([i for i in p2 if i["disc"] == d])
                            for d in DISCIPLINAS + ["Otras"] if any(i["disc"] == d for i in p2)},
        "porCaminata": {},
        "categorias": cats,
    }
    for n in (1, 2, 3):
        sub = [i for i in items if i["cam"] == n]
        if sub:
            punch["porCaminata"][str(n)] = resumir(sub)
    sin_cam = [i for i in items if i["cam"] == 0]
    if sin_cam:
        punch["porCaminata"]["Sin asignar"] = resumir(sin_cam)

    # heatmap: abiertos por disciplina × caminata, P1 y P2 cada uno con el suyo
    def cruce(lista):
        disc = [d for d in DISCIPLINAS + ["Otras"] if any(i["disc"] == d for i in lista)]
        cam = [str(n) for n in (1, 2, 3) if any(i["cam"] == n for i in lista)]
        return {"disc": disc, "cam": cam, "vals": [
            [sum(1 for i in lista if i["disc"] == d and i["cam"] == int(c)
                 and i["estado"] == "Abierto") for c in cam] for d in disc]}
    punch["heatmap"] = cruce(p1)
    punch["heatmapP2"] = cruce(p2)

    # antigüedad de los atrasados: de todas las prioridades y también por
    # prioridad. La PPT publicaba la de TODAS (274 atrasados) en la lámina de P1,
    # que tiene 120: los tramos no sumaban lo que decía la misma lámina.
    def antiguedad(lista):
        dias = sorted(i["diasAtraso"] for i in lista if i["atrasado"] and i["diasAtraso"])
        tramos = Counter(">180 días" if d > 180 else "91-180 días" if d > 90
                         else "31-90 días" if d > 30 else "1-30 días" for d in dias)
        return {
            "tramos": {k: tramos.get(k, 0) for k in
                       ["1-30 días", "31-90 días", "91-180 días", ">180 días"]},
            "max": dias[-1] if dias else 0,
            "mediana": dias[len(dias) // 2] if dias else 0,
        }
    punch["antiguedad"] = antiguedad(items)
    punch["antiguedadPorPrioridad"] = {"P1": antiguedad(p1), "P2": antiguedad(p2)}

    # subsistemas con más P1 abiertos (foco de gestión)
    porsub = defaultdict(list)
    for i in p1:
        porsub[i["sub"]].append(i)
    top = sorted(((s, resumir(v)) for s, v in porsub.items()),
                 key=lambda x: (-x[1]["atrasados"], -x[1]["abiertos"]))[:12]
    punch["topSubsistemas"] = [{"sub": s, **r} for s, r in top if r["abiertos"] > 0]

    # Los mismos, contando P1 y P2: son las dos prioridades que se gestionan.
    porsub = defaultdict(lambda: {"P1": [], "P2": []})
    for i in p1 + p2:
        porsub[i["sub"]][i["cat"]].append(i)
    gest = [{"sub": s, "P1": resumir(v["P1"]), "P2": resumir(v["P2"])} for s, v in porsub.items()]
    gest = [g for g in gest if g["P1"]["abiertos"] + g["P2"]["abiertos"]]
    gest.sort(key=lambda g: (-(g["P1"]["atrasados"] + g["P2"]["atrasados"]),
                             -(g["P1"]["abiertos"] + g["P2"]["abiertos"]), g["sub"]))
    punch["topGestion"] = gest[:12]

    # ---------- control cruzado con el reporte gerencial ----------
    ids_rep = {s["id"] for s in subs}
    ids_fuera = {s["id"] for s in fuera}
    ids_punch = {i["sub"] for i in items}
    # Los componentes están en el reporte aunque no en el universo: no son
    # huérfanos. Sí se cuenta aparte su punch, porque si algún día tienen ítems
    # abiertos, dejarlos fuera del universo escondería trabajo pendiente.
    huerfanos = sorted(ids_punch - ids_rep - ids_fuera)
    punch_fuera = sum(1 for i in items if i["sub"] in ids_fuera)
    control = {
        "punchTotal": len(items),
        "subsEnReporte": len(ids_rep),
        "subsConPunch": len(ids_punch & ids_rep),
        "subsSinPunch": len(ids_rep - ids_punch),
        "punchSinSubsistemaEnReporte": huerfanos[:20],
        "nHuerfanos": len(huerfanos),
        "itemsHuerfanos": sum(1 for i in items if i["sub"] in set(huerfanos)),
        "filasReporte": len(todos),
        "fueraDelUniverso": len(fuera),
        "punchEnFueraDelUniverso": punch_fuera,
        "contraste": [],
        "contrasteTop": [],
    }
    if punch_fuera:
        avisos.append(
            f"{punch_fuera} ítem(s) de punch están asignados a componentes, que quedan fuera "
            f"del universo — revisar si deben contarse en el subsistema padre")
    # Contraste del punch: reporte gerencial (tally por subsistema) vs punch list
    # (fuente ítem a ítem). Manda el punch list; la diferencia se informa.
    rep = declarado.get("_punch", {})
    if rep:
        difs = []
        for cat in ("P0", "P1", "P2", "P3"):
            r = rep.get(cat, {"abiertos": 0, "cerrados": 0})
            p = punch["porCategoria"].get(cat, {"abiertos": 0, "cerrados": 0})
            if r["abiertos"] != p["abiertos"] or r["cerrados"] != p["cerrados"]:
                difs.append({
                    "cat": cat,
                    "reporte": f"{r['cerrados']}C / {r['abiertos']}A",
                    "punch": f"{p['cerrados']}C / {p['abiertos']}A",
                })
        control["difPunch"] = difs
        if difs:
            # No es una sospecha: los dos archivos se emiten en días distintos
            # —el reporte los martes, el punch los lunes—, así que el punch
            # siempre va algunos días por delante. Se informa para saber cuánto
            # se movió entre uno y otro, no para dudar de los archivos.
            avisos.append(
                "El conteo de punch del reporte gerencial va por detrás del punch list en "
                + ", ".join(d["cat"] for d in difs)
                + " — es lo esperable: el reporte se emite los martes y el punch los lunes. "
                  "El panel usa el punch list, que es la fuente ítem a ítem y la más reciente")

    # Contraste de caminatas contra los totales que declara el propio archivo.
    for tipo, d in declarado.items():
        if tipo.startswith("_"):
            continue
        vig = camPorTipo.get(tipo, {}).get("vigente")
        if not vig:
            continue
        calc = camPorTipo[tipo][vig]
        ok = (calc["aplica"] == d["total"] and calc["realizada"] == d["ejecutadas"])
        control["contraste"].append({
            "tipo": tipo, "caminata": vig,
            "declarado": f"{d['ejecutadas']}/{d['total']}",
            "calculado": f"{calc['realizada']}/{calc['aplica']}",
            "ok": ok,
        })
        if not ok:
            avisos.append(
                f"Caminata {vig} de {tipo}: el archivo declara {d['ejecutadas']}/{d['total']} "
                f"pero el detalle da {calc['realizada']}/{calc['aplica']} — revisar")

    # La segunda etapa contra lo que declara la hoja «Resumen  TOP».
    dt = declarado.get("_top")
    if dt and etapa2:
        calc = {**etapa2["carpetas"]["estados"], "cam3": etapa2["caminata"]["realizada"]}
        for k, etq in [("cam3", "Caminata 3 realizada")] + [(k, f"Carpeta TOP · {k.lower()}") for k in TOP_ORDEN[:4]]:
            ok = dt.get(k, 0) == calc[k]
            control["contrasteTop"].append({"que": etq, "declarado": dt.get(k, 0), "calculado": calc[k], "ok": ok})
            if not ok:
                avisos.append(f"{etq}: la hoja «Resumen TOP» declara {dt.get(k, 0)} y el detalle da {calc[k]} — revisar")

    # ---------- semáforo por zona ----------
    # De paso se arma el punch POR ZONA separando P1 de P2: las zonas del
    # proyecto —Desaladora y EB-2— no coinciden con los códigos de área del
    # punch (0583A, 4515A…), así que esta es la única vía de mirar cada frente
    # por separado. *Pedido del usuario (21-12-2026).*
    semaforo = {}
    punch["porZona"] = {}
    for z in zonas:
        ids = {s["id"] for s in subs if s["zona"] == z}
        p1z = [i for i in p1 if i["sub"] in ids]
        punch["porZona"][z] = {
            "subs": sum(1 for s in subs if s["zona"] == z),
            "todos": resumir([i for i in items if i["sub"] in ids]),
            "P1": resumir(p1z),
            "P2": resumir([i for i in p2 if i["sub"] in ids]),
            # Dentro de la zona, por área del punch (0583A, 4515A…): solo las que
            # tienen algún P1 o P2 abierto.
            "porArea": {a: {"P1": resumir([i for i in p1z if i["area"] == a]),
                            "P2": resumir([i for i in p2 if i["sub"] in ids and i["area"] == a])}
                        for a in sorted({i["area"] for i in p1 + p2
                                         if i["sub"] in ids and i["estado"] == "Abierto"})},
        }
        # P1 y P2 puntúan con el mismo umbral, sobre el PEOR de los dos: son dos
        # frentes con plazos distintos y medir solo P1 puede dejar «Al día» una
        # zona con el P2 caído. *Cambio pedido por el usuario (21-12-2026), el
        # mismo que en Arqueros.* Al corte no movió ninguna zona —las dos dan el
        # mismo veredicto por P1 y por P2—, así que cierra el hueco sin alterar
        # ninguna cifra publicada.
        r = resumir(p1z)
        r2 = punch["porZona"][z]["P2"]
        pct = 100 * r["cerrados"] / r["total"] if r["total"] else 100
        pct2 = 100 * r2["cerrados"] / r2["total"] if r2["total"] else 100
        peorPct, peorAtr = min(pct, pct2), max(r["atrasados"], r2["atrasados"])
        if peorAtr > 40 or peorPct < 50:
            semaforo[z] = ["crit", "Crítico"]
        elif peorAtr > 10 or peorPct < 80:
            semaforo[z] = ["warn", "Atención"]
        else:
            semaforo[z] = ["good", "Al día"]
        semaforo[z].append(r)

    return {
        "meta": {
            **PROYECTO,
            "corte": corte.strftime("%Y-%m-%d") if corte else None,
            "corteTexto": corte.strftime("%d-%m-%Y") if corte else "sin fecha",
            "cortePunch": cortePunch.strftime("%Y-%m-%d") if cortePunch else None,
            "cortePunchTexto": cortePunch.strftime("%d-%m-%Y") if cortePunch else None,
            "hoy": hoy.strftime("%d-%m-%Y"),
            "generado": datetime.now().strftime("%Y-%m-%d %H:%M"),
        },
        "subsistemas": {
            "total": len(subs),
            "porTipo": dict(tipos),
            "porZona": dict(zonas),
            "zonaNombres": {z: ZONA_NOMBRES.get(z, z) for z in zonas},
            "filasReporte": len(todos),
        },
        "componentes": componentes,
        "caminatas": caminatas,
        "caminatasPorTipo": camPorTipo,
        "caminatasPorZona": camPorZona,
        "caminatasPendientes": pendientes_cam,
        "carpetas": carpetas,
        "etapa2": etapa2,
        "punch": punch,
        "semaforo": semaforo,
        "control": control,
        "disciplinas": DISCIPLINAS,
        "discCorta": DISC_CORTA,
    }


# =============================================================================
def main():
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--reporte", required=True, help="REPORTE_GERENCIAL_*.xlsx")
    ap.add_argument("--punch", required=True, help="Listado_Puntos_Punch_Consolidado_*.xlsx")
    ap.add_argument("--hoy", help="Fecha de referencia AAAA-MM-DD (por defecto, hoy)")
    args = ap.parse_args()

    hoy = datetime.strptime(args.hoy, "%Y-%m-%d") if args.hoy else \
        datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

    corte, subs, declarado = leer_reporte(args.reporte)
    items = leer_punch(args.punch, hoy)
    movimiento = movimiento_punch.registrar(items, hoy)
    datos = construir(corte, subs, items, hoy, declarado,
                      fecha_de_nombre(args.punch))

    q, cp0 = datos["punch"]["porCategoria"], datos["carpetas"]
    datos["punch"]["movimiento"] = movimiento
    # Nombre de cada área. El formato antiguo del punch trae solo el código: si no
    # viene, se conserva el que ya se conocía.
    previos = AQUI / "datos_desaladora.json"
    nombres = (json.loads(previos.read_text(encoding="utf-8")).get("punch", {}).get("areasNombre") or {}
               ) if previos.exists() else {}
    for a in {i["area"] for i in items}:
        n = Counter(i["nomArea"] for i in items if i["area"] == a and i["nomArea"]).most_common(1)
        if n:
            nombres[a] = n[0][0]
    datos["punch"]["areasNombre"] = dict(sorted(nombres.items()))
    # P1 abiertos uno a uno. «venceAntes» es la fecha que tenía en el corte anterior,
    # si se la cambiaron: el plazo de hoy no cuenta cuánto lleva pendiente.
    zonaDe, dma = {s["id"]: s["zona"] for s in subs}, lambda i: "-".join(reversed(i.split("-"))) if i else ""
    antes = (movimiento or {}).pop("fechasAntes", {})
    datos["punch"]["p1Abiertos"] = sorted(({
        "n": i["num"] or i["id"], "area": i["area"], "areaNom": nombres.get(i["area"], ""),
        "zona": zonaDe.get(i["sub"], ""), "sector": i["sub"], "sectorNom": i["subNom"],
        "disc": i["disc"], "tag": i["tag"], "desc": i["desc"], "cam": str(i["cam"] or ""),
        "levantado": i["det"].strftime("%d-%m-%Y") if i["det"] else "",
        "vence": dma(i["freq"]), "venceISO": i["freq"] or "", "venceAntes": dma(antes.get(i["num"])),
        "tiene": "cliente" if i["enRevision"] else "bsmt",
        "plazo": "atrasado" if i["atrasado"] else "sinFecha" if i["sinFecha"] else "plazo",
        "nota": i["seg"],
    } for i in items if i["cat"] == "P1" and i["estado"] == "Abierto"), key=p1x.orden)
    # ¿El listado permite saber qué ya se envió a revisión? Sin la columna de
    # cierre del contratista, un cero sería «no se sabe», no «ninguno».
    datos["punch"]["declaraRevision"] = any(i["enRevision"] is not None for i in items)
    m = movimiento
    if m:
        ref = sum(m[p]["deAtrasados"]["refechados"] for p in ("P1", "P2"))
        cer = sum(m[p]["deAtrasados"]["cerrados"] for p in ("P1", "P2"))
        ant = sum(m[p]["atrasadosAntes"] for p in ("P1", "P2"))
        if ref > cer:
            f = m.get("fechaMasUsada") or {}
            avisos.append(f"El atraso P1+P2 no baja por cierres: de los {ant} atrasados del corte anterior, "
                          f"{ref} cambiaron de fecha requerida ({f.get('items')} al {f.get('fecha')}) y {cer} se cerraron")
            print(f"\n⚠  {avisos[-1]}")
    datos["historia"], datos["previo"] = historial_cierre.registrar(
        "DESALADORA", hoy.strftime("%Y-%m-%d"), q.get("P1"), q.get("P2"),
        cp0["aprobadas"], cp0["total"], cp0["entregadas"])

    destino = AQUI / "datos_desaladora.json"
    destino.write_text(json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")
    inyectado = inyectar(AQUI / "index.html", "DESALADORA", "DES", datos, "desaladora.py", avisos)

    # ---------------- resumen en pantalla ----------------
    pc = lambda a, b: f"{pct1(a, b):.1f}%".replace(".", ",") if b else "—"
    m, s, c, cp, p = (datos["meta"], datos["subsistemas"], datos["caminatas"],
                      datos["carpetas"], datos["punch"])

    print("=" * 68)
    print(f"  {m['nombre'].upper()} — {m['descripcion']}")
    print(f"  {m['cliente']}   ·   contrato {m['contrato']}")
    print(f"  Reporte gerencial: {m['corteTexto']}"
          + (f"   ·   punch list: {m['cortePunchTexto']}" if m.get("cortePunchTexto") else "")
          + f"   ·   atrasos calculados al {m['hoy']}")
    print("=" * 68)

    print(f"\nSUBSISTEMAS: {s['total']}")
    print("  por tipo:", " · ".join(f"{k} {v}" for k, v in s["porTipo"].items()))
    print("  por zona:", " · ".join(f"{k} {v}" for k, v in s["porZona"].items()))
    comp = datos.get("componentes", {})
    if comp.get("total"):
        print(f"  fuera del universo: {comp['total']} componente(s), "
              f"{comp['entregados']} entregado(s) — el reporte trae {s['filasReporte']} filas")
        for cx in comp["detalle"]:
            print(f"    {cx['id']:24s} {cx['zona']:11s} carpeta {cx['carpeta']:14s} "
                  f"caminatas {','.join(map(str, cx['caminatas'])) or '—':5s} "
                  f"tarjeta verde {'SI' if cx['tarjetaVerde'] else 'no':3s} "
                  f"· cuelga de {cx['padre'] or '(sin padre en el reporte)'}")

    print("\nCAMINATAS")
    for n in ("1", "2", "3"):
        d = c[n]
        if d["aplica"]:
            na = f"  ({d['noAplica']} no aplican)" if d["noAplica"] else ""
            print(f"  Caminata {n}: {d['realizada']}/{d['aplica']} realizadas "
                  f"({pc(d['realizada'], d['aplica'])}){na}")
    print("  desglose por tipo de subsistema:")
    for t, v in datos["caminatasPorTipo"].items():
        vig = v["vigente"]
        if vig:
            d = v[vig]
            print(f"    {t:12s} (n={v['subs']:3d}) → caminata vigente {vig}: "
                  f"{d['realizada']}/{d['aplica']} ({pc(d['realizada'], d['aplica'])})")

    print(f"\nCARPETAS (certificado de entrega) — {cp['total']} subsistemas")
    for k in CARPETA_ORDEN:
        if cp["estados"][k]:
            print(f"  {k:16s} {cp['estados'][k]:3d}")
            if k == "En revisión":
                d = cp["enRevisionDesde"]
                print("                     de ellas, su revisión anterior quedó: " +
                      " · ".join(f"{v} {r.lower()}" for r, v in d.items() if v))
    print(f"  → entregadas al cliente: {cp['entregadas']}/{cp['total']} "
          f"({pc(cp['entregadas'], cp['total'])}) · tarjeta verde: {cp['tarjetaVerde']}")

    g = p["global"]
    print(f"\nPUNCH LIST — {g['total']} ítems")
    print(f"  Cerrados  {g['cerrados']:4d}  ({pc(g['cerrados'], g['total'])})")
    print(f"  Abiertos  {g['abiertos']:4d}  →  atrasados {g['atrasados']} · "
          f"en plazo {g['enPlazo']} · sin fecha requerida {g['sinFecha']}")
    print("\n  por categoría:")
    print(f"    {'':6s} {'total':>6s} {'cerr.':>6s} {'abie.':>6s} {'atras.':>7s}  {'% cierre':>9s}")
    for k in p["categorias"]:
        r = p["porCategoria"][k]
        if r["total"]:
            print(f"    {k:6s} {r['total']:6d} {r['cerrados']:6d} {r['abiertos']:6d} "
                  f"{r['atrasados']:7d}  {pc(r['cerrados'], r['total']):>9s}")
    print("\n  P1 por disciplina (abiertos / atrasados):")
    for d, r in sorted(p["p1PorDisciplina"].items(), key=lambda x: -x[1]["atrasados"]):
        print(f"    {d:26s} {r['total']:4d} tot · {r['abiertos']:3d} abiertos · "
              f"{r['atrasados']:3d} atrasados")
    a = p["antiguedad"]
    if a["max"]:
        print(f"\n  Antigüedad de los atrasados: mediana {a['mediana']} días · "
              f"máximo {a['max']} días")
        print("   ", " · ".join(f"{k}: {v}" for k, v in a["tramos"].items() if v))

    ctl = datos["control"]
    print(f"\nCONTROL DE CRUCE")
    print(f"  Subsistemas en el reporte: {ctl['subsEnReporte']} · "
          f"con punch asociado: {ctl['subsConPunch']} · sin punch: {ctl['subsSinPunch']}")
    for c in ctl["contraste"]:
        marca = "OK " if c["ok"] else "≠  "
        print(f"  {marca} Caminata {c['caminata']} de {c['tipo']}: "
              f"archivo declara {c['declarado']} · calculado {c['calculado']}")
    for c in ctl["contrasteTop"]:
        print(f"  {'OK ' if c['ok'] else '≠  '} {c['que']}: archivo declara {c['declarado']} · calculado {c['calculado']}")
    if ctl["nHuerfanos"]:
        print(f"  ⚠ {ctl['nHuerfanos']} subsistemas del punch no existen en el reporte "
              f"gerencial ({ctl['itemsHuerfanos']} ítems): "
              f"{', '.join(ctl['punchSinSubsistemaEnReporte'][:10])}")
    if ctl.get("difPunch"):
        print("  i  El punch list va por delante del reporte gerencial —se emiten en "
              "días distintos— y el panel usa el punch list:")
        for d in ctl["difPunch"]:
            print(f"      {d['cat']}: reporte gerencial {d['reporte']} · "
                  f"punch list {d['punch']}")

    if avisos:
        print("\n⚠  AVISOS — revisar antes de publicar:")
        for x in sorted(set(avisos))[:20]:
            print(f"   · {x}")

    print(f"\nEscritos: {destino.name}" + (", index.html (pestaña Desaladora)" if inyectado else ""))


if __name__ == "__main__":
    main()
