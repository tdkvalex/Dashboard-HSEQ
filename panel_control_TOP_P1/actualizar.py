#!/usr/bin/env python3
"""
Actualiza el panel de control y los datos del PPT desde el Excel de estatus QAQC.

Uso (cada lunes):
    python3 actualizar.py /ruta/al/Estatus_Resumen_General_QAQC.xlsx [--hoy AAAA-MM-DD]
                          [--pendientes Detalles_de_terminación_-_P1.xlsx]

`--pendientes` es el listado de P1 y P2 abiertos que el proyecto exporta aparte,
más nuevo que el estatus general. Si viene, manda en P1 y P2 (ver
`aplicar_pendientes`) y los atrasos se miden a `--hoy`.

El corte lo declara el propio Excel («Fecha actualización», hoja Resumen). `--hoy`
es solo el respaldo para cuando esa celda no viene: sin él se usaría la fecha del
día y el proyecto quedaría con un corte distinto al de los otros dos.

Qué hace:
  1. Lee las hojas «BD Caminatas-CTOP» y «BD Detalles Terminación».
  2. Normaliza los estados (tolera variantes de tilde/género: Observada/Observado,
     Rechazada/Rechazado) y AVISA si aparece un estado nuevo no reconocido,
     en lugar de clasificarlo en silencio.
  3. Recalcula todos los indicadores y escribe:
       - estatus_datos.json   (datos consolidados)
       - index.html           (panel autocontenido, datos inyectados)
  4. Imprime un resumen y el comparativo contra la corrida anterior.

Los porcentajes NO se escriben a mano en ninguna parte: se derivan de estos datos.
"""

import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import historial_cierre
import p1_uno_a_uno as p1x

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

AREAS = ["2000", "3000", "4000", "8000"]
AREA_NOMBRES = {
    "2000": "Chancado (Área Seca)",
    "3000": "Molienda–Flotación (Área Húmeda)",
    "4000": "Espesamiento y Relaves",
    "8000": "Salas de Control",
}

# --- Diccionarios de normalización -------------------------------------------
# clave = texto normalizado (sin tilde, minúsculas); valor = estado canónico.
CAMINATA_MAP = {
    "realizada": "Realizada",
    "realizado": "Realizada",
    "proxima a realizar": "Próxima a realizar",
    "proximo a realizar": "Próxima a realizar",
    "programar": "Por programar",
    "por programar": "Por programar",
    # «Reprogramar»: la caminata tenía fecha y hay que volver a agendarla, así
    # que está pendiente de programación. Apareció en el corte 21-09-2026 en 3
    # subsistemas y, sin mapear, quedaba fuera de los tres tramos: el desglose
    # decía 133 de 136 y tres subsistemas no aparecían en ninguna parte.
    "reprogramar": "Por programar",
}

COLS_CAMINATAS = {
    "item": ("item",),                  "clasificacion": ("clasificacion",),
    "area": ("area",),                  "subsistema": ("subsistema",),
    "c80":  ("estatus caminata 80%",),  "c100": ("estatus caminata 100%",),
    "ctop": ("estatus ctop",),
}
COLS_DETALLES = {
    "item": ("item",),
    "area": ("area",),                  "tipo": ("tipo",),
    "especialidad": ("especialidad",),  "estatus": ("estatus",),
    "vence": ("fecha de vencimiento",), "caminata": ("n° caminata", "nº caminata",
                                                     "n caminata", "no caminata"),
}


def cols_por_encabezado(ws, esperadas, etiqueta):
    """Índice de cada columna por su encabezado de la fila 1."""
    f1 = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
    nombres = {norm(v): i for i, v in enumerate(f1) if v not in (None, "")}
    cols = {k: next((nombres[a] for a in alias if a in nombres), None)
            for k, alias in esperadas.items()}
    faltan = [k for k, v in cols.items() if v is None]
    if faltan:
        sys.exit(f"La hoja «{etiqueta}» no trae las columnas {', '.join(faltan)} "
                 f"en la fila 1: el archivo cambió de formato y no se leyó.")
    return cols


# Aviso al pie y al encabezado de la pestaña de Arqueros, para cuando el
# proyecto no esté registrando toda su data y sus cifras puedan mostrar
# incongruencias: mientras eso pase, el panel lo declara en vez de presentarlas
# como si estuvieran completas. Se activa poniendo aquí el texto y se apaga
# dejándolo vacío; el panel lo omite solo si está vacío.
# Estuvo activo del 16-11-2026 al 23-11-2026, cuando el usuario informó que el
# registro ya se regularizó. *Las dos fechas, pedidas por el usuario.*
AVISO_DATOS = ""


CTOP_MAP = {
    "": "Sin entregar",
    # «En proceso» es la carpeta cuyo armado empezó pero que todavía NO se
    # entregó al cliente. Cuenta como sin entregar. *Confirmado por el usuario
    # (21-09-2026), cuando apareció el primer registro con ese estatus.*
    "en proceso": "Sin entregar",
    "en revision": "En revisión",
    "revision": "En revisión",
    "observada": "Observada",
    "observado": "Observada",
    "rechazada": "Rechazada",
    "rechazado": "Rechazada",
    "aprobada": "Aprobada",
    "aprobado": "Aprobada",
}
# Una carpeta cuenta como ENTREGADA si ya entró al circuito de revisión: desde
# que está en manos del cliente, se entregó. Dentro de las entregadas hay una
# subcondición: las que YA TIENEN RESPUESTA del cliente —observada, rechazada o
# aprobada— frente a las que siguen en revisión sin pronunciamiento.
# *Criterio del usuario (21-09-2026).*
CTOP_ENTREGADAS = {"En revisión", "Observada", "Rechazada", "Aprobada"}
CTOP_CON_RESPUESTA = {"Observada", "Rechazada", "Aprobada"}

# Estados de los detalles de terminación, agrupados en 3 categorías de gestión.
DT_MAP = {
    "cerrado": ("Cerrado", "cerrado"),
    "trabajo requerido": ("Trabajo requerido", "abierto"),
    "iniciado": ("Iniciado", "abierto"),
    "trabajo no aceptado": ("Trabajo no aceptado", "abierto"),
    # Mientras el estatus no diga «Cerrado», el detalle está ABIERTO. Antes
    # estos dos formaban un tercer grupo «en trámite» y el panel mostraba menos
    # abiertos que el propio Excel del cliente: en el área 2000, 3 contra los 5
    # que declara su hoja Resumen. *Regla del usuario (21-09-2026).*
    "listo para revision": ("Listo para revisión", "abierto"),
    "listo para cerrar": ("Listo para cerrar", "abierto"),
}
# Ya no cuentan aparte, pero saber cuántos esperan respuesta del cliente sigue
# sirviendo: son abiertos cuya pelota no es nuestra. Se informan como subconjunto
# de los abiertos, sin sumar al total.
DT_ESPERANDO_CLIENTE = ("Listo para revisión", "Listo para cerrar")

ESPECIALIDAD_MAP = {
    "electrica": "Eléctrica",
    "estructura": "Estructura",
    "instrumentacion y control": "Instrumentación y Control",
    "mecanica": "Mecánica",
    "oo.cc": "Obras Civiles",
    "obras civiles": "Obras Civiles",
    "piping": "Piping",
}
# Orden fijo para el heatmap y la leyenda (etiquetas cortas para el heatmap).
ESPECIALIDADES = ["Piping", "Eléctrica", "Instrumentación y Control",
                  "Mecánica", "Estructura", "Obras Civiles"]
ESP_CORTA = {"Instrumentación y Control": "Instr. y Control"}

avisos = []


def norm(v):
    """Minúsculas, sin tildes, sin espacios sobrantes."""
    if v is None:
        return ""
    s = str(v).strip().lower()
    s = "".join(c for c in unicodedata.normalize("NFD", s)
                if unicodedata.category(c) != "Mn")
    return " ".join(s.split())


def mapear(valor, tabla, campo):
    """Traduce un valor crudo a su forma canónica; avisa si es desconocido."""
    clave = norm(valor)
    if clave in tabla:
        return tabla[clave]
    avisos.append(f"{campo}: valor no reconocido «{valor}» — revisar clasificación")
    return str(valor).strip() if valor else "Sin dato"


def as_fecha(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, str) and v.strip():
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(v.strip(), fmt)
            except ValueError:
                pass
    return None


COLS_PENDIENTES = {
    "item": ("#",),                     "area": ("ubicacion",),
    "tipo": ("tipo",),                  "especialidad": ("especialidad",),
    "estatus": ("estatus",),            "vence": ("fecha de vencimiento",),
    "caminata": ("n° caminata", "nº caminata", "n caminata", "no caminata"),
}


# Solo para el listado P1 uno a uno; si el export no las trae, la celda va vacía.
COLS_P1 = {"desc": "descripcion", "listo": 'fecha de "listo para revision"'}


def detalle(g, corte):
    """Una fila de detalle —del estatus general o del listado de pendientes—."""
    est = g("estatus")
    if norm(est) in DT_MAP:
        estado, grupo = DT_MAP[norm(est)]
    else:
        estado, grupo = str(est).strip(), "abierto"
        avisos.append(f"Estatus detalle no reconocido «{est}» — "
                      f"contabilizado como ABIERTO por precaución")
    d = {
        "item": str(g("item")).strip() if g("item") not in (None, "") else "",
        # Vacío se guarda vacío, no como el texto «None»: así el aviso del
        # desglose por área dice «(vacío)» y no un valor inventado.
        "area": str(g("area")).strip() if g("area") not in (None, "") else "",
        "tipo": (g("tipo") or "").strip(),
        "especialidad": mapear(g("especialidad"), ESPECIALIDAD_MAP, "Especialidad"),
        "vence": as_fecha(g("vence")),
        "caminata": (g("caminata") or "").strip(),
    }
    return medir(d, estado, grupo, corte)


def medir(d, estado, grupo, corte):
    """Estado y plazos de un detalle a la fecha de corte."""
    v, abierto = d["vence"], grupo == "abierto"
    atraso = (corte - v).days if abierto and v and v < corte else 0
    d.update(estado=estado, grupo=grupo, vencido=atraso > 0, dias=atraso,
             sinFecha=abierto and v is None,
             porVencer=bool(abierto and v and corte <= v and (v - corte).days < 7))
    return d


def aplicar_pendientes(ruta, detalles, corte):
    """Pone P1 y P2 al día con el listado de pendientes que exporta el proyecto.

    El estatus general sale días antes y no alcanza a registrar lo último: al
    28-12-2026 daba P1 en 100% mientras el listado traía 46 P1 abiertos de la
    caminata de término de construcción. *El usuario indicó ese día que el
    listado es el estatus actualizado de P1 y P2.*

    El listado trae SOLO lo abierto, así que para P1 y P2:
      · lo que figura en él toma su estatus (y se agrega si el general no lo tenía);
      · lo que el general daba abierto y ya no figura, se cerró.
    Lo levantado y cerrado entre las dos fechas no aparece en ninguno de los dos:
    el total y los cerrados son un piso, y se avisa.
    """
    wb = libro(ruta)
    ws = hoja(wb, "Punch list", ruta)
    cp = cols_por_encabezado(ws, COLS_PENDIENTES, "Punch list")
    enc = {norm(v): i for i, v in enumerate(next(ws.iter_rows(max_row=1, values_only=True))) if v}
    celda = lambda fila, k: (fila[enc[COLS_P1[k]]] if COLS_P1[k] in enc and enc[COLS_P1[k]] < len(fila) else None)
    lista = {}
    for fila in ws.iter_rows(min_row=2, values_only=True):
        if all(v is None for v in fila):
            continue
        d = detalle(lambda k: fila[cp[k]] if cp[k] < len(fila) else None, corte)
        d["sector"] = p1x.limpio(re.sub(r"^[\w-]*?\d{4}[\w-]*\s+-\s+", "", d["area"]))
        d["desc"] = p1x.limpio(celda(fila, "desc"))
        d["listo"] = as_fecha(celda(fila, "listo"))
        # «3000 - Flotación» · «4000-4700-S - Sistema Eléctrico» → 3000 · 4000
        d["area"] = d["area"][:4] if d["area"][:4] in AREAS else d["area"]
        if d["grupo"] == "cerrado":
            sys.exit("El listado de pendientes trae ítems «Cerrado»: cambió de alcance "
                     "y no se puede usar para saber qué sigue abierto.")
        lista[d["item"]] = d
    tipos = {d["tipo"] for d in lista.values()}
    if not {"P1", "P2"} & tipos or tipos - {"P1", "P2", "P2.1"}:
        sys.exit(f"El listado de pendientes trae los tipos {sorted(tipos)} y se esperaban "
                 f"solo P1 y P2: revisar antes de usarlo como fuente.")
    previos, cerrados, movidos = {d["item"] for d in detalles}, Counter(), 0
    for d in detalles:
        n = lista.get(d["item"])
        if n:
            movidos += n["estado"] != d["estado"]
            d.update({k: n[k] for k in ("sector", "desc", "listo")})
            medir(d, n["estado"], n["grupo"], corte)
        elif d["tipo"] in tipos and d["grupo"] == "abierto":
            cerrados[d["tipo"]] += 1
            medir(d, "Cerrado", "cerrado", corte)
        else:
            medir(d, d["estado"], d["grupo"], corte)
    nuevos = [d for k, d in lista.items() if k not in previos]
    detalles += nuevos
    cn = Counter(d["tipo"] for d in nuevos)
    txt = lambda c: " y ".join(f"{v} {k}" for k, v in sorted(c.items())) or "ninguno"
    if nuevos:
        avisos.append(f"El listado de pendientes agrega {len(nuevos)} detalles que el estatus "
                      f"general no tiene: {txt(cn)}. Los que se hayan levantado y cerrado "
                      f"entre las dos fechas no figuran en ninguno, así que el % de cierre es un piso")
    if cerrados:
        avisos.append(f"{txt(cerrados)} figuraban abiertos en el estatus general y ya no están "
                      f"en el listado de pendientes: se cuentan como cerrados")
    return {"nuevos": dict(cn), "cerrados": dict(cerrados), "cambianEstatus": movidos,
            "abiertos": len(lista),
            "origen": dict(Counter(d["caminata"] for d in nuevos))}


def leer(ruta, respaldo=None):
    wb = libro(ruta)

    # --- fecha de corte, desde la hoja Resumen -------------------------------
    corte = None
    if "Resumen" in wb.sheetnames:
        for fila in wb["Resumen"].iter_rows(min_row=1, max_row=6, values_only=True):
            for i, celda in enumerate(fila):
                if isinstance(celda, str) and "fecha actualiz" in norm(celda):
                    for siguiente in fila[i + 1:]:
                        if isinstance(siguiente, datetime):
                            corte = siguiente
                            break
            if corte:
                break
    if corte is None:
        corte = respaldo or datetime.now()
        avisos.append("No se encontró «Fecha actualización» en la hoja Resumen; "
                      f"se usa {corte:%d-%m-%Y} para calcular vencidos"
                      + ("" if respaldo else " (la fecha de hoy: pásala con --hoy "
                         "si estás reprocesando un corte pasado)") + ".")

    # --- caminatas y carpetas TOP -------------------------------------------
    # Las columnas se resuelven por su encabezado (fila 1). Leer por posición ya
    # falló dos veces en una misma semana en los otros dos frentes —el log de
    # MASA y el REPORTE GERENCIAL insertaron columnas—, y este archivo viene del
    # mismo cliente. Si falta una columna esencial, el archivo no se lee.
    hc = hoja(wb, "BD Caminatas-CTOP", ruta)
    cc = cols_por_encabezado(hc, COLS_CAMINATAS, "BD Caminatas-CTOP")
    caminatas = []
    for fila in hc.iter_rows(min_row=2, values_only=True):
        if fila[cc["item"]] is None:
            continue
        g = lambda k: fila[cc[k]] if cc[k] < len(fila) else None
        caminatas.append({
            "clasificacion": (g("clasificacion") or "").strip(),
            # Vacío se guarda vacío, no como el texto «None»: así el aviso del
            # desglose por área dice «(vacío)» y no un valor inventado.
            "area": str(g("area")).strip() if g("area") not in (None, "") else "",
            "subsistema": str(g("subsistema")).strip(),
            "c80": mapear(g("c80"), CAMINATA_MAP, "Caminata 80%"),
            "c100": mapear(g("c100"), CAMINATA_MAP, "Caminata 100%"),
            "ctop": mapear(g("ctop"), CTOP_MAP, "Estatus CTOP"),
        })

    # --- detalles de terminación --------------------------------------------
    hd = hoja(wb, "BD Detalles Terminación", ruta)
    cd = cols_por_encabezado(hd, COLS_DETALLES, "BD Detalles Terminación")
    detalles = []
    for fila in hd.iter_rows(min_row=2, values_only=True):
        if all(v is None for v in fila):
            continue
        g = lambda k: fila[cd[k]] if cd[k] < len(fila) else None
        detalles.append(detalle(g, corte))

    return corte, caminatas, detalles


def resumir(filas):
    """Agrega un conjunto de detalles en el resumen de gestión."""
    return {
        "total": len(filas),
        "cerrados": sum(1 for d in filas if d["grupo"] == "cerrado"),
        # Se conserva en 0 para que la portada y la auditoría sigan cerrando
        # `cerrados + abiertos + tramite = total` sin tocar nada más.
        "tramite": sum(1 for d in filas if d["grupo"] == "tramite"),
        "esperandoCliente": sum(1 for d in filas if d["estado"] in DT_ESPERANDO_CLIENTE),
        "abiertos": sum(1 for d in filas if d["grupo"] == "abierto"),
        # Abierto se parte en dos según de quién depende: lo que falta ejecutar y
        # lo que ya está hecho y en revisión del cliente. *Pedido por el usuario
        # (28-12-2026).* Los «no aceptados» son los que el cliente devolvió.
        "porEjecutar": sum(1 for d in filas if d["grupo"] == "abierto"
                           and d["estado"] not in DT_ESPERANDO_CLIENTE),
        "noAceptados": sum(1 for d in filas if d["estado"] == "Trabajo no aceptado"),
        "vencidos": sum(1 for d in filas if d["vencido"]),
        # «Vencido» y «esperando al cliente» se pisan: al 21-12-2026, 5 de los 24
        # P2 que esperan revisión también están vencidos. Restar los dos de los
        # abiertos daba 49 en plazo cuando son 54, así que se cuentan aquí.
        "vencidosEnCliente": sum(1 for d in filas if d["vencido"]
                                 and d["estado"] in DT_ESPERANDO_CLIENTE),
        "enPlazoPorTrabajar": sum(1 for d in filas if d["grupo"] == "abierto" and not d["vencido"]
                                  and d["estado"] not in DT_ESPERANDO_CLIENTE),
        # En plazo y por trabajar, pero vencen antes del próximo corte semanal.
        "porVencer": sum(1 for d in filas if d["porVencer"]
                         and d["estado"] not in DT_ESPERANDO_CLIENTE),
        # Sin fecha comprometida un detalle nunca se atrasa: hay que nombrarlos.
        "sinFecha": sum(1 for d in filas if d["sinFecha"]),
        # Lo que está en poder de BSMT se parte en atrasado, en plazo y sin fecha:
        # sin fecha comprometida no se puede afirmar que esté en plazo.
        "sinFechaPorEjecutar": sum(1 for d in filas if d["sinFecha"]
                                   and d["estado"] not in DT_ESPERANDO_CLIENTE),
    }


def construir(corte, caminatas, detalles):
    p1 = [d for d in detalles if d["tipo"] == "P1"]
    p2 = [d for d in detalles if d["tipo"] == "P2"]

    cam_area = {}
    for a in AREAS:
        sub = [c for c in caminatas if c["area"] == a]
        cam_area[a] = {
            "subs": len(sub),
            "c80": sum(1 for c in sub if c["c80"] == "Realizada"),
            "c100": sum(1 for c in sub if c["c100"] == "Realizada"),
            "prox": sum(1 for c in sub if c["c100"] == "Próxima a realizar"),
            "prog": sum(1 for c in sub if c["c100"] == "Por programar"),
        }

    ctop_area = {}
    for a in AREAS:
        sub = [c for c in caminatas if c["area"] == a]
        cnt = Counter(c["ctop"] for c in sub)
        ctop_area[a] = {
            "total": len(sub),
            "rev": cnt.get("En revisión", 0),
            "obs": cnt.get("Observada", 0),
            "rech": cnt.get("Rechazada", 0),
            "aprob": cnt.get("Aprobada", 0),
        }

    ctop_global = Counter(c["ctop"] for c in caminatas)
    entregadas = sum(v for k, v in ctop_global.items() if k in CTOP_ENTREGADAS)
    con_respuesta = sum(v for k, v in ctop_global.items() if k in CTOP_CON_RESPUESTA)

    # Los tres tramos tienen que sumar el universo. Si el cliente estrena un
    # estatus que no está en CAMINATA_MAP, el aviso de `mapear` es fácil de
    # pasar por alto, pero el subsistema desaparece del desglose sin dejar
    # rastro. Esto lo dice con nombre y apellido.
    _tramos = (sum(1 for c in caminatas if c["c100"] == "Realizada")
               + sum(1 for c in caminatas if c["c100"] == "Próxima a realizar")
               + sum(1 for c in caminatas if c["c100"] == "Por programar"))
    if _tramos != len(caminatas):
        _fuera = sorted({c["c100"] for c in caminatas
                         if c["c100"] not in ("Realizada", "Próxima a realizar",
                                              "Por programar")})
        avisos.append(f"El desglose de caminatas suma {_tramos} de {len(caminatas)}: "
                      f"{len(caminatas) - _tramos} subsistema(s) quedan fuera de los tres "
                      f"tramos por estatus sin homologar — {', '.join(repr(x) for x in _fuera)}")

    # AREAS es una lista fija. Los detalles cuyo área no está en ella —al corte
    # 28-09-2026 llegan 49 sin área, 29 de ellos P1 abiertos— entran igual en los
    # totales, que es lo correcto, pero **desaparecen del desglose por área**: la
    # tabla suma 590 P1 abiertos mientras la tarjeta dice 619. La hoja Resumen del
    # cliente tampoco los tabula, así que el hueco se ve idéntico en las dos
    # fuentes y por eso es fácil de no notar. Se declara con nombre y cantidad.
    fuera = [d for d in detalles if d["area"] not in AREAS]
    fuera_p1 = [d for d in fuera if d["tipo"] == "P1" and d["grupo"] == "abierto"]
    if fuera:
        etiquetas = sorted({d["area"] or "(vacío)" for d in fuera})
        avisos.append(f"{len(fuera)} detalle(s) con área fuera de {'/'.join(AREAS)} "
                      f"—{', '.join(repr(x) for x in etiquetas)}—: suman a los totales pero "
                      f"no aparecen en el desglose por área ({len(fuera_p1)} son P1 abiertos)")

    # Abiertos por disciplina × área, P1 y P2 cada uno con el suyo.
    # Solo lo que falta ejecutar: lo que revisa el cliente no se concentra aquí.
    def cruce(lista):
        return [[sum(1 for d in lista if d["especialidad"] == e
                     and d["area"] == a and d["grupo"] == "abierto"
                     and d["estado"] not in DT_ESPERANDO_CLIENTE)
                 for a in AREAS] for e in ESPECIALIDADES]
    heat, heat_p2 = cruce(p1), cruce(p2)

    datos = {
        "meta": {
            "corte": corte.strftime("%Y-%m-%d"),
            "corte_texto": corte.strftime("%d-%m-%Y"),
            "generado": datetime.now().strftime("%Y-%m-%d %H:%M"),
        },
        # Va en el JSON y no escrito en el HTML: así sobrevive a cada
        # regeneración y se quita borrando la constante.
        "avisoDatos": AVISO_DATOS,
        "areas": AREAS,
        # Lo que queda fuera del desglose por área, para que la diferencia entre
        # la suma de las áreas y el total esté explicada en el propio JSON.
        "fueraDeArea": {
            "detalles": len(fuera),
            "p1Abiertos": len(fuera_p1),
            "etiquetas": sorted({d["area"] or "(vacío)" for d in fuera}),
        },
        "areaNames": AREA_NOMBRES,
        "cam": {
            "global": {
                "subs": len(caminatas),
                "c80": sum(1 for c in caminatas if c["c80"] == "Realizada"),
                "c100": sum(1 for c in caminatas if c["c100"] == "Realizada"),
                "prox": sum(1 for c in caminatas if c["c100"] == "Próxima a realizar"),
                "prog": sum(1 for c in caminatas if c["c100"] == "Por programar"),
            },
            "byArea": cam_area,
            "pend": [[c["area"], c["subsistema"], c["c100"]]
                     for c in caminatas if c["c100"] != "Realizada"],
        },
        "ctop": {
            "global": {
                "total": len(caminatas),
                "entregadas": entregadas,
                "conRespuesta": con_respuesta,
                "rev": ctop_global.get("En revisión", 0),
                "obs": ctop_global.get("Observada", 0),
                "rech": ctop_global.get("Rechazada", 0),
                "aprob": ctop_global.get("Aprobada", 0),
                "pend": ctop_global.get("Sin entregar", 0),
            },
            "byArea": ctop_area,
            "detalle": [[c["area"], c["subsistema"], c["ctop"]]
                        for c in caminatas if c["ctop"] in CTOP_ENTREGADAS],
        },
        "dt": {
            "global": resumir(detalles),
            "tipos": {t: resumir([d for d in detalles if d["tipo"] == t])
                      for t in ("P1", "P2", "P3")},
            "p1Abiertos": sorted(({
                "n": d["item"], "area": d["area"], "areaNom": AREA_NOMBRES.get(d["area"], ""), "zona": "",
                "sector": d.get("sector", ""), "sectorNom": "", "disc": d["especialidad"], "tag": "",
                "desc": d.get("desc", ""), "cam": d["caminata"], "levantado": "",
                "vence": d["vence"].strftime("%d-%m-%Y") if d["vence"] else "",
                "venceISO": d["vence"].strftime("%Y-%m-%d") if d["vence"] else "", "venceAntes": "",
                "tiene": "cliente" if d["estado"] in DT_ESPERANDO_CLIENTE else "bsmt",
                "plazo": "atrasado" if d["vencido"] else "sinFecha" if d["sinFecha"] else "plazo",
                "nota": (f"Listo para revisión desde el {d['listo']:%d-%m-%Y}"
                         if d["estado"] in DT_ESPERANDO_CLIENTE and d.get("listo")
                         else "El cliente lo devolvió como no aceptado" if d["estado"] == "Trabajo no aceptado" else ""),
            } for d in p1 if d["grupo"] == "abierto"), key=p1x.orden),
            "p1Esp": {e: resumir([d for d in p1 if d["especialidad"] == e])
                      for e in ESPECIALIDADES},
            "p1Area": {a: resumir([d for d in p1 if d["area"] == a]) for a in AREAS},
            # P2 por área y especialidad, en paralelo a P1: las dos se gestionan
            # y mirarlas juntas escondía dónde está cada una.
            # *Pedido del usuario (21-12-2026).*
            "p2Area": {a: resumir([d for d in p2 if d["area"] == a]) for a in AREAS},
            "p2Esp": {e: resumir([d for d in p2 if d["especialidad"] == e])
                      for e in ESPECIALIDADES},
            # Antigüedad de lo vencido, por prioridad, igual que en Desaladora.
            "antiguedadPorPrioridad": {"P1": antiguedad(p1), "P2": antiguedad(p2)},
            "hm": {"esp": [ESP_CORTA.get(e, e) for e in ESPECIALIDADES], "vals": heat,
                   "valsP2": heat_p2},
            "p1AbiertosPorOrigen": dict(Counter(
                d["caminata"] for d in p1 if d["grupo"] == "abierto")),
        },
    }
    return datos


def antiguedad(filas):
    """Días vencidos: mediana y máximo de los abiertos con fecha cumplida."""
    dias = sorted(d["dias"] for d in filas if d["dias"] > 0)
    return {"max": dias[-1] if dias else 0,
            "mediana": dias[len(dias) // 2] if dias else 0}


def semaforo(datos):
    """Clasifica cada área. Devuelve {area: (clase, etiqueta)}.

    **P1 y P2 puntúan con el mismo umbral**, sobre el peor de los dos: son dos
    frentes con plazos distintos y medir solo P1 dejaba «Al día» un área con P2
    en 25% de cierre y sus 3 abiertos vencidos —el área 8000 al corte
    21-12-2026—. *Cambio pedido por el usuario (21-12-2026).*

    Un frente sin detalles levantados no arrastra al área: su cierre se toma
    como 100, igual que ya hacía P1 cuando el área no tenía P1.
    """
    out = {}
    for a in datos["areas"]:
        c = datos["cam"]["byArea"][a]
        p = datos["dt"]["p1Area"][a]
        p2 = (datos["dt"].get("p2Area") or {}).get(a)
        t = datos["ctop"]["byArea"][a]
        pct_c100 = 100 * c["c100"] / c["subs"] if c["subs"] else 0
        pct_p1 = 100 * p["cerrados"] / p["total"] if p["total"] else 100
        pct_p2 = 100 * p2["cerrados"] / p2["total"] if p2 and p2["total"] else 100
        pct_dt = min(pct_p1, pct_p2)
        entregadas = t["rev"] + t["obs"] + t["rech"] + t["aprob"]
        if pct_c100 < 60 or pct_dt < 50:
            out[a] = ("crit", "Crítico")
        elif pct_c100 >= 100 and pct_dt >= 90 and entregadas == t["total"]:
            out[a] = ("good", "Al día")
        elif pct_c100 >= 90 and pct_dt >= 90:
            out[a] = ("good", "Al día")
        else:
            out[a] = ("warn", "Atención")
    return out


def comparar(nuevo, anterior):
    # Solo compara si el archivo previo tiene el mismo esquema que este script
    # genera (una corrida anterior de actualizar.py).
    if not anterior or "cam" not in anterior or "meta" not in anterior:
        return []
    lineas = []

    def delta(etiqueta, a, b, sufijo=""):
        d = b - a
        if d:
            lineas.append(f"  {etiqueta}: {a} → {b} ({d:+d}{sufijo})")

    delta("Caminatas 100% realizadas",
          anterior["cam"]["global"]["c100"], nuevo["cam"]["global"]["c100"])
    delta("Carpetas TOP entregadas",
          anterior["ctop"]["global"]["entregadas"], nuevo["ctop"]["global"]["entregadas"])
    delta("Carpetas TOP rechazadas",
          anterior["ctop"]["global"]["rech"], nuevo["ctop"]["global"]["rech"])
    delta("Carpetas TOP aprobadas",
          anterior["ctop"]["global"]["aprob"], nuevo["ctop"]["global"]["aprob"])
    delta("P1 cerrados",
          anterior["dt"]["tipos"]["P1"]["cerrados"], nuevo["dt"]["tipos"]["P1"]["cerrados"])
    delta("P1 abiertos",
          anterior["dt"]["tipos"]["P1"]["abiertos"], nuevo["dt"]["tipos"]["P1"]["abiertos"])
    delta("P1 vencidos",
          anterior["dt"]["tipos"]["P1"]["vencidos"], nuevo["dt"]["tipos"]["P1"]["vencidos"])
    return lineas


def actualizar_historial(datos):
    """Mantiene historial.json: una entrada por fecha de corte.

    Permite mostrar la variación semana a semana en el panel y el PPT.
    Si se vuelve a procesar un corte ya registrado, se reemplaza esa entrada
    (para poder corregir una carga sin duplicar la semana).
    """
    ruta = AQUI / "historial.json"
    historia = []
    if ruta.exists():
        try:
            historia = json.loads(ruta.read_text(encoding="utf-8"))
        except Exception:
            avisos.append("historial.json ilegible; se recrea desde este corte.")
            historia = []

    c, t, p1 = datos["cam"]["global"], datos["ctop"]["global"], datos["dt"]["tipos"]["P1"]
    entrada = {
        "corte": datos["meta"]["corte"],
        "corte_texto": datos["meta"]["corte_texto"],
        "cam80": c["c80"], "cam100": c["c100"], "subs": c["subs"],
        "camProx": c["prox"], "camProg": c["prog"],
        "topEntregadas": t["entregadas"], "topRev": t["rev"],
        "topObs": t["obs"], "topRech": t["rech"], "topAprob": t["aprob"],
        "topConRespuesta": t["conRespuesta"],
        "p1Total": p1["total"], "p1Cerrados": p1["cerrados"],
        "p1Abiertos": p1["abiertos"], "p1Vencidos": p1["vencidos"],
    }
    historia = [h for h in historia if h.get("corte") != entrada["corte"]]
    historia.append(entrada)
    historia.sort(key=lambda h: h["corte"])
    ruta.write_text(json.dumps(historia, ensure_ascii=False, indent=1), encoding="utf-8")
    return historia


MARCA_INI = "<!-- === DATOS:INICIO ==="
MARCA_FIN = "<!-- === DATOS:FIN === -->"


def inyectar_en_html(ruta_html, datos):
    """Reemplaza el bloque de datos dentro de index.html.

    Se inyecta en el propio HTML (en vez de un .js aparte) para que el panel
    siga siendo UN archivo portable: se puede enviar por correo tal cual.
    """
    if not ruta_html.exists():
        avisos.append(f"No se encontró {ruta_html.name}; solo se escribió el JSON.")
        return
    html = ruta_html.read_text(encoding="utf-8")
    i, f = html.find(MARCA_INI), html.find(MARCA_FIN)
    if i == -1 or f == -1 or f < i:
        avisos.append(f"No se encontraron las marcas DATOS en {ruta_html.name}; "
                      f"el panel quedó con los datos anteriores.")
        return
    bloque = (
        MARCA_INI + " (bloque generado por actualizar.py — no editar a mano) -->\n"
        "<script>\nconst D = "
        + json.dumps(datos, ensure_ascii=False, indent=1)
        + ";\n</script>\n"
    )
    ruta_html.write_text(html[:i] + bloque + html[f:], encoding="utf-8")


def main():
    # El corte de Arqueros lo declara el propio Excel («Fecha actualización» de
    # la hoja Resumen), que es la fuente correcta. --hoy solo existe para el
    # respaldo: si esa celda no viene, antes se usaba la fecha del día en
    # silencio y el proyecto quedaba con un corte distinto al de los otros dos.
    argv = sys.argv[1:]
    respaldo = None
    if "--hoy" in argv:
        i = argv.index("--hoy")
        if i + 1 >= len(argv):
            sys.exit("--hoy necesita una fecha AAAA-MM-DD")
        try:
            respaldo = datetime.strptime(argv[i + 1], "%Y-%m-%d")
        except ValueError:
            sys.exit("--hoy debe ser AAAA-MM-DD")
        argv = argv[:i] + argv[i + 2:]
    pendientes = None
    if "--pendientes" in argv:
        i = argv.index("--pendientes")
        if i + 1 >= len(argv) or not Path(argv[i + 1]).expanduser().exists():
            sys.exit("--pendientes necesita la ruta del listado de P1 y P2 abiertos")
        pendientes = Path(argv[i + 1]).expanduser()
        argv = argv[:i] + argv[i + 2:]
    if not argv:
        sys.exit(__doc__)
    ruta = Path(argv[0]).expanduser()
    if not ruta.exists():
        sys.exit(f"No existe el archivo: {ruta}")

    destino_json = AQUI / "estatus_datos.json"
    anterior = None
    if destino_json.exists():
        try:
            anterior = json.loads(destino_json.read_text(encoding="utf-8"))
        except Exception:
            anterior = None

    corte, caminatas, detalles = leer(ruta, respaldo)
    general, pend = corte, None
    if pendientes:
        corte = respaldo or datetime.now()
        if corte < general:
            sys.exit(f"El listado de pendientes ({corte:%d-%m-%Y}) es anterior al estatus "
                     f"general ({general:%d-%m-%Y}): no puede actualizarlo.")
        pend = aplicar_pendientes(pendientes, detalles, corte)
    datos = construir(corte, caminatas, detalles)
    # Dos fechas, como en Desaladora: carpetas y caminatas son del estatus
    # general; P1 y P2, y los atrasos, del listado de pendientes.
    datos["meta"]["corteGeneral"] = f"{general:%d-%m-%Y}"
    datos["pendientes"] = pend
    if not pend and anterior and anterior.get("pendientes") \
            and datos["dt"]["global"]["total"] < anterior["dt"]["global"]["total"]:
        avisos.append(f"El corte anterior incorporó el listado de pendientes y este trae menos "
                      f"detalles ({anterior['dt']['global']['total']} → {datos['dt']['global']['total']}): "
                      f"pedir el listado de P1 y P2 abiertos, o se pierden de vista")
    datos["semaforo"] = semaforo(datos)

    historia = actualizar_historial(datos)
    q, t0 = datos["dt"]["tipos"], datos["ctop"]["global"]
    datos["historia"], datos["previoCierre"] = historial_cierre.registrar(
        "ARQUEROS", datos["meta"]["corte"], q.get("P1"), q.get("P2"),
        t0["aprob"], t0["total"], t0["entregadas"])
    # La entrada previa (si existe) alimenta la variación semanal del panel.
    previas = [h for h in historia if h["corte"] < datos["meta"]["corte"]]
    datos["previo"] = previas[-1] if previas else None

    destino_json.write_text(
        json.dumps(datos, ensure_ascii=False, indent=1), encoding="utf-8")
    inyectar_en_html(AQUI / "index.html", datos)

    g, c, t, p1 = (datos["dt"]["global"], datos["cam"]["global"],
                   datos["ctop"]["global"], datos["dt"]["tipos"]["P1"])
    pc = lambda a, b: f"{100*a/b:.1f}%".replace(".", ",") if b else "—"

    print(f"\nCorte: {datos['meta']['corte_texto']}")
    print(f"  Caminatas 80%       {c['c80']}/{c['subs']}  {pc(c['c80'], c['subs'])}")
    print(f"  Caminatas 100%      {c['c100']}/{c['subs']}  {pc(c['c100'], c['subs'])}")
    print(f"  Carpetas TOP entr.  {t['entregadas']}/{t['total']}  "
          f"{pc(t['entregadas'], t['total'])}   "
          f"(aprobadas {t['aprob']} · rechazadas {t['rech']} · en revisión {t['rev']})")
    print(f"    con respuesta del cliente  {t['conRespuesta']}/{t['entregadas']} "
          f"entregadas   ·   {t['rev']} sin pronunciamiento")
    print(f"  Cierre P1           {p1['cerrados']}/{p1['total']}  "
          f"{pc(p1['cerrados'], p1['total'])}   "
          f"(abiertos {p1['abiertos']} · vencidos {p1['vencidos']})")
    print(f"  Detalles totales    {g['total']}  "
          f"(cerrados {g['cerrados']} · abiertos {g['abiertos']}"
          + (f", de ellos {g['esperandoCliente']} esperando revisión del cliente"
             if g.get("esperandoCliente") else "") + ")")

    cambios = comparar(datos, anterior)
    if cambios:
        print("\nCambios respecto de la corrida anterior "
              f"(corte {anterior['meta']['corte_texto']}):")
        print("\n".join(cambios))

    if avisos:
        print("\n⚠  AVISOS — revisar antes de publicar:")
        for a in sorted(set(avisos)):
            print(f"  · {a}")

    print(f"\nEscritos: {destino_json.name}, index.html")
    print("index.html quedó actualizado y sigue siendo un archivo único portable.")


if __name__ == "__main__":
    main()
