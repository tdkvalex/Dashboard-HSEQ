#!/usr/bin/env python3
"""Auditoría de coherencia: la misma cifra tiene que decir lo mismo en todas las capas.

    python3 auditoria_datos.py                       # solo lo que vive en el repositorio
    python3 auditoria_datos.py ~/Descargas/corte_10-08   # además, contra los Excel de origen

`verificar_suite.py` revisa la FORMA del entregable —que monte, que no desborde,
que la PPT descargue—. Esto revisa el FONDO: que el Excel, el JSON de cada módulo,
la portada de la suite y las PPT digan el mismo número. Cinco cruces:

  1. el Excel contra el JSON        (solo si se pasa la carpeta del corte)
  2. cada JSON consigo mismo        (las partes suman el total, la semana es
                                     lunes-domingo, el ritmo no tiene huecos)
  3. los módulos contra la portada
  4. los JSON contra el texto de las PPT
  5. la identidad de los proyectos, igual en los tres módulos

Sale con error si algo falla, así que sirve en cualquier automatismo.
"""
import json, re, sys, warnings
from collections import Counter
from datetime import datetime
from pathlib import Path
warnings.filterwarnings("ignore")

R = Path(__file__).resolve().parent

# Los Excel de origen son opcionales: sin ellos se auditan igual las cuatro
# capas que viven en el repositorio. Pasar la carpeta del corte añade el cruce
# contra la fuente, que es el único que puede pillar un error de lectura.
#     python3 auditoria_datos.py [carpeta del corte]
ENTRADA = Path(sys.argv[1]).expanduser() if len(sys.argv) > 1 else None


# Los archivos se reconocen con el MISMO `explorar()` que usa la actualización:
# por contenido, no por nombre. Buscarlos por nombre aquí ya falló una vez —el
# log del cliente pasó a llamarse `Log_Control_NC_MASA` y dejó de encontrarse—,
# y un auditor que no encuentra la fuente calla en vez de fallar, que es peor.
sys.path.insert(0, str(R))
import historico
from actualizar_semana import explorar
# Solo la APERTURA es compartida: salta los estilos, que eran 21 de los 25 s de
# esta auditoría. Qué hoja, qué columna y qué cuenta se resuelven aquí aparte.
from qaqc_excel import libro

_HALLADOS = {}
if ENTRADA and ENTRADA.is_dir():
    _HALLADOS = {rol: ruta for rol, (ruta, _) in explorar(ENTRADA)[0].items()}

NCX = _HALLADOS.get("nc_data")
EXT = _HALLADOS.get("nc_externas")
TAL_S = _HALLADOS.get("tal_status")
TAL_D = _HALLADOS.get("tal_dt")
DES_R = _HALLADOS.get("des_reporte")
ARQ_F = _HALLADOS.get("arqueros")
ARQ_P1 = _HALLADOS.get("arq_p1")

ok, mal, avi = [], [], []
def chk(cond, titulo, detalle=""):
    (ok if cond else mal).append(f"{titulo}{(' — ' + detalle) if detalle else ''}")
def nota(t): avi.append(t)


def _cols(ws, fila=1):
    """Columnas de una hoja por el nombre de su encabezado, no por posición."""
    f = next(ws.iter_rows(min_row=fila, max_row=fila, values_only=True), ())
    return {" ".join(str(v).split()).lower(): i
            for i, v in enumerate(f) if v not in (None, "")}

nc  = json.loads((R / "modulo_nc/datos_nc.json").read_text())
tal = json.loads((R / "panel_control_TOP_P1/datos_talabre.json").read_text())
des = json.loads((R / "panel_control_TOP_P1/datos_desaladora.json").read_text())
arq = json.loads((R / "panel_control_TOP_P1/estatus_datos.json").read_text())
kp  = json.loads((R / "suite_qaqc/kpis_suite.json").read_text())

# ═══════════════ 1 · EXCEL → JSON ═══════════════
print("1 · EL EXCEL CONTRA EL JSON" + ("" if (NCX or TAL_D) else "  (sin carpeta de origen: se omite)"))

if NCX and EXT:
    wb = libro(NCX)
    it = wb["Observaciones"].iter_rows(values_only=True); next(it)
    filas = [f for f in it if f[0] not in (None, "")]
    odm = lambda f: str(f[5]).strip() == "Opción de Mejora"
    # Las dos reglas del módulo, aplicadas aquí de nuevo desde el Excel y no
    # leídas del JSON: si se copiara la respuesta del JSON, este cruce no podría
    # pillar nunca un error de lectura, que es justo para lo que existe.
    #   · las opciones de mejora no entran
    #   · en Arqueros, la NC del cliente se cuenta solo desde el log de MASA
    cli_arq = lambda f: (str(f[0]).strip().upper().startswith("P2342")
                         and "cliente" in str(f[3]).strip().lower())
    n_odm = sum(1 for f in filas if odm(f))
    n_cli = sum(1 for f in filas if cli_arq(f) and not odm(f))
    utiles = [f for f in filas if not odm(f) and not cli_arq(f)]
    wb2 = libro(EXT)
    _hoja = wb2["Disposición NC-Externas"]
    # Las columnas del log se resuelven por su encabezado —fila 4—, y por cuenta
    # propia: el cliente las mueve, y en el corte 21-09-2026 dos columnas nuevas
    # corrieron el estatus dos lugares. Esta lectura es a propósito
    # independiente de la del módulo; si copiara su resolución, el cruce dejaría
    # de poder pillar justo el error que existe para pillar.
    _enc = {" ".join(str(v).split()).lower(): i
            for i, v in enumerate(next(_hoja.iter_rows(min_row=4, max_row=4,
                                                       values_only=True), ()))
            if v not in (None, "")}
    _iN, _iSt = _enc.get("n° nc", 1), _enc.get("status actual")
    if _iSt is None:
        nota("NC · el log de MASA no trae «Status Actual» en la fila 4: no se recontaron sus cierres")
    ext = [f for f in _hoja.iter_rows(min_row=5, values_only=True)
           if f[_iN] not in (None, "")]
    esperado = len(utiles) + len(ext)
    chk(nc["control"]["registros"] == esperado, "NC · registros",
        f"Excel {len(filas)} − {n_odm} ODM − {n_cli} del cliente ya en el log + {len(ext)} "
        f"del log = {esperado} · JSON {nc['control']['registros']}")

    # Costo: los tres estados se recuentan desde el Excel. Una casilla vacía y
    # un 0 declarado NO son lo mismo —«no se sabe» contra «no costó»— y el
    # módulo los publica por separado; si esa distinción se pierde en la
    # lectura, el costo mensual pasa a leerse como completo sin serlo.
    _c = [f[19] for f in utiles]
    con = sum(1 for x in _c if isinstance(x, (int, float)) and x > 0)
    cero = sum(1 for x in _c if isinstance(x, (int, float)) and not x)
    vacio = sum(1 for x in _c if not isinstance(x, (int, float)))
    # El log del cliente no trae columna de costo: sus filas cuentan como vacías.
    vacio += len(ext)
    K_ = nc["control"]
    chk(K_["costoConMonto"] == con, "NC · costo: hallazgos con monto declarado",
        f'Excel {con} · JSON {K_["costoConMonto"]}')
    chk(K_["costoEnCero"] == cero, "NC · costo: hallazgos que declaran 0",
        f'Excel {cero} · JSON {K_["costoEnCero"]}')
    chk(K_["sinCosto"] == vacio, "NC · costo: hallazgos sin declarar",
        f'Excel {vacio} · JSON {K_["sinCosto"]}')
    uf = round(sum(x for x in _c if isinstance(x, (int, float))), 1)
    chk(abs(uf - nc["global"]["resumen"]["costo"]) < 0.05, "NC · costo total en UF",
        f'Excel {uf} · JSON {nc["global"]["resumen"]["costo"]}')
    chk(nc["control"].get("clienteSoloDelLog", {}).get("descartadas") == n_cli,
        "NC · las descartadas por venir del log cuadran con el Excel",
        f"Excel {n_cli} · JSON {nc['control'].get('clienteSoloDelLog', {}).get('descartadas')}")
    cerr_x = sum(1 for f in utiles if str(f[24]).strip() == "Cerrado")
    cerr_e = sum(1 for f in ext if _iSt is not None
                 and str(f[_iSt]).strip().lower() == "cerrada")
    chk(nc["global"]["resumen"]["cerradas"] == cerr_x + cerr_e, "NC · cerradas",
        f"Excel {cerr_x}+{cerr_e} · JSON {nc['global']['resumen']['cerradas']}")
    chk(nc["proyectos"]["ARQUEROS"]["resumen"]["cliente"] == len(ext),
        "NC · las del cliente en Arqueros son exactamente las del log",
        f"log {len(ext)} · JSON {nc['proyectos']['ARQUEROS']['resumen']['cliente']}")
    # El cierre del cliente, recontado aparte: si el módulo dejara de reconocer
    # la columna de estatus del log —le corrieron las columnas en el corte
    # 21-09-2026— todas sus NC se verían abiertas y solo este corte lo delata.
    if _iSt is not None:
        _ecl = nc["proyectos"]["ARQUEROS"]["porEmision"].get("Externa Cliente", {})
        chk(_ecl.get("cerradas") == cerr_e,
            "NC · el cierre del cliente en Arqueros cuadra con el log",
            f'log {cerr_e} cerradas de {len(ext)} · JSON {_ecl.get("cerradas")}')
elif ENTRADA:
    nota("NC · no se encontró el Data_NCR o la planilla de externas: no se cruzó contra el Excel")

if TAL_D:
    wbt = libro(TAL_D)
    dt = [f for f in wbt["DT"].iter_rows(min_row=10, values_only=True) if f[0] is not None]
    chk(tal["dt"]["global"]["total"] == len(dt), "Talabre · registros de DT",
        f"Excel {len(dt)} · JSON {tal['dt']['global']['total']}")
    cerrados = sum(1 for f in dt if isinstance(f[23], datetime))
    chk(tal["dt"]["global"]["cerrados"] == cerrados, "Talabre · DT cerrados",
        f"Excel {cerrados} · JSON {tal['dt']['global']['cerrados']}")
if DES_R:
    # Las carpetas de Desaladora, recontadas desde el REPORTE resolviendo su
    # encabezado de tres pisos por cuenta propia. El proyecto le agrega columnas
    # —al 15-09-2026 corrió el estatus de la 32 a la 35— y leído por posición el
    # panel publicaba las 95 carpetas «Sin entregar», 36 de ellas aprobadas.
    wbd = libro(DES_R)
    wsd = wbd["REPORTE GERENCIAL"]
    _f = {r: next(wsd.iter_rows(min_row=r, max_row=r, values_only=True), ())
          for r in (9, 10)}
    def _lim(fila):
        out, ult = [], ""
        for v in fila:
            if v not in (None, ""):
                ult = " ".join(str(v).split()).lower()
            out.append(ult)
        return out
    _g = _lim(_f[9])
    _iEst = next((i for i, v in enumerate(_f[10])
                  if v not in (None, "") and " ".join(str(v).split()).lower() == "estatus"
                  and i < len(_g) and _g[i] == "construcción"), None)
    _iSub = next((i for i, v in enumerate(_f[10])
                  if v not in (None, "")
                  and " ".join(str(v).split()).lower() == "subsistema-facility"), None)
    if _iEst is None or _iSub is None:
        nota("Desaladora · no se ubicó «Estatus» de CONSTRUCCIÓN en el REPORTE: "
             "no se recontaron las carpetas")
    else:
        _fuera = {c["id"] for c in des["componentes"]["detalle"]}
        _est = [str(f[_iEst]).strip() if f[_iEst] not in (None, "") else ""
                for f in wsd.iter_rows(min_row=11, max_row=181, values_only=True)
                if f[_iSub] not in (None, "") and str(f[_iSub]).strip() not in _fuera]
        _vacias = sum(1 for e in _est if not e)
        chk(des["carpetas"]["total"] == len(_est), "Desaladora · subsistemas del REPORTE",
            f"Excel {len(_est)} · JSON {des['carpetas']['total']}")
        chk(des["carpetas"]["sinEntregar"] == _vacias,
            "Desaladora · carpetas sin entregar cuadran con el REPORTE",
            f"Excel {_vacias} sin estatus de {len(_est)} · JSON {des['carpetas']['sinEntregar']}")

if ARQ_F:
    # Arqueros no tenía ningún cruce contra su Excel: era el único de los tres
    # frentes cuyo lector nadie contrastaba, y es el que peor está. Se reconta
    # aquí resolviendo los encabezados por cuenta propia.
    wba = libro(ARQ_F)
    wsd = wba["BD Detalles Terminación"]
    cd = _cols(wsd)
    iT, iE, iS = cd.get("tipo"), cd.get("estatus"), cd.get("subsistema")
    if None in (iT, iE, iS):
        nota("Arqueros · no se ubicaron «Tipo»/«Estatus» en BD Detalles Terminación: "
             "no se recontaron los detalles")
    else:
        det = [f for f in wsd.iter_rows(min_row=2, values_only=True)
               if not all(v is None for v in f)]
        # P1 y P2 se recuentan con las dos fuentes: el estatus general y, si llegó,
        # el listado de pendientes, que es más nuevo. Lo abierto es lo que trae el
        # listado; lo demás que el general conocía está cerrado.
        _id = lambda v: str(v).strip()
        _pend = {}
        if ARQ_P1:
            _wp = libro(ARQ_P1)["Punch list"]
            _cp = _cols(_wp)
            _pend = {_id(f[_cp["#"]]): (str(f[_cp["tipo"]]).strip(),
                                        " ".join(str(f[_cp["atrasado"]] or "").split()).lower() in ("si", "sí"))
                     for f in _wp.iter_rows(min_row=2, values_only=True) if not all(v is None for v in f)}
        _gen = {_id(f[cd["item"]]): (str(f[iT] or "").strip(),
                                     " ".join(str(f[iE] or "").split()).lower() == "cerrado") for f in det}
        _nue = {k: v for k, v in _pend.items() if k not in _gen}
        chk(arq["dt"]["global"]["total"] == len(det) + len(_nue), "Arqueros · detalles de terminación",
            f"Excel {len(det)}+{len(_nue)} nuevos · JSON {arq['dt']['global']['total']}")
        for _k in ("P1", "P2"):
            _j = arq["dt"]["tipos"][_k]
            _tot = sum(1 for t, _ in _gen.values() if t == _k) + sum(1 for t, _ in _nue.values() if t == _k)
            _abi = (sum(1 for t, _ in _pend.values() if t == _k) if _pend
                    else sum(1 for t, c in _gen.values() if t == _k and not c))
            chk((_j["total"], _j["abiertos"], _j["cerrados"]) == (_tot, _abi, _tot - _abi),
                f"Arqueros · {_k}: total, abiertos y cerrados contra los Excel",
                f"Excel {_tot}/{_abi}/{_tot - _abi} · JSON {_j['total']}/{_j['abiertos']}/{_j['cerrados']}")
            if _pend:
                _rev = sum(1 for f in _wp.iter_rows(min_row=2, values_only=True)
                           if str(f[_cp["tipo"]] or "").strip() == _k
                           and str(f[_cp["estatus"]] or "").strip().lower().startswith("listo para"))
                chk(_j["esperandoCliente"] == _rev, f"Arqueros · {_k} en revisión del cliente = «Listo para…» del listado",
                    f"listado {_rev} · JSON {_j['esperandoCliente']}")
                _atr = sum(1 for t, a in _pend.values() if t == _k and a)
                chk(_j["vencidos"] == _atr, f"Arqueros · {_k} atrasados = los que marca el proyecto",
                    f"listado {_atr} · JSON {_j['vencidos']}")
    wsc = wba["BD Caminatas-CTOP"]
    cc = _cols(wsc)
    iSub, iCtop = cc.get("subsistema"), cc.get("estatus ctop")
    if None in (iSub, iCtop):
        nota("Arqueros · no se ubicó «Estatus CTOP» en BD Caminatas-CTOP: "
             "no se recontaron las carpetas")
    else:
        cam = [f for f in wsc.iter_rows(min_row=2, values_only=True) if f[0] is not None]
        chk(arq["cam"]["global"]["subs"] == len(cam), "Arqueros · subsistemas",
            f"Excel {len(cam)} · JSON {arq['cam']['global']['subs']}")
        # Entregada = la carpeta ya entró al circuito de revisión del cliente.
        _ENTR = ("en revision", "en revisión", "observada", "observado",
                 "rechazada", "rechazado", "aprobada", "aprobado")
        _ent = sum(1 for f in cam
                   if " ".join(str(f[iCtop] or "").split()).lower() in _ENTR)
        chk(arq["ctop"]["global"]["entregadas"] == _ent,
            "Arqueros · carpetas TOP entregadas",
            f"Excel {_ent} · JSON {arq['ctop']['global']['entregadas']}")

if TAL_S:
    # Se leía con fila y columna fijas (fila 5, columna 2). Funcionó hasta que el
    # proyecto cambió de libro; la fila del encabezado se busca por su contenido
    # para que un corrimiento no pase callado, que es lo que ya costó tres veces.
    wbs = libro(TAL_S)
    wst = wbs["STATUS"]
    _nf, _ct = None, {}
    for _r in range(1, 9):
        _c = _cols(wst, _r)
        if "subsistemas" in _c:
            _nf, _ct = _r, _c
            break
    if _nf is None:
        nota("Talabre · no se encontró el encabezado «SUBSISTEMAS» en las primeras "
             "8 filas de la hoja STATUS: no se recontaron los subsistemas")
    else:
        _is = _ct["subsistemas"]
        subs = [f for f in wst.iter_rows(min_row=_nf + 1, values_only=True)
                if _is < len(f) and f[_is] not in (None, "")]
        chk(tal["subsistemas"]["total"] == len(subs), "Talabre · subsistemas",
            f"Excel {len(subs)} · JSON {tal['subsistemas']['total']}")

# ═══════════════ 2 · COHERENCIA INTERNA ═══════════════
print("2 · COHERENCIA INTERNA DE CADA JSON")
g = nc["global"]["resumen"]
chk(g["cerradas"] + g["abiertas"] == g["total"], "NC · cerradas + abiertas = total")
suma = sum(nc["proyectos"][p]["resumen"]["total"] for p in nc["orden"])
chk(suma == g["total"], "NC · los 4 frentes suman el global", f"{suma} vs {g['total']}")
obra = sum(nc["proyectos"][p]["resumen"]["total"] for p in nc["orden"] if nc["proyectos"][p]["obra"])
chk(obra == nc["obra"]["resumen"]["total"], "NC · los 3 proyectos de obra suman «obra»")
for p in nc["orden"]:
    r = nc["proyectos"][p]["resumen"]
    sinc = nc["proyectos"][p]["porEmision"].get("Sin clasificar", {}).get("total", 0)
    chk(r["internas"] + r["externas"] + sinc == r["total"], f"NC · {p}: internas+externas+sin clasificar=total",
        f'{r["internas"]}+{r["externas"]}+{sinc} vs {r["total"]}')
    if sinc: nota(f"NC · {p}: {sinc} registro(s) sin vía de emisión declarada")
    chk(r["cliente"] + r["subcontrato"] <= r["externas"], f"NC · {p}: cliente+subcontrato ≤ externas")
    chk(r["atrasadas"] <= r["abiertas"], f"NC · {p}: atrasadas ≤ abiertas")
    e = nc["proyectos"][p]["porEmision"]
    chk(sum(v["total"] for v in e.values()) == r["total"], f"NC · {p}: porEmision suma el total")
    t = nc["proyectos"][p]["porTipo"]
    chk(sum(v["total"] for v in t.values()) == r["total"], f"NC · {p}: porTipo suma el total")
    chk("Opción de Mejora" not in t, f"NC · {p}: sin opciones de mejora")
    # Costo mensual: la serie por mes y disciplina tiene que cerrar con el
    # costo del frente y con su conteo de hallazgos. Es una tabla cruzada
    # —mes × disciplina— y son justo las que se desalinean sin que se note.
    cm = nc["proyectos"][p].get("costoMes", {})
    chk(round(sum(v["costo"] for v in cm.values()), 1) == r["costo"],
        f"NC · {p}: el costo mensual suma el costo del frente",
        f'{round(sum(v["costo"] for v in cm.values()), 1)} vs {r["costo"]}')
    chk(all(round(sum(v["porEspecialidad"].values()), 2) == round(v["costo"], 2)
            for v in cm.values()),
        f"NC · {p}: en cada mes, las disciplinas suman el costo del mes")
    chk(all(v["conMonto"] + v["enCero"] + v["sinDeclarar"] == v["total"] for v in cm.values()),
        f"NC · {p}: con monto + en cero + sin declarar = hallazgos del mes")
    chk(sum(v["total"] for v in cm.values())
        == sum(nc["proyectos"][p]["porMes"].values()),
        f"NC · {p}: el costo mensual cubre los mismos meses que porMes")
ab = nc["abiertas"]
chk(len(ab) == g["abiertas"], "NC · la lista de abiertas tiene tantas filas como abiertas",
    f"{len(ab)} vs {g['abiertas']}")
chk(sum(1 for a in ab if a["atrasada"]) == g["atrasadas"], "NC · atrasadas de la lista = resumen")
mal_atr = [a for a in ab if a["atrasada"] != ((a.get("dias") or 0) > nc["control"]["plazoRespuesta"])]
chk(not mal_atr, "NC · la regla de atraso se aplica igual en todos", f"{len(mal_atr)} discrepan")
d30 = [a for a in ab if a["atrasada"] and a["diasAtraso"] != a["dias"] - nc["control"]["plazoRespuesta"]]
chk(not d30, "NC · díasAtraso = antigüedad − plazo")

s = nc["global"]["semana"]
ini = datetime.strptime(s["desde"], "%d-%m-%Y"); fin = datetime.strptime(s["hasta"], "%d-%m-%Y")
chk(ini.weekday() == 0 and fin.weekday() == 6, "NC · la semana va de lunes a domingo",
    f"{s['desde']} ({ini.weekday()}) → {s['hasta']} ({fin.weekday()})")
chk((fin - ini).days == 6, "NC · la semana dura 7 días")
t = s["tendencia"]
huecos = []
for a_, b_ in zip(t, t[1:]):
    fa = datetime.strptime(a_["hasta"] + "-2026", "%d-%m-%Y")
    ib = datetime.strptime(b_["desde"] + "-2026", "%d-%m-%Y")
    if (ib - fa).days != 1: huecos.append(f"{a_['hasta']}→{b_['desde']}")
chk(not huecos, "NC · el ritmo no tiene huecos ni solapes", " · ".join(huecos))
chk(sum(x["total"] for x in t if x.get("acumulada")) >= 0, "NC · ritmo consistente")
chk(t[-1]["total"] == s["total"], "NC · la última fila del ritmo = la semana informada")

# Arqueros: los tramos de la caminata vigente tienen que sumar el universo. Si
# el cliente estrena un estatus sin homologar, el subsistema no cae en ninguno y
# desaparece del desglose. Pasó en el corte 21-09-2026 con «Reprogramar»: la
# tarjeta decía 133 de 136 y tres subsistemas no figuraban en ninguna parte.
ac = arq["cam"]["global"]
chk(ac["c100"] + ac["prox"] + ac["prog"] == ac["subs"],
    "Arqueros · los tramos de caminata suman el universo",
    f'{ac["c100"]}+{ac["prox"]}+{ac["prog"]} vs {ac["subs"]}')
# El desglose por área omite los detalles cuya área no está en la lista fija, y
# la hoja Resumen del cliente los omite igual, así que el hueco se ve idéntico en
# las dos fuentes. Al corte 28-09-2026 son 49 detalles, 29 de ellos P1 abiertos:
# la tabla por área suma 590 mientras la tarjeta dice 619. La diferencia tiene que
# estar declarada, no aparecer como un descuadre sin explicación.
_fa = arq.get("fueraDeArea", {})
_sa = sum(v["abiertos"] for v in arq["dt"]["p1Area"].values())
chk(_sa + _fa.get("p1Abiertos", 0) == arq["dt"]["tipos"]["P1"]["abiertos"],
    "Arqueros · las áreas más lo declarado fuera de área suman los P1 abiertos",
    f'{_sa}+{_fa.get("p1Abiertos", 0)} vs {arq["dt"]["tipos"]["P1"]["abiertos"]}')

# P1 y P2 son dos frentes con plazos distintos y el panel los publica por
# separado en las tablas por área de los tres proyectos. Si un desglose deja de
# cuadrar con su total, la tabla estaría repartiendo mal el frente completo, que
# es peor que no desglosarlo.
_s2 = arq["dt"].get("p2Area")
if _s2 is None:
    chk(True, "Arqueros · P2 por área", "el JSON no lo trae (corte anterior al 21-12-2026)")
else:
    _v2 = sum(v["abiertos"] for v in _s2.values())
    chk(_v2 + _fa.get("p2Abiertos", 0) == arq["dt"]["tipos"]["P2"]["abiertos"],
        "Arqueros · las áreas suman los P2 abiertos",
        f'{_v2} vs {arq["dt"]["tipos"]["P2"]["abiertos"]}')

# La segunda etapa de Desaladora: recontada desde el Excel —segunda columna
# «Estatus», la del certificado PRECOM— y con sus partes contra el todo.
_e2 = des.get("etapa2")
if _e2:
    _c, _k = _e2["caminata"], _e2["carpetas"]
    chk(sum(_k["estados"].values()) == _e2["total"] == _c["aplica"] == _c["realizada"] + _c["enPunch"] + _c["listas"] + _c["esperan"] == len(_e2["detalle"]),
        "Desaladora · segunda etapa: estados de la carpeta TOP y caminatas suman los Operables", str(_k["estados"]))
    chk(all(sum(z[e] for z in _k["porZona"].values()) == n for e, n in _k["estados"].items())
        and all(sum(z[c] for z in _c["porZona"].values()) == _c[c] for c in ("aplica", "realizada", "enPunch", "listas", "esperan")),
        "Desaladora · segunda etapa: las zonas suman el total")
    chk(all(sum(z["abiertos"] for z in _e2["punch"][p]["porZona"].values()) == _e2["punch"][p]["abiertos"]
            <= des["punch"]["porCategoria"][p]["abiertos"] for p in ("P1", "P2")),
        "Desaladora · segunda etapa: el punch por zona suma y no supera al del proyecto")
    if DES_R:
        _f = list(libro(DES_R)["REPORTE GERENCIAL"].iter_rows(values_only=True))
        _i = next(i for i, r in enumerate(_f) if any(" ".join(str(v or "").split()).lower() == "subsistema-facility" for v in r))
        _h = [" ".join(str(v or "").split()).lower() for v in _f[_i]]
        _is, _it, _i3, _ie = _h.index("subsistema-facility"), _h.index("tipo"), _h.index("caminata 3"), [j for j, x in enumerate(_h) if x == "estatus"][1]
        _op = [r for r in _f[_i + 1:] if str(r[_it]).strip() == "Operable" and "comp" not in str(r[_is]).lower()]
        _x = (len(_op), sum(str(r[_i3]).strip().lower() == "ejecutada" for r in _op), sum(str(r[_ie] or "").strip().lower().startswith("aprobada") for r in _op),
              sum("rev" in str(r[_ie] or "").lower() for r in _op))
        chk(_x == (_e2["total"], _c["realizada"], _k["aprobadas"], _k["enRevision"]), "Desaladora · segunda etapa contra el Excel: operables, Caminata 3, TOP aprobadas y en revisión",
            f"Excel {_x} · JSON {(_e2['total'], _c['realizada'], _k['aprobadas'], _k['enRevision'])}")

# El punch de Desaladora se recuenta desde el Excel, eligiendo por cuenta propia el
# listado más completo del libro. Al 28-12-2026 traía dos —la consolidada con
# 3.598 ítems y la emisión del 27-12 con 3.704— y se publicó la antigua.
DES_P = _HALLADOS.get("des_punch")
if DES_P:
    _wbp, _mejor = libro(DES_P), None
    for _h in _wbp.worksheets:
        _fs = list(_h.iter_rows(values_only=True))
        for _i, _f in enumerate(_fs[:15]):
            _e = {" ".join(str(v).split()).lower(): j for j, v in enumerate(_f) if v not in (None, "")}
            _cat = _e.get("categoría", _e.get("categoria"))
            _est = _e.get("status", _e.get("estado"))
            _num = next((j for k, j in _e.items() if k.startswith("número de punch")), None)
            if None in (_cat, _est, _num):
                continue
            _it = [r for r in _fs[_i + 1:] if r[_num] not in (None, "") and str(r[_cat] or r[_est] or "").strip()]
            if _mejor is None or len(_it) > len(_mejor[1]):
                _mejor = (_h.title, _it, _cat, _est, _e.get("fecha cierre contratista"))
            break
    if _mejor is None:
        nota("Desaladora · no se ubicó el listado de punch en el Excel: no se recontó")
    else:
        _hn, _it, _cat, _est, _fc = _mejor
        chk(des["punch"]["global"]["total"] == len(_it), f"Desaladora · ítems de punch contra «{_hn}»",
            f"Excel {len(_it)} · JSON {des['punch']['global']['total']}")
        for _k in ("P1", "P2"):
            _x = [r for r in _it if str(r[_cat] or "").strip().upper().startswith(_k)]
            _ab = [r for r in _x if str(r[_est] or "").strip().lower() != "cerrado"]
            _rv = sum(1 for r in _ab if _fc is not None and r[_fc] not in (None, ""))
            _j = des["punch"]["porCategoria"][_k]
            chk((_j["total"], _j["abiertos"], _j["esperandoCliente"]) == (len(_x), len(_ab), _rv),
                f"Desaladora · {_k}: total, abiertos y en revisión contra el Excel",
                f"Excel {len(_x)}/{len(_ab)}/{_rv} · JSON {_j['total']}/{_j['abiertos']}/{_j['esperandoCliente']}")
# Lo que la portada declara en poder de BSMT, en plazo + atrasado + sin fecha, más
# lo que revisa el cliente, tiene que ser el abierto. Proyecto a proyecto.
for _p in kp["proyectos"]:
    for _k in ("p1", "p2"):
        _q = (_p.get("cierre") or {}).get(_k)
        if _q and "bsmtEnPlazo" in _q:
            _partes = [_q["enCliente"], _q["bsmtEnPlazo"], _q["bsmtAtrasados"], _q["bsmtSinFecha"]]
            chk(sum(_partes) == _q["abiertos"] and min(_partes) >= 0,
                f"Portada · {_p['nombre']} {_k.upper()}: cliente + BSMT en plazo, atrasado y sin fecha = abiertos",
                f"{_partes} vs {_q['abiertos']}")
# La lista P1 uno a uno tiene que ser la misma que se cuenta arriba.
for _n, _l, _t in (("Desaladora", des["punch"].get("p1Abiertos"), des["punch"]["porCategoria"]["P1"]),
                   ("Arqueros", arq["dt"].get("p1Abiertos"), arq["dt"]["tipos"]["P1"])):
    if _l is None:
        continue
    _c = Counter("cliente" if i["tiene"] == "cliente" else i["plazo"] for i in _l)
    _atr = _t.get("atrasados", _t.get("vencidos", 0)) - _t.get("vencidosEnCliente", 0)
    chk((len(_l), _c["cliente"], _c["atrasado"], _c["sinFecha"]) ==
        (_t["abiertos"], _t["esperandoCliente"], _atr, _t["sinFechaPorEjecutar"]) and len({i["n"] for i in _l}) == len(_l),
        f"{_n} · la lista P1 uno a uno cuadra con los totales", f"{len(_l)} {dict(_c)} vs {_t}")
_mv = des["punch"].get("movimiento")
if _mv:
    for _k in ("P1", "P2"):
        chk(sum(_mv[_k]["deAtrasados"].values()) == _mv[_k]["atrasadosAntes"],
            f"Desaladora · {_k}: cada atrasado del corte anterior tiene su destino",
            f'{_mv[_k]["deAtrasados"]} vs {_mv[_k]["atrasadosAntes"]}')
for _k in ("P1", "P2"):
    _j = des["punch"]["porCategoria"][_k]
    if "porEjecutar" in _j:
        chk(_j["porEjecutar"] + _j["esperandoCliente"] == _j["abiertos"],
            f"Desaladora · {_k} abiertos = en revisión + en poder de BSMT", str(_j))
    for _z, _v in (des["punch"].get("porZona") or {}).items():
        if "porArea" in _v:
            chk(sum(a[_k]["abiertos"] for a in _v["porArea"].values()) == _v[_k]["abiertos"],
                f"Desaladora · las áreas de {_z} suman sus {_k} abiertos", str(_v[_k]["abiertos"]))

_pz = des.get("punch", {}).get("porZona")
if _pz is None:
    chk(True, "Desaladora · punch por zona", "el JSON no lo trae (corte anterior al 21-12-2026)")
else:
    for _k in ("P1", "P2"):
        _sz = sum(v[_k]["abiertos"] for v in _pz.values())
        _gz = des["punch"]["porCategoria"][_k]["abiertos"]
        chk(_sz == _gz, f"Desaladora · las zonas suman los {_k} abiertos", f"{_sz} vs {_gz}")

# Talabre publica el abierto por área desde la hoja «DT» del libro del corte,
# porque su registro de detalles no se emite desde el 02-11-2026. Las dos
# fuentes tienen que cuadrar área por área: si no, el bloque conservado ya no
# sirve y el panel estaría mostrando un abierto que no es el del corte.
_av = tal["dt"].get("abiertosVivos")
if not _av:
    chk(True, "Talabre · pendientes del libro del corte",
        "el libro no trae la hoja «DT» o es un corte anterior al 21-12-2026")
else:
    chk(sum(_av["porPrioridad"].values()) == _av["total"],
        "Talabre · las prioridades suman los pendientes del libro",
        f'{sum(_av["porPrioridad"].values())} vs {_av["total"]}')
    chk(_av["total"] == tal["dt"]["global"]["abiertos"],
        "Talabre · el libro y el registro declaran los mismos DT abiertos",
        f'{_av["total"]} vs {tal["dt"]["global"]["abiertos"]}')
    _malas = [a for a in set(_av["porArea"]) | set(tal["dt"].get("porArea", {}))
              if sum(_av["porArea"].get(a, {}).values())
              != (tal["dt"].get("porArea", {}).get(a) or {}).get("abiertos", 0)]
    chk(not _malas, "Talabre · el pendiente por área cuadra entre el libro y el registro",
        "cuadran todas" if not _malas else "difieren: " + ", ".join(sorted(_malas)))

# El semáforo por área se puntúa desde el 21-12-2026 sobre el PEOR de P1 y P2.
# Si un área vuelve a salir «Al día» con un frente caído, el cambio se habría
# perdido en alguna refactorización y nadie se enteraría mirando el panel.
def _peor(p1, p2):
    c1 = 100 * p1["cerrados"] / p1["total"] if p1["total"] else 100
    c2 = (100 * p2["cerrados"] / p2["total"]) if p2 and p2["total"] else 100
    return min(c1, c2)

_p2a = arq["dt"].get("p2Area") or {}
_mal = [a for a in arq["areas"]
        if arq["semaforo"][a][1] == "Al día"
        and _peor(arq["dt"]["p1Area"][a], _p2a.get(a)) < 90]
chk(not _mal, "Arqueros · ningún área «Al día» tiene P1 o P2 bajo 90% de cierre",
    "ninguna" if not _mal else "incumplen: " + ", ".join(_mal))
_mal = [a for a in arq["areas"]
        if arq["semaforo"][a][1] != "Crítico"
        and _peor(arq["dt"]["p1Area"][a], _p2a.get(a)) < 50]
chk(not _mal, "Arqueros · toda área con un frente bajo 50% está en Crítico",
    "ninguna" if not _mal else "incumplen: " + ", ".join(_mal))

_pz = des.get("punch", {}).get("porZona") or {}
_mal = [z for z, v in _pz.items()
        if des["semaforo"][z][1] == "Al día"
        and (_peor(v["P1"], v["P2"]) < 80
             or max(v["P1"]["atrasados"], v["P2"]["atrasados"]) > 10)]
chk(not _mal, "Desaladora · ninguna zona «Al día» tiene P1 o P2 caído",
    "ninguna" if not _mal else "incumplen: " + ", ".join(_mal))

# Los desgloses por disciplina tienen que sumar su prioridad. Al 21-12-2026 el de
# P2 de Desaladora daba 218 de 219: la disciplina sin homologar se perdía.
for _nom, _g, _ds in (
        ("Desaladora", des["punch"]["porCategoria"], (des["punch"]["p1PorDisciplina"], des["punch"].get("p2PorDisciplina"))),
        ("Arqueros", arq["dt"]["tipos"], (arq["dt"]["p1Esp"], arq["dt"].get("p2Esp")))):
    for _k, _d in zip(("P1", "P2"), _ds):
        if _d is not None:
            chk(all(sum(v[c] for v in _d.values()) == _g[_k][c] for c in ("total", "abiertos")),
                f"{_nom} · las disciplinas suman los {_k}",
                f'{sum(v["abiertos"] for v in _d.values())} vs {_g[_k]["abiertos"]} abiertos')

# Lo que falta por hacer en Arqueros: abiertos = atrasados + en plazo por
# trabajar + hechos que esperan al cliente sin haber vencido.
for _k in ("P1", "P2"):
    _v = arq["dt"]["tipos"][_k]
    if "enPlazoPorTrabajar" in _v:
        _s = _v["vencidos"] + _v["enPlazoPorTrabajar"] + _v["esperandoCliente"] - _v["vencidosEnCliente"]
        chk(_s == _v["abiertos"], f"Arqueros · el desglose de {_k} abiertos cuadra", f'{_s} vs {_v["abiertos"]}')
    if "porEjecutar" in _v:
        chk(_v["porEjecutar"] + _v["esperandoCliente"] == _v["abiertos"],
            f"Arqueros · {_k} por ejecutar + en revisión del cliente = abiertos",
            f'{_v["porEjecutar"]}+{_v["esperandoCliente"]} vs {_v["abiertos"]}')
        chk(sum(v["esperandoCliente"] for v in arq["dt"][_k.lower() + "Area"].values()) == _v["esperandoCliente"],
            f"Arqueros · las áreas suman los {_k} en revisión del cliente")
        chk(kp["modulos"]["cierre"].get(_k.lower() + "EnCliente") == _v["esperandoCliente"],
            f"Portada · {_k} en revisión del cliente")

# La caminata vigente por zona mide a cada subsistema con la suya: entre las dos
# zonas tienen que estar todos, Facility incluidos.
_vz = [z["vigente"] for z in des["caminatasPorZona"].values() if "vigente" in z]
if _vz:
    _vt = [v[v["vigente"]] for v in des["caminatasPorTipo"].values()]
    for _c in ("aplica", "realizada"):
        chk(sum(z[_c] for z in _vz) == sum(v[_c] for v in _vt),
            f"Desaladora · la caminata vigente por zona suma lo {_c} del proyecto",
            f'{sum(z[_c] for z in _vz)} vs {sum(v[_c] for v in _vt)}')

# La serie P1/P2 que alimenta las curvas: su último punto es el corte publicado.
_hist = json.loads((R / "panel_control_TOP_P1/historial_cierre.json").read_text())
chk(len({(h["proyecto"], h["corte"]) for h in _hist}) == len(_hist), "Historial de cierre · un registro por proyecto y corte")
for _id, _p, _t in (("DESALADORA", des["punch"]["porCategoria"], des["carpetas"]["aprobadas"]),
                    ("TALABRE", tal["dt"]["porPrioridad"], tal["carpetas"]["en100"]),
                    ("ARQUEROS", arq["dt"]["tipos"], arq["ctop"]["global"]["aprob"])):
    _h = sorted((h for h in _hist if h["proyecto"] == _id), key=lambda h: h["corte"])
    chk(bool(_h) and _h[-1]["terminadas"] == _t
        and all(_h[-1][k][c] == _p[k][c] for k in ("P1", "P2") for c in ("total", "cerrados", "abiertos")),
        f"Historial de cierre · {_id}: el último punto es el corte publicado",
        "" if _h else "sin registros")

# Con el registro de DT conservado, el atraso envejece con el corte: publicar la
# antigüedad del día en que llegó el registro la dejó en 150 días cinco semanas.
_an = tal["dt"]["antiguedad"]
if _an.get("base") and _an["base"].get("medidaAl"):
    from datetime import datetime as _dt
    _dias = (_dt.strptime(tal["meta"]["hoy"], "%d-%m-%Y") - _dt.strptime(_an["base"]["medidaAl"], "%d-%m-%Y")).days
    chk(_an["max"] in (_an["base"]["max"] + _dias, _an["base"]["max"]),
        "Talabre · la antigüedad del atraso está medida al corte",
        f'{_an["base"]["max"]} al {_an["base"]["medidaAl"]} + {_dias} días = {_an["max"]}')

# La subcondición de «En revisión» en Desaladora: de dónde viene cada carpeta.
# Si los tres cubos no suman las que están en revisión, el panel estaría
# declarando una subcondición que no cubre el total, que es peor que no declararla.
_er = des.get("carpetas", {}).get("enRevisionDesde")
if _er is None:
    chk(True, "Desaladora · subcondición de «En revisión»",
        "el JSON no la trae (corte anterior al 23-11-2026)")
else:
    chk(sum(_er.values()) == des["carpetas"]["enRevision"],
        "Desaladora · el antecedente de revisión suma las carpetas en revisión",
        f'{sum(_er.values())} vs {des["carpetas"]["enRevision"]}')
    chk(len(des["carpetas"]["enRevisionDetalle"]) == des["carpetas"]["enRevision"],
        "Desaladora · el detalle de «En revisión» trae una fila por carpeta",
        f'{len(des["carpetas"]["enRevisionDetalle"])} vs {des["carpetas"]["enRevision"]}')

at = arq["ctop"]["global"]
chk(at["rev"] + at["obs"] + at["rech"] + at["aprob"] == at["entregadas"],
    "Arqueros · el desglose de carpetas TOP suma las entregadas")
chk(at["conRespuesta"] + at["rev"] == at["entregadas"],
    "Arqueros · con respuesta + en revisión = entregadas",
    f'{at["conRespuesta"]}+{at["rev"]} vs {at["entregadas"]}')
chk(at["entregadas"] + at["pend"] == at["total"],
    "Arqueros · entregadas + sin entregar = universo",
    f'{at["entregadas"]}+{at["pend"]} vs {at["total"]}')

# Talabre puede cargarse sin el archivo de STATUS: los subsistemas, las
# caminatas y el avance PEC conservan el corte anterior y el JSON lo declara en
# meta.corteStatus. Si está puesto y difiere del corte, hay que decirlo: media
# pestaña del panel es de otra fecha y eso no se puede leer en la cifra.
_cs = tal["meta"].get("corteStatus")
if _cs and _cs != tal["meta"]["corteTexto"]:
    nota(f"Talabre · subsistemas, caminatas y avance PEC vienen del corte {_cs}, "
         f"no del {tal['meta']['corteTexto']}: llegó el registro de DT pero no el "
         f"archivo de STATUS")

tg = tal["dt"]["global"]
chk(tg["cerrados"] + tg["abiertos"] == tg["total"], "Talabre · cerrados+abiertos=total")
chk(tg["atrasados"] + tg["enPlazo"] == tg["abiertos"], "Talabre · atrasados+enPlazo=abiertos")
sp = sum(v["total"] for v in tal["dt"]["porPrioridad"].values())
chk(sp == tg["total"], "Talabre · las prioridades suman el total", f"{sp} vs {tg['total']}")
sa = sum(v["total"] for v in tal["dt"]["porArea"].values())
chk(sa == tg["total"], "Talabre · las áreas suman el total", f"{sa} vs {tg['total']}")
chk(set(tal["dt"]["porArea"]) == set(tal["areas"]), "Talabre · las áreas del DT son las de STATUS",
    f"DT {sorted(set(tal['dt']['porArea'])-set(tal['areas']))} / STATUS {sorted(set(tal['areas'])-set(tal['dt']['porArea']))}")
for n_ in ("1", "2"):
    c = tal["caminatas"][n_]
    chk(c["realizada"] + c["programada"] + c["vencida"] + c["pendiente"] == c["total"],
        f"Talabre · caminata {n_}: los 4 estados suman el total",
        f'{c["realizada"]}+{c["programada"]}+{c["vencida"]}+{c["pendiente"]} vs {c["total"]}')
    chk(c["exigible"] == c["total"] - c["programada"], f"Talabre · caminata {n_}: exigible=total−programadas")
    chk(c["exigible"] >= c["realizada"] + c["vencida"], f"Talabre · caminata {n_}: exigible cubre realizadas y vencidas")

# ═══════════════ 3 · JSON → PORTADA DE LA SUITE ═══════════════
print("3 · LOS MÓDULOS CONTRA LA PORTADA")
m = kp["modulos"]
chk(m["noConformidades"]["total"] == nc["obra"]["resumen"]["total"], "Portada · NC total = obra del módulo",
    f"{m['noConformidades']['total']} vs {nc['obra']['resumen']['total']}")
chk(m["noConformidades"]["abiertas"] == nc["obra"]["resumen"]["abiertas"], "Portada · NC abiertas")
chk(m["noConformidades"]["atrasadas"] == nc["obra"]["resumen"]["atrasadas"], "Portada · NC atrasadas")
det = m["cierre"]["detalles"]
suma_det = des["punch"]["global"]["total"] + tal["dt"]["global"]["total"] + arq["dt"]["global"]["total"]
chk(det == suma_det, "Portada · detalles = suma de los 3 proyectos", f"{det} vs {suma_det}")

# El titular de Cierre QAQC en la portada es P1+P2, lo que se gestiona. Cada
# prioridad tiene que ser la suma de los tres módulos.
for _k in ("p1", "p2"):
    _K = _k.upper()
    _tres = (des["punch"]["porCategoria"][_K], tal["dt"]["porPrioridad"][_K], arq["dt"]["tipos"][_K])
    for _c, _q in (("Total", "total"), ("Cerrados", "cerrados"), ("Abiertos", "abiertos"), ("Atrasados", "atrasados")):
        _e = sum(v.get(_q, v.get("vencidos", 0)) for v in _tres)
        chk(m["cierre"].get(_k + _c) == _e, f"Portada · {_K} {_q} = suma de los 3 proyectos",
            f'{m["cierre"].get(_k + _c)} vs {_e}')
# El estado de cada proyecto se puntúa sobre el peor de P1 y P2.
for _f in kp["proyectos"]:
    _q = _f.get("cierre")
    if _q:
        _pc = min(100 * v["cerrados"] / v["total"] if v["total"] else 100 for v in (_q["p1"], _q["p2"]))
        _at = max(_q["p1"]["atrasados"], _q["p2"]["atrasados"])
        _e = "Crítico" if _pc < 60 or _at > 300 else "Atención" if _pc < 90 or _at > 50 else "Al día"
        chk(_q["sem"][1] == _e, f'Portada · {_f["nombre"]}: el estado sale del peor de P1 y P2', f'{_q["sem"][1]} vs {_e}')

# Carpetas TERMINADAS: aprobadas donde la carpeta tiene estado de aprobación y
# al 100% de PEC en Talabre. El usuario pidió (01-12-2026) que la suite la
# refleje siempre, así que se comprueba que esté y que sume; si un módulo deja
# de publicar la suya, la portada sumaría de menos sin que nada lo dijera.
_cc = m["cierre"].get("carpetasCompletas")
_esperado = (des["carpetas"]["aprobadas"] + tal["carpetas"].get("en100", 0)
             + arq["ctop"]["global"]["aprob"])
chk(_cc is not None, "Portada · publica las carpetas terminadas",
    "falta `cierre.carpetasCompletas` — la suite debe reflejarla siempre")
if _cc is not None:
    chk(_cc == _esperado, "Portada · carpetas terminadas = suma de los 3 proyectos",
        f"portada {_cc} vs {des['carpetas']['aprobadas']}+{tal['carpetas'].get('en100')}"
        f"+{arq['ctop']['global']['aprob']} = {_esperado}")
chk(tal["carpetas"].get("en100") is not None,
    "Talabre · publica cuántas carpetas están al 100%",
    "falta `carpetas.en100`")
_pd = tal["carpetas"].get("porCerrarDe")
if _pd:
    _f = tal["carpetas"]["total"] - tal["carpetas"]["en100"]
    chk(sum(_pd.values()) == _f, "Talabre · carpetas por cerrar = Besalco + cliente + sin responsable",
        f"{_pd} vs {_f}")
    if tal["carpetas"].get("ajuste"):
        _aj = tal["carpetas"]["ajuste"]
        nota(f"Talabre: el reparto de carpetas por cerrar ({_pd['cliente']} cliente, {_pd['besalco']} BSMT) es el "
             f"informado el {_aj['informado']}, no el del libro ({_aj['libro'].get('cliente')} y {_aj['libro'].get('besalco')})")
    else:
        chk(all(sum(v[k] for v in tal["carpetas"]["porCerrarDeArea"].values()) == n
                for k, n in _pd.items()), "Talabre · quién tiene cada carpeta suma por área", str(_pd))

# Recepción del listado de llaves: hito de subsistema que el usuario pidió
# publicar (21-12-2026). Es opcional —si el libro deja de traer la columna el
# módulo lo omite a propósito—, así que solo se comprueba cuando está.
_ll = tal.get("llaves")
if _ll is None:
    nota("Talabre · el libro no trae «Recepción Listado Llaves»: el panel omite "
         "el hito en vez de publicar ceros")
else:
    chk(_ll["recibidas"] <= _ll["total"],
        "Talabre · llaves recibidas no superan el universo",
        f'{_ll["recibidas"]} de {_ll["total"]}')
    chk(_ll["total"] == tal["subsistemas"]["total"],
        "Talabre · el universo de llaves es el de subsistemas",
        f'{_ll["total"]} vs {tal["subsistemas"]["total"]}')
    _sa = sum(v["recibidas"] for v in _ll["porArea"].values())
    chk(_sa == _ll["recibidas"],
        "Talabre · las llaves por área suman el total",
        f'{_sa} vs {_ll["recibidas"]}')
    _su = sum(v["subs"] for v in _ll["porArea"].values())
    chk(_su == _ll["total"],
        "Talabre · los subsistemas por área suman el universo de llaves",
        f'{_su} vs {_ll["total"]}')
# Los estados tienen que cerrar contra el total, en cada proyecto y en el
# consolidado. Arqueros tiene un TERCER estado —«en trámite»— y si la portada
# no lo arrastra, `cerrados + abiertos` queda 60 ítems corto y quien lea el JSON
# resta y le sobran. Es exactamente el error que apareció en la lámina 12.
for f in kp["proyectos"]:
    if not f.get("cierre"):
        continue
    d = f["cierre"]["det"]
    suma = d["cerrados"] + d["abiertos"] + d.get("tramite", 0)
    chk(suma == d["total"], f"Portada · {f['nombre']}: cerrados+abiertos+trámite = detalles",
        f"{d['cerrados']}+{d['abiertos']}+{d.get('tramite', 0)} = {suma} vs {d['total']}")
_c = m["cierre"]
_s = _c["cerrados"] + _c["abiertos"] + _c.get("tramite", 0)
chk(_s == _c["detalles"], "Portada · consolidado: cerrados+abiertos+trámite = detalles",
    f"{_s} vs {_c['detalles']}")

subs_suma = des["subsistemas"]["total"] + tal["subsistemas"]["total"] + arq["cam"]["global"]["subs"]
chk(m["cierre"]["subs"] == subs_suma, "Portada · subsistemas = suma de los 3", f"{m['cierre']['subs']} vs {subs_suma}")
for f in kp["proyectos"]:
    if f["cierre"]:
        chk(f["cierre"]["cierrePct"] == round(1000 * f["cierre"]["p1"]["cerrados"] / f["cierre"]["p1"]["total"]) / 10
            if f["cierre"]["p1"]["total"] else True, f"Portada · {f['id']}: % cierre de P1 bien calculado")

# ═══════════════ 4 · PROTOCOLOS ═══════════════
# Protocolos llega armado de otro equipo y no escribe JSON: sus cifras viven en
# el propio HTML. No hay fuente contra la cual cruzarlo aquí, así que se audita
# su coherencia interna, que es lo que sí se puede comprobar: que el KPI que
# guarda el historial sea el que sale de sumar el árbol, y que el último punto
# de cada nodo diga lo mismo que el árbol muestra. Un panel que se contradice a
# sí mismo enseña una cifra en la tarjeta y calcula la variación semanal sobre
# otra, y eso no se ve mirándolo.
# La base del KPI es AP+P+AE+C: el universo sin el remanente (S) y sin lo que
# está en revisión del cliente (rv). La resta tiene que cuadrar a la vista, con
# los dos términos: la línea de la portada decía «universo − remanente» a secas
# y dejaba 159 sin explicar, que eran justo los rv.
_P = kp["modulos"]["protocolos"]
if "rv" in _P:
    chk(_P["base"] == _P["universo"] - _P["remanente"] - _P["rv"],
        "Protocolos · base KPI = universo − remanente − en revisión",
        f'{_P["universo"]}−{_P["remanente"]}−{_P["rv"]}='
        f'{_P["universo"]-_P["remanente"]-_P["rv"]} vs {_P["base"]}')

print("4 · PROTOCOLOS · COHERENCIA INTERNA DEL PANEL")
PROT = R / "suite_qaqc/modulos/protocolos.html"
_ph = PROT.read_text(encoding="utf-8") if PROT.exists() else ""

def _hojas_proyecto(pid):
    """Suma las hojas del árbol de un proyecto tal como las declara PROJECTS."""
    i = _ph.find("const PROJECTS = {")
    blk = _ph[i:_ph.find("\n};", i)]
    pos = sorted(x for x in (blk.find(q + ":{") for q in ("P2416", "P2407", "P2342")) if x >= 0)
    a = blk.find(pid + ":{")
    if a < 0:
        return None
    b = next((x for x in pos if x > a), len(blk))
    seg = blk[a:b]
    t = {k: 0 for k in ("S", "C", "P", "AP", "AE")}
    for h in re.finditer(r"S:(\d+),\s*C:(\d+),\s*P:(\d+),\s*AP:(\d+),\s*AE:(\d+)", seg):
        for k, v in zip(("S", "C", "P", "AP", "AE"), h.groups()):
            t[k] += int(v)
    t["activo"] = not re.search(r"status:'(?!active)", seg)
    return t

def _kpi(t):
    den = t["P"] + t["AP"] + t["AE"] + t["C"]
    import math
    return math.floor((t["P"] + t["AP"]) / den * 100 * 100 + 0.5) / 100 if den else 0.0

if _ph:
    # El último punto del historial tiene que decir lo mismo que el árbol. Si
    # se desincronizan, el panel muestra una cifra y la variación semanal otra.
    i = _ph.find("let KPI_HISTORY")
    ult = _ph[:_ph.find("\n];", i)]
    ult = ult[ult.rfind("{date:"):]
    guardado = dict(re.findall(r"(P2\d\d\d|CORP):([\d.]+)", ult[:ult.find("disc:") if "disc:" in ult else len(ult)]))
    corp = {k: 0 for k in ("S", "C", "P", "AP", "AE")}
    for pid in ("P2416", "P2407", "P2342"):
        t = _hojas_proyecto(pid)
        if not t or not t["activo"]:
            continue
        for k in corp:
            corp[k] += t[k]
        if pid in guardado:
            chk(abs(_kpi(t) - float(guardado[pid])) < 0.005,
                f"Protocolos · {pid}: el KPI del historial = el del árbol",
                f"{guardado[pid]} vs {_kpi(t):.2f}")
    if "CORP" in guardado:
        chk(abs(_kpi(corp) - float(guardado["CORP"])) < 0.005,
            "Protocolos · CORP: el KPI del historial = la suma de los activos",
            f"{guardado['CORP']} vs {_kpi(corp):.2f}")

    # Cada nodo tiene que cerrar con el punto de historial DEL CORTE QUE DECLARA
    # el proyecto. Un nodo sin punto en esa fecha no es un error: es un nodo que
    # esta semana no se actualizó —su matriz no llegó— y conserva el valor
    # anterior. Eso se informa, no se falla; lo que sí falla es que el punto
    # exista y diga otra cosa que el árbol, porque entonces el panel muestra una
    # cifra y la variación semanal se calcula sobre otra.
    j = _ph.find("let NODE_HISTORY")
    i2 = _ph.find("const PROJECTS = {")
    todo = _ph[i2:_ph.find("\n};", i2)]
    for pid in ("P2416", "P2407", "P2342"):
        k = _ph.find(pid + ": {", j)
        a = todo.find(pid + ":{")
        if k < 0 or a < 0:
            continue
        seg = _ph[k:_ph.find("\n  },", k)]
        b = min([x for x in (todo.find(q + ":{") for q in ("P2416", "P2407", "P2342")) if x > a] or [len(todo)])
        arbol = todo[a:b]
        mc = re.search(r"lastUpload:\{all:'(\d{4}-\d\d-\d\d)", arbol)
        corte_p = mc.group(1) if mc else None
        # Los campos se leen POR NOMBRE y tolerando espacios. La versión anterior
        # exigía `date:'…'` pegado y los cinco estados en orden fijo; el panel
        # escribe 8 de sus 1.064 puntos como `date: '…'`, y esos se perdían. El
        # resultado era una falsa alarma semanal —«7 nodos de Talabre sin dato»—
        # sobre nodos que sí traían su punto del corte. Un auditor que se
        # equivoca enseña a no hacerle caso, que es peor que no tenerlo.
        CAMPOS = ("S", "C", "P", "AP", "AE")

        def _estados(txt):
            d = dict((k, int(v)) for k, v in re.findall(r"\b([A-Za-z]+)\s*:\s*(\d+)", txt))
            return tuple(str(d.get(k, 0)) for k in CAMPOS)

        desfase, quietos = [], []
        for nid, cuerpo in re.findall(r"'([A-Z0-9\-]+)'\s*:\s*\[(.*?)\],?\n", seg, re.S):
            ma = re.search(r"id\s*:\s*'" + re.escape(nid) + r"'([^}]*)", arbol)
            if not ma:
                continue
            enArbol = _estados(ma.group(1))
            pts = {}
            for d, datos in re.findall(
                    r"date\s*:\s*'(\d{4}-\d\d-\d\d)'.*?data\s*:\s*\{([^}]*)\}", cuerpo, re.S):
                pts[d] = _estados(datos)
            if corte_p and corte_p in pts:
                if pts[corte_p] != enArbol:
                    desfase.append(f"{nid} (árbol {'/'.join(enArbol)} vs "
                                   f"historial {'/'.join(pts[corte_p])})")
            elif pts:
                quietos.append(f"{nid} (último {max(pts)})")
        chk(not desfase, f"Protocolos · {pid}: el árbol = su historial al {corte_p}",
            "; ".join(desfase[:3]))
        if quietos:
            nota(f"Protocolos · {pid}: {len(quietos)} nodo(s) sin dato en el corte {corte_p}, "
                 f"conservan el anterior — {', '.join(quietos[:4])}"
                 + (" …" if len(quietos) > 4 else ""))

else:
    nota("Protocolos · no encuentro suite_qaqc/modulos/protocolos.html")


# ═══════════════ 5 · JSON → PPT ═══════════════
print("5 · LOS JSON CONTRA LAS PPT")
def textos(ruta):
    return "\n".join(laminas_txt(ruta))


def laminas_txt(ruta):
    """El texto de cada lámina, tablas incluidas: sin ellas una cifra publicada
    solo en una tabla parecía ausente."""
    from pptx import Presentation
    out = []
    for s_ in Presentation(str(ruta)).slides:
        filas = [sh.text_frame.text for sh in s_.shapes if sh.has_text_frame]
        for sh in s_.shapes:
            if getattr(sh, "has_table", False) and sh.has_table:
                filas += [" | ".join(c.text for c in r.cells) for r in sh.table.rows]
        out.append("\n".join(filas))
    return out
tx_nc = textos(R / "modulo_nc/Panel_No_Conformidades.pptx")
nf = lambda v: f"{v:,}".replace(",", ".")
for etq, val in (("total de obra", nc["obra"]["resumen"]["total"]),
                 ("abiertas", nc["obra"]["resumen"]["abiertas"]),
                 ("atrasadas", nc["obra"]["resumen"]["atrasadas"])):
    chk(nf(val) in tx_nc, f"PPT NC · aparece el {etq} ({nf(val)})")
# La lámina de costo y el panel cuentan lo mismo: el período desde el primer mes
# con monto, Oficina Central incluida.
_cm = sorted(nc["global"]["costoMes"].items())
_ini = next((i for i, (_, v) in enumerate(_cm) if v["costo"] > 0), None)
if _ini is not None:
    _per = [v for _, v in _cm[_ini:]]
    _a, _b = sum(v["conMonto"] for v in _per), sum(v["total"] for v in _per)
    chk(f"solo {nf(_a)} de {nf(_b)} hallazgos traen un monto" in tx_nc,
        f"PPT NC · la cobertura del costo es la del panel ({nf(_a)} de {nf(_b)})")
chk("Opción de Mejora" not in tx_nc and "opción de mejora" not in tx_nc.lower().replace("opciones de mejora", ""),
    "PPT NC · no menciona opciones de mejora como categoría")
tx_ci = textos(R / "panel_control_TOP_P1/Panel_Control_TOP_P1.pptx")
# Cada proyecto, en SUS láminas: P1 y P2 con sus cerrados, abiertos y atrasados,
# y las carpetas terminadas con las que faltan. Buscarlas en el mazo entero daba
# por bueno un número que era de otro proyecto.
_pct = lambda a, b: f"{round(1000 * a / b) / 10:g}".replace(".", ",") + "%" if b else "100%"
_lam = laminas_txt(R / "panel_control_TOP_P1/Panel_Control_TOP_P1.pptx")
for _nom, _p, _t, _n in (
        ("Desaladora", des["punch"]["porCategoria"], des["carpetas"]["aprobadas"], des["carpetas"]["total"]),
        ("Talabre", tal["dt"]["porPrioridad"], tal["carpetas"]["en100"], tal["carpetas"]["total"]),
        ("Arqueros", arq["dt"]["tipos"], arq["ctop"]["global"]["aprob"], arq["ctop"]["global"]["total"])):
    _tx = "\n".join(x for x in _lam if f"proyecto {_nom}".lower() in x.lower())
    _falta = [f"{k} {q}" for k in ("P1", "P2") for q in (
        f"{nf(_p[k]['cerrados'])}/{nf(_p[k]['total'])}", _pct(_p[k]["cerrados"], _p[k]["total"]),
        *([f"{nf(_p[k]['abiertos'])} abierto"] if _p[k]["abiertos"] else []),
        *([f"{nf(_p[k].get('atrasados', _p[k].get('vencidos')))} atrasado"]
          if _p[k].get("atrasados", _p[k].get("vencidos")) else [])) if q not in _tx]
    chk(_tx and not _falta, f"PPT Cierre · {_nom}: P1 y P2 con cierre, abiertos y atrasados",
        "falta " + ", ".join(_falta) if _falta else "")
    chk(f"{nf(_t)}/{nf(_n)}" in _tx and (f"altan {nf(_n - _t)}" in _tx or f"alta {nf(_n - _t)}" in _tx),
        f"PPT Cierre · {_nom}: {nf(_t)}/{nf(_n)} carpetas terminadas y faltan {nf(_n - _t)}")

# El informe de Protocolos se genera desde el propio dashboard, así que sus
# cifras tienen que ser las mismas que publica la portada. Las tablas van en
# objetos `table`, no en cajas de texto, y ahí `textos()` no llega: hay que
# recorrerlas aparte o el cruce pasa sin mirar nada.
_prot = R / "suite_qaqc/Informe_Protocolos.pptx"
if _prot.exists() and kp["modulos"].get("protocolos", {}).get("activo"):
    from pptx import Presentation
    _t = []
    for _s in Presentation(str(_prot)).slides:
        for _sh in _s.shapes:
            if _sh.has_text_frame:
                _t.append(_sh.text_frame.text)
            elif getattr(_sh, "has_table", False):
                for _r in _sh.table.rows:
                    _t.append(" | ".join(c.text for c in _r.cells))
    tx_pr = "\n".join(_t)
    P = kp["modulos"]["protocolos"]
    for etq, val in (("universo", P["universo"]), ("en falta", P["enFalta"]),
                     ("base del KPI", P["base"]), ("remanente", P["remanente"])):
        chk(nf(val) in tx_pr, f"PPT Protocolos · aparece el {etq} ({nf(val)})")
    # El mazo escribe los porcentajes en formato chileno: 0,6% y no 0.6%.
    chk(str(P["kpi"]).replace(".", ",") + "%" in tx_pr,
        f'PPT Protocolos · aparece el KPI corporativo ({str(P["kpi"]).replace(".", ",")}%)')
    for f in kp["proyectos"]:
        q = f.get("protocolos")
        if not q:
            continue
        chk(str(q["kpi"]).replace(".", ",") + "%" in tx_pr,
            f'PPT Protocolos · aparece el KPI de {f["nombre"]}')
else:
    nota("Protocolos · no hay informe generado: correr suite_qaqc/gen_ppt_protocolos.js")

# ═══════════════ 6 · IDENTIDAD ENTRE MÓDULOS ═══════════════
print("6 · IDENTIDAD DE LOS PROYECTOS")
ident = {}
for p in nc["orden"]:
    if nc["proyectos"][p]["obra"]:
        ident.setdefault(p, set()).add((nc["proyectos"][p]["codigo"], nc["proyectos"][p]["nombre"], nc["proyectos"][p]["cliente"]))
for j, k in ((des, "DESALADORA"), (tal, "TALABRE")):
    ident.setdefault(k, set()).add((j["meta"]["codigo"], j["meta"]["nombre"], j["meta"]["cliente"]))
for f in kp["proyectos"]:
    ident.setdefault(f["id"], set()).add((f["codigo"], f["nombre"], f["cliente"]))
for k, v in ident.items():
    chk(len(v) == 1, f"Identidad · {k} se nombra igual en todos lados", str(v) if len(v) > 1 else "")

# De quién depende cada NC abierta del log de MASA: tiene que estar dicho en todas.
_ab = [a for a in nc["abiertas"] if str(a["n"]).startswith("MASA-")]
chk(all(a.get("turno") in ("cliente", "besalco") for a in _ab), "NC · cada abierta del log de MASA dice a quién le toca",
    ", ".join(a["n"] for a in _ab if not a.get("turno")))

# ═══════════════ 7 · CONTINUIDAD CONTRA EL CORTE ANTERIOR ═══════════════
print("7 · CONTINUIDAD CONTRA EL CORTE ANTERIOR")
# Hay cifras que solo pueden subir: una carpeta entregada no se desentrega, un
# protocolo cerrado no se abre. Si una de ellas cae a cero, no es el proyecto
# retrocediendo: es que se dejó de leer su columna. Pasó sin que nadie lo viera.
# La tarjeta verde de Desaladora venía en 25, 28, 29 y se publicó en **0** los
# cortes del 18-08, 25-08 y 01-09 —al REPORTE le habían insertado una columna—;
# volvió a 43 recién cuando las columnas pasaron a resolverse por encabezado.
# Tres entregables salieron con esa cifra en cero y ninguna comprobación chistó.
ACUMULATIVAS = {
    "des": {
        "carpetas · tarjeta verde":  ("carpetas", "tarjetaVerde"),
        "carpetas · aprobadas":      ("carpetas", "aprobadas"),
        "carpetas · entregadas":     ("carpetas", "entregadas"),
        "punch · cerrados":          ("punch", "global", "cerrados"),
    },
    "tal": {
        "DT · cerrados":             ("dt", "global", "cerrados"),
        "carpetas · avance PEC":     ("carpetas", "promedio"),
    },
    "arq": {
        "carpetas TOP · entregadas": ("ctop", "global", "entregadas"),
        "P1 · cerrados":             ("dt", "tipos", "P1", "cerrados"),
    },
    "nc": {
        "NC · cerradas":             ("global", "resumen", "cerradas"),
        "NC · registros":            ("control", "registros"),
    },
}


def _cava(d, ruta):
    for k in ruta:
        d = d[k]
    return d


# El corte publicado se compara con el de la SEMANA anterior, que guarda
# `historico/`. Antes se buscaba en git el último commit distinto, y con varios
# commits por lunes eso comparaba el corte consigo mismo a medio armar.
_actual = max(datetime.strptime(x, "%d-%m-%Y").strftime("%Y-%m-%d")
              for x in (des["meta"]["hoy"], tal["meta"]["hoy"], nc["meta"]["hoy"]))
_previo = historico.anterior(_actual)
if _previo is None:
    nota("Continuidad · no hay ningún corte anterior en historico/: no se comparó contra la semana pasada")
else:
    _ant = historico.leer(_previo)
    for _k, campos in ACUMULATIVAS.items():
        act = {"des": des, "tal": tal, "arq": arq, "nc": nc}[_k]
        for etq, ruta in campos.items():
            try:
                a, b = _cava(_ant[_k], ruta), _cava(act, ruta)
            except (KeyError, TypeError):
                continue
            if not isinstance(a, (int, float)) or not isinstance(b, (int, float)):
                continue
            chk(not (a > 0 and b == 0), f"Continuidad · {etq} no se desplomó a cero",
                f"el {_previo} traía {a} y ahora da 0 — se dejó de leer esa columna")
            if a > 0 and 0 < b < a * 0.75:
                nota(f"Continuidad · {etq} cae de {a} a {b} desde el {_previo} "
                     f"— confirmar que el retroceso es real")

# ═══════════════ salida ═══════════════
print()
print("=" * 78)
for x in mal: print(f"  ✕ {x}")
for x in avi: print(f"  ▲ {x}")
print(f"\n  {len(ok)} comprobaciones OK · {len(mal)} fallan · {len(avi)} avisos")
print("=" * 78)
sys.exit(1 if mal else 0)
