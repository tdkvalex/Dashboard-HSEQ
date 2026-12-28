#!/usr/bin/env python3
"""
Actualiza la Suite QAQC completa desde una carpeta con los archivos del corte.

    python3 actualizar_semana.py --entrada ~/Descargas/corte_10-08

Eso es todo: reconoce cada archivo, corre los tres módulos en el orden correcto
y deja `suite_qaqc/Suite_QAQC.html` listo para enviar.

------------------------------------------------------------------------------
POR QUÉ EXISTE
------------------------------------------------------------------------------
La actualización semanal son 6 comandos con 8 rutas de archivo, y el orden
importa: los `gen_ppt.js` van después de su script de Python y `armar_suite.js`
al final. Escribir eso a mano cada lunes es lento y se presta a dos errores que
ya pasaron:

  · usar un archivo viejo sin darse cuenta (el `Programa_de_Caminatas.xlsm` de
    Talabre trae una hoja «DT» que parece el registro pero es de junio);
  · olvidar `--externas` en No Conformidades, con lo que Arqueros pierde las
    36 NC que le levanta el cliente y aparece con 98,9% de cierre.

Este script reconoce cada archivo **por su contenido** —no por el nombre, que
cambia— y avisa antes de procesar si alguno viene más viejo que lo ya publicado.

------------------------------------------------------------------------------
CÓMO RECONOCE CADA ARCHIVO
------------------------------------------------------------------------------
Abre cada .xlsx/.xlsm de la carpeta y mira sus hojas y encabezados:

  Desaladora · reporte     hoja «REPORTE GERENCIAL»
  Desaladora · punch       hoja «LISTADO PUNCH ITEMS»
  Talabre · status         hoja «STATUS» con ÁREA + SUBSISTEMAS
  Talabre · registro DT    hoja «DT» con «N° SUBSISTEMA» y «FECHA DE CIERRE»
                           (el extracto de pendientes que viene dentro del
                           archivo de status tiene 10 columnas y no califica)
  Arqueros                 hojas «BD Caminatas-CTOP» + «BD Detalles Terminación»
  No Conformidades         hoja «Observaciones»
  NC externas del cliente  hoja «Disposición NC-Externas»
  Protocolos               .html con el bloque PROJECTS del dashboard

Si un rol no aparece en la carpeta, ese módulo **no se toca**: conserva el corte
anterior y el script lo dice. Así se puede actualizar solo lo que llegó.

------------------------------------------------------------------------------
OPCIONES
------------------------------------------------------------------------------
  --entrada RUTA     carpeta con los archivos del corte (obligatorio)
  --corte AAAA-MM-DD fecha de referencia para atrasos y para la semana de NC.
                     Por defecto, hoy. **Usarla si se reprocesa un corte pasado**
  --solo a,b         correr solo algunos módulos: cierre, nc, protocolos, suite
  --revisar          al terminar corre la auditoría y la verificación a la vez y
                     muestra qué cambió contra el corte anterior
  --dry-run          mostrar qué se detectó y qué se correría, sin ejecutar nada
"""

import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import unicodedata
import warnings
from datetime import datetime
from pathlib import Path

warnings.filterwarnings("ignore")

sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    import historico
    from qaqc_excel import hojas, libro
except ImportError as e:
    sys.exit(f"Falta un archivo junto a este script ({e.name}).")

RAIZ = Path(__file__).resolve().parent
QAQC = RAIZ / "panel_control_TOP_P1"
NC = RAIZ / "modulo_nc"
SUITE = RAIZ / "suite_qaqc"

VERDE, ROJO, AMBAR, GRIS, FIN = "\033[32m", "\033[31m", "\033[33m", "\033[90m", "\033[0m"
OK, MAL, AV = f"{VERDE}✓{FIN}", f"{ROJO}✕{FIN}", f"{AMBAR}▲{FIN}"


def norm(v):
    """Minúsculas, sin tildes y sin espacios sobrantes: las hojas vienen con y
    sin acento según quién guardó el archivo («Disposición» / «Disposicion»)."""
    if v is None:
        return ""
    s = " ".join(str(v).strip().lower().split())
    return "".join(c for c in unicodedata.normalize("NFD", s)
                   if unicodedata.category(c) != "Mn")


# =============================================================================
# 1) Reconocimiento de archivos
# =============================================================================
# Reconocer la carpeta es lo primero que pasa cada lunes y era lo más lento de
# todo: abrir cada libro entero solo para ver sus hojas costaba hasta 8 s por
# archivo. Los nombres de hoja salen del ZIP en milisegundos, y cuando de verdad
# hay que leer celdas se abre UNA vez y se reutiliza (`_ABIERTOS`), en vez de
# tres veces el mismo archivo.
_ABIERTOS = {}


def _abrir(ruta):
    """El libro de `ruta`, abierto una sola vez por corrida."""
    if ruta not in _ABIERTOS:
        try:
            _ABIERTOS[ruta] = libro(ruta)
        except SystemExit:
            _ABIERTOS[ruta] = None
    return _ABIERTOS[ruta]


def encabezados(ruta, hoja, max_filas=12):
    """Todos los textos de las primeras filas de una hoja, normalizados."""
    wb = _abrir(ruta)
    if wb is None or hoja not in wb.sheetnames:
        return set(), 0
    try:
        vals, anchos = set(), 0
        for f in wb[hoja].iter_rows(min_row=1, max_row=max_filas, values_only=True):
            anchos = max(anchos, sum(1 for v in f if v not in (None, "")))
            for v in f:
                if isinstance(v, str) and v.strip():
                    vals.add(norm(v))
        return vals, anchos
    except Exception:
        return set(), 0


def fecha_max(ruta, hoja, col, desde=2):
    """Fecha más reciente de una columna. Sirve para detectar archivos viejos."""
    wb = _abrir(ruta)
    if wb is None or hoja not in wb.sheetnames:
        return None
    try:
        mx = None
        for f in wb[hoja].iter_rows(min_row=desde, values_only=True):
            if col < len(f) and isinstance(f[col], datetime):
                if mx is None or f[col] > mx:
                    mx = f[col]
        return mx
    except Exception:
        return None


def clasificar(ruta):
    """Devuelve (rol, fecha_del_dato) o (None, None) si no se reconoce."""
    if ruta.suffix.lower() in (".html", ".htm"):
        # El dashboard de Protocolos pesa ~3 MB y su bloque PROJECTS aparece
        # pasado el byte 890.000: hay que leerlo entero, no solo la cabecera.
        try:
            txt = ruta.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            return None, None
        if "PROJECTS" in txt and "P2416" in txt and "NODE_HISTORY" in txt:
            return "protocolos", None
        return None, None

    hs = hojas(ruta)
    if not hs:
        return None, None
    hn = {norm(h): h for h in hs}

    if "reporte gerencial" in hn:
        return "des_reporte", None
    if "listado punch items" in hn:
        return "des_punch", None
    if any(h.startswith("bd caminatas") for h in hn) and \
       any(h.startswith("bd detalles") for h in hn):
        return "arqueros", None
    # Listado de P1 y P2 abiertos de Arqueros: hoja «Punch list». Se emite días
    # después del estatus general y pone al día esas dos prioridades.
    if "punch list" in hn:
        cab, _ = encabezados(ruta, hn["punch list"], max_filas=2)
        if "atrasado" in cab and "estatus" in cab and "especialidad" in cab:
            return "arq_p1", None
    if "observaciones" in hn:
        return "nc_data", fecha_max(ruta, hn["observaciones"], 11)
    if "disposicion nc-externas" in hn:
        return "nc_externas", fecha_max(ruta, hn["disposicion nc-externas"], 6, desde=5)

    # Talabre: el archivo de status trae también una hoja «DT», pero es el
    # extracto de pendientes (10 columnas). El registro completo tiene la
    # fecha de cierre y más de 20 columnas.
    if "dt" in hn:
        cab, ancho = encabezados(ruta, hn["dt"])
        if "n° subsistema" in cab and "fecha de cierre" in cab and ancho >= 20:
            fila = 10 if "status" not in hn else 2
            return "tal_dt", fecha_max(ruta, hn["dt"], 18, desde=fila)
    if "status" in hn:
        cab, _ = encabezados(ruta, hn["status"])
        if "area" in cab or "área" in cab or "subsistemas" in cab:
            return "tal_status", None

    # Último recurso: el punch de Desaladora por sus COLUMNAS, no por el nombre
    # de la hoja. El export del 23-11-2026 llegó como «PunchList_*.xlsx» con una
    # sola hoja «Worksheet» en vez de «LISTADO PUNCH ITEMS». desaladora.py ya lo
    # leía —busca la hoja por contenido— pero aquí se quedaba sin clasificar y
    # el módulo no se procesaba. Va al final porque recorre hojas: todo lo que
    # se reconoce por nombre ya salió antes.
    for h in hs:
        cab, _ = encabezados(ruta, h, max_filas=10)
        if ("caminata" in cab and "subsistema" in cab and "categoria" in cab
                and any(x in cab for x in ("punch items", "punch item",
                                           "numero de punch"))):
            return "des_punch", None
    return None, None


ROLES = {
    "des_reporte": "Desaladora · reporte gerencial",
    "des_punch":   "Desaladora · listado punch",
    "tal_status":  "Talabre · status de subsistemas",
    "tal_dt":      "Talabre · registro de detalles de terminación",
    "arqueros":    "Arqueros · estatus resumen general",
    "arq_p1":      "Arqueros · listado de P1 y P2 abiertos",
    "nc_data":     "No Conformidades · registro principal",
    "nc_externas": "No Conformidades · planilla del cliente MASA",
    "protocolos":  "Protocolos · dashboard actualizado",
}
# Qué módulo de `--solo` procesa cada archivo.
MODULO_DE = {r: "nc" if r.startswith("nc_") else r if r == "protocolos" else "cierre" for r in ROLES}


def explorar(carpeta):
    """Clasifica todo lo que hay en la carpeta. Si dos archivos compiten por el
    mismo rol, gana el que trae el dato más nuevo y se avisa del descartado."""
    hallados, descartes, sin_rol = {}, [], []
    for r in sorted(carpeta.rglob("*")):
        if not r.is_file() or r.name.startswith("~$"):
            continue
        if r.suffix.lower() not in (".xlsx", ".xlsm", ".html", ".htm"):
            continue
        rol, fecha = clasificar(r)
        if rol is None:
            sin_rol.append(r)
            continue
        previo = hallados.get(rol)
        if previo is None:
            hallados[rol] = (r, fecha)
        else:
            viejo, f_viejo = previo
            gana_nuevo = (fecha or datetime.min) > (f_viejo or datetime.min)
            hallados[rol] = (r, fecha) if gana_nuevo else previo
            descartes.append((rol, r if not gana_nuevo else viejo,
                              fecha if not gana_nuevo else f_viejo))
    return hallados, descartes, sin_rol


# =============================================================================
# 2) Contraste contra lo ya publicado — el archivo nuevo no puede ser más viejo
# =============================================================================
def corte_publicado():
    """Fecha del dato de cada módulo tal como está hoy en el repositorio."""
    out = {}
    for clave, ruta, camino in (
        ("nc_data", NC / "datos_nc.json", ("control", "rangoFechas", 1)),
        # Se compara contra la EMISIÓN más nueva del registro anterior, no
        # contra el corte: las emisiones siempre son anteriores al corte y
        # compararlas contra él da falsas alarmas todas las semanas.
        ("tal_dt", QAQC / "datos_talabre.json", ("control", "ultimaEmisionDT")),
    ):
        if not ruta.exists():
            continue
        try:
            d = json.loads(ruta.read_text(encoding="utf-8"))
            for paso in camino:
                d = d[paso] if not isinstance(paso, int) else d[paso]
            out[clave] = d
        except Exception:
            pass
    return out


# =============================================================================
# 2.b) Huellas — el archivo repetido
# =============================================================================
# Un archivo que llega byte a byte igual al del corte anterior no rompe nada
# visible: el módulo recalcula lo mismo y el panel sale entero, con el dato de
# la semana pasada y la fecha de hoy. Ha pasado de verdad —el registro de DT de
# Talabre, el Estatus de MASA, y una vez un archivo rotulado «Talabre» que era
# el libro de MASA—. Se guarda la huella de lo procesado para avisarlo solo.
# No DETIENE la corrida: repetido no siempre es un error (desde el 23-11-2026
# el registro de DT de Talabre está legítimamente congelado y el proyecto lo
# confirma en su propia hoja de pendientes). El archivo más VIEJO que el
# cargado sí detiene, y eso lo cubre el contraste de fechas de arriba.
REGISTRO = RAIZ / "cortes_procesados.json"


def huella(ruta):
    """sha256 del archivo tal como llegó."""
    h = hashlib.sha256()
    try:
        with open(ruta, "rb") as f:
            for trozo in iter(lambda: f.read(1 << 20), b""):
                h.update(trozo)
    except OSError:
        return None
    return h.hexdigest()


def registro_leer():
    if not REGISTRO.exists():
        return {}
    try:
        return json.loads(REGISTRO.read_text(encoding="utf-8"))
    except Exception:
        return {}


def registro_guardar(hallados, hoy):
    """Deja la huella de cada archivo PROCESADO, para contrastar el próximo corte.

    Se llama solo con los roles que de verdad se corrieron. Con `--solo nc` se
    marcaba como procesado todo lo que hubiera en la carpeta, y un archivo de otro
    módulo que venía repetido dejaba de avisarse cuando le tocaba el turno.
    """
    reg = registro_leer()
    for rol, (ruta, _) in hallados.items():
        hh = huella(ruta)
        if hh:
            reg[rol] = {"sha256": hh, "archivo": ruta.name, "corte": hoy}
    try:
        REGISTRO.write_text(json.dumps(reg, ensure_ascii=False, indent=1) + "\n",
                            encoding="utf-8")
    except OSError as e:
        print(f"  {AV} No se pudo guardar {REGISTRO.name}: {e}")


def repetidos(hallados, corte):
    """Qué archivos llegan idénticos al de un corte ANTERIOR. Avisa, no detiene.

    Los módulos llegan de a uno a lo largo del lunes, así que el orquestador se
    corre varias veces sobre la misma carpeta y los archivos ya procesados
    vuelven a pasar por aquí. Repetido DENTRO del mismo corte no es un repetido:
    es la corrida anterior de hoy. Avisarlo haría que el aviso dejara de
    mirarse, que es el único modo de que esta comprobación falle.
    """
    reg, notas = registro_leer(), []
    for rol, (ruta, _) in sorted(hallados.items()):
        ant = reg.get(rol)
        if not ant or ant.get("sha256") != huella(ruta):
            continue
        if ant.get("corte") == corte:
            continue
        notas.append(f"{ROLES[rol]}: «{ruta.name}» llega IDÉNTICO byte a byte al que se "
                     f"procesó el {ant.get('corte', '—')}. Si el proyecto no emitió "
                     f"nada nuevo, está bien; si debía haber emitido, es el archivo "
                     f"equivocado.")
    return notas


def reproceso_con_otra_fecha(hallados, corte):
    """Los MISMOS archivos de un corte anterior, procesados con la fecha de hoy.

    El atraso se calcula contra `--corte`, que por defecto es hoy. Reprocesar un
    corte pasado sin pasar `--corte` recalcula sus atrasos contra la fecha de
    hoy y cambia cifras ya publicadas sin que nada lo diga: el 01-12-2026 pasó
    de verdad —se rearmó el corte del 30-11 y los 275 ítems que Desaladora había
    recomprometido a esa misma fecha volvieron a contar como atrasados, de 63 a
    338, y la portada saltó de 159 a 434—. Se detecta por las huellas: si los
    archivos son los mismos que ya se procesaron y el corte es otro, es un
    reproceso y hay que declararlo.
    """
    reg = registro_leer()
    cortes, nuevos, del_corte = set(), 0, 0
    for rol, (ruta, _) in hallados.items():
        ant = reg.get(rol)
        if ant and ant.get("sha256") == huella(ruta):
            if ant.get("corte") == corte:
                del_corte += 1
            elif ant.get("corte") is not None:
                cortes.add(ant["corte"])
        else:
            nuevos += 1
    # Es un reproceso solo si NO llegó nada nuevo Y nada de esta carpeta se
    # procesó ya para ESTE corte. Las dos condiciones hacen falta:
    #   · un proyecto que manda el mismo archivo dos semanas seguidas es
    #     corriente —Talabre el 14-12-2026— y no convierte el corte en un
    #     reproceso; de eso avisa `repetidos()`, sin detener.
    #   · los módulos llegan de a uno, así que a media mañana la carpeta ya
    #     tiene archivos procesados HOY junto al repetido de la semana pasada.
    # Detener ahí bloqueaba un corte legítimo, que es peor que no avisar.
    if nuevos or del_corte or not cortes:
        return None
    c = sorted(cortes)[0]
    return (f"Los archivos son los MISMOS que ya se procesaron para el corte {c}, pero "
            f"se está corriendo con fecha {corte}. Los atrasos se calculan contra esa "
            f"fecha, así que el corte {c} saldría con cifras distintas a las publicadas. "
            f"Si lo que quieres es rehacer ese corte, repite con --corte {c}.")


def dmy(f):
    return f.strftime("%d-%m-%Y") if isinstance(f, datetime) else "—"


def revisar(hallados, publicado, corte=None):
    """Lo que hay que mirar ANTES de procesar. Devuelve la lista de avisos.

    Vive aquí, en una sola función, porque la usan dos frentes: la corrida por
    terminal y el Centro de Carga. Si cada uno llevara su copia, un aviso
    corregido en un lado seguiría faltando en el otro — y estos avisos son justo
    los que evitan publicar un corte con cifras equivocadas.
    """
    alertas = []
    for clave, etq, extra in (
        ("nc_data", "El registro de NC", ""),
        ("tal_dt", "El registro de DT de Talabre", " (ojo con Programa_de_Caminatas.xlsm)"),
    ):
        if clave not in hallados or clave not in publicado:
            continue
        f = hallados[clave][1]
        try:
            prev = datetime.strptime(publicado[clave], "%d-%m-%Y")
        except (ValueError, TypeError):
            continue
        if f and f < prev:
            alertas.append(f"{etq} llega hasta {dmy(f)} y lo que ya está cargado cubre "
                           f"hasta {publicado[clave]}: parece un archivo viejo{extra}.")
    aviso = reproceso_con_otra_fecha(hallados, corte)
    if aviso:
        alertas.append(aviso)
    if "nc_data" in hallados and "nc_externas" not in hallados:
        alertas.append("Falta la planilla de NC externas del cliente. Sin ella Arqueros "
                       "pierde todas las NC que le levanta MASA y su cierre sale mucho "
                       "mejor de lo que es.")
    # El listado de MASA manda sobre el estatus general en P1 y P2. Solo tiene
    # sentido si es igual o más nuevo que él.
    if "arq_p1" in hallados:
        if "arqueros" not in hallados:
            alertas.append("Llegó el listado de P1 y P2 de Arqueros sin su estatus general, y se "
                           "aplica sobre él. Agrega el último estatus general, aunque sea el de "
                           "la semana pasada.")
        else:
            ant = registro_leer().get("arq_p1", {})
            if ant.get("sha256") == huella(hallados["arq_p1"][0]) and ant.get("corte") != corte \
                    and registro_leer().get("arqueros", {}).get("sha256") != huella(hallados["arqueros"][0]):
                alertas.append(f"El listado de P1 y P2 de Arqueros es el mismo del {ant.get('corte')} y el "
                               f"estatus general es nuevo: el listado viejo pisaría datos más recientes. "
                               f"Sácalo de la carpeta o pide el actualizado.")
    # Talabre NO entra aquí: procesa con uno solo y declara lo que conserva.
    for par, proyecto, que in (
        ({"des_reporte", "des_punch"}, "Desaladora", "reporte + punch"),
    ):
        if par & hallados.keys() and not par <= hallados.keys():
            alertas.append(f"{proyecto} necesita SUS DOS archivos ({que}). "
                           f"Con uno solo no se procesa.")
    return alertas


# =============================================================================
# 3) Ejecución
# =============================================================================
def correr(cmd, cwd, titulo, dry):
    print(f"\n{GRIS}$ {' '.join(str(c) for c in cmd)}{FIN}")
    if dry:
        return True, ""
    p = subprocess.run(cmd, cwd=cwd, capture_output=True, text=True)
    salida = (p.stdout or "") + (p.stderr or "")
    if p.returncode != 0:
        print(f"{MAL} {titulo} falló:\n{salida.strip()[-1500:]}")
        return False, salida
    # De la salida larga de cada script solo interesan los avisos y el cierre.
    for linea in salida.splitlines():
        if linea.strip().startswith(("⚠", "·", "OK", "≠", "i ")) or "Escrit" in linea \
                or "generada" in linea or "embebid" in linea:
            print("   " + linea.strip())
    print(f"{OK} {titulo}")
    return True, salida


def preparar_node():
    """Las PPT necesitan pptxgenjs, que no se versiona. En un equipo recién
    estrenado faltaba y la corrida moría a medio camino, con los datos ya
    cargados y las PPT de la semana pasada."""
    if (RAIZ / "node_modules" / "pptxgenjs").is_dir():
        return
    npm = shutil.which("npm")
    if npm:
        print(f"{GRIS}Primera vez en este equipo: instalando lo que necesitan las PPT…{FIN}")
        subprocess.run([npm, "install", "--silent", "--no-audit", "--no-fund"], cwd=RAIZ)
    if not (RAIZ / "node_modules" / "pptxgenjs").is_dir():
        sys.exit(f"{MAL} Falta pptxgenjs para generar las PPT y no se pudo instalar. "
                 f"Con Node instalado, correr «npm install» en {RAIZ}. No se procesó nada.")


def revision(entrada, corte):
    """Auditoría, verificación y lectura a la vez, y qué cambió contra el corte anterior."""
    print("\nREVISANDO (auditoría de datos, verificación de la suite y lectura del corte)…")
    leer = subprocess.Popen([sys.executable, "lectura.py", str(entrada), "--corte", corte], cwd=RAIZ,
                            text=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    procs = [(t, subprocess.Popen([sys.executable, *cmd], cwd=RAIZ, text=True,
                                  stdout=subprocess.PIPE, stderr=subprocess.STDOUT))
             for t, cmd in (("Auditoría de datos", ["auditoria_datos.py", str(entrada)]),
                            ("Verificación de la suite", ["verificar_suite.py"]))]
    bien = True
    for titulo, p in procs:
        salida = p.communicate()[0]
        # Los fallos y avisos siempre; lo que está bien, solo el resumen.
        for linea in salida.splitlines():
            if any(m in linea for m in ("✕", "▲", "Traceback", "Error:", "comprobaciones OK")):
                print("  " + linea.strip())
        print(f"{OK if p.returncode == 0 else MAL} {titulo}")
        bien = bien and p.returncode == 0
    historico.imprimir(corte)
    # La lectura no aprueba ni rechaza la suite: dice qué significan los datos.
    texto = leer.communicate()[0]
    if leer.returncode:
        print(f"\n{AV} La lectura del corte no se pudo completar: {texto.strip().splitlines()[-1][:200]}")
    else:
        print("\n" + texto.rstrip())
    return bien


def main():
    ap = argparse.ArgumentParser(
        description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--entrada", required=True, help="Carpeta con los archivos del corte")
    ap.add_argument("--corte", help="Fecha de referencia AAAA-MM-DD (por defecto, hoy)")
    ap.add_argument("--solo", help="cierre,nc,protocolos,suite — por defecto, todo")
    ap.add_argument("--revisar", action="store_true",
                    help="Al terminar, correr la auditoría y la verificación, y comparar "
                         "contra el corte anterior")
    ap.add_argument("--dry-run", action="store_true", help="Solo mostrar el plan")
    ap.add_argument("--igual", action="store_true",
                    help="Procesar aunque haya avisos (archivo viejo, falta la planilla "
                         "del cliente…). Sin esto, los avisos detienen la corrida.")
    args = ap.parse_args()

    entrada = Path(args.entrada).expanduser()
    if not entrada.is_dir():
        sys.exit(f"No es una carpeta: {entrada}")
    hoy = args.corte or datetime.now().strftime("%Y-%m-%d")
    try:
        datetime.strptime(hoy, "%Y-%m-%d")
    except ValueError:
        sys.exit("--corte debe ser AAAA-MM-DD")
    modulos = {m.strip() for m in (args.solo or "cierre,nc,protocolos,suite").split(",")}

    print("=" * 74)
    print(f"  SUITE QAQC — actualización al corte {hoy}")
    print(f"  Entrada: {entrada}")
    print("=" * 74)

    hallados, descartes, sin_rol = explorar(entrada)
    publicado = corte_publicado()

    print("\nARCHIVOS RECONOCIDOS")
    for rol, etq in ROLES.items():
        if rol in hallados:
            r, f = hallados[rol]
            extra = f"  {GRIS}dato hasta {dmy(f)}{FIN}" if f else ""
            print(f"  {OK} {etq:46s} {r.name}{extra}")
        else:
            falta = "no vino — se conserva el corte anterior"
            if rol == "arq_p1" and "arqueros" in hallados:
                falta = "no vino — P1 y P2 salen del estatus general"
            print(f"  {AV} {etq:46s} {AMBAR}{falta}{FIN}")

    for rol, r, f in descartes:
        print(f"  {AV} {ROLES[rol]}: se descartó «{r.name}» (dato hasta {dmy(f)}), "
              f"hay uno más nuevo")
    if sin_rol:
        print(f"\n{GRIS}Sin clasificar (se ignoran): "
              f"{', '.join(r.name for r in sin_rol[:6])}{FIN}")

    notas = repetidos(hallados, hoy)
    if notas:
        print(f"\n{AMBAR}ARCHIVOS QUE LLEGAN IGUALES AL CORTE ANTERIOR{FIN}")
        for n in notas:
            print(f"  {AV} {n}")

    alertas = revisar(hallados, publicado, hoy)

    # Los avisos DETIENEN la corrida. Un archivo viejo o una planilla que falta
    # no rompen nada visible: el panel sale entero y con cifras equivocadas, que
    # es peor. Para seguir hay que decirlo a propósito con --igual.
    if alertas:
        print(f"\n{AMBAR}AVISOS ANTES DE PROCESAR{FIN}")
        for a in alertas:
            print(f"  {AV} {a}")
        if not args.igual and not args.dry_run:
            print(f"\n{MAL} No se procesó nada. Revisa los avisos y, si igual quieres "
                  f"seguir, repite el comando con {AMBAR}--igual{FIN}.")
            sys.exit(2)

    g = lambda k: str(hallados[k][0]) if k in hallados else None
    pasos = []
    if "cierre" in modulos:
        if g("des_reporte") and g("des_punch"):
            pasos.append((["python3", "desaladora.py", "--reporte", g("des_reporte"),
                           "--punch", g("des_punch"), "--hoy", hoy], QAQC, "Desaladora"))
        # Talabre se procesa con uno solo de sus dos archivos: el que no llega
        # conserva su bloque del corte anterior y talabre.py lo declara. Desde
        # el corte 23-11-2026 el proyecto manda un libro único de
        # PROTOCOLIZACIÓN y su registro de DT puede no venir.
        if g("tal_status") or g("tal_dt"):
            cmd = ["python3", "talabre.py", "--hoy", hoy]
            if g("tal_status"):
                cmd += ["--status", g("tal_status")]
            if g("tal_dt"):
                cmd += ["--dt", g("tal_dt")]
            pasos.append((cmd, QAQC, "Talabre"))
        if g("arqueros"):
            cmd = ["python3", "actualizar.py", g("arqueros")]
            # El listado de P1 y P2 abiertos es más nuevo que el estatus general
            # y manda en esas dos prioridades (28-12-2026).
            if g("arq_p1"):
                cmd += ["--pendientes", g("arq_p1"), "--hoy", hoy]
            pasos.append((cmd, QAQC, "Arqueros"))
        # La PPT va DESPUÉS de los tres: los lee a los tres y se embebe en el panel.
        if any(p[2] in ("Desaladora", "Talabre", "Arqueros") for p in pasos):
            pasos.append((["node", "gen_ppt.js"], QAQC, "PPT de Cierre QAQC"))
    if "nc" in modulos and g("nc_data"):
        cmd = ["python3", "no_conformidades.py", "--data", g("nc_data"), "--hoy", hoy]
        if g("nc_externas"):
            cmd += ["--externas", g("nc_externas")]
        pasos.append((cmd, NC, "No Conformidades"))
        pasos.append((["node", "gen_ppt.js"], NC, "PPT de No Conformidades"))

    if not pasos and "suite" not in modulos:
        sys.exit(f"\n{MAL} No hay nada que procesar con los archivos de esa carpeta.")

    if not args.dry_run and modulos - {"suite"}:
        preparar_node()

    print(f"\n{'PLAN (dry-run, no se ejecuta nada)' if args.dry_run else 'PROCESANDO'}")
    for cmd, cwd, titulo in pasos:
        ok, _ = correr(cmd, cwd, titulo, args.dry_run)
        if not ok:
            sys.exit(f"\n{MAL} Se detuvo en «{titulo}». Nada más se ejecutó.")

    # El dashboard de Protocolos lo arma otro equipo: se copia a modulos/ y
    # sobre esa copia se genera aquí su informe, igual que en los otros dos
    # módulos. El generador va DESPUÉS de la copia —lee el dashboard del corte—
    # y ANTES de `armar_suite.js`, que empaqueta el módulo ya con el informe
    # embebido.
    if "protocolos" in modulos and g("protocolos"):
        destino = SUITE / "modulos" / "protocolos.html"
        print(f"\n{GRIS}$ cp {g('protocolos')} {destino}{FIN}")
        if not args.dry_run:
            destino.parent.mkdir(exist_ok=True)
            shutil.copyfile(g("protocolos"), destino)
        print(f"{OK} Protocolos copiado a modulos/")
        ok, _ = correr(["node", "gen_ppt_protocolos.js"], SUITE,
                       "Informe de Protocolos", args.dry_run)
        if not ok:
            sys.exit(1)

    if "suite" in modulos:
        ok, _ = correr(["node", "armar_suite.js"], SUITE, "Suite QAQC", args.dry_run)
        if not ok:
            sys.exit(1)

    if args.dry_run:
        print(f"\n{GRIS}Dry-run: no se modificó ningún archivo.{FIN}")
        return

    registro_guardar({r: v for r, v in hallados.items() if MODULO_DE[r] in modulos}, hoy)
    if "suite" in modulos:
        historico.guardar(hoy)

    print("\n" + "=" * 74)
    print(f"  {OK} LISTO — suite_qaqc/Suite_QAQC.html")
    print("=" * 74)
    if args.revisar:
        sys.exit(0 if revision(entrada, hoy) else 1)
    print("\nAntes de enviar, revisar los AVISOS de arriba y correr:\n"
          f"  python3 auditoria_datos.py {entrada}\n  python3 verificar_suite.py\n"
          "(o repetir este comando con --revisar, que hace las dos cosas)")


if __name__ == "__main__":
    main()
