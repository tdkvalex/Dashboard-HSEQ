#!/usr/bin/env python3
"""Archivo de cortes: lo publicado cada semana, comprimido.

    python3 historico.py                  compara el último corte con el anterior
    python3 historico.py 2026-12-21       compara ese corte con el anterior a él
    python3 historico.py --lista          cortes guardados y su peso

`historico/AAAA-MM-DD.json.gz` guarda los datos de los tres módulos y de la
portada tal como se publicaron. Un corte pesa unos 20 KB; antes la única copia de
una semana pasada era la suite completa dentro de git, 14 MB, y para comparar
había que ir a buscarla commit por commit.

Volver a correr un corte reemplaza su archivo. Los mismos datos dan los mismos
bytes, así que no ensucia el repositorio.
"""
import gzip
import json
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
CARPETA = RAIZ / "historico"
FUENTES = {
    "des": "panel_control_TOP_P1/datos_desaladora.json",
    "tal": "panel_control_TOP_P1/datos_talabre.json",
    "arq": "panel_control_TOP_P1/estatus_datos.json",
    "nc": "modulo_nc/datos_nc.json",
    "suite": "suite_qaqc/kpis_suite.json",
}


def empaquetar(datos):
    """Los mismos datos dan siempre los mismos bytes: sin fecha en el gzip."""
    crudo = json.dumps(datos, ensure_ascii=False, separators=(",", ":"), sort_keys=True)
    return gzip.compress(crudo.encode("utf-8"), 9, mtime=0)


def desempaquetar(bruto):
    return json.loads(gzip.decompress(bruto).decode("utf-8"))


def publicado():
    """Lo que está publicado ahora mismo en los JSON del repositorio."""
    return {k: json.loads((RAIZ / r).read_text(encoding="utf-8"))
            for k, r in FUENTES.items() if (RAIZ / r).exists()}


def guardar(corte, datos=None):
    datos = datos or publicado()
    # La hora en que se corrió no es un dato del corte, y haría distinto cada archivo.
    for d in datos.values():
        d.pop("generado", None)
        (d.get("meta") or {}).pop("generado", None)
    CARPETA.mkdir(exist_ok=True)
    ruta = CARPETA / f"{corte}.json.gz"
    ruta.write_bytes(empaquetar(datos))
    return ruta


def cortes():
    return sorted(r.name[:10] for r in CARPETA.glob("????-??-??.json.gz"))


def leer(corte):
    return desempaquetar((CARPETA / f"{corte}.json.gz").read_bytes())


def anterior(corte):
    """El corte guardado inmediatamente antes de `corte`; None si no hay."""
    previos = [c for c in cortes() if c < corte]
    return previos[-1] if previos else None


# =============================================================================
# Comparación semana a semana
# =============================================================================
def saca(d, ruta):
    for k in ruta.split("."):
        d = d[k]
    return d


def _cierre(n):
    """% de cierre de una prioridad sumando los tres proyectos."""
    def f(d):
        q = [saca(d, r + str(n)) for r in ("des.punch.porCategoria.P", "tal.dt.porPrioridad.P", "arq.dt.tipos.P")]
        return round(1000 * sum(x["cerrados"] for x in q) / sum(x["total"] for x in q)) / 10
    return f


_P = "cerrados abiertos atrasados".split()
CIFRAS = [
    ("PROTOCOLOS", [
        ("Pendiente %", "suite.modulos.protocolos.kpi"), ("En falta", "suite.modulos.protocolos.enFalta"),
        ("Cerrados", "suite.modulos.protocolos.avance"), ("Por ejecutar", "suite.modulos.protocolos.remanente"),
        ("Universo", "suite.modulos.protocolos.universo")]),
    ("CIERRE · DESALADORA", [(f"P{n} {c}", f"des.punch.porCategoria.P{n}.{c}") for n in (1, 2) for c in _P] + [
        ("Carpetas terminadas", "des.carpetas.aprobadas"), ("Carpetas entregadas", "des.carpetas.entregadas"),
        ("2ª etapa · Caminata 3", "des.etapa2.caminata.realizada"),
        ("2ª etapa · TOP terminadas", "des.etapa2.carpetas.aprobadas")]),
    ("CIERRE · TALABRE", [(f"P{n} {c}", f"tal.dt.porPrioridad.P{n}.{c}") for n in (1, 2) for c in _P[:2]] + [
        ("Carpetas al 100%", "tal.carpetas.en100"), ("Avance promedio %", "tal.carpetas.promedio")]),
    ("CIERRE · ARQUEROS", [(f"P{n} {c}", f"arq.dt.tipos.P{n}.{c.replace('atrasados', 'vencidos')}")
                           for n in (1, 2) for c in _P] + [
        ("En revisión del cliente", lambda d: sum(saca(d, f"arq.dt.tipos.P{n}").get("esperandoCliente", 0) for n in (1, 2))),
        ("Carpetas terminadas", "arq.ctop.global.aprob"), ("Carpetas entregadas", "arq.ctop.global.entregadas")]),
    ("NO CONFORMIDADES", [
        ("Total", "nc.global.resumen.total"), ("Cerradas", "nc.global.resumen.cerradas"),
        ("Abiertas", "nc.global.resumen.abiertas"), ("Fuera de plazo", "nc.global.resumen.atrasadas"),
        ("Cierre %", "nc.global.resumen.pctCierre"), ("Costo UF", "nc.global.resumen.costo")]
     + [(f"Abiertas · {p.capitalize()}", f"nc.proyectos.{p}.resumen.abiertas") for p in ("DESALADORA", "TALABRE", "ARQUEROS", "OFICINA")]),
    ("LOS TRES PROYECTOS", [
        ("Cierre P1 %", _cierre(1)), ("Cierre P2 %", _cierre(2)),
        ("Carpetas terminadas", "suite.modulos.cierre.carpetasCompletas")]),
]


def nf(v):
    if v is None:
        return "—"
    s = f"{v:,.1f}" if isinstance(v, float) and v != int(v) else f"{v:,.0f}"
    return s.replace(",", "·").replace(".", ",").replace("·", ".")


def comparar(antes, ahora):
    """[(bloque, [(etiqueta, antes, ahora, diferencia)])]; un dato que un corte
    viejo no tenía sale con guion en vez de cortar la comparación."""
    def valor(d, r):
        try:
            return r(d) if callable(r) else saca(d, r)
        except (KeyError, TypeError):
            return None
    out = []
    for bloque, cifras in CIFRAS:
        filas = []
        for etq, r in cifras:
            a, b = valor(antes, r), valor(ahora, r)
            if a is None and b is None:
                continue
            filas.append((etq, a, b, None if None in (a, b) else round(b - a, 1)))
        out.append((bloque, filas))
    return out


def imprimir(corte):
    prev = anterior(corte)
    if prev is None:
        return print(f"No hay un corte guardado antes del {corte}.")
    dm = lambda c: f"{c[8:]}-{c[5:7]}"
    print(f"\n  {'CORTE A CORTE':28s}{dm(prev):>10s}{dm(corte):>10s}")
    for bloque, filas in comparar(leer(prev), leer(corte)):
        print(f"\n  {bloque}")
        for etq, a, b, d in filas:
            dif = "nuevo" if d is None else "=" if not d else ("+" if d > 0 else "−") + nf(abs(d))
            print(f"    {etq:26s}{nf(a):>10s}{nf(b):>10s}{dif:>9s}")


if __name__ == "__main__":
    arg = sys.argv[1] if len(sys.argv) > 1 else None
    cs = cortes()
    if arg == "--lista":
        for c in cs:
            print(f"  {c}  {(CARPETA / f'{c}.json.gz').stat().st_size / 1024:6.1f} KB")
        print(f"  {len(cs)} cortes · {sum(r.stat().st_size for r in CARPETA.glob('*.gz')) / 1024:.0f} KB")
    elif not cs or (arg and arg not in cs):
        sys.exit(f"No está guardado ese corte. Hay: {', '.join(cs) or 'ninguno'}")
    else:
        imprimir(arg or cs[-1])
