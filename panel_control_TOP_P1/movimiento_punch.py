"""Qué pasó con cada ítem de punch entre un corte y el siguiente.

El listado de un corte dice cuántos ítems están atrasados, no POR QUÉ cambió esa
cifra. Al 28-12-2026 el atraso P1+P2 de Desaladora bajó de 200 a 12 y solo 13 de
esos ítems se habían cerrado: a los otros 187 se les cambió la fecha requerida.
Leída sola, la cifra dice lo contrario de lo que ocurrió.

Se guarda por número de punch la prioridad, si está cerrado y su fecha, para los
dos últimos cortes, y se cruza ítem a ítem al cargar el siguiente.
"""
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from historico import desempaquetar, empaquetar  # noqa: E402

ARCHIVO = Path(__file__).resolve().parent / "punch_historial.json.gz"
PRIORIDADES = ("P1", "P2")


def _foto(items):
    return {i["num"]: [i["cat"], "C" if i["estado"] == "Cerrado" else "A", i["freq"] or ""]
            for i in items if i.get("num")}


def registrar(items, hoy):
    """Guarda la foto de este corte y devuelve el cruce contra la anterior.

    None si no hay un corte previo, o si el listado no trae número de punch.
    """
    corte, foto = hoy.strftime("%Y-%m-%d"), _foto(items)
    if not foto:
        return None
    hist = desempaquetar(ARCHIVO.read_bytes()) if ARCHIVO.exists() else {}
    hist[corte] = foto
    previos = sorted(c for c in hist if c < corte)
    hist = {c: hist[c] for c in sorted(set(previos[-1:]) | {corte} | {c for c in hist if c > corte})}
    ARCHIVO.write_bytes(empaquetar(hist))
    if not previos:
        return None
    antes = hist[previos[-1]]
    out = {"desde": previos[-1],
           # Fecha que tenía cada abierto al que se la cambiaron (lo saca desaladora.py).
           "fechasAntes": {k: antes[k][2] for k, v in foto.items()
                           if k in antes and v[1] == "A" and antes[k][1] == "A" and antes[k][2] != v[2]}}
    fechas = Counter()
    for p in PRIORIDADES:
        ab = [k for k, v in antes.items() if v[0] == p and v[1] == "A"]
        atr = [k for k in ab if antes[k][2] and antes[k][2] < previos[-1]]
        r = Counter()
        for k in atr:
            n = foto.get(k)
            if n is None:
                r["salen"] += 1
            elif n[1] == "C":
                r["cerrados"] += 1
            elif n[2] != antes[k][2] and (not n[2] or n[2] >= corte):
                r["refechados"] += 1
                fechas[n[2]] += 1
            else:
                r["siguen"] += 1
        out[p] = {
            "cerrados": sum(1 for k in ab if foto.get(k, ["", ""])[1] == "C"),
            "nuevos": sum(1 for k, v in foto.items() if k not in antes and v[0] == p),
            "atrasadosAntes": len(atr),
            "deAtrasados": {c: r[c] for c in ("cerrados", "refechados", "siguen", "salen")},
        }
    if fechas:
        f, n = fechas.most_common(1)[0]
        out["fechaMasUsada"] = {"fecha": "-".join(reversed(f.split("-"))) if f else "", "items": n}
    return out
