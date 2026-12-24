"""Historia de P1, P2 y carpetas por proyecto y por corte.

Existe porque los informes afirmaban ritmo sin medirlo: «el punch cierra a buen
ritmo» seguía saliendo en Desaladora mientras el P1 abierto pasaba de 163 a 283
en dos semanas. Para decir si algo avanza hay que comparar contra el corte
anterior, y cada JSON guarda solo el suyo.

`historial_cierre.json` tiene una entrada por proyecto y corte. Reprocesar un
corte reemplaza su entrada: nunca duplica la semana. La serie desde el
27-07-2026 se reconstruyó de los cortes ya publicados en el repositorio.
"""
import json
from pathlib import Path

RUTA = Path(__file__).resolve().parent / "historial_cierre.json"
CAMPOS = ("total", "cerrados", "abiertos", "atrasados")


def _prio(v):
    """Un bloque de prioridad con los nombres homologados de los tres proyectos."""
    if not v:
        return None
    return {"total": v["total"], "cerrados": v["cerrados"], "abiertos": v["abiertos"],
            "atrasados": v.get("atrasados", v.get("vencidos", 0))}


def leer():
    if not RUTA.exists():
        return []
    try:
        return json.loads(RUTA.read_text(encoding="utf-8"))
    except ValueError:
        return []


def registrar(proyecto, corte, p1, p2, terminadas, carpetas, entregadas=None):
    """Guarda el corte y devuelve (serie del proyecto hasta ese corte, previo)."""
    h = [x for x in leer() if not (x["proyecto"] == proyecto and x["corte"] == corte)]
    h.append({"proyecto": proyecto, "corte": corte, "P1": _prio(p1), "P2": _prio(p2),
              "terminadas": terminadas, "entregadas": entregadas, "carpetas": carpetas})
    h.sort(key=lambda x: (x["corte"], x["proyecto"]))
    RUTA.write_text(json.dumps(h, ensure_ascii=False, indent=0), encoding="utf-8")
    serie = [x for x in h if x["proyecto"] == proyecto and x["corte"] <= corte]
    return serie, (serie[-2] if len(serie) > 1 else None)
