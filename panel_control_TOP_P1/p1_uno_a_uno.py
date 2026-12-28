"""Texto de los P1 abiertos que se listan uno a uno en el panel.

*Pedido por el usuario (28-12-2026)*: ver el detalle de cada P1, ordenado y
agrupado, además de cuántos hay por área. Los dos proyectos entregan los mismos
campos para que el panel los dibuje con un solo componente.
"""
import re


def limpio(v):
    """Una línea, sin mayúsculas a medias («INSTALACIóN») ni cierre de etiqueta."""
    s = " ".join(str(v or "").split()).replace("</", "< /")
    letras = [c for c in s if c.isalpha()]
    if letras and sum(c.isupper() for c in letras) > 0.6 * len(letras):
        s = s.upper()
    return s


def seguimiento(v):
    return re.sub(r"^EXCEPCI[OÓ]N\s*:\s*", "EXCEPCIÓN: ", limpio(v))


def orden(i):
    """Lo atrasado primero, después lo que vence antes, y al final lo sin fecha."""
    return ({"atrasado": 0, "plazo": 1, "sinFecha": 2}[i["plazo"]], i["venceISO"] or "9", i["sector"], i["n"])
