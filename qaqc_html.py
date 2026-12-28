"""Pone los datos de un módulo dentro de su index.html.

Los datos van en el propio HTML, y no en un .js aparte, para que el panel siga
siendo UN archivo portable. Los cuatro scripts traían su copia de esta función.

Van sin sangría: con ella, un tercio del peso del bloque eran espacios. El JSON
suelto (`datos_*.json`) sí la conserva, porque es el que se lee y se compara.
"""
import json


def inyectar(ruta_html, bloque, const, datos, script, avisos):
    """Reemplaza el bloque `bloque` («DATOS», «TALABRE»…). False si no se pudo,
    con el motivo en `avisos`; el HTML queda como estaba."""
    ini, fin = f"<!-- === {bloque}:INICIO ===", f"<!-- === {bloque}:FIN === -->"
    if not ruta_html.exists():
        avisos.append(f"No se encontró {ruta_html.name}; solo se escribió el JSON.")
        return False
    html = ruta_html.read_text(encoding="utf-8")
    i, f = html.find(ini), html.find(fin)
    if i == -1 or f == -1 or f < i:
        avisos.append(f"No se encontraron las marcas {bloque} en {ruta_html.name}; "
                      f"el panel quedó con los datos anteriores.")
        return False
    # «</» dentro de un texto cerraría el <script> antes de tiempo.
    js = json.dumps(datos, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    ruta_html.write_text(f"{html[:i]}{ini} (bloque generado por {script} — no editar a mano) -->\n"
                         f"<script>\nconst {const} = {js};\n</script>\n{html[f:]}", encoding="utf-8")
    return True
