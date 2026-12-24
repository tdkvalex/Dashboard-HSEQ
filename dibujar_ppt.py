#!/usr/bin/env python3
"""
Dibuja las PPT a imágenes para mirarlas antes de enviar.

    python3 dibujar_ppt.py                 las tres del corte
    python3 dibujar_ppt.py <archivo.pptx>  una sola

`verificar_suite.py` calcula desde la geometría si algo se sale, se tapa o se
monta; esto es lo otro: ver la lámina. Deja hojas de contacto de seis láminas en
una carpeta temporal nueva y escribe la ruta. No forma parte de la entrega.

Necesita LibreOffice Impress y pdftoppm. Carlito y Caladea ocupan lo mismo que
Calibri y Cambria, así que el corte de línea es el que se verá en PowerPoint:
    apt-get install -y libreoffice-impress poppler-utils \\
        fonts-crosextra-carlito fonts-crosextra-caladea
"""
import shutil
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from verificar_suite import PPTS

POR_HOJA = 6


def dibujar(pptx, base):
    from PIL import Image
    d = Path(tempfile.mkdtemp(prefix=pptx.stem + "_", dir=base))
    subprocess.run(["soffice", f"-env:UserInstallation=file://{d}/lo", "--headless",
                    "--convert-to", "pdf", "--outdir", str(d), str(pptx)],
                   capture_output=True, timeout=150)
    pdf = d / (pptx.stem + ".pdf")
    if not pdf.exists():
        return f"✕ {pptx.name}: LibreOffice no la convirtió (¿falta libreoffice-impress?)"
    subprocess.run(["pdftoppm", "-r", "80", "-png", str(pdf), str(d / "lamina")], check=True)
    laminas = sorted(d.glob("lamina-*.png"))
    for k in range(0, len(laminas), POR_HOJA):
        ims = [Image.open(f) for f in laminas[k:k + POR_HOJA]]
        w, h = ims[0].size
        hoja = Image.new("RGB", (2 * (w + 8), -(-len(ims) // 2) * (h + 8)), "#444")
        for i, im in enumerate(ims):
            hoja.paste(im, ((i % 2) * (w + 8), (i // 2) * (h + 8)))
        hoja.save(d / f"hoja_{k // POR_HOJA + 1}.png")
    return f"✓ {pptx.name}: {len(laminas)} láminas → {d}/hoja_*.png"


def main():
    faltan = [x for x in ("soffice", "pdftoppm") if not shutil.which(x)]
    if faltan:
        sys.exit(f"Falta {' y '.join(faltan)}: ver la cabecera de este archivo.")
    ppts = [Path(a).resolve() for a in sys.argv[1:]] or [p for p in PPTS if p.exists()]
    base = tempfile.mkdtemp(prefix="ppt_")
    with ThreadPoolExecutor(len(ppts)) as ex:
        for linea in ex.map(lambda p: dibujar(p, base), ppts):
            print(linea)


if __name__ == "__main__":
    main()
