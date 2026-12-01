# Convierte las PDF de previsualizacion a PNG para poder revisarlas visualmente
import os
import pymupdf

PREVIEW_DIR = os.path.join(os.environ.get("TEMP", "."), "previas_calendario")

for nombre in sorted(f for f in os.listdir(PREVIEW_DIR) if f.endswith(".pdf")):
    ruta = os.path.join(PREVIEW_DIR, nombre)
    doc = pymupdf.open(ruta)
    for i, pagina in enumerate(doc):
        pix = pagina.get_pixmap(matrix=pymupdf.Matrix(2.2, 2.2))
        salida = os.path.join(PREVIEW_DIR, nombre.replace(".pdf", f"_{i + 1}.png"))
        pix.save(salida)
        print(salida)
    doc.close()
