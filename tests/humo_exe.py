"""Prueba de humo del ejecutable congelado: PDFMaster.exe responde en modo motor.

Uso:  python tests/humo_exe.py <ruta_al_ejecutable>
Arma un PDF y una foto en el momento y pide por el mismo camino que usa el programa
(pdf_op con sys.frozen simulado y el propio ejecutable como motor): «info» (PyMuPDF) e
«img_preparar» (Pillow). Sale con 0 si ambos responden bien, con 1 si no.
"""
import importlib.machinery
import importlib.util
import sys
import tempfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent


def cargar_programa():
    ruta = RAIZ / "pdf_master.pyw"
    cargador = importlib.machinery.SourceFileLoader("pdf_master", str(ruta))
    spec = importlib.util.spec_from_loader("pdf_master", cargador)
    modulo = importlib.util.module_from_spec(spec)
    cargador.exec_module(modulo)
    return modulo


def main(exe):
    import pymupdf
    from PIL import Image, ImageDraw
    pm = cargar_programa()
    exe = str(Path(exe).resolve())
    if not Path(exe).is_file():
        print("no existe el ejecutable:", exe)
        return 1
    tmp = Path(tempfile.mkdtemp(prefix="humo_"))
    doc = pymupdf.open()
    for i in range(3):
        doc.new_page().insert_text((72, 72), f"humo p{i + 1}")
    pdf = tmp / "prueba.pdf"
    doc.save(str(pdf))
    doc.close()
    foto = tmp / "foto.png"
    im = Image.new("RGB", (400, 300), (60, 60, 60))
    ImageDraw.Draw(im).rectangle((50, 40, 350, 260), fill=(240, 240, 235))
    im.save(foto)

    # mismo camino que el programa congelado: es_exe() y sys.executable apuntan al exe
    pm.es_exe = lambda: True
    sys.executable = exe
    fallas = []
    r = pm.pdf_op({"op": "info", "rutas": [str(pdf)]}, lambda *a: print("log:", a), timeout=180)
    print("info:", r)
    if r.get("info", {}).get(str(pdf), {}).get("paginas") != 3:
        fallas.append("info no devolvió 3 páginas")
    r = pm.pdf_op({"op": "img_preparar", "rutas": [str(foto)], "dir": str(tmp / "vistas")},
                  lambda *a: print("log:", a), timeout=180)
    print("img_preparar:", r)
    fotos = r.get("fotos") or [{"error": r.get("error", "sin respuesta")}]
    if "error" in fotos[0] or "esquinas" not in fotos[0]:
        fallas.append("img_preparar falló")
    for f in fallas:
        print("FALLA:", f)
    print("OK" if not fallas else "HUMO FALLÓ")
    return 1 if fallas else 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
