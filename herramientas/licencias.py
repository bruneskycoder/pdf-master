"""Arma LICENCIAS-TERCEROS.txt con los textos de licencia de lo que lleva PDFMaster.exe.

Uso:  python herramientas/licencias.py [archivo_de_salida]   (por defecto LICENCIAS-TERCEROS.txt)
Lee los metadatos instalados (importlib.metadata): para cada paquete junta el archivo de licencia
que traiga. Si no encuentra el texto, deja nombre, versión y la dirección de la licencia.
Las fuentes del tema retro salen de fuentes/LICENCIA-OFL.txt (el mismo texto que LICENSE-FUENTES).
"""
import sys
from importlib import metadata
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
# (nombre del paquete, licencia que declara el proyecto, dirección donde está el texto)
PAQUETES = [
    ("PyMuPDF", "GNU AGPL 3.0 (o licencia comercial de Artifex)", "https://www.gnu.org/licenses/agpl-3.0.html"),
    ("Pillow", "MIT-CMU (HPND)", "https://github.com/python-pillow/Pillow/blob/main/LICENSE"),
    ("PyInstaller", "GPL 2.0 con excepción para programas armados con él",
     "https://github.com/pyinstaller/pyinstaller/blob/develop/COPYING.txt"),
]
FUENTES = RAIZ / "fuentes" / "LICENCIA-OFL.txt"
PYMUPDF_FUENTE = "https://github.com/pymupdf/PyMuPDF"
MARCAS = ("licen", "copying", "notice", "authors")


def texto_de_licencia(dist):
    """Devuelve los textos de licencia que el paquete instaló junto a sus metadatos."""
    textos = []
    for f in dist.files or []:
        if not any(m in f.name.lower() for m in MARCAS):
            continue
        if f.name.lower().endswith((".py", ".pyc", ".so", ".pyd", ".dll")):
            continue
        try:
            t = dist.locate_file(f).read_text(encoding="utf-8", errors="replace").strip()
        except OSError:
            continue
        if t:
            textos.append((f.name, t))
    return textos


def seccion(nombre, licencia, url):
    try:
        dist = metadata.distribution(nombre)
    except metadata.PackageNotFoundError:
        return f"{nombre}\n  No estaba instalado al armar este archivo. Licencia: {licencia}.\n  Texto: {url}\n"
    version = dist.version
    encabezado = f"{dist.metadata['Name'] or nombre} {version}\n  Licencia: {licencia}\n  Texto: {url}\n"
    textos = texto_de_licencia(dist)
    if not textos:
        return encabezado + "  (El paquete no trae el texto de la licencia: está en la dirección de arriba.)\n"
    return encabezado + "".join(f"\n--- {n} ---\n{t}\n" for n, t in textos)


def generar():
    partes = [
        "LICENCIAS DE TERCEROS - PDF Master\n"
        "==================================\n\n"
        "El código de PDF Master es MIT (archivo LICENSE del repositorio). PDFMaster.exe incluye\n"
        "PyMuPDF, que es AGPL-3.0; por eso el ejecutable en conjunto se distribuye bajo AGPL-3.0.\n"
        "El código fuente completo está en https://github.com/bruneskycoder/pdf-master y el de\n"
        f"PyMuPDF en {PYMUPDF_FUENTE}.\n"
        "LibreOffice no viene dentro: el programa lo descarga de libreoffice.org (MPL 2.0).\n"
    ]
    partes += [seccion(*p) for p in PAQUETES]
    try:
        fuentes = FUENTES.read_text(encoding="utf-8").strip()
    except OSError:
        fuentes = ("Fuentes VT323 y Share Tech Mono, SIL Open Font License 1.1: "
                   "https://openfontlicense.org/open-font-license-official-text/")
    partes.append("Fuentes incluidas (VT323 y Share Tech Mono)\n\n" + fuentes + "\n")
    return ("\n" + "=" * 70 + "\n\n").join(partes)


if __name__ == "__main__":
    salida = Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "LICENCIAS-TERCEROS.txt"
    salida.write_text(generar(), encoding="utf-8", newline="\n")
    print(f"Escribí {salida}")
