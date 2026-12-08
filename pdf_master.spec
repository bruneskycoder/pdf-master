# -*- mode: python ; coding: utf-8 -*-
# Receta de PyInstaller para PDFMaster.exe (solo para armar el ejecutable; el programa no la usa).
#   pyinstaller --noconfirm pdf_master.spec
# El motor PDF es un archivo que el programa escribe y corre con el propio ejecutable
# («PDFMaster.exe --motor ...»), así que PyInstaller no ve sus importaciones: se listan acá.
import os
import sys

from PyInstaller.utils.hooks import collect_all

datas, binaries, hiddenimports = [], [], []
for paquete in ("pymupdf", "PIL"):
    d, b, h = collect_all(paquete)
    datas += d
    binaries += b
    hiddenimports += h
# Los textos de licencia de terceros viajan dentro del .exe (los genera herramientas/licencias.py
# antes de armar; si el archivo no está, se arma igual).
if os.path.exists("LICENCIAS-TERCEROS.txt"):
    datas.append(("LICENCIAS-TERCEROS.txt", "."))
hiddenimports += ["io", "math", "itertools", "runpy", "json", "re"]
if sys.platform == "win32":
    hiddenimports += ["winreg"]

a = Analysis(
    ["pdf_master.pyw"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    excludes=["numpy", "matplotlib", "scipy", "pandas", "PyQt5", "PyQt6", "PySide2", "PySide6"],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="PDFMaster",
    debug=False,
    strip=False,
    upx=False,
    console=False,  # sin ventana de consola (el equivalente de --windowed)
    icon="docs/icono/pdf_master.ico",
)
