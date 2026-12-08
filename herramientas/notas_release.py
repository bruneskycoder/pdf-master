"""Escribe las notas de un release y comprueba que la versión coincida con la etiqueta.

Uso:  python herramientas/notas_release.py <etiqueta, por ejemplo v6.1> [archivo_de_salida]
- Falla (código 1) si VERSION en pdf_master.pyw no es la de la etiqueta.
- Las notas salen de docs/release-<versión>.md; si no existe, de la sección «## <versión>»
  del CHANGELOG.md. Si tampoco está, falla.
"""
import re
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent


def version_del_programa():
    m = re.search(r'^VERSION\s*=\s*"([^"]+)"', (RAIZ / "pdf_master.pyw").read_text(encoding="utf-8"), re.M)
    return m.group(1) if m else None


def seccion_del_changelog(version):
    texto = (RAIZ / "CHANGELOG.md").read_text(encoding="utf-8")
    m = re.search(rf"^## {re.escape(version)}\b.*?$(.*?)(?=^## |\Z)", texto, re.M | re.S)
    return m.group(1).strip() if m else None


def notas(etiqueta):
    version = etiqueta[1:] if etiqueta.startswith("v") else etiqueta
    actual = version_del_programa()
    if actual != version:
        raise SystemExit(f"La etiqueta es {etiqueta} pero VERSION en pdf_master.pyw es {actual!r}.")
    archivo = RAIZ / "docs" / f"release-{version}.md"
    if archivo.exists():
        return archivo.read_text(encoding="utf-8")
    texto = seccion_del_changelog(version)
    if not texto:
        raise SystemExit(f"No hay docs/release-{version}.md ni sección «## {version}» en CHANGELOG.md.")
    return f"## PDF Master {version}\n\n{texto}\n"


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    salida = Path(sys.argv[2]) if len(sys.argv) > 2 else RAIZ / "notas-release.md"
    salida.write_text(notas(sys.argv[1]), encoding="utf-8", newline="\n")
    print(f"Escribí {salida}")
