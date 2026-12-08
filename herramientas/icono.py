"""Genera el ícono de PDF Master con Pillow (sin recursos externos ni fuentes).

Uso:  python herramientas/icono.py [carpeta_de_salida]
Crea  docs/icono/pdf_master.ico (16 a 256 px), pdf_master.png (256) y pdf_master_retro.png (64).
Cada tamaño se dibuja a su resolución (con supermuestreo) y los chicos usan un dibujo más simple
para que se vean nítidos.
"""
import sys
from pathlib import Path

from PIL import Image, ImageDraw

TAMANOS_ICO = (16, 20, 24, 32, 40, 48, 64, 128, 256)
ACENTO = "#3B5BDB"
HOJA_ATRAS = "#DDE3F8"
BLANCO = "#FFFFFF"
RETRO_FONDO = "#050B05"
RETRO_VERDE = "#33FF66"
RETRO_TENUE = "#1E9A3E"
SUPER = 8  # supermuestreo


def _poligono_hoja(x0, y0, x1, y1, f):
    return [(x0, y0), (x1 - f, y0), (x1, y0 + f), (x1, y1), (x0, y1)]


def dibujar(tamano, retro=False):
    """Devuelve la imagen RGBA del ícono a `tamano` px."""
    s = tamano * SUPER
    chico = tamano <= 32
    minimo = tamano <= 24
    img = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)

    def u(v):  # coordenada unitaria » píxeles
        return v * s

    margen = 0.02 if minimo else (0.03 if chico else 0.04)
    radio = 0.22
    caja = (u(margen), u(margen), u(1 - margen), u(1 - margen))
    if retro:
        d.rounded_rectangle(caja, radius=u(radio), fill=RETRO_FONDO,
                            outline=RETRO_VERDE, width=max(1, round(u(0.035))))
    else:
        d.rounded_rectangle(caja, radius=u(radio), fill=ACENTO)

    # hojas: la de atrás arriba a la izquierda, la de adelante abajo a la derecha
    if minimo:
        atras = (0.14, 0.10, 0.68, 0.76)
        frente = (0.30, 0.24, 0.86, 0.92)
        pliegue = 0.20
        sep = 0.05
    elif chico:
        atras = (0.20, 0.14, 0.66, 0.72)
        frente = (0.34, 0.28, 0.80, 0.88)
        pliegue = 0.16
        sep = 0.03
    else:
        atras = (0.22, 0.15, 0.64, 0.72)
        frente = (0.35, 0.27, 0.79, 0.87)
        pliegue = 0.14
        sep = 0.02
    ancho_trazo = max(1, round(u(0.03)))

    if retro:
        d.polygon([(u(x), u(y)) for x, y in _poligono_hoja(*atras, 0.0)],
                  fill=RETRO_FONDO, outline=RETRO_TENUE, width=ancho_trazo)
        pf = _poligono_hoja(*frente, pliegue)
        d.polygon([(u(x), u(y)) for x, y in pf], fill=RETRO_FONDO,
                  outline=RETRO_VERDE, width=ancho_trazo)
        x0, y0, x1, y1 = frente
        d.polygon([(u(x1 - pliegue), u(y0)), (u(x1 - pliegue), u(y0 + pliegue)),
                   (u(x1), u(y0 + pliegue))], outline=RETRO_VERDE, width=ancho_trazo)
        color_linea = RETRO_VERDE
    else:
        d.rectangle([u(atras[0]), u(atras[1]), u(atras[2]), u(atras[3])], fill=HOJA_ATRAS)
        # un filo del color del fondo separa las dos hojas
        x0, y0, x1, y1 = frente
        borde = _poligono_hoja(x0 - sep, y0 - sep, x1 + sep, y1 + sep, pliegue + sep)
        d.polygon([(u(x), u(y)) for x, y in borde], fill=ACENTO)
        d.polygon([(u(x), u(y)) for x, y in _poligono_hoja(x0, y0, x1, y1, pliegue)], fill=BLANCO)
        d.polygon([(u(x1 - pliegue), u(y0)), (u(x1 - pliegue), u(y0 + pliegue)),
                   (u(x1), u(y0 + pliegue))], fill=HOJA_ATRAS)
        color_linea = ACENTO

    # renglones simulados (sin letras: a 16 px no se leerían)
    x0, y0, x1, y1 = frente
    ini, fin = x0 + 0.06, x1 - 0.06
    if minimo:
        renglones = [(0.60, fin), (0.76, fin - 0.12)]
        grosor = 0.10
    elif chico:
        renglones = [(0.56, fin), (0.70, fin - 0.12)]
        grosor = 0.065
    else:
        renglones = [(0.52, fin), (0.63, fin), (0.74, fin - 0.12)]
        grosor = 0.04
    for y, hasta in renglones:
        d.rounded_rectangle((u(ini), u(y - grosor / 2), u(hasta), u(y + grosor / 2)),
                            radius=u(grosor / 2), fill=color_linea)
    return img.resize((tamano, tamano), Image.LANCZOS)


def generar(salida):
    salida = Path(salida)
    salida.mkdir(parents=True, exist_ok=True)
    imagenes = {t: dibujar(t) for t in TAMANOS_ICO}
    base = imagenes[256]
    resto = [imagenes[t] for t in TAMANOS_ICO if t != 256]
    base.save(salida / "pdf_master.ico", format="ICO",
              sizes=[(t, t) for t in TAMANOS_ICO], append_images=resto)
    base.save(salida / "pdf_master.png")
    dibujar(64, retro=True).save(salida / "pdf_master_retro.png")
    return salida


if __name__ == "__main__":
    raiz = Path(__file__).resolve().parent.parent
    destino = Path(sys.argv[1]) if len(sys.argv) > 1 else raiz / "docs" / "icono"
    print("ícono generado en", generar(destino))
