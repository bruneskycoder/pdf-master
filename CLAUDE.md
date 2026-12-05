# CLAUDE.md — cómo se trabaja en este repositorio

Instrucciones para Claude Code. Quien dirige no programa profesionalmente: tiene nociones básicas de desarrollo web.

## Registro

- Español rioplatense, directo, sin relleno. Toda respuesta empieza con la palabra «Bruno» (si falta, el contexto se degradó).
- Antes de tocar mucho código, explicar el plan en pocas líneas. Ante una duda razonable, declarar el supuesto y avanzar.
- Estados de lo que se afirma: `VERIFIED` · `PARTIALLY VERIFIED` · `ASSUMED` · `BLOCKED`. Nunca afirmar sin evidencia.

## Qué es

`pdf_master.pyw`: un solo archivo, Python + tkinter, para Windows. Convierte Word y PowerPoint a PDF con LibreOffice, une PDF y trae herramientas básicas. Detalle para usuarios en `README.md`; historia en `CHANGELOG.md`.

## Reglas

1. **Un solo archivo de doble clic.** No partirlo sin decisión explícita; no exigir consola al usuario final.
   El tema moderno es el que se muestra en el portfolio: cualquier cambio de interfaz se revisa primero ahí.
2. **Toda tarea declara antes cómo se demuestra que terminó**, y el reporte cierra con lo que no se pudo comprobar. Cambios chicos y verificables.
3. **Antes de commitear:** `python -m pytest -q` (en Linux, con `xvfb-run -a`). Si se toca la interfaz, regenerar y mirar las capturas: `python tests/captura.py docs/capturas`.
4. **No agregar dependencias sin avisar.** Hoy: LibreOffice, PyMuPDF y Pillow (se instalan solos) y tkinterdnd2 (opcional).
5. **Textos de la interfaz y errores en español rioplatense**, claros para alguien no técnico. Sin botones ni textos de más.
6. **Anticipar Windows:** rutas con espacios y «ñ», archivos descargados bloqueados, permisos, antivirus, WinError 10060, distintos intérpretes de Python.
7. **Dos temas** (`"tema"` en la config; `cargar_tema` vuelca la paleta en las globales antes de armar la interfaz):
   - **Moderno (por defecto, el que se muestra).** Limpio y minimalista: claro u oscuro según Windows (`"apariencia"`: `auto` | `claro` | `oscuro`), fuente del sistema (Segoe UI), tarjetas con aire, **un único botón primario** relleno con el acento (`ACENTO`, azul `#3B5BDB` claro / `#7C93F5` oscuro), secundarios con borde suave, terciarios como texto. Nada de corchetes, mayúsculas sostenidas, emojis ni animaciones. Todo texto con contraste de 4,5:1 o más (lo mide `tests/test_tema.py`); si se cambia la paleta, hay que seguir pasándolo. Éxito `VERDE`, error `ROJO`, advertencia `AMBAR`.
   - **Retro (easter egg, escondido).** Estética de terminal de fósforo verde: verde fuerte (`ACENTO`) y entre corchetes `[ ASÍ ]` = lo que se toca; verde suave (`FG`, `GRIS`) = información; verde pálido (`VERDE`) = lo importante o verificado; ámbar (`AMBAR`) = advertencia; rojo = error. Nada de azules ni violetas. Texto con contraste de 4,5:1 o más. Fuentes VT323 (solo tamaños grandes) y Share Tech Mono; ninguna tiene flechas, recuadros ni bloques: usar «»», palabras, o dibujarlos en un canvas. Se activa con el código Konami o tipeando «fosforo»; no puede haber ninguna pista en la interfaz moderna.
8. **La sátira solo existe en el tema retro** (en moderno no se crea ni se programa nada de esto). **La sátira (clases `Guion`, `DrFosforo`, `Arranque`, `Teatro`, línea `SIS>`) no puede mentir:** cantidades, rutas y tiempos que aparezcan son los reales; no se inventan indicadores de CPU, memoria ni seguridad; lo verdadero se distingue a la vista (verde pálido, «PROGRESO REAL»); los errores reales van en lenguaje llano y nunca se disfrazan. Inspiración en Fallout y Matrix sin copiar nombres, interfaces ni recursos (nada de RobCo, Vault-Tec, Pip-Boy, katakana). La institución es propia: «Dirección de Conversión Documental». Tres niveles (en retro, `MÁS… » Efectos visuales`): completos (siempre por defecto, decisión del 2026-11-25), reducidos (sin movimiento) y apagados (modo serio, sin capa CRT). Los ataques falsos se resuelven solos en segundos, nunca escriben en el registro ni abren ventanas, y no aparecen mientras se trabaja. El PIN del arranque no es una clave: cualquier respuesta entra, no se guarda y el texto lo aclara. En el modo intrusión (`Hackeo`) la conversión real arranca al abrirlo y sigue aunque se salga con Esc; su «nivel de hackeo» no se llama progreso y el progreso real se muestra aparte. Destellos y apagones: como máximo tres por segundo (fotosensibilidad). El Dr. Fósforo es un personaje con guion local (no es una IA real ni usa internet), no habla en modo apagado y se silencia desde el menú.
9. **Repositorio público.** Nada de datos personales (nombres de usuario de Windows, rutas reales, ubicación, correos) en código, capturas, commits ni issues.
10. **Cómo trabaja Claude acá:** el código lo escribe un subagente con un modelo eficiente (Sonnet; Haiku para tareas mecánicas) y la sesión principal coordina, revisa y verifica. Decisión del 2026-11-25.

## Bugs que no hay que reintroducir

- Unir con solo PDF y subcarpeta: el directorio de salida se crea siempre (test `test_fusion_crea_la_carpeta_de_salida`).
- Porcentaje de compresión con el signo invertido: `(d/a - 1)*100` (test `test_comprimir_informa_el_signo_correcto`).
- Raya larga del pie: fuente incrustada con Unicode, no Helvetica básica ni cp1252 (test `test_pie_con_raya_y_acentos`).
- La config sigue en `~/.convertidor_word_pdf.json` aunque el programa se llame PDF Master: cambiarla borra las preferencias de quien actualiza.
