# <img src="docs/icono/pdf_master.png" width="64" height="64" align="center" alt=""> PDF Master

> **In English:** a one-file desktop tool (Python + tkinter, no installer) that batch-converts Word and PowerPoint to PDF with LibreOffice, merges PDFs (with blank pages after odd-length documents, for double-sided printing), splits, compresses and removes pages, scans photos of sheets into PDFs, and reads Markdown. Clean light/dark interface that follows Windows. The PDF engine runs in a separate process and the whole thing is tested with pytest on Windows and Linux CI. Built with Claude Code; the interface is in Spanish.

![PDF Master: ventana principal](docs/capturas/moderno_principal.png)

Convertí tus Word y PowerPoint a PDF de a muchos por vez y, si querés, unilos en un solo archivo listo para imprimir o entregar. Es un único archivo: lo ponés donde quieras y lo abrís con doble clic.

| Sin archivos | Modo oscuro | Mientras convierte |
|---|---|---|
| ![Zona de archivos vacía](docs/capturas/moderno_vacia.png) | ![Apariencia oscura](docs/capturas/moderno_oscuro_principal.png) | ![Progreso de la conversión](docs/capturas/moderno_trabajando.png) |

## Qué hace

- **Convierte** Word (`.doc`, `.docx`) y PowerPoint (`.ppt`, `.pptx`) a PDF, de a muchos por vez.
- **Une** todo en un solo PDF. Puede agregar una página en blanco después de cada documento con páginas impares, para que al imprimir doble faz cada trabajo empiece en una hoja nueva. También puede numerar las páginas con un pie.
- **Elige qué páginas usar** de cada archivo al unir (doble clic en la columna «Páginas a usar»).
- **Escanea fotos a PDF** (`Más » Escanear fotos a PDF`), como CamScanner pero en tu PC: detecta la hoja en cada foto (por sus bordes, también con sombra o si la hoja toca el borde de la foto), te deja ajustar las cuatro esquinas, la endereza y la deja con los renglones horizontales, la limpia (aclarar deja el papel parejo y blanco, la tinta negra y conserva el color de los sellos; también blanco y negro o gris) y arma el PDF con las opciones que elegís: tamaño (A4, Carta, Oficio o el de la foto), orientación, márgenes, qué fotos incluir, marca de agua y calidad. Las fotos no salen de tu computadora.
- **Lee archivos Markdown** (`Más » Abrir un Markdown`, o arrastrando un `.md`): los muestra con formato, busca texto, cambia el tamaño de letra y los exporta a PDF para imprimir. No carga imágenes ni ejecuta nada.
- **Guarda los PDF** donde digas: junto al original, en una subcarpeta «PDF» o en otra carpeta. Antes de convertir te muestra dónde van a quedar.
- En el menú **Más**: dividir, comprimir y eliminar páginas (con miniaturas); carpetas automáticas que procesan solas lo que les pongas; enviar los PDF a PDFsam; y la apariencia (automática, clara u oscura).

| Escáner de fotos | Lector de Markdown |
|---|---|
| ![Escáner de documentos](docs/capturas/moderno_escaner.png) | ![Lector de Markdown](docs/capturas/moderno_markdown.png) |

Atajos: `Ctrl+O` agrega archivos y `Ctrl+Enter` convierte.

## Descargar

Entrá a [**Releases**](../../releases/latest) y bajá una de las dos opciones:

- **`PDFMaster.exe`** (recomendada): un solo archivo, sin instalar Python. Guardalo donde quieras y abrilo con doble clic.
- **`pdf_master.pyw`**: el mismo programa como archivo de Python, para quien ya tiene Python 3 (ver abajo).

**Si Windows muestra «Windows protegió su PC»:** el `.exe` no está firmado digitalmente, y Windows lo avisa con todo programa nuevo sin firma. No significa que tenga algo malo. Tocá **«Más información»** y después **«Ejecutar de todas formas»**. Algunos antivirus también lo marcan por error (pasa con los programas armados con PyInstaller); si no querés dejar una excepción, usá el `.pyw` con Python, que es texto legible.

## Cómo usarlo

**Con `PDFMaster.exe`** alcanza con abrirlo. **Con `pdf_master.pyw`** necesitás Windows 10 u 11 y Python 3 instalado desde [python.org](https://www.python.org/downloads/) (la instalación normal ya trae lo necesario).

1. Descargá el archivo desde [Releases](../../releases/latest) y guardalo donde quieras (del `.pyw` también sirve el botón «Download raw file»).
2. Abrilo con doble clic.
3. En la ventana:
   1. **Elegí los archivos** con «Elegir archivos» o arrastrándolos a la zona de archivos.
   2. **Elegí dónde se guardan.**
   3. Tocá **Convertir a PDF**. Al terminar se abre el resultado.

**La primera vez** el programa prepara solo lo que le falta, y avisa antes:

- **LibreOffice** (gratis, unos 350 MB) para convertir Word y PowerPoint. Lo descarga de la página oficial y Windows pide permiso de administrador: elegí «Sí». Si ya lo tenés, lo usa.
- **El componente PDF** (PyMuPDF) para unir, dividir y comprimir. Se instala con Python en un minuto. *(El `.exe` ya lo trae.)*
- **El componente de imágenes** (Pillow) para escanear fotos. Se instala solo la primera vez que usás el escáner. *(El `.exe` ya lo trae.)*
- **Arrastrar y soltar** funciona si tenés instalado `tkinterdnd2` (`python -m pip install tkinterdnd2`); el programa ya no lo instala por su cuenta. Sin eso se usan los botones. *(El `.exe` no lo incluye.)*

Para unir PDF que ya tenés no hace falta LibreOffice: agregalos, tildá «Unir en un solo PDF» y convertí.

## Si algo no funciona

| Qué pasa | Qué hacer |
|---|---|
| El doble clic no abre nada | Clic derecho en el archivo › Abrir con › Python. Si Python no aparece en la lista, instalalo (o reinstalalo) desde python.org. |
| Un archivo falla y los demás no | Suele estar abierto en Word o PowerPoint, tener contraseña o estar dañado. Cerralo y convertí solo ese de nuevo. «Ver detalles» dice cuál fue. |
| Archivos bajados de WhatsApp o del correo fallan | Windows los marca como descargados. Clic derecho › Propiedades › tildá «Desbloquear» › Aceptar. |
| No descarga LibreOffice (por ejemplo, error 10060) | Es la conexión o un firewall. El programa ofrece abrir la página de descarga para instalarlo a mano; después volvé a abrir PDF Master. |
| El antivirus frena la instalación | Permitila esa única vez, o instalá LibreOffice a mano desde libreoffice.org. |
| «No pude preparar el componente PDF» | Abrí «Símbolo del sistema» y escribí `python -m pip install pymupdf`. Es lo único que puede pedir consola. |
| El programa no abre y muestra un error | El detalle queda en `pdf_master_error.log`, en tu carpeta de usuario. Abrí un *issue* con ese texto. |

## Qué guarda en tu PC

- Tus preferencias en `.convertidor_word_pdf.json`, en tu carpeta de usuario (conserva el nombre de versiones anteriores): carpeta, opciones de unión, apariencia y tema.
- Dos fuentes incluidas en `%LOCALAPPDATA%\PDF Master\fuentes`, registradas solo para este programa: no se instalan en Windows. La interfaz usa las fuentes de Windows.
- Nada más. No envía tus archivos a ningún lado: todo se procesa en tu PC. Solo se conecta a internet para descargar LibreOffice (documentfoundation.org) y los componentes de Python (pypi.org), y solo si faltan.

## Cómo está hecho

Un solo archivo (`pdf_master.pyw`, a propósito: se baja y se abre con doble clic), ordenado en capas:

- **Motor sin interfaz.** `filtrar_archivos`, `destino_pdf`, `convertir_lote`, `trabajo`… son funciones comunes, sin tkinter, que reciben un `emit(tipo, dato)` para informar. La ventana solo las llama desde un hilo y lee una cola cada 150 ms, así nunca se congela.
- **El motor PDF corre en un subproceso.** El código de PyMuPDF y del escáner (`CODIGO_PDF`) se ejecuta con cualquier Python de la PC que tenga los módulos y devuelve JSON por la salida estándar. Así el programa funciona aunque se abra con un Python sin PyMuPDF, y una operación que se cuelga se corta por tiempo sin tirar la ventana.
- **Temas.** La interfaz tiene una paleta por tema que se vuelca en variables globales *antes* de armarla (`cargar_tema`); `App.cambiar_tema` guarda la elección, reconstruye la ventana y conserva la lista de archivos, los rangos y las opciones. El tema moderno sigue la apariencia de Windows (claro u oscuro, leída del registro) y todos sus pares de texto y fondo superan el contraste 4,5:1 de la pauta WCAG: una prueba lo mide con la fórmula oficial. La casilla, la opción redonda y la barra de progreso se dibujan a mano (con bordes suaves) porque las del tema base de tkinter no se ven actuales.
- **Pruebas y CI.** Más de 200 pruebas (motor, PDF, escáner con imágenes sintéticas, Markdown, interfaz y temas) corren en Windows y Linux con Python 3.12 y 3.14 en cada cambio (GitHub Actions; en Linux con pantalla virtual). Las capturas de este README las genera `tests/captura.py`.

Decisiones técnicas que salieron de problemas reales:

- **El motor viaja en un archivo, no en la línea de comandos.** La 5.7 pasaba el código del motor con `python -c`, y Windows corta la línea de comandos en 32.767 caracteres: el motor ya era más largo y todo fallaba en silencio. Ahora se escribe a un archivo temporal y se ejecuta ese archivo.
- **LibreOffice como único motor de conversión.** Las primeras versiones usaban Word por automatización (`docx2pdf`, `pywin32`) y fallaban según con qué Python se abriera el programa. LibreOffice en modo sin ventana no depende de eso. Se lo llama de a 10 archivos, con un perfil temporal, y si un archivo falla se reintenta solo con una copia de nombre simple.
- **El escáner es local.** No hay forma oficial de usar CamScanner desde otro programa (consultado el 2026-11-27) y habría que subir las fotos de los documentos a un servidor ajeno. Usa Pillow en el mismo proceso aparte: detecta la hoja (bordes con Sobel y transformada de Hough sobre una versión chica de la foto, con una máscara de brillo como alternativa), endereza por perfil de proyección, corrige la perspectiva resolviendo el sistema de ecuaciones a mano (sin numpy) y saca sombras dividiendo por el fondo desenfocado.
- **La configuración conserva su nombre viejo** (`.convertidor_word_pdf.json`): cambiarlo borraría las preferencias de quien actualiza.
- **Sin dependencias de más.** Solo LibreOffice, PyMuPDF y Pillow (se instalan solos, con versiones acotadas) y, opcional, tkinterdnd2 (lo instalás vos) para arrastrar y soltar. El tema claro/oscuro usa `winreg`, de la biblioteca estándar.

No programo profesionalmente: construyo con [Claude Code](https://claude.com/claude-code), y como no reviso el código línea por línea, la confianza sale de las pruebas automáticas y de usarlo con mis propios trabajos. Las decisiones de producto fueron mías (convertir por lotes, unir con página en blanco si el documento es impar, como hacía a mano en PDFsam; que fuera un solo archivo de doble clic sin consola); Claude escribió el código, las pruebas y esta documentación, y fue verificando cada cambio.

## Qué no se verificó

- **El aspecto en tu PC.** Las capturas del tema moderno de este README las saca la integración continua en Windows (pantalla de 1024x768, escala 100 %); las del tema retro son de Linux. No se miró a ojo la apariencia oscura ni la barra de título oscura de Windows 10/11, y la lectura del registro para elegir claro u oscuro se probó con un registro simulado, no con un Windows real cambiando de modo. La nitidez con escala de pantalla del 125 o 150 % se probó forzando la escala en Linux; la declaración de «consciente de DPI» de Windows no se probó en un Windows real.
- **El `.exe` en una PC real.** Se arma y se prueba en la integración continua (el motor PDF y el de imágenes responden), pero no se probó la ventana completa con un Windows limpio ni con cada antivirus.
- **Arrastrar y soltar**, y que **PDFsam** reciba los archivos que le manda el programa.
- **La instalación de LibreOffice** en una PC limpia con permisos de administrador.
- **El escáner** se probó con fotos sintéticas (hoja torcida, con sombra, en perspectiva, con sellos, sobre fondo oscuro o con ruido), no con fotos reales de cámara: la detección automática puede fallar con fondos claros o cargados, y para eso están las esquinas arrastrables y «Toda la hoja». Las fotos HEIC de iPhone no se leen: hay que exportarlas como JPG.
- **La compresión** se probó con PDF sintéticos: cuánto reduce un PDF real con fotos depende del archivo.

Si encontrás un error, abrí un [issue](../../issues) con lo que dice «Ver registro».

## Para desarrollar

```bash
python -m pip install pytest pymupdf pillow
python -m pytest -q
```

En Linux, las pruebas de interfaz necesitan pantalla: `xvfb-run -a python -m pytest -q`. La prueba de conversión real se saltea si LibreOffice no está instalado. Para regenerar las capturas: `python tests/captura.py docs/capturas`.

El ícono se dibuja con Pillow: `python herramientas/icono.py` genera `docs/icono/`. El ejecutable se arma con PyInstaller (solo para armar, el programa no lo necesita): `python -m pip install pyinstaller` y `python -m pyinstaller --noconfirm pdf_master.spec`; `python tests/humo_exe.py dist/PDFMaster.exe` lo prueba. Al subir una etiqueta `v…`, `.github/workflows/publicar.yml` hace todo eso y publica el release.

El código está en un solo archivo, en este orden: motor sin interfaz (`filtrar_archivos`, `destino_pdf`, `convertir_lote`, `trabajo`…), el motor PDF que corre aparte (`CODIGO_PDF`), carpetas automáticas (`Vigilante`), la interfaz (`App`, `DialogoPaginas`, `Escaner`, `LectorMD`) y las fuentes embebidas.

## Licencias

- **Código de este repositorio:** [MIT](LICENSE). © 2026 Bruno Gutiérrez ([@bruneskycoder](https://github.com/bruneskycoder)).
- **Fuentes incluidas:** VT323 y Share Tech Mono, bajo SIL Open Font License 1.1 ([fuentes/LICENCIA-OFL.txt](fuentes/LICENCIA-OFL.txt)).
- **`PDFMaster.exe`:** incluye PyMuPDF, que es AGPL-3.0 (o licencia comercial de Artifex), así que el ejecutable en conjunto se distribuye bajo **AGPL-3.0**. El código fuente completo está en este repositorio (el código propio es MIT, que es compatible con la AGPL). Cada release adjunta `LICENCIAS-TERCEROS.txt` con los textos de PyMuPDF, Pillow y las fuentes, y el mismo archivo va dentro del `.exe`. `python herramientas/licencias.py` lo genera.
- **Lo que el programa descarga o instala aparte** tiene su propia licencia: LibreOffice (MPL 2.0, se baja de libreoffice.org) y tkinterdnd2 (MIT, opcional). Con el `.pyw`, PyMuPDF (AGPL-3.0) y Pillow (MIT-CMU) se instalan con pip y no viajan con el repositorio.
- PDFsam es un programa aparte, sin vínculo con este proyecto.

---

Hay algo escondido. Una pista: los clásicos nunca mueren.

<details>
<summary>Spoiler</summary>

**Se activa con el código Konami** (arriba, arriba, abajo, abajo, izquierda, derecha, izquierda, derecha, `B`, `A`) o **tipeando la palabra «fosforo»** con la ventana principal en foco (fuera de los campos de texto). Una animación corta de encendido de monitor da paso al modo retro; para volver, el mismo código, la palabra «moderno» o `Más » Volver al modo normal`. La elección queda guardada.

![Encendido del monitor, a mitad de camino](docs/capturas/retro_transicion.png)

PDF Master se ve como una terminal de fósforo verde de 1987, de una dependencia pública que se toma demasiado en serio y está siempre al borde del colapso: la «Dirección de Conversión Documental».

- **Al abrirlo** hace una secuencia de arranque y te pide un PIN de operador. Abajo, en rojo, te dice cuál es: «LO SABEMOS PORQUE EL SISTEMA ESTÁ HACKEADO DESDE 1994». Cualquier respuesta entra.
- **La línea `SIS>`** comenta cada cosa que hacés («MESA DE ENTRADAS: 3 EXPEDIENTES RECIBIDOS. SE LABRÓ ACTA.»).
- **Cada tanto, un ataque falso:** la pantalla destella en rojo, el encabezado se corrompe y aparece una alarma («UN VIRUS INTENTA CONVERTIR SUS PDF EN WORD»). Dos segundos después se resuelve sola («BLOQUEADO. ACÁ SE CONVIERTE EN UN SOLO SENTIDO.»).
- **Al tocar convertir, el «MODO INTRUSIÓN»:** la conversión real arranca en el acto y, encima, se abre un simulador de hacker. Apretás cualquier tecla y la pantalla escribe código sofisticado (C, Python, assembler y SQL de la burocracia, con los nombres reales de tus archivos adentro), con «ACCESO DENEGADO», *kernel panics* y la pantalla fallando. Un bloque verde aparte, **PROGRESO REAL**, muestra el avance verdadero; el «nivel de hackeo» en ámbar es decorado. **Esc** o `[ SALIR DEL MODO INTRUSIÓN ]` salen sin cancelar nada (la conversión sigue con su pantalla de trabajo); al terminar, la página avisa con el tiempo real y **Enter** la cierra.
- **Mientras convierte,** la pantalla se llena de lluvia de caracteres y subprocesos solemnes que no hacen nada («[PROC 0720] FINGIENDO QUE TODO ESTO ES NECESARIO»), con alguna falla roja que se recupera en el acto.
- **La pantalla está al borde de la falla:** desgarros horizontales, pérdida de sincronía vertical y apagones de una fracción de segundo, cada uno con su comentario («SE GOLPEÓ EL MONITOR. SEÑAL RECUPERADA.»). Nunca más de tres destellos por segundo, por las personas fotosensibles.
- **El Dr. Fósforo:** una «IA» científica chiflada que vive en el fósforo de la pantalla desde 1987. Es entusiasta, distraída, te quiere y está en rivalidad con la Dirección, que lo considera «personal no autorizado». Comenta con voseo lo que hacés (en la línea `DR.FÓSFORO>`, en verde pálido, distinta de la `SIS>`), hace «experimentos» que salen mal sin romper nada y, de vez en cuando, aparece con un globo abajo a la derecha que se va solo o con un clic. **No es una IA real:** es un guion local, sin internet. Los números y tiempos que menciona son los verdaderos, y ante un error real te habla en serio. Calla en el modo apagado y mientras se trabaja; para silenciarlo sin tocar el resto, destildá `MÁS… » Efectos visuales » Dr. Fósforo (la IA del sótano)`.
- **En Windows,** un vidrio de monitor viejo cubre toda la ventana: líneas de barrido, un reflejo diagonal, la barra clara que baja lenta, y un marco con las esquinas curvas casi negras. Son dos capas que no reciben clics: se trabaja igual que sin ellas.

Es sátira, y está hecha para no confundir:

- **Lo real se distingue a la vista.** En el arranque, las verificaciones verdaderas (fuentes, LibreOffice, preferencias, espacio en disco) van en verde claro y el resto en verde apagado. En la pantalla de trabajo, lo único verdadero es el bloque **PROGRESO REAL** y el tiempo de ejecución del final. En el encabezado, el reloj, el espacio libre y el estado de LibreOffice son reales; el número de sesión es decorativo.
- **Las cantidades de la línea `SIS>` son las verdaderas**: si dice 3 expedientes, agregaste 3 archivos.
- **Los errores nunca se disfrazan.** Los avisos y las preguntas importantes salen en ventanas normales de Windows, en lenguaje llano. Los ataques falsos se resuelven solos y nunca escriben en el registro, que es solo de lo real.
- **El PIN no es una clave:** no se guarda ni se envía. No escribas ahí ninguna contraseña tuya.
- **Siempre arranca con todo encendido,** y se puede bajar el volumen en `MÁS… » Efectos visuales`: *Completos*, *Reducidos* (sin movimiento, la sátira queda quieta) o *Apagados* (modo serio: sin sátira, sin animación y sin capa de vidrio). La elección queda guardada. `Esc` saltea el arranque y oculta la animación del momento.

| PIN de operador | Modo intrusión | Mientras convierte |
|---|---|---|
| ![PIN de operador](docs/capturas/retro_pin_respuesta.png) | ![Simulador de hacker](docs/capturas/retro_hackeo.png) | ![Pantalla de trabajo](docs/capturas/retro_trabajando.png) |

![Ventana principal en modo retro](docs/capturas/retro_principal.png)

**La capa de vidrio** (solo Windows) se prueba en la integración continua, pero no con dos monitores, con escalas de pantalla distintas, ni al arrastrar la ventana rápido (puede quedar un instante atrás). Las capturas son de Linux, donde la capa no existe.

</details>
