# Cambios

Formato: versión, qué cambia para quien lo usa y, aparte, lo técnico.

## 6.1 — 2026-12-07

**Para quien lo usa**

- **Ejecutable de Windows.** Se puede bajar `PDFMaster.exe` desde Releases y usarlo sin instalar Python (el `.pyw` sigue disponible). Es un solo archivo con ícono propio. Como no está firmado, Windows puede mostrar «Windows protegió su PC»: «Más información» » «Ejecutar de todas formas» (el README lo explica). El `.exe` no incluye arrastrar y soltar.
- **Ícono propio** en la ventana y en la barra de tareas (antes mostraba el de Python), también en las ventanas secundarias. Cambia junto con el tema.
- Las capturas del tema moderno del README salen ahora de Windows.
- Las ventanas quedan siempre dentro del área de trabajo, sin pisar la barra de tareas.
- **Licencias de terceros.** `PDFMaster.exe` incluye PyMuPDF (AGPL-3.0), así que el ejecutable se distribuye bajo AGPL-3.0 (el código del repositorio sigue siendo MIT, con el código fuente completo a la vista). Cada release adjunta `LICENCIAS-TERCEROS.txt`, que también va dentro del `.exe`.
- **Arrastrar y soltar ya no se instala solo.** Funciona si `tkinterdnd2` ya está instalado; si no, se usan los botones y el programa no lanza pip.
- **Verificación del instalador de LibreOffice más estricta.** Si no se puede bajar el archivo de verificación (SHA-256), el programa ya no instala en silencio: avisa y pide confirmación explícita; si la respuesta es no, abre libreoffice.org.
- La ventana «Carpetas automáticas» abrevia las rutas largas igual que la principal.

**Técnico**

- `herramientas/icono.py` dibuja el ícono con Pillow (sin recursos externos): `docs/icono/pdf_master.ico` (16 a 256 px, cada tamaño dibujado a su resolución, con un dibujo más simple a 16-24 px), `pdf_master.png` y la variante del otro tema. Los PNG de 64 y 32 px van incrustados en `ICONOS_B64`; `App._poner_icono` los aplica con `iconphoto(True, …)` y `cambiar_tema` los cambia. `declarar_app_id()` fija el `AppUserModelID` `PDFMaster.App` antes de crear la ventana (no hace nada fuera de Windows).
- Modo motor: congelado no hay un Python aparte, así que el motor PDF corre llamando al propio ejecutable (`PDFMaster.exe --motor <archivo> <cfg>`); `correr_motor()` lo despacha al inicio, antes de abrir tkinter. Sin consola puede no haber salida estándar: el resultado también se lee de un archivo (`PDFMASTER_SALIDA`). Congelado no se busca otro Python ni se instala nada con pip (PyMuPDF y Pillow vienen incluidos); si faltara algo, el mensaje manda a bajar el `.exe` de nuevo.
- Armado: `pdf_master.spec` (PyInstaller, `--onefile` sin consola, con `collect_all` de PyMuPDF y Pillow y los módulos que usa solo el motor). **PyInstaller es una dependencia solo de armado**, no del programa. `.github/workflows/publicar.yml` construye, prueba con `tests/humo_exe.py` (operaciones «info» y «img_preparar» a través del `.exe`) y publica el release al subir una etiqueta `v*`; `pruebas.yml` suma un trabajo que arma y prueba el `.exe` en cada push.
- `--motor` solo ejecuta `motor_pdf.py` dentro de la carpeta temporal del sistema (si no, sale con código 2). `guardar_config` y otros fallos silenciosos se anotan en `pdf_master_error.log`; los `except` ignorados llevan comentario con el motivo. pip instala `pymupdf>=1.24,<3` y `pillow>=10,<14`.
- CI: versiones fijadas (`==`), LibreOffice en Ubuntu para que `test_conversion.py` corra, cobertura informativa en Ubuntu/3.12; `publicar.yml` toma las notas de `docs/release-<versión>.md` o del CHANGELOG (`herramientas/notas_release.py`) y falla si `VERSION` no coincide con la etiqueta; `herramientas/licencias.py` genera `LICENCIAS-TERCEROS.txt`.
- Pruebas nuevas en `tests/test_exe.py` (modo motor sin abrir tkinter, nada de pip congelado, subproceso congelado, ícono y su cambio con el tema, `AppUserModelID`, generador del ícono).

## 6.0 — 2026-12-05

**Para quien lo usa**

- **Interfaz nueva, limpia y moderna, por defecto.** Fondo claro u oscuro según Windows (se puede forzar en `Más » Apariencia`), tipografía del sistema (Segoe UI), una zona de archivos con borde discontinuo donde arrastrar o elegir (con la lista limpia cuando ya hay archivos), tarjetas «Dónde guardar» y «Unir en un solo PDF», un único botón principal «Convertir a PDF» y una barra de progreso fina. Sin corchetes, sin mayúsculas sostenidas, sin animaciones. El registro queda oculto hasta tocar «Ver detalles».
- Las ventanas de Herramientas, Carpetas automáticas, Escáner, Lector de Markdown, Opciones del PDF y Eliminar páginas siguen el mismo lenguaje visual. El lector de Markdown usa letra proporcional (cuerpo en 11) y deja la monoespaciada solo para el código.
- **Todo lo anterior (terminal de fósforo verde, sátira, Dr. Fósforo, modo intrusión) se conserva intacto, pero escondido.** No hay ninguna pista en la interfaz. La elección del tema se guarda.
- Contraste de texto de 4,5:1 o más en todos los pares de colores, claro y oscuro (medido en las pruebas).
- **Nítido en pantallas con escala 125/150 % y diseño que se adapta a la escala.** En Windows el programa se declara consciente de la escala de pantalla (antes Windows lo estiraba y el texto salía borroso), y todas las medidas del tema moderno (filas, márgenes, casillas, barra de progreso, ventanas) crecen con ella. La ventana arranca con la tabla mostrando al menos 6 filas enteras y la fila de acciones a la vista, y su mínimo garantiza 3 filas (en pantallas muy bajas con escala alta, lo que entre).
- **Nunca contenido cortado en pantallas bajas (1024×768, 1366×768, escala alta).** Si el alto no alcanza, las tarjetas se desplazan como una página con una barra fina (solo cuando hace falta; la rueda no actúa sobre la tabla) y el encabezado y la fila «Ver detalles / Convertir» quedan fijos. La tabla nunca baja de 2 filas (3 desde 600 px lógicos de alto de pantalla).

**Técnico**

- Temas: `cargar_tema(cfg)` vuelca la paleta (`PALETAS`: `retro`, `claro`, `oscuro`) en las variables globales antes de armar la interfaz; claves de configuración `tema` (`moderno` por defecto o `retro`) y `apariencia` (`auto`, `claro`, `oscuro`). `windows_usa_tema_oscuro()` lee `AppsUseLightTheme` con `winreg` (biblioteca estándar; fuera de Windows, claro). La barra de título de Windows es oscura solo con la apariencia oscura.
- `App.cambiar_tema(nombre)` cancela las tareas programadas, destruye el contenido y las ventanas secundarias, reconstruye con `_construir()` y conserva archivos, rangos, opciones, registro y estado del trabajo. En moderno no se crean `Guion`, `DrFosforo`, `Arranque`, `Teatro`, `Hackeo` ni `PantallaCRT`, ni se programa nada de la sátira (`efectos` queda en «apagados» sin tocar la preferencia guardada), y convertir llama directo a `_iniciar`.
- Tema moderno: tema ttk propio hijo de `clam` (no contamina al retro), casillas y opciones dibujadas con imágenes suavizadas (`_pixel_indicador`), `BarraFina` (4 px), `ZonaSoltar` (borde discontinuo en canvas), `tx()` para sacar corchetes y mayúsculas de los textos compartidos con el retro.
- Modo escondido: el código Konami o tipear «fosforo» (fuera de los campos de texto) activan el retro con una transición de encendido de CRT (`TransicionCRT`, ~600 ms medidos con el reloj); en retro, el mismo código, «moderno» o `Más » Volver al modo normal` vuelven sin animación. El Dr. Fósforo tiene tres frases nuevas (`HALLAZGO`).
- Pruebas: fixture `app_moderno` y `tests/test_tema.py` (tema por defecto, ausencia de lo satírico, contraste WCAG, apariencia con `winreg` simulado, código escondido, cambio de tema, ventanas secundarias). El fixture `app` pasa a crear la ventana en retro. `tests/captura.py` saca las capturas modernas y, tras la transición, las retro (ahora con prefijo `retro_`, más `retro_transicion.png`).
- Escala: `declarar_dpi()` (`SetProcessDpiAwareness(1)`, con `SetProcessDPIAware` de reserva) antes de crear la ventana; `ESCALA` = `tk scaling` / (96/72), mínimo 1.0, y `px(n)` para las medidas. El alto de fila de la tabla sale de la métrica de la fuente; las casillas se dibujan al tamaño escalado. El tema retro, de píxeles fijos, se queda en 96 ppp (`px` es la identidad). Las pruebas fuerzan la escala con `App.ESCALA_FORZADA` (1.0, 1.25 y 1.5); la suite pasa con la pantalla virtual a 96, 120 y 144 ppp.
- Colores de éxito y advertencia del claro oscurecidos (`#1B7F45` y `#A85400`) para llegar a 4,5:1 sobre el fondo.

## 5.7 — 2026-11-27

**Para quien lo usa**

- **El escáner detecta mejor la hoja.** Ya no se confunde si la parte de arriba está en sombra, si la hoja toca el borde de la foto, si está girada o en perspectiva, o si el fondo tiene textura. Si no logra distinguir la hoja, lo avisa en la línea de estado y toma la foto entera.
- **Sin restos de mesa en los bordes**: las esquinas se ajustan al borde real de la hoja con precisión de menos de un píxel y se recorta un margen mínimo, así el resultado no trae la línea oscura que a veces quedaba arriba o a la izquierda.
- **Endereza solo**: después de corregir la perspectiva, gira el documento hasta que los renglones quedan horizontales (hasta 8 grados) y recorta el borde sobrante. Si no hay texto suficiente, no gira.
- **«Aclarar» se parece más a CamScanner**: papel blanco parejo aunque haya sombra fuerte, tinta bien negra y los sellos de color (azul, violeta, rojo) siguen siendo de color.
- **`[ CREAR PDF ]` abre «OPCIONES DEL PDF»**: tamaño (A4, Carta, Oficio / Legal o el de la foto), orientación (automática, vertical u horizontal), márgenes (sin margen o 1 cm), rango de fotos (todas o por ejemplo `1-3,5`, validado contra la cantidad de fotos), marca de agua de texto en diagonal (gris y translúcida, `COPIA` por defecto), calidad (Alta, Media o Liviana) y «Enderezar automáticamente». `[ GUARDAR PDF ]` pide dónde guardar. Se recuerdan las últimas opciones (claves `esc_*` de la configuración; el rango no se recuerda). La elección de tamaño de página que estaba abajo en la ventana del escáner pasó al diálogo.

**Técnico**

- `detectar_hoja_info(im)` devuelve `(esquinas, metodo, puntaje)` con método `"bordes"` (Sobel + Hough en Python puro, dos familias de líneas casi horizontales y casi verticales, combinaciones 2+2 de los mejores picos, el borde de la imagen cuenta como lado), `"mascara"` (brillo relativo al entorno, Otsu, componente más grande, huecos rellenos, envolvente convexa y mejor cuadrilátero) o `"completa"`. `detectar_hoja` sigue devolviendo solo las esquinas; `op_img_preparar` agrega `"metodo"` a cada foto. En una foto de 4000x3000 la detección tarda unos 0,3 s.
- `estimar_inclinacion` / `enderezar_imagen` (perfil de proyección, -8 a +8 grados, afinado de a 0,1); `op_img_procesar` acepta `enderezar` (por defecto verdadero), `lado_max` y `calidad`, y devuelve `angulo`. En blanco y negro el umbral se aplica después de girar.
- `op_img_pdf` acepta `tamano`, `orientacion`, `margen_cm` y `marca` (la clave vieja `pagina` sigue sirviendo). La marca usa la fuente incrustada con Unicode, como el pie.
- Clase `OpcionesPDF` y función `rango_paginas`. Imágenes sintéticas compartidas por las pruebas y las capturas en `tests/sinteticas.py` (nada de fotos reales). Capturas: `escaner.png` nueva y `escaner_opciones.png`.

## 5.6 — 2026-11-27

**Para quien lo usa**

- **Nuevo personaje: el Dr. Fósforo**, una «IA» científica chiflada que vive en el fósforo de la pantalla desde 1987. Saluda según la hora y el día reales, comenta lo que hacés (archivos agregados, conversión, tiempo real al terminar, escáner, Markdown, PIN equivocado, el mensaje oculto), cuenta «experimentos» y te habla si pasan 2, 5 o 15 minutos sin que toques nada. A veces le contesta a la burocracia después de un falso ataque. Habla en la línea `DR.FÓSFORO>` (verde pálido) y, de vez en cuando, en un globo abajo a la derecha que se va solo a los 7 segundos o con un clic.
- Es un guion local: no es una IA real y no usa internet. Los números, nombres y tiempos que dice son los reales; ante un error real lo dice en serio. No habla en modo apagado, mientras se trabaja, con una pantalla de efectos encima ni con un mensaje real abierto; entre dos frases deja al menos 20 s (salvo errores y fin del trabajo) y entre dos globos 90 s.
- `MÁS… » Efectos visuales » Dr. Fósforo (la IA del sótano)` lo silencia sin tocar el resto. Se guarda como `"doctor"` en la configuración (el archivo sigue siendo el mismo).

**Técnico**

- Clases `GuionDoctor` (hereda de `Guion`, así que usa `sacar` sin repetir), `GloboDoctor` (canvas con ojo que parpadea, sin glifos) y `DrFosforo` (`reaccionar(evento, **datos)`, `saludar`, `latido`, `globo`). Estilos `SisDr.TLabel` y `SisDrP.TLabel`.
- `decir(..., doctor=True)`; `App.ultima_accion` (teclas y clics) para el reposo; los mensajes y diálogos reales de `tkinter` quedan envueltos con un contador (`_MODALES`) para que el doctor calle mientras haya uno abierto.
- Pruebas nuevas en `tests/test_doctor.py`; el fixture `app` de `tests/test_gui.py` arranca con el doctor apagado para no mezclar sus comentarios al azar con las demás pruebas. Captura nueva: `docs/capturas/doctor.png`.

## 5.5 — 2026-11-27

**Para quien lo usa**

- **Lector de Markdown** (`MÁS… » Abrir un Markdown (.md)`). También se abre solo si agregás o arrastrás un `.md` a la ventana principal (no entra a la lista de conversión). Muestra títulos, listas, tareas, tablas, citas, código, enlaces y negrita o cursiva con la estética de la terminal. Tiene `[Buscar]` (Enter salta a la siguiente coincidencia), `[A-]` y `[A+]`, `[Recargar]` y una línea con las palabras y líneas reales del archivo.
- Los enlaces `http(s)` se abren en el navegador; los que apuntan a otro `.md` se abren en el mismo lector. Las imágenes no se cargan: se muestra `[imagen: descripción]`.
- `[ EXPORTAR A PDF ]` arma un PDF A4 para imprimir (fondo blanco, texto negro) y respeta «Abrir el resultado al terminar».
- Se lee como UTF-8 y, si no sirve, como cp1252 (Windows); el pie dice cuál se usó.
- **Modo intrusión:** ahora la conversión real arranca en el acto y el simulador se abre encima. Un bloque verde aparte, «PROGRESO REAL», muestra el avance verdadero; el «nivel de hackeo» sigue siendo decorado. Esc o `[ SALIR DEL MODO INTRUSIÓN ]` salen sin cancelar nada. Al terminar, la página avisa con el tiempo real (o con los errores, en rojo) y Enter la cierra.

**Técnico**

- Parser propio sin dependencias: `markdown_a_bloques` (segmentos para un `tk.Text`) y `markdown_a_html` (con escape), sobre los mismos bloques. Ninguna entrada tira excepción.
- Operación `md_pdf` en el worker PDF: `pymupdf.Story` + `DocumentWriter`, márgenes de 50 pt, guardado con `.part`.
- Clase `LectorMD` y acción `markdown` en `Guion` (con versión llana para el modo apagado).
- `Hackeo` ya no recibe callback: `antes_de_convertir` lo abre y arranca la conversión; no se crea `Teatro` mientras la página está abierta y se crea al salir si la conversión sigue.

## 5.4 — 2026-11-27

**Para quien lo usa**

- **Escáner de fotos a PDF** (`MÁS… » Escanear fotos a PDF`), un reemplazo local de CamScanner. Agregás fotos (JPG, PNG, BMP, TIF o WEBP), el programa detecta la hoja y marca las cuatro esquinas; las arrastrás si no acertó, o tocás `[Detectar bordes]` o `[Toda la hoja]`.
- Cuatro modos: *Original*, *Aclarar* (saca sombras y blanquea el papel), *Blanco y negro* y *Gris*, con opción de aplicarlo a todas las fotos. `[Rotar]` gira la hoja y `[Ver resultado]` muestra cómo queda antes de guardar.
- `[ CREAR PDF ]` arma el PDF (página A4 o del tamaño de la foto) sin congelar la ventana, con el avance real en una línea de estado. Respeta «Abrir el resultado al terminar».
- Las fotos HEIC de iPhone no se leen: el programa lo dice y pide exportarlas como JPG.
- Pillow se instala solo, igual que PyMuPDF, la primera vez que se usa el escáner.

**Técnico**

- El motor PDF suma `img_preparar`, `img_procesar` e `img_pdf` (Pillow se importa recién ahí). La búsqueda e instalación de Python se generaliza en `python_con(modulos, ...)`; `pdf_op` pide PyMuPDF y Pillow solo para las operaciones `img_*`.
- Perspectiva con `Image.transform` y un sistema 8x8 resuelto por eliminación gaussiana en Python puro; detección de la hoja con umbral de Otsu y extremos de `x+y` y `x-y`; «aclarar» divide por el fondo con tablas logarítmicas (Pillow no divide imágenes).
- Clase nueva `Escaner` (ventana) y acción `escaner` en `Guion` (con su versión llana para el modo apagado). La ventana no importa Pillow: muestra PNG con `tk.PhotoImage`.
- 94 pruebas (más 1 salteada), 20 de ellas del escáner: solver, detección, modos, PDF, subproceso real y ventana completa.

## 5.3 — 2026-11-25

**Para quien lo usa**

- **Modo intrusión** antes de convertir (con efectos completos): un simulador de hacker. Cualquier tecla escribe código ficticio con colores y los nombres reales de tus archivos; Enter arranca la conversión real, Esc vuelve sin convertir, y hay un botón para convertir sin jugar.
- **Fallas de pantalla:** desgarros, pérdida de sincronía y apagones de 70 ms, en reposo, en el modo intrusión y mientras convierte. Como máximo tres destellos por segundo.
- **El vidrio se nota más:** ahora son dos capas. Vidrio más marcado, con reflejo diagonal y la barra que baja lenta, y un marco casi opaco con las esquinas curvas.

**Técnico**

- Clases nuevas `Hackeo` y `codigo_de_intrusion`; `PantallaCRT` pasa a dos capas (`ALFA_VIDRIO` 0,32 y `ALFA_MARCO` 0,92) con `desgarro`, `sincronia` y `apagon`, y un tope de destellos.
- Las líneas rojas del simulador esperan al fin de la línea de código para no cortarla.
- 75 pruebas (la de las capas corre solo en Windows y verifica que ni el centro ni una esquina se coman los clics).

## 5.2 — 2026-11-25

**Para quien lo usa**

- **Siempre arranca con los efectos completos** (antes, si Windows tenía apagado «Mostrar animaciones», arrancaba en *Reducidos* y no se veía ni el arranque ni la pantalla de trabajo). Se cambia en `MÁS… » Efectos visuales`.
- **PIN de operador** al final del arranque. Abajo, en rojo, el sistema confiesa cuál es porque está hackeado desde 1994. Cualquier respuesta entra; no es una clave real y no se guarda.
- **Ataques falsos cada tanto:** destello rojo, encabezado corrompido y alarma en `SIS>`, que se resuelve sola a los dos segundos con un chiste. Nunca escriben en el registro.
- **Fallas rojas** que se recuperan en el acto durante la pantalla de trabajo, y un sector de arranque «dañado» en el arranque.
- **Capa de vidrio CRT en Windows** sobre toda la ventana: líneas de barrido, esquinas oscuras (curvatura insinuada), parpadeo y destellos. No recibe clics ni foco.
- Más comentarios en reposo, y más seguido (cada 18 a 45 segundos).

**Técnico**

- Clase nueva `PantallaCRT`: ventana en capas con color transparente, `-alpha` y `WS_EX_TRANSPARENT`; sigue a la principal.
- Corregido: un mensaje nuevo en `SIS>` no cortaba el tipeo del anterior, que seguía escribiendo encima (y en rojo, si el nuevo era una alarma).
- 67 pruebas (la de la capa corre solo en Windows).

## 5.1 — 2026-11-25

**Para quien lo usa**

- Terminal de **fósforo verde** sobre negro, con líneas de barrido, halo en los títulos y marco doble en el encabezado. Ámbar solo para advertencias, rojo para errores.
- Personalidad de burocracia informática: secuencia de arranque, línea `SIS>` que comenta cada acción con los números reales, comentarios ocasionales cuando el programa está quieto, microinterferencias raras y un mensaje oculto.
- Botones entre corchetes, que se «decodifican» al pasar el mouse. Barra de progreso de bloques.
- La pantalla de trabajo muestra expediente, subprocesos absurdos, el bloque **PROGRESO REAL** con su propia barra y, al final, el tiempo real de ejecución.
- Encabezado con datos reales: reloj, espacio libre en el disco de destino y estado de LibreOffice.
- Menú `MÁS… » Efectos visuales`: completos, reducidos o apagados (modo serio). Respeta «Mostrar animaciones» de Windows.
- Atajos: `Ctrl+O` agregar, `Ctrl+Enter` convertir, `Esc` ocultar efectos.

**Técnico**

- Clases nuevas: `Guion` (textos sin repetir hasta agotar), `BarraSegmentada` (misma interfaz que `ttk.Progressbar`), `Encabezado`, `Arranque`. `Teatro` rediseñado.
- 61 pruebas: suman modos de efectos, que el guion use los datos reales, modo serio sin sátira, arranque, barra, decodificación de botones y mensaje oculto.
- La preferencia vieja `"efectos": false` sigue valiendo (equivale a *Apagados*).

## 5.0 — 2026-11-24

**Para quien lo usa**

- Nuevo nombre: **PDF Master**. El archivo pasa a llamarse `pdf_master.pyw`; tus preferencias se conservan.
- Interfaz nueva, retro de terminal de fósforo: texto ámbar, lo que se puede tocar en cian, tipografías pixel incluidas en el mismo archivo.
- La pantalla se ordena en tres pasos numerados: elegir archivos, dónde se guardan, convertir.
- El menú «Más» pasa a ser el botón **MÁS…** arriba a la derecha.
- En pantallas bajas (notebooks) la lista se achica y el resto queda visible; al abrir el registro o las opciones de unir, la ventana crece sola si hay lugar.
- El registro marca en verde lo que salió bien y en rojo lo que falló; si algo falló, se abre solo al terminar.
- Efectos de carga satíricos estilo película de hackers (lluvia de caracteres y frases grandilocuentes). La línea «PROGRESO REAL» es lo único que informa; un clic los oculta y `"efectos": false` en las preferencias los apaga.
- **Corregido:** el pie de página imprimía la raya larga (—) como un punto (·). Ahora sale bien, con acentos y comillas tipográficas.

**Técnico**

- 52 pruebas automáticas (pytest): motor, motor PDF, conversión real con LibreOffice e interfaz. Corren en Windows y Linux con Python 3.12 y 3.14.
- El pie usa una fuente incrustada con Unicode y recortada a los caracteres usados (unos 15 KB por PDF unido).
- El registro de errores al abrir pasa a `pdf_master_error.log`.

## 4 y anteriores — sin fecha registrada

Resumen reconstruido de la conversación en la que se hizo:

- **v4:** pantalla única minimalista; elegir dónde se guardan los PDF con vista previa de la ruta; herramientas y carpetas automáticas en un menú «Más».
- Herramientas PDF (dividir, comprimir, eliminar páginas con miniaturas) y carpetas automáticas.
- Unir PDF con página en blanco tras documentos impares, total par, pie con `[PAGINA]`, `[TOTAL]` y `[ARCHIVO]`; enviar a PDFsam; abrir el resultado al terminar.
- PowerPoint además de Word.
- LibreOffice como único motor, con instalación automática (MSI oficial verificado con SHA-256; si falla, winget; si falla, la página de descarga).
- **Corregidos en el camino:** la unión fallaba con solo PDF y subcarpeta («no se pudo crear `PDF\Fusionado.pdf.part`»); el porcentaje de compresión salía con el signo invertido; la raya larga del pie salía como «?».
- Primera versión: un script que convertía `.docx` a PDF con `docx2pdf`.
