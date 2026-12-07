## PDF Master 6.1

Ahora se puede usar **sin instalar Python**: bajá `PDFMaster.exe` y abrilo con doble clic. Tiene ícono propio, en la ventana y en la barra de tareas.

### Descargas

- **`PDFMaster.exe`** (recomendado): un solo archivo, trae todo menos LibreOffice, que el programa te ofrece instalar la primera vez si hace falta para convertir Word y PowerPoint.
- **`pdf_master.pyw`**: el programa en un solo archivo, para quien ya tiene Python 3 en Windows.
- **`LICENCIAS-TERCEROS.txt`**: las licencias de lo que lleva el `.exe`.

### Licencia

El código de este repositorio es MIT. `PDFMaster.exe` incluye PyMuPDF (AGPL-3.0), así que el ejecutable en conjunto se distribuye bajo AGPL-3.0; el código fuente completo está en el repositorio. Los textos de las licencias de PyMuPDF, Pillow y las fuentes están en **`LICENCIAS-TERCEROS.txt`** (adjunto al release y dentro del `.exe`).

### Si Windows lo frena

El `.exe` no está firmado digitalmente, así que Windows puede mostrar **«Windows protegió su PC»**. No quiere decir que tenga algo malo: pasa con todo programa nuevo sin firma. Para abrirlo, tocá **«Más información»** y después **«Ejecutar de todas formas»**.

Algunos antivirus marcan por error («falso positivo») los ejecutables armados con PyInstaller. Si te pasa y no querés excepciones, usá la alternativa: el `.pyw` con Python, que es texto plano y se puede leer entero.

### Qué cambia

- Ejecutable de Windows con ícono propio; el ícono cambia en la ventana y en la barra de tareas.
- Las capturas del README se sacan ahora desde Windows.
- Las ventanas quedan siempre dentro del área de trabajo (sin pisar la barra de tareas).
- Arrastrar y soltar ya no se instala solo: funciona si `tkinterdnd2` está instalado.
- Si no se puede verificar el instalador de LibreOffice, el programa pregunta antes de ejecutarlo (y lo más seguro es bajarlo de libreoffice.org).

El detalle completo está en [CHANGELOG.md](https://github.com/bruneskycoder/pdf-master/blob/main/CHANGELOG.md).
