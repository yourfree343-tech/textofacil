![TextoFácil](docs/banner.png)

# TextoFácil

Procesador de textos para Windows 10 y 11, de **Agencia Daga**. Abre y guarda documentos de Word (.docx).

![TextoFácil en tema claro](docs/captura.png)

## Instalar
1. Descarga `TextoFacil-<versión>-instalador.exe` de la página de [versiones](../../releases/latest).
2. Ábrelo. Si Windows muestra «Windows protegió su PC», pulsa **Más información > Ejecutar de todas formas**
   (el instalador no lleva firma de código).
3. Se instala para tu usuario, sin permisos de administrador.

El programa busca actualizaciones al iniciarse (se puede desactivar en el menú Ayuda).

## Qué hace
- **Páginas de verdad:** ves las hojas con su tamaño y márgenes (A4, A5, Carta…, vertical u horizontal),
  saltos de página, y **encabezado y pie de página** (número de página, «Página X de Y», fecha y texto).
- **Formato:** estilos (Título, Títulos 1-3, Cita, Código…), fuente, tamaño, negrita, cursiva, subrayado,
  tachado, superíndice y subíndice, color y resaltado, alineación, interlineado, sangrías.
- **Listas** con viñetas y numeradas, con subniveles (Tab y Mayús+Tab).
- **Tablas** (añadir y quitar filas y columnas, combinar celdas), **imágenes** (pegar, insertar, cambiar tamaño),
  **enlaces**, símbolos y fecha.
- **Índice automático** con puntos y números de página, y **panel de navegación** por títulos.
- **Plantillas:** carta, currículum, informe, factura y acta de reunión.
- **Ortografía** en español con el corrector de Windows, mientras escribes y con F7, y **autocorrección**
  (mayúscula al empezar la frase, ©, →, …).
- Copiar formato, ordenar párrafos, color de fondo de celdas, tablas sin bordes.
- **Leer en voz alta** y **dictar** con las voces y el dictado de Windows.
- Buscar y reemplazar, contar palabras, pegar sin formato, propiedades del documento, pantalla completa.
- **Archivos:** abre y guarda Word (.docx) y OpenDocument (.odt, el de LibreOffice); guarda también en texto,
  Markdown y página web; exporta a PDF e imprime. Lo que se guarda se abre en Word, LibreOffice y Google Docs.
- Copia automática cada minuto: si el programa o el equipo se cierran de golpe, ofrece recuperar el documento.
- Varios documentos en pestañas, tema claro y oscuro:

![TextoFácil en tema oscuro](docs/captura_oscuro.png)

### Lo que todavía no hace
Notas al pie, comentarios, control de cambios, cuadros de texto, imágenes en el encabezado, zoom y
documentos con varias secciones. Si un .docx o un .odt tiene algo de esto, TextoFácil lo avisa al abrirlo.

## Desarrollo
Python 3.11 + PySide6 + python-docx + comtypes (corrector de Windows).

```
py -3.11 -m venv .venv
.venv\Scripts\pip install pyside6 python-docx comtypes truststore pyinstaller pillow
.venv\Scripts\python main.py
```

- Compilar el programa y el instalador: `.venv\Scripts\python build.py` (necesita Inno Setup 6:
  `winget install JRSoftware.InnoSetup`).
- Pruebas: `.venv\Scripts\python tests\prueba_auto.py <carpeta>` y `tests\prueba_novedades.py <carpeta>`
  (deben terminar con `TODO OK`).

### Publicar una versión nueva
1. Sube `__version__` en `textofacil/__init__.py` y añade sus novedades en `NOVEDADES.md`.
2. `.venv\Scripts\python build.py`
3. Haz commit y push.
4. `.venv\Scripts\python publicar.py`: crea la versión en GitHub con el instalador.

© 2026 Agencia Daga
