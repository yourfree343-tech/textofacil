# TextoFácil

Procesador de textos para Windows, al estilo de Word. Editor: Agencia Daga (no poner nombres de personas en la app).
Hermano de PDFácil (`..\editor-pdf`) y FotoFácil (`..\fotofacil`): misma base (tema, iconos, actualizador, instalador).
Toda la interfaz va en español. Python 3.11 + PySide6 + python-docx + comtypes.

## Comandos
- Ejecutar: `.venv\Scripts\python main.py [documento]`
- Compilar: `.venv\Scripts\python build.py` → `dist\TextoFacil\TextoFacil.exe` y `dist\TextoFacil-<versión>-instalador.exe`.
- Pruebas: `tests\prueba_auto.py <carpeta>` (sin pantalla; `PYTHONIOENCODING=utf-8`). Debe terminar con `TODO OK`.
  Usa `TEXTOFACIL_INI` (ajustes) y cambia `LOCALAPPDATA` (recuperación) para no tocar lo real.
  `TEXTOFACIL_SIN_CORRECTOR=1` arranca sin el corrector de Windows.
- Las capturas en modo offscreen salen sin letras: para ver la interfaz real abre la ventana y usa `grab()`.
- Diagnóstico del .exe: `dist\TextoFacil\TextoFacil.exe --diagnostico salida.txt` (DOCX, ODT, TXT, MD, HTML, PDF, corrector).
- El .exe guarda los fallos en `%TEMP%\TextoFacil-error.txt`.
- Para comprobar un .docx en Word de verdad: Word está instalado en este PC; se puede abrir por COM (`Word.Application`)
  y exportar a PDF.

## Estructura (`textofacil/`)
- `editor.py`: `PageEdit` (QTextEdit con vista de páginas, listas, tablas, imágenes, menú contextual con ortografía).
- `docxio.py`: lector y escritor de .docx propios sobre python-docx (`Page` = tamaño, márgenes, número de página).
- `styles.py`: estilos de párrafo (`STYLES`), equivalentes a los de Word; la clave va en la propiedad `STYLE_PROP` del bloque.
- `fileio.py`: abrir/guardar todos los formatos, PDF e impresión (`render_pages`).
- `main_window.py` (ventana, barras, recuperación en `%LOCALAPPDATA%\TextoFacil\recuperacion`), `dialogs.py`.
- `spell.py`: corrector de Windows (ISpellChecker por COM), copiado de PDFácil.
- `theme.py`, `icons.py`, `updater.py`: de la base común.

## Reglas del núcleo (no las rompas)
- Paginación: el QTextDocument lleva `pageSize` con alto y los márgenes en el marco raíz (`docxio.frame_margins`).
  QTextEdit borra el alto al recalcular: se repone en `PageEdit._fix_page`. Unidades: 96 px por pulgada.
- `frame_margins` no debe marcar el documento como modificado ni dejar un paso de deshacer en uno recién abierto.
- PySide6 6.12: compara enumeraciones con su enumeración (`brush.style() != Qt.NoBrush`, nunca `!= 0`);
  `setLineHeight` pide el tipo como entero (`S.LH_PROPORTIONAL`); la alineación se lee con `S.align_name`
  (AlignLeft|AlignAbsolute se confunde con AlignRight); **no uses `QTextCharFormat.fontFamily()`**: revienta el proceso
  si el formato no tiene familia (usa `fontFamilies()`).
- Las imágenes son recursos `img://<uuid>.png` del documento; al copiar el documento hay que copiar los recursos
  (`fileio.print_copy`).
- Actualizaciones: la comprobación va en un hilo de Python daemon (con QThread, cerrar mientras buscaba
  hacía que Windows matara el proceso con 0xC0000409).

## Publicación
- Repositorio previsto: https://github.com/yourfree343-tech/textofacil (`GITHUB_REPO` en `__init__.py`).
- No cambiar: el AppId del instalador, `QSettings("TextoFacil", "TextoFacil")` y el ProgId `TextoFacil.Documento`.
- Commits firmados como «Agencia Daga» con el correo noreply de GitHub (como en PDFácil). Sin datos personales.
