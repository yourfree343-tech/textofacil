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
- `tests\prueba_novedades.py <carpeta>`: lo de la 1.1 (encabezado y pie, índice, navegación, autocorrección, copiar
  formato, ordenar, sombreado de celdas, propiedades, plantillas, .odt, voz). Debe terminar con `TODO OK`.
  `QTest.keyClicks` se cae (sale con 127, sin traza) si el texto lleva letras con tilde: usa solo ASCII.
- Las capturas en modo offscreen salen sin letras: para ver la interfaz real abre la ventana y usa `grab()`.
- Diagnóstico del .exe: `dist\TextoFacil\TextoFacil.exe --diagnostico salida.txt` (DOCX, ODT, TXT, MD, HTML, PDF, corrector).
- El .exe guarda los fallos en `%TEMP%\TextoFacil-error.txt`.
- Para comprobar un .docx en Word de verdad: Word está instalado en este PC; se puede abrir por COM (`Word.Application`)
  y exportar a PDF.

## Estructura (`textofacil/`)
- `editor.py`: `PageEdit` (QTextEdit con vista de páginas, listas, tablas, imágenes, menú contextual con ortografía).
- `docxio.py`: lector y escritor de .docx propios sobre python-docx (`Page` = tamaño, márgenes, número de página,
  `header`/`footer` = tres textos con {p} {n} {fecha}, `props` = propiedades del documento).
- `odtio.py`: lector y escritor de .odt propios (lxml; mismas cosas que `docxio`). El escritor de Qt («odf») no
  guarda títulos, página ni encabezado: no lo uses. Word abre los .odt: se comprueban por COM igual que los .docx.
  Word da «archivo corrompido» por cualquier atributo vacío o mal puesto (p. ej. `style:data-style-name=""`).
  Word no anida las listas en .odt: el nivel se saca de la sangría de listas seguidas.
- `headfoot.py`: dibuja encabezado y pie (editor, PDF e impresión) y los puntos del índice (Qt no dibuja líderes de
  tabulación). Las letras se dan en píxeles (`setPixelSize`): en puntos salen enormes en el PDF escalado.
- `templates.py` (plantillas), `speech.py` (voz de Windows, copiado de PDFácil).
- Índice: párrafos con `S.TOC_PROP` (nivel) y una tabulación derecha; en Word, estilos «toc N» con puntos.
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
