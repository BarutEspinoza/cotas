# Cotas / Dimensions — traspaso para Claude Code

Responde siempre en **español** al usuario (lo ha pedido explícitamente). Código y comentarios del proyecto en español.

## Qué es
Aplicación de escritorio (Tkinter, Windows) que ayuda a **inspeccionar planos de proveedores**. Abre uno o varios PDF, detecta las cotas (dimensiones), las marca sobre el plano con una **etiqueta con nomenclatura + flecha**, y genera:
- un **Word** (`<nombre>.docx`) con el plano marcado, una tabla de mediciones rastreable por ID y bloques propios (textos/imágenes), y
- un **PDF marcado** (`<nombre> - plano.pdf`).

Contexto del usuario: ingeniero de producto; prepara reportes de liberación de componentes / modificación de producto para proveedores. Antes lo hacía a mano en PowerPoint. Quiere que sirva para **cualquier plano**, no solo uno.

Archivos: `cotas.py` (todo el código), `plantilla/` (portada y logo Taurus del reporte), `.github/workflows/exe-windows.yml` (compila `Cotas.exe` con PyInstaller en Windows, con Tesseract incluido en `tesseract/` junto al exe; se descarga como artefacto `Cotas-Windows`), `Arrancador.bat` (crea `.venv`, instala `requirements.txt`, instala Tesseract con winget si falta, lanza la app), `requirements.txt`, `tests/`.

## Nomenclatura (decisión del usuario: "alguna nomenclatura" porque hay muchas cotas parecidas)
Prefijo por tipo + consecutivo por tipo, en orden de lectura, **único en todo el lote**:
`L##` lineal · `D##` diámetro · `R##` radio · `A##` ángulo · `T##` rosca. Cada tipo tiene color (`KINDS`). La tabla incluye **Zona** (cuadrícula A–F filas × 1–8 columnas). Notas técnicas: `N##`.
Si al editar una cota cambia su tipo, se renumera (`next_label`).

## Estructura de `cotas.py` (en orden)
1. **Nomenclatura / parseo**: `KINDS`, `DIMENSION`, `SPEC`, `clean_value`, `value_of`, `kind_of`, `parse_spec`, `zone_of`, `number_marks`, `next_label`, `general_tolerances`, `tolerance_for` (toma la tolerancia general del plano si la cota no trae; las filas con tolerancia general llevan `*`).
2. **Detección**: `find_tesseract` (PATH + rutas de Windows), `detect(page, executable, area)`.
   - Texto seleccionable del PDF primero (`page.get_text`), filtrado con `in_cell` para ignorar cuadro de rótulo y tablas.
   - Luego **visión por componentes**: `text_groups` borra líneas largas (Hough) y agrupa glifos; `read_group` endereza cada grupo (`minAreaRect`), prueba 0°/180°, reconoce **`Ø` y `±` por forma** (`symbol_of`, huecos y barras), y manda solo los tramos de dígitos a Tesseract (`run_tesseract`, whitelist `SEGMENT_CHARACTERS`).
3. **Etiquetas**: `connect`, `layout` (coloca etiqueta evitando dibujo y otras etiquetas; respeta `Mark.manual`), `annotate` (dibuja sobre el PDF).
4. **Notas técnicas**: `Sheet`, `text_lines`, `parse_notes`, `detect_notes`, `read_note_area`.
5. **Reporte (plantilla Taurus)**: constantes `TEMPLATE_*`, colores `HEADER_BLUE`/`BAND_BLUE`/`BORDER_BLUE`; `footer_text`, `cover_pages`, `styled_table`/`styled_row`, `legend`, `brand_header`, `brand_footer`, `status_cell` (lista Released/Rejected/Pending/Fix to Released), `Block`, `default_blocks`, `sync_blocks`, `table_rows`, `export` (Word + PDF marcado).
   - Formato tomado de `taurus-template-ing.pdf` (2026-12-02): carta vertical; sección 1 = portada a página completa (plantilla o PDF del usuario) sin márgenes; sección 2 = encabezado (logo + "Engineering & Innovation / Product Evaluation"), pie "<iniciales> - <DÍA, D DE MES DE AAAA> –>" + número de página desde 1.
   - Por hoja: "Measurements" + tabla (ID, 2D Drawing, Tolerance, Min, Max, Physical dimension, Status, Comments; mínimo 16 filas) + leyenda, y el plano **en la misma página**. Las notas técnicas se leen y editan en la app pero **no salen en el Word** (decisión del usuario, 2026-12-02); siguen visibles en el plano marcado.
   - La portada siempre es el primer bloque (no se mueve ni se quita). Fuentes de marca: Rubik / Uni Sans (si faltan en la PC, Word las sustituye).
6. **UI**: `App` (ventana principal), `ask_block`, `load_image`, `Composer` (vista previa).

## Flujo de uso
Abrir PDF(s) → (opcional) **Portada / Cover PDF** → **↺ ↻ Girar** hoja → **Detectar** → revisar/editar cotas (Editar confirma; Agregar/Quitar; zona de cotas; Leer notas/Notas) → **Vista previa ▶** (`Composer`): ordenar bloques, **arrastrar etiquetas** (doble clic las regresa a automático), agregar texto / imagen de archivo / pegar imagen (Ctrl+V, `ImageGrab`) → **Exportar todo**.
Giro: `App.rotate` usa `page.set_rotation` y transforma marcas, etiquetas movidas y zona con `~antes * después`; `Sheet.turn` se reaplica en memoria al detectar. El PDF original nunca se modifica.

## Cómo probar (sin Windows)
- Detección: `python tests/detect_check.py plano.pdf` (no requiere tkinter).
- Plantilla del reporte sin OCR: `python3.12 tests/export_check.py plano.pdf [portada.pdf]` → `out/Plantilla.docx` con cotas de ejemplo y fecha fija.
- Interfaz completa: `xvfb-run -a python3.12 tests/gui_smoke.py plano.pdf [rotate_first|rotate_after]` (requiere `python3-tk` y `xvfb`; en el entorno de desarrollo se usó `/usr/bin/python3.12`, el `python3` por defecto era 3.13 sin tkinter). Genera `out/Prueba.docx` y `out/Prueba - plano.pdf`.
- Convertir el docx a PDF con `soffice --headless --convert-to pdf` y mirar las páginas es la forma de verificar el Word.
- Plano de referencia: `TX9988006` (Techxin, aspa/soporte). **Esperado: 16 cotas** (9 L, 2 D, 5 R), ~5 s, sin falsos positivos: `Ø10`, `2-Ø6.2`, `125`, `74`, `52±0.1`, `16`, `1.5`, `0.8`, `100`, `572±1`, `606±1`, `R80.9`, `R90.5`, `R20.4`, `R456`, `R10`. Los PDF/DOCX no se versionan (`.gitignore`): pídelos al usuario.

## Lecciones técnicas (no repetir errores)
- Las cotas de planos CAD exportados suelen ser **trazos vectoriales, no texto**; Tesseract directo sobre la página fallaba (leía 19 cosas, casi todo basura de tablas/rótulo). Hay que **aislar glifos**, **enderezar** y leer por tramos.
- Tesseract **no lee bien `Ø` ni `±`** (confunde con 8/0/`?`/`+`): se reconocen por geometría. En `Ø` los dos huecos quedan lado a lado; en un `8`, uno sobre otro.
- Tramos cortos como `2-` se leen mal sin whitelist de caracteres.
- `opencv-python-headless` + `numpy` son dependencias nuevas; `Arrancador.bat` verifica `cv2, numpy`.
- Rangos de tolerancia general: el límite exacto (25, 50…) cae en el primer rango; ambiguo, ver pendientes.

## Estado y pendientes (ideas, no comprometidas)
- **Probado solo con un plano** (TX9988006) y en Linux; falta probar en Windows (portapapeles, `winget`, instalación de Tesseract) y con más planos (otros estilos de cota, rosca `M`, ángulos `°`, planos escaneados).
- El segundo plano que el usuario mostró (motor/ventilador TX-56AB02, con tabla de voltaje/corriente y marcas A11–A22 hechas a mano) **no se ha corrido** con la herramienta.
- Los bloques de texto/imagen agregados en la vista previa salen **solo en el Word**; el PDF marcado lleva portada + planos.
- Frontera de rangos de tolerancia general (p. ej. 25 exacto) es ambigua.
- La nota 5 sale con texto cortado ("belongs t ic Co., Ltd.") porque el PDF origen tiene texto superpuesto; no es un bug de lectura.
- Posibles mejoras: vistas recortadas por hoja en el Word (`crops` ya no existe), columna "Medida / Actual" con validación contra mín/máx, guardar/abrir proyecto de revisión.

## Reglas al modificar
- No subir planos de proveedores ni reportes generados al repo (confidenciales).
- Mantener textos de UI **bilingües "Español / English"**. El reporte sigue la plantilla Taurus **en inglés** (decisión del usuario, 2026-12-02); la fecha del pie va en español como en la plantilla.
- Antes de cerrar un cambio: correr ambos tests y revisar el Word convertido a PDF.
