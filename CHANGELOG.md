# Historial de desarrollo

Registro de todo lo hecho hasta ahora, en orden (sesión de chat del 2026-12-01 que luego continúa en Claude Code).

## 0. Punto de partida (archivos que trajo el usuario)
`cotas.py`, `Arrancador.bat`, `requirements.txt` (PyMuPDF, python-docx, Pillow). Versión inicial: detectaba cotas con texto del PDF + Tesseract a varios ángulos, etiquetas `A01…`, exportaba Word + PDF marcado. El repo remoto estaba vacío.

## 1. Diagnóstico con el plano real (TX9988006)
La versión inicial leía 19 elementos, casi todos falsos (tabla de tolerancias, cuadro de rótulo) y perdía cotas reales (`Ø`, `±`, verticales, inclinadas). Se probaron: OCR por rotaciones, Hough para quitar líneas, componentes conexos, agrupación de glifos, OCR por crop enderezado, whitelist, clasificación geométrica de `Ø`/`±`.

## 2. Reescritura de la detección
Visión por componentes + enderezado + OCR por tramos; `Ø` y `±` por forma; filtro de celdas (rótulo/tablas); normalización de valores (`clean_value`). Resultado: 16/16 cotas, 0 falsos positivos, ~5 s.

## 3. Nomenclatura
Prefijos L/D/R/A/T con color, consecutivos por tipo, zona A–F×1–8, notas N##. Tabla del Word ampliada: ID, zona, tipo, cota, tolerancia, mín, máx, medida real, estado (lista desplegable), observaciones. Tolerancia general del plano aplicada a cotas sin tolerancia (marcadas con `*`). Etiquetas con color por tipo; leyenda en el Word.

## 4. Tesseract en Windows
Aviso "OCR no disponible": Tesseract es un programa aparte. `find_tesseract` busca en PATH y en `Program Files`/`LocalAppData`; `Arrancador.bat` lo instala con `winget install UB-Mannheim.TesseractOCR` si falta (no probado en Windows). `requirements.txt` + chequeo del BAT: `numpy`, `opencv-python-headless`.

## 5. Interfaz: girar, portada, vista previa
- Botones **↺ ↻ Girar** (por hoja; transforma marcas, etiquetas y zona; funciona antes o después de detectar).
- **Portada / Cover PDF**: se incorpora al inicio del Word y del PDF marcado.
- **Vista previa ▶** (`Composer`): bloques ordenables (portada, plano, tabla+notas, texto, imagen), etiquetas arrastrables (`Mark.manual`), texto libre, imagen de archivo o pegada, exportación conjunta. `export()` ahora recibe `blocks` y `cover`.
- Se montó un entorno de prueba con `python3.12` + `xvfb` para ejercitar la interfaz real; `tests/gui_smoke.py` y `tests/detect_check.py` salen de esas pruebas.

## 6. Traspaso
Todo el desarrollo se guardó en este repo con `CLAUDE.md` (contexto, arquitectura, lecciones, pendientes) para continuar en Claude Code.

## 7. Plantilla Taurus del reporte (2026-12-02, ORCHESTRATOR_22)
El usuario entregó `taurus-template-ing.pdf` (portada + ejemplo de hoja). El Word pasa de A4 horizontal a carta vertical con: portada Taurus por omisión (`plantilla/portada.png`; el botón Portada la reemplaza), encabezado con logo, tabla azul con filas alternas y 16 filas mínimo, leyenda, plano debajo de la tabla en la misma hoja, notas técnicas en hoja aparte, y pie con iniciales (campo nuevo en la barra), fecha en español y número de página. Se quitaron Zona y Tipo de la tabla del Word (no están en la plantilla). Encabezados corregidos: "hikness" → "Tolerance", "Phisycal" → "Physical"; leyenda en inglés ("Linear"). El PDF marcado ahora inicia con la portada. Prueba nueva: `tests/export_check.py`.

## 8. Sin tabla de notas técnicas en el Word (2026-12-02)
A pedido del usuario se quitó la tabla "Technical requirements" (N## con estado) del Word. Las notas siguen en la app.

## 9. Cotas.exe (2026-12-02)
Flujo de GitHub Actions en Windows: PyInstaller (carpeta con `Cotas.exe`) + Tesseract incluido. `find_tesseract` busca primero el incluido; la plantilla se lee desde `sys._MEIPASS` en el exe.
