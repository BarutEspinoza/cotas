"""Prueba de la plantilla del reporte sin OCR ni interfaz:
  python3.12 tests/export_check.py plano.pdf [portada.pdf]
Pone cotas de ejemplo en la primera hoja, exporta a out/Plantilla.docx y out/Plantilla - plano.pdf.
Revisa el Word convirtiéndolo a PDF: soffice --headless --convert-to pdf out/Plantilla.docx --outdir out"""
import sys
from datetime import date
from pathlib import Path

root_dir = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root_dir))
import fitz
import cotas

source = Path(sys.argv[1]).resolve()
cover = Path(sys.argv[2]).resolve() if len(sys.argv) > 2 else None
document = fitz.open()
with fitz.open(source) as pdf:
    document.insert_pdf(pdf, from_page=0, to_page=0)
rect = document[0].rect
values = ["58±2", "129±2", "27.5±1", "7", "52", "198", "16", "6.2", "Ø14.8", "Ø181.5", "R10", "30°"]
marks = []
for number, value in enumerate(values):
    x = rect.x0 + rect.width * (0.15 + 0.07 * number)
    y = rect.y0 + rect.height * (0.25 + 0.04 * (number % 5))
    marks.append(cotas.Mark(value, fitz.Rect(x, y, x + 20, y + 8), verified=number % 4 != 3))
sheet = cotas.Sheet(source.name, 1, marks=marks, notes=["Blade thickness: 0.8mm (coated)", "Bracket thickness: 1.5mm"])
cotas.number_marks(sheet.marks, rect)
blocks = cotas.default_blocks([sheet], cover)
out = root_dir / "out"
out.mkdir(exist_ok=True)
pdf = cotas.export(document, [sheet], out / "Plantilla.docx", blocks, cover, (source,), "BE", date(2026, 4, 8))
print("exportado:", out / "Plantilla.docx", pdf)
