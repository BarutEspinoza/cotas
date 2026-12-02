"""Prueba de la interfaz completa en una pantalla virtual (Linux):
  xvfb-run -a python3.12 tests/gui_smoke.py plano.pdf [rotate_first|rotate_after]
Detecta, gira, arrastra una etiqueta, agrega bloques, y exporta a out/. Requiere python3-tk y xvfb."""
import sys, time
from pathlib import Path

root_dir = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root_dir))
import tkinter as tk
import fitz
from PIL import Image
import cotas

src = Path(sys.argv[1]).resolve()
mode = sys.argv[2] if len(sys.argv) > 2 else "rotate_after"
root = tk.Tk()
app = cotas.App(root)
root.update()
doc = fitz.open()
with fitz.open(src) as pdf:
    doc.insert_pdf(pdf)
app.document, app.sheets, app.locations, app.sources = doc, [cotas.Sheet(src.name, 1)], [(src, 0)], [src]
app.sheet_picker.config(state="readonly")
app.include_button.config(state="normal")
app.update_picker()
app.go_to_sheet(0)
root.update()
if mode == "rotate_first":
    app.rotate(90)
    root.update()
app.scanning = True
app.scan([(0, (src, 0), None, app.sheets[0].turn)])
for _ in range(50):
    root.update()
    time.sleep(0.05)
sheet = app.sheets[0]
print(mode, "cotas:", len(sheet.marks))
if mode == "rotate_after":
    before = {m.label: (round(m.box.x0), round(m.box.y0)) for m in sheet.marks}
    app.rotate(90); root.update(); app.rotate(-90); root.update()
    print("giro ida y vuelta igual:", before == {m.label: (round(m.box.x0), round(m.box.y0)) for m in sheet.marks})
cover = Path("/tmp/portada_prueba.pdf")
c = fitz.open(); c.new_page(width=595, height=842).insert_text((100, 200), "PORTADA DE PRUEBA", fontsize=30); c.save(cover)
app.cover = cover
app.open_composer(); root.update()
comp = app.composer
idx = next(i for i, b in enumerate(app.blocks) if b.kind == "drawing")
comp.list.selection_clear(0, "end"); comp.list.selection_set(idx); comp.show(); root.update()

class Ev: pass
def ev(p):
    e = Ev(); e.x = int(p.x * comp.scale); e.y = int(p.y * comp.scale); return e
mark, rect, *_ = comp.positions[0]
cx, cy = (rect.x0 + rect.x1) / 2, (rect.y0 + rect.y1) / 2
comp.press(ev(fitz.Point(cx, cy))); comp.motion(ev(fitz.Point(cx + 60, cy + 40))); comp.release(None)
print("etiqueta arrastrada:", mark.label, mark.manual is not None)
comp.list.selection_set(idx)
comp.insert_block(cotas.Block("image", title="Imagen de prueba", text="Pie", image=Image.new("RGB", (600, 300), (200, 230, 255))))
comp.insert_block(cotas.Block("text", title="Observaciones", text="Primera línea\nSegunda línea"))
for i in range(len(app.blocks)):
    comp.list.selection_clear(0, "end"); comp.list.selection_set(i); comp.show(); root.update()
out = root_dir / "out"; out.mkdir(exist_ok=True)
print("exportado:", cotas.export(app.document, app.sheets, out / "Prueba.docx", app.blocks, app.cover, app.sources))
