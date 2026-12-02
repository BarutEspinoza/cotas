"""Prueba de detección sin ventana. Uso: python tests/detect_check.py plano.pdf [hoja]
Imprime etiqueta, zona, valor y tolerancia de cada cota detectada. No necesita tkinter."""
import sys, time, types
from pathlib import Path

root = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root))
try:
    import tkinter  # noqa: F401
except ModuleNotFoundError:  # cotas.py importa tkinter aunque aquí solo se use la detección
    stub = types.ModuleType("tkinter")
    stub.__getattr__ = lambda name: type(name, (), {})
    for name in ("filedialog", "messagebox", "simpledialog", "ttk"):
        module = types.ModuleType("tkinter." + name)
        module.__getattr__ = lambda attr: type(attr, (), {})
        sys.modules["tkinter." + name] = module
        setattr(stub, name, module)
    sys.modules["tkinter"] = stub
import fitz
import cotas

page = fitz.open(sys.argv[1])[int(sys.argv[2]) - 1 if len(sys.argv) > 2 else 0]
start = time.time()
marks = cotas.detect(page, cotas.find_tesseract())
cotas.number_marks(marks, page.rect)
general = cotas.general_tolerances(page)
for mark in sorted(marks, key=lambda m: m.label):
    print(mark.label, mark.zone, mark.value, cotas.tolerance_for(mark, general)[:3])
print(f"{len(marks)} cotas en {time.time() - start:.1f}s · tolerancias generales: {general}")
print("notas:", cotas.detect_notes(page))
