import math
import os
import re
import shutil
import subprocess
import tempfile
import threading
import csv
from datetime import date
from dataclasses import dataclass, field
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import cv2
import fitz
import numpy as np
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image, ImageTk


# ---------------------------------------------------------------------------
# Nomenclatura / Nomenclature
#   Cada cota recibe un prefijo según su tipo y un consecutivo por tipo, en
#   orden de lectura (arriba-abajo, izquierda-derecha). La zona indica la
#   cuadrícula del plano (filas A-F de arriba hacia abajo, columnas 1-8).
# ---------------------------------------------------------------------------
KINDS = {
    "L": ("Lineal / Linear", (0.04, 0.26, 0.68), "#0a42ad"),
    "D": ("Diámetro / Diameter", (0.45, 0.10, 0.62), "#731a9e"),
    "R": ("Radio / Radius", (0.02, 0.45, 0.28), "#057347"),
    "A": ("Ángulo / Angle", (0.78, 0.36, 0.0), "#c75c00"),
    "T": ("Rosca / Thread", (0.70, 0.07, 0.15), "#b31226"),
}
ZONE_ROWS, ZONE_COLUMNS = "ABCDEF", 8

NUMBER = r"(?:\d+(?:[.,]\d+)?|[.,]\d+)"
DIMENSION = re.compile(
    rf"(?:\d{{1,3}}[×xX*-])?(?:[RØM]|SR)?{NUMBER}(?:°|mm|in|″)?"
    rf"(?:(?:±|\+){NUMBER}(?:/?-{NUMBER})?(?:°|mm)?)?"
)
SPEC = re.compile(
    rf"^(?:(?P<qty>\d{{1,3}})[×xX*-])?(?P<prefix>SR|[RØM])?(?P<nominal>{NUMBER})(?P<unit>°|mm|in|″)?"
    rf"(?:±(?P<sym>{NUMBER})|\+(?P<upper>{NUMBER})(?:/?-(?P<lower>{NUMBER}))?)?(?:°|mm)?$"
)
GENERAL_ROW = re.compile(
    r"(?:(?:>|＞|≥)?\s*(?P<low>\d+(?:\.\d+)?)\s*(?:mm)?\s*[～~\-–至]\s*(?P<high>\d+(?:\.\d+)?)"
    r"|(?:over|above|>|＞|超过)\s*(?P<over>\d+(?:\.\d+)?))\s*(?:mm)?\s*(?:±|\+/-|\+-)\s*(?P<tol>\d+(?:\.\d+)?)",
    re.I,
)
INK = 160


@dataclass
class Mark:
    value: str
    box: fitz.Rect
    verified: bool = False
    label: str = field(default="")
    zone: str = field(default="")
    manual: fitz.Rect | None = None

    @property
    def kind(self):
        return kind_of(self.value)


def clean_value(text):
    value = re.sub(r"\s+", "", text)
    value = value.translate(str.maketrans({"−": "-", "–": "-", "∅": "Ø", "⌀": "Ø", "ø": "Ø", "Φ": "Ø",
                                           "φ": "Ø", "@": "Ø", "©": "Ø", "¢": "Ø", "r": "R", "m": "M",
                                           "×": "x", "″": "in"}))
    value = value.replace("+/-", "±").replace("+-", "±").replace("MM", "mm").replace("RR", "R")
    value = re.sub(r",(?=\d)", ".", value)
    # Un "+" solo entre números casi siempre es un "±" mal leído.
    value = re.sub(rf"^(.*\d)\+({NUMBER})$", r"\1±\2", value)
    return value


def value_of(text):
    value = clean_value(text)
    if re.fullmatch(r"\d{7,}", value) or not DIMENSION.fullmatch(value):
        return None
    if not re.search(r"[1-9]", value):
        return None
    return value


def kind_of(value):
    body = re.sub(r"^\d{1,3}[×xX*-](?=[RØM]|SR)", "", value)
    if body.startswith("M"):
        return "T"
    if "Ø" in body:
        return "D"
    if body.startswith(("R", "SR")):
        return "R"
    if "°" in body:
        return "A"
    return "L"


def parse_spec(value):
    """Devuelve (cantidad, nominal, tolerancia superior, tolerancia inferior) o None."""
    match = SPEC.match(value)
    if not match:
        return None
    number = lambda key: float(match[key].replace(",", ".")) if match[key] else None
    nominal = number("nominal")
    if match["sym"]:
        upper, lower = number("sym"), -number("sym")
    elif match["upper"]:
        upper, lower = number("upper"), -(number("lower") or 0.0)
    else:
        upper = lower = None
    return int(match["qty"] or 1), nominal, upper, lower


def zone_of(box, rect):
    center = (box.tl + box.br) / 2
    column = min(ZONE_COLUMNS - 1, max(0, int((center.x - rect.x0) / rect.width * ZONE_COLUMNS)))
    row = min(len(ZONE_ROWS) - 1, max(0, int((center.y - rect.y0) / rect.height * len(ZONE_ROWS))))
    return f"{ZONE_ROWS[row]}{column + 1}"


def number_marks(marks, rect, existing=()):
    """Asigna etiquetas tipo D01, R02, L03... en orden de lectura, sin repetir las existentes."""
    used = {}
    for mark in existing:
        match = re.fullmatch(r"([A-Z])(\d+)", mark.label or "")
        if match:
            used[match[1]] = max(used.get(match[1], 0), int(match[2]))
    for mark in sorted(marks, key=lambda mark: (round(mark.box.y0 / 12), mark.box.x0, mark.box.y0)):
        kind = mark.kind
        used[kind] = used.get(kind, 0) + 1
        mark.label = f"{kind}{used[kind]:02d}"
        mark.zone = zone_of(mark.box, rect)


def next_label(kind, marks):
    numbers = [int(m.label[1:]) for m in marks if m.label[:1] == kind and m.label[1:].isdigit()]
    return f"{kind}{max(numbers, default=0) + 1:02d}"


def general_tolerances(page):
    rows = []
    for line in text_lines(page, page.rect):
        for match in GENERAL_ROW.finditer(line):
            tolerance = float(match["tol"])
            if match["over"]:
                rows.append((float(match["over"]), math.inf, tolerance))
            else:
                rows.append((float(match["low"]), float(match["high"]), tolerance))
    return sorted(set(rows))


def tolerance_for(mark, general):
    """(texto de tolerancia, mínimo, máximo, viene de tolerancia general)."""
    spec = parse_spec(mark.value)
    if not spec:
        return "", None, None, False
    _, nominal, upper, lower = spec
    if upper is None and mark.kind in "LDR" and general:
        for low, high, tolerance in general:
            if low <= nominal <= high:
                upper, lower = tolerance, -tolerance
                break
        else:
            return "", None, None, False
        source = True
    else:
        source = False
    if upper is None:
        return "", None, None, False
    text = f"±{fmt(upper)}" if math.isclose(upper, -lower) else f"+{fmt(upper)}/{fmt(lower)}"
    return text, round(nominal + lower, 4), round(nominal + upper, 4), source


def fmt(number):
    return f"{number:.3f}".rstrip("0").rstrip(".")


# ---------------------------------------------------------------------------
# Detección / Detection
# ---------------------------------------------------------------------------
def find_tesseract():
    found = shutil.which("tesseract")
    if found:
        return found
    for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"), os.environ.get("LOCALAPPDATA")):
        for folder in ("Tesseract-OCR", os.path.join("Programs", "Tesseract-OCR")):
            candidate = Path(base or "") / folder / "tesseract.exe"
            if base and candidate.exists():
                return str(candidate)
    return None


def render_gray(page, scale, clip=None):
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csGRAY, alpha=False, clip=clip)
    return np.frombuffer(pix.samples, np.uint8).reshape(pix.height, pix.stride)[:, :pix.width].copy()


def straight_segments(ink, scale):
    """Segmentos horizontales y verticales (en puntos) para reconocer celdas de tablas y cuadros."""
    found = cv2.HoughLinesP(ink, 1, np.pi / 180, threshold=max(20, int(8 * scale)),
                            minLineLength=int(8 * scale), maxLineGap=max(1, int(0.8 * scale)))
    rows, columns = {}, {}
    for x1, y1, x2, y2 in np.asarray(found if found is not None else []).reshape(-1, 4):
        if abs(y2 - y1) <= 2:
            rows.setdefault(round((y1 + y2) / 4), []).append((min(x1, x2), max(x1, x2)))
        elif abs(x2 - x1) <= 2:
            columns.setdefault(round((x1 + x2) / 4), []).append((min(y1, y2), max(y1, y2)))

    def merge(groups):
        merged = []
        for key, spans in groups.items():
            spans.sort()
            start, end = spans[0]
            for a, b in spans[1:] + [(math.inf, math.inf)]:
                if a <= end + 2 * scale:
                    end = max(end, b)
                else:
                    merged.append((key * 2 / scale, start / scale, end / scale))
                    start, end = a, b
        return merged

    return merge(rows), merge(columns)


def in_cell(box, segments):
    """True si el texto está encerrado en una celda (cuadro de rótulo, tablas)."""
    text = min(box.width, box.height)
    near, far = 2.2 * text + 2, 12 * text + 4
    return enclosed(box, segments, near, far) or enclosed(box, segments, far, near)


def enclosed(box, segments, gap_y, gap_x):
    horizontal, vertical = segments
    above = any(box.y0 - gap_y <= y <= box.y0 + 0.5 and a <= box.x0 + 1 and b >= box.x1 - 1 for y, a, b in horizontal)
    below = any(box.y1 - 0.5 <= y <= box.y1 + gap_y and a <= box.x0 + 1 and b >= box.x1 - 1 for y, a, b in horizontal)
    left = any(box.x0 - gap_x <= x <= box.x0 + 0.5 and a <= box.y0 + 1 and b >= box.y1 - 1 for x, a, b in vertical)
    right = any(box.x1 - 0.5 <= x <= box.x1 + gap_x and a <= box.y0 + 1 and b >= box.y1 - 1 for x, a, b in vertical)
    return above and below and left and right


def text_groups(ink, scale):
    """Agrupa glifos sueltos (sin líneas del dibujo) en posibles textos."""
    clean = ink.copy()
    lines = cv2.HoughLinesP(ink, 1, np.pi / 360, threshold=int(15 * scale),
                            minLineLength=int(28 * scale), maxLineGap=max(1, int(scale)))
    for x1, y1, x2, y2 in np.asarray(lines if lines is not None else []).reshape(-1, 4):
        cv2.line(clean, (int(x1), int(y1)), (int(x2), int(y2)), 0, max(3, int(round(0.9 * scale))))
    count, labels, stats, centers = cv2.connectedComponentsWithStats(clean, 8)
    largest = 22 * scale
    components = [i for i in range(1, count)
                  if max(stats[i][2], stats[i][3]) <= largest and stats[i][4] <= largest * largest * 0.5
                  and (max(stats[i][2], stats[i][3]) >= 1.2 * scale or stats[i][4] >= 4)]
    sizes = {i: max(stats[i][2], stats[i][3]) for i in components}
    parent = {i: i for i in components}

    def root(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    ordered = sorted(components, key=lambda i: centers[i][0])
    for position, a in enumerate(ordered):
        for b in ordered[position + 1:]:
            if centers[b][0] - centers[a][0] > largest:
                break
            if math.dist(centers[a], centers[b]) < 1.05 * max(sizes[a], sizes[b]) + 1.2 * scale:
                parent[root(a)] = root(b)
    groups = {}
    for i in components:
        groups.setdefault(root(i), []).append(i)
    return labels, stats, [group for group in groups.values() if len(group) >= 2]


SEGMENT_CHARACTERS = "0123456789.,-+xXRM°/"


def run_tesseract(executable, image, directory, psm=7, allowed=None):
    path = Path(directory) / "texto.png"
    cv2.imwrite(str(path), image)
    options = ["-c", f"tessedit_char_whitelist={allowed}"] if allowed else []
    output = subprocess.run(
        [executable, str(path), "stdout", "--psm", str(psm), *options, "tsv"], capture_output=True, text=True,
        encoding="utf-8", errors="replace", timeout=60, check=True,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    ).stdout
    words = [row for row in csv.DictReader(output.splitlines(), delimiter="\t", quoting=csv.QUOTE_NONE)
             if (row.get("text") or "").strip()]
    if not words:
        return "", 0.0
    return "".join(row["text"] for row in words), min(float(row["conf"]) for row in words)


def glyph_columns(ink):
    count, labels, stats, _ = cv2.connectedComponentsWithStats(ink, 8)
    parts = sorted((tuple(int(v) for v in stats[i][:5]) + (i,) for i in range(1, count) if stats[i][4] >= 4),
                   key=lambda part: part[0])
    columns = []
    for part in parts:
        x, _, w, *_ = part
        if columns:
            x0 = min(p[0] for p in columns[-1])
            x1 = max(p[0] + p[2] for p in columns[-1])
            if min(x1, x + w) - max(x0, x) >= 0.5 * min(w, x1 - x0):
                columns[-1].append(part)
                continue
        columns.append([part])
    heights = [p[3] for column in columns for p in column if p[3] > 3]
    text_height = float(np.percentile(heights, 75)) if heights else 0.0
    return labels, columns, text_height


def symbol_of(labels, column, text_height):
    """Reconoce Ø y ± por su forma; Tesseract no los lee bien."""
    if len(column) == 2:
        top, bottom = sorted(column, key=lambda p: p[1] + p[3] / 2)
        plus = lambda p: p[2] >= 0.3 * text_height and p[3] >= 0.3 * text_height and 0.55 <= p[2] / p[3] <= 1.8
        bar = lambda p, other: p[3] <= 0.3 * p[2] and p[2] >= 0.6 * other[2]
        if plus(top) and bar(bottom, top):
            return "±"
        if plus(bottom) and bar(top, bottom):
            return "∓"
    if len(column) == 1:
        x, y, w, h, _, index = column[0]
        if h >= 0.7 * text_height and w >= 0.55 * h:
            mask = (labels[y:y + h, x:x + w] == index).astype(np.uint8) * 255
            contours, hierarchy = cv2.findContours(mask, cv2.RETR_CCOMP, cv2.CHAIN_APPROX_SIMPLE)
            if hierarchy is not None:
                holes = sorted((cv2.boundingRect(c) for c, h in zip(contours, hierarchy[0]) if h[3] >= 0),
                               key=lambda r: r[2] * r[3], reverse=True)[:2]
                if len(holes) == 2 and min(r[2] * r[3] for r in holes) >= 0.04 * w * h:
                    # Ø: los dos huecos quedan lado a lado (la diagonal los separa);
                    # en un 8 quedan uno encima del otro.
                    (ax, ay, aw, ah), (bx, by, bw, bh) = holes
                    overlap = min(ay + ah, by + bh) - max(ay, by)
                    if overlap >= 0.5 * min(ah, bh) and abs((ax + aw / 2) - (bx + bw / 2)) >= 0.05 * w:
                        return "Ø"
    return None


def as_page(image):
    return cv2.copyMakeBorder(255 - image, 16, 16, 16, 16, cv2.BORDER_CONSTANT, value=255)


def read_group(page, labels, ids, scale, executable, directory):
    ys, xs = np.nonzero(np.isin(labels, ids))
    x0, y0, x1, y1 = xs.min() - 3, ys.min() - 3, xs.max() + 4, ys.max() + 4
    (_, _), (w, h), angle = cv2.minAreaRect(np.column_stack([xs, ys]).astype(np.float32))
    if w < h:
        w, h, angle = h, w, angle + 90
    if h < 2 or w / h < 1.15:
        return None
    box = fitz.Rect(x0 / scale, y0 / scale, x1 / scale, y1 / scale)
    detail = max(scale, min(14.0, 32 / (h / scale)))
    gray = render_gray(page, detail, clip=box)
    mask = np.isin(labels[y0:y1, x0:x1], ids).astype(np.uint8)
    mask = cv2.resize(mask, (gray.shape[1], gray.shape[0]), interpolation=cv2.INTER_NEAREST)
    grow = max(1, int(round(1.0 * detail)))
    mask = cv2.dilate(mask, np.ones((2 * grow + 1, 2 * grow + 1), np.uint8))
    ink = np.where((gray < INK) & (mask > 0), 255, 0).astype(np.uint8)
    rows, cols = ink.shape
    turn = cv2.getRotationMatrix2D((cols / 2, rows / 2), angle, 1.0)
    cosine, sine = abs(turn[0, 0]), abs(turn[0, 1])
    width, height = int(rows * sine + cols * cosine) + 2, int(rows * cosine + cols * sine) + 2
    turn[0, 2] += width / 2 - cols / 2
    turn[1, 2] += height / 2 - rows / 2
    straight = cv2.warpAffine(ink, turn, (width, height), flags=cv2.INTER_LINEAR, borderValue=0)
    straight = np.where(straight > 110, 255, 0).astype(np.uint8)
    found = cv2.findNonZero(straight)
    if found is None:
        return None
    bx, by, bw, bh = cv2.boundingRect(found)
    straight = straight[by:by + bh, bx:bx + bw]

    views = {0: straight, 180: cv2.rotate(straight, cv2.ROTATE_180)}
    analysis = {turned: glyph_columns(image) for turned, image in views.items()}
    symbols = {turned: [symbol_of(labels_, column, height_) for column in columns_]
               for turned, (labels_, columns_, height_) in analysis.items()}
    if "±" in symbols[0] or "∓" in symbols[180]:
        choice = 0
    elif "∓" in symbols[0] or "±" in symbols[180]:
        choice = 180
    else:
        readings = {}
        for turned, image in views.items():
            text, confidence = run_tesseract(executable, as_page(image), directory)
            readings[turned] = (value_of(text) is not None, confidence, text)
        choice = max(readings, key=lambda turned: readings[turned][:2])
        if not any(symbols[choice]):
            valid, confidence, text = readings[choice]
            value = value_of(text)
            if not valid or confidence < (75 if len(value) == 1 else 50):
                return None
            return value
    image = views[choice]
    _, columns, _ = analysis[choice]
    pieces, run = [], []

    def flush():
        if not run:
            return
        left = min(p[0] for column in run for p in column)
        right = max(p[0] + p[2] for column in run for p in column)
        part = image[:, max(0, left - 2):right + 2]
        text, _ = run_tesseract(executable, as_page(part), directory, 7 if len(run) > 1 else 10, SEGMENT_CHARACTERS)
        if not text and len(run) == 1:
            text, _ = run_tesseract(executable, as_page(part), directory, 8, SEGMENT_CHARACTERS)
        pieces.append(text)
        run.clear()

    for column, symbol in zip(columns, symbols[choice]):
        if symbol in ("±", "Ø"):
            flush()
            pieces.append(symbol)
        else:
            run.append(column)
    flush()
    return value_of("".join(pieces))


def detect(page, executable, area=None):
    area = page.rect if area is None else area & page.rect
    marks = []
    if area.is_empty:
        return marks

    def add(value, box, from_ocr=False):
        center = (box.tl + box.br) / 2
        if not area.contains(center):
            return
        for old in marks:
            intersection = old.box & box
            if not intersection.is_empty and intersection.get_area() > 0.25 * min(old.box.get_area(), box.get_area()):
                if not from_ocr and len(value) > len(old.value):
                    old.value, old.box = value, box
                return
        marks.append(Mark(value, box))

    scale = min(4.0, 6000 / max(page.rect.width, page.rect.height))
    gray = render_gray(page, scale)
    ink = np.where(gray < INK, 255, 0).astype(np.uint8)
    segments = straight_segments(ink, scale)
    words = [fitz.Rect(word[:4]) * page.rotation_matrix for word in page.get_text("words")]

    for block in page.get_text("dict", flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)["blocks"]:
        for line in block.get("lines", []):
            value = value_of("".join(span["text"] for span in line["spans"]))
            box = fitz.Rect(line["bbox"]) * page.rotation_matrix
            if value and not in_cell(box, segments):
                add(value, box)

    if not executable:
        return marks
    labels, stats, groups = text_groups(ink, scale)
    with tempfile.TemporaryDirectory() as directory:
        for ids in groups:
            x0 = min(stats[i][0] for i in ids)
            y0 = min(stats[i][1] for i in ids)
            x1 = max(stats[i][0] + stats[i][2] for i in ids)
            y1 = max(stats[i][1] + stats[i][3] for i in ids)
            box = fitz.Rect(x0 / scale, y0 / scale, x1 / scale, y1 / scale)
            if not area.contains((box.tl + box.br) / 2) or in_cell(box, segments):
                continue
            if any(box.intersects(word) for word in words):
                continue
            value = read_group(page, labels, ids, scale, executable, directory)
            if value:
                add(value, box, from_ocr=True)
    return marks


# ---------------------------------------------------------------------------
# Etiquetas sobre el plano / Labels on the drawing
# ---------------------------------------------------------------------------
def connect(rect, box):
    """Punta de la flecha (sobre la cota) y arranque (en la etiqueta) para una etiqueta ya colocada."""
    center = (rect.tl + rect.br) / 2
    tip = fitz.Point(min(max(center.x, box.x0), box.x1), min(max(center.y, box.y0), box.y1))
    start = fitz.Point(min(max(tip.x, rect.x0), rect.x1), min(max(tip.y, rect.y0), rect.y1))
    return start, tip


def layout(page, marks):
    if not marks:
        return []
    scale = min(4, 4800 / max(page.rect.width, page.rect.height))
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csGRAY)
    drawing = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    pixels = drawing.load()
    occupied = [mark.box + (-2, -2, 2, 2) for mark in marks]
    placed = []
    font = max(7, min(14, page.rect.width / 90))
    for mark in marks:
        if mark.manual is not None:
            start, tip = connect(mark.manual, mark.box)
            occupied.append(mark.manual + (-2, -2, 2, 2))
            placed.append((mark, mark.manual, start, tip, font))
    for mark in marks:
        if mark.manual is not None:
            continue
        box = mark.box
        center = (box.tl + box.br) / 2
        half_width = (fitz.get_text_length(mark.label, fontname="hebo", fontsize=font) + 8) / 2
        half_height = font / 2 + 2
        candidates = []
        for distance in (4, 9, 16, 25, 37, 53, 75, 105, 145):
            for angle in range(16):
                dx, dy = math.cos(angle * math.pi / 8), math.sin(angle * math.pi / 8)
                x = center.x + dx * (box.width / 2 + half_width + distance)
                y = center.y + dy * (box.height / 2 + half_height + distance)
                rect = fitz.Rect(x - half_width, y - half_height, x + half_width, y + half_height)
                clearance = rect + (-2, -2, 2, 2)
                if not page.rect.contains(clearance) or any(clearance.intersects(item) for item in occupied):
                    continue
                region = (math.floor(clearance.x0 * scale), math.floor(clearance.y0 * scale),
                          math.ceil(clearance.x1 * scale), math.ceil(clearance.y1 * scale))
                if drawing.crop(region).getextrema()[0] < 230:
                    continue
                tip = fitz.Point(min(max(x, box.x0), box.x1), min(max(y, box.y0), box.y1))
                start = fitz.Point(min(max(tip.x, rect.x0), rect.x1), min(max(tip.y, rect.y0), rect.y1))
                length = abs(tip - start)
                steps = max(1, math.ceil(length * scale))
                dark = 0
                for step in range(steps):
                    point = start + (tip - start) * (step / steps)
                    dark += pixels[min(pix.width - 1, int(point.x * scale)), min(pix.height - 1, int(point.y * scale))] < 230
                candidates.append((length + 4 * dark / scale, rect, start, tip))
        if not candidates:
            continue
        _, rect, start, tip = min(candidates, key=lambda candidate: candidate[0])
        occupied.append(rect)
        placed.append((mark, rect, start, tip, font))
    return placed


def annotate(page, marks):
    matrix = page.derotation_matrix
    positions = layout(page, marks)
    for mark, rect, start, tip, font in positions:
        color = KINDS[mark.kind][1]
        direction = math.atan2(tip.y - start.y, tip.x - start.x)
        page.draw_line(start * matrix, tip * matrix, color=color, width=0.85)
        for offset in (-0.54, 0.54):
            end = tip - fitz.Point(math.cos(direction + offset) * 3.6, math.sin(direction + offset) * 3.6)
            page.draw_line(tip * matrix, end * matrix, color=color, width=0.85)
        page.draw_rect(rect * matrix, color=color, fill=(1, 1, 1), width=0.75)
        point = fitz.Point(rect.x0 + 4, (rect.y0 + rect.y1) / 2 + font * 0.35)
        page.insert_text(point * matrix, mark.label, fontname="hebo", fontsize=font,
                         color=color, rotate=page.rotation)
    return {mark.label for mark, *_ in positions}


# ---------------------------------------------------------------------------
# Notas técnicas / Technical notes
# ---------------------------------------------------------------------------
NOTE_HEADING = re.compile(
    r"^(?:technical requirements?|general notes?|general requirements?|notes?|"
    r"requisitos t[eé]cnicos|notas?(?: generales| t[eé]cnicas)?|"
    r"anotaciones(?: generales)?|observaciones)(?=\s|[:：.\-–]|$)\s*[:：.\-–]?\s*", re.I
)
NOTE_ITEM = re.compile(r"^(?:\(?\d+(?:[.,](?!\d)|[)、:])|[•*–-])\s*")


@dataclass
class Sheet:
    name: str
    page_number: int
    marks: list[Mark] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    general: list = field(default_factory=list)
    included: bool = True
    scanned: bool = False
    notes_edited: bool = False
    dimension_area: fitz.Rect | None = None
    turn: int = 0

    @property
    def title(self):
        return f"{self.name} · hoja {self.page_number}"


def text_lines(page, area):
    words = page.get_text("words", clip=area * page.derotation_matrix)
    positioned = [(fitz.Rect(word[:4]) * page.rotation_matrix, word[4]) for word in words]
    lines = []
    for box, word in sorted(positioned, key=lambda item: (item[0].y0 + item[0].y1) / 2):
        y = (box.y0 + box.y1) / 2
        if not lines or abs(y - lines[-1][0]) > max(1.5, box.height * 0.34):
            lines.append((y, []))
        lines[-1][1].append((box, word))
    result = []
    for _, row in lines:
        row.sort(key=lambda item: item[0].x0)
        text, previous = "", None
        for box, word in row:
            # Palabras partidas por el PDF ("thic" + "kness") van juntas, sin espacio.
            if previous is not None:
                text += "" if box.x0 - previous.x1 < 0.12 * box.height else " "
            text += word
            previous = box
        result.append(text)
    return result


def parse_notes(lines):
    lines = [line.strip() for line in lines if line.strip()]
    if lines and NOTE_HEADING.match(lines[0]):
        lines[0] = NOTE_HEADING.sub("", lines[0], count=1)
    numbered = any(NOTE_ITEM.match(line) for line in lines)
    notes = []
    for line in filter(None, lines):
        item = NOTE_ITEM.match(line)
        if not numbered or item or not notes:
            notes.append(line[item.end():].strip() if item else line)
        else:
            notes[-1] += " " + line
    return [note for note in notes if note]


def detect_notes(page):
    blocks = []
    for block in page.get_text("blocks"):
        if block[6] != 0:
            continue
        area = fitz.Rect(block[:4]) * page.rotation_matrix
        lines = text_lines(page, area + (-1, -1, 1, 1))
        if lines:
            blocks.append((area, lines))
    blocks.sort(key=lambda block: (block[0].y0, block[0].x0))
    notes = []
    consumed = set()
    for index, (area, lines) in enumerate(blocks):
        heading = next((i for i, line in enumerate(lines) if NOTE_HEADING.match(line)), None)
        if heading is None or index in consumed:
            continue
        collected = lines[heading:]
        bottom = area.y1
        for next_index, (other, body) in enumerate(blocks[index + 1:], index + 1):
            if other.y0 < bottom - 2 or abs(other.x0 - area.x0) > 10:
                continue
            if other.y0 - bottom > 18 or NOTE_HEADING.match(body[0]):
                break
            if not NOTE_ITEM.match(body[0]):
                break
            collected.extend(body)
            bottom = other.y1
            consumed.add(next_index)
        notes.extend(parse_notes(collected))
    return notes


def read_note_area(page, area, executable):
    lines = text_lines(page, area)
    if not lines and executable:
        scale = min(5, 3400 / max(area.width, area.height))
        pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), clip=area, colorspace=fitz.csGRAY)
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "notas.png"
            pix.save(path)
            result = subprocess.run(
                [executable, str(path), "stdout", "--psm", "6"], capture_output=True,
                encoding="utf-8", errors="replace", check=True, timeout=60,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        lines = result.stdout.splitlines()
    return parse_notes(lines)


# ---------------------------------------------------------------------------
# Reporte Word + PDF marcado / Word report + marked PDF
# ---------------------------------------------------------------------------
STATUS_VALUES = ("Released", "Rejected", "Pending", "Fix to Released")


# ---------------------------------------------------------------------------
# Plantilla del reporte (Taurus, carta vertical, en inglés)
#   Portada a página completa, encabezado con logo y "Engineering & Innovation /
#   Product Evaluation", tabla de mediciones azul con filas alternas, plano
#   debajo y pie con iniciales, fecha y número de página.
# ---------------------------------------------------------------------------
TEMPLATE_DIR = Path(__file__).resolve().parent / "plantilla"
TEMPLATE_COVER = TEMPLATE_DIR / "portada.png"
TEMPLATE_LOGO = TEMPLATE_DIR / "logo.png"
PAGE_WIDTH, PAGE_HEIGHT = 8.5, 11.0
MARGIN_X, MARGIN_TOP, MARGIN_BOTTOM = 0.5, 0.95, 1.0
HEADER_BLUE, BAND_BLUE, BORDER_BLUE, TITLE_BLUE = "4472C4", "D9E2F3", "8EAADB", "2F5496"
BRAND_FONT, BRAND_FONT_LIGHT = "Uni Sans", "Rubik"
MEASURE_TITLES = ("ID", "2D\nDrawing\n(mm)", "Tolerance\n(mm)", "Min\n(mm)", "Max\n(mm)",
                  "Physical\ndimension\n(mm)", "Status", "Comments")
MEASURE_WIDTHS = (0.61, 0.62, 0.66, 0.6, 0.6, 0.66, 1.08, 2.62)
MIN_TABLE_ROWS = 16
DAYS = ("LUNES", "MARTES", "MIÉRCOLES", "JUEVES", "VIERNES", "SÁBADO", "DOMINGO")
MONTHS = ("ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO", "SEPTIEMBRE",
          "OCTUBRE", "NOVIEMBRE", "DICIEMBRE")


def footer_text(initials, day=None):
    """Texto del pie como en la plantilla: 'BE - MIÉRCOLES, 8 DE ABRIL DE 2026 –>'."""
    day = day or date.today()
    stamp = f"{DAYS[day.weekday()]}, {day.day} DE {MONTHS[day.month - 1]} DE {day.year}"
    initials = initials.strip().upper()
    return f"{initials} - {stamp} –>" if initials else f"{stamp} –>"


def cover_pages(cover):
    """Imágenes de la portada: el PDF elegido por el usuario o la portada de la plantilla."""
    if cover:
        with fitz.open(cover) as pdf:
            pages = []
            for page in pdf:
                pix = page.get_pixmap(matrix=fitz.Matrix(2.5, 2.5), alpha=False)
                pages.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
            return pages
    return [Image.open(TEMPLATE_COVER).convert("RGB")]


def rgb_hex(rgb):
    return RGBColor(*(round(channel * 255) for channel in rgb))


def shade(cell, color):
    properties = cell._tc.get_or_add_tcPr()
    fill = OxmlElement("w:shd")
    fill.set(qn("w:val"), "clear")
    fill.set(qn("w:color"), "auto")
    fill.set(qn("w:fill"), color)
    properties.append(fill)


def cell_borders(cell, **sides):
    """sides: top/left/bottom/right = (color, grosor en octavos de punto)."""
    properties = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for side, (color, size) in sides.items():
        line = OxmlElement(f"w:{side}")
        line.set(qn("w:val"), "single")
        line.set(qn("w:sz"), str(size))
        line.set(qn("w:color"), color)
        borders.append(line)
    properties.append(borders)


def table_borders(table, color, size=4):
    properties = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        line = OxmlElement(f"w:{side}")
        if color:
            line.set(qn("w:val"), "single")
            line.set(qn("w:sz"), str(size))
            line.set(qn("w:color"), color)
        else:
            line.set(qn("w:val"), "nil")
        borders.append(line)
    properties.append(borders)


def middle(cell):
    properties = cell._tc.get_or_add_tcPr()
    align = OxmlElement("w:vAlign")
    align.set(qn("w:val"), "center")
    properties.append(align)


def compact(paragraph, alignment=WD_ALIGN_PARAGRAPH.CENTER):
    paragraph.alignment = alignment
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.0
    return paragraph


def write(cell, text, size=11, bold=False, color=None, alignment=WD_ALIGN_PARAGRAPH.CENTER):
    paragraph = compact(cell.paragraphs[0], alignment)
    run = paragraph.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    return run


def status_cell(cell):
    """Lista desplegable Released/Rejected/Pending/Fix to Released con 'Pending' por omisión."""
    control = OxmlElement("w:sdt")
    properties = OxmlElement("w:sdtPr")
    menu = OxmlElement("w:dropDownList")
    for value in STATUS_VALUES:
        item = OxmlElement("w:listItem")
        item.set(qn("w:displayText"), value)
        item.set(qn("w:value"), value)
        menu.append(item)
    properties.append(menu)
    control.append(properties)
    content = OxmlElement("w:sdtContent")
    run = write(cell, "Pending")
    content.append(run._r)
    control.append(content)
    cell.paragraphs[0]._p.append(control)


def styled_table(report, titles, widths):
    """Tabla con el estilo de la plantilla: encabezado azul, texto blanco y bordes azul claro."""
    table = report.add_table(rows=1, cols=len(titles))
    table.alignment = 1  # centrada
    table.autofit = False
    table_borders(table, BORDER_BLUE)
    header = table.rows[0]
    header._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    for column, width in zip(table.columns, widths):
        column.width = Inches(width)
    for cell, width, title in zip(header.cells, widths, titles):
        cell.width = Inches(width)
        shade(cell, HEADER_BLUE)
        cell_borders(cell, top=(HEADER_BLUE, 4), left=(HEADER_BLUE, 4), bottom=(HEADER_BLUE, 4),
                     right=(HEADER_BLUE, 4))
        middle(cell)
        lines = title.split("\n")
        write(cell, lines[0], 8, True, RGBColor(255, 255, 255))
        for line in lines[1:]:
            run = compact(cell.add_paragraph()).add_run(line)
            run.font.size, run.bold, run.font.color.rgb = Pt(8), True, RGBColor(255, 255, 255)
    return table


def styled_row(table, widths, values, banded, left=()):
    row = table.add_row()
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for column, (cell, width, value) in enumerate(zip(row.cells, widths, values)):
        cell.width = Inches(width)
        middle(cell)
        if banded:
            shade(cell, BAND_BLUE)
        alignment = WD_ALIGN_PARAGRAPH.LEFT if column in left else WD_ALIGN_PARAGRAPH.CENTER
        if value is None:
            compact(cell.paragraphs[0], alignment)
        else:
            write(cell, value, 11 if column not in left else 10, alignment=alignment)
    return row.cells


def section_title(report, text):
    paragraph = report.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(2)
    run = paragraph.add_run(text)
    run.font.name, run.font.size, run.font.color.rgb = "Calibri Light", Pt(16), RGBColor.from_string(TITLE_BLUE)
    return paragraph


def legend(report):
    paragraph = compact(report.add_paragraph())
    paragraph.paragraph_format.space_before = Pt(3)
    paragraph.paragraph_format.space_after = Pt(4)
    for index, (kind, (name, rgb, _)) in enumerate(KINDS.items()):
        run = paragraph.add_run(f"{kind}## = {name.split(' / ')[-1]}")
        run.font.name, run.font.size, run.font.color.rgb = BRAND_FONT, Pt(8), rgb_hex(rgb)
        if index < len(KINDS) - 1:
            run = paragraph.add_run("   ·   ")
            run.font.name, run.font.size = BRAND_FONT, Pt(8)


def page_field(paragraph):
    """Campo PAGE de Word (número de página)."""
    run = paragraph.add_run()
    for kind, text in (("begin", None), (None, " PAGE "), ("separate", None), (None, "1"), ("end", None)):
        if kind:
            element = OxmlElement("w:fldChar")
            element.set(qn("w:fldCharType"), kind)
        elif text == "1":
            element = OxmlElement("w:t")
            element.text = text
        else:
            element = OxmlElement("w:instrText")
            element.set(qn("xml:space"), "preserve")
            element.text = text
        run._r.append(element)
    run.font.name, run.font.size = BRAND_FONT, Pt(12)
    return run


def brand_header(section):
    """Encabezado: logo a la izquierda; 'Engineering & Innovation / Product Evaluation' a la derecha."""
    header = section.header
    header.is_linked_to_previous = False
    usable = PAGE_WIDTH - 2 * MARGIN_X
    table = header.add_table(rows=1, cols=2, width=Inches(usable))
    table.autofit = False
    table_borders(table, None)
    left, right = table.rows[0].cells
    for column, cell, width in zip(table.columns, (left, right), (2.4, usable - 2.4)):
        column.width = cell.width = Inches(width)
    compact(left.paragraphs[0], WD_ALIGN_PARAGRAPH.LEFT).add_run().add_picture(str(TEMPLATE_LOGO), width=Inches(1.69))
    paragraph = compact(right.paragraphs[0], WD_ALIGN_PARAGRAPH.RIGHT)
    paragraph.paragraph_format.space_before = Pt(10)
    run = paragraph.add_run("Engineering & Innovation")
    run.font.name, run.font.size, run.font.color.rgb = BRAND_FONT_LIGHT, Pt(12), RGBColor.from_string("595959")
    run = compact(right.add_paragraph(), WD_ALIGN_PARAGRAPH.RIGHT).add_run("Product Evaluation")
    run.font.name, run.font.size, run.bold = BRAND_FONT, Pt(12), True
    # Word exige un párrafo después de una tabla en el encabezado; se deja mínimo.
    compact(header.paragraphs[0]).paragraph_format.line_spacing = Pt(1)
    header._element.append(header.paragraphs[0]._p)


def brand_footer(section, text):
    """Pie: iniciales y fecha a la izquierda; número de página en una esquina con líneas."""
    footer = section.footer
    footer.is_linked_to_previous = False
    usable = PAGE_WIDTH - 2 * MARGIN_X
    table = footer.add_table(rows=1, cols=3, width=Inches(usable))
    table.autofit = False
    table_borders(table, None)
    left, number, edge = table.rows[0].cells
    for column, cell, width in zip(table.columns, (left, number, edge), (usable - 0.75, 0.42, 0.33)):
        column.width = cell.width = Inches(width)
    paragraph = compact(left.paragraphs[0], WD_ALIGN_PARAGRAPH.LEFT)
    run = paragraph.add_run(text)
    run.font.name, run.font.size = BRAND_FONT, Pt(11)
    cell_borders(number, left=("000000", 10), bottom=("000000", 10))
    paragraph = compact(number.paragraphs[0])
    paragraph.paragraph_format.space_before = Pt(8)
    page_field(paragraph)
    compact(edge.paragraphs[0])
    compact(footer.paragraphs[0]).paragraph_format.line_spacing = Pt(1)
    footer._element.append(footer.paragraphs[0]._p)


@dataclass
class Block:
    """Una pieza del reporte, en el orden en que sale en el Word."""
    kind: str  # cover, drawing, table, text, image
    sheet: int = -1
    title: str = ""
    text: str = ""
    image: Image.Image | None = None


def default_blocks(sheets, cover=None):
    """La portada (de la plantilla o la elegida) siempre va primero; luego tabla y plano de cada hoja."""
    blocks = [Block("cover")]
    for index, sheet in enumerate(sheets):
        if sheet.included:
            blocks += [Block("table", index), Block("drawing", index)]
    return blocks


def sync_blocks(blocks, sheets, cover=None):
    """Conserva los bloques del usuario y agrega o quita los de planos que cambiaron. La portada queda primero."""
    kept = [b for b in blocks if (b.kind in ("drawing", "table") and 0 <= b.sheet < len(sheets) and sheets[b.sheet].included)
            or b.kind in ("text", "image")]
    kept.insert(0, Block("cover"))
    for index, sheet in enumerate(sheets):
        if not sheet.included:
            continue
        for kind in ("table", "drawing"):
            if not any(b.kind == kind and b.sheet == index for b in kept):
                kept.append(Block(kind, index))
    return kept


def table_rows(sheet, document, index):
    """Filas de la tabla de mediciones: (marca, valores) y si usó tolerancia general."""
    placed = {mark.label for mark, *_ in layout(document[index], sheet.marks)}
    rows, general_used = [], False
    for mark in sorted(sheet.marks, key=lambda m: (list(KINDS).index(m.kind), m.label)):
        tolerance, low, high, general = tolerance_for(mark, sheet.general)
        general_used |= general
        notes = []
        if not mark.verified:
            notes.append("Verify reading")
        if mark.label not in placed:
            notes.append("No label space on drawing")
        rows.append((mark, (
            mark.label, mark.value, tolerance + (" *" if general else ""),
            fmt(low) if low is not None else "", fmt(high) if high is not None else "",
            "", None, " · ".join(notes),
        )))
    return rows, general_used


def fit_inches(pix, max_width, max_height):
    return Inches(min(max_width, max_height * pix.width / pix.height))


def export(document, sheets, destination, blocks, cover=None, sources=(), initials="", day=None):
    pdf_path = destination.with_name(destination.stem + " - plano.pdf")
    if any(pdf_path.resolve() == source.resolve() for source in sources):
        raise ValueError("Elige otro nombre para conservar los PDF de entrada.")
    if not any(sheet.included for sheet in sheets):
        raise ValueError("Incluye al menos una hoja.")
    report = Document()
    report.styles["Normal"].font.name = "Calibri"
    report.styles["Normal"].font.size = Pt(11)
    usable = PAGE_WIDTH - 2 * MARGIN_X
    covers = cover_pages(cover)

    # Sección 1: portada a página completa, sin márgenes, encabezado ni pie.
    section = report.sections[0]
    section.page_width, section.page_height = Inches(PAGE_WIDTH), Inches(PAGE_HEIGHT)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin", "header_distance", "footer_distance"):
        setattr(section, side, Inches(0))
    state = {"started": False, "break": False, "last": None}

    with fitz.open() as output, tempfile.TemporaryDirectory() as directory:
        folder = Path(directory)
        for number, image in enumerate(covers):
            path = folder / f"portada{number}.png"
            image.save(path)
            wide, tall = image.size
            width = min(PAGE_WIDTH, (PAGE_HEIGHT - 0.02) * wide / tall)
            paragraph = compact(report.add_paragraph())
            paragraph.add_run().add_picture(str(path), width=Inches(width))
            paragraph.paragraph_format.page_break_before = bool(number)
            page = output.new_page(width=PAGE_WIDTH * 72, height=PAGE_WIDTH * 72 * tall / wide)
            page.insert_image(page.rect, filename=str(path))
        if cover:  # el PDF marcado conserva la portada del usuario en vectores
            output.delete_pages(range(len(output)))
            with fitz.open(cover) as pdf:
                output.insert_pdf(pdf)
        # Mueve el salto de sección al párrafo de la portada para no dejar una hoja en blanco.
        last_cover = report.paragraphs[-1]
        report.add_section()
        content = report.sections[-1]
        break_paragraph = report.paragraphs[-1]._p
        last_cover._p.get_or_add_pPr().append(break_paragraph.pPr.sectPr)
        break_paragraph.getparent().remove(break_paragraph)
        content.left_margin = content.right_margin = Inches(MARGIN_X)
        content.top_margin, content.bottom_margin = Inches(MARGIN_TOP), Inches(MARGIN_BOTTOM)
        content.header_distance, content.footer_distance = Inches(0.3), Inches(0.35)
        numbering = OxmlElement("w:pgNumType")
        numbering.set(qn("w:start"), "1")
        content._sectPr.append(numbering)
        brand_header(content)
        brand_footer(content, footer_text(initials, day))

        def begin(block):
            same_page = (block.kind == "drawing" and state["last"] is not None
                         and state["last"].kind == "table" and state["last"].sheet == block.sheet)
            state["break"] = state["started"] and not same_page
            state["started"] = True
            state["last"] = block

        def mark_start(paragraph):
            if state["break"]:
                paragraph.paragraph_format.page_break_before = True
                state["break"] = False
            return paragraph

        def picture(path, width):
            paragraph = compact(report.add_paragraph())
            paragraph.add_run().add_picture(str(path), width=width)
            return mark_start(paragraph)

        def heading(text):
            return mark_start(section_title(report, text))

        for block in blocks:
            sheet = sheets[block.sheet] if block.sheet >= 0 else None
            if block.kind == "cover" or (sheet is not None and not sheet.included):
                continue
            begin(block)
            path = folder / "vista.png"
            if block.kind == "table":
                heading("Measurements")
                table = styled_table(report, MEASURE_TITLES, MEASURE_WIDTHS)
                rows, general_used = table_rows(sheet, document, block.sheet)
                for position, (mark, values) in enumerate(rows):
                    cells = styled_row(table, MEASURE_WIDTHS, values, position % 2 == 0, left=(7,))
                    status_cell(cells[6])
                    run = cells[0].paragraphs[0].runs[0]
                    run.bold, run.font.color.rgb = True, rgb_hex(KINDS[mark.kind][1])
                for position in range(len(rows), MIN_TABLE_ROWS):
                    styled_row(table, MEASURE_WIDTHS, [None] * len(MEASURE_TITLES), position % 2 == 0)
                legend(report)
                if general_used:
                    note = compact(report.add_paragraph())
                    run = note.add_run("* General tolerance from the drawing (no tolerance stated on the dimension).")
                    run.font.size = Pt(8)
            elif block.kind == "drawing":
                index = block.sheet
                marks = sorted(sheet.marks, key=lambda mark: (list(KINDS).index(mark.kind), mark.label))
                output.insert_pdf(document, from_page=index, to_page=index)
                page = output[-1]
                annotate(page, marks)
                if state["break"]:
                    heading(f"Drawing · {sheet.name} · {sheet.page_number}")
                pix = page.get_pixmap(matrix=fitz.Matrix(3, 3), alpha=False)
                pix.save(path)
                picture(path, fit_inches(pix, usable - 0.25, 4.85))
                if sheet.notes:
                    title = section_title(report, "Technical requirements")
                    title.paragraph_format.page_break_before = True
                    widths = (0.6, 5.8, 1.08)
                    checklist = styled_table(report, ("ID", "Requirement", "Status"), widths)
                    for number, note in enumerate(sheet.notes, 1):
                        cells = styled_row(checklist, widths, (f"N{number:02d}", note, None), number % 2 == 1, left=(1,))
                        cells[0].paragraphs[0].runs[0].bold = True
                        status_cell(cells[2])
            elif block.kind in ("text", "image"):
                heading(block.title or ("Image" if block.kind == "image" else "Notes"))
                if block.kind == "image" and block.image is not None:
                    block.image.convert("RGB").save(path)
                    wide, tall = block.image.size
                    box = (usable, 7.6 if block.text.strip() else 8.4)
                    picture(path, Inches(min(box[0], box[1] * wide / tall)))
                for line in block.text.splitlines():
                    report.add_paragraph(line)
        output.save(pdf_path)
        report.save(destination)
    return pdf_path


# ---------------------------------------------------------------------------
# Aplicación / Application
# ---------------------------------------------------------------------------
class App:
    def __init__(self, root):
        self.root = root
        self.sources = []
        self.sheets = []
        self.locations = []
        self.scanning = False
        self.area_corner = None
        self.area_mode = None
        self.document = None
        self.index = 0
        self.zoom = 1
        self.selected = None
        self.adding = False
        self.warning = ""
        self.positions = []
        self.cover = None
        self.blocks = []
        self.composer = None
        root.title("Cotas / Dimensions")
        root.geometry("1280x800")
        top = ttk.Frame(root, padding=8)
        top.pack(fill="x")
        self.open_button = ttk.Button(top, text="Abrir / Open PDF", command=self.open)
        self.open_button.pack(side="left", padx=3)
        self.export_button = ttk.Button(top, text="Vista previa / Preview ▶", command=self.open_composer, state="disabled")
        self.export_button.pack(side="left", padx=3)
        self.scan_button = ttk.Button(top, text="Detectar / Detect", command=self.scan_included, state="disabled")
        self.scan_button.pack(side="left", padx=3)
        self.cover_button = ttk.Button(top, text="Portada / Cover PDF", command=self.choose_cover)
        self.cover_button.pack(side="left", padx=3)
        for title, action in (
            ("◀", lambda: self.change_page(-1)), ("▶", lambda: self.change_page(1)),
            ("− Zoom", lambda: self.change_zoom(-1)), ("+ Zoom", lambda: self.change_zoom(1)),
            ("↺ Girar / Rotate", lambda: self.rotate(-90)), ("↻ Girar / Rotate", lambda: self.rotate(90)),
        ):
            ttk.Button(top, text=title, command=action).pack(side="left", padx=3)
        key = ttk.Frame(top)
        key.pack(side="right")
        self.initials = tk.StringVar(value="BE")
        ttk.Entry(top, textvariable=self.initials, width=5).pack(side="right", padx=(2, 10))
        ttk.Label(top, text="Iniciales / Initials").pack(side="right")
        for kind, (name, _, color) in KINDS.items():
            tk.Label(key, text=f"{kind} {name.split(' / ')[0]}", fg=color, font=("Arial", 9, "bold")).pack(side="left", padx=5)
        picker = ttk.Frame(root, padding=(8, 0, 8, 6))
        picker.pack(fill="x")
        self.sheet_picker = ttk.Combobox(picker, state="disabled")
        self.sheet_picker.pack(side="left", fill="x", expand=True, padx=3)
        self.sheet_picker.bind("<<ComboboxSelected>>", lambda event: self.go_to_sheet(self.sheet_picker.current()))
        self.include = tk.BooleanVar(value=True)
        self.include_button = ttk.Checkbutton(picker, text="Incluir / Include", variable=self.include,
                                              command=self.toggle_sheet, state="disabled")
        self.include_button.pack(side="left", padx=6)
        self.status = tk.StringVar(value="Abre uno o varios PDF. / Open one or more PDFs.")
        ttk.Label(root, textvariable=self.status, padding=8, wraplength=1200).pack(side="bottom", fill="x")
        split = ttk.Panedwindow(root, orient="horizontal")
        split.pack(fill="both", expand=True)
        drawing, sidebar = ttk.Frame(split), ttk.Frame(split, padding=7)
        split.add(drawing, weight=4)
        split.add(sidebar, weight=2)
        drawing.columnconfigure(0, weight=1)
        drawing.rowconfigure(0, weight=1)
        self.canvas = tk.Canvas(drawing, background="#edf1f6", highlightthickness=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        for orient, row, column, sticky in (("horizontal", 1, 0, "ew"), ("vertical", 0, 1, "ns")):
            axis = "x" if orient == "horizontal" else "y"
            bar = ttk.Scrollbar(drawing, orient=orient, command=getattr(self.canvas, axis + "view"))
            bar.grid(row=row, column=column, sticky=sticky)
            self.canvas.configure(**{axis + "scrollcommand": bar.set})
        self.canvas.bind("<Button-1>", self.click)
        self.canvas.bind("<Configure>", self.resize)
        self.pending_resize = None
        self.tree = ttk.Treeview(sidebar, columns=("label", "zone", "value", "review"), show="headings", selectmode="browse")
        for key_, title, width in (("label", "ID", 48), ("zone", "Zona", 42), ("value", "Cota / Dim.", 90),
                                   ("review", "Estado / Status", 115)):
            self.tree.heading(key_, text=title)
            self.tree.column(key_, width=width, stretch=key_ == "value")
        for kind, (_, _, color) in KINDS.items():
            self.tree.tag_configure(kind, foreground=color)
        scroll = ttk.Scrollbar(sidebar, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        buttons = ttk.Frame(sidebar)
        buttons.pack(side="bottom", fill="x", pady=6)
        for title, action in (("Agregar / Add", self.start_add), ("Editar / Edit", self.edit),
                              ("Quitar / Remove", self.remove), ("Notas / Notes", self.edit_notes),
                              ("Leer notas / Read notes", lambda: self.start_area("notes")),
                              ("Zona de cotas / Dim. area", lambda: self.start_area("dimensions")),
                              ("Hoja completa / Full sheet", lambda: self.set_dimension_area(None))):
            ttk.Button(buttons, text=title, command=action).pack(fill="x", pady=2)
        scroll.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.select)
        self.tree.bind("<Double-1>", lambda event: self.edit())

    def all_marks(self):
        return [mark for sheet in self.sheets for mark in sheet.marks]

    def open(self):
        paths = [Path(name) for name in filedialog.askopenfilenames(filetypes=[("Planos PDF", "*.pdf")])]
        if not paths:
            return
        if self.document and not messagebox.askyesno(
            "Abrir otros planos", "¿Cambiar de lote? Exporta primero si quieres conservar la revisión actual."
        ):
            return
        document = fitz.open()
        sheets, locations, errors = [], [], []
        for source in paths:
            try:
                with fitz.open(source) as pdf:
                    if pdf.needs_pass or not pdf.page_count:
                        raise ValueError("PDF protegido o vacío.")
                    document.insert_pdf(pdf)
                    for index in range(pdf.page_count):
                        sheets.append(Sheet(source.name, index + 1))
                        locations.append((source, index))
            except (RuntimeError, OSError, ValueError) as error:
                errors.append(f"{source.name}: {error}")
        if errors:
            messagebox.showwarning("Archivos omitidos", "\n".join(errors))
        if not sheets:
            document.close()
            return
        if self.document:
            self.document.close()
        self.document, self.sheets, self.locations = document, sheets, locations
        self.sources = paths
        self.index = 0
        self.warning = ""
        self.zoom = 1
        self.selected = None
        self.blocks = []
        self.sheet_picker.config(state="readonly")
        self.include_button.config(state="normal")
        self.update_picker()
        self.go_to_sheet(0)

    def update_picker(self):
        self.sheet_picker.config(values=[
            sheet.title + ("" if sheet.included else " · omitida") for sheet in self.sheets
        ])
        self.sheet_picker.current(self.index if self.index < len(self.sheets) else 0)

    def toggle_sheet(self):
        self.sheets[self.index].included = self.include.get()
        self.update_picker()
        self.update_status()

    def scan_included(self):
        targets = [(index, self.locations[index], sheet.dimension_area, sheet.turn) for index, sheet in enumerate(self.sheets)
                   if sheet.included and not sheet.scanned]
        if self.scanning or not targets:
            return
        if self.area_mode == "dimensions":
            self.area_mode, self.area_corner = None, None
        self.scanning = True
        self.open_button.config(state="disabled")
        self.update_status()
        threading.Thread(target=self.scan, args=(targets,), daemon=True).start()

    def scan(self, targets):
        engine = find_tesseract()
        results, warnings = [], []
        if not engine:
            warnings.append("OCR no disponible (instala Tesseract). Se leyó solo el texto seleccionable.")
        for position, (index, (source, page_number), area, turn) in enumerate(targets, 1):
            self.root.after(0, self.scan_progress, position, len(targets), source.name, page_number + 1)
            try:
                with fitz.open(source) as pdf:
                    page = pdf[page_number]
                    if turn:
                        page.set_rotation((page.rotation + turn) % 360)  # solo en memoria: el PDF original no se toca
                    try:
                        marks = detect(page, engine, area)
                    except (subprocess.SubprocessError, OSError):
                        marks = detect(page, None, area)
                        warnings.append(f"OCR parcial en {source.name}, hoja {page_number + 1}.")
                    results.append((index, marks, detect_notes(page), general_tolerances(page)))
            except (RuntimeError, OSError, ValueError, IndexError) as error:
                warnings.append(f"{source.name}, hoja {page_number + 1}: {error}")
        self.root.after(0, self.finish_scan, results, warnings)

    def scan_progress(self, position, count, name, page_number):
        self.status.set(f"Detectando {position}/{count} · {name} · hoja {page_number}.")

    def finish_scan(self, results, warnings):
        for index, marks, notes, general in results:
            sheet = self.sheets[index]
            fresh = [mark for mark in marks if not any(mark.box.intersects(old.box) for old in sheet.marks)]
            number_marks(fresh, self.document[index].rect, self.all_marks())
            sheet.marks.extend(fresh)
            if not sheet.notes_edited:
                sheet.notes = notes
            sheet.general = general
            sheet.scanned = True
        self.scanning = False
        self.warning = warnings[0] if warnings else ""
        self.open_button.config(state="normal")
        self.refresh()
        if warnings:
            messagebox.showwarning("Resultado de detección", "\n".join(warnings))

    def update_status(self):
        sheet = self.sheets[self.index]
        included = [item for item in self.sheets if item.included]
        pending = sum(not item.scanned for item in included)
        self.scan_button.config(state="normal" if pending and not self.scanning else "disabled")
        self.export_button.config(state="normal" if included and not pending and not self.scanning else "disabled")
        details = "Incluida" if sheet.included else "Omitida"
        if self.scanning:
            hint = "Detectando cotas y notas en las hojas seleccionadas."
        elif self.area_mode:
            hint = ("Marca dos esquinas de la zona de cotas." if self.area_mode == "dimensions"
                    else "Marca dos esquinas de la zona de notas.")
        elif self.adding:
            hint = "Haz clic sobre la cota para agregarla."
        elif pending:
            hint = f"{pending} hojas incluidas pendientes de detectar."
        else:
            hint = self.warning
        self.status.set(
            f"{self.index + 1}/{len(self.sheets)} · {details} · {len(included)} incluidas · "
            f"{len(sheet.marks)} cotas · {len(sheet.notes)} notas. {hint}"
        )

    def refresh(self):
        marks = self.sheets[self.index].marks
        self.positions = layout(self.document[self.index], marks)
        placed = {mark.label for mark, *_ in self.positions}
        self.tree.delete(*self.tree.get_children())
        for mark in sorted(marks, key=lambda m: (list(KINDS).index(m.kind), m.label)):
            self.tree.insert("", "end", iid=mark.label, tags=(mark.kind,), values=(
                mark.label, mark.zone, mark.value,
                ("Revisada / Checked" if mark.verified else "Por revisar / Verify") if mark.label in placed
                else "Sin espacio / No space"
            ))
        if self.selected:
            self.tree.selection_set(self.selected.label)
            self.tree.see(self.selected.label)
        self.render()
        self.update_status()

    def edit_notes(self, initial=None):
        if not self.document:
            return
        sheet = self.sheets[self.index]
        dialog = tk.Toplevel(self.root)
        dialog.title("Notas de " + sheet.title)
        dialog.transient(self.root)
        ttk.Label(dialog, text="Escribe o corrige un requisito por línea.", padding=8).pack(anchor="w")
        editor = tk.Text(dialog, width=90, height=15, wrap="word")
        editor.pack(fill="both", expand=True, padx=8)
        editor.insert("1.0", "\n".join(initial if initial is not None else sheet.notes))

        def save_notes():
            sheet.notes = [line.strip() for line in editor.get("1.0", "end").splitlines() if line.strip()]
            sheet.notes_edited = True
            self.update_status()
            dialog.destroy()

        actions = ttk.Frame(dialog, padding=8)
        actions.pack(fill="x")
        ttk.Button(actions, text="Guardar notas", command=save_notes).pack(side="right")
        ttk.Button(actions, text="Cancelar", command=dialog.destroy).pack(side="right", padx=6)
        dialog.grab_set()
        editor.focus_set()

    def start_area(self, mode):
        if self.document and not (self.scanning and mode == "dimensions"):
            self.adding = False
            self.area_mode = None if self.area_mode == mode else mode
            self.area_corner = None
            self.update_status()

    def set_dimension_area(self, area):
        if not self.document or self.scanning:
            return
        sheet = self.sheets[self.index]
        if sheet.dimension_area != area:
            sheet.dimension_area = area
            sheet.scanned = False
            sheet.marks[:] = [mark for mark in sheet.marks if mark.verified]
            self.selected = None
        self.area_mode, self.area_corner = None, None
        self.adding = False
        self.refresh()

    def capture_area(self, page, point):
        if self.area_corner is None:
            self.area_corner = point
            return
        area = fitz.Rect(self.area_corner, point).normalize()
        mode = self.area_mode
        self.area_mode, self.area_corner = None, None
        self.update_status()
        if area.width < 2 or area.height < 2:
            return
        if mode == "dimensions":
            self.set_dimension_area(area)
            return
        try:
            notes = read_note_area(page, area, find_tesseract())
        except (subprocess.SubprocessError, OSError) as error:
            messagebox.showwarning("Lectura de notas", str(error))
            return
        if notes:
            self.edit_notes(notes)
        else:
            messagebox.showinfo("Lectura de notas", "No se encontró texto en esa zona. Puedes escribirlo con Editar notas.")

    def resize(self, _event):
        if self.pending_resize:
            self.root.after_cancel(self.pending_resize)
        self.pending_resize = self.root.after(100, self.render)

    def render(self):
        self.pending_resize = None
        if not self.document:
            return
        self.canvas.delete("all")
        page = self.document[self.index]
        self.scale = self.zoom * min(
            max(1, self.canvas.winfo_width() - 4) / page.rect.width,
            max(1, self.canvas.winfo_height() - 4) / page.rect.height,
        )
        pix = page.get_pixmap(matrix=fitz.Matrix(self.scale, self.scale), alpha=False)
        self.preview = ImageTk.PhotoImage(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
        self.canvas.create_image(0, 0, anchor="nw", image=self.preview)
        self.canvas.configure(scrollregion=(0, 0, pix.width, pix.height))
        area = self.sheets[self.index].dimension_area
        if area is not None:
            self.canvas.create_rectangle(*(coordinate * self.scale for coordinate in area),
                                         outline="#147753", dash=(7, 4), width=2)
        self.draw_marks()

    def draw_marks(self):
        self.canvas.delete("marks")
        if not self.document or not hasattr(self, "scale"):
            return
        for mark, rect, start, tip, font in self.positions:
            s = self.scale
            color = "#111111" if mark is self.selected else KINDS[mark.kind][2]
            self.canvas.create_line(start.x * s, start.y * s, tip.x * s, tip.y * s,
                                    arrow="last", arrowshape=(5, 6, 2), fill=color, tags="marks")
            self.canvas.create_rectangle(*(coordinate * s for coordinate in rect),
                                         outline=color, fill="#fff9c4" if mark is self.selected else "#ffffff",
                                         width=2 if mark is self.selected else 1, tags="marks")
            self.canvas.create_text((rect.x0 + rect.x1) * s / 2, (rect.y0 + rect.y1) * s / 2,
                                    text=mark.label, fill=color, font=("Arial", -max(6, round(font * s)), "bold"),
                                    tags="marks")

    def select(self, _event):
        ids = self.tree.selection()
        if ids and self.document:
            self.selected = next((m for m in self.sheets[self.index].marks if m.label == ids[0]), None)
            self.draw_marks()

    def change_page(self, delta):
        if self.document and 0 <= self.index + delta < len(self.sheets):
            self.go_to_sheet(self.index + delta)

    def go_to_sheet(self, index):
        self.index = index
        self.selected = self.area_corner = None
        self.adding, self.area_mode = False, None
        self.sheet_picker.current(index)
        self.include.set(self.sheets[index].included)
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)
        self.refresh()

    def change_zoom(self, delta):
        self.zoom = min(4, max(1, self.zoom + 0.5 * delta))
        self.render()

    def start_add(self):
        if self.document:
            self.area_mode, self.area_corner = None, None
            self.adding = not self.adding
            self.update_status()

    def click(self, event):
        if not self.document or not hasattr(self, "scale"):
            return
        point = fitz.Point(self.canvas.canvasx(event.x) / self.scale, self.canvas.canvasy(event.y) / self.scale)
        page = self.document[self.index]
        if point not in page.rect:
            return
        if self.area_mode:
            self.capture_area(page, point)
            return
        if self.adding:
            value = simpledialog.askstring("Agregar cota", "Escribe la cota tal como aparece en el plano.\n"
                                           "Ej.: 52±0.1, Ø10, R20.4, 2-Ø6.2, 30°, M6", parent=self.root)
            self.adding = False
            value = clean_value(value) if value else ""
            if value:
                box = (fitz.Rect(point, point) + (-1, -1, 1, 1)) & page.rect
                mark = Mark(value, box, True, "", zone_of(box, page.rect))
                mark.label = next_label(mark.kind, self.all_marks())
                self.selected = mark
                self.sheets[self.index].marks.append(mark)
                self.refresh()
            self.update_status()
            return
        for mark, rect, *_ in self.positions:
            if point in rect or point in mark.box:
                self.tree.selection_set(mark.label)
                self.tree.see(mark.label)
                return

    def edit(self):
        if self.selected:
            value = simpledialog.askstring("Editar o confirmar cota", "Revisa la lectura y pulsa Aceptar.",
                                           initialvalue=self.selected.value, parent=self.root)
            value = clean_value(value) if value else ""
            if value:
                old_kind = self.selected.kind
                self.selected.value = value
                self.selected.verified = True
                if self.selected.kind != old_kind:
                    # El tipo cambió (p. ej. una "L" que en realidad era "Ø"): se renumera para mantener la nomenclatura.
                    self.selected.label = next_label(self.selected.kind, self.all_marks())
                self.refresh()

    def remove(self):
        if self.selected:
            self.sheets[self.index].marks.remove(self.selected)
            self.selected = None
            self.refresh()

    def rotate(self, delta):
        """Gira la hoja actual y lleva con ella las cotas, etiquetas movidas y la zona de cotas."""
        if not self.document or self.scanning:
            return
        page, sheet = self.document[self.index], self.sheets[self.index]
        before = fitz.Matrix(page.rotation_matrix)
        page.set_rotation((page.rotation + delta) % 360)
        change = ~before * page.rotation_matrix
        for mark in sheet.marks:
            mark.box = fitz.Rect(mark.box) * change
            if mark.manual is not None:
                mark.manual = fitz.Rect(mark.manual) * change
            mark.zone = zone_of(mark.box, page.rect)
        if sheet.dimension_area is not None:
            sheet.dimension_area = fitz.Rect(sheet.dimension_area) * change
        sheet.turn = (sheet.turn + delta) % 360
        self.area_corner = None
        self.canvas.xview_moveto(0)
        self.canvas.yview_moveto(0)
        self.refresh()

    def choose_cover(self):
        if self.cover and messagebox.askyesno(
                "Portada", f"Ya hay una portada ({self.cover.name}).\n¿Quitarla y volver a la portada de la plantilla?"):
            self.cover = None
            self.cover_button.config(text="Portada / Cover PDF")
            self.blocks = sync_blocks(self.blocks, self.sheets, None)
            return
        name = filedialog.askopenfilename(title="PDF de portada / Cover PDF", filetypes=[("PDF", "*.pdf")])
        if not name:
            return
        try:
            with fitz.open(name) as pdf:
                if pdf.needs_pass or not pdf.page_count:
                    raise ValueError("PDF protegido o vacío.")
        except (RuntimeError, OSError, ValueError) as error:
            messagebox.showerror("Portada", f"{Path(name).name}: {error}")
            return
        self.cover = Path(name)
        self.cover_button.config(text=f"Portada: {self.cover.name[:22]}")
        self.blocks = sync_blocks(self.blocks, self.sheets, self.cover)

    def open_composer(self):
        if not self.document:
            return
        if self.composer is not None and self.composer.window.winfo_exists():
            self.composer.window.lift()
            return
        self.blocks = sync_blocks(self.blocks, self.sheets, self.cover) if self.blocks \
            else default_blocks(self.sheets, self.cover)
        self.composer = Composer(self)

    def export_now(self):
        path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Documento Word", "*.docx")],
                                            initialfile="Inspección de planos.docx")
        if not path:
            return
        destination = Path(path)
        sidecar = destination.with_name(destination.stem + " - plano.pdf")
        if sidecar.exists() and sidecar.resolve() not in {source.resolve() for source in self.sources} and not messagebox.askyesno(
            "Reemplazar plano marcado", f"Ya existe {sidecar.name}. ¿Quieres reemplazarlo?"
        ):
            return
        try:
            pdf_path = export(self.document, self.sheets, destination, self.blocks, self.cover, self.sources,
                              self.initials.get())
        except (OSError, RuntimeError, ValueError) as error:
            messagebox.showerror("Error al exportar", str(error))
            return
        messagebox.showinfo("Exportación terminada", f"{destination.name}\n{pdf_path.name}\n\n{destination.parent}")


def ask_block(parent, block, heading):
    """Ventana para escribir o pegar el título y el texto de un bloque. Devuelve (título, texto) o None."""
    dialog = tk.Toplevel(parent)
    dialog.title(heading)
    dialog.transient(parent)
    result = []
    ttk.Label(dialog, text="Título / Title", padding=(8, 8, 8, 0)).pack(anchor="w")
    title = ttk.Entry(dialog, width=90)
    title.pack(fill="x", padx=8)
    title.insert(0, block.title)
    ttk.Label(dialog, text="Texto (puedes pegar con Ctrl+V) / Text", padding=(8, 8, 8, 0)).pack(anchor="w")
    body = tk.Text(dialog, width=90, height=16, wrap="word", undo=True)
    body.pack(fill="both", expand=True, padx=8)
    body.insert("1.0", block.text)

    def accept():
        result.append((title.get().strip(), body.get("1.0", "end").strip("\n")))
        dialog.destroy()

    actions = ttk.Frame(dialog, padding=8)
    actions.pack(fill="x")
    ttk.Button(actions, text="Aceptar", command=accept).pack(side="right")
    ttk.Button(actions, text="Cancelar", command=dialog.destroy).pack(side="right", padx=6)
    dialog.grab_set()
    body.focus_set()
    dialog.wait_window()
    return result[0] if result else None


def load_image(source):
    image = Image.open(source) if not isinstance(source, Image.Image) else source
    image = image.convert("RGB")
    if max(image.size) > 2600:
        image.thumbnail((2600, 2600))
    return image


class Composer:
    """Vista previa del reporte: ordena bloques, mueve etiquetas y agrega textos e imágenes antes de exportar."""

    def __init__(self, app):
        self.app = app
        self.window = tk.Toplevel(app.root)
        self.window.title("Vista previa del reporte / Report preview")
        self.window.geometry("1280x820")
        self.scale = 1.0
        self.positions = []
        self.drag = None
        self.preview = None
        top = ttk.Frame(self.window, padding=8)
        top.pack(fill="x")
        ttk.Button(top, text="Exportar todo / Export all", command=app.export_now).pack(side="right", padx=3)
        self.hint = tk.StringVar()
        ttk.Label(top, textvariable=self.hint, wraplength=900).pack(side="left", padx=3)
        split = ttk.Panedwindow(self.window, orient="horizontal")
        split.pack(fill="both", expand=True)
        side, view = ttk.Frame(split, padding=7), ttk.Frame(split)
        split.add(side, weight=1)
        split.add(view, weight=4)
        self.list = tk.Listbox(side, activestyle="dotbox", exportselection=False, width=38)
        self.list.pack(side="top", fill="both", expand=True)
        self.list.bind("<<ListboxSelect>>", lambda event: self.show())
        buttons = ttk.Frame(side)
        buttons.pack(side="bottom", fill="x", pady=6)
        for title, action in (
            ("▲ Subir / Up", lambda: self.move(-1)), ("▼ Bajar / Down", lambda: self.move(1)),
            ("Editar texto / Edit text", self.edit), ("Quitar / Remove", self.remove),
            ("+ Texto o nota / Add text", self.add_text),
            ("+ Imagen (archivo) / Add image", self.add_image_file),
            ("+ Pegar imagen / Paste image", self.paste_image),
        ):
            ttk.Button(buttons, text=title, command=action).pack(fill="x", pady=2)
        view.columnconfigure(0, weight=1)
        view.rowconfigure(0, weight=1)
        self.canvas = tk.Canvas(view, background="#d9dee5", highlightthickness=0)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        for orient, row, column, sticky in (("horizontal", 1, 0, "ew"), ("vertical", 0, 1, "ns")):
            axis = "x" if orient == "horizontal" else "y"
            bar = ttk.Scrollbar(view, orient=orient, command=getattr(self.canvas, axis + "view"))
            bar.grid(row=row, column=column, sticky=sticky)
            self.canvas.configure(**{axis + "scrollcommand": bar.set})
        self.canvas.bind("<ButtonPress-1>", self.press)
        self.canvas.bind("<B1-Motion>", self.motion)
        self.canvas.bind("<ButtonRelease-1>", self.release)
        self.canvas.bind("<Double-Button-1>", self.reset_label)
        self.canvas.bind("<Configure>", lambda event: self.show())
        self.window.bind("<Control-v>", lambda event: self.paste_image() if self.window.focus_get() is not None
                         and not isinstance(self.window.focus_get(), (tk.Text, ttk.Entry)) else None)
        self.fill()

    # --- lista de bloques ---
    def name_of(self, block):
        sheet = self.app.sheets[block.sheet].title if block.sheet >= 0 else ""
        return {"cover": "Portada / Cover", "drawing": f"Plano · {sheet}", "table": f"Tabla · {sheet}",
                "text": f"Texto · {block.title or '(sin título)'}",
                "image": f"Imagen · {block.title or '(sin título)'}"}[block.kind]

    def fill(self, select=0):
        self.list.delete(0, "end")
        for block in self.app.blocks:
            self.list.insert("end", self.name_of(block))
        if self.app.blocks:
            select = min(max(select, 0), len(self.app.blocks) - 1)
            self.list.selection_set(select)
            self.list.see(select)
        self.show()

    def current(self):
        chosen = self.list.curselection()
        return chosen[0] if chosen else None

    def move(self, delta):
        index = self.current()
        blocks = self.app.blocks
        if index is None or not 0 <= index + delta < len(blocks) or "cover" in (blocks[index].kind, blocks[index + delta].kind):
            return
        blocks[index], blocks[index + delta] = blocks[index + delta], blocks[index]
        self.fill(index + delta)

    def remove(self):
        index = self.current()
        if index is None:
            return
        block = self.app.blocks[index]
        if block.kind == "cover":
            messagebox.showinfo("Portada", "La portada siempre va al inicio. Cámbiala con el botón Portada de la ventana principal.",
                                parent=self.window)
            return
        del self.app.blocks[index]
        self.fill(index)

    def insert_block(self, block):
        index = self.current()
        at = len(self.app.blocks) if index is None else index + 1
        self.app.blocks.insert(at, block)
        self.fill(at)

    def add_text(self):
        block = Block("text")
        answer = ask_block(self.window, block, "Texto o nota / Text or note")
        if answer and (answer[0] or answer[1]):
            block.title, block.text = answer
            self.insert_block(block)

    def add_image_file(self):
        name = filedialog.askopenfilename(parent=self.window, title="Imagen / Image",
                                          filetypes=[("Imágenes", "*.png *.jpg *.jpeg *.bmp *.gif *.webp *.tif *.tiff")])
        if name:
            try:
                self.add_image(load_image(name), Path(name).stem)
            except (OSError, ValueError) as error:
                messagebox.showerror("Imagen", str(error), parent=self.window)

    def paste_image(self):
        try:
            from PIL import ImageGrab
            grabbed = ImageGrab.grabclipboard()
        except (ImportError, OSError, NotImplementedError):
            grabbed = None
        if isinstance(grabbed, list):
            grabbed = next((name for name in grabbed if str(name).lower().endswith(
                (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp", ".tif", ".tiff"))), None)
        if grabbed is None:
            messagebox.showinfo("Pegar imagen", "No hay una imagen en el portapapeles. Copia una captura o imagen y vuelve a intentar.",
                                parent=self.window)
            return
        try:
            self.add_image(load_image(grabbed), "")
        except (OSError, ValueError) as error:
            messagebox.showerror("Imagen", str(error), parent=self.window)

    def add_image(self, image, title):
        block = Block("image", title=title, image=image)
        answer = ask_block(self.window, block, "Título y pie de la imagen / Image title and caption")
        if answer is None:
            return
        block.title, block.text = answer
        self.insert_block(block)

    def edit(self):
        index = self.current()
        if index is None:
            return
        block = self.app.blocks[index]
        if block.kind not in ("text", "image"):
            messagebox.showinfo("Editar", "Las notas técnicas se editan con el botón Notas de la ventana principal.",
                                parent=self.window)
            return
        answer = ask_block(self.window, block, "Editar / Edit")
        if answer is not None:
            block.title, block.text = answer
            self.fill(index)

    # --- vista previa ---
    def show(self):
        self.canvas.delete("all")
        self.positions = []
        index = self.current()
        if index is None:
            self.hint.set("Agrega textos o imágenes con los botones de la izquierda.")
            return
        block = self.app.blocks[index]
        width, height = max(1, self.canvas.winfo_width() - 4), max(1, self.canvas.winfo_height() - 4)
        if block.kind == "drawing":
            page = self.app.document[block.sheet]
            self.scale = min(width / page.rect.width, height / page.rect.height)
            self.positions = layout(page, self.app.sheets[block.sheet].marks)
            pix = page.get_pixmap(matrix=fitz.Matrix(self.scale, self.scale), alpha=False)
            self.put_image(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
            self.draw_labels(block)
            self.hint.set("Arrastra una etiqueta para colocarla donde quieras; doble clic la regresa a su lugar automático.")
        elif block.kind == "cover":
            pages = cover_pages(self.app.cover)
            image = pages[0].copy()
            image.thumbnail((width, height))
            self.put_image(image)
            source = self.app.cover.name if self.app.cover else "plantilla Taurus"
            self.hint.set(f"Portada ({source}): {len(pages)} página(s) al inicio del Word y del PDF marcado.")
        elif block.kind == "image" and block.image is not None:
            image = block.image.copy()
            image.thumbnail((width, max(1, height - 70)))
            self.put_image(image)
            self.canvas.create_text(8, image.height + 12, anchor="nw", width=max(100, width - 16),
                                    text=f"{block.title}\n{block.text}", font=("Arial", 11))
            self.hint.set("Imagen con su título y pie. Usa Editar texto para cambiarlos.")
        else:
            sheet = self.app.sheets[block.sheet] if block.sheet >= 0 else None
            if block.kind == "table":
                rows, _ = table_rows(sheet, self.app.document, block.sheet)
                lines = [f"{'ID':<5}{'Cota':<14}{'Tol.':<10}{'Mín':>9}{'Máx':>9}   Observaciones"]
                lines += [f"{v[0]:<5}{v[1]:<14}{v[2]:<10}{v[3]:>9}{v[4]:>9}   {v[7]}" for _, v in rows]
                if sheet.notes:
                    lines += ["", "Notas técnicas:"] + [f"N{n:02d}  {note}" for n, note in enumerate(sheet.notes, 1)]
                self.hint.set("Tabla de mediciones de esta hoja (en el Word lleva lista de estado; las notas técnicas van después del plano).")
            else:
                lines = [block.title, ""] + block.text.splitlines()
                self.hint.set("Texto libre. Usa Editar texto para cambiarlo.")
            self.canvas.create_text(10, 10, anchor="nw", text="\n".join(lines), font=("Courier New", 10),
                                    width=max(300, width - 20))
        self.canvas.configure(scrollregion=self.canvas.bbox("all") or (0, 0, width, height))

    def put_image(self, image):
        self.preview = ImageTk.PhotoImage(image)
        self.canvas.create_image(0, 0, anchor="nw", image=self.preview)

    def draw_labels(self, block):
        self.canvas.delete("marks")
        s = self.scale
        for mark, rect, start, tip, font in self.positions:
            color = KINDS[mark.kind][2]
            manual = mark.manual is not None
            self.canvas.create_line(start.x * s, start.y * s, tip.x * s, tip.y * s, arrow="last",
                                    arrowshape=(5, 6, 2), fill=color, tags="marks")
            self.canvas.create_rectangle(*(c * s for c in rect), outline=color, width=2 if manual else 1,
                                         fill="#fff9c4" if manual else "#ffffff", tags="marks")
            self.canvas.create_text((rect.x0 + rect.x1) * s / 2, (rect.y0 + rect.y1) * s / 2, text=mark.label,
                                    fill=color, font=("Arial", -max(6, round(font * s)), "bold"), tags="marks")

    # --- arrastrar etiquetas ---
    def block_marks(self):
        index = self.current()
        block = self.app.blocks[index] if index is not None else None
        return block if block is not None and block.kind == "drawing" else None

    def point(self, event):
        return fitz.Point(self.canvas.canvasx(event.x) / self.scale, self.canvas.canvasy(event.y) / self.scale)

    def press(self, event):
        if not self.block_marks():
            return
        point = self.point(event)
        for position, (mark, rect, *_rest) in reversed(list(enumerate(self.positions))):
            if point in rect:
                self.drag = (position, point.x - rect.x0, point.y - rect.y0)
                return

    def motion(self, event):
        block = self.block_marks()
        if not self.drag or not block:
            return
        position, dx, dy = self.drag
        mark, rect, _, _, font = self.positions[position]
        page = self.app.document[block.sheet]
        point = self.point(event)
        x = min(max(point.x - dx, page.rect.x0), page.rect.x1 - rect.width)
        y = min(max(point.y - dy, page.rect.y0), page.rect.y1 - rect.height)
        moved = fitz.Rect(x, y, x + rect.width, y + rect.height)
        start, tip = connect(moved, mark.box)
        self.positions[position] = (mark, moved, start, tip, font)
        mark.manual = moved
        self.draw_labels(block)

    def release(self, _event):
        block = self.block_marks()
        if self.drag and block:
            self.positions = layout(self.app.document[block.sheet], self.app.sheets[block.sheet].marks)
            self.draw_labels(block)
        self.drag = None

    def reset_label(self, event):
        block = self.block_marks()
        if not block:
            return
        point = self.point(event)
        for mark, rect, *_rest in reversed(self.positions):
            if point in rect and mark.manual is not None:
                mark.manual = None
                self.positions = layout(self.app.document[block.sheet], self.app.sheets[block.sheet].marks)
                self.draw_labels(block)
                return


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
