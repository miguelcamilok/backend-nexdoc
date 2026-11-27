"""
Rótulos — label text, observations for the review screen, and the Excel.
"""

import os
import re
from typing import Dict, List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from rapidfuzz import fuzz

from services.rotulos_parser import read_resolution
from utils.text import normalize

# Template "modelo rotulo titulos.xlsx": widths of A..G and the row height.
COLUMN_WIDTHS = {"A": 2.45, "B": 5.54, "C": 9.45, "D": 89.45, "E": 20.45, "F": 14.45, "G": 7.82}
ROW_HEIGHT = 33.65
FIRST_ROW = 3
FONT_SIZES = (26, 24, 22)
# B:G of the template at Excel's ~7 px per width unit, 96 dpi; minus the cell padding.
BLOCK_IN = sum(w for c, w in COLUMN_WIDTHS.items() if c != "A") * 7 / 96
PAD_IN = 0.08
LABEL_WIDTH_PT = (BLOCK_IN - 2 * PAD_IN) * 72

ABBREVIATIONS = [
    (r"\bINSTITUCI[OÓ]N EDUCATIVA\b", "I.E."),
    (r"\bCENTRO EDUCATIVO\b", "C.E."),
]
# Descriptive wording dropped only when a label does not fit. Never proper names, SEDE <X>, or a "Y …" part.
FILLER = [
    r"\bFUNDACI[OÓ]N PARA LA EDUCACI[OÓ]N AGROPECUARIA\s+",
]

SIMILAR_ENOUGH = 70  # below this the folder probably holds another person's file


def _font(size_px: int):
    from PIL import ImageFont

    for name in ("calibrib.ttf", "Calibri Bold.ttf", "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(name, size_px)
        except OSError:
            continue
    return ImageFont.load_default(size_px)  # shortcut: generic font when Calibri is missing (non-Windows server)


def text_width_pt(text: str, size_pt: int) -> float:
    """Width of the text in Calibri Bold, measured at 4x for precision."""
    return _font(size_pt * 4).getlength(text) / 4


def fit(text: str) -> Tuple[int, bool]:
    """Font size for a label, and whether it needs a second line. Shared by the Excel and the PDF."""
    for size in FONT_SIZES:
        if text_width_pt(text, size) <= LABEL_WIDTH_PT:
            return size, False
    return FONT_SIZES[-1], True


def clean_name(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip().upper()


def abbreviate_predio(municipio: str, predio: str) -> str:
    """Shorten a predio only as far as needed for the label to fit."""
    steps = ABBREVIATIONS + [(f, "") for f in FILLER]
    for pattern, repl in steps:
        if not fit(f"{municipio}/{predio}")[1]:
            break
        predio = re.sub(r"\s+", " ", re.sub(pattern, repl, predio)).strip()
    return predio


def build_rotulo(item: dict) -> Tuple[str, bool]:
    """Label text and whether the predio was abbreviated."""
    if item.get("tipo") == "municipio":
        municipio, predio = clean_name(item.get("municipio")), clean_name(item.get("predio"))
        short = abbreviate_predio(municipio, predio)
        return f"{municipio}/{short}" if short else municipio, short != predio
    return "/".join(clean_name(n) for n in item.get("titulares", []) if clean_name(n)), False


def _folder_subject(carpeta: str) -> str:
    """'ANA LIGIA GUTIERREZ_EL CERAL' -> 'ANA LIGIA GUTIERREZ'; folders without '_' are taken whole."""
    return carpeta.split("_")[0] if "_" in carpeta else carpeta


def _obs(tipo: str, detalle: str, nivel: str = "") -> dict:
    return {"tipo": tipo, "nivel": nivel, "detalle": detalle}


def compare_with_folder(item: dict, carpeta: str) -> Optional[dict]:
    subject = normalize(_folder_subject(carpeta))
    if item["tipo"] == "municipio":
        candidates = [item.get("predio", "")]
    else:
        candidates = item.get("titulares", [])
    names = [normalize(c) for c in candidates if c]
    if not names or subject in names:
        return None
    score = max(fuzz.token_set_ratio(subject, n) for n in names)
    shown = _folder_subject(carpeta).strip()
    if score >= SIMILAR_ENOUGH:
        return _obs("NO_COINCIDE", f"La carpeta dice «{shown}» y la resolución «{candidates[0]}».", "distinto")
    return _obs(
        "NO_COINCIDE",
        f"La carpeta dice «{shown}», pero la resolución es de «{item['rotulo']}». "
        "Puede ser un archivo puesto en la carpeta equivocada.",
        "archivo",
    )


def _is_named_resolution(path: str) -> bool:
    return "RESOLUCI" in normalize(os.path.basename(path)).upper()


def analyze_folder(carpeta: str, pdf_paths: List[str], vacia: bool = False) -> dict:
    """
    One participant folder -> one label with its observations.
    pdf_paths are the candidate PDFs (planos and copias exentas already left out).
    """
    item = {"carpeta": carpeta, "tipo": "persona", "titulares": [], "municipio": "", "predio": "", "rotulo": "", "observaciones": []}

    parsed = [(p, read_resolution(p)) for p in pdf_paths]
    principals = [(p, r) for p, r in parsed if r and r["kind"] == "principal"]
    has_correction = any(r and r["kind"] == "correccion" for _, r in parsed)

    if not principals:
        if vacia:
            item["observaciones"].append(_obs("VACIA", "La carpeta está vacía."))
        elif any(r for _, r in parsed):
            item["observaciones"].append(_obs("ILEGIBLE", "Solo hay resolución de corrección; no dice el nombre del beneficiario."))
        else:
            item["observaciones"].append(_obs("SIN_RESOLUCION", "No encontré ninguna resolución (PDF con «RESUELVE») en la carpeta."))
        return item

    principals.sort(key=lambda pr: not _is_named_resolution(pr[0]))
    chosen = principals[0][1]
    item.update(tipo=chosen["tipo"], titulares=chosen["titulares"], municipio=chosen["municipio"], predio=chosen["predio"])
    item["rotulo"], abreviado = build_rotulo(item)

    if not item["rotulo"] or (item["tipo"] == "municipio" and not item["predio"]):
        item["observaciones"].append(_obs("ILEGIBLE", "Encontré la resolución, pero no pude leer el nombre."))
        return item

    labels = {build_rotulo(r)[0] for _, r in principals}
    if len(labels) > 1:
        item["observaciones"].append(
            _obs("VARIAS", "Hay varias resoluciones con nombres distintos: " + " · ".join(sorted(labels)) + ".")
        )
    mismatch = compare_with_folder(item, carpeta)
    if mismatch:
        item["observaciones"].append(mismatch)
    if has_correction:
        item["observaciones"].append(
            _obs("CORRECCION", "Tiene una resolución de corrección. Verifique si corrige el nombre.")
        )
    if abreviado:
        item["observaciones"].append(
            _obs("ABREVIADO", f"El predio era muy largo y se resumió. Original: «{clean_name(item['predio'])}».")
        )
    return item


def _sheet_title(name: str, used: set) -> str:
    title = re.sub(r"[\[\]:*?/\\]", " ", clean_name(name) or "ROTULOS")[:31].strip() or "ROTULOS"
    base, n = title, 2
    while title in used:
        title = f"{base[:28]} {n}"
        n += 1
    used.add(title)
    return title


def by_categoria(items: List[Dict]) -> List[Tuple[str, List[Dict]]]:
    """
    items: [{categoria, responsable, carpeta, rotulo}] already reviewed (omitted ones left out).
    -> [(categoria, rows)] sorted by categoria; rows ordered by responsable and folder name.
    """
    groups: Dict[str, List[Dict]] = {}
    for it in items:
        if clean_name(it.get("rotulo")):
            groups.setdefault(clean_name(it.get("categoria")) or "ROTULOS", []).append(it)
    key = lambda i: (normalize(i.get("responsable", "")), normalize(i.get("carpeta", "")))
    return [(cat, sorted(groups[cat], key=key)) for cat in sorted(groups)]


def build_excel(items: List[Dict], out_path: str) -> None:
    """One sheet per categoria."""
    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    used: set = set()
    for cat, rows in by_categoria(items):
        ws = wb.create_sheet(_sheet_title(cat, used))
        for col, width in COLUMN_WIDTHS.items():
            ws.column_dimensions[col].width = width
        r = FIRST_ROW
        for it in rows:
            text = clean_name(it["rotulo"])
            size, two_lines = fit(text)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
            cell = ws.cell(row=r, column=2, value=text)
            cell.font = Font(name="Calibri", size=size, bold=True)
            cell.alignment = align
            for c in range(2, 8):
                ws.cell(row=r, column=c).border = border
            ws.row_dimensions[r].height = ROW_HEIGHT * (2 if two_lines else 1)
            r += 1
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_margins.left = ws.page_margins.right = 0.25
        ws.print_area = f"B{FIRST_ROW}:G{max(r - 1, FIRST_ROW)}"

    if not wb.sheetnames:
        wb.create_sheet("ROTULOS")
    wb.save(out_path)


# ── PDF ──────────────────────────────────────────────────────────────
# Same page the Excel prints to: letter landscape, 0.25 in margins, the B:G
# block scaled to the printable width. Rendered with Pillow (already installed).
DPI = 300
PAGE_IN = (11.0, 8.5)
MARGIN_IN = 0.25
ROW_IN = ROW_HEIGHT / 72
PDF_SCALE = min(1.0, (PAGE_IN[0] - 2 * MARGIN_IN) / BLOCK_IN)


def _wrap_two(text: str, font) -> List[str]:
    """Split at the space (or '/') that leaves both lines as even as possible."""
    cuts = [i for i, ch in enumerate(text) if ch in " /"]
    if not cuts:
        return [text]
    i = min(cuts, key=lambda c: abs(font.getlength(text[: c + 1]) - font.getlength(text[c + 1:])))
    return [text[: i + 1].strip(), text[i + 1:].strip()]


def build_pdf(items: List[Dict], out_path: str) -> None:
    """Every categoria starts on a new page."""
    from PIL import Image, ImageDraw

    px = lambda inches: round(inches * DPI)
    px_per_pt = DPI / 72
    page_w, page_h = px(PAGE_IN[0]), px(PAGE_IN[1])
    left, top = px(MARGIN_IN), px(MARGIN_IN)
    block_w = px(BLOCK_IN * PDF_SCALE)
    row_h = px(ROW_IN * PDF_SCALE)
    line = max(2, round(DPI / 150))

    pages: List[Image.Image] = []
    for _cat, rows in by_categoria(items) or [("ROTULOS", [])]:
        page, draw, y = None, None, 0
        for it in rows:
            text = clean_name(it["rotulo"])
            size, two_lines = fit(text)
            font = _font(round(size * PDF_SCALE * px_per_pt))
            lines = _wrap_two(text, font) if two_lines else [text]
            h = row_h * len(lines)
            if page is None or y + h > page_h - top:
                page = Image.new("L", (page_w, page_h), 255)
                draw = ImageDraw.Draw(page)
                pages.append(page)
                y = top
            draw.rectangle([left, y, left + block_w, y + h], outline=0, width=line)
            cy = y + h / 2
            for n, ln in enumerate(lines):
                ly = cy + (n - (len(lines) - 1) / 2) * (h / len(lines))
                draw.text((left + block_w / 2, ly), ln, font=font, fill=0, anchor="mm")
            y += h - line  # rows share their border, like the Excel grid
        if not rows:
            pages.append(Image.new("L", (page_w, page_h), 255))

    pages[0].save(out_path, "PDF", resolution=DPI, save_all=True, append_images=pages[1:])
