"""
Excel Parser — reads Base Principal.
Filters by municipio (fuzzy) and row color (yellow / blue, skip red).
Filters by ENCARPETADO N ENTREGA batch: a specific one if requested,
otherwise the latest one found for that municipio.
"""

import colorsys
import os
import re
import threading
import time
import xml.etree.ElementTree as ET
from collections import OrderedDict
from dataclasses import dataclass, field
from typing import List, Dict, Optional
from openpyxl import load_workbook
from utils.text import normalize


# Matches "ENCARPETADO 9 ENTREGA", "ENTREGA 9", "9 ENTREGA", ...
REGEX_ENTREGA = re.compile(
    r"(?:"
    r"(?:ENCARPETADO|ENTREGA)[^\d]{0,10}(\d+)"  # entrega -> número
    r"|"
    r"(\d+)[^\w]{0,5}(?:ENCARPETADO|ENTREGA)"  # número -> entrega
    r")",
    re.IGNORECASE,
)


def _match_entrega(value) -> Optional[int]:
    """Return the entrega number contained in a cell value, or None."""
    m = REGEX_ENTREGA.search(str(value or ""))
    if not m:
        return None
    num = m.group(1) or m.group(2)
    return int(num) if num else None


def _select_sheet(wb):
    """
    Select sheet by name priority:
    1. Exact "DRI III"
    2. Any sheet where name ends with "III"
    3. Last sheet that is NOT "DRI II"
    """
    sheet_names = wb.sheetnames

    for name in sheet_names:
        if name.strip() == "DRI III":
            return wb[name], name

    for name in sheet_names:
        if name.strip().upper().replace(" ", "").endswith("III"):
            return wb[name], name

    for name in reversed(sheet_names):
        if name.strip() != "DRI II":
            return wb[name], name

    return wb[sheet_names[-1]], sheet_names[-1]


# ── Sheet snapshot ───────────────────────────────────────────────────
#
# The Base Principal carries formatting across ~600 columns, so walking it
# cell by cell in normal mode took 7–25 s per call, and a batch run called it
# once per municipio. The sheet is now read once, in read-only mode, limited
# to the columns that have a header, and kept in memory keyed by the file's
# path, size and modification time. Every query below reuses that snapshot.

@dataclass
class _Row:
    idx: int                      # Excel row number
    values: tuple                 # one value per header column
    color: Optional[str]          # first fill color, as _get_row_color returns it
    green: Optional[str]          # header of the first green marking cell


@dataclass
class _Sheet:
    name: str
    header_row: int
    headers: list                 # header value per column (None if blank)
    rows: List[_Row] = field(default_factory=list)

    def col(self, predicate, last: bool = False) -> Optional[int]:
        """0-based index of the first (or last) header matching predicate."""
        found = None
        for i, h in enumerate(self.headers):
            if h is not None and predicate(str(h)):
                if not last:
                    return i
                found = i
        return found


_CACHE: "OrderedDict[tuple, _Sheet]" = OrderedDict()
_CACHE_SIZE = 4
_CACHE_LOCK = threading.Lock()


def _cache_key(path: str) -> tuple:
    st = os.stat(path)
    return (os.path.abspath(path), st.st_size, st.st_mtime_ns)


def _load_sheet(path: str) -> _Sheet:
    key = _cache_key(path)
    with _CACHE_LOCK:
        cached = _CACHE.get(key)
        if cached is not None:
            _CACHE.move_to_end(key)
            return cached

    started = time.perf_counter()
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws, sheet_name = _select_sheet(wb)
        theme_colors = _theme_colors(wb)

        # Header: first of the top 10 rows with at least 3 values
        header_row, header_vals = 1, None
        for i, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
            if len([v for v in row if v is not None]) >= 3:
                header_row, header_vals = i, list(row)
                break
        if header_vals is None:
            header_vals = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ()))

        last = max((i for i, v in enumerate(header_vals) if v is not None), default=-1)
        headers = header_vals[: last + 1]
        ncols = len(headers)

        green_cols = [
            i for i, h in enumerate(headers)
            if h is not None and normalize(str(h).strip()).replace(" ", "_") in GREEN_MARK_COLUMNS
        ]

        sheet = _Sheet(name=sheet_name, header_row=header_row, headers=headers)
        if ncols:
            for offset, cells in enumerate(ws.iter_rows(min_row=header_row + 1, max_col=ncols)):
                values = tuple(getattr(c, "value", None) for c in cells)
                if len(values) < ncols:
                    values = values + (None,) * (ncols - len(values))
                if all(v is None for v in values):
                    continue
                green = None
                for i in green_cols:
                    if i < len(cells) and _is_green(_cell_rgb(cells[i], theme_colors)):
                        green = str(headers[i]).strip()
                        break
                sheet.rows.append(
                    _Row(
                        idx=header_row + 1 + offset,
                        values=values,
                        color=_get_row_color(cells),
                        green=green,
                    )
                )
    finally:
        wb.close()

    print(
        f"[EXCEL] '{os.path.basename(path)}' hoja '{sheet_name}': "
        f"{len(sheet.rows)} filas, {ncols} columnas en {time.perf_counter() - started:.2f}s"
    )
    with _CACHE_LOCK:
        _CACHE[key] = sheet
        _CACHE.move_to_end(key)
        while len(_CACHE) > _CACHE_SIZE:
            _CACHE.popitem(last=False)
    return sheet


def _has_text(v) -> bool:
    return bool(v) and str(v).strip() != ""


def _is_nombre(h: str) -> bool:
    return normalize(h) == "nombre"


def _is_municipio(h: str) -> bool:
    return "municipio" in h.lower()


def _is_obs(h: str) -> bool:
    low = h.lower()
    return "observaciones" in low or "encarpetado" in low


def list_municipios(path: str, target_hoja: str = "DRI III") -> List[str]:
    """
    Distinct MUNICIPIO values present in the Base Principal (rows with a
    NOMBRE). Used by batch mode to map folder names to real municipios.
    """
    sheet = _load_sheet(path)
    mun_i = sheet.col(_is_municipio)
    nom_i = sheet.col(_is_nombre)

    found = {}
    if mun_i is not None:
        for r in sheet.rows:
            if nom_i is not None and not _has_text(r.values[nom_i]):
                continue
            mun_v = r.values[mun_i]
            if not _has_text(mun_v):
                continue
            found.setdefault(normalize(str(mun_v)), str(mun_v).strip())

    return sorted(found.values())


def list_entregas(
    path: str, municipio: Optional[str] = None, target_hoja: str = "DRI III"
) -> List[int]:
    """
    Every ENCARPETADO N ENTREGA number present in the Base Principal.
    Restricted to one municipio when given, otherwise across the whole sheet.
    """
    sheet = _load_sheet(path)
    obs_i = sheet.col(_is_obs)
    nom_i = sheet.col(_is_nombre)
    mun_i = sheet.col(_is_municipio)
    target_norm = normalize(municipio.strip()) if municipio else None

    numbers = set()
    if obs_i is not None:
        for r in sheet.rows:
            if nom_i is not None and not _has_text(r.values[nom_i]):
                continue
            if target_norm and mun_i is not None:
                if normalize(str(r.values[mun_i] or "")) != target_norm:
                    continue
            num = _match_entrega(r.values[obs_i])
            if num is not None:
                numbers.add(num)
    return sorted(numbers)


def parse_base_principal(
    path: str,
    municipio: str,
    target_hoja: str = "DRI III",
    entrega: Optional[int] = None,
) -> List[Dict]:
    sheet = _load_sheet(path)

    mun_i = sheet.col(_is_municipio)
    nom_i = sheet.col(_is_nombre, last=True)
    ced_i = sheet.col(lambda h: normalize(h) == "cedula", last=True)
    obs_i = sheet.col(_is_obs)
    target_norm = normalize(municipio.strip())

    # ── Every ENCARPETADO N ENTREGA of this municipio ────────────────
    entrega_numbers = set()
    if obs_i is not None and nom_i is not None and mun_i is not None:
        for r in sheet.rows:
            if not _has_text(r.values[nom_i]):
                continue
            if normalize(str(r.values[mun_i] or "")) != target_norm:
                continue
            num = _match_entrega(r.values[obs_i])
            if num is not None:
                entrega_numbers.add(num)

    # ── Which entrega to process ─────────────────────────────────────
    # A requested entrega is honoured even when it is not the last one in
    # the file. Otherwise fall back to the latest found.
    if entrega is not None:
        target_entrega_num = int(entrega)
    elif entrega_numbers:
        target_entrega_num = max(entrega_numbers)
    else:
        target_entrega_num = None
    target_obs_label = (
        f"ENCARPETADO {target_entrega_num} ENTREGA" if target_entrega_num is not None else None
    )

    rows: List[Dict] = []
    skipped: List[Dict] = []
    for r in sheet.rows:
        v = r.values
        if not _is_valid_color(r.color):
            continue
        if nom_i is not None and not _has_text(v[nom_i]):
            continue
        if ced_i is not None and not _has_text(v[ced_i]):
            continue

        # A merged municipio cell only holds its value in the top-left row
        if mun_i is not None:
            mun_cell = v[mun_i]
            if mun_cell is None:
                continue
        else:
            mun_cell = None
        if normalize(str(mun_cell or "").strip()) != target_norm:
            continue

        if target_entrega_num is not None and obs_i is not None:
            if _match_entrega(v[obs_i]) != target_entrega_num:
                continue

        # Later duplicate headers win, as before
        data = {h: v[i] for i, h in enumerate(sheet.headers) if h is not None}

        # Clean cedula (remove .0 from number formatting)
        cedula_raw = data.get("CEDULA") or data.get("Cedula") or data.get("CÉDULA") or ""
        if cedula_raw:
            ced_str = str(cedula_raw).strip()
            if "." in ced_str:
                try:
                    ced_str = str(int(float(ced_str)))
                except ValueError:
                    pass
            data["Cedula"] = ced_str
        else:
            data["Cedula"] = ""

        # Green cells mean "do not touch this participant"
        if r.green:
            data["_motivo_omitido"] = f"Marcado en verde ({r.green})"
            skipped.append(data)
            continue

        rows.append(data)

    print(
        f"[EXCEL] {municipio}: {len(rows)} participantes, {len(skipped)} en verde "
        f"(entrega {target_entrega_num if target_entrega_num is not None else 'todas'}; "
        f"disponibles {sorted(entrega_numbers)})"
    )

    # Expose entrega metadata on the function for main.py to read
    parse_base_principal._last_entrega = target_obs_label or "N/A"
    parse_base_principal._last_entrega_num = target_entrega_num
    parse_base_principal._last_entrega_options = sorted(entrega_numbers)
    parse_base_principal._last_skipped = skipped
    return rows


def _get(data: dict, *keys) -> str:
    """Case-insensitive dict lookup, tries multiple key variants."""
    for key in keys:
        for k, v in data.items():
            if k and normalize(str(k)) == normalize(key):
                return str(v) if v is not None else ""
    return ""


def _get_row_color(row) -> str | None:
    """Extract RGB color from first non-empty colored cell in row."""
    for cell in row:
        fill = getattr(cell, "fill", None)  # read-only EmptyCell has no fill
        if fill and fill.fill_type not in (None, "none"):
            fg = fill.fgColor
            if fg:
                if fg.type == "rgb":
                    return fg.rgb
                elif fg.type == "indexed":
                    return f"indexed:{fg.indexed}"
                elif fg.type == "theme":
                    return f"theme:{fg.theme}"
    return None


def _is_valid_color(rgb: str | None) -> bool:
    """Return True if color is yellow or blue (not white, not red, not None)."""
    if not rgb:
        return False

    rgb_upper = rgb.upper()

    # Skip completely transparent or white
    if rgb_upper in ("00000000", "FFFFFFFF", "FF000000", ""):
        return False

    # Skip indexed/theme colors that indicate no fill
    if rgb_upper.startswith("INDEXED:64") or rgb_upper == "INDEXED:64":
        return False

    # YELLOW variants
    yellow_variants = [
        "FFFFFF00",  # pure yellow
        "FFFFC000",  # dark yellow/gold
        "FFFF0000",  # might be misread
        "FFFFFF99",  # light yellow
        "FFFFD700",  # gold
        "FFFFEB9C",  # light orange-yellow
        "FFFFCC00",  # amber
    ]

    # BLUE variants
    blue_variants = [
        "FF00B0F0",  # bright blue
        "FF0070C0",  # dark blue
        "FF4472C4",  # medium blue
        "FF9DC3E6",  # light blue
        "FFDAE3F3",  # very light blue
        "FF00AAFF",  # azure
        "FF0563C1",  # royal blue
        "FF4F81BD",  # steel blue
        "FF17375E",  # navy
        "FF1F497D",  # dark navy
        "FF95B3D7",  # pale blue
        "FFBDD7EE",  # lighter blue
    ]

    if rgb_upper in yellow_variants or rgb_upper in blue_variants:
        return True

    # Fuzzy color matching for yellows:
    if len(rgb_upper) == 8:  # AARRGGBB format
        try:
            r = int(rgb_upper[2:4], 16)
            g = int(rgb_upper[4:6], 16)
            b = int(rgb_upper[6:8], 16)

            # Yellow: high red, high green, low blue
            if r > 200 and g > 180 and b < 100:
                return True

            # Blue: low red, low green, high blue
            if r < 150 and g < 180 and b > 150:
                return True

            # Light blue: all high but blue highest
            if b > r + 30 and b > g + 10 and b > 150:
                return True

        except ValueError:
            pass

    return False


# ── Green marking ────────────────────────────────────────────────────
#
# A participant with a green cell in ID_CONFORMACION, CEDULA, MUNICIPIO,
# VEREDA or NOMBRE is left alone: not renamed and not added to the Excels.
# Green in any other column (e.g. ASIGNACION) does not count.

GREEN_MARK_COLUMNS = {"id_conformacion", "cedula", "municipio", "vereda", "nombre"}

# Excel theme index order: lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink
_THEME_ORDER = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3",
                "accent4", "accent5", "accent6", "hlink", "folHlink"]
_OFFICE_THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31",
                 "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"]


def _theme_colors(wb) -> List[str]:
    """RGB hex of each theme color index, read from the workbook theme."""
    raw = getattr(wb, "loaded_theme", None)
    if not raw:
        return list(_OFFICE_THEME)
    try:
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        scheme = ET.fromstring(raw).find(".//a:clrScheme", ns)
        found = {}
        for child in scheme:
            name = child.tag.split("}")[-1]
            for c in child:
                val = c.get("val") if c.tag.endswith("srgbClr") else c.get("lastClr")
                if val:
                    found[name] = val.upper()
        # In the theme file dk comes before lt; Excel indexes lt first.
        return [found.get(n, _OFFICE_THEME[i]) for i, n in enumerate(_THEME_ORDER)]
    except Exception:
        return list(_OFFICE_THEME)


def _apply_tint(hex_rgb: str, tint: float) -> tuple:
    r, g, b = (int(hex_rgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    if tint < 0:
        l = l * (1 + tint)
    elif tint > 0:
        l = l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return round(r * 255), round(g * 255), round(b * 255)


def _cell_rgb(cell, theme_colors: List[str]) -> Optional[tuple]:
    fill = getattr(cell, "fill", None)
    if not fill or fill.fill_type in (None, "none"):
        return None
    fg = fill.fgColor
    try:
        if fg.type == "rgb" and isinstance(fg.rgb, str) and len(fg.rgb) == 8:
            return _apply_tint(fg.rgb[2:], fg.tint or 0)
        if fg.type == "theme" and fg.theme is not None and fg.theme < len(theme_colors):
            return _apply_tint(theme_colors[fg.theme], fg.tint or 0)
    except (TypeError, ValueError):
        return None
    return None


def _is_green(rgb: Optional[tuple]) -> bool:
    """Any green, from 00B050 / 92D050 to pale E2EFDA."""
    if not rgb:
        return False
    r, g, b = rgb
    return g >= 100 and g - r >= 10 and g - b >= 10
