"""
Excel Parser — reads Base Principal.
Filters by municipio (fuzzy) and row color (yellow / blue, skip red).
Also filters by latest ENCARPETADO N ENTREGA batch automatically.
"""

import re
from typing import List, Dict
from openpyxl import load_workbook
from rapidfuzz import fuzz
from utils.text import normalize


def parse_base_principal(
    path: str, municipio: str, target_hoja: str = "DRI III"
) -> List[Dict]:
    wb = load_workbook(path, data_only=True, read_only=False)

    sheet_names = wb.sheetnames
    print(f"[DEBUG] Available sheets: {sheet_names}")

    # Select sheet by name priority:
    # 1. Exact "DRI III"
    # 2. Any sheet where name ends with "III"
    # 3. Last sheet as fallback
    # NEVER select a sheet that is exactly "DRI II"

    ws = None
    target_sheet = None

    for name in sheet_names:
        if name.strip() == "DRI III":
            target_sheet = name
            ws = wb[name]
            break

    if ws is None:
        for name in sheet_names:
            stripped = name.strip().upper().replace(" ", "")
            if stripped.endswith("III"):
                target_sheet = name
                ws = wb[name]
                break

    if ws is None:
        # Last resort: pick last sheet that is NOT "DRI II"
        for name in reversed(sheet_names):
            if name.strip() != "DRI II":
                target_sheet = name
                ws = wb[name]
                break

    if ws is None:
        target_sheet = sheet_names[-1]
        ws = wb[target_sheet]

    print(f"[DEBUG] Using sheet: '{target_sheet}'")

    # Auto-detect header row and store actual cell references
    header_row_idx = 1
    header_row_cells = []
    for row in ws.iter_rows(min_row=1, max_row=10):
        vals = [c.value for c in row]
        non_none = [v for v in vals if v is not None]
        if len(non_none) >= 3:
            header_row_idx = row[0].row
            header_row_cells = list(row)
            break

    headers = [c.value for c in header_row_cells]
    print(f"[DEBUG] Header row: {header_row_idx}")
    print(f"[DEBUG] Headers: {headers[:8]}")

    # Find MUNICIPIO by actual Excel column number (1-based)
    municipio_col_num = None
    for cell in header_row_cells:
        if cell.value and "municipio" in str(cell.value).lower():
            municipio_col_num = cell.column  # actual Excel column number
            print(
                f"[DEBUG] MUNICIPIO at column {municipio_col_num} "
                f"(letter: {cell.column_letter})"
            )
            break

    if not municipio_col_num:
        print(f"[DEBUG] WARNING: MUNICIPIO column not found in headers!")

    # Find NOMBRE and CEDULA columns for empty-row filtering
    nombre_col_num = None
    cedula_col_num = None
    for cell in header_row_cells:
        if not cell.value:
            continue
        h = normalize(str(cell.value))
        if h == normalize("NOMBRE"):
            nombre_col_num = cell.column
        if h == normalize("CEDULA"):
            cedula_col_num = cell.column
    print(f"[DEBUG] NOMBRE col={nombre_col_num}, CEDULA col={cedula_col_num}")

    # ── Step 1: Find OBSERVACIONES ARCHIVO column ─────────────────────
    obs_col_num = None
    for cell in header_row_cells:
        if not cell.value:
            continue
        val_low = str(cell.value).lower()
        if "observaciones" in val_low or "encarpetado" in val_low:
            obs_col_num = cell.column
            print(
                f"[DEBUG] OBSERVACIONES/ENCARPETADO col={obs_col_num} "
                f"(header: '{cell.value}', letter: {cell.column_letter})"
            )
            break

    if not obs_col_num:
        print(f"[DEBUG] WARNING: OBSERVACIONES ARCHIVO column not found!")

    # Normalize target municipio
    target_norm = normalize(municipio.strip())
    print(f"[DEBUG] Target municipio normalized: '{target_norm}'")

    # ── Step 2: Pre-scan to find latest ENCARPETADO N ENTREGA ────────
    entrega_numbers = set()
    regex_entrega = re.compile(
        r"(?:"
        r"(?:ENCARPETADO|ENTREGA)[^\d]{0,10}(\d+)"  # entrega -> número
        r"|"
        r"(\d+)[^\w]{0,5}(?:ENCARPETADO|ENTREGA)"  # número -> entrega
        r")",
        re.IGNORECASE,
    )

    if obs_col_num and nombre_col_num and municipio_col_num:
        print(f"[DEBUG] Scanning for batches in {ws.max_row} rows...")
        for scan_row in ws.iter_rows(min_row=header_row_idx + 1, max_row=ws.max_row):
            row_idx = scan_row[0].row
            nombre_v = ws.cell(row=row_idx, column=nombre_col_num).value
            if not nombre_v or str(nombre_v).strip() == "":
                continue

            mun_v = ws.cell(row=row_idx, column=municipio_col_num).value
            if normalize(str(mun_v or "")) != target_norm:
                continue

            obs_v = ws.cell(row=row_idx, column=obs_col_num).value
            if obs_v:
                m = regex_entrega.search(str(obs_v or ""))
                if m:
                    num = m.group(1) or m.group(2)
                    if num:
                        entrega_numbers.add(int(num))

    if entrega_numbers:
        latest_entrega_num = max(entrega_numbers)
        latest_obs_label = f"ENCARPETADO {latest_entrega_num} ENTREGA"
        print(
            f"[DEBUG] Latest entrega for '{municipio}': "
            f"{latest_entrega_num} from options: {sorted(entrega_numbers)}"
        )
    else:
        latest_entrega_num = None
        latest_obs_label = None
        print(
            f"[DEBUG] No ENCARPETADO pattern found for '{municipio}' — "
            f"will return ALL rows for this municipio"
        )

    # Count colored rows with data (regardless of municipio)
    # Remove this after debugging
    if not hasattr(parse_base_principal, "_color_debug_done"):
        parse_base_principal._color_debug_done = True
        all_munis = {}
        for dr in ws.iter_rows(min_row=header_row_idx + 1, max_row=ws.max_row):
            rgb2 = _get_row_color(dr)
            if not _is_valid_color(rgb2):
                continue
            nv = (
                ws.cell(row=dr[0].row, column=nombre_col_num).value
                if nombre_col_num
                else None
            )
            if not nv or str(nv).strip() == "":
                continue
            mv = (
                ws.cell(row=dr[0].row, column=municipio_col_num).value
                if municipio_col_num
                else "?"
            )
            key = normalize(str(mv or ""))
            all_munis[key] = all_munis.get(key, 0) + 1
        print(f"[DEBUG] ALL COLORED+DATA municipios: {all_munis}")
        print(f"[DEBUG] Total colored+data rows: {sum(all_munis.values())}")

    rows = []
    debug_sample = 0

    for row in ws.iter_rows(min_row=header_row_idx + 1, max_row=ws.max_row):
        # Color check
        rgb = _get_row_color(row)
        if not _is_valid_color(rgb):
            continue

        # Skip rows with no real data — check NOMBRE column
        if nombre_col_num:
            nombre_val = ws.cell(row=row[0].row, column=nombre_col_num).value
            if not nombre_val or str(nombre_val).strip() == "":
                continue

        # Skip rows with no CEDULA either (double check)
        if cedula_col_num:
            cedula_val = ws.cell(row=row[0].row, column=cedula_col_num).value
            if not cedula_val or str(cedula_val).strip() == "":
                continue

        # Read municipio — skip if this is part of a merged range
        # (merged cells return value only for top-left cell)
        if municipio_col_num:
            mun_cell_obj = ws.cell(row=row[0].row, column=municipio_col_num)
            mun_cell = mun_cell_obj.value

            # If value is None but cell is in a merged range,
            # it means a different municipio's merge is active
            # Skip these rows entirely
            if mun_cell is None:
                continue
        else:
            mun_cell = None

        mun_norm = normalize(str(mun_cell or "").strip())

        # EXACT match after normalization
        if mun_norm != target_norm:
            continue

        # ── Step 3: Filter by latest ENCARPETADO batch ───────────────
        if latest_entrega_num is not None and obs_col_num:
            obs_val = ws.cell(row=row[0].row, column=obs_col_num).value
            m = regex_entrega.search(str(obs_val or ""))
            if m:
                num = m.group(1) or m.group(2)
                if not num:
                    continue
                row_entrega = int(num)
                if row_entrega != latest_entrega_num:
                    continue
            else:
                continue

        # Build data dict using actual column numbers
        data = {}
        for hcell in header_row_cells:
            if hcell.value is not None:
                data_cell = ws.cell(row=row[0].row, column=hcell.column).value
                data[hcell.value] = data_cell

        # ── Clean cedula (remove .0 from number formatting) ──────
        cedula_raw = (
            data.get("CEDULA") or data.get("Cedula") or data.get("CÉDULA") or ""
        )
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

        rows.append(data)

    print(
        f"[DEBUG] Found {len(rows)} rows for municipio '{municipio}' "
        f"(batch: {latest_obs_label or 'ALL'})"
    )

    # ── Expose entrega metadata on the function for main.py to read ──
    parse_base_principal._last_entrega = latest_obs_label or "N/A"
    parse_base_principal._last_entrega_options = sorted(entrega_numbers)

    wb.close()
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
        fill = cell.fill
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
