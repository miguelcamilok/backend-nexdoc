import copy
import shutil
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, PatternFill
from utils.path_utils import win_safe_path

RED_FILL = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

def normalize_key(s) -> str:
    """Normalize a string for header comparison."""
    if not s:
        return ""
    import unicodedata
    s = str(s).strip().lower()
    s = unicodedata.normalize('NFKD', s)
    s = ''.join(c for c in s if not unicodedata.combining(c))
    # Remove ALL spaces, dots, hyphens, underscores for comparison
    s = s.replace(".", "").replace("#", "").replace(" ", "") \
         .replace("-", "").replace("_", "").replace("\n", "") \
         .replace("\r", "").replace("°", "").replace("n°","n")
    return s.strip()

def unmerge_rows(ws, first_row: int, last_row: int) -> int:
    """
    Split every merged range touching the rows we are about to write.

    Cells inside a merge are MergedCell objects and raise
    "'MergedCell' object attribute 'value' is read-only" on assignment.
    Unmerging keeps the value of the top-left cell, and each appended row
    needs its own writable cells anyway.
    """
    count = 0
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row <= last_row and rng.max_row >= first_row:
            ws.unmerge_cells(str(rng))
            count += 1
    if count:
        print(f"[DEBUG] Unmerged {count} rango(s) en filas {first_row}-{last_row}")
    return count


def normalize_sheet(s) -> str:
    if not s: return ""
    import unicodedata
    s = unicodedata.normalize('NFKD', str(s)).encode('ascii', 'ignore').decode('ascii')
    return "".join(c for c in s if c.isalnum()).lower()

def append_rows_styled(existing_path: str, new_rows: list,
                        output_path: str, empty_fields: list = None,
                        sheet_name: str = None):
    if not new_rows:
        shutil.copy2(existing_path, output_path)
        return

    if existing_path != output_path:
        shutil.copy2(win_safe_path(existing_path), win_safe_path(output_path))
    
    wb = load_workbook(win_safe_path(output_path))
    
    selected_ws = None
    if sheet_name:
        target = normalize_sheet(sheet_name)
        for sn in wb.sheetnames:
            if normalize_sheet(sn) == target:
                selected_ws = wb[sn]
                break
    
    if selected_ws:
        ws = selected_ws
    else:
        print(f"[DEBUG] Sheet '{sheet_name}' (normalized: {normalize_sheet(sheet_name)}) NOT found.")
        print(f"[DEBUG] Available: {[normalize_sheet(sn) for sn in wb.sheetnames]}")
        ws = wb.active

    # ── Auto-detect header row (Targeted Heuristic) ──────────
    header_row_idx = 1
    headers = []
    
    # Pre-normalize target keys for matching
    target_keys = set()
    if new_rows:
        target_keys = set(normalize_key(k) for k in new_rows[0].keys())
        # Add basic fallbacks
        target_keys.update({"item", "cedula", "nombre", "predio", "ncarpeta"})

    for row in ws.iter_rows(min_row=1, max_row=20):  # limit search to first 20 rows
        row_values = [cell.value for cell in row]
        # Count how many cells in this row match our target keys
        matches = 0
        for v in row_values:
            if v:
                nk = normalize_key(v)
                if nk in target_keys:
                    matches += 1
        
        # If we find at least 3 strong matches, this is likely the header row
        if matches >= 3:
            header_row_idx = row[0].row
            headers = row_values
            print(f"[DEBUG] Targeted header match found at row {header_row_idx} ({matches} matches)")
            print(f"[DEBUG] Header row values: {row_values[:15]}")
            break
            
    if not headers:
        # Fallback to old heuristic if no targeted match found
        for row in ws.iter_rows(min_row=1, max_row=15):
            row_values = [cell.value for cell in row]
            non_none = [v for v in row_values if v is not None]
            if len(non_none) >= 6:  # Higher threshold to avoid metadata
                header_row_idx = row[0].row
                headers = row_values
                print(f"[DEBUG] Heuristic header match found at row {header_row_idx} ({len(non_none)} cols)")
                break

    if not headers:
        print("[DEBUG] WARNING: Header row not found, using row 1!")
        headers = [c.value for c in ws[1]]
        header_row_idx = 1
    
    # ── Build normalized header → col index map ──────────────────
    header_map = {}  # normalized_key → col_index (1-based)
    for i, h in enumerate(headers):
        if h is not None:
            nk = normalize_key(h)
            header_map[nk] = i + 1
            # print(f"  Mapping header '{h}' -> '{nk}' (col {i+1})")
    
    print(f"[DEBUG] Final header_map has {len(header_map)} entries")

    # ── Find last row with SIGNIFICANT data (after header row) ───
    last_data_row = header_row_idx
    
    # Identify columns for Name and Cedula to avoid counting pre-numbered rows as data
    sig_cols = []
    for nk in ["nombre", "nombreparticipante", "nombreparticicpante", "cedula", "predio"]:
        if nk in header_map:
            sig_cols.append(header_map[nk])
    
    for row in ws.iter_rows(min_row=header_row_idx + 1):
        is_row_data = False
        target_cols = sig_cols if sig_cols else range(1, len(row))
        
        for c_idx in target_cols:
            val = row[c_idx - 1].value
            if val is not None:
                sval = str(val).strip().upper()
                if sval != "" and sval != "DIGITAL":
                    is_row_data = True
                    break
        
        if is_row_data:
            last_data_row = row[0].row
    
    print(f"[DEBUG] Last SIGNIFICANT data row detected at: {last_data_row}")

    # ── Free the rows we are about to write ───────────────────────
    # Templates often carry merged ranges below the last data row; those
    # cells are read-only until the merge is split.
    unmerge_rows(ws, last_data_row + 1, last_data_row + len(new_rows))

    # ── Get reference row for style ───────────────────────────────
    # Use the last row with data as reference for styles (borders, etc.)
    ref_row_cells = {
        cell.column: cell
        for cell in ws[last_data_row]
        if not isinstance(cell, MergedCell)
    }
    
    norm_empty_fields = set(normalize_key(f) for f in (empty_fields or []))

    # ── Append each new row ───────────────────────────────────────
    for row_idx_in_batch, row_data in enumerate(new_rows):
        new_row_idx = last_data_row + 1
        last_data_row = new_row_idx

        # ── Check if column 1 (ITEM) already has a value in the template ──
        existing_val = ws.cell(row=new_row_idx, column=1).value
        if existing_val and str(existing_val).strip() != "":
            # Row already has a number! Use it and update our row_data for future columns
            row_data["ITEM"] = existing_val
            row_data["ÍTEM"] = existing_val
            row_data["ITEM_TEMP"] = existing_val
            print(f"[DEBUG] Found existing number '{existing_val}' at Row {new_row_idx}. Using it.")

        # Build normalized lookup from row_data
        norm_row = {normalize_key(k): v for k, v in row_data.items()}

        # DEBUG: print first row mapping attempt
        if row_idx_in_batch == 0:
            print(f"[DEBUG] Mapping first row of batch to columns...")
            for h_raw in headers:
                if h_raw:
                    nk = normalize_key(h_raw)
                    val = norm_row.get(nk, "<<NOT FOUND>>")
                    if val == "<<NOT FOUND>>":
                        # Try fuzzy for debug
                        from rapidfuzz import fuzz as _rfuzz
                        bk, bs = None, 0
                        for rk in norm_row:
                            s = _rfuzz.ratio(nk, rk)
                            if s > bs: bk, bs = rk, s
                        if bs >= 80: val = f"{norm_row[bk]} (FUZZY MATCH: {bk})"
                    # print(f"    '{h_raw}' -> {val}")

        # Write to each column based on header
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=new_row_idx, column=col_idx)
            if isinstance(cell, MergedCell):
                # Should not happen after unmerge_rows, but never crash on it.
                print(f"[DEBUG] Celda combinada en fila {new_row_idx}, col {col_idx}: omitida")
                continue
            header = headers[col_idx - 1]

            # ── Find value ─────────────────────────────────────
            value = None
            if header is not None:
                norm_h = normalize_key(header)
                
                # Prevent CEDULA collision where ID and checkbox share header name
                if norm_h == "cedula" and col_idx > 5:
                    doc_key = normalize_key("CEDULA (DOCUMENTO)")
                    if doc_key in norm_row:
                        norm_h = doc_key
                
                value = norm_row.get(norm_h)

                if value is None and norm_h:
                    from rapidfuzz import fuzz as _rfuzz
                    best_key, best_score = None, 0
                    for nk in norm_row:
                        score = _rfuzz.ratio(norm_h, nk)
                        if score > best_score:
                            best_key, best_score = nk, score
                    if best_score >= 80:  # 80% similarity threshold
                        value = norm_row[best_key]
                        print(f"[FUZZY] '{norm_h}' → '{best_key}' (score {best_score:.0f})")

            cell.value = value
            cell.alignment = CENTER

            # ── Special logic for the FIRST column (ITEM) ────────
            if col_idx == 1:
                from openpyxl.styles import Font
                cell.font = Font(bold=True, name="Arial Narrow", size=10)
                if value is None:
                    # Fallback if first column header didn't match
                    # but we know it's the item/consecutivo column
                    if "item" in norm_row:
                        cell.value = norm_row["item"]
                        print(f"[DEBUG] Forced ITEM value {cell.value} into Col 1")
                else:
                    print(f"[DEBUG] Setting Col 1 value: {value}")

            # ── Copy style from reference row ──────────────────
            ref = ref_row_cells.get(col_idx)
            if ref:
                if ref.border:
                    cell.border = copy.copy(ref.border)
                if ref.font:
                    cell.font = copy.copy(ref.font)
                if ref.number_format:
                    cell.number_format = ref.number_format

            # ── Special logic for RUTA JURIDICA ────────────────
            ruta_headers = {"rutajuridica", "rutajuridicaexcel", "rutajuridicafinal"}
            if header is not None and normalize_key(str(header)) in ruta_headers:
                from openpyxl.styles import Font
                cell.font = Font(name="Arial Narrow", size=9)
                if value:
                    ruta_map = {
                        "RUTA ADMINISTRATIVA": "Ruta Administrativa",
                        "RUTA ADMINISTRATIVA - BALDIOS": "Ruta Administrativa - Baldíos",
                        "RUTA ADMINISTRATIVA - BALDÍOS": "Ruta Administrativa - Baldíos",
                        "ruta administrativa": "Ruta Administrativa",
                        "ruta administrativa - baldios": "Ruta Administrativa - Baldíos",
                    }
                    cell.value = ruta_map.get(str(value).strip().upper(), str(value).strip())

            # ── Paint RED if required field is empty ───────────
            if norm_empty_fields and normalize_key(str(header or "")) in norm_empty_fields:
                if value is None or str(value).strip() == "":
                    cell.fill = copy.copy(RED_FILL)

        # Copy row height
        if last_data_row - 1 in ws.row_dimensions:
            ws.row_dimensions[new_row_idx].height = \
                ws.row_dimensions[last_data_row - 1].height

    wb.save(output_path)
    wb.close()
    print(f"[DEBUG] Appended {len(new_rows)} rows to {output_path}")
