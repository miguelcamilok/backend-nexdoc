"""
Document Management Automation System — Main API
Cloud-ready FastAPI backend. Support for Windows Long Paths enabled.
"""

import os
import shutil
import tempfile
import traceback
import zipfile
import unicodedata
import re
from pathlib import Path
from typing import List, Dict, Optional, Tuple

from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse

# INTERNAL IMPORTS
from services.excel_parser import parse_base_principal
from services.matcher import find_folder_for_row, find_dtj_fallback, extract_municipio_from_pdf
from services.pdf_extractor import extract_ruta_juridica, extract_case_id_predio
from services.inventory_builder import append_inventory
from services.exporter import append_checklist
from services.checklist import evaluate_checklist, get_observaciones
from services.renamer import build_folder_name
from services.file_indexer import index_folders, index_all_files
from utils.text import normalize
from utils.path_utils import win_safe_path

# ── Helpers for Windows ──────────────────────────────────────────────

def win_rmtree(path: str):
    """Robust directory removal for Windows long paths."""
    if not os.path.exists(path): return
    p = win_safe_path(path)
    def handle_error(func, path, exc_info):
        import stat
        if not os.access(path, os.W_OK):
            os.chmod(path, stat.S_IWUSR)
            func(path)
        else: raise
    shutil.rmtree(p, onerror=handle_error)

def _get_temp_base() -> str:
    """Use shortest possible root temp path to avoid MAX_PATH issues."""
    if os.name == 'nt':
        short_tmp = r'C:\tmp'
        os.makedirs(short_tmp, exist_ok=True)
        return short_tmp
    return tempfile.gettempdir()

# ── Setup ────────────────────────────────────────────────────────────

app = FastAPI(
    title="Document Management System",
    description="Cloud-ready automated document processing for legal/administrative workflows",
    version="2.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Directory for serving downloadable output ZIPs
OUTPUTS_DIR = Path(_get_temp_base()) / "dso"
OUTPUTS_DIR.mkdir(exist_ok=True)


@app.get("/api/health")
async def health_check():
    return {"status": "ok", "message": "Document Management System v2 running"}


@app.post("/api/process")
async def process_documents(
    municipio: str = Form(...),
    hoja: str = Form(default="DRI III"),
    principal: UploadFile = File(...),
    inventario: UploadFile = File(...),
    checklist: UploadFile = File(...),
    carpetas: UploadFile = File(...),
):
    """
    Main processing endpoint.
    Receives 4 files (principal, inventario, checklist, carpetas .zip/.rar)
    + municipio text. Processes everything in temp dirs.
    Returns a JSON summary with a download URL for the result ZIP.
    """
    tmp_dir = None
    results = {
        "status": "processing",
        "total_participants": 0,
        "matched": 0,
        "unmatched": 0,
        "renamed": 0,
        "corrected_routes": 0,
        "errors": [],
        "warnings": [],
        "details": [],
        "orphan_folders": [],
        "download_url": "",
        "entrega_procesada": "N/A",
        "entregas_disponibles": [],
    }

    try:
        # ── 1. Save uploads to temp dir ──────────────────────────────
        tmp_dir = tempfile.mkdtemp(prefix="ds_", dir=_get_temp_base())

        principal_path = os.path.join(tmp_dir, "base_principal.xlsx")
        # Use original names from the start
        inventario_path = os.path.join(tmp_dir, inventario.filename)
        checklist_path = os.path.join(tmp_dir, checklist.filename)

        # Detect extension from original filename
        carpetas_ext = _get_extension(carpetas.filename)
        if carpetas_ext not in (".zip", ".rar"):
            raise HTTPException(
                status_code=400,
                detail=f"Formato no soportado: {carpetas_ext}. Use .zip o .rar",
            )
        carpetas_path = os.path.join(tmp_dir, f"carpetas{carpetas_ext}")

        for fobj, dest in [
            (principal, principal_path),
            (inventario, inventario_path),
            (checklist, checklist_path),
            (carpetas, carpetas_path),
        ]:
            content = await fobj.read()
            with open(dest, "wb") as f:
                f.write(content)

        # ── 2. Extract compressed file (.zip or .rar) ────────────────
        extract_dir = os.path.join(tmp_dir, "extracted")
        os.makedirs(extract_dir, exist_ok=True)

        try:
            _extract_compressed(carpetas_path, carpetas_ext, extract_dir)
        except Exception as exc:
            raise HTTPException(
                status_code=400,
                detail=f"No se pudo extraer el archivo {carpetas_ext}: {exc}",
            )

        # Find the actual root: if the ZIP contains a single top-level folder, go inside it
        root_path = _find_real_root(extract_dir)

        # ── 3. Parse Base Principal ──────────────────────────────────
        participants = parse_base_principal(principal_path, municipio, hoja)

        # Read entrega metadata stashed by the parser
        entrega_procesada   = getattr(parse_base_principal, "_last_entrega", "N/A")
        entregas_disponibles = getattr(parse_base_principal, "_last_entrega_options", [])

        results["total_participants"]     = len(participants)
        results["entrega_procesada"]      = entrega_procesada
        results["entregas_disponibles"]   = entregas_disponibles

        if not participants:
            raise HTTPException(
                status_code=400,
                detail=(
                    f"Se buscó municipio: '{municipio}' — encontrados: 0 participantes. "
                    f"Entregas disponibles: {entregas_disponibles}"
                ),
            )

        # ── 4. Index folders and files ───────────────────────────────
        folders = index_folders(root_path)
        all_files = index_all_files(root_path)

        # ── 5. Detect last N_CARPETA from existing inventario ────────
        last_inv = _get_last_carpeta_number(inventario_path)
        last_chk = _get_last_carpeta_number(checklist_path)
        last_carpeta = max(last_inv, last_chk)
        folder_number = last_carpeta + 1

        UPPERCASE_EXCLUDE = {"RUTA JURIDICA", "RUTA JURIDICA EXCEL", "ruta_juridica_final"}
        def uppercase_row(r: dict) -> dict:
            res = {}
            for k, v in r.items():
                if k in UPPERCASE_EXCLUDE:
                    res[k] = v
                elif isinstance(v, str) and v not in ("X", ""):
                    res[k] = v.upper()
                else:
                    res[k] = v
            return res

        # ── 6. Process each participant ──────────────────────────────
        processed = []
        inventory_rows = []
        checklist_rows = []
        used_folders = set()

        for idx, row in enumerate(participants):
            detail = {
                "index": idx + 1,
                "nombre": row.get("Nombre") or row.get("NOMBRE") or "",
                "cedula": str(row.get("Cedula") or row.get("CEDULA") or ""),
                "predio": row.get("Nombre del predio") or row.get("NOMBRE DEL PREDIO") or "",
                "status": "PENDING",
                "match_type": "",
                "match_score": 0,
                "ruta_juridica_excel": row.get("Ruta Juridica") or row.get("RUTA JURIDICA") or "",
                "ruta_juridica_pdf": "",
                "ruta_juridica_final": "",
                "ruta_status": "",
                "observaciones": (row.get("OBSERVACIONES ARCHIVO") or row.get("OBSERVACIONES") or "").strip(),
            }

            try:
                nombre = str(row.get("Nombre") or row.get("NOMBRE") or "")
                predio = str(row.get("Nombre del predio") or row.get("NOMBRE DEL PREDIO") or "")
                cedula = str(row.get("Cedula") or row.get("CEDULA") or "")
                matricula = str(row.get("Matricula") or row.get("MATRICULA") or "")

                # Step A: Try folder match
                # Filter out folders already assigned to previous participants
                available_folders = [f for f in folders if f not in used_folders]
                matched_folder, score, all_matches = find_folder_for_row(row, available_folders)

                if matched_folder:
                    detail["match_type"] = "FOLDER"
                    detail["match_score"] = round(score, 1)
                    folder_path = matched_folder
                    
                    if len(all_matches) > 1:
                        # Extract Case IDs to distinguish between duplicates (same ID) 
                        # and separate records (different IDs).
                        case_id_to_folders = {}
                        best_folder_id = None
                        
                        for m_folder in all_matches:
                            dtj_in_folder = _find_dtj_pdf_in_folder(m_folder, nombre, predio)
                            cid = extract_case_id_predio(dtj_in_folder) if dtj_in_folder else None
                            
                            key = cid if cid else m_folder
                            if key not in case_id_to_folders:
                                case_id_to_folders[key] = []
                            case_id_to_folders[key].append(m_folder)
                            
                            # Identify which ID belongs to the 'best' match chosen by the matcher
                            if m_folder == matched_folder:
                                best_folder_id = key

                        # "Si los IDs son diferentes, no están repetidos, están bien."
                        # We only keep the group of folders that belongs to the BEST ID found.
                        # Other IDs are treated as separate records and will match their own rows later.
                        if best_folder_id in case_id_to_folders:
                            all_matches = case_id_to_folders[best_folder_id]
                            # No warning is issued because they are either identical (same ID) 
                            # or legitimate separate records (different ID).
                    
                    # Track all matched folders for this record as used
                    for m in all_matches:
                        used_folders.add(m)

                else:
                    # Step B: DTJ fallback
                    dtj_folder = find_dtj_fallback(row, all_files)
                    if dtj_folder:
                        detail["match_type"] = "DTJ"
                        detail["match_score"] = 0
                        folder_path = dtj_folder
                        used_folders.add(folder_path) # Mark as used
                    else:
                        detail["status"] = "CARPETA_NO_ENCONTRADA"
                        results["unmatched"] += 1
                        results["warnings"].append(
                            f"¡No encontré la carpeta de '{nombre}'! Revisa si su nombre en el Excel está bien escrito "
                            f"o si se te olvidó guardarla con el nombre del predio: '{predio}'."
                        )
                        processed.append(detail)
                        continue

                # Step C: Extract Ruta Juridica from DTJ PDF
                ruta_pdf = ""
                dtj_pdf_path = _find_dtj_pdf_in_folder(folder_path, nombre, predio)
                if dtj_pdf_path:
                    ruta_pdf = extract_ruta_juridica(dtj_pdf_path)

                ruta_excel_raw = (row.get("RUTA JURIDICA ACTUAL") or 
                                  row.get("RUTA JURIDICA") or 
                                  row.get("Ruta Juridica") or "")
                
                # Convert Excel ruta to canonical form
                ruta_excel = _canonicalize_ruta(str(ruta_excel_raw).strip())
                
                if ruta_pdf:
                    # PDF takes priority
                    ruta_final = ruta_pdf
                    if ruta_pdf != ruta_excel and ruta_excel:
                        detail["ruta_status"] = "CORREGIDO"
                        results["corrected_routes"] += 1
                    else:
                        detail["ruta_status"] = "OK"
                else:
                    # Use Excel value, canonicalized
                    ruta_final = ruta_excel
                    detail["ruta_status"] = "SIN_PDF" if not dtj_pdf_path else "PDF_SIN_TEXTO"
                
                detail["ruta_juridica_pdf"] = ruta_pdf
                detail["ruta_juridica_excel"] = ruta_excel
                detail["ruta_juridica_final"] = ruta_final

                # Step D: Checklist
                chk = evaluate_checklist(folder_path)
                observaciones = get_observaciones(folder_path)

                # Step E: Rename folder
                new_folder_name = build_folder_name(folder_number, cedula, nombre, predio)
                new_folder_path = os.path.join(os.path.dirname(folder_path), new_folder_name)
                if folder_path != new_folder_path and os.path.exists(folder_path):
                    try:
                        os.rename(folder_path, new_folder_path)
                        results["renamed"] += 1
                        # Note: we continue using original folder_path references for analysis 
                        # but the disk state is now new_folder_path.
                    except OSError as e:
                        results["warnings"].append(
                            f"No pude cambiar el nombre de la carpeta '{os.path.basename(folder_path)}'. "
                            f"Parece que el nombre es demasiado largo o la carpeta está siendo usada por otro programa."
                        )

                # Step F: Build inventory rows
                inv_row = {
                    "ITEM": folder_number,
                    "ÍTEM": folder_number,
                    "No.": folder_number,
                    "N.": folder_number,
                    "N°": folder_number,
                    "ORDEN": folder_number,
                    "No. DE ORDEN": folder_number,
                    "SERIE - SUBSERIE - EXPEDIENTE": nombre,
                    "SERIE": nombre,
                    "SUBSERIE": nombre,
                    "EXPEDIENTE": nombre,
                    "NOMBRE DEL EXPEDIENTE": nombre,
                    "NOMBRE": nombre,
                    "CEDULA": cedula,
                    "CÉDULA": cedula,
                    "ID": cedula,
                    "IDENTIFICACION": cedula,
                    "CARPETA": "DIGITAL",
                    "SOPORTE": "DIGITAL",
                    "PREDIO": predio,
                    "NOMBRE DEL PREDIO": predio,
                    "FOLIO DE MATRICULA": matricula,
                    "MATRICULA": matricula,
                    "No. CARPETA": folder_number,
                    "N. CARPETA": folder_number,
                    "No. CAJA": "NA",
                    "N. CAJA": "NA",
                    "OBSERVACIONES": "",
                }
                inventory_rows.append(uppercase_row(inv_row))

                # Step G: Build checklist rows
                chk_row = {
                    "N. CARPETA": folder_number,
                    "NOMBREPARTICIPANTE": nombre,
                    "PREDIO": predio,
                    "CARPETA POR PARTICIPANTE": "DIGITAL",
                    "CARPETA POR PARTIPANTE": "DIGITAL",
                    "RUTA JURIDICA": detail["ruta_juridica_final"],
                    "FISO Y SOPORTES": observaciones,
                    "OBSERVACIONES": "",
                }
                for k, v in chk.items():
                    if k == "FISO Y SOPORTES" and observaciones == "ANTECEDENTES":
                        continue
                    chk_row[k] = v
                
                chk_row["CEDULA"] = cedula 
                chk_row["CEDULA (DOCUMENTO)"] = chk.get("CEDULA (DOCUMENTO)", "")
                checklist_rows.append(uppercase_row(chk_row))

                detail["n_carpeta"] = folder_number
                if detail["status"] == "PENDING":
                    detail["status"] = "MATCHED"
                results["matched"] += 1
                folder_number += 1

            except Exception as e:
                detail["status"] = "ERROR"
                results["errors"].append(f"Error con {row.get('Nombre', '?')}: {e}")

            processed.append(detail)

        results["details"] = processed

        # ── 6b. Detect Orphan Folders and their Municipio ────────────
        orphan_folders = []
        for f in folders:
            if f not in used_folders:
                prob_mun = None
                # Search for DTJ inside this specific folder
                for root, _, fnames in os.walk(f):
                    for fn in fnames:
                        if "dtj" in fn.lower() and fn.lower().endswith(".pdf"):
                            dtj_path = os.path.join(root, fn)
                            prob_mun = extract_municipio_from_pdf(dtj_path)
                            if prob_mun: break
                    if prob_mun: break
                
                orphan_folders.append({
                    "path": os.path.basename(f),
                    "probable_municipio": prob_mun or "NO SE PUDO LEER EL MUNICIPIO EN EL PDF"
                })
        
        results["orphan_folders"] = orphan_folders

        # ── 7. Append to existing Excels ─────────────────────────────
        out_inventario = os.path.join(tmp_dir, f"res_{os.path.basename(inventario_path)}")
        out_checklist = os.path.join(tmp_dir, f"res_{os.path.basename(checklist_path)}")

        append_inventory(inventario_path, inventory_rows, out_inventario)
        
        # Separate checklist rows by route to route them to different sheets
        admin_rows = []
        notarial_rows = []
        for r in checklist_rows:
            if "notarial" in str(r.get("RUTA JURIDICA", "")).lower():
                notarial_rows.append(r)
            else:
                admin_rows.append(r)

        # First pass: Administrative sheet (starts from original checklist)
        from services.exporter import append_checklist
        append_checklist(checklist_path, admin_rows, out_checklist, sheet_name="RUTA ADMINISTRATIVA")
        
        # Second pass: Notarial sheet (appends to the file produced in first pass)
        if notarial_rows:
            append_checklist(out_checklist, notarial_rows, out_checklist, sheet_name="RUTA NOTARIAL")

        # ── 8. Build output ZIP ──────────────────────────────────────
        output_zip_name = f"resultado_{municipio.replace(' ', '_')}.zip"
        output_zip_path = os.path.join(str(OUTPUTS_DIR), output_zip_name)

        with zipfile.ZipFile(output_zip_path, "w", zipfile.ZIP_DEFLATED) as zout:
            zout.write(win_safe_path(out_inventario), os.path.basename(inventario_path))
            zout.write(win_safe_path(out_checklist), os.path.basename(checklist_path))

            for dirpath, dirnames, filenames in os.walk(root_path):
                for fname in filenames:
                    full = os.path.join(dirpath, fname)
                    arcname = os.path.join("carpetas", os.path.relpath(full, root_path))
                    zout.write(win_safe_path(full), arcname)

        results["status"] = "completed"
        results["download_url"] = f"/api/download/{output_zip_name}"
        return results

    except HTTPException:
        raise
    except Exception as e:
        print(f"[FATAL ERROR] {traceback.format_exc()}")
        results["status"] = "error"
        results["errors"].append(f"Error crítico: {e}")
        results["traceback"] = traceback.format_exc()
        return JSONResponse(status_code=500, content=results)
    finally:
        if tmp_dir:
            win_rmtree(tmp_dir)


@app.get("/api/download/{filename}")
async def download_file(filename: str):
    file_path = OUTPUTS_DIR / filename
    if not file_path.exists():
        raise HTTPException(status_code=404, detail="Archivo no encontrado")
    return FileResponse(
        path=str(file_path),
        filename=filename,
        media_type="application/zip",
    )


# ── Helpers ──────────────────────────────────────────────────────────

def _get_extension(filename: str) -> str:
    return os.path.splitext(filename or "")[1].lower()


def _extract_compressed(file_path: str, ext: str, dest_dir: str) -> None:
    if ext == ".zip":
        try:
            with zipfile.ZipFile(file_path, "r") as zf:
                for member in zf.infolist():
                    target_path = os.path.join(dest_dir, member.filename)
                    if os.name == 'nt':
                        target_path = '\\\\?\\' + os.path.abspath(target_path)
                    
                    if member.filename.endswith('/'):
                        os.makedirs(target_path, exist_ok=True)
                    else:
                        parent = os.path.dirname(target_path)
                        os.makedirs(parent, exist_ok=True)
                        with zf.open(member) as src, open(target_path, 'wb') as dst:
                            shutil.copyfileobj(src, dst)
        except zipfile.BadZipFile as e:
            raise ValueError(f"Archivo ZIP inválido o corrupto: {e}")

    elif ext == ".rar":
        try:
            import py7zr
            with py7zr.SevenZipFile(file_path, mode='r') as archive:
                archive.extractall(path=dest_dir)
        except Exception:
            try:
                import rarfile
                with rarfile.RarFile(file_path, 'r') as rf:
                    rf.extractall(dest_dir)
            except Exception:
                raise ValueError("No se pudo extraer el RAR. Use ZIP.")


def _find_real_root(extract_dir: str) -> str:
    clean_dir = extract_dir.replace('\\\\?\\', '').replace('\\\\?/', '')
    try:
        children = [
            os.path.join(clean_dir, c)
            for c in os.listdir(clean_dir)
            if not c.startswith("__MACOSX") and not c.startswith(".")
        ]
        dirs = [c for c in children if os.path.isdir(c)]
        if len(dirs) == 1 and len(children) == 1:
            return dirs[0]
    except Exception:
        pass
    return clean_dir


def _find_dtj_pdf_in_folder(folder_path: str, nombre: str, predio: str) -> str | None:
    from rapidfuzz import fuzz as _fuzz
    target = normalize(f"{nombre} {predio}")
    best, best_score = None, 0
    for dirpath, _, filenames in os.walk(folder_path):
        for fname in filenames:
            if not fname.lower().endswith(".pdf"):
                continue
            norm = normalize(fname)
            if "dtj" not in norm and "informe" not in norm:
                continue
            full = os.path.join(dirpath, fname)
            score = _fuzz.token_set_ratio(target, norm)
            if "expediente" in normalize(dirpath):
                score += 10
            if score > best_score:
                best, best_score = full, score
    return best if best_score >= 40 else None


def _canonicalize_ruta(raw: str) -> str:
    if not raw: return ""
    norm = normalize(raw)
    if any(h in norm for h in ["baldio", "ley 160", "adjudicacion"]):
        return "Ruta Administrativa - Baldíos"
    elif any(h in norm for h in ["administrativa", "formaliz", "902"]):
        return "Ruta Administrativa"
    return raw


def _get_last_carpeta_number(excel_path: str) -> int:
    try:
        from openpyxl import load_workbook as _lw
        wb = _lw(excel_path, read_only=True, data_only=True)
        global_last = 0
        
        for ws in wb.worksheets:
            header_row_idx = 1
            headers = []
            for row in ws.iter_rows(min_row=1, max_row=10):
                row_vals = [str(c.value).strip().upper() if c.value else "" for c in row]
                if len([v for v in row_vals if v]) >= 3:
                    header_row_idx = row[0].row
                    headers = row_vals
                    break
            
            carpeta_col = None
            carpeta_names = ["N. CARPETA", "NO. CARPETA", "ÍTEM", "ITEM"]
            for i, h in enumerate(headers):
                h_clean = h.replace(".", "").replace("#","").replace(" ","").replace("Í","I").replace("°","")
                for name in carpeta_names:
                    name_clean = name.replace(".", "").replace("#","").replace(" ","").replace("°","")
                    if h_clean == name_clean:
                        carpeta_col = i
                        break
                if carpeta_col is not None: break
            
            last = 0
            sig_indices = [i for i, h in enumerate(headers) if any(k in str(h or "").upper() for k in ["NOMBRE", "CEDULA", "PREDIO", "PARTICIPANTE"])]
            
            for row in ws.iter_rows(min_row=header_row_idx + 1):
                # Check if this row has any significant data
                is_significant = False
                if sig_indices:
                    for i in sig_indices:
                        val = row[i].value
                        if val is not None:
                            sval = str(val).strip().upper()
                            if sval != "" and sval != "DIGITAL":
                                is_significant = True
                                break
                
                if not is_significant:
                    continue
                
                col = carpeta_col if carpeta_col is not None else 0
                if col < len(row):
                    val = row[col].value
                    if val:
                        try: last = max(last, int(float(str(val))))
                        except: pass
            
            global_last = max(global_last, last)
            
        wb.close()
        return global_last
    except:
        return 0