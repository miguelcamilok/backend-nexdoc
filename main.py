"""
Document Management Automation System — Main API
Cloud-ready FastAPI backend. Support for Windows Long Paths enabled.
"""

import os
import sys
import shutil
import tempfile
import traceback
import zipfile
import unicodedata
import re
from pathlib import Path
from typing import Callable, List, Dict, Optional, Tuple

import json

from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from starlette.background import BackgroundTask
from starlette.concurrency import run_in_threadpool

# Debug prints carry accents and symbols ("→", "Ñ"). On Windows, when the
# output is redirected, stdout falls back to cp1252 and a single print would
# abort the whole job. Force UTF-8 and never fail on an unencodable char.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except (AttributeError, ValueError):
        pass

# INTERNAL IMPORTS
from services.excel_parser import parse_base_principal, list_municipios, list_entregas
from services.matcher import find_folder_for_row, find_dtj_fallback, extract_municipio_from_pdf
from services.pdf_extractor import extract_ruta_juridica, extract_case_id_predio
from services.inventory_builder import append_inventory
from services.exporter import append_checklist
from services.checklist import evaluate_checklist, get_observaciones
from services.renamer import build_folder_name
from services.file_indexer import index_folders, index_all_files
from services.batch import (
    parse_entrega_from_name,
    group_municipio_folders,
    collect_group_excels,
    pick_most_advanced,
)
from services import progress
from services.rotulos import analyze_folder, build_excel, build_pdf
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
    version="2.1.0",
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


# ── Result scaffolding ───────────────────────────────────────────────

def _new_results(municipio: str = "") -> dict:
    return {
        "status": "processing",
        "municipio": municipio,
        "total_participants": 0,
        "matched": 0,
        "unmatched": 0,
        "renamed": 0,
        "corrected_routes": 0,
        "skipped": 0,
        "errors": [],
        "warnings": [],
        "details": [],
        "orphan_folders": [],
        "download_url": "",
        "entrega_procesada": "N/A",
        "entregas_disponibles": [],
    }


# ── Core processing ──────────────────────────────────────────────────

def _process_participants(
    municipio: str,
    participants: List[Dict],
    search_roots: List[str],
    inventario_path: str,
    checklist_path: str,
    out_inventario: str,
    out_checklist: str,
    results: dict,
    progress_cb: Optional[Callable[[int, int], None]] = None,
    skipped: Optional[List[Dict]] = None,
) -> None:
    """
    Match every participant against the participant folders found under
    search_roots, rename the folders, and append the new rows to the
    Inventario / Lista de Chequeo Excels.

    search_roots may hold more than one directory: a municipio split across
    several folders ("BALBOA_cargados por Dora", "BOLBOA_2") is processed as
    one, so numbering stays continuous and both share the same Excels.
    """
    # ── Index folders and files across every root of this municipio ──
    folders: List[str] = []
    all_files: List[str] = []
    for root in search_roots:
        folders.extend(index_folders(root))
        all_files.extend(index_all_files(root))

    # ── Detect last N_CARPETA from the existing Excels ───────────────
    last_inv = _get_last_carpeta_number(inventario_path)
    last_chk = _get_last_carpeta_number(checklist_path)
    folder_number = max(last_inv, last_chk) + 1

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

    # ── Process each participant ─────────────────────────────────────
    processed = []
    inventory_rows = []
    checklist_rows = []
    used_folders = set()

    total_participants = len(participants)
    for idx, row in enumerate(participants):
        if progress_cb:
            progress_cb(idx, total_participants)

        detail = {
            "index": idx + 1,
            "municipio": municipio,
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
                        f"[{municipio}] ¡No encontré la carpeta de '{nombre}'! Revisa si su nombre en el Excel está bien escrito "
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
                        f"[{municipio}] No pude cambiar el nombre de la carpeta '{os.path.basename(folder_path)}'. "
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
            results["errors"].append(f"[{municipio}] Error con {row.get('Nombre', '?')}: {e}")

        processed.append(detail)

    if progress_cb:
        progress_cb(total_participants, total_participants)

    # ── Participants marked green: leave their folders untouched ─────
    # Matched after everyone else so they never take a folder that belongs
    # to a participant that does get processed.
    for row in skipped or []:
        nombre = str(row.get("Nombre") or row.get("NOMBRE") or "")
        available_folders = [f for f in folders if f not in used_folders]
        matched_folder, _, all_matches = find_folder_for_row(row, available_folders)
        for m in all_matches:
            used_folders.add(m)
        processed.append({
            "index": len(processed) + 1,
            "municipio": municipio,
            "nombre": nombre,
            "cedula": str(row.get("Cedula") or row.get("CEDULA") or ""),
            "predio": row.get("Nombre del predio") or row.get("NOMBRE DEL PREDIO") or "",
            "status": "OMITIDO_VERDE",
            "match_type": "",
            "match_score": 0,
            "carpeta": os.path.basename(matched_folder) if matched_folder else "",
            "observaciones": row.get("_motivo_omitido", ""),
        })
        results["skipped"] = results.get("skipped", 0) + 1
        results["warnings"].append(
            f"[{municipio}] '{nombre.strip()}' está marcado en verde en la Base Principal: "
            f"no se renombró ni se agregó a los Excel."
        )

    results["details"].extend(processed)

    # ── Detect Orphan Folders and their Municipio ────────────────────
    for f in folders:
        if f in used_folders:
            continue
        prob_mun = None
        # Search for DTJ inside this specific folder
        for root, _, fnames in os.walk(f):
            for fn in fnames:
                if "dtj" in fn.lower() and fn.lower().endswith(".pdf"):
                    dtj_path = os.path.join(root, fn)
                    prob_mun = extract_municipio_from_pdf(dtj_path)
                    if prob_mun: break
            if prob_mun: break

        results["orphan_folders"].append({
            "path": os.path.basename(f),
            "municipio_carpeta": municipio,
            "probable_municipio": prob_mun or "NO SE PUDO LEER EL MUNICIPIO EN EL PDF"
        })

    # ── Append to existing Excels ────────────────────────────────────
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
    append_checklist(checklist_path, admin_rows, out_checklist, sheet_name="RUTA ADMINISTRATIVA")

    # Second pass: Notarial sheet (appends to the file produced in first pass)
    if notarial_rows:
        append_checklist(out_checklist, notarial_rows, out_checklist, sheet_name="RUTA NOTARIAL")


# ── Endpoint: entregas available in a Base Principal ─────────────────

@app.post("/api/entregas")
async def get_entregas(
    principal: UploadFile = File(...),
    municipio: str = Form(default=""),
):
    """
    Inspect a Base Principal and return the ENCARPETADO N ENTREGA numbers it
    contains, so the UI can let the user pick one instead of always taking
    the last one.
    """
    tmp_dir = tempfile.mkdtemp(prefix="ds_e_", dir=_get_temp_base())
    try:
        principal_path = os.path.join(tmp_dir, "base_principal.xlsx")
        await _save_upload(principal, principal_path)

        entregas = await run_in_threadpool(
            list_entregas, principal_path, municipio.strip() or None
        )
        municipios = await run_in_threadpool(list_municipios, principal_path)
        return {
            "status": "ok",
            "entregas": entregas,
            "municipios": municipios,
        }
    except Exception as e:
        print(f"[ERROR /api/entregas] {traceback.format_exc()}")
        raise HTTPException(status_code=400, detail=f"No se pudo leer la Base Principal: {e}")
    finally:
        win_rmtree(tmp_dir)


# ── Endpoint: single municipio (original flow) ───────────────────────

@app.post("/api/process")
async def process_documents(
    municipio: str = Form(...),
    hoja: str = Form(default="DRI III"),
    entrega: str = Form(default=""),
    job_id: str = Form(default=""),
    principal: UploadFile = File(...),
    inventario: UploadFile = File(...),
    checklist: UploadFile = File(...),
    carpetas: UploadFile = File(...),
):
    """
    Single-municipio endpoint.
    Receives 4 files (principal, inventario, checklist, carpetas .zip/.rar)
    + municipio text, and optionally the entrega number to process.
    Returns a JSON summary with a download URL for the result ZIP.
    """
    job_id = progress.start(job_id, mode="single")
    tmp_dir = None
    results = _new_results(municipio)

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
            await _save_upload(fobj, dest)

        # The heavy work is blocking: run it off the event loop so the
        # progress endpoint keeps answering while it runs.
        results = await run_in_threadpool(
            _run_single,
            tmp_dir, municipio, hoja, _parse_int(entrega),
            principal_path, inventario_path, checklist_path,
            carpetas_path, carpetas_ext, carpetas.filename or "",
            results, job_id,
        )
        return results

    except HTTPException as e:
        progress.finish(job_id, "error", str(e.detail))
        raise
    except Exception as e:
        print(f"[FATAL ERROR] {traceback.format_exc()}")
        progress.finish(job_id, "error", str(e))
        results["status"] = "error"
        results["errors"].append(f"Error crítico: {e}")
        results["traceback"] = traceback.format_exc()
        return JSONResponse(status_code=500, content=results)
    finally:
        if tmp_dir:
            win_rmtree(tmp_dir)


def _run_single(
    tmp_dir: str,
    municipio: str,
    hoja: str,
    entrega_num: Optional[int],
    principal_path: str,
    inventario_path: str,
    checklist_path: str,
    carpetas_path: str,
    carpetas_ext: str,
    carpetas_filename: str,
    results: dict,
    job_id: str,
) -> dict:
    """Blocking body of /api/process. Runs in a worker thread."""
    # ── Extract compressed file (.zip or .rar) ───────────────────────
    progress.update(job_id, phase="extract", message="Descomprimiendo el archivo…")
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

    # If no entrega was requested, take it from the ZIP name ("ENTREGA 9.zip")
    if entrega_num is None:
        entrega_num = parse_entrega_from_name(carpetas_filename)

    # ── Parse Base Principal ─────────────────────────────────────────
    progress.update(job_id, phase="read_excel", message="Leyendo la Base Principal…")
    participants = parse_base_principal(principal_path, municipio, hoja, entrega_num)

    # Read entrega metadata stashed by the parser
    entrega_procesada    = getattr(parse_base_principal, "_last_entrega", "N/A")
    entregas_disponibles = getattr(parse_base_principal, "_last_entrega_options", [])
    skipped_rows         = getattr(parse_base_principal, "_last_skipped", [])

    results["total_participants"]     = len(participants)
    results["entrega_procesada"]      = entrega_procesada
    results["entregas_disponibles"]   = entregas_disponibles

    if not participants and not skipped_rows:
        raise HTTPException(
            status_code=400,
            detail=(
                f"Se buscó municipio: '{municipio}' — encontrados: 0 participantes. "
                f"Entrega solicitada: {entrega_num or 'última'}. "
                f"Entregas disponibles: {entregas_disponibles}"
            ),
        )

    # ── Process ──────────────────────────────────────────────────────
    progress.update(
        job_id,
        phase="process",
        municipio=municipio,
        municipios_total=1,
        participantes_total=len(participants),
        message=f"Procesando {len(participants)} participantes de {municipio}…",
    )

    def on_participant(done: int, total: int):
        pct = 25 + (65 * done / max(total, 1))
        progress.update(
            job_id,
            percent=pct,
            participantes_done=done,
            message=f"{municipio}: participante {min(done + 1, total)} de {total}",
        )

    out_inventario = os.path.join(tmp_dir, f"res_{os.path.basename(inventario_path)}")
    out_checklist = os.path.join(tmp_dir, f"res_{os.path.basename(checklist_path)}")

    _process_participants(
        municipio=municipio,
        participants=participants,
        search_roots=[root_path],
        inventario_path=inventario_path,
        checklist_path=checklist_path,
        out_inventario=out_inventario,
        out_checklist=out_checklist,
        results=results,
        progress_cb=on_participant,
        skipped=getattr(parse_base_principal, "_last_skipped", []),
    )

    # ── Build output ZIP ─────────────────────────────────────────────
    progress.update(job_id, phase="zip", message="Generando el ZIP de resultados…")
    output_zip_name = f"resultado_{_safe_name(municipio)}.zip"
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
    results["job_id"] = job_id
    results["download_url"] = f"/api/download/{output_zip_name}"
    progress.finish(job_id, "completed", "Proceso completado")
    return results


# ── Endpoint: whole entrega in one ZIP ───────────────────────────────

@app.post("/api/process-batch")
async def process_batch(
    hoja: str = Form(default="DRI III"),
    entrega: str = Form(default=""),
    job_id: str = Form(default=""),
    principal: UploadFile = File(...),
    carpetas: UploadFile = File(...),
):
    """
    Batch endpoint: one compressed file per entrega.

    Expected layout inside the ZIP:

        ENTREGA 9/
            BALBOA_cargados por Dora/
                <participant folders...>
                Balboa_Formato_Unico_de_Inventario.xlsx
                LISTA DE CHEQUEO BALBOA.xlsx
            BOLBOA_2/
                <participant folders...>
            OTRO MUNICIPIO/
                ...

    Municipio folders may also sit one level down, under a folder per
    responsable, with the Excels kept apart in BASES DE DATOS:

        ENTREGA 13/
            AMANDA/BALBOA/<participant folders...>
            DIANA/BALBOA/<participant folders...>
            BASES DE DATOS/BALBOA/<Inventario + Lista de Chequeo>

    Municipio folders are matched against the Base Principal (typos tolerated)
    and folders of the same municipio are merged, so a split municipio shares
    one continuous numbering and one pair of Excels.
    """
    job_id = progress.start(job_id, mode="batch")
    tmp_dir = None
    summary = {
        "status": "processing",
        "mode": "batch",
        "job_id": job_id,
        "entrega_procesada": "N/A",
        "entregas_disponibles": [],
        "total_participants": 0,
        "matched": 0,
        "unmatched": 0,
        "renamed": 0,
        "corrected_routes": 0,
        "skipped": 0,
        "municipios": [],
        "unresolved_folders": [],
        "errors": [],
        "warnings": [],
        "details": [],
        "orphan_folders": [],
        "download_url": "",
    }

    try:
        # ── 1. Save uploads ──────────────────────────────────────────
        tmp_dir = tempfile.mkdtemp(prefix="ds_b_", dir=_get_temp_base())

        principal_path = os.path.join(tmp_dir, "base_principal.xlsx")
        carpetas_ext = _get_extension(carpetas.filename)
        if carpetas_ext not in (".zip", ".rar"):
            raise HTTPException(
                status_code=400,
                detail=f"Formato no soportado: {carpetas_ext}. Use .zip o .rar",
            )
        carpetas_path = os.path.join(tmp_dir, f"entrega{carpetas_ext}")

        for fobj, dest in [(principal, principal_path), (carpetas, carpetas_path)]:
            await _save_upload(fobj, dest)

        # The heavy work is blocking: run it off the event loop so the
        # progress endpoint keeps answering while it runs.
        summary = await run_in_threadpool(
            _run_batch,
            tmp_dir, hoja, _parse_int(entrega),
            principal_path, carpetas_path, carpetas_ext,
            carpetas.filename or "", summary, job_id,
        )
        return summary

    except HTTPException as e:
        progress.finish(job_id, "error", str(e.detail))
        raise
    except Exception as e:
        print(f"[FATAL ERROR BATCH] {traceback.format_exc()}")
        progress.finish(job_id, "error", str(e))
        summary["status"] = "error"
        summary["errors"].append(f"Error crítico: {e}")
        summary["traceback"] = traceback.format_exc()
        return JSONResponse(status_code=500, content=summary)
    finally:
        if tmp_dir:
            win_rmtree(tmp_dir)


def _run_batch(
    tmp_dir: str,
    hoja: str,
    entrega_num: Optional[int],
    principal_path: str,
    carpetas_path: str,
    carpetas_ext: str,
    carpetas_filename: str,
    summary: dict,
    job_id: str,
) -> dict:
    """Blocking body of /api/process-batch. Runs in a worker thread."""
    # ── 2. Extract ───────────────────────────────────────────────────
    progress.update(job_id, phase="extract", message="Descomprimiendo el archivo…")
    extract_dir = os.path.join(tmp_dir, "extracted")
    os.makedirs(extract_dir, exist_ok=True)
    try:
        _extract_compressed(carpetas_path, carpetas_ext, extract_dir)
    except Exception as exc:
        raise HTTPException(
            status_code=400,
            detail=f"No se pudo extraer el archivo {carpetas_ext}: {exc}",
        )
    root_path = _find_real_root(extract_dir)

    # ── 3. Entrega number: form value, else ZIP/folder name ──────────
    if entrega_num is None:
        entrega_num = parse_entrega_from_name(carpetas_filename)
    if entrega_num is None:
        entrega_num = parse_entrega_from_name(os.path.basename(root_path))
    if entrega_num is None:
        raise HTTPException(
            status_code=400,
            detail=(
                "No pude deducir el número de entrega. Nombre el comprimido "
                "como 'ENTREGA 9.zip' o indique el número en el formulario."
            ),
        )

    entrega_label = f"ENTREGA {entrega_num}"
    summary["entrega_procesada"] = f"ENCARPETADO {entrega_num} ENTREGA"

    # ── 4. Map municipio folders to the Base Principal ───────────────
    progress.update(
        job_id,
        phase="read_excel",
        message=f"Leyendo la Base Principal ({entrega_label})…",
    )
    summary["entregas_disponibles"] = list_entregas(principal_path)

    known_municipios = list_municipios(principal_path)
    if not known_municipios:
        raise HTTPException(
            status_code=400,
            detail="No encontré la columna MUNICIPIO en la Base Principal.",
        )

    progress.update(
        job_id, phase="group", message="Agrupando carpetas por municipio…"
    )
    groups, unresolved = group_municipio_folders(root_path, known_municipios)
    summary["unresolved_folders"] = unresolved
    for u in unresolved:
        summary["warnings"].append(
            f"Carpeta '{u['folder']}' no coincide con ningún municipio de la "
            f"Base Principal (mejor parecido: {u['best_score']}%). Se copió sin procesar."
        )

    if not groups:
        raise HTTPException(
            status_code=400,
            detail=(
                "Ninguna carpeta del comprimido coincide con un municipio de la "
                "Base Principal. Revise los nombres de las carpetas."
            ),
        )

    # ── 5. Process municipio by municipio ────────────────────────────
    # replaced_excels: original Excels that must not be copied to the output,
    # because an updated version takes their place.
    replaced_excels = set()
    # output_excels: updated file → arcname inside the result ZIP
    output_excels: List[Tuple[str, str]] = []

    municipios_ordenados = sorted(groups.keys())
    total_municipios = len(municipios_ordenados)
    # The municipio loop owns the 25% → 90% slice of the bar.
    SLICE_START, SLICE_END = 25.0, 90.0
    slice_per_municipio = (SLICE_END - SLICE_START) / max(total_municipios, 1)

    progress.update(
        job_id,
        phase="process",
        municipios_total=total_municipios,
        message=f"{total_municipios} municipios detectados en la {entrega_label}",
    )

    for m_idx, municipio in enumerate(municipios_ordenados):
        folders = groups[municipio]
        mun_result = _new_results(municipio)
        mun_result["carpetas_origen"] = [os.path.relpath(f, root_path) for f in folders]
        mun_result["entrega_procesada"] = summary["entrega_procesada"]

        mun_start = SLICE_START + m_idx * slice_per_municipio
        progress.update(
            job_id,
            percent=mun_start,
            municipio=municipio,
            municipios_done=m_idx,
            participantes_done=0,
            participantes_total=0,
            message=f"Municipio {m_idx + 1} de {total_municipios}: {municipio}",
        )

        try:
            # 5a. Locate the Excels of this municipio (any of its folders)
            excels = collect_group_excels(folders)
            inv_path = pick_most_advanced(excels["inventarios"], _get_last_carpeta_number)
            chk_path = pick_most_advanced(excels["checklists"], _get_last_carpeta_number)

            if not inv_path or not chk_path:
                missing = []
                if not inv_path: missing.append("Inventario")
                if not chk_path: missing.append("Lista de Chequeo")
                msg = (
                    f"[{municipio}] No encontré el Excel de {' ni '.join(missing)} "
                    f"dentro de sus carpetas. Se copió sin procesar."
                )
                summary["warnings"].append(msg)
                mun_result["status"] = "sin_excel"
                mun_result["errors"].append(msg)
                summary["municipios"].append(mun_result)
                continue

            if len(excels["inventarios"]) > 1 or len(excels["checklists"]) > 1:
                summary["warnings"].append(
                    f"[{municipio}] Hay más de un Excel de inventario/chequeo en sus carpetas. "
                    f"Usé el más avanzado: '{os.path.basename(inv_path)}' y "
                    f"'{os.path.basename(chk_path)}'."
                )

            mun_result["inventario"] = os.path.basename(inv_path)
            mun_result["checklist"] = os.path.basename(chk_path)

            # 5b. Participants of this municipio for the requested entrega
            participants = parse_base_principal(
                principal_path, municipio, hoja, entrega_num
            )
            mun_result["total_participants"] = len(participants)
            mun_result["entregas_disponibles"] = getattr(
                parse_base_principal, "_last_entrega_options", []
            )
            skipped_rows = getattr(parse_base_principal, "_last_skipped", [])

            if not participants and not skipped_rows:
                msg = (
                    f"[{municipio}] Sin participantes en la {entrega_label}. "
                    f"Entregas disponibles para este municipio: "
                    f"{mun_result['entregas_disponibles']}"
                )
                summary["warnings"].append(msg)
                mun_result["status"] = "sin_participantes"
                summary["municipios"].append(mun_result)
                continue

            # 5c. Run the same process as the single-municipio flow
            work_dir = os.path.join(tmp_dir, "out", _safe_name(municipio))
            os.makedirs(work_dir, exist_ok=True)
            out_inv = os.path.join(work_dir, os.path.basename(inv_path))
            out_chk = os.path.join(work_dir, os.path.basename(chk_path))

            def on_participant(done: int, total: int, _mun=municipio, _start=mun_start):
                progress.update(
                    job_id,
                    percent=_start + slice_per_municipio * (done / max(total, 1)),
                    participantes_done=done,
                    participantes_total=total,
                    message=f"{_mun}: participante {min(done + 1, total)} de {total}",
                )

            _process_participants(
                municipio=municipio,
                participants=participants,
                search_roots=folders,
                inventario_path=inv_path,
                checklist_path=chk_path,
                out_inventario=out_inv,
                out_checklist=out_chk,
                results=mun_result,
                progress_cb=on_participant,
                skipped=skipped_rows,
            )

            # The updated Excels replace every original of this municipio,
            # and are written back where the base pair lived.
            for p in excels["inventarios"] + excels["checklists"]:
                replaced_excels.add(os.path.normcase(os.path.abspath(p)))

            output_excels.append((
                out_inv,
                os.path.join(
                    entrega_label,
                    os.path.relpath(inv_path, root_path),
                ),
            ))
            output_excels.append((
                out_chk,
                os.path.join(
                    entrega_label,
                    os.path.relpath(chk_path, root_path),
                ),
            ))

            mun_result["status"] = "completed"

        except Exception as e:
            print(f"[ERROR municipio {municipio}] {traceback.format_exc()}")
            mun_result["status"] = "error"
            mun_result["errors"].append(f"[{municipio}] {e}")
            summary["errors"].append(f"[{municipio}] {e}")

        # Roll municipio numbers into the global summary
        for key in ("total_participants", "matched", "unmatched", "renamed", "corrected_routes", "skipped"):
            summary[key] += mun_result.get(key, 0)
        summary["warnings"].extend(mun_result.get("warnings", []))
        summary["errors"].extend(mun_result.get("errors", []))
        summary["details"].extend(mun_result.get("details", []))
        summary["orphan_folders"].extend(mun_result.get("orphan_folders", []))
        # Keep the per-municipio card light: details live in the global list
        mun_result_light = {k: v for k, v in mun_result.items() if k != "details"}
        summary["municipios"].append(mun_result_light)

    progress.update(job_id, municipios_done=total_municipios)

    # ── 6. Build one output ZIP for the whole entrega ────────────────
    progress.update(
        job_id, phase="zip", message="Comprimiendo el resultado de la entrega…"
    )
    output_zip_name = f"resultado_{_safe_name(entrega_label)}.zip"
    output_zip_path = os.path.join(str(OUTPUTS_DIR), output_zip_name)

    with zipfile.ZipFile(output_zip_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for dirpath, dirnames, filenames in os.walk(root_path):
            for fname in filenames:
                full = os.path.join(dirpath, fname)
                if os.path.normcase(os.path.abspath(full)) in replaced_excels:
                    continue
                arcname = os.path.join(
                    entrega_label, os.path.relpath(full, root_path)
                )
                zout.write(win_safe_path(full), arcname)

        for src, arcname in output_excels:
            zout.write(win_safe_path(src), arcname)

    summary["status"] = "completed"
    summary["download_url"] = f"/api/download/{output_zip_name}"
    progress.finish(job_id, "completed", "Entrega procesada")
    return summary


# ── Rótulos de títulos ───────────────────────────────────────────────

ROTULOS_PHASES = [
    {"key": "upload", "label": "Subiendo resoluciones"},
    {"key": "read", "label": "Leyendo resoluciones"},
]


@app.post("/api/rotulos/scan")
async def rotulos_scan(request: Request, job_id: str = ""):
    """
    One label per participant folder. Multipart:
        manifest  JSON {"carpetas": [{"id", "carpeta", "vacia", "files": [i, …]}, …]}
        f<i>      the candidate PDFs (planos and copias exentas are not sent)
    job_id comes in the query string so progress exists while the upload runs.
    """
    job_id = progress.start(job_id or None, mode="rotulos")
    progress.update(job_id, phases=ROTULOS_PHASES, phase_label=ROTULOS_PHASES[0]["label"], message="Subiendo resoluciones…")
    tmp_dir = tempfile.mkdtemp(prefix="ds_r_", dir=_get_temp_base())
    try:
        # An entrega can hold thousands of PDFs: lift Starlette's default 1000-file limit.
        form = await request.form(max_files=20000, max_fields=20000)
        try:
            carpetas = json.loads(form.get("manifest") or "{}").get("carpetas", [])
        except json.JSONDecodeError:
            raise HTTPException(status_code=400, detail="Manifiesto de carpetas inválido.")
        paths: Dict[str, str] = {}
        for key, value in form.multi_items():
            if key.startswith("f") and hasattr(value, "read"):
                dest = os.path.join(tmp_dir, f"{key}.pdf")
                await _save_upload(value, dest)
                paths[key[1:]] = dest
        await form.close()
        items = await run_in_threadpool(_run_rotulos, carpetas, paths, job_id)
        progress.finish(job_id, "completed", f"{len(items)} carpetas leídas")
        return {"job_id": job_id, "items": items}
    except HTTPException as e:
        progress.finish(job_id, "error", str(e.detail))
        raise
    except Exception as e:
        print(f"[FATAL ERROR ROTULOS] {traceback.format_exc()}")
        progress.finish(job_id, "error", str(e))
        raise HTTPException(status_code=500, detail=f"Error leyendo las resoluciones: {e}")
    finally:
        win_rmtree(tmp_dir)


def _run_rotulos(carpetas: List[Dict], paths: Dict[str, str], job_id: str) -> List[Dict]:
    total = len(carpetas)
    items = []
    for n, c in enumerate(carpetas):
        progress.update(
            job_id,
            phase="read",
            phase_label=ROTULOS_PHASES[1]["label"],
            percent=30 + 69 * n / max(total, 1),
            participantes_done=n,
            participantes_total=total,
            message=c.get("carpeta", ""),
        )
        pdfs = [paths[str(i)] for i in c.get("files", []) if str(i) in paths]
        item = analyze_folder(c.get("carpeta", ""), pdfs, bool(c.get("vacia")))
        item["id"] = c.get("id")
        items.append(item)
    return items


@app.post("/api/rotulos/parse")
async def rotulos_parse(file: UploadFile = File(...), carpeta: str = Form(default="")):
    """Read one replacement resolution uploaded from the review screen."""
    tmp_dir = tempfile.mkdtemp(prefix="ds_rp_", dir=_get_temp_base())
    try:
        dest = os.path.join(tmp_dir, "resolucion.pdf")
        await _save_upload(file, dest)
        return await run_in_threadpool(analyze_folder, carpeta, [dest])
    finally:
        win_rmtree(tmp_dir)


ROTULOS_EXPORTS = {
    "xlsx": (build_excel, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
    "pdf": (build_pdf, "application/pdf"),
}


@app.post("/api/rotulos/export/{formato}")
async def rotulos_export(formato: str, payload: dict):
    """payload: {"nombre": str, "items": [{categoria, responsable, carpeta, rotulo}]} -> .xlsx | .pdf"""
    if formato not in ROTULOS_EXPORTS:
        raise HTTPException(status_code=400, detail=f"Formato no soportado: {formato}. Use xlsx o pdf.")
    items = payload.get("items") or []
    if not items:
        raise HTTPException(status_code=400, detail="No hay rótulos para generar.")
    build, media_type = ROTULOS_EXPORTS[formato]
    nombre = re.sub(r'[<>:"/\\|?*]', "", str(payload.get("nombre") or "")).strip().upper() or "TITULOS"
    tmp_dir = tempfile.mkdtemp(prefix="ds_rx_", dir=_get_temp_base())
    out = os.path.join(tmp_dir, f"rotulos.{formato}")
    try:
        await run_in_threadpool(build, items, out)
    except Exception:
        win_rmtree(tmp_dir)
        raise
    return FileResponse(
        path=out,
        filename=f"ROTULOS_{nombre}.{formato}",
        media_type=media_type,
        background=BackgroundTask(win_rmtree, tmp_dir),
    )


@app.get("/api/progress/{job_id}")
async def get_progress(job_id: str):
    """Live status of a running job, polled by the UI."""
    job = progress.get(job_id)
    if job is None:
        return {"status": "unknown", "percent": 0, "message": "Preparando…"}
    return job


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


async def _save_upload(fobj: UploadFile, dest: str, chunk_size: int = 1024 * 1024) -> None:
    """Stream an upload to disk instead of holding the whole file in memory."""
    with open(dest, "wb") as f:
        while True:
            chunk = await fobj.read(chunk_size)
            if not chunk:
                break
            f.write(chunk)


def _parse_int(value) -> Optional[int]:
    """Lenient int parsing for optional form fields."""
    try:
        s = str(value or "").strip()
        return int(float(s)) if s else None
    except (TypeError, ValueError):
        return None


def _safe_name(text: str) -> str:
    """Filename-safe version of a municipio / entrega label."""
    cleaned = re.sub(r'[<>:"/\\|?*]', "", str(text or "")).strip()
    return cleaned.replace(" ", "_") or "resultado"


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
