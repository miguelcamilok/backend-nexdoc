"""
Matcher — fuzzy-matches Excel rows to filesystem folders.
Handles both raw and already-renamed folder formats.
Falls back to DTJ PDF scanning.
"""

import os
import re
import pdfplumber
from typing import Optional, Tuple, List, Dict
from rapidfuzz import fuzz
from utils.text import normalize


def parse_folder_name(folder_name: str) -> Tuple[str, str]:
    """
    Parse a folder name into (nombre, predio).
    Handles:
      - Raw:      OLGA ROCIO MUÑOZ CORTTES_EL JARDIN
      - Renamed:  292_1059360915_OLGA ROCIO MUÑOZ CORTTES_EL JARDIN
      - Trailing: YONI MOJOMBOY_EL PEDREGAL_
    """
    # Split and filter empty parts to handle multiple/trailing underscores
    parts = [p.strip() for p in folder_name.split("_") if p.strip()]

    # If first two parts are numeric → already-processed folder (ID_CEDULA_NOMBRE_PREDIO)
    if len(parts) >= 3 and parts[0].isdigit() and parts[1].isdigit():
        # Everything between cedula and the last part is the name
        nombre = " ".join(parts[2:-1]) if len(parts) > 3 else parts[2]
        predio = parts[-1] if len(parts) > 3 else ""
    elif len(parts) >= 2:
        # Raw format: NOMBRE_PREDIO  or  NOMBRE APELLIDO_PREDIO
        # Take last part as predio, everything else as nombre
        predio = parts[-1]
        nombre = " ".join(parts[:-1])
    else:
        nombre = " ".join(parts) if parts else folder_name
        predio = ""

    return normalize(nombre), normalize(predio)


def find_folder_for_row(
    row: Dict, folders: List[str]
) -> Tuple[Optional[str], float, List[str]]:
    """
    Find best matching folder AND detect potential duplicates.
    A match requires high similarity in NOMBRE. 
    PREDIO helps distinguish between different records of the same person.
    """
    nombre = (row.get("NOMBRE") or row.get("Nombre") or "").strip()
    predio = (row.get("NOMBRE DEL PREDIO") or 
              row.get("Nombre del predio") or "").strip()
    
    if not folders or not nombre:
        return None, 0, []

    target_nombre = normalize(nombre)
    target_predio = normalize(predio)

    matches: List[Tuple[str, float]] = []

    for folder_path in folders:
        basename = os.path.basename(folder_path)
        fn, fp = parse_folder_name(basename)
        cedula = str(row.get("Cedula") or row.get("CEDULA") or "")

        # 1. CEDULA IS ABSOLUTE (If it matches perfectly, we found it)
        if cedula and len(cedula) > 5 and cedula in basename:
            matches.append((folder_path, 100.0))
            continue

        # 2. NAME MATCH
        # Use WRatio for flexibility with typos and substrings
        score_nombre = fuzz.WRatio(target_nombre, fn)
        
        # If WRatio is low, try token_set_ratio as fallback
        if score_nombre < 80:
            score_set = fuzz.token_set_ratio(target_nombre, fn)
            score_nombre = max(score_nombre, score_set)

        # If name match is still very low, skip
        if score_nombre < 70:
            # Check for rare cases where name is short but exactly matching
            if len(fn) > 3 and fn in target_nombre:
                score_nombre = 80 # Upgraded because it's a perfect substring
            else:
                continue

        # 3. PREDIO MATCH (The Tie-breaker)
        if target_predio and fp:
            score_predio = fuzz.token_sort_ratio(target_predio, fp)
            
            # If they have different predios, they CANNOT be a match for this row
            # Unless the name score is extremely high (100) or predio score is decent
            if score_predio < 70:
                # If name score is only decent, different predio excludes it
                if score_nombre < 90:
                    continue 

            # Weighted combination
            # 40% Name + 60% Predio (since predio is unique-ish)
            score = (score_nombre * 0.4) + (score_predio * 0.6)
        else:
            # Fallback if one doesn't have a predio part
            score = score_nombre

        if score >= 70: # Adjusted threshold to be slightly more inclusive
            matches.append((folder_path, score))

    if not matches:
        return None, 0, []

    # Sort and remove duplicates in list
    matches.sort(key=lambda x: x[1], reverse=True)
    
    best_path, best_score = matches[0]
    
    # Only consider duplicates if they have a COMPETITIVE score to the best one
    all_paths = [m[0] for m in matches if m[1] >= (best_score * 0.9)]
    
    return best_path, best_score, all_paths


def extract_municipio_from_pdf(filepath: str) -> Optional[str]:
    """
    Search for 'MUNICIPIO' keyword in the first page of the PDF.
    Returns the found municipio name (uppercase) or None.
    """
    try:
        with pdfplumber.open(filepath) as pdf:
            if not pdf.pages:
                return None
            first_page = pdf.pages[0]
            text = first_page.extract_text()
            if not text:
                return None
            
            # Simple keyword matching
            print(f"[DEBUG PDF] Text sample: {text[:200]}")
            
            match = re.search(r"(?:MUNICIPIO|MUNICIPIO DE):\s*([A-ZáéíóúÁÉÍÓÚñÑ\s]+)", text, re.IGNORECASE)
            if match:
                return match.group(1).strip().upper()
            
            # Fallback for other formats
            match = re.search(r"(?:UBICACION|UBICACIÓN):\s*([A-ZáéíóúÁÉÍÓÚñÑ\s]+)", text, re.IGNORECASE)
            if match:
                res = match.group(1).split(",")[0].strip().upper()
                # Clean prefix like "VEREDA" if it captured too much
                res = re.sub(r"^(?:VEREDA|DEPAR\w+|PAIS)\s*", "", res, flags=re.IGNORECASE).strip()
                return res
                
    except Exception as e:
        print(f"[DEBUG] Error reading PDF {filepath}: {e}")
    return None


def find_dtj_fallback(
    row: Dict, all_files: List[str]
) -> Optional[str]:
    """
    Fallback: search ALL files for DTJ PDFs matching this participant.
    Returns the parent folder of the best-matching DTJ PDF.
    """
    nombre = (row.get("NOMBRE") or row.get("Nombre") or "").strip()
    predio = (row.get("NOMBRE DEL PREDIO") or 
              row.get("Nombre del predio") or "").strip()
    target = normalize(f"{nombre} {predio}")

    best: Optional[str] = None
    best_score: float = 0

    for filepath in all_files:
        fname = os.path.basename(filepath)
        norm_name = normalize(fname)
        if "dtj" not in norm_name and "informe" not in norm_name:
            continue
        if not fname.lower().endswith(".pdf"):
            continue
        
        # WRatio handles cases like "YONY" vs "YONI" and partial name matches
        score = fuzz.WRatio(target, norm_name)
        if score > best_score:
            best, best_score = filepath, score

    if best and best_score >= 60:
        # Walk up to find the participant's root folder
        parent = os.path.dirname(best)
        if _looks_like_participant_folder(parent):
            return parent
        grandparent = os.path.dirname(parent)
        return grandparent

    return None


def _looks_like_participant_folder(path: str) -> bool:
    """Check if a path looks like a direct participant folder."""
    try:
        children = os.listdir(path)
        numbered = [c for c in children if c[:1].isdigit()]
        return len(numbered) >= 2
    except OSError:
        return False
