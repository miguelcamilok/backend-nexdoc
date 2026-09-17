"""
Batch mode helpers.

A single compressed file (e.g. "ENTREGA 9.zip") holds one folder per municipio,
and each municipio folder holds the participant folders plus its own Inventario
and Lista de Chequeo Excel files.

The same municipio can appear split across several folders with slightly
different names ("BALBOA_cargados por Dora", "BOLBOA_2"). Those are grouped
together and processed as one municipio, sharing a single pair of Excels.
"""

import os
import re
from typing import Dict, List, Optional, Tuple

from rapidfuzz import fuzz

from utils.text import normalize

# ── Entrega number ───────────────────────────────────────────────────

ENTREGA_IN_NAME = re.compile(
    r"(?:entrega|encarpetado)[^\d]{0,6}(\d+)|(\d+)[^\w]{0,3}(?:entrega|encarpetado)",
    re.IGNORECASE,
)


def parse_entrega_from_name(name: str) -> Optional[int]:
    """Extract the entrega number from a file/folder name ('ENTREGA 9.zip' → 9)."""
    if not name:
        return None
    base = os.path.splitext(os.path.basename(name))[0]
    m = ENTREGA_IN_NAME.search(base)
    if not m:
        return None
    num = m.group(1) or m.group(2)
    return int(num) if num else None


# ── Municipio folder names ───────────────────────────────────────────

# Suffixes people add to folder names that are not part of the municipio.
NOISE_PATTERNS = [
    r"[\s_\-]+(?:cargad|subid|revisad|entregad|organizad|verificad)[oa]s?\b.*$",
    r"[\s_\-]+por\s+.+$",
    r"[\s_\-]*\(\s*\d+\s*\)\s*$",          # "(1)"
    r"[\s_\-]+v?\d+$",                      # "_2", " v2"
    r"[\s_\-]+(?:copia|final|nuevo|nueva|ok|listo|parte)$",
    r"[\s_\-]+$",
]


def clean_municipio_folder_name(name: str) -> str:
    """Strip the usual suffixes so 'BALBOA_cargados por Dora' → 'BALBOA'."""
    cleaned = str(name or "").strip()
    changed = True
    while changed:
        changed = False
        for pat in NOISE_PATTERNS:
            new = re.sub(pat, "", cleaned, flags=re.IGNORECASE)
            if new != cleaned and new.strip():
                cleaned = new.strip()
                changed = True
    return cleaned or str(name or "").strip()


def resolve_municipio(
    folder_name: str, known_municipios: List[str], threshold: int = 80
) -> Tuple[Optional[str], float, str]:
    """
    Map a folder name to a municipio present in the Base Principal.
    Tolerates typos ('BOLBOA' → 'BALBOA').

    Returns (municipio or None, score, cleaned folder name).
    """
    cleaned = clean_municipio_folder_name(folder_name)
    target = normalize(cleaned)

    best, best_score = None, 0.0
    for mun in known_municipios:
        norm_mun = normalize(mun)
        score = max(
            fuzz.ratio(target, norm_mun),
            fuzz.token_set_ratio(target, norm_mun),
        )
        if score > best_score:
            best, best_score = mun, score

    if best is not None and best_score >= threshold:
        return best, best_score, cleaned
    return None, best_score, cleaned


def _subdirs(path: str) -> List[str]:
    try:
        names = sorted(os.listdir(path))
    except OSError:
        return []
    return [
        os.path.join(path, n)
        for n in names
        if not n.startswith(".") and n != "__MACOSX"
        and os.path.isdir(os.path.join(path, n))
    ]


def _looks_like_participant_folder(path: str) -> bool:
    """
    A participant folder holds the numbered sections ("1. SOLICITUD...",
    "2. EXPEDIENTE...") or carries a cedula in its name. Never a container.
    """
    if re.search(r"\d{5,}", os.path.basename(path)):
        return True
    numbered = [d for d in _subdirs(path) if os.path.basename(d)[:1].isdigit()]
    return len(numbered) >= 2


def group_municipio_folders(
    root_path: str,
    known_municipios: List[str],
    threshold: int = 80,
    max_depth: int = 3,
) -> Tuple[Dict[str, List[str]], List[Dict]]:
    """
    Find the municipio folders of the entrega and group them.

    Supported layouts (and any mix of them):

        ENTREGA 9/BALBOA/<participantes>
        ENTREGA 13/AMANDA/BALBOA/<participantes>      (una carpeta por responsable)
        ENTREGA 13/BASES DE DATOS/BALBOA/<excels>

    Folders whose name is not a municipio are treated as containers and
    searched one level deeper, up to max_depth.

    Returns (groups, unresolved) where groups maps the canonical municipio name
    from the Base Principal to the list of folders that belong to it.
    """
    groups: Dict[str, List[str]] = {}
    unresolved: List[Dict] = []

    def walk(path: str, depth: int) -> bool:
        """Group municipio folders under path. True if any was found."""
        found_any = False
        for full in _subdirs(path):
            name = os.path.basename(full)
            municipio, score, cleaned = resolve_municipio(
                name, known_municipios, threshold
            )
            if municipio is not None:
                groups.setdefault(municipio, []).append(full)
                found_any = True
                continue

            found_below = False
            if depth < max_depth and not _looks_like_participant_folder(full):
                found_below = walk(full, depth + 1)

            if found_below:
                found_any = True
            else:
                unresolved.append(
                    {
                        "folder": os.path.relpath(full, root_path),
                        "cleaned": cleaned,
                        "best_score": round(score, 1),
                    }
                )
        return found_any

    walk(root_path, 1)
    return groups, unresolved


# ── Excel detection inside a municipio folder ────────────────────────

EXCEL_EXT = (".xlsx", ".xlsm", ".xls")
CHECKLIST_HINTS = ("chequeo", "checklist", "lista de che")
INVENTARIO_HINTS = ("inventario", "formato unico", "fuid")


def find_excels(folder: str) -> Tuple[List[str], List[str]]:
    """
    Find the Inventario and Lista de Chequeo Excels sitting directly inside a
    municipio folder. Returns (inventarios, checklists).
    """
    inventarios, checklists = [], []
    try:
        entries = sorted(os.listdir(folder))
    except OSError:
        return inventarios, checklists

    for name in entries:
        full = os.path.join(folder, name)
        if not os.path.isfile(full):
            continue
        if name.startswith("~$") or name.startswith("."):
            continue
        if not name.lower().endswith(EXCEL_EXT):
            continue

        norm = normalize(name)
        if any(h in norm for h in CHECKLIST_HINTS):
            checklists.append(full)
        elif any(h in norm for h in INVENTARIO_HINTS):
            inventarios.append(full)

    return inventarios, checklists


def collect_group_excels(folders: List[str]) -> Dict[str, List[str]]:
    """Gather every Inventario / Checklist found across a municipio group."""
    inventarios, checklists = [], []
    for f in folders:
        inv, chk = find_excels(f)
        inventarios.extend(inv)
        checklists.extend(chk)
    return {"inventarios": inventarios, "checklists": checklists}


def pick_most_advanced(paths: List[str], last_number_fn) -> Optional[str]:
    """
    When a municipio group has more than one candidate Excel, keep the one that
    already has the highest N. CARPETA — i.e. the most up to date.
    """
    if not paths:
        return None
    if len(paths) == 1:
        return paths[0]
    scored = []
    for p in paths:
        try:
            scored.append((last_number_fn(p), p))
        except Exception:
            scored.append((0, p))
    scored.sort(key=lambda t: t[0], reverse=True)
    return scored[0][1]
