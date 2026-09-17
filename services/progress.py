"""
In-memory progress tracking.

The heavy work runs in a worker thread while the client polls
GET /api/progress/{job_id}, so the UI can show a real percentage and the
phase the system is on instead of a fake timer.
"""

import threading
import time
import uuid
from typing import Dict, Optional

_LOCK = threading.Lock()
_JOBS: Dict[str, dict] = {}
_TTL_SECONDS = 3600

# Ordered phases shown in the UI. Each one carries the percentage it starts at.
PHASES = [
    ("upload", "Subiendo archivos al servidor", 0),
    ("extract", "Descomprimiendo el archivo", 6),
    ("read_excel", "Leyendo la Base Principal", 14),
    ("group", "Agrupando carpetas por municipio", 20),
    ("process", "Procesando participantes", 25),
    ("zip", "Generando el ZIP de resultados", 90),
    ("done", "Terminado", 100),
]

PHASE_PERCENT = {name: pct for name, _, pct in PHASES}
PHASE_LABEL = {name: label for name, label, _ in PHASES}


def new_id() -> str:
    return uuid.uuid4().hex


def _cleanup_locked() -> None:
    now = time.time()
    stale = [k for k, v in _JOBS.items() if now - v.get("updated", 0) > _TTL_SECONDS]
    for k in stale:
        _JOBS.pop(k, None)


def start(job_id: Optional[str] = None, mode: str = "batch") -> str:
    job_id = job_id or new_id()
    with _LOCK:
        _cleanup_locked()
        _JOBS[job_id] = {
            "job_id": job_id,
            "mode": mode,
            "status": "running",
            "phase": "upload",
            "phase_label": PHASES[0][1],
            "percent": 0,
            "message": "Subiendo archivos al servidor…",
            "municipio": "",
            "municipios_done": 0,
            "municipios_total": 0,
            "participantes_done": 0,
            "participantes_total": 0,
            "phases": [{"key": k, "label": lbl} for k, lbl, _ in PHASES if k != "done"],
            "updated": time.time(),
        }
    return job_id


def update(job_id: str, **fields) -> None:
    if not job_id:
        return
    with _LOCK:
        job = _JOBS.get(job_id)
        if job is None:
            return
        if "phase" in fields:
            phase = fields["phase"]
            fields.setdefault("phase_label", PHASE_LABEL.get(phase, phase))
            fields.setdefault("percent", PHASE_PERCENT.get(phase, job["percent"]))
        if "percent" in fields:
            # never go backwards, never hit 100 before finishing
            fields["percent"] = max(job["percent"], min(99, int(fields["percent"])))
        job.update(fields)
        job["updated"] = time.time()


def finish(job_id: str, status: str = "completed", message: str = "") -> None:
    if not job_id:
        return
    with _LOCK:
        job = _JOBS.get(job_id)
        if job is None:
            return
        job.update(
            {
                "status": status,
                "phase": "done",
                "phase_label": "Terminado" if status == "completed" else "Detenido",
                "percent": 100 if status == "completed" else job["percent"],
                "message": message or ("Proceso completado" if status == "completed" else "Proceso detenido"),
                "updated": time.time(),
            }
        )


def get(job_id: str) -> Optional[dict]:
    with _LOCK:
        job = _JOBS.get(job_id)
        return dict(job) if job else None
