"""
Checklist — evaluates document presence in participant folder.
Uses keyword token matching against filenames.
"""

import os
from typing import Dict
from utils.text import normalize


RULES = {
    "FORMULARIO DE INSCRIPCION": {
        "keywords": ["inscripcion", "preinscripcion"],
        "match": "any"
    },
    "FORMULARIO QUE APRUEBA LA INSCRIPCION": {
        "keywords": ["revision", "aprueba"],
        "match": "any"  
    },
    "CEDULA (DOCUMENTO)": {
        "keywords": ["cedula", "cc", "documento de identidad"],
        "match": "any"
    },
    "INFORME TECNICO JURIDICO": {
        "keywords": ["dtj", "informe tecnico", "informe juridico", "tecnico juridico"],
        "match": "any"
    },
    "CONSULTA VUR CERTIFICADO DE TRADICION": {
        "keywords": ["fmi", "vur", "formulario de calificacion", "certificado de tradicion", "tradicion"],
        "match": "any"
    },
    "FOTO IDENTIFICACION": {
        "keywords": ["dtp", "foto", "fotografia", "identificacion", "foto identificacion"],
        "match": "any"
    },
    "R1 Y R2": {
        "keywords": ["r1", "r2", "r1 y r2"],
        "match": "any"
    },
    "FISO Y SOPORTES": {
        "keywords": ["fiso"],
        "match": "any"
    }
}

def get_observaciones(folder_path: str) -> str:
    """Returns 'ANTECEDENTES' if antecedente files found, or if they are inside any folder named 'ANTECEDENTES'."""
    if not os.path.exists(folder_path):
        return ""
    
    # Common keywords for background checks in Colombia
    keywords = ["antecedente", "procuraduria", "contraloria", "policia", "judicial"]
    
    for root, dirs, files in os.walk(folder_path):
        norm_root = normalize(root)
        
        # Folder check
        if any(k in norm_root for k in keywords) and files:
            return "ANTECEDENTES"
            
        # File check
        for fname in files:
            name = normalize(fname)
            if any(k in name for k in keywords):
                return "ANTECEDENTES"
    return ""

def evaluate_checklist(folder_path: str) -> dict:
    """Scan folder recursively, mark X if file found, empty if not."""
    result = {k: "" for k in RULES}
    result["DOCUMENTOS APORTADOS POR EL PARTICIPANTES"] = "X"
    
    if not os.path.exists(folder_path):
        return result
        
    for root, dirs, files in os.walk(folder_path):
        for fname in files:
            name = normalize(fname)
            name_no_ext = normalize(os.path.splitext(fname)[0])
            
            for field, rule in RULES.items():
                if result[field] == "X":
                    continue
                keywords = rule["keywords"]
                if any(k in name or k in name_no_ext for k in keywords):
                    result[field] = "X"
    
    return result
