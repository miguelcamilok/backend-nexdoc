"""
Folder Renamer — builds standardized folder names.
Format: {N_CARPETA}_{CEDULA}_{NOMBRE}_{PREDIO}
"""

import re
from utils.text import clean_for_filename


def build_folder_name(
    folder_number: int,
    cedula: str,
    nombre: str,
    predio: str,
) -> str:
    """
    Build: {N}_{CEDULA}_{NOMBRE}_{PREDIO}
    Example: 292_1059360915_OLGA ROCIO MUÑOZ CORTTES_EL JARDIN
    """
    c = str(cedula).strip()
    n = clean_for_filename(nombre.strip().upper())
    p = clean_for_filename(predio.strip().upper()) if predio else ""

    if p:
        name = f"{folder_number}_{c}_{n}_{p}"
    else:
        name = f"{folder_number}_{c}_{n}"

    return re.sub(r"_+", "_", name)
