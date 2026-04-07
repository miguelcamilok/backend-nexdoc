"""
Inventory Builder — appends new rows to existing Inventario Excel.
Does NOT overwrite; reads existing file and adds at the bottom.
"""

from typing import List, Dict
from utils.excel_utils import append_rows_styled


COLUMNS = [
    "ITEM",
    "SERIE - SUBSERIE - EXPEDIENTE",
    "CEDULA",
    "CARPETA",
    "PREDIO",
    "FOLIO DE MATRICULA",
    "No. CARPETA",
    "No. CAJA",
]


def append_inventory(
    existing_path: str,
    new_rows: List[Dict],
    output_path: str,
):
    """
    Open existing inventario, append new_rows at the bottom, save to output_path.
    """
    append_rows_styled(existing_path, new_rows, output_path, empty_fields=[])
