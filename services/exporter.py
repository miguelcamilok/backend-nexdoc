"""
Exporter — appends new rows to existing Checklist Excel.
Does NOT overwrite; reads existing file and adds at the bottom.
"""

from typing import List, Dict
from utils.excel_utils import append_rows_styled

COLUMNS = [
    "N. CARPETA",
    "NOMBREPARTICIPANTE",
    "CEDULA",
    "PREDIO",
    "CARPETA POR PARTICIPANTE",
    "RUTA JURIDICA",
    "FORMULARIO DE INSCRIPCION",
    "FORMULARIO QUE APRUEBA LA INSCRIPCION",
    "CEDULA",
    "DOCUMENTOS APORTADOS POR EL PARTICIPANTES",
    "INFORME TECNICO JURIDICO",
    "CONSULTA VUR CERTIFICADO DE TRADICION",
    "FOTO IDENTIFICACION",
    "R1 Y R2",
    "FISO Y SOPORTES",
]

CHECKLIST_REQUIRED_FIELDS = [
    "RUTA JURIDICA",
    "FORMULARIO DE INSCRIPCION",
    "FORMULARIO QUE APRUEBA LA INSCRIPCION", 
    "CEDULA (DOCUMENTO)",
    "DOCUMENTOS APORTADOS POR EL PARTICIPANTES",
    "INFORME TECNICO JURIDICO",
    "CONSULTA VUR CERTIFICADO DE TRADICION",
    "FOTO IDENTIFICACION",
    "R1 Y R2",
    "FISO Y SOPORTES",
]


def append_checklist(
    existing_path: str,
    new_rows: List[Dict],
    output_path: str,
    sheet_name: str = None
):
    """
    Open existing checklist, append new_rows at the bottom, save to output_path.
    """
    append_rows_styled(
        existing_path, 
        new_rows, 
        output_path,
        empty_fields=CHECKLIST_REQUIRED_FIELDS,
        sheet_name=sheet_name
    )
