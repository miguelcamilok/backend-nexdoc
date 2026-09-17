"""
Folder Renamer — builds standardized folder names.
Format: {N_CARPETA}_{CEDULA}_{PRIMER NOMBRE PRIMER APELLIDO}_{PREDIO}, all uppercase.
"""

import re
from utils.text import clean_for_filename, normalize


# Connectors that belong to the next word of a name ("DE LA CRUZ", "DEL CARMEN").
PARTICLES = {"DE", "DEL", "LA", "LAS", "LOS", "SAN", "Y"}

# Common given names. Only used to break the tie in three-word names:
# "YOLANDA PATRICIA ZUÑIGA" (nombre nombre apellido) versus
# "EVER GUACA CHILITO" (nombre apellido apellido).
GIVEN_NAMES = {
    "ADRIANA", "ALBERTO", "ALEJANDRA", "ALEJANDRO", "ALEXANDER", "ALEXANDRA",
    "ALFONSO", "ALIRIO", "ALVEIRO", "AMPARO", "ANA", "ANDREA", "ANDRES",
    "ANGEL", "ANGELICA", "ANTONIO", "ARLEY", "ARMANDO", "ARTURO", "AURA",
    "BAUTISTA", "BEATRIZ", "CAMILO", "CARLOS", "CARMEN", "CAROLINA",
    "CATALINA", "CECILIA", "CESAR", "CLARA", "CLAUDIA", "CLEOTILDE",
    "CONSUELO", "CRISTINA", "DANIEL", "DANIELA", "DARIO", "DAVID", "DEJESUS",
    "DEL CARMEN", "DE JESUS", "DEL SOCORRO", "DEL PILAR", "DEL ROSARIO",
    "DIANA", "DIEGO", "DOLY", "EDUARDO", "ELENA", "ELIANA", "ELISA", "EMILIO",
    "ENRIQUE", "ERALDO", "ESPERANZA", "ESTELA", "ESTHER", "EUGENIA",
    "FABIAN", "FABIO", "FANNY", "FELIPE", "FELIX", "FERNANDA", "FERNANDO",
    "FRANCISCO", "FREDY", "FREDDY", "GABRIEL", "GERARDO", "GLORIA",
    "GUILLERMO", "HELENA", "HERNAN", "HERNANDO", "HUMBERTO", "INES",
    "ISABEL", "IVAN", "JAVIER", "JESUS", "JOHANA", "JOHANNA", "JORGE", "JOSE",
    "JUAN", "JULIA", "JULIAN", "JULIO", "LEIDY", "LILIANA", "LORENA", "LUCIA",
    "LUIS", "LUZ", "MANUEL", "MARCELA", "MARIA", "MARINA", "MARLENE",
    "MARTHA", "MAURICIO", "MERCEDES", "MIGUEL", "MILENA", "MIREYA", "NELSON",
    "NOELIA", "NUBIA", "OLIVER", "OMAR", "OSCAR", "OVIDIO", "PATRICIA",
    "PAOLA", "PAULA", "PEDRO", "PILAR", "RAFAEL", "RAMIRO", "RAMON", "RAUL",
    "RICARDO", "ROBERTO", "ROCIO", "RODRIGO", "ROSA", "ROSARIO", "RUBEN",
    "SANDRA", "SEBASTIAN", "SERAFIN", "SOCORRO", "SOFIA", "STELLA",
    "TERESA", "VICTOR", "VIVIANA", "YANETH", "YOLANDA", "YULIANA",
}


def _name_tokens(nombre: str):
    """Uppercase words of a name, with particles glued to the next word."""
    words = str(nombre or "").upper().split()
    tokens, pending = [], []
    for w in words:
        if w in PARTICLES:
            pending.append(w)
            continue
        tokens.append(" ".join(pending + [w]))
        pending = []
    if pending:
        tokens.append(" ".join(pending))
    return tokens


def _is_given_name(token: str) -> bool:
    return normalize(token).upper() in GIVEN_NAMES


def short_name(nombre: str) -> str:
    """
    Primer nombre + primer apellido.

        "ARBEY BOLAÑOS ARAQUE"          -> "ARBEY BOLAÑOS"
        "Jesus Ovidio Guaca Muñoz"      -> "JESUS GUACA"
        "YOLANDA PATRICIA ZUÑIGA"       -> "YOLANDA ZUÑIGA"
        "ANA ROSA MONTENEGRO DE OROZCO" -> "ANA MONTENEGRO"
    """
    raw = str(nombre or "")
    tokens = _name_tokens(raw)
    if len(tokens) <= 2:
        return " ".join(tokens)
    if len(tokens) >= 4:
        return f"{tokens[0]} {tokens[2]}"

    # Three words: nombre-apellido-apellido or nombre-nombre-apellido.
    # A double blank after the first word marks a missing second given name
    # in the Base Principal: "Gerson  Anacona Espinosa".
    if re.match(r"^\S+\s{2,}\S", raw.strip()):
        return f"{tokens[0]} {tokens[1]}"
    if _is_given_name(tokens[1]):
        return f"{tokens[0]} {tokens[2]}"
    return f"{tokens[0]} {tokens[1]}"


def build_folder_name(
    folder_number: int,
    cedula: str,
    nombre: str,
    predio: str,
) -> str:
    """
    Build: {N}_{CEDULA}_{PRIMER NOMBRE PRIMER APELLIDO}_{PREDIO}
    Example: 292_1059360915_OLGA MUÑOZ_EL JARDIN
    """
    c = clean_for_filename(str(cedula).strip()).upper()
    n = clean_for_filename(short_name(nombre)).upper()
    p = clean_for_filename(predio.strip().upper()) if predio else ""

    if p:
        name = f"{folder_number}_{c}_{n}_{p}"
    else:
        name = f"{folder_number}_{c}_{n}"

    return re.sub(r"_+", "_", name).upper()
