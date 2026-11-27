"""
Rótulos — reads the beneficiary out of a titling resolution.

The name lives in the first article of the RESUELVE section:

    ARTÍCULO PRIMERO: Adjudicar a la señora ANA LIGIA GUTIERREZ GUTIERREZ, identificada…
    ARTICULO PRIMERO: ADJUDICAR a A identificado (a) con… y a B identificado (a)…
    PRIMERO: CERRAR … en favor de A, identificado… y B, identificada…
    PRIMERO: CERRAR … en favor de MUNICIPIO DE EL TAMBO, identificado con Nit… predio rural denominado X.
    PRIMERO: CORREGIR la Resolución…           (correction: names nobody)
"""

import re
from typing import List, Optional

import pdfplumber

RESUELVE = re.compile(r"R\s*E\s*S\s*U\s*E\s*L\s*V\s*E")
PRIMERO = re.compile(r"(?:ART[ÍI]CULO\s*)?PRIMERO\s*[:.\-–]", re.I)
SEGUNDO = re.compile(r"(?:ART[ÍI]CULO\s*)?SEGUNDO\s*[:.\-–]", re.I)
# Running page header: "RESOLUCIÓN No.*2026…*Hoja N°16" + the quoted title of the resolution.
HEADER_LINE = re.compile(r"^\s*RESOLUCI[ÓO]N\s*N[oº°]?\.?.*Hoja\s*N", re.I)
GLUED = re.compile(r"[A-Za-zÁÉÍÓÚÑÜáéíóúñü]{28,}")
UPPER_TOKEN = re.compile(r"^[A-ZÁÉÍÓÚÑÜ][A-ZÁÉÍÓÚÑÜ.'\-]*$")
PRINCIPAL_VERBS = ("ADJUDICAR", "CERRAR", "DECLARAR", "TITULAR", "FORMALIZAR")
CORRECTION_VERBS = ("CORREGIR", "ACLARAR", "MODIFICAR", "REVOCAR", "ADICIONAR")
# Words that can precede the name and are written in capitals.
LEADING_NOISE = {"EL", "LA", "LOS", "LAS", "SEÑOR", "SEÑORA", "SEÑORES", "SR", "SRA", "A", "AL", "DEL", "DE", "Y", "E"}


def strip_headers(text: str) -> str:
    """Drop the page header that the PDF inserts in the middle of an article."""
    out: List[str] = []
    lines = text.splitlines()
    i = 0
    while i < len(lines):
        if HEADER_LINE.match(lines[i]):
            i += 1
            # the quoted title that follows: “Por medio de la cual … ”
            if i < len(lines) and re.match(r'^\s*["“”]?\s*Por', lines[i]):
                for _ in range(6):
                    line = lines[i]
                    i += 1
                    if re.search(r'["”]\s*$', line) or i >= len(lines):
                        break
            continue
        out.append(lines[i])
        i += 1
    return "\n".join(out)


def _first_article(text: str, start: int) -> Optional[str]:
    rest = text[start:]
    m = PRIMERO.search(rest)
    if not m or m.start() > 400:
        return None
    body = rest[m.end():]
    end = SEGUNDO.search(body)
    body = body[: end.start()] if end else body[:2500]
    return re.sub(r"\s+", " ", body).strip()


def _trailing_upper_run(chunk: str) -> str:
    """Last run of all-caps words in chunk: '… No. 76 de Timbío, Cauca y MARIA ACOSTA,' -> 'MARIA ACOSTA'."""
    tokens = chunk.strip(" ,;:").split()
    run: List[str] = []
    for tok in reversed(tokens):
        t = tok.strip(",;:“”\"()")
        if t and UPPER_TOKEN.match(t) and not t.isdigit():
            run.append(t)
        else:
            break
    run.reverse()
    while run and run[0].rstrip(".") in LEADING_NOISE:
        run.pop(0)
    return " ".join(run)


def _predio(article: str) -> str:
    m = re.search(r"denominad[oa]\s+", article, re.I)
    if not m:
        return ""
    words: List[str] = []
    for tok in article[m.end():].split():
        t = tok.strip(",;:“”\"«»<>=")
        if t and (UPPER_TOKEN.match(t.rstrip(".")) or t.isdigit()):
            words.append(t)
            if tok.endswith((",", "”", '"', "»")):
                break
        else:
            break
    return " ".join(words).rstrip(".").strip()


def _municipio_name(segment: str) -> Optional[str]:
    m = re.match(r"^(?:EL\s+)?MUNICIPIO\s+DE\s+(.+?)\s*(?:,|identificad|con\s+N[Ii][Tt]|$)", segment)
    if not m:
        return None
    name = re.sub(r"^EL\s+", "", m.group(1).strip())
    if m.group(1).strip().startswith("EL "):
        return f"MUNICIPIO DEL {name}"
    return f"MUNICIPIO DE {name}"


def parse_resuelve(text: str) -> Optional[dict]:
    """
    Parse the first article after the last RESUELVE that has one.
    Returns None when the text holds no RESUELVE article.
    """
    text = strip_headers(text)
    for m in reversed(list(RESUELVE.finditer(text))):
        article = _first_article(text, m.end())
        if article:
            return _parse_article(article)
    return None


def _parse_article(article: str) -> dict:
    verb = re.match(r"\s*([A-ZÁÉÍÓÚÑa-záéíóúñ]+)", article)
    verb = (verb.group(1) if verb else "").upper()
    result = {"kind": "principal", "tipo": "persona", "titulares": [], "municipio": "", "predio": "", "glued": bool(GLUED.search(article))}
    if verb in CORRECTION_VERBS:
        result["kind"] = "correccion"
        return result

    # Where the beneficiaries start
    intro = re.search(
        r"(?:en\s+favor\s+del?|a\s+favor\s+del?|adjudicar\s+al?|adjudicar\s+a\s+los)\s+"
        r"(?:(?:la|el|él|los)\s+)?(?:(?:señora|señor|señores)\s+)?",
        article,
        re.I,
    )
    if not intro and verb not in PRINCIPAL_VERBS:
        return result
    segment = article[intro.end():] if intro else article

    muni = _municipio_name(segment)
    if muni:
        result.update(tipo="municipio", municipio=muni, predio=_predio(segment))
        return result

    # One name before each "identificado/a", up to where the property is described.
    stop = re.search(r"\b(?:el\s+predio|a\s+quien(?:es)?|en\s+relaci[óo]n|con\s+relaci[óo]n|cuya)\b", segment, re.I)
    scope = segment[: stop.start()] if stop else segment
    names: List[str] = []
    prev = 0
    for idm in re.finditer(r"identificad", scope, re.I):
        name = _trailing_upper_run(scope[prev: idm.start()])
        if name and name not in names:
            names.append(name)
        prev = idm.end()
    result["titulares"] = names
    return result


def read_resolution(path: str) -> Optional[dict]:
    """
    Read a PDF and parse its RESUELVE. Pages are read from the end, where the
    RESUELVE usually is. Pages whose words come out glued are read again with
    a tighter character tolerance.
    """
    try:
        with pdfplumber.open(path) as pdf:
            pages = pdf.pages
            texts = {}

            def page_text(i: int, tight: bool = False) -> str:
                key = (i, tight)
                if key not in texts:
                    texts[key] = (pages[i].extract_text(x_tolerance=1) if tight else pages[i].extract_text()) or ""
                return texts[key]

            for i in range(len(pages) - 1, -1, -1):
                if not RESUELVE.search(page_text(i)):
                    continue
                span = range(i, min(i + 2, len(pages)))  # the article may run onto the next page
                parsed = parse_resuelve("\n".join(page_text(j) for j in span))
                if parsed and parsed["glued"]:
                    parsed = parse_resuelve("\n".join(page_text(j, True) for j in span)) or parsed
                if parsed:
                    return parsed
    except Exception as exc:  # damaged / encrypted PDF: the caller reports it as unreadable
        print(f"[rotulos] no se pudo leer {path}: {exc}")
    return None
