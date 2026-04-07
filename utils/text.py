"""
Text normalization utilities.
All comparisons go through normalize() to handle accents, case, whitespace.
"""

import re
import unicodedata


def normalize(text: str) -> str:
    """Lowercase, remove accents, collapse whitespace."""
    if not text:
        return ""
    text = str(text).lower().strip()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(c for c in text if not unicodedata.combining(c))
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def clean_for_filename(text: str) -> str:
    """Remove characters not allowed in Windows/Linux filenames."""
    if not text:
        return ""
    text = re.sub(r'[<>:"/\\|?*]', "", str(text))
    text = re.sub(r"\s+", " ", text)
    return text.strip()
