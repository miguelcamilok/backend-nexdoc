import os

def win_safe_path(p: str) -> str:
    """Prepends \\\\?\\ to absolute paths on Windows for very long paths."""
    if os.name == 'nt' and p and not p.startswith("\\\\?\\"):
        # We only apply it if it's an absolute path or we make it absolute
        ap = os.path.abspath(p)
        if len(ap) > 240:
            return "\\\\?\\" + ap
    return p
