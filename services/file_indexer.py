"""
File Indexer — scans extracted ZIP for folders and files.
"""

import os
from typing import List


def index_folders(root_path: str) -> List[str]:
    """Return absolute paths of top-level directories inside root_path."""
    folders = []
    try:
        for name in os.listdir(root_path):
            full = os.path.join(root_path, name)
            if os.path.isdir(full) and not name.startswith(".") and name != "__MACOSX":
                folders.append(full)
    except OSError:
        pass
    return folders


def index_all_files(root_path: str) -> List[str]:
    """Recursively list all file paths under root_path."""
    files = []
    for dirpath, _, filenames in os.walk(root_path):
        for fname in filenames:
            if fname.startswith("."):
                continue
            files.append(os.path.join(dirpath, fname))
    return files
