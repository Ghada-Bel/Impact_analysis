import os
from typing import Dict, List, Set

C_EXTENSIONS = {".c", ".h", ".hpp", ".hh"}

def list_files(root: str) -> Set[str]:
    files = []
    for dirpath, _, filenames in os.walk(root):
        for fn in filenames:
            _, ext = os.path.splitext(fn)
            if ext.lower() in C_EXTENSIONS:
                rel = os.path.relpath(os.path.join(dirpath, fn), root)
                files.append(rel.replace("\\", "/"))
    return set(files)

def read_file(base: str, relpath: str) -> List[str]:
    full = os.path.join(base, relpath)
    try:
        with open(full, "r", encoding="utf-8", errors="ignore") as f:
            return f.readlines()
    except FileNotFoundError:
        return []
    except Exception as e:
        print(f"[WARN] Lecture impossible: {full} ({e})")
        return []

def read_all_files(base: str, relpaths: Set[str]) -> Dict[str, List[str]]:
    """Cache read: one disk pass."""
    return {rel: read_file(base, rel) for rel in relpaths}