import difflib
from typing import Callable, Dict, List

from .normalize import CONTEXT_LINES

def unified_diff(old_lines: List[str], new_lines: List[str]) -> List[str]:
    return list(difflib.unified_diff(
        old_lines, new_lines,
        fromfile="old", tofile="new", n=3, lineterm=""
    ))

def line_counts_from_unified(diff_lines: List[str]) -> Dict[str, int]:
    added = sum(1 for l in diff_lines if l.startswith("+") and not l.startswith("+++"))
    removed = sum(1 for l in diff_lines if l.startswith("-") and not l.startswith("---"))
    return {"added": added, "removed": removed}

def build_change_blocks_filtered(
    old_lines: List[str],
    new_lines: List[str],
    file_rel: str,
    normalize_fn: Callable[[List[str]], List[str]],
) -> List[Dict[str, str]]:
    sm = difflib.SequenceMatcher(None, old_lines, new_lines)
    blocks = []
    tag_map = {"replace": "REMPLACÉ", "insert": "AJOUT", "delete": "SUPPRESSION"}

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue

        old_seg = old_lines[i1:i2]
        new_seg = new_lines[j1:j2]

        if normalize_fn(old_seg) == normalize_fn(new_seg):
            continue

        old_start = max(0, i1 - CONTEXT_LINES)
        old_end   = min(len(old_lines), i2 + CONTEXT_LINES)
        new_start = max(0, j1 - CONTEXT_LINES)
        new_end   = min(len(new_lines), j2 + CONTEXT_LINES)

        old_excerpt = "".join(old_lines[old_start:old_end]).rstrip("\n")
        new_excerpt = "".join(new_lines[new_start:new_end]).rstrip("\n")

        old_range = f"{i1+1}-{i2}" if i1 != i2 else (f"{i1}" if i1 != 0 else "")
        new_range = f"{j1+1}-{j2}" if j1 != j2 else (f"{j1}" if j1 != 0 else "")

        blocks.append({
            "Fichier": file_rel,
            "Type de changement": tag_map.get(tag, tag),
            "OLD lignes": old_range,
            "NEW lignes": new_range,
            "Extrait OLD (avant)": old_excerpt,
            "Extrait NEW (après)": new_excerpt
        })
    return blocks