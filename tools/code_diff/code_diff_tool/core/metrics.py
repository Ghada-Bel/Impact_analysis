import difflib
from typing import Dict, List, Optional

from .diffing import unified_diff, line_counts_from_unified
from .normalize import normalize_code_for_diff

def kpi_lines_raw(old_lines: Optional[List[str]], new_lines: Optional[List[str]]) -> Dict[str, int]:
    old_cmp = list(old_lines or [])
    new_cmp = list(new_lines or [])

    originals_old = len(old_cmp)
    originals_new = len(new_cmp)

    sm = difflib.SequenceMatcher(None, old_cmp, new_cmp)
    added = deleted = modified = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "insert":
            added += (j2 - j1)
        elif tag == "delete":
            deleted += (i2 - i1)
        elif tag == "replace":
            modified += max((i2 - i1), (j2 - j1))

    return {
        "RAW originals OLD": originals_old,
        "RAW originals NEW": originals_new,
        "RAW added": added,
        "RAW modified": modified,
        "RAW deleted": deleted,
        "RAW total": added + deleted + modified,
    }

def kpi_lines_normalized(old_lines: Optional[List[str]], new_lines: Optional[List[str]]) -> Dict[str, int]:
    old_norm = normalize_code_for_diff(old_lines or [])
    new_norm = normalize_code_for_diff(new_lines or [])

    diff = unified_diff(old_norm, new_norm)
    counts = line_counts_from_unified(diff)

    return {
        "NORM originals OLD": len(old_norm),
        "NORM originals NEW": len(new_norm),
        "NORM added": counts["added"],
        "NORM removed": counts["removed"],
        "NORM total": counts["added"] + counts["removed"],
    }