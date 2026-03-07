import re
from typing import List

CONTEXT_LINES = 2

def strip_block_and_line_comments(lines: List[str]) -> List[str]:
    """
    Supprime // et /* ... */ tout en conservant la structure ligne par ligne.
    Heuristique simple : ne gère pas les séquences '//' ou '/*' dans des chaînes C.
    """
    out = []
    in_block = False
    for ln in lines:
        i = 0
        res = []
        while i < len(ln):
            if not in_block and i + 1 < len(ln) and ln[i] == '/' and ln[i+1] == '*':
                in_block = True
                i += 2
                continue

            if in_block:
                if i + 1 < len(ln) and ln[i] == '*' and ln[i+1] == '/':
                    in_block = False
                    i += 2
                else:
                    i += 1
                continue

            if i + 1 < len(ln) and ln[i] == '/' and ln[i+1] == '/':
                break

            res.append(ln[i])
            i += 1

        out.append(''.join(res))
    return out

def normalize_code_for_diff(lines: List[str]) -> List[str]:
    """
    Version "diff" : sans commentaires, espaces compressés, lignes vides supprimées.
    On conserve '\n' pour difflib.
    """
    no_comments = strip_block_and_line_comments(lines)
    normalized = []
    for ln in no_comments:
        ln = ln.replace('\t', ' ')
        ln = ln.strip()
        ln = re.sub(r'\s+', ' ', ln)
        if ln:
            normalized.append(ln + "\n")
    return normalized

def remove_comments_only(lines: List[str]) -> List[str]:
    return strip_block_and_line_comments(lines)