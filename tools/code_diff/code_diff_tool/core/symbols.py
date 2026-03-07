import re
from typing import Dict, List, Set

FUNC_RE = re.compile(r"""
    ^\s*
    (?:[A-Za-z_]\w*[\s\*]+)*
    ([A-Za-z_]\w*)
    \s*\(
    [^;]*\)
    \s*(?:\{\s*$)
""", re.VERBOSE)

DEFINE_RE = re.compile(r"^\s*#\s*define\s+([A-Za-z_]\w*)")

GLOBAL_VAR_RE = re.compile(r"""
    ^\s*
    (?:
        static\s+|
        extern\s+|
        const\s+|
        volatile\s+|
        register\s+|
        unsigned\s+|
        signed\s+|
        long\s+|
        short\s+
    )*
    (?:[A-Za-z_]\w*(?:\s*\*)*)
    \s+
    ([A-Za-z_]\w*)
    \s*
    (?:=\s*[^;]+)?
    \s*;
    \s*$
""", re.VERBOSE)

STRUCT_RE = re.compile(r"^\s*(?:typedef\s+)?struct\s+([A-Za-z_]\w*)")
ENUM_RE = re.compile(r"^\s*(?:typedef\s+)?enum\s+([A-Za-z_]\w*)")

# Keywords / literals that must never be reported as symbol names
INVALID_SYMBOL_NAMES = {
    "true",
    "false",
    "NULL",
}

CONTROL_KEYWORDS = {
    "if", "else", "for", "while", "switch", "return", "case", "break", "continue"
}


def _count_braces_outside_strings(line: str) -> int:
    """
    Counts net brace change on a line, ignoring braces inside string/char literals.
    Returns: opens - closes
    """
    in_string = False
    in_char = False
    escaped = False
    delta = 0

    for ch in line:
        if escaped:
            escaped = False
            continue

        if ch == "\\":
            escaped = True
            continue

        if not in_char and ch == '"':
            in_string = not in_string
            continue

        if not in_string and ch == "'":
            in_char = not in_char
            continue

        if in_string or in_char:
            continue

        if ch == "{":
            delta += 1
        elif ch == "}":
            delta -= 1

    return delta


def _is_possible_global_candidate(line: str) -> bool:
    """
    Quick filters before GLOBAL_VAR_RE:
    - must end with ';'
    - must not be preprocessor
    - must not be typedef / enum / struct / union lines
    - must not contain '(' because then it's likely a function prototype or call
    """
    s = line.strip()
    if not s:
        return False

    if s.startswith("#"):
        return False

    if not s.endswith(";"):
        return False

    if "(" in s or ")" in s:
        return False

    lowered = s.lower()
    if lowered.startswith("typedef "):
        return False
    if lowered.startswith("struct "):
        return False
    if lowered.startswith("enum "):
        return False
    if lowered.startswith("union "):
        return False

    first_word = s.split()[0] if s.split() else ""
    if first_word in CONTROL_KEYWORDS:
        return False

    return True


def extract_symbols(lines: List[str]) -> Dict[str, Set[str]]:
    funcs: Set[str] = set()
    defines: Set[str] = set()
    globals_: Set[str] = set()
    types_struct: Set[str] = set()
    types_enum: Set[str] = set()

    brace_depth = 0

    for ln in lines:
        s = ln.strip()
        if not s:
            brace_delta = _count_braces_outside_strings(ln)
            brace_depth = max(0, brace_depth + brace_delta)
            continue

        # ---- Detect file-scope symbols BEFORE updating brace depth ----
        # This lets us still catch lines like:
        # static int16_t clamp_cmd(...) {
        # at brace_depth == 0
        if brace_depth == 0:
            m = DEFINE_RE.match(ln)
            if m:
                name = m.group(1)
                if name not in INVALID_SYMBOL_NAMES:
                    defines.add(name)

            m = FUNC_RE.match(ln)
            if m:
                name = m.group(1)
                if name not in INVALID_SYMBOL_NAMES:
                    funcs.add(name)

            m = STRUCT_RE.match(ln)
            if m and m.group(1):
                name = m.group(1)
                if name not in INVALID_SYMBOL_NAMES:
                    types_struct.add(name)

            m = ENUM_RE.match(ln)
            if m and m.group(1):
                name = m.group(1)
                if name not in INVALID_SYMBOL_NAMES:
                    types_enum.add(name)

            if _is_possible_global_candidate(ln):
                m = GLOBAL_VAR_RE.match(ln)
                if m:
                    name = m.group(1)
                    if name not in INVALID_SYMBOL_NAMES:
                        globals_.add(name)

        # ---- Update scope AFTER detection ----
        brace_delta = _count_braces_outside_strings(ln)
        brace_depth = max(0, brace_depth + brace_delta)

    return {
        "functions": funcs,
        "defines": defines,
        "globals": globals_,
        "structs": types_struct,
        "enums": types_enum,
    }