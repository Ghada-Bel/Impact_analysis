import re
import collections
from typing import Dict, List, Tuple, Optional

from docx import Document
from docx.text.paragraph import Paragraph

from .logging_setup import logger
from .models import VarEntry, GlobalVar, HLR, extract_ids, normalize_dashes
from .docx_iter import iter_block_items, para_style_name, style_is, table_to_matrix
from dataclasses import dataclass
from .models import ParserProfile , ParseResult 
from pathlib import Path



# ==================== Configuration ======================

DEFAULT_PROFILE = ParserProfile.default()

def load_profile(profile_path: str | None = None) -> ParserProfile:
    """
    Load parsing profile from JSON. Falls back to DEFAULT_PROFILE if:
    - profile_path is None and default.json doesn't exist
    - JSON cannot be loaded / invalid
    """
    try:
        if profile_path:
            return ParserProfile.load_json(profile_path)

        # default location: ../profiles/default.json (relative to this file)
        base_dir = Path(__file__).resolve().parent.parent  # srd_diff_tool/
        default_path = base_dir / "profiles" / "default.json"
        if default_path.is_file():
            return ParserProfile.load_json(str(default_path))

    except Exception as e:
        logger.warning("Failed to load profile JSON, falling back to defaults. Error: %s", e)

    return DEFAULT_PROFILE


def normalize_ws(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip())

def strip_non_alnum_spaces(s: str) -> str:
    if s is None:
        return ""
    s = s.replace('\xa0', ' ').replace('’', "'")
    s = normalize_dashes(s)
    s = re.sub(r"[^A-Za-z0-9_]+", " ", s)
    return normalize_ws(s).lower()

def contains_any(normalized_text: str, tokens: set) -> bool:
    return any(t in normalized_text for t in tokens)

# ===================== RBE Data parsing =====================

RBE_KEYS = {
    "type":       [r"Type"],
    "range":      [r"Range"],
    "unit":       [r"Unit"],
    "default":    [r"(?:Default\s+Init\.?\s+Value|Default)"],
    "accuracy":   [r"Accuracy"],
    "delay":      [r"Delay"],
    "constant":   [r"Constant"],
    "spare":      [r"Spare"],
    "dimension":  [r"Dimension"],
    "ext_range":  [r"(?:Ext\.?\s*Range|External\s*Range)"],
}

def make_flexible_pattern(key_variant: str) -> re.Pattern:
    pat = rf'^\s*(?:{key_variant})\s*(?::\s*(.+?)|\s+(.+?)\s*:|:(.+?))\s*$'
    return re.compile(pat, re.IGNORECASE)

FLEX_PATS: Dict[str, List[re.Pattern]] = {
    key: [make_flexible_pattern(v) for v in variants] for key, variants in RBE_KEYS.items()
}

def parse_rbe_cell(rbe_text: str) -> Dict[str, str]:
    values = {k: "" for k in RBE_KEYS.keys()}
    blob = normalize_dashes((rbe_text or "")).replace("’", "'")
    for raw in blob.splitlines():
        line = normalize_ws(raw)
        if not line:
            continue
        for key, pats in FLEX_PATS.items():
            for pat in pats:
                m = pat.match(line)
                if m:
                    val = (m.group(1) or m.group(2) or m.group(3) or "").strip()
                    values[key] = val
                    break
            else:
                continue
            break
    for bkey in ("constant", "spare"):
        v = values.get(bkey, "")
        lv = v.lower()
        if lv in ("true", "false"):
            values[bkey] = "true" if lv == "true" else "false"
    return values

# ===================== Table parsing =====================

def strip_headers(headers: List[str]) -> List[str]:
    return [strip_non_alnum_spaces(h) for h in headers]

def map_header_indices(header_row: List[str], profile: ParserProfile) -> Dict[str, int]:
    indices = {}
    norm_headers = strip_headers(header_row)
    for idx, norm in enumerate(norm_headers):
        for key, variants in profile.header_keys.items():
            if key in indices:
                continue
            if any(v in norm for v in variants):
                indices[key] = idx
    if not indices and len(header_row) == 3:
        indices = {"name": 0, "rbe": 1, "desc": 2}
    elif "name" not in indices and header_row:
        indices["name"] = 0
    return indices


def parse_variables_horizontal(mat: List[List[str]], profile: ParserProfile) -> List[VarEntry]:
    if not mat:
        return []
    header = mat[0]
    idx = map_header_indices(header, profile)
    out: List[VarEntry] = []
    for row in mat[1:]:
        cells = [normalize_ws(c) for c in row]
        if not any(c for c in cells):
            continue
        name = ""
        name_col = idx.get("name", 0)
        if name_col is not None and name_col < len(row):
            name = (row[name_col] or "").strip()
        if not name:
            for c in row:
                if (c or "").strip():
                    name = c.strip()
                    break
        if not name:
            logger.warning("[I/O] Name empty in horizontal row: %s", row)
            continue

        rbe_col = idx.get("rbe", 1)
        desc_col = idx.get("desc", 2)
        rbe_text = row[rbe_col] if (rbe_col is not None and rbe_col < len(row)) else ""
        desc = row[desc_col] if (desc_col is not None and desc_col < len(row)) else ""

        rbe_vals = parse_rbe_cell(rbe_text)

        out.append(VarEntry(
            name=name.strip(),
            type=rbe_vals.get("type", ""),
            unit=rbe_vals.get("unit", ""),
            range=rbe_vals.get("range", ""),
            ext_range=rbe_vals.get("ext_range", ""),
            default=rbe_vals.get("default", ""),
            accuracy=rbe_vals.get("accuracy", ""),
            delay=rbe_vals.get("delay", ""),
            constant=rbe_vals.get("constant", ""),
            spare=rbe_vals.get("spare", ""),
            dimension=rbe_vals.get("dimension", ""),
            desc=(desc or "").strip()
        ))
    return out

def parse_variables_auto(mat: List[List[str]], profile: ParserProfile) -> Tuple[str, List[VarEntry]]:
    layout = "unknown"
    vars_list: List[VarEntry] = []
    max_cols = max((len(r) for r in mat), default=0)
    header_norm = strip_headers(mat[0]) if mat else []

    if max_cols == 3:
        layout = "horizontal"
        logger.info("[I/O] Forcing HORIZONTAL (3 cols). Header raw=%s", mat[0])
        vars_list = parse_variables_horizontal(mat, profile)
        return layout, vars_list

    has_data_name = any("data name" in h or h == "name" for h in header_norm)
    has_rbe       = any("rbe" in h for h in header_norm)
    has_desc      = any("desc" in h or "description" in h for h in header_norm)
    if has_data_name and (has_rbe or has_desc):
        layout = "horizontal"
        logger.info("[I/O] Header suggests HORIZONTAL. Header raw=%s", mat[0])
        vars_list = parse_variables_horizontal(mat, profile)
        return layout, vars_list

    layout = "horizontal"
    vars_list = parse_variables_horizontal(mat, profile)
    if vars_list:
        logger.info("[I/O] Parsed HORIZONTAL with weak header. Count=%d", len(vars_list))
        return layout, vars_list

    layout = "kv"
    logger.info("[I/O] Falling back to KV. Header raw=%s", mat[0])
    vars_list = parse_variables_horizontal(mat, profile)  # keep your behavior unchanged
    return layout, vars_list

# ======================= Parsing doc =====================



class SpecParser:
    def __init__(self, profile: ParserProfile = DEFAULT_PROFILE, logger_obj=logger):
        self.profile = profile
        self.logger = logger_obj

        # state variables (same as in parse_spec)
        self.hlrs: Dict[str, HLR] = {}
        self.current_base: Optional[str] = None
        self.current_section: Optional[str] = None
        self.recent_paras = collections.deque(maxlen=10)
        self.current_module: Optional[str] = None

        self.global_inputs: List[GlobalVar] = []
        self.global_outputs: List[GlobalVar] = []

        self.warnings: List[str] = []

    def parse(self, docx_path: str) -> ParseResult:
        doc = Document(docx_path)

        for block in iter_block_items(doc):
            if isinstance(block, Paragraph):
                self._handle_paragraph(block)
            else:
                self._handle_table(block)

        # final normalization
        for h in self.hlrs.values():
            if not h.text_norm:
                h.text_norm = normalize_ws(h.text_raw)

        return ParseResult(
            hlrs=self.hlrs,
            global_inputs=self.global_inputs,
            global_outputs=self.global_outputs,
            warnings=self.warnings,
        )

    def _handle_paragraph(self, block: Paragraph) -> None:
        txt = block.text or ""
        st = para_style_name(block)

        norm_txt = strip_non_alnum_spaces(txt)
        self.recent_paras.append(norm_txt)

        # module heading
        if (st or "").lower() in self.profile.heading_styles:
            self.current_module = normalize_ws(txt)
            self.current_section = None

        # HLR start
        if style_is(st, self.profile.hlr_start_styles):
            ids = extract_ids(txt)
            if ids:
                base_id, src_id = ids
                if base_id not in self.hlrs:
                    self.hlrs[base_id] = HLR(id=base_id, src_id=src_id)
                self.current_base = base_id
                self.current_section = None
                self.logger.info("[HLR] Start: %s | raw=%r", base_id, txt)
                return

        # HLR end
        if self.current_base and style_is(st, self.profile.hlr_end_styles) and txt.strip().startswith("[END_"):
            h = self.hlrs[self.current_base]
            h.text_norm = normalize_ws(h.text_raw)
            self.logger.info("[HLR] End: %s", self.current_base)
            self.current_base = None
            self.current_section = None
            return

        # detect I/O sections
        if contains_any(norm_txt, self.profile.io_tokens_input):
            self.current_section = "input"
            self.logger.info("[I/O] Section set to INPUT by para: %r (module=%r)", txt, self.current_module)
            return

        if contains_any(norm_txt, self.profile.io_tokens_output):
            self.current_section = "output"
            self.logger.info("[I/O] Section set to OUTPUT by para: %r (module=%r)", txt, self.current_module)
            return

        # free text inside HLR
        if self.current_base:
            if style_is(st, self.profile.trace_styles):
                return
            if txt.strip().startswith("[JUS."):
                return
            self.hlrs[self.current_base].text_raw += (txt + "\n")

    def _handle_table(self, block) -> None:
        mat = table_to_matrix(block)
        if not mat or not mat[0]:
            self.logger.warning("[I/O] Empty/invalid table; module=%r, HLR=%r", self.current_module, self.current_base)
            self.warnings.append(f"Empty/invalid table (module={self.current_module}, hlr={self.current_base})")
            return

        layout, vars_list = parse_variables_auto(mat, self.profile)  # we’ll modify parse_variables_auto signature
        self.logger.info(
            "[I/O] Table parsed layout=%s; count=%d; module=%r, section=%r, HLR=%r",
            layout, len(vars_list), self.current_module, self.current_section, self.current_base
        )

        if not vars_list:
            return

        if self.current_section in ("input", "output"):
            self._attach_vars(vars_list, self.current_section)
        else:
            inferred = self._infer_section_from_recent()
            if inferred:
                self._attach_vars(vars_list, inferred)
                self.logger.info("[I/O] Inferred %s; module=%r, HLR=%r", inferred.upper(), self.current_module, self.current_base)
            else:
                # keep current behavior: default output
                self._attach_vars(vars_list, "output")
                self.logger.warning("[I/O] Default OUTPUT used (section unknown); module=%r, HLR=%r", self.current_module, self.current_base)
                self.warnings.append(f"Default OUTPUT used (section unknown) module={self.current_module}, hlr={self.current_base}")

    def _infer_section_from_recent(self) -> Optional[str]:
        for p in reversed(self.recent_paras):
            if contains_any(p, self.profile.io_tokens_input):
                return "input"
            if contains_any(p, self.profile.io_tokens_output):
                return "output"
        return None

    def _attach_vars(self, vars_list: List[VarEntry], section: str) -> None:
        if self.current_base:
            if section == "input":
                self.hlrs[self.current_base].inputs.extend(vars_list)
            else:
                self.hlrs[self.current_base].outputs.extend(vars_list)
            return

        mod = self.current_module or "UNSPECIFIED_MODULE"
        if section == "input":
            self.global_inputs.extend([GlobalVar(module=mod, **vars(v)) for v in vars_list])
        else:
            self.global_outputs.extend([GlobalVar(module=mod, **vars(v)) for v in vars_list])


def parse_spec(
    docx_path: str,
    profile: ParserProfile | None = None,
    logger_obj=logger,
) -> Tuple[Dict[str, HLR], List[GlobalVar], List[GlobalVar]]:
    """
    Backward-compatible wrapper:
    - GUI can call parse_spec(path)
    - CLI/tests can call parse_spec(path, profile=some_profile)

    Returns the legacy tuple (hlrs, global_inputs, global_outputs).
    """
    if profile is None:
        profile = load_profile(None)

    parser = SpecParser(profile=profile, logger_obj=logger_obj)
    result = parser.parse(docx_path)
    return result.hlrs, result.global_inputs, result.global_outputs