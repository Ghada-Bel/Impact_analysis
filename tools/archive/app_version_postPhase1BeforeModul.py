
#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os, re, shutil, tempfile, subprocess, platform, time, traceback, collections
from dataclasses import dataclass, field
from typing import List, Dict, Tuple, Optional

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pandas as pd
from docx import Document
import difflib
from pathlib import Path
import logging
logger = logging.getLogger("srd_diff")



# =========================================================
# ==================== Configuration ======================
# =========================================================

HLR_START_STYLES = {"exi_id"}
HLR_END_STYLES   = {"exi_balise_fin"}
TRACE_STYLES     = {"exi_trace"}
HEADING_STYLES   = {"heading 3", "heading 4", "titre 3", "titre 4", "exi_section_title"}

# Tokens I/O après normalisation agressive
IO_TOKENS_INPUT  = {"input data", "input", "inputs", "donnees d entree", "donnees entree", "donnees dentree"}
IO_TOKENS_OUTPUT = {"output data", "output", "outputs", "donnees de sortie", "donnees sortie"}

HEADER_KEYS = {
    "name": ["data name", "name", "variable", "signal", "param", "champ", "identifier", "id", "signal name", "nom"],
    "rbe":  ["rbe data", "rbe", "rbe datas", "rbe info"],
    "desc": ["desc", "description", "comment", "remarks", "note", "notes"],
}

MAX_CELL_CHARS = 32767

# Debug / log
# =========================================================
# ======================= Logging =========================
# =========================================================

def setup_logging(out_xlsx_path: str, level: int = logging.INFO) -> Tuple[logging.Logger, str]:
    """
    Configure Python logging:
    - File log next to output Excel (same folder)
    - Console log for quick debug in terminal

    Returns: (logger, log_path)
    """
    out_dir = os.path.dirname(out_xlsx_path) or os.getcwd()
    log_path = os.path.join(out_dir, "srd_diff.log")

    logger = logging.getLogger("srd_diff")
    logger.setLevel(level)

    # Avoid duplicate handlers if user runs multiple times in same session
    if logger.handlers:
        for h in list(logger.handlers):
            logger.removeHandler(h)

    fmt = logging.Formatter("[%(asctime)s] %(levelname)s: %(message)s", datefmt="%Y-%m-%d %H:%M:%S")

    # File handler
    fh = logging.FileHandler(log_path, mode="w", encoding="utf-8")
    fh.setLevel(level)
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    # Console handler (terminal)
    ch = logging.StreamHandler()
    ch.setLevel(level)
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    logger.info("SRD_Diff log started")
    logger.info("Output Excel: %s", out_xlsx_path)
    logger.info("Log file: %s", log_path)

    return logger, log_path

"""DEBUG = True
LOG_PATH = None  # défini à côté du fichier Excel de sortie"""

# =========================================================
# ===================== Utilitaires =======================
# =========================================================

"""def log_error(msg: str):
    if not DEBUG:
        return
    try:
        path = LOG_PATH or os.path.join(os.getcwd(), "srd_diff.log")
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "a", encoding="utf-8") as f:
            f.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n")
    except Exception:
        pass

def init_log(log_path: str):
    try:
        with open(log_path, "w", encoding="utf-8") as f:
            f.write(f"SRD_Diff log started at {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
    except Exception:
        pass"""

def normalize_ws(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip())

def normalize_dashes(s: str) -> str:
    return re.sub(r'[\u2010-\u2015\u2212]', '-', s or '')

def strip_non_alnum_spaces(s: str) -> str:
    if s is None:
        return ""
    s = s.replace('\xa0', ' ').replace('’', "'")
    s = normalize_dashes(s)
    s = re.sub(r"[^A-Za-z0-9_]+", " ", s)
    return normalize_ws(s).lower()

def contains_any(normalized_text: str, tokens: set) -> bool:
    return any(t in normalized_text for t in tokens)

def find_exe(name: str) -> Optional[str]:
    return shutil.which(name)
# =========================================================
# =================== Preflight Checks ====================
# =========================================================

def _find_soffice_windows_fallback() -> Optional[str]:
    """Try common LibreOffice install paths on Windows."""
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    return None

def detect_libreoffice() -> Tuple[bool, Optional[str], str]:
    """
    Returns: (available, path, message)
    """
    soffice = find_exe("soffice") or find_exe("libreoffice")
    if not soffice and platform.system().lower().startswith("win"):
        soffice = _find_soffice_windows_fallback()

    if not soffice:
        return (False, None, "LibreOffice (soffice) not found")

    # Try to get version (not mandatory, but useful info)
    try:
        out = subprocess.check_output([soffice, "--version"], stderr=subprocess.STDOUT, text=True, timeout=5)
        msg = normalize_ws(out)
    except Exception:
        msg = "LibreOffice found (version unavailable)"
    return (True, soffice, msg)

def detect_word_com() -> Tuple[bool, str]:
    """
    Detect whether Word COM automation is likely usable (Windows only).
    We do NOT launch Word here, we only detect pywin32 + Windows.
    """
    if not platform.system().lower().startswith("win"):
        return (False, "Not Windows")
    try:
        import win32com.client  # noqa: F401
        return (True, "pywin32 available (Word COM possible)")
    except Exception:
        return (False, "pywin32 not installed (Word COM unavailable)")

def check_environment() -> Dict[str, str]:
    """
    Returns a dict of environment checks to display in GUI/logs.
    """
    lo_ok, lo_path, lo_msg = detect_libreoffice()
    word_ok, word_msg = detect_word_com()

    env = {
        "os": platform.platform(),
        "python": platform.python_version(),
        "libreoffice_ok": str(lo_ok),
        "libreoffice_path": lo_path or "",
        "libreoffice_msg": lo_msg,
        "word_com_ok": str(word_ok),
        "word_com_msg": word_msg,
    }
    return env

def can_convert_doc_files(env: Dict[str, str]) -> bool:
    """
    For .doc conversion we need LibreOffice or Word COM.
    """
    lo_ok = (env.get("libreoffice_ok") == "True")
    word_ok = (env.get("word_com_ok") == "True")
    return lo_ok or word_ok


def convert_to_docx(src_path: str, workdir: str) -> str:
    ext = os.path.splitext(src_path)[1].lower()
    if ext == ".docx":
        return src_path
    if ext == ".docm":
        try:
            _ = Document(src_path)
            return src_path
        except Exception:
            dst = os.path.join(workdir, os.path.basename(src_path) + ".docx")
            shutil.copyfile(src_path, dst)
            return dst
    if ext == ".doc":
        soffice = find_exe("soffice") or find_exe("libreoffice")
        if soffice:
            try:
                subprocess.check_call(
                    [soffice, "--headless", "--convert-to", "docx", "--outdir", workdir, src_path],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
                )
                out = os.path.join(workdir, os.path.splitext(os.path.basename(src_path))[0] + ".docx")
                if os.path.isfile(out):
                    return out
            except Exception as e:
                logger.warning("LibreOffice conversion failed: %s", e)
        if platform.system().lower().startswith("win"):
            try:
                import win32com.client as win32
                word = win32.Dispatch("Word.Application")
                word.Visible = False
                doc = word.Documents.Open(os.path.abspath(src_path))
                out = os.path.join(workdir, os.path.splitext(os.path.basename(src_path))[0] + ".docx")
                wdFormatXMLDocument = 12
                doc.SaveAs(out, FileFormat=wdFormatXMLDocument)
                doc.Close(False)
                word.Quit()
                if os.path.isfile(out):
                    return out
            except Exception as e:
                raise RuntimeError("Conversion .doc -> .docx impossible: " + str(e))
        raise RuntimeError("Conversion .doc -> .docx impossible (LibreOffice/Word non disponibles).")
    return src_path

# -------- Itérer Paragraph/Table --------
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph

def iter_block_items(doc):
    parent = doc._element.body
    for child in parent.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, doc)
        elif isinstance(child, CT_Tbl):
            yield Table(child, doc)

def para_style_name(p: Paragraph) -> str:
    try:
        return (p.style.name or "").strip()
    except Exception:
        return ""

def style_is(style_name: str, accepted: set) -> bool:
    return (style_name or "").lower() in accepted

def table_to_matrix(tbl: Table) -> List[List[str]]:
    mat = []
    for row in tbl.rows:
        cells = []
        for cell in row.cells:
            text = "\n".join([p.text for p in cell.paragraphs])
            cells.append(text)
        mat.append(cells)
    return mat

# =========================================================
# ==================== Modèle Variable ====================
# =========================================================

@dataclass
class VarEntry:
    name: str
    type: str = ""
    unit: str = ""
    range: str = ""
    ext_range: str = ""
    default: str = ""
    accuracy: str = ""
    delay: str = ""
    constant: str = ""
    spare: str = ""
    dimension: str = ""
    desc: str = ""
    def to_dict(self, prefix="") -> Dict[str, str]:
        return {
            f"{prefix}Name": self.name,
            f"{prefix}Type": self.type,
            f"{prefix}Unit": self.unit,
            f"{prefix}Range": self.range,
            f"{prefix}Ext_Range": self.ext_range,
            f"{prefix}Default": self.default,
            f"{prefix}Accuracy": self.accuracy,
            f"{prefix}Delay": self.delay,
            f"{prefix}Constant": self.constant,
            f"{prefix}Spare": self.spare,
            f"{prefix}Dimension": self.dimension,
            f"{prefix}Desc": self.desc,
        }

@dataclass
class GlobalVar(VarEntry):
    module: str = ""
    def to_row(self, prefix="") -> Dict[str, str]:
        row = self.to_dict(prefix)
        row["Module"] = self.module
        return row

# ===================== RBE Data (flexible) =====================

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

# =========================================================
# ===================== Parsers de tables =================
# =========================================================

def strip_headers(headers: List[str]) -> List[str]:
    return [strip_non_alnum_spaces(h) for h in headers]

def map_header_indices(header_row: List[str]) -> Dict[str, int]:
    indices = {}
    norm_headers = strip_headers(header_row)
    for idx, norm in enumerate(norm_headers):
        for key, variants in HEADER_KEYS.items():
            if key in indices:
                continue
            if any(v in norm for v in variants):
                indices[key] = idx
    if not indices and len(header_row) == 3:
        indices = {"name": 0, "rbe": 1, "desc": 2}
    elif "name" not in indices and header_row:
        indices["name"] = 0
    return indices

def parse_variables_horizontal(mat: List[List[str]]) -> List[VarEntry]:
    if not mat:
        return []
    header = mat[0]
    idx = map_header_indices(header)
    out = []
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
        rbe_text = ""
        desc     = ""
        rbe_col = idx.get("rbe", 1)
        desc_col = idx.get("desc", 2)
        if rbe_col is not None and rbe_col < len(row):
            rbe_text = row[rbe_col] or ""
        if desc_col is not None and desc_col < len(row):
            desc = row[desc_col] or ""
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

def parse_variables_auto(mat: List[List[str]]) -> Tuple[str, List[VarEntry]]:
    layout = "unknown"
    vars_list: List[VarEntry] = []
    max_cols = max((len(r) for r in mat), default=0)
    header_norm = strip_headers(mat[0]) if mat else []

    if max_cols == 3:
        layout = "horizontal"
        logger.info("[I/O] Forcing HORIZONTAL (3 cols). Header raw=%s", mat[0])
        vars_list = parse_variables_horizontal(mat)
        return layout, vars_list

    has_data_name = any("data name" in h or h == "name" for h in header_norm)
    has_rbe       = any("rbe" in h for h in header_norm)
    has_desc      = any("desc" in h or "description" in h for h in header_norm)
    if has_data_name and (has_rbe or has_desc):
        layout = "horizontal"
        logger.info("[I/O] Header suggests HORIZONTAL. Header raw=%s", mat[0])
        vars_list = parse_variables_horizontal(mat)
        return layout, vars_list

    layout = "horizontal"
    vars_list = parse_variables_horizontal(mat)
    if vars_list:
        logger.info("[I/O] Parsed HORIZONTAL with weak header. Count=%d", len(vars_list))
        return layout, vars_list

    layout = "kv"
    logger.info("[I/O] Falling back to KV. Header raw=%s", mat[0])
    vars_list = parse_variables_horizontal(mat)
    return layout, vars_list

# =========================================================
# ===================== Modèle HLR ========================
# =========================================================

@dataclass
class HLR:
    id: str
    src_id: str = ""
    text_raw: str = ""
    text_norm: str = ""
    inputs: List[VarEntry] = field(default_factory=list)
    outputs: List[VarEntry] = field(default_factory=list)

DASH = r'[\-\u2010-\u2015\u2212]'
ID_CORE_REGEX = re.compile(
    rf'(?:REQ_[A-Za-z0-9_]+|CTR[A-Za-z0-9_]+|CONST[A-Za-z0-9_]+)(?:{DASH}[A-Za-z0-9_]+)*',
    re.IGNORECASE
)

def extract_ids(line_text: str) -> Optional[Tuple[str, str]]:
    if not line_text:
        return None
    text = normalize_dashes(line_text)
    m = ID_CORE_REGEX.search(text)
    if not m:
        return None
    id_raw = m.group(0).upper()
    base = id_raw[:-3] if re.search(r'-[A-Z0-9]{2}$', id_raw) else id_raw
    return base, base

# =========================================================
# ======================= Parsing doc =====================
# =========================================================

def parse_spec(docx_path: str) -> Tuple[Dict[str, HLR], List[GlobalVar], List[GlobalVar]]:
    doc = Document(docx_path)
    hlrs: Dict[str, HLR] = {}
    current_base: Optional[str] = None
    current_section: Optional[str] = None

    # fenêtre glissante des derniers paragraphes (pour inférer section)
    recent_paras = collections.deque(maxlen=10)

    # >>> nouveau: module courant (ex. "4.2.2. LIBBSP_A429_Read")
    current_module: Optional[str] = None

    # stockage global des I/O hors HLR
    global_inputs: List[GlobalVar] = []
    global_outputs: List[GlobalVar] = []

    for block in iter_block_items(doc):
        if isinstance(block, Paragraph):
            txt = block.text or ""
            st  = para_style_name(block)
            norm_txt = strip_non_alnum_spaces(txt)
            recent_paras.append(norm_txt)

            # Identifier un "module" (heading numéroté non I/O, non HLR balises)
            if (para_style_name(block) or "").lower() in HEADING_STYLES:
                # nom de module = texte brut du heading sans balises
                current_module = normalize_ws(txt)
                # reset section (on rentre dans une nouvelle sous-section)
                current_section = None

            # Début HLR
            if style_is(st, HLR_START_STYLES):
                ids = extract_ids(txt)
                if ids:
                    base_id, src_id = ids
                    if base_id not in hlrs:
                        hlrs[base_id] = HLR(id=base_id, src_id=src_id)
                    current_base = base_id
                    current_section = None
                    logger.info("[HLR] Start: %s | raw=%r", base_id, txt)
                    continue

            # Fin HLR
            if current_base and style_is(st, HLR_END_STYLES) and txt.strip().startswith("[END_"):
                h = hlrs[current_base]
                h.text_norm = normalize_ws(h.text_raw)
                logger.info("[HLR] End: %s", current_base)
                current_base = None
                current_section = None
                continue

            # Détection I/O par contenu du paragraphe (contains)
            if contains_any(norm_txt, IO_TOKENS_INPUT):
                current_section = "input"
                logger.info("[I/O] Section set to INPUT by para: %r (module=%r)", txt, current_module)
                continue
            if contains_any(norm_txt, IO_TOKENS_OUTPUT):
                current_section = "output"
                logger.info("[I/O] Section set to OUTPUT by para: %r (module=%r)", txt, current_module)

                continue

            # Texte libre du HLR
            if current_base:
                if style_is(st, TRACE_STYLES):
                    continue
                if txt.strip().startswith("[JUS."):
                    continue
                hlrs[current_base].text_raw += (txt + "\n")

        else:
            # TABLE
            mat = table_to_matrix(block)
            if not mat or not mat[0]:
                logger.warning("[I/O] Empty/invalid table; module=%r, HLR=%r", current_module, current_base)

                continue

            layout, vars_list = parse_variables_auto(mat)
            logger.info(
                        "[I/O] Table parsed layout=%s; count=%d; module=%r, section=%r, HLR=%r",
                        layout, len(vars_list), current_module, current_section, current_base
                    )


            if not vars_list:
                continue

            if current_section in ("input", "output"):
                if current_base:
                    # I/O dans le HLR
                    if current_section == "input":
                        hlrs[current_base].inputs.extend(vars_list)
                    else:
                        hlrs[current_base].outputs.extend(vars_list)
                else:
                    # >>> I/O hors HLR : accumuler "globaux" avec Module
                    mod = current_module or "UNSPECIFIED_MODULE"
                    if current_section == "input":
                        global_inputs.extend([GlobalVar(module=mod, **vars(vars_list[i])) for i in range(len(vars_list))])
                    else:
                        global_outputs.extend([GlobalVar(module=mod, **vars(vars_list[i])) for i in range(len(vars_list))])
            else:
                # section inconnue: essayer d’inférer via recent_paras
                inferred = None
                if any(contains_any(p, IO_TOKENS_INPUT) for p in reversed(recent_paras)):
                    inferred = "input"
                elif any(contains_any(p, IO_TOKENS_OUTPUT) for p in reversed(recent_paras)):
                    inferred = "output"

                mod = current_module or "UNSPECIFIED_MODULE"
                if inferred == "input":
                    if current_base:
                        hlrs[current_base].inputs.extend(vars_list)
                    else:
                        global_inputs.extend([GlobalVar(module=mod, **vars(v)) for v in vars_list])
                    logger.info("[I/O] Inferred INPUT; module=%r, HLR=%r", mod, current_base)

                elif inferred == "output":
                    if current_base:
                        hlrs[current_base].outputs.extend(vars_list)
                    else:
                        global_outputs.extend([GlobalVar(module=mod, **vars(v)) for v in vars_list])
                    logger.info("[I/O] Inferred OUTPUT; module=%r, HLR=%r", mod, current_base)

                else:
                    # défaut OUTPUT global pour ne pas perdre
                    global_outputs.extend([GlobalVar(module=mod, **vars(v)) for v in vars_list])
                    logger.warning("[I/O] Default OUTPUT used (section unknown); module=%r, HLR=%r", mod, current_base)


    # Normalisation finale
    for h in hlrs.values():
        if not h.text_norm:
            h.text_norm = normalize_ws(h.text_raw)

    return hlrs, global_inputs, global_outputs

# =========================================================
# ========================= Diff ==========================
# =========================================================

def list_to_map_by_name(items: List[VarEntry]) -> Dict[str, VarEntry]:
    return { (item.name or "").strip().lower(): item for item in items if item.name }

def diff_vars(old: List[VarEntry], new: List[VarEntry]) -> List[Dict[str, str]]:
    o = list_to_map_by_name(old); n = list_to_map_by_name(new)
    rows = []
    for k in sorted(set(o.keys()) - set(n.keys())):
        ov = o[k]
        rows.append({"Change": "REMOVED", **ov.to_dict(prefix="Old_"), **VarEntry(name="").to_dict(prefix="New_")})
    for k in sorted(set(n.keys()) - set(o.keys())):
        nv = n[k]
        rows.append({"Change": "ADDED", **VarEntry(name="").to_dict(prefix="Old_"), **nv.to_dict(prefix="New_")})
    ATTRS = ["type","unit","range","ext_range","default","accuracy","delay","constant","spare","dimension","desc"]
    for k in sorted(set(o.keys()) & set(n.keys())):
        ov, nv = o[k], n[k]
        changed = []
        for attr in ATTRS:
            if normalize_ws(getattr(ov, attr)) != normalize_ws(getattr(nv, attr)):
                changed.append(attr)
        if changed:
            rows.append({
                "Change": "MODIFIED",
                **ov.to_dict(prefix="Old_"),
                **nv.to_dict(prefix="New_"),
                "Changed_Fields": ", ".join(changed)
            })
    return rows

# >>> Diff global (Module + Name)
def list_to_map_by_module_name(items: List[GlobalVar]) -> Dict[Tuple[str, str], GlobalVar]:
    out = {}
    for it in items:
        key = ( (it.module or "").strip().lower(), (it.name or "").strip().lower() )
        if key[1]:
            out[key] = it
    return out

def diff_global_vars(old: List[GlobalVar], new: List[GlobalVar]) -> pd.DataFrame:
    o = list_to_map_by_module_name(old); n = list_to_map_by_module_name(new)
    rows = []

    # REMOVED
    for k in sorted(set(o.keys()) - set(n.keys())):
        ov = o[k]
        rows.append({"Module": ov.module, "Change": "REMOVED", **ov.to_row(prefix="Old_"), **GlobalVar(module=ov.module, name="").to_row(prefix="New_")})

    # ADDED
    for k in sorted(set(n.keys()) - set(o.keys())):
        nv = n[k]
        rows.append({"Module": nv.module, "Change": "ADDED", **GlobalVar(module=nv.module, name="").to_row(prefix="Old_"), **nv.to_row(prefix="New_")})

    # MODIFIED
    ATTRS = ["type","unit","range","ext_range","default","accuracy","delay","constant","spare","dimension","desc"]
    for k in sorted(set(o.keys()) & set(n.keys())):
        ov, nv = o[k], n[k]
        changed = []
        for attr in ATTRS:
            if normalize_ws(getattr(ov, attr)) != normalize_ws(getattr(nv, attr)):
                changed.append(attr)
        if changed:
            rows.append({
                "Module": ov.module,
                "Change": "MODIFIED",
                **ov.to_row(prefix="Old_"),
                **nv.to_row(prefix="New_"),
                "Changed_Fields": ", ".join(changed)
            })

    base_cols = [
        "Module","Change",
        "Old_Name","Old_Type","Old_Unit","Old_Range","Old_Ext_Range","Old_Default","Old_Accuracy","Old_Delay","Old_Constant","Old_Spare","Old_Dimension","Old_Desc",
        "New_Name","New_Type","New_Unit","New_Range","New_Ext_Range","New_Default","New_Accuracy","New_Delay","New_Constant","New_Spare","New_Dimension","New_Desc",
        "Changed_Fields"
    ]
    return pd.DataFrame(rows, columns=base_cols) if rows else pd.DataFrame(columns=base_cols)

def diff_hlrs(old: Dict[str, HLR], new: Dict[str, HLR]):
    rows_hlr, rows_in, rows_out = [], [], []
    hlr_text_pairs = []
    old_ids = set(old.keys()); new_ids = set(new.keys())

    for bid in sorted(old_ids - new_ids):
        h = old[bid]
        rows_hlr.append({
            "HLR_ID": bid, "Old_ID": h.src_id, "New_ID": "", "Change": "REMOVED",
            "Old_Text": h.text_norm, "New_Text": "",
            "Old_Input_Count": len(h.inputs), "New_Input_Count": 0,
            "Old_Output_Count": len(h.outputs), "New_Output_Count": 0
        })
        for r in diff_vars(h.inputs, []): rows_in.append({"HLR_ID": bid, **r})
        for r in diff_vars(h.outputs, []): rows_out.append({"HLR_ID": bid, **r})
        hlr_text_pairs.append({"HLR_ID": bid, "Old_Text": h.text_raw, "New_Text": ""})

    for bid in sorted(new_ids - old_ids):
        h = new[bid]
        rows_hlr.append({
            "HLR_ID": bid, "Old_ID": "", "New_ID": h.src_id, "Change": "ADDED",
            "Old_Text": "", "New_Text": h.text_norm,
            "Old_Input_Count": 0, "New_Input_Count": len(h.inputs),
            "Old_Output_Count": 0, "New_Output_Count": len(h.outputs)
        })
        for r in diff_vars([], h.inputs): rows_in.append({"HLR_ID": bid, **r})
        for r in diff_vars([], h.outputs): rows_out.append({"HLR_ID": bid, **r})
        hlr_text_pairs.append({"HLR_ID": bid, "Old_Text": "", "New_Text": h.text_raw})

    for bid in sorted(old_ids & new_ids):
        ho, hn = old[bid], new[bid]
        text_changed = (normalize_ws(ho.text_norm) != normalize_ws(hn.text_norm))
        in_diff  = diff_vars(ho.inputs, hn.inputs)
        out_diff = diff_vars(ho.outputs, hn.outputs)
        change = "MODIFIED" if (text_changed or in_diff or out_diff) else "UNCHANGED"
        rows_hlr.append({
            "HLR_ID": bid, "Old_ID": ho.src_id, "New_ID": hn.src_id, "Change": change,
            "Old_Text": ho.text_norm if text_changed else "", "New_Text": hn.text_norm if text_changed else "",
            "Old_Input_Count": len(ho.inputs), "New_Input_Count": len(hn.inputs),
            "Old_Output_Count": len(ho.outputs), "New_Output_Count": len(hn.outputs)
        })
        for r in in_diff:  rows_in.append({"HLR_ID": bid, **r})
        for r in out_diff: rows_out.append({"HLR_ID": bid, **r})
        if text_changed:
            hlr_text_pairs.append({"HLR_ID": bid, "Old_Text": ho.text_raw, "New_Text": hn.text_raw})

    df_hlr = pd.DataFrame(rows_hlr, columns=[
        "HLR_ID","Old_ID","New_ID","Change","Old_Text","New_Text",
        "Old_Input_Count","New_Input_Count","Old_Output_Count","New_Output_Count"
    ])

    base_cols = [
        "HLR_ID","Change",
        "Old_Name","Old_Type","Old_Unit","Old_Range","Old_Ext_Range","Old_Default","Old_Accuracy","Old_Delay","Old_Constant","Old_Spare","Old_Dimension","Old_Desc",
        "New_Name","New_Type","New_Unit","New_Range","New_Ext_Range","New_Default","New_Accuracy","New_Delay","New_Constant","New_Spare","New_Dimension","New_Desc",
        "Changed_Fields"
    ]
    df_in  = pd.DataFrame(rows_in)[base_cols]  if rows_in  else pd.DataFrame(columns=base_cols)
    df_out = pd.DataFrame(rows_out)[base_cols] if rows_out else pd.DataFrame(columns=base_cols)
    return df_hlr, df_in, df_out, hlr_text_pairs

# =========================================================
# ============ Rich text (HLR_Text_Diff) ==================
# =========================================================

def scrub_text(s: str) -> str:
    if s is None:
        return ""
    s = str(s)
    return re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F]', '', s)

def clamp_rich_args(args):
    total = 0
    out = []
    for a in args:
        if isinstance(a, str):
            s = a
            room = MAX_CELL_CHARS - total
            if room <= 0:
                out.append(" ")
                break
            if len(s) <= room:
                out.append(s); total += len(s)
            else:
                out.append(s[:room]); total += room; break
        else:
            out.append(a)
    if not out or not isinstance(out[0], str) or not out[0].strip():
        out = [" "] + out
    if not isinstance(out[-1], str) or not out[-1].strip():
        out.append(" ")
    return out

def build_rich_args_from_diff(old_text: str, new_text: str, fmt_change, side: str):
    old_text = scrub_text(old_text or "")
    new_text = scrub_text(new_text or "")
    sm = difflib.SequenceMatcher(None, old_text, new_text)
    parts = []; buffer = ""
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            buffer += (old_text[i1:i2] if side == "old" else new_text[j1:j2])
        elif side == "old" and tag in ("replace", "delete"):
            if buffer: parts.append(buffer); buffer = ""
            seg = old_text[i1:i2]
            if seg: parts.append(fmt_change); parts.append(seg)
        elif side == "new" and tag in ("replace", "insert"):
            if buffer: parts.append(buffer); buffer = ""
            seg = new_text[j1:j2]
            if seg: parts.append(fmt_change); parts.append(seg)
    if buffer: parts.append(buffer)
    if not parts or not isinstance(parts[0], str) or not parts[0].strip():
        parts = [" "] + parts
    if not isinstance(parts[-1], str) or not parts[-1].strip():
        parts.append(" ")
    return clamp_rich_args(parts)

def safe_write_rich(ws, row, col, args, cell_fmt, plain_text_if_fail=""):
    try:
        return ws.write_rich_string(row, col, *args, cell_fmt)
    except Exception as e:
        tb = traceback.format_exc()
        logger.exception("write_rich_string error at (%d,%d): %s", row, col, e)

        try:
            ws.write(row, col, scrub_text(plain_text_if_fail), cell_fmt)
        except Exception as e2:
            tb2 = traceback.format_exc()
            logger.exception("fallback write error at (%d,%d): %s", row, col, e2)

            ws.write(row, col, scrub_text(plain_text_if_fail))

# =========================================================
# ===================== Export Excel ======================
# =========================================================

def write_excel_with_hlr_rich(output_path: str,
                              df_hlr: pd.DataFrame,
                              df_in: pd.DataFrame,
                              df_out: pd.DataFrame,
                              df_gin: pd.DataFrame,
                              df_gout: pd.DataFrame,
                              hlr_text_pairs: List[Dict[str, str]]):
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        # Feuilles tabulaires HLR
        df_hlr.to_excel(writer, sheet_name="HLR_Diff", index=False)
        df_in.to_excel(writer, sheet_name="Input_Data_Diff", index=False)
        df_out.to_excel(writer, sheet_name="Output_Data_Diff", index=False)

        # Feuilles globales (hors HLR)
        df_gin.to_excel(writer, sheet_name="Global_Input_Data_Diff", index=False)
        df_gout.to_excel(writer, sheet_name="Global_Output_Data_Diff", index=False)

        # Mise en forme
        ws_sum = writer.sheets["HLR_Diff"]; ws_sum.freeze_panes(1, 0)
        ws_sum.set_column(0, 0, 40); ws_sum.set_column(1, 2, 38)
        ws_sum.set_column(3, 3, 12); ws_sum.set_column(4, 5, 80)
        ws_sum.set_column(6, 9, 18)

        for name in ("Input_Data_Diff","Output_Data_Diff","Global_Input_Data_Diff","Global_Output_Data_Diff"):
            ws = writer.sheets[name]
            ws.freeze_panes(1, 0)
            for c in range(0, 28):
                try: ws.set_column(c, c, 24)
                except Exception: pass

        # HLR_Text_Diff
        wb = writer.book
        ws_txt = wb.add_worksheet("HLR_Text_Diff"); writer.sheets["HLR_Text_Diff"] = ws_txt
        fmt_header = wb.add_format({"bold": True, "bg_color": "#D9D9D9"})
        fmt_wrap   = wb.add_format({"text_wrap": True, "valign": "top"})
        fmt_old    = wb.add_format({"font_color": "#9C0006"})
        fmt_new    = wb.add_format({"font_color": "#006100"})

        ws_txt.write_row(0, 0, ["HLR_ID (base)", "Old_Text (before)", "New_Text (after)"], fmt_header)
        ws_txt.set_column(0, 0, 40); ws_txt.set_column(1, 2, 100); ws_txt.freeze_panes(1, 0)

        r = 1
        for item in hlr_text_pairs:
            bid   = item["HLR_ID"]
            old_t = item.get("Old_Text", "") or ""
            new_t = item.get("New_Text", "") or ""
            ws_txt.write(r, 0, bid)
            args_old = build_rich_args_from_diff(old_t, new_t, fmt_old, side="old")
            args_new = build_rich_args_from_diff(old_t, new_t, fmt_new, side="new")
            safe_write_rich(ws_txt, r, 1, args_old, fmt_wrap, plain_text_if_fail=old_t)
            safe_write_rich(ws_txt, r, 2, args_new, fmt_wrap, plain_text_if_fail=new_t)
            r += 1

        # KPI
        ws_kpi = wb.add_worksheet("KPI"); writer.sheets["KPI"] = ws_kpi
        ws_kpi.write_row(0, 0, [
            "HLR_ADDED","HLR_REMOVED","HLR_MODIFIED","HLR_UNCHANGED",
            "INPUT_CHANGES","OUTPUT_CHANGES",
            "GLOBAL_INPUT_CHANGES","GLOBAL_OUTPUT_CHANGES"
        ], fmt_header)
        k_ADDED = int((df_hlr["Change"] == "ADDED").sum()) if not df_hlr.empty else 0
        k_REM   = int((df_hlr["Change"] == "REMOVED").sum()) if not df_hlr.empty else 0
        k_MOD   = int((df_hlr["Change"] == "MODIFIED").sum()) if not df_hlr.empty else 0
        k_UNCH  = int((df_hlr["Change"] == "UNCHANGED").sum()) if not df_hlr.empty else 0
        k_IN    = int(len(df_in))  if not df_in.empty  else 0
        k_OUT   = int(len(df_out)) if not df_out.empty else 0
        k_GIN   = int(len(df_gin)) if not df_gin.empty else 0
        k_GOUT  = int(len(df_gout)) if not df_gout.empty else 0
        ws_kpi.write_row(1, 0, [k_ADDED, k_REM, k_MOD, k_UNCH, k_IN, k_OUT, k_GIN, k_GOUT])
        ws_kpi.set_column(0, 7, 20); ws_kpi.freeze_panes(1, 0)

# =========================================================
# ============================ GUI ========================
# =========================================================

class SpecDiffApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Diff Spécifications HLR (DOC/DOCM/DOCX) — PFE Hamza")
        self.geometry("900x390")
        self.resizable(False, False)

        self.old_file  = tk.StringVar()
        self.new_file  = tk.StringVar()
        self.out_xlsx  = tk.StringVar(value="diff_specs.xlsx")

        self.create_widgets()

    def create_widgets(self):
        pad = {"padx": 10, "pady": 6}
        frm = ttk.Frame(self); frm.pack(fill="both", expand=True, **pad)

        ttk.Label(frm, text="Ancienne spécification (.doc/.docm/.docx):").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.old_file, width=80).grid(row=1, column=0, columnspan=2, sticky="we")
        ttk.Button(frm, text="Parcourir…", command=self.pick_old).grid(row=1, column=2)

        ttk.Label(frm, text="Nouvelle spécification (.doc/.docm/.docx):").grid(row=2, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.new_file, width=80).grid(row=3, column=0, columnspan=2, sticky="we")
        ttk.Button(frm, text="Parcourir…", command=self.pick_new).grid(row=3, column=2)

        ttk.Label(frm, text="Fichier Excel de sortie (.xlsx):").grid(row=4, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.out_xlsx, width=60).grid(row=5, column=0, sticky="we")
        ttk.Button(frm, text="Changer…", command=self.pick_out).grid(row=5, column=1, sticky="w") 
        # ---- Environment status (preflight) ----
        env_frame = ttk.LabelFrame(frm, text="Environment (preflight)")
        env_frame.grid(row=6, column=0, columnspan=3, sticky="we", pady=(8, 0))

        self.env_var = tk.StringVar(value="Not checked yet")
        ttk.Label(env_frame, textvariable=self.env_var, justify="left").grid(row=0, column=0, sticky="w", padx=8, pady=6)

        # Run a first check at startup
        self.refresh_environment_status()


        self.status = ttk.Label(frm, text="Prêt.")
        self.status.grid(row=7, column=0, columnspan=3, sticky="w", pady=(12,2))

        ttk.Button(frm, text="Lancer la comparaison et générer Excel", command=self.run)\
            .grid(row=8, column=0, columnspan=3, pady=(8,0))

        for i in range(3): frm.grid_columnconfigure(i, weight=1)

    def refresh_environment_status(self):
            env = check_environment()
            lines = [
                f"OS: {env['os']}",
                f"Python: {env['python']}",
                f"LibreOffice: {env['libreoffice_ok']} | {env['libreoffice_msg']}",
                f"Word COM: {env['word_com_ok']} | {env['word_com_msg']}",
            ]
            self.env_var.set("\n".join(lines))

    def pick_old(self):
        f = filedialog.askopenfilename(title="Choisir l'ancienne spécification", filetypes=[("Word", "*.doc *.docx *.docm")])
        if f: self.old_file.set(f)

    def pick_new(self):
        f = filedialog.askopenfilename(title="Choisir la nouvelle spécification", filetypes=[("Word", "*.doc *.docm *.docx")])
        if f: self.new_file.set(f)

    def pick_out(self):
        f = filedialog.asksaveasfilename(title="Enregistrer le rapport Excel", defaultextension=".xlsx",
                                         filetypes=[("Excel Workbook", "*.xlsx")])
        if f: self.out_xlsx.set(f)

    def run(self):
        #global LOG_PATH
        old_path = self.old_file.get().strip()
        new_path = self.new_file.get().strip()
        out_xlsx = self.out_xlsx.get().strip()
        # Refresh environment display at click-time too
        self.refresh_environment_status()

        env = check_environment()

        # If user selected .doc, ensure we can convert
        if (old_path.lower().endswith(".doc") or new_path.lower().endswith(".doc")) and not can_convert_doc_files(env):
            messagebox.showerror(
                "Preflight failed",
                "You selected a .doc file but no converter is available.\n\n"
                "Install LibreOffice (recommended) or install Microsoft Word + pywin32.\n"
                "LibreOffice status: " + env["libreoffice_msg"]
            )
            return


        if not (old_path and os.path.isfile(old_path)):
            messagebox.showerror("Erreur", "Fichier ancien invalide."); return
        if not (new_path and os.path.isfile(new_path)):
            messagebox.showerror("Erreur", "Fichier nouveau invalide."); return
        if not out_xlsx.lower().endswith(".xlsx"):
            messagebox.showerror("Erreur", "Le rapport doit se terminer par .xlsx."); return

        logger, log_path = setup_logging(out_xlsx, level=logging.INFO)
        logger.info("Running with old='%s', new='%s', out='%s'", old_path, new_path, out_xlsx)


        try:
            self.status.config(text="Conversion et parsing en cours…"); self.update_idletasks()
            with tempfile.TemporaryDirectory() as tmp:
                old_docx = convert_to_docx(old_path, tmp)
                new_docx = convert_to_docx(new_path, tmp)
                logger.info("Converted: old='%s', new='%s'", old_docx, new_docx)
                #log_error(f"Converted: old='{old_docx}', new='{new_docx}'")

                old_hlrs, old_gin, old_gout = parse_spec(old_docx)
                new_hlrs, new_gin, new_gout = parse_spec(new_docx)
                logger.info(
                    "HLR counts: old=%d, new=%d; global IN old/new=%d/%d; global OUT old/new=%d/%d",
                    len(old_hlrs), len(new_hlrs),
                    len(old_gin), len(new_gin),
                    len(old_gout), len(new_gout)
                            )
                #log_error(f"HLR counts: old={len(old_hlrs)}, new={len(new_hlrs)}; global IN old/new={len(old_gin)}/{len(new_gin)}; global OUT old/new={len(old_gout)}/{len(new_gout)}")

                self.status.config(text="Calcul des différences…"); self.update_idletasks()
                df_hlr, df_in, df_out, hlr_text_pairs = diff_hlrs(old_hlrs, new_hlrs)
                df_gin = diff_global_vars(old_gin, new_gin)
                df_gout = diff_global_vars(old_gout, new_gout)
                logger.info(
                        "Diff sizes: HLR=%d, IN=%d, OUT=%d, GIN=%d, GOUT=%d, TXT=%d",
                        len(df_hlr), len(df_in), len(df_out), len(df_gin), len(df_gout), len(hlr_text_pairs)
                            )
                #log_error(f"Diff sizes: HLR={len(df_hlr)}, IN={len(df_in)}, OUT={len(df_out)}, GIN={len(df_gin)}, GOUT={len(df_gout)}, TXT={len(hlr_text_pairs)}")

                self.status.config(text="Écriture Excel…"); self.update_idletasks()
                write_excel_with_hlr_rich(out_xlsx, df_hlr, df_in, df_out, df_gin, df_gout, hlr_text_pairs)

            self.status.config(text=f"Terminé. Rapport: {out_xlsx}")
            messagebox.showinfo("Succès", f"Rapport généré:\n{out_xlsx}\nLog:\n{log_path}")
            #messagebox.showinfo("Succès", f"Rapport généré:\n{out_xlsx}\nLog:\n{LOG_PATH}")
        except Exception as e:
            logger.exception("Unhandled exception: %s", e)
            messagebox.showerror("Erreur", f"Une erreur est survenue:\n{e}\nVoir le log:\n{log_path}")

            """tb = traceback.format_exc()
            log_error(f"Exception: {e}\n{tb}")
            messagebox.showerror("Erreur", f"Une erreur est survenue:\n{e}\nVoir le log:\n{LOG_PATH}")"""

def main():
    app = SpecDiffApp()
    app.mainloop()

if __name__ == "__main__":
    main()
