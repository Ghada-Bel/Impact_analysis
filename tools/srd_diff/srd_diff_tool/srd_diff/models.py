import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple, Set, Any
import json
import os

# ==================== Modèle Variable ====================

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

# ===================== Modèle HLR ========================

@dataclass
class HLR:
    id: str
    src_id: str = ""
    text_raw: str = ""
    text_norm: str = ""
    inputs: List[VarEntry] = field(default_factory=list)
    outputs: List[VarEntry] = field(default_factory=list)

# ===================== ID Extraction =====================

DASH = r'[\-\u2010-\u2015\u2212]'
ID_CORE_REGEX = re.compile(
    rf'(?:REQ_[A-Za-z0-9_]+|CTR[A-Za-z0-9_]+|CONST[A-Za-z0-9_]+)(?:{DASH}[A-Za-z0-9_]+)*',
    re.IGNORECASE
)

def normalize_dashes(s: str) -> str:
    return re.sub(r'[\u2010-\u2015\u2212]', '-', s or '')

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

@dataclass
class ParseResult:
    hlrs: Dict[str, HLR]
    global_inputs: List[GlobalVar]
    global_outputs: List[GlobalVar]
    warnings: List[str]

@dataclass(frozen=True)
class ParserProfile:
    hlr_start_styles: Set[str]
    hlr_end_styles: Set[str]
    trace_styles: Set[str]
    heading_styles: Set[str]
    io_tokens_input: Set[str]
    io_tokens_output: Set[str]
    header_keys: Dict[str, List[str]]

    @staticmethod
    def default() -> "ParserProfile":
        # fallback: hardcoded safe defaults (same behavior as today)
        return ParserProfile(
            hlr_start_styles={"exi_id"},
            hlr_end_styles={"exi_balise_fin"},
            trace_styles={"exi_trace"},
            heading_styles={"heading 3", "heading 4", "titre 3", "titre 4", "exi_section_title"},
            io_tokens_input={"input data", "input", "inputs", "donnees d entree", "donnees entree", "donnees dentree"},
            io_tokens_output={"output data", "output", "outputs", "donnees de sortie", "donnees sortie"},
            header_keys={
                "name": ["data name", "name", "variable", "signal", "param", "champ", "identifier", "id", "signal name", "nom"],
                "rbe":  ["rbe data", "rbe", "rbe datas", "rbe info"],
                "desc": ["desc", "description", "comment", "remarks", "note", "notes"],
            },
        )

    @staticmethod
    def from_dict(d: Dict[str, Any]) -> "ParserProfile":
        # Convert lists to sets + validate required keys
        required = [
            "hlr_start_styles", "hlr_end_styles", "trace_styles", "heading_styles",
            "io_tokens_input", "io_tokens_output", "header_keys"
        ]
        missing = [k for k in required if k not in d]
        if missing:
            raise ValueError(f"Profile missing keys: {missing}")

        header_keys = d["header_keys"]
        if not isinstance(header_keys, dict):
            raise ValueError("header_keys must be an object/dict")

        return ParserProfile(
            hlr_start_styles=set(d["hlr_start_styles"]),
            hlr_end_styles=set(d["hlr_end_styles"]),
            trace_styles=set(d["trace_styles"]),
            heading_styles=set(d["heading_styles"]),
            io_tokens_input=set(d["io_tokens_input"]),
            io_tokens_output=set(d["io_tokens_output"]),
            header_keys={k: list(v) for k, v in header_keys.items()},
        )

    @staticmethod
    def load_json(path: str) -> "ParserProfile":
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return ParserProfile.from_dict(data)
