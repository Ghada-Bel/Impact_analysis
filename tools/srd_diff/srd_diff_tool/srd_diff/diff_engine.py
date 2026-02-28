from typing import Dict, List, Tuple

import pandas as pd

from .models import VarEntry, GlobalVar, HLR
from .parser import normalize_ws

def list_to_map_by_name(items: List[VarEntry]) -> Dict[str, VarEntry]:
    return {(item.name or "").strip().lower(): item for item in items if item.name}

def diff_vars(old: List[VarEntry], new: List[VarEntry]) -> List[Dict[str, str]]:
    o = list_to_map_by_name(old)
    n = list_to_map_by_name(new)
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

def list_to_map_by_module_name(items: List[GlobalVar]) -> Dict[Tuple[str, str], GlobalVar]:
    out: Dict[Tuple[str, str], GlobalVar] = {}
    for it in items:
        key = ((it.module or "").strip().lower(), (it.name or "").strip().lower())
        if key[1]:
            out[key] = it
    return out

def diff_global_vars(old: List[GlobalVar], new: List[GlobalVar]) -> pd.DataFrame:
    o = list_to_map_by_module_name(old)
    n = list_to_map_by_module_name(new)
    rows = []

    for k in sorted(set(o.keys()) - set(n.keys())):
        ov = o[k]
        rows.append({"Module": ov.module, "Change": "REMOVED",
                     **ov.to_row(prefix="Old_"),
                     **GlobalVar(module=ov.module, name="").to_row(prefix="New_")})

    for k in sorted(set(n.keys()) - set(o.keys())):
        nv = n[k]
        rows.append({"Module": nv.module, "Change": "ADDED",
                     **GlobalVar(module=nv.module, name="").to_row(prefix="Old_"),
                     **nv.to_row(prefix="New_")})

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

    old_ids = set(old.keys())
    new_ids = set(new.keys())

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
