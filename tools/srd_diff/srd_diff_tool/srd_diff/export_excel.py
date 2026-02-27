import re
import difflib
import traceback
from typing import Dict, List

import pandas as pd

from .logging_setup import logger

MAX_CELL_CHARS = 32767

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


def build_rich_args_two_stage(old_text: str, new_text: str, fmt_change, side: str):
    """
    Two-stage diff:
    1) diff by lines
    2) for changed lines, apply char-level diff
    Produces xlsxwriter rich string args like your existing method.
    """
    old_text = scrub_text(old_text or "")
    new_text = scrub_text(new_text or "")

    old_lines = old_text.splitlines(keepends=True)
    new_lines = new_text.splitlines(keepends=True)

    sm_lines = difflib.SequenceMatcher(None, old_lines, new_lines)
    parts = []
    buffer = ""

    def flush_buffer():
        nonlocal buffer
        if buffer:
            parts.append(buffer)
            buffer = ""

    # For char-level diff of one line:
    def mark_changes_char_level(a: str, b: str, side_local: str):
        sm = difflib.SequenceMatcher(None, a, b)
        local_parts = []
        local_buf = ""
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                local_buf += (a[i1:i2] if side_local == "old" else b[j1:j2])
            elif side_local == "old" and tag in ("replace", "delete"):
                if local_buf:
                    local_parts.append(local_buf)
                    local_buf = ""
                seg = a[i1:i2]
                if seg:
                    local_parts.append(fmt_change)
                    local_parts.append(seg)
            elif side_local == "new" and tag in ("replace", "insert"):
                if local_buf:
                    local_parts.append(local_buf)
                    local_buf = ""
                seg = b[j1:j2]
                if seg:
                    local_parts.append(fmt_change)
                    local_parts.append(seg)
        if local_buf:
            local_parts.append(local_buf)
        return local_parts

    for tag, i1, i2, j1, j2 in sm_lines.get_opcodes():
        if tag == "equal":
            buffer += "".join(old_lines[i1:i2] if side == "old" else new_lines[j1:j2])
            continue

        # Something changed
        flush_buffer()

        # For replaced blocks: diff line by line where possible
        if tag == "replace":
            old_block = old_lines[i1:i2]
            new_block = new_lines[j1:j2]
            pairs = zip(old_block, new_block)  # stops at shortest
            for a, b in pairs:
                for p in mark_changes_char_level(a, b, side):
                    parts.append(p)
            # leftover lines:
            if side == "old":
                for a in old_block[len(new_block):]:
                    parts.append(fmt_change); parts.append(a)
            else:
                for b in new_block[len(old_block):]:
                    parts.append(fmt_change); parts.append(b)

        elif side == "old" and tag == "delete":
            for a in old_lines[i1:i2]:
                parts.append(fmt_change); parts.append(a)

        elif side == "new" and tag == "insert":
            for b in new_lines[j1:j2]:
                parts.append(fmt_change); parts.append(b)

    flush_buffer()

    # Ensure xlsxwriter rich-string constraints
    if not parts or not isinstance(parts[0], str) or not parts[0].strip():
        parts = [" "] + parts
    if not isinstance(parts[-1], str) or not parts[-1].strip():
        parts.append(" ")

    return clamp_rich_args(parts)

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
        logger.exception("write_rich_string error at (%d,%d): %s", row, col, e)
        try:
            ws.write(row, col, scrub_text(plain_text_if_fail), cell_fmt)
        except Exception as e2:
            logger.exception("fallback write error at (%d,%d): %s", row, col, e2)
            ws.write(row, col, scrub_text(plain_text_if_fail))

def write_excel_with_hlr_rich(output_path: str,
                              df_hlr: pd.DataFrame,
                              df_in: pd.DataFrame,
                              df_out: pd.DataFrame,
                              df_gin: pd.DataFrame,
                              df_gout: pd.DataFrame,
                              hlr_text_pairs: List[Dict[str, str]]):
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        df_hlr.to_excel(writer, sheet_name="HLR_Diff", index=False)
        df_in.to_excel(writer, sheet_name="Input_Data_Diff", index=False)
        df_out.to_excel(writer, sheet_name="Output_Data_Diff", index=False)
        df_gin.to_excel(writer, sheet_name="Global_Input_Data_Diff", index=False)
        df_gout.to_excel(writer, sheet_name="Global_Output_Data_Diff", index=False)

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
            args_old = build_rich_args_two_stage(old_t, new_t, fmt_old, side="old")
            args_new = build_rich_args_two_stage(old_t, new_t, fmt_new, side="new")
            safe_write_rich(ws_txt, r, 1, args_old, fmt_wrap, plain_text_if_fail=old_t)
            safe_write_rich(ws_txt, r, 2, args_new, fmt_wrap, plain_text_if_fail=new_t)
            r += 1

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
