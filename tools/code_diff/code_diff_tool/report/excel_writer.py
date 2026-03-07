import re
import pandas as pd
import xlsxwriter  # required by pandas engine

MAX_CELL_CHARS = 32767

def _scrub_text(s: str) -> str:
    if s is None:
        return ""
    s = str(s)
    return re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F]', '', s)

def _clamp_rich_args(args):
    total = 0
    out = []
    for a in args:
        if isinstance(a, str):
            room = MAX_CELL_CHARS - total
            if room <= 0:
                break
            if len(a) <= room:
                out.append(a); total += len(a)
            else:
                out.append(a[:room]); total += room; break
        else:
            out.append(a)
    if not out or (isinstance(out[0], str) and not out[0].strip()):
        out = [" "] + out
    if not isinstance(out[-1], str) or not out[-1].strip():
        out.append(" ")
    return out

def build_rich_args_from_diff(old_text: str, new_text: str, fmt_change, side: str):
    import difflib
    old_text = _scrub_text(old_text or "")
    new_text = _scrub_text(new_text or "")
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
    return _clamp_rich_args(parts)

def write_excel(output_path, rows, patches, details, stats, file_kpis):
    df_summary = pd.DataFrame(rows)
    df_patch   = pd.DataFrame(patches)
    df_details = pd.DataFrame(details)
    df_kpi     = pd.DataFrame(file_kpis)

    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        df_summary.to_excel(writer, sheet_name="Synthèse", index=False)
        df_patch.to_excel(writer, sheet_name="Patch", index=False)
        df_details.to_excel(writer, sheet_name="Détails modifs", index=False)
        df_kpi.to_excel(writer, sheet_name="KPI lignes", index=False)

        pd.DataFrame([{
            "Fichiers ajoutés": stats["added"],
            "Fichiers supprimés": stats["removed"],
            "Fichiers modifiés": stats["modified"],
            "Total fichiers analysés": stats["total"],
        }]).to_excel(writer, sheet_name="KPI", index=False)

        wb = writer.book
        ws_det = writer.sheets["Détails modifs"]
        ws_sum = writer.sheets["Synthèse"]
        ws_patch = writer.sheets["Patch"]
        ws_kpi = writer.sheets["KPI"]
        ws_kpil = writer.sheets["KPI lignes"]

        for ws in (ws_sum, ws_patch, ws_det, ws_kpi, ws_kpil):
            ws.freeze_panes(1, 0)

        ws_sum.set_column(0, 0, 40)
        ws_sum.set_column(1, 1, 12)
        ws_sum.set_column(2, 3, 14)
        ws_sum.set_column(4, 13, 24)

        ws_patch.set_column(0, 0, 40)
        ws_patch.set_column(1, 1, 120)

        ws_det.set_column(0, 0, 40)
        ws_det.set_column(1, 1, 18)
        ws_det.set_column(2, 3, 12)
        ws_det.set_column(4, 5, 100)

        ws_kpi.set_column(0, 3, 24)
        ws_kpil.set_column(0, max(0, len(df_kpi.columns)-1), 22)

        fmt_header = wb.add_format({"bold": True, "bg_color": "#D9D9D9"})
        for ws in (ws_sum, ws_patch, ws_det, ws_kpi, ws_kpil):
            ws.set_row(0, None, fmt_header)

        fmt_wrap   = wb.add_format({"text_wrap": True, "valign": "top"})
        fmt_red    = wb.add_format({"font_color": "#9C0006"})
        fmt_green  = wb.add_format({"font_color": "#006100", "bold": True})

        headers = list(df_details.columns)
        if "Extrait OLD (avant)" in headers and "Extrait NEW (après)" in headers:
            col_old = headers.index("Extrait OLD (avant)")
            col_new = headers.index("Extrait NEW (après)")

            for row_idx, (_, r) in enumerate(df_details.iterrows(), start=1):
                old_txt = r.get("Extrait OLD (avant)", "") or ""
                new_txt = r.get("Extrait NEW (après)", "") or ""

                args_old = build_rich_args_from_diff(old_txt, new_txt, fmt_red, side="old")
                args_new = build_rich_args_from_diff(old_txt, new_txt, fmt_green, side="new")

                has_fmt_old = any(not isinstance(x, str) for x in args_old)
                has_fmt_new = any(not isinstance(x, str) for x in args_new)

                if has_fmt_old and len(args_old) >= 3:
                    ws_det.write_rich_string(row_idx, col_old, *args_old, fmt_wrap)
                else:
                    ws_det.write(row_idx, col_old, _scrub_text(old_txt), fmt_wrap)

                if has_fmt_new and len(args_new) >= 3:
                    ws_det.write_rich_string(row_idx, col_new, *args_new, fmt_wrap)
                else:
                    ws_det.write(row_idx, col_new, _scrub_text(new_txt), fmt_wrap)