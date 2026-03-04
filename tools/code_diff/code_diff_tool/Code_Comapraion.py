
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os
import re
import difflib
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd

# == Excel via XlsxWriter ==
# Pandas utilisera xlsxwriter comme moteur pour écrire le .xlsx
import xlsxwriter

# ------ Config ------
C_EXTENSIONS = {".c", ".h", ".hpp", ".hh"}
CONTEXT_LINES = 2  # nb de lignes de contexte autour des changements pour les extraits
MAX_CELL_CHARS = 32767  # limite Excel par cellule

# ------ Utilitaires fichiers ------
def list_files(root):
    files = []
    for dirpath, _, filenames in os.walk(root):
        for fn in filenames:
            _, ext = os.path.splitext(fn)
            if ext.lower() in C_EXTENSIONS:
                rel = os.path.relpath(os.path.join(dirpath, fn), root)
                files.append(rel.replace("\\", "/"))
    return set(files)

def read_file(base, relpath):
    full = os.path.join(base, relpath)
    try:
        with open(full, "r", encoding="utf-8", errors="ignore") as f:
            return f.readlines()
    except FileNotFoundError:
        return []
    except Exception as e:
        print(f"[WARN] Lecture impossible: {full} ({e})")
        return []

# ------ Normalisation C : suppression commentaires/espaces/lignes vides ------
def strip_block_and_line_comments(lines):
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
            # Début bloc /* ... */
            if not in_block and i + 1 < len(ln) and ln[i] == '/' and ln[i+1] == '*':
                in_block = True
                i += 2
                continue
            # Dans bloc
            if in_block:
                # Fin bloc */
                if i + 1 < len(ln) and ln[i] == '*' and ln[i+1] == '/':
                    in_block = False
                    i += 2
                else:
                    i += 1
                continue
            # Commentaire // jusqu'à fin de ligne
            if i + 1 < len(ln) and ln[i] == '/' and ln[i+1] == '/':
                break
            res.append(ln[i])
            i += 1
        out.append(''.join(res))
    return out

def normalize_code_for_diff(lines):
    """
    Version "diff" : sans commentaires, espaces compressés, lignes vides supprimées.
    On conserve '\n' pour chaque ligne utile pour difflib.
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

def remove_comments_only(lines):
    """Pour l'extraction de symboles : supprime seulement les commentaires."""
    return strip_block_and_line_comments(lines)

# ------ Heuristiques d'extraction de symboles C ------
FUNC_RE = re.compile(r"""
    ^\s*
    (?:[A-Za-z_]\w*[\s\*]+)*           # type(s) + pointeurs
    ([A-Za-z_]\w*)                     # nom fonction
    \s*\(
    [^;]*\)
    \s*(?:\{\s*$)
""", re.VERBOSE)

DEFINE_RE = re.compile(r"^\s*#\s*define\s+([A-Za-z_]\w*)")
GLOBAL_VAR_RE = re.compile(r"""
    ^\s*
    (?:extern\s+)?(?:const\s+)?(?:volatile\s+)?(?:unsigned\s+|signed\s+)?
    (?:[A-Za-z_]\w*(?:\s*\*)*)
    \s+([A-Za-z_]\w*)
    \s*(?:=\s*[^;]+)?\s*;
""", re.VERBOSE)

STRUCT_RE = re.compile(r"^\s*(?:typedef\s+)?struct\s+([A-Za-z_]\w*)")
ENUM_RE   = re.compile(r"^\s*(?:typedef\s+)?enum\s+([A-Za-z_]\w*)")

def extract_symbols(lines):
    funcs, defines, globals_, types_struct, types_enum = set(), set(), set(), set(), set()
    for ln in lines:
        s = ln.strip()
        if not s:
            continue
        m = DEFINE_RE.match(ln)
        if m: defines.add(m.group(1))
        m = FUNC_RE.match(ln)
        if m: funcs.add(m.group(1))
        m = GLOBAL_VAR_RE.match(ln)
        if m: globals_.add(m.group(1))
        m = STRUCT_RE.match(ln)
        if m:
            name = m.group(1)
            if name: types_struct.add(name)
        m = ENUM_RE.match(ln)
        if m:
            name = m.group(1)
            if name: types_enum.add(name)
    return {
        "functions": funcs,
        "defines": defines,
        "globals": globals_,
        "structs": types_struct,
        "enums": types_enum,
    }

# ------ Diff utilitaires ------
def unified_diff(old_lines, new_lines):
    return list(difflib.unified_diff(
        old_lines, new_lines,
        fromfile="old", tofile="new", n=3, lineterm=""
    ))

def line_counts_from_unified(diff_lines):
    added = sum(1 for l in diff_lines if l.startswith("+") and not l.startswith("+++"))
    removed = sum(1 for l in diff_lines if l.startswith("-") and not l.startswith("---"))
    return added, removed

# ------ Construction d'extraits AVANT / APRÈS filtrés ------
def build_change_blocks_filtered(old_lines, new_lines, file_rel, normalize_fn):
    """
    Construit des blocs 'Avant/Après' depuis les lignes ORIGINELLES
    mais IGNORE les blocs où normalize_fn(old_seg) == normalize_fn(new_seg)
    (donc changements uniquement de commentaires/espaces/lignes vides).
    """
    sm = difflib.SequenceMatcher(None, old_lines, new_lines)
    blocks = []
    tag_map = {"replace": "REMPLACÉ", "insert": "AJOUT", "delete": "SUPPRESSION"}

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue

        old_seg = old_lines[i1:i2]
        new_seg = new_lines[j1:j2]

        # >>> Filtre "bruit" (commentaires/espaces/lignes vides)
        if normalize_fn(old_seg) == normalize_fn(new_seg):
            continue

        # Contexte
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

# ========== Diff Rich Text (XlsxWriter) ==========
def _scrub_text(s: str) -> str:
    if s is None:
        return ""
    s = str(s)
    # supprime contrôles non autorisés
    return re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F]', '', s)

def _clamp_rich_args(args):
    """Evite de dépasser 32 767 caractères par cellule."""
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
    """
    Construit la séquence d’arguments pour worksheet.write_rich_string(...):
    alternance de chaînes "plain" et de (fmt, 'segment') pour les zones modifiées.
    - side="old": marque remplacements/suppressions sur OLD (rouge)
    - side="new": marque remplacements/insertions sur NEW (vert/gras)
    """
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

# ------ KPI lignes par fichier (BRUT) ------
def kpi_lines_per_file(old_lines_raw, new_lines_raw, ignore_noise=True):
    """
    Calcule les KPI lignes par fichier (BRUT):
      - Lignes originales (OLD/NEW) : comptage brut (toutes lignes, y compris vides et commentées).
      - Ajoutées / Modifiées / Supprimées : DIFF BRUT sur les listes de lignes lues.
    """
    # Comptage brut (inclut vides et commentaires)
    originals_old = len(old_lines_raw or [])
    originals_new = len(new_lines_raw or [])

    # Diff BRUT sur les lignes telles que lues
    old_cmp = list(old_lines_raw or [])
    new_cmp = list(new_lines_raw or [])

    sm = difflib.SequenceMatcher(None, old_cmp, new_cmp)
    added, deleted, modified = 0, 0, 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "insert":
            added += (j2 - j1)
        elif tag == "delete":
            deleted += (i2 - i1)
        elif tag == "replace":
            # lignes modifiées = taille max du bloc remplacé
            modified += max((i2 - i1), (j2 - j1))
        # 'equal' : rien

    total_changes = added + deleted + modified

    return {
        "Lignes originales (OLD)": originals_old,
        "Lignes originales (NEW)": originals_new,
        "Lignes ajoutées": added,
        "Lignes modifiées": modified,
        "Lignes supprimées": deleted,
        "Total changements": total_changes,
    }

# ------ Analyse principale ------
def analyze_dirs(old_dir, new_dir, progress_cb=None, ignore_noise=True):
    old_set = list_files(old_dir)
    new_set = list_files(new_dir)

    added_files   = sorted(new_set - old_set)
    removed_files = sorted(old_set - new_set)
    common_files  = sorted(old_set & new_set)

    rows    = []
    patches = []  # onglet Patch
    details = []  # onglet Détails modifs
    file_kpis = []  # KPI lignes par fichier
    total   = len(added_files) + len(removed_files) + len(common_files)
    done    = 0

    def update_progress():
        nonlocal done, total
        done += 1
        if progress_cb:
            progress_cb(done, total)

    # Fichiers ajoutés
    for rel in added_files:
        new_lines_raw = read_file(new_dir, rel)
        syms_new = extract_symbols(remove_comments_only(new_lines_raw))

        rows.append({
            "Fichier": rel, "Statut": "AJOUTÉ",
            "Lignes ajoutées": len([l for l in normalize_code_for_diff(new_lines_raw) if l.strip()]) if ignore_noise
                               else len([l for l in new_lines_raw if l.strip()]),
            "Lignes supprimées": 0,
            "Fonctions +": ";".join(sorted(syms_new["functions"])),
            "Fonctions -": "",
            "Macros +": ";".join(sorted(syms_new["defines"])),
            "Macros -": "",
            "Globals +": ";".join(sorted(syms_new["globals"])),
            "Globals -": "",
            "Structs +": ";".join(sorted(syms_new["structs"])),
            "Structs -": "",
            "Enums +": ";".join(sorted(syms_new["enums"])),
            "Enums -": ""
        })

        patch_lines = normalize_code_for_diff(new_lines_raw) if ignore_noise else [l if l.endswith("\n") else l+"\n" for l in new_lines_raw]
        diff_text = "\n".join(["--- {} ---".format(rel)] + ["+" + l.rstrip("\n") for l in patch_lines] + [""])
        patches.append({"Fichier": rel, "Patch unifié": diff_text})

        details.append({
            "Fichier": rel,
            "Type de changement": "AJOUT",
            "OLD lignes": "",
            "NEW lignes": f"1-{len(new_lines_raw)}" if new_lines_raw else "",
            "Extrait OLD (avant)": "",
            "Extrait NEW (après)": "".join(new_lines_raw).rstrip("\n")
        })

        # KPI lignes (BRUT)
        kpi = kpi_lines_per_file(old_lines_raw=None, new_lines_raw=new_lines_raw, ignore_noise=ignore_noise)
        kpi.update({"Fichier": rel, "Statut": "AJOUTÉ"})
        file_kpis.append(kpi)

        update_progress()

    # Fichiers supprimés
    for rel in removed_files:
        old_lines_raw = read_file(old_dir, rel)
        syms_old = extract_symbols(remove_comments_only(old_lines_raw))

        rows.append({
            "Fichier": rel, "Statut": "SUPPRIMÉ",
            "Lignes ajoutées": 0,
            "Lignes supprimées": len([l for l in normalize_code_for_diff(old_lines_raw) if l.strip()]) if ignore_noise
                                 else len([l for l in old_lines_raw if l.strip()]),
            "Fonctions +": "",
            "Fonctions -": ";".join(sorted(syms_old["functions"])),
            "Macros +": "",
            "Macros -": ";".join(sorted(syms_old["defines"])),
            "Globals +": "",
            "Globals -": ";".join(sorted(syms_old["globals"])),
            "Structs +": "",
            "Structs -": ";".join(sorted(syms_old["structs"])),
            "Enums +": "",
            "Enums -": ";".join(sorted(syms_old["enums"]))
        })

        patch_lines = normalize_code_for_diff(old_lines_raw) if ignore_noise else [l if l.endswith("\n") else l+"\n" for l in old_lines_raw]
        diff_text = "\n".join(["--- {} ---".format(rel)] + ["-" + l.rstrip("\n") for l in patch_lines] + [""])
        patches.append({"Fichier": rel, "Patch unifié": diff_text})

        details.append({
            "Fichier": rel,
            "Type de changement": "SUPPRESSION",
            "OLD lignes": f"1-{len(old_lines_raw)}" if old_lines_raw else "",
            "NEW lignes": "",
            "Extrait OLD (avant)": "".join(old_lines_raw).rstrip("\n"),
            "Extrait NEW (après)": ""
        })

        # KPI lignes (BRUT)
        kpi = kpi_lines_per_file(old_lines_raw=old_lines_raw, new_lines_raw=None, ignore_noise=ignore_noise)
        kpi.update({"Fichier": rel, "Statut": "SUPPRIMÉ"})
        file_kpis.append(kpi)

        update_progress()

    # Fichiers modifiés
    for rel in common_files:
        old_lines_raw = read_file(old_dir, rel)
        new_lines_raw = read_file(new_dir, rel)

        old_cmp = normalize_code_for_diff(old_lines_raw) if ignore_noise else old_lines_raw
        new_cmp = normalize_code_for_diff(new_lines_raw) if ignore_noise else new_lines_raw

        # Ignorer les changements purement commentaires/espaces/lignes vides (détection)
        if old_cmp == new_cmp:
            update_progress()
            continue

        diff = unified_diff(old_cmp, new_cmp)
        added, removed = line_counts_from_unified(diff)

        syms_old = extract_symbols(remove_comments_only(old_lines_raw))
        syms_new = extract_symbols(remove_comments_only(new_lines_raw))

        rows.append({
            "Fichier": rel, "Statut": "MODIFIÉ",
            "Lignes ajoutées": added,
            "Lignes supprimées": removed,
            "Fonctions +": ";".join(sorted(syms_new["functions"] - syms_old["functions"])),
            "Fonctions -": ";".join(sorted(syms_old["functions"] - syms_new["functions"])),
            "Macros +": ";".join(sorted(syms_new["defines"] - syms_old["defines"])),
            "Macros -": ";".join(sorted(syms_old["defines"] - syms_new["defines"])),
            "Globals +": ";".join(sorted(syms_new["globals"] - syms_old["globals"])),
            "Globals -": ";".join(sorted(syms_old["globals"] - syms_new["globals"])),
            "Structs +": ";".join(sorted(syms_new["structs"] - syms_old["structs"])),
            "Structs -": ";".join(sorted(syms_old["structs"] - syms_new["structs"])),
            "Enums +": ";".join(sorted(syms_new["enums"] - syms_old["enums"])),
            "Enums -": ";".join(sorted(syms_old["enums"] - syms_new["enums"]))
        })

        patch_text = "\n".join(["--- {} ---".format(rel)] + diff + [""])
        patches.append({"Fichier": rel, "Patch unifié": patch_text})

        # Détails modifs : blocs filtrés (ignorer commentaires/espaces)
        details.extend(build_change_blocks_filtered(
            old_lines_raw, new_lines_raw, rel,
            normalize_fn=normalize_code_for_diff
        ))

        # KPI lignes (BRUT)
        kpi = kpi_lines_per_file(old_lines_raw=old_lines_raw, new_lines_raw=new_lines_raw, ignore_noise=ignore_noise)
        kpi.update({"Fichier": rel, "Statut": "MODIFIÉ"})
        file_kpis.append(kpi)

        update_progress()

    modified_count = sum(
        1 for rel in common_files
        if (normalize_code_for_diff(read_file(old_dir, rel)) != normalize_code_for_diff(read_file(new_dir, rel)))
    ) if ignore_noise else sum(
        1 for rel in common_files
        if read_file(old_dir, rel) != read_file(new_dir, rel)
    )

    return rows, patches, details, len(added_files), len(removed_files), modified_count, file_kpis

# ------ Écriture Excel (XlsxWriter) + coloration intra-cellule ------
def write_excel_xlsxwriter(output_path, rows, patches, details, stats, file_kpis, colorize=False):
    df_summary = pd.DataFrame(rows)
    df_patch   = pd.DataFrame(patches)
    df_details = pd.DataFrame(details)
    df_kpi     = pd.DataFrame(file_kpis, columns=[
        "Fichier", "Statut",
        "Lignes originales (OLD)",
        "Lignes originales (NEW)",
        "Lignes ajoutées",
        "Lignes modifiées",
        "Lignes supprimées",
        "Total changements",
    ])

    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        # Feuilles
        df_summary.to_excel(writer, sheet_name="Synthèse", index=False)
        df_patch.to_excel(writer, sheet_name="Patch", index=False)
        df_details.to_excel(writer, sheet_name="Détails modifs", index=False)
        df_kpi.to_excel(writer, sheet_name="KPI lignes", index=False)

        # KPI global (fichiers)
        kpi_data = pd.DataFrame([{
            "Fichiers ajoutés":   stats["added"],
            "Fichiers supprimés": stats["removed"],
            "Fichiers modifiés":  stats["modified"],
            "Total fichiers analysés": stats["total"]
        }])
        kpi_data.to_excel(writer, sheet_name="KPI", index=False)

        # Récup ws
        wb     = writer.book
        ws_sum = writer.sheets["Synthèse"]
        ws_patch = writer.sheets["Patch"]
        ws_det = writer.sheets["Détails modifs"]
        ws_kpi = writer.sheets["KPI"]
        ws_kpil = writer.sheets["KPI lignes"]

        # Geler la première ligne
        for ws in (ws_sum, ws_patch, ws_det, ws_kpi, ws_kpil):
            ws.freeze_panes(1, 0)

        # Largeurs colonnes
        ws_sum.set_column(0, 0, 40)
        ws_sum.set_column(1, 1, 12)
        ws_sum.set_column(2, 3, 14)
        ws_sum.set_column(4, 13, 24)

        ws_patch.set_column(0, 0, 40)
        ws_patch.set_column(1, 1, 120)

        ws_det.set_column(0, 0, 40)   # Fichier
        ws_det.set_column(1, 1, 18)   # Type de changement
        ws_det.set_column(2, 3, 12)   # OLD/NEW lignes
        ws_det.set_column(4, 5, 100)  # Extraits OLD/NEW

        ws_kpi.set_column(0, 3, 24)

        ws_kpil.set_column(0, 0, 40)  # Fichier
        ws_kpil.set_column(1, 1, 14)  # Statut
        ws_kpil.set_column(2, 7, 22)  # KPI colonnes

        # Formats
        fmt_header = wb.add_format({"bold": True, "bg_color": "#D9D9D9"})
        for ws in (ws_sum, ws_patch, ws_det, ws_kpi, ws_kpil):
            ws.set_row(0, None, fmt_header)

        fmt_wrap   = wb.add_format({"text_wrap": True, "valign": "top"})
        fmt_red    = wb.add_format({"font_color": "#9C0006"})                 # suppression/remplacement
        fmt_green  = wb.add_format({"font_color": "#006100", "bold": True})   # AJOUT (vert + GRAS)

        # ---- Coloration intra-cellule des sous-chaînes dans "Détails modifs" ----
        headers = list(df_details.columns)
        if "Extrait OLD (avant)" in headers and "Extrait NEW (après)" in headers:
            col_old = headers.index("Extrait OLD (avant)")
            col_new = headers.index("Extrait NEW (après)")

            for row_idx, (_, r) in enumerate(df_details.iterrows(), start=1):
                old_txt = r.get("Extrait OLD (avant)", "") or ""
                new_txt = r.get("Extrait NEW (après)", "") or ""

                args_old = build_rich_args_from_diff(old_txt, new_txt, fmt_red,   side="old")
                args_new = build_rich_args_from_diff(old_txt, new_txt, fmt_green, side="new")

                # write_rich_string(row, col, *args, cell_format) si au moins un fragment formaté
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

        # === Ligne TOTAL en bas de "KPI lignes" ===
        last_row = len(df_kpi) + 1  # +1 car header en ligne 1
        if len(df_kpi) > 0:
            fmt_total = wb.add_format({"bold": True})
            ws_kpil.write(last_row, 0, "TOTAL", fmt_total)   # Col A
            ws_kpil.write(last_row, 1, "", fmt_total)        # Col B (Statut vide)
            # Sommes des colonnes numériques (C->H = 2..7 en 0-based)
            for col in range(2, 8):
                col_letter = chr(ord('A') + col)
                formula = f"=SUM({col_letter}2:{col_letter}{len(df_kpi)+1})"
                ws_kpil.write_formula(last_row, col, formula, fmt_total)

# ------ GUI ------
class DiffApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Analyse changements C/H — PFE Hamza")
        self.geometry("780x520")
        self.resizable(False, False)

        self.old_dir  = tk.StringVar()
        self.new_dir  = tk.StringVar()
        self.out_file = tk.StringVar(value="rapport_diff.xlsx")
        self.ignore_noise = tk.BooleanVar(value=True)  # ignorer commentaires/espaces/lignes vides

        self.create_widgets()

    def create_widgets(self):
        pad = {"padx": 10, "pady": 8}
        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, **pad)

        # Ancienne version
        ttk.Label(frm, text="Dossier version ancienne:").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.old_dir, width=70).grid(row=1, column=0, columnspan=2, sticky="we")
        ttk.Button(frm, text="Parcourir…", command=self.pick_old).grid(row=1, column=2)

        # Nouvelle version
        ttk.Label(frm, text="Dossier version nouvelle:").grid(row=2, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.new_dir, width=70).grid(row=3, column=0, columnspan=2, sticky="we")
        ttk.Button(frm, text="Parcourir…", command=self.pick_new).grid(row=3, column=2)

        # Fichier de sortie
        ttk.Label(frm, text="Fichier Excel de sortie (.xlsx):").grid(row=4, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.out_file, width=50).grid(row=5, column=0, sticky="we")
        ttk.Button(frm, text="Changer…", command=self.pick_out).grid(row=5, column=1, sticky="w")

        # Options
        ttk.Checkbutton(frm, text="Ignorer commentaires/espaces/lignes vides (recommandé)",
                        variable=self.ignore_noise).grid(row=6, column=0, columnspan=3, sticky="w")

        # Progression
        self.progress = ttk.Progressbar(frm, orient="horizontal", mode="determinate", length=600)
        self.progress.grid(row=7, column=0, columnspan=3, sticky="we", pady=(18, 6))
        self.status = ttk.Label(frm, text="En attente.")
        self.status.grid(row=8, column=0, columnspan=3, sticky="w")

        # Bouton lancer
        ttk.Button(frm, text="Analyser et générer Excel", command=self.run_analysis).grid(row=9, column=0, columnspan=3, pady=(12, 0))

        for i in range(3):
            frm.grid_columnconfigure(i, weight=1)

    def pick_old(self):
        d = filedialog.askdirectory(title="Choisir le dossier de la version ancienne")
        if d: self.old_dir.set(d)

    def pick_new(self):
        d = filedialog.askdirectory(title="Choisir le dossier de la version nouvelle")
        if d: self.new_dir.set(d)

    def pick_out(self):
        f = filedialog.asksaveasfilename(
            title="Choisir le fichier Excel de sortie",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")]
        )
        if f: self.out_file.set(f)

    def update_progress(self, done, total):
        self.progress["maximum"] = max(total, 1)
        self.progress["value"] = done
        self.status.config(text=f"Analyse… {done}/{total}")
        self.update_idletasks()

    def run_analysis(self):
        old_dir = self.old_dir.get().strip()
        new_dir = self.new_dir.get().strip()
        out_file = self.out_file.get().strip()
        ignore_noise = self.ignore_noise.get()

        if not old_dir or not os.path.isdir(old_dir):
            messagebox.showerror("Erreur", "Veuillez sélectionner un dossier VALIDE pour la version ancienne.")
            return
        if not new_dir or not os.path.isdir(new_dir):
            messagebox.showerror("Erreur", "Veuillez sélectionner un dossier VALIDE pour la version nouvelle.")
            return
        if not out_file.lower().endswith(".xlsx"):
            messagebox.showerror("Erreur", "Le fichier de sortie doit se terminer par .xlsx.")
            return

        try:
            self.status.config(text="Analyse en cours…")
            rows, patches, details, added_count, removed_count, modified_count, file_kpis = analyze_dirs(
                old_dir, new_dir, progress_cb=self.update_progress, ignore_noise=ignore_noise
            )
            total_files = len(list_files(old_dir) | list_files(new_dir))  # union correcte

            stats = {
                "added": added_count,
                "removed": removed_count,
                "modified": modified_count,
                "total": total_files
            }

            write_excel_xlsxwriter(out_file, rows, patches, details, stats, file_kpis, colorize=True)
            self.status.config(text=f"Terminé. Rapport écrit: {out_file}")
            messagebox.showinfo("Succès", f"Rapport généré:\n{out_file}\n"
                                   f"Fichiers analysés: {total_files}\n"
                                   f"Ajoutés: {added_count}  •  Supprimés: {removed_count}  •  Modifiés: {modified_count}")
        except Exception as e:
            messagebox.showerror("Erreur", f"Une erreur est survenue:\n{e}")

# ------ Entrée ------
def main():
    app = DiffApp()
    app.mainloop()

if __name__ == "__main__":
    main()
