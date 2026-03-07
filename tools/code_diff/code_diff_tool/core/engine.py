from typing import Any, Callable, Dict, List, Optional, Tuple

from .fs import list_files, read_all_files
from .normalize import normalize_code_for_diff, remove_comments_only
from .symbols import extract_symbols
from .diffing import unified_diff, line_counts_from_unified, build_change_blocks_filtered
from .metrics import kpi_lines_raw, kpi_lines_normalized

def analyze_dirs(
    old_dir: str,
    new_dir: str,
    progress_cb: Optional[Callable[[int, int], None]] = None,
    ignore_noise: bool = True,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, str]], List[Dict[str, str]], Dict[str, int], List[Dict[str, Any]]]:
    old_set = list_files(old_dir)
    new_set = list_files(new_dir)

    added_files   = sorted(new_set - old_set)
    removed_files = sorted(old_set - new_set)
    common_files  = sorted(old_set & new_set)

    # ---- Cache reads (speed) ----
    old_cache = read_all_files(old_dir, set(removed_files) | set(common_files))
    new_cache = read_all_files(new_dir, set(added_files) | set(common_files))

    rows: List[Dict[str, Any]] = []
    patches: List[Dict[str, str]] = []
    details: List[Dict[str, str]] = []
    file_kpis: List[Dict[str, Any]] = []

    total = len(added_files) + len(removed_files) + len(common_files)
    done = 0

    def tick():
        nonlocal done
        done += 1
        if progress_cb:
            progress_cb(done, max(total, 1))

    # Added
    for rel in added_files:
        new_lines_raw = new_cache.get(rel, [])
        syms_new = extract_symbols(remove_comments_only(new_lines_raw))

        added_lines = len([l for l in normalize_code_for_diff(new_lines_raw) if l.strip()]) if ignore_noise else len([l for l in new_lines_raw if l.strip()])

        rows.append({
            "Fichier": rel, "Statut": "AJOUTÉ",
            "Lignes ajoutées": added_lines,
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
        diff_text = "\n".join([f"--- {rel} ---"] + ["+" + l.rstrip("\n") for l in patch_lines] + [""])
        patches.append({"Fichier": rel, "Patch unifié": diff_text})

        details.append({
            "Fichier": rel,
            "Type de changement": "AJOUT",
            "OLD lignes": "",
            "NEW lignes": f"1-{len(new_lines_raw)}" if new_lines_raw else "",
            "Extrait OLD (avant)": "",
            "Extrait NEW (après)": "".join(new_lines_raw).rstrip("\n")
        })

        kpi = {"Fichier": rel, "Statut": "AJOUTÉ"}
        kpi.update(kpi_lines_raw(None, new_lines_raw))
        kpi.update(kpi_lines_normalized(None, new_lines_raw))
        file_kpis.append(kpi)

        tick()

    # Removed
    for rel in removed_files:
        old_lines_raw = old_cache.get(rel, [])
        syms_old = extract_symbols(remove_comments_only(old_lines_raw))

        removed_lines = len([l for l in normalize_code_for_diff(old_lines_raw) if l.strip()]) if ignore_noise else len([l for l in old_lines_raw if l.strip()])

        rows.append({
            "Fichier": rel, "Statut": "SUPPRIMÉ",
            "Lignes ajoutées": 0,
            "Lignes supprimées": removed_lines,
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
        diff_text = "\n".join([f"--- {rel} ---"] + ["-" + l.rstrip("\n") for l in patch_lines] + [""])
        patches.append({"Fichier": rel, "Patch unifié": diff_text})

        details.append({
            "Fichier": rel,
            "Type de changement": "SUPPRESSION",
            "OLD lignes": f"1-{len(old_lines_raw)}" if old_lines_raw else "",
            "NEW lignes": "",
            "Extrait OLD (avant)": "".join(old_lines_raw).rstrip("\n"),
            "Extrait NEW (après)": ""
        })

        kpi = {"Fichier": rel, "Statut": "SUPPRIMÉ"}
        kpi.update(kpi_lines_raw(old_lines_raw, None))
        kpi.update(kpi_lines_normalized(old_lines_raw, None))
        file_kpis.append(kpi)

        tick()

    # Modified
    modified_count = 0
    for rel in common_files:
        old_lines_raw = old_cache.get(rel, [])
        new_lines_raw = new_cache.get(rel, [])

        old_cmp = normalize_code_for_diff(old_lines_raw) if ignore_noise else old_lines_raw
        new_cmp = normalize_code_for_diff(new_lines_raw) if ignore_noise else new_lines_raw

        if old_cmp == new_cmp:
            tick()
            continue

        modified_count += 1

        diff = unified_diff(old_cmp, new_cmp)
        counts = line_counts_from_unified(diff)

        syms_old = extract_symbols(remove_comments_only(old_lines_raw))
        syms_new = extract_symbols(remove_comments_only(new_lines_raw))

        rows.append({
            "Fichier": rel, "Statut": "MODIFIÉ",
            "Lignes ajoutées": counts["added"],
            "Lignes supprimées": counts["removed"],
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

        patch_text = "\n".join([f"--- {rel} ---"] + diff + [""])
        patches.append({"Fichier": rel, "Patch unifié": patch_text})

        details.extend(build_change_blocks_filtered(
            old_lines_raw, new_lines_raw, rel,
            normalize_fn=normalize_code_for_diff
        ))

        kpi = {"Fichier": rel, "Statut": "MODIFIÉ"}
        kpi.update(kpi_lines_raw(old_lines_raw, new_lines_raw))
        kpi.update(kpi_lines_normalized(old_lines_raw, new_lines_raw))
        file_kpis.append(kpi)

        tick()

    stats = {
        "added": len(added_files),
        "removed": len(removed_files),
        "modified": modified_count,
        "total": len(old_set | new_set),
    }

    return rows, patches, details, stats, file_kpis