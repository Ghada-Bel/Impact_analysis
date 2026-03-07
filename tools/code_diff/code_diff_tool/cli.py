import argparse

from .core.engine import analyze_dirs
from .report.excel_writer import write_excel

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Compare two embedded C code folders and generate an Excel diff report.")
    p.add_argument("old_dir", help="Old version folder")
    p.add_argument("new_dir", help="New version folder")
    p.add_argument("-o", "--output", default="rapport_diff.xlsx", help="Output Excel path (.xlsx)")
    p.add_argument("--no-ignore-noise", action="store_true", help="Do NOT ignore comments/whitespace/empty lines")
    return p

def main():
    args = build_parser().parse_args()
    ignore_noise = not args.no_ignore_noise

    rows, patches, details, stats, file_kpis = analyze_dirs(
        args.old_dir, args.new_dir, progress_cb=None, ignore_noise=ignore_noise
    )
    write_excel(args.output, rows, patches, details, stats, file_kpis)

    print(f"[OK] Wrote: {args.output}")
    print(f"Files total={stats['total']} added={stats['added']} removed={stats['removed']} modified={stats['modified']}")

if __name__ == "__main__":
    main()