import argparse
import logging
import tempfile
import os

from .logging_setup import setup_logging
from .conversion import check_environment, can_convert_doc_files, convert_to_docx
from .parser import parse_spec
from .diff_engine import diff_hlrs, diff_global_vars
from .export_excel import write_excel_with_hlr_rich
from .parser import load_profile  # if you already created this during profile JSON refactor

def main():
    ap = argparse.ArgumentParser(description="SRD Diff Tool (CLI)")
    ap.add_argument("--old", required=True, help="Old spec file (.doc/.docm/.docx)")
    ap.add_argument("--new", required=True, help="New spec file (.doc/.docm/.docx)")
    ap.add_argument("--out", required=True, help="Output Excel (.xlsx)")
    ap.add_argument("--profile", default=None, help="Profile JSON path (optional)")
    ap.add_argument("--log-level", default="INFO", choices=["DEBUG","INFO","WARNING","ERROR"], help="Logging level")
    args = ap.parse_args()

    old_path = args.old
    new_path = args.new
    out_xlsx = args.out

    level = getattr(logging, args.log_level, logging.INFO)
    logger, log_path = setup_logging(out_xlsx, level=level)
    logger.info("CLI run: old='%s' new='%s' out='%s'", old_path, new_path, out_xlsx)

    if not os.path.isfile(old_path):
        raise SystemExit(f"Old file not found: {old_path}")
    if not os.path.isfile(new_path):
        raise SystemExit(f"New file not found: {new_path}")
    if not out_xlsx.lower().endswith(".xlsx"):
        raise SystemExit("Output must end with .xlsx")

    env = check_environment()
    if (old_path.lower().endswith(".doc") or new_path.lower().endswith(".doc")) and not can_convert_doc_files(env):
        raise SystemExit("Preflight failed: .doc selected but no converter available (LibreOffice or Word COM).")

    profile = load_profile(args.profile) if args.profile else load_profile(None)

    try:
        with tempfile.TemporaryDirectory() as tmp:
            old_docx = convert_to_docx(old_path, tmp)
            new_docx = convert_to_docx(new_path, tmp)
            logger.info("Converted: old='%s' new='%s'", old_docx, new_docx)

            old_hlrs, old_gin, old_gout = parse_spec(old_docx, profile=profile)
            new_hlrs, new_gin, new_gout = parse_spec(new_docx, profile=profile)

            df_hlr, df_in, df_out, hlr_text_pairs = diff_hlrs(old_hlrs, new_hlrs)
            df_gin = diff_global_vars(old_gin, new_gin)
            df_gout = diff_global_vars(old_gout, new_gout)

            write_excel_with_hlr_rich(out_xlsx, df_hlr, df_in, df_out, df_gin, df_gout, hlr_text_pairs)

        logger.info("Done. Excel=%s Log=%s", out_xlsx, log_path)
    except Exception as e:
        logger.exception("CLI failed: %s", e)
        raise

if __name__ == "__main__":
    main()