import os
import logging
from typing import Tuple

logger = logging.getLogger("srd_diff")

def setup_logging(out_xlsx_path: str, level: int = logging.INFO) -> Tuple[logging.Logger, str]:
    """
    Configure Python logging:
    - File log next to output Excel (same folder)
    - Console log for quick debug in terminal
    Returns: (logger, log_path)
    """
    out_dir = os.path.dirname(out_xlsx_path) or os.getcwd()
    log_path = os.path.join(out_dir, "srd_diff.log")

    log = logging.getLogger("srd_diff")
    log.setLevel(level)

    # Avoid duplicate handlers if user runs multiple times in same session
    if log.handlers:
        for h in list(log.handlers):
            log.removeHandler(h)

    fmt = logging.Formatter("[%(asctime)s] %(levelname)s: %(message)s", datefmt="%Y-%m-%d %H:%M:%S")

    fh = logging.FileHandler(log_path, mode="w", encoding="utf-8")
    fh.setLevel(level)
    fh.setFormatter(fmt)
    log.addHandler(fh)

    ch = logging.StreamHandler()
    ch.setLevel(level)
    ch.setFormatter(fmt)
    log.addHandler(ch)

    log.info("SRD_Diff log started")
    log.info("Output Excel: %s", out_xlsx_path)
    log.info("Log file: %s", log_path)

    return log, log_path
