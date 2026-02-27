import os
import shutil
import subprocess
import platform
from typing import Optional, Tuple, Dict

from docx import Document

from .logging_setup import logger

def find_exe(name: str) -> Optional[str]:
    return shutil.which(name)

# =================== Preflight Checks ====================

def _find_soffice_windows_fallback() -> Optional[str]:
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
    return None

def detect_libreoffice() -> Tuple[bool, Optional[str], str]:
    soffice = find_exe("soffice") or find_exe("libreoffice")
    if not soffice and platform.system().lower().startswith("win"):
        soffice = _find_soffice_windows_fallback()

    if not soffice:
        return (False, None, "LibreOffice (soffice) not found")

    try:
        out = subprocess.check_output([soffice, "--version"], stderr=subprocess.STDOUT, text=True, timeout=5)
        msg = " ".join(out.split())
    except Exception:
        msg = "LibreOffice found (version unavailable)"
    return (True, soffice, msg)

def detect_word_com() -> Tuple[bool, str]:
    if not platform.system().lower().startswith("win"):
        return (False, "Not Windows")
    try:
        import win32com.client  # noqa: F401
        return (True, "pywin32 available (Word COM possible)")
    except Exception:
        return (False, "pywin32 not installed (Word COM unavailable)")

def check_environment() -> Dict[str, str]:
    lo_ok, lo_path, lo_msg = detect_libreoffice()
    word_ok, word_msg = detect_word_com()
    return {
        "os": platform.platform(),
        "python": platform.python_version(),
        "libreoffice_ok": str(lo_ok),
        "libreoffice_path": lo_path or "",
        "libreoffice_msg": lo_msg,
        "word_com_ok": str(word_ok),
        "word_com_msg": word_msg,
    }

def can_convert_doc_files(env: Dict[str, str]) -> bool:
    lo_ok = (env.get("libreoffice_ok") == "True")
    word_ok = (env.get("word_com_ok") == "True")
    return lo_ok or word_ok

# =================== Conversion ====================

def _convert_with_libreoffice(soffice_path: str, src_path: str, workdir: str) -> Optional[str]:
    """
    Convert a Word file to docx using LibreOffice headless.
    Returns output docx path if successful, else None.
    """
    try:
        subprocess.check_call(
            [soffice_path, "--headless", "--convert-to", "docx", "--outdir", workdir, src_path],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
        )
        out = os.path.join(workdir, os.path.splitext(os.path.basename(src_path))[0] + ".docx")
        return out if os.path.isfile(out) else None
    except Exception as e:
        logger.warning("LibreOffice conversion failed for %s: %s", src_path, e)
        return None

def _convert_with_word_com(src_path: str, workdir: str) -> Optional[str]:
    """
    Convert to docx using Microsoft Word COM (Windows + Word installed + pywin32).
    Returns output docx path if successful, else None.
    """
    if not platform.system().lower().startswith("win"):
        return None
    try:
        import win32com.client as win32
        word = win32.Dispatch("Word.Application")
        word.Visible = False

        abs_src = os.path.abspath(src_path)
        out = os.path.join(workdir, os.path.splitext(os.path.basename(src_path))[0] + ".docx")

        doc = word.Documents.Open(abs_src)
        wdFormatXMLDocument = 12
        doc.SaveAs(out, FileFormat=wdFormatXMLDocument)
        doc.Close(False)
        word.Quit()

        return out if os.path.isfile(out) else None
    except Exception as e:
        logger.warning("Word COM conversion failed for %s: %s", src_path, e)
        return None 

def convert_to_docx(src_path: str, workdir: str) -> str:
    ext = os.path.splitext(src_path)[1].lower()

    if ext == ".docx":
        return src_path

    if ext == ".docm":
        # Fast path: if python-docx can open it, keep it (works for many docm files)
        try:
            _ = Document(src_path)
            return src_path
        except Exception:
            pass

        # Safer path: convert docm -> docx (avoid "copy rename" which can corrupt parsing)
        soffice = find_exe("soffice") or find_exe("libreoffice") or _find_soffice_windows_fallback()
        if soffice:
            out = _convert_with_libreoffice(soffice, src_path, workdir)
            if out:
                return out

        out = _convert_with_word_com(src_path, workdir)
        if out:
            return out

        raise RuntimeError("Conversion .docm -> .docx impossible (LibreOffice/Word non disponibles).")
    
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
