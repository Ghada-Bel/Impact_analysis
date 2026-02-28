import os
import tempfile
import logging
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from .logging_setup import setup_logging
from .conversion import check_environment, can_convert_doc_files, convert_to_docx
from .parser import parse_spec
from .diff_engine import diff_hlrs, diff_global_vars
from .export_excel import write_excel_with_hlr_rich

class SpecDiffApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Diff Spécifications HLR (DOC/DOCM/DOCX) — PFE Hamza")
        self.geometry("900x390")
        self.resizable(False, False)

        self.old_file  = tk.StringVar()
        self.new_file  = tk.StringVar()
        self.out_xlsx  = tk.StringVar(value="diff_specs.xlsx")

        self.create_widgets()

    def create_widgets(self):
        pad = {"padx": 10, "pady": 6}
        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, **pad)

        ttk.Label(frm, text="Ancienne spécification (.doc/.docm/.docx):").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.old_file, width=80).grid(row=1, column=0, columnspan=2, sticky="we")
        ttk.Button(frm, text="Parcourir…", command=self.pick_old).grid(row=1, column=2)

        ttk.Label(frm, text="Nouvelle spécification (.doc/.docm/.docx):").grid(row=2, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.new_file, width=80).grid(row=3, column=0, columnspan=2, sticky="we")
        ttk.Button(frm, text="Parcourir…", command=self.pick_new).grid(row=3, column=2)

        ttk.Label(frm, text="Fichier Excel de sortie (.xlsx):").grid(row=4, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.out_xlsx, width=60).grid(row=5, column=0, sticky="we")
        ttk.Button(frm, text="Changer…", command=self.pick_out).grid(row=5, column=1, sticky="w")

        # ---- Environment status (preflight) ----
        env_frame = ttk.LabelFrame(frm, text="Environment (preflight)")
        env_frame.grid(row=6, column=0, columnspan=3, sticky="we", pady=(8, 0))

        self.env_var = tk.StringVar(value="Not checked yet")
        ttk.Label(env_frame, textvariable=self.env_var, justify="left").grid(row=0, column=0, sticky="w", padx=8, pady=6)

        self.refresh_environment_status()

        self.status = ttk.Label(frm, text="Prêt.")
        self.status.grid(row=7, column=0, columnspan=3, sticky="w", pady=(12,2))

        ttk.Button(frm, text="Lancer la comparaison et générer Excel", command=self.run)\
            .grid(row=8, column=0, columnspan=3, pady=(8,0))

        for i in range(3):
            frm.grid_columnconfigure(i, weight=1)

    def refresh_environment_status(self):
        env = check_environment()
        lines = [
            f"OS: {env['os']}",
            f"Python: {env['python']}",
            f"LibreOffice: {env['libreoffice_ok']} | {env['libreoffice_msg']}",
            f"Word COM: {env['word_com_ok']} | {env['word_com_msg']}",
        ]
        self.env_var.set("\n".join(lines))

    def pick_old(self):
        f = filedialog.askopenfilename(title="Choisir l'ancienne spécification", filetypes=[("Word", "*.doc *.docx *.docm")])
        if f: self.old_file.set(f)

    def pick_new(self):
        f = filedialog.askopenfilename(title="Choisir la nouvelle spécification", filetypes=[("Word", "*.doc *.docm *.docx")])
        if f: self.new_file.set(f)

    def pick_out(self):
        f = filedialog.asksaveasfilename(title="Enregistrer le rapport Excel", defaultextension=".xlsx",
                                         filetypes=[("Excel Workbook", "*.xlsx")])
        if f: self.out_xlsx.set(f)

    def run(self):
        old_path = self.old_file.get().strip()
        new_path = self.new_file.get().strip()
        out_xlsx = self.out_xlsx.get().strip()

        self.refresh_environment_status()
        env = check_environment()

        if (old_path.lower().endswith(".doc") or new_path.lower().endswith(".doc")) and not can_convert_doc_files(env):
            messagebox.showerror(
                "Preflight failed",
                "You selected a .doc file but no converter is available.\n\n"
                "Install LibreOffice (recommended) or install Microsoft Word + pywin32.\n"
                "LibreOffice status: " + env["libreoffice_msg"]
            )
            return

        if not (old_path and os.path.isfile(old_path)):
            messagebox.showerror("Erreur", "Fichier ancien invalide."); return
        if not (new_path and os.path.isfile(new_path)):
            messagebox.showerror("Erreur", "Fichier nouveau invalide."); return
        if not out_xlsx.lower().endswith(".xlsx"):
            messagebox.showerror("Erreur", "Le rapport doit se terminer par .xlsx."); return

        logger, log_path = setup_logging(out_xlsx, level=logging.INFO)
        logger.info("Running with old='%s', new='%s', out='%s'", old_path, new_path, out_xlsx)

        try:
            self.status.config(text="Conversion et parsing en cours…"); self.update_idletasks()
            with tempfile.TemporaryDirectory() as tmp:
                old_docx = convert_to_docx(old_path, tmp)
                new_docx = convert_to_docx(new_path, tmp)
                logger.info("Converted: old='%s', new='%s'", old_docx, new_docx)

                old_hlrs, old_gin, old_gout = parse_spec(old_docx)
                new_hlrs, new_gin, new_gout = parse_spec(new_docx)

                logger.info(
                    "HLR counts: old=%d, new=%d; global IN old/new=%d/%d; global OUT old/new=%d/%d",
                    len(old_hlrs), len(new_hlrs),
                    len(old_gin), len(new_gin),
                    len(old_gout), len(new_gout)
                )

                self.status.config(text="Calcul des différences…"); self.update_idletasks()
                df_hlr, df_in, df_out, hlr_text_pairs = diff_hlrs(old_hlrs, new_hlrs)
                df_gin = diff_global_vars(old_gin, new_gin)
                df_gout = diff_global_vars(old_gout, new_gout)

                logger.info(
                    "Diff sizes: HLR=%d, IN=%d, OUT=%d, GIN=%d, GOUT=%d, TXT=%d",
                    len(df_hlr), len(df_in), len(df_out), len(df_gin), len(df_gout), len(hlr_text_pairs)
                )

                self.status.config(text="Écriture Excel…"); self.update_idletasks()
                write_excel_with_hlr_rich(out_xlsx, df_hlr, df_in, df_out, df_gin, df_gout, hlr_text_pairs)

            self.status.config(text=f"Terminé. Rapport: {out_xlsx}")
            messagebox.showinfo("Succès", f"Rapport généré:\n{out_xlsx}\nLog:\n{log_path}")

        except Exception as e:
            logger.exception("Unhandled exception: %s", e)
            messagebox.showerror("Erreur", f"Une erreur est survenue:\n{e}\nVoir le log:\n{log_path}")
