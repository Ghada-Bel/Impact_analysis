import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from ..core.engine import analyze_dirs
from ..report.excel_writer import write_excel

class DiffApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Analyse changements C/H — PFE")
        self.geometry("780x520")
        self.resizable(False, False)

        self.old_dir  = tk.StringVar()
        self.new_dir  = tk.StringVar()
        self.out_file = tk.StringVar(value="rapport_diff.xlsx")
        self.ignore_noise = tk.BooleanVar(value=True)

        self._create_widgets()

    def _create_widgets(self):
        pad = {"padx": 10, "pady": 8}
        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, **pad)

        ttk.Label(frm, text="Dossier version ancienne:").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.old_dir, width=70).grid(row=1, column=0, columnspan=2, sticky="we")
        ttk.Button(frm, text="Parcourir…", command=self.pick_old).grid(row=1, column=2)

        ttk.Label(frm, text="Dossier version nouvelle:").grid(row=2, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.new_dir, width=70).grid(row=3, column=0, columnspan=2, sticky="we")
        ttk.Button(frm, text="Parcourir…", command=self.pick_new).grid(row=3, column=2)

        ttk.Label(frm, text="Fichier Excel de sortie (.xlsx):").grid(row=4, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.out_file, width=50).grid(row=5, column=0, sticky="we")
        ttk.Button(frm, text="Changer…", command=self.pick_out).grid(row=5, column=1, sticky="w")

        ttk.Checkbutton(frm, text="Ignorer commentaires/espaces/lignes vides (recommandé)",
                        variable=self.ignore_noise).grid(row=6, column=0, columnspan=3, sticky="w")

        self.progress = ttk.Progressbar(frm, orient="horizontal", mode="determinate", length=600)
        self.progress.grid(row=7, column=0, columnspan=3, sticky="we", pady=(18, 6))
        self.status = ttk.Label(frm, text="En attente.")
        self.status.grid(row=8, column=0, columnspan=3, sticky="w")

        ttk.Button(frm, text="Analyser et générer Excel", command=self.run_analysis)\
            .grid(row=9, column=0, columnspan=3, pady=(12, 0))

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
            rows, patches, details, stats, file_kpis = analyze_dirs(
                old_dir, new_dir, progress_cb=self.update_progress, ignore_noise=ignore_noise
            )
            write_excel(out_file, rows, patches, details, stats, file_kpis)
            self.status.config(text=f"Terminé. Rapport écrit: {out_file}")
            messagebox.showinfo("Succès", f"Rapport généré:\n{out_file}\n"
                                   f"Fichiers analysés: {stats['total']}\n"
                                   f"Ajoutés: {stats['added']}  •  Supprimés: {stats['removed']}  •  Modifiés: {stats['modified']}")
        except Exception as e:
            messagebox.showerror("Erreur", f"Une erreur est survenue:\n{e}")