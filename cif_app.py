#!/usr/bin/env python3
"""
cif_app.py
==========
A simple two-step desktop window for the CIF pipeline — no command line needed.

Step 1: pick your source export -> builds CIF_Data_Template.xlsx
Step 2: pick your (manually edited) data file -> generates CIF PDFs

Wraps the same scripts you already use:
  - build_template_from_source.py
  - generate_cif_overlay.py

Run with:  python cif_app.py
(Needs those two .py files, plus cif_background.png, in the same folder.)
"""

import io
import sys
import traceback
import webbrowser
from pathlib import Path
from types import SimpleNamespace

import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

def _app_dir() -> Path:
    """Folder where the running exe (or script) actually lives — used for the
    user's own files (data sheet, output PDFs), which must live outside any
    PyInstaller temp-extraction folder."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _resource_path(name: str) -> Path:
    """Path to a read-only resource bundled INTO the exe (e.g. the background
    image). Falls back to the script folder when not frozen."""
    if getattr(sys, "frozen", False):
        base = Path(getattr(sys, "_MEIPASS", _app_dir()))
    else:
        base = Path(__file__).resolve().parent
    return base / name


APP_DIR = _app_dir()
sys.path.insert(0, str(Path(__file__).resolve().parent))

import build_template_from_source as btfs
import generate_cif_overlay as gco


class CIFApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("CIF Management System — IVD, WHO Cox's Bazar")
        self.geometry("760x620")
        self.resizable(True, True)

        self._build_widgets()
        self._autodetect_defaults()

    # ------------------------------------------------------------------
    def _build_widgets(self):
        pad = {"padx": 10, "pady": 8}

        # ---- Step 1 ----
        s1 = ttk.LabelFrame(self, text="Step 1 — Build CIF_Data_Template.xlsx from your source export")
        s1.pack(fill="x", **pad)
        ttk.Label(
            s1,
            text="Pick your source export file. This builds a complete, ready-to-fill\n"
                 "CIF_Data_Template.xlsx from it (headers, dropdowns, and mapped data).",
            justify="left",
        ).pack(anchor="w", padx=8, pady=(6, 4))
        ttk.Button(s1, text="Choose Source File and Build Template...",
                   command=self.build_from_source).pack(fill="x", padx=8, pady=(0, 8))

        # ---- Step 2 ----
        s2 = ttk.LabelFrame(self, text="Step 2 — Generate CIF PDFs from your completed data file")
        s2.pack(fill="x", **pad)
        ttk.Label(
            s2,
            text="After filling in the Case ID / Outbreak ID fields (and anything else)\n"
                 "in CIF_Data_Template.xlsx, choose that file here to generate PDFs.",
            justify="left",
        ).pack(anchor="w", padx=8, pady=(6, 4))

        file_row = ttk.Frame(s2)
        file_row.pack(fill="x", padx=8, pady=2)
        ttk.Label(file_row, text="Data file:", width=10).pack(side="left")
        self.excel_path = tk.StringVar()
        ttk.Entry(file_row, textvariable=self.excel_path).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(file_row, text="Browse...", command=self._browse_excel).pack(side="left")

        mode_row = ttk.Frame(s2)
        mode_row.pack(fill="x", padx=8, pady=(6, 2))
        self.mode_var = tk.StringVar(value="all")
        ttk.Radiobutton(mode_row, text="All cases in the sheet", variable=self.mode_var, value="all",
                         command=self._update_mode).grid(row=0, column=0, sticky="w", pady=2)
        ttk.Radiobutton(mode_row, text="A single Case ID:", variable=self.mode_var, value="single",
                         command=self._update_mode).grid(row=1, column=0, sticky="w", pady=2)
        self.case_id_entry = ttk.Entry(mode_row, width=22)
        self.case_id_entry.grid(row=1, column=1, sticky="w", padx=6)
        ttk.Label(mode_row, text="e.g. 10-24-2026-3", foreground="gray").grid(row=1, column=2, sticky="w")

        ttk.Radiobutton(mode_row, text="Case ID range:", variable=self.mode_var, value="range",
                         command=self._update_mode).grid(row=2, column=0, sticky="w", pady=2)
        range_frame = ttk.Frame(mode_row)
        range_frame.grid(row=2, column=1, columnspan=2, sticky="w", padx=6)
        self.id_from_entry = ttk.Entry(range_frame, width=16)
        self.id_from_entry.pack(side="left")
        ttk.Label(range_frame, text=" to ").pack(side="left")
        self.id_to_entry = ttk.Entry(range_frame, width=16)
        self.id_to_entry.pack(side="left")
        ttk.Label(range_frame, text=" e.g. 10-24-2026-1 to 10-24-2026-15",
                  foreground="gray").pack(side="left")

        out_row = ttk.Frame(s2)
        out_row.pack(fill="x", padx=8, pady=(6, 2))
        ttk.Label(out_row, text="Save PDFs to:", width=12).pack(side="left")
        self.outdir_path = tk.StringVar()
        ttk.Entry(out_row, textvariable=self.outdir_path).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(out_row, text="Browse...", command=self._browse_outdir).pack(side="left")

        ttk.Button(s2, text="Generate PDFs", command=self.generate_pdfs).pack(fill="x", padx=8, pady=8)

        self._update_mode()

        # ---- Footer: organisation + About button ----
        footer = ttk.Frame(self)
        footer.pack(side="bottom", fill="x", padx=10, pady=(0, 8))
        ttk.Label(footer, text="IVD, WHO Cox's Bazar", foreground="gray").pack(side="left")
        ttk.Button(footer, text="About", command=self.show_about).pack(side="right")

        # ---- Log box ----
        s3 = ttk.LabelFrame(self, text="Log")
        s3.pack(fill="both", expand=True, **pad)
        self.log_box = scrolledtext.ScrolledText(s3, height=10, wrap="word")
        self.log_box.pack(fill="both", expand=True, padx=6, pady=6)


    def show_about(self):
        win = tk.Toplevel(self)
        win.title("About")
        win.resizable(False, False)
        win.transient(self)
        frm = ttk.Frame(win, padding=20)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="CIF Management System", font=("Segoe UI", 12, "bold")).pack(anchor="w")
        ttk.Label(frm, text="Version 2").pack(anchor="w", pady=(2, 10))
        ttk.Label(frm, text="Developed by Dr Masud").pack(anchor="w")
        ttk.Label(frm, text="IVD, WHO Cox's Bazar").pack(anchor="w", pady=(0, 10))
        ttk.Label(frm, text="For any feedback, please contact:").pack(anchor="w")
        email = tk.Label(frm, text="mdhaque@who.int", fg="blue", cursor="hand2",
                         font=("Segoe UI", 9, "underline"))
        email.pack(anchor="w")
        email.bind("<Button-1>", lambda e: webbrowser.open("mailto:mdhaque@who.int"))
        ttk.Button(frm, text="OK", command=win.destroy).pack(anchor="e", pady=(14, 0))
        win.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - win.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - win.winfo_height()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.grab_set()
        win.focus_set()

    def _browse_excel(self):
        path = filedialog.askopenfilename(initialdir=str(APP_DIR), filetypes=[("Excel files", "*.xlsx")])
        if path:
            self.excel_path.set(path)

    def _browse_outdir(self):
        path = filedialog.askdirectory(initialdir=str(APP_DIR))
        if path:
            self.outdir_path.set(path)

    def _update_mode(self):
        mode = self.mode_var.get()
        self.case_id_entry.configure(state="normal" if mode == "single" else "disabled")
        state = "normal" if mode == "range" else "disabled"
        self.id_from_entry.configure(state=state)
        self.id_to_entry.configure(state=state)

    def _autodetect_defaults(self):
        excel = APP_DIR / "CIF_Data_Template.xlsx"
        if excel.exists():
            self.excel_path.set(str(excel))
        self.outdir_path.set(str(APP_DIR / "generated_cifs"))

    def log(self, text):
        self.log_box.insert(tk.END, text.rstrip() + "\n")
        self.log_box.see(tk.END)
        self.update_idletasks()

    # ------------------------------------------------------------------
    # Step 1
    # ------------------------------------------------------------------
    def build_from_source(self):
        source = filedialog.askopenfilename(
            title="Select your source export file", initialdir=str(APP_DIR),
            filetypes=[("Excel files", "*.xlsx")])
        if not source:
            return
        output = filedialog.asksaveasfilename(
            title="Save the new template as", initialdir=str(APP_DIR),
            initialfile="CIF_Data_Template.xlsx", defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")])
        if not output:
            return
        try:
            rows = btfs.read_source_rows(Path(source))
            wb = btfs.build_workbook(rows)
            wb.save(output)
            self.log(f"Step 1 done: built '{output}' with {len(rows)} row(s) from '{source}'.")
            self.log("Now open that file, fill in the Case ID / Outbreak ID fields (and anything "
                      "else you need), save it, then use Step 2 below.")
            self.excel_path.set(output)
            messagebox.showinfo(
                "Template built",
                f"Built CIF_Data_Template.xlsx with {len(rows)} row(s).\n\n"
                "Next: open it, fill in the Case ID / Outbreak ID fields, save it, "
                "then use Step 2 to generate PDFs.",
            )
        except Exception as e:
            self.log(f"ERROR: {e}\n{traceback.format_exc()}")
            messagebox.showerror("Error", str(e))

    # ------------------------------------------------------------------
    # Step 2
    # ------------------------------------------------------------------
    def generate_pdfs(self):
        excel = self.excel_path.get().strip()
        background = str(_resource_path("cif_background.png"))
        outdir = self.outdir_path.get().strip() or str(APP_DIR / "generated_cifs")

        if not excel or not Path(excel).exists():
            messagebox.showwarning("Missing file", "Please choose your completed data (Excel) file.")
            return
        if not Path(background).exists():
            messagebox.showerror(
                "Missing background image",
                "cif_background.png wasn't found next to this app. Make sure it's in the "
                "same folder as cif_app.py.",
            )
            return

        mode = self.mode_var.get()
        args = SimpleNamespace(excel=excel, background=background, outdir=outdir,
                                case_id=None, all=False, case_range=None, date_range=None)
        if mode == "all":
            args.all = True
        elif mode == "single":
            case_id = self.case_id_entry.get().strip()
            if not case_id:
                messagebox.showwarning("Missing Case ID", "Enter a Case ID, e.g. 10-24-2026-3")
                return
            args.case_id = case_id
        else:
            id1 = self.id_from_entry.get().strip()
            id2 = self.id_to_entry.get().strip()
            if not id1 or not id2:
                messagebox.showwarning("Missing Case IDs",
                                       "Enter both a starting and ending Case ID,\n"
                                       "e.g. 10-24-2026-1 to 10-24-2026-15")
                return
            args.case_range = [id1, id2]

        buf = io.StringIO()
        old_stdout = sys.stdout
        sys.stdout = buf
        try:
            gco.generate(args)
        except SystemExit as e:
            self.log(str(e))
        except Exception as e:
            self.log(f"ERROR: {e}\n{traceback.format_exc()}")
        finally:
            sys.stdout = old_stdout

        output = buf.getvalue()
        if output:
            self.log(output)
        messagebox.showinfo("Done", "PDF generation finished — see the log for details.")


if __name__ == "__main__":
    app = CIFApp()
    app.mainloop()
