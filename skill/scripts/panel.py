# -*- coding: utf-8 -*-
"""GUI panel for batch HTS compliance audit."""

import io, os, sys, threading, tkinter as tk
from contextlib import redirect_stdout
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))
import batch_audit

FONT = ("Segoe UI", 10)
FONT_MONO = ("Cascadia Mono", 9)
NL = chr(10)
SEP = "=" * 60


class AuditPanel:
    PREFIX_FILTER = "Commodity_MID_"

    def __init__(self, root):
        self.root = root
        self.root.title("HTS Compliance Audit")
        self.root.geometry("780x560")
        self.root.minsize(620, 420)
        self.root.tk.eval("encoding system utf-8")

        style = ttk.Style()
        style.configure(".", font=FONT)
        style.configure("TButton", font=FONT)
        style.configure("TLabel", font=FONT)
        style.configure("TCheckbutton", font=FONT)
        style.configure("TLabelframe.Label", font=FONT)

        self.file_vars = {}
        self._alive = True
        self._build_ui()

    def _safe(self, fn):
        def wrapper():
            if self._alive:
                try:
                    fn()
                except tk.TclError:
                    self._alive = False
        self.root.after(0, wrapper)

    def _build_ui(self):
        toolbar = ttk.Frame(self.root, padding=5)
        toolbar.pack(fill="x", padx=5, pady=(5, 0))

        ttk.Button(toolbar, text="Select Files", command=self._pick_files).pack(side="left", padx=3)
        ttk.Button(toolbar, text="Scan Folder", command=self._pick_folder).pack(side="left", padx=3)
        ttk.Button(toolbar, text="Clear", command=self._clear_list).pack(side="left", padx=3)

        self.select_all_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(toolbar, text="All", variable=self.select_all_var,
                        command=self._toggle_all).pack(side="left", padx=15)

        ttk.Label(toolbar, text="Prefix:").pack(side="left", padx=(15, 0))
        self.prefix_var = tk.StringVar(value=self.PREFIX_FILTER)
        ttk.Entry(toolbar, textvariable=self.prefix_var, width=24, font=FONT).pack(side="left", padx=3)

        paned = ttk.PanedWindow(self.root, orient="vertical")
        paned.pack(fill="both", expand=True, padx=5, pady=5)

        list_frame = ttk.LabelFrame(paned, text="Files", padding=3)
        paned.add(list_frame, weight=1)
        self.file_listbox = tk.Listbox(list_frame, selectmode="single",
                                       exportselection=False, font=FONT)
        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=sb.set)
        self.file_listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.file_listbox.bind("<Double-Button-1>", lambda e: self._toggle_selected())

        out_frame = ttk.LabelFrame(paned, text="Log", padding=3)
        paned.add(out_frame, weight=1)
        self.output_text = tk.Text(out_frame, wrap="word", state="disabled",
                                   font=FONT_MONO, height=12)
        sb2 = ttk.Scrollbar(out_frame, orient="vertical", command=self.output_text.yview)
        self.output_text.configure(yscrollcommand=sb2.set)
        self.output_text.pack(side="left", fill="both", expand=True)
        sb2.pack(side="right", fill="y")

        bottom = ttk.Frame(self.root, padding=5)
        bottom.pack(fill="x", padx=5, pady=(0, 5))
        self.btn_start = ttk.Button(bottom, text="Start Audit", command=self._start_audit)
        self.btn_start.pack(side="right", padx=3)
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(bottom, textvariable=self.status_var).pack(side="left")

    def _pick_files(self):
        paths = filedialog.askopenfilenames(title="Select Excel Files",
                                            filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
        for p in paths:
            self._add_file(Path(p))
        self._refresh()
        self.status_var.set("Loaded " + str(len(self.file_vars)) + " file(s)")

    def _pick_folder(self):
        folder = filedialog.askdirectory(title="Select Folder")
        if not folder:
            return
        folder = Path(folder)
        prefix = self.prefix_var.get().strip()
        pattern = prefix + "*.xlsx" if prefix else "*.xlsx"
        found = list(folder.glob(pattern))
        for p in sorted(found, key=lambda x: x.name):
            self._add_file(p)
        self._refresh()
        self.status_var.set("Found " + str(len(found)) + " files, total " + str(len(self.file_vars)))

    def _add_file(self, path):
        if path not in self.file_vars:
            self.file_vars[path] = tk.BooleanVar(value=True)

    def _clear_list(self):
        self.file_vars.clear()
        self.file_listbox.delete(0, tk.END)
        self.status_var.set("Cleared")

    def _refresh(self):
        self.file_listbox.delete(0, tk.END)
        for p in sorted(self.file_vars, key=lambda x: x.name):
            mark = "[X]" if self.file_vars[p].get() else "[ ]"
            self.file_listbox.insert(tk.END, "  " + mark + "  " + p.name)
        all_on = all(v.get() for v in self.file_vars.values()) if self.file_vars else False
        self.select_all_var.set(all_on)

    def _toggle_all(self):
        val = self.select_all_var.get()
        for v in self.file_vars.values():
            v.set(val)
        self._refresh()

    def _toggle_selected(self):
        sel = self.file_listbox.curselection()
        if not sel:
            return
        p = list(self.file_vars.keys())[sel[0]]
        self.file_vars[p].set(not self.file_vars[p].get())
        self._refresh()

    def _start_audit(self):
        selected = [p for p, v in self.file_vars.items() if v.get()]
        if not selected:
            messagebox.showwarning("No Files", "Select at least one file.")
            return
        self.btn_start.configure(state="disabled", text="Running...")
        self.output_text.configure(state="normal")
        self.output_text.delete("1.0", tk.END)
        self.output_text.configure(state="disabled")
        self._run_next(selected, 0)

    def _run_next(self, files, idx):
        if idx >= len(files):
            self._safe(lambda: self.status_var.set("Done! " + str(len(files)) + " file(s)."))
            self._safe(lambda: self.btn_start.configure(state="normal", text="Start Audit"))
            self._safe(lambda: messagebox.showinfo("Done", "Audited " + str(len(files)) + " file(s)."))
            return
        fp = files[idx]
        tag = "[" + str(idx + 1) + "/" + str(len(files)) + "]"
        self._safe(lambda: self.status_var.set(tag + " " + fp.name))
        self._log(SEP + NL + tag + " " + fp.name + NL + SEP + NL)

        def run():
            buf = io.StringIO()
            try:
                with redirect_stdout(buf):
                    batch_audit.audit_file(input_path=fp)
            except Exception as exc:
                buf.write(NL + "ERROR: " + str(exc) + NL)
            self._safe(lambda: self._done(buf.getvalue(), files, idx))
        threading.Thread(target=run, daemon=True).start()

    def _done(self, text, files, idx):
        self._log(text)
        self._safe(lambda: self._run_next(files, idx + 1))

    def _log(self, text):
        self._safe(lambda: (self.output_text.configure(state="normal"),
               self.output_text.insert(tk.END, text),
               self.output_text.see(tk.END),
               self.output_text.configure(state="disabled")))

    def destroy(self):
        self._alive = False


def main():
    root = tk.Tk()
    panel = AuditPanel(root)
    root.protocol("WM_DELETE_WINDOW", lambda: (panel.destroy(), root.destroy()))
    root.mainloop()


if __name__ == "__main__":
    main()
