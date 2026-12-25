#!/usr/bin/env python3
"""Fastener BOM Combiner - window version (add Excel files, click Combine).
Needs fastener_combine.py in the same folder (it is bundled automatically when
building the .exe with build_exe.bat)."""
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import fastener_combine as fc


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Fastener BOM Combiner")
        self.geometry("820x600")
        self.files = []
        self.counts = {}          # path -> number of machines (each sheet = ONE machine)

        top = ttk.Frame(self, padding=10); top.pack(fill="x")
        ttk.Label(top, text="1. Add the Excel BOM files (you can select many at once). Each sheet = ONE machine.").pack(anchor="w")
        bar = ttk.Frame(top); bar.pack(fill="x", pady=4)
        ttk.Button(bar, text="Add Excel files...", command=self.add).pack(side="left")
        ttk.Button(bar, text="Remove selected", command=self.remove).pack(side="left", padx=6)
        ttk.Button(bar, text="Clear all", command=self.clear).pack(side="left")

        mid = ttk.Frame(self, padding=(10, 0)); mid.pack(fill="both", expand=True)
        self.lb = tk.Listbox(mid, selectmode="extended", height=8)
        sb = ttk.Scrollbar(mid, command=self.lb.yview); self.lb.config(yscrollcommand=sb.set)
        self.lb.pack(side="left", fill="both", expand=True); sb.pack(side="left", fill="y")

        mc = ttk.Frame(self, padding=(10, 6, 10, 0)); mc.pack(fill="x")
        ttk.Label(mc, text="No. of machines for the selected file:").pack(side="left")
        self.n = tk.StringVar(value="1")
        ttk.Spinbox(mc, from_=1, to=999, width=5, textvariable=self.n).pack(side="left", padx=6)
        ttk.Button(mc, text="Set", command=self.set_count).pack(side="left")

        opt = ttk.Frame(self, padding=10); opt.pack(fill="x")
        ttk.Label(opt, text="2. Spare allowance %:").pack(side="left")
        self.spare = tk.StringVar(value="0")
        ttk.Entry(opt, textvariable=self.spare, width=6).pack(side="left", padx=6)
        self.keep_all = tk.BooleanVar(value=False)
        ttk.Checkbutton(opt, text="Count older versions of the same machine too",
                        variable=self.keep_all).pack(side="left", padx=14)
        self.moc = tk.BooleanVar(value=True)
        ttk.Checkbutton(opt, text="Match nut / washer material (MOC) to the bolt",
                        variable=self.moc).pack(side="left", padx=4)

        act = ttk.Frame(self, padding=(10, 0)); act.pack(fill="x")
        ttk.Button(act, text="3. Combine and save...", command=self.combine).pack(side="left")

        self.log = tk.Text(self, height=10, wrap="word", state="disabled")
        self.log.pack(fill="both", expand=True, padx=10, pady=10)

    def say(self, msg):
        self.log.config(state="normal"); self.log.insert("end", msg + "\n")
        self.log.see("end"); self.log.config(state="disabled"); self.update_idletasks()

    def refresh(self):
        self.lb.delete(0, "end")
        for f in self.files:
            self.lb.insert("end", "[x%d machine(s)]  %s" % (self.counts.get(f, 1), f))

    def add(self):
        for f in filedialog.askopenfilenames(title="Select BOM Excel files",
                                             filetypes=[("Excel files", "*.xlsx")]):
            if f not in self.files:
                self.files.append(f); self.counts[f] = 1
        self.refresh()

    def set_count(self):
        try:
            n = max(1, int(self.n.get()))
        except ValueError:
            messagebox.showerror("No. of machines", "Enter a whole number, e.g. 3"); return
        for i in self.lb.curselection():
            self.counts[self.files[i]] = n
        self.refresh()

    def remove(self):
        for i in reversed(self.lb.curselection()):
            self.counts.pop(self.files[i], None); del self.files[i]
        self.refresh()

    def clear(self):
        self.files = []; self.counts = {}; self.refresh()

    def combine(self):
        if not self.files:
            messagebox.showwarning("No files", "Add at least one Excel file first."); return
        try:
            spare = float(self.spare.get().replace("%", "").strip() or 0) / 100
        except ValueError:
            messagebox.showerror("Spare %", "Enter the spare allowance as a number, e.g. 5"); return
        out = filedialog.asksaveasfilename(title="Save combined list as", defaultextension=".xlsx",
                                           initialfile="COMBINED_FASTENER_ORDER_LIST.xlsx",
                                           initialdir=os.path.dirname(self.files[0]),
                                           filetypes=[("Excel files", "*.xlsx")])
        if not out:
            return
        self.say("-" * 50)
        try:
            res = fc.run(self.files, out, spare, self.keep_all.get(), log=self.say, moc=self.moc.get(), counts=self.counts)
        except PermissionError:
            messagebox.showerror("File in use", "Close the output file in Excel and try again."); return
        except Exception as e:                      # show any unexpected problem instead of closing
            messagebox.showerror("Error", str(e)); self.say("ERROR: %s" % e); return
        if res and messagebox.askyesno("Done", "Combined list saved.\n\nOpen it now?"):
            try:
                os.startfile(out)                   # Windows
            except AttributeError:
                pass


if __name__ == "__main__":
    App().mainloop()
