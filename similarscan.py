"""
SimilarScan — Desktop Excel Fuzzy Duplicate Finder
Dependencies: pip install customtkinter pandas rapidfuzz openpyxl xlrd
"""

import tkinter as tk
from tkinter import filedialog, messagebox
import threading
import io
import os

try:
    import customtkinter as ctk
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "customtkinter", "-q"])
    import customtkinter as ctk

try:
    import pandas as pd
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas", "openpyxl", "xlrd", "-q"])
    import pandas as pd

try:
    from rapidfuzz import fuzz
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "rapidfuzz", "-q"])
    from rapidfuzz import fuzz

# ── Appearance ────────────────────────────────────────────────────────────────
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("dark-blue")

ORANGE      = "#ff6b35"
ORANGE_DIM  = "#c94e1e"
BG          = "#0a0a0f"
BG2         = "#0d0d14"
BG3         = "#12121c"
BORDER      = "#1e1e28"
TEXT        = "#e8e6df"
TEXT_DIM    = "#666677"
GREEN       = "#2ecc71"
RED         = "#e74c3c"

# ── Fuzzy logic ───────────────────────────────────────────────────────────────
def normalize(s):
    s = str(s).lower().strip()
    for a, b in [("rd","road"),("st","street"),("blr","bangalore"),
                 ("bengaluru","bangalore"),("banglore","bangalore"),
                 ("."," "),(",","  ")]:
        s = s.replace(a, b)
    return " ".join(s.split())

def similarity(a, b):
    return fuzz.token_set_ratio(normalize(a), normalize(b))

class UnionFind:
    def __init__(self, n): self.p = list(range(n))
    def find(self, x):
        while self.p[x] != x:
            self.p[x] = self.p[self.p[x]]; x = self.p[x]
        return x
    def union(self, x, y): self.p[self.find(x)] = self.find(y)

def detect_groups(values, threshold, progress_cb=None):
    n = len(values)
    uf = UnionFind(n)
    total = n * (n - 1) // 2
    done = 0
    for i in range(n):
        for j in range(i + 1, n):
            if similarity(values[i], values[j]) >= threshold:
                uf.union(i, j)
            done += 1
            if progress_cb and done % 200 == 0:
                progress_cb(done / total)
    clusters = {}
    for i in range(n):
        clusters.setdefault(uf.find(i), []).append(i)
    return [g for g in clusters.values() if len(g) > 1]


# ── Main App ──────────────────────────────────────────────────────────────────
class SimilarScan(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("SimilarScan")
        self.geometry("820x680")
        self.minsize(700, 560)
        self.configure(fg_color=BG)
        self._df = None
        self._groups = []
        self._values = []
        self._col = ""
        self._build_ui()

    # ── UI Construction ───────────────────────────────────────────────────────
    def _build_ui(self):
        # Header
        hdr = ctk.CTkFrame(self, fg_color=BG2, corner_radius=0, height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkLabel(hdr, text="⟁", font=("Segoe UI Emoji", 22),
                     text_color=ORANGE).pack(side="left", padx=(18,6), pady=12)
        ctk.CTkLabel(hdr, text="SimilarScan", font=("Consolas", 15, "bold"),
                     text_color=ORANGE).pack(side="left", pady=12)
        ctk.CTkLabel(hdr, text="  ·  Excel fuzzy duplicate detector",
                     font=("Consolas", 11), text_color=TEXT_DIM).pack(side="left", pady=12)

        # Body
        body = ctk.CTkFrame(self, fg_color=BG, corner_radius=0)
        body.pack(fill="both", expand=True, padx=24, pady=20)

        # ── Left panel (controls) ──
        left = ctk.CTkFrame(body, fg_color=BG2, corner_radius=10, width=240)
        left.pack(side="left", fill="y", padx=(0,16))
        left.pack_propagate(False)

        ctk.CTkLabel(left, text="FILE", font=("Consolas", 9, "bold"),
                     text_color=TEXT_DIM).pack(anchor="w", padx=16, pady=(18,4))

        self.file_label = ctk.CTkLabel(left, text="No file selected",
                                        font=("Consolas", 10), text_color=TEXT_DIM,
                                        wraplength=200, justify="left")
        self.file_label.pack(anchor="w", padx=16, pady=(0,8))

        ctk.CTkButton(left, text="📂  Browse File",
                      font=("Consolas", 12, "bold"),
                      fg_color=BG3, hover_color=BORDER,
                      text_color=TEXT, corner_radius=6,
                      command=self._browse).pack(fill="x", padx=16, pady=(0,16))

        # Separator
        ctk.CTkFrame(left, fg_color=BORDER, height=1).pack(fill="x", padx=16)

        ctk.CTkLabel(left, text="COLUMN", font=("Consolas", 9, "bold"),
                     text_color=TEXT_DIM).pack(anchor="w", padx=16, pady=(14,4))

        self.col_menu = ctk.CTkOptionMenu(left, values=["—"],
                                           font=("Consolas", 11),
                                           fg_color=BG3, button_color=BORDER,
                                           button_hover_color=ORANGE,
                                           dropdown_fg_color=BG3,
                                           text_color=TEXT,
                                           command=self._on_col_change)
        self.col_menu.pack(fill="x", padx=16, pady=(0,14))

        ctk.CTkFrame(left, fg_color=BORDER, height=1).pack(fill="x", padx=16)

        ctk.CTkLabel(left, text="SIMILARITY THRESHOLD",
                     font=("Consolas", 9, "bold"), text_color=TEXT_DIM).pack(
                     anchor="w", padx=16, pady=(14,2))

        self.thresh_val = ctk.CTkLabel(left, text="85%",
                                        font=("Consolas", 22, "bold"),
                                        text_color=ORANGE)
        self.thresh_val.pack(padx=16, pady=(0,4))

        self.slider = ctk.CTkSlider(left, from_=60, to=99, number_of_steps=39,
                                     button_color=ORANGE, button_hover_color=ORANGE_DIM,
                                     progress_color=ORANGE, fg_color=BORDER,
                                     command=self._on_slider)
        self.slider.set(85)
        self.slider.pack(fill="x", padx=16, pady=(0,4))

        self.thresh_hint = ctk.CTkLabel(left, text="Balanced — catches typos & abbreviations",
                                         font=("Consolas", 9), text_color=TEXT_DIM,
                                         wraplength=200, justify="left")
        self.thresh_hint.pack(anchor="w", padx=16, pady=(0,14))

        ctk.CTkFrame(left, fg_color=BORDER, height=1).pack(fill="x", padx=16)

        self.run_btn = ctk.CTkButton(left, text="▶  Run Scan",
                                      font=("Consolas", 13, "bold"),
                                      fg_color=ORANGE, hover_color=ORANGE_DIM,
                                      text_color="#fff", corner_radius=8, height=42,
                                      command=self._run)
        self.run_btn.pack(fill="x", padx=16, pady=16)

        self.progress = ctk.CTkProgressBar(left, fg_color=BORDER,
                                            progress_color=ORANGE)
        self.progress.set(0)
        self.progress.pack(fill="x", padx=16, pady=(0,8))
        self.progress.pack_forget()

        self.export_btn = ctk.CTkButton(left, text="⬇  Export Excel",
                                         font=("Consolas", 12, "bold"),
                                         fg_color=BG3, hover_color=BORDER,
                                         text_color=GREEN, corner_radius=8,
                                         command=self._export)
        self.export_btn.pack(fill="x", padx=16, pady=(0,16))
        self.export_btn.configure(state="disabled")

        # Stats
        ctk.CTkFrame(left, fg_color=BORDER, height=1).pack(fill="x", padx=16)
        self.stats_label = ctk.CTkLabel(left, text="",
                                         font=("Consolas", 10), text_color=TEXT_DIM,
                                         justify="left")
        self.stats_label.pack(anchor="w", padx=16, pady=12)

        # ── Right panel (results) ──
        right = ctk.CTkFrame(body, fg_color=BG2, corner_radius=10)
        right.pack(side="left", fill="both", expand=True)

        top_bar = ctk.CTkFrame(right, fg_color=BG3, corner_radius=0, height=36)
        top_bar.pack(fill="x")
        top_bar.pack_propagate(False)
        ctk.CTkLabel(top_bar, text="RESULTS", font=("Consolas", 9, "bold"),
                     text_color=TEXT_DIM).pack(side="left", padx=14, pady=8)
        self.result_count = ctk.CTkLabel(top_bar, text="",
                                          font=("Consolas", 9), text_color=ORANGE)
        self.result_count.pack(side="left", pady=8)

        # Scrollable results area
        self.scroll = ctk.CTkScrollableFrame(right, fg_color=BG2, corner_radius=0)
        self.scroll.pack(fill="both", expand=True, padx=0, pady=0)

        # Placeholder
        self.placeholder = ctk.CTkLabel(self.scroll,
            text="Upload a file and run a scan\nto see similar groups here.",
            font=("Consolas", 12), text_color=TEXT_DIM, justify="center")
        self.placeholder.pack(expand=True, pady=80)

    # ── Handlers ─────────────────────────────────────────────────────────────
    def _browse(self):
        path = filedialog.askopenfilename(
            title="Select Excel or CSV file",
            filetypes=[("Excel/CSV files","*.xlsx *.xls *.csv"), ("All files","*.*")]
        )
        if not path: return
        try:
            df = pd.read_csv(path) if path.endswith(".csv") else pd.read_excel(path)
            self._df = df
            name = os.path.basename(path)
            self.file_label.configure(
                text=f"{name}\n{len(df)} rows · {len(df.columns)} cols",
                text_color=GREEN)
            cols = df.columns.tolist()
            self.col_menu.configure(values=cols)
            self.col_menu.set(cols[0])
            self._col = cols[0]
            self._clear_results()
        except Exception as e:
            messagebox.showerror("Error", f"Could not read file:\n{e}")

    def _on_col_change(self, val):
        self._col = val
        self._clear_results()

    def _on_slider(self, val):
        v = int(val)
        self.thresh_val.configure(text=f"{v}%")
        if v >= 90:
            hint = "🔴 Strict — near-identical only"
        elif v >= 75:
            hint = "🟡 Balanced — catches typos & abbreviations"
        else:
            hint = "🟢 Loose — broad grouping"
        self.thresh_hint.configure(text=hint)

    def _run(self):
        if self._df is None:
            messagebox.showwarning("No file", "Please upload a file first.")
            return
        self.run_btn.configure(state="disabled", text="Scanning...")
        self.export_btn.configure(state="disabled")
        self.progress.pack(fill="x", padx=16, pady=(0,8))
        self.progress.set(0)
        self._clear_results()
        thresh = int(self.slider.get())
        values = self._df[self._col].fillna("").astype(str).tolist()
        self._values = values

        def worker():
            def upd(p):
                self.progress.set(p)
            groups = detect_groups(values, thresh, upd)
            self.after(0, lambda: self._show_results(groups))

        threading.Thread(target=worker, daemon=True).start()

    def _show_results(self, groups):
        self._groups = groups
        self.progress.pack_forget()
        self.run_btn.configure(state="normal", text="▶  Run Scan")
        self._clear_results()

        n_groups = len(groups)
        n_rows   = sum(len(g) for g in groups)

        self.stats_label.configure(
            text=f"Groups:  {n_groups}\nRows:    {n_rows}\nTotal:   {len(self._values)}")
        self.result_count.configure(text=f"{n_groups} groups · {n_rows} similar rows")

        if not groups:
            ctk.CTkLabel(self.scroll,
                text="✓  No similar entries found.\nTry lowering the threshold.",
                font=("Consolas", 12), text_color=TEXT_DIM, justify="center"
            ).pack(pady=60)
            return

        self.export_btn.configure(state="normal")

        for gi, g in enumerate(groups, 1):
            # Group card
            card = ctk.CTkFrame(self.scroll, fg_color=BG3, corner_radius=8)
            card.pack(fill="x", padx=12, pady=(8,0))

            # Header row
            hdr = ctk.CTkFrame(card, fg_color=BG3, corner_radius=0)
            hdr.pack(fill="x")

            badge = ctk.CTkLabel(hdr, text=f" {gi} ",
                                  font=("Consolas", 10, "bold"),
                                  fg_color=ORANGE, text_color="#fff",
                                  corner_radius=4, width=28)
            badge.pack(side="left", padx=(12,8), pady=10)

            ctk.CTkLabel(hdr, text=f"{len(g)} similar entries",
                          font=("Consolas", 11, "bold"),
                          text_color=ORANGE).pack(side="left", pady=10)

            preview = self._values[g[0]][:55] + ("…" if len(self._values[g[0]]) > 55 else "")
            ctk.CTkLabel(hdr, text=f"  {preview}",
                          font=("Consolas", 10), text_color=TEXT_DIM).pack(
                          side="left", pady=10)

            # Separator
            ctk.CTkFrame(card, fg_color=BORDER, height=1).pack(fill="x")

            # Members
            for mi, idx in enumerate(g):
                row_bg = BG2 if mi % 2 == 0 else BG3
                row_frame = ctk.CTkFrame(card, fg_color=row_bg, corner_radius=0)
                row_frame.pack(fill="x")

                ctk.CTkLabel(row_frame, text=f"row {idx+2:>4}",
                              font=("Consolas", 10), text_color=TEXT_DIM,
                              width=65).pack(side="left", padx=(12,8), pady=7)

                val_color = TEXT if mi == 0 else TEXT_DIM
                ctk.CTkLabel(row_frame, text=self._values[idx],
                              font=("Consolas", 11),
                              text_color=val_color,
                              anchor="w").pack(side="left", fill="x", expand=True,
                                               padx=(0,12), pady=7)

                if mi == 0:
                    ctk.CTkLabel(row_frame, text="BASE",
                                  font=("Consolas", 8, "bold"),
                                  fg_color=ORANGE, text_color="#fff",
                                  corner_radius=3, width=36).pack(
                                  side="right", padx=12, pady=7)

    def _export(self):
        if not self._groups: return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel file","*.xlsx")],
            initialfile="similar_groups.xlsx"
        )
        if not path: return
        rows = []
        for gi, g in enumerate(self._groups, 1):
            for idx in g:
                rows.append({"Group": gi, "Row #": idx+2, self._col: self._values[idx]})
            rows.append({})
        pd.DataFrame(rows).to_excel(path, index=False, sheet_name="Similar Groups")
        messagebox.showinfo("Exported", f"Saved to:\n{path}")

    def _clear_results(self):
        for w in self.scroll.winfo_children():
            w.destroy()
        self.result_count.configure(text="")
        self._groups = []


# ── Entry ─────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = SimilarScan()
    app.mainloop()
