import tkinter as tk
from tkinter import filedialog, messagebox
import threading
import os
import re

try:
    import customtkinter as ctk
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "customtkinter", "-q"])
    import customtkinter as ctk

try:
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas", "openpyxl", "xlrd", "-q"])
    import pandas as pd
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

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
# FIX #1: normalize() used bare string.replace() for abbreviations like "rd"->"road",
# which corrupted words containing those letters (e.g. "third" → "thioad", "word" → "wooad").
# Fixed by using regex word-boundary matching so only standalone tokens are expanded.
def normalize(s):
    s = str(s).lower().strip()
    abbrevs = {
        r"\brd\b":        "road",
        r"\bst\b":        "street",
        r"\bblr\b":       "bangalore",
        r"\bbengaluru\b": "bangalore",
        r"\bbanglore\b":  "bangalore",
    }
    for pattern, replacement in abbrevs.items():
        s = re.sub(pattern, replacement, s)
    s = s.replace(".", " ").replace(",", " ")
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

# FIX #2: detect_groups() averaged similarity scores across all columns, meaning a
# completely blank/empty column dragged all scores down, causing real duplicates to be
# missed. Fixed by skipping columns where both values are empty, so blank columns
# don't penalise the overall score.
def detect_groups(values_dict, threshold, progress_cb=None):
    """Detect groups across multiple columns using combined similarity"""
    n = len(next(iter(values_dict.values())))
    uf = UnionFind(n)
    total = n * (n - 1) // 2
    done = 0

    for i in range(n):
        for j in range(i + 1, n):
            scores = []
            for col_vals in values_dict.values():
                a, b = col_vals[i], col_vals[j]
                # Skip columns where both values are empty — they add no signal
                if not a.strip() and not b.strip():
                    continue
                scores.append(similarity(a, b))

            # Only merge if we have at least one meaningful score
            if scores:
                avg_score = sum(scores) / len(scores)
                if avg_score >= threshold:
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
        self.title("SimilarScan v2")
        self.geometry("920x720")
        self.minsize(800, 600)
        self.configure(fg_color=BG)
        self._df = None
        self._groups = []
        self._values_dict = {}
        self._cols = []
        self._build_ui()

    # ── UI Construction ───────────────────────────────────────────────────────
    def _build_ui(self):
        # Header
        hdr = ctk.CTkFrame(self, fg_color=BG2, corner_radius=0, height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkLabel(hdr, text="⟁", font=("Segoe UI Emoji", 22),
                     text_color=ORANGE).pack(side="left", padx=(18,6), pady=12)
        ctk.CTkLabel(hdr, text="SimilarScan v2", font=("Consolas", 15, "bold"),
                     text_color=ORANGE).pack(side="left", pady=12)
        ctk.CTkLabel(hdr, text="  ·  Multi-column fuzzy duplicate detector",
                     font=("Consolas", 11), text_color=TEXT_DIM).pack(side="left", pady=12)

        # Body
        body = ctk.CTkFrame(self, fg_color=BG, corner_radius=0)
        body.pack(fill="both", expand=True, padx=24, pady=20)

        # ── Left panel (controls) ──
        left = ctk.CTkFrame(body, fg_color=BG2, corner_radius=10, width=260)
        left.pack(side="left", fill="y", padx=(0,16))
        left.pack_propagate(False)

        ctk.CTkLabel(left, text="FILE", font=("Consolas", 9, "bold"),
                     text_color=TEXT_DIM).pack(anchor="w", padx=16, pady=(18,4))

        self.file_label = ctk.CTkLabel(left, text="No file selected",
                                        font=("Consolas", 10), text_color=TEXT_DIM,
                                        wraplength=220, justify="left")
        self.file_label.pack(anchor="w", padx=16, pady=(0,8))

        ctk.CTkButton(left, text="📂  Browse File",
                      font=("Consolas", 12, "bold"),
                      fg_color=BG3, hover_color=BORDER,
                      text_color=TEXT, corner_radius=6,
                      command=self._browse).pack(fill="x", padx=16, pady=(0,16))

        # Separator
        ctk.CTkFrame(left, fg_color=BORDER, height=1).pack(fill="x", padx=16)

        ctk.CTkLabel(left, text="COLUMNS", font=("Consolas", 9, "bold"),
                     text_color=TEXT_DIM).pack(anchor="w", padx=16, pady=(14,4))

        # FIX #3: col_frame had expand=True which caused it to consume all vertical space
        # on the left panel, pushing the slider, threshold label, and run/export buttons
        # completely off-screen on normal window sizes. Fixed by setting a fixed height
        # and using expand=False so the buttons below always remain visible.
        col_frame = ctk.CTkFrame(left, fg_color=BG3, corner_radius=6, height=160)
        col_frame.pack(fill="x", padx=16, pady=(0,14))
        col_frame.pack_propagate(False)

        col_scroll = ctk.CTkScrollableFrame(col_frame, fg_color=BG3, corner_radius=6)
        col_scroll.pack(fill="both", expand=True, padx=1, pady=1)

        self.col_vars = {}
        self.col_checkboxes = []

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
                                         wraplength=220, justify="left")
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
                                         font=("Consolas", 9), text_color=TEXT_DIM,
                                         justify="left")
        self.stats_label.pack(anchor="w", padx=16, pady=12)

        # Store col_scroll for later population
        self.col_scroll = col_scroll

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

    def _populate_columns(self):
        """Populate multi-select column checkboxes"""
        for w in self.col_scroll.winfo_children():
            w.destroy()
        self.col_vars = {}
        self.col_checkboxes = []

        if self._df is not None:
            for col in self._df.columns:
                var = tk.BooleanVar()
                cb = ctk.CTkCheckBox(self.col_scroll, text=col, variable=var,
                                     font=("Consolas", 11), text_color=TEXT,
                                     fg_color=ORANGE, checkmark_color="#fff",
                                     command=self._on_col_change)
                cb.pack(anchor="w", padx=12, pady=6)
                self.col_vars[col] = var
                self.col_checkboxes.append(cb)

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
            self._populate_columns()
            self._clear_results()
        except Exception as e:
            messagebox.showerror("Error", f"Could not read file:\n{e}")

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

    # FIX #4: Checkbox command was directly wired to _clear_results, which also reset
    # self._groups = [] but left the Export button enabled. Now routed through
    # _on_col_change which additionally disables the export button, preventing a
    # misleading enabled state after the column selection changes post-scan.
    def _on_col_change(self):
        self._clear_results()
        self.export_btn.configure(state="disabled")

    def _run(self):
        if self._df is None:
            messagebox.showwarning("No file", "Please upload a file first.")
            return

        selected_cols = [col for col, var in self.col_vars.items() if var.get()]
        if not selected_cols:
            messagebox.showwarning("No columns", "Please select at least one column.")
            return

        self.run_btn.configure(state="disabled", text="Scanning...")
        self.export_btn.configure(state="disabled")
        self.progress.pack(fill="x", padx=16, pady=(0,8))
        self.progress.set(0)
        self._clear_results()

        thresh = int(self.slider.get())

        # Prepare multi-column data
        values_dict = {}
        for col in selected_cols:
            values_dict[col] = self._df[col].fillna("").astype(str).tolist()

        self._values_dict = values_dict

        def worker():
            def upd(p):
                self.progress.set(p)
            groups = detect_groups(values_dict, thresh, upd)
            self.after(0, lambda: self._show_results(groups, selected_cols))

        threading.Thread(target=worker, daemon=True).start()

    def _show_results(self, groups, cols):
        # Sort groups largest-first so the most-duplicated entries appear at the top
        groups = sorted(groups, key=lambda g: len(g), reverse=True)
        self._groups = groups
        self.progress.pack_forget()
        self.run_btn.configure(state="normal", text="▶  Run Scan")
        self._clear_results()
        # Re-assign after _clear_results wipes it
        self._groups = groups

        n_groups = len(groups)
        n_rows = sum(len(g) for g in groups)
        total_rows = len(self._df)

        self.stats_label.configure(
            text=f"Groups:  {n_groups}\nMatches: {n_rows}\nTotal:   {total_rows}\n\nCols: {', '.join(cols)}")
        self.result_count.configure(text=f"{n_groups} groups · {n_rows} matches")

        if not groups:
            ctk.CTkLabel(self.scroll,
                text="✓  No similar entries found.\nTry lowering the threshold.",
                font=("Consolas", 12), text_color=TEXT_DIM, justify="center"
            ).pack(pady=60)
            return

        self.export_btn.configure(state="normal")

        for gi, g in enumerate(groups, 1):
            card = ctk.CTkFrame(self.scroll, fg_color=BG3, corner_radius=8)
            card.pack(fill="x", padx=12, pady=(8,0))

            # Header
            hdr = ctk.CTkFrame(card, fg_color=BG3, corner_radius=0)
            hdr.pack(fill="x")

            badge = ctk.CTkLabel(hdr, text=f" {gi} ",
                                  font=("Consolas", 10, "bold"),
                                  fg_color=ORANGE, text_color="#fff",
                                  corner_radius=4, width=28)
            badge.pack(side="left", padx=(12,8), pady=10)

            ctk.CTkLabel(hdr, text=f"{len(g)} matches",
                          font=("Consolas", 11, "bold"),
                          text_color=ORANGE).pack(side="left", pady=10)

            # Preview from first column
            first_col = cols[0]
            preview = self._values_dict[first_col][g[0]][:50] + ("…" if len(self._values_dict[first_col][g[0]]) > 50 else "")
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

                # Show first column value
                col_val = self._values_dict[cols[0]][idx]
                ctk.CTkLabel(row_frame, text=col_val,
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
        if not self._groups or not self._values_dict: return

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel file","*.xlsx")],
            initialfile="similar_groups.xlsx"
        )
        if not path: return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Similar Groups"

            # ── Styles ────────────────────────────────────────────────────────
            header_fill  = PatternFill(start_color="ff6b35", end_color="ff6b35", fill_type="solid")
            header_font  = Font(bold=True, color="FFFFFF", size=11)
            header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

            # Alternating group background colours (subtle, readable)
            GROUP_COLORS = [
                "FFF3E0", "E8F5E9", "E3F2FD", "FCE4EC",
                "F3E5F5", "E0F7FA", "FFFDE7", "EDE7F6",
            ]
            normal_fill  = PatternFill(fill_type=None)   # no fill for non-duplicate rows

            thin = Side(style="thin", color="cccccc")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)

            # ── Figure out which original df rows are in any group ────────────
            # self._groups holds 0-based indices into the values_dict lists,
            # which correspond to df row positions.
            in_group = {}   # row_pos -> (group_number 1-based)
            for gi, g in enumerate(self._groups, 1):
                for idx in g:
                    in_group[idx] = gi

            # Original dataframe columns (all of them, not just selected cols)
            df_cols = list(self._df.columns)

            # ── Write header row: "Group" + all original columns ─────────────
            all_headers = ["Group"] + df_cols
            for col_idx, h in enumerate(all_headers, 1):
                cell = ws.cell(row=1, column=col_idx, value=h)
                cell.fill  = header_fill
                cell.font  = header_font
                cell.alignment = header_align
                cell.border = border

            col_max_lens = {i: len(str(h)) for i, h in enumerate(all_headers, 1)}

            # ── Build ordered list of row positions: similar rows first ───────
            # Within similar rows: keep groups together, sorted by group number.
            # Within each group: rows appear in their original spreadsheet order.
            similar_row_positions = []
            seen = set()
            for gi, g in enumerate(self._groups, 1):
                for idx in sorted(g):          # original order within the group
                    similar_row_positions.append(idx)
                    seen.add(idx)

            non_similar_positions = [i for i in range(len(self._df)) if i not in seen]

            ordered_positions = similar_row_positions + non_similar_positions

            # ── Write rows ────────────────────────────────────────────────────
            for write_row, pos in enumerate(ordered_positions, 2):
                gi = in_group.get(pos)          # None for non-duplicate rows
                group_label = gi if gi is not None else ""

                # Pick fill: colour for duplicate rows, none for the rest
                if gi is not None:
                    color = GROUP_COLORS[(gi - 1) % len(GROUP_COLORS)]
                    row_fill = PatternFill(start_color=color, end_color=color,
                                          fill_type="solid")
                    row_font_bold = True
                else:
                    row_fill  = normal_fill
                    row_font_bold = False

                # Group label cell
                cell = ws.cell(row=write_row, column=1, value=group_label)
                cell.border = border
                cell.fill   = row_fill
                if gi is not None:
                    cell.font = Font(bold=True, color="ff6b35")
                col_max_lens[1] = max(col_max_lens[1], len(str(group_label)))

                # All original data columns
                for col_num, col_name in enumerate(df_cols, 2):
                    raw = self._df.iloc[pos][col_name]
                    val = "" if pd.isna(raw) else raw
                    cell = ws.cell(row=write_row, column=col_num, value=val)
                    cell.border = border
                    cell.fill   = row_fill
                    if row_font_bold:
                        cell.font = Font(bold=True)
                    col_max_lens[col_num] = max(col_max_lens.get(col_num, 0),
                                                len(str(val)))

            # ── Auto-size columns ─────────────────────────────────────────────
            for col_idx in col_max_lens:
                width = min(col_max_lens[col_idx] + 4, 60)
                ws.column_dimensions[
                    openpyxl.utils.get_column_letter(col_idx)].width = max(width, 10)

            ws.row_dimensions[1].height = 25

            # Freeze the header row
            ws.freeze_panes = "A2"

            wb.save(path)
            n_similar = len(seen)
            messagebox.showinfo(
                "Success",
                f"Exported successfully!\n\n"
                f"• {len(self._groups)} duplicate groups  ({n_similar} rows) at the top\n"
                f"• {len(non_similar_positions)} remaining rows below\n\n"
                f"Saved to:\n{path}"
            )
        except Exception as e:
            messagebox.showerror("Export Error", f"Could not export file:\n{str(e)}")

    def _clear_results(self):
        for w in self.scroll.winfo_children():
            w.destroy()
        self.result_count.configure(text="")
        self._groups = []
        self.stats_label.configure(text="")


# ── Entry ─────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = SimilarScan()
    app.mainloop()