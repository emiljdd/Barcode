# -*- coding: utf-8 -*-
"""
Created on Thu Feb 19 16:09:50 2026

@author: ejdiguilio
"""

import io
import os
import csv
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime
from threading import Thread

from PIL import Image, ImageDraw, ImageFont
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
#  CODE 39 ENCODING
# ─────────────────────────────────────────────
CODE39 = {
    '0':'101001101101','1':'110100101011','2':'101100101011','3':'110110010101',
    '4':'101001101011','5':'110100110101','6':'101100110101','7':'101001011011',
    '8':'110100101101','9':'101100101101','A':'110101001011','B':'101101001011',
    'C':'110110100101','D':'101011001011','E':'110101100101','F':'101101100101',
    'G':'101010011011','H':'110101001101','I':'101101001101','J':'101011001101',
    'K':'110101010011','L':'101101010011','M':'110110101001','N':'101011010011',
    'O':'110101101001','P':'101101101001','Q':'101010110011','R':'110101011001',
    'S':'101101011001','T':'101011011001','U':'110010101011','V':'100110101011',
    'W':'110011010101','X':'100101101011','Y':'110010110101','Z':'100110110101',
    '-':'100101011011','.':'110010101101',' ':'100110101101','$':'100100100101',
    '/':'100100101001','+':'100101001001','%':'101001001001'
}
VALID_CHARS = set(CODE39.keys()) - {'*'}

def sanitise(text: str) -> str:
    return ''.join(c if c in VALID_CHARS else '-' for c in (text or '').upper())

# ─────────────────────────────────────────────
#  BARCODE COLUMN DETECTION (UPC + VARIANTS + SYNONYMS)
# ─────────────────────────────────────────────
def _norm_header(s: str) -> str:
    """Normalize header: lower, remove non-alphanum."""
    return re.sub(r'[^a-z0-9]+', '', (s or '').strip().lower())

def find_barcode_column(headers):
    """
    Pick the best barcode column from headers using scoring.
    Prefers UPC-ish fields first, then other barcode identifiers.
    """
    if not headers:
        return None

    # Strong UPC / GTIN-12 signals (highest priority)
    strong_upc_terms = {
        "upc", "upccode", "upcnumber", "universalproductcode", "universalproductnumber",
        "gtin12", "ucc12", "eanupc", "eanupccode", "barcodeupc",
    }

    # Other barcode/id-ish signals (lower priority)
    other_terms = {
        "barcode", "barcodedata", "barcodenumber",
        "ean", "eancode", "gtin", "gtincode", "gtin13", "isbn",
        "sku", "skucode", "itemcode", "productcode", "partnumber", "mpn", "modelnumber",
        "id", "itemid", "productid",
    }

    # Substring hints (for headers like "UPC Code", "Universal Product Code", "EAN/UPC")
    strong_substrings = [
        "universalproduct", "upc", "gtin12", "ucc12", "eanupc"
    ]
    other_substrings = [
        "barcode", "gtin", "ean", "sku", "itemcode", "productcode", "partnumber", "mpn", "modelnumber"
    ]

    best = headers[0]
    best_score = -1

    for h in headers:
        n = _norm_header(h)
        score = 0

        # Exact normalized matches
        if n in strong_upc_terms:
            score += 200
        if n in other_terms:
            score += 80

        # Substring matches
        for sub in strong_substrings:
            if sub in n:
                score += 120
        for sub in other_substrings:
            if sub in n:
                score += 40

        # Mild penalty for very generic "code" without other signals
        if n == "code":
            score -= 30

        # Slight bonus if header is short and very specific (e.g., "UPC")
        if n in {"upc", "ean", "gtin"}:
            score += 10

        if score > best_score:
            best_score = score
            best = h

    return best

# ─────────────────────────────────────────────
#  BARCODE IMAGE (centered human-readable text)
# ─────────────────────────────────────────────
def make_barcode_image(text, bar_width=2, height=45, quiet_zone=8):
    text = sanitise(text)

    # Standard Code 39 requires a Start and Stop character ('*')
    # If '*' is missing from the dictionary, its binary representation is '100101101101'
    asterisk = CODE39.get('*', '100101101101')

    # Map each letter/number to its binary string, wrap with start/stop characters,
    # and join them together with a single '0' (the standard inter-character gap)
    encoded_chars = [asterisk] + [CODE39.get(c, '') for c in text] + [asterisk]
    pattern = '0'.join(encoded_chars)

    total_w = quiet_zone + len(pattern) * bar_width + quiet_zone
    img = Image.new('RGB', (total_w, height + 22), 'white')
    draw = ImageDraw.Draw(img)

    # Bars
    x = quiet_zone
    for bit in pattern:
        draw.rectangle([x, 0, x + bar_width - 1, height], fill='black' if bit == '1' else 'white')
        x += bar_width

    # Human-readable text (centered)
    label = f'*{text}*'
    try:
        font = ImageFont.load_default()
    except Exception:
        font = None

    if font is not None:
        # Prefer textbbox if available (Pillow >= 8)
        try:
            bbox = draw.textbbox((0, 0), label, font=font)
            tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
        except Exception:
            tw, th = draw.textsize(label, font=font)
        tx = max(0, (total_w - tw) // 2)
        ty = height + 3
        draw.text((tx, ty), label, fill='black', font=font)
    else:
        # Fallback: place near center (not perfect without measuring)
        draw.text((total_w // 2, height + 3), label, fill='black')

    return img

def pil_to_xl(pil_img, w=200, h=50):
    buf = io.BytesIO()
    pil_img.save(buf, format='PNG')
    buf.seek(0)
    xl = XLImage(buf)
    xl.width, xl.height = w, h
    return xl

# ─────────────────────────────────────────────
#  FILE LOADING
# ─────────────────────────────────────────────
def load_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.xlsx', '.xls', '.xlsm'):
        wb = load_workbook(path, data_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)
        headers = [str(c) if c is not None else '' for c in next(rows_iter)]
        rows = [
            dict(zip(headers, (str(v) if v is not None else '' for v in row)))
            for row in rows_iter if any(v is not None for v in row)
        ]
    else:
        with open(path, newline='', encoding='utf-8-sig') as f:
            reader = csv.DictReader(f)
            headers = list(reader.fieldnames or [])
            rows = [dict(r) for r in reader]
    return rows, headers

# ─────────────────────────────────────────────
#  EXCEL BUILDER
# ─────────────────────────────────────────────
def build_excel(rows, columns, barcode_col, bar_width, bar_height,
                header_color, accent_color, font_name, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Barcodes"

    hdr_font = Font(name=font_name, bold=True, size=11, color="FFFFFF")
    hdr_fill = PatternFill("solid", start_color=header_color)
    alt_fill = PatternFill("solid", start_color=accent_color)
    wht_fill = PatternFill("solid", start_color="FFFFFF")
    val_font = Font(name=font_name, size=10, color="333333")
    idx_font = Font(name=font_name, bold=True, size=10, color="555555")
    ctr      = Alignment(horizontal="center", vertical="center")
    left_mid = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin     = Side(style="thin", color="CCCCCC")
    bdr      = Border(left=thin, right=thin, top=thin, bottom=thin)

    num_data = len(columns)

    # Layout:
    #   A = index
    #   B.. = selected columns (num_data columns)
    #   barcode column = after those => (num_data + 2)
    bc_letter   = get_column_letter(num_data + 2)
    last_letter = bc_letter

    # Title
    ws.merge_cells(f"A1:{last_letter}1")
    ws["A1"] = (f"Barcode Sheet  |  {len(rows)} items  |  "
                f"Generated {datetime.now().strftime('%d %b %Y %H:%M')}")
    ws["A1"].font = Font(name=font_name, bold=True, size=15, color=header_color)
    ws["A1"].alignment = ctr
    ws.row_dimensions[1].height = 36

    # Header row
    ws["A2"].value, ws["A2"].font = "#", hdr_font
    ws["A2"].fill, ws["A2"].alignment, ws["A2"].border = hdr_fill, ctr, bdr
    ws.column_dimensions["A"].width = 5

    # Data column headers (B..)
    for ci, col in enumerate(columns, start=2):  # 2 => column B
        letter = get_column_letter(ci)
        c = ws[f"{letter}2"]
        c.value, c.font, c.fill, c.alignment, c.border = col.title(), hdr_font, hdr_fill, ctr, bdr
        ws.column_dimensions[letter].width = 20

    # Barcode header
    c = ws[f"{bc_letter}2"]
    c.value, c.font, c.fill, c.alignment, c.border = "Barcode", hdr_font, hdr_fill, ctr, bdr
    ws.column_dimensions[bc_letter].width = 38
    ws.row_dimensions[2].height = 24

    # Data rows
    for i, row_data in enumerate(rows):
        rn   = 3 + i
        fill = alt_fill if i % 2 == 0 else wht_fill
        ws.row_dimensions[rn].height = 52

        idx = ws[f"A{rn}"]
        idx.value, idx.font, idx.alignment, idx.fill, idx.border = i + 1, idx_font, ctr, fill, bdr

        for ci, col in enumerate(columns, start=2):  # B..
            letter = get_column_letter(ci)
            c = ws[f"{letter}{rn}"]
            c.value = row_data.get(col, "")
            c.font, c.fill, c.border = val_font, fill, bdr
            c.alignment = left_mid if ci == 2 else ctr

        bc_val  = row_data.get(barcode_col, "")
        bc_cell = ws[f"{bc_letter}{rn}"]
        bc_cell.fill, bc_cell.border = fill, bdr
        if bc_val:
            pil_img = make_barcode_image(bc_val, bar_width=bar_width, height=bar_height)
            xl_img  = pil_to_xl(pil_img)

            # 0-indexed for anchors:
            # Excel column letters: A=1, B=2, ...
            # AnchorMarker col uses 0-indexed column; barcode column index = (num_data + 2) -> 1-indexed
            # so 0-indexed is (num_data + 1)
            col_idx_0 = (num_data + 1)
            row_idx_0 = rn - 1  # 0-indexed row

            xl_img.anchor = TwoCellAnchor(
                _from=AnchorMarker(col=col_idx_0,   colOff=50000, row=row_idx_0, rowOff=30000),
                to=AnchorMarker(  col=col_idx_0 + 1, colOff=0,     row=row_idx_0 + 1, rowOff=0),
            )
            ws.add_image(xl_img)

    # Footer
    fr = 3 + len(rows)
    ws.merge_cells(f"A{fr}:{last_letter}{fr}")
    ws[f"A{fr}"] = f"Format: Code 39  |  Barcode column: '{barcode_col}'  |  Rows: {len(rows)}"
    ws[f"A{fr}"].font = Font(name=font_name, size=9, italic=True, color="888888")
    ws[f"A{fr}"].alignment = ctr
    ws.row_dimensions[fr].height = 18
    ws.freeze_panes = "A3"

    wb.save(output_path)

# ─────────────────────────────────────────────
#  GUI
# ─────────────────────────────────────────────
class BarcodeApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Barcode Excel Generator")
        self.resizable(False, False)
        self.configure(bg="#F0F4F8")

        self.rows        = []
        self.all_columns = []
        self.file_path   = tk.StringVar()
        self.barcode_col = tk.StringVar()
        self.output_path = tk.StringVar()
        self.bar_width   = tk.IntVar(value=2)
        self.bar_height  = tk.IntVar(value=45)
        self.header_color = tk.StringVar(value="1F4E79")
        self.accent_color = tk.StringVar(value="EBF3FB")
        self.font_name    = tk.StringVar(value="Arial")
        self.col_vars     = {}

        self._build_ui()
        self._center()

    def _center(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"+{(sw-w)//2}+{(sh-h)//2}")

    # ── Helpers ──────────────────────────────
    def _section(self, parent, title):
        f = tk.LabelFrame(parent, text=f"  {title}  ", bg="#FFFFFF",
                          fg="#1F4E79", font=("Arial", 10, "bold"),
                          bd=1, relief="groove", padx=10, pady=8)
        f.pack(fill="x", padx=14, pady=(8, 2))
        return f

    def _row(self, parent, label, widget_fn):
        fr = tk.Frame(parent, bg="#FFFFFF")
        fr.pack(fill="x", pady=3)
        tk.Label(fr, text=label, width=22, anchor="w",
                 bg="#FFFFFF", font=("Arial", 9)).pack(side="left")
        widget_fn(fr)
        return fr

    # ── Build UI ─────────────────────────────
    def _build_ui(self):
        ACCENT = "#1F4E79"
        BG     = "#F0F4F8"

        # Header banner
        hdr = tk.Frame(self, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="🔲  Barcode Excel Generator",
                 bg=ACCENT, fg="white", font=("Arial", 15, "bold"),
                 pady=14, padx=16).pack(side="left")

        # ── Step 1 ──────────────────────────
        s1 = self._section(self, "Step 1 — Load CSV or Excel File")

        fr1 = tk.Frame(s1, bg="#FFFFFF"); fr1.pack(fill="x", pady=3)
        tk.Label(fr1, text="Source file:", width=22, anchor="w",
                 bg="#FFFFFF", font=("Arial", 9)).pack(side="left")
        tk.Entry(fr1, textvariable=self.file_path, width=36,
                 font=("Courier", 9)).pack(side="left", padx=(0, 6))
        tk.Button(fr1, text="Browse…", command=self._browse_input,
                  bg=ACCENT, fg="white", relief="flat",
                  font=("Arial", 9), padx=8).pack(side="left")

        btn_row = tk.Frame(s1, bg="#FFFFFF"); btn_row.pack(fill="x", pady=(6,2))
        tk.Button(btn_row, text="Load File →", command=self._load_file,
                  bg="#2E7D32", fg="white", relief="flat",
                  font=("Arial", 10, "bold"), padx=14, pady=5).pack(side="right")

        self.load_status = tk.Label(s1, text="No file loaded.",
                                    bg="#FFFFFF", fg="#888",
                                    font=("Arial", 9, "italic"))
        self.load_status.pack(anchor="w")

        # ── Step 2 ──────────────────────────
        s2 = self._section(self, "Step 2 — Configure Columns")

        def bc_dropdown(fr):
            self.bc_menu = ttk.Combobox(fr, textvariable=self.barcode_col,
                                        state="disabled", width=24,
                                        font=("Arial", 9))
            self.bc_menu.pack(side="left")
        self._row(s2, "Barcode column:", bc_dropdown)

        tk.Label(s2, text="Columns to include:",
                 bg="#FFFFFF", font=("Arial", 9, "bold")).pack(anchor="w", pady=(8,2))
        self.col_frame = tk.Frame(s2, bg="#FFFFFF")
        self.col_frame.pack(fill="x")
        self.col_hint = tk.Label(s2, text="(Load a file to see columns)",
                                 bg="#FFFFFF", fg="#aaa", font=("Arial", 8, "italic"))
        self.col_hint.pack(anchor="w")

        # ── Step 3 ──────────────────────────
        s3 = self._section(self, "Step 3 — Appearance & Output")

        def spin_bar_w(fr):
            ttk.Spinbox(fr, from_=1, to=4, textvariable=self.bar_width,
                        width=6, font=("Arial", 9)).pack(side="left")
        def spin_bar_h(fr):
            ttk.Spinbox(fr, from_=20, to=120, textvariable=self.bar_height,
                        width=6, font=("Arial", 9)).pack(side="left")
        self._row(s3, "Bar width (1–4):", spin_bar_w)
        self._row(s3, "Bar height (px):", spin_bar_h)

        def color_widget(var):
            def make(fr):
                inner = tk.Frame(fr, bg="#FFFFFF"); inner.pack(side="left")
                tk.Entry(inner, textvariable=var, width=10,
                         font=("Courier", 9)).pack(side="left", padx=(0,4))
                preview = tk.Label(inner, text="  ", bg=f"#{var.get()}",
                                   width=3, relief="solid")
                preview.pack(side="left")
                def update(*_):
                    try: preview.config(bg=f"#{var.get()}")
                    except Exception: pass
                var.trace_add("write", update)
            return make

        self._row(s3, "Header colour (hex):", color_widget(self.header_color))
        self._row(s3, "Accent colour (hex):", color_widget(self.accent_color))

        def font_picker(fr):
            ttk.Combobox(fr, textvariable=self.font_name,
                         values=["Arial","Calibri","Times New Roman",
                                 "Courier New","Verdana"],
                         width=18, font=("Arial", 9)).pack(side="left")
        self._row(s3, "Font:", font_picker)

        fr_out = tk.Frame(s3, bg="#FFFFFF"); fr_out.pack(fill="x", pady=3)
        tk.Label(fr_out, text="Output file:", width=22, anchor="w",
                 bg="#FFFFFF", font=("Arial", 9)).pack(side="left")
        tk.Entry(fr_out, textvariable=self.output_path, width=36,
                 font=("Courier", 9)).pack(side="left", padx=(0,6))
        tk.Button(fr_out, text="Browse…", command=self._browse_output,
                  bg=ACCENT, fg="white", relief="flat",
                  font=("Arial", 9), padx=8).pack(side="left")

        # ── Generate ────────────────────────
        btn_frame = tk.Frame(self, bg=BG); btn_frame.pack(fill="x", padx=14, pady=12)
        self.gen_btn = tk.Button(btn_frame, text="⚡  Generate Barcode Excel",
                                 command=self._generate,
                                 bg="#E65100", fg="white", relief="flat",
                                 font=("Arial", 12, "bold"), pady=10,
                                 state="disabled")
        self.gen_btn.pack(fill="x")
        self.progress = ttk.Progressbar(btn_frame, mode="indeterminate")
        self.progress.pack(fill="x", pady=(6,0))

        self.status = tk.Label(self, text="Load a file to begin.",
                               bg=BG, fg="#555", font=("Arial", 9, "italic"))
        self.status.pack(pady=(0,10))

    # ── Event handlers ───────────────────────
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select CSV or Excel file",
            filetypes=[("CSV/Excel files","*.csv *.xlsx *.xls *.xlsm"),
                       ("All files","*.*")])
        if path:
            self.file_path.set(path)
            if not self.output_path.get():
                self.output_path.set(os.path.splitext(path)[0] + "_barcodes.xlsx")

    def _browse_output(self):
        path = filedialog.asksaveasfilename(
            title="Save Excel output as",
            defaultextension=".xlsx",
            filetypes=[("Excel files","*.xlsx")])
        if path:
            self.output_path.set(path)

    def _load_file(self):
        path = self.file_path.get().strip()
        if not path:
            messagebox.showwarning("No file", "Please select a file first.")
            return
        try:
            self.rows, self.all_columns = load_file(path)
        except Exception as e:
            messagebox.showerror("Load error", str(e))
            return
        if not self.rows:
            messagebox.showwarning("Empty", "The file has no data rows.")
            return

        # Populate barcode column dropdown — robust detection (UPC + variants + synonyms)
        self.bc_menu.config(values=self.all_columns, state="readonly")
        default_col = find_barcode_column(self.all_columns) or self.all_columns[0]
        self.barcode_col.set(default_col)

        # Rebuild column checkboxes
        for w in self.col_frame.winfo_children():
            w.destroy()
        self.col_vars.clear()
        for idx, col in enumerate(self.all_columns):
            var = tk.BooleanVar(value=True)
            self.col_vars[col] = var
            r, c = divmod(idx, 4)
            tk.Checkbutton(self.col_frame, text=col, variable=var,
                           bg="#FFFFFF", font=("Arial", 9),
                           activebackground="#FFFFFF").grid(
                               row=r, column=c, sticky="w", padx=6, pady=1)

        self.col_hint.config(text="")
        self.load_status.config(
            text=f"✅  {len(self.rows)} rows · {len(self.all_columns)} columns loaded.",
            fg="#2E7D32")
        self.gen_btn.config(state="normal")
        self.status.config(text="Configure options, then click Generate.")

    def _generate(self):
        barcode_col = self.barcode_col.get()
        if not barcode_col:
            messagebox.showwarning("No barcode column", "Select a barcode column.")
            return

        selected = [c for c, v in self.col_vars.items() if v.get()]
        if not selected:
            messagebox.showwarning("No columns", "Select at least one column.")
            return

        out = self.output_path.get().strip()
        if not out:
            messagebox.showwarning("No output", "Choose an output file path.")
            return

        if barcode_col not in selected:
            selected = [barcode_col] + selected

        self.gen_btn.config(state="disabled")
        self.progress.start(10)
        self.status.config(text="Generating barcodes…", fg="#E65100")

        def run():
            try:
                build_excel(
                    rows=self.rows, columns=selected,
                    barcode_col=barcode_col,
                    bar_width=self.bar_width.get(),
                    bar_height=self.bar_height.get(),
                    header_color=self.header_color.get().lstrip('#'),
                    accent_color=self.accent_color.get().lstrip('#'),
                    font_name=self.font_name.get(),
                    output_path=out,
                )
                self.after(0, self._done, out)
            except Exception as e:
                self.after(0, self._error, str(e))

        Thread(target=run, daemon=True).start()

    def _done(self, path):
        self.progress.stop()
        self.gen_btn.config(state="normal")
        self.status.config(
            text=f"✅  Saved: {os.path.basename(path)}  ({len(self.rows)} barcodes)",
            fg="#2E7D32")
        if messagebox.askyesno("Done!", f"Saved to:\n{path}\n\nOpen it now?"):
            import subprocess, platform
            if   platform.system() == "Darwin":  subprocess.call(["open", path])
            elif platform.system() == "Windows": os.startfile(path)
            else:                                subprocess.call(["xdg-open", path])

    def _error(self, msg):
        self.progress.stop()
        self.gen_btn.config(state="normal")
        self.status.config(text="❌  Error during generation.", fg="#C62828")
        messagebox.showerror("Generation failed", msg)


if __name__ == "__main__":
    app = BarcodeApp()
    app.mainloop()