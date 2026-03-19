# -*- coding: utf-8 -*-
"""
Created on Thu Feb 19 16:15:20 2026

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

# Try to import the Code 128 library
try:
    import barcode
    from barcode.writer import ImageWriter
    HAS_BARCODE_LIB = True
except ImportError:
    HAS_BARCODE_LIB = False

# ─────────────────────────────────────────────
#  CODE 39 ENCODING (Manual Implementation)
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

def _norm_header(s: str) -> str:
    return re.sub(r'[^a-z0-9]+', '', (s or '').strip().lower())

def find_barcode_column(headers):
    if not headers: return None
    strong_upc_terms = {"upc", "upccode", "upcnumber", "universalproductcode", "gtin12", "ucc12", "eanupc", "barcodeupc"}
    other_terms = {"barcode", "barcodedata", "ean", "gtin", "gtin13", "sku", "itemcode", "productcode", "partnumber"}
    strong_substrings = ["universalproduct", "upc", "gtin12", "ucc12", "eanupc"]
    other_substrings = ["barcode", "gtin", "ean", "sku", "itemcode", "partnumber"]

    best, best_score = headers[0], -1
    for h in headers:
        n = _norm_header(h)
        score = 0
        if n in strong_upc_terms: score += 200
        if n in other_terms: score += 80
        for sub in strong_substrings:
            if sub in n: score += 120
        for sub in other_substrings:
            if sub in n: score += 40
        if score > best_score:
            best_score, best = score, h
    return best

# ─────────────────────────────────────────────
#  BARCODE IMAGE GENERATORS
# ─────────────────────────────────────────────

def make_code39_image(text, bar_width=2, height=45, quiet_zone=8):
    text = sanitise(text)
    asterisk = CODE39.get('*', '100101101101')
    encoded_chars = [asterisk] + [CODE39.get(c, '') for c in text] + [asterisk]
    pattern = '0'.join(encoded_chars)

    total_w = quiet_zone + len(pattern) * bar_width + quiet_zone
    img = Image.new('RGB', (total_w, height + 22), 'white')
    draw = ImageDraw.Draw(img)

    x = quiet_zone
    for bit in pattern:
        draw.rectangle([x, 0, x + bar_width - 1, height], fill='black' if bit == '1' else 'white')
        x += bar_width

    label = f'*{text}*'
    try: font = ImageFont.load_default()
    except Exception: font = None

    if font is not None:
        try:
            bbox = draw.textbbox((0, 0), label, font=font)
            tw = bbox[2] - bbox[0]
        except Exception:
            tw, th = draw.textsize(label, font=font)
        tx = max(0, (total_w - tw) // 2)
        draw.text((tx, height + 3), label, fill='black', font=font)
    else:
        draw.text((total_w // 2, height + 3), label, fill='black')
    return img

def make_code128_image(text, bar_width=2, height=45):
    text = str(text).strip()
    if not text:
        return Image.new('RGB', (100, height + 22), 'white')
    try:
        # Scale the module width roughly based on the user's Code 39 bar width selection
        options = {
            'module_width': 0.25 * (bar_width / 2.0),
            'module_height': height * 0.15,
            'quiet_zone': 2.0,
            'font_size': 8,
            'text_distance': 3.0,
        }
        Code128 = barcode.get_barcode_class('code128')
        code = Code128(text, writer=ImageWriter())
        return code.render(writer_options=options)
    except Exception as e:
        img = Image.new('RGB', (150, height + 22), 'white')
        draw = ImageDraw.Draw(img)
        draw.text((10, 10), "Err: 128", fill="red")
        return img

def pil_to_xl(pil_img, max_w=240, h=50):
    # Maintain aspect ratio so barcodes don't stretch and become unscannable
    ratio = h / float(pil_img.height)
    new_w = int(pil_img.width * ratio)
    if new_w > max_w: new_w = max_w

    buf = io.BytesIO()
    pil_img.save(buf, format='PNG')
    buf.seek(0)
    xl = XLImage(buf)
    xl.width, xl.height = new_w, h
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

    # Columns:
    # A = index
    # B... = selected data columns
    # num_data + 2 = Code 39
    # num_data + 3 = Code 128
    c39_letter = get_column_letter(num_data + 2)
    c128_letter = get_column_letter(num_data + 3)
    last_letter = c128_letter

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
    for ci, col in enumerate(columns, start=2):
        letter = get_column_letter(ci)
        c = ws[f"{letter}2"]
        c.value, c.font, c.fill, c.alignment, c.border = col.title(), hdr_font, hdr_fill, ctr, bdr
        ws.column_dimensions[letter].width = 20

    # Code 39 header
    c39 = ws[f"{c39_letter}2"]
    c39.value, c39.font, c39.fill, c39.alignment, c39.border = "Code 39", hdr_font, hdr_fill, ctr, bdr
    ws.column_dimensions[c39_letter].width = 38

    # Code 128 header
    c128 = ws[f"{c128_letter}2"]
    c128.value, c128.font, c128.fill, c128.alignment, c128.border = "Code 128", hdr_font, hdr_fill, ctr, bdr
    ws.column_dimensions[c128_letter].width = 38

    ws.row_dimensions[2].height = 24

    # Data rows
    for i, row_data in enumerate(rows):
        rn   = 3 + i
        fill = alt_fill if i % 2 == 0 else wht_fill
        ws.row_dimensions[rn].height = 52

        idx = ws[f"A{rn}"]
        idx.value, idx.font, idx.alignment, idx.fill, idx.border = i + 1, idx_font, ctr, fill, bdr

        for ci, col in enumerate(columns, start=2):
            letter = get_column_letter(ci)
            c = ws[f"{letter}{rn}"]
            c.value = row_data.get(col, "")
            c.font, c.fill, c.border = val_font, fill, bdr
            c.alignment = left_mid if ci == 2 else ctr

        bc_val = row_data.get(barcode_col, "")

        # Format Cells
        cell_39 = ws[f"{c39_letter}{rn}"]
        cell_128 = ws[f"{c128_letter}{rn}"]
        cell_39.fill, cell_39.border = fill, bdr
        cell_128.fill, cell_128.border = fill, bdr

        if bc_val:
            # Code 39 Image
            pil_39 = make_code39_image(bc_val, bar_width=bar_width, height=bar_height)
            xl_39  = pil_to_xl(pil_39, h=bar_height)
            col_idx_39 = num_data + 1 # 0-indexed column

            xl_39.anchor = TwoCellAnchor(
                _from=AnchorMarker(col=col_idx_39, colOff=50000, row=rn-1, rowOff=30000),
                to=AnchorMarker(col=col_idx_39 + 1, colOff=0, row=rn, rowOff=0)
            )
            ws.add_image(xl_39)

            # Code 128 Image
            if HAS_BARCODE_LIB:
                pil_128 = make_code128_image(bc_val, bar_width=bar_width, height=bar_height)
                xl_128 = pil_to_xl(pil_128, h=bar_height)
                col_idx_128 = num_data + 2

                xl_128.anchor = TwoCellAnchor(
                    _from=AnchorMarker(col=col_idx_128, colOff=50000, row=rn-1, rowOff=30000),
                    to=AnchorMarker(col=col_idx_128 + 1, colOff=0, row=rn, rowOff=0)
                )
                ws.add_image(xl_128)

    # Force all text data columns to text format to protect leading zeros
    for ci in range(2, num_data + 2):
        letter = get_column_letter(ci)
        for r in range(2, len(rows) + 4):
            ws[f"{letter}{r}"].number_format = '@'

    # Footer
    fr = 3 + len(rows)
    ws.merge_cells(f"A{fr}:{last_letter}{fr}")
    ws[f"A{fr}"] = f"Generated Barcodes  |  Source column: '{barcode_col}'  |  Rows: {len(rows)}"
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

    def _build_ui(self):
        ACCENT = "#1F4E79"
        BG     = "#F0F4F8"

        hdr = tk.Frame(self, bg=ACCENT)
        hdr.pack(fill="x")
        tk.Label(hdr, text="🔲  Barcode Excel Generator",
                 bg=ACCENT, fg="white", font=("Arial", 15, "bold"),
                 pady=14, padx=16).pack(side="left")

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

        self.bc_menu.config(values=self.all_columns, state="readonly")
        default_col = find_barcode_column(self.all_columns) or self.all_columns[0]
        self.barcode_col.set(default_col)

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
        if not HAS_BARCODE_LIB:
            messagebox.showerror("Missing Requirement", "To generate Code 128 barcodes, you must install the python-barcode library.\n\nPlease open your command prompt/terminal and run:\npip install python-barcode")
            return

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