"""
Dynamic Barcode Excel Generator
================================
Usage:
    python barcode_excel_dynamic.py                  # uses default CSV (products.csv)
    python barcode_excel_dynamic.py my_data.csv      # custom CSV file
    python barcode_excel_dynamic.py --demo           # run with built-in demo data

CSV Format (header row required):
    name,sku,category
    Wireless Mouse,WM-2024-BLK,Electronics
    ...

Requirements:
    pip install openpyxl pillow
"""

import sys
import io
import os
import csv
from datetime import datetime
from PIL import Image, ImageDraw, ImageFont
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor

# ─────────────────────────────────────────────
#  CONFIG — edit these to customise the output
# ─────────────────────────────────────────────
CONFIG = {
    # Output file
    "output_file": "barcodes_output.xlsx",

    # Barcode appearance
    "bar_width": 2,          # width of each bar/space in pixels (1–4)
    "bar_height": 45,        # height of barcode bars in pixels
    "quiet_zone": 8,         # blank margin on each side of barcode (pixels)
    "barcode_cell_width": 38,  # Excel column width for barcode column
    "row_height": 52,          # Excel row height in points

    # Sheet appearance
    "header_color": "1F4E79",   # dark blue header background (hex, no #)
    "accent_color": "EBF3FB",   # alternating row background (hex, no #)
    "font_name": "Arial",

    # Columns to include from CSV (must match CSV headers exactly)
    # Set to None to auto-detect all columns from the CSV
    "csv_columns": None,  # e.g. ["name", "sku", "category"] or None

    # Which CSV column contains the barcode value (must exist in CSV)
    "barcode_column": "sku",

    # CSV delimiter
    "csv_delimiter": ",",
}

# ─────────────────────────────────────────────
#  DEMO DATA (used when --demo flag is passed)
# ─────────────────────────────────────────────
DEMO_DATA = [
    {"name": "Wireless Mouse",    "sku": "WM-2024-BLK",  "category": "Electronics"},
    {"name": "USB-C Hub 7-Port",  "sku": "HUB-7P-SLV",   "category": "Electronics"},
    {"name": "Desk Lamp LED",     "sku": "DL-LED-WHT",   "category": "Office"},
    {"name": "Notebook A5 Grid",  "sku": "NB-A5-GRD",    "category": "Stationery"},
    {"name": "Coffee Mug 350ml",  "sku": "MUG-350-BLU",  "category": "Kitchen"},
    {"name": "HDMI Cable 2m",     "sku": "CBL-HDMI-2M",  "category": "Electronics"},
    {"name": "Sticky Notes Pack", "sku": "SN-YEL-100",   "category": "Stationery"},
    {"name": "Mechanical Pencil", "sku": "MP-0.5-BLK",   "category": "Stationery"},
]

# ─────────────────────────────────────────────
#  CODE 39 ENCODING TABLE
# ─────────────────────────────────────────────
CODE39 = {
    '0': '101001101101', '1': '110100101011', '2': '101100101011',
    '3': '110110010101', '4': '101001101011', '5': '110100110101',
    '6': '101100110101', '7': '101001011011', '8': '110100101101',
    '9': '101100101101', 'A': '110101001011', 'B': '101101001011',
    'C': '110110100101', 'D': '101011001011', 'E': '110101100101',
    'F': '101101100101', 'G': '101010011011', 'H': '110101001101',
    'I': '101101001101', 'J': '101011001101', 'K': '110101010011',
    'L': '101101010011', 'M': '110110101001', 'N': '101011010011',
    'O': '110101101001', 'P': '101101101001', 'Q': '101010110011',
    'R': '110101011001', 'S': '101101011001', 'T': '101011011001',
    'U': '110010101011', 'V': '100110101011', 'W': '110011010101',
    'X': '100101101011', 'Y': '110010110101', 'Z': '100110110101',
    '-': '100101011011', '.': '110010101101', ' ': '100110101101',
    '$': '100100100101', '/': '100100101001', '+': '100101001001',
    '%': '101001001001', '*': '100101101101',
}

VALID_CHARS = set(CODE39.keys()) - {'*'}


def sanitise_for_code39(text: str) -> str:
    """Convert text to Code 39 compatible characters."""
    text = text.upper()
    return ''.join(c if c in VALID_CHARS else '-' for c in text)


def make_barcode_image(text: str, bar_width: int, height: int, quiet_zone: int) -> Image.Image:
    """Render a Code 39 barcode as a PIL Image."""
    text = sanitise_for_code39(text)
    pattern = CODE39['*']
    for ch in text:
        pattern += '0' + CODE39[ch]
    pattern += '0' + CODE39['*']

    total_width = quiet_zone + len(pattern) * bar_width + quiet_zone
    img = Image.new('RGB', (total_width, height + 20), 'white')
    draw = ImageDraw.Draw(img)

    x = quiet_zone
    for bit in pattern:
        color = 'black' if bit == '1' else 'white'
        draw.rectangle([x, 0, x + bar_width - 1, height], fill=color)
        x += bar_width

    try:
        font = ImageFont.load_default()
    except Exception:
        font = None
    draw.text((total_width // 2, height + 3), f'*{text}*', fill='black', font=font)
    return img


def pil_to_xl_image(pil_img: Image.Image, width_px: int, height_px: int) -> XLImage:
    """Convert a PIL image to an openpyxl XLImage."""
    buf = io.BytesIO()
    pil_img.save(buf, format='PNG')
    buf.seek(0)
    xl = XLImage(buf)
    xl.width = width_px
    xl.height = height_px
    return xl


def load_csv(filepath: str, delimiter: str) -> tuple[list[dict], list[str]]:
    """Load rows from a CSV file. Returns (rows, columns)."""
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"CSV file not found: '{filepath}'")
    with open(filepath, newline='', encoding='utf-8-sig') as f:
        reader = csv.DictReader(f, delimiter=delimiter)
        rows = [row for row in reader]
    if not rows:
        raise ValueError("CSV file is empty or has no data rows.")
    columns = list(rows[0].keys())
    return rows, columns


def build_workbook(rows: list[dict], columns: list[str], cfg: dict) -> Workbook:
    """Build the Excel workbook with barcodes."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Barcodes"

    barcode_col = cfg["barcode_column"]
    if barcode_col not in columns:
        raise ValueError(
            f"Barcode column '{barcode_col}' not found in CSV. "
            f"Available columns: {columns}"
        )

    # Display columns = all columns except barcode column (it gets its own Barcode column)
    display_cols = [c for c in columns if c != barcode_col]
    # Ensure barcode column value is also visible as a regular column
    all_display = [barcode_col] + display_cols  # barcode value first, then rest
    excel_headers = [c.title() for c in all_display] + ["Barcode Image"]

    # ── Styles ──────────────────────────────────
    hdr_font  = Font(name=cfg["font_name"], bold=True, size=11, color="FFFFFF")
    hdr_fill  = PatternFill("solid", start_color=cfg["header_color"])
    alt_fill  = PatternFill("solid", start_color=cfg["accent_color"])
    wht_fill  = PatternFill("solid", start_color="FFFFFF")
    val_font  = Font(name=cfg["font_name"], size=10, color="333333")
    idx_font  = Font(name=cfg["font_name"], bold=True, size=10, color="555555")
    ctr       = Alignment(horizontal="center", vertical="center")
    left_mid  = Alignment(horizontal="left",   vertical="center", wrap_text=True)
    thin      = Side(style="thin", color="CCCCCC")
    bdr       = Border(left=thin, right=thin, top=thin, bottom=thin)

    num_data_cols = len(all_display)
    barcode_excel_col = num_data_cols + 2  # +1 for index col, +1 for barcode image col

    # ── Title row ───────────────────────────────
    last_col_letter = chr(ord('A') + num_data_cols + 1)  # A=index, then data, then barcode
    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = f"Barcode Sheet  |  {len(rows)} items  |  Generated {datetime.now().strftime('%d %b %Y %H:%M')}"
    ws["A1"].font = Font(name=cfg["font_name"], bold=True, size=15, color=cfg["header_color"])
    ws["A1"].alignment = ctr
    ws.row_dimensions[1].height = 36

    # ── Header row ──────────────────────────────
    ws["A2"] = "#"
    ws["A2"].font = hdr_font
    ws["A2"].fill = hdr_fill
    ws["A2"].alignment = ctr
    ws["A2"].border = bdr
    ws.column_dimensions["A"].width = 5

    for col_i, header in enumerate(excel_headers, start=2):
        col_letter = chr(ord('A') + col_i - 1)
        cell = ws[f"{col_letter}2"]
        cell.value = header
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = ctr
        cell.border = bdr

    ws.row_dimensions[2].height = 24

    # ── Column widths ────────────────────────────
    # First data column (barcode value): slightly wider
    ws.column_dimensions["B"].width = 18
    for col_i in range(1, num_data_cols):
        ws.column_dimensions[chr(ord('B') + col_i)].width = 20
    # Last column = barcode image
    ws.column_dimensions[chr(ord('A') + num_data_cols + 1)].width = cfg["barcode_cell_width"]

    # ── Data rows ────────────────────────────────
    start_row = 3
    for i, row_data in enumerate(rows):
        row_num = start_row + i
        ws.row_dimensions[row_num].height = cfg["row_height"]
        fill = alt_fill if i % 2 == 0 else wht_fill

        # Index cell
        idx_cell = ws[f"A{row_num}"]
        idx_cell.value = i + 1
        idx_cell.font = idx_font
        idx_cell.alignment = ctr
        idx_cell.fill = fill
        idx_cell.border = bdr

        # Data cells
        for col_i, col_key in enumerate(all_display, start=2):
            col_letter = chr(ord('A') + col_i - 1)
            cell = ws[f"{col_letter}{row_num}"]
            cell.value = row_data.get(col_key, "")
            cell.font = val_font
            cell.alignment = ctr if col_i > 2 else left_mid
            cell.fill = fill
            cell.border = bdr

        # Barcode image cell
        barcode_col_letter = chr(ord('A') + num_data_cols + 1)
        bc_cell = ws[f"{barcode_col_letter}{row_num}"]
        bc_cell.fill = fill
        bc_cell.border = bdr

        barcode_value = row_data.get(barcode_col, "")
        if barcode_value:
            pil_img = make_barcode_image(
                barcode_value,
                bar_width=cfg["bar_width"],
                height=cfg["bar_height"],
                quiet_zone=cfg["quiet_zone"],
            )
            xl_img = pil_to_xl_image(pil_img, width_px=200, height_px=50)
            col_idx = num_data_cols + 1  # 0-based column index for anchor
            row_idx = row_num - 1        # 0-based row index
            xl_img.anchor = TwoCellAnchor(
                _from=AnchorMarker(col=col_idx, colOff=50000, row=row_idx, rowOff=30000),
                to=AnchorMarker(col=col_idx + 1, colOff=0, row=row_idx + 1, rowOff=0),
            )
            ws.add_image(xl_img)

    # ── Footer ───────────────────────────────────
    footer_row = start_row + len(rows)
    ws.merge_cells(f"A{footer_row}:{last_col_letter}{footer_row}")
    ws[f"A{footer_row}"] = (
        f"Format: Code 39  |  Barcode column: '{barcode_col}'  |  "
        f"Total rows: {len(rows)}"
    )
    ws[f"A{footer_row}"].font = Font(name=cfg["font_name"], size=9, italic=True, color="888888")
    ws[f"A{footer_row}"].alignment = ctr
    ws.row_dimensions[footer_row].height = 18

    # ── Freeze panes (keep headers visible) ──────
    ws.freeze_panes = "A3"

    # ── Instructions sheet ───────────────────────
    ws2 = wb.create_sheet("How to Use")
    ws2.column_dimensions["A"].width = 70
    ws2["A1"] = "How to Use This Barcode Generator"
    ws2["A1"].font = Font(name=cfg["font_name"], bold=True, size=16, color=cfg["header_color"])

    instructions = [
        "",
        "RUNNING THE SCRIPT",
        "  python barcode_excel_dynamic.py                 # uses products.csv",
        "  python barcode_excel_dynamic.py my_data.csv     # custom CSV file",
        "  python barcode_excel_dynamic.py --demo          # built-in demo data",
        "",
        "CSV FORMAT",
        "  • First row must be a header row",
        f"  • Must include a column named '{barcode_col}' (or change barcode_column in CONFIG)",
        "  • Example:  name,sku,category",
        "              Widget A,SKU-001,Tools",
        "",
        "CONFIG OPTIONS (edit at top of script)",
        "  • output_file       — name of the generated Excel file",
        "  • bar_width         — thickness of each bar (1–4, default 2)",
        "  • bar_height        — height of barcode bars in pixels",
        "  • barcode_column    — which CSV column to encode as barcode",
        "  • header_color      — hex colour for header row background",
        "  • accent_color      — hex colour for alternating rows",
        "",
        "SUPPORTED CHARACTERS (Code 39)",
        "  A–Z, 0–9, and:  - . $ / + % SPACE",
        "  Any unsupported character is replaced with '-'",
        "",
        "SCANNING & PRINTING",
        "  • Any standard 1D barcode scanner reads Code 39",
        "  • Print at 100% scale for best results",
        "  • Laser printing preferred over inkjet",
    ]

    for r, line in enumerate(instructions, start=2):
        ws2[f"A{r}"] = line
        if line and not line.startswith(" "):
            ws2[f"A{r}"].font = Font(name=cfg["font_name"], bold=True, size=11, color=cfg["header_color"])
        else:
            ws2[f"A{r}"].font = Font(name=cfg["font_name"], size=10, color="333333")
        ws2.row_dimensions[r].height = 16

    return wb


def write_demo_csv(path: str):
    """Write demo data to a CSV file for reference."""
    with open(path, "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["name", "sku", "category"])
        writer.writeheader()
        writer.writerows(DEMO_DATA)
    print(f"  Demo CSV written to: {path}")


def main():
    args = sys.argv[1:]
    demo_mode = "--demo" in args
    csv_args = [a for a in args if not a.startswith("--")]

    if demo_mode:
        print("Running in demo mode...")
        rows = DEMO_DATA
        columns = list(rows[0].keys())
    else:
        csv_path = csv_args[0] if csv_args else "products.csv"

        # If default CSV doesn't exist, create a demo one and use it
        if not os.path.exists(csv_path) and csv_path == "products.csv":
            print(f"  '{csv_path}' not found — creating demo CSV...")
            write_demo_csv(csv_path)

        print(f"Loading data from: {csv_path}")
        rows, columns = load_csv(csv_path, CONFIG["csv_delimiter"])

        # Use only specified columns if set in CONFIG
        if CONFIG["csv_columns"]:
            missing = [c for c in CONFIG["csv_columns"] if c not in columns]
            if missing:
                raise ValueError(f"Columns not found in CSV: {missing}. Available: {columns}")
            columns = CONFIG["csv_columns"]
            rows = [{k: r[k] for k in columns} for r in rows]

    print(f"  {len(rows)} rows loaded, columns: {columns}")
    print(f"  Barcode column: '{CONFIG['barcode_column']}'")

    wb = build_workbook(rows, columns, CONFIG)
    out = CONFIG["output_file"]
    wb.save(out)
    print(f"\n✅  Saved: {out}  ({len(rows)} barcodes generated)")


if __name__ == "__main__":
    main()