#!/usr/bin/env python3
"""
Format an Excel file to match the style of the provided desired_output.xlsx example.

Usage:
    python3 format.py <unformatted.xlsx>
    # saves as <unformatted_formatted.xlsx>

Dependency:
    pip install openpyxl
"""

import sys
import os
from typing import Optional
from collections import Counter

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.styles import Border as XLBorder, Side
from openpyxl.utils import get_column_letter

# ==========
# STYLE PRESETS (captured from your desired_output.xlsx)
# ==========

# Header style
HEADER_FONT_NAME   = "Calibri"
HEADER_FONT_SIZE   = 11
HEADER_FONT_BOLD   = True
HEADER_FONT_COLOR  = "FF1D2129"  # safe aRGB hex
HEADER_FILL_ARGB   = "FFF5F6FA"  # light gray fill
HEADER_BORDER_SIDE = Side(style="thin", color=None)  # thin bottom border

# Data style (general-purpose, matches your example’s simple body styling)
DATA_FONT_NAME   = "Calibri"
DATA_FONT_SIZE   = 11
DATA_WRAP_TEXT   = False  # your template did not wrap; adjust to True if needed

# Row heights (from the template: data rows at 96 pt; header left as-is)
DATA_ROW_HEIGHT  = 96.0   # apply to all data rows

# Column widths observed in the template (others left default)
# Only set those explicitly present in the template to avoid surprises
TEMPLATE_COLUMN_WIDTHS = {
    "A": 21.5,
    "B": 25.5,
    "D": 27.1640625,
    "F": 15.6640625,
}

# ==========
# helpers
# ==========

def detect_header_row(ws) -> int:
    """
    Heuristic: the first row (within the first 10) where at least half of the cells
    are bold or have a fill is considered the header row. Falls back to row 1.
    """
    for r in range(1, min(ws.max_row, 10) + 1):
        bolds = 0
        fills = 0
        nonempty = 0
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            val = cell.value
            if val not in (None, ""):
                nonempty += 1
            if getattr(cell.font, "b", False):
                bolds += 1
            pt = getattr(cell.fill, "patternType", None)
            if pt not in (None, "none"):
                fills += 1
        if nonempty and (bolds >= max(1, ws.max_column // 2) or fills >= max(1, ws.max_column // 2)):
            return r
    return 1

def unmerge_all(ws):
    merges = list(ws.merged_cells.ranges)
    for rng in merges:
        ws.unmerge_cells(str(rng))

def apply_header_style(cell):
    # font
    cell.font = Font(
        name=HEADER_FONT_NAME,
        size=HEADER_FONT_SIZE,
        bold=HEADER_FONT_BOLD,
        color=HEADER_FONT_COLOR
    )
    # fill
    cell.fill = PatternFill(patternType="solid", fgColor=HEADER_FILL_ARGB)
    # alignment (match template: left/top)
    cell.alignment = Alignment(horizontal="left", vertical="top", wrap_text=False)
    # bottom border thin
    cell.border = XLBorder(
        left=cell.border.left,
        right=cell.border.right,
        top=cell.border.top,
        bottom=HEADER_BORDER_SIDE,
    )

def apply_data_style(cell):
    # font
    cell.font = Font(
        name=DATA_FONT_NAME,
        size=DATA_FONT_SIZE,
        bold=False
    )
    # fill: none (template body looked unfilled)
    # alignment: left/top, wrapping off (adjust if you need wrapping)
    cell.alignment = Alignment(
        horizontal="left",
        vertical="top",
        wrap_text=DATA_WRAP_TEXT
    )
    # keep number formats as-is to avoid mangling numbers/dates
    # borders: none (leave existing)

def apply_column_widths(ws):
    for col_letter, width in TEMPLATE_COLUMN_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

def apply_row_heights(ws, header_row):
    # keep header row height as-is; set data rows to template value
    for r in range(header_row + 1, ws.max_row + 1):
        ws.row_dimensions[r].height = DATA_ROW_HEIGHT

def apply_autofilter(ws, header_row):
    # simple table-like autofilter from header row to last row/col
    if ws.max_row >= header_row:
        last_col = get_column_letter(ws.max_column)
        ws.auto_filter.ref = f"A{header_row}:{last_col}{ws.max_row}"

def format_like_desired(input_path: str, output_path: Optional[str] = None, sheet_name: Optional[str] = None):
    wb = load_workbook(input_path)
    ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active

    # Remove all merges to match template (template had none)
    unmerge_all(ws)

    # Detect header
    header_row = detect_header_row(ws)

    # Columns widths from template
    apply_column_widths(ws)

    # Header styling
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(header_row, c)
        apply_header_style(cell)

    # Data styling (all rows below header)
    for r in range(header_row + 1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            apply_data_style(ws.cell(r, c))

    # Row heights as per template
    apply_row_heights(ws, header_row)

    # Autofilter (template had none; adding it improves usability and mirrors earlier behavior)
    apply_autofilter(ws, header_row)

    # No freeze panes in the template; ensure none
    ws.freeze_panes = None

    # Save
    if not output_path:
        stem, ext = os.path.splitext(input_path)
        output_path = f"{stem}_formatted{ext}"
    wb.save(output_path)
    return output_path

def main(argv):
    if len(argv) < 2:
        print("Usage: python3 format.py <unformatted.xlsx>")
        sys.exit(1)
    inp = argv[1]
    if not os.path.isfile(inp):
        print(f"File not found: {inp}")
        sys.exit(1)
    out = None  # will default to <input>_formatted.xlsx
    out_path = format_like_desired(inp, out)
    print(f"Saved: {out_path}")

if __name__ == "__main__":
    main(sys.argv)
