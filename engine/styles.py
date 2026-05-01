"""
LifeSheetCo Sheet Engine — Shared Styles
Bestseller-grade visual standard matching top Etsy sellers.
Color scheme: sage green / blush pink / cream (proven top-seller palette).
"""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Palette ────────────────────────────────────────────────────
P = {
    "dark":        "2C3E35",   # deep forest green  — headers
    "sage":        "8FAF8F",   # medium sage green  — accents
    "sage_light":  "C8D8C0",   # light sage         — col headers
    "sage_xlight": "E8F0E8",   # very light sage    — alt rows
    "blush":       "D4A5A0",   # blush pink         — highlights
    "blush_light": "EDD5D0",   # light blush        — alternate rows
    "cream":       "F8F4EF",   # off-white          — background
    "white":       "FFFFFF",
    "row_even":    "FFFFFF",
    "row_odd":     "F2EDE8",
    "border":      "C8C0B8",
    "dark_text":   "2C3232",
    "mid_text":    "5A6060",
    "muted":       "8A9090",
    # input / formula convention (industry standard)
    "blue_input":  "0000FF",   # hardcoded user inputs
    "black_calc":  "000000",   # formula / calculated
    "green_link":  "006400",   # cross-sheet links
}

CUR  = '$#,##0.00'
CUR0 = '$#,##0;($#,##0);"-"'
PCT  = '0.0%'
MONTHS = ["January","February","March","April","May","June",
          "July","August","September","October","November","December"]
MON3   = ["Jan","Feb","Mar","Apr","May","Jun",
          "Jul","Aug","Sep","Oct","Nov","Dec"]

# ── Style factories ────────────────────────────────────────────
def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(size=9, bold=False, color=None, italic=False):
    return Font(name="Calibri", size=size, bold=bold,
                color=color or P["dark_text"], italic=italic)

def input_font(size=9):
    """Blue — user-editable hardcoded input."""
    return Font(name="Calibri", size=size, color=P["blue_input"])

def calc_font(size=9, bold=False):
    """Black — formula / calculated cell."""
    return Font(name="Calibri", size=size, bold=bold, color=P["black_calc"])

def link_font(size=9, bold=False):
    """Dark green — cross-sheet reference."""
    return Font(name="Calibri", size=size, bold=bold, color=P["green_link"])

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def border(color=None):
    s = Side(style="thin", color=color or P["border"])
    return Border(left=s, right=s, top=s, bottom=s)

def thick_top_border():
    t = Side(style="medium", color=P["dark"])
    s = Side(style="thin",   color=P["border"])
    return Border(top=t, left=s, right=s, bottom=s)

# ── Cell writers ───────────────────────────────────────────────
def hdr(ws, row, col, text, bg="dark", fg="white", size=10,
        bold=True, h_align="center"):
    """Dark header cell."""
    c = ws.cell(row=row, column=col, value=text)
    c.fill  = fill(P[bg])
    c.font  = Font(name="Calibri", size=size, bold=bold,
                   color=P[fg] if fg in P else fg)
    c.alignment = align(h_align)
    c.border = border()
    return c

def subhdr(ws, row, col, text, bg="sage_light", size=9, bold=True):
    """Column sub-header (sage light background)."""
    c = ws.cell(row=row, column=col, value=text)
    c.fill  = fill(P[bg])
    c.font  = Font(name="Calibri", size=size, bold=bold,
                   color=P["dark_text"])
    c.alignment = align("center")
    c.border = border()
    return c

def inp(ws, row, col, value=0, fmt=CUR, h_align="center"):
    """Blue input cell — user editable."""
    c = ws.cell(row=row, column=col, value=value)
    c.font   = input_font()
    c.fill   = fill(P["white"])
    c.alignment = align(h_align)
    c.number_format = fmt
    c.border = border()
    return c

def fml(ws, row, col, formula, fmt=CUR, h_align="center",
        bold=False, bg="white", fg="black_calc"):
    """Black formula cell."""
    c = ws.cell(row=row, column=col, value=formula)
    c.font   = Font(name="Calibri", size=9, bold=bold,
                    color=P[fg] if fg in P else fg)
    c.fill   = fill(P[bg] if bg in P else bg)
    c.alignment = align(h_align)
    c.number_format = fmt
    c.border = border()
    return c

def lnk(ws, row, col, formula, fmt=CUR, h_align="center", bold=False):
    """Green cross-sheet link cell."""
    c = ws.cell(row=row, column=col, value=formula)
    c.font   = link_font(bold=bold)
    c.fill   = fill(P["white"])
    c.alignment = align(h_align)
    c.number_format = fmt
    c.border = border()
    return c

def txt(ws, row, col, text, bg="white", bold=False, size=9,
        h_align="left", fg="dark_text"):
    """Plain text / label cell."""
    c = ws.cell(row=row, column=col, value=text)
    c.font   = Font(name="Calibri", size=size, bold=bold,
                    color=P[fg] if fg in P else fg)
    c.fill   = fill(P[bg] if bg in P else bg)
    c.alignment = align(h_align)
    c.border = border()
    return c

def total_row(ws, row, col, formula_or_val, fmt=CUR,
              bg="dark", fg="white"):
    """Totals / summary row — dark bg, white text."""
    c = ws.cell(row=row, column=col, value=formula_or_val)
    c.font   = Font(name="Calibri", size=9, bold=True, color=P[fg])
    c.fill   = fill(P[bg])
    c.alignment = align("center")
    c.number_format = fmt
    c.border = border()
    return c

# ── Merge helpers ──────────────────────────────────────────────
def merge_hdr(ws, row, c1, c2, text, bg="dark", fg="white",
              size=11, bold=True, h_align="left"):
    ws.merge_cells(start_row=row, start_column=c1,
                   end_row=row, end_column=c2)
    c = ws.cell(row=row, column=c1, value=text)
    c.fill  = fill(P[bg])
    c.font  = Font(name="Calibri", size=size, bold=bold,
                   color=P[fg] if fg in P else fg)
    c.alignment = Alignment(horizontal=h_align, vertical="center",
                            indent=1 if h_align=="left" else 0)
    c.border = border()
    return c

def merge_txt(ws, row, c1, c2, text, bg="cream", fg="dark_text",
              size=9, bold=False, h_align="center"):
    ws.merge_cells(start_row=row, start_column=c1,
                   end_row=row, end_column=c2)
    c = ws.cell(row=row, column=c1, value=text)
    c.fill  = fill(P[bg] if bg in P else bg)
    c.font  = Font(name="Calibri", size=size, bold=bold,
                   color=P[fg] if fg in P else fg)
    c.alignment = align(h_align)
    c.border = border()
    return c

# ── Sheet cosmetics ────────────────────────────────────────────
def setup_sheet(ws, zoom=85):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = zoom

def set_col_widths(ws, mapping):
    """mapping: {col_letter_or_number: width}"""
    for k, w in mapping.items():
        letter = k if isinstance(k, str) else get_column_letter(k)
        ws.column_dimensions[letter].width = w

def set_row_heights(ws, mapping):
    """mapping: {row_number: height}"""
    for r, h in mapping.items():
        ws.row_dimensions[r].height = h

def row_bg(i):
    """Alternating row background — even=white, odd=blush_light."""
    return P["row_even"] if i % 2 == 0 else P["row_odd"]
