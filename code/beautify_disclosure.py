"""
beautify_disclosure.py
======================
Reads the food companies disclosure indicator Excel and creates a beautified
version where every company gets its own formatted tab.

The layout mirrors the original sheet structure:
  - Descriptor columns: Sl_No | Indicator Type | Section | Subsection | Question
  - Then for each FY: Disclosure_Status | Information_Status | Remark
  - The duplicate "FY 2023-24" header is corrected to "FY 2024-25"

Colour coding per row:
  - Indicator Type  →  General / Process / Essential / Leadership (distinct bg)
  - Disclosure cell →  Yes (green) | Partial (amber) | No (red)

HOW TO RUN
----------
  pip install pandas openpyxl
  python3 beautify_disclosure.py
"""

import os
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
#  CONFIGURATION
# ─────────────────────────────────────────────
BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
INPUT_FILE  = os.path.join(BASE_DIR, "Indicator_data_of_food_companies.xlsx")
OUTPUT_DIR  = os.path.join(BASE_DIR, "Scored_Output")
os.makedirs(OUTPUT_DIR, exist_ok=True)
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "Food_Companies_Beautified.xlsx")

SKIP_SHEETS = {"COUNT "}

# FY labels — the duplicate "FY 2023-24" at col 17 is renamed to "FY 2024-25"
FY_LABELS = [
    "FY 2020-21",
    "FY 2021-22",
    "FY 2022-23",
    "FY 2023-24",
    "FY 2024-25",
]

# Sub-columns per FY (0-based indices in source)
#   disc_col = Disclosure_Status
#   info_col = Information_Status
#   rem_col  = remark
FY_COLS = [
    (5,  6,  7),   # FY 2020-21
    (8,  9,  10),  # FY 2021-22
    (11, 12, 13),  # FY 2022-23
    (14, 15, 16),  # FY 2023-24
    (17, 18, 19),  # FY 2024-25
]

# ─────────────────────────────────────────────
#  COLOUR PALETTE
# ─────────────────────────────────────────────
# Title / main header
C_TITLE_BG   = "1F4E79"   # dark navy
C_TITLE_FG   = "FFFFFF"

# FY header band colours (one per FY)
FY_BAND_BG   = ["1A6496", "1E7A45", "7B5E00", "7B2020", "4A235A"]
FY_BAND_FG   = "FFFFFF"

# Sub-header row (Disclosure / Info / Remark)
C_SUBHDR_BG  = "D9E1F2"
C_SUBHDR_FG  = "1F4E79"

# Descriptor columns (fixed left side)
C_DESC_BG    = "F2F2F2"
C_DESC_FG    = "1A1A1A"

# Indicator Type row tints (alternating with stripes)
TYPE_COLORS = {
    "General"    : "E8F4FD",
    "Process"    : "E8F5E9",
    "Essential"  : "FFF8E1",
    "Leadership" : "FCE4EC",
}
TYPE_LABEL_COLORS = {
    "General"    : "1565C0",
    "Process"    : "2E7D32",
    "Essential"  : "F57F17",
    "Leadership" : "880E4F",
}

# Disclosure cell fills
C_YES        = "C6EFCE"
C_YES_FG     = "276221"
C_PARTIAL    = "FFEB9C"
C_PARTIAL_FG = "7D6608"
C_NO         = "FFC7CE"
C_NO_FG      = "9C0006"
C_BLANK      = "FAFAFA"

# ─────────────────────────────────────────────
#  STYLE HELPERS
# ─────────────────────────────────────────────
def font(color="000000", size=9, bold=False, italic=False):
    return Font(name="Arial", color=color, size=size, bold=bold, italic=italic)

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def align(h="center", v="center", wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def border(style="thin", color="BFBFBF"):
    s = Side(style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def thick_bottom(color="9E9E9E"):
    thin = Side(style="thin",   color="BFBFBF")
    thck = Side(style="medium", color=color)
    return Border(left=thin, right=thin, top=thin, bottom=thck)

# ─────────────────────────────────────────────
#  DATA LOADING
# ─────────────────────────────────────────────
def load_sheets(filepath):
    print(f"Reading: {filepath}")
    all_sheets = pd.read_excel(filepath, sheet_name=None, header=None)
    companies  = [s for s in all_sheets if s not in SKIP_SHEETS]
    print(f"  Companies found : {len(companies)}")
    return all_sheets, companies


def extract_rows(df):
    """Return only the valid data rows (numeric Sl_No) as a DataFrame."""
    rows = df.iloc[3:].reset_index(drop=True)
    mask = pd.to_numeric(rows.iloc[:, 0], errors="coerce").notna()
    return rows[mask].reset_index(drop=True)


# ─────────────────────────────────────────────
#  SHEET BUILDER  (one call per company)
# ─────────────────────────────────────────────
def build_company_sheet(ws, company_name, data):
    """
    Write a fully formatted sheet for one company.

    Layout (columns):
      A         – Sl_No
      B         – Indicator Type
      C         – Section
      D         – Subsection
      E         – Question
      F,G,H     – FY 2020-21  (Disclosure | Info | Remark)
      I,J,K     – FY 2021-22
      L,M,N     – FY 2022-23
      O,P,Q     – FY 2023-24
      R,S,T     – FY 2024-25
    """
    n_fy        = len(FY_LABELS)
    total_cols  = 5 + n_fy * 3         # 5 descriptor + 3 per FY = 20

    # ── freeze pane after descriptor columns
    ws.freeze_panes = "F4"

    # ── column widths
    ws.column_dimensions["A"].width = 5    # Sl_No
    ws.column_dimensions["B"].width = 13   # Indicator Type
    ws.column_dimensions["C"].width = 8    # Section
    ws.column_dimensions["D"].width = 22   # Subsection
    ws.column_dimensions["E"].width = 44   # Question
    for ci in range(6, total_cols + 1):
        col_letter = get_column_letter(ci)
        offset = (ci - 6) % 3             # 0=Disclosure, 1=Info, 2=Remark
        if offset == 0:
            ws.column_dimensions[col_letter].width = 13
        elif offset == 1:
            ws.column_dimensions[col_letter].width = 11
        else:
            ws.column_dimensions[col_letter].width = 22

    # ════════════════════════════════════════
    # ROW 1 — Company title banner
    # ════════════════════════════════════════
    ws.merge_cells(
        start_row=1, start_column=1, end_row=1, end_column=total_cols
    )
    c = ws.cell(1, 1, company_name)
    c.font      = Font(name="Arial", bold=True, size=14, color=C_TITLE_FG)
    c.fill      = fill(C_TITLE_BG)
    c.alignment = align("center")
    ws.row_dimensions[1].height = 32

    # ════════════════════════════════════════
    # ROW 2 — FY header band (merged 3 cols each)
    # ════════════════════════════════════════
    # Descriptor header (merged A2:E2)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=5)
    c = ws.cell(2, 1, "Indicator Details")
    c.font      = Font(name="Arial", bold=True, size=10, color=C_TITLE_FG)
    c.fill      = fill(C_TITLE_BG)
    c.alignment = align("center")

    for fi, fy_label in enumerate(FY_LABELS):
        start_col = 6 + fi * 3
        end_col   = start_col + 2
        ws.merge_cells(
            start_row=2, start_column=start_col,
            end_row=2,   end_column=end_col
        )
        c = ws.cell(2, start_col, fy_label)
        c.font      = Font(name="Arial", bold=True, size=10, color=FY_BAND_FG)
        c.fill      = fill(FY_BAND_BG[fi])
        c.alignment = align("center")
        for col in range(start_col, end_col + 1):
            ws.cell(2, col).border = border()
    ws.row_dimensions[2].height = 22

    # ════════════════════════════════════════
    # ROW 3 — Sub-column headers
    # ════════════════════════════════════════
    desc_headers = ["Sl No", "Indicator\nType", "Section", "Subsection", "Question"]
    for ci, h in enumerate(desc_headers, 1):
        c = ws.cell(3, ci, h)
        c.font      = Font(name="Arial", bold=True, size=9, color=C_SUBHDR_FG)
        c.fill      = fill(C_SUBHDR_BG)
        c.alignment = align("center")
        c.border    = thick_bottom()

    for fi in range(n_fy):
        start_col = 6 + fi * 3
        for offset, label in enumerate(["Disclosure\nStatus", "Information\nStatus", "Remark"]):
            c = ws.cell(3, start_col + offset, label)
            c.font      = Font(name="Arial", bold=True, size=9, color=C_SUBHDR_FG)
            c.fill      = fill(C_SUBHDR_BG)
            c.alignment = align("center")
            c.border    = thick_bottom()
    ws.row_dimensions[3].height = 32

    # ════════════════════════════════════════
    # DATA ROWS (row 4 onwards)
    # ════════════════════════════════════════
    for ri, row_data in data.iterrows():
        excel_row = ri + 4
        ind_type  = str(row_data.iloc[1]).strip()
        row_bg    = TYPE_COLORS.get(ind_type, "FFFFFF")

        # — Descriptor columns
        desc_vals = [
            int(row_data.iloc[0]),   # Sl_No
            row_data.iloc[1],        # Indicator Type
            row_data.iloc[2],        # Section
            row_data.iloc[3],        # Subsection
            row_data.iloc[4],        # Question
        ]
        for ci, v in enumerate(desc_vals, 1):
            c = ws.cell(excel_row, ci, v)
            c.border = border()
            c.fill   = fill(row_bg)
            if ci == 1:
                c.font      = font(color="555555", size=8)
                c.alignment = align("center")
            elif ci == 2:
                c.font      = font(
                    color=TYPE_LABEL_COLORS.get(ind_type, "000000"),
                    size=8, bold=True
                )
                c.alignment = align("center")
            elif ci == 3:
                c.font      = font(color="555555", size=8, bold=True)
                c.alignment = align("center")
            elif ci == 4:
                c.font      = font(color="333333", size=8)
                c.alignment = align("left")
            else:  # Question
                c.font      = font(size=8)
                c.alignment = align("left")

        # — FY columns
        for fi, (disc_col, info_col, rem_col) in enumerate(FY_COLS):
            start_col  = 6 + fi * 3
            disc_raw   = row_data.iloc[disc_col]
            info_raw   = row_data.iloc[info_col]
            rem_raw    = row_data.iloc[rem_col]

            disc_str   = str(disc_raw).strip() if pd.notna(disc_raw) else ""
            info_str   = str(info_raw).strip() if pd.notna(info_raw) else ""
            rem_str    = str(rem_raw).strip()   if pd.notna(rem_raw)  else ""

            # Determine effective disclosure value for colour
            if disc_str == "Yes" and info_str == "Partial":
                effective = "Partial"
            else:
                effective = disc_str   # "Yes", "No", or ""

            if effective == "Yes":
                d_bg, d_fg = C_YES,     C_YES_FG
            elif effective == "Partial":
                d_bg, d_fg = C_PARTIAL, C_PARTIAL_FG
            elif effective == "No":
                d_bg, d_fg = C_NO,      C_NO_FG
            else:
                d_bg, d_fg = C_BLANK,   "888888"

            # Disclosure_Status cell
            c = ws.cell(excel_row, start_col, disc_str if disc_str else None)
            c.font      = font(color=d_fg, size=9, bold=(effective in ("Yes","Partial","No")))
            c.fill      = fill(d_bg)
            c.alignment = align("center")
            c.border    = border()

            # Information_Status cell
            c = ws.cell(excel_row, start_col + 1, info_str if info_str else None)
            c.font      = font(color=C_PARTIAL_FG if info_str == "Partial" else "555555",
                               size=8,
                               bold=(info_str == "Partial"))
            c.fill      = fill(C_PARTIAL if info_str == "Partial" else row_bg)
            c.alignment = align("center")
            c.border    = border()

            # Remark cell
            c = ws.cell(excel_row, start_col + 2, rem_str if rem_str else None)
            c.font      = font(color="555555", size=8, italic=True)
            c.fill      = fill(row_bg)
            c.alignment = align("left")
            c.border    = border()

        ws.row_dimensions[excel_row].height = 30

    # ════════════════════════════════════════
    # LEGEND  (below data)
    # ════════════════════════════════════════
    legend_row = len(data) + 6
    ws.merge_cells(
        start_row=legend_row, start_column=1,
        end_row=legend_row,   end_column=total_cols
    )
    c = ws.cell(legend_row, 1, "")
    c.fill = fill("EEEEEE")

    legend_row += 1
    legend_items = [
        ("Yes",                 C_YES,     C_YES_FG,     "Fully Disclosed"),
        ("Partial",             C_PARTIAL, C_PARTIAL_FG, "Partially Disclosed (Yes in Disclosure + Partial in Information)"),
        ("No",                  C_NO,      C_NO_FG,      "Not Disclosed"),
        ("General",             TYPE_COLORS["General"],    TYPE_LABEL_COLORS["General"],    "Indicator Type: General"),
        ("Process",             TYPE_COLORS["Process"],    TYPE_LABEL_COLORS["Process"],    "Indicator Type: Process"),
        ("Essential",           TYPE_COLORS["Essential"],  TYPE_LABEL_COLORS["Essential"],  "Indicator Type: Essential"),
        ("Leadership",          TYPE_COLORS["Leadership"], TYPE_LABEL_COLORS["Leadership"], "Indicator Type: Leadership"),
    ]
    for li, (label, bg, fg, desc) in enumerate(legend_items):
        col = 1 + (li % 4) * 5
        if li % 4 == 0 and li > 0:
            legend_row += 1
        c1 = ws.cell(legend_row, col, label)
        c1.font      = font(color=fg, size=8, bold=True)
        c1.fill      = fill(bg)
        c1.alignment = align("center")
        c1.border    = border()
        ws.merge_cells(
            start_row=legend_row, start_column=col + 1,
            end_row=legend_row,   end_column=col + 3
        )
        c2 = ws.cell(legend_row, col + 1, desc)
        c2.font      = font(size=8)
        c2.fill      = fill("F9F9F9")
        c2.alignment = align("left", wrap=False)
        c2.border    = border()
        ws.row_dimensions[legend_row].height = 18


# ─────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────
def main():
    all_sheets, companies = load_sheets(INPUT_FILE)
    wb = Workbook()
    wb.remove(wb.active)   # remove default empty sheet

    for idx, company in enumerate(companies):
        print(f"  [{idx+1:02d}/{len(companies)}] Building tab: {company}")
        data = extract_rows(all_sheets[company])

        # Tab name — Excel limits sheet names to 31 chars
        tab_name = company[:31]
        ws = wb.create_sheet(title=tab_name)
        build_company_sheet(ws, company, data)

    wb.save(OUTPUT_FILE)
    print(f"\n✅  Saved → {OUTPUT_FILE}")
    print(f"   Tabs : {len(companies)} company sheets")


if __name__ == "__main__":
    main()