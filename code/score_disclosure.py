"""
score_disclosure.py
====================
Reads 'Food_Companies_Beautified.xlsx' (from the Scored_Output folder,
produced by beautify_disclosure.py), converts Yes/Partial/No to 1/0.5/0,
and writes a scored summary workbook.

WORKFLOW
--------
  Step 1:  python3 beautify_disclosure.py   ← creates Food_Companies_Beautified.xlsx
  Step 2:  python3 score_disclosure.py      ← creates Food_Companies_Disclosure_Scores.xlsx

Re-run Step 2 any time the beautified file is regenerated.
"""

import sys
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
#  CONFIGURATION  ← change paths here if needed
# ─────────────────────────────────────────────
import os

# Base folder — all paths are relative to the script's own location
BASE_DIR    = os.path.dirname(os.path.abspath(__file__))

# Input is the beautified file produced by beautify_disclosure.py
# Run beautify_disclosure.py first if this file does not exist yet.
OUTPUT_DIR  = os.path.join(BASE_DIR, "Scored_Output")
os.makedirs(OUTPUT_DIR, exist_ok=True)

INPUT_FILE  = os.path.join(OUTPUT_DIR, "Food_Companies_Beautified.xlsx")
OUTPUT_FILE = os.path.join(OUTPUT_DIR, "Food_Companies_Disclosure_Scores.xlsx")

# Sheet to skip (none needed for the beautified file — all tabs are companies)
SKIP_SHEETS = set()

# Each FY maps to (Disclosure_Status col, Information_Status col) — 0-based.
# Scoring logic:
#   Disclosure = Yes  AND  Information = Partial  →  0.5
#   Disclosure = Yes  AND  Information = anything else (or blank)  →  1.0
#   Disclosure = No   →  0.0
# Column positions are identical in the beautified file.
# To add a new FY in future, append one line: "FY 20XX-YY": (disc_col, info_col)
FY_COLUMN_MAP = {
    "FY 2020-21": (5,  6),
    "FY 2021-22": (8,  9),
    "FY 2022-23": (11, 12),
    "FY 2023-24": (14, 15),
    "FY 2024-25": (17, 18),
}

# ─────────────────────────────────────────────
#  COLOUR PALETTE
# ─────────────────────────────────────────────
C_DARK_BLUE  = "1F4E79"
C_MED_BLUE   = "2E75B6"
C_YES        = "C6EFCE"   # green
C_PARTIAL    = "FFEB9C"   # amber
C_NO         = "FFC7CE"   # red
C_STRIPE_A   = "FAFAFA"
C_STRIPE_B   = "FFFFFF"

# Per-FY accent colours  [FY21, FY22, FY23, FY24, FY25]
FY_BG_COLORS  = ["D6E4F0", "D0E8D0", "FFF2CC", "FFD7D7", "E8D5F5"]
FY_HDR_COLORS = ["2E75B6", "375623", "7F6000", "833C00", "5B2C6F"]


# ─────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────
def score(disclosure_val, info_val):
    """
    Convert a pair of cells to a numeric score.
      Disclosure = Yes  +  Information = Partial  ->  0.5
      Disclosure = Yes  +  anything else / blank   ->  1.0
      Disclosure = No                              ->  0.0
      Anything else (blank/unknown)                ->  NaN
    """
    if pd.isna(disclosure_val):
        return np.nan
    d = str(disclosure_val).strip()
    if d == "No":
        return 0.0
    if d == "Yes":
        if not pd.isna(info_val) and str(info_val).strip() == "Partial":
            return 0.5
        return 1.0
    return np.nan


def hdr_font(color="FFFFFF", size=10, bold=True):
    return Font(name="Arial", bold=bold, color=color, size=size)


def cell_font(bold=False, size=9):
    return Font(name="Arial", bold=bold, size=size)


def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def center_align():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)


def left_align():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)


def thin_border():
    side = Side(style="thin", color="BFBFBF")
    return Border(left=side, right=side, top=side, bottom=side)


def score_fill(score_value, n_possible):
    """Return a fill colour based on percentage of possible score."""
    if n_possible == 0:
        return fill(C_STRIPE_A)
    pct = score_value / n_possible
    if pct >= 0.70:
        return fill(C_YES)
    elif pct >= 0.40:
        return fill(C_PARTIAL)
    return fill(C_NO)


# ─────────────────────────────────────────────
#  DATA LOADING
# ─────────────────────────────────────────────
def load_data(filepath):
    """
    Returns:
        indicator_info  – DataFrame with columns [Sl_No, Indicator_Type,
                          Section, Subsection, Question]
        company_data    – dict  {company_name: {fy_label: np.array of scores}}
        company_names   – list of company sheet names (order preserved)
        fy_labels       – list of FY label strings from FY_COLUMN_MAP
    """
    print(f"Reading: {filepath}")
    all_sheets = pd.read_excel(filepath, sheet_name=None, header=None)

    company_names = [s for s in all_sheets if s not in SKIP_SHEETS]
    fy_labels     = list(FY_COLUMN_MAP.keys())
    indicator_info = None
    company_data   = {}

    for name in company_names:
        df   = all_sheets[name]
        rows = df.iloc[3:].reset_index(drop=True)                    # skip 3-row header block
        mask = pd.to_numeric(rows.iloc[:, 0], errors="coerce").notna()
        rows = rows[mask].reset_index(drop=True)

        # Capture indicator metadata from first company (same across all sheets)
        if indicator_info is None:
            indicator_info = rows[[0, 1, 2, 3, 4]].copy()
            indicator_info.columns = [
                "Sl_No", "Indicator_Type", "Section", "Subsection", "Question"
            ]

        company_data[name] = {
            fy: np.array([
                score(rows.iloc[i, disc_col], rows.iloc[i, info_col])
                for i in range(len(rows))
            ])
            for fy, (disc_col, info_col) in FY_COLUMN_MAP.items()
        }

    n = len(indicator_info)
    print(f"  Companies : {len(company_names)}")
    print(f"  Indicators: {n}")
    print(f"  FY columns: {fy_labels}")
    return indicator_info, company_data, company_names, fy_labels


# ─────────────────────────────────────────────
#  SHEET BUILDERS
# ─────────────────────────────────────────────
def build_summary(wb, indicator_info, company_data, company_names, fy_labels):
    """Sheet 1 – one row per company, one column per FY, total scores."""
    ws = wb.active
    ws.title = "Summary"
    n_indicators = len(indicator_info)

    # ── Title
    last_col = get_column_letter(2 + len(fy_labels))
    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = "Year-wise Company Disclosure Score Summary"
    ws["A1"].font  = Font(name="Arial", bold=True, size=13, color="FFFFFF")
    ws["A1"].fill  = fill(C_DARK_BLUE)
    ws["A1"].alignment = center_align()
    ws.row_dimensions[1].height = 28

    ws.merge_cells(f"A2:{last_col}2")
    ws["A2"] = (
        "Scoring: Yes = 1  |  Partial = 0.5  |  No = 0  "
        f"|  Max possible score per company = {n_indicators}"
    )
    ws["A2"].font = Font(name="Arial", italic=True, size=9, color="404040")
    ws["A2"].alignment = center_align()
    ws.row_dimensions[2].height = 16

    # ── Column headers
    header_row = ["S.No.", "Company"] + fy_labels
    for ci, h in enumerate(header_row, 1):
        c = ws.cell(3, ci, h)
        c.font      = hdr_font()
        c.fill      = fill(C_MED_BLUE)
        c.alignment = center_align()
        c.border    = thin_border()
    ws.row_dimensions[3].height = 22

    ws.column_dimensions["A"].width = 6
    ws.column_dimensions["B"].width = 24
    for ci in range(3, 3 + len(fy_labels)):
        ws.column_dimensions[get_column_letter(ci)].width = 14

    # ── Data rows
    for ri, cname in enumerate(company_names, 1):
        row = ri + 3
        totals = [float(np.nansum(company_data[cname][fy])) for fy in fy_labels]
        for ci, v in enumerate([ri, cname] + totals, 1):
            c = ws.cell(row, ci, v)
            c.border = thin_border()
            if ci == 1:
                c.font      = cell_font()
                c.alignment = center_align()
                c.fill      = fill(C_STRIPE_A)
            elif ci == 2:
                c.font      = cell_font(bold=True)
                c.alignment = left_align()
                c.fill      = fill(C_STRIPE_A)
            else:
                fy_idx = ci - 3            # 0-based index into fy_labels
                c.alignment = center_align()
                c.fill      = fill(FY_BG_COLORS[fy_idx])
                pct = v / n_indicators
                if pct >= 0.70:
                    c.font = Font(name="Arial", size=9, bold=True, color="375623")
                elif pct >= 0.40:
                    c.font = Font(name="Arial", size=9, color="7F6000")
                else:
                    c.font = Font(name="Arial", size=9, color="833C00")
        ws.row_dimensions[row].height = 18

    # ── Average row
    avg_row = len(company_names) + 4
    ws.merge_cells(
        start_row=avg_row, start_column=1, end_row=avg_row, end_column=2
    )
    c = ws.cell(avg_row, 1, "Average Score")
    c.font      = hdr_font()
    c.fill      = fill(C_DARK_BLUE)
    c.alignment = center_align()

    for fi, fy in enumerate(fy_labels, 3):
        scores = [float(np.nansum(company_data[cn][fy])) for cn in company_names]
        avg    = round(sum(scores) / len(scores), 1)
        c = ws.cell(avg_row, fi, avg)
        c.font      = hdr_font()
        c.fill      = fill(C_DARK_BLUE)
        c.alignment = center_align()
        c.border    = thin_border()
    ws.row_dimensions[avg_row].height = 20


def build_fy_sheet(wb, sheet_label, fy_label, fy_idx,
                   indicator_info, company_data, company_names):
    """One sheet per FY – rows = indicators, cols = companies."""
    ws          = wb.create_sheet(sheet_label)
    n           = len(indicator_info)
    total_col   = 6 + len(company_names)
    HDR_COLOR   = FY_HDR_COLORS[fy_idx]

    # ── Title
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_col)
    ws.cell(1, 1).value     = (
        f"Disclosure Score Matrix — {fy_label}   "
        f"(Yes = 1  |  Partial = 0.5  |  No = 0)"
    )
    ws.cell(1, 1).font      = Font(name="Arial", bold=True, size=12, color="FFFFFF")
    ws.cell(1, 1).fill      = fill(C_DARK_BLUE)
    ws.cell(1, 1).alignment = center_align()
    ws.row_dimensions[1].height = 26

    # ── Column headers
    for ci, h in enumerate(
        ["S.No.", "Indicator Type", "Section", "Subsection", "Question"], 1
    ):
        c = ws.cell(2, ci, h)
        c.font      = hdr_font()
        c.fill      = fill(C_DARK_BLUE)
        c.alignment = center_align()
        c.border    = thin_border()

    for ci, cname in enumerate(company_names, 6):
        c = ws.cell(2, ci, cname)
        c.font      = hdr_font(size=8)
        c.fill      = fill(HDR_COLOR)
        c.alignment = center_align()
        c.border    = thin_border()

    c = ws.cell(2, total_col, f"Total\n(/{len(company_names)})")
    c.font      = hdr_font()
    c.fill      = fill(C_DARK_BLUE)
    c.alignment = center_align()
    c.border    = thin_border()
    ws.row_dimensions[2].height = 36

    # ── Column widths
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 8
    ws.column_dimensions["D"].width = 20
    ws.column_dimensions["E"].width = 42
    for ci in range(6, total_col + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 10

    # ── Data rows
    for ri in range(n):
        row    = ri + 3
        info   = indicator_info.iloc[ri]
        scores = [company_data[cn][fy_label][ri] for cn in company_names]

        # Fixed descriptor columns
        for ci, v in enumerate(
            [int(info["Sl_No"]), info["Indicator_Type"],
             info["Section"], info["Subsection"], info["Question"]], 1
        ):
            c = ws.cell(row, ci, v)
            c.font      = cell_font(size=8)
            c.border    = thin_border()
            c.alignment = left_align() if ci >= 4 else center_align()
            c.fill      = fill(C_STRIPE_A if ri % 2 == 0 else C_STRIPE_B)

        # Score cells
        valid = [s for s in scores if not np.isnan(s)]
        row_total = sum(valid)

        for ci, s in enumerate(scores, 6):
            c = ws.cell(row, ci, None if np.isnan(s) else s)
            c.font      = cell_font(size=9, bold=(s == 1.0))
            c.alignment = center_align()
            c.border    = thin_border()
            if np.isnan(s):
                c.fill = fill(C_STRIPE_A)
            elif s == 1.0:
                c.fill = fill(C_YES)
            elif s == 0.5:
                c.fill = fill(C_PARTIAL)
            else:
                c.fill = fill(C_NO)

        # Row total
        tc = ws.cell(row, total_col, row_total)
        tc.font      = cell_font(size=9, bold=True)
        tc.alignment = center_align()
        tc.border    = thin_border()
        tc.fill      = score_fill(row_total, len(valid))
        ws.row_dimensions[row].height = 28

    # ── Company total row
    tot_r = n + 3
    ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=5)
    c = ws.cell(tot_r, 1, f"TOTAL SCORE  (out of {n})")
    c.font      = hdr_font()
    c.fill      = fill(C_DARK_BLUE)
    c.alignment = center_align()

    for ci, cname in enumerate(company_names, 6):
        total = float(np.nansum(company_data[cname][fy_label]))
        c = ws.cell(tot_r, ci, total)
        c.font      = hdr_font()
        c.fill      = fill(HDR_COLOR)
        c.alignment = center_align()
        c.border    = thin_border()

    ws.cell(tot_r, total_col).fill = fill(C_DARK_BLUE)
    ws.row_dimensions[tot_r].height = 22


# ─────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────
def main():
    # 1. Load data
    indicator_info, company_data, company_names, fy_labels = load_data(INPUT_FILE)
    n_indicators = len(indicator_info)

    # 2. Build workbook
    wb = Workbook()

    print("Building Summary sheet …")
    build_summary(wb, indicator_info, company_data, company_names, fy_labels)

    # Short labels for sheet tabs  e.g. "FY 2020-21" → "FY21"
    def short(label):
        parts = label.split("-")
        return "FY" + parts[-1][-2:]   # last 2 digits of end year

    for fi, fy in enumerate(fy_labels):
        tab = short(fy)
        print(f"Building {tab} sheet …")
        build_fy_sheet(
            wb, tab, fy, fi,
            indicator_info, company_data, company_names
        )

    # 3. Save
    wb.save(OUTPUT_FILE)
    print(f"\n✅  Saved → {OUTPUT_FILE}")
    print(f"   Sheets : Summary + {', '.join(short(f) for f in fy_labels)}")
    print(f"   Companies : {len(company_names)}")
    print(f"   Indicators: {n_indicators}")


if __name__ == "__main__":
    main()
