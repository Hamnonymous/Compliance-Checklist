#!/usr/bin/env python3
"""
IT Risk & Compliance Checklist Tool
------------------------------------
Reads a controls mapping CSV (organizational controls -> ISO 27001 / NIST CSF)
and generates an Excel compliance scoring dashboard.

Usage:
    python compliance_checker.py [input_csv] [output_xlsx]

Defaults:
    input_csv  = data/controls_mapping.csv
    output_xlsx = output/compliance_dashboard.xlsx
"""

import sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.formatting.rule import CellIsRule

STATUS_SCORE = {"Implemented": 1.0, "Partial": 0.5, "Not Implemented": 0.0}

FONT_NAME = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF")
TITLE_FONT = Font(name=FONT_NAME, bold=True, size=14, color="1F4E78")
BOLD = Font(name=FONT_NAME, bold=True)
NORMAL = Font(name=FONT_NAME)
THIN = Side(style="thin", color="CCCCCC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

STATUS_FILL = {
    "Implemented": PatternFill("solid", fgColor="C6EFCE"),
    "Partial": PatternFill("solid", fgColor="FFEB9C"),
    "Not Implemented": PatternFill("solid", fgColor="FFC7CE"),
}


def load_data(path: str) -> pd.DataFrame:
    df = pd.read_csv(path)
    required = {"control_id", "control_name", "category", "iso27001_clause",
                "nist_csf_function", "status"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Input CSV is missing required columns: {missing}")
    df["score"] = df["status"].map(STATUS_SCORE).fillna(0.0)
    return df


def style_header(ws, row, ncols, start_col=1):
    for c in range(start_col, start_col + ncols):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def autosize(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_controls_sheet(wb, df):
    ws = wb.active
    ws.title = "Controls Register"

    ws["A1"] = "IT Risk & Compliance Controls Register"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:J1")

    headers = ["Control ID", "Control Name", "Category", "ISO 27001 Clause",
               "NIST CSF Function", "NIST CSF Category", "Status", "Priority",
               "Owner", "Notes"]
    header_row = 3
    for i, h in enumerate(headers, start=1):
        ws.cell(row=header_row, column=i, value=h)
    style_header(ws, header_row, len(headers))

    cols = ["control_id", "control_name", "category", "iso27001_clause",
            "nist_csf_function", "nist_csf_category", "status", "priority",
            "owner", "notes"]
    for r, (_, row) in enumerate(df.iterrows(), start=header_row + 1):
        for c, col in enumerate(cols, start=1):
            val = row[col]
            cell = ws.cell(row=r, column=c, value="" if pd.isna(val) else val)
            cell.font = NORMAL
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=(col == "notes"))
        status_cell = ws.cell(row=r, column=7)
        status_cell.fill = STATUS_FILL.get(row["status"], PatternFill())

    last_row = header_row + len(df)
    ws.freeze_panes = f"A{header_row + 1}"
    autosize(ws, [10, 30, 16, 14, 14, 16, 16, 10, 14, 34])

    # Score column (hidden helper) used by dashboard formulas
    ws["L3"] = "status_score_map"
    ws["L4"] = "Implemented"
    ws["M4"] = 1
    ws["L5"] = "Partial"
    ws["M5"] = 0.5
    ws["L6"] = "Not Implemented"
    ws["M6"] = 0
    ws.column_dimensions["L"].width = 2
    ws.column_dimensions["M"].width = 2

    return header_row, last_row


def write_dashboard_sheet(wb, df, header_row, last_row):
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False

    ws["B2"] = "Compliance Scoring Dashboard"
    ws["B2"].font = Font(name=FONT_NAME, bold=True, size=16, color="1F4E78")
    ws.merge_cells("B2:F2")

    reg = "'Controls Register'"
    total = last_row - header_row

    # ---- Overall score ----
    ws["B4"] = "Overall Compliance Score"
    ws["B4"].font = BOLD
    ws["B5"] = (
        f"=ROUND(SUMPRODUCT(({reg}!$G${header_row+1}:$G${last_row}=\"Implemented\")*1"
        f"+({reg}!$G${header_row+1}:$G${last_row}=\"Partial\")*0.5)/{total},3)"
    )
    ws["B5"].number_format = "0.0%"
    ws["B5"].font = Font(name=FONT_NAME, bold=True, size=28, color="1F4E78")
    ws.merge_cells("B5:C6")
    ws["B5"].alignment = Alignment(horizontal="center", vertical="center")

    ws["D4"] = "Total Controls"
    ws["D4"].font = BOLD
    ws["D5"] = total
    ws["D5"].font = Font(name=FONT_NAME, bold=True, size=20)
    ws["D5"].alignment = Alignment(horizontal="center")

    # ---- Status breakdown table ----
    start = 9
    ws.cell(row=start, column=2, value="Status Breakdown").font = BOLD
    headers = ["Status", "Count", "% of Total"]
    for i, h in enumerate(headers):
        ws.cell(row=start + 1, column=2 + i, value=h)
    style_header(ws, start + 1, 3, start_col=2)

    statuses = ["Implemented", "Partial", "Not Implemented"]
    for i, s in enumerate(statuses):
        r = start + 2 + i
        ws.cell(row=r, column=2, value=s).border = BORDER
        ws.cell(row=r, column=3,
                 value=f'=COUNTIF({reg}!$G${header_row+1}:$G${last_row},B{r})').border = BORDER
        pct_cell = ws.cell(row=r, column=4, value=f"=C{r}/{total}")
        pct_cell.number_format = "0%"
        pct_cell.border = BORDER
        ws.cell(row=r, column=2).fill = STATUS_FILL[s]

    # ---- Score by category (ISO domain grouping used in CSV 'category') ----
    cat_start = start + 7
    ws.cell(row=cat_start, column=2, value="Score by Control Category").font = BOLD
    cats = sorted(df["category"].unique())
    for i, h in enumerate(["Category", "Score"]):
        ws.cell(row=cat_start + 1, column=2 + i, value=h)
    style_header(ws, cat_start + 1, 2, start_col=2)
    for i, cat in enumerate(cats):
        r = cat_start + 2 + i
        ws.cell(row=r, column=2, value=cat).border = BORDER
        formula = (
            f'=ROUND(SUMPRODUCT(({reg}!$C${header_row+1}:$C${last_row}=B{r})'
            f'*(({reg}!$G${header_row+1}:$G${last_row}="Implemented")*1'
            f'+({reg}!$G${header_row+1}:$G${last_row}="Partial")*0.5))'
            f'/SUMPRODUCT(({reg}!$C${header_row+1}:$C${last_row}=B{r})*1),3)'
        )
        cell = ws.cell(row=r, column=3, value=formula)
        cell.number_format = "0%"
        cell.border = BORDER
    cat_end = cat_start + 1 + len(cats)

    # ---- Score by NIST CSF function ----
    nist_start = cat_start
    ncol_start = 6  # column F
    ws.cell(row=nist_start, column=ncol_start, value="Score by NIST CSF Function").font = BOLD
    functions = ["GOVERN", "IDENTIFY", "PROTECT", "DETECT", "RESPOND", "RECOVER"]
    for i, h in enumerate(["NIST CSF Function", "Score"]):
        ws.cell(row=nist_start + 1, column=ncol_start + i, value=h)
    style_header(ws, nist_start + 1, 2, start_col=ncol_start)
    for i, fn in enumerate(functions):
        r = nist_start + 2 + i
        ws.cell(row=r, column=ncol_start, value=fn).border = BORDER
        formula = (
            f'=IFERROR(ROUND(SUMPRODUCT(({reg}!$E${header_row+1}:$E${last_row}=F{r})'
            f'*(({reg}!$G${header_row+1}:$G${last_row}="Implemented")*1'
            f'+({reg}!$G${header_row+1}:$G${last_row}="Partial")*0.5))'
            f'/SUMPRODUCT(({reg}!$E${header_row+1}:$E${last_row}=F{r})*1),3),0)'
        )
        cell = ws.cell(row=r, column=ncol_start + 1, value=formula)
        cell.number_format = "0%"
        cell.border = BORDER
    nist_end = nist_start + 1 + len(functions)

    # ---- Gaps needing attention ----
    gap_start = max(cat_end, nist_end) + 3
    ws.cell(row=gap_start, column=2,
             value="High-Priority Gaps (Not Implemented / Partial, Priority = High)").font = BOLD
    gap_headers = ["Control ID", "Control Name", "Status", "Owner"]
    for i, h in enumerate(gap_headers):
        ws.cell(row=gap_start + 1, column=2 + i, value=h)
    style_header(ws, gap_start + 1, len(gap_headers), start_col=2)

    gaps = df[(df["status"] != "Implemented") & (df["priority"] == "High")]
    for i, (_, row) in enumerate(gaps.iterrows()):
        r = gap_start + 2 + i
        vals = [row["control_id"], row["control_name"], row["status"], row["owner"]]
        for c, v in enumerate(vals):
            cell = ws.cell(row=r, column=2 + c, value=v)
            cell.border = BORDER
            if c == 2:
                cell.fill = STATUS_FILL.get(row["status"], PatternFill())

    autosize(ws, [3, 30, 22, 16, 3, 22, 12])

    # ---- Charts ----
    pie = PieChart()
    pie.title = "Control Status Breakdown"
    data = Reference(ws, min_col=3, min_row=start + 1, max_row=start + 4)
    cats_ref = Reference(ws, min_col=2, min_row=start + 2, max_row=start + 4)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(cats_ref)
    pie.height = 7.5
    pie.width = 11
    ws.add_chart(pie, "F4")

    bar = BarChart()
    bar.title = "Compliance Score by NIST CSF Function"
    bar.y_axis.title = "Score"
    bar.y_axis.numFmt = "0%"
    bdata = Reference(ws, min_col=ncol_start + 1, min_row=nist_start + 1,
                       max_row=nist_end)
    bcats = Reference(ws, min_col=ncol_start, min_row=nist_start + 2, max_row=nist_end)
    bar.add_data(bdata, titles_from_data=True)
    bar.set_categories(bcats)
    bar.height = 7.5
    bar.width = 11
    ws.add_chart(bar, f"{get_column_letter(ncol_start)}{nist_end + 2}")

    return ws


def main():
    input_csv = sys.argv[1] if len(sys.argv) > 1 else "data/controls_mapping.csv"
    output_xlsx = sys.argv[2] if len(sys.argv) > 2 else "output/compliance_dashboard.xlsx"

    df = load_data(input_csv)

    wb = Workbook()
    header_row, last_row = write_controls_sheet(wb, df)
    write_dashboard_sheet(wb, df, header_row, last_row)

    # Reorder so Dashboard is first tab (already inserted at index 0)
    wb.active = 0

    import os
    os.makedirs(os.path.dirname(output_xlsx) or ".", exist_ok=True)
    wb.save(output_xlsx)

    overall = round(
        (df["score"].sum()) / len(df) * 100, 1
    )
    print(f"Saved dashboard to {output_xlsx}")
    print(f"Total controls: {len(df)}")
    print(f"Overall compliance score (pre-recalc estimate): {overall}%")


if __name__ == "__main__":
    main()
