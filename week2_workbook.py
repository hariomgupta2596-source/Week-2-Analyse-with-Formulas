"""
Week 2: build the analysis workbook.

Creates UPI_Week2_Analysis_HariomGupta.xlsx with eight tabs:
  1. Read Me            2. Clean Data          3. Questions & Answers
  4. Formula Gallery    5. FY Summary          6. Pivot 1 - Value by FY
  7. Pivot 2 - Seasonality                     8. Findings

Everything except the two pivot tables is written here. Tabs 6 and 7 are
filled in by week2_pivots.py, which needs LibreOffice to create real pivot
tables (openpyxl cannot).

    python week2_workbook.py --input data/upi_clean_wide.csv --outdir output
"""

from __future__ import annotations

import argparse
import datetime as dt
import os

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from week2_analysis import Analysis, load, num

NAVY = "1F3864"
BLUE = "2E75B6"
LIGHT = "D9E2F3"
GREY = "F2F2F2"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

R0 = 4        # first data row on the Clean Data tab
FYS_ = "'5. FY Summary'!"
CD = "'2. Clean Data'!"


# --------------------------------------------------------------------------
# small styling helpers
# --------------------------------------------------------------------------
def hdr(cell, fill=NAVY):
    cell.font = Font(bold=True, color="FFFFFF", size=10)
    cell.fill = PatternFill("solid", fgColor=fill)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER


def title(ws, text, sub=None, width=8):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    c = ws.cell(row=1, column=1, value=text)
    c.font = Font(bold=True, size=14, color=NAVY)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 24
    if sub:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width)
        c2 = ws.cell(row=2, column=1, value=sub)
        c2.font = Font(size=9, italic=True, color="595959")
        c2.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[2].height = 26


def section(ws, row, text, width=8):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=width)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(bold=True, size=11, color=NAVY)
    c.fill = PatternFill("solid", fgColor=LIGHT)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[row].height = 18


# --------------------------------------------------------------------------
# sheets
# --------------------------------------------------------------------------
def sheet_readme(wb, a: Analysis, sheet_url: str) -> None:
    ws = wb.active
    ws.title = "1. Read Me"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 74

    ws["B2"] = "UPI Monthly Transactions in India"
    ws["B2"].font = Font(bold=True, size=18, color=NAVY)
    ws["B3"] = "Data Analytics Winter Internship - Week 2 Task: Analyse with Formulas"
    ws["B3"].font = Font(size=12, color=BLUE)
    ws["B4"] = f"Prepared by Hariom Gupta   |   {dt.date.today():%d %B %Y}"
    ws["B4"].font = Font(size=10, color="595959")

    rows = [
        ("Dataset", "UPI Monthly Transactions: Volume and Value (Reserve Bank of India, published on data.gov.in)"),
        ("Source link", "https://www.data.gov.in/resource/upi-monthly-transactions-volume-and-value"),
        ("Data used", f"The cleaned Week 1 table: {len(a.months)} months, "
                      f"{a.months[0].month:%B %Y} to {a.months[-1].month:%B %Y}, one row per month"),
        ("Google Sheet link", sheet_url),
    ]
    r = 6
    for label, val in rows:
        ws.cell(row=r, column=2, value=label).font = Font(bold=True, size=10, color=NAVY)
        c = ws.cell(row=r, column=3, value=val)
        c.font = Font(size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if label == "Google Sheet link":
            c.hyperlink = val
            c.font = Font(size=10, color="0563C1", underline="single")
        r += 1

    section(ws, 12, "What this week asked for", 3)
    asks = [
        "Use at least 5 formulas such as SUM, AVERAGE, COUNTIF, SUMIF, MAX, MIN, VLOOKUP or XLOOKUP and IF to calculate key numbers from the data.",
        "Create 2 pivot tables that answer 2 of the five questions from Week 1.",
        "Write the answers to the questions in simple sentences with the numbers.",
        "Submit a 2-3 page Word document with screenshots of the formulas and pivot tables and the sheet link.",
    ]
    r = 13
    for text in asks:
        ws.cell(row=r, column=2, value="\u2022").alignment = Alignment(horizontal="center")
        c = ws.cell(row=r, column=3, value=text)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = Font(size=10)
        r += 1

    section(ws, 18, "What is inside", 3)
    guide = [
        ("2. Clean Data", "One row per month. Columns A-E are the cleaned data, F-N are live formulas (ticket size, year, month, financial year, year-on-year growth, share of the financial year)."),
        ("3. Questions & Answers", "The five Week 1 questions, each answered in one or two sentences, with the live numbers behind the sentence."),
        ("4. Formula Gallery", "15 formulas covering 12 different functions, each with the formula written out and its live result."),
        ("5. FY Summary", "Financial year totals built with COUNTIF, SUMIF and IF, with year-on-year growth for value and volume."),
        ("6. Pivot 1 - Value by FY", "Pivot table: value and volume by financial year. Answers question 1, and gives the yearly totals question 4 compares."),
        ("7. Pivot 2 - Seasonality", "Pivot table: value by financial year and month number. Answers question 5."),
        ("8. Findings", "The six things the numbers say, in plain sentences."),
    ]
    r = 19
    for name, desc in guide:
        ws.cell(row=r, column=2, value=name).font = Font(bold=True, size=10)
        c = ws.cell(row=r, column=3, value=desc)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = Font(size=10)
        ws.row_dimensions[r].height = 28
        r += 1

    section(ws, 27, "Notes on the numbers", 3)
    notes = [
        "Financial year means April to March, written as 2025-26.",
        "FY2026-27 has only 7 months (April to October 2026), so its total is not comparable with a full year and its year-on-year growth is not shown.",
        "Average ticket size before 2017 is unreliable because monthly volume is rounded to two decimals of a million, so July 2016 (0.09 million) carries a large rounding error. Ticket size is therefore read from 2017 onwards.",
        "Two inconsistencies in the source file, found in Week 1, are kept as they are and not overwritten: average daily volume is 0 for July to October 2016 although monthly volume is above 0, and volume reconciliation is off by 16 to 35 per cent in March 2018 and May 2019.",
        "Formulas reference other tabs by name, so the workbook recalculates if the cleaned data changes.",
    ]
    r = 28
    for text in notes:
        ws.cell(row=r, column=2, value="\u2022").alignment = Alignment(horizontal="center", vertical="top")
        c = ws.cell(row=r, column=3, value=text)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        c.font = Font(size=10)
        ws.row_dimensions[r].height = 26 if len(text) > 150 else 14
        r += 1


def sheet_clean(wb, a: Analysis) -> None:
    ws = wb.create_sheet("2. Clean Data")
    cols = [
        ("Month", 12, "yyyy-mm"),
        ("UPI Value (\u20b9 crore)", 15, "#,##0.00"),
        ("UPI Volume (million transactions)", 17, "#,##0.00"),
        ("Avg Daily Value (\u20b9 crore/day)", 15, "#,##0.00"),
        ("Avg Daily Volume (million/day)", 15, "#,##0.00"),
        ("Avg Ticket Size (\u20b9)", 13, "#,##0.00"),
        ("Year", 7, "0"),
        ("Month Name", 10, "@"),
        ("Month No", 8, "0"),
        ("Financial Year", 12, "@"),
        ("Value YoY Growth (%)", 13, "0.00"),
        ("Volume YoY Growth (%)", 13, "0.00"),
        ("Share of FY Value (%)", 13, "0.00"),
        ("Share of FY Volume (%)", 13, "0.00"),
    ]
    ws.cell(row=1, column=1,
            value=f"Clean data - one row per month, {len(a.months)} months, "
                  f"{a.months[0].month:%B %Y} to {a.months[-1].month:%B %Y}").font = Font(bold=True, size=12, color=NAVY)
    ws.cell(row=2, column=1,
            value="Columns A-E: cleaned Week 1 data. Columns F-N: live formulas. Share columns compare each month "
                  "with its own financial year and are left blank for part-years and for FY2016-17, when UPI was "
                  "just starting.").font = Font(size=9, italic=True, color="595959")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=14)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=14)

    for i, (name, width, _fmt) in enumerate(cols, start=1):
        hdr(ws.cell(row=3, column=i, value=name), NAVY if i <= 5 else BLUE)
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.row_dimensions[3].height = 42

    rn = R0 + len(a.months) - 1
    for i, m in enumerate(a.months):
        r = R0 + i
        ws.cell(row=r, column=1, value=dt.datetime(m.month.year, m.month.month, 1)).number_format = "yyyy-mm"
        ws.cell(row=r, column=2, value=m.val).number_format = "#,##0.00"
        ws.cell(row=r, column=3, value=m.vol).number_format = "#,##0.00"
        ws.cell(row=r, column=4, value=m.adv).number_format = "#,##0.00"
        ws.cell(row=r, column=5, value=m.advv).number_format = "#,##0.00"
        ws.cell(row=r, column=6, value=f'=IF(C{r}=0,"",ROUND(B{r}*10/C{r},2))').number_format = "#,##0.00"
        ws.cell(row=r, column=7, value=f"=YEAR(A{r})")
        ws.cell(row=r, column=8, value=f'=TEXT(A{r},"mmm")')
        ws.cell(row=r, column=9, value=m.month.month)
        ws.cell(row=r, column=10, value=a.fy_of[m.month])
        if r >= R0 + 12:
            ws.cell(row=r, column=11, value=f'=IFERROR(ROUND((B{r}/B{r-12}-1)*100,2),"")').number_format = "0.00"
            ws.cell(row=r, column=12, value=f'=IFERROR(ROUND((C{r}/C{r-12}-1)*100,2),"")').number_format = "0.00"
        ws.cell(row=r, column=13, value=(
            f'=IF(OR($J{r}<"2019-20",COUNTIF($J${R0}:$J${rn},$J{r})<12),"",'
            f"ROUND(B{r}/SUMIF($J${R0}:$J${rn},$J{r},$B${R0}:$B${rn})*100,2))")).number_format = "0.00"
        ws.cell(row=r, column=14, value=(
            f'=IF(OR($J{r}<"2019-20",COUNTIF($J${R0}:$J${rn},$J{r})<12),"",'
            f"ROUND(C{r}/SUMIF($J${R0}:$J${rn},$J{r},$C${R0}:$C${rn})*100,2))")).number_format = "0.00"
        for col in range(1, 15):
            ws.cell(row=r, column=col).font = Font(size=9)

    ws.freeze_panes = "B4"
    ws.auto_filter.ref = f"A3:N{rn}"


def sheet_questions(wb, a: Analysis) -> None:
    ws = wb.create_sheet("3. Questions & Answers")
    ws.sheet_view.showGridLines = False
    for col, width in (("A", 6), ("B", 46), ("C", 24), ("D", 62)):
        ws.column_dimensions[col].width = width
    title(ws, "The five Week 1 questions, answered with the numbers",
          "Each answer is a plain sentence. The numbers under it are live formulas, so the sentence and the number always agree.", 4)

    r = 4
    for q in a.questions(R0, R0 + len(a.months) - 1):
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        c = ws.cell(row=r, column=1, value=q["id"])
        c.font = Font(bold=True, size=12, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c2 = ws.cell(row=r, column=2, value=q["question"])
        c2.font = Font(bold=True, size=11, color="FFFFFF")
        c2.fill = PatternFill("solid", fgColor=NAVY)
        c2.alignment = Alignment(vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 30
        r += 1

        ws.cell(row=r, column=2, value="Answer").font = Font(bold=True, size=10, color=BLUE)
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        answer = ws.cell(row=r, column=3, value=q["answer"])
        answer.alignment = Alignment(wrap_text=True, vertical="top")
        answer.font = Font(size=10)
        ws.row_dimensions[r].height = 48
        r += 1

        ws.cell(row=r, column=2, value="Numbers behind the answer").font = Font(bold=True, size=9, italic=True, color="595959")
        ws.cell(row=r, column=3, value="Value").font = Font(bold=True, size=9, color="595959")
        ws.cell(row=r, column=4, value="Formula used").font = Font(bold=True, size=9, color="595959")
        r += 1

        metric_rows = {i: r + i for i in range(len(q["metrics"]))}
        for i, (label, formula, fmt, _value) in enumerate(q["metrics"]):
            row = metric_rows[i]
            if formula.startswith("{"):                       # relative formula, e.g. {m1}/{m0}
                formula = "=" + formula.replace("{", "C").replace("}", "")
                for idx, mrow in metric_rows.items():
                    formula = formula.replace(f"Cm{idx}", f"C{mrow}")
            ws.cell(row=row, column=2, value=label).font = Font(size=10)
            cell = ws.cell(row=row, column=3, value=formula)
            cell.number_format = fmt
            cell.font = Font(size=10, bold=True)
            cell.fill = PatternFill("solid", fgColor=GREY)
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="right")
            shown = ws.cell(row=row, column=4, value=formula)
            shown.font = Font(size=8, color="7F7F7F")
            shown.data_type = "s"
        r = metric_rows[len(q["metrics"]) - 1] + 2

    ws.cell(row=r, column=2,
            value="Shares are averaged over the seven full financial years from FY2019-20 to FY2025-26 only, so the "
                  "part-year 2026-27 does not distort them. Each month's share is its value divided by the total for "
                  "its own financial year.").font = Font(size=9, italic=True, color="595959")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    ws.row_dimensions[r].height = 28


def sheet_formulas(wb, n_months: int) -> None:
    ws = wb.create_sheet("4. Formula Gallery")
    ws.sheet_view.showGridLines = False
    for col, width in (("A", 5), ("B", 44), ("C", 17), ("D", 58), ("E", 16)):
        ws.column_dimensions[col].width = width
    title(ws, "Formula gallery - 15 formulas, 12 functions",
          "Column D shows the formula exactly as it is written in the cell. Column E is the live result of that same formula.", 5)
    for i, name in enumerate(["#", "What the formula finds", "Function", "Formula (as written)", "Result"], start=1):
        hdr(ws.cell(row=4, column=i, value=name))
    ws.row_dimensions[4].height = 22

    rn = R0 + n_months - 1
    gallery = [
        ("Total value moved over all 127 months (\u20b9 crore)", "SUM", f"=SUM({CD}B{R0}:B{rn})", "#,##0"),
        ("Average monthly value (\u20b9 crore)", "AVERAGE", f"=ROUND(AVERAGE({CD}B{R0}:B{rn}),2)", "#,##0.00"),
        ("Highest single month of value (\u20b9 crore)", "MAX", f"=MAX({CD}B{R0}:B{rn})", "#,##0.00"),
        ("Lowest month of value after UPI had started, from July 2016 (\u20b9 crore)", "MIN", f"=MIN({CD}B{R0+3}:B{rn})", "#,##0.00"),
        ("Months where volume grew more than 40% year on year", "COUNTIF", f'=COUNTIF({CD}L{R0}:L{rn},">40")', "0"),
        ("Months in 2026 where value grew more than 20% year on year", "COUNTIFS", f'=COUNTIFS({CD}G{R0}:G{rn},2026,{CD}K{R0}:K{rn},">20")', "0"),
        ("Total value in calendar year 2026 (\u20b9 crore)", "SUMIF", f"=SUMIF({CD}G{R0}:G{rn},2026,{CD}B{R0}:B{rn})", "#,##0"),
        ("Total value in financial year 2025-26 (\u20b9 crore)", "SUMIFS", f'=SUMIFS({CD}B{R0}:B{rn},{CD}J{R0}:J{rn},"2025-26")', "#,##0"),
        ("Average monthly value in calendar year 2017 (\u20b9 crore)", "AVERAGEIF", f"=ROUND(AVERAGEIF({CD}G{R0}:G{rn},2017,{CD}B{R0}:B{rn}),2)", "#,##0.00"),
        ("Average share of a year's value taken by March (%)", "AVERAGEIFS", f"=ROUND(AVERAGEIFS({CD}M{R0}:M{rn},{CD}I{R0}:I{rn},3),2)", "0.00"),
        ("Value in FY2025-26, looked up by its label from the FY Summary tab (\u20b9 crore)", "VLOOKUP", f'=VLOOKUP("2025-26",{FYS_}$A$4:$G$14,3,FALSE)', "#,##0"),
        ("Average ticket size in the highest-value month (\u20b9)", "INDEX + MATCH", f"=ROUND(INDEX({CD}F{R0}:F{rn},MATCH(MAX({CD}B{R0}:B{rn}),{CD}B{R0}:B{rn},0)),2)", "#,##0.00"),
        ("Does the latest month cross \u20b930 lakh crore?", "IF", f'=IF({CD}B{rn}>3000000,"Yes, above \u20b930 lakh crore","No")', "@"),
        ("Year-on-year growth in the first month, without a #DIV/0! error", "IFERROR", f'=IFERROR(ROUND(({CD}B{R0}/{CD}B3-1)*100,2),"Not available: no earlier year")', "@"),
        ("Average ticket size in October 2026, rounded to whole rupees (\u20b9)", "ROUND", f"=ROUND({CD}B{rn}*10/{CD}C{rn},0)", "#,##0"),
    ]
    r = 5
    for i, (what, func, formula, fmt) in enumerate(gallery, start=1):
        ws.cell(row=r, column=1, value=i).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=what).alignment = Alignment(wrap_text=True, vertical="center")
        ws.cell(row=r, column=3, value=func).font = Font(bold=True, size=9, color=BLUE)
        shown = ws.cell(row=r, column=4, value=formula)
        shown.data_type = "s"
        shown.font = Font(name="Consolas", size=8.5, color="404040")
        shown.alignment = Alignment(wrap_text=True, vertical="center")
        shown.fill = PatternFill("solid", fgColor="F7F9FC")
        result = ws.cell(row=r, column=5, value=formula)
        result.number_format = fmt
        result.font = Font(bold=True, size=10)
        result.alignment = Alignment(horizontal="right")
        for col in range(1, 6):
            ws.cell(row=r, column=col).border = BORDER
            if i % 2 == 0:
                ws.cell(row=r, column=col).fill = (
                    PatternFill("solid", fgColor="F7F9FC") if col == 4 else PatternFill("solid", fgColor=GREY))
        ws.row_dimensions[r].height = 30
        r += 1
    ws.cell(row=r + 1, column=2,
            value="All formulas point at the '2. Clean Data' tab, so they update if the data changes. "
                  "Column C names the function used.").font = Font(size=9, italic=True, color="595959")


def sheet_fy_summary(wb, a: Analysis) -> None:
    ws = wb.create_sheet("5. FY Summary")
    ws.sheet_view.showGridLines = False
    for col, width in (("A", 13), ("B", 9), ("C", 18), ("D", 18), ("E", 15), ("F", 14), ("G", 14), ("H", 40)):
        ws.column_dimensions[col].width = width
    title(ws, "Financial year totals, built with formulas",
          "Financial year runs April to March. Every figure below is calculated from the '2. Clean Data' tab with "
          "COUNTIF and SUMIF, and the growth columns use IF and IFERROR.", 8)
    names = ["Financial Year", "Months", "UPI Value (\u20b9 crore)", "UPI Volume (million)",
             "Avg Ticket Size (\u20b9)", "Value YoY (%)", "Volume YoY (%)", "Note"]
    for i, name in enumerate(names, start=1):
        hdr(ws.cell(row=3, column=i, value=name), NAVY if i <= 4 else BLUE)
    ws.row_dimensions[3].height = 32

    rn = R0 + len(a.months) - 1
    for i, fy in enumerate(a.fys):
        r = 4 + i
        ws.cell(row=r, column=1, value=fy).font = Font(bold=True, size=10)
        ws.cell(row=r, column=2, value=f"=COUNTIF({CD}$J${R0}:$J${rn},$A{r})").number_format = "0"
        ws.cell(row=r, column=3, value=f"=SUMIF({CD}$J${R0}:$J${rn},$A{r},{CD}$B${R0}:$B${rn})").number_format = "#,##0"
        ws.cell(row=r, column=4, value=f"=SUMIF({CD}$J${R0}:$J${rn},$A{r},{CD}$C${R0}:$C${rn})").number_format = "#,##0.00"
        ws.cell(row=r, column=5, value=f'=IF(D{r}=0,"",ROUND(C{r}*10/D{r},2))').number_format = "#,##0.00"
        if i > 0:
            ws.cell(row=r, column=6, value=f'=IFERROR(ROUND((C{r}/C{r-1}-1)*100,2),"")').number_format = "0.00"
            ws.cell(row=r, column=7, value=f'=IFERROR(ROUND((D{r}/D{r-1}-1)*100,2),"")').number_format = "0.00"
        note = ""
        if fy == "2016-17":
            note = "UPI launched in April 2016, so this is a ramp-up year from almost zero"
        elif a.fy_n[fy] < 12:
            note = f"Only {a.fy_n[fy]} months, so totals and growth are not comparable"
        ws.cell(row=r, column=8, value=note).font = Font(size=9, italic=True, color="7F7F7F")
        for col in range(1, 9):
            ws.cell(row=r, column=col).border = BORDER
            if i % 2 == 1:
                ws.cell(row=r, column=col).fill = PatternFill("solid", fgColor=GREY)
        ws.row_dimensions[r].height = 18
    ws.freeze_panes = "A4"


def sheet_placeholders(wb) -> None:
    ws = wb.create_sheet("6. Pivot 1 - Value by FY")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Pivot 1: UPI value and volume by financial year"
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = ("Source: '2. Clean Data' (A3:N130). Rows: Financial Year. Values: Sum of UPI Value, "
                "Sum of UPI Volume. Answers question 1.")
    ws["A2"].font = Font(size=9, italic=True, color="595959")

    ws = wb.create_sheet("7. Pivot 2 - Seasonality")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Pivot 2: UPI value by financial year and month"
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = ("Source: '2. Clean Data' (A3:N130). Rows: Financial Year. Columns: Month No "
                "(1 = January, 12 = December). Values: Sum of UPI Value (\u20b9 crore). Answers question 5.")
    ws["A2"].font = Font(size=9, italic=True, color="595959")


def sheet_findings(wb, a: Analysis) -> None:
    ws = wb.create_sheet("8. Findings")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 100
    title(ws, "What the numbers say", None, 2)
    r = 3
    for head, body in a.findings():
        ws.cell(row=r, column=2, value=head).font = Font(bold=True, size=11, color=NAVY)
        ws.row_dimensions[r].height = 18
        r += 1
        c = ws.cell(row=r, column=2, value=body)
        c.font = Font(size=10)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30
        r += 2


def page_setup(wb) -> None:
    areas = {
        "1. Read Me": "A1:C40",
        "2. Clean Data": "A1:N40",
        "3. Questions & Answers": "A1:D60",
        "4. Formula Gallery": "A1:E21",
        "5. FY Summary": "A1:H15",
        "6. Pivot 1 - Value by FY": "A1:E30",
        "7. Pivot 2 - Seasonality": "A1:O26",
        "8. Findings": "A1:B20",
    }
    for name in wb.sheetnames:
        ws = wb[name]
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_margins.left = ws.page_margins.right = 0.3
        ws.page_margins.top = ws.page_margins.bottom = 0.35
        ws.print_area = areas.get(name)


# --------------------------------------------------------------------------
def build(input_path: str, outdir: str, sheet_url: str) -> str:
    a = Analysis(load(input_path))
    wb = openpyxl.Workbook()
    sheet_readme(wb, a, sheet_url)
    sheet_clean(wb, a)
    sheet_questions(wb, a)
    sheet_formulas(wb, len(a.months))
    sheet_fy_summary(wb, a)
    sheet_placeholders(wb)
    sheet_findings(wb, a)
    page_setup(wb)

    os.makedirs(outdir, exist_ok=True)
    out = os.path.join(outdir, "UPI_Week2_Analysis_HariomGupta.xlsx")
    wb.save(out)
    return out


def main() -> None:
    ap = argparse.ArgumentParser(description="Build the Week 2 workbook.")
    ap.add_argument("--input", default="data/upi_clean_wide.csv")
    ap.add_argument("--outdir", default="output")
    ap.add_argument("--sheet-url", default="")
    args = ap.parse_args()
    print("saved", build(args.input, args.outdir, args.sheet_url))


if __name__ == "__main__":
    main()
