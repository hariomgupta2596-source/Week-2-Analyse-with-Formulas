# UPI Monthly Transactions: Week 2 Analyse with Formulas (Python)

Reproducible Python version of the Week 2 task. It reads the cleaned Week 1 table
(127 months, April 2016 to October 2026), builds the analysis workbook with live
formulas and two real pivot tables, renders the screenshots, and writes the
three-page Word report.

Dataset: UPI Monthly Transactions: Volume and Value, Reserve Bank of India via data.gov.in
Source: https://www.data.gov.in/resource/upi-monthly-transactions-volume-and-value

Week 1 repo: https://github.com/hariomgupta2596-source/Week-1-Find-and-Clean-the-Data

## Run it

```bash
pip install -r requirements.txt
./run_all.sh                                        # data/upi_clean_wide.csv
SHEET_URL="https://docs.google.com/spreadsheets/d/..." ./run_all.sh
```

Or step by step:

```bash
python week2_workbook.py --input data/upi_clean_wide.csv --outdir output
python week2_pivots.py   --workbook output/UPI_Week2_Analysis_HariomGupta.xlsx
python week2_report.py   --workbook output/UPI_Week2_Analysis_HariomGupta.xlsx --outdir output
python week2_analysis.py --input data/upi_clean_wide.csv      # just print the answers
```

Requirements beyond pip: LibreOffice (for the pivot tables and the screenshots) and
poppler-utils (`pdftoppm`, `pdftotext`). On Debian or Ubuntu:

```bash
sudo apt install libreoffice-calc libreoffice-writer python3-uno poppler-utils
```

If you use a virtualenv, `uno` will not be importable inside it, because `python3-uno`
installs into the system python. Run the pivot step with the system interpreter, or set
`PY_UNO=/usr/bin/python3 ./run_all.sh`. If `uno` is missing the pivot step is skipped
with a message and the rest of the workbook still works.

## Files

| File | What it does |
| --- | --- |
| `week2_analysis.py` | Loads the cleaned table (CSV or the Week 1 workbook), computes every figure, and holds the five answers and the six findings. Single source of truth for both outputs. |
| `week2_workbook.py` | Builds `UPI_Week2_Analysis_HariomGupta.xlsx`: Read Me, Clean Data, Questions & Answers, Formula Gallery, FY Summary, pivot placeholders, Findings. |
| `week2_pivots.py` | Drives headless LibreOffice over UNO to insert the two real pivot tables, because openpyxl cannot create them. Also sets column widths and hides the empty filter row. |
| `week2_report.py` | Converts the workbook to PDF, cuts the formula and pivot screenshots out of it with pdftoppm + Pillow, and writes the 3-page docx. |
| `run_all.sh` | Runs the three steps in order. |
| `data/upi_clean_wide.csv` | Input: the Week 1 output, one row per month. |

## What gets built

Workbook, eight tabs:

1. **Read Me** - dataset, source, sheet link, what the task asked for, notes.
2. **Clean Data** - 127 rows. Columns A-E are the cleaned data, F-N are live formulas
   (ticket size, year, month, month number, financial year, year-on-year growth,
   share of the financial year).
3. **Questions & Answers** - the five Week 1 questions, each answered in a sentence,
   with the live formulas behind the numbers.
4. **Formula Gallery** - 15 formulas across 12 functions, each shown as written and
   with its live result: SUM, AVERAGE, MAX, MIN, COUNTIF, COUNTIFS, SUMIF, SUMIFS,
   AVERAGEIF, AVERAGEIFS, VLOOKUP, INDEX+MATCH, IF, IFERROR, ROUND.
5. **FY Summary** - financial year totals with COUNTIF, SUMIF and IF, plus growth.
6. **Pivot 1 - Value by FY** - pivot table, value and volume by financial year.
7. **Pivot 2 - Seasonality** - pivot table, value by financial year and month number.
8. **Findings** - the six things the numbers say.

Report: `Week2_Formulas_Report_Hariom_Gupta.docx`, three pages, with the formula
gallery and both pivot tables as figures.

## Key results

- Value went from Rs 6,952 crore in FY2016-17 to Rs 314.23 lakh crore in FY2025-26,
  4,520 times more. Volume went from 17.86 million to 2,41,617 million transactions,
  13,528 times more, so volume grew about three times faster than value.
- Average ticket size peaked at Rs 2,078 in May 2019 and was Rs 1,238 in October 2026,
  about 40% lower.
- Demonetisation was a permanent step up: the monthly average went from Rs 12 crore
  before the note ban to Rs 4,752 crore through 2017.
- Growth is slowing: value growth averaged 87.7% a year in FY2020-21 to FY2022-23 and
  31.5% in FY2023-24 to FY2025-26.
- The seasonal peak is March at 10.3% of a year's value, not the festive months.
  October takes 8.9% and November 8.8%, against 8.3% for an even share.

## Notes and limits

- Financial year means April to March.
- FY2026-27 has only seven months (April to October 2026), so it is left out of every
  growth comparison.
- Average ticket size before 2017 is unreliable: monthly volume is rounded to two
  decimals of a million, so ticket size is read from 2017 onwards.
- Two inconsistencies in the source file, documented in Week 1, were kept and not
  overwritten: average daily volume is 0 for July to October 2016 although monthly
  volume is above 0, and volume reconciliation is off by 16 to 35 per cent in
  March 2018 and May 2019.
