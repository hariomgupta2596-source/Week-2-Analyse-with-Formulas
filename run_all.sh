#!/usr/bin/env bash
# Build the whole Week 2 submission in one go.
#
#   ./run_all.sh                                  # uses data/upi_clean_wide.csv
#   ./run_all.sh path/to/upi_clean_wide.csv
#   SHEET_URL="https://docs.google.com/..." ./run_all.sh
#
# Steps:
#   1. week2_workbook.py  -> the 8-tab Excel workbook
#   2. week2_pivots.py    -> the 2 real pivot tables (needs LibreOffice + python-uno)
#   3. week2_report.py    -> screenshots + the 3-page Word report

set -euo pipefail
cd "$(dirname "$0")"

INPUT="${1:-data/upi_clean_wide.csv}"
OUTDIR="${OUTDIR:-output}"
SHEET_URL="${SHEET_URL:-}"
WORKBOOK="$OUTDIR/UPI_Week2_Analysis_HariomGupta.xlsx"

# python-uno usually lives in the system python, not in a virtualenv
PY_UNO="${PY_UNO:-python3}"

mkdir -p "$OUTDIR"

echo "== 1/3 workbook"
python3 week2_workbook.py --input "$INPUT" --outdir "$OUTDIR" --sheet-url "$SHEET_URL"

echo "== 2/3 pivot tables"
if "$PY_UNO" -c "import uno" 2>/dev/null; then
  "$PY_UNO" week2_pivots.py --workbook "$WORKBOOK"
else
  echo "python-uno not found: skipping the pivot tables (the workbook is still valid)"
fi

echo "== 3/3 report"
python3 week2_report.py --workbook "$WORKBOOK" --input "$INPUT" --outdir "$OUTDIR" --sheet-url "$SHEET_URL"

echo
echo "done. Files in $OUTDIR:"
ls -1 "$OUTDIR"
