"""
Week 2: add the two pivot tables to the workbook.

openpyxl cannot create real Excel pivot tables, so this step drives
LibreOffice through UNO. It starts a private headless LibreOffice, opens the
workbook, inserts the two DataPilot (pivot) tables, and saves the file.

    python week2_pivots.py --workbook output/UPI_Week2_Analysis_HariomGupta.xlsx

Requires LibreOffice plus the python-uno module:
    Debian / Ubuntu : sudo apt install libreoffice-calc python3-uno
    Windows / macOS : run it with the python that ships inside LibreOffice
If UNO is not available the script says so and leaves the workbook as it is:
everything except the two pivot tabs still works, and tabs 6 and 7 keep their
titles so the screenshots can be taken from a manual pivot if needed.
"""

from __future__ import annotations

import argparse
import os
import subprocess
import sys
import tempfile
import time

try:
    import uno
    from com.sun.star.beans import PropertyValue
    from com.sun.star.sheet.DataPilotFieldOrientation import COLUMN, DATA, ROW
    from com.sun.star.sheet.GeneralFunction import SUM
    HAVE_UNO = True
except ImportError:                                    # pragma: no cover
    HAVE_UNO = False

def _prop(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def _free_port() -> int:
    import socket
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def connect(profile: str):
    """Start a private headless LibreOffice and connect to it over UNO."""
    import socket as _socket

    port = _free_port()
    pipe = f"socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"
    soffice = os.environ.get("SOFFICE", "soffice")
    proc = subprocess.Popen(
        [soffice, "--headless", "--norestore", "--nolockcheck",
         f"-env:UserInstallation=file://{profile}", f"--accept={pipe}"],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(80):
        try:
            return resolver.resolve(f"uno:{pipe}"), proc
        except Exception:
            time.sleep(0.5)
    proc.terminate()
    raise RuntimeError("could not reach LibreOffice over UNO - is LibreOffice installed?")


def add_pivots(path: str) -> None:
    profile = tempfile.mkdtemp(prefix="lo-profile-")
    ctx, proc = connect(profile)
    try:
        desktop = ctx.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", ctx)
        url = uno.systemPathToFileUrl(os.path.abspath(path))
        doc = desktop.loadComponentFromURL(url, "_blank", 0, (_prop("Hidden", True),))
        if doc is None:
            # a stale lock left behind by a crashed LibreOffice blocks the load
            lock = os.path.join(os.path.dirname(os.path.abspath(path)),
                                f".~lock.{os.path.basename(path)}#")
            if os.path.exists(lock):
                print("removing stale lock file", lock)
                os.remove(lock)
                doc = desktop.loadComponentFromURL(url, "_blank", 0, (_prop("Hidden", True),))
        if doc is None:
            raise RuntimeError(
                f"LibreOffice could not open {path}. Close it if it is open, "
                f"or delete the .~lock.{os.path.basename(path)}# file next to it.")
        doc.calculateAll()

        sheets = doc.Sheets
        data = sheets.getByName("2. Clean Data")
        last_row = data.createCursor().getRangeAddress().EndRow + 1
        source = data.getCellRangeByName(f"A3:N{last_row}").getRangeAddress()

        def make(sheet_name: str, anchor: str, rows: list[str], cols: list[str], values: list[str]) -> None:
            desc = data.DataPilotTables.createDataPilotDescriptor()
            desc.setSourceRange(source)
            fields = desc.getDataPilotFields()
            for name in rows:
                fields.getByName(name).Orientation = ROW
            for name in cols:
                fields.getByName(name).Orientation = COLUMN
            for name in values:
                f = fields.getByName(name)
                f.Orientation = DATA
                f.Function = SUM
            sheet = sheets.getByName(sheet_name)
            data.DataPilotTables.insertNewByName(
                "pivot_" + sheet_name.split(".")[0].strip().replace(" ", "_"),
                sheet.getCellRangeByName(anchor).getCellAddress(), desc)

        make("6. Pivot 1 - Value by FY", "A4", ["Financial Year"], [],
             ["UPI Value (\u20b9 crore)", "UPI Volume (million transactions)"])
        make("7. Pivot 2 - Seasonality", "A4", ["Financial Year"], ["Month No"],
             ["UPI Value (\u20b9 crore)"])

        # widths, number formats, and hide the empty "Filter" row LibreOffice adds
        from com.sun.star.lang import Locale
        locale = Locale()
        locale.Language, locale.Country = "en", "US"
        formats = doc.NumberFormats

        def number_format(code: str) -> int:
            key = formats.queryKey(code, locale, True)
            return key if key != -1 else formats.addNew(code, locale)

        def tidy(name: str, widths: list[int], data_cols: list[int], code: str) -> None:
            sheet = sheets.getByName(name)
            for i, width in enumerate(widths):
                sheet.Columns.getByIndex(i).Width = width
            key = number_format(code)
            for row in range(5, 30):
                for col in data_cols:
                    try:
                        sheet.getCellByPosition(col, row - 1).NumberFormat = key
                    except Exception:
                        pass
            try:
                sheet.Rows.getByIndex(3).IsVisible = False
            except Exception:
                pass

        tidy("6. Pivot 1 - Value by FY", [3600, 8600, 4200], [2], "#,##0.00")
        tidy("7. Pivot 2 - Seasonality", [3400] + [2300] * 13, list(range(1, 14)), "#,##0")

        doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(path)),
                       (_prop("FilterName", "Calc MS Excel 2007 XML"),))
        doc.close(False)
    finally:
        if proc:
            proc.terminate()


def main() -> None:
    ap = argparse.ArgumentParser(description="Add the two pivot tables to the Week 2 workbook.")
    ap.add_argument("--workbook", default="output/UPI_Week2_Analysis_HariomGupta.xlsx")
    args = ap.parse_args()

    if not HAVE_UNO:
        print("python-uno is not available, so the pivot tables were skipped.")
        print("Install LibreOffice and python3-uno, or run this file with LibreOffice's own python.")
        print("The workbook is still valid: every other tab works.")
        return
    add_pivots(args.workbook)
    print("pivot tables added to", args.workbook)


if __name__ == "__main__":
    main()
