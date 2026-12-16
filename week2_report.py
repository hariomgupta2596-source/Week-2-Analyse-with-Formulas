"""
Week 2: build the 3-page Word report.

Renders the finished workbook to PDF with LibreOffice, cuts the formula and
pivot screenshots out of it, and writes the report around them.

    python week2_report.py --workbook output/UPI_Week2_Analysis_HariomGupta.xlsx \
        --outdir output --sheet-url "https://docs.google.com/spreadsheets/d/..."

Needs LibreOffice, poppler-utils (pdftoppm, pdftotext), python-docx and pillow.
"""

from __future__ import annotations

import argparse
import datetime as dt
import os
import shutil
import subprocess
import tempfile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from week2_analysis import Analysis, load, num

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x75, 0xB6)
GREY = RGBColor(0x59, 0x59, 0x59)

FIGURES = [
    # (page marker text, output file name, width in cm, caption)
    ("Formula gallery", "fig_formulas.png", 12.7,
     "Figure 1: The Formula Gallery tab, 15 formulas and their live results."),
    ("Pivot 1:", "fig_pivot1.png", 8.2,
     "Figure 2: Pivot 1, financial year down the side, sum of value and sum of volume in the values area."),
    ("Pivot 2:", "fig_pivot2.png", 14.0,
     "Figure 3: Pivot 2, financial years as rows, months 1 to 12 as columns, sum of value in the body."),
]


# --------------------------------------------------------------------------
# screenshots
# --------------------------------------------------------------------------
def to_pdf(workbook: str, outdir: str) -> str:
    profile = tempfile.mkdtemp(prefix="lo-report-")
    subprocess.run(
        ["soffice", f"-env:UserInstallation=file://{profile}", "--headless",
         "--convert-to", "pdf", "--outdir", outdir, workbook],
        check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
    )
    return os.path.join(outdir, os.path.splitext(os.path.basename(workbook))[0] + ".pdf")


def page_of(pdf: str, marker: str) -> int:
    """Find the 1-based page whose text contains the marker."""
    out = subprocess.run(["pdftotext", "-layout", pdf, "-"],
                         check=True, capture_output=True, text=True).stdout
    for i, page in enumerate(out.split("\f"), start=1):
        if marker in page:
            return i
    raise RuntimeError(f"could not find a page containing {marker!r}")


def crop(path: str, out: str, pad: int = 16) -> tuple[int, int]:
    from PIL import Image, ImageChops

    im = Image.open(path).convert("RGB")
    diff = ImageChops.difference(im, Image.new("RGB", im.size, (255, 255, 255))).convert("L")
    box = diff.point(lambda p: 255 if p > 12 else 0).getbbox()
    if box:
        box = (max(0, box[0] - pad), max(0, box[1] - pad),
               min(im.width, box[2] + pad), min(im.height, box[3] + pad))
        im = im.crop(box)
    im.save(out)
    return im.size


def screenshots(workbook: str, outdir: str) -> dict[str, tuple[str, int, str]]:
    """Render the workbook and cut one PNG per figure. Returns {marker: (path, width, caption)}."""
    pdf = to_pdf(workbook, outdir)
    made = {}
    for marker, name, width, caption in FIGURES:
        page = page_of(pdf, marker)
        prefix = os.path.join(outdir, "_page")
        subprocess.run(["pdftoppm", "-r", "300", "-png", "-f", str(page), "-l", str(page),
                        pdf, prefix], check=True, stdout=subprocess.PIPE)
        raw = sorted(f for f in os.listdir(outdir) if f.startswith("_page"))[0]
        raw_path = os.path.join(outdir, raw)
        out = os.path.join(outdir, name)
        crop(raw_path, out)
        os.remove(raw_path)
        made[marker] = (out, width, caption)
    return made


# --------------------------------------------------------------------------
# document
# --------------------------------------------------------------------------
class Report:
    def __init__(self, a: Analysis, sheet_url: str, figures: dict):
        self.a = a
        self.sheet_url = sheet_url
        self.figures = figures
        self.doc = Document()
        self._setup()

    def _setup(self) -> None:
        s = self.doc.sections[0]
        s.page_width, s.page_height = Cm(21.0), Cm(29.7)
        s.top_margin, s.bottom_margin = Cm(1.9), Cm(1.7)
        s.left_margin = s.right_margin = Cm(2.0)
        normal = self.doc.styles["Normal"]
        normal.font.name = "Calibri"
        normal.font.size = Pt(10.5)
        normal.paragraph_format.space_after = Pt(3)
        normal.paragraph_format.line_spacing = 1.0

        footer = s.footer.paragraphs[0]
        footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = footer.add_run("Hariom Gupta  |  Week 2: Analyse with Formulas  |  "
                             "Data Analytics Winter Internship")
        run.font.size = Pt(8)
        run.font.color.rgb = GREY

    # ---- primitives ------------------------------------------------------
    def para(self, text="", size=10.5, bold=False, italic=False, color=None,
             space_before=0, space_after=4, align=None):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        if align is not None:
            p.alignment = align
        if text:
            r = p.add_run(text)
            r.font.size = Pt(size)
            r.bold = bold
            r.italic = italic
            if color is not None:
                r.font.color.rgb = color
        return p

    def heading(self, text, space_before=8):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(12)
        r.font.color.rgb = NAVY
        return p

    def bullet(self, text, size=10.5):
        p = self.doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.left_indent = Cm(0.6)
        p.paragraph_format.first_line_indent = Cm(-0.35)
        p.add_run(text).font.size = Pt(size)
        return p

    def numbered(self, n, text, size=10.5):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.first_line_indent = Cm(-0.75)
        head = p.add_run(f"{n}.  ")
        head.bold = True
        head.font.size = Pt(size)
        head.font.color.rgb = BLUE
        p.add_run(text).font.size = Pt(size)
        return p

    def figure(self, marker):
        path, width, caption = self.figures[marker]
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(1)
        p.add_run().add_picture(path, width=Cm(width))
        c = self.doc.add_paragraph()
        c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraph_format.space_after = Pt(4)
        r = c.add_run(caption)
        r.italic = True
        r.font.size = Pt(8.5)
        r.font.color.rgb = GREY

    def hrule(self):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(6)
        pPr = p._p.get_or_add_pPr()
        pbdr = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "1")
        bottom.set(qn("w:color"), "1F3864")
        pbdr.append(bottom)
        pPr.insert_element_before(pbdr, "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku",
                                  "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE",
                                  "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid",
                                  "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
                                  "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
                                  "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle",
                                  "w:rPr", "w:sectPr", "w:pPrChange")

    # ---- the report ------------------------------------------------------
    def build(self) -> None:
        a = self.a
        self.para("DATA ANALYTICS WINTER INTERNSHIP", size=9, bold=True, color=BLUE, space_after=1)
        self.para("Week 2: Analyse with Formulas", size=20, bold=True, color=NAVY, space_after=2)
        self.para(f"Hariom Gupta   |   {dt.date.today():%d %B %Y}", size=10, color=GREY, space_after=2)
        self.hrule()

        self.heading("1. What this week asked for", space_before=2)
        self.para("Week 2 asked for at least five formulas, two pivot tables that answer two of the five questions I set "
                  "in Week 1, the answers written as plain sentences with the numbers in them, and a two to three page "
                  f"document with screenshots. Every number below comes from the cleaned {len(a.months)}-month table I "
                  f"built in Week 1 ({a.months[0].month:%B %Y} to {a.months[-1].month:%B %Y}) and is calculated by a "
                  "formula or pivot table in the workbook.")

        self.heading("2. The five questions from Week 1")
        for i, q in enumerate(a.questions(), start=1):
            self.numbered(i, q["question"])

        self.heading("3. The formulas")
        self.para("Fifteen formulas covering twelve functions: SUM, AVERAGE, MAX, MIN, COUNTIF, COUNTIFS, SUMIF, SUMIFS, "
                  "AVERAGEIF, AVERAGEIFS, VLOOKUP, INDEX with MATCH, IF, IFERROR and ROUND. All of them read from the "
                  "Clean Data tab, so the workbook recalculates if the data changes. Two results worth naming: total value "
                  f"over all {len(a.months)} months is \u20b9{num(sum(m.val for m in a.months))} crore, and the VLOOKUP "
                  f"pulls the FY2025-26 total of \u20b9{num(a.fy_val['2025-26'])} crore out of the financial year summary "
                  "by its label alone. In Figure 1, column D holds each formula exactly as written in the cell and column "
                  "E is its live result.")
        self.figure("Formula gallery")

        self.heading("4. Pivot table 1: value and volume by financial year")
        self.para("The first pivot table takes the monthly rows and groups them by financial year, showing the sum of "
                  "value and the sum of volume for each year. It answers question 1, and it gives the yearly totals that "
                  "question 4 compares.")
        self.figure("Pivot 1:")
        self.para(f"Read down the value column: \u20b9{num(a.fy_val['2016-17'])} crore in FY2016-17, "
                  f"\u20b9{num(a.fy_val['2017-18'] / 1e5, 2)} lakh crore in FY2017-18, "
                  f"\u20b9{num(a.fy_val['2018-19'] / 1e5, 2)} lakh crore in FY2018-19 and "
                  f"\u20b9{num(a.fy_val['2025-26'] / 1e5, 2)} lakh crore in FY2025-26. Volume runs the same way but "
                  f"faster: {num(a.fy_vol['2025-26'])} million transactions in FY2025-26 against "
                  f"{num(a.fy_vol['2016-17'], 2)} million in the first year, {num(a.mult_volume)} times more against "
                  f"{num(a.mult_value)} times more value. The last row, FY2026-27, holds only "
                  f"{a.fy_n.get('2026-27', 0)} months.")

        self.heading("5. Pivot table 2: value by financial year and month")
        self.para("The second pivot table puts financial years down the side and the month number across the top, with the "
                  "sum of value in the body. Reading across a row shows what a single year did month by month; reading "
                  "down a column shows how the same month behaved over the years. It answers question 5.")
        self.figure("Pivot 2:")

        self.heading("6. The answers, in simple sentences")
        for i, q in enumerate(a.questions(), start=1):
            self.numbered(i, q["answer"], size=10)

        self.heading("7. What the numbers say")
        self.bullet(f"UPI is {num(a.mult_value)} times bigger than in its first year, and value still grew "
                    f"{num(a.yoy_val['2025-26'], 1)}% in FY2025-26.")
        self.bullet("Small payments are driving the growth. Volume grows three times faster than value, and the average "
                    f"ticket size has fallen {num((1 - a.last_ticket / a.peak_ticket) * 100)}% from its 2019 peak.")
        self.bullet("Growth is slowing in percentage terms but the absolute numbers are still enormous: FY2025-26 added "
                    f"\u20b9{num((a.fy_val['2025-26'] - a.fy_val['2024-25']) / 1e5, 2)} lakh crore of value over the year before.")
        self.bullet("The seasonal peak is March, not October or November, so quarter-end business payments matter more "
                    "than festive shopping here.")

        self.heading("8. Caveats and files")
        self.para(f"FY2026-27 has only {a.fy_n.get('2026-27', 0)} months, so it is left out of every comparison here. "
                  "Average ticket size before 2017 is unreliable, because monthly volume is rounded to two decimals of a "
                  "million, so it is read from 2017 onwards. The two source inconsistencies found in Week 1 were not "
                  "overwritten: average daily volume is 0 for July to October 2016, and volume reconciliation is off by "
                  "16 to 35 per cent in March 2018 and May 2019.", size=10)
        p = self.doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        r = p.add_run("Workbook: ")
        r.bold = True
        r.font.size = Pt(10)
        p.add_run("UPI_Week2_Analysis_HariomGupta.xlsx, eight tabs.").font.size = Pt(10)
        p = self.doc.add_paragraph()
        r = p.add_run("Google Sheet link: ")
        r.bold = True
        r.font.size = Pt(10)
        link = p.add_run(self.sheet_url)
        link.font.size = Pt(8.5)
        link.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)

    def save(self, path: str) -> str:
        self.doc.save(path)
        return path


# --------------------------------------------------------------------------
def build(workbook: str, outdir: str, sheet_url: str, input_path: str) -> str:
    os.makedirs(outdir, exist_ok=True)
    figures = screenshots(workbook, outdir)
    a = Analysis(load(input_path))
    report = Report(a, sheet_url, figures)
    report.build()
    return report.save(os.path.join(outdir, "Week2_Formulas_Report_Hariom_Gupta.docx"))


def main() -> None:
    ap = argparse.ArgumentParser(description="Build the Week 2 Word report.")
    ap.add_argument("--workbook", default="output/UPI_Week2_Analysis_HariomGupta.xlsx")
    ap.add_argument("--input", default="data/upi_clean_wide.csv")
    ap.add_argument("--outdir", default="output")
    ap.add_argument("--sheet-url", default="")
    args = ap.parse_args()
    if not shutil.which("soffice") or not shutil.which("pdftoppm"):
        print("LibreOffice and poppler-utils are needed for the screenshots.")
        return
    print("saved", build(args.workbook, args.outdir, args.sheet_url, args.input))


if __name__ == "__main__":
    main()
