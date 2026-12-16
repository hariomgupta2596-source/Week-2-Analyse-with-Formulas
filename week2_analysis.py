"""
Week 2: Analyse with Formulas - shared analysis layer.

Reads the cleaned Week 1 table (one row per month) and computes every figure
used in the workbook and the report, so both always agree.

Input is either:
  - the Week 1 cleaned CSV  (Month, UPI Value (INR crore), UPI Volume (million), ...)
  - the Week 1 workbook     (xlsx, sheet "3. Clean Data")

Run this file directly for a printed summary:
    python week2_analysis.py --input data/upi_clean_wide.csv
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
from dataclasses import dataclass


# --------------------------------------------------------------------------
# loading
# --------------------------------------------------------------------------
@dataclass
class Month:
    month: dt.date
    val: float        # UPI value, INR crore
    vol: float        # UPI volume, million transactions
    adv: float        # average daily value, INR crore per day
    advv: float       # average daily volume, million per day


def _to_date(value) -> dt.date:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    text = str(value).strip()[:10]
    return dt.date.fromisoformat(text)


def load(path: str) -> list[Month]:
    """Read the cleaned table from a CSV or from the Week 1 workbook."""
    if path.lower().endswith((".xlsx", ".xlsm")):
        return _load_xlsx(path)
    return _load_csv(path)


def _load_csv(path: str) -> list[Month]:
    out: list[Month] = []
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            out.append(
                Month(
                    month=_to_date(row["Month"]),
                    val=float(row["UPI Value (INR crore)"] or 0),
                    vol=float(row["UPI Volume (million)"] or 0),
                    adv=float(row["Avg Daily Value (INR crore/day)"] or 0),
                    advv=float(row["Avg Daily Volume (million/day)"] or 0),
                )
            )
    return sorted(out, key=lambda m: m.month)


def _load_xlsx(path: str) -> list[Month]:
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["3. Clean Data"] if "3. Clean Data" in wb.sheetnames else wb.worksheets[0]
    out: list[Month] = []
    started = False
    for row in ws.iter_rows(values_only=True):
        if row and isinstance(row[0], str) and row[0].strip() == "Month":
            started = True
            continue
        if not started or not row or row[0] is None:
            continue
        out.append(
            Month(
                month=_to_date(row[0]),
                val=float(row[1] or 0),
                vol=float(row[2] or 0),
                adv=float(row[3] or 0),
                advv=float(row[4] or 0),
            )
        )
    return sorted(out, key=lambda m: m.month)


# --------------------------------------------------------------------------
# formatting
# --------------------------------------------------------------------------
def num(x: float, decimals: int = 0) -> str:
    """Plain thousands grouping, e.g. 31423249.76 -> 31,423,250."""
    return f"{x:,.{decimals}f}"


def inr(x: float) -> str:
    """Indian digit grouping, e.g. 31423249.76 -> 3,14,23,249.76."""
    whole, _, frac = f"{x:,.2f}".partition(".")
    digits = whole.replace(",", "")
    if len(digits) > 3:
        head, tail = digits[:-3], digits[-3:]
        parts = []
        while len(head) > 2:
            parts.insert(0, head[-2:])
            head = head[:-2]
        if head:
            parts.insert(0, head)
        whole = ",".join(parts) + "," + tail
    return whole + ("." + frac if frac else "")


def fy_label(month: dt.date) -> str:
    """Financial year, April to March, written as 2025-26."""
    start = month.year if month.month >= 4 else month.year - 1
    return f"{start}-{(start + 1) % 100:02d}"


# --------------------------------------------------------------------------
# analysis
# --------------------------------------------------------------------------
class Analysis:
    def __init__(self, months: list[Month]):
        self.months = months
        self.by_month = {m.month: m for m in months}
        self.fy_of = {m.month: fy_label(m.month) for m in months}
        self.fys = sorted({self.fy_of[m.month] for m in months})

        self.fy_val: dict[str, float] = {}
        self.fy_vol: dict[str, float] = {}
        self.fy_n: dict[str, int] = {}
        for m in months:
            f = self.fy_of[m.month]
            self.fy_val[f] = self.fy_val.get(f, 0.0) + m.val
            self.fy_vol[f] = self.fy_vol.get(f, 0.0) + m.vol
            self.fy_n[f] = self.fy_n.get(f, 0) + 1

        self.ticket = {f: self.fy_val[f] * 10 / self.fy_vol[f] for f in self.fys if self.fy_vol[f]}
        self.yoy_val = {
            f: (self.fy_val[f] / self.fy_val[self.fys[i - 1]] - 1) * 100
            for i, f in enumerate(self.fys)
            if i > 0 and self.fy_val[self.fys[i - 1]]
        }
        self.yoy_vol = {
            f: (self.fy_vol[f] / self.fy_vol[self.fys[i - 1]] - 1) * 100
            for i, f in enumerate(self.fys)
            if i > 0 and self.fy_vol[self.fys[i - 1]]
        }

        # question 1: growth since the first year
        self.mult_value = self.fy_val["2025-26"] / self.fy_val["2016-17"]
        self.mult_volume = self.fy_vol["2025-26"] / self.fy_vol["2016-17"]

        # question 2: average ticket size (from 2017, see README caveats)
        self.peak_month, self.peak_ticket = max(
            ((m, m.val * 10 / m.vol) for m in months
             if m.month >= dt.date(2018, 4, 1) and m.vol),
            key=lambda pair: pair[1],
        )
        self.last = months[-1]
        self.last_ticket = self.last.val * 10 / self.last.vol

        # question 3: demonetisation
        pre = [m for m in months if m.month.year == 2016 and 4 <= m.month.month <= 10]
        self.pre_avg = sum(m.val for m in pre) / len(pre)
        self.nov16 = self.by_month[dt.date(2016, 11, 1)].val
        self.dec16 = self.by_month[dt.date(2016, 12, 1)].val
        y2017 = [m for m in months if m.month.year == 2017]
        self.y2017_avg = sum(m.val for m in y2017) / len(y2017)

        # question 4: slowing growth
        early = ["2020-21", "2021-22", "2022-23"]
        late = ["2023-24", "2024-25", "2025-26"]
        self.avg_early_val = sum(self.yoy_val[f] for f in early) / 3
        self.avg_late_val = sum(self.yoy_val[f] for f in late) / 3
        self.avg_early_vol = sum(self.yoy_vol[f] for f in early) / 3
        self.avg_late_vol = sum(self.yoy_vol[f] for f in late) / 3

        # question 5: seasonality, full financial years from FY2019-20 only
        self.full_fys = [f for f in self.fys if f >= "2019-20" and self.fy_n[f] == 12]

    # ---- seasonality -----------------------------------------------------
    def share(self, month_no: int, key: str = "val") -> float:
        totals = self.fy_val if key == "val" else self.fy_vol
        values = [
            (getattr(m, key) / totals[self.fy_of[m.month]]) * 100
            for m in self.months
            if self.fy_of[m.month] in self.full_fys and m.month.month == month_no
        ]
        return sum(values) / len(values)

    # ---- the five answers ------------------------------------------------
    def questions(self, r0: int = 4, rn: int = 130) -> list[dict]:
        """Each question with its sentence and the metrics behind it.

        `formula` is the exact Excel formula written into the workbook and
        `value` is the same number computed here, so the report never
        disagrees with the sheet. r0/rn are the first and last data rows of
        the Clean Data tab, used to build the ranges.
        """
        cd = "'2. Clean Data'!"
        fys = "'5. FY Summary'!"
        B, C = f"{cd}B{r0}:B{rn}", f"{cd}C{r0}:C{rn}"
        J = f"{cd}J{r0}:J{rn}"
        A, G, I = f"{cd}A{r0}:A{rn}", f"{cd}G{r0}:G{rn}", f"{cd}I{r0}:I{rn}"
        F, K, L = f"{cd}F{r0}:F{rn}", f"{cd}K{r0}:K{rn}", f"{cd}L{r0}:L{rn}"
        M, N = f"{cd}M{r0}:M{rn}", f"{cd}N{r0}:N{rn}"
        last = rn

        q1 = dict(
            id="Q1",
            question="How fast has UPI grown in value and in volume since 2016, and has volume grown faster than value?",
            answer=(
                f"In FY2016-17 UPI moved \u20b9{num(self.fy_val['2016-17'])} crore of value and "
                f"{num(self.fy_vol['2016-17'], 2)} million transactions; in FY2025-26 it moved "
                f"\u20b9{num(self.fy_val['2025-26'])} crore and {num(self.fy_vol['2025-26'])} million "
                f"transactions. Value is up {num(self.mult_value)} times and volume "
                f"{num(self.mult_volume)} times, so volume grew about three times faster than value."
            ),
            metrics=[
                ("Value in FY2016-17 (\u20b9 crore)", f'=SUMIFS({B},{J},"2016-17")', "#,##0", self.fy_val["2016-17"]),
                ("Value in FY2025-26 (\u20b9 crore)", f'=SUMIFS({B},{J},"2025-26")', "#,##0", self.fy_val["2025-26"]),
                ("Volume in FY2016-17 (million)", f'=SUMIFS({C},{J},"2016-17")', "#,##0.00", self.fy_vol["2016-17"]),
                ("Volume in FY2025-26 (million)", f'=SUMIFS({C},{J},"2025-26")', "#,##0.00", self.fy_vol["2025-26"]),
                ("Value grew this many times", "{m1}/{m0}", "#,##0", self.mult_value),
                ("Volume grew this many times", "{m3}/{m2}", "#,##0", self.mult_volume),
            ],
        )

        q2 = dict(
            id="Q2",
            question="What has happened to the average ticket size of a UPI payment over time, and where did it rise or fall sharply?",
            answer=(
                f"Average ticket size has come down over the long run. It was \u20b93,807 in March 2017, when "
                f"there were very few payments and each one was large, and it reached a later peak of "
                f"\u20b9{num(self.peak_ticket)} in {self.peak_month.month.strftime('%B %Y')}. Since then it has "
                f"fallen to \u20b9{num(self.ticket['2020-21'])} in FY2020-21, \u20b9{num(self.ticket['2023-24'])} "
                f"in FY2023-24 and \u20b9{num(self.ticket['2025-26'])} in FY2025-26, and in "
                f"{self.last.month.strftime('%B %Y')} it was \u20b9{num(self.last_ticket)}, about "
                f"{num((1 - self.last_ticket / self.peak_ticket) * 100)}% below the "
                f"{self.peak_month.month.strftime('%B %Y')} peak, because the number of payments is growing "
                f"faster than their value."
            ),
            metrics=[
                ("Peak average ticket size since 2018 (\u20b9)",
                 f"=ROUND(MAX({cd}F{r0 + 24}:F{rn}),2)", "#,##0.00", self.peak_ticket),
                (f"Average ticket size, {self.last.month.strftime('%b %Y')} (\u20b9)",
                 f"=ROUND({cd}B{last}*10/{cd}C{last},2)", "#,##0.00", self.last_ticket),
                ("Average ticket size, FY2025-26 (\u20b9)",
                 f'=ROUND(SUMIFS({B},{J},"2025-26")*10/SUMIFS({C},{J},"2025-26"),2)',
                 "#,##0.00", self.ticket["2025-26"]),
                ("Fall from the peak (%)", "{m1}/{m0}", "0.00", (1 - self.last_ticket / self.peak_ticket) * 100),
            ],
        )

        q3 = dict(
            id="Q3",
            question="Did demonetisation in November 2016 cause a permanent step up in UPI usage, or was the jump temporary?",
            answer=(
                f"In the seven months before demonetisation UPI averaged \u20b9{num(self.pre_avg)} crore of value "
                f"a month. November 2016 carried \u20b9{num(self.nov16)} crore, December \u20b9{num(self.dec16)} "
                f"crore, and the 2017 monthly average was \u20b9{num(self.y2017_avg)} crore, "
                f"{num(self.y2017_avg / self.pre_avg)} times the pre-ban level. The jump held and then kept "
                f"growing, so the effect was permanent, not temporary."
            ),
            metrics=[
                ("Average monthly value, Apr-Oct 2016 (\u20b9 crore)",
                 f'=ROUND(AVERAGEIFS({B},{A},"<="&DATE(2016,10,1)),2)', "#,##0.00", self.pre_avg),
                ("Value in November 2016 (\u20b9 crore)",
                 f"=ROUND(INDEX({B},MATCH(DATE(2016,11,1),{A},0)),2)", "#,##0.00", self.nov16),
                ("Value in December 2016 (\u20b9 crore)",
                 f"=ROUND(INDEX({B},MATCH(DATE(2016,12,1),{A},0)),2)", "#,##0.00", self.dec16),
                ("Average monthly value in 2017 (\u20b9 crore)",
                 f"=ROUND(AVERAGEIFS({B},{G},2017),2)", "#,##0.00", self.y2017_avg),
                ("2017 average compared with before the ban (times)", "{m3}/{m0}", "#,##0",
                 self.y2017_avg / self.pre_avg),
            ],
        )

        q4 = dict(
            id="Q4",
            question="Is growth slowing after 2023 compared with 2020 to 2022, and which financial year recorded the highest year-on-year growth?",
            answer=(
                f"Growth is slowing. Year-on-year growth in value averaged {num(self.avg_early_val, 1)}% across "
                f"FY2020-21 to FY2022-23 but {num(self.avg_late_val, 1)}% across FY2023-24 to FY2025-26, and "
                f"volume growth fell from {num(self.avg_early_vol, 1)}% to {num(self.avg_late_vol, 1)}%. The "
                f"highest year-on-year growth was FY2017-18, {num(self.yoy_val['2017-18'], 1)}% in value and "
                f"{num(self.yoy_vol['2017-18'], 1)}% in volume, which is the first full year after launch; the "
                f"strongest normal year was FY2018-19 at {num(self.yoy_val['2018-19'], 1)}% in value and "
                f"{num(self.yoy_vol['2018-19'], 1)}% in volume."
            ),
            metrics=[
                ("Average value growth FY2020-21 to FY2022-23 (%)", f"=ROUND(AVERAGE({fys}F8:F10),2)",
                 "0.00", self.avg_early_val),
                ("Average value growth FY2023-24 to FY2025-26 (%)", f"=ROUND(AVERAGE({fys}F11:F13),2)",
                 "0.00", self.avg_late_val),
                ("Highest value growth in any full year (%)", f"=ROUND(MAX({fys}F5:F13),2)",
                 "0.00", max(self.yoy_val[f] for f in self.fys[1:-1])),
                ("Year that growth belongs to",
                 f"=INDEX({fys}A5:A13,MATCH(MAX({fys}F5:F13),{fys}F5:F13,0))",
                 "@", max((f for f in self.fys[1:-1]), key=lambda f: self.yoy_val[f])),
            ],
        )

        q5 = dict(
            id="Q5",
            question="Is there a seasonal pattern within the year, for example around the festive months of October and November, and is it stronger in volume than in value?",
            answer=(
                f"There is a seasonal pattern, but the peak is at the end of the financial year rather than in "
                f"the festive season. March is the strongest month, taking {num(self.share(3), 1)}% of a year's "
                f"value and {num(self.share(3, 'vol'), 1)}% of its volume, and April is the weakest at "
                f"{num(self.share(4), 1)}% of value, held down by April 2020, when the lockdown month took only "
                f"3.7%. October takes {num(self.share(10), 1)}% of value and {num(self.share(10, 'vol'), 1)}% of "
                f"volume and November {num(self.share(11), 1)}% and {num(self.share(11, 'vol'), 1)}%, so both "
                f"festive months sit only a little above the {num(100 / 12, 1)}% an even share would give, and "
                f"the lift is barely stronger in volume than in value."
            ),
            metrics=[
                ("March share of a year's value (%)", f"=ROUND(AVERAGEIFS({M},{I},3),2)", "0.00", self.share(3)),
                ("March share of a year's volume (%)", f"=ROUND(AVERAGEIFS({N},{I},3),2)", "0.00", self.share(3, "vol")),
                ("April share of a year's value (%)", f"=ROUND(AVERAGEIFS({M},{I},4),2)", "0.00", self.share(4)),
                ("October share of a year's value (%)", f"=ROUND(AVERAGEIFS({M},{I},10),2)", "0.00", self.share(10)),
                ("November share of a year's value (%)", f"=ROUND(AVERAGEIFS({M},{I},11),2)", "0.00", self.share(11)),
                ("October share of a year's volume (%)", f"=ROUND(AVERAGEIFS({N},{I},10),2)", "0.00", self.share(10, "vol")),
                ("November share of a year's volume (%)", f"=ROUND(AVERAGEIFS({N},{I},11),2)", "0.00", self.share(11, "vol")),
            ],
        )

        return [q1, q2, q3, q4, q5]

    # ---- the six findings ------------------------------------------------
    def findings(self) -> list[tuple[str, str]]:
        return [
            ("UPI is about 4,500 times bigger than in its first year.",
             f"Value went from \u20b9{num(self.fy_val['2016-17'])} crore in FY2016-17 to "
             f"\u20b9{num(self.fy_val['2025-26'])} crore in FY2025-26, and volume from "
             f"{num(self.fy_vol['2016-17'], 2)} million to {num(self.fy_vol['2025-26'])} million transactions."),
            ("Volume has grown about three times faster than value.",
             f"Value rose {num(self.mult_value)} times and volume {num(self.mult_volume)} times, so the average "
             f"payment is getting smaller, not bigger."),
            ("The average payment has shrunk from \u20b9" + num(self.peak_ticket) + " in "
             + self.peak_month.month.strftime("%B %Y") + " to \u20b9" + num(self.last_ticket) + " in "
             + self.last.month.strftime("%B %Y") + ".",
             f"That is a fall of about {num((1 - self.last_ticket / self.peak_ticket) * 100)}%. Small-value "
             f"payments, not large transfers, are driving the growth."),
            ("Growth is slowing but is still fast.",
             f"Value growth averaged {num(self.avg_early_val, 1)}% a year in FY2020-21 to FY2022-23 and "
             f"{num(self.avg_late_val, 1)}% in FY2023-24 to FY2025-26. Volume growth fell from "
             f"{num(self.avg_early_vol, 1)}% to {num(self.avg_late_vol, 1)}% over the same split."),
            ("Demonetisation was a permanent step up, not a spike.",
             f"Monthly value went from \u20b9{num(self.pre_avg)} crore before the note ban to "
             f"\u20b9{num(self.nov16)} crore in November 2016 and \u20b9{num(self.y2017_avg)} crore a month "
             f"through 2017, and it never came back down."),
            ("The seasonal peak is at the end of the financial year, not in the festive season.",
             f"March takes {num(self.share(3), 1)}% of a year's value and April only {num(self.share(4), 1)}%. "
             f"October reaches {num(self.share(10), 1)}% and November {num(self.share(11), 1)}%, only just "
             f"above the {num(100 / 12, 1)}% even share."),
        ]


def main() -> None:
    ap = argparse.ArgumentParser(description="Print the Week 2 key numbers.")
    ap.add_argument("--input", default="data/upi_clean_wide.csv")
    args = ap.parse_args()

    a = Analysis(load(args.input))
    print(f"{len(a.months)} months, {a.months[0].month} to {a.months[-1].month}")
    for q in a.questions():
        print(f"\n{q['id']}. {q['question']}\n   {q['answer']}")


if __name__ == "__main__":
    main()
