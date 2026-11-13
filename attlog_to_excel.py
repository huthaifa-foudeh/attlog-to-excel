#!/usr/bin/env python3
"""Turn a fingerprint-reader attendance log (attlog.dat) into a clean Excel sheet.

Layout: one row per employee. Every day gets three columns (check-in,
check-out, hours worked) and every week ends with a weekly-total column.
The sheet holds plain values only: no formulas, no extra tabs.

Input: the tab-separated attlog.dat that ZKTeco-style readers export over
USB. Only the first two fields are used: user ID and timestamp.
"""
import argparse
import csv
import datetime as dt
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

LABELS = {
    "en": {
        "sheet": "Attendance",
        "id": "Employee ID",
        "name": "Name",
        "sub": ["In", "Out", "Hours"],
        "week_total": "Week total (h)",
        "arrow": "→",
        "days": ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
        "rtl": False,
    },
    "ar": {
        "sheet": "الحضور",
        "id": "رقم الموظف",
        "name": "اسم الموظف",
        "sub": ["وقت الحضور", "وقت المغادرة", "ساعات الدوام"],
        "week_total": "إجمالي ساعات الأسبوع",
        "arrow": "←",
        "days": ["الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت", "الأحد"],
        "rtl": True,
    },
}
WEEKDAYS = {"mon": 0, "tue": 1, "wed": 2, "thu": 3, "fri": 4, "sat": 5, "sun": 6}


def parse_id(value):
    """Numeric IDs become ints so they sort 1, 2, ... 10 instead of 1, 10, 2."""
    value = str(value).strip()
    return int(value) if value.isdigit() else value


def id_sort_key(emp):
    return (0, emp, "") if isinstance(emp, int) else (1, 0, str(emp))


def read_attlog(path):
    df = pd.read_csv(path, sep="\t", header=None, dtype=str,
                     on_bad_lines="skip", engine="python")
    if df.shape[1] < 2:
        sys.exit(f"error: {path} does not look like an attlog file (need ID<TAB>timestamp)")
    df = df.iloc[:, :2]
    df.columns = ["emp", "ts"]
    df["emp"] = df["emp"].fillna("").str.strip()
    df["ts"] = pd.to_datetime(df["ts"].fillna("").str.strip(), errors="coerce")
    df = df[(df["emp"] != "") & df["ts"].notna()].copy()
    df["emp"] = df["emp"].map(parse_id)
    df["date"] = df["ts"].dt.date
    return df


def read_names(path):
    """CSV with two columns: id,name. A header row is optional."""
    names = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.reader(f):
            if len(row) < 2 or not row[0].strip():
                continue
            if row[0].strip().lower() in ("id", "employee id", "emp"):
                continue
            names[parse_id(row[0])] = row[1].strip()
    return names


def week_start(day, first_weekday):
    return day - dt.timedelta(days=(day.weekday() - first_weekday) % 7)


def build_sheet(df, names, out_path, lang="en", first_weekday=5, clock24=False,
                all_days=False, date_from=None, date_to=None):
    L = LABELS[lang]
    if date_from:
        df = df[df["date"] >= date_from]
    if date_to:
        df = df[df["date"] <= date_to]
    if df.empty:
        sys.exit("error: no punches left after filtering")

    if all_days:
        start, end = date_from or df["date"].min(), date_to or df["date"].max()
        dates = [start + dt.timedelta(days=i) for i in range((end - start).days + 1)]
    else:
        # Only days on which somebody punched; rest days drop out on their own.
        dates = sorted(df["date"].unique())

    weeks = {}
    for d in dates:
        weeks.setdefault(week_start(d, first_weekday), []).append(d)

    # First punch = in, last punch = out. A single punch has no out or hours.
    cell = {}
    for (d, e), g in df.groupby(["date", "emp"])["ts"]:
        first, last, n = g.min(), g.max(), g.count()
        if n == 1:
            cell[(d, e)] = (first.time(), None, None)
        else:
            cell[(d, e)] = (first.time(), last.time(),
                            round((last - first).total_seconds() / 3600.0, 2))

    roster = sorted(set(df["emp"]) | set(names), key=id_sort_key)

    # Muted palette, banded rows
    font = "Arial"
    h1_fill = PatternFill("solid", fgColor="E9EEF2")
    h2_fill = PatternFill("solid", fgColor="F4F6F8")
    wk_fill = PatternFill("solid", fgColor="EFF2F5")
    band_fill = PatternFill("solid", fgColor="EDF2F7")
    h1_font = Font(name=font, bold=True, size=10, color="35424E")
    h2_font = Font(name=font, size=9, color="61707E")
    body = Font(name=font, size=10, color="333333")
    wk_font = Font(name=font, size=10, bold=True, color="46524B")
    hair = Side(style="thin", color="E0E4E8")
    soft = Side(style="thin", color="BCC6CE")
    b_cell = Border(left=hair, right=hair, top=hair, bottom=hair)
    b_sep = Border(left=hair, right=soft, top=hair, bottom=hair)
    b_week = Border(left=soft, right=soft, top=hair, bottom=hair)
    wrap = Alignment(horizontal="center", vertical="center", wrap_text=True)
    center = Alignment(horizontal="center", vertical="center")
    name_align = Alignment(horizontal="right" if L["rtl"] else "left", vertical="center")
    time_fmt = "hh:mm" if clock24 else "h:mm AM/PM"

    wb = Workbook()
    ws = wb.active
    ws.title = L["sheet"]
    ws.sheet_view.rightToLeft = L["rtl"]
    ws.sheet_view.showGridLines = False

    for col, label, width in ((1, L["id"], 11), (2, L["name"], 20)):
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        c = ws.cell(row=1, column=col, value=label)
        c.fill, c.font, c.alignment, c.border = h1_fill, h1_font, wrap, b_sep
        ws.column_dimensions[get_column_letter(col)].width = width

    col_of_date, total_col = {}, {}
    col = 3
    for wk in sorted(weeks):
        for d in weeks[wk]:
            ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col + 2)
            h = ws.cell(row=1, column=col, value=f"{d}\n{L['days'][d.weekday()]}")
            h.fill, h.font, h.alignment = h1_fill, h1_font, wrap
            for j, label in enumerate(L["sub"]):
                s = ws.cell(row=2, column=col + j, value=label)
                s.fill, s.font, s.alignment, s.border = h2_fill, h2_font, wrap, b_cell
                ws.column_dimensions[get_column_letter(col + j)].width = 11.5 if j < 2 else 10
            col_of_date[d] = col
            col += 3
        ws.merge_cells(start_row=1, start_column=col, end_row=2, end_column=col)
        end = wk + dt.timedelta(days=6)
        t = ws.cell(row=1, column=col,
                    value=f"{L['week_total']}\n{wk:%m-%d} {L['arrow']} {end:%m-%d}")
        t.fill, t.font, t.alignment, t.border = wk_fill, h1_font, wrap, b_week
        ws.column_dimensions[get_column_letter(col)].width = 13
        total_col[wk] = col
        col += 1
    ws.row_dimensions[1].height = 36
    ws.row_dimensions[2].height = 28

    first_row = 3
    for r, emp in enumerate(roster, start=first_row):
        band = band_fill if (r - first_row) % 2 == 1 else None
        a = ws.cell(row=r, column=1, value=emp)
        b = ws.cell(row=r, column=2, value=names.get(emp))
        a.alignment, a.font, a.border = center, body, b_cell
        b.alignment, b.font, b.border = name_align, body, b_sep
        if band:
            a.fill = b.fill = band
        for wk in sorted(weeks):
            total = 0.0
            for d in weeks[wk]:
                values = cell.get((d, emp), (None, None, None))
                if values[2] is not None:
                    total += values[2]
                for j in range(3):
                    x = ws.cell(row=r, column=col_of_date[d] + j, value=values[j])
                    x.font, x.alignment = body, center
                    x.border = b_sep if j == 2 else b_cell
                    x.number_format = time_fmt if j < 2 else "0.00"
                    if band:
                        x.fill = band
            tc = ws.cell(row=r, column=total_col[wk], value=round(total, 2) if total else None)
            tc.font, tc.alignment, tc.border = wk_font, center, b_week
            tc.fill, tc.number_format = (band or wk_fill), "0.00"
        ws.row_dimensions[r].height = 19

    ws.freeze_panes = "C3"
    # Print: landscape, one page wide
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(out_path)
    return len(roster), len(dates), len(weeks)


def main():
    p = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    p.add_argument("attlog", type=Path, help="attlog.dat exported from the reader")
    p.add_argument("-n", "--names", type=Path, help="CSV with id,name per employee")
    p.add_argument("-o", "--output", type=Path, help="output .xlsx (default: next to the input)")
    p.add_argument("--from", dest="date_from", type=dt.date.fromisoformat,
                   help="first day to include, YYYY-MM-DD")
    p.add_argument("--to", dest="date_to", type=dt.date.fromisoformat,
                   help="last day to include, YYYY-MM-DD")
    p.add_argument("--week-start", choices=WEEKDAYS, default="sat",
                   help="first day of the work week (default: sat)")
    p.add_argument("--lang", choices=LABELS, default="en", help="header language (default: en)")
    p.add_argument("--24h", dest="clock24", action="store_true", help="24-hour clock for in/out")
    p.add_argument("--all-days", action="store_true",
                   help="include days with no punches at all (e.g. weekends)")
    args = p.parse_args()

    df = read_attlog(args.attlog)
    names = read_names(args.names) if args.names else {}
    out = args.output or args.attlog.with_suffix(".xlsx")
    rows, days, weeks = build_sheet(df, names, out, lang=args.lang,
                                    first_weekday=WEEKDAYS[args.week_start],
                                    clock24=args.clock24, all_days=args.all_days,
                                    date_from=args.date_from, date_to=args.date_to)
    print(f"saved {out}: {rows} employees, {days} days, {weeks} weeks")


if __name__ == "__main__":
    main()
