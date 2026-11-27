"""
build_tracker_v3.py
-------------------
Builds the whole CA Equity Markets Tracker from scratch - no pristine
template, no inherited Bloomberg formulas, no hand-patched cells.

Everything downstream of NAV is generated, so the layout is whatever this
file says it is. That removes the single biggest fragility of v1/v2: a
binary .xlsx that had to survive git, Excel auto-repair and manual edits
while 672 positional formulas silently depended on column order.

Sheets produced, in order:

  Tracker        the send-ready page, with a TRI / PRI toggle in C6
  Peaks & Lows   previous peak and bottom with dates, same toggle
  Coverage       per index: both series, their sources, spans, and basis
  NAV            the data: a PRI column and a TRI column for every index
  Indices Return the calculation layer (hidden on save)

Data flow:

  indices_config_v2.csv          declares PRI and TRI series per index
        |
  refresh_history_v2.py          fetches each, caches history/<slug>__pri.csv
        |                                           history/<slug>__tri.csv
        v
  NAV sheet                      calendar-complete, forward-filled, capped
        |
  Indices Return (hidden)        INDEX() off pre-resolved row numbers
        |
  Tracker / Peaks & Lows         pure cross-sheet references

Why NAV is laid out in PRI/TRI pairs: the basis toggle then becomes a +0
or +1 on one column index, so a single cell flips all 636 return cells
without duplicating a sheet or a single formula.

Why INDEX instead of VLOOKUP: v1 ran two VLOOKUPs per cell over
Sheet1!$B$15:$BE$1048576 - about 59 million cells, 1,344 times. Here the
as-of row and the twelve anchor rows are resolved once each in row 7, and
every return cell is two INDEX() reads at a known row. Thirteen searches
for the whole workbook instead of 1,344 scans.

Usage:
    python build_tracker_v3.py --config indices_config_v2.csv \
        --history-dir history --output CA_Equity_Markets_Tracker.xlsx

    # to rebuild from the old v1 workbook instead of the history cache:
    python build_tracker_v3.py --config indices_config_v2.csv \
        --seed-from CA_Equity_Markets_Tracker_v1.xlsx --output out.xlsx
"""
import argparse
import csv
import os
import re
from datetime import datetime, timedelta

import openpyxl
from openpyxl.formatting.rule import ColorScaleRule, Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# --------------------------------------------------------------- constants

NAV_FIRST_ROW = 15          # data starts here; rows 1-14 are headers
NAV_MAX_ROW = 20000         # bound for the MATCH ranges
NAV_LAST_COL = "DZ"         # bound for the INDEX ranges (130 cols = 64 indices)
IR_FIRST_ROW = 9
MAX_FFILL_DAYS = 10         # see fill_forward()

PERIODS = [
    # (header, anchor formula relative to $D$3, exponent)
    ("1 Week", "=$D$3-7", 1),
    ("MTD", "=EOMONTH($D$3,-1)", 1),
    ("1 Month", "=EDATE($D$3,-1)", 1),
    ("3 Month", "=EDATE($D$3,-3)", 1),
    ("6 Month", "=EDATE($D$3,-6)", 1),
    ("CYTD", "=DATE(YEAR($D$3)-1,12,31)", 1),
    ("FYTD", "=IF(MONTH($D$3)>=4,DATE(YEAR($D$3),3,31),DATE(YEAR($D$3)-1,3,31))", 1),
    ("1 Year", "=EDATE($D$3,-12)", 1),
    ("2 Year", "=EDATE($D$3,-24)", 0.5),
    ("3 Year", "=EDATE($D$3,-36)", 1 / 3),
    ("5 Year", "=EDATE($D$3,-60)", 0.2),
    ("10 Year", "=EDATE($D$3,-120)", 0.1),
]

NAVY = "1F3864"
PALE = "D9E2F3"
AMBER = "FFF2CC"
GREY = "808080"
EXCLUDE_FROM_RANK = {"Volatility"}
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def hdr_font():
    return Font(bold=True, color="FFFFFF", size=10)


def slugify(label):
    return re.sub(r"[^a-z0-9]+", "_", label.strip().lower()).strip("_")


# --------------------------------------------------------------- data in

def load_config(path):
    with open(path, newline="", encoding="utf-8") as f:
        return [r for r in csv.DictReader(f) if r.get("label")]


def load_cached(history_dir, label, basis):
    """history/<slug>__pri.csv or __tri.csv -> [(date, value)], oldest first."""
    path = os.path.join(history_dir, f"{slugify(label)}__{basis}.csv")
    if not os.path.exists(path):
        return []
    out = []
    with open(path, newline="") as f:
        for row in csv.reader(f):
            if not row or row[0].startswith("#") or row[0] == "date":
                continue
            out.append((datetime.strptime(row[0], "%Y-%m-%d").date(), float(row[1])))
    out.sort()
    return out


def seed_from_v1(path, seed_map):
    """Pull series out of a v1 workbook's Sheet1 for a no-network rebuild."""
    from openpyxl.utils import column_index_from_string
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["Sheet1"]
    want = {column_index_from_string(c): key for c, key in seed_map.items()}
    series = {key: [] for key in seed_map.values()}
    for r in range(NAV_FIRST_ROW, ws.max_row + 1):
        d = ws.cell(row=r, column=2).value
        if not isinstance(d, datetime):
            continue
        d = d.date()
        for col, key in want.items():
            v = ws.cell(row=r, column=col).value
            if isinstance(v, (int, float)):
                series[key].append((d, float(v)))
    # v1 forward-filled everything, so collapse runs back to real observations
    for key, pts in series.items():
        collapsed, last = [], None
        for d, v in pts:
            if v != last:
                collapsed.append((d, v))
                last = v
        series[key] = collapsed
    return series


def fill_forward(points, start, end):
    """Calendar-complete the series so an exact-match MATCH always lands.

    Capped at MAX_FFILL_DAYS past the last real observation. v1 filled to
    the end of the grid unconditionally, which is how four frozen TRI
    columns kept reporting 0.00% for 1 Week and MTD for two and a half
    months without anything looking wrong.
    """
    if not points:
        return {}
    by_date = dict(points)
    out, last_v, last_d = {}, None, None
    d = start
    while d <= end:
        if d in by_date:
            last_v, last_d = by_date[d], d
        if last_v is not None and (d - last_d).days <= MAX_FFILL_DAYS:
            out[d] = last_v
        d += timedelta(days=1)
    return out


# --------------------------------------------------------------- sheets

def build_nav(ws, entries, grid, start, end):
    ws["B2"] = "NAV - daily index levels, price return and total return"
    ws["B2"].font = Font(bold=True, size=12, color=NAVY)
    ws["B4"] = "Built"
    ws["B4"].font = Font(bold=True)
    ws["C4"] = datetime.now()
    ws["C4"].number_format = "dd-mm-yyyy hh:mm"
    ws["B5"] = "Rows are calendar days, forward-filled across weekends and holidays, "
    ws["B6"] = f"and stopped {MAX_FFILL_DAYS} days after a series' last real observation."
    for c in ("B5", "B6"):
        ws[c].font = Font(italic=True, size=9, color=GREY)

    ws["B14"] = "Date"
    ws["B14"].font = hdr_font()
    ws["B14"].fill = PatternFill("solid", fgColor=NAVY)
    ws.column_dimensions["B"].width = 13

    for e in entries:
        for basis in ("pri", "tri"):
            col = e[f"{basis}_col"]
            letter = get_column_letter(col)
            ws.cell(row=12, column=col, value=e["label"]).font = Font(bold=True, size=9)
            c13 = ws.cell(row=13, column=col, value=basis.upper())
            c13.font = Font(bold=True, size=9, color=NAVY)
            c13.alignment = Alignment(horizontal="center")
            c13.fill = PatternFill("solid", fgColor=PALE if basis == "tri" else "FFFFFF")
            ws.cell(row=14, column=col, value="Value").font = hdr_font()
            ws.cell(row=14, column=col).fill = PatternFill("solid", fgColor=NAVY)
            ws.column_dimensions[letter].width = 14

    r = NAV_FIRST_ROW
    d = start
    while d <= end:
        cell = ws.cell(row=r, column=2, value=datetime(d.year, d.month, d.day))
        cell.number_format = "dd-mm-yyyy"
        for e in entries:
            for basis in ("pri", "tri"):
                v = grid[(e["label"], basis)].get(d)
                if v is not None:
                    ws.cell(row=r, column=e[f"{basis}_col"], value=round(v, 4))
        r += 1
        d += timedelta(days=1)
    return r - 1


def build_indices_return(ws, entries, last_row):
    rng = f"NAV!$C:${NAV_LAST_COL}"

    ws["C2"] = "Calculation layer - generated, do not edit by hand"
    ws["C2"].font = Font(bold=True, size=11, color=NAVY)

    ws["C3"] = "Analysis Date"
    ws["D3"] = "=Tracker!$C$5"
    ws["D3"].number_format = "dd-mm-yyyy"
    ws["C4"] = "Basis offset (0 = PRI, 1 = TRI)"
    ws["D4"] = '=IF(Tracker!$C$6="TRI",1,0)'
    ws["C7"] = "NAV row"
    ws["D7"] = f'=IFERROR(MATCH($D$3,NAV!$B${NAV_FIRST_ROW}:$B${last_row},0)+{NAV_FIRST_ROW - 1},"")'
    for c in ("C3", "C4", "C7"):
        ws[c].font = Font(bold=True, size=9)

    ws["A8"] = "dual"
    ws["B8"] = "navcol"
    ws["C8"] = "Index Name"
    ws["D8"] = "offset"
    for i, (name, anchor, exp) in enumerate(PERIODS):
        col = 5 + i
        letter = get_column_letter(col)
        ws.cell(row=5, column=col, value=anchor).number_format = "dd-mm-yyyy"
        ws.cell(row=6, column=col, value=exp)
        ws.cell(row=7, column=col,
                value=f"=IFERROR(MATCH({letter}$5,NAV!$B${NAV_FIRST_ROW}:$B${last_row},1)"
                      f"+{NAV_FIRST_ROW - 1},\"\")")
        h = ws.cell(row=8, column=col, value=name)
        h.font = hdr_font()
        h.fill = PatternFill("solid", fgColor=NAVY)
        h.alignment = Alignment(horizontal="center")
    for c in ("A8", "B8", "C8", "D8"):
        ws[c].font = hdr_font()
        ws[c].fill = PatternFill("solid", fgColor=NAVY)
    ws.column_dimensions["C"].width = 32

    for e in entries:
        r = e["ir_row"]
        # Per-row offset: only dual-basis (domestic) indices follow the
        # Tracker's TRI/PRI toggle. Global, FX and commodity rows carry one
        # series and must read the same column whatever the toggle says.
        ws.cell(row=r, column=1, value=1 if e["dual"] else 0)
        ws.cell(row=r, column=2, value=e["pri_navcol"])
        ws.cell(row=r, column=3, value=e["label"])
        ws.cell(row=r, column=4, value=f"=IF($A{r}=1,$D$4,0)")
        for i, (_, _, _) in enumerate(PERIODS):
            col = 5 + i
            letter = get_column_letter(col)
            now = f"INDEX({rng},$D$7,$B{r}+$D{r})"
            then = f"INDEX({rng},{letter}$7,$B{r}+$D{r})"
            ws.cell(row=r, column=col, value=(
                f'=IFERROR(IF(OR($D$7="",{letter}$7="",{now}=0,{then}=0),"N/A",'
                f'({now}/{then})^{letter}$6-1),"N/A")'
            )).number_format = "0.00%"
    ws.column_dimensions["A"].hidden = True
    ws.column_dimensions["D"].hidden = True
    ws.sheet_state = "hidden"


def build_tracker(ws, entries, groups, asof, last_row, basis_default="TRI"):
    ws["C2"] = "CA Equity Markets Tracker"
    ws["C2"].font = Font(bold=True, size=18, color=NAVY)
    ws["C3"] = "Index performance across Indian and global markets"
    ws["C3"].font = Font(italic=True, size=10, color=GREY)

    ws["B5"] = "Analysis Date"
    ws["C5"] = asof
    ws["B6"] = "Return Basis"
    ws["C6"] = basis_default
    for c in ("B5", "B6"):
        ws[c].font = Font(bold=True, size=10)
    for c in ("C5", "C6"):
        ws[c].fill = PatternFill("solid", fgColor=AMBER)
        ws[c].border = BOX
        ws[c].font = Font(bold=True)
        ws[c].alignment = Alignment(horizontal="center")
    ws["C5"].number_format = "dd-mm-yyyy"

    dv = DataValidation(type="list", formula1='"TRI,PRI"', allow_blank=False)
    dv.error = "Choose TRI (total return, dividends reinvested) or PRI (price return)."
    ws.add_data_validation(dv)
    dv.add(ws["C6"])

    ws["E5"] = ('TRI = total return, dividends reinvested. PRI = price only. '
                'Switching C6 reprices every row on this sheet and on Peaks & Lows. '
                'N/A means that basis is not published for that index - see Coverage.')
    ws["E5"].font = Font(italic=True, size=9, color=GREY)
    ws["E5"].alignment = Alignment(vertical="top", wrap_text=True)
    ws.merge_cells("E5:N6")

    ws["B8"] = "Index Name"
    ws["B8"].font = hdr_font()
    ws["B8"].fill = PatternFill("solid", fgColor=NAVY)
    ws.column_dimensions["B"].width = 34
    for i, (name, _, _) in enumerate(PERIODS):
        col = 3 + i
        letter = get_column_letter(col)
        ws.cell(row=7, column=col, value=f"='Indices Return'!{get_column_letter(5 + i)}$5")
        ws.cell(row=7, column=col).number_format = "dd-mmm-yy"
        ws.cell(row=7, column=col).font = Font(size=8, color=GREY)
        h = ws.cell(row=8, column=col, value=name)
        h.font = hdr_font()
        h.fill = PatternFill("solid", fgColor=NAVY)
        h.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[letter].width = 10
    for off, title in enumerate(("% off Peak", "Peak Date")):
        col = 16 + off
        h = ws.cell(row=8, column=col, value=title)
        h.font = hdr_font()
        h.fill = PatternFill("solid", fgColor="2E5C8A")
        h.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = 11
    ws.row_dimensions[8].height = 28

    r = 9
    first_data, last_data = None, None
    rank_bands, band_start = [], None
    for group in groups:
        if group in EXCLUDE_FROM_RANK and band_start is not None:
            rank_bands.append((band_start, r - 1))
            band_start = None
        g = ws.cell(row=r, column=2, value=group)
        g.font = Font(bold=True, color=NAVY)
        for col in range(2, 18):
            ws.cell(row=r, column=col).fill = PatternFill("solid", fgColor=PALE)
            ws.cell(row=r, column=col).border = BOX
        r += 1
        for e in entries:
            if e["group"] != group:
                continue
            ws.cell(row=r, column=2, value=e["label"])
            for i in range(len(PERIODS)):
                c = ws.cell(row=r, column=3 + i,
                            value=f"='Indices Return'!{get_column_letter(5 + i)}{e['ir_row']}")
                c.number_format = "0.00%"
                c.border = BOX
            ws.cell(row=r, column=16,
                    value=f"='Peaks & Lows'!H{e['pk_row']}").number_format = "0.0%"
            ws.cell(row=r, column=17,
                    value=f"='Peaks & Lows'!G{e['pk_row']}").number_format = "dd-mm-yy"
            ws.cell(row=r, column=2).border = BOX
            first_data = first_data or r
            last_data = r
            if group not in EXCLUDE_FROM_RANK and band_start is None:
                band_start = r
            r += 1

    if band_start is not None:
        rank_bands.append((band_start, last_data))
    ws.cell(row=r + 1, column=2, value="Data updated as of")
    ws.cell(row=r + 1, column=2).font = Font(bold=True, size=9)
    ws.cell(row=r + 1, column=3,
            value=f"=MAX(NAV!$B${NAV_FIRST_ROW}:$B${last_row})").number_format = "dd-mm-yyyy"
    ws.cell(row=r + 2, column=2,
            value=("Analysis Date must fall on or before the Data Updated date above, "
                   "and on or after 01-01-2001."))
    ws.cell(row=r + 2, column=2).font = Font(italic=True, size=9, color=GREY)

    # Colouring follows v1: top decile green, bottom decile red, per column,
    # nothing in between. A three-colour scale across every row would put
    # India VIX's weekly swings in the same distribution as an equity index,
    # so the volatility block is excluded from the ranked range.
    green = DifferentialStyle(fill=PatternFill(bgColor="C6EFCE"), font=Font(color="006100"))
    red = DifferentialStyle(fill=PatternFill(bgColor="FFC7CE"), font=Font(color="9C0006"))
    for i in range(len(PERIODS)):
        letter = get_column_letter(3 + i)
        sqref = " ".join(f"{letter}{a}:{letter}{b}" for a, b in rank_bands)
        ws.conditional_formatting.add(sqref, Rule(type="top10", rank=10,
                                                  percent=True, dxf=green))
        ws.conditional_formatting.add(sqref, Rule(type="top10", rank=10, percent=True,
                                                  bottom=True, dxf=red))
    ws.conditional_formatting.add(
        f"P{first_data}:P{last_data}",
        ColorScaleRule(start_type="num", start_value=-0.3, start_color="F8696B",
                       mid_type="num", mid_value=-0.1, mid_color="FFEB84",
                       end_type="num", end_value=0, end_color="63BE7B"))

    lg = r + 4
    ws.cell(row=lg, column=2, value="Colour key").font = Font(bold=True, size=9)
    ws.cell(row=lg, column=3, value="Top 10%").fill = PatternFill("solid", fgColor="C6EFCE")
    ws.cell(row=lg, column=3).font = Font(size=9, color="006100")
    ws.cell(row=lg, column=4, value="Bottom 10%").fill = PatternFill("solid", fgColor="FFC7CE")
    ws.cell(row=lg, column=4).font = Font(size=9, color="9C0006")
    ws.cell(row=lg + 1, column=2,
            value="Ranked within each column across all index rows. Volatility is excluded.")
    ws.cell(row=lg + 1, column=2).font = Font(italic=True, size=8, color=GREY)
    ws.sheet_view.showGridLines = False


def build_peaks(ws, entries, groups, last_row):
    rng = f"NAV!$C:${NAV_LAST_COL}"
    ws["B2"] = "Peaks & Lows"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Peak = highest level in the window and the first date it was reached. "
                "Bottom = lowest level after that peak. Basis follows Tracker!C6.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)

    ws["B5"] = "Analysis Date"
    ws["C5"] = "=Tracker!$C$5"
    ws["C5"].number_format = "dd-mm-yyyy"
    ws["B6"] = "Lookback (yrs, 0 = all-time)"
    ws["C6"] = 0
    ws["C6"].fill = PatternFill("solid", fgColor=AMBER)
    ws["C6"].border = BOX
    for c in ("B5", "B6"):
        ws[c].font = Font(bold=True, size=10)
    ws["E5"] = "as-of row"
    ws["F5"] = f'=IFERROR(MATCH($C$5,NAV!$B${NAV_FIRST_ROW}:$B${last_row},0)+{NAV_FIRST_ROW - 1},"")'
    ws["E6"] = "window start row"
    ws["F6"] = f"=IF($C$6<=0,{NAV_FIRST_ROW},MAX({NAV_FIRST_ROW},$F$5-ROUND($C$6*365.25,0)))"
    for c in ("E5", "E6"):
        ws[c].font = Font(size=9, color=GREY)

    heads = [("B", "navcol", 7), ("C", "Index Name", 34), ("D", "Level", 12),
             ("E", "pk row", 7), ("F", "Previous Peak", 14), ("G", "Peak Date", 12),
             ("H", "% off Peak", 11), ("I", "bt row", 7), ("J", "Previous Bottom", 15),
             ("K", "Bottom Date", 12), ("L", "% up from Bottom", 15),
             ("M", "Drawdown Pk-Bt", 14), ("N", "Days since Peak", 13)]
    for letter, title, width in heads:
        c = ws[f"{letter}9"]
        c.value = title
        c.font = hdr_font()
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        c.border = BOX
        ws.column_dimensions[letter].width = width
    ws.row_dimensions[9].height = 28

    r = 10
    first_data = None
    for group in groups:
        ws.cell(row=r, column=2, value=group).font = Font(bold=True, color=NAVY)
        for letter, _, _ in heads:
            ws[f"{letter}{r}"].fill = PatternFill("solid", fgColor=PALE)
            ws[f"{letter}{r}"].border = BOX
        r += 1
        for e in entries:
            if e["group"] != group:
                continue
            e["pk_row"] = r
            col = f"INDEX({rng},0,$B{r}+'Indices Return'!$D{e['ir_row']})"
            win = f"INDEX({col},$F$6):INDEX({col},$F$5)"
            post = f"INDEX({col},$E{r}):INDEX({col},$F$5)"
            ws.cell(row=r, column=2, value=e["pri_navcol"])
            ws.cell(row=r, column=3, value=e["label"])
            # Guard on the as-of value, not on the peak row: a series that
            # stops before the Analysis Date still has a peak, and INDEX()
            # into the gap returns 0, which would read as -100% off peak.
            ws[f"D{r}"] = f'=IFERROR(IF(INDEX({col},$F$5)=0,"",INDEX({col},$F$5)),"")'
            ws[f"E{r}"] = f'=IFERROR(IF($D{r}="","",MATCH(MAX({win}),{win},0)+$F$6-1),"")'
            ws[f"F{r}"] = f'=IFERROR(INDEX({col},$E{r}),"")'
            ws[f"G{r}"] = f'=IFERROR(INDEX(NAV!$B:$B,$E{r}),"")'
            ws[f"H{r}"] = f'=IFERROR($D{r}/$F{r}-1,"")'
            ws[f"I{r}"] = f'=IFERROR(MATCH(MIN({post}),{post},0)+$E{r}-1,"")'
            ws[f"J{r}"] = f'=IFERROR(INDEX({col},$I{r}),"")'
            ws[f"K{r}"] = f'=IFERROR(INDEX(NAV!$B:$B,$I{r}),"")'
            ws[f"L{r}"] = f'=IFERROR($D{r}/$J{r}-1,"")'
            ws[f"M{r}"] = f'=IFERROR($J{r}/$F{r}-1,"")'
            ws[f"N{r}"] = f'=IFERROR($C$5-$G{r},"")'
            for letter in ("D", "F", "J"):
                ws[f"{letter}{r}"].number_format = "#,##0.00"
            for letter in ("G", "K"):
                ws[f"{letter}{r}"].number_format = "dd-mm-yyyy"
            for letter in ("H", "L", "M"):
                ws[f"{letter}{r}"].number_format = "0.0%"
            ws[f"N{r}"].number_format = "#,##0"
            for letter, _, _ in heads:
                ws[f"{letter}{r}"].border = BOX
            first_data = first_data or r
            r += 1

    last = r - 1
    ws.conditional_formatting.add(
        f"H{first_data}:H{last}",
        ColorScaleRule(start_type="num", start_value=-0.3, start_color="F8696B",
                       mid_type="num", mid_value=-0.1, mid_color="FFEB84",
                       end_type="num", end_value=0, end_color="63BE7B"))
    ws.column_dimensions["B"].hidden = True
    ws.column_dimensions["E"].hidden = True
    ws.column_dimensions["I"].hidden = True


def build_coverage(ws, entries, grid):
    ws["B2"] = "Coverage & basis"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Every line states what it is measured on. Where a basis is not "
                "published by the index provider, the Tracker shows N/A rather than "
                "substituting the other basis.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)

    cols = [("B", "Index", 32), ("C", "Group", 24), ("N", "Basis", 9), ("D", "PRI source", 12),
            ("E", "PRI symbol", 22), ("F", "PRI from", 11), ("G", "PRI to", 11),
            ("H", "TRI source", 12), ("I", "TRI symbol", 22), ("J", "TRI from", 11),
            ("K", "TRI to", 11), ("L", "TRI basis", 11), ("M", "Note", 70)]
    for letter, title, width in cols:
        c = ws[f"{letter}5"]
        c.value = title
        c.font = hdr_font()
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[letter].width = width

    r = 6
    for e in entries:
        pri = sorted(grid[(e["label"], "pri")])
        tri = sorted(grid[(e["label"], "tri")])
        ws[f"B{r}"] = e["label"]
        ws[f"C{r}"] = e["group"]
        ws[f"N{r}"] = "PRI+TRI" if e["dual"] else "single"
        ws[f"D{r}"] = e["pri_source"] or "-"
        ws[f"E{r}"] = e["pri_symbol"] or "-"
        ws[f"F{r}"] = pri[0] if pri else "none"
        ws[f"G{r}"] = pri[-1] if pri else "none"
        ws[f"H{r}"] = e["tri_source"] or "-"
        ws[f"I{r}"] = e["tri_symbol"] or "-"
        ws[f"J{r}"] = tri[0] if tri else "none"
        ws[f"K{r}"] = tri[-1] if tri else "none"
        ws[f"L{r}"] = e["tri_basis"]
        ws[f"M{r}"] = e["notes"]
        for letter in ("F", "G", "J", "K"):
            ws[f"{letter}{r}"].number_format = "dd-mm-yyyy"
        if e["tri_basis"] in ("etf_proxy", "probe"):
            for letter, _, _ in cols:
                ws[f"{letter}{r}"].fill = PatternFill("solid", fgColor=AMBER)
        ws[f"M{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        for letter, _, _ in cols:
            ws[f"{letter}{r}"].border = BOX
        r += 1
    ws.auto_filter.ref = f"B5:M{r - 1}"


def build_calendar_years(ws, entries, groups, last_row, first_year, last_year):
    """Discrete calendar-year returns. Formula-driven, so it follows the
    Tracker's basis toggle like everything else. The current year's column
    is capped at the Analysis Date, so it reads as YTD rather than breaking
    on a 31-December that has not happened yet."""
    ws["B2"] = "Calendar year returns"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Discrete year-on-year returns, 31-Dec to 31-Dec. The right-hand "
                "column runs to the Analysis Date. Basis follows Tracker!C6.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)
    ws["B5"] = "Analysis Date"
    ws["C5"] = "=Tracker!$C$5"
    ws["C5"].number_format = "dd-mm-yyyy"
    ws["B5"].font = Font(bold=True, size=10)

    ws["B7"] = "Index Name"
    ws.column_dimensions["B"].width = 34
    years = list(range(first_year - 1, last_year + 1))
    for i, y in enumerate(years):
        col = 3 + i
        letter = get_column_letter(col)
        ws.cell(row=6, column=col, value=y)
        ws.cell(row=6, column=col).font = Font(size=8, color=GREY)
        ws.cell(row=7, column=col, value=(
            f'=IFERROR(MIN(MATCH(DATE({letter}$6,12,31),NAV!$B${NAV_FIRST_ROW}:'
            f'$B${last_row},1)+{NAV_FIRST_ROW - 1},\'Indices Return\'!$D$7),"")'))
        h = ws.cell(row=8, column=col, value=(f"CY{y}" if y != last_year else f"CY{y} (YTD)"))
        h.font = hdr_font()
        h.fill = PatternFill("solid", fgColor=NAVY)
        h.alignment = Alignment(horizontal="center")
        ws.column_dimensions[letter].width = 10
        if i == 0:
            ws.column_dimensions[letter].hidden = True
    b = ws["B8"]
    b.value = "Index Name"
    b.font = hdr_font()
    b.fill = PatternFill("solid", fgColor=NAVY)

    rng = f"NAV!$C:${NAV_LAST_COL}"
    r = 9
    first_data = None
    bands, band_start = [], None
    for group in groups:
        if group in EXCLUDE_FROM_RANK and band_start is not None:
            bands.append((band_start, r - 1))
            band_start = None
        ws.cell(row=r, column=2, value=group).font = Font(bold=True, color=NAVY)
        for i in range(len(years)):
            ws.cell(row=r, column=3 + i).fill = PatternFill("solid", fgColor=PALE)
        ws.cell(row=r, column=2).fill = PatternFill("solid", fgColor=PALE)
        r += 1
        for e in entries:
            if e["group"] != group:
                continue
            ws.cell(row=r, column=2, value=e["label"]).border = BOX
            col_ref = (f"INDEX({rng},0,'Indices Return'!$B{e['ir_row']}"
                       f"+'Indices Return'!$D{e['ir_row']})")
            for i in range(1, len(years)):
                letter, prev = get_column_letter(3 + i), get_column_letter(2 + i)
                now = f"INDEX({col_ref},{letter}$7)"
                before = f"INDEX({col_ref},{prev}$7)"
                c = ws.cell(row=r, column=3 + i, value=(
                    f'=IFERROR(IF(OR({letter}$7="",{prev}$7="",{now}=0,{before}=0),"",'
                    f'{now}/{before}-1),"")'))
                c.number_format = "0.0%"
                c.border = BOX
            first_data = first_data or r
            if group not in EXCLUDE_FROM_RANK and band_start is None:
                band_start = r
            r += 1
    if band_start is not None:
        bands.append((band_start, r - 1))

    green = DifferentialStyle(fill=PatternFill(bgColor="C6EFCE"), font=Font(color="006100"))
    red = DifferentialStyle(fill=PatternFill(bgColor="FFC7CE"), font=Font(color="9C0006"))
    for i in range(1, len(years)):
        letter = get_column_letter(3 + i)
        sqref = " ".join(f"{letter}{a}:{letter}{b}" for a, b in bands)
        ws.conditional_formatting.add(sqref, Rule(type="top10", rank=10, percent=True, dxf=green))
        ws.conditional_formatting.add(sqref, Rule(type="top10", rank=10, percent=True,
                                                  bottom=True, dxf=red))
    ws.sheet_view.showGridLines = False


def build_risk(ws, entries, grid, end):
    """Volatility and drawdown, computed here rather than in Excel.

    Sampled weekly on Fridays. The NAV grid is forward-filled across
    weekends and holidays, so a daily standard deviation off it would be
    diluted by roughly 30% of zero-return rows and understate volatility
    by about a sixth. Weekly sampling sidesteps that entirely.

    These are static values as at the data date, not the Analysis Date -
    they do not follow the date picker, and the header says so.
    """
    import statistics

    ws["B2"] = "Risk"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = (f"Annualised volatility and peak-to-trough drawdown, weekly sampled, "
                f"as at {end:%d-%m-%Y}. Computed at build time - these do not move "
                f"with the Analysis Date or the basis toggle.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)

    cols = [("B", "Index Name", 34), ("C", "Basis used", 11),
            ("D", "Vol 1Y", 10), ("E", "Vol 3Y", 10), ("F", "Vol 5Y", 10),
            ("G", "Max DD 1Y", 11), ("H", "Max DD 3Y", 11), ("I", "Max DD 5Y", 11),
            ("J", "Max DD since inception", 15), ("K", "Worst DD date", 13)]
    for letter, title, width in cols:
        c = ws[f"{letter}5"]
        c.value = title
        c.font = hdr_font()
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[letter].width = width
    ws.row_dimensions[5].height = 28

    def weekly(series_map):
        pts = sorted(series_map.items())
        return [(d, v) for d, v in pts if d.weekday() == 4]

    def vol(pts, years):
        cutoff = end - timedelta(days=int(365.25 * years))
        w = [v for d, v in pts if d >= cutoff]
        if len(w) < 30:
            return None
        rets = [w[i] / w[i - 1] - 1 for i in range(1, len(w)) if w[i - 1]]
        if len(rets) < 20:
            return None
        return statistics.stdev(rets) * (52 ** 0.5)

    def maxdd(pts, years=None):
        if years:
            cutoff = end - timedelta(days=int(365.25 * years))
            w = [(d, v) for d, v in pts if d >= cutoff]
        else:
            w = pts
        if len(w) < 10:
            return None, None
        peak, worst, worst_d = w[0][1], 0.0, None
        for d, v in w:
            peak = max(peak, v)
            if peak:
                dd = v / peak - 1
                if dd < worst:
                    worst, worst_d = dd, d
        return worst, worst_d

    r = 6
    for e in entries:
        tri = grid[(e["label"], "tri")]
        fresh = tri and (end - max(tri)).days <= MAX_FFILL_DAYS
        basis = "TRI" if fresh else "PRI"
        pts = weekly(grid[(e["label"], basis.lower())])
        if not pts:
            continue
        dd_all, dd_date = maxdd(pts)
        vals = [e["label"], basis, vol(pts, 1), vol(pts, 3), vol(pts, 5),
                maxdd(pts, 1)[0], maxdd(pts, 3)[0], maxdd(pts, 5)[0], dd_all, dd_date]
        for i, v in enumerate(vals):
            c = ws.cell(row=r, column=2 + i, value=v)
            c.border = BOX
            if 2 <= i <= 8:
                c.number_format = "0.0%"
            if i == 9:
                c.number_format = "dd-mm-yyyy"
        r += 1
    ws.auto_filter.ref = f"B5:K{r - 1}"
    ws.sheet_view.showGridLines = False


def build_movers(ws, entries, last_row):
    """Best and worst performers over a chosen period, live off Indices Return."""
    ws["B2"] = "Top & bottom movers"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Ranked over the period chosen below, on the Analysis Date and basis "
                "set on the Tracker. Currencies, commodities and volatility are excluded.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)

    ws["B5"] = "Period"
    ws["B5"].font = Font(bold=True, size=10)
    ws["C5"] = "1 Year"
    ws["C5"].fill = PatternFill("solid", fgColor=AMBER)
    ws["C5"].border = BOX
    ws["C5"].font = Font(bold=True)
    dv = DataValidation(type="list",
                        formula1='"' + ",".join(p[0] for p in PERIODS) + '"',
                        allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(ws["C5"])
    ws["E5"] = "col"
    ws["F5"] = '=MATCH($C$5,{' + ";".join(f'"{p[0]}"' for p in PERIODS) + '},0)'
    ws["E5"].font = Font(size=9, color=GREY)

    pool = [e for e in entries if e["group"] not in EXCLUDE_FROM_RANK
            and e["group"] != "Currency and Gold"]
    scratch_top = 40
    for i, e in enumerate(pool):
        rr = scratch_top + i
        ws.cell(row=rr, column=2, value=e["label"])
        ws.cell(row=rr, column=3, value=(
            f"=IFERROR(INDEX('Indices Return'!$E{e['ir_row']}:$P{e['ir_row']},$F$5)"
            f"+ROW()/10000000000,\"\")"))
    scratch_bot = scratch_top + len(pool) - 1
    pool_rng = f"$C${scratch_top}:$C${scratch_bot}"
    name_rng = f"$B${scratch_top}:$B${scratch_bot}"

    for off, (title, fn, fill) in enumerate(
            [("Top 10", "LARGE", "C6EFCE"), ("Bottom 10", "SMALL", "FFC7CE")]):
        base = 3 + off * 4
        h = ws.cell(row=7, column=base, value=title)
        h.font = hdr_font()
        h.fill = PatternFill("solid", fgColor=NAVY)
        ws.cell(row=7, column=base + 1, value="Return").font = hdr_font()
        ws.cell(row=7, column=base + 1).fill = PatternFill("solid", fgColor=NAVY)
        ws.column_dimensions[get_column_letter(base)].width = 32
        ws.column_dimensions[get_column_letter(base + 1)].width = 11
        for k in range(1, 11):
            rr = 7 + k
            pick = f"{fn}({pool_rng},{k})"
            ws.cell(row=rr, column=base, value=(
                f'=IFERROR(INDEX({name_rng},MATCH({pick},{pool_rng},0)),"")')).border = BOX
            c = ws.cell(row=rr, column=base + 1, value=(
                f'=IFERROR(ROUND({pick},8),"")'))
            c.number_format = "0.00%"
            c.border = BOX
            c.fill = PatternFill("solid", fgColor=fill)
    for rr in range(scratch_top - 1, scratch_bot + 2):
        ws.row_dimensions[rr].hidden = True
    ws.column_dimensions["E"].hidden = True
    ws.column_dimensions["F"].hidden = True
    ws.sheet_view.showGridLines = False


# --------------------------------------------------------------- orchestrate

SEED_MAP = {
    "C": ("Nifty 50", "tri"), "D": ("Nifty 50", "pri"), "E": ("Sensex", "pri"),
    "F": ("Nifty Next 50", "tri"), "G": ("Nifty Next 50", "pri"),
    "H": ("Nifty 100", "tri"), "I": ("Nifty 100", "pri"),
    "J": ("Nifty Midcap 150", "pri"), "K": ("Nifty Large Midcap 250", "pri"),
    "L": ("Nifty Smallcap 250", "pri"), "M": ("Nifty50 Equal Weight", "pri"),
    "N": ("Nifty100 Equal Weight", "pri"), "O": ("Nifty 500", "tri"),
    "P": ("Nifty 200", "tri"), "Q": ("Nifty 500", "pri"),
    "R": ("Nifty 200 Value 30", "tri"), "S": ("Nifty 200 Momentum 30", "tri"),
    "T": ("Nifty 200 Quality 30", "tri"), "U": ("Nifty 100 Low Volatility 30", "pri"),
    "V": ("Nifty 200 Momentum 30", "pri"), "W": ("Nifty 100 Quality 30", "pri"),
    "X": ("Nifty Alpha 50", "pri"), "Y": ("Nifty Alpha Low Volatility 30", "pri"),
    "Z": ("Nifty India Defence", "tri"), "AA": ("Nifty PSU Bank", "tri"),
    "AB": ("Nifty PSE", "tri"), "AC": ("Nifty Realty", "tri"),
    "AD": ("Nifty Auto", "tri"), "AE": ("Nifty India Manufacturing", "tri"),
    "AF": ("Nifty Infrastructure", "tri"), "AG": ("Nifty Healthcare", "tri"),
    "AH": ("Nifty Metal", "tri"), "AI": ("BSE Consumer Discretionary", "pri"),
    "AJ": ("Nifty Financial Services", "tri"), "AK": ("Nifty Commodities", "tri"),
    "AL": ("Nifty Bank", "tri"), "AM": ("BSE Utilities", "pri"),
    "AN": ("Nifty Private Bank", "tri"), "AO": ("Nifty100 ESG", "tri"),
    "AP": ("Nifty FMCG", "tri"), "AQ": ("Nifty Oil & Gas", "tri"),
    "AR": ("Nifty Energy", "tri"), "AS": ("Nifty IT", "tri"),
    "AT": ("S&P 500 (US)", "pri"), "AU": ("Nasdaq 100 (US)", "pri"),
    "AV": ("Nikkei 225 (Japan)", "pri"), "AW": ("DAX (Germany)", "pri"),
    "AX": ("CAC 40 (France)", "pri"), "AY": ("FTSE 100 (UK)", "pri"),
    "AZ": ("Hang Seng (Hong Kong)", "pri"), "BA": ("USD/INR", "pri"),
    "BB": ("Gold (USD)", "pri"), "BC": ("Silver (USD)", "pri"),
    "BD": ("CSI 300 (China)", "pri"), "BE": ("BSE 500", "pri"),
    "BF": ("Nifty MidSmall 400", "pri"),
}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", default="indices_config_v2.csv")
    ap.add_argument("--history-dir", default="history")
    ap.add_argument("--seed-from", help="v1 workbook to pull series from instead of the cache")
    ap.add_argument("--output", required=True)
    args = ap.parse_args()

    config = load_config(args.config)
    entries, groups = [], []
    for i, row in enumerate(config, start=1):
        if row["group"] not in groups:
            groups.append(row["group"])
        entries.append({
            "label": row["label"], "group": row["group"],
            "pri_source": row["pri_source"], "pri_symbol": row["pri_symbol"],
            "tri_source": row["tri_source"], "tri_symbol": row["tri_symbol"],
            "tri_basis": row["tri_basis"], "notes": row.get("notes", ""),
            "dual": row.get("basis_mode", "dual").strip().lower() == "dual",
            "pri_col": 3 + 2 * (i - 1), "tri_col": 4 + 2 * (i - 1),
            "pri_navcol": 1 + 2 * (i - 1),   # relative to NAV!C
            "ir_row": IR_FIRST_ROW + i - 1,
        })

    raw = {}
    if args.seed_from:
        print(f"Seeding series from {args.seed_from} ...")
        seeded = seed_from_v1(args.seed_from, SEED_MAP)
        for key, pts in seeded.items():
            raw[key] = pts
    for e in entries:
        for basis in ("pri", "tri"):
            key = (e["label"], basis)
            if key not in raw:
                raw[key] = load_cached(args.history_dir, e["label"], basis)

    all_dates = [d for pts in raw.values() for d, _ in pts]
    if not all_dates:
        raise SystemExit("No data found. Run refresh_history_v2.py, or pass --seed-from.")
    start, end = min(all_dates), max(all_dates)
    print(f"Date grid: {start} -> {end} ({(end - start).days + 1} days)")

    grid = {k: fill_forward(v, start, end) for k, v in raw.items()}
    have = sum(1 for v in grid.values() if v)
    print(f"Series populated: {have} of {len(grid)} "
          f"({sum(1 for e in entries for b in ('pri','tri') if grid[(e['label'],b)])} cols)")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws_tracker = wb.create_sheet("Tracker")
    ws_peaks = wb.create_sheet("Peaks & Lows")
    ws_cal = wb.create_sheet("Calendar Years")
    ws_risk = wb.create_sheet("Risk")
    ws_mov = wb.create_sheet("Movers")
    ws_cov = wb.create_sheet("Coverage")
    ws_nav = wb.create_sheet("NAV")
    ws_ir = wb.create_sheet("Indices Return")

    last_row = build_nav(ws_nav, entries, grid, start, end)
    build_indices_return(ws_ir, entries, last_row)
    build_peaks(ws_peaks, entries, groups, last_row)   # sets e["pk_row"]
    n_tri = sum(1 for e in entries if grid[(e['label'], 'tri')])
    n_pri = sum(1 for e in entries if grid[(e['label'], 'pri')])
    default = 'TRI' if n_tri >= n_pri else 'PRI'
    print(f"Default basis: {default} ({n_tri} TRI series, {n_pri} PRI series populated)")
    build_tracker(ws_tracker, entries, groups,
                  datetime(end.year, end.month, end.day), last_row, default)
    build_calendar_years(ws_cal, entries, groups, last_row,
                         max(start.year + 1, end.year - 10), end.year)
    build_risk(ws_risk, entries, grid, end)
    build_movers(ws_mov, entries, last_row)
    build_coverage(ws_cov, entries, grid)

    wb.calculation.fullCalcOnLoad = True
    wb.save(args.output)
    print(f"NAV rows {NAV_FIRST_ROW}-{last_row}, {len(entries)} indices x 2 bases")
    print(f"Wrote {args.output}")


if __name__ == "__main__":
    main()