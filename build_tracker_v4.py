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
from bisect import bisect_right
from datetime import date, datetime, timedelta

import openpyxl
import openpyxl.worksheet.properties
from openpyxl.formatting.rule import ColorScaleRule, Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# --------------------------------------------------------------- constants

NAV_FIRST_ROW = 15          # data starts here; rows 1-14 are headers
NAV_MAX_ROW = 20000         # bound for the MATCH ranges
NAV_LAST_COL = "FZ"         # bound for the INDEX ranges (182 cols = 90 indices)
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

# --------------------------------------------------------------- cleaning
# Applied at build time to a COPY of the series. The history/ cache is never
# altered, so a cleaning rule can be tightened or removed and the workbook
# rebuilt without refetching anything.

def drop_swapped_rows(tri, pri):
    """Remove TRI rows whose date had day and month swapped.

    Seen in migrated Bloomberg-era history: the row dated 3 September carried
    the exact value of 9 March, so Sat 03-Sep-2016 read 23,667.91 between a
    Friday at 30,094 and a Monday at 25,218 (which was in fact 5 May).

    A TRI row is dropped only when ALL THREE hold:
      1. it is a copy (equal to within 0.001%, i.e. source rounding) of the row on
         the date you get by swapping day and month - the signature of a mis-dated row;
      2. it sits more than 2% from the median of its neighbours;
      3. its TRI/PRI ratio breaks by more than 1% against the ratio on
         neighbouring days. A real row keeps the ratio smooth because the price
         index moved with it; a mis-dated one does not.
    Conditions 2 and 3 are what protect genuine crash days, which also revisit
    old levels (7-May-2010 Nifty Realty is an exact match for 5-Jul-2010 and is
    real). The true value for a dropped date is lost, so the forward-fill
    carries the previous close over it.
    """
    n = len(tri)
    by_date = {d: v for d, v in tri}
    pri_d = sorted(pri)
    pri_dates = [d for d, _ in pri_d]

    def pri_at(d):
        k = bisect_right(pri_dates, d) - 1
        return pri_d[k][1] if k >= 0 else None

    ratios = []
    for d, v in tri:
        pv = pri_at(d)
        ratios.append(v / pv if pv else None)

    drop = []
    for i, (d, v) in enumerate(tri):
        if d.day > 12 or v <= 0 or ratios[i] is None:
            continue
        try:
            swapped = date(d.year, d.day, d.month)
        except ValueError:
            continue
        if swapped == d or swapped not in by_date:
            continue
        if abs(v / by_date[swapped] - 1) > 1e-5:
            continue
        around = [j for j in range(max(0, i - 5), min(n, i + 6)) if j != i]
        vals = sorted(tri[j][1] for j in around)
        rats = sorted(ratios[j] for j in around if ratios[j])
        if not vals or not rats:
            continue
        if (abs(v / vals[len(vals) // 2] - 1) >= 0.02
                and abs(ratios[i] / rats[len(rats) // 2] - 1) >= 0.01):
            drop.append(i)
    gone = set(drop)
    return [p for i, p in enumerate(tri) if i not in gone], [tri[i][0] for i in drop]


def trim_price_spliced_tri(tri, pri, jump=0.03, min_run=20):
    """Cut a TRI series whose early history is really the price index.

    For eight sectoral indices the TRI before 18-Sep-2014 equals the price
    index to the decimal (TRI/PRI = 1.0000), then jumps 14-41% in a single
    day to the true TRI. Anything anchored before the jump (a 10-year return
    from 2024, a calendar year, an all-time peak) mixes two different
    things. Detected as: ratio is exactly 1 for a run, then steps by more
    than `jump` between consecutive common dates. Returns (trimmed, cutoff).
    """
    pm = dict(pri)
    common = [(d, v / pm[d]) for d, v in tri if d in pm and pm[d]]
    if len(common) <= min_run:
        return tri, None
    for i in range(1, len(common)):
        if abs(common[i][1] / common[i - 1][1] - 1) > jump:
            if i >= min_run and sum(abs(r - 1) < 1e-3 for _, r in common[:i]) >= 0.99 * i:
                cutoff = common[i][0]
                return [(d, v) for d, v in tri if d >= cutoff], cutoff
            return tri, None
    return tri, None


def clean_all(raw, entries):
    """Returns {label: [human-readable notes]} for the Coverage sheet."""
    notes = {}
    for e in entries:
        tri, pri = raw.get((e["label"], "tri")), raw.get((e["label"], "pri"))
        if not (e["dual"] and tri and pri):
            continue
        tri, dropped = drop_swapped_rows(sorted(tri), sorted(pri))
        raw[(e["label"], "tri")] = tri
        if dropped:
            notes.setdefault(e["label"], []).append(
                f"{len(dropped)} date-swapped TRI rows removed "
                f"({dropped[0]:%d-%m-%Y} to {dropped[-1]:%d-%m-%Y})")
        trimmed, cutoff = trim_price_spliced_tri(tri, pri)
        if cutoff:
            raw[(e["label"], "tri")] = trimmed
            notes.setdefault(e["label"], []).append(
                f"TRI before {cutoff:%d-%m-%Y} removed: it was the price index spliced "
                f"onto the real TRI")
    return notes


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


# ------------------------------------------------------------ shared look
# Matches the original tracker: navy name cells, grey section bands, medium
# borders around every section. Colours are sampled from the v1 workbook.
HDR_NAME_FILL = "4E95D9"
HDR_PERIOD_FILL = "3B7D23"
SECTION_FILL = "BFBFBF"
NAME_FILL = "163E64"
MED = Side(style="medium", color="000000")
HAIR = Side(style="thin", color="D9D9D9")
NONE = Side()

# Colouring is relative, so it only means something between like-for-like
# peers. Everything below is about keeping a green cell honest.
NO_COLOUR_GROUPS = {"Volatility", "Currency and Gold", "Debt Indices"}
NOT_LIKE_FOR_LIKE = {"DAX (Germany)"}   # total-return series inside a price-index group
NOT_MEANINGFUL = {"India VIX"}          # a level, not an investable index
MIN_PEERS = 4                           # fewer than this and a ranking is noise
# Indian digit grouping (12,34,567.89) for index levels; Excel has no built-in switch for it
INR_FMT = "[>=10000000]##\\,##\\,##\\,##0.00;[>=100000]##\\,##\\,##0.00;##,##0.00"

GREEN = DifferentialStyle(fill=PatternFill(bgColor="C6EFCE"), font=Font(color="006100"))
RED = DifferentialStyle(fill=PatternFill(bgColor="FFC7CE"), font=Font(color="9C0006"))


def display_name(e):
    return e["label"] + ("*" if e["label"] in NOT_LIKE_FOR_LIKE else "")


def blocks(entries, groups):
    return [(g, [e for e in entries if e["group"] == g]) for g in groups]


def is_rankable(e):
    return e["label"] not in NOT_LIKE_FOR_LIKE and e["label"] not in NOT_MEANINGFUL


def band(ws, r, c1, c2, title):
    for c in range(c1, c2 + 1):
        ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=SECTION_FILL)
    t = ws.cell(row=r, column=c1, value=title)
    t.font = Font(bold=True, color="000000")
    t.alignment = Alignment(horizontal="left", indent=1)


def name_cell(ws, r, text, col=2):
    c = ws.cell(row=r, column=col, value=text)
    c.fill = PatternFill("solid", fgColor=NAME_FILL)
    c.font = Font(color="FFFFFF")
    c.alignment = Alignment(horizontal="left", indent=1)
    return c


def outline(ws, r1, r2, c1, c2):
    """Medium frame round a whole section, hairlines between its rows."""
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = Border(
                left=MED if c == c1 else NONE,
                right=MED if c == c2 else NONE,
                top=MED if r == r1 else NONE,
                bottom=MED if r in (r1, r2) else HAIR)


def add_rank_cf(ws, col, r1, r2):
    """Top / bottom ~10% of THIS section's numbers in THIS column (at least
    one each), and nothing at all if fewer than MIN_PEERS numbers exist, so a
    two-index section never shows a meaningless green and red pair. Written as
    a formula so it follows N/As as the date or basis changes."""
    rng = f"{col}${r1}:{col}${r2}"
    first = f"{col}{r1}"
    k = f"MAX(1,ROUND(COUNT({rng})*0.1,0))"
    gate = f"AND(ISNUMBER({first}),COUNT({rng})>={MIN_PEERS},"
    sq = f"{col}{r1}:{col}{r2}"
    ws.conditional_formatting.add(sq, Rule(type="expression", dxf=GREEN,
                                           formula=[f"{gate}{first}>=LARGE({rng},{k}))"]))
    ws.conditional_formatting.add(sq, Rule(type="expression", dxf=RED,
                                           formula=[f"{gate}{first}<=SMALL({rng},{k}))"]))


def legend(ws, r, col=2):
    ws.cell(row=r, column=col, value="Colour key").font = Font(bold=True, size=9)
    g = ws.cell(row=r, column=col + 1, value="Top 10%")
    g.fill = PatternFill("solid", fgColor="C6EFCE")
    g.font = Font(size=9, color="006100")
    g.alignment = Alignment(horizontal="center")
    b = ws.cell(row=r, column=col + 2, value="Bottom 10%")
    b.fill = PatternFill("solid", fgColor="FFC7CE")
    b.font = Font(size=9, color="9C0006")
    b.alignment = Alignment(horizontal="center")
    ws.cell(row=r + 1, column=col, value=(
        "Ranked within each section only, so like is compared with like (at least one "
        "green and one red per section). Sections with fewer than 4 indices, and Debt, "
        "Volatility and Currency & Gold, are not coloured.")).font = Font(italic=True, size=8, color=GREY)
    ws.cell(row=r + 2, column=col, value=(
        "* DAX is a total-return index (no free price series exists), so it is left out of "
        "the ranking. Global indices are in local currency; MSCI EM / World are USD ETFs.")
            ).font = Font(italic=True, size=8, color=GREY)


def build_tracker(ws, entries, groups, asof, last_row, basis_default="TRI"):
    LAST = 17   # column Q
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

    # An out-of-range date does not error, it just turns the whole sheet to N/A,
    # which looks like a broken file. Refuse it, and say so if it gets in anyway.
    in_range = (f"AND(ISNUMBER($C$5),$C$5>=DATE(2001,1,1),"
                f"$C$5<=MAX(NAV!$B${NAV_FIRST_ROW}:$B${last_row}))")
    dv5 = DataValidation(type="custom", formula1=in_range, allow_blank=False)
    dv5.showErrorMessage = True
    dv5.errorTitle = "Analysis Date"
    dv5.error = "Enter a date from 01-01-2001 up to the Data Updated date shown below the table."
    ws.add_data_validation(dv5)
    dv5.add(ws["C5"])
    ws["B7"] = f'=IF({in_range},"","Date outside data range")'
    ws["B7"].font = Font(bold=True, size=9, color="C00000")
    ws["B1"] = ("If this sheet looks empty, click Enable Editing at the top: values are "
                "calculated when the file opens, and Protected View does not calculate.")
    ws["B1"].font = Font(italic=True, size=8, color=GREY)

    ws["E5"] = ('TRI = total return, dividends reinvested. PRI = price only. The switch applies '
                'to Indian indices; global indices, currencies and commodities have one series. '
                'N/A means that basis is not published for that index - see Coverage.')
    ws["E5"].font = Font(italic=True, size=9, color=GREY)
    ws["E5"].alignment = Alignment(vertical="top", wrap_text=True)
    ws.merge_cells("E5:N6")

    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["O"].width = 2
    h = ws["B8"]
    h.value = "Index Name"
    h.font = hdr_font()
    h.fill = PatternFill("solid", fgColor=HDR_NAME_FILL)
    h.alignment = Alignment(horizontal="center")
    for i, (name, _, _) in enumerate(PERIODS):
        col = 3 + i
        letter = get_column_letter(col)
        a = ws.cell(row=7, column=col, value=f"='Indices Return'!{get_column_letter(5 + i)}$5")
        a.number_format = "dd-mmm-yy"
        a.font = Font(size=8, color=GREY)
        a.alignment = Alignment(horizontal="center")
        hc = ws.cell(row=8, column=col, value=name)
        hc.font = hdr_font()
        hc.fill = PatternFill("solid", fgColor=HDR_PERIOD_FILL)
        hc.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[letter].width = 12
    for off, title in enumerate(("% off Peak", "Peak Date")):
        col = 16 + off
        hc = ws.cell(row=8, column=col, value=title)
        hc.font = hdr_font()
        hc.fill = PatternFill("solid", fgColor=NAME_FILL)
        hc.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = 11
    ws.row_dimensions[8].height = 28

    r = 9
    for group, es in blocks(entries, groups):
        r1 = r
        band(ws, r, 2, LAST, group)
        r += 1
        rk_first = rk_last = None
        for e in es:
            name_cell(ws, r, display_name(e))
            for i in range(len(PERIODS)):
                c = ws.cell(row=r, column=3 + i,
                            value=f"='Indices Return'!{get_column_letter(5 + i)}{e['ir_row']}")
                c.number_format = "0.00%"
                c.alignment = Alignment(horizontal="center")
            if e["label"] in NOT_MEANINGFUL:
                for col in (16, 17):
                    x = ws.cell(row=r, column=col, value="n/m")
                    x.alignment = Alignment(horizontal="center")
                    x.font = Font(color=GREY, italic=True)
            else:
                p = ws.cell(row=r, column=16, value=f"='Peaks & Lows'!F{e['pk_row']}")
                p.number_format = "0.0%"
                p.alignment = Alignment(horizontal="center")
                q = ws.cell(row=r, column=17, value=f"='Peaks & Lows'!E{e['pk_row']}")
                q.number_format = "dd-mm-yy"
                q.alignment = Alignment(horizontal="center")
            if is_rankable(e):
                rk_first = rk_first or r
                rk_last = r
            r += 1
        outline(ws, r1, r - 1, 2, LAST)
        if group not in NO_COLOUR_GROUPS and rk_first and rk_last - rk_first + 1 >= MIN_PEERS:
            for col in list(range(3, 15)) + [16]:
                add_rank_cf(ws, get_column_letter(col), rk_first, rk_last)

    ws.cell(row=r + 1, column=2, value="Data updated as of").font = Font(bold=True, size=9)
    d = ws.cell(row=r + 1, column=3, value=f"=MAX(NAV!$B${NAV_FIRST_ROW}:$B${last_row})")
    d.number_format = "dd-mm-yyyy"
    d.alignment = Alignment(horizontal="center")
    ws.cell(row=r + 2, column=2, value=(
        "Analysis Date must fall on or before the Data Updated date above, "
        "and on or after 01-01-2001.")).font = Font(italic=True, size=9, color=GREY)
    legend(ws, r + 4)
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)


def build_peaks(ws, entries, groups, last_row):
    rng = f"NAV!$C:${NAV_LAST_COL}"
    LAST = 11   # column K
    ws["B2"] = "Peaks & Lows"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Peak = highest level in the window, and the first date it was reached. Bottom = "
                "lowest level after that peak. Basis follows Tracker!C6 for Indian indices.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)

    ws["B5"] = "Analysis Date"
    ws["C5"] = "=Tracker!$C$5"
    ws["C5"].number_format = "dd-mm-yyyy"
    ws["B6"] = "Lookback (years, 0 = all-time)"
    ws["C6"] = 0
    for c in ("C5", "C6"):
        ws[c].border = BOX
        ws[c].alignment = Alignment(horizontal="center")
    ws["C6"].fill = PatternFill("solid", fgColor=AMBER)
    ws["C6"].font = Font(bold=True)
    for c in ("B5", "B6"):
        ws[c].font = Font(bold=True, size=10)
    ws["E6"] = ("Use 3 or 5 to read the current cycle; all-time can reach back to 2001 "
                "(Nifty Realty peaks in 2008).")
    ws["E6"].font = Font(italic=True, size=9, color=GREY)

    # helper cells live in hidden columns M:O, away from anything a reader sees
    ws["M5"] = "as-of row"
    ws["N5"] = f'=IFERROR(MATCH($C$5,NAV!$B${NAV_FIRST_ROW}:$B${last_row},0)+{NAV_FIRST_ROW - 1},"")'
    ws["M6"] = "window start row"
    ws["N6"] = f"=IF($C$6<=0,{NAV_FIRST_ROW},MAX({NAV_FIRST_ROW},$N$5-ROUND($C$6*365.25,0)))"
    ws["M8"], ws["N8"], ws["O8"] = "navcol", "pk row", "bt row"

    heads = [("B", "Index Name", 34), ("C", "Level", 12), ("D", "Previous Peak", 14),
             ("E", "Peak Date", 12), ("F", "% off Peak", 11), ("G", "Previous Bottom", 15),
             ("H", "Bottom Date", 12), ("I", "% up from Bottom", 15),
             ("J", "Drawdown Pk-Bt", 14), ("K", "Days since Peak", 13)]
    for letter, title, width in heads:
        c = ws[f"{letter}8"]
        c.value = title
        c.font = hdr_font()
        c.fill = PatternFill("solid", fgColor=HDR_NAME_FILL if letter == "B" else HDR_PERIOD_FILL)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[letter].width = width
    ws.row_dimensions[8].height = 28

    r = 9
    for group, es in blocks(entries, groups):
        r1 = r
        band(ws, r, 2, LAST, group)
        r += 1
        rk_first = rk_last = None
        for e in es:
            e["pk_row"] = r
            name_cell(ws, r, display_name(e))
            if e["label"] in NOT_MEANINGFUL:
                for ci in range(3, LAST + 1):
                    x = ws.cell(row=r, column=ci, value="n/m")
                    x.alignment = Alignment(horizontal="center")
                    x.font = Font(color=GREY, italic=True)
                r += 1
                continue
            col = f"INDEX({rng},0,$M{r}+'Indices Return'!$D{e['ir_row']})"
            win = f"INDEX({col},$N$6):INDEX({col},$N$5)"
            post = f"INDEX({col},$N{r}):INDEX({col},$N$5)"
            ws[f"M{r}"] = e["pri_navcol"]
            ws[f"C{r}"] = f'=IFERROR(IF(INDEX({col},$N$5)=0,"",INDEX({col},$N$5)),"")'
            ws[f"N{r}"] = f'=IFERROR(IF($C{r}="","",MATCH(MAX({win}),{win},0)+$N$6-1),"")'
            ws[f"D{r}"] = f'=IFERROR(INDEX({col},$N{r}),"")'
            ws[f"E{r}"] = f'=IFERROR(INDEX(NAV!$B:$B,$N{r}),"")'
            ws[f"F{r}"] = f'=IFERROR($C{r}/$D{r}-1,"")'
            ws[f"O{r}"] = f'=IFERROR(MATCH(MIN({post}),{post},0)+$N{r}-1,"")'
            # An index at its peak has fallen nowhere yet, so its "previous bottom"
            # would just repeat the peak. Say so instead of showing 0.0% three times.
            at_peak = f"AND(ISNUMBER($C{r}),ISNUMBER($D{r}),$C{r}>=$D{r})"
            ws[f"G{r}"] = f'=IFERROR(IF({at_peak},"at peak",INDEX({col},$O{r})),"")'
            ws[f"H{r}"] = f'=IFERROR(IF({at_peak},"-",INDEX(NAV!$B:$B,$O{r})),"")'
            ws[f"I{r}"] = f'=IFERROR(IF({at_peak},"-",$C{r}/$G{r}-1),"")'
            ws[f"J{r}"] = f'=IFERROR(IF({at_peak},"-",$G{r}/$D{r}-1),"")'
            ws[f"K{r}"] = f'=IFERROR($C$5-$E{r},"")'
            for letter in ("C", "D", "G"):
                ws[f"{letter}{r}"].number_format = INR_FMT
            for letter in ("E", "H"):
                ws[f"{letter}{r}"].number_format = "dd-mm-yyyy"
            for letter in ("F", "I", "J"):
                ws[f"{letter}{r}"].number_format = "0.0%"
            ws[f"K{r}"].number_format = "#,##0"
            for ci in range(3, LAST + 1):
                ws.cell(row=r, column=ci).alignment = Alignment(horizontal="center")
            if is_rankable(e):
                rk_first = rk_first or r
                rk_last = r
            r += 1
        outline(ws, r1, r - 1, 2, LAST)
        if group not in NO_COLOUR_GROUPS and rk_first and rk_last - rk_first + 1 >= MIN_PEERS:
            add_rank_cf(ws, "F", rk_first, rk_last)

    for letter in ("M", "N", "O"):
        ws.column_dimensions[letter].hidden = True
    legend(ws, r + 1)
    ws.sheet_view.showGridLines = False


def build_coverage(ws, entries, grid, notes):
    ws["B2"] = "Coverage & basis"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Every line states what it is measured on. Where a basis is not published by the "
                "index provider, the Tracker shows N/A rather than substituting the other basis.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)

    cols = [("B", "Index", 32), ("C", "Group", 24), ("D", "Basis", 9), ("E", "PRI source", 12),
            ("F", "PRI symbol", 22), ("G", "PRI from", 11), ("H", "PRI to", 11),
            ("I", "TRI source", 12), ("J", "TRI symbol", 22), ("K", "TRI from", 11),
            ("L", "TRI to", 11), ("M", "TRI basis", 11), ("N", "Data cleaning applied", 60),
            ("O", "Note", 70)]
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
        vals = [e["label"], e["group"], "PRI+TRI" if e["dual"] else "single",
                e["pri_source"] or "-", e["pri_symbol"] or "-",
                pri[0] if pri else "none", pri[-1] if pri else "none",
                e["tri_source"] or "-", e["tri_symbol"] or "-",
                tri[0] if tri else "none", tri[-1] if tri else "none",
                e["tri_basis"], "; ".join(notes.get(e["label"], [])), e["notes"]]
        for i, v in enumerate(vals):
            c = ws.cell(row=r, column=2 + i, value=v)
            c.border = BOX
            if i in (5, 6, 9, 10):
                c.number_format = "dd-mm-yyyy"
        for letter in ("N", "O"):
            ws[f"{letter}{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        if e["tri_basis"] in ("etf_proxy", "probe") or notes.get(e["label"]):
            for letter, _, _ in cols:
                ws[f"{letter}{r}"].fill = PatternFill("solid", fgColor=AMBER)
        r += 1
    ws.auto_filter.ref = f"B5:O{r - 1}"


def build_calendar_years(ws, entries, groups, last_row, first_year, last_year):
    """Discrete calendar-year returns. Formula-driven, so it follows the
    Tracker's basis toggle. The current year's column is capped at the
    Analysis Date, so it reads as YTD rather than breaking on a 31-December
    that has not happened yet."""
    ws["B2"] = "Calendar year returns"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Discrete year-on-year returns, 31-Dec to 31-Dec. The right-hand column runs to "
                "the Analysis Date. Basis follows Tracker!C6 for Indian indices.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)
    ws["B5"] = "Analysis Date"
    ws["B5"].font = Font(bold=True, size=10)
    ws["D5"] = "=Tracker!$C$5"           # column C is the hidden base year
    ws["D5"].number_format = "dd-mm-yyyy"
    ws["D5"].border = BOX
    ws["D5"].alignment = Alignment(horizontal="center")

    ws.column_dimensions["B"].width = 34
    years = list(range(first_year - 1, last_year + 1))
    LAST = 2 + len(years)
    for i, y in enumerate(years):
        col = 3 + i
        letter = get_column_letter(col)
        ws.cell(row=6, column=col, value=y)
        ws.cell(row=7, column=col, value=(
            f'=IFERROR(MIN(MATCH(DATE({letter}$6,12,31),NAV!$B${NAV_FIRST_ROW}:'
            f'$B${last_row},1)+{NAV_FIRST_ROW - 1},\'Indices Return\'!$D$7),"")'))
        h = ws.cell(row=8, column=col, value=(f"CY{y}" if y != last_year else f"CY{y} (YTD)"))
        h.font = hdr_font()
        h.fill = PatternFill("solid", fgColor=HDR_PERIOD_FILL)
        h.alignment = Alignment(horizontal="center")
        ws.column_dimensions[letter].width = 14 if y == last_year else 11
    ws.column_dimensions["C"].hidden = True      # base year, denominator only
    ws.row_dimensions[6].hidden = True           # helper rows: year and NAV row
    ws.row_dimensions[7].hidden = True
    b = ws["B8"]
    b.value = "Index Name"
    b.font = hdr_font()
    b.fill = PatternFill("solid", fgColor=HDR_NAME_FILL)
    b.alignment = Alignment(horizontal="center")

    rng = f"NAV!$C:${NAV_LAST_COL}"
    r = 9
    for group, es in blocks(entries, groups):
        r1 = r
        band(ws, r, 2, LAST, group)
        r += 1
        rk_first = rk_last = None
        for e in es:
            name_cell(ws, r, display_name(e))
            col_ref = (f"INDEX({rng},0,'Indices Return'!$B{e['ir_row']}"
                       f"+'Indices Return'!$D{e['ir_row']})")
            for i in range(1, len(years)):
                letter, prev = get_column_letter(3 + i), get_column_letter(2 + i)
                if e["label"] in NOT_MEANINGFUL:
                    c = ws.cell(row=r, column=3 + i, value="n/m")
                    c.font = Font(color=GREY, italic=True)
                else:
                    now = f"INDEX({col_ref},{letter}$7)"
                    before = f"INDEX({col_ref},{prev}$7)"
                    c = ws.cell(row=r, column=3 + i, value=(
                        f'=IFERROR(IF(OR({letter}$7="",{prev}$7="",{now}=0,{before}=0),"",'
                        f'{now}/{before}-1),"")'))
                    c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="center")
            if is_rankable(e):
                rk_first = rk_first or r
                rk_last = r
            r += 1
        outline(ws, r1, r - 1, 2, LAST)
        if group not in NO_COLOUR_GROUPS and rk_first and rk_last - rk_first + 1 >= MIN_PEERS:
            for i in range(1, len(years)):
                add_rank_cf(ws, get_column_letter(3 + i), rk_first, rk_last)
    legend(ws, r + 1)
    ws.sheet_view.showGridLines = False


def build_risk(ws, wc, entries, grid, start, end, last_row):
    """Volatility and drawdown that follow the Analysis Date (Tracker!C5).

    Both need things a plain formula cannot do without array formulas (a
    running peak, a standard deviation of a moving window), so the work is
    split in two on the hidden 'Risk calc' sheet:

      * static tables that do not depend on the date: weekly returns and the
        since-inception drawdown, one column per index (stored as integers in
        1e-5 units, which compresses well and is far finer than the metrics
        need);
      * three window blocks (1Y, 3Y, 5Y) laid out RELATIVE to the as-of week,
        so row k is always 'the week k-th from the end of the window'. Each
        cell is an ordinary formula: level, running peak, drawdown.

    Sampled weekly on Fridays, as before, because the NAV grid is
    forward-filled across weekends and holidays and a daily standard
    deviation off it would be diluted. One basis for every row (price
    return), because total return does not exist for every index.
    """
    ws["B2"] = "Risk"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Annualised volatility and peak-to-trough drawdown, weekly sampled, price return, "
                "measured to the Analysis Date set on the Tracker (C5). Windows are the 1, 3 and 5 "
                "years ending on that date.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)
    ws["B4"] = "As at"
    ws["B4"].font = Font(bold=True, size=10)
    ws["C4"] = "=Tracker!$C$5"
    ws["C4"].number_format = "dd-mm-yyyy"
    ws["C4"].border = BOX
    ws["C4"].alignment = Alignment(horizontal="center")
    ws.merge_cells("C4:D4")                 # column C is narrow (Basis); a date needs two

    # ---------------------------------------------------------------- the rows
    groups = list(dict.fromkeys(e["group"] for e in entries))
    layout = []
    for group, es in blocks(entries, groups):
        rows = [e for e in es if e["label"] not in NOT_MEANINGFUL and grid[(e["label"], "pri")]]
        if rows:
            layout.append((group, rows))
    rk = [e for _, rows in layout for e in rows]
    n = len(rk)

    # ---------------------------------------------------------- weekly calendar
    d = start + timedelta(days=(4 - start.weekday()) % 7)      # first Friday
    fridays = []
    while d <= end:
        fridays.append(d)
        d += timedelta(days=7)
    NW = len(fridays)
    W0 = 5
    wend = W0 + NW - 1
    wd = f"$A${W0}:$A${wend}"
    wdx = f"'Risk calc'!$A${W0}:$A${wend}"

    wc.sheet_state = "hidden"
    wc["A1"] = "Risk calc - generated, do not edit. Feeds the Risk sheet."
    wc["A1"].font = Font(bold=True)
    wc["A2"] = "Friday"
    for i, f in enumerate(fridays):
        c = wc.cell(row=W0 + i, column=1, value=datetime(f.year, f.month, f.day))
        c.number_format = "dd-mm-yyyy"

    colR = lambda i: 2 + i                  # weekly returns, 1e-5 units
    colD = lambda i: 2 + n + i              # drawdown vs all-time peak, 1e-5 units
    colNR = 2 + 2 * n                       # NAV row of each Friday, so level lookups stay short
    NRL = get_column_letter(colNR)
    wc.cell(row=2, column=colNR, value="NAV row")
    for k, f in enumerate(fridays):
        wc.cell(row=W0 + k, column=colNR, value=NAV_FIRST_ROW + (f - start).days)
    nrr = f"${NRL}${W0}:${NRL}${wend}"
    for i, e in enumerate(rk):
        series = grid[(e["label"], "pri")]
        levels = [series.get(f) for f in fridays]
        wc.cell(row=2, column=colR(i), value=e["label"] + " | ret")
        wc.cell(row=2, column=colD(i), value=e["label"] + " | dd")
        first = next((k for k, v in enumerate(levels) if v is not None), None)
        wc.cell(row=3, column=colR(i), value=(first + 1) if first is not None else 0)
        peak = None
        for k, v in enumerate(levels):
            if v is None:
                continue
            if k > 0 and levels[k - 1] is not None and levels[k - 1]:
                wc.cell(row=W0 + k, column=colR(i), value=int(round((v / levels[k - 1] - 1) * 1e5)))
            peak = v if peak is None else max(peak, v)
            wc.cell(row=W0 + k, column=colD(i), value=int(round((v / peak - 1) * 1e5)))

    # ------------------------------------------------ control cells (row 1)
    wc["B1"], wc["C1"] = "e", f'=IFERROR(MATCH(Tracker!$C$5,{wd},1),0)'
    WINDOWS = [(1, "D1", "E1"), (3, "F1", "G1"), (5, "H1", "I1")]
    for yrs, lab, cell in WINDOWS:
        wc[lab] = f"s{yrs}"
        wc[cell] = f'=IFERROR(MATCH(Tracker!$C$5-INT(365.25*{yrs})-1,{wd},1)+1,1)'
    E = "'Risk calc'!$C$1"
    START = {1: "'Risk calc'!$E$1", 3: "'Risk calc'!$G$1", 5: "'Risk calc'!$I$1"}
    START_LOCAL = {1: "$E$1", 3: "$G$1", 5: "$I$1"}

    # ------------------------------------------------ window blocks
    nav_rng = f"NAV!$C:${NAV_LAST_COL}"
    base = 2 + 2 * n + 2
    block = {}                               # yrs -> (idx col, rows, first level col)
    for yrs, _, _ in WINDOWS:
        days = int(365.25 * yrs)
        Wk = days // 7 + 2                   # always enough rows for the window
        idx_col = base
        block[yrs] = (idx_col, Wk, idx_col + 1)
        base += 1 + 2 * n
        wc.cell(row=2, column=idx_col, value=f"{yrs}Y week idx")
        idxL = get_column_letter(idx_col)
        for k in range(1, Wk + 1):
            r = 4 + k
            m = Wk - k
            wc.cell(row=r, column=idx_col,
                    value=f'=IF($C$1-{m}>=MAX(1,{START_LOCAL[yrs]}),$C$1-{m},"")')
        for i, e in enumerate(rk):
            cl = idx_col + 1 + 2 * i
            L, DD = get_column_letter(cl), get_column_letter(cl + 1)
            wc.cell(row=2, column=cl, value=e["label"] + f" | {yrs}Y level")
            wc.cell(row=2, column=cl + 1, value=e["label"] + " | dd")
            for k in range(1, Wk + 1):
                r = 4 + k
                # 1/(1/x) turns an empty cell (0), or a blank idx, into an error that IFERROR
                # blanks; real levels are positive so they pass through unchanged.
                wc[f"{L}{r}"] = (f'=IFERROR(1/(1/INDEX({nav_rng},INDEX({nrr},${idxL}{r}),'
                                 f'{e["pri_navcol"]})),"")')
                # expanding MAX over the level column: cells before the window are "" (text),
                # which MAX ignores, so this is the running peak from the window start
                wc[f"{DD}{r}"] = f'=IF({L}{r}="","",{L}{r}/MAX({L}$5:{L}{r})-1)'

    # ------------------------------------------------ the Risk sheet itself
    cols = [("B", "Index Name", 34), ("C", "Basis", 8),
            ("D", "Vol 1Y", 10), ("E", "Vol 3Y", 10), ("F", "Vol 5Y", 10),
            ("G", "Max DD 1Y", 11), ("H", "Max DD 3Y", 11), ("I", "Max DD 5Y", 11),
            ("J", "Max DD since inception", 15), ("K", "Worst DD date", 13)]
    for letter, title, width in cols:
        c = ws[f"{letter}5"]
        c.value = title
        c.font = hdr_font()
        c.fill = PatternFill("solid", fgColor=HDR_NAME_FILL if letter == "B" else HDR_PERIOD_FILL)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[letter].width = width
    ws.row_dimensions[5].height = 28

    r = 6
    ent_i = 0
    for group, rows in layout:
        r1 = r
        band(ws, r, 2, 11, group)
        r += 1
        for e in rows:
            i = ent_i
            ent_i += 1
            Rc = get_column_letter(colR(i))
            Dc = get_column_letter(colD(i))
            Rr = f"'Risk calc'!${Rc}${W0}:${Rc}${wend}"
            Dr = f"'Risk calc'!${Dc}${W0}:${Dc}${wend}"
            first = f"'Risk calc'!${Rc}$3"
            ws[f"B{r}"] = display_name(e)
            ws[f"C{r}"] = "TR" if e["label"] in NOT_LIKE_FOR_LIKE else "PRI"
            for j, yrs in enumerate((1, 3, 5)):
                rng = f"INDEX({Rr},{START[yrs]}+1):INDEX({Rr},{E})"
                # E < 1 means the date is before the first week of data; INDEX(range, 0) would
                # return the WHOLE column there, so the guard is not optional
                ws.cell(row=r, column=4 + j, value=(
                    f'=IFERROR(IF({E}<1,"",IF(COUNT({rng})>=29,STDEV({rng})*SQRT(52)/100000,"")),"")'))
                idx_col, Wk, lcol = block[yrs]
                ddc = get_column_letter(lcol + 2 * i + 1)
                ddr = f"'Risk calc'!${ddc}$5:${ddc}${4 + Wk}"
                ws.cell(row=r, column=7 + j, value=(
                    f'=IFERROR(IF(COUNT({ddr})>=10,MIN({ddr}),""),"")'))
            inc = f"INDEX({Dr},{first}):INDEX({Dr},{E})"
            ws[f"J{r}"] = f'=IFERROR(IF(AND({first}>0,{E}-{first}+1>=10),MIN({inc})/100000,""),"")'
            ws[f"K{r}"] = (f'=IFERROR(IF(J{r}="","",IF(J{r}=0,"",INDEX({wdx},'
                           f'{first}-1+MATCH(MIN({inc}),{inc},0)))),"")')
            ws[f"B{r}"].fill = PatternFill("solid", fgColor=NAME_FILL)
            ws[f"B{r}"].font = Font(color="FFFFFF")
            ws[f"B{r}"].alignment = Alignment(horizontal="left", indent=1)
            for ci in range(3, 12):
                ws.cell(row=r, column=ci).alignment = Alignment(horizontal="center")
            for ci in range(4, 11):
                ws.cell(row=r, column=ci).number_format = "0.0%"
            ws[f"K{r}"].number_format = "dd-mm-yyyy"
            r += 1
        outline(ws, r1, r - 1, 2, 11)
    ws.sheet_view.showGridLines = False


def build_movers(ws, entries, last_row):
    """Best and worst performers over a chosen period, live off Indices Return.
    Ranked within ONE universe at a time: Indian indices are in rupees on the
    chosen basis, global indices in local currency, so ranking them together
    would compare different things."""
    ws["B2"] = "Top & bottom movers"
    ws["B2"].font = Font(bold=True, size=14, color=NAVY)
    ws["B3"] = ("Ranked within one universe over the chosen period, on the Analysis Date and basis "
                "set on the Tracker. Debt, volatility, currencies and commodities are excluded.")
    ws["B3"].font = Font(italic=True, size=9, color=GREY)

    for rr, label, default, options in (
            (5, "Period", "1 Year", [p[0] for p in PERIODS]),
            (6, "Universe", "Indian equity", ["Indian equity", "Global equity"])):
        ws[f"B{rr}"] = label
        ws[f"B{rr}"].font = Font(bold=True, size=10)
        c = ws[f"C{rr}"]
        c.value = default
        c.fill = PatternFill("solid", fgColor=AMBER)
        c.border = BOX
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal="center")
        dv = DataValidation(type="list", formula1='"' + ",".join(options) + '"', allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(c)
    ws.column_dimensions["C"].width = 32
    ws["E5"] = "col"
    ws["F5"] = '=MATCH($C$5,{' + ",".join(f'"{p[0]}"' for p in PERIODS) + '},0)'
    ws["E5"].font = Font(size=9, color=GREY)

    pool = [e for e in entries if e["group"] not in NO_COLOUR_GROUPS and is_rankable(e)]
    scratch_top = 40
    for i, e in enumerate(pool):
        rr = scratch_top + i
        ws.cell(row=rr, column=2, value=e["label"])
        ws.cell(row=rr, column=4, value="Indian equity" if e["dual"] else "Global equity")
        ws.cell(row=rr, column=3, value=(
            f'=IF($D{rr}=$C$6,IFERROR(INDEX(\'Indices Return\'!$E{e["ir_row"]}:$P{e["ir_row"]},$F$5)'
            f'+ROW()/10000000000,""),"")'))
    scratch_bot = scratch_top + len(pool) - 1
    pool_rng = f"$C${scratch_top}:$C${scratch_bot}"
    name_rng = f"$B${scratch_top}:$B${scratch_bot}"

    for off, (title, fn, fill) in enumerate(
            [("Top 10", "LARGE", "C6EFCE"), ("Bottom 10", "SMALL", "FFC7CE")]):
        base = 3 + off * 4
        for j, text in enumerate((title, "Return")):
            h = ws.cell(row=8, column=base + j, value=text)
            h.font = hdr_font()
            h.fill = PatternFill("solid", fgColor=HDR_NAME_FILL if j == 0 else HDR_PERIOD_FILL)
            h.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(base)].width = 32
        ws.column_dimensions[get_column_letter(base + 1)].width = 11
        for k in range(1, 11):
            rr = 8 + k
            pick = f"{fn}({pool_rng},{k})"
            gate = f'{k}>COUNT({pool_rng})/2'
            n = ws.cell(row=rr, column=base, value=(
                f'=IF({gate},"",IFERROR(INDEX({name_rng},MATCH({pick},{pool_rng},0)),""))'))
            n.fill = PatternFill("solid", fgColor=NAME_FILL)
            n.font = Font(color="FFFFFF")
            n.alignment = Alignment(horizontal="left", indent=1)
            c = ws.cell(row=rr, column=base + 1,
                        value=f'=IF({gate},"",IFERROR(ROUND({pick},8),""))')
            c.number_format = "0.00%"
            c.alignment = Alignment(horizontal="center")
            c.fill = PatternFill("solid", fgColor=fill)
        outline(ws, 8, 18, base, base + 1)
    ws["B20"] = ("Indian equity lists up to 10 each way. Global equity has about a dozen "
                 "indices, so it lists the top and bottom half instead.")
    ws["B20"].font = Font(italic=True, size=8, color=GREY)
    for rr in range(scratch_top - 1, scratch_bot + 2):
        ws.row_dimensions[rr].hidden = True
    for letter in ("E", "F"):
        ws.column_dimensions[letter].hidden = True
    ws.sheet_view.showGridLines = False


def protect_sheets(wb):
    """Lock every sheet so a stray keystroke cannot overwrite a formula in a file
    that goes company-wide, leaving only the input cells editable. No password:
    this stops accidents, not people. Review > Unprotect Sheet removes it.
    Column widths, row heights, filtering and sorting stay allowed."""
    from openpyxl.styles.protection import Protection
    for ws in wb.worksheets:
        ws.protection.sheet = True
        for attr in ("formatColumns", "formatRows", "autoFilter", "sort"):
            setattr(ws.protection, attr, False)      # False = allowed
    for sheet, cells in {"Tracker": ("C5", "C6"), "Peaks & Lows": ("C6",),
                         "Movers": ("C5", "C6")}.items():
        for c in cells:
            wb[sheet][c].protection = Protection(locked=False)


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
    ap.add_argument("--config", default="indices_config_v3.csv")
    ap.add_argument("--history-dir", default="history")
    ap.add_argument("--seed-from", help="v1 workbook to pull series from instead of the cache")
    ap.add_argument("--output", required=True)
    ap.add_argument("--no-protect", action="store_true", help="leave sheets unprotected")
    ap.add_argument("--default-basis", choices=["TRI", "PRI", "auto"], default="TRI",
                    help="value Tracker!C6 opens on. auto = whichever side has more series")
    args = ap.parse_args()

    config = load_config(args.config)
    # Not-like-for-like rows go last in their section so the colour ranking can
    # be one contiguous range that simply stops before them.
    group_order = list(dict.fromkeys(r["group"] for r in config))
    config.sort(key=lambda r: (group_order.index(r["group"]),
                               r["label"] in NOT_LIKE_FOR_LIKE))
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

    notes = clean_all(raw, entries)
    for label, msgs in notes.items():
        for m in msgs:
            print(f"  cleaned {label}: {m}")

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
    ws_riskcalc = wb.create_sheet("Risk calc")

    last_row = build_nav(ws_nav, entries, grid, start, end)
    build_indices_return(ws_ir, entries, last_row)
    build_peaks(ws_peaks, entries, groups, last_row)   # sets e["pk_row"]
    n_tri = sum(1 for e in entries if grid[(e['label'], 'tri')])
    n_pri = sum(1 for e in entries if grid[(e['label'], 'pri')])
    default = ('TRI' if n_tri >= n_pri else 'PRI') if args.default_basis == 'auto' \
        else args.default_basis
    print(f"Default basis: {default} ({n_tri} TRI series, {n_pri} PRI series populated)")
    build_tracker(ws_tracker, entries, groups,
                  datetime(end.year, end.month, end.day), last_row, default)
    build_calendar_years(ws_cal, entries, groups, last_row,
                         max(start.year + 1, end.year - 10), end.year)
    build_risk(ws_risk, ws_riskcalc, entries, grid, start, end, last_row)
    build_movers(ws_mov, entries, last_row)
    build_coverage(ws_cov, entries, grid, notes)

    if not args.no_protect:
        protect_sheets(wb)
    wb.calculation.fullCalcOnLoad = True
    wb.save(args.output)
    print(f"NAV rows {NAV_FIRST_ROW}-{last_row}, {len(entries)} indices x 2 bases")
    print(f"Wrote {args.output}")


if __name__ == "__main__":
    main()