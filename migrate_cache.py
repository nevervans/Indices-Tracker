"""
migrate_cache.py
----------------
One-time migration from the v1 cache to the v2 dual-basis cache.

Why bother instead of just re-backfilling everything:

  1. Depth. The v1 workbook's Sheet1 carries Bloomberg-era history back to
     2001 for indices whose free feeds do not go that far. Nifty 50 from
     2001, Sensex from 2001, Nifty PSE from 2001. Throw that away and the
     10-year column goes thin for anything built on a short free history.
  2. Labels changed. v1 called it "Nifty Bank TRI"; v2 calls the index
     "Nifty Bank" and carries the basis in the filename. A straight rename
     of history/<slug>.csv would land the wrong series in the wrong slot,
     so the mapping has to be explicit.
  3. Time. A full backfill is 116 series to 2001 across four providers.

What it does: reads Sheet1 of the v1 workbook, collapses the forward-filled
runs back to real observations, and writes each series into the correct
history/<slug>__pri.csv or __tri.csv with the right "#source:" header so
refresh_history_v2.py treats it as a valid cache and appends incrementally
from there.

Existing dual-basis files are left alone unless --overwrite is passed.

Usage:
    python migrate_cache.py --old-tracker CA_Equity_Markets_Tracker.xlsx \
        --config indices_config_v3.csv --history-dir history
"""
import argparse
import csv
import os
import re
from datetime import datetime

import openpyxl
from openpyxl.utils import column_index_from_string

# v1 Sheet1 column -> (v2 label, basis). Mirrors build_tracker_v4.SEED_MAP.
from build_tracker_v4 import SEED_MAP


def slugify(label):
    return re.sub(r"[^a-z0-9]+", "_", label.strip().lower()).strip("_")


def read_sheet1(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    if "Sheet1" not in wb.sheetnames:
        raise SystemExit(f"'{path}' has no Sheet1 - is this the v1 workbook?")
    ws = wb["Sheet1"]
    want = {column_index_from_string(c): key for c, key in SEED_MAP.items()}
    series = {key: [] for key in SEED_MAP.values()}
    for r in range(15, ws.max_row + 1):
        d = ws.cell(row=r, column=2).value
        if not isinstance(d, datetime):
            continue
        for col, key in want.items():
            v = ws.cell(row=r, column=col).value
            if isinstance(v, (int, float)):
                series[key].append((d.date(), float(v)))
    return series


def collapse(points):
    """v1 forward-filled every column to the end of the grid. A repeated
    value is not an observation, so strip the runs back to the dates the
    series actually moved. Without this, a frozen column looks like live
    daily data all the way to the last row."""
    out, last = [], None
    for d, v in points:
        if v != last:
            out.append((d, v))
            last = v
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--old-tracker", required=True)
    ap.add_argument("--config", default="indices_config_v3.csv")
    ap.add_argument("--history-dir", default="history")
    ap.add_argument("--overwrite", action="store_true")
    args = ap.parse_args()

    cfg = {r["label"]: r for r in
           csv.DictReader(open(args.config, newline="", encoding="utf-8"))
           if r.get("label")}

    print(f"Reading {args.old_tracker} ...")
    series = read_sheet1(args.old_tracker)
    os.makedirs(args.history_dir, exist_ok=True)

    written = skipped = unmapped = 0
    for (label, basis), pts in sorted(series.items()):
        if label not in cfg:
            print(f"  ?     '{label}' is not in {args.config} - skipping")
            unmapped += 1
            continue
        row = cfg[label]
        source, symbol = row[f"{basis}_source"], row[f"{basis}_symbol"]
        if not source or source == "none" or not symbol:
            print(f"  skip  {label} {basis.upper()} - config declares no such series")
            skipped += 1
            continue

        path = os.path.join(args.history_dir, f"{slugify(label)}__{basis}.csv")
        if os.path.exists(path) and not args.overwrite:
            print(f"  skip  {path} already exists (use --overwrite to replace)")
            skipped += 1
            continue

        pts = collapse(pts)
        if not pts:
            print(f"  empty {label} {basis.upper()} - nothing to write")
            continue

        with open(path, "w", newline="") as f:
            f.write(f"#source:{source}:{symbol}\n")
            w = csv.writer(f, lineterminator="\n")
            w.writerow(["date", "value"])
            for d, v in pts:
                w.writerow([d.strftime("%Y-%m-%d"), v])
        print(f"  ok    {label:34} {basis.upper()}  {len(pts):>6} obs  "
              f"{pts[0][0]} -> {pts[-1][0]}")
        written += 1

    print(f"\n{written} series migrated, {skipped} skipped, {unmapped} unmapped.")
    print("Now run refresh_history_v2.py (incremental) to bring them to today "
          "and to backfill everything the v1 workbook never carried.")


if __name__ == "__main__":
    main()