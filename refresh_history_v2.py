"""
refresh_history_v2.py
---------------------
Incremental fetch for the dual-basis cache. Same contract as v1's
refresh_history.py, except each index now has two independent series:

    history/<slug>__pri.csv
    history/<slug>__tri.csv

Each file keeps the "#source:<source>:<symbol>" header line from v1, so a
config change (switching an ETF proxy for a native TR index, say) still
triggers a full re-backfill of just that series instead of silently
appending new data onto a differently-based history.

A series declared with source "none" is skipped without complaint - that
is how USD/INR, gold and silver legitimately have no TRI, and how DAX
legitimately has no PRI.

Usage:
    python refresh_history_v2.py --config indices_config_v2.csv
    python refresh_history_v2.py --config indices_config_v2.csv --full
    python refresh_history_v2.py --config indices_config_v2.csv --only "Nifty 50"
"""
import argparse
import csv
import os
import re
from datetime import date, datetime, timedelta

import indices_lib as lib

HISTORY_DIR = "history"
EARLIEST = date(2001, 1, 1)
OVERLAP_DAYS = 10   # refetch a short tail so revisions are picked up


def slugify(label):
    return re.sub(r"[^a-z0-9]+", "_", label.strip().lower()).strip("_")


def path_for(label, basis, history_dir=HISTORY_DIR):
    return os.path.join(history_dir, f"{slugify(label)}__{basis}.csv")


def load(path):
    if not os.path.exists(path):
        return [], None
    key = None
    out = []
    with open(path, newline="") as f:
        for i, line in enumerate(f):
            line = line.rstrip("\n")
            if i == 0 and line.startswith("#source:"):
                key = line[len("#source:"):]
                continue
            if not line or line.startswith("date,"):
                continue
            d, v = line.split(",", 1)
            out.append((datetime.strptime(d, "%Y-%m-%d"), float(v)))
    out.sort()
    return out, key


def save(path, series, key):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", newline="") as f:
        f.write(f"#source:{key}\n")
        w = csv.writer(f, lineterminator="\n")
        w.writerow(["date", "value"])
        for d, v in sorted(series):
            w.writerow([d.strftime("%Y-%m-%d"), v])


def fetch(source, symbol, frm, to):
    """Thin shim over indices_lib so v2 can add yahoo_adj without touching it."""
    if source == "yahoo_adj":
        import yfinance as yf
        df = yf.Ticker(symbol).history(start=frm, end=to + timedelta(days=1),
                                       interval="1d", auto_adjust=True)
        if df.empty:
            return []
        return sorted((idx.to_pydatetime().replace(tzinfo=None), float(row["Close"]))
                      for idx, row in df.iterrows())
    return lib.fetch_series({"source": source, "symbol": symbol, "label": symbol}, frm, to)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", default="indices_config_v2.csv")
    ap.add_argument("--history-dir", default=HISTORY_DIR)
    ap.add_argument("--full", action="store_true", help="ignore the cache, refetch everything")
    ap.add_argument("--only", help="substring match on the index label")
    args = ap.parse_args()

    rows = [r for r in csv.DictReader(open(args.config, newline="", encoding="utf-8"))
            if r.get("label")]
    today = date.today()
    fetched = skipped = failed = 0

    for r in rows:
        if args.only and args.only.lower() not in r["label"].lower():
            continue
        for basis in ("pri", "tri"):
            source, symbol = r[f"{basis}_source"], r[f"{basis}_symbol"]
            label = r["label"]
            if not source or source == "none" or not symbol:
                continue
            if symbol.endswith("_PROBE"):
                print(f"  skip  {label} {basis.upper()} - symbol unresolved, "
                      f"run probe_coverage.py")
                skipped += 1
                continue

            path = path_for(label, basis, args.history_dir)
            key = f"{source}:{symbol}"
            existing, saved_key = load(path)

            if args.full or saved_key != key or not existing:
                frm, mode = EARLIEST, "full"
                if existing and saved_key != key:
                    print(f"  source changed for {label} {basis.upper()} "
                          f"({saved_key} -> {key}), re-backfilling")
                existing = []
            else:
                frm = (existing[-1][0] - timedelta(days=OVERLAP_DAYS)).date()
                mode = "incr"

            try:
                new = fetch(source, symbol, frm, today)
            except Exception as exc:
                print(f"  FAIL  {label} {basis.upper()} ({key}): "
                      f"{type(exc).__name__}: {str(exc)[:60]}")
                failed += 1
                continue

            if not new:
                print(f"  empty {label} {basis.upper()} ({key}) - nothing returned")
                failed += 1
                continue

            merged = lib.merge_series(existing, new)
            save(path, merged, key)
            print(f"  ok    {label} {basis.upper():3} {mode:5} {len(merged):>6} rows "
                  f"-> {merged[-1][0].date()}")
            fetched += 1

    print(f"\n{fetched} series refreshed, {skipped} skipped, {failed} failed.")
    if failed:
        print("Failures leave the previous cache intact - the build will use the "
              "stale copy, and the Coverage sheet will show how stale.")


if __name__ == "__main__":
    main()