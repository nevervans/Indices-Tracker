"""
probe_coverage.py
-----------------
Answers the question the config can only guess at: for every index we
track, is a total-return series actually fetchable, and from where?

Run this before trusting anything in indices_config_v2.csv marked
tri_basis = probe. It pulls ~1 year for each declared PRI and TRI symbol,
reports what came back, and for BSE it dumps the provider's own index
name list so you can read the real TRI codes off it rather than guessing
at suffix conventions.

Nothing is written to the history cache - this is read-only recon.

Usage:
    python probe_coverage.py --config indices_config_v2.csv
    python probe_coverage.py --config indices_config_v2.csv --only bse
    python probe_coverage.py --list-bse-names        # just dump BSE's catalogue
"""
import argparse
import csv
import sys
from datetime import date, timedelta

LOOKBACK_DAYS = 400


def probe_nse(symbol, is_tri, frm, to):
    from jugaad_data.nse import index_raw, index_tri_raw
    raw = index_tri_raw(symbol, symbol, frm, to) if is_tri else index_raw(symbol, frm, to)
    return len(raw or [])


def probe_yahoo(symbol, frm, to, auto_adjust=False):
    import yfinance as yf
    df = yf.Ticker(symbol).history(start=frm, end=to, interval="1d",
                                   auto_adjust=auto_adjust)
    return len(df)


def probe_bse(code, frm, to):
    from bse import BSE
    with BSE(download_folder=".bse_probe") as b:
        path = b.fetchHistoricalIndexData(code, frm, to)
        if path is None:
            return 0
        with open(path, newline="", encoding="utf-8-sig") as f:
            n = sum(1 for _ in csv.DictReader(f))
        path.unlink(missing_ok=True)
        return n


def probe_eastmoney(symbol, frm, to):
    import indices_lib as lib
    from datetime import datetime
    return len(lib.fetch_akshare_index(symbol,
                                       datetime.combine(frm, datetime.min.time()),
                                       datetime.combine(to, datetime.min.time())))


def dump_bse_names(pattern=None):
    """BSE's own catalogue. fetchIndexNames() returns raw JSON whose nesting
    is not documented, so walk it recursively and print every record, rather
    than assuming a shape. Grep for TRI / Total Return instead of guessing
    that SPBSUTIP's total-return twin is SPBSUTIT."""
    from bse import BSE
    with BSE(download_folder=".bse_probe") as b:
        names = b.fetchIndexNames()

    records = []

    def walk(node):
        if isinstance(node, dict):
            if any(isinstance(v, (str, int, float)) for v in node.values()):
                records.append(node)
            for v in node.values():
                if isinstance(v, (dict, list)):
                    walk(v)
        elif isinstance(node, list):
            for v in node:
                walk(v)

    walk(names)
    shown = 0
    for rec in records:
        text = " | ".join(f"{k}={v}" for k, v in rec.items())
        if pattern and pattern.lower() not in text.lower():
            continue
        print("  " + text)
        shown += 1
    print(f"\n{shown} of {len(records)} BSE index records shown")


def run(config_path, only=None):
    frm = date.today() - timedelta(days=LOOKBACK_DAYS)
    to = date.today()
    rows = [r for r in csv.DictReader(open(config_path, newline="", encoding="utf-8"))
            if r.get("label")]

    print(f"{'Index':32}{'basis':6}{'source':11}{'symbol':24}{'result'}")
    print("-" * 96)
    results = []
    for r in rows:
        for basis in ("pri", "tri"):
            src, sym = r[f"{basis}_source"], r[f"{basis}_symbol"]
            if not src or src == "none" or not sym:
                continue
            if only and only not in src:
                continue
            try:
                if src == "nse_price":
                    n = probe_nse(sym, False, frm, to)
                elif src == "nse_tri":
                    n = probe_nse(sym, True, frm, to)
                elif src == "yahoo":
                    n = probe_yahoo(sym, frm, to, auto_adjust=False)
                elif src == "yahoo_adj":
                    n = probe_yahoo(sym, frm, to, auto_adjust=True)
                elif src == "bse":
                    n = probe_bse(sym, frm, to)
                elif src == "akshare":
                    n = probe_eastmoney(sym, frm, to)
                else:
                    n, outcome = 0, f"unknown source '{src}'"
                outcome = f"OK   {n} rows" if n > 50 else (
                    f"THIN {n} rows - check" if n else "EMPTY - symbol wrong or unpublished")
            except Exception as exc:
                n, outcome = 0, f"FAIL {type(exc).__name__}: {str(exc)[:46]}"
            print(f"{r['label'][:31]:32}{basis.upper():6}{src:11}{sym[:23]:24}{outcome}")
            results.append((r["label"], basis, n))
            sys.stdout.flush()

    ok = sum(1 for _, _, n in results if n > 50)
    print("-" * 96)
    print(f"{ok} of {len(results)} declared series returned usable history.")
    missing_tri = [lab for lab, b, n in results if b == "tri" and n <= 50]
    if missing_tri:
        print("\nNo usable TRI for: " + ", ".join(missing_tri))
        print("Leave tri_source blank for these so the Tracker shows N/A rather "
              "than a wrong number.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", default="indices_config_v2.csv")
    ap.add_argument("--only", help="restrict to one source, e.g. bse / yahoo / nse")
    ap.add_argument("--list-bse-names", action="store_true")
    ap.add_argument("--grep", help="filter --list-bse-names output")
    args = ap.parse_args()
    if args.list_bse_names:
        dump_bse_names(args.grep)
        return
    run(args.config, args.only)


if __name__ == "__main__":
    main()