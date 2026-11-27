# CA Equity Markets Tracker

Automated weekly tracker covering 58 indices — Indian equity (price and total
return), debt, volatility, global equity, currency and commodities — delivered as
a single Excel workbook with a live Analysis Date and a TRI/PRI basis toggle.

---

## 1. The one idea that matters

**There is no pristine template any more. `build_tracker_v4.py` *is* the template.**

The old design kept a binary `.xlsx` as the source of truth and patched cells
inside it. That is what allowed a bad git merge to let Excel's auto-repair
silently delete 672 formulas from a file that still opened and still looked
correct.

In this design the workbook is generated from scratch on every run. Nothing is
inherited, nothing is patched, nothing has to survive git. If the output is ever
damaged, you delete it and rebuild — thirty seconds, and the result is
byte-for-byte reproducible from the config.

So the things under version control are the **generator and the config**. The
`.xlsx` is an artefact, not a source.

---

## 2. How data flows

```
indices_config_v3.csv          what to fetch, from where, on which basis
        │
        ▼
probe_coverage.py              read-only recon: does each symbol actually work?
        │
        ▼
refresh_history_v2.py          fetch + cache → history/<slug>__pri.csv
        │                                      history/<slug>__tri.csv
        ▼
build_tracker_v4.py            assemble the workbook from the cache
        │
        ▼
CA_Equity_Markets_Tracker.xlsx
```

Inside the workbook:

```
NAV  (the data)
 └─► Indices Return  (hidden calculation layer)
      ├─► Tracker          send-ready page, Analysis Date + basis toggle
      ├─► Peaks & Lows     previous peak/bottom with dates
      ├─► Calendar Years   discrete CY returns
      └─► Movers           top/bottom 10 over a chosen period

Risk      static values computed in Python at build time
Coverage  what every line is measured on
```

Three inputs drive everything downstream: `Tracker!C5` (Analysis Date),
`Tracker!C6` (TRI or PRI), and `Movers!C5` (period). Change any one and Excel
recalculates the rest.

---

## 3. Repo layout

```
Indices-Tracker/
├── indices_config_v3.csv            ← the only file you edit day to day
├── indices_lib.py                   shared fetch + date/return helpers
├── probe_coverage.py                read-only symbol recon
├── refresh_history_v2.py            incremental fetch into the cache
├── build_tracker_v4.py              workbook generator
├── requirements.txt
├── update_now.sh                    local one-shot: refresh + build
├── .gitattributes                   ← stops git ever merging an .xlsx
├── .github/workflows/update-indices.yml
├── history/                         the cache, committed
│   ├── nifty_50__pri.csv
│   ├── nifty_50__tri.csv
│   └── … (116 files)
└── output/
    └── CA_Equity_Markets_Tracker.xlsx
```

`history/` is committed on purpose. It is plain CSV, it diffs cleanly, it gives
you reproducibility, and it means a run that fails to reach a source still
produces a workbook from yesterday's data rather than nothing.

---

## 4. One-time setup

### 4.1 Local (Lenovo, Git Bash)

```bash
cd ~
git clone https://github.com/nevervans/Indices-Tracker.git
cd Indices-Tracker

python -m venv venv
source venv/Scripts/activate        # Git Bash on Windows
pip install -r requirements.txt
```

`requirements.txt`:

```
jugaad-data
bse
yfinance
openpyxl
pandas
requests
```

Open Git Bash from VS Code by typing `bash` in the PowerShell terminal. Keeping
one shell across Lenovo, Mac and the Actions runner means the commands below are
identical everywhere.

### 4.2 `.gitattributes`

Create this before anything else. It is three lines and it prevents the exact
failure that cost you 672 formulas:

```gitattributes
*.xlsx binary -diff -merge
*.xlsm binary -diff -merge
history/*.csv text eol=lf
```

`-merge` makes git refuse to auto-merge a workbook. On a conflict you get both
versions and have to choose, instead of git producing a file with conflict
markers embedded in the XML that Excel then "repairs" by deleting formulas.

### 4.3 GitHub credentials

A Personal Access Token with `repo` and `workflow` scopes. Git identity:

```bash
git config --global user.name  "nevervans"
git config --global user.email "chroniclebuilder@gmail.com"
```

---

## 5. The config file

`indices_config_v3.csv` is where every decision lives. One row per index, nine
columns:

| column | meaning |
|---|---|
| `label` | display name, used everywhere, and slugged into the cache filename |
| `group` | section header on the Tracker; order of first appearance sets sheet order |
| `basis_mode` | `dual` → follows the TRI/PRI toggle. `single` → one series, toggle ignored |
| `pri_source` | `nse_price`, `bse`, `yahoo`, `akshare`, or blank |
| `pri_symbol` | the provider's symbol |
| `tri_source` | same set, or blank for single-basis rows |
| `tri_symbol` | |
| `tri_basis` | `native`, `probe`, or `n/a` — documentation, shown on Coverage |
| `notes` | free text, shown verbatim on the Coverage sheet |

### Adding an index

Append a row. That is the whole procedure. Column positions, sheet rows,
formulas and conditional-formatting ranges are all computed from the config at
build time, so nothing else moves.

```csv
Nifty Microcap 250,Midcap & Smallcap Indices,dual,nse_price,NIFTY MICROCAP 250,nse_tri,NIFTY MICROCAP 250,native,
```

Then:

```bash
python probe_coverage.py --config indices_config_v3.csv --only nse   # confirm the symbol
python refresh_history_v2.py --config indices_config_v3.csv --only "Microcap"
python build_tracker_v4.py --config indices_config_v3.csv --output output/CA_Equity_Markets_Tracker.xlsx
```

### Removing one

Delete the row and rebuild. Leave the cache files — they cost nothing and save a
full backfill if you reinstate it.

### Changing a source

Change `pri_source`/`pri_symbol` and rebuild. `refresh_history_v2.py` stores a
`#source:<source>:<symbol>` header in each cache file and compares it on every
run. A mismatch triggers a full re-backfill of that one series, so you can never
end up appending data on one basis onto history from another.

---

## 6. The scripts

### `probe_coverage.py` — read-only recon

Pulls about a year for every declared symbol and reports what came back. Writes
nothing. Run it before trusting any row marked `tri_basis = probe`, and after
any config change.

```bash
python probe_coverage.py --config indices_config_v3.csv
python probe_coverage.py --config indices_config_v3.csv --only bse
python probe_coverage.py --list-bse-names --grep TRI
```

That last one dumps BSE's own index catalogue. Use it to read the real TRI codes
rather than guessing that `SPBSUTIP`'s total-return twin is `SPBSUTIT`.

Output per line is `OK`, `THIN`, `EMPTY`, or `FAIL` with the exception. Anything
that is not `OK`, blank its source in the config — a missing series shows N/A on
the Tracker, which is correct. A wrong series shows a number, which is worse.

### `refresh_history_v2.py` — fetch and cache

```bash
python refresh_history_v2.py --config indices_config_v3.csv            # incremental
python refresh_history_v2.py --config indices_config_v3.csv --full     # ignore cache
python refresh_history_v2.py --config indices_config_v3.csv --only "Nifty Bank"
```

Incremental mode refetches the last 10 days plus anything new, so provider
revisions get picked up. The first run is a full backfill to 2001 across 116
series and will take a while.

Failures are non-fatal and leave the previous cache intact. The build then uses
the stale copy and the Coverage sheet shows exactly how stale.

### `build_tracker_v4.py` — generate the workbook

```bash
python build_tracker_v4.py \
    --config indices_config_v3.csv \
    --history-dir history \
    --output output/CA_Equity_Markets_Tracker.xlsx
```

Reads only the cache. No network. Safe to run repeatedly.

`--seed-from <old_workbook.xlsx>` pulls series out of a v1-style workbook's
`Sheet1` instead of the cache — useful for rebuilding offline, not for
production.

---

## 7. How the workbook is wired

Worth understanding, because it is what makes adding an index a one-line change.

### NAV

Dates in column B from row 15. Then two columns per index, PRI then TRI, always
in pairs even where the TRI slot stays empty. Index *i* occupies NAV columns
`2i` and `2i+1` counting from C.

Rows are calendar days, forward-filled across weekends and holidays so an
exact-match lookup always lands. **Fill stops 10 days after a series' last real
observation** (`MAX_FFILL_DAYS`). That is the fix for the frozen-TRI problem: a
dead series now reads N/A instead of quietly reporting 0.00% for 1 Week.

### Indices Return (hidden)

| cell | holds |
|---|---|
| `D3` | `=Tracker!$C$5` — the Analysis Date |
| `D4` | `=IF(Tracker!$C$6="TRI",1,0)` — the global basis offset |
| `D7` | the NAV row of the Analysis Date, resolved once |
| `E7:P7` | the NAV row of each period's anchor date, resolved once |
| `A9+` | per-index dual flag, 1 or 0 |
| `B9+` | the index's PRI column number in NAV |
| `D9+` | `=IF($A9=1,$D$4,0)` — this row's effective offset |

Every return cell is then two `INDEX()` reads at known rows:

```
INDEX(NAV!$C:$FZ, $D$7, $B9+$D9) / INDEX(NAV!$C:$FZ, E$7, $B9+$D9) ^ E$6 - 1
```

Two design points here.

**The `+$D9` is the whole basis toggle.** PRI and TRI sit adjacent in NAV, so
flipping the basis is adding 1 to a column index. Rows where `basis_mode` is
`single` get an offset of 0 permanently and ignore the toggle — that is how
global, FX and commodity lines stay on their one series.

**`INDEX` not `VLOOKUP`.** v1 ran two `VLOOKUP`s per cell across
`Sheet1!$B$15:$BE$1048576` — roughly 59 million cells, 1,344 times. Here the
thirteen row numbers are resolved once in row 7 and everything else is a direct
read. Thirteen searches for the whole workbook instead of 1,344 scans.

`E6:P6` holds the CAGR exponent per column: 1 for the simple periods, then 0.5,
1/3, 0.2, 0.1. v1 hardcoded `^0.333` for the 3-year column, which understated
every 3Y figure by one to five basis points. This uses the exact fraction.

### Tracker

Pure cross-sheet references. Colouring is top decile green, bottom decile red,
per column, ranked across all index rows — except the Volatility block, which is
excluded via a split range (`C10:C57 C61:C76`). India VIX moves 15–20% in a week
and would otherwise sit in a decile permanently and push genuine outliers out.

### Peaks & Lows

Peak is the highest level in the window and the first date it was reached.
Bottom is the lowest level *after* that peak — the current cycle's trough, not a
52-week low. `C6` sets the lookback in years; 0 means all-time. Use 3 or 5 for
anything cyclical: all-time puts Nifty Realty's peak in January 2008, which is
accurate and useless.

### Risk

The one sheet computed in Python rather than Excel, and **sampled weekly on
Fridays**. The NAV grid is forward-filled, so about a third of its rows are
zero-return duplicates; a daily standard deviation off it understates volatility
by roughly a sixth. Weekly sampling avoids that.

These are static as at the data date and do not follow the Analysis Date or the
basis toggle. The sheet header says so. Doing it live would need array formulas,
which do not belong in a file that goes company-wide.

### Movers

A hidden scratch block (rows 40 down) holds one cell per rankable index pulling
the selected period out of Indices Return, plus `ROW()/10^10` as a tiebreak so
two identical returns do not collapse into one `MATCH` hit. `LARGE`/`SMALL` then
rank it.

---

## 8. The weekly run

### Locally

```bash
cd ~/Indices-Tracker
source venv/Scripts/activate
git pull                                  # always, before anything
./update_now.sh
git add -A && git commit -m "data: week ending $(date +%F)" && git push
```

`update_now.sh`:

```bash
#!/usr/bin/env bash
set -euo pipefail
python refresh_history_v2.py --config indices_config_v3.csv
python build_tracker_v4.py \
    --config indices_config_v3.csv \
    --history-dir history \
    --output output/CA_Equity_Markets_Tracker.xlsx
echo "Built output/CA_Equity_Markets_Tracker.xlsx"
```

Pull before, push after. The cache is shared state between your laptop, any
Codespace and the Actions runner, and nothing reconciles it for you.

### On GitHub Actions

`.github/workflows/update-indices.yml` runs Sundays at 09:00 IST, so Friday's
close has posted and Monday is free for your review. `workflow_dispatch` lets you
trigger it by hand — which you need, because Eastmoney times out from your home
ISP, so CSI 300 only refreshes properly on the runner.

Create the `.github/` folder through GitHub's web "Create new file" by typing the
full path `.github/workflows/update-indices.yml`. Explorer and Finder hide
dot-folders and will fight you otherwise.

---

## 9. Known failure modes

| symptom | cause | fix |
|---|---|---|
| CSI 300 stale after a local run | `push2his.eastmoney.com` times out from your home ISP | trigger a manual Actions run |
| BSE returns HTTP 403 | Codespaces/Azure IPs are blocked | run from home or from Actions |
| Eastmoney drops the connection | default `python-requests` User-Agent is blocklisted | already handled — a Chrome UA is set in `indices_lib.py` |
| A BSE date fails to parse | BSE uses full month names, `%d-%B-%Y` | already in the parser's format list |
| Workbook opens blank | cached values are stripped on save | `fullCalcOnLoad` is set; Excel recalculates on open |
| Workbook opens "repaired" | git merged an `.xlsx` | add `.gitattributes`, delete the file, rebuild |
| A column reads N/A everywhere | no cached series for that basis | check Coverage, then `probe_coverage.py` |

---

## 10. Before it goes company-wide

- `Tracker!C6` — pin the default basis. TRI is the defensible choice: comparing a
  fund against a price benchmark is wrong by about the dividend yield every year.
- `Indices Return` saves hidden. Confirm it is still hidden in the file you send.
- Check the Coverage sheet for amber rows. MSCI EM and MSCI World are ETF
  proxies, and `^GDAXI` is a total-return index sitting among price indices.
- Protect `Tracker` with only `C5` and `C6` unlocked, so a reader cannot
  overwrite a formula and send the result on.