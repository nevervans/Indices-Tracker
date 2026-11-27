#!/usr/bin/env bash
# Local one-shot: refresh the cache, rebuild the workbook.
# Always `git pull` before this and `git push` after - the history cache is
# shared state between this machine, Codespaces and the Actions runner.
set -euo pipefail
cd "$(dirname "$0")"

python refresh_history_v2.py --config indices_config_v3.csv
python build_tracker_v4.py \
    --config indices_config_v3.csv \
    --history-dir history \
    --output output/CA_Equity_Markets_Tracker.xlsx

echo "Built output/CA_Equity_Markets_Tracker.xlsx"