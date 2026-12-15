#!/usr/bin/env sh
# One-click monthly working-hours report (Mac / Linux)
#   ./run_month.sh 2026-03                       -> output/March 2026/
#   ./run_month.sh 2026-03 --out sample-output
cd "$(dirname "$0")" || exit 1
MONTH="$1"
if [ -z "$MONTH" ]; then printf "Which month? (e.g. 2026-03): "; read -r MONTH; else shift; fi
python3 tools/run_month.py "$MONTH" "$@"
