#!/usr/bin/env bash
# Reproduces every result from the raw data.  Usage: bash run_all.sh
# Requires: python3 with pandas numpy scipy matplotlib seaborn openpyxl statsmodels
set -euo pipefail
ROOT="$(cd "$(dirname "$0")" && pwd)"
W="$ROOT/_work"; rm -rf "$W"; mkdir -p "$W"
cp "$ROOT"/code/{beautify_disclosure,score_disclosure,brsr_correlation_analysis,trend_analysis}.py "$W"/
cp "$ROOT"/data/*.xlsx "$W"/
cd "$W"
mkdir -p "$ROOT/results/logs"
python3 beautify_disclosure.py        | tee "$ROOT/results/logs/1_beautify.log"
python3 score_disclosure.py           | tee "$ROOT/results/logs/2_score.log"
python3 brsr_correlation_analysis.py  | tee "$ROOT/results/logs/3_correlation.log"
python3 trend_analysis.py             | tee "$ROOT/results/logs/4_trend.log"
mkdir -p "$ROOT/results/scored_workbooks" "$ROOT/results/analysis" "$ROOT/results/figures/correlation"
cp Scored_Output/*.xlsx "$ROOT/results/scored_workbooks/"
cp Analysis_Output/brsr_analysis_report.txt Analysis_Output/brsr_analysis_output.xlsx "$ROOT/results/analysis/"
cp Analysis_Output/*.png "$ROOT/results/figures/correlation/"
rm -rf "$ROOT/results/figures/trend"; cp -r Result "$ROOT/results/figures/trend"
cd "$ROOT"; rm -rf "$W"
python3 code/verify_indicator_scores.py > results/logs/5_verify_indicator_scores.log
python3 code/verify_statistics.py       > results/logs/6_verify_statistics.log
echo "Done. See results/."
