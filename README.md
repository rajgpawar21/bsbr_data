# Data, code and results: mapping corporate sustainability disclosures in the Indian food industry

Supporting material for the article "Mapping corporate sustainability disclosures in the Indian food industry" (Discover Sustainability). It contains the raw data, the code that produces every table and figure, and the outputs.

## Layout
| Folder | Content |
|---|---|
| `data/` | `Indicator_data_of_food_companies.xlsx`: one sheet per company (20), 140 BRSR indicators coded for FY 2020-21 to FY 2024-25. `firm_data.xlsx`: firm characteristics (ticker, name, HQ, revenue FY21-FY25 in INR crore, market-cap class, business type, MNC flag). |
| `code/` | `beautify_disclosure.py` and `score_disclosure.py` (scoring), `brsr_correlation_analysis.py` (correlations, group tests, OLS, figures), `trend_analysis.py` (trend charts), `verify_indicator_scores.py` and `verify_statistics.py` (independent re-computation from the raw workbooks). |
| `results/` | `analysis/` statistical report and workbook; `scored_workbooks/` scored indicator sheets; `verification/` score tables; `figures/` correlation figures and trend charts; `logs/` console output of each step. |
| `docs/` | `METHODOLOGY.md` (scoring and analysis steps) and `RESULTS.md` (summary of results). |

## Scoring
Yes = 1, Partial = 0.5, No = 0; a blank cell (no filing for that year) is not scored. Total % = sum of scores / 140; Leadership % = sum over the 39 Leadership indicators / 39.

## Data sources
Revenue from NSE/BSE annual-report filings (FY21-FY25). Market-cap class per NSE definitions. Data compiled in March 2026.

## Reproduce
```
pip install pandas numpy scipy matplotlib seaborn openpyxl statsmodels
bash run_all.sh
```
The script rebuilds everything in `results/` from the files in `data/`.
