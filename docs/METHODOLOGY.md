# Methodology

How the data were built, scored and analysed. Code for every step is in `code/`; one command (`bash run_all.sh`) reproduces everything.

## 1. Sample
- 20 listed Indian food and beverage firms (`data/firm_data.xlsx`, sheet `Firm_Characteristics`).
- Firm attributes: revenue FY21–FY25, market-cap class per year (Large/Mid/Small), business type (8 groups), MNC flag (1/0).
- Predictors used in the analysis: ln(FY25 revenue), FY25 market-cap class coded Small=0, Mid=1, Large=2, MNC status.

## 2. Disclosure index (`data/Indicator_data_of_food_companies.xlsx`)
- One sheet per firm (20) plus a `COUNT ` sheet that is skipped.
- 140 BRSR indicators per firm per year, FY2020-21 to FY2024-25 (5 years, so 14,000 indicator-year cells in all).
- Indicator types: General 24, Process 12, Essential 65, Leadership 39.
- Sections: A 24, B 12, C 102 (two Leadership rows have a blank Section cell in the workbook; the C total should be 104).
- 19 subsections: ten general/process groups and the nine NGRBC principles P1–P9.
- Each cell has a Disclosure status (Yes / No) and an Information status (Complete / Partial).

## 3. Scoring (`beautify_disclosure.py` → `score_disclosure.py`)
| Coding | Score |
|---|---|
| Disclosure = Yes, information complete | 1 |
| Disclosure = Yes, information Partial | 0.5 |
| Disclosure = No | 0 |
| Blank (no filing for that year) | not scored; contributes 0 to the total |

- Total score (%) = sum of indicator scores / 140 × 100. Leadership score (%) = sum over the 39 Leadership indicators / 39 × 100.
- Equal weights, as in most disclosure-index work (Marston & Shrives, 1991).
- Blank cells: An N/A is not a No, but a firm that did not file cannot score; the paper scores them 0 and shows a sensitivity analysis that drops them (`verify_statistics.py`).
- FY21–FY22 are pre-BRSR. Their scores come from BRR content mapped onto BRSR items, so they are not strictly comparable with FY23–FY25 (stated as a limitation throughout the paper).

## 4. Statistical analysis (`brsr_correlation_analysis.py`, re-checked by `verify_statistics.py`)
- **Correlations**: Pearson r (with Fisher-z 95% CI) and Spearman ρ, for 3 predictors × 4 targets (FY25 total, FY25 Leadership, FY22 total, FY21→FY25 gain).
- **Group comparisons**: Kruskal–Wallis H for market-cap class, MNC status, and business type. Chosen over ANOVA because group sizes are tiny and unequal (8/2/10) and scores are bounded.
- **OLS**: each target on ln(revenue) + MNC + market-cap class, as a joint check.
- **Sensitivity analyses**: (a) drop the three early adopters (ITC, Dabur, AWL); (b) drop blank-filing cells instead of scoring 0.
- **Power**: with n = 20, power to detect a true r of 0.3 / 0.4 / 0.5 / 0.59 is about 25% / 42% / 62% / 80% (two-sided α = 0.05, Fisher z). Non-significant results are therefore inconclusive, not evidence of no effect.
- All analyses are exploratory and descriptive; no causal claims are made.

## 5. Pipeline
```
data/Indicator_data_of_food_companies.xlsx
   └─ beautify_disclosure.py ──► Food_Companies_Beautified.xlsx
         └─ score_disclosure.py ──► Food_Companies_Disclosure_Scores.xlsx
               ├─ brsr_correlation_analysis.py (+ firm_data.xlsx) ──► report, xlsx, 6 figures
               └─ trend_analysis.py ──► 20 trend charts
data/*.xlsx ─► verify_indicator_scores.py, verify_statistics.py   (independent re-computation)
```

## 6. Independent verification
`verify_indicator_scores.py` and `verify_statistics.py` rebuild the scores and every number quoted in the paper directly from the raw workbooks, without using the pipeline scripts. Their logs (`05_results/logs/5_*.log`, `6_*.log`) match the pipeline output.

## Data provenance, coding and tests
- Firm data (revenue FY21-FY25, market-cap class, MNC flag) were compiled in March 2026 from NSE/BSE annual-report filings; market-cap classes follow NSE definitions.
- All 100 firm-year sheets (140 indicators each) were coded by one coder; there is no inter-coder agreement check.
- The correlation script runs 36 tests: 12 Pearson, 12 Spearman (three predictors x four targets) and 12 Kruskal-Wallis (three grouping variables x four targets), plus supplementary OLS models.
