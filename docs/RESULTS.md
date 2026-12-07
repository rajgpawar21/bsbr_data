# Results (n = 20 firms, 140 indicators, FY2020-21 to FY2024-25)

Source files: `../results/logs/5_verify_indicator_scores.log`, `../results/logs/6_verify_statistics.log`, `../results/analysis/brsr_analysis_report.txt`, `../results/scored_workbooks/`. All numbers reproduce with `bash run_all.sh` (from the repository root)`.

## 1. Mean total disclosure score by year (% of 140 points)
| Year | Mean | SD | Min–Max | Change |
|---|---|---|---|---|
| FY21 | 19.3 | 8.0 | 0–39 | – |
| FY22 | 30.2 | 24.6 | 0–99 | +10.8 |
| FY23 | 84.2 | 13.9 | 69–100 | +54.0 |
| FY24 | 84.2 | 13.6 | 69–100 | +0.0 |
| FY25 | 86.7 | 13.1 | 69–100 | +2.5 |

Total rise 67.4 points; 54.0 of them (80%) fall in FY22→FY23, the year BRSR became mandatory for the top 1000 firms.

## 2. Mean indicator score (0–1) by indicator type
| Type (n) | FY21 | FY22 | FY23 | FY24 | FY25 |
|---|---|---|---|---|---|
| General (24) | 0.49 | 0.58 | 1.00 | 1.00 | 1.00 |
| Process (12) | 0.45 | 0.57 | 0.99 | 1.00 | 1.00 |
| Essential (65) | 0.12 | 0.25 | 0.95 | 0.95 | 0.95 |
| Leadership (39) | 0.06 | 0.13 | 0.51 | 0.52 | 0.60 |

## 3. Principle-wise subsections (mean 0–1)
| Subsection | FY21 | FY22 | FY23 | FY24 | FY25 | Change FY22→25 |
|---|---|---|---|---|---|---|
| P1 Governance | 0.12 | 0.24 | 0.88 | 0.88 | 0.90 | +0.66 |
| P3 Employee well-being | 0.03 | 0.15 | 0.85 | 0.86 | 0.89 | +0.74 |
| P5 Human rights | 0.12 | 0.22 | 0.82 | 0.83 | 0.87 | +0.65 |
| P7 Policy advocacy | 0.57 | 0.63 | 0.83 | 0.82 | 0.86 | +0.22 |
| P4 Stakeholders | 0.23 | 0.33 | 0.67 | 0.70 | 0.79 | +0.46 |
| P9 Consumer value | 0.17 | 0.26 | 0.78 | 0.75 | 0.79 | +0.53 |
| P6 Environment | 0.05 | 0.18 | 0.76 | 0.76 | 0.77 | +0.59 |
| P2 Product safety | 0.04 | 0.15 | 0.72 | 0.72 | 0.76 | +0.61 |
| P8 Inclusive growth | 0.02 | 0.12 | 0.68 | 0.69 | 0.74 | +0.62 |

General/process subsections (A and B) reach 1.00 by FY23.

## 4. By market-cap class (mean total %)
| Class (n) | FY21 | FY22 | FY23 | FY24 | FY25 |
|---|---|---|---|---|---|
| Large (8) | 20.4 | 47.5 | 90.4 | 92.8 | 93.3 |
| Mid (2) | 20.4 | 20.4 | 77.5 | 77.1 | 81.1 |
| Small (10) | 18.3 | 18.3 | 80.6 | 78.8 | 82.6 |

FY25 Leadership score: Large 81.7%, Mid 42.3%, Small 46.7%.

## 5. Correlations with firm characteristics (n = 20)
| Predictor | Target | Pearson r | p | 95% CI | Spearman ρ | p |
|---|---|---|---|---|---|---|
| ln(Revenue) | FY22 total | 0.54 | 0.014 | 0.12 – 0.79 | 0.58 | 0.007 |
| Market cap | FY22 total | 0.57 | 0.009 | 0.17 – 0.81 | 0.68 | 0.001 |
| MNC | FY22 total | −0.20 | 0.39 | −0.59 – 0.26 | −0.01 | 0.96 |
| ln(Revenue) | FY25 total | 0.30 | 0.20 | −0.17 – 0.65 | 0.31 | 0.19 |
| Market cap | FY25 total | 0.39 | 0.090 | −0.06 – 0.71 | 0.28 | 0.23 |
| MNC | FY25 total | 0.13 | 0.59 | −0.33 – 0.54 | 0.11 | 0.64 |
| ln(Revenue) | FY25 Leadership | 0.31 | 0.18 | −0.15 – 0.66 | 0.39 | 0.094 |
| Market cap | FY25 Leadership | 0.41 | 0.073 | −0.04 – 0.72 | 0.34 | 0.14 |
| MNC | FY25 Leadership | 0.15 | 0.54 | −0.32 – 0.55 | 0.08 | 0.73 |
| ln(Revenue) | Gain FY21→25 | 0.28 | 0.23 | −0.18 – 0.65 | 0.31 | 0.19 |
| Market cap | Gain FY21→25 | 0.28 | 0.23 | −0.18 – 0.64 | 0.26 | 0.26 |
| MNC | Gain FY21→25 | 0.02 | 0.94 | −0.43 – 0.46 | −0.01 | 0.97 |

Tests run: 12 Pearson + 12 Spearman + 12 Kruskal–Wallis = 36 (the paper reports a subset).

## 6. Kruskal–Wallis group comparisons (H, p)
| Target | By market cap | By MNC | By business type |
|---|---|---|---|
| FY22 total | 9.07, 0.011 | 0.00, 0.96 | 3.73, 0.44 |
| FY25 total | 2.48, 0.29 | 0.24, 0.63 | 4.75, 0.31 |
| FY25 Leadership | 3.36, 0.19 | 0.13, 0.72 | 5.79, 0.22 |
| Gain FY21→25 | 1.83, 0.40 | 0.00, 0.96 | 6.49, 0.17 |

Group means, FY25 Leadership: Large 81.7%, Mid 42.3%, Small 46.7%; MNC (5 firms) 70.3% vs domestic (15 firms) 56.9%.

## 7. Joint OLS (each target on ln(revenue), MNC, market-cap class)
Supplementary only; the paper does not report it. R² = 0.15 (FY25 total), 0.17 (FY25 Leadership), 0.48 (FY22 total), 0.09 (gain). For FY22 total the market-cap coefficient is significant at 5% (p = 0.046) and the MNC coefficient is negative and marginal (p = 0.064); nothing else is significant. Full output in `../results/analysis/brsr_analysis_report.txt`.

## 8. Sensitivity analyses
- **Early adopters excluded (ITC, Dabur, AWL; n = 17)**: FY22 correlations fall to r = 0.34 (revenue, p = 0.18) and 0.46 (market cap, p = 0.063); Spearman ρ = 0.36 (p = 0.16) and 0.53 (p = 0.027). FY22 mean 20.7%, FY23 mean 83.2%.
- **Blank cells excluded**: FY21 mean 21.5% (18 firms), FY22 mean 31.7% (19 firms); FY22→FY23 rise 52.5 points instead of 54.0.
- **Blank cells**: AWL FY21; Bikaji Foods FY21 and FY22 (3 of 100 firm-years).

## 9. FY25 clusters
- Lower-left: 7 firms with totals of 69–71% and Leadership below 15%.
- Intermediate: 3 firms (VBL, Jubilant, KRBL) with totals of 84–92% and Leadership 44–77%.
- Upper-right: 10 firms with totals of 96–100% and Leadership of about 90–100%.
- Medians: total 94.3%, Leadership 83.3%.

## 10. Per-firm scores
See `../results/logs/5_verify_indicator_scores.log` and `../results/verification/total_scores_pct.csv`, `../results/verification/leadership_scores_pct.csv`.
