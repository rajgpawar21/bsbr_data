"""
BRSR Disclosure Score — Correlation & Regression Analysis  (v2)
===============================================================
Reads firm characteristics from firm_data.xlsx (same folder as script),
and disclosure scores from Scored_Output/Food_Companies_Disclosure_Scores.xlsx.

Four dependent variables are analysed side-by-side:
  1. FY25 Total Score (%)
  2. FY25 Leadership Score (%) — from individual FY tabs
  3. Pre-mandate score FY22 (%)
  4. Score gain FY21 → FY25 (pp)

Usage
-----
    python3 brsr_correlation_analysis.py

Dependencies
------------
    pip install pandas openpyxl scipy matplotlib seaborn statsmodels

Output (written to Analysis_Output/ subfolder)
----------------------------------------------
    fig1_correlation_heatmap.png
    fig2_correlation_by_target.png
    fig3_scatter_matrix.png
    fig4_group_boxplots.png
    fig5_trajectories_by_cap.png
    fig6_leadership_vs_total.png
    brsr_analysis_report.txt
    brsr_analysis_output.xlsx
"""

import os, sys, warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.gridspec as gridspec
from matplotlib.lines import Line2D
import matplotlib.ticker as mticker
import seaborn as sns
from scipy import stats

try:
    import statsmodels.formula.api as smf
    HAS_SM = True
except ImportError:
    HAS_SM = False
    warnings.warn("statsmodels not found — pip install statsmodels. Falling back to scipy.")

# ── matplotlib style ─────────────────────────────────────────────────────────
plt.rcParams.update({
    "font.family":        "sans-serif",
    "axes.titlesize":     10,
    "axes.titleweight":   "bold",
    "axes.labelsize":     9,
    "xtick.labelsize":    8,
    "ytick.labelsize":    8,
    "legend.fontsize":    8,
    "legend.title_fontsize": 8,
    "legend.framealpha":  0.92,
    "legend.edgecolor":   "#cccccc",
    "axes.spines.top":    False,
    "axes.spines.right":  False,
    "axes.grid":          True,
    "grid.alpha":         0.25,
    "grid.linewidth":     0.5,
    "figure.dpi":         150,
    "savefig.dpi":        300,
    "savefig.bbox":       "tight",
    "savefig.pad_inches": 0.2,
})

# ── palette ──────────────────────────────────────────────────────────────────
CAP_COLOR  = {"Large": "#3B6D11", "Mid": "#BA7517", "Small": "#A32D2D"}
MNC_COLOR  = {0: "#5DCAA5", 1: "#378ADD"}
TGT_COLOR  = ["#2E4057", "#1D9E75", "#D85A30", "#7F77DD"]
TGT_LABELS = ["FY25 Total Score (%)", "FY25 Leadership Score (%)",
              "Pre-mandate Score FY22 (%)", "Score Gain FY21→FY25 (pp)"]

# ─────────────────────────────────────────────────────────────────────────────
#  FILE PATHS
# ─────────────────────────────────────────────────────────────────────────────
SCRIPT_DIR   = os.path.dirname(os.path.abspath(__file__))
FIRM_FILE    = os.path.join(SCRIPT_DIR, "firm_data.xlsx")
SCORE_FILE   = os.path.join(SCRIPT_DIR, "Scored_Output",
                             "Food_Companies_Disclosure_Scores.xlsx")
OUT_DIR      = os.path.join(SCRIPT_DIR, "Analysis_Output")
FYS          = ["FY 2020-21", "FY 2021-22", "FY 2022-23",
                "FY 2023-24", "FY 2024-25"]
FY_SHORT     = ["FY21", "FY22", "FY23", "FY24", "FY25"]
FY_TAB_MAP   = {"FY 2020-21": "FY21", "FY 2021-22": "FY22",
                "FY 2022-23": "FY23", "FY 2023-24": "FY24", "FY 2024-25": "FY25"}

# ─────────────────────────────────────────────────────────────────────────────
#  1. LOAD FIRM DATA
# ─────────────────────────────────────────────────────────────────────────────

def load_firm_data() -> pd.DataFrame:
    if not os.path.exists(FIRM_FILE):
        sys.exit(f"\n[ERROR] firm_data.xlsx not found at:\n  {FIRM_FILE}\n"
                 "Place firm_data.xlsx in the same folder as this script.\n")
    df = pd.read_excel(FIRM_FILE, sheet_name="Firm_Characteristics",
                       header=2)           # row index 2 = header row
    # strip whitespace from column names
    df.columns = [str(c).strip() for c in df.columns]

    # Rename to internal keys
    rename = {
        df.columns[0]:  "sno",
        df.columns[1]:  "ticker",
        df.columns[2]:  "full_name",
        df.columns[3]:  "hq_city",
        df.columns[4]:  "hq_state",
        df.columns[5]:  "rev_fy21",
        df.columns[6]:  "rev_fy22",
        df.columns[7]:  "rev_fy23",
        df.columns[8]:  "rev_fy24",
        df.columns[9]:  "rev_fy25",
        df.columns[10]: "biz_type",
        df.columns[11]: "cap_fy21",
        df.columns[12]: "cap_fy22",
        df.columns[13]: "cap_fy23",
        df.columns[14]: "cap_fy24",
        df.columns[15]: "cap_fy25",
        df.columns[16]: "mnc",
    }
    df.rename(columns=rename, inplace=True)
    df = df[df["ticker"].notna() & ~df["ticker"].astype(str).str.lower().str.startswith("s.no")]
    df["ticker"] = df["ticker"].astype(str).str.strip().replace({"HATSUN": "HAP", "MARICO": "Marico"})  # align ticker spellings between the two files
    df.set_index("ticker", inplace=True)
    return df


# ─────────────────────────────────────────────────────────────────────────────
#  2. LOAD DISCLOSURE SCORES (Summary tab + per-type from FY tabs)
# ─────────────────────────────────────────────────────────────────────────────

def load_scores() -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Returns:
        total_pct  — DataFrame(index=ticker, columns=FYS), total score as % of 140
        leader_pct — DataFrame(index=ticker, columns=FYS), leadership score as %
    """
    if not os.path.exists(SCORE_FILE):
        sys.exit(f"\n[ERROR] Score file not found:\n  {SCORE_FILE}\n")

    # ── Summary tab ──────────────────────────────────────────────────────────
    raw = pd.read_excel(SCORE_FILE, sheet_name="Summary", header=None)
    header_row = next(i for i, row in raw.iterrows()
                      if any(str(v).startswith("FY 2020") for v in row.values))
    raw.columns = raw.iloc[header_row]
    raw = raw.iloc[header_row + 1:].reset_index(drop=True)
    raw = raw[raw.iloc[:, 1].notna()]
    raw = raw[~raw.iloc[:, 1].astype(str).str.lower().str.startswith("average")]
    cols = list(raw.columns); cols[0] = "sno"; cols[1] = "ticker"
    raw.columns = cols
    raw["ticker"] = raw["ticker"].astype(str).str.strip()
    raw.set_index("ticker", inplace=True)
    total_pct = raw[FYS].apply(pd.to_numeric, errors="coerce") / 140 * 100

    # ── Individual FY tabs — extract Leadership rows ──────────────────────────
    wb_xl = pd.ExcelFile(SCORE_FILE)
    leader_scores = {}
    for fy_col, tab in FY_TAB_MAP.items():
        if tab not in wb_xl.sheet_names:
            continue
        ft = pd.read_excel(SCORE_FILE, sheet_name=tab, header=1)
        ft.columns = [str(c).strip() for c in ft.columns]
        lead = ft[ft["Indicator Type"].astype(str).str.strip() == "Leadership"]
        # company columns = everything after the first 5 metadata cols,
        # excluding the last 'Total' column
        comp_cols = [c for c in ft.columns[5:] if "Total" not in str(c)]
        sums = lead[comp_cols].apply(pd.to_numeric, errors="coerce").sum()
        leader_scores[fy_col] = sums  # index = ticker

    leader_df = pd.DataFrame(leader_scores)            # ticker × FY
    # max possible = 39 leadership indicators
    leader_pct = leader_df / 39 * 100

    return total_pct, leader_pct


# ─────────────────────────────────────────────────────────────────────────────
#  3. BUILD ANALYSIS DATASET
# ─────────────────────────────────────────────────────────────────────────────

def build_dataset(firm_df, total_pct, leader_pct) -> tuple[pd.DataFrame, pd.DataFrame]:
    cap_map = {"Small": 0, "Mid": 1, "Large": 2}

    # ── Cross-sectional firm frame ────────────────────────────────────────────
    fd = firm_df.copy()
    fd["score_fy25"]         = total_pct["FY 2024-25"]
    fd["score_fy22"]         = total_pct["FY 2021-22"]
    fd["score_fy21"]         = total_pct["FY 2020-21"]
    fd["score_gain"]         = fd["score_fy25"] - fd["score_fy21"]
    fd["leader_fy25"]        = leader_pct["FY 2024-25"]

    # Revenue: use FY25 as primary cross-sectional measure; also log
    fd["log_rev_fy25"]       = np.log(pd.to_numeric(fd["rev_fy25"], errors="coerce"))
    # Average log revenue across all FYs
    rev_cols = ["rev_fy21", "rev_fy22", "rev_fy23", "rev_fy24", "rev_fy25"]
    fd["log_rev_mean"]       = np.log(
        fd[rev_cols].apply(pd.to_numeric, errors="coerce").mean(axis=1))

    fd["cap_ordinal_fy25"]   = fd["cap_fy25"].map(cap_map)
    fd["cap_ordinal_mean"]   = fd[["cap_fy21","cap_fy22","cap_fy23","cap_fy24","cap_fy25"]].apply(
        lambda col: col.map(lambda x: cap_map.get(str(x).strip(), np.nan))).mean(axis=1)
    fd["mnc"]                = pd.to_numeric(fd["mnc"], errors="coerce")

    # Check cap stability
    cap_series = fd[["cap_fy21","cap_fy22","cap_fy23","cap_fy24","cap_fy25"]]
    fd["cap_stable"] = cap_series.apply(lambda r: len(set(r.dropna())) == 1, axis=1)

    # Dummies
    biz_d  = pd.get_dummies(fd["biz_type"].astype(str).str.strip(),
                             prefix="biz", drop_first=True)
    hq_d   = pd.get_dummies(fd["hq_state"].astype(str).str.strip(),
                             prefix="hq",  drop_first=True)
    fd = pd.concat([fd, biz_d, hq_d], axis=1)

    # ── Panel (long format) ───────────────────────────────────────────────────
    total_long = total_pct.reset_index().melt(
        id_vars="ticker", value_vars=FYS,
        var_name="fy", value_name="score_pct")
    total_long["fy_short"] = total_long["fy"].map(
        dict(zip(FYS, FY_SHORT)))
    total_long["year_num"] = total_long["fy"].str.extract(r"(\d{4})-").astype(int)
    total_long["post"]     = (total_long["year_num"] >= 2022).astype(int)

    panel = total_long.merge(
        fd[["hq_state","biz_type","cap_fy25","mnc",
            "log_rev_fy25","cap_ordinal_fy25"]].rename(
            columns={"cap_fy25": "cap_class"}),
        left_on="ticker", right_index=True, how="left")

    # Add leadership score to panel
    leader_fy_cols = [c for c in FYS if c in leader_pct.columns]
    leader_long = leader_pct[leader_fy_cols].reset_index().rename(
        columns={"index": "ticker"})
    # handle case where reset_index already named it correctly
    if "ticker" not in leader_long.columns:
        leader_long.columns = ["ticker"] + leader_fy_cols
    leader_long = leader_long.melt(
        id_vars="ticker", value_vars=leader_fy_cols,
        var_name="fy", value_name="leader_pct")
    panel = panel.merge(leader_long, on=["ticker","fy"], how="left")

    return fd, panel


# ─────────────────────────────────────────────────────────────────────────────
#  4. CORRELATION ANALYSIS — FOUR TARGETS
# ─────────────────────────────────────────────────────────────────────────────

TARGETS = [
    ("score_fy25",  "FY25 Total Score (%)"),
    ("leader_fy25", "FY25 Leadership Score (%)"),
    ("score_fy22",  "Pre-mandate Score FY22 (%)"),
    ("score_gain",  "Score Gain FY21→FY25 (pp)"),
]

PREDICTORS = [
    ("log_rev_fy25",      "ln(Revenue FY25)"),
    ("cap_ordinal_fy25",  "Market Cap (ordinal)"),
    ("mnc",               "MNC Status"),
]


def _sig_stars(p):
    if p < 0.01: return "***"
    if p < 0.05: return "**"
    if p < 0.10: return "*"
    return "ns"


def run_correlations(fd: pd.DataFrame) -> pd.DataFrame:
    records = []
    for pcol, plabel in PREDICTORS:
        for tcol, tlabel in TARGETS:
            x = pd.to_numeric(fd[pcol], errors="coerce")
            y = pd.to_numeric(fd[tcol], errors="coerce")
            common = x.dropna().index.intersection(y.dropna().index)
            xc, yc = x.loc[common], y.loc[common]
            if len(xc) < 5:
                continue
            rp, pp = stats.pearsonr(xc, yc)
            rs, ps = stats.spearmanr(xc, yc)
            records.append({
                "Predictor":    plabel,
                "Target":       tlabel,
                "Pearson r":    round(rp, 3),
                "Pearson p":    round(pp, 4),
                "★ Pearson":    _sig_stars(pp),
                "Spearman ρ":   round(rs, 3),
                "Spearman p":   round(ps, 4),
                "★ Spearman":   _sig_stars(ps),
                "n":            len(xc),
            })
    return pd.DataFrame(records)


def run_fy_correlations(total_pct, leader_pct, firm_df) -> pd.DataFrame:
    """Pearson r per FY for each predictor × (total score, leadership score)."""
    cap_map = {"Small": 0, "Mid": 1, "Large": 2}
    records = []
    for fy in FYS:
        cap_col = "cap_" + FY_TAB_MAP[fy].lower()
        rev_col = "rev_" + FY_TAB_MAP[fy].lower()
        preds = {
            "ln(Revenue)":    np.log(pd.to_numeric(firm_df[rev_col],  errors="coerce")),
            "Market Cap":     firm_df[cap_col].map(cap_map).astype(float),
            "MNC Status":     pd.to_numeric(firm_df["mnc"], errors="coerce"),
        }
        for score_type, scores in [("Total", total_pct), ("Leadership", leader_pct)]:
            if fy not in scores.columns:
                continue
            y = scores[fy]
            for pname, x in preds.items():
                common = x.dropna().index.intersection(y.dropna().index)
                xc, yc = x.loc[common], y.loc[common]
                if len(xc) < 5:
                    continue
                r, p = stats.pearsonr(xc, yc)
                records.append({"FY": FY_TAB_MAP[fy], "Score Type": score_type,
                                 "Predictor": pname,
                                 "Pearson r": round(r, 3),
                                 "p-value":   round(p, 4),
                                 "sig":       _sig_stars(p)})
    return pd.DataFrame(records)


def run_group_tests(fd: pd.DataFrame) -> pd.DataFrame:
    records = []
    cap_map = {"Small": 0, "Mid": 1, "Large": 2}

    def _kw(groups_dict, var, target_col, target_label):
        groups = [v.dropna().values for v in groups_dict.values() if len(v.dropna()) >= 2]
        if len(groups) < 2:
            return
        H, p = stats.kruskal(*groups)
        means = {k: round(v.mean(), 1) for k, v in groups_dict.items() if len(v.dropna()) >= 1}
        records.append({"Variable": var, "Target": target_label,
                        "Group means": str(means),
                        "H-statistic": round(H, 3),
                        "p-value":     round(p, 4),
                        "Sig":         _sig_stars(p)})

    for tcol, tlabel in TARGETS:
        y = pd.to_numeric(fd[tcol], errors="coerce")
        # Cap class
        _kw({k: y[fd["cap_fy25"] == k] for k in ["Small","Mid","Large"]},
            "Market Cap Class", tcol, tlabel)
        # MNC
        _kw({0: y[fd["mnc"] == 0], 1: y[fd["mnc"] == 1]},
            "MNC Status", tcol, tlabel)
        # Business type
        _kw({k: y[fd["biz_type"].astype(str).str.strip() == k]
             for k in fd["biz_type"].astype(str).str.strip().unique()},
            "Business Type", tcol, tlabel)

    return pd.DataFrame(records)


def _to_numeric_or_keep(col):
    # Replacement for pd.to_numeric(..., errors="ignore"), which newer pandas rejects
    try:
        return pd.to_numeric(col)
    except (ValueError, TypeError):
        return col


def run_regressions(fd: pd.DataFrame) -> dict:
    results = {}
    if not HAS_SM:
        # Fallback scipy
        for tcol, tlabel in TARGETS:
            block = []
            for pcol, plabel in PREDICTORS:
                x = pd.to_numeric(fd[pcol], errors="coerce")
                y = pd.to_numeric(fd[tcol], errors="coerce")
                c = x.dropna().index.intersection(y.dropna().index)
                if len(c) < 5: continue
                sl, ic, r, p, se = stats.linregress(x[c], y[c])
                block.append(f"  {plabel:<30}  β={sl:+.3f}  R²={r**2:.3f}  p={p:.4f}  {_sig_stars(p)}")
            results[f"Target: {tlabel}"] = "\n".join(block)
        return results

    for tcol, tlabel in TARGETS:
        col_safe = tcol  # statsmodels formula uses col name
        try:
            m = smf.ols(
                f"{col_safe} ~ log_rev_fy25 + mnc + cap_ordinal_fy25",
                data=fd.apply(_to_numeric_or_keep)
            ).fit()
            results[f"Target: {tlabel}"] = m.summary().as_text()
        except Exception as e:
            results[f"Target: {tlabel}"] = f"[Error: {e}]"
    return results


# ─────────────────────────────────────────────────────────────────────────────
#  5. VERDICT TABLE
# ─────────────────────────────────────────────────────────────────────────────

def build_verdict(corr_df: pd.DataFrame) -> pd.DataFrame:
    def verdict(p, r):
        if   p < 0.01 and abs(r) >= 0.50: return "★★★  Highly significant, strong effect"
        elif p < 0.05 and abs(r) >= 0.30: return "★★   Significant, moderate effect"
        elif p < 0.05:                     return "★    Significant, small effect"
        elif p < 0.10:                     return "◑    Marginal (p<0.10)"
        else:                              return "○    Not significant"

    df = corr_df.copy()
    df["Direction"] = df["Pearson r"].apply(lambda r: "Positive" if r > 0 else "Negative")
    df["Verdict"]   = df.apply(lambda row: verdict(row["Pearson p"], row["Pearson r"]), axis=1)
    return df[["Predictor","Target","Pearson r","Pearson p","★ Pearson",
               "Spearman ρ","Spearman p","★ Spearman","Direction","Verdict"]]


# ─────────────────────────────────────────────────────────────────────────────
#  6. PUBLICATION-READY FIGURES
# ─────────────────────────────────────────────────────────────────────────────

def _add_sig_label(ax, p, x, y, offset=2):
    """Annotate a bar with significance stars."""
    stars = _sig_stars(p)
    if stars != "ns":
        ax.text(x, y + offset, stars, ha="center", va="bottom",
                fontsize=8, fontweight="bold", color="#2E4057")


def fig1_corr_heatmap(fd: pd.DataFrame, out_dir: str):
    """Full correlation matrix heat-map."""
    cols = {
        "log_rev_fy25":     "ln(Revenue)",
        "cap_ordinal_fy25": "Market Cap",
        "mnc":              "MNC Status",
        "score_fy21":       "Score FY21",
        "score_fy22":       "Score FY22",
        "score_fy25":       "Score FY25",
        "leader_fy25":      "Leadership FY25",
        "score_gain":       "Score Gain",
    }
    sub = fd[[c for c in cols if c in fd.columns]].apply(pd.to_numeric, errors="coerce")
    sub.columns = [cols[c] for c in sub.columns]
    corr_m = sub.corr()

    fig, ax = plt.subplots(figsize=(8, 6.2))
    mask = np.triu(np.ones_like(corr_m, dtype=bool), k=1)
    sns.heatmap(
        corr_m, annot=True, fmt=".2f", cmap="RdYlGn",
        vmin=-1, vmax=1, center=0, mask=mask, ax=ax,
        linewidths=0.5, linecolor="#e8e8e8",
        cbar_kws={"shrink": 0.65, "label": "Pearson r",
                  "pad": 0.02},
        annot_kws={"size": 8.5},
    )
    ax.set_title(
        "Pearson Correlation Matrix — Firm Characteristics\n"
        "and BRSR Disclosure Score Measures  (n = 20)",
        fontsize=10, fontweight="bold", pad=12, loc="left"
    )
    ax.tick_params(axis="both", labelsize=8)
    ax.set_xticklabels(ax.get_xticklabels(), rotation=35, ha="right", fontsize=8)
    ax.set_yticklabels(ax.get_yticklabels(), rotation=0, fontsize=8)
    plt.tight_layout()
    fig.savefig(os.path.join(out_dir, "fig1_correlation_heatmap.png"))
    plt.close(fig)
    print("  [fig1] correlation heatmap")


def fig2_corr_by_target(corr_df: pd.DataFrame, out_dir: str):
    """Grouped bar chart of Pearson r across 4 targets for each predictor.
    Legend placed below the x-axis labels."""
    tgt_short = ["FY25 Total", "FY25 Leadership", "Pre-mandate FY22", "Score Gain"]
    n_pred = len(PREDICTORS)
    n_tgt  = len(TARGETS)
    x      = np.arange(n_pred)
    w      = 0.17
    offsets = np.linspace(-(n_tgt - 1) / 2 * w, (n_tgt - 1) / 2 * w, n_tgt)
    plabs   = [l for _, l in PREDICTORS]

    fig, ax = plt.subplots(figsize=(8.5, 5.2))
    ax.axhline(0, color="black", linewidth=0.8, zorder=1)

    bars_all = []
    for i, (tcol, tlabel) in enumerate(TARGETS):
        bars_r, bars_p = [], []
        for pcol, _ in PREDICTORS:
            row = corr_df[
                (corr_df["Predictor"].str.contains(
                    "Revenue" if "rev" in pcol else
                    "Cap"     if "cap" in pcol else "MNC")) &
                (corr_df["Target"] == tlabel)
            ]
            if len(row):
                bars_r.append(row.iloc[0]["Pearson r"])
                bars_p.append(row.iloc[0]["Pearson p"])
            else:
                bars_r.append(0); bars_p.append(1)

        rects = ax.bar(x + offsets[i], bars_r, w,
                       color=TGT_COLOR[i], alpha=0.84,
                       label=tgt_short[i], zorder=3,
                       edgecolor="white", linewidth=0.4)
        bars_all.append(rects)

        for xi, (r_val, p_val) in zip(x + offsets[i], zip(bars_r, bars_p)):
            stars = _sig_stars(p_val)
            if stars != "ns":
                ypos = r_val + (0.018 if r_val >= 0 else -0.05)
                ax.text(xi, ypos, stars,
                        ha="center", va="bottom",
                        fontsize=8, fontweight="bold", color="#333333")

    ax.set_xticks(x)
    ax.set_xticklabels(plabs, fontsize=9)
    ax.set_ylabel("Pearson r", fontsize=9)
    ax.set_ylim(-0.60, 0.90)
    ax.yaxis.set_major_locator(mticker.MultipleLocator(0.2))
    ax.set_title(
        "Pearson Correlation Coefficients by Predictor and Target Variable\n"
        "(*** p<0.01,  ** p<0.05,  * p<0.10;   n = 20)",
        fontsize=10, fontweight="bold", pad=8, loc="left"
    )
    # ── Legend BELOW x-axis labels ────────────────────────────────────────────
    ax.legend(
        title="Target variable", ncol=4,
        bbox_to_anchor=(0.5, -0.18), loc="upper center",
        frameon=True, edgecolor="#cccccc",
        borderaxespad=0,
    )
    plt.tight_layout()
    # Extra bottom space so legend clears the x-axis tick labels
    fig.subplots_adjust(bottom=0.20)
    fig.savefig(os.path.join(out_dir, "fig2_correlation_by_target.png"))
    plt.close(fig)
    print("  [fig2] correlation by target")


def fig3_scatter_matrix(fd: pd.DataFrame, out_dir: str):
    """3 predictors × 4 targets = 12-panel scatter grid.
    Stats (r, p) placed in the margin between the panel title and the
    plot border — never inside the data area."""
    pred_cols   = [p[0] for p in PREDICTORS]
    pred_labels = [p[1] for p in PREDICTORS]

    fig, axes = plt.subplots(
        len(pred_cols), len(TARGETS),
        figsize=(14, 10.0), sharex="row",
        gridspec_kw={"hspace": 0.55, "wspace": 0.22},
    )

    for row_i, (pcol, plabel) in enumerate(zip(pred_cols, pred_labels)):
        x_all = pd.to_numeric(fd[pcol], errors="coerce")
        for col_j, (tcol, tlabel) in enumerate(TARGETS):
            ax    = axes[row_i][col_j]
            y_all = pd.to_numeric(fd[tcol], errors="coerce")
            common = x_all.dropna().index.intersection(y_all.dropna().index)
            xc, yc = x_all.loc[common], y_all.loc[common]

            # scatter coloured by cap class
            for cap, grp_idx in fd.loc[common].groupby("cap_fy25").groups.items():
                ax.scatter(xc.loc[grp_idx], yc.loc[grp_idx],
                           color=CAP_COLOR.get(str(cap), "#888888"),
                           s=40, edgecolors="white", linewidths=0.4,
                           zorder=3, alpha=0.9)

            # trend line + stats in MARGIN (above spine, below title)
            r_val = p_val = None
            if len(xc) > 2:
                m, b, r_val, p_val, _ = stats.linregress(xc, yc)
                xr = np.linspace(xc.min(), xc.max(), 100)
                ax.plot(xr, m * xr + b, color="#444444", linewidth=1.1,
                        linestyle="--", zorder=4)

            # ── Column title: top row only, with extra pad to clear stats ──
            if row_i == 0:
                ax.set_title(tlabel, fontsize=8.5, fontweight="bold", pad=20)

            # ── Stats text: every panel, bottom-anchored at top spine ────────
            if r_val is not None:
                stars = _sig_stars(p_val)
                stat_str = f"r = {r_val:.2f},  p = {p_val:.3f}"
                if stars != "ns":
                    stat_str += f"  {stars}"
                ax.text(
                    0.5, 1.0, stat_str,
                    transform=ax.transAxes,
                    ha="center", va="bottom",
                    fontsize=7.5, color="#444444",
                    clip_on=False,
                )

            ax.set_ylabel(plabel if col_j == 0 else "", fontsize=8.5)
            ax.tick_params(labelsize=7.5)
            ax.grid(alpha=0.18)

    # Shared legend below all panels
    handles = [Line2D([0], [0], marker="o", color="w",
                      markerfacecolor=CAP_COLOR[k],
                      markersize=8, label=k)
               for k in ["Large", "Mid", "Small"]]
    fig.legend(
        handles=handles, title="Market cap class",
        ncol=3, loc="lower center",
        bbox_to_anchor=(0.5, 0.0),
        frameon=True, edgecolor="#cccccc",
    )
    fig.suptitle(
        "Scatter Plots — Firm Characteristics vs BRSR Disclosure Measures  (n = 20)\n"
        "Dashed line: OLS trend.  Points coloured by market capitalisation class.",
        fontsize=9.5, fontweight="bold", y=1.01,
    )
    fig.subplots_adjust(bottom=0.09)
    fig.savefig(os.path.join(out_dir, "fig3_scatter_matrix.png"))
    plt.close(fig)
    print("  [fig3] scatter matrix")


def fig4_group_boxplots(fd: pd.DataFrame, out_dir: str):
    """2-row × 3-col group comparison boxplots.
    K-W stats placed in the margin between the panel title and the plot
    border — never inside the data area.  Business type labels shortened
    and rotated to avoid x-axis crowding."""

    BIZ_SHORT = {
        "Beverages":          "Beverages",
        "Diversified FMCG":   "Div. FMCG",
        "Edible Oils & Agri": "Edible Oils",
        "Packaged Foods":     "Pack. Foods",
        "Poultry & Seafood":  "Poultry",
        "QSR":                "QSR",
        "Rice & Staples":     "Rice",
        "Sugar & Ethanol":    "Sugar",
    }

    fig, axes = plt.subplots(2, 3, figsize=(13, 9.5),
                             gridspec_kw={"hspace": 0.55})
    score_targets = [
        ("score_fy25",  "FY25 Total Score (%)"),
        ("leader_fy25", "FY25 Leadership Score (%)"),
    ]

    def _kw_margin(ax, H, p, row_i, panel_title=None):
        """Place K-W stats in the margin above the plot area.
        Panel title (row_i==0 only) gets extra pad so stats fit below it."""
        stars    = _sig_stars(p)
        kw_str   = f"K-W  H = {H:.2f},  p = {p:.3f}  {stars}"
        if row_i == 0 and panel_title:
            ax.set_title(panel_title, fontsize=9.5, fontweight="bold", pad=20)
        # Stats text: bottom edge sits at the top spine of the axes
        ax.text(
            0.5, 1.0, kw_str,
            transform=ax.transAxes,
            ha="center", va="bottom",
            fontsize=7.5, color="#444444",
            clip_on=False,
        )

    for row_i, (tcol, tlabel) in enumerate(score_targets):
        y = pd.to_numeric(fd[tcol], errors="coerce")

        # ── panel A: Market Cap ──────────────────────────────────────────────
        ax = axes[row_i][0]
        order    = ["Small", "Mid", "Large"]
        groups_a = [y[fd["cap_fy25"] == k].dropna().values for k in order]
        bp = ax.boxplot(groups_a, tick_labels=order, patch_artist=True,
                        widths=0.42, medianprops={"color": "black", "linewidth": 1.5})
        for patch, key in zip(bp["boxes"], order):
            patch.set_facecolor(CAP_COLOR[key]); patch.set_alpha(0.72)
        if all(len(g) >= 2 for g in groups_a):
            H, p = stats.kruskal(*groups_a)
            _kw_margin(ax, H, p, row_i, "Market Cap Class")
        ax.set_ylabel(tlabel, fontsize=8.5)
        ax.tick_params(labelsize=8.5)

        # ── panel B: MNC Status ──────────────────────────────────────────────
        ax = axes[row_i][1]
        groups_b = [y[fd["mnc"] == v].dropna().values for v in [0, 1]]
        bp2 = ax.boxplot(groups_b, tick_labels=["Domestic", "MNC"],
                         patch_artist=True, widths=0.32,
                         medianprops={"color": "black", "linewidth": 1.5})
        for patch, c in zip(bp2["boxes"], [MNC_COLOR[0], MNC_COLOR[1]]):
            patch.set_facecolor(c); patch.set_alpha(0.72)
        if all(len(g) >= 2 for g in groups_b):
            H, p = stats.kruskal(*groups_b)
            _kw_margin(ax, H, p, row_i, "MNC Status")
        ax.set_ylabel("")
        ax.tick_params(labelsize=8.5)

        # ── panel C: Business Type ────────────────────────────────────────────
        ax = axes[row_i][2]
        biz_raw  = sorted(fd["biz_type"].astype(str).str.strip().unique())
        biz_disp = [BIZ_SHORT.get(b, b) for b in biz_raw]
        groups_c = [y[fd["biz_type"].astype(str).str.strip() == k].dropna().values
                    for k in biz_raw]
        bp3 = ax.boxplot(groups_c, tick_labels=biz_disp,
                         patch_artist=True, widths=0.48,
                         medianprops={"color": "black", "linewidth": 1.5})
        palette_c = ["#7F77DD", "#1D9E75", "#D85A30", "#BA7517",
                     "#888780", "#E24B4A", "#0F6E56", "#378ADD"]
        for patch, c in zip(bp3["boxes"], palette_c):
            patch.set_facecolor(c); patch.set_alpha(0.72)
        valid_c = [g for g in groups_c if len(g) >= 2]
        if len(valid_c) >= 2:
            H, p = stats.kruskal(*valid_c)
            _kw_margin(ax, H, p, row_i, "Business Type")
        ax.set_ylabel("")
        ax.set_xticklabels(biz_disp, rotation=45, ha="right", fontsize=8)
        ax.tick_params(axis="y", labelsize=8.5)

    for ax in axes.flat:
        ax.set_ylim(-5, 108)
        ax.yaxis.set_major_locator(mticker.MultipleLocator(20))

    fig.suptitle(
        "Group Comparisons — BRSR Disclosure Scores by Firm Characteristic\n"
        "Row 1: FY25 Total Score (%)      Row 2: FY25 Leadership Score (%)",
        fontsize=9.5, fontweight="bold", y=1.005,
    )
    plt.tight_layout()
    fig.subplots_adjust(hspace=0.55, bottom=0.12)
    fig.savefig(os.path.join(out_dir, "fig4_group_boxplots.png"))
    plt.close(fig)
    print("  [fig4] group boxplots")


def fig5_trajectories_by_cap(fd: pd.DataFrame, total_pct: pd.DataFrame,
                              out_dir: str):
    """Score trajectories faceted by cap class.
    Company legend removed from inside panels; single shared note in subtitle."""
    fy_labels = FY_SHORT
    fig, axes = plt.subplots(1, 3, figsize=(13, 5.0), sharey=True)

    for ax, cap in zip(axes, ["Large", "Mid", "Small"]):
        tickers = fd[fd["cap_fy25"] == cap].index

        for t in tickers:
            if t in total_pct.index:
                vals = total_pct.loc[t, FYS].values
                ax.plot(fy_labels, vals, "-o",
                        color=CAP_COLOR[cap], linewidth=1.0,
                        markersize=3.5, alpha=0.50, zorder=2)

        # Group mean line
        grp = total_pct.loc[total_pct.index.intersection(tickers), FYS]
        mn  = grp.mean().values
        sd  = grp.std().values
        mean_line, = ax.plot(fy_labels, mn, "k-",
                             linewidth=2.4, marker="D", markersize=5,
                             zorder=6, label="Group mean")
        ax.fill_between(fy_labels, mn - sd, mn + sd,
                        color=CAP_COLOR[cap], alpha=0.12, zorder=1)

        # Mandate vertical line
        ax.axvline(x="FY23", color="#A32D2D", linewidth=1.0,
                   linestyle=":", alpha=0.85, zorder=5)
        ax.text(2.10, 3, "Mandate", color="#A32D2D",
                fontsize=7, rotation=90, va="bottom", ha="left")

        ax.set_title(f"{cap}-cap  (n = {len(tickers)})",
                     fontsize=9.5, fontweight="bold", pad=6)
        ax.set_ylim(0, 108)
        ax.set_ylabel("Disclosure Score (% of max)", fontsize=8.5)
        ax.tick_params(axis="x", rotation=20, labelsize=8.5)
        ax.tick_params(axis="y", labelsize=8.5)
        ax.yaxis.set_major_locator(mticker.MultipleLocator(20))
        ax.grid(axis="y", alpha=0.22)

    # Single shared legend — placed below all three panels
    mean_patch = Line2D([0], [0], color="black", linewidth=2.2,
                        marker="D", markersize=5, label="Group mean")
    comp_patch = Line2D([0], [0], color="#888888", linewidth=1.0,
                        marker="o", markersize=3.5, alpha=0.55,
                        label="Individual companies")
    mandate_patch = Line2D([0], [0], color="#A32D2D", linewidth=1.0,
                           linestyle=":", label="Mandatory BRSR (FY23)")
    fig.legend(
        handles=[mean_patch, comp_patch, mandate_patch],
        ncol=3,
        loc="lower center",
        bbox_to_anchor=(0.5, -0.01),
        frameon=True, edgecolor="#cccccc",
    )

    fig.suptitle(
        "BRSR Disclosure Score Trajectories by Market Capitalisation Class\n"
        "Shaded band: group mean ± 1 SD",
        fontsize=9.5, fontweight="bold", y=1.01,
    )
    plt.tight_layout()
    fig.subplots_adjust(bottom=0.14)
    fig.savefig(os.path.join(out_dir, "fig5_trajectories_by_cap.png"))
    plt.close(fig)
    print("  [fig5] trajectories by cap class")


from adjustText import adjust_text   # <-- new import

def fig6_leadership_vs_total(fd: pd.DataFrame, out_dir: str):
    import os
    import matplotlib.pyplot as plt
    from matplotlib.lines import Line2D
    import numpy as np

    fig, ax = plt.subplots(figsize=(11, 8.5), dpi=130)

    # ── Prepare data ──────────────────────────────────────────────────────────
    plot_df = fd[[
        "score_fy25", "leader_fy25", "log_rev_fy25",
        "cap_fy25", "mnc", "full_name"
    ]].dropna().copy()

    if plot_df.empty:
        print("No data available")
        return

    # ── Bubble size scaling ───────────────────────────────────────────────────
    rev_min = plot_df["log_rev_fy25"].min()
    rev_range = plot_df["log_rev_fy25"].max() - rev_min

    plot_df["bubble_size"] = 50 + 300 * (
        (plot_df["log_rev_fy25"] - rev_min) / (rev_range + 1e-6)
    )

    # ── Medians ───────────────────────────────────────────────────────────────
    med_total = plot_df["score_fy25"].median()
    med_leader = plot_df["leader_fy25"].median()

    ax.axvline(med_total, color="gray", ls="--", lw=1, alpha=0.6)
    ax.axhline(med_leader, color="gray", ls="--", lw=1, alpha=0.6)

    # ── Scatter Plot ──────────────────────────────────────────────────────────
    for ticker, row in plot_df.iterrows():
        x, y = row["score_fy25"], row["leader_fy25"]

        color = CAP_COLOR.get(row["cap_fy25"], "#777777")
        marker = '^' if row["mnc"] == 1 else 'o'

        ax.scatter(
            x, y,
            s=row["bubble_size"],
            c=color,
            marker=marker,
            edgecolor="white",
            linewidth=0.7,
            alpha=0.95,
            zorder=3
        )

    # ── Label Placement (Collision-Free Outside) ──────────────────────────────
    right_labels = []
    left_labels = []

    for ticker, row in plot_df.iterrows():
        if row["score_fy25"] >= med_total:
            right_labels.append((ticker, row))
        else:
            left_labels.append((ticker, row))

    # Sort by Y value
    right_labels = sorted(right_labels, key=lambda x: x[1]["leader_fy25"])
    left_labels  = sorted(left_labels,  key=lambda x: x[1]["leader_fy25"])

    def place_labels(label_list, side="right"):
        spacing = 3.5
        last_y = None

        for ticker, row in label_list:
            x, y = row["score_fy25"], row["leader_fy25"]

            if last_y is None:
                y_text = y
            else:
                y_text = max(y, last_y + spacing)

            last_y = y_text

            if side == "right":
                x_text = 104
                ha = "left"
            else:
                x_text = -4
                ha = "right"

            ax.annotate(
                ticker,
                xy=(x, y),
                xytext=(x_text, y_text),
                fontsize=8.5,
                ha=ha,
                va="center",
                arrowprops=dict(
                    arrowstyle="-",
                    color="#888",
                    lw=0.8,
                    alpha=0.7
                ),
                bbox=dict(
                    facecolor="white",
                    alpha=0.95,
                    edgecolor="none",
                    pad=0.25
                ),
                zorder=10
            )

    place_labels(right_labels, "right")
    place_labels(left_labels, "left")

    # ── Axes & Limits ─────────────────────────────────────────────────────────
    ax.set_xlim(-5, 105)
    ax.set_ylim(0, 105)

    ax.set_xlabel("FY25 Total Disclosure Score (%)", fontsize=11)
    ax.set_ylabel("FY25 Leadership Score (%)", fontsize=11)

    ax.set_title(
        "FY25 Leadership vs Total Disclosure Score",
        fontsize=12,
        fontweight="bold",
        loc="left"
    )

    ax.grid(True, alpha=0.2, linestyle=":")

    # ── Quadrant Labels (Corner Placement) ────────────────────────────────────
    quad_style = dict(fontsize=9, color="#888888", alpha=0.35, ha="center")

    ax.text(25, 95, "Low total\nHigh leadership", **quad_style)
    ax.text(95, 95, "High total\nHigh leadership", **quad_style)
    ax.text(25, 10, "Low total\nLow leadership", **quad_style)
    ax.text(95, 10, "High total\nLow leadership", **quad_style)

    # ── Median Explanation ────────────────────────────────────────────────────
    ax.text(
        0.01, -0.12,
        f"Dashed lines represent median scores "
        f"(Total: {med_total:.1f}%, Leadership: {med_leader:.1f}%)",
        transform=ax.transAxes,
        fontsize=9,
        color="#555555"
    )

    # ── Legend ────────────────────────────────────────────────────────────────
    cap_handles = [
        Line2D([0], [0], marker="o", color="w",
               markerfacecolor=CAP_COLOR[k],
               markersize=10, label=f"{k} cap")
        for k in ["Large", "Mid", "Small"]
    ]

    ownership_handles = [
        Line2D([0], [0], marker="o", color="w",
               markerfacecolor="#444", markersize=9, label="Domestic"),
        Line2D([0], [0], marker="^", color="w",
               markerfacecolor="#444", markersize=9, label="MNC")
    ]

    ax.legend(
        handles=cap_handles + ownership_handles,
        title="Market Cap (Color) & Ownership (Shape)",
        loc="upper center",
        bbox_to_anchor=(0.5, -0.15),
        ncol=5,
        frameon=True
    )

    # ── Final Layout ──────────────────────────────────────────────────────────
    plt.tight_layout()
    fig.subplots_adjust(bottom=0.22)

    out_path = os.path.join(out_dir, "fig6_final_clean.png")
    fig.savefig(out_path, dpi=300, bbox_inches="tight")
    plt.close(fig)

    print(f"Saved → {out_path}")

# ─────────────────────────────────────────────────────────────────────────────
#  7. WRITE OUTPUTS
# ─────────────────────────────────────────────────────────────────────────────

def save_text_report(corr_df, verdict_df, group_df,
                     reg_results, cap_stability, out_dir):
    SEP  = "=" * 78
    sep2 = "-" * 78
    lines = [
        SEP,
        "  BRSR DISCLOSURE SCORE — CORRELATION & REGRESSION REPORT",
        "  Study: Mapping Corporate Sustainability Disclosures in the Indian Food Industry",
        "  Author: Raj Ganesh Pawar  |  IIT Kharagpur",
        SEP, "",
        "SECTION 1 — MARKET CAP STABILITY CHECK", sep2,
        cap_stability.to_string(), "",
        "SECTION 2 — PEARSON & SPEARMAN CORRELATIONS (all four targets)", sep2,
        corr_df.to_string(index=False), "",
        "SECTION 3 — VERDICT TABLE", sep2,
        "★★★ p<0.01  |  ★★ p<0.05  |  ★ p<0.10  |  ◑ p<0.10 marginal  |  ○ ns", "",
        verdict_df.to_string(index=False), "",
        "SECTION 4 — GROUP COMPARISONS (Kruskal-Wallis, all four targets)", sep2,
        group_df.to_string(index=False), "",
        "SECTION 5 — OLS REGRESSION RESULTS", sep2,
    ]
    for name, summary in reg_results.items():
        lines += [f"\n{'─'*60}", f"  {name}", f"{'─'*60}", summary]

    lines += [
        "", SEP,
        "NOTES",
        sep2,
        "• n = 20 companies. Treat p<0.10 as indicative, not merely p<0.05.",
        "• ln(Revenue) = log_e(FY25 consolidated revenue in INR crore).",
        "• Market Cap ordinal: Small=0, Mid=1, Large=2.",
        "• MNC: 1=multinational/MNC subsidiary, 0=domestic Indian firm.",
        "• FY25 Leadership Score uses only the 39 Leadership indicators (max=39).",
        "• Pre-mandate FY22 score tests heterogeneity before coercive homogenisation.",
        "• Score Gain = FY25 score % − FY21 score %.",
        SEP,
    ]
    path = os.path.join(out_dir, "brsr_analysis_report.txt")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"  [report] brsr_analysis_report.txt")


def save_excel_output(corr_df, verdict_df, group_df, fd, total_pct,
                      leader_pct, cap_stability, out_dir):
    path = os.path.join(out_dir, "brsr_analysis_output.xlsx")
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        corr_df.to_excel(writer, sheet_name="Correlations",      index=False)
        verdict_df.to_excel(writer, sheet_name="Verdict",        index=False)
        group_df.to_excel(writer, sheet_name="Group_Comparisons",index=False)
        cap_stability.to_excel(writer, sheet_name="Cap_Stability")

        # Score tables
        (total_pct / 1).round(2).to_excel(writer, sheet_name="Total_Score_Pct")
        leader_pct.round(2).to_excel(writer, sheet_name="Leadership_Score_Pct")

        # Full analysis dataset
        keep = ["full_name","hq_city","hq_state","biz_type",
                "rev_fy21","rev_fy22","rev_fy23","rev_fy24","rev_fy25",
                "cap_fy21","cap_fy22","cap_fy23","cap_fy24","cap_fy25",
                "mnc","log_rev_fy25","cap_ordinal_fy25",
                "score_fy21","score_fy22","score_fy25","leader_fy25","score_gain"]
        fd[[c for c in keep if c in fd.columns]].to_excel(
            writer, sheet_name="Analysis_Dataset")
    print(f"  [xlsx]   brsr_analysis_output.xlsx")


# ─────────────────────────────────────────────────────────────────────────────
#  8. MAIN
# ─────────────────────────────────────────────────────────────────────────────

def main():
    print("\n" + "="*60)
    print("  BRSR Correlation & Regression Analysis  (v2)")
    print("="*60)

    os.makedirs(OUT_DIR, exist_ok=True)

    # ── Load data ─────────────────────────────────────────────────────────────
    print(f"\n[1/7] Loading firm data from firm_data.xlsx …")
    firm_df = load_firm_data()
    print(f"      {len(firm_df)} companies loaded.")

    print(f"[2/7] Loading disclosure scores …")
    total_pct, leader_pct = load_scores()
    print(f"      Total scores: {total_pct.shape[0]} companies × {total_pct.shape[1]} FYs")
    print(f"      Leadership scores: {leader_pct.shape[0]} companies × {leader_pct.shape[1]} FYs")

    # ── Build dataset ─────────────────────────────────────────────────────────
    print("[3/7] Building analysis dataset …")
    fd, panel_df = build_dataset(firm_df, total_pct, leader_pct)

    # Market cap stability check
    cap_cols = ["cap_fy21","cap_fy22","cap_fy23","cap_fy24","cap_fy25"]
    cap_stability = fd[cap_cols + ["full_name","cap_stable"]].copy()
    unstable = cap_stability[~cap_stability["cap_stable"]]
    if len(unstable):
        print(f"      ⚠  {len(unstable)} companies changed cap class across FYs:")
        for t, row in unstable.iterrows():
            print(f"         {t}: {list(row[cap_cols].values)}")
    else:
        print("      ✓  All companies stable in cap class across all 5 FYs.")

    # ── Correlations ──────────────────────────────────────────────────────────
    print("[4/7] Running correlations …")
    corr_df    = run_correlations(fd)
    fy_corr_df = run_fy_correlations(total_pct, leader_pct, firm_df)
    verdict_df = build_verdict(corr_df)
    group_df   = run_group_tests(fd)
    reg_res    = run_regressions(fd)

    # ── Figures ───────────────────────────────────────────────────────────────
    print("[5/7] Generating figures …")
    fig1_corr_heatmap(fd, OUT_DIR)
    fig2_corr_by_target(corr_df, OUT_DIR)
    fig3_scatter_matrix(fd, OUT_DIR)
    fig4_group_boxplots(fd, OUT_DIR)
    fig5_trajectories_by_cap(fd, total_pct, OUT_DIR)
    fig6_leadership_vs_total(fd, OUT_DIR)

    # ── Save outputs ──────────────────────────────────────────────────────────
    print("[6/7] Saving text report and Excel output …")
    save_text_report(corr_df, verdict_df, group_df,
                     reg_res, cap_stability[["full_name"] + cap_cols + ["cap_stable"]],
                     OUT_DIR)
    save_excel_output(corr_df, verdict_df, group_df, fd,
                      total_pct, leader_pct,
                      cap_stability[["full_name"] + cap_cols + ["cap_stable"]],
                      OUT_DIR)

    # ── Console summary ───────────────────────────────────────────────────────
    print("\n[7/7] Done.\n")
    print("="*60)
    print("  VERDICT SUMMARY  (Pearson r, FY25 Total Score)")
    print("="*60)
    sub = verdict_df[verdict_df["Target"] == "FY25 Total Score (%)"]
    for _, row in sub.iterrows():
        print(f"  {row['Predictor']:<28}  r={row['Pearson r']:+.3f}  "
              f"p={row['Pearson p']:.4f}  →  {row['Verdict']}")

    print("\n  VERDICT SUMMARY  (Pearson r, FY25 Leadership Score)")
    print("="*60)
    sub2 = verdict_df[verdict_df["Target"] == "FY25 Leadership Score (%)"]
    for _, row in sub2.iterrows():
        print(f"  {row['Predictor']:<28}  r={row['Pearson r']:+.3f}  "
              f"p={row['Pearson p']:.4f}  →  {row['Verdict']}")

    print("\n  VERDICT SUMMARY  (Pearson r, Pre-mandate FY22 Score)")
    print("="*60)
    sub3 = verdict_df[verdict_df["Target"] == "Pre-mandate Score FY22 (%)"]
    for _, row in sub3.iterrows():
        print(f"  {row['Predictor']:<28}  r={row['Pearson r']:+.3f}  "
              f"p={row['Pearson p']:.4f}  →  {row['Verdict']}")

    print(f"\n  Output files in: {OUT_DIR}\n")


if __name__ == "__main__":
    main()