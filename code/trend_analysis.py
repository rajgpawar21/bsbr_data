"""
trend_analysis.py
=================
Reads 'Food_Companies_Disclosure_Scores.xlsx' from the 'Scored_Output' folder
and produces time-series trend charts saved under a 'Result' folder.

Four types of analysis, each in its own sub-folder:
  Result/
  ├── 1_Company_Wise/
  ├── 2_Indicator_Type_Wise/
  ├── 3_Section_Wise/
  └── 4_Subsection_Wise/

HOW TO RUN
----------
  pip install pandas matplotlib seaborn
  python3 trend_analysis.py
"""

import os
import warnings
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
from matplotlib.lines import Line2D
import seaborn as sns

warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
#  PATHS
# ─────────────────────────────────────────────
BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
INPUT_FILE  = os.path.join(BASE_DIR, "Scored_Output",
                           "Food_Companies_Disclosure_Scores.xlsx")

RESULT_DIR  = os.path.join(BASE_DIR, "Result")

DIRS = {
    "company"   : os.path.join(RESULT_DIR, "1_Company_Wise"),
    "ind_type"  : os.path.join(RESULT_DIR, "2_Indicator_Type_Wise"),
    "section"   : os.path.join(RESULT_DIR, "3_Section_Wise"),
    "subsection": os.path.join(RESULT_DIR, "4_Subsection_Wise"),
}
for d in DIRS.values():
    os.makedirs(d, exist_ok=True)

# ─────────────────────────────────────────────
#  STYLE
# ─────────────────────────────────────────────
plt.rcParams.update({
    "axes.spines.top"   : False,
    "axes.spines.right" : False,
    "axes.grid"         : True,
    "grid.alpha"        : 0.35,
    "grid.linestyle"    : "--",
    "axes.titlesize"    : 13,
    "axes.titleweight"  : "bold",
    "axes.labelsize"    : 10,
    "xtick.labelsize"   : 9,
    "ytick.labelsize"   : 9,
    "figure.dpi"        : 150,
    "savefig.bbox"      : "tight",
    "savefig.dpi"       : 150,
})

FY_LABELS   = ["FY 2020-21", "FY 2021-22", "FY 2022-23", "FY 2023-24", "FY 2024-25"]
FY_SHORT    = ["FY21", "FY22", "FY23", "FY24", "FY25"]
MAX_SCORE   = 140   # max possible per company per FY

# Colour palettes
COMPANY_PALETTE  = sns.color_palette("tab20",  20)
TYPE_PALETTE     = {
    "General"   : "#1565C0",
    "Process"   : "#2E7D32",
    "Essential" : "#F57F17",
    "Leadership": "#880E4F",
}
SECTION_PALETTE  = {"A": "#0277BD", "B": "#00695C", "C": "#6A1B9A"}


# ─────────────────────────────────────────────
#  DATA LOADING
# ─────────────────────────────────────────────
def load_data(filepath):
    """
    Returns a long-format DataFrame:
      company | fy | indicator_type | section | subsection | question | score
    Also returns the summary DataFrame (company × FY totals).
    """
    print(f"\nReading: {filepath}")
    xl = pd.read_excel(filepath, sheet_name=None, header=None)

    fy_sheet_map = {
        "FY 2020-21": "FY21",
        "FY 2021-22": "FY22",
        "FY 2022-23": "FY23",
        "FY 2023-24": "FY24",
        "FY 2024-25": "FY25",
    }

    records = []

    for fy_label, sheet_name in fy_sheet_map.items():
        sheet = xl[sheet_name]
        # Row 1 = column headers, rows 2 onwards = data, last row = TOTAL
        df = sheet.iloc[1:].reset_index(drop=True)
        df.columns = [str(c).strip() for c in df.iloc[0]]
        df = df.iloc[1:].reset_index(drop=True)        # drop the header row
        df = df[pd.to_numeric(df["S.No."], errors="coerce").notna()]  # drop total row

        companies = [
            c for c in df.columns
            if c not in ("S.No.", "Indicator Type", "Section",
                         "Subsection", "Question", "Total\n(/20)")
        ]

        for _, row in df.iterrows():
            for company in companies:
                val = row[company]
                try:
                    score = float(val)
                except (TypeError, ValueError):
                    score = np.nan
                records.append({
                    "company"       : company,
                    "fy"            : fy_label,
                    "indicator_type": str(row["Indicator Type"]).strip(),
                    "section"       : str(row["Section"]).strip(),
                    "subsection"    : str(row["Subsection"]).strip(),
                    "question"      : str(row["Question"]).strip(),
                    "score"         : score,
                })

    long_df = pd.DataFrame(records)
    long_df["fy"] = pd.Categorical(long_df["fy"], categories=FY_LABELS, ordered=True)

    # Summary (company totals per FY)
    summary = (
        long_df.groupby(["company", "fy"], observed=True)["score"]
        .sum()
        .reset_index()
        .rename(columns={"score": "total_score"})
    )

    companies = summary["company"].unique().tolist()
    print(f"  Companies : {len(companies)}")
    print(f"  FY labels : {FY_LABELS}")
    print(f"  Total rows: {len(long_df):,}")
    return long_df, summary, companies


def save(fig, folder_key, filename):
    path = os.path.join(DIRS[folder_key], filename)
    fig.savefig(path)
    plt.close(fig)
    print(f"  Saved → {os.path.relpath(path, BASE_DIR)}")


# ═══════════════════════════════════════════════════════════════
#  1. COMPANY-WISE
# ═══════════════════════════════════════════════════════════════
def analyse_company(long_df, summary, companies):
    print("\n── 1. Company-Wise ──")

    pivot = summary.pivot(index="company", columns="fy", values="total_score")[FY_LABELS]
    pivot_pct = pivot / MAX_SCORE * 100          # percentage of max possible

    # ── 1a. All-companies line chart ──────────────────────────────
    fig, ax = plt.subplots(figsize=(14, 7))
    for i, company in enumerate(companies):
        vals = pivot_pct.loc[company].values
        ax.plot(FY_SHORT, vals, marker="o", linewidth=1.8,
                color=COMPANY_PALETTE[i], label=company, alpha=0.85)
        ax.annotate(f"{vals[-1]:.0f}%",
                    xy=(4, vals[-1]),
                    xytext=(4.05, vals[-1]),
                    fontsize=6.5, color=COMPANY_PALETTE[i], va="center")

    ax.set_title("Company-Wise Disclosure Score Trend (FY21 – FY25)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("Score  (% of max 140)")
    ax.yaxis.set_major_formatter(mticker.PercentFormatter(decimals=0))
    ax.set_ylim(0, 105)
    ax.legend(fontsize=7, ncol=4, loc="upper left",
              framealpha=0.7, bbox_to_anchor=(0, 1))
    fig.tight_layout()
    save(fig, "company", "01_all_companies_trend.png")

    # ── 1b. Heatmap: Company × FY ────────────────────────────────
    fig, ax = plt.subplots(figsize=(10, 10))
    sns.heatmap(
        pivot_pct.sort_values(FY_LABELS[-1], ascending=False),
        annot=True, fmt=".0f", cmap="Greens",
        linewidths=0.5, linecolor="#cccccc",
        vmin=0, vmax=100,
        ax=ax,
        cbar_kws={"label": "Score %", "shrink": 0.6},
    )
    ax.set_title("Company × Year Disclosure Heat-Map  (% of max 140)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("")
    ax.tick_params(axis="x", rotation=0)
    ax.tick_params(axis="y", rotation=0)
    fig.tight_layout()
    save(fig, "company", "02_company_fy_heatmap.png")

# ── 1b-ii. Heatmap + Δ FY21→FY25 delta column (combined) ────────
    _gains = pivot_pct[FY_LABELS[-1]] - pivot_pct[FY_LABELS[0]]
    sorted_pivot = pivot_pct.sort_values(FY_LABELS[-1], ascending=False)
    sorted_gains = _gains.reindex(sorted_pivot.index)

    fig, (ax_heat, ax_delta) = plt.subplots(
        1, 2, figsize=(13, 10),
        gridspec_kw={"width_ratios": [5, 1], "wspace": 0.02}
    )

    sns.heatmap(
        sorted_pivot,
        annot=True, fmt=".0f", cmap="Greens",
        linewidths=0.5, linecolor="#cccccc",
        vmin=0, vmax=100,
        ax=ax_heat,
        cbar_kws={"label": "Score %", "shrink": 0.6},
    )
    ax_heat.set_title("Company × Year Disclosure Heat-Map  (% of max 140)")
    ax_heat.set_xlabel("Financial Year")
    ax_heat.set_ylabel("")
    ax_heat.tick_params(axis="x", rotation=0)
    ax_heat.tick_params(axis="y", rotation=0)

    n_companies = len(sorted_gains)
    ax_delta.set_xlim(0, 1)
    ax_delta.set_ylim(0, n_companies)
    ax_delta.axis("off")
    ax_delta.set_title("Δ FY21→25\n(pp)", fontsize=9, fontweight="bold", pad=6)

    for i, (company, delta) in enumerate(sorted_gains.items()):
        y = n_companies - i - 0.5
        color = "#2e7d32" if delta >= 0 else "#888888"
        prefix = "+" if delta >= 0 else ""
        ax_delta.text(
            0.5, y, f"{prefix}{delta:.1f}",
            ha="center", va="center",
            fontsize=9, color=color, fontweight="bold"
        )

    fig.tight_layout()
    save(fig, "company", "02b_company_fy_heatmap_with_delta.png")

    # ── 1c. Rank-change scatter: FY21 vs FY25 ────────────────────
    fy21 = pivot_pct[FY_LABELS[0]]
    fy25 = pivot_pct[FY_LABELS[-1]]

    fig, ax = plt.subplots(figsize=(9, 9))
    for i, company in enumerate(companies):
        ax.scatter(fy21[company], fy25[company],
                   color=COMPANY_PALETTE[i], s=90, zorder=3)
        ax.annotate(company,
                    xy=(fy21[company], fy25[company]),
                    xytext=(3, 3), textcoords="offset points",
                    fontsize=7.5, color=COMPANY_PALETTE[i])

    # diagonal = no change
    lims = [0, 105]
    ax.plot(lims, lims, ls="--", color="grey", lw=1, alpha=0.5,
            label="No change line")
    ax.fill_between(lims, lims, 105, alpha=0.05, color="green")
    ax.fill_between(lims, 0,    lims, alpha=0.05, color="white")
    ax.text(80, 95, "Improved", fontsize=8, color="green", alpha=0.7)
    ax.text(60, 10, "Declined", fontsize=8, color="#888888",   alpha=0.7)

    ax.set_xlim(*lims)
    ax.set_ylim(*lims)
    ax.set_title("FY21 vs FY25 Score — Company Improvement Scatter")
    ax.set_xlabel("FY 2020-21 Score  (%)")
    ax.set_ylabel("FY 2024-25 Score  (%)")
    ax.xaxis.set_major_formatter(mticker.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mticker.PercentFormatter(decimals=0))
    ax.legend(fontsize=8)
    fig.tight_layout()
    save(fig, "company", "03_fy21_vs_fy25_scatter.png")

    # ── 1d. CAGR-style absolute gain bar chart ────────────────────
    gains = (fy25 - fy21).sort_values(ascending=True)
    colors = ["#cccccc" if v < 0 else "#388e3c" for v in gains]

    fig, ax = plt.subplots(figsize=(10, 7))
    bars = ax.barh(gains.index, gains.values, color=colors, edgecolor="white",
                   height=0.65)
    ax.bar_label(bars, fmt="%.1f pp", padding=3, fontsize=8)
    ax.axvline(0, color="black", lw=0.8)
    ax.set_title("Total Score Gain  FY21 → FY25  (percentage points)")
    ax.set_xlabel("Gain in score %  (positive = improvement)")
    ax.set_ylabel("")
    fig.tight_layout()
    save(fig, "company", "04_score_gain_fy21_to_fy25.png")

    # ── 1e. Small-multiples: individual company sparklines ─────────
    n = len(companies)
    ncols = 5
    nrows = int(np.ceil(n / ncols))
    fig, axes = plt.subplots(nrows, ncols, figsize=(16, nrows * 2.8),
                              sharey=True)
    axes_flat = axes.flatten()

    for i, company in enumerate(companies):
        ax = axes_flat[i]
        vals = pivot_pct.loc[company].values
        ax.plot(FY_SHORT, vals, marker="o", lw=2,
                color=COMPANY_PALETTE[i])
        ax.fill_between(range(len(FY_SHORT)), vals,
                        alpha=0.15, color=COMPANY_PALETTE[i])
        ax.set_title(company, fontsize=8, fontweight="bold",
                     pad=4, color=COMPANY_PALETTE[i])
        ax.set_ylim(0, 105)
        ax.tick_params(labelsize=6.5)
        ax.set_xticks(range(len(FY_SHORT)))
        ax.set_xticklabels(FY_SHORT, rotation=30, fontsize=6)
        ax.yaxis.set_major_formatter(mticker.PercentFormatter(decimals=0))

    for j in range(i + 1, len(axes_flat)):
        axes_flat[j].set_visible(False)

    fig.suptitle("Individual Company Score Trends  (FY21 – FY25)",
                 fontsize=13, fontweight="bold", y=1.01)
    fig.tight_layout()
    save(fig, "company", "05_individual_company_sparklines.png")


# ═══════════════════════════════════════════════════════════════
#  2. INDICATOR TYPE-WISE
# ═══════════════════════════════════════════════════════════════
def analyse_indicator_type(long_df):
    print("\n── 2. Indicator Type-Wise ──")

    types = ["General", "Process", "Essential", "Leadership"]

    # Average score per (indicator_type, fy) across all companies
    type_fy = (
        long_df.groupby(["indicator_type", "fy"], observed=True)["score"]
        .mean()
        .reset_index()
    )
    type_fy["fy_short"] = type_fy["fy"].map(
        dict(zip(FY_LABELS, FY_SHORT))
    )

# ── 2a. Multi-line trend: one subplot per type  +  cross-company std-dev ──

    # mean score per (indicator_type, fy, company) — average across indicators (0–1 scale)
    # then mean & std of those 20 company values per (indicator_type, fy)
    type_fy_stats = (
        long_df.groupby(["indicator_type", "fy", "company"], observed=True)["score"]
        .mean()                                     # avg score per indicator, per company → 0–1
        .reset_index()
        .groupby(["indicator_type", "fy"], observed=True)["score"]
        .agg(mean="mean", std="std")               # mean & std across the 20 companies
        .reset_index()
    )

    x_pos = np.arange(len(FY_SHORT))

    fig, axes = plt.subplots(1, 4, figsize=(18, 6), sharey=False)
    fig.suptitle("Average Disclosure Score by Indicator Type  (FY21 – FY25)",
                 fontsize=13, fontweight="bold", y=1.02)

    for ax, t in zip(axes, types):
        subset = type_fy_stats[type_fy_stats["indicator_type"] == t].sort_values("fy")
        means = subset["mean"].values
        stds  = subset["std"].values

        ax.plot(FY_SHORT, means, marker="o", lw=2.5,
                color=TYPE_PALETTE[t], zorder=3)

        ax.errorbar(x_pos, means,
                    yerr=[stds, stds],
                    fmt="none", ecolor=TYPE_PALETTE[t],
                    elinewidth=1.4, capsize=6, capthick=1.4,
                    alpha=0.85, zorder=4)

        for xi, m in enumerate(means):
            ax.annotate(f"{m:.2f}",
                        xy=(xi, m), xytext=(0, 8),
                        textcoords="offset points",
                        fontsize=7.5, color=TYPE_PALETTE[t],
                        ha="center", va="bottom")

        ax.set_title(t, fontsize=11, fontweight="bold",
                     color=TYPE_PALETTE[t], pad=6)
        ax.set_xticks(x_pos)
        ax.set_xticklabels(FY_SHORT, fontsize=8)
        ax.set_xlabel("Financial Year", fontsize=9)
        ax.tick_params(axis="y", labelsize=7)
        ax.set_ylabel("Average Score  (0 – 1)", fontsize=9)
        ax.set_yticks(np.arange(-0.2, 1.21, 0.1))

    fig.tight_layout()

    # Must be AFTER tight_layout or it gets overridden
    for ax in axes:
        ax.set_ylim(-0.2, 1.2)

    save(fig, "ind_type", "01_indicator_type_trend.png")

    # ── 2b. Grouped bar chart: FY on x-axis, type as hue ──────────
    pivot_type = type_fy.pivot(
        index="fy_short", columns="indicator_type", values="score"
    ).reindex(FY_SHORT)[types]

    fig, ax = plt.subplots(figsize=(11, 6))
    x = np.arange(len(FY_SHORT))
    width = 0.2
    for i, t in enumerate(types):
        bars = ax.bar(x + i * width, pivot_type[t].values,
                      width, label=t,
                      color=TYPE_PALETTE[t], alpha=0.85, edgecolor="white")
        ax.bar_label(bars, fmt="%.2f", padding=2, fontsize=6.5,
                     rotation=90)

    ax.set_title("Average Score per Indicator Type per Year  (Grouped Bar)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("Average Score  (0 – 1)")
    ax.set_xticks(x + width * 1.5)
    ax.set_xticklabels(FY_SHORT)
    ax.set_ylim(0, 1.25)
    ax.legend(title="Indicator Type", fontsize=9)
    fig.tight_layout()
    save(fig, "ind_type", "02_indicator_type_grouped_bar.png")

    # ── 2c. Heatmap: indicator_type × company (avg all FY) ────────
    type_company = (
        long_df.groupby(["indicator_type", "company"], observed=True)["score"]
        .mean()
        .unstack("company")
    )
    type_company = type_company.reindex(types)

    fig, ax = plt.subplots(figsize=(16, 4))
    sns.heatmap(
        type_company, annot=True, fmt=".2f",
        cmap="Greens", linewidths=0.4, linecolor="#cccccc",
        vmin=0, vmax=1, ax=ax,
        cbar_kws={"label": "Avg Score", "shrink": 0.8},
    )
    ax.set_title("Average Score per Indicator Type × Company  (all FYs combined)")
    ax.set_xlabel("")
    ax.set_ylabel("Indicator Type")
    ax.tick_params(axis="x", rotation=45, labelsize=8)
    ax.tick_params(axis="y", rotation=0)
    fig.tight_layout()
    save(fig, "ind_type", "03_indicator_type_company_heatmap.png")

    # ── 2d. Stacked area chart: composition over time ─────────────
    # Average score per type per FY, summed across all companies
    type_sum = (
        long_df.groupby(["indicator_type", "fy"], observed=True)["score"]
        .sum()
        .reset_index()
    )
    pivot_sum = type_sum.pivot(
        index="fy", columns="indicator_type", values="score"
    ).reindex(FY_LABELS)[types]

    fig, ax = plt.subplots(figsize=(10, 6))
    ax.stackplot(
        FY_SHORT,
        [pivot_sum[t].values for t in types],
        labels=types,
        colors=[TYPE_PALETTE[t] for t in types],
        alpha=0.75,
    )
    ax.set_title("Total Score Contribution by Indicator Type  (Stacked Area)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("Total Score  (all companies summed)")
    ax.legend(title="Indicator Type", loc="upper left", fontsize=9)
    fig.tight_layout()
    save(fig, "ind_type", "04_indicator_type_stacked_area.png")

    # ── 2e. Scatter: each indicator coloured by type, x=FY, y=avg score
    ind_fy = (
        long_df.groupby(["question", "indicator_type", "fy"], observed=True)["score"]
        .mean()
        .reset_index()
    )
    ind_fy["fy_num"] = ind_fy["fy"].map(dict(zip(FY_LABELS, range(len(FY_LABELS))))).astype(float)

    fig, ax = plt.subplots(figsize=(12, 6))
    for t in types:
        sub = ind_fy[ind_fy["indicator_type"] == t]
        ax.scatter(sub["fy_num"].values + np.random.uniform(-0.15, 0.15, len(sub)),
                   sub["score"],
                   color=TYPE_PALETTE[t], alpha=0.35, s=20, label=t)

    ax.set_xticks(range(len(FY_SHORT)))
    ax.set_xticklabels(FY_SHORT)
    ax.set_ylim(-0.05, 1.05)
    ax.set_title("Per-Indicator Score Distribution by Type  (Scatter, avg across companies)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("Average Score per Indicator  (0 – 1)")

    legend_handles = [
        Line2D([0], [0], marker="o", color="w",
               markerfacecolor=TYPE_PALETTE[t], markersize=8, label=t)
        for t in types
    ]
    ax.legend(handles=legend_handles, title="Indicator Type", fontsize=9)
    fig.tight_layout()
    save(fig, "ind_type", "05_indicator_scatter_by_type.png")


# ═══════════════════════════════════════════════════════════════
#  3. SECTION-WISE
# ═══════════════════════════════════════════════════════════════
def analyse_section(long_df):
    print("\n── 3. Section-Wise ──")

    sections = ["A", "B", "C"]
    sec_labels = {"A": "Section A — General Disclosures",
                  "B": "Section B — Management & Process",
                  "C": "Section C — Principle-wise"}

    sec_fy = (
        long_df.groupby(["section", "fy"], observed=True)["score"]
        .mean()
        .reset_index()
    )

    # ── 3a. Multi-line trend ──────────────────────────────────────
    fig, ax = plt.subplots(figsize=(10, 6))
    for s in sections:
        sub = sec_fy[sec_fy["section"] == s].sort_values("fy")
        ax.plot(FY_SHORT, sub["score"].values,
                marker="o", lw=2.5, label=sec_labels[s],
                color=SECTION_PALETTE[s])
        ax.annotate(f"{sub['score'].values[-1]:.2f}",
                    xy=(4, sub["score"].values[-1]),
                    xytext=(4.05, sub["score"].values[-1]),
                    fontsize=8.5, color=SECTION_PALETTE[s], va="center")

    ax.set_title("Average Disclosure Score by Section  (FY21 – FY25)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("Average Score  (0 – 1)")
    ax.set_ylim(0, 1.1)
    ax.legend(fontsize=9)
    fig.tight_layout()
    save(fig, "section", "01_section_trend.png")

    # ── 3b. Section × FY heatmap (avg across all companies) ───────
    pivot_sec = sec_fy.pivot(
        index="section", columns="fy", values="score"
    ).reindex(index=sections, columns=FY_LABELS)

    fig, ax = plt.subplots(figsize=(9, 3.5))
    sns.heatmap(
        pivot_sec, annot=True, fmt=".2f",
        cmap="Greens", linewidths=0.5, linecolor="#cccccc",
        vmin=0, vmax=1, ax=ax,
        cbar_kws={"label": "Avg Score", "shrink": 0.8},
    )
    ax.set_yticklabels(
        [f"{s} – {sec_labels[s].split('—')[1].strip()}" for s in sections],
        rotation=0, fontsize=8
    )
    ax.set_title("Section × Year Average Score Heat-Map")
    ax.set_xlabel("")
    ax.tick_params(axis="x", rotation=0)
    fig.tight_layout()
    save(fig, "section", "02_section_fy_heatmap.png")

    # ── 3c. Section × Company heatmap (avg all FY) ────────────────
    sec_company = (
        long_df.groupby(["section", "company"], observed=True)["score"]
        .mean()
        .unstack("company")
    ).reindex(sections)

    fig, ax = plt.subplots(figsize=(16, 3.5))
    sns.heatmap(
        sec_company, annot=True, fmt=".2f",
        cmap="Greens", linewidths=0.4, linecolor="#cccccc",
        vmin=0, vmax=1, ax=ax,
        cbar_kws={"label": "Avg Score", "shrink": 0.9},
    )
    ax.set_title("Average Score per Section × Company  (all FYs combined)")
    ax.set_yticklabels(
        [f"{s} – {sec_labels[s].split('—')[1].strip()}" for s in sections],
        rotation=0, fontsize=8
    )
    ax.tick_params(axis="x", rotation=45, labelsize=8)
    fig.tight_layout()
    save(fig, "section", "03_section_company_heatmap.png")

    # ── 3d. Grouped bar: section × FY ─────────────────────────────
    pivot_sec_bar = sec_fy.pivot(
        index="fy", columns="section", values="score"
    ).reindex(FY_LABELS)[sections]

    fig, ax = plt.subplots(figsize=(10, 5))
    x = np.arange(len(FY_SHORT))
    width = 0.25
    for i, s in enumerate(sections):
        bars = ax.bar(x + i * width, pivot_sec_bar[s].values,
                      width, label=sec_labels[s],
                      color=SECTION_PALETTE[s], alpha=0.85, edgecolor="white")
        ax.bar_label(bars, fmt="%.2f", padding=2, fontsize=7.5)

    ax.set_title("Average Score per Section per Year  (Grouped Bar)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("Average Score  (0 – 1)")
    ax.set_xticks(x + width)
    ax.set_xticklabels(FY_SHORT)
    ax.set_ylim(0, 1.2)
    ax.legend(fontsize=9)
    fig.tight_layout()
    save(fig, "section", "04_section_grouped_bar.png")

    # ── 3e. Small multiples: one subplot per section, all companies
    fig, axes = plt.subplots(1, 3, figsize=(16, 5), sharey=True)
    for idx, s in enumerate(sections):
        ax = axes[idx]
        sec_data = long_df[long_df["section"] == s]
        co_fy = (
            sec_data.groupby(["company", "fy"], observed=True)["score"]
            .mean()
            .reset_index()
        )
        companies_list = co_fy["company"].unique()
        for ci, company in enumerate(companies_list):
            sub = co_fy[co_fy["company"] == company].sort_values("fy")
            ax.plot(FY_SHORT, sub["score"].values,
                    marker="o", lw=1.4, alpha=0.65,
                    color=COMPANY_PALETTE[ci], label=company)

        ax.set_title(sec_labels[s], fontsize=9, fontweight="bold",
                     color=SECTION_PALETTE[s])
        ax.set_xlabel("FY")
        ax.set_ylim(0, 1.05)
        ax.set_ylabel("Avg Score" if idx == 0 else "")

    handles = [
        Line2D([0], [0], color=COMPANY_PALETTE[i], lw=1.5,
               label=list(long_df["company"].unique())[i])
        for i in range(len(long_df["company"].unique()))
    ]
    fig.legend(handles=handles, fontsize=6.5, ncol=4,
               loc="lower center", bbox_to_anchor=(0.5, -0.15))
    fig.suptitle("Section-wise Company Trends  (FY21 – FY25)",
                 fontsize=13, fontweight="bold")
    fig.tight_layout()
    save(fig, "section", "05_section_company_small_multiples.png")


# ═══════════════════════════════════════════════════════════════
#  4. SUBSECTION-WISE
# ═══════════════════════════════════════════════════════════════
def analyse_subsection(long_df):
    print("\n── 4. Subsection-Wise ──")

    # Avg score per (subsection, fy) across all companies
    sub_fy = (
        long_df.groupby(["subsection", "fy"], observed=True)["score"]
        .mean()
        .reset_index()
    )

    subsections = long_df["subsection"].dropna().unique().tolist()
    n_sub = len(subsections)

    # Shorten labels for chart readability
    def short_label(s, maxlen=30):
        return s if len(s) <= maxlen else s[:maxlen - 1] + "…"

    sub_short = {s: short_label(s) for s in subsections}

    # ── 4a. Heatmap: subsection × FY ──────────────────────────────
    pivot_sub = sub_fy.pivot(
        index="subsection", columns="fy", values="score"
    ).reindex(columns=FY_LABELS)

    # Sort by FY25 score descending
    pivot_sub = pivot_sub.sort_values(FY_LABELS[-1], ascending=False)
    pivot_sub.index = [sub_short[s] for s in pivot_sub.index]

    fig_h = max(8, n_sub * 0.45)
    fig, ax = plt.subplots(figsize=(10, fig_h))
    sns.heatmap(
        pivot_sub, annot=True, fmt=".2f",
        cmap="Greens", linewidths=0.4, linecolor="#d0d0d0",
        vmin=0, vmax=1, ax=ax,
        cbar_kws={"label": "Avg Score  (0–1)", "shrink": 0.5},
    )
    ax.set_title("Average Score per Subsection × Year  (all companies)")
    ax.set_xlabel("")
    ax.set_ylabel("")
    ax.tick_params(axis="x", rotation=0, labelsize=8.5)
    ax.tick_params(axis="y", rotation=0, labelsize=8)
    fig.tight_layout()
    save(fig, "subsection", "01_subsection_fy_heatmap.png")

    # ── 4b. Multi-line trend  (one line per subsection) ───────────
    # Use a large qualitative palette
    sub_palette = sns.color_palette("tab20", n_sub) + \
                  sns.color_palette("tab20b", max(0, n_sub - 20))

    fig, ax = plt.subplots(figsize=(14, 8))
    for i, s in enumerate(pivot_sub.index):     # already sorted
        vals = pivot_sub.loc[s, FY_LABELS].values
        ax.plot(FY_SHORT, vals, marker="o", lw=1.5,
                color=sub_palette[i], alpha=0.8, label=s)
        ax.annotate(f"{vals[-1]:.2f}",
                    xy=(4, vals[-1]),
                    xytext=(4.06, vals[-1]),
                    fontsize=6, color=sub_palette[i], va="center")

    ax.set_title("Subsection-wise Average Score Trend  (FY21 – FY25)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("Average Score  (0 – 1)")
    ax.set_ylim(-0.05, 1.1)
    ax.legend(fontsize=6.5, ncol=2, loc="upper left",
              bbox_to_anchor=(0, 1), framealpha=0.7)
    fig.tight_layout()
    save(fig, "subsection", "02_subsection_trend_lines.png")

    # ── 4c. Scatter: subsection × FY coloured by Section ──────────
    sub_fy_sec = (
        long_df.groupby(["subsection", "section", "fy"], observed=True)["score"]
        .mean()
        .reset_index()
    )
    sub_fy_sec["fy_num"] = sub_fy_sec["fy"].map(
        dict(zip(FY_LABELS, range(len(FY_LABELS))))
    ).astype(float)

    fig, ax = plt.subplots(figsize=(12, 7))
    for s, color in SECTION_PALETTE.items():
        sub = sub_fy_sec[sub_fy_sec["section"] == s]
        ax.scatter(
            sub["fy_num"].values + np.random.uniform(-0.12, 0.12, len(sub)),
            sub["score"],
            color=color, alpha=0.55, s=45,
            label=f"Section {s}", zorder=3
        )

    ax.set_xticks(range(len(FY_SHORT)))
    ax.set_xticklabels(FY_SHORT)
    ax.set_ylim(-0.05, 1.05)
    ax.set_title("Subsection Score Distribution by Section  (Scatter)")
    ax.set_xlabel("Financial Year")
    ax.set_ylabel("Average Score  (0 – 1)")
    ax.legend(title="Section", fontsize=9)
    fig.tight_layout()
    save(fig, "subsection", "03_subsection_scatter_by_section.png")

    # ── 4d. Small multiples: top-9 subsections by FY25 score ──────
    top9 = (
        sub_fy[sub_fy["fy"] == FY_LABELS[-1]]
        .nlargest(9, "score")["subsection"].tolist()
    )

    fig, axes = plt.subplots(3, 3, figsize=(14, 10), sharey=True)
    axes_flat = axes.flatten()

    for i, ss in enumerate(top9):
        ax = axes_flat[i]
        sub = sub_fy[sub_fy["subsection"] == ss].sort_values("fy")
        color = sub_palette[subsections.index(ss) % len(sub_palette)]
        ax.plot(FY_SHORT, sub["score"].values,
                marker="o", lw=2, color=color)
        ax.fill_between(range(len(FY_SHORT)), sub["score"].values,
                        alpha=0.15, color=color)
        ax.set_title(short_label(ss, 28), fontsize=8,
                     fontweight="bold", color=color, pad=3)
        ax.set_ylim(0, 1.05)
        ax.tick_params(labelsize=7)
        ax.set_xticks(range(len(FY_SHORT)))
        ax.set_xticklabels(FY_SHORT, rotation=25, fontsize=6.5)

    fig.suptitle("Top-9 Subsections by FY25 Score — Trend Sparklines",
                 fontsize=12, fontweight="bold")
    fig.tight_layout()
    save(fig, "subsection", "04_top9_subsection_sparklines.png")

    # ── 4e. Subsection × Company heatmap (avg all FY) ─────────────
    sub_company = (
        long_df.groupby(["subsection", "company"], observed=True)["score"]
        .mean()
        .unstack("company")
    )
    sub_company.index = [sub_short[s] for s in sub_company.index]
    sub_company = sub_company.sort_index()

    fig, ax = plt.subplots(figsize=(18, fig_h))
    sns.heatmap(
        sub_company, annot=True, fmt=".2f",
        cmap="Greens", linewidths=0.3, linecolor="#d0d0d0",
        vmin=0, vmax=1, ax=ax,
        cbar_kws={"label": "Avg Score", "shrink": 0.5},
        annot_kws={"size": 7},
    )
    ax.set_title("Average Score per Subsection × Company  (all FYs combined)")
    ax.set_xlabel("")
    ax.set_ylabel("")
    ax.tick_params(axis="x", rotation=45, labelsize=8)
    ax.tick_params(axis="y", rotation=0, labelsize=8)
    fig.tight_layout()
    save(fig, "subsection", "05_subsection_company_heatmap.png")


# ─────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────
def main():
    if not os.path.exists(INPUT_FILE):
        raise FileNotFoundError(
            f"Input file not found:\n  {INPUT_FILE}\n"
            "Run score_disclosure.py first to generate it."
        )

    long_df, summary, companies = load_data(INPUT_FILE)

    analyse_company(long_df, summary, companies)
    analyse_indicator_type(long_df)
    analyse_section(long_df)
    analyse_subsection(long_df)

    print("\n" + "═" * 55)
    print("✅  All charts saved under:")
    for key, d in DIRS.items():
        files = [f for f in os.listdir(d) if f.endswith(".png")]
        print(f"   {os.path.relpath(d, BASE_DIR):40s}  ({len(files)} charts)")
    print("═" * 55)


if __name__ == "__main__":
    main()
