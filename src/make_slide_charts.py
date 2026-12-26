"""Static charts for the slide deck, built on the validated palette (blue/
orange/aqua categorical slots, muted ink, hairline gridlines)."""
from __future__ import annotations

import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

RESULTS_DIR = Path("results")
FIG_DIR = RESULTS_DIR / "figures"

INK = "#0b0b0b"
INK_SECONDARY = "#52514e"
INK_MUTED = "#898781"
GRID = "#e1e0d9"
BASELINE = "#c3c2b7"
SURFACE = "#fcfcfb"
PALETTE = {"logreg": "#2a78d6", "random_forest": "#eb6834", "lightgbm": "#1baf7a"}
LABELS = {"logreg": "Logistic Reg.\n(baseline)", "random_forest": "Random Forest", "lightgbm": "LightGBM\n(improved)"}

plt.rcParams.update(
    {
        "font.family": "sans-serif",
        "text.color": INK,
        "axes.edgecolor": BASELINE,
        "axes.labelcolor": INK_SECONDARY,
        "xtick.color": INK_SECONDARY,
        "ytick.color": INK_SECONDARY,
        "figure.facecolor": SURFACE,
        "axes.facecolor": SURFACE,
    }
)


def model_comparison_chart():
    with open(RESULTS_DIR / "cv_summary.json") as f:
        summary = json.load(f)

    order = ["logreg", "random_forest", "lightgbm"]
    fig, axes = plt.subplots(1, 2, figsize=(9, 4))

    for ax, metric, title, fmt in [
        (axes[0], "macro_f1", "Macro-F1 (10-fold CV)", "{:.4f}"),
        (axes[1], "fpr", "False Positive Rate (10-fold CV)", "{:.4%}"),
    ]:
        means = [summary[m][metric]["mean"] for m in order]
        stds = [summary[m][metric]["std"] for m in order]
        colors = [PALETTE[m] for m in order]
        bars = ax.bar(range(3), means, yerr=stds, capsize=4, color=colors, width=0.6,
                       error_kw={"ecolor": INK_MUTED, "elinewidth": 1})
        for i, (bar, m) in enumerate(zip(bars, means)):
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + stds[i] + means[0]*0.01,
                    fmt.format(m), ha="center", va="bottom", fontsize=9, color=INK)
        ax.set_xticks(range(3))
        ax.set_xticklabels([LABELS[m] for m in order], fontsize=8)
        ax.set_title(title, fontsize=10, color=INK)
        ax.spines[["top", "right"]].set_visible(False)
        ax.grid(axis="y", color=GRID, linewidth=0.8, zorder=0)
        ax.set_axisbelow(True)
        if metric == "macro_f1":
            ax.set_ylim(0.995, 1.001)
        else:
            ax.set_ylim(0, max(means) * 1.6)

    fig.suptitle("Baseline vs. improved models — CIC-MalMem-2022 (group-stratified 10-fold CV)", fontsize=11)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "model_comparison.png", dpi=150)
    plt.close(fig)


def ablation_chart():
    with open(RESULTS_DIR / "ablation.json") as f:
        ab = json.load(f)

    labels = ["Full features\n(52)", "Top-15 SHAP\nfeatures", "Without svcscan.*\nfamily (46)"]
    keys = ["full_features", "top15_shap_features", "without_svcscan_family"]
    means = [ab[k]["macro_f1_mean"] for k in keys]
    stds = [ab[k]["macro_f1_std"] for k in keys]
    colors = ["#2a78d6", "#1baf7a", "#eb6834"]

    fig, ax = plt.subplots(figsize=(6, 4))
    bars = ax.bar(range(3), means, yerr=stds, capsize=4, color=colors, width=0.55,
                  error_kw={"ecolor": INK_MUTED, "elinewidth": 1})
    for bar, m in zip(bars, means):
        ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.0003, f"{m:.4f}",
                ha="center", va="bottom", fontsize=9, color=INK)
    ax.set_xticks(range(3))
    ax.set_xticklabels(labels, fontsize=9)
    ax.set_ylim(0.995, 1.001)
    ax.set_title("Ablation: macro-F1 is stable across feature subsets (LightGBM)", fontsize=10)
    ax.spines[["top", "right"]].set_visible(False)
    ax.grid(axis="y", color=GRID, linewidth=0.8, zorder=0)
    ax.set_axisbelow(True)
    fig.tight_layout()
    fig.savefig(FIG_DIR / "ablation.png", dpi=150)
    plt.close(fig)


if __name__ == "__main__":
    model_comparison_chart()
    ablation_chart()
    print("Saved charts ->", FIG_DIR)
