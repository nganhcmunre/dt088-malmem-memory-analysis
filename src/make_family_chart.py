"""Family/category distribution chart for the slide deck, colored to match
the deck's section palette (teal/orange/purple/gold)."""
from __future__ import annotations

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd

RESULTS_DIR = Path("results")
FIG_DIR = RESULTS_DIR / "figures"

INK = "#2b2420"
INK_SECONDARY = "#6b6158"
GRID = "#ddd6c8"
SURFACE = "#f1ede4"

GROUP_COLOR = {
    "Benign": "#2D8FBF",
    "Trojan": "#D1687E",
    "Ransomware": "#6B5CB5",
    "Spyware": "#C9A227",
}

plt.rcParams.update({
    "font.family": "sans-serif",
    "text.color": INK,
    "axes.edgecolor": GRID,
    "axes.labelcolor": INK_SECONDARY,
    "xtick.color": INK_SECONDARY,
    "ytick.color": INK_SECONDARY,
    "figure.facecolor": SURFACE,
    "axes.facecolor": SURFACE,
})


def family_distribution_chart():
    df = pd.read_csv(RESULTS_DIR / "clean_dataset.csv", usecols=["Category"])
    counts = df["Category"].value_counts()
    counts = counts.sort_values(ascending=True)

    groups = [c.split("-")[0] for c in counts.index]
    colors = [GROUP_COLOR[g] for g in groups]

    fig, ax = plt.subplots(figsize=(7.4, 5.4))
    bars = ax.barh(range(len(counts)), counts.values, color=colors, height=0.68)
    ax.set_yticks(range(len(counts)))
    ax.set_yticklabels(counts.index, fontsize=9)
    for bar, v in zip(bars, counts.values):
        ax.text(bar.get_width() + 250, bar.get_y() + bar.get_height() / 2, f"{v:,}",
                va="center", fontsize=8.5, color=INK)
    ax.set_xlim(0, counts.max() * 1.18)
    ax.set_xlabel("Số dòng dữ liệu")
    ax.spines[["top", "right"]].set_visible(False)
    ax.grid(axis="x", color=GRID, linewidth=0.8, zorder=0)
    ax.set_axisbelow(True)

    handles = [plt.Rectangle((0, 0), 1, 1, color=c) for c in GROUP_COLOR.values()]
    ax.legend(handles, GROUP_COLOR.keys(), loc="lower right", fontsize=9, frameon=False)

    fig.tight_layout()
    fig.savefig(FIG_DIR / "family_distribution.png", dpi=150)
    plt.close(fig)


if __name__ == "__main__":
    family_distribution_chart()
    print("Saved ->", FIG_DIR / "family_distribution.png")
