"""Final-term charts for the report and the slide deck (results/figures/final/).

Transparent background so the same PNG sits on white paper and on the cream
slides. The mid-term charts in results/figures/ are left untouched."""
from __future__ import annotations

import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

RESULTS_DIR = Path("results")
FIG_DIR = RESULTS_DIR / "figures" / "final"

INK = "#2b2420"
INK_SECONDARY = "#5c534b"
GRID = "#ddd8cf"
BLUE = "#2D8FBF"
PINK = "#D1687E"
GROUP_COLOR = {"Trojan": PINK, "Ransomware": "#6B5CB5", "Spyware": "#C9A227"}
MODELS = ["logreg", "random_forest", "lightgbm"]
MODEL_LABEL = {"logreg": "Logistic\nRegression", "random_forest": "Random\nForest", "lightgbm": "LightGBM"}

plt.rcParams.update({
    "font.family": "Times New Roman",
    "font.size": 13,
    "text.color": INK,
    "axes.edgecolor": GRID,
    "axes.labelcolor": INK_SECONDARY,
    "axes.titlecolor": INK,
    "axes.titlesize": 13,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "axes.axisbelow": True,
    "grid.color": GRID,
    "grid.linewidth": 0.6,
    "xtick.color": INK_SECONDARY,
    "ytick.color": INK_SECONDARY,
    "savefig.transparent": True,
    "savefig.dpi": 200,
})


def vn(x: float, digits: int) -> str:
    return f"{x:.{digits}f}".replace(".", ",")


def save(fig, name: str) -> None:
    fig.tight_layout()
    fig.savefig(FIG_DIR / name)
    plt.close(fig)


def family_chart() -> None:
    counts = pd.read_csv(RESULTS_DIR / "clean_dataset.csv", usecols=["Category"])["Category"].value_counts()
    counts = counts.drop("Benign").sort_values()
    fig, ax = plt.subplots(figsize=(7.2, 4.9))
    ax.barh(counts.index, counts.values, height=0.66,
            color=[GROUP_COLOR[c.split("-")[0]] for c in counts.index])
    for i, v in enumerate(counts.values):
        ax.text(v + 25, i, f"{v:,}".replace(",", "."), va="center", fontsize=11.5)
    ax.set_xlim(0, 2750)
    ax.set_xlabel("Số dòng sau làm sạch")
    ax.xaxis.grid(True)
    ax.tick_params(axis="y", length=0)
    ax.legend([plt.Rectangle((0, 0), 1, 1, color=c) for c in GROUP_COLOR.values()], GROUP_COLOR,
              loc="lower center", bbox_to_anchor=(0.4, 1.0), ncol=3, frameon=False)
    save(fig, "family.png")


def models_chart() -> None:
    per_fold = pd.read_csv(RESULTS_DIR / "cv_per_fold.csv")
    rng = np.random.RandomState(0)
    fig, axes = plt.subplots(1, 2, figsize=(8.6, 3.7))
    for ax, metric, scale, title, digits in [
        (axes[0], "macro_f1", 1, "Macro-F1", 4),
        (axes[1], "fpr", 100, "Tỉ lệ báo động giả FPR (%)", 3),
    ]:
        for i, m in enumerate(MODELS):
            v = per_fold.loc[per_fold["model"] == m, metric].to_numpy() * scale
            ax.scatter(i + rng.uniform(-0.13, 0.13, len(v)), v, s=34, color=BLUE, alpha=0.45, linewidths=0)
            ax.hlines(v.mean(), i - 0.24, i + 0.24, color=INK, linewidth=2)
            ax.text(i + 0.28, v.mean(), vn(v.mean(), digits), va="center", fontsize=12)
        ax.set_xticks(range(3), [MODEL_LABEL[m] for m in MODELS])
        ax.set_xlim(-0.5, 2.75)
        ax.set_title(title)
        ax.yaxis.grid(True)
        ax.yaxis.set_major_formatter(lambda x, _, d=4 if metric == "macro_f1" else 2: vn(x, d))
    save(fig, "models.png")


def results_chart() -> None:
    """Slide version of the main result: one colour per model, as in the mid-term deck."""
    boot = json.loads((RESULTS_DIR / "bootstrap_ci.json").read_text(encoding="utf-8"))["per_model"]
    colors = {"logreg": "#2a78d6", "random_forest": "#eb6834", "lightgbm": "#1baf7a"}
    fig, axes = plt.subplots(1, 2, figsize=(9.0, 3.6))
    for ax, metric, scale, title, digits in [
        (axes[0], "macro_f1", 1, "Macro-F1", 4),
        (axes[1], "fpr", 100, "Tỉ lệ báo nhầm FPR (%)", 3),
    ]:
        for i, m in enumerate(MODELS):
            d = {k: v * scale for k, v in boot[m][metric].items()}
            err = [[d["mean"] - d["ci_low"]], [d["ci_high"] - d["mean"]]]
            if metric == "fpr":  # starts at zero, so bars are fair here; macro-F1 sits near 1 and uses points
                ax.bar(i, d["mean"], width=0.55, color=colors[m])
                ax.errorbar(i, d["mean"], yerr=err, fmt="none", ecolor=INK, elinewidth=1.5, capsize=6)
                ax.text(i, d["ci_high"] + 0.004, vn(d["mean"], digits), ha="center", fontsize=13)
            else:
                ax.errorbar(i, d["mean"], yerr=err, fmt="o", color=colors[m], markersize=12, elinewidth=2.5, capsize=7, capthick=2.5)
                ax.text(i + 0.17, d["mean"], vn(d["mean"], digits), va="center", fontsize=13)
        ax.set_xticks(range(3), [MODEL_LABEL[m] for m in MODELS])
        ax.set_xlim(-0.5, 2.6)
        ax.set_title(title)
        ax.yaxis.grid(True)
        ax.tick_params(axis="x", length=0)
        ax.yaxis.set_major_formatter(lambda x, _, d=4 if metric == "macro_f1" else 2: vn(x, d))
        if metric == "fpr":
            ax.set_ylim(0, 0.145)
            ax.yaxis.set_major_locator(plt.MultipleLocator(0.04))
    save(fig, "results.png")


def shap_chart() -> None:
    imp = pd.read_csv(RESULTS_DIR / "shap_importance_per_split.csv", index_col=0)["mean"].head(15)[::-1]
    usual_signs = [f.startswith(("malfind", "ldrmodules")) for f in imp.index]
    fig, ax = plt.subplots(figsize=(7.2, 5.0))
    ax.barh(imp.index, imp.values, height=0.66, color=[PINK if u else BLUE for u in usual_signs])
    for i, v in enumerate(imp.values):
        ax.text(v + 0.1, i, vn(v, 2), va="center", fontsize=11.5)
    ax.set_xlim(0, 10)
    ax.set_xlabel("Trung bình |SHAP| trên 5 lần chia")
    ax.xaxis.grid(True)
    ax.tick_params(axis="y", length=0)
    ax.legend([plt.Rectangle((0, 0), 1, 1, color=c) for c in (BLUE, PINK)],
              ["Số đếm ở mức toàn máy", "malfind, ldrmodules"],
              loc="lower center", bbox_to_anchor=(0.35, 1.0), ncol=2, frameon=False)
    save(fig, "shap.png")


def services_chart() -> None:
    df = pd.read_csv(RESULTS_DIR / "clean_dataset.csv", usecols=["svcscan.nservices", "Class"])
    values = np.arange(385, 396)
    fig, ax = plt.subplots(figsize=(7.6, 3.9))
    for cls, color, shift in [("Benign", BLUE, 0.21), ("Malware", PINK, -0.21)]:
        s = df.loc[df["Class"] == cls, "svcscan.nservices"]
        pct = np.array([(s == v).mean() * 100 for v in values])
        ax.bar(values + shift, pct, width=0.4, color=color, label=cls)
        for v, p in zip(values, pct):
            if p >= 2:
                ax.text(v + shift, p + 1.5, vn(p, 1) + "%", ha="center", fontsize=11.5)
    ax.axvline(390.5, color=INK, linewidth=1.3, linestyle=(0, (4, 3)))
    ax.text(390.65, 88, "ngưỡng 390,5", ha="left", va="center", fontsize=12)
    ax.set_xticks(values)
    ax.set_ylim(0, 108)
    ax.set_xlabel("Số dịch vụ hệ thống (svcscan.nservices)")
    ax.set_ylabel("% số dòng của mỗi lớp")
    ax.yaxis.grid(True)
    ax.legend(loc="lower center", bbox_to_anchor=(0.5, 1.0), ncol=2, frameon=False)
    save(fig, "services.png")


def lofo_chart() -> None:
    lgbm = pd.read_csv(RESULTS_DIR / "lofo_per_family.csv").query("model == 'lightgbm'")
    one = pd.read_csv(RESULTS_DIR / "sensitivity_lofo.csv").query("model == 'one_threshold'")
    df = lgbm.merge(one, on="family", suffixes=("_lgbm", "_one")).sort_values(
        ["family_recall_lgbm", "family_recall_one"], ascending=False).reset_index(drop=True)
    y = np.arange(len(df))[::-1]
    fig, ax = plt.subplots(figsize=(7.4, 5.0))
    ax.scatter(df["family_recall_one"], y, s=105, facecolors="none", edgecolors=PINK, linewidths=2,
               label="Chỉ một ngưỡng trên svcscan.nservices", zorder=3)
    ax.scatter(df["family_recall_lgbm"], y, s=34, color=BLUE, label="LightGBM, 52 đặc trưng", zorder=4)
    ax.set_yticks(y, df["family"])
    ax.set_xlim(0.972, 1.0015)
    ax.xaxis.set_major_formatter(lambda x, _: vn(x, 3))
    ax.set_xlabel("Recall trên họ bị loại khỏi tập huấn luyện")
    ax.grid(True)
    ax.tick_params(axis="y", length=0)
    ax.legend(loc="lower center", bbox_to_anchor=(0.38, 1.0), ncol=2, frameon=False, fontsize=12)
    save(fig, "lofo.png")


def bootstrap_chart() -> None:
    diff = json.loads((RESULTS_DIR / "bootstrap_ci.json").read_text(encoding="utf-8"))["paired_diff"]
    pairs = [("random_forest_minus_logreg", "Random Forest − LogReg"),
             ("lightgbm_minus_logreg", "LightGBM − LogReg"),
             ("lightgbm_minus_random_forest", "LightGBM − Random Forest")]
    fig, axes = plt.subplots(1, 2, figsize=(8.8, 2.9), sharey=True)
    for ax, metric, scale, title, digits in [
        (axes[0], "macro_f1", 1, "Chênh lệch macro-F1", 4),
        (axes[1], "fpr", 100, "Chênh lệch FPR (điểm %)", 2),
    ]:
        for i, (key, _) in enumerate(pairs):
            d = diff[metric][key]
            color = BLUE if d["significant_at_95"] else INK_SECONDARY
            ax.hlines(2 - i, d["ci_low"] * scale, d["ci_high"] * scale, color=color, linewidth=2.4)
            ax.scatter(d["mean_diff"] * scale, 2 - i, s=60, color=color, zorder=3)
        ax.axvline(0, color=INK, linewidth=1.2, linestyle=(0, (4, 3)))
        ax.set_yticks([2, 1, 0], [p[1] for p in pairs])
        ax.set_ylim(-0.5, 2.5)
        ax.set_title(title)
        ax.xaxis.grid(True)
        ax.tick_params(axis="y", length=0)
        ax.xaxis.set_major_locator(plt.MultipleLocator(0.0005 if metric == "macro_f1" else 0.05))
        ax.xaxis.set_major_formatter(lambda x, _, d=digits: vn(x, d))
    save(fig, "bootstrap.png")


if __name__ == "__main__":
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    for chart in (family_chart, models_chart, results_chart, shap_chart, services_chart, lofo_chart, bootstrap_chart):
        chart()
    print("Saved ->", FIG_DIR)
