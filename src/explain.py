"""SHAP explainability for the LightGBM model, incl. explanation stability.

"Explanation stability" (required by the assignment) is measured as the
pairwise Spearman rank correlation of the mean(|SHAP value|) feature
ranking across 5 independent group-stratified splits: if the model relied
on noise, the important-feature ranking would reshuffle between splits.
"""
from __future__ import annotations

import json
from itertools import combinations
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import shap
from scipy.stats import spearmanr
from sklearn.model_selection import StratifiedGroupKFold

from data_prep import get_feature_matrix, load_clean
from modeling import RANDOM_STATE, get_models

RESULTS_DIR = Path("results")
FIG_DIR = RESULTS_DIR / "figures"
N_SPLITS = 5


def main() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    df, _ = load_clean()
    X, y, groups, category = get_feature_matrix(df)

    sgkf = StratifiedGroupKFold(n_splits=N_SPLITS, shuffle=True, random_state=RANDOM_STATE)
    importances = []
    first_split_artifacts = None

    for split_id, (train_idx, test_idx) in enumerate(sgkf.split(X, y, groups)):
        model = get_models()["lightgbm"]
        model.fit(X.iloc[train_idx], y.iloc[train_idx])

        explainer = shap.TreeExplainer(model)
        shap_values = explainer.shap_values(X.iloc[test_idx])
        if isinstance(shap_values, list):  # older shap API returns per-class list
            shap_values = shap_values[1]

        mean_abs = np.abs(shap_values).mean(axis=0)
        importances.append(pd.Series(mean_abs, index=X.columns, name=f"split_{split_id}"))

        if split_id == 0:
            first_split_artifacts = (model, explainer, shap_values, X.iloc[test_idx], y.iloc[test_idx], test_idx)

    imp_df = pd.concat(importances, axis=1)
    imp_df["mean"] = imp_df.mean(axis=1)
    imp_df = imp_df.sort_values("mean", ascending=False)
    imp_df.to_csv(RESULTS_DIR / "shap_importance_per_split.csv")

    # Explanation stability: Spearman correlation of rankings between splits.
    rank_df = imp_df.drop(columns="mean").rank(ascending=False)
    pairs = list(combinations(rank_df.columns, 2))
    corrs = [spearmanr(rank_df[a], rank_df[b]).correlation for a, b in pairs]
    stability = {
        "n_splits": N_SPLITS,
        "pairwise_spearman_mean": float(np.mean(corrs)),
        "pairwise_spearman_std": float(np.std(corrs)),
        "pairwise_spearman_min": float(np.min(corrs)),
        "top15_features_overall": imp_df.head(15).index.tolist(),
    }
    with open(RESULTS_DIR / "shap_stability.json", "w", encoding="utf-8") as f:
        json.dump(stability, f, indent=2)
    print("Explanation stability (mean pairwise Spearman rank corr of top features):")
    print(json.dumps(stability, indent=2))

    # Plots from the first split (representative).
    model, explainer, shap_values, X_test, y_test, test_idx = first_split_artifacts

    plt.figure()
    shap.summary_plot(shap_values, X_test, show=False, max_display=15)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "shap_summary_beeswarm.png", dpi=150)
    plt.close()

    plt.figure()
    shap.summary_plot(shap_values, X_test, plot_type="bar", show=False, max_display=15)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "shap_summary_bar.png", dpi=150)
    plt.close()

    # Save per-sample SHAP + metadata for error analysis.
    y_pred = model.predict(X_test)
    err_df = pd.DataFrame(
        {
            "y_true": y_test.values,
            "y_pred": y_pred,
            "category": category.iloc[test_idx].values,
        }
    )
    err_df.to_csv(RESULTS_DIR / "split0_predictions.csv", index=False)
    print(f"\nSaved SHAP figures -> {FIG_DIR}")


if __name__ == "__main__":
    main()
