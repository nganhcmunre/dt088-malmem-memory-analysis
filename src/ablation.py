"""Two ablations required by the brief (cost/limits + robustness check).

A) Top-K SHAP features only: does trimming 52 -> 15 features keep macro-F1
   while cutting inference cost? (deployment-cost argument)
B) Drop the `svcscan.*` family: svcscan.nservices alone carries ~8x the
   mean |SHAP value| of any other feature (see shap_summary_bar.png). That
   smells like an "environment fingerprint" (clean install vs infected VM
   snapshot) rather than malware behaviour, so we check whether the model
   still classifies well without it -- an honesty check before claiming
   the model has learned something malware-specific.
"""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from sklearn.model_selection import StratifiedGroupKFold

from data_prep import get_feature_matrix, load_clean
from modeling import RANDOM_STATE, get_models
from run_experiment import evaluate_fold

RESULTS_DIR = Path("results")
N_SPLITS = 5


def cv_macro_f1(X: pd.DataFrame, y: pd.Series, groups: pd.Series, model_name: str) -> dict:
    sgkf = StratifiedGroupKFold(n_splits=N_SPLITS, shuffle=True, random_state=RANDOM_STATE)
    rows = []
    for train_idx, test_idx in sgkf.split(X, y, groups):
        model = get_models()[model_name]
        model.fit(X.iloc[train_idx], y.iloc[train_idx])
        y_pred = model.predict(X.iloc[test_idx])
        rows.append(evaluate_fold(y.iloc[test_idx], y_pred))
    df = pd.DataFrame(rows)
    return {"macro_f1_mean": df["macro_f1"].mean(), "macro_f1_std": df["macro_f1"].std(),
            "fpr_mean": df["fpr"].mean(), "fpr_std": df["fpr"].std()}


def main() -> None:
    df, _ = load_clean()
    X, y, groups, _ = get_feature_matrix(df)

    with open(RESULTS_DIR / "shap_stability.json", encoding="utf-8") as f:
        top15 = json.load(f)["top15_features_overall"]

    svcscan_cols = [c for c in X.columns if c.startswith("svcscan.")]

    results = {
        "full_features": {"n_features": X.shape[1], **cv_macro_f1(X, y, groups, "lightgbm")},
        "top15_shap_features": {
            "n_features": len(top15),
            **cv_macro_f1(X[top15], y, groups, "lightgbm"),
        },
        "without_svcscan_family": {
            "n_features": X.shape[1] - len(svcscan_cols),
            "dropped_columns": svcscan_cols,
            **cv_macro_f1(X.drop(columns=svcscan_cols), y, groups, "lightgbm"),
        },
    }

    with open(RESULTS_DIR / "ablation.json", "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2)
    print(json.dumps(results, indent=2))


if __name__ == "__main__":
    main()
