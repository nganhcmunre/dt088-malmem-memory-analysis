"""Leave-one-family-out (LOFO): train on all malware families except one
held-out family (plus a fixed benign training split), test on that family's
rows plus a fixed held-out benign slice. Stricter generalization check than
the group-stratified K-fold in run_experiment.py, which still sees every
family during training - this asks whether the model detects a malware
family it has NEVER seen."""
from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.base import clone

from modeling import RANDOM_STATE, get_models
from run_experiment import evaluate_fold

RESULTS_DIR = Path("results")
CLEAN_CSV = RESULTS_DIR / "clean_dataset.csv"
BENIGN_TEST_FRACTION = 0.2
NON_FEATURE_COLS = ("Class", "Category", "Filename", "group_id")


def fixed_benign_test_mask(df: pd.DataFrame) -> pd.Series:
    """One fixed random 20% slice of benign rows, held out of training in
    every family-fold so each fold's test set has both classes."""
    benign_idx = df.index[df["Class"].eq("Benign")]
    rng = np.random.RandomState(RANDOM_STATE)
    n_test = int(len(benign_idx) * BENIGN_TEST_FRACTION)
    test_idx = rng.choice(benign_idx.values, size=n_test, replace=False)
    return df.index.isin(test_idx)


def main() -> None:
    df = pd.read_csv(CLEAN_CSV)
    feature_cols = [c for c in df.columns if c not in NON_FEATURE_COLS]
    y_all = (df["Class"] == "Malware").astype(int)

    held_out_benign = fixed_benign_test_mask(df)
    families = sorted(df.loc[df["Class"].eq("Malware"), "Category"].unique())
    models = get_models()

    rows = []
    for family in families:
        family_mask = df["Category"].eq(family)
        test_mask = (family_mask | held_out_benign).to_numpy()
        train_mask = (~family_mask & ~held_out_benign).to_numpy()

        X_train, y_train = df.loc[train_mask, feature_cols], y_all[train_mask]
        X_test, y_test = df.loc[test_mask, feature_cols], y_all[test_mask]
        family_in_test = family_mask.to_numpy()[test_mask]

        for model_name, estimator in models.items():
            model = clone(estimator)
            model.fit(X_train, y_train)
            y_pred = model.predict(X_test)
            metrics = evaluate_fold(y_test, y_pred)
            family_recall = float((y_pred[family_in_test] == 1).mean())
            rows.append({
                "family": family,
                "model": model_name,
                "n_family_test": int(family_mask.sum()),
                "n_benign_test": int(held_out_benign.sum()),
                **metrics,
                "family_recall": family_recall,
            })
            print(f"[{family:24s}] {model_name:14s} macro_f1={metrics['macro_f1']:.4f} "
                  f"family_recall={family_recall:.4f}")

    per_family = pd.DataFrame(rows)
    per_family.to_csv(RESULTS_DIR / "lofo_per_family.csv", index=False)

    summary = {}
    for model_name, g in per_family.groupby("model"):
        worst = g.loc[g["family_recall"].idxmin()]
        summary[model_name] = {
            "macro_f1_mean": float(g["macro_f1"].mean()),
            "macro_f1_std": float(g["macro_f1"].std()),
            "fpr_mean": float(g["fpr"].mean()),
            "fpr_std": float(g["fpr"].std()),
            "family_recall_mean": float(g["family_recall"].mean()),
            "family_recall_std": float(g["family_recall"].std()),
            "worst_family": worst["family"],
            "worst_family_recall": float(worst["family_recall"]),
        }
    with open(RESULTS_DIR / "lofo_summary.json", "w", encoding="utf-8") as f:
        json.dump(summary, f, indent=2, ensure_ascii=False)

    print(f"\n=== LOFO summary (mean over {len(families)} held-out families) ===")
    for name, s in summary.items():
        print(f"{name:15s} macro-F1={s['macro_f1_mean']:.4f}  "
              f"family_recall={s['family_recall_mean']:.4f}  "
              f"worst={s['worst_family']} ({s['worst_family_recall']:.4f})")


if __name__ == "__main__":
    main()
