"""Group-aware stratified cross-validation for baseline + variant models.

Addresses the assignment's experimental requirements:
- stratified/group split (StratifiedGroupKFold on the sample-hash group id,
  so repeated memory dumps of the same binary never straddle train/test)
- >= 3 runs / cross-validation (we use 10-fold, matching the reference paper)
- more than just Accuracy: macro-F1, per-class F1/precision/recall, FPR
- fixed seeds, full per-fold logging (no cherry-picking the best fold)
"""
from __future__ import annotations

import json
import time
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.base import clone
from sklearn.metrics import (
    accuracy_score,
    confusion_matrix,
    f1_score,
    precision_score,
    recall_score,
)
from sklearn.model_selection import StratifiedGroupKFold

from data_prep import get_feature_matrix, load_clean
from modeling import RANDOM_STATE, get_models

N_SPLITS = 10
RESULTS_DIR = Path("results")


def fpr_from_confusion(y_true, y_pred) -> float:
    tn, fp, fn, tp = confusion_matrix(y_true, y_pred, labels=[0, 1]).ravel()
    return fp / (fp + tn) if (fp + tn) > 0 else float("nan")


def evaluate_fold(y_true, y_pred) -> dict:
    return {
        "accuracy": accuracy_score(y_true, y_pred),
        "macro_f1": f1_score(y_true, y_pred, average="macro"),
        "f1_benign": f1_score(y_true, y_pred, pos_label=0),
        "f1_malware": f1_score(y_true, y_pred, pos_label=1),
        "precision_benign": precision_score(y_true, y_pred, pos_label=0, zero_division=0),
        "precision_malware": precision_score(y_true, y_pred, pos_label=1, zero_division=0),
        "recall_benign": recall_score(y_true, y_pred, pos_label=0),
        "recall_malware": recall_score(y_true, y_pred, pos_label=1),
        "fpr": fpr_from_confusion(y_true, y_pred),
    }


def run_cv(X: pd.DataFrame, y: pd.Series, groups: pd.Series) -> pd.DataFrame:
    sgkf = StratifiedGroupKFold(n_splits=N_SPLITS, shuffle=True, random_state=RANDOM_STATE)
    models = get_models()
    rows = []
    for model_name, estimator in models.items():
        for fold, (train_idx, test_idx) in enumerate(sgkf.split(X, y, groups)):
            model = clone(estimator)
            t0 = time.perf_counter()
            model.fit(X.iloc[train_idx], y.iloc[train_idx])
            fit_seconds = time.perf_counter() - t0

            t0 = time.perf_counter()
            y_pred = model.predict(X.iloc[test_idx])
            predict_seconds = time.perf_counter() - t0

            metrics = evaluate_fold(y.iloc[test_idx], y_pred)
            metrics.update(
                {
                    "model": model_name,
                    "fold": fold,
                    "n_train": len(train_idx),
                    "n_test": len(test_idx),
                    "fit_seconds": fit_seconds,
                    "predict_seconds": predict_seconds,
                }
            )
            rows.append(metrics)
            print(
                f"[{model_name}] fold {fold}: macro_f1={metrics['macro_f1']:.4f} "
                f"fpr={metrics['fpr']:.4f} fit={fit_seconds:.2f}s"
            )
    return pd.DataFrame(rows)


def summarize(per_fold: pd.DataFrame) -> dict:
    metric_cols = [
        "accuracy",
        "macro_f1",
        "f1_benign",
        "f1_malware",
        "precision_benign",
        "precision_malware",
        "recall_benign",
        "recall_malware",
        "fpr",
        "fit_seconds",
        "predict_seconds",
    ]
    summary = {}
    for model_name, group in per_fold.groupby("model"):
        summary[model_name] = {
            col: {"mean": float(group[col].mean()), "std": float(group[col].std())}
            for col in metric_cols
        }
    return summary


def main() -> None:
    RESULTS_DIR.mkdir(exist_ok=True)
    df, _ = load_clean()
    X, y, groups, _ = get_feature_matrix(df)

    per_fold = run_cv(X, y, groups)
    per_fold.to_csv(RESULTS_DIR / "cv_per_fold.csv", index=False)

    summary = summarize(per_fold)
    with open(RESULTS_DIR / "cv_summary.json", "w", encoding="utf-8") as f:
        json.dump(summary, f, indent=2)

    print("\n=== Summary (mean ± std over 10 folds) ===")
    for model_name, metrics in summary.items():
        mf1 = metrics["macro_f1"]
        fpr = metrics["fpr"]
        print(f"{model_name:15s} macro-F1={mf1['mean']:.4f}±{mf1['std']:.4f}  FPR={fpr['mean']:.4f}±{fpr['std']:.4f}")


if __name__ == "__main__":
    main()
