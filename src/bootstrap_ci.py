"""Bootstrap confidence intervals for macro-F1 and FPR, comparing the 3
models more rigorously than mean +/- std over 10 folds.

Resamples the 10 per-fold results (results/cv_per_fold.csv) with
replacement, not raw rows - the fold is the unit of replication here. All
models were evaluated on the same 10 splits, so every model is resampled
with the same fold indices and model differences are paired by fold. With
only 10 folds the
resulting interval is a coarse approximation, not a tight bound; flagged
explicitly in the summary printed below and in the report."""
from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

RESULTS_DIR = Path("results")
N_BOOT = 10000
RANDOM_STATE = 42
METRICS = ["macro_f1", "fpr"]
MODELS = ["logreg", "random_forest", "lightgbm"]


PAIRS = [("random_forest", "logreg"), ("lightgbm", "logreg"), ("lightgbm", "random_forest")]


def main() -> None:
    per_fold = pd.read_csv(RESULTS_DIR / "cv_per_fold.csv").sort_values(["model", "fold"])
    n_folds = per_fold["fold"].nunique()
    idx = np.random.RandomState(RANDOM_STATE).randint(0, n_folds, size=(N_BOOT, n_folds))

    per_model: dict = {}
    boot_cache: dict = {}
    for model in MODELS:
        per_model[model] = {}
        for metric in METRICS:
            vals = per_fold.loc[per_fold["model"] == model, metric].to_numpy()
            boots = vals[idx].mean(axis=1)
            lo, hi = np.percentile(boots, [2.5, 97.5])
            per_model[model][metric] = {
                "mean": float(vals.mean()), "ci_low": float(lo), "ci_high": float(hi),
            }
            boot_cache[(model, metric)] = boots

    diffs: dict = {}
    for metric in METRICS:
        diffs[metric] = {}
        for model, base in PAIRS:
            diff_boots = boot_cache[(model, metric)] - boot_cache[(base, metric)]
            lo, hi = np.percentile(diff_boots, [2.5, 97.5])
            diffs[metric][f"{model}_minus_{base}"] = {
                "mean_diff": per_model[model][metric]["mean"] - per_model[base][metric]["mean"],
                "ci_low": float(lo),
                "ci_high": float(hi),
                "significant_at_95": bool(lo > 0 or hi < 0),
            }

    out = {
        "n_boot": N_BOOT,
        "note": "Bootstrap resamples the 10 CV folds with replacement, not raw rows; model "
                "differences are paired by fold. With n=10 folds the interval is an approximation, not a tight bound.",
        "per_model": per_model,
        "paired_diff": diffs,
    }
    with open(RESULTS_DIR / "bootstrap_ci.json", "w", encoding="utf-8") as f:
        json.dump(out, f, indent=2)

    print(f"=== Bootstrap 95% CI over 10 folds (B={N_BOOT}) ===")
    for model in MODELS:
        mf1, fpr = per_model[model]["macro_f1"], per_model[model]["fpr"]
        print(f"{model:15s} macro-F1={mf1['mean']:.4f} [{mf1['ci_low']:.4f}, {mf1['ci_high']:.4f}]   "
              f"FPR={fpr['mean']:.4f} [{fpr['ci_low']:.4f}, {fpr['ci_high']:.4f}]")

    print("\n=== Paired difference between models (95% CI) ===")
    for metric, d in diffs.items():
        for name, v in d.items():
            tag = "significant" if v["significant_at_95"] else "not significant"
            print(f"{metric:10s} {name:34s} diff={v['mean_diff']:+.5f} "
                  f"CI=[{v['ci_low']:+.5f}, {v['ci_high']:+.5f}]  ({tag})")


if __name__ == "__main__":
    main()
