"""Fast, presentable live demo (~10s): train once, predict one sample,
explain it locally with SHAP. Use this when asked to "run it live" instead
of the full 10-fold run_experiment.py (which takes ~1-2 min for all models).
"""
from __future__ import annotations

import argparse
import time

import numpy as np
import shap
from sklearn.model_selection import StratifiedGroupKFold
from sklearn.metrics import accuracy_score, f1_score

from data_prep import get_feature_matrix, load_clean
from modeling import RANDOM_STATE, get_models
from run_experiment import evaluate_fold


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--index", type=int, default=None,
                    help="Position of the test-set row to explain (0-based). "
                         "Omit to auto-pick the first malware row.")
    return p.parse_args()


def main() -> None:
    args = parse_args()
    print("1) Loading + cleaning CIC-MalMem-2022 ...")
    df, report = load_clean()
    X, y, groups, category = get_feature_matrix(df)
    print(f"   -> {report['n_rows_final']:,} rows, {X.shape[1]} features, "
          f"{report['n_groups_final']:,} independent sample-groups\n")

    print("2) Group-stratified split (one fold, same scheme as the full CV) ...")
    sgkf = StratifiedGroupKFold(n_splits=10, shuffle=True, random_state=RANDOM_STATE)
    train_idx, test_idx = next(iter(sgkf.split(X, y, groups)))
    print(f"   -> train={len(train_idx):,} rows, test={len(test_idx):,} rows "
          f"(no sample's memory dumps appear in both)\n")

    print("3) Training LightGBM (improved model) ...")
    model = get_models()["lightgbm"]
    t0 = time.perf_counter()
    model.fit(X.iloc[train_idx], y.iloc[train_idx])
    print(f"   -> fit in {time.perf_counter() - t0:.2f}s\n")

    y_pred = model.predict(X.iloc[test_idx])
    y_true = y.iloc[test_idx]
    metrics = evaluate_fold(y_true, y_pred)
    acc = accuracy_score(y_true, y_pred)
    print("4) Held-out evaluation on this fold:")
    print(f"   accuracy   = {acc:.4f}")
    print(f"   macro-F1   = {metrics['macro_f1']:.4f}")
    print(f"   FPR        = {metrics['fpr']:.4%}")
    print(f"   F1 benign  = {metrics['f1_benign']:.4f}   F1 malware = {metrics['f1_malware']:.4f}\n")

    print("5) Local explanation (SHAP) for one sample from the test set:")
    cat_test = category.iloc[test_idx].reset_index(drop=True)
    X_test = X.iloc[test_idx].reset_index(drop=True)
    y_test = y_true.reset_index(drop=True)
    if args.index is not None:
        if not (0 <= args.index < len(X_test)):
            raise SystemExit(f"--index must be in [0, {len(X_test) - 1}] for this test split")
        sample_pos = args.index
    else:
        sample_pos = np.where((y_test.values == 1) & (cat_test != "Benign"))[0][0]
    sample_row = X_test.iloc[[sample_pos]]
    family = cat_test.iloc[sample_pos]
    pred_label = "Malware" if model.predict(sample_row)[0] == 1 else "Benign"

    explainer = shap.TreeExplainer(model)
    sv = explainer.shap_values(sample_row)
    if isinstance(sv, list):
        sv = sv[1]
    contrib = sorted(zip(X.columns, sv[0]), key=lambda kv: -abs(kv[1]))[:5]

    print(f"   Sample family (ground truth): {family}")
    print(f"   Model prediction: {pred_label}")
    print("   Top-5 features pushing this decision:")
    for feat, val in contrib:
        direction = "-> Malware" if val > 0 else "-> Benign"
        print(f"     {feat:35s} shap={val:+.3f}  {direction}  (value={sample_row[feat].values[0]})")

    print("\nDone. (Full 10-fold results for all 3 models: python src/run_experiment.py)")


if __name__ == "__main__":
    main()
