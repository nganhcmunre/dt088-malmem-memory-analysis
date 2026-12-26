"""Checks on how much the near-perfect scores can be trusted.

A) Grouping by hash only. `group_id` in data_prep.py is family + hash, but 19
   binaries are listed under two families, so their dumps can still end up on
   both sides of a split. Re-run the 10-fold CV with groups = hash.
B) LOFO without shared binaries. Same 19 binaries: when one of their families
   is held out, drop their rows (listed under the other family) from training.
C) One-threshold model. A depth-1 decision tree (one feature, one cut) under
   the same splits: if this already separates the classes, the task is easy.
D) Feature direction. Class medians and AUROC for features usually read as
   signs of malicious behaviour (malfind, ldrmodules) and for host-level counts.
E) What LOFO misses. Host-level counts of the malware rows LightGBM misses when
   their family is held out.
"""
from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd
from sklearn.base import clone
from sklearn.metrics import roc_auc_score
from sklearn.model_selection import StratifiedGroupKFold
from sklearn.tree import DecisionTreeClassifier

from leave_one_family_out import CLEAN_CSV, NON_FEATURE_COLS, fixed_benign_test_mask
from modeling import RANDOM_STATE, get_models
from run_experiment import N_SPLITS, RESULTS_DIR, evaluate_fold

DIRECTION_FEATURES = [
    "svcscan.nservices", "svcscan.kernel_drivers", "svcscan.shared_process_services",
    "handles.avg_handles_per_proc", "dlllist.avg_dlls_per_proc",
    "malfind.ninjections", "malfind.uniqueInjections", "ldrmodules.not_in_load",
]


def main() -> None:
    df = pd.read_csv(CLEAN_CSV)
    X = df[[c for c in df.columns if c not in NON_FEATURE_COLS]]
    y = (df["Class"] == "Malware").astype(int)
    is_malware = df["Class"].eq("Malware")

    # Malware group ids look like "M_<Family>-<hash>"; benign rows keep their own id.
    hash_id = df["group_id"].where(~is_malware, df["group_id"].str.rsplit("-", n=1).str[-1])
    families_per_hash = df[is_malware].groupby(hash_id[is_malware])["Category"].nunique()
    shared = set(families_per_hash[families_per_hash > 1].index)
    out: dict = {
        "shared_binaries": {
            "n_family_hash_groups": int(df.loc[is_malware, "group_id"].nunique()),
            "n_unique_hashes": int(hash_id[is_malware].nunique()),
            "n_hashes_in_two_families": len(shared),
            "n_rows": int(hash_id.isin(shared).sum()),
        }
    }

    models = {**get_models(), "one_threshold": DecisionTreeClassifier(max_depth=1, random_state=RANDOM_STATE)}

    rows, cuts = [], []
    sgkf = StratifiedGroupKFold(n_splits=N_SPLITS, shuffle=True, random_state=RANDOM_STATE)
    for tr, te in sgkf.split(X, y, hash_id):
        assert not set(hash_id.iloc[tr]) & set(hash_id.iloc[te])
        for name, est in models.items():
            m = clone(est).fit(X.iloc[tr], y.iloc[tr])
            rows.append({"model": name, **evaluate_fold(y.iloc[te], m.predict(X.iloc[te]))})
            if name == "one_threshold":
                cuts.append((X.columns[m.tree_.feature[0]], float(m.tree_.threshold[0])))
    cv = pd.DataFrame(rows).groupby("model")[["accuracy", "macro_f1", "fpr", "recall_malware"]].agg(["mean", "std"])
    out["cv_hash_groups"] = {
        m: {f"{a}_{b}": float(cv.loc[m, (a, b)]) for a, b in cv.columns} for m in cv.index
    }
    out["one_threshold_cuts"] = [{"feature": f, "threshold": t} for f, t in cuts]

    held_benign = fixed_benign_test_mask(df)
    lofo, missed, lofo_cuts = [], [], []
    for family in sorted(df.loc[is_malware, "Category"].unique()):
        fam = df["Category"].eq(family)
        leaked = hash_id.isin(set(hash_id[fam])) & ~fam & is_malware
        tr = (~fam & ~held_benign & ~leaked).to_numpy()
        te = (fam | held_benign).to_numpy()
        for name, est in models.items():
            m = clone(est).fit(X[tr], y[tr])
            pred = m.predict(X[te])
            if name == "one_threshold":
                lofo_cuts.append((X.columns[m.tree_.feature[0]], float(m.tree_.threshold[0])))
            if name == "lightgbm":
                missed.append(df[te][fam.to_numpy()[te] & (pred == 0)])
            lofo.append({
                "family": family, "model": name, "n_leaked_rows_removed": int(leaked.sum()),
                "family_recall": float((pred[fam.to_numpy()[te]] == 1).mean()),
                **evaluate_fold(y[te], pred),
            })
    lofo = pd.DataFrame(lofo)
    lofo.to_csv(RESULTS_DIR / "sensitivity_lofo.csv", index=False)
    out["lofo_no_shared_binaries"] = {
        m: {
            "macro_f1_mean": float(g["macro_f1"].mean()), "macro_f1_std": float(g["macro_f1"].std()),
            "family_recall_mean": float(g["family_recall"].mean()),
            "family_recall_std": float(g["family_recall"].std()),
            "fpr_mean": float(g["fpr"].mean()),
            "worst_family": g.loc[g["family_recall"].idxmin(), "family"],
            "worst_family_recall": float(g["family_recall"].min()),
            "n_families_recall_1": int(np.isclose(g["family_recall"], 1.0).sum()),
        }
        for m, g in lofo.groupby("model")
    }

    out["one_threshold_cuts_lofo"] = sorted({f"{f} <= {t}" for f, t in lofo_cuts})
    missed = pd.concat(missed)
    host_cols = ["svcscan.nservices", "svcscan.kernel_drivers"]
    out["lofo_missed_by_lightgbm"] = {
        "n_rows": len(missed),
        "by_family": missed["Category"].value_counts().to_dict(),
        "host_counts": missed.groupby(host_cols).size().rename("n_rows").reset_index().to_dict("records"),
        "malware_rows_with_nservices_above_390.5": int((X["svcscan.nservices"].gt(390.5) & is_malware).sum()),
    }

    out["feature_direction"] = {
        f: {
            "median_benign": float(X.loc[~is_malware, f].median()),
            "median_malware": float(X.loc[is_malware, f].median()),
            "auroc_higher_means_malware": float(roc_auc_score(y, X[f])),
        }
        for f in DIRECTION_FEATURES
    }
    kd = X["svcscan.kernel_drivers"]
    out["kernel_drivers_222_rule"] = {
        "benign_with_222": int((kd.eq(222) & ~is_malware).sum()), "n_benign": int((~is_malware).sum()),
        "malware_with_222": int((kd.eq(222) & is_malware).sum()), "n_malware": int(is_malware.sum()),
        "accuracy_if_222_means_benign": float((kd.eq(222) == ~is_malware).mean()),
    }

    with open(RESULTS_DIR / "sensitivity_checks.json", "w", encoding="utf-8") as f:
        json.dump(out, f, indent=2, ensure_ascii=False)
    print(json.dumps(out, indent=2))


if __name__ == "__main__":
    main()
