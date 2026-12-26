"""Load, clean and split the CIC-MalMem-2022 dataset.

Key data-quality facts discovered during EDA (see results/data_report.json):
- 58,596 rows, perfectly balanced (29,298 Benign / 29,298 Malware).
- 534 fully-duplicated rows and 569 rows that repeat an earlier row on the
  55 feature columns alone (different Filename/Category, same features).
  No conflicting labels among these duplicates, so we drop by features.
- The malware `Filename` column encodes a sample hash plus a dump index,
  e.g. `Ransomware-Ako-<sha256>-1.raw` ... `-10.raw`: the 29,298 malware
  rows are repeated memory snapshots of only 2,906 unique binaries. A
  naive random split leaks near-duplicate snapshots of the same binary
  across train/test. We therefore split malware rows by this sample hash
  (group split) so a given binary is never in both train and test.
- Benign rows all share the literal Filename "Benign" with no per-sample
  id, so no grouping is possible for them; each benign row is treated as
  its own group (documented limitation, not something we can fix from
  this CSV alone).
- Three columns are constant (zero variance) and are dropped:
  pslist.nprocs64bit, handles.nport, svcscan.interactive_process_services.
"""
from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

RAW_CSV = Path("data/MalMem2022.csv")
RESULTS_DIR = Path("results")
LEAK_COLS = ["Category", "Filename"]
CONSTANT_COLS = [
    "pslist.nprocs64bit",
    "handles.nport",
    "svcscan.interactive_process_services",
]


def _extract_group_id(df: pd.DataFrame) -> pd.Series:
    is_malware = df["Class"].eq("Malware")
    sample_hash = df["Filename"].str.replace(r"-\d+\.raw$", "", regex=True)
    group = np.where(is_malware, "M_" + sample_hash, "B_" + df.index.astype(str))
    return pd.Series(group, index=df.index, name="group_id")


def load_clean(csv_path: Path = RAW_CSV) -> tuple[pd.DataFrame, dict]:
    df = pd.read_csv(csv_path)
    report: dict = {"n_raw_rows": int(len(df))}

    feat_cols = [c for c in df.columns if c not in ("Class", *LEAK_COLS)]
    report["n_raw_features"] = len(feat_cols)
    report["class_balance_raw"] = df["Class"].value_counts().to_dict()
    report["n_duplicate_rows_all_cols"] = int(df.duplicated().sum())
    report["n_duplicate_rows_feature_cols"] = int(df.duplicated(subset=feat_cols).sum())

    df["group_id"] = _extract_group_id(df)
    report["n_unique_malware_samples"] = int(
        df.loc[df["Class"].eq("Malware"), "group_id"].nunique()
    )

    before = len(df)
    df = df.drop_duplicates(subset=feat_cols, keep="first").reset_index(drop=True)
    report["n_rows_dropped_as_duplicate"] = int(before - len(df))

    df = df.drop(columns=CONSTANT_COLS)
    report["dropped_constant_columns"] = CONSTANT_COLS

    report["n_rows_final"] = int(len(df))
    report["class_balance_final"] = df["Class"].value_counts().to_dict()
    report["n_groups_final"] = int(df["group_id"].nunique())

    return df, report


def get_feature_matrix(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.Series, pd.Series, pd.Series]:
    y = (df["Class"] == "Malware").astype(int)
    groups = df["group_id"]
    category = df["Category"]
    X = df.drop(columns=["Class", "Category", "Filename", "group_id"])
    return X, y, groups, category


def main() -> None:
    RESULTS_DIR.mkdir(exist_ok=True)
    df, report = load_clean()
    out_csv = RESULTS_DIR / "clean_dataset.csv"
    df.to_csv(out_csv, index=False)
    with open(RESULTS_DIR / "data_report.json", "w", encoding="utf-8") as f:
        json.dump(report, f, indent=2, ensure_ascii=False)
    print(json.dumps(report, indent=2, ensure_ascii=False))
    print(f"\nSaved cleaned dataset -> {out_csv}")


if __name__ == "__main__":
    main()
