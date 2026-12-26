"""Figures and extra statistics for the final report (results/figures/report/, results/report_extra.json).

Every chart is drawn from files in results/ or from the cleaned dataset. The diagrams only show
steps and counts that already appear in the code or in results/. Run from the project root:
    python src/make_report_figures.py
"""
from __future__ import annotations

import csv
import json
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
from sklearn.metrics import roc_auc_score

sys.path.insert(0, str(Path(__file__).resolve().parent))
RES = Path("results")
OUT = RES / "figures" / "report"
OUT.mkdir(parents=True, exist_ok=True)

INK, INK2, GRID = "#231d1a", "#5c534b", "#d9d4cb"
BLUE, PINK, PURPLE, GOLD, GREEN = "#2D8FBF", "#D1687E", "#6B5CB5", "#C9A227", "#5E9C5A"
FILL = {"in": "#E3F1F8", "proc": "#F3EFE6", "out": "#F8E5EA", "note": "#FFFFFF"}
plt.rcParams.update({
    "font.family": "Times New Roman", "font.size": 12, "text.color": INK,
    "axes.edgecolor": GRID, "axes.labelcolor": INK2, "axes.spines.top": False, "axes.spines.right": False,
    "axes.axisbelow": True, "grid.color": GRID, "grid.linewidth": 0.6,
    "xtick.color": INK2, "ytick.color": INK2, "savefig.dpi": 200,
})


def vn(x, d=4):
    return f"{x:.{d}f}".replace(".", ",")


def thousands(n):
    return f"{int(n):,}".replace(",", ".")


def save(fig, name):
    fig.savefig(OUT / f"{name}.png", bbox_inches="tight", facecolor="white")
    plt.close(fig)


# ------------------------------------------------------------------ diagram helpers
def canvas(w, h):
    fig, ax = plt.subplots(figsize=(w, h))
    ax.set_xlim(0, w)
    ax.set_ylim(0, h)
    ax.axis("off")
    return fig, ax


def box(ax, x, y, w, h, text, kind="proc", size=11, bold=False):
    ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.02,rounding_size=0.08",
                                fc=FILL[kind], ec=INK, lw=1.1))
    ax.text(x + w / 2, y + h / 2, text, ha="center", va="center", fontsize=size,
            fontweight="bold" if bold else "normal", linespacing=1.25)


def arrow(ax, x1, y1, x2, y2, text=None, rad=0.0):
    ax.add_patch(FancyArrowPatch((x1, y1), (x2, y2), arrowstyle="-|>", mutation_scale=13,
                                 color=INK, lw=1.1, connectionstyle=f"arc3,rad={rad}"))
    if text:
        ax.text((x1 + x2) / 2, (y1 + y2) / 2 + 0.12, text, ha="center", va="bottom", fontsize=9.5, color=INK2)


def chain(ax, items, y, h, x0=0.1, gap=0.35, w=None, size=10.5, kinds=None):
    w = w or (ax.get_xlim()[1] - x0 * 2 - gap * (len(items) - 1)) / len(items)
    xs = []
    for i, t in enumerate(items):
        x = x0 + i * (w + gap)
        box(ax, x, y, w, h, t, (kinds or ["proc"] * len(items))[i], size)
        if i:
            arrow(ax, x - gap, y + h / 2, x, y + h / 2)
        xs.append(x)
    return xs, w


# ---------------------------------------------------------------------------- data
df = pd.read_csv(RES / "clean_dataset.csv")
FEATURES = [c for c in df.columns if "." in c]
y = (df["Class"] == "Malware").astype(int)
raw = pd.read_csv("data/MalMem2022.csv")
CV = pd.read_csv(RES / "cv_per_fold.csv")
REPORT = json.loads((RES / "data_report.json").read_text(encoding="utf-8"))
SENS = json.loads((RES / "sensitivity_checks.json").read_text(encoding="utf-8"))
ABL = json.loads((RES / "ablation.json").read_text(encoding="utf-8"))


# ------------------------------------------------------------------ extra statistics
def extra_stats():
    auroc = {f: float(roc_auc_score(y, df[f])) for f in FEATURES}
    sep = {f: max(a, 1 - a) for f, a in auroc.items()}
    pick = ["svcscan.nservices", "svcscan.kernel_drivers", "svcscan.shared_process_services",
            "handles.avg_handles_per_proc", "dlllist.avg_dlls_per_proc", "pslist.avg_threads",
            "callbacks.ncallbacks", "malfind.ninjections", "ldrmodules.not_in_load", "psxview.not_in_pslist"]
    by_class = {}
    for f in pick:
        q = df.groupby("Class")[f].quantile([0.25, 0.5, 0.75]).unstack()
        by_class[f] = {c: [float(v) for v in q.loc[c]] for c in ("Benign", "Malware")}
    groups = sorted({f.split(".")[0] for f in FEATURES})
    per_group = {g: {"n": sum(f.startswith(g + ".") for f in FEATURES),
                     "n_sep_0.9": sum(sep[f] >= 0.9 for f in FEATURES if f.startswith(g + ".")),
                     "best": max((f for f in FEATURES if f.startswith(g + ".")), key=sep.get)} for g in groups}
    nunique = df[FEATURES].nunique()
    out = {
        "raw_missing_values": int(raw.isna().sum().sum()),
        "raw_infinite_values": int(np.isinf(raw.select_dtypes("number")).sum().sum()),
        "auroc_higher_means_malware": auroc,
        "n_features_separation_ge_0.9": sum(v >= 0.9 for v in sep.values()),
        "n_features_separation_ge_0.99": sum(v >= 0.99 for v in sep.values()),
        "per_group": per_group,
        "quartiles_by_class": by_class,
        "n_features_with_le_5_values": int((nunique <= 5).sum()),
        "fit_seconds_mean": CV.groupby("model")["fit_seconds"].mean().to_dict(),
        "predict_seconds_mean": CV.groupby("model")["predict_seconds"].mean().to_dict(),
        "n_test_per_fold": [int(CV["n_test"].min()), int(CV["n_test"].max())],
        "n_train_per_fold": [int(CV["n_train"].min()), int(CV["n_train"].max())],
        "malware_rows_per_hash": df[df.Class == "Malware"].groupby(
            df["Filename"].str.replace(r"-\d+\.raw$", "", regex=True).str.split("-").str[-1]).size().describe().to_dict(),
    }
    (RES / "report_extra.json").write_text(json.dumps(out, indent=2, ensure_ascii=False), encoding="utf-8")
    return out


# --------------------------------------------------------------------------- diagrams
def fig_memory_sources():
    fig, ax = canvas(9.6, 4.3)
    box(ax, 0.1, 1.55, 1.7, 1.2, "Bản chụp RAM\n(tệp .raw)", "in", 11, True)
    plugins = [("pslist", "tiến trình"), ("dlllist", "DLL đã nạp"), ("handles", "handle đang mở"),
               ("ldrmodules", "module bị ẩn"), ("malfind", "vùng nhớ nghi tiêm mã"), ("psxview", "tiến trình bị giấu"),
               ("modules", "driver nhân"), ("svcscan", "dịch vụ hệ thống"), ("callbacks", "callback nhân")]
    for i, (p, d) in enumerate(plugins):
        yy = 3.85 - i * 0.43
        box(ax, 2.6, yy - 0.17, 3.6, 0.36, f"{p}: {d}", "proc", 10)
        arrow(ax, 1.8, 2.15, 2.6, yy, rad=0)
        arrow(ax, 6.2, yy, 7.0, 2.15, rad=0)
    ax.text(4.4, 4.2, "Plugin của Volatility", ha="center", fontsize=11, fontweight="bold")
    box(ax, 7.0, 1.55, 2.5, 1.2, "Vectơ 55 đặc trưng số\n(một dòng dữ liệu)", "out", 11, True)
    save(fig, "memory_sources")


def fig_paper_vs_project():
    fig, ax = canvas(10, 3.6)
    ax.text(0.1, 3.35, "Bài báo nền [1]", fontsize=12, fontweight="bold")
    chain(ax, ["Tệp PE (abuse.ch)\n+ tệp benign", "Gom cụm TLSH\n74.712 → 14.761", "Symbolic exec.\n(Angr, 600 s/mẫu)",
               "Chuỗi lời gọi API", "auto-sklearn\nCV 5 và 10 fold", "SHAP"], 2.0, 1.05, size=9.8)
    ax.text(0.1, 1.55, "Đồ án DT088", fontsize=12, fontweight="bold")
    chain(ax, ["CIC-MalMem\n-2022", "Làm sạch, gom\nnhóm theo mẫu", "Đặc trưng bộ nhớ\ncó sẵn (52)",
               "LogReg, RF,\nLightGBM", "CV 10 fold theo\nnhóm, bootstrap", "SHAP, ablation,\nLOFO, độ nhạy"],
          0.2, 1.05, size=9.8, kinds=["in", "proc", "proc", "proc", "proc", "out"])
    save(fig, "paper_vs_project")


def fig_research_model():
    fig, ax = canvas(10, 2.6)
    box(ax, 0.1, 0.55, 2.3, 1.5, "ĐẦU VÀO\nBảng đặc trưng bộ nhớ\nCIC-MalMem-2022\n(55 cột số + nhãn)", "in", 10.5)
    box(ax, 2.95, 0.55, 4.1, 1.5, "XỬ LÝ\nLàm sạch → gom nhóm theo mẫu → chia 10 fold\n→ huấn luyện 3 mô hình → đánh giá\n"
        "→ giải thích SHAP → các kiểm tra bổ sung", "proc", 10.5)
    box(ax, 7.6, 0.55, 2.3, 1.5, "ĐẦU RA\nNhãn Benign/Malware,\nchỉ số đánh giá,\nđặc trưng quan trọng", "out", 10.5)
    arrow(ax, 2.4, 1.3, 2.95, 1.3)
    arrow(ax, 7.05, 1.3, 7.6, 1.3)
    ax.text(5.0, 0.2, "Phạm vi: phân loại hai lớp trên dữ liệu đã trích sẵn; không chạy mẫu malware, không xử lý ảnh RAM thô",
            ha="center", fontsize=9.5, color=INK2, style="italic")
    save(fig, "research_model")


def fig_dataset_creation():
    fig, ax = canvas(10, 3.4)
    ax.text(0.1, 3.1, "Lớp Malware", fontsize=11.5, fontweight="bold", color=PINK)
    chain(ax, ["2.916 mẫu từ\nVirusTotal", "Chạy trong máy ảo\nWindows 10\n(2 GB RAM)", "Chụp RAM 10 lần,\ncách nhau 15 giây",
               "Volatility trích\n55 đặc trưng", "29.298 dòng\nmalware"], 1.85, 1.0, size=10,
          kinds=["in", "proc", "proc", "proc", "out"])
    ax.text(0.1, 1.45, "Lớp Benign", fontsize=11.5, fontweight="bold", color=BLUE)
    chain(ax, ["Hoạt động\nbình thường của\nngười dùng", "Chụp RAM", "Volatility trích\n55 đặc trưng",
               "Tăng mẫu bằng\nSMOTE", "29.298 dòng\nbenign"], 0.2, 1.0, size=10, kinds=["in", "proc", "proc", "proc", "out"])
    save(fig, "dataset_creation")


def fig_preprocessing():
    fig, ax = canvas(10, 2.5)
    xs, w = chain(ax, [f"Dữ liệu gốc\n{thousands(REPORT['n_raw_rows'])} dòng\n55 đặc trưng",
                       "Kiểm tra ô thiếu\nvà giá trị vô hạn:\nkhông có",
                       f"Bỏ {REPORT['n_rows_dropped_as_duplicate']} dòng trùng\ntrên 55 đặc trưng",
                       "Bỏ 3 cột\nchỉ có một giá trị",
                       f"Dữ liệu sạch\n{thousands(REPORT['n_rows_final'])} dòng\n52 đặc trưng"],
                  0.95, 1.25, size=10, kinds=["in", "proc", "proc", "proc", "out"])
    box(ax, xs[2], 0.05, w * 3 + 0.7, 0.6, "Tách hash từ Filename → mã nhóm (2.906 nhóm malware,\nmỗi dòng benign là một nhóm)", "note", 9.5)
    arrow(ax, xs[4] + w / 2, 0.95, xs[4] + w / 2, 0.65)
    save(fig, "preprocessing")


def fig_split_scheme():
    fig, ax = canvas(10, 3.0)
    rng = np.random.RandomState(3)
    for row, (title, test_cells) in enumerate([("Chia ngẫu nhiên theo dòng", None), ("Chia theo nhóm (StratifiedGroupKFold)", None)]):
        y0 = 1.75 - row * 1.5
        ax.text(0.1, y0 + 0.85, title, fontsize=11, fontweight="bold")
        for s in range(3):
            ax.text(0.1, y0 + 0.4 - s * 0.0, "", fontsize=9)
            for k in range(10):
                x = 0.3 + s * 3.25 + k * 0.29
                test = (rng.rand() < 0.3) if row == 0 else (s == 1)
                ax.add_patch(plt.Rectangle((x, y0), 0.25, 0.5, fc=PINK if test else "#FFFFFF", ec=INK, lw=0.8))
            ax.text(0.3 + s * 3.25 + 1.45, y0 - 0.28, f"mẫu {chr(65 + s)}: 10 bản chụp", ha="center", fontsize=9.5, color=INK2)
    ax.add_patch(plt.Rectangle((7.6, 2.75), 0.22, 0.18, fc=PINK, ec=INK, lw=0.8))
    ax.text(7.9, 2.84, "bản chụp ở tập kiểm tra", va="center", fontsize=9.5)
    save(fig, "split_scheme")


def fig_architecture():
    fig, ax = canvas(10, 5.0)
    box(ax, 0.1, 3.7, 2.2, 1.0, "data/MalMem2022.csv\n(58.596 × 58)", "in", 10)
    box(ax, 2.9, 3.7, 2.4, 1.0, "data_prep.py\nlàm sạch, mã nhóm", "proc", 10)
    box(ax, 5.9, 3.7, 4.0, 1.0, "run_experiment.py\nStratifiedGroupKFold 10 fold, 3 mô hình", "proc", 10)
    arrow(ax, 2.3, 4.2, 2.9, 4.2)
    arrow(ax, 5.3, 4.2, 5.9, 4.2)
    mods = [("explain.py", "SHAP, độ ổn định"), ("ablation.py", "15 đặc trưng, bỏ svcscan"),
            ("leave_one_family_out.py", "15 họ chưa thấy"), ("bootstrap_ci.py", "KTC 95% theo cặp"),
            ("sensitivity_checks.py", "nhóm theo hash, một ngưỡng"), ("demo.py", "dự đoán một mẫu")]
    for i, (n, d) in enumerate(mods):
        x = 0.1 + (i % 3) * 3.3
        yy = 2.05 - (i // 3) * 1.1
        box(ax, x, yy, 3.0, 0.85, f"{n}\n{d}", "proc", 9.8)
    arrow(ax, 7.9, 3.7, 7.9, 2.9)
    ax.text(8.0, 3.25, "kết quả theo fold", fontsize=9.5, color=INK2)
    arrow(ax, 4.1, 3.7, 4.1, 2.9)
    ax.text(4.2, 3.25, "dữ liệu sạch", fontsize=9.5, color=INK2)
    box(ax, 0.1, 0.0, 9.8, 0.62, "results/: *.json, *.csv, figures/  →  make_final_charts.py, make_report_figures.py  →  báo cáo và slide",
        "out", 10)
    save(fig, "architecture")


def fig_models_schema():
    fig, axes = plt.subplots(1, 3, figsize=(10.5, 3.3))
    for ax in axes:
        ax.set_xlim(0, 3.4)
        ax.set_ylim(0, 3.2)
        ax.axis("off")
    a = axes[0]
    a.set_title("Logistic Regression", fontsize=12, fontweight="bold")
    for i in range(5):
        box(a, 0.05, 2.6 - i * 0.55, 0.6, 0.38, f"x{i + 1}" if i < 4 else "…", "in", 10)
        arrow(a, 0.65, 2.79 - i * 0.55, 1.45, 1.6)
    box(a, 1.45, 1.3, 0.8, 0.6, "Σ wᵢxᵢ + b", "proc", 10)
    box(a, 2.45, 1.3, 0.9, 0.6, "σ(z)\n→ P(malware)", "out", 9.5)
    arrow(a, 2.25, 1.6, 2.45, 1.6)
    a = axes[1]
    a.set_title("Random Forest (bagging)", fontsize=12, fontweight="bold")
    box(a, 0.9, 2.55, 1.6, 0.45, "Dữ liệu huấn luyện", "in", 10)
    for i in range(3):
        x = 0.1 + i * 1.15
        box(a, x, 1.45, 0.95, 0.55, f"Cây {i + 1}" if i < 2 else "Cây 300", "proc", 10)
        arrow(a, 1.7, 2.55, x + 0.47, 2.0)
        arrow(a, x + 0.47, 1.45, 1.7, 0.75)
    a.text(1.7, 2.2, "mẫu bootstrap", ha="center", fontsize=9, color=INK2)
    box(a, 0.9, 0.2, 1.6, 0.55, "Bỏ phiếu đa số", "out", 10)
    a = axes[2]
    a.set_title("LightGBM (boosting)", fontsize=12, fontweight="bold")
    for i in range(3):
        x = 0.05 + i * 1.15
        box(a, x, 1.7, 0.95, 0.55, ["Cây 1", "Cây 2", "Cây 400"][i], "proc", 10)
        if i:
            arrow(a, x - 0.2, 1.97, x, 1.97)
    a.text(1.7, 2.5, "mỗi cây học phần sai số còn lại", ha="center", fontsize=9.5, color=INK2)
    box(a, 0.55, 0.35, 2.3, 0.6, "F(x) = Σ η·hₘ(x) → σ", "out", 10)
    arrow(a, 1.7, 1.7, 1.7, 0.95)
    fig.tight_layout()
    save(fig, "models_schema")


def fig_protocol():
    fig, ax = canvas(10, 2.6)
    chain(ax, ["Dữ liệu sạch\n+ mã nhóm", "Chia 10 fold\ntheo nhóm\n(seed 42)", "Huấn luyện trên\n9 fold",
               "Dự đoán\nfold còn lại", "Tính macro-F1,\nFPR, thời gian", "Trung bình\n± độ lệch chuẩn"],
          1.15, 1.05, size=10, kinds=["in", "proc", "proc", "proc", "proc", "out"])
    ax.annotate("", xy=(3.75, 1.1), xytext=(6.4, 1.1),
                arrowprops=dict(arrowstyle="-|>", color=INK, lw=1.1, connectionstyle="arc3,rad=-0.35"))
    ax.text(5.05, 0.45, "lặp lại cho 10 fold, cùng cách chia cho cả 3 mô hình", ha="center", fontsize=9.5, color=INK2)
    save(fig, "protocol")


# ----------------------------------------------------------------------------- charts
def fig_class_balance():
    fig, ax = plt.subplots(figsize=(6.2, 3.0))
    before, after = REPORT["class_balance_raw"], REPORT["class_balance_final"]
    x = np.arange(2)
    for i, (lab, d, c) in enumerate([("Dữ liệu gốc", before, "#B8B0A4"), ("Sau làm sạch", after, BLUE)]):
        vals = [d["Benign"], d["Malware"]]
        ax.bar(x + (i - 0.5) * 0.36, vals, 0.34, color=c, label=lab)
        for k, v in enumerate(vals):
            ax.text(x[k] + (i - 0.5) * 0.36, v + 250, thousands(v), ha="center", fontsize=10.5)
    ax.set_xticks(x, ["Benign", "Malware"])
    ax.set_ylim(0, 33000)
    ax.set_ylabel("Số dòng")
    ax.yaxis.grid(True)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: thousands(v)))
    ax.legend(frameon=False, loc="lower center", bbox_to_anchor=(0.5, 1.0), ncol=2)
    save(fig, "class_balance")


def fig_feature_box():
    feats = ["svcscan.nservices", "svcscan.kernel_drivers", "handles.avg_handles_per_proc",
             "dlllist.avg_dlls_per_proc", "ldrmodules.not_in_load", "malfind.ninjections"]
    fig, axes = plt.subplots(2, 3, figsize=(10, 5.4))
    for ax, f in zip(axes.flat, feats):
        data = [df.loc[df.Class == c, f].values for c in ("Benign", "Malware")]
        lo, hi = np.percentile(np.concatenate(data), [0.5, 99.5])
        bp = ax.boxplot(data, widths=0.5, patch_artist=True, showfliers=False, medianprops=dict(color=INK, lw=1.4))
        for patch, c in zip(bp["boxes"], (BLUE, PINK)):
            patch.set(facecolor=c, alpha=0.75, edgecolor=INK)
        ax.set_xticks([1, 2], ["Benign", "Malware"])
        ax.set_title(f, fontsize=11)
        ax.set_ylim(lo - (hi - lo) * 0.05, hi + (hi - lo) * 0.05)
        ax.yaxis.grid(True)
    fig.tight_layout()
    save(fig, "feature_box")


def fig_auroc(stats):
    au = stats["auroc_higher_means_malware"]
    groups = sorted({f.split(".")[0] for f in FEATURES}, key=lambda g: -np.mean([max(au[f], 1 - au[f]) for f in FEATURES if f.startswith(g + ".")]))
    fig, ax = plt.subplots(figsize=(9, 3.9))
    for i, g in enumerate(groups):
        vals = [au[f] for f in FEATURES if f.startswith(g + ".")]
        ax.scatter(vals, np.full(len(vals), i) + np.linspace(-0.15, 0.15, len(vals)), s=30,
                   color=PINK if g in ("malfind", "ldrmodules") else BLUE, edgecolor=INK, lw=0.4, zorder=3)
    ax.axvline(0.5, color=INK2, ls="--", lw=1)
    ax.set_yticks(range(len(groups)), groups)
    ax.set_xlim(-0.02, 1.02)
    ax.invert_yaxis()
    ax.set_xlabel("AUROC của từng đặc trưng khi dùng riêng (0,5 = không phân biệt; gần 0 hoặc 1 = tách rõ)")
    ax.xaxis.grid(True)
    save(fig, "auroc_groups")


def fig_fit_time():
    t = CV.groupby("model")["fit_seconds"].agg(["mean", "std"]).loc[["logreg", "random_forest", "lightgbm"]]
    fig, ax = plt.subplots(figsize=(6, 2.8))
    ax.barh(["Logistic Regression", "Random Forest", "LightGBM"], t["mean"], xerr=t["std"], color=[BLUE, GOLD, PURPLE],
            height=0.55, capsize=4)
    for i, v in enumerate(t["mean"]):
        ax.text(v + t["std"].iloc[i] + 0.15, i, vn(v, 2) + " s", va="center", fontsize=10.5)
    ax.invert_yaxis()
    ax.set_xlabel("Thời gian huấn luyện mỗi fold (giây, trung bình ± độ lệch chuẩn)")
    ax.xaxis.grid(True)
    ax.set_xlim(0, t["mean"].max() * 1.35)
    save(fig, "fit_time")


def fig_confusion():
    pred = pd.read_csv(RES / "split0_predictions.csv")
    lg = pd.crosstab(pred.y_true, pred.y_pred).reindex(index=[0, 1], columns=[0, 1], fill_value=0).values
    err = list(csv.DictReader(open(RES / "error_by_family_logreg.csv", encoding="utf-8")))
    nb = sum(int(r["n"]) for r in err if r["category"] == "Benign")
    fp = sum(int(r["errors"]) for r in err if r["category"] == "Benign")
    nm = sum(int(r["n"]) for r in err if r["category"] != "Benign")
    fn = sum(int(r["errors"]) for r in err if r["category"] != "Benign")
    assert nb == lg[0].sum() and nm == lg[1].sum()
    lr = np.array([[nb - fp, fp], [fn, nm - fn]])
    fig, axes = plt.subplots(1, 2, figsize=(8.4, 3.6))
    for ax, m, title in [(axes[0], lr, "Logistic Regression"), (axes[1], lg, "LightGBM")]:
        ax.imshow(np.log1p(m), cmap="Blues", vmin=0, vmax=np.log1p(m.max()) * 1.15)
        for i in range(2):
            for j in range(2):
                ax.text(j, i, thousands(m[i, j]), ha="center", va="center", fontsize=13,
                        color="white" if m[i, j] > 1000 else INK)
        ax.set_xticks([0, 1], ["Benign", "Malware"])
        ax.set_yticks([0, 1], ["Benign", "Malware"])
        ax.set_xlabel("Nhãn dự đoán")
        ax.set_ylabel("Nhãn thật")
        ax.set_title(title, fontsize=12)
        for s in ax.spines.values():
            s.set_visible(False)
    fig.tight_layout()
    save(fig, "confusion")
    return {"logreg": lr.tolist(), "lightgbm": lg.tolist()}


def fig_beeswarm():
    """SHAP values of split 0 of the 5-fold scheme used by explain.py (same seed, same model)."""
    import shap
    from sklearn.model_selection import StratifiedGroupKFold

    from data_prep import get_feature_matrix, load_clean
    from modeling import RANDOM_STATE, get_models

    d, _ = load_clean()
    X, yy, groups, _ = get_feature_matrix(d)
    tr, te = next(StratifiedGroupKFold(n_splits=5, shuffle=True, random_state=RANDOM_STATE).split(X, yy, groups))
    model = get_models()["lightgbm"].fit(X.iloc[tr], yy.iloc[tr])
    sv = shap.TreeExplainer(model).shap_values(X.iloc[te])
    sv = sv[1] if isinstance(sv, list) else sv
    ref = pd.read_csv(RES / "shap_importance_per_split.csv", index_col=0)["split_0"]
    mine = pd.Series(np.abs(sv).mean(axis=0), index=X.columns)
    assert np.allclose(mine[ref.index], ref.values, rtol=0.02), "SHAP no longer matches results/shap_importance_per_split.csv"
    top = ref.index[:12]
    fig, ax = plt.subplots(figsize=(8.6, 5.2))
    Xt = X.iloc[te]
    rng = np.random.RandomState(0)
    for i, f in enumerate(top):
        v = sv[:, list(X.columns).index(f)]
        x = Xt[f].values
        lo, hi = np.percentile(x, [5, 95])
        c = np.clip((x - lo) / (hi - lo + 1e-9), 0, 1)
        idx = rng.choice(len(v), min(2500, len(v)), replace=False)
        ax.scatter(v[idx], i + rng.uniform(-0.28, 0.28, len(idx)), c=c[idx], cmap="coolwarm", s=5, alpha=0.7, lw=0)
    ax.axvline(0, color=INK2, lw=1)
    ax.set_yticks(range(len(top)), top)
    ax.invert_yaxis()
    ax.set_xlabel("Giá trị SHAP (dương: đẩy về Malware, âm: đẩy về Benign)")
    sm = plt.cm.ScalarMappable(cmap="coolwarm")
    cb = fig.colorbar(sm, ax=ax, pad=0.01, aspect=30)
    cb.set_ticks([0, 1], labels=["thấp", "cao"])
    cb.set_label("Giá trị đặc trưng")
    ax.xaxis.grid(True)
    save(fig, "beeswarm")


def fig_shap_stability():
    imp = pd.read_csv(RES / "shap_importance_per_split.csv", index_col=0)
    top = imp.index[:10]
    ranks = imp.drop(columns="mean").rank(ascending=False).loc[top]
    fig, ax = plt.subplots(figsize=(8.4, 3.8))
    for k, col in enumerate(ranks.columns):
        ax.scatter(ranks[col], np.arange(len(top)) + (k - 2) * 0.1, s=26, label=f"Lần chia {k + 1}", zorder=3)
    ax.set_yticks(range(len(top)), top)
    ax.invert_yaxis()
    ax.set_xlabel("Thứ hạng theo trung bình |SHAP| trong từng lần chia (1 = quan trọng nhất)")
    ax.set_xticks(range(1, 17))
    ax.xaxis.grid(True)
    ax.legend(frameon=False, ncol=5, loc="lower center", bbox_to_anchor=(0.45, 1.0), fontsize=10)
    save(fig, "shap_stability")


def fig_ablation():
    rows = [("Đầy đủ (52)", "full_features"), ("15 đặc trưng SHAP cao nhất", "top15_shap_features"),
            ("Bỏ nhóm svcscan (46)", "without_svcscan_family")]
    fig, ax = plt.subplots(figsize=(7.4, 2.8))
    for i, (lab, k) in enumerate(rows):
        m, s = ABL[k]["macro_f1_mean"], ABL[k]["macro_f1_std"]
        ax.errorbar(m, i, xerr=s, fmt="o", color=[BLUE, GOLD, PINK][i], ms=8, capsize=4)
        ax.text(m, i - 0.28, vn(m), ha="center", fontsize=10.5)
    ax.set_yticks(range(3), [r[0] for r in rows])
    ax.invert_yaxis()
    ax.set_xlim(0.998, 1.0005)
    ax.set_ylim(2.5, -0.6)
    ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: vn(v, 4)))
    ax.set_xlabel("Macro-F1 của LightGBM trên 5 fold (trung bình ± độ lệch chuẩn)")
    ax.xaxis.grid(True)
    save(fig, "ablation")


def fig_demo():
    lines = [l for l in (RES / "demo_output.txt").read_text(encoding="utf-8").splitlines() if "shap=" in l]
    names = [l.split()[0] for l in lines]
    vals = [float(l.split("shap=")[1].split()[0]) for l in lines]
    feats = [l.split("value=")[1].rstrip(")") for l in lines]
    fig, ax = plt.subplots(figsize=(7.4, 2.8))
    ax.barh(range(len(vals)), vals, color=PINK, height=0.55)
    for i, (v, x) in enumerate(zip(vals, feats)):
        ax.text(v + 0.1, i, f"+{vn(v, 3)}  (giá trị = {x.replace('.', ',')})", va="center", fontsize=10.5)
    ax.set_yticks(range(len(vals)), names)
    ax.invert_yaxis()
    ax.set_xlim(0, max(vals) * 1.6)
    ax.set_xlabel("Giá trị SHAP của mẫu Ransomware-Ako (càng lớn càng đẩy về Malware)")
    ax.xaxis.grid(True)
    save(fig, "demo")


if __name__ == "__main__":
    stats = extra_stats()
    for f in (fig_memory_sources, fig_paper_vs_project, fig_research_model, fig_dataset_creation, fig_preprocessing,
              fig_split_scheme, fig_architecture, fig_models_schema, fig_protocol, fig_class_balance, fig_feature_box,
              fig_fit_time, fig_shap_stability, fig_ablation, fig_demo):
        f()
    fig_auroc(stats)
    stats["confusion_split0"] = fig_confusion()
    (RES / "report_extra.json").write_text(json.dumps(stats, indent=2, ensure_ascii=False), encoding="utf-8")
    if "--no-shap" not in sys.argv:
        fig_beeswarm()
    print("figures:", sorted(p.name for p in OUT.glob("*.png")))
    print("separation>=0.9:", stats["n_features_separation_ge_0.9"], ">=0.99:", stats["n_features_separation_ge_0.99"])
