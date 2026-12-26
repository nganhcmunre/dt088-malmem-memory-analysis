# Phân tích bộ nhớ malware trên bộ dữ liệu CIC-MalMem-2022 (đề tài DT088)

Đồ án cuối kỳ môn **An toàn và bảo mật hệ thống thông tin**, Trường Đại học Tài nguyên và Môi trường
TP.HCM, năm 2026. Sinh viên: Đinh Ngọc Kim Ngân (1150080067, lớp 11_ĐH_THMT). GVHD: ThS. Phạm Trọng Huynh.

Đồ án phân loại Benign/Malware từ đặc trưng bộ nhớ (Volatility) của CIC-MalMem-2022 bằng Logistic
Regression, Random Forest và LightGBM, giải thích bằng SHAP, rồi kiểm tra độ tin cậy của kết quả bằng
leave-one-family-out, khoảng tin cậy bootstrap và kiểm tra độ nhạy. Kết luận chính: macro-F1 0,9988 đến
0,9998 chủ yếu đến từ khác biệt về trạng thái máy giữa hai lớp (số dịch vụ hệ thống), chưa phải bằng
chứng mô hình học được hành vi của malware.

## Cấu trúc thư mục

```
11_THMT_..._DT088.docx / .pdf   báo cáo cuối kỳ (bản nộp là .docx)
src/                            mã nguồn: tiền xử lý, mô hình, thực nghiệm, biểu đồ, dựng báo cáo
results/                        kết quả thực nghiệm (*.json, *.csv) và hình (figures/)
presentation/                   slide cuối kỳ (.pptx, .pdf, ghi chú thuyết trình, mã dựng slide)
slides/                         mã dựng slide giữa kỳ
data/                           đặt tệp MalMem2022.csv vào đây (không kèm trong repo)
requirements.txt                thư viện Python
```

## Cài đặt và chạy nhanh

```bash
pip install -r requirements.txt python-docx
curl -L -o data/MalMem2022.csv https://huggingface.co/datasets/bvk/CIC-MalMem-2022/resolve/main/MalMem2022.csv
python src/data_prep.py && python src/run_experiment.py   # làm sạch + kiểm định chéo 10 fold
python src/demo.py                                        # demo dự đoán một mẫu (~15 giây)
```

Thứ tự chạy đầy đủ (SHAP, ablation, LOFO, bootstrap, độ nhạy, biểu đồ, báo cáo) ở mục 3 bên dưới.
Bộ dữ liệu không được đưa vào repo; bản gốc ở https://www.unb.ca/cic/datasets/malmem-2022.html.
Bài báo nền (Vouvoutsis, Casino, Patsakis, Computers & Security 149, 2025) không kèm theo vì có bản quyền.

## 1. Tóm tắt bài báo nền (bản dịch/diễn giải)

**Bài toán:** sandbox động dễ bị malware né tránh (anti-VM, anti-hook). Bài báo
đề xuất dùng **symbolic execution** (framework Angr) thay/song song với sandbox
để trích vết thực thi mà không phụ thuộc môi trường ảo hoá cụ thể.

**Phương pháp:**
1. Thu thập 14,761 mẫu malware (từ abuse.ch) + 1,531 mẫu benign (từ một bản cài Windows 10).
2. **TLSH clustering + DBSCAN** để loại mẫu gần trùng trước khi phân tích sâu
   (giảm 80.3% khối lượng phân tích: 74,712 → 14,761 mẫu).
3. Symbolic execution bằng Angr (timeout 600s/mẫu) → trích API call traces.
4. Hai chiến lược đặc trưng: `DB_SUM` (gộp toàn bộ lượt gọi API) và `DB_LP`
   (chỉ lấy trace dài nhất).
5. Phân loại bằng **auto-sklearn** (Bayesian optimisation + ensemble), đánh giá
   bằng 5-fold và 10-fold cross-validation.

**Kết quả chính:** F1 = 0.93 (benign) / 0.99 (malware), accuracy 0.984–0.987;
vượt một sandbox thương mại (Hatching Triage) — 21.7% mẫu malware né được
sandbox nhưng vẫn bị symbolic execution phát hiện. Giải thích bằng SHAP cho
thấy `GetProcessHeap` là đặc trưng quan trọng nhất.

**Giới hạn của bài báo (≥5 điểm cần lưu ý khi tái lập):**
1. Chỉ xử lý được Windows PE không quản lý mã (loại trừ .NET PE, DLL).
2. **Path explosion**: số đường thực thi tăng theo cấp số nhân theo kích thước
   chương trình, không scale với vòng lặp không giới hạn.
3. Mô hình hoá API chưa đầy đủ, tốc độ phân tích còn chậm với mẫu phức tạp.
4. **Aliasing**: khó xử lý khi cùng một vùng nhớ được truy cập qua nhiều tên.
5. Một số họ malware ít mẫu (AgentTesla, Formbook, Loki, RaccoonStealer...) bị
   nhầm lẫn nhiều hơn do đặc trưng chồng lấp / thiếu dữ liệu huấn luyện.
6. Chỉ dùng đặc trưng động (symbolic execution), chưa kết hợp đặc trưng tĩnh —
   nhóm tác giả thừa nhận đây là hướng cải thiện.
7. TLSH clustering tuy giảm tải nhưng có thể bỏ sót biến thể hiếm nằm lệch cụm.
8. So sánh với sandbox thương mại chỉ trên tập con (14,691/14,761 mẫu có báo cáo).

**Quan trọng:** bài báo **không dùng CIC-MalMem-2022** — họ tự thu thập dữ liệu
riêng qua symbolic execution. Đồ án này dùng bài báo làm nền tảng phương pháp
(baseline rõ ràng + biến thể cải tiến + explainability + đánh giá đa chỉ số,
không chỉ Accuracy) và **áp dụng lên CIC-MalMem-2022** theo đúng yêu cầu đề bài
DT088. Vì khác dataset/đặc trưng, phần so sánh số liệu ở mục 5 chỉ mang tính
tham chiếu, **không khẳng định "vượt" bài báo**.

## 2. Dữ liệu

- **Nguồn chính thức:** https://www.unb.ca/cic/datasets/malmem-2022.html
  (CIC, University of New Brunswick — cần điền form để tải trực tiếp từ UNB).
- **Bản tải trong đồ án này:** mirror công khai trên Hugging Face
  `https://huggingface.co/datasets/bvk/CIC-MalMem-2022` (file `MalMem2022.csv`),
  tải ngày 2026-10-15.
- **Checksum (SHA-256)** của file đã dùng:
  `cc7a637a174ffe797e0af0375bce3c09561f0dc8b8115c0a6292718034f5012a`
- **Trích dẫn gốc dataset:** Carrier, Victor, Tekeoglu, Lashkari, "Detecting
  Obfuscated Malware using Memory Feature Engineering," ICISSP 2022.
- **Quy mô:** 58,596 dòng × 55 đặc trưng (Volatility memory forensics) +
  `Class` (Benign/Malware), `Category` (15 họ + Benign), `Filename`.

### Vấn đề chất lượng dữ liệu đã phát hiện (EDA) — xem `results/data_report.json`

- Cân bằng lớp tuyệt đối 50/50 (29,298/29,298).
- **569 dòng trùng lặp hoàn toàn trên 55 đặc trưng** (không mâu thuẫn nhãn) → đã loại.
- 3 cột hằng số (zero-variance): `pslist.nprocs64bit`, `handles.nport`,
  `svcscan.interactive_process_services` → đã loại.
- **Phát hiện quan trọng về rò rỉ train/test:** cột `Filename` phía malware có
  dạng `<Họ>-<sha256>-<N>.raw` — 29,298 dòng malware thực chất chỉ đến từ
  **2,906 mẫu nhị phân duy nhất** (mỗi mẫu có ~10 bản chụp bộ nhớ). Nếu chia
  train/test ngẫu nhiên, các bản chụp gần giống hệt của cùng một mẫu có thể
  rơi vào cả hai tập → rò rỉ. Đồ án dùng **StratifiedGroupKFold** theo
  `group_id` (hash mẫu) để tránh việc này. Phía benign không có id mẫu
  (`Filename` luôn là chuỗi `"Benign"`), nên mỗi dòng benign được coi là một
  nhóm độc lập — đây là **giới hạn của chính dataset**, không khắc phục được
  chỉ từ file CSV này.
- **19 mẫu nằm ở hai họ:** `group_id` ghép từ họ + hash nên có 2,906 nhóm, trong
  khi chỉ có 2,887 hash khác nhau. 19 hash (366 dòng) xuất hiện ở hai họ, luôn là
  Trojan-Emotet và một họ khác. Mục 10.4 chạy lại với nhóm chỉ theo hash.

### Cách bộ dữ liệu được tạo (theo bài báo gốc, ICISSP 2022, tr. 177–188)

- Malware: 2,916 mẫu từ VirusTotal, chạy trong máy ảo VirtualBox cài Windows 10
  64-bit, 2 GB RAM; mỗi mẫu chụp bộ nhớ 10 lần, cách nhau 15 giây.
- Benign: ghi lại hoạt động bình thường của người dùng với nhiều ứng dụng, sau đó
  **tăng số lượng bằng SMOTE**. Bài báo không nêu số bản chụp thật trước khi tăng
  mẫu, dòng nào là tổng hợp, hay máy benign có cùng cấu hình với máy malware không.

## 3. Cài đặt & chạy lại từ đầu

```bash
pip install -r requirements.txt

# 1) Tải dữ liệu (hoặc tự tải thủ công từ link chính thức ở trên và đặt vào data/MalMem2022.csv)
curl -L -o data/MalMem2022.csv \
  https://huggingface.co/datasets/bvk/CIC-MalMem-2022/resolve/main/MalMem2022.csv

# 2) Làm sạch dữ liệu + báo cáo EDA
python src/data_prep.py            # -> results/clean_dataset.csv, results/data_report.json

# 3) Thực nghiệm: baseline (Logistic Regression) + 2 biến thể (Random Forest, LightGBM)
#    StratifiedGroupKFold 10 lần, seed cố định (42)
python src/run_experiment.py       # -> results/cv_per_fold.csv, results/cv_summary.json

# 4) Giải thích bằng SHAP + đo độ ổn định giải thích (5 lần chia nhóm độc lập)
python src/explain.py              # -> results/figures/shap_*.png, results/shap_stability.json

# 5) Ablation: top-15 đặc trưng SHAP, và bỏ nhóm svcscan.*
python src/ablation.py             # -> results/ablation.json

# 6) Biểu đồ cho slide
python src/make_slide_charts.py    # -> results/figures/model_comparison.png, ablation.png
python src/make_family_chart.py    # -> results/figures/family_distribution.png

# 7) Demo cục bộ: dự đoán 1 mẫu + giải thích SHAP cục bộ (~10-15 giây)
python src/demo.py                 # thêm --index N để chọn dòng test cụ thể

# 8) Cuối kỳ: leave-one-family-out (15 họ x 3 mô hình, vài phút)
python src/leave_one_family_out.py # -> results/lofo_per_family.csv, results/lofo_summary.json

# 9) Cuối kỳ: bootstrap confidence interval cho macro-F1/FPR (vài giây)
python src/bootstrap_ci.py         # -> results/bootstrap_ci.json

# 10) Cuối kỳ: kiểm tra độ nhạy (khoảng 3-4 phút)
python src/sensitivity_checks.py   # -> results/sensitivity_checks.json, sensitivity_lofo.csv

# 11) Biểu đồ dùng trong báo cáo và slide cuối kỳ
python src/make_final_charts.py    # -> results/figures/final/*.png

# 12) Báo cáo Word (cần python-docx; cần Word + pywin32 để tự điền mục lục)
python src/build_report.py         # -> BaoCao_CuoiKy_DT088_DinhNgocKimNgan.docx (bản cũ)

# 13) Báo cáo cuối kỳ 5 chương (bản nộp): hình riêng rồi dựng .docx + .pdf bằng LibreOffice
python src/make_report_figures.py  # -> results/figures/report/*.png, results/report_extra.json
python src/build_report_final.py   # -> 11_THMT_1150080067_DINH_NGOC_KIM_NGAN_BAO_CAO_CUOI_KY_DT088.docx/.pdf
```

Toàn bộ seed (`RANDOM_STATE = 42`) cố định trong `src/modeling.py` và
`src/run_experiment.py`. Không có bước nào chọn "fold tốt nhất" — mọi số liệu
báo cáo là trung bình ± độ lệch chuẩn trên toàn bộ fold.

## 4. Pipeline & mô hình

| Bước | Công cụ |
|---|---|
| Chia dữ liệu | `StratifiedGroupKFold` (10 fold), nhóm theo sample-hash |
| Baseline | Logistic Regression + StandardScaler |
| Biến thể 1 | Random Forest (300 cây) |
| Biến thể 2 (cải tiến, dùng cho SHAP) | LightGBM (400 cây, lr=0.05) |
| Giải thích | SHAP TreeExplainer (LightGBM) |
| Đánh giá | Accuracy, macro-F1, F1/Precision/Recall theo lớp, FPR, thời gian fit/predict |

## 5. Kết quả (10-fold group-stratified CV) — xem `results/cv_summary.json`

| Model | Macro-F1 | FPR |
|---|---|---|
| Logistic Regression (baseline) | 0.9988 ± 0.0008 | 0.089% ± 0.040% |
| Random Forest | 0.9998 ± 0.0003 | 0.017% ± 0.018% |
| **LightGBM (improved)** | **0.9998 ± 0.0005** | **0.010% ± 0.017%** |

So sánh tham chiếu với bài báo (khác dataset, chỉ để đối chiếu phạm vi, **không
phải bằng chứng "vượt" bài báo**): bài báo đạt F1 benign 0.93 / malware 0.99
trên dữ liệu symbolic-execution tự thu thập; trên CIC-MalMem-2022, cả 3 mô
hình (kể cả baseline tuyến tính) đều đạt macro-F1 > 0.998.

### Nhận định phản biện (quan trọng, tránh overclaim)

Kết quả gần như hoàn hảo của mọi mô hình, kể cả Logistic Regression, cho thấy
CIC-MalMem-2022 **có thể quá "dễ"** so với malware thực tế. Đặc trưng quan trọng
nhất theo SHAP là `svcscan.nservices` (số dịch vụ hệ thống), một số đếm ở mức cả
máy chứ không gắn với tiến trình nào. Bỏ hẳn nhóm `svcscan.*` macro-F1 **gần như
không đổi** (0.9997), nghĩa là khác biệt giữa hai lớp lặp lại ở nhiều nhóm đặc
trưng. Mục 10.4 kiểm tra trực tiếp: chỉ một ngưỡng trên `svcscan.nservices` đã đạt
macro-F1 0.9964. **Nguyên nhân** của khác biệt này chưa xác định được vì bài báo
gốc không mô tả đủ cách chụp phía benign.

## 6. Explainability & ổn định giải thích

- Ảnh: `results/figures/shap_summary_bar.png`, `shap_summary_beeswarm.png`.
- Top features: `svcscan.nservices`, `handles.avg_handles_per_proc`,
  `svcscan.process_services`, `svcscan.shared_process_services`,
  `handles.nevent`, ... `malfind.uniqueInjections` và `ldrmodules.not_in_load` có
  trong top-15 nhưng **không** phải bằng chứng mô hình học được hành vi ác tính:
  trên bộ dữ liệu này chúng ngược chiều, benign cao hơn malware (xem mục 10.4).
- **Độ ổn định giải thích**: Spearman rank correlation trung bình giữa thứ hạng
  top-feature của 5 fold (tập huấn luyện có phần chung) = **0.888 ± 0.054** (min 0.785) —
  mức ổn định khá cao, cho thấy SHAP ranking không phải nhiễu ngẫu nhiên.

## 7. Ablation (`results/ablation.json`)

| Cấu hình | Số đặc trưng | Macro-F1 |
|---|---|---|
| Đầy đủ | 52 | 0.9996 ± 0.0007 |
| Top-15 SHAP | 15 | 0.9996 ± 0.0007 |
| Bỏ nhóm `svcscan.*` | 46 | 0.9997 ± 0.0002 |

→ Có thể giảm 52→15 đặc trưng (bỏ ~70% số đặc trưng) mà
không mất hiệu năng — lập luận khả thi cho triển khai thực tế.

## 8. Phân tích lỗi (`results/error_by_family_logreg.csv`)

Trên baseline Logistic Regression (mô hình yếu nhất), lỗi tập trung ở
`Trojan-Reconyc` (3/289), `Ransomware-Shade` (2/358),
`Spyware-180solutions` (2/480) và 2 false positive phía Benign — tổng 10/11,606
mẫu. LightGBM không còn lỗi nào trên cùng tập test, cho thấy boosting nắm bắt
được tương tác phi tuyến giữa các đặc trưng mà mô hình tuyến tính bỏ sót.

## 9. Ràng buộc an toàn & đạo đức

Chỉ thao tác trên dữ liệu đặc trưng số đã được trích xuất sẵn và công khai
(không tải/chạy mã độc thật, không reverse-engineer binary); tuân thủ mục đích
nghiên cứu/giáo dục nêu trên trang dataset; không chia sẻ lại dữ liệu gốc ngoài
phạm vi môn học; không có thông tin cá nhân trong dataset hay trong repo này.

## 10. Bổ sung cuối kỳ

Ba hạng mục đặt ra ở giữa kỳ đã thực hiện xong; kết quả tóm tắt bên dưới (chi
tiết: `results/lofo_summary.json`, `results/lofo_per_family.csv`,
`results/bootstrap_ci.json`).

### 10.1. Demo cục bộ (`src/demo.py`)

Chạy `python src/demo.py` (có thể thêm `--index N` để chọn dòng test cụ thể):
nạp 1 dòng đặc trưng từ tập test, huấn luyện LightGBM trên 1 fold, dự đoán
nhãn và in ra top-5 đặc trưng SHAP đẩy quyết định đó theo hướng Malware/Benign
(giá trị SHAP + giá trị đặc trưng thực tế). Chạy xong trong ~10–15 giây.

### 10.2. Leave-one-family-out (`src/leave_one_family_out.py`)

Với mỗi họ trong 15 họ malware: huấn luyện lại 3 mô hình trên **toàn bộ dữ
liệu trừ họ đó** (và một phần benign cố định giữ lại làm test), rồi kiểm tra
trên đúng họ bị loại — mô phỏng tình huống gặp một họ malware **chưa từng
thấy lúc train**, khắt khe hơn hẳn StratifiedGroupKFold (vốn luôn thấy đủ 15
họ lúc train).

| Model | Macro-F1 (TB qua 15 họ) | Recall trên họ bị loại (TB) | Họ khó nhất |
|---|---|---|---|
| Logistic Regression | 0.9980 ± 0.0019 | 0.9976 ± 0.0055 | Spyware-Transponder (0.9788) |
| Random Forest | 0.9993 ± 0.0023 | 0.9980 ± 0.0065 | Spyware-Transponder (0.9750) |
| **LightGBM** | **0.9992 ± 0.0023** | **0.9980 ± 0.0065** | Spyware-Transponder (0.9750) |

**Nhận định quan trọng:** kết quả này **không hẳn là tin vui**. LightGBM bỏ sót
tổng cộng 69 dòng (60 của Spyware-Transponder, 9 của Trojan-Reconyc) và **cả 69
dòng đều có đúng 392 dịch vụ và 222 driver**, là giá trị thường gặp ở lớp benign.
Mô hình nhận ra trạng thái của máy nhiều hơn là nhận ra malware.

### 10.3. Bootstrap confidence interval (`src/bootstrap_ci.py`)

Lấy mẫu lại có hoàn lại 10 kết quả theo fold (`results/cv_per_fold.csv`), B =
10.000 lần. Ba mô hình dùng chung 10 fold nên khi so sánh hai mô hình, cả hai
được lấy mẫu với cùng một bộ fold (so sánh theo cặp).

| Model | Macro-F1 (95% CI) | FPR (95% CI) |
|---|---|---|
| Logistic Regression | 0.9988 [0.9983, 0.9992] | 0.089% [0.068%, 0.116%] |
| Random Forest | 0.9998 [0.9996, 0.9999] | 0.017% [0.007%, 0.027%] |
| LightGBM | 0.9998 [0.9994, 1.0000] | 0.010% [0.000%, 0.021%] |

| Chênh lệch macro-F1 | Trung bình | 95% CI | Có ý nghĩa? |
|---|---|---|---|
| Random Forest − LogReg | +0.00098 | [+0.00065, +0.00138] | Có |
| LightGBM − LogReg | +0.00100 | [+0.00050, +0.00157] | Có |
| LightGBM − Random Forest | +0.00002 | [−0.00028, +0.00028] | Không |

Bootstrap chỉ dựa trên 10 giá trị và các fold có chung phần lớn dữ liệu huấn
luyện, nên khoảng tin cậy chỉ là ước lượng gần đúng.

### 10.4. Kiểm tra độ nhạy (`src/sensitivity_checks.py`)

- **Nhóm chỉ theo hash:** macro-F1 gần như không đổi (LogReg 0.9988, Random Forest
  0.9998, LightGBM 0.9998). LOFO sau khi bỏ 19 mẫu trùng họ cũng không đổi đáng kể.
- **Mô hình một ngưỡng** (cây độ sâu 1, luôn chọn `svcscan.nservices`, ngưỡng 389.5
  hoặc 390.5): macro-F1 0.9964, recall LOFO 0.9978 (LightGBM: 0.9980).
- **Quy ước "222 driver là benign"** (`svcscan.kernel_drivers`) đúng 99.6% số dòng.
- **Chiều của đặc trưng:** `malfind.ninjections` có trung vị 4 ở benign và 3 ở
  malware; `ldrmodules.not_in_load` là 74 và 46, ngược với kỳ vọng lý thuyết.

Kết luận: điểm gần tuyệt đối chủ yếu đến từ khác biệt về trạng thái máy giữa hai
lớp. Chudasama và cộng sự (arXiv:2611.01225, 2026) có kết quả tương tự khi kiểm
tra độc lập bộ dữ liệu này.
