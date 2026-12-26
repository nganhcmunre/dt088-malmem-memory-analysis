# Ghi chú thiết kế: slide cuối kỳ DT088

Dành cho người sẽ sửa tiếp bộ slide này. File nộp là `presentation.pptx` (15 trang, 16:9).

## Ba ý tưởng đã cân nhắc

| Ý tưởng | Hình ảnh chủ đạo | Vì sao chọn / không chọn |
|---|---|---|
| **Truy vết trong RAM** (đã chọn) | Một con malware hồng đi qua antivirus, sandbox rồi lộ ra trên thanh RAM; nhãn giấy vàng, nét mực vẽ tay | Kể đúng câu chuyện của đề tài, giữ được nền kem và màu pastel đã chốt |
| 0,9998 | Kiểu Thụy Sĩ: mỗi trang một con số rất lớn, lưới chặt, gần như không hình | Gọn nhưng khô, và đề cao điểm số, ngược với kết luận của bài |
| Mỗi chấm là một bản chụp | Trực quan hoá dữ liệu: 58.027 chấm được tách, gom, tô màu qua từng trang | Đẹp nhưng nặng file và khó sửa trong WPS |

## Màu

| Vai trò | Mã |
|---|---|
| Nền giấy | `F5F1E8` |
| Chữ chính, nét mực | `231D1A` |
| Tiêu đề, kết quả của mô hình | `4A3A9A` |
| Malware, cảnh báo | `B02C50` |
| Benign | `1A6A96` |
| Nhãn giấy | `FFE600` |
| Mảng màu ở góc | `F7AFC0` `A0D9F5` `D9E382` `F7E3A1` `C4B9FF` |

Hồng luôn là malware, xanh dương luôn là benign. Đừng đổi vai hai màu này trong biểu đồ.

## Chữ

Times New Roman cho toàn bộ. Riêng màn hình demo ở trang 11 dùng Consolas vì đó là kết quả in từ terminal.

| Loại | Cỡ |
|---|---|
| Tiêu đề trang | 32 |
| Nội dung | 16 đến 22, phần lớn là 18 |
| Nhãn trục, chú thích trong hình | 14 đến 16 |
| Nguồn | 12 |
| Con số chính | 66 đến 150 |

Mỗi trang dưới 70 chữ. Phần giải thích nằm trong ghi chú người nói.

## Bố cục từng trang

| Trang | Mục theo yêu cầu | Bố cục |
|---|---|---|
| 1 | Bìa | Chữ trái, hình minh hoạ phải |
| 2 | Giới thiệu đề tài | Đường đi qua hai rào chắn |
| 3 | Giới thiệu đề tài | Bảng so sánh |
| 4 | Mục tiêu | Ba câu hỏi lớn dần |
| 5 | Mục tiêu và dữ liệu | Hai làn song song |
| 6 | Mục tiêu và dữ liệu | Con số lớn, tiêu đề ở dưới |
| 7 | Phương pháp thực hiện | Lưới 10 x 10 fold |
| 8 | Kết quả đạt được | Con số lớn và biểu đồ cột |
| 9 | Kết quả đạt được | Biểu đồ thanh ngang có chú thích |
| 10 | Kết quả đạt được | Trang chia đôi ngay tại ngưỡng |
| 11 | Kết quả đạt được | Màn hình demo |
| 12 | Kết quả đạt được | 69 hình, mỗi hình là một dòng bị bỏ sót |
| 13 | Kết quả đạt được | Thanh điểm và phần phóng to |
| 14 | Khó khăn, kế hoạch tiếp theo | Lộ trình bốn chặng |
| 15 | Kết | Câu kết luận và ba câu trả lời |

Lề trái 0,8 inch. Biểu đồ, bảng và hình đều là đối tượng gốc, bấm vào sửa được.

## Chuyển động

Cả bộ dùng một kiểu chuyển trang (mờ dần 0,5 giây). Chỉ bốn trang có hiệu ứng khi bấm chuột:

- Trang 4: câu hỏi 2, rồi câu hỏi 3 (2 lần bấm).
- Trang 6: cách chia theo mẫu (1 lần bấm).
- Trang 10: vạch ngưỡng, rồi điểm 0,9964 (2 lần bấm).
- Trang 12: điểm chung của 69 dòng bị bỏ sót (1 lần bấm).

## Số liệu lấy từ đâu

| Trang | Nguồn |
|---|---|
| 3 | Vouvoutsis, Casino, Patsakis (2025), Computers & Security 149, 104193; `results/cv_summary.json` |
| 5 | Carrier và cộng sự, ICISSP 2022 |
| 8 | `results/cv_summary.json` (báo nhầm trên 100.000 dòng = FPR x 100.000) |
| 9 | SHAP của LightGBM, rút gọn trong `source/data.json` từ `results/` |
| 10 | `results/sensitivity_checks.json` và phân bố `svcscan.nservices` trong `source/data.json` |
| 11 | `results/demo_output.txt` |
| 12 | `results/lofo_summary.json`, `results/sensitivity_checks.json` |
| 13 | `results/bootstrap_ci.json` |

Số ô ở trang 5 chỉ để minh hoạ, trên trang cũng ghi như vậy.

## Dựng lại

Đóng `presentation.pptx` trong WPS trước, nếu không sẽ không ghi đè được.

```bash
cd presentation/source
npm install pptxgenjs sharp   # lần đầu
node build.js                 # -> base.pptx
```

Sau đó thêm hiệu ứng theo `motion.json` (một kiểu chuyển trang cho cả bộ, hiệu ứng khi bấm ở trang 4, 6, 10, 12)
và lưu thành `presentation.pptx`.

`build.js` chứa nội dung, `draw.js` là các hình vẽ, `motion.json` là hiệu ứng.
Sửa tay trong WPS cũng được, nhưng lần dựng lại sau sẽ mất phần sửa tay.
