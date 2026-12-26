const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("./apply_theme.js");

const FIG = (name) => path.resolve(__dirname, "..", "results", "figures", name);

// Bảng màu lấy theo mẫu nền "giấy kem + blob góc pastel + tiêu đề tím"
const THEME = {
  name: "MalMemSec",
  headFontFace: "Times New Roman",
  bodyFontFace: "Times New Roman",
  colors: {
    dk1: "2B2420",   // near-black warm - chữ chính
    lt1: "F1EDE4",   // nền giấy kem
    dk2: "6B6158",   // xám ấm - chữ phụ/chú thích
    lt2: "E3DACA",   // kem đậm hơn - viền bảng
    accent1: "2D8FBF", // xanh dương đậm - mục Kết quả
    accent2: "D1687E", // hồng đậm - mục Giới thiệu đề tài
    accent3: "5B4FA3", // tím đậm - mục Phương pháp + màu tiêu đề chung
    accent4: "C9A227", // vàng/mù tạt đậm - mục Mục tiêu
    accent5: "D1453D", // đỏ - cảnh báo
    accent6: "7A8A2E", // ô liu đậm - mục Khó khăn & kế hoạch
    hlink: "2D8FBF",
    folHlink: "5B4FA3",
  },
};

// Màu blob pastel ở góc slide, cùng thứ tự với accent đậm ở trên
const BLOB = {
  pink: "F6B0BF",
  blue: "A0D9F5",
  olive: "D9E382",
  sand: "F7EFC7",
  lavender: "C9BEF5",
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };

const C = pres.SchemeColor;
const TITLE_COLOR = THEME.colors.accent3;

// 5 màu luân phiên theo từng phần: hồng / vàng / tím / xanh dương / ô liu
const SECTION_SCHEME = [C.accent2, C.accent4, C.accent3, C.accent1, C.accent6];
const SECTION_HEX = [THEME.colors.accent2, THEME.colors.accent4, THEME.colors.accent3, THEME.colors.accent1, THEME.colors.accent6];
const SECTION_BLOB = [BLOB.pink, BLOB.sand, BLOB.lavender, BLOB.blue, BLOB.olive];
let currentAccent = SECTION_SCHEME[0];
let currentAccentHex = SECTION_HEX[0];
let currentBlobHex = SECTION_BLOB[0];
let currentSectionLabel = "";

function tint(hex, amt) {
  const n = parseInt(hex, 16);
  const r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255;
  const blend = (c) => Math.round(c + (255 - c) * amt);
  return [blend(r), blend(g), blend(b)].map((x) => x.toString(16).padStart(2, "0")).join("").toUpperCase();
}

// Blob tròn mềm ở góc slide, dùng làm nền trang trí (vẽ trước, nằm dưới nội dung)
function cornerBlob(slide, cx, cy, size, color, transparency) {
  slide.addShape("ellipse", {
    x: cx - size / 2, y: cy - size / 2, w: size, h: size,
    fill: { color, transparency: transparency ?? 0 }, line: { type: "none" },
  });
}

// Icon minh hoạ "lớp phòng thủ bị xuyên qua" - dùng cho slide vấn đề/evasion
function breachIcon(slide, x, y, w, h, color) {
  const n = 3, gap = 0.22, bh = (h - gap * (n - 1)) / n;
  for (let i = 0; i < n; i++) {
    slide.addShape("roundRect", {
      x, y: y + i * (bh + gap), w, h: bh,
      fill: { color, transparency: i * 22 }, line: { type: "none" }, rectRadius: 0.07,
    });
  }
  slide.addShape("line", { x, y, w, h, line: { color: THEME.colors.accent5, width: 2.75 }, flipV: true });
}

// Icon hình bia ngắm (target) - dùng cho slide mục tiêu
function targetIcon(slide, cx, cy, size, color) {
  const rings = [1, 0.72, 0.46, 0.18];
  rings.forEach((r, i) => {
    const d = r * size;
    slide.addShape("ellipse", {
      x: cx - d / 2, y: cy - d / 2, w: d, h: d,
      fill: { color: i % 2 === 0 ? color : THEME.colors.lt1 }, line: { color, width: 1.5 },
    });
  });
}

// ---------------------------------------------------------------- masters --
pres.defineSlideMaster({
  title: "TITLE",
  background: { color: C.background1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.9, y: 2.0, w: 11.5, h: 1.5,
        fontFace: THEME.headFontFace, fontSize: 32, bold: true, color: TITLE_COLOR, align: "left" }, text: "" } },
    { text: { options: { x: 0.9, y: 0.6, w: 8, h: 0.5, fontFace: THEME.bodyFontFace, fontSize: 13,
        color: C.text2 }, text: "DT088 - Đồ án giữa kỳ" } },
    { text: { options: { x: 0.9, y: 6.7, w: 11.5, h: 0.4, fontFace: THEME.bodyFontFace, fontSize: 13,
        color: C.text2 }, text: "DT088 - Phân tích bộ nhớ malware trên CIC-MalMem-2022" } },
  ],
});

pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.62, w: 12.1, h: 0.85,
        fontFace: THEME.headFontFace, fontSize: 22, bold: true, color: TITLE_COLOR, align: "left" }, text: "" } },
  ],
  slideNumber: { x: 12.7, y: 7.1, fontFace: THEME.bodyFontFace, fontSize: 13, color: C.text2 },
});

// ------------------------------------------------------------ small helpers
function bullets(items) {
  return items.map((t, i) => ({ text: t, options: { bullet: { code: "2022", color: currentAccentHex }, color: C.text1,
    fontSize: 16, breakLine: i < items.length - 1, paraSpaceAfter: 12 } }));
}

// Cập nhật màu/nhãn của phần hiện tại - không tạo slide riêng, chỉ gắn badge nhỏ lên các slide nội dung
function section(num, title) {
  const idx = Number(num) - 1;
  currentAccent = SECTION_SCHEME[idx];
  currentAccentHex = SECTION_HEX[idx];
  currentBlobHex = SECTION_BLOB[idx];
  currentSectionLabel = `${num}  ·  ${title}`;
}

function contentSlide(title) {
  const sl = pres.addSlide({ masterName: "CONTENT" });
  cornerBlob(sl, 13.1, 7.3, 3.4, currentBlobHex, 55);
  const badgeW = 1.3 + currentSectionLabel.length * 0.072;
  sl.addShape("roundRect", { x: 0.6, y: 0.12, w: badgeW, h: 0.34, fill: { color: currentAccentHex }, line: { type: "none" }, rectRadius: 0.17 });
  sl.addText(currentSectionLabel, { x: 0.6, y: 0.12, w: badgeW, h: 0.34, align: "center", valign: "middle",
    fontFace: THEME.bodyFontFace, fontSize: 11, bold: true, color: "FFFFFF" });
  sl.addText(title, { placeholder: "title" });
  sl.addShape("rect", { x: 0.62, y: 1.52, w: 1.5, h: 0.06, fill: { color: currentAccent }, line: { type: "none" } });
  return sl;
}

function tableHeaderFill() {
  return { color: tint(currentAccentHex, 0.78) };
}

// ============================================================== SLIDE DECK

// 0. Trang bìa
let s = pres.addSlide({ masterName: "TITLE" });
cornerBlob(s, 0, 0, 3.6, BLOB.pink);
cornerBlob(s, 13.33, 0, 3.6, BLOB.blue);
cornerBlob(s, 0, 7.5, 3.2, BLOB.olive);
cornerBlob(s, 13.33, 7.5, 3.4, BLOB.sand);
s.addText("Phân tích bộ nhớ malware\ntrên CIC-MalMem-2022", { placeholder: "title" });
s.addText(
  "Xây dựng mô hình phân loại Benign/Malware, giải thích bằng SHAP\n\n" +
  "Họ và tên: Đinh Ngọc Kim Ngân\n" +
  "MSSV: 1150080067\n" +
  "Lớp: 11_THMT\n" +
  "Giảng viên hướng dẫn: ThS. Phạm Trọng Huynh",
  { x: 0.9, y: 3.75, w: 11.5, h: 2.3, fontFace: THEME.bodyFontFace, fontSize: 18, color: C.text1, align: "left", isTextBox: true });

// -------------------------------------------------------- 1) Giới thiệu đề tài (hồng)
section("01", "Giới thiệu đề tài");

s = contentSlide("Vấn đề đặt ra");
s.addText(bullets([
  "Antivirus dựa trên chữ ký gần như vô dụng với malware đã bị obfuscate hoặc là biến thể mới chưa từng gặp.",
  "Sandbox động (chạy thử trong máy ảo) phổ biến hơn nhưng vẫn có điểm yếu: nhiều mẫu malware hiện nay biết nhận ra mình đang ở trong VM (anti-VM, anti-hook) nên sẽ \"giả vờ vô hại\" để qua mặt.",
  "Vì vậy ngoài phân tích hành vi khi chạy, nhóm nghiên cứu còn hướng tới khai thác dữ liệu bộ nhớ (memory forensics) sau khi hệ thống đã bị nhiễm - đây cũng là hướng của dataset CIC-MalMem-2022.",
]), { x: 0.6, y: 1.85, w: 7.2, h: 4.6 });
breachIcon(s, 8.35, 2.1, 3.1, 3.5, currentAccentHex);
s.addText("Antivirus  >  Sandbox  >  Memory forensics", { x: 8.0, y: 5.75, w: 3.8, h: 0.5,
  align: "center", fontSize: 11, italic: true, color: C.text2 });

s = contentSlide("Bài báo nền: ý tưởng & giới hạn cần lưu ý");
s.addText(bullets([
  "Ý tưởng: Vouvoutsis, Casino, Patsakis (2025, Computers & Security 149) dùng symbolic execution (Angr) để lần theo toàn bộ API call thay vì chỉ chạy thử một lần trong sandbox.",
  "Quy trình: thu thập 14.761 mẫu malware, gom cụm bằng TLSH + DBSCAN, chạy symbolic execution, phân loại bằng auto-sklearn - đạt F1 0,93 (benign) / 0,99 (malware).",
  "Quan trọng: bài báo không dùng CIC-MalMem-2022 - đồ án này chỉ mượn cách tiếp cận (baseline rõ ràng, có cải tiến, giải thích được mô hình, đánh giá đa chỉ số), không copy số liệu.",
]), { x: 0.6, y: 1.85, w: 6.4, h: 4.9 });
s.addTable(
  [
    [{ text: "Giới hạn cần nhớ", options: { bold: true, color: C.text1, fill: tableHeaderFill() } }, { text: "Vì sao", options: { bold: true, color: C.text1, fill: tableHeaderFill() } }],
    ["Phạm vi tệp", "Chỉ Windows PE thường, chưa làm được .NET PE/DLL"],
    ["Path explosion", "Số đường thực thi tăng theo cấp số nhân"],
    ["Mô hình hoá API", "Chưa trọn vẹn, dễ gặp lỗi aliasing"],
    ["Chỉ đặc trưng động", "Chưa kết hợp thêm đặc trưng tĩnh"],
  ].map((row) => row.map((c) => (typeof c === "string" ? { text: c, options: { color: C.text1, fontSize: 13 } } : c))),
  { x: 7.25, y: 1.85, w: 5.5, h: 4.2, colW: [2.0, 3.5], border: { type: "solid", color: C.background2, pt: 1 }, valign: "middle", margin: [4, 8, 4, 8] }
);

// -------------------------------------------------------- 2) Mục tiêu (vàng)
section("02", "Mục tiêu");

s = contentSlide("Mục tiêu của đồ án");
s.addText(bullets([
  "Xây dựng và đánh giá một mô hình phân loại Benign/Malware trên CIC-MalMem-2022, có một baseline đơn giản để so sánh và ít nhất một mô hình cải tiến.",
  "Không chỉ nhìn vào Accuracy: muốn biết mô hình dựa vào đặc trưng nào để ra quyết định (dùng SHAP) và liệu cách giải thích đó có ổn định hay chỉ là trùng hợp.",
  "Trả lời ba câu hỏi: một mô hình tuyến tính đơn giản đã đủ tách Benign/Malware chưa? Mô hình phức tạp hơn có cải thiện đáng kể không? Và đặc trưng quan trọng nhất có thực sự đáng tin hay chỉ là \"dấu vết\" của cách thu thập dữ liệu?",
]), { x: 0.6, y: 1.85, w: 7.2, h: 4.8 });
targetIcon(s, 9.9, 3.9, 3.0, currentAccentHex);

s = contentSlide("Dữ liệu sử dụng: CIC-MalMem-2022");
s.addText(bullets([
  "58.596 dòng, 55 đặc trưng trích xuất bằng Volatility (memory forensics), chia đều 50/50 giữa Benign và Malware.",
  "15 họ malware khác nhau cộng với nhãn Benign; mỗi dòng có thêm Class (nhị phân) và Category (họ cụ thể).",
  "Nguồn chính thức tại unb.ca/cic/datasets/malmem-2022.html (CIC, University of New Brunswick). Bản dùng trong đồ án tải qua mirror trên Hugging Face, checksum SHA-256 đã ghi trong README để tiện kiểm tra lại.",
  "Trích dẫn gốc: Carrier, Victor, Tekeoglu, Lashkari, \u201CDetecting Obfuscated Malware using Memory Feature Engineering\u201D, ICISSP 2022.",
]), { x: 0.6, y: 1.85, w: 6.9, h: 4.8 });
s.addImage({ path: FIG("family_distribution.png"), x: 7.65, y: 1.95, w: 4.9, h: 3.58 });
s.addText("Phân bố 15 họ malware + Benign (màu theo nhóm: Trojan/Ransomware/Spyware).",
  { x: 7.65, y: 5.6, w: 4.9, h: 0.6, fontSize: 11, italic: true, color: C.text2, align: "center" });

s = contentSlide("Vài vấn đề phát hiện được trong dữ liệu");
const dq = [
  ["569 dòng trùng lặp hoàn toàn", "trùng trên cả 55 đặc trưng và không mâu thuẫn nhãn, nên loại bỏ thẳng."],
  ["3 cột không mang thông tin", "pslist.nprocs64bit, handles.nport, svcscan.interactive_process_services chỉ có một giá trị duy nhất."],
  ["Rò rỉ dữ liệu giữa train và test", "29.298 dòng malware thực ra chỉ đến từ 2.906 mẫu nhị phân, mỗi mẫu có khoảng 10 bản chụp bộ nhớ (lộ qua tên file). Nếu chia train/test ngẫu nhiên, các bản chụp gần giống nhau của cùng một mẫu có thể rơi vào cả hai tập."],
  ["Phía Benign không thể nhóm được", "Filename của toàn bộ dòng Benign đều là \"Benign\", nên không xác định được mẫu gốc. Đây là giới hạn của chính dataset, không sửa được chỉ từ file CSV này."],
];
s.addText(
  dq.flatMap((d, i) => ([
    { text: d[0], options: { bold: true, color: currentAccent, fontSize: 16, bullet: { code: "2022", color: currentAccentHex }, breakLine: true, paraSpaceAfter: 2 } },
    { text: d[1], options: { color: C.text1, fontSize: 16, breakLine: true, paraSpaceAfter: i < dq.length - 1 ? 14 : 0, indentLevel: 1 } },
  ])),
  { x: 0.6, y: 1.8, w: 12.1, h: 5.1, valign: "top" }
);

// -------------------------------------------------------- 3) Phương pháp thực hiện (tím)
section("03", "Phương pháp thực hiện");

s = contentSlide("Cách chia dữ liệu và đánh giá");
s.addText(bullets([
  "Vì phát hiện rò rỉ ở slide trước, bước đầu tiên là làm sạch dữ liệu: bỏ dòng trùng lặp, bỏ cột hằng số.",
  "Gán group id theo sample-hash (lấy từ tên file) cho phía malware, để một mẫu nhị phân chỉ nằm trọn trong train hoặc trong test, không bị chia đôi.",
  "Dùng StratifiedGroupKFold với 10 fold, cùng số fold mà bài báo nền dùng, seed cố định = 42 để tái lập được kết quả.",
  "Không chọn \"fold đẹp nhất\" để khoe - mọi chỉ số báo cáo đều lấy trung bình và độ lệch chuẩn trên toàn bộ 10 fold.",
]), { x: 0.6, y: 1.85, w: 12.1, h: 5.0 });

s = contentSlide("Ba mô hình được so sánh");
s.addTable(
  [
    ["Mô hình", "Cấu hình", "Vai trò"].map((t) => ({ text: t, options: { color: C.text1, fontSize: 16, bold: true, fill: tableHeaderFill() } })),
    ["Logistic Regression", "Có chuẩn hoá StandardScaler", "Baseline tuyến tính, đơn giản và dễ diễn giải nhất"],
    ["Random Forest", "300 cây", "Mô hình phi tuyến đầu tiên để xem có cải thiện gì không"],
    ["LightGBM", "400 cây, learning rate 0,05", "Mô hình chính, dùng để chạy SHAP và các phân tích sâu hơn"],
  ].map((row) => (Array.isArray(row) ? row.map((c) => (typeof c === "string" ? { text: c, options: { color: C.text1, fontSize: 16 } } : c)) : row)),
  { x: 0.6, y: 1.9, w: 12.1, h: 2.7, colW: [2.9, 3.2, 6.0], border: { type: "solid", color: C.background2, pt: 1 }, valign: "middle", margin: [6, 10, 6, 10] }
);
s.addText("Dùng chung một chiến lược chia dữ liệu (10-fold group-stratified) cho cả ba mô hình để việc so sánh công bằng.",
  { x: 0.6, y: 4.95, w: 12.1, h: 0.8, fontSize: 16, italic: true, color: C.text2 });

// -------------------------------------------------------- 4) Kết quả đạt được (xanh dương)
section("04", "Kết quả đạt được");

s = contentSlide("Kết quả chính (10-fold group-stratified CV)");
s.addImage({ path: FIG("model_comparison.png"), x: 1.83, y: 1.8, w: 9.68, h: 4.25 });
s.addText("Cả ba mô hình đạt macro-F1 trên 0,998. LightGBM nhỉnh hơn một chút ở chỉ số FPR (0,010% so với 0,090% của baseline).",
  { x: 0.6, y: 6.2, w: 12.1, h: 0.6, fontSize: 16, italic: true, color: C.text2, align: "center" });

s = contentSlide("So với bài báo nền thì sao?");
s.addTable(
  [
    ["", "Bài báo nền", "Đồ án này"].map((t) => ({ text: t, options: { bold: true, color: C.text1, fill: tableHeaderFill() } })),
    ["Dữ liệu", "Tự thu thập, trích xuất bằng symbolic execution", "CIC-MalMem-2022 (memory forensics)"],
    ["Quy mô", "14.761 malware / 1.531 benign", "28.796 malware / 29.231 benign sau làm sạch"],
    ["Mô hình", "auto-sklearn (ensemble tự động)", "Logistic Regression, Random Forest, LightGBM"],
    ["F1 benign / malware", "0,93 / 0,99", "trên 0,999 ở cả ba mô hình"],
    ["Đặc trưng quan trọng nhất", "GetProcessHeap", "svcscan.nservices"],
  ].map((row) => row.map((c) => (typeof c === "string" ? { text: c, options: { color: C.text1, fontSize: 16 } } : c))),
  { x: 0.6, y: 1.85, w: 12.1, h: 3.5, colW: [2.6, 4.75, 4.75], border: { type: "solid", color: C.background2, pt: 1 }, valign: "middle", margin: [4, 8, 4, 8] }
);
s.addText("Hai dataset khác bản chất nhau (API trace và memory forensics) nên bảng này chỉ để đối chiếu phạm vi, không phải bằng chứng đồ án \"vượt\" bài báo gốc.",
  { x: 0.6, y: 5.5, w: 12.1, h: 0.9, fontSize: 16, italic: true, color: C.text2 });

s = contentSlide("Mô hình dựa vào đặc trưng nào để quyết định? (SHAP trên LightGBM)");
s.addImage({ path: FIG("shap_summary_bar.png"), x: 0.6, y: 1.8, w: 5.1, h: 4.75 });
s.addText(bullets([
  "Nhóm đặc trưng dẫn đầu là svcscan.nservices, handles.avg_handles_per_proc và svcscan.process_services.",
  "Đáng chú ý là malfind.uniqueInjections và ldrmodules.not_in_load cũng lọt top-15 - hai đặc trưng này gắn trực tiếp với hành vi ác tính thật sự (code injection, DLL bị ẩn khỏi loader), không chỉ là tương quan ngẫu nhiên.",
  "Kiểm tra lại độ ổn định bằng cách chia nhóm 5 lần độc lập rồi so rank: tương quan Spearman trung bình là 0,888 (thấp nhất 0,785), cho thấy thứ hạng đặc trưng khá nhất quán.",
]), { x: 6.0, y: 1.85, w: 6.7, h: 4.8 });

s = contentSlide("Kết quả cao như vậy có đáng tin không?");
s.addImage({ path: FIG("ablation.png"), x: 0.6, y: 1.85, w: 6.6, h: 4.35 });
s.addText(bullets([
  "svcscan.nservices vượt trội so với mọi đặc trưng khác, nhưng đặc trưng này giống \"dấu vân tay môi trường\" hơn là hành vi ác tính: máy benign chỉ là một bản Windows 10 sạch, còn malware chạy trên nhiều VM khác nhau.",
  "Thử bỏ hẳn nhóm svcscan.* trong ablation thì macro-F1 gần như không đổi (0,9997) - tín hiệu phân tách rải khắp nhiều nhóm đặc trưng.",
  "Khớp với một phê phán đã biết về CIC-MalMem-2022: dataset có thể dễ tách biệt do cách thu thập, chưa chắc phản ánh đúng độ khó của malware ngoài thực tế.",
  "Điểm tích cực: có thể giảm từ 52 xuống 15 đặc trưng mà hầu như không mất hiệu năng, tức giảm khoảng 70% chi phí tính toán nếu triển khai thật.",
]), { x: 7.45, y: 1.85, w: 5.3, h: 4.8 });

s = contentSlide("Nhìn vào lỗi cụ thể (baseline Logistic Regression)");
s.addTable(
  [
    ["Họ / nhóm", "Số mẫu test", "Số lỗi", "Accuracy"].map((t) => ({ text: t, options: { color: C.text1, fontSize: 16, bold: true, fill: tableHeaderFill() } })),
    ["Trojan-Reconyc", "289", "3", "98,96%"],
    ["Ransomware-Shade", "358", "2", "99,44%"],
    ["Spyware-180solutions", "480", "2", "99,58%"],
    ["Ransomware-Maze", "410", "1", "99,76%"],
    ["Benign", "5.847", "2", "99,97%"],
    ["10 họ còn lại", "-", "0", "100%"],
  ].map((row) => (Array.isArray(row) ? row.map((c) => (typeof c === "string" ? { text: c, options: { color: C.text1, fontSize: 14 } } : c)) : row)),
  { x: 0.6, y: 1.9, w: 6.2, h: 4.0, colW: [2.3, 1.3, 1.2, 1.4], border: { type: "solid", color: C.background2, pt: 1 }, valign: "middle", margin: [4, 8, 4, 8] }
);
s.addImage({ path: FIG("confusion_matrix_lightgbm.png"), x: 7.1, y: 1.9, w: 3.3, h: 3.3 });
s.addText(bullets([
  "Baseline chỉ sai 10 trên tổng số 11.606 mẫu test, lỗi dồn vào vài họ có đặc trưng khá giống benign.",
  "LightGBM (xem confusion matrix bên trên) không còn sai mẫu nào trên cùng tập test, cho thấy mô hình này nắm bắt tốt hơn các tương tác phi tuyến giữa đặc trưng.",
]), { x: 7.1, y: 5.3, w: 5.6, h: 1.6 });

// -------------------------------------------------------- 5) Khó khăn và kế hoạch tiếp theo (ô liu)
section("05", "Khó khăn và kế hoạch tiếp theo");

s = contentSlide("Khó khăn và kế hoạch tiếp theo");
s.addText(bullets([
  "Bài báo nền nặng kỹ thuật (symbolic execution, Angr) - mất thời gian tách phần dùng làm nền phương pháp luận và phần không áp dụng được vì khác dataset.",
  "Benign không có group id nên chỉ nhóm được phía malware khi chia train/test, rủi ro rò rỉ nhẹ phía benign vẫn còn.",
  "Cả ba mô hình đều đạt kết quả gần như tuyệt đối nên khó biết mô hình nào thực sự tốt hơn, phải làm thêm ablation và phân tích lỗi mới thấy khác biệt.",
  "Thời gian giữa kỳ có hạn nên chưa kịp làm leave-one-family-out hay tính bootstrap confidence interval.",
]), { x: 0.6, y: 1.9, w: 5.9, h: 4.9 });
s.addText(bullets([
  "Làm một demo nhỏ (CLI/web) nhập một dòng đặc trưng, trả nhãn dự đoán kèm SHAP force-plot giải thích riêng cho trường hợp đó.",
  "Thử leave-one-family-out để kiểm tra mô hình tổng quát ra sao với một họ malware hoàn toàn chưa gặp.",
  "Tính bootstrap confidence interval cho macro-F1 và FPR để so sánh ba mô hình chặt chẽ hơn.",
  "Hoàn thiện báo cáo 20-30 trang theo format môn học, đóng gói mã nguồn, README và quay video demo ngắn.",
]), { x: 6.8, y: 1.9, w: 5.9, h: 4.9 });
s.addShape("rect", { x: 6.65, y: 1.9, w: 0.02, h: 4.8, fill: { color: THEME.colors.lt2 }, line: { type: "none" } });
s.addText("Khó khăn", { x: 0.6, y: 1.55, w: 5.9, h: 0.35, fontSize: 13, bold: true, color: currentAccentHex });
s.addText("Kế hoạch tiếp theo", { x: 6.8, y: 1.55, w: 5.9, h: 0.35, fontSize: 13, bold: true, color: currentAccentHex });

// Lời cảm ơn
s = pres.addSlide({ masterName: "TITLE" });
cornerBlob(s, 0, 0, 3.6, BLOB.sand);
cornerBlob(s, 13.33, 0, 3.6, BLOB.olive);
cornerBlob(s, 0, 7.5, 3.2, BLOB.blue);
cornerBlob(s, 13.33, 7.5, 3.4, BLOB.pink);
s.addText("Cảm ơn thầy/cô\nđã theo dõi", { placeholder: "title" });

(async () => {
  const outFile = path.resolve(__dirname, "DT088_giua_ky.pptx");
  await pres.writeFile({ fileName: outFile });
  await applyTheme(outFile, THEME);
  console.log("Saved:", outFile);
})();
