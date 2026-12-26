const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { applyTheme } = require("./apply_theme.js");

const FIG = (name) => path.resolve(__dirname, "..", "results", "figures", name);

// Cùng bảng màu/theme với bản giữa kỳ ("giấy kem + blob góc pastel + tiêu đề tím")
const THEME = {
  name: "MalMemSec",
  headFontFace: "Times New Roman",
  bodyFontFace: "Times New Roman",
  colors: {
    dk1: "2B2420",
    lt1: "F1EDE4",
    dk2: "6B6158",
    lt2: "E3DACA",
    accent1: "2D8FBF", // xanh dương đậm - mục Kết quả
    accent2: "D1687E", // hồng đậm - mục Giới thiệu đề tài
    accent3: "5B4FA3", // tím đậm - mục Phương pháp + màu tiêu đề chung
    accent4: "C9A227", // vàng/mù tạt đậm - mục Mục tiêu
    accent5: "D1453D", // đỏ - cảnh báo
    accent6: "7A8A2E", // ô liu đậm - mục Khó khăn & kết luận
    hlink: "2D8FBF",
    folHlink: "5B4FA3",
  },
};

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

function cornerBlob(slide, cx, cy, size, color, transparency) {
  slide.addShape("ellipse", {
    x: cx - size / 2, y: cy - size / 2, w: size, h: size,
    fill: { color, transparency: transparency ?? 0 }, line: { type: "none" },
  });
}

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

// Khung kiểu terminal cho log/output thật của demo.py
function terminalBox(slide, x, y, w, h, lines) {
  slide.addShape("roundRect", { x, y, w, h, fill: { color: THEME.colors.lt2 },
    line: { color: THEME.colors.dk2, width: 0.75 }, rectRadius: 0.06 });
  slide.addText(lines.join("\n"), { x: x + 0.2, y: y + 0.16, w: w - 0.4, h: h - 0.32,
    fontFace: "Consolas", fontSize: 12, color: C.text1, valign: "top" });
}

// ---------------------------------------------------------------- masters --
// Chữ đầu/cuối trang bìa đặt từ x = 2.0 để không bị blob ở góc che
const COVER_TEXT = { x: 2.0, w: 9.3, h: 0.4, fontFace: THEME.bodyFontFace, fontSize: 13, color: C.text2 };
pres.defineSlideMaster({
  title: "TITLE",
  background: { color: C.background1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.9, y: 2.0, w: 11.5, h: 1.5,
        fontFace: THEME.headFontFace, fontSize: 32, bold: true, color: TITLE_COLOR, align: "left" }, text: "" } },
    { text: { options: { ...COVER_TEXT, y: 0.6 }, text: "DT088 - Đồ án cuối kỳ" } },
    { text: { options: { ...COVER_TEXT, y: 6.65 }, text: "DT088 - Phân tích bộ nhớ malware trên CIC-MalMem-2022" } },
  ],
});

pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.6, w: 12.1, h: 0.6, margin: 0,
        fontFace: THEME.headFontFace, fontSize: 22, bold: true, color: TITLE_COLOR, align: "left", valign: "middle" }, text: "" } },
  ],
  slideNumber: { x: 12.55, y: 7.0, w: 0.5, h: 0.35, fontFace: THEME.bodyFontFace, fontSize: 13, color: C.text2 },
});

// ------------------------------------------------------------ small helpers
const RATIO = { family: 7.2 / 4.9, results: 9.0 / 3.6, shap: 7.2 / 5.0, services: 7.6 / 3.9, lofo: 7.4 / 5.0 };

// "**chữ**" trong chuỗi sẽ được in đậm
function bullets(items) {
  return items.flatMap((t, i) => {
    const parts = t.split("**").map((text, k) => ({ text, bold: k % 2 === 1 })).filter((p) => p.text);
    return parts.map((p, k) => ({ text: p.text, options: {
      ...(k === 0 ? { bullet: { code: "2022", color: currentAccentHex } } : {}),
      bold: p.bold, color: C.text1, fontSize: 16, paraSpaceAfter: 11,
      breakLine: k === parts.length - 1 && i < items.length - 1 } }));
  });
}

function text(slide, items, x, y, w, h) {
  slide.addText(bullets(items), { x, y, w, h, margin: 0, valign: "top", fontFace: THEME.bodyFontFace });
}

function note(slide, t, x, y, w) {
  slide.addText(t, { x, y, w, h: 0.55, margin: 0, valign: "top", fontSize: 13, italic: true, color: C.text2 });
}

function heading(slide, t, x, y, w) {
  slide.addText(t, { x, y, w, h: 0.35, margin: 0, fontSize: 16, bold: true, color: currentAccentHex });
}

function chart(slide, name, x, y, w) {
  slide.addImage({ path: FIG(`final/${name}.png`), x, y, w, h: w / RATIO[name] });
}

function grid(slide, rows, x, y, colW, rowH, size = 14, align = "center") {
  slide.addTable(rows.map((row, r) => row.map((t, c) => ({ text: t, options: {
    bold: r === 0, color: C.text1, fontSize: size, align: c === 0 ? "left" : align,
    ...(r === 0 ? { fill: { color: tint(currentAccentHex, 0.78) } } : {}) } }))),
  { x, y, w: colW.reduce((a, b) => a + b), colW, rowH, border: { type: "solid", color: "CFC4B0", pt: 1 },
    valign: "middle", margin: [0.04, 0.1, 0.04, 0.1] });
}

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
  sl.addShape("roundRect", { x: 0.6, y: 0.14, w: badgeW, h: 0.34, fill: { color: currentAccentHex }, line: { type: "none" }, rectRadius: 0.17 });
  sl.addText(currentSectionLabel, { x: 0.6, y: 0.14, w: badgeW, h: 0.34, align: "center", valign: "middle", margin: 0,
    fontFace: THEME.bodyFontFace, fontSize: 11, bold: true, color: "FFFFFF" });
  sl.addText(title, { placeholder: "title" });
  sl.addShape("rect", { x: 0.6, y: 1.27, w: 1.5, h: 0.06, fill: { color: currentAccent }, line: { type: "none" } });
  return sl;
}

function coverBlobs(slide, tl, tr, bl, br) {
  cornerBlob(slide, 0, 0, 3.6, tl);
  cornerBlob(slide, 13.33, 0, 3.6, tr);
  cornerBlob(slide, 0, 7.5, 3.2, bl);
  cornerBlob(slide, 13.33, 7.5, 3.4, br);
}

// -------------------------------------------------------- số liệu từ results/
const load = (name) => JSON.parse(fs.readFileSync(path.resolve(__dirname, "..", "results", name), "utf8"));
const CV = load("cv_summary.json"), SENS = load("sensitivity_checks.json"), BOOT = load("bootstrap_ci.json"), LOFO = load("lofo_summary.json");
const vn = (x, d = 4) => x.toFixed(d).replace(".", ",").replace("-", "−");
const pct = (x, d = 3) => vn(x * 100, d) + "%";
const one = SENS.cv_hash_groups.one_threshold, oneLofo = SENS.lofo_no_shared_binaries.one_threshold;
const diff = BOOT.paired_diff.macro_f1;
const ci = (d) => `[${vn(d.ci_low, 5)}; ${vn(d.ci_high, 5)}]`;

// ============================================================== SLIDE DECK
// Cùng khung 15 slide với bản giữa kỳ, thay bằng kết quả cuối kỳ.

let s = pres.addSlide({ masterName: "TITLE" });
coverBlobs(s, BLOB.pink, BLOB.blue, BLOB.olive, BLOB.sand);
s.addText("Phân tích bộ nhớ malware\ntrên CIC-MalMem-2022", { placeholder: "title" });
s.addText(
  "Xây dựng mô hình phân loại Benign/Malware, giải thích bằng SHAP\n\n" +
  "Họ và tên: Đinh Ngọc Kim Ngân\nMSSV: 1150080067\nLớp: 11_THMT\nGiảng viên hướng dẫn: ThS. Phạm Trọng Huynh",
  { x: 0.9, y: 3.75, w: 11.5, h: 2.3, fontFace: THEME.bodyFontFace, fontSize: 18, color: C.text1, align: "left", isTextBox: true });

// -------------------------------------------------------- 1) Giới thiệu đề tài (hồng)
section("01", "Giới thiệu đề tài");

s = contentSlide("Vấn đề đặt ra");
text(s, [
  "Antivirus dựa trên chữ ký dễ bỏ sót malware đã bị làm rối mã hoặc là biến thể mới chưa từng gặp.",
  "Sandbox (chạy thử trong máy ảo) phổ biến hơn nhưng vẫn có điểm yếu: nhiều mẫu malware nhận ra mình đang ở trong máy ảo nên \"giả vờ vô hại\" để qua mặt.",
  "Vì vậy có thêm hướng phân tích bộ nhớ (memory forensics): chụp lại RAM của máy rồi tìm dấu vết malware trong đó. Đây cũng là hướng của bộ dữ liệu CIC-MalMem-2022.",
], 0.6, 2.0, 7.0, 4.4);
["Antivirus", "Sandbox", "Phân tích bộ nhớ"].forEach((label, i) => {
  const y = 1.95 + i * 1.24;
  s.addShape("roundRect", { x: 8.35, y, w: 3.3, h: 1.02, fill: { color: i < 2 ? tint(currentAccentHex, 0.4 - i * 0.15) : currentAccentHex }, line: { type: "none" }, rectRadius: 0.07 });
  s.addText(label, { x: 8.35, y, w: 3.3, h: 1.02, margin: 0, align: "center", valign: "middle", fontSize: 16, bold: true, color: i < 2 ? C.text1 : "FFFFFF" });
});
s.addShape("line", { x: 8.35, y: 1.95, w: 3.3, h: 2.26, line: { color: THEME.colors.accent5, width: 2.75 }, flipV: true });
note(s, "Malware qua mặt được hai lớp đầu nhưng vẫn để lại dấu vết trong bộ nhớ.", 8.35, 5.65, 3.0);

s = contentSlide("Bài báo nền: ý tưởng và so sánh với đồ án");
text(s, [
  "Vouvoutsis, Casino, Patsakis (2025, Computers & Security 149) dùng symbolic execution (Angr) để lần theo lời gọi API thay vì chỉ chạy thử trong sandbox.",
  "Giới hạn: chưa xử lý được .NET và DLL, số nhánh thực thi tăng theo cấp số nhân, chưa dùng đặc trưng tĩnh.",
  "Đồ án mượn cách làm: có baseline, có mô hình cải tiến, giải thích được, đánh giá nhiều chỉ số.",
  "Hai bên **khác dữ liệu và khác đặc trưng** nên điểm cao hơn không có nghĩa là \"vượt\" bài báo.",
], 0.6, 1.9, 5.3, 4.7);
grid(s, [
  ["", "Bài báo nền", "Đồ án này"],
  ["Dữ liệu", "Tự thu thập, chuỗi lời gọi API", "CIC-MalMem-2022, đặc trưng bộ nhớ"],
  ["Quy mô", "14.761 malware\n1.531 benign", "28.796 malware\n29.231 benign"],
  ["Mô hình", "auto-sklearn", "Logistic Regression, Random Forest, LightGBM"],
  ["F1 benign / malware", "0,93 / 0,99", "từ 0,9988 trở lên ở cả hai lớp"],
  ["Đặc trưng mạnh nhất", "GetProcessHeap", "svcscan.nservices"],
], 6.25, 1.85, [1.65, 2.2, 2.6], 0.58);

// -------------------------------------------------------- 2) Mục tiêu (vàng)
section("02", "Mục tiêu");

s = contentSlide("Mục tiêu của đồ án");
text(s, [
  "Xây dựng và đánh giá mô hình phân loại Benign/Malware trên CIC-MalMem-2022, có một baseline đơn giản để so sánh và hai mô hình mạnh hơn.",
  "Không chỉ nhìn vào điểm số: muốn biết mô hình dựa vào đặc trưng nào để quyết định (dùng SHAP).",
  "Trả lời ba câu hỏi: baseline tuyến tính đã đủ tách Benign/Malware chưa? Mô hình phức tạp hơn cải thiện được bao nhiêu? Đặc trưng quan trọng nhất có đáng tin hay chỉ là \"dấu vết\" của cách tạo dữ liệu?",
], 0.6, 2.0, 7.2, 4.5);
targetIcon(s, 9.9, 3.75, 3.0, currentAccentHex);

s = contentSlide("Dữ liệu sử dụng: CIC-MalMem-2022");
text(s, [
  "58.596 dòng, 55 đặc trưng trích bằng Volatility, chia đều 50/50 giữa Benign và Malware. Phần malware có 15 họ.",
  "**Malware:** 2.916 mẫu chạy trong máy ảo Windows 10, mỗi mẫu chụp bộ nhớ 10 lần.",
  "**Benign:** hoạt động bình thường của người dùng, sau đó sinh thêm dòng bằng SMOTE cho cân bằng hai lớp.",
  "Nguồn: Carrier, Victor, Tekeoglu, Lashkari, ICISSP 2022 (CIC, University of New Brunswick).",
], 0.6, 1.95, 5.7, 4.6);
chart(s, "family", 6.5, 1.75, 5.75);
note(s, "Số dòng của từng họ malware sau khi làm sạch.", 7.9, 5.75, 3.4);

s = contentSlide("Vài vấn đề phát hiện được trong dữ liệu");
[
  ["569 dòng trùng lặp và 3 cột không mang thông tin", "Đã loại bỏ, còn lại 58.027 dòng và 52 đặc trưng."],
  ["Nhiều bản chụp của cùng một mẫu", "Gần 29 nghìn dòng malware chỉ đến từ 2.887 mẫu. Nếu chia ngẫu nhiên, các bản chụp gần giống nhau sẽ rơi vào cả train và test, nên phải gom theo mẫu rồi mới chia."],
  ["19 mẫu nằm ở hai họ khác nhau", "Cách gom ban đầu chưa chặn hết. Đã chạy lại với nhóm chỉ theo mã hash, kết quả gần như không đổi."],
  ["Phía Benign không thể gom nhóm", "Dòng benign không có mã mẫu, lại có dòng sinh bằng SMOTE. Rò rỉ phía này có thể vẫn còn, không sửa được nếu chỉ có tệp CSV."],
].forEach(([head, desc], i) => {
  const y = 1.75 + i * 1.18;
  s.addText([{ text: head, options: { bullet: { code: "2022" }, bold: true, color: "8A6D10", fontSize: 16 } }], { x: 0.6, y, w: 11, h: 0.35, margin: 0, valign: "top" });
  s.addText(desc, { x: 0.975, y: y + 0.34, w: 10.3, h: 0.65, margin: 0, valign: "top", fontSize: 16, color: C.text1 });
});

// -------------------------------------------------------- 3) Phương pháp thực hiện (tím)
section("03", "Phương pháp thực hiện");

s = contentSlide("Cách chia dữ liệu và ba mô hình được so sánh");
grid(s, [
  ["Mô hình", "Cấu hình", "Vai trò"],
  ["Logistic Regression", "Có chuẩn hoá StandardScaler", "Baseline tuyến tính, đơn giản và dễ diễn giải nhất"],
  ["Random Forest", "300 cây", "Mô hình phi tuyến để xem có cải thiện gì không"],
  ["LightGBM", "400 cây, learning rate 0,05", "Mô hình chính, dùng để chạy SHAP và các phân tích sâu hơn"],
], 0.6, 1.8, [2.7, 3.4, 6.0], 0.5, 16, "left");
text(s, [
  "Chia 10 fold bằng StratifiedGroupKFold, seed cố định 42. Các bản chụp trong cùng một nhóm luôn nằm trọn ở train hoặc ở test.",
  "Không chọn \"fold đẹp nhất\": mọi chỉ số đều là trung bình trên cả 10 fold.",
  "Cuối kỳ làm thêm: demo, leave-one-family-out (gặp họ malware chưa thấy), khoảng tin cậy bootstrap và kiểm tra độ nhạy.",
], 0.6, 4.2, 10.6, 2.6);

// -------------------------------------------------------- 4) Kết quả đạt được (xanh dương)
section("04", "Kết quả đạt được");

s = contentSlide("Kết quả chính (10 fold, kèm khoảng tin cậy 95%)");
chart(s, "results", 1.75, 1.5, 9.8);
text(s, [
  `Cả ba mô hình đạt macro-F1 trên 0,998. LightGBM báo nhầm ít nhất: ${pct(CV.lightgbm.fpr.mean)} so với ${pct(CV.logreg.fpr.mean)} của baseline.`,
  `Bootstrap: LightGBM hơn baseline ${vn(diff.lightgbm_minus_logreg.mean_diff, 5)} macro-F1 (KTC 95% ${ci(diff.lightgbm_minus_logreg)}), có ý nghĩa thống kê nhưng nhỏ.`,
  "LightGBM và Random Forest chưa khác nhau rõ. Bootstrap chỉ dựa trên 10 fold nên là ước lượng gần đúng.",
], 0.9, 5.55, 10.3, 1.5);

s = contentSlide("Mô hình dựa vào đặc trưng nào để quyết định? (SHAP trên LightGBM)");
chart(s, "shap", 0.5, 1.65, 6.9);
text(s, [
  "Dẫn đầu là svcscan.nservices (tổng số dịch vụ trên máy), gấp 3,7 lần đặc trưng thứ hai.",
  "Các vị trí đầu đều là số đếm của **cả máy**, không gắn với một tiến trình đáng ngờ nào.",
  "malfind và ldrmodules thường là dấu hiệu của malware, nhưng ở đây nằm cuối bảng và **ngược chiều**: benign có trung vị 74 module ẩn, malware chỉ 46.",
  "Thứ hạng khá ổn định giữa 5 fold (Spearman trung bình 0,888).",
], 7.75, 1.9, 4.8, 4.0);

s = contentSlide("Kết quả cao như vậy có đáng tin không?");
chart(s, "services", 0.5, 1.75, 7.0);
note(s, "1,5% số dòng malware nằm ngoài khoảng 385–395 nên không hiện trên hình.", 0.9, 5.5, 6.5);
text(s, [
  "93,0% dòng malware có đúng 389 dịch vụ, còn 98,2% dòng benign có 392 hoặc 395.",
  `Chỉ cần **một ngưỡng** trên số dịch vụ đã đạt macro-F1 **${vn(one.macro_f1_mean)}**.`,
  "Bỏ hẳn nhóm svcscan thì điểm vẫn không giảm (0,9997), vì nhiều đặc trưng khác cũng lệch theo hai lớp.",
  "Vậy bộ dữ liệu này \"quá dễ\": điểm cao chủ yếu do trạng thái máy của hai lớp khác nhau.",
], 7.8, 1.9, 4.75, 4.0);

s = contentSlide("Demo: dự đoán một mẫu và giải thích");
const log = fs.readFileSync(path.resolve(__dirname, "..", "results", "demo_output.txt"), "utf8").split(/\r?\n/);
const at = log.findIndex((l) => l.startsWith("5)"));
terminalBox(s, 0.6, 1.9, 7.4, 2.75, ["$ python src/demo.py", "...", ...log.slice(at, at + 9).map((l) => l.replace(/ {2,}shap/, (m) => m.slice(4)))]);
note(s, "Kết quả chạy thật. Thêm --index N để chọn mẫu khác.", 0.6, 4.8, 7.4);
text(s, [
  "Demo chạy trong khoảng 10–15 giây: huấn luyện LightGBM trên một fold, dự đoán một mẫu rồi in ra 5 đặc trưng ảnh hưởng nhiều nhất.",
  "Mẫu thuộc họ Ransomware-Ako và được dự đoán đúng là Malware.",
  "Nhưng cả 5 lý do đều là số đếm của máy, không có lý do nào nói về việc mã hoá tệp.",
], 8.35, 1.95, 4.2, 4.0);

s = contentSlide("Leave-one-family-out: gặp họ malware chưa từng thấy");
chart(s, "lofo", 0.5, 1.65, 7.0);
text(s, [
  "Loại hẳn một họ khỏi tập train rồi kiểm tra trên đúng họ đó, lặp lại cho cả 15 họ.",
  `LightGBM đạt recall trung bình ${vn(LOFO.lightgbm.family_recall_mean)}, phát hiện đủ 100% ở 13 họ.`,
  `Chỉ bỏ sót ${SENS.lofo_missed_by_lightgbm.n_rows} dòng, và **cả ${SENS.lofo_missed_by_lightgbm.n_rows} dòng đều có 392 dịch vụ, 222 driver** như máy benign.`,
  "Mô hình một ngưỡng cho kết quả gần như y hệt. Mô hình đang nhận ra trạng thái máy nhiều hơn là nhận ra malware.",
], 7.8, 1.9, 4.75, 4.0);

s = contentSlide("Kết luận");
text(s, [
  `**Baseline đã đủ chưa?** Trên bộ dữ liệu này là đủ: Logistic Regression đạt macro-F1 ${vn(CV.logreg.macro_f1.mean)}, một ngưỡng duy nhất cũng đạt ${vn(one.macro_f1_mean)}.`,
  "**Mô hình phức tạp hơn cải thiện bao nhiêu?** Chỉ khoảng 0,001 macro-F1. Có ý nghĩa thống kê nhưng nhỏ, rõ nhất là giảm báo nhầm từ 5 đến 9 lần.",
  "**Đặc trưng quan trọng nhất có đáng tin không?** Nó phản ánh trạng thái chung của máy lúc chụp. Chưa có bằng chứng mô hình học được hành vi của malware.",
  "Vì vậy không nên lấy điểm 0,9998 để nói mô hình phát hiện được 99,98% malware ngoài thực tế.",
], 0.6, 2.0, 11.2, 3.5);

// -------------------------------------------------------- 5) Khó khăn và kế hoạch (ô liu)
section("05", "Khó khăn và kế hoạch tiếp theo");

s = contentSlide("Khó khăn và kế hoạch tiếp theo");
heading(s, "Khó khăn", 0.6, 1.75, 5.6);
text(s, [
  "Cả ba mô hình đều gần như tuyệt đối nên khó so sánh, phải làm thêm nhiều kiểm tra mới thấy vấn đề nằm ở dữ liệu.",
  "Benign không có mã mẫu nên không chặn được hết rò rỉ dữ liệu.",
  "Tài liệu về cách tạo bộ dữ liệu thiếu chi tiết, nhất là phía benign.",
  "Bài báo nền nặng kỹ thuật, mất thời gian tách phần áp dụng được.",
], 0.6, 2.2, 5.5, 4.2);
s.addShape("rect", { x: 6.4, y: 1.8, w: 0.02, h: 4.3, fill: { color: "CFC4B0" }, line: { type: "none" } });
heading(s, "Kế hoạch tiếp theo", 6.8, 1.75, 5.6);
text(s, [
  "Kiểm tra mô hình trên một bộ dữ liệu bộ nhớ khác. Đây là việc quan trọng nhất.",
  "Bỏ các số đếm của cả máy, chỉ giữ đặc trưng gắn với từng tiến trình rồi đánh giá lại.",
  "Thử phân loại theo từng họ malware, kết hợp thêm đặc trưng tĩnh.",
  "Phát triển demo thành giao diện web.",
], 6.8, 2.2, 5.5, 3.4);

s = pres.addSlide({ masterName: "TITLE" });
coverBlobs(s, BLOB.sand, BLOB.olive, BLOB.blue, BLOB.pink);
s.addText("Cảm ơn thầy/cô\nđã theo dõi", { placeholder: "title" });

// pptxgenjs ghi lại <a:pPr> cho từng đoạn chữ trong cùng một dòng (thường + đậm), làm mất dấu
// đầu dòng và sai chuẩn XML. Chỉ giữ <a:pPr> đầu tiên của mỗi đoạn văn.
async function keepFirstParagraphProps(file) {
  const JSZip = require(require.resolve("jszip", { paths: [require.resolve("pptxgenjs")] }));
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    const xml = await zip.file(name).async("string");
    zip.file(name, xml.replace(/<a:p>.*?<\/a:p>/gs, (par) => {
      let seen = 0;
      return par.replace(/<a:pPr\b[^>]*?(?:\/>|>.*?<\/a:pPr>)/gs, (m) => (seen++ ? "" : m));
    }));
  }
  fs.writeFileSync(file, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

(async () => {
  const outFile = path.resolve(process.argv[2] || path.join(__dirname, "DT088_cuoi_ky.pptx"));
  await pres.writeFile({ fileName: outFile });
  await applyTheme(outFile, THEME);
  await keepFirstParagraphProps(outFile);
  console.log("Saved:", outFile);
})();
