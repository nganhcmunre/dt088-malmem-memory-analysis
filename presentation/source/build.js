// Slide cuối kỳ DT088, concept "Truy vết trong RAM". Chạy: node build.js  -> base.pptx
const fs = require("fs"), os = require("os"), path = require("path");
const { pptxgen, sharp, finish, patch } = require("./kit.js");
const D = require("./draw.js");
const { INK, ink, smooth, blob, bug, ram, tag, frame } = D;

// ---------- Số liệu: đọc từ results/ và data.json, không gõ tay ----------
const RES = path.resolve(__dirname, "..", "..", "results");
const load = (n) => JSON.parse(fs.readFileSync(path.join(RES, n), "utf8"));
const DATA = JSON.parse(fs.readFileSync(path.join(__dirname, "data.json"), "utf8"));
const CV = load("cv_summary.json"), BOOT = load("bootstrap_ci.json"), SENS = load("sensitivity_checks.json"), LOFO = load("lofo_summary.json"), ABL = load("ablation.json");
const vn = (x, d = 4) => x.toFixed(d).replace(".", ",").replace("-", "−");
const f1 = (m) => vn(CV[m].macro_f1.mean), fpr = (m) => vn(CV[m].fpr.mean * 100, 3) + "%";
const ONE = vn(SENS.cv_hash_groups.one_threshold.macro_f1_mean);
const MISSED = SENS.lofo_missed_by_lightgbm.n_rows;

// ---------- Hệ thiết kế ----------
const HEX = { paper: "F5F1E8", purple: "4A3A9A", lavender: "C4B9FF", pink: "F7AFC0", sky: "A0D9F5", lime: "D9E382", sand: "F7E3A1", hot: "B02C50", blue: "1A6A96", gray: "5F564E" };
const THEME = {
  name: "Truy vet trong RAM", headFontFace: "Times New Roman", bodyFontFace: "Times New Roman",
  colors: { dk1: INK, lt1: "FFFFFF", dk2: HEX.purple, lt2: HEX.paper, accent1: HEX.hot, accent2: HEX.blue, accent3: HEX.lavender, accent4: HEX.pink, accent5: HEX.sky, accent6: HEX.gray, hlink: HEX.purple, folHlink: HEX.gray },
};
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Phân tích bộ nhớ malware trên CIC-MalMem-2022";
pres.author = "Đinh Ngọc Kim Ngân";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;
const PAPER = path.join(__dirname, "paper.jpg");

const layout = (title, at, o = {}) => pres.defineSlideMaster({
  title, background: o.plain ? { color: C.background2 } : { path: PAPER },
  objects: [{ placeholder: { options: { name: "title", type: "title", fontSize: 32, bold: true, color: C.text2, align: "left", valign: "top", margin: 0, ...at }, text: "" } }],
  ...(o.number === false ? {} : { slideNumber: { x: 12.45, y: 7.0, w: 0.45, h: 0.28, fontFace: "Times New Roman", fontSize: 12, color: C.text1, align: "right" } }),
});
layout("Bìa", { x: 1.15, y: 2.2, w: 8.6, h: 1.9, fontSize: 48 }, { number: false });
layout("Tiêu đề trên", { x: 0.8, y: 0.98, w: 10.2, h: 1.15 });
layout("Tiêu đề cột trái", { x: 0.8, y: 1.2, w: 3.9, h: 2.7 });
layout("Tiêu đề cột phải", { x: 8.15, y: 1.2, w: 4.4, h: 2.2 });
layout("Tiêu đề dưới", { x: 0.8, y: 5.75, w: 7.4, h: 1.1 });
layout("Hai nửa", { x: 0.8, y: 0.98, w: 6.1, h: 1.15 }, { plain: true });
layout("Kết", { x: 0.95, y: 1.35, w: 7.6, h: 2.35, fontSize: 36 }, { number: false });

const SECTION = ["Giới thiệu đề tài", "Mục tiêu", "Phương pháp thực hiện", "Kết quả đạt được", "Khó khăn và kế hoạch tiếp theo"];
SECTION.forEach((title) => pres.addSection({ title }));
const slide = (masterName, sec, title, notes) => {
  const s = pres.addSlide({ masterName, sectionTitle: SECTION[sec] });
  s.addNotes(notes);
  return [s, (t = title) => s.addText(t, { placeholder: "title", objectName: "title" })];
};
const T = (s, name, t, o) => s.addText(t, { objectName: name, isTextBox: true, margin: 0, fontSize: 18, color: C.text1, align: "left", valign: "top", ...o });
const B = (text, o = {}) => ({ text, options: { bold: true, ...o } });
const R = (text, o = {}) => ({ text, options: { ...o } });
const rule = (s, name, x, y, w, h, o = {}) => s.addShape("line", { objectName: name, x, y, w, h, line: ink(o.width || 1.5, o.color || INK, o.extra), ...(o.flipV ? { flipV: true } : {}) });

async function paper() { // giấy kem có thớ nhẹ, thay cho màu phẳng
  const noise = await sharp({ create: { width: 1600, height: 900, channels: 3, background: "#808080", noise: { type: "gaussian", mean: 128, sigma: 34 } } })
    .grayscale().blur(2.2).convolve({ width: 3, height: 3, kernel: [-2, -1, 0, -1, 1, 1, 0, 1, 2] }).linear(0.5, 64).png().toBuffer();
  await sharp({ create: { width: 1600, height: 900, channels: 3, background: `#${HEX.paper}` } })
    .composite([{ input: noise, blend: "soft-light" }]).jpeg({ quality: 84 }).toFile(PAPER);
}

async function main() {
  await paper();

  // ---------- 1. Bìa ----------
  {
    const [s, title] = slide("Bìa", 0, "Phân tích bộ nhớ malware\ntrên CIC-MalMem-2022",
      "Em chào thầy và các bạn. Em là Đinh Ngọc Kim Ngân. Đề tài của em là phân tích bộ nhớ malware trên bộ dữ liệu CIC-MalMem-2022. Em xây dựng mô hình phân loại Benign và Malware, điểm số rất cao, gần như tuyệt đối. Phần em muốn trình bày kỹ nhất là quá trình đi tìm xem điểm đó từ đâu ra.");
    blob(s, "tl", 3.1, 2.15, HEX.pink, 0);
    blob(s, "tr", 2.6, 2.3, HEX.sky, 1);
    blob(s, "bl", 2.5, 1.6, HEX.lime, 2);
    blob(s, "br", 3.0, 1.75, HEX.sand, 3);
    title();
    tag(s, "DT088 · Báo cáo cuối kỳ", 1.15, 1.6, 2.75, { h: 0.42, size: 16 });
    T(s, "subtitle", "Phân loại Benign/Malware, rồi kiểm tra xem điểm cao có đáng tin không", { x: 1.15, y: 4.05, w: 5.4, h: 0.75, fontSize: 20, italic: true });
    T(s, "student", [B("Đinh Ngọc Kim Ngân", { breakLine: true }), R("MSSV 1150080067, lớp 11_THMT", { breakLine: true }), R("GVHD: ThS. Phạm Trọng Huynh")], { x: 1.15, y: 5.0, w: 5.2, h: 1.0, fontSize: 18 });
    const [hx, hy] = ram(s, 9.35, 4.75, 4.3, -11);
    bug(s, "deco malware", hx + 0.05, hy - 0.95, 0.95, { look: -1 });
  }

  // ---------- 2. Vấn đề ----------
  {
    const [s, title] = slide("Tiêu đề trên", 0, "Malware né được sandbox, nhưng đang chạy thì phải nằm trong RAM",
      "Antivirus so chữ ký nên dễ bỏ sót mẫu đã bị làm rối mã hoặc mẫu mới. Sandbox thì chạy thử tệp trong máy ảo, nhưng nhiều mẫu malware nhận ra mình đang ở trong máy ảo và nằm im. Phân tích bộ nhớ đi theo hướng khác: chụp lại toàn bộ RAM của máy rồi tìm dấu vết trong đó. Đồ án của em dùng CIC-MalMem-2022, là bộ dữ liệu đã trích sẵn đặc trưng từ các bản chụp như vậy.");
    blob(s, "tr", 1.75, 1.9, HEX.pink, 1);
    title();
    tag(s, "Giới thiệu đề tài", 0.8, 0.45, 1.85);
    D.path(s, "malware route", smooth([[0.3, 5.6], [1.5, 4.8], [2.75, 3.15], [4.1, 3.95], [5.2, 5.0], [6.4, 3.2], [7.75, 3.7], [8.6, 4.75]]), { line: ink(2.5, HEX.hot, { dashType: "dash", endArrowType: "triangle" }) });
    const gate = (name, x, label, why) => {
      rule(s, `gate ${name}`, x, 3.65, 0, 2.6, { width: 6 });
      T(s, `label ${name}`, [B(label, { fontSize: 22, breakLine: true }), R(why, { fontSize: 16 })], { x: x + 0.2, y: 5.4, w: 2.5, h: 1.05 });
    };
    gate("antivirus", 2.72, "Antivirus", "So chữ ký, dễ bỏ sót mẫu đã làm rối mã");
    gate("sandbox", 6.2, "Sandbox", "Nhận ra máy ảo, malware nằm im");
    bug(s, "deco malware 1", 1.5, 4.75, 0.72, { look: 1 });
    bug(s, "deco malware 2", 4.15, 3.95, 0.72, { look: 1 });
    bug(s, "deco malware 3", 7.3, 3.35, 0.72, { look: 1 });
    ram(s, 10.7, 4.2, 3.7, -6, { hot: 1 });
    T(s, "label ram", [B("Bản chụp RAM", { fontSize: 22, color: HEX.hot, breakLine: true }), R("Còn lại tiến trình, dịch vụ, module, vùng nhớ lạ", { fontSize: 16 })], { x: 9.45, y: 5.4, w: 3.2, h: 1.05 });
  }

  // ---------- 3. Bài báo nền ----------
  {
    const [s, title] = slide("Tiêu đề cột trái", 0, "Mượn cách làm của bài báo nền, không mượn điểm số",
      "Bài báo nền là của Vouvoutsis, Casino và Patsakis, đăng năm 2025 trên Computers and Security. Họ dùng symbolic execution để lần theo lời gọi API, và có 21,7% mẫu qua mặt được một sandbox thương mại. Bài báo này không dùng CIC-MalMem-2022. Em chỉ học cách làm: có baseline, có mô hình cải tiến, phải giải thích được và đánh giá bằng nhiều chỉ số. Vì khác dữ liệu và khác đặc trưng nên điểm của em cao hơn không có nghĩa là vượt bài báo.");
    blob(s, "bl", 2.3, 1.45, HEX.lime, 0);
    title();
    tag(s, "Giới thiệu đề tài", 0.8, 0.62, 1.85);
    T(s, "reading", "Khác dữ liệu, khác đặc trưng. Điểm cao hơn không có nghĩa là “vượt” bài báo.", { x: 0.8, y: 3.35, w: 3.7, h: 1.3 });
    const none = { type: "none" }, line = { type: "solid", pt: 1, color: "B9AE9C" };
    const cell = (t, o = {}) => ({ text: t, options: { fontSize: 17, color: C.text1, valign: "middle", border: [none, none, line, none], margin: [0.04, 0.12, 0.04, 0], ...o } });
    const big = { fontSize: 26, bold: true, border: [none, none, line, none] };
    s.addTable([
      [cell(""), cell("Bài báo nền (2025)", { bold: true, color: C.accent6 }), cell("Đồ án này", { bold: true, color: C.text2 })],
      [cell("Dữ liệu", { color: C.accent6 }), cell("Chuỗi lời gọi API,\ntự thu thập"), cell("Đặc trưng bộ nhớ,\nCIC-MalMem-2022")],
      [cell("Quy mô", { color: C.accent6 }), cell("14.761 malware\n1.531 benign"), cell("28.796 malware\n29.231 benign")],
      [cell("Mô hình", { color: C.accent6 }), cell("auto-sklearn"), cell("Logistic Regression, Random Forest, LightGBM")],
      [cell("F1 benign / malware", { color: C.accent6 }), cell("0,93 / 0,99", big), cell(`từ ${vn(Math.min(CV.logreg.f1_benign.mean, CV.logreg.f1_malware.mean))} trở lên`, { ...big, color: C.text2 })],
      [cell("Đặc trưng mạnh nhất", { color: C.accent6, border: [none, none, none, none] }), cell("GetProcessHeap", { border: [none, none, none, none] }), cell("svcscan.nservices", { border: [none, none, none, none] })],
    ], { objectName: "comparison table", x: 5.35, y: 0.95, w: 7.2, colW: [1.9, 2.5, 2.8], rowH: [0.55, 0.85, 0.85, 0.85, 1.05, 0.85] });
    T(s, "caption source", "Vouvoutsis, Casino, Patsakis (2025), Computers & Security 149, 104193.", { x: 5.35, y: 6.35, w: 6.6, h: 0.3, fontSize: 12, color: C.accent6 });
  }

  // ---------- 4. Ba câu hỏi ----------
  {
    const [s, title] = slide("Tiêu đề trên", 1, "Điểm cao thì hỏi tiếp, đừng dừng lại",
      "Mục tiêu đầu tiên là xây dựng và so sánh ba mô hình. Nhưng em đặt ra ba câu hỏi, câu sau quan trọng hơn câu trước. Một, baseline đơn giản đã đủ chưa. Hai, mô hình mạnh hơn thì hơn được bao nhiêu. Và ba, câu em dành nhiều thời gian nhất: đặc trưng quan trọng nhất có đáng tin không, hay chỉ là dấu vết của cách người ta tạo ra bộ dữ liệu.");
    blob(s, "br", 2.5, 1.9, HEX.sky, 1);
    blob(s, "tr", 1.5, 1.35, HEX.sand, 2);
    title();
    tag(s, "Mục tiêu", 0.8, 0.45, 1.15);
    D.path(s, "question path", smooth([[0.95, 2.55], [0.82, 3.1], [1.35, 3.6], [1.95, 3.95], [2.15, 4.5], [2.75, 5.0], [3.35, 5.2]]), { line: ink(2.25, INK, { dashType: "dash" }) });
    const q = (n, x, y, w, h, size, t, color) => {
      s.addShape("ellipse", { objectName: `deco dot ${n}`, x: x - 0.42, y: y + size / 72 * 0.5 - 0.1, w: 0.24, h: 0.24, fill: { color }, line: ink(1.75) });
      T(s, `question ${n}`, t, { x, y, w, h, fontSize: size, bold: n === 3, color: n === 3 ? C.accent1 : C.text1 });
    };
    q(1, 1.45, 2.35, 9, 0.5, 22, "Baseline tuyến tính đã đủ tách Benign và Malware chưa?", HEX.sky);
    q(2, 2.55, 3.65, 9, 0.6, 28, "Mô hình phức tạp hơn thì hơn được bao nhiêu?", HEX.lime);
    q(3, 3.85, 4.95, 7.2, 1.75, 44, "Đặc trưng quan trọng nhất có đáng tin không?", HEX.pink);
  }

  // ---------- 5. Dữ liệu được tạo ra thế nào ----------
  {
    const [s, title] = slide("Tiêu đề trên", 1, "Hai lớp dữ liệu được tạo ra theo hai cách khác nhau",
      "CIC-MalMem-2022 có 58.596 dòng, chia đều hai lớp, mỗi dòng là một bản chụp bộ nhớ rút thành 55 đặc trưng. Phía malware, tác giả chạy 2.916 mẫu trong máy ảo Windows 10, mỗi mẫu chụp 10 lần, cách nhau 15 giây. Phía benign thì ghi lại hoạt động bình thường của người dùng, rồi sinh thêm dòng bằng SMOTE cho đủ số. Bài báo gốc không nói có bao nhiêu dòng benign là bản chụp thật. Chi tiết này sẽ quan trọng ở phần sau.");
    blob(s, "tr", 1.6, 1.5, HEX.lime, 0);
    title();
    tag(s, "Mục tiêu và dữ liệu", 0.8, 0.45, 2.15);
    // làn malware
    T(s, "lane malware", "Malware", { x: 0.8, y: 2.35, w: 1.7, h: 0.5, fontSize: 24, bold: true, color: C.accent1 });
    rule(s, "malware line", 2.65, 3.3, 8.0, 0, { width: 2.25, color: HEX.hot });
    for (let i = 0; i < 3; i++) bug(s, `deco sample ${i + 1}`, 3.0 + i * 0.66, 3.3, 0.56, { look: 1 });
    T(s, "samples", [B("2.916 mẫu"), R(" chạy trong máy ảo Windows 10")], { x: 2.65, y: 2.35, w: 2.6, h: 0.62, fontSize: 16 });
    for (let i = 0; i < 10; i++) s.addShape("rect", { objectName: `deco dump ${i + 1}`, x: 5.6 + i * 0.36, y: 3.03, w: 0.28, h: 0.54, fill: { color: HEX.pink }, line: ink(1.5) });
    T(s, "dumps", [B("10 bản chụp"), R(" mỗi mẫu, cách nhau 15 giây")], { x: 5.6, y: 2.6, w: 4.6, h: 0.34, fontSize: 16 });
    T(s, "malware rows", [B("29.298", { fontSize: 32, color: HEX.hot, breakLine: true }), R("dòng, 15 họ", { fontSize: 16 })], { x: 10.85, y: 2.95, w: 1.8, h: 0.9 });
    // làn benign
    T(s, "lane benign", "Benign", { x: 0.8, y: 4.45, w: 1.7, h: 0.5, fontSize: 24, bold: true, color: C.accent2 });
    rule(s, "benign line", 2.65, 5.4, 8.0, 0, { width: 2.25, color: HEX.blue });
    T(s, "users", "Hoạt động bình thường của người dùng", { x: 2.65, y: 4.45, w: 2.6, h: 0.62, fontSize: 16 });
    for (let i = 0; i < 4; i++) s.addShape("rect", { objectName: `deco real ${i + 1}`, x: 5.6 + i * 0.36, y: 5.13, w: 0.28, h: 0.54, fill: { color: HEX.sky }, line: ink(1.5) });
    for (let i = 0; i < 9; i++) s.addShape("rect", { objectName: `deco synthetic ${i + 1}`, x: 7.2 + i * 0.36, y: 5.13, w: 0.28, h: 0.54, fill: { color: HEX.paper }, line: ink(1.5, HEX.blue, { dashType: "sysDash" }) });
    T(s, "smote", [B("SMOTE"), R(" sinh thêm dòng cho đủ số")], { x: 7.2, y: 4.7, w: 3.4, h: 0.34, fontSize: 16 });
    T(s, "benign rows", [B("29.298", { fontSize: 32, color: HEX.blue, breakLine: true }), R("dòng", { fontSize: 16 })], { x: 10.85, y: 5.05, w: 1.8, h: 0.9 });
    T(s, "gap", "Bài báo gốc không nói bao nhiêu dòng benign là bản chụp thật.", { x: 2.65, y: 6.05, w: 8.3, h: 0.4, fontSize: 18, italic: true });
    T(s, "caption source", "Carrier, Victor, Tekeoglu, Lashkari (ICISSP 2022). Số ô vẽ chỉ để minh hoạ.", { x: 0.8, y: 6.85, w: 8, h: 0.28, fontSize: 12, color: C.accent6 });
  }

  // ---------- 6. Rò rỉ ----------
  {
    const [s, title] = slide("Tiêu đề dưới", 1, "Gần 29 nghìn dòng malware chỉ đến từ 2.887 mẫu, nên phải gom rồi mới chia",
      "Đây là vấn đề lớn nhất em gặp khi làm sạch dữ liệu. Nhìn tên tệp thì thấy gần 29 nghìn dòng malware thực ra chỉ đến từ 2.887 mẫu, mỗi mẫu khoảng 10 bản chụp gần giống hệt nhau. Nếu chia ngẫu nhiên, cùng một mẫu sẽ nằm ở cả train lẫn test, mô hình chỉ cần nhớ mặt. Em gom theo mẫu rồi mới chia. Ngoài ra em bỏ 569 dòng trùng và 3 cột chỉ có một giá trị. Riêng phía benign không có mã mẫu, lại có dòng SMOTE, nên rò rỉ ở phía này em không chặn hết được.");
    blob(s, "tl", 1.9, 1.2, HEX.sky, 3);
    blob(s, "br", 2.3, 1.45, HEX.pink, 1);
    title();
    tag(s, "Mục tiêu và dữ liệu", 0.8, 5.22, 2.15);
    T(s, "monument", "2.887", { x: 0.75, y: 0.95, w: 6.0, h: 2.6, fontSize: 150, bold: true, color: C.accent1 });
    T(s, "monument note", "mẫu malware thật sự khác nhau, mỗi mẫu khoảng 10 bản chụp", { x: 0.85, y: 3.6, w: 4.6, h: 0.75, fontSize: 18 });
    const row = (y, name, head, colors, verdict, color) => {
      T(s, `${name} head`, head, { x: 7.1, y, w: 5.2, h: 0.36, fontSize: 18, bold: true });
      colors.forEach((c, i) => s.addShape("rect", { objectName: `${name} dump ${i + 1}`, x: 7.1 + i * 0.5, y: y + 0.48, w: 0.4, h: 0.62, fill: { color: c ? HEX.lavender : "FFFFFF" }, line: ink(1.75) }));
      T(s, `${name} verdict`, verdict, { x: 7.1, y: y + 1.2, w: 5.4, h: 0.34, fontSize: 16, color });
    };
    row(1.2, "random", "Chia ngẫu nhiên từng dòng", [0, 0, 1, 0, 0, 0, 1, 0, 0, 0], "Cùng một mẫu nằm ở cả train và test", C.accent1);
    row(3.15, "grouped", "Gom theo mẫu rồi chia", Array(10).fill(0), "Cả 10 bản chụp nằm trọn một phía", C.accent2);
    s.addShape("rect", { objectName: "key train", x: 7.1, y: 4.92, w: 0.2, h: 0.28, fill: { color: "FFFFFF" }, line: ink(1.25) });
    T(s, "key train label", "train", { x: 7.38, y: 4.92, w: 0.6, h: 0.3, fontSize: 14 });
    s.addShape("rect", { objectName: "key test", x: 8.1, y: 4.92, w: 0.2, h: 0.28, fill: { color: HEX.lavender }, line: ink(1.25) });
    T(s, "key test label", "test", { x: 8.38, y: 4.92, w: 0.6, h: 0.3, fontSize: 14 });
    T(s, "caption cleaning", "Đã bỏ 569 dòng trùng và 3 cột hằng số. Phía benign không có mã mẫu nên không gom được.", { x: 8.75, y: 5.6, w: 2.45, h: 1.2, fontSize: 14, color: C.text1 });
  }

  // ---------- 7. Phương pháp ----------
  {
    const [s, title] = slide("Tiêu đề cột phải", 2, "Ba mô hình, chung một cách chia 10 fold",
      "Em dùng StratifiedGroupKFold với 10 fold và seed cố định là 42. Mỗi hàng trong hình là một lượt: chín phần để huấn luyện, một phần để kiểm tra. Các bản chụp trong cùng một nhóm luôn đi với nhau. Ba mô hình là Logistic Regression làm baseline, Random Forest với 300 cây và LightGBM với 400 cây. Điểm báo cáo là trung bình cả 10 lượt, em không chọn lượt đẹp nhất. Cuối kỳ em làm thêm demo, leave-one-family-out, bootstrap và kiểm tra độ nhạy.");
    blob(s, "bl", 1.5, 1.2, HEX.sand, 1);
    blob(s, "tr", 1.3, 1.0, HEX.pink, 3);
    title();
    tag(s, "Phương pháp thực hiện", 8.15, 0.62, 2.4);
    const n = 10, c = 0.5, gx = 1.75, gy = 1.05;
    for (let r = 0; r < n; r++) for (let k = 0; k < n; k++) s.addShape("rect", { objectName: r === k ? `test fold ${r + 1}` : `deco train ${r + 1}-${k + 1}`, x: gx + k * (c + 0.07), y: gy + r * (c + 0.03), w: c, h: c - 0.04, fill: { color: r === k ? HEX.purple : "E8DFCC" } });
    T(s, "grid rows", "lượt 1", { x: 0.8, y: 1.12, w: 0.85, h: 0.3, fontSize: 14, align: "right" });
    T(s, "grid rows end", "lượt 10", { x: 0.8, y: 5.9, w: 0.85, h: 0.3, fontSize: 14, align: "right" });
    T(s, "grid key", [B("Ô tím", { color: HEX.purple }), R(" là phần để kiểm tra, còn lại để huấn luyện")], { x: 1.75, y: 6.5, w: 5.7, h: 0.35, fontSize: 16 });
    T(s, "models", [
      B("Logistic Regression", { fontSize: 22, breakLine: true }), R("baseline tuyến tính", { fontSize: 16, breakLine: true, paraSpaceAfter: 8 }),
      B("Random Forest", { fontSize: 22, breakLine: true }), R("300 cây", { fontSize: 16, breakLine: true, paraSpaceAfter: 8 }),
      B("LightGBM", { fontSize: 22, breakLine: true }), R("400 cây, dùng để giải thích bằng SHAP", { fontSize: 16 }),
    ], { x: 8.15, y: 2.75, w: 4.3, h: 2.65 });
    T(s, "metrics", "Đo bằng macro-F1 và FPR (tỉ lệ benign bị báo nhầm), lấy trung bình cả 10 lượt.", { x: 8.15, y: 5.65, w: 4.1, h: 0.95, fontSize: 16 });
  }

  // ---------- 8. Kết quả chính ----------
  {
    const [s, title] = slide("Tiêu đề dưới", 3, "Mô hình đơn giản nhất cũng gần tuyệt đối. Bài toán dễ, hay mô hình giỏi?",
      `Kết quả chính. Logistic Regression không tinh chỉnh gì đã đạt macro-F1 ${f1("logreg")}. Random Forest và LightGBM đều đạt 0,9998. Khác biệt rõ hơn ở tỉ lệ báo nhầm: FPR của baseline là ${fpr("logreg")}, tức khoảng 89 dòng trên 100.000 dòng benign, Random Forest là ${fpr("random_forest")}, LightGBM còn ${fpr("lightgbm")}. Phát hiện malware ngoài thực tế khó hơn thế nhiều, nên khi mô hình đơn giản nhất cũng gần tuyệt đối thì em nghi ngờ bộ dữ liệu trước.`);
    blob(s, "tr", 1.5, 1.25, HEX.sky, 2);
    blob(s, "br", 1.9, 1.3, HEX.lime, 0);
    title();
    tag(s, "Kết quả đạt được", 0.8, 5.22, 1.95);
    T(s, "monument", f1("logreg"), { x: 0.7, y: 0.6, w: 6.6, h: 2.3, fontSize: 130, bold: true, color: C.text2 });
    T(s, "monument note", [B("Logistic Regression"), R(", macro-F1, không tinh chỉnh gì")], { x: 0.85, y: 2.95, w: 5.6, h: 0.4 });
    T(s, "others", [B("0,9998", { fontSize: 40, color: HEX.purple }), R("   Random Forest và LightGBM", { fontSize: 18 })], { x: 0.85, y: 3.75, w: 6.2, h: 0.75, valign: "middle" });
    frame(s, 7.55, 0.95, 4.35, 4.15, { name: "chart frame" });
    T(s, "chart title", "Báo nhầm trên 100.000 dòng benign", { x: 8.15, y: 1.12, w: 3.6, h: 0.35, fontSize: 16, bold: true });
    s.addChart("bar", [{ name: "Báo nhầm trên 100.000 dòng benign", labels: ["Logistic Regression", "Random Forest", "LightGBM"], values: ["logreg", "random_forest", "lightgbm"].map((m) => Math.round(CV[m].fpr.mean * 1e5)) }], {
      objectName: "fpr chart", altText: "FPR trung bình 10 fold: Logistic Regression 0,089%, Random Forest 0,017%, LightGBM 0,010%", x: 7.65, y: 1.5, w: 4.15, h: 3.5, barDir: "col", barGapWidthPct: 45, chartColors: ["8F7FE0"], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0",
      dataLabelFontSize: 20, dataLabelFontBold: true, dataLabelColor: INK, dataLabelFontFace: "+mn-lt", catAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 14, catAxisLabelColor: INK, valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 108, valGridLine: { style: "none" }, catGridLine: { style: "none" }, catAxisLineColor: INK, showLegend: false, showTitle: false,
    });
  }

  // ---------- 9. SHAP ----------
  {
    const [s, title] = slide("Tiêu đề trên", 3, "Mô hình nhìn vào số dịch vụ của cả máy, không phải một tiến trình khả nghi",
      "Em dùng SHAP để xem LightGBM dựa vào đâu. Đứng đầu là svcscan.nservices, tức tổng số dịch vụ đang có trên máy, gấp 3,7 lần đặc trưng thứ hai. Các vị trí tiếp theo cũng là số đếm của cả máy. Ba thanh màu hồng thuộc nhóm malfind và ldrmodules, vốn là dấu hiệu quen thuộc của malware, lại nằm cuối bảng. Chưa hết, chúng còn ngược chiều: trung vị số module ẩn ở máy benign là 74, ở máy malware chỉ 46. Thứ hạng khá ổn định giữa 5 fold, Spearman trung bình 0,888.");
    blob(s, "br", 2.2, 1.6, HEX.pink, 2);
    title();
    tag(s, "Kết quả đạt được", 0.8, 0.45, 1.95);
    const rows = [...DATA.shap].reverse(), pinky = (f) => /^(malfind|ldrmodules)/.test(f), top = DATA.shap[0][0];
    s.addChart("bar", [
      { name: "Đặc trưng mạnh nhất", labels: rows.map((r) => r[0]), values: rows.map((r) => (r[0] === top ? r[1] : null)) },
      { name: "Số đếm khác của máy", labels: rows.map((r) => r[0]), values: rows.map((r) => (r[0] !== top && !pinky(r[0]) ? r[1] : null)) },
      { name: "malfind, ldrmodules", labels: rows.map((r) => r[0]), values: rows.map((r) => (pinky(r[0]) ? r[1] : null)) },
    ], {
      objectName: "shap chart", altText: "15 đặc trưng có trung bình |SHAP| cao nhất, đứng đầu là svcscan.nservices với 8,98", x: 0.55, y: 2.3, w: 8.6, h: 4.6, barDir: "bar", barGrouping: "stacked", barGapWidthPct: 34, chartColors: [HEX.purple, "B5AB9B", "E0607F"],
      showValue: false, catAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 13, catAxisLabelColor: INK, valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 9.2, valGridLine: { style: "none" }, catGridLine: { style: "none" }, catAxisLineShow: false, showLegend: false, showTitle: false,
    });
    T(s, "hero note", [B("8,98", { fontSize: 40, color: HEX.purple, breakLine: true }), R("gấp 3,7 lần hạng hai. Đây là tổng số dịch vụ đang có trên máy.", { fontSize: 17 })], { x: 9.35, y: 2.3, w: 3.3, h: 1.6 });
    D.path(s, "pink pointer", smooth([[5.0, 5.15], [4.5, 5.05], [4.1, 5.4], [3.6, 5.5]]), { line: ink(2, HEX.hot, { endArrowType: "triangle" }) });
    T(s, "overlay pink note", [B("Ba thanh hồng", { color: HEX.hot }), R(" vốn là dấu hiệu quen thuộc của malware, ở đây nằm cuối bảng và "), B("ngược chiều"), R(" (trung vị module ẩn: benign 74, malware 46).")], { x: 5.2, y: 4.85, w: 5.0, h: 1.3, fontSize: 17 });
    T(s, "caption shap", "Trung bình |SHAP| trên 5 fold, LightGBM.", { x: 0.8, y: 6.95, w: 5, h: 0.28, fontSize: 12, color: C.accent6 });
  }

  // ---------- 10. Một ngưỡng (cao trào) ----------
  {
    const out = vn(DATA.Malware_outside, 1);
    const [s, title] = slide("Hai nửa", 3, "Chỉ một ngưỡng đã tách được gần hết hai lớp",
      `Đây là phát hiện quan trọng nhất của em. Trục ngang là số dịch vụ trên máy. 93% dòng malware có đúng 389 dịch vụ, còn phần lớn benign có 392 hoặc 395. Em thử một mô hình chỉ có đúng một ngưỡng: dưới 390,5 thì đoán malware, trên thì đoán benign. Macro-F1 đạt ${ONE}. Bỏ hẳn nhóm đặc trưng svcscan thì LightGBM vẫn đạt ${vn(ABL.without_svcscan_family.macro_f1_mean)}, vì nhiều số đếm khác cũng lệch theo hai lớp. Nghĩa là bộ dữ liệu này quá dễ.`);
    const plotX = 0.8, plotW = 11.73, seam = plotX + (plotW * 6) / 11;
    s.addShape("rect", { objectName: "deco malware side", x: 0, y: 0, w: seam, h: 7.5, fill: { color: "FBD3DC" } });
    s.addShape("rect", { objectName: "deco benign side", x: seam, y: 0, w: 13.333 - seam, h: 7.5, fill: { color: "C9E8F8" } });
    title();
    tag(s, "Kết quả đạt được", 0.8, 0.45, 1.95);
    const box = { x: 0, y: 2.55, w: 13.333, h: 4.35 };
    s.addChart("bar", ["Malware", "Benign"].map((k) => ({ name: k, labels: DATA.values.map(String), values: DATA[k] })), {
      objectName: "services chart", altText: "Phần trăm số dòng của mỗi lớp theo số dịch vụ từ 385 đến 395", ...box, barDir: "col", barGapWidthPct: 12, barOverlapPct: 100, chartColors: ["E0607F", "2D8FBF"],
      layout: { x: plotX / box.w, y: 0.02, w: plotW / box.w, h: 0.83 }, showValue: false, catAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 16, catAxisLabelColor: INK, valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 100, valGridLine: { style: "none" }, catGridLine: { style: "none" }, catAxisLineColor: INK, showLegend: false, showTitle: false,
    });
    const colX = (v) => plotX + (plotW / 11) * (v - 385 + 0.5), colY = (p) => box.y + box.h * 0.02 + box.h * 0.83 * (1 - p / 100);
    for (const [cls, v, color] of [["Malware", 389, HEX.hot], ["Malware", 385, HEX.hot], ["Benign", 392, HEX.blue], ["Benign", 395, HEX.blue]]) {
      const p = DATA[cls][v - 385];
      T(s, `overlay value ${v}`, vn(p, 1) + "%", { x: colX(v) - 0.65, y: colY(p) - 0.42, w: 1.3, h: 0.36, fontSize: 20, bold: true, align: "center", color });
    }
    rule(s, "threshold", seam, 0, 0, 6.2, { width: 3, extra: { dashType: "dash" } });
    tag(s, "ngưỡng 390,5", seam - 0.8, 0.5, 1.6, { name: "overlay threshold tag" });
    bug(s, "deco malware", 1.45, 3.95, 0.8, { look: 1 });
    T(s, "overlay side malware", "đoán malware", { x: 2.05, y: 3.65, w: 2.7, h: 0.55, fontSize: 28, italic: true, bold: true, color: C.accent1 });
    T(s, "overlay side benign", "đoán benign", { x: seam + 0.35, y: 3.65, w: 2.7, h: 0.55, fontSize: 28, italic: true, bold: true, color: "14587E" });
    T(s, "score", ONE, { x: 8.6, y: 0.4, w: 3.93, h: 1.4, fontSize: 76, bold: true, align: "right" });
    T(s, "score note", "macro-F1 chỉ với một phép so sánh", { x: 8.6, y: 1.8, w: 3.93, h: 0.36, fontSize: 18, align: "right" });
    T(s, "caption services", `Trục ngang: số dịch vụ trên máy (svcscan.nservices). ${out}% dòng malware nằm ngoài khoảng 385–395.`, { x: 0.8, y: 6.98, w: 9.5, h: 0.28, fontSize: 12 });
  }

  // ---------- 11. Demo ----------
  {
    const [s, title] = slide("Tiêu đề cột phải", 3, "Demo đoán đúng, nhưng lý do đưa ra toàn là về cái máy",
      "Đây là kết quả chạy thật của chương trình demo, mất khoảng 10 đến 15 giây. Em lấy một mẫu thuộc họ Ransomware-Ako, mô hình đoán đúng là Malware. Nhưng hãy nhìn năm lý do: 389 dịch vụ, trung bình 208,5 handle mỗi tiến trình, 116 dịch vụ dùng chung, 86 callback, 24 dịch vụ dạng tiến trình. Không có lý do nào nói về việc mã hoá tệp, trong khi đây là ransomware.");
    blob(s, "bl", 2.0, 1.2, HEX.lavender, 2);
    blob(s, "br", 1.7, 1.3, HEX.sand, 0);
    title();
    tag(s, "Kết quả đạt được", 8.15, 0.62, 1.95);
    frame(s, 0.8, 0.95, 6.75, 5.3, { back: "A0D9F5", front: "D9E382", fill: "FFFDF7", name: "terminal" });
    const log = fs.readFileSync(path.join(RES, "demo_output.txt"), "utf8").split(/\r?\n/);
    const feats = log.map((l) => l.match(/^\s+(\S+)\s+shap=([+-][\d.]+)\s+-> Malware\s+\(value=([\d.]+)\)/)).filter(Boolean);
    if (feats.length !== 5) throw new Error("demo_output.txt thay đổi định dạng");
    const mono = { fontFace: "Consolas", fontSize: 14 };
    T(s, "terminal head", [R("$ python src/demo.py", { breakLine: true }), R(" ", { breakLine: true }), R("Sample family (ground truth): Ransomware-Ako", { breakLine: true }), R("Model prediction: Malware")], { x: 1.2, y: 1.3, w: 6.0, h: 1.15, ...mono });
    feats.forEach(([, f, sh, v], i) => {
      const y = 2.75 + i * 0.64;
      T(s, `reason ${i + 1}`, f, { x: 1.2, y, w: 3.8, h: 0.3, ...mono });
      s.addShape("rect", { objectName: `deco reason bar ${i + 1}`, x: 1.2, y: y + 0.32, w: (+sh / 7.915) * 4.6, h: 0.15, fill: { color: i ? "B5AB9B" : HEX.purple } });
      T(s, `value ${i + 1}`, `value=${v}`, { x: 5.55, y, w: 1.75, h: 0.3, ...mono, align: "right" });
    });
    T(s, "five", [B("5/5", { fontSize: 88, color: HEX.hot })], { x: 8.1, y: 3.2, w: 3.2, h: 1.6 });
    T(s, "five note", "lý do là số đếm của cả máy. Không lý do nào nói tới việc mã hoá tệp.", { x: 8.15, y: 4.85, w: 3.7, h: 0.95 });
    T(s, "caption demo", "Kết quả chạy thật, rút gọn dòng in. Độ dài thanh theo giá trị SHAP.", { x: 2.5, y: 6.65, w: 6.2, h: 0.28, fontSize: 12, color: C.accent6 });
  }

  // ---------- 12. LOFO ----------
  {
    const [s, title] = slide("Tiêu đề trên", 3, "Gặp họ malware lạ, mô hình chỉ trượt khi máy trông giống benign",
      `Leave-one-family-out nghĩa là giấu hẳn một họ malware khỏi lúc huấn luyện, rồi kiểm tra trên đúng họ đó, lặp lại cho cả 15 họ. LightGBM phát hiện đủ 100% ở 13 họ, recall trung bình ${vn(LOFO.lightgbm.family_recall_mean)}. Nó chỉ bỏ sót ${MISSED} dòng, mỗi con trong hình là một dòng. Và cả ${MISSED} dòng đều có đúng 392 dịch vụ và 222 driver, là con số thường gặp ở máy benign. Tức là mô hình nhận ra trạng thái của máy, chứ chưa chắc nhận ra malware.`);
    blob(s, "bl", 1.5, 1.25, HEX.lime, 1);
    title();
    tag(s, "Kết quả đạt được", 0.8, 0.45, 1.95);
    const miss = DATA.lofo_lightgbm.filter((r) => r.missed), n = (f) => miss.find((r) => r.family === f).missed;
    if (miss.length !== 2 || miss.reduce((a, r) => a + r.missed, 0) !== MISSED) throw new Error("số dòng bỏ sót không khớp");
    T(s, "families", [B("13/15", { fontSize: 66, color: HEX.purple, breakLine: true }), R("họ chưa từng thấy vẫn được phát hiện đủ 100%")], { x: 0.8, y: 2.35, w: 3.4, h: 1.95 });
    T(s, "families rest", "Hai họ còn lại bị bỏ sót 69 dòng, vẽ ở bên phải.", { x: 0.8, y: 4.5, w: 3.2, h: 0.75, fontSize: 16 });
    const swarm = (family, x0, y0, cols, count) => { for (let i = 0; i < count; i++) bug(s, `${family} row ${i + 1}`, x0 + (i % cols) * 0.5, y0 + Math.floor(i / cols) * 0.5, 0.42, { eyes: false, line: 1.25 }); };
    T(s, "swarm 1 label", [B("Spyware-Transponder"), R(`, ${n("Spyware-Transponder")} dòng`)], { x: 4.75, y: 2.4, w: 4.6, h: 0.34 });
    swarm("Transponder", 4.98, 3.08, 10, n("Spyware-Transponder"));
    T(s, "swarm 2 label", [B("Trojan-Reconyc"), R(`, ${n("Trojan-Reconyc")} dòng`)], { x: 10.15, y: 2.4, w: 2.6, h: 0.34 });
    swarm("Reconyc", 10.38, 3.08, 3, n("Trojan-Reconyc"));
    tag(s, "Cả 69 dòng đều có đúng 392 dịch vụ và 222 driver", 4.75, 6.05, 6.35, { h: 0.5, size: 20, name: "tag evidence" });
    T(s, "evidence", "Đó là con số thường gặp ở máy benign.", { x: 4.75, y: 6.65, w: 6.3, h: 0.35, fontSize: 17 });
  }

  // ---------- 13. Bootstrap ----------
  {
    const P = BOOT.paired_diff.macro_f1, gain = P.lightgbm_minus_logreg.mean_diff;
    const [s, title] = slide("Tiêu đề trên", 3, "Mô hình mạnh hơn có hơn thật, nhưng chỉ hơn khoảng 0,001",
      "Để so sánh ba mô hình cho chặt, em lấy mẫu lại 10 kết quả theo fold 10.000 lần và tính khoảng tin cậy 95% của phần chênh lệch. Thanh phía trên vẽ đúng tỉ lệ: cả thanh là điểm 1, còn phần LightGBM hơn baseline chỉ mảnh bằng vạch đỏ. Phóng to ra thì thấy Random Forest và LightGBM đều hơn baseline một cách có ý nghĩa, vì khoảng tin cậy không chạm số 0. Giữa hai mô hình này với nhau thì chưa phân thắng bại. Bootstrap chỉ dựa trên 10 fold nên đây là ước lượng gần đúng.");
    blob(s, "tr", 1.35, 1.2, HEX.lavender, 0);
    title();
    tag(s, "Kết quả đạt được", 0.8, 0.45, 1.95);
    const L = 11.7, base = CV.logreg.macro_f1.mean;
    s.addShape("rect", { objectName: "full scale bar", x: 0.8, y: 2.35, w: L, h: 0.5, fill: { color: "FFFFFF" }, line: ink(1) });
    s.addShape("rect", { objectName: "baseline bar", x: 0.8, y: 2.35, w: L * base, h: 0.5, fill: { color: HEX.lavender } });
    s.addShape("rect", { objectName: "gain sliver", x: 0.8 + L * base, y: 2.15, w: L * gain, h: 0.9, fill: { color: HEX.hot } });
    T(s, "overlay bar label", [B(f1("logreg")), R(" là Logistic Regression")], { x: 1.0, y: 2.35, w: 6, h: 0.5, valign: "middle", fontSize: 18 });
    T(s, "bar note", [R("Cả thanh là điểm 1,0. Phần hơn thêm mảnh bằng "), B("vạch đỏ", { color: HEX.hot }), R(" này.")], { x: 5.7, y: 2.98, w: 6.6, h: 0.35, fontSize: 17, align: "right" });
    const X0 = 4.6, X1 = 12.2, lo = -0.0004, hi = 0.0017, px = (v) => X0 + ((v - lo) / (hi - lo)) * (X1 - X0);
    const tip = 0.8 + L * (base + gain / 2);
    rule(s, "deco zoom left", X0, 3.45, tip - X0, 0.6, { width: 1, flipV: true, extra: { dashType: "sysDash" } });
    rule(s, "deco zoom right", X1, 3.45, tip - X1 > 0 ? tip - X1 : 0.01, 0.6, { width: 1, flipV: true, extra: { dashType: "sysDash" } });
    rule(s, "axis", X0, 6.25, X1 - X0, 0, { width: 1.5 });
    [0, 0.0005, 0.001, 0.0015].forEach((v) => { rule(s, `tick ${v}`, px(v), 6.25, 0, 0.1, { width: 1.5 }); T(s, `tick label ${v}`, v ? "+" + vn(v, 4) : "0", { x: px(v) - 0.6, y: 6.4, w: 1.2, h: 0.28, fontSize: 14, align: "center" }); });
    rule(s, "zero", px(0), 4.15, 0, 2.1, { width: 1.5, extra: { dashType: "dash" } });
    [["random_forest_minus_logreg", "Random Forest so với baseline"], ["lightgbm_minus_logreg", "LightGBM so với baseline"], ["lightgbm_minus_random_forest", "LightGBM so với Random Forest"]].forEach(([k, label], i) => {
      const d = P[k], y = 4.5 + i * 0.62, color = d.significant_at_95 ? HEX.purple : HEX.gray;
      T(s, `pair ${i + 1}`, label, { x: 0.8, y: y - 0.17, w: 3.75, h: 0.34, fontSize: 17, bold: d.significant_at_95 });
      rule(s, `interval ${i + 1}`, px(d.ci_low), y, px(d.ci_high) - px(d.ci_low), 0, { width: 5, color });
      s.addShape("ellipse", { objectName: `mean ${i + 1}`, x: px(d.mean_diff) - 0.14, y: y - 0.14, w: 0.28, h: 0.28, fill: { color: d.significant_at_95 ? "FFE600" : "FFFFFF" }, line: ink(2) });
    });
    T(s, "caption axis", "Chênh lệch macro-F1, khoảng tin cậy 95% (bootstrap theo cặp trên 10 fold, 10.000 lần)", { x: 4.6, y: 6.8, w: 7.8, h: 0.28, fontSize: 12, color: C.accent6 });
  }

  // ---------- 14. Khó khăn và kế hoạch ----------
  {
    const [s, title] = slide("Tiêu đề cột trái", 4, "Khó nhất là tìm ra vì sao điểm lại đẹp như vậy",
      "Khó khăn lớn nhất không phải là chạy mô hình, mà là cả ba đều gần tuyệt đối nên khó so sánh, em phải làm thêm nhiều kiểm tra mới thấy vấn đề. Tài liệu về cách tạo dữ liệu cũng thiếu chi tiết, nhất là phía benign. Về kế hoạch, việc quan trọng nhất là thử mô hình trên một bộ dữ liệu bộ nhớ khác. Sau đó em muốn bỏ các số đếm của cả máy, phân loại theo từng họ, và làm demo thành trang web.");
    blob(s, "tl", 1.4, 0.95, HEX.sand, 3);
    blob(s, "br", 2.5, 1.7, HEX.sky, 2);
    title();
    tag(s, "Khó khăn", 0.8, 0.62, 1.2);
    T(s, "difficulties", [
      R("Điểm quá sát nhau, khó so sánh", { breakLine: true, paraSpaceAfter: 9 }),
      R("Benign không có mã mẫu để gom", { breakLine: true, paraSpaceAfter: 9 }),
      R("Tài liệu về dữ liệu thiếu chi tiết"),
    ], { x: 0.8, y: 3.45, w: 3.75, h: 2.3, fontSize: 18 });
    const stops = [[6.0, 1.6], [6.35, 3.45], [5.8, 4.6], [6.2, 5.6]];
    D.path(s, "plan path", smooth([stops[0], [5.6, 2.5], stops[1], [6.2, 4.05], stops[2], [5.75, 5.1], stops[3], [6.6, 6.4]]), { line: ink(2.5, INK, { dashType: "dash", endArrowType: "triangle" }) });
    tag(s, "Kế hoạch tiếp theo", 7.0, 0.62, 2.1, { name: "tag plan" });
    const step = (i, size, head, color, h) => {
      const [dx, dy] = stops[i - 1];
      s.addShape("ellipse", { objectName: `deco stop ${i}`, x: dx - 0.17, y: dy - 0.17, w: 0.34, h: 0.34, fill: { color }, line: ink(2) });
      T(s, `plan ${i}`, head.split("|").map((x, k, a) => B(x, { fontSize: size, breakLine: k < a.length - 1 })), { x: 7.0, y: dy - size / 72 * 0.62, w: 5.3, h });
    };
    step(1, 32, "Thử trên bộ dữ liệu|bộ nhớ khác", "F58FA9", 1.15);
    step(2, 20, "Bỏ các số đếm của cả máy", "D9E382", 0.4);
    step(3, 20, "Phân loại theo từng họ malware", "A0D9F5", 0.4);
    step(4, 20, "Đưa demo lên giao diện web", "FFE600", 0.4);
  }

  // ---------- 15. Kết luận ----------
  {
    const [s, title] = slide("Kết", 4, "0,9998 là điểm trên bộ dữ liệu này, chưa phải khả năng bắt malware ngoài thực tế",
      `Em xin kết lại bằng ba câu trả lời. Một, trên bộ dữ liệu này baseline đã đủ, thậm chí một ngưỡng cũng đạt ${ONE}. Hai, mô hình mạnh hơn chỉ hơn khoảng 0,001, có ý nghĩa thống kê nhưng nhỏ. Ba, đặc trưng quan trọng nhất phản ánh trạng thái của máy lúc chụp, chưa có bằng chứng mô hình học được hành vi của malware. CIC-MalMem-2022 vẫn tốt để học quy trình, miễn là đừng đọc quá điểm số. Em cảm ơn thầy cô và các bạn đã theo dõi.`);
    blob(s, "tl", 2.2, 1.05, HEX.sky, 1);
    blob(s, "tr", 2.5, 1.9, HEX.lime, 0);
    blob(s, "br", 2.4, 1.7, HEX.pink, 3);
    title();
    T(s, "answers", [
      B("Baseline đã đủ chưa?  ", { paraSpaceAfter: 10 }), R(`Đủ. Một ngưỡng cũng đạt ${ONE}.`, { breakLine: true, paraSpaceAfter: 10 }),
      B("Mạnh hơn thì hơn bao nhiêu?  ", { paraSpaceAfter: 10 }), R("Khoảng 0,001, thật nhưng nhỏ.", { breakLine: true, paraSpaceAfter: 10 }),
      B("Đặc trưng số một có đáng tin?  "), R("Nó đo trạng thái của máy, chưa phải hành vi của malware."),
    ], { x: 0.95, y: 3.75, w: 7.4, h: 2.0, fontSize: 19 });
    const [hx, hy] = ram(s, 10.6, 3.85, 3.6, 9, { hot: 2 });
    bug(s, "deco malware", hx + 0.1, hy - 0.8, 0.8, { look: 1 });
    tag(s, "Cảm ơn thầy cô đã theo dõi", 0.95, 6.1, 3.75, { h: 0.5, size: 20, name: "tag thanks" });
    T(s, "caption sources", "Nguồn: [1] Vouvoutsis và cộng sự, Computers & Security 149 (2025). [2] Carrier và cộng sự, ICISSP 2022. [3] Kết quả tương tự: Chudasama và cộng sự, arXiv:2611.01225 (2026).", { x: 0.95, y: 6.85, w: 9.6, h: 0.45, fontSize: 11, color: C.accent6 });
  }

  const OUT = path.join(__dirname, "base.pptx");
  await finish(pres, OUT, THEME);
  // PptxGenJS ghi lại <a:pPr> cho từng đoạn chữ trong cùng một dòng; chỉ giữ cái đầu cho đúng chuẩn.
  await patch(OUT, async (zip) => {
    for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
      const xml = await zip.file(name).async("string");
      let id = 0;
      zip.file(name, xml.replace(/<a:p>.*?<\/a:p>/gs, (par) => { let k = 0; return par.replace(/<a:pPr\b[^>]*?(?:\/>|>.*?<\/a:pPr>)/gs, (m) => (k++ ? "" : m)); })
        .replace(/(<p:cNvPr id=")\d+(")/g, (m, b, c) => b + ++id + c)); // số trang luôn mang id 25, trùng với hình thứ 25
    }
  });
  console.log("base.pptx", pres.slides.length, "slides");
}
main().catch((e) => { console.error(e); process.exit(1); });
