// Nét vẽ dùng chung: hình loang, đường mực, con malware, thanh RAM, nhãn vàng, khung lệch màu.
// Tất cả là hình native (freeform), sửa được trong PowerPoint/WPS.
const INK = "231D1A";

// Đường cong mượt đi qua các điểm (Catmull-Rom đổi sang Bezier bậc ba)
function smooth(pts, closed) {
  const n = pts.length, at = (i) => (closed ? pts[(i + n) % n] : pts[Math.max(0, Math.min(n - 1, i))]);
  const out = [{ x: pts[0][0], y: pts[0][1], moveTo: true }];
  for (let i = 0; i < (closed ? n : n - 1); i++) {
    const [p0, p1, p2, p3] = [at(i - 1), at(i), at(i + 1), at(i + 2)];
    out.push({
      x: p2[0], y: p2[1],
      curve: { type: "cubic", x1: p1[0] + (p2[0] - p0[0]) / 6, y1: p1[1] + (p2[1] - p0[1]) / 6, x2: p2[0] - (p3[0] - p1[0]) / 6, y2: p2[1] - (p3[1] - p1[1]) / 6 },
    });
  }
  return out;
}

// Đặt một đường vẽ theo tọa độ slide: tính khung bao rồi dời điểm về gốc khung
function path(s, name, points, opt = {}) {
  const xs = [], ys = [];
  points.forEach((p) => { if (p.close) return; xs.push(p.x); ys.push(p.y); if (p.curve) { xs.push(p.curve.x1, p.curve.x2); ys.push(p.curve.y1, p.curve.y2); } });
  const x = Math.min(...xs), y = Math.min(...ys), w = Math.max(0.01, Math.max(...xs) - x), h = Math.max(0.01, Math.max(...ys) - y);
  const local = points.map((p) => (p.close ? p : { ...p, x: p.x - x, y: p.y - y, ...(p.curve ? { curve: { ...p.curve, x1: p.curve.x1 - x, y1: p.curve.y1 - y, x2: p.curve.x2 - x, y2: p.curve.y2 - y } } : {}) }));
  const { text, textOpt, ...shape } = opt;
  const o = { objectName: name, x, y, w, h, points: local, ...shape };
  if (text) s.addText(text, { shape: "custGeom", margin: 0, align: "center", valign: "middle", ...o, ...textOpt });
  else s.addShape("custGeom", o);
}

const ink = (width = 2, color = INK, extra = {}) => ({ color, width, ...extra });

// Mảng loang ở góc, kèm hai nét mực chạy song song như mẫu Canva
const WAVES = [[1, 0.97, 0.78, 0.86, 0.66, 0.9, 1], [1, 0.9, 0.98, 0.7, 0.8, 0.82, 1], [1, 1.04, 0.8, 0.72, 0.92, 0.84, 1], [1, 0.84, 0.88, 1.02, 0.74, 0.93, 1]];
function blob(s, corner, w, h, color, wave = 0) {
  const right = corner.includes("r"), bottom = corner.includes("b");
  const put = ([x, y]) => [right ? 13.333 - x : x, bottom ? 7.5 - y : y];
  const edge = (k, shift) => WAVES[(wave + shift) % WAVES.length].map((m, i, a) => {
    const t = (i / (a.length - 1)) * (Math.PI / 2);
    return put([i === a.length - 1 ? 0 : w * k * m * Math.cos(t), i === 0 ? 0 : h * k * m * Math.sin(t)]);
  });
  const [cx, cy] = put([0, 0]);
  path(s, `deco blob ${corner}`, [...smooth(edge(1, 0)), { x: cx, y: cy }, { close: true }], { fill: { color } });
  path(s, `deco contour ${corner} 1`, smooth(edge(1.14, 0)), { line: ink(1.75) });
  path(s, `deco contour ${corner} 2`, smooth(edge(0.66, 1)), { line: ink(1.75) });
}

// Con malware: một giọt màu hồng có hai mắt
function bug(s, name, cx, cy, size, { look = 0, color = "F58FA9", line = 1.75, eyes = true } = {}) {
  const r = [1.02, 0.97, 1.05, 0.93, 1, 1.04, 0.95, 1.06, 0.96], pts = r.map((k, i) => {
    const a = (i / r.length) * 2 * Math.PI - 0.3;
    return [cx + (size / 2) * k * Math.cos(a), cy + (size / 2) * 0.86 * k * Math.sin(a)];
  });
  path(s, name, [...smooth(pts, true), { close: true }], { fill: { color }, line: ink(line) });
  if (!eyes) return;
  for (const side of [-1, 1]) {
    const e = size * 0.2, ex = cx + side * size * 0.17 + look * size * 0.05, ey = cy - size * 0.07;
    s.addShape("ellipse", { objectName: `${name} eye`, x: ex - e / 2, y: ey - e / 2, w: e, h: e, fill: { color: "FFFFFF" }, line: ink(line * 0.7) });
    s.addShape("ellipse", { objectName: `${name} pupil`, x: ex - e * 0.24 + look * e * 0.2, y: ey - e * 0.24, w: e * 0.48, h: e * 0.48, fill: { color: INK } });
  }
}

// Thanh RAM vẽ tay, xoay được quanh tâm
function ram(s, cx, cy, w, angle, { body = "C4B9FF", hot = 3, shadow = true } = {}) {
  const h = w * 0.3, rad = (angle * Math.PI) / 180;
  const part = (kind, name, x, y, pw, ph, o) => { // x, y: tâm của bộ phận, tính từ tâm thanh RAM
    const px = cx + x * Math.cos(rad) - y * Math.sin(rad), py = cy + x * Math.sin(rad) + y * Math.cos(rad);
    s.addShape(kind, { objectName: name, x: px - pw / 2, y: py - ph / 2, w: pw, h: ph, rotate: (angle + 360) % 360, ...o });
  };
  if (shadow) {
    part("roundRect", "deco ram lime", -w * 0.02, -h * 0.1, w, h, { rectRadius: h * 0.1, fill: { color: "D9E382" } });
    part("roundRect", "deco ram pink", w * 0.02, h * 0.1, w, h, { rectRadius: h * 0.1, fill: { color: "F7AFC0" } });
  }
  for (let i = 0; i < 18; i++) if (i !== 8) part("rect", "deco ram pin", -w * 0.44 + i * w * 0.0518, h * 0.56, w * 0.03, h * 0.2, { fill: { color: "F3C64B" }, line: ink(1) });
  part("roundRect", "ram stick", 0, 0, w, h, { rectRadius: h * 0.1, fill: { color: body }, line: ink(2.5) });
  for (let i = 0; i < 6; i++) part("rect", `deco ram chip ${i + 1}`, -w * 0.385 + i * w * 0.154, -h * 0.02, w * 0.115, h * 0.56, { fill: { color: i === hot ? "F58FA9" : "FFFFFF" }, line: ink(1.75) });
  const x = -w * 0.385 + hot * w * 0.154, y = -h * 0.02;
  return [cx + x * Math.cos(rad) - y * Math.sin(rad), cy + x * Math.sin(rad) + y * Math.cos(rad)];
}

// Nhãn vàng cắt tay: bốn cạnh hơi lệch
function tag(s, label, x, y, w, { h = 0.4, size = 14, name = "tag" } = {}) {
  path(s, name, [{ x, y: y + 0.03, moveTo: true }, { x: x + w - 0.05, y }, { x: x + w, y: y + h - 0.02 }, { x: x + 0.04, y: y + h }, { close: true }],
    { fill: { color: "FFE600" }, text: label, textOpt: { fontSize: size, bold: true, color: INK } });
}

// Khung tư liệu: hai mảng màu lệch phía sau, viền mực đậm
function frame(s, x, y, w, h, { back = "D9E382", front = "F7AFC0", fill = "FFFFFF", shape = "round2DiagRect", name = "frame" } = {}) {
  s.addShape(shape, { objectName: `deco ${name} back`, x: x - 0.14, y: y - 0.14, w, h, fill: { color: back } });
  s.addShape(shape, { objectName: `deco ${name} front`, x: x + 0.14, y: y + 0.14, w, h, fill: { color: front } });
  s.addShape(shape, { objectName: `deco ${name}`, x, y, w, h, fill: { color: fill }, line: ink(2.75) });
}

module.exports = { INK, smooth, path, ink, blob, bug, ram, tag, frame };
