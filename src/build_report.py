# -*- coding: utf-8 -*-
"""Build the final-term report (.docx) from the files in results/.

Metric values are read from results/*.json|csv instead of being typed in.
Page numbers, table of contents and figure/table lists are Word fields; they
are filled in by Word itself at the end (needs Word + pywin32). Without Word,
open the file, press Ctrl+A then F9."""
import csv
import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
RES = ROOT / "results"
FIG = RES / "figures" / "final"
OUT = ROOT / "BaoCao_CuoiKy_DT088_DinhNgocKimNgan.docx"


def word_is_wps():
    """True when "Word.Application" starts WPS Office instead of Microsoft Word."""
    try:
        import winreg

        clsid = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID")
        server = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32")
    except (ImportError, OSError):
        return False
    return "wps" in server.lower()


# WPS hands back the window the user is working in, so Quit() below would close their files.
# Stop before the finished report is overwritten by one with an empty table of contents.
if __name__ == "__main__" and word_is_wps() and "--no-toc" not in sys.argv:
    sys.exit("Word.Application trên máy này là WPS Office, không tự điền mục lục được.\n"
             "Chạy lại với --no-toc, rồi mở file, bấm Ctrl+A và F9 để điền mục lục.")

SCHOOL = "TRƯỜNG ĐẠI HỌC TÀI NGUYÊN VÀ MÔI TRƯỜNG TP. HỒ CHÍ MINH"
FACULTY = ""  # điền tên khoa nếu cần in trên trang bìa
FONT = "Times New Roman"
LEFT, CENTER = WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER
RIGHT, JUSTIFY = WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.JUSTIFY


# ------------------------------------------------------------------- số liệu
def load(name):
    return json.loads((RES / name).read_text(encoding="utf-8"))


CV, BOOT, LOFO = load("cv_summary.json"), load("bootstrap_ci.json"), load("lofo_summary.json")
ABL, SHAP, SENS = load("ablation.json"), load("shap_stability.json"), load("sensitivity_checks.json")
MODELS = [("logreg", "Logistic Regression"), ("random_forest", "Random Forest"), ("lightgbm", "LightGBM")]


def vn(x, d=4):
    return f"{x:.{d}f}".replace(".", ",").replace("-", "−")


def pct(x, d=3):
    return vn(x * 100, d) + "%"


def pm(mean, std, d=4):
    return f"{vn(mean, d)} ± {vn(std, d)}"


def ci(lo, hi, d=4, scale=1):
    return f"[{vn(lo * scale, d)}; {vn(hi * scale, d)}]"


# ------------------------------------------------------------ định dạng chung
doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.top_margin = sec.bottom_margin = Cm(2.5)
sec.left_margin, sec.right_margin = Cm(3), Cm(2)
sec.different_first_page_header_footer = True


def style_font(style, size, bold=None):
    style.font.name = FONT
    style.font.size = Pt(size)
    if bold is not None:
        style.font.bold = bold
    style.font.italic = False
    style.font.color.rgb = RGBColor(0, 0, 0)
    fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(a), FONT)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        fonts.attrib.pop(qn(a), None)


def style_par(style, align, before, after, spacing):
    f = style.paragraph_format
    f.alignment, f.space_before, f.space_after, f.line_spacing = align, Pt(before), Pt(after), spacing


S = doc.styles
style_font(S["Normal"], 13)
style_par(S["Normal"], JUSTIFY, 0, 6, 1.5)
for level, size, before in [(1, 15, 0), (2, 13.5, 10), (3, 13, 6)]:
    style_font(S[f"Heading {level}"], size, True)
    style_par(S[f"Heading {level}"], LEFT, before, 6, 1.3)
    S[f"Heading {level}"].paragraph_format.keep_with_next = True
style_font(S["Caption"], 12, False)
style_par(S["Caption"], CENTER, 4, 10, 1.0)
style_font(S["List Bullet"], 13)
style_par(S["List Bullet"], JUSTIFY, 0, 4, 1.5)
for name in ("toc 1", "toc 2", "table of figures"):
    st = S.add_style(name, 1, builtin=True)
    st.base_style = S["Normal"]
    style_font(st, 13, name == "toc 1")
    style_par(st, LEFT, 0, 2, 1.0)
    st.paragraph_format.tab_stops.add_tab_stop(Cm(16), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
S["toc 2"].paragraph_format.left_indent = Cm(0.8)
S["table of figures"].paragraph_format.right_indent = Cm(1)


def add_field(par, code, shown="1"):
    for kind, text in [("begin", None), ("instr", code), ("separate", None), ("text", shown), ("end", None)]:
        r = par.add_run()
        if kind == "instr":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = f" {text} "
            r._r.append(el)
        elif kind == "text":
            r.text = text
        else:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
            r._r.append(el)


def P(text="", align=None, size=None, bold=False, italic=False, before=None, after=None, indent=0.0):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    if before is not None:
        p.paragraph_format.space_before = Pt(before)
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    if indent:
        p.paragraph_format.first_line_indent = Cm(indent)
    add_rich(p, text, size, bold, italic)
    return p


def add_rich(p, text, size=None, bold=False, italic=False):
    """**đậm** inside text becomes a bold run."""
    for i, part in enumerate(text.split("**")):
        if part:
            r = p.add_run(part)
            r.bold = bold or i % 2 == 1
            r.italic = italic
            if size:
                r.font.size = Pt(size)


def body(*paragraphs):
    for t in paragraphs:
        P(t, indent=1.0)


def bullets(*items):
    for t in items:
        add_rich(doc.add_paragraph(style="List Bullet"), t)


def H1(text, new_page=True):
    h = doc.add_heading(text, 1)
    h.paragraph_format.page_break_before = new_page
    if not new_page:
        h.paragraph_format.space_before = Pt(18)


def H2(text):
    doc.add_heading(text, 2)


FIG_NO = {k: i + 1 for i, k in enumerate(["family", "models", "shap", "lofo", "bootstrap", "services"])}
TAB_NO = {k: i + 1 for i, k in enumerate([
    "abbr", "clean", "config", "cv", "ablation", "errors", "lofo", "boot", "direction", "lofo_full"])}
_made = []


def caption(kind, seq, key, numbers, text, keep=False):
    p = doc.add_paragraph(style="Caption")
    p.paragraph_format.keep_with_next = keep
    p.add_run(f"{kind} ")
    add_field(p, f"SEQ {seq} \\* ARABIC", str(numbers[key]))
    p.add_run(f". {text}")
    _made.append((seq, key))
    assert [k for s, k in _made if s == seq] == list(numbers)[: sum(s == seq for s, _ in _made)], key


def figure(key, text, width_cm):
    p = doc.add_paragraph()
    p.alignment = CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(str(FIG / f"{key}.png"), width=Cm(width_cm))
    caption("Hình", "Hinh", key, FIG_NO, text)


def table(key, text, header, rows, widths, size=11.5, left_cols=(0,), bold_rows=()):
    caption("Bảng", "Bang", key, TAB_NO, text, keep=True)
    t = doc.add_table(rows=0, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    for column, w in zip(t.columns, widths):
        column.width = Cm(w)
    for ri, row in enumerate([header, *rows]):
        tr = t.add_row()
        trPr = tr._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if ri == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        for ci_, value in enumerate(row):
            cell = tr.cells[ci_]
            cell.width = Cm(widths[ci_])
            p = cell.paragraphs[0]
            p.alignment = LEFT if ci_ in left_cols and ri else CENTER
            f = p.paragraph_format
            f.line_spacing, f.space_before, f.space_after = 1.0, Pt(2), Pt(2)
            f.keep_with_next = ri < len(rows) and len(rows) < 14
            add_rich(p, str(value), size, bold=ri == 0 or (ri - 1) in bold_rows)
            if ri == 0:
                shd = OxmlElement("w:shd")
                for a, v in (("val", "clear"), ("color", "auto"), ("fill", "E7E6E6")):
                    shd.set(qn(f"w:{a}"), v)
                cell._tc.get_or_add_tcPr().append(shd)
    P(after=4, size=6).paragraph_format.line_spacing = 0.7


def code(lines, size=9.5):
    for i, line in enumerate(lines):
        p = doc.add_paragraph()
        p.alignment = LEFT
        f = p.paragraph_format
        f.line_spacing, f.left_indent = 1.0, Cm(0.6)
        f.space_after = Pt(8 if i == len(lines) - 1 else 0)
        r = p.add_run(line or " ")
        r.font.size = Pt(size)
        fonts = r._r.get_or_add_rPr().get_or_add_rFonts()
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            fonts.set(qn(a), "Consolas")


footer = sec.footer.paragraphs[0]
footer.alignment = CENTER
add_field(footer, "PAGE")

# ================================================================== TRANG BÌA
P(SCHOOL, CENTER, bold=True, after=2)
if FACULTY:
    P(FACULTY, CENTER, bold=True, after=2)
P("", after=70)
P("BÁO CÁO CUỐI KỲ", CENTER, 18, True, after=6)
P("Môn học: DT088", CENTER, 14, after=44)
P("ĐỀ TÀI", CENTER, 14, True, after=6)
P("PHÂN TÍCH BỘ NHỚ MALWARE", CENTER, 20, True, after=2)
P("TRÊN BỘ DỮ LIỆU CIC-MALMEM-2022", CENTER, 20, True, after=70)
for label, value in [
    ("Sinh viên thực hiện", "Đinh Ngọc Kim Ngân"), ("MSSV", "1150080067"),
    ("Lớp", "11_THMT"), ("Giảng viên hướng dẫn", "ThS. Phạm Trọng Huynh"),
]:
    p = P(f"{label}:\t**{value}**", LEFT, 14, after=4)
    p.paragraph_format.left_indent = Cm(3)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(9))
P("Bài làm cá nhân", CENTER, 13, italic=True, before=16, after=88)
P("TP. Hồ Chí Minh, tháng 12 năm 2026", CENTER, 13)

# =============================================================== LỜI CAM ĐOAN
H1("LỜI CAM ĐOAN")
body("Em là Đinh Ngọc Kim Ngân, MSSV 1150080067, lớp 11_THMT. Em xin cam đoan đây là bài làm cá nhân, "
     "không phải bài làm theo nhóm. Các số liệu, bảng và hình trong báo cáo được lấy từ kết quả chạy mã nguồn "
     "nộp kèm, không chỉnh sửa và không chọn riêng lần chạy đẹp nhất. Những nội dung tham khảo từ công trình "
     "khác đều được ghi nguồn ở phần Tài liệu tham khảo. Em chịu trách nhiệm về nội dung của báo cáo này.")
P("TP. Hồ Chí Minh, tháng 12 năm 2026", RIGHT, before=16, after=2)
P("Sinh viên thực hiện", RIGHT, after=48)
P("Đinh Ngọc Kim Ngân", RIGHT, bold=True)

# ======================================================= MỤC LỤC VÀ DANH MỤC
UPDATE_HINT = "Nhấn Ctrl+A rồi F9 để cập nhật."


def plain_title(text, new_page=True):
    p = P(text, CENTER, 15, True, before=0 if new_page else 16, after=8)
    p.paragraph_format.page_break_before = new_page
    p.paragraph_format.keep_with_next = True


plain_title("MỤC LỤC")
add_field(doc.add_paragraph(), 'TOC \\o "1-2" \\h \\z', UPDATE_HINT)
plain_title("DANH MỤC HÌNH")
add_field(doc.add_paragraph(), 'TOC \\h \\z \\c "Hinh"', UPDATE_HINT)
plain_title("DANH MỤC BẢNG", new_page=False)
add_field(doc.add_paragraph(), 'TOC \\h \\z \\c "Bang"', UPDATE_HINT)
plain_title("TỪ VIẾT TẮT", new_page=False)
table("abbr", "Từ viết tắt dùng trong báo cáo", ["Viết tắt", "Ý nghĩa"], [
    ["CV", "Cross-validation, kiểm định chéo"],
    ["FPR", "False Positive Rate, tỉ lệ benign bị báo nhầm là malware"],
    ["KTC", "Khoảng tin cậy"],
    ["LOFO", "Leave-one-family-out, loại hẳn một họ malware khỏi tập huấn luyện"],
    ["SHAP", "SHapley Additive exPlanations, phương pháp giải thích mô hình"],
    ["SMOTE", "Synthetic Minority Over-sampling Technique, sinh thêm mẫu bằng nội suy"],
    ["VM", "Virtual machine, máy ảo"],
], [3, 13], left_cols=(0, 1))

# ========================================================= 1. GIỚI THIỆU
H1("1. GIỚI THIỆU ĐỀ TÀI")
H2("1.1. Bối cảnh")
body("Cách phát hiện malware phổ biến nhất là so chữ ký, nhưng cách này bỏ sót những mẫu đã bị làm rối mã hoặc "
     "chưa từng xuất hiện. Vì vậy người ta thường chạy thử tệp nghi ngờ trong sandbox rồi theo dõi hành vi. Sandbox "
     "cũng có điểm yếu: nhiều mẫu malware kiểm tra xem mình có đang ở trong máy ảo hay không, phát hiện các hàm API "
     "bị hook, hoặc trì hoãn việc chạy cho qua thời gian theo dõi. Khi đó báo cáo sandbox cho kết quả an toàn dù tệp "
     "vẫn gây hại trên máy thật.",
     "Một hướng khác là phân tích bộ nhớ (memory forensics). Thay vì theo dõi tệp lúc chạy, người phân tích chụp lại "
     "toàn bộ RAM của máy rồi dùng công cụ như Volatility để lấy ra danh sách tiến trình, module, handle, dịch vụ và "
     "các vùng nhớ khả nghi. Malware có thể xoá dấu vết trên đĩa, nhưng khi đang chạy thì vẫn phải nằm trong bộ nhớ. "
     "Bộ dữ liệu CIC-MalMem-2022 [2] được xây dựng theo hướng này: mỗi dòng là một bản chụp bộ nhớ đã được rút thành "
     "các đặc trưng số.")
H2("1.2. Bài báo nền")
body("Đồ án lấy bài báo “Beyond the sandbox: Leveraging symbolic execution for evasive malware classification” của "
     "Vouvoutsis, Casino và Patsakis [1] làm nền về phương pháp. Các tác giả dùng symbolic execution với công cụ Angr "
     "để duyệt các nhánh thực thi của chương trình mà không cần chạy thật trong máy ảo, nhờ đó malware khó nhận ra "
     "mình đang bị phân tích. Quy trình của bài báo gồm bốn bước:")
bullets("Thu thập malware từ abuse.ch và 1.531 tệp benign từ một máy cài Windows 10.",
        "Gom cụm bằng TLSH để bỏ các mẫu gần giống nhau, giảm từ 74.712 xuống 14.761 mẫu (giảm 80,3%).",
        "Chạy symbolic execution, giới hạn 600 giây mỗi mẫu, rồi trích chuỗi lời gọi API.",
        "Phân loại bằng auto-sklearn, đánh giá bằng kiểm định chéo 5 fold và 10 fold.")
body("Bài báo đạt F1 trung bình 0,93 cho lớp benign và 0,99 cho lớp malware, accuracy từ 0,984 đến 0,987. Khi đối "
     "chiếu với sandbox thương mại Triage, có 21,7% mẫu qua mặt được sandbox này. Giải thích bằng SHAP cho thấy "
     "GetProcessHeap là đặc trưng quan trọng nhất. Các tác giả cũng nêu rõ giới hạn: chưa xử lý được tệp .NET và DLL, "
     "số nhánh thực thi tăng theo cấp số nhân (path explosion), một số họ malware bị nhầm với nhau do đặc trưng chồng "
     "lấp, và chưa dùng thêm đặc trưng tĩnh.")
H2("1.3. Phần đồ án kế thừa")
body("Bài báo nền **không dùng** CIC-MalMem-2022. Dữ liệu của họ là chuỗi lời gọi API, còn dữ liệu của đồ án là đặc "
     "trưng bộ nhớ, nên hai bên không so sánh số liệu trực tiếp được. Đồ án chỉ kế thừa cách làm: có một baseline đơn "
     "giản trước khi dùng mô hình mạnh hơn, đánh giá bằng kiểm định chéo với nhiều chỉ số, và phải giải thích được mô "
     "hình dựa vào đâu để quyết định.")

# =========================================================== 2. MỤC TIÊU
H1("2. MỤC TIÊU VÀ CÂU HỎI NGHIÊN CỨU", new_page=False)
body("Mục tiêu của đồ án là xây dựng bộ phân loại Benign/Malware trên CIC-MalMem-2022, sau đó kiểm tra xem kết quả "
     "đạt được có đáng tin hay không. Công việc cụ thể gồm:")
bullets("Làm sạch dữ liệu và tìm các nguồn rò rỉ giữa tập huấn luyện và tập kiểm tra.",
        "So sánh một baseline tuyến tính (Logistic Regression) với hai mô hình mạnh hơn (Random Forest, LightGBM).",
        "Giải thích mô hình bằng SHAP và đo độ ổn định của lời giải thích.",
        "Cuối kỳ: làm demo, thử leave-one-family-out, tính khoảng tin cậy bootstrap và kiểm tra độ nhạy của kết quả.")
body("Từ đó đồ án trả lời ba câu hỏi:")
bullets("**Câu hỏi 1:** Một baseline tuyến tính đơn giản đã đủ tách Benign và Malware chưa?",
        "**Câu hỏi 2:** Mô hình phức tạp hơn cải thiện được bao nhiêu, và khác biệt đó có ý nghĩa thống kê không?",
        "**Câu hỏi 3:** Đặc trưng quan trọng nhất phản ánh hành vi của malware hay chỉ là dấu vết của cách tạo dữ liệu?")

# ============================================================== 3. DỮ LIỆU
H1("3. DỮ LIỆU")
H2("3.1. Nguồn và quy mô")
body("CIC-MalMem-2022 do Canadian Institute for Cybersecurity (Đại học New Brunswick) công bố cùng bài báo của Carrier "
     "và cộng sự [2]. Bộ dữ liệu có 58.596 dòng, chia đều 29.298 benign và 29.298 malware, với 55 đặc trưng số. Mỗi "
     "dòng có thêm nhãn Class (Benign/Malware), Category (họ malware) và Filename. Phần malware gồm 15 họ thuộc ba "
     "nhóm Trojan, Ransomware và Spyware, số dòng mỗi họ khá đều nhau (Hình %d, không vẽ lớp Benign)." % FIG_NO["family"],
     "Đồ án dùng bản sao công khai trên Hugging Face (bvk/CIC-MalMem-2022), tải ngày 15/10/2026. Mã SHA-256 của tệp "
     "được ghi trong README để có thể kiểm tra lại đúng tệp đã dùng.")
figure("family", "Số dòng của 15 họ malware sau làm sạch", 12.2)
H2("3.2. Bộ dữ liệu được tạo ra như thế nào")
body("Cách tạo dữ liệu ảnh hưởng trực tiếp tới việc đọc kết quả ở các phần sau, nên đồ án tóm tắt lại từ bài báo gốc [2]:")
bullets("**Malware:** 2.916 mẫu lấy từ VirusTotal, chạy trong máy ảo VirtualBox cài Windows 10 64-bit, 2 GB RAM. Trong "
        "lúc chạy có mở thêm các ứng dụng thông thường. Mỗi mẫu được chụp bộ nhớ 10 lần, cách nhau 15 giây.",
        "**Benign:** ghi lại hoạt động bình thường của người dùng với nhiều ứng dụng khác nhau, sau đó **tăng số lượng "
        "bằng SMOTE** cho cân bằng với lớp malware.")
body("Bài báo không cho biết có bao nhiêu bản chụp benign thật trước khi tăng mẫu, dòng nào là dòng tổng hợp, và máy "
     "dùng để chụp benign có cùng cấu hình với máy chạy malware hay không. Ba điểm thiếu này được nhắc lại ở mục 7 và 8.")
H2("3.3. Các vấn đề phát hiện khi làm sạch")
table("clean", "Kết quả làm sạch dữ liệu", ["Nội dung", "Giá trị"], [
    ["Số dòng và số đặc trưng ban đầu", "58.596 dòng, 55 đặc trưng"],
    ["Dòng trùng hoàn toàn trên 55 đặc trưng (đã loại)", "569"],
    ["Cột chỉ có một giá trị (đã loại)", "3"],
    ["Số dòng và số đặc trưng còn lại", "58.027 dòng, 52 đặc trưng"],
    ["Cân bằng lớp sau làm sạch", "29.231 Benign, 28.796 Malware"],
    ["Số mẫu malware khác nhau (tính theo hash)", "2.887"],
], [10, 6])
body("**Dòng trùng lặp và cột hằng số.** Có 569 dòng lặp lại y hệt một dòng trước đó và không dòng nào mâu thuẫn nhãn, "
     "nên đồ án loại thẳng. Ba cột pslist.nprocs64bit, handles.nport và svcscan.interactive_process_services chỉ có "
     "một giá trị trên toàn bộ dữ liệu, không giúp phân biệt gì nên cũng bị loại.",
     "**Nhiều bản chụp của cùng một mẫu.** Tên tệp phía malware có dạng Họ-hash-số thứ tự.raw. Tách phần hash ra thì "
     "gần 29 nghìn dòng malware chỉ đến từ 2.887 mẫu, trung bình khoảng 10 bản chụp mỗi mẫu. Nếu chia ngẫu nhiên theo "
     "dòng, các bản chụp gần giống nhau của cùng một mẫu sẽ nằm ở cả tập huấn luyện lẫn tập kiểm tra, và điểm số sẽ cao "
     "giả tạo. Đồ án xử lý bằng cách gom các dòng theo mẫu rồi mới chia.",
     "**19 mẫu nằm dưới hai họ.** Mã nhóm của đồ án ghép từ tên họ và hash, cho ra 2.906 nhóm. Con số này nhiều hơn số "
     "hash 19 đơn vị vì có 19 mẫu (366 dòng) được xếp vào hai họ khác nhau, luôn là Trojan-Emotet và một họ khác. Hiện "
     "tượng này cũng được Chudasama và cộng sự [3] ghi nhận. Các mẫu đó vẫn có thể lọt vào cả hai tập, nên mục 6.4 chạy "
     "lại thí nghiệm với nhóm chỉ theo hash để xem ảnh hưởng.",
     "**Phía benign không chia nhóm được.** Mọi dòng benign đều có Filename là “Benign”, không có mã mẫu hay mã phiên "
     "chụp. Đồ án buộc phải coi mỗi dòng là một nhóm riêng. Do lớp benign có dòng sinh bằng SMOTE, tức là nội suy từ "
     "các dòng gần nhau, rất có thể một dòng tổng hợp và dòng gốc của nó nằm ở hai tập khác nhau. Rò rỉ này không khắc "
     "phục được nếu chỉ có tệp CSV.")

# =========================================================== 4. PHƯƠNG PHÁP
H1("4. PHƯƠNG PHÁP THỰC HIỆN", new_page=False)
H2("4.1. Chia dữ liệu")
body("Đồ án dùng StratifiedGroupKFold với 10 fold và seed cố định 42. Cách chia này giữ tỉ lệ hai lớp gần bằng nhau ở "
     "mỗi fold, đồng thời các bản chụp trong cùng một nhóm luôn nằm trọn ở một phía. Mỗi lượt có khoảng 52 nghìn dòng "
     "huấn luyện và 5,8 nghìn dòng kiểm tra. Kết quả báo cáo là trung bình và độ lệch chuẩn trên cả 10 fold. Các cột "
     "Class, Category, Filename và mã nhóm không được đưa vào mô hình.")
H2("4.2. Ba mô hình")
table("config", "Cấu hình ba mô hình", ["Mô hình", "Vai trò", "Cấu hình"], [
    ["Logistic Regression", "Baseline", "Chuẩn hoá bằng StandardScaler, max_iter = 2000"],
    ["Random Forest", "Biến thể 1", "300 cây, min_samples_leaf = 2"],
    ["LightGBM", "Biến thể 2, dùng cho SHAP",
     "400 cây, num_leaves = 31, learning_rate = 0,05, subsample = 0,8, colsample_bytree = 0,8"],
], [4, 4, 8], left_cols=(0, 1, 2))
body("Logistic Regression cần chuẩn hoá vì các đặc trưng chênh nhau nhiều bậc độ lớn, còn hai mô hình dạng cây thì "
     "không cần. Đồ án không dò siêu tham số vì ngay cấu hình ban đầu đã cho điểm gần tối đa.")
H2("4.3. Chỉ số đánh giá")
body("Chỉ số chính là macro-F1, tức trung bình F1 của hai lớp. Đi kèm là FPR, vì trong thực tế báo nhầm quá nhiều sẽ "
     "khiến người vận hành bỏ qua cả cảnh báo đúng. Đồ án cũng ghi lại precision, recall của từng lớp và thời gian chạy.")
H2("4.4. Giải thích mô hình và ablation")
body("Giá trị SHAP được tính bằng TreeExplainer trên LightGBM. Để biết thứ hạng đặc trưng có ổn định không, đồ án chia "
     "dữ liệu thành 5 fold, huấn luyện lại ở mỗi fold, xếp hạng đặc trưng theo trung bình |SHAP| rồi tính tương quan "
     "hạng Spearman giữa từng cặp fold. Các tập huấn luyện này có phần chung với nhau nên hệ số thu được có thể cao hơn "
     "so với khi dùng các tập hoàn toàn tách biệt.",
     "Ablation gồm hai thử nghiệm với LightGBM trên 5 fold: chỉ giữ 15 đặc trưng có SHAP cao nhất, và bỏ hẳn nhóm "
     "svcscan. Thử nghiệm thứ hai nhằm kiểm tra xem mô hình có phụ thuộc vào nhóm đặc trưng mạnh nhất hay không.")
H2("4.5. Các thí nghiệm bổ sung ở cuối kỳ")
body("**Leave-one-family-out.** Với mỗi họ trong 15 họ malware, huấn luyện lại ba mô hình trên dữ liệu không có họ đó, "
     "rồi kiểm tra trên đúng họ bị loại. Phần benign để kiểm tra là 5.846 dòng (20%) chọn ngẫu nhiên một lần và giữ cố "
     "định. Thí nghiệm này mô phỏng việc gặp một họ malware chưa từng thấy.",
     "**Khoảng tin cậy bootstrap.** Lấy mẫu lại có hoàn lại 10 kết quả theo fold, lặp 10.000 lần, rồi lấy phân vị 2,5% "
     "và 97,5%. Ba mô hình được đánh giá trên cùng 10 fold nên khi so sánh hai mô hình, đồ án dùng chung một bộ fold lấy "
     "mẫu cho cả hai (so sánh theo cặp). Nếu khoảng tin cậy của hiệu số không chứa 0 thì coi là khác biệt có ý nghĩa.",
     "**Kiểm tra độ nhạy.** Gồm bốn phần: chạy lại kiểm định chéo với nhóm chỉ theo hash; chạy lại LOFO sau khi bỏ các "
     "mẫu nằm ở hai họ; thử một mô hình chỉ có **một ngưỡng trên một đặc trưng** (cây quyết định độ sâu 1); và so sánh "
     "giá trị các đặc trưng giữa hai lớp.")

# ============================================================== 5. KẾT QUẢ
H1("5. KẾT QUẢ CHÍNH")
H2("5.1. Kiểm định chéo 10 fold")


def cv_row(label, metric, d=4, as_pct=False):
    s = 100 if as_pct else 1
    return [label] + [pm(CV[m][metric]["mean"] * s, CV[m][metric]["std"] * s, d) for m, _ in MODELS]


table("cv", "Kết quả 10 fold (trung bình ± độ lệch chuẩn)", ["Chỉ số"] + [n for _, n in MODELS], [
    cv_row("Macro-F1", "macro_f1"), cv_row("F1 lớp Benign", "f1_benign"), cv_row("F1 lớp Malware", "f1_malware"),
    cv_row("Recall lớp Malware", "recall_malware"), cv_row("FPR (%)", "fpr", 3, True),
    cv_row("Thời gian huấn luyện (giây)", "fit_seconds", 2),
], [5.2, 3.6, 3.6, 3.6])
figure("models", "Kết quả từng fold của ba mô hình. Mỗi chấm là một fold, vạch ngang là trung bình", 14.6)
ratio = [CV["logreg"]["fpr"]["mean"] / CV[m]["fpr"]["mean"] for m in ("random_forest", "lightgbm")]
body(f"Cả ba mô hình đều có macro-F1 trên 0,998. Hai mô hình dạng cây nhỉnh hơn baseline, rõ nhất ở FPR: Random Forest "
     f"thấp hơn khoảng {ratio[0]:.0f} lần và LightGBM thấp hơn khoảng {ratio[1]:.0f} lần. LightGBM huấn luyện nhanh hơn "
     "Random Forest và tính SHAP thuận tiện hơn nên được chọn để phân tích tiếp.",
     f"Điểm cần chú ý là Logistic Regression, một mô hình tuyến tính không tinh chỉnh gì, cũng đạt {vn(CV['logreg']['macro_f1']['mean'])}. "
     "Phát hiện malware ngoài thực tế khó hơn nhiều. Vì vậy các phần sau không dừng ở điểm số mà tìm hiểu vì sao điểm "
     "lại cao như vậy.")
H2("5.2. Đối chiếu với các kết quả đã công bố")
body("Nhóm tác giả bộ dữ liệu đạt accuracy 99,00% và F1 99,02% bằng mô hình xếp chồng [2]. Nassar [4] dùng XGBoost đạt "
     "99,98% cho bài toán hai lớp nhưng chỉ 87,54% khi phân loại chi tiết từng loại malware. Như vậy điểm gần tuyệt đối ở "
     "bài toán hai lớp là hiện tượng chung trên bộ dữ liệu này, không phải nhờ mô hình của đồ án tốt hơn. So với bài báo "
     "nền [1] (F1 benign 0,93), điểm của đồ án cao hơn nhưng hai bên khác dữ liệu và khác đặc trưng, nên không thể kết "
     "luận là “vượt” bài báo.")
H2("5.3. Mô hình dựa vào đặc trưng nào")
figure("shap", "15 đặc trưng có trung bình |SHAP| cao nhất của LightGBM", 12.2)
body("Đặc trưng svcscan.nservices (tổng số dịch vụ hệ thống) có trung bình |SHAP| bằng 8,98, gấp khoảng 3,7 lần đặc trưng "
     "đứng thứ hai. Các vị trí tiếp theo cũng là những con số đếm ở mức toàn máy: số dịch vụ theo loại, số handle trung "
     "bình mỗi tiến trình, số luồng. Hai nhóm thường được coi là dấu hiệu của malware, malfind (vùng nhớ nghi bị tiêm mã) "
     "và ldrmodules (module ẩn khỏi danh sách nạp), chỉ có ba đặc trưng lọt vào và đều ở cuối bảng.",
     f"Thứ hạng này khá ổn định: tương quan Spearman trung bình giữa các cặp fold là {vn(SHAP['pairwise_spearman_mean'], 3)}, "
     f"thấp nhất {vn(SHAP['pairwise_spearman_min'], 3)}. Tuy vậy, ổn định chỉ có nghĩa là mô hình luôn bám vào cùng một tín "
     "hiệu, chưa nói được tín hiệu đó có phải là hành vi của malware hay không.")
H2("5.4. Ablation")


def abl_row(label, key):
    a = ABL[key]
    return [label, a["n_features"], pm(a["macro_f1_mean"], a["macro_f1_std"]), pm(a["fpr_mean"] * 100, a["fpr_std"] * 100, 3)]


table("ablation", "Kết quả ablation với LightGBM trên 5 fold", ["Cấu hình", "Số đặc trưng", "Macro-F1", "FPR (%)"], [
    abl_row("Đầy đủ", "full_features"), abl_row("15 đặc trưng SHAP cao nhất", "top15_shap_features"),
    abl_row("Bỏ nhóm svcscan", "without_svcscan_family"),
], [5.8, 3, 3.8, 3.4])
body("Giữ lại 15 trong 52 đặc trưng không làm giảm điểm, tức là có thể bỏ khoảng 70% số đặc trưng. Cần lưu ý 15 đặc trưng "
     "này được chọn bằng SHAP trên chính bộ dữ liệu đang đánh giá.",
     "Bỏ cả nhóm svcscan, trong đó có đặc trưng mạnh nhất, điểm cũng không giảm. Điều này cho thấy sự khác nhau giữa hai "
     "lớp không nằm ở riêng một đặc trưng mà lặp lại ở nhiều nhóm đặc trưng khác nhau.")
H2("5.5. Các trường hợp dự đoán sai")
err = [r for r in csv.DictReader(open(RES / "error_by_family_logreg.csv", encoding="utf-8")) if int(r["errors"])]
table("errors", "Lỗi của Logistic Regression trên một tập kiểm tra 11.606 dòng", ["Nhãn", "Số dòng", "Số lỗi", "Tỉ lệ đúng"],
      [[r["category"], f"{int(r['n']):,}".replace(",", "."), r["errors"], pct(float(r["acc"]), 2)] for r in err],
      [6, 3.2, 3.2, 3.6])
body("Baseline sai 10 dòng: bỏ sót 8 dòng malware và báo nhầm 2 dòng benign. 11 họ malware còn lại không có lỗi. LightGBM "
     "không sai dòng nào trên cùng tập này. Một tập kiểm tra hơn 11 nghìn dòng mà không có lỗi nào là lý do để nghi ngờ dữ "
     "liệu, chứ chưa phải lý do để yên tâm về mô hình.")

# ===================================================== 6. KẾT QUẢ CUỐI KỲ
H1("6. KẾT QUẢ BỔ SUNG Ở CUỐI KỲ")
H2("6.1. Demo dự đoán và giải thích một mẫu")
body("Chương trình src/demo.py huấn luyện LightGBM trên một fold, chọn một dòng trong tập kiểm tra, dự đoán nhãn rồi in "
     "ra 5 đặc trưng ảnh hưởng nhiều nhất. Có thể chọn dòng khác bằng tham số --index. Dưới đây là phần cuối của kết quả "
     "chạy thật (lưu trong results/demo_output.txt):")
log = (RES / "demo_output.txt").read_text(encoding="utf-8").splitlines()
start = next(i for i, l in enumerate(log) if l.startswith("5)"))
code(["$ python src/demo.py", "..."] + [l for l in log[start:start + 9]])
body("Mẫu thuộc họ Ransomware-Ako và được dự đoán đúng. Tuy nhiên cả 5 lý do mô hình đưa ra đều là số đếm ở mức toàn máy: "
     "máy có 389 dịch vụ, 116 dịch vụ dùng chung, 86 callback. Không lý do nào nói về việc mã hoá tệp hay tiêm mã.")
H2("6.2. Leave-one-family-out")
L2 = SENS["lofo_no_shared_binaries"]
table("lofo", "Kết quả LOFO, trung bình trên 15 họ", ["Mô hình", "Recall trên họ bị loại", "Macro-F1", "Recall ở họ khó nhất"], [
    [n, pm(LOFO[m]["family_recall_mean"], LOFO[m]["family_recall_std"]), pm(LOFO[m]["macro_f1_mean"], LOFO[m]["macro_f1_std"]),
     vn(LOFO[m]["worst_family_recall"])] for m, n in MODELS
] + [["Một ngưỡng (mục 6.4)", pm(L2["one_threshold"]["family_recall_mean"], L2["one_threshold"]["family_recall_std"]),
      pm(L2["one_threshold"]["macro_f1_mean"], L2["one_threshold"]["macro_f1_std"]), vn(L2["one_threshold"]["worst_family_recall"])]],
      [4.6, 4.2, 3.8, 3.4])
body("Họ khó nhất với mọi mô hình đều là Spyware-Transponder. Random Forest và LightGBM phát hiện đủ 100% ở 13 trên 15 họ, "
     "dù chưa từng thấy các họ đó lúc huấn luyện. Nhìn qua thì đây là kết quả rất tốt, nhưng ransomware, spyware và trojan "
     "hoạt động khác nhau. Nếu mô hình học hành vi của từng loại thì gặp loại mới phải khó hơn rõ rệt.")
figure("lofo", "Recall trên từng họ bị loại: LightGBM so với mô hình chỉ có một ngưỡng", 12.6)
MISS = SENS["lofo_missed_by_lightgbm"]
assert MISS["n_rows"] == 69 and MISS["host_counts"] == [{"svcscan.nservices": 392, "svcscan.kernel_drivers": 222, "n_rows": 69}]
assert MISS["malware_rows_with_nservices_above_390.5"] == 75
body("Để hiểu lý do, đồ án xem lại các dòng malware mà LightGBM bỏ sót trong thí nghiệm này. Có tất cả 69 dòng: 60 dòng của "
     "Spyware-Transponder và 9 dòng của Trojan-Reconyc. **Cả 69 dòng đều có đúng 392 dịch vụ và 222 driver**, là giá trị "
     "thường gặp ở lớp benign. Trên toàn bộ dữ liệu có 75 dòng malware với hơn 390 dịch vụ, LightGBM chỉ phát hiện được 6 dòng trong "
     "số đó. Nói cách khác, khi máy nhiễm malware có số dịch vụ giống máy benign thì mô hình 52 đặc trưng gần như mất tác dụng.")
H2("6.3. Khoảng tin cậy bootstrap")
table("boot", "Khoảng tin cậy 95% của ba mô hình", ["Mô hình", "Macro-F1", "KTC 95%", "FPR (%)", "KTC 95%"], [
    [n, vn(BOOT["per_model"][m]["macro_f1"]["mean"]),
     ci(BOOT["per_model"][m]["macro_f1"]["ci_low"], BOOT["per_model"][m]["macro_f1"]["ci_high"]),
     vn(BOOT["per_model"][m]["fpr"]["mean"] * 100, 3),
     ci(BOOT["per_model"][m]["fpr"]["ci_low"], BOOT["per_model"][m]["fpr"]["ci_high"], 3, 100)] for m, n in MODELS
], [4.4, 2.4, 3.8, 2.0, 3.4])
figure("bootstrap", "Chênh lệch giữa các mô hình và khoảng tin cậy 95% (so sánh theo cặp)", 14.8)
D = BOOT["paired_diff"]["macro_f1"]
rf, lg, lr = D["random_forest_minus_logreg"], D["lightgbm_minus_logreg"], D["lightgbm_minus_random_forest"]
assert rf["significant_at_95"] and lg["significant_at_95"] and not lr["significant_at_95"]
assert not BOOT["paired_diff"]["fpr"]["lightgbm_minus_random_forest"]["significant_at_95"]
body(f"So với baseline, Random Forest tăng macro-F1 {vn(rf['mean_diff'], 5)} (KTC {ci(rf['ci_low'], rf['ci_high'], 5)}) và LightGBM "
     f"tăng {vn(lg['mean_diff'], 5)} (KTC {ci(lg['ci_low'], lg['ci_high'], 5)}). Cả hai khoảng không chứa 0 nên khác biệt có ý "
     "nghĩa thống kê, FPR cũng cho kết luận tương tự. Giữa LightGBM và Random Forest thì khoảng tin cậy có chứa 0, chưa đủ "
     "cơ sở để nói mô hình nào tốt hơn.",
     "Có ý nghĩa thống kê không đồng nghĩa với chênh lệch lớn: mức tăng chỉ khoảng 0,001. Ngoài ra bootstrap chỉ dựa trên 10 "
     "giá trị, và các fold có chung phần lớn dữ liệu huấn luyện, nên khoảng tin cậy ở đây chỉ là ước lượng gần đúng.")
H2("6.4. Kiểm tra độ nhạy")
C2, SB = SENS["cv_hash_groups"], SENS["shared_binaries"]
assert SB["n_unique_hashes"] == 2887 and SB["n_hashes_in_two_families"] == 19 and SB["n_rows"] == 366
body(f"**Ảnh hưởng của 19 mẫu nằm ở hai họ.** Khi chia nhóm chỉ theo hash, macro-F1 là {vn(C2['logreg']['macro_f1_mean'])} với "
     f"Logistic Regression, {vn(C2['random_forest']['macro_f1_mean'])} với Random Forest và {vn(C2['lightgbm']['macro_f1_mean'])} "
     "với LightGBM, gần như trùng với Bảng %d. Recall trung bình của LOFO sau khi bỏ các mẫu này cũng không đổi đáng kể "
     "(lệch dưới 0,0001). Các kết luận ở trên vì vậy không phụ thuộc vào lỗi ghép nhóm này." % TAB_NO["cv"],
     f"**Một ngưỡng đã gần đủ.** Cây quyết định độ sâu 1 chọn svcscan.nservices ở cả 10 fold, với ngưỡng 389,5 hoặc 390,5. "
     f"Chỉ với một phép so sánh đó, macro-F1 đạt {vn(C2['one_threshold']['macro_f1_mean'])}. Hình %d cho thấy lý do: 93,0%% dòng "
     "malware có đúng 389 dịch vụ, trong khi 98,2%% dòng benign có 392 hoặc 395 dịch vụ. Với LOFO, mô hình một ngưỡng đạt recall "
     f"{vn(L2['one_threshold']['family_recall_mean'])}, gần bằng LightGBM." % FIG_NO["services"])
figure("services", "Phân bố số dịch vụ hệ thống của hai lớp (1,5% số dòng malware nằm ngoài khoảng 385–395 nên không hiện)", 12.8)
KD, FD = SENS["kernel_drivers_222_rule"], SENS["feature_direction"]
body("Số driver còn tách rõ hơn: %s trên 29.231 dòng benign có đúng 222 driver, còn phần lớn malware có 221. Chỉ cần quy ước "
     "“222 driver là benign” đã đúng %s số dòng." % (f"{KD['benign_with_222']:,}".replace(",", "."), pct(KD["accuracy_if_222_means_benign"], 1)))
names = [("svcscan.nservices", 0), ("svcscan.kernel_drivers", 0), ("dlllist.avg_dlls_per_proc", 1), ("handles.avg_handles_per_proc", 1),
         ("malfind.ninjections", 0), ("malfind.uniqueInjections", 2), ("ldrmodules.not_in_load", 0)]
table("direction", "Trung vị của một số đặc trưng ở hai lớp", ["Đặc trưng", "Benign", "Malware", "AUROC"], [
    [f, vn(FD[f]["median_benign"], d), vn(FD[f]["median_malware"], d), vn(FD[f]["auroc_higher_means_malware"], 3)] for f, d in names
], [6.8, 3, 3, 3.2])
body("AUROC trong Bảng %d tính theo quy ước giá trị càng cao càng nghiêng về malware: bằng 0,5 là không phân biệt được, gần 0 "
     "là phân biệt tốt nhưng theo chiều ngược lại. Theo lý thuyết, máy nhiễm malware phải có nhiều vùng nhớ bị tiêm mã và nhiều "
     "module ẩn hơn. Ở bộ dữ liệu này thì **ngược lại**: máy benign có số vùng nghi tiêm mã cao hơn (trung vị 4 so với 3) và số "
     "module không có trong danh sách nạp cũng cao hơn nhiều (74 so với 46). Do đó không thể coi việc malfind và ldrmodules có "
     "mặt trong nhóm 15 đặc trưng là bằng chứng mô hình đã học được hành vi của malware. Chudasama và cộng sự [3] cũng thấy các "
     "chỉ số này bị ngược chiều." % TAB_NO["direction"])

# ============================================================ 7. THẢO LUẬN
H1("7. THẢO LUẬN", new_page=False)
body("Các kết quả trên đều dẫn tới cùng một nhận định: **điểm số gần tuyệt đối chủ yếu đến từ sự khác nhau về trạng thái máy giữa "
     "hai lớp, và chưa có bằng chứng là mô hình học được hành vi của malware.** Cơ sở của nhận định này là:")
bullets("Một ngưỡng trên số dịch vụ đã cho macro-F1 trên 0,996, và baseline tuyến tính đạt 0,9988.",
        "Đặc trưng mạnh nhất theo SHAP là số dịch vụ của cả máy, không gắn với một tiến trình cụ thể nào.",
        "Bỏ nhóm đặc trưng mạnh nhất mà điểm không giảm, vì các số đếm khác (DLL, handle, driver) cũng lệch theo cùng hai lớp.",
        "Các mô hình phát hiện tốt cả họ malware chưa thấy, còn những dòng bị bỏ sót đều có số dịch vụ và driver giống máy benign.",
        "Những đặc trưng đáng lẽ phản ánh malware lại ngược chiều so với lý thuyết.")
body("Nhận định này phù hợp với công trình độc lập của Chudasama và cộng sự [3], trong đó một đặc trưng mức máy duy nhất đạt AUROC "
     "0,997 theo cách đánh giá loại từng họ. Nassar [4] cũng nhận xét hai lớp trong bộ dữ liệu này tách nhau rất rõ.",
     "Cần nói rõ phần nào là chắc chắn, phần nào là suy đoán. Việc hai lớp khác nhau ở các số đếm mức máy là điều đo được trên dữ "
     "liệu. Còn **nguyên nhân** thì chưa xác định được: có thể do hai lớp được chụp trên máy ở trạng thái khác nhau, cũng có thể do "
     "bước tăng mẫu hoặc do chính malware làm thay đổi số dịch vụ. Bài báo gốc không mô tả đủ chi tiết để khẳng định. Dù nguyên nhân "
     "là gì, hệ quả vẫn giống nhau: một máy thật có thể cài thêm hoặc gỡ bớt vài dịch vụ bất cứ lúc nào, nên mô hình dựa vào con số "
     "này nhiều khả năng sẽ không giữ được độ chính xác khi đem ra ngoài.",
     "Nói như vậy không có nghĩa là bộ dữ liệu không dùng được. CIC-MalMem-2022 vẫn phù hợp để học quy trình xử lý dữ liệu bộ nhớ và "
     "so sánh mô hình. Điều nên tránh là lấy điểm 0,9998 để nói rằng mô hình phát hiện được 99,98% malware trong thực tế.")

# ============================================================== 8. HẠN CHẾ
H1("8. KHÓ KHĂN VÀ HẠN CHẾ")
H2("8.1. Khó khăn khi thực hiện")
bullets("Bài báo nền nặng về symbolic execution, mất nhiều thời gian để tách phần áp dụng được và phần không áp dụng được do khác loại dữ liệu.",
        "Cả ba mô hình đều gần điểm tối đa nên khó so sánh. Phải làm thêm ablation, LOFO và kiểm tra một ngưỡng mới thấy được vấn đề.",
        "Tài liệu về cách tạo bộ dữ liệu thiếu nhiều chi tiết, nhất là phía benign, nên một số câu hỏi không trả lời dứt khoát được.")
H2("8.2. Hạn chế")
bullets("**Phía benign có thể còn rò rỉ.** Không có mã mẫu và có dòng sinh bằng SMOTE, nên điểm số ở lớp benign có thể cao hơn thực tế.",
        "**19 mẫu nằm ở hai họ** làm cách chia nhóm chính chưa hoàn toàn kín. Mục 6.4 cho thấy ảnh hưởng rất nhỏ.",
        "**Phần benign trong LOFO là cố định**, nên macro-F1 và FPR của thí nghiệm này chỉ nên xem là chỉ số phụ.",
        "**Bootstrap chỉ dựa trên 10 fold** của một lần chia với một seed.",
        "**Chỉ làm bài toán hai lớp** trên một bộ dữ liệu, chưa kiểm tra trên dữ liệu bộ nhớ thu thập từ nguồn khác.",
        "**Demo chưa nhận ảnh bộ nhớ thật**, chỉ chọn một dòng đã có đặc trưng sẵn trong bộ dữ liệu.")
body("Về an toàn, đồ án chỉ dùng dữ liệu số đã được trích sẵn và công bố công khai. Không có mẫu malware nào được tải về hay chạy "
     "trong quá trình thực hiện.")

# ============================================================== 9. KẾT LUẬN
H1("9. KẾT LUẬN VÀ KẾ HOẠCH TIẾP THEO")
H2("9.1. Trả lời các câu hỏi nghiên cứu")
body(f"**Câu hỏi 1.** Đã đủ. Trên bộ dữ liệu này Logistic Regression đã đạt macro-F1 {vn(CV['logreg']['macro_f1']['mean'])}, và chỉ một "
     f"ngưỡng trên một đặc trưng cũng đạt {vn(C2['one_threshold']['macro_f1_mean'])}. Điều này nói về độ dễ của dữ liệu nhiều hơn là về mô hình.",
     "**Câu hỏi 2.** Random Forest và LightGBM tăng macro-F1 thêm khoảng 0,001 và giảm FPR từ 5 đến 9 lần. Khác biệt so với baseline có ý "
     "nghĩa thống kê nhưng nhỏ. Giữa hai mô hình này chưa thấy khác biệt rõ.",
     "**Câu hỏi 3.** Đặc trưng quan trọng nhất là số dịch vụ hệ thống. Các kiểm tra cho thấy nó phản ánh trạng thái chung của máy lúc chụp, chưa "
     "có bằng chứng là nó gắn với hành vi của malware. Các đặc trưng về tiêm mã và module ẩn thì ngược chiều so với lý thuyết.")
H2("9.2. Kết quả đạt được")
body("Đồ án đã hoàn thành quy trình có thể chạy lại từ đầu, gồm làm sạch dữ liệu, so sánh ba mô hình, giải thích bằng SHAP, ablation, phân "
     "tích lỗi và các hạng mục đặt ra từ giữa kỳ là demo, leave-one-family-out và bootstrap. Phần có ích nhất với em là học được cách kiểm "
     "tra lại một kết quả quá đẹp: nếu chỉ nhìn bảng điểm thì em đã kết luận sai về khả năng của mô hình.")
H2("9.3. Kế hoạch tiếp theo")
bullets("Huấn luyện trên CIC-MalMem-2022 rồi kiểm tra trên một bộ dữ liệu bộ nhớ khác. Đây là cách trực tiếp nhất để biết mô hình có dùng "
        "được ngoài bộ dữ liệu này hay không.",
        "Bỏ các số đếm mức máy, chỉ giữ đặc trưng gắn với từng tiến trình, rồi đánh giá lại.",
        "Thử phân loại theo họ malware, vì bài toán này khó hơn và ít bị ảnh hưởng bởi khác biệt giữa máy benign và máy malware.",
        "Kết hợp thêm đặc trưng tĩnh như bài báo nền đề xuất.",
        "Phát triển demo thành giao diện web, cho phép tải lên tệp đặc trưng và xem giải thích bằng biểu đồ.")

# ==================================================== TÀI LIỆU THAM KHẢO
H1("TÀI LIỆU THAM KHẢO")
for ref in [
    "[1]\tV. Vouvoutsis, F. Casino, and C. Patsakis, “Beyond the sandbox: Leveraging symbolic execution for evasive malware "
    "classification,” Computers & Security, vol. 149, 104193, 2025. doi: 10.1016/j.cose.2024.104193.",
    "[2]\tT. Carrier, P. Victor, A. Tekeoglu, and A. H. Lashkari, “Detecting obfuscated malware using memory feature engineering,” in "
    "Proc. 8th Int. Conf. Information Systems Security and Privacy (ICISSP), 2022, pp. 177–188. doi: 10.5220/0010908200003120. Dữ liệu: "
    "https://www.unb.ca/cic/datasets/malmem-2022.html.",
    "[3]\tV. R. Chudasama, E. Palmieri, D. Dunsin, A. Junejo, and M. C. Ghanem, “When ‘Benign’ is unverified: Label–signal mismatch and "
    "abstention-first triage in graph-based memory forensics,” arXiv:2611.01225, 2026 (bản thảo).",
    "[4]\tS. Nassar, “Malware detection through memory analysis,” arXiv:2602.02184, 2026 (bản thảo).",
]:
    p = P(ref, LEFT, after=8)
    p.paragraph_format.left_indent = Cm(1)
    p.paragraph_format.first_line_indent = Cm(-1)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(1))

# ================================================================= PHỤ LỤC
H1("PHỤ LỤC A. KẾT QUẢ LOFO THEO TỪNG HỌ")
per = {(r["family"], r["model"]): r for r in csv.DictReader(open(RES / "lofo_per_family.csv", encoding="utf-8"))}
one = {r["family"]: r for r in csv.DictReader(open(RES / "sensitivity_lofo.csv", encoding="utf-8")) if r["model"] == "one_threshold"}
fams = sorted(one)
table("lofo_full", "Recall trên họ bị loại khỏi tập huấn luyện", ["Họ bị loại", "Số dòng", "LogReg", "Random Forest", "LightGBM", "Một ngưỡng"],
      [[f, f"{int(per[f, 'lightgbm']['n_family_test']):,}".replace(",", ".")]
       + [vn(float(per[f, m]["family_recall"])) for m, _ in MODELS] + [vn(float(one[f]["family_recall"]))] for f in fams],
      [4.4, 1.9, 2.1, 2.9, 2.5, 2.2], size=11)
H1("PHỤ LỤC B. MÃ NGUỒN VÀ CÁCH CHẠY LẠI", new_page=False)
body("Mã nguồn nằm trong thư mục src, kết quả trong results. Chạy lần lượt từ thư mục gốc của đồ án:")
code([
    "pip install -r requirements.txt",
    "python src/data_prep.py              # làm sạch dữ liệu",
    "python src/run_experiment.py         # kiểm định chéo 10 fold, 3 mô hình",
    "python src/explain.py                # SHAP và độ ổn định",
    "python src/ablation.py               # ablation",
    "python src/leave_one_family_out.py   # LOFO",
    "python src/bootstrap_ci.py           # khoảng tin cậy",
    "python src/sensitivity_checks.py     # kiểm tra độ nhạy (khoảng 3 phút)",
    "python src/make_final_charts.py      # vẽ biểu đồ",
    "python src/demo.py                   # demo (10-15 giây)",
])
assert len(_made) == len(FIG_NO) + len(TAB_NO)

doc.core_properties.title = "Báo cáo cuối kỳ DT088 - Phân tích bộ nhớ malware trên CIC-MalMem-2022"
doc.core_properties.author = "Đinh Ngọc Kim Ngân"
doc.save(str(OUT))


def fill_fields_with_word(path):
    import win32com.client

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible, word.DisplayAlerts = False, 0
    try:
        d = word.Documents.Open(str(path))
        d.Fields.Update()
        for toc in list(d.TablesOfContents) + list(d.TablesOfFigures):
            toc.Update()
        pages = d.ComputeStatistics(2)
        d.Save()
        d.Close()
        return pages
    finally:
        try:
            word.Quit()
        except Exception:  # Word 2007 may drop the connection while quitting, after the file is saved
            pass


def tidy_figure_lists(path):
    """Word writes "Hình 1 . ..." in the figure/table lists; drop the stray space."""
    d = Document(str(path))
    for p in d.paragraphs:
        if p.style.name == "table of figures":
            for text in p._p.iter(qn("w:t")):
                text.text = (text.text or "").replace(" . ", ". ")
    d.save(str(path))


try:
    if word_is_wps():
        raise RuntimeError("Word.Application is WPS Office")
    pages = fill_fields_with_word(OUT)
    tidy_figure_lists(OUT)
    print("Saved", OUT.name, "-", pages, "pages")
except Exception as e:  # no Word on this machine
    print("Saved", OUT.name, "- open it in Word and press Ctrl+A, F9 to fill the table of contents:", type(e).__name__, e)
