# -*- coding: utf-8 -*-
"""Final-term report, five-chapter layout (style of the sample report the user supplied).

All numbers are read from results/ (and results/report_extra.json written by make_report_figures.py).
Page numbers of the table of contents and of the figure/table lists are taken from a LibreOffice render
of the same file (two passes). In Word: Ctrl+A, F9 refreshes them with Word's own pagination.

    python src/make_report_figures.py
    python src/build_report_final.py
"""
import csv
import datetime
import json
import shutil
import sys
from pathlib import Path

from docx.oxml import parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

sys.path.insert(0, str(Path(__file__).resolve().parent))
from report_docx import (CENTER, LEFT, RIGHT, W_NS, Report, bar, find_pages, frac, hat, nary, paren, sub, subsup, sup,
                         t, to_pdf, v)

ROOT = Path(__file__).resolve().parent.parent
RES = ROOT / "results"
FIG = RES / "figures"
OUT = ROOT / "11_THMT_1150080067_DINH_NGOC_KIM_NGAN_BAO_CAO_CUOI_KY_DT088.docx"
TMP = ROOT / "build" / "report"

SCHOOL = "TRƯỜNG ĐẠI HỌC TÀI NGUYÊN VÀ MÔI TRƯỜNG TP.HCM"
FACULTY = "KHOA CÔNG NGHỆ THÔNG TIN"  # người dùng xác nhận 26/12: bìa giống báo cáo mẫu
TITLE = "PHÂN TÍCH BỘ NHỚ MALWARE TRÊN BỘ DỮ LIỆU CIC-MALMEM-2022"


def load(name):
    return json.loads((RES / name).read_text(encoding="utf-8"))


CV, BOOT, LOFO = load("cv_summary.json"), load("bootstrap_ci.json"), load("lofo_summary.json")
ABL, SHAPS, SENS = load("ablation.json"), load("shap_stability.json"), load("sensitivity_checks.json")
DATA, EXTRA = load("data_report.json"), load("report_extra.json")
MODELS = [("logreg", "Logistic Regression"), ("random_forest", "Random Forest"), ("lightgbm", "LightGBM")]
PER_FOLD = list(csv.DictReader(open(RES / "cv_per_fold.csv", encoding="utf-8")))
SHAP_SPLIT = list(csv.DictReader(open(RES / "shap_importance_per_split.csv", encoding="utf-8")))
FAMILIES, FAMILY_HASHES = {}, {}
for row in csv.DictReader(open(RES / "clean_dataset.csv", encoding="utf-8")):
    FAMILIES[row["Category"]] = FAMILIES.get(row["Category"], 0) + 1
    if row["Class"] == "Malware":  # Filename = <Họ>-<hash>-<số thứ tự>.raw
        FAMILY_HASHES.setdefault(row["Category"], set()).add(row["Filename"].rsplit("-", 1)[0].rsplit("-", 1)[-1])


def vn(x, d=4):
    return f"{x:.{d}f}".replace(".", ",").replace("-", "−")


def num(n):
    return f"{int(n):,}".replace(",", ".")


def pct(x, d=3):
    return vn(x * 100, d) + "%"


def pm(mean, std, d=4):
    return f"{vn(mean, d)} ± {vn(std, d)}"


def ci(lo, hi, d=4, scale=1):
    return f"[{vn(lo * scale, d)}; {vn(hi * scale, d)}]"


def cvm(model, metric):
    return CV[model][metric]["mean"]


# Checks on the facts the text states in words (HANDOFF.md, section 5).
assert DATA["n_raw_rows"] == 58596 and DATA["n_raw_features"] == 55 and DATA["n_rows_final"] == 58027
assert DATA["class_balance_final"] == {"Benign": 29231, "Malware": 28796}
assert vn(cvm("logreg", "macro_f1")) == "0,9988" and vn(cvm("random_forest", "macro_f1")) == "0,9998"
assert vn(cvm("lightgbm", "macro_f1")) == "0,9998" and BOOT["n_boot"] == 10000
assert SENS["lofo_missed_by_lightgbm"]["n_rows"] == 69 and SENS["shared_binaries"]["n_unique_hashes"] == 2887
assert EXTRA["raw_missing_values"] == 0 and EXTRA["raw_infinite_values"] == 0

GROUP_FAM = {g: sorted((f for f in FAMILIES if f.startswith(g)), key=lambda f: -FAMILIES[f])
             for g in ("Trojan", "Ransomware", "Spyware")}
GROUP_ROWS = {g: sum(FAMILIES[f] for f in fams) for g, fams in GROUP_FAM.items()}
C2 = SENS["cv_hash_groups"]
L2 = SENS["lofo_no_shared_binaries"]
FD = SENS["feature_direction"]
KD = SENS["kernel_drivers_222_rule"]
MISS = SENS["lofo_missed_by_lightgbm"]
PD = BOOT["paired_diff"]
Q = EXTRA["quartiles_by_class"]
AU = EXTRA["auroc_higher_means_malware"]
FPR100K = {m: cvm(m, "fpr") * 100000 for m, _ in MODELS}


REPO_URL = "https://github.com/nganhcmunre/dt088-malmem-memory-analysis"  # link GitHub của đồ án; để trống thì bìa không có dòng mã nguồn
COURSE = "MÔN AN TOÀN VÀ BẢO MẬT HỆ THỐNG THÔNG TIN"  # DT088 là mã đề tài
COVER_INFO = [("Giảng viên hướng dẫn:", "ThS. Phạm Trọng Huynh"), ("Sinh viên thực hiện:", "Đinh Ngọc Kim Ngân"),
              ("Mã số sinh viên:", "1150080067"), ("Lớp:", "11_ĐH_THMT"), ("Khóa:", "2022 – 2026")]


def cover_page(R, page_break=False):
    def line(text, size=None, after=0, before=0):
        p = R.P(text, CENTER, size, bool(text), before=before, after=after, indent=0, line=1.5)
        p.paragraph_format.page_break_before = page_break and text == SCHOOL
        return p

    line(SCHOOL, 14)
    line(FACULTY, 14, after=18)
    logo = line("", after=15)
    logo.add_run().add_picture(str(ROOT / "src" / "assets" / "logo_truong.png"), width=Cm(3.6))
    line("BÁO CÁO CUỐI KỲ", 18, after=4)
    line(COURSE, 14, after=28)
    line("PHÂN TÍCH BỘ NHỚ MALWARE", 16)
    line("TRÊN BỘ DỮ LIỆU", 16)
    line("CIC-MALMEM-2022", 16, after=32)
    tbl = R.doc.add_table(rows=0, cols=2)
    tbl.autofit = False
    tblPr = tbl._tbl.tblPr  # fixed 12,17 cm width, centred (as in the sample; LibreOffice needs tblW for jc)
    for tag in ("tblW", "jc", "tblLayout"):
        old = tblPr.find(qn(f"w:{tag}"))
        if old is not None:
            tblPr.remove(old)
    tblPr.append(parse_xml(f'<w:tblW {W_NS} w:w="6900" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:jc {W_NS} w:val="center"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {W_NS} w:type="fixed"/>'))
    order = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
             "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption"]
    for el in sorted(tblPr, key=lambda e: order.index(e.tag.split("}")[1])):
        tblPr.append(el)
    for label, value in COVER_INFO:
        cells = tbl.add_row().cells
        for cell, text, w, bold in ((cells[0], label, 5.47, False), (cells[1], value, 6.7, True)):
            cell.width = Cm(w)
            p = cell.paragraphs[0]
            f = p.paragraph_format
            f.first_line_indent, f.space_after, f.line_spacing = Cm(0), Pt(0), 1.5
            p.alignment = LEFT
            r = p.add_run(text)
            r.bold, r.font.size = bold, Pt(14)
    if REPO_URL:  # as on the sample cover: label, then the link
        line("", after=10)
        line("Mã nguồn và dữ liệu thực nghiệm:", 13, after=2)
        add_hyperlink(R.P("", CENTER, after=50, indent=0, line=1.5), REPO_URL)
    else:
        line("", after=110)
    line("TP. Hồ Chí Minh, tháng 12 năm 2026", 13)


def add_hyperlink(p, url):
    rid = p.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                           is_external=True)
    p._p.append(parse_xml(
        f'<w:hyperlink {W_NS} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="{rid}">'
        f'<w:r><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/><w:sz w:val="26"/></w:rPr><w:t>{url}</w:t></w:r>'
        f'</w:hyperlink>'))


def figure_fn(R):
    def fig(key, name, text, width, source=None, folder="report"):
        R.figure(key, FIG / folder / f"{name}.png", text, width, source)
    return fig


def build():
    R = Report("Đề tài DT088: Phân tích bộ nhớ malware trên bộ dữ liệu CIC-MalMem-2022",
               "SVTH: Đinh Ngọc Kim Ngân")
    P, body, bullets, lead = R.P, R.body, R.bullets, R.lead
    fig = figure_fn(R)

    # ================================================================ TRANG BÌA
    # Two identical cover pages inside one bordered section, spacing copied from the sample report.
    R.cover_border()
    for copy in range(2):
        cover_page(R, page_break=copy == 1)

    # ============================================================ PHẦN ĐẦU BÁO CÁO
    R.new_section("front")
    R.H1("LỜI CAM ĐOAN", toc=False, page_break=False)
    body("Em là Đinh Ngọc Kim Ngân, MSSV 1150080067, lớp 11_ĐH_THMT. Em xin cam đoan các số liệu, bảng và hình "
         "trong báo cáo được lấy từ kết quả chạy mã nguồn nộp kèm, không chỉnh sửa và không chọn riêng lần chạy cho kết quả đẹp nhất. Những nội dung tham khảo từ công trình "
         "khác đều được ghi nguồn ở phần Tài liệu tham khảo. Em chịu trách nhiệm về nội dung của báo cáo này.")
    P("TP. Hồ Chí Minh, tháng 12 năm 2026", RIGHT, before=24, after=2, indent=0, italic=True)
    P("Sinh viên thực hiện", RIGHT, after=60, indent=0, bold=True)
    P("Đinh Ngọc Kim Ngân", RIGHT, indent=0, bold=True)

    R.H1("MỤC LỤC", toc=False)
    R.slot("toc")
    R.H1("DANH MỤC SƠ ĐỒ, HÌNH", toc=False)
    R.slot("Hinh")
    R.H1("DANH MỤC BẢNG", toc=False)
    R.slot("Bang")
    R.H1("DANH MỤC TỪ VIẾT TẮT", toc=False)
    R.table(None, None, ["Từ viết tắt", "Tiếng Anh", "Ý nghĩa"], [
        ["API", "Application Programming Interface", "Giao diện lập trình ứng dụng"],
        ["AUROC", "Area Under the ROC Curve", "Diện tích dưới đường cong ROC"],
        ["CV", "Cross-validation", "Kiểm định chéo"],
        ["DLL", "Dynamic-Link Library", "Thư viện liên kết động"],
        ["FN, FP", "False Negative, False Positive", "Âm tính giả, dương tính giả"],
        ["FPR", "False Positive Rate", "Tỉ lệ benign bị báo nhầm là malware"],
        ["GBDT", "Gradient Boosting Decision Tree", "Cây quyết định tăng cường theo gradient"],
        ["KTC", "", "Khoảng tin cậy"],
        ["LOFO", "Leave-One-Family-Out", "Loại hẳn một họ malware khỏi tập huấn luyện"],
        ["PE", "Portable Executable", "Định dạng tệp thực thi của Windows"],
        ["RAM", "Random Access Memory", "Bộ nhớ truy cập ngẫu nhiên"],
        ["SHAP", "SHapley Additive exPlanations", "Phương pháp giải thích mô hình dựa trên giá trị Shapley"],
        ["SMOTE", "Synthetic Minority Over-sampling Technique", "Sinh thêm mẫu bằng nội suy giữa các mẫu gần nhau"],
        ["TN, TP", "True Negative, True Positive", "Âm tính thật, dương tính thật"],
        ["VM", "Virtual Machine", "Máy ảo"],
    ], [2.6, 6.4, 7.0], left_cols=(0, 1, 2), size=10)
    gap = R.doc.paragraphs[-1]._p  # nothing may spill onto a page of its own before the section break
    gap.getparent().remove(gap)

    R.new_section("main")  # page 1 = Lời mở đầu, after the lists, as in the sample report
    R.H1("LỜI MỞ ĐẦU", page_break=False)
    body("Phần mềm diệt virus dựa trên chữ ký dễ bỏ sót malware mới hoặc đã bị làm rối mã, còn sandbox có thể bị đánh lừa "
         "khi malware nhận ra nó đang chạy trong máy ảo. Phân tích bộ nhớ là một hướng bổ sung: dù giấu mình trên đĩa thế nào, "
         "khi đang chạy malware vẫn để lại dấu vết trong RAM. Từ hướng tiếp cận này, em thực hiện đề tài “Phân tích bộ nhớ "
         "malware trên bộ dữ liệu CIC-MalMem-2022” (đề tài DT088) trong môn An toàn và bảo mật hệ thống thông tin.",
         "Đề tài xây dựng ba mô hình phân loại Benign/Malware là Logistic Regression, Random Forest và LightGBM trên đặc trưng "
         "bộ nhớ đã trích sẵn, sau đó giải thích mô hình bằng SHAP, theo cách làm kế thừa từ bài báo “Beyond the sandbox” của "
         f"Vouvoutsis, Casino và Patsakis. Cả ba mô hình đạt macro-F1 từ {vn(cvm('logreg', 'macro_f1'))} đến "
         f"{vn(cvm('lightgbm', 'macro_f1'))}. Phần lớn thời gian của đề tài dành cho câu hỏi vì sao điểm lại cao như vậy, và các "
         "thí nghiệm cuối kỳ cho thấy điểm số chủ yếu đến từ khác biệt về trạng thái máy giữa hai lớp. Vì vậy báo cáo cố gắng "
         "tách bạch những gì đo được với những gì chưa thể kết luận.")
    lead("Nội dung báo cáo gồm năm chương:")
    bullets("Chương 1: Tổng quan và phân tích bài toán.",
            "Chương 2: Mô hình nghiên cứu và phân tích dữ liệu.",
            "Chương 3: Thiết kế hệ thống và phương pháp.",
            "Chương 4: Kết quả thực nghiệm và phân tích.",
            "Chương 5: Thảo luận, hạn chế và kết luận.")
    body("Em xin cảm ơn thầy Phạm Trọng Huynh đã hướng dẫn em trong suốt môn học. Do kiến thức và thời gian còn hạn chế, "
         "báo cáo khó tránh khỏi thiếu sót, em rất mong nhận được góp ý của thầy.")

    # ================================================================== CHƯƠNG 1
    R.H1("CHƯƠNG 1: TỔNG QUAN VÀ PHÂN TÍCH BÀI TOÁN", "1")
    R.H2("1.1. Tổng quan về malware")
    R.H3("1.1.1. Khái niệm malware")
    body("Malware (malicious software, phần mềm độc hại) là chương trình được chèn vào hệ thống, thường một cách lén lút, "
         "nhằm xâm phạm tính bí mật, tính toàn vẹn hoặc tính sẵn sàng của dữ liệu, ứng dụng hay hệ điều hành của nạn nhân "
         "{C:nist}. Định nghĩa này dựa vào mục đích gây hại chứ không vào cách viết mã: các kỹ thuật như tiêm mã vào tiến trình "
         "khác hay tự khởi động cùng hệ thống có thể xuất hiện ở cả phần mềm hợp lệ, nên không có một dấu hiệu đơn lẻ nào luôn "
         "đúng. Nhiều mẫu còn được đóng gói, mã hoá hoặc làm rối mã để đổi hình thức sau mỗi lần phát tán.")
    R.H3("1.1.2. Các loại malware phổ biến")
    body("CIC-MalMem-2022 phân loại malware theo mục đích thành ba nhóm Trojan, Ransomware và Spyware {C:carrier}. **Trojan** giả "
         "dạng phần mềm hữu ích để người dùng tự cài, sau đó mở cửa hậu, tải thêm mã độc hoặc đánh cắp thông tin đăng nhập; Zeus "
         "và Emotet là hai họ nổi tiếng. **Ransomware** mã hoá tệp của nạn nhân rồi đòi tiền chuộc, nên thường mở nhiều handle "
         "tới tệp và tạo nhiều luồng xử lý. **Spyware** âm thầm thu thập lịch sử duyệt web, thao tác bàn phím hay dữ liệu cá nhân, "
         f"nhiều họ đi kèm phần mềm quảng cáo. Bảng {{T:groups}} tóm tắt ba nhóm và các họ trong bộ dữ liệu; số dòng là số bản chụp "
         "bộ nhớ sau làm sạch, không phải số mẫu.")
    R.table("groups", "Ba nhóm malware và 15 họ trong CIC-MalMem-2022", ["Nhóm", "Đặc điểm chính", "Các họ trong bộ dữ liệu", "Số dòng"],
            [[g, d, ", ".join(f.split("-", 1)[1] for f in GROUP_FAM[g]), num(GROUP_ROWS[g])] for g, d in [
                ("Trojan", "Giả dạng phần mềm hợp lệ, mở cửa hậu, đánh cắp thông tin"),
                ("Ransomware", "Mã hoá tệp của nạn nhân và đòi tiền chuộc"),
                ("Spyware", "Thu thập thông tin người dùng, thường đi kèm quảng cáo")]],
            [2.6, 5.4, 6.0, 2.0], left_cols=(0, 1, 2), size=11,
            source="tính từ results/clean_dataset.csv; đặc điểm theo {C:nist}.")
    R.H3("1.1.3. Tác động của malware đối với hệ thống thông tin")
    body("Spyware và trojan đánh cắp dữ liệu làm mất tính bí mật; malware sửa tệp hệ thống, cài thêm dịch vụ hoặc driver làm mất "
         "tính toàn vẹn; ransomware mã hoá dữ liệu làm mất tính sẵn sàng và có thể làm gián đoạn cả một tổ chức. Sau sự cố, người "
         "phân tích còn phải biết malware đã làm gì và còn đang chạy hay không. Bộ nhớ là nguồn bằng chứng phản ánh đúng trạng "
         "thái máy tại thời điểm điều tra.")

    R.H2("1.2. Các phương pháp phát hiện malware")
    R.H3("1.2.1. Phát hiện dựa trên chữ ký")
    body("Mỗi mẫu đã biết được rút ra một chữ ký (giá trị băm hoặc chuỗi byte đặc trưng) để so với tệp cần kiểm tra. Cách này "
         "nhanh, ít báo nhầm, nhưng chỉ nhận ra những gì đã có trong cơ sở dữ liệu: một biến thể chỉ cần đổi vài byte là đã có "
         "chữ ký khác {C:nist}.")
    R.H3("1.2.2. Phân tích tĩnh")
    body("Phân tích tĩnh xem xét tệp mà không chạy nó: cấu trúc PE, hàm được import, chuỗi ký tự, độ hỗn loạn của từng vùng. Cách "
         "này an toàn và bao quát toàn bộ mã, nhưng dễ bị vô hiệu hoá bởi đóng gói và làm rối mã {C:moser}.")
    R.H3("1.2.3. Phân tích động và phân tích hành vi")
    body("Phân tích động chạy tệp trong sandbox hoặc máy ảo rồi ghi lại lời gọi API, thay đổi trên registry, hệ thống tệp và kết "
         "nối mạng {C:egele}; phân tích hành vi dựa trên các vết này để nhận ra mẫu lạ. Hạn chế là thời gian quan sát ngắn và môi "
         "trường dễ bị nhận diện: nhiều mẫu kiểm tra dấu hiệu máy ảo hoặc chờ quá thời gian theo dõi rồi mới hoạt động, khiến "
         "sandbox báo an toàn dù tệp vẫn gây hại trên máy thật {C:vouvoutsis}.")
    R.H3("1.2.4. Phân tích bộ nhớ")
    body("Phân tích bộ nhớ dựa vào trạng thái của RAM tại một thời điểm: chụp toàn bộ bộ nhớ (memory dump) rồi dựng lại danh "
         "sách tiến trình, thư viện, handle, dịch vụ, driver và các vùng nhớ khả nghi {C:ligh}. Malware đã giải nén hay chỉ chạy "
         "trong bộ nhớ đều để lại dấu vết ở đây. Bảng {T:methods} so sánh bốn hướng tiếp cận.")
    R.table("methods", "So sánh các hướng phát hiện malware", ["Hướng tiếp cận", "Dữ liệu đầu vào", "Ưu điểm", "Hạn chế"], [
        ["Dựa trên chữ ký", "Giá trị băm, chuỗi byte của tệp", "Nhanh, ít báo nhầm", "Không nhận ra mẫu mới, biến thể"],
        ["Phân tích tĩnh", "Cấu trúc PE, import, chuỗi", "Không phải chạy tệp", "Bị đóng gói, làm rối mã vô hiệu hoá"],
        ["Phân tích động", "Hành vi khi chạy trong sandbox", "Thấy được hành vi thật", "Bị né tránh, tốn thời gian chạy"],
        ["Phân tích bộ nhớ", "Bản chụp RAM", "Thấy mã đã giải nén, mã chỉ chạy trong RAM",
         "Chỉ phản ánh một thời điểm, cần công cụ chuyên dụng"],
    ], [3.2, 4.0, 4.2, 4.6], left_cols=(0, 1, 2, 3), size=11)

    R.H2("1.3. Phân tích bộ nhớ trong phát hiện malware")
    R.H3("1.3.1. Khái niệm memory forensics và vai trò của RAM")
    body("Memory forensics là việc thu thập và phân tích nội dung bộ nhớ khả biến để tìm bằng chứng {C:ligh}. RAM chứa trạng thái "
         "đang hoạt động của hệ điều hành: cấu trúc quản lý tiến trình của nhân, bảng handle, danh sách module, kết nối mạng. "
         "Nhiều thông tin trong số này không bao giờ được ghi xuống đĩa. Với malware, dù được đóng gói kỹ đến đâu cũng phải giải "
         "nén trước khi thực thi, và các kỹ thuật như tiêm mã hay ẩn tiến trình đều để lại điểm bất thường trong cấu trúc của nhân.")
    R.H3("1.3.2. Các dấu vết thu được từ bộ nhớ và công cụ Volatility")
    body("Volatility là bộ công cụ mã nguồn mở phổ biến nhất cho memory forensics {C:volatility}; mỗi chức năng là một plugin đọc "
         "các cấu trúc của nhân Windows trong bản chụp. Các đặc trưng của CIC-MalMem-2022 mang tên đúng plugin đã sinh ra chúng "
         "(Hình {F:memory}): pslist (tiến trình), dlllist (DLL), handles (handle theo loại), ldrmodules (module bị ẩn khỏi danh "
         "sách nạp), malfind (vùng nhớ thực thi không gắn với tệp), psxview (tiến trình bị giấu), modules (driver), svcscan "
         "(dịch vụ) và callbacks (callback đăng ký với nhân).")
    fig("memory", "memory_sources", "Từ bản chụp RAM đến một dòng dữ liệu qua các plugin của Volatility", 13.0)
    body("Malfind, ldrmodules và psxview gắn trực tiếp với kỹ thuật của malware (tiêm mã, ẩn module, ẩn tiến trình), các plugin "
         "còn lại cho số đếm tổng quát về trạng thái máy. Sự phân biệt này quan trọng khi Chương 4 kiểm tra mô hình thực sự dựa "
         "vào nhóm đặc trưng nào.")
    R.H3("1.3.3. Ưu điểm và hạn chế")
    body("Phân tích bộ nhớ khó bị né tránh vì malware khó che giấu hoàn toàn sự tồn tại của mình trong RAM khi đang chạy, và đặc "
         "trưng rút ra là các con số có cấu trúc nên dễ đưa vào học máy. Hạn chế là mỗi bản chụp chỉ phản ánh một thời điểm, việc "
         "chụp và phân tích tốn tài nguyên, và nhiều đặc trưng là số đếm toàn máy như số tiến trình hay số dịch vụ. Các con số này "
         "thay đổi theo phần mềm được cài và theo người dùng, nên không chắc phản ánh hành vi của malware.")

    R.H2("1.4. Bài báo nghiên cứu nền")
    R.H3("1.4.1. Mục tiêu và phương pháp của bài báo")
    body("Bài báo nền là “Beyond the sandbox: Leveraging symbolic execution for evasive malware classification” của Vouvoutsis, "
         "Casino và Patsakis, Computers & Security, 2025 {C:vouvoutsis}. Mục tiêu là phân loại malware có khả năng né sandbox mà "
         "không cần chạy mẫu trong máy ảo. Các tác giả dùng symbolic execution, tức thực thi chương trình với đầu vào ở dạng ký "
         "hiệu để duyệt nhiều nhánh, kể cả nhánh chỉ chạy khi không phát hiện máy ảo, bằng framework phân tích nhị phân Angr.")
    lead("Quy trình của bài báo gồm bốn bước:")
    bullets("Thu thập tệp PE malware từ abuse.ch và 1.531 tệp benign từ một máy cài Windows 10.",
            "Gom cụm bằng TLSH để bỏ mẫu gần giống nhau, giảm từ 74.712 xuống 14.761 mẫu (giảm 80,3%).",
            "Chạy symbolic execution với giới hạn 600 giây mỗi mẫu rồi trích chuỗi lời gọi API.",
            "Phân loại bằng auto-sklearn, đánh giá bằng kiểm định chéo 5 fold và 10 fold.")
    R.H3("1.4.2. Kết quả và hạn chế của bài báo")
    body("Bài báo đạt F1 trung bình 0,93 cho lớp benign và 0,99 cho lớp malware, accuracy từ 0,984 đến 0,987; 21,7% mẫu qua mặt "
         "được sandbox thương mại Triage nhưng vẫn bị phát hiện, và SHAP cho thấy GetProcessHeap là đặc trưng quan trọng nhất. Các "
         "tác giả nêu các giới hạn: chưa xử lý tệp .NET và DLL, số đường thực thi tăng theo cấp số nhân (path explosion), một số "
         "họ ít mẫu bị nhầm với nhau, chưa kết hợp đặc trưng tĩnh. Lớp benign chỉ có 1.531 tệp nên F1 của lớp này thấp hơn rõ rệt.")

    R.H2("1.5. Phần nghiên cứu kế thừa")
    body("Bài báo nền **không dùng** CIC-MalMem-2022: dữ liệu của bài báo là chuỗi lời gọi API, còn của đề tài là đặc trưng bộ nhớ "
         "đã trích sẵn. Vì vậy đề tài không tái lập kết quả và không so sánh điểm số trực tiếp (Hình {F:paper}).")
    fig("paper", "paper_vs_project", "Quy trình của bài báo nền và quy trình của đề tài", 14.5)
    body("Phần được kế thừa là cách tổ chức thực nghiệm: luôn có baseline đơn giản trước mô hình phức tạp, đánh giá bằng kiểm định "
         "chéo với nhiều chỉ số, giải thích mô hình bằng SHAP, và chú ý loại mẫu gần trùng (bài báo dùng TLSH, đề tài gom các bản "
         "chụp của cùng một mẫu thành nhóm). Symbolic execution, Angr và auto-sklearn không áp dụng được vì đề tài không làm việc "
         "với tệp nhị phân. Bảng {T:compare} tóm tắt sự khác biệt.")
    R.table("compare", "So sánh bài báo nền và đề tài", ["Tiêu chí", "Bài báo nền (2025)", "Đề tài DT088"], [
        ["Dữ liệu", "Chuỗi lời gọi API, tự thu thập", "Đặc trưng bộ nhớ, CIC-MalMem-2022"],
        ["Quy mô", "14.761 malware, 1.531 benign", f"{num(DATA['class_balance_final']['Malware'])} dòng malware, "
                                                    f"{num(DATA['class_balance_final']['Benign'])} dòng benign"],
        ["Loại bỏ trùng lặp", "Gom cụm TLSH", "Bỏ dòng trùng, chia theo nhóm mẫu"],
        ["Mô hình", "auto-sklearn", "Logistic Regression, Random Forest, LightGBM"],
        ["Đánh giá", "CV 5 và 10 fold", "CV 10 fold theo nhóm, LOFO, bootstrap"],
        ["Kết quả", "F1 benign 0,93, malware 0,99", f"Macro-F1 từ {vn(cvm('logreg', 'macro_f1'))} đến {vn(cvm('lightgbm', 'macro_f1'))}"],
        ["Đặc trưng mạnh nhất", "GetProcessHeap", "svcscan.nservices"],
    ], [3.6, 5.6, 6.8], left_cols=(0, 1, 2), size=11)
    body("Điểm của đề tài cao hơn, nhưng do khác dữ liệu và khác đặc trưng nên không thể nói là “vượt” bài báo.")

    R.H2("1.6. Khoảng trống nghiên cứu")
    body("Trên CIC-MalMem-2022, các công trình đã công bố đều báo cáo điểm gần tuyệt đối cho bài toán hai lớp: nhóm tác giả bộ dữ "
         "liệu đạt accuracy 99,00% bằng mô hình xếp chồng {C:carrier}, Nassar đạt 99,98% với XGBoost {C:nassar}. Phần lớn dừng ở "
         "so sánh điểm số mà ít kiểm tra vì sao điểm lại cao như vậy.",
         "Arp và cộng sự chỉ ra hai sai lầm phổ biến khi dùng học máy trong an toàn thông tin là rò rỉ dữ liệu giữa tập huấn luyện "
         "và kiểm tra, và tương quan giả, khi mô hình học dấu vết của cách tạo dữ liệu thay vì bản chất bài toán {C:arp}; rò rỉ "
         "thường đến từ cách tổ chức dữ liệu mà người làm không để ý {C:kaufman}. Cả hai đều có thể xảy ra với CIC-MalMem-2022: mỗi "
         "mẫu có khoảng 10 bản chụp gần giống nhau, và hai lớp được tạo theo hai quy trình khác nhau. Khoảng trống đề tài hướng tới "
         "vì vậy là một quy trình đánh giá cẩn thận hơn chứ không phải một mô hình điểm cao hơn. Gần đây Chudasama và cộng sự cũng "
         "độc lập ghi nhận hiện tượng tương tự trên bộ dữ liệu này {C:chudasama}.")

    R.H2("1.7. Mục tiêu và câu hỏi nghiên cứu")
    R.H3("1.7.1. Mục tiêu tổng quát và mục tiêu cụ thể")
    lead("Mục tiêu tổng quát là xây dựng bộ phân loại Benign/Malware trên CIC-MalMem-2022 và đánh giá xem kết quả có đáng tin "
         "hay không. Các mục tiêu cụ thể gồm:")
    bullets("Làm sạch dữ liệu và tìm các nguồn rò rỉ giữa tập huấn luyện và tập kiểm tra.",
            "So sánh baseline tuyến tính (Logistic Regression) với hai mô hình mạnh hơn (Random Forest, LightGBM).",
            "Giải thích mô hình bằng SHAP và đo độ ổn định của lời giải thích.",
            "Làm demo, thí nghiệm leave-one-family-out, khoảng tin cậy bootstrap và kiểm tra độ nhạy.")
    R.H3("1.7.2. Phạm vi nghiên cứu")
    body("Đề tài chỉ làm bài toán hai lớp trên bảng đặc trưng đã trích sẵn của CIC-MalMem-2022; không thu thập ảnh RAM mới, không "
         "chạy mẫu malware nào và không phân loại theo họ.")
    R.H3("1.7.3. Câu hỏi nghiên cứu")
    lead("Đề tài đặt ra ba câu hỏi, được trả lời ở mục 5.2:")
    bullets("**Câu hỏi 1:** Một baseline tuyến tính đơn giản đã đủ để tách Benign và Malware chưa?",
            "**Câu hỏi 2:** Mô hình phức tạp hơn cải thiện được bao nhiêu, và khác biệt đó có ý nghĩa thống kê không?",
            "**Câu hỏi 3:** Đặc trưng quan trọng nhất phản ánh hành vi của malware hay chỉ là dấu vết của cách tạo dữ liệu?")

    chapter2(R)
    chapter3(R)
    chapter4(R)
    chapter5(R)
    back_matter(R)
    return R


# ====================================================================== CHƯƠNG 2
def chapter2(R):
    P, body, bullets, lead = R.P, R.body, R.bullets, R.lead
    fig = figure_fn(R)
    SB = SENS["shared_binaries"]
    bf = DATA["class_balance_final"]
    R.H1("CHƯƠNG 2: MÔ HÌNH NGHIÊN CỨU VÀ PHÂN\u00a0TÍCH\u00a0DỮ\u00a0LIỆU", "2")
    R.H2("2.1. Mô hình nghiên cứu")
    body("Mô hình nghiên cứu được tóm tắt ở Hình {F:model}. Đầu vào là bảng đặc trưng bộ nhớ của CIC-MalMem-2022, mỗi dòng là "
         "một bản chụp RAM với 55 cột số. Quá trình xử lý gồm làm sạch, gom các bản chụp của cùng một mẫu thành nhóm, chia 10 "
         "fold theo nhóm, huấn luyện ba mô hình, đánh giá và giải thích. Đầu ra là nhãn dự đoán, các chỉ số đánh giá, đặc trưng "
         "quan trọng và kết quả các kiểm tra bổ sung. Hệ thống không nhận ảnh RAM thô, nên kết quả chỉ nói về khả năng phân loại "
         "trên chính bộ đặc trưng này.")
    fig("model", "research_model", "Mô hình nghiên cứu của đề tài", 13.0)

    R.H2("2.2. Giới thiệu bộ dữ liệu CIC-MalMem-2022")
    body("CIC-MalMem-2022 do Canadian Institute for Cybersecurity, Đại học New Brunswick (Canada) công bố cùng bài báo của Carrier "
         "và cộng sự tại ICISSP 2022 {C:carrier}, nhằm phục vụ nghiên cứu phát hiện malware bị làm rối mã qua đặc trưng bộ nhớ "
         "(Bảng {T:dataset}).")
    R.table("dataset", "Thông tin chung về bộ dữ liệu CIC-MalMem-2022", ["Thuộc tính", "Giá trị"], [
        ["Đơn vị công bố", "Canadian Institute for Cybersecurity, University of New Brunswick"],
        ["Công trình gốc", "Carrier, Victor, Tekeoglu, Lashkari, ICISSP 2022, tr. 177–188"],
        ["Bản sử dụng trong đề tài", "Bản sao công khai bvk/CIC-MalMem-2022 trên Hugging Face, tải ngày 15/10/2026"],
        ["Mã SHA-256 của tệp", "cc7a637a174ffe797e0af0375bce3c09561f0dc8b8115c0a6292718034f5012a"],
        ["Quy mô", f"{num(DATA['n_raw_rows'])} dòng, {DATA['n_raw_features']} đặc trưng số và 3 cột nhãn"],
        ["Cân bằng lớp", f"{num(DATA['class_balance_raw']['Benign'])} Benign, {num(DATA['class_balance_raw']['Malware'])} Malware"],
        ["Các cột nhãn", "Class (Benign/Malware), Category (họ malware), Filename (tên bản chụp)"],
        ["Số họ malware", "15 họ thuộc ba nhóm Trojan, Ransomware, Spyware"],
    ], [4.6, 11.4], left_cols=(0, 1), size=11)
    body("Bảng {T:families} liệt kê số dòng và số mẫu khác nhau của từng họ sau làm sạch; số mẫu được đếm theo mã hash trong tên "
         "tệp (mục 2.4.3). Hầu hết các họ có khoảng 200 mẫu, riêng Spyware-TIBS và Trojan-Reconyc ít hơn.")
    rows = []
    for g in ("Trojan", "Ransomware", "Spyware"):
        for f in GROUP_FAM[g]:
            rows.append([g, f.split("-", 1)[1], num(FAMILIES[f]), num(len(FAMILY_HASHES[f]))])
    rows.append(["**Tổng**", "", f"**{num(bf['Malware'])}**", f"**{num(sum(len(h) for h in FAMILY_HASHES.values()))}**"])
    R.table("families", "Số dòng và số mẫu của 15 họ malware sau làm sạch", ["Nhóm", "Họ", "Số dòng", "Số mẫu (hash)"],
            rows, [3.4, 5.0, 3.6, 4.0], left_cols=(0, 1), size=10.5,
            source="tính từ results/clean_dataset.csv. Tổng 2.906 nhóm họ-hash, ứng với 2.887 hash khác nhau.")

    R.H2("2.3. Phương pháp thu thập và xây dựng dữ liệu")
    body("Cách tạo dữ liệu ảnh hưởng trực tiếp đến việc đọc kết quả, nên đề tài tóm tắt lại từ bài báo gốc {C:carrier} ở Hình "
         "{F:creation}.")
    fig("creation", "dataset_creation", "Quy trình tạo hai lớp dữ liệu của CIC-MalMem-2022 theo mô tả của bài báo gốc", 12.5)
    R.H3("2.3.1. Lớp malware và quá trình trích xuất đặc trưng")
    body("Nhóm tác giả lấy 2.916 mẫu từ VirusTotal, chạy từng mẫu trong máy ảo VirtualBox cài Windows 10 bản 64-bit với 2 GB RAM, "
         "có mở thêm các ứng dụng thông thường. Mỗi mẫu được chụp bộ nhớ 10 lần, cách nhau 15 giây, nên sinh ra khoảng 10 dòng. "
         "Mỗi bản chụp đi qua chín plugin của Volatility; bảng kết quả thô của từng plugin được rút gọn thành số đếm hoặc giá trị "
         "trung bình (tổng số tiến trình, số luồng trung bình, số dịch vụ...). Cách rút gọn giúp mọi bản chụp có cùng số cột nhưng "
         "làm mất thông tin về từng tiến trình riêng lẻ.")
    R.H3("2.3.2. Lớp benign và vai trò của SMOTE")
    body("Lớp benign được tạo bằng cách ghi lại hoạt động bình thường của người dùng với nhiều ứng dụng, sau đó **tăng số lượng "
         "bằng SMOTE** để cân bằng với lớp malware {C:carrier}; lớp này **không** phải là bản chụp của một máy Windows 10 sạch. "
         "SMOTE {C:chawla} sinh mẫu mới bằng cách nội suy giữa một mẫu thật và một láng giềng gần của nó:")
    R.equation("smote", sub(v("x"), t("mới")) + t(" = ") + sub(v("x"), v("i")) + t(" + ") + v("λ") + t("·") +
               paren(sub(v("x"), v("nn")) + t(" − ") + sub(v("x"), v("i"))) + t(",   ") + v("λ") + t(" ∈ ") + paren(t("0, 1"), "[", "]"))
    R.where("x_i là một mẫu thật; x_nn là một trong k láng giềng gần nhất của x_i trong cùng lớp;",
            "λ là số ngẫu nhiên trong [0, 1], nên mẫu mới nằm trên đoạn thẳng nối x_i và x_nn.")
    body("Bài báo gốc không cho biết có bao nhiêu bản chụp benign thật, dòng nào là dòng tổng hợp, và máy chụp benign có cùng cấu "
         "hình với máy chạy malware hay không. Ba điểm này không bổ sung được từ tệp CSV (xem mục 2.7 và 5.5).")

    R.H2("2.4. Tiền xử lý dữ liệu")
    body("Quy trình tiền xử lý (Hình {F:prep}) được cài đặt trong src/data_prep.py, kết quả tóm tắt ở Bảng {T:clean}.")
    fig("prep", "preprocessing", "Các bước tiền xử lý dữ liệu", 12.5)
    R.H3("2.4.1. Kiểm tra dữ liệu thiếu")
    body(f"Cả {DATA['n_raw_features']} cột đặc trưng đều là kiểu số, có {EXTRA['raw_missing_values']} ô thiếu và "
         f"{EXTRA['raw_infinite_values']} giá trị vô hạn, nên không cần điền giá trị. Tuy vậy {EXTRA['n_features_with_le_5_values']} "
         "đặc trưng sau làm sạch chỉ nhận không quá 5 giá trị khác nhau.")
    R.H3("2.4.2. Xử lý dòng trùng lặp và đặc trưng hằng số")
    body(f"Có {DATA['n_rows_dropped_as_duplicate']} dòng lặp lại y hệt một dòng khác trên cả 55 đặc trưng "
         f"({DATA['n_duplicate_rows_all_cols']} dòng trùng cả tên tệp), không cặp nào mâu thuẫn nhãn, nên đề tài giữ dòng đầu và "
         "loại các dòng lặp để tránh một dòng ở tập huấn luyện có bản sao ở tập kiểm tra. Ba cột pslist.nprocs64bit, handles.nport "
         "và svcscan.interactive_process_services chỉ có một giá trị nên bị loại, còn 52 đặc trưng.")
    R.H3("2.4.3. Phân tích tên tệp và xác định mã hash")
    mh = EXTRA["malware_rows_per_hash"]
    body("Filename phía malware có dạng <Họ>-<hash>-<số thứ tự>.raw, với hash là SHA-256 của mẫu. Tách hash ra thì "
         f"{num(bf['Malware'])} dòng malware chỉ đến từ {num(mh['count'])} mẫu, trung bình {vn(mh['mean'], 2)} bản chụp mỗi mẫu "
         f"(trung vị {int(mh['50%'])}, ít nhất {int(mh['min'])}, nhiều nhất {int(mh['max'])}). Các bản chụp cách nhau vài chục giây "
         "nên gần giống nhau; đây là nguồn rò rỉ lớn nhất nếu chia ngẫu nhiên theo dòng.")
    R.H3("2.4.4. Xử lý mẫu nằm ở hai họ")
    body(f"Mã nhóm ghép từ tên họ và hash cho ra {num(SB['n_family_hash_groups'])} nhóm, nhiều hơn số hash "
         f"{SB['n_family_hash_groups'] - SB['n_unique_hashes']} đơn vị, vì {SB['n_hashes_in_two_families']} mẫu ({SB['n_rows']} dòng) "
         "được xếp vào hai họ, luôn là Trojan-Emotet và một họ khác (cũng là lý do có hash tới 20 bản chụp). Hiện tượng này được "
         "Chudasama và cộng sự ghi nhận {C:chudasama}; mục 4.9 chạy lại với nhóm chỉ theo hash để đo ảnh hưởng.")
    R.H3("2.4.5. Phân tích mất cân bằng dữ liệu")
    body(f"Sau làm sạch còn {num(bf['Benign'])} dòng benign và {num(bf['Malware'])} dòng malware, tỉ lệ "
         f"{vn(bf['Benign'] / DATA['n_rows_final'] * 100, 1)}% và {vn(bf['Malware'] / DATA['n_rows_final'] * 100, 1)}% (Hình "
         "{F:balance}), nên đề tài không dùng trọng số lớp hay tăng mẫu thêm. Mất cân bằng chỉ đáng kể ở mức họ: "
         f"Spyware-Transponder có {num(FAMILIES['Spyware-Transponder'])} dòng, Spyware-TIBS có {num(FAMILIES['Spyware-TIBS'])} dòng.")
    R.table("clean", "Thống kê dữ liệu trước và sau làm sạch", ["Nội dung", "Trước", "Sau"], [
        ["Số dòng", num(DATA["n_raw_rows"]), num(DATA["n_rows_final"])],
        ["Số đặc trưng", str(DATA["n_raw_features"]), "52"],
        ["Dòng Benign", num(DATA["class_balance_raw"]["Benign"]), num(bf["Benign"])],
        ["Dòng Malware", num(DATA["class_balance_raw"]["Malware"]), num(bf["Malware"])],
        ["Dòng trùng trên 55 đặc trưng", str(DATA["n_rows_dropped_as_duplicate"]), "0"],
        ["Cột chỉ có một giá trị", "3", "0"],
        ["Số mẫu malware (hash)", "", num(SB["n_unique_hashes"])],
        ["Số nhóm dùng khi chia dữ liệu", "", num(DATA["n_groups_final"])],
    ], [8.0, 4.0, 4.0], size=11, source="results/data_report.json, results/sensitivity_checks.json.")

    fig("balance", "class_balance", "Số dòng của hai lớp trước và sau làm sạch", 7.5)

    R.H2("2.5. Phân tích khám phá dữ liệu")
    R.H3("2.5.1. Phân bố hai lớp và 15 họ malware")
    body(f"Số dòng của các họ khá đều (Hình {{F:family}}), từ {num(FAMILIES['Spyware-TIBS'])} dòng của Spyware-TIBS đến "
         f"{num(FAMILIES['Spyware-Transponder'])} dòng của Spyware-Transponder; ba nhóm Trojan, Ransomware, Spyware có "
         f"{num(GROUP_ROWS['Trojan'])}, {num(GROUP_ROWS['Ransomware'])} và {num(GROUP_ROWS['Spyware'])} dòng. Không có họ nào quá "
         "nhỏ nên thí nghiệm loại từng họ ở Chương 4 có đủ dữ liệu kiểm tra.")
    fig("family", "family", "Số dòng của 15 họ malware sau làm sạch, tô màu theo nhóm", 10.0, folder="final")
    R.H3("2.5.2. So sánh đặc trưng giữa Benign và Malware")
    feats = ["svcscan.nservices", "svcscan.kernel_drivers", "svcscan.shared_process_services", "handles.avg_handles_per_proc",
             "dlllist.avg_dlls_per_proc", "pslist.avg_threads", "callbacks.ncallbacks", "malfind.ninjections",
             "ldrmodules.not_in_load", "psxview.not_in_pslist"]

    def q3(f, c):
        d = 0 if all(float(x).is_integer() for x in Q[f][c]) else 1
        lo, med, hi = Q[f][c]
        return f"{vn(med, d)} [{vn(lo, d)}; {vn(hi, d)}]"
    body("Bảng {T:quart} so sánh tứ phân vị của mười đặc trưng tiêu biểu giữa hai lớp, Hình {F:box} vẽ phân bố của sáu đặc "
         "trưng trong số đó.")
    R.table("quart", "Trung vị [Q1; Q3] của một số đặc trưng ở hai lớp", ["Đặc trưng", "Benign", "Malware", "AUROC"],
            [[f, q3(f, "Benign"), q3(f, "Malware"), vn(AU[f], 3)] for f in feats], [6.2, 3.7, 3.7, 2.4], size=10.5,
            source="tính từ results/clean_dataset.csv; AUROC theo quy ước giá trị cao nghiêng về malware.")
    fig("box", "feature_box", "Phân bố của sáu đặc trưng ở hai lớp (hộp là khoảng Q1–Q3, không vẽ điểm ngoại lai)", 11.5)
    body("Ở nhóm svcscan, khoảng tứ phân vị gần như co lại thành một điểm: malware có đúng 389 dịch vụ ở cả Q1, trung vị và Q3, "
         "benign có 392 đến 395; số driver là 221 ở malware và 222 ở benign. Hai lớp chỉ cách nhau một hai đơn vị nhưng gần như "
         "không chồng lấp. Số handle và DLL trung bình mỗi tiến trình ở benign cao hơn malware khoảng 25 đến 40%, cũng gần như "
         "tách rời.",
         "Ngược với kỳ vọng, hai đặc trưng gắn với kỹ thuật của malware lại cao hơn ở benign: số vùng nghi tiêm mã "
         "(malfind.ninjections) và số module không có trong danh sách nạp (ldrmodules.not_in_load, trung vị 74 so với 46). Chỉ "
         "psxview.not_in_pslist nghiêng nhẹ về malware như lý thuyết, nhưng khả năng phân biệt rất thấp.")
    R.H3("2.5.3. Phát hiện các dấu hiệu bất thường")
    pg = EXTRA["per_group"]
    body("Đề tài tính AUROC khi dùng riêng từng đặc trưng để phân biệt hai lớp (0,5 là không phân biệt, càng gần 0 hoặc 1 càng "
         "tách rõ), kết quả ở Hình {F:auroc}; danh sách đầy đủ ở Phụ lục B. Có tới "
         f"{EXTRA['n_features_separation_ge_0.9']} trên 52 đặc trưng, nếu dùng riêng, đạt AUROC ≥ 0,9 hoặc ≤ 0,1, trong đó "
         f"{EXTRA['n_features_separation_ge_0.99']} vượt mức 0,99. Các đặc trưng này tập trung ở handles "
         f"({pg['handles']['n_sep_0.9']}/{pg['handles']['n']}), ldrmodules ({pg['ldrmodules']['n_sep_0.9']}/{pg['ldrmodules']['n']}), "
         f"svcscan ({pg['svcscan']['n_sep_0.9']}/{pg['svcscan']['n']}) và dlllist ({pg['dlllist']['n_sep_0.9']}/{pg['dlllist']['n']}), "
         "còn không đặc trưng nào của psxview hay malfind đạt mức này.")
    fig("auroc", "auroc_groups", "AUROC của từng đặc trưng khi dùng riêng, theo nhóm plugin (đỏ: malfind và ldrmodules)", 11.0)
    body("Trong thực tế hiếm khi một con số đơn lẻ như tổng số dịch vụ của máy lại tách được hai lớp gần như hoàn toàn. Việc nhiều "
         "số đếm toàn máy cùng tách rõ, còn đặc trưng phản ánh kỹ thuật ẩn mình thì không, là dấu hiệu đầu tiên cho thấy hai lớp "
         "khác nhau ở trạng thái máy lúc chụp.")

    R.H2("2.6. Chia dữ liệu")
    lo_te = EXTRA["n_test_per_fold"][0]
    lo_tr = EXTRA["n_train_per_fold"][0]
    body("Đề tài dùng StratifiedGroupKFold của scikit-learn {C:sklearn} với 10 fold, có xáo trộn và seed cố định 42: tỉ lệ hai lớp ở "
         f"mỗi fold gần bằng tỉ lệ chung, và mọi dòng cùng nhóm luôn nằm trọn ở một phía. Có {num(DATA['n_groups_final'])} nhóm, gồm "
         f"{num(SB['n_family_hash_groups'])} nhóm malware và {num(bf['Benign'])} nhóm benign (mỗi dòng benign là một nhóm vì không có "
         f"mã mẫu). Mỗi lượt có khoảng {num(lo_tr)} dòng huấn luyện và {num(lo_te)} dòng kiểm tra.",
         "Hình {F:split} minh hoạ lý do chia theo nhóm: nếu chia theo dòng, vài bản chụp của mẫu A ở tập kiểm tra có bản chụp gần "
         "giống hệt ở tập huấn luyện, mô hình chỉ cần nhớ mẫu là đoán đúng. Các cột Class, Category, Filename và mã nhóm không đưa "
         "vào mô hình, và cả ba mô hình dùng chung 10 fold để phép so sánh theo cặp ở mục 4.8 hợp lệ.")

    fig("split", "split_scheme", "Chia theo dòng và chia theo nhóm (hình minh hoạ, số ô không phải số liệu thật)", 11.5)

    R.H2("2.7. Các vấn đề về chất lượng dữ liệu")
    body("Bảng {T:quality} tổng hợp các vấn đề phát hiện được và cách xử lý. Vấn đề thứ tư quan trọng nhất về diễn giải: nếu máy "
         "chụp benign và máy chạy malware khác nhau về cấu hình hay số phần mềm cài sẵn, số dịch vụ và số driver sẽ khác nhau giữa "
         "hai lớp ngay cả khi malware không làm gì đến chúng. Mô hình học được khác biệt đó vẫn đạt điểm cao nhưng không có nghĩa "
         "là nhận ra được malware.")
    R.table("quality", "Các vấn đề về chất lượng dữ liệu và cách xử lý", ["Vấn đề", "Ảnh hưởng", "Cách xử lý"], [
        ["Khoảng 10 bản chụp cho mỗi mẫu malware", "Rò rỉ giữa tập huấn luyện và kiểm tra, điểm cao giả tạo",
         "Chia theo nhóm mẫu (StratifiedGroupKFold)"],
        ["19 mẫu nằm ở hai họ (366 dòng)", "Một phần nhỏ mẫu có thể lọt vào cả hai phía", "Chạy lại với nhóm chỉ theo hash (mục 4.9)"],
        ["Benign không có mã mẫu, có dòng sinh bằng SMOTE", "Dòng tổng hợp và dòng gốc có thể ở hai tập khác nhau",
         "Không khắc phục được, ghi nhận là hạn chế"],
        ["Hai lớp được tạo theo hai quy trình khác nhau", "Mô hình có thể học trạng thái máy thay vì hành vi malware",
         "SHAP, ablation, LOFO, mô hình một ngưỡng (Chương 4)"],
        ["569 dòng trùng và 3 cột hằng số", "Rò rỉ trực tiếp, cột không có thông tin", "Loại bỏ trước khi chia"],
    ], [4.6, 5.8, 5.6], left_cols=(0, 1, 2), size=10.5)


# ====================================================================== CHƯƠNG 3
def chapter3(R):
    P, body, bullets, lead = R.P, R.body, R.bullets, R.lead
    fig = figure_fn(R)
    R.H1("CHƯƠNG 3: THIẾT KẾ HỆ THỐNG VÀ PHƯƠNG PHÁP", "3")
    R.H2("3.1. Kiến trúc tổng thể")
    body("Hệ thống gồm các script Python độc lập; mỗi script đọc dữ liệu hoặc kết quả của bước trước và ghi kết quả vào thư mục "
         "results (Hình {F:arch}): tiền xử lý, ba mô hình với seed 42, kiểm định chéo 10 fold, các script kiểm tra độ tin cậy, demo, "
         "và cuối cùng là vẽ hình, dựng báo cáo thẳng từ tệp kết quả; chạy lại từ đầu cho cùng kết quả (Phụ lục C).")
    fig("arch", "architecture", "Kiến trúc tổng thể của hệ thống thực nghiệm", 11.0)

    R.H2("3.2. Các đặc trưng đầu vào")
    body("52 đặc trưng sau làm sạch chia thành chín nhóm theo plugin (Bảng {T:featgroups}), gồm hai loại: số đếm về trạng thái "
         "chung của máy (tiến trình, handle, DLL, dịch vụ, driver, callback) và đặc trưng gắn với kỹ thuật ẩn mình của malware "
         "(ldrmodules, malfind, psxview).")
    G = [("pslist", "Danh sách tiến trình", "nproc, nppid, avg_threads, avg_handlers"),
         ("dlllist", "DLL được nạp vào tiến trình", "ndlls, avg_dlls_per_proc"),
         ("handles", "Handle đang mở theo loại", "nhandles, avg_handles_per_proc, nfile, nevent, nkey, nmutant, …"),
         ("ldrmodules", "Module vắng mặt trong ba danh sách nạp", "not_in_load, not_in_init, not_in_mem và bản trung bình"),
         ("malfind", "Vùng nhớ thực thi nghi bị tiêm mã", "ninjections, commitCharge, protection, uniqueInjections"),
         ("psxview", "Tiến trình vắng mặt ở các nguồn đối chiếu", "not_in_pslist, not_in_eprocess_pool, … và bản trung bình"),
         ("modules", "Driver nạp vào nhân", "nmodules"),
         ("svcscan", "Dịch vụ và driver đăng ký", "nservices, kernel_drivers, fs_drivers, process_services, …"),
         ("callbacks", "Callback đăng ký với nhân", "ncallbacks, nanonymous, ngeneric")]
    R.table("featgroups", "Chín nhóm đặc trưng sau làm sạch", ["Nhóm", "Số đặc trưng", "Nội dung", "Ví dụ"],
            [[g, str(EXTRA["per_group"][g]["n"]), d, e] for g, d, e in G], [2.4, 2.2, 5.2, 6.2], left_cols=(0, 2, 3), size=10.5)
    body("Thang đo của các đặc trưng chênh nhau nhiều bậc, từ vài đơn vị đến vài chục nghìn. Với Logistic Regression, mỗi đặc trưng "
         "được chuẩn hoá theo công thức ({E:zscore}), trong đó trung bình và độ lệch chuẩn chỉ tính trên tập huấn luyện của từng fold. "
         "Hai mô hình cây không cần chuẩn hoá vì phép chia chỉ phụ thuộc vào thứ tự giá trị.")
    R.equation("zscore", sub(v("z"), v("j")) + t(" = ") + frac(sub(v("x"), v("j")) + t(" − ") + sub(v("μ"), v("j")), sub(v("s"), v("j"))))
    R.where("x_j là giá trị đặc trưng j; μ_j và s_j là trung bình và độ lệch chuẩn của đặc trưng j trên tập huấn luyện.")

    R.H2("3.3. Mô hình Logistic Regression")
    R.H3("3.3.1. Khái niệm và nguyên lý hoạt động")
    body("Logistic Regression là mô hình tuyến tính cho phân loại hai lớp {C:hastie}: tính tổ hợp tuyến tính của các đặc trưng rồi "
         "đưa qua hàm sigmoid để được xác suất thuộc lớp dương (Malware).")
    R.equation("linear", v("z") + t(" = ") + sup(v("w"), t("T")) + v("x") + t(" + ") + v("b") + t(" = ") +
               nary("∑", v("j") + t("=1"), v("d"), sub(v("w"), v("j")) + sub(v("x"), v("j"))) + t(" + ") + v("b"))
    R.equation("sigmoid", hat(v("p")) + t(" = ") + v("σ") + paren(v("z")) + t(" = ") +
               frac(t("1"), t("1 + ") + sup(t("e"), t("−") + v("z"))))
    R.where("x là vectơ d = 52 đặc trưng đã chuẩn hoá; w là vectơ trọng số, b là hệ số chặn;",
            "p̂ là xác suất của lớp Malware; mẫu được dự đoán là Malware khi p̂ ≥ 0,5.")
    R.H3("3.3.2. Hàm mất mát")
    body("Tham số được tìm bằng cách cực tiểu hoá hàm mất mát logistic có điều chuẩn L2; với nhãn y_i ∈ {−1, +1}, dạng scikit-learn "
         "sử dụng là {C:sklearn}:")
    R.equation("logloss", sub(t("min"), v("w") + t(",") + v("b")) + t("  ") + frac(t("1"), t("2")) +
               sup(paren(v("w"), "‖", "‖"), t("2")) + t(" + ") + v("C") +
               nary("∑", v("i") + t("=1"), v("n"), t("log") + paren(t("1 + ") + sup(t("e"), t("−") + sub(v("y"), v("i")) +
                    paren(sup(v("w"), t("T")) + sub(v("x"), v("i")) + t(" + ") + v("b"))))))
    R.where("n là số dòng huấn luyện; C = 1 (mặc định) là nghịch đảo mức điều chuẩn; ½‖w‖² phạt trọng số lớn, giúp mô hình ổn "
            "định khi các đặc trưng tương quan. Bài toán được giải bằng lbfgs với tối đa 2.000 vòng lặp.")
    R.H3("3.3.3. Ưu điểm, hạn chế và vai trò baseline")
    body("Logistic Regression huấn luyện nhanh, ít tham số, cho xác suất có ý nghĩa và dễ giải thích qua trọng số. Hạn chế là ranh "
         "giới quyết định là một siêu phẳng nên không nắm được tương tác giữa các đặc trưng. Chính vì đơn giản nên nó là baseline "
         "phù hợp: nếu mô hình tuyến tính không tinh chỉnh đã gần điểm tối đa thì phần hơn của mô hình phức tạp sẽ rất nhỏ.")

    R.H2("3.4. Mô hình Random Forest")
    R.H3("3.4.1. Cây quyết định và chỉ số Gini")
    body("Cây quyết định chia không gian đặc trưng bằng chuỗi câu hỏi “x_j ≤ ngưỡng”, ở mỗi nút chọn đặc trưng và ngưỡng làm giảm "
         "độ không thuần nhất nhiều nhất, đo bằng chỉ số Gini:")
    R.equation("gini", v("G") + paren(v("S")) + t(" = 1 − ") + nary("∑", v("k") + t("=1"), v("K"), sup(sub(v("p"), v("k")), t("2"))))
    R.where("S là tập mẫu tại nút, K = 2 là số lớp, p_k là tỉ lệ mẫu lớp k trong S; G = 0 khi nút chỉ chứa một lớp.")
    R.H3("3.4.2. Nguyên lý bagging và tổng hợp dự đoán")
    body("Random Forest {C:breiman} huấn luyện nhiều cây trên các mẫu bootstrap khác nhau (bagging), và ở mỗi nút chỉ xét một tập "
         "con ngẫu nhiên các đặc trưng (mặc định căn bậc hai số đặc trưng). Hai nguồn ngẫu nhiên làm các cây ít tương quan nên "
         "trung bình của chúng có phương sai nhỏ hơn một cây đơn lẻ. Dự đoán là trung bình xác suất của B cây:")
    R.equation("rfvote", hat(v("p")) + paren(v("x")) + t(" = ") + frac(t("1"), v("B")) +
               nary("∑", v("b") + t("=1"), v("B"), sub(v("p"), v("b")) + paren(v("x"))))
    R.where("B = 300 là số cây; p_b(x) là tỉ lệ mẫu Malware trong lá mà x rơi vào ở cây thứ b.")
    R.H3("3.4.3. Cấu hình, ưu điểm và hạn chế")
    body("Đề tài dùng 300 cây, không giới hạn độ sâu, mỗi lá ít nhất 2 mẫu. Random Forest mạnh với dữ liệu dạng bảng và ít nhạy với "
         "siêu tham số, nhưng mô hình lớn, huấn luyện chậm nhất trong ba mô hình và khó diễn giải từng quyết định.")

    R.H2("3.5. Mô hình LightGBM")
    R.H3("3.5.1. Nguyên lý gradient boosting")
    body("Boosting xây các cây nối tiếp nhau, cây sau học phần sai số mà các cây trước để lại {C:friedman}:")
    R.equation("boost", sub(v("F"), v("m")) + paren(v("x")) + t(" = ") + sub(v("F"), v("m") + t("−1")) + paren(v("x")) + t(" + ") +
               v("η") + t("·") + sub(v("h"), v("m")) + paren(v("x")) + t(",    ") + hat(v("p")) + t(" = ") +
               v("σ") + paren(sub(v("F"), v("M")) + paren(v("x"))))
    R.where("h_m là cây thứ m, khớp theo gradient của log-loss; η = 0,05 là tốc độ học, M = 400 là số cây; σ là hàm ({E:sigmoid}).")
    R.H3("3.5.2. Cách xây dựng cây")
    body("Với log-loss, mỗi mẫu có gradient bậc một g_i = p̂_i − y_i và bậc hai h_i = p̂_i(1 − p̂_i). Độ lợi khi chia một lá thành "
         "nhánh trái (L) và phải (R) là:")
    G_ = lambda s: sup(sub(v("G"), s), t("2"))
    R.equation("gain", t("Gain = ") + frac(t("1"), t("2")) + paren(
        frac(G_(v("L")), sub(v("H"), v("L")) + t(" + ") + v("λ")) + t(" + ") + frac(G_(v("R")), sub(v("H"), v("R")) + t(" + ") + v("λ")) +
        t(" − ") + frac(sup(paren(sub(v("G"), v("L")) + t(" + ") + sub(v("G"), v("R"))), t("2")),
                        sub(v("H"), v("L")) + t(" + ") + sub(v("H"), v("R")) + t(" + ") + v("λ")), "[", "]"))
    R.where("G, H là tổng g_i, h_i của các mẫu trong mỗi nhánh; λ là hệ số điều chuẩn L2 của lá (mặc định 0).")
    body("LightGBM {C:ke} tăng tốc bằng cách gom giá trị đặc trưng vào histogram, phát triển cây theo lá (chọn lá có độ lợi lớn "
         "nhất, giới hạn bởi num_leaves), lấy mẫu theo gradient (GOSS) và gộp đặc trưng thưa (EFB).")
    R.H3("3.5.3. Cấu hình thực nghiệm, ưu điểm và hạn chế")
    body("Đề tài dùng 400 cây, num_leaves = 31, learning_rate = 0,05, colsample_bytree = 0,8 và subsample = 0,8. LightGBM chỉ lấy "
         "mẫu dòng khi subsample_freq > 0, mà đề tài để mặc định là 0, nên thực tế mỗi cây vẫn dùng toàn bộ dòng. Đề tài không dò "
         "siêu tham số vì cấu hình ban đầu đã gần điểm tối đa. LightGBM nhanh, thường chính xác nhất trên dữ liệu bảng và tính "
         "SHAP chính xác nhờ cấu trúc cây, nên được chọn làm mô hình chính để giải thích; hạn chế là nhiều siêu tham số và dễ quá "
         "khớp nếu thiếu tập kiểm tra phù hợp. Hình {F:schema} và Bảng {T:config} tóm tắt ba mô hình.")
    fig("schema", "models_schema", "Sơ đồ nguyên lý của ba mô hình", 11.5)
    R.table("config", "Cấu hình ba mô hình trong thực nghiệm", ["Mô hình", "Vai trò", "Cấu hình"], [
        ["Logistic Regression", "Baseline", "StandardScaler; L2, C = 1; solver lbfgs; max_iter = 2000"],
        ["Random Forest", "Biến thể 1", "300 cây; max_depth = None; min_samples_leaf = 2; Gini"],
        ["LightGBM", "Biến thể 2, dùng cho SHAP",
         "400 cây; num_leaves = 31; learning_rate = 0,05; colsample_bytree = 0,8; subsample = 0,8 (không hiệu lực)"],
    ], [3.8, 3.6, 8.6], left_cols=(0, 1, 2), size=11, source="src/modeling.py; seed 42 cho cả ba mô hình.")

    R.H2("3.6. Phương pháp giải thích mô hình SHAP")
    R.H3("3.6.1. Giá trị Shapley")
    body("SHAP {C:lundberg2017} chia phần chênh lệch giữa một dự đoán và giá trị trung bình cho từng đặc trưng theo giá trị Shapley "
         "của lý thuyết trò chơi hợp tác {C:shapley}: đóng góp của đặc trưng j là mức thay đổi trung bình của dự đoán khi thêm j "
         "vào mọi tập con có thể.")
    R.equation("shapley", sub(v("φ"), v("j")) + t(" = ") + nary("∑", v("S") + t(" ⊆ ") + v("F") + t(" \\ ") + paren(v("j"), "{", "}"), "",
               frac(paren(v("S"), "|", "|") + t("! ") + paren(paren(v("F"), "|", "|") + t(" − ") + paren(v("S"), "|", "|") + t(" − 1")) + t("!"),
                    paren(v("F"), "|", "|") + t("!")) +
               paren(sub(v("f"), v("S") + t(" ∪ ") + paren(v("j"), "{", "}")) + paren(v("x")) + t(" − ") + sub(v("f"), v("S")) + paren(v("x")), "[", "]")))
    R.equation("additive", v("f") + paren(v("x")) + t(" = ") + sub(v("φ"), t("0")) + t(" + ") +
               nary("∑", v("j") + t("=1"), t("52"), sub(v("φ"), v("j"))))
    R.where("F là tập 52 đặc trưng, S là tập con không chứa j; f_S(x) là dự đoán khi chỉ biết các đặc trưng trong S;",
            "φ_0 là đầu ra trung bình trên dữ liệu nền. Với LightGBM, f(x) là log-odds nên φ_j > 0 đẩy về Malware, φ_j < 0 về Benign.")
    R.H3("3.6.2. TreeExplainer và mức quan trọng toàn cục")
    body("Tính trực tiếp công thức ({E:shapley}) cần duyệt 2⁵² tập con; TreeExplainer {C:lundberg2020} khai thác cấu trúc cây để tính "
         "chính xác trong thời gian đa thức. Mức quan trọng toàn cục của đặc trưng j là trung bình |SHAP| trên tập kiểm tra:")
    R.equation("meanabs", sub(v("I"), v("j")) + t(" = ") + frac(t("1"), v("n")) +
               nary("∑", v("i") + t("=1"), v("n"), paren(sup(sub(v("φ"), v("j")), paren(v("i"))), "|", "|")))
    R.H3("3.6.3. Phân tích độ ổn định của thứ hạng đặc trưng")
    body("Đề tài chia dữ liệu thành 5 fold theo nhóm, huấn luyện lại LightGBM ở mỗi fold, xếp hạng 52 đặc trưng theo I_j rồi tính "
         "tương quan hạng Spearman giữa mọi cặp fold. Các tập huấn luyện có phần lớn dữ liệu chung nên hệ số có thể cao hơn so với "
         "khi dùng các tập tách biệt.")
    R.equation("spearman", v("ρ") + t(" = 1 − ") + frac(t("6") + nary("∑", v("j") + t("=1"), v("d"), sup(sub(v("r"), v("j")), t("2"))),
                                                       v("d") + paren(sup(v("d"), t("2")) + t(" − 1"))))
    R.where("r_j là chênh lệch thứ hạng của đặc trưng j giữa hai fold, d = 52.")

    R.H2("3.7. Phương pháp Ablation Study")
    body("Ablation bỏ một nhóm đặc trưng rồi so sánh kết quả để đo đóng góp của nhóm đó. Đề tài thử hai cấu hình với "
         "LightGBM trên 5 fold theo nhóm: **chỉ giữ 15 đặc trưng** có trung bình |SHAP| cao nhất, và **bỏ cả nhóm svcscan** (6 đặc "
         "trưng, có svcscan.nservices), rồi so với LightGBM đầy đủ trên cùng 5 fold. 15 đặc trưng được chọn bằng SHAP trên chính dữ "
         "liệu đang đánh giá nên cấu hình thứ nhất có thể lạc quan hơn thực tế.")

    R.H2("3.8. Các thí nghiệm bổ sung")
    body("Bốn thí nghiệm bổ sung ở cuối kỳ được tóm tắt trong Bảng {T:extra}. Trong LOFO, phần benign kiểm tra là 20% số dòng benign "
         f"({num(N_BENIGN_LOFO)} dòng) chọn ngẫu nhiên một lần và giữ cố định cho mọi họ. Mô hình một ngưỡng là cây quyết định độ "
         "sâu 1, chỉ được dùng đúng một phép so sánh trên một đặc trưng tuỳ chọn.")
    R.table("extra", "Các thí nghiệm bổ sung ở cuối kỳ", ["Thí nghiệm", "Mục đích", "Cách thực hiện", "Tệp kết quả"], [
        ["Demo dự đoán", "Minh hoạ dự đoán và lời giải thích cho một mẫu", "Huấn luyện LightGBM trên một fold, in 5 giá trị SHAP "
         "lớn nhất của một dòng malware", "demo_output.txt"],
        ["Leave-one-family-out", "Mô phỏng gặp họ malware chưa từng thấy", "Bỏ một họ khỏi tập huấn luyện, kiểm tra trên họ đó",
         "lofo_*.csv, .json"],
        ["Bootstrap", "Đo độ chắc chắn của chênh lệch giữa các mô hình", "Lấy mẫu lại 10 fold có hoàn lại, 10.000 lần, theo cặp",
         "bootstrap_ci.json"],
        ["Kiểm tra độ nhạy", "Xem kết luận có phụ thuộc cách chia và một đặc trưng không", "Nhóm theo hash, bỏ mẫu hai họ, "
         "mô hình một ngưỡng, chiều đặc trưng", "sensitivity_*.json, .csv"],
    ], [3.2, 4.2, 5.4, 3.2], left_cols=(0, 1, 2, 3), size=10.5)

    R.H2("3.9. Các chỉ số đánh giá")
    body("Các chỉ số đều xuất phát từ ma trận nhầm lẫn (Bảng {T:cm}) với Malware là lớp dương.")
    R.table("cm", "Ma trận nhầm lẫn của bài toán hai lớp", ["", "Dự đoán Benign", "Dự đoán Malware"], [
        ["**Thực tế Benign**", "TN (âm tính thật)", "FP (báo nhầm)"],
        ["**Thực tế Malware**", "FN (bỏ sót)", "TP (phát hiện đúng)"],
    ], [5.0, 5.5, 5.5], left_cols=(0,), size=11)
    R.equation("acc", t("Accuracy = ") + frac(t("TP + TN"), t("TP + TN + FP + FN")))
    R.equation("prec", t("Precision = ") + frac(t("TP"), t("TP + FP")) + t(",      ") + t("Recall = ") + frac(t("TP"), t("TP + FN")))
    R.equation("f1", sub(t("F"), t("1")) + t(" = 2 · ") + frac(t("Precision · Recall"), t("Precision + Recall")))
    R.equation("macro", t("Macro-") + sub(t("F"), t("1")) + t(" = ") + frac(t("1"), t("2")) +
               paren(sub(t("F"), t("1,Benign")) + t(" + ") + sub(t("F"), t("1,Malware"))) + t(",      ") +
               t("FPR = ") + frac(t("FP"), t("FP + TN")))
    body("Precision cho biết bao nhiêu cảnh báo là đúng, recall cho biết bao nhiêu malware được phát hiện, F1 là trung bình điều "
         "hoà của hai chỉ số; cả ba cũng được tính cho lớp Benign. **Macro-F1** là chỉ số chính vì coi hai lớp quan trọng như nhau; đi kèm là **FPR**, "
         "tỉ lệ máy sạch bị báo nhầm, vì FPR cao khiến người quản trị dần bỏ qua cả cảnh báo đúng. Độ chắc chắn của các chỉ số được "
         "đo bằng khoảng tin cậy 95% theo phân vị bootstrap {C:efron}:")
    R.equation("boot", t("KTC 95% = ") + paren(sup(sub(hat(v("θ")), t("(2,5%)")), t("*")) + t(" ; ") +
                                              sup(sub(hat(v("θ")), t("(97,5%)")), t("*")), "[", "]") + t(",     ") +
               sup(hat(v("θ")), t("*")) + t(" = ") + frac(t("1"), t("10")) +
               nary("∑", v("k") + t("=1"), t("10"), paren(sub(v("m"), t("A,") + sub(v("f"), v("k"))) + t(" − ") + sub(v("m"), t("B,") + sub(v("f"), v("k"))))))
    R.where("f_1, …, f_10 là 10 fold lấy có hoàn lại trong một lần lặp; m_A,f và m_B,f là chỉ số của mô hình A và B trên fold f "
            "(khi tính KTC cho một mô hình thì bỏ số hạng của B); θ̂* lặp 10.000 lần rồi lấy phân vị 2,5% và 97,5%.")
    body("Nếu khoảng tin cậy của hiệu số không chứa 0 thì khác biệt được coi là có ý nghĩa ở mức 5%; với 10 fold dùng chung phần lớn "
         "dữ liệu huấn luyện, khoảng này chỉ là ước lượng gần đúng.")

    R.H2("3.10. Quy trình huấn luyện và kiểm thử")
    body("Hình {F:protocol} tóm tắt giao thức chung cho ba mô hình.")
    fig("protocol", "protocol", "Giao thức huấn luyện và kiểm thử với kiểm định chéo 10 fold theo nhóm", 14.0)
    bullets("**Tiền xử lý và chia dữ liệu:** bỏ dòng trùng, cột hằng số, tạo mã nhóm; StratifiedGroupKFold 10 fold, seed 42, cùng "
            "một cách chia cho cả ba mô hình.",
            "**Huấn luyện:** mỗi lượt huấn luyện lại từ đầu trên 9 fold; StandardScaler nằm trong pipeline nên chỉ học từ 9 fold này.",
            "**Dự đoán và đánh giá:** dự đoán fold còn lại, tính accuracy, macro-F1, F1, precision, recall theo lớp, FPR và thời gian.",
            "**Tổng hợp và lưu kết quả:** báo cáo trung bình ± độ lệch chuẩn trên 10 fold, không chọn fold tốt nhất; ghi ra results "
            "dưới dạng JSON và CSV.",
            "**Giải thích và kiểm tra:** SHAP, ablation, LOFO, bootstrap và kiểm tra độ nhạy chạy bằng các script riêng.")


# ====================================================================== CHƯƠNG 4
LOFO_ROWS = list(csv.DictReader(open(RES / "lofo_per_family.csv", encoding="utf-8")))
ONE_ROWS = {r["family"]: r for r in csv.DictReader(open(RES / "sensitivity_lofo.csv", encoding="utf-8"))
            if r["model"] == "one_threshold"}
N_FULL = {m: sum(float(r["family_recall"]) == 1.0 for r in LOFO_ROWS if r["model"] == m) for m, _ in MODELS}
N_BENIGN_LOFO = int(LOFO_ROWS[0]["n_benign_test"])


def chapter4(R):
    P, body, bullets, lead = R.P, R.body, R.bullets, R.lead
    fig = figure_fn(R)
    tf, tp = EXTRA["fit_seconds_mean"], EXTRA["predict_seconds_mean"]
    R.H1("CHƯƠNG 4: KẾT QUẢ THỰC NGHIỆM VÀ PHÂN TÍCH", "4")
    R.H2("4.1. Môi trường thực nghiệm")
    body("Các thực nghiệm chạy trên máy tính cá nhân, không dùng GPU (Bảng {T:env}). Phiên bản thư viện là phiên bản đang cài trên "
         "máy khi viết báo cáo; requirements.txt chỉ quy định phiên bản tối thiểu.")
    R.table("env", "Môi trường thực nghiệm", ["Thành phần", "Cấu hình"], [
        ["Bộ xử lý", "Intel Core i5-10210U, 1,60 GHz, 4 nhân 8 luồng"],
        ["Bộ nhớ", "7,7 GB RAM"],
        ["Hệ điều hành", "Windows 10 IoT Enterprise LTSC 2021, 64-bit"],
        ["Ngôn ngữ", "Python 3.14.7"],
        ["Thư viện học máy", "scikit-learn 1.9.1, LightGBM 4.7.0, SHAP 0.53.0"],
        ["Xử lý dữ liệu và vẽ hình", "pandas 3.0.6, NumPy 2.5.4, Matplotlib 3.11.2"],
        ["Cấu hình chạy", "Seed 42 cho mọi bước; Random Forest và LightGBM dùng mọi nhân (n_jobs = −1)"],
    ], [5.0, 11.0], left_cols=(0, 1), size=11)

    R.H2("4.2. Kết quả kiểm định chéo 10-fold")

    def row(label, metric, d=4, scale=1):
        return [label] + [pm(CV[m][metric]["mean"] * scale, CV[m][metric]["std"] * scale, d) for m, _ in MODELS]
    body("Bảng {T:cv} trình bày kết quả của ba mô hình trên 10 fold theo nhóm (trung bình ± độ lệch chuẩn).")
    R.table("cv", "Kết quả kiểm định chéo 10 fold theo nhóm", ["Chỉ số"] + [n for _, n in MODELS], [
        row("Accuracy", "accuracy"), row("Macro-F1", "macro_f1"), row("F1 lớp Benign", "f1_benign"),
        row("F1 lớp Malware", "f1_malware"), row("Precision lớp Malware", "precision_malware"),
        row("Recall lớp Benign", "recall_benign"), row("Recall lớp Malware", "recall_malware"),
        row("FPR (%)", "fpr", 3, 100),
    ], [4.6, 3.8, 3.8, 3.8], size=11, bold_rows=(1,), source="results/cv_summary.json.")
    R.H3("4.2.1. So sánh macro-F1")
    body(f"Cả ba mô hình đều có macro-F1 trên 0,998: Logistic Regression {vn(cvm('logreg', 'macro_f1'))}, Random Forest và LightGBM "
         f"cùng làm tròn thành {vn(cvm('lightgbm', 'macro_f1'))}. Trên Hình {{F:folds}}, các fold của Logistic Regression trải rộng "
         "hơn và đều nằm dưới hai mô hình cây, còn hai mô hình cây đạt 1,0000 ở nhiều fold.")
    fig("folds", "models", "Macro-F1 và FPR của từng fold. Mỗi chấm là một fold, vạch ngang là trung bình", 12.5, folder="final")
    R.H3("4.2.2. So sánh recall và FPR")
    body(f"Recall lớp Malware là {vn(cvm('logreg', 'recall_malware'))}, {vn(cvm('random_forest', 'recall_malware'))} và "
         f"{vn(cvm('lightgbm', 'recall_malware'))}, tức cả ba đều bỏ sót rất ít malware. Khác biệt rõ nhất là FPR: "
         f"{pct(cvm('logreg', 'fpr'))}, {pct(cvm('random_forest', 'fpr'))} và {pct(cvm('lightgbm', 'fpr'))}; cứ 100.000 bản chụp "
         f"benign thì Logistic Regression báo nhầm khoảng {FPR100K['logreg']:.0f}, Random Forest khoảng "
         f"{FPR100K['random_forest']:.0f} và LightGBM khoảng {FPR100K['lightgbm']:.0f}.")
    R.H3("4.2.3. So sánh thời gian huấn luyện")
    R.table("time", "Thời gian huấn luyện và dự đoán trung bình mỗi fold",
            ["Mô hình", "Huấn luyện (giây)", "Dự đoán (giây)", "Số dòng dự đoán mỗi giây"],
            [[n, pm(CV[m]["fit_seconds"]["mean"], CV[m]["fit_seconds"]["std"], 2),
              pm(CV[m]["predict_seconds"]["mean"], CV[m]["predict_seconds"]["std"], 3),
              num(round(EXTRA["n_test_per_fold"][0] / tp[m], -3))] for m, n in MODELS],
            [4.4, 3.8, 3.8, 4.0], size=11, source="results/cv_summary.json.")
    fig("fittime", "fit_time", "Thời gian huấn luyện mỗi fold của ba mô hình", 10.5)
    body(f"Logistic Regression huấn luyện nhanh nhất ({vn(tf['logreg'], 2)} giây mỗi fold, Hình {{F:fittime}}). LightGBM mất {vn(tf['lightgbm'], 2)} giây "
         f"dù có 400 cây, nhanh hơn Random Forest ({vn(tf['random_forest'], 2)} giây) nhờ histogram và cây nông. Cả ba dự đoán hơn "
         "5.800 dòng trong chưa tới một giây, nên tốc độ không phải yếu tố quyết định.")

    R.H2("4.3. Phân tích hiệu suất các mô hình")
    err = {m: 1 - cvm(m, "macro_f1") for m, _ in MODELS}
    R.H3("4.3.1. So sánh baseline và mô hình nâng cao")
    body(f"So với baseline, macro-F1 tăng {vn(cvm('random_forest', 'macro_f1') - cvm('logreg', 'macro_f1'), 5)} với Random Forest "
         f"và {vn(cvm('lightgbm', 'macro_f1') - cvm('logreg', 'macro_f1'), 5)} với LightGBM. Tính theo phần còn thiếu, 1 − macro-F1 "
         f"giảm từ {vn(err['logreg'], 5)} xuống {vn(err['lightgbm'], 5)}, tức số lỗi giảm khoảng {err['logreg'] / err['lightgbm']:.0f} "
         f"lần; FPR giảm khoảng {cvm('logreg', 'fpr') / cvm('random_forest', 'fpr'):.0f} lần với Random Forest và "
         f"{cvm('logreg', 'fpr') / cvm('lightgbm', 'fpr'):.0f} lần với LightGBM. Về tương đối, hai mô hình cây tốt hơn rõ rệt; về "
         "tuyệt đối, phần cải thiện chỉ khoảng 0,001.")
    R.H3("4.3.2. Độ ổn định và ý nghĩa thực tế")
    body(f"Độ lệch chuẩn macro-F1 giữa các fold là {vn(CV['logreg']['macro_f1']['std'])}, {vn(CV['random_forest']['macro_f1']['std'])} "
         f"và {vn(CV['lightgbm']['macro_f1']['std'])}, lớn hơn chênh lệch giữa hai mô hình cây, nên không thể phân định hai mô hình "
         "này bằng trung bình: khoảng tin cậy của chúng chồng lên nhau (Hình {F:ci}; mục 4.8 kiểm định bằng so sánh theo cặp). Điểm số cũng không có nghĩa là phát hiện được 99,98% "
         "malware ngoài thực tế: mọi con số đều đo trên một bộ dữ liệu có hai lớp tạo theo hai quy trình khác nhau, và chính một mô "
         "hình tuyến tính không tinh chỉnh đã đạt 0,9988.")
    fig("ci", "results", "Macro-F1 và FPR của ba mô hình với khoảng tin cậy 95% bootstrap", 13.0, folder="final")
    R.H3("4.3.3. Đối chiếu với các kết quả đã công bố")
    body("Nhóm tác giả bộ dữ liệu đạt accuracy 99,00% và F1 99,02% bằng mô hình xếp chồng {C:carrier}; Nassar đạt 99,98% với XGBoost "
         "cho bài toán hai lớp nhưng chỉ 87,54% khi phân loại chi tiết {C:nassar}. Điểm gần tuyệt đối ở bài toán hai lớp vì vậy là "
         "hiện tượng chung của bộ dữ liệu, không phải nhờ mô hình của đề tài; đề tài đạt cùng mức dù chia theo nhóm, chặt hơn chia "
         "ngẫu nhiên theo dòng.")

    R.H2("4.4. Phân tích đặc trưng bằng SHAP")
    top = SHAP_SPLIT[:15]
    R.H3("4.4.1. Các đặc trưng quan trọng nhất")
    body(f"Theo trung bình |SHAP| của LightGBM trên 5 lần chia (Hình {{F:shapbar}}), svcscan.nservices (tổng số dịch vụ hệ thống) "
         f"đứng đầu với {vn(float(top[0]['mean']), 2)}, gấp khoảng {float(top[0]['mean']) / float(top[1]['mean']):.1f} lần đặc trưng "
         "thứ hai. Các vị trí tiếp theo cũng là số đếm toàn máy: số dịch vụ chạy riêng hoặc dùng chung tiến trình, số handle trung "
         "bình mỗi tiến trình, số event, số luồng. ldrmodules và malfind chỉ có ba đặc trưng lọt vào, đều ở cuối bảng.")
    fig("shapbar", "shap", "15 đặc trưng có trung bình |SHAP| cao nhất của LightGBM (xanh: số đếm mức toàn máy; đỏ: malfind, "
                           "ldrmodules)", 10.0, folder="final")
    body("Bảng {T:shaptop} cho thấy mức quan trọng của từng đặc trưng thay đổi ít giữa 5 lần chia; svcscan.nservices luôn lớn hơn "
         "hẳn các đặc trưng còn lại.")
    R.table("shaptop", "Trung bình |SHAP| của 10 đặc trưng đứng đầu qua 5 lần chia",
            ["Hạng", "Đặc trưng", "Trung bình", "Nhỏ nhất", "Lớn nhất"],
            [[str(i + 1), row[""], vn(float(row["mean"]), 3), vn(min(float(row[f"split_{k}"]) for k in range(5)), 3),
              vn(max(float(row[f"split_{k}"]) for k in range(5)), 3)] for i, row in enumerate(SHAP_SPLIT[:10])],
            [1.6, 6.6, 2.6, 2.6, 2.6], left_cols=(1,), size=11, source="results/shap_importance_per_split.csv.")
    R.H3("4.4.2. Chiều tác động và lý do dự đoán")
    body("Biểu đồ beeswarm (Hình {F:bees}) cho thấy chiều tác động: mỗi chấm là một dòng của tập kiểm tra lần chia đầu tiên, vị trí "
         "ngang là giá trị SHAP, màu là giá trị đặc trưng. Với svcscan.nservices, các chấm xanh (389 dịch vụ) nằm hẳn bên phải với "
         "SHAP khoảng +7 đến +11, các chấm đỏ và nhạt màu (392 đến 395 dịch vụ) nằm bên trái với SHAP khoảng −7 đến −11. Mô hình "
         "gần như chia hai lớp chỉ bằng việc máy có 389 dịch vụ hay nhiều hơn; các đặc trưng handle và luồng cũng theo cùng chiều, "
         "giá trị thấp đẩy về Malware. Không đặc trưng nào về tiêm mã hay tiến trình bị giấu đóng vai trò đáng kể.")
    fig("bees", "beeswarm", "Giá trị SHAP của 12 đặc trưng đứng đầu trên tập kiểm tra của lần chia đầu tiên", 11.0)
    R.H3("4.4.3. Độ ổn định của thứ hạng")
    body(f"Hệ số Spearman trung bình giữa các cặp lần chia là {vn(SHAPS['pairwise_spearman_mean'], 3)} ± "
         f"{vn(SHAPS['pairwise_spearman_std'], 3)}, thấp nhất {vn(SHAPS['pairwise_spearman_min'], 3)}; svcscan.nservices đứng đầu "
         "ở cả 5 lần chia, các vị trí kế tiếp chỉ đổi chỗ cho nhau (Hình {F:stab}). Ổn định chỉ có nghĩa là mô hình luôn bám vào "
         "cùng một tín hiệu, chưa cho biết tín hiệu đó có phải là hành vi của malware hay không.")
    fig("stab", "shap_stability", "Thứ hạng của 10 đặc trưng đứng đầu trong từng lần chia", 11.5)

    R.H2("4.5. Kết quả Ablation Study")

    def arow(label, k):
        a = ABL[k]
        return [label, str(a["n_features"]), pm(a["macro_f1_mean"], a["macro_f1_std"]), pm(a["fpr_mean"] * 100, a["fpr_std"] * 100, 3)]
    R.table("abl", "Kết quả ablation với LightGBM trên 5 fold", ["Cấu hình", "Số đặc trưng", "Macro-F1", "FPR (%)"], [
        arow("Đầy đủ", "full_features"), arow("15 đặc trưng SHAP cao nhất", "top15_shap_features"),
        arow("Bỏ nhóm svcscan", "without_svcscan_family")], [5.8, 2.8, 3.8, 3.6], size=11, source="results/ablation.json.")
    fig("abl", "ablation", "Macro-F1 của LightGBM khi thay đổi tập đặc trưng", 10.0)
    body(f"**Giữ 15 đặc trưng**, macro-F1 vẫn là {vn(ABL['top15_shap_features']['macro_f1_mean'])}, bằng khi dùng đủ 52, tức có thể "
         "bỏ khoảng 70% số đặc trưng mà không mất điểm (với lưu ý 15 đặc trưng được chọn trên chính dữ liệu đánh giá).",
         f"**Bỏ cả nhóm svcscan**, kể cả đặc trưng mạnh nhất, macro-F1 vẫn đạt {vn(ABL['without_svcscan_family']['macro_f1_mean'])}, "
         "độ lệch chuẩn còn nhỏ hơn. Sự khác biệt giữa hai lớp vì vậy không nằm ở riêng một đặc trưng mà lặp lại ở nhiều nhóm: số "
         "handle, DLL, luồng đều tách hai lớp gần như hoàn toàn (mục 2.5.3). Mất một tín hiệu, mô hình dùng tín hiệu khác cùng loại.")

    R.H2("4.6. Phân tích các trường hợp dự đoán sai")
    cm = EXTRA["confusion_split0"]
    errs = [r for r in csv.DictReader(open(RES / "error_by_family_logreg.csv", encoding="utf-8")) if int(r["errors"])]
    body("Vì số lỗi rất ít, đề tài phân tích lỗi trên một tập kiểm tra lớn: tập kiểm tra lần chia đầu tiên trong 5 lần chia dùng cho "
         f"SHAP, gồm {num(sum(cm['logreg'][0]) + sum(cm['logreg'][1]))} dòng (Hình {{F:cm}}, Bảng {{T:errors}}).")
    fig("cm", "confusion", "Ma trận nhầm lẫn trên tập kiểm tra của lần chia đầu tiên", 10.0)
    R.table("errors", "Lỗi của Logistic Regression theo nhãn trên cùng tập kiểm tra", ["Nhãn", "Số dòng", "Số lỗi", "Tỉ lệ đúng"],
            [[r["category"], num(r["n"]), r["errors"], pct(float(r["acc"]), 2)] for r in errs], [6.0, 3.2, 3.2, 3.6], size=11,
            source="results/error_by_family_logreg.csv; các họ không có lỗi không được liệt kê.")
    body(f"**False positive:** Logistic Regression báo nhầm {cm['logreg'][0][1]} trong {num(sum(cm['logreg'][0]))} dòng benign. "
         f"**False negative:** bỏ sót {cm['logreg'][1][0]} dòng malware ở bốn họ (Trojan-Reconyc 3, Ransomware-Shade 2, "
         "Spyware-180solutions 2, Ransomware-Maze 1); 11 họ còn lại không có lỗi. LightGBM không sai dòng nào.",
         "**Họ khó và nguyên nhân:** trên tập này không có họ nào thực sự khó, tỉ lệ đúng thấp nhất của baseline vẫn là "
         f"{pct(min(float(r['acc']) for r in errs), 2)}. Lỗi của Logistic Regression là vài dòng sát ranh giới tuyến tính đặt giữa "
         "hai đám điểm gần như tách rời; mô hình cây cắt theo từng ngưỡng nên xử lý được. Hơn 11 nghìn dòng mà mô hình chính không "
         "sai dòng nào là lý do để nghi ngờ dữ liệu hơn là yên tâm về mô hình. Họ khó thực sự chỉ lộ ra khi phải đoán họ chưa thấy.")

    R.H2("4.7. Kết quả Leave-One-Family-Out")
    R.H3("4.7.1. Mục đích và quy trình")
    body("Chia theo nhóm bảo đảm mô hình không thấy lại đúng mẫu đã học, nhưng mẫu cùng họ vẫn có ở cả hai phía, trong khi ngoài thực "
         "tế malware mới thường thuộc họ chưa có trong dữ liệu. LOFO mô phỏng tình huống này: với mỗi họ, ba mô hình được huấn luyện "
         f"lại không có họ đó rồi kiểm tra trên toàn bộ dòng của họ bị loại và {num(N_BENIGN_LOFO)} dòng benign cố định.")
    R.H3("4.7.2. Kết quả trên 15 họ và so sánh ba mô hình")
    R.table("lofo", "Kết quả LOFO, trung bình trên 15 họ",
            ["Mô hình", "Recall trên họ bị loại", "Macro-F1", "Recall ở họ khó nhất", "Số họ đạt 100%"],
            [[n, pm(LOFO[m]["family_recall_mean"], LOFO[m]["family_recall_std"]), pm(LOFO[m]["macro_f1_mean"], LOFO[m]["macro_f1_std"]),
              vn(LOFO[m]["worst_family_recall"]), f"{N_FULL[m]}/15"] for m, n in MODELS] +
            [["Một ngưỡng (mục 4.9)", pm(L2["one_threshold"]["family_recall_mean"], L2["one_threshold"]["family_recall_std"]),
              pm(L2["one_threshold"]["macro_f1_mean"], L2["one_threshold"]["macro_f1_std"]),
              vn(L2["one_threshold"]["worst_family_recall"]), f"{L2['one_threshold']['n_families_recall_1']}/15"]],
            [3.8, 3.6, 3.6, 2.8, 2.2], size=10.5,
            source="results/lofo_summary.json, lofo_per_family.csv; dòng một ngưỡng từ sensitivity_checks.json (đã bỏ mẫu hai họ).")
    body(f"Random Forest và LightGBM phát hiện đủ 100% ở {N_FULL['lightgbm']}/15 họ dù chưa từng thấy các họ đó, Logistic Regression "
         f"ở {N_FULL['logreg']} họ; recall trung bình của cả ba đều trên 0,997. Hình {{F:lofo}} cho thấy LightGBM và mô hình một "
         "ngưỡng cho kết quả gần như trùng nhau ở mọi họ. Ransomware, spyware và trojan hoạt động rất khác nhau, nên nếu mô hình học "
         "hành vi thì gặp loại mới phải khó hơn rõ rệt. Việc bỏ cả một họ gần như không ảnh hưởng, và một ngưỡng duy nhất cũng làm "
         "được như vậy, cho thấy mô hình dựa vào thứ chung cho mọi bản chụp malware chứ không phải hành vi riêng của từng họ.")
    fig("lofo", "lofo", "Recall trên từng họ bị loại: LightGBM so với mô hình chỉ có một ngưỡng", 10.5, folder="final")
    R.H3("4.7.3. Họ khó nhất và các trường hợp bị bỏ sót")
    body(f"Họ khó nhất với cả ba mô hình là Spyware-Transponder (recall {vn(LOFO['lightgbm']['worst_family_recall'])} với LightGBM). "
         f"LightGBM bỏ sót tất cả {MISS['n_rows']} dòng (Bảng {{T:miss}}), và **cả {MISS['n_rows']} dòng đều có đúng 392 dịch vụ và 222 "
         f"driver**, giá trị thường gặp ở benign. Trên toàn bộ dữ liệu có {MISS['malware_rows_with_nservices_above_390.5']} dòng "
         f"malware có hơn 390 dịch vụ, LightGBM chỉ phát hiện được {MISS['malware_rows_with_nservices_above_390.5'] - MISS['n_rows']}. "
         "Khi máy nhiễm có số dịch vụ và driver giống máy benign, mô hình 52 đặc trưng gần như mất tác dụng, dù các đặc trưng về "
         "handle, DLL hay tiêm mã vẫn còn đó.")
    R.table("miss", "Các dòng malware LightGBM bỏ sót trong thí nghiệm LOFO",
            ["Họ", "Số dòng bị bỏ sót", "svcscan.nservices", "svcscan.kernel_drivers"],
            [[f, str(n), "392", "222"] for f, n in MISS["by_family"].items()] + [["**Tổng**", f"**{MISS['n_rows']}**", "", ""]],
            [4.6, 3.4, 3.6, 4.4], size=11, source="results/sensitivity_checks.json (lofo_missed_by_lightgbm).")

    R.H2("4.8. Kết quả Bootstrap Confidence Interval")
    R.H3("4.8.1. Nguyên lý và khoảng tin cậy của từng mô hình")
    body("Bootstrap ước lượng độ biến động của một thống kê bằng cách lấy mẫu lại có hoàn lại từ chính dữ liệu {C:efron}. Đơn vị lấy "
         f"mẫu ở đây là fold: mỗi lần lặp chọn 10 trong 10 fold (có thể trùng), lặp {num(BOOT['n_boot'])} lần rồi lấy phân vị theo "
         "công thức ({E:boot}); khi so sánh hai mô hình, cả hai dùng chung các fold được chọn. Theo Bảng {T:bootm}, khoảng tin cậy "
         "macro-F1 của Logistic Regression nằm hẳn dưới hai mô hình cây, còn khoảng của Random Forest và LightGBM chồng lên nhau; "
         "khoảng FPR của LightGBM chạm 0 vì nhiều fold không có báo nhầm.")
    R.table("bootm", "Khoảng tin cậy 95% của ba mô hình", ["Mô hình", "Macro-F1", "KTC 95%", "FPR (%)", "KTC 95% của FPR"],
            [[n, vn(BOOT["per_model"][m]["macro_f1"]["mean"]),
              ci(BOOT["per_model"][m]["macro_f1"]["ci_low"], BOOT["per_model"][m]["macro_f1"]["ci_high"]),
              vn(BOOT["per_model"][m]["fpr"]["mean"] * 100, 3),
              ci(BOOT["per_model"][m]["fpr"]["ci_low"], BOOT["per_model"][m]["fpr"]["ci_high"], 3, 100)] for m, n in MODELS],
            [4.0, 2.6, 3.8, 2.2, 3.4], size=11, source="results/bootstrap_ci.json.")
    R.H3("4.8.2. So sánh theo cặp và ý nghĩa thống kê")

    def drow(label, k):
        a, b = PD["macro_f1"][k], PD["fpr"][k]
        return [label, vn(a["mean_diff"], 5), ci(a["ci_low"], a["ci_high"], 5), "Có" if a["significant_at_95"] else "Không",
                vn(b["mean_diff"] * 100, 3), ci(b["ci_low"], b["ci_high"], 3, 100)]
    R.table("bootd", "Chênh lệch theo cặp giữa các mô hình và KTC 95%",
            ["Cặp so sánh", "Δ macro-F1", "KTC 95%", "Ý nghĩa", "Δ FPR (điểm %)", "KTC 95%"], [
                drow("Random Forest − LogReg", "random_forest_minus_logreg"), drow("LightGBM − LogReg", "lightgbm_minus_logreg"),
                drow("LightGBM − Random Forest", "lightgbm_minus_random_forest")],
            [3.9, 2.1, 3.2, 1.6, 2.2, 3.0], size=10.5, left_cols=(0,), source="results/bootstrap_ci.json.")
    fig("boot", "bootstrap", "Chênh lệch giữa các mô hình và khoảng tin cậy 95% (so sánh theo cặp)", 13.5, folder="final")
    rf, lg = PD["macro_f1"]["random_forest_minus_logreg"], PD["macro_f1"]["lightgbm_minus_logreg"]
    assert rf["significant_at_95"] and lg["significant_at_95"] and not PD["macro_f1"]["lightgbm_minus_random_forest"]["significant_at_95"]
    body(f"So với baseline, Random Forest tăng macro-F1 {vn(rf['mean_diff'], 5)} (KTC {ci(rf['ci_low'], rf['ci_high'], 5)}) và "
         f"LightGBM tăng {vn(lg['mean_diff'], 5)} (KTC {ci(lg['ci_low'], lg['ci_high'], 5)}). Hai khoảng không chứa 0 nên khác biệt có "
         "ý nghĩa thống kê, FPR cho kết luận tương tự; giữa LightGBM và Random Forest khoảng tin cậy chứa 0 ở cả hai chỉ số, chưa đủ "
         "cơ sở nói mô hình nào tốt hơn. Có ý nghĩa thống kê không có nghĩa là lớn: mức tăng chỉ khoảng 0,001, và với 10 fold không "
         "độc lập, khoảng tin cậy ở đây chỉ là ước lượng gần đúng, có thể hẹp hơn thực tế.")

    R.H2("4.9. Kiểm tra độ nhạy")
    R.H3("4.9.1. Chia nhóm theo hash và mẫu nằm ở hai họ")
    body("Để loại khả năng 19 mẫu nằm ở hai họ bị chia ra hai phía, đề tài chạy lại kiểm định chéo với nhóm chỉ theo hash (Bảng "
         "{T:hash}); kết quả gần như trùng, chênh lệch ở chữ số thứ năm. Trong LOFO, sau khi bỏ các mẫu này khỏi tập huấn luyện, recall "
         f"trung bình của LightGBM giữ nguyên {vn(L2['lightgbm']['family_recall_mean'])}, của Logistic Regression đổi chưa tới 0,0001 "
         f"({vn(LOFO['logreg']['family_recall_mean'])} so với {vn(L2['logreg']['family_recall_mean'])}). Lỗi ghép nhóm vì vậy không ảnh "
         "hưởng đến kết luận.")
    R.table("hash", "Kiểm định chéo 10 fold với hai cách nhóm",
            ["Mô hình", "Macro-F1 (họ + hash)", "Macro-F1 (chỉ hash)", "FPR % (chỉ hash)"],
            [[n, vn(cvm(m, "macro_f1")), pm(C2[m]["macro_f1_mean"], C2[m]["macro_f1_std"]), vn(C2[m]["fpr_mean"] * 100, 3)]
             for m, n in MODELS] + [["Một ngưỡng", "", pm(C2["one_threshold"]["macro_f1_mean"], C2["one_threshold"]["macro_f1_std"]),
                                     vn(C2["one_threshold"]["fpr_mean"] * 100, 3)]],
            [4.4, 3.8, 4.2, 3.6], size=11, source="results/cv_summary.json, results/sensitivity_checks.json.")
    R.H3("4.9.2. Mô hình chỉ một ngưỡng")
    cuts = SENS["one_threshold_cuts"]
    n390 = sum(c["threshold"] == 390.5 for c in cuts)
    body(f"Cây độ sâu 1 được phép chọn bất kỳ đặc trưng nào, và ở cả 10 fold nó chọn svcscan.nservices, ngưỡng 390,5 ở {n390} fold "
         f"và 389,5 ở {10 - n390} fold. Chỉ với phép so sánh “số dịch vụ ≤ 390,5 thì là Malware”, macro-F1 đạt "
         f"{vn(C2['one_threshold']['macro_f1_mean'])}, FPR {pct(C2['one_threshold']['fpr_mean'], 2)}. Hình {{F:services}} cho thấy lý "
         "do: 93,0% dòng malware có đúng 389 dịch vụ, trong khi 98,2% dòng benign có 392 hoặc 395. Trong LOFO, mô hình này đạt recall "
         f"{vn(L2['one_threshold']['family_recall_mean'])}, gần bằng LightGBM. Số driver còn tách rõ hơn: "
         f"{num(KD['benign_with_222'])}/{num(KD['n_benign'])} dòng benign có đúng 222 driver, chỉ {KD['malware_with_222']} dòng malware "
         f"có giá trị này, nên quy ước “222 driver là benign” đã đúng {pct(KD['accuracy_if_222_means_benign'], 1)} số dòng.")
    fig("services", "services", "Phân bố số dịch vụ hệ thống của hai lớp (1,5% số dòng malware nằm ngoài khoảng 385–395 nên "
                                "không hiện)", 11.0, folder="final")
    R.H3("4.9.3. So sánh chiều của đặc trưng giữa hai lớp")
    names = [("svcscan.nservices", 0), ("svcscan.kernel_drivers", 0), ("svcscan.shared_process_services", 0),
             ("dlllist.avg_dlls_per_proc", 1), ("handles.avg_handles_per_proc", 1), ("malfind.ninjections", 0),
             ("malfind.uniqueInjections", 2), ("ldrmodules.not_in_load", 0)]
    R.table("direction", "Trung vị và AUROC của một số đặc trưng ở hai lớp", ["Đặc trưng", "Benign", "Malware", "AUROC", "Kỳ vọng"],
            [[f, vn(FD[f]["median_benign"], d), vn(FD[f]["median_malware"], d), vn(FD[f]["auroc_higher_means_malware"], 3),
              "Malware cao hơn" if f.split(".")[0] in ("malfind", "ldrmodules") else "Không rõ"] for f, d in names],
            [5.8, 2.3, 2.3, 2.2, 3.4], size=10.5, source="results/sensitivity_checks.json (feature_direction).")
    body("Theo lý thuyết, máy nhiễm malware phải có nhiều vùng nhớ bị tiêm mã và nhiều module ẩn hơn. Ở bộ dữ liệu này thì "
         "**ngược lại** (Bảng {T:direction}, AUROC gần 0 nghĩa là phân biệt theo chiều ngược): benign có nhiều vùng nghi tiêm mã hơn "
         "(trung vị 4 so với 3) và nhiều module không có trong danh sách nạp hơn (74 so với 46). Vì vậy không thể coi việc malfind "
         "và ldrmodules có mặt trong nhóm 15 đặc trưng là bằng chứng mô hình học được hành vi malware; Chudasama và cộng sự cũng "
         "thấy các chỉ số này ngược chiều {C:chudasama}.")
    R.H3("4.9.4. Đánh giá mức độ ảnh hưởng")
    body("Các lỗi nhỏ trong cách ghép nhóm không làm thay đổi kết quả. Ngược lại, hai kiểm tra sau ảnh hưởng lớn đến cách đọc kết "
         "quả: gần như toàn bộ điểm số đạt được chỉ bằng một hai con số mô tả cấu hình máy, còn đặc trưng gắn với kỹ thuật của "
         "malware thì ngược chiều lý thuyết.")

    R.H2("4.10. Demo dự đoán và giải thích mẫu")
    body("Chương trình src/demo.py chạy khoảng 10 đến 15 giây: đọc và làm sạch dữ liệu, chia theo nhóm như kiểm định chéo, huấn luyện "
         "LightGBM trên 9 fold, đánh giá fold còn lại, rồi chọn một dòng malware trong tập kiểm tra để dự đoán và tính SHAP. Phần cuối "
         "kết quả chạy thật (results/demo_output.txt):")
    log = (RES / "demo_output.txt").read_text(encoding="utf-8").splitlines()
    start = next(i for i, l in enumerate(log) if l.startswith("5)"))
    R.code(["$ python src/demo.py", "..."] + [l.rstrip() for l in log[start:start + 9]], size=9)
    fig("demo", "demo", "Năm đặc trưng có giá trị SHAP lớn nhất của mẫu Ransomware-Ako trong demo", 11.0)
    body("Mẫu Ransomware-Ako được dự đoán đúng là Malware, nhưng cả năm lý do đều là số đếm toàn máy: 389 dịch vụ, trung bình 208,5 "
         "handle mỗi tiến trình, 116 dịch vụ dùng chung tiến trình, 86 callback. Không lý do nào nói về việc mã hoá tệp, hành vi đặc "
         "trưng của ransomware. Mô hình đoán đúng, nhưng lý do là trạng thái của cái máy chứ không phải hành vi của mẫu.")

    R.H2("4.11. Tổng hợp kết quả thực nghiệm")
    f1s = [cvm(m, "macro_f1") for m, _ in MODELS]
    R.table("summary", "Tổng hợp kết quả của ba mô hình", ["Tiêu chí", "Logistic Regression", "Random Forest", "LightGBM"], [
        ["Macro-F1, 10 fold"] + [vn(x) for x in f1s],
        ["FPR (%)"] + [vn(cvm(m, "fpr") * 100, 3) for m, _ in MODELS],
        ["Recall lớp Malware"] + [vn(cvm(m, "recall_malware")) for m, _ in MODELS],
        ["KTC 95% macro-F1"] + [ci(BOOT["per_model"][m]["macro_f1"]["ci_low"], BOOT["per_model"][m]["macro_f1"]["ci_high"])
                                for m, _ in MODELS],
        ["Huấn luyện mỗi fold (giây)"] + [vn(tf[m], 2) for m, _ in MODELS],
        ["LOFO: recall trung bình"] + [vn(LOFO[m]["family_recall_mean"]) for m, _ in MODELS],
        ["LOFO: số họ đạt 100%"] + [f"{N_FULL[m]}/15" for m, _ in MODELS],
        ["Giải thích", "Hệ số tuyến tính", "Độ quan trọng của cây", "SHAP (TreeExplainer)"],
    ], [4.6, 3.8, 3.8, 3.8], size=10.5, source="tổng hợp từ các bảng trong chương.")
    body("LightGBM có macro-F1 trung bình cao nhất (hơn Random Forest ở chữ số thứ năm), FPR thấp nhất và là mô hình dùng để giải "
         "thích; Random Forest không báo nhầm dòng nào trong LOFO; Logistic Regression nhanh và đơn giản nhất. Chênh lệch giữa hai "
         "mô hình cây không có ý nghĩa thống kê nên có thể coi là tương đương.",
         "**Điểm đạt được:** quy trình chạy lại được từ đầu, chia theo nhóm để tránh rò rỉ theo mẫu, so sánh ba mô hình có khoảng "
         "tin cậy, giải thích bằng SHAP, và hoàn thành demo, LOFO, bootstrap đặt ra từ giữa kỳ. **Vấn đề còn tồn tại:** mọi bằng chứng "
         "đều chỉ về một hướng, điểm số gần tuyệt đối đến từ vài số đếm mô tả trạng thái máy, chưa có dấu hiệu mô hình học được hành "
         "vi malware. Chương 5 thảo luận ý nghĩa của điều này.")


# ====================================================================== CHƯƠNG 5
def chapter5(R):
    P, body, bullets, lead = R.P, R.body, R.bullets, R.lead
    R.H1("CHƯƠNG 5: THẢO LUẬN, HẠN CHẾ VÀ KẾT LUẬN", "5")
    R.H2("5.1. Thảo luận kết quả")
    R.H3("5.1.1. Đánh giá tổng thể và nguyên nhân kết quả cao")
    body("Về kỹ thuật, ba mô hình hoạt động đúng kỳ vọng: mô hình cây tốt hơn baseline, LightGBM và Random Forest tương đương, lời "
         "giải thích SHAP ổn định. Nhưng các thí nghiệm bổ sung cho thấy không thể dừng ở bảng điểm. Nhận định chung của đề tài là: "
         "**điểm số gần tuyệt đối chủ yếu đến từ khác biệt về trạng thái máy giữa hai lớp, và chưa có bằng chứng là mô hình học được "
         "hành vi của malware.**")
    lead("Cơ sở của nhận định gồm năm điểm từ năm thí nghiệm độc lập:")
    bullets(f"Một ngưỡng trên số dịch vụ đạt macro-F1 {vn(C2['one_threshold']['macro_f1_mean'])}, baseline tuyến tính đạt "
            f"{vn(cvm('logreg', 'macro_f1'))} (mục 4.2, 4.9.2).",
            "Đặc trưng mạnh nhất theo SHAP là số dịch vụ của cả máy, không gắn với tiến trình nào (mục 4.4).",
            "Bỏ nhóm đặc trưng mạnh nhất mà điểm không giảm, vì số handle, DLL, driver cũng lệch theo hai lớp (mục 4.5).",
            "Họ malware chưa thấy vẫn được phát hiện tốt, còn các dòng bị bỏ sót đều có số dịch vụ và driver giống benign (mục 4.7).",
            "Đặc trưng về tiêm mã và module ẩn ngược chiều so với lý thuyết (mục 4.9.3).")
    body("Nhận định này phù hợp với công trình độc lập của Chudasama và cộng sự, trong đó một đặc trưng mức máy duy nhất đạt AUROC "
         "0,997 khi loại từng họ {C:chudasama}, và với nhận xét của Nassar rằng hai lớp tách nhau rất rõ {C:nassar}. Theo cách phân loại "
         "của Arp và cộng sự, đây là tương quan giả: mô hình học một đặc điểm đi kèm nhãn do cách thu thập dữ liệu {C:arp}. Phần chắc "
         "chắn là hai lớp khác nhau ở các số đếm mức máy; còn **nguyên nhân** thì chưa xác định được, có thể do hai lớp chụp trên máy "
         "ở trạng thái khác nhau, do bước SMOTE, hoặc do chính malware làm thay đổi số dịch vụ.")
    R.H3("5.1.2. Vai trò của svcscan.nservices và ý nghĩa của SHAP")
    body("Một máy Windows thật có thể cài thêm hoặc gỡ bớt vài dịch vụ bất cứ lúc nào: cài driver máy in, cập nhật, bật một tính năng "
         "hệ thống. Mô hình xếp máy 389 dịch vụ vào Malware và máy 392 dịch vụ vào Benign là đang học cấu hình của máy ảo tạo dữ liệu. "
         "SHAP vì vậy có giá trị theo nghĩa khác với mong đợi: nó không chứng minh mô hình hiểu malware, nhưng chính nó đã giúp phát "
         "hiện mô hình dựa vào một tín hiệu đáng ngờ.")
    R.H3("5.1.3. Khả năng tổng quát hoá")
    body("LOFO cho thấy mô hình tổng quát hoá sang họ mới, nhưng chỉ trong bộ dữ liệu này, nơi mọi bản chụp malware đến từ cùng một "
         "máy ảo. Khả năng tổng quát hoá sang máy khác, phiên bản Windows khác hay cách chụp khác chưa được kiểm tra và nhiều khả năng "
         "thấp hơn nhiều. CIC-MalMem-2022 vẫn phù hợp để học quy trình xử lý dữ liệu bộ nhớ và so sánh mô hình; điều nên tránh là lấy "
         "0,9998 để nói mô hình phát hiện được 99,98% malware trong thực tế.")

    R.H2("5.2. Trả lời câu hỏi nghiên cứu")
    body(f"**Câu hỏi 1.** Baseline đã đủ: Logistic Regression đạt {vn(cvm('logreg', 'macro_f1'))} và một ngưỡng trên một đặc trưng "
         f"đạt {vn(C2['one_threshold']['macro_f1_mean'])}. Điều này nói về độ dễ của dữ liệu nhiều hơn năng lực của mô hình.",
         "**Câu hỏi 2.** Random Forest và LightGBM tăng macro-F1 khoảng 0,001 và giảm FPR từ "
         f"{cvm('logreg', 'fpr') / cvm('random_forest', 'fpr'):.0f} đến {cvm('logreg', 'fpr') / cvm('lightgbm', 'fpr'):.0f} lần; khác "
         "biệt so với baseline có ý nghĩa thống kê nhưng nhỏ, giữa hai mô hình cây chưa thấy khác biệt.",
         "**Câu hỏi 3.** Đặc trưng quan trọng nhất là số dịch vụ hệ thống, phản ánh trạng thái chung của máy lúc chụp; chưa có bằng "
         "chứng nó gắn với hành vi malware, còn đặc trưng về tiêm mã và module ẩn thì ngược chiều. Đề tài nghiêng về khả năng đây là "
         "dấu vết của cách tạo dữ liệu nhưng không khẳng định được nguyên nhân cụ thể. Bảng {T:answers} tóm tắt ba câu trả lời.")
    R.table("answers", "Tóm tắt câu trả lời cho ba câu hỏi nghiên cứu", ["Câu hỏi", "Trả lời ngắn", "Bằng chứng chính"], [
        ["1. Baseline đã đủ?", "Đủ trên bộ dữ liệu này", f"LogReg {vn(cvm('logreg', 'macro_f1'))}; một ngưỡng "
                                                          f"{vn(C2['one_threshold']['macro_f1_mean'])}"],
        ["2. Mô hình phức tạp hơn được bao nhiêu?", "Khoảng 0,001 macro-F1, có ý nghĩa nhưng nhỏ",
         "KTC của Δ không chứa 0; RF và LightGBM tương đương"],
        ["3. Đặc trưng số một đáng tin?", "Chưa: phản ánh trạng thái máy", "SHAP, ablation, LOFO, 69 dòng bỏ sót, chiều đặc trưng"],
    ], [4.6, 5.0, 6.4], left_cols=(0, 1, 2), size=10.5)

    R.H2("5.3. Đóng góp của đề tài")
    body("Đề tài phát hiện và xử lý rò rỉ theo mẫu (khoảng 10 bản chụp mỗi mẫu) cùng lỗi 19 mẫu nằm ở hai họ; so sánh ba mô hình "
         "trên cùng cách chia theo nhóm, có khoảng tin cậy bootstrap theo cặp; dùng SHAP và ablation để xác định mô hình dựa vào đâu; "
         "và dùng LOFO cùng các kiểm tra độ nhạy để chỉ ra rằng phần lớn điểm số đạt được chỉ với một con số mô tả trạng thái máy.")

    R.H2("5.4. Khó khăn khi thực hiện")
    body("**Về dữ liệu:** tài liệu về cách tạo bộ dữ liệu thiếu chi tiết, em phải tự phân tích tên tệp mới biết mỗi mẫu có khoảng 10 "
         "bản chụp. **Về phương pháp:** bài báo nền nặng về symbolic execution, mất nhiều thời gian để tách phần áp dụng được. **Về "
         "phân tích:** cả ba mô hình gần điểm tối đa nên phải thêm ablation, LOFO và mô hình một ngưỡng mới thấy vấn đề. **Về kiểm "
         "chứng:** nhận định về nguyên nhân chỉ kiểm chứng được trên bộ dữ liệu bộ nhớ khác, em chưa tìm được bộ có cùng định dạng.")

    R.H2("5.5. Hạn chế nghiên cứu")
    bullets("**Bộ dữ liệu:** chỉ một bộ, hai lớp tạo theo hai quy trình khác nhau, malware chạy trên một cấu hình máy ảo duy nhất.",
            "**Nhãn:** nhãn họ của 19 mẫu không nhất quán; nhãn benign không phân biệt dòng thật và dòng tổng hợp.",
            "**Rò rỉ dữ liệu:** benign không có mã mẫu và có dòng sinh bằng SMOTE, nên dòng tổng hợp và dòng gốc có thể ở hai tập; điểm "
            "của lớp benign có thể cao hơn thực tế.",
            "**Tổng quát hoá:** chưa kiểm tra trên dữ liệu từ nguồn khác; phần benign trong LOFO cố định nên macro-F1 và FPR ở đó chỉ "
            "là chỉ số phụ.",
            "**Demo và phạm vi:** demo chưa nhận ảnh RAM thật; chỉ làm bài toán hai lớp, bootstrap dựa trên 10 fold của một lần chia, "
            "không dò siêu tham số.")

    R.H2("5.6. Kết luận")
    body("Đề tài đã xây dựng quy trình phân loại Benign/Malware trên CIC-MalMem-2022 với Logistic Regression, Random Forest và "
         f"LightGBM. Với cách chia theo nhóm, ba mô hình đạt macro-F1 {vn(cvm('logreg', 'macro_f1'))}, "
         f"{vn(cvm('random_forest', 'macro_f1'))} và {vn(cvm('lightgbm', 'macro_f1'))}; hai mô hình cây tốt hơn baseline có ý nghĩa "
         "thống kê nhưng chỉ khoảng 0,001. Kết quả quan trọng hơn đến từ các thí nghiệm kiểm tra: SHAP, ablation, LOFO và mô hình một "
         "ngưỡng cùng cho thấy điểm số dựa chủ yếu vào các số đếm mô tả trạng thái máy, đứng đầu là số dịch vụ hệ thống, còn đặc "
         "trưng gắn với kỹ thuật của malware lại ngược chiều lý thuyết. Vì vậy 0,9998 là điểm trên bộ dữ liệu này, chưa phải khả năng "
         "phát hiện malware ngoài thực tế.",
         "Điều em rút ra lớn nhất là cách kiểm tra lại một kết quả quá đẹp: nếu chỉ nhìn bảng điểm, em đã kết luận sai về khả năng của "
         "mô hình. Một baseline đơn giản, một thí nghiệm loại từng nhóm và một lời giải thích mô hình đã đủ để thấy vấn đề nằm ở dữ liệu.")

    R.H2("5.7. Hướng phát triển")
    bullets("**Kiểm thử trên bộ dữ liệu bộ nhớ khác:** huấn luyện trên CIC-MalMem-2022 rồi kiểm tra trên dữ liệu thu thập độc lập, "
            "cách trực tiếp nhất để biết mô hình có dùng được ngoài bộ dữ liệu này.",
            "**Loại đặc trưng phản ánh môi trường:** bỏ số đếm toàn máy như số dịch vụ, số driver, chỉ giữ đặc trưng theo tiến trình.",
            "**Phát hiện theo hành vi:** dùng dữ liệu mức tiến trình hoặc chuỗi bản chụp theo thời gian thay vì số đếm đã rút gọn.",
            "**Phân loại theo họ malware**, bài toán khó hơn và ít bị ảnh hưởng bởi khác biệt giữa máy benign và máy malware.",
            "**Kết hợp đặc trưng tĩnh** như bài báo nền đề xuất, ví dụ thông tin cấu trúc PE của tiến trình.",
            "**Phát triển demo** thành giao diện trực quan, cho phép tải tệp đặc trưng hoặc ảnh RAM và xem giải thích bằng biểu đồ.")


# ============================================================= TÀI LIỆU, PHỤ LỤC
REFS = {
    "vouvoutsis": "V. Vouvoutsis, F. Casino, and C. Patsakis, “Beyond the sandbox: Leveraging symbolic execution for evasive "
                  "malware classification,” Computers & Security, vol. 149, Art. no. 104193, 2025, doi: 10.1016/j.cose.2024.104193.",
    "carrier": "T. Carrier, P. Victor, A. Tekeoglu, and A. H. Lashkari, “Detecting obfuscated malware using memory feature "
               "engineering,” in Proc. 8th Int. Conf. Information Systems Security and Privacy (ICISSP), 2022, pp. 177–188, "
               "doi: 10.5220/0010908200003120. Dữ liệu: https://www.unb.ca/cic/datasets/malmem-2022.html.",
    "chudasama": "V. R. Chudasama, E. Palmieri, D. Dunsin, A. Junejo, and M. C. Ghanem, “When ‘Benign’ is unverified: Label–signal "
                 "mismatch and abstention-first triage in graph-based memory forensics,” arXiv:2611.01225, 2026 (bản thảo).",
    "nassar": "S. Nassar, “Malware detection through memory analysis,” arXiv:2602.02184, 2026 (bản thảo).",
    "nist": "M. Souppaya and K. Scarfone, “Guide to malware incident prevention and handling for desktops and laptops,” NIST "
            "Special Publication 800-83 Rev. 1, National Institute of Standards and Technology, 2013, doi: 10.6028/NIST.SP.800-83r1.",
    "ligh": "M. H. Ligh, A. Case, J. Levy, and A. Walters, The Art of Memory Forensics: Detecting Malware and Threats in Windows, "
            "Linux, and Mac Memory. Indianapolis, IN, USA: Wiley, 2014.",
    "volatility": "The Volatility Foundation, “The Volatility Framework,” mã nguồn mở. [Trực tuyến]. "
                  "https://github.com/volatilityfoundation/volatility.",
    "moser": "A. Moser, C. Kruegel, and E. Kirda, “Limits of static analysis for malware detection,” in Proc. 23rd Annual Computer "
             "Security Applications Conference (ACSAC), 2007, pp. 421–430, doi: 10.1109/ACSAC.2007.21.",
    "egele": "M. Egele, T. Scholte, E. Kirda, and C. Kruegel, “A survey on automated dynamic malware-analysis techniques and tools,” "
             "ACM Computing Surveys, vol. 44, no. 2, Art. no. 6, 2012, doi: 10.1145/2089125.2089126.",
    "chawla": "N. V. Chawla, K. W. Bowyer, L. O. Hall, and W. P. Kegelmeyer, “SMOTE: Synthetic minority over-sampling technique,” "
              "Journal of Artificial Intelligence Research, vol. 16, pp. 321–357, 2002, doi: 10.1613/jair.953.",
    "hastie": "T. Hastie, R. Tibshirani, and J. Friedman, The Elements of Statistical Learning, 2nd ed. New York, NY, USA: Springer, "
              "2009, doi: 10.1007/978-0-387-84858-7.",
    "sklearn": "F. Pedregosa et al., “Scikit-learn: Machine learning in Python,” Journal of Machine Learning Research, vol. 12, "
               "pp. 2825–2830, 2011.",
    "breiman": "L. Breiman, “Random forests,” Machine Learning, vol. 45, no. 1, pp. 5–32, 2001, doi: 10.1023/A:1010933404324.",
    "friedman": "J. H. Friedman, “Greedy function approximation: A gradient boosting machine,” The Annals of Statistics, vol. 29, "
                "no. 5, pp. 1189–1232, 2001, doi: 10.1214/aos/1013203451.",
    "ke": "G. Ke et al., “LightGBM: A highly efficient gradient boosting decision tree,” in Advances in Neural Information Processing "
          "Systems 30 (NIPS 2017), 2017, pp. 3146–3154.",
    "lundberg2017": "S. M. Lundberg and S.-I. Lee, “A unified approach to interpreting model predictions,” in Advances in Neural "
                    "Information Processing Systems 30 (NIPS 2017), 2017, pp. 4765–4774.",
    "shapley": "L. S. Shapley, “A value for n-person games,” in Contributions to the Theory of Games, vol. II, H. W. Kuhn and A. W. "
               "Tucker, Eds. Princeton, NJ, USA: Princeton University Press, 1953, pp. 307–317.",
    "lundberg2020": "S. M. Lundberg et al., “From local explanations to global understanding with explainable AI for trees,” Nature "
                    "Machine Intelligence, vol. 2, no. 1, pp. 56–67, 2020, doi: 10.1038/s42256-019-0138-9.",
    "efron": "B. Efron and R. J. Tibshirani, An Introduction to the Bootstrap. New York, NY, USA: Chapman & Hall, 1993.",
    "kaufman": "S. Kaufman, S. Rosset, C. Perlich, and O. Stitelman, “Leakage in data mining: Formulation, detection, and avoidance,” "
               "ACM Transactions on Knowledge Discovery from Data, vol. 6, no. 4, Art. no. 15, 2012, doi: 10.1145/2382577.2382579.",
    "arp": "D. Arp et al., “Dos and don'ts of machine learning in computer security,” in Proc. 31st USENIX Security Symposium, 2022, "
           "pp. 3971–3988.",
}


def back_matter(R):
    P, body = R.P, R.body
    R.H1("TÀI LIỆU THAM KHẢO", "")
    order = R.cite_order()
    assert set(order) == set(REFS), set(REFS) ^ set(order)
    for i, k in enumerate(order, 1):
        p = P(f"[{i}]\t{REFS[k]}", LEFT, after=6, indent=-1.0, line=1.15)
        p.paragraph_format.left_indent = Cm(1.0)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(1.0))
    R.ref_order = order

    R.H1("PHỤ LỤC A: KẾT QUẢ LEAVE-ONE-FAMILY-OUT\u00a0THEO\u00a0TỪNG\u00a0HỌ", "A")
    per = {(r["family"], r["model"]): r for r in LOFO_ROWS}
    fams = sorted(ONE_ROWS)
    body("Bảng {T:lofofull} liệt kê recall trên họ bị loại khỏi tập huấn luyện cho từng họ và từng mô hình. Cột một ngưỡng lấy "
         "từ lần chạy đã bỏ các mẫu nằm ở hai họ.")
    R.table("lofofull", "Recall trên họ bị loại khỏi tập huấn luyện",
            ["Họ bị loại", "Số dòng", "LogReg", "Random Forest", "LightGBM", "Một ngưỡng"],
            [[f, num(per[f, "lightgbm"]["n_family_test"])] + [vn(float(per[f, m]["family_recall"])) for m, _ in MODELS] +
             [vn(float(ONE_ROWS[f]["family_recall"]))] for f in fams],
            [4.4, 1.9, 2.1, 2.9, 2.5, 2.2], size=10, source="results/lofo_per_family.csv, results/sensitivity_lofo.csv.")

    R.H1("PHỤ LỤC B: KẾT QUẢ THỰC NGHIỆM BỔ SUNG", "B")
    body("Bảng {T:perfold} là kết quả của từng fold trong kiểm định chéo 10 fold, dùng để vẽ Hình {F:folds} và tính khoảng tin cậy "
         "bootstrap.")
    pf = {(r["model"], int(r["fold"])): r for r in PER_FOLD}
    R.table("perfold", "Macro-F1 và FPR của từng fold", ["Fold", "Macro-F1 LogReg", "Macro-F1 RF", "Macro-F1 LightGBM",
                                                        "FPR % LogReg", "FPR % RF", "FPR % LightGBM"],
            [[str(k + 1)] + [vn(float(pf[m, k]["macro_f1"])) for m, _ in MODELS] +
             [vn(float(pf[m, k]["fpr"]) * 100, 3) for m, _ in MODELS] for k in range(10)],
            [1.3, 2.5, 2.3, 2.6, 2.4, 2.2, 2.7], size=10.5, source="results/cv_per_fold.csv.")
    body("Bảng {T:auroc} là AUROC khi dùng riêng từng đặc trưng trong 52 đặc trưng, sắp theo mức độ tách hai lớp (|AUROC − 0,5| "
         "giảm dần). Giá trị gần 0 nghĩa là đặc trưng càng cao thì càng nghiêng về Benign.")
    feats = sorted(AU, key=lambda f: -abs(AU[f] - 0.5))
    half = (len(feats) + 1) // 2
    R.table("auroc", "AUROC của 52 đặc trưng khi dùng riêng", ["Đặc trưng", "AUROC", "Đặc trưng", "AUROC"],
            [[feats[i], vn(AU[feats[i]], 3)] + ([feats[i + half], vn(AU[feats[i + half]], 3)] if i + half < len(feats) else ["", ""])
             for i in range(half)], [5.9, 2.1, 5.9, 2.1], left_cols=(0, 2), size=10, source="results/report_extra.json.")

    R.H1("PHỤ LỤC C: MÃ NGUỒN VÀ HƯỚNG DẪN CHẠY LẠI", "C")
    body("Mã nguồn nằm trong thư mục src, dữ liệu gốc trong data, kết quả trong results. Cài thư viện bằng "
         "pip install -r requirements.txt rồi chạy lần lượt từ thư mục gốc của đồ án:")
    R.code([
        "python src/data_prep.py            # làm sạch, tạo mã nhóm",
        "python src/run_experiment.py       # kiểm định chéo 10 fold, 3 mô hình",
        "python src/explain.py              # SHAP và độ ổn định",
        "python src/ablation.py             # ablation",
        "python src/demo.py                 # demo, khoảng 10-15 giây",
        "python src/leave_one_family_out.py # LOFO, vài phút",
        "python src/bootstrap_ci.py         # khoảng tin cậy bootstrap",
        "python src/sensitivity_checks.py   # kiểm tra độ nhạy, khoảng 4 phút",
        "python src/make_final_charts.py    # biểu đồ dùng chung cho báo cáo và slide",
        "python src/make_report_figures.py  # sơ đồ và biểu đồ riêng của báo cáo",
        "python src/build_report_final.py   # dựng báo cáo Word và PDF",
    ])
    body("Mọi bước dùng seed 42; mã SHA-256 ở Bảng {T:dataset} dùng để kiểm tra đúng tệp dữ liệu.")


# =========================================================================== MAIN
def render(pages):
    R = build()
    R._replace_refs(R.ref_order)
    assert not any("{" in text for _, _, text in R.entries), [x for x in R.entries if "{" in x[2]]
    R.finish(pages)
    cp = R.doc.core_properties
    cp.author = cp.last_modified_by = "Đinh Ngọc Kim Ngân"
    cp.title = "Báo cáo cuối kỳ - Phân tích bộ nhớ malware trên bộ dữ liệu CIC-MalMem-2022"
    cp.subject, cp.comments, cp.keywords, cp.revision = "Đề tài DT088", "", "", 1
    cp.created = cp.modified = datetime.datetime.now()
    return R


def main():
    draft_only = "--draft" in sys.argv  # build into build/report only, e.g. with REPORT_LINE=1.15 to compare lengths
    TMP.mkdir(parents=True, exist_ok=True)
    pages = None
    for attempt in range(3):
        R = render(pages)
        draft = TMP / OUT.name
        R.doc.save(draft)
        pdf = to_pdf(draft, TMP)
        found, n_pages = find_pages(pdf, R.entries)
        missing = [e[2] for e, p_ in zip(R.entries, found) if p_ == "?"]
        print(f"pass {attempt + 1}: {n_pages} trang, {len(missing)} mục chưa tìm thấy trang", missing[:5])
        if found == pages:
            break
        pages = found
    if draft_only:
        return
    try:
        shutil.copyfile(draft, OUT)
        shutil.copyfile(pdf, OUT.with_suffix(".pdf"))
    except PermissionError:
        sys.exit(f"Không ghi được {OUT.name}: tệp đang mở trong WPS/Word. Đóng tệp rồi chạy lại. Bản nháp: {draft}")
    print("Saved", OUT.name, "and", OUT.with_suffix(".pdf").name, "-", n_pages, "pages")


if __name__ == "__main__":
    main()
