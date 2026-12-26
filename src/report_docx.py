"""Small Word-writing toolkit for the final report (python-docx + a little raw XML).

What it adds on top of python-docx: chapter-numbered figures, tables and equations referenced by key,
citations numbered in order of first use, native Word equations (OMML), a table of contents and
lists of figures/tables whose cached page numbers come from a LibreOffice render of the same file.
"""
from __future__ import annotations

import os
import re
import subprocess
import unicodedata
from pathlib import Path
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

FONT = "Times New Roman"
PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
             "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid",
             "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
             "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]


def add_ppr(p, xml):
    """Append a child to w:pPr and keep the schema order of its children."""
    pPr = p._p.get_or_add_pPr()
    pPr.append(parse_xml(xml))
    rank = {n: i for i, n in enumerate(PPR_ORDER)}
    kids = sorted(pPr, key=lambda el: rank.get(el.tag.split("}")[1], len(rank)))
    for el in kids:
        pPr.append(el)
LEFT, CENTER, RIGHT, JUSTIFY = (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER,
                                WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.JUSTIFY)
TEXT_WIDTH_CM = 16.0  # A4 21 cm minus margins 3 + 2
LINE = float(os.environ.get("REPORT_LINE", "1.3"))  # body line spacing; the brief asks for 1.3-1.5
# one-letter symbol, underscore, short index: x_i, p̂_i, f_S, m_A,f (not file or parameter names)
SUBSCRIPT = re.compile(r"(?<![\w./])([A-Za-zμφθσρλη]\u0302?)_([A-Za-z0-9]{1,3}(?:,[A-Za-z0-9]{1,2})?)(?![\w*])")
W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
M_NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
SOFFICE = Path.home() / "AppData/Local/Programs/LibreOffice/program/soffice.com"


# ----------------------------------------------------------------------------- OMML
def _mr(text, upright=False):
    sty = '<m:rPr><m:sty m:val="p"/></m:rPr>' if upright else ""
    return (f'<m:r>{sty}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>'
            f'<m:t xml:space="preserve">{escape(text)}</m:t></m:r>')


def v(text):  # italic variable(s)
    return _mr(text)


def t(text):  # upright text, operators, numbers, function names
    return _mr(text, True)


def frac(num, den):
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def sub(base, s):
    return f"<m:sSub><m:e>{base}</m:e><m:sub>{s}</m:sub></m:sSub>"


def sup(base, s):
    return f"<m:sSup><m:e>{base}</m:e><m:sup>{s}</m:sup></m:sSup>"


def subsup(base, s, p):
    return f"<m:sSubSup><m:e>{base}</m:e><m:sub>{s}</m:sub><m:sup>{p}</m:sup></m:sSubSup>"


def nary(op, lo, hi, body):
    hide = "" if hi else '<m:supHide m:val="1"/>'
    return (f'<m:nary><m:naryPr><m:chr m:val="{op}"/><m:limLoc m:val="undOvr"/>{hide}</m:naryPr>'
            f"<m:sub>{lo}</m:sub><m:sup>{hi}</m:sup><m:e>{body}</m:e></m:nary>")


def paren(body, beg="(", end=")"):
    return f'<m:d><m:dPr><m:begChr m:val="{beg}"/><m:endChr m:val="{end}"/></m:dPr><m:e>{body}</m:e></m:d>'


def bar(base):
    return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{base}</m:e></m:bar>'


def hat(base):
    return f'<m:acc><m:accPr><m:chr m:val="̂"/></m:accPr><m:e>{base}</m:e></m:acc>'


def omath(xml):
    return parse_xml(f"<m:oMath {M_NS} {W_NS}>{xml}</m:oMath>")


# ------------------------------------------------------------------------- document
class Report:
    def __init__(self, header_text, footer_text):
        self.doc = Document()
        self.header_text, self.footer_text = header_text, footer_text
        self.chapter = ""
        self.counters = {}
        self.numbers = {}          # "F:key" -> "2.1"
        self.cites = []            # citation keys in order of first use
        self.entries = []          # (kind, level, text) in document order, for TOC and lists
        self.toc_slots = {}        # kind -> placeholder paragraph
        self._setup()
        zoom = self.doc.settings.element.find(qn("w:zoom"))
        if zoom is not None and zoom.get(qn("w:percent")) is None:
            zoom.set(qn("w:percent"), "100")

    # ---------------------------------------------------------------- styles, pages
    def _setup(self):
        sec = self.doc.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = Cm(3), Cm(2), Cm(2), Cm(2)
        sec.header_distance = sec.footer_distance = Cm(1)
        S = self.doc.styles

        def font(st, size, bold=False, italic=False):
            st.font.name, st.font.size, st.font.bold, st.font.italic = FONT, Pt(size), bold, italic
            st.font.color.rgb = RGBColor(0, 0, 0)
            rf = st.element.get_or_add_rPr().get_or_add_rFonts()
            for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
                rf.set(qn(a), FONT)
            for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                rf.attrib.pop(qn(a), None)

        def par(st, align, before, after, line, indent=None, keep=False):
            f = st.paragraph_format
            f.alignment, f.space_before, f.space_after, f.line_spacing = align, Pt(before), Pt(after), line
            if indent is not None:
                f.first_line_indent = Cm(indent)
            f.keep_with_next = keep
            f.widow_control = True

        font(S["Normal"], 13)
        par(S["Normal"], JUSTIFY, 0, 3, LINE, 1.0)
        for lvl, size, align, before, after in [(1, 16, CENTER, 0, 12), (2, 14, LEFT, 8, 4), (3, 13, LEFT, 6, 2)]:
            st = S[f"Heading {lvl}"]
            font(st, size, True)
            par(st, align, before, after, 1.2, 0, True)
            st.paragraph_format.keep_together = True
        S["Heading 1"].paragraph_format.page_break_before = True
        font(S["Caption"], 12, italic=True)
        par(S["Caption"], CENTER, 3, 10, 1.1, 0)
        tb = S.add_style("Ten Bang", 1)
        tb.base_style = S["Normal"]
        font(tb, 12, bold=True)
        par(tb, CENTER, 8, 4, 1.1, 0, True)
        src = S.add_style("Nguon", 1)
        src.base_style = S["Normal"]
        font(src, 11, italic=True)
        par(src, LEFT, 2, 10, 1.1, 0)
        font(S["List Bullet"], 13)
        par(S["List Bullet"], JUSTIFY, 0, 2, LINE, 0)
        for name, indent, bold in [("toc 1", 0, True), ("toc 2", 0.6, False), ("toc 3", 1.2, False),
                                   ("table of figures", 0, False)]:
            st = S.add_style(name, 1, builtin=True)
            st.base_style = S["Normal"]
            font(st, 12, bold)
            par(st, LEFT, 2 if name == "toc 1" else 0, 0, 1.0, 0)
            st.paragraph_format.left_indent = Cm(indent)
            st.paragraph_format.right_indent = Cm(0.8)
            st.paragraph_format.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        S["table of figures"].paragraph_format.left_indent = Cm(1.6)
        S["table of figures"].paragraph_format.first_line_indent = Cm(-1.6)

    @staticmethod
    def _sect_xml(sec, tag, attrs=None, children=""):
        old = sec._sectPr.find(qn(f"w:{tag}"))
        if old is not None:
            sec._sectPr.remove(old)
        a = " ".join(f'w:{k}="{val}"' for k, val in (attrs or {}).items())
        el = parse_xml(f"<w:{tag} {W_NS} {a}>{children}</w:{tag}>")
        # pgNumType and pgBorders must come before cols/docGrid in sectPr
        anchor = sec._sectPr.find(qn("w:cols"))
        (anchor.addprevious(el) if anchor is not None else sec._sectPr.append(el))

    def cover_border(self):
        b = "".join(f'<w:{s} w:val="{k}" w:sz="24" w:space="24" w:color="000000"/>' for s, k in
                    [("top", "thickThinSmallGap"), ("left", "thickThinSmallGap"),
                     ("bottom", "thinThickSmallGap"), ("right", "thinThickSmallGap")])
        self._sect_xml(self.doc.sections[0], "pgBorders", {"offsetFrom": "page"}, b)

    def new_section(self, kind):
        """kind: 'front' (roman page numbers, no header) or 'main' (header, footer, arabic from 1)."""
        sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
        sec.header.is_linked_to_previous = False
        sec.footer.is_linked_to_previous = False
        for part in (sec.header, sec.footer):
            for p in part.paragraphs[1:]:
                p._p.getparent().remove(p._p)
            part.paragraphs[0].text = ""
        old = sec._sectPr.find(qn("w:pgBorders"))
        if old is not None:
            sec._sectPr.remove(old)
        if kind == "front":
            self._sect_xml(sec, "pgNumType", {"fmt": "lowerRoman", "start": "1"})
            fp = sec.footer.paragraphs[0]
            fp.alignment = CENTER
            self.field(fp, "PAGE", "i", size=12)
        else:
            self._sect_xml(sec, "pgNumType", {"fmt": "decimal", "start": "1"})
            hp = sec.header.paragraphs[0]
            hp.paragraph_format.first_line_indent = Cm(0)
            r = hp.add_run(self.header_text)
            r.font.size, r.italic = Pt(11), True
            self._border(hp, "bottom")
            fp = sec.footer.paragraphs[0]
            fp.paragraph_format.first_line_indent = Cm(0)
            for pos in (Inches(3.25), Inches(6.5)):  # default tabs of the Footer style
                fp.paragraph_format.tab_stops.add_tab_stop(pos, WD_TAB_ALIGNMENT.CLEAR)
            fp.paragraph_format.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
            r = fp.add_run(self.footer_text + "\t")
            r.font.size = Pt(11)
            self.field(fp, "PAGE", "1", size=11)
            self._border(fp, "top")
        return sec

    @staticmethod
    def _border(p, side):
        add_ppr(p, f'<w:pBdr {W_NS}><w:{side} w:val="single" w:sz="6" w:space="3" w:color="000000"/></w:pBdr>')

    # ------------------------------------------------------------------- text helpers
    @staticmethod
    def field(p, code, shown, size=None, bold=None):
        for kind in ("begin", "instr", "separate", "text", "end"):
            r = p.add_run()
            if size:
                r.font.size = Pt(size)
            if bold is not None:
                r.bold = bold
            if kind == "instr":
                el = OxmlElement("w:instrText")
                el.set(qn("xml:space"), "preserve")
                el.text = f" {code} "
                r._r.append(el)
            elif kind == "text":
                r.text = shown
            else:
                el = OxmlElement("w:fldChar")
                el.set(qn("w:fldCharType"), kind)
                r._r.append(el)

    @staticmethod
    def rich(p, text, size=None, bold=False, italic=False):
        """**bold** and __italic__ inside text; math-style x_i becomes x with subscript i."""
        for part in re.split(r"(\*\*.+?\*\*|__.+?__)", text):
            if not part:
                continue
            b, i = bold, italic
            if part.startswith("**"):
                part, b = part[2:-2], True
            elif part.startswith("__"):
                part, i = part[2:-2], True
            for k, piece in enumerate(SUBSCRIPT.split(part)):
                if not piece:
                    continue
                r = p.add_run(piece)
                r.bold, r.italic = b, i
                r.font.subscript = k % 3 == 2 or None
                if size:
                    r.font.size = Pt(size)
        return p

    def P(self, text="", align=None, size=None, bold=False, italic=False, before=None, after=None,
          indent=None, style=None, keep=False, line=None):
        p = self.doc.add_paragraph(style=style)
        f = p.paragraph_format
        if align is not None:
            p.alignment = align
        if before is not None:
            f.space_before = Pt(before)
        if after is not None:
            f.space_after = Pt(after)
        if indent is not None:
            f.first_line_indent = Cm(indent)
        if line is not None:
            f.line_spacing = line
        f.keep_with_next = keep or None
        return self.rich(p, text, size, bold, italic)

    def body(self, *paragraphs):
        for text in paragraphs:
            self.P(text)

    def lead(self, text):
        """Body paragraph that introduces a list or a table: kept with what follows."""
        return self.P(text, keep=True)

    def bullets(self, *items):
        for text in items:
            p = self.doc.add_paragraph(style="List Bullet")
            p.paragraph_format.left_indent = Cm(1.4)
            p.paragraph_format.first_line_indent = Cm(-0.5)
            self.rich(p, text)

    def code(self, lines, size=10):
        for i, line in enumerate(lines):
            p = self.doc.add_paragraph()
            f = p.paragraph_format
            p.alignment = LEFT
            f.first_line_indent, f.left_indent, f.line_spacing = Cm(0), Cm(0.8), 1.0
            f.space_after = Pt(8 if i == len(lines) - 1 else 0)
            f.keep_with_next = i < len(lines) - 1
            add_ppr(p, f'<w:shd {W_NS} w:val="clear" w:color="auto" w:fill="F2F2F2"/>')
            r = p.add_run(line or " ")
            r.font.size = Pt(size)
            rf = r._r.get_or_add_rPr().get_or_add_rFonts()
            for a in ("w:ascii", "w:hAnsi", "w:cs"):
                rf.set(qn(a), "Consolas")

    # ---------------------------------------------------------------- headings, TOC
    def H1(self, text, chapter=None, toc=True, page_break=True):
        if chapter is not None:
            self.chapter = chapter
        h = self.doc.add_heading(text, 1)
        h.paragraph_format.page_break_before = page_break
        if toc:
            self.entries.append(("toc", 1, text))
        else:  # MỤC LỤC itself: Heading look, kept out of the outline
            h.style = self.doc.styles["Normal"]
            h.alignment = CENTER
            h.paragraph_format.first_line_indent = Cm(0)
            h.paragraph_format.page_break_before = page_break
            h.paragraph_format.space_after = Pt(14)
            for r in h.runs:
                r.bold, r.font.size = True, Pt(16)
        return h

    def H2(self, text):
        self.doc.add_heading(text, 2)
        self.entries.append(("toc", 2, text))

    def H3(self, text):
        self.doc.add_heading(text, 3)
        self.entries.append(("toc", 3, text))

    def slot(self, kind):
        """Placeholder for the TOC ('toc') or a list ('Hinh', 'Bang'); filled by finish()."""
        self.toc_slots[kind] = self.doc.add_paragraph()

    # -------------------------------------------------------- numbering and references
    def _next(self, kind, key):
        n = self.counters.get((kind, self.chapter), 0) + 1
        self.counters[(kind, self.chapter)] = n
        label = f"{self.chapter}.{n}"
        assert f"{kind}:{key}" not in self.numbers, key
        self.numbers[f"{kind}:{key}"] = label
        return label, n

    def caption(self, kind, key, text):
        word, seq, style = {"F": ("Hình", "Hinh", "Caption"), "T": ("Bảng", "Bang", "Ten Bang")}[kind]
        label, n = self._next(kind, key)
        p = self.doc.add_paragraph(style=style)
        p.add_run(f"{word} {self.chapter}.")
        # \r 1 restarts the count at each chapter's first caption (LibreOffice ignores \s)
        self.field(p, f"SEQ {seq} \\* ARABIC" + (" \\r 1" if n == 1 else ""), str(n))
        self.rich(p, f": {text}")
        self.entries.append((seq, 1, f"{word} {label}: {text}"))
        return p

    def figure(self, key, path, text, width_cm, source=None):
        p = self.doc.add_paragraph()
        p.alignment = CENTER
        f = p.paragraph_format
        f.first_line_indent, f.space_before, f.space_after, f.line_spacing = Cm(0), Pt(6), Pt(0), 1.0
        f.keep_with_next = True
        p.add_run().add_picture(str(path), width=Cm(width_cm))
        cap = self.caption("F", key, text)
        if source:
            cap.paragraph_format.space_after = Pt(0)
            s = self.P(f"Nguồn: {source}", style="Nguon", align=CENTER)
            s.paragraph_format.space_after = Pt(10)

    def table(self, key, text, header, rows, widths, size=11.5, left_cols=(0,), bold_rows=(), source=None,
              header_rows=None):
        assert abs(sum(widths) - TEXT_WIDTH_CM) < 0.6 or sum(widths) < TEXT_WIDTH_CM, (key, sum(widths))
        if key:
            self.caption("T", key, text)
        tbl = self.doc.add_table(rows=0, cols=len(header))
        tbl.style = "Table Grid"
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        for col, w in zip(tbl.columns, widths):
            col.width = Cm(w)
        allrows = [header, *rows]
        for ri, row in enumerate(allrows):
            tr = tbl.add_row()
            trPr = tr._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            if ri == 0:
                trPr.append(OxmlElement("w:tblHeader"))
            for ci, value in enumerate(row):
                cell = tr.cells[ci]
                cell.width = Cm(widths[ci])
                p = cell.paragraphs[0]
                p.alignment = LEFT if (ci in left_cols and ri) else CENTER
                f = p.paragraph_format
                f.first_line_indent, f.line_spacing, f.space_before, f.space_after = Cm(0), 1.05, Pt(2), Pt(2)
                f.keep_with_next = ri < len(allrows) - 1 and len(allrows) <= 16
                self.rich(p, str(value), size, bold=ri == 0 or (ri - 1) in bold_rows)
                if ri == 0:
                    cell._tc.get_or_add_tcPr().append(parse_xml(
                        f'<w:shd {W_NS} w:val="clear" w:color="auto" w:fill="E7E6E6"/>'))
                    cell.vertical_alignment = 1
        if source:
            self.P(f"Nguồn: {source}", style="Nguon")
        else:
            gap = self.P("", after=6, size=4)
            gap.paragraph_format.line_spacing = 0.8

    def equation(self, key, xml):
        label, _ = self._next("E", key)
        p = self.doc.add_paragraph()
        f = p.paragraph_format
        f.first_line_indent, f.space_before, f.space_after = Cm(0), Pt(4), Pt(6)
        f.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM / 2), WD_TAB_ALIGNMENT.CENTER)
        f.tab_stops.add_tab_stop(Cm(TEXT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)
        p.add_run("\t")
        p._p.append(omath(xml))
        p.add_run(f"\t({label})")

    def where(self, *items):
        """'trong đó:' block under an equation."""
        self.P("trong đó:", indent=0, after=2, keep=True)
        for text in items:
            p = self.P(text, indent=-0.5, after=2)
            p.paragraph_format.left_indent = Cm(1.5)
        self.doc.paragraphs[-1].paragraph_format.space_after = Pt(6)

    def inline_math(self, text_before, xml, text_after=""):
        p = self.P(text_before)
        p._p.append(omath(xml))
        self.rich(p, text_after)
        return p

    # --------------------------------------------------------------------- finishing
    def _replace_refs(self, ref_order):
        pat = re.compile(r"\{([FTEC]):([^}]+)\}")

        def sub_one(m):
            kind, key = m.group(1), m.group(2)
            if kind == "C":
                return "[" + ", ".join(str(ref_order.index(k) + 1) for k in key.split(",")) + "]"
            return self.numbers[f"{kind}:{key}"]

        body = self.doc.element.body
        for el in body.iter(qn("w:t")):
            if el.text and "{" in el.text:
                el.text = pat.sub(sub_one, el.text)

    def cite_order(self):
        order = []
        for el in self.doc.element.body.iter(qn("w:t")):
            for m in re.finditer(r"\{C:([^}]+)\}", el.text or ""):
                for k in m.group(1).split(","):
                    if k not in order:
                        order.append(k)
        return order

    def finish(self, pages):
        """Fill TOC and lists. pages: list of page labels aligned with self.entries, or None."""
        pages = pages or ["0"] * len(self.entries)
        groups = {"toc": "TOC \\o \"1-3\" \\h \\z \\u", "Hinh": "TOC \\h \\z \\c \"Hinh\"", "Bang": "TOC \\h \\z \\c \"Bang\""}
        for kind, code in groups.items():
            slot = self.toc_slots[kind]
            items = [(lvl, text, pg) for (k, lvl, text), pg in zip(self.entries, pages) if k == kind]
            paras = []
            for i, (lvl, text, pg) in enumerate(items):
                style = f"toc {lvl}" if kind == "toc" else "table of figures"
                p = self.doc.add_paragraph(style=style)
                if i == 0:
                    self.field_begin(p, code)
                p.add_run(f"{text}\t{pg}")
                if i == len(items) - 1:
                    r = p.add_run()
                    el = OxmlElement("w:fldChar")
                    el.set(qn("w:fldCharType"), "end")
                    r._r.append(el)
                paras.append(p)
            for p in paras:
                slot._p.addprevious(p._p)
            slot._p.getparent().remove(slot._p)

    @staticmethod
    def field_begin(p, code):
        for kind in ("begin", "instr", "separate"):
            r = p.add_run()
            if kind == "instr":
                el = OxmlElement("w:instrText")
                el.set(qn("xml:space"), "preserve")
                el.text = f" {code} "
            else:
                el = OxmlElement("w:fldChar")
                el.set(qn("w:fldCharType"), kind)
            r._r.append(el)


# ------------------------------------------------------------------- page numbers
def to_pdf(docx_path: Path, outdir: Path) -> Path:
    outdir.mkdir(parents=True, exist_ok=True)
    subprocess.run([str(SOFFICE), "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(docx_path)],
                   check=True, capture_output=True, timeout=600)
    return outdir / (docx_path.stem + ".pdf")


def _norm(s):
    s = unicodedata.normalize("NFC", s).replace("\u00a0", " ")
    return re.sub(r"\s+", " ", s).strip()


def find_pages(pdf_path: Path, entries):
    """Page label of each entry, searching forward in document order and skipping TOC lines."""
    import pymupdf

    doc = pymupdf.open(str(pdf_path))
    pages = []
    for page in doc:
        lines = [_norm(l) for l in page.get_text().splitlines() if l.strip()]
        # LibreOffice writes header and footer text first on each page
        label = next((l for l in lines[:4] + lines[-3:] if re.fullmatch(r"\d+|[ivxlcdm]+", l)), "?")
        # join lines so wrapped headings/captions still match
        pages.append((label, lines))
    out, cursor = [], 0
    for kind, lvl, text in entries:
        target = _norm(text)[:38]
        found = None
        for pi in range(cursor, len(pages)):
            lines = pages[pi][1]
            for li, l in enumerate(lines):
                joined = _norm(l + " " + (lines[li + 1] if li + 1 < len(lines) else ""))
                if joined.replace(" ", "").startswith(target.replace(" ", "")) and ". . ." not in l and "...." not in l and "…" not in l \
                        and not re.search(r"\s\d+$", l if len(l) > len(target) + 3 else ""):
                    found = pi
                    break
            if found is not None:
                break
        if found is None:
            out.append("?")
            continue
        cursor = found
        out.append(pages[found][0])
    return out, len(doc)
