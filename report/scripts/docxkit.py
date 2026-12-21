# -*- coding: utf-8 -*-
"""Tiện ích python-docx cho báo cáo Thiết kế luận lý số (VJU - CSE3036).

Các rule định dạng được áp dụng tập trung tại đây:
- A4 dọc, lề Trái 3,0 cm / Phải 2,0 cm / Trên 2,0 cm / Dưới 2,0 cm.
- Times New Roman 14pt (eastAsia included), giãn dòng 1,4, justify.
- Code/URL: Consolas 9,5pt, căn trái. Bảng/chú thích: 10-11pt.
- Heading 1/2/3 và Caption là Word style gốc; caption có SEQ field để TOC/LOF/LOT cập nhật.
- Trang bìa: Different First Page, không header/footer/số trang.
"""
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BODY_FONT = "Times New Roman"
CODE_FONT = "Consolas"
BODY_SIZE = 13
TABLE_SIZE = 10
CAPTION_SIZE = 10.5
CODE_SIZE = 9.5


def set_run_font(run, name=BODY_FONT, size=BODY_SIZE, bold=False, italic=False,
                 color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), name)
    return run


def set_style_font(style, name=BODY_FONT, size=BODY_SIZE, bold=False, italic=False):
    style.font.name = name
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.italic = italic
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), name)
    return style


def add_field(paragraph, instruction, placeholder="1", name=BODY_FONT, size=BODY_SIZE):
    """Chen mot Word field (TOC, SEQ, PAGE ...) vao cuoi doan van."""
    run = paragraph.add_run()
    set_run_font(run, name=name, size=size)
    r = run._r
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    begin.set(qn("w:dirty"), "true")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    sep = OxmlElement("w:fldChar")
    sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t")
    txt.text = placeholder
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (begin, instr, sep, txt, end):
        r.append(el)
    return run


def setup_document():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(2.0)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.header_distance = Cm(1.0)
    sec.footer_distance = Cm(1.0)
    sec.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    set_style_font(normal, BODY_FONT, BODY_SIZE)
    pf = normal.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.line_spacing = 1.35
    pf.space_after = Pt(4)
    pf.widow_control = True

    for name, size, color in (("Heading 1", 15, (0x16, 0x3A, 0x63)),
                              ("Heading 2", 14, (0x1B, 0x4E, 0x80)),
                              ("Heading 3", 13, (0x2E, 0x6C, 0xA4))):
        st = doc.styles[name]
        set_style_font(st, BODY_FONT, size, bold=True)
        st.font.color.rgb = RGBColor(*color)
        spf = st.paragraph_format
        spf.alignment = WD_ALIGN_PARAGRAPH.LEFT
        spf.line_spacing = 1.25
        spf.space_before = Pt(12)
        spf.space_after = Pt(6)
        spf.keep_with_next = True
        spf.keep_together = True

    cap = doc.styles["Caption"]
    set_style_font(cap, BODY_FONT, CAPTION_SIZE)
    cap.font.color.rgb = RGBColor(0x33, 0x44, 0x5C)
    cpf = cap.paragraph_format
    cpf.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cpf.line_spacing = 1.15
    cpf.space_before = Pt(3)
    cpf.space_after = Pt(8)
    cpf.keep_together = True

    for i, size in ((1, 11), (2, 10.5), (3, 10)):
        nm = "TOC %d" % i
        if nm in [s.name for s in doc.styles]:
            st = doc.styles[nm]
            set_style_font(st, BODY_FONT, size, bold=(i == 1))
            spf = st.paragraph_format
            spf.alignment = WD_ALIGN_PARAGRAPH.LEFT
            spf.space_after = Pt(4 if i == 1 else 2)
            spf.line_spacing = 1.15
            # tab lead cham den, so trang that do Word cap nhat
            tabs = spf.tab_stops
            tabs.clear_all()
            tabs.add_tab_stop(Cm(16.0), WD_ALIGN_PARAGRAPH.RIGHT, 2)

    # Bat Word tu cap nhat tat ca field khi mo tai lieu
    settings = doc.settings.element
    uf = OxmlElement("w:updateFields")
    uf.set(qn("w:val"), "true")
    settings.append(uf)

    # Footer: so trang o giua; trang bia (first page) de trong
    footer = sec.footer
    fp = footer.paragraphs[0]
    fp.text = ""
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp.paragraph_format.space_before = Pt(0)
    add_field(fp, "PAGE", "2", size=12)
    # Dam bao header/trang bia hoan toan trong
    sec.first_page_header.paragraphs[0].text = ""
    sec.first_page_footer.paragraphs[0].text = ""
    return doc


def para(doc, text="", size=BODY_SIZE, bold=False, italic=False,
         align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, space_after=4,
         line_spacing=1.35, keep_next=False):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = line_spacing
    pf.space_after = Pt(space_after)
    pf.widow_control = True
    pf.keep_with_next = keep_next
    if indent:
        pf.first_line_indent = Cm(0.7)
    if text:
        set_run_font(p.add_run(text), size=size, bold=bold, italic=italic)
    return p


def heading(doc, text, level=1, new_page=False):
    p = doc.add_paragraph(style="Heading %d" % level)
    if new_page:
        p.paragraph_format.page_break_before = True
    set_run_font(p.add_run(text), size={1: 15, 2: 14, 3: 13}[level], bold=True)
    return p


def pagebreak(doc):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    p.add_run().add_break(WD_BREAK.PAGE)
    return p


def add_toc_field(doc, kind="toc"):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.15
    if kind == "toc":
        add_field(p, 'TOC \\o "1-3" \\h \\z \\u', "Nhan chuot phai > Update Field de cap nhat")
    elif kind == "lof":
        add_field(p, 'TOC \\h \\z \\c "Figure"', "Cap nhat danh muc hinh")
    elif kind == "lot":
        add_field(p, 'TOC \\h \\z \\c "Table"', "Cap nhat danh muc bang")
    return p


class Counter(object):
    def __init__(self):
        self.chapter = 0
        self.fig = 0
        self.tab = 0

    def set_chapter(self, n):
        self.chapter = n
        self.fig = 0
        self.tab = 0

    def next_fig(self):
        self.fig += 1
        return "%d.%d" % (self.chapter, self.fig)

    def next_tab(self):
        self.tab += 1
        return "%d.%d" % (self.chapter, self.tab)


def caption(doc, counter, text, kind="figure"):
    """Caption co SEQ field de Word tao Danh muc hinh/bang tu dong."""
    p = doc.add_paragraph(style="Caption")
    if kind == "figure":
        number = counter.next_fig()
        set_run_font(p.add_run("Hình " + number.rsplit(".", 1)[0] + "."), size=CAPTION_SIZE)
        add_field(p, r'SEQ Figure \* ARABIC \s 1', number.rsplit(".", 1)[1],
                  name=BODY_FONT, size=CAPTION_SIZE)
        set_run_font(p.add_run(". " + text), size=CAPTION_SIZE)
        p.paragraph_format.keep_with_previous = True
    else:
        number = counter.next_tab()
        set_run_font(p.add_run("Bảng " + number.rsplit(".", 1)[0] + "."), size=CAPTION_SIZE)
        add_field(p, r'SEQ Table \* ARABIC \s 1', number.rsplit(".", 1)[1],
                  name=BODY_FONT, size=CAPTION_SIZE)
        set_run_font(p.add_run(". " + text), size=CAPTION_SIZE)
        p.paragraph_format.keep_with_next = True
    return p


def shade_paragraph(p, fill="F2F4F7"):
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def code(doc, lines, size=CODE_SIZE):
    if isinstance(lines, str):
        lines = lines.split("\n")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.left_indent = Cm(0.4)
    pf.right_indent = Cm(0.2)
    pf.line_spacing = 1.12
    pf.space_before = Pt(2)
    pf.space_after = Pt(8)
    pf.keep_together = True
    shade_paragraph(p)
    set_run_font(p.add_run("\n".join(lines)), name=CODE_FONT, size=size)
    return p


def figure(doc, counter, path, text, width_cm=15.0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(0)
    p.add_run().add_picture(path, width=Cm(width_cm))
    caption(doc, counter, text, kind="figure")
    return p


def _set_cell_text(cell, text, size=TABLE_SIZE, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = 1.12
    pf.space_before = Pt(1)
    pf.space_after = Pt(1)
    pf.widow_control = False
    set_run_font(p.add_run(str(text)), size=size, bold=bold)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return p


def table(doc, counter, headers, rows, widths, title, aligns=None, size=TABLE_SIZE):
    """Bang co caption TREN, chieu rong co dinh, lap lai dong tieu de, khong tach dong."""
    caption(doc, counter, title, kind="table")
    ncols = len(headers)
    t = doc.add_table(rows=1, cols=ncols)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    for i, w in enumerate(widths):
        t.columns[i].width = Cm(w)
    aligns = aligns or [WD_ALIGN_PARAGRAPH.LEFT] * ncols
    for i, h in enumerate(headers):
        _set_cell_text(t.rows[0].cells[i], h, size=size, bold=True, align=aligns[i])
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    th.set(qn("w:val"), "true")
    trPr.append(th)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            _set_cell_text(cells[i], val, size=size, align=aligns[i])
        for i, w in enumerate(widths):
            cells[i].width = Cm(w)
    # Khong cho tach mot dong qua 2 trang
    for r in t.rows:
        pr = r._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit")
        pr.append(cs)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def note(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(0.3)
    p.paragraph_format.line_spacing = 1.2
    p.paragraph_format.space_after = Pt(8)
    set_run_font(p.add_run(text), size=10.5, italic=True, color=(0x55, 0x5F, 0x6B))
    return p
