# -*- coding: utf-8 -*-
"""Kiem tra before-push: cau truc DOCX, PDF, trang, TOC/LOF/LOT, ky tu tho.
Chay: python report/scripts/verify.py
"""
import os
import re
import sys
from docx import Document
from docx.shared import Cm

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DOCX = os.path.join(ROOT, "bao-cao-thiet-ke-luan-ly-so.docx")
PDF = os.path.join(ROOT, "bao-cao-thiet-ke-luan-ly-so.pdf")

ok = True


def check(cond, msg):
    global ok
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond:
        ok = False


check(os.path.exists(DOCX), "DOCX ton tai")
check(os.path.exists(PDF), "PDF ton tai")

doc = Document(DOCX)
sec = doc.sections[0]
check(abs(sec.page_width.cm - 21.0) < 0.05, "A4 width 21.0 cm")
check(abs(sec.page_height.cm - 29.7) < 0.05, "A4 height 29.7 cm")
check(abs(sec.left_margin.cm - 3.0) < 0.05, "Left margin 3.0 cm")
check(abs(sec.right_margin.cm - 2.0) < 0.05, "Right margin 2.0 cm")
check(abs(sec.top_margin.cm - 2.0) < 0.05, "Top margin 2.0 cm")
check(abs(sec.bottom_margin.cm - 2.0) < 0.05, "Bottom margin 2.0 cm")
check(sec.different_first_page_header_footer, "Different First Page bat")
check(not sec.first_page_footer.paragraphs[0].text.strip(), "Footer trang bia trong")

xml = doc.element.xml
for instr in ('TOC \\o "1-3"', 'TOC \\h \\z \\c "Figure"', 'TOC \\h \\z \\c "Table"'):
    check(instr in xml, "Co field: " + instr)
check(r'SEQ Figure \* ARABIC \s 1' in xml, "Co SEQ Figure (LOF)")
check(r'SEQ Table \* ARABIC \s 1' in xml, "Co SEQ Table (LOT)")

styles = [s.name for s in doc.styles]
for s in ("Heading 1", "Heading 2", "Heading 3", "Caption"):
    check(s in styles, "Co Word style: " + s)

texts = [p.text for p in doc.paragraphs]
full = "\n".join(texts)
check(all(("Mục 0%d." % i) in full for i in range(1, 8)), "Du 7 muc theo slide Canva")
cap_fig = sum(1 for t in texts if t.startswith("Hình ") and "." in t[:12])
cap_tab = sum(1 for t in texts if t.startswith("Bảng ") and "." in t[:12])
check(cap_fig >= 8, "So caption hinh >= 8 (thay %d)" % cap_fig)
check(cap_tab >= 15, "So caption bang >= 15 (thay %d)" % cap_tab)
check(len(doc.inline_shapes) >= 8, "So anh nhung >= 8 (thay %d)" % len(doc.inline_shapes))

# Bieu mau tho khong duoc con lai trong van ban (code duoc phep o daon CODE)
bad = []
for t in texts:
    for token in ("**", "## ", "```", "$", "\\begin", "出境", "單", "重建", "Several", "several"):
        if token in t and token not in ("$",):
            bad.append(token)
            break
check(not bad, "Khong con ky tu Markdown/LaTeX/CJK tho: " + str(sorted(set(bad))))

if os.path.exists(PDF):
    import pymupdf
    d = pymupdf.open(PDF)
    check(20 <= d.page_count <= 30, "So trang PDF 20-30 (thay %d)" % d.page_count)
    ptext = "\n".join(page.get_text() for page in d)
    for key in ("Mục lục", "Danh mục hình", "Danh mục bảng", "Danh mục chữ viết tắt",
                "Mục 01.", "Mục 07.", "TS. Trần Thị Điểm", "9/9", "27,22", "4.656"):
        check(key in ptext, "PDF co: " + key)
    # kiem tra TOC co so trang (chuoi "...." va so)
    check(ptext.count("...") >= 5 or "......" in ptext, "TOC co dau cham dan")
    d.close()

# Khong commit thu dur
for forbidden in ("node_modules", "__pycache__", ".env"):
    found = []
    for r, ds, fs in os.walk(ROOT):
        if forbidden in ds or forbidden in fs:
            found.append(os.path.relpath(r, ROOT))
    check(not found, "Khong co %s (thay %s)" % (forbidden, found[:3]))

print("\nRESULT:", "PASS" if ok else "FAIL")
sys.exit(0 if ok else 1)
