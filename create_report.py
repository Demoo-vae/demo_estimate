# -*- coding: utf-8 -*-
import sys
sys.path.insert(0, r"C:\Users\17839\.cache\codex-runtimes\codex-primary-runtime\dependencies\python")
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

doc = Document()
for section in doc.sections:
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)
style = doc.styles["Normal"]
style.font.name = "SimSun"
style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn("w:eastAsia"), "SimSun")
style.paragraph_format.line_spacing = 1.5

def sc(cell, color):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>'))

def sf(run, name="SimSun", size=12, bold=False):
    run.font.name = name
    run.font.bold = bold
    run.element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)

def ap(text, name="SimSun", size=12, bold=False, align=None, before=0, after=0, ls=1.5):
    p = doc.add_paragraph()
    r = p.add_run(text)
    sf(r, name, size, bold)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = ls
    return p

def heading(text, level=1):
    sz = 14 if level == 1 else 12
    return ap(text, "SimHei", sz, True, before=12, after=6)

print("Creating document...")
for _ in range(4):
    ap("")
ap("\u5e7f \u5dde \u5927 \u5b66", "SimHei", 26, True, WD_ALIGN_PARAGRAPH.CENTER, 0, 0, 2)
ap("")
ap("\u8bfe \u7a0b \u8bbe \u8ba1 \u62a5 \u544a", "SimHei", 22, True, WD_ALIGN_PARAGRAPH.CENTER, 0, 0, 2)
for _ in range(3):
    ap("")
cover_info = [
    ("\u9879\u76ee\u540d\u79f0\uff1a", "\u82f1\u8bed\u8bcd\u6c47\u91cf\u4f30\u7b97\u5de5\u5177"),
    ("\u5b66    \u9662\uff1a", "\u8ba1\u7b97\u673a\u79d1\u5b66\u4e0e\u7f51\u7edc\u5de5\u7a0b\u5b66\u9662"),
    ("\u4e13\u4e1a\u5e74\u7ea7\uff1a", "\u8f6f\u4ef6\u5de5\u7a0b2023\u7ea7"),
    ("\u6210    \u5458\uff1a", "a\uff08\u7ec4\u957f\uff09"),
    ("                ", "b\uff08\u7ec4\u5458\uff09"),
    ("                ", "c\uff08\u7ec4\u5458\uff09"),
]
for label, value in cover_info:
    p = doc.add_paragraph()
    r1 = p.add_run(label)
    sf(r1, "SimSun", 14, True)
    r2 = p.add_run(value)
    sf(r2, "SimSun", 14)
    p.paragraph_format.line_spacing = 1.8
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_page_break()
print("Cover done")
doc.save(r"B:\Github_File\vocab-estimator-main\test_report.docx")
print("Saved OK")
