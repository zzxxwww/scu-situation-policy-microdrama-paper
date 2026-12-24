# -*- coding: utf-8 -*-
"""
将 process/05_AI辅助文献检索提示词记录.md 转换为规范排版的 Word (.docx) 附件，方便随论文一并提交。
"""
import os
import re
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MD_PATH = os.path.join(BASE_DIR, "process", "05_AI辅助文献检索提示词记录.md")
DOCX_PATH = os.path.join(BASE_DIR, "process", "05_AI辅助文献检索提示词记录.docx")


def set_font(run, cn_font="宋体", en_font="Times New Roman", size_pt=11, bold=False):
    run.font.name = en_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)


def add_inline(p, text, cn_font="宋体", size_pt=11):
    text = text.replace("`", "")
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            r = p.add_run(part[2:-2])
            set_font(r, cn_font=cn_font, size_pt=size_pt, bold=True)
        else:
            r = p.add_run(part)
            set_font(r, cn_font=cn_font, size_pt=size_pt, bold=False)


def main():
    with open(MD_PATH, encoding="utf-8") as f:
        lines = [line.rstrip("\r\n") for line in f]

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.17)
    sec.right_margin = Cm(3.17)

    for raw in lines:
        s = raw.strip()
        if not s or s == "---":
            continue
        if s.startswith("# "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(12)
            r = p.add_run(s[2:].strip())
            set_font(r, cn_font="黑体", size_pt=16, bold=True)
        elif s.startswith("## "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(s[3:].strip())
            set_font(r, cn_font="黑体", size_pt=13, bold=True)
        elif s.startswith("### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            r = p.add_run(s[4:].strip())
            set_font(r, cn_font="黑体", size_pt=11.5, bold=True)
        elif s.startswith("> "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Pt(22)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.35
            add_inline(p, s[2:].strip(), cn_font="楷体", size_pt=10.5)
        elif raw.startswith("  * "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Pt(28)
            p.paragraph_format.first_line_indent = Pt(-12)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.3
            add_inline(p, "• " + s[2:].strip(), cn_font="宋体", size_pt=10.5)
        elif s.startswith("* ") or re.match(r"^\d+\.\s+", s):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Pt(14)
            p.paragraph_format.first_line_indent = Pt(-14)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.35
            content = "• " + s[2:].strip() if s.startswith("* ") else s
            add_inline(p, content, cn_font="宋体", size_pt=11)
        else:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Pt(22)
            p.paragraph_format.line_spacing = 1.4
            add_inline(p, s, cn_font="宋体", size_pt=11)

    doc.save(DOCX_PATH)
    print(f"SUCCESS: Generated {DOCX_PATH}")


if __name__ == "__main__":
    main()
