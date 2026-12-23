# -*- coding: utf-8 -*-
"""
将《形势与政策》课程论文 Markdown 文件转换为规范排版的 Microsoft Word (.docx) 文件，
并严格按照课程评分细则生成 Word 原生页底“脚注”（word/footnotes.xml）。
"""
import os
import re
import zipfile
from xml.sax.saxutils import escape
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MD_PATH = os.path.join(BASE_DIR, "paper", "微短剧是精神快餐还是时代的注脚_形势与政策课程论文.md")
DOCX_PATH = os.path.join(BASE_DIR, "paper", "微短剧是精神快餐还是时代的注脚_形势与政策课程论文.docx")


def set_run_font(run, cn_font="宋体", en_font="Times New Roman", size_pt=12, bold=False, color=None):
    run.font.name = en_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)


def add_footnote_ref(paragraph, fn_id):
    """向段落插入指向原生 Word 脚注的上标引用标记"""
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), "FootnoteReference")
    vert = OxmlElement("w:vertAlign")
    vert.set(qn("w:val"), "superscript")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(rStyle)
    rPr.append(vert)
    rPr.append(sz)
    r.append(rPr)
    fn_ref = OxmlElement("w:footnoteReference")
    fn_ref.set(qn("w:id"), str(fn_id))
    r.append(fn_ref)
    paragraph._p.append(r)


def add_inline_text(paragraph, text, cn_font="宋体", size_pt=12, bold_default=False, fn_map=None):
    """解析行内 **加粗** 与 [^n] 脚注标记并写入段落"""
    token_pattern = re.compile(r"(\*\*.*?\*\*|\[\^\d+\])")
    pos = 0
    for m in token_pattern.finditer(text):
        if m.start() > pos:
            chunk = text[pos:m.start()]
            run = paragraph.add_run(chunk)
            set_run_font(run, cn_font=cn_font, size_pt=size_pt, bold=bold_default)
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            run = paragraph.add_run(tok[2:-2])
            set_run_font(run, cn_font=cn_font, size_pt=size_pt, bold=True)
        elif tok.startswith("[^") and tok.endswith("]"):
            fn_num = int(tok[2:-1])
            if fn_map is not None and fn_num in fn_map:
                add_footnote_ref(paragraph, fn_num)
            else:
                run = paragraph.add_run(tok)
                set_run_font(run, cn_font=cn_font, size_pt=size_pt, bold=bold_default)
        pos = m.end()
    if pos < len(text):
        run = paragraph.add_run(text[pos:])
        set_run_font(run, cn_font=cn_font, size_pt=size_pt, bold=bold_default)


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run1 = p.add_run("— ")
    set_run_font(run1, cn_font="宋体", size_pt=9)
    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    p._p.append(fldSimple)
    run2 = p.add_run(" —")
    set_run_font(run2, cn_font="宋体", size_pt=9)


def build_footnotes_xml(footnotes_dict):
    """构造标准 OOXML word/footnotes.xml"""
    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    items = [
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<w:footnotes xmlns:w="{W_NS}">',
        '  <w:footnote w:type="separator" w:id="-1">'
        '<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:r><w:separator/></w:r></w:p></w:footnote>',
        '  <w:footnote w:type="continuationSeparator" w:id="0">'
        '<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>',
    ]
    for fn_id in sorted(footnotes_dict.keys()):
        fn_text = escape(footnotes_dict[fn_id].strip())
        items.append(
            f'  <w:footnote w:id="{fn_id}">'
            f'<w:p>'
            f'<w:pPr><w:pStyle w:val="FootnoteText"/>'
            f'<w:spacing w:before="0" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr>'
            f'<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/>'
            f'<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
            f'<w:sz w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr>'
            f'<w:footnoteRef/></w:r>'
            f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
            f'<w:sz w:val="18"/></w:rPr><w:t xml:space="preserve"> {fn_text}</w:t></w:r>'
            f'</w:p></w:footnote>'
        )
    items.append("</w:footnotes>")
    return "\n".join(items).encode("utf-8")


def inject_footnotes_into_docx(docx_path, footnotes_dict):
    """将 word/footnotes.xml 及其关系与内容类型注入 .docx 压缩包"""
    tmp_path = docx_path + ".tmp"
    footnotes_xml = build_footnotes_xml(footnotes_dict)
    fn_rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
    fn_content_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"

    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                if "/word/footnotes.xml" not in text:
                    override = f'<Override PartName="/word/footnotes.xml" ContentType="{fn_content_type}"/>'
                    text = text.replace("</Types>", override + "</Types>")
                data = text.encode("utf-8")
            elif item.filename == "word/_rels/document.xml.rels":
                text = data.decode("utf-8")
                if "footnotes.xml" not in text:
                    existing_ids = [int(x) for x in re.findall(r'Id="rId(\d+)"', text)]
                    next_id = max(existing_ids) + 1 if existing_ids else 1
                    rel = f'<Relationship Id="rId{next_id}" Type="{fn_rel_type}" Target="footnotes.xml"/>'
                    text = text.replace("</Relationships>", rel + "</Relationships>")
                data = text.encode("utf-8")
            elif item.filename == "word/styles.xml":
                text = data.decode("utf-8")
                if 'w:styleId="FootnoteReference"' not in text:
                    extra_styles = (
                        '<w:style w:type="character" w:styleId="FootnoteReference">'
                        '<w:name w:val="footnote reference"/>'
                        '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>'
                        '<w:style w:type="paragraph" w:styleId="FootnoteText">'
                        '<w:name w:val="footnote text"/>'
                        '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
                        '<w:sz w:val="18"/></w:rPr></w:style>'
                    )
                    text = text.replace("</w:styles>", extra_styles + "</w:styles>")
                data = text.encode("utf-8")
            zout.writestr(item, data)
        zout.writestr("word/footnotes.xml", footnotes_xml)

    os.replace(tmp_path, docx_path)


def main():
    with open(MD_PATH, encoding="utf-8") as f:
        lines = [line.rstrip("\r\n") for line in f]

    # 1. 提取脚注定义
    footnotes = {}
    body_lines = []
    fn_def_re = re.compile(r"^\[\^(\d+)\]:\s*(.+)$")
    for line in lines:
        m = fn_def_re.match(line.strip())
        if m:
            footnotes[int(m.group(1))] = m.group(2).strip()
        else:
            body_lines.append(line)

    # 2. 初始化 Word 文档
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(2.8)
    section.right_margin = Cm(2.8)
    add_page_number_footer(section)

    in_references = False
    for raw_line in body_lines:
        line = raw_line.strip()
        if not line or line == "---":
            continue

        # 主标题
        if line.startswith("# "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(12)
            p.paragraph_format.line_spacing = 1.3
            run = p.add_run(line[2:].strip())
            set_run_font(run, cn_font="黑体", size_pt=16, bold=True)
            continue

        # 作者身份/课程/选题信息
        if line.startswith("**作者身份**") or line.startswith("**课程名称**") or line.startswith("**选题方向**"):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.25
            add_inline_text(p, line, cn_font="仿宋", size_pt=11, fn_map=footnotes)
            continue

        # 摘要与关键词
        if line.startswith("**摘 要**") or line.startswith("**关键词**"):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Cm(0.74)
            p.paragraph_format.space_before = Pt(6 if line.startswith("**摘 要**") else 2)
            p.paragraph_format.space_after = Pt(8 if line.startswith("**关键词**") else 4)
            p.paragraph_format.line_spacing = 1.35
            add_inline_text(p, line, cn_font="楷体", size_pt=11, fn_map=footnotes)
            continue

        # 一级标题
        if line.startswith("## "):
            heading_text = line[3:].strip()
            if heading_text == "参考文献":
                in_references = True
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(14)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.keep_with_next = True
            run = p.add_run(heading_text)
            set_run_font(run, cn_font="黑体", size_pt=14, bold=True)
            continue

        # 二级标题
        if line.startswith("### "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.first_line_indent = Cm(0.74)
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.keep_with_next = True
            run = p.add_run(line[4:].strip())
            set_run_font(run, cn_font="黑体", size_pt=12, bold=True)
            continue

        # 参考文献条目
        if in_references:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Cm(0.74)
            p.paragraph_format.first_line_indent = Cm(-0.74)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.25
            add_inline_text(p, line, cn_font="宋体", size_pt=10.5, fn_map=footnotes)
            continue

        # 正文段落
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(0.74)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.5
        add_inline_text(p, line, cn_font="宋体", size_pt=12, fn_map=footnotes)

    doc.save(DOCX_PATH)
    inject_footnotes_into_docx(DOCX_PATH, footnotes)
    print(f"SUCCESS: Generated {DOCX_PATH} with {len(footnotes)} native Word footnotes.")


if __name__ == "__main__":
    main()
