# -*- coding: utf-8 -*-
"""
将《形势与政策》课程论文 Markdown 文件转换为严格符合《法学引注手册》及中国高校法学标准学术论文排版的
Microsoft Word (.docx) 文档，生成带六角括号〔1〕编号的 Word 原生页底脚注（word/footnotes.xml）。

排版与引注规范：
- 页面：A4（21.0cm × 29.7cm），上下页边距 2.54cm，左右页边距 3.17cm
- 题名：黑体 小二号（18pt）加粗，居中
- 作者与单位：仿宋 小四号（12pt），居中
- 摘要与关键词：标签黑体小四号加粗，内容楷体小四号（12pt），首行缩进 2 字符（24pt）
- 一级标题（一、/结  语）：黑体 四号（14pt）加粗，首行缩进 2 字符，段前 12pt，段后 6pt
- 二级标题（（一））：黑体 小四号（12pt）加粗，首行缩进 2 字符（24pt），段前 6pt，段后 3pt
- 正文段落：宋体 小四号（12pt），西文 Times New Roman，首行缩进 2 字符（24pt），1.5 倍行距，段前段后 0pt，两端对齐
- 页底脚注：严格采用《法学引注手册》六角括号〔1〕样式——正文右上角上标“〔1〕”，页底原生脚注栏齐平小五号“〔1〕”后接注释放文（宋体小五号 9pt，单倍行距，两端对齐）
- 参考文献：标题黑体四号加粗；条目按《法学引注手册》规范排布并附核验链接，宋体五号（10.5pt），悬挂缩进 2 字符（21pt），1.25 倍行距
- 页脚：居中阿拉伯数字页码（Times New Roman 9pt）
"""
import os
import re
import zipfile
from xml.sax.saxutils import escape
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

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


def _make_sup_bracket_run(bracket_char):
    """构造正文右上角上标六角括号〔或〕"""
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")
    vert = OxmlElement("w:vertAlign")
    vert.set(qn("w:val"), "superscript")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(rFonts)
    rPr.append(vert)
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = bracket_char
    r.append(t)
    return r


def add_footnote_ref(paragraph, fn_id):
    """向正文段落插入《法学引注手册》六角括号上标原生 Word 脚注引用：〔1〕"""
    paragraph._p.append(_make_sup_bracket_run("〔"))

    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), "FootnoteReference")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")
    vert = OxmlElement("w:vertAlign")
    vert.set(qn("w:val"), "superscript")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(rStyle)
    rPr.append(rFonts)
    rPr.append(vert)
    rPr.append(sz)
    r.append(rPr)
    fn_ref = OxmlElement("w:footnoteReference")
    fn_ref.set(qn("w:id"), str(fn_id))
    r.append(fn_ref)
    paragraph._p.append(r)

    paragraph._p.append(_make_sup_bracket_run("〕"))


def add_inline_text(paragraph, text, cn_font="宋体", size_pt=12, bold_default=False, bold_cn_font=None, fn_map=None):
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
            set_run_font(run, cn_font=(bold_cn_font or cn_font), size_pt=size_pt, bold=True)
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
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Times New Roman")
    rFonts.set(qn("w:hAnsi"), "Times New Roman")
    rFonts.set(qn("w:eastAsia"), "宋体")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "18")
    rPr.append(rFonts)
    rPr.append(sz)
    r.append(rPr)
    fldSimple.append(r)
    p._p.append(fldSimple)


def build_footnotes_xml(footnotes_dict):
    """构造《法学引注手册》标准六角括号〔1〕样式的 OOXML word/footnotes.xml（宋体小五号 9pt）"""
    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    items = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        f'<w:footnotes xmlns:w="{W_NS}">',
        '  <w:footnote w:type="separator" w:id="-1">'
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:r><w:separator/></w:r></w:p></w:footnote>',
        '  <w:footnote w:type="continuationSeparator" w:id="0">'
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        '<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>',
    ]
    fn_rpr = (
        '<w:rPr>'
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
        '<w:sz w:val="18"/>'
        '</w:rPr>'
    )
    for fn_id in sorted(footnotes_dict.keys()):
        fn_text = escape(footnotes_dict[fn_id].strip())
        # 页底脚注栏按《法学引注手册》排版：齐平小五号〔1〕后接注释放文（不设上标）
        items.append(
            f'  <w:footnote w:id="{fn_id}">'
            f'<w:p>'
            f'<w:pPr><w:pStyle w:val="FootnoteText"/>'
            f'<w:jc w:val="both"/>'
            f'<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            f'<w:r>{fn_rpr}<w:t>〔</w:t></w:r>'
            f'<w:r>{fn_rpr}<w:footnoteRef/></w:r>'
            f'<w:r>{fn_rpr}<w:t xml:space="preserve">〕 {fn_text}</w:t></w:r>'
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

    # 2. 初始化标准 A4 法学学术论文文档
    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(12)
    normal_style._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.54)
    section.bottom_margin = Cm(2.54)
    section.left_margin = Cm(3.17)
    section.right_margin = Cm(3.17)
    add_page_number_footer(section)

    in_references = False
    seen_title = False
    seen_author = False

    for raw_line in body_lines:
        line = raw_line.strip()
        if not line or line == "---":
            continue

        # 论文主标题（黑体 小二号 18pt 加粗 居中）
        if line.startswith("# "):
            seen_title = True
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(10)
            p.paragraph_format.line_spacing = 1.25
            run = p.add_run(line[2:].strip())
            set_run_font(run, cn_font="黑体", size_pt=18, bold=True)
            continue

        # 作者与单位署名行（仿宋 小四号 12pt 居中）
        if seen_title and not seen_author and not line.startswith("**摘"):
            seen_author = True
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(12)
            p.paragraph_format.line_spacing = 1.25
            run = p.add_run(line)
            set_run_font(run, cn_font="仿宋", size_pt=12, bold=False)
            continue

        # 摘要与关键词
        if line.startswith("**摘") or line.startswith("**关键词**"):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.first_line_indent = Pt(24)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(12 if line.startswith("**关键词**") else 4)
            p.paragraph_format.line_spacing = 1.35
            add_inline_text(p, line, cn_font="楷体", size_pt=12, bold_cn_font="黑体", fn_map=footnotes)
            continue

        # 一级标题
        if line.startswith("## "):
            heading_text = line[3:].strip()
            if heading_text == "参考文献":
                in_references = True
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.space_before = Pt(16)
                p.paragraph_format.space_after = Pt(6)
                p.paragraph_format.line_spacing = 1.35
                p.paragraph_format.keep_with_next = True
                run = p.add_run(heading_text)
                set_run_font(run, cn_font="黑体", size_pt=14, bold=True)
            else:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.first_line_indent = Pt(28)
                p.paragraph_format.space_before = Pt(12)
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
            p.paragraph_format.first_line_indent = Pt(24)
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.35
            p.paragraph_format.keep_with_next = True
            run = p.add_run(line[4:].strip())
            set_run_font(run, cn_font="黑体", size_pt=12, bold=True)
            continue

        # 参考文献条目（《法学引注手册》六角括号条目＋核验链接，宋体五号 10.5pt，悬挂缩进）
        if in_references:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Pt(24)
            p.paragraph_format.first_line_indent = Pt(-24)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.25
            add_inline_text(p, line, cn_font="宋体", size_pt=10.5, fn_map=footnotes)
            continue

        # 正文段落
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Pt(24)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.5
        add_inline_text(p, line, cn_font="宋体", size_pt=12, fn_map=footnotes)

    doc.save(DOCX_PATH)
    inject_footnotes_into_docx(DOCX_PATH, footnotes)
    print(f"SUCCESS: Generated {DOCX_PATH} with {len(footnotes)} hexagonal-bracket 〔n〕 native Word footnotes.")


if __name__ == "__main__":
    main()
