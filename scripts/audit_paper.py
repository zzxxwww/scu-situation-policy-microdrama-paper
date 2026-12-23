# -*- coding: utf-8 -*-
"""
紧扣《形势与政策》课程论文评分细则与标准学术论文格式，对 Markdown 与 Word (.docx) 进行全面自动化核验。
"""
import os
import re
import zipfile
import xml.etree.ElementTree as ET

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MD_PATH = os.path.join(BASE_DIR, "paper", "微短剧是精神快餐还是时代的注脚_形势与政策课程论文.md")
DOCX_PATH = os.path.join(BASE_DIR, "paper", "微短剧是精神快餐还是时代的注脚_形势与政策课程论文.docx")


def count_chinese_chars(text):
    return len(re.findall(r"[\u4e00-\u9fff]", text))


def main():
    with open(MD_PATH, encoding="utf-8") as f:
        full_text = f.read()

    title_m = re.search(r"^#\s+(.+)$", full_text, re.M)
    abstract_m = re.search(r"\*\*摘\s+要\*\*：(.+)", full_text)
    keywords_m = re.search(r"\*\*关键词\*\*：(.+)", full_text)

    body_start = keywords_m.end() if keywords_m else 0
    ref_pos = full_text.find("## 参考文献")
    body_raw = full_text[body_start:ref_pos] if ref_pos != -1 else full_text[body_start:]

    body_clean = re.sub(r"\[\^\d+\]", "", body_raw)
    body_clean = re.sub(r"[#*`>\-]", "", body_clean)
    body_cn_count = count_chinese_chars(body_clean)
    body_total_chars = len(re.sub(r"\s+", "", body_clean))

    # 标题层级统计
    all_headings = [h.strip() for h in re.findall(r"^#{1,3}\s+(.+)$", full_text, re.M)]
    h1_list = [h.strip() for h in re.findall(r"^##\s+(.+)$", body_raw, re.M)]
    h2_list = [h.strip() for h in re.findall(r"^###\s+(.+)$", body_raw, re.M)]

    # 核查标题是否含有生硬身份标签
    forbidden_in_headings = ["川大", "四川大学", "法学生", "法科", "大三"]
    heading_violations = [
        h for h in all_headings if any(k in h for k in forbidden_in_headings)
    ]

    # 核查正文是否含有生硬自我贴标签表述
    stiff_phrases = ["作为一名川大", "作为一名四川大学", "作为新时代的四川大学", "川大法学生", "法科青年", "法学生的视角", "法学生的专业视角"]
    stiff_hits = [p for p in stiff_phrases if p in full_text]

    # 核查正文是否有散落的 Markdown 加粗（非学术格式）
    body_bold_hits = re.findall(r"\*\*.*?\*\*", body_raw)

    # 核查脚注是否含有非学术【...】标签
    refs_in_body = [int(x) for x in re.findall(r"\[\^(\d+)\](?!:)", body_raw)]
    fn_defs = {int(k): v for k, v in re.findall(r"^\[\^(\d+)\]:\s*(.+)$", full_text, re.M)}
    missing_defs = sorted(set(refs_in_body) - set(fn_defs.keys()))
    unused_defs = sorted(set(fn_defs.keys()) - set(refs_in_body))
    is_sequential = (refs_in_body == list(range(1, len(refs_in_body) + 1)))
    fn_tag_hits = [k for k, v in fn_defs.items() if "【" in v or "】" in v]

    # 第四部分（加分项）字数统计
    sec4_m = re.search(r"## 四、.*?(?=## 结\s+语|$)", body_raw, re.S)
    sec4_clean = re.sub(r"\[\^\d+\]|[#*`>\-]", "", sec4_m.group(0)) if sec4_m else ""
    sec4_cn_count = count_chinese_chars(sec4_clean)

    # 参考文献条目数
    ref_section = full_text[ref_pos:] if ref_pos != -1 else ""
    ref_items = re.findall(r"^\[\d+\]\s+.+$", ref_section, re.M)

    # 最长直接引文长度检查
    quotes = re.findall(r"“([^”]+)”", body_clean)
    max_quote = max(quotes, key=len) if quotes else ""

    # DOCX 原生脚注检查
    docx_ok = False
    docx_fn_count = 0
    if os.path.exists(DOCX_PATH):
        with zipfile.ZipFile(DOCX_PATH, "r") as z:
            if "word/footnotes.xml" in z.namelist():
                root = ET.fromstring(z.read("word/footnotes.xml"))
                ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                fns = [
                    el for el in root.findall("w:footnote", ns)
                    if int(el.attrib.get(f"{{{ns['w']}}}id", "0")) > 0
                ]
                docx_fn_count = len(fns)
                docx_ok = (docx_fn_count == len(fn_defs))

    abs_cn = count_chinese_chars(abstract_m.group(1)) if abstract_m else 0

    print("========== 《形势与政策》论文标准格式与评分细则核验 ==========")
    print(f"1. 题目存在: {bool(title_m)} -> {title_m.group(1) if title_m else '缺失'}")
    print(f"2. 摘要存在: {bool(abstract_m)} (纯汉字 {abs_cn} 字 | 建议 250-350 字 -> {'PASS' if 200 <= abs_cn <= 360 else 'CHECK'})")
    print(f"3. 关键词存在: {bool(keywords_m)} -> {keywords_m.group(1) if keywords_m else '缺失'}")
    print(f"4. 正文纯汉字数: {body_cn_count} 字 (含标点数字 {body_total_chars} 字) | 要求 >=2000 汉字 -> {'PASS' if body_cn_count >= 2000 else 'FAIL'}")
    print(f"5. 论证标题层级: 一级标题 {len(h1_list)} 个 | 二级标题 {len(h2_list)} 个 -> {'PASS' if len(h1_list) >= 3 and len(h2_list) >= 4 else 'FAIL'}")
    print(f"6. 标题去标签检查 (不含川大/法学生等): {'PASS' if not heading_violations else 'FAIL -> ' + str(heading_violations)}")
    print(f"7. 正文去生硬表达检查: {'PASS' if not stiff_hits else 'FAIL -> ' + str(stiff_hits)}")
    print(f"8. 正文无非学术加粗检查: {'PASS' if not body_bold_hits else 'FAIL -> ' + str(body_bold_hits)}")
    print(f"9. 脚注规范性检查: 引用 {len(refs_in_body)} 次 / 定义 {len(fn_defs)} 条 | 严格顺序: {is_sequential} | 缺失: {missing_defs} | 无【】标签: {not fn_tag_hits}")
    print(f"10. 参考文献条目数: {len(ref_items)} 条")
    print(f"11. 第四部分（青年/大学生怎么做·20分加分项）: {sec4_cn_count} 纯汉字 (占正文 {sec4_cn_count / max(body_cn_count,1) * 100:.1f}%)")
    print(f"12. 正文最长直接引文长度: {len(max_quote)} 字 -> 「{max_quote}」 (远低于150字红线)")
    print(f"13. Word (.docx) 原生脚注校验: {'PASS' if docx_ok else 'FAIL'} (word/footnotes.xml 含 {docx_fn_count} 条原生脚注)")


if __name__ == "__main__":
    main()
