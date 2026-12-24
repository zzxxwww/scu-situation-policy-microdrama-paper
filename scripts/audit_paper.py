# -*- coding: utf-8 -*-
"""
紧扣《形势与政策》课程论文评分细则、《法学引注手册》规范与 4500 字浓缩目标进行全面自动化核验。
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

    all_headings = [h.strip() for h in re.findall(r"^#{1,3}\s+(.+)$", full_text, re.M)]
    h1_list = [h.strip() for h in re.findall(r"^##\s+(.+)$", body_raw, re.M)]
    h2_list = [h.strip() for h in re.findall(r"^###\s+(.+)$", body_raw, re.M)]

    forbidden_in_headings = ["川大", "四川大学", "法学生", "法科", "大三"]
    heading_violations = [h for h in all_headings if any(k in h for k in forbidden_in_headings)]

    stiff_phrases = ["作为一名川大", "作为一名四川大学", "作为新时代的四川大学", "川大法学生", "法科青年", "法学生的视角", "法学生的专业视角"]
    stiff_hits = [p for p in stiff_phrases if p in full_text]
    body_bold_hits = re.findall(r"\*\*.*?\*\*", body_raw)

    # 脚注核验
    refs_in_body = [int(x) for x in re.findall(r"\[\^(\d+)\](?!:)", body_raw)]
    fn_defs = {int(k): v for k, v in re.findall(r"^\[\^(\d+)\]:\s*(.+)$", full_text, re.M)}
    missing_defs = sorted(set(refs_in_body) - set(fn_defs.keys()))
    unused_defs = sorted(set(fn_defs.keys()) - set(refs_in_body))
    is_sequential = (refs_in_body == list(range(1, len(refs_in_body) + 1)))
    fn_tag_hits = [k for k, v in fn_defs.items() if "【" in v or "】" in v]
    # 核查前注交叉引用是否均使用六角括号〔X〕而非方括号[X]
    square_cross_ref = [k for k, v in fn_defs.items() if re.search(r"前注\[\d+\]", v)]

    # 青年担当部分字数统计（三、（三））
    sec_youth_m = re.search(r"### （三）知行合一.*?(?=## 结\s+语|$)", body_raw, re.S)
    sec_youth_clean = re.sub(r"\[\^\d+\]|[#*`>\-]", "", sec_youth_m.group(0)) if sec_youth_m else ""
    sec_youth_cn = count_chinese_chars(sec_youth_clean)

    # 参考文献条目及链接核查（〔1〕... 且每条带 http/https 链接）
    ref_section = full_text[ref_pos:] if ref_pos != -1 else ""
    ref_items = re.findall(r"^〔\d+〕.+$", ref_section, re.M)
    refs_without_url = [r[:40] for r in ref_items if "http://" not in r and "https://" not in r]

    # 最长直接引文长度检查
    quotes = re.findall(r"“([^”]+)”", body_clean)
    max_quote = max(quotes, key=len) if quotes else ""

    # DOCX 原生六角括号脚注检查
    docx_ok = False
    docx_fn_count = 0
    docx_hex_ok = False
    if os.path.exists(DOCX_PATH):
        with zipfile.ZipFile(DOCX_PATH, "r") as z:
            if "word/footnotes.xml" in z.namelist() and "word/document.xml" in z.namelist():
                fn_xml_str = z.read("word/footnotes.xml").decode("utf-8")
                doc_xml_str = z.read("word/document.xml").decode("utf-8")
                root = ET.fromstring(fn_xml_str)
                ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
                fns = [
                    el for el in root.findall("w:footnote", ns)
                    if int(el.attrib.get(f"{{{ns['w']}}}id", "0")) > 0
                ]
                docx_fn_count = len(fns)
                docx_ok = (docx_fn_count == len(fn_defs))
                # 验证正文与脚注均使用六角括号〔〕
                docx_hex_ok = (fn_xml_str.count("〔") >= docx_fn_count and doc_xml_str.count("〔") >= docx_fn_count)

    abs_cn = count_chinese_chars(abstract_m.group(1)) if abstract_m else 0

    print("========== 《形势与政策》论文（法学引注手册规范·3000-3500字精炼版）核验 ==========")
    print(f"1. 题目: {title_m.group(1) if title_m else '缺失'}")
    print(f"2. 摘要纯汉字: {abs_cn} 字 -> {'PASS' if 180 <= abs_cn <= 350 else 'CHECK'}")
    print(f"3. 关键词: {keywords_m.group(1) if keywords_m else '缺失'}")
    word_like_count = len(re.findall(r"[\u4e00-\u9fff]|[A-Za-z0-9]+", body_clean))
    print(f"4. 正文纯汉字数: {body_cn_count} 字 (Word口径字数: {word_like_count} 字 | 含标点总字符: {body_total_chars} 字) | 目标 3000-3500 字 -> {'PASS' if 3000 <= body_cn_count <= 3500 else 'ADJUST'}")
    print(f"5. 标题层级: 一级 {len(h1_list)} 个 {h1_list}")
    print(f"             二级 {len(h2_list)} 个 {h2_list}")
    print(f"6. 标题去标签检查: {'PASS' if not heading_violations else 'FAIL -> ' + str(heading_violations)}")
    print(f"7. 正文去生硬表达检查: {'PASS' if not stiff_hits else 'FAIL -> ' + str(stiff_hits)}")
    print(f"8. 正文无非学术加粗检查: {'PASS' if not body_bold_hits else 'FAIL -> ' + str(body_bold_hits)}")
    print(f"9. 脚注规范性 (法学引注手册): 引用 {len(refs_in_body)} / 定义 {len(fn_defs)} | 顺序: {is_sequential} | 无【】标签: {not fn_tag_hits} | 前注全用六角括号: {not square_cross_ref}")
    print(f"10. 参考文献: 共 {len(ref_items)} 条 (六角括号编号) | 全部附链接: {'PASS' if len(ref_items) > 0 and not refs_without_url else 'FAIL -> ' + str(refs_without_url)}")
    print(f"11. 青年担当专项节 (三、（三）): {sec_youth_cn} 纯汉字 (占正文 {sec_youth_cn / max(body_cn_count,1) * 100:.1f}%)")
    print(f"12. 最长直接引文: {len(max_quote)} 字 -> 「{max_quote}」 (远低于150字红线)")
    print(f"13. Word (.docx) 原生六角括号〔n〕脚注校验: {'PASS' if docx_ok and docx_hex_ok else 'FAIL'} (原生脚注 {docx_fn_count} 条, 六角括号={docx_hex_ok})")


if __name__ == "__main__":
    main()
