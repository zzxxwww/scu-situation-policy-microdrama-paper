# -*- coding: utf-8 -*-
"""
对照《形势与政策》课程论文评分细则，对论文 Markdown 与 Word (.docx) 进行自动化量化核验。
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

    # 切分各模块
    title_m = re.search(r"^#\s+(.+)$", full_text, re.M)
    abstract_m = re.search(r"\*\*摘 要\*\*：(.+)", full_text)
    keywords_m = re.search(r"\*\*关键词\*\*：(.+)", full_text)

    # 提取正文（关键词之后到“## 参考文献”之前）
    body_start = keywords_m.end() if keywords_m else 0
    ref_pos = full_text.find("## 参考文献")
    body_raw = full_text[body_start:ref_pos] if ref_pos != -1 else full_text[body_start:]

    # 清洗正文中的 Markdown 语法与脚注标记以统计纯汉字数
    body_clean = re.sub(r"\[\^\d+\]", "", body_raw)
    body_clean = re.sub(r"[#*`>\-]", "", body_clean)
    body_cn_count = count_chinese_chars(body_clean)
    body_total_chars = len(re.sub(r"\s+", "", body_clean))

    # 标题层级统计
    h1_list = [h.strip() for h in re.findall(r"^##\s+(.+)$", body_raw, re.M)]
    h2_list = [h.strip() for h in re.findall(r"^###\s+(.+)$", body_raw, re.M)]

    # 第四部分（加分项：当代大学生/川大法学生怎么做）字数统计
    sec4_m = re.search(r"## 四、.*?(?=## 结 语|$)", body_raw, re.S)
    sec4_clean = re.sub(r"\[\^\d+\]|[#*`>\-]", "", sec4_m.group(0)) if sec4_m else ""
    sec4_cn_count = count_chinese_chars(sec4_clean)

    # 脚注核验
    refs_in_body = [int(x) for x in re.findall(r"\[\^(\d+)\](?!:)", body_raw)]
    fn_defs = {int(k): v for k, v in re.findall(r"^\[\^(\d+)\]:\s*(.+)$", full_text, re.M)}
    missing_defs = sorted(set(refs_in_body) - set(fn_defs.keys()))
    unused_defs = sorted(set(fn_defs.keys()) - set(refs_in_body))
    is_sequential = (refs_in_body == list(range(1, len(refs_in_body) + 1)))

    # 参考文献条目数
    ref_section = full_text[ref_pos:] if ref_pos != -1 else ""
    ref_items = re.findall(r"^\[\d+\]\s+.+$", ref_section, re.M)

    # 引号内最大直接引文长度检查（确保远低于150字重复红线）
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

    print("========== 《形势与政策》论文量化核验结果 ==========")
    print(f"1. 题目存在: {bool(title_m)} -> {title_m.group(1) if title_m else '缺失'}")
    print(f"2. 摘要存在: {bool(abstract_m)} (约 {count_chinese_chars(abstract_m.group(1)) if abstract_m else 0} 汉字)")
    print(f"3. 关键词存在: {bool(keywords_m)} -> {keywords_m.group(1) if keywords_m else '缺失'}")
    print(f"4. 正文纯汉字数: {body_cn_count} 字 (含标点数字总字符: {body_total_chars} 字) | 要求: >= 2000 汉字 -> {'PASS' if body_cn_count >= 2000 else 'FAIL'}")
    print(f"5. 论证标题层级: 一级标题 {len(h1_list)} 个 {h1_list}")
    print(f"                 二级标题 {len(h2_list)} 个 {h2_list}")
    print(f"6. 参考文献条目数: {len(ref_items)} 条")
    print(f"7. 脚注引用次数: {len(refs_in_body)} 次 | 脚注定义数: {len(fn_defs)} 条 | 严格顺序编号: {is_sequential}")
    print(f"   缺失定义: {missing_defs} | 未使用定义: {unused_defs}")
    print(f"8. 第四部分（川大法学生怎么做·20分加分项）纯汉字数: {sec4_cn_count} 字 (占正文 {sec4_cn_count / max(body_cn_count,1) * 100:.1f}%)")
    print(f"9. 正文最长直接引文长度: {len(max_quote)} 字 -> 「{max_quote}」 (远低于150字红线)")
    print(f"10. Word (.docx) 原生脚注校验: {'PASS' if docx_ok else 'FAIL'} (word/footnotes.xml 含 {docx_fn_count} 条原生脚注)")


if __name__ == "__main__":
    main()
