"""
合同文档对比工具
比较两个 docx 文件的段落和表格内容，生成一个新的 Word 文档，用红色字体标出差异。
第一个参数为基准文档。表格保留在原始位置。输出文档保留基准文档的格式。
"""

import sys
import difflib
import copy
from pathlib import Path

from docx import Document
from docx.shared import RGBColor, Pt
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


RED = RGBColor(0xFF, 0x00, 0x00)


def iter_body_elements(doc: Document):
    """按原始顺序迭代文档 body 中的段落(w:p)和表格(w:tbl)元素。
    返回 ('p', element, text) 或 ('t', element, table_texts)。"""
    for child in doc.element.body:
        if child.tag == qn("w:p"):
            text = "".join(node.text or "" for node in child.iter(qn("w:t")))
            yield ("p", child, text)
        elif child.tag == qn("w:tbl"):
            table_texts = _extract_table_texts(child)
            yield ("t", child, table_texts)


def _extract_table_texts(tbl_elem) -> list[list[str]]:
    """从表格 XML 元素提取文本，返回 [row][cell]。"""
    rows = []
    for tr in tbl_elem.findall(qn("w:tr")):
        cells = []
        for tc in tr.findall(qn("w:tc")):
            text = "".join(node.text or "" for node in tc.iter(qn("w:t")))
            cells.append(text.strip())
        rows.append(cells)
    return rows


def _clone_element(elem):
    """深拷贝一个 XML 元素。"""
    return copy.deepcopy(elem)


def _set_run_red(run_elem, strike=False):
    """将一个 w:r 元素设置为红色，可选删除线。"""
    rPr = run_elem.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        run_elem.insert(0, rPr)

    # 设置红色
    color = rPr.find(qn("w:color"))
    if color is None:
        color = OxmlElement("w:color")
        rPr.append(color)
    color.set(qn("w:val"), "FF0000")

    # 设置删除线
    if strike:
        strike_elem = rPr.find(qn("w:strike"))
        if strike_elem is None:
            strike_elem = OxmlElement("w:strike")
            rPr.append(strike_elem)
        strike_elem.set(qn("w:val"), "true")


def _make_run(text: str, template_run=None, red=False, strike=False):
    """创建一个 w:r 元素。如果提供 template_run，复制其 rPr 格式。"""
    r = OxmlElement("w:r")
    if template_run is not None:
        rPr = template_run.find(qn("w:rPr"))
        if rPr is not None:
            r.append(copy.deepcopy(rPr))
    t = OxmlElement("w:t")
    t.text = text
    t.set(qn("xml:space"), "preserve")
    r.append(t)
    if red:
        _set_run_red(r, strike=strike)
    return r


def _mark_paragraph_red(p_elem, strike=False):
    """将段落中所有 run 标红。"""
    for run in p_elem.findall(qn("w:r")):
        _set_run_red(run, strike=strike)


def _clear_paragraph_runs(p_elem):
    """清除段落中所有 run，保留 pPr（段落格式）。"""
    for run in list(p_elem.findall(qn("w:r"))):
        p_elem.remove(run)


def _get_first_run(p_elem):
    """获取段落的第一个 run 元素作为格式模板，没有则返回 None。"""
    runs = p_elem.findall(qn("w:r"))
    return runs[0] if runs else None


def _make_char_diff_paragraph(p1_elem, old_text: str, new_text: str):
    """基于 p1 的格式，生成字符级差异段落。"""
    new_p = _clone_element(p1_elem)
    template_run = _get_first_run(new_p)
    _clear_paragraph_runs(new_p)

    matcher = difflib.SequenceMatcher(None, old_text, new_text)
    for op, i1, i2, j1, j2 in matcher.get_opcodes():
        if op == "equal":
            new_p.append(_make_run(new_text[j1:j2], template_run))
        elif op == "replace":
            new_p.append(_make_run(old_text[i1:i2], template_run, red=True, strike=True))
            new_p.append(_make_run(new_text[j1:j2], template_run, red=True))
        elif op == "insert":
            new_p.append(_make_run(new_text[j1:j2], template_run, red=True))
        elif op == "delete":
            new_p.append(_make_run(old_text[i1:i2], template_run, red=True, strike=True))
    return new_p


def _mark_table_red(tbl_elem, strike=False):
    """将表格中所有 run 标红。"""
    for run in tbl_elem.iter(qn("w:r")):
        _set_run_red(run, strike=strike)


def _diff_table_elements(tbl1_elem, tbl2_elem):
    """对比两个表格元素，返回一个带差异标记的新表格元素。"""
    t1_texts = _extract_table_texts(tbl1_elem)
    t2_texts = _extract_table_texts(tbl2_elem)

    # 以 tbl1 为基础复制
    new_tbl = _clone_element(tbl1_elem)
    trs = new_tbl.findall(qn("w:tr"))
    max_rows = max(len(t1_texts), len(t2_texts))

    for r_idx in range(max_rows):
        if r_idx >= len(t1_texts):
            # doc2 多出的行 — 从 tbl2 复制并标红
            tr2_list = tbl2_elem.findall(qn("w:tr"))
            if r_idx < len(tr2_list):
                new_tr = _clone_element(tr2_list[r_idx])
                for run in new_tr.iter(qn("w:r")):
                    _set_run_red(run)
                new_tbl.append(new_tr)
            continue

        if r_idx >= len(t2_texts):
            # doc1 多出的行 — 标红+删除线
            if r_idx < len(trs):
                for run in trs[r_idx].iter(qn("w:r")):
                    _set_run_red(run, strike=True)
            continue

        # 两边都有，逐单元格比较
        row1 = t1_texts[r_idx]
        row2 = t2_texts[r_idx]
        if r_idx < len(trs):
            tr = trs[r_idx]
            tcs = tr.findall(qn("w:tc"))
            for c_idx in range(max(len(row1), len(row2))):
                c1 = row1[c_idx] if c_idx < len(row1) else ""
                c2 = row2[c_idx] if c_idx < len(row2) else ""
                if c1 == c2:
                    continue
                # 有差异 — 清除单元格内容，写入字符级差异
                if c_idx < len(tcs):
                    tc = tcs[c_idx]
                    # 找到单元格中的第一个段落
                    p_list = tc.findall(qn("w:p"))
                    if p_list:
                        first_p = p_list[0]
                        template_run = _get_first_run(first_p)
                        _clear_paragraph_runs(first_p)
                        # 删除多余的段落
                        for extra_p in p_list[1:]:
                            tc.remove(extra_p)
                        # 写入字符级差异
                        sm = difflib.SequenceMatcher(None, c1, c2)
                        for op, i1, i2, j1, j2 in sm.get_opcodes():
                            if op == "equal":
                                first_p.append(_make_run(c2[j1:j2], template_run))
                            elif op == "replace":
                                first_p.append(_make_run(c1[i1:i2], template_run, red=True, strike=True))
                                first_p.append(_make_run(c2[j1:j2], template_run, red=True))
                            elif op == "insert":
                                first_p.append(_make_run(c2[j1:j2], template_run, red=True))
                            elif op == "delete":
                                first_p.append(_make_run(c1[i1:i2], template_run, red=True, strike=True))

    return new_tbl


def compare_docs(file1: str, file2: str, output: str):
    """主函数：对比两个 docx 并生成差异文档，保持基准文档格式。"""
    output_path = Path(output)
    if output_path.exists():
        output_path.unlink()
        print(f"已删除旧文件: {output}")

    doc1 = Document(file1)
    doc2 = Document(file2)

    # 提取两个文档的块序列
    blocks1 = list(iter_body_elements(doc1))  # [(type, elem, text/table_texts), ...]
    blocks2 = list(iter_body_elements(doc2))

    # 用基准文档作为模板
    out_doc = Document(file1)

    # 清空 body 中的段落和表格
    for child in list(out_doc.element.body):
        if child.tag in (qn("w:p"), qn("w:tbl")):
            out_doc.element.body.remove(child)

    # 拆分为交替的段落组和表格
    def split_blocks(blocks):
        result = []
        current_paras = []
        for kind, elem, data in blocks:
            if kind == "p":
                current_paras.append((elem, data))
            else:
                result.append(("paras", current_paras))
                current_paras = []
                result.append(("table", elem, data))
        result.append(("paras", current_paras))
        return result

    segments1 = split_blocks(blocks1)
    segments2 = split_blocks(blocks2)

    body = out_doc.element.body
    # 找到 sectPr 元素（页面设置），新内容要插入在它之前
    sectPr = body.find(qn("w:sectPr"))

    def append_to_body(elem):
        if sectPr is not None:
            sectPr.addprevious(elem)
        else:
            body.append(elem)

    max_segments = max(len(segments1), len(segments2))
    for idx in range(max_segments):
        s1 = segments1[idx] if idx < len(segments1) else None
        s2 = segments2[idx] if idx < len(segments2) else None

        if s1 is None:
            # 文档2多出来的
            if s2[0] == "paras":
                for elem, _ in s2[1]:
                    new_p = _clone_element(elem)
                    _mark_paragraph_red(new_p)
                    append_to_body(new_p)
            else:
                new_tbl = _clone_element(s2[1])
                _mark_table_red(new_tbl)
                append_to_body(new_tbl)
            continue

        if s2 is None:
            # 文档1多出来的（被删除）
            if s1[0] == "paras":
                for elem, _ in s1[1]:
                    new_p = _clone_element(elem)
                    _mark_paragraph_red(new_p, strike=True)
                    append_to_body(new_p)
            else:
                new_tbl = _clone_element(s1[1])
                _mark_table_red(new_tbl, strike=True)
                append_to_body(new_tbl)
            continue

        if s1[0] == "paras" and s2[0] == "paras":
            paras1 = s1[1]  # [(elem, text), ...]
            paras2 = s2[1]
            texts1 = [t for _, t in paras1]
            texts2 = [t for _, t in paras2]

            matcher = difflib.SequenceMatcher(None, texts1, texts2)
            for op, i1, i2, j1, j2 in matcher.get_opcodes():
                if op == "equal":
                    for elem, _ in paras1[i1:i2]:
                        append_to_body(_clone_element(elem))
                elif op == "delete":
                    for elem, _ in paras1[i1:i2]:
                        new_p = _clone_element(elem)
                        _mark_paragraph_red(new_p, strike=True)
                        append_to_body(new_p)
                elif op == "insert":
                    for elem, _ in paras2[j1:j2]:
                        new_p = _clone_element(elem)
                        _mark_paragraph_red(new_p)
                        append_to_body(new_p)
                elif op == "replace":
                    old_items = paras1[i1:i2]
                    new_items = paras2[j1:j2]
                    old_texts = [t for _, t in old_items]
                    new_texts = [t for _, t in new_items]
                    lm = difflib.SequenceMatcher(None, old_texts, new_texts)
                    for lop, li1, li2, lj1, lj2 in lm.get_opcodes():
                        if lop == "equal":
                            for elem, _ in old_items[li1:li2]:
                                append_to_body(_clone_element(elem))
                        elif lop == "delete":
                            for elem, _ in old_items[li1:li2]:
                                new_p = _clone_element(elem)
                                _mark_paragraph_red(new_p, strike=True)
                                append_to_body(new_p)
                        elif lop == "insert":
                            for elem, _ in new_items[lj1:lj2]:
                                new_p = _clone_element(elem)
                                _mark_paragraph_red(new_p)
                                append_to_body(new_p)
                        elif lop == "replace":
                            for k in range(max(li2 - li1, lj2 - lj1)):
                                oi = li1 + k
                                ni = lj1 + k
                                if oi >= li2:
                                    new_p = _clone_element(new_items[ni][0])
                                    _mark_paragraph_red(new_p)
                                    append_to_body(new_p)
                                elif ni >= lj2:
                                    new_p = _clone_element(old_items[oi][0])
                                    _mark_paragraph_red(new_p, strike=True)
                                    append_to_body(new_p)
                                else:
                                    diff_p = _make_char_diff_paragraph(
                                        old_items[oi][0], old_items[oi][1], new_items[ni][1]
                                    )
                                    append_to_body(diff_p)

        elif s1[0] == "table" and s2[0] == "table":
            diff_tbl = _diff_table_elements(s1[1], s2[1])
            append_to_body(diff_tbl)

        else:
            # 类型不匹配
            if s1[0] == "paras":
                for elem, _ in s1[1]:
                    new_p = _clone_element(elem)
                    _mark_paragraph_red(new_p, strike=True)
                    append_to_body(new_p)
            else:
                new_tbl = _clone_element(s1[1])
                _mark_table_red(new_tbl, strike=True)
                append_to_body(new_tbl)
            if s2[0] == "paras":
                for elem, _ in s2[1]:
                    new_p = _clone_element(elem)
                    _mark_paragraph_red(new_p)
                    append_to_body(new_p)
            else:
                new_tbl = _clone_element(s2[1])
                _mark_table_red(new_tbl)
                append_to_body(new_tbl)

    out_doc.save(output)
    print(f"对比完成，结果已保存到: {output}")


def main():
    if len(sys.argv) < 2:
        # 无参数时启动 GUI
        from gui import App
        app = App()
        app.mainloop()
        return

    if len(sys.argv) < 3:
        print("用法: uv run main.py <基准文档.docx> <对比文档.docx> [输出文件.docx]")
        print("  或: uv run main.py  (无参数启动图形界面)")
        sys.exit(1)

    file1 = sys.argv[1]
    file2 = sys.argv[2]
    output = sys.argv[3] if len(sys.argv) > 3 else "对比结果.docx"

    for f in (file1, file2):
        if not Path(f).exists():
            print(f"错误: 文件不存在 - {f}")
            sys.exit(1)

    compare_docs(file1, file2, output)


if __name__ == "__main__":
    main()
