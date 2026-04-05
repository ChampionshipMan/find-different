#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Word文档比较工具
比较两个Word文档，标记差异内容
"""

import sys
import argparse
from difflib import SequenceMatcher
from docx import Document
from docx.shared import RGBColor
from docx.oxml.ns import qn


def get_run_diff(text1, text2):
    """
    比较两段文本的差异，返回带标记的文本
    返回格式: [(text, is_added, is_deleted), ...]
    is_added: 新增内容（红色字体）
    is_deleted: 删除内容（删除线+红色字体）
    """
    if not text1 and not text2:
        return []
    if not text1:
        return [(text2, True, False)]
    if not text2:
        return [(text1, False, True)]

    matcher = SequenceMatcher(None, text1, text2)
    result = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            result.append((text1[i1:i2], False, False))
        elif tag == 'delete':
            result.append((text1[i1:i2], False, True))
        elif tag == 'insert':
            result.append((text2[j1:j2], True, False))
        elif tag == 'replace':
            # 替换操作：标记为删除和新增
            result.append((text1[i1:i2], False, True))
            result.append((text2[j1:j2], True, False))

    return result


def apply_run_style(run, is_added, is_deleted):
    """应用差异样式到run"""
    # 设置中文字体，避免显示为方框
    run.font.name = '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    if is_added:
        run.font.color.rgb = RGBColor(255, 0, 0)
    if is_deleted:
        run.font.color.rgb = RGBColor(255, 0, 0)
        run.font.strike = True


def compare_and_add_paragraph(base_para, new_para, output_doc):
    """比较并添加段落"""
    text1 = base_para.text.strip()
    text2 = new_para.text.strip()

    if not text1 and not text2:
        return

    # 创建输出段落
    output_para = output_doc.add_paragraph()

    if not text1:
        # 新增内容
        run = output_para.add_run(text2)
        run.font.name = '微软雅黑'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        apply_run_style(run, True, False)
    elif not text2:
        # 删除内容
        run = output_para.add_run(text1)
        run.font.name = '微软雅黑'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
        apply_run_style(run, False, True)
    else:
        # 比较差异
        diffs = get_run_diff(text1, text2)
        for text, is_added, is_deleted in diffs:
            if text:
                run = output_para.add_run(text)
                run.font.name = '微软雅黑'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                apply_run_style(run, is_added, is_deleted)


def compare_and_add_table(base_table, new_table, output_doc):
    """比较并添加表格"""
    base_rows = len(base_table.rows)
    new_rows = len(new_table.rows)

    if base_rows == 0 and new_rows == 0:
        return

    # 创建输出表格（以基准表格的行列数为基准）
    output_table = output_doc.add_table(rows=base_rows, cols=len(base_table.columns))

    # 逐行比较
    max_rows = max(base_rows, new_rows)
    for row_idx in range(max_rows):
        if row_idx < base_rows:
            base_row = base_table.rows[row_idx]
        else:
            base_row = None

        if row_idx < new_rows:
            new_row = new_table.rows[row_idx]
        else:
            new_row = None

        if row_idx < base_rows:
            output_row = output_table.rows[row_idx]
        else:
            output_row = None

        # 逐单元格比较
        if base_row and output_row:
            max_cols = max(len(base_row.cells), len(new_row.cells) if new_row else 0)
            for col_idx in range(max_cols):
                base_text = base_row.cells[col_idx].text.strip() if col_idx < len(base_row.cells) else ""
                new_text = new_row.cells[col_idx].text.strip() if new_row and col_idx < len(new_row.cells) else ""

                output_cell = output_row.cells[col_idx]

                # 清空单元格
                output_cell.text = ""

                if not base_text and new_text:
                    # 新增内容
                    run = output_cell.paragraphs[0].add_run(new_text)
                    run.font.name = '微软雅黑'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                    apply_run_style(run, True, False)
                elif base_text and not new_text:
                    # 删除内容
                    run = output_cell.paragraphs[0].add_run(base_text)
                    run.font.name = '微软雅黑'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                    apply_run_style(run, False, True)
                elif base_text and new_text:
                    # 比较差异
                    diffs = get_run_diff(base_text, new_text)
                    for text, is_added, is_deleted in diffs:
                        if text:
                            run = output_cell.paragraphs[0].add_run(text)
                            run.font.name = '微软雅黑'
                            run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                            apply_run_style(run, is_added, is_deleted)


def extract_paragraphs_and_tables(doc):
    """提取文档中的段落和表格，保持顺序"""
    elements = []
    for element in doc.element.body:
        if element.tag.endswith('p'):
            elements.append(('paragraph', None))
        elif element.tag.endswith('tbl'):
            elements.append(('table', None))

    # 重新构建实际的段落和表格对象
    para_idx = 0
    table_idx = 0
    result = []

    for elem_type, _ in elements:
        if elem_type == 'paragraph':
            if para_idx < len(doc.paragraphs):
                result.append(('paragraph', doc.paragraphs[para_idx]))
                para_idx += 1
        elif elem_type == 'table':
            if table_idx < len(doc.tables):
                result.append(('table', doc.tables[table_idx]))
                table_idx += 1

    return result


def compare_documents(base_path, new_path, output_path):
    """比较两个Word文档"""
    print(f"正在读取文档...")
    print(f"基准文档: {base_path}")
    print(f"比较文档: {new_path}")

    base_doc = Document(base_path)
    new_doc = Document(new_path)
    output_doc = Document()

    # 提取文档元素
    base_elements = extract_paragraphs_and_tables(base_doc)
    new_elements = extract_paragraphs_and_tables(new_doc)

    print(f"基准文档包含: {len(base_elements)} 个元素")
    print(f"比较文档包含: {len(new_elements)} 个元素")

    # 逐个比较元素
    max_elements = max(len(base_elements), len(new_elements))

    for idx in range(max_elements):
        base_elem_type, base_elem = base_elements[idx] if idx < len(base_elements) else (None, None)
        new_elem_type, new_elem = new_elements[idx] if idx < len(new_elements) else (None, None)

        if base_elem_type == 'paragraph' and new_elem_type == 'paragraph':
            # 都是段落，比较内容
            compare_and_add_paragraph(base_elem, new_elem, output_doc)
        elif base_elem_type == 'table' and new_elem_type == 'table':
            # 都是表格，比较内容
            compare_and_add_table(base_elem, new_elem, output_doc)
        elif base_elem_type == 'paragraph' and new_elem_type is None:
            # 基准文档有段落，新文档没有（删除）
            output_para = output_doc.add_paragraph()
            run = output_para.add_run(base_elem.text)
            run.font.name = '微软雅黑'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            apply_run_style(run, False, True)
        elif base_elem_type is None and new_elem_type == 'paragraph':
            # 新文档有段落，基准文档没有（新增）
            output_para = output_doc.add_paragraph()
            run = output_para.add_run(new_elem.text)
            run.font.name = '微软雅黑'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            apply_run_style(run, True, False)
        elif base_elem_type == 'table' and new_elem_type is None:
            # 基准文档有表格，新文档没有（删除）
            # 创建空表格标记为删除
            output_table = output_doc.add_table(rows=len(base_elem.rows), cols=len(base_elem.columns))
            for row_idx, row in enumerate(output_table.rows):
                for col_idx, cell in enumerate(row.cells):
                    base_text = base_elem.rows[row_idx].cells[col_idx].text.strip()
                    cell.text = ""
                    run = cell.paragraphs[0].add_run(base_text)
                    run.font.name = '微软雅黑'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                    apply_run_style(run, False, True)
        elif base_elem_type is None and new_elem_type == 'table':
            # 新文档有表格，基准文档没有（新增）
            output_table = output_doc.add_table(rows=len(new_elem.rows), cols=len(new_elem.columns))
            for row_idx, row in enumerate(output_table.rows):
                for col_idx, cell in enumerate(row.cells):
                    new_text = new_elem.rows[row_idx].cells[col_idx].text.strip()
                    cell.text = ""
                    run = cell.paragraphs[0].add_run(new_text)
                    run.font.name = '微软雅黑'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
                    apply_run_style(run, True, False)

    # 保存输出文档
    print(f"正在保存输出文档...")
    output_doc.save(output_path)
    print(f"比较完成！结果已保存到: {output_path}")


def main():
    parser = argparse.ArgumentParser(description='Word文档比较工具')
    parser.add_argument('base_doc', help='基准文档路径（第一个参数）')
    parser.add_argument('compare_doc', help='比较文档路径（第二个参数）')
    parser.add_argument('-o', '--output', help='输出文档路径（默认: diff_output.docx）',
                        default='diff_output.docx')

    args = parser.parse_args()

    try:
        compare_documents(args.base_doc, args.compare_doc, args.output)
    except Exception as e:
        print(f"错误: {e}")
        sys.exit(1)


if __name__ == '__main__':
    main()