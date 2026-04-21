# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import re

def set_cell_shading(cell, color):
    """设置单元格背景色"""
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color)
    cell._tc.get_or_add_tcPr().append(shading)

def add_heading_with_style(doc, text, level):
    """添加带样式的标题"""
    heading = doc.add_heading(text, level=level)
    for run in heading.runs:
        run.font.name = '微软雅黑'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return heading

def add_table(doc, headers, rows):
    """添加带样式的表格"""
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 表头
    header_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        header_cells[i].text = header
        set_cell_shading(header_cells[i], 'E7E6E6')
        for paragraph in header_cells[i].paragraphs:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                run.bold = True
                run.font.size = Pt(10)
                run.font.name = '微软雅黑'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    # 数据行
    for row_idx, row_data in enumerate(rows):
        row_cells = table.rows[row_idx + 1].cells
        for col_idx, cell_data in enumerate(row_data):
            row_cells[col_idx].text = str(cell_data)
            for paragraph in row_cells[col_idx].paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for run in paragraph.runs:
                    run.font.size = Pt(9)
                    run.font.name = '微软雅黑'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    return table

def markdown_to_docx(md_file, docx_file):
    doc = Document()

    # 设置默认字体
    style = doc.styles['Normal']
    style.font.name = '微软雅黑'
    style.font.size = Pt(10)
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

    with open(md_file, 'r', encoding='utf-8') as f:
        content = f.read()

    lines = content.split('\n')
    in_table = False
    table_headers = []
    table_rows = []

    for i, line in enumerate(lines):
        line = line.strip()

        # 跳过 frontmatter
        if line.startswith('---'):
            continue

        # 标题处理
        if line.startswith('# '):
            add_heading_with_style(doc, line[2:], 0)
        elif line.startswith('## '):
            add_heading_with_style(doc, line[3:], 1)
        elif line.startswith('### '):
            add_heading_with_style(doc, line[4:], 2)
        elif line.startswith('#### '):
            add_heading_with_style(doc, line[5:], 3)

        # 表格处理
        elif line.startswith('|'):
            cells = [c.strip() for c in line.split('|')[1:-1]]
            # 检查是否是分隔行
            if all(re.match(r'^[-:]+$', c.replace(' ', '')) for c in cells if c):
                continue
            if not table_headers:
                table_headers = cells
            else:
                table_rows.append(cells)
        elif not line and table_headers:
            # 表格结束
            add_table(doc, table_headers, table_rows)
            table_headers = []
            table_rows = []

        # Mermaid图表（跳过）
        elif line.startswith('```mermaid'):
            continue
        elif line.startswith('```') and in_table:
            in_table = False
            continue

        # 列表处理
        elif line.startswith('- '):
            para = doc.add_paragraph(line[2:], style='List Bullet')
            for run in para.runs:
                run.font.name = '微软雅黑'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

        elif line.startswith('|') and '|' not in line[:5]:
            continue

        # 普通段落
        elif line and not line.startswith('!'):
            # 处理行内代码
            if '`' in line:
                parts = re.split(r'`([^`]+)`', line)
                for part in parts:
                    if part:
                        p = doc.add_paragraph()
                        run = p.add_run(part)
                        run.font.name = '微软雅黑'
                        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
            else:
                p = doc.add_paragraph(line)
                for run in p.runs:
                    run.font.name = '微软雅黑'
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

        # 空行处理
        elif not line:
            if table_headers:
                add_table(doc, table_headers, table_rows)
                table_headers = []
                table_rows = []
            continue

    # 保存文档
    doc.save(docx_file)
    print(f"已生成: {docx_file}")

if __name__ == '__main__':
    md_file = r'd:\cursor_file\moni\操作手册\模块文档\03_运营管理.md'
    docx_file = r'd:\cursor_file\moni\操作手册\03_运营管理.docx'
    markdown_to_docx(md_file, docx_file)
