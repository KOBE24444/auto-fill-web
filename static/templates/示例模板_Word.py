# -*- coding: utf-8 -*-
"""
生成示例模板文件 - Word 和 Excel
运行: python 生成示例模板.py
"""
import os
import sys

# 确保能 import docx 和 openpyxl
try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
except ImportError:
    print("缺少 python-docx，正在安装...")
    os.system(f"{sys.executable} -m pip install python-docx -q")
    from docx import Document
    from docx.shared import Pt, RGBColor, Inches, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    print("缺少 openpyxl，正在安装...")
    os.system(f"{sys.executable} -m pip install openpyxl -q")
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def set_run_font(run, name='宋体', size=12, bold=False, color=None):
    """设置 run 的字体"""
    run.font.name = name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), name)
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)


def create_word_template():
    """创建 Word 示例模板"""
    doc = Document()

    # 设置默认字体
    style = doc.styles['Normal']
    style.font.name = '宋体'
    style._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    style.font.size = Pt(12)

    # 标题
    title = doc.add_heading('科研项目申报表', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in title.runs:
        set_run_font(run, '黑体', 22, bold=True, color=(30, 64, 175))

    doc.add_paragraph()  # 空行

    # 基本信息 section
    h1 = doc.add_heading('一、基本信息', 1)
    for run in h1.runs:
        set_run_font(run, '黑体', 14, bold=True, color=(37, 99, 235))

    # 基本信息表格
    table = doc.add_table(rows=6, cols=4)
    table.style = 'Table Grid'

    basic_info = [
        ('姓名', '{{姓名}}', '职称', '{{职称}}'),
        ('工作单位', '{{单位}}', '联系电话', '{{联系电话}}'),
        ('电子邮箱', '{{邮箱}}', '研究方向', '{{研究方向}}'),
        ('学历/学位', '{{学历}}', '填写日期', '{{日期}}'),
        ('通讯地址', '{{单位}}', '邮政编码', ''),
        ('项目总数', '{{项目数量}}', '论文总数', '{{论文数量}}'),
    ]

    for row_idx, row_data in enumerate(basic_info):
        row = table.rows[row_idx]
        for col_idx, cell_text in enumerate(row_data):
            cell = row.cells[col_idx]
            cell.text = cell_text
            for para in cell.paragraphs:
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                for run in para.runs:
                    if col_idx % 2 == 0:  # 标签列
                        set_run_font(run, '宋体', 10.5, bold=True)
                    else:  # 值列
                        if '{{' in cell_text:
                            set_run_font(run, '宋体', 10.5, bold=True, color=(220, 38, 38))
                        else:
                            set_run_font(run, '宋体', 10.5)

    doc.add_paragraph()

    # 科研项目 section
    h2 = doc.add_heading('二、科研项目', 1)
    for run in h2.runs:
        set_run_font(run, '黑体', 14, bold=True, color=(37, 99, 235))

    p = doc.add_paragraph()
    run = p.add_run('近五年主持/参与的科研项目：')
    set_run_font(run, '宋体', 11, bold=True)

    # 项目列表说明
    p2 = doc.add_paragraph()
    run2 = p2.add_run('{{项目列表}}')
    set_run_font(run2, '仿宋', 11, color=(220, 38, 38))

    p3 = doc.add_paragraph()
    run3 = p3.add_run('（请在个人信息中维护项目列表，系统将自动填入）')
    set_run_font(run3, '宋体', 9, color=(156, 163, 175))

    doc.add_paragraph()

    # 学术论文 section
    h3 = doc.add_heading('三、学术论文', 1)
    for run in h3.runs:
        set_run_font(run, '黑体', 14, bold=True, color=(37, 99, 235))

    p4 = doc.add_paragraph()
    run4 = p4.add_run('近年来发表的代表性学术论文：')
    set_run_font(run4, '宋体', 11, bold=True)

    p5 = doc.add_paragraph()
    run5 = p5.add_run('{{论文列表}}')
    set_run_font(run5, '仿宋', 11, color=(220, 38, 38))

    p6 = doc.add_paragraph()
    run6 = p6.add_run('（请在个人信息中维护论文列表，系统将自动填入）')
    set_run_font(run6, '宋体', 9, color=(156, 163, 175))

    doc.add_paragraph()

    # 专利 section
    h4 = doc.add_heading('四、专利情况', 1)
    for run in h4.runs:
        set_run_font(run, '黑体', 14, bold=True, color=(37, 99, 235))

    p7 = doc.add_paragraph()
    run7 = p7.add_run('已授权/申请中的专利：')
    set_run_font(run7, '宋体', 11, bold=True)

    p8 = doc.add_paragraph()
    run8 = p8.add_run('{{专利列表}}')
    set_run_font(run8, '仿宋', 11, color=(220, 38, 38))

    doc.add_paragraph()

    # 声明 section
    h5 = doc.add_heading('五、个人声明', 1)
    for run in h5.runs:
        set_run_font(run, '黑体', 14, bold=True, color=(37, 99, 235))

    statement = doc.add_paragraph()
    statement_run = statement.add_run(
        f'    本人郑重声明，以上信息真实有效，如有虚假，愿承担相应责任。'
        f'\n\n    填表人签名：__________________'
        f'\n    填写日期：{{日期}}'
    )
    set_run_font(statement_run, '宋体', 11)
    statement.paragraph_format.line_spacing = 1.5

    # 保存
    output_path = os.path.join(BASE_DIR, '示例模板.docx')
    doc.save(output_path)
    print(f"✅ Word 示例模板已生成：{output_path}")
    return output_path


def create_excel_template():
    """创建 Excel 示例模板"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '个人信息表'

    # 样式定义
    header_font = Font(name='微软雅黑', size=13, bold=True, color='FFFFFF')
    header_fill = PatternFill(fill_type='solid', fgColor='4F46E5')
    label_font = Font(name='微软雅黑', size=11, bold=True, color='374151')
    value_font = Font(name='微软雅黑', size=11, color='1F2937')
    placeholder_font = Font(name='微软雅黑', size=11, color='DC2626', bold=True)
    thin_border = Border(
        left=Side(style='thin', color='E5E7EB'),
        right=Side(style='thin', color='E5E7EB'),
        top=Side(style='thin', color='E5E7EB'),
        bottom=Side(style='thin', color='E5E7EB')
    )
    header_border = Border(
        left=Side(style='medium', color='4F46E5'),
        right=Side(style='medium', color='4F46E5'),
        top=Side(style='medium', color='4F46E5'),
        bottom=Side(style='medium', color='4F46E5')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center')
    wrap_align = Alignment(horizontal='left', vertical='top', wrap_text=True)

    # 设置列宽
    ws.column_dimensions['A'].width = 18
    ws.column_dimensions['B'].width = 28
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 28

    row = 1

    # === 大标题 ===
    ws.merge_cells(f'A{row}:D{row}')
    title_cell = ws[f'A{row}']
    title_cell.value = '个人基本信息汇总表'
    title_cell.font = Font(name='微软雅黑', size=18, bold=True, color='1F2937')
    title_cell.alignment = center_align
    title_cell.fill = PatternFill(fill_type='solid', fgColor='EEF2FF')
    ws.row_dimensions[row].height = 42
    row += 1

    # 空行
    row += 1

    # === 基本信息区 ===
    info_items = [
        ('姓名', '{{姓名}}', '职称', '{{职称}}'),
        ('工作单位', '{{单位}}', '联系电话', '{{联系电话}}'),
        ('电子邮箱', '{{邮箱}}', '研究方向', '{{研究方向}}'),
        ('最高学历', '{{学历}}', '填表日期', '{{日期}}'),
    ]

    for label1, val1, label2, val2 in info_items:
        ws[f'A{row}'].value = label1
        ws[f'A{row}'].font = label_font
        ws[f'A{row}'].border = thin_border
        ws[f'A{row}'].alignment = center_align
        ws[f'A{row}'].fill = PatternFill(fill_type='solid', fgColor='F9FAFB')

        ws[f'B{row}'].value = val1
        is_placeholder = '{{' in val1
        ws[f'B{row}'].font = placeholder_font if is_placeholder else value_font
        ws[f'B{row}'].border = thin_border
        ws[f'B{row}'].alignment = left_align

        ws[f'C{row}'].value = label2
        ws[f'C{row}'].font = label_font
        ws[f'C{row}'].border = thin_border
        ws[f'C{row}'].alignment = center_align
        ws[f'C{row}'].fill = PatternFill(fill_type='solid', fgColor='F9FAFB')

        ws[f'D{row}'].value = val2
        is_placeholder2 = '{{' in val2
        ws[f'D{row}'].font = placeholder_font if is_placeholder2 else value_font
        ws[f'D{row}'].border = thin_border
        ws[f'D{row}'].alignment = left_align

        ws.row_dimensions[row].height = 26
        row += 1

    # 空行
    row += 1

    # === 科研项目区 ===
    ws.merge_cells(f'A{row}:D{row}')
    section_header = ws[f'A{row}']
    section_header.value = '📋 科研项目'
    section_header.font = Font(name='微软雅黑', size=13, bold=True, color='FFFFFF')
    section_header.fill = PatternFill(fill_type='solid', fgColor='4F46E5')
    section_header.alignment = center_align
    section_header.border = header_border
    ws.row_dimensions[row].height = 30
    row += 1

    # 项目表头
    headers = ['序号', '项目名称', '起止时间', '资助来源']
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=row, column=col)
        cell.value = h
        cell.font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(fill_type='solid', fgColor='818CF8')
        cell.alignment = center_align
        cell.border = thin_border
    ws.row_dimensions[row].height = 24
    row += 1

    # 项目示例行（用占位符）
    project_items = [
        ('1', '{{项目名称_1}}', '{{项目时间_1}}', '{{项目来源_1}}'),
        ('2', '{{项目名称_2}}', '{{项目时间_2}}', '{{项目来源_2}}'),
        ('3', '{{项目名称_3}}', '{{项目时间_3}}', '{{项目来源_3}}'),
    ]
    for item in project_items:
        for col, val in enumerate(item, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = val
            cell.font = placeholder_font
            cell.border = thin_border
            cell.alignment = center_align if col == 1 else left_align
        ws.row_dimensions[row].height = 24
        row += 1

    # 空行
    row += 1

    # === 学术论文区 ===
    ws.merge_cells(f'A{row}:D{row}')
    section2 = ws[f'A{row}']
    section2.value = '📄 学术论文'
    section2.font = Font(name='微软雅黑', size=13, bold=True, color='FFFFFF')
    section2.fill = PatternFill(fill_type='solid', fgColor='0891B2')
    section2.alignment = center_align
    section2.border = Border(
        left=Side(style='medium', color='0891B2'),
        right=Side(style='medium', color='0891B2'),
        top=Side(style='medium', color='0891B2'),
        bottom=Side(style='medium', color='0891B2')
    )
    ws.row_dimensions[row].height = 30
    row += 1

    # 论文表头
    paper_headers = ['序号', '论文题目', '期刊/会议', '发表年份']
    for col, h in enumerate(paper_headers, 1):
        cell = ws.cell(row=row, column=col)
        cell.value = h
        cell.font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(fill_type='solid', fgColor='22D3EE')
        cell.alignment = center_align
        cell.border = thin_border
    ws.row_dimensions[row].height = 24
    row += 1

    # 论文示例行
    paper_items = [
        ('1', '{{论文题目_1}}', '{{论文期刊_1}}', '{{论文年份_1}}'),
        ('2', '{{论文题目_2}}', '{{论文期刊_2}}', '{{论文年份_2}}'),
        ('3', '{{论文题目_3}}', '{{论文期刊_3}}', '{{论文年份_3}}'),
    ]
    for item in paper_items:
        for col, val in enumerate(item, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = val
            cell.font = placeholder_font
            cell.border = thin_border
            cell.alignment = center_align if col in [1, 4] else left_align
            if col in [2, 3]:
                cell.alignment = wrap_align
        ws.row_dimensions[row].height = 30
        row += 1

    # 空行
    row += 1

    # === 专利区 ===
    ws.merge_cells(f'A{row}:D{row}')
    section3 = ws[f'A{row}']
    section3.value = '💡 专利信息'
    section3.font = Font(name='微软雅黑', size=13, bold=True, color='FFFFFF')
    section3.fill = PatternFill(fill_type='solid', fgColor='059669')
    section3.alignment = center_align
    section3.border = Border(
        left=Side(style='medium', color='059669'),
        right=Side(style='medium', color='059669'),
        top=Side(style='medium', color='059669'),
        bottom=Side(style='medium', color='059669')
    )
    ws.row_dimensions[row].height = 30
    row += 1

    patent_headers = ['序号', '专利名称', '专利号', '状态']
    for col, h in enumerate(patent_headers, 1):
        cell = ws.cell(row=row, column=col)
        cell.value = h
        cell.font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
        cell.fill = PatternFill(fill_type='solid', fgColor='34D399')
        cell.alignment = center_align
        cell.border = thin_border
    ws.row_dimensions[row].height = 24
    row += 1

    patent_items = [
        ('1', '{{专利名称_1}}', '{{专利号_1}}', '{{专利状态_1}}'),
        ('2', '{{专利名称_2}}', '{{专利号_2}}', '{{专利状态_2}}'),
    ]
    for item in patent_items:
        for col, val in enumerate(item, 1):
            cell = ws.cell(row=row, column=col)
            cell.value = val
            cell.font = placeholder_font
            cell.border = thin_border
            cell.alignment = center_align if col in [1, 4] else left_align
        ws.row_dimensions[row].height = 26
        row += 1

    # 空行
    row += 1

    # === 说明区 ===
    ws.merge_cells(f'A{row}:D{row}')
    note_cell = ws[f'A{row}']
    note_cell.value = (
        '📌 使用说明：'
        '请在「个人信息」页面完善您的资料后，在「上传模板」上传本文件，'
        '系统将自动将个人信息填入红色标记的 {{占位符}} 位置。'
    )
    note_cell.font = Font(name='微软雅黑', size=10, color='6B7280', italic=True)
    note_cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    note_cell.fill = PatternFill(fill_type='solid', fgColor='F3F4F6')
    note_cell.border = thin_border
    ws.row_dimensions[row].height = 40

    # 保存
    output_path = os.path.join(BASE_DIR, '示例模板.xlsx')
    wb.save(output_path)
    print(f"✅ Excel 示例模板已生成：{output_path}")
    return output_path


if __name__ == '__main__':
    print("=" * 50)
    print("开始生成示例模板文件...")
    print("=" * 50)

    templates_dir = os.path.join(BASE_DIR)
    os.makedirs(templates_dir, exist_ok=True)

    create_word_template()
    create_excel_template()

    print("=" * 50)
    print("全部示例模板生成完成！")
    print(f"文件位置：{templates_dir}")
    print("=" * 50)
