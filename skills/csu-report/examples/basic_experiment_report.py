#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU 实验报告示例脚本

完整可运行的 Python 脚本，生成一份符合中南大学格式规范的实验报告。
运行: python basic_experiment_report.py
输出: 实验报告_输出.docx
"""

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement


# ============================================================
# 常量定义
# ============================================================

# 字号映射（pt）
SIZES = {
    '三号': 16, '小三': 15, '四号': 14, '小四': 12,
    '五号': 10.5, '小五': 9,
}

# 字体
FONTS = {
    'simhei': 'SimHei',
    'simsun': 'SimSun',
    'kaiti': 'KaiTi_GB2312',
    'times': 'Times New Roman',
}


# ============================================================
# 辅助函数
# ============================================================

def set_east_asian_font(run, font_name):
    """设置 run 的东亚字体（中文）。"""
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


def add_heading_styled(doc, text, level=1):
    """添加带 CSU 规范样式的标题。

    Level 1: 三号黑体居中
    Level 2: 小四号黑体缩进
    Level 3: 小四号楷体缩进
    """
    if level == 1 and len(doc.paragraphs) > 0:
        # 检查上一段是否已有分页符
        prev = doc.paragraphs[-1]
        has_break = any(
            child.tag.endswith('}br') and child.get(qn('w:type')) == 'page'
            for run in prev.runs for child in run._element
        )
        if not has_break:
            doc.add_page_break()

    p = doc.add_heading(text, level=level)

    for run in p.runs:
        if level == 1:
            run.font.name = FONTS['simhei']
            run.font.size = Pt(SIZES['三号'])
            run.bold = True
            set_east_asian_font(run, FONTS['simhei'])
        elif level == 2:
            run.font.name = FONTS['simhei']
            run.font.size = Pt(SIZES['小四'])
            run.bold = True
            set_east_asian_font(run, FONTS['simhei'])
        elif level == 3:
            run.font.name = FONTS['kaiti']
            run.font.size = Pt(SIZES['小四'])
            set_east_asian_font(run, FONTS['kaiti'])
        run.font.color.rgb = RGBColor(0, 0, 0)

    if level == 1:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(24)
        p.paragraph_format.space_after = Pt(12)
        p.paragraph_format.first_line_indent = Pt(0)
    elif level == 2:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.first_line_indent = Pt(24)
    elif level == 3:
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.first_line_indent = Pt(24)

    return p


def add_body_text(doc, text):
    """添加正文段落。小四号宋体，首行缩进两个汉字，1.5倍行距。"""
    if not text:
        return
    for line in text.strip().split('\n'):
        line = line.strip()
        if not line:
            continue
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(24)
        p.paragraph_format.line_spacing = 1.5
        run = p.add_run(line)
        run.font.name = FONTS['simsun']
        run.font.size = Pt(SIZES['小四'])
        set_east_asian_font(run, FONTS['simsun'])


def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    """设置单元格边框。"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    existing = tcPr.find(qn('w:tcBorders'))
    if existing is not None:
        tcPr.remove(existing)
    tcBorders = OxmlElement('w:tcBorders')
    for edge_name, attrs in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if attrs is None:
            continue
        element = OxmlElement(f'w:{edge_name}')
        for key, val in attrs.items():
            element.set(qn(f'w:{key}'), val)
        tcBorders.append(element)
    tcPr.append(tcBorders)


def set_cell_shading(cell, color):
    """设置单元格底色。"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    existing = tcPr.find(qn('w:shd'))
    if existing is not None:
        tcPr.remove(existing)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color)
    shd.set(qn('w:val'), 'clear')
    tcPr.append(shd)


def add_table_styled(doc, data, caption=None, table_num=1, style='academic'):
    """添加带样式的表格。

    Args:
        style: 'academic'(学术表格), 'three-line'(三线表), 'simple'(简洁表格)
    """
    if caption:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f'表{table_num}  {caption}')
        run.font.name = FONTS['simhei']
        run.font.size = Pt(SIZES['五号'])
        set_east_asian_font(run, FONTS['simhei'])

    rows = len(data)
    cols = len(data[0]) if data else 0
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'

    thick = {'sz': '12', 'val': 'single', 'color': '000000', 'space': '0'}
    thin = {'sz': '4', 'val': 'single', 'color': '000000', 'space': '0'}
    medium = {'sz': '6', 'val': 'single', 'color': '000000', 'space': '0'}
    no_b = {'sz': '0', 'val': 'none', 'color': 'auto', 'space': '0'}

    for i, row_data in enumerate(data):
        for j, cell_text in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(str(cell_text))
            run.font.name = FONTS['simsun']
            run.font.size = Pt(SIZES['五号'])
            set_east_asian_font(run, FONTS['simsun'])

            if i == 0:
                run.bold = True
                run.font.name = FONTS['simhei']
                set_east_asian_font(run, FONTS['simhei'])

            if style == 'academic':
                if i == 0:
                    set_cell_shading(cell, 'D9E2F3')
                elif i % 2 == 0:
                    set_cell_shading(cell, 'F2F2F2')
                set_cell_border(
                    cell,
                    top=thick if i == 0 else thin,
                    bottom=thick if i == rows - 1 else thin,
                    left=thick if j == 0 else thin,
                    right=thick if j == cols - 1 else thin,
                )
            elif style == 'three-line':
                top_b = thick if i == 0 else no_b
                bottom_b = medium if i == 0 else (thick if i == rows - 1 else no_b)
                set_cell_border(cell, top=top_b, bottom=bottom_b, left=no_b, right=no_b)

    # 防止表格行跨页拆分
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cantSplit = OxmlElement('w:cantSplit')
        trPr.append(cantSplit)
        keepNext = OxmlElement('w:keepNext')
        trPr.append(keepNext)

    doc.add_paragraph()
    return table


# ============================================================
# 主流程
# ============================================================

def main():
    doc = Document()

    # ----------------------------------------------------------
    # 页面设置
    # ----------------------------------------------------------
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(2.0)

    # 默认段落样式
    style = doc.styles['Normal']
    style.font.name = FONTS['simsun']
    style.font.size = Pt(SIZES['小四'])
    style.paragraph_format.line_spacing = 1.5
    set_east_asian_font(style.element.get_or_add_rPr(), FONTS['simsun']) if False else None
    # 注：Normal 样式的东亚字体通过 XML 设置
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), FONTS['simsun'])

    # ----------------------------------------------------------
    # 封面页（跳过，留注释说明）
    # ----------------------------------------------------------
    # 封面页请从官方模板复制：resource/附件7：中南大学毕业论文（设计）材料册封面.docx
    # 此处仅添加一个占位说明
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(120)
    run = p.add_run('【封面页请从官方模板复制】')
    run.font.name = FONTS['simhei']
    run.font.size = Pt(SIZES['三号'])
    run.font.color.rgb = RGBColor(255, 0, 0)
    set_east_asian_font(run, FONTS['simhei'])

    doc.add_page_break()

    # ----------------------------------------------------------
    # 一、实验目的
    # ----------------------------------------------------------
    add_heading_styled(doc, '一、实验目的', level=1)
    add_body_text(doc, '1. 掌握 Python 基本语法和数据结构的使用方法。')
    add_body_text(doc, '2. 理解面向对象编程的核心概念，包括类、继承和多态。')
    add_body_text(doc, '3. 学会使用 Python 标准库进行文件操作和异常处理。')

    # ----------------------------------------------------------
    # 二、实验原理
    # ----------------------------------------------------------
    add_heading_styled(doc, '二、实验原理', level=1)
    add_body_text(doc, (
        'Python 是一种解释型、面向对象的高级编程语言。其核心设计理念是代码可读性，'
        '通过缩进组织代码块，使用动态类型系统支持多种编程范式。'
    ))
    add_body_text(doc, (
        '面向对象编程（OOP）通过类和对象的概念组织代码，将数据和操作数据的方法封装在一起。'
        '继承机制允许子类复用父类的属性和方法，多态使得同一接口可以有不同的实现。'
    ))

    # ----------------------------------------------------------
    # 三、实验设备与材料
    # ----------------------------------------------------------
    add_heading_styled(doc, '三、实验设备与材料', level=1)
    add_body_text(doc, '1. 计算机（Windows 11 操作系统）')
    add_body_text(doc, '2. Python 3.11 开发环境')
    add_body_text(doc, '3. PyCharm IDE')

    # ----------------------------------------------------------
    # 四、实验步骤
    # ----------------------------------------------------------
    add_heading_styled(doc, '四、实验步骤', level=1)

    add_heading_styled(doc, '4.1 基本语法练习', level=2)
    add_body_text(doc, (
        '首先创建 Python 脚本文件，练习变量定义、条件判断和循环语句。'
        '使用 list、dict 等内置数据结构完成数据存储和操作。'
    ))

    add_heading_styled(doc, '4.2 类与对象', level=2)
    add_body_text(doc, (
        '定义一个 Student 类，包含姓名、学号、成绩等属性，'
        '以及计算平均分、显示信息等方法。通过继承创建 GraduateStudent 子类。'
    ))

    # ----------------------------------------------------------
    # 五、实验结果
    # ----------------------------------------------------------
    add_heading_styled(doc, '五、实验结果', level=1)
    add_body_text(doc, '程序成功运行，各项功能测试通过。以下是测试数据汇总：')

    # 添加数据表格
    add_table_styled(doc, [
        ['测试项目', '预期结果', '实际结果', '是否通过'],
        ['变量定义与输出', '正确显示', '正确显示', '是'],
        ['列表操作', '排序成功', '排序成功', '是'],
        ['类的实例化', '对象创建', '对象创建', '是'],
        ['继承与多态', '方法重写', '方法重写', '是'],
        ['异常处理', '捕获异常', '捕获异常', '是'],
    ], caption='功能测试结果', table_num=1)

    # ----------------------------------------------------------
    # 六、数据分析
    # ----------------------------------------------------------
    add_heading_styled(doc, '六、数据分析', level=1)
    add_body_text(doc, (
        '从测试结果来看，所有功能模块均按预期工作。Python 的动态类型特性使得代码编写更加灵活，'
        '但也需要注意类型检查以避免运行时错误。面向对象编程的封装特性有效地提高了代码的可维护性。'
    ))

    # ----------------------------------------------------------
    # 七、结论
    # ----------------------------------------------------------
    add_heading_styled(doc, '七、结论', level=1)
    add_body_text(doc, (
        '通过本次实验，掌握了 Python 的基本语法和面向对象编程技术。'
        '实验结果表明，Python 语言简洁易读，适合快速开发。'
        '在后续学习中，将进一步探索 Python 在数据分析和机器学习领域的应用。'
    ))

    # ----------------------------------------------------------
    # 保存
    # ----------------------------------------------------------
    output_path = '实验报告_输出.docx'
    doc.save(output_path)
    print(f'实验报告已生成: {output_path}')


if __name__ == '__main__':
    main()
