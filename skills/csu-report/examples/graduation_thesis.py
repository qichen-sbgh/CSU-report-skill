#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU 毕业论文示例脚本

完整可运行的 Python 脚本，生成一份符合中南大学格式规范的毕业论文。
运行: python graduation_thesis.py
输出: 毕业论文_输出.docx

依赖: pip install python-docx matplotlib
"""

import io
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement


# ============================================================
# 常量
# ============================================================

SIZES = {
    '三号': 16, '小三': 15, '四号': 14, '小四': 12,
    '五号': 10.5, '小五': 9,
}

FONTS = {
    'simhei': 'SimHei',
    'simsun': 'SimSun',
    'kaiti': 'KaiTi_GB2312',
    'times': 'Times New Roman',
}

ACADEMIC_COLORS = ['#2E5E8E', '#E8594F', '#4DAF4A', '#984EA3', '#FF7F00']


# ============================================================
# 辅助函数
# ============================================================

def set_east_asian_font(run, font_name):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


def set_run_font(run, cn_font='SimSun', en_font='Times New Roman', size=12, bold=False):
    run.font.name = en_font
    run.font.size = Pt(size)
    run.bold = bold
    set_east_asian_font(run, cn_font)


def insert_field(paragraph, field_code):
    """插入 Word 域代码（用于页码）。"""
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    run1 = paragraph.add_run()
    run1._element.append(fld_begin)

    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = f' {field_code} '
    run2 = paragraph.add_run()
    run2._element.append(instr)

    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    run_sep = paragraph.add_run()
    run_sep._element.append(fld_sep)

    paragraph.add_run(' ')

    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run3 = paragraph.add_run()
    run3._element.append(fld_end)


def add_page_header_footer(section, header_title='', is_front_matter=False):
    """为 section 添加页眉页脚。

    页眉：左"中南大学" + 右对齐制表符 + 标题
    页脚：前言罗马数字 / 正文"第X页 共Y页"
    """
    # 页脚
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if is_front_matter:
        insert_field(p, 'PAGE \\* ROMAN')
    else:
        r = p.add_run('第')
        set_run_font(r, cn_font=FONTS['simsun'], size=SIZES['小五'])
        insert_field(p, 'PAGE')
        r2 = p.add_run('页 共')
        set_run_font(r2, cn_font=FONTS['simsun'], size=SIZES['小五'])
        insert_field(p, 'NUMPAGES')
        r3 = p.add_run('页')
        set_run_font(r3, cn_font=FONTS['simsun'], size=SIZES['小五'])

    # 页眉：左"中南大学" + tab + 右标题
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # tab stop 位置 = 21 - 3 - 2 = 16cm
    from docx.shared import Cm
    tab_stops = hp.paragraph_format.tab_stops
    tab_stops.add_tab_stop(Cm(16.0), WD_ALIGN_PARAGRAPH.RIGHT)

    r_left = hp.add_run('中南大学')
    r_left.font.name = FONTS['simhei']
    r_left.font.size = Pt(SIZES['小五'])
    set_east_asian_font(r_left, FONTS['simhei'])

    hp.add_run('\t')

    r_right = hp.add_run(header_title)
    r_right.font.name = FONTS['simhei']
    r_right.font.size = Pt(SIZES['小五'])
    set_east_asian_font(r_right, FONTS['simhei'])


def add_section_break(doc, header_title='', is_front_matter=False):
    """添加新分节并设置页眉页脚。"""
    new_section = doc.add_section()
    new_section.page_width = Cm(21.0)
    new_section.page_height = Cm(29.7)
    new_section.top_margin = Cm(2.5)
    new_section.bottom_margin = Cm(2.5)
    new_section.left_margin = Cm(3.0)
    new_section.right_margin = Cm(2.0)
    add_page_header_footer(new_section, header_title=header_title, is_front_matter=is_front_matter)
    return new_section


def add_heading_styled(doc, text, level=1):
    if level == 1 and len(doc.paragraphs) > 0:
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


def add_abstract_cn(doc, abstract, keywords):
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(24)
    run_title = p_title.add_run('摘  要')
    run_title.font.name = FONTS['simhei']
    run_title.font.size = Pt(SIZES['三号'])
    run_title.bold = True
    set_east_asian_font(run_title, FONTS['simhei'])

    add_body_text(doc, abstract)

    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_before = Pt(12)
    p_kw.paragraph_format.space_after = Pt(0)
    r1 = p_kw.add_run('关键词：')
    r1.font.name = FONTS['simsun']
    r1.font.size = Pt(SIZES['小四'])
    r1.bold = True
    set_east_asian_font(r1, FONTS['simsun'])
    r2 = p_kw.add_run(keywords)
    r2.font.name = FONTS['simsun']
    r2.font.size = Pt(SIZES['小四'])
    set_east_asian_font(r2, FONTS['simsun'])

    doc.add_page_break()


def add_abstract_en(doc, abstract, keywords, title_en=None):
    if title_en:
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(24)
        p_title.paragraph_format.space_after = Pt(24)
        run_title = p_title.add_run(title_en)
        run_title.font.name = FONTS['times']
        run_title.font.size = Pt(SIZES['小三'])
        run_title.bold = True

    p_abs = doc.add_paragraph()
    p_abs.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abs.paragraph_format.space_before = Pt(24)
    p_abs.paragraph_format.space_after = Pt(24)
    run_abs = p_abs.add_run('ABSTRACT')
    run_abs.font.name = FONTS['times']
    run_abs.font.size = Pt(SIZES['三号'])
    run_abs.bold = True

    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(48)
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(abstract)
    run.font.name = FONTS['times']
    run.font.size = Pt(SIZES['小四'])

    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_before = Pt(12)
    p_kw.paragraph_format.space_after = Pt(0)
    r1 = p_kw.add_run('Key words: ')
    r1.font.name = FONTS['times']
    r1.font.size = Pt(SIZES['小四'])
    r1.bold = True
    r2 = p_kw.add_run(keywords)
    r2.font.name = FONTS['times']
    r2.font.size = Pt(SIZES['小四'])

    doc.add_page_break()


def add_toc_placeholder(doc):
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(12)
    run_title = p_title.add_run('目  录')
    run_title.font.name = FONTS['simhei']
    run_title.font.size = Pt(SIZES['三号'])
    run_title.bold = True
    set_east_asian_font(run_title, FONTS['simhei'])

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    run = p.add_run('（请在 Word 中插入目录：引用 → 目录 → 自动目录）')
    run.font.name = FONTS['simsun']
    run.font.size = Pt(SIZES['小四'])
    run.font.color.rgb = RGBColor(255, 0, 0)
    set_east_asian_font(run, FONTS['simsun'])

    doc.add_page_break()


def add_declaration_placeholder(doc, title, instructions):
    """添加原创性声明/授权书占位页。"""
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(12)
    run_title = p_title.add_run(f'【请从官方模板复制{title}】')
    run_title.font.name = FONTS['simhei']
    run_title.font.size = Pt(SIZES['三号'])
    run_title.bold = True
    set_east_asian_font(run_title, FONTS['simhei'])

    p_inst = doc.add_paragraph()
    p_inst.paragraph_format.line_spacing = 1.5
    run_inst = p_inst.add_run(instructions)
    run_inst.font.name = FONTS['simsun']
    run_inst.font.size = Pt(SIZES['小四'])
    set_east_asian_font(run_inst, FONTS['simsun'])

    p_note = doc.add_paragraph()
    p_note.paragraph_format.line_spacing = 1.5
    run_note = p_note.add_run('（请删除本页内容，替换为官方模板中的对应页面）')
    run_note.font.name = FONTS['simsun']
    run_note.font.size = Pt(SIZES['小四'])
    run_note.font.color.rgb = RGBColor(255, 0, 0)
    set_east_asian_font(run_note, FONTS['simsun'])

    doc.add_page_break()


def add_figure(doc, fig, caption=None, fig_num=1, width_cm=14):
    """基准参数：DPI=500, 嵌入宽度=14cm。"""
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=500, bbox_inches='tight')
    buf.seek(0)

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_img = p_img.add_run()
    run_img.add_picture(buf, width=Cm(width_cm))

    if caption:
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_cap = p_cap.add_run(f'图{fig_num}  {caption}')
        run_cap.font.name = FONTS['times']
        run_cap.font.size = Pt(SIZES['五号'])
        set_east_asian_font(run_cap, FONTS['simhei'])

    doc.add_paragraph()
    plt.close(fig)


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


def add_table_styled(doc, data, caption=None, table_num=1, style='three-line'):
    """添加带样式的表格。毕业论文默认使用三线表。"""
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

            if style == 'three-line':
                top_b = thick if i == 0 else no_b
                bottom_b = medium if i == 0 else (thick if i == rows - 1 else no_b)
                set_cell_border(cell, top=top_b, bottom=bottom_b, left=no_b, right=no_b)
            elif style == 'academic':
                if i == 0:
                    tc = cell._tc
                    tcPr = tc.get_or_add_tcPr()
                    shd = OxmlElement('w:shd')
                    shd.set(qn('w:fill'), 'D9E2F3')
                    shd.set(qn('w:val'), 'clear')
                    tcPr.append(shd)
                thin = {'sz': '4', 'val': 'single', 'color': '000000', 'space': '0'}
                set_cell_border(
                    cell,
                    top=thick if i == 0 else thin,
                    bottom=thick if i == rows - 1 else thin,
                    left=thick if j == 0 else thin,
                    right=thick if j == cols - 1 else thin,
                )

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
    plt.rcParams.update({
        'font.sans-serif': ['SimSun', 'SimHei', 'Microsoft YaHei'],
        'axes.unicode_minus': False,
        'font.size': 12,
        'axes.titlesize': 14,
        'axes.labelsize': 12,
        'xtick.labelsize': 10.5,
        'ytick.labelsize': 10.5,
        'legend.fontsize': 10.5,
        'figure.constrained_layout.use': True,
        'lines.linewidth': 1.5,
        'figure.facecolor': 'white',
        'axes.facecolor': 'white',
        'axes.grid': True,
        'grid.color': '#CCCCCC',
        'grid.linestyle': '--',
        'savefig.dpi': 500,
        'savefig.bbox': 'tight',
    })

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

    style = doc.styles['Normal']
    style.font.name = FONTS['simsun']
    style.font.size = Pt(SIZES['小四'])
    style.paragraph_format.line_spacing = 1.5
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), FONTS['simsun'])

    thesis_title = '基于深度学习的图像识别系统设计与实现'

    # ----------------------------------------------------------
    # 封面页（跳过）
    # ----------------------------------------------------------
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
    # 原创性声明（占位）
    # ----------------------------------------------------------
    add_declaration_placeholder(
        doc, '原创性声明',
        '请使用中南大学官方模板中的原创性声明页，填入信息后签名。'
    )

    # ----------------------------------------------------------
    # 使用授权书（占位）
    # ----------------------------------------------------------
    add_declaration_placeholder(
        doc, '使用授权书',
        '请使用中南大学官方模板中的版权使用授权书页，填入信息后签名。'
    )

    # ----------------------------------------------------------
    # 中文摘要（前言部分，罗马页码）
    # ----------------------------------------------------------
    add_page_header_footer(section, header_title=thesis_title, is_front_matter=True)
    add_abstract_cn(
        doc,
        abstract='本文设计并实现了一个基于深度学习的图像识别系统。系统采用卷积神经网络（CNN）作为核心算法，通过迁移学习技术在预训练模型基础上进行微调，实现了对多种图像类别的高精度识别。实验结果表明，本系统在测试集上的识别准确率达到了95.6%，较传统方法提升了12.3个百分点。',
        keywords='深度学习；图像识别；卷积神经网络；迁移学习'
    )

    add_abstract_en(
        doc,
        abstract='This paper designs and implements an image recognition system based on deep learning. The system adopts Convolutional Neural Network (CNN) as the core algorithm and fine-tunes on pre-trained models through transfer learning, achieving high-precision recognition of multiple image categories. Experimental results show that the system achieves 95.6% accuracy on the test set, improving 12.3 percentage points over traditional methods.',
        keywords='Deep Learning; Image Recognition; CNN; Transfer Learning',
        title_en='Design and Implementation of Image Recognition System Based on Deep Learning'
    )

    add_toc_placeholder(doc)

    # ----------------------------------------------------------
    # 正文部分：切换为阿拉伯页码
    # ----------------------------------------------------------
    add_section_break(doc, header_title=thesis_title, is_front_matter=False)

    # ----------------------------------------------------------
    # 第1章 绪论
    # ----------------------------------------------------------
    add_heading_styled(doc, '第1章 绪论', level=1)

    add_heading_styled(doc, '1.1 研究背景', level=2)
    add_body_text(doc, (
        '随着人工智能技术的快速发展，深度学习在计算机视觉领域取得了突破性进展。'
        '图像识别作为计算机视觉的核心任务之一，广泛应用于医疗诊断、自动驾驶、安防监控等领域。'
        '传统的图像识别方法依赖手工特征提取，存在特征表达能力有限、泛化性差等问题。'
    ))

    add_heading_styled(doc, '1.2 研究意义', level=2)
    add_body_text(doc, (
        '深度学习方法能够自动学习图像的层次化特征表示，有效解决了传统方法的局限性。'
        '本研究旨在设计一个高效、准确的图像识别系统，为相关应用提供技术支持。'
    ))

    add_heading_styled(doc, '1.3 国内外研究现状', level=2)
    add_body_text(doc, (
        '自 AlexNet 在 2012 年 ImageNet 竞赛中取得突破以来，深度学习在图像识别领域快速发展。'
        'VGGNet、ResNet、EfficientNet 等网络架构不断刷新识别精度记录。'
        '迁移学习技术的引入使得在小样本数据集上也能取得良好的识别效果。'
    ))

    # ----------------------------------------------------------
    # 第2章 相关技术
    # ----------------------------------------------------------
    add_heading_styled(doc, '第2章 相关技术', level=1)

    add_heading_styled(doc, '2.1 卷积神经网络', level=2)
    add_body_text(doc, (
        '卷积神经网络（CNN）是一种专门用于处理网格结构数据的深度神经网络。'
        '其核心组件包括卷积层、池化层和全连接层。卷积层通过卷积核提取局部特征，'
        '池化层降低特征维度，全连接层完成分类任务。'
    ))

    add_heading_styled(doc, '2.2 迁移学习', level=2)
    add_body_text(doc, (
        '迁移学习将在大规模数据集上预训练的模型参数迁移到目标任务，'
        '通过微调（Fine-tuning）策略在目标数据集上进一步训练，'
        '可以有效减少训练时间和数据需求。'
    ))

    # ----------------------------------------------------------
    # 第3章 系统设计
    # ----------------------------------------------------------
    add_heading_styled(doc, '第3章 系统设计', level=1)

    add_heading_styled(doc, '3.1 系统架构', level=2)
    add_body_text(doc, (
        '本系统采用分层架构设计，包括数据预处理模块、模型训练模块、模型推理模块和用户界面模块。'
        '数据预处理模块负责图像的归一化和数据增强；模型训练模块基于 PyTorch 框架实现；'
        '模型推理模块提供实时识别服务；用户界面模块提供友好的交互体验。'
    ))

    add_heading_styled(doc, '3.2 模型选择', level=2)
    add_body_text(doc, (
        '经过对比实验，选择 ResNet-50 作为基础网络架构。ResNet 引入残差连接解决了深层网络的梯度消失问题，'
        '在保持较高精度的同时具有合理的计算复杂度。'
    ))

    # 添加模型对比表格
    add_table_styled(doc, [
        ['模型', '参数量(M)', 'Top-1准确率(%)', '推理时间(ms)'],
        ['VGG-16', '138.4', '71.5', '8.2'],
        ['ResNet-50', '25.6', '76.1', '5.1'],
        ['EfficientNet-B0', '5.3', '77.1', '4.8'],
    ], caption='不同模型性能对比', table_num=1)

    # ----------------------------------------------------------
    # 第4章 实验结果与分析
    # ----------------------------------------------------------
    add_heading_styled(doc, '第4章 实验结果与分析', level=1)

    add_heading_styled(doc, '4.1 实验环境', level=2)
    add_body_text(doc, (
        '实验环境：操作系统 Windows 11，GPU NVIDIA RTX 3060 12GB，'
        '深度学习框架 PyTorch 2.0，Python 3.11。'
    ))

    add_heading_styled(doc, '4.2 训练过程', level=2)
    add_body_text(doc, '模型训练过程中的损失函数和准确率变化如下图所示：')

    # 训练曲线图
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 4))
    epochs = range(1, 51)
    np.random.seed(42)
    train_loss = 2.5 * np.exp(-0.08 * np.array(list(epochs))) + 0.1 + np.random.randn(50) * 0.02
    val_loss = 2.5 * np.exp(-0.07 * np.array(list(epochs))) + 0.15 + np.random.randn(50) * 0.03
    train_acc = 1 - 0.7 * np.exp(-0.1 * np.array(list(epochs))) + np.random.randn(50) * 0.01
    val_acc = 1 - 0.75 * np.exp(-0.09 * np.array(list(epochs))) + np.random.randn(50) * 0.015

    ax1.plot(epochs, train_loss, color=ACADEMIC_COLORS[0], label='训练损失')
    ax1.plot(epochs, val_loss, color=ACADEMIC_COLORS[1], label='验证损失')
    ax1.set_xlabel('Epoch')
    ax1.set_ylabel('损失值')
    ax1.set_title('训练与验证损失')
    ax1.legend()

    ax2.plot(epochs, train_acc, color=ACADEMIC_COLORS[0], label='训练准确率')
    ax2.plot(epochs, val_acc, color=ACADEMIC_COLORS[1], label='验证准确率')
    ax2.set_xlabel('Epoch')
    ax2.set_ylabel('准确率')
    ax2.set_title('训练与验证准确率')
    ax2.legend()

    add_figure(doc, fig, caption='模型训练过程曲线', fig_num=1)

    add_heading_styled(doc, '4.3 测试结果', level=2)
    add_body_text(doc, (
        '在测试集上，本系统的识别准确率达到了 95.6%，精确率为 94.8%，'
        '召回率为 96.2%，F1 分数为 95.5%。相比传统机器学习方法，'
        '各项指标均有显著提升。'
    ))

    # ----------------------------------------------------------
    # 第5章 结论
    # ----------------------------------------------------------
    add_heading_styled(doc, '第5章 结论', level=1)
    add_body_text(doc, (
        '本文设计并实现了一个基于深度学习的图像识别系统。通过采用 ResNet-50 网络架构和迁移学习技术，'
        '系统在测试集上达到了 95.6% 的识别准确率，验证了深度学习方法在图像识别任务上的有效性。'
    ))
    add_body_text(doc, (
        '未来工作将从以下方面进行改进：（1）探索更先进的网络架构，如 Vision Transformer；'
        '（2）引入数据增强策略进一步提升模型泛化能力；（3）优化模型推理速度以满足实时应用需求。'
    ))

    # ----------------------------------------------------------
    # 参考文献
    # ----------------------------------------------------------
    add_heading_styled(doc, '参考文献', level=1)
    refs = [
        '[1] He K, Zhang X, Ren S, et al. Deep residual learning for image recognition[C]//CVPR. 2016: 770-778.',
        '[2] Simonyan K, Zisserman A. Very deep convolutional networks for large-scale image recognition[J]. arXiv:1409.1556, 2014.',
        '[3] Tan M, Le Q V. EfficientNet: Rethinking model scaling for convolutional neural networks[C]//ICML. 2019: 6105-6114.',
        '[4] Deng J, Dong W, Socher R, et al. ImageNet: A large-scale hierarchical image database[C]//CVPR. 2009: 248-255.',
        '[5] 李航. 统计学习方法[M]. 北京: 清华大学出版社, 2012.',
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.5
        run = p.add_run(ref)
        run.font.name = FONTS['kaiti']
        run.font.size = Pt(SIZES['五号'])
        set_east_asian_font(run, FONTS['kaiti'])

    # ----------------------------------------------------------
    # 致谢
    # ----------------------------------------------------------
    add_heading_styled(doc, '致  谢', level=1)
    add_body_text(doc, (
        '感谢我的导师在论文选题、研究方法和论文撰写过程中给予的悉心指导。'
        '感谢实验室的同学们在实验过程中提供的帮助和支持。'
        '感谢中南大学提供的良好科研环境和学习资源。'
    ))

    # ----------------------------------------------------------
    # 保存
    # ----------------------------------------------------------
    output_path = '毕业论文_输出.docx'
    doc.save(output_path)
    print(f'毕业论文已生成: {output_path}')


if __name__ == '__main__':
    main()
