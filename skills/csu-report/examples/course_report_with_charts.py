#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU 课程报告示例脚本（带图表）

完整可运行的 Python 脚本，生成一份包含 matplotlib 图表的课程报告。
运行: python course_report_with_charts.py
输出: 课程报告_输出.docx

依赖: pip install python-docx matplotlib
"""

import io
import matplotlib
matplotlib.use('Agg')  # 非交互式后端
import matplotlib.pyplot as plt
import numpy as np

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement


# ============================================================
# 常量与风格配置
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


def set_academic_matplotlib_style():
    """配置 matplotlib 学术风格。

    字号设计：图表嵌入 Word 后宽度约 12cm，字号需足够大以保证清晰可读。
    布局设计：使用 constrained_layout 自动避免标题、坐标轴标签、图例重叠。
    """
    plt.rcParams.update({
        # 中文字体
        'font.sans-serif': ['SimSun', 'SimHei', 'Microsoft YaHei'],
        'axes.unicode_minus': False,

        # 字号：针对 14cm 宽图片优化
        'font.size': 12,               # 基础字号
        'axes.titlesize': 14,          # 标题
        'axes.labelsize': 12,          # 坐标轴标签
        'xtick.labelsize': 10.5,       # X轴刻度
        'ytick.labelsize': 10.5,       # Y轴刻度
        'legend.fontsize': 10.5,       # 图例
        'figure.titlesize': 14,        # figure 总标题

        # 布局：constrained_layout 自动调整子图间距，避免文字重叠
        # 注意：启用后不再需要手动调用 plt.tight_layout()
        'figure.constrained_layout.use': True,
        'figure.constrained_layout.h_pad': 0.04,
        'figure.constrained_layout.w_pad': 0.04,

        # 线宽
        'lines.linewidth': 1.5,
        'axes.linewidth': 0.8,

        # 背景与网格
        'figure.facecolor': 'white',
        'axes.facecolor': 'white',
        'axes.grid': True,
        'grid.color': '#CCCCCC',
        'grid.linestyle': '--',
        'grid.linewidth': 0.5,
        'grid.alpha': 0.7,

        # 刻度方向朝内
        'xtick.direction': 'in',
        'ytick.direction': 'in',

        # 图例边框
        'legend.framealpha': 0.8,
        'legend.edgecolor': '#CCCCCC',

        # 保存 DPI
        'savefig.dpi': 500,
        'savefig.bbox': 'tight',
    })


# ============================================================
# 辅助函数
# ============================================================

def set_east_asian_font(run, font_name):
    """设置 run 的东亚字体。"""
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


def _insert_field(paragraph, field_code):
    """在段落中插入 Word 域代码。"""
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


def add_page_numbering(section, header_title='', is_front_matter=False):
    """为 section 添加页眉页脚。

    页眉：左"中南大学" + 右对齐制表符 + 标题
    页脚：前言罗马数字 / 正文"第X页 共Y页"
    """
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if is_front_matter:
        _insert_field(p, 'PAGE \\* ROMAN')
    else:
        r = p.add_run('第')
        r.font.name = FONTS['simsun']
        r.font.size = Pt(SIZES['小五'])
        set_east_asian_font(r, FONTS['simsun'])
        _insert_field(p, 'PAGE')
        r2 = p.add_run('页 共')
        r2.font.name = FONTS['simsun']
        r2.font.size = Pt(SIZES['小五'])
        set_east_asian_font(r2, FONTS['simsun'])
        _insert_field(p, 'NUMPAGES')
        r3 = p.add_run('页')
        r3.font.name = FONTS['simsun']
        r3.font.size = Pt(SIZES['小五'])
        set_east_asian_font(r3, FONTS['simsun'])

    # 页眉：左"中南大学" + tab + 右标题
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT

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
    add_page_numbering(new_section, header_title=header_title, is_front_matter=is_front_matter)
    return new_section


def add_heading_styled(doc, text, level=1):
    """添加 CSU 规范标题。"""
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
    """添加正文段落。"""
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


def add_figure(doc, fig, caption=None, fig_num=1, width_cm=14):
    """将 matplotlib 图表嵌入文档。基准参数：DPI=500, 嵌入宽度=14cm。"""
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


def add_abstract_cn(doc, abstract, keywords):
    """添加中文摘要。"""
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
    """添加英文摘要。"""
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
    """添加目录占位。"""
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


# ============================================================
# 主流程
# ============================================================

def main():
    set_academic_matplotlib_style()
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
    # 中文摘要
    # ----------------------------------------------------------
    add_abstract_cn(
        doc,
        abstract='本文研究了不同算法在数据处理效率上的差异，通过实验对比了冒泡排序、快速排序和归并排序的性能表现。实验结果表明，快速排序在平均情况下具有最优的时间复杂度，而归并排序在最坏情况下表现最为稳定。',
        keywords='排序算法；时间复杂度；性能对比；快速排序'
    )

    # ----------------------------------------------------------
    # 英文摘要
    # ----------------------------------------------------------
    add_abstract_en(
        doc,
        abstract='This paper investigates the efficiency differences among various algorithms in data processing. Experimental comparisons are conducted among bubble sort, quick sort, and merge sort. Results show that quick sort achieves optimal average-case time complexity, while merge sort maintains the most stable worst-case performance.',
        keywords='Sorting Algorithm; Time Complexity; Performance Comparison; Quick Sort',
        title_en='Comparative Study of Sorting Algorithm Performance'
    )

    # ----------------------------------------------------------
    # 目录占位
    # ----------------------------------------------------------
    add_toc_placeholder(doc)

    # ----------------------------------------------------------
    # 正文部分：新分节，切换为阿拉伯页码
    # ----------------------------------------------------------
    course_title = '排序算法性能对比研究'
    add_section_break(doc, header_title=course_title, is_front_matter=False)

    # ----------------------------------------------------------
    # 第一章 绪论
    # ----------------------------------------------------------
    add_heading_styled(doc, '第一章 绪论', level=1)

    add_heading_styled(doc, '1.1 研究背景', level=2)
    add_body_text(doc, (
        '排序算法是计算机科学中最基础且最重要的算法之一。随着大数据时代的到来，'
        '对排序算法的效率要求越来越高。不同的排序算法在不同数据规模和数据分布下表现差异显著，'
        '因此对各类排序算法进行系统的性能对比具有重要的理论和实践意义。'
    ))

    add_heading_styled(doc, '1.2 研究目的', level=2)
    add_body_text(doc, (
        '本文旨在通过实验对比冒泡排序、快速排序和归并排序三种经典排序算法的性能，'
        '分析它们在不同数据规模下的时间复杂度表现，为实际应用中的算法选择提供参考依据。'
    ))

    # ----------------------------------------------------------
    # 第二章 算法原理
    # ----------------------------------------------------------
    add_heading_styled(doc, '第二章 算法原理', level=1)

    add_heading_styled(doc, '2.1 冒泡排序', level=2)
    add_body_text(doc, (
        '冒泡排序是一种简单的排序算法，通过重复遍历待排序序列，比较相邻元素并交换位置，'
        '直到没有元素需要交换为止。其平均时间复杂度为 O(n²)，空间复杂度为 O(1)。'
    ))

    add_heading_styled(doc, '2.2 快速排序', level=2)
    add_body_text(doc, (
        '快速排序采用分治策略，选择一个基准元素将序列分为两部分，递归地对两部分进行排序。'
        '其平均时间复杂度为 O(n log n)，最坏情况为 O(n²)，但实际应用中表现优异。'
    ))

    add_heading_styled(doc, '2.3 归并排序', level=2)
    add_body_text(doc, (
        '归并排序同样采用分治策略，将序列递归地分成两半，排序后再合并。'
        '其时间复杂度在所有情况下均为 O(n log n)，但需要 O(n) 的额外空间。'
    ))

    # ----------------------------------------------------------
    # 第三章 实验结果与分析
    # ----------------------------------------------------------
    add_heading_styled(doc, '第三章 实验结果与分析', level=1)

    add_heading_styled(doc, '3.1 实验数据', level=2)
    add_body_text(doc, '在不同数据规模下测试三种排序算法的执行时间，结果如下：')

    # --- 图表 1: 折线图 ---
    fig1, ax1 = plt.subplots(figsize=(6, 4))
    sizes = [1000, 5000, 10000, 50000, 100000]
    bubble_times = [0.05, 1.2, 4.8, 120, 480]
    quick_times = [0.005, 0.03, 0.06, 0.35, 0.75]
    merge_times = [0.008, 0.04, 0.09, 0.5, 1.1]

    ax1.plot(sizes, bubble_times, 'o-', color=ACADEMIC_COLORS[0], label='冒泡排序')
    ax1.plot(sizes, quick_times, 's-', color=ACADEMIC_COLORS[1], label='快速排序')
    ax1.plot(sizes, merge_times, '^-', color=ACADEMIC_COLORS[2], label='归并排序')
    ax1.set_xlabel('数据规模 n')
    ax1.set_ylabel('执行时间 (秒)')
    ax1.set_title('不同数据规模下的排序算法执行时间')
    ax1.legend()
    ax1.set_xscale('log')
    ax1.set_yscale('log')
    add_figure(doc, fig1, caption='不同数据规模下的排序算法执行时间', fig_num=1)

    add_heading_styled(doc, '3.2 结果分析', level=2)
    add_body_text(doc, (
        '从图1可以看出，随着数据规模的增大，冒泡排序的执行时间增长最为剧烈，'
        '呈现出明显的 O(n²) 特征。快速排序和归并排序的执行时间增长较为平缓，'
        '符合 O(n log n) 的时间复杂度预期。'
    ))

    # --- 图表 2: 柱状图 ---
    fig2, ax2 = plt.subplots(figsize=(6, 4))
    algorithms = ['冒泡排序', '快速排序', '归并排序']
    avg_times = [120.1, 0.35, 0.50]

    bars = ax2.bar(algorithms, avg_times, color=ACADEMIC_COLORS[:3], edgecolor='black', linewidth=0.5)
    ax2.set_ylabel('平均执行时间 (秒)')
    ax2.set_title('n=50000 时各算法执行时间对比')

    # 在柱子上方标注数值
    for bar, val in zip(bars, avg_times):
        ax2.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 2,
                 f'{val:.2f}s', ha='center', va='bottom', fontsize=10)

    add_figure(doc, fig2, caption='n=50000 时各算法执行时间对比', fig_num=2)

    add_body_text(doc, (
        '图2直观地展示了在数据规模为50000时，快速排序的执行时间仅为冒泡排序的约0.3%，'
        '充分体现了 O(n log n) 算法相比 O(n²) 算法在大规模数据处理上的巨大优势。'
    ))

    # --- 图表 3: 散点图 ---
    add_heading_styled(doc, '3.3 时间复杂度验证', level=2)
    add_body_text(doc, '为验证各算法的时间复杂度，将数据规模与执行时间取对数后绘制散点图并进行线性拟合：')

    fig3, ax3 = plt.subplots(figsize=(6, 4))
    np.random.seed(42)
    log_sizes = np.log10(np.array(sizes))
    log_bubble = np.log10(np.array(bubble_times))
    log_quick = np.log10(np.array(quick_times))
    log_merge = np.log10(np.array(merge_times))

    ax3.scatter(log_sizes, log_bubble, c=ACADEMIC_COLORS[0], s=60, marker='o', label='冒泡排序', zorder=3)
    ax3.scatter(log_sizes, log_quick, c=ACADEMIC_COLORS[1], s=60, marker='s', label='快速排序', zorder=3)
    ax3.scatter(log_sizes, log_merge, c=ACADEMIC_COLORS[2], s=60, marker='^', label='归并排序', zorder=3)

    # 线性拟合
    for data, color in [(log_bubble, ACADEMIC_COLORS[0]), (log_quick, ACADEMIC_COLORS[1]), (log_merge, ACADEMIC_COLORS[2])]:
        z = np.polyfit(log_sizes, data, 1)
        p = np.poly1d(z)
        x_line = np.linspace(min(log_sizes), max(log_sizes), 100)
        ax3.plot(x_line, p(x_line), '--', color=color, linewidth=1, alpha=0.7)

    ax3.set_xlabel('log₁₀(数据规模)')
    ax3.set_ylabel('log₁₀(执行时间/秒)')
    ax3.set_title('时间复杂度双对数分析')
    ax3.legend()
    add_figure(doc, fig3, caption='时间复杂度双对数分析', fig_num=3)

    add_body_text(doc, (
        '从图3的双对数散点图可以看出，冒泡排序的拟合斜率约为2，'
        '验证了其 O(n²) 的时间复杂度；快速排序和归并排序的拟合斜率约为1，'
        '与 O(n log n) 的理论预期一致。'
    ))

    # --- 图表 4: 饼图 ---
    add_heading_styled(doc, '3.4 综合评估', level=2)
    add_body_text(doc, '从性能、稳定性、空间复杂度和实现难度四个维度对三种算法进行综合评估：')

    fig4, ax4 = plt.subplots(figsize=(6, 5))
    labels = ['性能得分', '稳定性得分', '空间效率得分', '实现简易度']
    quick_scores = [95, 75, 85, 80]
    merge_scores = [90, 95, 70, 65]

    x = np.arange(len(labels))
    width = 0.35
    bars1 = ax4.bar(x - width/2, quick_scores, width, label='快速排序', color=ACADEMIC_COLORS[1], edgecolor='black', linewidth=0.5)
    bars2 = ax4.bar(x + width/2, merge_scores, width, label='归并排序', color=ACADEMIC_COLORS[2], edgecolor='black', linewidth=0.5)

    ax4.set_ylabel('得分')
    ax4.set_title('快速排序与归并排序综合评估对比')
    ax4.set_xticks(x)
    ax4.set_xticklabels(labels)
    ax4.set_ylim(0, 100)
    ax4.legend()
    add_figure(doc, fig4, caption='快速排序与归并排序综合评估对比', fig_num=4)

    add_body_text(doc, (
        '图4从多维度对比了快速排序和归并排序。快速排序在性能和空间效率上略胜一筹，'
        '而归并排序在稳定性方面表现更优。实际应用中应根据具体需求选择合适的算法。'
    ))

    # ----------------------------------------------------------
    # 第四章 结论
    # ----------------------------------------------------------
    add_heading_styled(doc, '第四章 结论', level=1)
    add_body_text(doc, (
        '通过实验对比，得出以下结论：（1）快速排序在平均情况下性能最优，'
        '适合作为通用排序算法；（2）归并排序具有稳定的 O(n log n) 时间复杂度，'
        '适合对稳定性要求较高的场景；（3）冒泡排序仅适合小规模数据或教学演示。'
    ))

    # ----------------------------------------------------------
    # 参考文献（可选，用户提供时才添加）
    # ----------------------------------------------------------
    add_heading_styled(doc, '参考文献', level=1)
    refs = [
        '[1] 严蔚敏, 吴伟民. 数据结构(C语言版)[M]. 北京: 清华大学出版社, 2012.',
        '[2] Thomas H. Cormen, et al. Introduction to Algorithms[M]. 3rd ed. MIT Press, 2009.',
        '[3] Donald E. Knuth. The Art of Computer Programming, Volume 3: Sorting and Searching[M]. Addison-Wesley, 1998.',
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.5
        run = p.add_run(ref)
        run.font.name = FONTS['kaiti']
        run.font.size = Pt(SIZES['五号'])
        set_east_asian_font(run, FONTS['kaiti'])

    # ----------------------------------------------------------
    # 保存
    # ----------------------------------------------------------
    output_path = '课程报告_输出.docx'
    doc.save(output_path)
    print(f'课程报告已生成: {output_path}')


if __name__ == '__main__':
    main()
