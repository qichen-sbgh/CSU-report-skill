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
    """配置 matplotlib 学术风格。"""
    plt.rcParams.update({
        'font.sans-serif': ['SimSun', 'SimHei', 'Microsoft YaHei'],
        'axes.unicode_minus': False,
        'font.size': 10.5,
        'axes.titlesize': 12,
        'axes.labelsize': 10.5,
        'xtick.labelsize': 9,
        'ytick.labelsize': 9,
        'lines.linewidth': 1.5,
        'axes.linewidth': 0.8,
        'figure.facecolor': 'white',
        'axes.facecolor': 'white',
        'axes.grid': True,
        'grid.color': '#CCCCCC',
        'grid.linestyle': '--',
        'grid.linewidth': 0.5,
        'grid.alpha': 0.7,
        'xtick.direction': 'in',
        'ytick.direction': 'in',
        'savefig.dpi': 300,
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
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(12)
        p.paragraph_format.first_line_indent = Pt(0)
    elif level in (2, 3):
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


def add_figure(doc, fig, caption=None, fig_num=1, width_cm=12):
    """将 matplotlib 图表嵌入文档。"""
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=300, bbox_inches='tight')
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
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(12)
    run_title = p_title.add_run('摘  要')
    run_title.font.name = FONTS['simhei']
    run_title.font.size = Pt(SIZES['三号'])
    run_title.bold = True
    set_east_asian_font(run_title, FONTS['simhei'])

    add_body_text(doc, abstract)

    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_before = Pt(12)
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
        p_title.paragraph_format.space_before = Pt(12)
        p_title.paragraph_format.space_after = Pt(12)
        run_title = p_title.add_run(title_en)
        run_title.font.name = FONTS['times']
        run_title.font.size = Pt(SIZES['小三'])
        run_title.bold = True

    p_abs = doc.add_paragraph()
    p_abs.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abs.paragraph_format.space_before = Pt(12)
    p_abs.paragraph_format.space_after = Pt(12)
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
    p_title.paragraph_format.space_before = Pt(12)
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
                 f'{val:.2f}s', ha='center', va='bottom', fontsize=9)

    add_figure(doc, fig2, caption='n=50000 时各算法执行时间对比', fig_num=2)

    add_body_text(doc, (
        '图2直观地展示了在数据规模为50000时，快速排序的执行时间仅为冒泡排序的约0.3%，'
        '充分体现了 O(n log n) 算法相比 O(n²) 算法在大规模数据处理上的巨大优势。'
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
