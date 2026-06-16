#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU 报告脚本模板

本模板包含所有排版辅助函数和格式常量。
生成脚本时，复制本模板，然后只修改 main() 函数中的内容。

使用方式：
1. cp templates/script_template.py /tmp/csu_report_xxx.py
2. 只修改 main() 函数（取消注释、填充内容）
3. python /tmp/csu_report_xxx.py

重要：不要修改或重写辅助函数，它们已严格遵循 CSU 格式规范。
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
# 字体/字号常量
# ============================================================

SIZES = {
    '三号': 16, '小三': 15, '四号': 14, '小四': 12,
    '五号': 10.5, '小五': 9,
}

FONTS = {
    'simhei': 'SimHei',           # 黑体
    'simsun': 'SimSun',           # 宋体
    'kaiti': 'KaiTi_GB2312',     # 楷体_GB2312
    'times': 'Times New Roman',   # Times New Roman
}

# 学术配色方案
ACADEMIC_COLORS = ['#2E5E8E', '#E8594F', '#4DAF4A', '#984EA3', '#FF7F00']


# ============================================================
# 辅助函数（已遵循 CSU 规范，不要修改）
# ============================================================

def set_east_asian_font(run, font_name):
    """设置 run 的东亚字体（中文）。

    python-docx 不直接支持东亚字体，需通过 XML 操作设置 w:rFonts 的 w:eastAsia 属性。
    """
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


def set_run_font(run, cn_font='SimSun', en_font='Times New Roman', size=12, bold=False):
    """统一设置 run 的字体、字号、加粗。"""
    run.font.name = en_font
    run.font.size = Pt(size)
    run.bold = bold
    set_east_asian_font(run, cn_font)


def add_heading_styled(doc, text, level=1):
    """添加带 CSU 规范样式的标题。

    Level 1: 三号黑体居中，前后各空一行
    Level 2: 小四号黑体，首行缩进两个汉字
    Level 3: 小四号楷体，首行缩进两个汉字
    """
    # 一级标题前分页
    if level == 1 and len(doc.paragraphs) > 0:
        prev = doc.paragraphs[-1]
        has_break = any(
            child.tag.endswith('}br') and child.get(qn('w:type')) == 'page'
            for run in prev.runs for child in run._element
        )
        if not has_break:
            doc.add_page_break()

    p = doc.add_heading(text, level=level)

    # 字体样式
    for run in p.runs:
        if level == 1:
            set_run_font(run, cn_font=FONTS['simhei'], size=SIZES['三号'], bold=True)
        elif level == 2:
            set_run_font(run, cn_font=FONTS['simhei'], size=SIZES['小四'], bold=True)
        elif level == 3:
            set_run_font(run, cn_font=FONTS['kaiti'], size=SIZES['小四'])
        run.font.color.rgb = RGBColor(0, 0, 0)

    # 段落格式
    if level == 1:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(12)
        p.paragraph_format.first_line_indent = Pt(0)
    elif level in (2, 3):
        p.paragraph_format.first_line_indent = Pt(24)

    return p


def add_body_text(doc, text):
    """添加正文段落。小四号宋体，首行缩进两个汉字，1.5倍行距。

    每个非空行作为一个独立段落。
    """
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
        set_run_font(run, cn_font=FONTS['simsun'], size=SIZES['小四'])


def add_figure(doc, fig, caption=None, fig_num=1, width_cm=12):
    """将 matplotlib Figure 嵌入 Word 文档。

    Args:
        doc: Document 对象
        fig: matplotlib Figure 对象
        caption: 图题文本（不含"图X"前缀）
        fig_num: 图序号
        width_cm: 图片宽度(cm)，默认12cm
    """
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=300, bbox_inches='tight')
    buf.seek(0)

    # 插入图片
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_img = p_img.add_run()
    run_img.add_picture(buf, width=Cm(width_cm))

    # 图题（图片下方，黑体五号居中）
    if caption:
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_cap = p_cap.add_run(f'图{fig_num}  {caption}')
        set_run_font(run_cap, cn_font=FONTS['simhei'], size=SIZES['五号'])

    doc.add_paragraph()
    plt.close(fig)


def add_table_styled(doc, data, caption=None, table_num=1):
    """添加学术风格表格。

    Args:
        doc: Document 对象
        data: 二维列表，第一行为表头
        caption: 表题文本（不含"表X"前缀）
        table_num: 表序号
    Returns:
        table 对象
    """
    # 表题（表格上方，黑体五号居中）
    if caption:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f'表{table_num}  {caption}')
        set_run_font(run, cn_font=FONTS['simhei'], size=SIZES['五号'])

    rows = len(data)
    cols = len(data[0]) if data else 0
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'

    for i, row_data in enumerate(data):
        for j, cell_text in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(str(cell_text))

            if i == 0:
                # 表头：黑体加粗 + 浅灰底色
                set_run_font(run, cn_font=FONTS['simhei'], size=SIZES['五号'], bold=True)
                tc = cell._tc
                tcPr = tc.get_or_add_tcPr()
                shd = OxmlElement('w:shd')
                shd.set(qn('w:fill'), 'D9E2F3')
                shd.set(qn('w:val'), 'clear')
                tcPr.append(shd)
            else:
                set_run_font(run, cn_font=FONTS['simsun'], size=SIZES['五号'])

    doc.add_paragraph()
    return table


def add_abstract_cn(doc, abstract, keywords):
    """添加中文摘要。"""
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(12)
    run_title = p_title.add_run('摘  要')
    set_run_font(run_title, cn_font=FONTS['simhei'], size=SIZES['三号'], bold=True)

    add_body_text(doc, abstract)

    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_before = Pt(12)
    r1 = p_kw.add_run('关键词：')
    set_run_font(r1, cn_font=FONTS['simsun'], size=SIZES['小四'], bold=True)
    r2 = p_kw.add_run(keywords)
    set_run_font(r2, cn_font=FONTS['simsun'], size=SIZES['小四'])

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
    """添加目录占位（红色提示文字）。"""
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(12)
    run_title = p_title.add_run('目  录')
    set_run_font(run_title, cn_font=FONTS['simhei'], size=SIZES['三号'], bold=True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    run = p.add_run('（请在 Word 中插入目录：引用 → 目录 → 自动目录）')
    set_run_font(run, cn_font=FONTS['simsun'], size=SIZES['小四'])
    run.font.color.rgb = RGBColor(255, 0, 0)

    doc.add_page_break()


def add_page_numbering(section, header_title='', is_front_matter=False):
    """为 section 添加页眉页脚。

    Args:
        section: docx Section 对象
        header_title: 页眉右侧文字（如论文标题）
        is_front_matter: True 用罗马数字页码，False 用"第X页 共Y页"
    """
    # --- 页脚 ---
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if is_front_matter:
        _insert_field(p, 'PAGE \\* ROMAN')
    else:
        r = p.add_run('第')
        set_run_font(r, size=SIZES['小五'])
        _insert_field(p, 'PAGE')
        r2 = p.add_run('页 共')
        set_run_font(r2, size=SIZES['小五'])
        _insert_field(p, 'NUMPAGES')
        r3 = p.add_run('页')
        set_run_font(r3, size=SIZES['小五'])

    # --- 页眉 ---
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run(header_title)
    hr.font.name = FONTS['simhei']
    hr.font.size = Pt(SIZES['小五'])
    set_east_asian_font(hr, FONTS['simhei'])


def _insert_field(paragraph, field_code):
    """在段落中插入 Word 域代码（如 PAGE、NUMPAGES）。"""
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


# ============================================================
# matplotlib 学术风格配置
# ============================================================

def set_academic_matplotlib_style():
    """配置 matplotlib 学术风格（中文支持、字号、网格等）。"""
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
# 主流程骨架（只修改这个函数的内容）
# ============================================================

def main():
    """主流程。取消注释并填充具体内容。"""
    set_academic_matplotlib_style()
    doc = Document()

    # ----------------------------------------------------------
    # 1. 页面设置（固定值，不要修改）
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
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), FONTS['simsun'])

    # ----------------------------------------------------------
    # 2. 封面页（跳过，用户手动处理）
    # ----------------------------------------------------------
    # 封面页请从官方模板复制，此处不生成。
    # 如需占位提示，取消下面的注释：
    # p = doc.add_paragraph()
    # p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # p.paragraph_format.space_before = Pt(120)
    # run = p.add_run('【封面页请从官方模板复制】')
    # run.font.color.rgb = RGBColor(255, 0, 0)
    # doc.add_page_break()

    # ----------------------------------------------------------
    # 3. 摘要（如有）
    # ----------------------------------------------------------
    # add_abstract_cn(doc, '摘要内容...', '关键词1；关键词2')
    # add_abstract_en(doc, 'Abstract...', 'Keyword1; Keyword2')
    # add_toc_placeholder(doc)

    # ----------------------------------------------------------
    # 4. 正文章节（按需添加）
    # ----------------------------------------------------------
    # add_heading_styled(doc, '第一章 标题', level=1)
    # add_body_text(doc, '正文内容...')

    # add_heading_styled(doc, '1.1 二级标题', level=2)
    # add_body_text(doc, '正文内容...')

    # add_heading_styled(doc, '1.1.1 三级标题', level=3)
    # add_body_text(doc, '正文内容...')

    # ----------------------------------------------------------
    # 5. 表格（如有）
    # ----------------------------------------------------------
    # add_table_styled(doc, [
    #     ['列1', '列2', '列3'],
    #     ['数据1', '数据2', '数据3'],
    # ], caption='表格标题', table_num=1)

    # ----------------------------------------------------------
    # 6. 图表（如有）
    # ----------------------------------------------------------
    # fig, ax = plt.subplots(figsize=(6, 4))
    # ax.plot([1, 2, 3], [4, 5, 6])
    # ax.set_xlabel('X')
    # ax.set_ylabel('Y')
    # ax.set_title('标题')
    # add_figure(doc, fig, caption='图表标题', fig_num=1)

    # ----------------------------------------------------------
    # 7. 参考文献（可选，用户要求时才添加）
    # ----------------------------------------------------------
    # add_heading_styled(doc, '参考文献', level=1)
    # refs = [
    #     '[1] 作者. 题名[J]. 刊名, 年, 卷(期): 起止页码.',
    #     '[2] 作者. 书名[M]. 出版地: 出版者, 年.',
    # ]
    # for ref in refs:
    #     p = doc.add_paragraph()
    #     p.paragraph_format.line_spacing = 1.5
    #     run = p.add_run(ref)
    #     set_run_font(run, cn_font=FONTS['kaiti'], size=SIZES['五号'])

    # ----------------------------------------------------------
    # 8. 致谢（可选，用户要求时才添加）
    # ----------------------------------------------------------
    # add_heading_styled(doc, '致  谢', level=1)
    # add_body_text(doc, '致谢内容...')

    # ----------------------------------------------------------
    # 9. 保存
    # ----------------------------------------------------------
    output_path = 'output.docx'  # ← LLM 修改为合适的文件名
    doc.save(output_path)
    print(f'文档已生成: {output_path}')


if __name__ == '__main__':
    main()
