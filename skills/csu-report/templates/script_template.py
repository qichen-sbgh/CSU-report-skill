#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU 报告脚本模板

本模板包含所有排版辅助函数和格式常量。
生成脚本时，复制本模板，然后只修改 main() 函数中的内容。

使用方式：
1. 复制本模板到你的工作目录
2. 只修改 main() 函数（取消注释、填充内容）
3. python <skill_dir>/scripts/run_report.py csu_report_xxx.py

重要：不要修改或重写辅助函数，它们已严格遵循 CSU 格式规范。
"""

import io
import os
import re
from copy import deepcopy
from pathlib import Path

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import numpy as np

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement

from pygments import lex
from pygments.lexers import get_lexer_by_name, guess_lexer, TextLexer
from pygments.token import Token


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
    'mono': 'Courier New',        # 等宽字体（代码块用）
}

# 学术配色方案
ACADEMIC_COLORS = ['#2E5E8E', '#E8594F', '#4DAF4A', '#984EA3', '#FF7F00']

_COVER_FILENAME = '附件7：中南大学毕业论文（设计）材料册封面.docx'
_COVER_LABELS = ('题目', '学生', '学号', '专业班级', '指导教师', '学院')
_COVER_TITLE_BOOKMARK = 'CSUReportCoverTitle'


class CoverLayoutError(ValueError):
    """文档首页不含可识别的附件 7 封面表格。"""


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


def _fill_cover_title(doc, table, value):
    title = ' '.join(str(value).split()) if value is not None else ''
    paragraphs_by_element = {paragraph._p: paragraph for paragraph in doc.paragraphs}
    cover_elements = set(table._tbl.itersiblings(preceding=True))
    paragraphs = [paragraph for element, paragraph in paragraphs_by_element.items() if element in cover_elements]
    heading = next((
        paragraph for paragraph in paragraphs
        if paragraph._p.xpath(f'./w:bookmarkStart[@w:name="{_COVER_TITLE_BOOKMARK}"]')
    ), None)
    if heading is None:
        placeholders = [paragraph for paragraph in paragraphs if paragraph.text.strip() == '报告']
        if len(placeholders) != 1 or not title:
            return
        heading = placeholders[0]
        bookmark_ids = [int(node.get(qn('w:id'))) for node in doc.element.xpath('//w:bookmarkStart')]
        bookmark_id = str(max(bookmark_ids, default=-1) + 1)
        start = OxmlElement('w:bookmarkStart')
        start.set(qn('w:id'), bookmark_id)
        start.set(qn('w:name'), _COVER_TITLE_BOOKMARK)
        heading.runs[0]._r.addprevious(start)
        end = OxmlElement('w:bookmarkEnd')
        end.set(qn('w:id'), bookmark_id)
        heading._p.append(end)

    runs = heading.runs
    run = runs[0] if runs else heading.add_run()
    for extra in runs[1:]:
        extra.text = ''
    run.text = title or '报告'
    set_run_font(run, cn_font=FONTS['simhei'], size=28 if title else 36, bold=bool(title))
    heading.paragraph_format.line_spacing = Pt(36 if title else 40)
    heading.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    heading.paragraph_format.keep_together = True

    for spacer in paragraphs[paragraphs.index(heading) + 1:]:
        if spacer.text.strip() or spacer._p.xpath('./w:pPr/w:sectPr | .//w:drawing | .//w:pict | .//w:fldChar'):
            continue
        spacer.paragraph_format.line_spacing = Pt(8) if title else Pt(40 if spacer.text else 20)
        spacer.paragraph_format.line_spacing_rule = (
            WD_LINE_SPACING.EXACTLY if title or spacer.text else WD_LINE_SPACING.AT_LEAST
        )

    for element in table._tbl.itersiblings():
        spacer = paragraphs_by_element.get(element)
        if spacer is None or spacer.text or element.xpath('./w:pPr/w:sectPr | ./w:r/*[not(self::w:rPr)]'):
            break
        layout = spacer.paragraph_format
        if layout.line_spacing_rule != WD_LINE_SPACING.EXACTLY or layout.line_spacing not in (Pt(2), Pt(20), Pt(26)):
            break
        layout.line_spacing = Pt(2 if title else 26 if spacer.alignment == WD_ALIGN_PARAGRAPH.CENTER else 20)


def fill_cover_fields(doc, fields):
    """更新附件 7 封面的指定字段，保留未提供的字段和正文。"""
    unknown = fields.keys() - set(_COVER_LABELS)
    if unknown:
        raise ValueError(f'无法识别的封面字段: {", ".join(sorted(unknown))}')

    if not doc.tables:
        raise CoverLayoutError('未找到附件7封面的信息表。')
    table = doc.tables[0]
    rows = table.rows
    labels = tuple(''.join(row.cells[0].text.split()) for row in rows if len(row.cells) == 2)
    if len(rows) != len(_COVER_LABELS) or labels != _COVER_LABELS:
        raise CoverLayoutError('附件7封面模板的信息表格式不匹配。')

    for label, row in zip(labels, rows):
        if label not in fields:
            continue
        cell = row.cells[1]
        for paragraph in cell.paragraphs:
            for run in paragraph.runs:
                run.text = ''
        value = fields[label]
        if value is None or value == '':
            continue
        paragraph = cell.paragraphs[0]
        if paragraph.runs:
            paragraph.runs[0].text = str(value)
        else:
            run = paragraph.add_run(str(value))
            for props in paragraph._p.xpath('./w:pPr/w:rPr'):
                run._r.insert(0, deepcopy(props))
    if '题目' in fields:
        _fill_cover_title(doc, table, fields['题目'])


def create_cover_document(fields, *, template_path=None):
    """生成单页材料册样式封面。fields 用封面栏名作键，未提供的值留空。"""
    if template_path is None:
        repo_root = Path(os.environ.get('CSU_REPORT_ROOT') or
                         (Path(__file__).resolve().parent / '../../..').resolve())
        template_path = repo_root / 'resource' / _COVER_FILENAME
    if not Path(template_path).is_file():
        raise FileNotFoundError(f'找不到封面模板: {template_path}。请使用 run_report.py 或指定 template_path。')

    doc = Document(str(template_path))
    if len(doc.sections) != 1 or len(doc.tables) != 1:
        raise CoverLayoutError('封面应使用仓库中的附件7：单页、一个信息表。')
    fill_cover_fields(doc, {**dict.fromkeys(_COVER_LABELS), **fields})
    _embed_cover_banner(doc)
    doc.core_properties._element.clear()
    for rel_id, rel in list(doc.part.package.rels.items()):
        if rel.reltype in (RT.EXTENDED_PROPERTIES, RT.CUSTOM_PROPERTIES):
            del doc.part.package.rels[rel_id]
    for rel_id, rel in list(doc.part.rels.items()):
        if rel.reltype == RT.CUSTOM_XML:
            doc.part.drop_rel(rel_id)
    return doc


def _embed_cover_banner(doc):
    """把附件7的校名横幅转为内嵌图，并移除纸张范围外的重复校徽。"""
    if len(doc.inline_shapes) == 1 and not doc.element.xpath('.//w:pict'):
        return
    pictures = [
        (run, picture)
        for paragraph in doc.paragraphs
        for run in paragraph.runs
        for picture in run._r.findall(qn('w:pict'))
    ]
    if len(pictures) != 2:
        raise ValueError('附件7封面模板的校徽或校名横幅缺失。')
    banner_run, banner = pictures[-1]
    image_tag = '{urn:schemas-microsoft-com:vml}imagedata'
    image = banner.find(f'.//{image_tag}')
    if image is None or image.get(qn('r:id')) not in doc.part.related_parts:
        raise ValueError('附件7校名横幅没有可用的内嵌图片。')
    banner_blob = doc.part.related_parts[image.get(qn('r:id'))].blob
    old_image_ids = {
        image.get(qn('r:id'))
        for _, picture in pictures
        for image in picture.iter(image_tag)
    }
    for run, picture in pictures:
        run._r.remove(picture)
    for rel_id in old_image_ids.intersection(doc.part.rels):
        doc.part.drop_rel(rel_id)

    shape = banner_run.add_picture(io.BytesIO(banner_blob), width=Pt(316.15), height=Pt(83.25))
    shape._inline.docPr.set('descr', '中南大学校徽及中英文校名')


def create_report_document(cover_fields=None, *, template_path=None):
    """初始化正文；传入封面字段时，先生成封面并建立独立的正文分节。"""
    if cover_fields is not None:
        doc = create_cover_document(cover_fields, template_path=template_path)
        doc.add_section()
        for level in range(1, 10):
            name = f'Heading {level}'
            if name not in doc.styles:
                style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH, builtin=True)
                style.base_style = doc.styles['Normal']
                style.paragraph_format.keep_with_next = True
                style.paragraph_format.keep_together = True
                outline = OxmlElement('w:outlineLvl')
                outline.set(qn('w:val'), str(level - 1))
                style.element.get_or_add_pPr().append(outline)
        return doc

    doc = Document()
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
    style.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), FONTS['simsun'])
    return doc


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
        if not has_break and not prev._p.xpath('./w:pPr/w:sectPr'):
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


# 列表项正则：匹配各类序号和项目符号
_LIST_PATTERNS = [
    # 中文数字：一、二、三… / 一. / 一、
    re.compile(r'^[\s　]*(一|二|三|四|五|六|七|八|九|十)[、.．]'),
    # 带括号中文数字：（一）（二）…
    re.compile(r'^[\s　]*[（\(](一|二|三|四|五|六|七|八|九|十)[）\)]'),
    # 阿拉伯数字：1. / 1、/ 1）/ (1)
    re.compile(r'^[\s　]*[\(（]?\d+[.、）\)]'),
    # 罗马数字：I. / II. / i. / ii.
    re.compile(r'^[\s　]*(I{1,3}|IV|V|VI{0,3}|IX|X|i{1,3}|iv|v|vi{0,3}|ix|x)[.、]'),
    # 圆圈数字：① ② ③…
    re.compile(r'^[\s　]*[①②③④⑤⑥⑦⑧⑨⑩]'),
    # 项目符号：- / • / ·
    re.compile(r'^[\s　]*[-•·]'),
]


def _detect_list_level(line):
    """检测列表行的缩进层级和内容。

    Returns:
        (level, content): level 0=正文, 1=一级列表, 2=二级列表, 3=三级列表
    """
    # 计算缩进（前导空格/制表符）
    stripped = line.lstrip(' \t　')
    indent_chars = len(line) - len(stripped)

    # 检测是否为列表项
    is_list = any(pat.match(line) for pat in _LIST_PATTERNS)

    if not is_list:
        return 0, line.strip()

    # 根据缩进判断层级
    if indent_chars >= 4:
        level = 3
    elif indent_chars >= 2:
        level = 2
    else:
        level = 1

    return level, stripped


def add_body_text(doc, text):
    """添加正文段落。小四号宋体，首行缩进两个汉字，1.5倍行距。

    自动检测列表项并设置相应格式：
    - 列表项无首行缩进，使用悬挂缩进
    - 支持中文序号、阿拉伯数字、圆圈数字、罗马数字、项目符号等
    - 根据前导空格判断多级缩进
    """
    if not text:
        return
    for line in text.strip().split('\n'):
        line_stripped = line.strip()
        if not line_stripped:
            continue

        level, content = _detect_list_level(line)

        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.5

        if level == 0:
            # 普通正文段落：首行缩进两个汉字
            p.paragraph_format.first_line_indent = Pt(24)
        else:
            # 列表项：无首行缩进，根据层级设置左缩进
            p.paragraph_format.first_line_indent = Pt(0)
            if level == 1:
                p.paragraph_format.left_indent = Pt(0)
            elif level == 2:
                p.paragraph_format.left_indent = Pt(24)   # 2字符
            elif level == 3:
                p.paragraph_format.left_indent = Pt(48)   # 4字符

        run = p.add_run(content)
        set_run_font(run, cn_font=FONTS['simsun'], size=SIZES['小四'])


# ============================================================
# 代码块相关常量和函数
# ============================================================

# 语法高亮配色（适合白底）
CODE_COLORS = {
    Token.Keyword:          RGBColor(0x00, 0x00, 0xFF),  # 蓝色
    Token.Keyword.Constant: RGBColor(0x00, 0x00, 0xFF),  # 蓝色
    Token.Keyword.Namespace:RGBColor(0x00, 0x00, 0xFF),  # 蓝色
    Token.Name.Builtin:     RGBColor(0x00, 0x80, 0xB0),  # 青蓝
    Token.Name.Function:    RGBColor(0x7A, 0x3E, 0x00),  # 深棕（函数名）
    Token.Name.Class:       RGBColor(0x7A, 0x3E, 0x00),  # 深棕（类名）
    Token.Name.Decorator:   RGBColor(0xBB, 0x00, 0x66),  # 紫红
    Token.Literal.String:   RGBColor(0x00, 0x80, 0x00),  # 绿色
    Token.Comment:          RGBColor(0x80, 0x80, 0x80),  # 灰色
    Token.Literal.Number:   RGBColor(0xFF, 0x66, 0x00),  # 橙色
    Token.Operator:         RGBColor(0x00, 0x00, 0x00),  # 黑色
    Token.Punctuation:      RGBColor(0x00, 0x00, 0x00),  # 黑色
    Token.Name.Variable:    RGBColor(0x00, 0x00, 0x00),  # 黑色
    Token.Name:             RGBColor(0x00, 0x00, 0x00),  # 黑色（默认标识符）
}
DEFAULT_CODE_COLOR = RGBColor(0x00, 0x00, 0x00)


def _set_paragraph_shading(paragraph, color):
    """设置段落背景色。color 如 'F5F5F5'。"""
    pPr = paragraph._element.get_or_add_pPr()
    existing = pPr.find(qn('w:shd'))
    if existing is not None:
        pPr.remove(existing)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color)
    shd.set(qn('w:val'), 'clear')
    pPr.append(shd)


def _set_paragraph_border(paragraph, top=False, bottom=False, left=False, right=False,
                          color='CCCCCC', sz='4'):
    """设置段落边框。sz 单位为 1/8 pt，4 = 0.5pt。"""
    pPr = paragraph._element.get_or_add_pPr()
    existing = pPr.find(qn('w:pBdr'))
    if existing is not None:
        pPr.remove(existing)
    pBdr = OxmlElement('w:pBdr')
    border_attrs = {'sz': sz, 'val': 'single', 'color': color, 'space': '1'}
    for edge_name, enabled in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if not enabled:
            continue
        element = OxmlElement(f'w:{edge_name}')
        for key, val in border_attrs.items():
            element.set(qn(f'w:{key}'), val)
        pBdr.append(element)
    pPr.append(pBdr)


def _get_token_color(token_type):
    """根据 Pygments token 类型返回 RGBColor。"""
    # 向上查找父类型匹配
    t = token_type
    while t is not Token:
        if t in CODE_COLORS:
            return CODE_COLORS[t]
        t = t.parent
    return DEFAULT_CODE_COLOR


def add_code_block(doc, code, language=None, show_line_numbers=True):
    """添加带语法高亮的代码块。

    Args:
        doc: Document 对象
        code: 代码文本（字符串）
        language: 编程语言名称（如 'python', 'c', 'java', 'javascript'）。
                  为 None 时自动检测（可能不准确）。
        show_line_numbers: 是否显示行号，默认 True
    """
    if not code:
        return

    code = code.rstrip('\n')

    # 选择 Lexer
    if language:
        try:
            lexer = get_lexer_by_name(language)
        except Exception:
            lexer = TextLexer()
    else:
        try:
            lexer = guess_lexer(code)
        except Exception:
            lexer = TextLexer()

    # 语言标签（右上角小字）
    lang_name = lexer.name
    p_label = doc.add_paragraph()
    p_label.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_label.paragraph_format.space_after = Pt(0)
    p_label.paragraph_format.space_before = Pt(6)
    p_label.paragraph_format.line_spacing = 1.0
    run_label = p_label.add_run(lang_name)
    set_run_font(run_label, cn_font=FONTS['simsun'], en_font=FONTS['times'], size=SIZES['小五'])
    run_label.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

    # 用 Pygments 分词
    tokens = list(lex(code, lexer))

    # 按行组织 token
    lines_tokens = []  # [[(text, color), ...], ...]
    current_line = []
    for tok_type, tok_text in tokens:
        color = _get_token_color(tok_type)
        # 按换行符拆分
        parts = tok_text.split('\n')
        for i, part in enumerate(parts):
            if i > 0:
                lines_tokens.append(current_line)
                current_line = []
            if part:
                current_line.append((part, color))
    lines_tokens.append(current_line)  # 最后一行

    total_lines = len(lines_tokens)
    line_num_width = len(str(total_lines))

    # 生成代码行段落
    for line_idx, line_tokens in enumerate(lines_tokens):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.left_indent = Pt(12)
        p.paragraph_format.right_indent = Pt(12)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

        # 段落背景色
        _set_paragraph_shading(p, 'F5F5F5')

        # 段落边框：第一行上边框，最后一行下边框
        is_first = (line_idx == 0)
        is_last = (line_idx == total_lines - 1)
        _set_paragraph_border(p, top=is_first, bottom=is_last, left=True, right=True,
                              color='CCCCCC', sz='4')

        # 行号
        if show_line_numbers:
            line_num = str(line_idx + 1).rjust(line_num_width)
            run_num = p.add_run(line_num + '  ')
            run_num.font.name = FONTS['mono']
            run_num.font.size = Pt(SIZES['五号'])
            run_num.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)

        # 代码内容（带颜色）
        for text, color in line_tokens:
            run = p.add_run(text)
            run.font.name = FONTS['mono']
            run.font.size = Pt(SIZES['五号'])
            run.font.color.rgb = color
            set_east_asian_font(run, FONTS['simsun'])

        # 空行也要有内容，否则段落不显示背景
        if not line_tokens:
            run = p.add_run(' ')
            run.font.name = FONTS['mono']
            run.font.size = Pt(SIZES['五号'])

    # 代码块后空行
    doc.add_paragraph()


def add_figure(doc, fig, caption=None, fig_num=1, width_cm=14):
    """将 matplotlib Figure 嵌入 Word 文档。

    基准参数（经过实测调优）：DPI=500, figsize=(6,4), 嵌入宽度=14cm。
    大多数图表直接使用默认值即可；特殊场景（如多子图、雷达图）可微调 figsize，但 DPI 和 width_cm 一般不需要改。

    Args:
        doc: Document 对象
        fig: matplotlib Figure 对象
        caption: 图题文本（不含"图X"前缀）
        fig_num: 图序号
        width_cm: 图片宽度(cm)，默认14cm
    """
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=500, bbox_inches='tight')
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


def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    """设置单元格边框。每个参数为 dict: {'sz', 'val', 'color', 'space'}"""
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
    """设置单元格底色。color 如 'D9E2F3'。"""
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
        doc: Document 对象
        data: 二维列表，第一行为表头
        caption: 表题文本（不含"表X"前缀）
        table_num: 表序号
        style: 表格样式 — 'academic'(学术表格), 'three-line'(三线表), 'simple'(简洁表格)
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

    # 边框定义
    thick_border = {'sz': '12', 'val': 'single', 'color': '000000', 'space': '0'}  # 1.5pt
    thin_border = {'sz': '4', 'val': 'single', 'color': '000000', 'space': '0'}    # 0.5pt
    medium_border = {'sz': '6', 'val': 'single', 'color': '000000', 'space': '0'}  # 0.75pt
    no_border = {'sz': '0', 'val': 'none', 'color': 'auto', 'space': '0'}

    for i, row_data in enumerate(data):
        for j, cell_text in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(str(cell_text))

            if i == 0:
                set_run_font(run, cn_font=FONTS['simhei'], size=SIZES['五号'], bold=True)
            else:
                set_run_font(run, cn_font=FONTS['simsun'], size=SIZES['五号'])

            if style == 'academic':
                # 学术表格：外粗内细边框 + 表头底色 + 斑马纹
                if i == 0:
                    set_cell_shading(cell, 'D9E2F3')
                elif i % 2 == 0:
                    set_cell_shading(cell, 'F2F2F2')
                set_cell_border(
                    cell,
                    top=thick_border if i == 0 else thin_border,
                    bottom=thick_border if i == rows - 1 else thin_border,
                    left=thick_border if j == 0 else thin_border,
                    right=thick_border if j == cols - 1 else thin_border,
                )

            elif style == 'three-line':
                # 三线表：仅顶线、表头下线、底线
                top_border = thick_border if i == 0 else no_border
                bottom_border = medium_border if i == 0 else (thick_border if i == rows - 1 else no_border)
                set_cell_border(cell, top=top_border, bottom=bottom_border, left=no_border, right=no_border)

            # style == 'simple' 时使用默认 Table Grid，无需额外设置

    # 防止表格行跨页拆分：设置 cantSplit（行不拆分）和 keepNext（行与下一行保持同页）
    for row in table.rows:
        trPr = row._tr.get_or_add_trPr()
        cantSplit = OxmlElement('w:cantSplit')
        trPr.append(cantSplit)
        keepNext = OxmlElement('w:keepNext')
        trPr.append(keepNext)

    doc.add_paragraph()
    return table


def add_abstract_cn(doc, abstract, keywords):
    """添加中文摘要。"""
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(24)
    run_title = p_title.add_run('摘  要')
    set_run_font(run_title, cn_font=FONTS['simhei'], size=SIZES['三号'], bold=True)

    add_body_text(doc, abstract)

    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_before = Pt(12)
    p_kw.paragraph_format.space_after = Pt(0)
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
    """添加目录占位（红色提示文字）。"""
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(24)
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


def add_section_break(doc, header_title='', is_front_matter=False):
    """添加新分节并设置页眉页脚。

    用于毕业论文等需要前言/正文分节管理的报告：
    - 前言部分：罗马数字页码
    - 正文部分：阿拉伯数字"第X页 共Y页"

    Args:
        doc: Document 对象
        header_title: 页眉右侧文字（如论文标题）
        is_front_matter: True 用罗马数字页码，False 用"第X页 共Y页"
    Returns:
        新的 Section 对象
    """
    new_section = doc.add_section()
    new_section.page_width = Cm(21.0)
    new_section.page_height = Cm(29.7)
    new_section.top_margin = Cm(2.5)
    new_section.bottom_margin = Cm(2.5)
    new_section.left_margin = Cm(3.0)
    new_section.right_margin = Cm(2.0)

    add_page_numbering(new_section, header_title=header_title, is_front_matter=is_front_matter)
    return new_section


def add_page_numbering(section, header_title='', is_front_matter=False, *, page_cache=None, total_pages=None):
    """为 section 添加页眉页脚。

    页眉：左对齐"中南大学" + 右对齐制表符 + 报告标题
    页脚：前言部分罗马数字 / 正文部分"第X页 共Y页"

    Args:
        section: docx Section 对象
        header_title: 页眉右侧文字（如论文标题）
        is_front_matter: True 用罗马数字页码，False 用"第X页 共Y页"
        page_cache: 已验证的本节首页显示值；未知时用破折号
        total_pages: 已验证的文档总页数；未知时用破折号
    """
    # --- 页脚 ---
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    settings = footer.part.package.main_document_part.settings.element
    update_fields = settings.find(qn('w:updateFields'))
    if update_fields is None:
        update_fields = OxmlElement('w:updateFields')
        settings.insert_element_before(
            update_fields, 'w:hdrShapeDefaults', 'w:footnotePr', 'w:endnotePr', 'w:compat',
            'w:docVars', 'w:rsids', 'm:mathPr', 'w:themeFontLang', 'w:clrSchemeMapping',
        )
    update_fields.set(qn('w:val'), 'true')

    if is_front_matter:
        _insert_field(p, 'PAGE \\* ROMAN', page_cache)
    else:
        r = p.add_run('第')
        set_run_font(r, cn_font=FONTS['simsun'], size=SIZES['小五'])
        _insert_field(p, 'PAGE', page_cache)
        r2 = p.add_run('页 共')
        set_run_font(r2, cn_font=FONTS['simsun'], size=SIZES['小五'])
        _insert_field(p, 'NUMPAGES', total_pages)
        r3 = p.add_run('页')
        set_run_font(r3, cn_font=FONTS['simsun'], size=SIZES['小五'])

    # --- 页眉 ---
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    hp.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 计算 tab stop 位置 = 页面宽度 - 左边距 - 右边距
    # A4: 21cm, 左3cm, 右2cm → 正文区宽16cm → tab 在16cm处
    tab_stops = hp.paragraph_format.tab_stops
    tab_pos = Cm(16.0)  # 21.0 - 3.0 - 2.0
    tab_stops.add_tab_stop(tab_pos, WD_ALIGN_PARAGRAPH.RIGHT)

    # 左侧：中南大学
    r_left = hp.add_run('中南大学')
    r_left.font.name = FONTS['simhei']
    r_left.font.size = Pt(SIZES['小五'])
    set_east_asian_font(r_left, FONTS['simhei'])

    # Tab 分隔
    hp.add_run('\t')

    # 右侧：报告标题
    r_right = hp.add_run(header_title)
    r_right.font.name = FONTS['simhei']
    r_right.font.size = Pt(SIZES['小五'])
    set_east_asian_font(r_right, FONTS['simhei'])


def _insert_field(paragraph, field_code, cached_value=None):
    """在段落中插入 Word 域代码（如 PAGE、NUMPAGES）。"""
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    fld_begin.set(qn('w:dirty'), 'true')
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

    result = paragraph.add_run(str(cached_value) if cached_value is not None else '—')
    set_run_font(result, cn_font=FONTS['simsun'], size=SIZES['小五'])

    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run3 = paragraph.add_run()
    run3._element.append(fld_end)


# ============================================================
# matplotlib 学术风格配置
# ============================================================

def set_academic_matplotlib_style():
    """配置 matplotlib 学术风格（中文支持、字号、网格、自动布局等）。

    基准参数（经过实测调优）：
    - DPI=500, figsize=(6,4), 嵌入宽度=14cm
    - 字号：标题14pt, 坐标轴12pt, 刻度/图例10.5pt
    - 线宽：1.5
    - 配色：ACADEMIC_COLORS（蓝红绿紫橙）

    大多数图表直接使用这些基准值即可。
    如需微调，建议只改 figsize（如多子图用更大画布），其他参数一般不动。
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

        # 保存 DPI（基准值，不要随意降低）
        'savefig.dpi': 500,
        'savefig.bbox': 'tight',
    })


# ============================================================
# 主流程骨架（只修改这个函数的内容）
# ============================================================

def main():
    """主流程。取消注释并填充具体内容。"""
    set_academic_matplotlib_style()
    doc = create_report_document({'题目': '报告题目'})

    # ----------------------------------------------------------
    # 3. 摘要（如有）
    # ----------------------------------------------------------
    # add_abstract_cn(doc, '摘要内容...', '关键词1；关键词2')
    # add_abstract_en(doc, 'Abstract...', 'Keyword1; Keyword2')
    # add_toc_placeholder(doc)

    # ----------------------------------------------------------
    # 4. 正文章节（按需添加）
    # ----------------------------------------------------------
    add_heading_styled(doc, '第一章 标题', level=1)
    add_body_text(doc, '正文内容...')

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
    # ], caption='表格标题', table_num=1, style='academic')
    # style 可选: 'academic'(学术表格,默认), 'three-line'(三线表), 'simple'(简洁表格)

    # ----------------------------------------------------------
    # 6. 图表（如有）
    # ----------------------------------------------------------
    # 基准参数：figsize=(6,4), DPI=500, 嵌入宽度=14cm（add_figure 默认值）
    # 特殊图表可微调 figsize，但 DPI 和嵌入宽度一般不动
    # fig, ax = plt.subplots(figsize=(6, 4))
    # ax.plot([1, 2, 3], [4, 5, 6])
    # ax.set_xlabel('X')
    # ax.set_ylabel('Y')
    # ax.set_title('标题')
    # add_figure(doc, fig, caption='图表标题', fig_num=1)
    # 注意：constrained_layout 已全局启用，不需要调用 plt.tight_layout()

    # ----------------------------------------------------------
    # 6.5 代码块（如有）
    # ----------------------------------------------------------
    # code = '''def hello():
    #     print("Hello, World!")'''
    # add_code_block(doc, code, language='python', show_line_numbers=True)
    # language 可选: 'python', 'c', 'java', 'javascript', 'sql', 'bash' 等
    # 不指定 language 时自动检测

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
