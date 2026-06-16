#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU 实践报告示例脚本

完整可运行的 Python 脚本，生成一份符合中南大学格式规范的实践报告。
结构简单，适合入门参考。
运行: python practice_report.py
输出: 实践报告_输出.docx
"""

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
    # 一、实践概况
    # ----------------------------------------------------------
    add_heading_styled(doc, '一、实践概况', level=1)
    add_body_text(doc, (
        '本人于2025年7月至2025年8月期间，在XX科技有限公司进行了为期六周的专业实践。'
        '实践岗位为软件开发实习生，主要参与公司内部管理系统的开发与维护工作。'
    ))
    add_body_text(doc, (
        '实践期间，在导师的指导下，学习了企业级软件开发的完整流程，包括需求分析、'
        '系统设计、编码实现、测试部署等环节，将课堂所学的理论知识应用于实际项目开发中。'
    ))

    # ----------------------------------------------------------
    # 二、实践内容
    # ----------------------------------------------------------
    add_heading_styled(doc, '二、实践内容', level=1)

    add_heading_styled(doc, '2.1 需求分析阶段', level=2)
    add_body_text(doc, (
        '实践初期，参与了公司内部人事管理系统的需求调研工作。通过与各部门沟通，'
        '收集并整理了系统功能需求，撰写了需求规格说明书。'
        '这一过程让我深刻理解了需求分析在软件开发中的重要性。'
    ))

    add_heading_styled(doc, '2.2 系统开发阶段', level=2)
    add_body_text(doc, (
        '在系统开发阶段，主要负责员工信息管理模块的后端开发工作。'
        '使用 Spring Boot 框架搭建 RESTful API，采用 MySQL 数据库存储数据，'
        '使用 MyBatis 作为 ORM 框架。期间学习了企业级开发的最佳实践，'
        '包括代码规范、版本控制（Git）、单元测试等。'
    ))

    add_heading_styled(doc, '2.3 测试与部署阶段', level=2)
    add_body_text(doc, (
        '参与了系统的集成测试和用户验收测试，编写了测试用例并执行测试。'
        '学习了 Docker 容器化部署技术，协助完成了系统的上线部署工作。'
    ))

    # ----------------------------------------------------------
    # 三、实践成果
    # ----------------------------------------------------------
    add_heading_styled(doc, '三、实践成果', level=1)
    add_body_text(doc, (
        '通过本次实践，取得了以下成果：'
    ))
    add_body_text(doc, (
        '1. 独立完成了员工信息管理模块的后端开发，包括 CRUD 接口、权限控制和数据校验功能。'
    ))
    add_body_text(doc, (
        '2. 编写了完整的技术文档和 API 接口文档，为后续维护提供了便利。'
    ))
    add_body_text(doc, (
        '3. 掌握了企业级 Java 开发的核心技术栈，提升了实际项目开发能力。'
    ))
    add_body_text(doc, (
        '4. 了解了软件开发的完整生命周期，对软件工程的理论有了更深入的理解。'
    ))

    # ----------------------------------------------------------
    # 四、心得体会
    # ----------------------------------------------------------
    add_heading_styled(doc, '四、心得体会', level=1)
    add_body_text(doc, (
        '本次实践是大学期间一次非常宝贵的学习经历。通过在企业中的实际工作，'
        '我深刻认识到理论知识与实践应用之间的差距。课堂上学到的数据结构、算法、'
        '软件工程等知识在实际项目中都有具体的应用场景，但实际开发还需要考虑更多的因素，'
        '如代码的可维护性、系统的可扩展性、团队协作等。'
    ))
    add_body_text(doc, (
        '实践期间，导师和同事们给予了我很大的帮助和指导。他们丰富的工程经验和严谨的工作态度'
        '让我受益匪浅。我深刻体会到，作为一名软件开发人员，不仅要掌握扎实的技术基础，'
        '还要具备良好的沟通能力和团队协作精神。'
    ))
    add_body_text(doc, (
        '通过这次实践，我对自己的职业规划有了更清晰的认识。未来我将继续深入学习'
        '软件开发技术，努力成为一名优秀的软件工程师。'
    ))

    # ----------------------------------------------------------
    # 保存
    # ----------------------------------------------------------
    output_path = '实践报告_输出.docx'
    doc.save(output_path)
    print(f'实践报告已生成: {output_path}')


if __name__ == '__main__':
    main()
