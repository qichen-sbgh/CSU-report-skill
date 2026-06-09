#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU Report Generator - Central South University Academic Report Generator

This module generates Word documents (.docx) that comply with Central South University
academic formatting standards. It supports multiple report types including experiment
reports, course reports, practice reports, graduation theses, and course design documents.
"""

import os
import sys
from typing import Dict, List, Optional, Any
from datetime import datetime

from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

# Font size mappings (in half-points for python-docx)
FONT_SIZES = {
    'chuhao': 42,      # 初号 42pt
    'xiaochu': 36,     # 小初 36pt
    'yihao': 26,       # 一号 26pt
    'xiaoyi': 24,      # 小一 24pt
    'erhao': 22,       # 二号 22pt
    'xiaoer': 18,      # 小二 18pt
    'sanhao': 16,      # 三号 16pt
    'xiaosan': 15,     # 小三 15pt
    'sihao': 14,       # 四号 14pt
    'xiaosi': 12,      # 小四 12pt
    'wuhao': 10.5,     # 五号 10.5pt
    'xiaowu': 9,       # 小五 9pt
    'liuhao': 7.5,     # 六号 7.5pt
    'xiaoliu': 6.5,    # 小六 6.5pt
}

# Font size aliases for easier access
FONT_SIZE_ALIASES = {
    '初号': 'chuhao',
    '小初': 'xiaochu',
    '一号': 'yihao',
    '小一': 'xiaoyi',
    '二号': 'erhao',
    '小二': 'xiaoer',
    '三号': 'sanhao',
    '小三': 'xiaosan',
    '四号': 'sihao',
    '小四': 'xiaosi',
    '五号': 'wuhao',
    '小五': 'xiaowu',
    '六号': 'liuhao',
    '小六': 'xiaoliu',
}

# Chinese font names
FONTS = {
    'simhei': 'SimHei',           # 黑体
    'simSun': 'SimSun',           # 宋体
    'kaiti': 'KaiTi_GB2312',     # 楷体_GB2312
    'kaiti_regular': 'KaiTi',    # 楷体
    'times': 'Times New Roman',   # Times New Roman
    'arial': 'Arial',             # Arial
}


class CSUReportGenerator:
    """Generator for CSU-compliant academic reports."""

    def __init__(self):
        """Initialize the CSU Report Generator."""
        self.doc = None
        self.report_type = None
        self.student_info = {}
        self.content = {}

    def generate(self, report_type: str, title: str, student_info: Dict[str, str],
                 content: Dict[str, Any], output_file: str,
                 title_en: Optional[str] = None, date: Optional[str] = None) -> str:
        """
        Generate a CSU-compliant report.

        Args:
            report_type: Type of report (experiment/course/practice/graduation/course-design/custom)
            title: Report title in Chinese
            student_info: Dictionary containing student information
            content: Dictionary containing report content
            output_file: Output file path
            title_en: Report title in English (optional)
            date: Submission date (optional, defaults to current date)

        Returns:
            Path to the generated file
        """
        self.report_type = report_type
        self.student_info = student_info
        self.content = content

        # Create new document
        self.doc = Document()

        # Set default date if not provided
        if date is None:
            date = datetime.now().strftime("%Y年%m月")

        # Setup document formatting
        self._setup_document()

        # Generate content based on report type
        if report_type == 'experiment':
            self._generate_experiment_report(title, student_info, content, date)
        elif report_type == 'course':
            self._generate_course_report(title, title_en, student_info, content, date)
        elif report_type == 'practice':
            self._generate_practice_report(title, student_info, content, date)
        elif report_type == 'graduation':
            self._generate_graduation_thesis(title, title_en, student_info, content, date)
        elif report_type == 'course-design':
            self._generate_course_design(title, student_info, content, date)
        elif report_type == 'custom':
            self._generate_custom_report(title, title_en, student_info, content, date)
        else:
            raise ValueError(f"Unsupported report type: {report_type}")

        # Save document
        output_path = os.path.abspath(output_file)
        self.doc.save(output_path)

        return output_path

    def _setup_document(self):
        """Setup document page formatting according to CSU standards."""
        # Get the default section
        section = self.doc.sections[0]

        # Set page margins (in cm)
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(2.0)

        # Set page size (A4)
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)

        # Setup default paragraph style
        style = self.doc.styles['Normal']
        style.font.name = FONTS['simSun']
        style.font.size = Pt(FONT_SIZES['xiaosi'])
        style.paragraph_format.line_spacing = 1.5

        # Set East Asian font
        style.element.rPr.rFonts.set(qn('w:eastAsia'), FONTS['simSun'])

    def _add_cover_page(self, title: str, student_info: Dict[str, str],
                        date: str, title_en: Optional[str] = None,
                        subtitle: Optional[str] = None):
        """Add a placeholder note for the cover page, prompting user to copy from official template."""
        # Title
        p_title = self.doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(24)
        p_title.paragraph_format.space_after = Pt(12)
        run_title = p_title.add_run("【请从官方模板复制封面页】")
        run_title.font.name = FONTS['simhei']
        run_title.font.size = Pt(FONT_SIZES['sanhao'])
        run_title.bold = True

        # Instructions
        p_inst = self.doc.add_paragraph()
        p_inst.paragraph_format.line_spacing = 1.5
        run_inst = p_inst.add_run("请使用中南大学官方模板中的封面页，将以下信息填入：")
        run_inst.font.name = FONTS['simSun']
        run_inst.font.size = Pt(FONT_SIZES['xiaosi'])

        # Student information fields
        self.doc.add_paragraph()
        fields = [
            ("题    目", title),
            ("学    生", student_info.get('name', '')),
            ("学    号", student_info.get('student_id', '')),
            ("专业班级", student_info.get('major', '')),
            ("指导教师", student_info.get('instructor', '')),
            ("学    院", student_info.get('school', ''))
        ]

        for label, value in fields:
            p = self.doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.5
            run = p.add_run(f"{label}：{value}")
            run.font.name = FONTS['simSun']
            run.font.size = Pt(FONT_SIZES['xiaosi'])

        # Template location
        self.doc.add_paragraph()
        p_template = self.doc.add_paragraph()
        p_template.paragraph_format.line_spacing = 1.5
        run_template = p_template.add_run("官方模板位置：resource/附件7：中南大学毕业论文（设计）材料册封面.docx")
        run_template.font.name = FONTS['simSun']
        run_template.font.size = Pt(FONT_SIZES['xiaosi'])
        run_template.bold = True

        # Note in red
        p_note = self.doc.add_paragraph()
        p_note.paragraph_format.line_spacing = 1.5
        run_note = p_note.add_run("（请删除本页内容，替换为官方模板封面页）")
        run_note.font.name = FONTS['simSun']
        run_note.font.size = Pt(FONT_SIZES['xiaosi'])
        run_note.font.color.rgb = RGBColor(255, 0, 0)

        # Add page break after cover
        self.doc.add_page_break()

    def _add_abstract_cn(self, abstract: str, keywords: str):
        """Add Chinese abstract section."""
        # Title
        p_title = self.doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(12)
        p_title.paragraph_format.space_after = Pt(12)
        run_title = p_title.add_run("摘  要")
        run_title.font.name = FONTS['simhei']
        run_title.font.size = Pt(FONT_SIZES['sanhao'])
        run_title.bold = True

        # Abstract content
        p_content = self.doc.add_paragraph()
        p_content.paragraph_format.first_line_indent = Pt(24)  # 2 characters indent
        p_content.paragraph_format.line_spacing = 1.5
        run_content = p_content.add_run(abstract)
        run_content.font.name = FONTS['simSun']
        run_content.font.size = Pt(FONT_SIZES['xiaosi'])

        # Keywords
        p_keywords = self.doc.add_paragraph()
        p_keywords.paragraph_format.space_before = Pt(12)
        run_label = p_keywords.add_run("关键词：")
        run_label.font.name = FONTS['simSun']
        run_label.font.size = Pt(FONT_SIZES['xiaosi'])
        run_label.bold = True

        run_keywords = p_keywords.add_run(keywords)
        run_keywords.font.name = FONTS['simSun']
        run_keywords.font.size = Pt(FONT_SIZES['xiaosi'])

        # Add page break
        self.doc.add_page_break()

    def _add_abstract_en(self, abstract: str, keywords: str, title: Optional[str] = None):
        """Add English abstract section."""
        # Title (if provided)
        if title:
            p_title = self.doc.add_paragraph()
            p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_title.paragraph_format.space_before = Pt(12)
            p_title.paragraph_format.space_after = Pt(12)
            run_title = p_title.add_run(title)
            run_title.font.name = FONTS['times']
            run_title.font.size = Pt(FONT_SIZES['xiaoer'])
            run_title.bold = True

        # ABSTRACT title
        p_abstract_title = self.doc.add_paragraph()
        p_abstract_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_abstract_title.paragraph_format.space_before = Pt(12)
        p_abstract_title.paragraph_format.space_after = Pt(12)
        run_abstract_title = p_abstract_title.add_run("ABSTRACT")
        run_abstract_title.font.name = FONTS['times']
        run_abstract_title.font.size = Pt(FONT_SIZES['sanhao'])
        run_abstract_title.bold = True

        # Abstract content
        p_content = self.doc.add_paragraph()
        p_content.paragraph_format.first_line_indent = Pt(48)  # 4 characters indent
        p_content.paragraph_format.line_spacing = 1.5
        run_content = p_content.add_run(abstract)
        run_content.font.name = FONTS['times']
        run_content.font.size = Pt(FONT_SIZES['xiaosi'])

        # Keywords
        p_keywords = self.doc.add_paragraph()
        p_keywords.paragraph_format.space_before = Pt(12)
        run_label = p_keywords.add_run("Key words: ")
        run_label.font.name = FONTS['times']
        run_label.font.size = Pt(FONT_SIZES['xiaosi'])
        run_label.bold = True

        run_keywords = p_keywords.add_run(keywords)
        run_keywords.font.name = FONTS['times']
        run_keywords.font.size = Pt(FONT_SIZES['xiaosi'])

        # Add page break
        self.doc.add_page_break()

    def _add_heading(self, text: str, level: int = 1):
        """Add a heading with proper formatting."""
        p = self.doc.add_paragraph()

        if level == 1:
            # Level 1: 三号黑体居中
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(12)
            run = p.add_run(text)
            run.font.name = FONTS['simhei']
            run.font.size = Pt(FONT_SIZES['sanhao'])
            run.bold = True
        elif level == 2:
            # Level 2: 小四号黑体，缩进两个汉字
            p.paragraph_format.first_line_indent = Pt(24)
            run = p.add_run(text)
            run.font.name = FONTS['simhei']
            run.font.size = Pt(FONT_SIZES['xiaosi'])
            run.bold = True
        elif level == 3:
            # Level 3: 小四号楷体，缩进两个汉字
            p.paragraph_format.first_line_indent = Pt(24)
            run = p.add_run(text)
            run.font.name = FONTS['kaiti']
            run.font.size = Pt(FONT_SIZES['xiaosi'])

        return p

    def _add_body_text(self, text: str):
        """Add body text with proper formatting."""
        p = self.doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(24)  # 2 characters indent
        p.paragraph_format.line_spacing = 1.5

        run = p.add_run(text)
        run.font.name = FONTS['simSun']
        run.font.size = Pt(FONT_SIZES['xiaosi'])

        return p

    def _add_references(self, references: List[str]):
        """Add references section."""
        # Add heading
        self._add_heading("参考文献", level=1)

        for i, ref in enumerate(references, 1):
            p = self.doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.5

            # Format: [1] Author. Title[J]. Journal, Year(Volume):Pages.
            run = p.add_run(ref)
            run.font.name = FONTS['kaiti']
            run.font.size = Pt(FONT_SIZES['wuhao'])

    def _add_acknowledgments(self, content: str):
        """Add acknowledgments section."""
        # Add heading
        self._add_heading("致  谢", level=1)

        # Add content
        self._add_body_text(content)

    def _generate_experiment_report(self, title: str, student_info: Dict[str, str],
                                    content: Dict[str, Any], date: str):
        """Generate an experiment report."""
        # Add cover page
        self._add_cover_page(title, student_info, date, subtitle="实验报告")

        # Add experiment purpose
        if 'purpose' in content:
            self._add_heading("一、实验目的", level=1)
            self._add_body_text(content['purpose'])

        # Add experiment principles
        if 'principles' in content:
            self._add_heading("二、实验原理", level=1)
            self._add_body_text(content['principles'])

        # Add experiment equipment
        if 'equipment' in content:
            self._add_heading("三、实验设备与材料", level=1)
            self._add_body_text(content['equipment'])

        # Add experiment procedure
        if 'procedure' in content:
            self._add_heading("四、实验步骤", level=1)
            self._add_body_text(content['procedure'])

        # Add experiment results
        if 'results' in content:
            self._add_heading("五、实验结果", level=1)
            self._add_body_text(content['results'])

        # Add data analysis
        if 'analysis' in content:
            self._add_heading("六、数据分析", level=1)
            self._add_body_text(content['analysis'])

        # Add conclusion
        if 'conclusion' in content:
            self._add_heading("七、结论", level=1)
            self._add_body_text(content['conclusion'])

        # Add references if provided
        if 'references' in content and content['references']:
            self._add_references(content['references'])

    def _generate_course_report(self, title: str, title_en: Optional[str],
                                student_info: Dict[str, str], content: Dict[str, Any],
                                date: str):
        """Generate a course report."""
        # Add cover page
        self._add_cover_page(title, student_info, date, title_en=title_en)

        # Add Chinese abstract
        if 'abstract_cn' in content:
            self._add_abstract_cn(content['abstract_cn'], content.get('keywords_cn', ''))

        # Add English abstract
        if 'abstract_en' in content:
            self._add_abstract_en(content['abstract_en'], content.get('keywords_en', ''), title_en)

        # Add chapters
        if 'chapters' in content:
            for chapter in content['chapters']:
                self._add_heading(chapter['title'], level=1)

                if 'sections' in chapter:
                    for section in chapter['sections']:
                        self._add_heading(section['title'], level=2)
                        if 'content' in section:
                            self._add_body_text(section['content'])

                        if 'subsections' in section:
                            for subsection in section['subsections']:
                                self._add_heading(subsection['title'], level=3)
                                if 'content' in subsection:
                                    self._add_body_text(subsection['content'])

        # Add references
        if 'references' in content:
            self._add_references(content['references'])

        # Add acknowledgments
        if 'acknowledgments' in content:
            self._add_acknowledgments(content['acknowledgments'])

    def _generate_practice_report(self, title: str, student_info: Dict[str, str],
                                  content: Dict[str, Any], date: str):
        """Generate a practice report."""
        # Add cover page
        self._add_cover_page(title, student_info, date, subtitle="实践报告")

        # Add practice overview
        if 'overview' in content:
            self._add_heading("一、实践概况", level=1)
            self._add_body_text(content['overview'])

        # Add practice content
        if 'content_detail' in content:
            self._add_heading("二、实践内容", level=1)
            self._add_body_text(content['content_detail'])

        # Add practice results
        if 'results' in content:
            self._add_heading("三、实践成果", level=1)
            self._add_body_text(content['results'])

        # Add reflections
        if 'reflections' in content:
            self._add_heading("四、心得体会", level=1)
            self._add_body_text(content['reflections'])

        # Add references if provided
        if 'references' in content and content['references']:
            self._add_references(content['references'])

    def _generate_graduation_thesis(self, title: str, title_en: Optional[str],
                                    student_info: Dict[str, str], content: Dict[str, Any],
                                    date: str):
        """Generate a graduation thesis."""
        # Add cover page
        self._add_cover_page(title, student_info, date, title_en=title_en,
                            subtitle="本科毕业论文（设计）材料册")

        # Add originality declaration
        self._add_originality_declaration(student_info)

        # Add copyright authorization
        self._add_copyright_authorization(student_info)

        # Add Chinese abstract
        if 'abstract_cn' in content:
            self._add_abstract_cn(content['abstract_cn'], content.get('keywords_cn', ''))

        # Add English abstract
        if 'abstract_en' in content:
            self._add_abstract_en(content['abstract_en'], content.get('keywords_en', ''), title_en)

        # Add chapters
        if 'chapters' in content:
            for chapter in content['chapters']:
                self._add_heading(chapter['title'], level=1)

                if 'sections' in chapter:
                    for section in chapter['sections']:
                        self._add_heading(section['title'], level=2)
                        if 'content' in section:
                            self._add_body_text(section['content'])

                        if 'subsections' in section:
                            for subsection in section['subsections']:
                                self._add_heading(subsection['title'], level=3)
                                if 'content' in subsection:
                                    self._add_body_text(subsection['content'])

        # Add conclusion
        if 'conclusion' in content:
            self._add_heading("结论", level=1)
            self._add_body_text(content['conclusion'])

        # Add references
        if 'references' in content:
            self._add_references(content['references'])

        # Add acknowledgments
        if 'acknowledgments' in content:
            self._add_acknowledgments(content['acknowledgments'])

    def _generate_course_design(self, title: str, student_info: Dict[str, str],
                                content: Dict[str, Any], date: str):
        """Generate a course design report."""
        # Add cover page
        self._add_cover_page(title, student_info, date, subtitle="课程设计")

        # Add design task
        if 'task' in content:
            self._add_heading("一、设计任务", level=1)
            self._add_body_text(content['task'])

        # Add design analysis
        if 'analysis' in content:
            self._add_heading("二、设计分析", level=1)
            self._add_body_text(content['analysis'])

        # Add design implementation
        if 'implementation' in content:
            self._add_heading("三、设计实现", level=1)
            self._add_body_text(content['implementation'])

        # Add testing
        if 'testing' in content:
            self._add_heading("四、测试与结果", level=1)
            self._add_body_text(content['testing'])

        # Add conclusion
        if 'conclusion' in content:
            self._add_heading("五、结论", level=1)
            self._add_body_text(content['conclusion'])

        # Add references
        if 'references' in content and content['references']:
            self._add_references(content['references'])

    def _generate_custom_report(self, title: str, title_en: Optional[str],
                                student_info: Dict[str, str], content: Dict[str, Any],
                                date: str):
        """Generate a custom report with user-specified sections."""
        # Add cover page
        self._add_cover_page(title, student_info, date, title_en=title_en)

        # Add Chinese abstract if provided
        if 'abstract_cn' in content:
            self._add_abstract_cn(content['abstract_cn'], content.get('keywords_cn', ''))

        # Add English abstract if provided
        if 'abstract_en' in content:
            self._add_abstract_en(content['abstract_en'], content.get('keywords_en', ''), title_en)

        # Add sections based on content
        if 'sections' in content:
            for i, section in enumerate(content['sections'], 1):
                self._add_heading(section['title'], level=1)
                if 'content' in section:
                    self._add_body_text(section['content'])

                if 'subsections' in section:
                    for j, subsection in enumerate(section['subsections'], 1):
                        self._add_heading(subsection['title'], level=2)
                        if 'content' in subsection:
                            self._add_body_text(subsection['content'])

        # Add references if provided
        if 'references' in content and content['references']:
            self._add_references(content['references'])

        # Add acknowledgments if provided
        if 'acknowledgments' in content:
            self._add_acknowledgments(content['acknowledgments'])

    def _add_originality_declaration(self, student_info: Dict[str, str]):
        """Add a placeholder note for the originality declaration."""
        # Title
        p_title = self.doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(24)
        p_title.paragraph_format.space_after = Pt(12)
        run_title = p_title.add_run("【请从官方模板复制原创性声明】")
        run_title.font.name = FONTS['simhei']
        run_title.font.size = Pt(FONT_SIZES['sanhao'])
        run_title.bold = True

        # Instructions
        p_inst = self.doc.add_paragraph()
        p_inst.paragraph_format.line_spacing = 1.5
        run_inst = p_inst.add_run("请使用中南大学官方模板中的原创性声明页，填入以下信息后签名：")
        run_inst.font.name = FONTS['simSun']
        run_inst.font.size = Pt(FONT_SIZES['xiaosi'])

        # Signature info
        self.doc.add_paragraph()
        p_sig1 = self.doc.add_paragraph()
        p_sig1.paragraph_format.line_spacing = 1.5
        run_sig1 = p_sig1.add_run("学位论文作者签名：____________")
        run_sig1.font.name = FONTS['simSun']
        run_sig1.font.size = Pt(FONT_SIZES['xiaosi'])

        p_sig2 = self.doc.add_paragraph()
        p_sig2.paragraph_format.line_spacing = 1.5
        run_sig2 = p_sig2.add_run("日期：____年____月____日")
        run_sig2.font.name = FONTS['simSun']
        run_sig2.font.size = Pt(FONT_SIZES['xiaosi'])

        # Template location
        self.doc.add_paragraph()
        p_template = self.doc.add_paragraph()
        p_template.paragraph_format.line_spacing = 1.5
        run_template = p_template.add_run("官方模板位置：resource/附件6：中南大学毕业论文（设计）模版.doc")
        run_template.font.name = FONTS['simSun']
        run_template.font.size = Pt(FONT_SIZES['xiaosi'])
        run_template.bold = True

        # Note in red
        p_note = self.doc.add_paragraph()
        p_note.paragraph_format.line_spacing = 1.5
        run_note = p_note.add_run("（请删除本页内容，替换为官方模板中的原创性声明页）")
        run_note.font.name = FONTS['simSun']
        run_note.font.size = Pt(FONT_SIZES['xiaosi'])
        run_note.font.color.rgb = RGBColor(255, 0, 0)

        # Add page break
        self.doc.add_page_break()

    def _add_copyright_authorization(self, student_info: Dict[str, str]):
        """Add a placeholder note for the copyright authorization."""
        # Title
        p_title = self.doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(24)
        p_title.paragraph_format.space_after = Pt(12)
        run_title = p_title.add_run("【请从官方模板复制使用授权书】")
        run_title.font.name = FONTS['simhei']
        run_title.font.size = Pt(FONT_SIZES['sanhao'])
        run_title.bold = True

        # Instructions
        p_inst = self.doc.add_paragraph()
        p_inst.paragraph_format.line_spacing = 1.5
        run_inst = p_inst.add_run("请使用中南大学官方模板中的版权使用授权书页，填入以下信息后签名：")
        run_inst.font.name = FONTS['simSun']
        run_inst.font.size = Pt(FONT_SIZES['xiaosi'])

        # Signature info
        self.doc.add_paragraph()
        p_sig1 = self.doc.add_paragraph()
        p_sig1.paragraph_format.line_spacing = 1.5
        run_sig1 = p_sig1.add_run("学位论文作者签名：____________")
        run_sig1.font.name = FONTS['simSun']
        run_sig1.font.size = Pt(FONT_SIZES['xiaosi'])

        p_sig2 = self.doc.add_paragraph()
        p_sig2.paragraph_format.line_spacing = 1.5
        run_sig2 = p_sig2.add_run("指导教师签名：____________")
        run_sig2.font.name = FONTS['simSun']
        run_sig2.font.size = Pt(FONT_SIZES['xiaosi'])

        p_sig3 = self.doc.add_paragraph()
        p_sig3.paragraph_format.line_spacing = 1.5
        run_sig3 = p_sig3.add_run("日期：____年____月____日")
        run_sig3.font.name = FONTS['simSun']
        run_sig3.font.size = Pt(FONT_SIZES['xiaosi'])

        # Authorization type
        p_type = self.doc.add_paragraph()
        p_type.paragraph_format.line_spacing = 1.5
        run_type = p_type.add_run("公开/延缓公开：（请在相应选项打√）")
        run_type.font.name = FONTS['simSun']
        run_type.font.size = Pt(FONT_SIZES['xiaosi'])

        # Template location
        self.doc.add_paragraph()
        p_template = self.doc.add_paragraph()
        p_template.paragraph_format.line_spacing = 1.5
        run_template = p_template.add_run("官方模板位置：resource/附件6：中南大学毕业论文（设计）模版.doc")
        run_template.font.name = FONTS['simSun']
        run_template.font.size = Pt(FONT_SIZES['xiaosi'])
        run_template.bold = True

        # Note in red
        p_note = self.doc.add_paragraph()
        p_note.paragraph_format.line_spacing = 1.5
        run_note = p_note.add_run("（请删除本页内容，替换为官方模板中的版权使用授权书页）")
        run_note.font.name = FONTS['simSun']
        run_note.font.size = Pt(FONT_SIZES['xiaosi'])
        run_note.font.color.rgb = RGBColor(255, 0, 0)

        # Add page break
        self.doc.add_page_break()


def main():
    """Command-line interface for CSU Report Generator."""
    import argparse

    parser = argparse.ArgumentParser(description='Generate CSU-compliant academic reports')
    parser.add_argument('--type', required=True,
                        choices=['experiment', 'course', 'practice', 'graduation', 'course-design', 'custom'],
                        help='Type of report')
    parser.add_argument('--title', required=True, help='Report title in Chinese')
    parser.add_argument('--title-en', help='Report title in English')
    parser.add_argument('--student', required=True, help='Student name')
    parser.add_argument('--student-id', required=True, help='Student ID')
    parser.add_argument('--major', required=True, help='Major and class')
    parser.add_argument('--instructor', required=True, help='Instructor name')
    parser.add_argument('--school', required=True, help='School/College name')
    parser.add_argument('--date', help='Submission date (default: current date)')
    parser.add_argument('--output', required=True, help='Output file path')

    args = parser.parse_args()

    # Prepare student info
    student_info = {
        'name': args.student,
        'student_id': args.student_id,
        'major': args.major,
        'instructor': args.instructor,
        'school': args.school
    }

    # For demonstration, use sample content
    # In practice, this would be provided by the user or read from a file
    content = {
        'abstract_cn': '这是一份示例报告的摘要内容。',
        'abstract_en': 'This is a sample abstract for the report.',
        'keywords_cn': '示例；报告；中南大学',
        'keywords_en': 'Sample; Report; CSU',
        'chapters': [
            {
                'title': '第一章 绪论',
                'sections': [
                    {'title': '1.1 研究背景', 'content': '研究背景内容...'},
                    {'title': '1.2 研究意义', 'content': '研究意义内容...'}
                ]
            }
        ],
        'references': [
            '[1] 张三. 示例论文[J]. 示例期刊, 2024(1):1-10.',
            '[2] Li W. Sample Paper[J]. Sample Journal, 2024(1):1-10.'
        ]
    }

    # Generate report
    generator = CSUReportGenerator()
    output_path = generator.generate(
        report_type=args.type,
        title=args.title,
        student_info=student_info,
        content=content,
        output_file=args.output,
        title_en=args.title_en,
        date=args.date
    )

    print(f"Report generated successfully: {output_path}")


if __name__ == '__main__':
    main()
