#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
CSU Report Generator - Central South University Academic Report Generator

This module generates Word documents (.docx) that comply with Central South University
academic formatting standards. It supports multiple report types including experiment
reports, course reports, practice reports, graduation theses, and course design documents.
"""

import os
import re
import sys
from typing import Dict, List, Optional, Any
from datetime import datetime

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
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
    'simsun': 'SimSun',           # 宋体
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

    def generate(self, report_type: str, title: str, content: Dict[str, Any],
                 output_file: str, student_info: Optional[Dict[str, str]] = None,
                 title_en: Optional[str] = None, date: Optional[str] = None) -> str:
        """
        Generate a CSU-compliant report.

        Args:
            report_type: Type of report (experiment/course/practice/graduation/course-design/custom)
            title: Report title in Chinese
            content: Dictionary containing report content
            output_file: Output file path
            student_info: Dictionary containing student information (optional, only needed for graduation thesis declaration/authorization pages)
            title_en: Report title in English (optional)
            date: Submission date (optional, defaults to current date)

        Returns:
            Path to the generated file
        """
        # Validate report type
        valid_types = ('experiment', 'course', 'practice', 'graduation', 'course-design', 'custom')
        if report_type not in valid_types:
            raise ValueError(f"Unsupported report type: {report_type}. Must be one of: {valid_types}")

        # Validate title
        if not title or not title.strip():
            raise ValueError("Title cannot be empty")

        # Validate content
        if not isinstance(content, dict):
            raise ValueError("Content must be a dictionary")

        self.report_type = report_type
        self.student_info = student_info or {}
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
        style.font.name = FONTS['simsun']
        style.font.size = Pt(FONT_SIZES['xiaosi'])
        style.paragraph_format.line_spacing = 1.5

        # Set East Asian font
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:eastAsia'), FONTS['simsun'])

        # 添加页眉页脚（正文部分，阿拉伯数字页码）
        self._add_page_numbering(section, is_front_matter=False)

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
        run_content.font.name = FONTS['simsun']
        run_content.font.size = Pt(FONT_SIZES['xiaosi'])

        # Keywords
        p_keywords = self.doc.add_paragraph()
        p_keywords.paragraph_format.space_before = Pt(12)
        run_label = p_keywords.add_run("关键词：")
        run_label.font.name = FONTS['simsun']
        run_label.font.size = Pt(FONT_SIZES['xiaosi'])
        run_label.bold = True

        run_keywords = p_keywords.add_run(keywords)
        run_keywords.font.name = FONTS['simsun']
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

    def _add_toc_placeholder(self):
        """Add a table of contents placeholder with instructions for the user."""
        # TOC title: 目  录 (same style as abstract titles)
        p_title = self.doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(12)
        p_title.paragraph_format.space_after = Pt(12)
        run_title = p_title.add_run("目  录")
        run_title.font.name = FONTS['simhei']
        run_title.font.size = Pt(FONT_SIZES['sanhao'])
        run_title.bold = True

        # Instruction in red
        p_inst = self.doc.add_paragraph()
        p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_inst.paragraph_format.space_before = Pt(24)
        run_inst = p_inst.add_run("（请在 Word 中插入目录：引用 → 目录 → 自动目录）")
        run_inst.font.name = FONTS['simsun']
        run_inst.font.size = Pt(FONT_SIZES['xiaosi'])
        run_inst.font.color.rgb = RGBColor(255, 0, 0)

        # Additional note
        p_note = self.doc.add_paragraph()
        p_note.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_note.paragraph_format.space_before = Pt(12)
        run_note = p_note.add_run("插入后请删除本占位文字，然后更新域以显示页码")
        run_note.font.name = FONTS['simsun']
        run_note.font.size = Pt(FONT_SIZES['xiaosi'])
        run_note.font.color.rgb = RGBColor(255, 0, 0)

        # Add page break after TOC placeholder
        self.doc.add_page_break()

    def _add_heading(self, text: str, level: int = 1):
        """Add a heading with Word heading style (for TOC compatibility) and CSU formatting."""
        # Level 1 headings start on a new page (skip if previous paragraph already has a page break)
        if level == 1 and len(self.doc.paragraphs) > 0:
            prev = self.doc.paragraphs[-1]
            has_page_break = False
            for run in prev.runs:
                for child in run._element:
                    if child.tag.endswith('}br') and child.get(qn('w:type')) == 'page':
                        has_page_break = True
            if not has_page_break:
                self.doc.add_page_break()

        # Use Word's built-in heading style to carry outline level metadata
        p = self.doc.add_heading(text, level=level)

        # Override font formatting to match CSU standards
        for run in p.runs:
            if level == 1:
                # Level 1: 三号黑体
                run.font.name = FONTS['simhei']
                run.font.size = Pt(FONT_SIZES['sanhao'])
                run.bold = True
            elif level == 2:
                # Level 2: 小四号黑体
                run.font.name = FONTS['simhei']
                run.font.size = Pt(FONT_SIZES['xiaosi'])
                run.bold = True
            elif level == 3:
                # Level 3: 小四号楷体
                run.font.name = FONTS['kaiti']
                run.font.size = Pt(FONT_SIZES['xiaosi'])
            # Set font color to black (Word default heading style is blue)
            run.font.color.rgb = RGBColor(0, 0, 0)
            # Set East Asian font for proper Chinese rendering
            rPr = run._element.get_or_add_rPr()
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is None:
                rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
                rPr.insert(0, rFonts)
            if level == 1:
                rFonts.set(qn('w:eastAsia'), FONTS['simhei'])
            elif level == 2:
                rFonts.set(qn('w:eastAsia'), FONTS['simhei'])
            elif level == 3:
                rFonts.set(qn('w:eastAsia'), FONTS['kaiti'])

        # Override paragraph formatting
        if level == 1:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(12)
            p.paragraph_format.first_line_indent = Pt(0)
        elif level in (2, 3):
            p.paragraph_format.first_line_indent = Pt(24)

        return p

    # Pattern for lines that should NOT have first-line indent:
    # numbered lists (1. 2. 3.), test cases (测试1 -), bullet points (- / *)
    _NO_INDENT_RE = re.compile(
        r'^\s*(\d+[\.\、]\s|[•\-\*]\s|测试\s*\d)'
    )

    def _add_body_text(self, text: str):
        """Add body text with proper formatting.

        Lines that look like numbered lists, bullet points, or test cases
        are rendered as separate paragraphs without first-line indent.
        Normal paragraphs get a 2-character first-line indent.
        """
        if not text:
            return None

        # Normalize literal escape sequences (e.g. from LLM output) into real newlines.
        # Order matters: handle \r\n before standalone \r or \n to avoid double-conversion.
        text = text.replace('\\r\\n', '\n').replace('\\n', '\n').replace('\\r', '\n')
        lines = text.split('\n')
        paragraphs = []
        for line in lines:
            stripped = line.strip()
            if not stripped:
                continue
            if self._NO_INDENT_RE.match(stripped):
                paragraphs.append((stripped, False))  # no indent
            else:
                paragraphs.append((stripped, True))   # with indent

        # Merge consecutive non-indented lines into a single paragraph
        # (preserves list formatting as one block), and same for indented lines.
        merged = []
        for content, indent in paragraphs:
            if merged and merged[-1][1] == indent:
                merged[-1] = (merged[-1][0] + '\n' + content, indent)
            else:
                merged.append((content, indent))

        last_p = None
        for content, indent in merged:
            p = self.doc.add_paragraph()
            p.paragraph_format.first_line_indent = Pt(24) if indent else Pt(0)
            p.paragraph_format.line_spacing = 1.5

            run = p.add_run(content)
            run.font.name = FONTS['simsun']
            run.font.size = Pt(FONT_SIZES['xiaosi'])
            last_p = p

        return last_p

    def _add_chapters(self, chapters: list):
        """Add chapters with sections and subsections."""
        for chapter in chapters:
            self._add_heading(chapter['title'], level=1)
            if 'sections' not in chapter:
                continue
            for section in chapter['sections']:
                self._add_heading(section['title'], level=2)
                if 'content' in section:
                    self._add_body_text(section['content'])
                if 'subsections' not in section:
                    continue
                for subsection in section['subsections']:
                    self._add_heading(subsection['title'], level=3)
                    if 'content' in subsection:
                        self._add_body_text(subsection['content'])

    def _add_references(self, references: List[str]):
        """Add references section."""
        # Add heading
        self._add_heading("参考文献", level=1)

        for i, ref in enumerate(references, 1):
            p = self.doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.5

            # If reference text doesn't start with [number], auto-add numbering
            if not re.match(r'^\[\d+\]', ref.strip()):
                ref = f'[{i}] {ref}'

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
        # Add Chinese abstract
        if 'abstract_cn' in content:
            self._add_abstract_cn(content['abstract_cn'], content.get('keywords_cn', ''))

        # Add English abstract
        if 'abstract_en' in content:
            self._add_abstract_en(content['abstract_en'], content.get('keywords_en', ''), title_en)

        # Add table of contents placeholder
        self._add_toc_placeholder()

        # Add chapters
        if 'chapters' in content:
            self._add_chapters(content['chapters'])

        # Add references
        if 'references' in content and content['references']:
            self._add_references(content['references'])

        # Add acknowledgments
        if 'acknowledgments' in content:
            self._add_acknowledgments(content['acknowledgments'])

    def _generate_practice_report(self, title: str, student_info: Dict[str, str],
                                  content: Dict[str, Any], date: str):
        """Generate a practice report."""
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

        # Add table of contents placeholder
        self._add_toc_placeholder()

        # Add chapters
        if 'chapters' in content:
            self._add_chapters(content['chapters'])

        # Add conclusion
        if 'conclusion' in content:
            self._add_heading("结论", level=1)
            self._add_body_text(content['conclusion'])

        # Add references
        if 'references' in content and content['references']:
            self._add_references(content['references'])

        # Add acknowledgments
        if 'acknowledgments' in content:
            self._add_acknowledgments(content['acknowledgments'])

    def _generate_course_design(self, title: str, student_info: Dict[str, str],
                                content: Dict[str, Any], date: str):
        """Generate a course design report."""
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
        # Add Chinese abstract if provided
        if 'abstract_cn' in content:
            self._add_abstract_cn(content['abstract_cn'], content.get('keywords_cn', ''))

        # Add English abstract if provided
        if 'abstract_en' in content:
            self._add_abstract_en(content['abstract_en'], content.get('keywords_en', ''), title_en)

        # Add table of contents placeholder if there are sections
        if 'sections' in content and content['sections']:
            self._add_toc_placeholder()

        # Add sections based on content (treating sections as chapters for consistency)
        if 'sections' in content:
            self._add_chapters(content['sections'])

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
        run_inst.font.name = FONTS['simsun']
        run_inst.font.size = Pt(FONT_SIZES['xiaosi'])

        # Signature info
        self.doc.add_paragraph()
        p_sig1 = self.doc.add_paragraph()
        p_sig1.paragraph_format.line_spacing = 1.5
        run_sig1 = p_sig1.add_run("学位论文作者签名：____________")
        run_sig1.font.name = FONTS['simsun']
        run_sig1.font.size = Pt(FONT_SIZES['xiaosi'])

        p_sig2 = self.doc.add_paragraph()
        p_sig2.paragraph_format.line_spacing = 1.5
        run_sig2 = p_sig2.add_run("日期：____年____月____日")
        run_sig2.font.name = FONTS['simsun']
        run_sig2.font.size = Pt(FONT_SIZES['xiaosi'])

        # Template location
        self.doc.add_paragraph()
        p_template = self.doc.add_paragraph()
        p_template.paragraph_format.line_spacing = 1.5
        run_template = p_template.add_run("官方模板位置：resource/附件6：中南大学毕业论文（设计）模版.doc")
        run_template.font.name = FONTS['simsun']
        run_template.font.size = Pt(FONT_SIZES['xiaosi'])
        run_template.bold = True

        # Note in red
        p_note = self.doc.add_paragraph()
        p_note.paragraph_format.line_spacing = 1.5
        run_note = p_note.add_run("（请删除本页内容，替换为官方模板中的原创性声明页）")
        run_note.font.name = FONTS['simsun']
        run_note.font.size = Pt(FONT_SIZES['xiaosi'])
        run_note.font.color.rgb = RGBColor(255, 0, 0)

        # Add page break
        self.doc.add_page_break()

    def _add_page_numbering(self, section, is_front_matter=False):
        """为指定 section 添加页眉页脚。"""
        from docx.oxml import OxmlElement

        # 页脚
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        if is_front_matter:
            # 罗马数字页码
            self._insert_field(p, 'PAGE', '\\* ROMAN')
        else:
            # "第X页 共Y页"
            run = p.add_run('第')
            run.font.name = FONTS['simsun']
            run.font.size = Pt(FONT_SIZES['xiaowu'])
            self._insert_field(p, 'PAGE')
            run2 = p.add_run('页 共')
            run2.font.name = FONTS['simsun']
            run2.font.size = Pt(FONT_SIZES['xiaowu'])
            self._insert_field(p, 'NUMPAGES')
            run3 = p.add_run('页')
            run3.font.name = FONTS['simsun']
            run3.font.size = Pt(FONT_SIZES['xiaowu'])

        # 页眉
        header = section.header
        header.is_linked_to_previous = False
        p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        # 页眉内容：校徽校名靠左（占位），题目靠右
        run_left = p.add_run('中南大学')
        run_left.font.name = FONTS['simhei']
        run_left.font.size = Pt(FONT_SIZES['xiaowu'])

        # 用 tab stop 将题目推到右侧
        p.paragraph_format.tab_stops.add_tab_stop(
            section.page_width - section.left_margin - section.right_margin,
            alignment=2  # RIGHT
        )
        run_tab = p.add_run()
        run_tab.add_break()
        # 这里用制表符分隔
        p2 = header.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run_title = p2.add_run(self.content.get('_header_title', ''))
        run_title.font.name = FONTS['simhei']
        run_title.font.size = Pt(FONT_SIZES['xiaowu'])

    def _insert_field(self, paragraph, field_name, format_switch=''):
        """在段落中插入 Word 域代码。"""
        from docx.oxml import OxmlElement

        # begin
        fld_begin = OxmlElement('w:fldChar')
        fld_begin.set(qn('w:fldCharType'), 'begin')
        run1 = paragraph.add_run()
        run1._element.append(fld_begin)

        # instruction
        instr = OxmlElement('w:instrText')
        instr.set(qn('xml:space'), 'preserve')
        instr.text = f' {field_name} {format_switch} '.strip() + ' '
        run2 = paragraph.add_run()
        run2._element.append(instr)

        # separate
        fld_sep = OxmlElement('w:fldChar')
        fld_sep.set(qn('w:fldCharType'), 'separate')
        run_sep = paragraph.add_run()
        run_sep._element.append(fld_sep)

        # placeholder text
        run_placeholder = paragraph.add_run(' ')

        # end
        fld_end = OxmlElement('w:fldChar')
        fld_end.set(qn('w:fldCharType'), 'end')
        run3 = paragraph.add_run()
        run3._element.append(fld_end)

    def _add_table(self, table_data: list, caption: str = None, table_num: int = 1):
        """添加表格及表题。

        Args:
            table_data: 二维列表，第一行为表头
            caption: 表题文本
            table_num: 表序号
        """
        # 表题在表格上方
        if caption:
            p_caption = self.doc.add_paragraph()
            p_caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p_caption.add_run(f'表{table_num}  {caption}')
            run.font.name = FONTS['simhei']
            run.font.size = Pt(FONT_SIZES['wuhao'])
            rPr = run._element.get_or_add_rPr()
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is None:
                rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
                rPr.insert(0, rFonts)
            rFonts.set(qn('w:eastAsia'), FONTS['simhei'])

        rows = len(table_data)
        cols = len(table_data[0]) if table_data else 0
        table = self.doc.add_table(rows=rows, cols=cols)
        table.style = 'Table Grid'

        for i, row_data in enumerate(table_data):
            for j, cell_text in enumerate(row_data):
                cell = table.cell(i, j)
                cell.text = ''
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(str(cell_text))
                # 中文用宋体，英文用 Times New Roman
                run.font.name = FONTS['simsun']
                run.font.size = Pt(FONT_SIZES['wuhao'])
                # 设置东亚字体
                rPr = run._element.get_or_add_rPr()
                rFonts = rPr.find(qn('w:rFonts'))
                if rFonts is None:
                    rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
                    rPr.insert(0, rFonts)
                rFonts.set(qn('w:eastAsia'), FONTS['simsun'])

        # 表格后加空行
        self.doc.add_paragraph()

        return table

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
        run_inst.font.name = FONTS['simsun']
        run_inst.font.size = Pt(FONT_SIZES['xiaosi'])

        # Signature info
        self.doc.add_paragraph()
        p_sig1 = self.doc.add_paragraph()
        p_sig1.paragraph_format.line_spacing = 1.5
        run_sig1 = p_sig1.add_run("学位论文作者签名：____________")
        run_sig1.font.name = FONTS['simsun']
        run_sig1.font.size = Pt(FONT_SIZES['xiaosi'])

        p_sig2 = self.doc.add_paragraph()
        p_sig2.paragraph_format.line_spacing = 1.5
        run_sig2 = p_sig2.add_run("指导教师签名：____________")
        run_sig2.font.name = FONTS['simsun']
        run_sig2.font.size = Pt(FONT_SIZES['xiaosi'])

        p_sig3 = self.doc.add_paragraph()
        p_sig3.paragraph_format.line_spacing = 1.5
        run_sig3 = p_sig3.add_run("日期：____年____月____日")
        run_sig3.font.name = FONTS['simsun']
        run_sig3.font.size = Pt(FONT_SIZES['xiaosi'])

        # Authorization type
        p_type = self.doc.add_paragraph()
        p_type.paragraph_format.line_spacing = 1.5
        run_type = p_type.add_run("公开/延缓公开：（请在相应选项打√）")
        run_type.font.name = FONTS['simsun']
        run_type.font.size = Pt(FONT_SIZES['xiaosi'])

        # Template location
        self.doc.add_paragraph()
        p_template = self.doc.add_paragraph()
        p_template.paragraph_format.line_spacing = 1.5
        run_template = p_template.add_run("官方模板位置：resource/附件6：中南大学毕业论文（设计）模版.doc")
        run_template.font.name = FONTS['simsun']
        run_template.font.size = Pt(FONT_SIZES['xiaosi'])
        run_template.bold = True

        # Note in red
        p_note = self.doc.add_paragraph()
        p_note.paragraph_format.line_spacing = 1.5
        run_note = p_note.add_run("（请删除本页内容，替换为官方模板中的版权使用授权书页）")
        run_note.font.name = FONTS['simsun']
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
    parser.add_argument('--student', help='Student name (optional, only for graduation thesis declaration pages)')
    parser.add_argument('--student-id', help='Student ID (optional)')
    parser.add_argument('--major', help='Major and class (optional)')
    parser.add_argument('--instructor', help='Instructor name (optional)')
    parser.add_argument('--school', help='School/College name (optional)')
    parser.add_argument('--date', help='Submission date (default: current date)')
    parser.add_argument('--output', required=True, help='Output file path')
    parser.add_argument('--content', help='Path to JSON file containing report content')

    args = parser.parse_args()

    # Prepare student info (optional, only needed for graduation thesis declaration pages)
    student_info = {}
    if args.student:
        student_info['name'] = args.student
    if args.student_id:
        student_info['student_id'] = args.student_id
    if args.major:
        student_info['major'] = args.major
    if args.instructor:
        student_info['instructor'] = args.instructor
    if args.school:
        student_info['school'] = args.school

    # Load content from JSON file or use sample data
    if args.content:
        import json
        with open(args.content, 'r', encoding='utf-8') as f:
            content = json.load(f)
    else:
        # For demonstration, use sample content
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
        content=content,
        output_file=args.output,
        student_info=student_info if student_info else None,
        title_en=args.title_en,
        date=args.date
    )

    print(f"Report generated successfully: {output_path}")


if __name__ == '__main__':
    main()
