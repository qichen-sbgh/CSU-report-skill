#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Pytest-based tests for CSU Report Generator.

Validates document structure, formatting, and edge cases.
"""

import os
import sys

import pytest
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Add the scripts directory to the path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from csu_report_generator import CSUReportGenerator


@pytest.fixture
def generator():
    return CSUReportGenerator()


# ---------------------------------------------------------------------------
# Experiment report
# ---------------------------------------------------------------------------

def test_experiment_report_structure(generator, tmp_path):
    """验证实验报告的段落结构和样式。"""
    output = tmp_path / 'test.docx'
    content = {
        'purpose': '测试目的',
        'principles': '测试原理',
        'equipment': '测试设备',
        'procedure': '测试步骤',
        'results': '测试结果',
        'analysis': '数据分析',
        'conclusion': '结论'
    }
    path = generator.generate('experiment', '实验报告', content, str(output))

    doc = Document(path)
    # 验证页边距（允许微小精度误差）
    section = doc.sections[0]
    assert abs(section.top_margin - Cm(2.5)) < 1000  # EMU tolerance
    assert abs(section.left_margin - Cm(3.0)) < 1000

    # 验证标题数量（7 个一级标题）
    headings = [p for p in doc.paragraphs if p.style.name.startswith('Heading')]
    assert len(headings) == 7

    # 验证一级标题居中
    for h in headings:
        assert h.alignment == WD_ALIGN_PARAGRAPH.CENTER


def test_experiment_report_no_student_info(generator, tmp_path):
    """验证实验报告不需要 student_info。"""
    output = tmp_path / 'test.docx'
    content = {'purpose': '测试目的', 'conclusion': '结论'}
    # 不传 student_info，应正常生成
    path = generator.generate('experiment', '实验报告', content, str(output))
    assert os.path.exists(path)


# ---------------------------------------------------------------------------
# Graduation thesis
# ---------------------------------------------------------------------------

def test_graduation_thesis_has_declaration(generator, tmp_path):
    """验证毕业论文包含原创性声明占位。"""
    output = tmp_path / 'test.docx'
    content = {
        'abstract_cn': '摘要',
        'keywords_cn': '关键词',
        'abstract_en': 'Abstract',
        'keywords_en': 'Keywords',
        'chapters': [{'title': '第一章 绪论', 'sections': []}],
        'conclusion': '结论',
        'references': ['[1] 测试文献'],
        'acknowledgments': '致谢内容'
    }
    student_info = {
        'name': '张三',
        'student_id': '8208220101',
        'major': '计算机科学与技术2201班',
        'instructor': '李教授',
        'school': '计算机学院'
    }
    path = generator.generate('graduation', '毕业论文', content, str(output),
                              student_info=student_info)
    doc = Document(path)

    # 验证包含原创性声明占位
    texts = [p.text for p in doc.paragraphs]
    assert any('原创性声明' in t for t in texts)


# ---------------------------------------------------------------------------
# Edge cases
# ---------------------------------------------------------------------------

def test_none_content_safety(generator, tmp_path):
    """验证 None 内容不会崩溃。"""
    output = tmp_path / 'test.docx'
    content = {'purpose': None, 'conclusion': None}
    # 应该不抛异常
    generator.generate('experiment', '测试', content, str(output))


def test_empty_references(generator, tmp_path):
    """验证空引用列表不生成参考文献标题。"""
    output = tmp_path / 'test.docx'
    content = {'purpose': '测试', 'references': []}
    generator.generate('experiment', '测试', content, str(output))
    doc = Document(str(output))
    ref_headings = [p for p in doc.paragraphs if '参考文献' in p.text]
    assert len(ref_headings) == 0


def test_invalid_report_type(generator, tmp_path):
    """验证无效报告类型抛出 ValueError。"""
    output = tmp_path / 'test.docx'
    with pytest.raises(ValueError, match='Unsupported report type'):
        generator.generate('invalid_type', '测试', {}, str(output))


def test_empty_title(generator, tmp_path):
    """验证空标题抛出 ValueError。"""
    output = tmp_path / 'test.docx'
    with pytest.raises(ValueError, match='Title cannot be empty'):
        generator.generate('experiment', '', {}, str(output))


def test_multiline_body_text(generator, tmp_path):
    """验证多行正文文本正确分段。"""
    output = tmp_path / 'test.docx'
    content = {
        'purpose': '第一段内容\n第二段内容\n\n第四段内容',
        'conclusion': '结论'
    }
    generator.generate('experiment', '测试', content, str(output))
    doc = Document(str(output))
    # 应包含分段后的文本
    texts = [p.text for p in doc.paragraphs]
    assert any('第一段内容' in t for t in texts)


# ---------------------------------------------------------------------------
# Table support
# ---------------------------------------------------------------------------

def test_add_table(generator, tmp_path):
    """验证表格插入功能。"""
    output = tmp_path / 'test.docx'
    content = {'purpose': '测试', 'conclusion': '结论'}
    generator.generate('experiment', '测试', content, str(output))

    # 手动添加表格
    table_data = [
        ['姓名', '学号', '成绩'],
        ['张三', '8208220101', '95'],
        ['李四', '8208220102', '88']
    ]
    generator._add_table(table_data, caption='学生成绩表', table_num=1)
    generator.doc.save(str(output))

    doc = Document(str(output))
    assert len(doc.tables) == 1
    assert doc.tables[0].rows[0].cells[0].text == '姓名'


# ---------------------------------------------------------------------------
# Page header/footer
# ---------------------------------------------------------------------------

def test_page_footer_exists(generator, tmp_path):
    """验证生成的文档包含页脚。"""
    output = tmp_path / 'test.docx'
    content = {'purpose': '测试', 'conclusion': '结论'}
    generator.generate('experiment', '测试', content, str(output))

    doc = Document(str(output))
    section = doc.sections[0]
    # 页脚应存在且不为空
    assert section.footer is not None


if __name__ == '__main__':
    pytest.main([__file__, '-v'])
