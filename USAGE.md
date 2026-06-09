# CSU Report Skill - Usage Guide

## Overview

This skill generates Word documents (.docx) that comply with Central South University (中南大学) academic formatting standards. It supports multiple report types including experiment reports, course reports, practice reports, graduation theses, and course design documents.

## Quick Start

### 1. Installation

Ensure you have Python 3.7+ and the required dependencies:

```bash
pip install python-docx
```

### 2. Using the Skill

#### Option A: Command Line Interface

```bash
python skills/csu-report/scripts/csu_report_generator.py \
  --type "experiment" \
  --title "实验报告标题" \
  --student "张三" \
  --student-id "8208220101" \
  --major "计算机科学与技术2201班" \
  --instructor "李教授" \
  --school "计算机学院" \
  --date "2026年6月" \
  --output "实验报告.docx"
```

#### Option B: Python API

```python
from skills.csu_report.scripts.csu_report_generator import CSUReportGenerator

generator = CSUReportGenerator()

generator.generate(
    report_type="experiment",
    title="Python程序设计实验",
    student_info={
        "name": "张三",
        "student_id": "8208220101",
        "major": "计算机科学与技术2201班",
        "instructor": "李教授",
        "school": "计算机学院"
    },
    content={
        "purpose": "掌握Python基本语法",
        "principles": "面向对象编程原理",
        "equipment": "计算机、Python 3.9",
        "procedure": "1. 安装Python\n2. 编写程序\n3. 运行测试",
        "results": "成功完成实验",
        "analysis": "程序运行正常",
        "conclusion": "掌握了Python基本语法"
    },
    output_file="实验报告.docx"
)
```

## Supported Report Types

| Type | Chinese Name | Description |
|------|--------------|-------------|
| `experiment` | 实验报告 | Lab experiment reports |
| `course` | 课程报告 | Course reports/papers |
| `practice` | 实践报告 | Practice/internship reports |
| `graduation` | 毕业论文 | Graduation thesis/design |
| `course-design` | 课程设计 | Course design projects |
| `custom` | 自定义 | Custom report with user-specified sections |

## Example Usage

### Experiment Report

```python
content = {
    "purpose": "实验目的",
    "principles": "实验原理",
    "equipment": "实验设备",
    "procedure": "实验步骤",
    "results": "实验结果",
    "analysis": "数据分析",
    "conclusion": "结论"
}
```

### Course Report

```python
content = {
    "abstract_cn": "中文摘要",
    "abstract_en": "English abstract",
    "keywords_cn": "关键词1；关键词2",
    "keywords_en": "keyword1; keyword2",
    "chapters": [
        {
            "title": "第一章 绪论",
            "sections": [
                {"title": "1.1 研究背景", "content": "..."},
                {"title": "1.2 研究意义", "content": "..."}
            ]
        }
    ],
    "references": [
        "[1] 作者. 标题[J]. 期刊, 年(期):页码."
    ],
    "acknowledgments": "致谢内容"
}
```

### Graduation Thesis

```python
content = {
    "abstract_cn": "中文摘要",
    "abstract_en": "English abstract",
    "keywords_cn": "关键词1；关键词2",
    "keywords_en": "keyword1; keyword2",
    "chapters": [
        {
            "title": "第一章 绪论",
            "sections": [
                {"title": "1.1 研究背景", "content": "..."},
                {"title": "1.2 研究目的", "content": "..."}
            ]
        },
        {
            "title": "第二章 相关技术",
            "sections": [
                {"title": "2.1 技术概述", "content": "..."}
            ]
        }
    ],
    "conclusion": "结论内容",
    "references": [
        "[1] 作者. 标题[J]. 期刊, 年(期):页码."
    ],
    "acknowledgments": "致谢内容"
}
```

## Formatting Standards

The generated documents follow CSU formatting standards:

- **Page Margins**: Top 2.5cm, Bottom 2.5cm, Left 3.0cm, Right 2.0cm
- **Line Spacing**: 1.5x
- **Cover Page**: CSU standard format with student information
- **Fonts**: SimHei (黑体), SimSun (宋体), KaiTi (楷体), Times New Roman
- **Font Sizes**: Vary by section (see formatting guide)

## File Structure

```
CSU-report-skill/
├── skills/
│   └── csu-report/
│       ├── SKILL.md                      # Main skill documentation
│       ├── README.md                     # Skill readme
│       ├── scripts/
│       │   ├── csu_report_generator.py   # Main generator script
│       │   ├── test_generator.py         # Test script
│       │   └── example_usage.py          # Usage examples
│       └── references/
│           └── formatting_guide.md       # Detailed formatting guide
├── resource/
│   ├── 附件6：中南大学毕业论文（设计）模版.doc
│   └── 附件7：中南大学毕业论文（设计）材料册封面.docx
└── USAGE.md                             # This file
```

## Troubleshooting

### Font Issues

If fonts are not displaying correctly:

1. Ensure SimHei, SimSun, and KaiTi fonts are installed
2. Check font names match exactly (case-sensitive)
3. On Windows, fonts should be in C:\Windows\Fonts

### Encoding Issues

If you encounter encoding errors:

1. Ensure Python files are saved with UTF-8 encoding
2. Add `# -*- coding: utf-8 -*-` at the top of Python files
3. Use `sys.stdout.reconfigure(encoding='utf-8')` for console output

### Page Number Issues

If page numbers are not showing:

1. Check section breaks in the document
2. Verify header/footer settings for each section
3. Ensure proper page break configuration

## Advanced Usage

### Custom Report Structure

For custom reports with specific sections:

```python
content = {
    "sections": [
        {
            "title": "自定义章节1",
            "content": "章节内容",
            "subsections": [
                {"title": "子章节1.1", "content": "子章节内容"}
            ]
        }
    ]
}
```

### Working with Existing Templates

If you have existing CSU templates:

1. Use the docx skill to edit templates directly
2. Convert .doc to .docx if needed
3. Unpack, edit XML, and repack

## References

- [CSU Official Website](https://www.csu.edu.cn/)
- [python-docx Documentation](https://python-docx.readthedocs.io/)
- Formatting Guide: `skills/csu-report/references/formatting_guide.md`

## Support

For issues or questions:

1. Check the formatting guide in `references/formatting_guide.md`
2. Review the main skill documentation in `SKILL.md`
3. Test with sample content first
4. Verify font installation and encoding settings
