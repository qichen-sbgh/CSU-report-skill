---
name: csu-report
description: "Use this skill whenever the user wants to create, generate, or format academic reports, lab reports, course reports, practice reports, or graduation theses that comply with Central South University (CSU) requirements. Triggers include: any mention of 'CSU report', '中南大学报告', '实验报告', '课程报告', '实践报告', '毕业论文', '课程设计', or requests to generate Word documents following CSU academic formatting standards. Also use when users need to format documents with CSU-specific cover pages, abstracts, table of contents, references, or when working with CSU templates. Do NOT use for general document creation that doesn't follow CSU standards."
---

# CSU Report Generation Skill

## Overview

This skill generates Word documents (.docx) that comply with Central South University (中南大学) academic formatting standards. It supports multiple report types including experiment reports, course reports, practice reports, graduation theses, and course design documents.

## Supported Report Types

| Type | Chinese Name | Description |
|------|--------------|-------------|
| `experiment` | 实验报告 | Lab experiment reports |
| `course` | 课程报告 | Course reports/papers |
| `practice` | 实践报告 | Practice/internship reports |
| `graduation` | 毕业论文 | Graduation thesis/design |
| `course-design` | 课程设计 | Course design projects |
| `custom` | 自定义 | Custom report with user-specified sections |

## Quick Start

### Step 1: Check for Existing Templates

Before generating a new document, check if the user has existing CSU templates:

```bash
# Check for templates in common locations
ls -la ~/Documents/*.docx 2>/dev/null | grep -i "中南\|CSU\|模板"
ls -la ~/Desktop/*.docx 2>/dev/null | grep -i "中南\|CSU\|模板"
```

If templates exist, use the existing docx skill to edit them rather than creating from scratch.

### Step 2: Gather Information

Collect the following information from the user:

**Required for all reports:**
- Report type (experiment/course/practice/graduation/course-design/custom)
- Title (Chinese and/or English)
- Student name
- Student ID
- Major and class
- Instructor name
- School/College name
- Submission date

**Content information:**
- Abstract (Chinese and English)
- Main body content or outline
- References（仅当用户主动提供时包含，不要自动生成占位内容）
- Acknowledgments（仅当用户主动要求时包含）

### Step 3: Generate the Document

Use the Python script to generate the document:

```bash
python scripts/generate_csu_report.py \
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

## Important: Manual Copy Required

The following sections are **NOT auto-generated**. The script will create placeholder pages with red notes. The user must manually copy the real content from official CSU templates:

1. **封面页（Cover Page）** — 使用 `resource/附件7：中南大学毕业论文（设计）材料册封面.docx`
2. **原创性声明（Originality Declaration）** — 使用 `resource/附件6：中南大学毕业论文（设计）模版.doc`
3. **使用授权书（Copyright Authorization）** — 使用 `resource/附件6：中南大学毕业论文（设计）模版.doc`

When generating reports, inform the user that these pages are placeholders and they need to:
1. Open the official template file
2. Copy the corresponding page
3. Fill in their information
4. Replace the placeholder page in the generated document

## Important: Optional Sections — Ask Before Including

The following sections should **NOT be automatically included**. Only generate them when the user explicitly requests:

- **参考文献（References）** — 实验报告、实践报告等通常不需要参考文献。毕业论文、课程报告等如用户未提供参考文献内容，也不应自动生成占位内容。
- **致谢（Acknowledgments）** — 不是所有报告类型都需要致谢。仅在用户主动要求时生成。

**When the user does not mention references or acknowledgments, do NOT ask about them and do NOT include empty placeholder sections.** Simply omit them from the generated document.

## Formatting Standards

### Page Setup

| Setting | Value |
|---------|-------|
| Top margin | 2.5 cm |
| Bottom margin | 2.5 cm |
| Left margin | 3.0 cm |
| Right margin | 2.0 cm |
| Line spacing | 1.5x |

### Font Specifications

| Element | Chinese Font | English Font | Size |
|---------|--------------|--------------|------|
| Cover title | SimHei (黑体) | - | 45pt |
| Cover fields | KaiTi GB2312 | - | 小二号 (18pt) |
| Cover labels | SimHei | - | 小二号 (18pt) |
| Abstract title | SimHei | Times New Roman | 三号 (16pt) |
| Abstract content | SimSun (宋体) | Times New Roman | 小四号 (12pt) |
| Body text | SimSun | Times New Roman | 小四号 (12pt) |
| Heading 1 | SimHei | Times New Roman | 三号 (16pt) |
| Heading 2 | SimHei | Times New Roman | 小四号 (12pt) |
| Heading 3 | KaiTi GB2312 | Times New Roman | 小四号 (12pt) |
| References | KaiTi GB2312 | Times New Roman | 五号 (10.5pt) |
| Table/Figure titles | SimHei | Times New Roman | 五号 (10.5pt) |

### Section Structure by Report Type

**Experiment Report (`experiment`):**
1. Cover page ⚠️ 需从官方模板复制
2. Experiment purpose
3. Experiment principles
4. Experiment equipment/materials
5. Experiment procedure
6. Experiment results
7. Data analysis
8. Conclusion
9. References（可选，用户主动要求时才添加）

**Course Report (`course`):**
1. Cover page ⚠️ 需从官方模板复制
2. Abstract (Chinese)
3. Abstract (English)
4. Main body (multiple chapters)
5. Conclusion
6. References（可选，用户提供内容时才添加）
7. Acknowledgments（可选，用户主动要求时才添加）

**Practice Report (`practice`):**
1. Cover page ⚠️ 需从官方模板复制
2. Practice overview
3. Practice content
4. Practice results
5. Experience and reflections
6. References（可选，用户主动要求时才添加）

**Graduation Thesis (`graduation`):**
1. Cover page ⚠️ 需从官方模板复制
2. Originality declaration ⚠️ 需从官方模板复制
3. Copyright authorization ⚠️ 需从官方模板复制
4. Abstract (Chinese)
5. Abstract (English)
6. Main body (multiple chapters)
7. Conclusion
8. References（可选，用户提供内容时才添加）
9. Acknowledgments（可选，用户主动要求时才添加）
10. Appendices (if any)

**Course Design (`course-design`):**
1. Cover page ⚠️ 需从官方模板复制
2. Design task description
3. Design analysis
4. Design implementation
5. Testing and results
6. Conclusion
7. References（可选，用户主动要求时才添加）

## Using the Python Script

### Basic Usage

```python
from scripts.csu_report_generator import CSUReportGenerator

# Create generator
generator = CSUReportGenerator()

# Generate experiment report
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

### Advanced Usage with Custom Content

```python
generator.generate(
    report_type="graduation",
    title="基于深度学习的图像识别系统设计与实现",
    title_en="Design and Implementation of Image Recognition System Based on Deep Learning",
    student_info={...},
    content={
        "abstract_cn": "本文设计了一个基于深度学习的图像识别系统...",
        "abstract_en": "This paper designs an image recognition system based on deep learning...",
        "keywords_cn": "深度学习；图像识别；卷积神经网络",
        "keywords_en": "Deep Learning; Image Recognition; CNN",
        "chapters": [
            {
                "title": "绪论",
                "sections": [
                    {"title": "研究背景", "content": "..."},
                    {"title": "研究意义", "content": "..."}
                ]
            },
            {
                "title": "相关技术",
                "sections": [
                    {"title": "深度学习概述", "content": "..."},
                    {"title": "卷积神经网络", "content": "..."}
                ]
            }
        ],
        "references": [
            "[1] 张三. 深度学习研究[J]. 计算机学报, 2024(1):1-10.",
            "[2] Li W. Deep Learning[J]. Nature, 2015(521):436-444."
        ]
    },
    output_file="毕业论文.docx"
)
```

## Working with Existing Templates

If the user has existing CSU templates (e.g., `附件6：中南大学毕业论文（设计）模版.doc`), use the docx skill's editing workflow:

1. Convert .doc to .docx if needed:
   ```bash
   python scripts/office/soffice.py --headless --convert-to docx template.doc
   ```

2. Unpack the template:
   ```bash
   python scripts/office/unpack.py template.docx unpacked/
   ```

3. Edit the XML to fill in content

4. Repack:
   ```bash
   python scripts/office/pack.py unpacked/ output.docx --original template.docx
   ```

## Cover Page, Declaration & Authorization

**These pages are NOT auto-generated.** The script creates placeholder pages with red notes indicating where to find the official templates and what information to fill in.

Users must manually:
1. Open the official CSU template file
2. Copy the corresponding page (cover / originality declaration / copyright authorization)
3. Fill in their personal information
4. Replace the placeholder page in the generated document

Official template locations:
- **封面页**: `resource/附件7：中南大学毕业论文（设计）材料册封面.docx`
- **原创性声明 / 使用授权书**: `resource/附件6：中南大学毕业论文（设计）模版.doc`

## Header and Footer Rules

- **Cover page**: No headers or footers
- **Front matter** (abstract, TOC): Roman numerals (I, II, III...)
- **Body text**: Arabic numerals (1, 2, 3...)
- **Header**: Report title in SimHei 小五号, school logo on left, title on right

## Common Pitfalls

1. **Font installation**: Ensure SimHei, SimSun, and KaiTi fonts are installed
2. **Encoding**: Use UTF-8 for all Chinese text
3. **Line spacing**: Always set to 1.5x line spacing
4. **Margins**: Follow the exact margin specifications
5. **Page breaks**: Each chapter should start on a new page
6. **References**: Use bracket notation [1], [2] with superscript
7. **封面页/声明/授权书**: 不要尝试程序生成这些页面，它们需要从官方模板手动复制
8. **参考文献/致谢**: 不要默认包含这些部分，除非用户明确要求

## Dependencies

- Python 3.7+
- python-docx: `pip install python-docx`
- Fonts: SimHei, SimSun, KaiTi GB2312, Times New Roman

## Troubleshooting

**Issue: Fonts not displaying correctly**
- Install required Chinese fonts
- Check font names in the script match installed fonts

**Issue: Page numbers not showing**
- Ensure sections are properly configured
- Check header/footer settings for each section

**Issue: Table of Contents not generating**
- Use Word's built-in TOC generation after document creation
- Or manually create TOC with proper formatting

## References

- CSU Template: `resource/附件6：中南大学毕业论文（设计）模版.doc`
- CSU Cover: `resource/附件7：中南大学毕业论文（设计）材料册封面.docx`
- Formatting Guide: `references/formatting_guide.md`
