---
name: csu-report
description: "Use this skill whenever the user wants to create, generate, or format academic reports, lab reports, course reports, practice reports, or graduation theses that comply with Central South University (CSU) requirements. Triggers include: any mention of 'CSU report', '中南大学报告', '实验报告', '课程报告', '实践报告', '毕业论文', '课程设计', or requests to generate Word documents following CSU academic formatting standards. Also use when users need to format documents with CSU-specific cover pages, abstracts, table of contents, references, or when working with CSU templates. Do NOT use for general document creation that doesn't follow CSU standards."
---

# CSU Report Generation Skill

## Overview

This skill generates Word documents (.docx) that comply with Central South University (中南大学) academic formatting standards. **The core approach is: LLM generates a complete Python script, then executes it to produce the .docx file.**

## Supported Report Types

| Type | Chinese Name | Description |
|------|--------------|-------------|
| `experiment` | 实验报告 | Lab experiment reports |
| `course` | 课程报告 | Course reports/papers |
| `practice` | 实践报告 | Practice/internship reports |
| `graduation` | 毕业论文 | Graduation thesis/design |
| `course-design` | 课程设计 | Course design projects |
| `custom` | 自定义 | Custom report with user-specified sections |

## Workflow

### Step 1: Gather Information

Collect the following from the user:

**Required for all reports:**
- Report type (experiment/course/practice/graduation/course-design/custom)
- Title (Chinese and/or English)
- Submission date

**Content information:**
- Abstract (Chinese and English, if applicable)
- Main body content or outline
- References（仅当用户主动提供时包含，不要自动生成占位内容）
- Acknowledgments（仅当用户主动要求时包含）
- Tables and figures（仅当用户提供数据时生成）

**注意：** 不需要收集学生个人信息（姓名、学号、专业班级、指导教师、学院），封面页不自动生成，用户会自行从官方模板复制。

### Step 2: Select Reference Materials

根据报告类型，读取以下参考资料：

**格式规范（所有报告通用）：**
- `references/formatting_guide.md` — CSU 格式规范（页面设置、字体、页眉页脚等）

**API 速查（生成脚本时参考）：**
- `references/docx_api_reference.md` — python-docx API 速查

**样式参考（需要表格或图表时参考）：**
- `references/table_styles.md` — 表格样式参考（学术表格、三线表、简洁表格）
- `references/matplotlib_styles.md` — matplotlib 学术风格配置（图表类型、配色、嵌入 Word）

**示例脚本（对应类型的完整示例）：**
- `examples/basic_experiment_report.py` — 实验报告示例
- `examples/course_report_with_charts.py` — 带图表的课程报告示例
- `examples/graduation_thesis.py` — 毕业论文示例
- `examples/practice_report.py` — 实践报告示例

**脚本模板：**
- `templates/script_template.py` — 脚本骨架（辅助函数和主流程框架）

### Step 3: Generate Python Script

基于参考资料和用户需求，生成一个完整的、可直接执行的 Python 脚本。

**脚本生成规则：**

1. **自包含**：脚本必须包含所有必要的导入语句和辅助函数，不依赖外部模块（除 python-docx 和 matplotlib）
2. **可直接执行**：`python script.py` 即可运行，无需额外参数
3. **遵循 CSU 规范**：字体、字号、间距、页眉页脚等严格遵循 `formatting_guide.md` 中的规范
4. **封面页不生成**：封面页由用户手动从官方模板复制，脚本中可添加红色占位提示
5. **东亚字体设置**：必须使用 XML 操作设置 `w:rFonts` 的 `w:eastAsia` 属性
6. **UTF-8 编码**：脚本文件使用 UTF-8 编码

**脚本结构要求：**

```python
#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""脚本说明"""

# 1. 导入
from docx import Document
# ...

# 2. 常量定义（字号、字体）
SIZES = {'三号': 16, '小四': 12, '五号': 10.5, ...}
FONTS = {'simhei': 'SimHei', 'simsun': 'SimSun', ...}

# 3. 辅助函数（set_east_asian_font, add_heading_styled, add_body_text, ...）

# 4. main() 主流程
def main():
    doc = Document()
    # 页面设置
    # 封面占位（可选）
    # 摘要（可选）
    # 目录占位（可选）
    # 正文章节
    # 表格/图表（如有数据）
    # 参考文献（可选）
    # 致谢（可选）
    doc.save('output.docx')

if __name__ == '__main__':
    main()
```

### Step 4: Save and Execute Script

1. 将生成的脚本保存到临时位置
2. 使用执行器运行脚本：

```bash
python scripts/run_report.py /path/to/generated_script.py [output_dir]
```

执行器功能：
- 超时保护（60秒）
- 捕获 stdout/stderr
- 自动识别新生成的 .docx 文件
- UTF-8 编码处理

### Step 5: Deliver Result

1. 确认脚本执行成功，.docx 文件已生成
2. 告知用户文件位置
3. 清理临时脚本文件
4. **提醒用户**：
   - 封面页需从官方模板复制填写
   - 毕业论文的原创性声明和授权书需从官方模板复制
   - 目录需在 Word 中插入（引用 → 目录 → 自动目录）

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
| Abstract title | SimHei (黑体) | Times New Roman | 三号 (16pt) |
| Abstract content | SimSun (宋体) | Times New Roman | 小四号 (12pt) |
| Body text | SimSun | Times New Roman | 小四号 (12pt) |
| Heading 1 | SimHei | Times New Roman | 三号 (16pt) |
| Heading 2 | SimHei | Times New Roman | 小四号 (12pt) |
| Heading 3 | KaiTi GB2312 | Times New Roman | 小四号 (12pt) |
| References | KaiTi GB2312 | Times New Roman | 五号 (10.5pt) |
| Table/Figure titles | SimHei | Times New Roman | 五号 (10.5pt) |

### Section Structure by Report Type

**Experiment Report (`experiment`):**
1. Experiment purpose
2. Experiment principles
3. Experiment equipment/materials
4. Experiment procedure
5. Experiment results
6. Data analysis
7. Conclusion
8. References（可选，用户主动要求时才添加）

**Course Report (`course`):**
1. Abstract (Chinese)
2. Abstract (English)
3. Table of Contents（占位，需在 Word 中插入）
4. Main body (multiple chapters)
5. Conclusion
6. References（可选，用户提供内容时才添加）
7. Acknowledgments（可选，用户主动要求时才添加）

**Practice Report (`practice`):**
1. Practice overview
2. Practice content
3. Practice results
4. Experience and reflections
5. References（可选，用户主动要求时才添加）

**Graduation Thesis (`graduation`):**
1. Cover page（不生成，用户手动复制）
2. Originality declaration ⚠️ 需从官方模板复制
3. Copyright authorization ⚠️ 需从官方模板复制
4. Abstract (Chinese)
5. Abstract (English)
6. Table of Contents（占位，需在 Word 中插入）
7. Main body (multiple chapters)
8. Conclusion
9. References（可选，用户提供内容时才添加）
10. Acknowledgments（可选，用户主动要求时才添加）
11. Appendices (if any)

**Course Design (`course-design`):**
1. Design task description
2. Design analysis
3. Design implementation
4. Testing and results
5. Conclusion
6. References（可选，用户主动要求时才添加）

## Important Rules

### Cover Page
封面页不自动生成。用户需自行从官方模板复制：
- `resource/附件7：中南大学毕业论文（设计）材料册封面.docx`

### Declaration & Authorization (Graduation Thesis Only)
原创性声明和版权授权书不自动生成，需从官方模板复制：
- `resource/附件6：中南大学毕业论文（设计）模版.doc`

### Optional Sections
以下部分仅在用户明确要求时才包含：
- **参考文献（References）** — 不要自动生成占位内容
- **致谢（Acknowledgments）** — 不要默认包含

### Charts and Figures
- 仅当用户提供具体数据时才生成图表
- 图表使用 matplotlib 生成，PNG 格式 300 DPI 嵌入 Word
- 图表风格遵循 `references/matplotlib_styles.md` 中的学术风格配置
- 图题格式：黑体五号居中，"图X  图题"

### Tables
- 表题在表格上方，黑体五号居中
- 表格样式参考 `references/table_styles.md`
- 学术表格推荐使用三线表或带斑纹的学术表格样式

## Header and Footer

- **Cover page**: No headers or footers
- **Front matter** (abstract, TOC): Roman numerals (I, II, III...)
- **Body text**: Arabic numerals ("第X页 共Y页")
- **Header**: Title in SimHei 小五号, aligned right

## Dependencies

- Python 3.7+
- python-docx: `pip install python-docx`
- matplotlib: `pip install matplotlib`（需要图表时）
- Fonts: SimHei, SimSun, KaiTi GB2312, Times New Roman

## References

- Formatting Guide: `references/formatting_guide.md`
- python-docx API: `references/docx_api_reference.md`
- Table Styles: `references/table_styles.md`
- Matplotlib Styles: `references/matplotlib_styles.md`
- Script Template: `templates/script_template.py`
- CSU Template: `resource/附件6：中南大学毕业论文（设计）模版.doc`
- CSU Cover: `resource/附件7：中南大学毕业论文（设计）材料册封面.docx`
