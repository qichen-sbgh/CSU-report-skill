# CSU Report Generation Skill

A Claude Code skill for generating academic reports that comply with Central South University (中南大学) formatting standards.

## Features

- **Multiple Report Types**: Supports experiment reports, course reports, practice reports, graduation theses, and course design documents
- **CSU Compliance**: Follows official CSU formatting guidelines for fonts, margins, spacing, and structure
- **Editable Cover Page**: Reuses the original CSU branding and layout from the Attachment 7 materials cover
- **Chinese & English Support**: Handles both Chinese and English content with proper font settings
- **Flexible Content**: Supports custom sections and content organization

## Supported Report Types

| Type | Chinese Name | Use Case |
|------|--------------|----------|
| `experiment` | 实验报告 | Lab experiment reports |
| `course` | 课程报告 | Course papers and reports |
| `practice` | 实践报告 | Internship/practice reports |
| `graduation` | 毕业论文 | Graduation thesis/design |
| `course-design` | 课程设计 | Course design projects |
| `custom` | 自定义 | Custom report structure |

## Installation

### Prerequisites

- Python 3.7+
- python-docx library

```bash
pip install python-docx
```

### Font Requirements

Ensure the following fonts are installed on your system:

- **SimHei** (黑体)
- **SimSun** (宋体)
- **KaiTi_GB2312** (楷体_GB2312)
- **Times New Roman**

## Usage

### Branded Experiment Report

From the repository root, install the dependencies and generate the working two-page example:

```bash
pip install -r requirements.txt
python skills/csu-report/examples/branded_experiment_report.py
```

To generate your own report, copy `templates/script_template.py`, edit `main()` with your fields and content, and run the copy through `scripts/run_report.py`. Omitted cover fields are left blank. Use Attachment 6 for a graduation thesis title page; Attachment 7 is the materials cover.

### Legacy Examples (Not Runnable)

The older examples below describe an API that is not present in this repository version. Use the template workflow above instead.

```bash
python scripts/csu_report_generator.py \
  --type "experiment" \
  --title "Python程序设计实验" \
  --student "张三" \
  --student-id "0000000000" \
  --major "计算机科学与技术2201班" \
  --instructor "李教授" \
  --school "示例学院" \
  --date "2026年6月" \
  --output "实验报告.docx"
```

### Python API

```python
from scripts.csu_report_generator import CSUReportGenerator

generator = CSUReportGenerator()

# Generate experiment report — no student_info needed
generator.generate(
    report_type="experiment",
    title="Python程序设计实验",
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

### Graduation Thesis Example

```python
generator.generate(
    report_type="graduation",
    title="基于深度学习的图像识别系统设计与实现",
    title_en="Design and Implementation of Image Recognition System Based on Deep Learning",
    student_info={
        "name": "张三",
        "student_id": "0000000000",
        "major": "计算机科学与技术2201班",
        "instructor": "李教授",
        "school": "示例学院"
    },
    content={
        "abstract_cn": "本文设计了一个基于深度学习的图像识别系统...",
        "abstract_en": "This paper designs an image recognition system based on deep learning...",
        "keywords_cn": "深度学习；图像识别；卷积神经网络",
        "keywords_en": "Deep Learning; Image Recognition; CNN",
        "chapters": [
            {
                "title": "第一章 绪论",
                "sections": [
                    {"title": "1.1 研究背景", "content": "..."},
                    {"title": "1.2 研究意义", "content": "..."}
                ]
            },
            {
                "title": "第二章 相关技术",
                "sections": [
                    {"title": "2.1 深度学习概述", "content": "..."},
                    {"title": "2.2 卷积神经网络", "content": "..."}
                ]
            }
        ],
        "conclusion": "本文成功设计并实现了基于深度学习的图像识别系统...",
        "references": [
            "[1] 张三. 深度学习研究[J]. 计算机学报, 2024(1):1-10.",
            "[2] Li W. Deep Learning[J]. Nature, 2015(521):436-444."
        ],
        "acknowledgments": "感谢导师的悉心指导..."
    },
    output_file="毕业论文.docx"
)
```

## Formatting Standards

### Page Setup
- **Margins**: Top 2.5cm, Bottom 2.5cm, Left 3.0cm, Right 2.0cm
- **Paper Size**: A4 (210mm × 297mm)
- **Line Spacing**: 1.5x

### Font Specifications
- **Attachment 7 Cover Title**: SimHei, 36pt (layout retained from the template)
- **Abstract Title**: SimHei, 三号 (16pt)
- **Body Text**: SimSun (Chinese) / Times New Roman (English), 小四号 (12pt)
- **Headings**: SimHei, varying sizes based on level

### Section Structure

Each report type has a specific structure:

**Experiment Report:**
1. Cover page
2. Experiment purpose
3. Experiment principles
4. Equipment and materials
5. Experiment procedure
6. Experiment results
7. Data analysis
8. Conclusion
9. References (if any)

**Graduation Thesis:**
1. Cover page
2. Originality declaration
3. Copyright authorization
4. Chinese abstract
5. English abstract
6. Table of contents (占位，需在 Word 中插入)
7. Main body chapters
8. Conclusion
9. References
10. Acknowledgments

## Working with Existing Templates

If you have existing CSU templates, use the docx skill's editing workflow:

1. Convert .doc to .docx:
   ```bash
   python scripts/office/soffice.py --headless --convert-to docx template.doc
   ```

2. Unpack the template:
   ```bash
   python scripts/office/unpack.py template.docx unpacked/
   ```

3. Edit the XML content

4. Repack:
   ```bash
   python scripts/office/pack.py unpacked/ output.docx --original template.docx
   ```

## File Structure

```
CSU-report-skill/
├── resource/                             # CSU templates
│   ├── 附件6：中南大学毕业论文（设计）模版.doc
│   └── 附件7：中南大学毕业论文（设计）材料册封面.docx
├── skills/
│   └── csu-report/
│       ├── SKILL.md                      # Main skill documentation
│       ├── README.md                     # This file
│       ├── scripts/
│       │   └── csu_report_generator.py   # Main Python script
│       └── references/
│           └── formatting_guide.md       # Detailed formatting guide
└── 使用说明.md                           # User guide
```

## Troubleshooting

### Font Issues
- Ensure all required fonts are installed
- Check font names match exactly (case-sensitive)

### Page Number Issues
- Verify section breaks are properly configured
- Check header/footer settings for each section

### Table of Contents
- 标题已使用 Word 内置标题样式（Heading 1/2/3），打开文档后可直接使用 Word 自动生成目录
- 在目录占位区域，点击"引用 → 目录 → 自动目录"即可生成带页码的目录
- 生成后请删除红色占位提示文字
- 如需更新目录页码，右键目录选择"更新域"

### Encoding Issues
- Ensure all text files are saved with UTF-8 encoding
- Check Python script encoding declarations

## Contributing

To improve this skill:

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test with various report types
5. Submit a pull request

## License

This skill is provided for educational purposes. Please respect CSU's formatting guidelines and academic integrity policies.

## References

- [CSU Official Website](https://www.csu.edu.cn/)
- [CSU Academic Affairs Office](https://jwc.csu.edu.cn/)
- [python-docx Documentation](https://python-docx.readthedocs.io/)

## Support

For issues or questions:
1. Check the formatting guide in `references/formatting_guide.md`
2. Review the main skill documentation in `SKILL.md`
3. Test with sample content first
4. Verify font installation and encoding settings
