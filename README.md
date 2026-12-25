# CSU Report Skill — 中南大学学术报告生成技能

> 生成符合中南大学格式规范的 Word 文档（.docx），支持实验报告、课程报告、实践报告、毕业论文、课程设计等类型。

[English Version](#english-version)

---

## 功能特性

- **多种报告类型** — 实验报告、课程报告、实践报告、毕业论文、课程设计、自定义报告
- **CSU 格式合规** — 严格遵循中南大学毕业论文（设计）格式规范
- **丰富的内容支持** — 正文、表格（学术表/三线表/简洁表）、图表（matplotlib）、代码块（语法高亮）
- **模板驱动** — 以 `templates/script_template.py` 为起点，填充内容即可生成文档
- **可编辑的带校徽封面** — 附件 7 已清空个人信息，保留原校徽和中英文校名图；未提供的字段留空

---

## 快速开始

### 环境要求

- Python 3.7+
- 依赖包：

```bash
pip install python-docx matplotlib pygments
```

### 字体要求

系统需安装以下字体（Windows 通常已自带）：

| 字体 | 用途 |
|------|------|
| SimHei（黑体） | 标题、封面 |
| 华文楷体 | 附件 7 封面填写栏 |
| SimSun（宋体） | 正文 |
| KaiTi_GB2312（楷体） | 三级标题、参考文献 |
| Times New Roman | 英文内容 |
| Courier New | 代码块 |

### 在 Claude Code 中使用

**自动触发：** 在对话中提及以下关键词时自动加载技能：

> `中南大学报告` `实验报告` `课程报告` `实践报告` `毕业论文` `课程设计` `CSU report`

**手动调用：** 输入 `/csu-report`

**示例对话：**

```
用户: 帮我生成一份中南大学的实验报告，标题是"Python程序设计实验"
Claude: [自动加载技能，收集信息，基于模板生成脚本，执行输出 .docx]
```

### 直接运行示例

```bash
# 生成两页示例：带校徽封面 + 单摆实验正文（演示数据）
python skills/csu-report/examples/branded_experiment_report.py

# 运行毕业论文示例
python skills/csu-report/examples/graduation_thesis.py
```

带校徽的示例生成 `CSU-Report-封面示例.docx`。毕业论文的内页题名页仍以附件 6 为准，不由材料册封面替代。

### CLI 集成

`skills/csu-report/scripts/report_cli.py` 供 `csucli report` 按路径引用。支持 `example --output-dir DIR`、`cover --output FILE [--fields JSON_FILE]`、`fill DOCUMENT --fields JSON_FILE [--output FILE]` 和 `generate SCRIPT --output-dir DIR`。`fill` 只更新给定的封面字段，默认原地编辑。标准输出为一行 JSON：成功返回 `schema_version: 1`、`ok: true` 和绝对路径数组 `files`；失败返回 `ok: false` 和错误代码 `error`，进程非零退出。Python 排版不需要 CSU 登录。

---

## 工作流程

技能的核心方法：**复制模板脚本 → 填充内容 → 执行生成 .docx**

```
1. 收集信息（报告类型、标题、内容）
2. 复制 templates/script_template.py 到工作目录
3. 只修改 main() 函数，填充具体内容
4. 执行脚本生成 .docx 文件
5. 检查封面字段；目录仍在 Word 中插入
```

### 脚本执行器

```bash
python skills/csu-report/scripts/run_report.py <脚本路径> [输出目录]
```

执行器为复制到其他目录的脚本定位仓库内的附件 7，捕获输出并检测新生成的 `.docx` 文件（默认超时 60 秒）。只运行可信的脚本。

使用 `create_report_document({'题目': '报告题目'})` 生成封面与正文分节。`题目` 同时显示为封面主标题和信息表中的题目；`csucli report fill` 补填 `题目` 时也同步更新两处。可选字段为 `学生`、`学号`、`专业班级`、`指导教师`、`学院`。不需要封面时用 `create_report_document()`；只要一页封面时用 `create_cover_document(fields)`。直接运行已复制的脚本时，可在函数调用中传入 `template_path` 指向附件 7。

---

## 支持的报告类型

| 类型代码 | 中文名称 | 章节结构 |
|----------|----------|----------|
| `experiment` | 实验报告 | 实验目的 → 原理 → 设备 → 步骤 → 结果 → 分析 → 结论 |
| `course` | 课程报告 | 中/英文摘要 → 目录 → 章节 → 结论 → 参考文献 → 致谢 |
| `practice` | 实践报告 | 实践概况 → 内容 → 成果 → 心得体会 |
| `graduation` | 毕业论文 | 声明 → 授权书 → 摘要 → 目录 → 章节 → 结论 → 参考文献 → 致谢 |
| `course-design` | 课程设计 | 设计任务 → 分析 → 实现 → 测试 → 结论 |
| `custom` | 自定义 | 用户自定义章节结构 |

---

## 格式规范

### 页面设置

| 设置 | 值 |
|------|-----|
| 上/下边距 | 2.5 cm |
| 左边距 | 3.0 cm |
| 右边距 | 2.0 cm |
| 纸张 | A4 (210×297mm) |
| 行距 | 1.5 倍 |

### 字号对照表

| 中文名 | pt值 | 用法 |
|--------|------|------|
| 三号 | 16pt | 一级标题、摘要标题 |
| 小三 | 15pt | 英文摘要标题 |
| 四号 | 14pt | — |
| 小四 | 12pt | 正文、二级/三级标题 |
| 五号 | 10.5pt | 参考文献、表题、图题、代码块 |
| 小五 | 9pt | 页眉、页脚 |

### 字体规范

| 元素 | 中文字体 | 英文字体 | 字号 |
|------|----------|----------|------|
| 一级标题 | SimHei (黑体) | Times New Roman | 三号 16pt，居中 |
| 二级标题 | SimHei (黑体) | Times New Roman | 小四 12pt，缩进 |
| 三级标题 | KaiTi_GB2312 (楷体) | Times New Roman | 小四 12pt，缩进 |
| 正文 | SimSun (宋体) | Times New Roman | 小四 12pt，缩进 |
| 参考文献 | KaiTi_GB2312 (楷体) | Times New Roman | 五号 10.5pt |
| 表题/图题 | SimHei (黑体) | — | 五号 10.5pt，居中 |
| 页眉 | SimHei (黑体) | — | 小五 9pt |
| 页脚 | SimSun (宋体) | — | 小五 9pt |

---

## 模板内置功能

`templates/script_template.py` 提供以下辅助函数，**不要修改这些函数**：

| 函数 | 说明 |
|------|------|
| `create_cover_document()` | 生成单页材料册样式封面 |
| `create_report_document()` | 初始化正文，可加独立封面分节 |
| `set_east_asian_font()` | 设置东亚字体（中文必须） |
| `set_run_font()` | 统一字体设置 |
| `add_heading_styled()` | CSU 规范标题（一级居中黑体，二级缩进黑体，三级缩进楷体） |
| `add_body_text()` | 正文段落（小四宋体，首行缩进，1.5 倍行距，自动识别列表项） |
| `add_abstract_cn()` / `add_abstract_en()` | 中/英文摘要 |
| `add_toc_placeholder()` | 目录占位（红色提示） |
| `add_figure()` | 图表嵌入（PNG 500DPI，14cm 宽） |
| `add_table_styled()` | 学术表格（支持 academic / three-line / simple 三种样式） |
| `add_code_block()` | 代码块（语法高亮 + 行号，支持 500+ 种语言） |
| `add_section_break()` | 分节并设置页眉页脚（毕业论文前言/正文分节） |
| `add_page_numbering()` | 页眉页脚设置（罗马/阿拉伯页码） |
| `set_academic_matplotlib_style()` | matplotlib 学术风格配置 |

### 图表基准参数

| 参数 | 基准值 | 说明 |
|------|--------|------|
| DPI | 500 | 保存分辨率 |
| figsize | (6, 4) | 大多数单图最佳画布 |
| 嵌入宽度 | 14cm | `add_figure()` 默认值 |
| 字号 | 标题14 / 坐标轴12 / 刻度图例10.5 | 针对 14cm 宽图片优化 |
| 配色 | `ACADEMIC_COLORS` | 蓝红绿紫橙 5 色 |

> 已全局启用 `constrained_layout`，**不要调用 `plt.tight_layout()`**。

---

## 项目结构

```
CSU-report-skill/
├── README.md                              ← 本文件
├── skills/csu-report/
│   ├── SKILL.md                           ← Claude Code 技能定义
│   ├── templates/
│   │   └── script_template.py             ← 脚本模板（核心）
│   ├── scripts/
│   │   └── run_report.py                  ← 脚本执行器
│   ├── examples/
│   │   ├── branded_experiment_report.py   ← 带校徽封面的实验报告示例
│   │   ├── basic_experiment_report.py     ← 实验报告示例
│   │   ├── graduation_thesis.py           ← 毕业论文示例
│   │   ├── course_report_with_charts.py   ← 课程报告（含图表）示例
│   │   └── practice_report.py             ← 实践报告示例
│   └── references/
│       ├── formatting_guide.md            ← CSU 格式规范原文
│       ├── docx_api_reference.md          ← python-docx API 速查
│       ├── table_styles.md                ← 表格样式参考
│       ├── code_styles.md                 ← 代码块样式参考
│       └── matplotlib_styles.md           ← matplotlib 图表参考
└── resource/
    ├── 附件6：中南大学毕业论文（设计）模版.doc
    └── 附件7：中南大学毕业论文（设计）材料册封面.docx
```

---

## 常见问题

### 字体显示不正确？

确保安装了 SimHei、SimSun、KaiTi_GB2312、Times New Roman。Windows 字体位于 `C:\Windows\Fonts`。

### 生成的文档格式错乱？

- 使用 Word 2016+ 或 WPS 打开
- 确保所有必需字体已安装
- 检查页面设置是否正确

### 如何生成目录？

1. 用 Word 打开生成的文档
2. 将光标定位到目录占位区域
3. 点击"引用 → 目录 → 自动目录"
4. 删除红色占位提示文字

### 如何添加自定义章节？

使用 `custom` 报告类型，在 `main()` 中自由组织 `add_heading_styled()` 和 `add_body_text()` 调用。

### 参考文献格式？

```
[1] 作者. 标题[J]. 期刊名, 年(期):起止页码.
[2] 作者. 书名[M]. 出版地: 出版社, 年.
[3] 作者. 标题[C]//论文集名. 出版地: 出版者, 年:起止页码.
```

详细格式参见 `references/formatting_guide.md`。

---

## English Version

# CSU Report Skill

A Claude Code skill for generating Word documents (.docx) that comply with Central South University (CSU) academic formatting standards.

### Features

- **Multiple report types** — experiment, course, practice, graduation thesis, course design, custom
- **CSU-compliant formatting** — fonts, margins, spacing, headings follow official guidelines
- **Rich content** — body text, tables (academic/three-line/simple), charts (matplotlib), code blocks (syntax highlighting)
- **Template-driven** — copy `templates/script_template.py`, fill in content, execute to generate .docx
- **Editable branded cover** — reuses the original CSU emblem and wordmark from the Attachment 7 materials cover; omitted fields stay blank

### Quick Start

**Prerequisites:** Python 3.7+, fonts (SimHei, SimSun, KaiTi_GB2312, Times New Roman, Courier New)

```bash
pip install python-docx matplotlib pygments
```

**Usage in Claude Code:** Mention keywords like "CSU report", "实验报告", "毕业论文", etc., or invoke `/csu-report` manually.

**Run examples directly:**

```bash
python skills/csu-report/examples/branded_experiment_report.py
python skills/csu-report/examples/graduation_thesis.py
```

### Workflow

1. Gather information (report type, title, content)
2. Copy `templates/script_template.py` to working directory
3. Fill in the `main()` function with actual content
4. Execute the script to generate .docx
5. Review the supplied cover fields and insert the TOC in Word. Use Attachment 6 for the thesis title page.

### Supported Report Types

| Code | Name | Structure |
|------|------|-----------|
| `experiment` | Experiment Report | Purpose → Principles → Equipment → Steps → Results → Analysis → Conclusion |
| `course` | Course Report | Abstract (CN/EN) → TOC → Chapters → Conclusion → References → Acknowledgments |
| `practice` | Practice Report | Overview → Content → Achievements → Reflections |
| `graduation` | Graduation Thesis | Declaration → Authorization → Abstract → TOC → Chapters → Conclusion → References → Acknowledgments |
| `course-design` | Course Design | Task → Analysis → Implementation → Testing → Conclusion |
| `custom` | Custom | User-defined structure |

### Formatting Standards

- **Page:** A4, margins 2.5/2.5/3.0/2.0 cm, 1.5× line spacing
- **Heading 1:** SimHei 16pt, centered
- **Heading 2:** SimHei 12pt, indented
- **Heading 3:** KaiTi 12pt, indented
- **Body:** SimSun 12pt, first-line indent 2 chars
- **References:** KaiTi 10.5pt
- **Tables/Figures:** SimHei 10.5pt, centered

### Built-in Helper Functions

The template provides: `set_east_asian_font()`, `set_run_font()`, `add_heading_styled()`, `add_body_text()`, `add_abstract_cn()`, `add_abstract_en()`, `add_toc_placeholder()`, `add_figure()`, `add_table_styled()`, `add_code_block()`, `add_section_break()`, `add_page_numbering()`, `set_academic_matplotlib_style()`

### Project Structure

```
CSU-report-skill/
├── README.md
├── skills/csu-report/
│   ├── SKILL.md                        # Skill definition for Claude Code
│   ├── templates/script_template.py    # Core template
│   ├── scripts/run_report.py           # Script executor
│   ├── examples/                       # Example scripts
│   └── references/                     # Formatting guides & API references
└── resource/                           # Official CSU templates
```

### FAQ

- **Fonts not displaying?** Install SimHei, SimSun, KaiTi_GB2312, Times New Roman.
- **Format issues?** Use Word 2016+ or WPS. Ensure fonts are installed.
- **How to generate TOC?** Open in Word → References → Table of Contents → Automatic Table.
- **Custom sections?** Use `custom` type and freely compose `add_heading_styled()` / `add_body_text()` calls.

### References

- [CSU Official Website](https://www.csu.edu.cn/)
- [python-docx Documentation](https://python-docx.readthedocs.io/)
- Formatting details: `skills/csu-report/references/formatting_guide.md`
