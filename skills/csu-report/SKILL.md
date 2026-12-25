---
name: csu-report
description: "Use this skill whenever the user wants to create, generate, or format academic reports, lab reports, course reports, practice reports, or graduation theses that comply with Central South University (CSU) requirements. Triggers include: any mention of 'CSU report', '中南大学报告', '实验报告', '课程报告', '实践报告', '毕业论文', '课程设计', or requests to generate Word documents following CSU academic formatting standards. Also use when users need to format documents with CSU-specific cover pages, abstracts, table of contents, references, or when working with CSU templates. Do NOT use for general document creation that doesn't follow CSU standards."
---

# CSU Report Generation Skill

## Overview

This skill generates Word documents (.docx) that comply with Central South University (中南大学) academic formatting standards.

**核心方法：复制模板脚本 → 填充内容 → 执行生成 .docx**

模板 `templates/script_template.py` 已包含所有排版辅助函数和格式常量，你只需要修改 `main()` 函数填充具体内容。

## Supported Report Types

| Type | Chinese Name | Description |
|------|--------------|-------------|
| `experiment` | 实验报告 | Lab experiment reports |
| `course` | 课程报告 | Course reports/papers |
| `practice` | 实践报告 | Practice/internship reports |
| `graduation` | 毕业论文 | Graduation thesis/design |
| `course-design` | 课程设计 | Course design projects |
| `custom` | 自定义 | Custom report with user-specified sections |

---

## Workflow

### Step 1: Gather Information

Collect the following from the user:

**Required:**
- Report type (experiment/course/practice/graduation/course-design/custom)
- Title (Chinese and/or English)
- Submission date
- Main body content or outline

**Optional (only when user provides/requests):**
- Abstract (Chinese and English)
- References — 不要自动生成占位内容
- Acknowledgments — 不要默认包含
- Tables — 仅当用户提供数据时生成
- Figures/Charts — 仅当用户提供数据时生成

**封面个人信息可选：** 姓名、学号、专业班级、指导教师、学院只使用用户主动提供的信息，缺项留空，不复制模板中的原值。学号按字符串填写，保留前导零。

### Step 2: Copy Template Script

**必须以模板为起点，不要从零编写脚本。**

```bash
cp <skill_dir>/templates/script_template.py ./csu_report_<timestamp>.py
```

**脚本必须保存在用户的当前工作目录下，不要存到临时目录。** 生成的脚本是项目的一部分，方便后续迭代修改。

> `<skill_dir>` 指本 skill 的安装目录（即 `templates/` 所在的父目录）。

模板已包含：
- 所有必要的 import 语句
- 字号常量 `SIZES` 和字体常量 `FONTS`
- `create_report_document()` — 初始化文档，可自动加附件 7 样式的校徽封面
- `create_cover_document()` — 只生成单页封面
- `set_east_asian_font()` — 东亚字体设置（必须使用，否则中文显示异常）
- `set_run_font()` — 统一字体设置
- `add_heading_styled()` — CSU 规范标题（一级三号黑体居中，二级小四黑体，三级小四楷体）
- `add_body_text()` — 正文段落（小四宋体，首行缩进2字符，1.5倍行距）
- `add_figure()` — 图表嵌入（PNG 300DPI，图题黑体五号居中）
- `add_table_styled()` — 学术表格（表头浅灰底色+黑体，五号字）
- `add_code_block()` — 代码块（等宽字体+语法高亮+行号，支持 500+ 种语言）
- `add_page_numbering()` — 页眉页脚设置
- `set_academic_matplotlib_style()` — matplotlib 学术风格
- `main()` — 主流程骨架

### Step 3: Fill in Script Content

**只修改 `main()` 函数中的内容部分，不要重写辅助函数。**

在 `main()` 中按顺序填充以下内容：

#### 3.1 页面与封面

```python
fields = {'题目': 'AES 对称加密实验'}  # 其他字段：学生、学号、专业班级、指导教师、学院
doc = create_report_document(fields)
```

保留附件 7 的校徽、校名图、A4 版式和可编辑信息表。正文从下一页开始；若添加正文页眉页脚，使用 `add_page_numbering(doc.sections[-1], ...)`，不要改封面分节。

`题目` 同时是封面的居中主标题和信息表中的题目值。生成完整报告时，应传入具体题目，不要使用泛称或模板示例；只生成空白封面时才允许保留默认的“报告”标题。

旧项目中已经复制的生成脚本不会随 Skill 自动更新。需要重新生成时，用新版模板并保留原有 `main()` 的报告内容；只改现有 Word 封面时可直接补填 `题目`。

只要封面时用 `create_cover_document(fields)`。不需要封面，或要按附件 6 单独处理毕业论文题名页时，用 `create_report_document()`。

已有报告正文时，优先用 `csucli report fill <报告.docx> --fields <封面.json>` 补填，避免重新生成并覆盖报告内容。补填 `题目` 会同步更新附件 7 封面的主标题；只补填其他字段不会改标题。

#### 3.2 按报告类型填充章节（见下方"章节结构"一节）

#### 3.3 修改输出文件名

```python
output_path = '你的文件名.docx'  # ← 改为合适的中文文件名
doc.save(output_path)
```

### Step 4: Save and Execute Script

```bash
python <skill_dir>/scripts/run_report.py ./csu_report_<timestamp>.py
```

运行器从仓库根目录定位 `resource/附件7…docx`，不依赖执行目录。若仅安装了 skill 子目录，或直接运行复制后的脚本，请为 `create_report_document()` 或 `create_cover_document()` 传入附件 7 的绝对 `template_path`。

### Step 5: Deliver Result

1. 确认 .docx 文件已生成
2. 告知用户文件位置
3. **不要删除生成的脚本**，它保留在用户工作目录下供后续修改
4. 提醒用户：
   - 报告封面可在 Word 中继续编辑，未提供的信息留空
   - 毕业论文的原创性声明/授权书需从 `resource/附件6` 复制
   - 目录需在 Word 中插入（引用 → 目录 → 自动目录）

交付前渲染最终 `.docx`，实际核对封面主标题是具体题目（而非“报告”）、长标题没有遮挡或挤出单页、封面不带页脚、每个正文页页码递增、总页数相符。页脚保留可更新的 `PAGE` / `NUMPAGES` 域；仅在渲染确认后传入 `page_cache`（本节首页）和 `total_pages`（文档总页数）。同一节跨多页时各页共享一份缓存，不能把每页的页码都当成本节首页；需要不依赖域计算的固定视觉预览时，从验证后的文档导出 PDF。不要把未知页码写成看似真实的数字。

---

## CSU 格式规范（必须严格遵循）

### 页面设置

| 设置 | 值 |
|------|-----|
| 上边距 | 2.5 cm |
| 下边距 | 2.5 cm |
| 左边距 | 3.0 cm |
| 右边距 | 2.0 cm |
| 行距 | 1.5 倍 |
| 纸张 | A4 (210×297mm) |

### 字号对照表

| 中文名 | pt值 | python-docx Pt() |
|--------|------|------------------|
| 三号 | 16pt | `Pt(16)` |
| 小三 | 15pt | `Pt(15)` |
| 四号 | 14pt | `Pt(14)` |
| 小四 | 12pt | `Pt(12)` |
| 五号 | 10.5pt | `Pt(10.5)` |
| 小五 | 9pt | `Pt(9)` |

### 字体规范

| 元素 | 中文字体 | 英文字体 | 字号 | 格式 |
|------|----------|----------|------|------|
| 一级标题 | SimHei (黑体) | Times New Roman | 三号 16pt | 居中，前后各空一行 |
| 二级标题 | SimHei (黑体) | Times New Roman | 小四 12pt | 首行缩进2字符 |
| 三级标题 | KaiTi_GB2312 (楷体) | Times New Roman | 小四 12pt | 首行缩进2字符 |
| 正文 | SimSun (宋体) | Times New Roman | 小四 12pt | 首行缩进2字符，1.5倍行距 |
| 摘要标题 | SimHei (黑体) | Times New Roman | 三号 16pt | 居中，前后各空一行 |
| 摘要正文 | SimSun (宋体) | Times New Roman | 小四 12pt | 首行缩进2字符 |
| 关键词标签 | SimSun (宋体) | - | 小四 12pt | 加粗 |
| 参考文献 | KaiTi_GB2312 (楷体) | Times New Roman | 五号 10.5pt | 顶格书写 |
| 表题 | SimHei (黑体) | - | 五号 10.5pt | 表格上方居中 |
| 图题 | SimHei (黑体) | Times New Roman | 五号 10.5pt | 图片下方居中 |
| 页眉 | SimHei (黑体) | - | 小五 9pt | 靠右 |
| 页脚 | SimSun (宋体) | - | 小五 9pt | 居中 |

### 东亚字体设置（必须！）

python-docx 不直接支持中文字体，必须通过 XML 设置 `w:eastAsia`：

```python
def set_east_asian_font(run, font_name):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)
```

**每个 add_run() 后都要调用此函数设置东亚字体，否则中文会使用默认字体。**

### 页眉页脚规则

- 封面页：无页眉页脚
- 前言部分（摘要、目录）：页脚罗马数字页码 (I, II, III...)
- 正文部分：页脚"第X页 共Y页"（阿拉伯数字）
- 页眉：报告标题，SimHei 小五号，靠右

---

## 章节结构（按报告类型）

### 实验报告 (experiment)

```
报告封面（附件 7 样式）
一、实验目的
二、实验原理
三、实验设备与材料
四、实验步骤
五、实验结果
六、数据分析
七、结论
参考文献（可选，用户要求时才添加）
```

**标题使用中文数字编号（一、二、三...），一级标题。**

### 课程报告 (course)

```
报告封面（附件 7 样式）
中文摘要 + 关键词
英文摘要 + Key words
目录占位（红色提示，用户在 Word 中插入）
第一章 xxx
  1.1 xxx
  1.2 xxx
第二章 xxx
  2.1 xxx
  2.2 xxx
...
结论
参考文献（可选）
致谢（可选）
```

**章节标题使用"第X章"格式，二级标题使用"X.X"格式。**

### 实践报告 (practice)

```
报告封面（附件 7 样式）
一、实践概况
二、实践内容
三、实践成果
四、心得体会
参考文献（可选，用户要求时才添加）
```

**标题使用中文数字编号（一、二、三...），一级标题。**

### 毕业论文 (graduation)

```
论文题名页（按附件 6 处理）
原创性声明占位（红色提示，用户从 resource/附件6 复制）
使用授权书占位（红色提示，用户从 resource/附件6 复制）
--- 新分节，前言部分罗马页码 ---
中文摘要 + 关键词
英文摘要 + Key words
目录占位（红色提示）
--- 新分节，正文部分阿拉伯页码 ---
第1章 绪论
  1.1 研究背景
  1.2 研究意义
  1.3 国内外研究现状
第2章 相关技术
  2.1 xxx
  2.2 xxx
第3章 系统设计/实验方法
  3.1 xxx
  3.2 xxx
第4章 实验结果与分析
  4.1 xxx
  4.2 xxx
第5章 结论
参考文献（可选，用户提供内容时才添加）
致谢（可选，用户要求时才添加）
```

**章节标题使用"第X章"格式。毕业论文需要分节管理：前言部分用罗马页码，正文用阿拉伯页码。**

### 课程设计 (course-design)

```
报告封面（附件 7 样式）
一、设计任务
二、设计分析
三、设计实现
四、测试与结果
五、结论
参考文献（可选，用户要求时才添加）
```

---

## Important Rules

### 封面页
报告封面使用 `resource/附件7：中南大学毕业论文（设计）材料册封面.docx` 的版式，不将其用作毕业论文内页题名页。学院或课程提供了专用模板时，以该模板为准。

### 原创性声明/授权书（仅毕业论文）
不生成。用户从 `resource/附件6：中南大学毕业论文（设计）模版.doc` 复制。

### 可选部分
仅在用户明确要求时包含：
- **参考文献** — 不要自动生成占位内容
- **致谢** — 不要默认包含

### 图表
- 仅当用户提供具体数据时生成
- 使用 matplotlib，PNG 格式
- 图题：黑体五号居中，格式"图X  图题"

### 表格
- 表题在表格上方，黑体五号居中，格式"表X  表题"
- 使用 `add_table_styled()` 函数，支持三种样式：
  - `style='academic'`（默认）：学术表格，表头浅灰底色 + 斑马纹 + 外粗内细边框
  - `style='three-line'`：三线表，仅顶线/表头下线/底线，适合毕业论文
  - `style='simple'`：简洁表格，Word 默认 Table Grid 样式
- 已内置跨页保护（`cantSplit` + `keepNext`），表格行不会被拆分到两页

### 图表
- 使用 matplotlib 生成图表，PNG 格式
- 使用 `add_figure()` 函数嵌入 Word 文档（默认已配置基准参数，一般不需要改）
- 图题在图片下方，黑体五号居中，格式"图X  图题"
- 支持所有 matplotlib 图表类型：折线图、柱状图、散点图、饼图、箱线图、直方图、热力图、雷达图、3D图
- 图表样式使用 `set_academic_matplotlib_style()` 统一配置
- 配色方案：`ACADEMIC_COLORS = ['#2E5E8E', '#E8594F', '#4DAF4A', '#984EA3', '#FF7F00']`
- 已全局启用 `constrained_layout`，**不要调用 `plt.tight_layout()`**，两者冲突

#### 基准参数（经过实测调优，优先使用）

| 参数 | 基准值 | 说明 |
|------|--------|------|
| DPI | 500 | 保存分辨率，确保 Word 中清晰 |
| figsize | (6, 4) | 大多数单图的最佳画布 |
| 嵌入宽度 | 14cm | `add_figure()` 默认值 |
| 字号 | 标题14 / 坐标轴12 / 刻度图例10.5 | 针对 14cm 宽图片优化 |
| 线宽 | 1.5 | 折线/散点拟合线 |
| 配色 | ACADEMIC_COLORS | 蓝红绿紫橙 5 色 |

**使用方式：** 直接调用 `add_figure(doc, fig, caption='...')` 即可，DPI 和宽度已内置基准值。

**允许微调的场景：**
- 多子图/并排图：可适当增大 figsize，如 `(10, 4)` 或 `(8, 6)`
- 雷达图/极坐标图：figsize 可用 `(5, 5)` 保持正方形
- 3D 图：figsize 可用 `(7, 5)` 给 z 轴留空间

**不要随意修改的参数：** DPI（500）、嵌入宽度（14cm）、字号方案、线宽——这些是经过实测的最优组合。

### 代码块
- 使用 `add_code_block()` 函数插入带语法高亮的代码块
- 等宽字体 Courier New，五号 (10.5pt)，单倍行距
- 浅灰色背景 `#F5F5F5`，四周细边框 `#CCCCCC`
- 支持行号显示（默认开启）
- 自动显示语言标签（右上角）
- 语法高亮：关键字蓝色、字符串绿色、注释灰色、数字橙色
- 指定语言可获得更准确的高亮：`language='python'`、`language='c'` 等
- 代码块详细文档见 `references/code_styles.md`

---

## 深入参考（可选读取）

以下文件在需要特殊操作时参考，**正常流程不需要读取**：

- `references/formatting_guide.md` — 完整 CSU 格式规范原文（含段落间距规范）
- `references/docx_api_reference.md` — python-docx API 速查（表格合并、列表格式化、域代码等）
- `references/table_styles.md` — 学术表格、三线表、简洁表格的完整代码模板
- `references/code_styles.md` — 代码块样式参考（语法高亮、行号、完整代码模板）
- `references/matplotlib_styles.md` — matplotlib 学术风格配置 + 各类图表（折线/柱状/散点/饼图/箱线/直方/热力/雷达/3D）完整示例代码
- `examples/` — 各报告类型的完整示例脚本

## Dependencies

- Python 3.7+
- python-docx >= 0.8.11
- matplotlib >= 3.5.0（需要图表时）
- pygments >= 2.14.0（需要代码块时）
- Fonts: SimHei, SimSun, KaiTi GB2312, Times New Roman, Courier New
