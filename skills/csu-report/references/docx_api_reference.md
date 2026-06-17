# python-docx API 速查

> 本文档覆盖 python-docx 常用操作，代码片段可直接复制运行。

## 1. 文档创建与保存

```python
from docx import Document

doc = Document()          # 创建空白文档
doc.save('output.docx')   # 保存文档
```

## 2. 页面设置

```python
from docx.shared import Cm

section = doc.sections[0]
section.page_width = Cm(21.0)       # A4 宽
section.page_height = Cm(29.7)      # A4 高
section.top_margin = Cm(2.5)
section.bottom_margin = Cm(2.5)
section.left_margin = Cm(3.0)
section.right_margin = Cm(2.0)
```

## 3. 段落操作

### 3.1 添加段落

```python
p = doc.add_paragraph('段落文本')
p = doc.add_heading('标题', level=1)   # 内置标题样式
doc.add_page_break()                    # 分页符
```

### 3.2 段落对齐

```python
from docx.enum.text import WD_ALIGN_PARAGRAPH

p.alignment = WD_ALIGN_PARAGRAPH.LEFT     # 左对齐
p.alignment = WD_ALIGN_PARAGRAPH.CENTER   # 居中
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT    # 右对齐
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY  # 两端对齐
```

### 3.3 段落格式

```python
from docx.shared import Pt

p.paragraph_format.first_line_indent = Pt(24)   # 首行缩进（24pt ≈ 2个汉字）
p.paragraph_format.line_spacing = 1.5            # 1.5倍行距
p.paragraph_format.space_before = Pt(12)         # 段前间距
p.paragraph_format.space_after = Pt(12)          # 段后间距
```

## 4. 文字样式（Run）

```python
run = p.add_run('文字内容')
run.font.name = 'SimSun'              # 西文字体
run.font.size = Pt(12)                # 字号
run.bold = True                       # 加粗
run.italic = True                     # 斜体
run.font.color.rgb = RGBColor(0, 0, 0)  # 字体颜色
```

### 4.1 东亚字体设置（关键！）

python-docx 不直接支持东亚字体，需通过 XML 操作：

```python
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

def set_east_asian_font(run, font_name):
    """设置 run 的东亚字体（中文）。"""
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)

# 使用
run = p.add_run('中文内容')
run.font.name = 'Times New Roman'     # 西文字体
set_east_asian_font(run, 'SimSun')    # 东亚字体设为宋体
```

## 5. 表格

### 5.1 创建表格

```python
table = doc.add_table(rows=3, cols=4)
table.style = 'Table Grid'    # 带边框的默认样式
```

### 5.2 单元格操作

```python
cell = table.cell(row, col)       # 按坐标取单元格
cell.text = '内容'                 # 设置文本

# 单元格内段落格式
p = cell.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run('内容')
run.font.size = Pt(10.5)
```

### 5.3 合并单元格

```python
cell_start = table.cell(0, 0)
cell_end = table.cell(1, 2)
cell_start.merge(cell_end)   # 合并 (0,0) 到 (1,2)
```

### 5.4 表格边框样式（XML 操作）

```python
from docx.oxml import OxmlElement

def set_cell_border(cell, **kwargs):
    """设置单元格边框。kwargs: top, bottom, left, right, insideH, insideV
    每个值为 dict: {'sz': '4', 'val': 'single', 'color': '000000', 'space': '0'}
    """
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for edge, attrs in kwargs.items():
        element = OxmlElement(f'w:{edge}')
        for key, val in attrs.items():
            element.set(qn(f'w:{key}'), val)
        tcBorders.append(element)
    tcPr.append(tcBorders)

# 使用示例：设置上边框为 1.5pt 黑色实线
set_cell_border(cell, top={'sz': '12', 'val': 'single', 'color': '000000', 'space': '0'})
```

## 6. 图片

```python
from docx.shared import Cm

# 从文件插入
doc.add_picture('chart.png', width=Cm(14))

# 从 BytesIO 插入（适合 matplotlib）
# 基准参数：DPI=500, 嵌入宽度=14cm
import io
buf = io.BytesIO()
fig.savefig(buf, format='png', dpi=500, bbox_inches='tight')
buf.seek(0)
doc.add_picture(buf, width=Cm(14))
```

## 7. 列表格式化

### 7.1 列表检测

模板的 `add_body_text()` 已内置列表检测，支持以下格式：

| 格式 | 示例 |
|------|------|
| 中文数字 | 一、二、三… |
| 带括号中文 | （一）（二）（三）… |
| 阿拉伯数字 | 1. / 1、/ (1) / （1） |
| 罗马数字 | I. II. III. / i. ii. iii. |
| 圆圈数字 | ① ② ③… |
| 项目符号 | - / • / · |

### 7.2 多级缩进

通过前导空格/制表符判断层级：

```python
text = """一、一级列表项
  1. 二级列表项（前导2空格）
    (1) 三级列表项（前导4空格）
  2. 又一个二级列表项
二、另一个一级列表项"""
add_body_text(doc, text)
```

### 7.3 手动设置列表格式

如需更精细控制，可直接操作段落格式：

```python
p = doc.add_paragraph()
p.paragraph_format.first_line_indent = Pt(0)    # 列表项无首行缩进
p.paragraph_format.left_indent = Pt(24)          # 左缩进2字符
p.paragraph_format.line_spacing = 1.5
run = p.add_run('1. 列表内容')
set_run_font(run, cn_font='SimSun', size=12)
```

## 8. 分节

```python
new_section = doc.add_section()   # 添加分节符

# 新节的页面设置可独立配置
new_section.page_width = Cm(21.0)
new_section.page_height = Cm(29.7)
new_section.top_margin = Cm(2.5)
new_section.bottom_margin = Cm(2.5)
new_section.left_margin = Cm(3.0)
new_section.right_margin = Cm(2.0)
```

## 9. 页眉页脚

### 9.1 基本设置

```python
section = doc.sections[0]

# 页眉
header = section.header
header.is_linked_to_previous = False   # 断开与前一节的链接
hp = header.paragraphs[0]
hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
hr = hp.add_run('页眉文字')
hr.font.size = Pt(9)

# 页脚
footer = section.footer
footer.is_linked_to_previous = False
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
```

### 9.2 插入 Word 域代码（页码）

```python
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def insert_field(paragraph, field_code):
    """在段落中插入 Word 域代码。"""
    # begin
    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    run1 = paragraph.add_run()
    run1._element.append(fld_begin)

    # instruction
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = f' {field_code} '
    run2 = paragraph.add_run()
    run2._element.append(instr)

    # separate
    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    run_sep = paragraph.add_run()
    run_sep._element.append(fld_sep)

    # placeholder
    paragraph.add_run(' ')

    # end
    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run3 = paragraph.add_run()
    run3._element.append(fld_end)

# 使用示例
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
insert_field(fp, 'PAGE')                        # 阿拉伯数字页码
# insert_field(fp, 'PAGE \\* ROMAN')            # 罗马数字页码
# insert_field(fp, 'NUMPAGES')                  # 总页数
```

## 10. 字号对照表

| 中文名 | 英文名 | pt值 |
|--------|--------|------|
| 初号 | chuhao | 42pt |
| 小初 | xiaochu | 36pt |
| 一号 | yihao | 26pt |
| 小一 | xiaoyi | 24pt |
| 二号 | erhao | 22pt |
| 小二 | xiaoer | 18pt |
| 三号 | sanhao | 16pt |
| 小三 | xiaosan | 15pt |
| 四号 | sihao | 14pt |
| 小四 | xiaosi | 12pt |
| 五号 | wuhao | 10.5pt |
| 小五 | xiaowu | 9pt |
| 六号 | liuhao | 7.5pt |
| 小六 | xiaoliu | 6.5pt |

## 11. 代码块操作

### 11.1 段落背景色

```python
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_paragraph_shading(paragraph, color):
    """设置段落背景色。color 如 'F5F5F5'。"""
    pPr = paragraph._element.get_or_add_pPr()
    existing = pPr.find(qn('w:shd'))
    if existing is not None:
        pPr.remove(existing)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color)
    shd.set(qn('w:val'), 'clear')
    pPr.append(shd)

# 使用
p = doc.add_paragraph('代码行')
set_paragraph_shading(p, 'F5F5F5')  # 浅灰背景
```

### 11.2 段落边框

```python
def set_paragraph_border(paragraph, top=False, bottom=False, left=False, right=False,
                         color='CCCCCC', sz='4'):
    """设置段落边框。sz 单位 1/8 pt，4 = 0.5pt。"""
    pPr = paragraph._element.get_or_add_pPr()
    existing = pPr.find(qn('w:pBdr'))
    if existing is not None:
        pPr.remove(existing)
    pBdr = OxmlElement('w:pBdr')
    attrs = {'sz': sz, 'val': 'single', 'color': color, 'space': '1'}
    for edge, enabled in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if not enabled:
            continue
        el = OxmlElement(f'w:{edge}')
        for k, v in attrs.items():
            el.set(qn(f'w:{k}'), v)
        pBdr.append(el)
    pPr.append(pBdr)

# 使用：仅上下边框
set_paragraph_border(p, top=True, bottom=True, color='CCCCCC', sz='4')
```

### 11.3 Run 字体颜色

```python
from docx.shared import RGBColor

run = p.add_run('蓝色文字')
run.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)  # 蓝色

run2 = p.add_run('灰色文字')
run2.font.color.rgb = RGBColor(0x80, 0x80, 0x80)  # 灰色
```

### 11.4 等宽字体设置

```python
# 代码块常用等宽字体
run = p.add_run('code here')
run.font.name = 'Courier New'           # 西文等宽字体
run.font.size = Pt(10.5)                # 五号
# 东亚字体仍需通过 XML 设置
set_east_asian_font(run, 'SimSun')
```
