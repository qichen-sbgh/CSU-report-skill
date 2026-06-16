# 表格样式参考

> 每种样式提供完整的可运行函数，可直接复制使用。

## 1. 学术表格

### 样式描述
- 表头：浅灰底色 #D9E2F3，黑体加粗五号
- 数据行：斑马纹（白色 / #F2F2F2 交替）
- 外边框：1.5pt 实线
- 内边框：0.5pt 实线
- 表题在表格上方，黑体五号居中

### 完整代码模板

```python
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement


def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    """设置单元格边框。每个参数为 dict: {'sz', 'val', 'color', 'space'}"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    # 移除已有边框设置
    existing = tcPr.find(qn('w:tcBorders'))
    if existing is not None:
        tcPr.remove(existing)
    tcBorders = OxmlElement('w:tcBorders')
    for edge_name, attrs in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if attrs is None:
            continue
        element = OxmlElement(f'w:{edge_name}')
        for key, val in attrs.items():
            element.set(qn(f'w:{key}'), val)
        tcBorders.append(element)
    tcPr.append(tcBorders)


def set_cell_shading(cell, color):
    """设置单元格底色。color 如 'D9E2F3'。"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    existing = tcPr.find(qn('w:shd'))
    if existing is not None:
        tcPr.remove(existing)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color)
    shd.set(qn('w:val'), 'clear')
    tcPr.append(shd)


def set_run_font(run, cn_font='SimSun', en_font='Times New Roman', size=10.5, bold=False):
    """统一设置 run 字体。"""
    run.font.name = en_font
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), cn_font)


def add_academic_table(doc, data, caption=None, table_num=1):
    """添加学术风格表格。

    Args:
        doc: Document 对象
        data: 二维列表，第一行为表头
        caption: 表题文本
        table_num: 表序号
    Returns:
        table 对象
    """
    # 表题（表格上方）
    if caption:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f'表{table_num}  {caption}')
        set_run_font(run, cn_font='SimHei', size=10.5, bold=True)

    rows = len(data)
    cols = len(data[0]) if data else 0
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'

    # 边框样式
    thick_border = {'sz': '12', 'val': 'single', 'color': '000000', 'space': '0'}  # 1.5pt
    thin_border = {'sz': '4', 'val': 'single', 'color': '000000', 'space': '0'}    # 0.5pt

    for i, row_data in enumerate(data):
        for j, cell_text in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            # 字体
            if i == 0:
                # 表头：黑体加粗
                run = p.add_run(str(cell_text))
                set_run_font(run, cn_font='SimHei', size=10.5, bold=True)
                set_cell_shading(cell, 'D9E2F3')
            else:
                # 数据行：宋体
                run = p.add_run(str(cell_text))
                set_run_font(run, cn_font='SimSun', size=10.5)
                # 斑马纹
                if i % 2 == 0:
                    set_cell_shading(cell, 'F2F2F2')

            # 边框：外粗内细
            is_outer_top = (i == 0)
            is_outer_bottom = (i == rows - 1)
            is_outer_left = (j == 0)
            is_outer_right = (j == cols - 1)

            set_cell_border(
                cell,
                top=thick_border if is_outer_top else thin_border,
                bottom=thick_border if is_outer_bottom else thin_border,
                left=thick_border if is_outer_left else thin_border,
                right=thick_border if is_outer_right else thin_border,
            )

    # 表格后空行
    doc.add_paragraph()
    return table


# ===== 使用示例 =====
if __name__ == '__main__':
    doc = Document()
    data = [
        ['序号', '实验项目', '测量值', '标准值', '误差(%)'],
        ['1', '电阻测量', '998.5Ω', '1000Ω', '0.15'],
        ['2', '电压测量', '4.98V', '5.00V', '0.40'],
        ['3', '电流测量', '0.502A', '0.500A', '0.40'],
        ['4', '功率测量', '2.49W', '2.50W', '0.40'],
    ]
    add_academic_table(doc, data, caption='实验测量数据', table_num=1)
    doc.save('academic_table.docx')
```

---

## 2. 三线表

### 样式描述
- 仅顶线、表头下线、底线（无内边框）
- 适合学术论文正式数据展示
- 顶线和底线 1.5pt，表头下线 0.75pt

### 完整代码模板

```python
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement


def set_cell_border(cell, top=None, bottom=None, left=None, right=None):
    """设置单元格边框。"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    existing = tcPr.find(qn('w:tcBorders'))
    if existing is not None:
        tcPr.remove(existing)
    tcBorders = OxmlElement('w:tcBorders')
    for edge_name, attrs in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        if attrs is None:
            continue
        element = OxmlElement(f'w:{edge_name}')
        for key, val in attrs.items():
            element.set(qn(f'w:{key}'), val)
        tcBorders.append(element)
    tcPr.append(tcBorders)


def set_run_font(run, cn_font='SimSun', en_font='Times New Roman', size=10.5, bold=False):
    """设置 run 字体。"""
    run.font.name = en_font
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), cn_font)


def add_three_line_table(doc, data, caption=None, table_num=1):
    """添加三线表。

    Args:
        doc: Document 对象
        data: 二维列表，第一行为表头
        caption: 表题文本
        table_num: 表序号
    Returns:
        table 对象
    """
    # 表题
    if caption:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f'表{table_num}  {caption}')
        set_run_font(run, cn_font='SimHei', size=10.5, bold=True)

    rows = len(data)
    cols = len(data[0]) if data else 0
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'

    # 三线表边框定义
    thick = {'sz': '12', 'val': 'single', 'color': '000000', 'space': '0'}   # 1.5pt
    medium = {'sz': '6', 'val': 'single', 'color': '000000', 'space': '0'}   # 0.75pt
    none = {'sz': '0', 'val': 'none', 'color': 'auto', 'space': '0'}         # 无边框

    for i, row_data in enumerate(data):
        for j, cell_text in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            run = p.add_run(str(cell_text))
            if i == 0:
                set_run_font(run, cn_font='SimHei', size=10.5, bold=True)
            else:
                set_run_font(run, cn_font='SimSun', size=10.5)

            # 三线：顶行有上线，表头行有下线，末行有下线，其余无线
            top_border = thick if i == 0 else none
            bottom_border = medium if i == 0 else (thick if i == rows - 1 else none)

            set_cell_border(cell, top=top_border, bottom=bottom_border, left=none, right=none)

    doc.add_paragraph()
    return table


# ===== 使用示例 =====
if __name__ == '__main__':
    doc = Document()
    data = [
        ['材料', '弹性模量(GPa)', '屈服强度(MPa)', '延伸率(%)'],
        ['Q235钢', '210', '235', '26'],
        ['6061铝合金', '69', '276', '12'],
        ['TC4钛合金', '114', '880', '14'],
    ]
    add_three_line_table(doc, data, caption='材料力学性能参数', table_num=1)
    doc.save('three_line_table.docx')
```

---

## 3. 简洁表格

### 样式描述
- Word 默认 Table Grid 样式
- 适合简单数据列表
- 无需额外边框设置，开箱即用

### 完整代码模板

```python
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml


def set_run_font(run, cn_font='SimSun', en_font='Times New Roman', size=10.5, bold=False):
    """设置 run 字体。"""
    run.font.name = en_font
    run.font.size = Pt(size)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), cn_font)


def add_simple_table(doc, data, caption=None, table_num=1):
    """添加简洁表格（Table Grid 样式）。

    Args:
        doc: Document 对象
        data: 二维列表，第一行为表头
        caption: 表题文本
        table_num: 表序号
    Returns:
        table 对象
    """
    # 表题
    if caption:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f'表{table_num}  {caption}')
        set_run_font(run, cn_font='SimHei', size=10.5, bold=True)

    rows = len(data)
    cols = len(data[0]) if data else 0
    table = doc.add_table(rows=rows, cols=cols)
    table.style = 'Table Grid'

    for i, row_data in enumerate(data):
        for j, cell_text in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(str(cell_text))
            if i == 0:
                set_run_font(run, cn_font='SimHei', size=10.5, bold=True)
            else:
                set_run_font(run, cn_font='SimSun', size=10.5)

    doc.add_paragraph()
    return table


# ===== 使用示例 =====
if __name__ == '__main__':
    doc = Document()
    data = [
        ['编号', '名称', '数量', '单价(元)'],
        ['001', '电阻 10kΩ', '20', '0.5'],
        ['002', '电容 100μF', '10', '1.2'],
        ['003', 'LED 红色', '30', '0.3'],
    ]
    add_simple_table(doc, data, caption='实验材料清单', table_num=1)
    doc.save('simple_table.docx')
```
