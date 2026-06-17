# matplotlib 学术风格配置

> 本文档提供 matplotlib 学术图表的完整配置方案，包含中文支持、配色、各类型图表示例。

## 1. 中文字体配置

```python
import matplotlib.pyplot as plt
import matplotlib

# 中文字体配置（优先级从高到低）
plt.rcParams['font.sans-serif'] = ['SimSun', 'SimHei', 'Microsoft YaHei']
plt.rcParams['axes.unicode_minus'] = False  # 解决负号显示问题

# 如需同时使用中英文不同字体，可在具体元素上单独设置：
# plt.title('标题', fontfamily='SimHei')
# plt.xlabel('X轴', fontfamily='SimSun')
```

## 2. 学术风格 RC 参数

```python
def set_academic_style():
    """设置 matplotlib 学术风格。

    基准参数（经过实测调优）：
    - DPI=500, figsize=(6,4), 嵌入宽度=14cm
    - 字号：标题14pt, 坐标轴12pt, 刻度/图例10.5pt
    - 线宽：1.5
    """
    plt.rcParams.update({
        # 字号：针对 14cm 宽图片优化
        'font.size': 12,               # 基础字号
        'axes.titlesize': 14,          # 标题
        'axes.labelsize': 12,          # 坐标轴标签
        'xtick.labelsize': 10.5,       # X轴刻度
        'ytick.labelsize': 10.5,       # Y轴刻度
        'legend.fontsize': 10.5,       # 图例
        'figure.titlesize': 14,        # figure 总标题

        # 布局：constrained_layout 自动调整子图间距，避免文字重叠
        # 注意：启用后不再需要手动调用 plt.tight_layout()
        'figure.constrained_layout.use': True,
        'figure.constrained_layout.h_pad': 0.04,
        'figure.constrained_layout.w_pad': 0.04,

        # 线宽
        'lines.linewidth': 1.5,
        'axes.linewidth': 0.8,

        # 背景与网格
        'figure.facecolor': 'white',
        'axes.facecolor': 'white',
        'axes.grid': True,
        'grid.color': '#CCCCCC',
        'grid.linestyle': '--',
        'grid.linewidth': 0.5,
        'grid.alpha': 0.7,

        # 刻度方向朝内
        'xtick.direction': 'in',
        'ytick.direction': 'in',

        # 图例边框
        'legend.framealpha': 0.8,
        'legend.edgecolor': '#CCCCCC',

        # 保存 DPI（基准值，不要随意降低）
        'savefig.dpi': 500,
        'savefig.bbox': 'tight',
    })
```

## 3. 配色方案

```python
# 学术蓝为主色的 5 色区分色板
ACADEMIC_COLORS = ['#2E5E8E', '#E8594F', '#4DAF4A', '#984EA3', '#FF7F00']
# 蓝、红、绿、紫、橙

# 渐变蓝（用于单系列图表）
BLUE_GRADIENT = ['#1A3A5C', '#2E5E8E', '#4A8BC2', '#7AB5E0', '#A8D4F0']

# 用法
colors = ACADEMIC_COLORS
for i, series in enumerate(data_series):
    plt.plot(x, series, color=colors[i % len(colors)], label=f'系列{i+1}')
```

## 4. 嵌入 Word 最佳实践

> **基准参数（经过实测调优）：** DPI=500, figsize=(6,4), 嵌入宽度=14cm, 字号标题14/坐标轴12/刻度图例10.5, 线宽1.5。
> 直接使用 `add_figure()` 即可（已内置基准值），特殊图表可微调 figsize。

```python
import io
from docx.shared import Cm

def save_figure_to_docx(fig, doc, caption=None, fig_num=1, width_cm=14):
    """将 matplotlib 图表嵌入 Word 文档。

    基准参数：DPI=500, figsize=(6,4), 嵌入宽度=14cm。

    Args:
        fig: matplotlib Figure 对象
        doc: python-docx Document 对象
        caption: 图题文本
        fig_num: 图序号
        width_cm: 图片宽度(cm)，默认14cm
    """
    from docx.oxml.ns import qn, nsdecls
    from docx.oxml import parse_xml
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt

    # 保存到 BytesIO（PNG 格式，500 DPI）
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=500, bbox_inches='tight')
    buf.seek(0)

    # 插入图片
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_img = p_img.add_run()
    run_img.add_picture(buf, width=Cm(width_cm))

    # 图题（图片下方，黑体五号居中，格式"图X  图题"）
    if caption:
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_cap = p_cap.add_run(f'图{fig_num}  {caption}')
        run_cap.font.name = 'Times New Roman'
        run_cap.font.size = Pt(10.5)
        rPr = run_cap._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rPr.insert(0, rFonts)
        rFonts.set(qn('w:eastAsia'), 'SimHei')

    # 图表后空行
    doc.add_paragraph()

    plt.close(fig)  # 释放内存
```

## 5. 各类型图表示例

### 5.1 折线图

```python
import matplotlib.pyplot as plt
import numpy as np

set_academic_style()

fig, ax = plt.subplots(figsize=(6, 4))
x = np.linspace(0, 10, 50)
for i, (label, func) in enumerate([
    ('y = sin(x)', np.sin),
    ('y = cos(x)', np.cos),
    ('y = sin(x)+cos(x)', lambda x: np.sin(x) + np.cos(x)),
]):
    ax.plot(x, func(x), color=ACADEMIC_COLORS[i], label=label)

ax.set_xlabel('X 轴')
ax.set_ylabel('Y 轴')
ax.set_title('三角函数曲线')
ax.legend()
plt.show()  # constrained_layout 已全局启用，不需要 tight_layout()
```

### 5.2 柱状图

```python
import matplotlib.pyplot as plt
import numpy as np

set_academic_style()

fig, ax = plt.subplots(figsize=(6, 4))
categories = ['实验组1', '实验组2', '实验组3', '实验组4', '对照组']
values = [85.2, 78.5, 92.1, 88.7, 72.3]
errors = [3.2, 4.1, 2.8, 3.5, 5.0]

bars = ax.bar(categories, values, color=ACADEMIC_COLORS[:5], edgecolor='black', linewidth=0.5)
ax.errorbar(categories, values, yerr=errors, fmt='none', ecolor='black', capsize=3)

ax.set_ylabel('测量值')
ax.set_title('各实验组测量结果对比')
ax.set_ylim(0, 100)
plt.show()
```

### 5.3 散点图

```python
import matplotlib.pyplot as plt
import numpy as np

set_academic_style()

fig, ax = plt.subplots(figsize=(6, 4))
np.random.seed(42)
x = np.random.randn(50) * 2 + 5
y = 0.8 * x + np.random.randn(50) * 1.5 + 2

ax.scatter(x, y, c=ACADEMIC_COLORS[0], alpha=0.7, s=40, edgecolors='white', linewidth=0.5)

# 拟合线
z = np.polyfit(x, y, 1)
p = np.poly1d(z)
x_line = np.linspace(min(x), max(x), 100)
ax.plot(x_line, p(x_line), color=ACADEMIC_COLORS[1], linestyle='--', linewidth=1.5, label=f'y={z[0]:.2f}x+{z[1]:.2f}')

ax.set_xlabel('变量 X')
ax.set_ylabel('变量 Y')
ax.set_title('散点图与线性拟合')
ax.legend()
plt.show()
```

### 5.4 饼图

```python
import matplotlib.pyplot as plt

set_academic_style()

fig, ax = plt.subplots(figsize=(6, 5))
labels = ['类别A', '类别B', '类别C', '类别D', '其他']
sizes = [35, 25, 20, 12, 8]
colors = ACADEMIC_COLORS[:5]
explode = (0.05, 0, 0, 0, 0)  # 突出第一块

wedges, texts, autotexts = ax.pie(sizes, explode=explode, labels=labels, colors=colors,
                                   autopct='%1.1f%%', shadow=False, startangle=90,
                                   textprops={'fontsize': 10.5})
for t in autotexts:
    t.set_fontsize(9)

ax.set_title('数据分布比例')
plt.show()
```

### 5.5 箱线图

```python
import matplotlib.pyplot as plt
import numpy as np

set_academic_style()

fig, ax = plt.subplots(figsize=(6, 4))
np.random.seed(42)
data = [
    np.random.normal(70, 10, 100),
    np.random.normal(75, 8, 100),
    np.random.normal(80, 12, 100),
    np.random.normal(68, 15, 100),
]

bp = ax.boxplot(data, labels=['方法A', '方法B', '方法C', '方法D'],
                patch_artist=True, widths=0.6)

for patch, color in zip(bp['boxes'], ACADEMIC_COLORS[:4]):
    patch.set_facecolor(color)
    patch.set_alpha(0.7)

ax.set_ylabel('准确率(%)')
ax.set_title('不同方法性能对比')
plt.show()
```

### 5.6 直方图

```python
import matplotlib.pyplot as plt
import numpy as np

set_academic_style()

fig, ax = plt.subplots(figsize=(6, 4))
np.random.seed(42)
data = np.random.normal(100, 15, 500)

ax.hist(data, bins=25, color=ACADEMIC_COLORS[0], edgecolor='white', linewidth=0.5, alpha=0.8)
ax.axvline(np.mean(data), color=ACADEMIC_COLORS[1], linestyle='--', linewidth=1.5, label=f'均值={np.mean(data):.1f}')

ax.set_xlabel('测量值')
ax.set_ylabel('频次')
ax.set_title('测量值分布直方图')
ax.legend()
plt.show()
```

### 5.7 热力图

```python
import matplotlib.pyplot as plt
import numpy as np

set_academic_style()

fig, ax = plt.subplots(figsize=(6, 5))
np.random.seed(42)
data = np.random.rand(6, 6)

im = ax.imshow(data, cmap='YlOrRd', aspect='auto')
cbar = plt.colorbar(im, ax=ax)
cbar.ax.tick_params(labelsize=9)

labels = ['特征1', '特征2', '特征3', '特征4', '特征5', '特征6']
ax.set_xticks(range(6))
ax.set_yticks(range(6))
ax.set_xticklabels(labels, fontsize=9, rotation=45, ha='right')
ax.set_yticklabels(labels, fontsize=9)

# 在格子中显示数值
for i in range(6):
    for j in range(6):
        ax.text(j, i, f'{data[i, j]:.2f}', ha='center', va='center', fontsize=9, color='black')

ax.set_title('特征相关性热力图')
plt.show()
```

### 5.8 雷达图

```python
import matplotlib.pyplot as plt
import numpy as np

set_academic_style()

categories = ['性能', '可靠性', '易用性', '扩展性', '成本']
N = len(categories)
angles = np.linspace(0, 2 * np.pi, N, endpoint=False).tolist()
angles += angles[:1]  # 闭合

fig, ax = plt.subplots(figsize=(5, 5), subplot_kw=dict(polar=True))

for i, (label, values) in enumerate([
    ('方案A', [8, 7, 9, 6, 7]),
    ('方案B', [6, 9, 7, 8, 5]),
]):
    values_closed = values + values[:1]
    ax.plot(angles, values_closed, color=ACADEMIC_COLORS[i], linewidth=1.5, label=label)
    ax.fill(angles, values_closed, color=ACADEMIC_COLORS[i], alpha=0.15)

ax.set_xticks(angles[:-1])
ax.set_xticklabels(categories, fontsize=10.5)
ax.set_ylim(0, 10)
ax.set_title('方案综合评估雷达图', pad=20)
ax.legend(loc='upper right', bbox_to_anchor=(1.3, 1.1))
plt.show()
```

### 5.9 3D 图

```python
import matplotlib.pyplot as plt
import numpy as np

set_academic_style()

fig = plt.figure(figsize=(7, 5))
ax = fig.add_subplot(111, projection='3d')

x = np.linspace(-5, 5, 50)
y = np.linspace(-5, 5, 50)
X, Y = np.meshgrid(x, y)
Z = np.sin(np.sqrt(X**2 + Y**2))

surf = ax.plot_surface(X, Y, Z, cmap='viridis', alpha=0.8, edgecolor='none')
fig.colorbar(surf, ax=ax, shrink=0.5, aspect=10)

ax.set_xlabel('X')
ax.set_ylabel('Y')
ax.set_zlabel('Z')
ax.set_title('三维曲面图')
plt.show()
```

## 6. 完整使用流程示例

```python
import matplotlib.pyplot as plt
import numpy as np
from docx import Document

# 1. 设置学术风格（已全局启用 constrained_layout，不需要 tight_layout）
set_academic_style()

# 2. 创建图表（基准 figsize=(6,4)）
fig, ax = plt.subplots(figsize=(6, 4))
x = np.linspace(0, 10, 50)
ax.plot(x, np.sin(x), color=ACADEMIC_COLORS[0], label='sin(x)')
ax.plot(x, np.cos(x), color=ACADEMIC_COLORS[1], label='cos(x)')
ax.set_xlabel('X')
ax.set_ylabel('Y')
ax.set_title('三角函数')
ax.legend()

# 3. 嵌入 Word（DPI=500, 宽度=14cm 已内置）
doc = Document()
save_figure_to_docx(fig, doc, caption='三角函数曲线', fig_num=1)
doc.save('report_with_chart.docx')
```

## 7. 布局注意事项

### constrained_layout vs tight_layout

- `constrained_layout` 已在 `set_academic_style()` 中全局启用
- **不要同时使用两者**，否则会产生冲突警告
- 如果某个图表需要禁用自动布局（极少数情况），可在创建 figure 时覆盖：
  ```python
  fig, ax = plt.subplots(figsize=(6, 4), constrained_layout=False)
  ```

### 何时需要微调

基准参数适用于大多数单图场景。以下情况可微调 **figsize**（DPI/字号/线宽一般不动）：

- **多子图/并排图**：增大 figsize，如 `(10, 4)` 或 `(8, 6)`
- **极坐标/雷达图**：用 `(5, 5)` 保持正方形，constrained_layout 支持有限时可手动 `fig.subplots_adjust()`
- **3D 图**：用 `(7, 5)` 给 z 轴留空间
- **多子图 + colorbar**：constrained_layout 能自动处理，但如需精确控制 colorbar 大小，可用 `fig.colorbar(im, ax=ax, shrink=0.8)`
- **超长刻度标签**：如果 X 轴是中文分类名且较长，建议旋转：`ax.set_xticklabels(labels, rotation=30, ha='right')`
