# 代码块样式参考

> 代码块功能基于 Pygments 语法高亮引擎，支持 500+ 种编程语言。

## 样式描述

- 等宽字体：Courier New，五号 (10.5pt)
- 浅灰色背景：`#F5F5F5`
- 四周细边框：`#CCCCCC`，0.5pt
- 行号：左侧灰色显示（可选）
- 语言标签：右上角小五号灰色（自动显示）
- 单倍行距，无首行缩进
- 语法高亮配色：

| Token 类型 | 颜色 | 示例 |
|------------|------|------|
| 关键字 | `#0000FF` 蓝色 | `def`, `class`, `if`, `return`, `import` |
| 内置函数/类型 | `#0080B0` 青蓝 | `print`, `range`, `len`, `int` |
| 函数名/类名 | `#7A3E00` 深棕 | `my_func`, `MyClass` |
| 字符串 | `#008000` 绿色 | `"hello"`, `'world'` |
| 注释 | `#808080` 灰色 | `# comment` |
| 数字 | `#FF6600` 橙色 | `42`, `3.14` |
| 装饰器 | `#BB0066` 紫红 | `@property` |

---

## 完整代码模板

```python
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement

from pygments import lex
from pygments.lexers import get_lexer_by_name, guess_lexer, TextLexer
from pygments.token import Token


# 字体常量
FONTS = {
    'simhei': 'SimHei',
    'simsun': 'SimSun',
    'mono': 'Courier New',
}

SIZES = {'五号': 10.5, '小五': 9}


def set_east_asian_font(run, font_name):
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


# 语法高亮配色
CODE_COLORS = {
    Token.Keyword:          RGBColor(0x00, 0x00, 0xFF),
    Token.Keyword.Constant: RGBColor(0x00, 0x00, 0xFF),
    Token.Keyword.Namespace:RGBColor(0x00, 0x00, 0xFF),
    Token.Name.Builtin:     RGBColor(0x00, 0x80, 0xB0),
    Token.Name.Function:    RGBColor(0x7A, 0x3E, 0x00),
    Token.Name.Class:       RGBColor(0x7A, 0x3E, 0x00),
    Token.Name.Decorator:   RGBColor(0xBB, 0x00, 0x66),
    Token.Literal.String:   RGBColor(0x00, 0x80, 0x00),
    Token.Comment:          RGBColor(0x80, 0x80, 0x80),
    Token.Literal.Number:   RGBColor(0xFF, 0x66, 0x00),
    Token.Operator:         RGBColor(0x00, 0x00, 0x00),
    Token.Punctuation:      RGBColor(0x00, 0x00, 0x00),
    Token.Name:             RGBColor(0x00, 0x00, 0x00),
}
DEFAULT_CODE_COLOR = RGBColor(0x00, 0x00, 0x00)


def _set_paragraph_shading(paragraph, color):
    """设置段落背景色。"""
    pPr = paragraph._element.get_or_add_pPr()
    existing = pPr.find(qn('w:shd'))
    if existing is not None:
        pPr.remove(existing)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color)
    shd.set(qn('w:val'), 'clear')
    pPr.append(shd)


def _set_paragraph_border(paragraph, top=False, bottom=False, left=False, right=False,
                          color='CCCCCC', sz='4'):
    """设置段落边框。sz 单位 1/8 pt。"""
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


def _get_token_color(token_type):
    t = token_type
    while t is not Token:
        if t in CODE_COLORS:
            return CODE_COLORS[t]
        t = t.parent
    return DEFAULT_CODE_COLOR


def add_code_block(doc, code, language=None, show_line_numbers=True):
    """添加带语法高亮的代码块。

    Args:
        doc: Document 对象
        code: 代码文本
        language: 语言名（'python', 'c', 'java', 'javascript', 'sql', 'bash' 等）
        show_line_numbers: 是否显示行号
    """
    if not code:
        return
    code = code.rstrip('\n')

    # 选择 Lexer
    if language:
        try:
            lexer = get_lexer_by_name(language)
        except Exception:
            lexer = TextLexer()
    else:
        try:
            lexer = guess_lexer(code)
        except Exception:
            lexer = TextLexer()

    # 语言标签
    p_label = doc.add_paragraph()
    p_label.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_label.paragraph_format.space_after = Pt(0)
    p_label.paragraph_format.space_before = Pt(6)
    p_label.paragraph_format.line_spacing = 1.0
    r = p_label.add_run(lexer.name)
    r.font.name = FONTS['mono']
    r.font.size = Pt(SIZES['小五'])
    r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

    # 分词
    tokens = list(lex(code, lexer))

    # 按行组织
    lines_tokens = []
    current_line = []
    for tok_type, tok_text in tokens:
        color = _get_token_color(tok_type)
        parts = tok_text.split('\n')
        for i, part in enumerate(parts):
            if i > 0:
                lines_tokens.append(current_line)
                current_line = []
            if part:
                current_line.append((part, color))
    lines_tokens.append(current_line)

    total = len(lines_tokens)
    num_width = len(str(total))

    for idx, line_tokens in enumerate(lines_tokens):
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.left_indent = Pt(12)
        p.paragraph_format.right_indent = Pt(12)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

        _set_paragraph_shading(p, 'F5F5F5')
        _set_paragraph_border(p, top=(idx == 0), bottom=(idx == total - 1),
                              left=True, right=True, color='CCCCCC', sz='4')

        if show_line_numbers:
            num = str(idx + 1).rjust(num_width)
            rn = p.add_run(num + '  ')
            rn.font.name = FONTS['mono']
            rn.font.size = Pt(SIZES['五号'])
            rn.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)

        for text, color in line_tokens:
            run = p.add_run(text)
            run.font.name = FONTS['mono']
            run.font.size = Pt(SIZES['五号'])
            run.font.color.rgb = color
            set_east_asian_font(run, FONTS['simsun'])

        if not line_tokens:
            run = p.add_run(' ')
            run.font.name = FONTS['mono']
            run.font.size = Pt(SIZES['五号'])

    doc.add_paragraph()


# ===== 使用示例 =====
if __name__ == '__main__':
    doc = Document()

    # Python 代码
    code_py = '''import numpy as np

def calculate_mean(data):
    """计算均值"""
    return np.mean(data)

# 生成数据
data = np.random.normal(0, 1, 100)
print(f"均值: {calculate_mean(data):.4f}")'''

    add_code_block(doc, code_py, language='python')

    # C 代码
    code_c = '''#include <stdio.h>

int main() {
    int arr[] = {1, 2, 3, 4, 5};
    int sum = 0;
    for (int i = 0; i < 5; i++) {
        sum += arr[i];
    }
    printf("Sum = %d\\n", sum);
    return 0;
}'''

    add_code_block(doc, code_c, language='c', show_line_numbers=True)

    doc.save('code_block_demo.docx')
```

---

## 使用示例

### 基本用法

```python
code = '''def hello():
    print("Hello, World!")'''
add_code_block(doc, code, language='python')
```

### 指定语言和行号

```python
code = '''#include <stdio.h>
int main() {
    printf("Hello\\n");
    return 0;
}'''
add_code_block(doc, code, language='c', show_line_numbers=True)
```

### 不显示行号

```python
add_code_block(doc, code, language='python', show_line_numbers=False)
```

### 自动检测语言

```python
# 不指定 language，由 Pygments 自动检测
add_code_block(doc, code)
```

---

## 支持的常用语言

| language 参数 | 语言 |
|---------------|------|
| `python` / `py` | Python |
| `c` | C |
| `cpp` / `c++` | C++ |
| `java` | Java |
| `javascript` / `js` | JavaScript |
| `typescript` / `ts` | TypeScript |
| `html` | HTML |
| `css` | CSS |
| `sql` | SQL |
| `bash` / `shell` | Bash/Shell |
| `json` | JSON |
| `xml` | XML |
| `yaml` | YAML |
| `markdown` / `md` | Markdown |
| `latex` | LaTeX |
| `go` | Go |
| `rust` | Rust |
| `php` | PHP |
| `ruby` | Ruby |
| `swift` | Swift |
| `kotlin` | Kotlin |
| `r` | R |
| `matlab` | MATLAB |

完整语言列表见 [Pygments 文档](https://pygments.org/docs/lexers/)。
