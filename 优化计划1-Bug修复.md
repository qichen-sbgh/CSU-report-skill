# 优化计划 1/3：Bug 修复与健壮性

> 目标：修复会导致崩溃的 Bug，增强输入容错能力

---

## 1. `_setup_document` 中 `rPr` 可能为 `None`

- **文件**: `skills/csu-report/scripts/csu_report_generator.py` 第 158 行
- **问题**: `style.element.rPr` 可能为 `None`，调用 `.rFonts.set(...)` 会抛出 `AttributeError`
- **修复**: 添加空值检查，必要时先创建 `rPr` 元素
```python
# 修复前
style.element.rPr.rFonts.set(qn('w:eastAsia'), FONTS['simSun'])

# 修复后
rPr = style.element.get_or_add_rPr()
rFonts = rPr.find(qn('w:rFonts'))
if rFonts is None:
    rFonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
    rPr.insert(0, rFonts)
rFonts.set(qn('w:eastAsia'), FONTS['simSun'])
```

---

## 2. `_add_body_text` 传入 `None` 时崩溃

- **文件**: `skills/csu-report/scripts/csu_report_generator.py` 第 406 行
- **问题**: `text.replace(...)` 在 `text` 为 `None` 时抛出 `AttributeError`
- **修复**: 在方法开头添加空值检查
```python
def _add_body_text(self, text: str):
    if not text:
        return None
    # ... 原有逻辑
```

---

## 3. 空引用列表生成空标题

- **文件**: `skills/csu-report/scripts/csu_report_generator.py` 多处
- **问题**: `if 'references' in content` 为 `True`，但 `content['references']` 为 `[]` 时，会生成空的"参考文献"标题
- **修复**: 统一检查逻辑，所有报告类型都用 `and content['references']` 判断
```python
# 需要修复的地方（course / graduation / custom 类型）：
# 修复前
if 'references' in content:
    self._add_references(content['references'])

# 修复后
if 'references' in content and content['references']:
    self._add_references(content['references'])
```

---

## 4. `_add_body_text` 的 `_NO_INDENT_RE` 正则误判

- **文件**: `skills/csu-report/scripts/csu_report_generator.py` 第 393-395 行
- **问题**: `^\s*(\d+[\.\、]...)` 会把 `1. 正常段落文本` 误判为列表项，丢失首行缩进
- **修复**: 要求数字后必须紧跟标点再加空格或文字，避免普通段落被误匹配
```python
# 修复前
_NO_INDENT_RE = re.compile(r'^\s*(\d+[\.\、]|[•\-\*]|测试\s*\d)')

# 修复后（要求数字+标点后跟空格、或数字+顿号、或明确的列表标记）
_NO_INDENT_RE = re.compile(r'^\s*(\d+[\.\、]\s|[•\-\*]\s|测试\s*\d)')
```

---

## 5. CLI `main()` 使用硬编码内容

- **文件**: `skills/csu-report/scripts/csu_report_generator.py` 第 810-883 行
- **问题**: CLI 始终使用示例数据，无法传入用户实际内容
- **修复**: 添加 `--content` 参数，支持从 JSON 文件读取内容
```python
# 新增参数
parser.add_argument('--content', help='Path to JSON file containing report content')

# 读取逻辑
if args.content:
    import json
    with open(args.content, 'r', encoding='utf-8') as f:
        content = json.load(f)
else:
    # 保留原有示例内容作为默认值
    content = { ... }
```

---

## 检查清单

- [ ] `_setup_document` rPr 空值修复
- [ ] `_add_body_text` None 输入保护
- [ ] 统一空引用列表检查逻辑
- [ ] `_NO_INDENT_RE` 正则优化
- [ ] CLI 支持 `--content` JSON 文件输入
