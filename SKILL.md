---
name: docx-omml
description: "Reformat existing .docx generation scripts with proper Chinese font handling (宋体/楷体/黑体) and academic layout. Also create new .docx with OMML math equations. Use whenever the user asks to fix Chinese fonts in Word, reformat a report, adjust docx排版, or generate scientific reports with formulas. When editing an existing script, confirm the content source before making changes — never silently replace the user's text with different content."
---

# DOCX OMML — Word 排版与公式

基于 python-docx + OMML 的 Word 文档排版 skill。两大核心能力：

1. **改格式** — 给已有的 `generate_*.py` 脚本更换样式/字体/版面，内容不动
2. **新建文档** — 从零生成含 OMML 公式的中文学术报告

其中「改格式」是最高频场景，下面先讲这个。

---

## 一、改格式模式（Reformat，最常用）

当用户说"改格式""重新排版""用 docx-omml 改一下"，且项目中已有生成脚本（如 `generate_academic_report.py`）：

### 步骤 0：确认内容源（必须执行）

执行任何修改前，先确认：

- 如果同时存在 `.md`（从 docx 转换）和 `.py`（生成脚本），**必须问用户**用哪个作内容源
- 如果只有 `.py`，直接改它
- **绝对禁止**在未经确认的情况下用 md 内容替换 py 内容

### 步骤 1：只改这些部分

对生成脚本做修改时，**允许改**：
- 页面设置（A4, 页边距）
- `set_styles()` 函数及样式配置
- `add_para()`、`insert_figure()`、`add_fig_table()` 等辅助函数
- 标题/封面的字体设置
- import 语句（加 `OxmlElement`, `qn` 等）

**绝对不动**：
- 任何 `add_para(doc, "...")` 的字符串内容
- 任何 `insert_figure()` 的路径参数
- 任何表格的 data 数组
- 任何 `doc.add_heading("...")` 的标题文字

判断标准：改完后的 diff，只有辅助函数和样式配置有变化。

### 步骤 2：应用的样式标准

详见下方「格式偏好」章节。核心：正文宋体+TNR 12pt、一级标题楷体 14pt、二级标题黑体 12pt、1.5 倍行距、两端对齐、首行缩进 21pt。

### 步骤 3：验证

```bash
conda run -n <env> python generate_*.py
```

运行成功后提醒用户打开 docx 检查。

---

## 二、新建文档模式（Create）

当用户要求从零生成含公式的 Word 文档时：

1. 先确认内容大纲（章节结构、公式位置、表格数据）
2. 按下方「完整生成流程」执行
3. 生成后提醒用户检查

---

## 三、格式偏好

以下是用户偏好的中文报告样式默认值，改格式和新建都遵循此标准。

### 页面

- A4 (21×29.7cm)，四边页边距 2.54cm

### 样式配置

```python
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Normal — 正文: TNR + 宋体, 12pt, #333, 两端对齐, 1.5行距, 首行缩进21pt
normal = doc.styles["Normal"]
normal.font.size = Pt(12)
normal.font.color.rgb = RGBColor(0x33, 0x33, 0x33)
normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
normal.paragraph_format.line_spacing = 1.5
normal.paragraph_format.first_line_indent = Pt(21)
normal.paragraph_format.space_after = Pt(0)
normal.paragraph_format.space_before = Pt(0)
set_style_font(normal, "Times New Roman", "宋体")

# Heading 1 — 楷体, 14pt, bold, 黑色, 无缩进
h1 = doc.styles["Heading 1"]
h1.font.size = Pt(14)
h1.font.bold = True
h1.font.color.rgb = RGBColor(0, 0, 0)
h1.paragraph_format.line_spacing = 1.5
h1.paragraph_format.first_line_indent = Pt(0)
set_style_font(h1, "楷体", "楷体")

# Heading 2 — 黑体, 12pt, 不加粗, 无缩进
h2 = doc.styles["Heading 2"]
h2.font.size = Pt(12)
h2.font.bold = False
h2.font.color.rgb = RGBColor(0, 0, 0)
h2.paragraph_format.first_line_indent = Pt(0)
set_style_font(h2, "黑体", "黑体")

# Heading 3 — 宋体, 12pt, 不加粗, 首行缩进21pt
h3 = doc.styles["Heading 3"]
h3.font.size = Pt(12)
h3.font.bold = False
h3.font.color.rgb = RGBColor(0, 0, 0)
h3.paragraph_format.first_line_indent = Pt(21)
set_style_font(h3, "宋体", "宋体")

# Caption — 宋体, 10.5pt, bold, 居中
cap = doc.styles["Caption"]
cap.font.size = Pt(10.5)
cap.font.bold = True
cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
cap.paragraph_format.first_line_indent = Pt(0)
set_style_font(cap, "宋体", "宋体")
```

### 表格

- 单元格居中、无缩进
- 表头: 宋体 10pt bold
- 数据: TNR (Latin) + 宋体 (CJK) 10pt
- 不用 `style='Light Grid Accent 1'`（不同环境可能不存在），改为手动创建干净表格

### 字体速查

| 用途 | Latin font | CJK font |
|------|-----------|----------|
| 正文 | Times New Roman | 宋体 |
| 一级标题 | 楷体 | 楷体 |
| 二级标题 | 黑体 | 黑体 |
| 三级标题 | 宋体 | 宋体 |
| 图注/表注 | 宋体 | 宋体 |
| 表格数据 | Times New Roman | 宋体 |
| 表格表头 | 宋体 | 宋体 |

---

## 四、完整生成流程（新建文档用）

1. **页面设置**: A4, 页边距 2.54cm
2. **配置样式**: 用 `set_style_font` 按上述标准设置各级标题和正文
3. **封面**: 手动段落，楷体 22pt bold 居中
4. **标题**: 用 `doc.add_heading(text, level=N)` 添加
5. **正文**: 用 `doc.add_paragraph(text)` 添加（样式自动继承 Normal）
6. **公式**: 用 `Eq` 上下文管理器（见下方 OMML 章节）
7. **表格**: 居中、无缩进、TNR+宋体
8. **图注**: Caption 样式
9. **保存**: `doc.save(path)`

---

## 五、字体设置铁律（技术细节，按需参考）

### 为什么不能用 `font.name = "宋体"`

python-docx 的 `font.name` 只设置 `w:ascii`/`w:hAnsi`，不设 `w:eastAsia`。Word 渲染中文时优先取 `w:eastAsia`，缺失则回退到默认字体（常为 MS Gothic），导致中文字体设置失效。

### 正确做法

```python
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_run_font(run, ascii_font, eastasia_font):
    """Set font on a run — handles CJK fonts correctly."""
    rPr = run._r.get_or_add_rPr()
    for old in rPr.findall(qn("w:rFonts")):
        rPr.remove(old)
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)
    rf.set(qn("w:eastAsia"), eastasia_font)
    rf.set(qn("w:cs"), ascii_font)
    rPr.insert(0, rf)

def set_style_font(style, ascii_font, eastasia_font):
    """Same as above but for a Style object."""
    rPr = style.element.get_or_add_rPr()
    for old in rPr.findall(qn("w:rFonts")):
        rPr.remove(old)
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)
    rf.set(qn("w:eastAsia"), eastasia_font)
    rf.set(qn("w:cs"), ascii_font)
    rPr.insert(0, rf)
```

### 使用示例

```python
# 正文: Latin=TNR, CJK=宋体
set_run_font(run, "Times New Roman", "宋体")

# 标题: 全楷体
set_run_font(run, "楷体", "楷体")

# 表格数据: 数字=TNR, 中文=宋体
set_run_font(run, "Times New Roman", "宋体")
```

---

## 六、OMML 公式（按需参考）

`scripts/omml.py` 提供 `Eq` 上下文管理器。只在报告含数学公式时才用。

### 基本用法

```python
from omml import Eq

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
with Eq(p) as eq:
    eq("τ(λ) = ")
    eq.frac("-1", "m")
    eq(" · ln")
    eq.delim("(", ")",
        eq("V(λ) / "),
        eq.run("V", sub="0"),
        eq("(λ)")
    )
```

### 方法速查

| 方法 | 用途 | 示例 |
|------|------|------|
| `eq("text")` | 普通文本 | `eq("τ =")` |
| `eq.run("base", sub="x")` | 下标 | `eq.run("V", sub="0")` → V₀ |
| `eq.run("base", sup="x")` | 上标 | `eq.run("λ", sup="-4")` → λ⁻⁴ |
| `eq.frac("num", "den")` | 分数 | `eq.frac("1", "m")` |
| `eq.delim("(", ")", *items)` | 括号组 | 包裹多个元素 |

### 常见陷阱

```python
# ❌ 空基底占位 → 间隙
eq.run("", sub="r")
# ✅ 正确
eq.run("τ", sub="r")

# ❌ 负号在基线 → "R -²"
eq.run("-", sup="2")
# ✅ 整体上标 → "R⁻²"
eq.run("R", sup="-2")
```

---

## 依赖

```bash
pip install python-docx lxml
```
