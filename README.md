# docx-omml

基于 python-docx + OMML 的 Claude Code skill，专为中文学术 Word 文档排版和公式生成设计。

## 两大功能

| 模式 | 说明 |
|------|------|
| **改格式** | 给已有的 `generate_*.py` 脚本更换样式/字体/版面，内容不动 |
| **新建文档** | 从零生成含 OMML 公式的中文学术报告 |

## 安装

```bash
npx skills add DongZhen426/docx-omml -g
```

## 依赖

```bash
pip install python-docx lxml
```

## 格式标准

- **页面**: A4，四边页边距 2.54cm
- **正文**: Times New Roman + 宋体 12pt，1.5 倍行距，两端对齐，首行缩进 21pt
- **一级标题**: 楷体 14pt bold，无缩进
- **二级标题**: 黑体 12pt，无缩进
- **三级标题**: 宋体 12pt，首行缩进 21pt
- **图注/表注**: 宋体 10.5pt bold，居中

## 字体速查

| 用途 | 西文 | 中文 |
|------|------|------|
| 正文 | Times New Roman | 宋体 |
| 一级标题 | 楷体 | 楷体 |
| 二级标题 | 黑体 | 黑体 |
| 三级标题 | 宋体 | 宋体 |
| 图注/表注 | 宋体 | 宋体 |
| 表格数据 | Times New Roman | 宋体 |
| 表头 | 宋体 | 宋体 |

## OMML 公式示例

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

### 公式方法

| 方法 | 用途 |
|------|------|
| `eq("text")` | 普通文本 |
| `eq.run("base", sub="x")` | 下标 |
| `eq.run("base", sup="x")` | 上标 |
| `eq.frac("num", "den")` | 分数 |
| `eq.delim("(", ")", *items)` | 括号组 |

## 为什么不能直接用 `font.name = "宋体"`

python-docx 的 `font.name` 只设置西文字体属性（`w:ascii`/`w:hAnsi`），不设置中文字体属性（`w:eastAsia`）。Word 渲染中文时优先取 `w:eastAsia`，缺失则回退到默认字体（常为 MS Gothic），导致中文字体设置失效。本 skill 通过直接操作 OMML 的 `w:rFonts` 元素，同时设置西文和中文字体。

## 文件结构

```
docx-omml/
├── SKILL.md          # skill 定义和完整使用说明
├── scripts/
│   └── omml.py       # OMML 公式构建器
└── README.md
```

## License

MIT
