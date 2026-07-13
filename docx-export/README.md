# docx-export — 公文/论文式 Word 文档生成工具集

基于 [python-docx](https://python-docx.readthedocs.io/) 的 Word（.docx）文件生成工具，两套排版体系覆盖不同场景：

| 体系 | 标准 | 正文 | 行距 | 适用场景 |
|------|------|------|------|----------|
| **公文** | GB/T 9704-2012 | 仿宋 3 号（16pt） | 固定 28 磅 | 正式行文、通知、会议纪要、红头文件 |
| **日常/论文式** | GB/T 7713.2-2022 | 宋体 5 号（10.5pt） | 1.5 倍（可调） | 报告、方案、分析、说明、笔记 |

## 快速开始

```bash
pip3 install python-docx
git clone <本仓库> && cd docx-export
```

## 脚本一览

| 文件 | 功能 |
|------|------|
| [scripts/docx_builder.py](scripts/docx_builder.py) | 从零生成文档的辅助函数库 |
| [scripts/add_red_header.py](scripts/add_red_header.py) | 为现有 .docx 添加红头的命令行工具 |
| [scripts/check_docx.py](scripts/check_docx.py) | 生成后的格式自检工具 |

---

## ① 为现有文档添加红头

已有 .docx 文件，只需在最前面加上红头，一行命令：

```bash
python3 scripts/add_red_header.py 报告.docx "发文机关名称"
# 自动生成：报告_红头版.docx
```

可指定输出路径：

```bash
python3 scripts/add_red_header.py 输入.docx "发文机关" 输出_红头版.docx
```

运行后自动完成红头插入 + 格式自检，字号根据发文机关名称长度自动适配（≤12 字 36pt ~ >24 字 16pt）。

## ② 从零生成文档

### 公文版（GB/T 9704-2012）

```python
import sys
sys.path.insert(0, "scripts")
from docx_builder import setup_page, add_para, insert_red_header, add_page_break
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()
setup_page(doc, formal=True)             # 正式公文严格边距
insert_red_header(doc, "发文机关名称")   # 可选红头

# 标题：方正小标宋简体 22pt 居中
p = add_para(doc, "×××关于×××的通知",
             font_name="方正小标宋简体", size=22,
             alignment=WD_ALIGN_PARAGRAPH.CENTER)
p.paragraph_format.keep_with_next = True

# 正文（首行缩进 2 字符）
add_para(doc, "正文内容……", first_line_indent=2)

# 一级标题（黑体）
add_para(doc, "一、×××", font_name="黑体", first_line_indent=2)

# 落款（右缩进 4 字符，段前空 3 行 = 84pt）
add_para(doc, "×××单位", right_chars=4, spacing_before=84)
add_para(doc, "2026年×月×日", right_chars=4)

doc.save("公文.docx")
```

**格式自检：**

```python
from check_docx import check_docx
check_docx("公文.docx", formal=True, expect_red_header=True)
```

### 日常/论文式版（GB/T 7713.2-2022）

```python
import sys
sys.path.insert(0, "scripts")
from docx_builder import setup_page, add_paper_para
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()
setup_page(doc, formal=False)            # Word 常规边距

# 标题：小2号(18pt)黑体居中
add_paper_para(doc, "文档标题", font_name="黑体", size=18,
               alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=1.5)

# 一级标题：小4号(12pt)黑体顶格
add_paper_para(doc, "1　引言", font_name="黑体", size=12, line_spacing=1.5)

# 正文：5号(10.5pt)宋体，首行缩进 2 字
add_paper_para(doc, "正文内容……", font_name="方正书宋简体", size=10.5,
               first_line_chars=2, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
               line_spacing=1.5)

doc.save("文档.docx")
```

**格式自检：**

```python
from check_docx import check_paper_docx
check_paper_docx("文档.docx")
```

---

## API 速查

### `setup_page(doc, formal=True)`

| formal | 上边距 | 下边距 | 左边距 | 右边距 |
|--------|--------|--------|--------|--------|
| `True` | 3.7 cm | 3.5 cm | 2.8 cm | 2.6 cm |
| `False` | 2.54 cm | 2.54 cm | 3.18 cm | 3.18 cm |

### `add_para()` — 公文段落

| 参数 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `text` | str | — | 段落文字 |
| `font_name` | str | `"方正仿宋简体"` | 字体 |
| `size` | float | `16` | 字号（pt） |
| `bold` | bool | `False` | 加粗 |
| `alignment` | WD_ALIGN_PARAGRAPH | `None` | 对齐（None=左对齐） |
| `first_line_indent` | int | `0` | 首行缩进字符数（正文填 `2`） |
| `left_chars` / `right_chars` | int | `0` | 左/右缩进字符数 |
| `spacing_before` | float | `0` | 段前间距（pt，3 行 = 84） |
| `color` | RGBColor | `None` | 字体颜色 |

### `add_paper_para()` — 论文/日常段落

| 参数 | 类型 | 默认值 | 说明 |
|------|------|--------|------|
| `font_name` | str | `"宋体"` | 字体 |
| `size` | float | `10.5` | 字号（pt，五号） |
| `first_line_chars` | float | `0` | 首行缩进字符数（正文填 `2`） |
| `line_spacing` | float | `1.5` | 行距倍数 |
| `space_before` / `space_after` | float | `0` | 段前/段后间距（pt） |

---

## 排版规范对照

### 公文（GB/T 9704-2012）

| 要素 | 值 |
|------|----|
| 纸张 | A4（21.0 × 29.7 cm） |
| 版心 | 156 mm × 225 mm |
| 正文 | 仿宋 3 号（16pt），首行缩进 2 字，行距固定 28pt |
| 标题 | 方正小标宋简体 2 号（22pt），居中 |
| 一级标题 | 黑体 3 号 |
| 二级标题 | 楷体 3 号 |
| 三/四级标题 | 仿宋加粗 3 号 |
| 红头颜色 | `#FF0000` |
| 红线 | 段落底部边框，single，sz=32 |

### 日常/论文式（GB/T 7713.2-2022）

| 要素 | 值 |
|------|----|
| 标题 | 小 2 号（18pt）黑体，居中 |
| 一级标题（章） | 小 4 号（12pt）黑体，顶格 |
| 二级及以下 | 5 号（10.5pt）黑体，顶格 |
| 正文 | 5 号（10.5pt）方正书宋简体（无则宋体），首行缩进 2 字 |
| 行距 | 1.5 倍（可调） |
| 标题编号 | 阿拉伯数字点分：1 / 1.1 / 1.1.1，后空全角空格接标题 |

---

## 注意事项

- **字体回退**：代码优先使用方正小标宋简体 / 方正仿宋简体 / 方正书宋简体（论文式正文）；若系统无对应字体，Word 自动回退至华文中宋 / 仿宋_GB2312 / 仿宋 / 宋体。建议在装了完整字体的机器上打开。
- **中西文分离**：所有文字的西文部分（英文字母、阿拉伯数字）统一使用 **Times New Roman**，中文使用各自的中文字体，无需额外设置。
- **红头字号自动适配**：发文机关名称越长字号越小（36pt→16pt），无需手动改。
- **孤行控制**：标题和主送单位段落应设 `keep_with_next = True` 防止跨页断裂。
- **格式自检参数**：`check_docx()` 需与生成时保持一致——日常文档传 `formal=False, expect_red_header=False`，否则边距和红头项会全部误报。
