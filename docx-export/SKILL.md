---
name: official-docx-export
description: >-
  将任意文字内容导出为 Word（.docx）文件，支持两大排版体系：(1) 标准党政机关公文格式
  （仿宋正文、固定行距、可加红头）；(2) 基于 GB/T 7713.2-2022 的日常/论文式紧凑排版
  （宋体 5 号正文、多倍行距、字小留白少，适合报告/方案/分析/说明/笔记等非公文文档）。
  当用户说"导出 Word""生成 docx""帮我做成 Word 文件""保存为文档""下载文件""加红头"
  "制作公文""公文格式排版""日常文档排版""论文格式""普通文档""排版好看点""字太大留白太多"时触发。
---
# Word 导出（公文 / 日常论文式，python-docx 方案）

## 触发条件

以下任意一种情况下激活本技能：

1. **导出 / 生成 Word 文件**：用户说"导出 Word" / "生成 .docx" / "保存为文档" / "帮我做成 Word" / "给我一个 Word 文件" / "下载文档"
2. **公文格式排版**：需要标准公文版式（仿宋正文、黑体/楷体标题、固定行距 28 pt）→ 见场景 B
3. **添加红头**：用户说"加红头" / "添加发文机关" / "红头文件" / 在现有文档前添加发文机关标志 + 红色分隔线 → 见场景 A
4. **日常/论文式排版**：写报告、方案、分析、说明、笔记等**非公文**文档，或嫌公文"字太大、行距太宽、留白多"，需要紧凑好看的排版 → 见场景 C（GB/T 7713.2-2022）
5. **Fallback**：无（当前版本使用本仓库 `scripts/` 目录中的脚本，无需 `generate_docx.py` 或额外 `tomllib`）。

## 排版体系速览

- **公文体系**（场景 A/B）：GB/T 9704-2012，仿宋 3 号正文、固定 28 磅行距，正式、庄重、留白大。
- **日常/论文体系**（场景 C）：GB/T 7713.2-2022，宋体 5 号正文、1.5 倍行距，紧凑、省纸、适合日常材料。

## 前置要求

```bash
pip3 install python-docx
```

脚本路径：`scripts/`

---

## 场景 A：为现有 .docx 添加红头（最常见）

用户已有现成文档，只需在最前面加上红头。直接一行命令完成：

```bash
python3 scripts/add_red_header.py \
    输入文件.docx "发文机关名称"
# 自动生成：输入文件_红头版.docx
```

可选指定输出路径：

```bash
python3 scripts/add_red_header.py \
    报告.docx "北京市人民政府" 报告_红头版.docx
```

脚本自动完成格式自检并输出结果。

---

## 场景 B：从零生成公文 / 材料

顶部配置区一次设定三个开关，覆盖从「正式红头公文」到「个人署名日常材料」的全部组合，不再分场景：

- `USE_RED_HEADER` — 是否加红头（配 `ORG_NAME` 发文机关名称）
- `FORMAL_MODE` — `True` 严格公文边距 + 左对齐；`False` Word 常规边距 + 两端对齐
- `SIGN_BY_ORG` — `True` 机关署名（右空二字、段前空 3 行）；`False` 个人署名（正文后空一行、右对齐）

**常见组合：**

| 用途                        | USE_RED_HEADER | FORMAL_MODE | SIGN_BY_ORG |
| ----------------------------- | ---------------- | ------------- | ------------- |
| 正式红头公文                | True           | True        | True        |
| 无红头正式公文              | False          | True        | True        |
| 个人署名日常材料（总结/报告） | False          | False       | False       |

> 加红头前先问用户：**是否需要红头（发文机关标志 + 红色分隔线）？** 需要则询问发文机关名称。

### 生成文档

```python
import sys
sys.path.insert(0, "scripts")
from docx_builder import setup_page, add_para, insert_red_header, add_page_break

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ═══ 配置区（改这里）═══
USE_RED_HEADER = True    # 是否加红头
FORMAL_MODE    = True    # True=正式公文（严格边距+左对齐）；False=日常材料（常规边距+两端对齐）
SIGN_BY_ORG    = True    # True=机关署名（右空二字+段前3行）；False=个人署名（空一行+右对齐）
ORG_NAME       = '发文机关名称'
OUTPUT_PATH    = '公文.docx'
# ════════════════════════

# 日常材料正文用两端对齐显示更整齐；正式公文左对齐。标题始终居中，不受此影响。
BODY_ALIGN = None if FORMAL_MODE else WD_ALIGN_PARAGRAPH.JUSTIFY

doc = Document()
setup_page(doc, formal=FORMAL_MODE)

if USE_RED_HEADER:
    insert_red_header(doc, ORG_NAME)

# 标题（方正小标宋简体 22pt，居中，是唯一不缩进的段落，与后续内容不分页）
p = add_para(doc, '×××关于×××的通知',
             font_name='方正小标宋简体', size=22,
             alignment=WD_ALIGN_PARAGRAPH.CENTER)
p.paragraph_format.keep_with_next = True

# 标题后空一行（GB/T 9704：主送机关编排于标题下空一行）
p = add_para(doc, '')
p.paragraph_format.keep_with_next = True

# 主送单位（个人署名材料通常无主送机关，可删除本段）
p = add_para(doc, '×××：')
p.paragraph_format.keep_with_next = True

# ── 缩进规则：除上面居中的公文标题外，正文和各级标题一律首行缩进 2 字符 ──
#    正文/各级标题传 alignment=BODY_ALIGN：日常模式两端对齐，正式模式左对齐

# 正文（首行缩进 2 字符）
add_para(doc, '正文内容……', first_line_indent=2, alignment=BODY_ALIGN)

# 一级标题（黑体，首行缩进 2 字符）
add_para(doc, '一、×××', font_name='黑体', first_line_indent=2, alignment=BODY_ALIGN)
add_para(doc, '内容……', first_line_indent=2, alignment=BODY_ALIGN)

# 二级标题（楷体，首行缩进 2 字符）
add_para(doc, '（一）×××', font_name='楷体_GB2312', first_line_indent=2, alignment=BODY_ALIGN)
add_para(doc, '内容……', first_line_indent=2, alignment=BODY_ALIGN)

# 三级标题（仿宋加粗，首行缩进 2 字符）
add_para(doc, '1.×××', bold=True, first_line_indent=2, alignment=BODY_ALIGN)
add_para(doc, '内容……', first_line_indent=2, alignment=BODY_ALIGN)

# 四级标题（仿宋加粗，首行缩进 2 字符）
add_para(doc, '（1）×××', bold=True, first_line_indent=2, alignment=BODY_ALIGN)
add_para(doc, '内容……', first_line_indent=2, alignment=BODY_ALIGN)

# 结语
add_para(doc, '特此通知。', first_line_indent=2, alignment=BODY_ALIGN)

# 附件处理（如有附件，个人署名材料一般无附件）
ATTACHMENTS = [
    '附件1名称',
    '附件2名称',
]

if ATTACHMENTS:
    add_page_break(doc)            # 附件另起一面
    add_para(doc, '')             # 空一行后添加附件
    for i, attachment in enumerate(ATTACHMENTS, 1):
        # 单个附件不加数字，多个附件用 "附件：1.XXX" 编号
        if len(ATTACHMENTS) == 1:
            attachment_text = f'附件：{attachment}'
        else:
            attachment_text = f'附件：{i}.{attachment}'
        add_para(doc, attachment_text, left_chars=2)   # 附件名称左空二字
        if i < len(ATTACHMENTS):
            add_page_break(doc)    # 多附件时每个另起一面

# ── 落款：按 SIGN_BY_ORG 二选一 ──
if SIGN_BY_ORG:
    # 机关署名：右缩进 4 字符，段前空 3 行（84pt），字体同正文
    add_para(doc, '×××单位', right_chars=4, spacing_before=84)
    add_para(doc, '2026年×月×日', right_chars=4)
else:
    # 个人署名：正文后空一行，右对齐
    add_para(doc, '')
    add_para(doc, '×××',        alignment=WD_ALIGN_PARAGRAPH.RIGHT)
    add_para(doc, '2026年×月×日', alignment=WD_ALIGN_PARAGRAPH.RIGHT)

# 附注（左缩进 2 字符，加圆括号；按需保留）
add_para(doc, '（联系人：×××  联系电话：×××）', left_chars=2)

# 印发日期（红头公文特有，右对齐，四号仿宋 14pt）
if USE_RED_HEADER:
    add_para(doc, f'{ORG_NAME}　　　　　2026年×月×日印发',
             font_name='仿宋_GB2312', size=14,
             alignment=WD_ALIGN_PARAGRAPH.RIGHT)

doc.save(OUTPUT_PATH)
print(f'[OK] 已生成：{OUTPUT_PATH}')
```

### 附件配置说明

如需附件，修改 `ATTACHMENTS` 列表即可，系统自动处理：

1. **分页**：附件独占一页（正文结束后另起一页），多附件时每个各占一页
2. **格式编排**：
   - 单个附件：`附件：附件名称`
   - 多个附件：`附件：1.第一个附件名` / `附件：2.第二个附件名` / …
   - 附件名称前左空 2 字，名称后**不加标点符号**
   - 附件名称较长回行时，与上一行附件名称的首字对齐

```python
ATTACHMENTS = []                              # 无附件
ATTACHMENTS = ['合同书.pdf']                   # 单个附件
ATTACHMENTS = ['合同书.pdf', '附表1.xlsx']      # 多个附件
```

### 格式自检

生成后立即在新的 `execute_code()` 中运行，**参数须与生成配置一致**：

```python
import sys
sys.path.insert(0, "scripts")
from check_docx import check_docx

# formal            = 生成时的 FORMAL_MODE
# expect_red_header = 生成时的 USE_RED_HEADER
check_docx('公文.docx', formal=True,  expect_red_header=True)    # 正式红头公文
# check_docx('材料.docx', formal=False, expect_red_header=False)  # 个人署名日常材料
```

> ⚠️ `check_docx` 默认按「正式公文 + 红头」校验。生成日常档（`FORMAL_MODE=False`）或无红头文档时，务必传 `formal=False` / `expect_red_header=False`，否则边距和红头两项会全部误报为不合格。

> 落款说明：GB/T 9704 对**发文机关**署名规定「右空二字」（`SIGN_BY_ORG=True`）；个人署名的日常材料不受此约束，实践中多用「空一行 + 右对齐」（`SIGN_BY_ORG=False`）。若某单位另有落款惯例，改 `alignment` / 缩进即可。

---

## 场景 C：日常文档（论文式紧凑排版，非公文）

当用户要写的**不是公文**——如报告、方案、分析、说明、笔记、学习材料等，且嫌公文「字大、行距 28 磅、留白多」时，用这套基于 **GB/T 7713.2-2022《学位论文编写规则》** 的紧凑排版（已剔除标准中的英文题名/英文摘要等英文项）。

**与公文（场景 B）的根本差异**


| 要素     | 公文（场景 B）      | 日常文档（场景 C）                                                           |
| ---------- | ----------------------- | ------------------------------------------------------------------------------ |
| 正文字号 | 三号 16pt 仿宋        | **五号 10.5pt 宋体**                                                         |
| 标题字号 | 二号 22pt             | **小二 18pt 黑体**                                                           |
| 行距     | 固定 28 磅            | **1.5 倍**（可调，紧凑得多）                                                 |
| 标题缩进 | 首行缩进 2 字         | **顶格，不缩进**                                                             |
| 标题编号 | 一、（一）1.（1）     | **阿拉伯数字点分：1 / 1.1 / 1.1.1**（≤4 级，后空 1 字接标题，末尾不加标点） |
| 页边距   | 公文严格边距          | Word 常规边距                                                                |
| 正文     | 首行缩进 2 字（不变） | 首行缩进 2 字（不变）                                                        |

**字号字体对照（GB/T 7713.2 表 B.1，中文项）**


| 元素                 | 标准        | 磅值/字体                  |
| ---------------------- | ------------- | ---------------------------- |
| 标题（中文题名）     | 小2号黑体   | 18pt 黑体，居中            |
| 一级标题（章）       | 小4号黑体   | 12pt 黑体，顶格            |
| 二级及以下标题（节） | 5号黑体     | 10.5pt 黑体，顶格          |
| 正文                 | 5号宋体     | 10.5pt 方正书宋简体（无则宋体），首行缩进 2 字 |
| 作者/署名            | 小4号楷体   | 12pt 楷体                  |
| 致谢                 | 内容5号楷体 | 10.5pt 楷体                |

**完整模板**

```python
import sys
sys.path.insert(0, "scripts")
from docx_builder import setup_page, add_paper_para
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ═══ 配置区 ═══
OUTPUT_PATH = '文档.docx'
LINE        = 1.5   # 行距倍数：想更紧凑改 1.25，想更宽松改 2.0
# ═════════════

doc = Document()
setup_page(doc, formal=False)          # A4 + Word 常规边距

# ── 便捷函数（字号字体依 GB/T 7713.2 表 B.1）──
def title(t):   # 标题：小2号(18pt)黑体，居中
    p = add_paper_para(doc, t, font_name='黑体', size=18,
                       alignment=WD_ALIGN_PARAGRAPH.CENTER, line_spacing=LINE, space_after=6)
    p.paragraph_format.keep_with_next = True

def h1(t):      # 一级标题（章）：小4号(12pt)黑体，顶格，编号 1
    p = add_paper_para(doc, t, font_name='黑体', size=12, line_spacing=LINE,
                       space_before=6, space_after=3)
    p.paragraph_format.keep_with_next = True

def h2(t):      # 二级标题（节）：5号(10.5pt)黑体，顶格，编号 1.1
    p = add_paper_para(doc, t, font_name='黑体', size=10.5, line_spacing=LINE,
                       space_before=4, space_after=2)
    p.paragraph_format.keep_with_next = True

def h3(t):      # 三级标题：5号(10.5pt)黑体，顶格，编号 1.1.1
    p = add_paper_para(doc, t, font_name='黑体', size=10.5, line_spacing=LINE, space_before=2)
    p.paragraph_format.keep_with_next = True

def body(t):    # 正文：5号(10.5pt)宋体，首行缩进 2 字，两端对齐
    add_paper_para(doc, t, font_name='方正书宋简体', size=10.5, first_line_chars=2,
                   alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=LINE)

def sign(name, date):   # 署名/日期（可选）：小4号(12pt)楷体，右对齐
    add_paper_para(doc, name, font_name='楷体', size=12,
                   alignment=WD_ALIGN_PARAGRAPH.RIGHT, line_spacing=LINE, space_before=12)
    add_paper_para(doc, date, font_name='楷体', size=12,
                   alignment=WD_ALIGN_PARAGRAPH.RIGHT, line_spacing=LINE)

# ── 内容（编号用阿拉伯数字点分，后接一个全角空格「　」再写标题）──
title('文档标题')
h1('1　引言')
body('正文内容……')
h1('2　主体')
h2('2.1　小节标题')
body('正文内容……')
h3('2.1.1　更细层次')
body('正文内容……')
h1('3　结论')
body('正文内容……')
# sign('张三', '2026年7月3日')   # 需要署名时取消注释

doc.save(OUTPUT_PATH)
print(f'[OK] 已生成：{OUTPUT_PATH}')
```

**格式自检**（用论文式专用检查，勿用公文的 `check_docx`）

```python
import sys
sys.path.insert(0, "scripts")
from check_docx import check_paper_docx
check_paper_docx('文档.docx')
```

**要点**

- 标题**顶格不缩进**，编号与标题之间空一个全角空格「　」，标题末尾**不加标点**（GB/T 7713.2 §5.2.2）。
- 章节**不超过 4 级**；只有正文首行缩进 2 字，各级标题一律顶格。
- 行距用**倍数（默认 1.5）**而非固定磅值，标题字号大时不会挤行，改 `LINE` 一处即可整体调节松紧。
- 摘要/关键词/参考文献等论文特有部分本模板未含（日常文档一般用不到）；若需要，按表 B.1 中文项对应字号自行用 `add_paper_para` 添加即可。

---

## add_para() 参数速查


| 参数                | 类型               | 默认值         | 说明                                                |
| --------------------- | -------------------- | ---------------- | ----------------------------------------------------- |
| `doc`               | Document           | —             | 文档对象（必填）                                    |
| `text`              | str                | —             | 段落文字（必填）                                    |
| `font_name`         | str                | `方正仿宋简体` | 字体（推荐用方正仿宋简体，无则用仿宋_GB2312或仿宋） |
| `size`              | float              | `16`           | 字号（pt）                                          |
| `bold`              | bool               | `False`        | 加粗                                                |
| `alignment`         | WD_ALIGN_PARAGRAPH | `None`         | 对齐方式                                            |
| `first_line_indent` | int                | `0`            | 首行缩进字符数（正文填`2`）                         |
| `left_chars`        | int                | `0`            | 左缩进字符数（附注填`2`）                           |
| `right_chars`       | int                | `0`            | 右缩进字符数（落款填`4`）                           |
| `spacing_before`    | float              | `0`            | 段前间距（pt），落款前空 3 行填`84`                 |
| `spacing_after`     | float              | `0`            | 段后间距（pt）                                      |
| `color`             | RGBColor           | `None`         | 字体颜色                                            |

## 版式参数速查

### 页面设置


| 要素           | 规范值                               |
| ---------------- | -------------------------------------- |
| 纸张           | A4（21.0 × 29.7 cm）                |
| 天头（上白边） | 37 mm ± 1 mm                        |
| 订口（左白边） | 28 mm ± 1 mm                        |
| 页边距（标准） | 上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm |
| 版心尺寸       | 156 mm × 225 mm                     |
| 行数和字数     | 每面 22 行，每行 28 字               |
| 段落行距       | 固定 28 磅                           |
| 孤行控制       | 勾选"孤行控制"，防止单行段落跨页     |

### 标题和正文字体


| 要素     | 规范值                                |
| ---------- | --------------------------------------- |
| 公文标题 | 2 号小标宋体字，居中排列              |
| 正文     | 3 号仿宋体字，首行缩进 2 字符         |
| 一级标题 | 黑体 3 号字                           |
| 二级标题 | 楷体 3 号字                           |
| 三级标题 | 仿宋 3 号字                           |
| 四级标题 | 仿宋 3 号字                           |
| 序号标注 | 依次用"一、"、"（一）"、"1."、"（1）" |

### Python-docx 实现值（近似）


| 要素       | 规范值                                                                                  |
| ------------ | ----------------------------------------------------------------------------------------- |
| 标题       | 方正小标宋简体（无则用华文中宋），22 pt（二号），居中                                   |
| 正文       | 方正仿宋简体（无则用仿宋_GB2312或仿宋），16 pt（三号），首行缩进 2 字符，行距固定 28 pt |
| 一级标题   | 黑体，16 pt                                                                             |
| 二级标题   | 楷体（无则用楷体_GB2312），16 pt                                                        |
| 三级标题   | 方正仿宋简体加粗（无则用仿宋_GB2312或仿宋加粗），16 pt                                  |
| 落款前留白 | `spacing_before=84`（3 × 28 pt）                                                       |
| 落款右缩进 | `right_chars=4`                                                                         |
| 附注左缩进 | `left_chars=2`                                                                          |
| 页码       | 4 号半角宋体阿拉伯数字，位于版心下边缘下方 7 mm                                         |
| 红头颜色   | #FF0000                                                                                 |
| 红头字号   | 按名称长度自适应（≤12字=36 pt，≤17字=26 pt，≤20字=22 pt，≤24字=18 pt，>24字=16 pt） |
| 红色分隔线 | 段落底部边框，single，sz=32（16 pt），#FF0000                                           |

---

## 公文各部分格式规范

### 标题

- **字体与字号**：2 号小标宋体字（推荐方正小标宋简体，无则用华文中宋）
- **排列方式**：分一行或多行居中排布；回行时词意完整、排列对称、长短适宜、间距恰当
- **排列形状**：应使用梯形或菱形
- **示例**：`关于表彰先进集体和先进个人的决定`

### 主送机关

- **位置**：编排于标题下空一行
- **对齐**：居左顶格；回行时仍顶格
- **标点**：最后一个机关名称后标全角冒号 `：`
- **示例**：`各有关部门、各地级以上市人民政府：`

### 正文

- **字体与字号**：3 号仿宋体字（推荐方正仿宋简体，无则用仿宋_GB2312或仿宋）
- **位置**：编排于主送机关名称下一行
- **缩进**：每个自然段左空二字（首行缩进 2 字符），回行顶格
- **结构标题**：各级标题同正文一样首行缩进 2 字符（只有居中的公文标题不缩进）
  - 第一层：黑体字，序号为"一、"
  - 第二层：楷体字（推荐楷体，无则用楷体_GB2312），序号为"（一）"
  - 第三层：仿宋体字（推荐方正仿宋简体，无则用仿宋_GB2312或仿宋），序号为"1."
  - 第四层：仿宋体字（推荐方正仿宋简体，无则用仿宋_GB2312或仿宋），序号为"（1）"

### 附件

- **位置**：在正文下空一行左空二字编排"附件"二字
- **标点**：后标全角冒号和附件名称
- **多附件**：使用阿拉伯数字标注顺序号（如"附件：1.XXXXX"）
- **标点符号**：附件名称后不加标点符号
- **换行对齐**：名称较长需回行时，应与上一行附件名称的首字对齐
- **单独编排**：附件应当另面编排，在公文正文之后、版记之前
- **附件标题**：用 3 号黑体字顶格编排在版心左上角第一行

### 署名（不加盖印章时）

- **发文机关署名**：在正文（或附件说明）下空一行右空二字编排（字体同正文）
- **成文日期**：在发文机关署名下一行编排（字体同正文）
- **对齐**：成文日期首字比发文机关署名首字右移二字；若日期长于署名，应右空二字编排并增加署名右空字数
- **日期格式**：年、月、日用阿拉伯数字标全；年份标全称，月、日不编虚位（如 `2026年3月5日`，不是 `2026年03月05日`）

### 页码

- **字体与字号**：4 号半角宋体阿拉伯数字
- **位置**：编排在公文版心下边缘之下
- **装饰**：数字左右各放一条一字线，一字线上距版心下边缘 7 mm
- **居位**：单页码居右空一字；双页码居左空一字
- **附件**：与正文一起装订时，页码应连续编排
- **空白页**：公文附件前的空白页和版记页均不编排页码

---

## ⚠️ 注意事项

### 格式与排版

- **孤行控制**：标题、主送单位段落须设 `p.paragraph_format.keep_with_next = True` 防止跨页；在排版时勾选"孤行控制"选项。
- **两段对齐**：除标题外，其余段落可设置为两端对齐，改善视觉效果。
- **行距固定 28 磅**：确保每行 28 个字的布局；在 Word 中设置段落行距为"固定值 28 磅"。
- **版心尺寸**：156 mm × 225 mm（与页边距匹配）。

### Python-docx 代码相关

- **`spacing_before` 单位是 pt，不是 twips**：`spacing_before=84` = 3 行，传 `560` 会产生约 8 英寸的巨大间距。
- **中文引号陷阱**：`add_para()` 的文本参数用**单引号**包裹，内容可自由使用 `"` 中文引号。
  错误写法：`add_para(doc, "举办"活动"")` → 用单引号：`add_para(doc, '举办"活动"')`
- **字体优先级与回退**：
  - **标题**：方正小标宋简体 → 华文中宋
  - **正文和落款**：方正仿宋简体 → 仿宋_GB2312 → 仿宋
  - **二级标题**：楷体 → 楷体_GB2312
  - **一级/三级标题**：黑体（无特殊回退）
  - 若系统缺少相应字体，Word 会自动使用回退字体渲染；建议在有完整字体的机器上打开查阅。
- **行距固定在 XML 层**：`set_line_spacing_xml` 写入 `w:line="560" w:lineRule="exact"`，比 python-docx 的 `pf.line_spacing` 更可靠。
- **红头颜色验证**：自检时检查 XML 层 `w:color` 属性，而非 python-docx 枚举值。
- **分隔线无 runs**：自检时不能跳过无 runs 的段落，须单独检查 `w:pBdr`。

### 两档排版模式（FORMAL_MODE 开关）

模板配置区的 `FORMAL_MODE` 一键切换两种排法，差异集中在页边距与正文对齐，其余（固定 28 磅行距、首行缩进 2 字符、孤行控制）两档通用：


| 模式     | FORMAL_MODE    | 页边距                                | 正文对齐 | 适用场景                                          |
| ---------- | ---------------- | --------------------------------------- | ---------- | --------------------------------------------------- |
| 正式公文 | `True`（默认） | 上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm  | 左对齐   | 正式行文、会议材料、归档上报，须按 GB/T 9704 打印 |
| 日常材料 | `False`        | Word 常规（上下 2.54 / 左右 3.18 cm） | 两端对齐 | 日常常规材料，追求美观省事                        |

- 底层由 `setup_page(doc, formal=FORMAL_MODE)` 控制边距；模板用 `BODY_ALIGN` 控制正文/各级标题对齐。
- **标题始终居中、不缩进**，不受模式影响。
- **与正文一起装订**：所有附件应与公文正文一起装订，页码连续编排。
