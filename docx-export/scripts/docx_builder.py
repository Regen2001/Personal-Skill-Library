"""Helper functions for building official-document-format .docx files from scratch.

Typical usage
-------------
    import sys
    sys.path.insert(0, "/opt/data/skills/official-docx-export/scripts")
    from docx_builder import setup_page, add_para, insert_red_header

    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()
    setup_page(doc)
    if use_red_header:
        insert_red_header(doc, org_name)

    p = add_para(doc, "标题文字", font_name="方正小标宋简体", size=22,
                 alignment=WD_ALIGN_PARAGRAPH.CENTER)
    p.paragraph_format.keep_with_next = True
    ...
    doc.save(output_path)
"""

from __future__ import annotations

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


# 西文（英文字母 / 阿拉伯数字等）统一字体：中文走 eastAsia，西文走 ascii/hAnsi
WESTERN_FONT = "Times New Roman"


# ---------------------------------------------------------------------------
# Page setup
# ---------------------------------------------------------------------------

def setup_page(doc: Document, formal: bool = True) -> None:
    """Configure A4 page size and page margins.

    Parameters
    ----------
    formal : True  → 正式公文严格边距（上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm，GB/T 9704）
             False → 日常常规材料，采用 Word 常规页边距（上下 2.54 / 左右 3.18 cm）

    两档均为 A4 纸；行距、首行缩进等其余排版设置两档通用，由 add_para() 控制。
    """
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    if formal:
        sec.top_margin = Cm(3.7)
        sec.bottom_margin = Cm(3.5)
        sec.left_margin = Cm(2.8)
        sec.right_margin = Cm(2.6)
    else:
        # Word「常规」页边距预设
        sec.top_margin = Cm(2.54)
        sec.bottom_margin = Cm(2.54)
        sec.left_margin = Cm(3.18)
        sec.right_margin = Cm(3.18)


# ---------------------------------------------------------------------------
# Run / paragraph formatting primitives
# ---------------------------------------------------------------------------

def set_run_font(run, font_name: str, size_pt: float,
                 bold: bool = False, color=None) -> None:
    """Set font, size, bold, and optional RGB color.

    西文（ascii/hAnsi）统一用 Times New Roman，中文（eastAsia）用 font_name。
    """
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.name = WESTERN_FONT
    r = run._element
    rPr = r.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        r.insert(0, rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), WESTERN_FONT)
    rFonts.set(qn("w:hAnsi"), WESTERN_FONT)
    rFonts.set(qn("w:eastAsia"), font_name)
    if color is not None:
        run.font.color.rgb = color


def set_paragraph_spacing(para, line_spacing_pt: float = 28,
                           before_pt: float = 0, after_pt: float = 0) -> None:
    """Set line spacing and space-before/after in points."""
    pf = para.paragraph_format
    pf.line_spacing = Pt(line_spacing_pt)
    pf.space_before = Pt(before_pt)
    pf.space_after = Pt(after_pt)


def set_first_line_indent(para, chars: int = 2, size_pt: float = 16) -> None:
    """Set first-line indent by character count (font-size aware).

    Uses Word's standard ``w:firstLineChars`` attribute (value = chars * 100),
    which lets Word compute the indent from the run's actual font size, so the
    indent is always exactly ``chars`` characters regardless of font size.
    A ``w:firstLine`` absolute value (chars * size_pt * 20 twips) is also set as
    a fallback for viewers that ignore ``firstLineChars``.

    Previously this used a fixed ``chars * 420`` twips, which is only correct at
    ~21 pt; at 16 pt (三号) it indented ~2.6 chars instead of 2.
    """
    pPr = para._element.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        para._element.insert(0, pPr)
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    ind.set(qn("w:firstLineChars"), str(int(chars * 100)))
    ind.set(qn("w:firstLine"), str(int(chars * size_pt * 20)))


def set_indent(para, left_chars: int = 0, right_chars: int = 0,
               size_pt: float = 16) -> None:
    """Set left and/or right paragraph indent by character count (font-size aware).

    Uses Word's ``w:leftChars`` / ``w:rightChars`` (value = chars * 100) so the
    indent tracks the run's actual font size, with ``w:left`` / ``w:right``
    absolute twips (chars * size_pt * 20) as a fallback. Previously a fixed
    ``chars * 420`` twips was used, which was wrong at non-21pt font sizes.
    """
    pPr = para._element.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        para._element.insert(0, pPr)
    ind = pPr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        pPr.append(ind)
    if left_chars:
        ind.set(qn("w:leftChars"), str(int(left_chars * 100)))
        ind.set(qn("w:left"), str(int(left_chars * size_pt * 20)))
    if right_chars:
        ind.set(qn("w:rightChars"), str(int(right_chars * 100)))
        ind.set(qn("w:right"), str(int(right_chars * size_pt * 20)))


def set_line_spacing_xml(para, line_emu: int = 560) -> None:
    """Set fixed line spacing at the XML level (28 pt = 560, rule='exact')."""
    pPr = para._element.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        para._element.insert(0, pPr)
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:line"), str(line_emu))
    spacing.set(qn("w:lineRule"), "exact")


# ---------------------------------------------------------------------------
# Paragraph factory
# ---------------------------------------------------------------------------

def add_para(
    doc: Document,
    text: str,
    font_name: str = "方正仿宋简体",  # 推荐首选；无则 Word 会自动回退至 仿宋_GB2312 或 仿宋
    size: float = 16,
    bold: bool = False,
    alignment=None,
    first_line_indent: int = 0,
    left_chars: int = 0,
    right_chars: int = 0,
    spacing_before: float = 0,
    spacing_after: float = 0,
    color=None,
):
    """Add a paragraph and apply full formatting in one call.

    Parameters
    ----------
    doc               : Document object
    text              : paragraph text
    font_name         : default 方正仿宋简体（无则 Word 自动回退至 仿宋_GB2312 或 仿宋）
    size              : font size in pt, default 16
    bold              : bold flag
    alignment         : WD_ALIGN_PARAGRAPH constant (None = left)
    first_line_indent : first-line indent in characters (0 = none)
    left_chars        : left indent in characters
    right_chars       : right indent in characters (use 4 for closing/signature lines)
    spacing_before    : space before in pt (3 lines = 84 pt)
    spacing_after     : space after in pt
    color             : RGBColor or None

    Returns the new paragraph so caller can set keep_with_next, etc.
    """
    p = doc.add_paragraph()
    if alignment is not None:
        p.alignment = alignment
    set_line_spacing_xml(p)
    set_paragraph_spacing(p, 28, spacing_before, spacing_after)
    if first_line_indent:
        set_first_line_indent(p, first_line_indent, size_pt=size)
    if left_chars or right_chars:
        set_indent(p, left_chars, right_chars, size_pt=size)
    run = p.add_run(text)
    # 若系统缺少 font_name 字体，Word 会自动使用回退字体
    set_run_font(run, font_name, size, bold, color)
    return p


# ---------------------------------------------------------------------------
# Paper / everyday paragraph factory（GB/T 7713.2-2022 论文式排版，字小、行距紧凑）
# ---------------------------------------------------------------------------

def add_paper_para(
    doc: Document,
    text: str,
    font_name: str = "方正书宋简体",  # 论文式正文首选；无则 Word 自动回退至 宋体
    size: float = 10.5,           # 五号
    bold: bool = False,
    alignment=None,
    first_line_chars: float = 0,  # 首行缩进字符数（按字号自适应，正文填 2）
    line_spacing: float = 1.5,    # 行距倍数（1.25 更紧凑 / 2.0 更宽松）
    space_before: float = 0,      # 段前间距 pt
    space_after: float = 0,       # 段后间距 pt
    color=None,
):
    """论文/日常式段落：字号字体自定，多倍行距，首行缩进按字符数自适应。

    与公文用的 add_para() 相互独立、互不影响：
    - add_para()       固定 28 磅行距、绝对首行缩进 —— 公文专用
    - add_paper_para() 多倍行距、按字符自适应缩进 —— 论文/日常专用

    首行缩进同时写入 w:firstLineChars（Word/WPS 按字号折算）与绝对 w:firstLine
    兜底值，兼容不认 firstLineChars 的阅读器。
    """
    p = doc.add_paragraph()
    if alignment is not None:
        p.alignment = alignment
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)

    pPr = p._element.get_or_add_pPr()

    # 首行缩进：w:firstLineChars（Word 按字号自适应）+ w:firstLine（绝对值兜底）
    if first_line_chars:
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            pPr.append(ind)
        ind.set(qn("w:firstLineChars"), str(int(first_line_chars * 100)))
        ind.set(qn("w:firstLine"), str(int(first_line_chars * size * 20)))

    # 行距：倍数模式（w:lineRule="auto"，w:line = 倍数 * 240）
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:line"), str(int(line_spacing * 240)))
    spacing.set(qn("w:lineRule"), "auto")

    run = p.add_run(text)
    set_run_font(run, font_name, size, bold, color)
    return p


# ---------------------------------------------------------------------------
# Red header
# ---------------------------------------------------------------------------

def calc_header_font_size(name: str) -> int:
    """Return the appropriate font size (pt) for an org name used in a red header."""
    n = len(name)
    if n <= 12:
        return 36   # 小初
    elif n <= 17:
        return 26   # 一号
    elif n <= 20:
        return 22   # 二号
    elif n <= 24:
        return 18   # 小二
    else:
        return 16   # 三号


def add_red_separator(doc: Document):
    """Add a paragraph with a red bottom border (the horizontal red line below the header)."""
    para = doc.add_paragraph()
    set_paragraph_spacing(para, 0, before_pt=2, after_pt=2)
    pPr = para._element.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        para._element.insert(0, pPr)
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    spacing.set(qn("w:line"), "0")
    spacing.set(qn("w:lineRule"), "exact")
    pBdr = parse_xml(
        "<w:pBdr " + nsdecls("w") + ">"
        '  <w:bottom w:val="single" w:sz="32" w:space="1" w:color="FF0000"/>'
        "</w:pBdr>"
    )
    pPr.append(pBdr)
    return para


def insert_red_header(doc: Document, org_name: str) -> None:
    """Append a red header block (org name + separator line) to the document.

    Call this immediately after setup_page() and before adding any content.
    Red header font priority: 方正小标宋简体 → 华文中宋 (Word auto-fallback)
    """
    RED = RGBColor(0xFF, 0x00, 0x00)
    fs = calc_header_font_size(org_name)
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = h.add_run(org_name)
    # 字体优先级：方正小标宋简体 → 华文中宋（Word 自动回退）
    set_run_font(run, "方正小标宋简体", fs, color=RED)
    set_paragraph_spacing(h, fs + 4, before_pt=14, after_pt=8)
    set_line_spacing_xml(h, (fs + 4) * 20)
    add_red_separator(doc)


def add_page_break(doc: Document) -> None:
    """Insert a page break before the current paragraph (at the end of document).
    
    Usage: After adding the last paragraph of current page, call this to start a new page.
    
    Example:
        add_para(doc, "正文内容……")
        add_page_break(doc)  # 新内容将从下一页开始
    """
    if doc.paragraphs:
        last_para = doc.paragraphs[-1]
        p = last_para._element
        pPr = p.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p.insert(0, pPr)
        pPr.append(OxmlElement("w:pageBreakBefore"))
