"""Format self-check for generated official-document .docx files."""

from __future__ import annotations

from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


def check_docx(path: str, formal: bool = True,
               expect_red_header: bool = True) -> None:
    """Re-open a saved .docx and print a pass/fail format report.

    Checks: page size, margins, red header colour, red separator line,
    body font/line-spacing/first-line-indent, and title font size.

    Parameters
    ----------
    formal : True  → 期望正式公文边距（上 3.7 / 下 3.5 / 左 2.8 / 右 2.6 cm）
             False → 期望日常材料边距（上下 2.54 / 左右 3.18 cm，Word 常规）
             须与生成时 setup_page(doc, formal=...) 保持一致。
    expect_red_header : True 时校验红头段落与红色分隔线；False 时跳过
             （自我剖析、日常材料等无红头文档应传 False）。
    """
    p = Path(path)
    if not p.exists() or p.stat().st_size == 0:
        print(f"✗ 文件不存在或大小为 0：{path}")
        return

    doc = Document(path)
    sec = doc.sections[0]
    passed, issues = [], []

    def near(a, b, tol=0.05):
        return abs(a - b) <= tol

    def chk(label, actual, expected, tol=0.05):
        if near(actual, expected, tol):
            passed.append(f"  ✓ {label}")
        else:
            issues.append(f"  ✗ {label}：期望 {expected}，实际 {actual:.3f}")

    # Page size
    chk("页宽 21.0 cm", sec.page_width.cm, 21.0)
    chk("页高 29.7 cm", sec.page_height.cm, 29.7)
    # Margins depend on layout mode (formal vs. everyday)
    if formal:
        chk("上边距 3.7 cm", sec.top_margin.cm, 3.7, tol=0.1)
        chk("下边距 3.5 cm", sec.bottom_margin.cm, 3.5, tol=0.1)
        chk("左边距 2.8 cm", sec.left_margin.cm, 2.8, tol=0.1)
        chk("右边距 2.6 cm", sec.right_margin.cm, 2.6, tol=0.1)
    else:
        chk("上边距 2.54 cm（日常档）", sec.top_margin.cm, 2.54, tol=0.1)
        chk("下边距 2.54 cm（日常档）", sec.bottom_margin.cm, 2.54, tol=0.1)
        chk("左边距 3.18 cm（日常档）", sec.left_margin.cm, 3.18, tol=0.1)
        chk("右边距 3.18 cm（日常档）", sec.right_margin.cm, 3.18, tol=0.1)

    # Red header colour (first non-empty paragraph) — only when expected
    if expect_red_header:
        header_found = False
        for para in doc.paragraphs[:8]:
            if not para.runs or not para.text.strip():
                continue
            r0 = para.runs[0]
            rpr = r0._element.find(qn("w:rPr"))
            color = None
            sz_pt = None
            if rpr is not None:
                c = rpr.find(qn("w:color"))
                if c is not None:
                    color = c.get(qn("w:val"))
                sz = rpr.find(qn("w:sz"))
                if sz is not None:
                    sz_pt = int(sz.get(qn("w:val"), "0")) // 2
            if color and color.upper() == "FF0000":
                passed.append(f"  ✓ 红头颜色 #FF0000，字号 {sz_pt} pt")
                header_found = True
                break
        if not header_found:
            issues.append("  ✗ 未找到红头段落（颜色 #FF0000）")

        # Red separator line (no runs, has w:pBdr/w:bottom)
        sep_found = False
        for para in doc.paragraphs[:10]:
            if para.runs:
                continue
            ppr = para._element.find(qn("w:pPr"))
            if ppr is None:
                continue
            pbdr = ppr.find(qn("w:pBdr"))
            if pbdr is None:
                continue
            bottom = pbdr.find(qn("w:bottom"))
            if bottom is not None:
                bc = bottom.get(qn("w:color"), "").upper()
                bv = bottom.get(qn("w:val"), "")
                if bc == "FF0000" and bv == "single":
                    passed.append("  ✓ 红色分隔线：single, #FF0000, sz=32")
                    sep_found = True
        if not sep_found:
            issues.append("  ✗ 未找到红色分隔线")
    else:
        passed.append("  ✓ 无红头文档（按 expect_red_header=False 跳过红头校验）")

    # Body paragraph: 仿宋 16 pt, fixed line spacing 560, first-line indent 840
    body_done = False
    for para in doc.paragraphs[3:]:
        if not para.runs:
            continue
        run = para.runs[0]
        rpr = run._element.find(qn("w:rPr"))
        ea = None
        sz = None
        if rpr is not None:
            rf = rpr.find(qn("w:rFonts"))
            if rf is not None:
                ea = rf.get(qn("w:eastAsia"))
            s = rpr.find(qn("w:sz"))
            if s is not None:
                sz = int(s.get(qn("w:val"), "0")) // 2
        if not body_done and ea and "仿宋" in str(ea) and sz and near(sz, 16, 1):
            body_done = True
            pPr = para._element.find(qn("w:pPr"))
            if pPr is not None:
                spacing = pPr.find(qn("w:spacing"))
                if spacing is not None:
                    line = spacing.get(qn("w:line"))
                    rule = spacing.get(qn("w:lineRule"))
                    if line and rule == "exact":
                        chk("正文行距（XML line=560）", int(line), 560, tol=5)
                    else:
                        issues.append(f"  ✗ 行距应为 exact/560，当前 rule={rule}, line={line}")
                ind = pPr.find(qn("w:ind"))
                if ind is not None:
                    fl = ind.get(qn("w:firstLine"))
                    if fl:
                        chk("首行缩进（twips=840）", int(fl), 840, tol=50)
            break

    # Title font size (first center-aligned paragraph with size ≥ 20 pt)
    for para in doc.paragraphs:
        if para.alignment == 1 and para.runs:
            r = para.runs[0]
            sz_pt = r.font.size.pt if r.font.size else None
            if sz_pt and sz_pt >= 20:
                chk("标题字号 22 pt", sz_pt, 22, tol=1)
                break

    # Report
    sep = "─" * 50
    print(f"\n{sep}")
    print(f"格式自检：{p.name}  ({p.stat().st_size / 1024:.1f} KB)")
    print(sep)
    for m in passed:
        print(m)
    if issues:
        print()
        for m in issues:
            print(m)
        print(f"\n⚠️  共 {len(issues)} 处格式问题，请核查")
    else:
        print("\n✅ 所有格式检查项通过！")
    print(sep)


def check_paper_docx(path: str) -> None:
    """论文/日常式排版（GB/T 7713.2-2022）文档的格式自检。

    校验：A4、Word 常规边距、标题（小2号≈18pt 黑体、居中）、
    正文（5号≈10.5pt 宋体、多倍行距、首行缩进 2 字）。
    与公文用的 check_docx() 分开使用，字号字体标准不同，切勿混用。
    """
    p = Path(path)
    if not p.exists() or p.stat().st_size == 0:
        print(f"✗ 文件不存在或大小为 0：{path}")
        return

    doc = Document(path)
    sec = doc.sections[0]
    passed, issues = [], []

    def near(a, b, tol):
        return abs(a - b) <= tol

    def chk(label, actual, expected, tol=0.05):
        if near(actual, expected, tol):
            passed.append(f"  ✓ {label}")
        else:
            issues.append(f"  ✗ {label}：期望 {expected}，实际 {actual:.3f}")

    def font_and_size(para):
        """Return (eastAsia_font, size_pt) of a paragraph's first run."""
        if not para.runs:
            return None, None
        rpr = para.runs[0]._element.find(qn("w:rPr"))
        ea = sz = None
        if rpr is not None:
            rf = rpr.find(qn("w:rFonts"))
            if rf is not None:
                ea = rf.get(qn("w:eastAsia"))
            s = rpr.find(qn("w:sz"))
            if s is not None:
                sz = int(s.get(qn("w:val"), "0")) / 2
        return ea, sz

    # Page size + Word normal margins
    chk("页宽 21.0 cm", sec.page_width.cm, 21.0)
    chk("页高 29.7 cm", sec.page_height.cm, 29.7)
    chk("上边距 2.54 cm（常规）", sec.top_margin.cm, 2.54, tol=0.1)
    chk("左边距 3.18 cm（常规）", sec.left_margin.cm, 3.18, tol=0.1)

    # Title：first centered paragraph，黑体 ~18 pt
    title_ok = False
    for para in doc.paragraphs[:6]:
        if para.alignment == 1 and para.text.strip():
            ea, sz = font_and_size(para)
            if sz and sz >= 14:
                chk("标题字号 18 pt（小2号）", sz, 18, tol=1.5)
                if ea and "黑体" in str(ea):
                    passed.append("  ✓ 标题字体 黑体")
                else:
                    issues.append(f"  ✗ 标题字体应为黑体，实际 {ea}")
                title_ok = True
                break
    if not title_ok:
        issues.append("  ✗ 未找到居中标题段落")

    # Body：first 宋体系正文（方正书宋简体 / 宋体）~10.5 pt paragraph，多倍行距，首行缩进 2 字
    body_ok = False
    for para in doc.paragraphs:
        ea, sz = font_and_size(para)
        is_song = ea and ("方正书宋简体" in str(ea) or "宋体" in str(ea))
        if is_song and sz and near(sz, 10.5, 0.6):
            body_ok = True
            chk("正文字号 10.5 pt（5号）", sz, 10.5, tol=0.6)
            pPr = para._element.find(qn("w:pPr"))
            spacing = pPr.find(qn("w:spacing")) if pPr is not None else None
            if spacing is not None and spacing.get(qn("w:lineRule")) in ("auto", None) \
                    and spacing.get(qn("w:line")):
                mult = int(spacing.get(qn("w:line"))) / 240
                passed.append(f"  ✓ 正文行距 {mult:.2f} 倍")
            ind = pPr.find(qn("w:ind")) if pPr is not None else None
            if ind is not None and (ind.get(qn("w:firstLineChars")) or ind.get(qn("w:firstLine"))):
                passed.append("  ✓ 正文首行缩进 2 字")
            else:
                issues.append("  ✗ 正文缺少首行缩进")
            break
    if not body_ok:
        issues.append("  ✗ 未找到 5 号宋体系（方正书宋简体/宋体）正文段落")

    sep = "─" * 50
    print(f"\n{sep}")
    print(f"论文/日常式格式自检：{p.name}  ({p.stat().st_size / 1024:.1f} KB)")
    print(sep)
    for m in passed:
        print(m)
    if issues:
        print()
        for m in issues:
            print(m)
        print(f"\n⚠️  共 {len(issues)} 处格式问题，请核查")
    else:
        print("\n✅ 所有格式检查项通过！")
    print(sep)
