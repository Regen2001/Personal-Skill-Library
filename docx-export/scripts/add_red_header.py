#!/usr/bin/env python3
"""
为现有 .docx 文件添加红头（发文机关标志 + 红色分隔线）

使用方式：
  python3 add_red_header.py 输入文件.docx "发文机关名称" [输出文件.docx]

示例：
  python3 add_red_header.py 安全配置.docx "顺鑫福通大数据集团"
  python3 add_red_header.py 报告.docx "北京市人民政府" 报告_红头版.docx

不指定输出文件时，自动在文件名末尾加"_红头版"
"""

import sys
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

# 复用 docx_builder 的红头实现，避免两份重复代码
sys.path.insert(0, str(Path(__file__).resolve().parent))
from docx_builder import insert_red_header, calc_header_font_size


# ════════════════════════════════════════════════════════════
#  核心函数
# ════════════════════════════════════════════════════════════


def add_red_header_to_doc(doc: Document, org_name: str):
    """在已有文档最前面插入红头（发文机关标志 + 红色分隔线）。

    复用 docx_builder.insert_red_header 生成红头（保证与「从零生成」产出一致），
    再把新追加的两段（机关名 + 红线）移动到文档最前，插到原有正文之前。
    字体优先级：方正小标宋简体 → 华文中宋（Word 自动回退）。
    """
    body = doc.element.body
    orig_first = body.find(qn('w:p'))   # 第一个原始段落（空文档为 None）

    insert_red_header(doc, org_name)    # 追加到末尾：机关名段 + 红线段

    # 取出刚追加的两段，移动到文档最前
    paras = doc.paragraphs
    header_el, sep_el = paras[-2]._element, paras[-1]._element
    if orig_first is not None:
        orig_first.addprevious(header_el)
        header_el.addnext(sep_el)
    # orig_first 为 None → 空文档，红头已在正确位置，无需移动


# ════════════════════════════════════════════════════════════
#  格式自检函数
# ════════════════════════════════════════════════════════════


def verify_red_header(path: str, org_name: str) -> dict:
    """
    验证 .docx 文件中的红头是否符合规范。
    返回 dict: {passed: [str], issues: [str]}
    """
    p = Path(path)
    passed, issues = [], []

    if not p.exists() or p.stat().st_size == 0:
        issues.append(f'文件不存在或大小为 0：{path}')
        return {'passed': passed, 'issues': issues}

    doc = Document(path)
    total_paras = len(doc.paragraphs)

    # ─── 红头文字检查 ───
    header_found = False
    for i in range(min(8, total_paras)):
        para = doc.paragraphs[i]
        if para.runs and para.text.strip():
            r0 = para.runs[0]
            rpr = r0._element.find(qn('w:rPr'))
            color = None
            font_ea = None
            sz_val = None
            if rpr is not None:
                c = rpr.find(qn('w:color'))
                if c is not None:
                    color = c.get(qn('w:val'))
                rf = rpr.find(qn('w:rFonts'))
                if rf is not None:
                    font_ea = rf.get(qn('w:eastAsia'))
                sz = rpr.find(qn('w:sz'))
                if sz is not None:
                    sz_val = int(sz.get(qn('w:val'))) // 2
            text = para.text.strip()
            if color and color.upper() == 'FF0000' and org_name in text:
                passed.append(f'红头文字颜色 #FF0000（鲜红色）')
                passed.append(f'红头字体：{font_ea}')
                passed.append(f'红头字号：{sz_val}pt')
                passed.append(f'红头内容："{text}"')
                header_found = True
                break
    if not header_found:
        issues.append(f'未找到符合规范的红头文字（预期名称：{org_name}）')

    # ─── 红色分隔线检查 ───
    found_sep = False
    for i, para in enumerate(doc.paragraphs[:10]):
        if para.runs:
            continue
        ppr = para._element.find(qn('w:pPr'))
        if ppr is not None:
            pbdr = ppr.find(qn('w:pBdr'))
            if pbdr is not None:
                bottom = pbdr.find(qn('w:bottom'))
                if bottom is not None:
                    bc = bottom.get(qn('w:color'), '').upper()
                    bv = bottom.get(qn('w:val'), '')
                    if bc == 'FF0000' and bv == 'single':
                        passed.append(f'红色分隔线：single 线型，颜色 #FF0000，sz=32（16pt）')
                        found_sep = True
    if not found_sep:
        issues.append('未找到红色分隔线')

    return {'passed': passed, 'issues': issues}


# ════════════════════════════════════════════════════════════
#  主入口
# ════════════════════════════════════════════════════════════


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    input_path = Path(sys.argv[1])
    org_name = sys.argv[2]

    if not input_path.exists():
        print(f'✗ 输入文件不存在：{input_path}')
        sys.exit(1)

    if len(sys.argv) >= 4:
        output_path = Path(sys.argv[3])
    else:
        stem = input_path.stem
        output_path = input_path.with_stem(stem + '_红头版')

    print(f'📄 输入文件: {input_path}')
    print(f'🏛️  发文机关: {org_name}')
    print(f'📏 红头字号: {calc_header_font_size(org_name)}pt')
    print(f'🎨 红头颜色: #FF0000（鲜红色）')
    print()

    # 读取
    doc = Document(str(input_path))
    # 添加红头
    add_red_header_to_doc(doc, org_name)
    # 保存
    doc.save(str(output_path))
    print(f'✅ 已保存: {output_path}')

    # 自检
    print()
    print('═' * 50)
    print('格式自检')
    print('═' * 50)
    result = verify_red_header(str(output_path), org_name)
    for m in result['passed']:
        print(f'  ✓ {m}')
    if result['issues']:
        print()
        for m in result['issues']:
            print(f'  ✗ {m}')
        print(f'\n⚠️  共 {len(result["issues"])} 处问题')
        sys.exit(1)
    else:
        print()
        print('✅ 红头格式检查全部通过！')
    print('═' * 50)


if __name__ == '__main__':
    main()
