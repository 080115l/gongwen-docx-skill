# -*- coding: utf-8 -*-
"""
verify_docx.py — 校验 .docx 是否真正落地公文排版规范

用法：
    python verify_docx.py 待验文档.docx
    python verify_docx.py 待验文档.docx --quiet     # 只输出结论
返回码：0 通过 / 1 不通过 / 2 参数错误

校验范围：页面与页边距、逐段落字体/字号/行距/段前后/颜色、
逐表格单元格字体/字号/行距、禁止项（超链接/高亮/底纹）。
"""
from __future__ import annotations

import argparse
import sys

from docx import Document
from docx.oxml.ns import qn

FONT_TITLE = "方正小标宋简体"
FONTS_OK = {"方正小标宋简体", "黑体", "楷体_GB2312", "仿宋_GB2312"}
FONT_BODY = "仿宋_GB2312"
LINE_MAIN, LINE_TABLE = "560", "240"
SIZE_MAIN = (22, 16)
SIZE_TABLE = 12


def near(a, b, tol=0.05):
    return abs(a - b) < tol


def run_font(r):
    rPr = r._element.find(qn("w:rPr"))
    if rPr is None:
        return None
    rf = rPr.find(qn("w:rFonts"))
    return rf.get(qn("w:eastAsia")) if rf is not None else None


def spacing_of(p):
    pPr = p._p.find(qn("w:pPr"))
    sp = pPr.find(qn("w:spacing")) if pPr is not None else None
    if sp is None:
        return None, None, None, None
    return (sp.get(qn("w:line")), sp.get(qn("w:lineRule")),
            sp.get(qn("w:before")), sp.get(qn("w:after")))


def indent_of(p):
    pPr = p._p.find(qn("w:pPr"))
    ind = pPr.find(qn("w:ind")) if pPr is not None else None
    return ind.get(qn("w:firstLineChars")) if ind is not None else None


def check(path, quiet=False):
    doc = Document(path)
    errs, warns = [], []

    def log(msg):
        if not quiet:
            print(msg)

    # 1 页面
    sec = doc.sections[0]
    if not near(sec.page_width.cm, 21.0):
        errs.append(f"页宽 {sec.page_width.cm:.2f}cm ≠ 21.0")
    if not near(sec.page_height.cm, 29.7):
        errs.append(f"页高 {sec.page_height.cm:.2f}cm ≠ 29.7")
    for name, m in [("上", sec.top_margin), ("下", sec.bottom_margin),
                    ("左", sec.left_margin), ("右", sec.right_margin)]:
        if not near(m.cm, 2.5):
            errs.append(f"{name}边距 {m.cm:.2f}cm ≠ 2.5")
    log(f"[页面] {sec.page_width.cm:.1f}×{sec.page_height.cm:.1f}cm，四边距 2.5cm")

    # 2 段落
    bad, indented, n_para = [], 0, 0
    for i, p in enumerate(doc.paragraphs):
        if not p.runs:
            continue
        n_para += 1
        line, rule, before, after = spacing_of(p)
        if line != LINE_MAIN or rule != "exact":
            bad.append((i, f"行距 {line}/{rule} ≠ 560/exact", p.text[:12]))
        if before != "0" or after != "0":
            bad.append((i, f"段前后 {before}/{after} ≠ 0", p.text[:12]))
        if indent_of(p) == "200":
            indented += 1
        for r in p.runs:
            if not r.text.strip():
                continue
            if r.font.size is None or round(r.font.size.pt) not in SIZE_MAIN:
                sz = r.font.size.pt if r.font.size else None
                bad.append((i, f"字号 {sz} 非 22/16", r.text[:12]))
            col = r.font.color.rgb if (r.font.color and r.font.color.rgb) else None
            if col is not None and str(col) != "000000":
                bad.append((i, f"颜色 {col} 非黑色", r.text[:12]))
            f = run_font(r)
            if f not in FONTS_OK:
                bad.append((i, f"字体 {f} 非规范字体", r.text[:12]))
    if bad:
        for b in bad[:12]:
            errs.append(f"段落{b[0]} {b[1]}：{b[2]}")
        if len(bad) > 12:
            errs.append(f"……另有 {len(bad) - 12} 处段落异常未列出")
        log(f"[段落] {n_para} 段中有 {len(bad)} 处异常")
    else:
        log(f"[段落] {n_para} 段，字体/字号/行距560exact/段前后0/全黑 全部合规"
            f"（其中 {indented} 段首行缩进 2 字符）")

    # 3 表格
    bad_cell, total_cell = 0, 0
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                total_cell += 1
                for p in cell.paragraphs:
                    line, rule, before, after = spacing_of(p)
                    if line != LINE_TABLE or rule != "atLeast" or before != "0" or after != "0":
                        bad_cell += 1
                    for r in p.runs:
                        if r.font.size is None or round(r.font.size.pt) != SIZE_TABLE:
                            bad_cell += 1
                        if run_font(r) != FONT_BODY:
                            bad_cell += 1
                        col = r.font.color.rgb if (r.font.color and r.font.color.rgb) else None
                        if col is not None and str(col) != "000000":
                            bad_cell += 1
    log(f"[表格] {len(doc.tables)} 表 / {total_cell} 单元格，异常 {bad_cell} 处")
    if bad_cell:
        errs.append(f"表格异常 {bad_cell} 处（应为仿宋_GB2312 小四、行距 240/atLeast）")

    # 4 禁止项
    xml = doc.element.xml
    cnt = {tag: xml.count(f"<{tag}") for tag in ("w:highlight", "w:shd", "w:hyperlink")}
    log(f"[禁止项] highlight={cnt['w:highlight']} shd={cnt['w:shd']} "
        f"hyperlink={cnt['w:hyperlink']}")
    for tag, c in cnt.items():
        if c:
            errs.append(f"存在禁止项 {tag} × {c}")

    # 5 结论
    if errs:
        print("\n=== 结论：不通过 ===")
        for e in errs[:20]:
            print(" -", e)
        if len(errs) > 20:
            print(f" ……共 {len(errs)} 项")
        return 1
    print("\n=== 结论：通过 ===")
    print("页面、字体、字号、行距、段前后、颜色、表格样式、禁止项 全部符合规范。")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="校验 docx 公文排版规范")
    ap.add_argument("docx", nargs="?", help="待校验的 .docx 路径")
    ap.add_argument("--quiet", action="store_true", help="只输出结论")
    args = ap.parse_args(argv)
    if not args.docx:
        print(__doc__)
        return 2
    return check(args.docx, args.quiet)


if __name__ == "__main__":
    sys.exit(main())
