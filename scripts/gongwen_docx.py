# -*- coding: utf-8 -*-
"""
gongwen_docx — 生成符合中国党政机关公文排版规范的 .docx

用法一（Markdown → docx，推荐）：
    python gongwen_docx.py --md 正文.md -o 输出.docx
用法二（JSON → docx，适合程序化调用）：
    python gongwen_docx.py --json 任务.json -o 输出.docx
用法三（作为库调用）：
    from gongwen_docx import GongwenDoc
    d = GongwenDoc(title="关于XX的报告")
    d.h1("一、总体情况"); d.body("……")
    d.save("out.docx")

排版规范（硬性，勿改）：
    A4 / 四边距 2.5cm / 行距固定 28 磅 / 段前段后 0 行
    总标题  方正小标宋简体 二号 居中 不加粗
    一级标题 黑体        三号 不加粗 首行缩进2字符 两端对齐
    二级标题 楷体_GB2312  三号 加粗   首行缩进2字符 两端对齐
    正文    仿宋_GB2312  三号 首行缩进2字符 两端对齐
    表格    仿宋_GB2312  小四 行距最小值12磅
    全文黑色，无超链接、无高亮、无底纹
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---------------------------------------------------------------- 规范常量

FONT_TITLE = "方正小标宋简体"
FONT_H1 = "黑体"
FONT_H2 = "楷体_GB2312"
FONT_BODY = "仿宋_GB2312"

SIZE_TITLE = 22      # 二号
SIZE_H = 16          # 三号
SIZE_TABLE = 12      # 小四

LINE_MAIN = 560      # 28 磅 × 20
LINE_TABLE = 240     # 12 磅 × 20

PAGE_W_CM = 21.0
PAGE_H_CM = 29.7
MARGIN_CM = 2.5
TEXT_W_CM = PAGE_W_CM - 2 * MARGIN_CM   # 版心宽 16cm

REQUIRED_FONTS = (FONT_TITLE, FONT_H1, FONT_H2, FONT_BODY)


# ---------------------------------------------------------------- 底层排版

def style_run(run, font_cn: str, size_pt: float, bold: bool = False) -> None:
    """字体必须同时设 ascii/hAnsi/eastAsia/cs，仅设 font.name 对中文无效。"""
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.color.rgb = RGBColor(0, 0, 0)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), font_cn)
    # 清除可能继承来的高亮/底纹
    for tag in ("w:highlight", "w:shd"):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)


def set_para_spacing(p, line_twips: int, rule: str) -> None:
    """行距 + 段前段后 0 行。用 get_or_add_* 保证 pPr 子元素 schema 顺序正确。"""
    pPr = p._p.get_or_add_pPr()
    spacing = pPr.get_or_add_spacing()
    spacing.set(qn("w:line"), str(line_twips))
    spacing.set(qn("w:lineRule"), rule)
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:beforeLines"), "0")
    spacing.set(qn("w:afterLines"), "0")


def set_indent_chars(p, chars: int = 200) -> None:
    """首行缩进按字符计（200 = 2 字符）。"""
    pPr = p._p.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    ind.set(qn("w:firstLineChars"), str(chars))
    ind.set(qn("w:firstLine"), "640")   # 兼容不认字符单位的阅读器（16pt×2×20）


def clear_indent(p) -> None:
    pPr = p._p.get_or_add_pPr()
    ind = pPr.get_or_add_ind()
    for attr in ("w:firstLineChars", "w:firstLine"):
        if ind.get(qn(attr)) is not None:
            ind.attrib.pop(qn(attr), None)


def _set_fixed_layout(table, widths_cm) -> None:
    """让列宽真正生效（autofit + tblLayout 缺一不可）。"""
    table.autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")
    for row in table.rows:
        for i, w in enumerate(widths_cm):
            if i < len(row.cells):
                row.cells[i].width = Cm(w)
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))


# ---------------------------------------------------------------- 文档对象

class GongwenDoc:
    """公文式 docx 构建器。所有 add_* 方法内部已完成字体/字号/行距/缩进设置。"""

    def __init__(self, title: str | None = None, cell_align: str = "center"):
        self.doc = Document()
        self._setup_page()
        self._setup_normal()
        self.cell_align = cell_align
        if title:
            self.title(title)

    # -- 基础设置

    def _setup_page(self):
        sec = self.doc.sections[0]
        sec.page_width = Cm(PAGE_W_CM)
        sec.page_height = Cm(PAGE_H_CM)
        sec.top_margin = Cm(MARGIN_CM)
        sec.bottom_margin = Cm(MARGIN_CM)
        sec.left_margin = Cm(MARGIN_CM)
        sec.right_margin = Cm(MARGIN_CM)

    def _setup_normal(self):
        normal = self.doc.styles["Normal"]
        normal.font.name = FONT_BODY
        normal.font.size = Pt(SIZE_H)
        rPr = normal.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
            rFonts.set(qn(attr), FONT_BODY)

    # -- 内容块

    def title(self, text: str):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_para_spacing(p, LINE_MAIN, "exact")
        clear_indent(p)
        style_run(p.add_run(text), FONT_TITLE, SIZE_TITLE, bold=False)
        return p

    def h1(self, text: str):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_para_spacing(p, LINE_MAIN, "exact")
        set_indent_chars(p, 200)
        style_run(p.add_run(text), FONT_H1, SIZE_H, bold=False)
        return p

    def h2(self, text: str):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_para_spacing(p, LINE_MAIN, "exact")
        set_indent_chars(p, 200)
        style_run(p.add_run(text), FONT_H2, SIZE_H, bold=True)
        return p

    def body(self, text: str):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_para_spacing(p, LINE_MAIN, "exact")
        set_indent_chars(p, 200)
        style_run(p.add_run(text), FONT_BODY, SIZE_H, bold=False)
        return p

    def note(self, text: str):
        """无缩进的注释行，用于表注、资料来源条目。"""
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_para_spacing(p, LINE_MAIN, "exact")
        clear_indent(p)
        style_run(p.add_run(text), FONT_BODY, SIZE_H, bold=False)
        return p

    def blank(self):
        p = self.doc.add_paragraph()
        set_para_spacing(p, LINE_MAIN, "exact")
        style_run(p.add_run(""), FONT_BODY, SIZE_H)
        return p

    def table(self, headers, rows, widths=None, align=None):
        ncol = len(headers)
        t = self.doc.add_table(rows=1, cols=ncol)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.style = "Table Grid"
        align = align or self.cell_align
        para_align = {
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "left": WD_ALIGN_PARAGRAPH.LEFT,
        }.get(align, WD_ALIGN_PARAGRAPH.CENTER)

        def fill(cell, text):
            p = cell.paragraphs[0]
            # cell.text="" 会留下无格式空 run，必须直接移除
            for old in list(p.runs):
                old._element.getparent().remove(old._element)
            p.alignment = para_align
            set_para_spacing(p, LINE_TABLE, "atLeast")
            clear_indent(p)
            style_run(p.add_run(str(text)), FONT_BODY, SIZE_TABLE, bold=False)

        for i, h in enumerate(headers):
            fill(t.rows[0].cells[i], h)
        for row in rows:
            cells = t.add_row().cells
            for i, v in enumerate(row[:ncol]):
                fill(cells[i], v)

        if not widths:
            widths = [TEXT_W_CM / ncol] * ncol
        else:
            total = sum(widths)
            if total > TEXT_W_CM:                       # 超版心按比例压缩
                widths = [w * TEXT_W_CM / total for w in widths]
        _set_fixed_layout(t, widths)
        return t

    # -- 输出

    def save(self, path: str) -> str:
        d = os.path.dirname(os.path.abspath(path))
        if d:
            os.makedirs(d, exist_ok=True)
        self.doc.save(path)
        return path


# ---------------------------------------------------------------- Markdown 解析

_TABLE_SEP = re.compile(r"^\|[\s:\-\|]+\|$")
_STRIP = [
    (re.compile(r"\*\*(.+?)\*\*"), r"\1"),
    (re.compile(r"(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)"), r"\1"),
    (re.compile(r"`(.+?)`"), r"\1"),
    (re.compile(r"\[([^\]]+)\]\([^)]*\)"), r"\1"),
]


def _clean(text: str) -> str:
    """去掉行内 Markdown 标记——公文正文不加粗、不着色、不带超链接。"""
    for pat, rep in _STRIP:
        text = pat.sub(rep, text)
    return text.strip()


def parse_markdown(md: str):
    """把 Markdown 解析为 (title, [blocks])。

    映射：# → 总标题，## → 一级标题，### / #### → 二级标题，
          | 表格 | → 表格，> 引用 → 无缩进注释，其余段落 → 正文。
    列表项转为正文段落（公文不用项目符号），保留原有序号。
    """
    lines = md.replace("\r\n", "\n").split("\n")
    title, blocks = None, []
    i = 0
    while i < len(lines):
        raw = lines[i]
        s = raw.strip()

        if not s:
            i += 1
            continue

        # 表格：连续的 | 行
        if s.startswith("|") and s.endswith("|"):
            tbl = []
            while i < len(lines):
                cur = lines[i].strip()
                if not (cur.startswith("|") and cur.endswith("|")):
                    break
                if not _TABLE_SEP.match(cur.replace(" ", "")):
                    cells = [c.strip() for c in cur.strip("|").split("|")]
                    tbl.append([_clean(c) for c in cells])
                i += 1
            if len(tbl) >= 2:
                w = max(len(r) for r in tbl)
                tbl = [r + [""] * (w - len(r)) for r in tbl]
                blocks.append({"type": "table", "headers": tbl[0], "rows": tbl[1:]})
            elif tbl:
                blocks.append({"type": "body", "text": " ".join(tbl[0])})
            continue

        # 标题
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            level, text = len(m.group(1)), _clean(m.group(2))
            if level == 1 and title is None:
                title = text
            elif level <= 2:
                blocks.append({"type": "h1", "text": text})
            else:
                blocks.append({"type": "h2", "text": text})
            i += 1
            continue

        # 引用 → 注释行
        if s.startswith(">"):
            blocks.append({"type": "note", "text": _clean(s.lstrip("> ").strip())})
            i += 1
            continue

        # 列表 → 正文
        m = re.match(r"^([-*+]|\d+[.)])\s+(.*)$", s)
        if m:
            mark = m.group(1)
            # 无序列表去掉项目符号（公文不用项目符号），有序保留序号
            prefix = "" if mark in "-*+" else mark + " "
            blocks.append({"type": "body", "text": prefix + _clean(m.group(2))})
            i += 1
            continue

        # 普通段落：把被硬换行切断的连续行合并
        buf = [s]
        i += 1
        while i < len(lines):
            nxt = lines[i].strip()
            if (not nxt or nxt.startswith(("#", "|", ">"))
                    or re.match(r"^([-*+]|\d+[.)])\s+", nxt)):
                break
            buf.append(nxt)
            i += 1
        merged = ""
        for seg in buf:
            if merged and merged[-1].isascii() and merged[-1].isalnum() \
                    and seg[:1].isascii() and seg[:1].isalnum():
                merged += " "          # 英文断行补空格，中文直接拼接
            merged += seg
        blocks.append({"type": "body", "text": _clean(merged)})

    return title, blocks


# ---------------------------------------------------------------- 字体检测

# 规范字体名 → (精确名关键字, 可接受的基础替代字体关键字)
FONT_HINTS = {
    FONT_TITLE: (("方正小标宋简体", "fzxiaobiaosong", "fzxbsjw"), ()),
    FONT_H1: (("黑体", "simhei"), ()),
    FONT_H2: (("楷体_gb2312", "楷体gb2312"), ("楷体", "kaiti", "simkai", "kaiu")),
    FONT_BODY: (("仿宋_gb2312", "仿宋gb2312"), ("仿宋", "fangsong", "simfang", "fzfs")),
}


def _font_index():
    """返回小写的字体名索引字符串。Windows 注册表值名与文件名都会收录。"""
    if sys.platform != "win32":
        return None
    parts = []
    try:
        import winreg
        key = winreg.OpenKey(
            winreg.HKEY_LOCAL_MACHINE,
            r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts",
        )
        n = winreg.QueryInfoKey(key)[1]
        for k in range(n):
            vname, vdata, _ = winreg.EnumValue(key, k)
            parts.append(str(vname))
            parts.append(str(vdata))
        winreg.CloseKey(key)
    except Exception:
        font_dir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        try:
            parts = os.listdir(font_dir)
        except Exception:
            return None
    return " ".join(parts).lower()


def font_report():
    """返回 (精确缺失列表, {字体: 可用的基础替代}) 。非 Windows 返回 (None, {})。"""
    blob = _font_index()
    if blob is None:
        return None, {}
    missing, fallback = [], {}
    for font, (exact, alias) in FONT_HINTS.items():
        if any(k in blob for k in exact):
            continue
        missing.append(font)
        hit = next((k for k in alias if k in blob), None)
        if hit:
            fallback[font] = hit
    return missing, fallback


def missing_fonts():
    """兼容旧接口：返回精确缺失的规范字体列表。"""
    return font_report()[0]


# ---------------------------------------------------------------- 渲染

def render(blocks, out_path: str, title=None, font_note=False, cell_align="center"):
    d = GongwenDoc(title=title, cell_align=cell_align)
    for b in blocks:
        t = b.get("type", "body")
        if t == "title":
            d.title(b["text"])
        elif t == "h1":
            d.h1(b["text"])
        elif t == "h2":
            d.h2(b["text"])
        elif t == "note":
            d.note(b["text"])
        elif t == "blank":
            d.blank()
        elif t == "table":
            d.table(b["headers"], b["rows"], b.get("widths"), b.get("align"))
        else:
            d.body(b.get("text", ""))

    if font_note:
        miss, fb = font_report()
        if miss is None:
            d.note("排版说明：文档已按公文排版规范写入字体、字号、行距与缩进参数。")
        elif miss:
            txt = "排版说明：本机未安装" + "、".join("“%s”" % f for f in miss)
            if fb:
                txt += "（现有基础字体可替代：%s）" % "、".join(sorted(set(fb.values())))
            txt += ("，Word 打开时相关文字将由系统字体替代显示；"
                    "在装有上述字体的机器上打开可正常呈现。"
                    "除字体渲染外，页面、行距、字号、缩进等参数均已按规范写入。")
            d.note(txt)
        else:
            d.note("排版说明：文档已按公文排版规范写入字体、字号、行距与缩进参数，本机字体齐全。")

    return d.save(out_path)


DEMO_MD = """# 关于加强XX工作报告有关事项的通知

## 一、总体情况

为规范公文排版，现将有关事项通知如下，请各部门结合实际认真执行。本文档由 gongwen-docx 技能自动生成，用于验证排版参数是否落地。

### （一）适用范围

适用于通知、报告、请示、纪要、方案等各类正式行文材料，不适用于内部便签、会议记录草稿等非正式文本。

### （二）执行要求

各部门应当在文件签发前完成排版校验，确认字体、行距、缩进、表格样式均符合规范后再行报送。

## 二、主要事项

| 事项 | 责任部门 | 完成时限 |
|---|---|---|
| 模板统一 | 办公室 | 本月底前 |
| 格式校验 | 各业务部门 | 持续执行 |

> 注：表格内文字统一为仿宋_GB2312 小四，行距最小值 12 磅。

## 三、其他要求

执行中遇有问题，请及时反馈至办公室。

## 附录：资料来源索引

> 1. 本示例为技能自带演示文本，无外部引用。
"""


def main(argv=None):
    ap = argparse.ArgumentParser(
        description="生成符合党政机关公文排版规范的 docx",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    src = ap.add_mutually_exclusive_group()
    src.add_argument("--md", help="Markdown 源文件路径")
    src.add_argument("--json", dest="json_path", help="JSON 任务文件路径")
    src.add_argument("--demo", action="store_true", help="用内置示例文本生成演示文档")
    ap.add_argument("-o", "--out", help="输出 docx 路径")
    ap.add_argument("--title", help="覆盖总标题")
    ap.add_argument("--font-note", action="store_true", help="文末追加字体缺失说明段")
    ap.add_argument("--cell-align", choices=["center", "left"], default="center",
                    help="表格单元格对齐，长文本建议 left")
    ap.add_argument("--check-fonts", action="store_true", help="只检测本机规范字体是否齐全")
    args = ap.parse_args(argv)

    if args.check_fonts:
        miss, fb = font_report()
        if miss is None:
            print("非 Windows 环境，跳过字体检测。")
        elif miss:
            print("精确规范字体缺失：" + "、".join(miss))
            for k, v in fb.items():
                print(f"  - {k} 可由 {v} 基础字体替代显示")
        else:
            print("规范字体齐全。")
        return 0

    if not (args.md or args.json_path or args.demo):
        ap.print_help()
        return 2

    if args.json_path:
        with open(args.json_path, encoding="utf-8") as f:
            cfg = json.load(f)
        title = args.title or cfg.get("title")
        blocks = cfg.get("blocks", [])
        out = args.out or cfg.get("output") or "gongwen_output.docx"
    elif args.demo:
        title, blocks = parse_markdown(DEMO_MD)
        out = args.out or "gongwen_demo.docx"
    else:
        with open(args.md, encoding="utf-8") as f:
            title, blocks = parse_markdown(f.read())
        out = args.out or os.path.splitext(args.md)[0] + ".docx"

    if args.title:
        title = args.title
    if not title:
        print("[警告] 未识别到总标题：请在 Markdown 首行使用 “# 标题” 或传 --title。")

    path = render(blocks, out, title=title, font_note=args.font_note,
                  cell_align=args.cell_align)
    print("SAVED:", os.path.abspath(path))
    print("EXISTS:", os.path.exists(path), "SIZE:", os.path.getsize(path))

    miss, fb = font_report()
    if miss:
        print("[提示] 本机未安装精确规范字体：" + "、".join(miss) +
              "（参数已照规范写入；加 --font-note 可在文末附说明）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
