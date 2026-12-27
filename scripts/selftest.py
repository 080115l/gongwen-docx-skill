# -*- coding: utf-8 -*-
"""
selftest.py — 一条命令自检：生成演示文档并校验排版

用法：
    python scripts/selftest.py
退出码：0 通过 / 1 失败
"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from gongwen_docx import DEMO_MD, parse_markdown, render, font_report  # noqa: E402
from verify_docx import check  # noqa: E402


def main():
    tmp = tempfile.mkdtemp(prefix="gongwen_selftest_")
    out = os.path.join(tmp, "selftest.docx")

    title, blocks = parse_markdown(DEMO_MD)
    print(f"1) 解析 Markdown：标题 = {title!r}，内容块 {len(blocks)} 个")
    types = {}
    for b in blocks:
        types[b["type"]] = types.get(b["type"], 0) + 1
    print(f"   块类型分布：{types}")

    render(blocks, out, title=title)
    print(f"2) 生成 docx：{out}（{os.path.getsize(out)} 字节）")

    miss, fb = font_report()
    if miss:
        print("3) 字体检查：本机缺 " + "、".join(miss) +
              ("（有基础替代：" + "、".join(sorted(set(fb.values()))) + "）" if fb else ""))
    else:
        print("3) 字体检查：规范字体齐全")

    print("4) 排版校验：")
    rc = check(out, quiet=False)
    print("\n自检结果：", "通过" if rc == 0 else "失败")
    if rc == 0:
        print(f"样例文件保留在：{out}")
    return rc


if __name__ == "__main__":
    sys.exit(main())
