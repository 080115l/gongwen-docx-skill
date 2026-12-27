---
name: gongwen-docx
display_name: 公文排版 Word 生成器
display_name_en: Official Document DOCX Formatter
version: "1.0.0"
description: 生成严格执行中国党政机关公文排版规范的 Word(.docx)。当用户明确要求"公文格式""党政机关公文排版规范""按公文标准排版"，或要求把正式行文材料（通知、报告、请示、批复、纪要、方案、可行性研究报告、汇报材料）导出为符合国标版式的 Word 时使用。规范：A4、四边距2.5cm、行距固定28磅、段前段后0行；总标题方正小标宋简体二号居中不加粗；一级标题黑体三号不加粗首行缩进2字符；二级标题楷体_GB2312三号加粗首行缩进2字符；正文仿宋_GB2312三号首行缩进2字符两端对齐；表格全部文字仿宋_GB2312小四、行距最小值12磅；全文纯黑、无超链接、无高亮、无底纹。输入支持 Markdown 或 JSON。
description_zh: 把 Markdown 或 JSON 转成符合党政机关公文排版规范的 Word 文档，自带排版校验，逐段落逐单元格核对字体、字号、行距与缩进，不靠肉眼判断。
description_en: Convert Markdown or JSON into Word documents that follow Chinese official document formatting standards. Ships with a validator that checks fonts, sizes, line spacing and indentation paragraph by paragraph, so compliance is verified rather than assumed.
---

# 公文排版 DOCX 生成

把结构化文本转成符合党政机关公文排版规范的 `.docx`，并给出可复核的校验结果。

## 何时使用

**只在用户明确要求"公文格式"或"按党政机关公文规范排版"时启用。**

普通 Word 交付（一般报告、说明、清单）不要套用本技能——公文格式的三号字、28 磅固定行距在普通文档里会显得空而笨重。普通 Word 用轻量默认即可：段前段后 0 行、单倍行距、标题加粗区分层级、不做字体字号美化。

典型触发语：公文格式、公文排版、党政机关公文、红头文件版式、按国标排版、GB/T 9704。

## 硬性排版参数（不得自行调整）

| 项目 | 参数 |
|---|---|
| 页面 | A4（21.0 × 29.7 cm） |
| 页边距 | 上/下/左/右 均 2.5 cm |
| 行距 | 固定 28 磅 → `w:spacing w:line="560" w:lineRule="exact"` |
| 段前/段后 | 统一 0 行 → `w:before="0" w:after="0"`（标题、正文、表格段均适用） |
| 总标题 | 方正小标宋简体，二号 22pt，居中，不加粗 |
| 一级标题 | 黑体，三号 16pt，不加粗，首行缩进 2 字符，两端对齐 |
| 二级标题 | 楷体_GB2312，三号 16pt，**加粗**，首行缩进 2 字符，两端对齐 |
| 正文 | 仿宋_GB2312，三号 16pt，首行缩进 2 字符（`w:firstLineChars="200"`），两端对齐（`w:jc="both"`） |
| 表格文字 | **全部**文字（含表头）仿宋_GB2312，小四 12pt，不加粗 |
| 表格行距 | 最小值 12 磅 → `w:line="240" w:lineRule="atLeast"` |
| 颜色 | 全文 `#000000`；禁止超链接着色、`w:highlight` 高亮、`w:shd` 底纹 |

字号换算：二号=22pt，三号=16pt，小四=12pt。行距 twips = 磅值 × 20（28 磅=560，12 磅=240）。

## 快速开始

```bash
# 0) 自检（装完先跑一次，确认环境可用）
python scripts/selftest.py

# 1) Markdown → docx（推荐）
python scripts/gongwen_docx.py --md 正文.md -o 输出.docx

# 2) JSON → docx（程序化调用）
python scripts/gongwen_docx.py --json 任务.json -o 输出.docx

# 3) 用内置示例试跑
python scripts/gongwen_docx.py --demo -o demo.docx

# 4) 只检测本机规范字体是否齐全
python scripts/gongwen_docx.py --check-fonts

# 5) 校验既有 docx 是否符合规范
python scripts/verify_docx.py 待验文档.docx
```

依赖：`python-docx >= 1.1`（`pip install python-docx`）。无需 Word 或 WPS。

## Markdown 输入约定

| Markdown 写法 | 输出为 |
|---|---|
| `# 标题`（首个一级标题） | 总标题 |
| `## 一、xxx` | 一级标题（黑体） |
| `### （一）xxx` / `#### xxx` | 二级标题（楷体加粗） |
| 普通段落 | 正文（首行缩进 2 字符） |
| `\| 表头 \|` 连续行 + `\|---\|` 分隔行 | 表格（自动补奇列、超版心按比例压缩） |
| `> 注释` | 无缩进注释行（表注、来源条目） |
| `- 列表项` | 正文段落，去掉项目符号（公文不用项目符号） |
| `1. 列表项` | 正文段落，保留序号 |
| 行内 `**粗**`、`*斜*`、`` `码` ``、`[文字](url)` | 去标记，只留文字（公文正文不加粗、不带链接） |

被硬换行切断的连续行会自动合并为一段（中文直接拼接，英文补空格）。

## JSON 输入约定

```json
{
  "title": "总标题",
  "output": "out.docx",
  "blocks": [
    {"type": "h1",   "text": "一、基本情况"},
    {"type": "h2",   "text": "（一）总体进展"},
    {"type": "body", "text": "正文段落……"},
    {"type": "note", "text": "注：数据截至2026年9月30日。"},
    {"type": "blank"},
    {"type": "table", "headers": ["工作事项","完成情况"], "rows": [["阶段性任务","已完成"]],
     "widths": [6.0,10.0], "align": "left"}
  ]
}
```

`widths` 单位为 cm，总计超过 16cm（版心宽）时按比例压缩；`align` 取 `center`（默认）或 `left`，长文本列建议 `left`。

## 作为库调用

```python
from gongwen_docx import GongwenDoc

d = GongwenDoc(title="关于XX工作的报告")
d.h1("一、总体情况")
d.h2("（一）主要进展")
d.body("……")
d.note("注：……")
d.table(["指标", "完成情况"], [["投资规模", "6.8亿元"]], widths=[8.0, 8.0], align="left")
d.save("out.docx")
```

## 实现要点：三个必踩的坑

1. **两端对齐不能用 `WD_ALIGN_PARAGRAPH.BOTH`** —— 新版 python-docx 无此属性，须用 `WD_ALIGN_PARAGRAPH.JUSTIFY`（映射为 `w:val="both"`）。

2. **`cell.text = ""` 会留下一个无格式的空 run** —— 它会被 `cell.paragraphs[0].runs[0]` 取到，导致表格字体设置看似失效。正确做法是直接移除已有 run：
   ```python
   for old in list(p.runs):
       old._element.getparent().remove(old._element)
   ```

3. **字体必须同时设 ascii / hAnsi / eastAsia / cs 四个属性**，只设 `run.font.name` 对中文无效：
   ```python
   rPr = run._element.get_or_add_rPr()
   rFonts = rPr.find(qn("w:rFonts")) or OxmlElement("w:rFonts")
   for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
       rFonts.set(qn(attr), font_cn)
   ```

另有一条：`w:spacing` / `w:ind` 必须按 schema 顺序插入 `pPr`，用 python-docx 的 `pPr.get_or_add_spacing()` / `pPr.get_or_add_ind()`，不要手工 `append`。

## 字体缺失处理

规范字体中，Windows 通常只自带黑体（simhei），**通常没有**方正小标宋简体、仿宋_GB2312、楷体_GB2312。

处理原则：

- **照常把规范字体名写入 docx**，不要静默替换成宋体。文档在装有字体的机器上打开即正确。
- 用 `--font-note` 在文末附一段排版说明，注明本机缺哪些字体、以何替代；或在交付时口头告知用户。
- `--check-fonts` 会区分"精确缺失"与"有无基础字体可替代"（仿宋 / 楷体 / 黑体）。

## 生成后必做校验

```bash
python scripts/verify_docx.py 输出.docx
```

校验页面与页边距、逐段落字体/字号/行距/段前后/颜色、逐表格单元格字体/字号/行距、以及 hyperlink / highlight / shd 禁止项。

**不要凭"脚本跑通了、文件生成了"就认为排版正确。** 校验返回非 0 必须修到 0 再交付。

## 范围边界

- 只处理正文版式（标题层级、正文、表格、注释）。**不含**版记、页码、红头、发文机关标志、主题词、抄送、印发机关等完整公文版式要素——这些需要另行排版，不要默认承诺。
- 不负责内容质量、事实核查、来源标注；本技能只管"排版参数是否落地"。
- 不支持 `.doc` 旧格式输出，只产出 `.docx`。
