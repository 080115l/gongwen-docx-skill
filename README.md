# gongwen-docx · 公文排版 Word 生成器

把 Markdown 或 JSON 转成符合中国党政机关公文排版规范的 Word 文档，并自带校验器确认参数真的落地了。

不依赖 Word / WPS，只依赖 `python-docx`。

## 它解决什么问题

用 AI 或手写生成 Word，最常出的问题是「看起来对了，其实没对」：

- 字体只设了西文名，中文回落到宋体
- 首行缩进用了磅值，换字号就跑位
- 表格单元格里留了空 run，字体设置静默失效
- 全文有蓝色超链接、彩色高亮，正式文件不能出现

本技能把上述规则固化成代码，并提供 `verify_docx.py` 逐段逐单元格回查。

## 目录结构

```
gongwen-docx/
├── SKILL.md                  技能说明（含硬性参数表、输入约定、实现要点）
├── README.md                 本文件
├── requirements.txt
├── scripts/
│   ├── gongwen_docx.py       核心模块 + 命令行（Markdown/JSON → docx）
│   ├── verify_docx.py        排版校验器（返回码 0/1，可接入流水线）
│   └── selftest.py           一键自检（生成 + 校验）
└── examples/
    ├── sample.md             Markdown 输入示例
    ├── sample.json           JSON 输入示例
    ├── sample_from_md.docx   示例产出（可直接打开看效果）
    ├── sample_from_json.docx
    └── demo_output.docx      内置演示文本的产出
```

## 安装

```bash
pip install -r requirements.txt      # 只有 python-docx
```

装完先自检：

```bash
python scripts/selftest.py
```

输出末行为「自检结果：通过」即环境可用。

## 使用

### 1. Markdown → docx（推荐）

```bash
python scripts/gongwen_docx.py --md examples/sample.md -o 报告.docx
```

Markdown 与公文层级对应关系：

| Markdown | 公文层级 |
|---|---|
| `# 标题` | 总标题（方正小标宋简体 二号 居中） |
| `## 一、xxx` | 一级标题（黑体 三号） |
| `### （一）xxx` | 二级标题（楷体_GB2312 三号 加粗） |
| 普通段落 | 正文（仿宋_GB2312 三号 首行缩进 2 字符） |
| `\| 表格 \|` | 表格（仿宋_GB2312 小四） |
| `> 注：xxx` | 无缩进注释行 |

写作时按公文习惯编号：`一、` → `（一）` → `1.` → `（1）`。

### 2. JSON → docx

```bash
python scripts/gongwen_docx.py --json examples/sample.json -o 报告.docx
```

适合程序化调用，block 类型：`h1` / `h2` / `body` / `note` / `table` / `blank`。

### 3. 作为 Python 库

```python
import sys; sys.path.insert(0, "scripts")
from gongwen_docx import GongwenDoc

d = GongwenDoc(title="关于XX工作的报告")
d.h1("一、总体情况")
d.body("……")
d.table(["工作事项", "完成情况"], [["阶段任务", "已完成"]])
d.save("out.docx")
```

### 4. 校验

```bash
python scripts/verify_docx.py 报告.docx
```

逐项报告页面、段落、表格、禁止项，任一不合规返回码为 1，可直接接入 CI 或批量校验脚本。

## 命令行参数

| 参数 | 说明 |
|---|---|
| `--md` | Markdown 源文件 |
| `--json` | JSON 任务文件（含 title / blocks / output） |
| `--demo` | 用内置示例文本生成 |
| `-o, --out` | 输出路径，省略时跟源文件同名 |
| `--title` | 覆盖总标题 |
| `--font-note` | 文末追加字体缺失说明段 |
| `--cell-align` | 表格单元格对齐，`center`（默认）/ `left`，长文本建议 left |
| `--check-fonts` | 只检测本机规范字体是否齐全 |

## 常见问题

**Q：生成的文档字体看起来不对。**
A：本机没装规范字体。规范字体里方正小标宋简体、仿宋_GB2312、楷体_GB2312 都不是 Windows 自带。字体名已按规范写入文档，在装有字体的机器上打开即正常。先跑 `--check-fonts` 确认。

**Q：表格列宽设了不生效。**
A：python-docx 里必须同时设 `autofit = False` 和 `tblLayout type="fixed"`，只设 `cell.width` 会被自动布局覆盖。本技能的 `table()` 已处理。

**Q：中文路径报错 / 乱码。**
A：Windows 命令行传中文参数在部分终端会有编码问题。稳妥做法是把路径写进 JSON 配置文件的 `output` 字段，用 `--json` 调用，绕开命令行传参。

**Q：能不能加页码、版记、红头？**
A：本技能只做正文版式（标题层级、正文、表格、注释），不含完整公文版式要素。需要页码版记请另行处理，不要默认承诺已包含。

**Q：普通报告也想用这个格式吗？**
A：不建议。三号字 + 28 磅固定行距适合正式行文，普通报告会显得空。公文格式只在明确要求时使用。

## 规范依据

排版参数依据《党政机关公文格式》（GB/T 9704—2012）通行做法，并固化为可执行代码。若所在单位有更细的内部标准，改 `scripts/gongwen_docx.py` 顶部的常量即可，`verify_docx.py` 顶部有一份对应的校验阈值需同步修改。

## 许可

内部共享使用。修改后请保留 `verify_docx.py` 的校验能力，避免规范被逐步稀释。
