# Word to Markdown

[中文](#中文) · [English](#english) · [下载 ZIP / Download ZIP](https://github.com/IdealPeach/word-to-markdown/releases/latest/download/word-to-markdown.zip)

Convert Word documents to Markdown locally, with original images, tables and optional section numbering. Use it as an AI skill or a standalone Python script.

## 中文

把一份 `.docx` 转成 Markdown 和配套图片。可在本地直接运行，也可交给能读取本地文件、执行命令的 AI 编程工具。转换脚本不调用大模型，不需要 API 密钥。

### 1. 安装或直接试用

**交给 AI 安装**。把下面这段话发给能读写本地文件并运行命令的 AI 编程工具。

> 请从 https://github.com/IdealPeach/word-to-markdown 下载最新 Release 的 word-to-markdown.zip，先检查 SKILL.md 和脚本。如果当前工具支持本地 Skill，请为当前用户安装整个 word-to-markdown 文件夹，遇到同名版本先停止。如果不支持，直接从解压目录运行。请检查 Python 和 Pandoc，缺少依赖时告诉我，不要自动安装。

**先看效果**。也可以直接[下载 ZIP](https://github.com/IdealPeach/word-to-markdown/releases/latest/download/word-to-markdown.zip)，解压后用 AI 编程工具打开 `word-to-markdown` 文件夹，发送以下指令。首次试用无需安装 Skill。

> 请读取当前目录的 SKILL.md，检查 Python 和 Pandoc。环境就绪后，把 examples/报表导出示例.docx 复制到临时目录，用技术手册模式转换副本。告诉我转换结果与 examples/manual/ 里的参考效果是否一致。缺少依赖请先告诉我，不要自动安装。

示例使用虚构数据。你会看到 **3 个标题、3 条目录、1 张表格、1 张图片**，以及一个 SQL 代码块。可直接对照 [Word 原稿](examples/报表导出示例.docx)、[通用模式结果](examples/general/报表导出示例/报表导出示例.md) 和 [技术手册模式结果](examples/manual/报表导出示例/报表导出示例.md)。

### 2. 日常怎么用

| 你希望得到的结果 | 可以直接对 AI 说 |
| --- | --- |
| 通用模式，保留已有的标题编号 | 把《需求说明.docx》转成 Markdown，保留原编号和图片。 |
| 技术手册模式，重新编号并生成目录 | 用技术手册模式把《操作手册.docx》转成 Markdown，生成可点击的目录并识别代码。 |

例如，示例中的「3.2 导出报表」在通用模式中保留为「3.2 导出报表」，技术手册模式会把它改为「1 导出报表」。如果其他文档引用了原章节号，请选通用模式。

Codex、Claude Code、Cursor、Trae 等工具的安装方式可能不同。若没有自动识别，在对话中附上 `SKILL.md` 和待转换 Word 的本地路径。请让 AI 在文件所在的电脑上执行。

### 3. 到哪里找结果

转换会在原稿旁新建同名文件夹。转发结果时，**把整个文件夹一起发走**，单独发 Markdown 会丢失图片。

```text
操作手册.docx
操作手册/
├── 操作手册.md
└── media/
    └── image1.png
```

无图片时没有 `media/`。遇到同名文件或文件夹，脚本会停止。若要再转一次，可把原稿复制到其他位置，或给副本换个名字。

### 4. 运行环境与手动执行

需要 Python 3.9 或更高版本，以及可在终端运行的 Pandoc（文档转换工具，实测版本 3.5）。无需安装 Python 第三方包。若检查失败，先用 `python3 --version` 和 `pandoc --version` 确认哪个命令不可用，再通过团队常用的软件安装渠道补齐。安装后重新打开终端或 AI 工具。

在解压后的文件夹中运行以下命令。先检查环境，再按需选择一条转换命令。Windows 可把 `python3` 换为 `py -3`。

```sh
python3 scripts/docx_to_md.py --check
python3 scripts/docx_to_md.py "需求说明.docx"
python3 scripts/docx_to_md.py --mode manual "操作手册.docx"
```

把文件名替换成实际路径，保留引号。旧版 `.doc` 请先另存为 `.docx`，加密文档需先准备可读取的副本。

### 5. 哪些地方需要复核

- **标题与目录**依赖 Word 标题样式。只把文字加粗或放大，可能无法生成目录。通用模式尽量还原常见十进制自动编号，复杂自定义编号需核对。技术手册模式生成前四级目录，正文标题最多显示六级。
- **表格与图片**会按 Markdown 能表达的方式呈现。跨行标签会补到各行，跨列内容只放一次，嵌套表格会放到主表下方。图片按原文件提取，同一张图能被引用多次。图片大小、浮动位置和分页可能变化。
- **代码与链接**需要抽查。技术手册模式按文本特征识别代码。无法对应正文标题的内部链接会保留可见文字并提示复核。不同阅读器的跳转规则可能不同。
- **校验范围**包括正文图片引用、表格数量、解析后的标题和内部链接。校验失败时不写出转换结果。页眉页脚、批注、修订、公式和复杂图形不在完整性保证范围内。

## English

### 1. Install or try the sample

[Download the ZIP](https://github.com/IdealPeach/word-to-markdown/releases/latest/download/word-to-markdown.zip) and extract it. The converter runs locally using Python 3.9+ and Pandoc (tested with 3.5). It needs no third-party Python packages, API key or language model.

Open the extracted folder in an AI coding tool that can access local files and run commands. Paste this prompt to install the skill.

> Review SKILL.md and the script. If this tool supports local skills, install the entire word-to-markdown folder for my user account. Stop if it is already installed. Otherwise run the script from this folder. Check for Python and Pandoc and tell me if anything is missing before installing dependencies.

To try it without installing the skill, copy the [sample Word document](examples/报表导出示例.docx) to a working folder and run the commands below with its path. The sample uses fictional data. Manual mode produces three headings, three table of contents entries, one table, one image and a SQL code block.

### 2. Pick a mode

| Mode | What happens to “3.2 Export reports” | Example output |
| --- | --- | --- |
| General (default) | Keeps the original heading number. Use this when other documents refer to the section by number. | [View Markdown](examples/general/报表导出示例/报表导出示例.md) |
| Manual | Renumbers it as “1 Export reports” if it is the first section. Also builds a linked table of contents and detects code examples. | [View Markdown](examples/manual/报表导出示例/报表导出示例.md) |

### 3. Run from the command line

In the extracted folder, check the environment, then choose one conversion command. Replace the example path with your own. On Windows, try `py -3` in place of `python3`.

```sh
python3 scripts/docx_to_md.py --check
python3 scripts/docx_to_md.py "Requirements.docx"
python3 scripts/docx_to_md.py --mode manual "Guide.docx"
```

Use an unencrypted `.docx`. Save legacy `.doc` files as `.docx` first. The script creates `Guide/Guide.md` next to `Guide.docx` and extracts images to `Guide/media/` when present. **Share the whole output folder** to keep the image links working. The script stops if the output path already exists. To run again, use a renamed copy of the original or a separate folder.

### 4. Review the result

- Use Word heading styles. Manual mode lists the first four heading levels in the table of contents. Markdown headings are capped at six levels. Review custom automatic numbering and detected code blocks.
- Merged cells are flattened and nested tables appear below the parent table. Image positioning and pagination can change. Unresolved internal links retain their visible text and produce a warning.
- Before writing the output, the script checks image references, table counts, parsed headings and internal links. Review headers, footers, comments, tracked changes, equations and complex graphics separately.
