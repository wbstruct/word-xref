# Word Cross-Reference Tool

Add native cross-reference fields (REF fields) to references, figures, tables, and equations in a Word document. Works offline, writes a new file, and never modifies the original.

[English](#english) | [中文](#chinese)

---

<a id="english"></a>

## English

### Features

- Turns plain citations into native Word REF fields, so references update when fields refresh and stay clickable in the document.
- Handles four kinds of references: `[3]`, Fig. 2, Table 2, and Eq. (8). Ranges and lists such as `[3-5]` and `Eq. (10)–(12)` become one field per number.
- Recognizes a citation even when it is split across several runs, for example when `Eq.` and `(8)` carry different formatting.
- Adds equation numbers `(N)` in paragraph order when they are missing, or bookmarks an existing number as-is.
- Existing bookmarks, fields, and hyperlinks are left untouched, so running the tool twice does not duplicate anything.
- A small Windows GUI is included. Everything can also be driven from the command line.

![GUI](docs/gui.png)

### Run

**Windows.** Double-click `一键引用.bat`, choose a `.docx`, then press Start. A file named `原名_xref.docx` is written next to the input.

Two options are available in the GUI:

- **Color**: blue (recommended, the hyperlink color) / pure blue / red / no color.
- **Field switch**: keep format with MERGEFORMAT (recommended) / keep first-character format with Charformat / no switch. The switch controls how the color survives a field update.

**Command line.** Requires Python 3.8+ with `python-docx` and `lxml`.

```
python word_xref.py input.docx -o output.docx --mode field --color 0563C1 --mergeformat
```

Options:

- `--mode field`: native REF fields (default). `--mode link`: bookmarks plus internal hyperlinks.
- `--color HEX`: color applied to the displayed reference text, for example `0563C1`.
- `--mergeformat` / `--charformat`: the two switches that keep the color after fields are updated.
- `--dry-run`: count what would be recognized, without writing a file.

Run `--dry-run` first to confirm the numbers look right, then process the document.

### Recognized patterns

The tool matches a fixed set of forms. It does not guess, and anything else is skipped.

| Type | In-text form | Fields created |
|---|---|---|
| Reference | `[3]`, `[3,5]`, `[3-5]`, `[3–5]` (including en dash and other long dashes) | one `REF refN` per number |
| Figure | `Fig. 2`, `Fig 2`, `Figure 2`, optionally followed by `(a)` | `REF figN` |
| Table | `Table 2` | `REF tabN` |
| Equation | `Eq. (8)`, `Equation (8)` | `REF eqN` |
| Equation range | `Eq. (10)–(12)`, `Equation (2)-(7)` | one `REF eqN` at each end |
| Equation list | `Equation (3)(5)(6)(7)` | one `REF eqN` per number |

**Captions and numbering**

- Figure captions start with `Fig. N`, `Fig N`, or `Figure N`.
- Table captions start with `Table N`.
- The reference section has a `References`, `Reference`, or `参考文献` heading, and entries start with `[1]`, `[2]`, and so on.
- Equations are Word equation objects (OMML) or OLE objects, numbered `(1)`, `(2)`, ... . Missing numbers are added in paragraph order; existing numbers get a bookmark as they are.

### What is not handled

- References written as `1. Author` or `Author (2020)`, or a document with no reference heading.
- Figure captions written as `图 1`, `Fig.1:` with a colon, or with a custom prefix.
- Equations stored as images rather than as Word equation objects or OLE objects.
- References inside tables, headers, footers, footnotes, or endnotes. Only body paragraphs are scanned.
- **Documents with unaccepted track changes.** The reference text is split across `<w:ins>` elements, so the tool sees an incomplete string and misses references. Accept all changes in Word and save a copy before running the tool.

### Files

| File | Purpose |
|---|---|
| `word_xref.py` | Core processor |
| `word_xref_gui.py` | GUI for file selection and options |
| `一键引用.bat` | Windows launcher |
| `docs/gui.png` | GUI screenshot |
| `requirements.txt` | Runtime dependencies |
| `README.md` | This document |
| `LICENSE` | MIT license |
| `.gitignore` | Ignores caches and generated files |

### License

MIT. See `LICENSE`.

---

<a id="chinese"></a>

## 中文

给 Word 文档里的参考文献、图、表、公式批量建立原生交叉引用域（REF 域）。在本机运行，另存为新文件，不改动原文档。

### 功能

- 把普通引用改成 Word 原生 REF 域，更新域时编号会跟着变，文档里也能点击跳转。
- 处理四类引用：`[3]`、Fig. 2、Table 2、Eq. (8)。范围和连写如 `[3-5]`、`Eq. (10)–(12)` 会拆成每个编号一个域。
- 引用跨多个 run 也能识别，比如 `Eq.` 和 `(8)` 因格式不同而分成两段。
- 公式缺编号时按顺序补 `(N)`，已有编号则直接加书签。
- 已有书签、域和超链接不重复添加，重复运行不会产生副本。
- 带一个 Windows 图形界面，也可以纯命令行使用。

![GUI](docs/gui.png)

### 运行

**Windows。** 双击 `一键引用.bat`，选择 `.docx`，点开始处理。工具在同目录生成 `原名_xref.docx`。

界面里有两个选项：

- **显示颜色**：蓝色（推荐，超链接色）/ 纯蓝 / 红色 / 不设置颜色。
- **域开关**：保留格式 MERGEFORMAT（推荐）/ 按首字符格式 Charformat / 不添加开关。开关决定更新域后颜色怎么保留。

**命令行。** 需要 Python 3.8 以上，以及 `python-docx` 和 `lxml`。

```
python word_xref.py input.docx -o output.docx --mode field --color 0563C1 --mergeformat
```

参数：

- `--mode field`：原生 REF 域（默认）；`--mode link`：书签 + 内部超链接。
- `--color HEX`：给引用显示文本加颜色，如 `0563C1`。
- `--mergeformat` / `--charformat`：更新域后保留颜色的两种开关。
- `--dry-run`：只统计，不写文件。

处理前建议先 `--dry-run` 看识别数量，确认识别符合预期再正式处理。

### 识别的格式

工具按固定写法识别引用，不猜测格式。其它写法会跳过。

| 类型 | 正文写法 | 生成的域 |
|---|---|---|
| 参考文献 | `[3]`、`[3,5]`、`[3-5]`、`[3–5]`（含 en dash 等各种长横） | 每个编号一个 `REF refN` |
| 图 | `Fig. 2`、`Fig 2`、`Figure 2`，可带 `(a)` 后缀 | `REF figN` |
| 表 | `Table 2` | `REF tabN` |
| 公式 | `Eq. (8)`、`Equation (8)` | `REF eqN` |
| 公式范围 | `Eq. (10)–(12)`、`Equation (2)-(7)` | 两端各一个 `REF eqN` |
| 公式连写 | `Equation (3)(5)(6)(7)` | 每个编号一个 `REF eqN` |

**题注与编号**

- 图注段落以 `Fig. N` / `Fig N` / `Figure N` 开头。
- 表注段落以 `Table N` 开头。
- 参考文献有 `References` / `Reference` / `参考文献` 标题，条目以 `[1]`、`[2]`……开头。
- 公式为 Word 公式对象（OMML）或 OLE 对象，编号写成 `(1)`、`(2)`……；编号缺失时工具按公式段落顺序补 `(N)`，已有编号则直接加书签。

### 不处理的情况

- 参考文献写成 `1. Author`、`Author (2020)`，或没有参考文献标题。
- 图注写成 `图 1`、`Fig.1:` 带冒号，或作者自定义前缀。
- 公式是图片而非 Word 公式或 OLE 对象。
- 引用在表格单元格、页眉页脚、脚注尾注里——工具只扫正文段落。
- **文档带未接受的修订痕迹（track changes）**：引用文本会被拆散在 `<w:ins>` 里，工具读到的文本不完整，会漏识别。请先在 Word 里接受全部修订并另存，再运行工具。

### 文件清单

| 文件 | 用途 |
|---|---|
| `word_xref.py` | 核心处理程序 |
| `word_xref_gui.py` | 图形界面，选文件与选项 |
| `一键引用.bat` | Windows 启动器 |
| `docs/gui.png` | 界面截图 |
| `requirements.txt` | 运行依赖 |
| `README.md` | 本说明 |
| `LICENSE` | MIT 许可 |
| `.gitignore` | 忽略缓存与生成文件 |
