# docx2mathtype

**中文** | [English](README.en.md)

> **给 AI Agent**：把本仓库装进你的 skills 目录，然后阅读 `skill/SKILL.md` 执行。
>
> ```bash
> git clone https://github.com/789Seven/docx2mathtype \
>   ~/.config/opencode/skills/docx2mathtype
> ```
>
> Claude Code / Codex 等使用不同的 skills 目录时，替换目标路径即可；项目以已有 Word 文档为输入，不重建文档。

`docx2mathtype` 把 **Word 文档里的公式**批量转换为真正的 **MathType 对象**（`Equation.DSMT4`）。两类常见输入都支持：

- **Word 原生公式（OMML）**：Word 公式编辑器、Office 脚本或 AI 生成器写入的 `m:oMath`，这是投稿前最常需要迁移的类型；
- **LaTeX 文本**：`$...$`、`$$...$$`、`\[...\]`，常见于 Markdown/AI 生成的 docx。

它适合需要在投稿前统一公式格式的学术写作者，也适合在无 Word/MathType 的 CI 或 Linux 环境中处理表格内公式的工程流程。

![转换前后对比：原始 docx（LaTeX 文本 + 三线表）vs MathType 对象 + 章节编号 (2-1)，表格样式保持不变](docs/demo-preview.png)

## 什么时候用它

- **投稿前统一公式格式**：论文/报告里的公式仍是 Word 原生公式（OMML）或 `$...$` 纯文本，期刊要求 MathType 对象。
- **存量 Word 文档迁移**：不重建章节、图表、页眉页脚，只原位替换公式。
- **长文档批量处理**：几百个公式、需要分块续跑，避免 Word 无响应。
- **无 Word/MathType 的环境**：Linux 服务器或 CI 里用离线路径处理，包括表格内公式。
- **编号与引用要对齐**：保留原编号、按章编号 `(2-1)`、或完全去编号，并同步正文 `式 (n)` 引用。

**不适用**：图片/扫描版公式（需要 OCR）、PPTX（当前只处理 DOCX）、需要 MathType 原生交叉引用域的场景（当前是文本引用同步）。

## 痛点

写论文/报告时，公式往往不是一开始就是 MathType：

1. **AI/Word 生成的公式不是 MathType**
   Word 公式编辑器（以及很多 AI 生成器）写入的是 OMML（`m:oMath`），LaTeX 管线写入的是 `$...$` 纯文本；两者在投稿系统里都不是 MathType 对象。

2. **OMML 与 MathType 不互通**
   Word 原生公式无法直接变成 MathType；MathType 的 Convert Equations 对复杂文档容易漏转、错位，表格里的公式更是经常失败。

3. **手工转换长文档会崩**
   公式一多，Word 无响应；转换中断后只能从头再来；编号被 MathType 推到下一段、正文引用 `式 (3)` 对不上号。

4. **边角问题反复踩坑**
   表格单元格里的公式转不了、`\text{中文}` 变乱码、`aligned` 环境报错、`\mid` 渲染出多余空格、宽公式的编号掉到下一行。

5. **没有 Word/MathType 的环境无法处理**
   CI、Linux 服务器、没装 MathType 的电脑，连“打开文档手工转”都做不到。

`docx2mathtype` 把上述流程做成可重复的命令行管线：**以 Word 文档为输入，原位替换公式，不重建文档、不改变排版**。

## 解决方案

两条转换路径，共用同一套编号与校验工具：

| 路径 | 依赖 | 适用 | 质量 |
|---|---|---|---|
| Word 路径 `convert.ps1` | Windows + Word + MathType 7 | 正文公式（显示 + 行内） | 完整排版，推荐 |
| 离线路径 `offline.py` | 纯 Python | 无 Word/MathType 环境；**表格内公式** | 结构正确，字号固定 10pt |

```
输入 .docx
 ├─ OMML（Word 公式）──► omml2tex.py ──► LaTeX 文本
 ├─ LaTeX 文本 ─────────┐
 │                      ▼
 │            sanitize_latex.py（aligned→matrix、中文移出公式、\mid→|）
 │                      ▼
 │            convert.ps1（Word + MathType 原位 TeXToggle）
 │                      ▼
 │            offline.py（可选：补转表格内公式，不碰已有对象）
 │                      ▼
 │            fix_numbering.py（合并被拆出的编号 + 重建右对齐 tab）
 │                      ▼
 │            renumber_chapters.py（可选：按章重编号 + 同步引用）
 │                      ▼
 └──────────► validate.py（对象数 / OMML / LaTeX 残留 / 编号）
                        ▼
              export_pdf.ps1（PDF 目检）
```

## 功能

- **输入就是 .docx**：不要求 Markdown，不重建页面、字体、图表、页眉页脚。
- **公式来源**：Word 原生公式（OMML）、LaTeX 文本（`$...$`、`$$...$$`、`\[...\]`），可混合；OMML 会先经 `omml2tex` 转成 LaTeX 文本，再走同一转换管线。
- **行内 + 显示公式**：行内保持基线，显示公式居中、编号右对齐。
- **表格内公式**：Word 路径跳过，离线路径补转（课程大作业实测 12 个）。
- **编号**：
  - 保留原文编号（默认）；
  - 单章重编号 `(3-1)`（`-RenumberChapter 3`）；
  - 多章自动编号 `(2-1)`、`(3-1)`…（`renumber_chapters`，同步正文 `式 (n)` 引用）；
  - 完全去编号（`-StripNumbering`）。
- **长文档**：每 50 段保存快照，中断后 `-Resume` 续跑。
- **校验**：`validate` 按 ProgID 精确计数，检查 OMML/LaTeX 残留、编号连续性（连续或按章）。
- **PDF 目检**：`export_pdf.ps1` 导出 PDF，检查空白框、编号错位、公式压扁。

## 环境

- **Word 路径**：Windows + Microsoft Word + MathType 7（Word 加载项提供 `MTCommand_TeXToggle`）。
- **离线路径**：Python ≥ 3.12，`lxml`、`latex2mathml`、`omml-converter`（`pip install -e .` 自动安装），内置纯 Python OMML↔MathML 回退，**无需 Office / MathType 即可跨平台运行**；Windows 下存在 Office XSL 时优先使用官方样式表。
- 生成 `examples/` 示例文档需额外安装 `pip install -e ".[examples]"`（`python-docx`）。

> MathType 为商业软件，本仓库不包含、不分发。

## 快速开始

```bash
pip install -e .
```

### 一键主命令（推荐）

```powershell
# 0) 环境自检（检查 Python/依赖/脚本/Office XSL/是否有 Word 进程占用）
docx2mt doctor

# 1) 只读预检（不写文件，提前统计公式数、章节识别、表格/文本框/页眉页脚/脚注与固定行距风险）
docx2mt convert in.docx --dry-run

# 2) 标准 Word + MathType 流程（自动检测 OMML、预处理、表格真对象移植、修编号与固定行距、校验）
docx2mt convert in.docx -o out.docx

# 3) 多章编号 (2-1) / (2.1) / 附录 (A-1) + 无编号显示式自动编号 + 引用同步 + PDF 目检
docx2mt convert in.docx -o out.docx --chapters --number-style dot --auto-number --pdf out.pdf

# 4) 无 Word / MathType 的纯 Python 离线流程（Linux / macOS / CI）
docx2mt convert in.docx -o out.docx --offline --chapters
```

> 注：`--chapters`、`--renumber-chapter`、`--strip-numbering` 三者互斥；`--auto-number` 需搭配 `--chapters`；Word 模式下表格默认走 `--table-mode transplant`（可用 `--table-mode offline` 回退纯 Python）；`--offline` 模式不支持 `--renumber-chapter`、`--strip-numbering` 和 `--resume`。

如需分步控制，也可按下方子命令拆解运行（或使用 `docx2mt <subcommand>`）。

### A. 标准流程（Word + MathType）

```powershell
# 0) OMML（Word 原生公式）先转成 LaTeX 文本；纯 LaTeX 文档可跳过
python -m docx2mathtype.omml2tex in.docx stage1.docx

# 0b) 预处理 MathType 不支持的 LaTeX（aligned → matrix、中文移出公式、\mid → |）
python -m docx2mathtype.sanitize_latex stage1.docx --json

# 1) 关闭所有 Word 窗口后转换
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx

# 2) 合并被 MathType 推到下一段的编号，并重建右对齐 tab
python -m docx2mathtype.fix_numbering out.docx --json

# 2b) 若仍有公式转换失败（failed > 0），降级为 Word 原生公式
python -m docx2mathtype.fallback_omml out.docx --json

# 3) 校验
python -m docx2mathtype.validate out.docx --json
```

> 如果文档来自 Word 公式编辑器或 AI 生成器，通常包含 OMML；这一步是必需的，不能跳过。

### B. 表格内公式（离线补转）

Word 路径会跳过表格（MathType 在表格里实测抛“数值超出范围”）。正文转完后，用离线路径补表格：

```bash
python -m docx2mathtype.offline out.docx
python -m docx2mathtype.fix_numbering out.docx --json
python -m docx2mathtype.validate out.docx --json
```

`offline` 只处理剩余的文本公式/OMML，不会动已经转换好的 MathType 对象。

### C. 多章自动编号（如 `(2-1)`、`(3-1)`）

```bash
python -m docx2mathtype.renumber_chapters out.docx --json
python -m docx2mathtype.validate out.docx --json   # text_numbers 按章检查
```

输出示例：

```json
{"chapters": {"2": 7, "3": 3, "4": 6, "5": 1},
 "numbers": ["2-1", "...", "5-1"], "references_updated": 5}
```

按一级标题（`2  系统建模`）自动分章，同步更新正文 `式 (n)` 引用。
`convert.ps1 -RenumberChapter N` 是**单章**模式（整篇编为 `(N-1)`、`(N-2)`…）。

### D. 去掉编号

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx -StripNumbering
python -m docx2mathtype.validate out.docx --json   # number_fields = 0
```

### E. 纯离线模式（无 Word / MathType）

```bash
python -m docx2mathtype.offline in.docx
python -m docx2mathtype.validate in.docx --json
```

LaTeX 文本 → OMML → MathType OLE（`omml-converter`），ProgID 归一化为 `Equation.DSMT4`。
分式、矩阵、cases 正常；字号固定 10pt，求和/积分上下限偶尔退化为右侧上下标。适合 CI 或降级输出，正式排版用 Word 路径。

### F. 长文档分块与续跑

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx -ChunkSize 50
# 中断后
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\convert.ps1 `
  -InputPath stage1.docx -OutputPath out.docx -Resume
```

## 实测：课程大作业

`examples/coursework.docx` 是一篇《现代控制理论》课程大作业（一级倒立摆 LQR 控制），由 `examples/make_coursework.py` 生成：

- 封面、摘要、6 章正文、2 张仿真图、2 个表格、5 条参考文献；
- 17 个编号显示公式 + 38 个行内公式 + 12 个表格内公式；
- 公式覆盖矩阵、分段函数、积分、范数、花体、上下标、`rank`、`\text{}` 等。

转换结果：

| 文件 | 内容 | 结果 |
|---|---|---|
| `examples/coursework-out.docx` | 连续编号 `(1)`—`(17)` | 67 个 MathType 对象（55 正文 + 12 表格），`validate ok` |
| `examples/coursework-ch.docx` | 按章编号 `(2-1)`—`(5-1)` | 67 个对象，17 个编号按章分配，5 处正文引用同步更新 |
| `examples/coursework-out.pdf` | 8 页 PDF | 编号右对齐、图题同页、表格不跨页 |
| `examples/coursework-ch.pdf` | 8 页 PDF | 跨章编号从 `(3-1)` 重新开始 |

`validate` 输出（章节版）：

```json
{"ok": true, "mathtype_objects": 67, "ole_objects": 67,
 "word_omath": 0, "latex_markers_left": 0, "latex_residue": 0,
 "text_numbers": ["2-1", "2-2", "2-3", "2-4", "2-5", "2-6", "2-7",
                  "3-1", "3-2", "3-3", "4-1", "4-2", "4-3", "4-4",
                  "4-5", "4-6", "5-1"]}
```

### 小样例 `examples/sample.docx`

- 2 个行内 LaTeX、1 个显示 LaTeX、2 个 OMML、原文编号 `(1)(2)`；
- 默认：5 个对象，编号与公式同行；
- `-RenumberChapter 3`：编号变 `(3-1)(3-2)`，行内不编号；
- `-StripNumbering`：5 个对象、编号字段 0。

## 复杂公式兼容矩阵

| 公式类型 | Word 路径 | 离线路径 | 说明 |
|---|---|---|---|
| 分式、根式、上下标、求和/积分（含上下限）、括号、范数 | ✅ | ✅ | 离线路径下部分上下限可能落到右侧 |
| 矩阵（`matrix` / `bmatrix` / `pmatrix` / `vmatrix`）、分段（`cases`）、`array` | ✅ | ✅ | — |
| 顶饰与叠置（`\hat` / `\bar` / `\vec` / `\dot` / `\ddot`、`\overset` / `\underset` / `\substack`） | ✅ | ✅ | — |
| 字体与常见宏（`\mathbf` / `\mathcal` / `\mathrm` / `\bm` / `\operatorname`） | ✅ | ✅ | `sanitize_latex` 自动将 `\bm{}` → `\mathbf{}`、`\operatorname[*]{}` → `\mathrm{}`，并规范公式内 Unicode 符号（`℃` / `°` / `≤` / `×` / 希腊字母）与 `\(...\)` 行内公式 |
| `\mid` 条件竖线 | ✅ | ✅ | `sanitize_latex` 自动归一化为 `|` |
| 多行环境（`aligned` / `split` / `gather` / `align` / `multline` / `eqnarray` / `flalign`） | ⚠️ | ⚠️ | 自动降级为 `matrix`，`subequations` 自动拆壳；裸环境及跨段裸环境自动包装（剥离 `%` 注释并补回 `\\`），计入 `bare_env_wrapped` / `multiline_bare_env_merged` |
| `\label` / `\nonumber` / `\notag` | ⚠️ | ⚠️ | 自动剥离，避免 MathType 报红 |
| 中文 `\text{}` | ⚠️ | ✅ | 按原文语序移出公式；环境内跳过；整式纯中文显示式触发 `cjk_only_formula` 告警 |
| 表格内公式 | ✅ | ✅ | Word 模式默认经临时文档真渲染后移植 OLE + WMF 预览图（`--table-mode transplant`，失败项自动回退离线）；离线模式纯 Python 转换（字号固定 10pt） |
| 编号与排版保护 | ✅ | ✅ | 保留 / 单章 / 多章 `(2-1)`、`(2.1)`、附录 `(A-1)` / `--auto-number` / 增量幂等重排 / 范围与表内引用同步；自动放松含公式段落的固定行距（`exact` → `atLeast`），跳过目录与代码块 |
| 扩展包与宏（`\ce{}`、`\SI{}`、`\newcommand`、`\def`、`\tag{}`、`alignat`） | ❌ | ❌ | 预检 `unsupported_latex` 拦截；强转入 MathType 会产生红字，由 `validate` 的 `red_error_objects` 检出并置 `ok: false` |

## 校验与目检

`validate.py` 会检查 XML 与 OLE 预览图：对象数、OMML 残留、LaTeX 残留、**WMF/EMF 预览图红字假阳性检测（`red_error_objects`）**、编号连续性，以及交叉引用域。**排版效果仍建议导出 PDF 目检**：

```powershell
powershell -ExecutionPolicy Bypass -File src\docx2mathtype\export_pdf.ps1 `
  -InputPath out.docx -OutputPath out.pdf
python -c "import fitz; d=fitz.open('out.pdf'); d[0].get_pixmap(dpi=140).save('out-p1.png')"
```

`validate` 报告新增字段：

- `red_error_objects` / `red_error_details`：扫描每个 MathType 对象关联的 `.wmf` / `.emf` / `.png` 缓存预览图中的红色绘制记录（WMF/EMF 会解码文本，含 `\` 的未识别命令判为红字错误并置 `ok: false`）。已用真实 MathType 7 样本验证：`\ce{H2O}`、`\SI{10}{\metre}` 被准确检出，正常分式未误报。
- `red_colored_objects`：WMF/EMF 中红色但不含反斜杠的文本（可能是用户有意使用 `\color{red}`），只给 **warning**，不判失败。
- `missing_previews` / `unsupported_previews`（合计 `unchecked_previews`）：区分“对象本身无预览图（如离线生成的表格 OLE）”与“非 8-bit RGB/RGBA PNG 等无法解析预览”。
- `exact_spacing_equations`：检测含公式段落（含继承自 `styles.xml` 的正文样式）是否仍使用固定行距（`lineRule="exact"`，可能截断公式），默认由 `fix_numbering` 自动放松为 `atLeast`（`--keep-line-spacing` 可关闭）。
- `textbox_equations` / `header_footer_equations` / `notes_equations`：分别扫描文本框、页眉/页脚与脚注/尾注中的残余公式并给 warning 提示。
- `cross_references`：统计 `word_ref_fields`、`resolved` / `broken`（`broken_targets`）与 `mathtype_refs` / `gotobutton`；断链给 **warning**，转换后请按 `Ctrl+A → F9` 刷新。

`sanitize_latex` 报告字段还包括：`paren_inline_normalized`（`\(...\)` 规范数）、`unicode_normalized`（公式内 Unicode 符号规范数）、`macros_normalized`（`\bm`/`\operatorname` 规范数）、`code_paragraphs_skipped`（跳过的代码块段落数）、`cjk_skipped_in_env`、`cjk_only_formula`、`multiline_bare_env_merged`、`bare_env_wrapped`、`unsupported_latex`。

PDF 里的 OLE 对象由 Word 用 MathType 缓存图渲染：空白框 = 缓存损坏；正常应看到完整公式。重点看公式居中、编号右对齐、分式/上下限是否被压扁、公式字号与正文是否协调。

## 已知限制

1. Word 路径仅 Windows；转换期间不能打开任何 Word 文档（单实例）。
2. Word 路径不处理表格内公式（MathType 在表格内抛“数值超出范围”），用离线路径补转。
3. `aligned` 只能转 `matrix`，多行对齐语义丢失。
4. 离线路径公式字号固定 10pt，略小于正文；部分结构（求和上下限）会退化为右侧上下标。
5. OMML→LaTeX 为自研简化转换，复杂排版可能失真；转换后务必 `validate` + PDF 目检。
6. 显示公式转换后可能被 MathType 拆成独立段落，用 `fix_numbering` 合并；宽公式编号可能掉行，`fix_numbering` 会清理重复 tab，但极端宽度仍需缩小公式或分式拆行。
7. 已有的 Word `REF` / MathType 引用域不会自动改写或重建；`validate` 会统计并提示断链，转换后按 `Ctrl+A → F9` 刷新，失效引用需手动重连。

## FAQ

### 需要安装 MathType 吗？

Word 路径需要 Windows + Word + MathType 7；离线路径不需要，纯 Python 即可运行。

### 支持 Linux / macOS 吗？

离线路径跨平台（Python ≥ 3.12）；Word 路径仅 Windows（依赖 Word COM）。

### 表格里的公式能处理吗？

能。使用统一命令 `docx2mt convert` 时，Word 模式下默认通过 `table_transplant` 在临时正文文档用真 MathType 渲染表格公式并移植回表格单元格（带完整 WMF 预览与基线对齐），任何剩余项会自动回退 `offline.py`；也可用 `--table-mode offline` 直接纯 Python 补转，均不会影响已转换的正文对象。

### 会把文档排版弄乱吗？

不会重建文档：公式在原位置替换，正文、图表、页眉页脚保持不动。编号被 MathType 拆段时由 `fix_numbering` 合并；章节编号由 `renumber_chapters` 重写并同步 `式 (n)` 引用。

### 和 MathType 自带的批量转换有什么区别？

本工具面向已有 docx 批量处理，支持分块续跑、OMML 预转换、表格补转、离线路径和结构化校验；不需要逐篇手工点菜单，也不会在长文档上静默中断。

### 支持 PPTX 吗？

当前只处理 DOCX；PPTX 的 MathType 对象和编号机制不同，暂未覆盖。

## 和其他方案的区别

- **MathType 自带的 Convert Equations**：图形界面逐篇操作，长文档容易卡死；本工具批量、可续跑、可校验，且能处理 OMML 与表格。
- **pandoc 等 Markdown 工具链**：适合从 Markdown 生成新文档；本工具面向已有 docx，原位替换，不动原有排版。
- **同名项目 `markpolyak/docx-mathtype`**：它把 OMML 转成 Equation 3.0（MathType 6.8 可打开），依赖 LibreOffice/pandoc/xelatex；本项目生成 `Equation.DSMT4`（MathType 7），提供 Word 高质量路径 + 纯 Python 离线路径，并处理编号、引用、表格和校验。

## 设计取舍

| 方案 | 状态 | 原因 |
|---|---|---|
| MathType 官方 Convert Equations | 未调用 | 需人工点选，长文档不可控，与自动化冲突 |
| Word COM 宏 `MTCommand_TeXToggle` | ✅ 主路径 | 原位替换、保留编号、质量最好 |
| 纯 Python OLE 注入 | ✅ 降级路径 | 无 Word 环境可用，支持表格 |
| 自研 OMML→LaTeX | ✅ | 避免依赖 Word 转换 OMML，覆盖常见结构 |
| `latex2mathml` + Office XSL | ✅ 离线路径 | 成熟库 + 官方 XSL，转换稳定 |

## 目录

```
src/docx2mathtype/
  cli.py                统一入口 docx2mt（编排整条管线）
  io_utils.py           docx 原子写回与跨 run span 替换
  omml2tex.py           OMML → LaTeX 文本（含纯 Python 回退）
  sanitize_latex.py     多行环境降级、中文移出、\mid→|、不支持语法预检
  convert.ps1           Word COM + MathType：文本公式 → MathType 对象
  offline.py            离线：LaTeX/OMML → MathType OLE（纯 Python）
  fallback_omml.py      转换失败 → Word 原生公式（降级）
  fix_numbering.py      合并编号段 + 重建右对齐 tab
  renumber_chapters.py  按章重编号 (章-序) + 同步引用
  postprocess.py        单章编号 (1.1) → (N-1)
  validate.py           对象/OMath/标记/编号校验
  export_pdf.ps1        docx → PDF（目检）
skill/SKILL.md          AI agent 工作流
skill/references/       故障排查与公式约定
examples/               课程大作业（源/成品/PDF）、小样例、生成脚本
tests/                  纯 Python 单测
```

## License

MIT。
