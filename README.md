# docx2mathtype

**中文** | [English](README.en.md)

将已有 Word 文档（`.docx`）中的 **Word 原生公式（OMML）** 与 **LaTeX 文本公式** 原位批量转换为真正的 **MathType 对象**（`Equation.DSMT4`），不重建文档、不破坏原有版式与图表。

> **AI Agent 使用**：将本仓库克隆至所用 Agent 的 skills 目录，并按 [`skill/SKILL.md`](skill/SKILL.md) 执行。
> ```bash
> git clone https://github.com/789Seven/docx2mathtype <your-agent-skills-dir>/docx2mathtype
> ```

![转换前后对比：原始 docx（LaTeX 文本 + 三线表）vs MathType 对象 + 章节编号 (2-1)，表格样式保持不变](docs/demo-preview.png)

## 核心能力

- **原位转换，双输入兼容**：同时处理 Word 内置公式（`m:oMath`）与 LaTeX 文本（`$...$`、`\(...\)`、`$$...$$`、`\[...\]`、裸/跨段多行环境），保留原文样式、图片、页眉页脚与已有 MathType 对象，自动跳过代码块与货币 `$`。
- **双路径执行**：
  - **Word 路径（Windows + Word + MathType 7）**：正文直接调用 `MTCommand_TeXToggle` 真排版；表格公式默认经临时正文文档真渲染后移植回表格单元格（带 WMF 预览与基线偏移，`--table-mode transplant`）；支持分块快照与 `--resume` 续跑。
  - **离线路径（纯 Python，跨平台）**：无需 Word / MathType / Office XSL，支持 Linux / macOS / CI，支持增量重跑不重复嵌套。
- **LaTeX 自动预处理**：归一化 `\(...\)`、`\bm` → `\mathbf`、`\operatorname` → `\mathrm`、`\mid` → `|`、公式内 Unicode 符号（`℃`/`°`/`≤`/`×`/希腊字母）；`aligned`/`align`/`split`/`flalign`/`eqnarray` 自动转三列对齐 `array{rcl}`（等号/关系符竖直对齐），`gather`/`multline` 转 `array{c}`/`array{l}`；按大括号/环境深度精准处理 `\text{中文}`（顶层移出、内嵌保真不拆坏）；预检不支持宏包。
- **多章节与附录编号**：支持保留原编号、去编号、单章 MathType 域编号，以及 TOC 安全的幂等按章编号（`(2-1)` / `(2.1)` / 附录 `(A-1)`、`--auto-number`），同步更新正文与表格中的单引及范围引用（`式 (1)-(3)`、`方程 (2)`、`Eqs. (1) and (2)`）。
- **排版保护与全量校验**：自动放松含公式段落的固定行距（`exact` → `atLeast` 防截断），Word 模式下含内嵌中文的公式默认自动经防乱码路径转为真 MathType OLE（`--nested-cjk offline|omml|mathtype`）；按 ProgID 精确计数，解码 WMF/EMF/PNG 预览图拦截红字假阳性（`red_error_objects`）与文本字体中文乱码（`suspected_mojibake_objects`），并盘点文本框、页眉页脚、脚注/尾注与交叉引用断链。

> **不适用**：图片/扫描版公式（需 OCR）、PPTX、或要求自动重建 MathType 原生交叉引用域的场景。

## 安装与环境

```bash
pip install -e .
```

- **离线路径**：仅需 Python ≥ 3.12（`lxml`、`latex2mathml`、`omml-converter` 自动安装）。
- **Word 路径**：额外需要 Windows + Microsoft Word + MathType 7（转换期间需关闭 Word；本仓库不包含商业软件 MathType）。

## 快速开始

```powershell
# 0) 环境自检（Python / 依赖 / 打包脚本 / Office XSL / Word 进程）
docx2mt doctor

# 1) 只读预检（不改文件：统计公式、识别章节、检查表格/文本框/脚注/固定行距与风险）
docx2mt convert in.docx --dry-run

# 2) 标准 Word + MathType 转换（OMML 预处理 + 正文与表格真排版 + 修编号/行距 + 校验）
docx2mt convert in.docx -o out.docx

# 3) 复杂报告：按章编号 (2.1) / 附录 (A.1) + 无编号显示式自动编号 + 导出 PDF 目检
docx2mt convert in.docx -o out.docx --chapters --number-style dot --auto-number --pdf out.pdf

# 4) 纯 Python 离线模式（Linux / macOS / CI）
docx2mt convert in.docx -o out.docx --offline --chapters

# 5) 长文档中断续跑（默认每 50 段保存进度快照）
docx2mt convert in.docx -o out.docx --chunk-size 50 --resume
```

> 常用参数约束：`--chapters`、`--renumber-chapter N`、`--strip-numbering` 三者互斥；`--auto-number` 需搭配 `--chapters`；Word 模式表格可用 `--table-mode offline` 回退纯 Python；`--keep-line-spacing` 可关闭固定行距放松。

<details>
<summary>分步子命令（如需精细控制每一步）</summary>

所有步骤均可直接通过 `docx2mt <subcommand>` 或 `python -m docx2mathtype.<module>` 单独调用：
`omml`（OMML→LaTeX）→ `sanitize`（预处理）→ `convert.ps1` / `offline`（转换）→ `fix-numbering`（合并编号、重建 tab、放松固定行距）→ `renumber-chapters` / `postprocess`（按章/单章编号）→ `validate`（校验）→ `export_pdf.ps1`（PDF 目检）。详见 [`skill/SKILL.md`](skill/SKILL.md)。

</details>

## 路径与公式兼容速览

| 路径 | 依赖 | 表格公式 | 排版质量与预览 |
|---|---|---|---|
| **Word 路径**（默认） | Windows + Word + MathType 7 | 默认真渲染移植（`transplant`），失败项自动离线兜底 | 完整排版 + WMF 预览图（支持红字校验） |
| **离线路径**（`--offline`） | 纯 Python（≥ 3.12） | 纯 Python 直接转换 | 结构正确、字号固定 10pt、无预览图（保留 `mc:Fallback`） |

| 类别 | 支持情况 | 说明 |
|---|---|---|
| 常规数学结构、矩阵、`cases`、`array`、顶饰、`\mathbf`/`\mathcal`/`\mathrm` | ✅ 支持 | 离线模式下部分求和/积分上下限可能偏右侧 |
| `\(...\)`、Unicode 符号（`℃`/`°`/`≤`/`×`/希腊字母）、`\bm`、`\operatorname`、`\mid` | ✅ 自动规范 | `sanitize_latex` 自动改写，跳过代码块与货币 `$` |
| `aligned`/`split`/`gather`/`align`/`multline`/`eqnarray`/`flalign`、`subequations` | ✅ 自动对齐 | 关系符自动拆三列 `array{rcl}` 保持等号/不等号竖直对齐，`gather`/`multline` 转 `array{c}`/`array{l}`；裸环境与跨段裸环境自动补 `$$...$$` 与 `\\` |
| `\text{中文}`、`\label`/`\nonumber`/`\notag` | ✅ 分层处理 | 顶层中文按语序移出公式；内嵌中文（下标 `P_{\text{总}}`、分式、`cases` 条件）自动保真且默认经 `--nested-cjk offline` 防 TeXToggle 乱码；非视觉标签剥离 |
| `\ce{}`、`\SI{}`、`\newcommand`、`\def`、`\tag{}`、`alignat` | ❌ 不支持 | 预检 `unsupported_latex` 告警；强转红字由 `validate` 的 `red_error_objects` 拦截 |

## 实测示例

`examples/coursework.docx` 为《现代控制理论》课程大作业（6 章、2 图、2 三线表，共 67 个公式：17 编号显示 + 38 行内 + 12 表格）：

| 文件 | 说明 | 校验结果 |
|---|---|---|
| `examples/coursework-out.docx` / `.pdf` | 连续编号 `(1)`–`(17)` | 67 对象、`red_error_objects: 0`、`validate ok` |
| `examples/coursework-ch.docx` / `.pdf` | 按章编号 `(2-1)`–`(5-1)` + 5 处正文引用同步 | 67 对象、编号与跨章连续、`validate ok` |

## 已知限制与对比

- **限制**：Word 路径仅限 Windows 且转换期间须关闭 Word；`aligned` 经 `array{rcl}` 转换后关系符竖直对齐，但左右两列在 MathType TeXToggle 中仍按列居中；离线/防乱码回退对象字号固定 10pt；文本框、页眉页脚与脚注/尾注中的公式仅在 `dry-run`/`validate` 中告警提示，不自动转换；已有 Word `REF`/MathType 引用域不自动重建（转换后建议 `Ctrl+A → F9` 刷新）。
- **与同类方案对比**：相比 MathType 菜单 *Convert Equations*（GUI 逐篇点选、长文档易卡死），本工具可批处理、分块续跑并做红字/结构校验；相比 Pandoc 等 Markdown 工具链，本工具直接原地修改存量 `.docx`；相比生成旧式 Equation 3.0 且依赖 LibreOffice/XeLaTeX 的同名工具，本项目产出 `Equation.DSMT4`（MathType 7），提供 Word 高质量路径 + 纯 Python 离线路径。

## 更多文档与许可

- Agent 工作流与排错：[`skill/SKILL.md`](skill/SKILL.md) · [`skill/references/conventions.md`](skill/references/conventions.md) · [`skill/references/troubleshooting.md`](skill/references/troubleshooting.md)
- 版本记录：[`CHANGELOG.md`](CHANGELOG.md) · 许可：MIT
