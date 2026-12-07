---
name: eq2word
description: >-
  Convert academic paper equations from screenshots, copy-pasted PDF/web text,
  or uploaded papers (by equation number, e.g. "Eq. 3", "公式 (2)-(5)") into
  Microsoft Word usable equations (default: native OMML .docx in Times New Roman,
  12pt / 小四, without equation numbers), with on-demand format switching between
  docx, mathml, word-latex, and mathtype plus Windows/macOS clipboard support.
  Use when the user asks to extract, transcribe, or convert paper formulas into
  Word equations. Not for pure LaTeX-only OCR or general non-equation Word editing.
---

# eq2word：论文公式转 Word 可编辑公式

把论文里的**截图、复制粘贴乱码文本、或整篇论文指定公式编号**（如「提取这篇论文的公式 (3)、(5)-(7)」），准确转化为 **Microsoft Word 可直接编辑的公式**。

## 默认排版铁律（除非用户显式覆盖）

- **不带公式编号**：自动剥离原论文中的 `(1)`、`(2.3)`、`[4]`、`\tag{...}`、`\label{...}`。
- **字体与字号**：西文/数学变量与数字为 **Times New Roman（新罗马）**，中文为 **宋体**，字号 **小四（12pt / 24 半磅）**。
- **默认输出格式**：**原生 `.docx`（Word OMML 公式）**；按用户口令随时切换 `mathml` / `word-latex` / `mathtype`，并支持 `--clipboard` 一键写入 Windows/macOS 剪贴板。

> **脚本路径与跨平台调用约定**：下文 `<SKILL_DIR>` 指本 `SKILL.md` 所在目录（勿假设脚本位于用户当前工作目录）；Windows 用 `python`（或 `py -3`），macOS/Linux 用 `python3`。

---

## 一、输入路由（3 类入口）

1. **截图输入（单公式 / 多公式 / 图文混排）**
   - 直接视觉读取图片，严格按 [recognition-checklist.md](./references/recognition-checklist.md) 逐字符核对易混符号（`l/1/I`、`\nu/v`、`\rho/p`、花体/黑板粗体、粗体向量、微分正体 `\mathrm{d}`）。
   - **防幻觉硬约束**：图片模糊、被水印/截断遮挡时，**绝不静默脑补**，必须在回复中标出 `[存疑]` 位置并给出最可能版本与备选。
2. **复制粘贴文本输入（PDF 乱码 / 网页 / arXiv / Markdown）**
   - 结合上下文与数学语义还原被 PDF 复制扁平化的上下标、分式、矩阵与求和上下限；展开自定义宏。
   - 若分子/分母或括号作用范围存在结构歧义，明确提示用户确认，不擅自定死。
3. **整篇论文按公式编号提取（`.pdf` / `.tex` / `.md` / `.docx`）**
   - 用户提供论文路径并点名编号（如「把这篇文章的公式 (3) 和 (6)-(8) 给我」）时：
     1. 先运行定位脚本（默认裁图输出到系统临时目录，避免污染用户论文文件夹）：
        ```bash
        python "<SKILL_DIR>/scripts/extract_paper_eq.py" "<论文路径>" --eq "3, 6-8"
        ```
     2. 若为 **`.tex` / `.md` / `.docx`（带 Pandoc）**：脚本返回结构化 LaTeX（`.tex` 已支持常见 `\newcommand` / `\DeclareMathOperator` 宏展开、`align` 内嵌 `cases`/矩阵、章节编号与 `subequations`），核对后直接进入转换步骤。
     3. 若为 **`.pdf`**：
        - 若脚本输出了裁图或整页渲染 `image_path`（`engine: pymupdf` 精准裁图，或 `engine: pypdf` / `pdfplumber` 配合 `pdftoppm` 整页渲染），用文件读取/视觉能力**看图转录**，绝不依赖原始 PDF 文本抽取结果拼公式。若遇到多行大矩阵/长公式上下边缘被裁断，追加 `--pad-top 160 --pad-bottom 160` 重裁。
        - 若脚本返回 `mode: agent-direct-read`（未装 `pymupdf`），直接用读文件能力定位该 PDF 对应页并视觉核读，同时提示用户可安装 `pymupdf` 提速。
     4. 核对编号与原文一一对应后，再剥离编号并转换输出。

---

## 二、按需切换输出格式

根据用户当前要求选择对应模式（未指定时默认走 **`docx`**；若环境尚未装 `pandoc`，先告知用户并可立即降级提供 `word-latex` / `mathtype`，或征得同意后安装依赖）。完整切换表、WPS 兼容性与粘贴指南见 [format-switching.md](./references/format-switching.md)。

| 用户意图 / 口令 | `--format` | 适用场景与交付方式 |
| :--- | :--- | :--- |
| 默认 / “转成 Word” / “给我 docx” / 批量公式 / 图文混排 / WPS | `docx` | 生成 `.docx`（原生 OMML，新罗马小四，去编号）；支持 `--append <已有.docx>`（自动生成 `.docx.bak` 备份） |
| “复制直接粘进 Word” / “MathML” / “写到剪贴板” | `mathml` | 输出标准 MathML（单条公式配合 `--clipboard` 最快；多条公式建议用 `docx`） |
| “Word LaTeX” / “Alt+=” / “不要生成文件” | `word-latex` | 零依赖输出 Word 原生 `Alt+=` 兼容子集（自动降级 `\bm`、`\mathbb`、`align` 等不兼容写法） |
| “MathType” / “Alt+\\” | `mathtype` | 零依赖输出 MathType Toggle TeX（`\[...\]` 或 `--inline` `$...$`） |

---

## 三、执行与自检闭环（本地 Agent 标准流程）

1. **环境检查与按需安装（遵守最小权限）**：
   - 先体检：`python "<SKILL_DIR>/scripts/check_env.py"`
   - 若缺 Pandoc 或 PyMuPDF：**先说明将要安装的组件并征得用户同意**，再运行仅装依赖的模式（不改动其他本地 Agent 的配置目录）：
     ```bash
     python "<SKILL_DIR>/scripts/auto_setup.py" --deps-only
     ```
     仅当用户明确要求“把 eq2word 一键注册到本机所有 Agent”时，才运行不带 `--deps-only` 的完整 `auto_setup.py`。
2. **执行转换（始终以脚本完成最终格式化与校验）**：
   - **优先用 `--file` 或 stdin 传入 LaTeX**（尤其是含导数 `'`、反斜杠、多行 `align`/`cases` 或批量公式时，可彻底规避 Windows `cmd`/PowerShell 与 bash 的引号转义坑）；输出 `.docx` 默认保存在用户当前工作区或输入文件同目录：
     ```bash
     # 推荐：写入临时 .txt / .json 后转换（单条或多条通用）
     python "<SKILL_DIR>/scripts/eq2word.py" --format docx --file "<临时公式文件>" -o "<输出路径>.docx"

     # 整段图文混排（保留正文 + 自动清洗并转换公式）
     python "<SKILL_DIR>/scripts/eq2word.py" --format docx --mixed --file "<混排.md>" -o "<输出路径>.docx"
     ```
   - 极简无引号单行公式也可直接传 `--latex`（Linux/macOS 用单引号，Windows PowerShell 优先 `--file`）：
     ```bash
     python "<SKILL_DIR>/scripts/eq2word.py" --format docx --latex "E = mc^2" -o "<输出路径>.docx"
     ```
   - **按目标期刊自动套用公式排版（`--journal <id|alias>`）**：自动发现同级或本机 Agent skills 目录中的 `journal-presets`（也可通过环境变量 `JOURNAL_PRESETS_DIR` 显式指定路径；未安装时自动回退内置常用期刊预设与别名）：
     ```bash
     python "<SKILL_DIR>/scripts/eq2word.py" --format docx --journal ieee-tro --latex "E = mc^2" -o eq_tro.docx
     python "<SKILL_DIR>/scripts/eq2word.py" --format docx --journal 航空学报 --latex "E = mc^2" -o eq_hkxb.docx
     ```
   - **追加到已有论文草稿**：加 `--append "<目标.docx>"`（脚本默认自动创建 `<目标.docx>.bak` 备份并以最小侵入方式注入，避免破坏原论文样式与 XML；加 `--no-backup` 可跳过生成 `.bak`）。
   - **一键写入系统剪贴板**：附加 `--clipboard`（Windows 走 PowerShell UTF-8 `Set-Clipboard`，规避中文 Windows 乱码；`.docx` 校验失败时自动跳过写入，不覆盖剪贴板）。
   - **按需覆盖排版与输出参数**：`--size 五号` / `--font "Times New Roman"` / `--east-asia-font "宋体"` / `--font-mode cambria`（保留 Word 原生 `Cambria Math` 数学渲染、仅统一公式字号，无需再额外传 `--font "Cambria Math"`）/ `--keep-number` / `--json`（输出结构化 JSON 结果与错误信息）。
3. **验证与交付**：
   - `docx` 模式必须检查脚本返回的 `[PASS]`、`equation_count` 与 `leaked_latex == []`；若出现 `FAIL`（如未闭合括号或 Pandoc 未识别宏导致原样泄漏），修复 LaTeX 后重跑，直到 `[PASS]`。
   - 向用户交付时给出：
     1. **最终文件链接 / 可复制内容**（若加了 `--clipboard`，明确提示已进剪贴板、切回 Word 直接 `Ctrl+V`）；
     2. **识别对照（干净 LaTeX 预览）**，方便用户一眼核对符号；
     3. **存疑标注（如有）**，以及一句提示可随时切换 `mathml` / `word-latex` / `mathtype` 或追加到指定 `.docx`。

---

## 四、深入参考（按需查阅）

- 输出格式对照、WPS 兼容性与 Word/MathType 粘贴步骤：[references/format-switching.md](./references/format-switching.md)
- 截图识别与 PDF 乱码还原自检表（易混符号）：[references/recognition-checklist.md](./references/recognition-checklist.md)
- Word 新罗马小四（OMML）底层机制、VBA 批量兜底宏与 MathType 设置：[references/word-font-and-style.md](./references/word-font-and-style.md)
