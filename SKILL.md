---
name: eq2word
description: >-
  Convert academic paper equations from screenshots, copy-pasted PDF/web text,
  or uploaded papers (by equation number, e.g. "Eq. 3", "公式 (2)-(5)") into
  Microsoft Word usable equations (default: native OMML .docx in Times New Roman,
  12pt / 小四, without equation numbers), with on-demand format switching between
  docx, mathml, word-latex, and mathtype plus Windows/macOS clipboard support.
  Use when the user asks to extract, transcribe, or convert paper formulas into
  Word equations.
---

# eq2word：论文公式转 Word 可编辑公式

把论文里的**截图、复制粘贴乱码文本、或整篇论文指定公式编号**（如「提取这篇论文的公式 (3)、(5)-(7)」），准确转化为 **Microsoft Word 可直接编辑的公式**。

## 默认排版铁律（除非用户显式覆盖）

- **不带公式编号**：自动剥离原论文中的 `(1)`、`(2.3)`、`[4]`、`\tag{...}`、`\label{...}`。
- **字体与字号**：西文/数学变量与数字为 **Times New Roman（新罗马）**，中文为 **宋体**，字号 **小四（12pt / 24 半磅）**。
- **默认输出格式**：**原生 `.docx`（Word OMML 公式）**；按用户口令随时切换 `mathml` / `word-latex` / `mathtype`，并支持 `--clipboard` 一键写入 Windows/macOS 剪贴板。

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
     1. 先运行定位脚本：
        ```bash
        python3 scripts/extract_paper_eq.py "<论文路径>" --eq "3, 6-8" --outdir "<临时裁图目录>"
        ```
     2. 若为 **`.tex` / `.md`**：脚本返回无损原始 LaTeX（已展开常见 `\newcommand`），直接进入转换步骤。
     3. 若为 **`.pdf`**：
        - 若脚本输出了高清裁图 `image_path`（`engine: pymupdf` 或 `pdftoppm`），用文件读取/视觉能力**看图转录**，绝不依赖原始 PDF 文本抽取结果拼公式。
        - 若脚本返回 `mode: agent-direct-read`（未装 `pymupdf`），直接用读文件能力定位该 PDF 对应页并视觉核读，同时提示用户可 `pip install pymupdf` 提速。
     4. 核对编号与原文一一对应后，再剥离编号并转换输出。

---

## 二、按需切换输出格式

根据用户当前要求选择对应模式（未指定时默认走 **`docx`**，若用户环境尚未装 `pandoc` 则先给出 `word-latex` / `mathml` 并提示一键安装命令）。完整切换表与粘贴指南见 [format-switching.md](./references/format-switching.md)。

| 用户意图 / 口令 | `--format` | 适用场景与交付方式 |
| :--- | :--- | :--- |
| 默认 / “转成 Word” / “给我 docx” / 批量公式 / 图文混排 | `docx` | 生成 `.docx`（原生 OMML，新罗马小四，去编号）；支持 `--append <已有.docx>` 追加到论文草稿 |
| “复制直接粘进 Word” / “MathML” / “写到剪贴板” | `mathml` | 输出标准 MathML（建议加 `--clipboard`），Word 里 `Ctrl+V` / 只保留文本即变原生公式 |
| “Word LaTeX” / “Alt+=” / “不要生成文件” | `word-latex` | 零依赖输出 Word 原生 `Alt+=` 兼容子集（自动降级 `\bm`、`\mathbb`、`align` 等不兼容写法） |
| “MathType” / “Alt+\\” | `mathtype` | 零依赖输出 MathType Toggle TeX（`\[...\]` 或 `--inline` `$...$`） |

---

## 三、执行与自检闭环（本地 Agent 标准流程）

1. **首次运行或用户说“帮我一键配置/缺依赖”时**：
   - 先体检：`python3 scripts/check_env.py`
   - 若缺 Pandoc 或 PyMuPDF（或用户要求一键装好），直接运行傻瓜一键安装器：
     ```bash
     python3 scripts/auto_setup.py
     ```
     （自动装 Pandoc 或免权限便携版 `.bin/pandoc.exe`、清华源隔离 `.venv` 装 `pymupdf`、自动注册到本机所有本地 Agent 并跑完自检。）
2. **执行转换（始终以脚本完成最终格式化与校验）**：
   - **生成 `.docx`（默认新罗马 + 小四 + 去编号）**：
     ```bash
     python3 scripts/eq2word.py --format docx --latex '<LaTeX公式>' -o "<输出路径>.docx"
     ```
   - **多条公式批量生成**：将多条公式写入 JSON 数组或空行分隔的临时 `.txt`，调用：
     ```bash
     python3 scripts/eq2word.py --format docx --file "<临时文件>" -o "<输出路径>.docx"
     ```
   - **整段图文混排（保留正文 + 转换公式）**：将混排 Markdown 写入临时 `.md`，调用：
     ```bash
     python3 scripts/eq2word.py --format docx --mixed --file "<混排.md>" -o "<输出路径>.docx"
     ```
   - **追加到已有论文草稿**：加 `--append "<目标.docx>"`。
   - **一键写入系统剪贴板**：任意格式附加 `--clipboard`（Windows 走 PowerShell UTF-8 `Set-Clipboard`，规避中文 Windows 乱码）。
   - **按需覆盖排版参数**：`--size 五号` / `--font "Cambria Math"` / `--font-mode cambria` / `--keep-number`。
3. **验证与交付**：
   - `docx` 模式必须检查脚本返回的 `[PASS]` 与 `equation_count`、`leaked_latex == []`；若出现 `FAIL`（如未闭合括号或 Pandoc 未识别宏导致原样泄漏），修复 LaTeX 后重跑，直到 `[PASS]`。
   - 向用户交付时给出：
     1. **最终文件链接 / 可复制内容**（若加了 `--clipboard`，明确提示已进剪贴板、切回 Word 直接 `Ctrl+V`）；
     2. **识别对照（干净 LaTeX 预览）**，方便用户一眼核对符号；
     3. **存疑标注（如有）**，以及一句提示可随时切换 `mathml` / `word-latex` / `mathtype` 或追加到指定 `.docx`。

---

## 四、深入参考（按需查阅）

- 输出格式对照与 Word/MathType 粘贴步骤：[references/format-switching.md](./references/format-switching.md)
- 截图识别与 PDF 乱码还原自检表（易混符号）：[references/recognition-checklist.md](./references/recognition-checklist.md)
- Word 新罗马小四（OMML）底层机制、VBA 批量兜底宏与 MathType 设置：[references/word-font-and-style.md](./references/word-font-and-style.md)
