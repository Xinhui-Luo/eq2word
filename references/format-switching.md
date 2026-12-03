# 输出格式按需切换与 Word / WPS 粘贴指南

`eq2word` 支持 4 种输出格式，均默认**去除公式编号**，并针对 **Windows + Microsoft Word** 优化（同时说明 WPS 兼容性）。

> Windows 请使用 `python`（或 `py -3`），macOS/Linux 使用 `python3`；含引号或多行公式推荐通过 `--file` 传入。

---

## 1. `docx`（默认推荐：原生 OMML `.docx`）

- **适用场景**：批量提取公式、复杂矩阵/分段函数/多行对齐、整段文字与公式混排、要求严格新罗马小四排版、**以及 WPS Office 用户**。
- **命令示例**：
  ```bash
  # 单条或多条公式（推荐 --file 规避引号转义）-> 生成新罗马小四 .docx
  python scripts/eq2word.py --format docx --file formulas.txt -o out.docx

  # 追加到同学已有的论文草稿末尾（自动创建 thesis_draft.docx.bak 备份）
  python scripts/eq2word.py --format docx --file formulas.txt --append thesis_draft.docx

  # 单条公式同时把 MathML 写入剪贴板（切回 Word 直接 Ctrl+V）
  python scripts/eq2word.py --format docx --latex "E = mc^2" -o out.docx --clipboard
  ```
- **Word / WPS 中用法**：双击打开 `.docx`，选中公式 `Ctrl+C` → 切回自己的论文 `Ctrl+V`；双击公式可原生编辑。

---

## 2. `mathml`（纯文本粘贴即变 Word 原生公式）

- **适用场景**：只需要 **1 条**公式，不想打开额外 `.docx` 文件（Microsoft Word 一次粘贴仅识别单个 `<math>` 节点；**多条公式请改用 `docx`**）。
- **命令示例**：
  ```bash
  python scripts/eq2word.py --format mathml --file eq.txt --clipboard
  ```
- **Windows Microsoft Word 粘贴步骤**：
  1. 在 Word 中按 `Ctrl+V`（若粘贴出 XML 源码，点右下角粘贴选项选 **「只保留文本」**，或按 `Ctrl+Alt+V` → 选 **「无格式文本」**）。
  2. Word 自动将 `<math xmlns="http://www.w3.org/1998/Math/MathML">...</math>` 转换为原生可编辑公式。
  3. 粘贴后如字号受光标处样式影响，选中公式在「开始」选项卡设为 **Times New Roman / 小四（12pt）**。

---

## 3. `word-latex`（Word 原生 `Alt + =` 兼容 LaTeX，零本地依赖）

- **适用场景**：目标机器尚未安装 `pandoc`，或用户只想直接拿纯文本代码。
- **命令示例**：
  ```bash
  python scripts/eq2word.py --format word-latex --file eq.txt --clipboard
  ```
- **脚本自动完成的兼容降级**：
  - `\bm` / `\boldsymbol` → `\mathbf`
  - `\mathbb{A-Z,0,1}` / `\mathbbm{1}` / `\mathds{1}` → Unicode 黑板粗体（`ℝ`, `𝔼`, `𝟙` 等，Word LaTeX 直接识别）
  - `\dfrac` / `\tfrac` / `\cfrac` → `\frac`
  - `\operatorname{...}` → `\mathrm{...}`；纯 ASCII 单词 `\text{foo}` → `\mathrm{foo}`，含空格或中文的 `\text{...}` 保持原样避免吞空格
  - 去除 Word 不认的 `\displaystyle`、`\limits`、`\Bigl`/`\Bigr`
  - `align`/`aligned`/`split` → 降级为 `matrix` 并提示风险
- **Windows Word 粘贴步骤**：
  1. 按 `Alt + =` 插入公式框；
  2. 确认顶部「公式」选项卡已选 **LaTeX**（而非 Unicode）；
  3. `Ctrl+V` 粘贴后按 **回车（Enter）** 或选 **转换 → 专业**。

---

## 4. `mathtype`（MathType Toggle TeX，零本地依赖）

- **适用场景**：高校毕业论文模板硬性要求使用 **MathType** 对象。
- **命令示例**：
  ```bash
  # 行间公式（\[ ... \]）
  python scripts/eq2word.py --format mathtype --file eq.txt --clipboard

  # 行内公式（$ ... $）
  python scripts/eq2word.py --format mathtype --inline --file eq.txt --clipboard
  ```
- **Windows Word / WPS + MathType 粘贴步骤**：
  1. 直接把带 `\[ ... \]` 或 `$ ... $` 的代码粘贴进正文；
  2. 选中该段代码（或把光标放在代码内），按 **`Alt + \`**（MathType 的 Toggle TeX 快捷键）一键转为 MathType 公式；
  3. 字体字号由 MathType 预设控制（详见 [word-font-and-style.md](./word-font-and-style.md)）。

---

## 5. WPS Office 兼容性说明

- **`docx`（最推荐）**：WPS 文字原生支持 Word OMML 公式，直接打开 `.docx` 复制粘贴即可编辑并保留新罗马小四样式。
- **`mathtype`**：若本机安装了 MathType 插件并已接入 WPS，直接可用 `Alt + \` 转换。
- **`mathml` / `word-latex`**：WPS 对“纯文本粘贴 MathML 自动转公式”及 `Alt + =` LaTeX 模式的支持因版本差异较大，WPS 用户优先使用默认的 **`docx`** 格式。
