# 输出格式按需切换与 Word 粘贴指南

`eq2word` 支持 4 种输出格式，均默认**去除公式编号**，并针对 **Windows + Microsoft Word** 优化。

---

## 1. `docx`（默认推荐：原生 OMML `.docx`）

- **适用场景**：批量提取公式、复杂矩阵/分段函数/多行对齐、整段文字与公式混排、要求严格新罗马小四排版。
- **命令示例**：
  ```bash
  # 单条公式 -> 生成新罗马小四 .docx
  python3 scripts/eq2word.py --format docx --latex 'E = mc^2' -o out.docx

  # 追加到同学已有的论文草稿末尾
  python3 scripts/eq2word.py --format docx --latex 'E = mc^2' --append thesis_draft.docx

  # 同时把 MathML 写入剪贴板（切回 Word 直接 Ctrl+V）
  python3 scripts/eq2word.py --format docx --latex 'E = mc^2' -o out.docx --clipboard
  ```
- **Word 中用法**：双击打开 `.docx`，选中公式 `Ctrl+C` → 切回自己的论文 `Ctrl+V`；双击公式可原生编辑。

---

## 2. `mathml`（纯文本粘贴即变 Word 原生公式）

- **适用场景**：只需要 1–2 条公式，不想打开额外 `.docx` 文件。
- **命令示例**：
  ```bash
  python3 scripts/eq2word.py --format mathml --latex '\frac{\partial L}{\partial x}' --clipboard
  ```
- **Windows Word 粘贴步骤**：
  1. 在 Word 中按 `Ctrl+V`（若粘贴出 XML 源码，点右下角粘贴选项选 **「只保留文本」**，或按 `Ctrl+Alt+V` → 选 **「无格式文本」**）。
  2. Word 自动将 `<math xmlns="http://www.w3.org/1998/Math/MathML">...</math>` 转换为原生可编辑公式。
  3. 粘贴后如字号受光标处样式影响，选中公式在「开始」选项卡设为 **Times New Roman / 小四（12pt）**。

---

## 3. `word-latex`（Word 原生 `Alt + =` 兼容 LaTeX，零本地依赖）

- **适用场景**：目标机器尚未安装 `pandoc`，或用户只想直接拿纯文本代码。
- **命令示例**：
  ```bash
  python3 scripts/eq2word.py --format word-latex --latex '\mathbb{R}^d, \bm{x}' --clipboard
  ```
- **脚本自动完成的兼容降级**：
  - `\bm` / `\boldsymbol` → `\mathbf`
  - `\mathbb{R}` 等 → Unicode `ℝ`（Word LaTeX 直接识别）
  - `\dfrac` / `\tfrac` → `\frac`
  - `\operatorname{...}` / `\text{...}` → `\mathrm{...}`
  - 去除 Word 不认的 `\displaystyle`、`\limits`、`\Bigl`/`\Bigr`
  - `align`/`aligned` → 降级为 `matrix` 并提示风险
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
  python3 scripts/eq2word.py --format mathtype --latex '\frac{1}{n}\sum_{i=1}^n x_i' --clipboard

  # 行内公式（$ ... $）
  python3 scripts/eq2word.py --format mathtype --inline --latex '\alpha_i \in \mathbb{R}' --clipboard
  ```
- **Windows Word + MathType 粘贴步骤**：
  1. 直接把带 `\[ ... \]` 或 `$ ... $` 的代码粘贴进 Word 正文；
  2. 选中该段代码（或把光标放在代码内），按 **`Alt + \`**（MathType 的 Toggle TeX 快捷键）一键转为 MathType 公式；
  3. 字体字号由 MathType 预设控制（详见 [word-font-and-style.md](./word-font-and-style.md)）。
