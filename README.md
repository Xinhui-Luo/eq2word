# eq2word

<p align="center">
  <strong>论文公式一键转 Word 可编辑公式的 Agent Skill</strong><br/>
  <sub>截图 / PDF 复制乱码 / 整篇论文按公式编号提取 → 默认原生 Word OMML（Times New Roman 新罗马 · 小四 12pt · 自动去编号），支持 4 种格式按需切换与双击一键配置。</sub>
</p>

<p align="center">
  简体中文 | <a href="./README_EN.md">English</a>
</p>

<p align="center">
  <a href="https://github.com/Xinhui-Luo/eq2word/actions/workflows/ci.yml"><img alt="CI" src="https://github.com/Xinhui-Luo/eq2word/actions/workflows/ci.yml/badge.svg" /></a>
  <img alt="Agent Skills Spec" src="https://img.shields.io/badge/Agent_Skills-SKILL.md_Spec-2ea44f" />
  <img alt="Word OMML" src="https://img.shields.io/badge/Word-Native_OMML_%7C_TNR_12pt-2b579a" />
  <img alt="Platforms" src="https://img.shields.io/badge/Platforms-Windows_%7C_macOS_%7C_Linux-0969da" />
  <a href="./LICENSE"><img alt="License: MITNC-1.1" src="https://img.shields.io/badge/License-MITNC--1.1-red.svg" /></a>
</p>

---

## 为什么做这个 Skill？

写论文、做文献复现或整理组会材料时，想把别人论文里的公式搬进 Microsoft Word，经常会踩一堆坑：
- **PDF 直接复制全是乱码**：上下标扁平化、分式断行、希腊字母变成方框；
- **普通 AI 生成的 LaTeX 贴进 Word 经常报错**：Word 原生 `Alt+=` 和 MathType 都不支持完整 TeX 宏包（如 `\bm`、`align`、自定义宏）；
- **Word 原生公式改「新罗马 + 小四」改不动**：Word 默认强制 Cambria Math，手动全选改字体常被弹回，或者把 `a + b` 挤成一团、`ℝ`/`ℒ` 变成豆腐块；
- **一篇论文里只想要第 (3) 和 (6)-(8) 号公式**：手动截图、手敲、去编号、调字号太费时间。

`eq2word` 把整条流水线做成了一个**零强制 Python 第三方依赖、双击一键装好**的跨平台 Agent Skill：

```mermaid
flowchart LR
    I["三种输入入口<br/>1. 论文截图（单条/多条/混排）<br/>2. PDF 复制乱码 / 网页文本<br/>3. 上传论文 + 点名公式编号"] --> R["视觉识别 / 源码无损提取<br/>易混符号自检 · 模糊处标存疑不脑补"]
    R --> E["eq2word.py 清洗与转换引擎<br/>自动去公式编号 · 新罗马小四智能修补 · OOXML 合法性校验"]
    E --> O["四种 Word 格式按需切换<br/>1. docx（默认原生 OMML）<br/>2. mathml（粘贴即变公式）<br/>3. word-latex（Alt+= 兼容）<br/>4. mathtype（Alt+\\ 兼容）"]
```

---

## 一、傻瓜式一键配置（推荐：下载后双击就完事）

### 方式 A：下载压缩包直接双击（最适合 Windows 同学）
1. 点击页面右上角绿色 **`Code` → `Download ZIP`** 并解压；
2. 进入解压后的 `eq2word` 文件夹：
   - **Windows 同学**：双击 **`一键安装.bat`**
   - **macOS 同学**：双击 **`一键安装.command`**（注：通过浏览器 Download ZIP 下载时，macOS 会去掉脚本执行权限；若双击提示无权打开，在终端进入该文件夹执行 `chmod +x 一键安装.command && ./一键安装.command` 或直接运行 `python3 scripts/auto_setup.py`）

### 方式 B：命令行克隆后一键安装
```bash
git clone https://github.com/Xinhui-Luo/eq2word.git
cd eq2word
# Windows 用 python，macOS/Linux 用 python3
python scripts/auto_setup.py
# 若只想装 Pandoc / PyMuPDF，不自动注册其他 Agent 目录：
python scripts/auto_setup.py --deps-only
```

> 也可以直接把文件夹丢进工作区，对你的本地 Agent 说一句：**「帮我运行 `eq2word/scripts/auto_setup.py` 一键配好」**。

### 一键安装脚本会自动替你干完 4 件事（免管理员权限、免手配环境变量）
1. **自动配置 Pandoc**：Windows 优先 `winget` 安装，失败时自动下载官方绿色便携版解压到 `eq2word/.bin/pandoc.exe`；macOS 优先 `brew`，无 Homebrew 时自动下载官方便携版到 `eq2word/.bin/pandoc`。
2. **国内清华源自动装 PyMuPDF**：装在独立隔离的 `eq2word/.venv/` 中，不污染系统 Python，开启 **PDF 论文按公式编号自动高清裁图**。
3. **自动注册到本机本地 Agent**（加 `--deps-only` 可跳过）：自动探测并接入 **Antigravity (`~/.gemini/config/skills`)、Codex CLI (`~/.codex/skills`) 与 `~/.agents/skills`** 等本地技能目录（Windows 使用免管理员权限的 `mklink /J` 目录联接，macOS 使用软链）。*注：本仓库已切换至 [`MITNC-1.1`](./LICENSE) 并停止官方推荐与适配 Claude Code（旧版脚本中的探测路径仅作历史兼容保留），推荐使用 DeepSeek Harness、Kimi Code、ZCode、Antigravity 或 Codex CLI，详情与迁移说明见 [research-lets-go/STATEMENT.md](https://github.com/Xinhui-Luo/research-lets-go/blob/main/STATEMENT.md)。*
4. **自动跑完端到端单元测试**：看到 `🎉 全部配置完成` 后重开一次本地 Agent 即可直接使用。

---

## 二、日常怎么用？（直接说人话）

| 你想做什么 | 直接这样对本地 Agent 说 |
| :--- | :--- |
| **截图转 Word 公式** | 发一张截图：「把图里的公式转成 Word 公式」 |
| **修复 PDF 复制乱码** | 粘贴乱码文本：「这段从 PDF 复制的公式乱了，还原成 Word 公式并写入剪贴板」 |
| **整篇论文按编号提取** | 上传 `.pdf` / `.tex` / `.md` / `.docx`：「把这篇论文的公式 (3) 和 (6)-(8) 提取出来，生成一个 docx」 |
| **追加到已有论文草稿** | 「把这几个公式追加到我的 `thesis.docx` 末尾」 |
| **整段图文混排** | 「把下面这段中英文和行内/行间公式整体转成 Word 文档」 |
| **随时切换输出格式** | 「刚才那条换成 MathML 写剪贴板」/「换成 Word `Alt+=` LaTeX」/「换成 MathType 格式」 |
| **临时覆盖排版要求** | 「这次保留原公式编号，字号改成五号」/「字体保持 Cambria Math」 |

---

## 三、默认排版规范与 4 种格式对照

默认遵循中文高校硕博论文常见要求：**Times New Roman（新罗马）+ 宋体、小四（12pt / 24 半磅）、自动剥离公式编号**。

| 格式 (`--format`) | Word 里怎么用 | 特点与适用场景 | 依赖 |
| :--- | :--- | :--- | :--- |
| **`docx`**（默认） | 打开 `.docx`，`Ctrl+C` / `Ctrl+V` 贴进自己论文 | **最省心、零报错**；原生可编辑 OMML；智能新罗马小四修补（变量斜体、数字/函数正体、粗体向量保留，运算符间距与 `ℝ`/`ℒ` 不乱码）；支持批量、混排与 `--append` 追加 | Pandoc（一键脚本自动装） |
| **`mathml`** | 搭配 `--clipboard`，在 Word 里 `Ctrl+V`（选「只保留文本」）直接变原生公式 | 不必打开额外 `.docx`，单条公式最快 | Pandoc |
| **`word-latex`** | Word 里按 `Alt + =` 选 LaTeX 模式，粘贴后回车 | **零本地依赖**；自动清洗 Word 不认的 `\bm`、`\mathbb`、`\dfrac`、`align` 等语法 | 零依赖 |
| **`mathtype`** | 贴进 Word 后选中按 `Alt + \` 一键转 MathType | **零本地依赖**；专为强制要求 MathType 的论文模板优化 | 零依赖 |

> 💡 所有格式均支持 `--clipboard` 一键写入剪贴板（Windows 走 PowerShell UTF-8 `Set-Clipboard`，彻底避免中文 Windows 下 `clip.exe` 乱码）。

---

## 四、脚本命令行速查

> Windows 请用 `python`（或 `py -3`），macOS / Linux 请用 `python3`；多行或含引号的公式推荐写入文件后通过 `--file` 传入。

```bash
# 1. 默认：生成新罗马、小四、无编号的 Word .docx（带 OOXML 自动校验）
python scripts/eq2word.py --format docx --latex '\mathcal{L} = \frac{1}{N}\sum_{i=1}^N (y_i - \hat{y}_i)^2' -o eq.docx

# 2. 按目标期刊规范自动套用公式字号与字体（联动 journal-presets，支持 ID/中英文别名与内置兜底）
python scripts/eq2word.py --format docx --journal ieee-tro --latex 'E = mc^2' -o eq_tro.docx
python scripts/eq2word.py --format docx --journal 航空学报 --latex 'E = mc^2' -o eq_hkxb.docx

# 3. 追加到已有 Word 文档末尾（自动生成 thesis_draft.docx.bak 备份，最小侵入注入）
python scripts/eq2word.py --format docx --latex 'E = mc^2' --append thesis_draft.docx

# 4. 输出 MathML 并直接写入系统剪贴板
python scripts/eq2word.py --format mathml --latex '\frac{\partial L}{\partial \theta}' --clipboard

# 5. 输出 Word Alt+= 兼容 LaTeX（无需 Pandoc）
python scripts/eq2word.py --format word-latex --latex '\bm{x} \in \mathbb{R}^d'

# 6. 输出 MathType Toggle TeX（无需 Pandoc）
python scripts/eq2word.py --format mathtype --latex '\frac{1}{n}\sum_{i=1}^n x_i'

# 7. 上传整篇论文按编号提取（.pdf 高清裁图 / .tex 源码无损提取 / .md / .docx）
python scripts/extract_paper_eq.py paper.pdf --eq "3, 6-8" --pad-top 120 --pad-bottom 120
python scripts/extract_paper_eq.py paper.tex --eq "1, 2.1-2.3"

# 8. 环境体检 & 运行全部单元测试
python scripts/check_env.py
python tests/test_eq2word.py
```

---

## 五、项目目录结构

```text
eq2word/
├── SKILL.md                           # Agent Skill 主指令（支持 DeepSeek Harness / Kimi Code / ZCode / Antigravity / Codex 等）
├── 一键安装.bat                        # Windows 双击傻瓜一键安装器
├── 一键安装.command                    # macOS 双击傻瓜一键安装器
├── scripts/
│   ├── auto_setup.py                  # 跨平台一键环境配置与多 Agent 自动注册脚本
│   ├── eq2word.py                     # 核心转换引擎（docx / mathml / word-latex / mathtype / clipboard / OOXML 校验）
│   ├── extract_paper_eq.py            # 整篇论文按公式编号提取（.pdf 定位裁图 / .tex 宏展开无损提取 / .md / .docx）
│   └── check_env.py                   # 环境体检脚本
├── references/
│   ├── format-switching.md            # 4 种格式切换与 Word / MathType 粘贴步骤
│   ├── recognition-checklist.md       # 截图识别与 PDF 乱码还原易混符号自检表
│   └── word-font-and-style.md         # Word 新罗马小四 OMML 底层原理、VBA 批量兜底宏与 MathType 预设
├── tests/
│   └── test_eq2word.py                # 自动化单元测试与回归测试套件
├── README.md                          # 中文说明
├── README_EN.md                       # English README
├── CHANGELOG.md                       # 版本记录
└── LICENSE                            # MITNC-1.1（MIT + No Capture，源码可得协议）
```

---

## 科研 Skill 矩阵（Research Skill Suite）

| 项目 | 定位 | 状态 |
| :--- | :--- | :--- |
| [research-lets-go](https://github.com/Xinhui-Luo/research-lets-go) | 科研前半程：文献检索验真、归因精读、逆向降维开题、Obsidian 知识库 | ✅ MITNC-1.1 |
| **eq2word**（本仓库） | 论文公式截图/文本/整篇 PDF → Word 原生可编辑 OMML 公式（支持 `--journal`） | ✅ MITNC-1.1 |
| [tab2word](https://github.com/Xinhui-Luo/tab2word) | 论文表格截图/LaTeX/CSV → Word 原生标准学术三线表（零依赖） | ✅ MITNC-1.1 |
| [journal-presets](https://github.com/Xinhui-Luo/journal-presets) | 控制·机器人·航空航天 27 个中英文期刊机器可读排版规范底座 | ✅ MITNC-1.1 |
| [cite-guard](https://github.com/Xinhui-Luo/cite-guard) | 参考文献防幻觉验真 + 元数据补全 + GB/T 7714 / 期刊格式与 Word `.docx` 导出 | ✅ MITNC-1.1 |

---

## 许可协议

本项目采用 **[MIT + No Capture License (`MITNC-1.1`)](./LICENSE)**（源码可得协议，非 OSI 开源协议；SPDX：`LicenseRef-MITNC-1.1`）。所有个人、高校、科研团队及非受限企业均可免费使用、修改、分发与商用，仅排除对公开科研实施双标限制或 VIP 门禁的封闭 AI 厂商。关于换证背景、立场声明与平台迁移指引，详见 [research-lets-go/STATEMENT.md](https://github.com/Xinhui-Luo/research-lets-go/blob/main/STATEMENT.md)。
