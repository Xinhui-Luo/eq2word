# eq2word

<p align="center">
  <strong>A Source-Available Agent Skill for Converting Paper Equations into Microsoft Word Editable Equations</strong><br/>
  <sub>Screenshots / garbled PDF copy-paste / numbered equations from uploaded papers → Native Word OMML (.docx, Times New Roman 12pt, equation numbers stripped by default), with on-demand switching to MathML, Word LaTeX, and MathType.</sub>
</p>

<p align="center">
  <a href="./README.md">简体中文</a> | English
</p>

<p align="center">
  <a href="https://github.com/Xinhui-Luo/eq2word/actions/workflows/ci.yml"><img alt="CI" src="https://github.com/Xinhui-Luo/eq2word/actions/workflows/ci.yml/badge.svg" /></a>
  <img alt="Agent Skills Spec" src="https://img.shields.io/badge/Agent_Skills-SKILL.md_Spec-2ea44f" />
  <img alt="Word OMML" src="https://img.shields.io/badge/Word-Native_OMML_%7C_TNR_12pt-2b579a" />
  <img alt="Platforms" src="https://img.shields.io/badge/Platforms-Windows_%7C_macOS_%7C_Linux-0969da" />
  <a href="./LICENSE"><img alt="License: MITNC-1.1" src="https://img.shields.io/badge/License-MITNC--1.1-red.svg" /></a>
</p>

---

## Highlights

- **3 Input Sources**:
  1. **Screenshots** (single equation, multi-equation blocks, or mixed text + math) with an anti-hallucination symbol checklist.
  2. **Garbled PDF / Web Copy-Paste**: reconstructs flattened superscripts, fractions, and broken symbol mappings.
  3. **Full Paper Extraction by Equation Number**: upload a `.pdf`, `.tex`, `.md`, or `.docx` and ask for `"Eq. (3), (6)-(8)"` — `.tex` is extracted losslessly with macro expansion, while `.pdf` equations are located and cropped at 300 DPI for accurate visual transcription.
- **Smart Word OMML Styling (Times New Roman, 12pt / 小四, No Numbers)**:
  - Automatically strips equation tags (`\tag{...}`, `(1)`, `(2.3)`).
  - Applies `<m:nor/>` + `Times New Roman` + `12pt` (`w:sz="24"`) to variables, digits, Greek letters, and upright functions while preserving italic/bold semantics, native math operator spacing (`+`, `=`), and crisp blackboard-bold / calligraphic glyphs (`ℝ`, `ℒ`).
  - Validates generated `.docx` OOXML integrity (checks `<m:oMath>` count, namespace health, and zero leaked raw LaTeX).
- **4 Output Formats On Demand** (`--format`):
  - `docx` (default): native editable Word OMML `.docx` (supports `--append` to existing drafts and `--mixed` Markdown paragraphs)
  - `mathml`: standard MathML XML (paste as plain text into Word → native equation)
  - `word-latex`: zero-dependency sanitizer for Word's built-in `Alt + =` LaTeX mode
  - `mathtype`: zero-dependency sanitizer for MathType Toggle TeX (`Alt + \`)
  - Plus `--clipboard` (UTF-8 safe PowerShell `Set-Clipboard` on Windows, `pbcopy` on macOS).
- **1-Click Setup (No Admin Required)**:
  - Windows: double-click `一键安装.bat`
  - macOS: double-click `一键安装.command`
  - CLI: `python3 scripts/auto_setup.py`

---

## Quick Start

```bash
git clone https://github.com/Xinhui-Luo/eq2word.git
cd eq2word
python scripts/auto_setup.py
# Or install dependencies only without modifying other local agents' skill directories:
python scripts/auto_setup.py --deps-only
```

> macOS note: if you downloaded the ZIP from GitHub and Finder blocks double-clicking `一键安装.command`, run `chmod +x 一键安装.command && ./一键安装.command` or `python3 scripts/auto_setup.py` in Terminal.

`auto_setup.py` automatically:
1. Installs Pandoc (or downloads an official portable binary into `eq2word/.bin/` on Windows/macOS with no admin rights).
2. Installs `pymupdf` into an isolated `eq2word/.venv/` for high-DPI PDF equation cropping.
3. Registers `eq2word` into detected local agents (`~/.gemini/config/skills`, `~/.codex/skills`, `~/.agents/skills`, etc.) using admin-free NTFS junctions (`mklink /J`) on Windows and symlinks on macOS/Linux (skippable via `--deps-only`). *(Note: Official Claude Code support has been discontinued following the switch to `MITNC-1.1`; legacy directory detection in scripts is retained only for backward compatibility. See [research-lets-go/STATEMENT.md](https://github.com/Xinhui-Luo/research-lets-go/blob/main/STATEMENT.md) for background and migration options.)*
4. Runs `scripts/check_env.py` and `tests/test_eq2word.py` to verify everything passes.

---

## CLI Examples

```bash
# Default: native Word OMML .docx (Times New Roman, 12pt, equation number stripped)
python3 scripts/eq2word.py --format docx --latex '\mathcal{L} = \frac{1}{N}\sum_{i=1}^N (y_i - \hat{y}_i)^2 \tag{3}' -o eq.docx

# Apply target journal typography automatically via journal-presets (ID / alias / built-in fallback)
python3 scripts/eq2word.py --format docx --journal ieee-tro --latex 'E = mc^2' -o eq_tro.docx
python3 scripts/eq2word.py --format docx --journal JGCD --latex 'E = mc^2' -o eq_jgcd.docx

# Append to an existing Word draft
python3 scripts/eq2word.py --format docx --latex 'E = mc^2' --append thesis.docx

# Output MathML and copy directly to system clipboard
python3 scripts/eq2word.py --format mathml --latex '\frac{\partial L}{\partial \theta}' --clipboard

# Word Alt+= compatible LaTeX (zero external dependencies)
python3 scripts/eq2word.py --format word-latex --latex '\bm{x} \in \mathbb{R}^d'

# MathType Toggle TeX (zero external dependencies)
python3 scripts/eq2word.py --format mathtype --latex '\frac{1}{n}\sum_{i=1}^n x_i'

# Extract numbered equations from a paper (.pdf / .tex / .md / .docx)
python3 scripts/extract_paper_eq.py paper.pdf --eq "3, 6-8" --outdir ./eq_crops
python3 scripts/extract_paper_eq.py paper.tex --eq "1-3"
```

---

## Research Skill Suite

| Repository | Purpose | Status |
| :--- | :--- | :--- |
| [research-lets-go](https://github.com/Xinhui-Luo/research-lets-go) | Literature discovery, attribution-audited deep reading, and Obsidian research vault | ✅ MITNC-1.1 |
| **eq2word** (this repo) | Paper equations (screenshots / text / PDF) → native Word OMML (supports `--journal`) | ✅ MITNC-1.1 |
| [tab2word](https://github.com/Xinhui-Luo/tab2word) | Zero-dependency academic three-line table converter for Word/WPS (`.docx`) | ✅ MITNC-1.1 |
| [journal-presets](https://github.com/Xinhui-Luo/journal-presets) | Machine-readable formatting presets for 27 Control/Robotics/Aerospace journals | ✅ MITNC-1.1 |
| [cite-guard](https://github.com/Xinhui-Luo/cite-guard) | Academic reference verification (Crossref/OpenAlex/arXiv), metadata enrichment & GB/T 7714 / journal formatting + Word `.docx` export | ✅ MITNC-1.1 |

---

## License

Released under the **[MIT + No Capture License (`MITNC-1.1`)](./LICENSE)** (Source-Available License, Not OSI Open Source; SPDX: `LicenseRef-MITNC-1.1`). Free for personal, academic, and commercial use by all non-Excluded parties; excludes AI labs that train on public works while imposing asymmetric research restrictions or VIP gating. See [research-lets-go/STATEMENT.md](https://github.com/Xinhui-Luo/research-lets-go/blob/main/STATEMENT.md) for background and platform migration guidance.
