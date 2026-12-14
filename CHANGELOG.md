# Changelog

All notable changes to `eq2word` will be documented in this file.

## [1.2.2] - 2026-12-14

### Improved
- **GPT-6.3 Astra & OpenAI Codex Skill Compatibility (`SKILL.md`, `agents/openai.yaml`, `tests/test_eq2word.py`)**:
  - Tightened `SKILL.md` frontmatter `description` (544 → 239 chars) with front-loaded triggers and scope boundaries to prevent skill-index truncation in Codex;
  - Added official `agents/openai.yaml` metadata (`interface` + `policy.allow_implicit_invocation: true`) and explicit autonomous execution / user-override rules while preserving dependency-install and `[存疑]` confirmation gates;
  - Added `test_skill_metadata_and_openai_yaml` regression guard in `tests/test_eq2word.py`.

## [1.2.1] - 2026-12-07

### Added
- **Cross-skill `journal-presets` discovery (`eq2word.py`)**: Upgraded `find_journal_presets_repo()` to check `JOURNAL_PRESETS_DIR`, un-resolved symlink sibling, resolved sibling, local `REPO_ROOT/journal-presets`, and standard Agent skill directories (`~/.agents/skills`, `~/.mirasim/skills`, `~/.claude/skills`, `~/.gemini/config/skills`, `~/.codex/skills`, `~/journal-presets`), using `importlib.util.spec_from_file_location` to eliminate `sys.modules` stale-cache bugs.
- **Expanded built-in journal aliases & CLI summaries**: Added fallback aliases (`JGCD`, `TRO`, `TAC`, `HKXB`, `航空学报`, `自动化学报`, `thesis`, `cn-thesis`), null-safe font extraction, clean `(KeyError, ValueError, FileNotFoundError)` handling in `main()` (respecting `--json` with exit code `1`), and resolved `journal_preset` ID in both JSON and text CLI outputs.
- **CI matrix expansion**: Added `macos-latest` runner, Python `3.9` and `3.12` matrix, and `pymupdf` installation in `.github/workflows/ci.yml` so PDF extraction regression tests execute in CI.

### Fixed
- **OMML italics, whitespace & schema ordering (`eq2word.py`)**: Preserved `<w:i/>` for `\textit{foo}` in `tnr-smart` by checking `m:sty="i"` before `m:nor`; added `xml:space="preserve"` on `<m:t>` nodes with leading/trailing spaces (e.g. `\text{其中 } x`); inserted newly created `<w:rPrDefault>` at index `0` inside `<w:docDefaults>` per OOXML `CT_DocDefaults` sequence.
- **`--append` XML robustness (`eq2word.py`)**: Checked `xmlns:m` specifically on the `<w:document ...>` opening tag and replaced the 4096-byte tail window with depth-aware `<w:body>` scanning to locate trailing top-level `<w:sectPr>` of any size.
- **Clipboard & MathType hardening (`eq2word.py`)**: Added `timeout=5, stdout=DEVNULL, stderr=DEVNULL` for Linux clipboard tools, `encoding="utf-8", errors="replace"` for Windows PowerShell, skipped clipboard overwrite when `.docx` validation fails (`valid=False`), and preserved spaces inside `\text{if }` in `convert_to_mathtype_tex`.
- **Paper extractor edge cases (`extract_paper_eq.py`)**: Stopped consuming leading `{...}` on non-`alignat` environments (e.g. `\begin{equation}{a+b}=c\end{equation}`); supported `\section[Short]{Long}` and `\chapter[Short]{Long}`; fixed `\\%` even-backslash comment stripping; accumulated preceding `\nonumber`/`\notag` lines in `align` into the next numbered equation; distinguished parenthesized chapter-hyphen numbers like `"(2-3)"` from ranges `"2-3"`; guarded `.venv` subprocess re-exec against `OSError`.
- **Setup & env hints (`auto_setup.py`, `check_env.py`)**: Preserved portable `.bin` on Windows `copytree` fallback with a clear warning when `.venv` isn't copied; fixed `--dry-run` message for existing real directories; suggested `apt`/`dnf install pandoc` on Linux in `check_env.py`.
- **Docs & tests**: Updated `SKILL.md`, `README.md`, and `README_EN.md`, and added comprehensive Batch 2 regression tests in `tests/test_eq2word.py`.

## [1.2.0] - 2026-12-07

### Added
- **Journal preset integration (`--journal`)**: Added native `--journal <id|alias>` support linking with sibling `journal-presets` (with built-in fallback for common journals) to apply target journal equation font/size rules automatically.

### Fixed
- **Windows `一键安装.bat` delayed expansion**: Enabled `setlocal EnableDelayedExpansion` and switched parenthesized block checks to `!errorlevel!` / `!PY_CMD!` with explicit `winget` exit-code verification, fixing `py -3` detection and reviving the `winget` auto-install branch.
- **`--mixed` Markdown single-pass math parsing & currency guard**: Replaced sequential overlapping `re.sub` passes with a single-pass tokenizer so `\\[6pt]` / `\\(` linebreaks inside display equations never corrupt subsequent prose/equations, and guarded inline `$...$` against plain currency amounts like `$5 and $10`.
- **`validate_docx` leak detection**: Fixed `_LEAK_PAT` so leaked `\begin{...}` / `\end{...}` environments are accurately flagged instead of bypassed by a trailing `(?![A-Za-z])` lookahead.
- **Windows UTF-8 BOM support**: Switched `--file` and `--mixed` file reads to `utf-8-sig` (and stripped leading `\ufeff` on stdin) so PowerShell/Notepad UTF-8-BOM files parse cleanly.
- **`--keep-number` `\tag{...}` preservation**: Converted `\tag{X}` / `\tag*{X}` to Pandoc-renderable `\qquad (X)` / `\qquad X` when `--keep-number` is enabled so equation numbers are preserved in `.docx` OMML and MathML.
- **`strip_equation_number` & outer delimiter order**: Removed `\!` from the equation-number separator list so `y = f\!(1)` is never truncated, and fixed stripping order for trailing numbers outside `\[...\]` / `$$...$$`.
- **Tests**: Added 6 P0 regression tests in `tests/test_eq2word.py` (22/22 passing).

## [1.1.1] - 2026-12-03

### Fixed
- **macOS / Linux `.venv` re-exec bug (`extract_paper_eq.py`)**: Fixed `_maybe_reexec_in_venv()` comparing `vp.resolve() == Path(sys.executable).resolve()`, which always evaluated to `True` on Unix where `.venv/bin/python` is a symlink to the base interpreter; now compares `Path(sys.prefix).resolve()` against `eq2word/.venv` so host `python3` reliably re-execs into `.venv` for PyMuPDF PDF cropping.
- **Installer self-test coverage (`auto_setup.py`)**: Run `tests/test_eq2word.py` via `eq2word/.venv` when present so PyMuPDF PDF cropping tests execute instead of being skipped during post-install verification.
- **Docs**: Updated test suite comment in `README.md` and added `test_pdf_cli_venv_reexec` regression test in `tests/test_eq2word.py`.

## [1.1.0] - 2026-12-03

### Fixed
- **TeX command boundary bug (`\b` -> `(?![A-Za-z])`)**: Fixed macro expansion failing on subscripted macros (e.g., `\vx_i`, `\RR_1`) and `validate_docx` missing leaked commands followed by underscores (e.g., `\sum_{i=1}^n`, `\alpha_i`).
- **Nested environments inside `align`**: Replaced naive `\\` regex splitting in `extract_paper_eq.py` with depth-aware scanning so `cases`, `pmatrix`, `bmatrix`, and `aligned` inside `align` are never split in half or shift subsequent equation numbers.
- **`--mixed` Markdown normalization**: Applied `normalize_latex_for_pandoc()` to math blocks inside `--mixed` Markdown (preserving code blocks) and added explicit notice when `--clipboard` is combined with `--mixed`.
- **Safe `--append` to existing `.docx`**: Switched to minimal-invasive XML injection before trailing `<w:sectPr>` / `</w:body>` (preserving original namespaces, comments, and `mc:Ignorable`), added automatic `.docx.bak` backup (`--no-backup` to opt out), scoped leak checks to newly generated equations, and added friendly errors when the target file is open in Word/WPS.
- **OOXML schema compliance**: Fixed `<m:ctrlPr>` font preservation in `tnr-smart` mode (keeping Cambria Math metrics for stretchy delimiters/operators) and enforced canonical OOXML child order for `<w:rPr>`, `<w:pPr>`, and `<m:rPr>`.
- **Nested `\tag{...}` & clipboard edge cases**: Handled nested braces like `\tag{\text{A.1}}`, preserved spaces/CJK inside `\text{...}` in `word-latex`, expanded Unicode blackboard-bold coverage to `A–Z, 0, 1`, escaped Windows clipboard temp paths via env var, and warned on multi-equation MathML clipboard paste.
- **Windows / macOS installers**: Fixed `一键安装.bat` false positive on the 0-byte WindowsApps `python.exe` stub; fixed `一键安装.command` closing immediately on error (`set -e`); handled broken NTFS junctions and added explicit download timeouts + macOS portable Pandoc fallback in `auto_setup.py`.

### Added
- **Richer paper extraction (`extract_paper_eq.py`)**:
  - `.tex`: Added `\numberwithin{equation}{section|chapter}`, `\begin{subequations}`, parameterized `\newcommand` (1–4 args), `\DeclareMathOperator`, multi-pass macro expansion, and `alignat`.
  - `.pdf`: Activated line-level edge token merging (handles split `( 1 )` tokens and left-margin `leqno`), added cross-page confidence deduplication, exposed `--pad-top` / `--pad-bottom`, defaulted `--outdir` to system temp dir, and added ABI-safe `.venv` subprocess re-exec.
  - `.docx`: Added Pandoc-powered LaTeX extraction alongside OMML text previews.
- **Least-privilege skill workflow (`SKILL.md` & `auto_setup.py`)**:
  - Added `--deps-only` / `--no-register` to `auto_setup.py`; updated `SKILL.md` to confirm with users before installing dependencies, resolve `<SKILL_DIR>` paths explicitly, prefer `--file`/stdin for complex formulas on Windows, and document WPS Office compatibility.
- **Expanded test suite (`tests/test_eq2word.py`)**: Added regression tests covering subscripted macros, `align` + `cases`, `\numberwithin` + `subequations`, nested `\tag`, `--mixed` normalization, leak detection on `\sum_{i=1}^n`, PDF cropping (with synthetic PyMuPDF test), `.md` / `.docx` extraction, and safe `--append` with backup.

## [1.0.0] - 2026-12-02

### Added
- **Core Skill (`SKILL.md` + `references/`)**:
  - 3 input routes: screenshot transcription, garbled PDF/web copy-paste reconstruction, and full-paper extraction by equation number.
  - Anti-hallucination symbol checklist (`references/recognition-checklist.md`), format switching guide (`references/format-switching.md`), and Word Times New Roman 12pt OMML + VBA + MathType guide (`references/word-font-and-style.md`).
- **Conversion & Validation Engine (`scripts/eq2word.py`)**:
  - Default native Word OMML `.docx` generation with Smart Times New Roman (`tnr-smart`) + 宋体 + 小四 (12pt / `w:sz=24`), automatic equation number stripping, `--append` draft appending, `--mixed` Markdown paragraphs, and built-in OOXML integrity validation.
  - On-demand output switching: `docx`, `mathml`, `word-latex` (zero-dependency), and `mathtype` (zero-dependency).
  - UTF-8 safe system clipboard integration (`--clipboard`) for Windows (PowerShell `Set-Clipboard`) and macOS (`pbcopy`).
- **Paper Equation Extractor (`scripts/extract_paper_eq.py`)**:
  - Supports `.tex` (lossless extraction with nested-brace `\newcommand` macro expansion), `.pdf` (equation number locator + 300 DPI cropper via PyMuPDF with graceful fallbacks), `.md`, and `.docx`.
- **One-Click Idiot-Proof Setup (`一键安装.bat`, `一键安装.command`, `scripts/auto_setup.py`, `scripts/check_env.py`)**:
  - Auto-installs Pandoc (with portable Windows `.bin/` fallback), installs PyMuPDF into isolated `.venv/` via Tsinghua mirror, auto-registers into Antigravity / Claude Code / Codex CLI / `~/.agents/skills`, and runs end-to-end tests.
- **Automated Tests & CI (`tests/test_eq2word.py`, `.github/workflows/ci.yml`)**:
  - 9 unit/integration tests verified on both Linux and Windows via GitHub Actions.
