# Changelog

All notable changes to `eq2word` will be documented in this file.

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
