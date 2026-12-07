#!/usr/bin/env python3
"""
eq2word.py — Convert LaTeX / paper formulas into Microsoft Word usable formats.

Supported formats:
  - docx       (default): Native Word OMML .docx, Times New Roman, 12pt (小四), no equation numbers
  - mathml     : Standard MathML XML (copy & paste as plain text into Word -> native equation)
  - word-latex : Word native Alt+= LaTeX compatible subset (zero external dependencies)
  - mathtype   : MathType Toggle TeX (Alt+\\) compatible LaTeX (zero external dependencies)

Works on Windows and macOS using Python 3 standard library (+ Pandoc when generating docx/mathml).
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

REPO_ROOT = Path(__file__).resolve().parent.parent

# Ensure UTF-8 stdout/stderr on Windows consoles
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_NS = "http://www.w3.org/XML/1998/namespace"

# Standard Chinese font size map -> half-points (Word w:sz value)
FONT_SIZE_MAP = {
    "初号": 84,
    "小初": 72,
    "一号": 52,
    "小一": 48,
    "二号": 44,
    "小二": 36,
    "三号": 32,
    "小三": 30,
    "四号": 28,
    "小四": 24,  # 12pt (default)
    "五号": 21,  # 10.5pt
    "小五": 18,  # 9pt
    "六号": 15,  # 7.5pt
}

# Lowercase Greek letters (italicized by default in math typography)
LOWERCASE_GREEK = set(
    "αβγδεζηθικλμνξοπρςστυφχψωϵϑϰϕϱϖ"
)
UPPERCASE_GREEK = set(
    "ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ"
)

# Full Unicode Mathematical Double-Struck map (A-Z, 0, 1) for Word native Alt+= LaTeX
BLACKBOARD_BOLD_MAP = {
    "A": "𝔸", "B": "𝔹", "C": "ℂ", "D": "𝔻", "E": "𝔼", "F": "𝔽",
    "G": "𝔾", "H": "ℍ", "I": "𝕀", "J": "𝕁", "K": "𝕂", "L": "𝕃",
    "M": "𝕄", "N": "ℕ", "O": "𝕆", "P": "ℙ", "Q": "ℚ", "R": "ℝ",
    "S": "𝕊", "T": "𝕋", "U": "𝕌", "V": "𝕍", "W": "𝕎", "X": "𝕏",
    "Y": "𝕐", "Z": "ℤ", "0": "𝟘", "1": "𝟙",
}

# Canonical OOXML child orders (ISO/IEC 29500-1)
_W_RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath", "rPrChange",
]
_W_PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
    "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
    "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
    "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
    "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl",
    "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
]
_M_RPR_ORDER = ["lit", "nor", "scr", "sty", "brk", "aln"]


def parse_size_half_points(size_spec: str) -> int:
    """Convert '小四', '12', '12pt', '10.5pt', etc. into Word half-points."""
    s = str(size_spec).strip()
    if s in FONT_SIZE_MAP:
        return FONT_SIZE_MAP[s]
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(?:pt|磅)?", s, re.IGNORECASE)
    if m:
        return int(round(float(m.group(1)) * 2))
    raise ValueError(f"Unsupported font size: {size_spec!r}. Use e.g. '小四', '12pt', '10.5pt'.")


def find_pandoc() -> Optional[str]:
    """Locate pandoc executable in local eq2word/.bin, PATH, or common Windows/macOS install locations."""
    # 1. Check portable bundled binary inside eq2word/.bin/ first
    skill_root = Path(__file__).resolve().parent.parent
    local_bin_names = ["pandoc.exe", "pandoc"] if platform.system() == "Windows" else ["pandoc"]
    for name in local_bin_names:
        local_cand = skill_root / ".bin" / name
        if local_cand.is_file():
            return str(local_cand)

    found = shutil.which("pandoc")
    if found:
        return found
    candidates: List[Path] = []
    if platform.system() == "Windows":
        local_app = os.environ.get("LOCALAPPDATA", "")
        prog_files = os.environ.get("ProgramFiles", r"C:\Program Files")
        prog_x86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        user_profile = os.environ.get("USERPROFILE", "")
        if local_app:
            candidates.append(Path(local_app) / "Pandoc" / "pandoc.exe")
            candidates.append(Path(local_app) / "Microsoft" / "WinGet" / "Links" / "pandoc.exe")
        candidates.extend([
            Path(prog_files) / "Pandoc" / "pandoc.exe",
            Path(prog_x86) / "Pandoc" / "pandoc.exe",
            Path(user_profile) / "scoop" / "shims" / "pandoc.exe",
            Path(r"C:\ProgramData\chocolatey\bin\pandoc.exe"),
        ])
    else:
        candidates.extend([
            Path("/opt/homebrew/bin/pandoc"),
            Path("/usr/local/bin/pandoc"),
            Path("/usr/bin/pandoc"),
        ])
    for cand in candidates:
        if cand.is_file():
            return str(cand)
    return None


def _read_braced_group(src: str, start: int) -> Optional[Tuple[str, int]]:
    """Read a balanced {...} group starting at src[start] == '{'. Returns (inner, next_pos)."""
    if start >= len(src) or src[start] != "{":
        return None
    depth = 0
    i = start
    while i < len(src):
        ch = src[i]
        if ch == "\\" and i + 1 < len(src):
            i += 2
            continue
        if ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                return src[start + 1 : i], i + 1
        i += 1
    return None


def _strip_braced_command(src: str, cmd_regex: str) -> str:
    """Remove all occurrences of a LaTeX command followed by a balanced {...} argument (handles nested braces)."""
    pat = re.compile(cmd_regex)
    out: List[str] = []
    pos = 0
    while True:
        m = pat.search(src, pos)
        if not m:
            out.append(src[pos:])
            break
        out.append(src[pos : m.start()])
        brace_start = m.end()
        while brace_start < len(src) and src[brace_start].isspace():
            brace_start += 1
        braced = _read_braced_group(src, brace_start)
        if braced is not None:
            pos = braced[1]
        else:
            out.append(src[m.start() : m.end()])
            pos = m.end()
    return "".join(out)


def _replace_tag_commands_for_pandoc(src: str) -> str:
    """
    Convert \\tag{X} -> \\qquad (X) and \\tag*{X} -> \\qquad X (with balanced braces)
    so Pandoc texmath preserves equation numbers when keep_number=True.
    """
    pat = re.compile(r"\\tag(\*?)(?![A-Za-z])")
    out: List[str] = []
    pos = 0
    while True:
        m = pat.search(src, pos)
        if not m:
            out.append(src[pos:])
            break
        prefix_chunk = src[pos : m.start()]
        out.append(prefix_chunk)
        is_starred = m.group(1) == "*"
        brace_start = m.end()
        while brace_start < len(src) and src[brace_start].isspace():
            brace_start += 1
        braced = _read_braced_group(src, brace_start)
        if braced is not None:
            inner = braced[0].strip()
            next_pos = braced[1]
            if inner:
                prev_text = "".join(out)
                lead = "" if (not prev_text or prev_text[-1].isspace()) else " "
                if is_starred:
                    trail = (
                        " "
                        if (
                            inner[-1].isalpha()
                            and next_pos < len(src)
                            and src[next_pos].isalpha()
                        )
                        else ""
                    )
                    out.append(f"{lead}\\qquad {inner}{trail}")
                else:
                    out.append(f"{lead}\\qquad ({inner})")
            pos = next_pos
        else:
            out.append(src[m.start() : m.end()])
            pos = m.end()
    return "".join(out)


def strip_outer_delimiters(latex: str) -> str:
    """Remove outer $, $$, \\[...\\], \\(...\\), or equation/subequations environments."""
    s = latex.strip()
    # Unwrap \begin{subequations} ... \end{subequations}
    sub_env = re.fullmatch(r"\\begin\{subequations\}(.*)\\end\{subequations\}", s, flags=re.DOTALL)
    if sub_env:
        s = sub_env.group(1).strip()
    # Unwrap \begin{equation[*]} ... \end{equation[*]}
    eq_env = re.fullmatch(
        r"\\begin\{(equation\*?|displaymath)\}(.*)\\end\{\1\}",
        s,
        flags=re.DOTALL,
    )
    if eq_env:
        s = eq_env.group(2).strip()
    if s.startswith("$$") and s.endswith("$$") and len(s) >= 4:
        s = s[2:-2].strip()
    elif s.startswith(r"\[") and s.endswith(r"\]") and len(s) >= 4:
        s = s[2:-2].strip()
    elif s.startswith(r"\(") and s.endswith(r"\)") and len(s) >= 4:
        s = s[2:-2].strip()
    elif s.startswith("$") and s.endswith("$") and len(s) >= 2 and s.count("$") == 2:
        s = s[1:-1].strip()
    return s


def strip_equation_number(latex: str) -> str:
    """Strip LaTeX equation numbering tags (including nested braces) and trailing standalone numbers."""
    s = latex.strip()
    # Remove \tag*{...}, \tag{...}, \label{...} even with nested braces like \tag{\text{A.1}}
    s = _strip_braced_command(s, r"\\tag\*?(?![A-Za-z])")
    s = _strip_braced_command(s, r"\\label(?![A-Za-z])")
    s = re.sub(r"\\(nonumber|notag)(?![A-Za-z])", "", s)
    s = _strip_braced_command(s, r"\\l?eqno(?![A-Za-z])")
    s = re.sub(r"\\l?eqno(?![A-Za-z])\s*(?:\([^()]*\)|\[[^\[\]]*\])", "", s)
    # Remove trailing standalone number after explicit spacing: e.g. \quad (1), \qquad (2.1a),   （3）
    # Note: do NOT match negative thin space \! (used inside math like f\!(1))
    s = re.sub(
        r"(?:\s*\\(?:q?quad|hfill|enspace|,|;|hspace\{[^{}]*\})\s*|\s{2,})"
        r"(?:[\(（\[]\s*[A-Za-z]?\d+(?:[.\-]\d+)*[a-zA-Z]?\s*[\)）\]])\s*$",
        "",
        s,
    )
    return s.strip()


def _prepare_formula_body(latex: str, keep_number: bool = False) -> str:
    """Strip outer delimiters and (unless keep_number) equation numbers outside or inside them."""
    if keep_number:
        return strip_outer_delimiters(latex)
    s = strip_equation_number(latex)
    s = strip_outer_delimiters(s)
    s = strip_equation_number(s)
    s = strip_outer_delimiters(s)
    return s


def normalize_latex_for_pandoc(latex: str, keep_number: bool = False) -> str:
    """Clean LaTeX so Pandoc texmath converts it cleanly into native OMML / MathML."""
    s = _prepare_formula_body(latex, keep_number=keep_number)
    if keep_number:
        s = _replace_tag_commands_for_pandoc(s)

    # Strip subequations wrappers if nested
    s = re.sub(r"\\(?:begin|end)\{subequations\}", "", s)

    # Convert top-level align/gather/multline/eqnarray/split environments to inner variants valid inside $$...$$
    env_map = {
        "align": "aligned",
        "align*": "aligned",
        "eqnarray": "aligned",
        "eqnarray*": "aligned",
        "gather": "gathered",
        "gather*": "gathered",
        "multline": "gathered",
        "multline*": "gathered",
        "flalign": "aligned",
        "flalign*": "aligned",
        "split": "aligned",
    }
    for src, dst in env_map.items():
        s = re.sub(rf"\\begin\{{{re.escape(src)}\}}", rf"\\begin{{{dst}}}", s)
        s = re.sub(rf"\\end\{{{re.escape(src)}\}}", rf"\\end{{{dst}}}", s)

    # Remove alignat argument: \begin{alignat*}{2} -> \begin{aligned}
    s = re.sub(r"\\begin\{alignat\*?\}\{[^{}]*\}", r"\\begin{aligned}", s)
    s = re.sub(r"\\end\{alignat\*?\}", r"\\end{aligned}", s)

    # Common macro normalizations supported reliably by Pandoc texmath (use (?![A-Za-z]) so _i is matched)
    s = re.sub(r"\\bm(?![A-Za-z])", r"\\boldsymbol", s)
    s = re.sub(r"\\(?:mathbbm|mathds)(?![A-Za-z])", r"\\mathbb", s)
    s = re.sub(r"\\coloneqq(?![A-Za-z])", ":=", s)
    s = re.sub(r"\\eqqcolon(?![A-Za-z])", "=:", s)
    s = re.sub(r"\\eqref\{([^{}]*)\}", r"(\1)", s)
    s = re.sub(r"\\Bigl(?![A-Za-z])", r"\\Big", s)
    s = re.sub(r"\\Bigr(?![A-Za-z])", r"\\Big", s)
    s = re.sub(r"\\bigl(?![A-Za-z])", r"\\big", s)
    s = re.sub(r"\\bigr(?![A-Za-z])", r"\\big", s)
    s = re.sub(r"\\biggl(?![A-Za-z])", r"\\bigg", s)
    s = re.sub(r"\\biggr(?![A-Za-z])", r"\\bigg", s)
    s = re.sub(r"\\Biggl(?![A-Za-z])", r"\\Bigg", s)
    s = re.sub(r"\\Biggr(?![A-Za-z])", r"\\Bigg", s)
    s = re.sub(r"\\displaystyle(?![A-Za-z])", "", s)
    s = re.sub(r"\\textstyle(?![A-Za-z])", "", s)
    # Remove trailing line break before \end{aligned} / \end{cases}
    s = re.sub(r"\\\\\s*(?=\\end\{)", "\n", s)
    return s.strip()


_MIXED_MATH_PAT = re.compile(
    r"(?<!\\)\$\$(?P<disp_dd>.*?)\$\$"
    r"|(?<!\\)\\\[(?P<disp_brack>.*?)(?<!\\)\\\]"
    r"|(?P<disp_env>\\begin\{(?P<env>(?:equation|alignat|align|gather|multline|flalign|eqnarray)\*?)\}.*?\\end\{(?P=env)\})"
    r"|(?<!\\)\\\((?P<inl_paren>.+?)(?<!\\)\\\)"
    r"|(?<!\\)(?<!\$)\$(?!\$)(?!\s)(?P<inl_dollar>(?:\\\$|[^\n$])+?)(?<!\s)(?<!\\)\$(?!\$)(?!\d)",
    flags=re.DOTALL,
)
_CURRENCY_PROSE_START_PAT = re.compile(r"^\d+(?:[.,]\d+)*\s+(?:[a-z]{2,}|a\s+[a-z]{2,})\b")
_MATH_OPERATOR_PAT = re.compile(r"[=+\-^_\\<>*/]")


def _normalize_mixed_markdown(md: str, keep_number: bool = False) -> str:
    """
    Normalize LaTeX inside $$...$$, \\[...\\], standalone display environments, \\(...\\), and $...$
    math segments of a mixed Markdown document in a single pass while preserving prose, currency,
    and fenced/inline code blocks untouched.
    """
    # Tokenize code blocks first so we never mutate code snippets
    code_pat = re.compile(r"(```.*?```|`[^`\n]+`)", flags=re.DOTALL)
    parts = code_pat.split(md)

    def _replace_math(m: re.Match) -> str:
        if m.group("disp_dd") is not None:
            raw = m.group("disp_dd")
            if not raw.strip():
                return m.group(0)
            inner = normalize_latex_for_pandoc(raw, keep_number=keep_number)
            return f"$$\n{inner}\n$$"
        if m.group("disp_brack") is not None:
            raw = m.group("disp_brack")
            if not raw.strip():
                return m.group(0)
            inner = normalize_latex_for_pandoc(raw, keep_number=keep_number)
            return f"$$\n{inner}\n$$"
        if m.group("disp_env") is not None:
            inner = normalize_latex_for_pandoc(m.group("disp_env"), keep_number=keep_number)
            return f"$$\n{inner}\n$$"
        if m.group("inl_paren") is not None:
            inner = normalize_latex_for_pandoc(m.group("inl_paren"), keep_number=keep_number)
            return f"${inner}$"
        raw_inline = m.group("inl_dollar")
        if raw_inline is not None:
            # Guard against currency prose like "$5 and ...$" with no math operators
            if _CURRENCY_PROSE_START_PAT.match(raw_inline) and not _MATH_OPERATOR_PAT.search(raw_inline):
                return m.group(0)
            inner = normalize_latex_for_pandoc(raw_inline, keep_number=keep_number)
            return f"${inner}$"
        return m.group(0)

    for idx in range(0, len(parts), 2):
        parts[idx] = _MIXED_MATH_PAT.sub(_replace_math, parts[idx])

    return "".join(parts)


def convert_to_word_latex(latex: str, keep_number: bool = False) -> Tuple[str, List[str]]:
    """
    Convert arbitrary LaTeX to Microsoft Word native Alt+= (LaTeX mode) safe subset.
    Returns (cleaned_latex, warnings).
    """
    warnings: List[str] = []
    s = _prepare_formula_body(latex, keep_number=keep_number)

    # Strip unsupported display directives
    s = re.sub(r"\\(displaystyle|textstyle|scriptstyle|scriptscriptstyle)(?![A-Za-z])", "", s)
    s = re.sub(r"\\limits(?![A-Za-z])", "", s)
    s = re.sub(r"\\nolimits(?![A-Za-z])", "", s)

    # Fraction variants
    s = re.sub(r"\\(dfrac|tfrac|cfrac)(?![A-Za-z])", r"\\frac", s)

    # Bold variants: Word LaTeX recognizes \mathbf well; \bm often fails
    if re.search(r"\\(bm|boldsymbol)(?![A-Za-z])", s):
        s = re.sub(r"\\(bm|boldsymbol)(?![A-Za-z])", r"\\mathbf", s)
        warnings.append("已将 \\bm / \\boldsymbol 转为 Word 兼容的 \\mathbf（希腊字母加粗如需斜体可在 Word 中选中后 Ctrl+B/Ctrl+I 微调）。")

    # Blackboard bold (\mathbb / \mathbbm / \mathds) -> Unicode symbols
    def _replace_bb(m: re.Match) -> str:
        ch = m.group(1).strip()
        return BLACKBOARD_BOLD_MAP.get(ch, m.group(0))
    s = re.sub(r"\\(?:mathbbm?|mathds)\{([A-Za-z0-9])\}", _replace_bb, s)

    # \operatorname{foo} -> \mathrm{foo}
    s = re.sub(r"\\operatorname\*?\{([^{}]*)\}", r"\\mathrm{\1}", s)
    s = re.sub(r"\\coloneqq(?![A-Za-z])", ":=", s)
    s = re.sub(r"\\eqqcolon(?![A-Za-z])", "=:", s)
    s = re.sub(r"\\triangleq(?![A-Za-z])", "≜", s)

    # Keep \text{...} intact when it contains spaces or non-ASCII (e.g. Chinese / "if "),
    # because \mathrm{...} strips spaces in Word's LaTeX mode.
    def _clean_text(m: re.Match) -> str:
        inner = m.group(1)
        if re.fullmatch(r"[A-Za-z0-9._\-]+", inner):
            return rf"\mathrm{{{inner}}}"
        return m.group(0)
    s = re.sub(r"\\text\{([^{}]*)\}", _clean_text, s)

    # Size delimiters Word LaTeX dislikes
    s = re.sub(r"\\(bigl|bigr|Bigl|Bigr|biggl|biggr|Biggl|Biggr|big|Big|bigg|Bigg)(?![A-Za-z])", "", s)

    # Environments Word LaTeX struggles with
    if re.search(r"\\begin\{(align\*?|aligned|gather\*?|gathered|eqnarray\*?|split)\}", s):
        s = re.sub(r"\\begin\{(align\*?|aligned|gather\*?|gathered|eqnarray\*?|split)\}", r"\\begin{matrix}", s)
        s = re.sub(r"\\end\{(align\*?|aligned|gather\*?|gathered|eqnarray\*?|split)\}", r"\\end{matrix}", s)
        warnings.append("Word 原生 LaTeX 模式不完全支持 align/aligned，已降级为 \\begin{matrix}；若需完美多行对齐，推荐切换为 docx 格式。")

    if r"\begin{cases}" in s:
        warnings.append("部分旧版 Word LaTeX 模式对 \\begin{cases} 支持不稳定；若回车未展开，请改用 docx 或 mathml 格式。")

    s = re.sub(r"[ \t]{2,}", " ", s).strip()
    return s, warnings


def convert_to_mathtype_tex(latex: str, keep_number: bool = False, inline: bool = False) -> Tuple[str, List[str]]:
    """
    Convert LaTeX to MathType Toggle TeX (Alt+\\) compatible syntax.
    Returns (wrapped_tex, warnings).
    """
    warnings: List[str] = []
    s = _prepare_formula_body(latex, keep_number=keep_number)

    s = re.sub(r"\\(dfrac|tfrac)(?![A-Za-z])", r"\\frac", s)
    s = re.sub(r"\\bm(?![A-Za-z])", r"\\mathbf", s)
    s = re.sub(r"\\(?:mathbbm|mathds)(?![A-Za-z])", r"\\mathbb", s)
    s = re.sub(r"\\coloneqq(?![A-Za-z])", ":=", s)
    s = re.sub(r"\\eqqcolon(?![A-Za-z])", "=:", s)
    s = re.sub(r"\\triangleq(?![A-Za-z])", r"\\stackrel{\\Delta}{=}", s)
    s = re.sub(r"\\operatorname\*?\{([^{}]*)\}", r"\\mathrm{\1}", s)
    s = re.sub(r"\\displaystyle(?![A-Za-z])", "", s)

    # MathType Toggle TeX prefers \mathrm over \text for simple ASCII identifiers,
    # but keep \text{...} intact when it contains spaces or non-ASCII (consistent with word-latex).
    def _text_to_rm(m: re.Match) -> str:
        inner = m.group(1)
        if re.search(r"[\u4e00-\u9fff]", inner):
            warnings.append("公式内含中文字符，MathType 的 Alt+\\ 转换对中文支持较弱，建议切回 docx 格式或在 MathType 内手动输入中文。")
            return m.group(0)
        if re.fullmatch(r"[A-Za-z0-9._\-]+", inner):
            return rf"\mathrm{{{inner}}}"
        return m.group(0)
    s = re.sub(r"\\text\{([^{}]*)\}", _text_to_rm, s)

    # Convert align/aligned -> aligned with warning
    if re.search(r"\\begin\{(align\*?|aligned|split)\}", s):
        s = re.sub(r"\\begin\{(align\*?|aligned|split)\}", r"\\begin{aligned}", s)
        s = re.sub(r"\\end\{(align\*?|aligned|split)\}", r"\\end{aligned}", s)
        warnings.append("MathType 7+ 支持 aligned；若低版本 MathType 报错，请改用 docx 格式。")

    s = s.strip()
    wrapped = f"${s}$" if inline else f"\\[\n{s}\n\\]"
    return wrapped, warnings


def latex_to_mathml(latex: str, pandoc_bin: Optional[str], keep_number: bool = False) -> str:
    """Convert LaTeX to Word-pasteable MathML (xmlns='http://www.w3.org/1998/Math/MathML')."""
    cleaned = normalize_latex_for_pandoc(latex, keep_number=keep_number)

    # Try Pandoc first (most complete LaTeX coverage)
    if pandoc_bin:
        md_input = f"$$\n{cleaned}\n$$\n"
        proc = subprocess.run(
            [pandoc_bin, "--from=markdown+tex_math_dollars", "--to=html5", "--mathml"],
            input=md_input,
            text=True,
            encoding="utf-8",
            capture_output=True,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"Pandoc mathml conversion failed: {proc.stderr.strip()}")
        m = re.search(r"(<math\b.*?</math>)", proc.stdout, flags=re.DOTALL)
        if not m:
            raise RuntimeError(f"Pandoc produced no <math> element. Output:\n{proc.stdout}")
        mathml = m.group(1)
        # Remove <annotation> (Pandoc embeds raw TeX annotation which sometimes confuses older Word versions)
        mathml = re.sub(r"<annotation\b.*?</annotation>", "", mathml, flags=re.DOTALL)
        # Unwrap <semantics> if only single child remains
        mathml = re.sub(r"<semantics>\s*(.*?)\s*</semantics>", r"\1", mathml, flags=re.DOTALL)
        if 'xmlns="http://www.w3.org/1998/Math/MathML"' not in mathml:
            mathml = mathml.replace("<math", '<math xmlns="http://www.w3.org/1998/Math/MathML"', 1)
        return mathml.strip()

    # Fallback: latex2mathml Python package if installed
    try:
        import latex2mathml.converter  # type: ignore

        return latex2mathml.converter.convert(cleaned)
    except ImportError as exc:
        raise RuntimeError(
            "未检测到 pandoc（也未安装 Python 包 latex2mathml），无法生成 MathML。\n"
            "Windows 一键安装 Pandoc：winget install JohnMacFarlane.Pandoc\n"
            "macOS 一键安装 Pandoc：brew install pandoc"
        ) from exc


# ---------------------------------------------------------------------------
# OOXML Namespace-Preserving Helpers & Style Patcher
# ---------------------------------------------------------------------------

def _extract_xmlns_map(xml_bytes: bytes) -> Dict[str, str]:
    """Extract xmlns:prefix='uri' declarations from the root element opening tag."""
    text = xml_bytes[:16384].decode("utf-8", errors="ignore")
    m = re.search(r"<[A-Za-z0-9_:\-]+\b[^>]*>", text, flags=re.DOTALL)
    open_tag = m.group(0) if m else text[:4096]
    return dict(re.findall(r'xmlns:([A-Za-z0-9_\-]+)=["\']([^"\']+)["\']', open_tag))


def _parse_ooxml(xml_bytes: bytes) -> Tuple[ET.Element, Dict[str, str]]:
    ns_map = _extract_xmlns_map(xml_bytes)
    for prefix, uri in ns_map.items():
        ET.register_namespace(prefix, uri)
    # Ensure core Word/Math prefixes are always registered
    ET.register_namespace("w", W_NS)
    ET.register_namespace("m", M_NS)
    root = ET.fromstring(xml_bytes)
    return root, ns_map


def _serialize_ooxml(root: ET.Element, original_ns_map: Dict[str, str]) -> bytes:
    """Serialize XML while preserving all original root xmlns declarations."""
    for prefix, uri in original_ns_map.items():
        ET.register_namespace(prefix, uri)
    ET.register_namespace("w", W_NS)
    ET.register_namespace("m", M_NS)
    raw = ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8")
    # ElementTree drops unused xmlns declarations; re-inject any missing ones on root tag
    # so Word never complains about missing namespace prefixes in attributes/mc:Ignorable.
    m = re.search(r"<([A-Za-z0-9_:\-]+)([^>]*)>", raw)
    if m and not m.group(0).startswith("<?"):
        tag_open = m.group(0)
        missing = []
        for prefix, uri in original_ns_map.items():
            decl = f'xmlns:{prefix}="'
            if decl not in tag_open:
                missing.append(f'xmlns:{prefix}="{uri}"')
        if missing:
            patched_open = tag_open[:-1] + " " + " ".join(missing) + ">"
            raw = raw[: m.start()] + patched_open + raw[m.end() :]
    return raw.encode("utf-8")


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _m(tag: str) -> str:
    return f"{{{M_NS}}}{tag}"


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _insert_in_schema_order(parent: ET.Element, child: ET.Element, order: Sequence[str]) -> None:
    """Insert child into parent respecting OOXML XSD element order."""
    order_idx = {name: i for i, name in enumerate(order)}
    target_rank = order_idx.get(_local_name(child.tag), len(order))
    for i, existing in enumerate(list(parent)):
        existing_rank = order_idx.get(_local_name(existing.tag), len(order))
        if existing_rank > target_rank:
            parent.insert(i, child)
            return
    parent.append(child)


def _set_rfonts(rpr: ET.Element, font_name: str, east_asia: str) -> None:
    rfonts = rpr.find(_w("rFonts"))
    if rfonts is None:
        rfonts = ET.Element(_w("rFonts"))
        _insert_in_schema_order(rpr, rfonts, _W_RPR_ORDER)
    # Strip theme font overrides so Word honors Times New Roman instead of Calibri/Aptos
    for theme_attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        rfonts.attrib.pop(_w(theme_attr), None)
    rfonts.set(_w("ascii"), font_name)
    rfonts.set(_w("hAnsi"), font_name)
    rfonts.set(_w("cs"), font_name)
    rfonts.set(_w("eastAsia"), east_asia)


def _set_size(rpr: ET.Element, half_points: int) -> None:
    val = str(half_points)
    for tag in ("sz", "szCs"):
        el = rpr.find(_w(tag))
        if el is None:
            el = ET.Element(_w(tag))
            _insert_in_schema_order(rpr, el, _W_RPR_ORDER)
        el.set(_w("val"), val)


def _build_wrpr(
    font_name: str,
    east_asia: str,
    half_points: int,
    bold: bool = False,
    italic: bool = False,
    set_fonts: bool = True,
) -> ET.Element:
    """Build a schema-ordered <w:rPr> element (rFonts -> b -> bCs -> i -> iCs -> sz -> szCs)."""
    rpr = ET.Element(_w("rPr"))
    if set_fonts:
        rfonts = ET.SubElement(rpr, _w("rFonts"))
        rfonts.set(_w("ascii"), font_name)
        rfonts.set(_w("hAnsi"), font_name)
        rfonts.set(_w("cs"), font_name)
        rfonts.set(_w("eastAsia"), east_asia)
    if bold:
        ET.SubElement(rpr, _w("b"))
        ET.SubElement(rpr, _w("bCs"))
    if italic:
        ET.SubElement(rpr, _w("i"))
        ET.SubElement(rpr, _w("iCs"))
    sz = ET.SubElement(rpr, _w("sz"))
    sz.set(_w("val"), str(half_points))
    szcs = ET.SubElement(rpr, _w("szCs"))
    szcs.set(_w("val"), str(half_points))
    return rpr


def _is_tnr_convertible_text(text: str) -> bool:
    """
    True if this OMML run text contains Latin letters, digits, Greek letters, or CJK
    that render cleanly in Times New Roman / 宋体 without losing stretchy math glyphs
    or binary operator spacing.
    """
    if not text or not text.strip():
        return False
    for ch in text:
        if (
            ("A" <= ch <= "Z")
            or ("a" <= ch <= "z")
            or ("0" <= ch <= "9")
            or (ch in LOWERCASE_GREEK)
            or (ch in UPPERCASE_GREEK)
            or ("\u4e00" <= ch <= "\u9fff")
        ):
            return True
    return False


def _should_italicize_default(text: str) -> bool:
    """In standard math typography, Latin & lowercase Greek variables default to italic; digits/CJK stay upright."""
    stripped = text.strip()
    if not stripped:
        return False
    # Pure digits / decimals / punctuation -> upright
    if re.fullmatch(r"[0-9.,]+", stripped):
        return False
    # Contains Latin letters or lowercase Greek -> italic
    for ch in stripped:
        if ("A" <= ch <= "Z") or ("a" <= ch <= "z") or (ch in LOWERCASE_GREEK):
            return True
    return False


def _patch_styles_xml(xml_bytes: bytes, font_name: str, east_asia: str, half_points: int) -> bytes:
    root, ns_map = _parse_ooxml(xml_bytes)

    # 1. Patch w:docDefaults -> w:rPrDefault -> w:rPr
    doc_defaults = root.find(_w("docDefaults"))
    if doc_defaults is None:
        doc_defaults = ET.Element(_w("docDefaults"))
        root.insert(0, doc_defaults)
    rpr_default = doc_defaults.find(_w("rPrDefault"))
    if rpr_default is None:
        rpr_default = ET.Element(_w("rPrDefault"))
        doc_defaults.insert(0, rpr_default)
    rpr = rpr_default.find(_w("rPr"))
    if rpr is None:
        rpr = ET.SubElement(rpr_default, _w("rPr"))
    _set_rfonts(rpr, font_name, east_asia)
    _set_size(rpr, half_points)

    # 2. Patch common paragraph styles used by Pandoc
    target_styles = {"Normal", "BodyText", "FirstParagraph", "Compact", "DefaultParagraphFont"}
    for style in root.findall(_w("style")):
        sid = style.get(_w("styleId"), "")
        if sid in target_styles:
            srpr = style.find(_w("rPr"))
            if srpr is None:
                srpr = ET.SubElement(style, _w("rPr"))
            _set_rfonts(srpr, font_name, east_asia)
            _set_size(srpr, half_points)

    return _serialize_ooxml(root, ns_map)


def _patch_document_xml(
    xml_bytes: bytes,
    font_name: str,
    east_asia: str,
    half_points: int,
    font_mode: str = "tnr-smart",
) -> bytes:
    """
    Patch word/document.xml so equations & paragraphs use Times New Roman + 小四 (12pt).

    font_mode:
      - 'tnr-smart'  (default): Variables/digits/text/Greek get <m:nor/> + Times New Roman + exact bold/italic + 12pt;
                                Math operators/delimiters/blackboard-bold keep native OMML math metrics + 12pt.
      - 'all-normal' : Force <m:nor/> + Times New Roman + 12pt on all non-script math runs.
      - 'cambria'    : Keep Word's native Cambria Math font, set size to 12pt (小四).
    """
    root, ns_map = _parse_ooxml(xml_bytes)

    # 1. Patch regular Word text runs (<w:r>) outside math
    for wr in root.iter(_w("r")):
        wrpr = wr.find(_w("rPr"))
        if wrpr is None:
            wrpr = ET.Element(_w("rPr"))
            wr.insert(0, wrpr)
        _set_rfonts(wrpr, font_name, east_asia)
        _set_size(wrpr, half_points)

    # 2. Patch paragraph mark properties (<w:pPr><w:rPr>) respecting schema order (before w:sectPr)
    for p in root.iter(_w("p")):
        ppr = p.find(_w("pPr"))
        if ppr is None:
            ppr = ET.Element(_w("pPr"))
            p.insert(0, ppr)
        prpr = ppr.find(_w("rPr"))
        if prpr is None:
            prpr = ET.Element(_w("rPr"))
            _insert_in_schema_order(ppr, prpr, _W_PPR_ORDER)
        _set_rfonts(prpr, font_name, east_asia)
        _set_size(prpr, half_points)

    # 3. Patch OMML math runs (<m:r>)
    for mr in root.iter(_m("r")):
        mt = mr.find(_m("t"))
        text = (mt.text or "") if mt is not None else ""
        mrpr = mr.find(_m("rPr"))

        has_scr = mrpr is not None and mrpr.find(_m("scr")) is not None
        has_nor = mrpr is not None and mrpr.find(_m("nor")) is not None
        sty_el = mrpr.find(_m("sty")) if mrpr is not None else None
        sty_val = sty_el.get(_m("val")) if sty_el is not None else None

        # Remove any pre-existing <w:rPr> inside <m:r> so we rebuild it cleanly
        old_wrpr = mr.find(_w("rPr"))
        if old_wrpr is not None:
            mr.remove(old_wrpr)

        apply_nor = False
        if font_mode == "tnr-smart":
            apply_nor = (not has_scr) and (has_nor or _is_tnr_convertible_text(text))
        elif font_mode == "all-normal":
            apply_nor = not has_scr
        elif font_mode == "cambria":
            apply_nor = False

        if apply_nor:
            # Determine bold/italic from OMML style semantics before switching run to <m:nor/>
            bold = False
            italic = False
            if sty_val == "b":
                bold = True
            elif sty_val == "bi":
                bold = True
                italic = True
            elif sty_val == "i":
                italic = True
            elif sty_val == "p" or has_nor:
                pass
            else:
                # No explicit m:sty -> default math italics for Latin / lowercase Greek variables
                italic = _should_italicize_default(text)

            # Ensure <m:rPr> has <m:nor/> + <m:sty m:val="p"/> in strict CT_RPR schema order
            if mrpr is None:
                mrpr = ET.Element(_m("rPr"))
                mr.insert(0, mrpr)
            if mrpr.find(_m("nor")) is None:
                _insert_in_schema_order(mrpr, ET.Element(_m("nor")), _M_RPR_ORDER)
            cur_sty = mrpr.find(_m("sty"))
            if cur_sty is None:
                cur_sty = ET.Element(_m("sty"))
                _insert_in_schema_order(mrpr, cur_sty, _M_RPR_ORDER)
            cur_sty.set(_m("val"), "p")

            new_wrpr = _build_wrpr(
                font_name=font_name,
                east_asia=east_asia,
                half_points=half_points,
                bold=bold,
                italic=italic,
                set_fonts=True,
            )
        else:
            # Keep native OMML math rendering (operators, delimiters, blackboard bold, or cambria mode)
            new_wrpr = _build_wrpr(
                font_name="Cambria Math",
                east_asia=east_asia,
                half_points=half_points,
                bold=False,
                italic=False,
                set_fonts=(font_mode == "cambria"),
            )

        # Insert <w:rPr> immediately after <m:rPr> (or at index 0 if no <m:rPr>)
        insert_idx = 1 if mr.find(_m("rPr")) is not None else 0
        mr.insert(insert_idx, new_wrpr)

    # Preserve leading/trailing whitespace on OMML text nodes (e.g. \text{其中 } x)
    for mt in root.iter(_m("t")):
        mt_text = mt.text or ""
        if mt_text and (mt_text[0].isspace() or mt_text[-1].isspace()):
            mt.set(f"{{{XML_NS}}}space", "preserve")

    # 4. Patch <m:ctrlPr> (controls stretchy delimiters, fraction bars, radicals, n-ary ops).
    # In tnr-smart / cambria modes, preserve Cambria Math font metrics and only unify size!
    for ctrl in root.iter(_m("ctrlPr")):
        crpr = ctrl.find(_w("rPr"))
        if crpr is None:
            crpr = ET.SubElement(ctrl, _w("rPr"))
        if font_mode == "all-normal":
            _set_rfonts(crpr, font_name, east_asia)
        elif font_mode == "cambria":
            _set_rfonts(crpr, "Cambria Math", east_asia)
        _set_size(crpr, half_points)

    return _serialize_ooxml(root, ns_map)


def patch_docx_file(
    docx_path: Path,
    font_name: str = "Times New Roman",
    east_asia: str = "宋体",
    half_points: int = 24,
    font_mode: str = "tnr-smart",
) -> None:
    """In-place patch styles.xml and document.xml inside a .docx archive."""
    tmp_path = docx_path.with_suffix(".docx.tmp")
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(
        tmp_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/styles.xml":
                data = _patch_styles_xml(data, font_name, east_asia, half_points)
            elif item.filename == "word/document.xml":
                data = _patch_document_xml(data, font_name, east_asia, half_points, font_mode)
            zout.writestr(item, data)
    os.replace(tmp_path, docx_path)


def _serialize_body_fragment(el: ET.Element) -> str:
    """Serialize a <w:p> or <w:tbl> node for minimal-invasive insertion into an existing document.xml."""
    ET.register_namespace("w", W_NS)
    ET.register_namespace("m", M_NS)
    raw = ET.tostring(el, encoding="unicode")
    # Strip redundant xmlns:w / xmlns:m declarations on the top element (already on target <w:document>)
    m = re.match(r"<([A-Za-z0-9_:\-]+)([^>]*)>", raw)
    if m:
        attrs = m.group(2)
        attrs = re.sub(r'\s+xmlns:(?:w|m)="[^"]+"', "", attrs)
        raw = f"<{m.group(1)}{attrs}>" + raw[m.end() :]
    return raw


_XML_TOKEN_PAT = re.compile(
    r"<!--.*?-->"
    r"|<!\[CDATA\[.*?\]\]>"
    r"|<\?.*?\?>"
    r"|</(?P<close>[A-Za-z_][\w.\-:]*)\s*>"
    r"|<(?P<open>[A-Za-z_][\w.\-:]*)(?:[^\"'>/]|\"[^\"]*\"|'[^']*'|/(?!>))*(?P<self>/?)>",
    flags=re.DOTALL,
)


def _find_body_insert_offset(doc_str: str) -> int:
    """
    Scan <w:body> depth cleanly to return the byte/char offset right before its final
    top-level <w:sectPr> (regardless of size), or before </w:body> if none exists.
    Ignores comments, CDATA, PIs, and nested <w:pPr><w:sectPr> elements.
    """
    in_body = False
    depth = 0
    last_top_sectpr_start: Optional[int] = None
    body_close_start: Optional[int] = None

    for m in _XML_TOKEN_PAT.finditer(doc_str):
        open_name = m.group("open")
        close_name = m.group("close")
        if not in_body:
            if open_name == "w:body" and not m.group("self"):
                in_body = True
                depth = 0
            continue
        if close_name:
            if depth == 0 and close_name == "w:body":
                body_close_start = m.start()
                break
            depth = max(0, depth - 1)
        elif open_name:
            is_self = bool(m.group("self"))
            if depth == 0:
                if open_name == "w:sectPr":
                    last_top_sectpr_start = m.start()
                else:
                    last_top_sectpr_start = None
            if not is_self:
                depth += 1

    if body_close_start is None:
        raise RuntimeError("Target docx has no </w:body>.")
    return last_top_sectpr_start if last_top_sectpr_start is not None else body_close_start


def append_docx_body(
    target_docx: Path,
    source_docx: Path,
    backup: bool = True,
) -> Optional[Path]:
    """
    Minimally-invasively append body elements (<w:p>, <w:tbl>) from source_docx into target_docx
    before the final <w:sectPr> (or </w:body>), without re-serializing target_docx's original XML.
    Creates a .bak backup by default before replacing target_docx.
    """
    with zipfile.ZipFile(source_docx, "r") as zsrc:
        src_root, _ = _parse_ooxml(zsrc.read("word/document.xml"))
    src_body = src_root.find(_w("body"))
    if src_body is None:
        raise RuntimeError("Source docx has no <w:body>.")
    new_nodes = [el for el in list(src_body) if el.tag != _w("sectPr")]
    if not new_nodes:
        return None
    fragment = "".join(_serialize_body_fragment(el) for el in new_nodes)

    backup_path: Optional[Path] = None
    if backup:
        backup_path = target_docx.with_name(target_docx.name + ".bak")
        shutil.copy2(target_docx, backup_path)

    tmp_path = target_docx.with_suffix(".docx.tmp")
    try:
        with zipfile.ZipFile(target_docx, "r") as zin, zipfile.ZipFile(
            tmp_path, "w", compression=zipfile.ZIP_DEFLATED
        ) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/document.xml":
                    doc_str = data.decode("utf-8")
                    # Ensure xmlns:m is declared specifically on the <w:document ...> opening tag
                    doc_open_m = re.search(r"<w:document\b[^>]*>", doc_str, flags=re.DOTALL)
                    if not doc_open_m:
                        raise RuntimeError("Target docx has no <w:document> opening tag.")
                    doc_open_tag = doc_open_m.group(0)
                    if not re.search(r'\bxmlns:m\s*=\s*["\']', doc_open_tag):
                        patched_open = doc_open_tag[:-1] + f' xmlns:m="{M_NS}">'
                        doc_str = doc_str[: doc_open_m.start()] + patched_open + doc_str[doc_open_m.end() :]
                    # Insert right before top-level trailing <w:sectPr or </w:body>
                    insert_at = _find_body_insert_offset(doc_str)
                    patched_str = doc_str[:insert_at] + fragment + doc_str[insert_at:]
                    patched_bytes = patched_str.encode("utf-8")
                    # Verify well-formed XML before writing
                    ET.fromstring(patched_bytes)
                    data = patched_bytes
                zout.writestr(item, data)
        os.replace(tmp_path, target_docx)
    except PermissionError as exc:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise RuntimeError(
            f"无法写入目标 Word 文件 {target_docx}：该文件可能正被 Microsoft Word 或 WPS 打开，请先关闭后再试。"
        ) from exc
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise
    return backup_path


_LEAK_PAT = re.compile(
    r"(\$\$|"
    r"\\(?:begin|end)\{|"
    r"\\(?:frac|dfrac|tfrac|sum|int|prod|lim|sqrt|partial|nabla|"
    r"alpha|beta|gamma|delta|theta|lambda|sigma|omega|epsilon|varepsilon|"
    r"mathbb|mathcal|mathbf|boldsymbol|bm|mathrm|operatorname|left|right)(?![A-Za-z]))"
)


def validate_docx(
    docx_path: Path,
    expected_half_points: int = 24,
    expected_font: str = "Times New Roman",
    expected_min_equations: int = 1,
    check_leaks: bool = True,
) -> Dict[str, object]:
    """Verify the generated .docx is structurally sound, has valid OMML, and no leaked raw LaTeX."""
    report: Dict[str, object] = {
        "valid": False,
        "path": str(docx_path),
        "equation_count": 0,
        "tnr_run_count": 0,
        "sized_run_count": 0,
        "leaked_latex": [],
        "errors": [],
    }
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            names = set(zf.namelist())
            if "word/document.xml" not in names or "word/styles.xml" not in names:
                report["errors"].append("Missing word/document.xml or word/styles.xml")
                return report
            doc_bytes = zf.read("word/document.xml")
            styles_bytes = zf.read("word/styles.xml")

        doc_text = doc_bytes.decode("utf-8")
        if "ns0:" in doc_text:
            report["errors"].append("Detected corrupted XML namespace prefix 'ns0:' in word/document.xml")

        doc_root = ET.fromstring(doc_bytes)
        ET.fromstring(styles_bytes)

        omaths = list(doc_root.iter(_m("oMath")))
        report["equation_count"] = len(omaths)
        if len(omaths) < expected_min_equations:
            report["errors"].append(
                f"Expected at least {expected_min_equations} <m:oMath> equation node(s), found {len(omaths)}"
            )

        tnr_runs = 0
        sized_runs = 0
        for om in omaths:
            for rpr in om.iter(_w("rPr")):
                rf = rpr.find(_w("rFonts"))
                if rf is not None and rf.get(_w("ascii")) == expected_font:
                    tnr_runs += 1
                sz = rpr.find(_w("sz"))
                if sz is not None and sz.get(_w("val")) == str(expected_half_points):
                    sized_runs += 1
        report["tnr_run_count"] = tnr_runs
        report["sized_run_count"] = sized_runs

        # Detect leaked raw LaTeX in plain text runs <w:t> (use (?![A-Za-z]) so \sum_{i=1} and \alpha_i are caught!)
        if check_leaks:
            leaks: List[str] = []
            for wt in doc_root.iter(_w("t")):
                txt = wt.text or ""
                if _LEAK_PAT.search(txt):
                    leaks.append(txt[:80])
            report["leaked_latex"] = leaks
            if leaks:
                report["errors"].append(f"Detected unparsed raw LaTeX leaked into text runs: {leaks[:3]}")

        report["valid"] = len(report["errors"]) == 0
    except Exception as exc:
        report["errors"].append(str(exc))
    return report


def build_docx(
    formulas: List[str],
    output_path: Path,
    pandoc_bin: Optional[str],
    font_name: str = "Times New Roman",
    east_asia: str = "宋体",
    half_points: int = 24,
    font_mode: str = "tnr-smart",
    keep_number: bool = False,
    mixed_markdown: Optional[str] = None,
    append_to: Optional[Path] = None,
    backup: bool = True,
) -> Dict[str, object]:
    """Generate a native Word .docx with styled OMML equations and validate it."""
    if not pandoc_bin:
        raise RuntimeError(
            "未找到 pandoc，无法生成原生 .docx 公式文件。\n"
            "请安装 Pandoc（仅需一步，免费开源）：\n"
            "  - Windows: winget install JohnMacFarlane.Pandoc\n"
            "  - macOS:   brew install pandoc\n"
            "或先临时切换 --format word-latex / --format mathtype（零依赖可用）。"
        )

    expected_new_eqs = 1
    if mixed_markdown is not None:
        md_content = _normalize_mixed_markdown(mixed_markdown, keep_number=keep_number)
    else:
        blocks = []
        for raw_f in formulas:
            cleaned = normalize_latex_for_pandoc(raw_f, keep_number=keep_number)
            if cleaned:
                blocks.append(f"$$\n{cleaned}\n$$")
        if not blocks:
            raise ValueError("No non-empty formulas provided.")
        expected_new_eqs = len(blocks)
        md_content = "\n\n".join(blocks) + "\n"

    expected_font = "Cambria Math" if font_mode == "cambria" else font_name
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmpdir:
        md_file = Path(tmpdir) / "input.md"
        gen_docx = Path(tmpdir) / "generated.docx"
        md_file.write_text(md_content, encoding="utf-8")

        cmd = [
            pandoc_bin,
            str(md_file),
            "--from=markdown+tex_math_dollars+tex_math_single_backslash",
            "--to=docx",
            "-o",
            str(gen_docx),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
        if proc.returncode != 0:
            raise RuntimeError(f"Pandoc docx generation failed:\n{proc.stderr.strip()}")

        patch_docx_file(
            gen_docx,
            font_name=font_name,
            east_asia=east_asia,
            half_points=half_points,
            font_mode=font_mode,
        )

        # Always validate newly generated equations first (catches leaks without false positives on existing thesis prose)
        gen_report = validate_docx(
            gen_docx,
            expected_half_points=half_points,
            expected_font=expected_font,
            expected_min_equations=expected_new_eqs,
            check_leaks=True,
        )

        if append_to is not None:
            if not append_to.is_file():
                raise FileNotFoundError(f"Target docx to append does not exist: {append_to}")
            if not gen_report["valid"]:
                gen_report["path"] = str(append_to)
                return gen_report
            backup_path = append_docx_body(append_to, gen_docx, backup=backup)
            # Validate structural XML integrity of appended target without falsely flagging existing prose
            final_report = validate_docx(
                append_to,
                expected_half_points=half_points,
                expected_font=expected_font,
                expected_min_equations=int(gen_report["equation_count"]),
                check_leaks=False,
            )
            final_report["appended_equations"] = gen_report["equation_count"]
            if backup_path:
                final_report["backup_path"] = str(backup_path)
            return final_report

        shutil.copy2(gen_docx, output_path)
        gen_report["path"] = str(output_path)
        return gen_report


def copy_to_clipboard(text: str) -> Tuple[bool, str]:
    """Copy UTF-8 text to system clipboard on Windows (PowerShell Set-Clipboard), macOS (pbcopy), or Linux."""
    sys_name = platform.system()
    try:
        if sys_name == "Windows":
            # Use PowerShell reading a UTF-8 temp file via env var to avoid clip.exe GBK mojibake & path quoting bugs
            with tempfile.NamedTemporaryFile("w", encoding="utf-8", suffix=".txt", delete=False) as tf:
                tf.write(text)
                tmp_name = tf.name
            try:
                env = os.environ.copy()
                env["EQ2WORD_CLIP_FILE"] = tmp_name
                ps_cmd = (
                    "$c = Get-Content -LiteralPath $env:EQ2WORD_CLIP_FILE -Raw -Encoding UTF8; "
                    "Set-Clipboard -Value $c"
                )
                proc = subprocess.run(
                    ["powershell", "-NoProfile", "-Command", ps_cmd],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    env=env,
                )
                if proc.returncode == 0:
                    return True, "已写入 Windows 剪贴板（UTF-8），切回 Word 直接 Ctrl+V 即可。"
                return False, f"PowerShell Set-Clipboard 失败: {proc.stderr.strip()}"
            finally:
                try:
                    os.unlink(tmp_name)
                except OSError:
                    pass
        elif sys_name == "Darwin":
            env = os.environ.copy()
            env["LANG"] = "en_US.UTF-8"
            proc = subprocess.run(["pbcopy"], input=text.encode("utf-8"), env=env)
            if proc.returncode == 0:
                return True, "已写入 macOS 剪贴板，切回 Word 直接 Cmd+V 即可。"
            return False, "pbcopy 执行失败。"
        else:
            last_err = ""
            for tool in (
                ["wl-copy"],
                ["xclip", "-selection", "clipboard"],
                ["xsel", "--clipboard", "--input"],
            ):
                if shutil.which(tool[0]):
                    try:
                        proc = subprocess.run(
                            tool,
                            input=text.encode("utf-8"),
                            stdout=subprocess.DEVNULL,
                            stderr=subprocess.DEVNULL,
                            timeout=5,
                        )
                        if proc.returncode == 0:
                            return True, f"已通过 {tool[0]} 写入剪贴板。"
                        last_err = f"{tool[0]} 退出码 {proc.returncode}"
                    except subprocess.TimeoutExpired:
                        last_err = f"{tool[0]} 写入剪贴板超时（5s）"
            if last_err:
                return False, f"Linux 剪贴板写入失败：{last_err}。"
            return False, "未找到 Linux 剪贴板工具（wl-copy / xclip / xsel）。"
    except Exception as exc:
        return False, f"写入剪贴板失败: {exc}"


def load_formulas_from_file(path: Path) -> List[str]:
    """Load formulas from a JSON array, JSON object list, or blank-line / line-separated text file."""
    raw = path.read_text(encoding="utf-8-sig").strip()
    if not raw:
        return []
    if path.suffix.lower() == ".json":
        data = json.loads(raw)
        if isinstance(data, list):
            out = []
            for item in data:
                if isinstance(item, str):
                    out.append(item)
                elif isinstance(item, dict) and "latex" in item:
                    out.append(str(item["latex"]))
            return out
        if isinstance(data, dict) and "formulas" in data:
            return [str(x["latex"] if isinstance(x, dict) else x) for x in data["formulas"]]
        raise ValueError("JSON file must be a list of strings/objects with 'latex', or {'formulas': [...]}.")
    # Otherwise split by double newline or --- separator
    if "\n---\n" in raw:
        return [chunk.strip() for chunk in raw.split("\n---\n") if chunk.strip()]
    return [chunk.strip() for chunk in re.split(r"\n\s*\n", raw) if chunk.strip()]


BUILTIN_JOURNAL_EQ_PRESETS = {
    "cn-thesis-default": {"font_en": "Times New Roman", "font_zh": "宋体", "font_size_pt": 12.0},
    "ieee-tro": {"font_en": "Times New Roman", "font_zh": "宋体", "font_size_pt": 10.0},
    "ieee-tac": {"font_en": "Times New Roman", "font_zh": "宋体", "font_size_pt": 10.0},
    "aiaa-jgcd": {"font_en": "Times New Roman", "font_zh": "宋体", "font_size_pt": 10.0},
    "hkxb-cn": {"font_en": "Times New Roman", "font_zh": "宋体", "font_size_pt": 10.5},
    "aas-cn": {"font_en": "Times New Roman", "font_zh": "宋体", "font_size_pt": 10.5},
}

BUILTIN_JOURNAL_EQ_ALIASES = {
    "jgcd": "aiaa-jgcd",
    "aiaa jgcd": "aiaa-jgcd",
    "tro": "ieee-tro",
    "t-ro": "ieee-tro",
    "ieee t-ro": "ieee-tro",
    "tac": "ieee-tac",
    "ieee tac": "ieee-tac",
    "hkxb": "hkxb-cn",
    "航空学报": "hkxb-cn",
    "aas": "aas-cn",
    "自动化学报": "aas-cn",
    "thesis": "cn-thesis-default",
    "cn-thesis": "cn-thesis-default",
    "学位论文": "cn-thesis-default",
    "中文硕博学位论文": "cn-thesis-default",
}


def find_journal_presets_repo() -> Optional[Path]:
    """Locate sibling, env-configured, or globally installed journal-presets repository."""
    candidates: List[Path] = []
    env_dir = os.environ.get("JOURNAL_PRESETS_DIR", "").strip()
    if env_dir:
        candidates.append(Path(env_dir).expanduser())
    home = Path.home()
    unres_file = Path(os.path.abspath(__file__))
    candidates.extend([
        unres_file.parent.parent.parent / "journal-presets",
        Path(__file__).resolve().parent.parent.parent / "journal-presets",
        REPO_ROOT / "journal-presets",
        home / ".agents" / "skills" / "journal-presets",
        home / ".mirasim" / "skills" / "journal-presets",
        home / ".claude" / "skills" / "journal-presets",
        home / ".gemini" / "config" / "skills" / "journal-presets",
        home / ".codex" / "skills" / "journal-presets",
        home / "journal-presets",
    ])
    seen = set()
    for cand in candidates:
        key = str(cand)
        if key in seen:
            continue
        seen.add(key)
        if (cand / "scripts" / "resolve_preset.py").is_file():
            return cand
    return None


def resolve_journal_equation_preset(query: str) -> dict:
    """Resolve equation typography preset from sibling/env journal-presets repo or built-in fallback."""
    repo = find_journal_presets_repo()
    if repo is not None:
        resolver = repo / "scripts" / "resolve_preset.py"
        mod_name = f"_eq2word_resolve_preset_{abs(hash(str(resolver.resolve())))}"
        spec = importlib.util.spec_from_file_location(mod_name, str(resolver))
        if spec is None or spec.loader is None:
            raise ImportError(f"Failed to load journal-presets resolver: {resolver}")
        resolve_preset = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(resolve_preset)
        preset = resolve_preset.find_preset(query)
        eq = preset.get("equation") or {}
        size_val = eq.get("font_size_pt")
        return {
            "id": preset.get("id") or query,
            "font_en": eq.get("font_en") or "Times New Roman",
            "font_zh": eq.get("font_zh") or "宋体",
            "font_size_pt": float(size_val) if size_val is not None else 12.0,
        }
    q = query.strip().lower()
    canonical = BUILTIN_JOURNAL_EQ_ALIASES.get(q, q)
    if canonical in BUILTIN_JOURNAL_EQ_PRESETS:
        return {"id": canonical, **BUILTIN_JOURNAL_EQ_PRESETS[canonical]}
    raise KeyError(f"Journal preset '{query}' not found (install/clone journal-presets alongside eq2word).")


def _run_cli(args: argparse.Namespace, parser: argparse.ArgumentParser) -> int:
    journal_preset = resolve_journal_equation_preset(args.journal) if args.journal else None
    if journal_preset:
        args.font = args.font or journal_preset["font_en"]
        args.east_asia_font = args.east_asia_font or journal_preset["font_zh"]
        args.size = args.size or f"{journal_preset['font_size_pt']:g}pt"
    else:
        args.font = args.font or "Times New Roman"
        args.east_asia_font = args.east_asia_font or "宋体"
        args.size = args.size or "小四"
    half_points = parse_size_half_points(args.size)
    pandoc_bin = find_pandoc()

    formulas: List[str] = []
    mixed_md: Optional[str] = None
    if args.mixed:
        if not args.file:
            parser.error("--mixed requires --file pointing to a Markdown file.")
        mixed_md = args.file.read_text(encoding="utf-8-sig")
    else:
        if args.latex:
            formulas.extend(args.latex)
        if args.file:
            formulas.extend(load_formulas_from_file(args.file))
        if not formulas and not sys.stdin.isatty():
            stdin_data = sys.stdin.read().lstrip("\ufeff").strip()
            if stdin_data:
                formulas.append(stdin_data)

    if not formulas and mixed_md is None:
        parser.error("Provide at least one formula via --latex, --file, or stdin.")

    if args.format == "docx":
        out_path = args.output or (args.append if args.append else Path("eq2word_output.docx"))
        report = build_docx(
            formulas=formulas,
            output_path=out_path,
            pandoc_bin=pandoc_bin,
            font_name=args.font,
            east_asia=args.east_asia_font,
            half_points=half_points,
            font_mode=args.font_mode,
            keep_number=args.keep_number,
            mixed_markdown=mixed_md,
            append_to=args.append,
            backup=not args.no_backup,
        )
        if journal_preset:
            report["journal_preset"] = journal_preset["id"]

        clip_msg = None
        if args.clipboard:
            if not report["valid"]:
                clip_msg = "校验未通过，已跳过写入剪贴板（避免覆盖现有剪贴板内容）。"
                report["clipboard"] = {"ok": False, "message": clip_msg}
            elif mixed_md is not None:
                clip_msg = "提示：--mixed 图文混排模式不支持直接写入 MathML 剪贴板，请直接打开生成的 .docx 文件复制。"
                report["clipboard"] = {"ok": False, "message": clip_msg}
            elif formulas:
                try:
                    mml = "\n".join(latex_to_mathml(f, pandoc_bin, keep_number=args.keep_number) for f in formulas)
                    ok, clip_msg = copy_to_clipboard(mml)
                    if len(formulas) > 1 and ok:
                        clip_msg += "（注意：Word 一次粘贴仅自动识别单条 MathML；批量公式建议直接打开 .docx 复制）"
                    report["clipboard"] = {"ok": ok, "message": clip_msg}
                except Exception as exc:
                    clip_msg = str(exc)
                    report["clipboard"] = {"ok": False, "message": clip_msg}

        if args.json:
            print(json.dumps(report, ensure_ascii=False, indent=2))
        else:
            status = "PASS" if report["valid"] else "FAIL"
            print(f"[{status}] Word 文档已生成：{report['path']}")
            print(f"  - 原生 OMML 公式数：{report['equation_count']}")
            if journal_preset:
                print(f"  - 期刊预设：{journal_preset['id']}")
            shown_font = "Cambria Math" if args.font_mode == "cambria" else args.font
            print(f"  - 字体字号：{shown_font} / {args.east_asia_font}，{args.size} ({half_points / 2:g}pt)，模式={args.font_mode}")
            print(f"  - 编号处理：{'保留原编号' if args.keep_number else '已自动去除公式编号'}")
            if report.get("backup_path"):
                print(f"  - 原文档备份：{report['backup_path']}")
            if clip_msg:
                print(f"  - 剪贴板：{clip_msg}")
            if report["errors"]:
                print(f"  - 校验告警：{'; '.join(report['errors'])}")
        return 0 if report["valid"] else 2

    # Text-based formats: mathml / word-latex / mathtype
    if args.mixed:
        parser.error("--mixed is only supported with --format docx.")

    outputs: List[str] = []
    all_warnings: List[str] = []
    for f in formulas:
        if args.format == "mathml":
            outputs.append(latex_to_mathml(f, pandoc_bin, keep_number=args.keep_number))
        elif args.format == "word-latex":
            res, warns = convert_to_word_latex(f, keep_number=args.keep_number)
            outputs.append(res)
            all_warnings.extend(warns)
        elif args.format == "mathtype":
            res, warns = convert_to_mathtype_tex(f, keep_number=args.keep_number, inline=args.inline)
            outputs.append(res)
            all_warnings.extend(warns)

    if args.format == "mathml" and len(outputs) > 1 and args.clipboard:
        all_warnings.append("Word 一次粘贴仅识别单个 <math> 节点；多条公式建议逐条复制或改用 --format docx。")

    combined = "\n\n".join(outputs)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(combined, encoding="utf-8")

    clip_res = None
    if args.clipboard:
        ok, msg = copy_to_clipboard(combined)
        clip_res = {"ok": ok, "message": msg}

    if args.json:
        payload: Dict[str, object] = {
            "format": args.format,
            "count": len(outputs),
            "outputs": outputs,
            "warnings": list(dict.fromkeys(all_warnings)),
            "output_file": str(args.output) if args.output else None,
            "clipboard": clip_res,
        }
        if journal_preset:
            payload["journal_preset"] = journal_preset["id"]
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(combined)
        if journal_preset:
            print(f"\n[期刊预设] {journal_preset['id']} ({args.font} / {args.east_asia_font}, {args.size})", file=sys.stderr)
        if all_warnings:
            print("\n--- 注意事项 ---", file=sys.stderr)
            for w in dict.fromkeys(all_warnings):
                print(f"- {w}", file=sys.stderr)
        if clip_res:
            print(f"\n[剪贴板] {clip_res['message']}", file=sys.stderr)
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="eq2word: Convert paper formulas (LaTeX) into Word-ready formats (Times New Roman, 小四 12pt, no numbers)."
    )
    parser.add_argument(
        "--format",
        choices=["docx", "mathml", "word-latex", "mathtype"],
        default="docx",
        help="Target output format (default: docx).",
    )
    parser.add_argument("--latex", action="append", help="Input LaTeX formula (repeatable for multiple formulas).")
    parser.add_argument("--file", type=Path, help="Input file (.json, .txt, or .md for --mixed).")
    parser.add_argument("--mixed", action="store_true", help="Treat --file as mixed text + inline/display math Markdown.")
    parser.add_argument("--output", "-o", type=Path, help="Output file path (default: ./eq2word_output.docx for docx).")
    parser.add_argument("--append", type=Path, help="Append generated OMML equations into an existing .docx file.")
    parser.add_argument("--no-backup", action="store_true", help="Skip creating .docx.bak backup when using --append.")
    parser.add_argument("--font", default=None, help="Latin/math font name (default: Times New Roman).")
    parser.add_argument("--east-asia-font", default=None, help="East Asian font name (default: 宋体).")
    parser.add_argument("--size", default=None, help="Font size: 小四/12pt/五号/10.5pt etc. (default: 小四).")
    parser.add_argument(
        "--journal",
        default=None,
        help="Optional target journal preset ID/alias from journal-presets (e.g. ieee-tro, aiaa-jgcd, hkxb-cn).",
    )
    parser.add_argument(
        "--font-mode",
        choices=["tnr-smart", "all-normal", "cambria"],
        default="tnr-smart",
        help="OMML font rendering strategy (default: tnr-smart).",
    )
    parser.add_argument("--keep-number", action="store_true", help="Keep equation numbers instead of stripping them.")
    parser.add_argument("--inline", action="store_true", help="For mathtype format: wrap with $...$ instead of \\[...\\].")
    parser.add_argument("--clipboard", action="store_true", help="Also copy text output (or MathML for docx) to system clipboard.")
    parser.add_argument("--json", action="store_true", help="Output structured JSON result.")

    args = parser.parse_args()
    try:
        return _run_cli(args, parser)
    except (KeyError, ValueError, FileNotFoundError) as exc:
        msg = exc.args[0] if isinstance(exc, KeyError) and exc.args else str(exc)
        if args.json:
            err_payload: Dict[str, object] = {"error": msg}
            if args.format == "docx":
                err_payload["valid"] = False
            print(json.dumps(err_payload, ensure_ascii=False, indent=2))
        else:
            print(f"[ERROR] {msg}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
