#!/usr/bin/env python3
"""
extract_paper_eq.py — Locate and extract equations by equation number from a paper (.pdf / .tex / .md / .docx).

Workflow:
  - .tex : Losslessly extracts the exact LaTeX of numbered equations (supports nested cases/matrices inside align,
           \\numberwithin section/chapter numbering, subequations, \\DeclareMathOperator, and 0/N-arg \\newcommand macros).
  - .md  : Extracts display math blocks by explicit (N) / \\tag{N} or 1-based index.
  - .pdf : Locates the page(s) and margin equation tag (N) / (2.1) using line-level token merging (handles split "( 1 )"
           tokens and left-aligned leqno), deduplicates across pages, and renders high-DPI cropped PNGs.
  - .docx: Locates native OMML paragraphs matching requested equation numbers and converts them to LaTeX via Pandoc
           when available (with raw OMML text preview fallback).
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))


def _venv_python() -> Path:
    venv_dir = SKILL_ROOT / ".venv"
    if platform.system() == "Windows":
        return venv_dir / "Scripts" / "python.exe"
    return venv_dir / "bin" / "python"


def _can_import_pymupdf() -> bool:
    for mod_name in ("pymupdf", "fitz"):
        try:
            __import__(mod_name)
            return True
        except Exception:
            continue
    return False


def _maybe_reexec_in_venv() -> Optional[int]:
    """
    If PyMuPDF is not importable in the current interpreter (e.g. host Python minor version differs
    from eq2word/.venv), re-run this script using eq2word/.venv's own Python executable so C extensions match ABI.
    """
    if os.environ.get("EQ2WORD_IN_VENV") == "1":
        return None
    if _can_import_pymupdf():
        return None
    vp = _venv_python()
    if not vp.is_file():
        return None
    try:
        # Check sys.prefix instead of resolving vp/sys.executable symlinks!
        # On macOS/Linux, .venv/bin/python is a symlink to the same base binary as host python3.
        if Path(sys.prefix).resolve() == (SKILL_ROOT / ".venv").resolve():
            return None
    except OSError:
        pass
    env = os.environ.copy()
    env["EQ2WORD_IN_VENV"] = "1"
    try:
        proc = subprocess.run([str(vp), str(Path(__file__).resolve()), *sys.argv[1:]], env=env)
        return proc.returncode
    except OSError:
        return None


def parse_eq_spec(spec: str) -> List[str]:
    """
    Parse user equation number specification into normalized number strings.
    Examples:
      '3'                    -> ['3']
      '(3), 5-7'             -> ['3', '5', '6', '7']
      '(2-3)'                -> ['2-3']
      '(2-1)-(2-3)'          -> ['2-1', '2-2', '2-3']
      '2-3'                  -> ['2', '3']
      '公式 (3) 和 (6)-(8)'   -> ['3', '6', '7', '8']
      'Eq. 2.1,2.2'          -> ['2.1', '2.2']
      '1-3'                  -> ['1', '2', '3']
    """
    cleaned = re.sub(r"(?i)(?:\b(?:eqs?|equations?|formulas?|and)\b\.?|公式|第|式)", " ", spec)
    cleaned = re.sub(r"[，、和与及]", ",", cleaned)
    cleaned = cleaned.replace("（", "(").replace("）", ")")
    # Protect chapter-hyphen equation numbers wrapped in parens/brackets like (2-3) or [A-1]
    # before converting range separators and stripping parentheses.
    cleaned = re.sub(
        r"[\(\[]\s*([A-Za-z0-9]+)-(\d+[A-Za-z]?)\s*[\)\]]",
        lambda m: f"{m.group(1)}\x00{m.group(2)}",
        cleaned,
    )
    cleaned = cleaned.replace("—", "-").replace("–", "-").replace("~", "-").replace("至", "-").replace("到", "-")
    # Strip remaining parentheses/brackets so ranges like "(2.1)-(2.3)" become "2.1-2.3"
    cleaned = re.sub(r"[\(\)\[\]]", "", cleaned)
    # Collapse spaces around range hyphens: "6 - 8" -> "6-8"
    cleaned = re.sub(r"\s*-\s*", "-", cleaned)
    tokens = [t.strip() for t in re.split(r"[,;\s]+", cleaned) if t.strip()]
    result: List[str] = []
    for tok in tokens:
        m = re.fullmatch(r"(\d+)-(\d+)", tok)
        if m:
            start, end = int(m.group(1)), int(m.group(2))
            if start <= end and (end - start) <= 100:
                result.extend(str(i) for i in range(start, end + 1))
                continue
        m_sub = re.fullmatch(r"([A-Za-z0-9]+[.\x00])(\d+)-(\1)?(\d+)", tok)
        if m_sub:
            prefix = m_sub.group(1).replace("\x00", "-")
            a, b = int(m_sub.group(2)), int(m_sub.group(4))
            if a <= b and (b - a) <= 100:
                result.extend(f"{prefix}{i}" for i in range(a, b + 1))
                continue
        result.append(tok.replace("\x00", "-"))
    return list(dict.fromkeys(result))


# ---------------------------------------------------------------------------
# .tex Lossless Extractor
# ---------------------------------------------------------------------------

def _strip_tex_comments(src: str) -> str:
    # Strip '%' to end-of-line only when preceded by an even number of backslashes
    # (so '\%' is kept as literal percent, while '\\%' keeps '\\' and strips the comment).
    return re.sub(r"(?<!\\)((?:\\\\)*)%[^\n]*", r"\1", src)


def _read_braced(src: str, start: int) -> Optional[Tuple[str, int]]:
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


def _extract_tag_text(s: str) -> Optional[str]:
    """Extract content of \\tag{...} or \\tag*{...} supporting nested braces."""
    m = re.search(r"\\tag\*?(?![A-Za-z])\s*", s)
    if not m:
        return None
    braced = _read_braced(s, m.end())
    if braced is not None:
        return braced[0].strip()
    return None


def _extract_tex_macros(src: str) -> Tuple[Dict[str, str], Dict[str, Tuple[int, str]]]:
    """
    Extract zero-arg macros, N-arg \\newcommand macros (1..4 args), and \\DeclareMathOperator definitions.
    Returns (zero_arg_macros, parameterized_macros).
    """
    zero_arg: Dict[str, str] = {}
    param_macros: Dict[str, Tuple[int, str]] = {}

    # \newcommand / \renewcommand / \providecommand
    for m in re.finditer(r"\\(?:re|provide)?newcommand\*?\s*\{\\([A-Za-z]+)\}\s*", src):
        name = m.group(1)
        pos = m.end()
        argc = 0
        if pos < len(src) and src[pos] == "[":
            arg_m = re.match(r"\[(\d+)\]\s*", src[pos:])
            if not arg_m:
                continue
            argc = int(arg_m.group(1))
            pos += arg_m.end()
            # Skip macros with optional default argument [1][default]
            if pos < len(src) and src[pos] == "[":
                continue
        braced = _read_braced(src, pos)
        if braced is None:
            continue
        if argc == 0:
            zero_arg[name] = braced[0]
        elif 1 <= argc <= 4:
            param_macros[name] = (argc, braced[0])

    # \def\foo{...}
    for m in re.finditer(r"\\def\\([A-Za-z]+)\s*(?=\{)", src):
        braced = _read_braced(src, m.end())
        if braced is not None:
            zero_arg[m.group(1)] = braced[0]

    # \DeclareMathOperator{\argmin}{arg\,min} / \DeclareMathOperator*{\argmax}{arg\,max}
    for m in re.finditer(r"\\DeclareMathOperator(\*?)\s*\{\\([A-Za-z]+)\}\s*", src):
        star = m.group(1)
        name = m.group(2)
        braced = _read_braced(src, m.end())
        if braced is not None:
            zero_arg[name] = rf"\operatorname{star}{{{braced[0]}}}"

    return zero_arg, param_macros


def _expand_param_macro(text: str, name: str, argc: int, body: str) -> str:
    """Expand occurrences of a parameterized macro \\name{a1}...{an}."""
    pat = re.compile(rf"\\{name}(?![A-Za-z])")
    out: List[str] = []
    pos = 0
    while True:
        m = pat.search(text, pos)
        if not m:
            out.append(text[pos:])
            break
        cur = m.end()
        args: List[str] = []
        ok = True
        for _ in range(argc):
            while cur < len(text) and text[cur].isspace():
                cur += 1
            braced = _read_braced(text, cur)
            if braced is not None:
                args.append(braced[0])
                cur = braced[1]
            elif cur < len(text) and text[cur] != "\\":
                # Single-token argument like \norm x
                args.append(text[cur])
                cur += 1
            else:
                ok = False
                break
        if not ok:
            out.append(text[pos : m.end()])
            pos = m.end()
            continue
        out.append(text[pos : m.start()])
        expanded = body
        for idx, arg_val in enumerate(args, start=1):
            expanded = expanded.replace(f"#{idx}", arg_val)
        out.append(expanded)
        pos = cur
    return "".join(out)


def _expand_macros(
    latex: str,
    zero_arg: Dict[str, str],
    param_macros: Dict[str, Tuple[int, str]],
    max_passes: int = 4,
) -> str:
    if not zero_arg and not param_macros:
        return latex
    out = latex
    for _ in range(max_passes):
        prev = out
        for name, (argc, body) in param_macros.items():
            out = _expand_param_macro(out, name, argc, body)
        for name, body in zero_arg.items():
            # Use (?![A-Za-z]) instead of \b so \RR_i and \vx_1 expand properly!
            out = re.sub(rf"\\{name}(?![A-Za-z])", lambda _m, b=body: b, out)
        if out == prev:
            break
    return out


def _split_top_level_rows(body: str) -> List[str]:
    """
    Split a multi-line align/gather/eqnarray body on top-level `\\\\` (with optional `[...]`),
    WITHOUT splitting inside nested environments like `cases`, `pmatrix`, `bmatrix`, `aligned`, `array`, `split`.
    """
    rows: List[str] = []
    depth = 0
    start = 0
    i = 0
    n = len(body)
    begin_pat = re.compile(r"\\begin\{[A-Za-z*]+\}")
    end_pat = re.compile(r"\\end\{[A-Za-z*]+\}")
    row_break_pat = re.compile(r"\\\\\*?(?:\s*\[[^\]]*\])?")

    while i < n:
        if body[i] == "\\":
            mb = begin_pat.match(body, i)
            if mb:
                depth += 1
                i = mb.end()
                continue
            me = end_pat.match(body, i)
            if me:
                depth = max(0, depth - 1)
                i = me.end()
                continue
            if depth == 0:
                mr = row_break_pat.match(body, i)
                if mr:
                    rows.append(body[start:i])
                    start = mr.end()
                    i = mr.end()
                    continue
        i += 1
    rows.append(body[start:])
    return rows


def extract_from_tex(tex_path: Path, targets: Sequence[str], list_all: bool = False) -> Dict[str, object]:
    src = _strip_tex_comments(tex_path.read_text(encoding="utf-8", errors="ignore"))
    zero_arg, param_macros = _extract_tex_macros(src)

    # Detect section/chapter-scoped equation numbering
    num_within: Optional[str] = None
    nw_m = re.search(r"\\numberwithin\{equation\}\{(section|chapter)\}", src)
    if nw_m:
        num_within = nw_m.group(1)
    elif re.search(r"\\documentclass(?:\[[^\]]*\])?\{(?:book|report|ctexbook|ctexrep)\}", src) and r"\chapter" in src:
        num_within = "chapter"

    # Combined token scanner so \chapter, \section, \begin{subequations}, \end{subequations}, and math envs
    # are processed strictly in document order
    token_pat = re.compile(
        r"(?P<chapter>\\chapter\*?\s*(?:\[[^\]]*\]\s*)?\{)"
        r"|(?P<section>\\section\*?\s*(?:\[[^\]]*\]\s*)?\{)"
        r"|(?P<sub_begin>\\begin\{subequations\})"
        r"|(?P<sub_end>\\end\{subequations\})"
        r"|(?P<env>\\begin\{(?P<env_name>equation|align|gather|multline|eqnarray|flalign|alignat|equation\*|align\*|gather\*|multline\*|eqnarray\*|flalign\*|alignat\*)\}"
        r"(?P<env_body>.*?)"
        r"\\end\{(?P=env_name)\})",
        flags=re.DOTALL,
    )

    chapter_no = 0
    section_no = 0
    counter = 0
    in_subeq = False
    subeq_parent_str = ""
    subeq_letter_idx = 0

    def _next_eq_number() -> str:
        nonlocal counter, subeq_letter_idx
        if in_subeq:
            subeq_letter_idx += 1
            suffix = chr(ord("a") + (subeq_letter_idx - 1) % 26)
            return f"{subeq_parent_str}{suffix}"
        counter += 1
        if num_within == "section" and section_no > 0:
            return f"{section_no}.{counter}"
        if num_within == "chapter" and chapter_no > 0:
            return f"{chapter_no}.{counter}"
        return str(counter)

    found_all: List[Dict[str, object]] = []
    for m in token_pat.finditer(src):
        if m.group("chapter"):
            if not m.group("chapter").startswith(r"\chapter*"):
                chapter_no += 1
                section_no = 0
                if num_within == "chapter":
                    counter = 0
            continue
        if m.group("section"):
            if not m.group("section").startswith(r"\section*"):
                section_no += 1
                if num_within == "section":
                    counter = 0
            continue
        if m.group("sub_begin"):
            counter += 1
            if num_within == "section" and section_no > 0:
                subeq_parent_str = f"{section_no}.{counter}"
            elif num_within == "chapter" and chapter_no > 0:
                subeq_parent_str = f"{chapter_no}.{counter}"
            else:
                subeq_parent_str = str(counter)
            in_subeq = True
            subeq_letter_idx = 0
            continue
        if m.group("sub_end"):
            in_subeq = False
            continue

        env_name = m.group("env_name")
        raw_body = m.group("env_body")
        if env_name in {"alignat", "alignat*"}:
            # Consume optional/required column-count argument {N} only on alignat / alignat*
            raw_body = re.sub(r"^\s*\{\s*\d+\s*\}", "", raw_body, count=1)
        body = raw_body.strip()
        is_starred = env_name.endswith("*")

        if env_name in {"align", "gather", "eqnarray", "flalign", "alignat"}:
            rows = _split_top_level_rows(body)
            pending_rows: List[str] = []
            inner_env = "gathered" if env_name == "gather" else "aligned"
            for row in rows:
                row_s = row.strip()
                if not row_s:
                    continue
                tag_txt = _extract_tag_text(row_s)
                if tag_txt is not None:
                    eq_num = tag_txt
                elif re.search(r"\\(nonumber|notag)(?![A-Za-z])", row_s):
                    cleaned_row = re.sub(r"\\(?:nonumber|notag)(?![A-Za-z])", "", row_s).strip()
                    if cleaned_row:
                        pending_rows.append(cleaned_row)
                    continue
                else:
                    eq_num = _next_eq_number()
                if pending_rows:
                    combined = " \\\\\n".join(pending_rows + [row_s])
                    full_tex = f"\\begin{{{inner_env}}}\n{combined}\n\\end{{{inner_env}}}"
                    pending_rows = []
                else:
                    full_tex = row_s
                label_m = re.search(r"\\label\{([^{}]*)\}", row_s) or re.search(r"\\label\{([^{}]*)\}", full_tex)
                found_all.append({
                    "number": eq_num,
                    "env": env_name,
                    "label": label_m.group(1) if label_m else "",
                    "latex": _expand_macros(full_tex, zero_arg, param_macros),
                })
        else:
            tag_txt = _extract_tag_text(body)
            if tag_txt is not None:
                eq_num = tag_txt
            elif is_starred or re.search(r"\\(nonumber|notag)(?![A-Za-z])", body):
                continue
            else:
                eq_num = _next_eq_number()
            label_m = re.search(r"\\label\{([^{}]*)\}", body)
            found_all.append({
                "number": eq_num,
                "env": env_name,
                "label": label_m.group(1) if label_m else "",
                "latex": _expand_macros(body, zero_arg, param_macros),
            })

    target_set = set(targets)
    matched = found_all if list_all or not target_set else [x for x in found_all if x["number"] in target_set]
    missing = [t for t in targets if not any(x["number"] == t for x in matched)]
    return {
        "source": str(tex_path),
        "source_type": "tex",
        "mode": "lossless-latex",
        "numbering_scheme": num_within or "global",
        "total_numbered_equations": len(found_all),
        "matched": matched,
        "missing": missing,
    }


# ---------------------------------------------------------------------------
# .md Extractor
# ---------------------------------------------------------------------------

def extract_from_md(md_path: Path, targets: Sequence[str], list_all: bool = False) -> Dict[str, object]:
    text = md_path.read_text(encoding="utf-8", errors="ignore")
    blocks = re.findall(r"\$\$(.*?)\$\$", text, flags=re.DOTALL)
    all_eqs: List[Dict[str, object]] = []
    for idx, blk in enumerate(blocks, start=1):
        s = blk.strip()
        tag_txt = _extract_tag_text(s)
        eq_num = tag_txt if tag_txt is not None else str(idx)
        all_eqs.append({"number": eq_num, "index": idx, "latex": s})

    target_set = set(targets)
    matched = all_eqs if list_all or not target_set else [
        x for x in all_eqs if x["number"] in target_set or str(x["index"]) in target_set
    ]
    missing = [t for t in targets if not any(x["number"] == t or str(x["index"]) == t for x in matched)]
    return {
        "source": str(md_path),
        "source_type": "md",
        "mode": "lossless-latex",
        "total_numbered_equations": len(all_eqs),
        "matched": matched,
        "missing": missing,
    }


# ---------------------------------------------------------------------------
# .pdf Visual Locator & High-DPI Cropper
# ---------------------------------------------------------------------------

def _tag_patterns(num: str) -> List[re.Pattern]:
    esc = re.escape(num)
    return [
        re.compile(rf"^\(\s*{esc}\s*\)$"),
        re.compile(rf"^（\s*{esc}\s*）$"),
        re.compile(rf"^\[\s*{esc}\s*\]$"),
        re.compile(rf"(?:^|\s)\(\s*{esc}\s*\)$"),
    ]


def _find_line_tag_candidates(
    words: List[Tuple],
    pw: float,
    pats: List[re.Pattern],
) -> List[Tuple[int, float, float, float, float, str, str]]:
    """
    Search page words at both single-token and line-edge merged-token levels so split tags like
    '(' '2.1' ')' are recognized and true right-margin / 2-col-edge / left-margin (leqno) tags
    score higher than inline citations like 'in Eq. (1) we show'.

    Returns list of (score, x0, y0, x1, y1, token_text, confidence_label).
    """
    lines_by_key: Dict[Tuple[int, int], List[Tuple]] = {}
    for w in words:
        lines_by_key.setdefault((w[5], w[6]), []).append(w)

    hits: List[Tuple[int, float, float, float, float, str, str]] = []

    for line_words in lines_by_key.values():
        line_words.sort(key=lambda item: item[0])
        n = len(line_words)

        # 1. Check rightmost 1..4 tokens on this line (covers "(1)" and split "(" "1" ")")
        for k in range(1, min(4, n) + 1):
            span = line_words[n - k : n]
            joined = "".join(w[4].strip() for w in span)
            if any(p.match(joined) for p in pats):
                x0 = min(w[0] for w in span)
                y0 = min(w[1] for w in span)
                x1 = max(w[2] for w in span)
                y1 = max(w[3] for w in span)
                if x1 >= 0.72 * pw:
                    hits.append((3, x0, y0, x1, y1, joined, "high-right-margin"))
                elif 0.38 * pw <= x1 <= 0.56 * pw:
                    hits.append((2, x0, y0, x1, y1, joined, "medium-2col-left"))
                break

        # 2. Check leftmost 1..4 tokens for leqno (left-aligned equation numbers in AMS/math journals)
        for k in range(1, min(4, n) + 1):
            span = line_words[:k]
            joined = "".join(w[4].strip() for w in span)
            if any(p.match(joined) for p in pats):
                x0 = min(w[0] for w in span)
                y0 = min(w[1] for w in span)
                x1 = max(w[2] for w in span)
                y1 = max(w[3] for w in span)
                if x0 <= 0.18 * pw:
                    hits.append((2, x0, y0, x1, y1, joined, "medium-left-leqno"))
                break

        # 3. Fallback: single token near column right edge even if PyMuPDF merged two columns into one line
        for w in line_words:
            tok = w[4].strip()
            if any(p.match(tok) for p in pats):
                x0, y0, x1, y1 = w[0], w[1], w[2], w[3]
                if x1 >= 0.72 * pw:
                    hits.append((2, x0, y0, x1, y1, tok, "medium-right-token"))
                elif 0.38 * pw <= x1 <= 0.56 * pw:
                    hits.append((1, x0, y0, x1, y1, tok, "low-2col-token"))

    return hits


def extract_from_pdf(
    pdf_path: Path,
    targets: Sequence[str],
    outdir: Path,
    dpi: int = 300,
    pad_top: float = 90.0,
    pad_bottom: float = 90.0,
) -> Dict[str, object]:
    """
    Locate requested equation numbers in a PDF and crop high-DPI PNG images around them
    so the multimodal agent can read the exact equation visually (zero PDF text corruption).
    """
    outdir.mkdir(parents=True, exist_ok=True)

    # Strategy 1: PyMuPDF — fastest, exact word/line bounding boxes, best crop accuracy
    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore

        doc = fitz.open(str(pdf_path))
        # Collect best candidate per page for each target, then deduplicate across pages by highest confidence
        candidates_by_num: Dict[str, List[Tuple[int, int, float, float, float, float, str, str]]] = {
            t: [] for t in targets
        }

        for page_idx in range(len(doc)):
            page = doc[page_idx]
            pw = page.rect.width
            words = page.get_text("words")  # (x0, y0, x1, y1, word, block, line, word_no)
            for num in targets:
                pats = _tag_patterns(num)
                page_hits = _find_line_tag_candidates(words, pw, pats)
                if page_hits:
                    best = max(page_hits, key=lambda h: (h[0], h[3]))
                    score, x0, y0, x1, y1, tok, conf = best
                    candidates_by_num[num].append((score, page_idx, x0, y0, x1, y1, tok, conf))

        matches: List[Dict[str, object]] = []
        found_nums = set()

        for num in targets:
            cands = candidates_by_num[num]
            if not cands:
                continue
            max_score = max(c[0] for c in cands)
            top_cands = [c for c in cands if c[0] == max_score][:2]
            for score, page_idx, x0, y0, x1, y1, tok, conf in top_cands:
                page = doc[page_idx]
                pw, ph = page.rect.width, page.rect.height
                clip = fitz.Rect(
                    0,
                    max(0.0, y0 - pad_top),
                    pw,
                    min(ph, y1 + pad_bottom),
                )
                pix = page.get_pixmap(clip=clip, dpi=dpi)
                safe_num = re.sub(r"[^A-Za-z0-9._\-]", "_", num)
                img_path = outdir / f"eq_{safe_num}_p{page_idx + 1}.png"
                pix.save(str(img_path))
                matches.append({
                    "number": num,
                    "page": page_idx + 1,
                    "tag_text": tok,
                    "image_path": str(img_path),
                    "bbox": [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)],
                    "confidence": conf,
                })
                found_nums.add(num)

        doc.close()
        missing = [t for t in targets if t not in found_nums]
        return {
            "source": str(pdf_path),
            "source_type": "pdf",
            "engine": "pymupdf",
            "mode": "visual-crop",
            "pad_top": pad_top,
            "pad_bottom": pad_bottom,
            "matched": matches,
            "missing": missing,
            "next_step": "Use vision/read_file to inspect each image_path, transcribe to LaTeX, then run eq2word.py. If an equation is clipped vertically, re-run with larger --pad-top / --pad-bottom.",
        }
    except ImportError:
        pass

    # Strategy 2: pypdf / pdfplumber page locator + pdftoppm full-page render
    page_hits: Dict[str, List[int]] = {t: [] for t in targets}
    engine_used = None

    try:
        import pypdf  # type: ignore

        reader = pypdf.PdfReader(str(pdf_path))
        engine_used = "pypdf"
        for idx, page in enumerate(reader.pages, start=1):
            txt = page.extract_text() or ""
            for t in targets:
                if re.search(rf"[\(（\[]\s*{re.escape(t)}\s*[\)）\]]", txt):
                    page_hits[t].append(idx)
    except ImportError:
        try:
            import pdfplumber  # type: ignore

            engine_used = "pdfplumber"
            with pdfplumber.open(str(pdf_path)) as pdf:
                for idx, page in enumerate(pdf.pages, start=1):
                    txt = page.extract_text() or ""
                    for t in targets:
                        if re.search(rf"[\(（\[]\s*{re.escape(t)}\s*[\)）\]]", txt):
                            page_hits[t].append(idx)
        except ImportError:
            pass

    if engine_used:
        pdftoppm = shutil.which("pdftoppm")
        matches = []
        missing = []
        for t in targets:
            pages = page_hits[t]
            if not pages:
                missing.append(t)
                continue
            for pno in pages[:2]:
                img_path = None
                if pdftoppm:
                    prefix = outdir / f"eq_{re.sub(r'[^A-Za-z0-9._-]', '_', t)}_p{pno}"
                    subprocess.run(
                        [pdftoppm, "-png", "-r", str(dpi), "-f", str(pno), "-l", str(pno), str(pdf_path), str(prefix)],
                        capture_output=True,
                    )
                    rendered = sorted(outdir.glob(f"{prefix.name}-*.png"))
                    if rendered:
                        img_path = str(rendered[0])
                matches.append({
                    "number": t,
                    "page": pno,
                    "image_path": img_path,
                    "note": "Full-page render" if img_path else "Page located; inspect PDF page directly with read_file",
                })
        return {
            "source": str(pdf_path),
            "source_type": "pdf",
            "engine": engine_used,
            "mode": "page-locate",
            "matched": matches,
            "missing": missing,
        }

    # Strategy 3: Zero-dependency graceful fallback
    return {
        "source": str(pdf_path),
        "source_type": "pdf",
        "engine": "none",
        "mode": "agent-direct-read",
        "matched": [],
        "missing": list(targets),
        "hint": (
            "未安装 Python PDF 库（pymupdf）。本地 Agent 可直接用 read_file 读取 PDF 对应页定位公式，"
            "或运行 `pip install pymupdf` 启用自动高分辨率按编号精准裁图。"
        ),
    }


# ---------------------------------------------------------------------------
# .docx OMML Extractor (Pandoc -> LaTeX when available, OMML XML preview fallback)
# ---------------------------------------------------------------------------

def _docx_to_pandoc_math_blocks(docx_path: Path) -> Optional[List[str]]:
    """Use Pandoc to convert a .docx into markdown+tex_math_dollars and return all math expressions in order."""
    try:
        from eq2word import find_pandoc

        pandoc_bin = find_pandoc()
    except Exception:
        pandoc_bin = shutil.which("pandoc")
    if not pandoc_bin:
        return None
    proc = subprocess.run(
        [pandoc_bin, str(docx_path), "--from=docx", "--to=markdown+tex_math_dollars", "--wrap=none"],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    if proc.returncode != 0:
        return None
    # Extract display ($$...$$) and inline ($...$) math in document order
    blocks: List[str] = []
    for m in re.finditer(r"\$\$(.*?)\$\$|(?<!\\)\$(?!\$)([^\n$]+?)(?<!\\)\$", proc.stdout, flags=re.DOTALL):
        expr = (m.group(1) if m.group(1) is not None else m.group(2)).strip()
        if expr:
            blocks.append(expr)
    return blocks


def extract_from_docx(docx_path: Path, targets: Sequence[str], list_all: bool = False) -> Dict[str, object]:
    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))

    pandoc_math = _docx_to_pandoc_math_blocks(docx_path)
    math_cursor = 0

    found = []
    idx = 0
    for p in root.iter(f"{{{W_NS}}}p"):
        omaths = list(p.iter(f"{{{M_NS}}}oMath"))
        if not omaths:
            continue
        idx += 1
        plain = "".join(t.text or "" for t in p.iter(f"{{{W_NS}}}t"))
        math_txt = "".join(t.text or "" for t in p.iter(f"{{{M_NS}}}t"))
        num_m = re.search(r"[\(（\[]\s*([A-Za-z]?\d+(?:[.\-]\d+)*[a-zA-Z]?)\s*[\)）\]]", plain)
        eq_num = num_m.group(1) if num_m else str(idx)

        latex_list: List[str] = []
        if pandoc_math is not None:
            for _ in omaths:
                if math_cursor < len(pandoc_math):
                    latex_list.append(pandoc_math[math_cursor])
                    math_cursor += 1

        entry: Dict[str, object] = {
            "number": eq_num,
            "index": idx,
            "preview_text": math_txt[:120],
            "surrounding_text": plain.strip()[:80],
        }
        if latex_list:
            entry["latex"] = " ; ".join(latex_list) if len(latex_list) > 1 else latex_list[0]
        found.append(entry)

    target_set = set(targets)
    matched = found if list_all or not target_set else [
        x for x in found if x["number"] in target_set or str(x["index"]) in target_set
    ]
    missing = [t for t in targets if not any(x["number"] == t or str(x["index"]) == t for x in matched)]
    return {
        "source": str(docx_path),
        "source_type": "docx",
        "mode": "docx-pandoc-latex" if pandoc_math is not None else "docx-inspect",
        "total_equations": len(found),
        "matched": matched,
        "missing": missing,
    }


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Locate and extract numbered equations from a paper (.pdf / .tex / .md / .docx)."
    )
    parser.add_argument("paper", type=Path, help="Path to the paper file.")
    parser.add_argument("--eq", default="", help="Equation numbers, e.g. '3', '1, 4-6', '(2.1), (2.2)'.")
    parser.add_argument("--list", action="store_true", help="List all numbered equations (supported for .tex/.md/.docx).")
    parser.add_argument(
        "--outdir",
        type=Path,
        default=Path(tempfile.gettempdir()) / "eq2word_crops",
        help="Directory for cropped PDF equation PNGs (default: system temp dir).",
    )
    parser.add_argument("--dpi", type=int, default=300, help="Crop DPI for PDF rendering (default: 300).")
    parser.add_argument("--pad-top", type=float, default=90.0, help="Top crop padding in PDF points (default: 90).")
    parser.add_argument("--pad-bottom", type=float, default=90.0, help="Bottom crop padding in PDF points (default: 90).")
    args = parser.parse_args()

    if not args.paper.is_file():
        print(json.dumps({"error": f"File not found: {args.paper}"}, ensure_ascii=False))
        return 1

    ext = args.paper.suffix.lower()
    if ext == ".pdf":
        reexec_rc = _maybe_reexec_in_venv()
        if reexec_rc is not None:
            return reexec_rc

    targets = parse_eq_spec(args.eq) if args.eq else []

    if ext == ".tex":
        res = extract_from_tex(args.paper, targets, list_all=args.list)
    elif ext in {".md", ".markdown"}:
        res = extract_from_md(args.paper, targets, list_all=args.list)
    elif ext == ".pdf":
        if not targets:
            parser.error("PDF extraction requires --eq (e.g. --eq '3' or --eq '1, 4-6').")
        res = extract_from_pdf(
            args.paper,
            targets,
            outdir=args.outdir,
            dpi=args.dpi,
            pad_top=args.pad_top,
            pad_bottom=args.pad_bottom,
        )
    elif ext == ".docx":
        res = extract_from_docx(args.paper, targets, list_all=args.list)
    else:
        print(json.dumps({"error": f"Unsupported file type: {ext}"}, ensure_ascii=False))
        return 1

    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
