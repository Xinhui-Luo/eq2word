#!/usr/bin/env python3
"""
extract_paper_eq.py — Locate and extract equations by equation number from a paper (.pdf / .tex / .md / .docx).

Workflow:
  - .tex : Losslessly extracts the exact LaTeX of numbered equations (and resolves \\newcommand macros).
  - .md  : Extracts display math blocks by explicit (N) / \\tag{N} or 1-based index.
  - .pdf : Locates the page(s) and right-aligned equation tag (N) / (2.1) and renders high-DPI cropped PNGs
           so a multimodal local agent can visually transcribe the formula with zero PDF-text garbling.
  - .docx: Lists/extracts native OMML paragraphs matching the requested equation numbers.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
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


def _attach_local_venv() -> None:
    """If eq2word/.venv exists (created by auto_setup.py), attach its site-packages automatically."""
    venv_dir = Path(__file__).resolve().parent.parent / ".venv"
    if not venv_dir.is_dir():
        return
    candidates = [
        venv_dir / "Lib" / "site-packages",  # Windows
        *sorted((venv_dir / "lib").glob("python*/site-packages")),  # macOS / Linux
    ]
    for sp in candidates:
        if sp.is_dir() and str(sp) not in sys.path:
            sys.path.insert(0, str(sp))


_attach_local_venv()


def parse_eq_spec(spec: str) -> List[str]:
    """
    Parse user equation number specification into normalized number strings.
    Examples:
      '3'          -> ['3']
      '(3), (5-7)' -> ['3', '5', '6', '7']
      'Eq. 2.1,2.2'-> ['2.1', '2.2']
      '1-3'        -> ['1', '2', '3']
    """
    cleaned = re.sub(r"(?i)\b(?:eq\.?|equation|formula|式|公式)\s*", "", spec)
    cleaned = cleaned.replace("，", ",").replace("、", ",").replace("（", "(").replace("）", ")")
    cleaned = cleaned.replace("—", "-").replace("–", "-").replace("~", "-").replace("至", "-")
    # Strip parentheses/brackets so ranges like "(2.1)-(2.3)" become "2.1-2.3"
    cleaned = re.sub(r"[\(\)\[\]]", "", cleaned)
    tokens = [t.strip() for t in re.split(r"[,;\s]+", cleaned) if t.strip()]
    result: List[str] = []
    for tok in tokens:
        m = re.fullmatch(r"(\d+)-(\d+)", tok)
        if m:
            start, end = int(m.group(1)), int(m.group(2))
            if start <= end and (end - start) <= 100:
                result.extend(str(i) for i in range(start, end + 1))
                continue
        m_sub = re.fullmatch(r"(\d+\.)(\d+)-(\1)?(\d+)", tok)
        if m_sub:
            prefix, a, b = m_sub.group(1), int(m_sub.group(2)), int(m_sub.group(4))
            if a <= b and (b - a) <= 100:
                result.extend(f"{prefix}{i}" for i in range(a, b + 1))
                continue
        result.append(tok)
    return list(dict.fromkeys(result))


# ---------------------------------------------------------------------------
# .tex Lossless Extractor
# ---------------------------------------------------------------------------

def _strip_tex_comments(src: str) -> str:
    return re.sub(r"(?<!\\)%[^\n]*", "", src)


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


def _extract_tex_macros(src: str) -> Dict[str, str]:
    """Extract zero-arg \\newcommand / \\renewcommand / \\def macros (with nested braces)."""
    macros: Dict[str, str] = {}
    for m in re.finditer(r"\\(?:re)?newcommand\*?\s*\{\\([A-Za-z]+)\}\s*(?=\S)", src):
        pos = m.end()
        # Skip macros with argument count like [1]
        if pos < len(src) and src[pos] == "[":
            continue
        braced = _read_braced(src, pos)
        if braced is not None:
            macros[m.group(1)] = braced[0]
    for m in re.finditer(r"\\def\\([A-Za-z]+)\s*(?=\{)", src):
        braced = _read_braced(src, m.end())
        if braced is not None:
            macros[m.group(1)] = braced[0]
    return macros


def _expand_simple_macros(latex: str, macros: Dict[str, str]) -> str:
    if not macros:
        return latex
    out = latex
    for name, body in macros.items():
        out = re.sub(rf"\\{name}\b", lambda _m, b=body: b, out)
    return out


def extract_from_tex(tex_path: Path, targets: Sequence[str], list_all: bool = False) -> Dict[str, object]:
    src = _strip_tex_comments(tex_path.read_text(encoding="utf-8", errors="ignore"))
    macros = _extract_tex_macros(src)

    # Match numbered environments (non-starred) plus any environment containing \tag{...}
    env_pat = re.compile(
        r"\\begin\{(equation|align|gather|multline|eqnarray|flalign|equation\*|align\*|gather\*)\}"
        r"(.*?)"
        r"\\end\{\1\}",
        flags=re.DOTALL,
    )

    counter = 0
    found_all: List[Dict[str, object]] = []
    for m in env_pat.finditer(src):
        env_name = m.group(1)
        body = m.group(2).strip()
        is_starred = env_name.endswith("*")

        # Multi-line environments (align / gather / eqnarray) can have multiple numbered rows
        if env_name in {"align", "gather", "eqnarray", "flalign"}:
            rows = re.split(r"\\\\(?:\s*\[[^\]]*\])?", body)
            for row in rows:
                row_s = row.strip()
                if not row_s:
                    continue
                tag_m = re.search(r"\\tag\*?\{([^{}]*)\}", row_s)
                if tag_m:
                    eq_num = tag_m.group(1).strip()
                elif re.search(r"\\(nonumber|notag)\b", row_s):
                    continue
                else:
                    counter += 1
                    eq_num = str(counter)
                label_m = re.search(r"\\label\{([^{}]*)\}", row_s)
                found_all.append({
                    "number": eq_num,
                    "env": env_name,
                    "label": label_m.group(1) if label_m else "",
                    "latex": _expand_simple_macros(row_s, macros),
                })
        else:
            tag_m = re.search(r"\\tag\*?\{([^{}]*)\}", body)
            if tag_m:
                eq_num = tag_m.group(1).strip()
            elif is_starred or re.search(r"\\(nonumber|notag)\b", body):
                continue
            else:
                counter += 1
                eq_num = str(counter)
            label_m = re.search(r"\\label\{([^{}]*)\}", body)
            found_all.append({
                "number": eq_num,
                "env": env_name,
                "label": label_m.group(1) if label_m else "",
                "latex": _expand_simple_macros(body, macros),
            })

    target_set = set(targets)
    matched = found_all if list_all or not target_set else [x for x in found_all if x["number"] in target_set]
    missing = [t for t in targets if not any(x["number"] == t for x in matched)]
    return {
        "source": str(tex_path),
        "source_type": "tex",
        "mode": "lossless-latex",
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
        tag_m = re.search(r"\\tag\*?\{([^{}]*)\}", s)
        eq_num = tag_m.group(1).strip() if tag_m else str(idx)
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


def extract_from_pdf(
    pdf_path: Path,
    targets: Sequence[str],
    outdir: Path,
    dpi: int = 300,
    pad_top: float = 85.0,
    pad_bottom: float = 85.0,
) -> Dict[str, object]:
    """
    Locate requested equation numbers in a PDF and crop high-DPI PNG images around them
    so the multimodal agent can read the exact equation visually (zero PDF text corruption).
    """
    outdir.mkdir(parents=True, exist_ok=True)

    # Strategy 1: PyMuPDF (fitz) — fastest, exact word bounding boxes, best crop accuracy
    try:
        import fitz  # type: ignore

        doc = fitz.open(str(pdf_path))
        matches: List[Dict[str, object]] = []
        found_nums = set()

        for page_idx in range(len(doc)):
            page = doc[page_idx]
            pw, ph = page.rect.width, page.rect.height
            words = page.get_text("words")  # (x0, y0, x1, y1, word, block, line, word_no)
            lines_by_key: Dict[Tuple[int, int], List[Tuple]] = {}
            for w in words:
                lines_by_key.setdefault((w[5], w[6]), []).append(w)

            for num in targets:
                pats = _tag_patterns(num)
                best_hit = None
                for w in words:
                    token = w[4].strip()
                    if any(p.match(token) for p in pats):
                        x0, y0, x1, y1 = w[0], w[1], w[2], w[3]
                        # Prefer right-margin tags (single-column right edge or left-column right edge in 2-col papers)
                        is_right_col_edge = x1 >= 0.72 * pw
                        is_left_col_edge = 0.38 * pw <= x1 <= 0.56 * pw
                        score = 2 if is_right_col_edge else (1 if is_left_col_edge else 0)
                        if best_hit is None or score > best_hit[0]:
                            best_hit = (score, x0, y0, x1, y1, token)

                if best_hit and best_hit[0] >= 1:
                    _, x0, y0, x1, y1, token = best_hit
                    # Crop full page width (safe for both 1-col and 2-col formulas spanning columns)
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
                        "tag_text": token,
                        "image_path": str(img_path),
                        "bbox": [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)],
                        "confidence": "high" if best_hit[0] == 2 else "medium-2col",
                    })
                    found_nums.add(num)

        doc.close()
        missing = [t for t in targets if t not in found_nums]
        return {
            "source": str(pdf_path),
            "source_type": "pdf",
            "engine": "pymupdf",
            "mode": "visual-crop",
            "matched": matches,
            "missing": missing,
            "next_step": "Use vision/read_file to inspect each image_path, transcribe to LaTeX, then run eq2word.py.",
        }
    except ImportError:
        pass

    # Strategy 2: pdfplumber / pypdf page locator + pdftoppm full-page render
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
# .docx OMML Inspector
# ---------------------------------------------------------------------------

def extract_from_docx(docx_path: Path, targets: Sequence[str], list_all: bool = False) -> Dict[str, object]:
    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))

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
        found.append({
            "number": eq_num,
            "index": idx,
            "preview_text": math_txt[:120],
            "surrounding_text": plain.strip()[:80],
        })

    target_set = set(targets)
    matched = found if list_all or not target_set else [
        x for x in found if x["number"] in target_set or str(x["index"]) in target_set
    ]
    missing = [t for t in targets if not any(x["number"] == t or str(x["index"]) == t for x in matched)]
    return {
        "source": str(docx_path),
        "source_type": "docx",
        "mode": "docx-inspect",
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
    parser.add_argument("--outdir", type=Path, default=Path("eq_crops"), help="Directory for cropped PDF equation PNGs.")
    parser.add_argument("--dpi", type=int, default=300, help="Crop DPI for PDF rendering (default: 300).")
    args = parser.parse_args()

    if not args.paper.is_file():
        print(json.dumps({"error": f"File not found: {args.paper}"}, ensure_ascii=False))
        return 1

    targets = parse_eq_spec(args.eq) if args.eq else []
    ext = args.paper.suffix.lower()

    if ext == ".tex":
        res = extract_from_tex(args.paper, targets, list_all=args.list)
    elif ext in {".md", ".markdown"}:
        res = extract_from_md(args.paper, targets, list_all=args.list)
    elif ext == ".pdf":
        if not targets:
            parser.error("PDF extraction requires --eq (e.g. --eq '3' or --eq '1, 4-6').")
        res = extract_from_pdf(args.paper, targets, outdir=args.outdir, dpi=args.dpi)
    elif ext == ".docx":
        res = extract_from_docx(args.paper, targets, list_all=args.list)
    else:
        print(json.dumps({"error": f"Unsupported file type: {ext}"}, ensure_ascii=False))
        return 1

    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
