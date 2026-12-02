#!/usr/bin/env python3
"""
check_env.py — Quick Windows / macOS environment check for eq2word.
"""

from __future__ import annotations

import importlib.util
import json
import platform
import shutil
import subprocess
import sys
from pathlib import Path

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

sys.path.insert(0, str(Path(__file__).resolve().parent))
from eq2word import find_pandoc  # noqa: E402


def _attach_local_venv() -> None:
    venv_dir = Path(__file__).resolve().parent.parent / ".venv"
    if not venv_dir.is_dir():
        return
    candidates = [
        venv_dir / "Lib" / "site-packages",
        *sorted((venv_dir / "lib").glob("python*/site-packages")),
    ]
    for sp in candidates:
        if sp.is_dir() and str(sp) not in sys.path:
            sys.path.insert(0, str(sp))


_attach_local_venv()


def check_module(name: str) -> bool:
    return importlib.util.find_spec(name) is not None


def main() -> int:
    os_name = platform.system()
    pandoc_bin = find_pandoc()
    pandoc_ver = None
    if pandoc_bin:
        try:
            out = subprocess.run([pandoc_bin, "--version"], capture_output=True, text=True, encoding="utf-8")
            pandoc_ver = out.stdout.splitlines()[0] if out.stdout else "installed"
        except Exception:
            pandoc_ver = "installed"

    has_fitz = check_module("fitz")
    has_pypdf = check_module("pypdf")
    has_pdfplumber = check_module("pdfplumber")
    has_pdftoppm = shutil.which("pdftoppm") is not None
    has_clip = (
        shutil.which("powershell") is not None
        if os_name == "Windows"
        else (shutil.which("pbcopy") is not None if os_name == "Darwin" else shutil.which("xclip") is not None)
    )

    report = {
        "os": os_name,
        "python": platform.python_version(),
        "pandoc": {"available": bool(pandoc_bin), "path": pandoc_bin, "version": pandoc_ver},
        "pdf_extract": {
            "pymupdf_fitz": has_fitz,
            "pypdf": has_pypdf,
            "pdfplumber": has_pdfplumber,
            "pdftoppm": has_pdftoppm,
            "auto_crop_ready": has_fitz,
        },
        "clipboard_ready": has_clip,
        "supported_formats_now": (
            ["docx", "mathml", "word-latex", "mathtype"]
            if pandoc_bin
            else ["word-latex", "mathtype"]
        ),
        "install_hints": [],
    }

    if not pandoc_bin:
        report["install_hints"].append(
            "推荐安装 Pandoc（启用原生 .docx 与 MathML 输出）："
            + (" winget install JohnMacFarlane.Pandoc" if os_name == "Windows" else " brew install pandoc")
        )
    if not has_fitz:
        report["install_hints"].append(
            "可选安装 PyMuPDF（启用 PDF 论文按公式编号自动高清裁图）：pip install pymupdf"
        )

    if "--json" in sys.argv:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"=== eq2word 环境体检 ({os_name} / Python {report['python']}) ===")
        print(f"  Pandoc (docx & MathML 引擎): {'OK - ' + str(pandoc_ver) if pandoc_bin else 'MISSING (当前仅可用 word-latex / mathtype)'}")
        print(f"  PDF 自动按编号裁图 (pymupdf): {'OK' if has_fitz else '未安装 (可选; 未安装时 Agent 仍可直接读 PDF 页)'}")
        print(f"  系统剪贴板写入: {'OK' if has_clip else '未检测到'}")
        print(f"  当前可用输出格式: {', '.join(report['supported_formats_now'])}")
        if report["install_hints"]:
            print("\n建议补齐：")
            for h in report["install_hints"]:
                print(f"  - {h}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
