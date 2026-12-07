#!/usr/bin/env python3
"""
check_env.py — Quick Windows / macOS / Linux environment check for eq2word.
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

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_ROOT = SCRIPT_DIR.parent
sys.path.insert(0, str(SCRIPT_DIR))
from eq2word import find_pandoc  # noqa: E402


def _venv_python() -> Path:
    venv_dir = SKILL_ROOT / ".venv"
    if platform.system() == "Windows":
        return venv_dir / "Scripts" / "python.exe"
    return venv_dir / "bin" / "python"


def check_module(name: str) -> bool:
    return importlib.util.find_spec(name) is not None


def check_fitz_available() -> bool:
    """Check PyMuPDF in current interpreter or eq2word/.venv (ABI-safe subprocess probe)."""
    for mod in ("pymupdf", "fitz"):
        try:
            __import__(mod)
            return True
        except Exception:
            continue
    vp = _venv_python()
    if vp.is_file():
        try:
            proc = subprocess.run(
                [str(vp), "-c", "import importlib, importlib.util; importlib.import_module('pymupdf' if importlib.util.find_spec('pymupdf') else 'fitz')"],
                capture_output=True,
                timeout=10,
            )
            return proc.returncode == 0
        except Exception:
            return False
    return False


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

    has_fitz = check_fitz_available()
    has_pypdf = check_module("pypdf")
    has_pdfplumber = check_module("pdfplumber")
    has_pdftoppm = shutil.which("pdftoppm") is not None
    has_latex2mathml = check_module("latex2mathml")

    if os_name == "Windows":
        has_clip = shutil.which("powershell") is not None
    elif os_name == "Darwin":
        has_clip = shutil.which("pbcopy") is not None
    else:
        has_clip = any(shutil.which(t) is not None for t in ("wl-copy", "xclip", "xsel"))

    supported_formats = []
    if pandoc_bin:
        supported_formats.extend(["docx", "mathml"])
    elif has_latex2mathml:
        supported_formats.append("mathml")
    supported_formats.extend(["word-latex", "mathtype"])

    report = {
        "os": os_name,
        "python": platform.python_version(),
        "pandoc": {"available": bool(pandoc_bin), "path": pandoc_bin, "version": pandoc_ver},
        "latex2mathml_fallback": has_latex2mathml,
        "pdf_extract": {
            "pymupdf_fitz": has_fitz,
            "pypdf": has_pypdf,
            "pdfplumber": has_pdfplumber,
            "pdftoppm": has_pdftoppm,
            "auto_crop_ready": has_fitz,
        },
        "clipboard_ready": has_clip,
        "supported_formats_now": supported_formats,
        "install_hints": [],
    }

    if not pandoc_bin:
        if os_name == "Windows":
            pandoc_hint = " winget install JohnMacFarlane.Pandoc"
        elif os_name == "Darwin":
            pandoc_hint = " brew install pandoc"
        else:
            pandoc_hint = " sudo apt install pandoc（或 sudo dnf install pandoc）"
        report["install_hints"].append(
            "推荐安装 Pandoc（启用原生 .docx 与 MathML 输出）：" + pandoc_hint
        )
    if not has_fitz:
        report["install_hints"].append(
            "可选安装 PyMuPDF（启用 PDF 论文按公式编号自动高清裁图）：pip install pymupdf"
        )

    if "--json" in sys.argv:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"=== eq2word 环境体检 ({os_name} / Python {report['python']}) ===")
        print(f"  Pandoc (docx & MathML 引擎): {'OK - ' + str(pandoc_ver) if pandoc_bin else 'MISSING (当前可用 ' + ', '.join(supported_formats) + ')'}")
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
