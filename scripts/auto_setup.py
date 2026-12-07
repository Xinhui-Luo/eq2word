#!/usr/bin/env python3
"""
auto_setup.py — One-click idiot-proof installer for eq2word (Windows & macOS).

What it does automatically:
  1. Ensures Pandoc is available (checks PATH -> winget/brew -> portable download into eq2word/.bin/).
  2. Installs PyMuPDF (fitz) into an isolated eq2word/.venv using Tsinghua PyPI mirror (optional, for PDF equation cropping).
  3. Auto-registers the eq2word skill into detected local AI Agents on this machine
     (Antigravity ~/.gemini/config/skills, Claude Code ~/.claude/skills, Codex ~/.codex/skills, ~/.agents/skills),
     using admin-free NTFS Junctions (mklink /J) on Windows and symlinks on macOS/Linux.
     Pass --deps-only (or --no-register) to skip modifying other agents' skill directories.
  4. Runs check_env.py and tests/test_eq2word.py to verify everything works end-to-end.
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import shutil
import stat
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
from pathlib import Path
from typing import List, Optional, Tuple

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
BIN_DIR = ROOT / ".bin"
VENV_DIR = ROOT / ".venv"

sys.path.insert(0, str(SCRIPTS_DIR))
from eq2word import find_pandoc  # noqa: E402

TSINGHUA_PYPI = "https://pypi.tuna.tsinghua.edu.cn/simple"


def banner(title: str) -> None:
    print(f"\n{'=' * 56}\n  {title}\n{'=' * 56}")


def run_cmd(cmd: List[str], check: bool = False) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="ignore", check=check)


def _download_file(url: str, dest: Path, timeout: int = 60) -> None:
    """Stream-download a URL to dest with explicit timeout (avoids hanging urlretrieve)."""
    req = urllib.request.Request(url, headers={"User-Agent": "eq2word-setup"})
    with urllib.request.urlopen(req, timeout=timeout) as resp, open(dest, "wb") as out:
        shutil.copyfileobj(resp, out, length=1024 * 128)


# ---------------------------------------------------------------------------
# Step 1: Pandoc (native .docx & MathML engine)
# ---------------------------------------------------------------------------

def _download_portable_pandoc(os_name: str) -> Optional[Path]:
    """Download latest official portable Pandoc zip from GitHub Releases into eq2word/.bin/."""
    arch = platform.machine().lower()
    if os_name == "Windows":
        # Pandoc releases windows-x86_64.zip (runs natively on x64 and via emulation on Windows ARM64)
        suffix_candidates = ["-windows-x86_64.zip"]
        target_name = "pandoc.exe"
    elif os_name == "Darwin":
        if "arm" in arch or "aarch64" in arch:
            suffix_candidates = ["-arm64-macOS.zip", "-x86_64-macOS.zip"]
        else:
            suffix_candidates = ["-x86_64-macOS.zip"]
        target_name = "pandoc"
    else:
        return None

    api_url = "https://api.github.com/repos/jgm/pandoc/releases/latest"
    req = urllib.request.Request(api_url, headers={"User-Agent": "eq2word-setup"})
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            meta = json.loads(resp.read().decode("utf-8"))
        zip_url = None
        for suffix in suffix_candidates:
            for asset in meta.get("assets", []):
                if asset.get("name", "").endswith(suffix):
                    zip_url = asset.get("browser_download_url")
                    break
            if zip_url:
                break
        if not zip_url:
            return None

        print("  正在下载官方便携版 Pandoc（免管理员权限，解压即用，超时 60s）...")
        BIN_DIR.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory() as td:
            zpath = Path(td) / "pandoc.zip"
            _download_file(zip_url, zpath, timeout=60)
            with zipfile.ZipFile(zpath, "r") as zf:
                for member in zf.namelist():
                    if member.endswith(f"/{target_name}") or member == target_name:
                        target = BIN_DIR / target_name
                        with zf.open(member) as src, open(target, "wb") as dst:
                            shutil.copyfileobj(src, dst)
                        if os_name != "Windows":
                            target.chmod(target.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
                        # Smoke-test extracted binary
                        chk = run_cmd([str(target), "--version"])
                        if chk.returncode == 0:
                            return target
                        target.unlink(missing_ok=True)
                        return None
    except Exception as exc:
        print(f"  [提示] 便携版下载未成功（可能网络受限或超时）：{exc}")
    return None


def ensure_pandoc(dry_run: bool = False) -> bool:
    banner("1/4 检查 Pandoc（Word 原生 .docx 公式引擎）")
    existing = find_pandoc()
    if existing:
        print(f"  [OK] 已就绪：{existing}")
        return True

    os_name = platform.system()
    if dry_run:
        print(f"  [DRY-RUN] 未找到 Pandoc，将在 {os_name} 上自动安装。")
        return False

    if os_name == "Windows":
        if shutil.which("winget"):
            print("  未检测到 Pandoc，正在通过 winget 自动安装...")
            proc = run_cmd([
                "winget", "install", "--id", "JohnMacFarlane.Pandoc", "-e",
                "--accept-source-agreements", "--accept-package-agreements", "--silent",
            ])
            if proc.returncode == 0 and find_pandoc():
                print(f"  [OK] winget 安装 Pandoc 成功：{find_pandoc()}")
                return True
            print("  [提示] winget 未能直接完成，尝试下载绿色便携版到 eq2word/.bin/ ...")
        portable = _download_portable_pandoc("Windows")
        if portable and portable.is_file():
            print(f"  [OK] 绿色便携版 Pandoc 已就绪：{portable}")
            return True
        print("  [警告] Pandoc 自动安装失败（可能无外网）。仍可使用 word-latex / mathtype 模式，或稍后手动安装 Pandoc。")
        return False

    if os_name == "Darwin":
        if shutil.which("brew"):
            print("  未检测到 Pandoc，正在通过 Homebrew 自动安装...")
            proc = run_cmd(["brew", "install", "pandoc"])
            if proc.returncode == 0 and find_pandoc():
                print(f"  [OK] Homebrew 安装 Pandoc 成功：{find_pandoc()}")
                return True
        print("  [提示] 未检测到 Homebrew 或安装未完成，尝试下载 macOS 便携版到 eq2word/.bin/ ...")
        portable = _download_portable_pandoc("Darwin")
        if portable and portable.is_file():
            print(f"  [OK] macOS 便携版 Pandoc 已就绪：{portable}")
            return True
        print("  [警告] Pandoc 自动安装失败，可运行 `brew install pandoc` 或前往 pandoc.org 安装。")
        return False

    print("  [提示] 请通过系统包管理器安装 pandoc（如 apt/dnf install pandoc）。")
    return False


# ---------------------------------------------------------------------------
# Step 2: PyMuPDF (optional, enables PDF auto-crop by equation number)
# ---------------------------------------------------------------------------

def _venv_python() -> Path:
    if platform.system() == "Windows":
        return VENV_DIR / "Scripts" / "python.exe"
    return VENV_DIR / "bin" / "python"


def _has_fitz_anywhere() -> bool:
    for mod in ("pymupdf", "fitz"):
        try:
            __import__(mod)
            return True
        except ImportError:
            continue
    vp = _venv_python()
    if vp.is_file():
        proc = run_cmd([str(vp), "-c", "import importlib, importlib.util; importlib.import_module('pymupdf' if importlib.util.find_spec('pymupdf') else 'fitz')"])
        return proc.returncode == 0
    return False


def ensure_pymupdf(skip_pdf: bool = False, dry_run: bool = False) -> bool:
    banner("2/4 检查 PDF 按编号自动裁图插件（PyMuPDF）")
    if skip_pdf:
        print("  [跳过] 已按参数跳过 PyMuPDF 安装。")
        return False
    if _has_fitz_anywhere():
        print("  [OK] PyMuPDF (fitz) 已就绪。")
        return True
    if dry_run:
        print(f"  [DRY-RUN] 将在 {VENV_DIR} 中通过清华镜像安装 pymupdf。")
        return False

    try:
        if not _venv_python().is_file():
            print(f"  正在创建独立轻量环境 {VENV_DIR.name}/（不污染系统 Python）...")
            proc = run_cmd([sys.executable, "-m", "venv", str(VENV_DIR)])
            if proc.returncode != 0:
                print(f"  [警告] 创建 venv 失败：{proc.stderr.strip()}")
                return False

        vp = _venv_python()
        print("  正在通过国内清华镜像安装 pymupdf（通常只需 10-20 秒）...")
        proc = run_cmd([str(vp), "-m", "pip", "install", "-i", TSINGHUA_PYPI, "--quiet", "pymupdf"])
        if proc.returncode != 0:
            # Fallback to default PyPI if mirror fails
            proc = run_cmd([str(vp), "-m", "pip", "install", "--quiet", "pymupdf"])
        if proc.returncode == 0 and _has_fitz_anywhere():
            print("  [OK] PyMuPDF 安装成功！已开启 PDF 按公式编号自动高清裁图。")
            return True
        print(f"  [提示] PyMuPDF 安装未成功（不影响截图/文本/LaTeX 转换）：{proc.stderr.strip()[:200]}")
        return False
    except Exception as exc:
        print(f"  [提示] PyMuPDF 安装跳过：{exc}")
        return False


# ---------------------------------------------------------------------------
# Step 3: Auto-register Skill into detected local AI Agents
# ---------------------------------------------------------------------------

def _detect_agent_skill_dirs() -> List[Tuple[str, Path]]:
    home = Path.home()
    candidates = [
        ("Antigravity", home / ".gemini" / "config", home / ".gemini" / "config" / "skills"),
        ("Claude Code", home / ".claude", home / ".claude" / "skills"),
        ("Codex CLI", home / ".codex", home / ".codex" / "skills"),
        ("Universal Agents (~/.agents)", home / ".agents", home / ".agents" / "skills"),
    ]
    found: List[Tuple[str, Path]] = []
    for label, marker_dir, skills_dir in candidates:
        if marker_dir.exists() or skills_dir.exists():
            found.append((label, skills_dir))
    # If none detected yet, still create ~/.agents/skills as default universal location
    if not found:
        found.append(("Universal Agents (~/.agents)", home / ".agents" / "skills"))
    return found


def _is_link_or_junction(path: Path) -> bool:
    if path.is_symlink():
        return True
    if hasattr(path, "is_junction") and path.is_junction():
        return True
    if platform.system() == "Windows" and os.path.lexists(str(path)):
        probe = run_cmd(["cmd", "/c", "fsutil", "reparsepoint", "query", str(path)])
        return probe.returncode == 0
    return False


def _link_or_copy_skill(target: Path, dry_run: bool = False) -> Tuple[bool, str]:
    if target.exists() and target.resolve() == ROOT.resolve():
        return True, "已链接（无需重复操作）"
    if dry_run:
        if not _is_link_or_junction(target) and os.path.lexists(str(target)):
            return True, "[DRY-RUN] 目标目录已存在实体文件夹（将保留不覆盖）"
        return True, f"[DRY-RUN] 将链接至 {target}"

    target.parent.mkdir(parents=True, exist_ok=True)
    # Remove existing symlink or NTFS junction (including broken junctions where exists() is False!)
    if _is_link_or_junction(target):
        if platform.system() == "Windows":
            run_cmd(["cmd", "/c", "rmdir", str(target)])
            if os.path.lexists(str(target)):
                try:
                    target.unlink()
                except OSError:
                    pass
        else:
            target.unlink()
    elif os.path.lexists(str(target)):
        return True, "目标目录已存在实体文件夹（已保留未覆盖）"

    if platform.system() == "Windows":
        # NTFS Directory Junction (/J) requires NO administrator privileges!
        proc = run_cmd(["cmd", "/c", "mklink", "/J", str(target), str(ROOT)])
        if proc.returncode == 0:
            return True, "已创建目录联接（免管理员权限，随源目录同步更新）"
        # Fallback: copy essential skill files (preserve .bin so portable pandoc still works;
        # skip .venv because Python virtualenvs are non-relocatable)
        shutil.copytree(
            ROOT,
            target,
            ignore=shutil.ignore_patterns(".venv", "__pycache__", ".git", "eq_crops", "*.pyc"),
        )
        notes = ["已复制到目标 skills 目录"]
        if (target / ".bin").is_dir():
            notes.append("含便携版 .bin")
        if VENV_DIR.is_dir():
            notes.append("警告：未复制不可迁移的 .venv，PDF 自动裁图需在目标目录重跑 auto_setup.py --deps-only 或在系统 Python 安装 pymupdf")
        return True, "；".join(notes)
    else:
        os.symlink(str(ROOT), str(target))
        return True, "已创建软链接"


def register_skills(dry_run: bool = False, skip_register: bool = False) -> List[str]:
    banner("3/4 自动注册 eq2word 到本机本地 Agent")
    if skip_register:
        print("  [跳过] 已按 --deps-only / --no-register 参数跳过其他 Agent 目录注册。")
        return []
    targets = _detect_agent_skill_dirs()
    registered: List[str] = []
    for label, skills_dir in targets:
        dest = skills_dir / "eq2word"
        ok, msg = _link_or_copy_skill(dest, dry_run=dry_run)
        tag = "OK" if ok else "WARN"
        print(f"  [{tag}] {label}: {dest} ({msg})")
        if ok:
            registered.append(f"{label}: {dest}")
    return registered


# ---------------------------------------------------------------------------
# Step 4: Self-test
# ---------------------------------------------------------------------------

def run_self_test(dry_run: bool = False) -> bool:
    banner("4/4 端到端自检")
    if dry_run:
        print("  [DRY-RUN] 跳过实跑测试。")
        return True
    env_proc = run_cmd([sys.executable, str(SCRIPTS_DIR / "check_env.py")])
    print(env_proc.stdout.strip())
    test_py = str(_venv_python()) if _venv_python().is_file() else sys.executable
    test_proc = run_cmd([test_py, str(ROOT / "tests" / "test_eq2word.py")])
    if test_proc.returncode == 0:
        print("\n  [PASS] 全部自动化单元测试通过！")
        return True
    print("\n  [WARN] 自检存在异常：\n" + test_proc.stderr.strip())
    return False


def main() -> int:
    parser = argparse.ArgumentParser(description="eq2word 一键傻瓜式配置脚本（Windows & macOS）")
    parser.add_argument("--skip-pdf", action="store_true", help="跳过可选的 PyMuPDF 安装")
    parser.add_argument(
        "--deps-only",
        "--no-register",
        dest="no_register",
        action="store_true",
        help="仅安装依赖（Pandoc / PyMuPDF），不改动其他本地 Agent 的 skills 目录",
    )
    parser.add_argument("--dry-run", action="store_true", help="仅预览将要执行的步骤，不改动系统")
    args = parser.parse_args()

    print("========================================================")
    print("  eq2word 一键配置向导（论文公式 -> Word 新罗马小四）")
    print(f"  系统: {platform.system()} | Python: {platform.python_version()}")
    print(f"  项目目录: {ROOT}")
    print("========================================================")

    pandoc_ok = ensure_pandoc(dry_run=args.dry_run)
    ensure_pymupdf(skip_pdf=args.skip_pdf, dry_run=args.dry_run)
    register_skills(dry_run=args.dry_run, skip_register=args.no_register)
    test_ok = run_self_test(dry_run=args.dry_run)

    print("\n========================================================")
    if test_ok and pandoc_ok:
        print("  🎉 全部配置完成！重新打开你的本地 Agent，")
        print("     直接发论文截图、粘贴公式或上传论文说公式编号就能用！")
    elif test_ok:
        print("  ✅ 基础配置完成（word-latex / mathtype 零依赖可用）。")
        print("     如需原生 .docx 输出，联网后重新运行本脚本即可自动补装 Pandoc。")
    else:
        print("  ⚠️  配置已完成但自检有告警，请查看上方日志。")
    print("========================================================")
    return 0 if test_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
