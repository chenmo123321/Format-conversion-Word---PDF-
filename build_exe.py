# -*- coding: utf-8 -*-
r"""打包脚本：用 PyInstaller 生成单文件 exe，并部署到 release 目录。

用法（在项目根目录下）：
    python build_exe.py                    # 打包两个 exe + 部署到 release\
    python build_exe.py --skip-build       # 只部署已有 dist 产物
    python build_exe.py --deploy DIR       # 指定部署目录（默认 release\）

产物：
    dist\批量格式转换器.exe            图形界面版（窗口程序，双击即用）
    dist\批量格式转换器-命令行.exe      命令行版（控制台程序，支持全部 CLI 参数）
部署目录（默认 release\，已 .gitignore）：
    批量格式转换器.exe / 批量格式转换器-命令行.exe / README.md / LICENSE / 启动.bat / 安装依赖.bat
    requirements.txt / requirements-dev.txt / 批量格式转换器-源码-v1.0.0.zip
"""
from __future__ import annotations

import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DIST = ROOT / "dist"
BUILD = ROOT / "build"
DEFAULT_DEPLOY = ROOT / "release"
GUI_NAME = "批量格式转换器"
CLI_NAME = "批量格式转换器-命令行"

BAT_START = r"""@echo off
chcp 65001 >nul
cd /d "%~dp0"
set "EXE="
if exist "%~dp0批量格式转换器.exe" set "EXE=%~dp0批量格式转换器.exe"
if not defined EXE if exist "%~dp0BatchConverter-v1.0.0-GUI.exe" set "EXE=%~dp0BatchConverter-v1.0.0-GUI.exe"
if defined EXE (
    if not exist "%~dp0runtime-temp" mkdir "%~dp0runtime-temp" >nul 2>nul
    if exist "%~dp0runtime-temp" set "TEMP=%~dp0runtime-temp"
    if exist "%~dp0runtime-temp" set "TMP=%~dp0runtime-temp"
    start "" "%EXE%" %*
    exit /b 0
)
set "APP=%~dp0app.py"
if not exist "%APP%" set "APP=%~dp0..\app.py"
if not exist "%APP%" (
    echo [提示] 未找到 批量格式转换器.exe，也未找到 app.py 源码。
    echo        请先运行 build_exe.py 打包，或在本目录保留源码后重试。
    pause
    exit /b 1
)
echo [提示] 未找到 批量格式转换器.exe，尝试用源码方式启动（需本机 Python 3.10+ 与依赖，见 README.md）。
set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    echo 未找到 Python。请先安装 Python 3.10+ 并运行 安装依赖.bat，或使用 Release 中的 exe。
    pause
    exit /b 1
)
%PY% "%APP%" %*
if errorlevel 1 pause
"""

BAT_DEPS = r"""@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo 即将安装 Python 依赖（pywin32 / Pillow / PyMuPDF）。
echo 注意：Word / Excel / PowerPoint 转换仍需要本机已安装 Microsoft Office。
set "REQ=%~dp0requirements.txt"
if not exist "%REQ%" set "REQ=%~dp0..\requirements.txt"
if not exist "%REQ%" (
    echo 未找到 requirements.txt。
    pause
    exit /b 1
)
set "PY="
where python >nul 2>nul && set "PY=python"
if not defined PY where py >nul 2>nul && set "PY=py -3"
if not defined PY (
    echo 未找到 Python。请先安装 Python 3.10+（安装时勾选 Add Python to PATH）。
    pause
    exit /b 1
)
%PY% -m pip install -r "%REQ%"
echo.
echo 依赖安装结束。之后可双击 启动.bat 启动。
pause
"""


def run(cmd: list[str], cwd: Path) -> int:
    print("$", " ".join(cmd), flush=True)
    return subprocess.call(cmd, cwd=str(cwd))


def build() -> None:
    if BUILD.exists():
        shutil.rmtree(BUILD, ignore_errors=True)
    for name, entry, mode in (
        (GUI_NAME, "app.py", "--windowed"),
        (CLI_NAME, "cli_entry.py", "--console"),
    ):
        cmd = [
            sys.executable, "-m", "PyInstaller",
            "--noconfirm", "--clean", "--onefile", mode,
            "--name", name,
            "--icon", str(ROOT / "assets" / "icon.ico"),
            "--add-data", f"{ROOT / 'assets'};assets",
            "--distpath", str(DIST),
            "--workpath", str(BUILD),
            "--specpath", str(BUILD),
            str(ROOT / entry),
        ]
        rc = run(cmd, ROOT)
        if rc != 0:
            raise SystemExit(f"PyInstaller 打包失败：{name}（退出码 {rc}）")
        exe = DIST / (name + ".exe")
        if not exe.exists():
            raise SystemExit(f"未找到打包产物：{exe}")
        print(f"  已生成：{exe}（{exe.stat().st_size / 1048576:.1f} MB）", flush=True)


def deploy(deploy_dir: Path) -> None:
    deploy_dir.mkdir(parents=True, exist_ok=True)
    targets = [
        (DIST / (GUI_NAME + ".exe"), deploy_dir / (GUI_NAME + ".exe")),
        (DIST / (CLI_NAME + ".exe"), deploy_dir / (CLI_NAME + ".exe")),
        (ROOT / "README.md", deploy_dir / "README.md"),
        (ROOT / "LICENSE", deploy_dir / "LICENSE"),
        (ROOT / "requirements.txt", deploy_dir / "requirements.txt"),
        (ROOT / "requirements-dev.txt", deploy_dir / "requirements-dev.txt"),
    ]
    for src, dst in targets:
        if not src.exists():
            print(f"  [跳过] 源文件不存在：{src}", flush=True)
            continue
        shutil.copy2(src, dst)
        print(f"  已复制：{dst.name}（{dst.stat().st_size / 1048576:.2f} MB）", flush=True)
    (deploy_dir / "启动.bat").write_text(BAT_START, encoding="utf-8-sig", newline="\r\n")
    (deploy_dir / "安装依赖.bat").write_text(BAT_DEPS, encoding="utf-8-sig", newline="\r\n")
    print("  已写入：启动.bat、安装依赖.bat", flush=True)
    zip_path = pack_source(deploy_dir)
    if zip_path is not None:
        print(f"  已生成源码包：{zip_path.name}（{zip_path.stat().st_size / 1048576:.2f} MB）", flush=True)
    print(f"部署目录：{deploy_dir}", flush=True)


def pack_source(deploy_dir: Path) -> Path | None:
    """把源码打成 zip（排除 dist/build/缓存/测试产物/部署目录），放到部署目录。"""
    import zipfile

    version = "1.0.0"
    try:
        sys.path.insert(0, str(ROOT))
        from converter import APP_VERSION
        version = APP_VERSION
    except Exception:
        pass
    out = deploy_dir / f"批量格式转换器-源码-v{version}.zip"
    skip_dirs = {"dist", "build", "__pycache__", ".pytest_cache", ".git", "release", "test-output", "tool-test", "runtime-temp"}
    skip_suffix = {".pyc", ".pyo", ".spec", ".log", ".zip"}
    count = 0
    try:
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
            for p in sorted(ROOT.rglob("*")):
                if p.is_dir():
                    continue
                rel = p.relative_to(ROOT)
                if any(part in skip_dirs for part in rel.parts):
                    continue
                if p.suffix.lower() in skip_suffix:
                    continue
                zf.write(p, arcname="批量格式转换器/" + rel.as_posix())
                count += 1
    except Exception as exc:  # noqa: BLE001
        print(f"  [警告] 源码包生成失败：{exc}", flush=True)
        return None
    print(f"  源码包共 {count} 个文件", flush=True)
    return out


def main() -> int:
    t0 = time.perf_counter()
    argv = sys.argv[1:]
    deploy_dir = DEFAULT_DEPLOY
    skip_build = False
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--skip-build":
            skip_build = True
            i += 1
        elif a == "--deploy" and i + 1 < len(argv):
            deploy_dir = Path(argv[i + 1]).expanduser().resolve()
            i += 2
        elif a.startswith("--deploy="):
            deploy_dir = Path(a.split("=", 1)[1]).expanduser().resolve()
            i += 1
        else:
            raise SystemExit(f"未知参数：{a}（用法：python build_exe.py [--skip-build] [--deploy DIR]）")
    if not skip_build:
        build()
    deploy(deploy_dir)
    print(f"完成，用时 {time.perf_counter() - t0:.1f} 秒。", flush=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
