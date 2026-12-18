# -*- coding: utf-8 -*-
"""测试公共工具：路径定位、CLI 调用、PDF 信息提取、断言收集。"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent          # 项目根目录
WORK = ROOT / "test-output"                             # 所有测试产物只写这里（已 .gitignore）
PY = sys.executable


def fresh_dir(p: Path) -> Path:
    p = Path(p)
    if p.exists():
        shutil.rmtree(p)
    p.mkdir(parents=True, exist_ok=True)
    return p


def run_cli(args, timeout: int = 900, cwd=None):
    """以子进程运行 CLI，返回 (returncode, stdout, stderr)。"""
    cmd = [PY, "-m", "converter.cli"] + [str(a) for a in args]
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    cp = subprocess.run(
        cmd, cwd=str(cwd or ROOT), capture_output=True, text=True,
        encoding="utf-8", errors="replace", timeout=timeout, env=env,
    )
    return cp.returncode, cp.stdout or "", cp.stderr or ""


def norm_text(t: str) -> str:
    """归一化文本：去掉所有空白，便于跨导出方式比较。"""
    return re.sub(r"\s+", "", t or "")


def pdf_info(path):
    """读取 PDF 的页数、书签、逐页文本/尺寸/图片数、元数据、文件大小。"""
    import pymupdf
    path = Path(path)
    with pymupdf.open(str(path)) as doc:
        pages = []
        for page in doc:
            r = page.rect
            pages.append({
                "text": page.get_text("text"),
                "w": round(r.width, 1),
                "h": round(r.height, 1),
                "imgs": len(page.get_images(full=True)),
            })
        return {
            "pages": doc.page_count,
            "toc": [list(x) for x in doc.get_toc()],
            "meta": {k: v for k, v in (doc.metadata or {}).items() if v},
            "pinfo": pages,
            "imgs": sum(p["imgs"] for p in pages),
            "bytes": path.stat().st_size,
        }


def sha256_file(path) -> str:
    import hashlib
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


class Checks:
    """收集断言结果并打印；任一失败则脚本退出码为 1。"""

    def __init__(self, title: str):
        self.title = title
        self.items = []
        self.t0 = time.time()

    def check(self, name: str, cond: bool, detail: str = ""):
        ok = bool(cond)
        self.items.append({"name": name, "ok": ok, "detail": detail})
        mark = "PASS" if ok else "FAIL"
        line = f"[{mark}] {name}"
        if detail and not ok:
            line += f"  -> {detail}"
        print(line, flush=True)
        return ok

    def eq(self, name: str, actual, expected, extra: str = ""):
        ok = actual == expected
        detail = ""
        if not ok:
            detail = f"actual={actual!r} expected={expected!r}"
            if extra:
                detail += f" ({extra})"
        return self.check(name, ok, detail)

    def summary(self):
        passed = sum(1 for x in self.items if x["ok"])
        failed = [x for x in self.items if not x["ok"]]
        dur = time.time() - self.t0
        print(f"\n===== {self.title}: {passed}/{len(self.items)} 通过, {len(failed)} 失败, 用时 {dur:.1f}s =====", flush=True)
        for x in failed:
            print(f"  FAILED: {x['name']}  {x['detail']}", flush=True)
        return {"title": self.title, "total": len(self.items), "passed": passed, "failed": len(failed),
                "duration_s": round(dur, 1), "items": self.items}

    def save(self, path, extra=None):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        data = self.summary()
        if extra:
            data.update(extra)
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        return self.summary()


def natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]
