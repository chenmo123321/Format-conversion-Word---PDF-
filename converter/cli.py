# -*- coding: utf-8 -*-
"""批量格式转换器 · 命令行入口。

用法示例：
    python -m converter.cli 文件夹 -o 输出目录 --merge --overwrite
    python -m converter.cli a.docx b.xlsx c.pptx --merge --merge-name 合集
    python -m converter.cli 文件夹 --plan            # 只预览计划，不转换
    python -m converter.cli --engines                # 查看本机可用引擎
    python -m converter.cli --version

退出码：0 全部成功（含跳过）；1 有文件或合集失败；2 没有可处理的输入 / 致命错误；130 用户中断。
"""
from __future__ import annotations

import argparse
import os
import sys
import threading
from pathlib import Path

from .core import (
    ALL_EXTS,
    APP_NAME,
    APP_TAGLINE,
    APP_VERSION,
    BatchResult,
    build_tasks,
    convert_batch,
    describe_engines,
    detect_engines,
    format_duration,
    normalize_pdf_name,
    parse_formats,
    plan_outputs,
    supported_formats_text,
)

EXIT_OK = 0
EXIT_FAILURE = 1
EXIT_NO_INPUT = 2
EXIT_INTERRUPTED = 130


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="批量格式转换器",
        description=f"{APP_NAME} v{APP_VERSION} — {APP_TAGLINE}",
        epilog="支持格式：" + supported_formats_text(),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("inputs", nargs="*", help="待转换的文件或文件夹（可多个，顺序即合并顺序）")
    parser.add_argument(
        "-i", "--input", dest="input_opts", action="append", default=[], metavar="路径",
        help="追加待转换的文件或文件夹（可重复指定；与位置参数合并，位置参数排在前面）",
    )
    parser.add_argument("-o", "--output", "--output-dir", dest="output", metavar="目录", default=None, help="输出目录；默认输出到每个源文件所在目录下的 PDF 子文件夹")
    parser.add_argument("-r", "--recursive", action="store_true", help="扫描文件夹时递归子文件夹")
    parser.add_argument("--overwrite", action="store_true", help="覆盖已存在的 PDF（默认跳过）")
    parser.add_argument("--merge", action=argparse.BooleanOptionalAction, default=False, help="把本批 PDF 合并为带书签的合集（--no-merge 显式关闭；默认不合并）")
    parser.add_argument("--merge-name", metavar="名称", default="合并合集", help="合集文件名（默认：合并合集，自动补 .pdf）")
    parser.add_argument("--keep-bookmarks", action="store_true", help="保留单份 PDF 中的源文档书签（默认关闭：单份一律 0 书签，合集书签不受影响）")
    parser.add_argument("--formats", metavar="格式", default=None, help="仅处理指定格式，如 docx,png 或 word,image（默认全部支持格式）")
    parser.add_argument("--report", metavar="路径", default=None, help="转换报告保存路径（默认自动保存在输出目录）")
    parser.add_argument("--no-report", action="store_true", help="不生成转换报告")
    parser.add_argument("--plan", action="store_true", help="只扫描并显示转换计划，不执行转换")
    parser.add_argument("-q", "--quiet", action="store_true", help="仅输出错误和最终汇总")
    parser.add_argument("--engines", action="store_true", help="检测并显示本机可用的转换引擎后退出")
    parser.add_argument("--version", action="version", version=f"{APP_NAME} {APP_VERSION}")
    return parser


def _print_plan(tasks, output_dir) -> int:
    if not tasks:
        print("没有找到可转换的文件。")
        return EXIT_NO_INPUT
    plan_outputs(tasks, output_dir)
    total = len(tasks)
    print(f"转换计划（共 {total} 项）：")
    for t in tasks:
        if t.out is not None:
            status = "将跳过（目标已存在）" if t.out.exists() else "待转换"
            print(f"  [{t.index + 1:02d}] {t.src}")
            print(f"       → {t.out}  [{status}]")
        else:
            print(f"  [{t.index + 1:02d}] {t.src}")
            print(f"       → 失败：{t.message or '不支持的文件'}")
    return EXIT_OK


def run(argv=None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.engines:
        info = detect_engines()
        print("转换引擎：" + describe_engines(info))
        print(f"Word={'可用' if info.word else '缺失'} · Excel={'可用' if info.excel else '缺失'} · PowerPoint={'可用' if info.powerpoint else '缺失'}")
        return EXIT_OK

    raw_inputs = [str(p) for p in list(args.inputs) + list(args.input_opts or [])]
    if not raw_inputs:
        parser.print_help()
        print()
        print("提示：请至少提供一个文件或文件夹（位置参数或 -i/--input 均可）。")
        return EXIT_NO_INPUT

    try:
        formats = parse_formats(args.formats)
    except ValueError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return EXIT_NO_INPUT

    inputs = raw_inputs
    output_dir = os.path.abspath(args.output) if args.output else None

    if args.plan:
        tasks = build_tasks(inputs, recursive=args.recursive, formats=formats)
        return _print_plan(tasks, output_dir)

    if args.merge and not (args.merge_name or "").strip():
        print("错误：--merge-name 不能为空。", file=sys.stderr)
        return EXIT_NO_INPUT

    quiet = bool(args.quiet)
    lock = threading.Lock()
    state = {"done": 0, "total": 0}

    def emit(event: dict) -> None:
        et = event.get("type")
        with lock:
            if et == "log":
                level = event.get("level", "info")
                msg = event.get("message", "")
                if quiet and level not in ("error", "warn"):
                    return
                if level == "error":
                    print(f"[错误] {msg}", flush=True)
                elif level == "warn":
                    print(f"[提示] {msg}", flush=True)
                elif level == "ok":
                    print(msg, flush=True)
                else:
                    print(msg, flush=True)
            elif et == "file_done":
                state["done"] += 1
                if not quiet:
                    status = event.get("status")
                    if status == "failed":
                        pass  # 错误日志已输出
            elif et == "merge_done":
                if not event.get("ok"):
                    print(f"[错误] 合集未生成：{event.get('error', '')}", flush=True)
            elif et == "report":
                if event.get("error"):
                    print(f"[提示] {event['error']}", flush=True)
            elif et == "fatal":
                print(f"[错误] {event.get('error', '')}", flush=True)

    report: object
    if args.no_report:
        report = None
    elif args.report:
        report = os.path.abspath(args.report)
    else:
        report = "auto"

    started = False
    try:
        result: BatchResult = convert_batch(
            inputs,
            output_dir=output_dir,
            recursive=args.recursive,
            overwrite=args.overwrite,
            merge=args.merge,
            merge_name=args.merge_name,
            keep_bookmarks=bool(args.keep_bookmarks),
            formats=formats,
            report=report,
            on_event=emit,
        )
    except KeyboardInterrupt:
        print("\n已中断（Ctrl+C）。如正在调用 Office，转换会在当前文件结束后停止。", file=sys.stderr)
        return EXIT_INTERRUPTED

    # 最终汇总
    print()
    print("=" * 60)
    if result.no_inputs:
        print("没有找到可转换的文件。")
        return EXIT_NO_INPUT
    if result.fatal_error:
        print("致命错误：" + result.fatal_error)
        return EXIT_NO_INPUT
    summary = (
        f"完成：成功 {result.success_count} · 跳过 {result.skipped_count} · 失败 {result.failed_count}"
        + (f" · 已取消 {result.cancelled_count}" if result.cancelled_count else "")
        + f" · 合计 {len(result.tasks)} · 用时 {format_duration(result.elapsed)}"
    )
    print(summary)
    if result.merged is not None:
        m = result.merged
        if m.skipped:
            print(f"合集：{m.path}（已存在，未覆盖；{m.pages} 页，{m.bookmarks} 个书签）")
        else:
            print(f"合集：{m.path}（{m.pages} 页，{m.bookmarks} 个书签）")
    elif result.merge_requested:
        print("合集：未生成" + (f"（{result.merge_error}）" if result.merge_error else ""))
    if result.report_path is not None:
        print(f"报告：{result.report_path}")
    elif result.report_error:
        print(f"报告：未生成（{result.report_error}）")
    if result.failed_tasks():
        print("失败文件：")
        for t in result.failed_tasks():
            print(f"  - {t.src.name}：{t.error or '未知错误'}")
    print("=" * 60)

    if result.cancelled:
        return EXIT_INTERRUPTED
    if result.has_failure:
        return EXIT_FAILURE
    return EXIT_OK


def _configure_stdio() -> None:
    """让重定向输出与终端代码页一致，避免在 PowerShell 7 (UTF-8) 中出现中文乱码。

    * 直接连接控制台（窗口/终端）：保持 Python 默认（Windows 下走 Unicode 控制台 API，安全）。
    * 输出被重定向（管道/文件）：若当前控制台代码页为 65001（UTF-8，Windows Terminal / PowerShell 7 默认），
      则改用 UTF-8 输出；否则沿用系统默认编码（中文 Windows 为 GBK）。
    * 已设置 PYTHONIOENCODING / PYTHONUTF8 时不干预。
    """
    if os.environ.get("PYTHONIOENCODING") or os.environ.get("PYTHONUTF8"):
        return
    target = None
    try:
        if not sys.stdout.isatty():
            import ctypes
            cp = ctypes.windll.kernel32.GetConsoleOutputCP()
            if cp == 65001:
                target = "utf-8"
    except Exception:
        target = None
    if not target:
        return
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding=target, errors="replace")
        except Exception:
            pass


def main(argv=None) -> None:
    _configure_stdio()
    try:
        code = run(argv)
    except BrokenPipeError:
        code = EXIT_FAILURE
    except Exception as exc:  # 兜底，避免用户看到满屏 traceback
        print(f"发生意外错误：{type(exc).__name__}: {exc}", file=sys.stderr)
        if os.environ.get("BATCHCONV_DEBUG"):
            raise
        code = EXIT_FAILURE
    try:
        sys.stdout.flush()
    except Exception:
        pass
    raise SystemExit(code)


if __name__ == "__main__":
    main()
