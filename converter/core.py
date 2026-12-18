# -*- coding: utf-8 -*-
"""批量格式转换器 · 核心引擎。

职责：
  * 扫描输入（文件 / 文件夹，支持递归与格式过滤）
  * 规划输出文件名（默认与源文件同名；同批次重名自动加 _2、_3 后缀）
  * 调用 Microsoft Office COM 导出 PDF（Word / Excel / PowerPoint；后台隐藏运行、异常清理）
  * 图片 → PDF（Pillow；按 A4 页面居中适配，多页 TIFF 逐帧成页）
  * 合并 PDF 并为每个源文件生成一个一级书签（PyMuPDF）
  * 生成 UTF-8（带 BOM）转换报告
  * 通过事件回调向 GUI / CLI 汇报进度；支持取消

本模块不依赖 tkinter，也不直接 print，便于 GUI 与 CLI 复用。
"""
from __future__ import annotations

import gc
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Iterable, Optional, Sequence

APP_NAME = "批量格式转换器"
APP_VERSION = "1.0.0"
APP_TAGLINE = "Word / Excel / PowerPoint / 图片 一键批量转 PDF"

# ---------------------------------------------------------------------------
# 格式定义
# ---------------------------------------------------------------------------
WORD_EXTS = (".doc", ".docx", ".docm", ".dot", ".dotx", ".rtf")
EXCEL_EXTS = (".xls", ".xlsx", ".xlsm")
PPT_EXTS = (".ppt", ".pptx", ".pptm")
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".gif")
ALL_EXTS = WORD_EXTS + EXCEL_EXTS + PPT_EXTS + IMAGE_EXTS

CATEGORY_LABELS = {
    "word": "Word 文档",
    "excel": "Excel 表格",
    "ppt": "PPT 演示",
    "image": "图片",
    "unsupported": "不支持",
    "invalid": "无效",
}

FORMAT_ALIASES = {
    "word": WORD_EXTS,
    "doc": (".doc",),
    "docx": (".docx",),
    "rtf": (".rtf",),
    "excel": EXCEL_EXTS,
    "xls": (".xls",),
    "xlsx": (".xlsx",),
    "ppt": PPT_EXTS,
    "pptx": (".pptx",),
    "image": IMAGE_EXTS,
    "img": IMAGE_EXTS,
    "图片": IMAGE_EXTS,
    "all": ALL_EXTS,
}

DEFAULT_MERGE_NAME = "合并合集"

STATUS_PENDING = "pending"
STATUS_RUNNING = "running"
STATUS_SUCCESS = "success"
STATUS_SKIPPED = "skipped"
STATUS_FAILED = "failed"
STATUS_CANCELLED = "cancelled"

STATUS_LABELS = {
    STATUS_PENDING: "待转换",
    STATUS_RUNNING: "转换中",
    STATUS_SUCCESS: "已完成",
    STATUS_SKIPPED: "已跳过",
    STATUS_FAILED: "失败",
    STATUS_CANCELLED: "已取消",
}

_OFFICE_LABELS = {"word": "Word", "excel": "Excel", "ppt": "PowerPoint"}
_PROGIDS = {"word": "Word.Application", "excel": "Excel.Application", "ppt": "PowerPoint.Application"}
_REQUIRED_ZIP_PART = {"word": "word/document.xml", "excel": "xl/workbook.xml", "ppt": "ppt/presentation.xml"}
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_ZIP_MAGIC = b"PK\x03\x04"

_NUM_RE = re.compile(r"(\d+)")


def format_duration(seconds: float) -> str:
    """把秒数格式化为中文时长。"""
    if seconds < 0:
        seconds = 0.0
    if seconds < 60:
        return f"{seconds:.1f} 秒"
    total = int(round(seconds))
    m, s = divmod(total, 60)
    if m < 60:
        return f"{m} 分 {s:02d} 秒"
    h, m = divmod(m, 60)
    return f"{h} 小时 {m:02d} 分 {s:02d} 秒"


def _natural_key(text: str):
    return [int(t) if t.isdigit() else t.lower() for t in _NUM_RE.split(text)]


def _norm_key(path: Any) -> str:
    return os.path.normcase(os.path.normpath(os.path.abspath(str(path))))


def category_for(path: Any) -> str:
    """返回文件所属分类：word / excel / ppt / image / unsupported。"""
    ext = Path(str(path)).suffix.lower()
    if ext in WORD_EXTS:
        return "word"
    if ext in EXCEL_EXTS:
        return "excel"
    if ext in PPT_EXTS:
        return "ppt"
    if ext in IMAGE_EXTS:
        return "image"
    return "unsupported"


def supported_formats_text() -> str:
    return "doc / docx / rtf · xls / xlsx · ppt / pptx · png / jpg / bmp / tif / webp / gif"


def parse_formats(spec: Optional[str]) -> Optional[list[str]]:
    """解析 --formats 参数，如 docx,png 或 word,image；返回小写扩展名列表（带点）。

    未知项抛出 ValueError（中文信息）。空值返回 None（表示全部格式）。
    """
    if spec is None:
        return None
    tokens = [t.strip().lower() for t in re.split(r"[,，;；\s]+", str(spec)) if t.strip()]
    if not tokens:
        return None
    result: list[str] = []
    unknown: list[str] = []
    for token in tokens:
        token = token.lstrip(".")
        if token in FORMAT_ALIASES:
            for ext in FORMAT_ALIASES[token]:
                if ext not in result:
                    result.append(ext)
        elif ("." + token) in ALL_EXTS:
            ext = "." + token
            if ext not in result:
                result.append(ext)
        else:
            unknown.append(token)
    if unknown:
        raise ValueError(
            "无法识别的格式：" + "、".join(unknown)
            + "。可用格式：" + ", ".join(e.lstrip(".") for e in ALL_EXTS)
            + "；也可用分组名 word / excel / ppt / image / all。"
        )
    return result


def normalize_pdf_name(name: Optional[str], default: str = DEFAULT_MERGE_NAME) -> str:
    """规范化合集文件名：去空白、替换非法字符、自动补 .pdf。"""
    text = (name or "").strip().strip('"').strip()
    if not text:
        text = default
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", text).strip(" .")
    if not text:
        text = default
    if not text.lower().endswith(".pdf"):
        text += ".pdf"
    return text


# ---------------------------------------------------------------------------
# 数据结构
# ---------------------------------------------------------------------------
@dataclass
class EngineInfo:
    word: bool = False
    excel: bool = False
    powerpoint: bool = False
    libreoffice: Optional[str] = None

    @property
    def missing(self) -> list[str]:
        out = []
        if not self.word:
            out.append("Word")
        if not self.excel:
            out.append("Excel")
        if not self.powerpoint:
            out.append("PowerPoint")
        return out


@dataclass
class ScanResult:
    paths: list[Path] = field(default_factory=list)
    rejected: list[tuple[Path, str]] = field(default_factory=list)


@dataclass
class FileTask:
    index: int
    src: Path
    category: str
    out: Optional[Path] = None
    status: str = STATUS_PENDING
    pages: Optional[int] = None
    message: str = ""
    error: str = ""
    elapsed: float = 0.0


@dataclass
class MergeResult:
    path: Path
    pages: int = 0
    bookmarks: int = 0
    skipped: bool = False
    message: str = ""
    entries: list[tuple[str, int, int]] = field(default_factory=list)


@dataclass
class BatchResult:
    tasks: list[FileTask] = field(default_factory=list)
    merged: Optional[MergeResult] = None
    merge_requested: bool = False
    merge_error: str = ""
    merge_message: str = ""
    report_path: Optional[Path] = None
    report_error: str = ""
    output_dirs: list[Path] = field(default_factory=list)
    output_root: Optional[Path] = None
    overwrite: bool = False
    recursive: bool = False
    keep_bookmarks: bool = False
    engine_desc: str = ""
    started_at: datetime = field(default_factory=datetime.now)
    elapsed: float = 0.0
    cancelled: bool = False
    no_inputs: bool = False
    fatal_error: str = ""

    # -- 统计 -------------------------------------------------------------
    def count(self, status: str) -> int:
        return sum(1 for t in self.tasks if t.status == status)

    @property
    def success_count(self) -> int:
        return self.count(STATUS_SUCCESS)

    @property
    def skipped_count(self) -> int:
        return self.count(STATUS_SKIPPED)

    @property
    def failed_count(self) -> int:
        return self.count(STATUS_FAILED)

    @property
    def cancelled_count(self) -> int:
        return self.count(STATUS_CANCELLED)

    @property
    def processed_count(self) -> int:
        return sum(1 for t in self.tasks if t.status in (STATUS_SUCCESS, STATUS_SKIPPED, STATUS_FAILED))

    @property
    def total_pages(self) -> int:
        return sum(t.pages or 0 for t in self.tasks if t.status in (STATUS_SUCCESS, STATUS_SKIPPED))

    @property
    def has_failure(self) -> bool:
        return self.failed_count > 0 or bool(self.merge_error) or bool(self.report_error) or bool(self.fatal_error)

    @property
    def open_dir(self) -> Optional[Path]:
        """“打开输出文件夹”按钮应打开的目录。"""
        if self.merged is not None and self.merged.path.exists():
            return self.merged.path.parent
        for d in self.output_dirs:
            if d.exists():
                return d
        if self.report_path is not None and self.report_path.parent.exists():
            return self.report_path.parent
        return None

    def failed_tasks(self) -> list[FileTask]:
        return [t for t in self.tasks if t.status == STATUS_FAILED]


class ConversionError(Exception):
    """可预期的转换失败（带中文原因）。"""


# ---------------------------------------------------------------------------
# 输入扫描与输出规划
# ---------------------------------------------------------------------------
def collect_inputs(
    inputs: Sequence[Any],
    recursive: bool = False,
    formats: Optional[Sequence[str]] = None,
) -> ScanResult:
    """展开输入：支持文件、文件夹（递归/非递归）；去重并保持顺序。

    * 文件夹内只收集支持的格式（受 formats 过滤），按自然顺序排序；
    * 显式指定的文件：不存在 / 不支持 / 被 formats 排除时写入 rejected 并给出原因；
    * 重复输入自动去重（Windows 路径不区分大小写）。
    """
    allowed = set(formats) if formats else set(ALL_EXTS)
    result = ScanResult()
    seen: set[str] = set()

    def add(p: Path) -> None:
        key = _norm_key(p)
        if key in seen:
            return
        seen.add(key)
        result.paths.append(Path(os.path.abspath(str(p))))

    for raw in inputs:
        text = str(raw).strip().strip('"').strip()
        if not text:
            continue
        p = Path(os.path.abspath(os.path.expandvars(os.path.expanduser(text))))
        if not p.exists():
            result.rejected.append((p, "路径不存在"))
            continue
        if p.is_file():
            ext = p.suffix.lower()
            if ext not in ALL_EXTS:
                result.rejected.append((p, f"不支持的文件格式：{ext or '（无扩展名）'}"))
                continue
            if ext not in allowed:
                result.rejected.append((p, f"该格式未包含在 --formats 中（{ext}）"))
                continue
            add(p)
            continue
        if p.is_dir():
            iterator = p.rglob("*") if recursive else p.iterdir()
            found: list[Path] = []
            for f in iterator:
                try:
                    if f.is_file() and f.suffix.lower() in allowed:
                        found.append(f)
                except OSError:
                    continue
            found.sort(key=lambda x: (_natural_key(x.name), str(x).lower()))
            for f in found:
                add(f)
            continue
        result.rejected.append((p, "不是文件或文件夹"))
    return result


def build_tasks(
    inputs: Sequence[Any],
    recursive: bool = False,
    formats: Optional[Sequence[str]] = None,
) -> list[FileTask]:
    """扫描输入并生成任务列表（rejected 项以失败任务形式保留，便于报告与退出码）。"""
    scan = collect_inputs(inputs, recursive=recursive, formats=formats)
    tasks: list[FileTask] = []
    for p in scan.paths:
        tasks.append(FileTask(index=len(tasks), src=p, category=category_for(p)))
    for p, reason in scan.rejected:
        cat = "unsupported" if category_for(p) == "unsupported" else "invalid"
        tasks.append(FileTask(index=len(tasks), src=p, category=cat, message=reason, error=reason))
    return tasks


def _candidate_out_name(stem: str, reserved: set[str], out_dir: Path) -> str:
    """在 reserved 中为 stem.pdf 找一个不冲突的名字（自动 _2、_3…）。"""
    candidate = stem
    n = 2
    while _norm_key(out_dir / (candidate + ".pdf")) in reserved:
        candidate = f"{stem}_{n}"
        n += 1
    return candidate + ".pdf"


def plan_outputs(tasks: Sequence[FileTask], output_dir: Optional[Path]) -> None:
    """为每个可转换任务分配输出路径。output_dir 为 None 时输出到 <源目录>/PDF。"""
    reserved: set[str] = set()
    for task in tasks:
        if task.category not in ("word", "excel", "ppt", "image"):
            continue
        out_dir = Path(output_dir) if output_dir is not None else (task.src.parent / "PDF")
        name = _candidate_out_name(task.src.stem, reserved, out_dir)
        task.out = out_dir / name
        reserved.add(_norm_key(task.out))


def _merge_target(tasks: Sequence[FileTask], output_root: Optional[Path], merge_name: str) -> Path:
    """计算合集输出路径（与转换结果同目录；若与转换结果同名则自动加后缀）。"""
    if output_root is not None:
        merge_dir = Path(output_root)
    else:
        dirs: list[Path] = []
        for t in tasks:
            if t.out is not None and t.out.parent not in dirs:
                dirs.append(t.out.parent)
        merge_dir = dirs[0] if dirs else Path.cwd()
    name = normalize_pdf_name(merge_name)
    stem = Path(name).stem
    reserved = {_norm_key(t.out) for t in tasks if t.out is not None}
    candidate = stem
    n = 2
    while _norm_key(merge_dir / (candidate + ".pdf")) in reserved:
        candidate = f"{stem}_{n}"
        n += 1
    return merge_dir / (candidate + ".pdf")


# ---------------------------------------------------------------------------
# 引擎检测
# ---------------------------------------------------------------------------
def _progid_registered(progid: str) -> bool:
    try:
        import winreg  # type: ignore
    except Exception:
        return False
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID"):
            return True
    except OSError:
        return False


def find_libreoffice() -> Optional[str]:
    """查找 LibreOffice 的 soffice（可选回退引擎）。"""
    for name in ("soffice", "soffice.exe", "soffice.com"):
        found = shutil.which(name)
        if found:
            return str(found)
    candidates: list[Path] = []
    for env in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        base = os.environ.get(env)
        if not base:
            continue
        candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
        candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.com")
    for c in candidates:
        try:
            if c.exists():
                return str(c)
        except OSError:
            continue
    return None


def detect_engines() -> EngineInfo:
    info = EngineInfo()
    info.word = _progid_registered("Word.Application")
    info.excel = _progid_registered("Excel.Application")
    info.powerpoint = _progid_registered("PowerPoint.Application")
    info.libreoffice = find_libreoffice()
    return info


def describe_engines(info: Optional[EngineInfo] = None) -> str:
    info = info or detect_engines()
    parts: list[str] = []
    office = []
    if info.word:
        office.append("Word")
    if info.excel:
        office.append("Excel")
    if info.powerpoint:
        office.append("PowerPoint")
    if office:
        parts.append("Microsoft Office COM（" + " / ".join(office) + "）")
    if info.missing:
        parts.append("未检测到 " + "、".join(info.missing) + "（对应格式将无法转换）")
    if info.libreoffice:
        parts.append("LibreOffice 回退：" + str(Path(info.libreoffice).name))
    parts.append("Pillow（图片）")
    parts.append("PyMuPDF（PDF 合并）")
    return "；".join(parts)


def _missing_office_message(category: str) -> str:
    label = _OFFICE_LABELS.get(category, "Office")
    return (
        f"未检测到 Microsoft {label}，无法转换{CATEGORY_LABELS.get(category, '')}。"
        f"请安装并激活 Microsoft Office，或安装 LibreOffice 作为回退引擎后重试。"
    )


# ---------------------------------------------------------------------------
# 文件结构预检（避免 Word 把损坏/加密文件当纯文本“转换成功”）
# ---------------------------------------------------------------------------
def _sniff_office_content(src: Path) -> tuple[str, str]:
    """返回 (kind, detail)。

    kind 取值：ole / zip-word / zip-excel / zip-ppt / zip-other / rtf / empty / unknown
    """
    try:
        with open(src, "rb") as f:
            head = f.read(16)
    except OSError as exc:
        raise ConversionError(f"无法读取文件：{exc}")
    if not head:
        return "empty", ""
    if head.startswith(_OLE_MAGIC):
        return "ole", ""
    if head.startswith(_ZIP_MAGIC):
        try:
            with zipfile.ZipFile(src) as zf:
                names = set(zf.namelist())
        except Exception:
            return "zip-other", ""
        if "word/document.xml" in names:
            return "zip-word", ""
        if "xl/workbook.xml" in names:
            return "zip-excel", ""
        if "ppt/presentation.xml" in names:
            return "zip-ppt", ""
        return "zip-other", ""
    stripped = head.lstrip(b"\xef\xbb\xbf \t\r\n")
    if stripped.startswith(b"{\\rtf"):
        return "rtf", ""
    return "unknown", ""


def validate_source(src: Path, category: str) -> None:
    """在交给 Office 前校验文件结构，损坏/加密/伪装扩展名时给出清晰错误。"""
    ext = src.suffix.lower()
    kind, _ = _sniff_office_content(src)
    if kind == "empty":
        raise ConversionError("文件为空（0 字节），无法转换。")
    if category == "word":
        if ext == ".rtf":
            ok = kind == "rtf"
        elif ext in (".docx", ".docm", ".dotx"):
            ok = kind == "zip-word"
        else:  # .doc / .dot：允许真正的 OLE，也兼容“实为 docx/rtf 但扩展名为 .doc”的文件
            ok = kind in ("ole", "zip-word", "rtf")
        if not ok:
            raise ConversionError(
                "无法转换：文件不是有效的 Word 文档（可能已损坏、被加密，或扩展名与实际格式不符）。"
            )
    elif category == "excel":
        if ext in (".xlsx", ".xlsm"):
            ok = kind == "zip-excel"
        else:  # .xls：允许 OLE，也兼容实为 xlsx 的 .xls
            ok = kind in ("ole", "zip-excel")
        if not ok:
            raise ConversionError(
                "无法转换：文件不是有效的 Excel 表格（可能已损坏、被加密，或扩展名与实际格式不符）。"
            )
    elif category == "ppt":
        if ext in (".pptx", ".pptm"):
            ok = kind == "zip-ppt"
        else:  # .ppt：允许 OLE，也兼容实为 pptx 的 .ppt
            ok = kind in ("ole", "zip-ppt")
        if not ok:
            raise ConversionError(
                "无法转换：文件不是有效的 PowerPoint 演示文稿（可能已损坏、被加密，或扩展名与实际格式不符）。"
            )


# ---------------------------------------------------------------------------
# COM 错误信息提取
# ---------------------------------------------------------------------------
def describe_com_error(exc: BaseException) -> str:
    """尽量从 pywin32 com_error 中提取可读的中文错误描述。"""
    info = getattr(exc, "excepinfo", None)
    if info:
        try:
            if len(info) > 2 and info[2]:
                return str(info[2]).strip()
            if len(info) > 1 and info[1]:
                return str(info[1]).strip()
        except Exception:
            pass
    text = getattr(exc, "strerror", None)
    if text:
        return str(text).strip()
    return str(exc).strip()


# ---------------------------------------------------------------------------
# Office COM 会话（Word / Excel / PowerPoint 共用；隐藏运行、异常清理）
# ---------------------------------------------------------------------------
class _OfficeSession:
    """一个 Office 应用实例的惰性封装，整个批次内复用，批次结束或失败时退出。"""

    def __init__(self, kind: str):
        self.kind = kind
        self.app: Any = None
        self._com_initialized = False

    # -- 生命周期 ---------------------------------------------------------
    def ensure(self) -> Any:
        if self.app is not None:
            return self.app
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore
        except Exception as exc:  # pragma: no cover - 环境缺 pywin32
            raise ConversionError(f"缺少 pywin32 组件，无法调用 Office 转换：{exc}")
        try:
            pythoncom.CoInitialize()
            self._com_initialized = True
            self.app = win32com.client.DispatchEx(_PROGIDS[self.kind])
        except Exception as exc:
            self._safe_uninit()
            label = _OFFICE_LABELS[self.kind]
            raise ConversionError(
                f"无法启动 Microsoft {label}（{describe_com_error(exc)}）。"
                f"请确认已安装并激活 Microsoft Office 后重试。"
            )
        self._configure()
        return self.app

    def _configure(self) -> None:
        app = self.app
        if app is None:
            return
        try:
            if self.kind == "word":
                app.Visible = False
                app.DisplayAlerts = 0  # wdAlertsNone
                try:
                    app.ScreenUpdating = False
                except Exception:
                    pass
            elif self.kind == "excel":
                app.Visible = False
                app.DisplayAlerts = False
                app.AskToUpdateLinks = False
                app.EnableEvents = False
            elif self.kind == "ppt":
                try:
                    app.Visible = False
                except Exception:
                    pass
        except Exception:
            # 隐藏设置失败不应阻断转换；真正失败会在打开/导出时报错
            pass

    def _safe_uninit(self) -> None:
        if self._com_initialized:
            try:
                import pythoncom  # type: ignore
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_initialized = False

    def close(self) -> None:
        """退出应用并释放 COM；无论是否出错都尽量静默完成。"""
        app = self.app
        self.app = None
        if app is not None:
            try:
                if self.kind == "word":
                    app.Quit(0)  # wdDoNotSaveChanges
                else:
                    app.Quit()
            except Exception:
                pass
            try:
                del app
            except Exception:
                pass
        gc.collect()
        self._safe_uninit()

    def reset(self) -> None:
        """当前文件失败后重建实例，避免将坏状态带入后续文件。"""
        self.close()


def _close_word_doc(doc: Any) -> None:
    if doc is None:
        return
    try:
        doc.Close(SaveChanges=0)
    except Exception:
        pass


def _convert_word(session: _OfficeSession, src: Path, dst: Path) -> None:
    app = session.ensure()
    doc = None
    try:
        doc = app.Documents.Open(
            FileName=str(src),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
        )
        if doc is None:
            raise ConversionError("Word 未能打开该文档。")
        doc.ExportAsFixedFormat(
            OutputFileName=str(dst),
            ExportFormat=17,  # wdExportFormatPDF
            OpenAfterExport=False,
            OptimizeFor=0,  # wdExportOptimizeForPrint
            Range=0,  # wdExportAllDocument
            Item=0,  # wdExportDocumentContent
            IncludeDocProps=True,
            KeepIRM=True,
            CreateBookmarks=0,  # wdExportCreateNoBookmarks：单份不保留源文档标题书签（合集按文件生成一级书签）
            DocStructureTags=True,
            BitmapMissingFonts=True,
            UseISO19005_1=False,
        )
    finally:
        _close_word_doc(doc)
        doc = None


def _convert_excel(session: _OfficeSession, src: Path, dst: Path) -> None:
    app = session.ensure()
    wb = None
    try:
        # 注意：Excel Workbooks.Open 的“不加入最近使用”参数名是 AddToMru（不是 AddToRecentFiles），
        # 传错会抛 TypeError: Open() got an unexpected keyword argument 'AddToRecentFiles'。
        wb = app.Workbooks.Open(str(src), ReadOnly=True, UpdateLinks=0, AddToMru=False)
        if wb is None:
            raise ConversionError("Excel 未能打开该工作簿。")
        wb.ExportAsFixedFormat(
            Type=0,  # xlTypePDF
            Filename=str(dst),
            Quality=0,  # xlQualityStandard
            IncludeDocProperties=True,
            IgnorePrintAreas=False,
            OpenAfterPublish=False,
        )
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
            wb = None


def _convert_ppt(session: _OfficeSession, src: Path, dst: Path) -> None:
    app = session.ensure()
    pres = None
    try:
        pres = app.Presentations.Open(str(src), ReadOnly=True, Untitled=False, WithWindow=False)
        if pres is None:
            raise ConversionError("PowerPoint 未能打开该演示文稿。")
        # 说明：PowerPoint 的 ExportAsFixedFormat 在后期绑定下某些版本会报
        # “Python instance can not be converted to a COM object”，
        # 实测 SaveAs(..., 32)（ppSaveAsPDF）稳定可靠，故采用 SaveAs 导出 PDF。
        pres.SaveAs(str(dst), 32)  # ppSaveAsPDF
    finally:
        if pres is not None:
            try:
                pres.Close()
            except Exception:
                pass
            pres = None


_COM_CONVERTERS = {"word": _convert_word, "excel": _convert_excel, "ppt": _convert_ppt}


def _convert_with_soffice(soffice: str, src: Path, dst: Path, tmp_dir: Path) -> None:
    """LibreOffice 回退：soffice --headless --convert-to pdf。"""
    cmd = [soffice, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(src)]
    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        proc = subprocess.run(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=180,
            creationflags=creationflags,
        )
    except subprocess.TimeoutExpired:
        raise ConversionError("LibreOffice 转换超时（180 秒），文件可能过大、损坏或被占用。")
    except OSError as exc:
        raise ConversionError(f"无法启动 LibreOffice（{soffice}）：{exc}")
    produced = tmp_dir / (src.stem + ".pdf")
    if not produced.exists():
        pdfs = sorted(tmp_dir.glob("*.pdf"))
        if pdfs:
            produced = pdfs[0]
    if not produced.exists():
        detail = (proc.stderr or b"").decode("utf-8", "replace").strip()
        detail = detail.replace("\r", " ").replace("\n", " ")[:300]
        raise ConversionError("LibreOffice 转换失败" + (f"：{detail}" if detail else "（未生成 PDF）"))
    try:
        shutil.move(str(produced), str(dst))
    except OSError as exc:
        raise ConversionError(f"写入 PDF 失败：{exc}")


# ---------------------------------------------------------------------------
# 图片 → PDF（Pillow；A4 页面居中适配）
# ---------------------------------------------------------------------------
A4_DPI = 150
A4_W = 1240  # 210mm @150dpi
A4_H = 1754  # 297mm @150dpi
A4_MARGIN = 36


def _prepare_image_frame(im: Any) -> Any:
    """把一帧图片统一成 RGB：处理 EXIF 方向、透明背景铺白、CMYK/调色板转换。"""
    from PIL import Image, ImageOps

    try:
        im = ImageOps.exif_transpose(im)
    except Exception:
        pass
    if im.mode == "P":
        if "transparency" in im.info:
            im = im.convert("RGBA")
        else:
            im = im.convert("RGB")
    if im.mode in ("RGBA", "LA", "PA"):
        rgba = im.convert("RGBA")
        canvas = Image.new("RGB", rgba.size, (255, 255, 255))
        canvas.paste(rgba, mask=rgba.split()[-1])
        return canvas
    if im.mode in ("RGB", "L"):
        return im.convert("RGB")
    if im.mode in ("CMYK", "YCbCr", "LAB", "HSV"):
        return im.convert("RGB")
    return im.convert("RGB")


def _render_a4_page(im: Any) -> Any:
    """把一张 RGB 图片按比例居中放到 A4 页面（横图用横向 A4），白底不裁剪。"""
    from PIL import Image

    w, h = im.size
    landscape = w > h
    page_w, page_h = (A4_H, A4_W) if landscape else (A4_W, A4_H)
    canvas = Image.new("RGB", (page_w, page_h), (255, 255, 255))
    box_w = page_w - 2 * A4_MARGIN
    box_h = page_h - 2 * A4_MARGIN
    scale = min(box_w / float(w), box_h / float(h))
    nw = max(1, int(round(w * scale)))
    nh = max(1, int(round(h * scale)))
    resized = im.resize((nw, nh), Image.LANCZOS)
    canvas.paste(resized, ((page_w - nw) // 2, (page_h - nh) // 2))
    return canvas


def _convert_image(src: Path, dst: Path) -> int:
    """图片转 PDF，返回页数（多页 TIFF 每帧一页；GIF/WebP 取第一帧）。"""
    from PIL import Image, ImageSequence, UnidentifiedImageError

    ext = src.suffix.lower()
    frames: list[Any] = []
    try:
        with Image.open(src) as im:
            if ext in (".tif", ".tiff") and getattr(im, "n_frames", 1) > 1:
                for frame in ImageSequence.Iterator(im):
                    frames.append(_prepare_image_frame(frame.copy()))
            else:
                im.seek(0)
                frames.append(_prepare_image_frame(im.copy()))
    except (UnidentifiedImageError, OSError, ValueError) as exc:
        raise ConversionError(f"图片无法读取（可能已损坏或格式不受支持）：{exc}")
    except Exception as exc:
        raise ConversionError(f"图片处理失败：{exc}")
    if not frames:
        raise ConversionError("图片中没有可用的画面。")
    try:
        pages = [_render_a4_page(f) for f in frames]
        pages[0].save(
            str(dst),
            "PDF",
            resolution=float(A4_DPI),
            save_all=True,
            append_images=pages[1:],
        )
    except Exception as exc:
        raise ConversionError(f"生成 PDF 失败：{exc}")
    return len(pages)


# ---------------------------------------------------------------------------
# PDF 校验与合并
# ---------------------------------------------------------------------------
def read_pdf_info(path: Any) -> tuple[bool, int, str]:
    """校验 PDF 是否可读，返回 (ok, 页数, 错误信息)。"""
    try:
        import pymupdf  # type: ignore
    except Exception:
        try:
            import fitz as pymupdf  # type: ignore
        except Exception as exc:
            return False, 0, f"缺少 PyMuPDF：{exc}"
    try:
        with pymupdf.open(str(path)) as doc:
            if getattr(doc, "needs_pass", False):
                return False, 0, "PDF 已加密，需要密码"
            pages = int(doc.page_count)
            if pages <= 0:
                return False, 0, "PDF 没有页面"
            return True, pages, ""
    except Exception as exc:
        return False, 0, str(exc)


def strip_pdf_bookmarks(path: Any) -> int:
    """清空单个 PDF 的书签 / 目录项，返回被清除的条目数；无书签时不改动文件。

    背景：Word 的 CreateBookmarks=0 对某些带“标题样式”的段落无效（实测 2024-2025 B 卷
    仍残留 1 条标题书签），因此单份导出后统一用 PyMuPDF 兜底清除书签；页面内容、字体、
    图片与元数据保持不变。合集不使用本函数（合集书签由 merge_pdfs 重新生成）。
    """
    try:
        import pymupdf  # type: ignore
    except Exception:
        try:
            import fitz as pymupdf  # type: ignore
        except Exception as exc:
            raise ConversionError(f"缺少 PyMuPDF，无法清除单份书签：{exc}")
    path = Path(path)
    doc = None
    tmp: Optional[Path] = None
    try:
        doc = pymupdf.open(str(path))
        toc = doc.get_toc()
        if not toc:
            return 0
        removed = len(toc)
        doc.set_toc([])
        tmp = path.with_name("_~toc_tmp_" + path.name)
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass
        doc.save(str(tmp), garbage=3, deflate=True)
        try:
            doc.close()
        except Exception:
            pass
        doc = None
        try:
            os.replace(str(tmp), str(path))
        except OSError as exc:
            raise ConversionError(f"清除单份书签后无法写入 PDF（可能被占用）：{exc}")
        return removed
    except ConversionError:
        raise
    except Exception as exc:
        raise ConversionError(f"清除单份书签失败：{exc}")
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass
        if tmp is not None and tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def merge_pdfs(
    entries: Sequence[tuple[Path, str]],
    out_path: Path,
    overwrite: bool = False,
) -> MergeResult:
    """把 entries 中的 PDF 按顺序合并到 out_path，每个源文件生成一个一级书签。

    * 已存在且未允许覆盖：跳过（若已有文件不是有效 PDF 则报错）；
    * 每项书签标题为输出 PDF 的文件名（自动去重）；
    * 先写临时文件再原子替换，失败不会留下半个合集。
    """
    out_path = Path(out_path)
    if out_path.exists() and not overwrite:
        ok, pages, err = read_pdf_info(out_path)
        if not ok:
            raise ConversionError(
                f"合集目标已存在但不是有效的 PDF（{out_path.name}，{err}）；请勾选“覆盖已存在的 PDF”或删除后重试。"
            )
        bookmarks = 0
        try:
            import pymupdf  # type: ignore
            with pymupdf.open(str(out_path)) as doc:
                bookmarks = len(doc.get_toc())
        except Exception:
            pass
        return MergeResult(
            path=out_path,
            pages=pages,
            bookmarks=bookmarks,
            skipped=True,
            message="合集已存在，未覆盖",
        )

    try:
        import pymupdf  # type: ignore
    except Exception:
        try:
            import fitz as pymupdf  # type: ignore
        except Exception as exc:
            raise ConversionError(f"缺少 PyMuPDF，无法合并 PDF：{exc}")

    if not entries:
        raise ConversionError("没有可合并的 PDF。")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = out_path.with_name(f"_~merge_tmp_{out_path.stem}.pdf")
    try:
        if tmp_path.exists():
            tmp_path.unlink()
    except OSError:
        pass

    doc = None
    toc: list[list[Any]] = []
    merged_entries: list[tuple[str, int, int]] = []
    total = 0
    used_titles: dict[str, int] = {}
    try:
        doc = pymupdf.open()
        for pdf_path, raw_title in entries:
            pdf_path = Path(pdf_path)
            title = (raw_title or "").strip() or pdf_path.stem
            if title in used_titles:
                used_titles[title] += 1
                title = f"{title} ({used_titles[title]})"
            else:
                used_titles[title] = 1
            try:
                src_doc = pymupdf.open(str(pdf_path))
            except Exception as exc:
                raise ConversionError(f"合并失败：无法打开 {pdf_path.name}（{exc}）")
            try:
                if getattr(src_doc, "needs_pass", False):
                    raise ConversionError(f"合并失败：{pdf_path.name} 已加密，需要密码。")
                count = int(src_doc.page_count)
                if count <= 0:
                    raise ConversionError(f"合并失败：{pdf_path.name} 没有页面。")
                start_page = total + 1
                doc.insert_pdf(src_doc)
                total += count
                toc.append([1, title, start_page])
                merged_entries.append((title, start_page, count))
            finally:
                try:
                    src_doc.close()
                except Exception:
                    pass
        if total <= 0:
            raise ConversionError("合并失败：没有可合并的页面。")
        doc.set_toc(toc)
        now = datetime.now().strftime("D:%Y%m%d%H%M%S")
        try:
            doc.set_metadata(
                {
                    "title": out_path.stem,
                    "author": APP_NAME,
                    "subject": "批量格式转换合集",
                    "creator": APP_NAME,
                    "producer": "PyMuPDF",
                    "creationDate": now,
                    "modDate": now,
                }
            )
        except Exception:
            pass
        try:
            doc.save(str(tmp_path), garbage=3, deflate=True)
        except Exception as exc:
            raise ConversionError(f"保存合集失败：{exc}")
        try:
            doc.close()
            doc = None
        except Exception:
            pass
        try:
            os.replace(str(tmp_path), str(out_path))
        except OSError as exc:
            raise ConversionError(f"无法写入合集文件（可能正被其他程序占用）：{exc}")
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass

    return MergeResult(
        path=out_path,
        pages=total,
        bookmarks=len(toc),
        skipped=False,
        message="已生成合集",
        entries=merged_entries,
    )


# ---------------------------------------------------------------------------
# 单个文件转换
# ---------------------------------------------------------------------------
def _make_tmp_target(dst: Path) -> Path:
    return dst.with_name(f"_~tmp_{dst.stem}.pdf")


def _cleanup_tmp(path: Path) -> None:
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass


def _convert_one_file(
    src: Path,
    category: str,
    dst: Path,
    session: Optional[_OfficeSession],
    engine_info: EngineInfo,
    keep_bookmarks: bool = False,
) -> tuple[int, Optional[_OfficeSession]]:
    """转换单个文件到 dst（内部使用临时文件 + 原子替换），返回 (页数, session)。

    keep_bookmarks=False（默认）：单份 PDF 一律 0 书签。Word 的 CreateBookmarks=0 对带
    标题样式的段落无效，故导出后再用 PyMuPDF 清空一次残留书签（仅当存在书签时才重写文件）。
    """
    if category == "image":
        _convert_image(src, dst)
        return 0, session  # 页数由调用方读取

    com_ok = {"word": engine_info.word, "excel": engine_info.excel, "ppt": engine_info.powerpoint}.get(category, False)
    soffice = engine_info.libreoffice
    if not com_ok and not soffice:
        raise ConversionError(_missing_office_message(category))

    # 先校验文件结构，避免把损坏/加密文件交给 Office（Word 会把纯文本当文档导出）
    validate_source(src, category)

    tmp_dst = _make_tmp_target(dst)
    _cleanup_tmp(tmp_dst)
    try:
        if com_ok:
            if session is None:
                session = _OfficeSession(category)
            try:
                _COM_CONVERTERS[category](session, src, tmp_dst)
            except ConversionError:
                session.reset()
                raise
            except Exception as exc:
                msg = describe_com_error(exc)
                session.reset()
                label = _OFFICE_LABELS.get(category, "Office")
                raise ConversionError(f"Microsoft {label} 转换失败：{msg}")
        else:
            with tempfile.TemporaryDirectory(prefix="batchconv_") as td:
                _convert_with_soffice(str(soffice), src, tmp_dst, Path(td))
        ok, pages, err = read_pdf_info(tmp_dst)
        if not ok:
            raise ConversionError(f"转换完成但生成的 PDF 无法读取（{err}）；文件可能损坏或包含不受支持的内容。")
        if not keep_bookmarks and category in ("word", "excel", "ppt"):
            # 单份不保留源文档书签（Word 标题样式书签在 CreateBookmarks=0 下仍可能残留）
            strip_pdf_bookmarks(tmp_dst)
        try:
            os.replace(str(tmp_dst), str(dst))
        except OSError as exc:
            raise ConversionError(f"无法写入输出文件（可能正被其他程序打开）：{exc}")
        return pages, session
    finally:
        _cleanup_tmp(tmp_dst)


# ---------------------------------------------------------------------------
# 报告
# ---------------------------------------------------------------------------
def _report_timestamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def _unique_report_path(directory: Path, stamp: str) -> Path:
    path = directory / f"转换报告_{stamp}.txt"
    n = 2
    while path.exists():
        path = directory / f"转换报告_{stamp}_{n}.txt"
        n += 1
    return path


def build_report(result: BatchResult) -> str:
    """生成转换报告文本。"""
    lines: list[str] = []
    sep = "=" * 72
    sub = "-" * 72
    lines.append(sep)
    lines.append(f"  {APP_NAME} · 转换报告")
    lines.append(sep)
    lines.append(f"生成时间：{result.started_at.strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f"软件版本：{APP_NAME} v{APP_VERSION}")
    lines.append(f"转换引擎：{result.engine_desc or describe_engines()}")
    lines.append(f"输入数量：{len(result.tasks)} 个")
    if result.output_root is not None:
        lines.append(f"指定输出目录：{result.output_root}")
    else:
        lines.append("输出位置：源文件所在目录下的 PDF 子文件夹")
    merge_text = "否"
    if result.merge_requested:
        if result.merged is not None:
            merge_text = f"是（{result.merged.path.name}）"
        else:
            merge_text = "是（未生成）"
    lines.append(
        f"选项：覆盖已存在={'是' if result.overwrite else '否'} · 递归子文件夹={'是' if result.recursive else '否'}"
        f" · 保留源标题书签={'是' if result.keep_bookmarks else '否'} · 合并合集={merge_text}"
    )
    if result.cancelled:
        lines.append("运行状态：用户已取消（当前文件完成后停止）")
    lines.append(sub)

    for task in result.tasks:
        label = STATUS_LABELS.get(task.status, task.status)
        meta: list[str] = []
        if task.status in (STATUS_SUCCESS, STATUS_SKIPPED) and task.pages:
            meta.append(f"{task.pages} 页")
        if task.elapsed > 0:
            meta.append(f"用时 {format_duration(task.elapsed)}")
        head = f"[{task.index + 1:02d}] {label}"
        if meta:
            head += "  " + " · ".join(meta)
        lines.append(head)
        lines.append(f"     源文件：{task.src}")
        if task.out is not None:
            lines.append(f"     输出文件：{task.out}" + ("（已存在，未覆盖）" if task.status == STATUS_SKIPPED else ""))
        if task.message and task.status not in (STATUS_SUCCESS,):
            if task.status == STATUS_SKIPPED:
                lines.append(f"     说明：{task.message}")
            elif task.message != task.error:
                lines.append(f"     说明：{task.message}")
        if task.error:
            lines.append(f"     原因：{task.error}")
        lines.append("")

    lines.append(sub)
    lines.append("合并结果：")
    if not result.merge_requested:
        lines.append("     未请求合并（未生成合集）")
    elif result.merged is not None:
        merged = result.merged
        if merged.skipped:
            lines.append("     合集已存在，未覆盖（跳过）")
            lines.append(f"     合集文件：{merged.path}")
            lines.append(f"     现有书签：{merged.bookmarks} 个 · 现有页数：{merged.pages} 页")
        else:
            lines.append("     合集生成成功")
            lines.append(f"     合集文件：{merged.path}")
            lines.append(f"     书签数量：{merged.bookmarks} 个（每个源文件 1 个）")
            lines.append(f"     合集页数：{merged.pages} 页")
            lines.append("     书签明细：")
            for i, (title, start, count) in enumerate(merged.entries, 1):
                end = start + count - 1
                page_range = f"第 {start} 页" if count == 1 else f"第 {start}-{end} 页"
                lines.append(f"       {i:02d}. {title}  （{page_range}）")
    elif result.merge_error:
        lines.append(f"     合集生成失败：{result.merge_error}")
    else:
        lines.append(f"     合集未生成：{result.merge_message or '没有可合并的 PDF'}")
    lines.append(sub)
    lines.append(
        f"汇总：成功 {result.success_count} · 跳过 {result.skipped_count} · 失败 {result.failed_count} · 已取消 {result.cancelled_count} · 合计 {len(result.tasks)}"
    )
    if result.merged is not None and not result.merged.skipped:
        lines.append(f"转换页数合计：{result.total_pages} 页；合集：{result.merged.pages} 页")
    else:
        lines.append(f"转换页数合计：{result.total_pages} 页")
    lines.append(f"总耗时：{format_duration(result.elapsed)}")
    if result.report_error:
        lines.append(f"报告写入警告：{result.report_error}")
    if result.has_failure:
        lines.append("")
        lines.append("失败明细：")
        for t in result.failed_tasks():
            lines.append(f"  - {t.src}：{t.error or '未知错误'}")
        if result.merge_error:
            lines.append(f"  - 合集：{result.merge_error}")
    lines.append(sep)
    return "\r\n".join(lines) + "\r\n"


def write_report(path: Path, text: str) -> None:
    """写报告（UTF-8 带 BOM，Windows 记事本可直接打开）。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8-sig")


# ---------------------------------------------------------------------------
# 事件辅助
# ---------------------------------------------------------------------------
def _emit(on_event: Optional[Callable[[dict], None]], event: dict) -> None:
    if on_event is None:
        return
    try:
        on_event(event)
    except Exception:
        # 回调异常不应中断转换
        pass


def _log(on_event: Optional[Callable[[dict], None]], level: str, message: str) -> None:
    _emit(on_event, {"type": "log", "level": level, "message": message})


def _task_snapshot(task: FileTask) -> dict:
    return {
        "index": task.index,
        "src": str(task.src),
        "category": task.category,
        "out": str(task.out) if task.out is not None else "",
    }


def _done_snapshot(task: FileTask) -> dict:
    return {
        "type": "file_done",
        "index": task.index,
        "src": str(task.src),
        "category": task.category,
        "status": task.status,
        "pages": task.pages,
        "out": str(task.out) if task.out is not None else "",
        "message": task.message,
        "error": task.error,
        "elapsed": task.elapsed,
    }


# ---------------------------------------------------------------------------
# 批处理主流程
# ---------------------------------------------------------------------------
def convert_batch(
    inputs: Sequence[Any],
    *,
    output_dir: Optional[Any] = None,
    recursive: bool = False,
    overwrite: bool = False,
    merge: bool = False,
    merge_name: str = DEFAULT_MERGE_NAME,
    keep_bookmarks: bool = False,
    formats: Optional[Sequence[str]] = None,
    report: Optional[Any] = "auto",
    on_event: Optional[Callable[[dict], None]] = None,
    cancel_event: Optional[threading.Event] = None,
) -> BatchResult:
    """批量转换入口（阻塞执行；GUI 请放到工作线程中调用）。

    参数
    ----
    inputs : 文件/文件夹路径列表（顺序即合并顺序；文件夹内按自然顺序排序）
    output_dir : 指定输出目录；None 时每个文件输出到 <源文件所在目录>/PDF
    recursive : 扫描文件夹时是否递归子文件夹
    overwrite : 是否覆盖已存在的目标 PDF（False 时跳过并记录）
    merge : 是否把本批 PDF 合并为带书签的合集
    merge_name : 合集文件名（自动补 .pdf；非法字符替换为 _）
    keep_bookmarks : 是否保留单份 PDF 中的源文档书签（默认 False：单份一律 0 书签；
                     合集书签不受影响，始终按源文件生成）
    formats : 允许的扩展名列表（如 ['.docx', '.png']）；None 表示全部支持格式
    report : "auto"（默认，自动放在输出目录）| 文件或目录路径 | None（不生成）
    on_event : 事件回调（dict），事件类型见 README
    cancel_event : threading.Event；置位后在当前文件完成后停止
    """
    started_wall = datetime.now()
    t0 = time.perf_counter()
    cancel_event = cancel_event or threading.Event()
    result = BatchResult(started_at=started_wall)
    result.overwrite = overwrite
    result.recursive = recursive
    result.keep_bookmarks = keep_bookmarks

    # 1) 扫描输入，生成任务
    tasks = build_tasks(inputs, recursive=recursive, formats=formats)
    result.tasks = tasks
    if not tasks:
        result.no_inputs = True
        result.elapsed = time.perf_counter() - t0
        _log(on_event, "warn", "没有找到可转换的文件。")
        _emit(on_event, {"type": "done", "result": result})
        return result

    # 2) 规划输出（同批次重名自动加后缀）
    output_root: Optional[Path] = None
    if output_dir is not None and str(output_dir).strip():
        output_root = Path(os.path.abspath(os.path.expandvars(os.path.expanduser(str(output_dir).strip().strip('"')))))
        try:
            output_root.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            result.fatal_error = f"无法创建输出目录：{output_root}（{exc}）"
            result.elapsed = time.perf_counter() - t0
            _log(on_event, "error", result.fatal_error)
            _emit(on_event, {"type": "fatal", "error": result.fatal_error})
            _emit(on_event, {"type": "done", "result": result})
            return result
    result.output_root = output_root
    plan_outputs(tasks, output_root)

    merge_path: Optional[Path] = None
    if merge:
        merge_path = _merge_target(tasks, output_root, merge_name)

    _emit(
        on_event,
        {
            "type": "plan",
            "total": len(tasks),
            "items": [_task_snapshot(t) for t in tasks],
        },
    )

    # 3) 引擎检测与日志
    engine_info = detect_engines()
    result.engine_desc = describe_engines(engine_info)
    _log(on_event, "info", "转换引擎：" + result.engine_desc)
    if engine_info.missing:
        _log(
            on_event,
            "warn",
            "未检测到 Microsoft " + " / ".join(engine_info.missing) + "，对应格式的文件将转换失败。",
        )

    # 4) 逐个转换
    sessions: dict[str, _OfficeSession] = {}
    output_dirs: list[Path] = []
    total = len(tasks)

    def remember_dir(d: Path) -> None:
        if d not in output_dirs:
            output_dirs.append(d)

    try:
        for task in tasks:
            if cancel_event.is_set():
                result.cancelled = True
                break
            idx = task.index
            prefix = f"[{idx + 1}/{total}]"

            # 无效 / 不支持的输入
            if task.category not in ("word", "excel", "ppt", "image"):
                task.status = STATUS_FAILED
                task.error = task.message or "无法处理该输入"
                task.message = task.error
                _emit(on_event, {"type": "file_start", "index": idx, "src": str(task.src), "category": task.category})
                _log(on_event, "error", f"{prefix} 失败：{task.src.name} — {task.error}")
                _emit(on_event, _done_snapshot(task))
                continue

            assert task.out is not None
            _emit(
                on_event,
                {
                    "type": "file_start",
                    "index": idx,
                    "src": str(task.src),
                    "category": task.category,
                    "out": str(task.out),
                },
            )
            t_file = time.perf_counter()
            task.status = STATUS_RUNNING
            try:
                # 4.1 目标已存在且不允许覆盖 → 跳过（先校验已有 PDF 是否有效）
                if task.out.exists() and not overwrite:
                    ok, pages, err = read_pdf_info(task.out)
                    if not ok:
                        raise ConversionError(
                            f"目标位置已存在同名文件但不是有效的 PDF（{err}）；请勾选“覆盖已存在的 PDF”或删除后重试。"
                        )
                    task.status = STATUS_SKIPPED
                    task.pages = pages
                    task.message = "目标已存在，未覆盖"
                    task.elapsed = time.perf_counter() - t_file
                    remember_dir(task.out.parent)
                    _log(on_event, "warn", f"{prefix} 跳过：{task.src.name}（已存在，未覆盖）")
                    _emit(on_event, _done_snapshot(task))
                    continue

                # 4.2 正式转换
                _log(on_event, "info", f"{prefix} 正在转换：{task.src.name}")
                try:
                    task.out.parent.mkdir(parents=True, exist_ok=True)
                except OSError as exc:
                    raise ConversionError(f"无法创建输出目录：{task.out.parent}（{exc}）")

                session: Optional[_OfficeSession] = None
                if task.category in _COM_CONVERTERS:
                    session = sessions.get(task.category)
                pages, session = _convert_one_file(
                    task.src, task.category, task.out, session, engine_info, keep_bookmarks=keep_bookmarks
                )
                if task.category in _COM_CONVERTERS and session is not None:
                    sessions[task.category] = session
                if pages <= 0:
                    ok, pages, err = read_pdf_info(task.out)
                    if not ok:
                        raise ConversionError(f"转换完成但生成的 PDF 无法读取（{err}）。")
                task.status = STATUS_SUCCESS
                task.pages = pages
                task.message = ""
                task.error = ""
                remember_dir(task.out.parent)
                task.elapsed = time.perf_counter() - t_file
                _log(
                    on_event,
                    "ok",
                    f"{prefix} 完成：{task.src.name} → {task.out.name}（{pages} 页，{format_duration(task.elapsed)}）",
                )
                _emit(on_event, _done_snapshot(task))
            except ConversionError as exc:
                task.status = STATUS_FAILED
                task.error = str(exc)
                task.message = task.error
                task.elapsed = time.perf_counter() - t_file
                _log(on_event, "error", f"{prefix} 失败：{task.src.name} — {task.error}")
                _emit(on_event, _done_snapshot(task))
            except Exception as exc:  # 兜底：任何意外都不能让整批中断
                task.status = STATUS_FAILED
                task.error = f"意外错误：{type(exc).__name__}: {exc}"
                task.message = task.error
                task.elapsed = time.perf_counter() - t_file
                _log(on_event, "error", f"{prefix} 失败：{task.src.name} — {task.error}")
                _emit(on_event, _done_snapshot(task))

        # 5) 取消处理：剩余任务标记为已取消
        if cancel_event.is_set():
            result.cancelled = True
        if result.cancelled:
            pending_idx: list[int] = []
            for task in tasks:
                if task.status == STATUS_PENDING:
                    task.status = STATUS_CANCELLED
                    task.message = "已取消"
                    task.error = ""
                    pending_idx.append(task.index)
            if pending_idx:
                _emit(on_event, {"type": "cancelled", "indices": pending_idx})
            _log(on_event, "warn", f"已取消：未处理 {len(pending_idx)} 个文件。")

        # 6) 合并合集（取消时不合并）
        if merge and not result.cancelled:
            result.merge_requested = True
            assert merge_path is not None
            eligible = [
                (t.out, t.out.stem)
                for t in tasks
                if t.status in (STATUS_SUCCESS, STATUS_SKIPPED) and t.out is not None and t.out.exists()
            ]
            if not eligible:
                result.merge_error = "没有可合并的 PDF（所有文件均未成功转换）"
                _log(on_event, "error", "合集未生成：" + result.merge_error)
                _emit(
                    on_event,
                    {
                        "type": "merge_done",
                        "ok": False,
                        "path": str(merge_path),
                        "pages": 0,
                        "bookmarks": 0,
                        "skipped": False,
                        "message": "",
                        "error": result.merge_error,
                    },
                )
            else:
                _log(on_event, "info", f"正在合并 {len(eligible)} 个 PDF 为合集：{merge_path.name} …")
                _emit(on_event, {"type": "merge_start", "name": merge_path.name, "out": str(merge_path)})
                try:
                    merged = merge_pdfs(eligible, merge_path, overwrite=overwrite)
                    result.merged = merged
                    if merged.skipped:
                        remember_dir(merged.path.parent)
                        _log(
                            on_event,
                            "warn",
                            f"合集已存在，未覆盖：{merged.path.name}（{merged.pages} 页，{merged.bookmarks} 个书签）",
                        )
                    else:
                        remember_dir(merged.path.parent)
                        _log(
                            on_event,
                            "ok",
                            f"合集已生成：{merged.path.name}（{len(eligible)} 个书签，共 {merged.pages} 页）",
                        )
                    _emit(
                        on_event,
                        {
                            "type": "merge_done",
                            "ok": True,
                            "path": str(merged.path),
                            "pages": merged.pages,
                            "bookmarks": merged.bookmarks,
                            "skipped": merged.skipped,
                            "message": merged.message,
                            "error": "",
                        },
                    )
                except ConversionError as exc:
                    result.merge_error = str(exc)
                    _log(on_event, "error", f"合集生成失败：{result.merge_error}")
                    _emit(
                        on_event,
                        {
                            "type": "merge_done",
                            "ok": False,
                            "path": str(merge_path),
                            "pages": 0,
                            "bookmarks": 0,
                            "skipped": False,
                            "message": "",
                            "error": result.merge_error,
                        },
                    )
                except Exception as exc:
                    result.merge_error = f"意外错误：{type(exc).__name__}: {exc}"
                    _log(on_event, "error", f"合集生成失败：{result.merge_error}")
                    _emit(
                        on_event,
                        {
                            "type": "merge_done",
                            "ok": False,
                            "path": str(merge_path),
                            "pages": 0,
                            "bookmarks": 0,
                            "skipped": False,
                            "message": "",
                            "error": result.merge_error,
                        },
                    )
    finally:
        # 7) 退出所有 Office 实例（无论成功、失败还是取消）
        for session in sessions.values():
            try:
                session.close()
            except Exception:
                pass
        sessions.clear()

    # 8) 输出目录汇总
    if merge and result.merged is not None:
        remember_dir(result.merged.path.parent)
    if result.report_path is not None:
        remember_dir(result.report_path.parent)
    result.output_dirs = output_dirs

    # 9) 报告
    if report is not None:
        try:
            stamp = started_wall.strftime("%Y%m%d_%H%M%S")
            if str(report) == "auto":
                if output_root is not None:
                    report_dir = output_root
                elif result.merged is not None:
                    report_dir = result.merged.path.parent
                else:
                    report_dir = output_dirs[0] if output_dirs else Path.cwd()
                report_path = _unique_report_path(report_dir, stamp)
            else:
                rp = Path(os.path.abspath(os.path.expandvars(os.path.expanduser(str(report).strip().strip('"')))))
                if (rp.exists() and rp.is_dir()) or str(report).endswith(("/", "\\")):
                    report_path = _unique_report_path(rp, stamp)
                else:
                    report_path = rp
            result.report_path = report_path
            try:
                # 报告里的“总耗时”必须与 CLI/GUI 实际用时一致：先结算再写报告（收尾时还会再算一次）
                result.elapsed = time.perf_counter() - t0
                write_report(report_path, build_report(result))
                if report_path.parent not in result.output_dirs:
                    result.output_dirs.append(report_path.parent)
                _log(on_event, "info", f"转换报告已保存：{report_path}")
                _emit(on_event, {"type": "report", "path": str(report_path), "error": ""})
            except Exception as exc:
                result.report_error = f"无法写入报告：{exc}"
                result.report_path = None
                _log(on_event, "warn", result.report_error)
                _emit(on_event, {"type": "report", "path": "", "error": result.report_error})
        except Exception as exc:
            result.report_error = f"无法写入报告：{exc}"
            result.report_path = None
            _log(on_event, "warn", result.report_error)
            _emit(on_event, {"type": "report", "path": "", "error": result.report_error})

    # 10) 收尾日志与完成事件
    result.elapsed = time.perf_counter() - t0
    if result.cancelled:
        _log(
            on_event,
            "warn",
            f"已取消：成功 {result.success_count} · 跳过 {result.skipped_count} · 失败 {result.failed_count} · 未处理 {result.cancelled_count}，用时 {format_duration(result.elapsed)}",
        )
    elif result.has_failure:
        _log(
            on_event,
            "warn",
            f"完成，但有失败：成功 {result.success_count} · 跳过 {result.skipped_count} · 失败 {result.failed_count}，用时 {format_duration(result.elapsed)}",
        )
    else:
        _log(
            on_event,
            "ok",
            f"全部完成：成功 {result.success_count} · 跳过 {result.skipped_count} · 失败 {result.failed_count}，用时 {format_duration(result.elapsed)}",
        )
    _emit(on_event, {"type": "done", "result": result})
    return result
