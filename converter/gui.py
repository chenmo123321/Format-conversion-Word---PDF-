# -*- coding: utf-8 -*-
"""批量格式转换器 · 图形界面（tkinter，中文，自绘圆角控件）。

界面布局：
  ┌ 顶栏：Logo + 标题/副标题 ........................ 引擎状态胶囊 ┐
  │ 左列：待转换文件列表（表格）              │ 右列：操作卡片   │
  │       输出位置与选项                      │       本次结果   │
  ├ 运行日志（深色控制台风格，横跨整行）                            ┤
  └ 底栏：说明 + 使用说明链接 + 版本号                              ┘

转换在后台线程调用 core.convert_batch，事件经 queue 回到主线程更新界面，
因此界面在转换期间保持可响应；「取消」会在当前文件完成后停止。
"""
from __future__ import annotations

import os
import queue
import sys
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

from . import core
from .core import (
    APP_NAME,
    APP_TAGLINE,
    APP_VERSION,
    CATEGORY_LABELS,
    DEFAULT_MERGE_NAME,
    STATUS_CANCELLED,
    STATUS_FAILED,
    STATUS_PENDING,
    STATUS_RUNNING,
    STATUS_SKIPPED,
    STATUS_SUCCESS,
    BatchResult,
    category_for,
    collect_inputs,
    convert_batch,
    detect_engines,
    format_duration,
    normalize_pdf_name,
    supported_formats_text,
)
from .widgets import (
    ACCENT,
    BG,
    BORDER,
    CARD,
    TEXT,
    TEXT2,
    TEXT3,
    CheckBox,
    Pill,
    RoundedButton,
    draw_round_rect,
)

STATUS_TEXT = {
    STATUS_PENDING: "○ 待转换",
    STATUS_RUNNING: "● 转换中",
    STATUS_SUCCESS: "✓ 已完成",
    STATUS_SKIPPED: "→ 已跳过",
    STATUS_FAILED: "× 失败",
    STATUS_CANCELLED: "– 已取消",
}
STATUS_TAG_COLOR = {
    STATUS_PENDING: "#344054",
    STATUS_RUNNING: "#0F6CBD",
    STATUS_SUCCESS: "#067647",
    STATUS_SKIPPED: "#B54708",
    STATUS_FAILED: "#B42318",
    STATUS_CANCELLED: "#667085",
}

LOG_BG = "#0F172A"
LOG_FG = "#CBD5E1"
LOG_COLORS = {
    "info": LOG_FG,
    "ok": "#6EE7B7",
    "warn": "#FCD34D",
    "error": "#FCA5A5",
    "dim": "#7C8AA0",
    "accent": "#7DD3FC",
}


def _asset_path(name: str) -> Path:
    """定位打包资源（assets）：兼容 PyInstaller 单文件模式与源码运行。"""
    candidates: list[Path] = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        meipass = Path(getattr(sys, "_MEIPASS"))
        candidates.append(meipass / "assets" / name)
        candidates.append(meipass / name)
    here = Path(__file__).resolve().parent
    candidates.append(here.parent / "assets" / name)
    candidates.append(here / "assets" / name)
    candidates.append(Path.cwd() / "assets" / name)
    for c in candidates:
        try:
            if c.exists():
                return c
        except OSError:
            continue
    return candidates[0]


def _human_size(n: int) -> str:
    try:
        n = int(n)
    except Exception:
        return "-"
    if n < 1024:
        return f"{n} B"
    if n < 1024 * 1024:
        return f"{n / 1024:.1f} KB"
    return f"{n / (1024 * 1024):.1f} MB"


def _compact_duration(seconds: float) -> str:
    if seconds < 60:
        return f"{seconds:.1f}s"
    total = int(round(seconds))
    m, s = divmod(total, 60)
    return f"{m}m{s:02d}s"


def enable_dpi_awareness() -> None:
    """在创建 Tk 前声明 DPI 感知，避免 125%/150% 缩放下界面被系统位图拉伸发虚。"""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # PROCESS_SYSTEM_DPI_AWARE
        except Exception:
            ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("BatchFormatConverter.1.0")
    except Exception:
        pass


class App:
    def __init__(self, root: tk.Tk, smoke: dict | None = None):
        self.root = root
        self._smoke = smoke
        self.scale = max(1.0, float(root.winfo_fpixels("1i")) / 96.0)
        try:
            root.tk.call("tk", "scaling", max(1.33, float(root.winfo_fpixels("1i")) / 72.0))
        except tk.TclError:
            pass

        self.files: list[Path] = []
        self.rows: list[dict] = []
        self.running = False
        self.cancel_event: threading.Event | None = None
        self.worker: threading.Thread | None = None
        self.queue: "queue.Queue[dict]" = queue.Queue()
        self.result: BatchResult | None = None
        self.last_out_dir: Path | None = None
        self.report_path: Path | None = None
        self._poll_id = None
        self._thread_done = False
        self._closing = False
        self._processed = 0
        self._total = 0
        self._merge_planned = False
        self._pct = 0.0
        self._copy_reset_id = None
        self._smoke_finished = False
        self.engine_info = detect_engines()

        self._init_fonts()
        self._build_ui()
        self._bind_keys()
        self._sync_controls()
        self._refresh_idle_ui()
        self._log("就绪。添加文件或文件夹后点击「开始转换」。", "dim")
        if self._smoke:
            self.root.after(700, self._smoke_begin)

    # ------------------------------------------------------------------
    # 字体与缩放
    # ------------------------------------------------------------------
    def px(self, v: float) -> int:
        return int(round(v * self.scale))

    def _init_fonts(self) -> None:
        try:
            families = set(tkfont.families(self.root))
        except Exception:
            families = set()

        def pick(cands, fallback="TkDefaultFont"):
            for c in cands:
                if c in families:
                    return c
            return fallback

        fam = pick(["Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI", "PingFang SC", "Noto Sans CJK SC", "TkDefaultFont"])
        mono = pick(["Cascadia Mono", "Consolas", "JetBrains Mono", "Courier New", "TkFixedFont"])
        self.family = fam
        self.mono_family = mono
        self.f_title = tkfont.Font(family=fam, size=18, weight="bold")
        self.f_sub = tkfont.Font(family=fam, size=10)
        self.f_h2 = tkfont.Font(family=fam, size=11, weight="bold")
        self.f_h3 = tkfont.Font(family=fam, size=10, weight="bold")
        self.f_body = tkfont.Font(family=fam, size=10)
        self.f_small = tkfont.Font(family=fam, size=9)
        self.f_small_bold = tkfont.Font(family=fam, size=9, weight="bold")
        self.f_tiny = tkfont.Font(family=fam, size=8)
        self.f_btn = tkfont.Font(family=fam, size=9, weight="bold")
        self.f_btn_big = tkfont.Font(family=fam, size=12, weight="bold")
        self.f_tree = tkfont.Font(family=fam, size=10)
        self.f_head = tkfont.Font(family=fam, size=9, weight="bold")
        self.f_stat = tkfont.Font(family=fam, size=15, weight="bold")
        self.f_caption = tkfont.Font(family=fam, size=9)
        self.f_log = tkfont.Font(family=mono, size=9)

    # ------------------------------------------------------------------
    # 界面构建
    # ------------------------------------------------------------------
    def _card(self, parent) -> tk.Frame:
        return tk.Frame(parent, bg=CARD, highlightbackground=BORDER, highlightthickness=1, bd=0)

    def _make_entry(self, parent, textvariable: tk.StringVar, width: int = 18) -> tk.Entry:
        return tk.Entry(
            parent,
            textvariable=textvariable,
            font=self.f_body,
            width=width,
            bg="#FFFFFF",
            fg=TEXT,
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=ACCENT,
            insertbackground=TEXT,
            disabledbackground="#F7F8FA",
            disabledforeground=TEXT3,
            selectbackground="#D6E8FF",
            selectforeground=TEXT,
        )

    def _build_ui(self) -> None:
        root = self.root
        root.configure(bg=BG)
        root.title(f"{APP_NAME} v{APP_VERSION}")
        root.protocol("WM_DELETE_WINDOW", self._on_close)

        # 窗口尺寸与居中
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        win_w = min(self.px(1180), sw - self.px(40))
        win_h = min(self.px(860), sh - self.px(80))
        x = max(0, (sw - win_w) // 2)
        y = max(0, (sh - win_h) // 2 - self.px(8))
        root.geometry(f"{win_w}x{win_h}+{x}+{y}")
        root.minsize(min(self.px(1040), win_w), min(self.px(700), win_h))

        # 窗口图标
        try:
            ico = _asset_path("icon.ico")
            if ico.exists():
                root.iconbitmap(default=str(ico))
        except Exception:
            pass

        # 全局 ttk 样式（文件表格 + 滚动条）
        self._setup_styles()

        outer = tk.Frame(root, bg=BG)
        outer.pack(fill="both", expand=True, padx=self.px(20), pady=(self.px(14), self.px(10)))
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(1, weight=1)

        self._build_header(outer)   # row 0
        self._build_body(outer)     # row 1
        self._build_log(outer)      # row 2
        self._build_footer(outer)   # row 3

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        row_h = self.px(36)
        style.configure(
            "Files.Treeview",
            background=CARD,
            fieldbackground=CARD,
            foreground=TEXT,
            rowheight=row_h,
            font=self.f_tree,
            borderwidth=0,
            relief="flat",
        )
        style.layout("Files.Treeview", [("Files.Treeview.treearea", {"sticky": "nswe"})])
        style.configure(
            "Files.Treeview.Heading",
            background="#F9FAFB",
            foreground=TEXT2,
            font=self.f_head,
            relief="flat",
            padding=(self.px(8), self.px(8)),
            borderwidth=0,
        )
        style.map("Files.Treeview.Heading", background=[("active", "#F2F4F7")], foreground=[("active", TEXT)])
        style.map("Files.Treeview", background=[("selected", "#EAF3FF")], foreground=[("selected", TEXT)])
        style.configure(
            "Files.Vertical.TScrollbar",
            gripcount=0,
            background="#D0D5DD",
            darkcolor="#D0D5DD",
            lightcolor="#D0D5DD",
            troughcolor=CARD,
            bordercolor=CARD,
            arrowcolor="#667085",
            arrowsize=self.px(11),
            width=self.px(10),
        )
        style.map("Files.Vertical.TScrollbar", background=[("active", "#98A2B3")])
        style.configure(
            "Log.Vertical.TScrollbar",
            gripcount=0,
            background="#334155",
            darkcolor="#334155",
            lightcolor="#334155",
            troughcolor=LOG_BG,
            bordercolor=LOG_BG,
            arrowcolor="#64748B",
            arrowsize=self.px(11),
            width=self.px(10),
        )
        style.map("Log.Vertical.TScrollbar", background=[("active", "#475569")])

    # -- 顶栏 -------------------------------------------------------------
    def _build_header(self, parent) -> None:
        header = tk.Frame(parent, bg=BG)
        header.grid(row=0, column=0, sticky="ew", pady=(0, self.px(10)))
        header.columnconfigure(0, weight=1)

        left = tk.Frame(header, bg=BG)
        left.grid(row=0, column=0, sticky="w")
        self._logo_img = None
        try:
            from PIL import Image, ImageTk
            logo_path = _asset_path("logo_128.png")
            if not logo_path.exists():
                logo_path = _asset_path("icon_128.png")
            if logo_path.exists():
                im = Image.open(logo_path)
                size = self.px(42)
                self._logo_img = ImageTk.PhotoImage(im.resize((size, size), Image.LANCZOS))
                tk.Label(left, image=self._logo_img, bg=BG, bd=0).pack(side="left", padx=(0, self.px(11)))
        except Exception:
            self._logo_img = None
        if self._logo_img is None:
            cv = tk.Canvas(left, width=self.px(42), height=self.px(42), bg=BG, highlightthickness=0)
            cv.pack(side="left", padx=(0, self.px(11)))
            draw_round_rect(cv, 1, 1, self.px(42) - 1, self.px(42) - 1, self.px(11), fill=ACCENT)
            cv.create_text(self.px(21), self.px(21), text="转", fill="#FFFFFF", font=self.f_h2)

        tbox = tk.Frame(left, bg=BG)
        tbox.pack(side="left")
        tk.Label(tbox, text=APP_NAME, font=self.f_title, fg=TEXT, bg=BG).pack(anchor="w")
        tk.Label(
            tbox,
            text="Word · Excel · PowerPoint · 图片 一键批量转 PDF，可合并为带书签的合集",
            font=self.f_sub,
            fg=TEXT3,
            bg=BG,
        ).pack(anchor="w", pady=(self.px(1), 0))

        right = tk.Frame(header, bg=BG)
        right.grid(row=0, column=1, sticky="e")
        self.engine_pill = Pill(
            right,
            "检测引擎中…",
            fg=TEXT2,
            bg="#F2F4F7",
            dot="#98A2B3",
            font=self.f_small_bold,
            height=30,
            padx=12,
            radius=15,
            scale=self.scale,
            parent_bg=BG,
        )
        self.engine_pill.pack(side="right", anchor="e")
        self._refresh_engine_pill()

    def _refresh_engine_pill(self) -> None:
        info = self.engine_info
        missing = info.missing
        if not missing:
            self.engine_pill.set("Word / Excel / PowerPoint 就绪", fg="#067647", bg="#ECFDF3", dot="#12B76A")
        elif len(missing) == 3:
            self.engine_pill.set("未检测到 Microsoft Office", fg="#B42318", bg="#FEF3F2", dot="#F04438")
        else:
            self.engine_pill.set("缺少 " + "、".join(missing) + "，对应格式不可用", fg="#B54708", bg="#FFFAEB", dot="#F79009")

    # -- 主体 -------------------------------------------------------------
    def _build_body(self, parent) -> None:
        body = tk.Frame(parent, bg=BG)
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1, minsize=self.px(580))
        body.columnconfigure(1, weight=0)
        body.rowconfigure(0, weight=1)

        left = tk.Frame(body, bg=BG)
        left.grid(row=0, column=0, sticky="nsew")
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=1)
        self._build_files_card(left)
        self._build_settings_card(left)

        right = tk.Frame(body, bg=BG, width=self.px(340))
        right.grid(row=0, column=1, sticky="nsew", padx=(self.px(12), 0))
        right.grid_propagate(False)
        right.columnconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)
        self._build_action_card(right)
        self._build_result_card(right)

    def _build_files_card(self, parent) -> None:
        card = self._card(parent)
        card.grid(row=0, column=0, sticky="nsew")
        card.columnconfigure(0, weight=1)
        card.rowconfigure(1, weight=1)

        head = tk.Frame(card, bg=CARD)
        head.grid(row=0, column=0, sticky="ew", padx=self.px(16), pady=(self.px(12), self.px(10)))
        tk.Label(head, text="待转换文件", font=self.f_h2, fg=TEXT, bg=CARD).pack(side="left")
        self.count_pill = Pill(
            head, "0 个文件", fg=TEXT2, bg="#F2F4F7", dot="", font=self.f_small_bold,
            height=24, padx=9, radius=12, scale=self.scale, parent_bg=CARD,
        )
        self.count_pill.pack(side="left", padx=(self.px(9), 0))

        btns = tk.Frame(head, bg=CARD)
        btns.pack(side="right")
        self.btn_clear = RoundedButton(btns, "清空", self._clear, style="ghost", height=32, padx=11, radius=8, font=self.f_btn, scale=self.scale, bg=CARD)
        self.btn_remove = RoundedButton(btns, "移除选中", self._remove_selected, style="secondary", height=32, padx=11, radius=8, font=self.f_btn, scale=self.scale, bg=CARD)
        self.btn_add_dir = RoundedButton(btns, "添加文件夹", self._add_folder, style="secondary", height=32, padx=11, radius=8, font=self.f_btn, scale=self.scale, bg=CARD)
        self.btn_add_file = RoundedButton(btns, "添加文件", self._add_files, style="soft", height=32, padx=11, radius=8, font=self.f_btn, scale=self.scale, bg=CARD)
        for b in (self.btn_clear, self.btn_remove, self.btn_add_dir, self.btn_add_file):
            b.pack(side="left", padx=(self.px(6), 0))

        # 表格区域
        self.tree_wrap = tk.Frame(card, bg=CARD)
        self.tree_wrap.grid(row=1, column=0, sticky="nsew")
        self.tree_wrap.columnconfigure(0, weight=1)
        self.tree_wrap.rowconfigure(0, weight=1)

        cols = ("idx", "name", "type", "size", "status")
        self.tree = ttk.Treeview(self.tree_wrap, columns=cols, show="headings", style="Files.Treeview", selectmode="extended")
        self.tree.grid(row=0, column=0, sticky="nsew", padx=(self.px(6), 0), pady=(0, self.px(6)))
        self.tree.heading("idx", text="序号", anchor="center")
        self.tree.heading("name", text="文件名", anchor="w")
        self.tree.heading("type", text="类型", anchor="w")
        self.tree.heading("size", text="大小", anchor="e")
        self.tree.heading("status", text="状态", anchor="w")
        self.tree.column("idx", width=self.px(46), minwidth=self.px(40), anchor="center", stretch=False)
        self.tree.column("name", width=self.px(280), minwidth=self.px(160), anchor="w", stretch=True)
        self.tree.column("type", width=self.px(88), minwidth=self.px(74), anchor="w", stretch=False)
        self.tree.column("size", width=self.px(82), minwidth=self.px(70), anchor="e", stretch=False)
        self.tree.column("status", width=self.px(96), minwidth=self.px(88), anchor="w", stretch=False)
        for status, color in STATUS_TAG_COLOR.items():
            self.tree.tag_configure("st_" + status, foreground=color)
        self.tree_sb = ttk.Scrollbar(self.tree_wrap, orient="vertical", command=self.tree.yview, style="Files.Vertical.TScrollbar")
        self.tree_sb.grid(row=0, column=1, sticky="ns", pady=(0, self.px(6)), padx=(0, self.px(4)))
        self.tree.configure(yscrollcommand=self.tree_sb.set)
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Delete>", lambda e: self._remove_selected())

        # 空状态（覆盖在表格区域中央）
        self.empty_overlay = tk.Frame(self.tree_wrap, bg=CARD)
        inner = tk.Frame(self.empty_overlay, bg=CARD)
        inner.pack()
        cv = tk.Canvas(inner, width=self.px(64), height=self.px(64), bg=CARD, highlightthickness=0)
        cv.pack(pady=(0, self.px(10)))
        cv.create_oval(2, 2, self.px(62), self.px(62), fill="#EAF3FF", outline="")
        c = self.px(31)
        arm = self.px(12)
        cv.create_line(c - arm, c, c + arm, c, fill=ACCENT, width=max(2, self.px(2.4)), capstyle="round")
        cv.create_line(c, c - arm, c, c + arm, fill=ACCENT, width=max(2, self.px(2.4)), capstyle="round")
        tk.Label(inner, text="还没有待转换的文件", font=self.f_h2, fg=TEXT, bg=CARD).pack()
        tk.Label(
            inner,
            text="点击上方「添加文件」或「添加文件夹」开始，支持 Word / Excel / PowerPoint / 图片",
            font=self.f_small,
            fg=TEXT3,
            bg=CARD,
            wraplength=self.px(400),
            justify="center",
        ).pack(pady=(self.px(4), self.px(10)))
        row = tk.Frame(inner, bg=CARD)
        row.pack()
        RoundedButton(row, "添加文件", self._add_files, style="soft", height=34, padx=16, radius=8, font=self.f_btn, scale=self.scale, bg=CARD).pack(side="left", padx=(0, self.px(8)))
        RoundedButton(row, "添加文件夹", self._add_folder, style="secondary", height=34, padx=16, radius=8, font=self.f_btn, scale=self.scale, bg=CARD).pack(side="left")
        self.empty_overlay.place(relx=0.5, rely=0.52, anchor="center")
        self.empty_overlay.bind("<Button-1>", lambda e: None)

    def _build_settings_card(self, parent) -> None:
        card = self._card(parent)
        card.grid(row=1, column=0, sticky="ew", pady=(self.px(12), 0))
        card.columnconfigure(0, weight=1)
        body = tk.Frame(card, bg=CARD)
        body.grid(row=0, column=0, sticky="ew", padx=self.px(16), pady=(self.px(12), self.px(13)))
        body.columnconfigure(0, weight=1)

        tk.Label(body, text="输出位置", font=self.f_h3, fg=TEXT, bg=CARD).grid(row=0, column=0, sticky="w")

        out_row = tk.Frame(body, bg=CARD)
        out_row.grid(row=1, column=0, sticky="ew", pady=(self.px(7), 0))
        out_row.columnconfigure(1, weight=1)
        self.var_custom = tk.BooleanVar(value=False)
        self.var_out_dir = tk.StringVar(value="")
        self.cb_custom = CheckBox(out_row, "输出到指定目录", self.var_custom, font=self.f_body, bg=CARD, scale=self.scale, command=self._on_option_toggle)
        self.cb_custom.grid(row=0, column=0, sticky="w")
        self.entry_out = self._make_entry(out_row, self.var_out_dir, width=24)
        self.entry_out.grid(row=0, column=1, sticky="ew", padx=(self.px(10), self.px(8)), ipady=self.px(5))
        self.btn_browse = RoundedButton(out_row, "浏览…", self._pick_output_dir, style="secondary", height=32, padx=13, radius=8, font=self.f_btn, scale=self.scale, bg=CARD)
        self.btn_browse.grid(row=0, column=2, sticky="e")

        tk.Label(
            body,
            text="不勾选时，输出到每个源文件所在目录下的 PDF 子文件夹",
            font=self.f_small,
            fg=TEXT3,
            bg=CARD,
        ).grid(row=2, column=0, sticky="w", pady=(self.px(5), 0))

        opt_row = tk.Frame(body, bg=CARD)
        opt_row.grid(row=3, column=0, sticky="w", pady=(self.px(11), 0))
        self.var_overwrite = tk.BooleanVar(value=False)
        self.var_recursive = tk.BooleanVar(value=True)
        self.var_merge = tk.BooleanVar(value=True)
        self.cb_overwrite = CheckBox(opt_row, "覆盖已存在的 PDF", self.var_overwrite, font=self.f_body, bg=CARD, scale=self.scale)
        self.cb_recursive = CheckBox(opt_row, "递归子文件夹", self.var_recursive, font=self.f_body, bg=CARD, scale=self.scale)
        self.cb_merge = CheckBox(opt_row, "合并为带书签的合集", self.var_merge, font=self.f_body, bg=CARD, scale=self.scale, command=self._on_option_toggle)
        self.var_keep_bookmarks = tk.BooleanVar(value=False)
        self.cb_keep_bookmarks = CheckBox(opt_row, "保留源标题书签", self.var_keep_bookmarks, font=self.f_body, bg=CARD, scale=self.scale)
        self.cb_overwrite.pack(side="left", padx=(0, self.px(18)))
        self.cb_recursive.pack(side="left", padx=(0, self.px(18)))
        self.cb_merge.pack(side="left", padx=(0, self.px(18)))
        self.cb_keep_bookmarks.pack(side="left")

        merge_row = tk.Frame(body, bg=CARD)
        merge_row.grid(row=4, column=0, sticky="ew", pady=(self.px(9), 0))
        merge_row.columnconfigure(1, weight=1)
        tk.Label(merge_row, text="合集文件名", font=self.f_small, fg=TEXT2, bg=CARD).grid(row=0, column=0, sticky="w", padx=(0, self.px(8)))
        self.var_merge_name = tk.StringVar(value=DEFAULT_MERGE_NAME)
        self.entry_merge = self._make_entry(merge_row, self.var_merge_name, width=16)
        self.entry_merge.grid(row=0, column=1, sticky="ew", ipady=self.px(5))
        tk.Label(merge_row, text="按列表顺序，每个源文件 1 个一级书签", font=self.f_small, fg=TEXT3, bg=CARD).grid(row=0, column=2, sticky="w", padx=(self.px(10), 0))

    def _build_action_card(self, parent) -> None:
        card = self._card(parent)
        card.grid(row=0, column=0, sticky="ew")
        card.columnconfigure(0, weight=1)
        inner = tk.Frame(card, bg=CARD)
        inner.grid(row=0, column=0, sticky="ew", padx=self.px(16), pady=(self.px(16), self.px(15)))
        inner.columnconfigure(0, weight=1)

        self.btn_start = RoundedButton(inner, "开始转换", self._start, style="primary", height=46, radius=10, padx=18, font=self.f_btn_big, scale=self.scale, bg=CARD)
        self.btn_start.grid(row=0, column=0, sticky="ew")

        row = tk.Frame(inner, bg=CARD)
        row.grid(row=1, column=0, sticky="ew", pady=(self.px(10), 0))
        row.columnconfigure(0, weight=0)
        row.columnconfigure(1, weight=1)
        row.columnconfigure(2, weight=0)
        self.btn_cancel = RoundedButton(row, "取消", self._cancel, style="secondary", height=34, padx=13, radius=8, font=self.f_btn, scale=self.scale, bg=CARD)
        self.btn_open = RoundedButton(row, "打开输出文件夹", self._open_output_dir, style="secondary", height=34, padx=11, radius=8, font=self.f_btn, scale=self.scale, bg=CARD)
        self.btn_report = RoundedButton(row, "查看报告", self._open_report, style="secondary", height=34, padx=11, radius=8, font=self.f_btn, scale=self.scale, bg=CARD)
        self.btn_cancel.grid(row=0, column=0, sticky="ew", padx=(0, self.px(7)))
        self.btn_open.grid(row=0, column=1, sticky="ew", padx=(0, self.px(7)))
        self.btn_report.grid(row=0, column=2, sticky="ew")

        self.progress_canvas = tk.Canvas(inner, height=self.px(8), bg=CARD, highlightthickness=0, bd=0)
        self.progress_canvas.grid(row=2, column=0, sticky="ew", pady=(self.px(15), self.px(9)))
        self.progress_canvas.bind("<Configure>", lambda e: self._draw_progress(self._pct))

        status_row = tk.Frame(inner, bg=CARD)
        status_row.grid(row=3, column=0, sticky="ew")
        status_row.columnconfigure(0, weight=1)
        self.lbl_status = tk.Label(
            status_row, text="就绪", font=self.f_small, fg=TEXT2, bg=CARD,
            anchor="w", justify="left", wraplength=self.px(236),
        )
        self.lbl_status.grid(row=0, column=0, sticky="w")
        self.lbl_percent = tk.Label(status_row, text="0%", font=self.f_small_bold, fg=TEXT2, bg=CARD, anchor="e")
        self.lbl_percent.grid(row=0, column=1, sticky="ne", padx=(self.px(8), 0))

    def _build_result_card(self, parent) -> None:
        card = self._card(parent)
        card.grid(row=1, column=0, sticky="nsew", pady=(self.px(12), 0))
        card.columnconfigure(0, weight=1)
        card.rowconfigure(1, weight=1)
        inner = tk.Frame(card, bg=CARD)
        inner.grid(row=0, column=0, sticky="nsew", padx=self.px(16), pady=(self.px(13), self.px(12)))
        inner.columnconfigure(0, weight=1)

        title_row = tk.Frame(inner, bg=CARD)
        title_row.grid(row=0, column=0, sticky="ew")
        title_row.columnconfigure(0, weight=1)
        tk.Label(title_row, text="本次结果", font=self.f_h2, fg=TEXT, bg=CARD).grid(row=0, column=0, sticky="w")
        self.lbl_hint = tk.Label(title_row, text="尚无结果", font=self.f_small, fg=TEXT3, bg=CARD)
        self.lbl_hint.grid(row=0, column=1, sticky="e")

        tiles = tk.Frame(inner, bg=CARD)
        tiles.grid(row=1, column=0, sticky="ew", pady=(self.px(10), self.px(6)))
        self.stat_values: dict[str, tk.Label] = {}
        specs = [
            ("success", "成功", "#067647"),
            ("skipped", "跳过", "#B54708"),
            ("failed", "失败", "#B42318"),
            ("elapsed", "用时", TEXT),
        ]
        for i, (key, caption, color) in enumerate(specs):
            tiles.columnconfigure(i, weight=1, uniform="tile")
            tile = tk.Frame(tiles, bg="#F9FAFB", highlightbackground="#EDF0F3", highlightthickness=1, bd=0)
            tile.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else self.px(6), 0))
            val = tk.Label(tile, text="—", font=self.f_stat, fg=color, bg="#F9FAFB", anchor="w")
            val.pack(fill="x", padx=self.px(9), pady=(self.px(7), 0))
            tk.Label(tile, text=caption, font=self.f_caption, fg=TEXT3, bg="#F9FAFB", anchor="w").pack(fill="x", padx=self.px(9), pady=(0, self.px(6)))
            self.stat_values[key] = val

        info = tk.Frame(inner, bg=CARD)
        info.grid(row=2, column=0, sticky="ew", pady=(self.px(8), 0))
        info.columnconfigure(1, weight=1)
        tk.Label(info, text="合集", font=self.f_small, fg=TEXT3, bg=CARD).grid(row=0, column=0, sticky="nw", padx=(0, self.px(9)), pady=(self.px(1), 0))
        self.lbl_merge = tk.Label(info, text="—", font=self.f_small, fg=TEXT, bg=CARD, anchor="w", justify="left", wraplength=self.px(232))
        self.lbl_merge.grid(row=0, column=1, sticky="w")
        tk.Label(info, text="报告", font=self.f_small, fg=TEXT3, bg=CARD).grid(row=1, column=0, sticky="nw", padx=(0, self.px(9)), pady=(self.px(5), 0))
        self.lbl_report = tk.Label(info, text="—", font=self.f_small, fg=TEXT, bg=CARD, anchor="w", justify="left", wraplength=self.px(232))
        self.lbl_report.grid(row=1, column=1, sticky="w", pady=(self.px(5), 0))

        tips = (
            "· 支持 doc/docx/rtf、xls/xlsx、ppt/pptx 与常见图片\n"
            "· 调用本机 Microsoft Office 转换；源文件不会被修改\n"
            "· 添加文件夹时按「递归子文件夹」设置扫描\n"
            "· 列表顺序即书签顺序；单份 PDF 默认 0 书签（可勾选保留源标题书签）"
        )
        self.lbl_tips = tk.Label(inner, text=tips, font=self.f_tiny, fg=TEXT3, bg=CARD, justify="left", anchor="w", wraplength=self.px(286))
        self.lbl_tips.grid(row=3, column=0, sticky="sw", pady=(self.px(10), 0))
        inner.rowconfigure(3, weight=1)

    # -- 日志与底栏 -------------------------------------------------------
    def _build_log(self, parent) -> None:
        card = tk.Frame(parent, bg=LOG_BG, highlightbackground="#1E293B", highlightthickness=1, bd=0)
        card.grid(row=2, column=0, sticky="ew", pady=(self.px(12), 0))
        card.columnconfigure(0, weight=1)
        card.rowconfigure(1, weight=1)

        head = tk.Frame(card, bg=LOG_BG)
        head.grid(row=0, column=0, sticky="ew", padx=(self.px(14), self.px(10)), pady=(self.px(8), self.px(2)))
        head.columnconfigure(0, weight=1)
        tk.Label(head, text="运行日志", font=self.f_small_bold, fg="#E2E8F0", bg=LOG_BG).grid(row=0, column=0, sticky="w")
        self.btn_copy_log = RoundedButton(head, "复制日志", self._copy_log, style="ghostdark", height=26, padx=9, radius=6, font=self.f_small, scale=self.scale, bg=LOG_BG)
        self.btn_copy_log.grid(row=0, column=1, sticky="e")

        wrap = tk.Frame(card, bg=LOG_BG)
        wrap.grid(row=1, column=0, sticky="nsew")
        wrap.columnconfigure(0, weight=1)
        wrap.rowconfigure(0, weight=1)
        self.log_text = tk.Text(
            wrap,
            height=7,
            bg=LOG_BG,
            fg=LOG_FG,
            insertbackground=LOG_FG,
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=self.f_log,
            wrap="word",
            padx=self.px(14),
            pady=self.px(2),
            state="disabled",
            cursor="arrow",
            selectbackground="#334155",
            selectforeground="#FFFFFF",
            spacing1=self.px(1),
            spacing3=self.px(2),
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")
        self.log_sb = ttk.Scrollbar(wrap, orient="vertical", command=self.log_text.yview, style="Log.Vertical.TScrollbar")
        self.log_sb.grid(row=0, column=1, sticky="ns", padx=(0, self.px(3)), pady=(0, self.px(6)))
        self.log_text.configure(yscrollcommand=self.log_sb.set)
        for tag, color in LOG_COLORS.items():
            self.log_text.tag_configure(tag, foreground=color)

    def _build_footer(self, parent) -> None:
        footer = tk.Frame(parent, bg=BG)
        footer.grid(row=3, column=0, sticky="ew", pady=(self.px(9), 0))
        footer.columnconfigure(0, weight=1)
        tk.Label(
            footer,
            text="本机离线运行 · 不修改源文件 · Word / Excel / PowerPoint 由本机 Microsoft Office 导出",
            font=self.f_tiny,
            fg=TEXT3,
            bg=BG,
        ).grid(row=0, column=0, sticky="w")
        link = tk.Label(footer, text="使用说明", font=self.f_tiny, fg=ACCENT, bg=BG, cursor="hand2")
        link.grid(row=0, column=1, sticky="e", padx=(0, self.px(10)))
        link.bind("<Button-1>", lambda e: self._open_readme())
        link.bind("<Enter>", lambda e: link.configure(fg="#115EA3"))
        link.bind("<Leave>", lambda e: link.configure(fg=ACCENT))
        tk.Label(footer, text=f"v{APP_VERSION}", font=self.f_tiny, fg=TEXT3, bg=BG).grid(row=0, column=2, sticky="e")

    def _bind_keys(self) -> None:
        self.root.bind("<Control-Return>", self._on_ctrl_enter)
        self.root.bind("<Control-r>", self._on_ctrl_enter)

    def _on_ctrl_enter(self, _event=None):
        if not self.running:
            self._start()
        return "break"

    # ------------------------------------------------------------------
    # 日志
    # ------------------------------------------------------------------
    def _set_progress(self, pct: float) -> None:
        self._pct = max(0.0, min(100.0, float(pct)))
        self._draw_progress(self._pct)
        try:
            self.lbl_percent.configure(text=f"{int(round(self._pct))}%")
        except tk.TclError:
            pass

    def _draw_progress(self, pct: float) -> None:
        c = self.progress_canvas
        try:
            c.delete("all")
            w = c.winfo_width()
            h = c.winfo_height()
            if w <= 2 or h <= 2:
                return
            r = h / 2.0
            draw_round_rect(c, 0, 0, w, h, r, fill="#E9EDF2", outline="")
            if pct > 0:
                fw = max(h, w * pct / 100.0)
                fw = min(w, fw)
                draw_round_rect(c, 0, 0, fw, h, min(r, fw / 2.0), fill=ACCENT, outline="")
        except tk.TclError:
            pass

    def _set_status(self, text: str) -> None:
        try:
            self.lbl_status.configure(text=text)
        except tk.TclError:
            pass

    def _set_hint(self, text: str, color: str) -> None:
        try:
            self.lbl_hint.configure(text=text, fg=color)
        except tk.TclError:
            pass

    def _log(self, message: str, level: str = "info") -> None:
        level = level if level in LOG_COLORS else "info"
        ts = datetime.now().strftime("%H:%M:%S")
        try:
            self.log_text.configure(state="normal")
            self.log_text.insert("end", ts + "  ", ("dim",))
            self.log_text.insert("end", message + "\n", (level,))
            self.log_text.configure(state="disabled")
            self.log_text.see("end")
        except tk.TclError:
            pass

    def _log_clear(self) -> None:
        try:
            self.log_text.configure(state="normal")
            self.log_text.delete("1.0", "end")
            self.log_text.configure(state="disabled")
        except tk.TclError:
            pass

    def _copy_log(self) -> None:
        try:
            content = self.log_text.get("1.0", "end-1c")
        except tk.TclError:
            return
        try:
            self.root.clipboard_clear()
            self.root.clipboard_append(content)
            self.root.update_idletasks()
        except tk.TclError:
            pass
        self.btn_copy_log.set_text("已复制")
        if self._copy_reset_id is not None:
            try:
                self.root.after_cancel(self._copy_reset_id)
            except Exception:
                pass
        self._copy_reset_id = self.root.after(1400, lambda: self.btn_copy_log.set_text("复制日志"))

    # ------------------------------------------------------------------
    # 列表管理
    # ------------------------------------------------------------------
    def _row_for(self, path: Path) -> dict:
        try:
            size = _human_size(path.stat().st_size)
        except OSError:
            size = "-"
        return {
            "path": path,
            "cat": category_for(path),
            "status": STATUS_PENDING,
            "pages": None,
            "size": size,
            "out": "",
            "error": "",
        }

    def _add_paths(self, paths) -> tuple[int, int, int]:
        """把路径加入列表（去重、忽略不支持的格式），返回 (新增, 重复, 忽略)。"""
        existing = {os.path.normcase(os.path.abspath(str(p))) for p in self.files}
        added = dup = ignored = 0
        ignored_names: list[str] = []
        for raw in paths:
            p = Path(os.path.abspath(str(raw)))
            try:
                if not p.is_file():
                    continue
            except OSError:
                continue
            key = os.path.normcase(str(p))
            if key in existing:
                dup += 1
                continue
            cat = category_for(p)
            if cat == "unsupported":
                ignored += 1
                ignored_names.append(p.name)
                continue
            existing.add(key)
            self.files.append(p)
            self.rows.append(self._row_for(p))
            added += 1
        if added:
            self._rebuild_tree()
        if ignored:
            names = "、".join(ignored_names[:3]) + (" 等" if len(ignored_names) > 3 else "")
            self._log(f"已忽略 {ignored} 个不支持的文件：{names}（支持：{supported_formats_text()}）", "warn")
        return added, dup, ignored

    def _add_files(self) -> None:
        if self.running:
            return
        patterns = " ".join("*" + e for e in core.ALL_EXTS)
        result = filedialog.askopenfilenames(
            parent=self.root,
            title="选择要转换的文件（可多选）",
            filetypes=[
                ("支持的文档与图片", patterns),
                ("Word 文档", "*.doc *.docx *.docm *.dot *.dotx *.rtf"),
                ("Excel 表格", "*.xls *.xlsx *.xlsm"),
                ("PowerPoint 演示", "*.ppt *.pptx *.pptm"),
                ("图片", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.webp *.gif"),
                ("所有文件", "*.*"),
            ],
        )
        if not result:
            return
        added, dup, ignored = self._add_paths(result)
        parts: list[str] = []
        if added:
            parts.append(f"已添加 {added} 个文件")
        if dup:
            parts.append(f"跳过重复 {dup} 个")
        if not parts:
            parts.append("没有可添加的新文件")
        self._log("；".join(parts), "info" if added else "warn")
        self._refresh_idle_ui()

    def _add_folder(self) -> None:
        if self.running:
            return
        folder = filedialog.askdirectory(parent=self.root, title="选择要扫描的文件夹", mustexist=True)
        if not folder:
            return
        recursive = bool(self.var_recursive.get())
        scan = collect_inputs([folder], recursive=recursive)
        if not scan.paths:
            self._log(f"文件夹中没有找到支持的文件：{folder}（递归子文件夹：{'开' if recursive else '关'}）", "warn")
            messagebox.showinfo(
                "没有找到可转换的文件",
                "该文件夹中没有找到支持的文件。\n\n"
                f"支持格式：{supported_formats_text()}\n"
                f"递归子文件夹：{'开' if recursive else '关'}（可在选项区勾选后再添加）",
                parent=self.root,
            )
            return
        added, dup, ignored = self._add_paths(scan.paths)
        msg = f"已从文件夹添加 {added} 个文件（{Path(folder).name}）"
        if dup:
            msg += f"，跳过重复 {dup} 个"
        self._log(msg, "info" if added else "warn")
        self._refresh_idle_ui()

    def _remove_selected(self) -> None:
        if self.running:
            return
        sel = self.tree.selection()
        if not sel:
            return
        idxs = sorted({int(s[1:]) for s in sel if s.startswith("r") and s[1:].isdigit()}, reverse=True)
        if not idxs:
            return
        for i in idxs:
            if 0 <= i < len(self.files):
                del self.files[i]
                del self.rows[i]
        self._rebuild_tree()
        self._log(f"已从列表移除 {len(idxs)} 个文件（不会删除磁盘上的文件）", "info")
        self._refresh_idle_ui()

    def _clear(self) -> None:
        if self.running:
            return
        if not self.files:
            return
        n = len(self.files)
        self.files.clear()
        self.rows.clear()
        self._rebuild_tree()
        self._log(f"已清空列表（共移除 {n} 个文件，不会删除磁盘上的文件）", "info")
        self._refresh_idle_ui()

    def _rebuild_tree(self) -> None:
        try:
            self.tree.delete(*self.tree.get_children())
        except tk.TclError:
            return
        for i, row in enumerate(self.rows):
            self._insert_row(i)
        self._refresh_count()
        self._toggle_empty()

    def _insert_row(self, i: int) -> None:
        row = self.rows[i]
        status = row.get("status", STATUS_PENDING)
        try:
            self.tree.insert(
                "",
                "end",
                iid=f"r{i}",
                values=(
                    f"{i + 1:02d}",
                    row["path"].name,
                    CATEGORY_LABELS.get(row["cat"], row["cat"]),
                    row["size"],
                    STATUS_TEXT.get(status, status),
                ),
                tags=("st_" + status,),
            )
        except tk.TclError:
            pass

    def _update_row(self, idx: int) -> None:
        if not (0 <= idx < len(self.rows)):
            return
        iid = f"r{idx}"
        try:
            if not self.tree.exists(iid):
                return
            row = self.rows[idx]
            status = row["status"]
            self.tree.item(
                iid,
                values=(
                    f"{idx + 1:02d}",
                    row["path"].name,
                    CATEGORY_LABELS.get(row["cat"], row["cat"]),
                    row["size"],
                    STATUS_TEXT.get(status, status),
                ),
                tags=("st_" + status,),
            )
        except tk.TclError:
            pass

    def _refresh_count(self) -> None:
        n = len(self.files)
        self.count_pill.set(f"{n} 个文件")
        try:
            self.count_pill.pack_configure(padx=(self.px(9), 0))
        except tk.TclError:
            pass

    def _toggle_empty(self) -> None:
        try:
            if self.files:
                self.empty_overlay.place_forget()
            else:
                self.empty_overlay.place(relx=0.5, rely=0.52, anchor="center")
                self.empty_overlay.lift()
        except tk.TclError:
            pass

    def _refresh_idle_ui(self) -> None:
        if self.running:
            return
        n = len(self.files)
        if n:
            self._set_status(f"就绪 · 共 {n} 个文件，点击「开始转换」")
        else:
            self._set_status("就绪")

    # ------------------------------------------------------------------
    # 选项联动与控件状态
    # ------------------------------------------------------------------
    def _on_option_toggle(self) -> None:
        self._sync_controls()

    def _sync_controls(self) -> None:
        running = self.running
        for b in (self.btn_add_file, self.btn_add_dir, self.btn_remove, self.btn_clear):
            b.set_enabled(not running)
        self.btn_start.set_enabled(not running)
        self.btn_cancel.set_enabled(running)
        self.btn_open.set_enabled((not running) and bool(self.last_out_dir and Path(self.last_out_dir).exists()))
        self.btn_report.set_enabled((not running) and bool(self.report_path and Path(self.report_path).exists()))
        for cb in (self.cb_custom, self.cb_overwrite, self.cb_recursive, self.cb_merge, self.cb_keep_bookmarks):
            cb.set_enabled(not running)
        custom = bool(self.var_custom.get()) and not running
        merge = bool(self.var_merge.get()) and not running
        try:
            self.entry_out.configure(state="normal" if custom else "disabled")
            self.entry_merge.configure(state="normal" if merge else "disabled")
        except tk.TclError:
            pass
        self.btn_browse.set_enabled(custom)

    def _pick_output_dir(self) -> None:
        initial = self.var_out_dir.get().strip() or (str(self.last_out_dir) if self.last_out_dir else str(Path.home()))
        try:
            folder = filedialog.askdirectory(parent=self.root, title="选择输出目录", initialdir=initial, mustexist=False)
        except Exception:
            folder = None
        if folder:
            self.var_out_dir.set(folder)
            self.var_custom.set(True)
            self._sync_controls()

    # ------------------------------------------------------------------
    # 开始 / 取消 / 事件循环
    # ------------------------------------------------------------------
    def _start(self) -> None:
        if self.running:
            return
        if not self.files:
            messagebox.showinfo("提示", "请先添加要转换的文件或文件夹。", parent=self.root)
            return
        custom = bool(self.var_custom.get())
        out_dir: str | None = None
        if custom:
            out_dir = self.var_out_dir.get().strip().strip('"')
            if not out_dir:
                messagebox.showwarning("输出目录", "已勾选「输出到指定目录」，请填写或选择一个输出目录。", parent=self.root)
                try:
                    self.entry_out.focus_set()
                except tk.TclError:
                    pass
                return
            try:
                p = Path(os.path.abspath(out_dir))
                if p.exists() and p.is_file():
                    messagebox.showwarning("输出目录", f"输出位置是一个已存在的文件，不是文件夹：\n{p}\n\n请重新选择输出目录。", parent=self.root)
                    return
            except OSError:
                pass
        merge = bool(self.var_merge.get())
        merge_name = normalize_pdf_name(self.var_merge_name.get(), DEFAULT_MERGE_NAME)
        try:
            if self.var_merge_name.get().strip() != Path(merge_name).stem:
                self.var_merge_name.set(Path(merge_name).stem)
        except Exception:
            pass

        inputs = [str(p) for p in self.files]
        # 重置状态
        self.running = True
        self._closing = False
        self._thread_done = False
        self._processed = 0
        self._total = len(inputs)
        self._merge_planned = merge
        self._pct = 0.0
        self.result = None
        self.last_out_dir = None
        self.report_path = None
        self.cancel_event = threading.Event()
        for row in self.rows:
            row["status"] = STATUS_PENDING
            row["pages"] = None
            row["out"] = ""
            row["error"] = ""
        self._rebuild_tree()
        self._reset_result_ui()
        self._set_progress(0.0)
        self._set_status("正在准备转换…")
        self._log_clear()
        self._log(f"开始转换：{len(inputs)} 个文件" + ("（转换后合并为带书签的合集）" if merge else ""), "accent")
        self.btn_start.set_text("转换中…")
        self._sync_controls()
        self._poll_id = self.root.after(60, self._poll)

        self.worker = threading.Thread(
            target=self._worker,
            args=(
                inputs,
                out_dir,
                bool(self.var_recursive.get()),
                bool(self.var_overwrite.get()),
                merge,
                merge_name,
                bool(self.var_keep_bookmarks.get()),
            ),
            daemon=True,
            name="batch-convert",
        )
        self.worker.start()

    def _worker(self, inputs, out_dir, recursive, overwrite, merge, merge_name, keep_bookmarks) -> None:
        try:
            result = convert_batch(
                inputs,
                output_dir=out_dir,
                recursive=recursive,
                overwrite=overwrite,
                merge=merge,
                merge_name=merge_name,
                keep_bookmarks=keep_bookmarks,
                formats=None,
                report="auto",
                on_event=self.queue.put,
                cancel_event=self.cancel_event,
            )
            self.queue.put({"type": "_result", "result": result})
        except Exception as exc:
            self.queue.put({"type": "_fatal", "error": f"{type(exc).__name__}: {exc}", "trace": traceback.format_exc()})
        finally:
            self.queue.put({"type": "_thread_done"})

    def _poll(self) -> None:
        poll_id = None
        try:
            while True:
                ev = self.queue.get_nowait()
                self._handle_event(ev)
        except queue.Empty:
            pass
        except Exception:
            self._log("界面处理事件时出错：" + traceback.format_exc(limit=2).replace("\n", " "), "error")
        if self.running or not self._thread_done:
            try:
                poll_id = self.root.after(60, self._poll)
            except tk.TclError:
                poll_id = None
        self._poll_id = poll_id

    def _handle_event(self, ev: dict) -> None:
        et = ev.get("type")
        if et == "log":
            level = ev.get("level", "info")
            self._log(ev.get("message", ""), level if level in ("ok", "warn", "error") else "info")
        elif et == "plan":
            self._total = int(ev.get("total", self._total) or self._total)
            for item in ev.get("items", []):
                i = int(item.get("index", -1))
                if 0 <= i < len(self.rows):
                    self.rows[i]["out"] = item.get("out", "")
            self._set_status(f"正在准备转换（共 {self._total} 个文件）…")
        elif et == "file_start":
            i = int(ev.get("index", -1))
            if 0 <= i < len(self.rows):
                self.rows[i]["status"] = STATUS_RUNNING
                self._update_row(i)
                try:
                    self.tree.see(f"r{i}")
                except tk.TclError:
                    pass
            name = Path(ev.get("src", "")).name
            self._set_status(f"正在转换 {i + 1}/{self._total}：{name}")
            scale_max = 95.0 if self._merge_planned else 100.0
            self._set_progress(self._processed / self._total * scale_max if self._total else 0.0)
        elif et == "file_done":
            i = int(ev.get("index", -1))
            if 0 <= i < len(self.rows):
                row = self.rows[i]
                row["status"] = ev.get("status", STATUS_FAILED)
                row["pages"] = ev.get("pages")
                row["out"] = ev.get("out", "")
                row["error"] = ev.get("error", "")
                self._update_row(i)
            self._processed += 1
            scale_max = 95.0 if self._merge_planned else 100.0
            self._set_progress(self._processed / self._total * scale_max if self._total else 0.0)
        elif et == "merge_start":
            self._set_status(f"正在合并合集：{ev.get('name', '')} …")
            self._set_progress(max(self._pct, 96.0))
        elif et == "merge_done":
            if ev.get("ok"):
                self._set_status("正在生成转换报告…")
                self._set_progress(max(self._pct, 98.0))
        elif et == "report":
            path = ev.get("path") or ""
            err = ev.get("error") or ""
            if path:
                self.report_path = Path(path)
                try:
                    self.lbl_report.configure(text=Path(path).name)
                except tk.TclError:
                    pass
            elif err:
                try:
                    self.lbl_report.configure(text="未生成：" + err)
                except tk.TclError:
                    pass
        elif et == "done":
            self._on_done(ev.get("result"))
        elif et == "cancelled":
            pass
        elif et == "fatal":
            self._log("致命错误：" + str(ev.get("error", "")), "error")
        elif et == "_result":
            if self.result is None:
                self.result = ev.get("result")
        elif et == "_fatal":
            self._log("转换线程异常：" + str(ev.get("error", "")), "error")
            trace = ev.get("trace") or ""
            if trace:
                for line in trace.strip().splitlines()[-6:]:
                    self._log("    " + line, "dim")
            self._finalize_unexpected(str(ev.get("error", "")))
        elif et == "_thread_done":
            self._thread_done = True
            if self.running:
                self._finalize_unexpected("转换线程已结束但没有返回结果")
            elif self._closing:
                self._try_close()

    # -- 完成处理 ---------------------------------------------------------
    def _reset_result_ui(self) -> None:
        for key in ("success", "skipped", "failed", "elapsed"):
            try:
                self.stat_values[key].configure(text="—")
            except (tk.TclError, KeyError):
                pass
        for lbl in (self.lbl_merge, self.lbl_report):
            try:
                lbl.configure(text="—")
            except tk.TclError:
                pass
        self._set_hint("转换中…", "#0F6CBD")

    def _on_done(self, result: BatchResult) -> None:
        self.result = result
        self.running = False
        try:
            self.btn_start.set_text("开始转换")
        except tk.TclError:
            pass
        self.last_out_dir = result.open_dir
        self.report_path = result.report_path
        total = len(result.tasks)
        processed = result.processed_count
        if result.fatal_error:
            self._set_progress(0.0)
            self._set_status("无法开始：" + result.fatal_error)
            self._set_hint("无法开始", "#B42318")
        elif result.cancelled:
            self._set_progress(processed / total * 100.0 if total else 0.0)
            self._set_status(f"已取消：已处理 {processed}/{total} 个文件，未处理 {result.cancelled_count} 个")
            self._set_hint("已取消", "#B54708")
        elif result.has_failure:
            self._set_progress(100.0)
            text = f"完成，但有 {result.failed_count} 个文件失败"
            if result.merge_error:
                text += "；合集未生成"
            if result.report_error:
                text += "；报告未写入"
            self._set_status(text)
            self._set_hint("部分失败", "#B42318")
        else:
            self._set_progress(100.0)
            if result.skipped_count:
                self._set_status(f"全部完成：成功 {result.success_count} 个，跳过 {result.skipped_count} 个（目标已存在）")
            else:
                self._set_status(f"全部完成：共 {total} 个文件，{result.total_pages} 页")
            self._set_hint("全部完成", "#067647")

        self.stat_values["success"].configure(text=str(result.success_count))
        self.stat_values["skipped"].configure(text=str(result.skipped_count))
        self.stat_values["failed"].configure(text=str(result.failed_count))
        self.stat_values["elapsed"].configure(text=_compact_duration(result.elapsed))

        if not result.merge_requested:
            merge_txt = "未勾选合并"
        elif result.merged is not None:
            m = result.merged
            if m.skipped:
                merge_txt = f"{m.path.name}（已存在，未覆盖；{m.pages} 页 · {m.bookmarks} 个书签）"
            else:
                merge_txt = f"{m.path.name}（{m.pages} 页 · {m.bookmarks} 个书签）"
        elif result.merge_error:
            merge_txt = "未生成：" + result.merge_error
        else:
            merge_txt = "未生成"
        self.lbl_merge.configure(text=merge_txt)

        if result.report_path is not None:
            self.lbl_report.configure(text=result.report_path.name)
        elif result.report_error:
            self.lbl_report.configure(text="未生成：" + result.report_error)
        else:
            self.lbl_report.configure(text="未生成")

        if self.last_out_dir is not None:
            self._log(f"输出位置：{self.last_out_dir}", "dim")
        if result.failed_count:
            self._log("提示：双击列表中「失败」的行可查看失败原因；完整明细见转换报告。", "dim")
        self._sync_controls()
        if self._closing:
            self._try_close()
        if self._smoke and self._smoke.get("run"):
            self.root.after(750, self._smoke_finish)

    def _finalize_unexpected(self, message: str) -> None:
        self.running = False
        try:
            self.btn_start.set_text("开始转换")
        except tk.TclError:
            pass
        self._set_status("转换异常中止：" + message[:120])
        self._set_hint("异常中止", "#B42318")
        self._sync_controls()
        if self._closing:
            self._try_close()
        if self._smoke and self._smoke.get("run"):
            self.root.after(750, self._smoke_finish)

    # ------------------------------------------------------------------
    # 取消 / 退出
    # ------------------------------------------------------------------
    def _cancel(self) -> None:
        if not self.running or self.cancel_event is None:
            return
        self.cancel_event.set()
        try:
            self.btn_cancel.set_enabled(False)
            self.btn_start.set_text("正在取消…")
        except tk.TclError:
            pass
        self._set_status("正在取消：等待当前文件完成后停止…")
        self._log("已请求取消：当前文件完成后停止（未处理的文件标记为已取消，不生成合集）。", "warn")

    def _on_close(self) -> None:
        if not self.running:
            self.root.destroy()
            return
        if self._closing:
            return
        if not messagebox.askyesno(
            "退出",
            "转换仍在进行中。\n\n确定要取消转换并退出吗？（会等待当前文件处理完、清理 Office 进程后退出）",
            parent=self.root,
        ):
            return
        self._closing = True
        self._cancel()
        self._set_status("正在取消并退出，请稍候…")
        self._try_close()

    def _try_close(self) -> None:
        if not self._closing:
            return
        if self.worker is not None and self.worker.is_alive():
            try:
                self.root.after(120, self._try_close)
            except tk.TclError:
                pass
            return
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    # ------------------------------------------------------------------
    # 打开目录 / 报告 / 说明
    # ------------------------------------------------------------------
    def _open_output_dir(self) -> None:
        d = self.last_out_dir
        if d is not None and Path(d).exists():
            try:
                os.startfile(str(d))
            except Exception as exc:
                self._log(f"无法打开输出文件夹：{exc}", "error")
                messagebox.showwarning("无法打开", f"无法打开输出文件夹：\n{d}\n\n{exc}", parent=self.root)
        else:
            messagebox.showinfo("提示", "还没有可打开的输出文件夹，请先完成一次转换。", parent=self.root)

    def _open_report(self) -> None:
        p = self.report_path
        if p is not None and Path(p).exists():
            try:
                os.startfile(str(p))
            except Exception as exc:
                self._log(f"无法打开转换报告：{exc}", "error")
                messagebox.showwarning("无法打开", f"无法打开转换报告：\n{p}\n\n{exc}", parent=self.root)
        else:
            messagebox.showinfo("提示", "本次尚未生成转换报告。", parent=self.root)

    def _open_readme(self) -> None:
        candidates: list[Path] = []
        if getattr(sys, "frozen", False):
            exe_dir = Path(sys.executable).resolve().parent
            candidates += [exe_dir / "README.md", exe_dir.parent / "README.md"]
        here = Path(__file__).resolve().parent
        candidates += [here.parent / "README.md", here.parent.parent / "README.md", Path.cwd() / "README.md"]
        for c in candidates:
            try:
                if c.exists():
                    os.startfile(str(c))
                    return
            except Exception:
                continue
        messagebox.showinfo(
            "使用说明",
            "未找到 README.md。\n\n请查看软件目录中的 README.md（源码目录 04-脚本/批量格式转换器/README.md）。",
            parent=self.root,
        )

    def _on_tree_double_click(self, event) -> None:
        try:
            iid = self.tree.identify_row(event.y)
        except tk.TclError:
            return
        if not iid or not iid.startswith("r") or not iid[1:].isdigit():
            return
        i = int(iid[1:])
        if not (0 <= i < len(self.rows)):
            return
        row = self.rows[i]
        status = row.get("status")
        if status == STATUS_FAILED:
            messagebox.showinfo("失败原因", f"{row['path'].name}\n\n{row['error'] or '未知错误'}", parent=self.root)
        elif status in (STATUS_SUCCESS, STATUS_SKIPPED):
            self._open_output_dir()

    # ------------------------------------------------------------------
    # 冒烟测试辅助（--smoke-test）
    # ------------------------------------------------------------------
    def _screenshot(self, path: str):
        try:
            from PIL import ImageGrab
            self.root.update_idletasks()
            self.root.update()
            time.sleep(0.15)
            x = self.root.winfo_rootx()
            y = self.root.winfo_rooty()
            w = self.root.winfo_width()
            h = self.root.winfo_height()
            img = ImageGrab.grab(bbox=(x, y, x + w, y + h), all_screens=True)
            img.save(path)
            return path
        except Exception:
            try:
                self._log("截图失败：" + traceback.format_exc(limit=1).replace("\n", " "), "warn")
            except Exception:
                pass
            return None

    def _smoke_begin(self) -> None:
        cfg = self._smoke or {}
        try:
            paths: list[Path] = []
            for raw in cfg.get("inputs", []):
                p = Path(raw)
                if p.is_dir():
                    paths.extend(collect_inputs([str(p)], recursive=True).paths)
                elif p.exists():
                    paths.append(p)
            if cfg.get("no_merge"):
                self.var_merge.set(False)
            if cfg.get("output"):
                self.var_custom.set(True)
                self.var_out_dir.set(cfg["output"])
            if cfg.get("overwrite"):
                self.var_overwrite.set(True)
            self._add_paths(paths)
            self._sync_controls()
        except Exception:
            self._log("冒烟初始化异常：" + traceback.format_exc(limit=2).replace("\n", " "), "error")
        if cfg.get("run"):
            self.root.after(400, self._start)
        else:
            self.root.after(900, self._smoke_finish)

    def _smoke_finish(self) -> None:
        if self._smoke_finished:
            return
        self._smoke_finished = True
        shot = self._screenshot(self._smoke.get("shot", "smoke.png"))
        try:
            print("SMOKE_OK", shot if shot else "SCREENSHOT_FAILED", flush=True)
        except Exception:
            pass
        try:
            self.root.after(180, self.root.destroy)
        except tk.TclError:
            pass


def main(argv=None) -> int:
    """GUI 入口；附带隐藏的冒烟测试参数（--smoke-test 等），普通用户无需关心。"""
    argv = list(sys.argv[1:] if argv is None else argv)
    smoke = None
    if "--smoke-test" in argv:
        i = argv.index("--smoke-test")
        shot = argv[i + 1] if i + 1 < len(argv) and not argv[i + 1].startswith("--") else "smoke.png"
        smoke = {
            "shot": shot,
            "run": "--smoke-run" in argv,
            "inputs": [],
            "output": None,
            "no_merge": "--smoke-no-merge" in argv,
            "overwrite": "--smoke-overwrite" in argv,
        }
        j = 0
        while j < len(argv):
            a = argv[j]
            if a == "--smoke-input" and j + 1 < len(argv):
                smoke["inputs"].append(argv[j + 1])
                j += 2
                continue
            if a == "--smoke-output" and j + 1 < len(argv):
                smoke["output"] = argv[j + 1]
                j += 2
                continue
            j += 1
    enable_dpi_awareness()
    root = tk.Tk()
    App(root, smoke=smoke)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
