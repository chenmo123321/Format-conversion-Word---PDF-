# -*- coding: utf-8 -*-
"""轻量自绘控件：圆角按钮、状态胶囊、复选框（纯 tkinter / Canvas，无第三方 UI 依赖）。

自行绘制圆角的好处：不依赖系统主题（tkinter 默认按钮/复选框在 Windows 上较粗糙），
在 100% / 125% / 150% 缩放下保持一致外观。所有尺寸参数均以“逻辑像素”传入，
由 scale 统一换算为物理像素；字体使用磅值（Tk 自动按 DPI 缩放）。
"""
from __future__ import annotations

import tkinter as tk
from tkinter import font as tkfont

# 调色板（Fluent 风格浅色）
BG = "#F3F4F6"
CARD = "#FFFFFF"
BORDER = "#E4E7EC"
TEXT = "#101828"
TEXT2 = "#475467"
TEXT3 = "#667085"
ACCENT = "#0F6CBD"
ACCENT_HOVER = "#115EA3"
ACCENT_PRESS = "#0C3B5E"


def rounded_rect_points(x1: float, y1: float, x2: float, y2: float, r: float):
    """返回用于 create_polygon(smooth=True) 的圆角矩形顶点。"""
    r = max(0.0, min(r, (x2 - x1) / 2.0, (y2 - y1) / 2.0))
    if r <= 0:
        return [x1, y1, x2, y1, x2, y2, x1, y2]
    return [
        x1 + r, y1,
        x2 - r, y1,
        x2, y1,
        x2, y1 + r,
        x2, y2 - r,
        x2, y2,
        x2 - r, y2,
        x1 + r, y2,
        x1, y2,
        x1, y2 - r,
        x1, y1 + r,
        x1, y1,
    ]


def draw_round_rect(canvas: tk.Canvas, x1, y1, x2, y2, r, fill, outline="", width=1, tags=None):
    pts = rounded_rect_points(x1, y1, x2, y2, r)
    kwargs = dict(fill=fill, outline=outline, width=width, smooth=True, splinesteps=24)
    if tags:
        kwargs["tags"] = tags
    return canvas.create_polygon(pts, **kwargs)


class RoundedButton(tk.Canvas):
    """圆角按钮：支持 primary / secondary / soft / ghost / dark 风格、禁用态、悬停/按下/焦点态。

    用法：
        btn = RoundedButton(parent, "开始转换", command=fn, style="primary", height=44,
                            font=font_obj, scale=scale, bg=parent_bg)
        btn.pack(fill="x")
    宽度不传时按文字自适应；传入 width（逻辑像素）则固定宽度，并随 <Configure> 自适应拉伸。
    """

    STYLES = {
        "primary": dict(
            bg="#0F6CBD", hover="#115EA3", press="#0C3B5E", fg="#FFFFFF", border="",
            disabled_bg="#B9D3EE", disabled_fg="#FFFFFF", disabled_border="",
        ),
        "secondary": dict(
            bg="#FFFFFF", hover="#F2F4F7", press="#E4E7EC", fg="#1D2939", border="#D0D5DD",
            disabled_bg="#FFFFFF", disabled_fg="#98A2B3", disabled_border="#E4E7EC",
        ),
        "soft": dict(
            bg="#EAF3FF", hover="#DCEBFF", press="#C9E0FF", fg="#0B5CAB", border="",
            disabled_bg="#F2F4F7", disabled_fg="#98A2B3", disabled_border="",
        ),
        "ghost": dict(
            bg="#FFFFFF", hover="#F2F4F7", press="#E4E7EC", fg="#344054", border="",
            disabled_bg="#FFFFFF", disabled_fg="#98A2B3", disabled_border="",
        ),
        "ghostdark": dict(
            bg="#0F172A", hover="#1E293B", press="#334155", fg="#CBD5E1", border="",
            disabled_bg="#0F172A", disabled_fg="#475569", disabled_border="",
        ),
    }

    def __init__(
        self,
        master,
        text: str = "",
        command=None,
        *,
        style: str = "primary",
        height: float = 36,
        width=None,
        font=None,
        radius: float = 8,
        padx: float = 16,
        scale: float = 1.0,
        bg: str = CARD,
        tooltip: str = "",
    ):
        self.scale = float(scale)
        self.text = text
        self.command = command
        self.style_name = style if style in self.STYLES else "primary"
        self.bg_color = bg
        self._h = max(1, int(round(height * self.scale)))
        self._r = radius * self.scale
        self._padx = padx * self.scale
        self._fixed_w = int(round(width * self.scale)) if width is not None else None
        self._font = font if font is not None else tkfont.nametofont("TkDefaultFont")
        self._enabled = True
        self._hover = False
        self._pressed = False
        self._focused = False
        self._tooltip = tooltip

        if self._fixed_w is not None:
            w = self._fixed_w
        else:
            w = int(self._font.measure(text)) + int(self._padx * 2) + 2
        super().__init__(
            master,
            width=max(1, w),
            height=self._h,
            bg=bg,
            highlightthickness=0,
            bd=0,
            cursor="hand2",
            takefocus=1,
        )
        self.bind("<Configure>", self._on_configure)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<FocusIn>", self._on_focus_in)
        self.bind("<FocusOut>", self._on_focus_out)
        self.bind("<KeyPress-Return>", self._on_key)
        self.bind("<KeyPress-space>", self._on_key)
        self._redraw()

    # -- 公共接口 ---------------------------------------------------------
    def set_enabled(self, enabled: bool) -> None:
        enabled = bool(enabled)
        if self._enabled == enabled:
            return
        self._enabled = enabled
        self._hover = False
        self._pressed = False
        try:
            self.configure(cursor="hand2" if enabled else "arrow", takefocus=1 if enabled else 0)
        except tk.TclError:
            pass
        self._redraw()

    @property
    def enabled(self) -> bool:
        return self._enabled

    def set_text(self, text: str) -> None:
        if text == self.text:
            return
        self.text = text
        if self._fixed_w is None:
            w = int(self._font.measure(text)) + int(self._padx * 2) + 2
            try:
                self.configure(width=max(1, w))
            except tk.TclError:
                pass
        self._redraw()

    def set_style(self, style: str) -> None:
        self.style_name = style if style in self.STYLES else "primary"
        self._redraw()

    # -- 事件 -------------------------------------------------------------
    def _on_configure(self, event) -> None:
        self._redraw(event.width, event.height)

    def _on_enter(self, _event=None) -> None:
        if self._enabled:
            self._hover = True
            self._redraw()

    def _on_leave(self, _event=None) -> None:
        self._hover = False
        self._pressed = False
        self._redraw()

    def _on_press(self, event) -> None:
        if not self._enabled:
            return
        self._pressed = True
        try:
            self.focus_set()
        except tk.TclError:
            pass
        self._redraw()

    def _on_release(self, event) -> None:
        if not self._enabled:
            return
        was_pressed = self._pressed
        self._pressed = False
        inside = 0 <= event.x <= self.winfo_width() and 0 <= event.y <= self.winfo_height()
        self._hover = inside
        self._redraw()
        if was_pressed and inside and self.command is not None:
            try:
                self.command()
            except Exception:
                pass

    def _on_focus_in(self, _event=None) -> None:
        self._focused = True
        self._redraw()

    def _on_focus_out(self, _event=None) -> None:
        self._focused = False
        self._pressed = False
        self._redraw()

    def _on_key(self, _event=None):
        if self._enabled and self.command is not None:
            try:
                self.command()
            except Exception:
                pass
        return "break"

    # -- 绘制 -------------------------------------------------------------
    def _redraw(self, width=None, height=None) -> None:
        try:
            self.delete("all")
        except tk.TclError:
            return
        # 关键：非 <Configure> 触发的重绘必须使用控件“实际”宽高（可能已被 grid/pack 拉伸），
        # 否则会按自然宽度绘制，出现“按钮在宽格子里只画一小块”的问题。
        if width is None:
            try:
                cur_w = int(self.winfo_width())
            except tk.TclError:
                cur_w = 0
            width = cur_w if cur_w > 1 else (self._fixed_w or int(self.cget("width")))
        if height is None:
            try:
                cur_h = int(self.winfo_height())
            except tk.TclError:
                cur_h = 0
            height = cur_h if cur_h > 1 else self._h
        w = int(width)
        h = int(height)
        if w <= 0 or h <= 0:
            return
        st = self.STYLES[self.style_name]
        if not self._enabled:
            fill, fg, border = st["disabled_bg"], st["disabled_fg"], st["disabled_border"]
        else:
            fill = st["bg"]
            if self._pressed:
                fill = st["press"]
            elif self._hover:
                fill = st["hover"]
            fg = st["fg"]
            border = st["border"]
        inset = 1.0
        if self._focused and self._enabled:
            # 焦点环：外圈浅蓝描边（内缩 0.5 避免裁切）
            draw_round_rect(self, 0.5, 0.5, w - 0.5, h - 0.5, self._r + 1, fill="", outline="#A8CBF0", width=2)
            inset = 3.0
        draw_round_rect(self, inset, inset, w - inset, h - inset, max(2.0, self._r - inset + 1), fill=fill,
                        outline=border or "", width=1 if border else 0)
        try:
            self.create_text(w / 2.0, h / 2.0, text=self.text, fill=fg, font=self._font, anchor="center")
        except tk.TclError:
            pass


class Pill(tk.Canvas):
    """状态胶囊：圆角浅色底 + 可选圆点 + 文字。"""

    def __init__(
        self,
        master,
        text: str = "",
        *,
        fg: str = TEXT2,
        bg: str = "#F2F4F7",
        dot: str = "",
        font=None,
        height: float = 26,
        padx: float = 10,
        radius: float = 13,
        scale: float = 1.0,
        parent_bg: str = CARD,
    ):
        self.scale = float(scale)
        self._font = font if font is not None else tkfont.nametofont("TkDefaultFont")
        self._h = max(1, int(round(height * self.scale)))
        self._padx = padx * self.scale
        self._r = radius * self.scale
        self._parent_bg = parent_bg
        self._text = text
        self._fg = fg
        self._bg = bg
        self._dot = dot
        w = self._measure()
        super().__init__(master, width=w, height=self._h, bg=parent_bg, highlightthickness=0, bd=0)
        self._redraw()

    def _measure(self) -> int:
        dot_w = (self._h * 0.34 + 5 * self.scale) if self._dot else 0
        return int(self._font.measure(self._text) + 2 * self._padx + 2 + dot_w)

    def set(self, text: str = None, *, fg: str = None, bg: str = None, dot: str = None) -> None:
        if text is not None:
            self._text = text
        if fg is not None:
            self._fg = fg
        if bg is not None:
            self._bg = bg
        if dot is not None:
            self._dot = dot
        w = self._measure()
        try:
            self.configure(width=w)
        except tk.TclError:
            return
        self._redraw()

    def _redraw(self) -> None:
        try:
            self.delete("all")
        except tk.TclError:
            return
        w = int(self.cget("width"))
        h = int(self.cget("height"))
        draw_round_rect(self, 0.5, 0.5, w - 0.5, h - 0.5, self._r, fill=self._bg, outline="")
        x = self._padx
        if self._dot:
            d = max(4.0, self._h * 0.34)
            cy = h / 2.0
            self.create_oval(x, cy - d / 2.0, x + d, cy + d / 2.0, fill=self._dot, outline="")
            x += d + 5 * self.scale
        self.create_text(x, h / 2.0, text=self._text, fill=self._fg, font=self._font, anchor="w")


class CheckBox(tk.Canvas):
    """自绘复选框：圆角方框 + 勾选标记 + 文字，支持禁用、悬停、键盘空格切换。"""

    def __init__(
        self,
        master,
        text: str,
        variable: tk.BooleanVar,
        *,
        font=None,
        fg: str = TEXT,
        bg: str = CARD,
        accent: str = ACCENT,
        scale: float = 1.0,
        box_size: float = 18,
        gap: float = 8,
        command=None,
    ):
        self.scale = float(scale)
        self.variable = variable
        self.text = text
        self._font = font if font is not None else tkfont.nametofont("TkDefaultFont")
        self._fg = fg
        self._bg = bg
        self._accent = accent
        self._command = command
        self._box = box_size * self.scale
        self._gap = gap * self.scale
        self._hover = False
        self._focused = False
        self._enabled = True
        w = int(self._box + self._gap + self._font.measure(text)) + 4
        h = int(max(self._box + 4, self._font.metrics("linespace") + 6))
        super().__init__(master, width=w, height=h, bg=bg, highlightthickness=0, bd=0, cursor="hand2", takefocus=1)
        self.bind("<Button-1>", self._toggle)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<FocusIn>", self._on_focus_in)
        self.bind("<FocusOut>", self._on_focus_out)
        self.bind("<KeyPress-space>", self._toggle)
        self.bind("<KeyPress-Return>", self._toggle)
        try:
            self.variable.trace_add("write", lambda *a: self._redraw())
        except Exception:
            pass
        self._redraw()

    def set_enabled(self, enabled: bool) -> None:
        self._enabled = bool(enabled)
        try:
            self.configure(cursor="hand2" if enabled else "arrow", takefocus=1 if enabled else 0)
        except tk.TclError:
            pass
        self._redraw()

    def _toggle(self, _event=None):
        if not self._enabled:
            return "break"
        try:
            self.variable.set(not bool(self.variable.get()))
        except tk.TclError:
            return "break"
        self._redraw()
        if self._command is not None:
            try:
                self._command()
            except Exception:
                pass
        return "break"

    def _on_enter(self, _event=None):
        self._hover = True
        self._redraw()

    def _on_leave(self, _event=None):
        self._hover = False
        self._redraw()

    def _on_focus_in(self, _event=None):
        self._focused = True
        self._redraw()

    def _on_focus_out(self, _event=None):
        self._focused = False
        self._redraw()

    def _redraw(self):
        try:
            self.delete("all")
        except tk.TclError:
            return
        w = int(self.winfo_width() or self.cget("width"))
        h = int(self.winfo_height() or self.cget("height"))
        if w <= 1:
            w = int(self.cget("width"))
        if h <= 1:
            h = int(self.cget("height"))
        try:
            checked = bool(self.variable.get())
        except tk.TclError:
            checked = False
        bs = self._box
        x0 = 2.0
        y0 = (h - bs) / 2.0
        x1 = x0 + bs
        y1 = y0 + bs
        if checked:
            fill = self._accent if self._enabled else "#A9C7E8"
            border = fill
        else:
            fill = "#FFFFFF" if self._enabled else "#F9FAFB"
            border = self._accent if (self._hover and self._enabled) else ("#98A2B3" if self._enabled else "#D0D5DD")
        if self._focused and self._enabled:
            draw_round_rect(self, x0 - 2, y0 - 2, x1 + 2, y1 + 2, 7 * self.scale, fill="", outline="#A8CBF0", width=2)
        draw_round_rect(self, x0, y0, x1, y1, 5 * self.scale, fill=fill, outline=border, width=1.5)
        if checked:
            # 白色对勾（三段折线）
            self.create_line(
                x0 + bs * 0.26, y0 + bs * 0.52,
                x0 + bs * 0.44, y0 + bs * 0.70,
                x0 + bs * 0.76, y0 + bs * 0.32,
                fill="#FFFFFF", width=max(1.6, 2.0 * self.scale), capstyle="round", joinstyle="round", smooth=False,
            )
        tx = x1 + self._gap
        ty = h / 2.0
        color = self._fg if self._enabled else "#98A2B3"
        self.create_text(tx, ty, text=self.text, fill=color, font=self._font, anchor="w")
