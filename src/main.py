# -*- coding: utf-8 -*-
"""
WPS 图片转浮动 — 主界面

一键把 WPS「嵌入单元格」图片（DISPIMG）转成 Office 兼容的浮动图片。
支持：批量拖入、列表预览、单条删除、另存/覆盖。
"""

from __future__ import annotations

import sys
import threading
import traceback
from pathlib import Path
from tkinter import (
    BOTH,
    DISABLED,
    END,
    FLAT,
    LEFT,
    NORMAL,
    RIGHT,
    VERTICAL,
    X,
    Y,
    BooleanVar,
    Button,
    Canvas,
    Checkbutton,
    Frame,
    Label,
    Scrollbar,
    StringVar,
    Tk,
    filedialog,
    messagebox,
    scrolledtext,
)

from converter import (
    OUTPUT_TAG,
    collect_excel_paths,
    convert_workbook,
    preview_workbook,
)

# ---------------------------------------------------------------------------
# 主题（大字号 + 宽松间距）
# ---------------------------------------------------------------------------

def _is_system_dark() -> bool:
    """读取 Windows 应用主题（AppsUseLightTheme=0 为深色）。"""
    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        ) as key:
            val, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            return int(val) == 0
    except Exception:
        return False


_C_LIGHT = {
    "bg": "#F1F5F9",
    "card": "#FFFFFF",
    "border": "#CBD5E1",
    "primary": "#0F766E",
    "primary_hover": "#0D9488",
    "primary_dark": "#115E59",
    "primary_soft": "#CCFBF1",
    "primary_mid": "#5EEAD4",
    "success": "#059669",
    "success_soft": "#D1FAE5",
    "danger": "#DC2626",
    "danger_soft": "#FEE2E2",
    "danger_hover": "#FECACA",
    "warn": "#D97706",
    "text": "#0F172A",
    "muted": "#64748B",
    "row_alt": "#F8FAFC",
    # 日志区跟随亮色：浅底深字
    "log_bg": "#F8FAFC",
    "log_fg": "#0F172A",
    "log_select": "#BAE6FD",
    "accent": "#0891B2",
    "tip_bg": "#ECFEFF",
    "tip_bd": "#67E8F9",
    "tip_fg": "#0E7490",
    "header": "#FFFFFF",
    "btn_secondary": "#E2E8F0",
    "btn_secondary_hover": "#CBD5E1",
    "btn_ghost": "#F1F5F9",
}

_C_DARK = {
    "bg": "#0B1220",
    "card": "#111827",
    "border": "#334155",
    "primary": "#14B8A6",
    "primary_hover": "#2DD4BF",
    "primary_dark": "#0F766E",
    "primary_soft": "#134E4A",
    "primary_mid": "#0D9488",
    "success": "#22C55E",
    "success_soft": "#14532D",
    "danger": "#EF4444",
    "danger_soft": "#7F1D1D",
    "danger_hover": "#991B1B",
    "warn": "#F59E0B",
    "text": "#F8FAFC",
    "muted": "#94A3B8",
    "row_alt": "#0F172A",
    # 日志区跟随暗色：深底浅字
    "log_bg": "#0F172A",
    "log_fg": "#E2E8F0",
    "log_select": "#1E3A5F",
    "accent": "#22D3EE",
    "tip_bg": "#164E63",
    "tip_bd": "#0891B2",
    "tip_fg": "#A5F3FC",
    "header": "#111827",
    "btn_secondary": "#1F2937",
    "btn_secondary_hover": "#334155",
    "btn_ghost": "#1E293B",
}

# 启动时跟随系统亮/暗色；底色与字体配对，避免对比冲突
C = dict(_C_DARK if _is_system_dark() else _C_LIGHT)

# 统一放大：标题 22 / 正文 13 / 按钮 13 / 拖放 18
FONT = {
    "title": ("Microsoft YaHei UI", 22, "bold"),
    "subtitle": ("Microsoft YaHei UI", 13),
    "h2": ("Microsoft YaHei UI", 15, "bold"),
    "body": ("Microsoft YaHei UI", 13),
    "body_b": ("Microsoft YaHei UI", 13, "bold"),
    "small": ("Microsoft YaHei UI", 12),
    "drop": ("Microsoft YaHei UI", 18, "bold"),
    "drop_sub": ("Microsoft YaHei UI", 13),
    "btn": ("Microsoft YaHei UI", 14, "bold"),
    "btn_sm": ("Microsoft YaHei UI", 13),
    "btn_danger": ("Microsoft YaHei UI", 13, "bold"),
    "mono": ("Consolas", 12),
    "name": ("Microsoft YaHei UI", 14, "bold"),
    "path": ("Microsoft YaHei UI", 12),
    "badge": ("Microsoft YaHei UI", 12, "bold"),
    "index": ("Microsoft YaHei UI", 13, "bold"),
}

# 窗口：更大、更易读（约 62% 屏宽，高约 0.72 宽）
SCREEN_MAX_RATIO = 0.78
SCREEN_PREF_RATIO = 0.62
HEIGHT_RATIO = 0.72

APP_TITLE = "WPS 图片转浮动"
APP_VERSION = "1.3"


# ---------------------------------------------------------------------------
# Windows 文件拖放
# ---------------------------------------------------------------------------

def enable_windows_file_drop(widget, callback) -> bool:
    if sys.platform != "win32":
        return False

    import ctypes
    from ctypes import wintypes

    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        shell32 = ctypes.WinDLL("shell32", use_last_error=True)
    except Exception as e:
        widget._drop_last_error = str(e)
        return False

    WM_DROPFILES = 563
    GWL_WNDPROC = -4
    is_64 = ctypes.sizeof(ctypes.c_void_p) == 8

    LRESULT = ctypes.c_ssize_t
    LONG_PTR = ctypes.c_ssize_t
    WPARAM = ctypes.c_size_t
    LPARAM = ctypes.c_ssize_t
    HWND = wintypes.HWND
    UINT = wintypes.UINT

    if is_64:
        GetWindowLong = user32.GetWindowLongPtrW
        SetWindowLong = user32.SetWindowLongPtrW
    else:
        GetWindowLong = user32.GetWindowLongW
        SetWindowLong = user32.SetWindowLongW

    GetWindowLong.argtypes = [HWND, ctypes.c_int]
    GetWindowLong.restype = LONG_PTR
    SetWindowLong.argtypes = [HWND, ctypes.c_int, LONG_PTR]
    SetWindowLong.restype = LONG_PTR

    CallWindowProc = user32.CallWindowProcW
    CallWindowProc.argtypes = [LONG_PTR, HWND, UINT, WPARAM, LPARAM]
    CallWindowProc.restype = LRESULT

    DragAcceptFiles = shell32.DragAcceptFiles
    DragAcceptFiles.argtypes = [HWND, wintypes.BOOL]
    DragAcceptFiles.restype = None

    DragQueryFileW = shell32.DragQueryFileW
    DragQueryFileW.argtypes = [wintypes.HANDLE, UINT, wintypes.LPWSTR, UINT]
    DragQueryFileW.restype = UINT

    DragFinish = shell32.DragFinish
    DragFinish.argtypes = [wintypes.HANDLE]
    DragFinish.restype = None

    WNDPROC = ctypes.WINFUNCTYPE(LRESULT, HWND, UINT, WPARAM, LPARAM)

    def _parse_drop(hdrop) -> list[str]:
        paths: list[str] = []
        try:
            count = int(DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0))
        except Exception:
            return paths
        buf = ctypes.create_unicode_buffer(32768)
        for i in range(count):
            n = DragQueryFileW(hdrop, i, buf, len(buf))
            if n:
                paths.append(buf.value)
        return paths

    state = {"old_proc": 0, "queue": [], "alive": True}

    def _wndproc(h_wnd, msg, wparam, lparam):
        if int(msg) == WM_DROPFILES and state.get("alive"):
            try:
                paths = _parse_drop(wparam)
                if paths:
                    state["queue"].append(list(paths))
            except Exception:
                pass
            try:
                DragFinish(wparam)
            except Exception:
                pass
            return LRESULT(0)
        old = state.get("old_proc") or 0
        try:
            result = CallWindowProc(old, h_wnd, msg, wparam, lparam)
        except Exception:
            result = 0
        return result

    try:
        widget.update_idletasks()
        widget.update()
    except Exception:
        pass

    candidates: list[int] = []
    try:
        candidates.append(int(widget.winfo_id()))
    except Exception:
        pass
    try:
        frame = widget.wm_frame()
        if isinstance(frame, str) and frame:
            candidates.append(
                int(frame, 16) if frame.lower().startswith("0x") else int(frame)
            )
    except Exception:
        pass

    GA_ROOT = 2
    try:
        root_hwnd = user32.GetAncestor(HWND(candidates[0]), GA_ROOT) if candidates else 0
        if root_hwnd:
            candidates.append(int(root_hwnd))
    except Exception:
        pass

    seen: set[int] = set()
    hwnds: list[int] = []
    for h in candidates:
        try:
            h = int(h)
        except Exception:
            continue
        if h in seen:
            continue
        seen.add(h)
        try:
            if user32.IsWindow(HWND(h)):
                hwnds.append(h)
        except Exception:
            hwnds.append(h)

    new_proc = WNDPROC(_wndproc)
    widget._drop_wndproc_ref = new_proc
    widget._drop_state = state
    new_ptr = ctypes.cast(new_proc, ctypes.c_void_p).value

    hooked = False
    last_err = ""
    for hwnd in hwnds:
        try:
            old = GetWindowLong(HWND(hwnd), GWL_WNDPROC)
            old_int = int(old) if old else 0
            if not old_int:
                last_err = f"hwnd={hwnd} 无旧窗口过程"
                continue
            state["old_proc"] = old_int
            SetWindowLong(HWND(hwnd), GWL_WNDPROC, LONG_PTR(new_ptr))
            DragAcceptFiles(HWND(hwnd), True)
            widget._drop_hwnd = hwnd
            widget._drop_backend = "native-safe-64" if is_64 else "native-safe-32"
            hooked = True
            break
        except Exception as e:
            last_err = f"{type(e).__name__}: {e}"

    if not hooked:
        widget._drop_last_error = last_err or "未能挂接拖放窗口过程"
        return False

    def _poll_queue():
        if not state.get("alive"):
            return
        while state["queue"]:
            paths = state["queue"].pop(0)
            try:
                callback(paths)
            except Exception:
                messagebox.showerror("拖入处理失败", traceback.format_exc())
        try:
            widget.after(80, _poll_queue)
        except Exception:
            pass

    try:
        widget.after(80, _poll_queue)
    except Exception:
        pass

    def _on_destroy(_e=None):
        state["alive"] = False

    try:
        widget.bind("<Destroy>", _on_destroy, add="+")
    except Exception:
        pass

    return True


# ---------------------------------------------------------------------------
# UI 组件
# ---------------------------------------------------------------------------

def _resource_path(name: str) -> Path:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        base = Path(sys._MEIPASS)
    else:
        base = Path(__file__).resolve().parent
    return base / name


class HoverButton(Button):
    """带悬停色的扁平按钮。"""

    def __init__(
        self,
        master,
        *,
        text: str,
        command=None,
        font=None,
        bg: str,
        fg: str,
        hover_bg: str,
        hover_fg: str | None = None,
        activebackground: str | None = None,
        activeforeground: str | None = None,
        padx: int = 18,
        pady: int = 10,
        highlightbackground: str | None = None,
        highlightthickness: int = 0,
        **kwargs,
    ):
        super().__init__(
            master,
            text=text,
            command=command,
            font=font or FONT["btn_sm"],
            bg=bg,
            fg=fg,
            activebackground=activebackground or hover_bg,
            activeforeground=activeforeground or hover_fg or fg,
            relief=FLAT,
            padx=padx,
            pady=pady,
            cursor="hand2",
            bd=0,
            highlightbackground=highlightbackground or bg,
            highlightthickness=highlightthickness,
            **kwargs,
        )
        self._bg = bg
        self._fg = fg
        self._hover_bg = hover_bg
        self._hover_fg = hover_fg or fg
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)

    def _on_enter(self, _e=None):
        if str(self["state"]) == DISABLED:
            return
        self.configure(bg=self._hover_bg, fg=self._hover_fg)

    def _on_leave(self, _e=None):
        if str(self["state"]) == DISABLED:
            return
        self.configure(bg=self._bg, fg=self._fg)


class FileRow(Frame):
    def __init__(self, master, index: int, path: str, on_remove, alt: bool = False):
        super().__init__(master, bg=C["row_alt"] if alt else C["card"])
        self.path = path
        self.on_remove = on_remove
        p = Path(path)

        # 左侧色条
        bar = Frame(self, bg=C["primary"] if not alt else C["primary_mid"], width=4)
        bar.pack(side=LEFT, fill=Y)
        bar.pack_propagate(False)

        left = Frame(self, bg=self["bg"])
        left.pack(side=LEFT, fill=BOTH, expand=True, padx=14, pady=10)

        top = Frame(left, bg=self["bg"])
        top.pack(fill=X)

        Label(
            top,
            text=f"{index:02d}",
            font=FONT["index"],
            bg=self["bg"],
            fg=C["primary"],
            width=3,
            anchor="w",
        ).pack(side=LEFT)

        Label(
            top,
            text=p.name,
            font=FONT["name"],
            bg=self["bg"],
            fg=C["text"],
            anchor="w",
        ).pack(side=LEFT, fill=X, expand=True, padx=(4, 0))

        Label(
            left,
            text=str(p.parent),
            font=FONT["path"],
            bg=self["bg"],
            fg=C["muted"],
            anchor="w",
        ).pack(fill=X, pady=(4, 0))

        HoverButton(
            self,
            text="删除",
            command=lambda: self.on_remove(self.path),
            font=FONT["btn_sm"],
            bg=C["danger_soft"],
            fg=C["danger"],
            hover_bg=C["danger_hover"],
            hover_fg=C["danger"],
            padx=14,
            pady=8,
        ).pack(side=RIGHT, padx=12, pady=10)


def _fit_window(sw: int, sh: int) -> tuple[int, int, int, int]:
    max_w = max(720, int(sw * SCREEN_MAX_RATIO))
    max_h = max(560, int(sh * SCREEN_MAX_RATIO))
    w = int(sw * SCREEN_PREF_RATIO)
    h = int(round(w * HEIGHT_RATIO))
    if w > max_w:
        w = max_w
        h = int(round(w * HEIGHT_RATIO))
    if h > max_h:
        h = max_h
        w = int(round(h / HEIGHT_RATIO))
        if w > max_w:
            w = max_w
            h = int(round(w * HEIGHT_RATIO))
    # 下限保证字号放大后仍够用
    w = max(w, 900)
    h = max(h, 680)
    min_w = min(860, w)
    min_h = min(640, h)
    return w, h, min_w, min_h


class App:
    def __init__(self, root: Tk):
        self.root = root
        self.root.title(f"{APP_TITLE}  v{APP_VERSION}")

        try:
            sw = int(self.root.winfo_screenwidth())
            sh = int(self.root.winfo_screenheight())
        except Exception:
            sw, sh = 1920, 1080

        w, h, min_w, min_h = _fit_window(sw, sh)
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")
        self.root.minsize(min_w, min_h)
        self.root.configure(bg=C["bg"])
        self._set_window_icon()

        self.overwrite_var = BooleanVar(value=False)
        self.auto_run_var = BooleanVar(value=False)
        self.status_var = StringVar(
            value="就绪：把含嵌入图片的 Excel / WPS 表格拖进下方区域"
        )
        self.busy = False
        self.file_paths: list[str] = []
        self._file_rows: list[FileRow] = []
        self._drop_flash_job = None
        self._logo_photo = None

        self._build_ui()
        self._setup_drop()

    def _set_window_icon(self) -> None:
        """标题栏 / 任务栏图标：优先 ICO，失败再用 PNG。"""
        self._icon_photo = None
        candidates = [
            _resource_path("assets/logo.ico"),
            _resource_path("assets/logo.png"),
        ]
        try:
            side = Path(sys.executable).with_name("WPS图片转浮动.ico")
            candidates.append(side)
            candidates.append(side.with_suffix(".png"))
        except Exception:
            pass

        for path in candidates:
            try:
                if not path.is_file():
                    continue
                if path.suffix.lower() == ".ico":
                    self.root.iconbitmap(default=str(path))
                    # 再补 PNG，部分 Windows 任务栏更认 PhotoImage
                if path.suffix.lower() in (".png", ".ico"):
                    try:
                        from PIL import Image, ImageTk

                        img = Image.open(path).convert("RGBA")
                        img = img.resize((32, 32), Image.Resampling.LANCZOS)
                        self._icon_photo = ImageTk.PhotoImage(img)
                        self.root.iconphoto(True, self._icon_photo)
                    except Exception:
                        pass
                if path.suffix.lower() == ".ico":
                    return
            except Exception:
                continue

    def _mk_secondary(self, parent, text, command) -> HoverButton:
        return HoverButton(
            parent,
            text=text,
            command=command,
            font=FONT["btn_sm"],
            bg=C["btn_secondary"],
            fg=C["text"],
            hover_bg=C["btn_secondary_hover"],
            padx=16,
            pady=10,
            highlightbackground=C["border"],
            highlightthickness=1,
        )

    def _mk_danger(self, parent, text, command) -> HoverButton:
        return HoverButton(
            parent,
            text=text,
            command=command,
            font=FONT["btn_danger"],
            bg=C["danger_soft"],
            fg=C["danger"],
            hover_bg=C["danger_hover"],
            padx=16,
            pady=10,
        )

    def _on_canvas_configure(self, event) -> None:
        self.list_canvas.itemconfigure(self._list_window, width=event.width)

    def _on_mousewheel(self, event) -> None:
        try:
            self.list_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        except Exception:
            pass

    def _build_ui(self) -> None:
        # ---- 顶栏 ----
        header = Frame(self.root, bg=C["header"], height=88)
        header.pack(fill=X)
        header.pack_propagate(False)

        # 底部分割线
        Frame(self.root, bg=C["border"], height=1).pack(fill=X)

        hdr_inner = Frame(header, bg=C["header"])
        hdr_inner.pack(fill=BOTH, expand=True, padx=24, pady=14)

        left = Frame(hdr_inner, bg=C["header"])
        left.pack(side=LEFT, fill=Y)

        # Logo
        logo_path = _resource_path("assets/logo.png")
        if logo_path.is_file():
            try:
                from PIL import Image, ImageTk

                img = Image.open(logo_path).convert("RGBA").resize((52, 52), Image.Resampling.LANCZOS)
                self._logo_photo = ImageTk.PhotoImage(img)
                Label(left, image=self._logo_photo, bg=C["header"]).pack(
                    side=LEFT, padx=(0, 14)
                )
            except Exception:
                pass

        titles = Frame(left, bg=C["header"])
        titles.pack(side=LEFT, fill=Y)
        Label(
            titles,
            text=APP_TITLE,
            font=FONT["title"],
            bg=C["header"],
            fg=C["text"],
        ).pack(anchor="w")
        Label(
            titles,
            text="消除  =@_xlfn.DISPIMG(...)  ·  嵌入图 → 浮动图  ·  Office 可正常打开传播",
            font=FONT["subtitle"],
            bg=C["header"],
            fg=C["muted"],
        ).pack(anchor="w", pady=(4, 0))

        # 右侧版本徽章
        badge = Label(
            hdr_inner,
            text=f"v{APP_VERSION}",
            font=FONT["badge"],
            bg=C["primary_soft"],
            fg=C["primary_dark"],
            padx=14,
            pady=8,
        )
        badge.pack(side=RIGHT)

        # ---- 主体 ----
        outer = Frame(self.root, bg=C["bg"])
        outer.pack(fill=BOTH, expand=True, padx=22, pady=16)

        # 说明条
        tip = Frame(
            outer,
            bg=C["tip_bg"],
            highlightbackground=C["tip_bd"],
            highlightthickness=1,
        )
        tip.pack(fill=X, pady=(0, 12))
        Label(
            tip,
            text=(
                "适用场景：WPS 表格「嵌入单元格」的图片，用 Microsoft Excel 打开后变成公式文字。"
                "本工具会把图片改成标准浮动图片，并清除 DISPIMG 公式。"
            ),
            font=FONT["body"],
            bg=C["tip_bg"],
            fg=C["tip_fg"],
            wraplength=980,
            justify="left",
            padx=16,
            pady=12,
        ).pack(fill=X)

        # 拖放区（更高、更醒目）
        self.drop_frame = Frame(
            outer,
            bg=C["primary_soft"],
            highlightbackground=C["primary"],
            highlightcolor=C["primary"],
            highlightthickness=2,
            bd=0,
        )
        self.drop_frame.pack(fill=X, pady=(0, 12))

        drop_inner = Frame(self.drop_frame, bg=C["primary_soft"])
        drop_inner.pack(fill=X, padx=12, pady=16)

        self.drop_icon = Label(
            drop_inner,
            text="⬇",
            font=("Segoe UI Symbol", 28),
            bg=C["primary_soft"],
            fg=C["primary"],
        )
        self.drop_icon.pack()

        self.drop_title = Label(
            drop_inner,
            text="把表格文件拖到这里",
            font=FONT["drop"],
            bg=C["primary_soft"],
            fg=C["primary_dark"],
            pady=4,
        )
        self.drop_title.pack(fill=X)

        self.drop_sub = Label(
            drop_inner,
            text="支持 .xlsx / .xlsm  ·  可多选  ·  可拖入文件夹  ·  拖入后在下方列表显示",
            font=FONT["drop_sub"],
            bg=C["primary_soft"],
            fg=C["primary"],
            pady=2,
        )
        self.drop_sub.pack()

        self.drop_hint = Label(
            drop_inner,
            text="尚未拖入文件",
            font=FONT["body_b"],
            bg=C["primary_soft"],
            fg=C["success"],
            pady=8,
        )
        self.drop_hint.pack()

        # 选项卡片
        opt_card = Frame(
            outer,
            bg=C["card"],
            highlightbackground=C["border"],
            highlightthickness=1,
        )
        opt_card.pack(fill=X, pady=(0, 12))
        opt = Frame(opt_card, bg=C["card"])
        opt.pack(fill=X, padx=16, pady=12)

        Checkbutton(
            opt,
            text="拖入后自动开始转换",
            variable=self.auto_run_var,
            font=FONT["body"],
            bg=C["card"],
            activebackground=C["card"],
            selectcolor=C["card"],
            fg=C["text"],
            activeforeground=C["text"],
        ).pack(side=LEFT, padx=(0, 28))
        Checkbutton(
            opt,
            text=f"直接覆盖原文件（危险，默认另存为「{OUTPUT_TAG}」）",
            variable=self.overwrite_var,
            font=FONT["body"],
            bg=C["card"],
            activebackground=C["card"],
            selectcolor=C["card"],
            fg=C["danger"],
            activeforeground=C["danger"],
        ).pack(side=LEFT)

        # 列表头
        list_hdr = Frame(outer, bg=C["bg"])
        list_hdr.pack(fill=X, pady=(0, 8))
        Label(
            list_hdr,
            text="已拖入 / 待处理文件",
            font=FONT["h2"],
            bg=C["bg"],
            fg=C["text"],
        ).pack(side=LEFT)
        self.count_label = Label(
            list_hdr,
            text="共 0 个",
            font=FONT["badge"],
            bg=C["primary_soft"],
            fg=C["primary_dark"],
            padx=12,
            pady=4,
        )
        self.count_label.pack(side=LEFT, padx=12)
        self.recent_label = Label(
            list_hdr,
            text="",
            font=FONT["small"],
            bg=C["bg"],
            fg=C["success"],
        )
        self.recent_label.pack(side=LEFT, padx=(0, 6))

        # 列表
        list_box = Frame(
            outer,
            bg=C["card"],
            highlightbackground=C["border"],
            highlightthickness=1,
        )
        list_box.pack(fill=BOTH, expand=True, pady=(0, 12))

        self.list_canvas = Canvas(
            list_box,
            bg=C["card"],
            highlightthickness=0,
            bd=0,
            height=160,
        )
        self.list_scroll = Scrollbar(
            list_box, orient=VERTICAL, command=self.list_canvas.yview
        )
        self.list_inner = Frame(self.list_canvas, bg=C["card"])
        self._list_window = self.list_canvas.create_window(
            (0, 0), window=self.list_inner, anchor="nw"
        )
        self.list_canvas.configure(yscrollcommand=self.list_scroll.set)
        self.list_canvas.pack(side=LEFT, fill=BOTH, expand=True)
        self.list_scroll.pack(side=RIGHT, fill=Y)

        self.list_inner.bind(
            "<Configure>",
            lambda _e: self.list_canvas.configure(
                scrollregion=self.list_canvas.bbox("all")
            ),
        )
        self.list_canvas.bind("<Configure>", self._on_canvas_configure)
        self.list_canvas.bind_all("<MouseWheel>", self._on_mousewheel)

        self.empty_label = Label(
            self.list_inner,
            text="列表为空  ·  拖入后显示文件名与路径  ·  可点右侧「删除」",
            font=FONT["body"],
            bg=C["card"],
            fg=C["muted"],
            justify="center",
            pady=28,
        )
        self.empty_label.pack(fill=X)

        # 操作按钮区
        btn_bar = Frame(
            outer,
            bg=C["card"],
            highlightbackground=C["border"],
            highlightthickness=1,
        )
        btn_bar.pack(fill=X, pady=(0, 12))
        btn_row = Frame(btn_bar, bg=C["card"])
        btn_row.pack(fill=X, padx=14, pady=12)

        self.run_btn = HoverButton(
            btn_row,
            text="  一键转为浮动图  ",
            command=self.start_batch,
            font=FONT["btn"],
            bg=C["primary"],
            fg="white",
            hover_bg=C["primary_hover"],
            hover_fg="white",
            activebackground=C["primary_dark"],
            activeforeground="white",
            padx=22,
            pady=12,
        )
        self.run_btn.pack(side=LEFT)

        self._mk_secondary(btn_row, "添加文件…", self.browse_files).pack(
            side=LEFT, padx=(12, 0)
        )
        self._mk_secondary(btn_row, "添加文件夹…", self.browse_folder).pack(
            side=LEFT, padx=(10, 0)
        )
        self._mk_secondary(btn_row, "预览检测", self.preview_selected).pack(
            side=LEFT, padx=(10, 0)
        )
        self._mk_danger(btn_row, "清空全部", self.clear_list).pack(
            side=LEFT, padx=(10, 0)
        )
        self._mk_secondary(btn_row, "退出", self.root.destroy).pack(side=RIGHT)

        # 状态
        status_row = Frame(outer, bg=C["bg"])
        status_row.pack(fill=X, pady=(0, 8))
        Label(
            status_row,
            text="状态",
            font=FONT["badge"],
            bg=C["success_soft"],
            fg=C["success"],
            padx=10,
            pady=3,
        ).pack(side=LEFT, padx=(0, 10))
        self.status_label = Label(
            status_row,
            textvariable=self.status_var,
            font=FONT["body"],
            bg=C["bg"],
            fg=C["success"],
            anchor="w",
        )
        self.status_label.pack(side=LEFT, fill=X, expand=True)

        # 日志
        log_hdr = Frame(outer, bg=C["bg"])
        log_hdr.pack(fill=X, pady=(0, 6))
        Label(
            log_hdr,
            text="处理日志",
            font=FONT["h2"],
            bg=C["bg"],
            fg=C["text"],
        ).pack(side=LEFT)
        Label(
            log_hdr,
            text="Ctrl+O 添加  ·  Ctrl+Enter 转换  ·  F5 预览",
            font=FONT["small"],
            bg=C["bg"],
            fg=C["muted"],
        ).pack(side=RIGHT)

        log_box = Frame(
            outer,
            bg=C["log_bg"],
            highlightbackground=C["border"],
            highlightthickness=1,
        )
        log_box.pack(fill=BOTH, expand=True)
        self.log = scrolledtext.ScrolledText(
            log_box,
            height=8,
            font=FONT["mono"],
            state=DISABLED,
            wrap="word",
            bg=C["log_bg"],
            fg=C["log_fg"],
            insertbackground=C["log_fg"],
            selectbackground=C.get("log_select", C["primary_soft"]),
            selectforeground=C["text"],
            bd=0,
            highlightthickness=0,
            padx=12,
            pady=10,
        )
        self.log.pack(fill=BOTH, expand=True)

        self.root.bind("<Control-o>", lambda _e: self.browse_files())
        self.root.bind("<Control-Return>", lambda _e: self.start_batch())
        self.root.bind("<F5>", lambda _e: self.preview_selected())

    # ------------------------------------------------------------------ drop
    def _setup_drop(self) -> None:
        def _hook(attempt: int = 1) -> None:
            ok = enable_windows_file_drop(self.root, self._safe_on_drop)
            if ok:
                backend = getattr(self.root, "_drop_backend", "?")
                hwnd = getattr(self.root, "_drop_hwnd", "?")
                self.append_log(f"拖放已就绪（{backend}，窗口 {hwnd}）")
                self.status_var.set("拖放可用：把表格拖进青绿色区域即可")
                return

            err = getattr(self.root, "_drop_last_error", "")
            if attempt < 5:
                self.root.after(300, lambda: _hook(attempt + 1))
                return

            self.append_log("拖放未能启用，请用「添加文件…」。")
            if err:
                self.append_log(f"  原因: {err}")
            self.drop_title.configure(text="请点击「添加文件…」选择表格", fg=C["warn"])
            self.drop_sub.configure(text="当前环境拖放不可用（可用下方按钮代替）")
            self.status_var.set("拖放不可用，请使用「添加文件…」")

        self.root.after(400, lambda: _hook(1))

    def _safe_on_drop(self, paths: list[str]) -> None:
        try:
            self.on_drop_paths(paths)
        except Exception:
            messagebox.showerror("拖入处理失败", traceback.format_exc())

    def _set_drop_colors(self, soft: str, border: str, title_fg: str, sub_fg: str) -> None:
        self.drop_frame.configure(
            highlightbackground=border, highlightcolor=border, bg=soft
        )
        for w in (
            getattr(self, "drop_icon", None),
            self.drop_title,
            self.drop_sub,
            self.drop_hint,
        ):
            if w is not None:
                try:
                    w.configure(bg=soft)
                except Exception:
                    pass
        self.drop_title.configure(fg=title_fg)
        self.drop_sub.configure(fg=sub_fg)
        # icon 跟标题色
        if hasattr(self, "drop_icon"):
            try:
                self.drop_icon.configure(fg=title_fg)
            except Exception:
                pass

    def _flash_drop_zone(self, ok: bool) -> None:
        if ok:
            soft, border = C["success_soft"], C["success"]
            title_fg, sub_fg = C["success"], C["success"]
        else:
            soft, border = C["danger_soft"], C["danger"]
            title_fg, sub_fg = C["danger"], C["danger"]
        self._set_drop_colors(soft, border, title_fg, sub_fg)
        self.drop_hint.configure(fg=title_fg)

        def restore():
            self._set_drop_colors(
                C["primary_soft"], C["primary"], C["primary_dark"], C["primary"]
            )

        if self._drop_flash_job is not None:
            try:
                self.root.after_cancel(self._drop_flash_job)
            except Exception:
                pass
        self._drop_flash_job = self.root.after(750, restore)

    # ------------------------------------------------------------------ list
    def refresh_file_list(self, highlight_paths: list[str] | None = None) -> None:
        for row in self._file_rows:
            row.destroy()
        self._file_rows.clear()
        self.empty_label.pack_forget()

        if not self.file_paths:
            self.empty_label.pack(fill=X)
            self.count_label.configure(text="共 0 个")
            self.drop_hint.configure(text="尚未拖入文件", fg=C["success"])
            return

        self.count_label.configure(text=f"共 {len(self.file_paths)} 个")
        highlight = set(highlight_paths or [])
        for i, path in enumerate(self.file_paths, start=1):
            row = FileRow(
                self.list_inner,
                index=i,
                path=path,
                on_remove=self.remove_one,
                alt=(i % 2 == 0),
            )
            if path in highlight:
                row.configure(highlightbackground=C["success"], highlightthickness=2)
            row.pack(fill=X, pady=1)
            self._file_rows.append(row)

        names = [Path(p).name for p in (highlight_paths or [])[:3]]
        if names:
            more = len(highlight_paths or []) - len(names)
            tip = "、".join(names)
            if more > 0:
                tip += f" 等 {len(highlight_paths)} 个"
            self.drop_hint.configure(text=f"当前列表：{tip}", fg=C["success"])

        self.list_canvas.yview_moveto(0)
        self.list_canvas.update_idletasks()
        self.list_canvas.configure(scrollregion=self.list_canvas.bbox("all"))

    def add_paths(
        self,
        paths: list[str],
        auto_run: bool | None = None,
        source: str = "",
    ) -> None:
        files = collect_excel_paths(paths)
        if not files:
            self._flash_drop_zone(False)
            self.status_var.set("未识别到 .xlsx / .xlsm 文件")
            self.drop_hint.configure(
                text="未识别到可用表格，请拖入 .xlsx / .xlsm",
                fg=C["danger"],
            )
            messagebox.showwarning(
                "提示",
                "没有识别到 .xlsx / .xlsm 文件。\n\n"
                "可拖入文件本身，或拖入包含这些文件的文件夹。\n"
                f"（已生成的「{OUTPUT_TAG}」结果文件会自动跳过）\n"
                "若是 .xls / .et，请先在 WPS 中另存为 .xlsx。",
            )
            return

        existing = {p.lower() for p in self.file_paths}
        added: list[str] = []
        for f in files:
            if f.lower() not in existing:
                self.file_paths.append(f)
                existing.add(f.lower())
                added.append(f)

        self._flash_drop_zone(True)
        self.refresh_file_list(highlight_paths=added or files)
        src = f"（{source}）" if source else ""
        if added:
            self.append_log(f"加入 {len(added)} 个文件{src}")
            for p in added[:8]:
                self.append_log(f"  + {p}")
            if len(added) > 8:
                self.append_log(f"  … 另有 {len(added) - 8} 个")
            self.status_var.set(f"已加入 {len(added)} 个，列表共 {len(self.file_paths)} 个")
            self.recent_label.configure(text=f"刚加入 {len(added)} 个")
        else:
            self.append_log(f"拖入文件均已在列表中{src}")
            self.status_var.set(f"无新文件；列表仍为 {len(self.file_paths)} 个")

        do_auto = self.auto_run_var.get() if auto_run is None else auto_run
        if do_auto and added:
            self.root.after(120, self.start_batch)

    def on_drop_paths(self, paths: list[str]) -> None:
        if self.busy:
            self.append_log("正在处理中，请稍后再拖入。")
            return
        self.append_log(f"拖入 {len(paths)} 项…")
        self.add_paths(paths, source="拖放")

    def remove_one(self, path: str) -> None:
        self.file_paths = [p for p in self.file_paths if p != path]
        self.refresh_file_list()
        self.append_log(f"已移除：{Path(path).name}")
        self.status_var.set(f"列表剩余 {len(self.file_paths)} 个")

    def clear_list(self) -> None:
        if self.busy:
            return
        self.file_paths.clear()
        self.refresh_file_list()
        self.recent_label.configure(text="")
        self.status_var.set("列表已清空")
        self.append_log("列表已清空")

    def browse_files(self) -> None:
        if self.busy:
            return
        paths = filedialog.askopenfilenames(
            title="选择 Excel / WPS 表格",
            filetypes=[
                ("Excel 工作簿", "*.xlsx *.xlsm"),
                ("所有文件", "*.*"),
            ],
        )
        if paths:
            self.add_paths(list(paths), source="添加文件")

    def browse_folder(self) -> None:
        if self.busy:
            return
        folder = filedialog.askdirectory(title="选择包含表格的文件夹")
        if folder:
            self.add_paths([folder], source="添加文件夹")

    # ------------------------------------------------------------------ log
    def append_log(self, text: str) -> None:
        self.log.configure(state=NORMAL)
        self.log.insert(END, text + "\n")
        self.log.see(END)
        self.log.configure(state=DISABLED)

    def set_busy(self, busy: bool) -> None:
        self.busy = busy
        state = DISABLED if busy else NORMAL
        self.run_btn.configure(state=state)
        if busy:
            self.status_label.configure(fg=C["warn"])
            self.run_btn.configure(bg=C["muted"], fg="white")
        else:
            self.status_label.configure(fg=C["success"])
            self.run_btn.configure(bg=C["primary"], fg="white")

    # ------------------------------------------------------------------ actions
    def preview_selected(self) -> None:
        if self.busy:
            return
        if not self.file_paths:
            messagebox.showinfo("提示", "请先拖入或添加文件。")
            return
        self.append_log("—— 预览检测 ——")
        for path in self.file_paths:
            try:
                info = preview_workbook(path)
                self.append_log(
                    f"[检测] {Path(path).name}  "
                    f"cellimages={info['cellimages']}  "
                    f"DISPIMG公式={info['formulas']}"
                )
                if info["ids"]:
                    self.append_log("  IDs: " + ", ".join(info["ids"][:6]))
            except Exception as e:
                self.append_log(f"[检测失败] {Path(path).name}: {e}")
        self.status_var.set("预览检测完成，详见日志")

    def start_batch(self) -> None:
        if self.busy:
            return
        if not self.file_paths:
            messagebox.showinfo("提示", "请先拖入或添加要处理的表格文件。")
            return

        overwrite = self.overwrite_var.get()
        if overwrite:
            ok = messagebox.askyesno(
                "确认覆盖",
                "将直接覆盖原文件，且不可撤销。\n\n建议先另存模式试跑一次。\n\n确定继续？",
                icon="warning",
            )
            if not ok:
                return

        paths = list(self.file_paths)
        self.set_busy(True)
        self.status_var.set(f"正在转换 0/{len(paths)} …")
        self.append_log("——" + ("覆盖" if overwrite else "另存") + "模式开始 ——")

        def worker():
            ok_n = 0
            skip_n = 0
            fail_n = 0
            total_imgs = 0
            for i, path in enumerate(paths, start=1):
                name = Path(path).name
                try:
                    self.root.after(
                        0,
                        lambda i=i, n=len(paths), name=name: self.status_var.set(
                            f"正在转换 {i}/{n}：{name}"
                        ),
                    )
                    result = convert_workbook(path, overwrite=overwrite)
                    total_imgs += result.images_converted
                    if result.images_converted > 0:
                        ok_n += 1
                        msg = (
                            f"[完成] {name}  "
                            f"浮动图 {result.images_converted} 张 · "
                            f"清除公式 {result.formulas_cleared} · "
                            f"工作表 {result.sheets_touched} → "
                            f"{result.output_path}"
                        )
                    elif result.skipped_reason:
                        skip_n += 1
                        msg = f"[跳过] {name}  {result.skipped_reason}"
                    else:
                        skip_n += 1
                        msg = f"[跳过] {name}  无可转换图片"
                    if result.warnings:
                        for w in result.warnings[:6]:
                            msg += f"\n    · {w}"
                    self.root.after(0, lambda m=msg: self.append_log(m))
                except Exception as e:
                    fail_n += 1
                    err = f"[失败] {name}: {e}"
                    self.root.after(0, lambda m=err: self.append_log(m))
                    self.root.after(
                        0, lambda: self.append_log(traceback.format_exc())
                    )

            def done():
                self.set_busy(False)
                summary = (
                    f"完成：成功 {ok_n} · 跳过 {skip_n} · 失败 {fail_n} · "
                    f"共写入浮动图 {total_imgs} 张"
                )
                self.status_var.set(summary)
                self.append_log(summary)
                if fail_n:
                    messagebox.showwarning("处理结束", summary)
                else:
                    messagebox.showinfo("处理结束", summary)

            self.root.after(0, done)

        threading.Thread(target=worker, daemon=True).start()


def main() -> None:
    if sys.platform == "win32":
        try:
            import ctypes

            try:
                # Per-monitor DPI v2
                ctypes.windll.shcore.SetProcessDpiAwareness(2)
            except Exception:
                try:
                    ctypes.windll.user32.SetProcessDPIAware()
                except Exception:
                    pass
        except Exception:
            pass

    root = Tk()
    # 适度放大 Tk 缩放，配合更大字号
    try:
        root.tk.call("tk", "scaling", 1.35)
    except Exception:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
