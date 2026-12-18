import ctypes
from ctypes import wintypes
import datetime
import gc
import math
import os
import queue
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

import openpyxl

_shell32 = ctypes.WinDLL("shell32", use_last_error=True)
_shell32.IsUserAnAdmin.argtypes = []
_shell32.IsUserAnAdmin.restype = wintypes.BOOL
_shell32.ShellExecuteW.argtypes = [
    wintypes.HWND,
    wintypes.LPCWSTR,
    wintypes.LPCWSTR,
    wintypes.LPCWSTR,
    wintypes.LPCWSTR,
    ctypes.c_int,
]
_shell32.ShellExecuteW.restype = wintypes.HINSTANCE


def run_as_admin():
    try:
        is_admin = bool(_shell32.IsUserAnAdmin())
    except Exception:
        is_admin = False

    if not is_admin:
        script = os.path.abspath(sys.argv[0])
        params = " ".join(f'"{arg}"' for arg in sys.argv[1:])
        _shell32.ShellExecuteW(
            None, "runas", sys.executable, f'"{script}" {params}', None, 1
        )
        sys.exit(0)


# Hookless Win32 keyboard input & key-state polling (avoids `keyboard` library's
# 32-bit CFUNCTYPE WH_KEYBOARD_LL stack-corruption & dangling-callback crash).
_user32 = ctypes.WinDLL("user32", use_last_error=True)
_ole32 = ctypes.WinDLL("ole32")
_ole32.CoInitializeEx.argtypes = [wintypes.LPVOID, wintypes.DWORD]
_ole32.CoInitializeEx.restype = ctypes.c_long
_ole32.CoUninitialize.argtypes = []
_ole32.CoUninitialize.restype = None

_ULONG_PTR = ctypes.c_size_t
VK_TAB = 0x09
VK_RETURN = 0x0D
VK_SHIFT = 0x10
VK_CONTROL = 0x11
VK_ESCAPE = 0x1B
VK_F10 = 0x79
INPUT_KEYBOARD = 1
KEYEVENTF_KEYUP = 0x0002
KEYEVENTF_UNICODE = 0x0004


class _MOUSEINPUT(ctypes.Structure):
    _fields_ = [
        ("dx", wintypes.LONG),
        ("dy", wintypes.LONG),
        ("mouseData", wintypes.DWORD),
        ("dwFlags", wintypes.DWORD),
        ("time", wintypes.DWORD),
        ("dwExtraInfo", _ULONG_PTR),
    ]


class _KEYBDINPUT(ctypes.Structure):
    _fields_ = [
        ("wVk", wintypes.WORD),
        ("wScan", wintypes.WORD),
        ("dwFlags", wintypes.DWORD),
        ("time", wintypes.DWORD),
        ("dwExtraInfo", _ULONG_PTR),
    ]


class _HARDWAREINPUT(ctypes.Structure):
    _fields_ = [
        ("uMsg", wintypes.DWORD),
        ("wParamL", wintypes.WORD),
        ("wParamH", wintypes.WORD),
    ]


class _INPUT_UNION(ctypes.Union):
    _fields_ = [
        ("mi", _MOUSEINPUT),
        ("ki", _KEYBDINPUT),
        ("hi", _HARDWAREINPUT),
    ]


class _INPUT(ctypes.Structure):
    _fields_ = [
        ("type", wintypes.DWORD),
        ("union", _INPUT_UNION),
    ]


_user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
_user32.GetAsyncKeyState.restype = ctypes.c_short
_user32.MapVirtualKeyW.argtypes = [wintypes.UINT, wintypes.UINT]
_user32.MapVirtualKeyW.restype = wintypes.UINT
_user32.VkKeyScanW.argtypes = [wintypes.WCHAR]
_user32.VkKeyScanW.restype = ctypes.c_short
_user32.SendInput.argtypes = [wintypes.UINT, ctypes.POINTER(_INPUT), ctypes.c_int]
_user32.SendInput.restype = wintypes.UINT


def is_vk_pressed(vk):
    return (_user32.GetAsyncKeyState(vk) & 0x8000) != 0


def _send_key_event(vk=0, scan=0, flags=0):
    inp = _INPUT()
    inp.type = INPUT_KEYBOARD
    inp.union.ki.wVk = vk
    inp.union.ki.wScan = scan
    inp.union.ki.dwFlags = flags
    inp.union.ki.time = 0
    inp.union.ki.dwExtraInfo = 0
    _user32.SendInput(1, ctypes.byref(inp), ctypes.sizeof(_INPUT))


def send_vk(vk):
    scan = _user32.MapVirtualKeyW(vk, 0)
    _send_key_event(vk=vk, scan=scan, flags=0)
    time.sleep(0.01)
    _send_key_event(vk=vk, scan=scan, flags=KEYEVENTF_KEYUP)


def write_text(text, delay=0.03):
    for ch in str(text):
        vk_scan = _user32.VkKeyScanW(ch)
        if vk_scan != -1 and ((vk_scan >> 8) & 0x06) == 0:
            vk = vk_scan & 0xFF
            need_shift = ((vk_scan >> 8) & 1) != 0
            scan = _user32.MapVirtualKeyW(vk, 0)
            if need_shift:
                _send_key_event(
                    vk=VK_SHIFT, scan=_user32.MapVirtualKeyW(VK_SHIFT, 0), flags=0
                )
            _send_key_event(vk=vk, scan=scan, flags=0)
            _send_key_event(vk=vk, scan=scan, flags=KEYEVENTF_KEYUP)
            if need_shift:
                _send_key_event(
                    vk=VK_SHIFT,
                    scan=_user32.MapVirtualKeyW(VK_SHIFT, 0),
                    flags=KEYEVENTF_KEYUP,
                )
        else:
            code = ord(ch)
            _send_key_event(vk=0, scan=code, flags=KEYEVENTF_UNICODE)
            _send_key_event(
                vk=0, scan=code, flags=KEYEVENTF_UNICODE | KEYEVENTF_KEYUP
            )
        if delay > 0:
            time.sleep(delay)


AUTO_ID_TO_BOX = {
    "DrawDate": "DATE",
    "LotDrawSno": "ITEM",
    "FromNo": "FROM",
    "ToNo": "TO",
    "MGroup": "GRP",
}

MAX_LOG_LINES = 400

# Completely redesigned Daylight SaaS Palette (crisp white cards, cool slate canvas, royal blue)
C_BG = "#F1F5F9"
C_CARD = "#FFFFFF"
C_SUBTLE = "#F8FAFC"
C_HOVER_ROW = "#EFF6FF"
C_BORDER = "#CBD5E1"
C_BORDER_SOFT = "#E2E8F0"
C_INK = "#0F172A"
C_MUTED = "#64748B"
C_PRIMARY = "#2563EB"
C_PRIMARY_HI = "#1D4ED8"
C_PRIMARY_SOFT = "#DBEAFE"
C_TEAL = "#0D9488"
C_TEAL_SOFT = "#CCFBF1"
C_AMBER = "#D97706"
C_AMBER_HI = "#B45309"
C_AMBER_SOFT = "#FEF3C7"
C_GREEN = "#059669"
C_GREEN_SOFT = "#D1FAE5"
C_RED = "#DC2626"
C_RED_HI = "#B91C1C"
C_RED_SOFT = "#FEE2E2"


def _hex_to_rgb(h):
    h = h.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _lerp_hex(c1, c2, t):
    t = max(0.0, min(1.0, t))
    r1, g1, b1 = _hex_to_rgb(c1)
    r2, g2, b2 = _hex_to_rgb(c2)
    return "#{:02X}{:02X}{:02X}".format(
        int(r1 + (r2 - r1) * t),
        int(g1 + (g2 - g1) * t),
        int(b1 + (b2 - b1) * t),
    )


def get_resource_path(filename):
    base = getattr(sys, "_MEIPASS", None)
    if base:
        p = os.path.join(base, filename)
        if os.path.exists(p):
            return p
    if getattr(sys, "frozen", False):
        p = os.path.join(os.path.dirname(os.path.abspath(sys.executable)), filename)
        if os.path.exists(p):
            return p
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), filename)


def extract_member_rows(sheet):
    """Stream rows sequentially (compatible with openpyxl read_only=True)."""
    headers = []
    header_row_idx = 1
    buffered_rows = []

    row_iter = sheet.iter_rows(values_only=True)
    for r_idx, row_tuple in enumerate(row_iter, start=1):
        buffered_rows.append(row_tuple)
        if r_idx <= 5:
            row_vals = [str(v).strip().lower() for v in row_tuple if v is not None]
            if any("from" in h for h in row_vals) and any(
                ("type" in h or "item" in h) for h in row_vals
            ):
                header_row_idx = r_idx
                headers = [
                    str(v).strip().lower() if v is not None else ""
                    for v in row_tuple
                ]
                break
        else:
            break

    if not headers and buffered_rows:
        headers = [
            str(v).strip().lower() if v is not None else ""
            for v in buffered_rows[0]
        ]
        header_row_idx = 1

    type_col = next((i + 1 for i, h in enumerate(headers) if "type" in h or "item" in h), 1)
    grp_col = next(
        (i + 1 for i, h in enumerate(headers) if "group" in h or "grp" in h or "code" in h),
        2,
    )
    from_col = next((i + 1 for i, h in enumerate(headers) if "from" in h), 3)
    to_col = next(
        (i + 1 for i, h in enumerate(headers) if "to" in h and "total" not in h),
        4,
    )

    def get_val(row_tuple, col_1_based):
        idx = col_1_based - 1
        return row_tuple[idx] if 0 <= idx < len(row_tuple) else None

    rows_to_type = []
    current_type = ""

    def process_row(row_tuple):
        nonlocal current_type
        t_val = get_val(row_tuple, type_col)
        g_val = get_val(row_tuple, grp_col)
        f_val = get_val(row_tuple, from_col)
        to_val = get_val(row_tuple, to_col)

        if t_val is not None:
            t_str = str(t_val).strip()
            if t_str != "" and t_str.lower() != "type":
                current_type = t_str.upper()

        if f_val is None or to_val is None:
            return

        f_str = str(f_val).strip()
        to_str = str(to_val).strip()
        g_str = str(g_val).strip() if g_val is not None else ""

        if not (f_str.isdigit() and to_str.isdigit()):
            return
        if "total" in current_type.lower():
            return

        rows_to_type.append(
            {
                "type": current_type,
                "group": g_str,
                "from": f_str.zfill(5),
                "to": to_str.zfill(5),
            }
        )

    for r_idx, row_tuple in enumerate(buffered_rows, start=1):
        if r_idx > header_row_idx:
            process_row(row_tuple)

    for row_tuple in row_iter:
        process_row(row_tuple)

    return rows_to_type


class FluidButton(tk.Frame):
    """Lightweight animated button with smooth RGB hover easing."""

    def __init__(
        self,
        parent,
        text,
        command,
        bg=C_PRIMARY,
        hover_bg=C_PRIMARY_HI,
        fg="#FFFFFF",
        border=C_PRIMARY,
        font=("Segoe UI", 9, "bold"),
        pady=9,
        padx=12,
    ):
        super().__init__(
            parent,
            bg=bg,
            highlightbackground=border,
            highlightthickness=1,
            cursor="hand2",
        )
        self._base_bg = bg
        self._hover_bg = hover_bg
        self._cur_t = 0.0
        self._target_t = 0.0
        self._anim_id = None
        self._command = command

        self.label = tk.Label(
            self,
            text=text,
            font=font,
            bg=bg,
            fg=fg,
            pady=pady,
            padx=padx,
            cursor="hand2",
        )
        self.label.pack(fill=tk.BOTH, expand=True)

        for w in (self, self.label):
            w.bind("<Enter>", self._on_enter)
            w.bind("<Leave>", self._on_leave)
            w.bind("<Button-1>", self._on_click)

    def set_theme(self, bg, hover_bg, fg=None, text=None, border=None):
        self._base_bg = bg
        self._hover_bg = hover_bg
        self._cur_t = 0.0
        self._target_t = 0.0
        if self._anim_id is not None:
            self.after_cancel(self._anim_id)
            self._anim_id = None
        self.configure(bg=bg)
        if border is not None:
            self.configure(highlightbackground=border)
        cfg = {"bg": bg}
        if fg is not None:
            cfg["fg"] = fg
        if text is not None:
            cfg["text"] = text
        self.label.configure(**cfg)

    def _on_enter(self, _e):
        self._target_t = 1.0
        self._kick_anim()

    def _on_leave(self, _e):
        self._target_t = 0.0
        self._kick_anim()

    def _on_click(self, _e):
        if self._command:
            self._command()

    def _kick_anim(self):
        if self._anim_id is None:
            self._step_anim()

    def _step_anim(self):
        diff = self._target_t - self._cur_t
        if abs(diff) <= 0.14:
            self._cur_t = self._target_t
            self._anim_id = None
        else:
            self._cur_t += 0.2 if diff > 0 else -0.2
            self._anim_id = self.after(16, self._step_anim)

        col = _lerp_hex(self._base_bg, self._hover_bg, self._cur_t)
        self.configure(bg=col)
        self.label.configure(bg=col)


class FluidProgressBar(tk.Canvas):
    """Smoothly interpolated progress bar with subtle active shimmer."""

    def __init__(self, parent, height=12):
        super().__init__(
            parent,
            height=height,
            bg="#E2E8F0",
            highlightthickness=0,
            bd=0,
        )
        self._cur_ratio = 0.0
        self._target_ratio = 0.0
        self._active = False
        self._shimmer_pos = -0.25
        self._anim_id = None
        self.bind("<Configure>", lambda _e: self._redraw())

    def set_progress(self, current, total, active=False):
        self._target_ratio = (current / total) if total > 0 else 0.0
        self._active = active
        if self._anim_id is None:
            self._tick()

    def _tick(self):
        self._anim_id = None
        diff = self._target_ratio - self._cur_ratio
        moving = abs(diff) > 0.002
        if moving:
            self._cur_ratio += diff * 0.28
        else:
            self._cur_ratio = self._target_ratio

        if self._active:
            self._shimmer_pos += 0.04
            if self._shimmer_pos > 1.25:
                self._shimmer_pos = -0.25
        else:
            self._shimmer_pos = -0.25

        self._redraw()

        if moving or self._active:
            self._anim_id = self.after(30, self._tick)

    def _redraw(self):
        self.delete("all")
        w = max(self.winfo_width(), 2)
        h = max(self.winfo_height(), 2)
        fill_w = int(w * max(0.0, min(1.0, self._cur_ratio)))
        if fill_w <= 0:
            return

        bar_col = C_GREEN if self._cur_ratio >= 0.999 else C_PRIMARY
        self.create_rectangle(0, 0, fill_w, h, fill=bar_col, outline="")

        if self._active and fill_w > 16:
            cx = int(fill_w * self._shimmer_pos)
            sw = max(18, int(fill_w * 0.22))
            x1 = max(0, cx - sw)
            x2 = min(fill_w, cx + sw)
            if x2 > x1:
                self.create_rectangle(x1, 0, x2, h, fill="#60A5FA", outline="")


class SegmentedTabs(tk.Frame):
    """Top navigation tabs with smooth animated bottom indicator bar."""

    def __init__(self, parent, tabs, on_change):
        super().__init__(parent, bg=C_CARD)
        self._tabs = tabs
        self._on_change = on_change
        self._active = tabs[0][0]
        self._buttons = {}
        self._bar_x = 0.0
        self._bar_w = 60.0
        self._target_x = 0.0
        self._target_w = 60.0
        self._anim_id = None

        row = tk.Frame(self, bg=C_CARD)
        row.pack(fill=tk.X)

        for key, label in tabs:
            lbl = tk.Label(
                row,
                text=label,
                font=("Segoe UI", 9, "bold" if key == self._active else "normal"),
                fg=C_PRIMARY if key == self._active else C_MUTED,
                bg=C_CARD,
                padx=14,
                pady=8,
                cursor="hand2",
            )
            lbl.pack(side=tk.LEFT)
            lbl.bind("<Button-1>", lambda _e, k=key: self.select(k))
            self._buttons[key] = lbl

        self._track = tk.Canvas(
            self, height=3, bg=C_BORDER_SOFT, highlightthickness=0, bd=0
        )
        self._track.pack(fill=tk.X)
        self._indicator = self._track.create_rectangle(0, 0, 60, 3, fill=C_PRIMARY, outline="")
        self.after(20, self._snap_to_active)

    def _snap_to_active(self):
        btn = self._buttons[self._active]
        self._bar_x = float(btn.winfo_x())
        self._bar_w = float(max(btn.winfo_width(), 40))
        self._target_x = self._bar_x
        self._target_w = self._bar_w
        self._track.coords(self._indicator, self._bar_x, 0, self._bar_x + self._bar_w, 3)

    def select(self, key):
        if key == self._active:
            return
        self._active = key
        for k, lbl in self._buttons.items():
            if k == key:
                lbl.config(fg=C_PRIMARY, font=("Segoe UI", 9, "bold"))
                self._target_x = float(lbl.winfo_x())
                self._target_w = float(max(lbl.winfo_width(), 40))
            else:
                lbl.config(fg=C_MUTED, font=("Segoe UI", 9, "normal"))

        if self._anim_id is None:
            self._anim_step()
        if self._on_change:
            self._on_change(key)

    def _anim_step(self):
        self._anim_id = None
        dx = self._target_x - self._bar_x
        dw = self._target_w - self._bar_w
        if abs(dx) < 0.8 and abs(dw) < 0.8:
            self._bar_x = self._target_x
            self._bar_w = self._target_w
            self._track.coords(
                self._indicator, self._bar_x, 0, self._bar_x + self._bar_w, 3
            )
            return
        self._bar_x += dx * 0.35
        self._bar_w += dw * 0.35
        self._track.coords(self._indicator, self._bar_x, 0, self._bar_x + self._bar_w, 3)
        self._anim_id = self.after(16, self._anim_step)


class ModernSellerDropdown(tk.Frame):
    """Custom modern light dropdown (single or multi-select) with search and ▲/▼ scroll."""

    def __init__(self, parent, on_select, multi=False):
        super().__init__(
            parent,
            bg=C_SUBTLE,
            highlightbackground=C_BORDER,
            highlightthickness=1,
            cursor="hand2",
        )
        self._on_select = on_select
        self._multi = multi
        self._items = []
        self._counts = {}
        self._selected = ""
        self._selected_set = set()
        self._popup = None
        self._last_close_time = 0.0

        self._inner = tk.Frame(self, bg=C_SUBTLE, cursor="hand2")
        self._inner.pack(fill=tk.X, padx=10, pady=7)

        self._value_lbl = tk.Label(
            self._inner,
            text="Choose an Excel file first...",
            font=("Segoe UI", 10),
            fg=C_MUTED,
            bg=C_SUBTLE,
            anchor="w",
            cursor="hand2",
        )
        self._value_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self._tag_lbl = tk.Label(
            self._inner,
            text="",
            font=("Segoe UI", 7, "bold"),
            fg=C_AMBER,
            bg=C_SUBTLE,
            padx=6,
            pady=1,
            cursor="hand2",
        )
        self._tag_lbl.pack(side=tk.LEFT, padx=(4, 8))

        self._chevron = tk.Label(
            self._inner,
            text="▾",
            font=("Segoe UI", 10, "bold"),
            fg=C_PRIMARY,
            bg=C_SUBTLE,
            cursor="hand2",
        )
        self._chevron.pack(side=tk.RIGHT)

        for w in (self, self._inner, self._value_lbl, self._tag_lbl, self._chevron):
            w.bind("<Enter>", self._on_enter)
            w.bind("<Leave>", self._on_leave)
            w.bind("<Button-1>", self._toggle_popup)

    def set_items(self, items, select_first=True, counts=None):
        self._items = list(items)
        self._counts = dict(counts or {})
        if not self._items:
            self._selected = ""
            self._selected_set.clear()
            self._value_lbl.config(text="No sellers found", fg=C_MUTED, font=("Segoe UI", 10))
            self._tag_lbl.config(text="", bg=C_SUBTLE)
            return
        if self._multi:
            self._selected_set = {m for m in self._selected_set if m in self._items}
            self._update_multi_label()
        elif select_first or self._selected not in self._items:
            self.set_selected(self._items[0], fire=False)

    def get(self):
        return self._selected

    def get_selected_list(self):
        return [m for m in self._items if m in self._selected_set]

    def set_selected_list(self, values, fire=True):
        self._selected_set = {v for v in values if v in self._items}
        self._update_multi_label()
        if fire and self._on_select:
            self._on_select(self.get_selected_list())

    def _update_multi_label(self):
        chosen = self.get_selected_list()
        if not chosen:
            self._value_lbl.config(
                text="Pick sellers...", fg=C_MUTED, font=("Segoe UI", 10)
            )
            self._tag_lbl.config(text="", bg=C_SUBTLE)
        else:
            preview = ", ".join(chosen[:3]) + ("..." if len(chosen) > 3 else "")
            self._value_lbl.config(
                text=preview, fg=C_INK, font=("Segoe UI", 10, "bold")
            )
            self._tag_lbl.config(
                text=f"{len(chosen)}/{len(self._items)}",
                fg=C_PRIMARY,
                bg=C_PRIMARY_SOFT,
            )

    def set_selected(self, value, fire=True):
        self._selected = value
        if value:
            self._value_lbl.config(text=value, fg=C_INK, font=("Segoe UI", 10, "bold"))
            if value.upper() == "BL":
                self._tag_lbl.config(text="OFFSET", fg=C_AMBER, bg=C_AMBER_SOFT)
            else:
                self._tag_lbl.config(text="", bg=C_SUBTLE)
        else:
            self._value_lbl.config(
                text="Select seller...", fg=C_MUTED, font=("Segoe UI", 10)
            )
            self._tag_lbl.config(text="", bg=C_SUBTLE)
        if fire and self._on_select:
            self._on_select(value)

    def _on_enter(self, _e):
        self.configure(highlightbackground=C_PRIMARY)

    def _on_leave(self, _e):
        if self._popup is None:
            self.configure(highlightbackground=C_BORDER)

    def _toggle_popup(self, _e=None):
        if self._popup is not None:
            self._close_popup()
            return
        if time.time() - self._last_close_time < 0.18:
            return
        if not self._items:
            return
        self._open_popup()

    def _open_popup(self):
        self.update_idletasks()
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height() + 4
        w = max(self.winfo_width(), 270)

        popup = tk.Toplevel(self)
        popup.overrideredirect(True)
        popup.attributes("-topmost", True)
        popup.configure(bg=C_BORDER, padx=1, pady=1)
        self._popup = popup
        self._chevron.config(text="▴")
        self.configure(highlightbackground=C_PRIMARY)

        shell = tk.Frame(popup, bg=C_CARD)
        shell.pack(fill=tk.BOTH, expand=True)

        # Search input inside dropdown
        search_wrap = tk.Frame(
            shell,
            bg=C_SUBTLE,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
        )
        search_wrap.pack(fill=tk.X, padx=8, pady=(8, 6))

        tk.Label(
            search_wrap, text="🔍", font=("Segoe UI", 8), fg=C_MUTED, bg=C_SUBTLE
        ).pack(side=tk.LEFT, padx=(6, 2))

        search_var = tk.StringVar()
        search_entry = tk.Entry(
            search_wrap,
            textvariable=search_var,
            font=("Segoe UI", 9),
            bg=C_SUBTLE,
            fg=C_INK,
            insertbackground=C_PRIMARY,
            relief=tk.FLAT,
        )
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 6), pady=5)

        if self._multi:
            bar = tk.Frame(shell, bg=C_CARD)
            bar.pack(fill=tk.X, padx=8, pady=(0, 6))

            def _select_all():
                self._selected_set = set(self._items)
                self._update_multi_label()
                populate_rows(reset_scroll=False)
                if self._on_select:
                    self._on_select(self.get_selected_list())

            def _clear_all():
                self._selected_set.clear()
                self._update_multi_label()
                populate_rows(reset_scroll=False)
                if self._on_select:
                    self._on_select(self.get_selected_list())

            for txt, fn, fg_c, bg_c in (
                ("Select All", _select_all, C_PRIMARY, C_PRIMARY_SOFT),
                ("Clear", _clear_all, C_MUTED, C_SUBTLE),
            ):
                b = tk.Label(
                    bar,
                    text=txt,
                    font=("Segoe UI", 8, "bold"),
                    fg=fg_c,
                    bg=bg_c,
                    padx=8,
                    pady=3,
                    cursor="hand2",
                )
                b.pack(side=tk.LEFT, padx=(0, 6))
                b.bind("<Button-1>", lambda _e, f=fn: f())

            done_b = tk.Label(
                bar,
                text="Done ✓",
                font=("Segoe UI", 8, "bold"),
                fg="#FFFFFF",
                bg=C_PRIMARY,
                padx=10,
                pady=3,
                cursor="hand2",
            )
            done_b.pack(side=tk.RIGHT)
            done_b.bind("<Button-1>", lambda _e: self._close_popup())

        # List + Scroll Rail with explicit ▲ / ▼ buttons
        list_holder = tk.Frame(shell, bg=C_CARD)
        list_holder.pack(fill=tk.BOTH, expand=True, padx=(4, 6), pady=(0, 6))

        canvas = tk.Canvas(list_holder, bg=C_CARD, highlightthickness=0, bd=0)
        canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        scroll_rail = tk.Frame(list_holder, bg=C_SUBTLE, width=22)
        scroll_rail.pack(side=tk.RIGHT, fill=tk.Y, padx=(4, 0))
        scroll_rail.pack_propagate(False)

        btn_up = tk.Button(
            scroll_rail,
            text="▲",
            font=("Segoe UI", 7, "bold"),
            bg=C_BORDER_SOFT,
            fg=C_INK,
            activebackground=C_PRIMARY_SOFT,
            activeforeground=C_PRIMARY,
            relief=tk.FLAT,
            bd=0,
            cursor="hand2",
            command=lambda: canvas.yview_scroll(-2, "units"),
        )
        btn_up.pack(side=tk.TOP, fill=tk.X, ipady=2)

        btn_down = tk.Button(
            scroll_rail,
            text="▼",
            font=("Segoe UI", 7, "bold"),
            bg=C_BORDER_SOFT,
            fg=C_INK,
            activebackground=C_PRIMARY_SOFT,
            activeforeground=C_PRIMARY,
            relief=tk.FLAT,
            bd=0,
            cursor="hand2",
            command=lambda: canvas.yview_scroll(2, "units"),
        )
        btn_down.pack(side=tk.BOTTOM, fill=tk.X, ipady=2)

        sb = ttk.Scrollbar(scroll_rail, orient=tk.VERTICAL, command=canvas.yview)
        sb.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        inner_list = tk.Frame(canvas, bg=C_CARD)
        inner_list.bind(
            "<Configure>",
            lambda _e: canvas.configure(scrollregion=canvas.bbox("all")),
        )
        win_id = canvas.create_window((0, 0), window=inner_list, anchor="nw")
        canvas.bind(
            "<Configure>",
            lambda e: canvas.itemconfigure(win_id, width=e.width),
        )
        canvas.configure(yscrollcommand=sb.set)

        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        def populate_rows(*_args, reset_scroll=True):
            for child in inner_list.winfo_children():
                child.destroy()
            q = search_var.get().strip().lower()
            filtered = [m for m in self._items if q in m.lower()] if q else self._items
            if not filtered:
                tk.Label(
                    inner_list,
                    text="No matching sellers",
                    font=("Segoe UI", 9),
                    fg=C_MUTED,
                    bg=C_CARD,
                    pady=12,
                ).pack(fill=tk.X)
                return

            for item in filtered:
                is_sel = (
                    (item in self._selected_set)
                    if self._multi
                    else (item == self._selected)
                )
                row_bg = C_PRIMARY_SOFT if is_sel else C_CARD
                row = tk.Frame(inner_list, bg=row_bg, cursor="hand2", padx=8, pady=6)
                row.pack(fill=tk.X, padx=3, pady=1)

                mark = ("☑" if is_sel else "☐") if self._multi else ("✓" if is_sel else " ")
                dot = tk.Label(
                    row,
                    text=mark,
                    font=("Segoe UI", 10 if self._multi else 9, "bold"),
                    fg=C_PRIMARY if is_sel else C_MUTED,
                    bg=row_bg,
                    width=2,
                    cursor="hand2",
                )
                dot.pack(side=tk.LEFT)

                name_lbl = tk.Label(
                    row,
                    text=item,
                    font=("Segoe UI", 9, "bold" if is_sel else "normal"),
                    fg=C_PRIMARY if is_sel else C_INK,
                    bg=row_bg,
                    anchor="w",
                    cursor="hand2",
                )
                name_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

                extra = None
                if self._multi and item in self._counts:
                    extra = tk.Label(
                        row,
                        text=f"{self._counts[item]}r",
                        font=("Consolas", 8),
                        fg=C_MUTED,
                        bg=row_bg,
                        padx=4,
                        cursor="hand2",
                    )
                    extra.pack(side=tk.RIGHT)
                elif item.upper() == "BL":
                    extra = tk.Label(
                        row,
                        text="Offset",
                        font=("Segoe UI", 7, "bold"),
                        fg=C_AMBER,
                        bg=C_AMBER_SOFT,
                        padx=6,
                        pady=1,
                        cursor="hand2",
                    )
                    extra.pack(side=tk.RIGHT)

                widgets = [row, dot, name_lbl] + ([extra] if extra else [])

                def _hover_in(_e, r=row, d=dot, n=name_lbl, ex=extra):
                    r.config(bg=C_HOVER_ROW)
                    d.config(bg=C_HOVER_ROW)
                    n.config(bg=C_HOVER_ROW)
                    if ex is not None and not (not self._multi and ex.cget("text") == "Offset"):
                        ex.config(bg=C_HOVER_ROW)

                def _hover_out(_e, val=item, r=row, d=dot, n=name_lbl, ex=extra):
                    sel_now = (
                        (val in self._selected_set)
                        if self._multi
                        else (val == self._selected)
                    )
                    bg_c = C_PRIMARY_SOFT if sel_now else C_CARD
                    r.config(bg=bg_c)
                    d.config(bg=bg_c)
                    n.config(bg=bg_c)
                    if ex is not None and not (not self._multi and ex.cget("text") == "Offset"):
                        ex.config(bg=bg_c)

                def _pick(_e, val=item, r=row, d=dot, n=name_lbl, ex=extra):
                    if self._multi:
                        if val in self._selected_set:
                            self._selected_set.remove(val)
                            now_sel = False
                        else:
                            self._selected_set.add(val)
                            now_sel = True
                        bg_c = C_PRIMARY_SOFT if now_sel else C_CARD
                        r.config(bg=bg_c)
                        d.config(
                            text="☑" if now_sel else "☐",
                            fg=C_PRIMARY if now_sel else C_MUTED,
                            bg=bg_c,
                        )
                        n.config(
                            font=("Segoe UI", 9, "bold" if now_sel else "normal"),
                            fg=C_PRIMARY if now_sel else C_INK,
                            bg=bg_c,
                        )
                        if ex is not None:
                            ex.config(bg=bg_c)
                        self._update_multi_label()
                        if self._on_select:
                            self._on_select(self.get_selected_list())
                    else:
                        self._close_popup()
                        self.set_selected(val, fire=True)

                for w_item in widgets:
                    w_item.bind("<Enter>", _hover_in)
                    w_item.bind("<Leave>", _hover_out)
                    w_item.bind("<Button-1>", _pick)
                    w_item.bind("<MouseWheel>", _on_mousewheel)

            if reset_scroll:
                canvas.yview_moveto(0.0)

        populate_rows()
        search_var.trace_add("write", lambda *_a: populate_rows(reset_scroll=True))

        extra_h = 34 if self._multi else 0
        target_h = min(280, max(120, len(self._items) * 32 + 58 + extra_h))
        popup.geometry(f"{w}x1+{x}+{y}")

        steps = 7
        for step in range(1, steps + 1):
            ease = 1.0 - (1.0 - step / steps) ** 2
            cur_h = max(1, int(target_h * ease))
            popup.after(step * 12, lambda hh=cur_h: self._resize_popup(popup, w, hh, x, y))

        for bound_w in (popup, canvas, inner_list, search_entry):
            bound_w.bind("<MouseWheel>", _on_mousewheel)
        popup.bind("<Escape>", lambda _e: self._close_popup())
        popup.bind("<FocusOut>", self._on_popup_focus_out)
        search_entry.focus_set()

    def _resize_popup(self, popup, w, h, x, y):
        if self._popup is popup and popup.winfo_exists():
            popup.geometry(f"{w}x{h}+{x}+{y}")

    def _on_popup_focus_out(self, _e):
        if self._popup is None:
            return
        self.after(60, self._check_close_on_focus)

    def _check_close_on_focus(self):
        if self._popup is None:
            return
        try:
            focused = self.winfo_toplevel().focus_get()
            if focused is None or str(focused).startswith(str(self._popup)) is False:
                self._close_popup()
        except Exception:
            self._close_popup()

    def _close_popup(self):
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None
            self._last_close_time = time.time()
        self._chevron.config(text="▾")
        self.configure(highlightbackground=C_BORDER)


class RtmaxApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("RTMAX")
        self.geometry("690x560")
        self.minsize(640, 520)
        self.configure(bg=C_BG)

        icon_path = get_resource_path("rtmax.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        downloads_dir = os.path.join(os.path.expanduser("~"), "Downloads")
        dist_sub = os.path.join(downloads_dir, "DIST")
        if os.path.isdir(dist_sub):
            self.default_browse_dir = dist_sub
        elif os.path.isdir(downloads_dir):
            self.default_browse_dir = downloads_dir
        else:
            self.default_browse_dir = os.getcwd()

        self.current_workbook_path = None
        self.sellers_list = []
        self.current_rows_to_type = []
        self.all_batches = []
        self.run_mode = "single"

        self.is_armed = False
        self.is_typing = False
        self.emergency_stop_requested = False

        self._pulse_mode = None
        self._pulse_phase = 0.0
        self._pulse_after_id = None

        self._ui_queue = queue.Queue()

        self._configure_ttk_styles()
        self._build_ui()
        self.after(30, self._drain_ui_queue)

    def _configure_ttk_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(
            "Rtmax.Treeview",
            background=C_CARD,
            foreground=C_INK,
            fieldbackground=C_CARD,
            rowheight=26,
            font=("Consolas", 9),
            borderwidth=0,
        )
        style.configure(
            "Rtmax.Treeview.Heading",
            background=C_SUBTLE,
            foreground=C_MUTED,
            font=("Segoe UI", 8, "bold"),
            relief="flat",
        )
        style.map("Rtmax.Treeview", background=[("selected", C_PRIMARY_SOFT)])

    def _enqueue_ui(self, fn):
        self._ui_queue.put(fn)

    def _drain_ui_queue(self):
        try:
            while True:
                fn = self._ui_queue.get_nowait()
                try:
                    fn()
                except Exception:
                    pass
        except queue.Empty:
            pass
        self.after(30, self._drain_ui_queue)

    def _build_ui(self):
        # Clean Top App Bar with Brand + Tabs + Status Pill
        topbar = tk.Frame(
            self,
            bg=C_CARD,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
        )
        topbar.pack(fill=tk.X)

        top_inner = tk.Frame(topbar, bg=C_CARD, padx=18, pady=12)
        top_inner.pack(fill=tk.X)

        brand = tk.Frame(top_inner, bg=C_CARD)
        brand.pack(side=tk.LEFT)

        logo = tk.Canvas(brand, width=32, height=32, bg=C_CARD, highlightthickness=0)
        logo.pack(side=tk.LEFT, padx=(0, 10))
        logo.create_rectangle(2, 2, 30, 30, fill=C_PRIMARY, outline="")
        logo.create_text(
            16, 16, text="R", font=("Segoe UI", 14, "bold"), fill="#FFFFFF"
        )

        title_col = tk.Frame(brand, bg=C_CARD)
        title_col.pack(side=tk.LEFT)
        tk.Label(
            title_col,
            text="RTMAX",
            font=("Segoe UI", 14, "bold"),
            fg=C_INK,
            bg=C_CARD,
        ).pack(anchor="w")
        tk.Label(
            title_col,
            text="Distribution Auto-Typer",
            font=("Segoe UI", 8),
            fg=C_MUTED,
            bg=C_CARD,
        ).pack(anchor="w")

        # Status Pill (Right)
        self.pill_frame = tk.Frame(
            top_inner,
            bg=C_GREEN_SOFT,
            padx=10,
            pady=5,
        )
        self.pill_frame.pack(side=tk.RIGHT)

        self.pill_dot = tk.Canvas(
            self.pill_frame, width=12, height=12, bg=C_GREEN_SOFT, highlightthickness=0
        )
        self.pill_dot.pack(side=tk.LEFT, padx=(0, 5))
        self._dot_id = self.pill_dot.create_oval(3, 3, 9, 9, fill=C_GREEN, outline="")

        self.pill_lbl = tk.Label(
            self.pill_frame,
            text="READY",
            font=("Segoe UI", 8, "bold"),
            fg=C_GREEN,
            bg=C_GREEN_SOFT,
        )
        self.pill_lbl.pack(side=tk.LEFT)

        # Animated Tab Bar inside Topbar
        self.tabs = SegmentedTabs(
            topbar,
            tabs=[
                ("dashboard", "Dashboard"),
                ("queue", "Queue Preview"),
                ("log", "Activity Log"),
            ],
            on_change=self._switch_tab,
        )
        self.tabs.pack(fill=tk.X, padx=14)

        # Main View Container
        self.view_host = tk.Frame(self, bg=C_BG, padx=18, pady=16)
        self.view_host.pack(fill=tk.BOTH, expand=True)

        self.views = {}
        self._build_dashboard_view()
        self._build_queue_view()
        self._build_log_view()
        self._switch_tab("dashboard")

        self._log("RTMAX ready. Select your distribution .xlsx file.", "SUCCESS")

    def _switch_tab(self, key):
        for k, frame in self.views.items():
            if k == key:
                frame.pack(fill=tk.BOTH, expand=True)
            else:
                frame.pack_forget()

    def _build_dashboard_view(self):
        dash = tk.Frame(self.view_host, bg=C_BG)
        self.views["dashboard"] = dash

        # Top Horizontal Strip: Two Equal Side-by-Side Tiles (Workbook + Seller)
        top_strip = tk.Frame(dash, bg=C_BG)
        top_strip.pack(fill=tk.X, pady=(0, 14))
        top_strip.columnconfigure(0, weight=1, uniform="top")
        top_strip.columnconfigure(1, weight=1, uniform="top")

        # Tile 1: Distribution Excel File
        t1 = tk.Frame(
            top_strip,
            bg=C_CARD,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
            padx=14,
            pady=12,
        )
        t1.grid(row=0, column=0, sticky="nsew", padx=(0, 7))

        t1_head = tk.Frame(t1, bg=C_CARD)
        t1_head.pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            t1_head,
            text="EXCEL WORKBOOK",
            font=("Segoe UI", 8, "bold"),
            fg=C_MUTED,
            bg=C_CARD,
        ).pack(side=tk.LEFT)

        self.reload_lbl = tk.Label(
            t1_head,
            text="↻ Reload",
            font=("Segoe UI", 8, "bold"),
            fg=C_PRIMARY,
            bg=C_CARD,
            cursor="hand2",
        )
        self.reload_lbl.pack(side=tk.RIGHT)
        self.reload_lbl.bind("<Button-1>", lambda _e: self._reload_current_file())

        self.file_name_lbl = tk.Label(
            t1,
            text="No file selected",
            font=("Segoe UI", 11, "bold"),
            fg=C_INK,
            bg=C_CARD,
            anchor="w",
        )
        self.file_name_lbl.pack(fill=tk.X)

        self.file_path_lbl = tk.Label(
            t1,
            text="Click below to pick a .xlsx file",
            font=("Segoe UI", 8),
            fg=C_MUTED,
            bg=C_CARD,
            anchor="w",
        )
        self.file_path_lbl.pack(fill=tk.X, pady=(2, 10))

        self.btn_add_file = FluidButton(
            t1,
            text="+  Select Excel File",
            command=self._browse_excel_file,
            bg=C_PRIMARY_SOFT,
            hover_bg="#BFDBFE",
            fg=C_PRIMARY,
            border="#93C5FD",
            font=("Segoe UI", 9, "bold"),
            pady=7,
        )
        self.btn_add_file.pack(fill=tk.X)

        # Tile 2: Seller Selector (Single or All Codes)
        t2 = tk.Frame(
            top_strip,
            bg=C_CARD,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
            padx=14,
            pady=12,
        )
        t2.grid(row=0, column=1, sticky="nsew", padx=(7, 0))

        t2_head = tk.Frame(t2, bg=C_CARD)
        t2_head.pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            t2_head,
            text="SELLER",
            font=("Segoe UI", 8, "bold"),
            fg=C_MUTED,
            bg=C_CARD,
        ).pack(side=tk.LEFT)

        mode_box = tk.Frame(
            t2_head,
            bg=C_SUBTLE,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
            padx=2,
            pady=2,
        )
        mode_box.pack(side=tk.RIGHT)

        self._mode_single_btn = tk.Label(
            mode_box,
            text="Single",
            font=("Segoe UI", 7, "bold"),
            fg="#FFFFFF",
            bg=C_PRIMARY,
            padx=7,
            pady=2,
            cursor="hand2",
        )
        self._mode_single_btn.pack(side=tk.LEFT)
        self._mode_single_btn.bind("<Button-1>", lambda _e: self._set_run_mode("single"))

        self._mode_custom_btn = tk.Label(
            mode_box,
            text="Custom",
            font=("Segoe UI", 7, "bold"),
            fg=C_MUTED,
            bg=C_SUBTLE,
            padx=7,
            pady=2,
            cursor="hand2",
        )
        self._mode_custom_btn.pack(side=tk.LEFT)
        self._mode_custom_btn.bind("<Button-1>", lambda _e: self._set_run_mode("custom"))

        self._mode_all_btn = tk.Label(
            mode_box,
            text="All",
            font=("Segoe UI", 7, "bold"),
            fg=C_MUTED,
            bg=C_SUBTLE,
            padx=7,
            pady=2,
            cursor="hand2",
        )
        self._mode_all_btn.pack(side=tk.LEFT)
        self._mode_all_btn.bind("<Button-1>", lambda _e: self._set_run_mode("all"))

        self._mode_buttons = {
            "single": self._mode_single_btn,
            "custom": self._mode_custom_btn,
            "all": self._mode_all_btn,
        }

        self.seller_count_pill = tk.Label(
            t2_head,
            text="0",
            font=("Segoe UI", 7, "bold"),
            fg=C_MUTED,
            bg=C_SUBTLE,
            padx=6,
            pady=1,
        )
        self.seller_count_pill.pack(side=tk.RIGHT, padx=(0, 6))

        self.seller_body = tk.Frame(t2, bg=C_CARD)
        self.seller_body.pack(fill=tk.X)

        self.single_panel = tk.Frame(self.seller_body, bg=C_CARD)
        self.seller_dropdown = ModernSellerDropdown(
            self.single_panel, on_select=self._on_seller_selected
        )
        self.seller_dropdown.pack(fill=tk.X, pady=(0, 8))
        self.single_panel.pack(fill=tk.X)

        self.custom_panel = tk.Frame(self.seller_body, bg=C_CARD)
        self.custom_dropdown = ModernSellerDropdown(
            self.custom_panel, on_select=self._on_custom_sellers_changed, multi=True
        )
        self.custom_dropdown.pack(fill=tk.X, pady=(0, 8))

        self.all_panel = tk.Frame(self.seller_body, bg=C_CARD)
        self.all_summary_box = tk.Label(
            self.all_panel,
            text="All Codes Mode • Auto-switches each code",
            font=("Segoe UI", 9, "bold"),
            fg=C_PRIMARY,
            bg=C_PRIMARY_SOFT,
            padx=10,
            pady=10,
            anchor="w",
        )
        self.all_summary_box.pack(fill=tk.X, pady=(0, 8))

        self._mode_panels = {
            "single": self.single_panel,
            "custom": self.custom_panel,
            "all": self.all_panel,
        }

        self.seller_info_lbl = tk.Label(
            t2,
            text="Select a workbook to load sellers",
            font=("Segoe UI", 8, "bold"),
            fg=C_MUTED,
            bg=C_CARD,
            anchor="w",
        )
        self.seller_info_lbl.pack(fill=tk.X, pady=(4, 0))

        # Center Hero Card: Live Progress + Steps + Action Buttons
        hero = tk.Frame(
            dash,
            bg=C_CARD,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
            padx=18,
            pady=16,
        )
        hero.pack(fill=tk.BOTH, expand=True)

        hero_top = tk.Frame(hero, bg=C_CARD)
        hero_top.pack(fill=tk.X, pady=(0, 8))

        self.progress_lbl = tk.Label(
            hero_top,
            text="0 / 0 rows",
            font=("Segoe UI", 16, "bold"),
            fg=C_INK,
            bg=C_CARD,
        )
        self.progress_lbl.pack(side=tk.LEFT)

        self.progress_pct_lbl = tk.Label(
            hero_top,
            text="0%",
            font=("Segoe UI", 14, "bold"),
            fg=C_PRIMARY,
            bg=C_CARD,
        )
        self.progress_pct_lbl.pack(side=tk.RIGHT)

        self.progress_bar = FluidProgressBar(hero, height=12)
        self.progress_bar.pack(fill=tk.X, pady=(0, 10))

        # Live 1-line ticker right on Dashboard
        ticker_box = tk.Frame(
            hero,
            bg=C_SUBTLE,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
            padx=10,
            pady=8,
        )
        ticker_box.pack(fill=tk.X, pady=(0, 14))

        self.ticker_lbl = tk.Label(
            ticker_box,
            text="Ready • Pick your .xlsx file and seller, then start.",
            font=("Consolas", 9),
            fg=C_MUTED,
            bg=C_SUBTLE,
            anchor="w",
        )
        self.ticker_lbl.pack(fill=tk.X)

        # Compact 3-Step Horizontal Guide Strip
        steps_row = tk.Frame(hero, bg=C_CARD)
        steps_row.pack(fill=tk.X, pady=(0, 14))
        steps_row.columnconfigure(0, weight=1)
        steps_row.columnconfigure(1, weight=1)
        steps_row.columnconfigure(2, weight=1)

        self._step_labels = []
        for idx, (num, txt) in enumerate(
            [
                ("1", "Click Item box in RTLOT"),
                ("2", "Press CTRL + SHIFT"),
                ("3", "Auto-saves with F10"),
            ]
        ):
            chip = tk.Frame(steps_row, bg=C_SUBTLE, padx=8, pady=6)
            chip.grid(
                row=0,
                column=idx,
                sticky="ew",
                padx=(0 if idx == 0 else 4, 0 if idx == 2 else 4),
            )
            tk.Label(
                chip,
                text=num,
                font=("Segoe UI", 8, "bold"),
                fg=C_PRIMARY,
                bg=C_PRIMARY_SOFT,
                width=2,
            ).pack(side=tk.LEFT, padx=(0, 6))
            step_lbl = tk.Label(
                chip,
                text=txt,
                font=("Segoe UI", 8),
                fg=C_INK,
                bg=C_SUBTLE,
                anchor="w",
            )
            step_lbl.pack(side=tk.LEFT, fill=tk.X)
            self._step_labels.append(step_lbl)

        # Bottom Action Row (Start + Stop Side-by-Side)
        btn_row = tk.Frame(hero, bg=C_CARD)
        btn_row.pack(fill=tk.X, side=tk.BOTTOM)
        btn_row.columnconfigure(0, weight=3)
        btn_row.columnconfigure(1, weight=1)

        self.launch_btn = FluidButton(
            btn_row,
            text="⚡  Start Auto-Typer (CTRL + SHIFT)",
            command=self._engage_button_pressed,
            bg=C_PRIMARY,
            hover_bg=C_PRIMARY_HI,
            fg="#FFFFFF",
            border=C_PRIMARY,
            font=("Segoe UI", 10, "bold"),
            pady=11,
        )
        self.launch_btn.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.stop_btn = FluidButton(
            btn_row,
            text="■  Stop (ESC)",
            command=self._emergency_stop,
            bg=C_RED_SOFT,
            hover_bg="#FECACA",
            fg=C_RED,
            border="#FCA5A5",
            font=("Segoe UI", 10, "bold"),
            pady=11,
        )
        self.stop_btn.grid(row=0, column=1, sticky="ew")

    def _build_queue_view(self):
        q_frame = tk.Frame(
            self.view_host,
            bg=C_CARD,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
            padx=12,
            pady=12,
        )
        self.views["queue"] = q_frame

        q_head = tk.Frame(q_frame, bg=C_CARD)
        q_head.pack(fill=tk.X, pady=(0, 8))
        self.queue_title_lbl = tk.Label(
            q_head,
            text="Queued Rows (No seller selected)",
            font=("Segoe UI", 10, "bold"),
            fg=C_INK,
            bg=C_CARD,
        )
        self.queue_title_lbl.pack(side=tk.LEFT)

        tree_wrap = tk.Frame(q_frame, bg=C_CARD)
        tree_wrap.pack(fill=tk.BOTH, expand=True)

        self.queue_tree = ttk.Treeview(
            tree_wrap,
            columns=("code", "idx", "type", "group", "from", "to"),
            show="headings",
            style="Rtmax.Treeview",
        )
        for col, title, w in (
            ("code", "Code", 75),
            ("idx", "#", 45),
            ("type", "Type", 80),
            ("group", "Group", 80),
            ("from", "From", 120),
            ("to", "To", 120),
        ):
            self.queue_tree.heading(col, text=title)
            self.queue_tree.column(col, width=w, anchor="center")

        q_sb = ttk.Scrollbar(
            tree_wrap, orient=tk.VERTICAL, command=self.queue_tree.yview
        )
        self.queue_tree.configure(yscrollcommand=q_sb.set)
        self.queue_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        q_sb.pack(side=tk.RIGHT, fill=tk.Y)

    def _build_log_view(self):
        l_frame = tk.Frame(
            self.view_host,
            bg=C_CARD,
            highlightbackground=C_BORDER_SOFT,
            highlightthickness=1,
            padx=12,
            pady=12,
        )
        self.views["log"] = l_frame

        l_head = tk.Frame(l_frame, bg=C_CARD)
        l_head.pack(fill=tk.X, pady=(0, 8))

        tk.Label(
            l_head,
            text="Activity Log",
            font=("Segoe UI", 10, "bold"),
            fg=C_INK,
            bg=C_CARD,
        ).pack(side=tk.LEFT)

        btn_clear = FluidButton(
            l_head,
            text="Clear",
            command=lambda: self.log_widget.delete("1.0", tk.END),
            bg=C_SUBTLE,
            hover_bg=C_BORDER_SOFT,
            fg=C_MUTED,
            border=C_BORDER_SOFT,
            font=("Segoe UI", 8, "bold"),
            pady=3,
            padx=10,
        )
        btn_clear.pack(side=tk.RIGHT)

        self.log_widget = scrolledtext.ScrolledText(
            l_frame,
            wrap=tk.WORD,
            font=("Consolas", 9),
            bg=C_SUBTLE,
            fg=C_INK,
            insertbackground=C_INK,
            relief=tk.FLAT,
            padx=10,
            pady=10,
        )
        self.log_widget.pack(fill=tk.BOTH, expand=True)

        self.log_widget.tag_config("INFO", foreground=C_PRIMARY)
        self.log_widget.tag_config("SUCCESS", foreground=C_GREEN)
        self.log_widget.tag_config("WARNING", foreground=C_AMBER)
        self.log_widget.tag_config("ERROR", foreground=C_RED)
        self.log_widget.tag_config("ROW", foreground=C_INK)

    def _set_pill(self, text, fg, bg, pulse=False):
        def _apply():
            self.pill_frame.config(bg=bg)
            self.pill_dot.config(bg=bg)
            self.pill_lbl.config(text=text, fg=fg, bg=bg)
            self.pill_dot.itemconfigure(self._dot_id, fill=fg)
            self._pulse_mode = fg if pulse else None
            if pulse and self._pulse_after_id is None:
                self._pulse_step()
            elif not pulse:
                self.pill_dot.coords(self._dot_id, 3, 3, 9, 9)

        if threading.current_thread() is threading.main_thread():
            _apply()
        else:
            self._enqueue_ui(_apply)

    def _pulse_step(self):
        self._pulse_after_id = None
        if not self._pulse_mode:
            self.pill_dot.coords(self._dot_id, 3, 3, 9, 9)
            return
        self._pulse_phase += 0.35
        r = 3.0 + 1.6 * (0.5 + 0.5 * math.sin(self._pulse_phase))
        self.pill_dot.coords(self._dot_id, 6 - r, 6 - r, 6 + r, 6 + r)
        self._pulse_after_id = self.after(55, self._pulse_step)

    def _set_progress(self, current, total, active=False):
        pct = int((current / total) * 100) if total > 0 else 0

        def _apply():
            self.progress_bar.set_progress(current, total, active=active)
            self.progress_lbl.config(text=f"{current} / {total} rows")
            self.progress_pct_lbl.config(text=f"{pct}%")

        if threading.current_thread() is threading.main_thread():
            _apply()
        else:
            self._enqueue_ui(_apply)

    def _log_main(self, text, tag="INFO"):
        time_str = datetime.datetime.now().strftime("%H:%M:%S")
        self.log_widget.insert(tk.END, f"[{time_str}] {text}\n", tag)
        line_count = int(self.log_widget.index("end-1c").split(".")[0])
        if line_count > MAX_LOG_LINES:
            self.log_widget.delete("1.0", f"{line_count - MAX_LOG_LINES + 1}.0")
        self.log_widget.see(tk.END)

    def _log(self, text, tag="INFO"):
        if threading.current_thread() is threading.main_thread():
            self._log_main(text, tag)
        else:
            self._enqueue_ui(lambda t=text, tg=tag: self._log_main(t, tg))

    def _set_ticker(self, text, is_error=False):
        def _apply():
            self.ticker_lbl.config(text=text, fg=C_RED if is_error else C_INK)

        if threading.current_thread() is threading.main_thread():
            _apply()
        else:
            self._enqueue_ui(_apply)

    def _browse_excel_file(self):
        if self.is_typing or self.is_armed:
            return
        init_dir = (
            os.path.dirname(self.current_workbook_path)
            if self.current_workbook_path and os.path.exists(self.current_workbook_path)
            else self.default_browse_dir
        )
        chosen = filedialog.askopenfilename(
            parent=self,
            initialdir=init_dir,
            title="Select Distribution Excel File",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")],
        )
        if chosen:
            self._start_load_thread(os.path.abspath(chosen))

    def _reload_current_file(self):
        if self.is_typing or self.is_armed:
            return
        if self.current_workbook_path and os.path.exists(self.current_workbook_path):
            self._start_load_thread(self.current_workbook_path)

    def _set_run_mode(self, mode):
        if self.is_typing or self.is_armed or mode == self.run_mode:
            return
        self.run_mode = mode
        for key, btn in self._mode_buttons.items():
            if key == mode:
                btn.config(fg="#FFFFFF", bg=C_PRIMARY)
            else:
                btn.config(fg=C_MUTED, bg=C_SUBTLE)
        for key, panel in self._mode_panels.items():
            if key == mode:
                panel.pack(fill=tk.X)
            else:
                panel.pack_forget()

        if mode == "single":
            self._step_labels[0].config(text="Click Item box in RTLOT")
            self._step_labels[2].config(text="Auto-saves with F10")
            if self.current_workbook_path and self.seller_dropdown.get():
                self._on_seller_selected(self.seller_dropdown.get())
            else:
                self._refresh_queue_tree([])
                self._set_progress(0, 0, active=False)
        else:
            self._step_labels[0].config(text="Click Date box in RTLOT")
            self._step_labels[2].config(
                text="Changes & saves selected" if mode == "custom" else "Changes & saves all codes"
            )
            if self.current_workbook_path:
                if self.all_batches:
                    self._apply_batch_mode_ui()
                else:
                    self._start_all_batches_scan()
            else:
                if mode in ("all", "custom"):
                    self.all_summary_box.config(
                        text="All Codes Mode • Choose an Excel file",
                        fg=C_MUTED,
                        bg=C_SUBTLE,
                    )
                self.seller_info_lbl.config(text="Select a workbook first", fg=C_MUTED)
                self._refresh_queue_tree([])
                self._set_progress(0, 0, active=False)

    def _get_custom_batches(self):
        selected = set(self.custom_dropdown.get_selected_list())
        return [(code, rows) for code, rows in self.all_batches if code in selected]

    def _on_custom_sellers_changed(self, _selected_list):
        if self.run_mode == "custom":
            self._apply_batch_mode_ui()

    def _apply_batch_mode_ui(self):
        if self.run_mode == "custom":
            batches = self._get_custom_batches()
            total_rows = sum(len(r) for _, r in batches)
            self._set_progress(0, total_rows, active=False)
            self._refresh_queue_tree(batches)
            if not self.all_batches:
                self.seller_info_lbl.config(text="No valid seller rows found", fg=C_AMBER)
                self._set_ticker("No valid ticket rows found in workbook.")
            elif not batches:
                self.seller_info_lbl.config(
                    text="Pick 1 or more sellers above", fg=C_AMBER
                )
                self._set_ticker("Custom Mode • Open the dropdown to select sellers.")
            else:
                self.seller_info_lbl.config(
                    text=f"{len(batches)} selected • {total_rows} rows ready",
                    fg=C_GREEN,
                )
                self._set_ticker(
                    f"Custom Ready: {len(batches)} codes ({total_rows} rows) • Click Date in RTLOT & Start."
                )
        elif self.run_mode == "all":
            batches = self.all_batches
            total_rows = sum(len(r) for _, r in batches)
            self._set_progress(0, total_rows, active=False)
            self._refresh_queue_tree(batches)
            if not batches:
                self.all_summary_box.config(
                    text="No valid rows in any code", fg=C_AMBER, bg=C_AMBER_SOFT
                )
                self.seller_info_lbl.config(text="0 codes with rows", fg=C_AMBER)
                self._set_ticker("No valid ticket rows found in any seller sheet.")
            else:
                self.all_summary_box.config(
                    text=f"{len(batches)} Codes • {total_rows} Total Rows",
                    fg=C_PRIMARY,
                    bg=C_PRIMARY_SOFT,
                )
                self.seller_info_lbl.config(
                    text=f"Ready for auto-batch ({len(batches)} codes)", fg=C_GREEN
                )
                self._set_ticker(
                    f"All Codes Ready: {len(batches)} codes ({total_rows} rows) • Click Date in RTLOT & Start."
                )

    def _start_load_thread(self, excel_path):
        threading.Thread(
            target=self._load_workbook_sellers, args=(excel_path,), daemon=True
        ).start()

    def _load_workbook_sellers(self, excel_path):
        fname = os.path.basename(excel_path)
        self._log(f"Loading workbook: {excel_path}", "INFO")
        self._set_ticker(f"Scanning sellers in {fname}...")

        wb = None
        try:
            wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
            raw_sheets = [
                s for s in wb.sheetnames if s.strip().upper() not in ("NO DATA", "SHEET")
            ]
        except Exception as e:
            self._log(f"Error reading workbook: {e}", "ERROR")
            self._set_ticker(f"Error reading {fname}: {e}", is_error=True)
            return
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
            gc.collect()

        sellers = sorted([m for m in raw_sheets if m.upper() != "BL"])
        if any(m.upper() == "BL" for m in raw_sheets):
            sellers.append("BL")

        def _apply():
            self.current_workbook_path = excel_path
            self.sellers_list = sellers
            self.all_batches = []
            self.file_name_lbl.config(text=fname, fg=C_INK)
            self.file_path_lbl.config(text=os.path.dirname(excel_path), fg=C_MUTED)
            self.seller_count_pill.config(
                text=f"{len(sellers)}", fg=C_PRIMARY, bg=C_PRIMARY_SOFT
            )
            self.seller_dropdown.set_items(sellers, select_first=True)
            self.custom_dropdown.set_items(sellers, select_first=False)
            if not sellers:
                self.current_rows_to_type = []
                self.seller_info_lbl.config(text="No valid seller sheets.", fg=C_AMBER)
                self._refresh_queue_tree([])
                self._set_progress(0, 0, active=False)
                return

            if self.run_mode in ("all", "custom"):
                self._start_all_batches_scan()
            else:
                self._on_seller_selected(self.seller_dropdown.get())

        self._enqueue_ui(_apply)
        self._log(f"Loaded '{fname}': {len(sellers)} sellers ready.", "SUCCESS")

    def _start_all_batches_scan(self):
        if not self.current_workbook_path or not self.sellers_list:
            return
        sellers = list(self.sellers_list)
        path = self.current_workbook_path
        self.seller_info_lbl.config(text="Scanning all seller sheets...", fg=C_PRIMARY)
        self._set_ticker("Scanning all codes in workbook...")
        threading.Thread(
            target=self._scan_all_batches_worker,
            args=(path, sellers),
            daemon=True,
        ).start()

    def _scan_all_batches_worker(self, excel_path, sellers):
        batches = []
        wb = None
        try:
            wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
            for code in sellers:
                if code not in wb.sheetnames:
                    continue
                rows = extract_member_rows(wb[code])
                if rows:
                    batches.append((code, rows))
        except Exception as e:
            self._log(f"Error scanning all codes: {e}", "ERROR")
            self._set_ticker(f"Error scanning all codes: {e}", is_error=True)
            return
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
            gc.collect()

        total_rows = sum(len(r) for _, r in batches)
        counts = {code: len(r) for code, r in batches}
        valid_codes = [code for code, _ in batches]

        def _apply():
            if self.current_workbook_path != excel_path:
                return
            self.all_batches = batches
            self.custom_dropdown.set_items(valid_codes, select_first=False, counts=counts)
            if self.run_mode in ("all", "custom"):
                self._apply_batch_mode_ui()

        self._enqueue_ui(_apply)
        self._log(
            f"Workbook scan complete: {len(batches)} codes, {total_rows} total rows.",
            "INFO",
        )

    def _refresh_queue_tree(self, batches):
        for item in self.queue_tree.get_children():
            self.queue_tree.delete(item)
        if not batches:
            self.queue_title_lbl.config(text="Queued Rows (Empty)")
            return
        total_rows = sum(len(r) for _, r in batches)
        if len(batches) == 1:
            self.queue_title_lbl.config(
                text=f"Queued Rows for {batches[0][0]} ({total_rows})"
            )
        else:
            self.queue_title_lbl.config(
                text=f"All Codes Queue: {len(batches)} codes ({total_rows} rows)"
            )
        for code, rows in batches:
            for idx, r in enumerate(rows, 1):
                self.queue_tree.insert(
                    "",
                    tk.END,
                    values=(code, idx, r["type"], r["group"] or "-", r["from"], r["to"]),
                )

    def _on_seller_selected(self, target):
        target = (target or "").strip()
        if not target or not self.current_workbook_path:
            return

        wb = None
        try:
            wb = openpyxl.load_workbook(
                self.current_workbook_path, read_only=True, data_only=True
            )
            if target not in wb.sheetnames:
                return
            rows = extract_member_rows(wb[target])
        except Exception as e:
            self._log(f"Error reading seller '{target}': {e}", "ERROR")
            return
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
            gc.collect()

        self.current_rows_to_type = rows
        if self.run_mode != "single":
            return

        self._set_progress(0, len(rows), active=False)
        self._refresh_queue_tree([(target, rows)] if rows else [])

        if not rows:
            self.seller_info_lbl.config(
                text=f"No valid ticket rows for '{target}'", fg=C_AMBER
            )
            self._set_ticker(f"No valid ticket rows found for '{target}'.")
            self._log(f"Notice: No valid ticket rows found for '{target}'.", "WARNING")
        else:
            tag = " • Offset Sweeper" if target.upper() == "BL" else ""
            self.seller_info_lbl.config(
                text=f"{len(rows)} rows ready{tag}", fg=C_GREEN
            )
            self._set_ticker(
                f"Ready: {target} ({len(rows)} rows) • Click Item in RTLOT and Start."
            )
            self._log(f"Selected seller: '{target}' ({len(rows)} ticket rows).", "INFO")

    def _engage_button_pressed(self):
        if self.is_typing or self.is_armed:
            return

        if self.run_mode == "all":
            if not self.all_batches:
                messagebox.showwarning(
                    "RTMAX",
                    "Select an Excel file with valid seller rows before starting All Codes!",
                )
                return
            batches = [(code, list(rows)) for code, rows in self.all_batches]
            total_rows = sum(len(r) for _, r in batches)
            desc = f"ALL CODES ({len(batches)} codes, {total_rows} rows)"
            arm_hint = "Focus Date box in RTLOT & press CTRL + SHIFT."
        elif self.run_mode == "custom":
            selected_batches = self._get_custom_batches()
            if not selected_batches:
                messagebox.showwarning(
                    "RTMAX",
                    "Pick one or more sellers with valid ticket rows in Custom mode first!",
                )
                return
            batches = [(code, list(rows)) for code, rows in selected_batches]
            total_rows = sum(len(r) for _, r in batches)
            desc = f"CUSTOM ({len(batches)} codes, {total_rows} rows)"
            arm_hint = "Focus Date box in RTLOT & press CTRL + SHIFT."
        else:
            if not self.current_rows_to_type:
                messagebox.showwarning(
                    "RTMAX", "Select an Excel file and seller with ticket rows first!"
                )
                return
            target_seller = self.seller_dropdown.get().strip()
            batches = [(target_seller, list(self.current_rows_to_type))]
            total_rows = len(batches[0][1])
            desc = f"'{target_seller}' ({total_rows} rows)"
            arm_hint = f"Armed for {target_seller}! Focus Item box in RTLOT & press CTRL + SHIFT."

        mode_snapshot = self.run_mode
        self.is_armed = True
        self.emergency_stop_requested = False

        self._log(f"ARMED for {desc}.", "WARNING")
        self.launch_btn.set_theme(
            bg=C_AMBER,
            hover_bg=C_AMBER_HI,
            fg="#FFFFFF",
            border=C_AMBER,
            text="⏳  Armed — Press CTRL + SHIFT in RTLOT",
        )
        self._set_pill("ARMED", C_AMBER, C_AMBER_SOFT, pulse=True)
        self._set_ticker(arm_hint)
        self._set_progress(0, total_rows, active=False)

        threading.Thread(
            target=self._wait_and_execute_typing,
            args=(mode_snapshot, batches),
            daemon=True,
        ).start()

    def _emergency_stop(self):
        if self.is_typing or self.is_armed:
            self.emergency_stop_requested = True
            self._log("EMERGENCY STOP triggered by user!", "ERROR")
            self._set_pill("STOPPED", C_RED, C_RED_SOFT, pulse=False)
            self._set_ticker("Halted by user.", is_error=True)

    def _wait_and_execute_typing(self, mode, batches):
        total_rows = sum(len(r) for _, r in batches)
        try:
            while not self.emergency_stop_requested and not is_vk_pressed(VK_ESCAPE):
                if is_vk_pressed(VK_CONTROL) and is_vk_pressed(VK_SHIFT):
                    break
                time.sleep(0.03)

            if self.emergency_stop_requested or is_vk_pressed(VK_ESCAPE):
                self._log("Cancelled before start.", "WARNING")
                self._set_pill("STOPPED", C_RED, C_RED_SOFT, pulse=False)
                self._set_ticker("Cancelled before start.", is_error=True)
                self._enqueue_ui(self._reset_launch_btn)
                return

            while is_vk_pressed(VK_CONTROL) or is_vk_pressed(VK_SHIFT):
                if self.emergency_stop_requested or is_vk_pressed(VK_ESCAPE):
                    self._enqueue_ui(self._reset_launch_btn)
                    return
                time.sleep(0.04)
            time.sleep(0.15)
        finally:
            self.is_armed = False

        self.is_typing = True
        self.emergency_stop_requested = False

        self._enqueue_ui(
            lambda: self.launch_btn.set_theme(
                bg=C_TEAL,
                hover_bg=C_TEAL,
                fg="#FFFFFF",
                border=C_TEAL,
                text="▶  Typing in RTLOT... (Do not touch PC)",
            )
        )
        self._set_pill("RUNNING", C_PRIMARY, C_PRIMARY_SOFT, pulse=True)
        self._set_progress(0, total_rows, active=True)

        completed = False
        had_error = False
        com_inited = False
        uia_mod = None
        iuia = None
        try:
            sys.coinit_flags = 0
            import comtypes
            import comtypes.client

            com_hr = _ole32.CoInitializeEx(None, 0)
            com_inited = com_hr in (0, 1)

            uia_mod = comtypes.client.GetModule("UIAutomationCore.dll")
            iuia = comtypes.CoCreateInstance(
                comtypes.GUID("{FF48DBA4-60EF-4201-AA87-54103EEF594E}"),
                interface=uia_mod.IUIAutomation,
                clsctx=comtypes.CLSCTX_INPROC_SERVER,
            )

            def get_focused_raw_id():
                el = None
                try:
                    el = iuia.GetFocusedElement()
                    if el is not None:
                        return el.CurrentAutomationId or ""
                except Exception:
                    pass
                finally:
                    if el is not None:
                        del el
                return ""

            def get_focused():
                return AUTO_ID_TO_BOX.get(get_focused_raw_id(), "UNKNOWN")

            def wait_box(target_name, timeout=2.5):
                start = time.time()
                while time.time() - start < timeout:
                    if self.emergency_stop_requested or is_vk_pressed(VK_ESCAPE):
                        return False
                    if get_focused() == target_name:
                        return True
                    time.sleep(0.04)
                return False

            def sleep_checked(seconds):
                end = time.time() + seconds
                while time.time() < end:
                    if self.emergency_stop_requested or is_vk_pressed(VK_ESCAPE):
                        return False
                    time.sleep(min(0.05, max(0.0, end - time.time())))
                return True

            def navigate_from_date_to_item(code):
                # Flow: Date -> Enter -> Stockist Code (type code + Enter)
                # -> D.Date -> Enter -> From Date -> Enter -> Memo No -> 3x Enter -> Item
                self._set_ticker(f"Switching to code '{code}'...")
                send_vk(VK_RETURN)
                if not sleep_checked(0.35):
                    return False

                write_text(code, delay=0.03)
                if not sleep_checked(0.2):
                    return False
                send_vk(VK_RETURN)
                if not sleep_checked(0.55):
                    return False

                # D.Date -> Enter -> From Date
                send_vk(VK_RETURN)
                if not sleep_checked(0.28):
                    return False

                # From Date -> Enter -> Memo No
                send_vk(VK_RETURN)
                if not sleep_checked(0.28):
                    return False

                # Memo No -> 3x Enter -> Item
                for _ in range(3):
                    if self.emergency_stop_requested or is_vk_pressed(VK_ESCAPE):
                        return False
                    send_vk(VK_RETURN)
                    if not sleep_checked(0.22):
                        return False

                if not wait_box("ITEM", timeout=4.0):
                    raw_id = get_focused_raw_id()
                    self._log(
                        f"Code '{code}': timed out waiting for Item (focused_id={raw_id!r}).",
                        "ERROR",
                    )
                    self.emergency_stop_requested = True
                    return False

                return True

            done_rows = 0
            num_codes = len(batches)

            for batch_idx, (code, rows) in enumerate(batches, 1):
                if is_vk_pressed(VK_ESCAPE) or self.emergency_stop_requested:
                    self._log("Emergency stop triggered!", "ERROR")
                    break

                self._log(
                    f"=== Code [{batch_idx}/{num_codes}]: '{code}' ({len(rows)} rows) ===",
                    "SUCCESS",
                )

                if mode in ("all", "custom"):
                    if batch_idx == 1 and get_focused() == "ITEM":
                        self._log(
                            f"Item already focused for first code '{code}'.", "INFO"
                        )
                    else:
                        if not navigate_from_date_to_item(code):
                            break

                code_total = len(rows)
                for idx, row in enumerate(rows, 1):
                    if is_vk_pressed(VK_ESCAPE) or self.emergency_stop_requested:
                        self._log("Emergency stop triggered during execution!", "ERROR")
                        break

                    grp_display = f" [Grp: {row['group']}]" if row["group"] else ""
                    prefix = f"[{code} {idx}/{code_total}]" if num_codes > 1 else f"[{idx:>2}/{code_total}]"
                    log_msg = (
                        f"{prefix} {row['type']:<6} | "
                        f"{row['from']} -> {row['to']}{grp_display}"
                    )
                    self._log(log_msg, "ROW")
                    self._set_ticker(
                        f"[{code} {idx}/{code_total}] {row['type']}  {row['from']} -> {row['to']}{grp_display}"
                    )

                    if not wait_box("ITEM", timeout=2.5):
                        self._log(
                            f"[{code}] Row {idx}: LotDrawSno (Item) focus timeout (halted safely).",
                            "ERROR",
                        )
                        self.emergency_stop_requested = True
                        break

                    write_text(row["type"], delay=0.03)
                    time.sleep(0.12)

                    if get_focused() in ("ITEM", "UNKNOWN"):
                        send_vk(VK_TAB)

                    if not wait_box("FROM", timeout=2.5):
                        self._log(
                            f"[{code}] Row {idx}: FromNo focus timeout (halted safely).",
                            "ERROR",
                        )
                        self.emergency_stop_requested = True
                        break

                    write_text(row["from"], delay=0.03)
                    time.sleep(0.4)

                    write_text(row["to"], delay=0.03)
                    time.sleep(0.35)

                    focused = get_focused()
                    if focused == "GRP":
                        self._log(
                            f"   Group Box Triggered -> Typing Group: '{row['group']}'",
                            "WARNING",
                        )
                        write_text(row["group"], delay=0.03)
                        time.sleep(0.25)
                    else:
                        time.sleep(0.1)

                    time.sleep(0.12)
                    done_rows += 1
                    self._set_progress(done_rows, total_rows, active=True)

                    if done_rows % 15 == 0:
                        gc.collect()

                if is_vk_pressed(VK_ESCAPE) or self.emergency_stop_requested:
                    break

                self._log(f"'{code}' rows entered! Sending F10 Save...", "SUCCESS")
                self._set_ticker(f"Saving '{code}' (F10 -> Enter)...")
                if not sleep_checked(0.5):
                    break
                send_vk(VK_F10)
                if not sleep_checked(1.5):
                    break
                send_vk(VK_RETURN)
                self._log(f"'{code}' saved!", "SUCCESS")

                if batch_idx < num_codes:
                    self._set_ticker(f"Saved '{code}'. Waiting for Date box...")
                    if not sleep_checked(1.3):
                        break
                    # Ensure RTLOT finished committing and left the entry grid
                    wait_end = time.time() + 3.0
                    while time.time() < wait_end:
                        if self.emergency_stop_requested or is_vk_pressed(VK_ESCAPE):
                            break
                        if get_focused() not in ("ITEM", "FROM", "TO", "GRP", "DATE"):
                            break
                        time.sleep(0.08)
                    if not sleep_checked(0.25):
                        break
                    gc.collect()

            if not self.emergency_stop_requested and not is_vk_pressed(VK_ESCAPE):
                completed = True
                self._set_progress(total_rows, total_rows, active=False)
                self._set_pill("DONE", C_GREEN, C_GREEN_SOFT, pulse=False)
                if num_codes == 1:
                    only_code = batches[0][0]
                    self._set_ticker(f"Completed: '{only_code}' ({total_rows} rows) saved!")
                    msg = f"Batch for '{only_code}' completed and saved!"
                else:
                    self._set_ticker(
                        f"Completed all {num_codes} codes ({total_rows} rows)!"
                    )
                    msg = f"All {num_codes} codes ({total_rows} total rows) completed and saved!"
                self._enqueue_ui(lambda m=msg: messagebox.showinfo("RTMAX - Success", m))

        except Exception as e:
            had_error = True
            err_msg = str(e)
            self._log(f"RTLOT Execution Error: {err_msg}", "ERROR")
            self._set_progress(0, total_rows, active=False)
            self._set_pill("ERROR", C_RED, C_RED_SOFT, pulse=False)
            self._set_ticker(f"Error: {err_msg}", is_error=True)
            self._enqueue_ui(
                lambda em=err_msg: messagebox.showerror(
                    "RTMAX - Execution Error",
                    f"Could not complete typing in RTLOT:\n{em}",
                )
            )
        finally:
            iuia = None
            uia_mod = None
            gc.collect()
            if com_inited:
                try:
                    _ole32.CoUninitialize()
                except Exception:
                    pass
            self.is_typing = False
            self._enqueue_ui(self._reset_launch_btn)
            if not completed and not had_error and not self.emergency_stop_requested:
                self._set_progress(0, total_rows, active=False)
                self._set_pill("READY", C_GREEN, C_GREEN_SOFT, pulse=False)

    def _reset_launch_btn(self):
        self.launch_btn.set_theme(
            bg=C_PRIMARY,
            hover_bg=C_PRIMARY_HI,
            fg="#FFFFFF",
            border=C_PRIMARY,
            text="⚡  Start Auto-Typer (CTRL + SHIFT)",
        )


if __name__ == "__main__":
    run_as_admin()
    app = RtmaxApp()
    app.mainloop()
