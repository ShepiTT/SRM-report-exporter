"""MCP 桌面确认。只有用户在 Windows 对话框选择「是」才放行。"""
from __future__ import annotations

import ctypes
from ctypes import wintypes
from struct import pack
from threading import Event
from time import monotonic
from unicodedata import east_asian_width


_TIMEOUT_SECONDS = 300
_TITLE = "SRM 扣款与客诉导出 · AI 请求"
_NO, _YES, _CANCEL, _EXPIRED = 7, 6, 2, 32000
_WM_CLOSE, _WM_INITDIALOG, _WM_COMMAND, _WM_TIMER = 0x0010, 0x0110, 0x0111, 0x0113
_TIMER_ID = 1
_DLGPROC = ctypes.WINFUNCTYPE(
    ctypes.c_ssize_t, wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM,
)


def _wide(text: str) -> bytes:
    return (text + "\0").encode("utf-16-le", errors="replace")


def _template(prompt: str) -> bytes:
    # 用标准 Win32 控件，位置和 Tab 顺序显式固定。
    lines = sum(
        max(1, (sum(2 if east_asian_width(char) in ("F", "W") else 1 for char in line) + 51) // 52)
        for line in prompt.splitlines()
    )
    body_height = min(144, max(64, 10 * lines + 7))
    body_style = 0x0004 | 0x0800 | 0x0040  # ES_MULTILINE | ES_READONLY | ES_AUTOVSCROLL
    if lines > 12:
        body_style |= 0x00200000  # WS_VSCROLL
    items = [
        (body_style, 14, 14, 248, body_height, 100, 0x81, "\r\n".join(prompt.splitlines())),
        (0x0080, 14, body_height + 19, 248, 13, 101, 0x82, "5 分钟内未确认，自动取消。"),
        (0x00010001, 138, body_height + 39, 58, 17, _NO, 0x80, "否"),
        (0x00010000, 204, body_height + 39, 58, 17, _YES, 0x80, "是"),
    ]
    style = 0x80C80000 | 0x0AC0  # WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_CENTER | DS_SETFOREGROUND | DS_MODALFRAME | DS_SETFONT
    template = bytearray(pack("<IIHhhhh", style, 0x00000008, len(items), 0, 0, 276, body_height + 68))
    template += pack("<HH", 0, 0) + _wide(_TITLE) + pack("<H", 9) + _wide("Microsoft YaHei UI")
    for flags, x, y, width, height, identifier, control, text in items:
        template += b"\0" * (-len(template) % 4)
        template += pack("<IIhhhhHHH", flags | 0x50000000, 0, x, y, width, height, identifier, 0xFFFF, control)
        template += _wide(text) + pack("<H", 0)
    return bytes(template)


def confirm_on_desktop(prompt: str, stopped: Event) -> str:
    if stopped.is_set():
        return "timeout"

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.DialogBoxIndirectParamW.argtypes = [
        wintypes.HINSTANCE, ctypes.c_void_p, wintypes.HWND, _DLGPROC, wintypes.LPARAM,
    ]
    user32.DialogBoxIndirectParamW.restype = ctypes.c_ssize_t
    user32.GetDlgItem.argtypes = [wintypes.HWND, ctypes.c_int]
    user32.GetDlgItem.restype = wintypes.HWND
    user32.SetFocus.argtypes = [wintypes.HWND]
    user32.SetFocus.restype = wintypes.HWND
    user32.SetTimer.argtypes = [wintypes.HWND, ctypes.c_size_t, wintypes.UINT, ctypes.c_void_p]
    user32.SetTimer.restype = ctypes.c_size_t
    user32.KillTimer.argtypes = [wintypes.HWND, ctypes.c_size_t]
    user32.EndDialog.argtypes = [wintypes.HWND, ctypes.c_ssize_t]
    user32.SetForegroundWindow.argtypes = [wintypes.HWND]

    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
    kernel32.GetModuleHandleW.restype = wintypes.HINSTANCE
    dialog = ctypes.create_string_buffer(_template(prompt))
    deadline = monotonic() + _TIMEOUT_SECONDS

    def expired() -> bool:
        return stopped.is_set() or monotonic() >= deadline

    def finish(hwnd, answer):
        user32.KillTimer(hwnd, _TIMER_ID)
        user32.EndDialog(hwnd, _EXPIRED if expired() else answer)
        return 1

    @_DLGPROC
    def handle(hwnd, message, wparam, _):
        if message == _WM_INITDIALOG:
            if expired() or not user32.SetTimer(hwnd, _TIMER_ID, 200, None):
                return finish(hwnd, _EXPIRED)
            user32.SetForegroundWindow(hwnd)
            user32.SetFocus(user32.GetDlgItem(hwnd, _NO))
            return 0  # 已将焦点放到「否」。
        if message == _WM_COMMAND:
            button = wparam & 0xFFFF
            if button in (_NO, _YES, _CANCEL):
                return finish(hwnd, button)
        if message == _WM_CLOSE:
            return finish(hwnd, _NO)
        if message == _WM_TIMER and wparam == _TIMER_ID and expired():
            return finish(hwnd, _EXPIRED)
        return 0

    result = user32.DialogBoxIndirectParamW(kernel32.GetModuleHandleW(None), dialog, None, handle, 0)
    if result == -1:
        raise ctypes.WinError(ctypes.get_last_error())
    if result == _EXPIRED or expired():
        return "timeout"
    return "yes" if result == _YES else "no"
