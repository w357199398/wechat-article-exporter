# -*- coding: utf-8 -*-
"""常驻托盘助手：复制公众号文章链接后按全局热键导出 Word 或 TXT。

热键优先使用 Win32 RegisterHotKey（不依赖键盘钩子，兼容性更好），
失败时回退到 keyboard 库。关键步骤写入 hotkey_helper.log。
"""

from __future__ import annotations

import ctypes
import re
import subprocess
import sys
import threading
import time
from ctypes import wintypes
from datetime import datetime
from pathlib import Path

import pyperclip
import pystray
from PIL import Image, ImageDraw, ImageFont

BASE = Path(__file__).resolve().parent
ROOT = BASE.parent
LOG_FILE = BASE / "hotkey_helper.log"
sys.path.insert(0, str(BASE))

# pythonw.exe 下 stdout/stderr 可能为 None，重定向到日志文件避免 print 抛错
if sys.stdout is None:
    sys.stdout = open(LOG_FILE, "a", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(LOG_FILE, "a", encoding="utf-8")

from exporter import export_article, export_txt  # noqa: E402
from paths import CONFIG_FILE, OUTPUT_DIR, TXT_OUTPUT_DIR  # noqa: E402

URL_RE = re.compile(r'(?:https?://)?mp\.weixin\.qq\.com/[^\s<>"\'）)]+')
HOTKEY = "ctrl+alt+e"


def log(message: str):
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {message}\n"
    try:
        with LOG_FILE.open("a", encoding="utf-8") as fh:
            fh.write(line)
    except Exception:
        pass
    print(line, end="", flush=True)


def clean_url(raw: str) -> str:
    url = raw.replace("&amp;", "&").rstrip(".,;，。；：:!！?？\"'")
    if url.startswith("mp.weixin.qq.com/"):
        url = "https://" + url
    return url


def extract_url(text: str) -> str | None:
    if not text:
        return None
    match = URL_RE.search(text)
    return clean_url(match.group(0)) if match else None


def _clipboard_html() -> str | None:
    """读取 CF_HTML 格式，兼容微信只放富文本不放纯文本的情况。"""
    try:
        user32 = ctypes.windll.user32
        kernel32 = ctypes.windll.kernel32
        user32.OpenClipboard.argtypes = [wintypes.HWND]
        user32.GetClipboardData.argtypes = [wintypes.UINT]
        user32.GetClipboardData.restype = wintypes.HANDLE
        kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
        kernel32.GlobalLock.restype = wintypes.LPVOID
        kernel32.GlobalSize.argtypes = [wintypes.HGLOBAL]
        kernel32.GlobalSize.restype = ctypes.c_size_t

        cf_html = user32.RegisterClipboardFormatW("HTML Format")
        if not cf_html or not user32.IsClipboardFormatAvailable(cf_html):
            return None
        if not user32.OpenClipboard(None):
            return None
        try:
            handle = user32.GetClipboardData(cf_html)
            if not handle:
                return None
            ptr = kernel32.GlobalLock(handle)
            if not ptr:
                return None
            try:
                size = kernel32.GlobalSize(handle)
                data = ctypes.string_at(ptr, size)
                return data.decode("utf-8", errors="ignore")
            finally:
                kernel32.GlobalUnlock(handle)
        finally:
            user32.CloseClipboard()
    except Exception as exc:
        log(f"读取 HTML 剪贴板失败：{exc}")
    return None


def title_hint_from_clipboard(text: str, url: str) -> str:
    """微信分享文本通常在链接前带标题，取出来作为标题兜底。"""
    if not text or not url:
        return ""
    before = text.split(url, 1)[0]
    for line in before.splitlines():
        line = line.strip(" \u3000「」\"'\t")
        if not line:
            continue
        bracketed = re.match(r"^[【\[](.+?)[】\]]", line)
        if bracketed:
            return bracketed.group(1).strip()[:60]
        return line.strip(" \u3000【】[]\t")[:60]
    return ""


def make_icon() -> Image.Image:
    img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.ellipse((2, 2, 62, 62), fill=(37, 99, 235, 255))
    try:
        font = ImageFont.truetype("arialbd.ttf", 34)
    except OSError:
        font = ImageFont.load_default()
    draw.text((32, 30), "W", font=font, fill="white", anchor="mm")
    return img


def notify(icon, title: str, message: str):
    log(f"通知：{title} | {message}")
    # Windows 托盘通知对长度有限制，过长会直接抛错
    short_title = title[:40]
    short_message = message[:60]
    try:
        icon.notify(short_title, short_message)
    except Exception as exc:
        log(f"系统通知失败（可忽略）：{exc}")


def show_path_dialog(full_path: str, detail: str):
    """弹出带完整文件名和路径的提示框，15 秒后自动关闭。"""
    caption = "公众号文章导出完成"
    text = (
        "导出完成！文件已保存：\n\n"
        f"{full_path}\n\n"
        f"{detail}\n\n"
        "（15 秒后自动关闭）"
    )
    log(f"路径提示内容：{text}")
    try:
        user32 = ctypes.WinDLL("user32", use_last_error=True)
        user32.MessageBoxW.argtypes = [
            wintypes.HWND, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.UINT,
        ]
        user32.MessageBoxW.restype = wintypes.UINT
        user32.FindWindowW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR]
        user32.FindWindowW.restype = wintypes.HWND
        user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        user32.PostMessageW.restype = wintypes.BOOL

        def auto_close():
            time.sleep(15)
            hwnd = user32.FindWindowW(None, caption)
            if hwnd:
                user32.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE

        threading.Thread(target=auto_close, daemon=True).start()
        # MB_ICONINFORMATION | MB_SETFOREGROUND；MessageBoxW 支持长文本，不会截断
        user32.MessageBoxW(None, text, caption, 0x40 | 0x10000)
        log("已弹出完整路径提示")
    except Exception as exc:
        log(f"完整路径提示失败：{exc}")


def open_output_dir():
    try:
        subprocess.Popen(["explorer", str(OUTPUT_DIR)])
        log("已打开输出目录")
    except Exception as exc:
        log(f"打开输出目录失败：{exc}")
        try:
            import os
            os.startfile(str(OUTPUT_DIR))
            log("已用备用方式打开输出目录")
        except Exception as exc2:
            log(f"备用方式也失败：{exc2}")


def run_export(icon, fmt: str = "docx"):
    log(f"触发导出（{fmt}），开始读取剪贴板")
    try:
        text = pyperclip.paste()
    except Exception as exc:
        log(f"读取剪贴板失败：{exc}")
        notify(icon, "读取剪贴板失败", str(exc)[:200])
        return

    url = extract_url(text)
    if not url:
        url = extract_url(_clipboard_html() or "")
    log(f"剪贴板纯文本前 200 字：{repr((text or '')[:200])}")
    log(f"识别到链接：{url or '无'}")

    if not url:
        notify(icon, "没有找到文章链接", "请复制公众号文章链接，再按托盘提示的热键")
        return

    notify(icon, "正在导出", "已识别链接，正在抓取正文…")
    try:
        hint = title_hint_from_clipboard(text, url)
        if fmt == "txt":
            result = export_txt(url, TXT_OUTPUT_DIR, title_hint=hint)
            log(f"TXT 导出成功：{result['filename']} 图片地址 {result['image_refs']}/{result['image_count']}")
            notify(icon, "TXT 导出完成", f"正文 {result['char_count']} 字，文件已保存")
            show_path_dialog(
                result["full_path"],
                f"正文 {result['char_count']} 字，图片地址 {result['image_refs']}/{result['image_count']} 条",
            )
        else:
            result = export_article(url, OUTPUT_DIR, title_hint=hint)
            log(f"Word 导出成功：{result['filename']} 图片 {result['images_ok']}/{result['image_count']}")
            notify(icon, "导出完成", f"图片 {result['images_ok']}/{result['image_count']} 张，文件已保存")
            show_path_dialog(
                str(OUTPUT_DIR / result["filename"]),
                f"图片 {result['images_ok']}/{result['image_count']} 张已嵌入",
            )
    except Exception as exc:
        log(f"导出失败：{type(exc).__name__}: {exc}")
        notify(icon, "导出失败", str(exc)[:200])


def trigger(icon, fmt: str = "docx"):
    log(f"收到全局热键（{fmt}）")
    threading.Thread(target=run_export, args=(icon, fmt), daemon=True).start()


# ---------- Win32 RegisterHotKey ----------

class WNDCLASSW(ctypes.Structure):
    _fields_ = [
        ("style", wintypes.UINT),
        ("lpfnWndProc", ctypes.c_void_p),
        ("cbClsExtra", ctypes.c_int),
        ("cbWndExtra", ctypes.c_int),
        ("hInstance", wintypes.HINSTANCE),
        ("hIcon", wintypes.HICON),
        ("hCursor", wintypes.HANDLE),
        ("hbrBackground", wintypes.HBRUSH),
        ("lpszMenuName", wintypes.LPCWSTR),
        ("lpszClassName", wintypes.LPCWSTR),
    ]


class MSG(ctypes.Structure):
    _fields_ = [
        ("hwnd", wintypes.HWND),
        ("message", wintypes.UINT),
        ("wParam", wintypes.WPARAM),
        ("lParam", wintypes.LPARAM),
        ("time", wintypes.DWORD),
        ("pt", wintypes.POINT),
    ]


def _win_hotkey_loop(icon) -> bool:
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

    WM_HOTKEY = 0x0312
    MOD_ALT = 0x0001
    MOD_CONTROL = 0x0002
    MOD_NOREPEAT = 0x4000
    WORD_ID, TXT_ID = 1, 2
    # 按优先级尝试，避开已被其它程序占用的组合
    WORD_CANDIDATES = [
        ("Ctrl+Alt+E", MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, 0x45),
        ("Ctrl+Alt+W", MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, 0x57),
        ("Ctrl+Alt+X", MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, 0x58),
        ("Alt+W", MOD_ALT | MOD_NOREPEAT, 0x57),
    ]
    TXT_CANDIDATES = [
        ("Ctrl+Alt+T", MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, 0x54),
        ("Ctrl+Alt+Y", MOD_CONTROL | MOD_ALT | MOD_NOREPEAT, 0x59),
        ("Alt+T", MOD_ALT | MOD_NOREPEAT, 0x54),
    ]
    chosen: dict[int, str] = {}

    WNDPROC = ctypes.WINFUNCTYPE(
        wintypes.LPARAM, wintypes.HWND, wintypes.UINT,
        wintypes.WPARAM, wintypes.LPARAM,
    )

    def wndproc(hwnd, msg, wparam, lparam):
        if msg == WM_HOTKEY:
            fmt = {WORD_ID: "docx", TXT_ID: "txt"}.get(wparam)
            if fmt:
                trigger(icon, fmt)
        return user32.DefWindowProcW(hwnd, msg, wparam, lparam)

    callback = WNDPROC(wndproc)
    wc = WNDCLASSW()
    wc.lpfnWndProc = ctypes.cast(callback, ctypes.c_void_p)
    wc.hInstance = kernel32.GetModuleHandleW(None)
    wc.lpszClassName = "Wx2WordHotkeyWindow"

    user32.RegisterClassW.argtypes = [ctypes.POINTER(WNDCLASSW)]
    user32.RegisterClassW.restype = wintypes.ATOM
    user32.CreateWindowExW.argtypes = [
        wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD,
        ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int,
        wintypes.HWND, wintypes.HMENU, wintypes.HINSTANCE, wintypes.LPVOID,
    ]
    user32.CreateWindowExW.restype = wintypes.HWND
    user32.RegisterHotKey.argtypes = [wintypes.HWND, ctypes.c_int, wintypes.UINT, wintypes.UINT]
    user32.RegisterHotKey.restype = wintypes.BOOL
    user32.GetMessageW.argtypes = [ctypes.POINTER(MSG), wintypes.HWND, wintypes.UINT, wintypes.UINT]
    user32.GetMessageW.restype = wintypes.LPARAM
    user32.DefWindowProcW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
    user32.DefWindowProcW.restype = wintypes.LPARAM

    user32.RegisterClassW(ctypes.byref(wc))
    hwnd = user32.CreateWindowExW(
        0, wc.lpszClassName, "Wx2WordHotkey", 0,
        0, 0, 0, 0, None, None, wc.hInstance, None,
    )
    if not hwnd:
        log("创建热键窗口失败")
        return False

    for hk_id, candidates in ((WORD_ID, WORD_CANDIDATES), (TXT_ID, TXT_CANDIDATES)):
        for label, modifiers, vk in candidates:
            ctypes.set_last_error(0)
            if user32.RegisterHotKey(hwnd, hk_id, modifiers, vk):
                chosen[hk_id] = label
                break
            log(f"热键 {label} 已被占用（错误码 {ctypes.get_last_error()}）")
    if not chosen:
        log("所有候选热键都被占用")
        return False

    word_label = chosen.get(WORD_ID, "未注册")
    txt_label = chosen.get(TXT_ID, "未注册")
    try:
        icon.title = f"Word {word_label} / TXT {txt_label}"
    except Exception:
        pass
    log(f"全局热键注册成功：Word={word_label}，TXT={txt_label}")
    msg = MSG()
    while True:
        result = user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
        if result <= 0:
            break
        user32.TranslateMessage(ctypes.byref(msg))
        user32.DispatchMessageW(ctypes.byref(msg))
    return True


def start_hotkeys(icon):
    def worker():
        if not _win_hotkey_loop(icon):
            try:
                import keyboard
                keyboard.add_hotkey(HOTKEY, lambda: trigger(icon, "docx"))
                keyboard.add_hotkey("ctrl+alt+t", lambda: trigger(icon, "txt"))
                log("已回退到 keyboard 库监听热键")
                while True:
                    time.sleep(3600)
            except Exception as exc:
                log(f"热键监听全部失败：{exc}")

    threading.Thread(target=worker, daemon=True).start()


def main():
    log("快捷键助手启动")
    menu = pystray.Menu(
        pystray.MenuItem("导出剪贴板文章 → Word", lambda icon, item: trigger(icon, "docx"), default=True),
        pystray.MenuItem("导出剪贴板文章 → TXT", lambda icon, item: trigger(icon, "txt")),
        pystray.MenuItem("打开输出目录", lambda icon, item: open_output_dir()),
        pystray.MenuItem("查看日志", lambda icon, item: subprocess.Popen(["notepad", str(LOG_FILE)])),
        pystray.MenuItem("编辑保存路径配置", lambda icon, item: subprocess.Popen(["notepad", str(CONFIG_FILE)])),
        pystray.MenuItem("退出", lambda icon, item: icon.stop()),
    )
    icon = pystray.Icon("wx2word", make_icon(), "公众号文章导出 Word / TXT", menu)
    start_hotkeys(icon)
    print("快捷键助手已启动：复制文章链接后，按 Word 或 TXT 热键分别导出。")
    print(f"日志文件：{LOG_FILE}")
    icon.run()
    log("快捷键助手退出")


if __name__ == "__main__":
    main()
