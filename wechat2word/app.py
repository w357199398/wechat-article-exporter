# -*- coding: utf-8 -*-
"""本地网页服务：粘贴公众号文章链接，一键导出 Word（含图）或 TXT。

后台托盘运行：HTTP 服务在子线程，主线程显示托盘图标，可随时打开网页 / 退出。
用 pythonw.exe 启动时没有控制台窗口。
"""

from __future__ import annotations

import json
import subprocess
import sys
import threading
import traceback
import urllib.parse
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
import pystray

BASE = Path(__file__).resolve().parent
ROOT = BASE.parent
sys.path.insert(0, str(BASE))

from exporter import ExportError, export_article, export_txt  # noqa: E402
from paths import OUTPUT_DIR, TXT_OUTPUT_DIR  # noqa: E402

PORT = 8765
LOG_FILE = BASE / "app.log"

# pythonw.exe 下 stdout/stderr 可能为 None，重定向到日志文件避免 print 抛错
if sys.stdout is None:
    sys.stdout = open(LOG_FILE, "a", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(LOG_FILE, "a", encoding="utf-8")


def log(message: str):
    line = f"[{datetime.now():%Y-%m-%d %H:%M:%S}] {message}"
    try:
        with LOG_FILE.open("a", encoding="utf-8") as fh:
            fh.write(line + "\n")
    except Exception:
        pass


class Handler(BaseHTTPRequestHandler):
    server_version = "Wechat2Word/1.0"

    def log_message(self, fmt, *args):
        log("[HTTP] " + (fmt % args))

    def _send(self, status: int, body: bytes, content_type: str, extra: dict | None = None):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for key, value in (extra or {}).items():
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def _send_json(self, status: int, payload: dict):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self._send(status, body, "application/json; charset=utf-8")

    def do_GET(self):
        parsed = urllib.parse.urlparse(self.path)
        path = urllib.parse.unquote(parsed.path)

        if path in ("/", "/index.html"):
            body = (BASE / "index.html").read_bytes()
            self._send(200, body, "text/html; charset=utf-8")
            return

        if path == "/favicon.ico":
            self._send(204, b"", "image/x-icon")
            return

        if path == "/download":
            query = urllib.parse.parse_qs(parsed.query)
            name = query.get("name", [""])[0]
            dir_raw = query.get("dir", [""])[0]
            if not name or Path(name).name != name:
                self._send_json(400, {"error": "无效的文件名"})
                return
            try:
                base_dir = Path(dir_raw).expanduser().resolve() if dir_raw else OUTPUT_DIR
            except Exception:
                base_dir = OUTPUT_DIR
            file_path = base_dir / name
            if file_path.parent != base_dir or not file_path.is_file():
                self._send_json(404, {"error": "文件不存在"})
                return
            body = file_path.read_bytes()
            quoted = urllib.parse.quote(name)
            content_type = (
                "text/plain; charset=utf-8" if name.lower().endswith(".txt")
                else "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
            self._send(
                200, body, content_type,
                {"Content-Disposition": f"attachment; filename*=UTF-8''{quoted}"},
            )
            return

        self._send_json(404, {"error": "页面不存在"})

    def do_POST(self):
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path not in ("/api/export", "/api/export-txt"):
            self._send_json(404, {"error": "接口不存在"})
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
            raw_body = self.rfile.read(length)
            try:
                payload = json.loads(raw_body.decode("utf-8"))
            except UnicodeDecodeError:
                # 某些本地调用方可能用 GBK 编码提交中文路径
                payload = json.loads(raw_body.decode("gbk", errors="replace"))
            url = (payload.get("url") or "").strip()
            if not url:
                self._send_json(400, {"error": "请先粘贴文章链接"})
                return

            if parsed.path == "/api/export-txt":
                raw_dir = str(payload.get("output_dir") or "").strip()
                if raw_dir:
                    try:
                        out_dir = Path(raw_dir).expanduser().resolve()
                        out_dir.mkdir(parents=True, exist_ok=True)
                    except Exception as exc:
                        self._send_json(400, {"error": f"保存路径不可用：{exc}"})
                        return
                else:
                    out_dir = TXT_OUTPUT_DIR
                result = export_txt(
                    url, out_dir,
                    include_image_urls=bool(payload.get("include_image_urls", False)),
                )
                result["download_url"] = (
                    "/download?dir=" + urllib.parse.quote(str(out_dir))
                    + "&name=" + urllib.parse.quote(result["filename"])
                )
                self._send_json(200, result)
                return

            keep_links = bool(payload.get("keep_links", True))
            try:
                max_width = float(payload.get("max_width", 6.0))
            except (TypeError, ValueError):
                max_width = 6.0
            max_width = max(3.0, min(max_width, 6.5))

            result = export_article(
                url, OUTPUT_DIR, keep_links=keep_links, max_width=max_width
            )
            result["download_url"] = "/download?name=" + urllib.parse.quote(result["filename"])
            self._send_json(200, result)
        except ExportError as exc:
            self._send_json(400, {"error": str(exc)})
        except Exception:
            traceback.print_exc()
            self._send_json(500, {"error": "导出过程出错，请查看控制台日志"})


def make_icon() -> Image.Image:
    img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((1, 1, 63, 63), radius=12, fill=(37, 99, 235, 255))
    try:
        font = ImageFont.truetype("arialbd.ttf", 40)
    except OSError:
        font = ImageFont.load_default()
    d.text((32, 30), "W", font=font, fill="white", anchor="mm")
    return img


def open_browser(_icon=None, _item=None):
    webbrowser.open(f"http://127.0.0.1:{PORT}/")


def open_output_dir(_icon=None, _item=None):
    try:
        subprocess.Popen(["explorer", str(OUTPUT_DIR)])
    except Exception:
        pass


def main():
    log(f"网页服务启动：http://127.0.0.1:{PORT}/  Word目录={OUTPUT_DIR}  TXT目录={TXT_OUTPUT_DIR}")
    try:
        server = ThreadingHTTPServer(("127.0.0.1", PORT), Handler)
    except OSError as exc:
        log(f"端口 {PORT} 启动失败（可能已有一个实例在运行）：{exc}")
        return

    # HTTP 服务放到后台线程，主线程交给托盘图标
    threading.Thread(target=server.serve_forever, daemon=True).start()

    def on_exit(icon, item):
        log("网页服务退出")
        server.shutdown()
        icon.stop()

    menu = pystray.Menu(
        pystray.MenuItem("打开工具网页", open_browser, default=True),
        pystray.MenuItem("打开输出目录", open_output_dir),
        pystray.MenuItem("查看日志", lambda i, item: subprocess.Popen(["notepad", str(LOG_FILE)])),
        pystray.MenuItem("退出", on_exit),
    )
    icon = pystray.Icon("wx2word_web", make_icon(), "公众号导出工具（网页版）", menu)
    threading.Timer(0.6, open_browser).start()  # 启动后自动打开浏览器
    icon.run()


if __name__ == "__main__":
    main()
