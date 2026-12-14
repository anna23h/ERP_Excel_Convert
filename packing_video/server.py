"""本机 HTTP 服务：托管扫码页、收扫码、查询 / 播放 / 下载片段（PRD 5.2 / 5.4）。

只用标准库 http.server。默认只绑 127.0.0.1；开局域网要等第二阶段加密码。
"""
import json
import mimetypes
import os
import socket
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, urlparse

from . import clipper, recorder
from . import store as S


def health(cfg, rec=None, now=None):
    age = recorder.latest_segment_age(cfg, now)
    ok = age is not None and age <= cfg["stale_s"]
    if rec is not None and (rec.proc is None or rec.proc.poll() is not None):
        ok = False
    return {"recording": ok, "desk_id": cfg["desk_id"],
            "segment_age_s": None if age is None else round(age, 1),
            "restarts": rec.restarts if rec else None,
            "last_error": rec.last_error if rec else None}


def parse_client_ts(s, now):
    """扫码页传来的扫码时间（ISO）。离服务器时间超过 1 天视为不可信，用服务器时间。"""
    try:
        ts = S.parse_utc(s)
    except (TypeError, ValueError, AttributeError):
        return now
    return ts if abs(ts - now) < 86400 else now


def make_handler(app):
    cfg, st = app["cfg"], app["store"]

    class H(BaseHTTPRequestHandler):
        server_version = "packing_video/1"

        def log_message(self, fmt, *args):  # 静默逐请求日志
            pass

        def _send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
            if isinstance(body, (dict, list)):
                body = json.dumps(body, ensure_ascii=False).encode("utf-8")
            elif isinstance(body, str):
                body = body.encode("utf-8")
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            if self.command != "HEAD":
                self.wfile.write(body)

        def _file(self, path, ctype):
            with open(path, "rb") as f:
                self._send(200, f.read(), ctype)

        def _json_body(self):
            n = int(self.headers.get("Content-Length") or 0)
            try:
                return json.loads(self.rfile.read(n) or b"{}")
            except ValueError:
                return {}

        # —— GET ——
        def do_GET(self):
            u = urlparse(self.path)
            qs = parse_qs(u.query)
            p = u.path
            if p in ("/", "/query"):
                return self._file(cfg["query_html"], "text/html; charset=utf-8")
            if p == "/scan":
                return self._file(cfg["scan_html"], "text/html; charset=utf-8")
            if p == "/api/health":
                return self._send(200, health(cfg, app.get("recorder")))
            if p == "/api/lookup":
                no = (qs.get("no") or [""])[0].strip().upper()
                if not no:
                    return self._send(400, {"error": "缺运单号"})
                rows = st.lookup(no)
                st.log_access(no, "lookup", self.client_address[0], time.time())
                return self._send(200, {"tracking_no": no, "scans": rows})
            if p == "/api/recent":
                return self._send(200, st.recent())
            if p.startswith("/clip/"):
                return self._clip(p, qs)
            self._send(404, {"error": "not found"})

        do_HEAD = do_GET

        def _clip(self, p, qs):
            try:
                clip = st.get_clip(int(p.rsplit("/", 1)[1]))
            except ValueError:
                clip = None
            if not clip or not clip.get("file_path") or not os.path.exists(clip["file_path"]):
                return self._send(404, {"error": "片段不存在"})
            path, size = clip["file_path"], os.path.getsize(clip["file_path"])
            dl = "dl" in qs
            rng0 = self.headers.get("Range", "")
            if self.command == "GET" and (not rng0 or rng0.startswith("bytes=0-")):   # 播放器拖动产生的后续区间请求不重复记
                st.log_access(clip["tracking_no"], "download" if dl else "view", self.client_address[0], time.time())
            start, end = 0, size - 1
            rng = self.headers.get("Range")
            if rng and rng.startswith("bytes="):
                a, _, b = rng[6:].split(",")[0].partition("-")
                if a:
                    start, end = int(a), (int(b) if b else size - 1)
                elif b:
                    start = max(0, size - int(b))
                end = min(end, size - 1)
                if start > end:
                    self.send_response(416)
                    self.send_header("Content-Range", f"bytes */{size}")
                    self.end_headers()
                    return
            self.send_response(206 if rng else 200)
            self.send_header("Content-Type", mimetypes.guess_type(path)[0] or "video/mp4")
            self.send_header("Accept-Ranges", "bytes")
            self.send_header("Content-Length", str(end - start + 1))
            if rng:
                self.send_header("Content-Range", f"bytes {start}-{end}/{size}")
            if dl:
                name = os.path.basename(path)
                self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(name)}")
            self.end_headers()
            if self.command == "HEAD":
                return
            with open(path, "rb") as f:
                f.seek(start)
                left = end - start + 1
                try:
                    while left > 0:
                        chunk = f.read(min(1 << 20, left))
                        if not chunk:
                            break
                        self.wfile.write(chunk)
                        left -= len(chunk)
                except (ConnectionError, OSError):
                    pass   # 播放器拖动进度时会主动断开

        # —— POST ——
        def do_POST(self):
            p = urlparse(self.path).path
            if p == "/api/scan":
                d = self._json_body()
                code = str(d.get("tracking_no") or "").strip().upper()
                if not code or len(code) > 64 or not code.isascii() or not code.replace("-", "").isalnum():
                    return self._send(400, {"error": "运单号格式不对"})
                now = time.time()
                ts = parse_client_ts(d.get("at"), now)
                sid, dup = st.add_scan(code, ts, d.get("desk_id") or cfg["desk_id"], cfg["dedup_s"],
                                       operator=d.get("operator") or None)
                app["wake"].set()
                return self._send(200, {"ok": True, "scan_id": sid, "dup": dup})
            if p.startswith("/api/retry/"):
                try:
                    scan = st.get_scan(int(p.rsplit("/", 1)[1]))
                except ValueError:
                    scan = None
                if not scan or scan["tracking_no"] == S.PAUSE:
                    return self._send(404, {"error": "没有这次扫码"})
                r = clipper.process_scan(st, cfg, scan, time.time(), force=True)
                st.log_access(scan["tracking_no"], "retry", self.client_address[0], time.time())
                return self._send(200, {"status": r or "not_due", "clip": st.clip_for_scan(scan["id"])})
            self._send(404, {"error": "not found"})

    return H


class ExclusiveServer(ThreadingHTTPServer):
    """独占端口。Windows 上 SO_REUSEADDR 会让第二个进程绑上同一端口，两个进程就会抢摄像头。"""
    allow_reuse_address = False
    daemon_threads = True

    def server_bind(self):
        if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


class PortBusy(OSError):
    """本机端口已被占：通常是录像程序已经开着一个。"""


def base_url(cfg):
    return f"http://{'localhost' if cfg['host'] in ('127.0.0.1', '0.0.0.0') else cfg['host']}:{cfg['port']}"


def clip_loop(app, interval=10):
    cfg, st = app["cfg"], app["store"]
    while not app["stop"].is_set():
        try:
            stats = clipper.run_once(st, cfg)
            if stats:
                app["log"]("片段：" + "，".join(f"{k} {v}" for k, v in stats.items()))
        except Exception as e:  # noqa: BLE001 — 后台线程不能死
            app["log"](f"⚠ clipper 出错：{e}")
        app["wake"].wait(interval)
        app["wake"].clear()


def serve(cfg, with_recorder=True, log=print, source=None, open_browser=False):
    """先占端口再开录像：端口被占 = 已有一个在运行，抛 OSError，不会两个进程抢摄像头。"""
    from . import settings
    settings.ensure_dirs(cfg)
    try:
        httpd = ExclusiveServer((cfg["host"], cfg["port"]), None)
    except OSError as e:
        raise PortBusy(f"端口 {cfg['port']} 已被占用（{e}）") from e
    app = {"cfg": cfg, "store": S.Store(cfg["db_path"]), "log": log,
           "stop": threading.Event(), "wake": threading.Event()}
    if with_recorder:
        app["recorder"] = recorder.Recorder(cfg, log, source)
        app["recorder"].start()
    threading.Thread(target=clip_loop, args=(app,), name="clipper", daemon=True).start()
    httpd.RequestHandlerClass = make_handler(app)
    base = base_url(cfg)
    log(f"扫码页 {base}/scan    查询页 {base}/    数据 {cfg['video_root']}")
    if open_browser:
        import webbrowser
        threading.Timer(1.5, webbrowser.open, (base + "/scan",)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        app["stop"].set()
        app["wake"].set()
        if app.get("recorder"):
            app["recorder"].stop()
        httpd.server_close()
    return app
