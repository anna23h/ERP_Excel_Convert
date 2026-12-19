"""本机 HTTP 服务：托管扫码页、收扫码、查询 / 播放 / 下载片段（PRD 5.2 / 5.4）。

只用标准库 http.server。默认只绑 127.0.0.1；开局域网要等第二阶段加密码。
"""
import json
import mimetypes
import os
import socket
import threading
import time
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, urlparse

from . import clipper, janitor, recorder
from . import store as S

ALERT_SHOW_S = 300      # 最近一次告警在扫码页 / 查询页顶栏挂 5 分钟


def health(cfg, rec=None, now=None, jan=None):
    now = time.time() if now is None else now
    age = recorder.latest_segment_age(cfg, now)
    ok = age is not None and age <= cfg["stale_s"]
    if rec is not None and (rec.proc is None or rec.proc.poll() is not None):
        ok = False
    alert = None
    if rec is not None and rec.last_alert and now - rec.last_alert[0] <= ALERT_SHOW_S:
        alert = rec.last_alert[1]
    out = {"recording": ok, "desk_id": cfg["desk_id"],
           "segment_age_s": None if age is None else round(age, 1),
           "restarts": rec.restarts if rec else None,
           "last_error": rec.last_error if rec else None,
           "blocked": rec.blocked if rec else None,
           "alert": alert}
    out.update(jan.info() if jan else {"disk": None, "disk_free_gib": None, "disk_free_pct": None})
    return out


class H264Jobs:
    """下载时转 H.264（[打包录像] C ④）：一个片段同时只转一次，转好缓存在片段旁。"""

    def __init__(self, cfg):
        self.cfg, self.lock, self.jobs = cfg, threading.Lock(), {}   # clip_id → "converting" / 错误文字

    def state(self, clip):
        path = clip.get("file_path")
        if path and os.path.exists(clipper.h264_path(path)):
            return {"state": "ready"}
        with self.lock:
            j = self.jobs.get(clip["id"])
        if j == "converting":
            return {"state": "converting"}
        return {"state": "failed", "error": j} if j else {"state": "none"}

    def start(self, clip):
        cur = self.state(clip)
        if cur["state"] in ("ready", "converting"):
            return cur
        with self.lock:
            if self.jobs.get(clip["id"]) == "converting":
                return {"state": "converting"}
            self.jobs[clip["id"]] = "converting"

        def work():
            try:
                clipper.to_h264(self.cfg, clip["file_path"])
                res = None
            except Exception as e:  # noqa: BLE001
                res = str(e)[-400:]
            with self.lock:
                if res:
                    self.jobs[clip["id"]] = res
                else:
                    self.jobs.pop(clip["id"], None)

        threading.Thread(target=work, name=f"h264-{clip['id']}", daemon=True).start()
        return {"state": "converting"}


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
                return self._send(200, health(cfg, app.get("recorder"), jan=app.get("janitor")))
            if p == "/api/stats":
                try:
                    days = max(1, min(180, int((qs.get("days") or ["14"])[0])))
                except ValueError:
                    days = 14
                since = (datetime.now() - timedelta(days=days - 1)).strftime("%Y-%m-%d")
                return self._send(200, st.stats(since))
            if p.startswith("/api/h264/"):
                clip = self._clip_row(p)
                if not clip:
                    return self._send(404, {"error": "片段不存在"})
                return self._send(200, app["h264"].state(clip))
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

        def _clip_row(self, p):
            try:
                clip = st.get_clip(int(p.rsplit("/", 1)[1]))
            except ValueError:
                return None
            if not clip or not clip.get("file_path") or not os.path.exists(clip["file_path"]):
                return None
            return clip

        def _clip(self, p, qs):
            clip = self._clip_row(p)
            if not clip:
                return self._send(404, {"error": "片段不存在"})
            path = clip["file_path"]
            h264 = "h264" in qs
            if h264:
                path = clipper.h264_path(path)
                if not os.path.exists(path):
                    return self._send(404, {"error": "H.264 还没转好"})
            size = os.path.getsize(path)
            dl = "dl" in qs
            rng0 = self.headers.get("Range", "")
            if self.command == "GET" and (not rng0 or rng0.startswith("bytes=0-")):   # 播放器拖动产生的后续区间请求不重复记
                action = ("download_h264" if h264 else "download") if dl else "view"
                st.log_access(clip["tracking_no"], action, self.client_address[0], time.time())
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
                name = os.path.basename(clip["file_path"])
                if h264:
                    name = os.path.splitext(name)[0] + "_H264.mp4"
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
                sid, kind = st.add_scan(code, ts, d.get("desk_id") or cfg["desk_id"], cfg["fast_s"],
                                        cfg["closed_max_s"], operator=d.get("operator") or None)
                app["wake"].set()
                return self._send(200, {"ok": True, "scan_id": sid, "kind": kind, "dup": kind == "fast"})
            if p.startswith("/api/h264/"):
                clip = self._clip_row(p)
                if not clip:
                    return self._send(404, {"error": "片段不存在"})
                return self._send(200, app["h264"].start(clip))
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


def janitor_loop(app):
    jan = app["janitor"]
    while not app["stop"].is_set():
        try:
            jan.run_once()
        except Exception as e:  # noqa: BLE001 — 后台线程不能死
            app["log"](f"⚠ janitor 出错：{e}")
        app["stop"].wait(app["cfg"]["janitor_interval_s"])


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
    app["h264"] = H264Jobs(cfg)
    if with_recorder:
        app["recorder"] = recorder.Recorder(cfg, log, source)
    app["janitor"] = janitor.Janitor(cfg, app["store"], app.get("recorder"), log)
    try:   # 先清一轮再开录像：磁盘满时不至于一开就写失败
        app["janitor"].run_once()
    except Exception as e:  # noqa: BLE001
        log(f"⚠ janitor 出错：{e}")
    if with_recorder:
        app["recorder"].start()
    threading.Thread(target=janitor_loop, args=(app,), name="janitor", daemon=True).start()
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
