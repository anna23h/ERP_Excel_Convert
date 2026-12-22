"""本机 HTTP 服务：托管扫码页、收扫码、查询 / 播放 / 下载片段（PRD 5.2 / 5.4）。

只用标准库 http.server。默认只绑 127.0.0.1；开局域网要等第二阶段加密码。
窗口程序（[打包录像] D）：Service 可启动 / 停止（窗口关掉时正常收尾录像）；/app 是窗口里的整页
（app.html + 扫码回流.html 的整段脚本，扫码规则、存档、导出只有一份），另有预览图、设置、摄像头档位接口。
"""
import json
import mimetypes
import os
import re
import socket
import sys
import threading
import time
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, quote, urlparse

from . import clipper, janitor, recorder, settings
from . import store as S

ALERT_SHOW_S = 300      # 最近一次告警在扫码页 / 查询页顶栏挂 5 分钟
PREVIEW_MAX_AGE_S = 5   # 预览图超过 5 秒没更新 = 没有画面（不显示旧画面）
SCAN_SCRIPT = "<!--SCAN_SCRIPT-->"


def render_app(cfg):
    """窗口整页：app.html 的占位换成扫码回流.html 的 <script> 整段（只取不改，file:// 双击仍是原页面）。"""
    with open(cfg["app_html"], encoding="utf-8") as f:
        page = f.read()
    with open(cfg["scan_html"], encoding="utf-8") as f:
        scan = f.read()
    m = re.search(r"<script>(.*)</script>", scan, re.S)
    if not m or SCAN_SCRIPT not in page:
        raise ValueError("扫码页脚本或 app.html 占位找不到")
    return page.replace(SCAN_SCRIPT, "<script>" + m.group(1) + "</script>")


def preview_age(cfg, now=None):
    try:
        return (time.time() if now is None else now) - os.path.getmtime(cfg["preview_path"])
    except (OSError, KeyError):
        return None


def recent_rows(st, cfg, limit=30):
    """最近扫码 + 每单打包时长（秒）：有结束码 = 结束 − 开始；否则 = 同台下一次扫码 − 开始（最多 timeout_s）；还在打 = None。"""
    rows = st.recent(limit)
    newer = {}                                   # desk → 更新一次扫码的时刻（rows 按时间倒序）
    for r in rows:
        t = S.parse_utc(r["scanned_at_utc"])
        if r.get("end_at_utc"):
            r["dur_s"] = round(S.parse_utc(r["end_at_utc"]) - t)
        elif r["desk_id"] in newer:
            r["dur_s"] = round(min(newer[r["desk_id"]] - t, cfg["timeout_s"]))
        else:
            r["dur_s"] = None
        newer[r["desk_id"]] = t
    return rows


def health(cfg, rec=None, now=None, jan=None):
    now = time.time() if now is None else now
    page = preview_age(cfg, now)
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
           "state": rec.state if rec else None,          # recording / paused / stopped（手动，[打包录像] E）
           "alert": alert,
           "preview": bool(cfg.get("preview")) and page is not None and page <= PREVIEW_MAX_AGE_S}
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
            if p == "/app":
                return self._send(200, render_app(cfg), "text/html; charset=utf-8")
            if p == "/api/preview.jpg":
                # 窗口约每 0.1 秒问一次，带上已有那张的 mtime（after）：没换新图回 204，有新图马上给 → 不卡、也不白传
                age = preview_age(cfg)
                if not cfg.get("preview") or age is None or age > PREVIEW_MAX_AGE_S:
                    return self._send(404, {"error": "没有画面"})
                try:
                    mt = str(os.stat(cfg["preview_path"]).st_mtime_ns)
                    if (qs.get("after") or [""])[0] == mt:
                        return self._send(204, b"", extra={"X-Mtime": mt})
                    with open(cfg["preview_path"], "rb") as f:
                        return self._send(200, f.read(), "image/jpeg", extra={"X-Mtime": mt})
                except OSError:
                    return self._send(404, {"error": "没有画面"})
            if p == "/api/settings":
                return self._send(200, settings_view(app))
            if p == "/api/cameras":
                return self._send(200, {"cameras": recorder.list_cameras(cfg["ffmpeg"])})
            if p == "/api/camera_modes":
                cam = (qs.get("camera") or [""])[0]
                return self._send(200, {"modes": recorder.list_modes(cfg["ffmpeg"], cam) if cam else []})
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
                try:
                    n = max(1, min(100, int((qs.get("limit") or ["30"])[0])))
                except ValueError:
                    n = 30
                return self._send(200, recent_rows(st, cfg, n))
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
            if p == "/api/settings":
                try:
                    return self._send(200, apply_settings(app, self._json_body()))
                except ValueError as e:
                    return self._send(400, {"error": str(e)})
            if p == "/api/record":                   # 顶栏 开始 / 暂停 / 继续 / 停止（[打包录像] E）
                rec = app.get("recorder")
                act = self._json_body().get("action")
                if rec is None or act not in ("start", "pause", "stop"):
                    return self._send(400, {"error": "没有录像程序" if rec is None else "action 只能是 start / pause / stop"})
                if act == "start":
                    rec.resume()
                else:     # 收尾 ffmpeg 要几秒，放后台；页面看 /api/health.state
                    threading.Thread(target=rec.hold, args=("paused" if act == "pause" else "stopped",),
                                     name="recorder-hold", daemon=True).start()
                    rec.hold_state = "paused" if act == "pause" else "stopped"
                st.log_access("-", "record_" + act, self.client_address[0], time.time())
                return self._send(200, {"ok": True, "state": rec.state})
            if p == "/api/open_folder":              # 设置页「打开文件夹」：本机资源管理器打开录像目录（服务只绑 127.0.0.1）
                try:
                    open_folder(cfg["video_root"])
                except OSError as e:
                    return self._send(500, {"error": f"打不开：{e}"})
                return self._send(200, {"ok": True, "path": cfg["video_root"]})
            if p == "/api/show":                     # 第二次双击图标：把已开的窗口调到前面
                hook = app.get("on_show")
                if hook:
                    hook()
                return self._send(200, {"ok": bool(hook)})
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


def open_folder(path):
    os.makedirs(path, exist_ok=True)
    if os.name == "nt":
        os.startfile(path)  # noqa: S606 — 本机资源管理器
    else:
        import subprocess
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", path])


def settings_view(app):
    """「设置」页要显示的当前值。saved = 本机已在窗口里保存过（首次安装还没选摄像头时页面直接可编辑）。"""
    cfg = app["cfg"]
    auto = app.get("autostart")
    ui = settings.load_ui()
    return {"values": {k: cfg.get(k) for k in settings.UI_KEYS},
            "saved": "camera" in ui,
            "autostart": auto[0]() if auto else None,      # None = 不是安装版，不显示这个勾
            "cameras": recorder.list_cameras(cfg["ffmpeg"]),
            "settings_path": settings.settings_path()}


_SIZE_RE = re.compile(r"^\d{3,4}x\d{3,4}$")
_DESK_RE = re.compile(r"^[A-Za-z0-9_-]{1,16}$")


def clean_settings(d):
    """校验「设置」页提交的值；不对抛 ValueError（中文，原样给页面显示）。"""
    out = {}
    if "camera" in d:
        if not str(d["camera"] or "").strip():
            raise ValueError("请选择摄像头")
        out["camera"] = str(d["camera"]).strip()
    if "video_size" in d:
        if not _SIZE_RE.match(str(d["video_size"] or "")):
            raise ValueError("分辨率格式不对")
        out["video_size"] = d["video_size"]
    if "framerate" in d:
        try:
            fps = int(d["framerate"])
        except (TypeError, ValueError):
            fps = 0
        if not 1 <= fps <= 60:
            raise ValueError("帧率不对")
        out["framerate"] = fps
    if "input_format" in d:
        out["input_format"] = d["input_format"] or None
    if "desk_id" in d:
        desk = str(d["desk_id"] or "").strip().upper()
        if not _DESK_RE.match(desk):
            raise ValueError("打包台编号只能用字母、数字、- 和 _，最多 16 个字")
        out["desk_id"] = desk
    if "video_root" in d:
        root = str(d["video_root"] or "").strip()
        if not root or not os.path.isabs(root):
            raise ValueError("录像保存位置要写完整路径，例如 D:\\video")
        out["video_root"] = root
    if "preview" in d:
        out["preview"] = bool(d["preview"])
    if "record_on_start" in d:
        out["record_on_start"] = bool(d["record_on_start"])
    if "frame_box" in d:
        b = d["frame_box"]
        if b is not None:
            try:
                b = {k: round(min(1.0, max(0.0, float(b[k]))), 4) for k in ("x", "y", "w", "h")}
            except (TypeError, KeyError, ValueError):
                raise ValueError("取景框数据不对") from None
            if b["w"] < 0.05 or b["h"] < 0.05:
                raise ValueError("取景框太小")
        out["frame_box"] = b
    return out


RESTART_KEYS = ("camera", "video_size", "framerate", "input_format", "desk_id", "preview")


def apply_settings(app, d):
    """保存「设置」页，能马上生效的马上生效：摄像头 / 档位 / 台号 / 预览 → 录像收尾后按新设置重开；
    取景框只是屏幕上的框；保存目录要重开程序才换（库、分段、片段都在那里）。"""
    cfg = app["cfg"]
    vals = clean_settings(d)
    auto = app.get("autostart")
    if "autostart" in d and auto:
        auto[1](bool(d["autostart"]))
    settings.save_ui(vals)
    new = settings.load(app.get("overrides"))
    changed = [k for k in RESTART_KEYS if new.get(k) != cfg.get(k)]
    root_changed = os.path.normcase(os.path.abspath(new["video_root"])) != os.path.normcase(os.path.abspath(cfg["video_root"]))
    for k in settings.UI_KEYS + ("gop",):
        if k != "video_root":
            cfg[k] = new[k]
    cfg["preview_path"] = os.path.join(os.path.dirname(cfg["preview_path"]), f"{cfg['desk_id']}.jpg")
    settings.ensure_dirs(cfg)
    rec = app.get("recorder")
    if changed and rec is not None:
        app["log"]("设置已改（" + "、".join(changed) + "），录像按新设置重开")
        threading.Thread(target=rec.restart, args=(cfg,), name="recorder-restart", daemon=True).start()
    if "desk_id" in changed and app.get("on_title"):
        app["on_title"](cfg["desk_id"])
    msg = "已保存" + ("，录像正在按新设置重新开始" if changed and rec is not None else "")
    if root_changed:
        msg += "。录像保存位置要关掉程序再打开才换过去"
    return {"ok": True, "message": msg, "restarted": bool(changed and rec is not None), "root_pending": root_changed}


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


class Service:
    """录像 + 清理 + 截取 + HTTP 服务。构造时先占端口：端口被占 = 已有一个在运行，抛 PortBusy，不会两个进程抢摄像头。"""

    def __init__(self, cfg, with_recorder=True, log=print, source=None, hold=None, **hooks):
        """hold="stopped"：录像程序先不开摄像头，等 /api/record start（窗口程序默认这样，[打包录像] E）。"""
        settings.ensure_dirs(cfg)
        try:
            self.httpd = ExclusiveServer((cfg["host"], cfg["port"]), None)
        except OSError as e:
            raise PortBusy(f"端口 {cfg['port']} 已被占用（{e}）") from e
        self.cfg, self.log = cfg, log
        app = {"cfg": cfg, "store": S.Store(cfg["db_path"]), "log": log,
               "stop": threading.Event(), "wake": threading.Event()}
        app.update(hooks)                 # autostart=(get, set) / on_show / on_title / overrides：窗口程序给
        app["h264"] = H264Jobs(cfg)
        if with_recorder:
            app["recorder"] = recorder.Recorder(cfg, log, source)
            app["recorder"].hold_state = hold
        app["janitor"] = janitor.Janitor(cfg, app["store"], app.get("recorder"), log)
        self.app = app
        self.httpd.RequestHandlerClass = make_handler(app)
        self._http = None

    def start(self, http_thread=True):
        app, log = self.app, self.log
        try:   # 先清一轮再开录像：磁盘满时不至于一开就写失败
            app["janitor"].run_once()
        except Exception as e:  # noqa: BLE001
            log(f"⚠ janitor 出错：{e}")
        if app.get("recorder"):
            app["recorder"].start()
        threading.Thread(target=janitor_loop, args=(app,), name="janitor", daemon=True).start()
        threading.Thread(target=clip_loop, args=(app,), name="clipper", daemon=True).start()
        base = base_url(self.cfg)
        log(f"窗口页 {base}/app    扫码页 {base}/scan    查询页 {base}/    数据 {self.cfg['video_root']}")
        if http_thread:
            self._http = threading.Thread(target=self.httpd.serve_forever, name="http", daemon=True)
            self._http.start()
        return self

    def stop(self):
        """收尾：先停录像（ffmpeg 正常写完最后一段），再关服务。"""
        app = self.app
        app["stop"].set()
        app["wake"].set()
        if app.get("recorder"):
            app["recorder"].stop()
        if self._http:
            self.httpd.shutdown()
        self.httpd.server_close()
        self.log("已停止")


def serve(cfg, with_recorder=True, log=print, source=None, open_browser=False):
    """命令行 / 老用法：前台跑到 Ctrl+C。"""
    svc = Service(cfg, with_recorder, log, source).start(http_thread=False)
    if open_browser:
        import webbrowser
        threading.Timer(1.5, webbrowser.open, (base_url(cfg) + "/scan",)).start()
    try:
        svc.httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        svc.stop()
    return svc.app
