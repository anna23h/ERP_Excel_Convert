"""recorder：ffmpeg 连续录像，按 segment_time 分段写 mkv（PRD 5.1），退出后自动重启。

画面冻结（ffmpeg 还活着、分段却 freeze_s 秒不变大：取帧卡住 / 摄像头掉线）→ 杀掉重启（[打包录像] C ③）。
ffmpeg 退出时按 logs/ffmpeg.log 最后一次的输出认常见故障（找不到摄像头 / 分辨率不支持 / 被占用），告警里给中文说明。
磁盘腾不出空间时 janitor 调 block() 暂停录像，空间回来 unblock() 再录。

dshow 采集 → drawtext 叠「台号 + 本地时间」水印 → 硬件 HEVC → segment mkv。
参数用列表传给 subprocess（不经 shell），所以只需 ffmpeg 滤镜层的转义，不需要 .bat 的 %% 转义。
"""
import os
import re
import subprocess
import threading
import time
from datetime import datetime

NO_WIN = getattr(subprocess, "CREATE_NO_WINDOW", 0)
HW_ENCODERS = ("hevc_qsv", "hevc_amf", "hevc_nvenc")
_JOB = None


def _kill_with_parent(proc):
    """Windows：把 ffmpeg 放进「主进程一退出就结束全部成员」的作业对象。

    关掉控制台窗口 / 任务管理器结束 PackingVideo 时，隐藏窗口的 ffmpeg 收不到关闭信号，
    会残留并占着摄像头，下次启动就录不了。作业句柄随主进程关闭 → 系统结束 ffmpeg。
    """
    global _JOB
    if os.name != "nt":
        return
    import ctypes
    from ctypes import wintypes
    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateJobObjectW.restype = wintypes.HANDLE
    k32.OpenProcess.restype = wintypes.HANDLE
    if _JOB is None:
        class LIMIT(ctypes.Structure):
            _fields_ = [("PerProcessUserTimeLimit", ctypes.c_int64), ("PerJobUserTimeLimit", ctypes.c_int64),
                        ("LimitFlags", wintypes.DWORD), ("MinimumWorkingSetSize", ctypes.c_size_t),
                        ("MaximumWorkingSetSize", ctypes.c_size_t), ("ActiveProcessLimit", wintypes.DWORD),
                        ("Affinity", ctypes.c_size_t), ("PriorityClass", wintypes.DWORD),
                        ("SchedulingClass", wintypes.DWORD)]

        class IO(ctypes.Structure):
            _fields_ = [(n, ctypes.c_uint64) for n in ("r", "w", "o", "rb", "wb", "ob")]

        class EXT(ctypes.Structure):
            _fields_ = [("Basic", LIMIT), ("Io", IO), ("ProcessMemoryLimit", ctypes.c_size_t),
                        ("JobMemoryLimit", ctypes.c_size_t), ("PeakProcessMemoryUsed", ctypes.c_size_t),
                        ("PeakJobMemoryUsed", ctypes.c_size_t)]

        job = k32.CreateJobObjectW(None, None)
        info = EXT()
        info.Basic.LimitFlags = 0x2000          # JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        if not job or not k32.SetInformationJobObject(job, 9, ctypes.byref(info), ctypes.sizeof(info)):
            return                              # 9 = JobObjectExtendedLimitInformation；失败就不绑，录像照常
        _JOB = job
    h = k32.OpenProcess(0x0001 | 0x0100, False, proc.pid)   # PROCESS_TERMINATE | PROCESS_SET_QUOTA
    if h:
        k32.AssignProcessToJobObject(_JOB, h)
        k32.CloseHandle(h)


def _ff_path(p):
    """Windows 路径 → drawtext 里能用的写法：正斜杠，盘符冒号转义。"""
    return p.replace("\\", "/").replace(":", r"\:")


def drawtext(cfg):
    text = f"{cfg['desk_id']} %{{localtime\\:%Y-%m-%d %H\\\\\\:%M\\\\\\:%S}}"
    opts = [f"text='{text}'", "x=30", "y=30", f"fontsize={cfg['fontsize']}", "fontcolor=white",
            "box=1", "boxcolor=black@0.6", "boxborderw=8"]
    if cfg.get("fontfile") and os.path.exists(cfg["fontfile"]):
        opts.insert(0, f"fontfile='{_ff_path(cfg['fontfile'])}'")
    return "drawtext=" + ":".join(opts)


def encoder_args(enc, cfg):
    g = ["-g", str(cfg["gop"])]
    if enc == "libx265":
        return ["-c:v", "libx265", "-preset", "veryfast", "-b:v", cfg["bitrate"], "-pix_fmt", "yuv420p",
                "-x265-params", f"keyint={cfg['gop']}:min-keyint={cfg['gop']}:scenecut=0:log-level=error"]
    if enc == "libx264":   # 只给测试 / 没有 HEVC 的机器兜底
        return ["-c:v", "libx264", "-preset", "veryfast", "-b:v", cfg["bitrate"], "-pix_fmt", "yuv420p",
                "-sc_threshold", "0"] + g
    return ["-c:v", enc, "-b:v", cfg["bitrate"], "-pix_fmt", "nv12"] + g


def probe_encoder(cfg, log=print):
    """依次试硬件 HEVC 编码器，真编 5 帧确认能用；都不行退 libx265。"""
    if cfg["encoder"] != "auto":
        return cfg["encoder"]
    for enc in HW_ENCODERS:
        cmd = [cfg["ffmpeg"], "-hide_banner", "-loglevel", "error", "-f", "lavfi", "-i",
               "testsrc2=size=1280x720:rate=15", "-frames:v", "5"] + encoder_args(enc, cfg) + ["-f", "null", "-"]
        r = subprocess.run(cmd, capture_output=True, creationflags=NO_WIN)
        if r.returncode == 0:
            log(f"编码器：{enc}（硬件）")
            return enc
    log("编码器：没有可用的硬件 HEVC，退回 libx265（CPU 占用高，4K 可能掉帧）")
    return "libx265"


def build_cmd(cfg, encoder, source=None):
    """source=None → dshow 摄像头；测试时可传 ['-f','lavfi','-i','testsrc2=...'] 之类。"""
    if source is None:
        source = ["-f", "dshow", "-rtbufsize", cfg["rtbufsize"], "-video_size", cfg["video_size"],
                  "-framerate", str(cfg["framerate"])]
        if cfg.get("input_format"):
            source += ["-vcodec", cfg["input_format"]]
        source += ["-i", f"video={cfg['camera']}"]
    pattern = os.path.join(cfg["segments_dir"], f"{cfg['desk_id']}_%Y%m%d_%H%M%S.mkv")
    return ([cfg["ffmpeg"], "-hide_banner", "-loglevel", "warning", "-nostdin", "-y"] + source +
            ["-an", "-vf", drawtext(cfg)] + encoder_args(encoder, cfg) +
            ["-f", "segment", "-segment_time", str(cfg["segment_time"]), "-segment_atclocktime", "1",
             "-strftime", "1", "-reset_timestamps", "1", "-segment_format", "matroska", pattern])


def last_run_log(errlog, max_bytes=20000):
    """ffmpeg.log 里最后一次启动（最后一个 === 标记之后）的输出；读不到返回空串。"""
    try:
        with open(errlog, "rb") as f:
            f.seek(0, os.SEEK_END)
            f.seek(max(0, f.tell() - max_bytes))
            text = f.read().decode("utf-8", errors="replace")
    except OSError:
        return ""
    return text.rsplit("\n=== ", 1)[-1]


def list_cameras(ffmpeg):
    """本机 dshow 视频设备名；ffmpeg 跑不起来返回 None。"""
    try:
        r = subprocess.run([ffmpeg, "-hide_banner", "-list_devices", "true", "-f", "dshow", "-i", "dummy"],
                           capture_output=True, text=True, encoding="utf-8", errors="replace",
                           timeout=15, creationflags=NO_WIN)
    except (OSError, subprocess.SubprocessError):
        return None
    return re.findall(r'"([^"]+)" \(video\)', r.stderr)


def diagnose(text, cfg, cameras=None):
    """按 ffmpeg 输出认常见故障，返回给仓库同事看的中文说明；认不出返回 None。

    cameras：callable，返回本机摄像头名列表（只在「找不到摄像头」时才调，省一次 ffmpeg）。
    """
    m = re.search(r"Could not find video device with name \[(.+?)\]", text)
    if m:
        names = cameras() if cameras else None
        if names:
            have = "本机能用的摄像头：" + "、".join(names)
        elif names is not None:
            have = "本机一个摄像头都没认到"
        else:
            have = "运行 PackingVideo.exe probe 看本机摄像头名"
        return (f"找不到摄像头「{m.group(1)}」（{have}）。检查摄像头 USB 线是否插好；"
                "换了摄像头就把 config.py 里的 camera 改成上面的名字")
    if "Could not set video options" in text:
        fmt = f"{cfg['video_size']} @ {cfg['framerate']} 帧" + (f" / {cfg['input_format']}" if cfg.get("input_format") else "")
        return (f"摄像头「{cfg['camera']}」不支持 config.py 里的画面设置（{fmt}）。"
                "运行 PackingVideo.exe probe 看它支持的分辨率和帧率，改 video_size / framerate")
    if "Could not run graph" in text or ("dshow" in text and "Could not find codec parameters" in text):
        return (f"摄像头「{cfg['camera']}」打开了但拿不到画面：多半被别的程序占用"
                "（Windows 相机、Teams / 视频会议、另一个 PackingVideo 窗口），关掉它们；不行就拔插摄像头")
    return None


def _signed(code):
    """Windows 把 ffmpeg 的负数退出码报成无符号（-5 → 4294967291），转回来好查。"""
    return code - (1 << 32) if code is not None and code >= (1 << 31) else code


def write_alert(cfg, msg, log=print):
    """告警：打到控制台 + 追加 logs/alerts.log。"""
    line = f"{datetime.now().isoformat(timespec='seconds')} [{cfg['desk_id']}] {msg}"
    log("⚠ " + line)
    try:
        with open(os.path.join(cfg["logs_dir"], "alerts.log"), "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


def newest_segment_sig(cfg):
    """本台最新分段的 (文件名, 大小)；没有分段返回 None。文件名带时间，按名排序即按时间。"""
    try:
        names = sorted(n for n in os.listdir(cfg["segments_dir"])
                       if n.upper().startswith(cfg["desk_id"].upper() + "_") and n.lower().endswith(".mkv"))
    except OSError:
        return None
    if not names:
        return None
    try:
        return names[-1], os.path.getsize(os.path.join(cfg["segments_dir"], names[-1]))
    except OSError:
        return None


class FreezeWatch:
    """喂 (时刻, 最新分段签名)；签名 freeze_s 秒没变（含一直没有分段）→ frozen。"""

    def __init__(self, freeze_s, started):
        self.freeze_s = freeze_s
        self.sig, self.changed = None, started

    def feed(self, now, sig):
        if sig != self.sig:
            self.sig, self.changed = sig, now
            return False
        return now - self.changed > self.freeze_s


class Recorder:
    """守护 ffmpeg：退出后 restart_delay_s 秒重启；画面冻结杀掉重启；每次都写告警日志。"""

    def __init__(self, cfg, log=print, source=None):
        self.cfg, self.log, self.source = cfg, log, source
        self.proc = None
        self.encoder = None
        self.restarts = 0
        self.last_error = None
        self.last_alert = None       # (epoch, 文字)：给扫码页 / 查询页顶栏
        self.blocked = None          # 非 None = 暂停录像的原因（磁盘腾不出空间）
        self._stop = threading.Event()

    def alert(self, msg):
        self.last_alert = (time.time(), msg)
        write_alert(self.cfg, msg, self.log)

    def block(self, reason):
        """暂停录像（不重启），直到 unblock()。"""
        if self.blocked is None:
            self.alert("暂停录像：" + reason)
        self.blocked = reason
        p = self.proc
        if p and p.poll() is None:
            p.terminate()

    def unblock(self):
        if self.blocked is not None:
            self.blocked = None
            self.alert("磁盘空间恢复，继续录像")

    def _wait(self, proc, started):
        """等 ffmpeg 退出；中途发现画面冻结就杀掉。返回 (退出码, 是否冻结)。"""
        watch = FreezeWatch(self.cfg["freeze_s"], started)
        step = max(1.0, min(5.0, self.cfg["freeze_s"] / 6))
        while True:
            try:
                return proc.wait(step), False
            except subprocess.TimeoutExpired:
                pass
            if self.blocked is None and watch.feed(time.time(), newest_segment_sig(self.cfg)):
                proc.kill()
                return proc.wait(), True

    def run(self):
        self.encoder = self.encoder or probe_encoder(self.cfg, self.log)
        errlog = os.path.join(self.cfg["logs_dir"], "ffmpeg.log")
        while not self._stop.is_set():
            if self.blocked is not None:
                self.last_error = self.blocked
                self._stop.wait(10)
                continue
            cmd = build_cmd(self.cfg, self.encoder, self.source)
            started = time.time()
            with open(errlog, "a", encoding="utf-8") as ef:
                ef.write(f"\n=== {datetime.now().isoformat(timespec='seconds')} start: {' '.join(cmd)}\n")
                ef.flush()
                self.proc = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=ef,
                                             creationflags=NO_WIN)
                _kill_with_parent(self.proc)
                code, frozen = self._wait(self.proc, started)
            if self._stop.is_set() or self.blocked is not None:
                continue
            self.restarts += 1
            if frozen:
                self.last_error = f"画面冻结：录像分段 {self.cfg['freeze_s']} 秒没有变大（取帧卡住 / 摄像头掉线），已强制结束"
            else:
                hint = diagnose(last_run_log(errlog), self.cfg, lambda: list_cameras(self.cfg["ffmpeg"]))
                self.last_error = ((hint + "；" if hint else "") +
                                   f"ffmpeg 退出码 {_signed(code)}，运行 {time.time() - started:.0f} 秒（详见 logs/ffmpeg.log）")
            self.alert("录像中断：" + self.last_error + f"；{self.cfg['restart_delay_s']} 秒后重启")
            self._stop.wait(self.cfg["restart_delay_s"])

    def start(self):
        t = threading.Thread(target=self.run, name="recorder", daemon=True)
        t.start()
        return t

    def stop(self):
        self._stop.set()
        p = self.proc
        if p and p.poll() is None:
            try:   # 正常收尾让最后一段 mkv 写完整；不响应再强杀
                p.terminate()
                p.wait(10)
            except Exception:  # noqa: BLE001
                p.kill()


def latest_segment_age(cfg, now=None):
    """最新分段距今多少秒没更新；没有分段返回 None。"""
    now = time.time() if now is None else now
    try:
        names = [n for n in os.listdir(cfg["segments_dir"])
                 if n.upper().startswith(cfg["desk_id"].upper() + "_") and n.lower().endswith(".mkv")]
    except OSError:
        return None
    if not names:
        return None
    newest = max(os.path.getmtime(os.path.join(cfg["segments_dir"], n)) for n in names)
    return now - newest
