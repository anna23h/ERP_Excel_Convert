"""recorder：ffmpeg 连续录像，按 segment_time 分段写 mkv（PRD 5.1），退出后自动重启。

dshow 采集 → drawtext 叠「台号 + 本地时间」水印 → 硬件 HEVC → segment mkv。
参数用列表传给 subprocess（不经 shell），所以只需 ffmpeg 滤镜层的转义，不需要 .bat 的 %% 转义。
"""
import os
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


class Recorder:
    """守护 ffmpeg：退出后 restart_delay_s 秒重启，每次退出写告警日志。"""

    def __init__(self, cfg, log=print, source=None):
        self.cfg, self.log, self.source = cfg, log, source
        self.proc = None
        self.encoder = None
        self.restarts = 0
        self.last_error = None
        self._stop = threading.Event()

    def alert(self, msg):
        line = f"{datetime.now().isoformat(timespec='seconds')} [{self.cfg['desk_id']}] {msg}"
        self.log("⚠ " + line)
        try:
            with open(os.path.join(self.cfg["logs_dir"], "alerts.log"), "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except OSError:
            pass

    def run(self):
        self.encoder = self.encoder or probe_encoder(self.cfg, self.log)
        errlog = os.path.join(self.cfg["logs_dir"], "ffmpeg.log")
        while not self._stop.is_set():
            cmd = build_cmd(self.cfg, self.encoder, self.source)
            started = time.time()
            with open(errlog, "a", encoding="utf-8") as ef:
                ef.write(f"\n=== {datetime.now().isoformat(timespec='seconds')} start: {' '.join(cmd)}\n")
                ef.flush()
                self.proc = subprocess.Popen(cmd, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=ef,
                                             creationflags=NO_WIN)
                _kill_with_parent(self.proc)
                code = self.proc.wait()
            if self._stop.is_set():
                break
            self.restarts += 1
            self.last_error = f"ffmpeg 退出码 {code}，运行 {time.time() - started:.0f} 秒（详见 logs/ffmpeg.log）"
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
