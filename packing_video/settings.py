"""打包录像的配置：默认值 + 本机 config.py 的 `PACKING_VIDEO = {...}` 覆盖。

路径、台号、摄像头名、编码器因机器而异，只写本机 config.py（已 gitignore）。
"""
import importlib.util
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from common import localconf  # noqa: E402

FROZEN = bool(getattr(sys, "frozen", False))      # PyInstaller 打的 PackingVideo.exe
# 资源（html）所在：源码 = 仓库根；exe = 包内解压目录
REPO = getattr(sys, "_MEIPASS", None) if FROZEN else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# 使用者能看到、能改的目录：源码 = 仓库根；exe = exe 所在文件夹（config.py / ffmpeg.exe 放这里）
HOME = os.path.dirname(os.path.abspath(sys.executable)) if FROZEN else REPO


def _user_conf():
    """exe：读 exe 旁的 config.py；源码：读仓库根 config.py（common.localconf）。"""
    if not FROZEN:
        return localconf.get("PACKING_VIDEO", {}) or {}
    path = os.path.join(HOME, "config.py")
    if not os.path.exists(path):
        return {}
    spec = importlib.util.spec_from_file_location("_pv_config", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return getattr(mod, "PACKING_VIDEO", {}) or {}


def _default_root():
    return r"D:\video" if os.path.isdir("D:\\") else os.path.join(HOME, "video")


def _default_ffmpeg():
    local = os.path.join(HOME, "ffmpeg.exe")
    return local if os.path.exists(local) else "ffmpeg"


DEFAULTS = {
    # —— 现场 ——
    "desk_id": "DESK1",                       # 打包台编号：进水印、进分段文件名、进 scans.desk_id
    "video_root": None,                       # 下有 segments/ clips/ logs/ 和 packing_video.db；不填 = 有 D 盘用 D:\video，否则程序旁 video\
    # —— 采集（A3 验证后按实测改）——
    "camera": "Logitech MX Brio",             # dshow 设备名，`pv probe` 列出本机设备
    "video_size": "3840x2160",
    "framerate": 15,
    "input_format": "mjpeg",                  # dshow -vcodec；摄像头只出 yuyv 时填 None
    "rtbufsize": "512M",
    # —— 编码 ——
    "encoder": "auto",                        # auto = 依次试 hevc_qsv / hevc_amf / hevc_nvenc，都不行退 libx265
    "bitrate": "8M",
    "gop": 30,                                # 15 fps 下 2 秒一个关键帧 → -c copy 截取误差 ≤ 2 秒
    "segment_time": 300,                      # 5 分钟一段，对齐整点
    "fontfile": r"C:\Windows\Fonts\arial.ttf",
    "fontsize": 60,
    "restart_delay_s": 5,                     # ffmpeg 退出后多久重启
    # —— 片段规则（PRD 5.3）——
    "pre_s": 10,                              # 开始 = 扫码 − 10 秒
    "post_s": 5,                              # 结束 = 下一次扫码 + 5 秒
    "timeout_s": 600,                         # 10 分钟没有下一次扫码 → 截 10 分钟、status=timeout
    "fast_s": 5,                              # 同台同号 5 秒内重扫 = 误扫，忽略（[打包录像] C ③）
    "closed_max_s": 1800,                     # 同台上一次就是这个号、30 分钟内再扫 = 结束扫码（闭环）；超过算新一段
    "clip_delay_s": 20,                       # 结束点过去多少秒再截（等 ffmpeg 把这段写进分段）
    "stale_s": 360,                           # 最新分段超过 6 分钟没更新 = 录像中断
    "freeze_s": 30,                           # ffmpeg 还活着但分段 30 秒没变大 = 画面冻结 → 杀掉重启
    # —— 清理与磁盘（[打包录像] C ②）——
    "keep_segments_days": 14,                 # 连续录像分段保留天数
    "keep_clips_days": 180,                   # 单号片段（含 H.264 缓存）保留天数
    "disk_warn_pct": 15,                      # 剩余 < 15% 报警
    "disk_min_gib": 5,                        # 剩余 < 5 GiB：先删最旧分段腾空间，删不出才暂停录像
    "keep_recent_s": 7200,                    # 腾空间时最近 2 小时的分段不删（截取还要用）
    "janitor_interval_s": 60,
    # —— 给天猫的 H.264（[打包录像] C ④，下载时转）——
    "h264_height": 1080,                      # 高于此缩到此高度，低于不放大
    "h264_encoder": "libx264",
    "h264_crf": 23,
    # —— 服务 ——
    "host": "127.0.0.1",                      # MVP 只本机访问；开局域网要等第二阶段的密码 + 访问日志
    "port": 8765,
    "ffmpeg": None,                           # 不填 = 程序旁的 ffmpeg.exe，没有就用 PATH 里的
}


def load(overrides=None):
    cfg = dict(DEFAULTS)
    cfg.update(_user_conf())
    cfg.update(overrides or {})
    cfg["video_root"] = cfg["video_root"] or _default_root()
    cfg["ffmpeg"] = cfg["ffmpeg"] or _default_ffmpeg()
    root = cfg["video_root"]
    cfg.setdefault("segments_dir", os.path.join(root, "segments"))
    cfg.setdefault("clips_dir", os.path.join(root, "clips"))
    cfg.setdefault("logs_dir", os.path.join(root, "logs"))
    cfg.setdefault("db_path", os.path.join(root, "packing_video.db"))
    if FROZEN:   # 包内资源目录用纯英文名：有的解压工具会把中文目录名解乱
        cfg.setdefault("scan_html", os.path.join(REPO, "assets", "scan.html"))
        cfg.setdefault("query_html", os.path.join(REPO, "assets", "query.html"))
    cfg.setdefault("scan_html", os.path.join(REPO, "扫码", "扫码回流.html"))
    cfg.setdefault("query_html", os.path.join(REPO, "packing_video", "query.html"))
    return cfg


def ensure_dirs(cfg):
    for k in ("segments_dir", "clips_dir", "logs_dir"):
        os.makedirs(cfg[k], exist_ok=True)
