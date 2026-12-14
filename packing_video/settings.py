"""打包录像的配置：默认值 + 本机 config.py 的 `PACKING_VIDEO = {...}` 覆盖。

路径、台号、摄像头名、编码器因机器而异，只写本机 config.py（已 gitignore）。
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from common import localconf  # noqa: E402

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

DEFAULTS = {
    # —— 现场 ——
    "desk_id": "DESK1",                       # 打包台编号：进水印、进分段文件名、进 scans.desk_id
    "video_root": r"D:\video",                # 下有 segments/ clips/ logs/ 和 packing_video.db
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
    "dedup_s": 60,                            # 同台同号 60 秒内重扫算同一次，不写 scans
    "clip_delay_s": 20,                       # 结束点过去多少秒再截（等 ffmpeg 把这段写进分段）
    "stale_s": 360,                           # 最新分段超过 6 分钟没更新 = 录像中断
    # —— 服务 ——
    "host": "127.0.0.1",                      # MVP 只本机访问；开局域网要等第二阶段的密码 + 访问日志
    "port": 8765,
    "ffmpeg": "ffmpeg",
    "ffprobe": "ffprobe",
}


def load(overrides=None):
    cfg = dict(DEFAULTS)
    cfg.update(localconf.get("PACKING_VIDEO", {}) or {})
    cfg.update(overrides or {})
    root = cfg["video_root"]
    cfg.setdefault("segments_dir", os.path.join(root, "segments"))
    cfg.setdefault("clips_dir", os.path.join(root, "clips"))
    cfg.setdefault("logs_dir", os.path.join(root, "logs"))
    cfg.setdefault("db_path", os.path.join(root, "packing_video.db"))
    cfg.setdefault("scan_html", os.path.join(REPO, "扫码", "扫码回流.html"))
    return cfg


def ensure_dirs(cfg):
    for k in ("segments_dir", "clips_dir", "logs_dir"):
        os.makedirs(cfg[k], exist_ok=True)
