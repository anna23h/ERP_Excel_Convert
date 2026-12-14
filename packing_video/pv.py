"""打包台录像入口（在仓库根目录运行）：

    python -m packing_video.pv probe              # 验证 A1–A3：编码器、dshow 设备、摄像头格式
    python -m packing_video.pv serve              # 录像 + 扫码接收 + 自动截取 + 查询页（日常就跑这一个）
    python -m packing_video.pv serve --no-record  # 只开服务不录像（查询机 / 调试）
    python -m packing_video.pv record             # 只录像
    python -m packing_video.pv clip               # 手动跑一轮截取

配置在本机 config.py 的 PACKING_VIDEO = {...}，键见 packing_video/settings.py。
"""
import argparse
import os
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from packing_video import clipper, recorder, server, settings  # noqa: E402
from packing_video import store as S  # noqa: E402


def _utf8_console():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass


def cmd_probe(cfg):
    print(f"ffmpeg：{cfg['ffmpeg']}")
    r = subprocess.run([cfg["ffmpeg"], "-hide_banner", "-encoders"], capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    print("HEVC 编码器：", ", ".join(ln.split()[1] for ln in r.stdout.splitlines() if "hevc" in ln.lower() and ln.startswith(" V")))
    print("实测可用：", recorder.probe_encoder(dict(cfg, encoder="auto"), log=lambda m: None))
    print("\n—— dshow 设备 ——")
    r = subprocess.run([cfg["ffmpeg"], "-hide_banner", "-list_devices", "true", "-f", "dshow", "-i", "dummy"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    print("\n".join(ln for ln in r.stderr.splitlines() if '"' in ln and "Alternative" not in ln))
    print(f"\n—— {cfg['camera']} 支持的格式 ——")
    r = subprocess.run([cfg["ffmpeg"], "-hide_banner", "-f", "dshow", "-list_options", "true", "-i", f"video={cfg['camera']}"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    lines = [ln for ln in r.stderr.splitlines() if "vcodec" in ln or "pixel_format" in ln]
    print("\n".join(lines) if lines else "（没找到该设备：在 config.py 的 PACKING_VIDEO['camera'] 填上面列出的名字）")


def main(argv=None):
    _utf8_console()
    ap = argparse.ArgumentParser(description="打包台连续录像 + 按运单号截取片段")
    ap.add_argument("cmd", choices=["probe", "serve", "record", "clip"])
    ap.add_argument("--no-record", action="store_true", help="serve 时不启动录像")
    a = ap.parse_args(argv)
    cfg = settings.load()
    if a.cmd == "probe":
        return cmd_probe(cfg)
    settings.ensure_dirs(cfg)
    if a.cmd == "serve":
        server.serve(cfg, with_recorder=not a.no_record)
    elif a.cmd == "record":
        rec = recorder.Recorder(cfg)
        try:
            rec.run()
        except KeyboardInterrupt:
            rec.stop()
    elif a.cmd == "clip":
        print(clipper.run_once(S.Store(cfg["db_path"]), cfg) or "没有到时间的片段")


if __name__ == "__main__":
    main()
