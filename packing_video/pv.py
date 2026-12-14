"""打包台录像入口（在仓库根目录运行）：

    python -m packing_video.pv probe              # 验证 A1–A3：编码器、dshow 设备、摄像头格式
    python -m packing_video.pv serve              # 录像 + 扫码接收 + 自动截取 + 查询页（日常就跑这一个）
    python -m packing_video.pv serve --no-record  # 只开服务不录像（查询机 / 调试）
    python -m packing_video.pv record             # 只录像
    python -m packing_video.pv clip               # 手动跑一轮截取

打成 exe（build_packing_video_exe.bat）后：双击 PackingVideo.exe = serve + 打开扫码页；
`PackingVideo.exe probe` 等子命令同上。exe 读自己旁边的 config.py 和 ffmpeg.exe。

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
    ap.add_argument("cmd", nargs="?", default="serve", choices=["probe", "serve", "record", "clip"],
                    help="不写 = serve（双击 exe 就是这个）")
    ap.add_argument("--no-record", action="store_true", help="serve 时不启动录像")
    ap.add_argument("--no-browser", action="store_true", help="serve 时不自动打开扫码页")
    a = ap.parse_args(argv)
    cfg = settings.load()
    if a.cmd == "probe":
        return cmd_probe(cfg)
    settings.ensure_dirs(cfg)
    if a.cmd == "serve":
        if os.name == "nt":
            import ctypes
            ctypes.windll.kernel32.SetConsoleTitleW(f"PackingVideo {cfg['desk_id']} · 录像中 · 关掉本窗口 = 停止录像")
        try:
            server.serve(cfg, with_recorder=not a.no_record, open_browser=not a.no_browser)
        except server.PortBusy as e:
            print(f"{e}：录像程序已经在运行，不再开第二个。直接打开扫码页。")
            if not a.no_browser:
                import webbrowser
                webbrowser.open(server.base_url(cfg) + "/scan")
    elif a.cmd == "record":
        rec = recorder.Recorder(cfg)
        try:
            rec.run()
        except KeyboardInterrupt:
            rec.stop()
    elif a.cmd == "clip":
        print(clipper.run_once(S.Store(cfg["db_path"]), cfg) or "没有到时间的片段")


if __name__ == "__main__":
    try:
        code = main()
    except Exception:  # noqa: BLE001 — 双击运行时窗口会一闪而过，停住让人看到原因
        import traceback
        traceback.print_exc()
        code = 2
    if settings.FROZEN and code:
        input("\n出错了，按回车关闭窗口（截图发给 Anna）……")
    sys.exit(code or 0)
