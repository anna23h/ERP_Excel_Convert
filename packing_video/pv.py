"""打包台录像入口（在仓库根目录运行）：

    python -m packing_video.pv app                # 独立窗口（[打包录像] D）：录像 + 扫码 + 查视频 + 设置，日常就用这个
    python -m packing_video.pv probe              # 验证 A1–A3：编码器、dshow 设备、摄像头格式
    python -m packing_video.pv serve              # 老用法：录像 + 服务，扫码页 / 查询页在浏览器里开
    python -m packing_video.pv serve --no-record  # 只开服务不录像（查询机 / 调试）
    python -m packing_video.pv record             # 只录像
    python -m packing_video.pv clip               # 手动跑一轮截取

打成 exe / 安装包（build_packing_video_exe.bat）后：双击 PackingVideo.exe = app（没有黑窗口）；
在命令行里 `PackingVideo.exe probe` / `serve` 等子命令同上，输出打回那个命令行。exe 读自己旁边的 config.py 和 ffmpeg.exe。

配置：默认值 ← 本机 config.py 的 PACKING_VIDEO = {...} ← 窗口「设置」页存的 settings.json，键见 packing_video/settings.py。
"""
import argparse
import os
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from packing_video import clipper, recorder, server, settings  # noqa: E402
from packing_video import store as S  # noqa: E402


def _attach_console():
    """exe 打成无控制台（--windowed）：从命令行跑子命令时接回那个命令行，print 才有去处。"""
    if sys.stdout is not None or os.name != "nt":
        return
    import ctypes
    if ctypes.windll.kernel32.AttachConsole(-1):          # ATTACH_PARENT_PROCESS
        sys.stdout = open("CONOUT$", "w", encoding="utf-8", errors="replace")
        sys.stderr = sys.stdout
    else:
        sys.stdout = sys.stderr = open(os.devnull, "w")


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
    argv = sys.argv[1:] if argv is None else argv
    if settings.FROZEN and not argv:                      # 双击图标：直接开窗口，不碰控制台
        from packing_video import app
        return app.main()
    _attach_console()
    _utf8_console()
    ap = argparse.ArgumentParser(description="打包台连续录像 + 按运单号截取片段")
    ap.add_argument("cmd", nargs="?", default="serve", choices=["app", "probe", "serve", "record", "clip"],
                    help="app = 独立窗口（双击 exe 就是这个）；不写 = serve")
    ap.add_argument("--no-record", action="store_true", help="serve 时不启动录像")
    ap.add_argument("--no-browser", action="store_true", help="serve 时不自动打开扫码页")
    a = ap.parse_args(argv)
    if a.cmd == "app":
        from packing_video import app
        return app.main()
    cfg = settings.load()
    if a.cmd == "probe":
        return cmd_probe(cfg)
    settings.ensure_dirs(cfg)
    if a.cmd == "serve":
        if os.name == "nt" and not settings.FROZEN:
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
    except Exception:  # noqa: BLE001
        import traceback
        if sys.stderr is None:                       # 无控制台的 exe：弹框（app 自己的错误在 app.main 里已弹过）
            from packing_video import app as _app
            _app.message_box("打包录像出错：\n" + traceback.format_exc()[-1500:])
        else:
            traceback.print_exc()
        code = 2
    sys.exit(code or 0)
