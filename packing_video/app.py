"""打包录像 · 独立桌面程序（ISSUES-扫码回流 [打包录像] D）。

一个自己的窗口（pywebview，内核是 Windows 自带的 Edge WebView2），没有黑窗口、不开浏览器：
- 窗口里是 /app 整页：扫码 / 查视频 / 每日统计 / 设置；录像、截取、清理、接口都是原来的 server.Service。
- 关窗口先弹确认「关闭会停止录像」，确认后 ffmpeg 正常收尾最后一段再退出；可以最小化。
- 只许开一个：再次双击图标 = 把已开的窗口调到前面（端口被占 → 通知已开的那个）。
- 日志写 <录像目录>/logs/app.log；启动失败弹中文提示框。
- 开机自启 = 当前用户的注册表 Run 项（安装包的「开机自动启动」勾和设置页的勾是同一个）。

    python -m packing_video.pv app        # 源码里开窗口
    PackingVideo.exe                      # 安装版双击 = 这个
"""
import ctypes
import os
import sys
import threading
import time
import traceback
import urllib.request
from datetime import datetime

from . import server, settings

TITLE = "打包录像"
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
RUN_NAME = "PackingVideo"
MUTEX = "PackingVideoApp"          # 安装包 AppMutex 用它判断程序是否开着（升级 / 卸载前提示关掉）


# —— 日志 / 提示框 ——
class FileLog:
    """print 的替代：没有控制台，日志进文件（按天不拆，超过 5 MB 换一个 .1）。"""

    def __init__(self, path):
        self.path = path
        os.makedirs(os.path.dirname(path), exist_ok=True)
        try:
            if os.path.getsize(path) > 5 << 20:
                os.replace(path, path + ".1")
        except OSError:
            pass
        self.lock = threading.Lock()

    def __call__(self, msg):
        line = f"{datetime.now().isoformat(timespec='seconds')} {msg}\n"
        with self.lock:
            try:
                with open(self.path, "a", encoding="utf-8") as f:
                    f.write(line)
            except OSError:
                pass


def message_box(text, title=TITLE, error=True):
    if os.name == "nt":
        ctypes.windll.user32.MessageBoxW(None, text, title, 0x10 if error else 0x40)
    else:
        print(f"{title}: {text}", file=sys.stderr)


# —— 开机自启（HKCU Run，不要管理员）——
def autostart_cmd():
    return f'"{sys.executable}"'


def autostart_get():
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k:
            return bool(winreg.QueryValueEx(k, RUN_NAME)[0])
    except OSError:
        return False


def autostart_set(on):
    import winreg
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k:
        if on:
            winreg.SetValueEx(k, RUN_NAME, 0, winreg.REG_SZ, autostart_cmd())
        else:
            try:
                winreg.DeleteValue(k, RUN_NAME)
            except FileNotFoundError:
                pass


# —— 只开一个 ——
def show_existing(cfg, log):
    """已经开着一个：让它把窗口调到前面。通知不到（端口被别的程序占了）返回 False。"""
    if os.name == "nt":
        ctypes.windll.user32.AllowSetForegroundWindow(-1)   # ASFW_ANY：允许已开的那个把自己调到前台
    try:
        req = urllib.request.Request(server.base_url(cfg) + "/api/show", data=b"{}", method="POST",
                                     headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=5) as r:
            return r.status == 200
    except OSError as e:
        log(f"通知已开的窗口失败：{e}")
        return False


def bring_to_front(window):
    try:
        window.restore()
        window.show()
    except Exception:  # noqa: BLE001
        pass
    if os.name == "nt":
        try:
            hwnd = int(window.native.Handle.ToInt64())
            u = ctypes.windll.user32
            u.ShowWindow(hwnd, 9)          # SW_RESTORE
            u.SetForegroundWindow(hwnd)
        except Exception:  # noqa: BLE001
            pass


class Api:
    """页面里 window.pywebview.api.quit() 调到这里。"""

    def __init__(self, shell):
        self._shell = shell

    def quit(self):
        threading.Thread(target=self._shell.quit, name="quit", daemon=True).start()
        return True


class Shell:
    def __init__(self, cfg, log):
        self.cfg, self.log = cfg, log
        self.window = None
        self.svc = None
        self.quitting = False

    def on_closing(self):
        """点 ✕：没确认过就取消关闭、让页面弹确认框（不能在这里同步等页面，会卡住界面线程）。"""
        if self.quitting:
            return True
        threading.Thread(target=self._ask, daemon=True).start()
        return False

    def _ask(self):
        try:
            self.window.evaluate_js("window.pvAskClose ? pvAskClose() : null")
        except Exception as e:  # noqa: BLE001 — 页面没加载好：退回系统确认框
            self.log(f"页面确认框打不开（{e}），改用系统确认框")
            if self.window.create_confirmation_dialog("关闭会停止录像", "确认后会先保存正在录的这一段，再退出程序。"):
                self.quit()

    def quit(self):
        if self.quitting:
            return
        self.quitting = True
        self.log("确认关闭：停止录像")
        try:
            self.svc.stop()
        except Exception:  # noqa: BLE001
            self.log("停止时出错：\n" + traceback.format_exc())
        try:
            self.window.destroy()
        except Exception:  # noqa: BLE001
            pass

    def set_title(self, desk):
        try:
            self.window.set_title(f"{TITLE}　{desk}")
        except Exception:  # noqa: BLE001
            pass


def run(overrides=None):
    """开窗口；返回退出码。"""
    cfg = settings.load(overrides)
    log = FileLog(os.path.join(cfg["logs_dir"], "app.log"))
    log(f"=== 启动 {TITLE} {cfg['desk_id']}（{sys.executable}）")
    mutex = None
    if os.name == "nt":
        mutex = ctypes.windll.kernel32.CreateMutexW(None, False, MUTEX)   # 进程退出自动释放  # noqa: F841
    try:
        import webview
    except ImportError:
        message_box("缺少 pywebview：pip install pywebview（安装版自带，不会出现这一条）")
        return 2
    shell = Shell(cfg, log)
    hooks = {"on_show": lambda: shell.window and bring_to_front(shell.window),
             "on_title": shell.set_title, "overrides": overrides}
    if os.name == "nt" and settings.FROZEN:          # 只有安装版的 exe 路径是固定的，源码里不显示这个勾
        hooks["autostart"] = (autostart_get, autostart_set)
    try:
        svc = server.Service(cfg, log=log, hold=None if cfg.get("record_on_start") else "stopped", **hooks)
    except server.PortBusy:
        log("已经开着一个：把它调到前面")
        if not show_existing(cfg, log):
            message_box(f"打包录像已经在运行，或者本机端口 {cfg['port']} 被别的程序占用。\n"
                        "在任务栏找「打包录像」窗口；找不到就重启电脑。")
        return 0
    shell.svc = svc.start()

    webview.settings["ALLOW_DOWNLOADS"] = True        # 导出有货清单（zip）、下载视频
    webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True
    win = webview.create_window(f"{TITLE}　{cfg['desk_id']}", server.base_url(cfg) + "/app",
                                js_api=Api(shell), width=1280, height=800, min_size=(1024, 680),
                                background_color="#EEF1F4", text_select=True)
    shell.window = win
    win.events.closing += shell.on_closing
    store = os.path.join(settings.user_dir(), "webview")   # 扫码页的今日存档 / 待发队列（localStorage）留在这里
    try:
        webview.start(gui="edgechromium", private_mode=False, storage_path=store)
    except Exception:  # noqa: BLE001
        log("窗口打不开：\n" + traceback.format_exc())
        shell.quitting = True
        svc.stop()
        message_box("窗口打不开：这台电脑可能缺少 Microsoft Edge WebView2 运行时。\n"
                    "到 https://go.microsoft.com/fwlink/p/?LinkId=2124703 下载安装后再打开。\n"
                    f"详细原因在 {log.path}，截图发给 Anna。")
        return 2
    if not shell.quitting:                     # 窗口不是经确认关掉的（例如注销 / 关机）：照样收尾录像
        shell.quitting = True
        svc.stop()
    log("=== 退出")
    time.sleep(0.2)
    return 0


def main(overrides=None):
    try:
        return run(overrides)
    except Exception:  # noqa: BLE001 — 没有控制台：原因进日志 + 提示框
        tb = traceback.format_exc()
        path = os.path.join(settings.user_dir(), "app-crash.log")
        try:
            os.makedirs(settings.user_dir(), exist_ok=True)
            with open(path, "a", encoding="utf-8") as f:
                f.write(f"{datetime.now().isoformat(timespec='seconds')}\n{tb}\n")
        except OSError:
            path = "（写不进日志）"
        message_box(f"打包录像启动失败：\n{tb.strip().splitlines()[-1]}\n\n详细原因在 {path}，截图发给 Anna。")
        return 2
