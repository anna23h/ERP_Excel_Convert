"""把打包录像打成安装包（含运行环境）：独立窗口程序，没有黑窗口（ISSUES-扫码回流 [打包录像] D）。

    python packing_video/build_exe.py [--ffmpeg <ffmpeg.exe 路径>] [--iscc <ISCC.exe 路径>] [--no-installer]
    （或双击仓库根的 build_packing_video_exe.bat）

产出：
    dist/PackingVideo_Setup_YYYY.MM.DD.exe   安装包（Inno Setup）：拷到仓库电脑双击安装，不要管理员
    dist/PackingVideo/                       安装包的内容（PyInstaller onedir，--windowed）：
        PackingVideo.exe + _internal/        Python 运行时、pywebview 与依赖
        ffmpeg.exe + ffmpeg-LICENSE.txt      录像 / 截取用（GPL，许可证随包）
        config.py                            命令行版的本台配置样例（窗口「设置」页存的优先）
        使用说明.txt
    dist/PackingVideo_YYYYMMDD.zip           同一份文件夹的压缩包（不想安装时解压即用）

需要：pip install -r requirements-dev.txt（pyinstaller、pywebview）；ffmpeg（winget install Gyan.FFmpeg）；
Inno Setup 6（winget install JRSoftware.InnoSetup）。找不到 ISCC 只出文件夹和 zip，并提示。
不用 onefile：ffmpeg 230 MB，onefile 每次启动都要先解压到临时目录。
"""
import argparse
import glob
import os
import shutil
import subprocess
import sys
from datetime import date

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NAME = "PackingVideo"

CONFIG_PY = '''# 打包录像 · 命令行版的本台配置（PackingVideo.exe serve / probe 用）。
# 窗口程序在「设置」页里选摄像头、分辨率帧率、台号、保存位置，存在 %LOCALAPPDATA%\\PackingVideo\\settings.json，
# 那里的值优先于本文件。一般不用改本文件；升级安装不会覆盖它。
PACKING_VIDEO = {
    # "desk_id": "DESK1",
    # "camera": "HD Pro Webcam C920",
    # "video_size": "1920x1080",
    # "framerate": 15,
    # "gop": 30,                        # 关键帧间隔 = 帧率 x 2
    # "video_root": r"D:\\video",        # 不写 = 有 D 盘用 D:\\video，否则 %LOCALAPPDATA%\\PackingVideo\\video
    # "encoder": "auto",                # auto 自动选显卡硬件编码；也可写 hevc_amf / hevc_qsv / hevc_nvenc / libx265
    "bitrate": "4M",                    # 码率：C920 1080p@15 实测约 3.7M，4M 够用；4K 摄像头改 8M
}
'''

README_TXT = '''打包台录像（打包录像）使用说明
====================================

安装
1. 双击 PackingVideo_Setup_日期.exe，一路「下一步」。不要管理员；想开机自动启动就勾上（以后也能在「设置」里改）。
   电脑提示「Windows 已保护你的电脑」时：点「更多信息」→「仍要运行」（程序没有代码签名）。
2. 装好后桌面和开始菜单里有「打包录像」图标。插好摄像头和扫码枪，双击图标。
3. 第一次打开会直接进「设置」：选摄像头、分辨率和帧率（1920 × 1080 · 15 帧就够），填打包台编号，点「保存设置」。
   右边能看到摄像头画面；勾「显示取景框」可以拖一个黄框，标出打包应该在的区域（只在屏幕上，不录进视频）。
4. 在「设置」最上面「载入扫码清单」，选今天的扫码清单 CSV。
5. 点右上角绿色「▶ 开始录像」，就可以到「扫码」页开始扫。程序打开时默认不录像；想一打开就录，在「设置」里勾「打开程序就开始录像」。

每天
- 开工点右上角「▶ 开始录像」；短时离开点「⏸ 暂停录像」，回来点「▶ 继续录像」；收工点「■ 停止录像」。
  没在录像时扫面单，屏幕会变红「没在录像」并报警：清单照记，但这单没有视频，先点开始录像。
- 录像文件在哪：「设置」里「录像保存在」旁边点「打开文件夹」。
- 窗口一直开着（可以最小化）。点右上角 ✕ 会问「关闭会停止录像」，确认后保存最后一段再退出。
- 已经开着时再双击图标，只会把窗口调到前面，不会开第二个。
- 扫面单 = 这单开始；打完包再扫一次同一张面单 = 这单结束（屏幕显示「结束」）。5 秒内连扫两次只算一次。
- 离开打包台前扫一张「PAUSE」条码。
- 右边小画面是正在录的画面，点它放大看面单清不清楚；扫码时放大图会自动收起。
- 收工：「设置」→「导出有货清单」。
- 查视频：「查视频」页扫或输运单号；给天猫交视频点「下载给天猫的视频（H.264）」，要等转码几十秒。
- 录像只留 14 天、每单的片段留 180 天，到期自动删；硬盘快满时顶栏会有黄字 / 红字提醒。

改设置
- 「设置」里摄像头和录像默认锁着，点「修改」才能改，改完点「保存设置」，录像会按新设置自动重新开始。
- 改「录像保存在」要关掉程序再打开才换过去。

出问题
- 顶栏红色「录像中断」后面会写原因（找不到摄像头 / 分辨率不支持 / 被别的程序占用）。
- 程序打不开、或弹出出错提示：截图发给 Anna。日志在 录像目录\\logs\\app.log 和 alerts.log
  （录像目录默认 D:\\video；没有 D 盘就在 %LOCALAPPDATA%\\PackingVideo\\video）。

升级 / 卸载
- 升级：先关掉程序，再双击新的安装包。设置、录像都保留。
- 卸载：开始菜单「卸载 打包录像」或 Windows 设置 → 应用。录像和设置不会删。
'''

def write(path, text, crlf=False):
    with open(path, "w", encoding="utf-8" if not crlf else "ascii", newline="\r\n" if crlf else "\n") as f:
        f.write(text)


def main():
    ap = argparse.ArgumentParser(description="打包录像 → dist/PackingVideo/ + zip")
    ap.add_argument("--ffmpeg", help="要随包带的 ffmpeg.exe；不写就用 PATH 里的")
    ap.add_argument("--iscc", help="Inno Setup 的 ISCC.exe；不写就自己找")
    ap.add_argument("--no-installer", action="store_true", help="只出文件夹和 zip，不出安装包")
    a = ap.parse_args()
    ff = a.ffmpeg or shutil.which("ffmpeg")
    if not ff or not os.path.exists(ff):
        sys.exit("找不到 ffmpeg.exe：先 winget install Gyan.FFmpeg，或用 --ffmpeg 指定路径")

    sep = os.pathsep   # PyInstaller --add-data 的 源;目标 分隔符
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onedir", "--windowed",
           "--name", NAME, "--paths", REPO,
           "--distpath", os.path.join(REPO, "dist"), "--workpath", os.path.join(REPO, "build", NAME),
           "--specpath", os.path.join(REPO, "build", NAME),
           "--add-data", f"{os.path.join(REPO, 'packing_video', 'query.html')}{sep}assets",
           "--add-data", f"{os.path.join(REPO, 'packing_video', 'app.html')}{sep}assets",
           "--collect-submodules", "webview", "--hidden-import", "clr",
           os.path.join(REPO, "packing_video", "pv.py")]
    print(" ".join(cmd))
    subprocess.run(cmd, check=True, cwd=REPO)

    out = os.path.join(REPO, "dist", NAME)
    # 扫码页改名放进 assets/（文件名纯英文，见 settings.load 的 FROZEN 分支）
    shutil.copy2(os.path.join(REPO, "扫码", "扫码回流.html"), os.path.join(out, "_internal", "assets", "scan.html"))
    shutil.copy2(ff, os.path.join(out, "ffmpeg.exe"))
    lic = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(ff))), "LICENSE")
    if os.path.exists(lic):
        shutil.copy2(lic, os.path.join(out, "ffmpeg-LICENSE.txt"))
    write(os.path.join(out, "config.py"), CONFIG_PY)
    write(os.path.join(out, "使用说明.txt"), README_TXT.replace("\n", "\r\n"))

    zip_base = os.path.join(REPO, "dist", f"{NAME}_{date.today():%Y%m%d}")
    print("压缩中…")
    shutil.make_archive(zip_base, "zip", os.path.join(REPO, "dist"), NAME)
    setup = None if a.no_installer else build_installer(a.iscc, out)
    print(f"\n完成：\n  文件夹 {out}\n  压缩包 {zip_base}.zip（不想安装时解压即用）")
    if setup:
        print(f"  安装包 {setup}（拷到仓库电脑双击安装）")


def find_iscc(given=None):
    cands = [given, shutil.which("ISCC")]
    for base in (os.environ.get("LOCALAPPDATA"), os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles")):
        if base:
            cands += glob.glob(os.path.join(base, "*", "Inno Setup 6", "ISCC.exe")) + [os.path.join(base, "Inno Setup 6", "ISCC.exe")]
    return next((c for c in cands if c and os.path.exists(c)), None)


def build_installer(iscc, src):
    iscc = find_iscc(iscc)
    if not iscc:
        print("⚠ 没找到 Inno Setup（ISCC.exe），这次不出安装包：winget install JRSoftware.InnoSetup，或用 --iscc 指定")
        return None
    ver = f"{date.today():%Y.%m.%d}"
    out = os.path.join(REPO, "dist")
    subprocess.run([iscc, "/Q", f"/DAppVersion={ver}", f"/DSourceDir={src}", f"/DOutputDir={out}",
                    os.path.join(REPO, "packing_video", "installer.iss")], check=True)
    return os.path.join(out, f"{NAME}_Setup_{ver}.exe")


if __name__ == "__main__":
    main()
