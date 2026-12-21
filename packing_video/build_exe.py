"""把打包录像打成可直接拷到仓库电脑的文件夹（含运行环境），再压成 zip。

    python packing_video/build_exe.py [--ffmpeg <ffmpeg.exe 路径>]
    （或双击仓库根的 build_packing_video_exe.bat）

产出 dist/PackingVideo/：
    PackingVideo.exe + _internal/   Python 运行时与依赖（PyInstaller onedir，仓库电脑不用装 Python）
    ffmpeg.exe + ffmpeg-LICENSE.txt 录像 / 截取用（GPL，许可证随包）
    config.py                       本台配置（台号、摄像头名、录像目录…），记事本改
    使用说明.txt
    install_autostart.bat / remove_autostart.bat   开机自启（放进当前用户的「启动」文件夹，不要管理员）
以及 dist/PackingVideo_YYYYMMDD.zip。

不用 onefile：ffmpeg 230 MB，onefile 每次启动都要先解压到临时目录。
"""
import argparse
import os
import shutil
import subprocess
import sys
from datetime import date

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NAME = "PackingVideo"

CONFIG_PY = '''# 打包录像 · 本台配置。用记事本改，保存后关掉 PackingVideo 窗口再打开生效。
# 不写的项用默认值（见仓库 packing_video/settings.py）。
PACKING_VIDEO = {
    "desk_id": "DESK1",                 # 打包台编号：印在画面水印上，也进片段记录
    "camera": "Logitech MX Brio",       # 摄像头名：在本文件夹打开命令行运行  PackingVideo.exe probe  查看
    "video_size": "3840x2160",          # 分辨率：MX Brio 4K
    "framerate": 15,                    # 帧率；摄像头只支持 30 时改 30，同时把 gop 改成 60
    "gop": 30,                          # 关键帧间隔 = 帧率 x 2（2 秒一个）
    # "video_root": r"D:\\video",        # 录像存哪：不写 = 有 D 盘用 D:\\video，否则本文件夹下 video\\
    # "encoder": "auto",                # auto 自动选显卡硬件编码；也可写 hevc_amf / hevc_qsv / hevc_nvenc / libx265
    # "bitrate": "8M",
}
'''

README_TXT = '''打包台录像（PackingVideo）使用说明
====================================

这个文件夹自带运行环境，电脑上不用装 Python 或 ffmpeg。整个文件夹放在固定位置（例如 C:\\PackingVideo），不要只拷 exe。

第一次装
1. 插好摄像头和扫码枪。
2. 双击 PackingVideo.exe：会开一个黑色窗口（录像程序），并自动在浏览器打开扫码页。
3. 扫码页顶栏出现绿色「● 录像正常」就好了。
   如果是红色「● 录像中断」：看黑色窗口里的 ⚠ 那行，会写原因（找不到摄像头 / 分辨率不支持 / 被别的程序占用）
   和本机认到的摄像头名。摄像头名不对时，也可以在本文件夹地址栏输入 cmd 回车，运行
       PackingVideo.exe probe
   把列出的摄像头名填进 config.py 的 "camera"，保存，关掉黑色窗口再双击 PackingVideo.exe。
4. 想开机自动启动：双击 install_autostart.bat（不想要了双击 remove_autostart.bat）。

每天
- 黑色窗口一直开着（可以最小化）。关掉它 = 停止录像。
- 扫码请在扫码页 http://localhost:8765/scan 里扫（浏览器收藏它），不要再双击打开 扫码回流.html 文件。
- 扫面单 = 这单开始；打完包再扫一次同一张面单 = 这单结束（屏幕显示「结束」）。5 秒内连扫两次只算一次。
- 离开打包台前扫一张「PAUSE」条码。
- 按运单号查视频：浏览器打开 http://localhost:8765/ ；给天猫交视频点「下载 H.264（给天猫）」，要等转码几十秒。
- 录像只留 14 天、每单的片段留 180 天，到期自动删；硬盘快满时扫码页顶栏会有黄字 / 红字提醒。

出问题
- 黑色窗口里有红字 / 窗口提示出错：截图发给 Anna。
- 录像中断、画面卡住自动重启、硬盘空间不足的记录在 录像目录\\logs\\alerts.log（录像目录默认 D:\\video，没有 D 盘就在本文件夹 video\\ 下）。
'''

# .bat 内容只用 ASCII（GBK 控制台下中文会坏），CRLF 换行
INSTALL_BAT = r'''@echo off
REM Start PackingVideo automatically when this Windows user logs in.
set "LNK=%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\PackingVideo.bat"
> "%LNK%" echo @echo off
>> "%LNK%" echo start "" /min "%~dp0PackingVideo.exe"
echo Autostart installed: %LNK%
pause
'''
REMOVE_BAT = r'''@echo off
del "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\PackingVideo.bat" 2>nul
echo Autostart removed.
pause
'''


def write(path, text, crlf=False):
    with open(path, "w", encoding="utf-8" if not crlf else "ascii", newline="\r\n" if crlf else "\n") as f:
        f.write(text)


def main():
    ap = argparse.ArgumentParser(description="打包录像 → dist/PackingVideo/ + zip")
    ap.add_argument("--ffmpeg", help="要随包带的 ffmpeg.exe；不写就用 PATH 里的")
    a = ap.parse_args()
    ff = a.ffmpeg or shutil.which("ffmpeg")
    if not ff or not os.path.exists(ff):
        sys.exit("找不到 ffmpeg.exe：先 winget install Gyan.FFmpeg，或用 --ffmpeg 指定路径")

    sep = os.pathsep   # PyInstaller --add-data 的 源;目标 分隔符
    cmd = [sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean", "--onedir", "--console",
           "--name", NAME, "--paths", REPO,
           "--distpath", os.path.join(REPO, "dist"), "--workpath", os.path.join(REPO, "build", NAME),
           "--specpath", os.path.join(REPO, "build", NAME),
           "--add-data", f"{os.path.join(REPO, 'packing_video', 'query.html')}{sep}assets",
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
    write(os.path.join(out, "install_autostart.bat"), INSTALL_BAT, crlf=True)
    write(os.path.join(out, "remove_autostart.bat"), REMOVE_BAT, crlf=True)

    zip_base = os.path.join(REPO, "dist", f"{NAME}_{date.today():%Y%m%d}")
    print("压缩中…")
    shutil.make_archive(zip_base, "zip", os.path.join(REPO, "dist"), NAME)
    print(f"\n完成：\n  文件夹 {out}\n  压缩包 {zip_base}.zip（拷到仓库电脑解压即用）")


if __name__ == "__main__":
    main()
