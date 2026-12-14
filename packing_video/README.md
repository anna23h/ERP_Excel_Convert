# 打包台录像 + 按运单号调取（packing_video/）

天猫国际调包投诉的举证工具：打包台**连续录像**，扫面单时记下运单号和时间，
自动截出每单的打包片段；按运单号 1 分钟内调出、在线播放或下载 mp4 交天猫申诉。

需求与已定决策：Anna 的 vault `PRD_packing_video.md`；立项与实施记录：私有库 `ISSUES-扫码回流.md` [打包录像] A。

## 组成（一个进程）

```
[摄像头] --USB--> recorder  ffmpeg 连续录像 → <video_root>/segments/DESK1_YYYYMMDD_HHMMSS.mkv（5 分钟一段）
[扫码枪] --USB--> 扫码回流.html（由本服务托管）→ POST /api/scan → SQLite scans
                  clipper   后台每 10 秒：下一次扫码后约 20 秒截出上一单 → <video_root>/clips/YYYYMMDD/<运单号>.mp4
                  查询页    http://localhost:8765/  输入/扫运单号 → 播放 / 下载
```

- **扫码端就是 `扫码/扫码回流.html`**，不另写扫码程序。从 `http://localhost:8765/scan` 打开时才联动录像；
  直接双击 html 文件打开时行为和原来完全一样（有货清单流程不受影响）。
- 联动规则：所有 **LP 格式**的扫码（绿 / 黄 / 重复都算，**不看白名单**）和 `PAUSE` 码都发给服务；
  服务端同台同号 60 秒内重扫算一次，60 秒后再扫 = 新一段片段（同号多段，查询全列）。
  发送先进浏览器本地队列再发，服务暂时连不上也不丢、按原扫码时刻补发；顶栏「录像正常 / 录像中断 / 待发 n」。
- 片段 = 扫码 − 10 秒 ~ 同台下一次扫码（含 PAUSE）+ 5 秒；10 分钟内没有下一次 → 截 10 分钟、状态「timeout」。
  `-c copy` 不重编码，开头最多早一个关键帧（2 秒）；录像有中断时把两侧拼起来并在查询页注明。
- 录像进程退出（拔摄像头、崩溃）→ 5 秒后自动重启，写 `<video_root>/logs/alerts.log`；ffmpeg 报错在 `logs/ffmpeg.log`。

## 打 exe（推荐的部署方式）

开发机上双击仓库根的 `build_packing_video_exe.bat`（或 `python packing_video/build_exe.py [--ffmpeg <ffmpeg.exe>]`），产出：

- `dist/PackingVideo/`：`PackingVideo.exe` + `_internal/`（Python 运行时）+ `ffmpeg.exe`（随包，GPL 许可证 `ffmpeg-LICENSE.txt`）+
  `config.py`（本台配置样例）+ `使用说明.txt` + `install_autostart.bat` / `remove_autostart.bat`（放进当前用户「启动」文件夹，不要管理员）。
- `dist/PackingVideo_YYYYMMDD.zip`（约 100 MB）：拷到仓库电脑，**用资源管理器解压**到固定位置即可，那台电脑不用装 Python / ffmpeg、不用拉仓库。

exe 的行为：
- 双击 = `serve` + 自动打开扫码页；`PackingVideo.exe probe` 等子命令同下。
- 读 exe 旁的 `config.py` 和 `ffmpeg.exe`，不读仓库的 config.py。`video_root` 不写时有 D 盘用 `D:\video`，否则 exe 旁 `video\`。
- 已经开着一个时再双击：不再开第二个（端口独占），只打开扫码页。
- 关掉黑窗口 = 停止录像；ffmpeg 绑在主进程的作业对象上，主进程怎么退出都不会残留占着摄像头。
- 出错时窗口停住等回车，便于截图。

改了代码或扫码回流.html 要重新打包、重新拷到仓库电脑（exe 里是打包时的那一份）。

## 用源码部署（开发 / 调试）

1. 装 ffmpeg（`winget install Gyan.FFmpeg`）和 Python 3.11+；拉本仓库。
2. `python -m packing_video.pv probe`：看可用的 HEVC 硬件编码器、摄像头名、摄像头支持的分辨率 / 帧率（PRD A1–A3）。
3. 在本机 `config.py` 写 `PACKING_VIDEO = {...}`（格式见 `config.example.py`，键和默认值见 `settings.py`）。
   摄像头只支持 30 fps 时把 `framerate` 改成 30、`gop` 改成 60（保持 2 秒一个关键帧）。
4. `python -m packing_video.pv serve` 试跑；浏览器打开 `http://localhost:8765/scan`（扫码）和 `http://localhost:8765/`（查询）。
5. 稳定后用 NSSM 注册成服务（退出自动重启）：
   `nssm install PackingVideo <python.exe 路径> -m packing_video.pv serve`，工作目录设仓库根目录。

数据（录像、片段、`packing_video.db`）只在本机 `video_root` 下，`.gitignore` 已挡 `*.mkv / *.mp4 / *.db`。

## 现在能做 / 还没做

- MVP 已做：录像 + 守护重启、扫码联动、自动截取、查询 / 播放 / 下载、查询与下载写 `access_log`。
- 服务**只绑 127.0.0.1**（只本机能看）。开局域网前要先做第二阶段的密码。
- 第二阶段（未做）：janitor（按保留期清理分段 / 片段、磁盘 < 15% 告警、6 分钟无新分段发 Windows 通知、NTP 检查）、
  密码、按「日期 + 时间段 + 台」手动截取、电子秤重量。
- 待现场验证：MX Brio 4K 15 fps MJPEG 是否稳定、hevc 硬件编码 8 小时 CPU 占用与文件大小（PRD A2–A4）、
  面单单号在画面里能否辨认、拔插摄像头 30 秒内恢复。

## 测试

`python -m pytest packing_video -q`（13 项；截取的集成用例需要 PATH 里有 ffmpeg，没有就跳过）。
