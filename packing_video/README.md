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

## 部署（每个打包台一台 Windows 笔记本）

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

`python -m pytest packing_video -q`（12 项；截取和服务的集成用例需要 PATH 里有 ffmpeg / ffprobe，没有就跳过）。
