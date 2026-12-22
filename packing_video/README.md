# 打包台录像 + 按运单号调取（packing_video/）

天猫国际调包投诉的举证工具：打包台**连续录像**，扫面单时记下运单号和时间，
自动截出每单的打包片段；按运单号 1 分钟内调出、在线播放或下载 mp4 交天猫申诉。

需求与已定决策：Anna 的 vault `PRD_packing_video.md`；立项与实施记录：私有库 `ISSUES-扫码回流.md` [打包录像] A / B / C / D。

**仓库电脑上是一个独立桌面程序**（[打包录像] D，2026-12-22）：安装包装好后双击桌面「打包录像」图标，
出一个自己的窗口，扫码、查视频、每日统计、设置都在里面；没有黑色命令行窗口，也不用开浏览器。

## 组成（一个进程）

```
[摄像头] --USB--> recorder  ffmpeg 连续录像 → <video_root>/segments/DESK1_YYYYMMDD_HHMMSS.mkv（5 分钟一段）
[扫码枪] --USB--> 扫码回流.html（由本服务托管）→ POST /api/scan → SQLite scans
                  clipper   后台每 10 秒：结束扫码 / 下一次扫码后约 20 秒截出上一单 → <video_root>/clips/YYYYMMDD/<运单号>.mp4，截完校验
                  janitor   每分钟：按保留期清理、盯磁盘空间
                  查询页    http://localhost:8765/  输入/扫运单号 → 播放 / 下载原片 / 下载 H.264（给天猫）；每日统计
[窗口]  app.py    pywebview（Edge WebView2）窗口打开 /app = app.html + 扫码回流.html 的整段脚本
```

### 窗口程序（app.py + app.html，[打包录像] D）

- `python -m packing_video.pv app`（安装版双击 `PackingVideo.exe` 就是这个）：同一个进程里起服务（`server.Service`），
  再开一个 pywebview 窗口指向 `http://localhost:8765/app`。没有控制台；日志写 `<video_root>/logs/app.log`，启动失败弹中文提示框
  （崩在读到配置之前的写 `%LOCALAPPDATA%\PackingVideo\app-crash.log`）。
- 窗口四页：**扫码**（左上状态大字 + 单号、左下最近几单（时间 / 单号 / 渠道 / 时长 / 录像状态）、右边小预览 / 正在录这一单 / 已扫计数四格 / 本批清点进度）、
  **查视频**、**每日统计**、**设置**。扫码规则、存档、导出、录像联动**只有一份**：服务端把 `扫码回流.html` 的 `<script>` 整段塞进 `app.html` 的占位，
  `app.html` 只管布局，靠包一层 `handleScan` / `setState` / `updateCount` / `updateCpProg` 刷新右边的数字。直接双击 `扫码回流.html`（file://）仍是原来的整屏页面。
  扫码页的「载入扫码清单 / 导出有货清单 / 清空今天 / 每 N 件清点」在「设置」最上面；输入框里打字不当扫码；在别的页扫到码自动回扫码页。
- **手动开始 / 暂停 / 停止录像**（[打包录像] E）：窗口程序打开后**不自动录像**（设置里「打开程序就开始录像」可改，默认不勾；命令行 `serve` 照旧一开就录）。
  顶栏录像状态旁：没在录 →「▶ 开始录像」；录像中 →「⏸ 暂停录像」「■ 停止录像」；暂停中 →「▶ 继续录像」「■ 停止录像」。
  暂停 = 短时休息，顶栏黄色「已暂停」；停止 = 收工，先确认，顶栏灰色「未在录像」。两者都让 ffmpeg 正常收尾、摄像头关掉，不算中断、不报警（`Recorder.hold` / `resume`，`/api/health.state` = recording / paused / stopped，`POST /api/record {action: start|pause|stop}`，写 access_log）。
  没在录像时扫到运单：清单照记，但红屏「没在录像，这单没有视频」+ 报警音（重复 / 拒绝等本来就红的不改）；点开始后红屏收起。和 `PAUSE` 条码不同：PAUSE 只结束当前这单的片段，录像不停。
- **打开录像文件夹**：设置页「录像保存在」旁的「打开文件夹」，资源管理器打开 `video_root`（`POST /api/open_folder`，服务只绑本机）。
- **关窗口**：点 ✕ 先弹「关闭会停止录像」，确认后 ffmpeg 收到 `q` 正常写完最后一段再退出（10 秒不退才强杀）；可以最小化。
  **只开一个**：再次双击图标时端口已被占 → 通知已开的那个（`POST /api/show`）把窗口调到前面，自己退出。
- **小预览**：录像那个 ffmpeg 多出一路（`split` → `fps=8`（`preview_fps`）→ 宽最多 1280）覆盖写 `<video_root>/preview/<台号>.jpg`（`atomic_writing`），
  取景和水印跟录下来的一致；窗口每 0.1 秒问一次有没有新图（带 `after=<mtime>`，没新图回 204，不重传），超过 5 秒没更新显示「没有画面」，不留旧画面。点小图放大看面单，扫码时自动收起。
  **取景框**只画在屏幕上（设置里拖），不进视频。C920 1080p@15 硬件 HEVC 实测 ffmpeg 占总 CPU 3.9%（2 张/秒时；关预览 3.6%），没有丢帧告警。
  原先每秒 2 张、窗口 0.5 秒取一次，仓库实测明显卡顿（12-22）→ 改 8 张/秒：内置摄像头 720p30 下 ffmpeg 4.4% → 5.2%（关预览 4.2%），窗口里每秒换 8 张、最长间隔 0.22 秒。
- **设置**：摄像头（本机 dshow 设备下拉）、分辨率和帧率（只列这个摄像头支持的 MJPEG 档，720p 以上，15 / 30 帧，`gop` 自动 = 帧率 × 2）、
  打包台编号、录像保存位置、显示小预览、显示取景框、开机自动启动（只有安装版有这个勾）。默认锁定，点「修改」才能改，保存 / 取消 / 离开本页后重新锁上；
  首次安装还没选过摄像头时直接是可编辑状态并先打开「设置」。保存后摄像头 / 档位 / 台号 / 预览**马上生效**（录像收尾后按新设置重开，不算中断）；
  录像保存位置要重开程序才换。值存在 `%LOCALAPPDATA%\PackingVideo\settings.json`（`settings.user_dir()`，环境变量 `PACKING_VIDEO_HOME` 可改），
  **优先于 config.py**；网页存储（今日存档、待发队列）在同目录 `webview\`。和浏览器里的存储不相通：从浏览器换到窗口的那天，浏览器里已扫的不会带过来。
- 开机自启 = 当前用户注册表 `HKCU\...\Run\PackingVideo`，安装包的勾和设置页的勾是同一个，卸载时删掉。

- **扫码端就是 `扫码/扫码回流.html`**，不另写扫码程序。从 `http://localhost:8765/scan` 打开时才联动录像；
  直接双击 html 文件打开时行为和原来完全一样（有货清单流程不受影响）。
- 联动规则：所有 **LP 格式**和直邮 **`PTYY`+11 位** 的扫码（绿 / 黄 / 重复都算，**不看白名单**）、**清单内的 `SF`+13 位**（名单外的 SF 当误扫天猫面单的 SF 码，不发）和 `PAUSE` 码都发给服务（三渠道混扫，ISSUES-扫码回流 [扫码] D）。
  服务端不看前缀，只要求字母数字（可带 `-`）≤ 64 位，三种运单的录像、结束扫码、查询、统计都一样。
  发送先进浏览器本地队列再发，服务暂时连不上也不丢、按原扫码时刻补发；顶栏「录像正常 / 录像中断 / 待发 n」，
  磁盘不足、画面冻结重启等告警也挂在顶栏（最近 5 分钟内的）。
- **结束扫码**（[打包录像] C，可选）：同台上一次扫的就是这个号（中间没扫别的号 / PAUSE）→ 再扫一次 = 这单打完，
  片段截到结束扫码 + 5 秒，状态「闭环」；扫码页显示绿色「结束」，不再报「重复」。5 秒内同号重扫 = 误扫忽略（扫码页显示「已忽略」）；
  中间扫过别的号或 PAUSE、或开始已超过 30 分钟再扫 = 新一段（同号多段，查询全列）。原「60 秒内同台同号算一次」规则已取消。
  扫码页本地先按同一规则判定，服务端 `store.add_scan` 再判一次（`/api/scan` 返回 `kind` = start / end / fast）。
- 片段 = 扫码 − 10 秒 ~ 结束扫码 + 5 秒（闭环）；没扫结束码 → 截到同台下一次扫码（含 PAUSE）+ 5 秒；
  10 分钟内没有下一次 → 截 10 分钟、状态「timeout」（之后再收到结束扫码会按结束码重截）。
  `-c copy` 不重编码，开头最多早一个关键帧（2 秒）；录像有中断时把两侧拼起来并在查询页注明。
- **片段校验**：先写 `.part` 再改名；写完用 `ffmpeg -i` 读时长和编码（不依赖 ffprobe），再试解码开头 / 结尾各 2 秒；
  时长对不上、编码不对、解不出画面 → 状态「异常（bad）」，文件保留、查询页可看可重截。
- 片段状态：闭环 closed / 截到下一单 ok / 超时 timeout / 异常 bad / 截取失败 failed / 等待截取 pending / 已过保留期 expired。
- 录像进程退出（拔摄像头、崩溃）→ 5 秒后自动重启；ffmpeg 还活着但最新分段 30 秒不变大（取帧卡住 / 摄像头掉线 = **画面冻结**）
  → 强制结束再重启。都写 `<video_root>/logs/alerts.log`；ffmpeg 报错在 `logs/ffmpeg.log`。
- **清理与磁盘**（janitor，每分钟）：连续分段保留 14 天（按文件名时间），片段按日期目录保留 180 天（连同 H.264 缓存，库里标 expired）。
  剩余 < 15% 报警；< 5 GiB 先删 H.264 缓存、再从最旧删分段直到 ≥ 10 GiB（最近 2 小时的不删），**不停录**；
  删不出空间才暂停录像、扫码页红屏，空间回来自动继续。阈值在 `settings.py`（`keep_*` / `disk_*`）。
- **给天猫的 H.264**：查询页「下载 H.264（给天猫）」点了才转（libx264，高于 1080p 的缩到 1080p，不放大），
  转好缓存为片段旁的 `<运单号>.h264.mp4`，下载名 `<运单号>_H264.mp4`；原片 HEVC 不动，重截时缓存作废。
- **每日统计**：查询页列近 14 天每天、每台的单数 / 闭环 / 截到下一单 / 超时 / 异常 / 失败 / 待截 / 重复（当天同号第二段及以后）。

## 打安装包（推荐的部署方式）

Windows 开发机上双击仓库根的 `build_packing_video_exe.bat`（或 `python packing_video/build_exe.py [--ffmpeg <ffmpeg.exe>] [--iscc <ISCC.exe>] [--no-installer]`）。
需要 `requirements-dev.txt`（PyInstaller、pywebview）、ffmpeg（`winget install Gyan.FFmpeg`）、Inno Setup 6（`winget install JRSoftware.InnoSetup`）。产出：

- `dist/PackingVideo_Setup_YYYY.MM.DD.exe`（约 80 MB）：拷到仓库电脑双击安装。装到 `%LOCALAPPDATA%\Programs\PackingVideo`，**不要管理员**；
  桌面图标、开始菜单（含卸载）、可选开机自启。程序开着时安装 / 卸载会提示先关掉（`AppMutex=PackingVideoApp`）。
  **升级**不覆盖 `config.py`；**升级和卸载都不删**录像和 `settings.json`（都不在安装目录里）。没有代码签名，首次可能出现 SmartScreen 提示（「更多信息」→「仍要运行」）。
- `dist/PackingVideo/`：安装包的内容（`PackingVideo.exe` 无控制台 + `_internal/` + `ffmpeg.exe` + `ffmpeg-LICENSE.txt` + `config.py` 样例 + `使用说明.txt`）。
- `dist/PackingVideo_YYYYMMDD.zip`：同一份文件夹，不想安装时解压即用（开机自启这时没有勾，原来的 `install_autostart.bat` 已去掉）。
- 安装脚本 `packing_video/installer.iss`；Inno Setup 6 没有官方简体中文语言包，向导文字在脚本的 `[Messages]` 里覆盖。

exe 的行为：
- 双击（不带参数）= 窗口程序；在命令行里 `PackingVideo.exe probe` / `serve` 等子命令照旧，输出打回那个命令行。
- 读 exe 旁的 `config.py` 和 `ffmpeg.exe`，再叠 `settings.json`。`video_root` 不写时有 D 盘用 `D:\video`；没有 D 盘：老的 zip 版在 exe 旁已有 `video\` 就接着用，否则 `%LOCALAPPDATA%\PackingVideo\video`（不放进安装目录）。
- ffmpeg 绑在主进程的作业对象上，主进程怎么退出都不会残留占着摄像头。
- 录像中断时按 `logs/ffmpeg.log` 最后一次输出认常见原因，告警直接写中文：找不到摄像头（附本机认到的摄像头名）、摄像头不支持现在设的分辨率帧率、摄像头被别的程序占用；退出码按有符号显示（-5 而不是 4294967291）。

改了代码或扫码回流.html 要重新打包、在仓库电脑上重新安装（exe 里是打包时的那一份）。

## 用源码部署（开发 / 调试）

1. 装 ffmpeg（`winget install Gyan.FFmpeg`）和 Python 3.11+；拉本仓库。
2. `python -m packing_video.pv probe`：看可用的 HEVC 硬件编码器、摄像头名、摄像头支持的分辨率 / 帧率（PRD A1–A3）。
3. 在本机 `config.py` 写 `PACKING_VIDEO = {...}`（格式见 `config.example.py`，键和默认值见 `settings.py`）。
   摄像头只支持 30 fps 时把 `framerate` 改成 30、`gop` 改成 60（保持 2 秒一个关键帧）。
4. `python -m packing_video.pv app` 开窗口试跑（要 `pip install pywebview`）；或老用法 `python -m packing_video.pv serve`，浏览器打开 `http://localhost:8765/scan`（扫码）和 `http://localhost:8765/`（查询）。
5. 稳定后用 NSSM 注册成服务（退出自动重启）：
   `nssm install PackingVideo <python.exe 路径> -m packing_video.pv serve`，工作目录设仓库根目录。

数据（录像、片段、`packing_video.db`）只在本机 `video_root` 下，`.gitignore` 已挡 `*.mkv / *.mp4 / *.db`。

## 现在能做 / 还没做

- MVP 已做：录像 + 守护重启、扫码联动、自动截取、查询 / 播放 / 下载、查询与下载写 `access_log`。
- [打包录像] C 已做（2026-12-19）：清理与磁盘告警、画面冻结重启、片段校验、结束扫码闭环、H.264 下载、每日统计、扫码页提示。
- [打包录像] E 已做（2026-12-22）：手动开始 / 暂停 / 停止录像、没录像时扫码红屏、设置页打开录像文件夹。
- [打包录像] D 已做（2026-12-22）：独立窗口程序、小预览 + 取景框、窗口里的设置、关窗确认、只开一个、安装包。
  待仓库电脑验证：WebView2 运行时（Windows 11 自带）、HEVC 原片在窗口里能否播放（不能就下载 H.264 看）、扫码枪焦点、SmartScreen。
- 服务**只绑 127.0.0.1**（只本机能看）。开局域网前要先做第二阶段的密码。
- 第二阶段（未做）：6 分钟无新分段发 Windows 通知、NTP 检查、
  密码、按「日期 + 时间段 + 台」手动截取、电子秤重量。
- 待现场验证：MX Brio 4K 15 fps MJPEG 是否稳定、hevc 硬件编码 8 小时 CPU 占用与文件大小（PRD A2–A4）、
  面单单号在画面里能否辨认、拔插摄像头 30 秒内恢复。

## 测试

`python -m pytest packing_video -q`（47 项；截取 / 校验 / H.264 的集成用例需要 PATH 里有 ffmpeg，没有就跳过）。
