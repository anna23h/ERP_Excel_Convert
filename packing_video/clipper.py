"""clipper：按扫码时间从连续录像分段里截出每单的片段（PRD 5.3）。

片段 = 本次扫码 − pre_s ~ 同台下一次扫码（含 PAUSE）+ post_s；
timeout_s 内没有下一次扫码 → 截到扫码 + timeout_s，status=timeout。
截取用 -c copy（不重编码），关键帧 2 秒一个，开头误差 ≤ 2 秒（前面留了 10 秒余量）。
"""
import os
import re
import subprocess
import tempfile
import time
from datetime import datetime

from . import store as S

SEG_RE = re.compile(r"^(?P<desk>.+)_(?P<ts>\d{8}_\d{6})\.mkv$", re.I)
GAP_TOL = 2.0          # 相邻分段首尾差 ≤ 2 秒算连续
NO_WIN = getattr(subprocess, "CREATE_NO_WINDOW", 0)


# —— 分段 ——
def list_segments(seg_dir, desk_id):
    """[(start_ts, end_ts, path)]，按开始时间排序。开始 = 文件名里的本地时间，结束 = 文件最后写入时间。"""
    out = []
    if not os.path.isdir(seg_dir):
        return out
    for name in os.listdir(seg_dir):
        m = SEG_RE.match(name)
        if not m or m.group("desk").upper() != desk_id.upper():
            continue
        p = os.path.join(seg_dir, name)
        start = datetime.strptime(m.group("ts"), "%Y%m%d_%H%M%S").timestamp()
        try:
            end = os.path.getmtime(p)
        except OSError:
            continue
        if end > start:
            out.append((start, end, p))
    out.sort()
    return out


def runs_covering(segments, start, end):
    """与 [start, end] 有交集的分段，按连续性切成若干组。"""
    hit = [s for s in segments if s[1] > start and s[0] < end]
    runs = []
    for seg in hit:
        if runs and seg[0] - runs[-1][-1][1] <= GAP_TOL:
            runs[-1].append(seg)
        else:
            runs.append([seg])
    return runs


# —— 区间规则 ——
def plan(scan_ts, next_ts, now, cfg):
    """返回 (start, end, status)；还不到截取时间返回 None。"""
    start = scan_ts - cfg["pre_s"]
    if next_ts is not None and next_ts - scan_ts <= cfg["timeout_s"]:
        end, status = next_ts + cfg["post_s"], "ok"
    elif next_ts is not None or now >= scan_ts + cfg["timeout_s"]:
        end, status = scan_ts + cfg["timeout_s"], "timeout"
    else:
        return None
    if now < end + cfg["clip_delay_s"]:
        return None
    return start, end, status


# —— ffmpeg ——
def _run(cmd):
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", creationflags=NO_WIN)
    if r.returncode != 0:
        raise RuntimeError(f"{os.path.basename(cmd[0])} 退出码 {r.returncode}: {r.stderr.strip()[-600:]}")
    return r.stdout


def _info(cfg, path):
    """`ffmpeg -i` 的说明文字（只读头，不解码）。部署只带 ffmpeg.exe，不依赖 ffprobe。"""
    r = subprocess.run([cfg["ffmpeg"], "-hide_banner", "-i", path], capture_output=True, text=True,
                       encoding="utf-8", errors="replace", creationflags=NO_WIN)
    return r.stderr


def probe_duration(cfg, path):
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", _info(cfg, path))
    return int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3)) if m else 0.0


def _codec(cfg, path):
    m = re.search(r"Stream #\S+.*?: Video: (\w+)", _info(cfg, path))
    return m.group(1) if m else ""


def _concat_list(paths, tmpdir):
    lst = os.path.join(tmpdir, f"list_{os.getpid()}_{time.monotonic_ns()}.txt")
    with open(lst, "w", encoding="utf-8") as f:
        for p in paths:
            f.write("file '" + os.path.abspath(p).replace("\\", "/").replace("'", r"'\''") + "'\n")
    return lst


def cut(cfg, segments, start, end, out_path):
    """从分段截 [start, end] 到 out_path（mp4, -c copy, faststart）。返回 (覆盖秒数, 备注)。

    每个分段单独截自己那一截（直接对 mkv 做 -ss，按关键帧定位），再用 concat 拼起来。
    不对 concat 输入做 -ss：实测 concat demuxer 的定位会多带进 2 秒左右。
    """
    runs = runs_covering(segments, start, end)
    if not runs:
        raise RuntimeError("该时段没有录像分段（录像未运行或分段已清理）")
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    tag = ["-tag:v", "hvc1"] if _codec(cfg, runs[0][0][2]) == "hevc" else []
    final = tag + ["-movflags", "+faststart", out_path]
    ff = [cfg["ffmpeg"], "-hide_banner", "-loglevel", "error", "-y"]
    covered = 0.0
    with tempfile.TemporaryDirectory() as tmp:
        jobs = []
        for seg in (seg for run in runs for seg in run):
            s0, e0 = max(start, seg[0]), min(end, seg[1])
            if e0 - s0 >= 0.1:
                jobs.append((seg, s0, e0))
                covered += e0 - s0
        pieces = []
        for i, (seg, s0, e0) in enumerate(jobs):
            cmd = ff + (["-ss", f"{s0 - seg[0]:.3f}"] if s0 > seg[0] else []) + ["-i", seg[2]]
            cmd += ["-t", f"{e0 - s0:.3f}", "-map", "0:v:0", "-c", "copy", "-avoid_negative_ts", "make_zero"]
            if len(jobs) == 1:
                _run(cmd + final)
            else:
                pieces.append(os.path.join(tmp, f"piece{i}.mkv"))
                _run(cmd + [pieces[-1]])
        if pieces:
            _run(ff + ["-f", "concat", "-safe", "0", "-i", _concat_list(pieces, tmp), "-c", "copy"] + final)
    note = None
    if len(runs) > 1:
        note = f"录像有 {len(runs) - 1} 处中断，片段由 {len(runs)} 段拼成（画面水印为准）"
    elif covered < (end - start) - GAP_TOL:
        note = f"该时段只有 {covered:.0f}/{end - start:.0f} 秒录像"
    return covered, note


def clip_path(cfg, tracking_no, scan_ts, scan_id):
    day = datetime.fromtimestamp(scan_ts).strftime("%Y%m%d")
    base = os.path.join(cfg["clips_dir"], day, f"{tracking_no}.mp4")
    if not os.path.exists(base):
        return base
    return os.path.join(cfg["clips_dir"], day, f"{tracking_no}_{scan_id}.mp4")


# —— 一轮处理 ——
def process_scan(st, cfg, scan, now, segments=None, force=False):
    """尝试给一次扫码出片段。返回新状态（None = 还没到时间）。"""
    ts = S.parse_utc(scan["scanned_at_utc"])
    nxt = st.next_scan(scan)
    p = plan(ts, S.parse_utc(nxt["scanned_at_utc"]) if nxt else None, now, cfg)
    if p is None:
        return None
    start, end, status = p
    if segments is None:
        segments = list_segments(cfg["segments_dir"], scan["desk_id"])
    old = st.clip_for_scan(scan["id"])
    out = old["file_path"] if old and old.get("file_path") else clip_path(cfg, scan["tracking_no"], ts, scan["id"])
    try:
        covered, note = cut(cfg, segments, start, end, out)
    except Exception as e:  # noqa: BLE001 — 截取失败只记错，不影响分段
        if not force and now < end + cfg["stale_s"]:
            st.upsert_clip(scan, start, end, "pending", None, f"等待重试：{e}")
            return "pending"
        st.upsert_clip(scan, start, end, "failed", None, str(e))
        return "failed"
    # 分段可能还没写到结束点（ffmpeg 缓冲）→ 稍后重截，过了 stale_s 就按现有的收
    if covered < (end - start) - GAP_TOL and not force and now < end + cfg["stale_s"] \
            and (not segments or segments[-1][1] < end):
        st.upsert_clip(scan, start, end, "pending", out, "等待录像写入")
        return "pending"
    st.upsert_clip(scan, start, end, status, out, note)
    return status


def run_once(st, cfg, now=None):
    """处理所有还没有片段、或片段待重试的扫码。返回 {状态: 数量}。"""
    now = time.time() if now is None else now
    todo = st.scans_without_clip() + [st.get_scan(c["scan_id"]) for c in st.clips_by_status("pending")]
    seg_cache, stats = {}, {}
    for scan in todo:
        desk = scan["desk_id"]
        if desk not in seg_cache:
            seg_cache[desk] = list_segments(cfg["segments_dir"], desk)
        r = process_scan(st, cfg, scan, now, seg_cache[desk])
        if r:
            stats[r] = stats.get(r, 0) + 1
    return stats
