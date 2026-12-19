"""janitor：按保留期清理录像、盯磁盘空间（[打包录像] C ①②）。

- 连续分段保留 keep_segments_days 天（按文件名里的时间），单号片段按日期目录保留 keep_clips_days 天
  （连同 H.264 缓存），清掉的片段库里标 expired，扫码记录保留。
- 剩余 < disk_warn_pct% → 报警；< disk_min_gib → 先删 H.264 缓存，再从最旧删分段（最近 keep_recent_s 秒的不删），
  不停录；删不出空间才暂停录像（recorder.block），空间回来自动继续。
"""
import os
import shutil
import time
from datetime import datetime, timedelta

from . import clipper
from . import recorder as R

GIB = 1024 ** 3


def _seg_start(name):
    m = clipper.SEG_RE.match(name)
    if not m:
        return None
    return datetime.strptime(m.group("ts"), "%Y%m%d_%H%M%S").timestamp()


def _segments(cfg):
    """[(开始 epoch, 路径)]，所有台（同一录制机的 segments 目录），从旧到新。"""
    out = []
    try:
        names = os.listdir(cfg["segments_dir"])
    except OSError:
        return out
    for n in names:
        t = _seg_start(n)
        if t is not None:
            out.append((t, os.path.join(cfg["segments_dir"], n)))
    out.sort()
    return out


def _rm(path):
    try:
        os.remove(path)
        return True
    except OSError:   # Windows 上 ffmpeg 正在写的文件删不掉，跳过
        return False


def purge_old(cfg, st, now):
    """按保留期清理。返回 (删掉的分段数, 删掉的片段日期目录数)。"""
    seg_cut = now - cfg["keep_segments_days"] * 86400
    nseg = sum(_rm(p) for t, p in _segments(cfg) if t < seg_cut)
    day_cut = (datetime.fromtimestamp(now) - timedelta(days=cfg["keep_clips_days"])).strftime("%Y%m%d")
    ndays = 0
    try:
        days = os.listdir(cfg["clips_dir"])
    except OSError:
        days = []
    for d in days:
        p = os.path.join(cfg["clips_dir"], d)
        if len(d) == 8 and d.isdigit() and d < day_cut and os.path.isdir(p):
            files = [os.path.join(p, f) for f in os.listdir(p)]
            shutil.rmtree(p, ignore_errors=True)
            st.expire_clips(files)
            ndays += 1
    return nseg, ndays


def disk(cfg):
    u = shutil.disk_usage(cfg["video_root"])
    return u.free, u.free / u.total * 100 if u.total else 100.0


def make_room(cfg, now, need_free):
    """空间不足：先删 H.264 缓存（能重转），再从最旧删分段，最近 keep_recent_s 秒的不删。返回删掉的文件数。"""
    n = 0
    for root, _, files in os.walk(cfg["clips_dir"]):
        for f in files:
            if f.endswith(".h264.mp4") and _rm(os.path.join(root, f)):
                n += 1
    for t, p in _segments(cfg):
        if disk(cfg)[0] >= need_free:
            break
        if t >= now - cfg["keep_recent_s"]:
            break
        n += _rm(p)
    return n


class Janitor:
    """一轮 = 保留期清理 + 磁盘检查。state：ok / warn（< disk_warn_pct%）/ low（腾过空间）/ full（腾不出，已暂停录像）。"""

    def __init__(self, cfg, st, rec=None, log=print):
        self.cfg, self.st, self.rec, self.log = cfg, st, rec, log
        self.state, self.free_gib, self.free_pct = "ok", None, None

    def _alert(self, msg):
        if self.rec is not None:
            self.rec.alert(msg)
        else:
            R.write_alert(self.cfg, msg, self.log)

    def run_once(self, now=None):
        cfg = self.cfg
        now = time.time() if now is None else now
        nseg, ndays = purge_old(cfg, self.st, now)
        if nseg or ndays:
            self.log(f"清理：超过保留期的分段 {nseg} 个、片段 {ndays} 天")
        free, pct = disk(cfg)
        floor = cfg["disk_min_gib"] * GIB
        state = "ok"
        if free < floor:
            n = make_room(cfg, now, floor * 2)
            free, pct = disk(cfg)
            if free < floor:
                state = "full"
            else:
                state = "low"
                self._alert(f"磁盘剩余不足 {cfg['disk_min_gib']} GiB：已提前删掉 {n} 个最旧的录像文件腾出空间")
        elif pct < cfg["disk_warn_pct"]:
            state = "warn"
        if state == "full":
            if self.rec is not None:
                self.rec.block(f"磁盘剩余 {free / GIB:.1f} GiB，删掉最旧录像后仍不足 {cfg['disk_min_gib']} GiB")
        elif self.rec is not None and self.rec.blocked is not None:
            self.rec.unblock()
        if state == "warn" and self.state not in ("warn", "low"):
            self._alert(f"磁盘剩余 {pct:.0f}%（< {cfg['disk_warn_pct']}%），请清理或换大硬盘")
        self.state, self.free_gib, self.free_pct = state, round(free / GIB, 1), round(pct, 1)
        return state

    def info(self):
        return {"disk": self.state, "disk_free_gib": self.free_gib, "disk_free_pct": self.free_pct}
