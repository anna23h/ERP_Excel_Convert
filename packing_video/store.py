"""SQLite：scans / clips / access_log（PRD §6）。

clips.status：closed 闭环（扫了结束码）/ ok 截到下一单 / timeout 10 分钟无下一单 / bad 校验不通过（文件在，标异常）/
failed 截不出 / pending 等待截取 / expired 超过保留期已清理。

时间：库里同时存 UTC 与本地 ISO（毫秒）；程序内部一律用 epoch 秒（float）计算。
"""
import sqlite3
import threading
import time
from datetime import datetime, timezone

SCHEMA = """
CREATE TABLE IF NOT EXISTS scans (
  id INTEGER PRIMARY KEY,
  tracking_no TEXT NOT NULL,
  scanned_at_utc TEXT NOT NULL,
  scanned_at_local TEXT NOT NULL,
  desk_id TEXT NOT NULL,
  weight_g INTEGER,
  operator TEXT,
  end_at_utc TEXT
);
CREATE INDEX IF NOT EXISTS idx_scans_tracking ON scans(tracking_no);
CREATE INDEX IF NOT EXISTS idx_scans_desk_time ON scans(desk_id, scanned_at_utc);

CREATE TABLE IF NOT EXISTS clips (
  id INTEGER PRIMARY KEY,
  scan_id INTEGER NOT NULL REFERENCES scans(id),
  tracking_no TEXT NOT NULL,
  start_utc TEXT NOT NULL,
  end_utc TEXT NOT NULL,
  file_path TEXT,
  status TEXT NOT NULL,
  error TEXT,
  created_at_utc TEXT NOT NULL
);
CREATE UNIQUE INDEX IF NOT EXISTS idx_clips_scan ON clips(scan_id);

CREATE TABLE IF NOT EXISTS access_log (
  id INTEGER PRIMARY KEY,
  tracking_no TEXT,
  action TEXT,
  user TEXT,
  at_utc TEXT NOT NULL
);
"""

PAUSE = "PAUSE"


def utc_iso(ts):
    return datetime.fromtimestamp(ts, timezone.utc).isoformat(timespec="milliseconds").replace("+00:00", "Z")


def local_iso(ts):
    return datetime.fromtimestamp(ts).isoformat(timespec="milliseconds")


def parse_utc(s):
    return datetime.fromisoformat(s.replace("Z", "+00:00")).timestamp()


class Store:
    def __init__(self, path):
        self.path = path
        self._lock = threading.Lock()
        self._db = sqlite3.connect(path, check_same_thread=False, isolation_level=None)
        self._db.row_factory = sqlite3.Row
        self._db.execute("PRAGMA journal_mode=WAL")
        self._db.executescript(SCHEMA)
        cols = {r[1] for r in self._db.execute("PRAGMA table_info(scans)")}
        if "end_at_utc" not in cols:   # [打包录像] C 之前建的库：补结束扫码列
            self._db.execute("ALTER TABLE scans ADD COLUMN end_at_utc TEXT")

    def q(self, sql, args=()):
        with self._lock:
            return [dict(r) for r in self._db.execute(sql, args).fetchall()]

    def x(self, sql, args=()):
        with self._lock:
            return self._db.execute(sql, args).lastrowid

    # —— scans ——
    def add_scan(self, tracking_no, ts, desk_id, fast_s=5, closed_max_s=1800, operator=None, weight_g=None):
        """写一次扫码，返回 (scan_id, kind)。

        kind：start = 新一单（新片段）；end = 结束扫码（同台上一次扫的就是这个号、还没结束、
        fast_s ~ closed_max_s 秒内再扫）→ 记在那一次的 end_at_utc，不新写一行；
        fast = 同号 fast_s 秒内重扫（含刚扫完结束码又扫），当误扫忽略。中间扫过别的号或 PAUSE 再扫 = start。
        """
        tn = tracking_no.strip().upper()
        if tn != PAUSE:
            prev = self.q("SELECT id, tracking_no, scanned_at_utc, end_at_utc FROM scans WHERE desk_id=? "
                          "AND scanned_at_utc<=? ORDER BY scanned_at_utc DESC, id DESC LIMIT 1", (desk_id, utc_iso(ts)))
            if prev and prev[0]["tracking_no"] == tn:
                p = prev[0]
                last = parse_utc(p["end_at_utc"] or p["scanned_at_utc"])
                if ts - last < fast_s:
                    return p["id"], "fast"
                if not p["end_at_utc"] and ts - parse_utc(p["scanned_at_utc"]) <= closed_max_s:
                    self.x("UPDATE scans SET end_at_utc=? WHERE id=?", (utc_iso(ts), p["id"]))
                    # 已按超时截过的（打包超过 10 分钟）→ 退回待截，按结束码重截
                    self.x("UPDATE clips SET status='pending', error='收到结束扫码，重新截取' WHERE scan_id=?", (p["id"],))
                    return p["id"], "end"
        sid = self.x("INSERT INTO scans(tracking_no, scanned_at_utc, scanned_at_local, desk_id, weight_g, operator) "
                     "VALUES (?,?,?,?,?,?)", (tn, utc_iso(ts), local_iso(ts), desk_id, weight_g, operator))
        return sid, "start"

    def next_scan(self, scan):
        """同台下一次扫码（含 PAUSE）。"""
        r = self.q("SELECT * FROM scans WHERE desk_id=? AND (scanned_at_utc>? OR (scanned_at_utc=? AND id>?)) "
                   "ORDER BY scanned_at_utc, id LIMIT 1",
                   (scan["desk_id"], scan["scanned_at_utc"], scan["scanned_at_utc"], scan["id"]))
        return r[0] if r else None

    def scans_without_clip(self):
        return self.q("SELECT s.* FROM scans s LEFT JOIN clips c ON c.scan_id=s.id "
                      "WHERE s.tracking_no<>? AND c.id IS NULL ORDER BY s.scanned_at_utc", (PAUSE,))

    # —— clips ——
    def clip_for_scan(self, scan_id):
        r = self.q("SELECT * FROM clips WHERE scan_id=?", (scan_id,))
        return r[0] if r else None

    def upsert_clip(self, scan, start_ts, end_ts, status, file_path=None, error=None):
        old = self.clip_for_scan(scan["id"])
        now = utc_iso(time.time())
        if old:
            self.x("UPDATE clips SET start_utc=?, end_utc=?, file_path=?, status=?, error=? WHERE id=?",
                   (utc_iso(start_ts), utc_iso(end_ts), file_path, status, error, old["id"]))
            return old["id"]
        return self.x("INSERT INTO clips(scan_id, tracking_no, start_utc, end_utc, file_path, status, error, created_at_utc) "
                      "VALUES (?,?,?,?,?,?,?,?)",
                      (scan["id"], scan["tracking_no"], utc_iso(start_ts), utc_iso(end_ts), file_path, status, error, now))

    def clips_by_status(self, *statuses):
        marks = ",".join("?" * len(statuses))
        return self.q(f"SELECT c.*, s.desk_id, s.scanned_at_utc FROM clips c JOIN scans s ON s.id=c.scan_id "
                      f"WHERE c.status IN ({marks}) ORDER BY c.start_utc", statuses)

    def get_clip(self, clip_id):
        r = self.q("SELECT * FROM clips WHERE id=?", (clip_id,))
        return r[0] if r else None

    def get_scan(self, scan_id):
        r = self.q("SELECT * FROM scans WHERE id=?", (scan_id,))
        return r[0] if r else None

    def lookup(self, tracking_no):
        tn = tracking_no.strip().upper()
        return self.q("SELECT s.id AS scan_id, s.tracking_no, s.scanned_at_utc, s.scanned_at_local, s.desk_id, "
                      "s.operator, s.end_at_utc, c.id AS clip_id, c.status, c.error, c.start_utc, c.end_utc, c.file_path "
                      "FROM scans s LEFT JOIN clips c ON c.scan_id=s.id WHERE s.tracking_no=? "
                      "ORDER BY s.scanned_at_utc DESC", (tn,))

    def recent(self, limit=30):
        return self.q("SELECT s.id AS scan_id, s.tracking_no, s.scanned_at_local, s.scanned_at_utc, s.end_at_utc, "
                      "s.desk_id, c.id AS clip_id, c.status "
                      "FROM scans s LEFT JOIN clips c ON c.scan_id=s.id ORDER BY s.scanned_at_utc DESC LIMIT ?", (limit,))

    def expire_clips(self, paths):
        """片段文件被保留期清理后，库里标 expired（扫码记录保留）。"""
        for p in paths:
            self.x("UPDATE clips SET status='expired', error='超过保留期已清理' WHERE file_path=?", (p,))

    def stats(self, since_local_day):
        """每天、每台：单数（不含 PAUSE）+ 各片段状态数 + 重复（当天同号第二次及以后的开始扫码）。"""
        rows = self.q("SELECT substr(s.scanned_at_local,1,10) AS day, s.desk_id, s.tracking_no, c.status "
                      "FROM scans s LEFT JOIN clips c ON c.scan_id=s.id "
                      "WHERE s.tracking_no<>? AND s.scanned_at_local>=? ORDER BY s.scanned_at_utc, s.id",
                      (PAUSE, since_local_day))
        out, seen = {}, set()
        for r in rows:
            k = (r["day"], r["desk_id"])
            d = out.setdefault(k, {"day": r["day"], "desk_id": r["desk_id"], "total": 0, "repeat": 0})
            d["total"] += 1
            st = r["status"] or "pending"
            d[st] = d.get(st, 0) + 1
            if (r["day"], r["tracking_no"]) in seen:
                d["repeat"] += 1
            seen.add((r["day"], r["tracking_no"]))
        return sorted(out.values(), key=lambda d: (d["day"], d["desk_id"]), reverse=True)

    def log_access(self, tracking_no, action, user, ts):
        self.x("INSERT INTO access_log(tracking_no, action, user, at_utc) VALUES (?,?,?,?)",
               (tracking_no, action, user, utc_iso(ts)))
