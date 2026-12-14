"""SQLite：scans / clips / access_log（PRD §6）。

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
  operator TEXT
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

    def q(self, sql, args=()):
        with self._lock:
            return [dict(r) for r in self._db.execute(sql, args).fetchall()]

    def x(self, sql, args=()):
        with self._lock:
            return self._db.execute(sql, args).lastrowid

    # —— scans ——
    def add_scan(self, tracking_no, ts, desk_id, dedup_s, operator=None, weight_g=None):
        """写一次扫码。同台同号 dedup_s 秒内已有记录 → 不写，返回 (旧 id, True)。"""
        tn = tracking_no.strip().upper()
        if tn != PAUSE:
            prev = self.q("SELECT id, scanned_at_utc FROM scans WHERE desk_id=? AND tracking_no=? "
                          "ORDER BY scanned_at_utc DESC LIMIT 1", (desk_id, tn))
            if prev and abs(ts - parse_utc(prev[0]["scanned_at_utc"])) < dedup_s:
                return prev[0]["id"], True
        sid = self.x("INSERT INTO scans(tracking_no, scanned_at_utc, scanned_at_local, desk_id, weight_g, operator) "
                     "VALUES (?,?,?,?,?,?)", (tn, utc_iso(ts), local_iso(ts), desk_id, weight_g, operator))
        return sid, False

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
                      "s.operator, c.id AS clip_id, c.status, c.error, c.start_utc, c.end_utc, c.file_path "
                      "FROM scans s LEFT JOIN clips c ON c.scan_id=s.id WHERE s.tracking_no=? "
                      "ORDER BY s.scanned_at_utc DESC", (tn,))

    def recent(self, limit=30):
        return self.q("SELECT s.id AS scan_id, s.tracking_no, s.scanned_at_local, s.desk_id, c.id AS clip_id, c.status "
                      "FROM scans s LEFT JOIN clips c ON c.scan_id=s.id ORDER BY s.scanned_at_utc DESC LIMIT ?", (limit,))

    def log_access(self, tracking_no, action, user, ts):
        self.x("INSERT INTO access_log(tracking_no, action, user, at_utc) VALUES (?,?,?,?)",
               (tracking_no, action, user, utc_iso(ts)))
