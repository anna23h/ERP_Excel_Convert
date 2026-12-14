"""packing_video 单测。纯逻辑不需要 ffmpeg；截取 / 服务的集成用例在没有 ffmpeg 时跳过。"""
import json
import os
import shutil
import subprocess
import sys
import threading
import time
import urllib.request
from datetime import datetime
from http.server import ThreadingHTTPServer

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from packing_video import clipper as C  # noqa: E402
from packing_video import recorder as R  # noqa: E402
from packing_video import server as SV  # noqa: E402
from packing_video import settings  # noqa: E402
from packing_video import store as S  # noqa: E402

HAS_FF = shutil.which("ffmpeg")
needs_ff = pytest.mark.skipif(not HAS_FF, reason="没有 ffmpeg")
T0 = datetime(2026, 12, 14, 9, 0, 0).timestamp()   # 本地 09:00:00


def cfg_for(tmp_path, **kw):
    cfg = settings.load(dict({"video_root": str(tmp_path), "encoder": "libx264", "clip_delay_s": 20}, **kw))
    settings.ensure_dirs(cfg)
    return cfg


# —— store ——
def test_add_scan_dedups_same_desk_within_60s(tmp_path):
    st = S.Store(str(tmp_path / "t.db"))
    a, dup_a = st.add_scan("lp001", T0, "DESK1", 60)
    b, dup_b = st.add_scan("LP001", T0 + 30, "DESK1", 60)
    c, dup_c = st.add_scan("LP001", T0 + 90, "DESK1", 60)       # 60 秒后再扫 → 新一次（切新片段）
    d, dup_d = st.add_scan("LP001", T0 + 95, "DESK2", 60)       # 别的台不去重
    assert (dup_a, dup_b, dup_c, dup_d) == (False, True, False, False)
    assert a == b and len({a, c, d}) == 3
    assert [r["scan_id"] for r in st.lookup("lp001")] == [d, c, a]


def test_pause_is_never_deduped_and_ends_previous(tmp_path):
    st = S.Store(str(tmp_path / "t.db"))
    a, _ = st.add_scan("LP001", T0, "DESK1", 60)
    st.add_scan("PAUSE", T0 + 5, "DESK1", 60)
    _, dup = st.add_scan("PAUSE", T0 + 6, "DESK1", 60)
    st.add_scan("LP002", T0 + 3, "DESK2", 60)
    assert dup is False
    nxt = st.next_scan(st.get_scan(a))
    assert nxt["tracking_no"] == "PAUSE" and S.parse_utc(nxt["scanned_at_utc"]) == pytest.approx(T0 + 5, abs=0.01)
    assert [s["tracking_no"] for s in st.scans_without_clip()] == ["LP001", "LP002"]   # PAUSE 不出片段


# —— 区间规则 ——
CFG = {"pre_s": 10, "post_s": 5, "timeout_s": 600, "clip_delay_s": 20}


def test_plan_next_scan_defines_end():
    assert C.plan(T0, T0 + 100, T0 + 125, CFG) == (T0 - 10, T0 + 105, "ok")
    assert C.plan(T0, T0 + 100, T0 + 124, CFG) is None          # 结束点 +20 秒前不截


def test_plan_timeout_without_next_or_next_too_late():
    assert C.plan(T0, None, T0 + 619, CFG) is None
    assert C.plan(T0, None, T0 + 620, CFG) == (T0 - 10, T0 + 600, "timeout")
    assert C.plan(T0, T0 + 900, T0 + 620, CFG) == (T0 - 10, T0 + 600, "timeout")


def test_runs_split_on_gap():
    segs = [(0, 300, "a"), (300.5, 600, "b"), (620, 900, "c"), (900, 1200, "d")]
    runs = C.runs_covering(segs, 290, 905)
    assert [[s[2] for s in r] for r in runs] == [["a", "b"], ["c", "d"]]
    assert C.runs_covering(segs, 1300, 1400) == []


def test_list_segments_filters_desk_and_uses_name_time(tmp_path):
    for name in ("DESK1_20261214_090000.mkv", "DESK2_20261214_090000.mkv", "junk.mkv"):
        p = tmp_path / name
        p.write_bytes(b"x")
        os.utime(p, (T0 + 300, T0 + 300))
    segs = C.list_segments(str(tmp_path), "desk1")
    assert [(s[0], s[1], os.path.basename(s[2])) for s in segs] == [(T0, T0 + 300, "DESK1_20261214_090000.mkv")]


# —— recorder 命令 ——
def test_build_cmd_segments_and_watermark(tmp_path):
    cfg = cfg_for(tmp_path, desk_id="DESK3")
    cmd = R.build_cmd(cfg, "hevc_amf")
    assert cmd[cmd.index("-i") + 1] == "video=Logitech MX Brio"
    assert cmd[cmd.index("-g") + 1] == "30" and cmd[cmd.index("-segment_time") + 1] == "300"
    assert cmd[-1].endswith("DESK3_%Y%m%d_%H%M%S.mkv")
    assert "text='DESK3 %{localtime" in cmd[cmd.index("-vf") + 1]


# —— 截取集成（真 ffmpeg）——
def about(cfg, path, want, pieces=1):
    """-c copy 从关键帧前开始：时长不短于应有，最多每截一处多一个 GOP（这里 gop=15 → 1 秒）。"""
    d = C.probe_duration(cfg, path)
    assert want - 0.2 <= d <= want + pieces * cfg["gop"] / cfg["framerate"] + 0.3, d


def make_segments(cfg, desk, starts, length=10):
    """在 starts（本地 epoch）各造一段 length 秒的 mkv，mtime 设为结束时刻。"""
    for st in starts:
        name = f"{desk}_{datetime.fromtimestamp(st).strftime('%Y%m%d_%H%M%S')}.mkv"
        p = os.path.join(cfg["segments_dir"], name)
        subprocess.run([cfg["ffmpeg"], "-hide_banner", "-loglevel", "error", "-y", "-f", "lavfi", "-i",
                        f"testsrc2=size=320x240:rate=15:duration={length}"] + R.encoder_args("libx264", cfg) + [p],
                       check=True)
        os.utime(p, (st + length, st + length))


@needs_ff
def test_clip_spans_segments_and_marks_timeout(tmp_path):
    cfg = cfg_for(tmp_path, pre_s=3, post_s=2, timeout_s=8, gop=15)
    make_segments(cfg, "DESK1", [T0, T0 + 10, T0 + 20])
    st = S.Store(cfg["db_path"])
    a, _ = st.add_scan("LP0001", T0 + 6, "DESK1", 60)      # 下一次在 +12 → 片段 3 ~ 14，跨两段
    b, _ = st.add_scan("LP0002", T0 + 12, "DESK1", 60)     # 之后没有扫码 → timeout：9 ~ 20
    stats = C.run_once(st, cfg, now=T0 + 3600)
    assert stats == {"ok": 1, "timeout": 1}
    ca, cb = st.clip_for_scan(a), st.clip_for_scan(b)
    assert ca["file_path"].endswith(os.path.join("20261214", "LP0001.mp4"))
    about(cfg, ca["file_path"], 11)
    assert cb["status"] == "timeout"
    about(cfg, cb["file_path"], 11)
    assert C.run_once(st, cfg, now=T0 + 3600) == {}          # 已截过的不重复截


@needs_ff
def test_clip_across_recording_gap_and_missing_video(tmp_path):
    cfg = cfg_for(tmp_path, pre_s=2, post_s=2, timeout_s=60, gop=15)
    make_segments(cfg, "DESK1", [T0, T0 + 30])                # 10–30 秒没有录像
    st = S.Store(cfg["db_path"])
    a, _ = st.add_scan("LP0001", T0 + 5, "DESK1", 60)
    st.add_scan("LP0002", T0 + 33, "DESK1", 60)
    c, _ = st.add_scan("LP0003", T0 + 500, "DESK1", 60)      # 完全没录像
    st.add_scan("PAUSE", T0 + 510, "DESK1", 60)
    C.run_once(st, cfg, now=T0 + 3600)
    ca, cc = st.clip_for_scan(a), st.clip_for_scan(c)
    assert ca["status"] == "ok" and "1 处中断" in ca["error"]
    about(cfg, ca["file_path"], 12, pieces=2)   # 3–10 + 30–35
    assert cc["status"] == "failed" and "没有录像分段" in cc["error"]


@needs_ff
def test_clip_waits_while_recording_lags(tmp_path):
    cfg = cfg_for(tmp_path, pre_s=2, post_s=2, timeout_s=60, gop=15)
    make_segments(cfg, "DESK1", [T0])                         # 录像只写到 +10
    st = S.Store(cfg["db_path"])
    a, _ = st.add_scan("LP0001", T0 + 5, "DESK1", 60)
    st.add_scan("LP0002", T0 + 15, "DESK1", 60)               # 片段要到 +17
    assert C.run_once(st, cfg, now=T0 + 40)["pending"] == 1
    assert st.clip_for_scan(a)["status"] == "pending"
    C.run_once(st, cfg, now=T0 + 3600)                        # 过了 stale_s 就按现有的收
    assert st.clip_for_scan(a)["status"] == "ok" and "只有" in st.clip_for_scan(a)["error"]


# —— HTTP 服务 ——
@pytest.fixture
def live(tmp_path):
    cfg = cfg_for(tmp_path, port=0)
    app = {"cfg": cfg, "store": S.Store(cfg["db_path"]), "log": lambda m: None,
           "stop": threading.Event(), "wake": threading.Event()}
    httpd = ThreadingHTTPServer(("127.0.0.1", 0), SV.make_handler(app))
    threading.Thread(target=httpd.serve_forever, daemon=True).start()
    yield app, f"http://127.0.0.1:{httpd.server_address[1]}"
    httpd.shutdown()


def _req(url, data=None, headers=None):
    req = urllib.request.Request(url, data=json.dumps(data).encode() if data is not None else None,
                                 headers=dict({"Content-Type": "application/json"}, **(headers or {})))
    with urllib.request.urlopen(req) as r:
        return r.status, dict(r.headers), r.read()


def test_api_scan_lookup_health_and_pages(live):
    app, base = live
    at = S.utc_iso(time.time() - 3)
    _, _, b = _req(base + "/api/scan", {"tracking_no": "lp123", "at": at})
    r1 = json.loads(b)
    _, _, b = _req(base + "/api/scan", {"tracking_no": "LP123"})
    assert r1["dup"] is False and json.loads(b)["dup"] is True
    with pytest.raises(urllib.error.HTTPError):
        _req(base + "/api/scan", {"tracking_no": "LP 1;drop"})
    d = json.loads(_req(base + "/api/lookup?no=lp123")[2])
    assert len(d["scans"]) == 1 and d["scans"][0]["scanned_at_utc"] == at
    assert json.loads(_req(base + "/api/health")[2])["recording"] is False     # 没有分段
    assert "运单扫码回流" in _req(base + "/scan")[2].decode("utf-8")
    assert "打包录像查询" in _req(base + "/")[2].decode("utf-8")
    assert app["store"].q("SELECT action FROM access_log") == [{"action": "lookup"}]


def test_clip_range_request(live, tmp_path):
    app, base = live
    st = app["store"]
    sid, _ = st.add_scan("LP9", T0, "DESK1", 60)
    f = tmp_path / "x.mp4"
    f.write_bytes(bytes(range(256)) * 4)
    st.upsert_clip(st.get_scan(sid), T0 - 10, T0 + 5, "ok", str(f))
    cid = st.clip_for_scan(sid)["id"]
    code, h, body = _req(f"{base}/clip/{cid}", headers={"Range": "bytes=10-19"})
    assert code == 206 and body == bytes(range(10, 20)) and h["Content-Range"] == "bytes 10-19/1024"
    code, h, body = _req(f"{base}/clip/{cid}?dl=1")
    assert code == 200 and len(body) == 1024 and "attachment" in h["Content-Disposition"]
    assert [r["action"] for r in st.q("SELECT action FROM access_log")] == ["download"]   # 中段区间请求（拖动）不记


def test_second_instance_cannot_bind_same_port(tmp_path):
    cfg = cfg_for(tmp_path, port=0)
    first = SV.ExclusiveServer(("127.0.0.1", 0), None)
    try:
        cfg["port"] = first.server_address[1]
        with pytest.raises(SV.PortBusy):
            SV.serve(cfg, with_recorder=False)
    finally:
        first.server_close()
