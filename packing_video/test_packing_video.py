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


@pytest.fixture(autouse=True)
def _own_home(tmp_path, monkeypatch):
    """settings.json（窗口「设置」页存的）每个用例各用各的，不读本机真的那份。"""
    monkeypatch.setenv("PACKING_VIDEO_HOME", str(tmp_path / "pvhome"))


def cfg_for(tmp_path, **kw):
    cfg = settings.load(dict({"video_root": str(tmp_path), "encoder": "libx264", "clip_delay_s": 20}, **kw))
    settings.ensure_dirs(cfg)
    return cfg


# —— store ——
def test_add_scan_end_scan_fast_and_new_segment(tmp_path):
    st = S.Store(str(tmp_path / "t.db"))
    a, k1 = st.add_scan("lp001", T0, "DESK1")
    _, k2 = st.add_scan("LP001", T0 + 3, "DESK1")             # 5 秒内重扫 = 误扫忽略
    e, k3 = st.add_scan("LP001", T0 + 90, "DESK1")            # 中间没扫别的 → 结束扫码
    _, k4 = st.add_scan("LP001", T0 + 92, "DESK1")            # 刚扫完结束码又扫 → 忽略
    c, k5 = st.add_scan("LP001", T0 + 120, "DESK1")           # 已结束、5 秒后再扫 → 新一段
    d, k6 = st.add_scan("LP001", T0 + 95, "DESK2")            # 别的台各管各
    assert (k1, k2, k3, k4, k5, k6) == ("start", "fast", "end", "fast", "start", "start")
    assert e == a and len({a, c, d}) == 3
    assert S.parse_utc(st.get_scan(a)["end_at_utc"]) == pytest.approx(T0 + 90, abs=0.01)
    assert [r["scan_id"] for r in st.lookup("lp001")] == [c, d, a]


def test_add_scan_other_code_between_or_too_late_is_new_segment(tmp_path):
    st = S.Store(str(tmp_path / "t.db"))
    a, _ = st.add_scan("LP001", T0, "DESK1")
    st.add_scan("LP002", T0 + 30, "DESK1")
    b, k = st.add_scan("LP001", T0 + 60, "DESK1")             # 中间扫过别的号 → 新一段
    assert k == "start" and b != a and st.get_scan(a)["end_at_utc"] is None
    _, k = st.add_scan("LP001", T0 + 60 + 1801, "DESK1")      # 30 分钟后才再扫 → 新一段
    assert k == "start"
    st.add_scan("LP003", T0 + 5000, "DESK1")
    st.add_scan("PAUSE", T0 + 5010, "DESK1")
    assert st.add_scan("LP003", T0 + 5020, "DESK1")[1] == "start"   # 中间扫过 PAUSE → 新一段


def test_end_scan_after_timeout_clip_requeues(tmp_path):
    st = S.Store(str(tmp_path / "t.db"))
    a, _ = st.add_scan("LP001", T0, "DESK1")
    st.upsert_clip(st.get_scan(a), T0 - 10, T0 + 600, "timeout", "x.mp4")
    assert st.add_scan("LP001", T0 + 700, "DESK1")[1] == "end"
    assert st.clip_for_scan(a)["status"] == "pending"


def test_old_db_gets_end_column(tmp_path):
    import sqlite3
    db = str(tmp_path / "old.db")
    con = sqlite3.connect(db)
    con.execute("CREATE TABLE scans (id INTEGER PRIMARY KEY, tracking_no TEXT NOT NULL, scanned_at_utc TEXT NOT NULL, "
                "scanned_at_local TEXT NOT NULL, desk_id TEXT NOT NULL, weight_g INTEGER, operator TEXT)")
    con.commit()
    con.close()
    st = S.Store(db)
    a, _ = st.add_scan("LP001", T0, "DESK1")
    assert st.add_scan("LP001", T0 + 60, "DESK1")[1] == "end"


def test_stats_per_day_and_desk(tmp_path):
    st = S.Store(str(tmp_path / "t.db"))
    a, _ = st.add_scan("LP001", T0, "DESK1")
    b, _ = st.add_scan("LP002", T0 + 100, "DESK1")
    c, _ = st.add_scan("LP001", T0 + 200, "DESK1")            # 当天同号第二段 → 重复
    st.add_scan("PAUSE", T0 + 300, "DESK1")
    st.add_scan("LP009", T0 + 50, "DESK2")
    for sid, status in ((a, "closed"), (b, "bad"), (c, "timeout")):
        st.upsert_clip(st.get_scan(sid), T0, T0 + 1, status, "x")
    rows = {r["desk_id"]: r for r in st.stats("2026-12-14")}
    assert rows["DESK1"] == {"day": "2026-12-14", "desk_id": "DESK1", "total": 3, "repeat": 1,
                             "closed": 1, "bad": 1, "timeout": 1}
    assert rows["DESK2"]["pending"] == 1 and rows["DESK2"]["total"] == 1
    assert st.stats("2026-12-15") == []


def test_pause_is_never_deduped_and_ends_previous(tmp_path):
    st = S.Store(str(tmp_path / "t.db"))
    a, _ = st.add_scan("LP001", T0, "DESK1")
    st.add_scan("PAUSE", T0 + 5, "DESK1")
    _, kind = st.add_scan("PAUSE", T0 + 6, "DESK1")
    st.add_scan("LP002", T0 + 3, "DESK2")
    assert kind == "start"
    nxt = st.next_scan(st.get_scan(a))
    assert nxt["tracking_no"] == "PAUSE" and S.parse_utc(nxt["scanned_at_utc"]) == pytest.approx(T0 + 5, abs=0.01)
    assert [s["tracking_no"] for s in st.scans_without_clip()] == ["LP001", "LP002"]   # PAUSE 不出片段


# —— 区间规则 ——
CFG = {"pre_s": 10, "post_s": 5, "timeout_s": 600, "clip_delay_s": 20}


def test_plan_next_scan_defines_end():
    assert C.plan(T0, T0 + 100, T0 + 125, CFG) == (T0 - 10, T0 + 105, "ok")
    assert C.plan(T0, T0 + 100, T0 + 124, CFG) is None          # 结束点 +20 秒前不截


def test_plan_end_scan_wins_over_next_and_timeout():
    assert C.plan(T0, T0 + 100, T0 + 125, CFG, end_ts=T0 + 60) == (T0 - 10, T0 + 65, "closed")
    assert C.plan(T0, None, T0 + 84, CFG, end_ts=T0 + 60) is None
    assert C.plan(T0, None, T0 + 2000, CFG, end_ts=T0 + 900) == (T0 - 10, T0 + 905, "closed")   # 打包超过 10 分钟也以结束码为准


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
    cfg = cfg_for(tmp_path, desk_id="DESK3", preview=False)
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
    a, _ = st.add_scan("LP0001", T0 + 6, "DESK1")      # 下一次在 +12 → 片段 3 ~ 14，跨两段
    b, _ = st.add_scan("LP0002", T0 + 12, "DESK1")     # 之后没有扫码 → timeout：9 ~ 20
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
    a, _ = st.add_scan("LP0001", T0 + 5, "DESK1")
    st.add_scan("LP0002", T0 + 33, "DESK1")
    c, _ = st.add_scan("LP0003", T0 + 500, "DESK1")      # 完全没录像
    st.add_scan("PAUSE", T0 + 510, "DESK1")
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
    a, _ = st.add_scan("LP0001", T0 + 5, "DESK1")
    st.add_scan("LP0002", T0 + 15, "DESK1")               # 片段要到 +17
    assert C.run_once(st, cfg, now=T0 + 40)["pending"] == 1
    assert st.clip_for_scan(a)["status"] == "pending"
    C.run_once(st, cfg, now=T0 + 3600)                        # 过了 stale_s 就按现有的收
    assert st.clip_for_scan(a)["status"] == "ok" and "只有" in st.clip_for_scan(a)["error"]


# —— HTTP 服务 ——
@pytest.fixture
def live(tmp_path):
    cfg = cfg_for(tmp_path, port=0)
    app = {"cfg": cfg, "store": S.Store(cfg["db_path"]), "log": lambda m: None,
           "stop": threading.Event(), "wake": threading.Event(), "h264": SV.H264Jobs(cfg)}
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
    r2 = json.loads(b)
    assert r1["kind"] == "start" and r2["kind"] == "fast" and r2["dup"] is True
    with pytest.raises(urllib.error.HTTPError):
        _req(base + "/api/scan", {"tracking_no": "LP 1;drop"})
    d = json.loads(_req(base + "/api/lookup?no=lp123")[2])
    assert len(d["scans"]) == 1 and d["scans"][0]["scanned_at_utc"] == at
    assert json.loads(_req(base + "/api/health")[2])["recording"] is False     # 没有分段
    assert "运单扫码回流" in _req(base + "/scan")[2].decode("utf-8")
    assert "打包录像查询" in _req(base + "/")[2].decode("utf-8")
    assert app["store"].q("SELECT action FROM access_log") == [{"action": "lookup"}]


def test_api_scan_accepts_direct_ship_waybills(live):
    """三渠道混扫（ISSUES-扫码回流 [扫码] D）：直邮 PTYY / SF 运单和 LP 一样进 scans、一样能查、各自开始 / 结束。"""
    app, base = live
    for no in ("ptyy00000000010", "SF0000000000123", "LP0001"):
        assert json.loads(_req(base + "/api/scan", {"tracking_no": no, "at": S.utc_iso(time.time() - 60)})[2])["kind"] == "start"
    assert json.loads(_req(base + "/api/scan", {"tracking_no": "LP0001"})[2])["kind"] == "end"
    assert json.loads(_req(base + "/api/lookup?no=PTYY00000000010")[2])["scans"][0]["desk_id"] == "DESK1"
    assert json.loads(_req(base + "/api/lookup?no=sf0000000000123")[2])["scans"]
    page = _req(base + "/scan")[2].decode("utf-8")
    assert "PTYY" in page and "不在 SF 清单" in page                      # 托管的是新版扫码页


def test_clip_range_request(live, tmp_path):
    app, base = live
    st = app["store"]
    sid, _ = st.add_scan("LP9", T0, "DESK1")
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


# —— [打包录像] C：结束扫码闭环 / 片段校验 / H.264 ——
@needs_ff
def test_end_scan_gives_closed_clip(tmp_path):
    cfg = cfg_for(tmp_path, pre_s=2, post_s=1, timeout_s=60, gop=15)
    make_segments(cfg, "DESK1", [T0])
    st = S.Store(cfg["db_path"])
    a, _ = st.add_scan("LP0001", T0 + 3, "DESK1")
    assert st.add_scan("LP0001", T0 + 8, "DESK1")[1] == "end"   # 片段 1 ~ 9
    assert C.run_once(st, cfg, now=T0 + 3600) == {"closed": 1}
    about(cfg, st.clip_for_scan(a)["file_path"], 8)
    assert not [f for f in os.listdir(os.path.dirname(st.clip_for_scan(a)["file_path"])) if f.endswith(".part")]


@needs_ff
def test_verify_flags_broken_and_wrong_length(tmp_path):
    cfg = cfg_for(tmp_path, gop=15)
    make_segments(cfg, "DESK1", [T0])
    seg = C.list_segments(cfg["segments_dir"], "DESK1")[0][2]
    assert C.verify(cfg, seg, 10, codec="h264")[0] is True
    ok, note = C.verify(cfg, seg, 30)
    assert not ok and "时长" in note
    ok, note = C.verify(cfg, seg, 10, codec="hevc")
    assert not ok and "编码 h264" in note
    junk = tmp_path / "junk.mp4"
    junk.write_bytes(b"\0" * 4096)
    ok, note = C.verify(cfg, str(junk), 10)
    assert not ok and "解不出画面" in note


@needs_ff
def test_bad_clip_is_marked_bad(tmp_path, monkeypatch):
    cfg = cfg_for(tmp_path, pre_s=2, post_s=1, timeout_s=60, gop=15)
    make_segments(cfg, "DESK1", [T0])
    st = S.Store(cfg["db_path"])
    a, _ = st.add_scan("LP0001", T0 + 3, "DESK1")
    st.add_scan("LP0002", T0 + 6, "DESK1")
    monkeypatch.setattr(C, "probe_duration", lambda cfg, p: 0.5)      # 模拟写坏：时长对不上
    C.run_once(st, cfg, now=T0 + 3600)
    c = st.clip_for_scan(a)
    assert c["status"] == "bad" and "校验不通过" in c["error"] and os.path.exists(c["file_path"])


@needs_ff
def test_to_h264_scales_down_only(tmp_path):
    cfg = cfg_for(tmp_path, gop=15, h264_height=120)
    make_segments(cfg, "DESK1", [T0], length=3)
    seg = C.list_segments(cfg["segments_dir"], "DESK1")[0][2]
    out = C.to_h264(cfg, seg, str(tmp_path / "a.h264.mp4"))
    assert ", 160x120" in C._info(cfg, out) and C._codec(cfg, out) == "h264"
    out = C.to_h264(dict(cfg, h264_height=1080), seg, str(tmp_path / "b.h264.mp4"))
    assert ", 320x240" in C._info(cfg, out)                         # 不放大


@needs_ff
def test_api_h264_convert_then_download(live, tmp_path):
    app, base = live
    cfg, st = app["cfg"], app["store"]
    make_segments(cfg, "DESK1", [T0], length=3)
    clip = tmp_path / "LP7.mp4"
    shutil.copy(C.list_segments(cfg["segments_dir"], "DESK1")[0][2], clip)
    sid, _ = st.add_scan("LP7", T0, "DESK1")
    st.upsert_clip(st.get_scan(sid), T0, T0 + 3, "ok", str(clip))
    cid = st.clip_for_scan(sid)["id"]
    assert json.loads(_req(f"{base}/api/h264/{cid}")[2])["state"] == "none"
    with pytest.raises(urllib.error.HTTPError):
        _req(f"{base}/clip/{cid}?h264=1&dl=1")
    assert json.loads(_req(f"{base}/api/h264/{cid}", {})[2])["state"] in ("converting", "ready")
    for _ in range(100):
        if json.loads(_req(f"{base}/api/h264/{cid}")[2])["state"] == "ready":
            break
        time.sleep(0.1)
    code, h, body = _req(f"{base}/clip/{cid}?h264=1&dl=1")
    assert code == 200 and "LP7_H264.mp4" in h["Content-Disposition"] and len(body) > 1000
    assert [r["action"] for r in st.q("SELECT action FROM access_log")] == ["download_h264"]


def test_api_stats(live):
    app, base = live
    _req(base + "/api/scan", {"tracking_no": "LP1"})
    rows = json.loads(_req(base + "/api/stats?days=1")[2])
    assert rows[0]["total"] == 1 and rows[0]["pending"] == 1


# —— [打包录像] C：画面冻结 ——
def test_freeze_watch():
    w = R.FreezeWatch(30, started=0)
    assert w.feed(1, None) is False                 # 刚开，还没分段
    assert w.feed(30, None) is False
    assert w.feed(31, None) is True                 # 开了 30 秒还一直没有分段
    w = R.FreezeWatch(30, started=0)
    assert [w.feed(t, ("a", n)) for t, n in ((5, 1), (20, 2), (45, 2), (51, 2))] == [False, False, False, True]
    assert w.feed(52, ("b", 0)) is False            # 切到新分段 = 有进展


def test_last_run_log_takes_last_start(tmp_path):
    p = tmp_path / "ffmpeg.log"
    p.write_text("\n=== t1 start: a\nold error\n\n=== t2 start: b\nCould not set video options\n", encoding="utf-8")
    out = R.last_run_log(str(p))
    assert "Could not set video options" in out and "old error" not in out
    assert R.last_run_log(str(tmp_path / "missing.log")) == ""


def test_diagnose_common_camera_failures(tmp_path):
    cfg = cfg_for(tmp_path)
    missing = "[in#0 @ 1] Could not find video device with name [Logitech MX Brio] among source devices of type video."
    called = []
    msg = R.diagnose(missing, cfg, lambda: called.append(1) or ["HD Pro Webcam C920"])
    assert "找不到摄像头「Logitech MX Brio」" in msg and "HD Pro Webcam C920" in msg and called
    assert "一个摄像头都没认到" in R.diagnose(missing, cfg, lambda: [])
    assert "probe" in R.diagnose(missing, cfg, lambda: None)
    assert "不支持" in R.diagnose("[in#0 @ 1] Could not set video options", cfg) and cfg["video_size"] in \
        R.diagnose("Could not set video options", cfg)
    busy = "[in#0/dshow @ 1] Could not find codec parameters for stream 0 (Video: mjpeg)"
    assert "占用" in R.diagnose(busy, cfg)
    called.clear()
    assert R.diagnose("Some other ffmpeg error", cfg, lambda: called.append(1)) is None and not called
    assert R._signed(4294967291) == -5 and R._signed(1) == 1


def test_recorder_alert_carries_diagnosis(tmp_path):
    """ffmpeg 一启动就退出：告警里带中文原因和有符号退出码。"""
    cfg = cfg_for(tmp_path, restart_delay_s=0)
    script = ("import sys; sys.stderr.write('Could not set video options\\n'); sys.exit(-5 % 256)")
    rec = R.Recorder(cfg, log=lambda m: None, source=[])
    rec.encoder = "libx264"
    alerts = []
    rec.alert = lambda m: (alerts.append(m), rec._stop.set())
    real = R.build_cmd
    R.build_cmd = lambda *a, **k: [sys.executable, "-c", script]
    try:
        rec.run()
    finally:
        R.build_cmd = real
    assert alerts and "不支持现在设的画面" in alerts[0] and "ffmpeg 退出码" in alerts[0]


def test_recorder_kills_frozen_process(tmp_path):
    cfg = cfg_for(tmp_path, freeze_s=1)
    rec = R.Recorder(cfg, log=lambda m: None)
    p = subprocess.Popen([sys.executable, "-c", "import time; time.sleep(60)"])
    t = time.time()
    code, frozen = rec._wait(p, time.time())
    assert frozen and p.poll() is not None and time.time() - t < 10


# —— [打包录像] C：清理与磁盘 ——
def _touch(path):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as f:
        f.write(b"x")


class FakeRec:
    def __init__(self):
        self.blocked, self.alerts = None, []

    def alert(self, m):
        self.alerts.append(m)

    def block(self, reason):
        self.blocked = reason

    def unblock(self):
        self.blocked = None


def test_janitor_purges_by_retention(tmp_path):
    from packing_video import janitor as J
    cfg = cfg_for(tmp_path)
    st = S.Store(cfg["db_path"])
    now = datetime(2026, 12, 19, 12, 0).timestamp()
    old_seg = os.path.join(cfg["segments_dir"], "DESK1_20261204_110000.mkv")   # 15 天前
    new_seg = os.path.join(cfg["segments_dir"], "DESK1_20261206_130000.mkv")   # 13 天前
    old_clip = os.path.join(cfg["clips_dir"], "20260620", "LP1.mp4")           # 182 天前
    new_clip = os.path.join(cfg["clips_dir"], "20260625", "LP2.mp4")
    for p in (old_seg, new_seg, old_clip, new_clip):
        _touch(p)
    sid, _ = st.add_scan("LP1", now - 182 * 86400, "DESK1")
    st.upsert_clip(st.get_scan(sid), 0, 1, "closed", old_clip)
    assert J.purge_old(cfg, st, now) == (1, 1)
    assert not os.path.exists(old_seg) and os.path.exists(new_seg)
    assert not os.path.exists(old_clip) and os.path.exists(new_clip)
    assert st.clip_for_scan(sid)["status"] == "expired"


def test_janitor_disk_states(tmp_path, monkeypatch):
    from packing_video import janitor as J
    cfg = cfg_for(tmp_path, disk_min_gib=5, disk_warn_pct=15, keep_recent_s=7200)
    st = S.Store(cfg["db_path"])
    now = datetime(2026, 12, 19, 12, 0).timestamp()
    segs = [os.path.join(cfg["segments_dir"], f"DESK1_20261219_{h:02d}0000.mkv") for h in (8, 9, 10, 11)]
    cache = os.path.join(cfg["clips_dir"], "20261219", "LP1.h264.mp4")
    for p in segs + [cache]:
        _touch(p)
    free = {"gib": 50.0}
    monkeypatch.setattr(J, "disk", lambda cfg: (free["gib"] * J.GIB, free["gib"]))   # 总量 100 GiB
    rec, jan = FakeRec(), None
    jan = J.Janitor(cfg, st, rec, log=lambda m: None)
    assert jan.run_once(now) == "ok"
    free["gib"] = 10
    assert jan.run_once(now) == "warn" and len(rec.alerts) == 1
    assert jan.run_once(now) == "warn" and len(rec.alerts) == 1            # 不重复报

    real_rm = J._rm

    def rm_and_free(p):                                                    # 每删一个分段腾 3 GiB
        ok = real_rm(p)
        free["gib"] += 3 if p.endswith(".mkv") else 0
        return ok
    monkeypatch.setattr(J, "_rm", rm_and_free)
    free["gib"] = 4
    assert jan.run_once(now) == "low" and rec.blocked is None
    assert not os.path.exists(cache)                                       # 先删 H.264 缓存
    assert [os.path.exists(p) for p in segs] == [False, False, True, True]  # 4+3+3=10 ≥ 2×5 就停；最近 2 小时不删

    free["gib"] = 1
    monkeypatch.setattr(J, "_rm", lambda p: real_rm(p))                    # 删了也腾不出
    assert jan.run_once(now) == "full" and rec.blocked
    free["gib"] = 40
    assert jan.run_once(now) == "ok" and rec.blocked is None


def test_health_reports_alert_and_disk(tmp_path):
    from packing_video import janitor as J
    cfg = cfg_for(tmp_path)
    rec = R.Recorder(cfg, log=lambda m: None)
    rec.alert("录像中断：画面冻结")
    jan = J.Janitor(cfg, S.Store(cfg["db_path"]), rec, log=lambda m: None)
    jan.run_once()
    h = SV.health(cfg, rec, jan=jan)
    assert h["alert"] == "录像中断：画面冻结" and h["disk"] in ("ok", "warn", "low") and h["disk_free_gib"] > 0
    assert SV.health(cfg, rec, now=time.time() + 400, jan=jan)["alert"] is None


# —— [打包录像] D：窗口程序 ——
def test_build_cmd_preview_second_output(tmp_path):
    """预览开：同一个 ffmpeg 分两路，录像那路照旧，预览那路降帧率缩放后覆盖写一张 JPEG。"""
    cfg = cfg_for(tmp_path, desk_id="DESK3")
    cmd = R.build_cmd(cfg, "hevc_amf")
    graph = cmd[cmd.index("-filter_complex") + 1]
    assert graph.startswith("[0:v]drawtext=") and "split=2[rec][pv]" in graph and "[pv]fps=8,scale='min(1280,iw)':-2[pvo]" in graph
    assert "-nostdin" not in cmd                                     # stop() 要从 stdin 发 q
    i = cmd.index("[rec]")
    assert cmd[i:].index("-segment_time") < cmd[i:].index("[pvo]")   # 先录像输出，再预览输出
    assert cmd[-1] == cfg["preview_path"] and cmd[-1].endswith(os.path.join("preview", "DESK3.jpg"))
    assert cmd[cmd.index("-update") + 1] == "1" and cmd[cmd.index("-atomic_writing") + 1] == "1"


@needs_ff
def test_preview_and_graceful_quit_with_real_ffmpeg(tmp_path):
    """lavfi 代替摄像头：录像分段和预览图都在写；发 q 后 ffmpeg 正常退出（退出码 0），不用强杀。"""
    cfg = cfg_for(tmp_path, framerate=15, gop=15, preview_fps=5)
    cmd = R.build_cmd(cfg, "libx264", source=["-re", "-f", "lavfi", "-i", "testsrc2=size=640x360:rate=15"])
    p = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        for _ in range(50):
            if os.path.exists(cfg["preview_path"]) and R.newest_segment_sig(cfg):
                break
            time.sleep(0.2)
        assert os.path.getsize(cfg["preview_path"]) > 1000
        assert SV.health(cfg)["preview"] is True
    finally:
        R.quit_ffmpeg(p, wait_s=10)
    assert p.returncode == 0


def test_parse_camera_modes_prefers_mjpeg():
    text = """
[dshow @ 1]   pixel_format=yuyv422  min s=640x480 fps=5 max s=640x480 fps=30
[dshow @ 1]   pixel_format=yuyv422  min s=1920x1080 fps=5 max s=1920x1080 fps=5
[dshow @ 1]   vcodec=mjpeg  min s=1920x1080 fps=5 max s=1920x1080 fps=30
[dshow @ 1]   vcodec=mjpeg  min s=1920x1080 fps=5 max s=1920x1080 fps=30 (tv, bt470bg/bt709/unknown, topleft)
[dshow @ 1]   vcodec=mjpeg  min s=3840x2160 fps=5 max s=3840x2160 fps=24
"""
    assert R.parse_modes(text) == [{"size": "3840x2160", "fps": 15, "format": "mjpeg"},
                                   {"size": "1920x1080", "fps": 15, "format": "mjpeg"},
                                   {"size": "1920x1080", "fps": 30, "format": "mjpeg"}]
    raw = R.parse_modes("[dshow @ 1]   pixel_format=yuyv422  min s=640x480 fps=5 max s=640x480 fps=30\n")
    assert raw == [{"size": "640x480", "fps": 15, "format": None}, {"size": "640x480", "fps": 30, "format": None}]


def test_ui_settings_override_config_and_gop_follows_fps(tmp_path):
    assert settings.load_ui() == {}
    settings.save_ui({"camera": "HD Pro Webcam C920", "framerate": 30, "desk_id": "DESK2", "bogus": 1})
    cfg = settings.load({"video_root": str(tmp_path)})
    assert (cfg["camera"], cfg["framerate"], cfg["gop"], cfg["desk_id"]) == ("HD Pro Webcam C920", 30, 60, "DESK2")
    assert cfg["preview_path"].endswith(os.path.join("preview", "DESK2.jpg"))
    assert "bogus" not in settings.load_ui()
    with open(settings.settings_path(), "w", encoding="utf-8") as f:
        f.write("{坏了")
    assert settings.load_ui() == {}                                   # 文件坏了按没有算，不崩


class FakeRecorder:
    def __init__(self):
        self.restarted = []
        self.proc, self.restarts, self.last_error, self.last_alert, self.blocked = None, 0, None, None, None

    def restart(self, cfg=None):
        self.restarted.append(dict(cfg))


def test_api_settings_validate_save_and_restart(live, tmp_path):
    app, base = live
    app["recorder"] = FakeRecorder()
    titles, auto = [], {"on": False}
    app["on_title"] = titles.append
    app["autostart"] = (lambda: auto["on"], lambda v: auto.update(on=v))
    d = json.loads(_req(base + "/api/settings")[2])
    assert d["saved"] is False and d["autostart"] is False and d["values"]["desk_id"] == "DESK1"
    for bad in ({"desk_id": "台 1"}, {"video_size": "big"}, {"framerate": 0}, {"video_root": "video"}, {"camera": ""},
                {"frame_box": {"x": 0, "y": 0, "w": 0.01, "h": 0.5}}):
        with pytest.raises(urllib.error.HTTPError) as e:
            _req(base + "/api/settings", bad)
        assert e.value.code == 400
    r = json.loads(_req(base + "/api/settings", {"camera": "HD Pro Webcam C920", "video_size": "1920x1080", "framerate": 30,
                                                 "input_format": "mjpeg", "desk_id": "desk2", "video_root": str(tmp_path),
                                                 "frame_box": {"x": 0.1, "y": 0.2, "w": 0.5, "h": 0.6}, "autostart": True})[2])
    assert r["restarted"] is True and r["root_pending"] is False and auto["on"] is True
    time.sleep(0.3)                                                   # restart 在后台线程
    cfg = app["cfg"]
    assert (cfg["camera"], cfg["gop"], cfg["desk_id"]) == ("HD Pro Webcam C920", 60, "DESK2") and titles == ["DESK2"]
    assert app["recorder"].restarted[-1]["video_size"] == "1920x1080"
    d = json.loads(_req(base + "/api/settings")[2])
    assert d["saved"] is True and d["values"]["frame_box"] == {"x": 0.1, "y": 0.2, "w": 0.5, "h": 0.6}
    n = len(app["recorder"].restarted)
    r = json.loads(_req(base + "/api/settings", {"frame_box": None, "video_root": str(tmp_path / "other")})[2])
    assert r["restarted"] is False and r["root_pending"] is True       # 只改取景框不重开录像；换目录要重开程序
    assert len(app["recorder"].restarted) == n and app["cfg"]["video_root"] == str(tmp_path)


def test_app_page_embeds_scan_script_and_has_its_elements(live):
    """窗口整页 = app.html + 扫码回流.html 的整段脚本；脚本用到的元素 id 页面里都要有。"""
    import re
    app, base = live
    page = _req(base + "/app")[2].decode("utf-8")
    assert SV.SCAN_SCRIPT not in page and "function handleScan" in page and "pvAskClose" in page
    scan = open(app["cfg"]["scan_html"], encoding="utf-8").read()
    script = re.search(r"<script>(.*)</script>", scan, re.S).group(1)
    ids = set(re.findall(r'\$\("([A-Za-z0-9_-]+)"\)', script))
    have = set(re.findall(r'id="([A-Za-z0-9_-]+)"', page))
    assert ids and ids <= have, ids - have
    for fn in ("handleScan", "setState", "updateCount", "updateCpProg"):   # app.html 包了这几个函数
        assert f"function {fn}(" in script


def test_preview_endpoint_only_serves_fresh_image(live):
    app, base = live
    cfg = app["cfg"]
    with pytest.raises(urllib.error.HTTPError):
        _req(base + "/api/preview.jpg")                              # 还没有预览图
    with open(cfg["preview_path"], "wb") as f:
        f.write(b"\xff\xd8jpeg")
    code, h, body = _req(base + "/api/preview.jpg")
    assert code == 200 and h["Content-Type"] == "image/jpeg" and body == b"\xff\xd8jpeg"
    assert _req(base + "/api/preview.jpg?after=" + h["X-Mtime"])[0] == 204     # 手上已是这张 → 不重传
    assert _req(base + "/api/preview.jpg?after=1")[0] == 200
    old = time.time() - 30
    os.utime(cfg["preview_path"], (old, old))
    with pytest.raises(urllib.error.HTTPError):
        _req(base + "/api/preview.jpg")                              # 30 秒没更新 = 没有画面，不给旧图
    assert SV.health(cfg)["preview"] is False


def test_recent_rows_duration(tmp_path):
    cfg = cfg_for(tmp_path)
    st = S.Store(cfg["db_path"])
    st.add_scan("LP001", T0, "DESK1")
    st.add_scan("LP001", T0 + 95, "DESK1")             # 结束码 → 95 秒
    st.add_scan("LP002", T0 + 100, "DESK1")
    st.add_scan("LP003", T0 + 160, "DESK1")             # LP002 没扫结束码 → 截到下一单 60 秒
    rows = {r["tracking_no"]: r["dur_s"] for r in SV.recent_rows(st, cfg)}
    assert rows == {"LP001": 95, "LP002": 60, "LP003": None}


def test_service_start_stop_and_show_hook(tmp_path):
    cfg = cfg_for(tmp_path, port=0)
    shown = []
    svc = SV.Service(cfg, with_recorder=False, log=lambda m: None, on_show=lambda: shown.append(1))
    cfg["port"] = svc.httpd.server_address[1]
    svc.start()
    try:
        assert json.loads(_req(SV.base_url(cfg) + "/api/show", {})[2])["ok"] is True and shown == [1]
    finally:
        svc.stop()
    with pytest.raises(OSError):
        _req(SV.base_url(cfg) + "/api/health")


def test_recorder_restart_is_not_an_interruption(tmp_path):
    """换设置重开：不记中断、不告警，按新 cfg 再起。"""
    cfg = cfg_for(tmp_path, restart_delay_s=0, preview=False)
    rec = R.Recorder(cfg, log=lambda m: None)
    rec.encoder = "libx264"
    starts, alerts = [], []
    rec.alert = alerts.append
    real = R.build_cmd

    def fake(c, *a, **k):
        starts.append(c["desk_id"])
        if len(starts) >= 2:
            rec._stop.set()
        return [sys.executable, "-c", "import sys; sys.stdin.read(1)"]   # 收到 q 就退出，像 ffmpeg
    R.build_cmd = fake
    try:
        t = rec.start()
        for _ in range(50):
            if rec.proc is not None:
                break
            time.sleep(0.1)
        rec.restart(dict(cfg, desk_id="DESK9"))
        t.join(15)
    finally:
        R.build_cmd = real
        R.quit_ffmpeg(rec.proc, 2)
    assert starts == ["DESK1", "DESK9"] and alerts == [] and rec.restarts == 0


# —— [打包录像] E：手动开始 / 暂停 / 停止 ——
def test_recorder_hold_and_resume_without_alerts(tmp_path):
    """先停着不开摄像头；开始 → 起 ffmpeg；暂停 → 收尾、不重开、不告警；继续 → 再起。"""
    cfg = cfg_for(tmp_path, restart_delay_s=0, preview=False)
    rec = R.Recorder(cfg, log=lambda m: None)
    rec.encoder = "libx264"
    rec.hold_state = "stopped"
    starts, alerts = [], []
    rec.alert = alerts.append
    real = R.build_cmd
    R.build_cmd = lambda *a, **k: (starts.append(1), [sys.executable, "-c", "import sys; sys.stdin.read(1)"])[1]
    try:
        rec.start()
        time.sleep(1)
        assert starts == [] and rec.state == "stopped"
        rec.resume()
        for _ in range(50):
            if rec.proc is not None and rec.proc.poll() is None:
                break
            time.sleep(0.1)
        assert starts == [1] and rec.state == "recording"
        rec.hold("paused")
        time.sleep(1)
        assert rec.proc.poll() is not None and starts == [1] and rec.state == "paused"
        rec.resume()
        for _ in range(50):
            if len(starts) == 2:
                break
            time.sleep(0.1)
        assert len(starts) == 2 and alerts == [] and rec.restarts == 0
    finally:
        R.build_cmd = real
        rec.stop()


def test_api_record_controls_and_health_state(live):
    app, base = live
    class HoldRec(FakeRecorder):
        state = property(lambda s: s.hold_state or "recording")

        def hold(self, st):
            self.held.append(st)

        def resume(self):
            self.hold_state = None
    rec = HoldRec()
    rec.hold_state, rec.held = "stopped", []
    app["recorder"] = rec
    with pytest.raises(urllib.error.HTTPError):
        _req(base + "/api/record", {"action": "explode"})
    assert json.loads(_req(base + "/api/record", {"action": "start"})[2])["ok"] is True and rec.hold_state is None
    _req(base + "/api/record", {"action": "pause"})
    assert rec.hold_state == "paused"
    _req(base + "/api/record", {"action": "stop"})
    time.sleep(0.2)
    assert rec.hold_state == "stopped" and rec.held == ["paused", "stopped"]
    acts = [r["action"] for r in app["store"].q("SELECT action FROM access_log")]
    assert acts == ["record_start", "record_pause", "record_stop"]


def test_health_reports_manual_state(tmp_path):
    cfg = cfg_for(tmp_path)
    rec = R.Recorder(cfg, log=lambda m: None)
    rec.hold_state = "paused"
    h = SV.health(cfg, rec)
    assert h["state"] == "paused" and h["recording"] is False


def test_record_on_start_setting_and_scan_page_does_not_alarm_on_pause(live):
    app, base = live
    assert app["cfg"]["record_on_start"] is False                     # 默认：打开程序先不录
    _req(base + "/api/settings", {"record_on_start": True})
    assert json.loads(_req(base + "/api/settings")[2])["values"]["record_on_start"] is True
    scan = open(app["cfg"]["scan_html"], encoding="utf-8").read()
    assert "!held" in scan and "录像已暂停" in scan                     # 手动暂停 / 停止不报「录像中断」
    page = _req(base + "/app")[2].decode("utf-8")
    assert "没在录像" in page and 'id="openroot"' in page and 'id="recbtns"' in page
