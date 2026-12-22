"""Odoo 日期换算。零依赖，箱单和直邮代发都用（2026-12-22 从 packing_list/odoo_source.py 搬来）。"""
import datetime as dt


def berlin_date(utc_str):
    """Odoo 的 'YYYY-MM-DD HH:MM:SS'（UTC）→ 柏林本地日期；空 → None。

    直接截前 10 位的话，月底的效期会早一天。"""
    if not utc_str:
        return None
    t = dt.datetime.strptime(utc_str, "%Y-%m-%d %H:%M:%S").replace(tzinfo=dt.timezone.utc)
    try:
        from zoneinfo import ZoneInfo
        return t.astimezone(ZoneInfo("Europe/Berlin")).date()
    except Exception:   # Windows 没装 tzdata 时：夏令时 = 3 月最后一个周日 ~ 10 月最后一个周日
        def last_sunday(month):
            d = dt.date(t.year, month, 31)
            return d - dt.timedelta(days=(d.weekday() + 1) % 7)
        summer = last_sunday(3) <= t.date() < last_sunday(10)
        return (t + dt.timedelta(hours=2 if summer else 1)).date()
