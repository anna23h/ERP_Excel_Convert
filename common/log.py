"""终端进度输出（流水线共用）。

`say` 原先各写一份；被借用的那份长在 `odoo_api/stock_report.py`，借用方要静音只能
猴子补丁对方模块的 `say`（safety_dynamic 曾这样做）。抽到这里后用 `quiet()` 统一静音
（ISSUES [整理] B 一期）。
"""
import contextlib

_QUIET = [0]


def say(msg=""):
    if not _QUIET[0]:
        print(msg, flush=True)


@contextlib.contextmanager
def quiet():
    """块内所有 `common.log.say` 不打印（可嵌套）。VOTool 里调用 Odoo 拉数时用，免得进度刷屏。"""
    _QUIET[0] += 1
    try:
        yield
    finally:
        _QUIET[0] -= 1
