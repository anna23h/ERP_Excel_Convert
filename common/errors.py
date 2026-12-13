"""流水线共用的异常。"""


class StopError(Exception):
    """要停下来交给用户裁决的情况：不出表，退出码 2。

    原先 so_import / direct_ship / return_intake 各定义一个同名类，po_import 等再从
    so_import 借（ISSUES [整理] B 一期收成一份）。各模块仍以 `模块.StopError` 可访问。
    """
