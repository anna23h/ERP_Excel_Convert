"""从页面图像里读 Code128 一维码（只用 numpy，不加依赖）。

给整页是图片、没有文字层的运单标签用（direct_ship/label_sort.py，erp-private#9）。只认横放的码；
每个结果都过了校验位，读不出就返回空，不猜。
"""
import numpy as np

# 值 0–105 的 6 段条空宽度（每个合计 11 个模块）；103 / 104 / 105 = 起始码 A / B / C
_W = ("212222 222122 222221 121223 121322 131222 122213 122312 132212 221213 221312 231212 112232 122132 "
      "122231 113222 123122 123221 223211 221132 221231 213212 223112 312131 311222 321122 321221 312212 "
      "322112 322211 212123 212321 232121 111323 131123 131321 112313 132113 132311 211313 231113 231311 "
      "112133 112331 132131 113123 113321 133121 313121 211331 231131 213113 213311 213131 311123 311321 "
      "331121 312113 312311 332111 314111 221411 431111 111224 111422 121124 121421 141122 141221 112214 "
      "112412 122114 122411 142112 142211 241211 221114 413111 241112 134111 111242 121142 121241 114212 "
      "124112 124211 411212 421112 421211 212141 214121 412121 111143 111341 131141 114113 114311 411113 "
      "411311 113141 114131 311141 411131 211412 211214 211232").split()
PATTERNS = np.array([[int(c) for c in w] for w in _W], float)
STOP = np.array([2, 3, 3, 1, 1, 1, 2], float)
FNC1, CODE_C, CODE_B, CODE_A, SHIFT = 102, 99, 100, 101, 98


def _symbol(runs):
    """6 段宽度 → (值, 误差)；误差 = 各段偏离的模块数之和。"""
    w = np.asarray(runs, float)
    d = np.abs(PATTERNS - w * 11 / w.sum()).sum(axis=1)
    v = int(d.argmin())
    return v, float(d[v])


def _text(vals):
    """去掉起始码 / 校验码后的值 → 文字；码集 A 的控制字符不支持，返回 None。"""
    cs, out, shift = "ABC"[vals[0] - 103], [], None
    for v in vals[1:]:
        cur, shift = shift or cs, None
        if v == FNC1:
            continue
        if cur == "C":
            if v < 100:
                out.append(f"{v:02d}")
            else:
                cs = "B" if v == CODE_B else "A"
        elif v < 96:
            if cur == "A" and v >= 64:
                return None
            out.append(chr(v + 32))
        elif v == CODE_C:
            cs = "C"
        elif v == SHIFT:
            shift = "B" if cur == "A" else "A"
        elif v in (CODE_A, CODE_B) and v != (CODE_B if cur == "B" else CODE_A):
            cs = "A" if v == CODE_A else "B"
        # 其余是 FNC2 / FNC3 / FNC4，运单号用不到
    return "".join(out)


def decode_row(dark):
    """一行像素（True = 黑）→ 这行里读到的 Code128 内容列表。"""
    edges = np.flatnonzero(np.diff(dark.astype(np.int8))) + 1
    if len(edges) < 25:
        return []
    runs, first = np.diff(edges), bool(dark[edges[0]])
    out, i = [], 0 if first else 1
    while i + 6 < len(runs):
        v, err = _symbol(runs[i:i + 6])
        if v < 103 or err > 2:
            i += 2
            continue
        vals, j, width = [v], i + 6, runs[i:i + 6].sum()
        done = False
        while j + 6 <= len(runs):
            s = runs[j:j + 7]
            if len(s) == 7 and np.abs(STOP - s * 13 / s.sum()).sum() < 2 and abs(s.sum() / 13 * 11 / width - 1) < .15:
                done = True
                break
            v, err = _symbol(s[:6])
            if err > 2 or v >= 103 or abs(s[:6].sum() / width - 1) > .15:
                break
            vals.append(v)
            j += 6
        if done and len(vals) > 2 and (vals[0] + sum(k * v for k, v in enumerate(vals[1:-1], 1))) % 103 == vals[-1]:
            t = _text(vals[:-1])
            if t:
                out.append(t)
            i = j + 7
            i += (i - (0 if first else 1)) % 2
        else:
            i += 2
    return out


def decode_image(gray, step=6):
    """灰度图（二维数组，0 = 黑）→ {内容: 有几行读到}。每隔 step 行扫一条。"""
    found = {}
    for y in range(0, gray.shape[0], step):
        for t in decode_row(gray[y] < 128):
            found[t] = found.get(t, 0) + 1
    return found
