"""扫码录入窗口（ISSUES: [入库批次] R11）。逻辑全在 lot_scan.ScanSession，这里只管界面。

窗口骨架（扫码 / 录入 / 软键盘 / 录入画面 / 改删撤销）在 common/scan_tk.BaseScanWindow（[退货入库] C 搬出，退货扫码点货共用）；
这里只剩「按供应商」的部分、出表、扫码测试窗口。

操作顺序：选供应商 → 扫 PZN 条码 → 批次 ⏎ → MHD ⏎ → 数量 ⏎（默认填「还差」）→ 回到扫码格扫下一件。
已录过的批次再录 = 数量累加；新批次 = 新增一行。每一步都已自动存盘。
光标在任何格里扫到 `-` + PZN 都当扫码处理，不会把 PZN 写进数量。
二期（R15）：扫处方药盒上的二维码（DataMatrix）→ 定位产品、自动填批次 / MHD，停在数量格。
仓库的 Zebra DS2208 扫二维码不带回车，所以二维码靠停顿 0.3 秒结束；同一盒（PZN + 序列号）扫第二次拦下。
"""
import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.append(_ROOT)

try:
    from lot_entry import lot_scan as S
except ImportError:
    import lot_scan as S
from common.scan_tk import (  # noqa: E402,F401  原名转发（旧代码 / 模拟脚本按 lot_scan_gui.X 取）
    BG, BLUE, CARD, INK, KB_FULL, KB_NUM, LINE, MSG_BG, MUTED, PREF_FILE, STATUS_BG, STATUS_TXT, ZEBRA,
    BaseScanWindow, _card, _dpi_k, _load_pref, _mhd_txt, _open_path, _save_pref, _styles, winsound)


class ScanWindow(BaseScanWindow):
    """入库批次扫码录入：先选供应商，只在这家的入库单里匹配。"""

    def _title(self):
        return "扫码录入批次 / 效期 — " + os.path.basename(self.s.export_path)

    def _build_top(self, top):
        tk.Label(top, text="供应商", bg=CARD, fg=MUTED, font=("", 10, "bold")).pack(side="left", padx=(14, 6), pady=10)
        self.vendor_cb = ttk.Combobox(top, state="readonly", width=40, font=("", 12), style="Scan.TCombobox", values=[
            "%s（%d 张单 / %d 个产品）" % (v["label"], len(v["pids"]), len(v["moves"])) for v in self.s.vendors])
        self.vendor_cb.pack(side="left", pady=10)
        self.vendor_cb.bind("<<ComboboxSelected>>", lambda e: self._vendor_changed())
        self.progress.pack(side="left", padx=20)
        ttk.Button(top, text="生成导入表", style="Scan.Primary.TButton", command=self._export).pack(
            side="right", padx=14, pady=8)

    def _init_scope(self):
        if self.s.vendor is not None:
            self.vendor_cb.current(self.s.vendor)
            self._vendor_changed(save=False)
        else:
            self._msg("info", "先在左上角选供应商")

    def _scope(self):
        return None if self.s.vendor is None else self.s.vendors[self.s.vendor]["moves"]

    def _in_scope(self, m):
        return self.s.products[m]["vendor"] == self.s.vendor

    def _progress_text(self):
        done, total = self.s.progress()
        txt = "全部：%d / %d 个产品已录" % (done, total)
        if self.s.vendor is not None:
            vd, vt = self.s.progress(self.s.vendor)
            txt = "本供应商：%d / %d    " % (vd, vt) + txt
        return txt

    def _route(self, val, dm):
        st, ms = self.s.find(val)
        if st == "no_vendor":
            self._msg("err", "先在左上角选供应商")
            self.vendor_cb.focus_set()
            return False
        if st == "none":
            self._msg("err", "PZN %s 不在这份入库单里" % val, "放一边，问是不是别的单的货")
            self._focus_scan()
            return False
        if st == "other":
            where = "；".join("%s 的 %s（%s）" % (self.s.vendors[self.s.products[m]["vendor"]]["label"],
                                                 self.s.products[m]["ref"], self.s.products[m]["name"]) for m in ms)
            self._msg("err", "不是当前供应商的货 → 先在左上角切换供应商", "PZN %s 是 %s" % (val, where))
            self._focus_scan()
            return False
        if len(ms) > 1:
            self._choose(ms, "PZN %s 在这家有 %d 个产品，选是哪一个：" % (val, len(ms)), dm)
        else:
            self._open(ms[0], scanned=True, dm=dm)
        return True

    # ---------------------------------------------------------------- 供应商
    def _vendor_changed(self, save=True):
        idx = self.vendor_cb.current()
        if idx < 0:
            return
        if save:
            self.s.set_vendor(idx)
        else:
            self.s.vendor = idx
        self.cur, self.edit_idx = None, None
        self._clear_form()
        self._refresh_tree()
        self._show_product()
        self._refresh_progress()
        dup = self.s.duplicate_pzns(idx)
        if dup:
            self._msg("warn", "这家有 %d 个 PZN 对应多个产品" % len(dup),
                      "扫到时会让你选是哪一个：%s" % ", ".join(sorted(dup)))
        else:
            self._msg("info", "可以开始扫码", "供应商：%s" % self.s.vendors[idx]["label"])
        self._focus_scan()

    def _export(self):
        try:
            n, files, summary = self.s.export(self.outdir)
        except Exception as e:   # noqa: BLE001  写文件失败（Excel 占用等）照实告诉操作员
            messagebox.showerror("生成失败", str(e), parent=self)
            return
        errors = sum(1 for ln in summary.splitlines() if ln.lstrip().startswith("ERROR"))
        lines = ["【扫码录入】生成导入表"] + summary.splitlines() + ["已生成: " + f for f in files]
        if self.on_export:
            self.on_export(lines)
        text = "写进导入表的产品：%d 个\n\n" % n + "\n".join("已生成: " + os.path.basename(f) for f in files)
        if errors:
            messagebox.showwarning("有产品没进导入表", text + "\n\n%d 处错误：请打开 Lot_Check 核对清单看红色行，"
                                   "在这里改好后再生成一次。" % errors, parent=self)
        else:
            messagebox.showinfo("已生成", text + "\n\n导入 Odoo 前先看一眼 Lot_Check 核对清单。", parent=self)
        _open_path(os.path.dirname(files[0]))
        self._focus_scan()


class ScanTestWindow(tk.Toplevel):
    """扫码测试（ISSUES R13）：逐键记下扫码枪发来的字符（含 GS 等看不见的），原样显示并用中文判断这把枪行不行。

    不读写任何文件。回车或停顿 0.3 秒算一次扫码结束（停顿结束 = 扫码枪没带回车）。
    """
    PAUSE_MS = 300

    def __init__(self, master):
        super().__init__(master)
        self.title("扫码测试 — 看扫码枪能不能读二维码")
        self.geometry("900x640")
        self.buf, self.keys, self.n, self.timer = [], [], 0, None
        self.copy_lines = []
        ttk.Label(self, font=("", 12), justify="left", padding=10, wraplength=860, text=(
            "直接扫码就行（不用点任何地方）。建议依次扫：\n"
            "① 一盒处方药上的方形二维码（旁边印着 PC / SN / Ch.-B. / Verw. bis）；② 同一盒上的一维 PZN 条码。\n"
            "每扫一次，下面会写出扫码枪发来的原样内容和判断。扫完点「复制全部结果」，粘到聊天里发回来。")).pack(anchor="w")
        self.out = tk.Text(self, font=("Consolas" if sys.platform.startswith("win") else "Menlo", 12),
                           wrap="word", height=20)
        self.out.pack(fill="both", expand=True, padx=10)
        self.out.tag_configure("ok", foreground="#15803d")
        self.out.tag_configure("bad", foreground="#b91c1c")
        self.out.tag_configure("head", font=("", 12, "bold"))
        self.out.configure(state="disabled")
        b = ttk.Frame(self, padding=10); b.pack(fill="x")
        # 按钮不抢焦点：扫码内容里的空格会「按下」有焦点的按钮
        ttk.Button(b, text="复制全部结果", command=self._copy, takefocus=0).pack(side="left")
        ttk.Button(b, text="清空", command=self._clear, takefocus=0).pack(side="left", padx=6)
        ttk.Label(b, text="只看不存：这个窗口不改任何文件。", foreground="#6b7280").pack(side="right")
        self.bind("<KeyPress>", self._key)
        self.after(150, self.focus_force)

    # 记键：Tk 把 Ctrl+] 送来的 GS 放在 event.char 里（'\x1d'）；只按修饰键时 char 为空，跳过
    def _key(self, e):
        if e.keysym in ("Return", "KP_Enter"):
            return self._finish(True)
        ch = e.char
        if not ch and e.keysym == "bracketright" and e.state & 0x4:
            ch = S.GS
        if not ch:
            if e.keysym not in ("Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R",
                                "Caps_Lock", "Num_Lock"):
                self.keys.append(e.keysym)   # 没字符的按键记个名字，复制时一并带上便于排查
            return "break"
        self.buf.append(ch)
        if ord(ch) < 32:
            self.keys.append("%s(0x%02X)" % (e.keysym, ord(ch)))
        if self.timer:
            self.after_cancel(self.timer)
        self.timer = self.after(self.PAUSE_MS, lambda: self._finish(False))
        return "break"

    def _finish(self, by_enter):
        if self.timer:
            self.after_cancel(self.timer)
            self.timer = None
        raw, keys = "".join(self.buf), self.keys
        self.buf, self.keys = [], []
        if not raw:
            return "break"
        self.n += 1
        lines = analyze_scan(raw, by_enter, keys)
        self._write([("第 %d 次扫码" % self.n, "head")] + [(t, k) for t, k, _ in lines])
        self.copy_lines += ["第 %d 次扫码" % self.n] + [c for _, _, c in lines] + [""]
        return "break"

    def _write(self, parts):
        self.out.configure(state="normal")
        for text, tag in parts:
            self.out.insert("end", text + "\n", tag or ())
        self.out.insert("end", "\n")
        self.out.see("end")
        self.out.configure(state="disabled")

    def _copy(self):
        if not self.copy_lines:
            messagebox.showinfo("复制", "还没有扫过。", parent=self)
            return
        self.clipboard_clear()
        self.clipboard_append("扫码测试结果\n" + "\n".join(self.copy_lines))
        messagebox.showinfo("复制", "已复制 %d 次扫码的结果（序列号只留后 4 位），可以直接粘贴发出去。" % self.n, parent=self)
        self.focus_force()

    def _clear(self):
        self.out.configure(state="normal")
        self.out.delete("1.0", "end")
        self.out.configure(state="disabled")
        self.n, self.copy_lines = 0, []
        self.focus_force()


def _mask(serial):
    return ("*" * max(len(serial) - 4, 0) + serial[-4:]) if serial else serial


def analyze_scan(raw, by_enter, keys=()):
    """一次扫码 → [(显示行, 颜色 tag, 复制行)]。复制行里序列号只留后 4 位。"""
    out = []
    add = lambda t, tag=None, copy=None: out.append((t, tag, t if copy is None else copy))
    add("原样：" + S.visible(raw) + ("  ⏎" if by_enter else ""))
    kind, val, why = S.parse_code(raw)
    dm = S.parse_datamatrix(raw) if kind == "datamatrix" else None
    if dm:
        mhd = dm["mhd"].strftime("%d.%m.%Y") if dm["mhd"] else "—"
        add("二维码（DataMatrix，%s 格式）" % dm["format"])
        add("  PZN：%s   批次：%s   效期：%s" % (dm["pzn"] or "—", dm["lot"] or "—", mhd))
        add("  序列号：%s" % (dm["serial"] or "—"), copy="  序列号：%s" % (_mask(dm["serial"]) or "—"))
        add("  分隔符（GS）：%s" % ("有" if dm["has_gs"] else "没有"))
        for p in dm["problems"]:
            add("  ⚠ " + p, "bad")
        for w in dm.get("warnings") or []:
            add("  ⚠ " + w, "bad")
        if dm.get("candidates"):
            add("→ 扫码录入里：这个产品已录过其中一个批次就自动用它，否则弹窗让人对照包装选。", "bad")
        elif not dm["problems"]:
            add("✓ 能读二维码，字段都拆出来了。请和包装上印的 PC / Ch.-B. / Verw. bis 对一下是否一致。", "ok")
        elif not dm["has_gs"]:
            add("→ 要在扫码枪设置里打开「发送 GS / FNC1」（或把它映射成 Ctrl+] / 一个看得见的字符），再测一次。", "bad")
        # 序列号可能出现在原样行里：复制时把原样行里的序列号也遮掉
        if dm["serial"] and len(dm["serial"]) > 4:
            out[0] = (out[0][0], out[0][1], out[0][2].replace(dm["serial"], _mask(dm["serial"])))
    elif kind == "pzn":
        add("一维 PZN 条码：PZN %s，校验位正确" % val, "ok")
        if why:
            add("⚠ " + why, "bad")
    elif kind == "datamatrix":
        add("⚠ 像二维码，但拆不开：" + S.visible(val), "bad")
    else:
        add("⚠ " + why, "bad")
        if kind == "unknown":
            add("  如果扫的是二维码却出来这样，可能是键盘布局不一致或二维码识读没打开。", "bad")
    if not by_enter:
        add("⚠ 扫完没有回车：扫码录入每扫一件都要手按回车。建议在扫码枪设置里打开 Enter 后缀。", "bad")
    if keys:
        add("  （按键记录：%s）" % " ".join(keys[:40]))
    return out


def test_standalone():
    """扫码测试独立运行（R16：VOTool 里不再放按钮）：`python lot_entry/lot_scan.py --test`，换扫码枪时用。"""
    root = tk.Tk()
    root.withdraw()
    w = ScanTestWindow(root)
    w.bind("<Destroy>", lambda e: root.destroy() if e.widget is w else None)
    root.mainloop()


def open_scan(master, export_path, outdir, state_dir=None, on_export=None):
    """打开扫码窗口：载入导出，有未完成进度就问继续还是重新开始。→ ScanWindow 或 None（取消 / 出错）。"""
    try:
        sess = S.ScanSession(export_path, state_dir)
    except Exception as e:   # noqa: BLE001  缺列（InputError）、不是 xlsx、文件被占用……都照实告诉操作员
        messagebox.showerror("文件不对", "这份文件不能用来扫码录入：\n%s\n\n请选 Odoo 入库单导出（录入表用的同一个导出模板）。" % e,
                             parent=master)
        return None
    if sess.cleaned and on_export:   # 只记日志，不弹窗（R12）
        on_export(["【扫码录入】已自动删除 %d 个超过 %d 天的旧进度文件" % (len(sess.cleaned), S.KEEP_DAYS)])
    info = sess.saved_state()
    if info:
        ans = messagebox.askyesnocancel(
            "发现未完成的录入",
            "这份入库单导出有上次没录完的进度：\n%d 个产品 / %d 个批次，最后保存于 %s。\n\n"
            "是 = 接着上次录\n否 = 重新开始（上次的进度会备份，不会删）\n取消 = 先不打开"
            % (info["n_products"], info["n_lots"], info["saved_at"]), parent=master)
        if ans is None:
            return None
        sess.resume() if ans else sess.restart()
    return ScanWindow(master, sess, outdir, on_export=on_export)


def standalone(path=None):
    """独立运行（`python3 lot_entry/lot_scan.py [导出.xlsx]`）：产出写 output/YYYYMMDD/。"""
    root = tk.Tk()
    root.withdraw()
    path = path or filedialog.askopenfilename(title="选 Odoo 入库单导出", filetypes=[("Excel", "*.xlsx")])
    if not path:
        root.destroy()
        return
    w = open_scan(root, path, S.L.out_dir())
    if w is None:
        root.destroy()
        return
    w.bind("<Destroy>", lambda e: root.destroy() if e.widget is w else None)
    root.mainloop()
