"""退货扫码点货窗口（ISSUES: [退货入库] C）。逻辑在 return_scan.ReturnScanSession，窗口骨架在 common/scan_tk.BaseScanWindow
（和入库批次扫码录入同一套：二维码自动填、同盒防重扫、触屏软键盘、居中录入画面、改 / 删 / 撤销）。

操作顺序：扫面单 LP 码 → 左边列出这一包应有的产品 → 扫产品 PZN / 二维码 → 批次 ⏎ → MHD ⏎ → 数量 ⏎ → 扫下一件；
这一包点完直接扫下一个 LP（上一包没录的产品按少收）。破损 / 拆封 / 过期的点「不可售…」记件数（不入库）。
全部点完点「出 PO + 差异清单」；PO 在 Odoo 确认、导出入库单后点「出批次导入表…」。
"""
import os
import re
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from common import scancode as C  # noqa: E402
from common.scan_tk import CARD, INK, MUTED, BaseScanWindow, _open_path  # noqa: E402

try:
    from return_intake import return_scan as RS  # noqa: E402
except ImportError:
    import return_scan as RS  # noqa: E402

LP_TAIL = re.compile(r"LP\d{8,}$", re.I)   # 面单 LP 码很长；批次格里短的 LP12 之类不当面单


class ReturnScanWindow(BaseScanWindow):
    SCAN_TITLE = "① 扫码　面单 LP 码 / PZN 条码 / 处方药二维码"
    LEFT_TITLE = "这一包应有的产品"
    REF_TITLE = "包裹"
    NO_SCOPE_MSG = "先扫面单上的 LP 码"
    CLOSE_MSG = "点货进度已自动保存。\n下次打开同一张汇总表，可以接着点。"
    FORM_HINT = (
        "先扫面单 LP 码，再扫产品。批次 ⏎ → MHD ⏎（05.28 / 05.2028 / 31.05.2028）→ 数量 ⏎（可售件数）。\n"
        "扫处方药二维码：批次和 MHD 自动填好，核对数量 ⏎。破损 / 拆封 / 过期 → 点「不可售…」记件数（不入库）。\n"
        "这一包点完直接扫下一个 LP；没录的产品按少收。")
    STATUS_TXT = {"todo": "○ 未点", "partial": "◐ 少", "done": "✓ 齐", "over": "! 多", "nolot": "– 无批次"}

    def _title(self):
        return "扫码点货 — 汇总%s（%s）" % (self.s.n, os.path.basename(self.s.summary_path))

    # ---------------------------------------------------------------- 顶栏 / 范围 = 当前包裹
    def _build_top(self, top):
        tk.Label(top, text="汇总%s" % self.s.n, bg=CARD, fg=MUTED, font=("", 10, "bold")).pack(
            side="left", padx=(14, 8), pady=10)
        self.parcel_lbl = tk.Label(top, bg=CARD, fg=INK, font=("", 15, "bold"))
        self.parcel_lbl.pack(side="left", pady=10)
        self.progress.pack(side="left", padx=20)
        ttk.Button(top, text="出批次导入表…", style="Scan.TButton", command=self._export_lot).pack(
            side="right", padx=(6, 14), pady=8)
        ttk.Button(top, text="出 PO + 差异清单", style="Scan.Primary.TButton", command=self._export_po).pack(
            side="right", pady=8)
        ttk.Button(top, text="误扫这包，撤回", style="Scan.TButton", takefocus=0, command=self._unscan).pack(
            side="right", padx=(0, 10), pady=8)

    def _init_scope(self):
        self._refresh_parcel()
        if self.s.parcel:
            self._msg("info", "接着点 %s" % self.s.parcel, "这一包点完直接扫下一个 LP")
        else:
            self._msg("info", "先扫面单上的 LP 码")

    def _scope(self):
        return self.s.parcel_items() if self.s.parcel else None

    def _in_scope(self, m):
        return self.s.products[m]["lp"] == self.s.parcel

    def _progress_text(self):
        sc, tot, done, n = self.s.progress()
        txt = "包裹 %d / %d 已扫" % (sc, tot)
        if self.s.parcel:
            txt = "这一包 %d / %d 个产品已点    " % (done, n) + txt
        return txt

    def _refresh_parcel(self):
        lp = self.s.parcel
        self.parcel_lbl.configure(text="%s · %s" % (lp, self.s.parcels[lp]["scp"]) if lp else "（还没扫面单）")
        self._refresh_tree()
        self._refresh_progress()

    def _info_text(self, m):
        r = self.s.record(m)
        txt = super()._info_text(m)
        if r["bad"]:
            txt += "   不可售 %s" % C.fmt_qty(r["bad"])
        if r["nolot"]:
            txt += "   包装无批次 %s 件" % C.fmt_qty(r["nolot_qty"])
        if r["note"]:
            txt += "\n备注：%s" % r["note"]
        return txt

    # ---------------------------------------------------------------- 扫码：先认面单 LP
    def _pre_code(self, text):
        lp = RS.is_lp(text)
        if not lp:
            return False
        note = ""
        if self.lot_var.get().strip() and self.edit_idx is None and self.cur:
            note = "上一件（%s）的批次 %s 没按确认，已丢弃" % (self.s.products[self.cur]["name"], self.lot_var.get().strip())
        prev = self.s.parcel
        miss = [m for m in self.s.parcel_items(prev) if self.s.status(m) == "todo" and not self.s.products[m]["extra"]] if prev and prev != lp else []
        st, why = self.s.open_parcel(lp)
        if st == "none":
            self._msg("err", "这个面单不在这一批 → 放一边", "；".join(x for x in (why, "问一下是不是别的汇总的包裹") if x))
            self._focus_scan()
            return True
        self.cur, self.edit_idx = None, None
        self._clear_form()
        self._refresh_parcel()
        self._show_product()
        n = len(self.s.parcel_items())
        extra = ["上一包 %s：%d 个产品没点，按少收（实收 0）" % (prev, len(miss))] if miss else []
        if st == "again":
            self._msg("warn", "这一包扫过了，接着点（%d 个产品）" % n, "；".join(extra + [note]))
        else:
            self._msg("warn" if (miss or note) else "ok", "%s：%d 个产品 → 扫产品" % (lp, n),
                      "；".join(x for x in extra + [note] if x))
            if not (miss or note):
                self._beep(True)
        self._focus_scan()
        return True

    def _intercept(self, var, whole):
        """输入格里扫进了面单 LP：还原该格原内容，按换包处理（批次格会把 LP 当成合法批次，必须先拦）。"""
        m = LP_TAIL.search((var.get() or "").strip())
        if m and (not whole or m.start() == 0):
            var.set(var.get().strip()[:m.start()])
            self._handle_code(m.group(0))
            return True
        return super()._intercept(var, whole)

    def _route(self, val, dm):
        st, ms = self.s.find(val)
        if st == "no_parcel":
            self._msg("err", "先扫面单上的 LP 码", "再扫这个包裹里的产品")
            self._focus_scan()
            return False
        if st in ("none", "other"):
            return self._extra(val, dm, ms)
        if len(ms) > 1:
            self._choose(ms, "PZN %s 在这包里有 %d 个产品，选是哪一个：" % (val, len(ms)), dm)
        else:
            self._open(ms[0], scanned=True, dm=dm)
        return True

    def _extra(self, pzn, dm, others):
        """包里没有这个 PZN：问是不是多出的产品，是就认 SKU（本批别的包有它 / 本地唯一）→ 建成这包的多出产品。"""
        where = ""
        if others:
            where = "本批 %s 有这个产品" % " / ".join(sorted({self.s.products[m]["lp"] for m in others}))
        self._msg("warn", "PZN %s 不在这一包的应收里" % pzn, where)
        if not messagebox.askyesno(
                "多出的产品？", "PZN %s 不在 %s 的应收里。%s\n\n是 = 记为这一包多出的产品\n否 = 不记（放一边）"
                % (pzn, self.s.parcel, ("\n" + where + "（是不是放错了包？）") if where else ""), parent=self):
            self._msg("info", "没记，放一边", "PZN %s" % pzn)
            self._focus_scan()
            return False
        cands = sorted({self.s.products[m]["sku"] for m in others}) or self.s.sku_candidates(pzn)
        sku = cands[0] if len(cands) == 1 else None
        while not sku:
            ask = ("PZN %s 对应多个 SKU：%s\n请填是哪一个（Odoo 内部参考）：" % (pzn, "、".join(cands)) if cands else
                   "本地认不出 PZN %s 的 SKU。\n请填 Odoo 内部参考（SKU）：" % pzn)
            sku = simpledialog.askstring("填 SKU", ask, parent=self)
            if sku is None:
                self._msg("info", "没记，放一边", "PZN %s" % pzn)
                self._focus_scan()
                return False
            sku = sku.strip()
        m = self.s.add_extra(pzn, sku)
        self._refresh_tree()
        self._open(m, scanned=True, dm=dm)
        return True

    # ---------------------------------------------------------------- 退货特有的按钮
    def _extra_buttons(self, btns):
        ttk.Button(btns, text="不可售…", style="Scan.TButton", command=self._set_bad).pack(side="left", padx=(6, 0))
        ttk.Button(btns, text="备注…", style="Scan.TButton", command=self._set_note).pack(side="left", padx=6)

    def _set_bad(self):
        if self.cur is None:
            return self._msg("err", "先扫一件货")
        r = self.s.record(self.cur)
        q = simpledialog.askstring("不可售", "%s\n破损 / 拆封 / 过期、不能再卖的件数（不入库，进差异清单）：\n"
                                   "（填这个产品的不可售总数，0 = 没有）" % self.s.products[self.cur]["name"],
                                   initialvalue=C.fmt_qty(r["bad"]) if r["bad"] else "1", parent=self)
        if q is not None:
            text, err = self.s.set_bad(self.cur, q)
            self._err(err) if err else self._msg("ok", text)
            self._after_change()
        self._focus_scan()

    def _set_note(self):
        if self.cur is None:
            return self._msg("err", "先扫一件货")
        t = simpledialog.askstring("备注", "这个产品的备注（会抄到差异清单）：",
                                   initialvalue=self.s.record(self.cur)["note"], parent=self)
        if t is not None:
            self._msg("ok", self.s.set_note(self.cur, t))
            self._after_change()
        self._focus_scan()

    def _toggle_nolot(self):
        if self.cur is None:
            return self._msg("err", "先扫一件货")
        flag = self.s.status(self.cur) != "nolot"
        q = None
        if flag:
            if self.s.record(self.cur)["lots"] and not messagebox.askyesno(
                    "包装无批次", "已录的批次会清掉，确定这个产品包装上没有批次？", parent=self):
                return
            rem = self.s.remaining(self.cur)
            q = simpledialog.askstring("包装无批次", "包装上没有批次的可售件数：", parent=self,
                                       initialvalue=C.fmt_qty(rem) if rem else "1")
            if q is None:
                return self._focus_scan()
            q, err = self.s.check_qty(q)
            if err:
                self._err(err)
                return self._focus_scan()
        self._clear_form()
        self._msg("ok", self.s.set_nolot(self.cur, flag, q))
        self._after_change()
        self._focus_scan()

    def _after_change(self):
        super()._after_change()
        self._refresh_tree()

    def _unscan(self):
        lp = self.s.parcel
        if not lp:
            return self._msg("err", "现在没有打开的包裹")
        if not messagebox.askyesno("撤回", "把 %s 当作没扫过？\n（出 PO 时会算整包未到）" % lp, parent=self):
            return self._focus_scan()
        err = self.s.unscan(lp)
        if err:
            self._err(err)
        else:
            self.cur = None
            self._refresh_parcel()
            self._show_product()
            self._msg("ok", "已撤回 %s" % lp, "扫下一个面单")
        self._focus_scan()

    # ---------------------------------------------------------------- 出表
    def _report(self, title, files, lines, warn=False):
        if self.on_export:
            self.on_export(["【扫码点货】" + title] + lines + ["已生成: " + f for f in files])
        text = "\n".join(lines[:12]) + "\n\n" + "\n".join("已生成: " + os.path.basename(f) for f in files)
        (messagebox.showwarning if warn else messagebox.showinfo)(title, text, parent=self)
        if files:
            _open_path(os.path.dirname(files[0]))

    def _export_po(self):
        miss = self.s.unscanned()
        if miss:
            more = "\n…" if len(miss) > 15 else ""
            if not messagebox.askyesno(
                    "有包裹没扫", "下面 %d 个包裹没扫过，出 PO 时算整包未到（进差异清单）：\n\n%s%s\n\n确定这些包裹没到？"
                    % (len(miss), "\n".join(miss[:15]), more), parent=self):
                return self._focus_scan()
        try:
            files, lines = self.s.export_po(self.outdir)
        except Exception as e:   # noqa: BLE001  护栏停下 / 文件被 Excel 占用：照实告诉操作员
            messagebox.showerror("没出表", str(e), parent=self)
            return self._focus_scan()
        self._report("出 PO + 差异清单", files, lines + [
            "下一步：在 Odoo 导入 PO 导入表、确认 PO，导出它的入库单，再回这里点「出批次导入表…」。"])
        self._focus_scan()

    def _export_lot(self):
        path = filedialog.askopenfilename(parent=self, title="选这批退货 PO 的入库单导出（入库批次同一导出模板）",
                                          filetypes=[("Excel", "*.xlsx")])
        if not path:
            return self._focus_scan()
        try:
            files, lines = self.s.export_lot(path, self.outdir)
        except Exception as e:   # noqa: BLE001
            messagebox.showerror("没出表", str(e), parent=self)
            return self._focus_scan()
        warn = any(ln.strip().startswith("ERROR") for ln in lines[2:])
        self._report("出批次导入表", files, lines, warn=warn)
        self._focus_scan()


def open_scan(master, summary_path, outdir, state_dir=None, on_export=None, kits_path=None):
    """打开扫码点货窗口：读汇总表的应收清单，有未完成进度就问继续还是重新开始。→ 窗口或 None。"""
    try:
        sess = RS.ReturnScanSession(summary_path, state_dir, kits_path)
    except Exception as e:   # noqa: BLE001
        messagebox.showerror("文件不对", "这份文件不能用来扫码点货：\n%s\n\n请选第 ① 步出的 汇总N.xlsx。" % e, parent=master)
        return None
    if sess.cleaned and on_export:
        on_export(["【扫码点货】已自动删除 %d 个超过 %d 天的旧进度文件" % (len(sess.cleaned), sess.KEEP_DAYS)])
    info = sess.saved_state()
    if info:
        ans = messagebox.askyesnocancel(
            "发现未完成的点货",
            "汇总%s 有上次没点完的进度：\n扫过 %d 个包裹，录了 %d 个产品，最后保存于 %s。\n\n"
            "是 = 接着上次点\n否 = 重新开始（上次的进度会备份，不会删）\n取消 = 先不打开"
            % (sess.n, len(info.get("scanned") or []), info["n_products"], info["saved_at"]), parent=master)
        if ans is None:
            return None
        sess.resume() if ans else sess.restart()
    return ReturnScanWindow(master, sess, outdir, on_export=on_export)


def standalone(path=None):
    """独立运行：`python3 -m return_intake.return_scan [汇总N.xlsx]`，产出写 output/YYYYMMDD/。"""
    root = tk.Tk()
    root.withdraw()
    path = path or filedialog.askopenfilename(title="选第 ① 步出的 汇总N.xlsx", filetypes=[("Excel", "*.xlsx")])
    if not path:
        root.destroy()
        return
    w = open_scan(root, path, RS.R.out_dir())
    if w is None:
        root.destroy()
        return
    w.bind("<Destroy>", lambda e: root.destroy() if e.widget is w else None)
    root.mainloop()
