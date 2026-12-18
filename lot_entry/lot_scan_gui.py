"""扫码录入窗口（ISSUES: [入库批次] R11）。逻辑全在 lot_scan.ScanSession，这里只管界面。

操作顺序：选供应商 → 扫 PZN 条码 → 批次 ⏎ → MHD ⏎ → 数量 ⏎（默认填「还差」）→ 回到扫码格扫下一件。
已录过的批次再录 = 数量累加；新批次 = 新增一行。每一步都已自动存盘。
光标在任何格里扫到 `-` + PZN 都当扫码处理，不会把 PZN 写进数量。
"""
import os
import sys
import tkinter as tk
from datetime import date
from tkinter import filedialog, messagebox, ttk

try:
    from lot_entry import lot_scan as S
except ImportError:
    import lot_scan as S

STATUS_TXT = {"todo": "未录", "partial": "部分", "done": "齐", "over": "超", "nolot": "无批次"}
STATUS_BG = {"todo": "#ffffff", "partial": "#FFEB9C", "done": "#C6EFCE", "over": "#FFD8A8", "nolot": "#E7E6E6"}
MSG_BG = {"ok": "#C6EFCE", "warn": "#FFEB9C", "err": "#FFC7CE", "info": "#E5E7EB"}

try:
    import winsound
except ImportError:          # Mac / Linux：只在出错时响一下系统铃
    winsound = None


def _mhd_txt(iso):
    return date.fromisoformat(iso).strftime("%d.%m.%Y") if iso else ""


class ScanWindow(tk.Toplevel):
    def __init__(self, master, sess, outdir, on_export=None):
        super().__init__(master)
        self.s, self.outdir, self.on_export = sess, outdir, on_export
        self.cur, self.edit_idx = None, None
        self._layout_warned = False   # 键盘布局不一致只提示一次（R14）
        self.title("扫码录入批次 / 效期 — " + os.path.basename(sess.export_path))
        self.geometry("1280x760")
        self.minsize(1000, 620)
        self.protocol("WM_DELETE_WINDOW", self._close)
        self._build()
        self.bind("<Control-z>", lambda e: self._undo())
        self.bind("<Control-Z>", lambda e: self._undo())
        self.bind("<Escape>", lambda e: self._cancel_edit())
        if sess.vendor is not None:
            self.vendor_cb.current(sess.vendor)
            self._vendor_changed(save=False)
        else:
            self._msg("info", "先在左上角选供应商，再开始扫码。")
        self._refresh_progress()
        self.after(200, self._focus_scan)

    # ---------------------------------------------------------------- 布局
    def _build(self):
        big, mid, small = ("", 18), ("", 13), ("", 11)
        top = ttk.Frame(self, padding=(10, 8)); top.pack(fill="x")
        ttk.Label(top, text="供应商:", font=mid).pack(side="left")
        self.vendor_cb = ttk.Combobox(top, state="readonly", width=34, font=mid, values=[
            "%s（%d 张单 / %d 个产品）" % (v["label"], len(v["pids"]), len(v["moves"])) for v in self.s.vendors])
        self.vendor_cb.pack(side="left", padx=6)
        self.vendor_cb.bind("<<ComboboxSelected>>", lambda e: self._vendor_changed())
        self.progress = ttk.Label(top, font=mid); self.progress.pack(side="left", padx=16)
        ttk.Button(top, text="生成导入表", command=self._export).pack(side="right")
        ttk.Button(top, text="扫码测试", command=lambda: ScanTestWindow(self)).pack(side="right", padx=6)
        ttk.Label(top, text="每一步都已自动保存", foreground="#6b7280").pack(side="right", padx=10)

        body = ttk.PanedWindow(self, orient="horizontal"); body.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        # 左：当前供应商的产品总表
        left = ttk.Frame(body); body.add(left, weight=3)
        sf = ttk.Frame(left); sf.pack(fill="x", pady=(0, 4))
        ttk.Label(sf, text="手工找（条码坏了时）:").pack(side="left")
        self.search_var = tk.StringVar()
        se = ttk.Entry(sf, textvariable=self.search_var, width=24); se.pack(side="left", padx=4)
        se.bind("<Return>", lambda e: self._search())
        ttk.Button(sf, text="找", command=self._search).pack(side="left")
        cols = ("st", "pzn", "name", "soll", "ist", "ref")
        self.tree = ttk.Treeview(left, columns=cols, show="headings", selectmode="browse")
        for c, t, w, a in (("st", "状态", 60, "center"), ("pzn", "PZN", 90, "w"), ("name", "品名", 300, "w"),
                           ("soll", "应收", 55, "e"), ("ist", "已录", 55, "e"), ("ref", "入库单", 110, "w")):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a, stretch=(c == "name"))
        for st, bg in STATUS_BG.items():
            self.tree.tag_configure(st, background=bg)
        ysb = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side="left", fill="both", expand=True); ysb.pack(side="left", fill="y")
        self.tree.bind("<Double-1>", lambda e: self._tree_open())
        self.tree.bind("<Return>", lambda e: self._tree_open())

        # 右：扫码 + 当前产品
        right = ttk.Frame(body, padding=(10, 0)); body.add(right, weight=4)
        ttk.Label(right, text="扫码（PZN 条码）:", font=mid).pack(anchor="w")
        self.scan_var = tk.StringVar()
        self.scan_e = tk.Entry(right, textvariable=self.scan_var, font=big, bg="#EFF6FF")
        self.scan_e.pack(fill="x", pady=(2, 6))
        self.scan_e.bind("<Return>", lambda e: self._on_scan())
        self.msg = tk.Label(right, font=mid, anchor="w", justify="left", wraplength=640, padx=8, pady=6)
        self.msg.pack(fill="x", pady=(0, 8))

        self.p_name = tk.Label(right, font=("", 15, "bold"), anchor="w", justify="left", wraplength=640)
        self.p_name.pack(fill="x")
        self.p_info = tk.Label(right, font=mid, anchor="w", justify="left")
        self.p_info.pack(fill="x", pady=(2, 6))

        self.lots = ttk.Treeview(right, columns=("lot", "mhd", "qty"), show="headings", height=5, selectmode="browse")
        for c, t, w in (("lot", "批次", 200), ("mhd", "MHD", 130), ("qty", "数量", 80)):
            self.lots.heading(c, text=t); self.lots.column(c, width=w, anchor="w" if c != "qty" else "e")
        self.lots.pack(fill="x")
        self.lots.bind("<Double-1>", lambda e: self._edit_selected())

        form = ttk.Frame(right); form.pack(fill="x", pady=8)
        self.lot_var, self.mhd_var, self.qty_var = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.lot_e = self._field(form, "批次", self.lot_var, 0, 16)
        self.mhd_e = self._field(form, "MHD", self.mhd_var, 1, 12)
        self.qty_e = self._field(form, "数量", self.qty_var, 2, 7)
        self.lot_e.bind("<Return>", lambda e: self._on_lot())
        self.mhd_e.bind("<Return>", lambda e: self._on_mhd())
        self.qty_e.bind("<Return>", lambda e: self._commit())
        self.ok_btn = ttk.Button(form, text="确认 ⏎", command=self._commit)
        self.ok_btn.grid(row=1, column=3, padx=6, sticky="s")
        self.mhd_hint = ttk.Label(form, foreground="#6b7280")
        self.mhd_hint.grid(row=2, column=1, sticky="w")
        ttk.Label(right, foreground="#6b7280", font=small, justify="left", text=(
            "批次 ⏎ → MHD ⏎（05.28 / 05.2028 / 31.05.2028）→ 数量 ⏎。数量默认是还差的件数。\n"
            "同一批次再录一次 = 数量累加；不同批次 = 新增一行。双击上面的批次可修改。")).pack(anchor="w")

        btns = ttk.Frame(right); btns.pack(fill="x", pady=8)
        ttk.Button(btns, text="修改所选批次", command=self._edit_selected).pack(side="left")
        ttk.Button(btns, text="删除所选批次", command=self._delete_selected).pack(side="left", padx=6)
        self.nolot_btn = ttk.Button(btns, text="包装无批次", command=self._toggle_nolot)
        self.nolot_btn.pack(side="left")
        ttk.Button(btns, text="撤销上一步 (Ctrl+Z)", command=self._undo).pack(side="right")
        self._show_product()

    def _field(self, parent, label, var, col, width):
        ttk.Label(parent, text=label, font=("", 12)).grid(row=0, column=col, sticky="w", padx=(0, 8))
        e = tk.Entry(parent, textvariable=var, width=width, font=("", 16))
        e.grid(row=1, column=col, sticky="w", padx=(0, 8))
        return e

    # ---------------------------------------------------------------- 提示
    def _msg(self, kind, text):
        self.msg.configure(text=text, bg=MSG_BG[kind])
        if kind in ("err", "warn"):
            self._beep(False)

    def _beep(self, ok):
        try:
            if winsound:
                winsound.Beep(1400, 70) if ok else winsound.Beep(380, 280)
            elif not ok:
                self.bell()
        except Exception:
            pass

    def _focus_scan(self):
        self.scan_e.focus_set()
        self.scan_e.select_range(0, "end")

    # ---------------------------------------------------------------- 刷新
    def _refresh_progress(self):
        done, total = self.s.progress()
        txt = "全部：%d / %d 个产品已录" % (done, total)
        if self.s.vendor is not None:
            vd, vt = self.s.progress(self.s.vendor)
            txt = "本供应商：%d / %d    " % (vd, vt) + txt
        self.progress.configure(text=txt)

    def _refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        if self.s.vendor is None:
            return
        for m in self.s.vendors[self.s.vendor]["moves"]:
            self._tree_row(m, insert=True)

    def _tree_row(self, m, insert=False):
        p, st = self.s.products[m], self.s.status(m)
        vals = (STATUS_TXT[st], " / ".join(sorted(p["pzns"])) or p["code"], p["name"],
                S.fmt_qty(p["soll"]), S.fmt_qty(self.s.total(m)) if self.s.total(m) else "", p["ref"])
        if insert:
            self.tree.insert("", "end", iid=m, values=vals, tags=(st,))
        elif self.tree.exists(m):
            self.tree.item(m, values=vals, tags=(st,))

    def _show_product(self):
        self.lots.delete(*self.lots.get_children())
        m = self.cur
        if m is None:
            self.p_name.configure(text="（还没有选中产品——扫一件货）")
            self.p_info.configure(text="")
            return
        p, st = self.s.products[m], self.s.status(m)
        self.p_name.configure(text=p["name"])
        self.p_info.configure(text="PZN %s   ·   %s   ·   应收 %s   已录 %s   还差 %s   [%s]" % (
            " / ".join(sorted(p["pzns"])) or p["code"], p["ref"], S.fmt_qty(p["soll"]),
            S.fmt_qty(self.s.total(m)), S.fmt_qty(self.s.remaining(m)), STATUS_TXT[st]),
            bg=STATUS_BG[st])
        for i, l in enumerate(self.s.record(m)["lots"]):
            self.lots.insert("", "end", iid=str(i), values=(l["lot"], _mhd_txt(l["mhd"]), S.fmt_qty(l["qty"])))
        self.nolot_btn.configure(text="取消「包装无批次」" if st == "nolot" else "包装无批次")
        self._tree_row(m)
        if self.tree.exists(m):
            self.tree.selection_set(m)
            self.tree.see(m)

    def _after_change(self):
        self._show_product()
        self._refresh_progress()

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
            self._msg("warn", "注意：这家有 %d 个 PZN 出现在两个以上的产品上（%s），扫到时会让你选是哪一个。"
                      % (len(dup), ", ".join(sorted(dup))))
        else:
            self._msg("info", "供应商：%s。可以开始扫码。" % self.s.vendors[idx]["label"])
        self._focus_scan()

    # ---------------------------------------------------------------- 扫码
    def _on_scan(self):
        text = self.scan_var.get()
        self.scan_var.set("")
        self._handle_code(text)

    def _handle_code(self, text):
        kind, val, why = S.parse_code(text)
        if kind == "empty":
            return self._focus_scan()
        if kind != "pzn":
            self._msg("err", why)
            return self._focus_scan()
        st, ms = self.s.find(val)
        if st == "no_vendor":
            self._msg("err", "先在左上角选供应商。")
            return self.vendor_cb.focus_set()
        if st == "none":
            self._msg("warn", "PZN %s 不在这份入库单导出里。请把这件放一边，问一下是不是别的单的货。" % val)
            return self._focus_scan()
        if st == "other":
            where = "；".join("%s 的 %s（%s）" % (self.s.vendors[self.s.products[m]["vendor"]]["label"],
                                                 self.s.products[m]["ref"], self.s.products[m]["name"]) for m in ms)
            self._msg("err", "PZN %s 不是当前供应商的货，是 %s。\n要录它请先在左上角切换供应商。" % (val, where))
            return self._focus_scan()
        if len(ms) > 1:
            self._choose(ms, "PZN %s 在这家有 %d 个产品，选是哪一个：" % (val, len(ms)))
        else:
            self._open(ms[0], scanned=True)
        if why and not self._layout_warned:   # PZN 照常定位，再提醒一次改扫码枪设置（R14）
            self._layout_warned = True
            self._msg("warn", why)

    def _choose(self, ms, title):
        win = tk.Toplevel(self); win.title("选产品"); win.transient(self); win.grab_set()
        ttk.Label(win, text=title, font=("", 12), padding=8).pack(anchor="w")
        lb = tk.Listbox(win, font=("", 13), width=80, height=min(len(ms), 10))
        for m in ms:
            p = self.s.products[m]
            lb.insert("end", "%s   ·   %s   ·   应收 %s   已录 %s" % (
                p["name"], p["ref"], S.fmt_qty(p["soll"]), S.fmt_qty(self.s.total(m))))
        lb.pack(padx=8, pady=4); lb.selection_set(0); lb.focus_set()

        def pick(_=None):
            sel = lb.curselection()
            win.destroy()
            if sel:
                self._open(ms[sel[0]])
        lb.bind("<Return>", pick); lb.bind("<Double-1>", pick)
        win.bind("<Escape>", lambda e: (win.destroy(), self._focus_scan()))

    def _open(self, m, scanned=False):
        if self.lot_var.get().strip() and self.edit_idx is None and self.cur and self.cur != m:
            prev = self.s.products[self.cur]["name"]
            self._msg("warn", "上一件（%s）填的批次 %s 还没按确认，已丢弃。" % (prev, self.lot_var.get().strip()))
            warned = True
        else:
            warned = False
        self.cur, self.edit_idx = m, None
        self._clear_form()
        self._show_product()
        if self.s.status(m) == "nolot":
            if not warned:
                self._msg("warn", "这个产品已标为「包装无批次」。要录批次，先点「取消『包装无批次』」。")
            return self._focus_scan()
        rem = self.s.remaining(m)
        self.qty_var.set(S.fmt_qty(rem) if rem else "")
        if not warned:
            st = self.s.status(m)
            if st in ("done", "over"):
                self._msg("warn", "这个产品已经录齐了（已录 %s / 应收 %s）。确实还有货就照录，会提示超收。"
                          % (S.fmt_qty(self.s.total(m)), S.fmt_qty(self.s.products[m]["soll"])))
            else:
                self._msg("ok" if scanned else "info", "找到：%s。输入批次 ⏎" % self.s.products[m]["name"])
                if scanned:
                    self._beep(True)
        self.lot_e.focus_set()

    def _intercept(self, var, whole):
        """输入格里扫到了 PZN：还原该格原有内容，按扫码处理。→ True 表示已拦截。"""
        hit = S.looks_like_scan(var.get(), whole=whole)
        if not hit:
            return False
        var.set(hit[0])
        self._handle_code(hit[1])
        return True

    def _on_lot(self):
        if self._intercept(self.lot_var, whole=True):
            return
        if self.cur is None:
            return self._msg("err", "先扫一件货。")
        lot, err = self.s.check_lot(self.lot_var.get())
        if err:
            self._msg("err", err)
            return self.lot_e.focus_set()
        i = self.s.find_lot(self.cur, lot)
        if i is not None and self.edit_idx is None:
            old = self.s.record(self.cur)["lots"][i]
            self.mhd_var.set(_mhd_txt(old["mhd"]))
            self._msg("info", "批次 %s 已录过 %s 件，这次的数量会加上去。输入这次的数量 ⏎" % (old["lot"], S.fmt_qty(old["qty"])))
            self.qty_e.focus_set(); self.qty_e.select_range(0, "end")
            return
        self.mhd_e.focus_set(); self.mhd_e.select_range(0, "end")

    def _on_mhd(self):
        if self._intercept(self.mhd_var, whole=False):
            return
        d, err = self.s.check_mhd(self.mhd_var.get())
        if err:
            self.mhd_hint.configure(text="")
            self._msg("err", err)
            return self.mhd_e.focus_set()
        self.mhd_hint.configure(text=("= " + d.strftime("%d.%m.%Y")) if d else "没填 MHD")
        self.qty_e.focus_set(); self.qty_e.select_range(0, "end")

    def _commit(self):
        if self._intercept(self.qty_var, whole=False):
            return
        if self.cur is None:
            return self._msg("err", "先扫一件货。")
        m, lot, mhd, qty = self.cur, self.lot_var.get(), self.mhd_var.get(), self.qty_var.get()
        new_lot = self.s.find_lot(m, lot) is None or self.edit_idx is not None
        if new_lot and not mhd.strip() and self.s.check_lot(lot)[1] is None:
            if not messagebox.askyesno("没填 MHD", "批次 %s 没填 MHD。\n包装上确实没有效期吗？" % lot.strip(), parent=self):
                return self.mhd_e.focus_set()
        if self.edit_idx is not None:
            text, err = self.s.edit(m, self.edit_idx, lot, mhd, qty)
        else:
            text, err = self.s.add(m, lot, mhd, qty)
        if err:
            self._msg("err", err)
            return
        self.edit_idx = None
        self._clear_form()
        self._after_change()
        st = self.s.status(m)
        extra = {"done": "  ✓ 已录齐", "over": "  ⚠ 超过应收了", "partial": "  还差 %s" % S.fmt_qty(self.s.remaining(m))}
        self._msg("warn" if st == "over" else "ok", text + extra.get(st, "") + "。扫下一件。")
        if st != "over":
            self._beep(True)
        self._focus_scan()

    def _clear_form(self):
        for v in (self.lot_var, self.mhd_var, self.qty_var):
            v.set("")
        self.mhd_hint.configure(text="")
        self.ok_btn.configure(text="确认 ⏎")

    # ---------------------------------------------------------------- 修改 / 删除 / 撤销
    def _selected_lot(self):
        sel = self.lots.selection()
        if self.cur is None or not sel:
            self._msg("err", "先在批次列表里点选一行。")
            return None
        return int(sel[0])

    def _edit_selected(self):
        i = self._selected_lot()
        if i is None:
            return
        l = self.s.record(self.cur)["lots"][i]
        self.edit_idx = i
        self.lot_var.set(l["lot"]); self.mhd_var.set(_mhd_txt(l["mhd"])); self.qty_var.set(S.fmt_qty(l["qty"]))
        self.ok_btn.configure(text="保存修改 ⏎")
        self._msg("info", "修改批次 %s：改好后在数量格按 ⏎ 保存（数量是这个批次的总数，不是加多少）。Esc 取消。" % l["lot"])
        self.lot_e.focus_set(); self.lot_e.select_range(0, "end")

    def _cancel_edit(self):
        if self.edit_idx is not None:
            self.edit_idx = None
            self._clear_form()
            self._msg("info", "已取消修改。")
        self._focus_scan()

    def _delete_selected(self):
        i = self._selected_lot()
        if i is None:
            return
        l = self.s.record(self.cur)["lots"][i]
        if messagebox.askyesno("删除批次", "删除批次 %s（%s 件）？\n删错了可以按「撤销上一步」。" % (l["lot"], S.fmt_qty(l["qty"])), parent=self):
            self.edit_idx = None
            self._clear_form()
            self._msg("ok", self.s.delete(self.cur, i))
            self._after_change()
        self._focus_scan()

    def _toggle_nolot(self):
        if self.cur is None:
            return self._msg("err", "先扫一件货。")
        flag = self.s.status(self.cur) != "nolot"
        if flag and self.s.record(self.cur)["lots"]:
            if not messagebox.askyesno("包装无批次", "已录的批次会清掉，确定这个产品包装上没有批次？", parent=self):
                return
        self._clear_form()
        self._msg("ok", self.s.set_nolot(self.cur, flag))
        self._after_change()
        self._focus_scan()

    def _undo(self):
        text, m = self.s.undo()
        if text is None:
            self._msg("info", "没有可以撤销的了（只能撤销这次打开窗口以后的操作）。")
            return
        self.edit_idx = None
        self._clear_form()
        if m is not None and self.s.products[m]["vendor"] == self.s.vendor:
            self.cur = m
        self._after_change()
        self._msg("ok", text)
        self._focus_scan()

    # ---------------------------------------------------------------- 找 / 出表 / 关闭
    def _tree_open(self):
        sel = self.tree.selection()
        if sel:
            self._open(sel[0])

    def _search(self):
        ms = self.s.search(self.search_var.get())
        if self.s.vendor is None:
            return self._msg("err", "先在左上角选供应商。")
        if not ms:
            return self._msg("warn", "当前供应商里没找到「%s」。" % self.search_var.get().strip())
        self.search_var.set("")
        if len(ms) == 1:
            return self._open(ms[0])
        self._choose(ms, "找到 %d 个，选一个：" % len(ms))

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

    def _close(self):
        messagebox.showinfo("关闭", "录入进度已自动保存。\n下次打开同一份入库单导出，可以接着录。", parent=self)
        self.destroy()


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
        if not dm["problems"]:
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


def open_test(master):
    """VOTool「入库批次」页的「扫码测试」：不用先选导出。"""
    return ScanTestWindow(master)


def _open_path(path):
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa: P204
        elif sys.platform == "darwin":
            os.system('open "%s"' % path)
    except Exception:
        pass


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
