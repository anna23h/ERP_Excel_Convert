"""扫码录入窗口（ISSUES: [入库批次] R11）。逻辑全在 lot_scan.ScanSession，这里只管界面。

操作顺序：选供应商 → 扫 PZN 条码 → 批次 ⏎ → MHD ⏎ → 数量 ⏎（默认填「还差」）→ 回到扫码格扫下一件。
已录过的批次再录 = 数量累加；新批次 = 新增一行。每一步都已自动存盘。
光标在任何格里扫到 `-` + PZN 都当扫码处理，不会把 PZN 写进数量。
二期（R15）：扫处方药盒上的二维码（DataMatrix）→ 定位产品、自动填批次 / MHD，停在数量格。
仓库的 Zebra DS2208 扫二维码不带回车，所以二维码靠停顿 0.3 秒结束；同一盒（PZN + 序列号）扫第二次拦下。
"""
import json
import os
import sys
import tkinter as tk
from datetime import date
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

try:
    from lot_entry import lot_scan as S
except ImportError:
    import lot_scan as S

STATUS_TXT = {"todo": "○ 未录", "partial": "◐ 部分", "done": "✓ 齐", "over": "! 超", "nolot": "– 无批次"}
STATUS_BG = {"todo": "#FFFFFF", "partial": "#FEF3C7", "done": "#DCFCE7", "over": "#FFEDD5", "nolot": "#F3F4F6"}
MSG_BG = {"ok": "#DCFCE7", "warn": "#FEF3C7", "err": "#FEE2E2", "info": "#F3F4F6"}
# R18：配色同 VOTool（clam 主题、蓝色主按钮 #2563eb、深灰字 #111827、灰提示 #6b7280）
BG, CARD, LINE, INK, MUTED, BLUE = "#F3F4F6", "#FFFFFF", "#E5E7EB", "#111827", "#6b7280", "#2563eb"
ZEBRA = "#F9FAFB"

try:
    import winsound
except ImportError:          # Mac / Linux：只在出错时响一下系统铃
    winsound = None


def _dpi_k(w):
    """屏幕缩放倍数（96 DPI = 1）。"""
    try:
        return max(w.winfo_fpixels("1i") / 96.0, 1.0)
    except tk.TclError:
        return 1.0


def _styles(w):
    """扫码窗口的 ttk 样式（R18）。表格行高按字体实际行距算（R17：ttk 默认行高是固定像素，高分屏上下被裁）。"""
    style = ttk.Style(w)
    try:
        style.theme_use("clam")      # 和 VOTool 一致；独立运行时也是同一套
    except tk.TclError:
        pass
    ls = tkfont.nametofont("TkDefaultFont").metrics("linespace")
    style.configure("Scan.Treeview", rowheight=int(ls * 1.6), background=CARD, fieldbackground=CARD,
                    foreground=INK, borderwidth=0)
    style.map("Scan.Treeview", background=[("selected", "#DBEAFE")], foreground=[("selected", INK)])
    style.configure("Scan.Treeview.Heading", font=("", 10, "bold"), background=BG, foreground=MUTED,
                    relief="flat", padding=(6, int(ls * 0.3)))
    style.map("Scan.Treeview.Heading", background=[("active", LINE)])
    style.configure("Scan.Primary.TButton", font=("", 11, "bold"), padding=(16, 6),
                    foreground="white", background=BLUE, borderwidth=0)
    style.map("Scan.Primary.TButton", background=[("active", "#1d4ed8"), ("disabled", "#b6c2d6")])
    style.configure("Scan.TButton", font=("", 10), padding=(10, 4), background=CARD, borderwidth=1)
    style.map("Scan.TButton", background=[("active", BG)])
    style.configure("Scan.TCombobox", padding=4)


def _card(parent, title=None):
    """白底细边框的一块；返回放内容的 Frame。"""
    outer = tk.Frame(parent, bg=CARD, highlightthickness=1, highlightbackground=LINE, highlightcolor=LINE)
    if title:
        tk.Label(outer, text=title, bg=CARD, fg=MUTED, font=("", 10, "bold"), anchor="w").pack(
            fill="x", padx=14, pady=(10, 0))
    inner = tk.Frame(outer, bg=CARD)
    inner.pack(fill="both", expand=True, padx=14, pady=(6, 12))
    return outer, inner


# R23：触屏软键盘。批次格用全键盘（数字一排 + QWERTY 字母同屏，不用切页）；MHD / 数量格用数字小键盘
KB_FULL = ("1234567890", "QWERTYUIOP", "ASDFGHJKL-", "ZXCVBNM./")
KB_NUM = ("789", "456", "123", ".0")
PREF_FILE = "lot_scan_界面设置.json"     # 本机界面设置（软键盘开 / 关），放进度文件夹，不进 git；R12 自动清理不碰它


def _load_pref(state_dir):
    try:
        with open(os.path.join(state_dir, PREF_FILE), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _save_pref(state_dir, pref):
    try:
        os.makedirs(state_dir, exist_ok=True)
        with open(os.path.join(state_dir, PREF_FILE), "w", encoding="utf-8") as f:
            json.dump(pref, f, ensure_ascii=False)
    except OSError:
        pass   # 存不了只是下次回到默认（开），不影响录入


def _mhd_txt(iso):
    return date.fromisoformat(iso).strftime("%d.%m.%Y") if iso else ""


class ScanWindow(tk.Toplevel):
    def __init__(self, master, sess, outdir, on_export=None):
        super().__init__(master)
        self.s, self.outdir, self.on_export = sess, outdir, on_export
        self.cur, self.edit_idx = None, None
        self.pending_serial = None    # 刚扫的二维码这一盒的 serial_key，确认录入时记进进度（R15）
        self._pause = None            # 停顿计时器：二维码不带回车，停 0.3 秒算扫完（R15）
        self._layout_warned = False   # 键盘布局不一致只提示一次（R14）
        self.kb_target, self.kb_kind = None, None   # 软键盘当前往哪一格输入、显示哪种（R23）
        self.kb_var = tk.BooleanVar(value=bool(_load_pref(sess.state_dir).get("keyboard", True)))
        self.title("扫码录入批次 / 效期 — " + os.path.basename(sess.export_path))
        # 按 DPI 放大窗口（Windows 200% 缩放时固定 1280×760 像素装不下，右半边和「生成导入表」被截掉），封顶不超屏
        k = _dpi_k(self)
        w = min(int(1280 * k), self.winfo_screenwidth() - 40)
        h = min(int(760 * k), self.winfo_screenheight() - int(100 * k))
        self.geometry("%dx%d" % (w, h))
        self._win_h = h
        self.minsize(min(int(1000 * k), w), min(int(620 * k), h))
        self.protocol("WM_DELETE_WINDOW", self._close)
        self._build()
        self.bind("<Control-z>", lambda e: self._undo())
        self.bind("<Control-Z>", lambda e: self._undo())
        self.bind("<Escape>", lambda e: self._cancel_edit())
        if sess.vendor is not None:
            self.vendor_cb.current(sess.vendor)
            self._vendor_changed(save=False)
        else:
            self._msg("info", "先在左上角选供应商")
        self._refresh_progress()
        self.after(200, self._focus_scan)

    # ---------------------------------------------------------------- 布局
    def _build(self):
        """R18 布局：顶栏（供应商 / 进度 / 生成导入表）+ 左栏产品表 + 右侧三块（扫码 / 当前产品 / 录入）。"""
        _styles(self)
        self.configure(bg=BG)
        big, mid = ("", 18), ("", 12)
        # 顶栏
        top = tk.Frame(self, bg=CARD, highlightthickness=1, highlightbackground=LINE)
        top.pack(fill="x")
        tk.Label(top, text="供应商", bg=CARD, fg=MUTED, font=("", 10, "bold")).pack(side="left", padx=(14, 6), pady=10)
        self.vendor_cb = ttk.Combobox(top, state="readonly", width=40, font=mid, style="Scan.TCombobox", values=[
            "%s（%d 张单 / %d 个产品）" % (v["label"], len(v["pids"]), len(v["moves"])) for v in self.s.vendors])
        self.vendor_cb.pack(side="left", pady=10)
        self.vendor_cb.bind("<<ComboboxSelected>>", lambda e: self._vendor_changed())
        self.progress = tk.Label(top, bg=CARD, fg=INK, font=mid)
        self.progress.pack(side="left", padx=20)
        ttk.Button(top, text="生成导入表", style="Scan.Primary.TButton", command=self._export).pack(
            side="right", padx=14, pady=8)
        tk.Label(top, text="✓ 每一步都已自动保存", bg=CARD, fg=MUTED, font=("", 10)).pack(side="right")
        tk.Checkbutton(top, text="触屏软键盘", variable=self.kb_var, command=self._kb_toggle, takefocus=0,
                       bg=CARD, activebackground=CARD, fg=INK, font=("", 10)).pack(side="right", padx=(0, 16))

        body = self.body = tk.PanedWindow(self, orient="horizontal", bg=BG, bd=0, sashwidth=10, showhandle=False)
        body.pack(fill="both", expand=True, padx=12, pady=12)

        # 左：当前供应商的产品总表
        lcard, left = _card(body, "本供应商的产品")
        body.add(lcard, stretch="always", minsize=300)
        sf = tk.Frame(left, bg=CARD); sf.pack(fill="x", pady=(0, 8))
        tk.Label(sf, text="手工找（条码坏了时）", bg=CARD, fg=MUTED, font=("", 10)).pack(side="left")
        self.search_var = tk.StringVar()
        se = ttk.Entry(sf, textvariable=self.search_var, width=22); se.pack(side="left", padx=6, fill="x", expand=True)
        se.bind("<Return>", lambda e: self._search())
        ttk.Button(sf, text="找", style="Scan.TButton", command=self._search).pack(side="left")
        # R22：实测找不到怎么回到已录的产品——写明双击
        tk.Label(left, text="双击产品 = 切到右边，可改 / 删已录批次", bg=CARD, fg=MUTED, font=("", 10),
                 anchor="w").pack(fill="x", pady=(0, 6))
        cols = ("st", "pzn", "name", "soll", "ist", "ref")
        tf = tk.Frame(left, bg=CARD); tf.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(tf, columns=cols, show="headings", selectmode="browse", style="Scan.Treeview")
        for c, t, w, a in (("st", "状态", 80, "w"), ("pzn", "PZN", 150, "w"), ("name", "品名", 260, "w"),
                           ("soll", "应收", 55, "center"), ("ist", "已录", 55, "center"), ("ref", "入库单", 110, "w")):
            self.tree.heading(c, text=t, anchor=a)
            self.tree.column(c, width=int(w * _dpi_k(self)), anchor=a, stretch=(c == "name"))  # 列宽是像素，跟 DPI 放大
        for st, bg in STATUS_BG.items():
            self.tree.tag_configure(st, background=bg)
        self.tree.tag_configure("todo_alt", background=ZEBRA)      # 未录的行隔行浅灰；其余按状态着色
        ysb = ttk.Scrollbar(tf, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side="left", fill="both", expand=True); ysb.pack(side="left", fill="y")
        # R22：双击 / 回车才切产品（单击切换会丢掉没确认的输入）；单击别的产品只提示怎么打开
        self.tree.bind("<Double-1>", lambda e: self._tree_open())
        self.tree.bind("<Return>", lambda e: self._tree_open())
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._tree_hint())

        right = tk.Frame(body, bg=BG)
        body.add(right, stretch="always", minsize=420)
        # 左右约 45 : 55（右边是操作区，放宽些）
        self.after_idle(lambda: body.winfo_width() > 1 and body.sash_place(0, int(body.winfo_width() * 0.45), 0))

        # ① 扫码
        c1, scan = _card(right, "① 扫码　PZN 条码 / 处方药二维码")
        c1.pack(fill="x", padx=(10, 0))
        self.scan_var = tk.StringVar()
        self.scan_e = tk.Entry(scan, textvariable=self.scan_var, font=big, bg="#EFF6FF", fg=INK, relief="flat",
                               highlightthickness=2, highlightbackground="#BFDBFE", highlightcolor=BLUE)
        self.scan_e.pack(fill="x", ipady=4)
        self.scan_e.bind("<Return>", lambda e: self._on_scan())
        # R20：提示条两行——第一行大字只写结论 / 下一步，第二行灰色小字写原因与补充（没有就不显示）
        # 提示条和 ③ 录入挂在窗口本身、pack 进各自位置：R24 录入画面要把它们原样搬到屏幕中间（Tk 只许搬进父件的后代）
        self.scan_card = scan
        self.msg_box = tk.Frame(self, bg=MSG_BG["info"], padx=10, pady=8)
        self.msg_box.pack(in_=scan, fill="x", pady=(8, 0))
        self.msg = tk.Label(self.msg_box, font=("", 15, "bold"), fg=INK, anchor="w", justify="left",
                            wraplength=int(620 * _dpi_k(self)))
        self.msg.pack(fill="x")
        self.msg2 = tk.Label(self.msg_box, font=("", 11), fg=MUTED, anchor="w", justify="left",
                             wraplength=int(620 * _dpi_k(self)))
        scan.bind("<Configure>", lambda e: [w.configure(wraplength=max(e.width - 40, 200)) for w in (self.msg, self.msg2)])

        # ③ 录入（先放底部，② 再占中间剩下的高度）
        c3, form_c = _card(self, "③ 录入")
        c3.pack(in_=right, side="bottom", fill="x", padx=(10, 0), pady=(10, 0))
        self.c3, self.right = c3, right
        form = tk.Frame(form_c, bg=CARD); form.pack(fill="x")
        self.lot_var, self.mhd_var, self.qty_var = tk.StringVar(), tk.StringVar(), tk.StringVar()
        self.lot_e = self._field(form, "批次", self.lot_var, 0, 16)
        self.mhd_e = self._field(form, "MHD", self.mhd_var, 1, 12)
        self.qty_e = self._field(form, "数量", self.qty_var, 2, 7)
        self.lot_e.bind("<Return>", lambda e: self._on_lot())
        self.mhd_e.bind("<Return>", lambda e: self._on_mhd())
        self.qty_e.bind("<Return>", lambda e: self._commit())
        for w, v in ((self.scan_e, self.scan_var), (self.lot_e, self.lot_var),
                     (self.mhd_e, self.mhd_var), (self.qty_e, self.qty_var)):
            w.bind("<KeyPress>", lambda e, v=v: self._watch_key(e, v))
        self.ok_btn = ttk.Button(form, text="确认 ⏎", style="Scan.Primary.TButton", command=self._commit)
        self.ok_btn.grid(row=1, column=3, padx=(4, 0), sticky="ns")
        self.mhd_hint = tk.Label(form, bg=CARD, fg=MUTED, font=("", 10))
        self.mhd_hint.grid(row=2, column=1, sticky="w")
        self.form_hint = tk.Label(form_c, bg=CARD, fg=MUTED, font=("", 10), justify="left", anchor="w", text=(
            "批次 ⏎ → MHD ⏎（05.28 / 05.2028 / 31.05.2028）→ 数量 ⏎，数量默认是还差的件数。\n"
            "扫处方药二维码：批次和 MHD 自动填好，核对数量 ⏎（同一批次多盒扫一盒就行）。\n"
            "同一批次再录一次 = 数量累加；不同批次 = 新增一行。"))
        self.form_hint.pack(fill="x", pady=(8, 0))
        self._build_kb(form_c)
        # R23：光标进批次 / MHD / 数量格弹软键盘，回到扫码框收起
        self.scan_e.bind("<FocusIn>", lambda e: self._kb_hide(), add="+")
        for w, kind in ((self.lot_e, "full"), (self.mhd_e, "num"), (self.qty_e, "num")):
            w.bind("<FocusIn>", lambda e, w=w, kind=kind: self._kb_show(w, kind), add="+")

        # ② 当前产品 + 已录批次
        c2, prod = _card(right, "② 当前产品")
        c2.pack(fill="both", expand=True, padx=(10, 0), pady=(10, 0))
        self.c2 = c2
        self.p_name = tk.Label(prod, font=("", 16, "bold"), bg=CARD, fg=INK, anchor="w", justify="left",
                               wraplength=int(620 * _dpi_k(self)))
        self.p_name.pack(fill="x")
        self.p_info = tk.Label(prod, font=mid, fg=INK, anchor="w", justify="left", padx=8, pady=4)
        self.p_info.pack(fill="x", pady=(4, 8))
        btns = tk.Frame(prod, bg=CARD); btns.pack(side="bottom", fill="x", pady=(8, 0))
        ttk.Button(btns, text="修改所选批次", style="Scan.TButton", command=self._edit_selected).pack(side="left")
        ttk.Button(btns, text="删除所选批次", style="Scan.TButton", command=self._delete_selected).pack(side="left", padx=6)
        self.nolot_btn = ttk.Button(btns, text="包装无批次", style="Scan.TButton", command=self._toggle_nolot)
        self.nolot_btn.pack(side="left")
        ttk.Button(btns, text="撤销上一步 (Ctrl+Z)", style="Scan.TButton", command=self._undo).pack(side="right")
        self.lots = ttk.Treeview(prod, columns=("lot", "mhd", "qty"), show="headings", height=3, selectmode="browse",
                                 style="Scan.Treeview")
        for c, t, w in (("lot", "批次", 200), ("mhd", "MHD", 130), ("qty", "数量", 80)):
            a = "w" if c != "qty" else "e"
            self.lots.heading(c, text=t, anchor=a)
            self.lots.column(c, width=int(w * _dpi_k(self)), anchor=a)
        self.lots.pack(fill="both", expand=True)
        self.lots.bind("<Double-1>", lambda e: self._edit_selected())
        prod.bind("<Configure>", lambda e: self.p_name.configure(wraplength=max(e.width - 10, 200)))
        self._build_stage()
        self._show_product()

    def _field(self, parent, label, var, col, width):
        tk.Label(parent, text=label, bg=CARD, fg=MUTED, font=("", 10, "bold")).grid(
            row=0, column=col, sticky="w", padx=(0, 10))
        e = tk.Entry(parent, textvariable=var, width=width, font=("", 16), fg=INK, relief="flat",
                     highlightthickness=1, highlightbackground="#D1D5DB", highlightcolor=BLUE)
        e.grid(row=1, column=col, sticky="w", padx=(0, 10), ipady=3)
        return e

    # ---------------------------------------------------------------- 软键盘（R23）
    def _build_kb(self, parent):
        """两套键盘建好后藏着，按格切换。按键 takefocus=0、直接往格里插字，不走 KeyPress——不触发 R15 停顿判二维码。"""
        k = _dpi_k(self)
        # R24：键盘只在居中录入画面里出现，整宽排开。键高约 1.7 cm（96 DPI 下 64 像素）；
        # 窗口高度被屏幕封顶时（如 1080p + 150% 缩放）按窗口高 8% 缩，下限约 1.1 cm
        size = max(int(40 * k), min(int(64 * k), int(self._win_h * 0.08)))
        self.kb_box = tk.Frame(parent, bg=CARD)
        self.kb_frames = {}

        def key(f, text, r, c, cmd, span=1, bg="#F3F4F6", fg=INK, font=("", 20, "bold")):
            b = tk.Button(f, text=text, command=cmd, takefocus=0, font=font, bg=bg, fg=fg, relief="flat",
                          activebackground="#DBEAFE", bd=0, highlightthickness=0, width=1, padx=0, pady=0)
            b.grid(row=r, column=c, columnspan=span, sticky="nsew", padx=2, pady=2)
            return b

        full = tk.Frame(self.kb_box, bg=CARD)
        for r, row in enumerate(KB_FULL):
            for c, ch in enumerate(row):
                key(full, ch, r, c * 2, lambda ch=ch: self._kb_type(ch), span=2,
                    bg="#E0E7FF" if ch.isdigit() else "#F3F4F6")      # 数字行浅蓝，一眼分开
        key(full, "⌫", 0, 20, self._kb_back, span=3, font=("", 18))
        key(full, "清空", 1, 20, self._kb_clear, span=3, font=("", 15, "bold"))
        key(full, "⏎", 2, 20, self._kb_enter, span=3, bg=BLUE, fg="white").grid(rowspan=2)
        for c in range(23):
            full.grid_columnconfigure(c, weight=1, uniform="kb")
        for r in range(4):
            full.grid_rowconfigure(r, minsize=size)
        self.kb_frames["full"] = full

        num = tk.Frame(self.kb_box, bg=CARD)
        for r, row in enumerate(KB_NUM):
            for c, ch in enumerate(row):
                key(num, ch, r, c, lambda ch=ch: self._kb_type(ch), span=2 if ch == "0" else 1)
        key(num, "⌫", 0, 3, self._kb_back, font=("", 18))
        key(num, "清空", 1, 3, self._kb_clear, font=("", 15, "bold"))
        key(num, "⏎", 2, 3, self._kb_enter, bg=BLUE, fg="white").grid(rowspan=2)
        for c in range(4):
            num.grid_columnconfigure(c, minsize=int(size * 1.9), uniform="num")
        for r in range(4):
            num.grid_rowconfigure(r, minsize=size)
        self.kb_frames["num"] = num

    def _kb_show(self, widget, kind):
        self.kb_target = widget
        if not self.kb_var.get():
            return
        if self.kb_kind != kind:
            for f in self.kb_frames.values():
                f.pack_forget()
            self.kb_frames[kind].pack(anchor="center" if kind == "num" else None,
                                      fill="x" if kind == "full" else None)
            self.kb_kind = kind
        self._stage_enter()

    def _kb_hide(self):
        self._stage_leave()
        self.kb_target = None

    # ---------------------------------------------------------------- 居中录入画面（R24）
    def _build_stage(self):
        """录批次 / MHD / 数量时整个窗口换成这一屏：只留当前产品、提示条、③ 录入和整宽大键盘，放在屏幕中间。"""
        self.stage = tk.Frame(self, bg=BG)
        self.stage_col = col = tk.Frame(self.stage, bg=BG)
        col.place(relx=0.5, rely=0.5, anchor="center", relwidth=0.86)
        head = tk.Frame(col, bg=CARD, highlightthickness=1, highlightbackground=LINE)
        head.pack(fill="x")
        ttk.Button(head, text="← 回到扫码 (Esc)", style="Scan.TButton", takefocus=0,
                   command=self._cancel_edit).pack(side="right", padx=14, pady=10, anchor="n")
        self.st_name = tk.Label(head, bg=CARD, fg=INK, font=("", 22, "bold"), anchor="w", justify="left")
        self.st_name.pack(fill="x", padx=14, pady=(10, 0))
        self.st_info = tk.Label(head, bg=CARD, fg=INK, font=("", 15), anchor="w", justify="left")
        self.st_info.pack(fill="x", padx=14, pady=(2, 12))
        head.bind("<Configure>", lambda e: self.st_name.configure(wraplength=max(e.width - 260, 200)))
        self.in_stage = False

    def _stage_refresh(self):
        m = self.cur
        if m is None:
            self.st_name.configure(text="（还没有选中产品）")
            self.st_info.configure(text="")
            return
        p = self.s.products[m]
        self.st_name.configure(text=p["name"])
        self.st_info.configure(text="PZN %s　　应收 %s　已录 %s　还差 %s" % (
            " / ".join(sorted(p["pzns"])) or p["code"], S.fmt_qty(p["soll"]),
            S.fmt_qty(self.s.total(m)), S.fmt_qty(self.s.remaining(m))))

    def _stage_enter(self):
        if self.in_stage:
            return
        self.in_stage = True
        self._stage_refresh()
        self.body.pack_forget()
        self.stage.pack(fill="both", expand=True, padx=12, pady=12)
        self.msg_box.pack_forget()
        self.msg_box.pack(in_=self.stage_col, fill="x", pady=(10, 0))
        self.c3.pack_forget()
        self.c3.pack(in_=self.stage_col, fill="x", pady=(10, 0))
        self.msg_box.lift(); self.c3.lift()      # 两者比 stage 先建，不 lift 会被盖住
        self.form_hint.pack_forget()
        self.kb_box.pack(fill="x", pady=(14, 0))
        for e in (self.lot_e, self.mhd_e, self.qty_e):
            e.configure(font=("", 22))

    def _stage_leave(self):
        if not self.in_stage:
            return
        self.in_stage = False
        self.kb_box.pack_forget()
        self.form_hint.pack(fill="x", pady=(8, 0))
        for e in (self.lot_e, self.mhd_e, self.qty_e):
            e.configure(font=("", 16))
        self.stage.pack_forget()
        self.msg_box.pack_forget()
        self.msg_box.pack(in_=self.scan_card, fill="x", pady=(8, 0))
        self.c3.pack_forget()
        self.c3.pack(in_=self.right, side="bottom", fill="x", padx=(10, 0), pady=(10, 0), before=self.c2)
        self.body.pack(fill="both", expand=True, padx=12, pady=12)

    def _kb_toggle(self):
        _save_pref(self.s.state_dir, {"keyboard": bool(self.kb_var.get())})
        if not self.kb_var.get():
            target = self.kb_target
            self._kb_hide()
            self.kb_target = target
        elif self.kb_target is not None:
            self._kb_show(self.kb_target, "full" if self.kb_target is self.lot_e else "num")
        if self.kb_target is not None:
            self.kb_target.focus_set()

    def _kb_type(self, ch):
        w = self.kb_target
        if w is None:
            return
        if w.selection_present():
            w.delete("sel.first", "sel.last")
        w.insert("insert", ch)
        w.focus_set()

    def _kb_back(self):
        w = self.kb_target
        if w is None:
            return
        if w.selection_present():
            w.delete("sel.first", "sel.last")
        else:
            i = w.index("insert")
            if i > 0:
                w.delete(i - 1)
        w.focus_set()

    def _kb_clear(self):
        w = self.kb_target
        if w is None:
            return
        w.delete(0, "end")
        w.focus_set()

    def _kb_enter(self):
        """⏎ 键 = 在当前格按回车。"""
        w = self.kb_target
        act = {self.lot_e: self._on_lot, self.mhd_e: self._on_mhd, self.qty_e: self._commit}.get(w)
        if act:
            w.focus_set()
            act()

    # ---------------------------------------------------------------- 提示
    MSG_SYM = {"ok": "✓ ", "warn": "⚠ ", "err": "✕ ", "info": ""}

    def _msg(self, kind, head, detail=""):
        """head：大字，只写结论 / 下一步（按 kind 自动加 ✓ / ⚠ / ✕）；detail：灰色小字，原因与补充（R20）。"""
        bg = MSG_BG[kind]
        self.msg_box.configure(bg=bg)
        self.msg.configure(text=self.MSG_SYM[kind] + head, bg=bg)
        self.msg2.configure(text=detail or "", bg=bg)
        if detail:
            self.msg2.pack(fill="x", pady=(2, 0))
        else:
            self.msg2.pack_forget()
        if kind in ("err", "warn"):
            self._beep(False)

    def _err(self, text, kind="err"):
        """lot_scan 给的一句话错误：在第一个「：」或「——」处拆成大字结论 + 小字说明（R20）。"""
        for sep in ("——", "："):
            if sep in text:
                head, detail = text.split(sep, 1)
                return self._msg(kind, head, detail)
        self._msg(kind, text)

    def _beep(self, ok):
        try:
            if winsound:
                winsound.Beep(1400, 70) if ok else winsound.Beep(380, 280)
            elif not ok:
                self.bell()
        except Exception:
            pass

    def _focus_scan(self):
        self._kb_hide()          # R23：不只靠 FocusIn——窗口没拿到系统焦点时 FocusIn 会晚到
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
        n = len(self.tree.get_children()) if insert else (self.tree.index(m) if self.tree.exists(m) else 0)
        tag = "todo_alt" if st == "todo" and n % 2 else st
        vals = (STATUS_TXT[st], " / ".join(sorted(p["pzns"])) or p["code"], p["name"],
                S.fmt_qty(p["soll"]), S.fmt_qty(self.s.total(m)) if self.s.total(m) else "", p["ref"])
        if insert:
            self.tree.insert("", "end", iid=m, values=vals, tags=(tag,))
        elif self.tree.exists(m):
            self.tree.item(m, values=vals, tags=(tag,))

    def _show_product(self):
        self.lots.delete(*self.lots.get_children())
        m = self.cur
        if m is None:
            self.p_name.configure(text="（还没有选中产品——扫一件货）")
            self.p_info.configure(text="", bg=CARD)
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
        if self.in_stage:
            self._stage_refresh()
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
            self._msg("warn", "这家有 %d 个 PZN 对应多个产品" % len(dup),
                      "扫到时会让你选是哪一个：%s" % ", ".join(sorted(dup)))
        else:
            self._msg("info", "可以开始扫码", "供应商：%s" % self.s.vendors[idx]["label"])
        self._focus_scan()

    # ---------------------------------------------------------------- 扫码
    PAUSE_MS = 300
    CTRL_KEEP = (S.GS, S.RS, S.EOT)

    def _watch_key(self, e, var):
        """二维码要的控制字符（GS 等）自己插进格里（Alt 码 / Ctrl+] 送来的，Entry 不一定收），
        并重启停顿计时：停 0.3 秒后格里是二维码就按扫码处理（R15，DS2208 扫二维码不带回车）。"""
        ch = e.char
        if not ch and e.keysym == "bracketright" and e.state & 0x4:
            ch = S.GS
        if self._pause:
            self.after_cancel(self._pause)
        self._pause = self.after(self.PAUSE_MS, lambda: self._pause_check(var))
        if ch in self.CTRL_KEEP:
            w = e.widget
            if w.selection_present():
                w.delete("sel.first", "sel.last")
            w.insert("insert", ch)
            return "break"
        return None

    def _pause_check(self, var):
        self._pause = None
        hit = S.looks_like_dm(var.get())
        if hit:
            var.set(hit[0])
            self._handle_code(hit[1])

    def _on_scan(self):
        text = self.scan_var.get()
        self.scan_var.set("")
        self._handle_code(text)

    def _handle_code(self, text):
        kind, val, why = S.parse_code(text)
        if kind == "empty":
            return self._focus_scan()
        dm = None
        if kind == "datamatrix":
            dm, err = S.dm_for_entry(val)
            if err:
                self._msg("err", "二维码读不了，请扫一维 PZN 条码，再手敲批次和 MHD")   # 只留大字（用户定）
                return self._focus_scan()
            dm["key"] = S.serial_key(dm["pzn"], dm["serial"])
            seen = self.s.find_serial(dm["key"])
            if seen:
                self._msg("err", "这一盒扫过了（批次 %s）" % seen[1],
                          "扫下一盒（%s）" % self.s.products[seen[0]]["name"])
                return self._focus_scan()
            kind, val = "pzn", dm["pzn"]
        if kind != "pzn":
            if kind == "bad_pzn":
                self._msg("err", "条码没读对 → 请重扫", "PZN %s 校验位不对" % val)
            elif kind == "ean":
                self._msg("err", "这是 EAN 条码 → 请扫包装上的 PZN 条码", "EAN %s；只认 PZN 条码" % val)
            else:
                self._msg("err", "认不出的条码", val)
            return self._focus_scan()
        st, ms = self.s.find(val)
        if st == "no_vendor":
            self._msg("err", "先在左上角选供应商")
            return self.vendor_cb.focus_set()
        if st == "none":
            self._msg("err", "PZN %s 不在这份入库单里" % val, "放一边，问是不是别的单的货")
            return self._focus_scan()
        if st == "other":
            where = "；".join("%s 的 %s（%s）" % (self.s.vendors[self.s.products[m]["vendor"]]["label"],
                                                 self.s.products[m]["ref"], self.s.products[m]["name"]) for m in ms)
            self._msg("err", "不是当前供应商的货 → 先在左上角切换供应商", "PZN %s 是 %s" % (val, where))
            return self._focus_scan()
        if len(ms) > 1:
            self._choose(ms, "PZN %s 在这家有 %d 个产品，选是哪一个：" % (val, len(ms)), dm)
        else:
            self._open(ms[0], scanned=True, dm=dm)
        if why and not self._layout_warned:   # PZN 照常定位，再提醒一次改扫码枪设置（R14）
            self._layout_warned = True
            self._msg("warn", "扫码枪键盘布局不对：批次里的 Y / Z 可能对调",
                      "PZN 照常认、产品已找到。请把扫码枪的键盘国家设成德国（说明书里有设置条码）")

    def _choose(self, ms, title, dm=None):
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
                self._open(ms[sel[0]], dm=dm)
        lb.bind("<Return>", pick); lb.bind("<Double-1>", pick)
        win.bind("<Escape>", lambda e: (win.destroy(), self._focus_scan()))

    def _open(self, m, scanned=False, dm=None):
        """R20：提示只写一条最要紧的结论做大字，其余（上一件已丢弃、已录齐的说明）进小字。"""
        # 换了产品、或同一产品又扫了另一盒二维码（R15），上一件填了没确认 → 提醒已丢弃；同一盒重扫只是重填
        other_box = dm is not None and dm.get("key") != self.pending_serial
        note = ""
        if self.lot_var.get().strip() and self.edit_idx is None and self.cur and (self.cur != m or other_box):
            what = "上一盒" if self.cur == m else "上一件（%s）" % self.s.products[self.cur]["name"]
            note = "%s的批次 %s 没按确认，已丢弃" % (what, self.lot_var.get().strip())
        self.cur, self.edit_idx = m, None
        self._clear_form()
        self._show_product()
        st = self.s.status(m)
        if st == "nolot":
            self._msg("warn", "这个产品标了「包装无批次」",
                      "；".join(x for x in ("要录批次先点「取消『包装无批次』」", note) if x))
            return self._focus_scan()
        rem = self.s.remaining(m)
        self.qty_var.set(S.fmt_qty(rem) if rem else "")
        if dm:
            return self._fill_dm(m, dm, note)
        if st in ("done", "over"):
            self._msg("warn", "这个产品已录齐（%s / %s）" % (S.fmt_qty(self.s.total(m)), S.fmt_qty(self.s.products[m]["soll"])),
                      "；".join(x for x in ("确实还有货就照录，会提示超收", note) if x))
        elif note:
            self._msg("warn", "找到 → 输入批次 ⏎", note)
        else:
            self._msg("ok" if scanned else "info", "找到 → 输入批次 ⏎")
            if scanned:
                self._beep(True)
        self.lot_e.focus_set()

    def _fill_dm(self, m, dm, note=""):
        """二维码带出的批次 / MHD 填进表，停在数量格（R15：人核对数量后 ⏎）。批次 / MHD 不合规就停在那一格。

        R20 大字的优先级：要对照包装核对的批次（R19 拆出来的）> 已录齐 > 正常的「核对数量 ⏎」；其余进小字。
        """
        if dm.get("candidates") and not dm["lot"]:
            return self._pick_candidate(m, dm, note)
        mhd = dm["mhd"].strftime("%d.%m.%Y") if dm["mhd"] else ""
        self.lot_var.set(dm["lot"]); self.mhd_var.set(mhd)
        self.pending_serial = dm["key"]
        lot, err = self.s.check_lot(dm["lot"])
        if err:
            self._msg("err", "二维码里的批次不对 → 对照包装改好批次 ⏎", err)
            self.lot_e.focus_set(); self.lot_e.select_range(0, "end")
            return
        d, err = self.s.check_mhd(mhd)
        if err:
            self._msg("err", "二维码里的 MHD 不对 → 对照包装核对 MHD ⏎", err)
            self.mhd_e.focus_set(); self.mhd_e.select_range(0, "end")
            return
        self.mhd_hint.configure(text="= " + d.strftime("%d.%m.%Y") if d else "没有 MHD")
        i = self.s.find_lot(m, lot)
        if i is not None:
            old = self.s.record(m)["lots"][i]
            if old["mhd"] and d and old["mhd"] != d.isoformat():
                self._msg("err", "批次 %s 已录过，MHD 对不上 → 核对包装" % lot,
                          "已录 MHD %s，二维码里是 %s" % (_mhd_txt(old["mhd"]), d.strftime("%d.%m.%Y")))
                self.mhd_e.focus_set(); self.mhd_e.select_range(0, "end")
                return
            step = "批次 %s 已录 %s 件，这次累加 → 核对数量 ⏎" % (lot, S.fmt_qty(old["qty"]))
        else:
            step = "批次 %s · MHD %s → 核对数量 ⏎" % (lot, mhd or "—")
        st = self.s.status(m)
        split = any("核对" in w for w in dm.get("warnings") or [])   # R19：码印得不规范、批次是程序拆出来的
        done = "这个产品已录齐（%s / %s），确实还有货就照录" % (
            S.fmt_qty(self.s.total(m)), S.fmt_qty(self.s.products[m]["soll"])) if st in ("done", "over") else ""
        if split:
            head, rest = "对照包装核对批次 %s" % lot, [done, note]   # 只留大字（用户定），不写拆的原因
        elif done:
            head, rest = done.split("，")[0], ["确实还有货就照录：" + step, note]
        else:
            head, rest = step, [note]
        detail = "；".join(x for x in rest if x)
        self._msg("warn" if split or done or note else "ok", head, detail)
        if not (split or done or note):
            self._beep(True)
        self.qty_e.focus_set(); self.qty_e.select_range(0, "end")

    def _pick_candidate(self, m, dm, note):
        """二维码批次有几种拆法（R21）：这个产品已录过其中恰好一个 → 自动用它；否则弹窗对照包装上的 Ch.-B. 选。"""
        cands = dm["candidates"]
        known = [c for c in cands if self.s.find_lot(m, c[0]) is not None]
        if len(known) == 1:
            return self._use_candidate(m, dm, known[0], note)
        self._msg("warn", "对照包装上的 Ch.-B. 选批次", note)
        win = tk.Toplevel(self); win.title("选批次"); win.transient(self); win.grab_set()
        ttk.Label(win, text="二维码里的批次有 %d 种读法，对照包装上的 Ch.-B. 选一个：" % len(cands),
                  font=("", 13), padding=8).pack(anchor="w")
        lb = tk.Listbox(win, font=("", 16), width=30, height=len(cands))
        for lot, _ in cands:
            lb.insert("end", lot)
        lb.pack(padx=8, pady=(0, 8)); lb.selection_set(0); lb.focus_set()
        done = []

        def pick(_=None):
            sel = lb.curselection()
            if not sel or done:
                return
            done.append(1)
            win.destroy()
            self._use_candidate(m, dm, cands[sel[0]], note, picked=True)

        def cancel(_=None):
            if done:
                return
            done.append(1)
            win.destroy()
            self._clear_form()
            self._msg("err", "没选批次，请重扫，或扫一维 PZN 条码再手敲批次和 MHD")
            self._focus_scan()
        lb.bind("<Return>", pick); lb.bind("<Double-1>", pick)
        win.bind("<Escape>", cancel); win.protocol("WM_DELETE_WINDOW", cancel)

    def _use_candidate(self, m, dm, cand, note, picked=False):
        """定下批次 / 序列号，再查同一盒重复扫，然后照常填表。自动认的照样黄色提醒核对；人选的不再提醒。"""
        dm = dict(dm, lot=cand[0], serial=cand[1], candidates=None,
                  warnings=[] if picked else ["批次是按已录批次认的，请对照包装核对"])
        dm["key"] = S.serial_key(dm["pzn"], dm["serial"])
        seen = self.s.find_serial(dm["key"])
        if seen:
            self._clear_form()
            self._msg("err", "这一盒扫过了（批次 %s）" % seen[1], "扫下一盒（%s）" % self.s.products[seen[0]]["name"])
            return self._focus_scan()
        self._fill_dm(m, dm, note)

    def _intercept(self, var, whole):
        """输入格里扫到了 PZN 或二维码：还原该格原有内容，按扫码处理。→ True 表示已拦截。"""
        hit = S.looks_like_dm(var.get()) or S.looks_like_scan(var.get(), whole=whole)
        if not hit:
            return False
        var.set(hit[0])
        self._handle_code(hit[1])
        return True

    def _on_lot(self):
        if self._intercept(self.lot_var, whole=True):
            return
        if self.cur is None:
            return self._msg("err", "先扫一件货")
        lot, err = self.s.check_lot(self.lot_var.get())
        if err:
            self._err(err)
            return self.lot_e.focus_set()
        i = self.s.find_lot(self.cur, lot)
        if i is not None and self.edit_idx is None:
            old = self.s.record(self.cur)["lots"][i]
            self.mhd_var.set(_mhd_txt(old["mhd"]))
            self._msg("info", "批次 %s 已录 %s 件，这次累加 → 输入这次的数量 ⏎" % (old["lot"], S.fmt_qty(old["qty"])))
            self.qty_e.focus_set(); self.qty_e.select_range(0, "end")
            return
        self.mhd_e.focus_set(); self.mhd_e.select_range(0, "end")

    def _on_mhd(self):
        if self._intercept(self.mhd_var, whole=False):
            return
        d, err = self.s.check_mhd(self.mhd_var.get())
        if err:
            self.mhd_hint.configure(text="")
            self._err(err)
            return self.mhd_e.focus_set()
        self.mhd_hint.configure(text=("= " + d.strftime("%d.%m.%Y")) if d else "没填 MHD")
        self.qty_e.focus_set(); self.qty_e.select_range(0, "end")

    def _commit(self):
        if self._intercept(self.qty_var, whole=False):
            return
        if self.cur is None:
            return self._msg("err", "先扫一件货")
        m, lot, mhd, qty = self.cur, self.lot_var.get(), self.mhd_var.get(), self.qty_var.get()
        new_lot = self.s.find_lot(m, lot) is None or self.edit_idx is not None
        if new_lot and not mhd.strip() and self.s.check_lot(lot)[1] is None:
            if not messagebox.askyesno("没填 MHD", "批次 %s 没填 MHD。\n包装上确实没有效期吗？" % lot.strip(), parent=self):
                return self.mhd_e.focus_set()
        if self.edit_idx is not None:
            text, err = self.s.edit(m, self.edit_idx, lot, mhd, qty)
        else:
            text, err = self.s.add(m, lot, mhd, qty, serial=self.pending_serial)
        if err:
            self._err(err)
            return
        self.edit_idx = None
        self._clear_form()
        self._after_change()
        st = self.s.status(m)
        if st == "over":
            self._msg("warn", "超过应收了（已录 %s / 应收 %s）" % (S.fmt_qty(self.s.total(m)), S.fmt_qty(self.s.products[m]["soll"])),
                      text + "；多的请核对")
        else:
            head = {"done": "已录齐 → 扫下一件", "partial": "还差 %s → 扫下一件" % S.fmt_qty(self.s.remaining(m))}
            self._msg("ok", head.get(st, "扫下一件"), text)
        if st != "over":
            self._beep(True)
        self._focus_scan()

    def _clear_form(self):
        for v in (self.lot_var, self.mhd_var, self.qty_var):
            v.set("")
        self.pending_serial = None
        self.mhd_hint.configure(text="")
        self.ok_btn.configure(text="确认 ⏎")

    # ---------------------------------------------------------------- 修改 / 删除 / 撤销
    def _selected_lot(self):
        sel = self.lots.selection()
        if self.cur is None or not sel:
            self._msg("err", "先在批次列表里点选一行")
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
        self._msg("info", "修改批次 %s → 改好后在数量格 ⏎ 保存" % l["lot"], "数量是这个批次的总数，不是加多少；Esc 取消")
        self.lot_e.focus_set(); self.lot_e.select_range(0, "end")

    def _cancel_edit(self):
        if self.edit_idx is not None:
            self.edit_idx = None
            self._clear_form()
            self._msg("info", "已取消修改")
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
            return self._msg("err", "先扫一件货")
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
            self._msg("info", "没有可以撤销的了", "只能撤销这次打开窗口以后的操作")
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

    def _tree_hint(self):
        """R22：单击左表的另一个产品 → 提示双击打开。_show_product 选中当前产品也会触发本事件，那时不提示。"""
        sel = self.tree.selection()
        if sel and sel[0] != self.cur:
            self._msg("info", "双击打开这个产品", "打开后可在 ② 改 / 删它已录的批次")

    def _search(self):
        ms = self.s.search(self.search_var.get())
        if self.s.vendor is None:
            return self._msg("err", "先在左上角选供应商")
        if not ms:
            return self._msg("warn", "当前供应商里没找到「%s」" % self.search_var.get().strip())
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
