#!/usr/bin/env python3
"""VO 拉单工具 · 图形界面（给办公室员工，零命令行）。

打包成 Windows exe 后双击运行：选文件 → 点按钮 → 出结果。
阶段一：选 ERP + 完整天猫导出 → 生成「拣货表+面单」打印给仓库（面单按货聚合，ISSUES: [拣货面单] R）。
阶段二：选 销售ERP + 仓库返回文件(有货/无货) + 出库数据 → 生成 系统履约单号/发货表/账单/出库。
两阶段在界面上各自独立输入，互不依赖；阶段二无需天猫数据。
阶段一之后有「面单排序」：天猫下载的面单 PDF 按拣货表+面单顺序重排合并。
另有「货代合并」「箱单」「入库批次」「退货入库」四个标签页，与拉单两阶段互不相干，各自独立使用。
"""
import os
import re
import sys
import threading
import traceback
import subprocess
from datetime import date

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from tkinter import font as tkfont

# 让 PyInstaller 单文件运行时也能 import 同目录模块
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
# 仓库根也进 path：箱单在隔壁 packing_list/ 包里
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import build_excel  # noqa: E402
import stage2       # noqa: E402
import sort_labels  # noqa: E402
from packing_list import packing_list  # noqa: E402
from lot_entry import lot_entry  # noqa: E402
from lot_entry import lot_scan_gui  # noqa: E402
from return_intake import return_intake  # noqa: E402
from return_intake import return_scan_gui  # noqa: E402

EXCEL_TYPES = [("Excel / CSV", "*.xlsx *.xls *.csv"), ("所有文件", "*.*")]
PDF_TYPES = [("PDF", "*.pdf"), ("所有文件", "*.*")]

if getattr(sys, "frozen", False):           # 打包后
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))


def open_folder(path):
    """跨平台打开文件夹。目录不存在则先创建(默认输出目录首次运行前尚不存在)。"""
    try:
        os.makedirs(path, exist_ok=True)
        if sys.platform.startswith("win"):
            os.startfile(path)              # noqa: P204
        elif sys.platform == "darwin":
            subprocess.run(["open", path])
        else:
            subprocess.run(["xdg-open", path])
    except Exception:
        pass


class App:
    def __init__(self, root):
        self.root = root
        root.title("VO 拉单工具")
        # 基础尺寸按 DPI 缩放(Windows 高分屏控件放大后固定像素窗口会装不下)，并封顶不超屏
        scale = 1.0
        try:
            dpi = root.winfo_fpixels("1i")
            if dpi and dpi > 96:
                scale = dpi / 96.0
        except tk.TclError:
            pass
        w, h = int(1180 * scale), int(820 * scale)
        w = min(w, root.winfo_screenwidth() - 40)
        # 底边留够 任务栏+标题栏 的空间(随 DPI 放大)，保证窗口整体落在工作区内，
        # 否则 Windows 上标签页底部的操作行(含「打开输出文件夹」)会被任务栏遮住
        h = min(h, root.winfo_screenheight() - int(140 * scale))
        root.geometry(f"{w}x{h}")
        root.minsize(min(1000, w), min(700, h))

        self.erp = tk.StringVar()          # 阶段一 ERP
        self.full = tk.StringVar()         # 阶段一 完整天猫导出
        self.po = tk.StringVar()           # 阶段一 采购单导出(选填，补货预判清单采购参考)
        self.lim_vo = tk.StringVar()       # 阶段一 VO 当日处理单数(留空=全部；ISSUES: [拣货面单] N)
        self.lim_gw = tk.StringVar()       # 阶段一 GW 当日处理单数
        self.erp2 = tk.StringVar()         # 阶段二 销售 ERP(与阶段一独立)
        # 默认按日期结构化归档：output/YYYYMMDD(运行当天)，免操作员每次手动改
        # 统一用英文 output/，与 CLI/build 默认一致(消除中英文分裂)
        self.outdir = tk.StringVar(
            value=os.path.join(BASE_DIR, "output", date.today().strftime("%Y%m%d")))
        self.shipped = tk.StringVar()      # 有货入口
        self.nogoods = tk.StringVar()      # 无货勾选入口
        self.picking = tk.StringVar()
        self.cancel_list = tk.StringVar()  # 取消订单清单(生成取消出库单)
        self.forwarder = tk.StringVar()    # 货代合并：N 份发货表
        self.shipdate = tk.StringVar(value=date.today().strftime("%Y%m%d"))
        self.mmdd = tk.StringVar(value=date.today().strftime("%m%d"))
        self._buttons = []

        # 箱单标签：SO 导出 → 箱单半成品
        self.pl_so = tk.StringVar()            # sale.order 导出(一份，可含多张 SO)
        self.pl_spare = tk.StringVar(value="2")  # 每 SKU 预留空行

        self.lot = tk.StringVar()              # 入库批次：Odoo 入库单导出 或 填好的录入表

        # 退货入库（ISSUES: [退货入库] B）：离线，三步各一个按钮
        self.ri_exports = tk.StringVar()       # 天猫异常拦截订单导出(可多份)
        self.ri_start = tk.StringVar()         # 起始汇总号
        self.ri_with_sheet = tk.BooleanVar(value=False)   # 另出 Excel 点货表(后备，[退货入库] C)
        self.ri_summary = tk.StringVar()       # ① 出的 汇总N.xlsx → 扫码点货
        self.ri_fallback = tk.BooleanVar(value=False)     # 显示 Excel 点货表后备区
        self.ri_sheets = tk.StringVar()        # 填好的点货表(可多份)
        self.ri_picking = tk.StringVar()       # Odoo 入库单导出

        self.sl_xlsx = tk.StringVar()          # 面单排序：阶段一产出的拣货表+面单
        self.sl_pdfs = tk.StringVar()          # 面单排序：天猫下载的面单 PDF(多份)

        self._build_ui()

    # ---------- UI ----------
    LABEL_W = 13   # 标签列统一宽度，左侧对齐

    def _file_row(self, parent, label, var, optional=False, multi=False, types=EXCEL_TYPES):
        fr = ttk.Frame(parent)
        fr.pack(fill="x", pady=4)
        ttk.Label(fr, text=label, width=self.LABEL_W, anchor="e",
                  style="Field.TLabel").pack(side="left")
        ttk.Entry(fr, textvariable=var).pack(side="left", fill="x", expand=True, padx=6)
        pick = self._pick_files if multi else self._pick_file
        ttk.Button(fr, text="选择…", width=7,
                   command=lambda: pick(var, types)).pack(side="left")
        tag = "选填" if optional else "必选"
        ttk.Label(fr, text=tag, width=4, font=("", 9),
                  foreground="#9aa0a6" if optional else "#2563eb").pack(side="left", padx=(4, 0))

    def _hint(self, parent, text):
        ttk.Label(parent, text=text, style="Hint.TLabel", wraplength=860,
                  justify="left").pack(anchor="w", padx=(self.LABEL_W * 7, 0), pady=(0, 4))

    def _action_row(self, parent, text, command, open_btn=True, **pack):
        """页内底部操作行：动作按钮靠左，「打开输出文件夹」靠右并排。
        放进各标签页(而非窗口最底), 避免 Windows 任务栏遮挡最底部控件。
        一页有几步按钮时只给最后一个带「打开输出文件夹」(open_btn)。"""
        row = ttk.Frame(parent)
        row.pack(fill="x", **pack)
        b = ttk.Button(row, text=text, style="Action.TButton", command=command)
        b.pack(side="left")
        if open_btn:
            ttk.Button(row, text="📂 打开输出文件夹",
                       command=lambda: open_folder(self.outdir.get())).pack(side="right")
        self._buttons.append(b)

    def _section(self, parent, title):
        """统一外观的区块：带标题、内边距的 LabelFrame。"""
        lf = ttk.LabelFrame(parent, text=title, style="Card.TLabelframe", padding=12)
        lf.pack(fill="x", padx=12, pady=(8, 0))
        return lf

    def _init_styles(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")          # clam 下配色稳定生效(含 Windows)
        except tk.TclError:
            pass
        # 字号层级：区块标题 14 粗 > 字段标签 11 > 灰提示 9；按钮 11 粗(强调色)
        style.configure("Action.TButton",
                        font=("", 11, "bold"), padding=(18, 8),
                        foreground="white", background="#2563eb", borderwidth=0)
        style.map("Action.TButton",
                  background=[("active", "#1d4ed8"), ("disabled", "#b6c2d6")])
        style.configure("Card.TLabelframe.Label", font=("", 14, "bold"),
                        foreground="#111827")
        style.configure("Field.TLabel", font=("", 11), foreground="#111827")
        style.configure("Hint.TLabel", font=("", 9), foreground="#6b7280")
        style.configure("TNotebook.Tab", font=("", 11), padding=(14, 7))

    def _build_ui(self):
        self._init_styles()

        # ① 共用输出目录(各标签页都写到这里)，固定在顶部
        common = self._section(self.root, "① 输出目录（共用）")
        fr = ttk.Frame(common); fr.pack(fill="x", pady=4)
        ttk.Label(fr, text="输出目录:", width=self.LABEL_W, anchor="e",
                  style="Field.TLabel").pack(side="left")
        ttk.Entry(fr, textvariable=self.outdir).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(fr, text="选择…", width=7, command=self._pick_dir).pack(side="left")
        ttk.Label(fr, text="", width=4).pack(side="left", padx=(4, 0))

        # 左右分隔：左=分阶段标签页 / 右=运行日志，日志常驻可见、可拖宽
        pw = ttk.PanedWindow(self.root, orient="horizontal")
        pw.pack(fill="both", expand=True, padx=12, pady=(8, 0))
        nb = ttk.Notebook(pw)
        logfr = ttk.LabelFrame(pw, text="运行日志", style="Card.TLabelframe", padding=6)
        pw.add(nb, weight=3)
        pw.add(logfr, weight=2)

        self.log = scrolledtext.ScrolledText(
            logfr, width=28, state="disabled", wrap="word",
            font=tkfont.nametofont("TkFixedFont"),
            background="white", foreground="#1f2937", insertbackground="#1f2937")
        self.log.pack(fill="both", expand=True)

        # 阶段一标签页(自带 ERP + 天猫输入，与阶段二完全独立)
        t1 = ttk.Frame(nb, padding=14); nb.add(t1, text="  阶段一 · 打印给仓库  ")
        self._file_row(t1, "ERP 导出:", self.erp, multi=True)
        self._file_row(t1, "完整天猫导出:", self.full)
        self._file_row(t1, "采购单导出:", self.po, optional=True)
        self._hint(t1, "ERP 导出可多选(VO/GW 各一份)。完整天猫导出必传。"
                       "采购单导出选填——无补货需求则跳过。")
        frl = ttk.Frame(t1); frl.pack(fill="x", pady=4)
        ttk.Label(frl, text="当日处理单数:", width=self.LABEL_W, anchor="e",
                  style="Field.TLabel").pack(side="left")
        ttk.Label(frl, text="VO", style="Field.TLabel").pack(side="left", padx=(6, 2))
        ttk.Entry(frl, textvariable=self.lim_vo, width=7).pack(side="left")
        ttk.Label(frl, text="单    GW", style="Field.TLabel").pack(side="left", padx=(4, 2))
        ttk.Entry(frl, textvariable=self.lim_gw, width=7).pack(side="left")
        ttk.Label(frl, text="单", style="Field.TLabel").pack(side="left", padx=(4, 0))
        ttk.Label(frl, text="选填", width=4, font=("", 9),
                  foreground="#9aa0a6").pack(side="right", padx=(4, 0))
        self._hint(t1, "留空 = 全部。填了只把面单生成时间最早的 N 单排进 拣货表+面单 / 扫码清单 / LP清单；"
                       "新订单获单清单、回传ERP上传表、补货预判清单仍按全部订单出。")
        ttk.Label(t1, style="Hint.TLabel", justify="left", wraplength=520,
                  text="点「开始生成」自动生成：拣货表+面单 / LP清单(每 100 个一段，复制去天猫下载面单) / "
                       "新订单获单清单 / 回传ERP上传表。"
                       "若填了采购单导出，再多一张补货预判清单。\n"
                       "面单按货排列：同一种货(套件归基础品)的单连在一起，当天件数多的货先打包，"
                       "组内多件单在前、老单在前，多品订单在最后。").pack(anchor="w", pady=(6, 10))
        self._action_row(t1, "▶  开始生成", self._run_stage1)

        # 面单排序标签(ISSUES: [拣货面单] L)：阶段一出表 → 去天猫按 LP 下载面单 → 这里排好再打印
        t1b = ttk.Frame(nb, padding=14); nb.add(t1b, text="  面单排序  ")
        self._file_row(t1b, "拣货表+面单:", self.sl_xlsx)
        self._file_row(t1b, "面单 PDF:", self.sl_pdfs, multi=True, types=PDF_TYPES)
        self._hint(t1b, "拣货表+面单 选阶段一产出的那份；面单 PDF 选天猫下载的全部文件(可多选，每份最多 100 页)。")
        ttk.Label(t1b, style="Hint.TLabel", justify="left", wraplength=520,
                  text="按拣货表『面单』页的顺序重排，合并成一份 PDF，直接打印。"
                       "运单 ≥3 张的货，在这组运单下面多一页分隔页(印货号和品名)。"
                       "两边对不上(缺面单、多面单、同一单两页、同一份 PDF 选了两次)就不出文件，"
                       "日志里列出是哪几单。").pack(anchor="w", pady=(6, 10))
        self._action_row(t1b, "▶  排序合并", self._run_sort_labels)

        # 阶段二标签页(自带销售 ERP 输入，无需天猫，与阶段一完全独立)
        t2 = ttk.Frame(nb, padding=14); nb.add(t2, text="  阶段二 · 仓库返回后  ")
        self._file_row(t2, "销售ERP导出:", self.erp2, multi=True)
        self._hint(t2, "销售ERP导出可多选(VO/GW 各一份)。账单上传所需信息已在 ERP 里，无需额外文件。")
        self._file_row(t2, "有货订单清单:", self.shipped, optional=True, multi=True)
        self._file_row(t2, "无货勾选返回:", self.nogoods, optional=True, multi=True)
        self._hint(t2, "两者填其一即可(都填以有货为准)：有货订单清单=仓库已发货的单号；无货勾选返回=仓库标了缺货的文件。")
        self._file_row(t2, "出库原始数据:", self.picking, optional=True, multi=True)
        self._hint(t2, "选 ERP 导出的出库单文件(可多选)，程序自动筛出本次发货的，合并成一份(不分店)。")
        self._file_row(t2, "取消订单清单:", self.cancel_list, optional=True, multi=True)
        self._hint(t2, "选填。传阶段一产出的『取消订单清单』(回传天猫后把后到的取消单补录进去)，"
                       "配上面『出库原始数据』→ 多产出一张『取消出库单』(运单号统一写『订单取消』、"
                       "合并不分店)，供你在 ERP 里筛出批量取消。不影响其余四张产出。")
        fr2 = ttk.Frame(t2); fr2.pack(fill="x", pady=4)
        ttk.Label(fr2, text="日期(MMDD):", width=self.LABEL_W, anchor="e",
                  style="Field.TLabel").pack(side="left")
        ttk.Entry(fr2, textvariable=self.mmdd, width=10).pack(side="left", padx=6)
        ttk.Label(fr2, text="发货日期(YYYYMMDD):",
                  style="Field.TLabel").pack(side="left", padx=(16, 0))
        ttk.Entry(fr2, textvariable=self.shipdate, width=12).pack(side="left", padx=6)
        self._hint(t2, "生成：系统履约单号 / 发货表 / 账单上传 / 出库单。"
                       "四张各自独立，缺哪份数据就跳过哪张，不影响其他。")
        self._action_row(t2, "▶  开始生成", self._run_stage2, pady=(10, 0))

        # 货代合并标签页
        t3 = ttk.Frame(nb, padding=14); nb.add(t3, text="  货代合并  ")
        self._file_row(t3, "发货表(可多份):", self.forwarder, multi=True)
        fr3 = ttk.Frame(t3); fr3.pack(fill="x", pady=4)
        ttk.Label(fr3, text="发货日期(YYYYMMDD):", width=self.LABEL_W, anchor="e",
                  style="Field.TLabel").pack(side="left")
        ttk.Entry(fr3, textvariable=self.shipdate, width=12).pack(side="left", padx=6)
        self._hint(t3, "把当天各店、各次生成的『发货表』都选进来，合并去重成一张给货代核对的清单。"
                       "发货日期与阶段二填的一致。")
        self._action_row(t3, "▶  合并发货表", self._run_forwarder, pady=(10, 0))

        # 箱单标签页(SO 导出 → 箱单半成品，机器可知的列填好、现场才知道的留空)
        t4 = ttk.Frame(nb, padding=14); nb.add(t4, text="  箱单  ")
        self._file_row(t4, "SO/出库单导出:", self.pl_so)
        self._hint(t4, "选 ERP 导出的 sale.order 行明细，或出库单(stock.picking)用『箱单』导出模板导出的文件——"
                       "后者会自动带出批次号和保质期，ERP 预留不足的产品数量标黄。"
                       "要几张单合并成一张箱单，就一次性导到同一份文件里，脚本自动分单。")
        fr4 = ttk.Frame(t4); fr4.pack(fill="x", pady=4)
        ttk.Label(fr4, text="每SKU预留空行:", width=self.LABEL_W, anchor="e",
                  style="Field.TLabel").pack(side="left")
        ttk.Entry(fr4, textvariable=self.pl_spare, width=10).pack(side="left", padx=6)
        self._hint(t4, "每个 SKU 底下多留几行空行，供仓库拆批次号/保质期(默认 2)。")
        self._action_row(t4, "▶  生成箱单", self._run_packing_list, pady=(10, 0))

        # 入库批次标签(ISSUES: [入库批次] R8)：同一个入口两用，脚本按文件内容自动分流
        t5 = ttk.Frame(nb, padding=14); nb.add(t5, text="  入库批次  ")
        self._file_row(t5, "入库单/录入表:", self.lot)
        self._hint(t5, "两种文件都选这里，程序自动认：")
        ttk.Label(t5, style="Hint.TLabel", justify="left", wraplength=520,
                  text="① Odoo 入库单导出(Inventory → Transfers，用存好的导出模板) → 生成录入表 Lot_Entry，"
                       "打印去对货、手写批次/MHD，再照抄进这张表。\n"
                       "② 填好的 Lot_Entry 录入表 → 生成 Lot_Import(导回 Odoo) + Lot_Check(核对清单)。"
                       "核对清单里标红的产品不进导入表，导入前先看一眼。").pack(anchor="w", pady=(6, 10))
        self._action_row(t5, "▶  开始生成", self._run_lot_entry)
        # 扫码录入(ISSUES: [入库批次] R11)：不打印、不抄写，选 Odoo 入库单导出 → 扫码录 → 直接出导入表
        ttk.Label(t5, style="Hint.TLabel", justify="left", wraplength=520,
                  text="或者不打印：上面选 Odoo 入库单导出 → 扫码录入。选供应商后扫 PZN 条码或处方药二维码，"
                       "在电脑上直接录批次 / MHD / 数量，录完直接生成 Lot_Import + Lot_Check。"
                       "每一步自动保存，死机或关掉后再打开同一份导出可以接着录。").pack(anchor="w", pady=(16, 6))
        self._action_row(t5, "▶  扫码录入", self._run_lot_scan, open_btn=False)

        # 退货入库标签(ISSUES: [退货入库] B / C)：天猫退货包裹 → 汇总表 + credit → 扫码点货(窗口里出 PO、批次)，全程不连 Odoo
        t6 = ttk.Frame(nb, padding=14); nb.add(t6, text="  退货入库  ")
        self._file_row(t6, "退货订单导出:", self.ri_exports, multi=True)
        fr6 = ttk.Frame(t6); fr6.pack(fill="x", pady=4)
        ttk.Label(fr6, text="起始汇总号:", width=self.LABEL_W, anchor="e",
                  style="Field.TLabel").pack(side="left")
        ttk.Entry(fr6, textvariable=self.ri_start, width=10).pack(side="left", padx=6)
        ttk.Label(fr6, text="必填", width=4, font=("", 9), foreground="#2563eb").pack(side="right", padx=(4, 0))
        self._hint(t6, "① 天猫后台「异常拦截」按退货申请批次导出的订单明细(VoAbnormalOrderExport，可多份)。"
                       "同一大包为一批，依次编号 汇总N、N+1…；起始号自己确认 Odoo 里还没用过。")
        self._action_row(t6, "①  汇总表 + Credit", self._run_ri_sheet, open_btn=False, pady=(4, 10))
        self._file_row(t6, "汇总表:", self.ri_summary)
        self._hint(t6, "② 选 ① 出的 汇总N.xlsx(跑完 ① 自动填好) → 扫码点货：扫面单 LP 码，再扫包裹里的产品、录批次 / MHD / 数量。"
                       "点完在窗口里点「出 PO + 差异清单」；PO 在 Odoo 确认、导出入库单后，回窗口点「出批次导入表…」。"
                       "每一步自动保存，关掉再打开同一张汇总表可以接着点。")
        self._action_row(t6, "②  扫码点货", self._run_ri_scan, pady=(4, 10))
        # 后备(用户 12-19 定保留)：扫码枪坏了时走 Excel 点货表手填，平时收起
        ttk.Checkbutton(t6, text="扫码枪坏了？显示 Excel 点货表手填(后备)", variable=self.ri_fallback,
                        command=self._ri_toggle_fallback).pack(anchor="w", pady=(10, 0))
        fb = self.ri_fb_frame = ttk.Frame(t6)
        ttk.Checkbutton(fb, text="① 时同时出 Excel 点货表", variable=self.ri_with_sheet).pack(anchor="w", pady=(4, 4))
        self._file_row(fb, "填好的点货表:", self.ri_sheets, multi=True)
        self._hint(fb, "仓库填好的 点货表_汇总N.xlsx(可多份) → 差异清单 + PO 导入表。")
        self._action_row(fb, "差异清单 + PO", self._run_ri_po, open_btn=False, pady=(4, 10))
        self._file_row(fb, "入库单导出:", self.ri_picking)
        self._hint(fb, "PO 在 Odoo 确认后导出它的入库单(入库批次同一导出模板)，配上面的点货表 → 批次导入表。")
        self._action_row(fb, "批次导入表", self._run_ri_lot, pady=(4, 0))

    # ---------- helpers ----------
    def _pick_file(self, var, types=EXCEL_TYPES):
        p = filedialog.askopenfilename(filetypes=types)
        if p:
            var.set(p)

    def _pick_files(self, var, types=EXCEL_TYPES):
        ps = filedialog.askopenfilenames(filetypes=types)
        if ps:
            var.set("; ".join(ps))

    def _pick_dir(self):
        p = filedialog.askdirectory()
        if p:
            self.outdir.set(p)

    def _write(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _set_busy(self, busy):
        for b in self._buttons:
            b.configure(state="disabled" if busy else "normal")

    def _bg(self, work):
        """后台线程执行 work()，结果/异常通过 root.after 回主线程。"""
        self._set_busy(True)

        def task():
            try:
                lines = work()
                self.root.after(0, lambda: self._done(lines))
            except BaseException as e:  # noqa: BLE001
                # 刻意兜 BaseException 而非 Exception：子脚本图省事写 raise SystemExit(msg)
                # 时，SystemExit 不是 Exception，会逃出本线程 → _set_busy(False) 不执行 →
                # 界面永久卡「运行中」。这是最后一道网，各脚本仍应优先抛 ValueError。
                tb = traceback.format_exc()
                self.root.after(0, lambda e=e, tb=tb: self._fail(e, tb))
        threading.Thread(target=task, daemon=True).start()

    def _done(self, lines):
        for ln in lines:
            self._write(ln)
        self._write("✅ 完成\n")
        self._set_busy(False)

    def _fail(self, e, tb):
        # SystemExit(None) 等空消息异常 str() 为空串，弹窗会空白 → 回退到类型名
        msg = str(e) or f"{type(e).__name__}（脚本异常退出，详见日志）"
        self._write("❌ 出错：" + msg)
        self._write(tb)
        self._set_busy(False)
        messagebox.showerror("出错", msg)

    # ---------- actions ----------
    def _erp_list(self):
        return [p.strip() for p in self.erp.get().split(";") if p.strip()]

    def _run_stage1(self):
        if not self.erp.get() or not self.full.get():
            messagebox.showwarning("缺少文件", "请先选择 ERP 导出 和 完整天猫导出")
            return
        limits = {}
        for ch, var in (("VO", self.lim_vo), ("GW", self.lim_gw)):
            v = var.get().strip()
            if not v:
                continue
            if not v.isdigit():
                messagebox.showwarning("处理单数有误", f"{ch} 处理单数请填非负整数，或留空表示全部")
                return
            limits[ch] = int(v)
        self._write("【阶段一】分流 + 生成拣货表+面单 / 新订单获单清单 / 回传ERP销售上传表…")
        if limits:
            self._write("  当日处理单数上限: " + " / ".join(f"{k} {v} 单" for k, v in limits.items()))
        erp = self._erp_list()
        full = self.full.get() or None

        def work():
            log, _ = build_excel.build(erp, full, outdir=self.outdir.get(),
                                       po_path=self.po.get().strip() or None,
                                       limits=limits, face_order="sku")
            return log
        self._bg(work)

    def _run_sort_labels(self):
        xlsx = self.sl_xlsx.get().strip()
        pdfs = [p.strip() for p in self.sl_pdfs.get().split(";") if p.strip()]
        if not xlsx or not pdfs:
            messagebox.showwarning("缺少文件", "请先选择 拣货表+面单 和 天猫下载的面单 PDF")
            return
        self._write("【面单排序】按拣货表+面单顺序重排面单 PDF…")
        outdir = self.outdir.get()

        def work():
            try:
                _, lines = sort_labels.run(xlsx, pdfs, outdir)
            except sort_labels.MismatchError as e:
                # 拣货表选错时缺单可能上百条：全文进日志，弹窗只放前几条
                head = str(e).splitlines()
                short = "\n".join(head[:6]) + (f"\n…共 {len(head) - 1} 条，详见日志" if len(head) > 6 else "")
                if len(short) > 1500 or len(head) > 6:
                    short = short[:1500]
                    self.root.after(0, lambda m=str(e): self._write(m))
                raise ValueError(short) from None
            return lines
        self._bg(work)

    def _run_stage2(self):
        if not self.erp2.get():
            messagebox.showwarning("缺少文件", "请先选择 销售ERP导出")
            return
        # 仅取消模式(取消订单清单+出库原始数据)可不填有货/无货；否则二选一
        cancel_only = (self.cancel_list.get() and self.picking.get()
                       and not self.shipped.get() and not self.nogoods.get())
        if not cancel_only and not self.shipped.get() and not self.nogoods.get():
            messagebox.showwarning("缺少文件",
                                   "请选择『有货订单清单』或『无货勾选返回』(二选一)；"
                                   "或只填『取消订单清单』+『出库原始数据』单独生成取消出库单")
            return
        if not self.mmdd.get().strip():
            messagebox.showwarning("缺少日期", "请填写日期 MMDD（如 0611）")
            return
        self._write("【阶段二】生成 系统履约单号 / 发货表 / 账单上传 / 出库单…")
        picking = [p.strip() for p in self.picking.get().split(";") if p.strip()] or None
        shipdate = self.shipdate.get().strip() or None
        erp = [p.strip() for p in self.erp2.get().split(";") if p.strip()]
        shipped = [p.strip() for p in self.shipped.get().split(";") if p.strip()] or None
        nogoods = [p.strip() for p in self.nogoods.get().split(";") if p.strip()] or None
        cancel = [p.strip() for p in self.cancel_list.get().split(";") if p.strip()] or None

        def work():
            return stage2.run(self.mmdd.get().strip(), erp, shipped, nogoods,
                              outdir=self.outdir.get(),
                              picking=picking, shipdate=shipdate, cancel_list=cancel)
        self._bg(work)

    def _run_forwarder(self):
        files = [p.strip() for p in self.forwarder.get().split(";") if p.strip()]
        if not files:
            messagebox.showwarning("缺少文件", "请选择当天的『发货表』(可多份)")
            return
        self._write("【货代合并】合并当天发货表 → 货代清单…")
        shipdate = self.shipdate.get().strip() or None
        outdir = self.outdir.get()

        def work():
            p, n, conf, warns, rp, rn = stage2.build_forwarder(files, outdir, shipdate)
            lines = [f"货代合并发货表 已生成: {p}  ({n} 单)",
                     f"天猫回执(系统履约单号) 已生成: {rp}  ({rn} 单)"]
            for w in warns:
                lines.append(w)
            for ref, old, new in conf:
                lines.append(f"⚠ 运单冲突 {ref}: {old} vs {new}(已保留先出现的)")
            return lines
        self._bg(work)

    # ---------- 箱单 ----------
    def _run_packing_list(self):
        path = self.pl_so.get().strip()
        if not path:
            messagebox.showwarning("缺少文件", "请先选择 ERP 导出的 SO 或出库单文件")
            return
        try:
            spare = int(self.pl_spare.get().strip() or 2)
        except ValueError:
            messagebox.showwarning("预留空行填错", "『每SKU预留空行』要填整数，如 2")
            return
        if spare < 0:
            messagebox.showwarning("预留空行填错", "『每SKU预留空行』不能是负数")
            return
        self._write("【箱单】读 SO/出库单导出 → 生成箱单半成品…")
        outdir = self.outdir.get()

        def work():
            out, lines = packing_list.run(path, outdir, spare)
            return [f"箱单已生成: {out}"] + lines
        self._bg(work)

    # ---------- 入库批次 ----------
    def _run_lot_entry(self):
        path = self.lot.get().strip()
        if not path:
            messagebox.showwarning("缺少文件", "请先选择 Odoo 入库单导出，或填好的 Lot_Entry 录入表")
            return
        self._write("【入库批次】读文件，自动判断：入库单导出 → 录入表 / 录入表 → 导入表 + 核对清单…")
        outdir = self.outdir.get()

        def work():
            os.makedirs(outdir, exist_ok=True)
            try:
                kind, files, summary = lot_entry.run(path, dest=outdir)
            except lot_entry.InputError as e:   # 脚本的报错是英文(兼顾独立启动器的控制台)，补一句中文
                raise ValueError("文件内容不对——既不是可用的 Odoo 入库单导出，也不是录入表。\n" + str(e))
            lines = ["模式: " + ("入库单导出 → 录入表" if kind == "entry"
                                 else "录入表 → 导入表 + 核对清单")]
            lines += summary.splitlines()
            lines += ["已生成: " + f for f in files]
            # 只看日志末尾的「✅ 完成」容易直接去导入：有 ERROR 就弹窗点明去看核对清单
            errors = sum(1 for ln in summary.splitlines() if ln.lstrip().startswith("ERROR"))
            if errors:
                self.root.after(0, lambda: messagebox.showwarning(
                    "有产品没进导入表",
                    f"{errors} 处错误，相关产品没写进导入表。\n"
                    "请打开 Lot_Check 核对清单看红色行，改好录入表后再生成一次。"))
            return lines
        self._bg(work)

    def _run_lot_scan(self):
        path = self.lot.get().strip()
        if not path:
            messagebox.showwarning("缺少文件", "请先在上面选择 Odoo 入库单导出")
            return
        outdir = self.outdir.get()
        os.makedirs(outdir, exist_ok=True)
        self._write("【扫码录入】打开 " + os.path.basename(path))
        lot_scan_gui.open_scan(self.root, path, outdir,
                               on_export=lambda lines: [self._write(ln) for ln in lines])

    # ---------- 退货入库 ----------
    def _ri_call(self, fn, *args):
        """退货入库各步：护栏停下 / 输入不对 → ValueError(弹窗)；成功 → 日志行 + 产出路径。
        点货表没填时问题可能几十行：全文进日志，弹窗只放前几条(同面单排序)。"""
        try:
            files, lines = fn(*args)
        except (return_intake.StopError, return_intake.InputError) as e:
            msg = ("停下，没有出表：" if isinstance(e, return_intake.StopError) else "") + str(e)
            head = msg.splitlines()
            if len(head) > 8:
                self.root.after(0, lambda m=msg: self._write(m))
                msg = "\n".join(head[:8]) + f"\n…共 {len(head) - 1} 条，全部见运行日志"
            raise ValueError(msg) from None
        return lines + ["已生成: " + f for f in files]

    def _run_ri_sheet(self):
        exports = [p.strip() for p in self.ri_exports.get().split(";") if p.strip()]
        start = self.ri_start.get().strip()
        if not exports:
            messagebox.showwarning("缺少文件", "请先选择天猫异常拦截订单导出(VoAbnormalOrderExport)")
            return
        if not start.isdigit() or int(start) <= 0:
            messagebox.showwarning("起始汇总号", "请填起始汇总号(正整数，如 139)")
            return
        with_sheet = self.ri_with_sheet.get()
        self._write("【退货入库 ①】读退货订单导出 → 汇总表 + Credit 导入表%s…" % (" + 点货表" if with_sheet else ""))
        outdir = self.outdir.get()

        def sheet(*a):
            files, lines = return_intake.cmd_sheet(*a)
            summ = [f for f in files if re.fullmatch(r"汇总\d+\.xlsx", os.path.basename(f))]
            if summ:                                   # 扫码点货的输入顺手填好(几批时先填第一批)
                self.root.after(0, lambda: self.ri_summary.set(summ[0]))
                if len(summ) > 1:
                    lines.append("共 %d 批：扫码点货先填了第一批，其余批次点完后在「汇总表」里换" % len(summ))
            return files, lines
        self._bg(lambda: self._ri_call(sheet, exports, int(start), outdir, None, with_sheet))

    def _ri_toggle_fallback(self):
        if self.ri_fallback.get():
            self.ri_fb_frame.pack(fill="x")
        else:
            self.ri_fb_frame.pack_forget()

    def _run_ri_scan(self):
        path = self.ri_summary.get().strip()
        if not path:
            messagebox.showwarning("缺少文件", "请先选 ① 出的 汇总N.xlsx")
            return
        outdir = self.outdir.get()
        os.makedirs(outdir, exist_ok=True)
        self._write("【扫码点货】打开 " + os.path.basename(path))
        return_scan_gui.open_scan(self.root, path, outdir,
                                  on_export=lambda lines: [self._write(ln) for ln in lines])

    def _run_ri_po(self):
        sheets = [p.strip() for p in self.ri_sheets.get().split(";") if p.strip()]
        if not sheets:
            messagebox.showwarning("缺少文件", "请先选择仓库填好的点货表")
            return
        self._write("【退货入库 ②】读点货表 → 差异清单 + PO 导入表…")
        outdir = self.outdir.get()
        self._bg(lambda: self._ri_call(return_intake.cmd_po, sheets, outdir))

    def _run_ri_lot(self):
        sheets = [p.strip() for p in self.ri_sheets.get().split(";") if p.strip()]
        picking = self.ri_picking.get().strip()
        if not picking or not sheets:
            messagebox.showwarning("缺少文件", "请选择 Odoo 入库单导出，以及上面『填好的点货表』")
            return
        self._write("【退货入库 ③】入库单导出 + 点货表 → Lot_Import + Lot_Check…")
        outdir = self.outdir.get()
        self._bg(lambda: self._ri_call(return_intake.cmd_lot, picking, sheets, outdir))


def _enable_dpi_awareness():
    """Windows 高分屏防模糊：进程声明 DPI 感知，避免被位图拉伸糊化。
    必须在创建任何 Tk 窗口之前调用。"""
    if not sys.platform.startswith("win"):
        return
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)    # System DPI aware (Win 8.1+)
    except Exception:
        try:
            from ctypes import windll
            windll.user32.SetProcessDPIAware()     # Vista+ 回落
        except Exception:
            pass


def _apply_dpi_scaling(root):
    """按实际 DPI 放大 Tk 字体/控件，避免 DPI 感知后界面整体偏小。"""
    if not sys.platform.startswith("win"):
        return
    try:
        dpi = root.winfo_fpixels("1i")             # 每英寸像素(DPI感知后反映真实缩放)
        if dpi and dpi > 0:
            root.tk.call("tk", "scaling", dpi / 72.0)
    except Exception:
        pass


def main():
    _enable_dpi_awareness()
    root = tk.Tk()
    _apply_dpi_scaling(root)
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
