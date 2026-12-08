# -*- coding: utf-8 -*-
"""
采购单导入脚本 v1.4（GUI 版）

功能：
- 读取「入库单」Excel
- 按业务规则映射到「采购单导入模板」Excel
- 图形界面选择源文件 / 模板 / 输出路径，后台线程执行，日志区实时输出

已锁定规则（与 v1.3 完全一致）：
1. 采购单号 = JR + 表头日期 YYYYMMDD，如 JR20261207
2. 采购日期 = 表头日期，Excel 显示 YYYY-MM-DD（横杠）
3. 批次号 = 表头日期 YYYYMMDD，如 20261207
4. 备注 = 数据来源 + 核对状态 + 源表备注，三段拼接，空值跳过
5. 仓库 = 原料库
6. 供应商货号 = 留空，不写物料编码
7. 规格型号 = 必填，源表为空则报错停止
8. 单位 = 只有 MATERIAL_RULES 里的 5 条物料写 "g"，其他物料留空
9. 数量换算 = 只有 MATERIAL_RULES 里的 5 条物料做 千克→克 ×1000，其他原样
10. 物料编码 = 只在脚本内部匹配规则，不写入模板任何列

修改指引（给 AI 或人看）：
- 业务规则改动 → 只改【顶部配置区】
- 物料换算规则 → 只改 MATERIAL_RULES
- 默认路径 → 只改【路径】区
- 数据处理逻辑 → run_import 及其调用的函数
- 界面 → ImportApp 类
"""

import json
import os
import re
import sys
import datetime as dt
import queue
import subprocess
import threading
from decimal import Decimal, ROUND_HALF_UP
from copy import copy
from pathlib import Path
from openpyxl import load_workbook

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

# 拖拽为可选功能：未安装 tkinterdnd2 或加载失败时自动降级为按钮选择
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except Exception:
    DND_FILES = None
    TkinterDnD = None
    HAS_DND = False

# 打包 exe（需保留拖拽功能时，PyInstaller 命令必须带 --collect-all tkinterdnd2）：
#   pip install tkinterdnd2 pyinstaller
#   pyinstaller --collect-all tkinterdnd2 -F deepseek_python_20261208_a056cd.py

# =============================================================
# 一、配置区
# =============================================================

# ---------- 默认路径（界面初始值，均可由用户重新选择） ----------
# 打包成 exe 后，配置和默认文件都放在 exe 同级目录
if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = Path(__file__).resolve().parent

# Windows 用微软雅黑，避免中文乱码/回退字体；其他平台用 Noto
if sys.platform.startswith("win"):
    UI_FONT_FAMILY = "Microsoft YaHei"
    LOG_FONT_FAMILY = "Microsoft YaHei"
else:
    UI_FONT_FAMILY = "Noto Sans CJK SC"
    LOG_FONT_FAMILY = "Noto Sans Mono CJK SC"
DEFAULT_SRC = BASE_DIR / "20261207_天朗入库单_第2版.xlsx"
DEFAULT_TPL = BASE_DIR / "采购单导入模板.xlsx"
DEFAULT_OUT = BASE_DIR / "入库单" / "采购单导入_天朗_20261207.xlsx"
CONFIG_FILE = BASE_DIR / "config.json"   # 记住上次选择的三个路径

# ---------- 通用配置 ----------
TARGET_SHEET = None                # None = 模板活动 sheet
DATA_START_ROW = 4                 # 模板数据从第 4 行开始写
DEFAULT_WAREHOUSE = "原料库"       # 仓库默认值
MAX_QTY_DECIMALS = 4               # 模板数量列最多小数位
MAX_KEEP_FILES = 3                 # 同类生成文件最多保留张数
DATE_FORMAT_EXCEL = "YYYY-MM-DD"   # 模板日期显示格式（横杠）

# ---------- 采购单号规则 ----------
PURCHASE_NO_PREFIX = "JR"          # 前缀
PURCHASE_NO_WITH_SEQ = False       # False: JR20261207；True: JR202612070001
PURCHASE_NO_SEQ_START = 1          # 流水起始号，仅 WITH_SEQ=True 时生效
SPLIT_BY_ROW_DOC_NO = False        # True: 按源表"单据编号"拆单并自动加流水

# ---------- 批次号规则 ----------
BATCH_NO_FORMAT = "%Y%m%d"         # 生成 20261207

# ---------- 物料规则表（只有这 5 条做 千克→克 换算，单位写 g） ----------
# 字段说明：
#   product_name  系统档案中的准确产品名称
#   spec          系统档案中的准确规格型号
#   src_unit      源表数量单位（仅描述，不写入模板）
#   dst_unit      导入系统的目标单位（写入模板 L 列）
#   factor        换算系数（目标数量 = 源数量 × factor）
#
# 不在表里的物料：不换算，单位留空，用源表物料名称和规格型号
MATERIAL_RULES = {
    "1004QT0033": {
        "product_name": "ACUFLEX RN",
        "spec": "1.2mm*15.6mm*C",
        "src_unit": "千克",
        "dst_unit": "g",
        "factor": Decimal("1000"),
    },
    "1004QT0038": {
        "product_name": "KREMPEL PSP3020",
        "spec": "0.4mm*15.8mm*C",
        "src_unit": "千克",
        "dst_unit": "g",
        "factor": Decimal("1000"),
    },
    "1004QT0001": {
        "product_name": "NOMEX 410",
        "spec": "0.76mm*6mm*C",
        "src_unit": "千克",
        "dst_unit": "g",
        "factor": Decimal("1000"),
    },
    "1004QT0032": {
        "product_name": "NOMEX-T410",
        "spec": "0.51mm*13.7mm*C",
        "src_unit": "千克",
        "dst_unit": "g",
        "factor": Decimal("1000"),
    },
    "1004QT0076": {
        "product_name": "NOMEX 410",
        "spec": "0.76mm*5.9mm*C",
        "src_unit": "千克",
        "dst_unit": "g",
        "factor": Decimal("1000"),
    },
}

# =============================================================
# 二、工具函数
# =============================================================

def norm(v):
    """单元格值规范化：None→''，去全角空格，去首尾空白"""
    if v is None:
        return ""
    return str(v).replace("　", " ").strip()


def find_header_row(ws, required):
    """在前 100 行查找包含所有指定列名的表头行"""
    for r in range(1, min(ws.max_row, 100) + 1):
        vals = {norm(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)}
        if all(req in vals for req in required):
            return r
    raise ValueError(f"找不到表头行，需包含: {required}")


def build_col_map(ws, header_row):
    """构建 {表头名: 列号} 映射"""
    m = {}
    for c in range(1, ws.max_column + 1):
        h = norm(ws.cell(header_row, c).value)
        if h and h not in m:
            m[h] = c
    return m


def get_val(ws, col_map, row, header):
    """按表头名取指定行的值"""
    c = col_map.get(header)
    return ws.cell(row, c).value if c else None


def extract_supplier(text):
    """从 '供应商：xxx 发货仓库：yyy' 中提取供应商名称"""
    s = norm(text)
    if "供应商" not in s:
        return ""
    s = s.split("供应商", 1)[1]
    s = re.sub(r"^[：:\s]+", "", s)
    s = re.split(r"发货仓库|仓库", s)[0].strip()
    return s


def extract_doc_no(text):
    """从 '单据编号：xxx' 中提取单据编号"""
    s = norm(text)
    m = re.search(r"单据编号[：:]\s*([^\s]+)", s)
    return m.group(1).strip() if m else ""


def extract_date(v):
    """从文本中提取日期，支持 2026/12/7 或 2026-12-07"""
    s = norm(v)
    m = re.search(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", s)
    if not m:
        return None
    y, mo, d = map(int, m.groups())
    return dt.date(y, mo, d)


def to_num(v):
    """单元格值转数值，支持字符串数字"""
    if v is None or norm(v) == "":
        return None
    if isinstance(v, (int, float)):
        return v
    s = norm(v).replace(",", "")
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return v


def copy_style(src_cell, dst_cell):
    """复制单元格样式"""
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.border = copy(src_cell.border)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.number_format = src_cell.number_format
        dst_cell.protection = copy(src_cell.protection)
        dst_cell.alignment = copy(src_cell.alignment)


def build_purchase_no(purchase_date, seq=None):
    """生成采购单号：JR + YYYYMMDD [+ 4位流水]"""
    base = f"{PURCHASE_NO_PREFIX}{purchase_date.strftime('%Y%m%d')}"
    if seq is not None:
        return f"{base}{seq:04d}"
    return base


def build_batch_no(purchase_date):
    """生成批次号：YYYYMMDD"""
    return purchase_date.strftime(BATCH_NO_FORMAT)


def convert_qty(qty, material_code, rule, log=None):
    """
    数量换算：
    - 按 rule['factor'] 换算
    - 结果最多保留 MAX_QTY_DECIMALS 位小数（四舍五入，超位警告）
    - 整数返回 int，非整数返回 float
    """
    log = log or print
    d = Decimal(str(qty)) * rule["factor"]
    quant = Decimal("1").scaleb(-MAX_QTY_DECIMALS)
    rounded = d.quantize(quant, rounding=ROUND_HALF_UP)

    if rounded != d:
        log(f"[警告] 物料 {material_code} 换算后数量 {d} 超过 {MAX_QTY_DECIMALS} 位小数，已四舍五入为 {rounded}")

    if rounded == rounded.to_integral_value():
        return int(rounded)
    return float(rounded)


# =============================================================
# 三、主流程
# =============================================================

def cleanup_old_files(out_dir, log_func, keep=MAX_KEEP_FILES):
    """按修改时间清理同类生成文件，只保留最近 keep 张。"""
    files = [p for p in Path(out_dir).glob("采购单导入_天朗_*.xlsx") if p.is_file()]
    files.sort(key=lambda p: p.stat().st_mtime)
    while len(files) > keep:
        old = files.pop(0)
        try:
            old.unlink()
            log_func(f"已清理旧文件：{old.name}（保留最近 {keep} 张）")
        except OSError as e:
            log_func(f"[警告] 清理旧文件失败：{old.name}：{e}")


def run_import(src_path, tpl_path, out_path, log_func=print):
    """
    读取源入库单，映射写入采购单模板。

    参数：
        src_path  源入库单 Excel 路径
        tpl_path  采购单模板 Excel 路径
        out_path  生成文件保存路径（父目录不存在会自动创建）
        log_func  日志回调，接收字符串

    返回：
        (实际生成的文件路径, 写入的数据行数)
    """
    src_path = Path(src_path)
    tpl_path = Path(tpl_path)
    out_path = Path(out_path)

    # ---------- 0. 创建输出目录（以用户选择的路径所在目录为准） ----------
    out_dir = out_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    # ---------- 1. 读取源表基础信息 ----------
    src_wb = load_workbook(src_path, data_only=True)
    src_ws = src_wb.active

    src_header_row = find_header_row(src_ws, ["物料名称", "入库数量"])
    src_cols = build_col_map(src_ws, src_header_row)

    purchase_date = extract_date(src_ws["A1"].value) or extract_date(src_ws["A7"].value)
    if purchase_date is None:
        raise ValueError("无法从源表 A1/A7 提取日期，请检查入库单表头")

    supplier = extract_supplier(src_ws["A2"].value)
    if not supplier:
        raise ValueError("无法从源表 A2 提取供应商名称")

    title_doc_no = extract_doc_no(src_ws["A3"].value) or extract_doc_no(src_ws["A1"].value)

    base_purchase_no = build_purchase_no(purchase_date)
    batch_no = build_batch_no(purchase_date)
    doc_no_to_purchase_no = {}  # 拆单模式用

    # ---------- 2. 逐行解析源表 ----------
    rows = []

    for r in range(src_header_row + 1, src_ws.max_row + 1):
        first = norm(src_ws.cell(r, 1).value)
        if "合计" in first:
            continue

        material_code = norm(get_val(src_ws, src_cols, r, "物料编码"))
        material_name = norm(get_val(src_ws, src_cols, r, "物料名称"))
        spec_src = norm(get_val(src_ws, src_cols, r, "规格型号"))
        qty = to_num(get_val(src_ws, src_cols, r, "入库数量"))

        if not material_name or qty in (None, ""):
            continue

        rule = MATERIAL_RULES.get(material_code)

        if rule:
            # 已配置：千克→克换算，单位写 "g"，以规则表为准
            product_name = rule["product_name"]
            spec_rule = norm(rule.get("spec"))
            if spec_rule:
                spec = spec_rule
                if spec_src and spec_src != spec_rule:
                    log_func(f"[警告] 第{r}行 物料 {material_code} 源表规格={spec_src}，规则表={spec_rule}，以规则表为准")
            elif spec_src:
                spec = spec_src
            else:
                raise ValueError(f"第{r}行 物料 {material_code} 规格型号为空，禁止导入")
            converted_qty = convert_qty(qty, material_code, rule, log_func)
            dst_unit = rule["dst_unit"]
        else:
            # 未配置：不换算，用源表数据，单位留空
            product_name = material_name
            if not spec_src:
                raise ValueError(f"第{r}行 物料 {material_code} 规格型号为空，禁止导入")
            spec = spec_src
            converted_qty = qty
            dst_unit = None

        row_doc_no = norm(get_val(src_ws, src_cols, r, "单据编号")) or title_doc_no

        # 采购单号
        if SPLIT_BY_ROW_DOC_NO:
            key = row_doc_no or "NO_DOC_NO"
            if key not in doc_no_to_purchase_no:
                seq = len(doc_no_to_purchase_no) + 1
                doc_no_to_purchase_no[key] = build_purchase_no(purchase_date, seq)
            purchase_no = doc_no_to_purchase_no[key]
        elif PURCHASE_NO_WITH_SEQ:
            purchase_no = build_purchase_no(purchase_date, PURCHASE_NO_SEQ_START)
        else:
            purchase_no = base_purchase_no

        # 备注：数据来源 + 核对状态 + 源表备注，三段拼接，空值跳过
        data_source = norm(get_val(src_ws, src_cols, r, "数据来源"))
        check_status = norm(get_val(src_ws, src_cols, r, "核对状态"))
        orig_remark = norm(get_val(src_ws, src_cols, r, "备注"))

        remark_parts = []
        if data_source:
            remark_parts.append(data_source)
        if check_status:
            remark_parts.append(check_status)
        if orig_remark:
            remark_parts.append(orig_remark)

        rows.append({
            "采购单号": purchase_no,
            "供应商名称": supplier,
            "采购日期": purchase_date,
            "收货日期": None,
            "收货地址": None,
            "计划付款日期": None,
            "产品名称": product_name,
            "供应商货号": None,             # 不写物料编码
            "规格型号": spec,
            "批次号": batch_no,
            "总数量": converted_qty,
            "单位": dst_unit,               # 未配置物料为 None，即留空
            "单价": 0,
            "已收数量": converted_qty,
            "已付款": 0,
            "付款账户": None,
            "付款日期": None,
            "仓库": DEFAULT_WAREHOUSE,
            "备注": ";".join(remark_parts) or None,
        })

    if not rows:
        raise ValueError("源表没有读到有效数据行")

    log_func(f"[读取] 源表有效明细 {len(rows)} 行")

    # ---------- 3. 写入模板 ----------
    tpl_wb = load_workbook(tpl_path)
    tpl_ws = tpl_wb[TARGET_SHEET] if TARGET_SHEET else tpl_wb.active

    # 保证输出只有一个 sheet
    for name in list(tpl_wb.sheetnames):
        if name != tpl_ws.title:
            del tpl_wb[name]

    tpl_header_row = find_header_row(tpl_ws, ["采购单号", "供应商名称"])
    tpl_cols = build_col_map(tpl_ws, tpl_header_row)

    # 清空数据区（保留第 1-3 行说明和表头）
    for r in range(DATA_START_ROW, tpl_ws.max_row + 1):
        for c in range(1, tpl_ws.max_column + 1):
            tpl_ws.cell(r, c).value = None

    # 行数不足时复制第 4 行样式
    need_last = DATA_START_ROW + len(rows) - 1
    if need_last > tpl_ws.max_row:
        style_src_row = DATA_START_ROW
        for r in range(tpl_ws.max_row + 1, need_last + 1):
            for c in range(1, tpl_ws.max_column + 1):
                copy_style(tpl_ws.cell(style_src_row, c), tpl_ws.cell(r, c))

    # 逐行写入，按表头名定位列
    for i, rd in enumerate(rows):
        r = DATA_START_ROW + i
        for header, val in rd.items():
            c = tpl_cols.get(header)
            if not c:
                continue
            cell = tpl_ws.cell(r, c)
            cell.value = val

            if header in ("采购日期", "收货日期", "计划付款日期", "付款日期") and isinstance(val, dt.date):
                cell.number_format = DATE_FORMAT_EXCEL
            elif header in ("总数量", "已收数量"):
                cell.number_format = "0.########"
            elif header in ("单价", "已付款"):
                cell.number_format = "0.00"

    # 文件名：源表日期_生成时刻，避免固定名覆盖
    final_name = (f"采购单导入_天朗_{purchase_date.strftime('%Y%m%d')}"
                  f"_{dt.datetime.now().strftime('%H%M%S')}.xlsx")
    final_path = out_dir / final_name

    tpl_wb.save(final_path)
    log_func(f"已生成：{final_name}")
    log_func(f"[完成] 输出文件：{final_path}")
    log_func(f"[统计] 写入 {len(rows)} 行")
    log_func(f"[统计] 采购单号：{sorted(set(x['采购单号'] for x in rows))}")

    # 生成后清理同类旧文件，只保留最近 MAX_KEEP_FILES 张
    cleanup_old_files(out_dir, log_func)
    return final_path, len(rows)


# =============================================================
# 四、图形界面
# =============================================================

class ImportApp:
    """tkinter 窗口：选择源/模板/输出路径，后台线程执行导入，日志实时显示。"""

    def __init__(self, root):
        self.root = root
        self.log_queue = queue.Queue()
        self.worker = None
        self.last_output = None

        root.title("采购单导入工具")
        root.geometry("780x600")
        root.minsize(640, 460)
        self._setup_style()
        # 只有根窗口由 TkinterDnD.Tk 创建时才有拖拽方法
        self.dnd_enabled = hasattr(root, "drop_target_register")

        # 读取上次保存的路径；没有配置或读取失败时用默认逻辑
        cfg = self._load_config()
        if cfg is not None:
            src_val = str(cfg.get("src", ""))
            tpl_val = str(cfg.get("tpl", ""))
            out_val = str(cfg.get("out", ""))
        else:
            # 源/模板文件存在才填，否则留空；输出为保存目标，始终填默认路径
            src_val = str(DEFAULT_SRC) if DEFAULT_SRC.exists() else ""
            tpl_val = str(DEFAULT_TPL) if DEFAULT_TPL.exists() else ""
            out_val = str(DEFAULT_OUT)

        self.src_var = tk.StringVar(value=src_val)
        self.tpl_var = tk.StringVar(value=tpl_val)
        self.out_var = tk.StringVar(value=out_val)

        # 用户改路径（点击或拖拽）后自动保存；初始化期间不保存
        self._settings_ready = False
        self.src_var.trace_add("write", self._on_path_changed)
        self.tpl_var.trace_add("write", self._on_path_changed)
        self.out_var.trace_add("write", self._on_path_changed)

        self._build()
        self._settings_ready = True
        if not self.dnd_enabled:
            self._append("[提示] 拖拽功能不可用，请使用选择按钮")
        self.root.after(100, self._poll_log)

    # ---------- 路径记忆 ----------
    def _load_config(self):
        """读取上次保存的路径；文件不存在或解析失败返回 None。"""
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            return cfg if isinstance(cfg, dict) else None
        except Exception:
            return None

    def _save_config(self):
        """把三个路径写入配置文件，失败不影响使用。"""
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump({
                    "src": self.src_var.get(),
                    "tpl": self.tpl_var.get(),
                    "out": self.out_var.get(),
                }, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _on_path_changed(self, *_):
        if self._settings_ready:
            self._save_config()

    # ---------- 字体与主题 ----------
    def _setup_style(self):
        """统一中文字体与字号，避免默认 nimbus 字体和中文回退发虚。"""
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        base = (UI_FONT_FAMILY, 11)
        style.configure(".", font=base)
        style.configure("TLabel", font=base, padding=(0, 3))
        style.configure("TButton", font=base, padding=(12, 5))
        style.configure("TEntry", font=base, padding=4)
        style.configure("Hint.TLabel", font=(UI_FONT_FAMILY, 9), foreground="#666666")

    # ---------- 布局 ----------
    def _build(self):
        root = self.root
        root.columnconfigure(0, weight=1)
        root.rowconfigure(0, weight=1)

        frm = ttk.Frame(root, padding=12)
        frm.grid(row=0, column=0, sticky="nsew")
        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(7, weight=1)

        specs = [
            ("源入库单", self.src_var, "选择文件", self._choose_src,
             "可点击选择，也可直接把 .xlsx 文件拖到这里", self._on_drop_src),
            ("采购单模板", self.tpl_var, "选择文件", self._choose_tpl,
             "可点击选择，也可直接把 .xlsx 文件拖到这里", self._on_drop_tpl),
            ("生成文件保存到", self.out_var, "选择保存位置", self._choose_out,
             "可点击选择，也可拖入 .xlsx 文件或文件夹", self._on_drop_out),
        ]
        for i, (label, var, btn_text, cmd, hint, on_drop) in enumerate(specs):
            r = i * 2
            ttk.Label(frm, text=label, anchor="w").grid(
                row=r, column=0, sticky="w", pady=(6, 0))
            entry = ttk.Entry(frm, textvariable=var)
            entry.grid(row=r, column=1, sticky="ew", padx=8, pady=(6, 0))
            ttk.Button(frm, text=btn_text, command=cmd).grid(
                row=r, column=2, sticky="e", pady=(6, 0))
            ttk.Label(frm, text=hint, style="Hint.TLabel", anchor="w").grid(
                row=r + 1, column=1, columnspan=2, sticky="w", padx=8, pady=(0, 2))
            self._register_drop(entry, on_drop)

        btn_row = ttk.Frame(frm)
        btn_row.grid(row=6, column=0, columnspan=3, sticky="w", pady=(10, 6))
        self.start_btn = ttk.Button(btn_row, text="开始生成", command=self._start)
        self.start_btn.pack(side="left")
        self.open_file_btn = ttk.Button(
            btn_row, text="打开生成文件", command=self._open_output_file, state="disabled")
        self.open_file_btn.pack(side="left", padx=(10, 0))
        self.open_dir_btn = ttk.Button(
            btn_row, text="打开所在文件夹", command=self._open_output_dir, state="disabled")
        self.open_dir_btn.pack(side="left", padx=(10, 0))

        self.log_text = scrolledtext.ScrolledText(
            frm, height=12, wrap="word", state="disabled",
            font=(LOG_FONT_FAMILY, 10))
        self.log_text.grid(row=7, column=0, columnspan=3, sticky="nsew")
        self.log_text.tag_config("link", foreground="#1a6dcc", underline=True)
        self.log_text.tag_bind("link", "<Button-1>", lambda e: self._open_output_file())

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(frm, textvariable=self.status_var, anchor="w").grid(
            row=8, column=0, columnspan=3, sticky="ew", pady=(6, 0))

    # ---------- 文件选择 ----------
    def _choose_src(self):
        p = filedialog.askopenfilename(
            title="选择源入库单",
            filetypes=[("Excel 文件", "*.xlsx")],
            initialdir=self._initial_dir(self.src_var, DEFAULT_SRC),
        )
        if p:
            self.src_var.set(p)

    def _choose_tpl(self):
        p = filedialog.askopenfilename(
            title="选择采购单模板",
            filetypes=[("Excel 文件", "*.xlsx")],
            initialdir=self._initial_dir(self.tpl_var, DEFAULT_TPL),
        )
        if p:
            self.tpl_var.set(p)

    def _choose_out(self):
        cur = self.out_var.get().strip()
        p = filedialog.asksaveasfilename(
            title="选择保存位置",
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
            initialdir=str(Path(cur).parent) if cur else str(DEFAULT_OUT.parent),
            initialfile=Path(cur).name if cur else DEFAULT_OUT.name,
        )
        if p:
            self.out_var.set(p)

    @staticmethod
    def _initial_dir(var, default_path):
        cur = var.get().strip()
        return str(Path(cur).parent) if cur else str(default_path.parent)

    # ---------- 拖拽（可选功能，不可用时自动跳过） ----------
    def _register_drop(self, widget, handler):
        if not self.dnd_enabled:
            return
        widget.drop_target_register(DND_FILES)
        widget.dnd_bind("<<Drop>>", handler)

    def _drop_paths(self, event):
        """解析拖放的 Tcl 列表（路径含空格时会被花括号包裹）。"""
        try:
            return list(self.root.tk.splitlist(event.data))
        except Exception:
            return [str(event.data).strip("{}")]

    def _on_drop_src(self, event):
        self._drop_single_file(event, self.src_var, "源文件")

    def _on_drop_tpl(self, event):
        self._drop_single_file(event, self.tpl_var, "模板文件")

    def _drop_single_file(self, event, var, label):
        paths = self._drop_paths(event)
        if not paths:
            return
        if len(paths) > 1:
            self._append("[提示] 已忽略其余文件")
        p = Path(paths[0])
        if not p.is_file() or p.suffix.lower() != ".xlsx":
            messagebox.showwarning("提示", "只支持 .xlsx 文件")
            return
        var.set(str(p))
        self._append(f"已载入{label}：{p.name}")

    def _on_drop_out(self, event):
        paths = self._drop_paths(event)
        if not paths:
            return
        if len(paths) > 1:
            self._append("[提示] 已忽略其余文件")
        p = Path(paths[0])
        if p.is_dir():
            name = Path(self.out_var.get().strip()).name or DEFAULT_OUT.name
            p = p / name
        elif p.suffix.lower() != ".xlsx":
            messagebox.showwarning("提示", "只支持 .xlsx 文件")
            return
        self.out_var.set(str(p))
        self._append(f"已载入输出路径：{p}")

    # ---------- 开始 ----------
    def _start(self):
        src = self.src_var.get().strip()
        tpl = self.tpl_var.get().strip()
        out = self.out_var.get().strip()

        if not src:
            messagebox.showwarning("提示", "请选择源入库单文件")
            return
        if not tpl:
            messagebox.showwarning("提示", "请选择采购单模板文件")
            return
        if not out:
            messagebox.showwarning("提示", "请选择生成文件保存位置")
            return
        if not Path(src).exists():
            messagebox.showerror("错误", f"源入库单不存在：\n{src}")
            return
        if not Path(tpl).exists():
            messagebox.showerror("错误", f"采购单模板不存在：\n{tpl}")
            return

        self._clear_log()
        self.start_btn.config(state="disabled")
        self.open_file_btn.config(state="disabled")
        self.open_dir_btn.config(state="disabled")
        self.status_var.set("正在生成…")

        self.worker = threading.Thread(
            target=self._run_worker, args=(src, tpl, out), daemon=True)
        self.worker.start()

    def _run_worker(self, src, tpl, out):
        """后台线程：只做计算和往队列放消息，不直接操作 Tk 控件。"""
        try:
            final_path, count = run_import(src, tpl, out, self._log)
            self.log_queue.put(("done", str(final_path), count))
        except Exception as e:
            self.log_queue.put(("error", str(e)))

    # ---------- 日志（线程安全：仅入队） ----------
    def _log(self, msg):
        self.log_queue.put(msg)

    def _poll_log(self):
        """主线程定时消费队列，更新界面，保证所有 Tk 操作在主线程。"""
        try:
            while True:
                item = self.log_queue.get_nowait()
                if isinstance(item, tuple):
                    if item[0] == "done":
                        self._on_success(item[1], item[2])
                    elif item[0] == "error":
                        self._on_error(item[1])
                else:
                    self._append(item)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_log)

    def _append(self, msg):
        self.log_text.config(state="normal")
        self.log_text.insert("end", msg + "\n")
        self.log_text.config(state="disabled")
        self.log_text.see("end")

    def _clear_log(self):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")

    # ---------- 结束回调（主线程） ----------
    def _on_success(self, out, count):
        self.last_output = Path(out)
        self.start_btn.config(state="normal")
        if self.last_output.exists():
            self.open_file_btn.config(state="normal")
            self.open_dir_btn.config(state="normal")
            self._append_link(self.last_output)
        self.status_var.set("完成")
        messagebox.showinfo("生成成功", f"已生成 {count} 行：\n{self.last_output}")

    def _on_error(self, msg):
        self.start_btn.config(state="normal")
        self.status_var.set("失败")
        self._append(f"[错误] {msg}")
        messagebox.showerror("生成失败", msg)

    def _append_link(self, path):
        """在日志区插入可点击的蓝色链接。"""
        self.log_text.config(state="normal")
        self.log_text.insert("end", f"点击打开生成文件：{path.name}\n", "link")
        self.log_text.config(state="disabled")
        self.log_text.see("end")

    def _open_output_file(self):
        if not self.last_output or not self.last_output.exists():
            return
        try:
            self._system_open(self.last_output)
        except Exception:
            messagebox.showerror("打开失败", "未找到可打开 xlsx 的程序，请使用打开所在文件夹")

    def _open_output_dir(self):
        if not self.last_output or not self.last_output.parent.exists():
            return
        try:
            self._system_open(self.last_output.parent)
        except Exception:
            messagebox.showerror("打开失败", "无法打开所在文件夹")

    @staticmethod
    def _system_open(path):
        # Windows 用 os.startfile；Linux 等平台没有该方法，退回系统默认打开
        if hasattr(os, "startfile"):
            os.startfile(str(path))
        else:
            subprocess.Popen(["xdg-open", str(path)])


def main():
    # 有 tkinterdnd2 就用其根窗口以启用拖拽；创建失败则退回普通 Tk
    root = None
    if HAS_DND:
        try:
            root = TkinterDnD.Tk()
        except Exception:
            root = None
    if root is None:
        root = tk.Tk()
    ImportApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()