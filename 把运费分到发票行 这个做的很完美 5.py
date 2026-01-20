import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import Optional, List
import pandas as pd

EXCEL_MAX_ROWS = 1_048_576

# =========================
# 读文件
# =========================
def read_table(path: str) -> pd.DataFrame:
    ext = os.path.splitext(path)[1].lower()
    if ext in [".xlsx", ".xlsm", ".xltx", ".xltm", ".xls"]:
        return pd.read_excel(path, engine="openpyxl")
    elif ext == ".csv":
        try:
            return pd.read_csv(path, encoding="utf-8-sig")
        except Exception:
            return pd.read_csv(path, encoding="gbk")
    else:
        raise ValueError(f"不支持的文件类型: {ext}（仅支持 xlsx/xlsm/xls/csv）")

def safe_float(series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").fillna(0.0)

def pick_col(cols, preferred, fallback=""):
    """大小写不敏感匹配"""
    if not cols:
        return fallback
    s = set(cols)
    lower_map = {str(c).lower(): c for c in cols}
    for p in preferred:
        if p in s:
            return p
        pl = str(p).lower()
        if pl in lower_map:
            return lower_map[pl]
    return cols[0] if cols else fallback

def norm_key(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip()
    s = s.replace("nan", "")
    s = s.str.replace(r"\.0$", "", regex=True)
    return s

def parse_values_list(s: str) -> List[str]:
    if s is None:
        return []
    s = str(s).strip()
    if not s:
        return []
    # 支持逗号/中文逗号/分号/换行分隔
    parts = []
    for chunk in s.replace("，", ",").replace(";", ",").split(","):
        chunk = chunk.strip()
        if chunk:
            parts.append(chunk)
    return parts

# =========================
# 时间解析（支持 Period/Year: 003.2026）
# + 支持月份偏移（发票表 +N个月 -> 财年期间）
# =========================
def to_time_key(series: pd.Series, granularity: str, offset_months: int = 0) -> pd.Series:
    """
    - 发票表：标准日期时间
    - 费用表：003.2026 / 03.2026 / 3.2026（也支持 003/2026, 003-2026），解释为 2026-03
    """
    s0 = series.copy()
    s = s0.astype(str).str.strip()

    ext = s.str.extract(r"^\s*(\d{1,3})[./-](\d{4})\s*$")
    m = pd.to_numeric(ext[0], errors="coerce")
    y = pd.to_numeric(ext[1], errors="coerce")

    valid_period = m.between(1, 12) & y.notna()
    period_ts = pd.to_datetime(
        dict(year=y.where(valid_period), month=m.where(valid_period), day=1),
        errors="coerce",
    )

    normal_ts = pd.to_datetime(s0, errors="coerce")
    ts = normal_ts.where(~valid_period, period_ts)

    if offset_months and offset_months != 0:
        ts = ts + pd.DateOffset(months=int(offset_months))

    if granularity == "raw":
        return ts
    if granularity == "date":
        return ts.dt.date
    if granularity == "month":
        return ts.dt.to_period("M").dt.to_timestamp()
    return ts

# =========================
# 按币种修正权重（可选）
# =========================
def build_weight_with_currency(
    inv: pd.DataFrame,
    weight_col: str,
    currency_col: str = "",
    fx_col: str = "",
    fx_value: Optional[float] = None,
    fx_currency: str = "USD",
    fx_mode: str = "mul",
) -> pd.Series:
    w = safe_float(inv[weight_col])

    if (not currency_col) or (currency_col not in inv.columns):
        return w

    cur = inv[currency_col].astype(str).str.strip().str.upper()
    mask = cur.eq(str(fx_currency).strip().upper())
    if not mask.any():
        return w

    mode = (fx_mode or "mul").strip().lower()
    mode = "div" if mode == "div" else "mul"

    # 固定汇率优先
    if fx_value is not None:
        if mode == "div":
            if fx_value == 0:
                return w
            w.loc[mask] = w.loc[mask] / fx_value
        else:
            w.loc[mask] = w.loc[mask] * fx_value
        return w

    # 汇率列
    if fx_col and (fx_col in inv.columns):
        fx = safe_float(inv[fx_col])
        if mode == "div":
            denom = fx.replace({0.0: pd.NA})
            w.loc[mask] = (w.loc[mask] / denom.loc[mask]).fillna(0.0)
        else:
            w.loc[mask] = w.loc[mask] * fx.loc[mask]
        return w

    return w

# =========================
# 费用表按类型筛选（支持多个值）
# =========================
def filter_by_type_multi(df: pd.DataFrame, type_col: str, type_vals_str: str) -> pd.DataFrame:
    if not type_col or type_col == "(不筛选)":
        return df.copy()
    vals = parse_values_list(type_vals_str)
    if not vals:
        return df.copy()
    ser = df[type_col].astype(str)
    return df[ser.isin([str(v) for v in vals])].copy()

# =========================
# 发票先按 订单+行项目 聚合：I money / N money / 权重
# =========================
def aggregate_invoice_by_order_item(
    df_inv_raw: pd.DataFrame,
    inv_order_col: str,
    inv_order_item_col: str,
    inv_time_col: str,
    inv_sku_col: str,
    inv_cust_col: str,
    i_money_col: str,
    n_money_col: str,
    weight_col: str,                # 用于仓储分摊的权重（默认 i_money）
    inv_month_offset: int,
    time_granularity: str,
    # 货币换算（可选）：只对 weight_col 做换算（若 weight_col 就是 i_money，等于给权重做换算）
    inv_currency_col: str = "",
    inv_fx_col: str = "",
    inv_fx_mode: str = "mul",
    inv_fx_value: Optional[float] = None,
) -> pd.DataFrame:
    inv = df_inv_raw.copy()

    for nm, col in [
        ("发票订单号列", inv_order_col),
        ("发票订单行项目列", inv_order_item_col),
        ("发票时间列", inv_time_col),
        ("发票SKU列", inv_sku_col),
        ("发票客户列", inv_cust_col),
        ("I money列", i_money_col),
        ("N money列", n_money_col),
        ("权重列", weight_col),
    ]:
        if not col or col not in inv.columns:
            raise ValueError(f"{nm} 不存在或未选择：{col or '(空)'}")

    inv["__sd"] = norm_key(inv[inv_order_col])
    inv["__sdi"] = norm_key(inv[inv_order_item_col])

    inv["__t"] = to_time_key(inv[inv_time_col], time_granularity, offset_months=inv_month_offset)
    inv["__m"] = norm_key(inv[inv_sku_col])
    inv["__c"] = norm_key(inv[inv_cust_col])

    inv["__i"] = safe_float(inv[i_money_col])
    inv["__n"] = safe_float(inv[n_money_col])

    # 只对“权重”做（可选）币种换算
    inv["__w_line"] = build_weight_with_currency(
        inv=inv,
        weight_col=weight_col,
        currency_col=inv_currency_col,
        fx_col=inv_fx_col,
        fx_value=inv_fx_value,
        fx_currency="USD",
        fx_mode=inv_fx_mode,
    )

    # 聚合：订单+行项目
    inv_agg = inv.groupby(["__sd", "__sdi"], as_index=False).agg(
        I_money=("__i", "sum"),
        N_money=("__n", "sum"),
        __w=("__w_line", "sum"),

        # 为仓储分摊保留（取first；若同订单行项目跨多月/多SKU会有信息丢失）
        __t=("__t", "first"),
        __m=("__m", "first"),
        __c=("__c", "first"),
    )

    return inv_agg

# =========================
# 物流费：按订单+行项目直接汇总后贴到发票聚合表
# =========================
def allocate_freight_by_order_item(
    df_cost: pd.DataFrame,
    df_inv_agg: pd.DataFrame,
    cost_order_col: str,
    cost_order_item_col: str,
    cost_amount_col: str,
    sign_flip: bool = False,
) -> pd.Series:
    cost = df_cost.copy()
    inv = df_inv_agg.copy()

    for nm, col in [
        ("费用订单号列", cost_order_col),
        ("费用订单行项目列", cost_order_item_col),
        ("费用金额列", cost_amount_col),
    ]:
        if not col or col not in cost.columns:
            raise ValueError(f"{nm} 不存在或未选择：{col or '(空)'}")

    cost["__sd"] = norm_key(cost[cost_order_col])
    cost["__sdi"] = norm_key(cost[cost_order_item_col])

    amt = safe_float(cost[cost_amount_col])
    if sign_flip:
        amt = -amt
    cost["__amt"] = amt

    grp = cost.groupby(["__sd", "__sdi"], as_index=False).agg(__freight=("__amt", "sum"))
    out = inv.merge(grp, on=["__sd", "__sdi"], how="left")
    return out["__freight"].fillna(0.0)

# =========================
# 仓储费+短驳费：按 时间+SKU+客户 汇总费用，再按发票权重分摊
# =========================
def allocate_storage_by_time_sku_cust(
    df_cost: pd.DataFrame,
    df_inv_agg: pd.DataFrame,
    cost_time_col: str,
    cost_sku_col: str,
    cost_cust_col: str,
    cost_amount_col: str,
    inv_month_offset: int,
    time_granularity: str,
    zero_weight_strategy: str = "equal",   # equal / zero
) -> pd.Series:
    cost = df_cost.copy()
    inv = df_inv_agg.copy()

    for nm, col in [
        ("费用时间列", cost_time_col),
        ("费用SKU列", cost_sku_col),
        ("费用客户列", cost_cust_col),
        ("费用金额列", cost_amount_col),
    ]:
        if not col or col not in cost.columns:
            raise ValueError(f"{nm} 不存在或未选择：{col or '(空)'}")

    # cost keys
    cost["__t"] = to_time_key(cost[cost_time_col], time_granularity, offset_months=0)
    cost["__m"] = norm_key(cost[cost_sku_col])
    cost["__c"] = norm_key(cost[cost_cust_col])
    cost["__amt"] = safe_float(cost[cost_amount_col])

    # inv keys 已有 __t/__m/__c 和 __w
    if "__t" not in inv.columns or "__m" not in inv.columns or "__c" not in inv.columns or "__w" not in inv.columns:
        raise ValueError("发票聚合表缺少 __t/__m/__c/__w（请先完成发票聚合步骤）")

    keys = ["__t", "__m", "__c"]

    # 汇总费用
    grp_cost = cost.groupby(keys, as_index=False).agg(__storage=("__amt", "sum"))

    # 计算分摊比例
    inv_grp = inv.groupby(keys, as_index=False).agg(
        __w_sum=("__w", "sum"),
        __rows=("__w", "size"),
    )
    inv2 = inv.merge(inv_grp, on=keys, how="left")
    denom = inv2["__w_sum"].replace({0.0: pd.NA})
    inv2["__ratio"] = (inv2["__w"] / denom).fillna(0.0)

    out = inv2.merge(grp_cost, on=keys, how="left")
    out["__storage"] = out["__storage"].fillna(0.0)

    alloc = out["__storage"] * out["__ratio"]

    if zero_weight_strategy == "equal":
        mask = out["__w_sum"] == 0
        if mask.any():
            denom_rows = out.loc[mask, "__rows"].replace({0: pd.NA})
            alloc.loc[mask] = (out.loc[mask, "__storage"] / denom_rows).fillna(0.0)

    return alloc.fillna(0.0)

# =========================
# GUI
# =========================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("仅输出最终表：订单+行项目聚合（物流费按订单行项目；仓储+短驳按时间+SKU+客户分摊）")
        self.geometry("1200x780")

        self.df_cost = None
        self.df_inv = None
        self.path_cost = tk.StringVar()
        self.path_inv = tk.StringVar()

        self.freight_sign_flip = tk.BooleanVar(value=False)

        self._build_ui()

    def log(self, s: str):
        self.txt.insert("end", s + "\n")
        self.txt.see("end")
        self.update_idletasks()

    def _build_ui(self):
        frm_files = ttk.LabelFrame(self, text="1) 选择两张表（表1=费用表；表2=发票表 csv/excel）")
        frm_files.pack(fill="x", padx=10, pady=8)

        ttk.Label(frm_files, text="表1（费用表）:").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path_cost, width=90).grid(row=0, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_cost).grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(frm_files, text="表2（发票表）:").grid(row=1, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path_inv, width=90).grid(row=1, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_inv).grid(row=1, column=2, padx=6, pady=6)

        frm_files.columnconfigure(1, weight=1)

        self.frm_cfg = ttk.LabelFrame(self, text="2) 参数与字段映射（输出只生成最终表）")
        self.frm_cfg.pack(fill="both", expand=True, padx=10, pady=8)

        frm_bottom = ttk.Frame(self)
        frm_bottom.pack(fill="x", padx=10, pady=8)

        ttk.Button(frm_bottom, text="预览（head）", command=self.preview).pack(side="right", padx=6)
        ttk.Button(frm_bottom, text="运行并导出Excel...", command=self.run_and_export).pack(side="right", padx=6)

        self.txt = tk.Text(self, height=12)
        self.txt.pack(fill="both", expand=False, padx=10, pady=8)

        self._cfg_placeholder()

    def _cfg_placeholder(self):
        for w in self.frm_cfg.winfo_children():
            w.destroy()
        ttk.Label(self.frm_cfg, text="请先加载表1和表2。").pack(anchor="w", padx=10, pady=10)

    def load_cost(self):
        path = filedialog.askopenfilename(
            title="选择表1（费用表）",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xltx *.xltm *.xls"), ("CSV", "*.csv"), ("All", "*.*")]
        )
        if not path:
            return
        try:
            self.df_cost = read_table(path)
            self.path_cost.set(path)
            self.log(f"[OK] 已加载费用表：{os.path.basename(path)}  行={len(self.df_cost)} 列={len(self.df_cost.columns)}")
            self.refresh_sources()
        except Exception as e:
            messagebox.showerror("加载失败", str(e))

    def load_inv(self):
        path = filedialog.askopenfilename(
            title="选择表2（发票表）",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xltx *.xltm *.xls"), ("CSV", "*.csv"), ("All", "*.*")]
        )
        if not path:
            return
        try:
            self.df_inv = read_table(path)
            self.path_inv.set(path)
            self.log(f"[OK] 已加载发票表：{os.path.basename(path)}  行={len(self.df_inv)} 列={len(self.df_inv.columns)}")
            self.refresh_sources()
        except Exception as e:
            messagebox.showerror("加载失败", str(e))

    def refresh_sources(self):
        if self.df_cost is None or self.df_inv is None:
            return

        cols1 = list(self.df_cost.columns)
        cols2 = list(self.df_inv.columns)

        for w in self.frm_cfg.winfo_children():
            w.destroy()

        # ----- 费用类型筛选 -----
        frm_type = ttk.LabelFrame(self.frm_cfg, text="费用类型筛选（支持多个值：用逗号分隔）")
        frm_type.pack(fill="x", padx=8, pady=6)

        self.type_col = tk.StringVar(value=pick_col(cols1, ["Account Number", "Account", "G/L Account", "GL Account", "科目", "科目号"], "(不筛选)"))
        ttk.Label(frm_type, text="类型列（表1）:").grid(row=0, column=0, padx=6, pady=6, sticky="w")
        self.cb_type_col = ttk.Combobox(frm_type, textvariable=self.type_col, values=["(不筛选)"] + cols1, width=35, state="readonly")
        self.cb_type_col.grid(row=0, column=1, padx=6, pady=6, sticky="w")

        self.freight_type_vals = tk.StringVar(value="4017130")
        self.storage_type_vals = tk.StringVar(value="4017100")  # 仓储+短驳：把两个科目都填进来，例如 4017100,4017xxx
        ttk.Label(frm_type, text="物流费值(可多个):").grid(row=0, column=2, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_type, textvariable=self.freight_type_vals, width=30).grid(row=0, column=3, padx=6, pady=6, sticky="w")
        ttk.Label(frm_type, text="仓储+短驳费值(可多个):").grid(row=1, column=2, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_type, textvariable=self.storage_type_vals, width=30).grid(row=1, column=3, padx=6, pady=6, sticky="w")

        ttk.Checkbutton(frm_type, text="物流费金额取反(×-1)", variable=self.freight_sign_flip).grid(row=1, column=0, padx=6, pady=6, sticky="w", columnspan=2)

        # ----- 字段映射 -----
        frm_map = ttk.LabelFrame(self.frm_cfg, text="字段映射（预设按你截图：Period/Year、Product Sold、Customer、Amount...；ih_inv_date、material、ad_addr、so_nbr、so_line_number、i_money、n_money）")
        frm_map.pack(fill="x", padx=8, pady=6)

        # 费用表预设（按截图）
        self.cost_time = tk.StringVar(value=pick_col(cols1, ["Period/Year", "Posting Date", "Document Date", "日期", "期间"], cols1[0] if cols1 else ""))
        self.cost_sku  = tk.StringVar(value=pick_col(cols1, ["Product Sold", "Material", "SKU", "物料", "物料号"], cols1[0] if cols1 else ""))
        self.cost_cust = tk.StringVar(value=pick_col(cols1, ["Customer", "Ship-to", "Sold-to", "客户", "客户号"], cols1[0] if cols1 else ""))
        self.cost_amt  = tk.StringVar(value=pick_col(cols1, ["Amount in Company Code Currency", "Amount", "金额"], cols1[0] if cols1 else ""))

        self.cost_order = tk.StringVar(value=pick_col(cols1, ["Sales Order", "sales order", "Sales_document", "Sales Document", "Order", "订单号"], ""))
        self.cost_order_item = tk.StringVar(value=pick_col(cols1, ["Sales order item", "Sales Order Item", "Sales_Document_Item", "Item", "行项目"], ""))

        # 发票表预设（按截图）
        self.inv_time = tk.StringVar(value=pick_col(cols2, ["ih_inv_date", "Billing_Date", "invoice_date", "document_date"], cols2[0] if cols2 else ""))
        self.inv_sku  = tk.StringVar(value=pick_col(cols2, ["material", "Material", "sku"], cols2[0] if cols2 else ""))
        self.inv_cust = tk.StringVar(value=pick_col(cols2, ["ad_addr", "Sold_to_Party", "sold_to_party", "customer"], cols2[0] if cols2 else ""))

        self.inv_order = tk.StringVar(value=pick_col(cols2, ["so_nbr", "Sales_document", "sales_document"], ""))
        self.inv_order_item = tk.StringVar(value=pick_col(cols2, ["so_line_number", "Sales_Document_Item", "sales_document_item"], ""))

        self.i_money_col = tk.StringVar(value=pick_col(cols2, ["i_money", "I_money", "iMoney"], ""))
        self.n_money_col = tk.StringVar(value=pick_col(cols2, ["n_money", "N_money", "nMoney"], ""))

        # 权重列：默认用 i_money（也可改）
        self.weight_col = tk.StringVar(value=pick_col(cols2, ["i_money", "I_money", "iMoney"], ""))

        # 汇率可选（不填=不启用）
        self.inv_currency = tk.StringVar(value=pick_col(cols2, ["Document_Currency", "document_currency", "currency", "Currency", "CURR"], ""))
        self.inv_fx_value = tk.StringVar(value="")
        self.inv_fx_col   = tk.StringVar(value=pick_col(cols2, ["fx_rate", "exchange_rate", "ex_rate", "rate", "汇率"], ""))
        self.inv_fx_mode  = tk.StringVar(value="mul")

        # 参数
        self.time_gran = tk.StringVar(value="month")
        self.inv_month_offset = tk.StringVar(value="4")
        self.zero_strategy = tk.StringVar(value="equal")

        r = 0
        ttk.Label(frm_map, text="费用表 时间列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.cost_time, values=cols1, width=30, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_map, text="发票表 时间列:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.inv_time, values=cols2, width=30, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm_map, text="费用表 SKU列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.cost_sku, values=cols1, width=30, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_map, text="发票表 SKU列:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.inv_sku, values=cols2, width=30, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm_map, text="费用表 客户列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.cost_cust, values=cols1, width=30, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_map, text="发票表 客户列:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.inv_cust, values=cols2, width=30, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm_map, text="费用表 金额列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.cost_amt, values=cols1, width=30, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_map, text="发票表 权重列(用于仓储分摊):").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.weight_col, values=cols2, width=30, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm_map, text="费用表 订单号列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.cost_order, values=[""] + cols1, width=30, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_map, text="发票表 订单号列:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.inv_order, values=[""] + cols2, width=30, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm_map, text="费用表 订单行项目列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.cost_order_item, values=[""] + cols1, width=30, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_map, text="发票表 订单行项目列:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.inv_order_item, values=[""] + cols2, width=30, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm_map, text="I money列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.i_money_col, values=cols2, width=30, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_map, text="N money列:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.n_money_col, values=cols2, width=30, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm_map, text="发票时间偏移(月):").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_map, textvariable=self.inv_month_offset, width=10).grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_map, text="时间粒度:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.time_gran, values=["raw", "date", "month"], width=10, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm_map, text="权重和=0策略:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_map, textvariable=self.zero_strategy, values=["equal", "zero"], width=10, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")

        # 汇率（可选）
        frm_fx = ttk.LabelFrame(self.frm_cfg, text="可选：仅对“权重列”做USD换算（留空=不启用）")
        frm_fx.pack(fill="x", padx=8, pady=6)

        ttk.Label(frm_fx, text="币种列:").grid(row=0, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_fx, textvariable=self.inv_currency, values=[""] + cols2, width=25, state="readonly").grid(row=0, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_fx, text="USD固定汇率:").grid(row=0, column=2, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_fx, textvariable=self.inv_fx_value, width=12).grid(row=0, column=3, padx=6, pady=6, sticky="w")
        ttk.Label(frm_fx, text="USD汇率列:").grid(row=0, column=4, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_fx, textvariable=self.inv_fx_col, values=[""] + cols2, width=25, state="readonly").grid(row=0, column=5, padx=6, pady=6, sticky="w")
        ttk.Label(frm_fx, text="模式:").grid(row=0, column=6, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_fx, textvariable=self.inv_fx_mode, values=["mul", "div"], width=8, state="readonly").grid(row=0, column=7, padx=6, pady=6, sticky="w")

    def preview(self):
        if self.df_cost is None or self.df_inv is None:
            messagebox.showinfo("提示", "请先加载两张表。")
            return
        self.log("\n--- 表1(费用表) head(5) ---")
        self.log(self.df_cost.head(5).to_string(index=False))
        self.log("\n--- 表2(发票表) head(5) ---")
        self.log(self.df_inv.head(5).to_string(index=False))
        self.log("")

    def _write_df_single(self, df: pd.DataFrame, save_path: str, sheet_name: str = "最终结果"):
        if len(df) <= EXCEL_MAX_ROWS - 1:
            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
            return
        csv_path = os.path.splitext(save_path)[0] + "__最终结果.csv"
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        raise ValueError(f"结果行数={len(df)} 超过Excel上限，已改写CSV：{csv_path}")

    def run_and_export(self):
        if self.df_cost is None or self.df_inv is None:
            messagebox.showinfo("提示", "请先加载两张表。")
            return

        save_path = filedialog.asksaveasfilename(
            title="导出最终结果到Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not save_path:
            return

        try:
            self.log("\n========== 开始运行 ==========")

            # 参数
            try:
                inv_month_offset = int(str(self.inv_month_offset.get()).strip())
            except Exception:
                messagebox.showerror("参数错误", "发票时间偏移（月）必须是整数，例如 4 或 -4")
                return

            inv_fx_value: Optional[float] = None
            fx_value_str = (self.inv_fx_value.get() or "").strip()
            if fx_value_str != "":
                try:
                    inv_fx_value = float(fx_value_str)
                except Exception:
                    messagebox.showerror("参数错误", "USD固定汇率必须是数字（或留空）")
                    return

            time_gran = self.time_gran.get()
            zero_strategy = self.zero_strategy.get()

            # 费用类型筛选
            type_col = self.type_col.get()
            f_vals = self.freight_type_vals.get()
            s_vals = self.storage_type_vals.get()

            df_cost = self.df_cost.copy()
            df_inv = self.df_inv.copy()

            f_cost = filter_by_type_multi(df_cost, type_col, f_vals)   # 物流费
            s_cost = filter_by_type_multi(df_cost, type_col, s_vals)   # 仓储+短驳费

            self.log(f"[INFO] 类型列={type_col}；物流费值={f_vals}；仓储+短驳费值={s_vals}")
            self.log(f"[INFO] 费用表筛选后：物流费行={len(f_cost)}；仓储+短驳费行={len(s_cost)}")
            self.log(f"[INFO] 发票时间偏移(月)={inv_month_offset}；时间粒度={time_gran}；权重和=0策略={zero_strategy}")
            self.log(f"[INFO] 物流费取反：{'是' if self.freight_sign_flip.get() else '否'}")

            # 字段
            cost_time_col = self.cost_time.get()
            cost_sku_col = self.cost_sku.get()
            cost_cust_col = self.cost_cust.get()
            cost_amt_col = self.cost_amt.get()
            cost_order_col = self.cost_order.get()
            cost_order_item_col = self.cost_order_item.get()

            inv_time_col = self.inv_time.get()
            inv_sku_col = self.inv_sku.get()
            inv_cust_col = self.inv_cust.get()
            inv_order_col = self.inv_order.get()
            inv_order_item_col = self.inv_order_item.get()
            i_money_col = self.i_money_col.get()
            n_money_col = self.n_money_col.get()
            weight_col = self.weight_col.get()

            inv_currency_col = (self.inv_currency.get() or "").strip()
            inv_fx_col = (self.inv_fx_col.get() or "").strip()
            inv_fx_mode = (self.inv_fx_mode.get() or "mul").strip()

            # 1) 发票聚合（订单+行项目）
            inv_agg = aggregate_invoice_by_order_item(
                df_inv_raw=df_inv,
                inv_order_col=inv_order_col,
                inv_order_item_col=inv_order_item_col,
                inv_time_col=inv_time_col,
                inv_sku_col=inv_sku_col,
                inv_cust_col=inv_cust_col,
                i_money_col=i_money_col,
                n_money_col=n_money_col,
                weight_col=weight_col,
                inv_month_offset=inv_month_offset,
                time_granularity=time_gran,
                inv_currency_col=inv_currency_col,
                inv_fx_col=inv_fx_col,
                inv_fx_mode=inv_fx_mode,
                inv_fx_value=inv_fx_value,
            )
            self.log(f"[INFO] 发票聚合完成：聚合行数={len(inv_agg)}（原始发票行数={len(df_inv)}）")

            # 2) 物流费（订单+行项目）直接贴
            freight = allocate_freight_by_order_item(
                df_cost=f_cost,
                df_inv_agg=inv_agg,
                cost_order_col=cost_order_col,
                cost_order_item_col=cost_order_item_col,
                cost_amount_col=cost_amt_col,
                sign_flip=bool(self.freight_sign_flip.get()),
            )

            # 3) 仓储+短驳（时间+SKU+客户）按权重分摊到订单+行项目聚合行
            storage = allocate_storage_by_time_sku_cust(
                df_cost=s_cost,
                df_inv_agg=inv_agg,
                cost_time_col=cost_time_col,
                cost_sku_col=cost_sku_col,
                cost_cust_col=cost_cust_col,
                cost_amount_col=cost_amt_col,
                inv_month_offset=inv_month_offset,
                time_granularity=time_gran,
                zero_weight_strategy=zero_strategy,
            )

            # 4) 最终输出（只要这些列）
            out = pd.DataFrame({
                "订单": inv_agg["__sd"],
                "订单行项目号": inv_agg["__sdi"],
                "I money": inv_agg["I_money"],
                "N money": inv_agg["N_money"],
                "物流费": freight,
                "仓储费+短驳费": storage,
            })

            n = out["N money"].replace({0.0: pd.NA})
            out["物流费占N money比例"] = (out["物流费"] / n).fillna(0.0)
            out["仓储费+短驳费占Nmoney比例"] = (out["仓储费+短驳费"] / n).fillna(0.0)

            # 可读性：金额列保留两位小数，比例列保留6位（写Excel时仍是数值）
            for c in ["I money", "N money", "物流费", "仓储费+短驳费"]:
                out[c] = safe_float(out[c])
            for c in ["物流费占N money比例", "仓储费+短驳费占Nmoney比例"]:
                out[c] = pd.to_numeric(out[c], errors="coerce").fillna(0.0)

            # 导出（只导出最终表一个sheet）
            self._write_df_single(out, save_path, sheet_name="最终结果")

            self.log(f"[OK] 已导出：{save_path}")
            self.log("========== 运行结束 ==========\n")
            messagebox.showinfo("完成", f"已导出结果：\n{save_path}")

        except Exception as e:
            messagebox.showerror("运行失败", str(e))


if __name__ == "__main__":
    # 依赖：pip install pandas openpyxl
    app = App()
    app.mainloop()
