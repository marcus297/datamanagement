import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import Optional, Dict, List, Tuple
import pandas as pd

EXCEL_MAX_ROWS = 1_048_576

# =========================================================
# ✅ 固定预设（不需要在GUI里输入参数）
# =========================================================
# —— 费用表：用于区分“物流费”和“仓储费+短驳费”的科目列（Account Number）
COST_TYPE_COL_CANDIDATES = ["Account Number", "account number", "Account", "G/L Account", "GL Account"]

# —— 科目值（可按你们实际情况在这里改，不需要GUI输入）
FREIGHT_ACCOUNT_VALUES = ["4017130"]        # 物流费
STORAGE_DRG_ACCOUNT_VALUES = ["4017100"]    # 仓储费+短驳费（如要加短驳科目号，直接在这里追加）

# —— 时间对齐参数
TIME_GRANULARITY = "month"   # raw/date/month；固定为 month
INVOICE_MONTH_OFFSET = 4     # 发票日期 +4个月 对齐到财年期间（固定）
ZERO_WEIGHT_STRATEGY = "equal"  # 权重和=0时，组内等额分摊（固定）

# —— 物流费是否取反（固定）
FREIGHT_SIGN_FLIP = True

# —— 仓储+短驳的分摊权重（固定）
STORAGE_WEIGHT_COL_CANDIDATES = ["i_money", "I_money", "iMoney"]  # 用 i_money 做权重

# —— 发票表必需列（按你截图预设）
INVOICE_ORDER_COL_CANDIDATES = ["so_nbr", "SO_NBR", "Sales_document", "sales_document"]
INVOICE_ITEM_COL_CANDIDATES = ["so_line_number", "SO_LINE_NUMBER", "Sales_Document_Item", "sales_document_item"]
INVOICE_DATE_COL_CANDIDATES = ["ih_inv_date", "IH_INV_DATE", "Billing_Date", "invoice_date", "document_date"]
INVOICE_SKU_COL_CANDIDATES = ["material", "Material", "sku"]
INVOICE_CUST_COL_CANDIDATES = ["ad_addr", "AD_ADDR", "Sold_to_Party", "sold_to_party", "customer"]
INVOICE_I_MONEY_COL_CANDIDATES = ["i_money", "I_money", "iMoney"]
INVOICE_N_MONEY_COL_CANDIDATES = ["n_money", "N_money", "nMoney"]

# —— 费用表必需列（按你截图预设）
COST_TIME_COL_CANDIDATES = ["Period/Year", "period/year", "Posting Date", "Document Date", "日期", "期间"]
COST_SKU_COL_CANDIDATES = ["Product Sold", "product sold", "Material", "SKU", "物料", "物料号"]
COST_CUST_COL_CANDIDATES = ["Customer", "customer", "Ship-to", "Sold-to", "客户", "客户号"]
COST_AMT_COL_CANDIDATES = ["Amount in Company Code Currency", "amount in company code currency", "Amount", "金额"]
COST_ORDER_COL_CANDIDATES = ["Sales Order", "sales order", "Sales_document", "Sales Document", "Order", "订单号"]
COST_ITEM_COL_CANDIDATES = ["Sales order item", "Sales Order Item", "sales order item", "Sales_Document_Item", "Item", "行项目"]


# =========================================================
# 工具函数
# =========================================================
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

def norm_key(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip()
    s = s.replace("nan", "")
    s = s.str.replace(r"\.0$", "", regex=True)
    return s

def find_col(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    """在df.columns里用大小写不敏感找列名"""
    cols = list(df.columns)
    lower_map = {str(c).lower(): c for c in cols}
    for c in candidates:
        if c in cols:
            return c
        cl = str(c).lower()
        if cl in lower_map:
            return lower_map[cl]
    return None

def require_cols(df: pd.DataFrame, required_map: Dict[str, List[str]]) -> Dict[str, str]:
    """
    required_map: {logical_name: [candidates...]}
    return: {logical_name: real_col}
    """
    out = {}
    missing = []
    for logical, cands in required_map.items():
        real = find_col(df, cands)
        if not real:
            missing.append(f"{logical} (候选: {', '.join(cands)})")
        else:
            out[logical] = real
    if missing:
        raise ValueError("缺少必要列：\n- " + "\n- ".join(missing))
    return out

def to_time_key(series: pd.Series, granularity: str, offset_months: int = 0) -> pd.Series:
    """
    费用表：Period/Year 003.2026 / 03.2026 / 3.2026 / 003/2026 / 003-2026 => 2026-03-01
    发票表：正常日期 => 解析后 +offset_months，再按 month 粒度对齐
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

    if offset_months:
        ts = ts + pd.DateOffset(months=int(offset_months))

    if granularity == "raw":
        return ts
    if granularity == "date":
        return ts.dt.date
    if granularity == "month":
        return ts.dt.to_period("M").dt.to_timestamp()
    return ts

def _mode_or_first(x: pd.Series):
    x2 = x.dropna()
    if x2.empty:
        return pd.NA
    vc = x2.value_counts(dropna=True)
    return vc.index[0]  # value_counts 默认按频次降序

def filter_cost_by_accounts(df_cost: pd.DataFrame, type_col: str, accounts: List[str]) -> pd.DataFrame:
    ser = df_cost[type_col].astype(str).str.strip()
    want = set(str(a).strip() for a in accounts)
    return df_cost[ser.isin(want)].copy()


# =========================================================
# 核心计算（只产出最终表）
# =========================================================
def build_final_table(df_cost: pd.DataFrame, df_inv: pd.DataFrame) -> pd.DataFrame:
    # 1) 自动识别所需列（按预设）
    cost_cols = require_cols(df_cost, {
        "费用类型列": COST_TYPE_COL_CANDIDATES,
        "费用时间列": COST_TIME_COL_CANDIDATES,
        "费用SKU列": COST_SKU_COL_CANDIDATES,
        "费用客户列": COST_CUST_COL_CANDIDATES,
        "费用金额列": COST_AMT_COL_CANDIDATES,
        "费用订单号列": COST_ORDER_COL_CANDIDATES,
        "费用订单行项目列": COST_ITEM_COL_CANDIDATES,
    })
    inv_cols = require_cols(df_inv, {
        "发票订单号列": INVOICE_ORDER_COL_CANDIDATES,
        "发票订单行项目列": INVOICE_ITEM_COL_CANDIDATES,
        "发票日期列": INVOICE_DATE_COL_CANDIDATES,
        "发票SKU列": INVOICE_SKU_COL_CANDIDATES,
        "发票客户列": INVOICE_CUST_COL_CANDIDATES,
        "I money列": INVOICE_I_MONEY_COL_CANDIDATES,
        "N money列": INVOICE_N_MONEY_COL_CANDIDATES,
        "仓储权重列(i_money)": STORAGE_WEIGHT_COL_CANDIDATES,
    })

    # 2) 费用表分两块：物流费 / 仓储+短驳
    cost_type_col = cost_cols["费用类型列"]
    cost_freight = filter_cost_by_accounts(df_cost, cost_type_col, FREIGHT_ACCOUNT_VALUES)
    cost_storage = filter_cost_by_accounts(df_cost, cost_type_col, STORAGE_DRG_ACCOUNT_VALUES)

    # 3) 发票表：先按订单+行项目聚合（输出最终粒度）
    inv = df_inv.copy()
    inv["__sd"] = norm_key(inv[inv_cols["发票订单号列"]])
    inv["__sdi"] = norm_key(inv[inv_cols["发票订单行项目列"]])

    inv["__t_raw"] = to_time_key(inv[inv_cols["发票日期列"]], TIME_GRANULARITY, offset_months=INVOICE_MONTH_OFFSET)
    inv["__m_raw"] = norm_key(inv[inv_cols["发票SKU列"]])
    inv["__c_raw"] = norm_key(inv[inv_cols["发票客户列"]])

    inv["__i"] = safe_float(inv[inv_cols["I money列"]])
    inv["__n"] = safe_float(inv[inv_cols["N money列"]])
    inv["__w"] = safe_float(inv[inv_cols["仓储权重列(i_money)"]])  # 固定用 i_money 权重

    inv_agg = inv.groupby(["__sd", "__sdi"], as_index=False).agg(
        I_money=("__i", "sum"),
        N_money=("__n", "sum"),
        __w=("__w", "sum"),
        __t=("__t_raw", _mode_or_first),
        __m=("__m_raw", _mode_or_first),
        __c=("__c_raw", _mode_or_first),
    )

    # 4) 物流费：按订单+行项目汇总后贴上
    cf = cost_freight.copy()
    cf["__sd"] = norm_key(cf[cost_cols["费用订单号列"]])
    cf["__sdi"] = norm_key(cf[cost_cols["费用订单行项目列"]])

    cf_amt = safe_float(cf[cost_cols["费用金额列"]])
    if FREIGHT_SIGN_FLIP:
        cf_amt = -cf_amt
    cf["__amt"] = cf_amt

    freight_grp = cf.groupby(["__sd", "__sdi"], as_index=False).agg(__freight=("__amt", "sum"))
    inv_agg = inv_agg.merge(freight_grp, on=["__sd", "__sdi"], how="left")
    inv_agg["__freight"] = inv_agg["__freight"].fillna(0.0)

    # 5) 仓储+短驳：先按(月+SKU+客户)汇总费用，再按 i_money 权重分摊到订单行项目
    cs = cost_storage.copy()
    cs["__t"] = to_time_key(cs[cost_cols["费用时间列"]], TIME_GRANULARITY, offset_months=0)
    cs["__m"] = norm_key(cs[cost_cols["费用SKU列"]])
    cs["__c"] = norm_key(cs[cost_cols["费用客户列"]])
    cs["__amt"] = safe_float(cs[cost_cols["费用金额列"]])

    storage_cost_grp = cs.groupby(["__t", "__m", "__c"], as_index=False).agg(__storage=("__amt", "sum"))

    inv_grp = inv_agg.groupby(["__t", "__m", "__c"], as_index=False).agg(
        __w_sum=("__w", "sum"),
        __rows=("__w", "size"),
    )
    inv2 = inv_agg.merge(inv_grp, on=["__t", "__m", "__c"], how="left")
    denom = inv2["__w_sum"].replace({0.0: pd.NA})
    inv2["__ratio"] = (inv2["__w"] / denom).fillna(0.0)

    inv2 = inv2.merge(storage_cost_grp, on=["__t", "__m", "__c"], how="left")
    inv2["__storage"] = inv2["__storage"].fillna(0.0)
    inv2["__storage_alloc"] = inv2["__storage"] * inv2["__ratio"]

    if ZERO_WEIGHT_STRATEGY == "equal":
        mask = inv2["__w_sum"] == 0
        if mask.any():
            denom_rows = inv2.loc[mask, "__rows"].replace({0: pd.NA})
            inv2.loc[mask, "__storage_alloc"] = (inv2.loc[mask, "__storage"] / denom_rows).fillna(0.0)

    inv2["__storage_alloc"] = inv2["__storage_alloc"].fillna(0.0)

    # 6) 最终输出列
    out = pd.DataFrame({
        "订单": inv2["__sd"],
        "订单行项目号": inv2["__sdi"],
        "I money": safe_float(inv2["I_money"]),
        "N money": safe_float(inv2["N_money"]),
        "物流费": safe_float(inv2["__freight"]),
        "仓储费+短驳费": safe_float(inv2["__storage_alloc"]),
    })

    n = out["N money"].replace({0.0: pd.NA})
    out["物流费占N money比例"] = (out["物流费"] / n).fillna(0.0)
    out["仓储费+短驳费占Nmoney比例"] = (out["仓储费+短驳费"] / n).fillna(0.0)

    # 可选排序：按订单+行项目
    out.sort_values(["订单", "订单行项目号"], inplace=True, kind="stable")
    out.reset_index(drop=True, inplace=True)
    return out


# =========================================================
# GUI（只选文件+运行导出；并在GUI里写清楚说明书/逻辑/参数）
# =========================================================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("物流费 + 仓储费/短驳费（无需输入参数版）")
        self.geometry("1080x760")

        self.df_cost = None
        self.df_inv = None
        self.path_cost = tk.StringVar()
        self.path_inv = tk.StringVar()

        self._build_ui()

    def _build_ui(self):
        frm_files = ttk.LabelFrame(self, text="1) 选择两张表")
        frm_files.pack(fill="x", padx=10, pady=8)

        ttk.Label(frm_files, text="表1（费用表）:").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path_cost, width=85).grid(row=0, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_cost).grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(frm_files, text="表2（发票表）:").grid(row=1, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path_inv, width=85).grid(row=1, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_inv).grid(row=1, column=2, padx=6, pady=6)

        frm_files.columnconfigure(1, weight=1)

        frm_manual = ttk.LabelFrame(self, text="2) 使用说明 / 运算参数 / 运算逻辑（固定预设，无需输入）")
        frm_manual.pack(fill="both", expand=True, padx=10, pady=8)

        self.txt_manual = tk.Text(frm_manual, height=18, wrap="word")
        self.txt_manual.pack(side="left", fill="both", expand=True, padx=8, pady=8)

        scr = ttk.Scrollbar(frm_manual, orient="vertical", command=self.txt_manual.yview)
        scr.pack(side="right", fill="y")
        self.txt_manual.configure(yscrollcommand=scr.set)

        self._fill_manual()

        frm_bottom = ttk.Frame(self)
        frm_bottom.pack(fill="x", padx=10, pady=8)

        ttk.Button(frm_bottom, text="预览(head)", command=self.preview).pack(side="right", padx=6)
        ttk.Button(frm_bottom, text="运行并导出Excel...", command=self.run_and_export).pack(side="right", padx=6)

        self.txt_log = tk.Text(self, height=10)
        self.txt_log.pack(fill="both", expand=False, padx=10, pady=8)

    def _fill_manual(self):
        manual = f"""【你需要准备的两张表】
1) 表1：费用表（Excel/CSV）
   必须包含这些列（名称可大小写不同，程序会自动识别）：
   - Period/Year（期间，形如 003.2026 / 03.2026 / 3.2026 / 003/2026 / 003-2026）
   - Product Sold（SKU/物料）
   - Customer（客户）
   - Amount in Company Code Currency（金额）
   - Account Number（科目/费用类型）
   - Sales Order（订单号）
   - Sales order item（订单行项目号）

2) 表2：发票表（Excel/CSV）
   必须包含这些列（名称可大小写不同，程序会自动识别）：
   - ih_inv_date（发票日期）
   - material（SKU/物料）
   - ad_addr（客户）
   - so_nbr（订单号）
   - so_line_number（订单行项目号）
   - i_money（I money）
   - n_money（N money）

【固定运算参数（无需输入）】
- 时间粒度：{TIME_GRANULARITY}（按“月”对齐）
- 发票时间偏移（月）：+{INVOICE_MONTH_OFFSET}（即 ih_inv_date + 4个月，用来对齐财年期间）
- 物流费科目(Account Number)：{', '.join(FREIGHT_ACCOUNT_VALUES)}
- 仓储费+短驳费科目(Account Number)：{', '.join(STORAGE_DRG_ACCOUNT_VALUES)}
  * 如果你们“短驳费”还有别的科目号：请在代码顶部 STORAGE_DRG_ACCOUNT_VALUES 里追加即可
- 仓储/短驳分摊权重：i_money
- 权重和=0策略：组内等额分摊（{ZERO_WEIGHT_STRATEGY}）
- 物流费取反：{FREIGHT_SIGN_FLIP}（False=不取反；如确实需要取反，请改代码顶部 FREIGHT_SIGN_FLIP=True）

【运算逻辑（一步一步）】
A. 发票先聚合（最终输出粒度）
   - 按【订单号 so_nbr + 订单行项目号 so_line_number】聚合
   - I money = 组内 i_money 求和
   - N money = 组内 n_money 求和
   - 用 i_money 作为仓储/短驳分摊权重（权重=组内 i_money 求和）
   - 同一订单行项目若出现多次且月/SKU/客户不一致：程序取出现频次最高的那一个作为该行的(月、SKU、客户)

B. 物流费（不分摊，直接匹配）
   - 在费用表中筛选 Account Number ∈ {', '.join(FREIGHT_ACCOUNT_VALUES)}
   - 按【订单号 + 订单行项目号】汇总金额
   - 直接贴到对应的发票聚合行（没有则为0）

C. 仓储费+短驳费（按月+SKU+客户分摊）
   - 在费用表中筛选 Account Number ∈ {', '.join(STORAGE_DRG_ACCOUNT_VALUES)}
   - 费用侧按【月(Period/Year) + SKU(Product Sold) + 客户(Customer)】汇总得到“组费用”
   - 发票侧先算“月键”：ih_inv_date + {INVOICE_MONTH_OFFSET}个月，再按月对齐
   - 发票侧按【月 + SKU(material) + 客户(ad_addr)】形成同组的订单行项目集合
   - 组费用按 i_money 权重分摊：
       每行分摊 = 组费用 * (该行i_money权重 / 组内权重和)
     若组内权重和=0，则组内等额分摊

D. 输出最终表（只输出1张表/1个Sheet）
   列顺序固定为：
   - 订单
   - 订单行项目号
   - I money
   - N money
   - 物流费
   - 仓储费+短驳费
   - 物流费占N money比例 = 物流费 / N money（N money=0时记为0）
   - 仓储费+短驳费占Nmoney比例 = 仓储费+短驳费 / N money（N money=0时记为0）

【常见检查点】
- 如果提示缺列：请核对表头是否为上述预设列名（或大小写差异）
- 如果仓储/短驳分摊为0：通常是【月键不一致】（尤其是发票日期+4个月后是否能对上费用Period/Year）
"""
        self.txt_manual.delete("1.0", "end")
        self.txt_manual.insert("1.0", manual)
        self.txt_manual.config(state="disabled")

    def log(self, s: str):
        self.txt_log.insert("end", s + "\n")
        self.txt_log.see("end")
        self.update_idletasks()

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
        except Exception as e:
            messagebox.showerror("加载失败", str(e))

    def preview(self):
        if self.df_cost is None or self.df_inv is None:
            messagebox.showinfo("提示", "请先加载两张表。")
            return
        self.log("\n--- 费用表 head(3) ---")
        self.log(self.df_cost.head(3).to_string(index=False))
        self.log("\n--- 发票表 head(3) ---")
        self.log(self.df_inv.head(3).to_string(index=False))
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
            self.log(f"[INFO] 固定参数：时间粒度={TIME_GRANULARITY}；发票偏移=+{INVOICE_MONTH_OFFSET}月；权重和=0策略={ZERO_WEIGHT_STRATEGY}")
            self.log(f"[INFO] 科目：物流={FREIGHT_ACCOUNT_VALUES}；仓储+短驳={STORAGE_DRG_ACCOUNT_VALUES}")

            out = build_final_table(self.df_cost, self.df_inv)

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
