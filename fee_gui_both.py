import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd

# -------------------------
# IO
# -------------------------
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

def safe_float(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").fillna(0.0)

import re
import pandas as pd

def to_time_key(series: pd.Series, granularity: str) -> pd.Series:
    """
    支持两种输入：
    1) 标准日期/时间：2025-11-13 00:00:00
    2) 期间格式：003.2026 / 03.2026 / 3.2026（也支持 003/2026, 003-2026）
       解释为：month=3, year=2026

    granularity: 'raw' | 'date' | 'month'
    """
    s0 = series.copy()

    # 先转字符串，准备识别期间格式
    s = s0.astype(str).str.strip()

    # 匹配 003.2026 / 03.2026 / 3.2026 以及 003/2026, 003-2026
    # group1 = 月份(1~3位)；group2 = 年(4位)
    ext = s.str.extract(r"^\s*(\d{1,3})[./-](\d{4})\s*$")

    # 期间格式 -> 月初 Timestamp
    m = pd.to_numeric(ext[0], errors="coerce")
    y = pd.to_numeric(ext[1], errors="coerce")

    # 月份合法性（按月理解：1~12）
    valid_period = m.between(1, 12) & y.notna()

    period_ts = pd.to_datetime(
        dict(year=y.where(valid_period), month=m.where(valid_period), day=1),
        errors="coerce"
    )

    # 其他值按正常日期解析
    normal_ts = pd.to_datetime(s0, errors="coerce")

    # 合并：能按期间解析的优先用期间解析结果
    ts = normal_ts.where(~valid_period, period_ts)

    if granularity == "raw":
        return ts
    if granularity == "date":
        return ts.dt.date
    if granularity == "month":
        # 统一到月初（当月第一天）
        return ts.dt.to_period("M").dt.to_timestamp()
    return ts


# -------------------------
# Core logic (both)
# -------------------------
def filter_by_type(df: pd.DataFrame, type_col: str, type_val: str) -> pd.DataFrame:
    if not type_col or type_col == "(不筛选)":
        return df.copy()
    if not type_val or type_val == "(不筛选)":
        return df.copy()
    return df[df[type_col].astype(str) == str(type_val)].copy()

def freight_join(
    df_cost: pd.DataFrame,
    df_orders: pd.DataFrame,
    cost_key1: str,
    cost_key2: str,
    order_key1: str,
    order_key2: str,
    cost_amount_col: str,
    output_col: str,
) -> pd.DataFrame:
    out = df_orders.copy()

    # 临时键：转字符串提高匹配概率（不改原列）
    c = df_cost[[cost_key1, cost_key2, cost_amount_col]].copy()
    c["__k1"] = c[cost_key1].astype(str)
    c["__k2"] = c[cost_key2].astype(str)
    c["__amt"] = safe_float(c[cost_amount_col])

    # 同一订单行项目可能多条费用 -> 汇总
    csum = c.groupby(["__k1", "__k2"], as_index=False)["__amt"].sum()

    out["__k1"] = out[order_key1].astype(str)
    out["__k2"] = out[order_key2].astype(str)

    out = out.merge(csum, on=["__k1", "__k2"], how="left")
    out[output_col] = out["__amt"].fillna(0.0)

    out.drop(columns=["__k1", "__k2", "__amt"], inplace=True, errors="ignore")
    return out

def storage_allocate(
    df_cost: pd.DataFrame,
    df_orders: pd.DataFrame,
    cost_time_col: str,
    cost_mat_col: str,
    cost_cust_col: str,
    order_time_col: str,
    order_mat_col: str,
    order_cust_col: str,
    cost_amount_col: str,
    weight_col: str,
    output_col: str,
    time_granularity: str,
    zero_weight_strategy: str,  # 'equal' | 'zero'
) -> pd.DataFrame:
    out = df_orders.copy()

    c = df_cost.copy()
    c["__t"] = to_time_key(c[cost_time_col], time_granularity)
    c["__m"] = c[cost_mat_col].astype(str)
    c["__c"] = c[cost_cust_col].astype(str)
    c["__amt"] = safe_float(c[cost_amount_col])

    # 表1：按（时间、物料、客户）聚合组费用
    grp = c.groupby(["__t", "__m", "__c"], as_index=False)["__amt"].sum().rename(columns={"__amt": "__group_cost"})

    # 表2：同样造键
    out["__t"] = to_time_key(out[order_time_col], time_granularity)
    out["__m"] = out[order_mat_col].astype(str)
    out["__c"] = out[order_cust_col].astype(str)

    out["__w"] = safe_float(out[weight_col])

    # join 组费用
    out = out.merge(grp, on=["__t", "__m", "__c"], how="left")
    out["__group_cost"] = out["__group_cost"].fillna(0.0)

    # 组内权重和
    out["__w_sum"] = out.groupby(["__t", "__m", "__c"])["__w"].transform("sum")

    if zero_weight_strategy == "equal":
        out["__cnt"] = out.groupby(["__t", "__m", "__c"])["__w"].transform("size")
        # 正常比例
        denom = out["__w_sum"].replace({0.0: pd.NA})
        alloc = (out["__group_cost"] * (out["__w"] / denom)).fillna(0.0)
        # 权重和为0 -> 均分
        mask = out["__w_sum"] == 0
        alloc.loc[mask] = (out.loc[mask, "__group_cost"] / out.loc[mask, "__cnt"]).fillna(0.0)
        out[output_col] = alloc
        out.drop(columns=["__cnt"], inplace=True, errors="ignore")
    else:
        denom = out["__w_sum"].replace({0.0: pd.NA})
        out[output_col] = (out["__group_cost"] * (out["__w"] / denom)).fillna(0.0)

    # 清理
    out.drop(columns=["__t", "__m", "__c", "__w", "__w_sum", "__group_cost"], inplace=True, errors="ignore")
    return out

# -------------------------
# GUI
# -------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("运费 + 仓储费（一次计算）")
        self.geometry("1240x780")

        self.df1 = None
        self.df2 = None
        self.path1 = tk.StringVar()
        self.path2 = tk.StringVar()

        self._build_ui()

    def log(self, s: str):
        self.txt.insert("end", s + "\n")
        self.txt.see("end")

    def _build_ui(self):
        # Files
        frm_files = ttk.LabelFrame(self, text="1) 选择两张表（表1=费用表；表2=订单行项目表）")
        frm_files.pack(fill="x", padx=10, pady=8)

        ttk.Label(frm_files, text="表1（费用表）:").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path1, width=98).grid(row=0, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_table1).grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(frm_files, text="表2（订单表）:").grid(row=1, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path2, width=98).grid(row=1, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_table2).grid(row=1, column=2, padx=6, pady=6)

        frm_files.columnconfigure(1, weight=1)

        # Type mapping
        frm_type = ttk.LabelFrame(self, text="2) 表1费用类型（用一列区分：运费/仓储费）")
        frm_type.pack(fill="x", padx=10, pady=8)

        self.type_col = tk.StringVar(value="(不筛选)")
        self.freight_type_val = tk.StringVar(value="(不筛选)")
        self.storage_type_val = tk.StringVar(value="(不筛选)")

        ttk.Label(frm_type, text="类型列（表1）:").grid(row=0, column=0, padx=6, pady=6, sticky="w")
        self.cb_type_col = ttk.Combobox(frm_type, textvariable=self.type_col, width=40, state="readonly")
        self.cb_type_col.grid(row=0, column=1, padx=6, pady=6, sticky="w")
        ttk.Button(frm_type, text="刷新类型值", command=self.refresh_type_values).grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(frm_type, text="运费对应的值:").grid(row=1, column=0, padx=6, pady=6, sticky="w")
        self.cb_freight_val = ttk.Combobox(frm_type, textvariable=self.freight_type_val, width=40, state="readonly")
        self.cb_freight_val.grid(row=1, column=1, padx=6, pady=6, sticky="w")

        ttk.Label(frm_type, text="仓储费对应的值:").grid(row=1, column=2, padx=6, pady=6, sticky="w")
        self.cb_storage_val = ttk.Combobox(frm_type, textvariable=self.storage_type_val, width=40, state="readonly")
        self.cb_storage_val.grid(row=1, column=3, padx=6, pady=6, sticky="w")

        # Config
        self.frm_cfg = ttk.LabelFrame(self, text="3) 字段映射（运费 Join + 仓储费 聚合分摊，一次完成）")
        self.frm_cfg.pack(fill="both", expand=True, padx=10, pady=8)

        # Bottom
        frm_bottom = ttk.Frame(self)
        frm_bottom.pack(fill="x", padx=10, pady=8)

        ttk.Button(frm_bottom, text="预览（head）", command=self.preview).pack(side="right", padx=6)
        ttk.Button(frm_bottom, text="运行并导出Excel...", command=self.run_and_export).pack(side="right", padx=6)

        self.txt = tk.Text(self, height=14)
        self.txt.pack(fill="both", expand=False, padx=10, pady=8)

        self._build_cfg_placeholders()

    def _build_cfg_placeholders(self):
        for w in self.frm_cfg.winfo_children():
            w.destroy()
        ttk.Label(self.frm_cfg, text="请先加载表1和表2。").pack(anchor="w", padx=10, pady=10)

    def load_table1(self):
        path = filedialog.askopenfilename(
            title="选择表1（费用表）",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xltx *.xltm *.xls"), ("CSV", "*.csv"), ("All", "*.*")]
        )
        if not path:
            return
        try:
            self.df1 = read_table(path)
            self.path1.set(path)
            self.log(f"[OK] 已加载表1：{os.path.basename(path)}  行={len(self.df1)} 列={len(self.df1.columns)}")
            self.refresh_sources()
        except Exception as e:
            messagebox.showerror("加载失败", str(e))

    def load_table2(self):
        path = filedialog.askopenfilename(
            title="选择表2（订单表）",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xltx *.xltm *.xls"), ("CSV", "*.csv"), ("All", "*.*")]
        )
        if not path:
            return
        try:
            self.df2 = read_table(path)
            self.path2.set(path)
            self.log(f"[OK] 已加载表2：{os.path.basename(path)}  行={len(self.df2)} 列={len(self.df2.columns)}")
            self.refresh_sources()
        except Exception as e:
            messagebox.showerror("加载失败", str(e))

    def refresh_sources(self):
        if self.df1 is None or self.df2 is None:
            return

        # type col list
        cols1 = ["(不筛选)"] + list(self.df1.columns)
        self.cb_type_col["values"] = cols1
        if self.type_col.get() not in cols1:
            self.type_col.set("(不筛选)")

        self.refresh_type_values()
        self.build_cfg()

    def refresh_type_values(self):
        if self.df1 is None:
            return
        col = self.type_col.get()
        if not col or col == "(不筛选)":
            vals = ["(不筛选)"]
        else:
            vals = ["(不筛选)"] + sorted(self.df1[col].dropna().astype(str).unique().tolist())[:5000]

        self.cb_freight_val["values"] = vals
        self.cb_storage_val["values"] = vals

        if self.freight_type_val.get() not in vals:
            self.freight_type_val.set("(不筛选)")
        if self.storage_type_val.get() not in vals:
            self.storage_type_val.set("(不筛选)")

    def build_cfg(self):
        for w in self.frm_cfg.winfo_children():
            w.destroy()

        cols1 = list(self.df1.columns)
        cols2 = list(self.df2.columns)

        # ---- Freight section
        frm_f = ttk.LabelFrame(self.frm_cfg, text="运费（按订单行项目两列 Join）")
        frm_f.pack(fill="x", padx=8, pady=6)

        self.f_cost_key1 = tk.StringVar(value=cols1[0] if cols1 else "")
        self.f_cost_key2 = tk.StringVar(value=cols1[1] if len(cols1) > 1 else (cols1[0] if cols1 else ""))
        self.f_order_key1 = tk.StringVar(value=cols2[0] if cols2 else "")
        self.f_order_key2 = tk.StringVar(value=cols2[1] if len(cols2) > 1 else (cols2[0] if cols2 else ""))
        self.f_amount_col = tk.StringVar(value=cols1[0] if cols1 else "")
        self.f_out_col = tk.StringVar(value="运费")

        ttk.Label(frm_f, text="表1 键1:").grid(row=0, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_f, textvariable=self.f_cost_key1, values=cols1, width=34, state="readonly").grid(row=0, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_f, text="表2 对应键1:").grid(row=0, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_f, textvariable=self.f_order_key1, values=cols2, width=34, state="readonly").grid(row=0, column=3, padx=6, pady=6, sticky="w")

        ttk.Label(frm_f, text="表1 键2:").grid(row=1, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_f, textvariable=self.f_cost_key2, values=cols1, width=34, state="readonly").grid(row=1, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_f, text="表2 对应键2:").grid(row=1, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_f, textvariable=self.f_order_key2, values=cols2, width=34, state="readonly").grid(row=1, column=3, padx=6, pady=6, sticky="w")

        ttk.Label(frm_f, text="表1 金额列:").grid(row=2, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_f, textvariable=self.f_amount_col, values=cols1, width=34, state="readonly").grid(row=2, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_f, text="输出列名:").grid(row=2, column=2, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_f, textvariable=self.f_out_col, width=36).grid(row=2, column=3, padx=6, pady=6, sticky="w")

        # ---- Storage section
        frm_s = ttk.LabelFrame(self.frm_cfg, text="仓储费（按 时间+物料号+客户 聚合后按权重分摊）")
        frm_s.pack(fill="x", padx=8, pady=6)

        self.s_cost_time = tk.StringVar(value=cols1[0] if cols1 else "")
        self.s_cost_mat = tk.StringVar(value=cols1[1] if len(cols1) > 1 else (cols1[0] if cols1 else ""))
        self.s_cost_cust = tk.StringVar(value=cols1[2] if len(cols1) > 2 else (cols1[0] if cols1 else ""))
        self.s_order_time = tk.StringVar(value=cols2[0] if cols2 else "")
        self.s_order_mat = tk.StringVar(value=cols2[1] if len(cols2) > 1 else (cols2[0] if cols2 else ""))
        self.s_order_cust = tk.StringVar(value=cols2[2] if len(cols2) > 2 else (cols2[0] if cols2 else ""))

        self.s_amount_col = tk.StringVar(value=cols1[0] if cols1 else "")
        self.s_weight_col = tk.StringVar(value=cols2[0] if cols2 else "")
        self.s_out_col = tk.StringVar(value="仓储费")
        self.s_time_gran = tk.StringVar(value="month")   # raw/date/month
        self.s_zero_strategy = tk.StringVar(value="equal")  # equal/zero

        ttk.Label(frm_s, text="表1 时间列:").grid(row=0, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_cost_time, values=cols1, width=34, state="readonly").grid(row=0, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_s, text="表2 时间列:").grid(row=0, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_order_time, values=cols2, width=34, state="readonly").grid(row=0, column=3, padx=6, pady=6, sticky="w")

        ttk.Label(frm_s, text="表1 物料号列:").grid(row=1, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_cost_mat, values=cols1, width=34, state="readonly").grid(row=1, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_s, text="表2 物料号列:").grid(row=1, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_order_mat, values=cols2, width=34, state="readonly").grid(row=1, column=3, padx=6, pady=6, sticky="w")

        ttk.Label(frm_s, text="表1 客户列:").grid(row=2, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_cost_cust, values=cols1, width=34, state="readonly").grid(row=2, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_s, text="表2 客户列:").grid(row=2, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_order_cust, values=cols2, width=34, state="readonly").grid(row=2, column=3, padx=6, pady=6, sticky="w")

        ttk.Label(frm_s, text="表1 金额列:").grid(row=3, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_amount_col, values=cols1, width=34, state="readonly").grid(row=3, column=1, padx=6, pady=6, sticky="w")

        ttk.Label(frm_s, text="表2 权重列:").grid(row=3, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_weight_col, values=cols2, width=34, state="readonly").grid(row=3, column=3, padx=6, pady=6, sticky="w")

        ttk.Label(frm_s, text="时间粒度:").grid(row=4, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_time_gran, values=["raw", "date", "month"], width=12, state="readonly").grid(row=4, column=1, padx=6, pady=6, sticky="w")

        ttk.Label(frm_s, text="权重和=0策略:").grid(row=4, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm_s, textvariable=self.s_zero_strategy, values=["equal", "zero"], width=12, state="readonly").grid(row=4, column=3, padx=6, pady=6, sticky="w")

        ttk.Label(frm_s, text="输出列名:").grid(row=5, column=0, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_s, textvariable=self.s_out_col, width=38).grid(row=5, column=1, padx=6, pady=6, sticky="w")

        # ---- Total section
        frm_t = ttk.LabelFrame(self.frm_cfg, text="可选：生成总费用列")
        frm_t.pack(fill="x", padx=8, pady=6)

        self.make_total = tk.BooleanVar(value=True)
        self.total_col = tk.StringVar(value="总费用(运费+仓储费)")

        ttk.Checkbutton(frm_t, text="生成总费用列", variable=self.make_total).grid(row=0, column=0, padx=6, pady=6, sticky="w")
        ttk.Label(frm_t, text="总费用列名:").grid(row=0, column=1, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_t, textvariable=self.total_col, width=40).grid(row=0, column=2, padx=6, pady=6, sticky="w")

        tip = (
            "说明：\n"
            "1) 表1通过“类型列”的两个值分别筛出：运费行、仓储费行。\n"
            "2) 运费：按订单行项目两列 join 到表2。\n"
            "3) 仓储费：表1按（时间、物料号、客户）聚合后，按表2权重列在组内分摊。\n"
        )
        ttk.Label(self.frm_cfg, text=tip, foreground="#444").pack(anchor="w", padx=10, pady=6)

    def preview(self):
        if self.df1 is None or self.df2 is None:
            messagebox.showinfo("提示", "请先加载两张表。")
            return
        self.log("\n--- 表1 head(5) ---")
        self.log(self.df1.head(5).to_string(index=False))
        self.log("\n--- 表2 head(5) ---")
        self.log(self.df2.head(5).to_string(index=False))
        self.log("")

    def run_and_export(self):
        if self.df1 is None or self.df2 is None:
            messagebox.showinfo("提示", "请先加载两张表。")
            return

        # 基础校验：建议必须选类型列与两个值
        if self.type_col.get() == "(不筛选)" or self.freight_type_val.get() == "(不筛选)" or self.storage_type_val.get() == "(不筛选)":
            if not messagebox.askyesno(
                "提示",
                "你还没有完整选择“类型列/运费值/仓储费值”。\n"
                "继续运行会把表1整张表同时当作运费与仓储费来源（通常会不对）。\n\n"
                "确定还要继续吗？"
            ):
                return

        save_path = filedialog.asksaveasfilename(
            title="导出结果到Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not save_path:
            return

        try:
            # 1) 分别筛出表1的运费与仓储费
            df1 = self.df1.copy()
            f_cost = filter_by_type(df1, self.type_col.get(), self.freight_type_val.get())
            s_cost = filter_by_type(df1, self.type_col.get(), self.storage_type_val.get())

            self.log(f"[INFO] 表1筛选后：运费行={len(f_cost)}，仓储费行={len(s_cost)}")

            # 2) 运费 join -> 得到中间结果
            out = freight_join(
                df_cost=f_cost,
                df_orders=self.df2,
                cost_key1=self.f_cost_key1.get(),
                cost_key2=self.f_cost_key2.get(),
                order_key1=self.f_order_key1.get(),
                order_key2=self.f_order_key2.get(),
                cost_amount_col=self.f_amount_col.get(),
                output_col=(self.f_out_col.get().strip() or "运费"),
            )

            # 3) 仓储分摊 -> 在当前 out 上再生成一列
            out = storage_allocate(
                df_cost=s_cost,
                df_orders=out,
                cost_time_col=self.s_cost_time.get(),
                cost_mat_col=self.s_cost_mat.get(),
                cost_cust_col=self.s_cost_cust.get(),
                order_time_col=self.s_order_time.get(),
                order_mat_col=self.s_order_mat.get(),
                order_cust_col=self.s_order_cust.get(),
                cost_amount_col=self.s_amount_col.get(),
                weight_col=self.s_weight_col.get(),
                output_col=(self.s_out_col.get().strip() or "仓储费"),
                time_granularity=self.s_time_gran.get(),
                zero_weight_strategy=self.s_zero_strategy.get(),
            )

            # 4) 可选：总费用列
            fcol = (self.f_out_col.get().strip() or "运费")
            scol = (self.s_out_col.get().strip() or "仓储费")
            if self.make_total.get():
                tcol = self.total_col.get().strip() or "总费用"
                out[tcol] = safe_float(out.get(fcol, 0.0)) + safe_float(out.get(scol, 0.0))

            # 5) 导出
            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                out.to_excel(writer, index=False, sheet_name="订单明细_含运费仓储费")
                f_cost.to_excel(writer, index=False, sheet_name="表1_运费(筛选后)")
                s_cost.to_excel(writer, index=False, sheet_name="表1_仓储费(筛选后)")

                # 汇总
                summary_rows = []
                if fcol in out.columns:
                    summary_rows.append({"项目": fcol, "合计": float(safe_float(out[fcol]).sum())})
                if scol in out.columns:
                    summary_rows.append({"项目": scol, "合计": float(safe_float(out[scol]).sum())})
                if self.make_total.get():
                    tcol = self.total_col.get().strip() or "总费用"
                    if tcol in out.columns:
                        summary_rows.append({"项目": tcol, "合计": float(safe_float(out[tcol]).sum())})
                if summary_rows:
                    pd.DataFrame(summary_rows).to_excel(writer, index=False, sheet_name="汇总")

            self.log(f"[OK] 已导出：{save_path}")
            messagebox.showinfo("完成", f"已导出结果：\n{save_path}")

        except Exception as e:
            messagebox.showerror("运行失败", str(e))

# -------------------------
if __name__ == "__main__":
    app = App()
    app.mainloop()
