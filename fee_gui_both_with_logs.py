import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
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

def safe_float(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").fillna(0.0)

def pick_col(cols, preferred, fallback=""):
    s = set(cols)
    for p in preferred:
        if p in s:
            return p
    return cols[0] if cols else fallback

# =========================
# Key 规范化（用于匹配，不改原列）
# =========================
def norm_key(series: pd.Series) -> pd.Series:
    """
    用于匹配/诊断的标准化 key：
    - 去首尾空格
    - 10.0 -> 10（解决 Excel 读成浮点）
    - NaN -> ""
    """
    s = series.astype(str).str.strip()
    s = s.replace("nan", "")
    s = s.str.replace(r"\.0$", "", regex=True)
    return s

def strip_leading_zeros_str(x: str) -> str:
    x = str(x).strip()
    if x == "" or x == "nan":
        return ""
    y = x.lstrip("0")
    return y if y != "" else "0"

# =========================
# 时间解析（内置 Period/Year: 003.2026）
# + 支持月份偏移（订单表 +4个月 -> 财年期间）
# =========================
def to_time_key(series: pd.Series, granularity: str, offset_months: int = 0) -> pd.Series:
    """
    支持两种时间输入：
    - 订单表：2025-11-13 00:00:00（标准日期时间）
    - 费用表：003.2026 / 03.2026 / 3.2026（也支持 003/2026, 003-2026），解释为 2026-03

    offset_months：
      - 用来做财年对齐（例如订单表需要 +4 个月）
      - 对费用表 Period/Year 一般传 0
    """
    s0 = series.copy()
    s = s0.astype(str).str.strip()

    # 期间格式：003.2026 / 003/2026 / 003-2026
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

    # 财年偏移（关键点）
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
# 表1筛选：用一列区分运费/仓储费
# =========================
def filter_by_type(df: pd.DataFrame, type_col: str, type_val: str) -> pd.DataFrame:
    if not type_col or type_col == "(不筛选)":
        return df.copy()
    if not type_val or type_val == "(不筛选)":
        return df.copy()
    return df[df[type_col].astype(str) == str(type_val)].copy()

# =========================
# 运费 Join + 中文原因
# =========================
def explain_freight_unmatched_orders(unmatched_orders: pd.DataFrame, cost_keys_df: pd.DataFrame):
    cost_k1_set = set(cost_keys_df["__k1"].tolist()) if len(cost_keys_df) else set()
    cost_k2_set = set(cost_keys_df["__k2"].tolist()) if len(cost_keys_df) else set()
    cost_pair_set = set(zip(cost_keys_df["__k1"], cost_keys_df["__k2"])) if len(cost_keys_df) else set()
    cost_pair_strip0 = set((strip_leading_zeros_str(a), strip_leading_zeros_str(b)) for a, b in cost_pair_set)

    reasons, hints = [], []
    for _, r in unmatched_orders.iterrows():
        k1 = str(r.get("__k1", "")).strip()
        k2 = str(r.get("__k2", "")).strip()

        if k1 == "" or k2 == "":
            reasons.append("订单键为空")
            hints.append("检查订单表的订单号/行项目列是否有空值或被读成 NaN")
            continue

        if len(cost_pair_set) == 0:
            reasons.append("费用表筛选后为空或无可用键")
            hints.append("检查类型列/运费值是否选对（例如 Account Number=4017130）")
            continue

        if k1 not in cost_k1_set:
            reasons.append("订单键1在费用表中不存在")
            hints.append("常见：订单号格式不同、含空格、科学计数法、前导零差异")
            continue

        if k2 not in cost_k2_set:
            reasons.append("订单键2在费用表中不存在")
            hints.append("常见：行项目 10 vs 000010，或 10.0 vs 10")
            continue

        if (k1, k2) not in cost_pair_set:
            if (strip_leading_zeros_str(k1), strip_leading_zeros_str(k2)) in cost_pair_strip0:
                reasons.append("键组合不存在（疑似前导零不一致）")
                hints.append("例如 000010 vs 10；建议双方统一补齐位数或统一去前导零")
            elif k1.endswith(".0") or k2.endswith(".0"):
                reasons.append("键组合不存在（疑似数字被读成小数）")
                hints.append("例如 10.0 vs 10；建议键列先转整数再转字符串")
            else:
                reasons.append("键1/键2都存在，但组合不存在")
                hints.append("可能费用表行项目列选错，或费用归属的订单行并非该订单行项目")
            continue

        reasons.append("未知原因")
        hints.append("建议导出明细查看原始键值与筛选条件")

    out = unmatched_orders.copy()
    out["未匹配原因"] = reasons
    out["建议检查"] = hints
    return out

def explain_freight_unmatched_cost_keys(unmatched_cost_keys: pd.DataFrame, order_keys_df: pd.DataFrame):
    order_k1_set = set(order_keys_df["__k1"].tolist()) if len(order_keys_df) else set()
    order_k2_set = set(order_keys_df["__k2"].tolist()) if len(order_keys_df) else set()
    order_pair_set = set(zip(order_keys_df["__k1"], order_keys_df["__k2"])) if len(order_keys_df) else set()
    order_pair_strip0 = set((strip_leading_zeros_str(a), strip_leading_zeros_str(b)) for a, b in order_pair_set)

    reasons, hints = [], []
    for _, r in unmatched_cost_keys.iterrows():
        k1 = str(r.get("__k1", "")).strip()
        k2 = str(r.get("__k2", "")).strip()

        if k1 == "" or k2 == "":
            reasons.append("费用键为空")
            hints.append("检查费用表的订单号/行项目列是否有空值或异常格式")
            continue

        if len(order_pair_set) == 0:
            reasons.append("订单表为空或无可用键")
            hints.append("检查订单表是否正确选择/是否为空")
            continue

        if k1 not in order_k1_set:
            reasons.append("费用键1在订单表中不存在")
            hints.append("常见：订单号格式不同、科学计数法、空格、前导零差异")
            continue

        if k2 not in order_k2_set:
            reasons.append("费用键2在订单表中不存在")
            hints.append("常见：行项目 000010 vs 10，或 10.0 vs 10")
            continue

        if (k1, k2) not in order_pair_set:
            if (strip_leading_zeros_str(k1), strip_leading_zeros_str(k2)) in order_pair_strip0:
                reasons.append("键组合不存在（疑似前导零不一致）")
                hints.append("例如 000010 vs 10；建议双方统一补齐位数或统一去前导零")
            elif k1.endswith(".0") or k2.endswith(".0"):
                reasons.append("键组合不存在（疑似数字被读成小数）")
                hints.append("例如 10.0 vs 10；建议键列先转整数再转字符串")
            else:
                reasons.append("键1/键2都存在，但组合不存在")
                hints.append("可能订单表行项目列选错，或费用归属的订单行不在当前订单明细范围内")
            continue

        reasons.append("未知原因")
        hints.append("建议导出明细查看原始键值")

    out = unmatched_cost_keys.copy()
    out["未匹配原因"] = reasons
    out["建议检查"] = hints
    return out

def freight_calc_with_logs(
    df_cost: pd.DataFrame,
    df_orders: pd.DataFrame,
    cost_key1: str, cost_key2: str,
    order_key1: str, order_key2: str,
    cost_amount_col: str,
    output_col: str,
    sign_flip: bool
):
    """
    sign_flip=True 时：运费金额（费用表）一键取反（乘以-1）
    """
    orders = df_orders.copy()
    cost = df_cost.copy()

    orders["订单行ID(index)"] = orders.index
    orders["订单行号(Excel)"] = orders.index + 2
    cost["费用行ID(index)"] = cost.index
    cost["费用行号(Excel)"] = cost.index + 2

    cost["__k1"] = norm_key(cost[cost_key1])
    cost["__k2"] = norm_key(cost[cost_key2])

    # 原始金额 & 计算金额（可取反）
    cost["运费原始金额"] = safe_float(cost[cost_amount_col])
    cost["运费用于计算金额"] = -cost["运费原始金额"] if sign_flip else cost["运费原始金额"]

    orders["__k1"] = norm_key(orders[order_key1])
    orders["__k2"] = norm_key(orders[order_key2])

    cost_keys = cost.groupby(["__k1", "__k2"], as_index=False).agg(
        运费原始合计=("运费原始金额", "sum"),
        运费计算合计=("运费用于计算金额", "sum"),
        费用行号列表=("费用行号(Excel)", lambda x: ",".join(map(str, x.tolist()))),
        费用行ID列表=("费用行ID(index)", lambda x: ",".join(map(str, x.tolist()))),
        费用行数=("费用行ID(index)", "size")
    )

    order_keys = orders.groupby(["__k1", "__k2"], as_index=False).size().rename(columns={"size": "订单行数"})

    out = orders.merge(cost_keys, on=["__k1", "__k2"], how="left")
    out[output_col] = out["运费计算合计"].fillna(0.0)

    freight_order_detail = out[[
        "订单行ID(index)", "订单行号(Excel)",
        order_key1, order_key2, "__k1", "__k2",
        "运费原始合计", "运费计算合计",
        "费用行号列表", "费用行ID列表", "费用行数",
        output_col
    ]].copy()
    freight_order_detail["运费是否取反"] = "是" if sign_flip else "否"

    tmp_orders = orders[["订单行ID(index)", "订单行号(Excel)", "__k1", "__k2"]].copy()
    cost_to_orders = cost.merge(tmp_orders, on=["__k1", "__k2"], how="left", suffixes=("", "_订单"))

    freight_cost_row_detail = cost_to_orders[[
        "费用行ID(index)", "费用行号(Excel)",
        cost_key1, cost_key2, "__k1", "__k2",
        cost_amount_col,
        "运费原始金额", "运费用于计算金额",
        "订单行ID(index)", "订单行号(Excel)"
    ]].copy()
    freight_cost_row_detail["运费是否取反"] = "是" if sign_flip else "否"

    freight_unmatched_orders = out[out["运费计算合计"].isna()][[
        "订单行ID(index)", "订单行号(Excel)", order_key1, order_key2, "__k1", "__k2"
    ]].copy()
    freight_unmatched_orders = explain_freight_unmatched_orders(freight_unmatched_orders, cost_keys)
    freight_unmatched_orders["运费是否取反"] = "是" if sign_flip else "否"

    out_pairs = set(zip(orders["__k1"], orders["__k2"]))
    cost_keys["是否匹配到订单"] = cost_keys.apply(lambda r: (r["__k1"], r["__k2"]) in out_pairs, axis=1)
    freight_unmatched_cost_keys = cost_keys[~cost_keys["是否匹配到订单"]].copy()
    freight_unmatched_cost_keys = explain_freight_unmatched_cost_keys(freight_unmatched_cost_keys, order_keys)
    freight_unmatched_cost_keys["运费是否取反"] = "是" if sign_flip else "否"

    unmatched_reason_stats = (
        freight_unmatched_orders["未匹配原因"].value_counts(dropna=False)
        .rename_axis("未匹配原因").reset_index(name="数量")
        if len(freight_unmatched_orders) else pd.DataFrame(columns=["未匹配原因", "数量"])
    )

    out_main = out.drop(columns=["__k1", "__k2", "运费原始合计", "运费计算合计", "费用行号列表", "费用行ID列表", "费用行数"], errors="ignore").copy()

    summary = {
        "运费原始费用合计": float(cost["运费原始金额"].sum()),
        "运费计算费用合计": float(cost["运费用于计算金额"].sum()),
        "运费分配到订单合计": float(freight_order_detail[output_col].sum()),
        "运费是否取反": "是" if sign_flip else "否",
        "运费费用行数": int(len(cost)),
        "运费费用key数": int(len(cost_keys)),
        "运费未匹配费用key数": int(len(freight_unmatched_cost_keys)),
        "运费订单行数": int(len(orders)),
        "运费未匹配订单行数": int(len(freight_unmatched_orders)),
    }

    return out_main, summary, freight_order_detail, freight_cost_row_detail, freight_unmatched_cost_keys, freight_unmatched_orders, unmatched_reason_stats

# =========================
# 仓储：分组分摊 + 中文原因（含“订单时间偏移（月）”）
# =========================
def explain_storage_unmatched_cost_groups(unmatched_groups: pd.DataFrame, orders_df: pd.DataFrame):
    og = set(zip(orders_df["__t"], orders_df["__m"], orders_df["__c"]))
    orders_mc = set(zip(orders_df["__m"], orders_df["__c"]))

    reasons, hints = [], []
    for _, r in unmatched_groups.iterrows():
        t, m, c = r["__t"], r["__m"], r["__c"]

        if pd.isna(t):
            reasons.append("费用组时间解析失败")
            hints.append("检查费用表时间列（Period/Year）是否都是类似 003.2026；异常行见“仓储_费用时间解析失败”")
            continue

        if (m, c) in orders_mc and (t, m, c) not in og:
            reasons.append("同物料+客户存在，但月份对不上")
            hints.append("检查“订单时间偏移（月）”是否正确（例如需要 +4），以及时间粒度是否为 month")
            continue

        if (m, c) not in orders_mc:
            reasons.append("订单侧不存在该物料+客户组合")
            hints.append("可能物料/客户列选错，或编码存在空格/前导零差异")
            continue

        reasons.append("未知原因")
        hints.append("建议检查筛选、时间偏移、字段选择与编码格式")

    out = unmatched_groups.copy()
    out["未匹配原因"] = reasons
    out["建议检查"] = hints
    return out

def storage_calc_with_logs(df_cost: pd.DataFrame, df_orders: pd.DataFrame,
                           cost_time_col: str, cost_mat_col: str, cost_cust_col: str,
                           order_time_col: str, order_mat_col: str, order_cust_col: str,
                           cost_amount_col: str, weight_col: str, output_col: str,
                           time_granularity: str, zero_weight_strategy: str,
                           order_month_offset: int):
    orders = df_orders.copy()
    cost = df_cost.copy()

    orders["订单行ID(index)"] = orders.index
    orders["订单行号(Excel)"] = orders.index + 2
    cost["费用行ID(index)"] = cost.index
    cost["费用行号(Excel)"] = cost.index + 2

    cost["__t"] = to_time_key(cost[cost_time_col], time_granularity, offset_months=0)
    orders["__t"] = to_time_key(orders[order_time_col], time_granularity, offset_months=order_month_offset)

    cost["__m"] = norm_key(cost[cost_mat_col])
    cost["__c"] = norm_key(cost[cost_cust_col])
    orders["__m"] = norm_key(orders[order_mat_col])
    orders["__c"] = norm_key(orders[order_cust_col])

    cost["__amt"] = safe_float(cost[cost_amount_col])
    orders["__w"] = safe_float(orders[weight_col])

    cost_time_bad = cost[cost["__t"].isna()][["费用行ID(index)", "费用行号(Excel)", cost_time_col]].copy()
    if len(cost_time_bad):
        cost_time_bad["原因"] = "费用时间无法解析（无法转成日期/期间）"

    order_time_bad = orders[orders["__t"].isna()][["订单行ID(index)", "订单行号(Excel)", order_time_col]].copy()
    if len(order_time_bad):
        order_time_bad["原因"] = f"订单时间无法解析（无法转成日期；已设置偏移 {order_month_offset} 个月）"

    grp_cost = cost.groupby(["__t", "__m", "__c"], as_index=False).agg(
        仓储组费用=("__amt", "sum"),
        费用行号列表=("费用行号(Excel)", lambda x: ",".join(map(str, x.tolist()))),
        费用行ID列表=("费用行ID(index)", lambda x: ",".join(map(str, x.tolist()))),
        费用行数=("费用行ID(index)", "size")
    )

    out = orders.merge(grp_cost, on=["__t", "__m", "__c"], how="left")
    out["仓储组费用"] = out["仓储组费用"].fillna(0.0)
    out["费用行号列表"] = out["费用行号列表"].fillna("")
    out["费用行ID列表"] = out["费用行ID列表"].fillna("")
    out["费用行数"] = out["费用行数"].fillna(0)

    out["组内权重和"] = out.groupby(["__t", "__m", "__c"])["__w"].transform("sum")
    out["组内行数"] = out.groupby(["__t", "__m", "__c"])["__w"].transform("size")

    if zero_weight_strategy == "equal":
        denom = out["组内权重和"].replace({0.0: pd.NA})
        alloc = (out["仓储组费用"] * (out["__w"] / denom)).fillna(0.0)
        mask = out["组内权重和"] == 0
        alloc.loc[mask] = (out.loc[mask, "仓储组费用"] / out.loc[mask, "组内行数"]).fillna(0.0)
        out[output_col] = alloc
    else:
        denom = out["组内权重和"].replace({0.0: pd.NA})
        out[output_col] = (out["仓储组费用"] * (out["__w"] / denom)).fillna(0.0)

    denom2 = out["组内权重和"].replace({0.0: pd.NA})
    out["分摊比例"] = (out["__w"] / denom2).fillna(0.0)

    storage_order_detail = out[[
        "订单行ID(index)", "订单行号(Excel)",
        order_time_col, "__t",
        order_mat_col, "__m",
        order_cust_col, "__c",
        weight_col, "__w",
        "仓储组费用", "组内权重和", "组内行数",
        "分摊比例",
        "费用行号列表", "费用行ID列表", "费用行数",
        output_col
    ]].copy()
    storage_order_detail["订单时间偏移(月)"] = int(order_month_offset)

    group_summary = out.groupby(["__t", "__m", "__c"], as_index=False).agg(
        订单行数=("订单行ID(index)", "size"),
        组内权重和=("组内权重和", "first"),
        仓储组费用=("仓储组费用", "first"),
        分摊合计=(output_col, "sum"),
        费用行号列表=("费用行号列表", "first"),
        费用行ID列表=("费用行ID列表", "first"),
        费用行数=("费用行数", "first")
    )
    group_summary["差额(组费用-分摊)"] = group_summary["仓储组费用"] - group_summary["分摊合计"]
    group_summary["订单时间偏移(月)"] = int(order_month_offset)

    order_group_set = set(zip(orders["__t"], orders["__m"], orders["__c"]))
    grp_cost["是否匹配到订单组"] = grp_cost.apply(lambda r: (r["__t"], r["__m"], r["__c"]) in order_group_set, axis=1)
    unmatched_cost_groups = grp_cost[~grp_cost["是否匹配到订单组"]].copy()
    unmatched_cost_groups = explain_storage_unmatched_cost_groups(unmatched_cost_groups, orders)
    unmatched_cost_groups["订单时间偏移(月)"] = int(order_month_offset)

    orders_groups = orders.groupby(["__t", "__m", "__c"], as_index=False).size().rename(columns={"size": "订单组订单行数"})
    cost_groups = grp_cost[["__t", "__m", "__c", "仓储组费用", "费用行号列表", "费用行ID列表", "费用行数"]].copy()
    order_groups_missing_cost = orders_groups.merge(cost_groups, on=["__t", "__m", "__c"], how="left")
    order_groups_missing_cost = order_groups_missing_cost[order_groups_missing_cost["仓储组费用"].isna()].copy()
    order_groups_missing_cost["未匹配原因"] = "订单组存在但费用组不存在/缺失"
    order_groups_missing_cost["建议检查"] = f"检查仓储筛选、字段一致性，以及订单时间偏移（月）={order_month_offset} 是否正确"
    order_groups_missing_cost["订单时间偏移(月)"] = int(order_month_offset)
    order_groups_missing_cost.drop(columns=["仓储组费用", "费用行号列表", "费用行ID列表", "费用行数"], inplace=True, errors="ignore")

    unmatched_reason_stats = (
        unmatched_cost_groups["未匹配原因"].value_counts(dropna=False)
        .rename_axis("未匹配原因").reset_index(name="数量")
        if len(unmatched_cost_groups) else pd.DataFrame(columns=["未匹配原因", "数量"])
    )

    out_main = out.drop(columns=[
        "__t", "__m", "__c", "__w",
        "仓储组费用", "组内权重和", "组内行数",
        "分摊比例", "费用行号列表", "费用行ID列表", "费用行数"
    ], errors="ignore").copy()

    summary = {
        "仓储费用合计": float(cost["__amt"].sum()),
        "仓储分配到订单合计": float(storage_order_detail[output_col].sum()),
        "仓储费用行数": int(len(cost)),
        "仓储费用组数": int(len(grp_cost)),
        "仓储未匹配费用组数": int(len(unmatched_cost_groups)),
        "仓储费用时间解析失败行数": int(len(cost_time_bad)),
        "仓储订单时间解析失败行数": int(len(order_time_bad)),
        "仓储订单组无费用组数": int(len(order_groups_missing_cost)),
        "订单时间偏移(月)": int(order_month_offset),
    }

    return (out_main, summary,
            storage_order_detail, group_summary,
            unmatched_cost_groups, order_groups_missing_cost,
            cost_time_bad, order_time_bad,
            unmatched_reason_stats, grp_cost)

# =========================
# GUI
# =========================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("运费 + 仓储费（一次计算 + 中文原因 + 财年偏移 + 运费取反）")
        self.geometry("1380x930")

        self.df1 = None
        self.df2 = None
        self.path1 = tk.StringVar()
        self.path2 = tk.StringVar()

        # 运费是否取反（按钮切换）
        self.freight_sign_flip = tk.BooleanVar(value=False)

        self._build_ui()

    def log(self, s: str):
        self.txt.insert("end", s + "\n")
        self.txt.see("end")
        self.update_idletasks()

    def toggle_freight_flip(self):
        self.freight_sign_flip.set(not self.freight_sign_flip.get())
        self._update_freight_flip_label()

    def _update_freight_flip_label(self):
        if hasattr(self, "lbl_freight_flip_status"):
            self.lbl_freight_flip_status.config(
                text=("当前：已取反（×-1）" if self.freight_sign_flip.get() else "当前：不取反")
            )

    def _build_ui(self):
        frm_files = ttk.LabelFrame(self, text="1) 选择两张表（表1=费用表；表2=订单行项目表）")
        frm_files.pack(fill="x", padx=10, pady=8)

        ttk.Label(frm_files, text="表1（费用表）:").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path1, width=112).grid(row=0, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_table1).grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(frm_files, text="表2（订单表）:").grid(row=1, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path2, width=112).grid(row=1, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_table2).grid(row=1, column=2, padx=6, pady=6)

        frm_files.columnconfigure(1, weight=1)

        frm_type = ttk.LabelFrame(self, text="2) 表1费用类型（用一列区分：运费/仓储费）")
        frm_type.pack(fill="x", padx=10, pady=8)

        self.type_col = tk.StringVar(value="Account Number")
        self.freight_type_val = tk.StringVar(value="4017130")
        self.storage_type_val = tk.StringVar(value="4017100")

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

        self.frm_cfg = ttk.LabelFrame(self, text="3) 字段映射（加载后自动按预设；也可手动调整）")
        self.frm_cfg.pack(fill="both", expand=True, padx=10, pady=8)

        frm_bottom = ttk.Frame(self)
        frm_bottom.pack(fill="x", padx=10, pady=8)

        self.export_detail = tk.BooleanVar(value=True)
        ttk.Checkbutton(frm_bottom, text="导出明细运行记录（可能很大）", variable=self.export_detail).pack(side="left", padx=6)

        ttk.Button(frm_bottom, text="预览（head）", command=self.preview).pack(side="right", padx=6)
        ttk.Button(frm_bottom, text="运行并导出Excel...", command=self.run_and_export).pack(side="right", padx=6)

        self.txt = tk.Text(self, height=14)
        self.txt.pack(fill="both", expand=False, padx=10, pady=8)

        self._cfg_placeholder()

    def _cfg_placeholder(self):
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

        cols1 = list(self.df1.columns)
        cols2 = list(self.df2.columns)

        default_type = pick_col(cols1, ["Account Number", "Account", "G/L Account", "GL Account", "科目", "科目号"], "(不筛选)")
        self.cb_type_col["values"] = ["(不筛选)"] + cols1
        if default_type in self.cb_type_col["values"]:
            self.type_col.set(default_type)

        self.refresh_type_values()
        self.build_cfg(cols1, cols2)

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

    def build_cfg(self, cols1, cols2):
        for w in self.frm_cfg.winfo_children():
            w.destroy()

        # 运费
        frm_f = ttk.LabelFrame(self.frm_cfg, text="运费（按订单行项目两列 Join）")
        frm_f.pack(fill="x", padx=8, pady=6)

        self.f_cost_key1 = tk.StringVar(value=pick_col(cols1, ["Sales Order"], cols1[0] if cols1 else ""))
        self.f_cost_key2 = tk.StringVar(value=pick_col(cols1, ["Sales order item", "Sales Order Item"], cols1[1] if len(cols1) > 1 else (cols1[0] if cols1 else "")))
        self.f_order_key1 = tk.StringVar(value=pick_col(cols2, ["VBAK-Sales document", "Sales document"], cols2[0] if cols2 else ""))
        self.f_order_key2 = tk.StringVar(value=pick_col(cols2, ["VBAP-Sales Document Item", "Sales Document Item"], cols2[1] if len(cols2) > 1 else (cols2[0] if cols2 else "")))
        self.f_amount_col = tk.StringVar(value=pick_col(cols1, ["Amount in Company Code Currency"], cols1[0] if cols1 else ""))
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

        # 运费一键取反按钮
        ttk.Button(frm_f, text="运费正负号取反（一键）", command=self.toggle_freight_flip).grid(
            row=3, column=0, padx=6, pady=6, sticky="w"
        )
        self.lbl_freight_flip_status = ttk.Label(frm_f, text="")
        self.lbl_freight_flip_status.grid(row=3, column=1, padx=6, pady=6, sticky="w")
        self._update_freight_flip_label()

        # 仓储
        frm_s = ttk.LabelFrame(self.frm_cfg, text="仓储费（按 时间+物料+客户 聚合后按权重分摊；订单时间可设置 +4 个月对齐财年）")
        frm_s.pack(fill="x", padx=8, pady=6)

        self.s_cost_time = tk.StringVar(value=pick_col(cols1, ["Period/Year"], cols1[0] if cols1 else ""))
        self.s_cost_mat = tk.StringVar(value=pick_col(cols1, ["Product Sold"], cols1[0] if cols1 else ""))
        self.s_cost_cust = tk.StringVar(value=pick_col(cols1, ["Customer"], cols1[0] if cols1 else ""))

        self.s_order_time = tk.StringVar(value=pick_col(cols2, ["VBAK-Document Date", "Document Date"], cols2[0] if cols2 else ""))
        self.s_order_mat = tk.StringVar(value=pick_col(cols2, ["VBAP-Material", "Material"], cols2[0] if cols2 else ""))
        self.s_order_cust = tk.StringVar(value=pick_col(cols2, ["VBAK-Sold-to Party", "Sold-to Party"], cols2[0] if cols2 else ""))

        self.s_amount_col = tk.StringVar(value=pick_col(cols1, ["Amount in Company Code Currency"], cols1[0] if cols1 else ""))
        self.s_weight_col = tk.StringVar(value=pick_col(cols2, ["VBAP-Net Value", "Net Value"], cols2[0] if cols2 else ""))
        self.s_out_col = tk.StringVar(value="仓储费")

        self.s_time_gran = tk.StringVar(value="month")
        self.s_zero_strategy = tk.StringVar(value="equal")
        self.s_order_month_offset = tk.StringVar(value="4")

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

        ttk.Label(frm_s, text="订单时间偏移（月）:").grid(row=5, column=0, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_s, textvariable=self.s_order_month_offset, width=14).grid(row=5, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm_s, text="（例如 +4 对齐财年）").grid(row=5, column=2, padx=6, pady=6, sticky="w")

        ttk.Label(frm_s, text="输出列名:").grid(row=6, column=0, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_s, textvariable=self.s_out_col, width=38).grid(row=6, column=1, padx=6, pady=6, sticky="w")

        # 总费用
        frm_t = ttk.LabelFrame(self.frm_cfg, text="可选：生成总费用列")
        frm_t.pack(fill="x", padx=8, pady=6)

        self.make_total = tk.BooleanVar(value=True)
        self.total_col = tk.StringVar(value="总费用(运费+仓储费)")

        ttk.Checkbutton(frm_t, text="生成总费用列", variable=self.make_total).grid(row=0, column=0, padx=6, pady=6, sticky="w")
        ttk.Label(frm_t, text="总费用列名:").grid(row=0, column=1, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_t, textvariable=self.total_col, width=40).grid(row=0, column=2, padx=6, pady=6, sticky="w")

    def preview(self):
        if self.df1 is None or self.df2 is None:
            messagebox.showinfo("提示", "请先加载两张表。")
            return
        self.log("\n--- 表1 head(5) ---")
        self.log(self.df1.head(5).to_string(index=False))
        self.log("\n--- 表2 head(5) ---")
        self.log(self.df2.head(5).to_string(index=False))
        self.log("")

    def _write_df(self, writer, df: pd.DataFrame, sheet_name: str, base_path: str):
        if df is None:
            return
        if len(df) <= EXCEL_MAX_ROWS - 1:
            df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
            return
        csv_path = os.path.splitext(base_path)[0] + f"__{sheet_name}.csv"
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        self.log(f"[WARN] {sheet_name} 行数={len(df)} 超过Excel上限，已改写CSV：{csv_path}")

    def run_and_export(self):
        if self.df1 is None or self.df2 is None:
            messagebox.showinfo("提示", "请先加载两张表。")
            return

        save_path = filedialog.asksaveasfilename(
            title="导出结果到Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")]
        )
        if not save_path:
            return

        try:
            self.log("\n========== 开始运行 ==========")

            # 订单时间偏移（月）
            try:
                order_month_offset = int(str(self.s_order_month_offset.get()).strip())
            except Exception:
                messagebox.showerror("参数错误", "订单时间偏移（月）必须是整数，例如 4 或 -4")
                return

            # 运费取反开关
            sign_flip = bool(self.freight_sign_flip.get())

            type_col = self.type_col.get()
            f_val = self.freight_type_val.get()
            s_val = self.storage_type_val.get()

            df1 = self.df1.copy()
            df2 = self.df2.copy()

            f_cost = filter_by_type(df1, type_col, f_val)
            s_cost = filter_by_type(df1, type_col, s_val)

            self.log(f"[INFO] 表1类型列={type_col}；运费值={f_val}；仓储值={s_val}")
            self.log(f"[INFO] 运费是否取反：{'是' if sign_flip else '否'}")
            self.log(f"[INFO] 仓储：订单时间偏移（月）={order_month_offset}（用于对齐财年期间）")
            self.log(f"[INFO] 表1筛选后：运费行={len(f_cost)}，仓储行={len(s_cost)}；表2订单行={len(df2)}")

            # 运费
            freight_col = (self.f_out_col.get().strip() or "运费")
            out_after_freight, f_sum, f_order_detail, f_cost_row_detail, f_unmatched_cost_keys, f_unmatched_orders, f_unmatched_reason_stats = freight_calc_with_logs(
                df_cost=f_cost,
                df_orders=df2,
                cost_key1=self.f_cost_key1.get(),
                cost_key2=self.f_cost_key2.get(),
                order_key1=self.f_order_key1.get(),
                order_key2=self.f_order_key2.get(),
                cost_amount_col=self.f_amount_col.get(),
                output_col=freight_col,
                sign_flip=sign_flip,
            )

            self.log(f"[运费] 原始费用合计={f_sum['运费原始费用合计']:.2f}；计算费用合计={f_sum['运费计算费用合计']:.2f}；分配合计={f_sum['运费分配到订单合计']:.2f}")
            self.log(f"[运费] 未匹配订单行={f_sum['运费未匹配订单行数']}；未匹配费用key={f_sum['运费未匹配费用key数']}")

            # 仓储
            storage_col = (self.s_out_col.get().strip() or "仓储费")
            (out_after_storage, s_sum,
             s_order_detail, s_group_summary,
             s_unmatched_cost_groups, s_order_groups_missing_cost,
             s_cost_time_bad, s_order_time_bad,
             s_unmatched_reason_stats, s_cost_grouped) = storage_calc_with_logs(
                df_cost=s_cost,
                df_orders=out_after_freight,
                cost_time_col=self.s_cost_time.get(),
                cost_mat_col=self.s_cost_mat.get(),
                cost_cust_col=self.s_cost_cust.get(),
                order_time_col=self.s_order_time.get(),
                order_mat_col=self.s_order_mat.get(),
                order_cust_col=self.s_order_cust.get(),
                cost_amount_col=self.s_amount_col.get(),
                weight_col=self.s_weight_col.get(),
                output_col=storage_col,
                time_granularity=self.s_time_gran.get(),
                zero_weight_strategy=self.s_zero_strategy.get(),
                order_month_offset=order_month_offset,
            )

            self.log(f"[仓储] 费用合计={s_sum['仓储费用合计']:.2f}；分配合计={s_sum['仓储分配到订单合计']:.2f}")
            self.log(f"[仓储] 未匹配费用组={s_sum['仓储未匹配费用组数']}；订单组无费用组={s_sum['仓储订单组无费用组数']}")
            self.log(f"[仓储] 时间解析失败：费用表={s_sum['仓储费用时间解析失败行数']} 行；订单表={s_sum['仓储订单时间解析失败行数']} 行")

            # 总费用
            out_final = out_after_storage.copy()
            if self.make_total.get():
                tcol = self.total_col.get().strip() or "总费用"
                out_final[tcol] = safe_float(out_final.get(freight_col, 0.0)) + safe_float(out_final.get(storage_col, 0.0))
                self.log(f"[总费用] 已生成列：{tcol}")

            run_summary = pd.DataFrame([
                {"模块": "运费", "运费是否取反": f_sum["运费是否取反"],
                 "费用原始合计": f_sum["运费原始费用合计"], "费用计算合计": f_sum["运费计算费用合计"], "分配合计": f_sum["运费分配到订单合计"],
                 "未匹配订单行数": f_sum["运费未匹配订单行数"], "未匹配费用key数": f_sum["运费未匹配费用key数"]},
                {"模块": "仓储费", "费用合计": s_sum["仓储费用合计"], "分配合计": s_sum["仓储分配到订单合计"],
                 "未匹配费用组数": s_sum["仓储未匹配费用组数"], "订单组无费用组数": s_sum["仓储订单组无费用组数"],
                 "费用时间解析失败行数": s_sum["仓储费用时间解析失败行数"], "订单时间解析失败行数": s_sum["仓储订单时间解析失败行数"],
                 "订单时间偏移(月)": s_sum["订单时间偏移(月)"]},
            ])

            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                self._write_df(writer, out_final, "订单明细_含运费仓储费", save_path)
                self._write_df(writer, run_summary, "运行摘要", save_path)

                self._write_df(writer, f_cost, "表1_运费(筛选后)", save_path)
                self._write_df(writer, s_cost, "表1_仓储(筛选后)", save_path)

                if self.export_detail.get():
                    self._write_df(writer, f_order_detail, "运费_订单行明细", save_path)
                    self._write_df(writer, f_cost_row_detail, "运费_费用行到订单行", save_path)
                    self._write_df(writer, f_unmatched_orders, "运费_未匹配订单行(含原因)", save_path)
                    self._write_df(writer, f_unmatched_cost_keys, "运费_未匹配费用key(含原因)", save_path)
                    self._write_df(writer, f_unmatched_reason_stats, "运费_未匹配原因统计", save_path)

                    self._write_df(writer, s_order_detail, "仓储_订单行分摊明细", save_path)
                    self._write_df(writer, s_group_summary, "仓储_组汇总核对", save_path)
                    self._write_df(writer, s_unmatched_cost_groups, "仓储_未匹配费用组(含原因)", save_path)
                    self._write_df(writer, s_order_groups_missing_cost, "仓储_订单组无费用组(含原因)", save_path)
                    self._write_df(writer, s_cost_time_bad, "仓储_费用时间解析失败", save_path)
                    self._write_df(writer, s_order_time_bad, "仓储_订单时间解析失败", save_path)
                    self._write_df(writer, s_unmatched_reason_stats, "仓储_未匹配原因统计", save_path)
                    self._write_df(writer, s_cost_grouped, "仓储_费用组聚合(追溯)", save_path)

            self.log(f"[OK] 已导出：{save_path}")
            self.log("========== 运行结束 ==========\n")
            messagebox.showinfo("完成", f"已导出结果：\n{save_path}")

        except Exception as e:
            messagebox.showerror("运行失败", str(e))

if __name__ == "__main__":
    # 依赖：pip install pandas openpyxl
    app = App()
    app.mainloop()
