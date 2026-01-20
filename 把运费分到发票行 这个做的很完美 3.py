import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from typing import Optional, List, Tuple, Dict, Any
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
    """
    支持大小写不敏感匹配（发票表字段常是小写/不同大小写）
    """
    if not cols:
        return fallback
    s = set(cols)
    lower_map = {c.lower(): c for c in cols}
    for p in preferred:
        if p in s:
            return p
        pl = str(p).lower()
        if pl in lower_map:
            return lower_map[pl]
    return cols[0] if cols else fallback

# =========================
# Key 规范化（用于匹配，不改原列）
# =========================
def norm_key(series: pd.Series) -> pd.Series:
    s = series.astype(str).str.strip()
    s = s.replace("nan", "")
    s = s.str.replace(r"\.0$", "", regex=True)
    return s

# =========================
# 时间解析（支持 Period/Year: 003.2026）
# + 支持月份偏移（发票表 +N个月 -> 财年期间）
# =========================
def to_time_key(series: pd.Series, granularity: str, offset_months: int = 0) -> pd.Series:
    """
    - 发票表：11/17/2025 0:00（标准日期时间）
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
# 按币种修正权重（支持：GUI 手填固定汇率 或 选择汇率列）
# =========================
def build_weight_with_currency(
    inv: pd.DataFrame,
    weight_col: str,
    currency_col: str = "",
    fx_col: str = "",
    fx_value: Optional[float] = None,   # 固定汇率（GUI 手填），优先
    fx_currency: str = "USD",
    fx_mode: str = "mul",               # "mul" 或 "div"
) -> pd.Series:
    """
    返回用于分摊的权重序列：
    - 默认：权重 = weight_col（如 net_value / Net_Value）
    - 若提供 currency_col：当 currency == fx_currency (默认USD) 时
        * 如果 fx_value 不为空：用固定汇率换算
        * 否则如果 fx_col 有效：用该列换算
        * 否则：不换算
    """
    w = safe_float(inv[weight_col])

    if (not currency_col) or (currency_col not in inv.columns):
        return w

    cur = inv[currency_col].astype(str).str.strip().str.upper()
    mask = cur.eq(str(fx_currency).strip().upper())
    if not mask.any():
        return w

    mode = (fx_mode or "mul").strip().lower()
    mode = "div" if mode == "div" else "mul"

    # 1) 优先固定汇率
    if fx_value is not None:
        if mode == "div":
            if fx_value == 0:
                return w
            w.loc[mask] = w.loc[mask] / fx_value
        else:
            w.loc[mask] = w.loc[mask] * fx_value
        return w

    # 2) 再尝试用列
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
# 表1筛选：用一列区分物流费/仓储费
# =========================
def filter_by_type(df: pd.DataFrame, type_col: str, type_val: str) -> pd.DataFrame:
    if not type_col or type_col == "(不筛选)":
        return df.copy()
    if not type_val or type_val == "(不筛选)":
        return df.copy()
    return df[df[type_col].astype(str) == str(type_val)].copy()

# =========================
# 发票预聚合：按 订单号 + 订单行项目号
# =========================
def aggregate_invoice_by_order_item(
    df_inv_raw: pd.DataFrame,
    inv_order_col: str,
    inv_order_item_col: str,
    line_weight: pd.Series,             # 已换算后的原始发票行权重
    keep_first_cols: List[str],         # 聚合后保留的列（取first）
    weight_out_col: str = "__w_pre",    # 聚合权重列名
) -> pd.DataFrame:
    inv = df_inv_raw.copy()

    if (not inv_order_col) or (inv_order_col not in inv.columns):
        raise ValueError(f"发票表订单号列不存在：{inv_order_col}")
    if (not inv_order_item_col) or (inv_order_item_col not in inv.columns):
        raise ValueError(f"发票表订单行项目列不存在：{inv_order_item_col}")

    inv["__sd"] = norm_key(inv[inv_order_col])
    inv["__sdi"] = norm_key(inv[inv_order_item_col])
    inv["__w_line"] = safe_float(line_weight)

    # 追溯（可选，但建议保留，方便核对）
    inv["发票行ID(index)"] = inv.index
    inv["发票行号(Excel)"] = inv.index + 2

    def _join_int(x):
        return ",".join(map(str, x.tolist()))

    named_aggs = {}
    for c in keep_first_cols:
        if c in inv.columns:
            named_aggs[c] = (c, "first")

    inv_agg = inv.groupby(["__sd", "__sdi"], as_index=False).agg(
        **named_aggs,
        **{
            weight_out_col: ("__w_line", "sum"),
            "发票行数(聚合内)": ("__w_line", "size"),
            "发票行号列表": ("发票行号(Excel)", _join_int),
            "发票行ID列表": ("发票行ID(index)", _join_int),
        }
    )

    return inv_agg

# =========================
# 运费：仅按 订单号 + 行项目（2-key）分摊（带日志）
# =========================
def allocate_cost_by_order_item_with_logs(
    df_cost: pd.DataFrame,
    df_inv_agg: pd.DataFrame,
    cost_order_col: str,
    cost_order_item_col: str,
    cost_amount_col: str,
    weight_col: str,          # df_inv_agg里的权重列，比如 "__w_pre"
    output_col: str,
    zero_weight_strategy: str,
    sign_flip: bool = False,
):
    cost = df_cost.copy()
    inv = df_inv_agg.copy()

    # 行号追溯
    inv["发票聚合行ID(index)"] = inv.index
    inv["发票聚合行号(Excel)"] = inv.index + 2
    cost["费用行ID(index)"] = cost.index
    cost["费用行号(Excel)"] = cost.index + 2

    # 订单键
    if (not cost_order_col) or (cost_order_col not in cost.columns):
        raise ValueError(f"费用表订单号列不存在：{cost_order_col}")
    if (not cost_order_item_col) or (cost_order_item_col not in cost.columns):
        raise ValueError(f"费用表订单行项目列不存在：{cost_order_item_col}")
    if "__sd" not in inv.columns or "__sdi" not in inv.columns:
        raise ValueError("发票聚合表缺少 __sd/__sdi，请先做“按订单+行项目聚合”")

    cost["__sd"] = norm_key(cost[cost_order_col])
    cost["__sdi"] = norm_key(cost[cost_order_item_col])

    keys = ["__sd", "__sdi"]

    # 金额/权重
    cost["__amt_raw"] = safe_float(cost[cost_amount_col])
    cost["__amt"] = -cost["__amt_raw"] if sign_flip else cost["__amt_raw"]

    if (not weight_col) or (weight_col not in inv.columns):
        raise ValueError(f"发票聚合表权重列不存在：{weight_col}")
    inv["__w"] = safe_float(inv[weight_col])

    # 发票组权重汇总（按订单行项目）
    inv_grp = inv.groupby(keys, as_index=False).agg(
        组内权重和=("__w", "sum"),
        组内行数=("__w", "size"),
    )
    inv2 = inv.merge(inv_grp, on=keys, how="left")
    denom = inv2["组内权重和"].replace({0.0: pd.NA})
    inv2["分摊比例"] = (inv2["__w"] / denom).fillna(0.0)

    # 费用组汇总（按订单行项目）
    grp_cost = cost.groupby(keys, as_index=False).agg(
        组费用=("__amt", "sum"),
        组费用原始合计=("__amt_raw", "sum"),
        费用行号列表=("费用行号(Excel)", lambda x: ",".join(map(str, x.tolist()))),
        费用行ID列表=("费用行ID(index)", lambda x: ",".join(map(str, x.tolist()))),
        费用行数=("费用行ID(index)", "size"),
    )

    # merge & 分摊
    out = inv2.merge(grp_cost, on=keys, how="left")
    out["组费用"] = out["组费用"].fillna(0.0)
    out["组费用原始合计"] = out["组费用原始合计"].fillna(0.0)
    out["费用行号列表"] = out["费用行号列表"].fillna("")
    out["费用行ID列表"] = out["费用行ID列表"].fillna("")
    out["费用行数"] = out["费用行数"].fillna(0)

    out[output_col] = out["组费用"] * out["分摊比例"]

    # 权重和=0策略
    if zero_weight_strategy == "equal":
        mask = out["组内权重和"] == 0
        if mask.any():
            denom_rows = out.loc[mask, "组内行数"].replace({0: pd.NA})
            out.loc[mask, output_col] = (out.loc[mask, "组费用"] / denom_rows).fillna(0.0)

    # 未匹配费用组（费用组存在但发票组不存在）
    inv_group_set = set(zip(inv_grp["__sd"], inv_grp["__sdi"]))
    grp_cost["是否匹配到发票组"] = grp_cost.apply(
        lambda r: (r["__sd"], r["__sdi"]) in inv_group_set, axis=1
    )
    unmatched_cost_groups = grp_cost[~grp_cost["是否匹配到发票组"]].copy()
    if len(unmatched_cost_groups):
        unmatched_cost_groups["未匹配原因"] = "发票侧不存在该订单+行项目组合"
        unmatched_cost_groups["建议检查"] = "检查订单号/行项目列选择是否正确，或编码空格/前导零差异"

    # 发票组无费用组
    grp_cost_keys = grp_cost[keys + ["组费用"]].copy()
    inv_groups_missing_cost = inv_grp.merge(grp_cost_keys, on=keys, how="left")
    inv_groups_missing_cost = inv_groups_missing_cost[inv_groups_missing_cost["组费用"].isna()].copy()
    inv_groups_missing_cost["未匹配原因"] = "发票组存在但费用组不存在/缺失"
    inv_groups_missing_cost["建议检查"] = "检查费用表筛选/字段一致性"
    inv_groups_missing_cost.drop(columns=["组费用"], inplace=True, errors="ignore")

    unmatched_reason_stats = (
        unmatched_cost_groups["未匹配原因"].value_counts(dropna=False)
        .rename_axis("未匹配原因").reset_index(name="数量")
        if len(unmatched_cost_groups) else pd.DataFrame(columns=["未匹配原因", "数量"])
    )

    # 明细表（发票聚合行粒度）
    inv_detail_cols = [
        "发票聚合行ID(index)", "发票聚合行号(Excel)",
        "__sd", "__sdi",
        weight_col, "__w",
        "组内权重和", "组内行数", "分摊比例",
        "组费用", "组费用原始合计",
        "费用行号列表", "费用行ID列表", "费用行数",
        output_col
    ]
    inv_detail_cols = [c for c in inv_detail_cols if c in out.columns]
    inv_detail = out[inv_detail_cols].copy()
    inv_detail["是否取反"] = "是" if sign_flip else "否"
    inv_detail["权重和=0策略"] = zero_weight_strategy
    inv_detail["匹配键"] = "+".join(keys)

    group_summary = out.groupby(keys, as_index=False).agg(
        发票聚合行数=("发票聚合行ID(index)", "size"),
        组内权重和=("组内权重和", "first"),
        组费用=("组费用", "first"),
        分摊合计=(output_col, "sum"),
        费用行号列表=("费用行号列表", "first"),
        费用行ID列表=("费用行ID列表", "first"),
        费用行数=("费用行数", "first")
    )
    group_summary["差额(组费用-分摊)"] = group_summary["组费用"] - group_summary["分摊合计"]
    group_summary["是否取反"] = "是" if sign_flip else "否"
    group_summary["匹配键"] = "+".join(keys)

    # 主输出：按 df_inv_agg index 对齐
    alloc_series = out.set_index("发票聚合行ID(index)")[output_col].reindex(df_inv_agg.index).fillna(0.0)

    summary = {
        "模块": output_col,
        "费用原始合计": float(cost["__amt_raw"].sum()),
        "费用计算合计(含取反)": float(cost["__amt"].sum()),
        "分摊到发票合计": float(alloc_series.sum()),
        "费用行数": int(len(cost)),
        "费用组数": int(len(grp_cost)),
        "未匹配费用组数": int(len(unmatched_cost_groups)),
        "发票行数(聚合行项目)": int(len(inv)),
        "发票组无费用组数": int(len(inv_groups_missing_cost)),
        "是否取反": "是" if sign_flip else "否",
        "权重列": weight_col,
        "权重和=0策略": zero_weight_strategy,
        "匹配键": "+".join(keys),
    }

    return (
        alloc_series, summary,
        inv_detail, group_summary,
        unmatched_cost_groups, inv_groups_missing_cost,
        unmatched_reason_stats,
        grp_cost
    )

# =========================
# 未匹配原因（费用组 -> 发票组）：支持动态 keys（3键/5键）
# =========================
def explain_unmatched_cost_groups(
    unmatched_groups: pd.DataFrame,
    inv_df: pd.DataFrame,
    inv_month_offset: int,
    keys: List[str],
):
    if unmatched_groups is None or len(unmatched_groups) == 0:
        return unmatched_groups

    inv_full = set(zip(*[inv_df[k] for k in keys]))
    keys_wo_time = [k for k in keys if k != "__t"]
    inv_no_time = set(zip(*[inv_df[k] for k in keys_wo_time])) if keys_wo_time else set()

    reasons, hints = [], []
    for _, r in unmatched_groups.iterrows():
        t = r.get("__t", pd.NaT)

        if "__t" in keys and pd.isna(t):
            reasons.append("费用组时间解析失败")
            hints.append("检查费用表时间列（Period/Year 等）是否都能解析；异常行见“*_费用时间解析失败”")
            continue

        k_full = tuple(r[k] for k in keys)
        k_no_time = tuple(r[k] for k in keys_wo_time) if keys_wo_time else tuple()

        if ("__t" in keys) and (k_no_time in inv_no_time) and (k_full not in inv_full):
            reasons.append("同组合存在，但月份/时间对不上")
            hints.append(f"检查“发票时间偏移（月）”是否正确（当前={inv_month_offset}），以及时间粒度是否为 month")
            continue

        if k_no_time not in inv_no_time:
            reasons.append("发票侧不存在该SKU+客户组合")
            hints.append("可能 SKU/客户列选错，或编码存在空格/前导零差异")
            continue

        reasons.append("未知原因")
        hints.append("建议检查筛选、时间偏移、字段选择与编码格式")

    out = unmatched_groups.copy()
    out["未匹配原因"] = reasons
    out["建议检查"] = hints
    return out

# =========================
# 核心：按 keys 聚合费用，再按发票权重分摊（用于仓储费：时间+SKU+客户）
# =========================
def allocate_cost_by_keys_with_logs(
    df_cost: pd.DataFrame,
    df_inv: pd.DataFrame,
    cost_time_col: str, cost_sku_col: str, cost_cust_col: str, cost_amount_col: str,
    inv_time_col: str, inv_sku_col: str, inv_cust_col: str, weight_col: str,
    output_col: str,
    time_granularity: str,
    zero_weight_strategy: str,
    inv_month_offset: int,
    sign_flip: bool = False,

    # 货币换算（仓储费这里通常关闭：inv_currency_col=""）
    inv_currency_col: str = "",
    inv_fx_col: str = "",
    inv_fx_mode: str = "mul",
    inv_fx_value: Optional[float] = None,

    # 物流费的订单键在本版本里不走这里
    use_order_keys: bool = False,
    cost_order_col: str = "",
    cost_order_item_col: str = "",
    inv_order_col: str = "",
    inv_order_item_col: str = "",
):
    cost = df_cost.copy()
    inv = df_inv.copy()

    # 行号追溯（这里的“发票行”是聚合行项目行）
    inv["发票行ID(index)"] = inv.index
    inv["发票行号(Excel)"] = inv.index + 2
    cost["费用行ID(index)"] = cost.index
    cost["费用行号(Excel)"] = cost.index + 2

    # 时间key
    cost["__t"] = to_time_key(cost[cost_time_col], time_granularity, offset_months=0)
    inv["__t"] = to_time_key(inv[inv_time_col], time_granularity, offset_months=inv_month_offset)

    # SKU/客户key
    cost["__m"] = norm_key(cost[cost_sku_col])
    cost["__c"] = norm_key(cost[cost_cust_col])
    inv["__m"] = norm_key(inv[inv_sku_col])
    inv["__c"] = norm_key(inv[inv_cust_col])

    base_keys = ["__t", "__m", "__c"]
    keys = base_keys

    # 金额/权重
    cost["__amt_raw"] = safe_float(cost[cost_amount_col])
    cost["__amt"] = -cost["__amt_raw"] if sign_flip else cost["__amt_raw"]

    # 仓储费：建议这里不再二次换算（inv_currency_col=""）
    if inv_currency_col:
        inv["__w"] = build_weight_with_currency(
            inv=inv,
            weight_col=weight_col,
            currency_col=inv_currency_col,
            fx_col=inv_fx_col,
            fx_value=inv_fx_value,
            fx_currency="USD",
            fx_mode=inv_fx_mode,
        )
    else:
        inv["__w"] = safe_float(inv[weight_col])

    # 时间解析失败明细
    cost_time_bad = cost[cost["__t"].isna()][["费用行ID(index)", "费用行号(Excel)", cost_time_col]].copy()
    if len(cost_time_bad):
        cost_time_bad["原因"] = "费用时间无法解析（无法转成日期/期间）"

    inv_time_bad = inv[inv["__t"].isna()][["发票行ID(index)", "发票行号(Excel)", inv_time_col]].copy()
    if len(inv_time_bad):
        inv_time_bad["原因"] = f"发票时间无法解析（无法转成日期；已设置偏移 {inv_month_offset} 个月）"

    # 发票组权重汇总
    inv_grp = inv.groupby(keys, as_index=False).agg(
        组内权重和=("__w", "sum"),
        组内行数=("__w", "size"),
    )
    inv2 = inv.merge(inv_grp, on=keys, how="left")
    denom = inv2["组内权重和"].replace({0.0: pd.NA})
    inv2["分摊比例"] = (inv2["__w"] / denom).fillna(0.0)

    # 费用组汇总
    grp_cost = cost.groupby(keys, as_index=False).agg(
        组费用=("__amt", "sum"),
        组费用原始合计=("__amt_raw", "sum"),
        费用行号列表=("费用行号(Excel)", lambda x: ",".join(map(str, x.tolist()))),
        费用行ID列表=("费用行ID(index)", lambda x: ",".join(map(str, x.tolist()))),
        费用行数=("费用行ID(index)", "size"),
    )

    # merge & 分摊
    out = inv2.merge(grp_cost, on=keys, how="left")
    out["组费用"] = out["组费用"].fillna(0.0)
    out["组费用原始合计"] = out["组费用原始合计"].fillna(0.0)
    out["费用行号列表"] = out["费用行号列表"].fillna("")
    out["费用行ID列表"] = out["费用行ID列表"].fillna("")
    out["费用行数"] = out["费用行数"].fillna(0)

    out[output_col] = out["组费用"] * out["分摊比例"]

    # 权重和=0策略
    if zero_weight_strategy == "equal":
        mask = out["组内权重和"] == 0
        if mask.any():
            denom_rows = out.loc[mask, "组内行数"].replace({0: pd.NA})
            out.loc[mask, output_col] = (out.loc[mask, "组费用"] / denom_rows).fillna(0.0)

    # 未匹配费用组（费用组存在但发票组不存在）
    inv_group_set = set(zip(*[inv_grp[k] for k in keys]))
    grp_cost["是否匹配到发票组"] = grp_cost.apply(lambda r: tuple(r[k] for k in keys) in inv_group_set, axis=1)
    unmatched_cost_groups = grp_cost[~grp_cost["是否匹配到发票组"]].copy()
    unmatched_cost_groups = explain_unmatched_cost_groups(unmatched_cost_groups, inv, inv_month_offset, keys)
    unmatched_cost_groups["发票时间偏移(月)"] = int(inv_month_offset)

    # 发票组无费用组
    grp_cost_keys = grp_cost[keys + ["组费用"]].copy()
    inv_groups_missing_cost = inv_grp.merge(grp_cost_keys, on=keys, how="left")
    inv_groups_missing_cost = inv_groups_missing_cost[inv_groups_missing_cost["组费用"].isna()].copy()
    inv_groups_missing_cost["未匹配原因"] = "发票组存在但费用组不存在/缺失"
    inv_groups_missing_cost["建议检查"] = f"检查费用表筛选/字段一致性，以及发票时间偏移（月）={inv_month_offset} 是否正确"
    inv_groups_missing_cost["发票时间偏移(月)"] = int(inv_month_offset)
    inv_groups_missing_cost.drop(columns=["组费用"], inplace=True, errors="ignore")

    unmatched_reason_stats = (
        unmatched_cost_groups["未匹配原因"].value_counts(dropna=False)
        .rename_axis("未匹配原因").reset_index(name="数量")
        if len(unmatched_cost_groups) else pd.DataFrame(columns=["未匹配原因", "数量"])
    )

    # 明细表字段
    inv_detail_cols = [
        "发票行ID(index)", "发票行号(Excel)",
        inv_time_col, "__t",
        inv_sku_col, "__m",
        inv_cust_col, "__c",
        weight_col, "__w",
        "组内权重和", "组内行数", "分摊比例",
        "组费用", "组费用原始合计",
        "费用行号列表", "费用行ID列表", "费用行数",
        output_col
    ]
    inv_detail_cols = [c for c in inv_detail_cols if c in out.columns]
    inv_detail = out[inv_detail_cols].copy()
    inv_detail["发票时间偏移(月)"] = int(inv_month_offset)
    inv_detail["是否取反"] = "是" if sign_flip else "否"
    inv_detail["权重和=0策略"] = zero_weight_strategy
    inv_detail["匹配键"] = "+".join(keys)

    group_summary = out.groupby(keys, as_index=False).agg(
        发票行数=("发票行ID(index)", "size"),
        组内权重和=("组内权重和", "first"),
        组费用=("组费用", "first"),
        分摊合计=(output_col, "sum"),
        费用行号列表=("费用行号列表", "first"),
        费用行ID列表=("费用行ID列表", "first"),
        费用行数=("费用行数", "first")
    )
    group_summary["差额(组费用-分摊)"] = group_summary["组费用"] - group_summary["分摊合计"]
    group_summary["发票时间偏移(月)"] = int(inv_month_offset)
    group_summary["是否取反"] = "是" if sign_flip else "否"
    group_summary["匹配键"] = "+".join(keys)

    # 主输出：只把 output_col 带回发票表（按 index 对齐）
    alloc_series = out.set_index("发票行ID(index)")[output_col].reindex(df_inv.index).fillna(0.0)

    summary = {
        "模块": output_col,
        "费用原始合计": float(cost["__amt_raw"].sum()),
        "费用计算合计(含取反)": float(cost["__amt"].sum()),
        "分摊到发票合计": float(alloc_series.sum()),
        "费用行数": int(len(cost)),
        "费用组数": int(len(grp_cost)),
        "未匹配费用组数": int(len(unmatched_cost_groups)),
        "发票行数": int(len(inv)),
        "发票组无费用组数": int(len(inv_groups_missing_cost)),
        "费用时间解析失败行数": int(len(cost_time_bad)),
        "发票时间解析失败行数": int(len(inv_time_bad)),
        "发票时间偏移(月)": int(inv_month_offset),
        "是否取反": "是" if sign_flip else "否",
        "时间粒度": time_granularity,
        "权重列": weight_col,
        "权重和=0策略": zero_weight_strategy,
        "匹配键": "+".join(keys),
    }

    return (
        alloc_series, summary,
        inv_detail, group_summary,
        unmatched_cost_groups, inv_groups_missing_cost,
        cost_time_bad, inv_time_bad,
        unmatched_reason_stats,
        grp_cost
    )

# =========================
# GUI
# =========================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("物流费+仓储费：最终输出=发票按订单+行项目聚合后结果（物流费按订单+行项目分摊）")
        self.geometry("1460x1020")

        self.df1 = None  # 费用表
        self.df2 = None  # 发票表
        self.path1 = tk.StringVar()
        self.path2 = tk.StringVar()

        # 物流费是否取反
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
        frm_files = ttk.LabelFrame(self, text="1) 选择两张表（表1=费用表；表2=发票表 csv/excel）")
        frm_files.pack(fill="x", padx=10, pady=8)

        ttk.Label(frm_files, text="表1（费用表）:").grid(row=0, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path1, width=118).grid(row=0, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_table1).grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(frm_files, text="表2（发票表）:").grid(row=1, column=0, sticky="w", padx=6, pady=6)
        ttk.Entry(frm_files, textvariable=self.path2, width=118).grid(row=1, column=1, sticky="we", padx=6, pady=6)
        ttk.Button(frm_files, text="浏览...", command=self.load_table2).grid(row=1, column=2, padx=6, pady=6)

        frm_files.columnconfigure(1, weight=1)

        frm_type = ttk.LabelFrame(self, text="2) 费用类型（用一列区分：物流费/仓储费）")
        frm_type.pack(fill="x", padx=10, pady=8)

        self.type_col = tk.StringVar(value="Account Number")
        self.freight_type_val = tk.StringVar(value="4017130")  # 物流费
        self.storage_type_val = tk.StringVar(value="4017100")  # 仓储费

        ttk.Label(frm_type, text="类型列（表1）:").grid(row=0, column=0, padx=6, pady=6, sticky="w")
        self.cb_type_col = ttk.Combobox(frm_type, textvariable=self.type_col, width=40, state="readonly")
        self.cb_type_col.grid(row=0, column=1, padx=6, pady=6, sticky="w")
        ttk.Button(frm_type, text="刷新类型值", command=self.refresh_type_values).grid(row=0, column=2, padx=6, pady=6)

        ttk.Label(frm_type, text="物流费对应的值:").grid(row=1, column=0, padx=6, pady=6, sticky="w")
        self.cb_freight_val = ttk.Combobox(frm_type, textvariable=self.freight_type_val, width=40, state="readonly")
        self.cb_freight_val.grid(row=1, column=1, padx=6, pady=6, sticky="w")

        ttk.Label(frm_type, text="仓储费对应的值:").grid(row=1, column=2, padx=6, pady=6, sticky="w")
        self.cb_storage_val = ttk.Combobox(frm_type, textvariable=self.storage_type_val, width=40, state="readonly")
        self.cb_storage_val.grid(row=1, column=3, padx=6, pady=6, sticky="w")

        self.frm_cfg = ttk.LabelFrame(self, text="3) 字段映射（最终输出=发票按订单+行项目聚合后的表）")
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
            title="选择表2（发票表）",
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

        frm = ttk.LabelFrame(self.frm_cfg, text="字段映射（先把发票表按订单+行项目聚合，再分摊）")
        frm.pack(fill="x", padx=8, pady=6)

        # 费用表
        self.cost_time = tk.StringVar(value=pick_col(cols1, ["Period/Year", "Posting Date", "Document Date", "日期", "期间"], cols1[0] if cols1 else ""))
        self.cost_sku  = tk.StringVar(value=pick_col(cols1, ["Product Sold", "Material", "SKU", "物料", "物料号"], cols1[0] if cols1 else ""))
        self.cost_cust = tk.StringVar(value=pick_col(cols1, ["Customer", "Ship-to", "Sold-to", "客户", "客户号"], cols1[0] if cols1 else ""))
        self.cost_amt  = tk.StringVar(value=pick_col(cols1, ["Amount in Company Code Currency", "Amount", "金额"], cols1[0] if cols1 else ""))

        # 发票表（用于聚合 + 仓储费匹配）
        self.inv_time = tk.StringVar(value=pick_col(cols2, ["Billing_Date", "ih_inv_date", "idh_line_date", "inv_date", "invoice_date", "document_date"], cols2[0] if cols2 else ""))
        self.inv_sku  = tk.StringVar(value=pick_col(cols2, ["Material", "material", "sku", "VBAP-Material"], cols2[0] if cols2 else ""))
        self.inv_cust = tk.StringVar(value=pick_col(cols2, ["Sold_to_Party", "sold_to_party", "Payer", "payer", "Ship_to_Party", "ship_to_party", "Bill_to_Party", "bill_to_party", "customer"], cols2[0] if cols2 else ""))
        self.weight_col = tk.StringVar(value=pick_col(cols2, ["Net_Value", "net_value", "amount", "金额", "Net Value"], cols2[0] if cols2 else ""))

        # ✅ 订单号 + 行项目（用于发票聚合 + 物流费匹配）
        self.cost_order = tk.StringVar(value=pick_col(cols1, ["Sales_document", "Sales Document", "Reference_document", "Reference Document", "Order", "订单号"], ""))
        self.cost_order_item = tk.StringVar(value=pick_col(cols1, ["Sales_Document_Item", "Sales Document Item", "Reference_Item", "Reference Item", "Item", "行项目"], ""))

        self.inv_order = tk.StringVar(value=pick_col(cols2, ["Sales_document", "sales_document"], ""))
        self.inv_order_item = tk.StringVar(value=pick_col(cols2, ["Sales_Document_Item", "sales_document_item"], ""))

        # ✅ 币种/汇率（用于“原始发票行权重”换算，再聚合）
        self.inv_currency = tk.StringVar(value=pick_col(cols2, ["Document_Currency", "document_currency", "currency", "Currency", "CURR"], ""))
        self.inv_fx_value = tk.StringVar(value="")  # GUI 手填固定汇率（留空=不启用）
        self.inv_fx_col   = tk.StringVar(value=pick_col(cols2, ["fx_rate", "exchange_rate", "ex_rate", "rate", "汇率"], ""))
        self.inv_fx_mode  = tk.StringVar(value="mul")  # mul/div

        # 输出列名（固定两列，但允许改名）
        self.freight_out = tk.StringVar(value="物流费")
        self.storage_out = tk.StringVar(value="仓储费")

        # 参数
        self.time_gran = tk.StringVar(value="month")
        self.zero_strategy = tk.StringVar(value="equal")
        self.inv_month_offset = tk.StringVar(value="4")  # 默认财年+4

        r = 0
        ttk.Label(frm, text="费用表 时间列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.cost_time, values=cols1, width=34, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="发票表 时间列:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.inv_time, values=cols2, width=34, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm, text="费用表 SKU列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.cost_sku, values=cols1, width=34, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="发票表 SKU列(Material):").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.inv_sku, values=cols2, width=34, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm, text="费用表 客户列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.cost_cust, values=cols1, width=34, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="发票表 客户列(Sold_to_Party):").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.inv_cust, values=cols2, width=34, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm, text="费用表 金额列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.cost_amt, values=cols1, width=34, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="发票表 权重列(Net_Value):").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.weight_col, values=cols2, width=34, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        # ✅ 订单号/行项目：用于发票聚合 + 运费2-key
        r += 1
        ttk.Label(frm, text="费用表 订单号列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.cost_order, values=[""] + cols1, width=34, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="发票表 订单号列(Sales_document):").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.inv_order, values=[""] + cols2, width=34, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm, text="费用表 订单行项目列:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.cost_order_item, values=[""] + cols1, width=34, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="发票表 订单行项目列(Sales_Document_Item):").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.inv_order_item, values=[""] + cols2, width=34, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        # ✅ 币种列 + USD 固定汇率（用于权重换算）
        r += 1
        ttk.Label(frm, text="发票表 币种列(Document_Currency):").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.inv_currency, values=[""] + cols2, width=34, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="USD固定汇率(手填，可空):").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Entry(frm, textvariable=self.inv_fx_value, width=16).grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm, text="USD汇率列(可选):").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.inv_fx_col, values=[""] + cols2, width=34, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="汇率模式:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.inv_fx_mode, values=["mul", "div"], width=12, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm, text="时间粒度:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.time_gran, values=["raw", "date", "month"], width=12, state="readonly").grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="权重和=0策略:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Combobox(frm, textvariable=self.zero_strategy, values=["equal", "zero"], width=12, state="readonly").grid(row=r, column=3, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm, text="发票时间偏移（月）:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Entry(frm, textvariable=self.inv_month_offset, width=14).grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="（例如 +4 对齐财年）").grid(row=r, column=2, padx=6, pady=6, sticky="w")

        r += 1
        ttk.Label(frm, text="输出列名（物流费）:").grid(row=r, column=0, padx=6, pady=6, sticky="w")
        ttk.Entry(frm, textvariable=self.freight_out, width=36).grid(row=r, column=1, padx=6, pady=6, sticky="w")
        ttk.Label(frm, text="输出列名（仓储费）:").grid(row=r, column=2, padx=6, pady=6, sticky="w")
        ttk.Entry(frm, textvariable=self.storage_out, width=36).grid(row=r, column=3, padx=6, pady=6, sticky="w")

        # 物流费取反按钮
        r += 1
        ttk.Button(frm, text="物流费正负号取反（一键）", command=self.toggle_freight_flip).grid(
            row=r, column=0, padx=6, pady=6, sticky="w"
        )
        self.lbl_freight_flip_status = ttk.Label(frm, text="")
        self.lbl_freight_flip_status.grid(row=r, column=1, padx=6, pady=6, sticky="w")
        self._update_freight_flip_label()

        # 可选：总费用
        frm_t = ttk.LabelFrame(self.frm_cfg, text="可选：生成总费用列（在聚合后的发票表上）")
        frm_t.pack(fill="x", padx=8, pady=6)

        self.make_total = tk.BooleanVar(value=True)
        self.total_col = tk.StringVar(value="总费用(物流+仓储)")

        ttk.Checkbutton(frm_t, text="生成总费用列", variable=self.make_total).grid(row=0, column=0, padx=6, pady=6, sticky="w")
        ttk.Label(frm_t, text="总费用列名:").grid(row=0, column=1, padx=6, pady=6, sticky="w")
        ttk.Entry(frm_t, textvariable=self.total_col, width=40).grid(row=0, column=2, padx=6, pady=6, sticky="w")

    def preview(self):
        if self.df1 is None or self.df2 is None:
            messagebox.showinfo("提示", "请先加载两张表。")
            return
        self.log("\n--- 表1(费用表) head(5) ---")
        self.log(self.df1.head(5).to_string(index=False))
        self.log("\n--- 表2(发票表) head(5) ---")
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

            # 发票时间偏移
            try:
                inv_month_offset = int(str(self.inv_month_offset.get()).strip())
            except Exception:
                messagebox.showerror("参数错误", "发票时间偏移（月）必须是整数，例如 4 或 -4")
                return

            # USD 固定汇率（可空）
            inv_fx_value: Optional[float] = None
            fx_value_str = (self.inv_fx_value.get() or "").strip()
            if fx_value_str != "":
                try:
                    inv_fx_value = float(fx_value_str)
                except Exception:
                    messagebox.showerror("参数错误", "USD固定汇率必须是数字，例如 7.23（留空则不启用固定汇率）")
                    return

            # 物流费取反开关
            freight_flip = bool(self.freight_sign_flip.get())

            type_col = self.type_col.get()
            f_val = self.freight_type_val.get()
            s_val = self.storage_type_val.get()

            df1 = self.df1.copy()
            df2 = self.df2.copy()

            f_cost = filter_by_type(df1, type_col, f_val)  # 物流费
            s_cost = filter_by_type(df1, type_col, s_val)  # 仓储费

            freight_col = (self.freight_out.get().strip() or "物流费")
            storage_col = (self.storage_out.get().strip() or "仓储费")

            inv_currency_col = (self.inv_currency.get() or "").strip()
            inv_fx_col = (self.inv_fx_col.get() or "").strip()
            inv_fx_mode = (self.inv_fx_mode.get() or "mul").strip()

            cost_order_col = (self.cost_order.get() or "").strip()
            cost_order_item_col = (self.cost_order_item.get() or "").strip()
            inv_order_col = (self.inv_order.get() or "").strip()
            inv_order_item_col = (self.inv_order_item.get() or "").strip()

            self.log(f"[INFO] 类型列={type_col}；物流费值={f_val}；仓储费值={s_val}")
            self.log(f"[INFO] 物流费是否取反：{'是' if freight_flip else '否'}")
            self.log(f"[INFO] 发票时间偏移（月）={inv_month_offset}；时间粒度={self.time_gran.get()}；权重列={self.weight_col.get()}；权重和=0策略={self.zero_strategy.get()}")
            self.log(f"[INFO] 发票客户列={self.inv_cust.get()}（已按 Sold_to_Party 优先）")
            self.log(f"[INFO] 币种列={inv_currency_col or '(未设置)'}；USD固定汇率={'(未启用)' if inv_fx_value is None else inv_fx_value}；USD汇率列={inv_fx_col or '(未设置)'}；汇率模式={inv_fx_mode}")
            self.log(f"[INFO] 订单匹配列：费用表订单={cost_order_col or '(空)'}；费用表行项目={cost_order_item_col or '(空)'}；发票表订单={inv_order_col or '(空)'}；发票表行项目={inv_order_item_col or '(空)'}")
            self.log(f"[INFO] 表1筛选后：物流费行={len(f_cost)}，仓储费行={len(s_cost)}；表2发票行={len(df2)}")

            # =========
            # 0) 发票行权重先换算（按币种/汇率），再聚合到订单+行项目
            # =========
            if (not inv_order_col) or (not inv_order_item_col):
                raise ValueError("请在GUI里选择发票表的订单号列 & 订单行项目列（用于聚合与物流费分摊）")

            line_weight = build_weight_with_currency(
                inv=df2,
                weight_col=self.weight_col.get(),
                currency_col=inv_currency_col,
                fx_col=inv_fx_col,
                fx_value=inv_fx_value,
                fx_currency="USD",
                fx_mode=inv_fx_mode,
            )

            keep_cols = [
                inv_order_col, inv_order_item_col,   # ✅ 输出要保留订单信息
                self.inv_time.get(),
                self.inv_sku.get(),
                self.inv_cust.get(),
            ]
            if inv_currency_col:
                keep_cols.append(inv_currency_col)

            inv_agg = aggregate_invoice_by_order_item(
                df_inv_raw=df2,
                inv_order_col=inv_order_col,
                inv_order_item_col=inv_order_item_col,
                line_weight=line_weight,
                keep_first_cols=keep_cols,
                weight_out_col="__w_pre",
            )
            self.log(f"[INFO] 发票已按订单+行项目聚合：聚合行数={len(inv_agg)}（原始发票行数={len(df2)}）")

            # =========
            # 1) 物流费：2-key（订单号+行项目）分摊到 inv_agg
            # =========
            (freight_series, freight_sum,
             freight_inv_detail, freight_group_summary,
             freight_unmatched_cost_groups, freight_inv_groups_missing_cost,
             freight_unmatched_reason_stats,
             freight_cost_grouped) = allocate_cost_by_order_item_with_logs(
                df_cost=f_cost,
                df_inv_agg=inv_agg,
                cost_order_col=cost_order_col,
                cost_order_item_col=cost_order_item_col,
                cost_amount_col=self.cost_amt.get(),
                weight_col="__w_pre",
                output_col=freight_col,
                zero_weight_strategy=self.zero_strategy.get(),
                sign_flip=freight_flip,
            )

            self.log(f"[物流费] 费用原始合计={freight_sum['费用原始合计']:.2f}；费用计算合计={freight_sum['费用计算合计(含取反)']:.2f}；分摊合计={freight_sum['分摊到发票合计']:.2f}")
            self.log(f"[物流费] 未匹配费用组={freight_sum['未匹配费用组数']}；发票组无费用={freight_sum['发票组无费用组数']}")
            self.log(f"[物流费] 匹配键={freight_sum['匹配键']}")

            # =========
            # 2) 仓储费：按原逻辑（时间+SKU+客户）在“聚合后的 inv_agg”上分摊
            #    注意：权重列用 "__w_pre"；不再二次做币种换算
            # =========
            (storage_series, storage_sum,
             storage_inv_detail, storage_group_summary,
             storage_unmatched_cost_groups, storage_inv_groups_missing_cost,
             storage_cost_time_bad, storage_inv_time_bad,
             storage_unmatched_reason_stats, storage_cost_grouped) = allocate_cost_by_keys_with_logs(
                df_cost=s_cost,
                df_inv=inv_agg,
                cost_time_col=self.cost_time.get(),
                cost_sku_col=self.cost_sku.get(),
                cost_cust_col=self.cost_cust.get(),
                cost_amount_col=self.cost_amt.get(),
                inv_time_col=self.inv_time.get(),
                inv_sku_col=self.inv_sku.get(),
                inv_cust_col=self.inv_cust.get(),
                weight_col="__w_pre",
                output_col=storage_col,
                time_granularity=self.time_gran.get(),
                zero_weight_strategy=self.zero_strategy.get(),
                inv_month_offset=inv_month_offset,
                sign_flip=False,

                inv_currency_col="",   # ✅ 防止二次换算
                inv_fx_col="",
                inv_fx_mode="mul",
                inv_fx_value=None,

                use_order_keys=False,
            )

            self.log(f"[仓储费] 费用原始合计={storage_sum['费用原始合计']:.2f}；费用计算合计={storage_sum['费用计算合计(含取反)']:.2f}；分摊合计={storage_sum['分摊到发票合计']:.2f}")
            self.log(f"[仓储费] 未匹配费用组={storage_sum['未匹配费用组数']}；发票组无费用={storage_sum['发票组无费用组数']}；时间解析失败(费/票)={storage_sum['费用时间解析失败行数']}/{storage_sum['发票时间解析失败行数']}")
            self.log(f"[仓储费] 匹配键={storage_sum['匹配键']}")

            # =========
            # 3) 最终输出：就是聚合后的发票表 inv_agg（不再回写原始发票行）
            # =========
            out_final = inv_agg.copy()
            out_final[freight_col] = freight_series.values
            out_final[storage_col] = storage_series.values

            if self.make_total.get():
                tcol = self.total_col.get().strip() or "总费用"
                out_final[tcol] = safe_float(out_final[freight_col]) + safe_float(out_final[storage_col])
                self.log(f"[总费用] 已生成列：{tcol}")

            # 可选：把内部key列放前面，便于看
            front_cols = []
            for c in [inv_order_col, inv_order_item_col, "__sd", "__sdi", self.inv_time.get(), self.inv_sku.get(), self.inv_cust.get(), "__w_pre"]:
                if c and c in out_final.columns and c not in front_cols:
                    front_cols.append(c)
            remaining = [c for c in out_final.columns if c not in front_cols]
            out_final = out_final[front_cols + remaining]

            run_summary = pd.DataFrame([freight_sum, storage_sum])

            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                self._write_df(writer, out_final, "发票聚合_含物流仓储", save_path)
                self._write_df(writer, run_summary, "运行摘要", save_path)

                self._write_df(writer, f_cost, "表1_物流费(筛选后)", save_path)
                self._write_df(writer, s_cost, "表1_仓储费(筛选后)", save_path)

                # 也导出聚合后的发票表（不含分摊列）便于核对
                base_inv_agg = inv_agg.copy()
                self._write_df(writer, base_inv_agg, "发票_按订单行项目聚合", save_path)

                if self.export_detail.get():
                    # 物流费（2-key）
                    self._write_df(writer, freight_inv_detail, "物流费_聚合行分摊明细", save_path)
                    self._write_df(writer, freight_group_summary, "物流费_组汇总核对", save_path)
                    self._write_df(writer, freight_unmatched_cost_groups, "物流费_未匹配费用组(含原因)", save_path)
                    self._write_df(writer, freight_inv_groups_missing_cost, "物流费_发票组无费用(含原因)", save_path)
                    self._write_df(writer, freight_unmatched_reason_stats, "物流费_未匹配原因统计", save_path)
                    self._write_df(writer, freight_cost_grouped, "物流费_费用组聚合(追溯)", save_path)

                    # 仓储费（3-key：时间+SKU+客户）
                    self._write_df(writer, storage_inv_detail, "仓储费_聚合行分摊明细", save_path)
                    self._write_df(writer, storage_group_summary, "仓储费_组汇总核对", save_path)
                    self._write_df(writer, storage_unmatched_cost_groups, "仓储费_未匹配费用组(含原因)", save_path)
                    self._write_df(writer, storage_inv_groups_missing_cost, "仓储费_发票组无费用(含原因)", save_path)
                    self._write_df(writer, storage_cost_time_bad, "仓储费_费用时间解析失败", save_path)
                    self._write_df(writer, storage_inv_time_bad, "仓储费_发票时间解析失败", save_path)
                    self._write_df(writer, storage_unmatched_reason_stats, "仓储费_未匹配原因统计", save_path)
                    self._write_df(writer, storage_cost_grouped, "仓储费_费用组聚合(追溯)", save_path)

            self.log(f"[OK] 已导出：{save_path}")
            self.log("========== 运行结束 ==========\n")
            messagebox.showinfo("完成", f"已导出结果：\n{save_path}")

        except Exception as e:
            messagebox.showerror("运行失败", str(e))

if __name__ == "__main__":
    # 依赖：pip install pandas openpyxl
    app = App()
    app.mainloop()
