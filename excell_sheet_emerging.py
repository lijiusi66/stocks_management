from __future__ import annotations

from pathlib import Path
import re
import pandas as pd

from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows


# ==========================
# 可配置项
# ==========================
DATE_FORMAT = "%y%m%d"  # 250905
METRIC_MAP = {
    "份数": "份数",
    "成本": "成本",
    "收益": "收盘",   # 你表里用“收益”，我们输出统一叫“收盘”
    "收盘": "收盘",
    "收盘价": "收盘",
}
METRIC_ORDER = {"份数": 0, "成本": 1, "收盘": 2}
#评价指标编号
# 成本/收盘是否允许“后续补空”
# True  = 第一次为空(NaN)时，允许用后续sheet补上
# False = 永远只取第一次，即使为空也不补
ALLOW_FILL_IF_FIRST_IS_NA = True


# ==========================
# 工具函数
# ==========================
def _clean(x: object) -> str:
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return ""
    s = str(x)
    s = s.replace("\u3000", " ")
    s = re.sub(r"\s+", "", s)
    # 兜底：字符串 "nan"/"NaN" 也视为空
    if s.lower() == "nan":
        return ""
    return s

def _shares_to_cost_cols(df_shares: pd.DataFrame) -> pd.DataFrame:
    """把 '股票_份数' 列名转换为 '股票_成本'，用于作为平均成本分母的对齐表"""
    df = df_shares.copy()
    df.columns = [c[:-3] + "_成本" if c.endswith("_份数") else c for c in df.columns]
    return df


def _normalize_headers_and_cut_before_invest(raw: pd.DataFrame) -> pd.DataFrame:
    """
    raw: 已经 set_index(日期) 后的 DataFrame，列是 MultiIndex（两行表头）
    返回：
      - “投入”之前：只保留 份数/成本/收益(收盘)，列名=股票_份数/成本/收盘
      - “投入”之后：额外读入“资金”列，算出“市值”，“总资产”，“利润”
    """
    if not isinstance(raw.columns, pd.MultiIndex) or raw.columns.nlevels < 2:
        raise ValueError("表头不是两行（MultiIndex）。请确认读取时使用 header=[0,1]。")

    # 先做清洗（但保留一份“未ffill的版本”用于定位）
    lvl0_raw = pd.Series([_clean(x) for x in raw.columns.get_level_values(0)])
    lvl1_raw = pd.Series([_clean(x) for x in raw.columns.get_level_values(1)])

    # 把 Unnamed 当成空
    lvl0_raw = lvl0_raw.mask(lvl0_raw.str.startswith("Unnamed:"), "")
    lvl1_raw = lvl1_raw.mask(lvl1_raw.str.startswith("Unnamed:"), "")

    # ====== 1) 定位“投入”位置（用 raw 版本，避免被 ffill 影响）======
    invest_pos = None
    for i, (a, b) in enumerate(zip(lvl0_raw.tolist(), lvl1_raw.tolist())):
        if ("投入" in a) or ("投入" in b):
            invest_pos = i
            break

    # ====== 2) 定位“资金”列（只在投入之后找；同样用 raw 版本）======
    funds_pos = None
    if invest_pos is not None:
        for j in range(invest_pos + 1, len(lvl0_raw)):
            a, b = lvl0_raw.iloc[j], lvl1_raw.iloc[j]
            if ("资金" in a) or ("资金" in b):
                funds_pos = j
                break

    # ====== 3) 对“投入之前”那段，继续沿用你原来的 ffill 逻辑做股票名补全 ======
    lvl0 = lvl0_raw.copy()
    lvl1 = lvl1_raw.copy()

    lvl0 = lvl0.replace("", pd.NA).ffill().fillna("")

    end = invest_pos if invest_pos is not None else len(lvl0)
    kept_idx = []
    kept_names = []

    # 3.1 “投入之前”只保留 份数/成本/收盘
    for i in range(0, end):
        a = _clean(lvl0.iloc[i])
        b = _clean(lvl1.iloc[i])
        metric = METRIC_MAP.get(b)

        if (not a) or (metric is None):
            continue

        kept_idx.append(i)
        kept_names.append(f"{a}_{metric}")

    # 3.2 “投入之后”只额外保留 资金
    if funds_pos is not None:
        kept_idx.append(funds_pos)
        kept_names.append("资金")

    df = raw.iloc[:, kept_idx].copy()
    df.columns = kept_names

    # 全部转数值
    df = df.apply(lambda c: pd.to_numeric(c, errors="coerce"))

    # 重复列名合并（你原来的保护）
    if df.columns.duplicated().any():
        df = df.groupby(axis=1, level=0).sum(min_count=1)

    return df


def _split_metrics(df: pd.DataFrame):
    shares_cols = [c for c in df.columns if c.endswith("_份数")]
    cost_cols   = [c for c in df.columns if c.endswith("_成本")]
    close_cols  = [c for c in df.columns if c.endswith("_收盘")]
    return df[shares_cols], df[cost_cols], df[close_cols]

def _extract_funds(df: pd.DataFrame) -> pd.DataFrame | None:
    """从规范化后的 df 中取出资金列（如果存在），返回 DataFrame 形式便于 join/concat"""
    if "资金" not in df.columns:
        return None
    return df[["资金"]]
def _first_value_merge(left: pd.DataFrame, right: pd.DataFrame) -> pd.DataFrame:
    """
    成本/收盘合并策略：
    - 取首次读入（left 优先）
    - 若允许补空：left.combine_first(right)
    - 若不允许补空：直接返回 left（但要把 right 新增的列/日期补进来）
    """
    if left is None:
        return right
    if right is None:
        return left

    if ALLOW_FILL_IF_FIRST_IS_NA:
        # left优先，left为空才用right补
        return left.combine_first(right)

    # 不补空：left保持原值，但要对齐索引/列，把 right 中 left 没有的列补进来
    # 先扩展 left 的 index/columns
    new_index = left.index.union(right.index)
    new_cols = left.columns.union(right.columns)
    left2 = left.reindex(index=new_index, columns=new_cols)
    # 仅在 left2 为空且该列不存在时补列（这里我们不补空值，只补“左边没有的列的整列”）
    # 简化：对 left 没有的列，用 right 直接填充
    missing_cols = [c for c in right.columns if c not in left.columns]
    if missing_cols:
        left2.loc[:, missing_cols] = right.reindex(index=new_index, columns=missing_cols)
    return left2


def _reorder_columns_grouped(df: pd.DataFrame) -> pd.DataFrame:
    cols = [c for c in df.columns if c != "日期"]
    parsed = []

    # 资金以及汇总类列（股票总市值、股票总投入、盈利、资产总值）放在同一优先级
    summary_names = {"资金", "股票总市值", "股票总投入", "盈利", "资产总值"}

    for c in cols:
        c_str = str(c)
        c_clean = _clean(c_str)

        if "_" in c_str:
            stock, metric = c_str.rsplit("_", 1)
            stock_clean = _clean(stock)
            metric_clean = _clean(metric)
            metric_rank = METRIC_ORDER.get(metric_clean, 9)

            group_rank = 1 if stock_clean in summary_names else 0
            # 4元组： (组优先级, 股票名, 指标顺序, 原列名)
            parsed.append((group_rank, stock_clean, metric_rank, c_str))
        else:
            # 单列：例如“资金”
            group_rank = 1 if c_clean in summary_names else 0
            # 也保持4元组结构
            parsed.append((group_rank, c_clean, 99, c_str))

    parsed.sort(key=lambda x: (x[0], x[1], x[2], x[3]))
    ordered_cols = [t[3] for t in parsed]
    return df[["日期"] + ordered_cols].copy()


def write_grouped_excel(out_path: Path, out_sheet: str, out_df_flat: pd.DataFrame):
    """
    out_df_flat: 第一列是 '日期'，其余列名形如 '股票_份数' '股票_成本' '股票_收盘'
    输出：
      - 两行表头：第一行股票名（合并单元格），第二行指标名
      - 同一股票三列相邻
    """
    df = _reorder_columns_grouped(out_df_flat)

    ordered_cols = [c for c in df.columns if c != "日期"]

    top = ["日期"]
    bottom = [""]  # 日期下面留空
    for c in ordered_cols:
        if "_" in c:
            stock, metric = c.rsplit("_", 1)
            top.append(stock)
            bottom.append(metric)
        else:
            top.append(c)
            bottom.append("")

    wb = Workbook()
    ws = wb.active
    ws.title = out_sheet

    ws.append(top)
    ws.append(bottom)

    # 数据行
    for r in dataframe_to_rows(df, index=False, header=False):
        ws.append(r)

    # 合并第一行中同一股票的表头单元格（从B列开始）
    run_start = 2
    cur = top[1] if len(top) > 1 else None
    for j in range(2, len(top) + 2):  # 到 len(top)+1 的“哨兵”
        val = top[j-1] if j <= len(top) else None
        if j == len(top) + 1 or val != cur:
            if cur not in ("", None) and (j - run_start) >= 2:
                ws.merge_cells(start_row=1, start_column=run_start, end_row=1, end_column=j-1)
            cur = val
            run_start = j

    # 冻结窗格：保留两行表头 + 日期列
    ws.freeze_panes = "B3"

    wb.save(out_path)


# ==========================
# 主流程
def merge_workbook(
    excel_path: str | Path,
    out_sheet: str = "汇总",
    exclude_sheets=None,
    date_col_idx: int = 0,
    header_rows=(0, 1),
):
    excel_path = Path(excel_path).expanduser().resolve()
    if not excel_path.exists():
        raise FileNotFoundError(f"找不到文件：{excel_path}")

    out_path = excel_path.parent / f"{excel_path.stem}_汇总输出.xlsx"

    xls = pd.ExcelFile(excel_path)
    sheets = xls.sheet_names
    if exclude_sheets:
        sheets = [s for s in sheets if s not in set(exclude_sheets)]

    acc_shares = None      # 份数累加（分母）
    acc_cost_num = None    # 成本加权分子：Σ(成本*份数)
    acc_close = None       # 收盘：仍取首次（你的原逻辑    
    acc_funds = None 
    used = 0
    for s in sheets:
        raw = pd.read_excel(excel_path, sheet_name=s, header=list(header_rows)).dropna(how="all")
       # ===== 快速判断：是否含“投入 / 资金”关键词（杂项 sheet 直接跳过）=====
        headers_flat = (
    raw.columns.get_level_values(0).astype(str).str.cat(
        raw.columns.get_level_values(1).astype(str), sep=" "
    )
    if isinstance(raw.columns, pd.MultiIndex)
    else raw.columns.astype(str)
)

        if not any(("投入" in h or "资金" in h) for h in headers_flat):
            print(f"⏭ 跳过杂项 sheet：{s}")
            continue
        if raw.empty:
            continue

        date_col = raw.columns[date_col_idx]
        d = raw[date_col].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
        dt = pd.to_datetime(d, format=DATE_FORMAT, errors="coerce")

        raw = raw.loc[dt.notna()].copy()
        if raw.empty:
            continue

        raw[date_col] = dt[dt.notna()]
        raw = raw.set_index(date_col).sort_index()

        df = _normalize_headers_and_cut_before_invest(raw)
        if df.empty:
            continue

        shares, cost, close = _split_metrics(df)
        funds = _extract_funds(df)
        if funds is not None:
            acc_funds = funds if acc_funds is None else acc_funds.add(funds, fill_value=0)
        # ===== 1) 份数：按日期累加（分母）=====
        acc_shares = shares if acc_shares is None else acc_shares.add(shares, fill_value=0)

        # ===== 2) 成本：加权平均 =====
        # 分子：Σ(成本*份数)，按同名股票对齐
        # 先把 shares 的列名转成对应的 成本列名，便于逐列相乘
        shares_as_cost = _shares_to_cost_cols(shares)

        # cost 与 shares_as_cost 的列都像 '股票_成本'，可以直接对齐相乘
        cost_num = cost * shares_as_cost

        acc_cost_num = cost_num if acc_cost_num is None else acc_cost_num.add(cost_num, fill_value=0)

        # ===== 3) 收盘：仍按你原来的“首次优先/可补空”逻辑 =====
        acc_close = _first_value_merge(acc_close, close)

        used += 1

    if used == 0:
        print("⚠️ 没有发现包含“投入 / 资金”的有效 sheet，未生成汇总文件。")
        return None

    # ===== 计算平均成本：acc_cost_num / acc_shares =====
    shares_den = _shares_to_cost_cols(acc_shares)  # 分母列名对齐成 '股票_成本'
    acc_cost_avg = acc_cost_num.divide(shares_den).where(shares_den != 0)

    parts = [p for p in [acc_shares, acc_cost_avg, acc_close, acc_funds] if p is not None]
    acc = pd.concat(parts, axis=1).sort_index()

    # ===== 扩展汇总统计：股票总市值 / 股票总投入 / 盈利 / 资产总值 =====
    # 股票总市值：对每只股票（份数 * 收盘价）按行求和
    if (acc_shares is not None) and (acc_close is not None):
        shares_for_value = acc_shares.copy()
        close_for_value = acc_close.copy()
        # 列名统一成“股票名”，便于逐元素相乘
        shares_for_value.columns = [c[:-3] if c.endswith("_份数") else c for c in shares_for_value.columns]
        close_for_value.columns = [c[:-3] if c.endswith("_收盘") else c for c in close_for_value.columns]

        # 对齐索引和列
        value_index = shares_for_value.index.union(close_for_value.index)
        value_cols = shares_for_value.columns.union(close_for_value.columns)
        shares_for_value = shares_for_value.reindex(index=value_index, columns=value_cols)
        close_for_value = close_for_value.reindex(index=value_index, columns=value_cols)

        stock_values = shares_for_value * close_for_value
        acc["股票总市值"] = stock_values.sum(axis=1)

    # 股票总投入：对每只股票（份数 * 成本）按行求和
    if (acc_shares is not None) and (acc_cost_avg is not None):
        shares_for_invest = acc_shares.copy()
        cost_for_invest = acc_cost_avg.copy()
        shares_for_invest.columns = [c[:-3] if c.endswith("_份数") else c for c in shares_for_invest.columns]
        cost_for_invest.columns = [c[:-3] if c.endswith("_成本") else c for c in cost_for_invest.columns]

        invest_index = shares_for_invest.index.union(cost_for_invest.index)
        invest_cols = shares_for_invest.columns.union(cost_for_invest.columns)
        shares_for_invest = shares_for_invest.reindex(index=invest_index, columns=invest_cols)
        cost_for_invest = cost_for_invest.reindex(index=invest_index, columns=invest_cols)

        stock_invest = shares_for_invest * cost_for_invest
        acc["股票总投入"] = stock_invest.sum(axis=1)

    # 盈利 = 股票总市值 - 股票总投入
    if ("股票总市值" in acc.columns) and ("股票总投入" in acc.columns):
        acc["盈利"] = acc["股票总市值"] - acc["股票总投入"]

    # 资产总值 = 股票总市值 + 资金
    if ("股票总市值" in acc.columns) and ("资金" in acc.columns):
        acc["资产总值"] = acc["股票总市值"] + acc["资金"]

    out_df = acc.reset_index()
    out_df.rename(columns={out_df.columns[0]: "日期"}, inplace=True)
    out_df["日期"] = out_df["日期"].dt.strftime(DATE_FORMAT)

    write_grouped_excel(out_path, out_sheet, out_df)

    print(f"✅ 完成：{out_path}")
    print(f"✅ 处理了 {used} 个 sheet；输出行={out_df.shape[0]} 列={out_df.shape[1]}")
    return out_path



def main():
    import argparse
    import sys
    from pathlib import Path

    parser = argparse.ArgumentParser(description="Excel多sheet合并工具（份数累加/成本加权/收盘合并）")
    parser.add_argument("excel_path", nargs="?", help="输入Excel路径（也支持把Excel拖拽到exe上）")
    parser.add_argument("--out-sheet", default="汇总", help="输出sheet名")
    parser.add_argument("--exclude", nargs="*", default=["说明", "封面", "汇总"], help="排除的sheet名")
    parser.add_argument("--date-col-idx", type=int, default=0, help="日期列索引（从0开始）")
    args = parser.parse_args()

    # 兼容：双击没传参、拖拽传参、命令行传参
    excel_path = args.excel_path
    if not excel_path:
        print("❌ 未提供Excel文件路径。")
        print("用法：把Excel文件拖拽到本程序上，或在命令行运行：")
        print("  excel_sheet_emerging.exe 你的文件.xlsx")
        input("按回车退出...")
        return

    try:
        out = merge_workbook(
            excel_path=Path(excel_path),
            out_sheet=args.out_sheet,
            exclude_sheets=args.exclude,
            date_col_idx=args.date_col_idx,
            header_rows=(0, 1),
        )
        print(f"✅ 完成：{out}")
    except Exception as e:
        print("❌ 运行失败：", e)
        import traceback
        traceback.print_exc()

    input("按回车退出...")

if __name__ == "__main__":
    print("=== VERSION 2026-02-24 v3 ===")
    main()

