"""
获取未来 6 个月内到期的可转债并写入 Excel。

数据源
1. AKShare / 集思录
   ak.bond_cb_jsl(cookie=...)
   - 转债代码
   - 转债名称
   - 正股代码
   - 正股名称
   - 剩余规模
   - 到期时间
   - 转股价
   - 正股价
2. BaoStock
   bs.query_stock_industry()
   - 正股行业
"""

from __future__ import annotations

import os
from pathlib import Path

import akshare as ak
import baostock as bs
import pandas as pd

# 通过环境变量保存集思录 Cookie
# export JISILU_COOKIE='Your Cookie'
JISILU_COOKIE = os.environ.get("JISILU_COOKIE")

MATURITY_MONTHS = 6
OUTPUT_PATH = Path("data/半年内到期可转债.xlsx")


def fetch_convertible_bonds(cookie: str) -> pd.DataFrame:
    """
    获取集思录全市场可转债数据。
    """
    df = ak.bond_cb_jsl(cookie=cookie)

    required_columns = {
        "代码",
        "转债名称",
        "正股代码",
        "正股名称",
        "剩余规模",
        "到期时间",
        "转股价",
        "正股价",
    }

    missing = required_columns - set(df.columns)
    if missing:
        raise RuntimeError(
            "bond_cb_jsl 返回字段与预期不一致，"
            f"缺少字段: {sorted(missing)}\n"
            f"实际字段: {df.columns.tolist()}"
        )

    return df


def filter_near_maturity(df: pd.DataFrame, months: int) -> pd.DataFrame:
    """筛选从当前日期起未来指定月份内到期的可转债。"""
    result = df.copy()

    result["到期时间"] = pd.to_datetime(result["到期时间"], errors="coerce")

    for column in ("剩余规模", "转股价", "正股价"):
        result[column] = pd.to_numeric(result[column], errors="coerce")

    today = pd.Timestamp.today().normalize()
    end_date = today + pd.DateOffset(months=months)

    result = result.loc[result["到期时间"].between(today, end_date)].copy()

    return result


def fetch_stock_industry() -> pd.DataFrame:
    """
    一次性获取 BaoStock 股票行业分类表。
    """
    login_result = bs.login()

    if login_result.error_code != "0":
        raise RuntimeError(
            f"BaoStock 登录失败: {login_result.error_code} {login_result.error_msg}"
        )

    try:
        rs = bs.query_stock_industry()

        if rs.error_code != "0":
            raise RuntimeError(f"BaoStock 行业查询失败: {rs.error_code} {rs.error_msg}")

        rows: list[list[str]] = []

        while rs.next():
            rows.append(rs.get_row_data())

        industry = pd.DataFrame(rows, columns=rs.fields)

    finally:
        bs.logout()

    required_columns = {"code", "industry"}

    missing = required_columns - set(industry.columns)
    if missing:
        raise RuntimeError(
            "query_stock_industry 返回字段与预期不一致，"
            f"缺少字段: {sorted(missing)}\n"
            f"实际字段: {industry.columns.tolist()}"
        )

    return industry


def normalize_stock_code(series: pd.Series) -> pd.Series:
    """
    将不同数据源的股票代码统一成 6 位纯数字形式。
    """
    return (
        series.astype("string")
        .str.strip()
        .str.replace(r"^(sh|sz|bj)\.", "", regex=True)
        .str.replace(r"\.(SH|SZ|BJ)$", "", regex=True)
        .str.zfill(6)
    )


def merge_industry(cb: pd.DataFrame, industry: pd.DataFrame) -> pd.DataFrame:
    """将 BaoStock 行业信息合并到可转债表。"""
    result = cb.copy()
    industry = industry.copy()

    result["正股代码"] = normalize_stock_code(result["正股代码"])
    industry["正股代码"] = normalize_stock_code(industry["code"])

    if "date" in industry.columns:
        industry["date"] = pd.to_datetime(industry["date"], errors="coerce")
        industry = industry.sort_values(["正股代码", "date"]).drop_duplicates(
            subset="正股代码",
            keep="last",
        )
    else:
        industry = industry.drop_duplicates(subset="正股代码", keep="last")

    industry = industry[["正股代码", "industry"]].rename(
        columns={"industry": "正股行业"}
    )

    result = result.merge(industry, on="正股代码", how="left", validate="many_to_one")

    return result


def prepare_output(df: pd.DataFrame) -> pd.DataFrame:
    """选择最终字段、重命名并排序。"""
    result = df[
        [
            "代码",
            "转债名称",
            "正股代码",
            "正股名称",
            "剩余规模",
            "到期时间",
            "转股价",
            "正股价",
            "正股行业",
        ]
    ].copy()

    result = result.rename(
        columns={
            "代码": "转债代码",
            "剩余规模": "未转股余额(亿元)",
            "到期时间": "到期日",
            "正股价": "正股股价",
        }
    )

    result["转债代码"] = result["转债代码"].astype("string").str.strip()
    result["正股代码"] = normalize_stock_code(result["正股代码"])
    result = result.sort_values(["到期日", "转债代码"]).reset_index(drop=True)

    return result


def validate_result(df: pd.DataFrame) -> None:
    """对最终结果进行基础完整性检查。"""
    if df.empty:
        return

    fields = ["未转股余额(亿元)", "到期日", "转股价", "正股股价", "正股行业"]
    print("\n字段缺失情况：")
    for field in fields:
        missing_count = df[field].isna().sum()
        print(f"{field}: {missing_count}/{len(df)} 缺失")


def save_excel(df: pd.DataFrame, path: Path) -> None:
    """写入 Excel，并设置基础展示格式。"""
    sheet_name = "半年内到期可转债"

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        worksheet = writer.book[sheet_name]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        widths = {
            "A": 12,  # 转债代码
            "B": 14,  # 转债名称
            "C": 12,  # 正股代码
            "D": 14,  # 正股名称
            "E": 18,  # 未转股余额
            "F": 14,  # 到期日
            "G": 12,  # 转股价
            "H": 12,  # 正股股价
            "I": 18,  # 正股行业
        }

        for column, width in widths.items():
            worksheet.column_dimensions[column].width = width
        for column in ("A", "C"):
            for cell in worksheet[column][1:]:
                cell.number_format = "@"
        for cell in worksheet["F"][1:]:
            cell.number_format = "yyyy-mm-dd"
        for cell in worksheet["E"][1:]:
            cell.number_format = "0.0000"
        for column in ("G", "H"):
            for cell in worksheet[column][1:]:
                cell.number_format = "0.00"


def main() -> None:
    if not JISILU_COOKIE:
        raise RuntimeError(
            "未设置环境变量 JISILU_COOKIE。\n"
            "bond_cb_jsl 获取全市场数据需要有效的集思录 Cookie。"
        )

    print("获取集思录可转债数据...")
    cb = fetch_convertible_bonds(JISILU_COOKIE)
    print(f"可转债记录数: {len(cb)}")

    cb = filter_near_maturity(cb, MATURITY_MONTHS)
    print(f"未来 {MATURITY_MONTHS} 个月内到期: {len(cb)} 只")

    if cb.empty:
        print("没有符合条件的可转债。")
        return

    print("获取 BaoStock 股票行业数据...")
    industry = fetch_stock_industry()
    print(f"行业记录数: {len(industry)}")

    cb = merge_industry(cb, industry)
    result = prepare_output(cb)
    validate_result(result)

    save_excel(result, OUTPUT_PATH)

    print(f"\n已保存: {OUTPUT_PATH.resolve()}")

    print("\n结果预览：")
    print(result.to_string(index=False))


if __name__ == "__main__":
    main()
