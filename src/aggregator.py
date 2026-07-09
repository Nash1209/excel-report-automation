from __future__ import annotations

import logging

import pandas as pd


VALUE_COLUMNS = ["売上金額", "入金金額", "経費", "粗利益", "入金差額"]


def _summary(df: pd.DataFrame, group_columns: list[str]) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=group_columns + VALUE_COLUMNS + ["件数", "入金率", "粗利益率"])

    grouped = (
        df.groupby(group_columns, dropna=False, as_index=False)
        .agg(
            売上金額=("売上金額", "sum"),
            入金金額=("入金金額", "sum"),
            経費=("経費", "sum"),
            粗利益=("粗利益", "sum"),
            入金差額=("入金差額", "sum"),
            件数=("日付", "count"),
        )
        .sort_values(group_columns)
        .reset_index(drop=True)
    )

    grouped["入金率"] = (grouped["入金金額"] / grouped["売上金額"]).where(grouped["売上金額"] != 0, 0)
    grouped["粗利益率"] = (grouped["粗利益"] / grouped["売上金額"]).where(grouped["売上金額"] != 0, 0)
    return grouped


def build_summaries(df: pd.DataFrame, logger: logging.Logger) -> dict[str, pd.DataFrame]:
    """Create summary tables used by the Excel report."""
    logger.info("Building summary tables")
    summaries = {
        "monthly_summary": _summary(df, ["年月"]),
        "property_summary": _summary(df, ["物件名"]),
        "staff_summary": _summary(df, ["担当者"]),
        "category_summary": _summary(df, ["区分"]),
    }

    if not df.empty:
        summaries["monthly_summary"] = summaries["monthly_summary"].sort_values("年月")
        summaries["property_summary"] = summaries["property_summary"].sort_values("売上金額", ascending=False)
        summaries["staff_summary"] = summaries["staff_summary"].sort_values("粗利益", ascending=False)
        summaries["category_summary"] = summaries["category_summary"].sort_values("売上金額", ascending=False)

    for name, table in summaries.items():
        logger.info("%s rows: %d", name, len(table))
    return summaries
