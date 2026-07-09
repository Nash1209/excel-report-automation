from __future__ import annotations

import logging
import re
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from typing import Any

import pandas as pd


@dataclass(frozen=True)
class ValidationResult:
    valid_data: pd.DataFrame
    error_log: pd.DataFrame


ERROR_COLUMNS = [
    "source_file",
    "source_sheet",
    "source_row",
    "column",
    "error_type",
    "message",
    "raw_value",
]


_AMOUNT_CLEAN_RE = re.compile(r"[¥￥,\s]")


def _is_blank(value: Any) -> bool:
    if value is None:
        return True
    if pd.isna(value):
        return True
    return str(value).strip() == ""


def _parse_amount(value: Any) -> Decimal | None:
    if _is_blank(value):
        return Decimal("0")

    text = str(value).strip()
    is_negative = text.startswith("(") and text.endswith(")")
    text = text.strip("()")
    text = _AMOUNT_CLEAN_RE.sub("", text)
    if text in {"", "-"}:
        return Decimal("0")

    try:
        amount = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"Invalid amount: {value}") from exc
    return -amount if is_negative else amount


def _parse_date(value: Any) -> pd.Timestamp:
    if _is_blank(value):
        raise ValueError("Date is required")
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        raise ValueError(f"Invalid date: {value}")
    return pd.Timestamp(parsed).normalize()


def _append_error(errors: list[dict[str, Any]], row: pd.Series, column: str, error_type: str, message: str, raw_value: Any) -> None:
    errors.append(
        {
            "source_file": row.get("source_file", ""),
            "source_sheet": row.get("source_sheet", ""),
            "source_row": row.get("source_row", ""),
            "column": column,
            "error_type": error_type,
            "message": message,
            "raw_value": raw_value,
        }
    )


def validate_transactions(
    df: pd.DataFrame,
    *,
    required_columns: list[str],
    date_column: str,
    amount_columns: list[str],
    valid_statuses: list[str],
    valid_categories: list[str],
    logger: logging.Logger,
) -> ValidationResult:
    """Validate schema and row-level values, returning only valid transaction rows."""
    errors: list[dict[str, Any]] = []

    if df.empty:
        logger.warning("No rows to validate")
        return ValidationResult(df.copy(), pd.DataFrame(columns=ERROR_COLUMNS))

    missing_columns = [col for col in required_columns if col not in df.columns]
    if missing_columns:
        for col in missing_columns:
            errors.append(
                {
                    "source_file": "",
                    "source_sheet": "",
                    "source_row": "",
                    "column": col,
                    "error_type": "missing_column",
                    "message": f"Required column is missing: {col}",
                    "raw_value": "",
                }
            )
        logger.error("Required columns are missing: %s", missing_columns)
        return ValidationResult(pd.DataFrame(columns=list(df.columns)), pd.DataFrame(errors, columns=ERROR_COLUMNS))

    valid_rows: list[dict[str, Any]] = []
    required_value_columns = [col for col in required_columns if col not in amount_columns]

    for _, row in df.iterrows():
        row_errors_before = len(errors)
        normalized = row.to_dict()

        for col in required_value_columns:
            if _is_blank(row.get(col)):
                _append_error(errors, row, col, "required_value", f"Required value is blank: {col}", row.get(col, ""))

        try:
            normalized[date_column] = _parse_date(row.get(date_column))
        except ValueError as exc:
            _append_error(errors, row, date_column, "invalid_date", str(exc), row.get(date_column, ""))

        for col in amount_columns:
            try:
                normalized[col] = float(_parse_amount(row.get(col)))
            except ValueError as exc:
                _append_error(errors, row, col, "invalid_amount", str(exc), row.get(col, ""))

        status = str(row.get("ステータス", "")).strip()
        if status and valid_statuses and status not in valid_statuses:
            _append_error(errors, row, "ステータス", "invalid_status", f"Unexpected status: {status}", status)

        category = str(row.get("区分", "")).strip()
        if category and valid_categories and category not in valid_categories:
            _append_error(errors, row, "区分", "invalid_category", f"Unexpected category: {category}", category)

        if len(errors) == row_errors_before:
            # Strip common text fields after validation.
            for col in ["物件名", "顧客名", "区分", "担当者", "ステータス"]:
                if col in normalized:
                    normalized[col] = str(normalized[col]).strip()
            valid_rows.append(normalized)

    valid_df = pd.DataFrame(valid_rows)
    if not valid_df.empty:
        valid_df["粗利益"] = valid_df["売上金額"] - valid_df["経費"]
        valid_df["入金差額"] = valid_df["売上金額"] - valid_df["入金金額"]
        valid_df["年月"] = pd.to_datetime(valid_df[date_column]).dt.to_period("M").astype(str)
        ordered_columns = [
            "日付",
            "年月",
            "物件名",
            "顧客名",
            "区分",
            "売上金額",
            "入金金額",
            "経費",
            "粗利益",
            "入金差額",
            "担当者",
            "ステータス",
            "source_file",
            "source_sheet",
            "source_row",
        ]
        valid_df = valid_df[[col for col in ordered_columns if col in valid_df.columns]]

    error_df = pd.DataFrame(errors, columns=ERROR_COLUMNS)
    logger.info("Validation completed: valid=%d, errors=%d", len(valid_df), len(error_df))
    return ValidationResult(valid_df, error_df)
