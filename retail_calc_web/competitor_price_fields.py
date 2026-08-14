from __future__ import annotations

from collections.abc import Sequence

import numpy as np
import pandas as pd


COMPETITOR_SALE_COLUMN = "原价"
COMPETITOR_ACTIVITY_COLUMN = "活动价"
COMPETITOR_SALE_EXCEL_COLUMN = "J"
COMPETITOR_ACTIVITY_EXCEL_COLUMN = "L"


def _clean_header(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def validate_competitor_price_schema(
    frame_or_columns: pd.DataFrame | Sequence[object],
    *,
    source_label: str = "竞对商品文件",
) -> None:
    """Require the confirmed raw competitor workbook J/L price schema."""
    columns = (
        list(frame_or_columns.columns)
        if isinstance(frame_or_columns, pd.DataFrame)
        else list(frame_or_columns)
    )
    cleaned = [_clean_header(value) for value in columns]
    actual_j = cleaned[9] if len(cleaned) > 9 else "缺失"
    actual_l = cleaned[11] if len(cleaned) > 11 else "缺失"
    if (
        actual_j != COMPETITOR_SALE_COLUMN
        or actual_l != COMPETITOR_ACTIVITY_COLUMN
    ):
        raise ValueError(
            f"{source_label}竞对价格列格式不正确：要求"
            f"{COMPETITOR_SALE_EXCEL_COLUMN}列=“{COMPETITOR_SALE_COLUMN}”、"
            f"{COMPETITOR_ACTIVITY_EXCEL_COLUMN}列=“{COMPETITOR_ACTIVITY_COLUMN}”；"
            f"实际{COMPETITOR_SALE_EXCEL_COLUMN}列=“{actual_j}”、"
            f"{COMPETITOR_ACTIVITY_EXCEL_COLUMN}列=“{actual_l}”。"
        )


def competitor_sale_series(frame: pd.DataFrame) -> pd.Series:
    """Return competitor list price without falling back to current price."""
    if COMPETITOR_SALE_COLUMN in frame.columns:
        return pd.to_numeric(frame[COMPETITOR_SALE_COLUMN], errors="coerce")
    if "售价" in frame.columns:
        return pd.to_numeric(frame["售价"], errors="coerce")
    return pd.Series(np.nan, index=frame.index, dtype=float)


def competitor_activity_series(frame: pd.DataFrame) -> pd.Series:
    """Return competitor activity price without using current/estimated prices."""
    if COMPETITOR_ACTIVITY_COLUMN in frame.columns:
        return pd.to_numeric(frame[COMPETITOR_ACTIVITY_COLUMN], errors="coerce")
    if "活动价_数值" in frame.columns:
        return pd.to_numeric(frame["活动价_数值"], errors="coerce")
    return pd.Series(np.nan, index=frame.index, dtype=float)
