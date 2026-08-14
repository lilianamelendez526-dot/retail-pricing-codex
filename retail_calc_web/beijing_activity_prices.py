from __future__ import annotations

import math
import re
from pathlib import Path

import pandas as pd


CODE_COLUMNS = ("商品编码", "我方商品编码", "原商品编码")
PRICE_COLUMNS = ("促销价", "活动价", "活动售价", "活动价格")
START_TIME_COLUMNS = ("活动开始时间", "开始时间", "创建时间", "更新时间")


def clean(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "null"} else text


def normalize_identifier(value: object) -> str:
    text = clean(value)
    if not text:
        return ""
    if re.fullmatch(r"-?\d+\.0+", text):
        return text.split(".", 1)[0]
    if re.fullmatch(r"\d+(?:\.\d+)?[Ee][+-]?\d+", text):
        try:
            return str(int(float(text)))
        except (ValueError, OverflowError):
            return text
    return text


def first_existing(columns: pd.Index, candidates: tuple[str, ...]) -> str:
    return next((candidate for candidate in candidates if candidate in columns), "")


def load_beijing_activity_prices(
    path: Path,
) -> tuple[pd.DataFrame, dict[str, object]]:
    """Load one latest Beijing promotion price for each own product code."""
    path = path.resolve()
    if not path.is_file():
        raise FileNotFoundError(f"北京活动价文件不存在：{path}")

    selected_sheet = ""
    selected_frame: pd.DataFrame | None = None
    selected_code_column = ""
    selected_price_column = ""
    with pd.ExcelFile(path) as workbook:
        for sheet_name in workbook.sheet_names:
            frame = pd.read_excel(workbook, sheet_name=sheet_name, dtype=object)
            code_column = first_existing(frame.columns, CODE_COLUMNS)
            price_column = first_existing(frame.columns, PRICE_COLUMNS)
            if code_column and price_column:
                selected_sheet = sheet_name
                selected_frame = frame
                selected_code_column = code_column
                selected_price_column = price_column
                break
    if selected_frame is None:
        raise ValueError(
            "北京活动价文件未找到同时包含商品编码和M列促销价的工作表"
        )

    frame = selected_frame.copy()
    frame["_源文件行号"] = range(2, len(frame) + 2)
    frame["_商品编码键"] = frame[selected_code_column].map(normalize_identifier)
    frame["_北京活动价"] = pd.to_numeric(
        frame[selected_price_column], errors="coerce"
    )
    time_column = first_existing(frame.columns, START_TIME_COLUMNS)
    frame["_活动开始时间"] = (
        pd.to_datetime(frame[time_column], errors="coerce")
        if time_column
        else pd.NaT
    )
    frame = frame[
        frame["_商品编码键"].ne("")
        & frame["_北京活动价"].map(
            lambda value: bool(
                pd.notna(value) and math.isfinite(float(value)) and float(value) > 0
            )
        )
    ].copy()
    if frame.empty:
        raise ValueError("北京活动价文件没有有效的商品编码和促销价")

    duplicate_codes = int((frame.groupby("_商品编码键").size() > 1).sum())
    latest_date = frame.groupby("_商品编码键")["_活动开始时间"].transform(
        "max"
    )
    latest_same_date = frame[
        frame["_活动开始时间"].eq(latest_date)
        | (frame["_活动开始时间"].isna() & latest_date.isna())
    ]
    latest_same_date_conflicts = int(
        (
            latest_same_date.groupby("_商品编码键")["_北京活动价"].nunique()
            > 1
        ).sum()
    )

    # 最新开始日期优先；同日仍重复时，以源文件靠后的记录作为稳定决胜。
    latest = (
        frame.sort_values(
            ["_商品编码键", "_活动开始时间", "_源文件行号"],
            ascending=[True, False, False],
            kind="stable",
            na_position="last",
        )
        .drop_duplicates("_商品编码键", keep="first")
        .copy()
    )
    output = pd.DataFrame(
        {
            "_商品编码键": latest["_商品编码键"],
            "北京活动价": latest["_北京活动价"],
            "北京活动开始时间": latest["_活动开始时间"],
            "北京活动价源文件行号": latest["_源文件行号"],
        }
    )
    return output, {
        "source": str(path),
        "sheet": selected_sheet,
        "code_column": selected_code_column,
        "price_column": selected_price_column,
        "start_time_column": time_column,
        "valid_rows": len(frame),
        "unique_codes": int(frame["_商品编码键"].nunique()),
        "duplicate_codes": duplicate_codes,
        "latest_same_date_conflicting_price_codes": latest_same_date_conflicts,
        "tie_breaker": "活动开始时间最新；同日冲突取源文件靠后记录",
    }


def attach_beijing_activity_prices(
    own_pool: pd.DataFrame,
    path: Path,
) -> tuple[pd.DataFrame, dict[str, object]]:
    lookup, summary = load_beijing_activity_prices(path)
    result = own_pool.copy()
    for column in (
        "北京活动价",
        "北京活动开始时间",
        "北京活动价源文件行号",
        "北京活动价匹配状态",
    ):
        if column in result.columns:
            result = result.drop(columns=column)
    result["_北京商品编码键"] = result["商品编码"].map(normalize_identifier)
    result = result.merge(
        lookup,
        how="left",
        left_on="_北京商品编码键",
        right_on="_商品编码键",
    ).drop(columns=["_北京商品编码键", "_商品编码键"])
    result["北京活动价匹配状态"] = result["北京活动价"].notna().map(
        {True: "已匹配", False: "未匹配"}
    )
    summary = {
        **summary,
        "own_pool_rows": len(result),
        "matched_own_rows": int(result["北京活动价"].notna().sum()),
        "unmatched_own_rows": int(result["北京活动价"].isna().sum()),
        "matched_own_unique_codes": int(
            result.loc[result["北京活动价"].notna(), "商品编码"]
            .map(normalize_identifier)
            .nunique()
        ),
    }
    return result, summary
