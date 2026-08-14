from __future__ import annotations

import json
import sys
from pathlib import Path

import numpy as np
import pandas as pd

from retail_calc_web.competitor_price_fields import (
    competitor_activity_series,
    competitor_sale_series,
)
from retail_calc_web.multi_pricing_pipeline import corrected_competitor_sales


CAPACITY_LEVELS = ("高容量SPU", "中容量SPU", "低容量SPU")
MARGIN_LEVELS = ("高净利率", "中净利率", "低净利率", "负净利率", "极低净利率")
KEY_COLUMNS = ("一级类目", "二级类目", "三级类目", "SPU")


def clean(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def text_series(frame: pd.DataFrame, candidates: tuple[str, ...]) -> pd.Series:
    for column in candidates:
        if column in frame.columns:
            return frame[column].map(clean)
    return pd.Series("", index=frame.index, dtype=object)


def numeric_series(frame: pd.DataFrame, candidates: tuple[str, ...]) -> pd.Series:
    for column in candidates:
        if column in frame.columns:
            return pd.to_numeric(frame[column], errors="coerce")
    return pd.Series(np.nan, index=frame.index, dtype=float)


def safe_divide(numerator: pd.Series, denominator: pd.Series) -> pd.Series:
    denominator = denominator.replace(0, np.nan)
    return numerator / denominator


def normalize_capacity(value: object) -> str:
    text = clean(value).lower().replace(" ", "")
    if "高" in text:
        return "高容量SPU"
    if "中" in text:
        return "中容量SPU"
    if "低" in text:
        return "低容量SPU"
    return ""


def normalize_margin(value: object) -> str:
    text = clean(value)
    aliases = {
        "极负净利率": "极低净利率",
        "极低净利率": "极低净利率",
        "负净利率": "负净利率",
        "低净利率": "低净利率",
        "中净利率": "中净利率",
        "高净利率": "高净利率",
    }
    return aliases.get(text, text)


def normalize_big_category(value: object) -> str:
    text = clean(value).replace(" ", "")
    if text in {"耐用", "耐用品"}:
        return "耐用"
    if text in {"快消", "快消品"}:
        return "快消"
    return text


def prepare_spu_summary(source_path: Path) -> pd.DataFrame:
    frame = pd.read_excel(source_path, sheet_name="spu对比", dtype=object)
    frame.columns = [clean(column) for column in frame.columns]
    # `spu对比` 新版已经统一成“一级分类/二级分类/三级分类”，
    # 这里补回旧口径列名，避免后续耐用对比仍只按老字段名取键。
    frame["一级类目"] = text_series(frame, ("一级类目", "一级分类"))
    frame["二级类目"] = text_series(frame, ("二级类目", "二级分类"))
    frame["三级类目"] = text_series(frame, ("三级类目", "三级分类", "三级类目名称"))
    frame["SPU"] = text_series(frame, ("SPU",))
    frame = frame[frame["SPU"].ne("")].copy()
    frame = frame[
        text_series(frame, ("大类",)).map(normalize_big_category).eq("耐用")
    ].copy()
    frame["容量层级"] = text_series(frame, ("SPU容量",)).map(normalize_capacity)
    frame["净利率类型"] = text_series(frame, ("净利率标签",)).map(normalize_margin)

    own_trade = numeric_series(frame, ("我方交易额", "我方销售额")).fillna(0)
    own_revenue = numeric_series(frame, ("我方销售额", "我方交易额")).fillna(0)
    own_sales = numeric_series(frame, ("我方销量",)).fillna(0)
    own_old_amount = numeric_series(frame, ("我方补贴额",)).fillna(0)
    own_new_amount = numeric_series(frame, ("新活动价加权补贴额",)).fillna(0)
    own_new_revenue = numeric_series(
        frame,
        ("新活动价加权销售额", "我方销售额", "我方交易额"),
    )
    # 部分历史结果保留了“新活动价加权销售额”表头但整列为空。
    # 新补贴率和净利润仍应使用我方售价口径销售额，不能把空列当成 0。
    own_new_revenue = own_new_revenue.where(own_new_revenue.gt(0), own_revenue)
    own_gross_margin = numeric_series(frame, ("我方毛利率",)).fillna(0)
    fee_rate = numeric_series(frame, ("我方加权综合费率", "综合费率")).fillna(0)

    fallback_old_rate = numeric_series(frame, ("我方原加权补贴率", "我方补贴率")).fillna(0)
    fallback_new_rate = numeric_series(frame, ("我方新加权补贴率",)).fillna(0)
    own_old_rate = safe_divide(own_old_amount, own_revenue).fillna(fallback_old_rate)
    own_new_rate = safe_divide(own_new_amount, own_new_revenue).fillna(fallback_new_rate)

    frame["_own_sales"] = own_sales
    frame["_own_trade"] = own_trade
    frame["_own_revenue"] = own_revenue
    frame["_own_new_revenue"] = own_new_revenue
    frame["_own_old_amount"] = own_old_amount
    frame["_own_new_amount"] = own_new_amount
    frame["_own_old_rate"] = own_old_rate
    frame["_own_new_rate"] = own_new_rate
    frame["_market_gross_margin"] = numeric_series(frame, ("市场毛利率",)).fillna(0)
    frame["_own_old_net_margin"] = own_gross_margin - fee_rate - own_old_rate
    frame["_own_new_net_margin"] = own_gross_margin - fee_rate - own_new_rate
    frame["_own_old_net_profit"] = own_revenue * frame["_own_old_net_margin"]
    frame["_own_new_net_profit"] = own_new_revenue * frame["_own_new_net_margin"]
    return frame


def prepare_competitor_pool(source_path: Path, brand: str) -> pd.DataFrame:
    frame = pd.read_excel(source_path, sheet_name=f"{brand}-商品池", dtype=object)
    frame.columns = [clean(column) for column in frame.columns]
    prepared = pd.DataFrame(index=frame.index)
    prepared["一级类目"] = text_series(frame, ("一级类目", "一级分类"))
    prepared["二级类目"] = text_series(frame, ("二级类目", "二级分类"))
    prepared["三级类目"] = text_series(frame, ("三级类目", "三级分类", "三级类目名称"))
    prepared["_big_category"] = text_series(frame, ("大类",)).map(
        normalize_big_category
    )
    prepared["SPU"] = text_series(
        frame,
        ("确认后spu标签", "最终SPU标签", "SPU标签", "spu标签"),
    )
    # 竞对池的大类字段可能为空或口径不统一。报表范围应以我方已经统一的
    # `spu对比` 耐用清单为准，再从竞对池提取同一类目/SPU 的数据；这样
    # 既不会混入快消，也不会误删大类为空的有效耐用竞对商品。
    durable_keys = prepare_spu_summary(source_path)[list(KEY_COLUMNS)].drop_duplicates()
    durable_index = pd.MultiIndex.from_frame(durable_keys)
    prepared_index = pd.MultiIndex.from_frame(prepared[list(KEY_COLUMNS)])
    prepared = prepared[
        prepared["SPU"].ne("") & prepared_index.isin(durable_index)
    ].copy()
    source_rows = frame.loc[prepared.index]
    prepared["_sales"] = corrected_competitor_sales(source_rows).fillna(0)
    sale_price = competitor_sale_series(source_rows).fillna(0)
    activity_price = competitor_activity_series(source_rows).fillna(sale_price)
    explicit_trade = numeric_series(source_rows, ("交易额",))
    explicit_subsidy = numeric_series(source_rows, ("补贴额",))
    prepared["_trade"] = explicit_trade.fillna(sale_price * prepared["_sales"])
    prepared["_subsidy"] = explicit_subsidy.fillna(
        (sale_price - activity_price).clip(lower=0) * prepared["_sales"]
    )

    rows: list[dict[str, object]] = []
    for keys, part in prepared.groupby(list(KEY_COLUMNS), dropna=False):
        trade = float(part["_trade"].sum())
        subsidy = float(part["_subsidy"].sum())
        row = {column: clean(value) for column, value in zip(KEY_COLUMNS, keys)}
        row.update(
            {
                f"_{brand}_sales": float(part["_sales"].sum()),
                f"_{brand}_trade": trade,
                f"_{brand}_subsidy": subsidy,
                f"_{brand}_rate": subsidy / trade if trade > 0 else 0.0,
            }
        )
        rows.append(row)
    metric_columns = (
        f"_{brand}_sales",
        f"_{brand}_trade",
        f"_{brand}_subsidy",
        f"_{brand}_rate",
    )
    # 某竞对可能没有任何耐用商品。空结果也必须保留连接键与指标列，
    # 否则后续与我方耐用 SPU 汇总表合并时会因缺列而中断。
    return pd.DataFrame(rows, columns=[*KEY_COLUMNS, *metric_columns])


def discover_competitors(source_path: Path) -> list[str]:
    workbook = pd.ExcelFile(source_path)
    return [
        sheet_name[: -len("-商品池")]
        for sheet_name in workbook.sheet_names
        if sheet_name.endswith("-商品池")
    ]


def build_source_table(source_path: Path) -> tuple[pd.DataFrame, list[str]]:
    source = prepare_spu_summary(source_path)
    competitors = discover_competitors(source_path)
    for brand in competitors:
        competitor = prepare_competitor_pool(source_path, brand)
        source = source.merge(competitor, on=list(KEY_COLUMNS), how="left")
    numeric_columns = [column for column in source.columns if column.startswith("_")]
    source[numeric_columns] = source[numeric_columns].apply(pd.to_numeric, errors="coerce").fillna(0)
    return source, competitors


def comparator_columns(frame: pd.DataFrame, brand: str) -> pd.DataFrame:
    result = frame.copy()
    result["_comparator_sales"] = result[f"_{brand}_sales"]
    result["_comparator_trade"] = result[f"_{brand}_trade"]
    result["_comparator_subsidy"] = result[f"_{brand}_subsidy"]
    result["_comparator_rate"] = result[f"_{brand}_rate"]
    result["_comparator_net_margin"] = (
        result["_market_gross_margin"]
        - numeric_series(result, ("我方加权综合费率", "综合费率")).fillna(0)
        - result["_comparator_rate"]
    )
    result["_comparator_net_profit"] = (
        result["_comparator_trade"] * result["_comparator_net_margin"]
    )
    return result


def market_first_columns(frame: pd.DataFrame, competitors: list[str]) -> pd.DataFrame:
    result = frame.copy()
    candidates = ["我方", *competitors]
    sales_matrix = pd.DataFrame(index=result.index)
    sales_matrix["我方"] = result["_own_sales"]
    for brand in competitors:
        sales_matrix[brand] = result[f"_{brand}_sales"]
    winning_brand = sales_matrix.idxmax(axis=1)
    result["市场第一销量品牌"] = winning_brand
    result["_comparator_sales"] = sales_matrix.max(axis=1)
    for target in (
        "trade",
        "subsidy",
        "rate",
        "net_margin",
        "net_profit",
    ):
        result[f"_comparator_{target}"] = 0.0

    own_mask = winning_brand.eq("我方")
    result.loc[own_mask, "_comparator_trade"] = result.loc[own_mask, "_own_trade"]
    result.loc[own_mask, "_comparator_subsidy"] = result.loc[own_mask, "_own_old_amount"]
    result.loc[own_mask, "_comparator_rate"] = result.loc[own_mask, "_own_old_rate"]
    result.loc[own_mask, "_comparator_net_margin"] = result.loc[own_mask, "_own_old_net_margin"]
    result.loc[own_mask, "_comparator_net_profit"] = result.loc[own_mask, "_own_old_net_profit"]
    for brand in competitors:
        mask = winning_brand.eq(brand)
        result.loc[mask, "_comparator_trade"] = result.loc[mask, f"_{brand}_trade"]
        result.loc[mask, "_comparator_subsidy"] = result.loc[mask, f"_{brand}_subsidy"]
        result.loc[mask, "_comparator_rate"] = result.loc[mask, f"_{brand}_rate"]
        net_margin = (
            result.loc[mask, "_market_gross_margin"]
            - numeric_series(result.loc[mask], ("我方加权综合费率", "综合费率")).fillna(0)
            - result.loc[mask, f"_{brand}_rate"]
        )
        result.loc[mask, "_comparator_net_margin"] = net_margin
        result.loc[mask, "_comparator_net_profit"] = (
            result.loc[mask, f"_{brand}_trade"] * net_margin
        )
    return result


def weighted_rate(amount: pd.Series, denominator: pd.Series) -> float:
    denominator_value = float(denominator.sum())
    return float(amount.sum() / denominator_value) if denominator_value > 0 else 0.0


def aggregate(part: pd.DataFrame) -> dict[str, float | int]:
    comparator_trade = part["_comparator_trade"]
    own_trade = part["_own_trade"]
    own_revenue = part["_own_revenue"]
    own_new_revenue = part["_own_new_revenue"].where(
        part["_own_new_revenue"].gt(0),
        part["_own_trade"],
    )
    return {
        "spu_count": int(len(part)),
        "competitor_sales": float(part["_comparator_sales"].sum()),
        "own_sales": float(part["_own_sales"].sum()),
        "competitor_trade": float(comparator_trade.sum()),
        "own_trade": float(own_trade.sum()),
        "competitor_rate": weighted_rate(part["_comparator_subsidy"], comparator_trade),
        "own_old_rate": weighted_rate(part["_own_old_amount"], own_revenue),
        "own_new_rate": weighted_rate(part["_own_new_amount"], own_new_revenue),
        "competitor_net_margin": weighted_rate(
            part["_comparator_net_profit"], comparator_trade
        ),
        "own_old_net_margin": weighted_rate(part["_own_old_net_profit"], own_revenue),
        "own_new_net_margin": weighted_rate(part["_own_new_net_profit"], own_new_revenue),
        "competitor_net_profit": float(part["_comparator_net_profit"].sum()),
        "own_old_net_profit": float(part["_own_old_net_profit"].sum()),
        "own_new_net_profit": float(part["_own_new_net_profit"].sum()),
    }


def row_specs() -> list[tuple[str, str]]:
    specs = [
        (capacity, margin)
        for capacity in CAPACITY_LEVELS
        for margin in MARGIN_LEVELS
    ]
    specs.extend(("全部销量SPU", margin) for margin in MARGIN_LEVELS)
    specs.append(("汇总", "汇总"))
    return specs


def build_report(source_path: Path) -> dict[str, object]:
    source, competitors = build_source_table(source_path)
    report: dict[str, list[dict[str, object]]] = {}
    for sheet_name, comparator in [
        ("市场第一对比", "市场第一"),
        *((f"{brand}对比", brand) for brand in competitors),
    ]:
        compared = (
            market_first_columns(source, competitors)
            if comparator == "市场第一"
            else comparator_columns(source, comparator)
        )
        rows: list[dict[str, object]] = []
        for capacity, margin in row_specs():
            if capacity == "汇总":
                part = compared
            elif capacity == "全部销量SPU":
                part = compared[compared["净利率类型"].eq(margin)]
            else:
                part = compared[
                    compared["容量层级"].eq(capacity)
                    & compared["净利率类型"].eq(margin)
                ]
            row: dict[str, object] = {"capacity": capacity, "margin": margin}
            row.update(aggregate(part))
            rows.append(row)
        report[sheet_name] = rows
    return {
        "source": str(source_path),
        "big_category": "耐用",
        "competitors": competitors,
        "spu_count": int(len(source)),
        "sheets": report,
    }


def main() -> None:
    if len(sys.argv) != 3:
        raise SystemExit("用法：subsidy_comparison_data.py 完整结果.xlsx 输出.json")
    source_path = Path(sys.argv[1]).resolve()
    output_path = Path(sys.argv[2]).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    report = build_report(source_path)
    output_path.write_text(
        json.dumps(report, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(
        json.dumps(
            {key: value for key, value in report.items() if key != "sheets"},
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
