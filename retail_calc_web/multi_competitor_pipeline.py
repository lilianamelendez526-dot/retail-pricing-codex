from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
from retail_calc_web.json_workbook_exporter import export_json_workbook
from retail_calc_web.multi_delivery_compat import remove_fixed_spu_process_columns


BUILDER_DIR = ROOT / "work" / "shibei_own_pool"


def code_text(value: object) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, (int, np.integer)):
        return str(value)
    if isinstance(value, (float, np.floating)) and float(value).is_integer():
        return str(int(value))
    text = str(value).strip()
    return text[:-2] if text.endswith(".0") and text[:-2].isdigit() else text


def find_sheet(path: Path, required_columns: set[str]) -> tuple[str, pd.DataFrame]:
    workbook = pd.ExcelFile(path)
    for sheet_name in workbook.sheet_names:
        frame = pd.read_excel(path, sheet_name=sheet_name, dtype=object)
        if required_columns.issubset(frame.columns):
            return sheet_name, frame
    raise ValueError(
        f"{path.name} 未找到同时包含这些字段的 sheet：{'、'.join(sorted(required_columns))}"
    )


def first_existing(columns: pd.Index, candidates: list[str]) -> str:
    for candidate in candidates:
        if candidate in columns:
            return candidate
    return ""


def read_activity_table(path: Path) -> tuple[pd.DataFrame, dict[str, object]]:
    """Read a promotion export that contains product codes and promotion prices."""
    workbook = pd.ExcelFile(path)
    code_candidates = ["商品编码", "仓店商品编码"]
    price_candidates = ["促销价", "活动价", "活动售价", "活动价格"]
    sheets_with_code = []

    for sheet_name in workbook.sheet_names:
        frame = pd.read_excel(path, sheet_name=sheet_name, dtype=object)
        code_column = first_existing(frame.columns, code_candidates)
        if not code_column:
            continue
        sheets_with_code.append(sheet_name)
        price_column = first_existing(frame.columns, price_candidates)
        if not price_column:
            continue
        normalized = frame.copy()
        normalized["商品编码"] = normalized[code_column]
        normalized["促销价"] = normalized[price_column]
        return normalized, {
            "activity_sheet": sheet_name,
            "activity_code_column": code_column,
            "activity_price_column": price_column,
            "activity_mode": "识别到活动价",
            "activity_warning": "",
        }

    if sheets_with_code:
        detail = f"已找到商品编码，但未找到M列“促销价”（sheet：{'、'.join(sheets_with_code)}）"
    else:
        detail = "未找到“商品编码”和M列“促销价”"
    raise ValueError(
        f"{path.name} 不是可用的活动商品列表：{detail}。"
        "请上传“活动商品列表批量导出”文件；系统不会用我方售价替代整张活动表。"
    )


def choose_status_column(
    statuses: pd.DataFrame,
    own_brand: str,
    store_name: str,
) -> str:
    excluded = {"商品编码", "商品名称", "UPC", "spuid"}
    candidates = [str(column) for column in statuses.columns if str(column) not in excluded]
    if not candidates:
        raise ValueError("上下线表没有可识别的门店状态列")
    for keyword in (store_name, own_brand):
        keyword = keyword.strip()
        if keyword:
            hits = [column for column in candidates if keyword in column]
            if len(hits) == 1:
                return hits[0]
    if len(candidates) == 1:
        return candidates[0]
    status_like = []
    for column in candidates:
        values = set(statuses[column].dropna().astype(str).str.strip().head(500))
        if values and values.issubset({"上线", "下线", "是", "否", "1", "0"}):
            status_like.append(column)
    if len(status_like) == 1:
        return status_like[0]
    raise ValueError(
        "上下线表存在多个门店状态列，无法自动确定本店列；"
        f"品类关联订单C列读取到的门店名称为“{store_name}”，但没有唯一命中；"
        "请检查上下线文件的门店列名"
    )


def infer_store_name_from_orders(orders: pd.DataFrame) -> str:
    if "门店名称" in orders.columns:
        column = "门店名称"
    elif len(orders.columns) >= 3:
        column = orders.columns[2]
    else:
        raise ValueError("品类关联订单未找到“门店名称”，且少于3列，无法兼容旧版C列")
    values = [
        str(value).strip()
        for value in orders[column].dropna().unique().tolist()
        if str(value).strip()
    ]
    if len(values) == 1:
        return values[0]
    if not values:
        raise ValueError("品类关联订单没有门店名称")
    raise ValueError(
        "品类关联订单存在多个门店名称："
        + "、".join(values[:5])
        + "；一次任务只能计算一个门店"
    )


def infer_own_brand_from_orders(orders: pd.DataFrame) -> str:
    if len(orders.columns) < 4:
        raise ValueError("品类关联订单少于4列，无法从物理D列读取品牌名称")
    brand_column = orders.columns[3]
    raw_values = [
        re.sub(r"\s+", "", str(value))
        for value in orders[brand_column].dropna().unique().tolist()
        if str(value).strip()
    ]
    unique_values = list(dict.fromkeys(raw_values))
    if not unique_values:
        raise ValueError("品类关联订单物理D列没有品牌名称")
    brand_mapping = {
        "小仓生活乐心宜": "乐心宜",
        "小仓生活": "小仓生活",
    }
    unknown = [value for value in unique_values if value not in brand_mapping]
    if unknown:
        raise ValueError(
            "品类关联订单物理D列品牌名称仅支持“小仓生活乐心宜”或“小仓生活”，"
            f"当前读取到：{'、'.join(unknown[:5])}"
        )
    mapped_brands = list(dict.fromkeys(brand_mapping[value] for value in unique_values))
    if len(mapped_brands) != 1:
        raise ValueError(
            "品类关联订单物理D列存在多个我方品牌："
            + "、".join(unique_values[:5])
            + "；一次任务只能计算一个我方品牌"
        )
    return mapped_brands[0]


def normalize_city_name(value: object) -> str:
    text = str(value).strip()
    if not text:
        return ""
    for municipality in ("北京", "天津", "上海", "重庆"):
        if text.startswith(municipality):
            return municipality
    return text[:-1] if text.endswith("市") and len(text) > 1 else text


def infer_city_from_orders(orders: pd.DataFrame) -> str:
    if not len(orders.columns):
        raise ValueError("品类关联订单没有可读取的列，无法读取城市")
    column = "城市" if "城市" in orders.columns else orders.columns[0]
    values = [
        normalize_city_name(value)
        for value in orders[column].dropna().unique().tolist()
        if normalize_city_name(value)
    ]
    unique_values = list(dict.fromkeys(values))
    if len(unique_values) == 1:
        return unique_values[0]
    if not unique_values:
        raise ValueError("品类关联订单没有城市信息")
    raise ValueError(
        "品类关联订单存在多个城市："
        + "、".join(unique_values[:5])
        + "；一次任务只能计算一个城市"
    )


def infer_store_name_from_order_file(order_path: Path) -> str:
    _, orders = find_sheet(order_path, {"仓店商品编码", "商品数量"})
    return infer_store_name_from_orders(orders)


def infer_own_brand_from_order_file(order_path: Path) -> str:
    _, orders = find_sheet(order_path, {"仓店商品编码", "商品数量"})
    return infer_own_brand_from_orders(orders)


def infer_city_from_order_file(order_path: Path) -> str:
    _, orders = find_sheet(order_path, {"仓店商品编码", "商品数量"})
    return infer_city_from_orders(orders)


def fill_missing_anchor_fields(pool: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, int]]:
    """Fill missing multi-spec metadata from the current store's item pool."""
    result = pool.copy()
    required = (
        "多规格商品类型",
        "是否多规格锚定品",
        "多规格锚定品标签",
        "锚定品判断逻辑",
    )
    for column in required:
        if column not in result.columns:
            result[column] = ""

    result["_商品编码文本"] = result["商品编码"].map(code_text)
    result["_spuid文本"] = result["spuid"].map(code_text)
    result["_是否多规格"] = (
        result["是否多规格"].fillna("").astype(str).str.strip().eq("多规格商品")
    )
    result["_商品组键"] = np.where(
        result["_是否多规格"] & result["_spuid文本"].ne(""),
        result["_spuid文本"],
        result["_商品编码文本"],
    )

    filled_counts = {column: 0 for column in required}

    def fill_blank(index: object, column: str, value: str) -> None:
        current = code_text(result.at[index, column])
        if current:
            return
        result.at[index, column] = value
        filled_counts[column] += 1

    single_mask = ~result["_是否多规格"]
    for index in result.index[single_mask]:
        fill_blank(index, "多规格商品类型", "单规格商品")
        fill_blank(index, "是否多规格锚定品", "否")
        fill_blank(index, "多规格锚定品标签", "单规格商品不适用")
        fill_blank(
            index,
            "锚定品判断逻辑",
            "单规格商品，不参与多规格商品组锚定品选择。",
        )

    multi = result[result["_是否多规格"]].copy()
    for group_code, group in multi.groupby("_商品组键", sort=False, dropna=False):
        valid = group.copy()
        valid["_售价数"] = pd.to_numeric(valid["我方售价"], errors="coerce")
        valid["_销量数"] = pd.to_numeric(valid["我方销量"], errors="coerce").fillna(0)
        valid = valid[valid["_售价数"].notna()].copy()
        unique_prices = valid["_售价数"].nunique(dropna=True)
        group_type = "同售价多规格商品" if unique_prices <= 1 else "异售价多规格商品"

        explicit = group[
            group["是否多规格锚定品"]
            .fillna("")
            .astype(str)
            .str.strip()
            .eq("是")
        ]
        anchor_code = ""
        rule_text = ""
        if not explicit.empty:
            anchor_code = code_text(explicit.iloc[0].get("商品编码"))
            rule_text = (
                f"同组已有明确锚定品商品编码={anchor_code}，保留基准表判断；"
                "其他缺失记录补齐为非锚定品。"
            )
        elif not valid.empty:
            if group_type == "同售价多规格商品":
                selected = valid.sort_values(
                    ["_销量数", "_商品编码文本"],
                    ascending=[True, True],
                    kind="stable",
                ).iloc[0]
                rule_text = (
                    "同售价多规格：在我方售价有效SKU中按我方销量最低优先，"
                    "销量并列取商品编码最小。"
                )
            else:
                selected = valid.sort_values(
                    ["_售价数", "_销量数", "_商品编码文本"],
                    ascending=[True, True, True],
                    kind="stable",
                ).iloc[0]
                rule_text = (
                    "异售价多规格：在我方售价有效SKU中按我方售价最低优先，"
                    "同价再取我方销量最低，最后取商品编码最小。"
                )
            anchor_code = code_text(selected.get("商品编码"))
            selected_indexes = group[
                group["_商品编码文本"].eq(anchor_code)
            ].index
            for selected_index in selected_indexes:
                result.at[selected_index, "是否多规格锚定品"] = "是"
                result.at[selected_index, "多规格锚定品标签"] = "锚定品"
                result.at[selected_index, "锚定品判断逻辑"] = (
                    f"同组锚定品商品编码={anchor_code}；{rule_text}"
                )
        else:
            rule_text = "组内我方售价均为空，当前不产出锚定品。"

        for index in group.index:
            item_code = code_text(result.at[index, "商品编码"])
            is_anchor = bool(anchor_code and item_code == anchor_code)
            fill_blank(index, "多规格商品类型", group_type)
            fill_blank(index, "是否多规格锚定品", "是" if is_anchor else "否")
            fill_blank(index, "多规格锚定品标签", "锚定品" if is_anchor else "非锚定品")
            fill_blank(
                index,
                "锚定品判断逻辑",
                f"同组锚定品商品编码={anchor_code or '无'}；{rule_text}",
            )

    result = result.drop(
        columns=["_商品编码文本", "_spuid文本", "_是否多规格", "_商品组键"]
    )
    return result, filled_counts


def build_own_pool(config: dict, work_dir: Path) -> dict:
    own_base_path = Path(config["own_base"])
    order_path = Path(config["orders"])
    activity_path = Path(config["activities"])
    status_path = Path(config["statuses"])
    own_brand = config["own_brand"]
    city = config["city"]

    _, base = find_sheet(own_base_path, {"商品编码", "我方售价", "我方进价"})
    base = base.copy()
    base["_商品编码键"] = base["商品编码"].map(code_text)

    marketing_column = first_existing(
        base.columns,
        ["是否营销 多规格", "是否营销多规格", "营销多规格标签"],
    )
    if marketing_column:
        is_marketing = base[marketing_column].astype(str).str.strip().eq("是")
    else:
        is_marketing = pd.Series(False, index=base.index)

    brand_count_candidates = (
        ["小仓中台出现次数", "小仓中台商品出现次数"]
        if own_brand == "小仓生活"
        else ["乐心宜中台出现次数", "乐心宜中台商品出现次数"]
    )
    brand_count_column = first_existing(base.columns, brand_count_candidates)
    if brand_count_column:
        brand_count = pd.to_numeric(base[brand_count_column], errors="coerce").fillna(0)
        include_mask = (~is_marketing) | brand_count.ge(1)
    else:
        include_mask = ~is_marketing
    pool = base.loc[include_mask].copy()
    pool["_原始行号"] = pool.index + 2

    _, orders = find_sheet(order_path, {"仓店商品编码", "商品数量"})
    orders = orders.copy()
    store_name = infer_store_name_from_orders(orders)
    orders["_商品编码键"] = orders["仓店商品编码"].map(code_text)
    orders["_销量"] = pd.to_numeric(orders["商品数量"], errors="coerce").fillna(0)
    amount_column = first_existing(
        orders.columns,
        ["商品原价金额", "商品销售额", "交易额"],
    )
    subsidy_column = first_existing(
        orders.columns,
        ["商品商家补贴", "商家补贴", "商品补贴金额"],
    )
    orders["_订单原价金额"] = (
        pd.to_numeric(orders[amount_column], errors="coerce").fillna(0)
        if amount_column
        else 0
    )
    orders["_我方补贴额"] = (
        pd.to_numeric(orders[subsidy_column], errors="coerce").fillna(0)
        if subsidy_column
        else 0
    )
    order_agg = orders.groupby("_商品编码键", as_index=False).agg(
        我方销量=("_销量", "sum"),
        订单商品原价金额=("_订单原价金额", "sum"),
        我方补贴额=("_我方补贴额", "sum"),
    )

    activities, activity_meta = read_activity_table(activity_path)
    activities = activities.copy()
    activities["_商品编码键"] = activities["商品编码"].map(code_text)
    activities["_活动价"] = pd.to_numeric(activities["促销价"], errors="coerce")
    time_column = first_existing(
        activities.columns,
        ["活动开始时间", "开始时间", "创建时间", "更新时间"],
    )
    activities["_开始时间"] = (
        pd.to_datetime(activities[time_column], errors="coerce")
        if time_column
        else pd.NaT
    )
    if "活动状态" in activities.columns:
        ongoing = activities[
            activities["活动状态"].astype(str).str.strip().eq("进行中")
            & activities["_活动价"].notna()
        ].copy()
    else:
        ongoing = activities[activities["_活动价"].notna()].copy()
    ongoing = ongoing.sort_values(
        ["_商品编码键", "_开始时间"],
        ascending=[True, False],
        kind="stable",
    )
    keep_columns = ["_商品编码键", "_活动价", "_开始时间"]
    for column in ("活动名称", "活动状态"):
        if column in ongoing.columns:
            keep_columns.append(column)
    latest_activity = ongoing.drop_duplicates("_商品编码键", keep="first")[
        keep_columns
    ].rename(
        columns={
            "_活动价": "匹配活动价",
            "_开始时间": "匹配活动开始时间",
            "活动名称": "匹配活动名称",
            "活动状态": "匹配活动状态",
        }
    )

    _, statuses = find_sheet(status_path, {"商品编码"})
    statuses = statuses.copy()
    statuses["_商品编码键"] = statuses["商品编码"].map(code_text)
    status_column = choose_status_column(statuses, own_brand, store_name)
    status_map = (
        statuses.groupby("_商品编码键")[status_column]
        .agg(
            lambda values: (
                "上线"
                if values.astype(str).str.strip().isin({"上线", "是", "1"}).any()
                else "下线"
            )
        )
        .reset_index()
        .rename(columns={status_column: "匹配上下线状态"})
    )

    pool = pool.merge(order_agg, how="left", on="_商品编码键")
    pool = pool.merge(latest_activity, how="left", on="_商品编码键")
    pool = pool.merge(status_map, how="left", on="_商品编码键")

    for column in ("我方销量", "订单商品原价金额", "我方补贴额"):
        pool[column] = pd.to_numeric(pool[column], errors="coerce").fillna(0)
    selling = pd.to_numeric(pool["我方售价"], errors="coerce")
    order_original_amount = pd.to_numeric(
        pool["订单商品原价金额"], errors="coerce"
    )
    order_subsidy_amount = pd.to_numeric(pool["我方补贴额"], errors="coerce")
    valid_order_reference = (
        selling.gt(0)
        & order_original_amount.gt(0)
        & order_subsidy_amount.ge(0)
    )
    # 按业务确认口径直接计算单品补贴额，不再将 R/O 再乘一次售价。
    pool["单品补贴额"] = (
        order_subsidy_amount / order_original_amount
    ).where(valid_order_reference)
    order_activity = (selling - pool["单品补贴额"]).clip(lower=0.01)
    order_activity = order_activity.where(order_activity.le(selling), selling)
    fallback_activity = pd.to_numeric(
        pool["匹配活动价"], errors="coerce"
    ).fillna(selling)
    pool["原活动价"] = order_activity.where(
        valid_order_reference,
        fallback_activity,
    )
    pool["原活动价来源"] = np.select(
        [valid_order_reference, pool["匹配活动价"].notna()],
        [
            "品类订单表：R列商品商家补贴÷O列商品原价金额后从我方售价直接扣减",
            "品类订单表字段无效：回退活动商品列表最新进行中活动",
        ],
        default="品类订单表与活动商品列表均未命中：按我方售价",
    )
    pool["本店上下线状态"] = pool["匹配上下线状态"].fillna("本店未命中")
    pool["是否本店上线"] = np.where(
        pool["本店上下线状态"].eq("上线"), "是", "否"
    )
    pool, anchor_fill_counts = fill_missing_anchor_fields(pool)
    fee_cap = 12.6 if city == "北京" else 11.4
    pool["综合费率金额"] = np.minimum(selling * 0.30, fee_cap)
    pool["综合费率率"] = pool["综合费率金额"] / selling.replace(0, np.nan)
    pool["我方交易额"] = selling.fillna(0) * pool["我方销量"]
    pool["原活动补贴率"] = 1 - pool["原活动价"] / selling.replace(0, np.nan)
    pool["门店品牌"] = own_brand
    pool["城市"] = city
    pool["门店名称"] = store_name

    pool["_编码出现序号"] = pool.groupby("_商品编码键").cumcount() + 1
    pool["汇总计入标识"] = np.where(pool["_编码出现序号"].eq(1), "是", "否")
    pool["去重计入销量"] = np.where(
        pool["_编码出现序号"].eq(1), pool["我方销量"], 0
    )
    pool["去重计入交易额"] = np.where(
        pool["_编码出现序号"].eq(1), pool["我方交易额"], 0
    )
    pool["去重计入我方补贴额"] = np.where(
        pool["_编码出现序号"].eq(1), pool["我方补贴额"], 0
    )
    pool["基准表原始行号"] = pool["_原始行号"]

    base_columns = [column for column in base.columns if column != "_商品编码键"]
    added_columns = [
        "门店品牌",
        "城市",
        "门店名称",
        "本店上下线状态",
        "是否本店上线",
        "我方销量",
        "我方交易额",
        "订单商品原价金额",
        "我方补贴额",
        "单品补贴额",
        "原活动价",
        "原活动价来源",
        "匹配活动开始时间",
        "匹配活动名称",
        "匹配活动状态",
        "综合费率金额",
        "综合费率率",
        "原活动补贴率",
        "汇总计入标识",
        "去重计入销量",
        "去重计入交易额",
        "去重计入我方补贴额",
        "基准表原始行号",
    ]
    output_columns = base_columns + [
        column for column in added_columns if column not in base_columns
    ]
    for column in output_columns:
        if column not in pool.columns:
            pool[column] = None
    output = pool[output_columns].copy()
    for column in {"商品编码", "UPC", "spuid", "原商品编码"}.intersection(
        output.columns
    ):
        output[column] = output[column].map(code_text)
    if "匹配活动开始时间" in output.columns:
        output["匹配活动开始时间"] = pd.to_datetime(
            output["匹配活动开始时间"], errors="coerce"
        ).dt.strftime("%Y-%m-%d %H:%M:%S")
    output = output.replace({np.nan: None, pd.NaT: None})

    payload = {
        "columns": output_columns,
        "rows": output.values.tolist(),
        "formats": {
            "identifierColumns": [
                column
                for column in output_columns
                if column in {"商品编码", "UPC", "spuid", "原商品编码"}
            ],
            "currencyColumns": [
                column
                for column in (
                    "我方售价",
                    "我方进价",
                    "我方交易额",
                    "订单商品原价金额",
                    "我方补贴额",
                    "原活动价",
                    "综合费率金额",
                    "去重计入交易额",
                    "去重计入我方补贴额",
                )
                if column in output_columns
            ],
            "percentageColumns": [
                column
                for column in ("综合费率率", "原活动补贴率")
                if column in output_columns
            ],
            "countColumns": [
                column
                for column in ("我方销量", "去重计入销量", "基准表原始行号")
                if column in output_columns
            ],
        },
    }
    payload_path = work_dir / "pool_payload.json"
    payload_path.write_text(
        json.dumps(payload, ensure_ascii=False, default=str),
        encoding="utf-8",
    )
    return {
        "pool_payload": str(payload_path),
        "detail_rows": len(output),
        "unique_codes": int(pool["_商品编码键"].nunique()),
        "online_unique": int(
            pool.loc[pool["是否本店上线"].eq("是"), "_商品编码键"].nunique()
        ),
        "status_column": status_column,
        "store_name": store_name,
        "fee_cap": fee_cap,
        "anchor_fill_counts": anchor_fill_counts,
        **activity_meta,
    }


def load_own_group_spu_map(own_base_path: Path) -> dict[str, str]:
    """Read the confirmed product-group SPU from the baseline group sheet."""
    workbook = pd.ExcelFile(own_base_path)
    if "我方商品组" in workbook.sheet_names:
        groups = pd.read_excel(
            own_base_path, sheet_name="我方商品组", dtype=object
        )
    else:
        _, groups = find_sheet(own_base_path, {"商品组编码"})

    if "商品组编码" not in groups.columns:
        raise ValueError(
            f"{own_base_path.name} 的我方商品组 sheet 未找到字段：商品组编码"
        )
    spu_column = first_existing(
        groups.columns, ["spu", "建议新spu", "建议spu", "人工spu"]
    )
    if not spu_column:
        raise ValueError(
            f"{own_base_path.name} 的我方商品组 sheet 未找到SPU字段："
            "spu（兼容：建议新spu、建议spu、人工spu）"
        )

    result: dict[str, str] = {}
    for group_code, spu in groups[["商品组编码", spu_column]].itertuples(
        index=False
    ):
        key = code_text(group_code)
        if key:
            result[key] = code_text(spu)
    return result


def column_index_to_name(index: int) -> str:
    result = ""
    value = index + 1
    while value:
        value, remainder = divmod(value - 1, 26)
        result = chr(65 + remainder) + result
    return result


def detect_own_code_column(frame: pd.DataFrame, brand: str, sheet_name: str) -> str:
    normalized_columns = [
        re.sub(r"\s+", "", str(column)) for column in frame.columns
    ]
    for marker in ("商品编码统一", "我方商品编码", "小仓商品编码"):
        for index, normalized in enumerate(normalized_columns):
            if marker in normalized:
                return column_index_to_name(index)
    return ""


def baseline_sources(config: dict) -> list[dict]:
    result = []
    for brand, paths in config.get("baseline_pools", {}).items():
        for file_index, raw_path in enumerate(paths):
            path = Path(raw_path)
            workbook = pd.ExcelFile(path)
            matched_sheet = False
            for sheet_name in workbook.sheet_names:
                if "匹配" not in sheet_name:
                    continue
                frame = pd.read_excel(path, sheet_name=sheet_name, dtype=object)
                required = {"sku_id", "商品名称", "规格"}
                if not required.issubset(frame.columns):
                    continue
                own_column = detect_own_code_column(frame, brand, sheet_name)
                if not own_column:
                    continue
                result.append(
                    {
                        "brand": brand,
                        "source": f"{brand}-{path.stem}-{sheet_name}",
                        "path": path,
                        "sheet": sheet_name,
                        "own_col": own_column,
                    }
                )
                matched_sheet = True
            if not matched_sheet:
                raise ValueError(f"{path.name} 未找到可用的匹配表 sheet")
    city = config.get("city", "")
    return sorted(
        result,
        key=lambda item: (
            item["brand"],
            0 if city and city in item["source"] else 1,
        ),
    )


def run(config_path: Path, output_path: Path) -> dict:
    config_path = config_path.resolve()
    output_path = output_path.resolve()
    config = json.loads(config_path.read_text(encoding="utf-8"))
    job_dir = config_path.parent
    work_dir = job_dir / "multi_work"
    work_dir.mkdir(parents=True, exist_ok=True)

    own_meta = build_own_pool(config, work_dir)
    config["store_name"] = own_meta["store_name"]
    config_path.write_text(
        json.dumps(config, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    import work.shibei_own_pool.build_full_competitor_data as builder

    business_pools = {
        brand: (details["store_name"], Path(details["path"]))
        for brand, details in config["business_pools"].items()
    }
    builder.WORK_DIR = work_dir
    builder.OWN_PAYLOAD_PATH = Path(own_meta["pool_payload"])
    builder.CATEGORY_MAP_PATH = Path(config["category_map"])
    builder.BUSINESS_POOLS = business_pools
    builder.BASELINE_SOURCES = baseline_sources(config)
    builder.OWN_BRAND = config["own_brand"]
    builder.OWN_CITY = config["city"]
    builder.OWN_STORE_NAME = config["store_name"]
    builder.OWN_GROUP_SPU_MAP = load_own_group_spu_map(Path(config["own_base"]))
    builder.main()

    export_json_workbook(work_dir, output_path)
    if not output_path.exists():
        raise RuntimeError("多竞对基础数据 Excel 未生成")
    removed_columns = remove_fixed_spu_process_columns(output_path)

    manifest = json.loads((work_dir / "manifest.json").read_text(encoding="utf-8"))
    result = {
        "output": str(output_path),
        "own": own_meta,
        "sheet_count": len(manifest["sheetOrder"]),
        "sheets": manifest["sheetOrder"],
        "stats": manifest["stats"],
        "fixed_spu_process_columns_removed": removed_columns,
    }
    (job_dir / "multi_competitor_summary.json").write_text(
        json.dumps(result, ensure_ascii=False, indent=2, default=str),
        encoding="utf-8",
    )
    return result


if __name__ == "__main__":
    if len(sys.argv) != 3:
        raise SystemExit(
            "Usage: multi_competitor_pipeline.py <config.json> <output.xlsx>"
        )
    result = run(Path(sys.argv[1]), Path(sys.argv[2]))
    print(json.dumps(result, ensure_ascii=False, indent=2, default=str))
