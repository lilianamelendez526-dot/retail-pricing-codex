from __future__ import annotations

import argparse
import json
import math
import re
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from retail_calc_web.competitor_price_fields import (
    competitor_activity_series,
    competitor_sale_series,
    validate_competitor_price_schema,
)


DEFAULT_INPUT_DIR = PROJECT_ROOT / "input"
DEFAULT_INPUT1_FILE = DEFAULT_INPUT_DIR / "historical_competitor_matches.xlsx"
DEFAULT_INPUT2_FILE = DEFAULT_INPUT_DIR / "competitor_store_data.xlsx"
DEFAULT_INPUT3_FILE = DEFAULT_INPUT_DIR / "store_baseline.xlsx"

DEFAULT_WORK_DIR = Path(__file__).resolve().parent

SAMPLE_SHEET_CANDIDATES = [
    ("匹配表-北京乐购达百子湾", ["匹配表-北京乐购达百子湾"]),
    ("匹配表-北京乐购达马家堡", ["匹配表-北京乐购达马家堡"]),
    (
        "匹配表-天津乐购达红旗南路",
        [
            "匹配表-天津乐购达红旗南路",
            "匹配表-天津乐购达南路",
            "天津乐购达红旗南路",
            "天津乐购达南路",
        ],
    ),
]
INPUT2_SHEET_CANDIDATES = ["商品详情-多规格多行显示", "商品详情"]
INPUT3_SHEET = "门店数据"

SIZE_MARKERS = ["尺码可选", "码数可选", "均码", "建议", "身高", "童码"]
COLOR_MARKERS = [
    "颜色可选",
    "花色可选",
    "图案可选",
    "黑色",
    "白色",
    "灰色",
    "红色",
    "粉色",
    "蓝色",
    "绿色",
    "紫色",
    "黄色",
    "橙色",
    "金色",
    "银色",
    "米白",
    "米色",
    "咖色",
    "棕色",
    "卡其",
    "酒红",
    "雅黑",
    "浅灰",
    "深灰",
    "美人粉",
    "海松绿",
    "藕合色",
    "桔色",
    "肤色",
]
SIZE_RE = re.compile(
    r"(?:^|[^a-z])(xs|s|m|l|xl|xxl|xxxl|2xl|3xl|4xl|5xl)(?:码|号)?(?:$|[^a-z])|"
    r"\d{2,3}-\d{2,3}(?:斤|cm|CM|码)|\d+码|[大小中](?:号|码)",
    re.I,
)
DIMENSION_RE = re.compile(
    r"\d+(?:\.\d+)?\s*(?:cm|厘米|mm|m|米)|直径\s*\d+|"
    r"\d+(?:\.\d+)?\s*[*x×]\s*\d+(?:\.\d+)?(?:\s*[*x×]\s*\d+(?:\.\d+)?)?",
    re.I,
)
COUNT_RE = re.compile(
    r"\d+(?:\.\d+)?\s*(?:ml|l|g|kg|克|千克|升|斤|片|只|条|支|包|袋|张|卷|个|双|盒|杯|根|瓶|颗|枚)|"
    r"单条|单只|单包|单片|单瓶|单个|体验装|实惠装|家庭装|组合装|套装",
    re.I,
)


def is_blank(value: object) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    if isinstance(value, str) and value.strip() == "":
        return True
    return False


def clean_text(value: object) -> str:
    if is_blank(value):
        return ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if float(value).is_integer():
            return str(int(value))
    text = str(value).strip()
    return "" if text.lower() == "nan" else text


def safe_float(value: object) -> float | None:
    text = clean_text(value)
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def normalize_numeric_identifier(value: object) -> str:
    text = clean_text(value)
    if not text:
        return ""

    compact = re.sub(r"\s+", "", text).replace(",", "")
    compact = compact.strip("'").strip('"')

    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?", compact):
        try:
            numeric = Decimal(compact)
            if numeric == numeric.to_integral_value():
                return format(numeric.quantize(Decimal("1")), "f")
            return format(numeric.normalize(), "f").rstrip("0").rstrip(".")
        except InvalidOperation:
            pass

    return re.sub(r"\.0+$", "", compact)


def normalize_upc(value: object) -> str:
    return normalize_numeric_identifier(value)


def normalize_product_code(value: object) -> str:
    return normalize_numeric_identifier(value)


def sanitize(value: object) -> object:
    if isinstance(value, dict):
        return {key: sanitize(val) for key, val in value.items()}
    if isinstance(value, list):
        return [sanitize(item) for item in value]
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return None
    return value


def join_unique(series: pd.Series, sep: str = " | ") -> str:
    values: list[str] = []
    for value in series:
        text = clean_text(value)
        if text and text not in values:
            values.append(text)
    return sep.join(values)


def load_sheet(path: Path, sheet_name: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=sheet_name, dtype=str)
    df.columns = [clean_text(col) for col in df.columns]
    for col in df.columns:
        df[col] = df[col].map(clean_text)
    return df


def resolve_input2_sheet(input2_file: Path) -> str:
    workbook = pd.ExcelFile(input2_file)
    available_sheet_names = {clean_text(name): name for name in workbook.sheet_names}
    for candidate in INPUT2_SHEET_CANDIDATES:
        actual_name = available_sheet_names.get(clean_text(candidate), "")
        if actual_name:
            return actual_name
    raise ValueError(
        "输入项2未找到可用sheet，优先识别“商品详情-多规格多行显示”，"
        "若不存在则回退识别“商品详情”。"
    )


def resolve_available_sample_sheets(input1_file: Path) -> list[tuple[str, str]]:
    workbook = pd.ExcelFile(input1_file)
    available_sheet_names = {clean_text(name): name for name in workbook.sheet_names}
    resolved: list[tuple[str, str]] = []
    for canonical_name, candidates in SAMPLE_SHEET_CANDIDATES:
        actual_name = ""
        for candidate in candidates:
            actual_name = available_sheet_names.get(clean_text(candidate), "")
            if actual_name:
                break
        if actual_name:
            resolved.append((canonical_name, actual_name))
    return resolved


def prepare_input1_sheet(input1_file: Path, sheet_name: str) -> pd.DataFrame:
    df = load_sheet(input1_file, sheet_name).copy()
    validate_competitor_price_schema(
        df,
        source_label=f"竞对基础数据“{input1_file.name}”sheet“{sheet_name}”",
    )
    code_col = next(
        col for col in df.columns if "商品编码统一" in col and "正确格式" in col
    )
    df["样本sheet"] = sheet_name
    df["样本我方商品编码"] = df[code_col].map(normalize_product_code)
    df["样本UPC"] = df["upc码"].map(normalize_upc)
    df["样本商品名称"] = df["商品名称"].map(clean_text)
    df["样本规格"] = df["规格"].map(clean_text)
    df["样本竞对sku_id"] = df["sku_id"].map(clean_text)
    df["样本竞对商品ID"] = df["商品ID"].map(clean_text)
    df["样本行号"] = range(2, len(df) + 2)
    return df


def prepare_input2(input2_file: Path, sheet_name: str) -> pd.DataFrame:
    df = load_sheet(input2_file, sheet_name).copy()
    validate_competitor_price_schema(
        df,
        source_label=f"竞对商圈数据“{input2_file.name}”sheet“{sheet_name}”",
    )
    df["输入2原始行号"] = range(2, len(df) + 2)
    df["输入2UPC"] = df["upc码"].map(normalize_upc)
    df["输入2商品名称"] = df["商品名称"].map(clean_text)
    df["输入2规格"] = df["规格"].map(clean_text)
    df["sku_id"] = df["sku_id"].map(clean_text)
    df = df.drop_duplicates(subset=["sku_id"], keep="first").copy()
    df["输入2行号"] = range(2, len(df) + 2)
    return df


def prepare_input3_full(input3_file: Path) -> pd.DataFrame:
    df = load_sheet(input3_file, INPUT3_SHEET).copy()
    df["商品编码"] = df["商品编码"].map(normalize_product_code)
    df["SPUID"] = df["SPUID"].map(clean_text)
    if "多规格/单规格" not in df.columns:
        df["多规格/单规格"] = ""
    for col in ["我方售价", "小仓城市店均销量"]:
        if col in df.columns:
            df[col] = df[col].map(safe_float)
    return df


def prepare_input3_lookup(input3_df: pd.DataFrame) -> pd.DataFrame:
    lookup_cols = [
        "商品编码",
        "SPUID",
        "多规格/单规格",
        "我方售价",
        "城市商品名称",
        "规格",
        "一级类目",
        "二级类目",
        "三级类目",
        "商品大类",
        "门店名称",
    ]
    df = input3_df[input3_df["商品编码"] != ""].copy()
    return df[lookup_cols].drop_duplicates(subset=["商品编码"]).copy()


def price_bucket(series: pd.Series) -> list[float]:
    values = []
    for value in series.dropna():
        values.append(round(float(value), 4))
    return sorted(set(values))


def pick_smallest_identifier(df: pd.DataFrame, id_col: str) -> pd.DataFrame:
    out = df.copy()
    out["_id_num"] = pd.to_numeric(out[id_col], errors="coerce")
    out.sort_values(
        ["_id_num", id_col],
        ascending=[True, True],
        inplace=True,
        na_position="last",
    )
    return out


def build_input3_with_anchor(input3_df: pd.DataFrame) -> pd.DataFrame:
    df = input3_df.copy()
    df["多规格商品类型"] = ""
    df["是否锚定品"] = ""
    df["锚定品商品编码"] = ""
    df["锚定品商品名称"] = ""
    df["锚定品规格"] = ""
    df["锚定品价格"] = None
    df["锚定品判断原因"] = ""

    single_mask = df["多规格/单规格"] != "多规格商品"
    df.loc[single_mask, "多规格商品类型"] = "单规格商品"
    df.loc[single_mask, "是否锚定品"] = "否"
    df.loc[single_mask, "锚定品判断原因"] = "单规格商品，不参与多规格组锚定品识别。"

    multi_df = df[(df["多规格/单规格"] == "多规格商品") & (df["SPUID"] != "")].copy()
    for _, group in multi_df.groupby("SPUID", sort=False):
        valid_group = group[group["我方售价"].notna()].copy()
        if valid_group.empty:
            for idx in group.index:
                df.at[idx, "多规格商品类型"] = "多规格商品-缺售价"
                df.at[idx, "是否锚定品"] = "否"
                df.at[idx, "锚定品判断原因"] = "我方售价为空，当前SPUID组内无有效商品，暂无法识别锚定品。"
            continue

        prices = price_bucket(valid_group["我方售价"])
        if len(prices) <= 1:
            group_type = "同售价多规格"
            candidates = valid_group.copy()
            candidates["_sales"] = pd.to_numeric(candidates["小仓城市店均销量"], errors="coerce")
            candidates["_sales"] = candidates["_sales"].fillna(float("inf"))
            candidates = pick_smallest_identifier(candidates, "商品编码")
            candidates.sort_values(
                ["_sales", "_id_num", "商品编码"],
                ascending=[True, True, True],
                inplace=True,
                na_position="last",
            )
            anchor_idx = int(candidates.index[0])
            anchor_reason = (
                "同售价多规格：组内我方售价一致，按城市店均销量最低优先选择锚定品；"
                "如仍并列，则取商品编码最小的商品。"
            )
        else:
            group_type = "异售价多规格"
            min_price = min(prices)
            candidates = valid_group[valid_group["我方售价"].round(4) == min_price].copy()
            candidates["_sales"] = pd.to_numeric(candidates["小仓城市店均销量"], errors="coerce")
            candidates["_sales"] = candidates["_sales"].fillna(float("inf"))
            candidates = pick_smallest_identifier(candidates, "商品编码")
            candidates.sort_values(
                ["_sales", "_id_num", "商品编码"],
                ascending=[True, True, True],
                inplace=True,
                na_position="last",
            )
            anchor_idx = int(candidates.index[0])
            anchor_reason = (
                f"异售价多规格：组内按最低我方售价选择锚定品，当前最低我方售价为{min_price:.2f}元；"
                "如最低售价并列，则取城市店均销量最低，再取商品编码最小的商品。"
            )

        anchor_row = df.loc[anchor_idx]
        anchor_code = clean_text(anchor_row["商品编码"])
        anchor_name = clean_text(anchor_row["城市商品名称"])
        anchor_spec = clean_text(anchor_row["规格"])
        anchor_price = anchor_row["我方售价"]

        for idx in group.index:
            df.at[idx, "多规格商品类型"] = group_type
            df.at[idx, "锚定品商品编码"] = anchor_code
            df.at[idx, "锚定品商品名称"] = anchor_name
            df.at[idx, "锚定品规格"] = anchor_spec
            df.at[idx, "锚定品价格"] = anchor_price
            if pd.isna(df.at[idx, "我方售价"]):
                df.at[idx, "是否锚定品"] = "否"
                df.at[idx, "锚定品判断原因"] = (
                    f"我方售价为空，不参与锚定品计算；同组锚定品为商品编码{anchor_code}，"
                    f"商品名称“{anchor_name}”，规格“{anchor_spec}”。"
                )
            elif int(idx) == anchor_idx:
                df.at[idx, "是否锚定品"] = "是"
                df.at[idx, "锚定品判断原因"] = anchor_reason
            else:
                df.at[idx, "是否锚定品"] = "否"
                df.at[idx, "锚定品判断原因"] = (
                    f"同组锚定品为商品编码{anchor_code}，商品名称“{anchor_name}”，规格“{anchor_spec}”；"
                    f"锚定品价格为{anchor_price:.2f}元。"
                )

    multi_without_spuid = df[(df["多规格/单规格"] == "多规格商品") & (df["SPUID"] == "")]
    if not multi_without_spuid.empty:
        df.loc[multi_without_spuid.index, "多规格商品类型"] = "多规格商品-缺SPUID"
        df.loc[multi_without_spuid.index, "是否锚定品"] = "否"
        df.loc[multi_without_spuid.index, "锚定品判断原因"] = "标记为多规格商品，但缺少SPUID，暂无法识别组内锚定品。"
    return df


def build_sheet_indexes(sample_df: pd.DataFrame) -> tuple[dict[str, list[dict[str, str]]], dict[tuple[str, str], list[dict[str, str]]]]:
    upc_index: dict[str, list[dict[str, str]]] = {}
    name_spec_index: dict[tuple[str, str], list[dict[str, str]]] = {}

    for _, row in sample_df.iterrows():
        record = row.to_dict()
        code = normalize_product_code(record["样本我方商品编码"])
        if code in {"", "待补充"}:
            continue

        upc = clean_text(record["样本UPC"])
        if upc:
            upc_index.setdefault(upc, []).append(record)

        key = (clean_text(record["样本商品名称"]), clean_text(record["样本规格"]))
        if key[0] and key[1]:
            name_spec_index.setdefault(key, []).append(record)

    return upc_index, name_spec_index


def choose_first(records: list[dict[str, str]] | None) -> dict[str, str] | None:
    if not records:
        return None
    return records[0]


def choose_best_competitor_row(group: pd.DataFrame) -> pd.Series:
    ranked = group.copy()
    ranked["_竞对活动价排序"] = ranked["竞对活动价"].map(safe_float)
    ranked["_竞对售价排序"] = ranked["竞对售价"].map(safe_float)
    ranked["_竞对销量排序"] = ranked["竞对销量"].map(safe_float)
    ranked["_竞对活动价为空"] = ranked["_竞对活动价排序"].isna()
    ranked["_竞对售价为空"] = ranked["_竞对售价排序"].isna()
    ranked["_竞对skuid数值"] = pd.to_numeric(ranked["竞对skuid"], errors="coerce")
    ranked.sort_values(
        ["_竞对活动价为空", "_竞对活动价排序", "_竞对售价为空", "_竞对售价排序", "_竞对skuid数值", "竞对skuid"],
        ascending=[True, True, True, True, True, True],
        inplace=True,
        na_position="last",
    )
    return ranked.iloc[0]


def match_input2_row(
    row: pd.Series,
    sheet_indexes: list[tuple[str, dict[str, list[dict[str, str]]], dict[tuple[str, str], list[dict[str, str]]]]],
) -> tuple[str, dict[str, str] | None]:
    upc = clean_text(row["输入2UPC"])
    if upc:
        for _, upc_index, _ in sheet_indexes:
            match = choose_first(upc_index.get(upc))
            if match is not None:
                return "UPC匹配", match

    key = (clean_text(row["输入2商品名称"]), clean_text(row["输入2规格"]))
    if key[0] and key[1]:
        for _, _, name_spec_index in sheet_indexes:
            match = choose_first(name_spec_index.get(key))
            if match is not None:
                return "名称+规格匹配", match

    return "未匹配", None


def build_competitor_anchor_fields(merged_df: pd.DataFrame) -> pd.DataFrame:
    df = merged_df.copy()
    df["竞对多规格价格类型"] = ""
    df["竞对是否锚定品"] = ""
    df["竞对锚定品skuid"] = ""
    df["竞对锚定品商品名称"] = ""
    df["竞对锚定品规格"] = ""
    df["竞对锚定品活动价"] = None
    df["竞对展示价"] = None
    df["竞对锚定品判断原因"] = ""

    df["活动价数值"] = df["活动价"].map(safe_float)
    single_mask = df["是否多规格"] != "多规格商品"
    df.loc[single_mask, "竞对多规格价格类型"] = "单规格商品"
    df.loc[single_mask, "竞对是否锚定品"] = "否"
    df.loc[single_mask, "竞对展示价"] = df.loc[single_mask, "活动价数值"]
    df.loc[single_mask, "竞对锚定品判断原因"] = "单规格商品，不参与竞对多规格锚定品识别。"

    multi_df = df[df["是否多规格"] == "多规格商品"].copy()
    for itemid, group in multi_df.groupby("竞对商品id", sort=False):
        if clean_text(itemid) == "":
            for idx in group.index:
                df.at[idx, "竞对多规格价格类型"] = "多规格商品-缺商品id"
                df.at[idx, "竞对是否锚定品"] = "否"
                df.at[idx, "竞对锚定品判断原因"] = "竞对商品id为空，暂无法识别多规格组锚定品。"
            continue

        valid_group = group[group["活动价数值"].notna()].copy()
        if valid_group.empty:
            for idx in group.index:
                df.at[idx, "竞对多规格价格类型"] = "多规格商品-缺活动价"
                df.at[idx, "竞对是否锚定品"] = "否"
                df.at[idx, "竞对锚定品判断原因"] = "竞对活动价为空，当前商品id组内无有效活动价，暂无法识别锚定品。"
            continue

        prices = price_bucket(valid_group["活动价数值"])
        min_price = min(prices)
        if len(prices) <= 1:
            group_type = "同售价多规格"
            candidates = valid_group.copy()
            anchor_reason = (
                "同售价多规格：组内竞对活动价一致，按竞对活动价最低优先；"
                "如仍并列，则取竞对skuid最小的商品作为锚定品标识。"
            )
        else:
            group_type = "异售价多规格"
            candidates = valid_group[valid_group["活动价数值"].round(4) == min_price].copy()
            anchor_reason = (
                f"异售价多规格：组内按最低竞对活动价选择锚定品，当前最低竞对活动价为{min_price:.2f}元；"
                "如最低活动价并列，则取竞对skuid最小的商品。"
            )

        candidates = pick_smallest_identifier(candidates, "竞对skuid")
        anchor_idx = int(candidates.index[0])
        anchor_row = df.loc[anchor_idx]
        anchor_sku = clean_text(anchor_row["竞对skuid"])
        anchor_name = clean_text(anchor_row["竞对商品名称"])
        anchor_spec = clean_text(anchor_row["竞对规格"])
        anchor_price = anchor_row["活动价数值"]

        for idx in group.index:
            df.at[idx, "竞对多规格价格类型"] = group_type
            df.at[idx, "竞对锚定品skuid"] = anchor_sku
            df.at[idx, "竞对锚定品商品名称"] = anchor_name
            df.at[idx, "竞对锚定品规格"] = anchor_spec
            df.at[idx, "竞对锚定品活动价"] = anchor_price
            df.at[idx, "竞对展示价"] = min_price
            if int(idx) == anchor_idx:
                df.at[idx, "竞对是否锚定品"] = "是"
                df.at[idx, "竞对锚定品判断原因"] = anchor_reason
            else:
                df.at[idx, "竞对是否锚定品"] = "否"
                df.at[idx, "竞对锚定品判断原因"] = (
                    f"同组竞对锚定品为skuid {anchor_sku}，商品名称“{anchor_name}”，规格“{anchor_spec}”；"
                    f"锚定品活动价为{anchor_price:.2f}元。"
                )

    return df


def build_outputs(input1_file: Path, input2_file: Path, input3_file: Path) -> dict[str, object]:
    resolved_sample_sheets = resolve_available_sample_sheets(input1_file)
    if not resolved_sample_sheets:
        raise ValueError("输入项1未找到可用的历史竞对样本sheet，请至少保留北京乐购达马家堡或北京乐购达百子湾中的一个sheet。")

    sample_frames = [
        prepare_input1_sheet(input1_file, actual_sheet_name)
        for _, actual_sheet_name in resolved_sample_sheets
    ]
    sheet_indexes = []
    for df, (canonical_sheet_name, actual_sheet_name) in zip(sample_frames, resolved_sample_sheets):
        upc_index, name_spec_index = build_sheet_indexes(df)
        sheet_indexes.append((actual_sheet_name, upc_index, name_spec_index))

    input2_sheet_name = resolve_input2_sheet(input2_file)
    raw_input2_df = load_sheet(input2_file, input2_sheet_name).copy()
    raw_input2_row_count = int(len(raw_input2_df))
    raw_input2_df["sku_id"] = raw_input2_df["sku_id"].map(clean_text)
    input2_df = prepare_input2(input2_file, input2_sheet_name)
    deduped_input2_row_count = int(len(input2_df))
    input2_removed_row_count = raw_input2_row_count - deduped_input2_row_count
    input3_full_df = prepare_input3_full(input3_file)
    input3_lookup = prepare_input3_lookup(input3_full_df)
    input3_anchor_df = build_input3_with_anchor(input3_full_df)

    augmented_rows: list[dict[str, object]] = []
    for _, row in input2_df.iterrows():
        method, match = match_input2_row(row, sheet_indexes)
        output = {col: clean_text(row[col]) for col in input2_df.columns if not col.startswith("输入2")}
        output["匹配方式"] = method
        output["来源样本sheet"] = clean_text(match["样本sheet"]) if match else ""
        output["来源样本行号"] = clean_text(match["样本行号"]) if match else ""
        output["回填我方商品编码"] = normalize_product_code(match["样本我方商品编码"]) if match else ""
        output["来源样本竞对sku_id"] = clean_text(match["样本竞对sku_id"]) if match else ""
        output["来源样本竞对商品ID"] = clean_text(match["样本竞对商品ID"]) if match else ""
        augmented_rows.append(output)

    augmented_df = pd.DataFrame(augmented_rows)
    merged_df = augmented_df.merge(
        input3_lookup,
        left_on="回填我方商品编码",
        right_on="商品编码",
        how="left",
    )
    merged_df.rename(
        columns={
            "SPUID": "我方SPUID",
            "多规格/单规格": "我方商品类型",
            "城市商品名称": "输入项3商品名称",
            "规格_y": "输入项3规格",
            "一级类目": "输入项3一级类目",
            "二级类目": "输入项3二级类目",
            "三级类目": "输入项3三级类目",
            "商品大类": "输入项3商品大类",
            "门店名称": "输入项3门店名称",
        },
        inplace=True,
    )

    merged_df["竞对售价"] = competitor_sale_series(merged_df)
    merged_df["竞对活动价"] = competitor_activity_series(merged_df)
    merged_df["竞对销量"] = merged_df["商品月售"].map(safe_float)
    merged_df["竞对售价/我方售价"] = merged_df.apply(
        lambda row: (
            round(float(row["竞对售价"]) / float(row["我方售价"]), 6)
            if pd.notna(row.get("竞对售价")) and pd.notna(row.get("我方售价")) and float(row["我方售价"]) > 0
            else None
        ),
        axis=1,
    )
    merged_df["是否疑似非同品"] = merged_df["竞对售价/我方售价"].map(
        lambda value: "是" if value is not None and (value > 1.2 or value < 0.8) else ("否" if value is not None else "")
    )
    merged_df["疑似非同品原因"] = merged_df.apply(
        lambda row: (
            f"模块1预警：竞对售价/我方售价={row['竞对售价/我方售价']:.4f}，超出[0.8,1.2]区间，先保留匹配关系，后续由测算模块判断是否按无有效同品处理。"
            if row["是否疑似非同品"] == "是"
            else (
                "模块1预警：竞对售价/我方售价落在[0.8,1.2]区间内。"
                if row["是否疑似非同品"] == "否"
                else ""
            )
        ),
        axis=1,
    )
    merged_df["是否命中输入项3商品池"] = merged_df["商品编码"].map(
        lambda x: "是" if clean_text(x) else "否"
    )

    merged_df.rename(
        columns={
            "商品名称": "竞对商品名称",
            "规格_x": "竞对规格",
            "sku_id": "竞对skuid",
            "商品ID": "竞对商品id",
            "商品编码": "输入项3商品编码",
        },
        inplace=True,
    )

    itemid_counts = merged_df.groupby("竞对商品id", dropna=False)["竞对商品id"].transform("size")
    merged_df["是否多规格"] = itemid_counts.map(lambda x: "多规格商品" if int(x) >= 2 else "单规格商品")
    merged_df = build_competitor_anchor_fields(merged_df)

    spuid_group_map = (
        merged_df[merged_df["是否命中输入项3商品池"] == "是"]
        .groupby("竞对商品id", dropna=False)
        .agg(
            组级回填我方SPUID=("我方SPUID", join_unique),
            组级回填我方商品类型=("我方商品类型", join_unique),
        )
        .reset_index()
    )
    merged_df = merged_df.merge(spuid_group_map, on="竞对商品id", how="left")
    merged_df["我方SPUID"] = merged_df["组级回填我方SPUID"].map(clean_text)
    merged_df["我方商品类型"] = merged_df["组级回填我方商品类型"].map(clean_text)

    final_df = merged_df[merged_df["是否命中输入项3商品池"] == "是"].copy()
    final_df = final_df[
        [
            "竞对商品名称",
            "竞对规格",
            "竞对skuid",
            "竞对商品id",
            "是否多规格",
            "竞对多规格价格类型",
            "竞对是否锚定品",
            "竞对锚定品skuid",
            "竞对锚定品商品名称",
            "竞对锚定品规格",
            "竞对锚定品活动价",
            "竞对展示价",
            "我方售价",
            "竞对售价",
            "竞对活动价",
            "竞对销量",
            "竞对售价/我方售价",
            "是否疑似非同品",
            "疑似非同品原因",
            "回填我方商品编码",
            "我方SPUID",
            "我方商品类型",
            "匹配方式",
            "来源样本sheet",
            "来源样本行号",
            "输入项3商品名称",
            "输入项3规格",
            "输入项3一级类目",
            "输入项3二级类目",
            "输入项3三级类目",
            "输入项3商品大类",
            "输入项3门店名称",
        ]
    ].copy()

    unmatched_df = merged_df[merged_df["是否命中输入项3商品池"] == "否"].copy()

    my_competitor_item_map = (
        final_df.groupby("回填我方商品编码", dropna=False)
        .agg(
            匹配上的竞对商品编码=("竞对skuid", join_unique),
            匹配上的竞对商品名称=("竞对商品名称", join_unique),
            匹配上的竞对规格=("竞对规格", join_unique),
            匹配上的竞对多规格价格类型=("竞对多规格价格类型", join_unique),
            匹配上的竞对锚定品skuid=("竞对锚定品skuid", join_unique),
            匹配上的竞对锚定品商品名称=("竞对锚定品商品名称", join_unique),
            匹配上的竞对锚定品规格=("竞对锚定品规格", join_unique),
            匹配上的竞对锚定品活动价=("竞对锚定品活动价", join_unique),
            匹配上的竞对展示价=("竞对展示价", join_unique),
        )
        .reset_index()
    )
    my_direct_competitor_rows = []
    for my_code, group in final_df.groupby("回填我方商品编码", dropna=False):
        if normalize_product_code(my_code) == "":
            continue
        best_row = choose_best_competitor_row(group)
        my_direct_competitor_rows.append(
            {
                "回填我方商品编码": normalize_product_code(my_code),
                "回填竞对售价": safe_float(best_row.get("竞对售价")),
                "回填竞对活动价": safe_float(best_row.get("竞对活动价")),
                "回填竞对销量": safe_float(best_row.get("竞对销量")),
                "回填竞对skuid": clean_text(best_row.get("竞对skuid")),
            }
        )
    my_direct_competitor_map = pd.DataFrame(
        my_direct_competitor_rows,
        columns=["回填我方商品编码", "回填竞对售价", "回填竞对活动价", "回填竞对销量", "回填竞对skuid"],
    )
    current_store_multi_spec_df = final_df[final_df["是否多规格"] == "多规格商品"].copy()
    my_spuid_itemid_map = (
        current_store_multi_spec_df.groupby("我方SPUID", dropna=False)
        .agg(
            匹配上的竞对多规格商品id=("竞对商品id", join_unique),
            匹配上的竞对多规格价格类型_组级=("竞对多规格价格类型", join_unique),
            匹配上的竞对锚定品skuid_组级=("竞对锚定品skuid", join_unique),
            匹配上的竞对锚定品商品名称_组级=("竞对锚定品商品名称", join_unique),
            匹配上的竞对锚定品规格_组级=("竞对锚定品规格", join_unique),
            匹配上的竞对锚定品活动价_组级=("竞对锚定品活动价", join_unique),
            匹配上的竞对展示价_组级=("竞对展示价", join_unique),
        )
        .reset_index()
    )

    my_base_df = input3_anchor_df.merge(
        my_competitor_item_map,
        left_on="商品编码",
        right_on="回填我方商品编码",
        how="left",
    ).merge(
        my_direct_competitor_map,
        left_on="商品编码",
        right_on="回填我方商品编码",
        how="left",
    ).merge(
        my_spuid_itemid_map,
        left_on="SPUID",
        right_on="我方SPUID",
        how="left",
    )
    my_base_df.drop(
        columns=[col for col in ["回填我方商品编码_x", "回填我方商品编码_y", "回填我方商品编码", "我方SPUID_y"] if col in my_base_df.columns],
        inplace=True,
    )
    if "我方SPUID_x" in my_base_df.columns:
        my_base_df.rename(columns={"我方SPUID_x": "我方SPUID"}, inplace=True)
    for col, fill_col in [("竞对售价", "回填竞对售价"), ("竞对活动价", "回填竞对活动价"), ("竞对销量", "回填竞对销量")]:
        my_base_df[col] = my_base_df[fill_col]
    my_base_df["匹配上的竞对商品编码"] = my_base_df["匹配上的竞对商品编码"].map(clean_text)
    my_base_df["匹配上的竞对商品名称"] = my_base_df["匹配上的竞对商品名称"].map(clean_text)
    my_base_df["匹配上的竞对规格"] = my_base_df["匹配上的竞对规格"].map(clean_text)
    my_base_df["匹配上的竞对多规格价格类型"] = my_base_df["匹配上的竞对多规格价格类型"].map(clean_text)
    my_base_df["匹配上的竞对锚定品skuid"] = my_base_df["匹配上的竞对锚定品skuid"].map(clean_text)
    my_base_df["匹配上的竞对锚定品商品名称"] = my_base_df["匹配上的竞对锚定品商品名称"].map(clean_text)
    my_base_df["匹配上的竞对锚定品规格"] = my_base_df["匹配上的竞对锚定品规格"].map(clean_text)
    my_base_df["匹配上的竞对锚定品活动价"] = my_base_df["匹配上的竞对锚定品活动价"].map(clean_text)
    my_base_df["匹配上的竞对展示价"] = my_base_df["匹配上的竞对展示价"].map(clean_text)
    my_base_df["匹配上的竞对多规格商品id"] = my_base_df["匹配上的竞对多规格商品id"].map(clean_text)
    my_base_df["匹配上的竞对多规格价格类型_组级"] = my_base_df["匹配上的竞对多规格价格类型_组级"].map(clean_text)
    my_base_df["匹配上的竞对锚定品skuid_组级"] = my_base_df["匹配上的竞对锚定品skuid_组级"].map(clean_text)
    my_base_df["匹配上的竞对锚定品商品名称_组级"] = my_base_df["匹配上的竞对锚定品商品名称_组级"].map(clean_text)
    my_base_df["匹配上的竞对锚定品规格_组级"] = my_base_df["匹配上的竞对锚定品规格_组级"].map(clean_text)
    my_base_df["匹配上的竞对锚定品活动价_组级"] = my_base_df["匹配上的竞对锚定品活动价_组级"].map(clean_text)
    my_base_df["匹配上的竞对展示价_组级"] = my_base_df["匹配上的竞对展示价_组级"].map(clean_text)
    if "回填竞对skuid" in my_base_df.columns:
        my_base_df["回填竞对skuid"] = my_base_df["回填竞对skuid"].map(clean_text)

    full_output_df = merged_df[
        [
            "商品图片ID",
            "一级分类",
            "二级分类",
            "竞对商品名称",
            "竞对规格",
            "竞对skuid",
            "竞对商品id",
            "upc码",
            "现价",
            "原价",
            "商品预估价",
            "活动价",
            "到手价",
            "商品折扣",
            "优惠券",
            "商品月售",
            "库存",
            "包装费",
            "起订",
            "三级类目名称",
            "三级类目id",
            "属性",
            "商品类别",
            "重量",
            "商品详情内容",
            "描述",
            "图片链接",
            "是否多规格",
            "竞对多规格价格类型",
            "竞对是否锚定品",
            "竞对锚定品skuid",
            "竞对锚定品商品名称",
            "竞对锚定品规格",
            "竞对锚定品活动价",
            "竞对展示价",
            "竞对锚定品判断原因",
            "我方售价",
            "竞对售价",
            "竞对售价/我方售价",
            "是否疑似非同品",
            "疑似非同品原因",
            "匹配方式",
            "来源样本sheet",
            "来源样本行号",
            "回填我方商品编码",
            "我方SPUID",
            "我方商品类型",
            "是否命中输入项3商品池",
            "输入项3商品名称",
            "输入项3规格",
            "输入项3一级类目",
            "输入项3二级类目",
            "输入项3三级类目",
            "输入项3商品大类",
            "输入项3门店名称",
        ]
    ].copy()

    summary_rows = [
        ["输入项1生效样本sheet数", len(resolved_sample_sheets)],
        ["输入项1生效样本sheet列表", "；".join(actual_name for _, actual_name in resolved_sample_sheets)],
        ["输入项2商品详情原始总行数", raw_input2_row_count],
        ["输入项2按竞对skuid去重后行数", deduped_input2_row_count],
        ["输入项2按竞对skuid去重剔除行数", input2_removed_row_count],
        ["输入项2商品详情总行数", int(len(merged_df))],
        ["竞对匹配底表-完整口径输出行数", int(len(full_output_df))],
        ["UPC匹配命中行数", int((merged_df["匹配方式"] == "UPC匹配").sum())],
        ["名称+规格匹配命中行数", int((merged_df["匹配方式"] == "名称+规格匹配").sum())],
        ["成功回填我方商品编码行数", int((merged_df["回填我方商品编码"] != "").sum())],
        ["命中输入项3商品池行数", int((merged_df["是否命中输入项3商品池"] == "是").sum())],
        ["未命中输入项3商品池行数", int((merged_df["是否命中输入项3商品池"] == "否").sum())],
        ["我方门店同商圈匹配数据行数", int(len(final_df))],
        ["我方基准值数据行数", int(len(my_base_df))],
        ["竞对多规格商品行数", int((full_output_df["是否多规格"] == "多规格商品").sum())],
        ["竞对同售价多规格商品行数", int((full_output_df["竞对多规格价格类型"] == "同售价多规格").sum())],
        ["竞对异售价多规格商品行数", int((full_output_df["竞对多规格价格类型"] == "异售价多规格").sum())],
        ["我方同售价多规格商品行数", int((my_base_df["多规格商品类型"] == "同售价多规格").sum())],
        ["我方异售价多规格商品行数", int((my_base_df["多规格商品类型"] == "异售价多规格").sum())],
        ["最终输出行数", int(len(final_df))],
        ["说明", f"输入项2优先识别sheet“{INPUT2_SHEET_CANDIDATES[0]}”，若不存在则回退识别“{INPUT2_SHEET_CANDIDATES[1]}”。当前实际使用sheet：{input2_sheet_name}。输入项2先按竞对skuid去重，保留首次出现记录，再进入后续全部匹配与测算流程。输入项1只用于把我方商品编码关联回输入项2当前门店商品，不参与当前门店竞对单/多规格结构判断。输入项1中的历史样本sheet按固定顺序尝试匹配，当前顺序为：先匹配表-北京乐购达百子湾，再匹配表-北京乐购达马家堡，最后如存在再匹配天津样本sheet；若第三个天津样本sheet不存在，则自动跳过，不报错。竞对是否多规格、竞对多规格价格类型、竞对锚定品等字段，全部只基于输入项2当前门店去重后的原始数据按竞对商品id重新计算。模块1中的“匹配上的竞对多规格商品id”仅回填当前门店被识别为多规格商品的竞对商品id，不再混入当前门店单规格竞对商品id。当前版本中，我方与竞对多规格商品都统一打“同售价多规格 / 异售价多规格”标签；我方同售价多规格按城市店均销量最低识别锚定品，竞对多规格按最低活动价识别锚定品，异售价双方均以最低价格商品作为锚定品。"],
    ]

    payload = {
        "summary_headers": ["项目", "结果"],
        "summary_rows": summary_rows,
        "full_headers": full_output_df.columns.tolist(),
        "full_rows": full_output_df.where(pd.notna(full_output_df), None).values.tolist(),
        "final_headers": final_df.columns.tolist(),
        "final_rows": final_df.where(pd.notna(final_df), None).values.tolist(),
        "unmatched_headers": unmatched_df.columns.tolist(),
        "unmatched_rows": unmatched_df.where(pd.notna(unmatched_df), None).values.tolist(),
        "my_base_headers": my_base_df.columns.tolist(),
        "my_base_rows": my_base_df.where(pd.notna(my_base_df), None).values.tolist(),
    }
    return sanitize(payload)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="模块1：竞对数据匹配")
    parser.add_argument("input1", nargs="?", default=str(DEFAULT_INPUT1_FILE))
    parser.add_argument("input2", nargs="?", default=str(DEFAULT_INPUT2_FILE))
    parser.add_argument("input3", nargs="?", default=str(DEFAULT_INPUT3_FILE))
    parser.add_argument("work_dir", nargs="?", default=str(DEFAULT_WORK_DIR))
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    input1_file = Path(args.input1)
    input2_file = Path(args.input2)
    input3_file = Path(args.input3)
    work_dir = Path(args.work_dir)
    output_json = work_dir / "module1_competitor_match.json"

    work_dir.mkdir(parents=True, exist_ok=True)
    payload = build_outputs(input1_file, input2_file, input3_file)
    output_json.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False),
        encoding="utf-8",
    )
    print(json.dumps({"output_json": str(output_json)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
