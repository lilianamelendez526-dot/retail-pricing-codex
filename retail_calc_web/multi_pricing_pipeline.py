from __future__ import annotations

import hashlib
import importlib
import json
import math
import re
import shutil
import sys
import time
import zipfile
from collections import defaultdict
from copy import copy
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Font, PatternFill

from retail_calc_web.runtime_assets import resolve_runtime_paths


ROOT = Path(__file__).resolve().parents[1]
RUNTIME_PATHS = resolve_runtime_paths(project_root=ROOT)
DEFAULT_BEIJING_ACTIVITY_PATH = (
    RUNTIME_PATHS.internal_inputs_dir / "北京活动价.xlsx"
)
DEFAULT_SINGLE_PRIMARY_LABELS_PATH = (
    RUNTIME_PATHS.internal_inputs_dir / "单竞对城市一级标签.json"
)
ACTIVITY_DIR = ROOT / "work" / "activity_price_full_20260730"
SCRIPTS_DIR = ROOT / "scripts"
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))
if str(ACTIVITY_DIR) not in sys.path:
    sys.path.insert(0, str(ACTIVITY_DIR))

from retail_calc_web.prompt_registry import (
    PROMPT_FILES,
    prompt_manifest,
    verify_rule_contract,
)
from retail_calc_web.multi_delivery_compat import (
    SHEET_ALIASES,
    apply_reference_delivery_structure,
    remove_fixed_spu_process_columns,
)
from retail_calc_web.manual_activity_prices import (
    NUMBERED_LOGIC_FIELDS,
    apply_manual_activity_prices,
    build_simplified_activity_frame,
    build_simplified_activity_workbook,
    format_numbered_logic,
    validate_simplified_activity_workbook,
)
from retail_calc_web.activity_upload_template import (
    append_activity_upload_sheet,
    retain_activity_upload_sheets_only,
)
from retail_calc_web.beijing_activity_prices import (
    attach_beijing_activity_prices,
)
from retail_calc_web.competitor_price_fields import (
    competitor_activity_series,
    competitor_sale_series,
)
from retail_calc_web.pricing_modes import (
    DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
    fmcg_net_margin_floor_enabled,
    fmcg_net_margin_floor_label,
    normalize_fmcg_net_margin_floor_mode,
)
from scripts.spu_group_brand_runtime import (
    assign_capacity_tiers_for_durable,
    assign_relative_competition_states_for_durable,
)


legacy = importlib.import_module("calc_full_activity_prices")
pricing = importlib.import_module("calc_seven_type_activity_prices")


CALCULATED_ALIAS_TARGETS = {
    sheet_name: {
        alias: tuple(
            canonical
            for canonical, aliases in sheet_aliases.items()
            if alias in aliases
        )
        for alias in {
            alias
            for aliases in sheet_aliases.values()
            for alias in aliases
        }
    }
    for sheet_name, sheet_aliases in SHEET_ALIASES.items()
}


def clean(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "null"} else text


def norm(value: object) -> str:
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


def normalize_store_name(value: object) -> str:
    text = clean(value)
    return {"满家喜": "满佳喜"}.get(text, text)


def normalize_big_category(value: object) -> str:
    text = clean(value)
    return {"快消品": "快消", "耐用品": "耐用"}.get(text, text)


def load_single_primary_labels(
    path: Path = DEFAULT_SINGLE_PRIMARY_LABELS_PATH,
) -> tuple[dict[str, str], dict[str, object]]:
    """Load the built-in SKU city labels used by the single-competitor engine."""
    resolved = path.resolve()
    if not resolved.exists():
        raise FileNotFoundError(f"单竞对城市一级标签不存在：{resolved}")
    payload = json.loads(resolved.read_text(encoding="utf-8"))
    raw_labels = payload.get("labels")
    if not isinstance(raw_labels, dict):
        raise ValueError("单竞对城市一级标签文件缺少 labels 映射")
    labels = {
        norm(sku): clean(label)
        for sku, label in raw_labels.items()
        if norm(sku)
    }
    invalid = sorted(set(labels.values()) - {"城市引流", "城市常规"})
    if invalid:
        raise ValueError(f"单竞对城市一级标签存在非法值：{invalid}")
    metadata = {
        "path": str(resolved),
        "version": clean(payload.get("version")),
        "source_name": clean(payload.get("source_name")),
        "source_sha256": clean(payload.get("source_sha256")),
        "label_count": len(labels),
    }
    return labels, metadata


def attach_single_primary_labels(
    frame: pd.DataFrame,
    path: Path = DEFAULT_SINGLE_PRIMARY_LABELS_PATH,
) -> tuple[pd.DataFrame, dict[str, object]]:
    """Attach authoritative single-competitor city labels by own SKU code."""
    if "商品编码" not in frame.columns:
        raise ValueError("我方商品池缺少商品编码，无法连接单竞对城市一级标签")
    labels, metadata = load_single_primary_labels(path)
    result = frame.copy()
    mapped = result["商品编码"].map(lambda value: labels.get(norm(value), ""))
    result["城市一级标签"] = mapped
    result["城市一级标签匹配状态"] = mapped.map(
        lambda value: "已匹配" if value else "未匹配，按空值进入门店长尾判定"
    )
    result["城市一级标签来源"] = mapped.map(
        lambda value: "内置单竞对城市一级标签" if value else "内置单竞对标签未命中"
    )
    summary = {
        **metadata,
        "input_row_count": int(len(result)),
        "matched_row_count": int(mapped.ne("").sum()),
        "unmatched_row_count": int(mapped.eq("").sum()),
        "matched_sku_count": int(
            result.loc[mapped.ne(""), "商品编码"].map(norm).nunique()
        ),
        "unmatched_sku_count": int(
            result.loc[mapped.eq(""), "商品编码"].map(norm).nunique()
        ),
    }
    return result, summary


STRICT_ACTIVITY_MATCH_METHODS = {
    "UPC严格匹配",
    "映射关系严格匹配",
    "乐购达映射关系匹配",
}


def is_strict_activity_match_method(value: object) -> bool:
    """Only UPC and verified unique-code mappings may reach activity pricing."""
    method = clean(value)
    return method in STRICT_ACTIVITY_MATCH_METHODS or (
        "严格" in method and ("UPC" in method or "唯一" in method or "映射关系" in method)
    )


def split_identifiers(value: object) -> list[str]:
    text = clean(value)
    if not text:
        return []
    return [
        identifier
        for token in re.split(r"[;,，；|\s]+", text)
        if (identifier := norm(token))
    ]


def align_own_pool_group_ids(
    own_pool: pd.DataFrame,
    own_group: pd.DataFrame,
) -> pd.DataFrame:
    """Use the delivered own-group membership as the authoritative SKU-to-group key."""
    result = own_pool.copy()
    sku_to_group: dict[str, str] = {}
    for row in own_group.to_dict("records"):
        group = norm(row.get("商品组编码"))
        if not group:
            continue
        members = split_identifiers(row.get("商品编码清单"))
        if not members and norm(row.get("商品编码")):
            members = [group]
        for sku in members:
            sku_to_group.setdefault(sku, group)

    if "商品编码" not in result.columns:
        return result
    resolved = result["商品编码"].map(lambda value: sku_to_group.get(norm(value), ""))
    current = result["所属商品组编码"].map(norm)
    result["所属商品组编码"] = resolved.where(resolved.ne(""), current)
    return result


def number(value: object) -> float | None:
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def numeric_series(frame: pd.DataFrame, candidates: tuple[str, ...]) -> pd.Series:
    for column in candidates:
        if column in frame.columns:
            return pd.to_numeric(frame[column], errors="coerce")
    return pd.Series(np.nan, index=frame.index, dtype=float)


def text_series(frame: pd.DataFrame, candidates: tuple[str, ...]) -> pd.Series:
    for column in candidates:
        if column in frame.columns:
            return frame[column].map(clean)
    return pd.Series("", index=frame.index, dtype=object)


def ensure_column(
    frame: pd.DataFrame,
    target: str,
    candidates: tuple[str, ...],
    *,
    numeric: bool = False,
) -> None:
    if target in frame.columns:
        return
    frame[target] = (
        numeric_series(frame, candidates)
        if numeric
        else text_series(frame, candidates)
    )


def prompt_version() -> str:
    text = PROMPT_FILES["多竞对活动价"].read_text(encoding="utf-8")
    match = re.search(r"(?:规则版本|版本)：`?([^`\n]+)`?", text)
    return match.group(1).strip() if match else "完整多竞对活动价Prompt"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def marketing_mask(frame: pd.DataFrame) -> pd.Series:
    source = text_series(
        frame,
        ("我方售价来源", "是否营销 多规格", "是否营销多规格", "营销多规格标签"),
    )
    return source.str.contains("营销多规格") | source.eq("是")


def target_mask(frame: pd.DataFrame, target_brand: str) -> pd.Series:
    marketing = marketing_mask(frame)
    candidates = (
        ("小仓中台出现次数", "小仓中台商品出现次数")
        if target_brand == "小仓生活"
        else ("乐心宜中台出现次数", "乐心宜中台商品出现次数")
    )
    count = numeric_series(frame, candidates).fillna(0)
    return (~marketing) | count.ge(1)


def online_mask(frame: pd.DataFrame) -> pd.Series:
    status = text_series(
        frame,
        ("商品上下线标签", "本店上下线状态", "商品上下线", "是否本店上线"),
    )
    return ~(
        status.str.contains("下线")
        | status.isin({"否", "0", "本店未命中"})
    )


def normalize_own_pool(
    frame: pd.DataFrame,
    target_brand: str,
    city: str,
) -> pd.DataFrame:
    frame = frame.copy()
    frame.columns = [clean(column) for column in frame.columns]
    ensure_column(frame, "所属商品组编码", ("spuid", "商品组编码", "商品编码"))
    ensure_column(frame, "建议新spu", ("建议spu", "spu", "人工spu"))
    ensure_column(frame, "我方活动价", ("原活动价", "最终活动价", "我方售价"), numeric=True)
    ensure_column(
        frame,
        "商品上下线标签",
        ("本店上下线状态", "商品上下线", "是否本店上线"),
    )
    ensure_column(frame, "交易额", ("我方交易额", "去重计入交易额"), numeric=True)
    if "城市" not in frame.columns:
        frame["城市"] = city
    else:
        frame["城市"] = frame["城市"].map(clean).replace("", city)
    frame["_网页目标品牌"] = target_mask(frame, target_brand)
    frame["_网页是否上线"] = online_mask(frame)
    return frame


def normalize_own_group(frame: pd.DataFrame) -> pd.DataFrame:
    frame = frame.copy()
    frame.columns = [clean(column) for column in frame.columns]
    ensure_column(frame, "商品组编码", ("spuid", "所属商品组编码", "商品编码"))
    ensure_column(frame, "建议新spu", ("建议spu", "spu", "人工spu"))
    ensure_column(
        frame,
        "最终商品组角色",
        ("我方SPU商品组标签", "商品角色", "本店商品组角色"),
    )
    return frame


def restore_source_reporting_fields(
    result_df: pd.DataFrame,
    source_own_pool: pd.DataFrame,
) -> pd.DataFrame:
    """Restore source fields that the pricing engine does not carry forward."""
    result = result_df.copy()
    source = source_own_pool.copy()
    if "_row" not in source.columns or "原表行号" not in result.columns:
        return result

    text_fields: dict[str, tuple[str, ...]] = {
        "UPC": ("UPC", "upc", "upc码", "条码"),
        "spuid": ("spuid", "所属商品组编码", "商品组编码"),
        "多规格商品类型": ("多规格商品类型", "是否多规格"),
        "是否多规格锚定品": ("是否多规格锚定品", "多规格锚定品标签"),
        "所属商品组角色": ("所属商品组角色", "最终商品组角色"),
        "小仓海博id": ("小仓海博id",),
        "乐心宜海博id": ("乐心宜海博id",),
        "门店名称": ("门店名称",),
        "最终商品组角色": ("最终商品组角色", "所属商品组角色"),
    }
    for target, aliases in text_fields.items():
        source_values = text_series(source, aliases)
        values_by_row = dict(zip(source["_row"], source_values))
        restored = result["原表行号"].map(values_by_row).map(clean)
        if target not in result.columns:
            result[target] = restored
            continue
        current = result[target].map(clean)
        result[target] = current.where(current.ne(""), restored)

    source_rate = numeric_series(
        source,
        ("补贴率", "原活动补贴率", "活动价原补贴率"),
    )
    rate_by_row = dict(zip(source["_row"], source_rate))
    restored_rate = pd.to_numeric(
        result["原表行号"].map(rate_by_row),
        errors="coerce",
    )
    if "补贴率" not in result.columns:
        result["补贴率"] = restored_rate
    else:
        current_rate = pd.to_numeric(result["补贴率"], errors="coerce")
        result["补贴率"] = current_rate.where(current_rate.notna(), restored_rate)

    source_actual_subsidy = numeric_series(
        source,
        ("去重计入我方补贴额", "商品商家补贴", "我方补贴额"),
    ).fillna(0)
    actual_by_row = dict(zip(source["_row"], source_actual_subsidy))
    restored = pd.to_numeric(
        result["原表行号"].map(actual_by_row),
        errors="coerce",
    ).fillna(0)
    # All three aliases deliberately carry the same deduplicated source amount.
    # This prevents later compatibility aliases from replacing it with new-price subsidy.
    result["商品商家补贴"] = restored
    result["我方补贴额"] = restored
    result["去重计入我方补贴额"] = restored
    return result


def normalize_competitor_pool(frame: pd.DataFrame) -> pd.DataFrame:
    frame = frame.copy()
    frame.columns = [clean(column) for column in frame.columns]
    ensure_column(frame, "商品组编码", ("商品ID", "spuid", "sku_id"))
    ensure_column(frame, "确认后spu标签", ("最终SPU标签", "spu标签", "原spu标签"))
    # Raw competitor workbooks use J=原价 as sale price and L=活动价.
    # Never substitute I=现价, K=商品预估价 or M=到手价.
    frame["售价"] = competitor_sale_series(frame)
    frame["活动价_数值"] = competitor_activity_series(frame)
    ensure_column(frame, "分摊销量", ("商品月售", "销量", "月售"), numeric=True)
    ensure_column(frame, "UPC", ("upc码", "upc", "条码"))
    ensure_column(frame, "大类", ("大类",))
    ensure_column(frame, "一级分类", ("一级分类", "一级类目"))
    ensure_column(frame, "二级分类", ("二级分类", "二级类目"))
    ensure_column(frame, "三级类目", ("三级类目名称", "三级分类"))
    sale = pd.to_numeric(frame["售价"], errors="coerce")
    activity = pd.to_numeric(frame["活动价_数值"], errors="coerce").fillna(sale)
    frame["活动价_数值"] = activity
    frame["竞对售价来源字段"] = "J列原价"
    frame["竞对活动价来源字段"] = "L列活动价"
    frame["补贴率"] = np.where(
        sale.gt(0),
        (1 - activity / sale).clip(lower=0, upper=1),
        np.nan,
    )
    frame["sku_id"] = text_series(frame, ("sku_id", "sku_norm"))
    frame["商品组编码"] = frame["商品组编码"].map(norm)
    frame["_原始销量"] = (
        pd.to_numeric(frame["分摊销量"], errors="coerce")
        .fillna(0)
        .astype("float64")
    )
    sku_count = (
        frame.groupby("商品组编码", dropna=False)["sku_id"]
        .transform(lambda values: max(values.replace("", np.nan).nunique(), 1))
        .astype("float64")
    )
    group_sales = (
        frame.groupby("商品组编码", dropna=False)["_原始销量"]
        .transform("max")
        .astype("float64")
    )
    frame["分摊销量"] = pd.Series(
        np.where(sku_count.gt(1), group_sales / sku_count, frame["_原始销量"]),
        index=frame.index,
        dtype="float64",
    )
    frame["交易额"] = sale.fillna(0) * frame["分摊销量"]
    frame["补贴额"] = (
        (sale.fillna(0) - activity.fillna(sale).fillna(0)).clip(lower=0)
        * frame["分摊销量"]
    )
    frame.drop(columns=["_原始销量"], inplace=True)
    return frame


def normalize_competitor_group(
    frame: pd.DataFrame,
    store: str,
    role_lookup: dict[tuple[str, str], dict[str, object]],
) -> pd.DataFrame:
    frame = frame.copy()
    frame.columns = [clean(column) for column in frame.columns]
    ensure_column(frame, "商品组编码", ("商品ID", "spuid", "sku_id"))
    ensure_column(frame, "确认后spu标签", ("最终SPU标签", "spu标签", "原spu标签"))
    ensure_column(frame, "展示商品sku_id", ("锚定sku_id", "sku_id"))
    ensure_column(frame, "展示商品名称", ("商品组名称", "商品名称"))
    ensure_column(frame, "展示商品规格", ("商品组规格", "规格"))
    ensure_column(frame, "大类", ("大类",))
    ensure_column(frame, "一级分类", ("一级分类", "一级类目"))
    ensure_column(frame, "二级分类", ("二级分类", "二级类目"))
    ensure_column(frame, "三级分类", ("三级分类", "三级类目名称", "三级类目"))
    ensure_column(frame, "销量", ("商品组月售", "商品月售"), numeric=True)
    ensure_column(frame, "交易额", ("商品组交易额",), numeric=True)
    if "本店商品组角色" not in frame.columns:
        frame["本店商品组角色"] = frame["商品组编码"].map(
            lambda value: clean(
                role_lookup.get((store, norm(value)), {}).get("本店商品组角色")
                or role_lookup.get((store, norm(value)), {}).get("商品角色")
            )
        )
    return frame


def enrich_competitor_pool_categories(
    pool: pd.DataFrame,
    group: pd.DataFrame,
) -> pd.DataFrame:
    """Fill pool category fields from the corresponding competitor group."""
    result = pool.copy()
    category_columns = ("大类", "一级分类", "二级分类", "三级分类")
    group_categories = group[["商品组编码", *category_columns]].copy()
    group_categories["商品组编码"] = group_categories["商品组编码"].map(norm)
    group_categories = group_categories.drop_duplicates("商品组编码", keep="first")
    result["商品组编码"] = result["商品组编码"].map(norm)
    result = result.merge(
        group_categories,
        how="left",
        on="商品组编码",
        suffixes=("", "_商品组"),
    )
    if "三级分类" not in result.columns:
        result["三级分类"] = text_series(result, ("三级类目", "三级类目名称"))
    for column in category_columns:
        group_column = f"{column}_商品组"
        current = text_series(result, (column,))
        fallback = text_series(result, (group_column,))
        result[column] = current.where(current.ne(""), fallback)
        if group_column in result.columns:
            result.drop(columns=[group_column], inplace=True)
    return result


def classify_net_margin(value: float | None) -> str:
    if value is None:
        return "低净利率"
    if value > 0.08:
        return "高净利率"
    if value >= 0.03:
        return "中净利率"
    if value >= 0:
        return "低净利率"
    if value >= -0.05:
        return "负净利率"
    return "极负净利率"


def build_spu_meta(
    own_pool: pd.DataFrame,
    competitor_groups: dict[str, pd.DataFrame],
    city: str,
) -> pd.DataFrame:
    own = own_pool.copy()
    own["_spu"] = text_series(own, ("建议新spu", "建议spu", "spu", "人工spu"))
    own["_big_category"] = text_series(own, ("大类",)).map(
        normalize_big_category
    )
    own["_sale"] = numeric_series(own, ("我方售价",))
    own["_activity"] = numeric_series(own, ("我方活动价", "原活动价", "我方售价"))
    own["_cost"] = numeric_series(own, ("我方进价",))
    own["_sales"] = numeric_series(own, ("去重计入销量", "我方销量")).fillna(0)
    own["_trade"] = numeric_series(own, ("去重计入交易额", "我方交易额", "交易额")).fillna(0)
    own["_target"] = own["_网页目标品牌"].fillna(False)
    own["_online"] = own["_网页是否上线"].fillna(False)
    own = own[own["_target"] & own["_online"] & own["_spu"].ne("")].copy()
    cap = 12.6 if city == "北京" else 11.4
    own["_fee_amount"] = np.minimum(0.30 * own["_sale"], cap)
    own["_fee_rate"] = np.where(own["_sale"].gt(0), own["_fee_amount"] / own["_sale"], np.nan)
    own["_subsidy_rate"] = np.where(
        own["_sale"].gt(0),
        (1 - own["_activity"].fillna(own["_sale"]) / own["_sale"]).clip(0, 1),
        np.nan,
    )
    own["_gross_margin"] = np.where(
        own["_sale"].gt(0) & own["_cost"].notna(),
        (own["_sale"] - own["_cost"]) / own["_sale"],
        np.nan,
    )
    own["_net_margin"] = own["_gross_margin"] - own["_fee_rate"] - own["_subsidy_rate"]
    own["_weight"] = own["_sale"] * own["_sales"]

    own_trade = own.groupby("_spu")["_trade"].sum().to_dict()
    own_sales = own.groupby("_spu")["_sales"].sum().to_dict()
    competitor_trade: dict[str, dict[str, float]] = defaultdict(dict)
    competitor_sales: dict[str, dict[str, float]] = defaultdict(dict)
    for store, frame in competitor_groups.items():
        group = frame.copy()
        group["_spu"] = text_series(group, ("确认后spu标签", "最终SPU标签"))
        group["_trade"] = numeric_series(group, ("交易额", "商品组交易额")).fillna(0)
        group["_sales"] = numeric_series(
            group,
            ("销量", "商品组月售", "商品月售"),
        ).fillna(0)
        competitor_trade[store] = group.groupby("_spu")["_trade"].sum().to_dict()
        competitor_sales[store] = group.groupby("_spu")["_sales"].sum().to_dict()

    # 容量排名只覆盖我方本店上线SPU；竞对仅贡献这些SPU的市场指标。
    spus = set(own_trade) | set(own_sales)
    durable_spus = set(
        own.loc[own["_big_category"].eq("耐用"), "_spu"].map(norm)
    )
    fmcg_spus = set(
        own.loc[own["_big_category"].eq("快消"), "_spu"].map(norm)
    )

    rows: list[dict[str, object]] = []
    for spu in sorted(spus):
        own_trade_value = float(own_trade.get(spu, 0.0))
        own_sales_value = float(own_sales.get(spu, 0.0))
        present_competitor_stores = sorted(
            {
                store
                for store, values in competitor_trade.items()
                if spu in values
            }
            | {
                store
                for store, values in competitor_sales.items()
                if spu in values
            }
        )
        store_trade_values = {
            store: float(competitor_trade.get(store, {}).get(spu, 0.0))
            for store in present_competitor_stores
        }
        store_sales_values = {
            store: float(competitor_sales.get(store, {}).get(spu, 0.0))
            for store in present_competitor_stores
        }
        competitor_first_trade = max(store_trade_values.values(), default=0.0)
        competitor_first_brand = (
            sorted(
                store_sales_values,
                key=lambda store: (
                    -store_sales_values[store],
                    -store_trade_values.get(store, 0.0),
                    store,
                ),
            )[0]
            if store_sales_values
            else ""
        )
        market_first_trade = max(
            [own_trade_value, *store_trade_values.values()],
            default=0.0,
        )
        competitor_first_sales = max(store_sales_values.values(), default=0.0)
        market_first_sales = max(
            [own_sales_value, *store_sales_values.values()],
            default=0.0,
        )
        market_top3_sales = sum(
            sorted(
                [own_sales_value, *store_sales_values.values()],
                reverse=True,
            )[:3]
        )
        market_top3_trade = sum(
            sorted(
                [own_trade_value, *store_trade_values.values()],
                reverse=True,
            )[:3]
        )
        market_all_sales = own_sales_value + sum(store_sales_values.values())
        market_all_trade = own_trade_value + sum(store_trade_values.values())
        sales_brand_values = {"我方": own_sales_value, **store_sales_values}
        market_first_sales_brand = max(
            ["我方", *store_sales_values.keys()],
            key=lambda brand: sales_brand_values.get(brand, 0.0),
        )
        difference = competitor_first_sales - own_sales_value
        if abs(difference) < 20:
            competition = "焦灼"
        elif difference >= 20:
            multiple = competitor_first_sales / max(own_sales_value, 1.0)
            competition = "竞对强领先" if multiple >= 2 else "竞对弱领先"
        else:
            multiple = own_sales_value / max(competitor_first_sales, 1.0)
            competition = "我方强领先" if multiple >= 2 else "我方弱领先"

        part = own[own["_spu"] == spu]
        valid = part[
            part["_weight"].gt(0)
            & part["_net_margin"].notna()
            & part["_fee_rate"].notna()
        ]
        denominator = valid["_weight"].sum()
        net_margin = (
            float((valid["_net_margin"] * valid["_weight"]).sum() / denominator)
            if denominator > 0
            else None
        )
        fee_rate = (
            float((valid["_fee_rate"] * valid["_weight"]).sum() / denominator)
            if denominator > 0
            else 0.30
        )
        row = {
            "SPU": spu,
            "SPU竞争态势标签": competition,
            "净利率标签": classify_net_margin(net_margin),
            "SPU净利率": net_margin,
            "综合费率": fee_rate,
            "综合费率来源": (
                f"{city or '非北京'}SKU按售价×销量加权"
                if denominator > 0
                else "无有效我方销量数据，默认30%"
            ),
            "我方销量": own_sales_value,
            "除我方外市场第一销量": competitor_first_sales,
            "除我方外市场第一品牌": competitor_first_brand,
            "SPUTop1竞对品牌": competitor_first_brand,
            "SPUTop1竞对销量": competitor_first_sales,
            "SPUTop1竞对交易额": store_trade_values.get(
                competitor_first_brand,
                0.0,
            ),
            "市场第一销量": market_first_sales,
            "市场前三销量之和": market_top3_sales,
            "SPU市场前三销量之和": market_top3_sales,
            "市场全样本销量之和": market_all_sales,
            "SPU市场全样本销量之和": market_all_sales,
            "市场第一销量品牌": market_first_sales_brand,
            "除我方外市场第一销量-我方销量": difference,
            "我方交易额": own_trade_value,
            "除我方外市场第一交易额": competitor_first_trade,
            "市场第一交易额": market_first_trade,
            "SPU市场第一交易额": market_first_trade,
            "市场前三交易额之和": market_top3_trade,
            "SPU市场前三交易额之和": market_top3_trade,
            "市场全样本交易额之和": market_all_trade,
            "SPU市场全样本交易额之和": market_all_trade,
            "除我方外市场第一交易额-我方交易额": (
                competitor_first_trade - own_trade_value
            ),
        }
        for store, value in store_trade_values.items():
            row[f"{store}交易额"] = value
        for store, value in store_sales_values.items():
            row[f"{store}销量"] = value
        rows.append(row)
    capacity_assignments = assign_capacity_tiers_for_durable(
        {str(row["SPU"]): row for row in rows},
        durable_spus,
        fmcg_spus,
    )
    for row in rows:
        assignment = capacity_assignments[str(row["SPU"])]
        row.update(assignment)
        row["SPU容量"] = assignment["SPU容量标签"]
    result = pd.DataFrame(rows)

    # 耐用SPU按竞我领先方向分别排名，各方向Top10%名额向上取整。
    competition_assignments = assign_relative_competition_states_for_durable(
        {
            norm(row["SPU"]): row
            for row in result.to_dict("records")
            if norm(row.get("SPU"))
        },
        durable_spus,
    )
    for index, row in result.iterrows():
        assignment = competition_assignments.get(norm(row.get("SPU")))
        if not assignment:
            continue
        for field, value in assignment.items():
            result.at[index, field] = value
    return result


def load_normalized_inputs(
    source_path: Path,
    target_brand: str,
    city: str,
) -> tuple[dict[str, pd.DataFrame], list[str], str]:
    xls = pd.ExcelFile(source_path)
    own_sheet = "我方商品" if "我方商品" in xls.sheet_names else "我方商品池"
    if own_sheet not in xls.sheet_names or "我方商品组" not in xls.sheet_names:
        raise ValueError("输入文件必须包含我方商品池（或我方商品）和我方商品组")
    if "全量四门店商品组角色" not in xls.sheet_names:
        raise ValueError("输入文件缺少全量四门店商品组角色，请先完成第3步")

    roles = pd.read_excel(xls, "全量四门店商品组角色", dtype=object)
    role_lookup = {
        (normalize_store_name(row.get("门店品牌")), norm(row.get("商品组编码"))): row
        for row in roles.to_dict("records")
    }
    sheet_stores = sorted(
        {
            sheet[: -len("-商品池")]
            for sheet in xls.sheet_names
            if sheet.endswith("-商品池")
            and f"{sheet[: -len('-商品池')]}-商品组" in xls.sheet_names
            and sheet[: -len("-商品池")] != "我方"
        }
    )
    if not sheet_stores:
        raise ValueError("输入文件没有可识别的竞对商品池/商品组")

    stores: list[str] = []
    for sheet_store in sheet_stores:
        store = normalize_store_name(sheet_store)
        if store not in stores:
            stores.append(store)

    own_pool = normalize_own_pool(
        pd.read_excel(xls, own_sheet, dtype=object),
        target_brand,
        city,
    )
    own_group = normalize_own_group(
        pd.read_excel(xls, "我方商品组", dtype=object)
    )
    own_pool = align_own_pool_group_ids(own_pool, own_group)
    level1_to_big = (
        own_pool[["一级分类", "大类"]]
        .dropna()
        .assign(
            一级分类=lambda frame: frame["一级分类"].map(clean),
            大类=lambda frame: frame["大类"].map(clean),
        )
        .query("一级分类 != '' and 大类 != ''")
        .drop_duplicates("一级分类", keep="first")
        .set_index("一级分类")["大类"]
        .to_dict()
    )
    reference_path = (
        RUNTIME_PATHS.templates_dir / "多竞对完整结果参考模板.xlsx"
    )
    if reference_path.exists():
        reference_level1 = pd.read_excel(
            reference_path,
            "一级类目",
            usecols=["大类", "一级类目"],
            dtype=object,
        ).dropna()
        for row in reference_level1.to_dict("records"):
            level1 = clean(row.get("一级类目"))
            big = normalize_big_category(row.get("大类"))
            if level1 and big:
                level1_to_big.setdefault(level1, big)
    sheets: dict[str, pd.DataFrame] = {
        "own_pool": own_pool,
        "own_group": own_group,
        "roles": roles,
        "inflow_match": legacy.unified_role_match_detail(roles, "引流"),
        "regular_match": legacy.unified_role_match_detail(roles, "常规"),
    }
    competitor_groups: dict[str, pd.DataFrame] = {}
    for sheet_store in sheet_stores:
        store = normalize_store_name(sheet_store)
        pool = normalize_competitor_pool(
            pd.read_excel(xls, f"{sheet_store}-商品池", dtype=object)
        )
        group = normalize_competitor_group(
            pd.read_excel(xls, f"{sheet_store}-商品组", dtype=object),
            store,
            role_lookup,
        )
        pool = enrich_competitor_pool_categories(pool, group)
        pool["大类"] = text_series(pool, ("大类",)).where(
            text_series(pool, ("大类",)).ne(""),
            text_series(pool, ("一级分类",)).map(level1_to_big).fillna("待映射"),
        )
        pool["大类"] = pool["大类"].map(normalize_big_category)
        sheets[f"{store}_pool"] = pool
        sheets[f"{store}_group"] = group
        competitor_groups[store] = group
    sheets["spu"] = build_spu_meta(own_pool, competitor_groups, city)
    sheets["level1"] = pd.DataFrame()
    return sheets, stores, own_sheet


def style_sheet(ws) -> None:
    max_row = ws.max_row
    max_column = ws.max_column
    if max_row < 1:
        return
    header_fill = PatternFill("solid", fgColor="008C7A")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 24
    wrapped_columns = []
    for index in range(1, max_column + 1):
        header = clean(ws.cell(1, index).value)
        width = 58 if any(word in header for word in ("说明", "依据", "逻辑", "过程")) else 18
        ws.column_dimensions[ws.cell(1, index).column_letter].width = width
        if header in NUMBERED_LOGIC_FIELDS or any(
            word in header for word in ("说明", "逻辑", "过程")
        ):
            wrapped_columns.append(index)
            for row_index in range(2, max_row + 1):
                ws.cell(row_index, index).alignment = Alignment(
                    vertical="top",
                    wrap_text=True,
                )
        if any(word in header for word in ("补贴率", "毛利率", "净利率", "综合费率")):
            number_format = "0.00%"
        elif any(word in header for word in ("交易额", "销售额", "补贴额")):
            number_format = "0.00"
        elif header.endswith("SKU数") or header == "有效SKU数":
            number_format = "0"
        else:
            number_format = ""
        if number_format:
            for row_index in range(2, max_row + 1):
                ws.cell(row_index, index).number_format = number_format
    for index in range(2, max_row + 1):
        line_count = max(
            (
                str(ws.cell(index, column).value or "").count("\n") + 1
                for column in wrapped_columns
            ),
            default=1,
        )
        ws.row_dimensions[index].height = min(max(20, line_count * 16), 180)


def replace_sheet(wb, name: str, frame: pd.DataFrame) -> None:
    sheet_index = wb.sheetnames.index(name) if name in wb.sheetnames else None
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, sheet_index)
    if frame.empty:
        ws.append(["说明"])
        ws.append(["本次无数据"])
        style_sheet(ws)
        return
    ws.append(list(frame.columns))
    for values in frame.itertuples(index=False, name=None):
        ws.append([None if pd.isna(value) else value for value in values])
    style_sheet(ws)


def update_pool_sheet(wb, sheet_name: str, result_df: pd.DataFrame) -> None:
    ws = wb[sheet_name]
    max_row = ws.max_row
    headers = {
        clean(ws.cell(1, column).value): column
        for column in range(1, ws.max_column + 1)
        if clean(ws.cell(1, column).value)
    }
    output_fields = [
        column
        for column in result_df.columns
        if column
        not in {
            "原表行号",
            "商品编码",
            "所属商品组编码",
            "大类",
            "一级分类",
            "二级分类",
            "三级分类",
            "商品名称",
            "规格",
            "我方售价",
            "我方进价",
            "我方销量",
            "交易额",
        }
    ]
    next_column = ws.max_column + 1
    for field in output_fields:
        if field not in headers:
            headers[field] = next_column
            ws.cell(1, headers[field], field)
            next_column += 1
    for record in result_df.to_dict("records"):
        row_number = int(record["原表行号"])
        if row_number < 2 or row_number > max_row:
            continue
        for field in output_fields:
            value = record.get(field)
            if field in NUMBERED_LOGIC_FIELDS:
                value = format_numbered_logic(value)
            # openpyxl 的 ws.cell(..., value=None) 不会清除原单元格，必须
            # 显式赋值，否则旧版参考商品组会残留在 AM 等活动价结果列。
            ws.cell(row_number, headers[field]).value = (
                None if pd.isna(value) else value
            )
            # 同步更新运营交付表中的规范列名。否则历史规范列仍有值时，
            # 后续格式兼容层会优先读取旧值，而不是本次计算结果。
            for canonical in CALCULATED_ALIAS_TARGETS["我方商品"].get(field, ()):
                if canonical in headers:
                    ws.cell(row_number, headers[canonical]).value = (
                        None if pd.isna(value) else value
                    )
    style_sheet(ws)


def sort_own_pool_sheet(wb, sheet_name: str) -> dict[str, object]:
    """Sort the delivered own pool without changing any row-level values."""
    ws = wb[sheet_name]
    max_row = ws.max_row
    max_column = ws.max_column
    headers = {
        clean(ws.cell(1, column).value): column
        for column in range(1, max_column + 1)
        if clean(ws.cell(1, column).value)
    }

    def column_index(*aliases: str) -> int | None:
        return next((headers[name] for name in aliases if name in headers), None)

    category_columns = (
        column_index("大类"),
        column_index("一级分类", "一级类目"),
        column_index("二级分类", "二级类目"),
        column_index("三级分类", "三级类目"),
    )
    spu_column = column_index("正式SPU", "活动价R03正式SPU", "建议新spu", "spu", "SPU")
    role_column = column_index(
        "最终商品组角色",
        "所属商品组角色",
        "商品组角色",
        "我方SPU商品组标签",
    )
    group_column = column_index("spuid", "所属商品组编码", "商品组编码")
    if any(column is None for column in category_columns) or spu_column is None:
        missing = [
            name
            for name, column in zip(
                ("大类", "一级分类", "二级分类", "三级分类", "SPU"),
                (*category_columns, spu_column),
            )
            if column is None
        ]
        raise ValueError(f"我方商品池缺少排序字段：{','.join(missing)}")
    if role_column is None or group_column is None:
        missing = []
        if role_column is None:
            missing.append("商品组角色")
        if group_column is None:
            missing.append("spuid")
        raise ValueError(f"我方商品池缺少排序字段：{','.join(missing)}")

    group_counts: dict[str, int] = defaultdict(int)
    for row_number in range(2, max_row + 1):
        group = clean(ws.cell(row_number, group_column).value)
        if group:
            group_counts[group] += 1

    role_order = {"引流": 0, "常规": 1, "长尾": 2, "下线": 3}

    def text_key(value: object) -> tuple[int, str]:
        text = clean(value)
        return (0, text.casefold()) if text else (1, "")

    def row_sort_key(row_number: int) -> tuple[object, ...]:
        role = clean(ws.cell(row_number, role_column).value)
        role_rank = next(
            (rank for keyword, rank in role_order.items() if keyword in role),
            4,
        )
        group = clean(ws.cell(row_number, group_column).value)
        multi_sku_rank = 0 if group and group_counts[group] > 1 else 1
        return (
            *(text_key(ws.cell(row_number, column).value) for column in category_columns),
            text_key(ws.cell(row_number, spu_column).value),
            role_rank,
            multi_sku_rank,
            text_key(group),
            row_number,
        )

    source_rows = list(range(2, max_row + 1))
    sorted_rows = sorted(source_rows, key=row_sort_key)
    if sorted_rows == source_rows:
        return {
            "状态": "通过",
            "排序行数": len(source_rows),
            "多SKU商品组数": sum(count > 1 for count in group_counts.values()),
            "是否发生换序": "否",
        }

    snapshots = []
    for source_row in sorted_rows:
        row_snapshot = []
        for column in range(1, max_column + 1):
            cell = ws.cell(source_row, column)
            row_snapshot.append(
                {
                    "value": cell.value,
                    "style": copy(cell._style),
                    "hyperlink": copy(cell.hyperlink),
                    "comment": copy(cell.comment),
                }
            )
        snapshots.append((source_row, row_snapshot))

    for target_row, (source_row, row_snapshot) in enumerate(snapshots, start=2):
        for column, snapshot in enumerate(row_snapshot, start=1):
            target = ws.cell(target_row, column)
            value = snapshot["value"]
            if isinstance(value, str) and value.startswith("="):
                try:
                    value = Translator(
                        value,
                        origin=ws.cell(source_row, column).coordinate,
                    ).translate_formula(target.coordinate)
                except (TypeError, ValueError):
                    pass
            target.value = value
            target._style = copy(snapshot["style"])
            target.hyperlink = copy(snapshot["hyperlink"])
            target.comment = copy(snapshot["comment"])

    style_sheet(ws)
    return {
        "状态": "通过",
        "排序行数": len(source_rows),
        "多SKU商品组数": sum(count > 1 for count in group_counts.values()),
        "是否发生换序": "是",
    }


def sort_own_pool_frame(frame: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, object]]:
    """Apply the same business order to the simplified own-product pool."""
    result = frame.copy()

    def field(*aliases: str) -> str:
        return next((name for name in aliases if name in result.columns), "")

    required = {
        "大类": field("大类"),
        "一级分类": field("一级分类", "一级类目"),
        "二级分类": field("二级分类", "二级类目"),
        "三级分类": field("三级分类", "三级类目"),
        "SPU": field("正式SPU", "活动价R03正式SPU", "建议新spu", "spu", "SPU"),
        "商品组角色": field(
            "最终商品组角色",
            "所属商品组角色",
            "商品组角色",
            "我方SPU商品组标签",
        ),
        "spuid": field("spuid", "所属商品组编码", "商品组编码"),
    }
    missing = [name for name, column in required.items() if not column]
    if missing:
        raise ValueError(f"我方商品池缺少排序字段：{','.join(missing)}")

    group_values = result[required["spuid"]].map(clean)
    group_counts = group_values[group_values.ne("")].value_counts().to_dict()
    role_values = result[required["商品组角色"]].map(clean)
    role_rank = pd.Series(4, index=result.index, dtype=int)
    for keyword, rank in (("引流", 0), ("常规", 1), ("长尾", 2), ("下线", 3)):
        role_rank = role_rank.where(~role_values.str.contains(keyword, na=False), rank)

    sort_columns = []
    for index, name in enumerate(("大类", "一级分类", "二级分类", "三级分类", "SPU")):
        column = f"_pool_sort_{index}"
        result[column] = result[required[name]].map(clean).str.casefold()
        sort_columns.append(column)
    result["_pool_sort_role"] = role_rank
    result["_pool_sort_multi"] = group_values.map(
        lambda value: 0 if value and group_counts.get(value, 0) > 1 else 1
    )
    result["_pool_sort_group"] = group_values.str.casefold()
    result["_pool_sort_original"] = range(len(result))
    sort_columns.extend(
        [
            "_pool_sort_role",
            "_pool_sort_multi",
            "_pool_sort_group",
            "_pool_sort_original",
        ]
    )
    original_index = result.index.tolist()
    result.sort_values(sort_columns, kind="mergesort", inplace=True)
    reordered = result.index.tolist() != original_index
    result.drop(columns=sort_columns, inplace=True)
    result.reset_index(drop=True, inplace=True)
    return result, {
        "状态": "通过",
        "排序行数": len(result),
        "多SKU商品组数": sum(count > 1 for count in group_counts.values()),
        "是否发生换序": "是" if reordered else "否",
    }


def update_group_sheet(wb, group_df: pd.DataFrame) -> None:
    ws = wb["我方商品组"]
    headers = {
        clean(ws.cell(1, column).value): column
        for column in range(1, ws.max_column + 1)
        if clean(ws.cell(1, column).value)
    }
    key_header = next(
        (field for field in ("商品组编码", "spuid", "所属商品组编码") if field in headers),
        "",
    )
    if not key_header:
        raise ValueError("我方商品组缺少商品组编码字段")
    output_fields = [column for column in group_df.columns if column != "商品组编码"]
    for field in output_fields:
        if field not in headers:
            headers[field] = ws.max_column + 1
            ws.cell(1, headers[field], field)
    lookup = {
        norm(row.get("商品组编码")): row
        for row in group_df.to_dict("records")
        if norm(row.get("商品组编码"))
    }
    for row_number in range(2, ws.max_row + 1):
        record = lookup.get(norm(ws.cell(row_number, headers[key_header]).value))
        if not record:
            continue
        for field in output_fields:
            value = record.get(field)
            ws.cell(row_number, headers[field]).value = (
                None if pd.isna(value) else value
            )
            for canonical in CALCULATED_ALIAS_TARGETS["我方商品组"].get(field, ()):
                if canonical in headers:
                    ws.cell(row_number, headers[canonical]).value = (
                        None if pd.isna(value) else value
                    )
    style_sheet(ws)


def city_fee_amount(sale: pd.Series, city: str) -> pd.Series:
    cap = 12.6 if clean(city) == "北京" else 11.4
    numeric_sale = pd.to_numeric(sale, errors="coerce")
    return pd.Series(
        np.minimum(0.30 * numeric_sale, cap),
        index=sale.index,
        dtype="float64",
    )


def weighted_summary(
    result_df: pd.DataFrame,
    group_columns: list[str],
    city: str = "",
) -> pd.DataFrame:
    frame = result_df[
        result_df["是否目标品牌商品"].eq("是")
        & result_df["是否上线"].eq("是")
    ].copy()
    frame["_sales"] = pd.to_numeric(frame["我方销量"], errors="coerce").fillna(0)
    frame["_sale"] = pd.to_numeric(frame["我方售价"], errors="coerce")
    frame["_old"] = numeric_series(
        frame,
        ("原活动价", "我方活动价"),
    ).fillna(frame["_sale"])
    frame["_new"] = numeric_series(
        frame,
        ("最终活动价", "系统活动价", "建议活动价"),
    ).fillna(frame["_sale"])
    frame["_weight"] = frame["_sale"] * frame["_sales"]
    frame["_old_num"] = (frame["_sale"] - frame["_old"]) * frame["_sales"]
    frame["_new_num"] = (frame["_sale"] - frame["_new"]) * frame["_sales"]
    frame["_fee_num"] = city_fee_amount(frame["_sale"], city).fillna(0) * frame["_sales"]
    rows = []
    for keys, part in frame.groupby(group_columns, dropna=False):
        key_values = keys if isinstance(keys, tuple) else (keys,)
        denominator = part["_weight"].sum()
        row = {
            column: clean(value)
            for column, value in zip(group_columns, key_values)
        }
        row.update(
            {
                "我方原加权补贴率": part["_old_num"].sum() / denominator if denominator > 0 else None,
                "我方新加权补贴率": part["_new_num"].sum() / denominator if denominator > 0 else None,
                "我方加权综合费率": part["_fee_num"].sum() / denominator if denominator > 0 else 0.30,
                "我方销量": part["_sales"].sum(),
                "我方销售额": denominator,
                "新活动价加权补贴额": part["_new_num"].sum(),
                "有效SKU数": int(part["_weight"].gt(0).sum()),
            }
        )
        rows.append(row)
    return pd.DataFrame(rows)


def _reporting_own_frame(result_df: pd.DataFrame, city: str = "") -> pd.DataFrame:
    frame = result_df[
        result_df["是否目标品牌商品"].eq("是")
        & result_df["是否上线"].eq("是")
    ].copy()
    frame["大类"] = text_series(frame, ("大类",))
    frame["一级分类"] = text_series(frame, ("一级分类", "一级类目"))
    frame["二级分类"] = text_series(frame, ("二级分类", "二级类目"))
    frame["三级分类"] = text_series(frame, ("三级分类", "三级类目"))
    frame["SPU"] = text_series(frame, ("正式SPU", "建议新spu", "spu"))
    frame["_sku"] = text_series(frame, ("商品编码",))
    frame["_sales"] = numeric_series(
        frame,
        ("去重计入销量", "我方销量"),
    ).fillna(0)
    frame["_trade"] = numeric_series(
        frame,
        ("交易额", "去重计入交易额", "我方交易额"),
    ).fillna(0)
    frame["_actual_subsidy"] = numeric_series(
        frame,
        ("去重计入我方补贴额", "商品商家补贴", "我方补贴额"),
    ).fillna(0)
    frame["_sale"] = numeric_series(frame, ("我方售价",)).fillna(0)
    frame["_cost"] = numeric_series(frame, ("我方进价",))
    frame["_new"] = numeric_series(
        frame,
        ("最终活动价", "系统活动价", "建议活动价"),
    ).fillna(frame["_sale"])
    frame["_fee_amount"] = city_fee_amount(frame["_sale"], city)
    frame["_sales_revenue"] = frame["_sale"] * frame["_sales"]
    frame["_new_subsidy"] = (
        (frame["_sale"] - frame["_new"]).clip(lower=0) * frame["_sales"]
    )
    frame["_gross_profit"] = np.where(
        frame["_cost"].notna(),
        (frame["_sale"] - frame["_cost"]) * frame["_sales"],
        0,
    )
    frame["_gross_weight"] = np.where(
        frame["_cost"].notna(),
        frame["_sales_revenue"],
        0,
    )
    frame["_fee"] = frame["_fee_amount"] * frame["_sales"]
    return frame


def _aggregate_own_reporting(
    frame: pd.DataFrame,
    group_columns: list[str],
) -> pd.DataFrame:
    rows: list[dict[str, object]] = []
    for keys, part in frame.groupby(group_columns, dropna=False):
        key_values = keys if isinstance(keys, tuple) else (keys,)
        trade = float(part["_trade"].sum())
        actual_subsidy = float(part["_actual_subsidy"].sum())
        sales_revenue = float(part["_sales_revenue"].sum())
        new_subsidy = float(part["_new_subsidy"].sum())
        gross_weight = float(part["_gross_weight"].sum())
        gross_profit = float(part["_gross_profit"].sum())
        fee = float(part["_fee"].sum())
        row = {
            column: clean(value)
            for column, value in zip(group_columns, key_values)
        }
        row.update(
            {
                "我方交易额": trade,
                "我方SKU数": int(part["_sku"].replace("", np.nan).nunique()),
                "我方补贴额": actual_subsidy,
                "我方补贴率": actual_subsidy / trade if trade > 0 else 0.0,
                "我方毛利率": gross_profit / gross_weight if gross_weight > 0 else None,
                "综合费率": fee / sales_revenue if sales_revenue > 0 else 0.30,
                "净利率": (
                    (gross_profit - fee - new_subsidy) / sales_revenue
                    if sales_revenue > 0 and gross_weight > 0
                    else None
                ),
            }
        )
        rows.append(row)
    return pd.DataFrame(rows)


def _aggregate_competitor_reporting(
    frame: pd.DataFrame,
    group_columns: list[str],
    store: str,
) -> pd.DataFrame:
    data = frame.copy()
    if "大类" in group_columns:
        data["大类"] = text_series(data, ("大类",)).map(normalize_big_category)
    data["SPU"] = text_series(
        data,
        ("确认后spu标签", "最终SPU标签", "spu标签"),
    )
    data["_sku"] = text_series(data, ("sku_id", "sku_norm"))
    data["_trade"] = numeric_series(data, ("交易额",)).fillna(0)
    data["_subsidy"] = numeric_series(data, ("补贴额",)).fillna(0)
    data["_sales"] = corrected_competitor_sales(data)
    rows: list[dict[str, object]] = []
    for keys, part in data.groupby(group_columns, dropna=False):
        key_values = keys if isinstance(keys, tuple) else (keys,)
        trade = float(part["_trade"].sum())
        subsidy = float(part["_subsidy"].sum())
        row = {
            column: clean(value)
            for column, value in zip(group_columns, key_values)
        }
        row.update(
            {
                f"{store}交易额": trade,
                f"{store}销量": float(part["_sales"].sum()),
                f"{store}SKU数": int(part["_sku"].replace("", np.nan).nunique()),
                f"{store}补贴率": subsidy / trade if trade > 0 else 0.0,
            }
        )
        rows.append(row)
    return pd.DataFrame(rows)


def corrected_competitor_sales(frame: pd.DataFrame) -> pd.Series:
    """Return SKU-level competitor sales without repeating multi-spec group sales."""
    explicit = (
        "销量修正",
        "修正后销量",
        "分摊销量",
        "销量_去重后",
        "销量-去重后",
    )
    # 多规格组销量会平均分摊成小数。必须在任何 loc 赋值前转成
    # float64，避免 pandas 版本差异导致向 int64 列写小数时报错。
    sales = (
        numeric_series(frame, ("商品月售", "销量", "商品组月售"))
        .fillna(0)
        .astype("float64")
    )
    group_id = text_series(
        frame,
        ("商品ID_key", "商品ID", "商品组编码", "spuid", "商品spuid"),
    )
    sku = text_series(frame, ("sku_id", "sku_norm", "商品编码"))
    multi_flag = text_series(
        frame,
        ("是否多规格商品", "市场来源商品组类型", "商品组类型"),
    ).str.contains("多规格", na=False)
    result = sales.copy()
    helper = pd.DataFrame(
        {"group": group_id, "sku": sku, "sales": sales, "multi": multi_flag},
        index=frame.index,
    )
    for group, part in helper[helper["group"].ne("")].groupby("group"):
        if len(part) <= 1:
            continue
        sku_count = int(part["sku"].replace("", np.nan).nunique())
        inferred_multi = sku_count > 1
        if not bool(part["multi"].any()) and not inferred_multi:
            continue
        if sku_count <= 0:
            sku_count = len(part)
        # Raw competitor exports repeat the group total on each SKU.  A group
        # total is therefore counted once and evenly allocated to unique SKUs.
        result.loc[part.index] = float(part["sales"].max()) / sku_count

    # Some exports only populate an explicit corrected-sales column for part
    # of the rows.  Preserve those confirmed values and fall back to the
    # calculated result row by row instead of turning the remaining rows into
    # zero sales.
    for column in explicit:
        if column not in frame.columns:
            continue
        corrected = pd.to_numeric(frame[column], errors="coerce").astype("float64")
        result = corrected.combine_first(result)
    return result.fillna(0).astype("float64")


def load_margin_targets(source_path: Path) -> pd.DataFrame:
    try:
        target = pd.read_excel(source_path, sheet_name="我方毛利率目标值")
    except (ValueError, FileNotFoundError):
        return pd.DataFrame(
            columns=["大类", "一级分类", "当前总毛利率现状", "毛利率总目标"]
        )
    target.columns = [clean(column) for column in target.columns]
    if "一级类目" in target.columns and "一级分类" not in target.columns:
        target.rename(columns={"一级类目": "一级分类"}, inplace=True)
    required = ["大类", "一级分类", "当前总毛利率现状", "毛利率总目标"]
    for column in required:
        if column not in target.columns:
            target[column] = np.nan
    target["大类"] = target["大类"].map(normalize_big_category)
    target["一级分类"] = target["一级分类"].map(clean)
    for column in ("当前总毛利率现状", "毛利率总目标"):
        target[column] = pd.to_numeric(target[column], errors="coerce")
    return target[required].drop_duplicates(["大类", "一级分类"], keep="last")


def gross_margin_map(
    own: pd.DataFrame,
    group_columns: list[str],
    output_column: str,
) -> pd.DataFrame:
    grouped = (
        own.groupby(group_columns, dropna=False)[["_gross_profit", "_gross_weight"]]
        .sum()
        .reset_index()
    )
    grouped[output_column] = np.where(
        grouped["_gross_weight"].gt(0),
        grouped["_gross_profit"] / grouped["_gross_weight"],
        np.nan,
    )
    return grouped[group_columns + [output_column]]


def attach_margin_targets(
    summary: pd.DataFrame,
    target: pd.DataFrame,
    own: pd.DataFrame,
) -> pd.DataFrame:
    result = summary.copy()
    result["大类"] = result["大类"].map(normalize_big_category)
    target = target.copy()
    target["大类"] = target["大类"].map(normalize_big_category)
    exact = target[target["一级分类"].ne("合计")].rename(
        columns={
            "当前总毛利率现状": "_一级目标表现状",
            "毛利率总目标": "_一级目标表目标",
        }
    )
    result = result.merge(
        exact[["大类", "一级分类", "_一级目标表现状", "_一级目标表目标"]],
        how="left",
        on=["大类", "一级分类"],
    )
    big = target[target["一级分类"].eq("合计")].rename(
        columns={
            "当前总毛利率现状": "_大类目标表现状",
            "毛利率总目标": "_大类目标表目标",
        }
    )
    result = result.merge(
        big[["大类", "_大类目标表现状", "_大类目标表目标"]],
        how="left",
        on="大类",
    )

    total_weight = float(own["_gross_weight"].sum())
    total_gross = (
        float(own["_gross_profit"].sum() / total_weight)
        if total_weight > 0
        else None
    )
    big_weights = (
        own.groupby("大类", dropna=False)["_gross_weight"].sum().reset_index()
    )
    big_increment = big[["大类", "_大类目标表现状", "_大类目标表目标"]].copy()
    big_increment["_大类增量"] = (
        big_increment["_大类目标表目标"] - big_increment["_大类目标表现状"]
    )
    weighted_increment = big_weights.merge(big_increment, how="left", on="大类")
    valid_increment = weighted_increment[
        weighted_increment["_gross_weight"].gt(0)
        & weighted_increment["_大类增量"].notna()
    ]
    increment_weight = float(valid_increment["_gross_weight"].sum())
    total_increment = (
        float(
            (valid_increment["_大类增量"] * valid_increment["_gross_weight"]).sum()
            / increment_weight
        )
        if increment_weight > 0
        else 0.0
    )
    total_target = total_gross + total_increment if total_gross is not None else None

    result["我方一级类目毛利率现状"] = result["_一级目标表现状"].combine_first(
        result["_大类目标表现状"]
    )
    result["我方一级类目毛利率目标"] = result["_一级目标表目标"].combine_first(
        result["_大类目标表目标"]
    )
    if total_gross is not None:
        result["我方一级类目毛利率现状"] = result[
            "我方一级类目毛利率现状"
        ].fillna(total_gross)
    if total_target is not None:
        result["我方一级类目毛利率目标"] = result[
            "我方一级类目毛利率目标"
        ].fillna(total_target)
    result["我方毛利率增量目标"] = (
        result["我方一级类目毛利率目标"]
        - result["我方一级类目毛利率现状"]
    )
    return result.drop(
        columns=[
            "_一级目标表现状",
            "_一级目标表目标",
            "_大类目标表现状",
            "_大类目标表目标",
        ]
    )


def enrich_spu_profitability(
    summary: pd.DataFrame,
    result_df: pd.DataFrame,
    target: pd.DataFrame,
    city: str,
) -> pd.DataFrame:
    own = _reporting_own_frame(result_df, city)
    result = attach_margin_targets(summary, target, own)
    maps = [
        (
            ["大类", "一级分类", "二级分类", "三级分类"],
            "_我方三级类目毛利率",
        ),
        (["大类", "一级分类", "二级分类"], "_我方二级类目毛利率"),
        (["大类", "一级分类"], "_我方一级类目实际毛利率"),
        (["大类"], "_我方大类实际毛利率"),
    ]
    for keys, output in maps:
        result = result.merge(gross_margin_map(own, keys, output), how="left", on=keys)

    total_weight = float(own["_gross_weight"].sum())
    total_gross = (
        float(own["_gross_profit"].sum() / total_weight)
        if total_weight > 0
        else None
    )
    increment = result["我方毛利率增量目标"]
    market_margin = pd.Series(np.nan, index=result.index, dtype="float64")
    market_source = pd.Series("", index=result.index, dtype="object")

    def fill_market(candidate: pd.Series, source: str) -> None:
        mask = market_margin.isna() & pd.to_numeric(candidate, errors="coerce").notna()
        market_margin.loc[mask] = pd.to_numeric(candidate, errors="coerce").loc[mask]
        market_source.loc[mask] = source

    fill_market(result["我方毛利率"] + increment, "SPU毛利率+一级类目毛利率增量")
    fill_market(
        result["_我方三级类目毛利率"] + increment,
        "三级类目毛利率+一级类目毛利率增量",
    )
    fill_market(
        result["_我方二级类目毛利率"] + increment,
        "二级类目毛利率+一级类目毛利率增量",
    )
    fill_market(
        result["_我方一级类目实际毛利率"] + increment,
        "一级类目实际毛利率+一级类目毛利率增量",
    )
    fill_market(result["我方一级类目毛利率目标"], "一级类目毛利率目标")
    fill_market(result["_我方大类实际毛利率"], "大类实际毛利率")
    if total_gross is not None:
        fill_market(pd.Series(total_gross, index=result.index), "我方全量总毛利率")

    direct = pd.to_numeric(result["我方毛利率"], errors="coerce").notna()
    result["我方毛利率来源"] = np.where(
        direct,
        "SPU内我方SKU按售价×销量加权",
        "本SPU无有效我方售价/进价/销量；" + market_source,
    )
    result["市场毛利率"] = market_margin
    result["综合费率"] = pd.to_numeric(result["综合费率"], errors="coerce").fillna(0.30)
    result["净利率"] = (
        result["市场毛利率"]
        - result["综合费率"]
        - pd.to_numeric(result["市场第一补贴率"], errors="coerce").fillna(0)
    )
    result["净利率标签"] = result["净利率"].map(
        lambda value: classify_net_margin(number(value))
    )
    capacity = text_series(result, ("SPU容量", "SPU容量标签"))
    competition = text_series(result, ("SPU竞争态势标签",))
    result["SPU综合标签"] = [
        "/".join(part for part in (clean(c), clean(k), clean(n)) if part)
        for c, k, n in zip(capacity, competition, result["净利率标签"])
    ]
    return result.drop(columns=[output for _, output in maps])


def enrich_category_profitability(
    summary: pd.DataFrame,
    result_df: pd.DataFrame,
    target: pd.DataFrame,
    city: str,
    level: str,
) -> pd.DataFrame:
    own = _reporting_own_frame(result_df, city)
    result = attach_margin_targets(summary, target, own)
    market_margin = (
        pd.to_numeric(result["我方毛利率"], errors="coerce")
        + result["我方毛利率增量目标"]
    ).combine_first(result["我方一级类目毛利率目标"])
    result["竞对毛利率"] = market_margin
    result["综合费率"] = pd.to_numeric(result["综合费率"], errors="coerce").fillna(0.30)
    result["净利率"] = (
        result["竞对毛利率"]
        - result["综合费率"]
        - pd.to_numeric(result["市场第一补贴率"], errors="coerce").fillna(0)
    )
    if level == "一级类目":
        result["目标毛利率"] = result["我方一级类目毛利率目标"]
    return result.drop(
        columns=[
            "我方一级类目毛利率目标",
            "我方一级类目毛利率现状",
            "我方毛利率增量目标",
        ]
    )


def market_reporting_summary(
    result_df: pd.DataFrame,
    sheets: dict[str, pd.DataFrame],
    stores: list[str],
    group_columns: list[str],
    city: str,
) -> pd.DataFrame:
    own = _reporting_own_frame(result_df, city)
    result = _aggregate_own_reporting(own, group_columns)
    result_for_new = result_df.copy()
    result_for_new["SPU"] = text_series(
        result_for_new,
        ("正式SPU", "建议新spu", "spu"),
    )
    new_metrics = weighted_summary(result_for_new, group_columns, city)
    result = result.merge(new_metrics, how="outer", on=group_columns)
    for store in stores:
        pool = sheets[f"{store}_pool"].copy()
        competitor = _aggregate_competitor_reporting(pool, group_columns, store)
        result = result.merge(competitor, how="outer", on=group_columns)

    trade_fields = ["我方交易额", *[f"{store}交易额" for store in stores]]
    sales_fields = ["我方销量", *[f"{store}销量" for store in stores]]
    count_fields = ["我方SKU数", *[f"{store}SKU数" for store in stores]]
    rate_fields = ["我方补贴率", *[f"{store}补贴率" for store in stores]]
    for field in (*trade_fields, *sales_fields, *count_fields, *rate_fields):
        if field not in result.columns:
            result[field] = 0
        result[field] = pd.to_numeric(result[field], errors="coerce").fillna(0)

    market_order = ["我方", *stores]
    market_trade_fields = {
        brand: ("我方交易额" if brand == "我方" else f"{brand}交易额")
        for brand in market_order
    }
    market_rate_fields = {
        brand: ("我方补贴率" if brand == "我方" else f"{brand}补贴率")
        for brand in market_order
    }
    market_sales_fields = {
        brand: ("我方销量" if brand == "我方" else f"{brand}销量")
        for brand in market_order
    }
    first_brands: list[str] = []
    first_trades: list[float] = []
    first_rates: list[float] = []
    first_sales_brands: list[str] = []
    first_sales_values: list[float] = []
    competitor_differences: list[float] = []
    for record in result.to_dict("records"):
        first_brand = max(
            market_order,
            key=lambda brand: float(record.get(market_trade_fields[brand], 0) or 0),
        )
        first_brands.append(first_brand)
        first_trades.append(float(record.get(market_trade_fields[first_brand], 0) or 0))
        first_rates.append(float(record.get(market_rate_fields[first_brand], 0) or 0))
        first_sales_brand = max(
            market_order,
            key=lambda brand: float(record.get(market_sales_fields[brand], 0) or 0),
        )
        first_sales_brands.append(first_sales_brand)
        first_sales_values.append(
            float(record.get(market_sales_fields[first_sales_brand], 0) or 0)
        )
        competitor_first = max(
            [float(record.get(f"{store}交易额", 0) or 0) for store in stores],
            default=0.0,
        )
        competitor_differences.append(
            competitor_first - float(record.get("我方交易额", 0) or 0)
        )
    result["市场第一门店名"] = first_brands
    result["市场第一交易额"] = first_trades
    result["市场第一补贴率"] = first_rates
    result["市场第一销量品牌"] = first_sales_brands
    result["市场第一销量"] = first_sales_values
    result["除我方外市场第一交易额-我方交易额"] = competitor_differences

    ordered = [
        *group_columns,
        *[f"{store}交易额" for store in stores],
        "我方交易额",
        *[f"{store}销量" for store in stores],
        "我方销量",
        *[f"{store}SKU数" for store in stores],
        "我方SKU数",
        *[f"{store}补贴率" for store in stores],
        "我方补贴率",
        "市场第一门店名",
        "市场第一交易额",
        "市场第一补贴率",
        "市场第一销量品牌",
        "市场第一销量",
        "除我方外市场第一交易额-我方交易额",
        "我方毛利率",
        "综合费率",
        "净利率",
        "我方新加权补贴率",
        "我方原加权补贴率",
        "我方加权综合费率",
        "我方销售额",
        "我方补贴额",
        "新活动价加权补贴额",
        "有效SKU数",
    ]
    ordered = [field for field in ordered if field in result.columns]
    extras = [field for field in result.columns if field not in ordered]
    return result[ordered + extras]


def validate_dynamic_competitor_reporting(
    level1: pd.DataFrame,
    level3: pd.DataFrame,
    stores: list[str],
) -> dict[str, object]:
    """Fail delivery when any uploaded competitor is missing from category outputs."""
    required_by_store = {
        store: [
            f"{store}交易额",
            f"{store}销量",
            f"{store}SKU数",
            f"{store}补贴率",
        ]
        for store in stores
    }
    missing: dict[str, dict[str, list[str]]] = {}
    for sheet_name, frame in (("一级类目", level1), ("三级类目", level3)):
        sheet_missing = {
            store: [field for field in fields if field not in frame.columns]
            for store, fields in required_by_store.items()
        }
        sheet_missing = {
            store: fields for store, fields in sheet_missing.items() if fields
        }
        if sheet_missing:
            missing[sheet_name] = sheet_missing
    if missing:
        raise RuntimeError(
            "竞对动态输出校验失败：" + json.dumps(missing, ensure_ascii=False)
        )
    return {
        "输入竞对数": len(stores),
        "输入竞对": stores,
        "预期竞对商品池商品组sheet数": len(stores) * 2,
        "一级类目竞对字段数": len(stores) * 4,
        "三级类目竞对字段数": len(stores) * 4,
        "动态竞对输出状态": "通过",
    }


def build_level1_summary_rows(
    result_df: pd.DataFrame,
    sheets: dict[str, pd.DataFrame],
    stores: list[str],
    target: pd.DataFrame,
    city: str,
) -> pd.DataFrame:
    """Build the three bottom summary rows from SKU-level source data."""
    big = market_reporting_summary(
        result_df,
        sheets,
        stores,
        ["大类"],
        city,
    )
    big["大类"] = big["大类"].map(normalize_big_category)
    big = big[big["大类"].isin({"快消", "耐用"})].copy()
    big.insert(
        1,
        "一级分类",
        big["大类"].map({"快消": "快消汇总", "耐用": "耐用汇总"}),
    )
    big = enrich_category_profitability(
        big,
        result_df,
        target,
        city,
        "一级类目",
    )

    total_key = "_一级类目总汇总"
    total_result = result_df.copy()
    total_result[total_key] = "总汇总"
    total_sheets = dict(sheets)
    for store in stores:
        pool_key = f"{store}_pool"
        pool = sheets[pool_key].copy()
        pool[total_key] = "总汇总"
        total_sheets[pool_key] = pool
    total = market_reporting_summary(
        total_result,
        total_sheets,
        stores,
        [total_key],
        city,
    )
    total.insert(0, "大类", "总汇总")
    total.insert(1, "一级分类", "总汇总")
    total.drop(columns=[total_key], inplace=True)
    total = enrich_category_profitability(
        total,
        result_df,
        target,
        city,
        "一级类目",
    )

    order = {"快消汇总": 0, "耐用汇总": 1}
    big["_summary_order"] = big["一级分类"].map(order)
    big.sort_values("_summary_order", inplace=True)
    big.drop(columns=["_summary_order"], inplace=True)
    return pd.concat([big, total], ignore_index=True, sort=False)


def build_spu_output(
    result_df: pd.DataFrame,
    spu_meta: pd.DataFrame,
    sheets: dict[str, pd.DataFrame],
    stores: list[str],
    target: pd.DataFrame,
    city: str,
) -> pd.DataFrame:
    summary = market_reporting_summary(
        result_df,
        sheets,
        stores,
        ["大类", "一级分类", "二级分类", "三级分类", "SPU"],
        city,
    )
    summary = summary[text_series(summary, ("SPU",)).ne("")].copy()
    meta_fields = [
        field
        for field in (
            "SPU",
            "SPU容量",
            "SPU容量标签",
            "SPU竞争态势标签",
            "净利率标签",
            "SPU净利率",
            "SPU综合标签",
            "综合费率来源",
            "除我方外市场第一销量",
            "市场第一销量",
            "市场第一销量品牌",
            "除我方外市场第一品牌",
            "SPUTop1竞对品牌",
            "SPUTop1竞对销量",
            "SPUTop1竞对交易额",
            "除我方外市场第一销量-我方销量",
            "领先方向",
            "领先销量",
            "方向内领先销量排名",
            "方向内SPU数",
            "方向内强领先名额",
            "方向内强领先SPU数量占比",
            "SPU竞争态势判断依据",
        )
        if field in spu_meta.columns
    ]
    merged = summary.merge(
        spu_meta[meta_fields].drop_duplicates("SPU"),
        how="left",
        on="SPU",
    )
    return enrich_spu_profitability(merged, result_df, target, city)


def replace_prompt_snapshot(wb) -> None:
    rows = []
    for stage, path in PROMPT_FILES.items():
        for line_number, line in enumerate(
            path.read_text(encoding="utf-8").splitlines(), start=1
        ):
            rows.append(
                {
                    "阶段": stage,
                    "文件名": path.name,
                    "原始行号": line_number,
                    "原文": line,
                }
            )
    replace_sheet(wb, "完整Prompt快照", pd.DataFrame(rows))


def build_operational_workbook(
    source_path: Path,
    output_path: Path,
    own_sheet: str,
    result_df: pd.DataFrame,
    group_df: pd.DataFrame,
    spu_meta: pd.DataFrame,
    sheets: dict[str, pd.DataFrame],
    stores: list[str],
    target_brand: str,
    city: str,
    write_output: bool = True,
) -> dict[str, object]:
    margin_targets = load_margin_targets(source_path)
    level1 = market_reporting_summary(
        result_df,
        sheets,
        stores,
        ["大类", "一级分类"],
        city,
    )
    level3 = market_reporting_summary(
        result_df,
        sheets,
        stores,
        ["大类", "一级分类", "二级分类", "三级分类"],
        city,
    )
    level1 = enrich_category_profitability(
        level1, result_df, margin_targets, city, "一级类目"
    )
    level1_summary = build_level1_summary_rows(
        result_df,
        sheets,
        stores,
        margin_targets,
        city,
    )
    summary_labels = {"快消汇总", "耐用汇总", "总汇总"}
    level1 = level1[
        ~text_series(level1, ("一级分类",)).isin(summary_labels)
    ].copy()
    level1_columns = list(level1.columns)
    for column in level1_columns:
        if column not in level1_summary.columns:
            level1_summary[column] = np.nan
    level1 = pd.concat(
        [level1, level1_summary[level1_columns]],
        ignore_index=True,
    )
    level3 = enrich_category_profitability(
        level3, result_df, margin_targets, city, "三级类目"
    )
    dynamic_reporting_check = validate_dynamic_competitor_reporting(
        level1,
        level3,
        stores,
    )
    spu_output = build_spu_output(
        result_df, spu_meta, sheets, stores, margin_targets, city
    )
    if write_output:
        shutil.copy2(source_path, output_path)
        wb = load_workbook(output_path)
        update_pool_sheet(wb, own_sheet, result_df)
        pool_sort_quality = sort_own_pool_sheet(wb, own_sheet)
        update_group_sheet(wb, group_df)
        replace_sheet(wb, "一级类目", level1)
        replace_sheet(wb, "三级类目", level3)
        replace_sheet(wb, "spu对比", spu_output)
        replace_sheet(
            wb,
            "活动价规则版本",
            pd.DataFrame(
                [
                    {
                        "阶段": "多竞对活动价",
                        "文件名": PROMPT_FILES["多竞对活动价"].name,
                        "SHA256": sha256(PROMPT_FILES["多竞对活动价"]),
                        "行数": len(
                            PROMPT_FILES["多竞对活动价"]
                            .read_text(encoding="utf-8")
                            .splitlines()
                        ),
                        "执行状态": "完整执行",
                        "目标品牌": target_brand,
                        "城市": city,
                        "完成时间": datetime.now(
                            ZoneInfo("Asia/Shanghai")
                        ).isoformat(),
                    }
                ]
            ),
        )
        replace_prompt_snapshot(wb)
        wb.save(output_path)
        wb.close()
    else:
        pool_sort_quality = {
            "状态": "不适用",
            "原因": "简化版不保留详细我方商品Sheet",
        }
    expected_totals = {
        "我方交易额": float(_reporting_own_frame(result_df, city)["_trade"].sum()),
        **{
            f"{store}交易额": float(
                pd.to_numeric(sheets[f"{store}_pool"]["交易额"], errors="coerce")
                .fillna(0)
                .sum()
            )
            for store in stores
        },
    }
    level1_detail_mask = ~(
        text_series(level1, ("大类",)).isin(summary_labels)
        | text_series(level1, ("一级分类", "一级类目")).isin(summary_labels)
    )
    level1_details = level1.loc[level1_detail_mask]
    actual_totals = {
        field: float(
            pd.to_numeric(level1_details[field], errors="coerce").fillna(0).sum()
        )
        for field in expected_totals
    }
    differences = {
        field: actual_totals[field] - expected
        for field, expected in expected_totals.items()
    }
    blank_trade_cells = int(
        sum(level1_details[field].isna().sum() for field in expected_totals)
    )
    reconciled = all(abs(value) <= 0.01 for value in differences.values())
    required_spu_profit_fields = [
        "我方毛利率来源",
        "我方一级类目毛利率目标",
        "我方一级类目毛利率现状",
        "我方毛利率增量目标",
        "市场毛利率",
        "综合费率",
        "净利率",
    ]
    spu_profit_blanks = {
        field: int(
            spu_output[field].isna().sum()
            + spu_output[field].astype(str).str.strip().eq("").sum()
        )
        for field in required_spu_profit_fields
    }
    invalid_fee_rows = int(
        pd.to_numeric(spu_output["综合费率"], errors="coerce")
        .fillna(0)
        .le(0)
        .sum()
    )
    spu_profit_passed = not any(spu_profit_blanks.values()) and invalid_fee_rows == 0
    return {
        "我方商品池排序": pool_sort_quality,
        "一级类目交易额空值数": blank_trade_cells,
        "一级类目交易额预期合计": expected_totals,
        "一级类目交易额实际合计": actual_totals,
        "一级类目交易额差异": differences,
        "一级类目交易额核对状态": "通过" if reconciled and blank_trade_cells == 0 else "失败",
        "SPU利润字段空值数": spu_profit_blanks,
        "SPU综合费率非正数行数": invalid_fee_rows,
        "SPU利润字段核对状态": "通过" if spu_profit_passed else "失败",
        "动态竞对输出检查": dynamic_reporting_check,
    }


def build_audit_workbook(
    path: Path,
    full_match_df: pd.DataFrame,
    audit_df: pd.DataFrame,
    rule_check_df: pd.DataFrame,
    activity_summary_df: pd.DataFrame,
    summary: dict[str, object],
) -> None:
    # This workbook is only a streaming handoff: its sheets are copied into the
    # operational workbook and the standalone path is then replaced by that
    # final workbook. Write-only mode avoids holding millions of audit cells in
    # memory before the copy.
    wb = Workbook(write_only=True)

    def append_frame(name: str, frame: pd.DataFrame) -> None:
        ws = wb.create_sheet(name)
        if frame.empty:
            ws.append(["说明"])
            ws.append(["本次无数据"])
            return
        ws.append(list(frame.columns))
        for values in frame.itertuples(index=False, name=None):
            ws.append([None if pd.isna(value) else value for value in values])

    append_frame("完整商品池SKU对标", full_match_df)
    append_frame("活动价逐SKU审计", audit_df)
    append_frame("活动价规则落实检查", rule_check_df)
    append_frame("活动价执行概览", activity_summary_df)
    append_frame(
        "运行摘要",
        pd.DataFrame(
            [
                {
                    "指标": key,
                    "结果": (
                        json.dumps(value, ensure_ascii=False)
                        if isinstance(value, (dict, list))
                        else value
                    ),
                }
                for key, value in summary.items()
            ]
        ),
    )
    prompt_rows = []
    for stage, prompt_path in PROMPT_FILES.items():
        for line_number, line in enumerate(
            prompt_path.read_text(encoding="utf-8").splitlines(),
            start=1,
        ):
            prompt_rows.append(
                {
                    "阶段": stage,
                    "文件名": prompt_path.name,
                    "原始行号": line_number,
                    "原文": line,
                }
            )
    append_frame("完整Prompt快照", pd.DataFrame(prompt_rows))
    wb.save(path)


def validate_written_reporting_metrics(
    path: Path,
    result_df: pd.DataFrame,
    source_actual_subsidy: float | None = None,
) -> dict[str, object]:
    own = _reporting_own_frame(result_df)
    wb = load_workbook(path, read_only=True, data_only=True)
    sheet_results: dict[str, object] = {}
    all_passed = True
    try:
        for sheet_name in ("一级类目", "三级类目", "spu对比"):
            sheet_own = (
                own[text_series(own, ("SPU",)).ne("")].copy()
                if sheet_name == "spu对比"
                else own
            )
            expected = {
                "我方补贴额": (
                    float(source_actual_subsidy)
                    if sheet_name != "spu对比" and source_actual_subsidy is not None
                    else float(sheet_own["_actual_subsidy"].sum())
                ),
                "新活动价加权补贴额": float(sheet_own["_new_subsidy"].sum()),
                "我方销量": float(sheet_own["_sales"].sum()),
                "我方销售额": float(sheet_own["_sales_revenue"].sum()),
            }
            ws = wb[sheet_name]
            headers = {
                str(cell.value).strip(): index
                for index, cell in enumerate(
                    next(ws.iter_rows(min_row=1, max_row=1)),
                    start=1,
                )
                if cell.value is not None
            }
            missing = [field for field in expected if field not in headers]
            actual: dict[str, float] = {}
            differences: dict[str, float] = {}
            label_columns = [
                headers[field] - 1
                for field in ("大类", "一级分类", "一级类目")
                if field in headers
            ]
            summary_labels = {"快消汇总", "耐用汇总", "总汇总"}
            value_columns = {
                field: headers[field] - 1
                for field in expected
                if field in headers
            }
            totals = {field: 0.0 for field in value_columns}
            # Read-only worksheets must be streamed once. Calling ws.cell for
            # every metric reparses the XML from the beginning and becomes
            # quadratic on the large delivery workbook.
            for row in ws.iter_rows(min_row=2, values_only=True):
                if sheet_name == "一级类目" and any(
                    clean(row[column]) in summary_labels
                    for column in label_columns
                    if column < len(row)
                ):
                    continue
                for field, column in value_columns.items():
                    if column >= len(row):
                        continue
                    value = number(row[column])
                    if value is not None:
                        totals[field] += value
            for field, total in totals.items():
                actual[field] = total
                differences[field] = total - expected[field]
            passed = not missing and all(
                abs(value) <= 0.01 for value in differences.values()
            )
            all_passed = all_passed and passed
            sheet_results[sheet_name] = {
                "缺失字段": missing,
                "预期合计": expected,
                "实际合计": actual,
                "差异": differences,
                "状态": "通过" if passed else "失败",
            }
    finally:
        wb.close()
    return {
        "各层汇总": sheet_results,
        "状态": "通过" if all_passed else "失败",
    }


def scan_formula_errors(path: Path) -> list[dict[str, object]]:
    errors: list[dict[str, object]] = []
    tokens = (b"#REF!", b"#DIV/0!", b"#VALUE!", b"#NAME?", b"#N/A")
    # XLSX 本质是 ZIP+XML。直接扫描 XML 与逐单元格检查等价，但不会为
    # 80MB 工作簿实例化数百万个单元格，能把终检从十几分钟降到秒级。
    with zipfile.ZipFile(path) as archive:
        for member in archive.namelist():
            if not member.startswith("xl/") or not member.endswith(".xml"):
                continue
            content = archive.read(member)
            for token in tokens:
                if token in content:
                    errors.append(
                        {
                            "part": member,
                            "value": token.decode("ascii"),
                        }
                    )
                    if len(errors) >= 100:
                        return errors
    return errors


def validate_written_activity_references(
    path: Path,
    result_df: pd.DataFrame,
) -> dict[str, object]:
    """Verify delivered references and the group-match-to-pricing handoff."""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["我方商品"]
    row_iterator = ws.iter_rows(values_only=True)
    header_values = next(row_iterator)
    headers = {
        clean(value): index
        for index, value in enumerate(header_values)
        if clean(value)
    }
    required = (
        "活动价参考类型",
        "活动价参考商品组编码",
        "活动价目标补贴率",
    )
    sku_field = next(
        (
            field
            for field in ("商品编码", "我方商品编码", "原商品编码")
            if field in headers
        ),
        "",
    )
    delivered_spu_field = next(
        (
            field
            for field in ("活动价R03正式SPU", "正式SPU", "SPU")
            if field in headers
        ),
        "",
    )
    missing = [field for field in required if field not in headers]
    if not sku_field:
        missing.append("商品编码")
    if missing:
        wb.close()
        return {
            "核对行数": 0,
            "字段不一致行数": len(result_df),
            "参考关系矛盾行数": 0,
            "缺失字段": missing,
            "状态": "失败",
        }

    expected_by_sku = {
        norm(record.get("商品编码")): record
        for record in result_df.to_dict("records")
        if norm(record.get("商品编码"))
    }
    expected_by_row = {
        int(record["原表行号"]): record
        for record in result_df.to_dict("records")
        if number(record.get("原表行号")) is not None
    }
    use_sku_key = bool(expected_by_sku)

    # 商品组角色可以在没有竞对匹配时独立产生；但商品组阶段一旦已经给出
    # 有效竞对匹配，活动价阶段就不能再把该商品组归入第 2/6 类“未匹配”。
    # 这里直接从交付工作簿读取上游关系，防止两个阶段因状态文字、编码口径
    # 或 SKU 展开遗漏而静默断链。
    matched_role_groups: set[str] = set()
    role_sheet_name = "全量四门店商品组角色"
    if role_sheet_name in wb.sheetnames:
        role_ws = wb[role_sheet_name]
        role_rows = role_ws.iter_rows(values_only=True)
        role_headers = {
            clean(value): index
            for index, value in enumerate(next(role_rows))
            if clean(value)
        }
        for values in role_rows:
            market_group = norm(
                values[role_headers["商品组编码"]]
                if "商品组编码" in role_headers
                else None
            )
            for prefix in ("引流", "常规"):
                code_field = f"{prefix}我方匹配商品组编码"
                final_field = f"{prefix}最终采纳我方商品组编码"
                method_field = f"{prefix}匹配方式"
                own_group = norm(
                    values[role_headers[final_field]]
                    if final_field in role_headers
                    else None
                ) or norm(
                    values[role_headers[code_field]]
                    if code_field in role_headers
                    else None
                )
                method = clean(
                    values[role_headers[method_field]]
                    if method_field in role_headers
                    else None
                )
                if (
                    own_group
                    and own_group != market_group
                    and is_strict_activity_match_method(method)
                ):
                    matched_role_groups.add(own_group)

    mismatched_rows = 0
    contradiction_rows = 0
    handoff_disconnect_rows = 0
    handoff_disconnect_groups: set[str] = set()
    low_rate_rows = 0
    checked_rows = 0
    seen_skus: set[str] = set()
    seen_rows: set[int] = set()
    for row_number, row_values in enumerate(row_iterator, start=2):
        sku = norm(row_values[headers[sku_field]])
        expected = (
            expected_by_sku.get(sku)
            if use_sku_key
            else expected_by_row.get(row_number)
        )
        if expected is None:
            continue
        seen_skus.add(sku)
        seen_rows.add(row_number)
        checked_rows += 1
        actual_type = clean(
            row_values[headers["活动价参考类型"]]
        )
        actual_reference = norm(
            row_values[headers["活动价参考商品组编码"]]
        )
        actual_rate = number(
            row_values[headers["活动价目标补贴率"]]
        )
        expected_type = clean(expected.get("参考类型"))
        expected_reference = norm(expected.get("参考商品组编码"))
        expected_rate = number(expected.get("目标补贴率"))
        own_group = norm(expected.get("所属商品组编码"))
        type_number = number(expected.get("七类型编号"))
        type_name = clean(expected.get("七类型名称"))
        delivered_spu = clean(
            row_values[headers[delivered_spu_field]]
        ) if delivered_spu_field else ""
        effective_spu = (
            delivered_spu
            if delivered_spu_field
            else clean(expected.get("正式SPU") or expected.get("SPU"))
        )
        rate_matches = (
            actual_rate is None
            and expected_rate is None
            or actual_rate is not None
            and expected_rate is not None
            and abs(actual_rate - expected_rate) <= 1e-10
        )
        if (
            actual_type != expected_type
            or actual_reference != expected_reference
            or not rate_matches
        ):
            mismatched_rows += 1
        if actual_reference and any(
            keyword in actual_type for keyword in ("未匹配", "无竞对")
        ):
            contradiction_rows += 1
        if actual_reference and actual_rate is not None and actual_rate < 0.01:
            low_rate_rows += 1
        if (
            effective_spu
            and own_group in matched_role_groups
            and (
                type_number in (2, 6)
                or any(keyword in type_name for keyword in ("未匹配竞对", "无竞对"))
            )
        ):
            handoff_disconnect_rows += 1
            handoff_disconnect_groups.add(own_group)
    mismatched_rows += (
        len(set(expected_by_sku) - seen_skus)
        if use_sku_key
        else len(set(expected_by_row) - seen_rows)
    )
    wb.close()
    passed = (
        not missing
        and mismatched_rows == 0
        and contradiction_rows == 0
        and handoff_disconnect_rows == 0
    )
    return {
        "核对行数": checked_rows,
        "字段不一致行数": mismatched_rows,
        "参考关系矛盾行数": contradiction_rows,
        "有竞对且目标补贴率低于1%行数": low_rate_rows,
        "上游有效匹配商品组数": len(matched_role_groups),
        "商品组已匹配但活动价未承接行数": handoff_disconnect_rows,
        "商品组已匹配但活动价未承接商品组数": len(handoff_disconnect_groups),
        "缺失字段": missing,
        "状态": "通过" if passed else "失败",
    }


def validate_activity_references_in_memory(
    result_df: pd.DataFrame,
    roles: pd.DataFrame,
    own_pool: pd.DataFrame | None = None,
) -> dict[str, object]:
    """Run the same handoff checks without requiring a detailed workbook."""
    matched_role_groups: set[str] = set()
    for row in roles.to_dict("records"):
        market_group = norm(row.get("商品组编码"))
        for prefix in ("引流", "常规"):
            own_group = norm(row.get(f"{prefix}最终采纳我方商品组编码")) or norm(
                row.get(f"{prefix}我方匹配商品组编码")
            )
            method = clean(row.get(f"{prefix}匹配方式"))
            if (
                own_group
                and own_group != market_group
                and is_strict_activity_match_method(method)
            ):
                matched_role_groups.add(own_group)

    contradiction_rows = 0
    handoff_disconnect_rows = 0
    handoff_disconnect_groups: set[str] = set()
    low_rate_rows = 0
    use_source_delivery_spu = own_pool is not None
    source_spu_by_row: dict[int, object] = {}
    if own_pool is not None and "活动价R03正式SPU" in own_pool.columns:
        source_spu_by_row = {
            int(row_number): spu
            for row_number, spu in zip(
                own_pool["_row"],
                own_pool["活动价R03正式SPU"],
            )
            if number(row_number) is not None
        }
    delivered_spu_field = next(
        (
            field
            for field in ("活动价R03正式SPU", "正式SPU", "SPU")
            if field in result_df.columns
        ),
        "",
    )
    for record in result_df.to_dict("records"):
        reference_type = clean(record.get("参考类型"))
        reference = norm(record.get("参考商品组编码"))
        rate = number(record.get("目标补贴率"))
        own_group = norm(record.get("所属商品组编码"))
        type_number = number(record.get("七类型编号"))
        type_name = clean(record.get("七类型名称"))
        source_row = number(record.get("原表行号"))
        if use_source_delivery_spu and source_row is not None:
            effective_spu = clean(source_spu_by_row.get(int(source_row)))
        else:
            effective_spu = (
                clean(record.get(delivered_spu_field))
                if delivered_spu_field
                else clean(record.get("正式SPU") or record.get("SPU"))
            )
        if reference and any(
            keyword in reference_type for keyword in ("未匹配", "无竞对")
        ):
            contradiction_rows += 1
        if reference and rate is not None and rate < 0.01:
            low_rate_rows += 1
        if (
            effective_spu
            and own_group in matched_role_groups
            and (
                type_number in (2, 6)
                or any(keyword in type_name for keyword in ("未匹配竞对", "无竞对"))
            )
        ):
            handoff_disconnect_rows += 1
            handoff_disconnect_groups.add(own_group)

    passed = contradiction_rows == 0 and handoff_disconnect_rows == 0
    return {
        "核对行数": len(result_df),
        "字段不一致行数": 0,
        "参考关系矛盾行数": contradiction_rows,
        "有竞对且目标补贴率低于1%行数": low_rate_rows,
        "上游有效匹配商品组数": len(matched_role_groups),
        "商品组已匹配但活动价未承接行数": handoff_disconnect_rows,
        "商品组已匹配但活动价未承接商品组数": len(handoff_disconnect_groups),
        "商品组承接检查口径": (
            "按输入交付字段活动价R03正式SPU核对"
            if source_spu_by_row
            else "交付字段活动价R03正式SPU为空，本项不适用"
        ),
        "缺失字段": [],
        "状态": "通过" if passed else "失败",
    }


def configure_modules(
    source_path: Path,
    output_dir: Path,
    target_brand: str,
    stores: list[str],
    fmcg_net_margin_floor_mode: str = DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
) -> str:
    mode = normalize_fmcg_net_margin_floor_mode(fmcg_net_margin_floor_mode)
    version = f"{prompt_version()}-{fmcg_net_margin_floor_label(mode)}"
    legacy.SOURCE = source_path
    legacy.OUT_DIR = output_dir
    legacy.TARGET_BRAND = target_brand
    legacy.COMPETITOR_STORES = tuple(stores)
    legacy.PROMPT_VERSION = version
    pricing.TARGET_BRAND = target_brand
    pricing.COMPETITOR_STORES = tuple(stores)
    pricing.PROMPT_VERSION = version
    pricing.NET_MARGIN_FLOOR_ENABLED = fmcg_net_margin_floor_enabled(mode)
    if hasattr(pricing, "previous"):
        pricing.previous.TARGET_BRAND = target_brand
        pricing.previous.COMPETITOR_STORES = tuple(stores)
        pricing.previous.PROMPT_VERSION = version
    return mode


def run(
    source_path: Path,
    output_path: Path,
    audit_path: Path,
    target_brand: str,
    city: str,
    manual_activity_path: Path | None = None,
    output_format: str = "durable_upload",
    fmcg_net_margin_floor_mode: str = DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
    beijing_activity_path: Path | None = None,
) -> dict[str, object]:
    if output_format not in {"detailed", "simplified", "durable_upload"}:
        raise ValueError("输出格式只能选择详细版、简化版或耐用上传版")
    direct_output_format = output_format in {"simplified", "durable_upload"}
    started_at = datetime.now(ZoneInfo("Asia/Shanghai"))
    phase_started = time.monotonic()
    sheets, stores, own_sheet = load_normalized_inputs(
        source_path,
        target_brand,
        city,
    )
    sheets["own_pool"], single_primary_label_summary = (
        attach_single_primary_labels(sheets["own_pool"])
    )
    resolved_beijing_activity_path = (
        beijing_activity_path or DEFAULT_BEIJING_ACTIVITY_PATH
    ).resolve()
    sheets["own_pool"], beijing_activity_summary = (
        attach_beijing_activity_prices(
            sheets["own_pool"],
            resolved_beijing_activity_path,
        )
    )
    mode = configure_modules(
        source_path,
        audit_path.parent,
        target_brand,
        stores,
        fmcg_net_margin_floor_mode,
    )
    input_seconds = round(time.monotonic() - phase_started, 3)
    phase_started = time.monotonic()
    data = pricing.prepare_extended_data(sheets)
    outputs = pricing.calculate(sheets, data)
    (
        result_df,
        group_df,
        audit_df,
        full_match_df,
        category_df,
        rule_check_df,
        activity_summary_df,
        summary,
    ) = outputs
    result_df = restore_source_reporting_fields(
        result_df,
        data["own_pool"],
    )
    result_df, manual_activity_summary = apply_manual_activity_prices(
        result_df,
        manual_activity_path,
    )
    calculation_seconds = round(time.monotonic() - phase_started, 3)
    implemented_rule_ids = (
        rule_check_df["规则编号"].astype(str).tolist()
        if not rule_check_df.empty and "规则编号" in rule_check_df.columns
        else []
    )
    contract = verify_rule_contract(
        "多竞对活动价",
        implemented_rule_ids,
    )
    contract_row = pd.DataFrame(
        [
            {
                "规则编号": "CONTRACT",
                "规则名称": "Prompt与代码规则契约一致",
                "覆盖SKU数": len(result_df),
                "通过SKU数": len(result_df) if contract["状态"] == "通过" else 0,
                "不适用SKU数": 0,
                "失败SKU数": 0 if contract["状态"] == "通过" else len(result_df),
                "规则结论": contract["状态"],
                "失败原因": (
                    f"缺失={contract['缺少代码规则']}；"
                    f"未登记={contract['未登记代码规则']}"
                ),
            }
        ]
    )
    rule_check_df = pd.concat(
        [contract_row, rule_check_df],
        ignore_index=True,
    )
    failed_rule_checks = rule_check_df[
        rule_check_df["规则结论"].astype(str).ne("通过")
    ]
    summary["rule_failed_check_count"] = len(failed_rule_checks)
    summary["rule_failed_check_sku"] = int(
        pd.to_numeric(
            failed_rule_checks["失败SKU数"], errors="coerce"
        ).fillna(0).sum()
    )
    summary["rule_failed_check_details"] = [
        {
            "规则编号": clean(row.get("规则编号")),
            "规则名称": clean(row.get("规则名称")),
            "失败SKU数": int(number(row.get("失败SKU数")) or 0),
        }
        for row in failed_rule_checks.to_dict("records")
    ]
    summary["rule_contract"] = contract
    summary["all_applicable_rules_passed"] = bool(
        summary.get("all_applicable_rules_passed")
        and contract["状态"] == "通过"
    )
    summary["rule_check_rows"] = len(rule_check_df)
    summary["fmcg_net_margin_floor_mode"] = mode
    summary["fmcg_net_margin_floor_enabled"] = fmcg_net_margin_floor_enabled(mode)
    summary["pricing_mode"] = fmcg_net_margin_floor_label(mode)
    summary["beijing_activity_prices"] = beijing_activity_summary
    summary["single_primary_labels"] = single_primary_label_summary
    in_memory_reference_quality = (
        validate_activity_references_in_memory(
            result_df,
            sheets["roles"],
            sheets["own_pool"],
        )
        if direct_output_format
        else None
    )
    phase_started = time.monotonic()
    reporting_quality = build_operational_workbook(
        source_path,
        output_path,
        own_sheet,
        result_df.copy() if direct_output_format else result_df,
        group_df,
        sheets["spu"],
        sheets,
        stores,
        target_brand,
        city,
        write_output=output_format == "detailed",
    )
    reporting_seconds = round(time.monotonic() - phase_started, 3)
    summary["category_reporting_quality"] = reporting_quality
    summary["manual_activity_prices"] = manual_activity_summary
    summary["output_format"] = output_format
    summary["all_applicable_rules_passed"] = bool(
        summary.get("all_applicable_rules_passed")
        and reporting_quality["一级类目交易额核对状态"] == "通过"
        and reporting_quality["SPU利润字段核对状态"] == "通过"
    )
    summary.update(
        {
            "source": str(source_path),
            "source_sha256": sha256(source_path),
            "output": str(output_path) if output_format == "detailed" else "",
            "output_sha256": sha256(output_path) if output_format == "detailed" else "",
            "audit_output": str(audit_path) if output_format == "detailed" else "",
            "target_brand": target_brand,
            "city": city,
            "competitor_stores": stores,
            "prompt_manifest": prompt_manifest(),
            "prompt_stage": "多竞对活动价",
            "prompt_sha256": sha256(PROMPT_FILES["多竞对活动价"]),
            "prompt_lines": len(
                PROMPT_FILES["多竞对活动价"]
                .read_text(encoding="utf-8")
                .splitlines()
            ),
        }
    )
    delivery_started = time.monotonic()
    source_eligible = data["own_pool"][
        data["own_pool"]["_target"].fillna(False)
        & data["own_pool"]["_online"].fillna(False)
    ]
    source_actual_subsidy = float(
        numeric_series(
            source_eligible,
            ("去重计入我方补贴额", "商品商家补贴", "我方补贴额"),
        )
        .fillna(0)
        .sum()
    )
    reporting_write_quality: dict[str, object]
    reference_write_quality: dict[str, object]
    formula_errors: list[dict[str, object]] = []
    audit_formula_errors: list[dict[str, object]] = []
    simplified_result: dict[str, object] = {}
    simplified_formula_errors: list[dict[str, object]] = []
    activity_upload_quality: dict[str, object] = {"状态": "未执行"}
    if direct_output_format:
        reporting_write_quality = {
            "各层汇总": {},
            "状态": (
                "通过"
                if reporting_quality["一级类目交易额核对状态"] == "通过"
                else "失败"
            ),
            "校验方式": "内存汇总核对",
            "源表实际补贴额": source_actual_subsidy,
        }
        reference_write_quality = in_memory_reference_quality or {
            "状态": "失败",
            "缺失字段": ["内存参考关系核验结果"],
        }
        if output_format == "durable_upload":
            delivery_path = output_path
        else:
            delivery_path = (
                output_path
                if "_简化版_" in output_path.stem
                else output_path.with_name(f"{output_path.stem}_简化版.xlsx")
            )
        simplified_frame = build_simplified_activity_frame(result_df, target_brand)
        simplified_frame, simplified_sort_quality = sort_own_pool_frame(
            simplified_frame
        )
        simplified_result = build_simplified_activity_workbook(
            result_df,
            delivery_path,
            target_brand,
            simplified=simplified_frame,
        )
        activity_upload_quality = append_activity_upload_sheet(
            delivery_path,
            simplified_frame,
            big_categories=("耐用",) if output_format == "durable_upload" else ("耐用", "快消"),
        )
        simplified_write_quality = validate_simplified_activity_workbook(
            delivery_path,
            simplified_frame,
        )
        summary.update(simplified_result)
        if output_format == "durable_upload":
            retained_upload_sheets = retain_activity_upload_sheets_only(
                delivery_path,
                big_categories=("耐用",),
            )
            summary["durable_upload_output"] = str(delivery_path)
            summary["simplified_output"] = ""
            summary["upload_only_sheet_names"] = retained_upload_sheets
        else:
            summary["durable_upload_output"] = ""
            summary["upload_only_sheet_names"] = []
        summary["delivery_output"] = str(delivery_path)
        summary["output"] = str(delivery_path)
        summary["output_sha256"] = sha256(delivery_path)
        simplified_formula_errors = scan_formula_errors(delivery_path)
        summary["simplified_write_quality"] = simplified_write_quality
        summary["我方商品池排序"] = simplified_sort_quality
        summary["fixed_spu_process_columns_removed"] = []
    else:
        build_audit_workbook(
            audit_path,
            full_match_df,
            audit_df,
            rule_check_df,
            activity_summary_df,
            summary,
        )
        apply_reference_delivery_structure(
            output_path,
            audit_path=audit_path,
        )
        removed_columns = remove_fixed_spu_process_columns(output_path)
        summary["fixed_spu_process_columns_removed"] = removed_columns
        activity_upload_quality = append_activity_upload_sheet(
            output_path,
            build_simplified_activity_frame(result_df, target_brand),
        )
        reporting_write_quality = validate_written_reporting_metrics(
            output_path,
            result_df,
            source_actual_subsidy,
        )
        reference_write_quality = validate_written_activity_references(
            output_path,
            result_df,
        )
        summary["output_sha256"] = sha256(output_path)
        formula_errors = scan_formula_errors(output_path)
        shutil.copy2(output_path, audit_path)
        audit_formula_errors = formula_errors
    summary["activity_upload_template"] = activity_upload_quality
    summary["reporting_write_quality"] = reporting_write_quality
    summary["activity_reference_write_quality"] = reference_write_quality
    summary["formula_error_count"] = len(formula_errors)
    summary["audit_formula_error_count"] = len(audit_formula_errors)
    summary["simplified_formula_error_count"] = len(
        simplified_formula_errors
    )
    summary["gate_passed"] = bool(
        summary.get("all_applicable_rules_passed")
        and summary.get("rule_failed_sku", 0) == 0
        and reporting_write_quality["状态"] == "通过"
        and reference_write_quality["状态"] == "通过"
        and activity_upload_quality.get("状态") == "通过"
        and (
            not direct_output_format
            or summary.get("simplified_write_quality", {}).get("状态") == "通过"
        )
        and not formula_errors
        and not audit_formula_errors
        and not simplified_formula_errors
    )
    summary["completed_at"] = datetime.now(
        ZoneInfo("Asia/Shanghai")
    ).isoformat()
    summary["duration_seconds"] = (
        datetime.now(ZoneInfo("Asia/Shanghai")) - started_at
    ).total_seconds()
    summary["performance_timing"] = {
        "读取与标准化输入": input_seconds,
        "业务计算": calculation_seconds,
        "报表内存核验": reporting_seconds,
        "交付写入与回读核验": round(time.monotonic() - delivery_started, 3),
    }
    return summary


def main() -> None:
    if len(sys.argv) not in {7, 9, 10, 11}:
        raise SystemExit(
            "用法：multi_pricing_pipeline.py 输入.xlsx 运营结果.xlsx 审计结果.xlsx "
            "目标品牌 城市 摘要.json [手动活动价.xlsx或-] "
            "[detailed、simplified或durable_upload] "
            "[enabled或disabled] [北京活动价.xlsx]"
        )
    source_path = Path(sys.argv[1]).resolve()
    output_path = Path(sys.argv[2]).resolve()
    audit_path = Path(sys.argv[3]).resolve()
    target_brand = sys.argv[4].strip()
    city = sys.argv[5].strip()
    summary_path = Path(sys.argv[6]).resolve()
    manual_activity_path = (
        Path(sys.argv[7]).resolve()
        if len(sys.argv) >= 9 and sys.argv[7] != "-"
        else None
    )
    output_format = sys.argv[8] if len(sys.argv) >= 9 else "durable_upload"
    fmcg_net_margin_floor_mode = (
        normalize_fmcg_net_margin_floor_mode(sys.argv[9])
        if len(sys.argv) >= 10
        else DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE
    )
    beijing_activity_path = (
        Path(sys.argv[10]).resolve()
        if len(sys.argv) == 11
        else DEFAULT_BEIJING_ACTIVITY_PATH
    )
    if target_brand not in {"小仓生活", "乐心宜"}:
        raise ValueError("目标品牌只能是小仓生活或乐心宜")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    audit_path.parent.mkdir(parents=True, exist_ok=True)
    summary = run(
        source_path,
        output_path,
        audit_path,
        target_brand,
        city,
        manual_activity_path,
        output_format,
        fmcg_net_margin_floor_mode,
        beijing_activity_path,
    )
    summary_path.write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(json.dumps(summary, ensure_ascii=False))


if __name__ == "__main__":
    main()
