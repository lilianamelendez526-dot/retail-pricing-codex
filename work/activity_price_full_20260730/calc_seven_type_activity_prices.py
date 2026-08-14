#!/usr/bin/env python3
"""Execute the seven-type multi-competitor pricing prompt."""

from __future__ import annotations

import importlib
import math
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd

import calc_full_activity_prices as legacy
import calc_full_activity_prices_final as previous


SINGLE_RULE_DIR = Path(__file__).resolve().parents[1] / "retail_full_calc"
if str(SINGLE_RULE_DIR) not in sys.path:
    sys.path.insert(0, str(SINGLE_RULE_DIR))
single_rules = importlib.import_module("build_retail_data")


PROMPT_VERSION = "2026-08-14-天津之眼两阶段相对竞争-净利率矩阵版"
COMPETITOR_STORES = legacy.COMPETITOR_STORES
TARGET_BRAND = legacy.TARGET_BRAND
MATCH_DETAIL_STORES = ("乐购达", "犀牛", "满佳喜", "松鼠", "小柴购")
# 耐用长尾使用独立上限，避免改动快消及旧任务兼容分支。
DURABLE_LONGTAIL_MAX_SUBSIDY_RATES = {
    "高容量SPU": 0.20,
    "中容量SPU": 0.20,
    "低容量SPU": 0.20,
}
DURABLE_LONGTAIL_MAX_SUBSIDY_RATE = 0.20
# 兼容旧分析代码读取的名称；该容量表只表示当前耐用规则。
LONGTAIL_MAX_SUBSIDY_RATES = DURABLE_LONGTAIL_MAX_SUBSIDY_RATES
# 快消及旧单竞对兼容分支继续保留原15%口径。
LONGTAIL_MAX_SUBSIDY_RATE = 0.15
DEFENSIVE_COMPETITION_STATES = {"竞对强领先", "竞对弱领先", "焦灼"}
SKU_COMPETITION_STATES = (
    "SKU竞对强领先",
    "SKU竞对弱领先",
    "SKU竞对焦灼",
    "SKU我方强领先",
    "SKU我方弱领先",
)
SKU_COMPETITOR_LEAD_STATES = set(SKU_COMPETITION_STATES[:3])
SKU_OWN_LEAD_STATES = set(SKU_COMPETITION_STATES[3:])
SKU_COMPETITION_STATE_ALIASES = {
    "SKU竞对焦灼强领先": "SKU竞对焦灼",
    "SKU竞对焦灼弱领先": "SKU竞对焦灼",
}

# 天津之眼验证口径：竞对领先池按两阶段相对排名和销量倍数筛选。
DURABLE_COMPETITOR_STRONG_TOP_SHARE = 0.10
DURABLE_COMPETITOR_STRONG_RATIO = 2.60
DURABLE_COMPETITOR_WEAK_TOP_SHARE_OF_REMAINDER = 0.20
DURABLE_COMPETITOR_WEAK_RATIO = 1.60
DURABLE_COMPETITOR_FOCUS_ACTIVITY_FACTOR = 0.97
DURABLE_OWN_STRONG_TOP_SHARE = 0.20

PRICE_BANDS = (
    ("0<我方售价<=3", 0.0, 3.0),
    ("3<我方售价<=5", 3.0, 5.0),
    ("5<我方售价<=10", 5.0, 10.0),
    ("10<我方售价<=20", 10.0, 20.0),
    ("20<我方售价<=30", 20.0, 30.0),
    ("30<我方售价<=50", 30.0, 50.0),
    ("我方售价>50", 50.0, None),
)

# 兜底版对快消和耐用分别执行对应净利率矩阵；不兜底版两类都跳过。
NET_MARGIN_FLOOR_ENABLED = True
# 仅供旧任务复跑兼容；网页版兜底版始终保持为 True。
DURABLE_NET_MARGIN_FLOOR_ENABLED = True

DURABLE_NET_MARGIN_FLOOR_RATES = {
    ("高容量SPU", "SPU引流商品组"): [-0.80, -0.50, -0.30, -0.25, -0.25, -0.20, 0.00],
    ("高容量SPU", "SPU常规商品组"): [-0.60, -0.40, -0.20, -0.15, -0.15, -0.10, 0.00],
    ("高容量SPU", "SPU长尾商品组"): [0.00, 0.00, 0.00, 0.00, 0.00, 0.00, 0.00],
    ("中容量SPU", "SPU引流商品组"): [-0.60, -0.40, -0.20, -0.15, -0.15, -0.10, 0.00],
    ("中容量SPU", "SPU常规商品组"): [-0.50, -0.30, -0.10, -0.05, -0.05, 0.00, 0.00],
    ("中容量SPU", "SPU长尾商品组"): [0.00, 0.00, 0.00, 0.00, 0.00, 0.00, 0.00],
    ("低容量SPU", "SPU引流商品组"): [0.00, 0.00, 0.00, 0.00, 0.00, 0.00, 0.00],
    ("低容量SPU", "SPU常规商品组"): [0.00, 0.00, 0.03, 0.03, 0.03, 0.03, 0.03],
    ("低容量SPU", "SPU长尾商品组"): [0.00, 0.03, 0.05, 0.05, 0.05, 0.05, 0.05],
}

FMCG_BEVERAGE_ALCOHOL_NET_MARGIN_FLOOR_RATES = {
    ("高容量SPU", "SPU引流商品组"): [None, -0.40, -0.20, -0.10, 0.00, 0.00, 0.00],
    ("高容量SPU", "SPU常规商品组"): [0.00, -0.25, -0.05, 0.00, 0.00, 0.00, 0.00],
    ("高容量SPU", "SPU长尾商品组"): [0.00, 0.00, 0.00, 0.00, 0.00, 0.00, 0.00],
    ("中容量SPU", "SPU引流商品组"): [None, -0.25, -0.05, 0.00, 0.00, 0.00, 0.00],
    ("中容量SPU", "SPU常规商品组"): [-0.30, 0.00, 0.05, 0.05, 0.05, 0.05, 0.05],
    ("中容量SPU", "SPU长尾商品组"): [-0.10, 0.05, 0.10, 0.10, 0.10, 0.10, 0.10],
    ("低容量SPU", "SPU引流商品组"): [-0.30, 0.00, 0.05, 0.05, 0.05, 0.05, 0.05],
    ("低容量SPU", "SPU常规商品组"): [-0.10, 0.05, 0.10, 0.10, 0.10, 0.10, 0.10],
    ("低容量SPU", "SPU长尾商品组"): [0.00, 0.10, 0.15, 0.15, 0.15, 0.15, 0.15],
}

FMCG_OTHER_NET_MARGIN_FLOOR_RATES = {
    ("高容量SPU", "SPU引流商品组"): [None, 0.00, 0.00, 0.00, 0.00, 0.00, 0.00],
    ("高容量SPU", "SPU常规商品组"): [0.00, 0.05, 0.05, 0.05, 0.05, 0.05, 0.05],
    ("高容量SPU", "SPU长尾商品组"): [0.00, 0.10, 0.10, 0.10, 0.10, 0.10, 0.10],
    ("中容量SPU", "SPU引流商品组"): [None, 0.00, 0.00, 0.00, 0.00, 0.00, 0.00],
    ("中容量SPU", "SPU常规商品组"): [0.05, 0.05, 0.05, 0.05, 0.05, 0.05, 0.05],
    ("中容量SPU", "SPU长尾商品组"): [0.10, 0.10, 0.10, 0.10, 0.10, 0.10, 0.10],
    ("低容量SPU", "SPU引流商品组"): [0.05, 0.05, 0.05, 0.05, 0.05, 0.05, 0.05],
    ("低容量SPU", "SPU常规商品组"): [0.10, 0.10, 0.10, 0.10, 0.10, 0.10, 0.10],
    ("低容量SPU", "SPU长尾商品组"): [0.15, 0.15, 0.15, 0.15, 0.15, 0.15, 0.15],
}

FMCG_BIG_CATEGORY_ALIASES = {"快消", "快消品", "快消食品"}
FMCG_BEVERAGE_ALCOHOL_LEVEL1_CATEGORIES = {"饮品", "酒类"}

# 旧低容量角色补贴率上限仍保持取消；净利率矩阵作为独立终审约束执行。
ROLE_SUBSIDY_CAP_RATES = {}

# 竞争类型仅决定基础对标动作，不再额外增加补贴率。
UNMATCHED_MARKET_ADDON_RATES = {}
SUBSIDY_ADDON_RATES = {}

# 类型2/6没有严格竞对SKU时，按商圈SPU市场模型直接计算。历史活动价仅用于
# 输出前后差异，绝不作为补贴率下限或活动价上限参与模型。
UNMATCHED_CAPACITY_STATE_ADDON_RATES = {
    ("高容量SPU", "竞对强领先"): 0.05,
    ("高容量SPU", "竞对弱领先"): 0.03,
    ("中容量SPU", "竞对强领先"): 0.03,
    ("中容量SPU", "竞对弱领先"): 0.01,
}
UNMATCHED_ROLE_OFFSET_RATES = {
    "SPU引流商品组": 0.00,
    "SPU常规商品组": -0.03,
    "SPU长尾商品组": -0.06,
}

# 耐用价格动作：a-f为售价带系数，g为“参考活动价-0.01元”，
# h为品类订单表按 R/O 直接扣减得到的我方原活动价。
DURABLE_PRICE_FACTOR_TABLE = {
    "a": [0.50, 0.70, 0.90, 0.90, 0.90, 0.92, 0.95],
    "b": [0.60, 0.80, 0.90, 0.90, 0.90, 0.92, 0.95],
    "c": [0.70, 0.88, 0.90, 0.90, 0.90, 0.92, 0.95],
    "d": [0.80, 0.90, 0.92, 0.92, 0.92, 0.95, 0.97],
    "e": [0.85, 0.92, 0.95, 0.95, 0.95, 0.95, 0.97],
    "f": [0.90, 0.95, 0.97, 0.97, 0.97, 0.97, 0.97],
}
DURABLE_SKU_STATE_FACTOR_KEYS = {
    "SKU竞对强领先": "a",
    "SKU竞对弱领先": "b",
    "SKU竞对焦灼": "焦灼97%",
    "SKU我方弱领先": "e",
    "SKU我方强领先": "f",
}

# 该矩阵只用于未匹配SKU；匹配SKU复用单竞对类型1/3/4/5核心定价动作。
DURABLE_CAPACITY_MATRIX_FACTOR_KEYS = {
    "高容量SPU": {
        ("竞对强领先", "SPU引流商品组"): "a",
        ("竞对强领先", "SPU常规商品组"): "b",
        ("竞对强领先", "SPU长尾商品组"): "f",
        ("竞对弱领先", "SPU引流商品组"): "b",
        ("竞对弱领先", "SPU常规商品组"): "c",
        ("竞对弱领先", "SPU长尾商品组"): "f",
        ("我方弱领先", "SPU引流商品组"): "h",
        ("我方弱领先", "SPU常规商品组"): "h",
        ("我方弱领先", "SPU长尾商品组"): "h",
        ("我方强领先", "SPU引流商品组"): "h",
        ("我方强领先", "SPU常规商品组"): "h",
        ("我方强领先", "SPU长尾商品组"): "h",
    },
    "中容量SPU": {
        ("竞对强领先", "SPU引流商品组"): "b",
        ("竞对强领先", "SPU常规商品组"): "c",
        ("竞对强领先", "SPU长尾商品组"): "f",
        ("竞对弱领先", "SPU引流商品组"): "c",
        ("竞对弱领先", "SPU常规商品组"): "d",
        ("竞对弱领先", "SPU长尾商品组"): "f",
        ("我方弱领先", "SPU引流商品组"): "h",
        ("我方弱领先", "SPU常规商品组"): "h",
        ("我方弱领先", "SPU长尾商品组"): "h",
        ("我方强领先", "SPU引流商品组"): "h",
        ("我方强领先", "SPU常规商品组"): "h",
        ("我方强领先", "SPU长尾商品组"): "h",
    },
    "低容量SPU": {
        ("竞对强领先", "SPU引流商品组"): "c",
        ("竞对强领先", "SPU常规商品组"): "d",
        ("竞对强领先", "SPU长尾商品组"): "f",
        ("竞对弱领先", "SPU引流商品组"): "d",
        ("竞对弱领先", "SPU常规商品组"): "e",
        ("竞对弱领先", "SPU长尾商品组"): "f",
        ("我方弱领先", "SPU引流商品组"): "h",
        ("我方弱领先", "SPU常规商品组"): "h",
        ("我方弱领先", "SPU长尾商品组"): "h",
        ("我方强领先", "SPU引流商品组"): "h",
        ("我方强领先", "SPU常规商品组"): "h",
        ("我方强领先", "SPU长尾商品组"): "h",
    },
}
DURABLE_72CELL_MATRIX_FACTOR_KEYS = {
    (capacity, state, role, "未匹配竞对"): factor_key
    for capacity, rows in DURABLE_CAPACITY_MATRIX_FACTOR_KEYS.items()
    for (state, role), factor_key in rows.items()
}
UNMATCHED_PRICE_BAND_OFFSET_RATES = {
    "0<我方售价<=3": 0.04,
    "3<我方售价<=5": 0.03,
    "5<我方售价<=10": 0.02,
    "10<我方售价<=20": 0.01,
    "20<我方售价<=30": 0.00,
    "30<我方售价<=50": -0.01,
    "我方售价>50": -0.02,
}
UNMATCHED_MAX_MODEL_SUBSIDY_RATE = 0.60


FACTOR_TABLE = {
    "机会轻档": [0.60, 0.85, 0.90, 0.90, 0.92, 0.92, 0.92],
    "机会重档": [0.70, 0.88, 0.92, 0.92, 0.95, 0.95, 0.95],
    "竞对强领先重档": [0.50, 0.50, 0.90, 0.90, 0.90, 0.92, 0.95],
    "竞对强领先中档": [0.50, 0.70, 0.90, 0.90, 0.90, 0.92, 0.95],
    "竞对弱领先重档": [0.60, 0.85, 0.90, 0.90, 0.90, 0.92, 0.95],
    "竞对弱领先中档": [0.70, 0.88, 0.90, 0.90, 0.90, 0.92, 0.95],
    "焦灼竞对领先>=10": [0.70, 0.88, 0.90, 0.90, 0.90, 0.92, 0.95],
    "焦灼竞对领先0~9": [0.80, 0.90, 0.92, 0.92, 0.92, 0.95, 0.97],
    "焦灼我方领先0~9": [0.85, 0.92, 0.95, 0.95, 0.95, 0.95, 0.97],
    "焦灼我方领先>=10": [0.90, 0.95, 0.95, 0.95, 0.95, 0.95, 0.97],
}

# 单竞对类型3使用独立价格系数，不复用类型1/4/5的强弱领先档位。
TYPE3_FACTOR_TABLE = [0.60, 0.85, 0.90, 0.90, 0.90, 0.92, 0.95]

def prepare_extended_data(sheets):
    """Reuse only the normalized workbook parsing layer from the prior engine."""
    return previous.prepare_extended_data(sheets)


def clean(value):
    return legacy.clean(value)


def valid_metrics(row):
    metrics = row.get("_metrics")
    if not metrics:
        return False
    try:
        sale = float(metrics.get("sale"))
        activity = float(metrics.get("activity"))
    except (TypeError, ValueError):
        return False
    return bool(
        math.isfinite(sale)
        and math.isfinite(activity)
        and sale > 0
        and 0 <= activity <= sale
    )


def unique_valid_competitor_rows(rows):
    """Return valid competitor members once, keyed by normalized competitor SKU."""
    result = []
    seen = set()
    for index, row in enumerate(rows or []):
        if not valid_metrics(row):
            continue
        sku = clean(
            row.get("_sku")
            or row.get("商品编码")
            or row.get("sku_id")
            or row.get("SKU")
        )
        # Normalized competitor inputs should always have _sku. Keep anonymous
        # members distinct rather than accidentally merging real specifications.
        key = ("sku", sku) if sku else ("anonymous_row", index)
        if key in seen:
            continue
        seen.add(key)
        result.append(row)
    return result


def competitor_group_totals(rows):
    """Aggregate raw member sales once for strict multi-spec group comparison."""
    unique_rows = unique_valid_competitor_rows(rows)
    sales = sum(row["_metrics"]["sales"] for row in unique_rows)
    trade = sum(
        row["_metrics"]["sale"] * row["_metrics"]["sales"]
        for row in unique_rows
    )
    return unique_rows, sales, trade


def group_is_multispec(rows, group_row=None, own=False):
    valid = [row for row in rows if valid_metrics(row)]
    declared = clean(
        (group_row or {}).get("商品组类型")
        or (group_row or {}).get("多规格商品类型")
        or (group_row or {}).get("是否多规格")
    )
    if declared:
        if "多规格" in declared or declared in {"是", "1"}:
            return True
        if "单规格" in declared or declared in {"否", "0"}:
            return False
    if own and any(row.get("_sku_role") in {"锚定品", "非锚定品"} for row in valid):
        return True
    return len(valid) >= 2


def same_price_group(rows, own=False):
    key = "我方售价" if own else "售价"
    prices = {
        round(legacy.num(row.get(key)), 6)
        for row in rows
        if legacy.num(row.get(key)) is not None and legacy.num(row.get(key)) > 0
    }
    return len(prices) == 1


def competition_state(own_sales, competitor_sales):
    own_sales = max(legacy.safe_num(own_sales), 0.0)
    competitor_sales = max(legacy.safe_num(competitor_sales), 0.0)
    difference = competitor_sales - own_sales
    if abs(difference) < 20:
        return "焦灼"
    if difference >= 20:
        multiple = competitor_sales / max(own_sales, 1.0)
        return "竞对强领先" if multiple >= 2 else "竞对弱领先"
    multiple = own_sales / max(competitor_sales, 1.0)
    return "我方强领先" if multiple >= 2 else "我方弱领先"


def normalize_competition_state(value):
    text = clean(value) or ""
    for label in (
        "竞对强领先",
        "竞对弱领先",
        "我方强领先",
        "我方弱领先",
        "焦灼",
    ):
        if label in text:
            return label
    return None


def normalize_sku_competition_state(value):
    text = clean(value) or ""
    text = SKU_COMPETITION_STATE_ALIASES.get(text, text)
    return text if text in SKU_COMPETITION_STATES else None


def assign_sku_competition_states(records):
    """Assign Tianjin-Eye relative states by product group and inherit to SKUs."""
    for record in records:
        record["_sku_competition_state"] = None
        record["_sku_competition_direction"] = None
        record["_sku_competition_rank"] = None
        record["_sku_competition_pool_size"] = None
        record["_sku_competition_percentile"] = None
        record["_sku_competition_sales_ratio"] = None
        record["_sku_competition_stage_rank"] = None
        record["_sku_competition_stage_pool_size"] = None
        record["_sku_competition_candidate_scope"] = None
        record["_sku_competition_unit"] = None
        record["_sku_competition_group"] = None
        record["_sku_own_competition_sales"] = None
        record["_sku_competitor_sales"] = None
        record["_sku_competitor_lead_sales"] = None
        record["_sku_own_lead_sales"] = None

    eligible = [
        record
        for record in records
        if record.get("_eligible")
        and record.get("_big_category") == "耐用"
        and record.get("_type_no") in {1, 3, 4, 5}
        and record.get("_selected_competitor") is not None
        and valid_metrics(record.get("_selected_competitor"))
    ]
    records_by_group = defaultdict(list)
    for record in eligible:
        group_key = clean(record.get("_group")) or clean(record.get("_sku"))
        records_by_group[group_key].append(record)

    competitor_pool = []
    own_pool = []
    for group_key, group_records in records_by_group.items():
        own_sales = max(
            (legacy.safe_num(record.get("_group_sales")) for record in group_records),
            default=0.0,
        )
        competitor_sales = max(
            (
                legacy.safe_num(record.get("_competitor_group_sales"))
                for record in group_records
            ),
            default=0.0,
        )
        competitor_lead = competitor_sales - own_sales
        group_item = {
            "group": group_key,
            "records": group_records,
            "own_sales": own_sales,
            "competitor_sales": competitor_sales,
            "competitor_lead": max(competitor_lead, 0.0),
            "own_lead": max(-competitor_lead, 0.0),
            "sales_ratio": (
                competitor_sales / own_sales
                if own_sales > 0
                else math.inf
                if competitor_sales > 0
                else 1.0
            ),
        }
        if competitor_lead >= 0:
            competitor_pool.append(group_item)
        else:
            own_pool.append(group_item)

    competitor_pool.sort(
        key=lambda item: (
            -item["competitor_lead"],
            -item["competitor_sales"],
            item["own_sales"],
            item["group"],
        )
    )
    own_pool.sort(
        key=lambda item: (
            -item["own_lead"],
            -item["own_sales"],
            item["competitor_sales"],
            item["group"],
        )
    )

    competitor_count = len(competitor_pool)
    overall_ranks = {
        item["group"]: rank
        for rank, item in enumerate(competitor_pool, start=1)
    }
    strong_candidate_count = math.ceil(
        competitor_count * DURABLE_COMPETITOR_STRONG_TOP_SHARE
    )
    strong_groups = {
        item["group"]
        for rank, item in enumerate(competitor_pool, start=1)
        if rank <= strong_candidate_count
        and item["sales_ratio"] >= DURABLE_COMPETITOR_STRONG_RATIO
    }
    remaining_pool = [
        item for item in competitor_pool if item["group"] not in strong_groups
    ]
    weak_candidate_count = math.ceil(
        len(remaining_pool) * DURABLE_COMPETITOR_WEAK_TOP_SHARE_OF_REMAINDER
    )
    weak_groups = {
        item["group"]
        for rank, item in enumerate(remaining_pool, start=1)
        if rank <= weak_candidate_count
        and item["sales_ratio"] >= DURABLE_COMPETITOR_WEAK_RATIO
    }
    remaining_ranks = {
        item["group"]: rank
        for rank, item in enumerate(remaining_pool, start=1)
    }
    for item in competitor_pool:
        rank = overall_ranks[item["group"]]
        if item["group"] in strong_groups:
            state = "SKU竞对强领先"
            stage_rank = rank
            stage_pool_size = competitor_count
            candidate_scope = "竞对强领先候选池"
        elif item["group"] in weak_groups:
            state = "SKU竞对弱领先"
            stage_rank = remaining_ranks[item["group"]]
            stage_pool_size = len(remaining_pool)
            candidate_scope = "竞对弱领先候选池"
        else:
            state = "SKU竞对焦灼"
            stage_rank = remaining_ranks[item["group"]]
            stage_pool_size = len(remaining_pool)
            candidate_scope = "竞对焦灼剩余池"
        for record in item["records"]:
            record["_sku_competition_state"] = state
            record["_sku_competition_direction"] = "竞对领先"
            record["_sku_competition_rank"] = rank
            record["_sku_competition_pool_size"] = competitor_count
            record["_sku_competition_percentile"] = rank / competitor_count
            record["_sku_competition_sales_ratio"] = item["sales_ratio"]
            record["_sku_competition_stage_rank"] = stage_rank
            record["_sku_competition_stage_pool_size"] = stage_pool_size
            record["_sku_competition_candidate_scope"] = candidate_scope
            record["_sku_competition_unit"] = "我方商品组"
            record["_sku_competition_group"] = item["group"]
            record["_sku_own_competition_sales"] = item["own_sales"]
            record["_sku_competitor_sales"] = item["competitor_sales"]
            record["_sku_competitor_lead_sales"] = item["competitor_lead"]
            record["_sku_own_lead_sales"] = item["own_lead"]

    own_count = len(own_pool)
    own_top_20 = math.ceil(own_count * DURABLE_OWN_STRONG_TOP_SHARE)
    for rank, item in enumerate(own_pool, start=1):
        state = "SKU我方强领先" if rank <= own_top_20 else "SKU我方弱领先"
        for record in item["records"]:
            record["_sku_competition_state"] = state
            record["_sku_competition_direction"] = "我方领先"
            record["_sku_competition_rank"] = rank
            record["_sku_competition_pool_size"] = own_count
            record["_sku_competition_percentile"] = rank / own_count
            record["_sku_competition_sales_ratio"] = (
                item["competitor_sales"] / item["own_sales"]
                if item["own_sales"] > 0
                else 1.0
            )
            record["_sku_competition_stage_rank"] = rank
            record["_sku_competition_stage_pool_size"] = own_count
            record["_sku_competition_candidate_scope"] = "我方领先池"
            record["_sku_competition_unit"] = "我方商品组"
            record["_sku_competition_group"] = item["group"]
            record["_sku_own_competition_sales"] = item["own_sales"]
            record["_sku_competitor_sales"] = item["competitor_sales"]
            record["_sku_competitor_lead_sales"] = item["competitor_lead"]
            record["_sku_own_lead_sales"] = item["own_lead"]

    counts = Counter(
        record.get("_sku_competition_state")
        for record in eligible
        if record.get("_sku_competition_state")
    )
    return {
        "durable_matched_sku_competition_count": len(eligible),
        "durable_matched_product_group_competition_count": len(records_by_group),
        "durable_competitor_lead_product_group_count": competitor_count,
        "durable_own_lead_product_group_count": own_count,
        "durable_competitor_lead_sku_count": sum(
            len(item["records"]) for item in competitor_pool
        ),
        "durable_own_lead_sku_count": sum(
            len(item["records"]) for item in own_pool
        ),
        "sku_competition_state_counts": dict(counts),
        "product_group_competition_state_counts": dict(
            Counter(
                item["records"][0].get("_sku_competition_state")
                for item in competitor_pool + own_pool
            )
        ),
    }


def factor_band(price):
    if price is None or price <= 0:
        return None
    if price <= 3:
        return 0
    if price <= 5:
        return 1
    if price <= 10:
        return 2
    if price <= 20:
        return 3
    if price <= 30:
        return 4
    if price <= 50:
        return 5
    return 6


def select_factor(state, own_price, own_sales, competitor_sales):
    idx = factor_band(own_price)
    if idx is None:
        return None, ""
    competitor_lead = legacy.safe_num(competitor_sales) - legacy.safe_num(own_sales)
    gap = abs(competitor_lead)
    if state == "竞对强领先":
        key = "竞对强领先重档" if gap >= 50 else "竞对强领先中档"
    elif state == "竞对弱领先":
        key = "竞对弱领先重档" if gap >= 50 else "竞对弱领先中档"
    elif state == "焦灼":
        if competitor_lead >= 10:
            key = "焦灼竞对领先>=10"
        elif competitor_lead >= 0:
            key = "焦灼竞对领先0~9"
        elif competitor_lead > -10:
            key = "焦灼我方领先0~9"
        else:
            key = "焦灼我方领先>=10"
    else:
        return None, ""
    return FACTOR_TABLE[key][idx], key


def select_type3_factor(own_price):
    idx = factor_band(own_price)
    if idx is None:
        return None
    return TYPE3_FACTOR_TABLE[idx]


def convert_reference_target(
    own_price,
    competitor_price,
    competitor_activity,
    reference_target,
    conversion_type,
    own_original_activity=None,
    combine=None,
):
    if (
        own_price is None
        or own_price <= 0
        or competitor_price is None
        or competitor_price <= 0
        or competitor_activity is None
        or reference_target is None
    ):
        return None
    reference_target = max(reference_target, 0.01)
    competitor_action_rate = 1 - reference_target / competitor_price
    own_original_rate = None
    candidate = reference_target
    if combine and own_original_activity is not None:
        own_original_rate = 1 - own_original_activity / own_price
        if combine == "max_price":
            candidate = max(own_original_activity, reference_target)
        elif combine == "min_price":
            candidate = min(own_original_activity, reference_target)
        else:
            raise ValueError(f"未知绝对活动价组合方式：{combine}")
    target_rate = 1 - candidate / own_price
    competitor_rate = 1 - competitor_activity / competitor_price
    return {
        "reference_target": reference_target,
        "target_rate": target_rate,
        "competitor_rate": competitor_rate,
        "increment": target_rate - competitor_rate,
        "candidate": candidate,
        "conversion_type": f"绝对活动价/{conversion_type}",
        "competitor_action_rate": competitor_action_rate,
        "own_original_rate": own_original_rate,
        "combine": combine,
    }


def convert_factor(own_price, competitor_price, competitor_activity, factor):
    if factor is None:
        return None
    return convert_reference_target(
        own_price,
        competitor_price,
        competitor_activity,
        competitor_activity * factor,
        "活动价系数",
    )


def convert_competitor_action(
    own_price,
    competitor_price,
    competitor_activity,
    *,
    reduction=0.0,
    own_original_activity=None,
    combine=None,
):
    """Apply the competitor activity-price action as an absolute amount."""
    reference_target = max(competitor_activity - reduction, 0.01)
    return convert_reference_target(
        own_price,
        competitor_price,
        competitor_activity,
        reference_target,
        "竞对价格动作",
        own_original_activity=own_original_activity,
        combine=combine,
    )


def max_own_competitor_price_action(
    own_price,
    own_original_activity,
    competitor_price,
    competitor_activity,
):
    """Keep the higher absolute price between own original and competitor."""
    return convert_reference_target(
        own_price,
        competitor_price,
        competitor_activity,
        competitor_activity,
        "我方原活动价与竞对活动价取高",
        own_original_activity=own_original_activity,
        combine="max_price",
    )


def own_rate_action(own_price, competitor_price, competitor_activity, target_rate):
    """Build a traceable candidate from a target rate on the own-price basis."""
    competitor_rate = 1 - competitor_activity / competitor_price
    return {
        "reference_target": competitor_activity,
        "target_rate": target_rate,
        "competitor_rate": competitor_rate,
        "increment": target_rate - competitor_rate,
        "candidate": own_price * (1 - target_rate),
        "conversion_type": "我方售价口径目标补贴率",
        "competitor_action_rate": competitor_rate,
        "own_original_rate": None,
        "combine": None,
    }


def is_confirmed_direct_match(record):
    if record.get("_has_confirmed_sku_link"):
        return True
    basis = clean(record.get("_link_basis"))
    return bool(basis and ("UPC" in basis or "继承" in basis or "唯一" in basis))


def subsidy_floor(record, target_rate, competitor_rate=None):
    role = legacy.normalize_role(record.get("_role"))
    if role != "SPU引流商品组":
        return target_rate, None, "非引流商品组不适用"
    if (
        record.get("_competition_state") in DEFENSIVE_COMPETITION_STATES
        and competitor_rate is not None
    ):
        return (
            max(target_rate or 0.0, competitor_rate),
            competitor_rate,
            "竞对领先或焦灼时不低于匹配竞对SKU补贴率；15%统一底线已取消",
        )
    return target_rate, None, "引流商品组15%统一底线已全类型取消"


def normalize_sales_tier(value):
    text = clean(value) or ""
    if "高销量" in text or "高容量" in text:
        return "高容量SPU"
    if "中销量" in text or "中容量" in text:
        return "中容量SPU"
    if "低销量" in text or "低容量" in text:
        return "低容量SPU"
    return text or None


VALID_SINGLE_PRIMARY_LABELS = {"门店引流", "门店常规", "门店长尾"}


def classify_single_primary_label(city_label, own_sales, competitor_sales=None):
    """Apply the single-competitor primary-label thresholds without orders."""
    city_label = clean(city_label) or ""
    own_sales = max(legacy.safe_num(own_sales), 0.0)
    competitor_sales = max(legacy.safe_num(competitor_sales), 0.0)
    if "引流" in city_label:
        return "门店引流"
    if city_label != "城市常规":
        return "门店长尾"
    if competitor_sales >= 20 or own_sales >= 20:
        return "门店引流"
    if competitor_sales >= 5 or own_sales >= 5:
        return "门店常规"
    return "门店长尾"


def resolved_single_primary_label(record):
    """Return the exact single-engine label, falling back to unmatched logic."""
    single_result = record.get("_single_rule_result") or {}
    label = clean(single_result.get("门店一级标签"))
    if label in VALID_SINGLE_PRIMARY_LABELS:
        return label
    label = clean(record.get("_single_primary_label"))
    if label in VALID_SINGLE_PRIMARY_LABELS:
        return label
    source = record.get("_source") or {}
    return classify_single_primary_label(
        source.get("城市一级标签"),
        record.get("_own_sku_sales"),
    )


def resolved_single_secondary_label(record):
    """Return the single-engine secondary label for matched and unmatched rows."""
    single_result = record.get("_single_rule_result") or {}
    label = clean(single_result.get("门店二级标签"))
    if label:
        return label
    primary_label = resolved_single_primary_label(record)
    if primary_label == "门店引流":
        return (
            "我方独有高销"
            if legacy.safe_num(record.get("_own_sku_sales")) >= 20
            else "我方独有机会"
        )
    if primary_label == "门店常规":
        return "我方独有高价低销"
    if primary_label == "门店长尾":
        return "我方独有长尾"
    return ""


def single_primary_rule_description(record):
    single_result = record.get("_single_rule_result") or {}
    detail = clean(single_result.get("门店一级标签判断规则"))
    if detail:
        return f"{detail}；多竞对适配明确不使用订单量"
    source = record.get("_source") or {}
    city_label = clean(source.get("城市一级标签")) or "空值"
    own_sales = legacy.safe_num(record.get("_own_sku_sales"))
    return (
        f"城市一级标签={city_label}；未匹配竞对销量按0处理；"
        f"我方SKU销量={own_sales:.2f}；按20/5销量门槛判定；不使用订单量"
    )


def normalize_margin_tier(value):
    text = clean(value) or ""
    if "极低" in text or "极负" in text:
        return "极低净利率"
    if "负" in text:
        return "负净利率"
    if "低" in text:
        return "低净利率"
    if "中" in text:
        return "中净利率"
    if "高" in text:
        return "高净利率"
    return text or None


def price_band_label(sale):
    if sale is None or sale <= 0:
        return None
    for label, lower, upper in PRICE_BANDS:
        if upper is None:
            if sale > lower:
                return label
            continue
        if sale > lower and sale <= upper:
            return label
    return None


def matrix_rate(matrix, tier, role, sale):
    band = price_band_label(sale)
    if not band:
        return None, None
    values = matrix.get((tier, role))
    if not values:
        return None, band
    for index, (label, _, _) in enumerate(PRICE_BANDS):
        if label == band:
            return values[index], band
    return None, band


def subsidy_addon(record, action_target_rate):
    if action_target_rate is None:
        return 0.0, action_target_rate, "规则动作目标补贴率缺失"
    adjusted = min(max(action_target_rate, 0.0), 1.0)
    return 0.0, adjusted, "竞争类型补贴率加码已取消，直接采用规则动作目标补贴率"


def net_margin_floor_matrix(record, capacity):
    if not NET_MARGIN_FLOOR_ENABLED:
        return None, "本次选择净利率不兜底版，未计算净利率底线价或补贴率上限"
    if capacity not in {"高容量SPU", "中容量SPU", "低容量SPU"}:
        return None, f"SPU容量层级={capacity or '空值'}，净利率兜底范围无法确认"
    big_category = clean(record.get("_big_category"))
    level1 = clean(record.get("_level1"))
    if big_category == "耐用":
        if not DURABLE_NET_MARGIN_FLOOR_ENABLED:
            return None, "旧口径复跑：大类=耐用，不执行净利率兜底"
        return (
            DURABLE_NET_MARGIN_FLOOR_RATES,
            f"{capacity}且大类=耐用，命中耐用净利率兜底矩阵",
        )
    if big_category in FMCG_BIG_CATEGORY_ALIASES:
        if level1 in FMCG_BEVERAGE_ALCOHOL_LEVEL1_CATEGORIES:
            return (
                FMCG_BEVERAGE_ALCOHOL_NET_MARGIN_FLOOR_RATES,
                f"{capacity}且大类=快消、一级分类={level1}，命中饮品/酒类净利率兜底矩阵",
            )
        return (
            FMCG_OTHER_NET_MARGIN_FLOOR_RATES,
            f"{capacity}且大类=快消、一级分类={level1 or '空值'}，命中其他快消净利率兜底矩阵",
        )
    return (
        None,
        f"大类={big_category or '空值'}未归入耐用或快消，净利率兜底不适用",
    )


def single_unmatched_floor_context(record):
    """Map type 2/6 rows to the original single-competitor floor tables."""
    if not NET_MARGIN_FLOOR_ENABLED:
        return None, False, "本次选择净利率不兜底版，未计算单竞对净利率底线", ""
    sale = record.get("_sale")
    primary_label = resolved_single_primary_label(record)
    single_band = single_rules.price_band(sale)
    if primary_label not in VALID_SINGLE_PRIMARY_LABELS or not single_band:
        return None, False, "缺少门店一级标签或售价带，单竞对净利率底线不适用", ""

    if primary_label == "门店引流":
        own_sales = legacy.safe_num(record.get("_own_sku_sales"))
        secondary = "我方独有高销" if own_sales >= 20 else "我方独有机会"
        rate = single_rules.traffic_bottom_rate(secondary, sale)
        return (
            rate,
            rate is not None,
            f"类型2/6按单竞对城市标签与销量门槛判为门店引流/{secondary}/{single_band}兜底",
            f"门店引流/{secondary}/{single_band}",
        )
    if primary_label == "门店常规":
        secondary = "我方独有高价低销"
        rate = single_rules.bottom_rate(secondary, sale)
        return (
            rate,
            rate is not None,
            f"类型2/6按单竞对城市标签与销量门槛判为门店常规/我方独有/{single_band}兜底",
            f"门店常规/我方独有/{single_band}",
        )
    if primary_label == "门店长尾":
        secondary = "我方独有长尾"
        rate = single_rules.longtail_bottom_rate(secondary, sale)
        return (
            rate,
            rate is not None,
            f"类型2/6按单竞对城市标签与销量门槛判为门店长尾/{secondary}/{single_band}兜底",
            f"门店长尾/{secondary}/{single_band}",
        )
    return None, False, f"门店一级标签={primary_label}未映射单竞对净利率底线", ""


def pricing_risk(record):
    sale = record.get("_sale")
    cost = record.get("_cost")
    fee_rate = record.get("_fee_rate")
    capacity = normalize_sales_tier(record.get("_capacity"))
    role = legacy.normalize_role(record.get("_role"))
    band = price_band_label(sale)
    use_single_floor = bool(record.get("_use_single_competitor_floor"))
    if use_single_floor:
        (
            min_net_margin,
            floor_scope_applies,
            net_scope_reason,
            floor_key,
        ) = single_unmatched_floor_context(record)
    else:
        net_floor_matrix, net_scope_reason = net_margin_floor_matrix(
            record,
            capacity,
        )
        min_net_margin, _ = (
            matrix_rate(net_floor_matrix, capacity, role, sale)
            if net_floor_matrix is not None
            else (None, band)
        )
        floor_scope_applies = net_floor_matrix is not None
        floor_key = f"{capacity}/{role}/{band}"
    role_cap, _ = matrix_rate(ROLE_SUBSIDY_CAP_RATES, capacity, role, sale)
    gross_margin = (
        (sale - cost) / sale
        if cost is not None and sale is not None and sale > 0
        else None
    )
    floor_price = None
    net_cap = None
    net_reason = ""
    if not floor_scope_applies:
        net_reason = net_scope_reason
    elif (not use_single_floor and not role) or not band:
        net_reason = (
            "缺少售价带，单竞对门店角色净利率底线不适用"
            if use_single_floor
            else "缺少商品组角色/SPU容量层级/售价带，净利率底线不适用"
        )
    elif min_net_margin is None:
        net_reason = f"净利率底线未配置{floor_key}"
    elif cost is None:
        net_reason = "缺少我方进价，净利率底线不适用"
    elif fee_rate is None:
        net_reason = "缺少综合费率，净利率底线不适用"
    else:
        floor_price = cost + sale * (fee_rate + min_net_margin)
        raw_cap = 1 - floor_price / sale
        net_cap = min(max(raw_cap, 0.0), 1.0)
        if raw_cap < 0:
            net_reason = (
                f"{net_scope_reason}；净利率底线命中{floor_key}={min_net_margin:.0%}；"
                f"底线价{floor_price:.4f}高于售价{sale:.2f}，按售价封顶"
            )
        elif raw_cap > 1:
            net_reason = (
                f"{net_scope_reason}；净利率底线命中{floor_key}={min_net_margin:.0%}；"
                "可承受补贴率超过100%，按100%处理"
            )
        else:
            net_reason = (
                f"{net_scope_reason}；净利率底线命中{floor_key}={min_net_margin:.0%}；"
                f"净利率底线价={floor_price:.4f}，补贴率上限={net_cap:.2%}"
            )
    role_reason = (
        f"角色补贴率上限命中{capacity}/{role}/{band}={role_cap:.0%}"
        if role_cap is not None and capacity and role and band
        else (
            f"角色补贴率上限矩阵未配置{capacity}/{role}/{band}"
            if capacity and role and band
            else "缺少商品组角色/SPU容量层级/售价带，角色补贴率上限不适用"
        )
    )
    return {
        "min_net_margin": min_net_margin,
        "role_cap": role_cap,
        "gross_margin": gross_margin,
        "net_cap": net_cap,
        "floor_price": floor_price,
        "status": net_reason,
        "scope_status": net_scope_reason,
        "scope_applies": floor_scope_applies,
        "role_cap_status": role_reason,
        "price_band": band,
    }


def longtail_ceiling_context(
    record,
    competitor_sales=None,
    has_competitor_match=False,
):
    primary_label = resolved_single_primary_label(record)
    if primary_label != "门店长尾":
        return False, None, "单竞对门店一级标签非门店长尾，不适用长尾上限"

    is_durable = clean(record.get("_big_category")) == "耐用"
    ceiling = (
        DURABLE_LONGTAIL_MAX_SUBSIDY_RATE
        if is_durable
        else LONGTAIL_MAX_SUBSIDY_RATE
    )
    scope = "耐用" if is_durable else "快消/兼容"

    return (
        True,
        ceiling,
        f"触发{scope}门店长尾补贴率上限{ceiling:.0%}，不依赖SPU容量",
    )


def subsidy_ceiling(
    record,
    target_rate,
    competitor_sales=None,
    has_competitor_match=False,
):
    applies, ceiling, reason = longtail_ceiling_context(
        record,
        competitor_sales=competitor_sales,
        has_competitor_match=has_competitor_match,
    )
    if not applies or ceiling is None:
        return target_rate, None, reason
    return min(target_rate or 0.0, ceiling), ceiling, reason


def effective_rate_ceiling(record, risk, competitor_sales=None, has_competitor_match=False):
    adjusted_target, longtail_cap, longtail_reason = subsidy_ceiling(
        record,
        1.0 if record.get("_sale") else None,
        competitor_sales=competitor_sales,
        has_competitor_match=has_competitor_match,
    )
    del adjusted_target
    candidates = []
    if risk.get("net_cap") is not None:
        candidates.append(("净利率补贴率上限", risk["net_cap"], risk["status"]))
    if risk.get("role_cap") is not None:
        candidates.append(("角色补贴率上限", risk["role_cap"], risk["role_cap_status"]))
    if longtail_cap is not None:
        candidates.append(("长尾分层补贴率上限", longtail_cap, longtail_reason))
    if not candidates:
        return None, "当前SKU未命中已配置的净利率或其他补贴率上限"
    cap_name, cap_value, _ = min(candidates, key=lambda item: item[1])
    reason = "；".join(
        f"{name}={value:.2%}（{detail}）"
        for name, value, detail in candidates
    )
    return cap_value, f"{reason}；最终采用最严格上限={cap_name}"


def round_price_with_rate_bounds(value, sale, rate_floor=None, rate_ceiling=None):
    price = round_price(value, sale)
    if price is None:
        return price
    if rate_floor is not None:
        max_price = sale * (1 - rate_floor)
        floor_safe_price = math.floor(max_price * 100 + 1e-9) / 100
        price = min(price, floor_safe_price)
    if rate_ceiling is not None:
        min_price = sale * (1 - rate_ceiling)
        ceiling_safe_price = math.ceil(min_price * 100 - 1e-9) / 100
        price = max(price, ceiling_safe_price)
    return max(0.01, min(price, sale))


def round_price_with_rate_floor(value, sale, rate_floor=None):
    return round_price_with_rate_bounds(value, sale, rate_floor=rate_floor)


def round_price(value, sale):
    if value is None or sale is None or sale <= 0:
        return None
    bounded = min(max(value, 0.01), sale)
    return round(math.ceil(bounded * 100 - 1e-9) / 100, 2)


EXPLOSIVE_LIMIT = 90
EXPLOSIVE_MAX_PRICE = 3.0
EXPLOSIVE_RATIO = 0.30
EXPLOSIVE_CAPACITY_ORDER = {"高容量SPU": 0, "中容量SPU": 1}
EXPLOSIVE_COMPETITION_ORDER = {
    "我方强领先": 0,
    "我方弱领先": 1,
    "竞对强领先": 2,
    "竞对弱领先": 3,
}
EXPLOSIVE_MARGIN_ORDER = {
    "高净利率": 0,
    "中净利率": 1,
    "低净利率": 2,
    "负净利率": 3,
    "极低净利率": 4,
}


def is_explosive_price(price, sale):
    return bool(
        price is not None
        and sale is not None
        and sale > 0
        and price / sale < EXPLOSIVE_RATIO
    )


def strict_non_explosive_price(sale):
    """Return the first cent price greater than or equal to 30% of list price."""
    if sale is None or sale <= 0:
        return None
    threshold_cents = math.ceil(sale * EXPLOSIVE_RATIO * 100 - 1e-9)
    return round(min(sale, max(0.01, threshold_cents / 100)), 2)


def explosive_candidate_reason(record):
    if not record.get("_target") or not record.get("_online"):
        return "非目标品牌或未上线商品"
    if record.get("_big_category") == "快消":
        return "大类=快消，不允许成为爆品"
    sale = record.get("_sale")
    if sale is None or sale <= 0 or sale > EXPLOSIVE_MAX_PRICE:
        return "仅我方售价不高于3元的商品可成为爆品"
    capacity = normalize_sales_tier(record.get("_capacity"))
    if capacity not in EXPLOSIVE_CAPACITY_ORDER:
        return "仅高容量SPU和中容量SPU参与爆品选择"
    role = clean(record.get("_role")) or ""
    if "引流" not in role and "常规" not in role:
        return "仅SPU引流商品组或SPU常规商品组参与爆品选择"
    if record.get("_own_multi") and record.get("_sku_role") != "锚定品":
        return "多规格商品仅锚定品可成为爆品"
    return "符合爆品候选条件"


def explosive_sort_key(record):
    capacity = normalize_sales_tier(record.get("_capacity"))
    competition = normalize_competition_state(record.get("_gap"))
    margin = normalize_margin_tier(record.get("_margin"))
    numeric_margin = record.get("_spu_net_margin")
    numeric_margin = numeric_margin if numeric_margin is not None else -math.inf
    trade = legacy.safe_num(
        record.get("_source", {}).get("交易额")
        or record.get("_source", {}).get("我方交易额")
    )
    return (
        EXPLOSIVE_CAPACITY_ORDER.get(capacity, 999),
        EXPLOSIVE_COMPETITION_ORDER.get(competition, 999),
        EXPLOSIVE_MARGIN_ORDER.get(margin, 999),
        -numeric_margin,
        -legacy.safe_num(record.get("_own_sku_sales")),
        -trade,
        clean(record.get("_sku")),
    )


def strict_explosive_price(sale):
    """Return the highest cent price that is still strictly below 30%."""
    if sale is None or sale <= 0:
        return None
    threshold_cents = math.ceil(sale * EXPLOSIVE_RATIO * 100 - 1e-9) - 1
    price = round(max(0.01, threshold_cents / 100), 2)
    return price if price / sale < EXPLOSIVE_RATIO - 1e-12 else None


def apply_explosive_selection(records, limit=EXPLOSIVE_LIMIT):
    """Keep at most ``limit`` naturally priced explosive items and recover the rest."""
    durable_scope = [
        record
        for record in records
        if record.get("_target")
        and record.get("_online")
        and record.get("_big_category") == "耐用"
    ]
    durable_scope_ids = {id(record) for record in durable_scope}
    original_explosives = [
        record
        for record in durable_scope
        if is_explosive_price(
            record.get("_result", {}).get("系统活动价"),
            record.get("_sale"),
        )
    ]
    original_explosive_ids = {id(record) for record in original_explosives}
    candidates = []
    for record in records:
        reason = explosive_candidate_reason(record)
        naturally_explosive = id(record) in original_explosive_ids
        if reason == "符合爆品候选条件" and not naturally_explosive:
            reason = "爆品规则前活动价未严格低于3折，不进入候选池"
        record["_explosive_candidate_reason"] = reason
        if reason == "符合爆品候选条件" and naturally_explosive:
            candidates.append(record)
    candidates.sort(key=explosive_sort_key)

    ranked_candidates = []
    seen_multi_groups = set()
    for record in candidates:
        if record.get("_own_multi"):
            group = clean(record.get("_group"))
            if group in seen_multi_groups:
                record["_explosive_candidate_reason"] = "同一多规格商品组已有更高优先级锚定品"
                continue
            seen_multi_groups.add(group)
        ranked_candidates.append(record)

    selected = ranked_candidates[: max(int(limit), 0)]
    selected_ids = {id(record) for record in selected}
    ranks = {id(record): rank for rank, record in enumerate(ranked_candidates, start=1)}

    for record in records:
        result = record.get("_result", {})
        sale = record.get("_sale")
        old_price = result.get("系统活动价")
        if id(record) not in durable_scope_ids:
            result["是否原爆品"] = "否"
            result["爆品候选原因"] = explosive_candidate_reason(record)
            result["爆品选择排名"] = None
            result["爆品回收前系统活动价"] = old_price
            result["爆品选择结果"] = "不适用"
            continue
        result["是否原爆品"] = "是" if id(record) in original_explosive_ids else "否"
        result["爆品候选原因"] = record.get("_explosive_candidate_reason", "非原爆品")
        result["爆品选择排名"] = ranks.get(id(record))
        result["爆品回收前系统活动价"] = old_price

        if id(record) in selected_ids:
            result["爆品绕过净利率兜底"] = "否"
            result["爆品选择结果"] = "入选耐用爆品"
            result["活动价测算详细逻辑"] = clean(result.get("活动价测算详细逻辑")) + (
                f"；耐用爆品筛选=入选，排名={ranks[id(record)]}/{len(ranked_candidates)}，"
                "爆品规则前活动价已严格低于3折，保留正常定价结果，不额外降价。"
            )
            continue

        if id(record) not in original_explosive_ids:
            result["爆品选择结果"] = "非原爆品"
            continue

        recovered_floor = strict_non_explosive_price(sale)
        recovered_price = max(old_price, recovered_floor)
        recovered_price = round(min(recovered_price, sale), 2)
        target_rate = 1 - recovered_price / sale
        result["系统活动价"] = recovered_price
        result["售价封顶后活动价"] = recovered_price
        result["建议活动价"] = recovered_price
        result["目标补贴率"] = target_rate
        result["建议补贴率"] = target_rate
        result["我方新补贴率"] = target_rate
        result["爆品选择结果"] = "未入选，回收到不低于3折"
        current_ceiling = result.get("补贴率上限")
        result["补贴率上限"] = (
            min(current_ceiling, target_rate)
            if current_ceiling is not None
            else target_rate
        )
        cap_reason = clean(result.get("补贴率上限原因"))
        result["补贴率上限原因"] = (
            f"{cap_reason}；" if cap_reason else ""
        ) + f"超过耐用自然爆品上限{limit}个或不具备候选资格，活动价回收到不低于3折"
        result["建议活动价下净利率"] = (
            (sale - record["_cost"]) / sale - record["_fee_rate"] - target_rate
            if record.get("_cost") is not None and record.get("_fee_rate") is not None
            else None
        )
        original_activity = record.get("_original_activity")
        result["建议动作"] = (
            "建议回收补贴"
            if original_activity is not None and recovered_price > original_activity + 0.005
            else "建议保持"
        )
        reason = record.get("_explosive_candidate_reason")
        rank_text = (
            f"排名={ranks[id(record)]}/{len(ranked_candidates)}，超过{limit}个名额"
            if id(record) in ranks
            else f"不具备候选资格，原因={reason}"
        )
        result["活动价测算详细逻辑"] = clean(result.get("活动价测算详细逻辑")) + (
            f"；耐用爆品筛选=未入选，{rank_text}；"
            f"系统活动价由{old_price:.2f}元回收到{recovered_price:.2f}元，"
            "折扣不低于3折。"
        )

    return {
        "original_explosive_count": len(original_explosives),
        "eligible_candidate_count": len(ranked_candidates),
        "selected_explosive_count": len(selected),
        "recovered_explosive_count": sum(
            id(record) in original_explosive_ids and id(record) not in selected_ids
            for record in records
        ),
        "explosive_target": max(int(limit), 0),
        "explosive_limit": max(int(limit), 0),
        "explosive_unused_capacity": max(max(int(limit), 0) - len(selected), 0),
        # 90是上限而非目标；自然爆品不足90个不属于缺口。
        "explosive_shortfall": 0,
    }


def apply_fmcg_competitor_parity(records):
    """Use the competitor absolute activity price, then apply final risk caps."""
    applied = 0
    net_margin_constrained = 0
    non_explosive_constrained = 0
    for record in records:
        if (
            record.get("_big_category") != "快消"
            or not record.get("_eligible")
            or not record.get("_reference")
        ):
            continue
        competitor = record.get("_selected_competitor")
        metrics = competitor.get("_metrics") if competitor else None
        sale = record.get("_sale")
        competitor_activity = metrics.get("activity") if metrics else None
        competitor_rate = metrics.get("rate") if metrics else None
        if sale is None or sale <= 0 or competitor_activity is None:
            continue

        parity_price = round_price(competitor_activity, sale)
        if parity_price is None:
            continue
        risk = pricing_risk(record)
        net_margin_price = round_price_with_rate_bounds(
            competitor_activity,
            sale,
            rate_ceiling=risk["net_cap"],
        )
        net_constrained = net_margin_price > parity_price + 1e-9
        non_explosive_price = strict_non_explosive_price(sale)
        final_price = max(net_margin_price, non_explosive_price)
        no_explosive_constrained = final_price > net_margin_price + 1e-9
        target_rate = 1 - final_price / sale
        ceiling_reasons = []
        ceiling_values = []
        if risk["net_cap"] is not None:
            ceiling_values.append(risk["net_cap"])
            ceiling_reasons.append(
                f"净利率补贴率上限={risk['net_cap']:.2%}（{risk['status']}）"
            )
        non_explosive_cap = 1 - non_explosive_price / sale
        ceiling_values.append(non_explosive_cap)
        ceiling_reasons.append(
            f"快消无爆品补贴率上限={non_explosive_cap:.2%}"
        )
        effective_ceiling = min(ceiling_values)
        result = record["_result"]
        original_activity = record.get("_original_activity")
        new_net = (
            (sale - record["_cost"]) / sale - record["_fee_rate"] - target_rate
            if record.get("_cost") is not None and record.get("_fee_rate") is not None
            else None
        )
        result.update(
            {
                "原规则动作": "快消直接采用匹配竞对绝对活动价",
                "活动价动作类型": "直接采用竞对活动价",
                "活动价动作参数": f"竞对活动价={competitor_activity:.2f}元",
                "是否为系数动作": "否",
                "是否为补贴率转换动作": "否",
                "原活动价系数": None,
                "原规则参考目标价": metrics.get("activity"),
                "规则动作目标补贴率": competitor_rate,
                "补贴率加点": 0.0,
                "活动价加点": 0.0,
                "加码后目标补贴率": competitor_rate,
                "补贴率兜底下限": None,
                "补贴率兜底原因": "绝对活动价模式不执行竞对补贴率保护",
                "补贴率上限": effective_ceiling,
                "补贴率上限原因": "；".join(ceiling_reasons),
                "净利率底线": risk["min_net_margin"],
                "净利率底线价": risk["floor_price"],
                "净利率补贴率上限": risk["net_cap"],
                "净利率兜底状态": risk["status"],
                "角色补贴率上限": None,
                "目标补贴率": target_rate,
                "相对竞对补贴率增量": target_rate - competitor_rate,
                "候选活动价": final_price,
                "售价封顶后活动价": final_price,
                "系统活动价": final_price,
                "建议活动价": final_price,
                "建议补贴率": target_rate,
                "我方新补贴率": target_rate,
                "建议活动价下净利率": new_net,
                "建议动作": (
                    "建议降活动价"
                    if original_activity is not None and final_price < original_activity - 0.005
                    else "建议回收补贴"
                    if original_activity is not None and final_price > original_activity + 0.005
                    else "建议保持"
                ),
            }
        )
        result["活动价测算详细逻辑"] = (clean(
            result.get("活动价测算详细逻辑")
        ) or "") + (
            f"；快消基础策略=直接采用匹配竞对绝对活动价{competitor_activity:.2f}元，"
            "不执行竞对补贴率换算；"
            f"按我方售价封顶并向上分币取整为{parity_price:.2f}元；"
            f"净利率终审={risk['status']}；"
            + (
                f"受净利率兜底约束，活动价回收到{net_margin_price:.2f}元；"
                if net_constrained
                else f"净利率终审后活动价为{net_margin_price:.2f}元；"
            )
            + (
                f"因快消无爆品，提升到不低于3折的{final_price:.2f}元；"
                if no_explosive_constrained
                else "未触发快消无爆品回收；"
            )
            + f"系统活动价={final_price:.2f}元。"
        )
        applied += 1
        net_margin_constrained += int(net_constrained)
        non_explosive_constrained += int(no_explosive_constrained)
    return {
        "fmcg_competitor_parity_count": applied,
        "fmcg_net_margin_constrained_count": net_margin_constrained,
        "fmcg_non_explosive_constrained_count": non_explosive_constrained,
    }


def audit_effective_target_rate(result):
    """Use the intended subsidy floor when the final price is pinned at 0.01."""
    achieved_rate = result.get("目标补贴率")
    planned_rate = result.get("规则动作目标补贴率")
    system_price = result.get("系统活动价")
    if (
        system_price is not None
        and abs(legacy.safe_num(system_price) - 0.01) <= 1e-9
        and planned_rate is not None
    ):
        if achieved_rate is None:
            return planned_rate
        return max(achieved_rate, planned_rate)
    return achieved_rate


def rate_cap_legally_overrides_competitor_floor(
    record,
    result,
    effective_floor,
    effective_ceiling,
    target_rate,
):
    """Verify that a subsidy cap, including cent rounding, caused the lower rate."""
    if (
        effective_floor is None
        or effective_ceiling is None
        or target_rate is None
    ):
        return False
    sale = legacy.safe_num(record.get("_sale"))
    system_price = legacy.safe_num(result.get("系统活动价"))
    if sale <= 0 or system_price <= 0:
        return False
    cap_price = round_price_with_rate_bounds(
        sale * (1 - effective_ceiling),
        sale,
        rate_ceiling=effective_ceiling,
    )
    if cap_price is None:
        return False
    floor_price = round_price_with_rate_bounds(
        sale * (1 - effective_floor),
        sale,
        rate_floor=effective_floor,
    )
    if floor_price is None or cap_price <= floor_price + 1e-9:
        return False
    cap_rate = 1 - cap_price / sale
    return (
        abs(system_price - cap_price) <= 1e-9
        and abs(target_rate - cap_rate) <= 1e-9
    )


def minimum_price_legally_limits_competitor_floor(
    record,
    result,
    effective_floor,
    target_rate,
):
    """Accept the best achievable subsidy when the global 0.01 yuan floor binds."""
    if effective_floor is None or target_rate is None:
        return False
    sale = legacy.safe_num(record.get("_sale"))
    system_price = legacy.safe_num(result.get("系统活动价"))
    if sale <= 0 or abs(system_price - 0.01) > 1e-9:
        return False
    maximum_achievable_rate = 1 - 0.01 / sale
    return (
        effective_floor > maximum_achievable_rate + 1e-9
        and abs(target_rate - maximum_achievable_rate) <= 1e-9
    )


def same_valid_upc(own_row, competitor_row):
    own_upc = legacy.norm_id((own_row or {}).get("UPC"))
    competitor_upc = legacy.norm_id((competitor_row or {}).get("UPC"))
    return bool(own_upc and competitor_upc and own_upc == competitor_upc)


def reference_source_priority(reference):
    reference_type = clean((reference or {}).get("type"))
    if reference_type == "UPC严格直连商品组候选":
        return 0
    if reference_type == "有效唯一映射直连商品组候选":
        return 1
    if reference_type.startswith("上游已确认商品组"):
        return 2
    return 3


def reference_candidate_sort_key(item):
    """Choose the strict competitor product group with the highest total sales."""
    source_priority = 0 if item.get("exact_upc") else 1
    return (
        -item.get("group_sales", 0.0),
        -item.get("group_trade", 0.0),
        source_priority,
        -item.get("sku_sales", 0.0),
        -item.get("sku_trade", 0.0),
        item["reference"]["store"],
        item["reference"]["group"],
        item["selected_sku"]["_sku"],
    )


def best_reference_candidates_by_store(reference_candidates):
    """Keep each store's highest-sales strict product-group candidate."""
    result = {}
    for item in sorted(reference_candidates, key=reference_candidate_sort_key):
        store = clean(item.get("reference", {}).get("store"))
        if store and store not in result:
            result[store] = item
    return result


def market_first_group_sales_brand(reference_candidates):
    """Return the brand whose strictly matched product group has most sales."""
    if not reference_candidates:
        return None
    selected = min(
        reference_candidates,
        key=lambda item: (
            -item.get("group_sales", 0.0),
            -item.get("group_trade", 0.0),
            clean(item.get("reference", {}).get("store")),
            clean(item.get("reference", {}).get("group")),
        ),
    )
    return clean(selected.get("reference", {}).get("store")) or None


def competitor_match_detail_output(record):
    """Build the fixed per-brand and final-reference columns for delivery."""
    output = {}
    candidates_by_store = record.get("_best_reference_candidates_by_store", {})
    for store in MATCH_DETAIL_STORES:
        candidate = candidates_by_store.get(store)
        competitor = candidate.get("selected_sku") if candidate else None
        metrics = (competitor.get("_metrics") or {}) if competitor else {}
        output[f"{store}匹配sku_id"] = (
            competitor.get("_sku") if competitor else None
        )
        output[f"{store}售价"] = metrics.get("sale")
        output[f"{store}活动价"] = metrics.get("activity")
        output[f"{store}销量"] = metrics.get("sales")

    selected = record.get("_selected_competitor")
    selected_metrics = (selected.get("_metrics") or {}) if selected else {}
    reference = record.get("_reference") or {}
    selected_activity = selected_metrics.get("activity")
    output.update(
        {
            "商品组市场第一销量品牌": record.get(
                "_market_first_group_sales_brand"
            ),
            "最终匹配竞对品牌": clean(reference.get("store")) or None,
            "最终匹配竞对售价": selected_metrics.get("sale"),
            "最终匹配竞对活动价": selected_activity,
            "最终匹配竞对销量": selected_metrics.get("sales"),
            "我方竞对一致活动价": selected_activity,
            "我方系统价": record.get("_result", {}).get("系统活动价"),
        }
    )
    return output


def confirmed_references(sheets, data):
    del sheets
    result = {}

    # 事实型严格关系可以直接建立活动价商品组候选：UPC 从双方完整商品池
    # 独立连接，不依赖竞对行是否已回写我方编码；有效唯一映射也可直接建组。
    mapped_groups = defaultdict(lambda: defaultdict(dict))
    upc_groups = defaultdict(lambda: defaultdict(dict))
    mapped_link_sales = defaultdict(lambda: defaultdict(dict))
    upc_link_sales = defaultdict(lambda: defaultdict(dict))
    own_rows_by_upc = defaultdict(list)
    for own_sku, own_row in data["own_sku_lookup"].items():
        own_upc = legacy.norm_id(own_row.get("UPC"))
        own_group = own_row.get("_group")
        if own_sku and own_upc and own_group:
            own_rows_by_upc[own_upc].append((own_sku, own_row))

    for competitor in data["comp_rows"]:
        store = competitor.get("_store")
        market_group = competitor.get("_group")
        competitor_sku = competitor.get("_sku")
        if (
            not store
            or not market_group
            or not competitor_sku
            or not valid_metrics(competitor)
        ):
            continue
        group_key = (store, market_group)
        candidate_sales = legacy.safe_num(
            (competitor.get("_metrics") or {}).get("sales")
        )

        competitor_upc = legacy.norm_id(competitor.get("UPC"))
        if competitor_upc:
            for own_sku, own_row in own_rows_by_upc.get(competitor_upc, []):
                own_group = own_row.get("_group")
                current_sales = upc_link_sales[own_group][group_key].get(
                    own_sku, -1.0
                )
                if candidate_sales > current_sales:
                    upc_groups[own_group][group_key][own_sku] = competitor_sku
                    upc_link_sales[own_group][group_key][own_sku] = candidate_sales

        raw_codes = competitor.get("匹配我方商品编码")
        if raw_codes is None:
            raw_codes = competitor.get("我方商品编码")
        mapped_own_skus = {
            own_sku
            for token in re.split(
                r"[;,，；|\s]+", str(legacy.clean(raw_codes) or "")
            )
            if (own_sku := legacy.norm_id(token))
            and own_sku in data["own_sku_lookup"]
        }
        # “唯一映射”必须在当前我方商品池中唯一指向一个 SKU；多对多值
        # 只能留给上游复核，不能在活动价阶段升级为严格关系。
        if len(mapped_own_skus) != 1:
            continue
        for own_sku in mapped_own_skus:
            own_row = data["own_sku_lookup"][own_sku]
            own_group = own_row.get("_group")
            if own_group:
                current_sales = mapped_link_sales[own_group][group_key].get(
                    own_sku, -1.0
                )
                # 同一我方 SKU 在同一竞对商品组命中多个 SKU 时，采用销量最高者。
                if candidate_sales > current_sales:
                    mapped_groups[own_group][group_key][own_sku] = competitor_sku
                    mapped_link_sales[own_group][group_key][own_sku] = candidate_sales

    for own_group in set(mapped_groups) | set(upc_groups):
        candidates = result.setdefault(own_group, [])
        existing = {
            (item["store"], item["group"]): item for item in candidates
        }
        group_keys = set(mapped_groups[own_group]) | set(upc_groups[own_group])
        for store, market_group in group_keys:
            group_key = (store, market_group)
            mapped_links = mapped_groups[own_group].get(group_key, {})
            upc_links = upc_groups[own_group].get(group_key, {})
            # 同一我方 SKU 同时存在两类证据时，真实 UPC 关系优先。
            strict_links = {**mapped_links, **upc_links}
            if (store, market_group) in existing:
                existing[(store, market_group)].setdefault(
                    "strict_links", {}
                ).update(strict_links)
                existing[(store, market_group)].setdefault(
                    "upc_links", {}
                ).update(upc_links)
                continue
            if not strict_links:
                continue
            comp_rows = data["comp_by_group"].get((store, market_group), [])
            valid_rows, market_sales, market_trade = competitor_group_totals(
                comp_rows
            )
            if not valid_rows:
                continue
            candidates.append(
                {
                    "store": store,
                    "group": market_group,
                    "type": (
                        "UPC严格直连商品组候选"
                        if upc_links
                        else "有效唯一映射直连商品组候选"
                    ),
                    "match": {
                        "UPC严格关联我方SKU": "；".join(upc_links),
                        "唯一映射关联我方SKU": "；".join(mapped_links),
                    },
                    "strict_links": strict_links,
                    "upc_links": upc_links,
                    "market_sales": market_sales,
                    "market_trade": market_trade,
                    "source_market_sales": market_sales,
                    "source_market_trade": market_trade,
                }
            )
        candidates.sort(
            key=lambda item: (
                reference_source_priority(item),
                -item["market_sales"],
                -item["market_trade"],
                item["store"],
                item["group"],
            )
        )
    return result


def choose_competitor_row(record, competitor_rows, links, basis):
    """Return only the competitor SKU strictly linked to the current own SKU."""
    own_sku = record["_sku"]
    valid = [row for row in competitor_rows if valid_metrics(row)]
    if not valid:
        return None, "竞对商品组无有效SKU"
    linked = links.get(own_sku)
    if linked:
        for row in valid:
            if row["_sku"] == linked:
                return row, basis.get(own_sku) or "严格SKU映射"
    return None, "当前我方SKU未命中UPC或唯一编码严格映射"


def type_identity(own_multi, competitor_multi, has_reference):
    if not has_reference:
        return (6, "我方多规格 × 未匹配竞对") if own_multi else (2, "我方单规格 × 未匹配竞对")
    if own_multi and competitor_multi:
        return 5, "我方多规格 × 竞对多规格"
    if own_multi:
        return 4, "我方多规格 × 竞对单规格"
    if competitor_multi:
        return 3, "我方单规格 × 竞对多规格"
    return 1, "我方单规格 × 竞对单规格"


def type5_subtype(own_rows, competitor_rows, own_anchor, competitor_anchor):
    own_same = same_price_group(own_rows, own=True)
    comp_same = same_price_group(competitor_rows, own=False)
    anchor_hit = bool(
        own_anchor
        and competitor_anchor
        and own_anchor.get("_linked_comp_sku") == competitor_anchor.get("_sku")
    )
    if own_same and comp_same:
        return "A1" if anchor_hit else "A2"
    if own_same and not comp_same:
        if anchor_hit:
            return "B1"
        own_price = own_anchor.get("_sale") if own_anchor else None
        comp_activity = competitor_anchor.get("_metrics", {}).get("activity") if competitor_anchor else None
        return "B2" if own_price is not None and comp_activity is not None and own_price < comp_activity else "B3"
    if not own_same and comp_same:
        if anchor_hit:
            return "C1"
        linked_role = (
            competitor_anchor.get("sku_role")
            if competitor_anchor and own_anchor and own_anchor.get("_linked_comp_sku") == competitor_anchor.get("_sku")
            else None
        )
        if linked_role == "非锚定品":
            return "C1b"
        own_price = own_anchor.get("_sale") if own_anchor else None
        comp_activity = competitor_anchor.get("_metrics", {}).get("activity") if competitor_anchor else None
        return "C2" if own_price is not None and comp_activity is not None and own_price < comp_activity else "C3"
    if anchor_hit:
        return "D1"
    own_price = own_anchor.get("_sale") if own_anchor else None
    comp_activity = competitor_anchor.get("_metrics", {}).get("activity") if competitor_anchor else None
    return "D2" if own_price is not None and comp_activity is not None and own_price < comp_activity else "D3"


def action_for_competition(record, competitor, state):
    own_price = record["_sale"]
    old_price = record["_original_activity"]
    comp_metrics = competitor.get("_metrics") if competitor else None
    if not comp_metrics:
        return old_price, "保留原活动价", None, None
    comp_price = comp_metrics["sale"]
    comp_activity = comp_metrics["activity"]
    own_sales = record["_group_sales"]
    comp_sales = record["_competitor_group_sales"]

    if state in {"竞对强领先", "竞对弱领先"}:
        factor, factor_name = select_factor(state, own_price, own_sales, comp_sales)
        converted = convert_factor(own_price, comp_price, comp_activity, factor)
        if converted:
            return converted["candidate"], f"竞对活动价乘系数/{factor_name}", factor, converted
        return old_price, "保留原活动价", None, None

    if state in {"我方弱领先", "我方强领先"}:
        converted = convert_competitor_action(
            own_price,
            comp_price,
            comp_activity,
            reduction=0.01,
        )
        return (
            converted["candidate"],
            f"{state}采用最终匹配竞对活动价-0.01元",
            None,
            converted,
        )

    if state == "焦灼":
        factor, factor_name = select_factor(
            state,
            own_price,
            own_sales,
            comp_sales,
        )
        converted = convert_factor(
            own_price,
            comp_price,
            comp_activity,
            factor,
        )
        return (
            converted["candidate"],
            f"焦灼按销量差采用竞对活动价乘系数/{factor_name}",
            factor,
            converted,
        )
    return old_price, "保留原活动价", None, None


def type3_single_competitor_action(record, competitor, state):
    """Apply the original single-competitor type-3 absolute-price rules."""
    own_price = record["_sale"]
    old_price = record["_original_activity"]
    comp_metrics = competitor.get("_metrics") if competitor else None
    if not comp_metrics:
        return old_price, "类型3保留原活动价", None, None

    comp_price = comp_metrics["sale"]
    comp_activity = comp_metrics["activity"]
    if state in {"竞对强领先", "竞对弱领先"}:
        factor = select_type3_factor(own_price)
        converted = convert_factor(own_price, comp_price, comp_activity, factor)
        if converted:
            return (
                converted["candidate"],
                "类型3竞对活动价乘单竞对专用价格系数",
                factor,
                converted,
            )
        return old_price, "类型3价格系数缺失，保留原活动价", None, None

    if state == "焦灼":
        factor, factor_name = select_factor(
            state,
            own_price,
            record["_group_sales"],
            record["_competitor_group_sales"],
        )
        converted = convert_factor(
            own_price,
            comp_price,
            comp_activity,
            factor,
        )
        return (
            converted["candidate"],
            f"类型3焦灼按销量差采用竞对活动价乘系数/{factor_name}",
            factor,
            converted,
        )

    if state in {"我方弱领先", "我方强领先"}:
        converted = convert_competitor_action(
            own_price,
            comp_price,
            comp_activity,
            reduction=0.01,
        )
        return (
            converted["candidate"],
            f"类型3{state}，采用最终匹配竞对活动价-0.01元",
            None,
            converted,
        )

    return old_price, "类型3竞争状态缺失，保留原活动价", None, None


def low_sales_competitor_action(record, competitor, state):
    """Apply the low-capacity branch using absolute activity-price comparisons."""
    own_price = record["_sale"]
    old_price = record.get("_original_activity")
    comp_metrics = competitor.get("_metrics") if competitor else None
    if not comp_metrics or own_price is None or own_price <= 0:
        return old_price, "保留原活动价", None, None

    comp_price = comp_metrics.get("sale")
    comp_activity = comp_metrics.get("activity")
    if comp_price is None or comp_price <= 0 or comp_activity is None:
        return old_price, "保留原活动价", None, None
    competitor_rate = 1 - comp_activity / comp_price
    factor = None
    if state in {"竞对强领先", "竞对弱领先"}:
        candidate = comp_activity
        action = "低容量SPU直接采用竞对绝对活动价"
    elif state == "焦灼":
        factor, factor_name = select_factor(
            state,
            own_price,
            record["_group_sales"],
            record["_competitor_group_sales"],
        )
        candidate = comp_activity * factor
        action = f"低容量SPU焦灼按销量差采用竞对活动价乘系数/{factor_name}"
    elif state in {"我方弱领先", "我方强领先"}:
        candidate = max(comp_activity - 0.01, 0.01)
        action = f"低容量SPU{state}采用最终匹配竞对活动价-0.01元"
    else:
        candidate = comp_activity
        action = "低容量SPU竞争状态缺失，直接采用竞对绝对活动价"

    non_explosive_price = own_price * 0.30
    if state not in {"我方弱领先", "我方强领先"} and candidate < non_explosive_price:
        candidate = non_explosive_price
        action += "；低容量SPU不得爆品，活动价提升至不低于3折"
    target_rate = 1 - candidate / own_price
    return candidate, action, factor, {
        "reference_target": comp_activity,
        "target_rate": target_rate,
        "competitor_rate": competitor_rate,
        "increment": target_rate - competitor_rate,
        "candidate": candidate,
        "conversion_type": "绝对活动价/低容量竞对动作",
        "competitor_action_rate": competitor_rate,
        "own_original_rate": (
            1 - old_price / own_price if old_price is not None else None
        ),
        "combine": "max_price" if "max(" in action else None,
    }


def normalize_big_category(value):
    text = clean(value)
    if text in {"耐用", "耐用品"}:
        return "耐用"
    if text in FMCG_BIG_CATEGORY_ALIASES:
        return "快消"
    return text


def aggregate_market_rows(rows):
    """Return a stable subsidy-rate sample without using our current price."""
    valid = [row for row in rows if valid_metrics(row)]
    weighted = [
        row
        for row in valid
        if legacy.safe_num(row["_metrics"].get("sales")) > 0
    ]
    denominator = sum(
        row["_metrics"]["sale"] * legacy.safe_num(row["_metrics"].get("sales"))
        for row in weighted
    )
    numerator = sum(
        (row["_metrics"]["sale"] - row["_metrics"]["activity"])
        * legacy.safe_num(row["_metrics"].get("sales"))
        for row in weighted
    )
    sales = sum(
        legacy.safe_num(row["_metrics"].get("sales")) for row in weighted
    )
    if denominator > 0:
        rate = numerator / denominator
        mode = "销量交易额加权"
    elif valid:
        rate = sum(row["_metrics"]["rate"] for row in valid) / len(valid)
        mode = "无正销量样本算术平均"
    else:
        rate = None
        mode = "无有效样本"
    return {
        "rate": rate,
        "sales": sales,
        "trade": denominator,
        "sku_count": len(valid),
        "group_count": len(
            {clean(row.get("_group")) for row in valid if clean(row.get("_group"))}
        ),
        "mode": mode,
    }


def attach_unmatched_market_models(records, data):
    """Attach type-2/6 market models; outputs may add or recover subsidy."""
    by_store_spu = defaultdict(list)
    by_spu = defaultdict(list)
    by_category = defaultdict(list)
    all_rows = []
    for row in data["comp_rows"]:
        if not valid_metrics(row):
            continue
        store = clean(row.get("_store"))
        spu = clean(row.get("_spu"))
        big_category = normalize_big_category(row.get("大类"))
        if store and spu:
            by_store_spu[(store, spu)].append(row)
            by_spu[spu].append(row)
        if big_category:
            by_category[big_category].append(row)
        all_rows.append(row)

    store_spu_stats = {
        key: aggregate_market_rows(rows) for key, rows in by_store_spu.items()
    }
    spu_stats = {key: aggregate_market_rows(rows) for key, rows in by_spu.items()}
    category_stats = {
        key: aggregate_market_rows(rows) for key, rows in by_category.items()
    }
    overall_stats = aggregate_market_rows(all_rows)
    store_spu_role_rows = defaultdict(list)
    for (store, spu), rows in by_store_spu.items():
        for row in rows:
            group_row = data["group_rows"].get((store, row.get("_group")), {})
            role = legacy.normalize_role(
                group_row.get("_role") or group_row.get("本店商品组角色")
            )
            if role:
                store_spu_role_rows[(store, spu, role)].append(row)

    leader_by_spu = {}
    for (store, spu), stats in store_spu_stats.items():
        if stats["rate"] is None:
            continue
        candidate = {**stats, "store": store}
        current = leader_by_spu.get(spu)
        order_key = (
            candidate["sales"],
            candidate["trade"],
            candidate["sku_count"],
            candidate["store"],
        )
        current_key = (
            current["sales"],
            current["trade"],
            current["sku_count"],
            current["store"],
        ) if current else None
        if current is None or order_key > current_key:
            leader_by_spu[spu] = candidate

    source_counts = Counter()
    modeled = 0
    for record in records:
        record["_unmatched_model_rate"] = None
        record["_unmatched_anchor_rate"] = None
        record["_unmatched_reference_store"] = None
        record["_unmatched_source"] = None
        record["_unmatched_sample_mode"] = None
        record["_unmatched_sample_sku_count"] = 0
        record["_unmatched_sample_group_count"] = 0
        record["_unmatched_capacity_addon"] = 0.0
        record["_unmatched_role_offset"] = 0.0
        record["_unmatched_band_offset"] = 0.0
        if not record.get("_eligible") or record.get("_type_no") not in {2, 6}:
            continue

        spu = clean(record.get("_spu"))
        leader = leader_by_spu.get(spu)
        reference_store = None
        anchor = None
        stats = None
        source = None
        if leader is not None:
            reference_store = leader["store"]
            inflow_stats = aggregate_market_rows(
                store_spu_role_rows.get(
                    (reference_store, spu, "SPU引流商品组"), []
                )
            )
            if inflow_stats["rate"] is not None:
                anchor = inflow_stats["rate"]
                stats = inflow_stats
                source = "商圈SPU销量最高竞对引流组"
            else:
                anchor = leader["rate"]
                stats = leader
                source = "商圈SPU销量最高竞对全角色"
        elif spu_stats.get(spu, {}).get("rate") is not None:
            stats = spu_stats[spu]
            anchor = stats["rate"]
            source = "全部竞对同SPU样本"
        else:
            big_category = normalize_big_category(record.get("_big_category"))
            category_sample = category_stats.get(big_category, {})
            if category_sample.get("rate") is not None:
                stats = category_sample
                anchor = stats["rate"]
                source = f"全部竞对{big_category}大类样本"
            elif overall_stats.get("rate") is not None:
                stats = overall_stats
                anchor = stats["rate"]
                source = "全部竞对总体样本"
            else:
                beijing_activity = legacy.num(record.get("_beijing_activity"))
                sale = legacy.num(record.get("_sale"))
                if (
                    beijing_activity is not None
                    and sale is not None
                    and sale > 0
                    and 0 < beijing_activity <= sale
                ):
                    anchor = 1 - beijing_activity / sale
                    stats = {
                        "mode": "商品编码绝对活动价换算",
                        "sku_count": 1,
                        "group_count": 0,
                    }
                    source = "北京活动价市场样本补位"
                else:
                    anchor = 0.0
                    stats = {
                        "mode": "无市场或北京样本",
                        "sku_count": 0,
                        "group_count": 0,
                    }
                    source = "无市场样本的零补贴模型基线"

        capacity = normalize_sales_tier(record.get("_capacity"))
        state = clean(record.get("_competition_state"))
        role = legacy.normalize_role(record.get("_role"))
        band = price_band_label(record.get("_sale"))
        capacity_addon = UNMATCHED_CAPACITY_STATE_ADDON_RATES.get(
            (capacity, state), 0.0
        )
        role_offset = UNMATCHED_ROLE_OFFSET_RATES.get(role, -0.06)
        band_offset = UNMATCHED_PRICE_BAND_OFFSET_RATES.get(band, 0.0)
        model_rate = min(
            max(anchor + capacity_addon + role_offset + band_offset, 0.0),
            UNMATCHED_MAX_MODEL_SUBSIDY_RATE,
        )
        record.update(
            {
                "_unmatched_model_rate": model_rate,
                "_unmatched_anchor_rate": anchor,
                "_unmatched_reference_store": reference_store,
                "_unmatched_source": source,
                "_unmatched_sample_mode": stats.get("mode"),
                "_unmatched_sample_sku_count": stats.get("sku_count", 0),
                "_unmatched_sample_group_count": stats.get("group_count", 0),
                "_unmatched_capacity_addon": capacity_addon,
                "_unmatched_role_offset": role_offset,
                "_unmatched_band_offset": band_offset,
            }
        )
        source_counts[source] += 1
        modeled += 1
    return {
        "type_2_6_market_model_sku": modeled,
        "type_2_6_market_model_source_counts": dict(source_counts),
    }


def preserve_result(record, type_no, type_name, reason, status="通过"):
    sale = record["_sale"]
    original_price = (
        record["_original_activity"]
        if record["_original_activity"] is not None
        else sale
    )
    original_rate = (
        1 - original_price / sale if sale and original_price is not None else None
    )
    risk = pricing_risk(record)
    state = clean(record.get("_competition_state"))
    beijing_activity = record.get("_beijing_activity")
    is_unmatched_model = bool(type_no in {2, 6} and record.get("_eligible"))
    has_beijing_activity = bool(
        is_unmatched_model
        and beijing_activity is not None
        and beijing_activity > 0
        and sale is not None
        and beijing_activity <= sale
    )
    if is_unmatched_model:
        raw_rate = record.get("_unmatched_model_rate")
        if raw_rate is None:
            raw_rate = 0.0
            record["_unmatched_model_rate"] = raw_rate
            record["_unmatched_anchor_rate"] = 0.0
            record["_unmatched_reference_store"] = None
            record["_unmatched_source"] = "模型上下文缺失的零补贴基线"
            record["_unmatched_sample_mode"] = "无模型上下文"
            record["_unmatched_sample_sku_count"] = 0
            record["_unmatched_sample_group_count"] = 0
            record["_unmatched_capacity_addon"] = 0.0
            record["_unmatched_role_offset"] = 0.0
            record["_unmatched_band_offset"] = 0.0
        raw_rate = min(
            max(float(raw_rate), 0.0), UNMATCHED_MAX_MODEL_SUBSIDY_RATE
        )
        raw_price = sale * (1 - raw_rate)
        action = "商圈SPU市场模型直接定价"
        pricing_reason = (
            f"样本来源={record.get('_unmatched_source') or '缺失'}；"
            f"参考门店={record.get('_unmatched_reference_store') or '全样本'}；"
            f"市场锚点补贴率={legacy.pct(record.get('_unmatched_anchor_rate'))}；"
            f"容量竞争调整={legacy.pct(record.get('_unmatched_capacity_addon'))}；"
            f"商品组角色调整={legacy.pct(record.get('_unmatched_role_offset'))}；"
            f"价格带调整={legacy.pct(record.get('_unmatched_band_offset'))}"
        )
        reason = "类型2/6按商圈SPU市场模型直接计算活动价"
        floor = None
        floor_reason = "类型2/6不设置历史补贴率或竞对补贴率下限"
        ceiling, ceiling_reason = effective_rate_ceiling(
            record,
            risk,
            has_competitor_match=False,
        )
        adjusted_rate = min(raw_rate, ceiling) if ceiling is not None else raw_rate
        price = round_price_with_rate_bounds(
            sale * (1 - adjusted_rate),
            sale,
            floor,
            ceiling,
        )
        competition_adjustment = record.get("_unmatched_capacity_addon", 0.0)
        activity_type = "商圈SPU市场补贴率模型"
        reference_target = raw_price
        subtype = "无严格竞对SKU/市场模型"
    else:
        price = original_price
        raw_rate = original_rate
        action = "保留原活动价"
        pricing_reason = reason
        competition_adjustment = 0.0
        floor = None
        floor_reason = "不参与模型定价，保留源数据"
        ceiling = None
        ceiling_reason = "不适用"
        price = round_price_with_rate_bounds(price, sale, floor, ceiling)
        activity_type = "保留原活动价"
        reference_target = None
        subtype = "不参与定价/保留"
    rate = 1 - price / sale if sale and price is not None else None
    new_net = (
        (sale - record["_cost"]) / sale - record["_fee_rate"] - rate
        if sale
        and record.get("_cost") is not None
        and record.get("_fee_rate") is not None
        and rate is not None
        else None
    )
    suggestion = (
        "建议降活动价"
        if price is not None
        and record.get("_original_activity") is not None
        and price < record["_original_activity"] - 0.005
        else "建议回收补贴"
        if price is not None
        and record.get("_original_activity") is not None
        and price > record["_original_activity"] + 0.005
        else "建议保持"
    )
    return {
        "七类型编号": type_no,
        "七类型名称": type_name,
        "子类型": subtype,
        "竞争状态": state,
        "参考类型": reason,
        "参考门店": None,
        "参考商品组编码": None,
        "参考商品组名称": None,
        "参考竞对SKU": None,
        "竞对SKU角色": None,
        "竞对商品名称": None,
        "竞对规格": None,
        "竞对售价": None,
        "竞对活动价": None,
        "竞对补贴率": None,
        "竞对销量修正值": None,
        "我方商品组总销量": record.get("_group_sales"),
        "竞对商品组总销量": record.get("_competitor_group_sales"),
        "竞对候选商品组数": record.get("_reference_candidate_count", 0),
        "竞对候选商品组排序说明": record.get(
            "_reference_candidate_detail"
        ),
        "商品组匹配方式": None,
        "SKU匹配方式": None,
        "原规则动作": action,
        "活动价动作类型": activity_type,
        "活动价动作参数": pricing_reason,
        "是否为系数动作": "否",
        "是否为补贴率转换动作": "否",
        "原活动价系数": None,
        "原规则参考目标价": reference_target,
        "规则动作候选活动价": reference_target,
        "单竞对规则分类": None,
        "单竞对规则子类型": None,
        "单竞对原始基础活动价": None,
        "单竞对原始最终活动价2": None,
        "单竞对原始计算说明": None,
        "规则动作目标补贴率": raw_rate,
        "补贴率加点": competition_adjustment,
        "活动价加点": competition_adjustment,
        "加码后目标补贴率": raw_rate,
        "补贴率兜底下限": floor,
        "补贴率兜底原因": floor_reason,
        "补贴率上限": ceiling,
        "补贴率上限原因": ceiling_reason,
        "净利率底线": risk["min_net_margin"],
        "综合费率": record["_fee_rate"],
        "我方毛利率": risk["gross_margin"],
        "净利率底线价": risk["floor_price"],
        "净利率补贴率上限": risk["net_cap"],
        "净利率兜底状态": risk["status"],
        "角色补贴率上限": risk["role_cap"],
        "无匹配样本状态": "市场模型已生成" if is_unmatched_model else "不适用",
        "无匹配补位层级": record.get("_unmatched_source") if is_unmatched_model else None,
        "无匹配样本来源": record.get("_unmatched_source") if is_unmatched_model else None,
        "无匹配参考品牌": record.get("_unmatched_reference_store") if is_unmatched_model else None,
        "无匹配参考价格带": price_band_label(sale) if is_unmatched_model else None,
        "无匹配价格带策略": (
            "低售价带正向加补、高售价带逐级回收；不使用历史活动价托底"
            if is_unmatched_model
            else "不适用"
        ),
        "无匹配有效样本数": record.get("_unmatched_sample_sku_count", 0) if is_unmatched_model else 0,
        "无匹配有效商品组数": record.get("_unmatched_sample_group_count", 0) if is_unmatched_model else 0,
        "无匹配n_eff": float(record.get("_unmatched_sample_sku_count", 0)) if is_unmatched_model else 0.0,
        "无匹配参考补贴率": record.get("_unmatched_anchor_rate") if is_unmatched_model else None,
        "市场竞争调整后补贴率": raw_rate,
        "无匹配最终样本商品组": None,
        "北京活动价": beijing_activity,
        "北京活动开始时间": record.get("_beijing_activity_start"),
        "北京活动价匹配状态": "已匹配" if has_beijing_activity else "未匹配",
        "北京活动价是否用于本次定价": (
            "是"
            if record.get("_unmatched_source") == "北京活动价市场样本补位"
            else "否"
        ),
        "模型原始目标补贴率": raw_rate if is_unmatched_model else None,
        "模型原始活动价": reference_target if is_unmatched_model else None,
        "模型约束后目标补贴率": rate if is_unmatched_model else None,
        "历史活动价是否参与模型": "否" if is_unmatched_model else "不适用",
        "目标补贴率": rate,
        "相对竞对补贴率增量": None,
        "候选活动价": price,
        "售价封顶后活动价": price,
        "系统活动价": price,
        "建议活动价": price,
        "建议补贴率": rate,
        "我方新补贴率": rate,
        "建议活动价下净利率": new_net,
        "建议动作": suggestion,
        "活动价测算详细逻辑": (
            f"规则版本={PROMPT_VERSION}；七类型={type_no}/{type_name}；"
            f"我方商品组={record.get('_group') or '无'}；"
            f"竞争状态={state or '缺失'}；"
            f"{reason}；模型取值={pricing_reason}；"
            f"原规则动作={action}；"
            f"规则动作目标补贴率={legacy.pct(raw_rate)}；"
            f"历史活动价仅比较不参与模型={'是' if is_unmatched_model else '不适用'}；"
            f"补贴率兜底={floor_reason}；净利率兜底={risk['status']}；"
            f"补贴率上限={ceiling_reason}；综合费率={legacy.pct(record['_fee_rate'])}，"
            f"来源={record['_fee_source']}；系统活动价={price}；"
            f"建议活动价下净利率={legacy.pct(new_net)}。"
        ),
        "最终规则状态": status,
    }


def prepare_records(sheets, data):
    refs = confirmed_references(sheets, data)
    competitor_lookup = {
        (row["_store"], row["_sku"]): row
        for row in data["comp_rows"]
        if row.get("_sku")
    }
    records = []
    link_cache = {}
    for _, source in data["own_pool"].iterrows():
        row = source.to_dict()
        group = row["_group"]
        own_rows = [
            item
            for item in data["own_rows_by_group"].get(group, [])
            if item["_target"] and item["_online"] and valid_metrics(item)
        ]
        group_row = data["own_group_lookup"].get(group, {})
        own_multi = group_is_multispec(own_rows, group_row, own=True)
        own_sale = (
            row["_metrics"]["sale"]
            if row["_metrics"]
            else legacy.num(row.get("我方售价"))
        )
        reference_candidates = []
        for group_priority, candidate_reference in enumerate(
            refs.get(group, []), start=1
        ):
            candidate_rows = data["comp_by_group"].get(
                (
                    candidate_reference["store"],
                    candidate_reference["group"],
                ),
                [],
            )
            if not candidate_rows:
                continue
            (
                unique_candidate_rows,
                candidate_group_sales,
                candidate_group_trade,
            ) = competitor_group_totals(candidate_rows)
            if not unique_candidate_rows:
                continue
            cache_key = (
                group,
                candidate_reference["store"],
                candidate_reference["group"],
            )
            if cache_key not in link_cache:
                links = dict(candidate_reference.get("strict_links", {}))
                basis = {
                    own_sku: (
                        "UPC严格一致"
                        if candidate_reference.get("upc_links", {}).get(own_sku)
                        == competitor_sku
                        else "唯一编码严格映射"
                    )
                    for own_sku, competitor_sku in links.items()
                    if own_sku and competitor_sku
                }
                link_cache[cache_key] = (links, basis)
            links, basis = link_cache[cache_key]
            strict_competitor_sku = links.get(row["_sku"])
            if not strict_competitor_sku:
                continue
            candidate_sku = next(
                (
                    item
                    for item in unique_candidate_rows
                    if item.get("_sku") == strict_competitor_sku
                    and valid_metrics(item)
                ),
                None,
            )
            candidate_basis = basis.get(row["_sku"], "严格SKU映射")
            if candidate_sku is None:
                continue
            reference_candidates.append(
                {
                    "reference": candidate_reference,
                    "competitor_rows": unique_candidate_rows,
                    "links": links,
                    "basis": basis,
                    "selected_sku": candidate_sku,
                    "selected_basis": candidate_basis,
                    "group_sales": candidate_group_sales,
                    "group_trade": candidate_group_trade,
                    "sku_sales": candidate_sku["_metrics"]["sales"],
                    "sku_trade": (
                        candidate_sku["_metrics"]["sale"]
                        * candidate_sku["_metrics"]["sales"]
                    ),
                    "exact_confirmed": (
                        links.get(row["_sku"]) == candidate_sku.get("_sku")
                    ),
                    "exact_strict": (
                        candidate_reference.get("strict_links", {}).get(
                            row["_sku"]
                        )
                        == candidate_sku.get("_sku")
                    ),
                    "exact_upc": same_valid_upc(row, candidate_sku),
                    "group_priority": group_priority,
                }
            )
        reference_candidates.sort(key=reference_candidate_sort_key)
        selected = reference_candidates[0] if reference_candidates else None
        candidates_by_store = best_reference_candidates_by_store(
            reference_candidates
        )
        reference = dict(selected["reference"]) if selected else None
        if reference and selected:
            reference["type"] = (
                "UPC严格直连商品组候选"
                if selected.get("exact_upc")
                else "有效唯一映射直连商品组候选"
            )
        competitor_rows = selected["competitor_rows"] if selected else []
        links = selected["links"] if selected else {}
        basis = selected["basis"] if selected else {}
        comp_group_row = (
            data["group_rows"].get((reference["store"], reference["group"]), {})
            if reference
            else {}
        )
        competitor_multi = group_is_multispec(
            competitor_rows,
            comp_group_row,
        )
        type_no, type_name = type_identity(
            own_multi,
            competitor_multi,
            bool(reference),
        )
        city = clean(row.get("城市"))
        fee_rate, fee_amount, fee_source = previous.sku_fee_rate(own_sale, city)
        if fee_rate is None:
            fee_amount = None
            fee_source = "SKU综合费率无法计算，不使用默认费率，净利率终审标记缺失"

        record = {
            "_source": row,
            "_sku": row["_sku"],
            "_group": group,
            "_spu": row["_spu"],
            "_role": legacy.normalize_role(
                group_row.get("最终商品组角色") or row.get("所属商品组角色")
            ),
            "_sku_role": row["_sku_role"],
            "_target": bool(row["_target"]),
            "_online": bool(row["_online"]),
            "_eligible": bool(
                row["_target"]
                and row["_online"]
                and row["_spu"]
                and row["_group"]
                and row["_metrics"]
            ),
            "_sale": own_sale,
            "_cost": legacy.num(row.get("我方进价")),
            "_original_activity": (
                row["_metrics"]["activity"]
                if row["_metrics"]
                else legacy.num(row.get("原活动价") or row.get("我方活动价"))
            ),
            "_original_activity_source": clean(row.get("原活动价来源")),
            "_order_unit_subsidy": legacy.num(row.get("单品补贴额")),
            "_order_original_amount": legacy.num(row.get("订单商品原价金额")),
            "_order_merchant_subsidy": legacy.num(
                row.get("我方补贴额") or row.get("商品商家补贴")
            ),
            "_beijing_activity": legacy.num(row.get("北京活动价")),
            "_beijing_activity_start": row.get("北京活动开始时间"),
            "_beijing_activity_source_row": legacy.num(
                row.get("北京活动价源文件行号")
            ),
            "_beijing_activity_match_status": clean(
                row.get("北京活动价匹配状态")
            ),
            "_big_category": (
                "快消"
                if clean(row.get("大类")) == "快消品"
                else "耐用"
                if clean(row.get("大类")) == "耐用品"
                else clean(row.get("大类"))
            ),
            "_level1": clean(row.get("一级分类") or row.get("一级类目")),
            "_own_sku_sales": (
                row["_metrics"]["sales"] if row.get("_metrics") else 0.0
            ),
            "_capacity": clean(
                data["spu_lookup"].get(row["_spu"], {}).get("SPU容量")
                or data["spu_lookup"].get(row["_spu"], {}).get("SPU容量标签")
            ),
            "_margin": clean(
                data["spu_lookup"].get(row["_spu"], {}).get("净利率标签")
                or data["spu_lookup"].get(row["_spu"], {}).get("SPU净利率标签")
            ),
            "_spu_net_margin": legacy.num(
                data["spu_lookup"].get(row["_spu"], {}).get("SPU净利率")
                or data["spu_lookup"].get(row["_spu"], {}).get("净利率")
            ),
            "_gap": clean(
                data["spu_lookup"].get(row["_spu"], {}).get("SPU竞争态势标签")
                or data["spu_lookup"].get(row["_spu"], {}).get("竞争状态")
            ),
            "_reference": reference,
            "_competitor_rows": competitor_rows,
            "_own_rows": own_rows,
            "_own_multi": own_multi,
            "_competitor_multi": competitor_multi,
            "_type_no": type_no,
            "_type_name": type_name,
            "_use_single_competitor_floor": type_no in {2, 6},
            "_group_sales": sum(
                item["_metrics"]["sales"] for item in own_rows if item.get("_metrics")
            ),
            "_competitor_group_sales": (
                selected["group_sales"] if selected else 0.0
            ),
            "_linked_comp_sku": links.get(row["_sku"]),
            "_link_basis": basis.get(row["_sku"]),
            "_selected_competitor": (
                selected["selected_sku"] if selected else None
            ),
            "_selected_links": dict(links),
            "_selected_link_basis": dict(basis),
            "_selected_match_basis": (
                selected["selected_basis"] if selected else None
            ),
            "_best_reference_candidates_by_store": candidates_by_store,
            "_market_first_group_sales_brand": market_first_group_sales_brand(
                reference_candidates
            ),
            "_reference_candidate_count": len(reference_candidates),
            "_confirmed_reference_count": len(reference_candidates),
            "_valid_confirmed_reference_count": len(reference_candidates),
            "_reference_max_group_sales": max(
                (item["group_sales"] for item in reference_candidates),
                default=0.0,
            ),
            "_has_strict_competitor_link": any(
                item["exact_strict"] for item in reference_candidates
            ),
            "_has_confirmed_sku_link": bool(
                selected and selected["exact_confirmed"]
            ),
            "_has_upc_group_priority": bool(selected and selected["exact_upc"]),
            "_selected_group_priority": (
                selected["group_priority"] if selected else None
            ),
            "_reference_candidate_detail": "；".join(
                (
                    f"{index}.{item['reference']['store']}/"
                    f"{item['reference']['group']}/"
                    f"参考来源={item['reference'].get('type')}/"
                    f"UPC组内命中={'是' if item['exact_upc'] else '否'}/"
                    f"唯一映射或组内SKU证据={'是' if item['exact_confirmed'] else '否'}/"
                    f"商品组总销量={item['group_sales']:.2f}/"
                    f"商品组交易额={item['group_trade']:.2f}/"
                    f"商品组销量口径=组内有效SKU销量去重求和一次/"
                    f"候选顺序={item['group_priority']}/"
                    f"组内代表SKU销量={item['sku_sales']:.2f}/"
                    f"候选SKU={item['selected_sku']['_sku']}"
                )
                for index, item in enumerate(
                    reference_candidates,
                    start=1,
                )
            ),
            "_fee_rate": fee_rate,
            "_fee_amount": fee_amount,
            "_fee_source": fee_source,
        }
        record["_single_primary_label"] = classify_single_primary_label(
            row.get("城市一级标签"),
            record.get("_own_sku_sales"),
        )
        record["_competition_state"] = (
            normalize_competition_state(record.get("_gap"))
            if type_no in {2, 6}
            else competition_state(
                record["_group_sales"], record["_competitor_group_sales"]
            )
            if reference
            else None
        )
        records.append(record)
    return records, competitor_lookup


def _single_rule_competitor_ids(reference, competitor_row):
    store = clean((reference or {}).get("store")) or "竞对"
    group = clean((reference or {}).get("group")) or "无商品组"
    sku = clean((competitor_row or {}).get("_sku")) or "无SKU"
    return f"{store}::{group}", f"{store}::{sku}"


def _single_rule_group_context(record):
    reference = record.get("_reference") or {}
    competitor_rows, group_sales, _ = competitor_group_totals(
        record.get("_competitor_rows", [])
    )
    if not competitor_rows:
        return None
    competitor_multi = bool(record.get("_competitor_multi"))
    competitor_group_id, _ = _single_rule_competitor_ids(
        reference, competitor_rows[0]
    )
    # Each member contributes its raw sales exactly once. The resulting group
    # total is copied to member rows only because the original single-store
    # engine expects a group-level value there; that engine de-duplicates the
    # repeated value instead of summing it again.
    price_type = (
        "同售价多规格"
        if competitor_multi and same_price_group(competitor_rows)
        else "异售价多规格"
        if competitor_multi
        else ""
    )
    anchor = next(
        (
            row
            for row in competitor_rows
            if clean(row.get("sku_role")) == "锚定品"
        ),
        None,
    )
    if anchor is None:
        anchor = min(
            competitor_rows,
            key=lambda row: (
                row["_metrics"]["sale"],
                row["_metrics"]["activity"],
                clean(row.get("_sku")),
            ),
        )
    _, anchor_sku_id = _single_rule_competitor_ids(reference, anchor)
    display_price = legacy.num(anchor.get("竞对展示价"))
    if display_price is None:
        display_price = legacy.num(anchor.get("展示价"))
    if display_price is None:
        display_price = anchor["_metrics"]["activity"]
    competitor_full_rows = []
    for competitor_row in competitor_rows:
        _, synthetic_sku = _single_rule_competitor_ids(
            reference, competitor_row
        )
        competitor_full_rows.append(
            {
                "竞对商品id": competitor_group_id,
                "竞对skuid": synthetic_sku,
                "原价": competitor_row["_metrics"]["sale"],
                "现价": competitor_row["_metrics"]["sale"],
                "活动价": competitor_row["_metrics"]["activity"],
                # 单竞对原始引擎的多规格销量字段是组级值，组内重复存储。
                "商品月售": group_sales,
                "是否多规格": "多规格商品" if competitor_multi else "单规格商品",
                "竞对多规格价格类型": price_type,
                "竞对是否锚定品": (
                    "是" if synthetic_sku == anchor_sku_id else "否"
                ),
                "竞对展示价": display_price,
            }
        )
    return {
        "group_id": competitor_group_id,
        "group_sales": group_sales,
        "price_type": price_type,
        "anchor_sku": anchor_sku_id,
        "display_price": display_price,
        "competitor_rows": competitor_rows,
        "competitor_full_rows": competitor_full_rows,
    }


def _single_rule_own_input_rows(record, context):
    source_record = record.get("_source", {})
    own_rows = [
        row
        for row in record.get("_own_rows", [])
        if row.get("_metrics") and valid_metrics(row)
    ]
    if not own_rows:
        return []
    own_multi = bool(record.get("_own_multi"))
    own_price_type = (
        "同售价多规格"
        if own_multi and same_price_group(own_rows, own=True)
        else "异售价多规格"
        if own_multi
        else ""
    )
    anchor = next(
        (row for row in own_rows if clean(row.get("_sku_role")) == "锚定品"),
        own_rows[0],
    )
    anchor_sku = clean(anchor.get("_sku"))
    anchor_price = anchor["_metrics"]["sale"]
    links = record.get("_selected_links", {})
    competitor_lookup = {
        clean(row.get("_sku")): row for row in context["competitor_rows"]
    }
    reference = record.get("_reference") or {}
    result = []
    for own_row in own_rows:
        own_source = own_row
        own_metrics = own_row["_metrics"]
        own_sku = clean(own_row.get("_sku"))
        linked_raw_sku = clean(links.get(own_sku))
        linked_competitor = competitor_lookup.get(linked_raw_sku)
        linked_synthetic_sku = ""
        if linked_competitor is not None:
            _, linked_synthetic_sku = _single_rule_competitor_ids(
                reference, linked_competitor
            )
        is_competitor_multi = bool(record.get("_competitor_multi"))
        result.append(
            {
                "商品编码": own_sku,
                "城市商品名称": clean(own_source.get("商品名称")),
                "规格": clean(own_source.get("规格")),
                "一级类目": clean(
                    own_source.get("一级分类") or own_source.get("一级类目")
                ),
                "二级类目": clean(
                    own_source.get("二级分类") or own_source.get("二级类目")
                ),
                "三级类目": clean(
                    own_source.get("三级分类") or own_source.get("三级类目")
                ),
                "商品大类": clean(own_source.get("大类")),
                "城市": clean(own_source.get("城市") or source_record.get("城市")),
                "门店名称": clean(
                    own_source.get("门店名称") or source_record.get("门店名称")
                ),
                "SPUID": clean(record.get("_group")),
                "我方售价": own_metrics["sale"],
                "我方进价": legacy.num(own_source.get("我方进价")),
                "我方交易额": legacy.num(own_source.get("交易额")),
                "我方销量": own_metrics["sales"],
                "我方活动价": own_metrics["activity"],
                "我方订单量": None,
                # 多竞对角色结果是单店文件，不含单竞对旧输入中的城市均值。
                # 商圈机会品仍使用原公式，仅以本店原值作为可复核的单店代理。
                "小仓城市店均销量": own_metrics["sales"],
                "小仓城市店均月订单量": None,
                "小仓城市活动价": own_metrics["activity"],
                "小仓城市店均交易额": legacy.num(own_source.get("交易额")),
                "城市一级标签": clean(own_source.get("城市一级标签")),
                # 多竞对输入没有稳定订单口径，一级和二级标签只使用销量。
                "_忽略订单量标签": "是",
                # UPC/唯一编码是已确认的同品证据；售价差仅作审计，不得二次否决严格匹配。
                "_强制竞对有效同品": "是" if linked_competitor is not None else "否",
                # 多竞对先按严格匹配选出主竞对商品组，再以我方商品组为单位做相对排名。
                # 该字段只覆盖竞争类型入口；单竞对各分支的活动价公式保持不变。
                "_相对SKU竞争类型覆盖": record.get(
                    "_sku_competition_state"
                ),
                "多规格/单规格": (
                    "多规格商品" if own_multi else "单规格商品"
                ),
                "多规格商品类型": own_price_type,
                "锚定品商品编码": anchor_sku if own_multi else "",
                "锚定品价格": anchor_price if own_multi else None,
                "竞对售价": (
                    linked_competitor["_metrics"]["sale"]
                    if linked_competitor is not None
                    else None
                ),
                "竞对活动价": (
                    linked_competitor["_metrics"]["activity"]
                    if linked_competitor is not None
                    else None
                ),
                "竞对销量": (
                    context["group_sales"]
                    if linked_competitor is not None
                    else None
                ),
                "匹配上的竞对商品编码": linked_synthetic_sku,
                "匹配上的竞对多规格商品id": (
                    context["group_id"] if is_competitor_multi else ""
                ),
                "匹配上的竞对多规格价格类型_组级": (
                    context["price_type"] if is_competitor_multi else ""
                ),
                "匹配上的竞对锚定品skuid_组级": (
                    context["anchor_sku"] if is_competitor_multi else ""
                ),
                "匹配上的竞对展示价_组级": (
                    context["display_price"] if is_competitor_multi else None
                ),
            }
        )
    return result


def attach_single_competitor_rule_results(records):
    """Run matched multi-competitor rows through the original single engine."""
    cache = {}
    failures = []
    for record in records:
        if (
            record.get("_type_no") not in {1, 3, 4, 5}
            or not record.get("_eligible")
        ):
            continue
        reference = record.get("_reference") or {}
        cache_key = (
            record.get("_group"),
            clean(reference.get("store")),
            clean(reference.get("group")),
        )
        if cache_key not in cache:
            context = _single_rule_group_context(record)
            own_inputs = (
                _single_rule_own_input_rows(record, context)
                if context is not None
                else []
            )
            if not own_inputs:
                cache[cache_key] = {}
            else:
                input_df = pd.DataFrame(own_inputs)
                competitor_full = pd.DataFrame(context["competitor_full_rows"])
                prepared = single_rules.prepare_type5_context(
                    input_df, competitor_full
                )
                prepared = single_rules.prepare_type4_context(prepared)
                cache[cache_key] = {
                    clean(item.get("商品编码")): item
                    for item in (
                        single_rules.map_row(row)
                        for _, row in prepared.iterrows()
                    )
                }
        record["_single_rule_result"] = cache[cache_key].get(record.get("_sku"))
        result = record.get("_single_rule_result")
        if result and clean(result.get("门店一级标签")) in VALID_SINGLE_PRIMARY_LABELS:
            record["_single_primary_label"] = clean(result.get("门店一级标签"))
        if not result or result.get("计算状态") != "已计算":
            failures.append(record.get("_sku"))
    return {
        "matched_rows": sum(
            record.get("_type_no") in {1, 3, 4, 5}
            and bool(record.get("_eligible"))
            for record in records
        ),
        "single_rule_failures": failures,
    }


def single_rule_action(record, competitor):
    result = record.get("_single_rule_result")
    if not result or result.get("计算状态") != "已计算":
        return None
    type_no = record.get("_type_no")
    factor_field = {
        1: "价格系数",
        3: "类型2价格系数",
        4: "第4类价格系数",
        5: "第5类价格系数",
    }[type_no]
    subtype_field = {
        1: "门店二级标签",
        3: "第3类细分",
        4: "第4类分类",
        5: "第5类分类",
    }[type_no]
    factor = legacy.num(result.get(factor_field))
    current_role = clean(
        result.get("第4类当前商品角色")
        if type_no == 4
        else result.get("第5类当前商品角色")
        if type_no == 5
        else ""
    )
    own_lead_minus_cent_override = (
        clean(result.get("我方领先竞对活动价减0.01覆盖")) == "是"
    )
    own_lead_state = clean(result.get("我方领先竞争状态"))
    focus_minus_cent_override = (
        clean(result.get("焦灼直接价减0.01覆盖")) == "是"
    )
    focus_factor_override = (
        clean(result.get("焦灼分档系数覆盖")) == "是"
    )
    if (
        type_no == 3
        and clean(result.get("类型2销量差值档位")) != "竞对明显领先"
        and not focus_factor_override
    ):
        factor = None
    if type_no in {4, 5} and current_role not in {
        "锚定品",
        "锚定品兼直接对标品",
    } and not focus_factor_override:
        factor = None
    if focus_factor_override:
        factor = legacy.num(result.get("焦灼价格系数"))
    base_candidate = legacy.num(result.get("基础活动价"))
    candidate = legacy.num(result.get("最终活动价2"))
    comp_metrics = competitor.get("_metrics") if competitor else None
    reference_target = (
        legacy.num(result.get("基础活动价"))
        if focus_factor_override
        else legacy.num(result.get("我方领先竞对活动价减0.01"))
        if own_lead_minus_cent_override
        else legacy.num(result.get("焦灼竞对活动价减0.01"))
        if focus_minus_cent_override
        else
        legacy.num(result.get("类型2竞对活动价"))
        if type_no == 3
        else legacy.num(result.get("第4类竞对活动价"))
        if type_no == 4
        else comp_metrics.get("activity")
        if comp_metrics
        else None
    )
    action_type = (
        "竞对活动价乘价格系数"
        if focus_factor_override
        else "竞对活动价减0.01元"
        if own_lead_minus_cent_override or focus_minus_cent_override
        else "竞对活动价乘价格系数" if factor is not None
        else "单竞对原规则绝对价格动作"
    )
    action = (
        f"焦灼/{clean(result.get('焦灼系数档位'))}/竞对活动价乘价格系数{factor}"
        if focus_factor_override
        else f"{own_lead_state}采用最终匹配竞对活动价-0.01元"
        if own_lead_minus_cent_override
        else "焦灼原等于我方或竞对活动价分支，采用最终匹配竞对活动价-0.01元"
        if focus_minus_cent_override
        else f"单竞对共用引擎/{result.get('七种类型')}/"
        f"{result.get(subtype_field) or result.get('门店二级标签')}"
    )
    adapter_note = (
        "；适配输入说明=原文件无城市活动价，按我方原活动价作为单店城市活动价代理"
        if clean(result.get("门店二级标签")) == "商圈机会品"
        else ""
    )
    return {
        "candidate": candidate,
        "base_candidate": base_candidate,
        "action": action,
        "action_type": action_type,
        "action_parameter": clean(result.get("全流程判断逻辑")) + adapter_note,
        "factor": factor,
        "subtype": result.get(subtype_field),
        "single_result": result,
        "converted": {
            "reference_target": reference_target,
            "target_rate": (
                1 - candidate / record["_sale"]
                if candidate is not None and record.get("_sale")
                else None
            ),
            "competitor_rate": comp_metrics.get("rate") if comp_metrics else None,
            "increment": None,
            "candidate": candidate,
            "base_candidate": base_candidate,
            "conversion_type": "单竞对共用引擎",
            "competitor_action_rate": comp_metrics.get("rate") if comp_metrics else None,
            "own_original_rate": (
                1 - record["_original_activity"] / record["_sale"]
                if record.get("_original_activity") is not None
                and record.get("_sale")
                else None
            ),
            "combine": None,
        },
    }


def price_record(record):
    if not record["_eligible"]:
        reason = (
            f"非{TARGET_BRAND}目标商品"
            if not record["_target"]
            else "下线商品不参与定价"
            if not record["_online"]
            else "无正式SPU，维持原活动价"
            if not record["_spu"]
            else "缺少商品组，维持原活动价"
            if not record["_group"]
            else "缺少有效售价，维持原活动价"
        )
        return preserve_result(record, record["_type_no"], record["_type_name"], reason, "不适用")

    type_no = record["_type_no"]
    type_name = record["_type_name"]
    reference = record["_reference"]
    if type_no in {2, 6}:
        return preserve_result(
            record,
            type_no,
            type_name,
            "未匹配严格竞对SKU，执行商圈SPU市场模型直接定价",
        )

    competitor = record.get("_selected_competitor")
    match_basis = record.get("_selected_match_basis")
    if competitor is None:
        return preserve_result(
            record,
            7,
            "异常数据",
            "已确认商品组关系但竞对商品池无有效SKU",
            "失败",
        )

    record["_linked_comp_sku"] = competitor["_sku"]
    record["_link_basis"] = match_basis
    comp_metrics = competitor["_metrics"]
    state = record["_competition_state"]
    single_action = single_rule_action(record, competitor)
    if single_action is None or single_action.get("candidate") is None:
        return preserve_result(
            record,
            7,
            "异常数据",
            "单竞对共用引擎未生成有效基础活动价",
            "失败",
        )
    candidate = single_action["candidate"]
    action = single_action["action"]
    action_type = single_action["action_type"]
    action_parameter = single_action["action_parameter"]
    factor = single_action["factor"]
    subtype = single_action["subtype"]
    converted = single_action["converted"]
    single_result = single_action["single_result"]

    action_target_rate = 1 - candidate / record["_sale"]
    add_on_rate = 0.0
    bumped_target_rate = action_target_rate
    add_on_reason = "严格复用单竞对最终活动价，不再执行多竞对后置加码"
    adjusted_target_rate = action_target_rate
    rate_floor = None
    floor_reason = "绝对活动价模式不执行竞对补贴率保护"
    risk = pricing_risk(record)
    rate_ceiling = None
    ceiling_reason = "严格复用单竞对最终活动价2，不再执行多竞对角色或净利率二次上限"
    candidate_after_bounds = candidate
    final_price = candidate
    if final_price is None:
        return preserve_result(record, 7, "异常数据", "活动价计算结果非法", "失败")
    competitor_rate = comp_metrics["rate"]
    target_rate = 1 - final_price / record["_sale"]
    reference_target = converted["reference_target"] if converted else None
    increment = target_rate - competitor_rate if competitor_rate is not None else None
    new_net = (
        (record["_sale"] - record["_cost"]) / record["_sale"]
        - record["_fee_rate"]
        - target_rate
        if record["_cost"] is not None and record["_fee_rate"] is not None
        else None
    )
    if final_price < record["_original_activity"] - 0.005:
        suggestion = "建议降活动价"
    elif final_price > record["_original_activity"] + 0.005:
        suggestion = "建议回收补贴"
    else:
        suggestion = "建议保持"
    logic = (
        f"规则版本={PROMPT_VERSION}；七类型={type_no}/{type_name}；子类型={subtype}；"
        f"我方商品组={'多规格' if record['_own_multi'] else '单规格'}，"
        f"竞对商品组={'多规格' if record['_competitor_multi'] else '单规格'}；"
        f"上游确认关系={reference['store']}/{reference['group']}；"
        f"SKU匹配={match_basis}，竞对SKU={competitor['_sku']}，角色={competitor.get('sku_role')}；"
        f"有效竞对商品组候选={record['_reference_candidate_count']}个；"
        f"候选排序={record['_reference_candidate_detail']}；"
        f"我方组销量={record['_group_sales']:.2f}，竞对组销量={record['_competitor_group_sales']:.2f}，"
        f"竞争状态={state}；原规则动作={action}；活动价动作类型={action_type}；"
    )
    if converted:
        logic += (
            f"竞对补贴率仅展示={legacy.pct(converted['competitor_rate'])}；"
            f"原活动价系数={factor}；竞对绝对参考目标价="
            f"{converted['reference_target'] if converted['reference_target'] is not None else '不适用'}；"
            f"单竞对引擎最终活动价2={converted['candidate']:.4f}；"
        )
    logic += f"单竞对原始计算说明={single_result.get('计算说明')}；"
    logic += (
        f"规则动作目标补贴率={legacy.pct(action_target_rate)}；"
        f"补贴率加码={legacy.pct(add_on_rate)}，说明={add_on_reason}；"
        f"加码后目标补贴率={legacy.pct(bumped_target_rate)}；"
        f"补贴率兜底={floor_reason}；"
        f"单竞对引擎内兜底后的最终活动价={single_result.get('最终活动价')}；"
        f"多竞对后置约束={ceiling_reason}；"
        f"最终目标补贴率={legacy.pct(adjusted_target_rate)}；"
        f"单竞对基础活动价={single_action['base_candidate']}；"
        f"单竞对最终活动价2及系统活动价={final_price:.2f}；"
        f"综合费率={legacy.pct(record['_fee_rate'])}，来源={record['_fee_source']}；"
        f"我方新补贴率={legacy.pct(target_rate)}；建议活动价下净利率={legacy.pct(new_net)}。"
    )
    return {
        "七类型编号": type_no,
        "七类型名称": type_name,
        "子类型": subtype,
        "竞争状态": state,
        "参考类型": reference["type"],
        "参考门店": reference["store"],
        "参考商品组编码": reference["group"],
        "参考商品组名称": clean(
            record["_source"].get("活动价参考商品组名称")
        ),
        "参考竞对SKU": competitor["_sku"],
        "竞对SKU角色": competitor.get("sku_role"),
        "竞对商品名称": clean(competitor.get("商品名称")),
        "竞对规格": clean(competitor.get("规格")),
        "竞对售价": comp_metrics["sale"],
        "竞对活动价": comp_metrics["activity"],
        "竞对补贴率": competitor_rate,
        "竞对销量修正值": comp_metrics["sales"],
        "我方商品组总销量": record["_group_sales"],
        "竞对商品组总销量": record["_competitor_group_sales"],
        "竞对候选商品组数": record["_reference_candidate_count"],
        "竞对候选商品组排序说明": record["_reference_candidate_detail"],
        "商品组匹配方式": reference["type"],
        "SKU匹配方式": match_basis,
        "原规则动作": action,
        "活动价动作类型": action_type,
        "活动价动作参数": action_parameter,
        "是否为系数动作": "是" if factor is not None else "否",
        "是否为补贴率转换动作": "否",
        "原活动价系数": factor,
        "原规则参考目标价": reference_target,
        "单竞对规则分类": single_result.get("七种类型"),
        "单竞对规则子类型": subtype,
        "单竞对原始基础活动价": single_action["base_candidate"],
        "单竞对原始最终活动价2": candidate,
        "单竞对原始计算说明": single_result.get("计算说明"),
        "我方领先竞对活动价减0.01覆盖": single_result.get("我方领先竞对活动价减0.01覆盖"),
        "我方领先竞争状态": single_result.get("我方领先竞争状态"),
        "我方领先竞对活动价": single_result.get("我方领先竞对活动价"),
        "我方领先竞对活动价减0.01": single_result.get("我方领先竞对活动价减0.01"),
        "焦灼分档系数覆盖": single_result.get("焦灼分档系数覆盖"),
        "焦灼销量差（竞对-我方）": single_result.get("焦灼销量差（竞对-我方）"),
        "焦灼系数档位": single_result.get("焦灼系数档位"),
        "焦灼价格系数": single_result.get("焦灼价格系数"),
        "焦灼参考竞对活动价": single_result.get("焦灼参考竞对活动价"),
        "焦灼直接价减0.01覆盖": single_result.get("焦灼直接价减0.01覆盖"),
        "焦灼直接价原分支": single_result.get("焦灼直接价原分支"),
        "焦灼竞对活动价": single_result.get("焦灼竞对活动价"),
        "焦灼竞对活动价减0.01": single_result.get("焦灼竞对活动价减0.01"),
        "规则动作目标补贴率": action_target_rate,
        "补贴率加点": add_on_rate,
        "活动价加点": add_on_rate,
        "加码后目标补贴率": bumped_target_rate,
        "补贴率兜底下限": rate_floor,
        "补贴率兜底原因": floor_reason,
        "补贴率上限": rate_ceiling,
        "补贴率上限原因": ceiling_reason,
        "净利率底线": risk["min_net_margin"],
        "综合费率": record["_fee_rate"],
        "我方毛利率": risk["gross_margin"],
        "净利率底线价": risk["floor_price"],
        "净利率补贴率上限": risk["net_cap"],
        "净利率兜底状态": risk["status"],
        "角色补贴率上限": risk["role_cap"],
        "目标补贴率": target_rate,
        "相对竞对补贴率增量": increment,
        "候选活动价": candidate_after_bounds,
        "售价封顶后活动价": final_price,
        "系统活动价": final_price,
        "建议活动价": final_price,
        "建议补贴率": target_rate,
        "我方新补贴率": target_rate,
        "建议活动价下净利率": new_net,
        "建议动作": suggestion,
        "活动价测算详细逻辑": logic,
        "最终规则状态": "通过",
    }


def durable_72cell_role_risk(record):
    """Apply the durable capacity-role floor plus the long-tail subsidy cap."""
    sale = record.get("_sale")
    cost = record.get("_cost")
    fee_rate = record.get("_fee_rate")
    capacity = normalize_sales_tier(record.get("_capacity"))
    role = legacy.normalize_role(record.get("_role"))
    band = price_band_label(sale)
    min_net_margin = None
    floor_scope = ""
    if (
        NET_MARGIN_FLOOR_ENABLED
        and DURABLE_NET_MARGIN_FLOOR_ENABLED
        and sale
        and band
    ):
        min_net_margin, _ = matrix_rate(
            DURABLE_NET_MARGIN_FLOOR_RATES,
            capacity,
            role,
            sale,
        )
        floor_scope = f"{capacity or '容量缺失'}/{role or '角色缺失'}/{band}"

    floor_price = None
    net_cap = None
    if (
        min_net_margin is not None
        and sale is not None
        and sale > 0
        and cost is not None
        and fee_rate is not None
    ):
        floor_price = cost + sale * (fee_rate + min_net_margin)
        net_cap = min(max(1 - floor_price / sale, 0.0), 1.0)
        net_status = (
            f"命中{floor_scope}净利率底线={min_net_margin:.0%}；"
            f"底线价={floor_price:.4f}，补贴率上限={net_cap:.2%}"
        )
    elif not NET_MARGIN_FLOOR_ENABLED or not DURABLE_NET_MARGIN_FLOOR_ENABLED:
        net_status = "本次选择净利率不兜底版"
    elif min_net_margin is None:
        net_status = f"{floor_scope or '容量、角色或售价带缺失'}矩阵格为空，不执行净利率兜底"
    elif cost is None:
        net_status = "缺少我方进价，净利率底线不适用"
    elif fee_rate is None:
        net_status = "缺少综合费率，净利率底线不适用"
    else:
        net_status = "净利率底线不适用"

    caps = []
    if net_cap is not None:
        caps.append(("净利率底线", net_cap))
    if role == "SPU长尾商品组":
        caps.append(
            (
                "耐用SPU长尾20%补贴率上限",
                DURABLE_LONGTAIL_MAX_SUBSIDY_RATE,
            )
        )
    if caps:
        cap_name, effective_cap = min(caps, key=lambda item: item[1])
        cap_reason = "；".join(
            f"{name}={value:.2%}" for name, value in caps
        ) + f"；最终采用{cap_name}"
    else:
        effective_cap = None
        cap_reason = "SPU引流/常规无独立补贴率上限，仅受容量角色净利率底线约束"
    gross_margin = (
        (sale - cost) / sale
        if sale is not None and sale > 0 and cost is not None
        else None
    )
    return {
        "min_net_margin": min_net_margin,
        "gross_margin": gross_margin,
        "floor_price": floor_price,
        "net_cap": net_cap,
        "role_cap": (
            DURABLE_LONGTAIL_MAX_SUBSIDY_RATE
            if role == "SPU长尾商品组"
            else None
        ),
        "effective_cap": effective_cap,
        "status": net_status,
        "cap_reason": cap_reason,
    }


def durable_factor_value(factor_key, sale):
    """Return one a-f factor for the SKU's own-price band."""
    index = factor_band(sale)
    values = DURABLE_PRICE_FACTOR_TABLE.get(factor_key)
    if index is None or values is None:
        return None
    return values[index]


def durable_matrix_factor_key(capacity, state, role, matched):
    relation = "匹配竞对" if matched else "未匹配竞对"
    return DURABLE_72CELL_MATRIX_FACTOR_KEYS.get(
        (capacity, state, role, relation)
    )


def durable_reference_action(reference_activity, factor_key, sale):
    """Apply one matrix key to an absolute reference activity price."""
    if reference_activity is None or reference_activity <= 0:
        return None
    if factor_key == "g":
        candidate = max(reference_activity - 0.01, 0.01)
        return {
            "candidate": candidate,
            "factor": candidate / reference_activity,
            "action": "参考活动价-0.01元",
        }
    factor = durable_factor_value(factor_key, sale)
    if factor is None:
        return None
    return {
        "candidate": reference_activity * factor,
        "factor": factor,
        "action": f"参考活动价×{factor_key}档价格系数{factor:.2f}",
    }


def durable_order_report_reference_action(record):
    """Return the order-report-derived own original activity for h cells."""
    source = record.get("_source") or {}
    sale = legacy.num(record.get("_sale"))
    original_activity = legacy.num(record.get("_original_activity"))
    original_amount = legacy.num(
        source.get("订单商品原价金额")
        or source.get("商品原价金额")
        or source.get("原价金额")
    )
    subsidy_amount = legacy.num(
        source.get("商品商家补贴")
        or source.get("我方补贴额")
        or source.get("商家商品补贴")
        or source.get("商家补贴")
    )
    if sale is None or sale <= 0 or original_activity is None:
        return None
    candidate = min(max(original_activity, 0.01), sale)
    unit_subsidy = (
        subsidy_amount / original_amount
        if original_amount is not None
        and original_amount > 0
        and subsidy_amount is not None
        and subsidy_amount >= 0
        else legacy.num(source.get("单品补贴额"))
    )
    source_label = clean(source.get("原活动价来源")) or "我方原活动价"
    return {
        "candidate": candidate,
        "factor": candidate / sale,
        "action": "h档直接采用我方原活动价",
        "detail": (
            f"商品商家补贴={subsidy_amount}，商品原价金额={original_amount}，"
            f"单品补贴额=R/O={unit_subsidy}；"
            f"我方原活动价=我方售价-单品补贴额={candidate:.6f}；"
            f"来源={source_label}"
        ),
    }


def durable_72cell_matched_action(
    record,
    competitor,
    state,
    role,
    capacity=None,
):
    """Legacy six-class helper retained for historical audits, not current pricing."""
    metrics = competitor.get("_metrics") or {}
    comp_activity = legacy.num(metrics.get("activity"))
    if comp_activity is None:
        return None
    sku_state = normalize_sku_competition_state(
        record.get("_sku_competition_state")
    )
    sku_factor_key = DURABLE_SKU_STATE_FACTOR_KEYS.get(sku_state)
    sku_factor = durable_factor_value(sku_factor_key, record.get("_sale"))
    if sku_factor is None:
        return None
    sku_candidate = comp_activity * sku_factor
    return {
        "candidate": sku_candidate,
        "action": f"竞对活动价×SKU竞争{sku_factor_key}档价格系数",
        "factor": sku_factor,
        "sku_factor_key": sku_factor_key,
        "sku_factor": sku_factor,
        "matrix_factor_key": None,
        "matrix_factor": None,
        "detail": (
            f"SKU竞争类型={sku_state}，系数档={sku_factor_key}，"
            f"价格系数={sku_factor:.2f}；竞对活动价={comp_activity}；"
            f"候选价={sku_candidate:.4f}；匹配SKU不再读取SPU容量矩阵系数"
        ),
    }


def apply_durable_72cell_pricing(record):
    """Apply current durable rules after the shared single-competitor engine."""
    if record.get("_big_category") != "耐用" or not record.get("_eligible"):
        return record.get("_result")

    result = record.get("_result") or {}
    sale = record.get("_sale")
    current = record.get("_original_activity")
    current = sale if current is None else current
    capacity = normalize_sales_tier(record.get("_capacity"))
    state = normalize_competition_state(record.get("_gap"))
    sku_state = normalize_sku_competition_state(
        record.get("_sku_competition_state")
    )
    role = legacy.normalize_role(record.get("_role"))
    type_no = record.get("_type_no")
    type_name = record.get("_type_name")
    competitor = record.get("_selected_competitor")
    matched = bool(type_no in {1, 3, 4, 5} and competitor is not None)
    comp_metrics = competitor.get("_metrics") if matched and competitor else {}
    comp_activity = legacy.num(comp_metrics.get("activity")) if comp_metrics else None
    single_base_price = legacy.num(result.get("单竞对原始基础活动价"))
    single_factor = legacy.num(result.get("原活动价系数"))
    single_subtype = clean(
        result.get("单竞对规则子类型") or result.get("子类型")
    )
    single_competition_state = clean(result.get("竞争状态")) or state
    fallback = False
    factor = None
    sku_factor_key = None
    sku_factor = None
    matrix_factor_key = (
        None
        if matched
        else durable_matrix_factor_key(capacity, state, role, False)
    )
    matrix_factor = None
    relation = "匹配竞对" if matched else "未匹配竞对"
    matrix_cell = (
        f"{capacity or '容量缺失'}/{state or '竞争类型缺失'}/"
        f"{role or '角色缺失'}/{relation}/{matrix_factor_key or '档位缺失'}"
    )

    if (
        capacity not in {"高容量SPU", "中容量SPU", "低容量SPU"}
        or role
        not in {
            "SPU引流商品组",
            "SPU常规商品组",
            "SPU长尾商品组",
        }
        or (not matched and (not state or not matrix_factor_key))
    ):
        raw_price = current
        action = "耐用容量、竞争类型、角色或未匹配矩阵档位缺失，保留当前活动价"
        action_detail = "统一净利率矩阵或未匹配容量矩阵的前置字段缺失"
        source = "保留当前活动价"
        fallback = True
    elif matched:
        if sku_state == "SKU竞对焦灼" and comp_activity is not None:
            raw_price = comp_activity * DURABLE_COMPETITOR_FOCUS_ACTIVITY_FACTOR
            action = "竞对焦灼：竞对活动价×0.97"
            action_detail = (
                f"天津之眼两阶段相对竞争分类=SKU竞对焦灼；"
                f"竞对活动价={comp_activity}；"
                f"焦灼统一系数={DURABLE_COMPETITOR_FOCUS_ACTIVITY_FACTOR:.2f}；"
                f"候选价={raw_price:.6f}"
            )
            factor = DURABLE_COMPETITOR_FOCUS_ACTIVITY_FACTOR
            sku_factor_key = "焦灼97%"
            sku_factor = DURABLE_COMPETITOR_FOCUS_ACTIVITY_FACTOR
            matrix_factor_key = None
            matrix_factor = None
            matrix_cell = "匹配竞对/天津之眼两阶段相对竞争/竞对焦灼97%"
            source = "严格匹配竞对商品组总销量最高候选/竞对焦灼97%动作"
        elif single_base_price is None or single_base_price <= 0:
            raw_price = current
            action = "单竞对1/3/4/5共用引擎基础活动价无效，保留当前活动价"
            action_detail = "严格匹配存在，但单竞对共用引擎未生成有效基础活动价"
            source = "保留当前活动价"
            matrix_cell = "匹配竞对/单竞对共用引擎异常"
            fallback = True
        else:
            raw_price = single_base_price
            action = clean(result.get("原规则动作")) or "单竞对1/3/4/5基础活动价"
            action_detail = clean(result.get("活动价动作参数")) or clean(
                result.get("单竞对原始计算说明")
            )
            factor = single_factor
            matrix_factor_key = None
            matrix_factor = None
            matrix_cell = (
                f"匹配竞对/单竞对类型{type_no}/"
                f"{single_subtype or '子类型未命名'}"
            )
            source = "严格匹配竞对商品组总销量最高候选/单竞对1/3/4/5共用引擎"
    else:
        if matrix_factor_key == "h":
            order_action = durable_order_report_reference_action(record)
            if order_action is None:
                raw_price = current
                action = "h档我方原活动价无效，保留当前活动价"
                action_detail = "我方原活动价缺失或无效"
                source = "保留当前活动价"
                matrix_cell = "未匹配h档我方原活动价"
                fallback = True
            else:
                raw_price = order_action["candidate"]
                factor = order_action["factor"]
                matrix_factor = order_action["factor"]
                action = order_action["action"]
                action_detail = order_action["detail"]
                source = "我方原活动价"
        else:
            original_activity = legacy.num(record.get("_original_activity"))
        if (
            matrix_factor_key != "h"
            and original_activity is not None
            and sale
            and 0.01 <= original_activity <= sale
        ):
            original_action = durable_reference_action(
                original_activity,
                matrix_factor_key,
                sale,
            )
            if original_action is None:
                raw_price = current
                action = "我方原活动价矩阵动作无效，保留当前活动价"
                action_detail = "我方原活动价有效，但价格系数档位无法解析"
                source = "保留当前活动价"
                fallback = True
            else:
                raw_price = original_action["candidate"]
                factor = original_action["factor"]
                matrix_factor = original_action["factor"]
                action = original_action["action"]
                action_detail = (
                    f"我方原活动价={original_activity}；"
                    f"SPU容量矩阵档={matrix_factor_key}；"
                    f"矩阵等效系数={matrix_factor:.6f}"
                )
                source = "我方原活动价"
        elif matrix_factor_key != "h":
            raw_price = current
            action = "我方原活动价无效，保留当前活动价"
            action_detail = "我方原活动价缺失或超出[0.01,我方售价]"
            source = "保留当前活动价"
            matrix_cell = "未匹配我方原活动价"
            fallback = True

    raw_price = round_price(raw_price, sale)
    if raw_price is None:
        raw_price = round_price(current, sale)
        fallback = True
    raw_rate = 1 - raw_price / sale if sale and raw_price is not None else None
    risk = durable_72cell_role_risk(record)
    cap = None if fallback else risk["effective_cap"]
    final_price = round_price_with_rate_bounds(
        raw_price,
        sale,
        rate_ceiling=cap,
    )
    target_rate = 1 - final_price / sale if sale and final_price is not None else None
    net_trigger = bool(
        not fallback
        and raw_rate is not None
        and risk["net_cap"] is not None
        and raw_rate > risk["net_cap"] + 1e-9
        and final_price > raw_price + 1e-9
    )
    subsidy_trigger = bool(
        not fallback
        and role == "SPU长尾商品组"
        and raw_rate is not None
        and raw_rate > DURABLE_LONGTAIL_MAX_SUBSIDY_RATE + 1e-9
        and final_price > raw_price + 1e-9
    )
    competitor_rate = comp_metrics.get("rate") if comp_metrics else None
    new_net = (
        (sale - record["_cost"]) / sale - record["_fee_rate"] - target_rate
        if sale
        and record.get("_cost") is not None
        and record.get("_fee_rate") is not None
        and target_rate is not None
        else None
    )
    suggestion = (
        "建议降活动价"
        if final_price < current - 0.005
        else "建议回收补贴"
        if final_price > current + 0.005
        else "建议保持"
    )
    reference = record.get("_reference") or {}
    logic = (
        f"规则版本={PROMPT_VERSION}；七类型={type_no}/{type_name}；"
        f"我方商品组={record.get('_group') or '无'}，角色={role}；"
        f"竞争状态={single_competition_state if matched else state or '缺失'}；"
        f"SPU容量={capacity or '缺失'}；SPU竞争类型={state or '缺失'}；"
        f"SKU竞争类型={sku_state or '不适用'}；"
        f"SKU方向池排名={record.get('_sku_competition_rank') or '不适用'}/"
        f"{record.get('_sku_competition_pool_size') or '不适用'}；矩阵格={matrix_cell}；"
        f"SKU阶段候选池={record.get('_sku_competition_candidate_scope') or '不适用'}；"
        f"SKU阶段排名={record.get('_sku_competition_stage_rank') or '不适用'}/"
        f"{record.get('_sku_competition_stage_pool_size') or '不适用'}；"
        f"竞对/我方销量倍数={record.get('_sku_competition_sales_ratio')}；"
        f"SKU天津之眼相对竞争标签={sku_state or '不适用'}；"
        f"SPU容量矩阵档="
        f"{'不参与匹配SKU定价' if matched else matrix_factor_key or '缺失'}，"
        f"系数={matrix_factor}；"
        f"单竞对原规则价格系数={factor}；"
        f"原规则动作={action}；动作说明={action_detail}；定价来源={source}；"
        f"模型原始活动价={raw_price}，原始目标补贴率={legacy.pct(raw_rate)}；"
        f"净利率兜底={risk['status']}；补贴率上限={risk['cap_reason']}；"
        f"系统活动价={final_price}；我方新补贴率={legacy.pct(target_rate)}；"
        f"建议活动价下净利率={legacy.pct(new_net)}。"
    )
    result.update(
        {
            "耐用72格双系数矩阵版本": "否",
            "耐用匹配SKU单系数版本": "否",
            "耐用匹配SKU单竞对1345复用版本": "是",
            "耐用匹配SKU天津之眼两阶段版本": "是",
            "活动价矩阵格": matrix_cell,
            "七类型编号": type_no,
            "七类型名称": type_name,
            "子类型": matrix_cell,
            "竞争状态": single_competition_state if matched else state,
            "SPU竞争类型": state,
            "SKU竞争类型": sku_state if matched else None,
            "参考类型": source,
            "参考门店": clean(reference.get("store")) if matched else None,
            "参考商品组编码": clean(reference.get("group")) if matched else None,
            "参考竞对SKU": competitor.get("_sku") if matched else None,
            "竞对SKU角色": competitor.get("sku_role") if matched else None,
            "竞对商品名称": clean(competitor.get("商品名称")) if matched else None,
            "竞对规格": clean(competitor.get("规格")) if matched else None,
            "竞对售价": comp_metrics.get("sale") if comp_metrics else None,
            "竞对活动价": comp_metrics.get("activity") if comp_metrics else None,
            "竞对补贴率": competitor_rate,
            "竞对销量修正值": record.get("_competitor_group_sales") if matched else None,
            "商品组匹配方式": reference.get("type") if matched else None,
            "SKU匹配方式": record.get("_selected_match_basis") if matched else None,
            "原规则动作": action,
            "活动价动作类型": "天津之眼两阶段严格匹配与未匹配原活动价容量矩阵",
            "活动价动作参数": action_detail,
            "是否为系数动作": "是" if factor is not None else "否",
            "是否为补贴率转换动作": "否",
            "SKU竞争系数档": sku_factor_key,
            "SKU竞争价格系数": sku_factor,
            "SPU容量矩阵系数档": matrix_factor_key,
            "SPU容量矩阵价格系数": matrix_factor,
            "SPU容量矩阵是否参与匹配SKU定价": (
                "仅参与统一净利率兜底，不参与基础活动价" if matched else "不适用"
            ),
            "最终生效等效价格系数": factor,
            "原活动价系数": factor,
            "原规则参考目标价": raw_price,
            "规则动作候选活动价": raw_price,
            "规则动作目标补贴率": raw_rate,
            "补贴率加点": None,
            "活动价加点": None,
            "加码后目标补贴率": raw_rate,
            "补贴率兜底下限": None,
            "补贴率兜底原因": "基础活动价不设竞对补贴率下限；统一执行SPU容量×商品组角色净利率矩阵及长尾20%上限",
            "补贴率上限": cap,
            "补贴率上限原因": risk["cap_reason"],
            "净利率底线": risk["min_net_margin"],
            "综合费率": record.get("_fee_rate"),
            "我方毛利率": risk["gross_margin"],
            "净利率底线价": risk["floor_price"],
            "净利率补贴率上限": risk["net_cap"],
            "净利率兜底状态": risk["status"],
            "角色补贴率上限": risk["role_cap"],
            "北京活动价是否用于本次定价": "否",
            "我方原活动价是否用于本次定价": (
                "由单竞对1/3/4/5原规则决定" if matched else "是"
            ),
            "模型原始目标补贴率": raw_rate,
            "模型原始活动价": raw_price,
            "模型约束后目标补贴率": target_rate,
            "历史活动价是否参与模型": (
                "作为未匹配容量矩阵参考基准"
                if not matched
                else "由单竞对1/3/4/5原规则决定"
            ),
            "目标补贴率": target_rate,
            "相对竞对补贴率增量": (
                target_rate - competitor_rate
                if target_rate is not None and competitor_rate is not None
                else None
            ),
            "候选活动价": raw_price,
            "售价封顶后活动价": final_price,
            "系统活动价": final_price,
            "建议活动价": final_price,
            "建议补贴率": target_rate,
            "我方新补贴率": target_rate,
            "建议活动价下净利率": new_net,
            "建议动作": suggestion,
            "活动价测算详细逻辑": logic,
            "是否净利率兜底": "是" if net_trigger else "否",
            "是否补贴率兜底": "是" if subsidy_trigger else "否",
            "最终规则状态": "通过",
        }
    )
    return result


def base_output(record):
    row = record["_source"]
    old_rate = (
        1 - record["_original_activity"] / record["_sale"]
        if record["_sale"] and record["_original_activity"] is not None
        else None
    )
    durable_role = legacy.normalize_role(record.get("_role"))
    durable_primary_label = {
        "SPU引流商品组": "门店引流",
        "SPU常规商品组": "门店常规",
        "SPU长尾商品组": "门店长尾",
    }.get(durable_role)
    use_durable_fixed_role = bool(
        record.get("_big_category") == "耐用" and durable_primary_label
    )
    return {
        "原表行号": row["_row"],
        "商品编码": record["_sku"],
        "所属商品组编码": record["_group"],
        "正式SPU": record["_spu"],
        "大类": clean(row.get("大类")),
        "一级分类": clean(row.get("一级分类")),
        "二级分类": clean(row.get("二级分类")),
        "三级分类": clean(row.get("三级分类")),
        "商品名称": clean(row.get("商品名称")),
        "规格": clean(row.get("规格")),
        "商品组角色": record["_role"],
        "SKU口径": record["_sku_role"],
        "我方售价": record["_sale"],
        "我方进价": record["_cost"],
        "原活动价": record["_original_activity"],
        "原补贴率": old_rate,
        "北京活动价": record.get("_beijing_activity"),
        "北京活动开始时间": record.get("_beijing_activity_start"),
        "北京活动价源文件行号": record.get("_beijing_activity_source_row"),
        "北京活动价匹配状态": record.get("_beijing_activity_match_status"),
        "我方销量": legacy.safe_num(row.get("我方销量")),
        "交易额": legacy.safe_num(row.get("交易额")),
        "目标品牌": TARGET_BRAND,
        "城市": clean(row.get("城市")),
        "城市一级标签": clean(row.get("城市一级标签")),
        "城市一级标签匹配状态": clean(row.get("城市一级标签匹配状态")),
        "城市一级标签来源": clean(row.get("城市一级标签来源")),
        "门店一级标签": (
            durable_primary_label
            if use_durable_fixed_role
            else resolved_single_primary_label(record)
        ),
        "门店二级标签": (
            durable_role
            if use_durable_fixed_role
            else resolved_single_secondary_label(record)
        ),
        "门店一级标签判断规则": (
            "耐用固定基准角色按门店上线商品组配额动态落店；活动价直接使用最终商品组角色"
            if use_durable_fixed_role
            else single_primary_rule_description(record)
        ),
        "综合费率金额": record.get("_fee_amount"),
        "综合费率来源": record.get("_fee_source"),
        "是否目标品牌商品": "是" if record["_target"] else "否",
        "是否上线": "是" if record["_online"] else "否",
        "规则版本": PROMPT_VERSION,
        "净利率版本": (
            "净利率兜底版"
            if NET_MARGIN_FLOOR_ENABLED
            else "净利率不兜底版"
        ),
        "SPU容量": record["_capacity"],
        "SPU净利率标签": record["_margin"],
        "竞争差值档位": record["_gap"],
        "SPU竞争类型": normalize_competition_state(record.get("_gap")),
        "SKU竞争类型": record.get("_sku_competition_state"),
        "SKU竞争方向池": record.get("_sku_competition_direction"),
        "SKU竞争方向池排名": record.get("_sku_competition_rank"),
        "SKU竞争方向池规模": record.get("_sku_competition_pool_size"),
        "SKU竞争方向池分位": record.get("_sku_competition_percentile"),
        "SKU竞对我方销量倍数": record.get("_sku_competition_sales_ratio"),
        "SKU竞争阶段候选池": record.get("_sku_competition_candidate_scope"),
        "SKU竞争阶段排名": record.get("_sku_competition_stage_rank"),
        "SKU竞争阶段池规模": record.get("_sku_competition_stage_pool_size"),
        "SKU竞争判断单位": record.get("_sku_competition_unit"),
        "SKU竞争判断商品组": record.get("_sku_competition_group"),
        "SKU我方销量": record.get("_sku_own_competition_sales"),
        "SKU竞对销量": record.get("_sku_competitor_sales"),
        "SKU竞对领先销量": record.get("_sku_competitor_lead_sales"),
        "SKU我方领先销量": record.get("_sku_own_lead_sales"),
    }


def sku_competition_audit(record):
    if (
        not record.get("_eligible")
        or record.get("_big_category") != "耐用"
        or record.get("_type_no") not in {1, 3, 4, 5}
        or record.get("_selected_competitor") is None
    ):
        return "不适用：非耐用严格匹配SKU"
    state = normalize_sku_competition_state(
        record.get("_sku_competition_state")
    )
    rank = record.get("_sku_competition_rank")
    pool_size = record.get("_sku_competition_pool_size")
    sales_ratio = record.get("_sku_competition_sales_ratio")
    stage_rank = record.get("_sku_competition_stage_rank")
    stage_pool_size = record.get("_sku_competition_stage_pool_size")
    own_sales = legacy.safe_num(record.get("_sku_own_competition_sales"))
    competitor_sales = legacy.safe_num(record.get("_sku_competitor_sales"))
    if state is None or rank is None or pool_size is None or pool_size <= 0:
        return "失败：耐用严格匹配SKU缺少天津之眼相对标签、排名或方向池规模"
    if rank < 1 or rank > pool_size:
        return "失败：SKU竞争方向池排名越界"
    if competitor_sales >= own_sales:
        if sales_ratio is None or stage_rank is None or stage_pool_size is None:
            return "失败：竞对领先商品组缺少销量倍数或阶段排名"
        strong_hit = bool(
            rank <= math.ceil(pool_size * DURABLE_COMPETITOR_STRONG_TOP_SHARE)
            and sales_ratio >= DURABLE_COMPETITOR_STRONG_RATIO
        )
        weak_hit = bool(
            not strong_hit
            and stage_rank
            <= math.ceil(
                stage_pool_size
                * DURABLE_COMPETITOR_WEAK_TOP_SHARE_OF_REMAINDER
            )
            and sales_ratio >= DURABLE_COMPETITOR_WEAK_RATIO
        )
        expected = (
            "SKU竞对强领先"
            if strong_hit
            else "SKU竞对弱领先"
            if weak_hit
            else "SKU竞对焦灼"
        )
    else:
        expected = (
            "SKU我方强领先"
            if rank <= math.ceil(pool_size * 0.20)
            else "SKU我方弱领先"
        )
    if state != expected:
        return f"失败：SKU天津之眼相对标签应为{expected}，实际为{state}"
    return "通过：竞对领先池按两阶段排名与销量倍数分类，我方领先池按20%分类，组内SKU一致继承"


def resolved_own_lead_state_for_audit(result):
    sku_state = clean(result.get("SKU竞争类型"))
    if sku_state:
        return {
            "SKU我方强领先": "我方强领先",
            "SKU我方弱领先": "我方弱领先",
        }.get(sku_state, "")
    single_state = clean(result.get("我方领先竞争状态"))
    if single_state in {"我方弱领先", "我方强领先"}:
        return single_state
    competition_state = clean(result.get("竞争状态"))
    return (
        competition_state
        if competition_state in {"我方弱领先", "我方强领先"}
        else ""
    )


def build_audit(record):
    result = record["_result"]
    passed = result["最终规则状态"] != "失败"
    type_no = result["七类型编号"]
    coefficient = result["是否为系数动作"] == "是"
    action = clean(result.get("原规则动作"))
    converted_action = result.get("是否为补贴率转换动作") == "是"
    action_candidate_price = result.get("规则动作候选活动价")
    if action_candidate_price is None:
        action_candidate_price = result.get("候选活动价")
    if result.get("参考竞对SKU"):
        competitor_action_check = (
            "通过：已按竞对绝对活动价计算"
            if not converted_action and action_candidate_price is not None
            else f"失败：匹配竞对动作仍使用补贴率转换={action}"
        )
    elif converted_action:
        competitor_action_check = f"失败：当前版本不允许补贴率转换动作={action}"
    elif action == "商圈SPU市场模型直接定价":
        competitor_action_check = "通过：类型2/6已按商圈SPU市场模型直接计算"
    elif action in {
        "保留原活动价",
        "缺少成本或综合费率-保留原活动价",
    }:
        competitor_action_check = "不适用：我方绝对价格动作，不依赖竞对售价"
    else:
        competitor_action_check = f"失败：未登记动作={action or '空值'}"
    competitor_has_anchor = any(
        row.get("sku_role") == "锚定品" and valid_metrics(row)
        for row in record["_competitor_rows"]
    )
    strict_sku_match = bool(
        result.get("参考竞对SKU")
        and clean(result.get("SKU匹配方式"))
        in {
            "UPC严格一致",
            "UPC严格匹配",
            "唯一编码严格映射",
            "映射关系严格匹配",
        }
    )
    if result["最终规则状态"] == "不适用":
        anchor_check = "不适用：该SKU不参与活动价计算"
        source_check = "不适用：该SKU不参与活动价计算"
    elif (
        record["_sku_role"] == "锚定品"
        and record["_reference"]
        and record["_competitor_multi"]
        and not competitor_has_anchor
    ):
        anchor_check = "不适用：竞对多规格商品组无有效锚定SKU"
        source_check = "通过" if result.get("参考门店") else "失败：缺少来源"
    else:
        anchor_check = (
            "通过：逐SKU严格关系优先于锚定角色偏好"
            if strict_sku_match
            else "通过"
            if record["_sku_role"] != "锚定品"
            or not record["_reference"]
            or result.get("竞对SKU角色") in {"锚定品", "单规格"}
            else "失败：锚定品未优先对标锚定品"
        )
        source_check = (
            "通过"
            if (
                type_no in {2, 6}
                or (
                    result.get("参考门店")
                    and result.get("竞对候选商品组数", 0) >= 1
                    and result.get("竞对候选商品组排序说明")
                )
            )
            else "失败：未按UPC或唯一编码严格匹配确定对标SKU"
        )
    role = legacy.normalize_role(record.get("_role"))
    target_rate = audit_effective_target_rate(result)
    competitor_rate = result.get("竞对补贴率")
    floor_check = "通过：竞对补贴率保护已取消；竞对补贴率仅作审计展示"
    if not record.get("_eligible") or type_no not in {2, 6}:
        unmatched_reference_check = "不适用：非参与定价的类型2/6商品"
    elif (
        action == "商圈SPU市场模型直接定价"
        and result.get("模型原始目标补贴率") is not None
        and result.get("模型原始活动价") is not None
        and result.get("历史活动价是否参与模型") == "否"
    ):
        unmatched_reference_check = "通过：市场模型直接定价，历史活动价未参与"
    else:
        unmatched_reference_check = "失败：类型2/6未生成市场模型价或仍受历史活动价影响"
    risk = pricing_risk(record)
    if type_no in {1, 3, 4, 5} and record.get("_eligible"):
        ceiling_check = "不适用：已匹配商品由单竞对引擎内部完成净利率与角色兜底"
    elif not NET_MARGIN_FLOOR_ENABLED:
        ceiling_check = "通过：本次选择净利率不兜底版，主动跳过净利率终审"
    elif not record.get("_eligible"):
        ceiling_check = "不适用：非参与定价商品"
    elif not risk.get("scope_applies") or risk.get("min_net_margin") is None:
        ceiling_check = "不适用：当前SKU未命中净利率矩阵"
    elif record.get("_cost") is None or record.get("_fee_rate") is None:
        ceiling_check = "通过：缺少进价或综合费率，已保留基础活动价并明确标记"
    elif risk.get("net_cap") is None:
        ceiling_check = "失败：命中净利率矩阵但未生成补贴率上限"
    elif target_rate is None or target_rate > risk["net_cap"] + 1e-9:
        ceiling_check = f"失败：目标补贴率高于净利率补贴率上限{risk['net_cap']:.2%}"
    else:
        ceiling_check = "通过"
    if not record.get("_eligible") or type_no in {2, 6, 7}:
        matched_competitor_check = "不适用：无有效竞对SKU或异常数据"
    elif result.get("参考竞对SKU") and action == "保留原活动价":
        matched_competitor_check = "失败：已有有效竞对SKU却保留原活动价"
    elif result.get("参考竞对SKU"):
        matched_competitor_check = "通过"
    else:
        matched_competitor_check = "失败：有竞对类型但未输出参考竞对SKU"
    if not record.get("_eligible") or type_no not in {1, 3, 4, 5}:
        shared_engine_check = "不适用：非严格匹配类型1/3/4/5"
    elif (
        result.get("单竞对原始基础活动价") is None
        or result.get("单竞对原始最终活动价2") is None
        or not clean(result.get("单竞对规则分类"))
        or not clean(result.get("活动价动作类型"))
        or not clean(result.get("活动价动作参数"))
    ):
        shared_engine_check = "失败：未完整复用单竞对引擎或缺少动作审计字段"
    elif coefficient and result.get("原活动价系数") is None:
        shared_engine_check = "失败：单竞对原规则为系数动作但系数为空"
    elif (
        abs(
            float(result.get("系统活动价"))
            - float(result.get("单竞对原始最终活动价2"))
        ) > 1e-9
        and result.get("爆品选择结果")
        not in {"入选耐用爆品", "未入选，回收到不低于3折"}
    ):
        shared_engine_check = "失败：系统活动价被多竞对后置规则改写"
    elif result.get("爆品选择结果") in {
        "入选耐用爆品",
        "未入选，回收到不低于3折",
    }:
        shared_engine_check = "通过：单竞对结果仅被已确认的耐用爆品后处理调整"
    else:
        shared_engine_check = "通过：基础活动价、最终活动价2及动作字段直接来自单竞对共用引擎"
    final_is_explosive = is_explosive_price(
        result.get("系统活动价"),
        record.get("_sale"),
    )
    explosive_selection_check = (
        "不适用：非上线耐用目标商品"
        if not record.get("_eligible") or record.get("_big_category") != "耐用"
        else "通过：入选耐用爆品"
        if final_is_explosive and result.get("爆品选择结果") == "入选耐用爆品"
        else "失败：仍为爆品但未入选耐用爆品"
        if final_is_explosive
        else "通过：非爆品或已回收到不低于3折"
    )
    fmcg_parity_check = "不适用：已匹配快消同样严格复用单竞对引擎，不再后置覆盖"
    primary_label = resolved_single_primary_label(record)
    secondary_label = resolved_single_secondary_label(record)
    forced_primary_label = clean(
        (record.get("_source") or {}).get("_强制门店一级标签")
    )
    if not record.get("_eligible"):
        primary_label_check = "不适用：非参与定价商品"
    elif primary_label not in VALID_SINGLE_PRIMARY_LABELS:
        primary_label_check = "失败：未生成有效门店一级标签"
    elif forced_primary_label:
        primary_label_check = "失败：仍由上游强制映射门店一级标签"
    else:
        primary_label_check = "通过：按城市标签与竞我销量20/5门槛判定，未使用订单量"
    label_output_check = (
        "通过"
        if primary_label in VALID_SINGLE_PRIMARY_LABELS and secondary_label
        else "失败：门店一级或二级标签缺失"
    )
    own_lead_state_for_audit = resolved_own_lead_state_for_audit(result)
    if (
        not record.get("_eligible")
        or type_no not in {1, 3, 4, 5}
        or not own_lead_state_for_audit
    ):
        own_lead_minus_cent_check = "不适用：非我方弱领先/强领先的严格匹配商品"
    elif not result.get("参考竞对SKU") or result.get("竞对活动价") is None:
        own_lead_minus_cent_check = "失败：我方领先但缺少最终匹配竞对SKU或市场活动价"
    elif clean(result.get("我方领先竞对活动价减0.01覆盖")) != "是":
        own_lead_minus_cent_check = "失败：我方领先未触发竞对活动价减0.01覆盖"
    elif action != f"{own_lead_state_for_audit}采用最终匹配竞对活动价-0.01元":
        own_lead_minus_cent_check = f"失败：我方领先动作错误={action or '空值'}"
    elif result.get("单竞对原始基础活动价") is None:
        own_lead_minus_cent_check = "失败：我方领先未生成单竞对基础活动价"
    elif abs(
        float(result.get("单竞对原始基础活动价"))
        - max(float(result.get("竞对活动价")) - 0.01, 0.01)
    ) > 1e-9:
        own_lead_minus_cent_check = "失败：基础活动价不等于最终匹配竞对活动价-0.01元"
    else:
        own_lead_minus_cent_check = "通过：我方弱/强领先基础活动价采用最终匹配竞对活动价-0.01元"
    if clean(result.get("焦灼分档系数覆盖")) == "是":
        focus_reference = legacy.num(result.get("焦灼参考竞对活动价"))
        focus_factor = legacy.num(result.get("焦灼价格系数"))
        focus_base = legacy.num(result.get("单竞对原始基础活动价"))
        expected_focus_base = (
            single_rules.round_price(focus_reference * focus_factor)
            if focus_reference is not None and focus_factor is not None
            else None
        )
        if expected_focus_base is None:
            focus_rule_check = "失败：焦灼分档分支缺少参考活动价或价格系数"
        elif focus_base is None or abs(focus_base - expected_focus_base) > 1e-9:
            focus_rule_check = "失败：焦灼基础活动价不等于竞对活动价乘分档系数"
        elif result.get("活动价动作类型") != "竞对活动价乘价格系数":
            focus_rule_check = "失败：焦灼未标记为价格系数动作"
        else:
            focus_rule_check = "通过：焦灼按竞我销量差和售价带执行分档系数"
    elif clean(result.get("焦灼直接价减0.01覆盖")) == "是":
        if result.get("焦灼竞对活动价减0.01") is None:
            focus_rule_check = "失败：焦灼我方领先分支缺少竞对活动价减0.01目标"
        elif result.get("单竞对原始基础活动价") is None:
            focus_rule_check = "失败：焦灼我方领先分支未生成单竞对基础活动价"
        elif abs(
            float(result.get("单竞对原始基础活动价"))
            - float(result.get("焦灼竞对活动价减0.01"))
        ) > 1e-9:
            focus_rule_check = "失败：焦灼我方领先分支未采用竞对活动价-0.01元"
        else:
            focus_rule_check = "通过：焦灼我方领先分支采用竞对活动价-0.01元"
    else:
        focus_rule_check = "不适用：非焦灼分档系数或历史直接价兼容分支"
    guardrail_flags_check = (
        "通过"
        if result.get("是否净利率兜底") in {"是", "否"}
        and result.get("是否补贴率兜底") in {"是", "否"}
        else "失败：兜底触发标记缺失或不是是/否"
    )
    if result.get("耐用匹配SKU单竞对1345复用版本") == "是":
        durable_reference = clean(result.get("参考类型"))
        if result.get("参考竞对SKU"):
            current_price_independence_check = (
                "通过：严格匹配SKU由单竞对1/3/4/5原规则决定是否使用我方原活动价"
            )
        elif (
            durable_reference == "我方原活动价"
            and result.get("历史活动价是否参与模型")
            == "作为未匹配容量矩阵参考基准"
        ):
            current_price_independence_check = "通过：未匹配SKU以我方原活动价执行容量矩阵，可双向调整"
        elif durable_reference == "保留当前活动价":
            current_price_independence_check = "通过：我方原活动价字段异常已显式受控回退"
        else:
            current_price_independence_check = "失败：未匹配SKU未按我方原活动价执行容量矩阵"
    elif not record.get("_eligible") or type_no not in {2, 6}:
        current_price_independence_check = "不适用：非参与定价的类型2/6商品"
    else:
        model_rate = legacy.num(result.get("模型原始目标补贴率"))
        model_price = legacy.num(result.get("模型原始活动价"))
        sale = legacy.num(record.get("_sale"))
        current_price = legacy.num(record.get("_original_activity"))
        expected_model_price = (
            sale * (1 - model_rate)
            if sale is not None and sale > 0 and model_rate is not None
            else None
        )
        current_rate = (
            1 - current_price / sale
            if sale is not None
            and sale > 0
            and current_price is not None
            else None
        )
        if (
            model_rate is None
            or model_price is None
            or expected_model_price is None
            or result.get("历史活动价是否参与模型") != "否"
        ):
            current_price_independence_check = "失败：模型字段不完整或历史活动价仍参与模型"
        elif abs(model_price - expected_model_price) > 1e-7:
            current_price_independence_check = "失败：模型原始活动价不是由模型补贴率直接反推"
        elif (
            current_rate is not None
            and model_rate < current_rate - 1e-9
            and model_price <= current_price + 1e-9
        ):
            current_price_independence_check = "失败：模型要求回撤补贴，但活动价被历史活动价锁住"
        elif (
            current_rate is not None
            and model_rate > current_rate + 1e-9
            and model_price >= current_price - 1e-9
        ):
            current_price_independence_check = "失败：模型要求增加补贴，但活动价未按模型下降"
        else:
            current_price_independence_check = "通过：模型可双向调整补贴，历史活动价仅用于前后对比"
    sku_competition_check = sku_competition_audit(record)
    if result.get("耐用匹配SKU单竞对1345复用版本") == "是":
        matrix_source = clean(result.get("参考类型"))
        matrix_role = legacy.normalize_role(record.get("_role"))
        matrix_rate = legacy.num(result.get("我方新补贴率"))
        matrix_cap = legacy.num(result.get("补贴率上限"))
        matrix_fallback = matrix_source == "保留当前活动价"
        matrix_matched = bool(result.get("参考竞对SKU"))
        single_base = legacy.num(result.get("单竞对原始基础活动价"))
        rule_candidate = legacy.num(result.get("规则动作候选活动价"))
        expected_single_base = round_price(single_base, record.get("_sale"))
        shared_base_matches = bool(
            single_base is not None
            and rule_candidate is not None
            and expected_single_base is not None
            and abs(rule_candidate - expected_single_base) <= 1e-9
        )

        anchor_check = (
            "通过：严格匹配后按竞对商品组去重总销量选主竞对，组内规格交由单竞对引擎处理"
            if matrix_matched
            else "不适用：耐用未匹配竞对SKU"
        )
        source_check = (
            "通过：严格候选按竞对商品组总销量选择，组内有效SKU销量只汇总一次"
            if matrix_matched and not matrix_fallback
            else "通过：竞对源价格异常已显式标记并受控回退"
            if matrix_matched and matrix_fallback
            else "通过：未匹配SKU使用我方原活动价执行容量矩阵"
            if matrix_source == "我方原活动价"
            else "通过：未匹配参考价缺失已显式标记并保留当前活动价"
        )
        competitor_action_check = (
            "通过：严格匹配SKU基础价完整复用单竞对类型1/3/4/5核心动作"
            if matrix_matched and not matrix_fallback and shared_base_matches
            else "失败：严格匹配SKU基础价未完整复用单竞对类型1/3/4/5核心动作"
            if matrix_matched and not matrix_fallback
            else "通过：严格匹配源价格异常，未伪造竞对绝对价"
            if matrix_matched
            else "通过：未匹配SKU以我方原活动价执行SPU容量矩阵"
            if matrix_source == "我方原活动价"
            else "通过：未匹配参考价缺失，按确认规则保留当前活动价"
        )
        floor_check = (
            "通过：基础价不设历史或竞对补贴率下限，之后统一执行SPU容量角色净利率矩阵"
        )
        unmatched_reference_check = (
            "不适用：严格匹配竞对SKU"
            if matrix_matched
            else "通过：我方原活动价作为未匹配SKU容量矩阵基准"
            if matrix_source == "我方原活动价"
            and result.get("历史活动价是否参与模型")
            == "作为未匹配容量矩阵参考基准"
            else "通过：未匹配参考价缺失已显式回退，未伪造模型价"
            if matrix_fallback
            else "失败：未匹配SKU的容量矩阵基准价来源异常"
        )
        if matrix_fallback:
            ceiling_check = "通过：源价格缺失的受控回退不再叠加兜底或上限"
        elif matrix_cap is not None and matrix_rate is not None and matrix_rate > matrix_cap + 1e-9:
            ceiling_check = f"失败：耐用结果补贴率高于有效上限{matrix_cap:.2%}"
        else:
            ceiling_check = "通过：耐用原始价已依次执行净利率底线与长尾20%上限"
        matched_competitor_check = (
            "通过：严格匹配竞对SKU已执行单竞对类型1/3/4/5原始基础活动价动作"
            if matrix_matched and not matrix_fallback and shared_base_matches
            else "失败：严格匹配竞对SKU未执行单竞对类型1/3/4/5原始基础活动价动作"
            if matrix_matched and not matrix_fallback
            else "通过：竞对源原价/活动价异常已显式回退并留痕"
            if matrix_matched
            else "不适用：未匹配竞对SKU"
        )
        shared_engine_check = (
            "通过：匹配分支基础价与单竞对类型1/3/4/5基础活动价一致"
            if matrix_matched and not matrix_fallback and shared_base_matches
            else "失败：匹配分支基础价与单竞对类型1/3/4/5基础活动价不一致"
            if matrix_matched and not matrix_fallback
            else "通过：未匹配分支使用我方原活动价与SPU容量矩阵价格系数"
            if matrix_source == "我方原活动价"
            else "通过：源价格异常的受控回退已明确留痕"
        )
        primary_label_check = (
            "通过：SPU商品组角色有效并用于统一净利率矩阵"
            if matrix_role in {"SPU引流商品组", "SPU常规商品组", "SPU长尾商品组"}
            else "失败：耐用容量矩阵缺少有效商品组角色"
        )
        label_output_check = (
            "通过：门店一二级标签仅兼容输出，不参与当前耐用基础价或净利率矩阵"
        )
        current_price_independence_check = (
            "通过：匹配SKU是否引用我方原活动价由单竞对1/3/4/5原规则决定"
            if matrix_matched and not matrix_fallback
            else "通过：未匹配SKU以我方原活动价执行容量矩阵，可双向调整"
            if result.get("历史活动价是否参与模型")
            == "作为未匹配容量矩阵参考基准"
            else "通过：源价格缺失时按确认规则受控保留当前活动价"
            if matrix_fallback
            else "失败：耐用模型仍受历史活动价锁定"
        )
    return {
        **base_output(record),
        "竞争状态": result.get("竞争状态"),
        "参考门店": result.get("参考门店"),
        "参考商品组编码": result.get("参考商品组编码"),
        "参考竞对SKU": result.get("参考竞对SKU"),
        "我方商品组总销量": result.get("我方商品组总销量"),
        "竞对商品组总销量": result.get("竞对商品组总销量"),
        "竞对候选商品组数": result.get("竞对候选商品组数"),
        "竞对候选商品组排序说明": result.get(
            "竞对候选商品组排序说明"
        ),
        "SKU匹配方式": result.get("SKU匹配方式"),
        "活动价测算详细逻辑": result.get("活动价测算详细逻辑"),
        "R01商品组关系固定": (
            "失败：已有确认商品组关系，但仍未进入竞对商品组候选"
            if record.get("_valid_confirmed_reference_count", 0) > 0
            and record.get("_eligible")
            and not record["_reference"]
            else "通过"
        ),
        "R02完整商品池展开": (
            "不适用：非目标品牌或下线商品不参与活动价计算"
            if not record["_target"] or not record["_online"]
            else "通过"
            if record["_own_rows"]
            and any(row.get("_sku") == record["_sku"] for row in record["_own_rows"])
            and all(row.get("_group") == record["_group"] for row in record["_own_rows"])
            else "失败：上线目标商品的商品组商品池未完整展开或混入其他商品组"
        ),
        "R03单多规格复核": "通过" if type_no in range(1, 8) else "失败：未判定",
        "R04七类型唯一归类": "通过" if type_no in range(1, 8) else "失败：类型越界",
        "R05锚定品优先对标": anchor_check,
        "R06严格SKU关系优先": (
            "通过"
            if result.get("参考竞对SKU") and result.get("SKU匹配方式")
            else "不适用：本行无有效竞对SKU"
            if not result.get("参考竞对SKU")
            else "失败：有竞对SKU但缺少匹配方式"
        ),
        "R07系数生成绝对活动价": (
            "通过" if not coefficient or action_candidate_price is not None else "失败：系数未生成绝对活动价"
        ),
        "R08竞对绝对活动价动作": competitor_action_check,
        "R09多竞对候选留痕": source_check,
        "R10最终活动价边界": (
            "通过"
            if result.get("系统活动价") is not None
            and record["_sale"] is not None
            and 0.01 <= result["系统活动价"] <= record["_sale"] + 1e-9
            else "不适用：非自动定价"
            if result["最终规则状态"] == "不适用"
            else "失败：活动价越界"
        ),
        "R11异常数据拦截": "通过" if passed else "失败：异常数据",
        "R12逐SKU详细说明": (
            "通过"
            if all(
                token in clean(result.get("活动价测算详细逻辑"))
                for token in (
                    "七类型=",
                    "我方商品组=",
                    "竞争状态=",
                    "原规则动作=",
                    "系统活动价=",
                )
            )
            else "失败：说明缺少七类型/规格结构/竞争状态/动作/最终价"
        ),
        "R13竞对补贴率保护已取消": floor_check,
        "R14已匹配竞对不得误保留原价": matched_competitor_check,
        "R15净利率兜底检查": ceiling_check,
        "R16类型2和6市场模型直落": unmatched_reference_check,
        "R17耐用自然爆品上限90筛选": explosive_selection_check,
        "R18快消旧覆盖停用": fmcg_parity_check,
        "R19单竞对共用引擎一致性": shared_engine_check,
        "R20单竞对门店一级标签": primary_label_check,
        "R21我方领先竞对活动价减0.01": own_lead_minus_cent_check,
        "R22SKU天津之眼两阶段相对竞争": sku_competition_check,
        "R23兜底触发标记": guardrail_flags_check,
        "R24门店一二级标签输出": label_output_check,
        "R25历史活动价不参与模型": current_price_independence_check,
        "最终规则状态": result["最终规则状态"],
    }


def build_rule_check(audit_df):
    rows = []
    for column in [name for name in audit_df.columns if name.startswith("R") and name[1:3].isdigit()]:
        values = audit_df[column].fillna("").astype(str)
        failures = int(values.str.startswith("失败").sum())
        rows.append(
            {
                "规则编号": column[:3],
                "规则名称": column[3:],
                "覆盖SKU数": len(values),
                "通过SKU数": int(values.str.startswith("通过").sum()),
                "不适用SKU数": int(values.str.startswith("不适用").sum()),
                "失败SKU数": failures,
                "规则结论": "通过" if failures == 0 else "失败",
            }
        )
    return pd.DataFrame(rows)


def guardrail_trigger_flags(record):
    """Return SKU-level flags for guardrails that raised the system price."""
    result = record.get("_result") or {}
    if result.get("耐用匹配SKU单竞对1345复用版本") == "是":
        return {
            "是否净利率兜底": clean(result.get("是否净利率兜底")) or "否",
            "是否补贴率兜底": clean(result.get("是否补贴率兜底")) or "否",
        }
    if not record.get("_eligible") or result.get("最终规则状态") != "通过":
        return {"是否净利率兜底": "否", "是否补贴率兜底": "否"}

    net_margin_triggered = False
    subsidy_rate_triggered = False
    type_no = record.get("_type_no")

    if type_no in {1, 3, 4, 5}:
        single_result = record.get("_single_rule_result") or {}
        net_margin_triggered = any(
            clean(single_result.get(field)) == "是"
            for field in (
                "_触发门店引流净利率底线托底",
                "_触发门店常规净利率底线托底",
                "_触发门店长尾净利率底线托底",
            )
        )
        subsidy_rate_triggered = (
            clean(single_result.get("_触发门店长尾补贴率上限托底"))
            == "是"
        )
    elif type_no in {2, 6}:
        sale = legacy.num(record.get("_sale"))
        base_price = round_price(result.get("模型原始活动价"), sale)
        floor_price = legacy.num(result.get("净利率底线价"))
        net_margin_triggered = bool(
            NET_MARGIN_FLOOR_ENABLED
            and base_price is not None
            and floor_price is not None
            and floor_price > base_price + 1e-9
        )
        subsidy_rate_triggered = bool(
            sale is not None
            and sale > 0
            and base_price is not None
            and resolved_single_primary_label(record) == "门店长尾"
            and sale * (1 - LONGTAIL_MAX_SUBSIDY_RATE) > base_price + 1e-9
        )

    if (clean(result.get("爆品选择结果")) or "").startswith("未入选"):
        subsidy_rate_triggered = True

    return {
        "是否净利率兜底": "是" if net_margin_triggered else "否",
        "是否补贴率兜底": "是" if subsidy_rate_triggered else "否",
    }


def calculate(sheets, data):
    records, competitor_lookup = prepare_records(sheets, data)
    sku_competition_summary = assign_sku_competition_states(records)
    unmatched_market_summary = attach_unmatched_market_models(records, data)
    single_rule_summary = attach_single_competitor_rule_results(records)
    for record in records:
        record["_result"] = price_record(record)
        apply_durable_72cell_pricing(record)
    # 已严格匹配的类型1/3/4/5必须保留单竞对引擎最终结果，禁止快消旧规则后置覆盖。
    fmcg_summary = {
        "fmcg_competitor_parity_count": 0,
        "fmcg_net_margin_constrained_count": 0,
        "fmcg_non_explosive_constrained_count": 0,
    }
    # 爆品是全店耐用后处理：覆盖所有定价类型，不再局限于类型2、6。
    explosive_summary = apply_explosive_selection(records)
    for record in records:
        record["_result"].update(guardrail_trigger_flags(record))
    result_df = pd.DataFrame(
        [
            {
                **base_output(record),
                **record["_result"],
                **competitor_match_detail_output(record),
            }
            for record in records
        ]
    )
    audit_df = pd.DataFrame([build_audit(record) for record in records])
    group_df = previous.build_group_output(result_df, sheets)
    full_match_df = previous.build_full_matches(records, data, competitor_lookup)
    category_df = previous.build_category_output(result_df)
    activity_summary_df = previous.build_activity_summary(result_df)
    rule_check_df = build_rule_check(audit_df)
    statuses = Counter(result_df["最终规则状态"].fillna("失败"))
    summary = {
        "prompt_version": PROMPT_VERSION,
        "fmcg_net_margin_floor_enabled": NET_MARGIN_FLOOR_ENABLED,
        "pricing_mode": (
            "净利率兜底版"
            if NET_MARGIN_FLOOR_ENABLED
            else "净利率不兜底版"
        ),
        "total_own_sku": len(result_df),
        "target_brand_sku": int((result_df["是否目标品牌商品"] == "是").sum()),
        "online_target_sku": int(
            ((result_df["是否目标品牌商品"] == "是") & (result_df["是否上线"] == "是")).sum()
        ),
        "priced_sku": statuses.get("通过", 0),
        "preserved_sku": int((result_df["原规则动作"] == "保留原活动价").sum()),
        "beijing_activity_matched_sku": int(
            result_df["北京活动价匹配状态"].eq("已匹配").sum()
        ),
        "type_2_6_beijing_activity_sku": int(
            (
                result_df["七类型编号"].isin([2, 6])
                & result_df["北京活动价匹配状态"].eq("已匹配")
            ).sum()
        ),
        "type_2_6_preserved_original_sku": int(
            (
                result_df["七类型编号"].isin([2, 6])
                & result_df["原规则动作"].eq("保留原活动价")
            ).sum()
        ),
        **unmatched_market_summary,
        **sku_competition_summary,
        "净利率兜底触发SKU数": int(
            result_df["是否净利率兜底"].eq("是").sum()
        ),
        "补贴率兜底触发SKU数": int(
            result_df["是否补贴率兜底"].eq("是").sum()
        ),
        "failed_sku": statuses.get("失败", 0),
        "rule_pass_sku": statuses.get("通过", 0),
        "rule_not_applicable_sku": statuses.get("不适用", 0),
        "rule_failed_sku": statuses.get("失败", 0),
        "type_counts": result_df["七类型编号"].value_counts(dropna=False).sort_index().to_dict(),
        "action_counts": result_df["原规则动作"].value_counts(dropna=False).to_dict(),
        **fmcg_summary,
        **explosive_summary,
        "all_applicable_rules_passed": bool(
            not rule_check_df.empty and (rule_check_df["规则结论"] == "通过").all()
        ),
        "rule_check_rows": len(rule_check_df),
        "single_rule_matched_rows": single_rule_summary["matched_rows"],
        "single_rule_failed_rows": len(
            single_rule_summary["single_rule_failures"]
        ),
    }
    return (
        result_df,
        group_df,
        audit_df,
        full_match_df,
        category_df,
        rule_check_df,
        activity_summary_df,
        summary,
    )
