#!/usr/bin/env python3
"""Calculate full-SPU activity prices from the locked 2026-07-30 workbook.

This script only performs data processing and exports CSV/JSON intermediates.
The final workbook is authored by artifact-tool in a separate step.
"""

from __future__ import annotations

import json
import math
import re
from collections import defaultdict
from pathlib import Path

import numpy as np
import pandas as pd


ROOT = Path(__file__).resolve().parents[2]
SOURCE = ROOT / "input" / "spu_group_pricing_source.xlsx"
OUT_DIR = ROOT / "outputs" / "pricing_intermediate"
PROMPT_VERSION = "2026-07-30-取消净利率及补贴率兜底版"
TARGET_BRAND = ""
DEFAULT_FEE_RATE = 0.30

COMPETITOR_STORES = ("乐购达", "松鼠", "满佳喜")
STORE_NAME_ALIASES = {
    "满家喜": "满佳喜",
}
ROLE_ORDER = {"SPU引流商品组": 1, "SPU常规商品组": 2, "SPU长尾商品组": 3}


def clean(value):
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    text = str(value).strip()
    if not text or text.lower() in {"nan", "none", "null"}:
        return None
    return text


def normalize_store_name(value):
    text = clean(value)
    return STORE_NAME_ALIASES.get(text, text)


def norm_id(value):
    text = clean(value)
    if text is None:
        return None
    if re.fullmatch(r"-?\d+\.0+", text):
        return text.split(".", 1)[0]
    if re.fullmatch(r"\d+(?:\.\d+)?[Ee][+-]?\d+", text):
        try:
            return str(int(float(text)))
        except (ValueError, OverflowError):
            pass
    return text


def num(value):
    try:
        result = float(value)
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def safe_num(value, default=0.0):
    result = num(value)
    return default if result is None else result


def ceil_cent(value):
    if value is None:
        return None
    return math.ceil(value * 100 - 1e-9) / 100


def pct(value):
    return "" if value is None else f"{value:.2%}"


def is_marketing_multispec(row):
    return "营销多规格" in str(clean(row.get("我方售价来源")) or "")


def in_target_brand(row):
    if not is_marketing_multispec(row):
        return True
    count_fields = (
        ("小仓中台出现次数", "小仓中台商品出现次数")
        if TARGET_BRAND == "小仓生活"
        else ("乐心宜中台出现次数", "乐心宜中台商品出现次数")
    )
    return any(safe_num(row.get(field)) >= 1 for field in count_fields)


def is_online(row):
    status = (
        clean(row.get("商品上下线标签"))
        or clean(row.get("本店上下线状态"))
        or clean(row.get("商品上下线"))
        or clean(row.get("是否本店上线"))
    )
    if status is None:
        return True
    return "下线" not in status and status not in {"否", "0", "本店未命中"}


def formal_spu(row, own=True):
    if own:
        return (
            clean(row.get("建议新spu"))
            or clean(row.get("建议spu"))
            or clean(row.get("spu"))
            or clean(row.get("人工spu"))
        )
    return clean(row.get("最终SPU标签")) or clean(row.get("确认后spu标签"))


def own_group_id(row):
    return (
        norm_id(row.get("所属商品组编码"))
        or norm_id(row.get("spuid"))
        or norm_id(row.get("商品编码"))
    )


def own_sku_role(row):
    group_type = clean(row.get("多规格商品类型")) or clean(row.get("是否多规格"))
    if group_type and ("单规格" in group_type or group_type == "否"):
        return "单规格"
    anchor_fields = (
        row.get("是否多规格锚定品"),
        row.get("多规格锚定品标签"),
    )
    if any(str(clean(value) or "") in {"是", "锚定品", "1", "True", "TRUE"} for value in anchor_fields):
        return "锚定品"
    return "非锚定品"


def competitor_sku_role(row, group_row):
    group_type = clean(group_row.get("商品组类型")) if group_row is not None else None
    if group_type and "单规格" in group_type:
        return "单规格"
    display_sku = norm_id(group_row.get("展示商品sku_id")) if group_row is not None else None
    sku = norm_id(row.get("sku_id"))
    if display_sku and sku == display_sku:
        return "锚定品"
    return "非锚定品"


def parse_sku_matches(detail_text):
    matches = {}
    for segment in str(clean(detail_text) or "").split(" || "):
        match = re.search(r"竞对SKU=([^→：|]+)→我方SKU=([^：|]+)：", segment)
        if not match:
            continue
        competitor_sku = norm_id(match.group(1))
        own_sku = norm_id(match.group(2))
        if competitor_sku and own_sku:
            matches[competitor_sku] = {
                "own_sku": own_sku,
                "basis": segment.strip(),
            }
    return matches


def valid_sku_metrics(row, own=False):
    sale = num(row.get("我方售价") if own else row.get("售价"))
    activity = num(row.get("原活动价") if own else row.get("活动价_数值"))
    if own and activity is None:
        activity = num(row.get("我方活动价"))
    sales = num(row.get("我方销量") if own else row.get("分摊销量"))
    if sale is None or sale <= 0:
        return None
    if activity is None:
        activity = sale
    if sales is None:
        sales = 0.0
    activity = min(max(activity, 0.0), sale)
    return {
        "sale": sale,
        "activity": activity,
        "sales": max(sales, 0.0),
        "subsidy": max(sale - activity, 0.0),
        "rate": max(min(1 - activity / sale, 1.0), 0.0),
    }


def weighted_stats(rows):
    valid = []
    for row in rows:
        metrics = row.get("_metrics")
        if not metrics:
            continue
        weight = metrics["sale"] * metrics["sales"]
        subsidy_amount = metrics["subsidy"] * metrics["sales"]
        valid.append((row, metrics, weight, subsidy_amount))
    positive = [item for item in valid if item[2] > 0]
    if positive:
        denominator = sum(item[2] for item in positive)
        numerator = sum(item[3] for item in positive)
        return {
            "rate": numerator / denominator if denominator > 0 else None,
            "denominator": denominator,
            "numerator": numerator,
            "sku_count": len(positive),
            "weight_mode": "按售价×销量加权",
        }
    if valid:
        rates = [item[1]["rate"] for item in valid]
        return {
            "rate": sum(rates) / len(rates),
            "denominator": 0.0,
            "numerator": 0.0,
            "sku_count": len(valid),
            "weight_mode": "无正销量，按有效SKU补贴率算术平均兜底",
        }
    return {
        "rate": None,
        "denominator": 0.0,
        "numerator": 0.0,
        "sku_count": 0,
        "weight_mode": "无有效SKU",
    }


def rate_bundle(rows):
    return {
        "anchor": weighted_stats([row for row in rows if row.get("sku_role") == "锚定品"]),
        "non_anchor": weighted_stats([row for row in rows if row.get("sku_role") == "非锚定品"]),
        "all": weighted_stats(rows),
    }


def choose_rate(bundle, sku_role):
    if sku_role == "锚定品":
        sequence = [
            ("参考锚定补贴率", bundle["anchor"]),
            ("参考商品组加权补贴率", bundle["all"]),
        ]
    elif sku_role == "非锚定品":
        sequence = [
            ("参考非锚定补贴率", bundle["non_anchor"]),
            ("参考商品组加权补贴率", bundle["all"]),
        ]
    else:
        sequence = [("参考商品组加权补贴率", bundle["all"])]
    for label, stats in sequence:
        if stats["rate"] is not None:
            return label, stats
    return None, None


def capacity_key(value):
    text = clean(value) or ""
    if "高" in text:
        return "高容量"
    if "中" in text:
        return "中容量"
    return "低容量"


def margin_key(value):
    text = clean(value) or ""
    if "极低" in text or "极负" in text:
        return "极负净利率"
    if "负" in text:
        return "负净利率"
    if "低" in text:
        return "低净利率"
    if "中" in text:
        return "中净利率"
    return "高净利率"


def gap_key(value):
    gap = safe_num(value)
    if gap > 1000:
        return "竞对领先>1000"
    if gap > 200:
        return "200<竞对领先<1000"
    if gap > 0:
        return "0<竞对领先<200"
    if gap > -200:
        return "-200<竞对领先<0"
    if gap > -1000:
        return "-1000<竞对领先<-200"
    return "竞对领先<-1000"


MARGIN_INDEX = {
    "高净利率": 0,
    "中净利率": 1,
    "低净利率": 2,
    "负净利率": 3,
    "极负净利率": 4,
}


def build_params():
    params = {}

    def add(capacity, gap, role, bumps, floor, cap=None):
        params[(capacity, gap, role)] = {
            "bumps": bumps,
            "floor": floor,
            "cap": cap,
        }

    high = {
        "竞对领先>1000": {
            "SPU引流商品组": ([0.10, 0.05, 0.03, 0, 0], -0.20),
            "SPU常规商品组": ([0.05, 0.03, 0.01, 0, 0], -0.10),
        },
        "200<竞对领先<1000": {
            "SPU引流商品组": ([0.05, 0.03, 0.02, 0, 0], -0.20),
            "SPU常规商品组": ([0.03, 0.02, 0, 0, 0], -0.10),
        },
        "0<竞对领先<200": {
            "SPU引流商品组": ([0.02, 0.01, 0.01, 0, 0], -0.20),
            "SPU常规商品组": ([0.01, 0, 0, 0, 0], -0.10),
        },
    }
    for gap in (
        "竞对领先>1000",
        "200<竞对领先<1000",
        "0<竞对领先<200",
        "-200<竞对领先<0",
        "-1000<竞对领先<-200",
        "竞对领先<-1000",
    ):
        for role in ("SPU引流商品组", "SPU常规商品组"):
            bumps, floor = high.get(gap, {}).get(role, ([0, 0, 0, 0, 0], -0.20 if role == "SPU引流商品组" else -0.10))
            add("高容量", gap, role, bumps, floor)
        add("高容量", gap, "SPU长尾商品组", [0, 0, 0, 0, 0], 0.0, 0.25)

    mid = {
        "竞对领先>1000": {
            "SPU引流商品组": ([0.05, 0.03, 0.02, 0, 0], -0.20),
            "SPU常规商品组": ([0.03, 0.02, 0, 0, 0], -0.10),
        },
        "200<竞对领先<1000": {
            "SPU引流商品组": ([0.03, 0.02, 0.01, 0, 0], -0.15),
            "SPU常规商品组": ([0.02, 0, 0, 0, 0], -0.05),
        },
    }
    for gap in (
        "竞对领先>1000",
        "200<竞对领先<1000",
        "0<竞对领先<200",
        "-200<竞对领先<0",
        "-1000<竞对领先<-200",
        "竞对领先<-1000",
    ):
        for role in ("SPU引流商品组", "SPU常规商品组"):
            default_floor = -0.15 if role == "SPU引流商品组" else -0.05
            bumps, floor = mid.get(gap, {}).get(role, ([0, 0, 0, 0, 0], default_floor))
            add("中容量", gap, role, bumps, floor)
        add("中容量", gap, "SPU长尾商品组", [0, 0, 0, 0, 0], 0.05, 0.20)

    for gap in (
        "竞对领先>1000",
        "200<竞对领先<1000",
        "0<竞对领先<200",
        "-200<竞对领先<0",
        "-1000<竞对领先<-200",
        "竞对领先<-1000",
    ):
        add("低容量", gap, "SPU引流商品组", [0, 0, 0, 0, 0], 0.0)
        add("低容量", gap, "SPU常规商品组", [0, 0, 0, 0, 0], 0.05)
        add("低容量", gap, "SPU长尾商品组", [0, 0, 0, 0, 0], 0.10, 0.15)
    return params


PARAMS = build_params()


def normalize_role(value):
    text = clean(value) or ""
    if "引流" in text or "主销量" in text:
        return "SPU引流商品组"
    if "常规" in text:
        return "SPU常规商品组"
    if "长尾" in text:
        return "SPU长尾商品组"
    return None


def reference_row_valid(row):
    brand = normalize_store_name(row.get("门店品牌"))
    if brand not in COMPETITOR_STORES:
        return False
    status = clean(row.get("最终选择状态")) or ""
    if status and "已采纳" not in status:
        return False
    method = clean(row.get("我方匹配方式")) or ""
    if "待复核" in method or "未匹配" in method:
        return False
    return True


def unified_role_match_detail(roles, prefix):
    """Rebuild the legacy match-detail view from the unified role process sheet."""
    required = {
        "门店品牌",
        "商品组编码",
        "销量",
        "交易额",
        f"{prefix}候选状态",
        f"{prefix}匹配方式",
        f"{prefix}最终选择状态",
        f"{prefix}我方匹配商品组编码",
        f"{prefix}最终采纳我方商品组编码",
        f"{prefix}最终采纳序号",
    }
    missing = sorted(required - set(roles.columns))
    if missing:
        raise ValueError(
            f"全量四门店商品组角色缺少{prefix}过程字段: {missing}"
        )
    detail = pd.DataFrame(
        {
            "门店品牌": roles["门店品牌"],
            "市场来源商品组编码": roles["商品组编码"],
            "市场来源销量": roles["销量"],
            "市场来源交易额": roles["交易额"],
            "最终选择状态": roles[f"{prefix}最终选择状态"],
            "我方匹配方式": roles[f"{prefix}匹配方式"],
            "我方匹配商品组编码": roles[f"{prefix}我方匹配商品组编码"],
            "最终采纳我方商品组编码": roles[
                f"{prefix}最终采纳我方商品组编码"
            ],
            "最终采纳序号": roles[f"{prefix}最终采纳序号"],
        }
    )
    return detail.loc[roles[f"{prefix}候选状态"].astype(str).eq("是")].copy()


def load_inputs():
    xls = pd.ExcelFile(SOURCE)
    roles = pd.read_excel(xls, "全量四门店商品组角色")
    if {
        "SPU引流商品组匹配明细",
        "SPU常规商品组匹配明细",
    }.issubset(xls.sheet_names):
        inflow_match = pd.read_excel(xls, "SPU引流商品组匹配明细")
        regular_match = pd.read_excel(xls, "SPU常规商品组匹配明细")
    else:
        inflow_match = unified_role_match_detail(roles, "引流")
        regular_match = unified_role_match_detail(roles, "常规")
    sheets = {
        "own_pool": pd.read_excel(xls, "我方商品"),
        "own_group": pd.read_excel(xls, "我方商品组"),
        "spu": pd.read_excel(xls, "spu对比"),
        "level1": pd.read_excel(xls, "一级类目"),
        "roles": roles,
        "inflow_match": inflow_match,
        "regular_match": regular_match,
    }
    for store in COMPETITOR_STORES:
        sheets[f"{store}_pool"] = pd.read_excel(xls, f"{store}-商品池")
        sheets[f"{store}_group"] = pd.read_excel(xls, f"{store}-商品组")
    return sheets


def prepare_data(sheets):
    own_pool = sheets["own_pool"].copy()
    own_pool["_row"] = np.arange(2, len(own_pool) + 2)
    own_pool["_sku"] = own_pool["商品编码"].map(norm_id)
    own_pool["_group"] = own_pool.apply(own_group_id, axis=1)
    own_pool["_spu"] = own_pool.apply(lambda row: formal_spu(row, True), axis=1)
    own_pool["_target"] = own_pool.apply(in_target_brand, axis=1)
    own_pool["_online"] = own_pool.apply(is_online, axis=1)
    own_pool["_sku_role"] = own_pool.apply(own_sku_role, axis=1)
    own_pool["_metrics"] = own_pool.apply(lambda row: valid_sku_metrics(row, True), axis=1)

    own_groups = sheets["own_group"].copy()
    own_groups["_group"] = own_groups["商品组编码"].map(norm_id)
    own_groups["_spu"] = own_groups["建议新spu"].map(clean)
    own_groups["_role"] = own_groups["最终商品组角色"].map(normalize_role)
    own_group_lookup = {
        row["_group"]: row.to_dict()
        for _, row in own_groups.iterrows()
        if row["_group"]
    }
    own_pool["_group_role_raw"] = own_pool["_group"].map(
        lambda group: clean(own_group_lookup.get(group, {}).get("最终商品组角色"))
    )
    # The confirmed group result is authoritative when the SKU-level status is blank.
    own_pool["_online"] = own_pool.apply(
        lambda row: bool(row["_online"]) and row["_group_role_raw"] != "下线商品组",
        axis=1,
    )

    group_rows = {}
    comp_rows = []
    for store in COMPETITOR_STORES:
        group_df = sheets[f"{store}_group"].copy()
        group_df["_group"] = group_df["商品组编码"].map(norm_id)
        group_df["_spu"] = group_df["确认后spu标签"].map(clean)
        group_df["_role"] = group_df["本店商品组角色"].map(normalize_role)
        for _, row in group_df.iterrows():
            group_rows[(store, row["_group"])] = row.to_dict()

        pool_df = sheets[f"{store}_pool"].copy()
        pool_df["_store"] = store
        pool_df["_sku"] = pool_df["sku_id"].map(norm_id)
        pool_df["_group"] = pool_df["商品组编码"].map(norm_id)
        pool_df["_spu"] = pool_df["确认后spu标签"].map(clean)
        for _, row in pool_df.iterrows():
            record = row.to_dict()
            group_row = group_rows.get((store, record["_group"]))
            record["sku_role"] = competitor_sku_role(record, group_row)
            record["_metrics"] = valid_sku_metrics(record, False)
            comp_rows.append(record)

    comp_by_group = defaultdict(list)
    comp_by_spu_role = defaultdict(list)
    for row in comp_rows:
        if not row["_group"] or not row["_spu"]:
            continue
        comp_by_group[(row["_store"], row["_group"])].append(row)
        group_role = normalize_role(
            group_rows.get((row["_store"], row["_group"]), {}).get("本店商品组角色")
        )
        if group_role:
            comp_by_spu_role[(row["_spu"], group_role)].append(row)

    own_rows_by_group = defaultdict(list)
    own_sku_lookup = {}
    for _, row in own_pool.iterrows():
        record = row.to_dict()
        own_rows_by_group[record["_group"]].append(record)
        if record["_sku"]:
            own_sku_lookup[record["_sku"]] = record

    roles = sheets["roles"].copy()
    roles["_group"] = roles["商品组编码"].map(norm_id)
    roles["_spu"] = roles["SPU标签"].map(clean)
    roles["_role"] = roles["商品角色"].map(normalize_role)
    role_market = defaultdict(list)
    for _, row in roles.iterrows():
        record = row.to_dict()
        if not record["_spu"] or not record["_role"]:
            continue
        role_market[(record["_spu"], record["_role"])].append(record)
    for key in role_market:
        role_market[key].sort(
            key=lambda row: (
                -safe_num(row.get("销量")),
                -safe_num(row.get("交易额")),
                str(clean(row.get("门店品牌")) or ""),
                str(row["_group"]),
            )
        )

    spu_lookup = {}
    for _, row in sheets["spu"].iterrows():
        spu = clean(row.get("SPU"))
        if spu:
            spu_lookup[spu] = row.to_dict()

    return {
        "own_pool": own_pool,
        "own_groups": own_groups,
        "own_group_lookup": own_group_lookup,
        "group_rows": group_rows,
        "comp_rows": comp_rows,
        "comp_by_group": comp_by_group,
        "comp_by_spu_role": comp_by_spu_role,
        "own_rows_by_group": own_rows_by_group,
        "own_sku_lookup": own_sku_lookup,
        "role_market": role_market,
        "spu_lookup": spu_lookup,
    }


def build_reference_matches(sheets):
    by_group = defaultdict(list)
    for role, key in (
        ("SPU引流商品组", "inflow_match"),
        ("SPU常规商品组", "regular_match"),
    ):
        for _, row in sheets[key].iterrows():
            record = row.to_dict()
            if not reference_row_valid(record):
                continue
            own_group = (
                norm_id(record.get("最终采纳我方商品组编码"))
                or norm_id(record.get("我方匹配商品组编码"))
            )
            market_group = norm_id(record.get("市场来源商品组编码"))
            if not own_group or not market_group:
                continue
            record["_own_group"] = own_group
            record["_market_group"] = market_group
            record["_role"] = role
            by_group[own_group].append(record)
    for group in by_group:
        by_group[group].sort(
            key=lambda row: (
                safe_num(row.get("最终采纳序号"), 999999),
                -safe_num(row.get("市场来源销量")),
                -safe_num(row.get("市场来源交易额")),
            )
        )
    return by_group


def select_reference_group(own_group, spu, role, refs, data):
    market = data["role_market"].get((spu, role), [])
    own_market_position = None
    for index, row in enumerate(market):
        if normalize_store_name(row.get("门店品牌")) == "我方" and row["_group"] == own_group:
            own_market_position = index
            break

    if own_market_position == 0:
        for row in market[1:]:
            store = normalize_store_name(row.get("门店品牌"))
            group = row["_group"]
            if store in COMPETITOR_STORES and data["comp_by_group"].get((store, group)):
                return {
                    "store": store,
                    "group": group,
                    "type": "我方市场第一，参考市场第二",
                    "match": None,
                    "market_first": "是",
                }

    for match in refs.get(own_group, []):
        store = normalize_store_name(match.get("门店品牌"))
        group = match["_market_group"]
        if store in COMPETITOR_STORES and data["comp_by_group"].get((store, group)):
            return {
                "store": store,
                "group": group,
                "type": "严格商品组对标",
                "match": match,
                "market_first": "否" if own_market_position != 0 else "是",
            }

    for row in market:
        store = normalize_store_name(row.get("门店品牌"))
        group = row["_group"]
        if store in COMPETITOR_STORES and data["comp_by_group"].get((store, group)):
            return {
                "store": store,
                "group": group,
                "type": "同SPU同角色市场顺位补位",
                "match": None,
                "market_first": "是" if own_market_position == 0 else "否",
            }
    return None


def build_sku_links(reference, own_rows, competitor_rows):
    links = {}
    used_own = set()
    basis = {}

    own_by_upc = defaultdict(list)
    comp_by_upc = defaultdict(list)
    for row in own_rows:
        upc = norm_id(row.get("UPC"))
        if upc:
            own_by_upc[upc].append(row)
    for row in competitor_rows:
        upc = norm_id(row.get("UPC"))
        if upc:
            comp_by_upc[upc].append(row)
    for upc in sorted(set(own_by_upc) & set(comp_by_upc)):
        for own, competitor in zip(own_by_upc[upc], comp_by_upc[upc]):
            own_sku = own["_sku"]
            comp_sku = competitor["_sku"]
            if own_sku and comp_sku and own_sku not in used_own:
                links[own_sku] = comp_sku
                used_own.add(own_sku)
                basis[own_sku] = f"UPC严格一致：{upc}"

    parsed = parse_sku_matches(reference.get("match", {}).get("逐SKU匹配明细")) if reference.get("match") else {}
    competitor_lookup = {row["_sku"]: row for row in competitor_rows if row["_sku"]}
    own_lookup = {row["_sku"]: row for row in own_rows if row["_sku"]}
    for comp_sku, match in parsed.items():
        own_sku = match["own_sku"]
        if own_sku not in own_lookup or comp_sku not in competitor_lookup or own_sku in used_own:
            continue
        own_role = own_lookup[own_sku]["_sku_role"]
        comp_role = competitor_lookup[comp_sku]["sku_role"]
        same_price_group = len({num(row.get("我方售价")) for row in own_rows if num(row.get("我方售价")) is not None}) == 1
        if same_price_group and own_role in {"锚定品", "非锚定品"} and comp_role != own_role:
            continue
        links[own_sku] = comp_sku
        used_own.add(own_sku)
        basis[own_sku] = f"商品组匹配明细继承：{match['basis']}"

    # Same-price multispec: role alignment precedes residual color/UPC-like text matching.
    own_prices = {num(row.get("我方售价")) for row in own_rows if num(row.get("我方售价")) is not None}
    if len(own_prices) == 1:
        remaining_comp = [row for row in competitor_rows if row["_sku"] not in set(links.values())]
        for own in own_rows:
            own_sku = own["_sku"]
            if not own_sku or own_sku in used_own:
                continue
            role_candidates = [row for row in remaining_comp if row["sku_role"] == own["_sku_role"]]
            if not role_candidates:
                continue
            role_candidates.sort(
                key=lambda row: (
                    abs(safe_num(row.get("售价")) - safe_num(own.get("我方售价"))),
                    -safe_num(row.get("分摊销量")),
                )
            )
            competitor = role_candidates[0]
            links[own_sku] = competitor["_sku"]
            used_own.add(own_sku)
            remaining_comp.remove(competitor)
            basis[own_sku] = "同售价多规格：先锚定品对锚定品、非锚定品对非锚定品，再按价格和销量承接"
    return links, basis


def matrix_values(capacity, gap, role, margin):
    params = PARAMS[(capacity, gap, role)]
    bump = params["bumps"][MARGIN_INDEX[margin]]
    return bump, params["floor"], params["cap"]


def calculate(sheets, data):
    refs = build_reference_matches(sheets)
    competitor_lookup = {
        (row["_store"], row["_sku"]): row for row in data["comp_rows"] if row["_sku"]
    }
    own_results = []
    sku_audit = []
    full_match_rows = []
    reference_cache = {}

    own_group_result = {}
    applicable = 0
    preserved = 0
    priced = 0
    failures = 0

    for _, source_row in data["own_pool"].iterrows():
        row = source_row.to_dict()
        sku = row["_sku"]
        group = row["_group"]
        spu = row["_spu"]
        role = normalize_role(
            data["own_group_lookup"].get(group, {}).get("最终商品组角色")
            or row.get("所属商品组角色")
        )
        sku_role = row["_sku_role"]
        target = bool(row["_target"])
        online = bool(row["_online"])
        metrics = row["_metrics"]
        original_activity = (
            metrics["activity"] if metrics else num(row.get("我方活动价"))
        )
        sale = metrics["sale"] if metrics else num(row.get("我方售价"))
        cost = num(row.get("我方进价"))

        rule_states = {
            "R01目标品牌范围": "通过" if target else "不适用：营销多规格但乐心宜中台出现次数<1",
            "R02上下线过滤": "通过" if online else "不适用：下线商品保留原活动价",
            "R03正式SPU": "通过" if spu else "失败：缺少建议新SPU",
            "R04商品组角色": "通过" if role else "失败：缺少最终商品组角色",
            "R05SKU角色": "通过" if sku_role else "失败：缺少SKU角色",
        }

        base_result = {
            "原表行号": row["_row"],
            "商品编码": sku,
            "所属商品组编码": group,
            "正式SPU": spu,
            "大类": clean(row.get("大类")),
            "一级分类": clean(row.get("一级分类")),
            "二级分类": clean(row.get("二级分类")),
            "三级分类": clean(row.get("三级分类")),
            "商品名称": clean(row.get("商品名称")),
            "规格": clean(row.get("规格")),
            "商品组角色": role,
            "SKU口径": sku_role,
            "我方售价": sale,
            "我方进价": cost,
            "原活动价": original_activity,
            "我方销量": safe_num(row.get("我方销量")),
            "交易额": safe_num(row.get("交易额")),
            "目标品牌": TARGET_BRAND,
            "是否目标品牌商品": "是" if target else "否",
            "是否上线": "是" if online else "否",
            "规则版本": PROMPT_VERSION,
        }

        preserve_reason = None
        if not target:
            preserve_reason = "非乐心宜目标商品池"
        elif not online:
            preserve_reason = "下线商品不参与匹配"
        elif not spu:
            if safe_num(row.get("我方销量")) <= 0 and safe_num(row.get("交易额")) <= 0:
                preserve_reason = "缺少正式SPU且无销量/交易额，无定价必要"
            else:
                preserve_reason = "缺少正式SPU"
        elif not role:
            preserve_reason = "缺少最终商品组角色"
        elif sale is None or sale <= 0:
            preserve_reason = "缺少有效售价"

        if preserve_reason:
            if not target:
                rule_states.update(
                    {
                        "R02上下线过滤": "不适用：非乐心宜目标商品池",
                        "R03正式SPU": "不适用：非乐心宜目标商品池",
                        "R04商品组角色": "不适用：非乐心宜目标商品池",
                        "R05SKU角色": "不适用：非乐心宜目标商品池",
                    }
                )
            elif not online:
                rule_states.update(
                    {
                        "R03正式SPU": "不适用：下线商品不进入活动价测算",
                        "R04商品组角色": "不适用：下线商品组",
                        "R05SKU角色": "不适用：下线商品不进入活动价测算",
                    }
                )
            elif preserve_reason.startswith("缺少正式SPU且无销量"):
                rule_states.update(
                    {
                        "R03正式SPU": "不适用：无销量和交易额，无定价必要",
                        "R04商品组角色": "不适用：无销量和交易额，无定价必要",
                        "R05SKU角色": "不适用：无销量和交易额，无定价必要",
                    }
                )
            final_price = original_activity if original_activity is not None else sale
            final_rate = 1 - final_price / sale if sale and final_price is not None else None
            result = {
                **base_result,
                "参考类型": "保留原活动价",
                "参考门店": None,
                "参考商品组编码": None,
                "参考商品组名称": None,
                "参考竞对SKU": None,
                "参考补贴率层级": None,
                "参考锚定补贴率": None,
                "参考非锚定补贴率": None,
                "参考商品组加权补贴率": None,
                "实际采用参考补贴率": None,
                "加点": 0.0,
                "原始目标补贴率": final_rate,
                "净利率底线": None,
                "综合费率": None,
                "净利率底线价": None,
                "净利率补贴率上限": None,
                "角色补贴率上限": None,
                "建议活动价": final_price,
                "建议补贴率": final_rate,
                "建议活动价下净利率": None,
                "建议动作": "保留原活动价",
                "活动价测算详细逻辑": f"不进入活动价测算：{preserve_reason}；保留原活动价。",
                "最终规则状态": (
                    "失败"
                    if preserve_reason in {"缺少正式SPU", "缺少最终商品组角色", "缺少有效售价"}
                    else "不适用"
                ),
            }
            preserved += 1
            if result["最终规则状态"] == "失败":
                failures += 1
            own_results.append(result)
            rule_states.update(
                {
                    "R06参考商品组": f"不适用：{preserve_reason}",
                    "R07竞对SKU对标": f"不适用：{preserve_reason}",
                    "R08加权补贴率": f"不适用：{preserve_reason}",
                    "R09容量净利率矩阵": f"不适用：{preserve_reason}",
                    "R10净利率兜底": f"不适用：{preserve_reason}",
                    "R11角色补贴率上限": f"不适用：{preserve_reason}",
                    "R12售价封顶": f"不适用：{preserve_reason}",
                }
            )
            sku_audit.append({**base_result, **rule_states, "最终规则状态": result["最终规则状态"]})
            continue

        applicable += 1
        spu_meta = data["spu_lookup"].get(spu, {})
        capacity = capacity_key(spu_meta.get("SPU容量") or row.get("SPU容量"))
        margin = margin_key(spu_meta.get("净利率标签") or row.get("SPU净利率标签"))
        gap = gap_key(spu_meta.get("除我方外市场第一交易额-我方交易额"))
        fee_rate = num(spu_meta.get("综合费率"))
        fee_source = "SPU综合费率"
        if fee_rate is None:
            fee_rate = DEFAULT_FEE_RATE
            fee_source = "无SPU综合费率，按30%默认值"

        reference = select_reference_group(group, spu, role, refs, data)
        if reference is None:
            final_price = original_activity if original_activity is not None else sale
            final_rate = 1 - final_price / sale if sale and final_price is not None else None
            result = {
                **base_result,
                "SPU容量": capacity,
                "SPU净利率标签": margin,
                "竞争差值档位": gap,
                "参考类型": "无可用竞对参考，保留原活动价",
                "参考门店": None,
                "参考商品组编码": None,
                "参考商品组名称": None,
                "参考竞对SKU": None,
                "参考补贴率层级": None,
                "参考锚定补贴率": None,
                "参考非锚定补贴率": None,
                "参考商品组加权补贴率": None,
                "实际采用参考补贴率": None,
                "加点": 0.0,
                "原始目标补贴率": final_rate,
                "净利率底线": None,
                "综合费率": fee_rate,
                "净利率底线价": None,
                "净利率补贴率上限": None,
                "角色补贴率上限": None,
                "建议活动价": final_price,
                "建议补贴率": final_rate,
                "建议活动价下净利率": ((sale - cost) / sale - fee_rate - final_rate) if cost is not None and final_rate is not None else None,
                "建议动作": "保留原活动价",
                "活动价测算详细逻辑": "同SPU同角色下没有可用竞对商品组或有效补贴率，按规则保留原活动价。",
                "最终规则状态": "通过",
            }
            preserved += 1
            own_results.append(result)
            rule_states.update(
                {
                    "R06参考商品组": "不适用：同SPU同角色无可用竞对参考，按规则保留原价",
                    "R07竞对SKU对标": "不适用：无参考商品组",
                    "R08加权补贴率": "不适用：无有效参考，保留原价",
                    "R09容量净利率矩阵": "通过：已识别容量、净利率和差值档位，因无参考不加点",
                    "R10净利率兜底": "不适用：保留原价",
                    "R11角色补贴率上限": "不适用：保留原价",
                    "R12售价封顶": "通过",
                }
            )
            sku_audit.append({**base_result, **rule_states, "最终规则状态": "通过"})
            continue

        ref_key = (group, reference["store"], reference["group"])
        if ref_key not in reference_cache:
            competitor_rows = data["comp_by_group"][(reference["store"], reference["group"])]
            own_rows = [
                item
                for item in data["own_rows_by_group"].get(group, [])
                if item["_target"] and item["_online"]
            ]
            links, link_basis = build_sku_links(reference, own_rows, competitor_rows)
            reference_cache[ref_key] = {
                "competitor_rows": competitor_rows,
                "bundle": rate_bundle(competitor_rows),
                "links": links,
                "link_basis": link_basis,
            }
        ref_data = reference_cache[ref_key]
        bundle = ref_data["bundle"]
        linked_comp_sku = ref_data["links"].get(sku)
        linked_comp_row = competitor_lookup.get((reference["store"], linked_comp_sku)) if linked_comp_sku else None

        reference_label = None
        reference_stats = None
        if linked_comp_row and linked_comp_row.get("_metrics"):
            reference_label = "严格SKU补贴率"
            linked_metrics = linked_comp_row["_metrics"]
            reference_stats = {
                "rate": linked_metrics["rate"],
                "denominator": linked_metrics["sale"] * linked_metrics["sales"],
                "numerator": linked_metrics["subsidy"] * linked_metrics["sales"],
                "sku_count": 1,
                "weight_mode": "严格SKU直接采用",
            }
        if reference_stats is None:
            reference_label, reference_stats = choose_rate(bundle, sku_role)

        if reference_stats is None or reference_stats["rate"] is None:
            role_fallback_rows = data["comp_by_spu_role"].get((spu, role), [])
            fallback_bundle = rate_bundle(role_fallback_rows)
            reference_label, reference_stats = choose_rate(fallback_bundle, sku_role)
            if reference_stats is not None:
                reference_label = f"同SPU同角色{reference_label}"

        if reference_stats is None or reference_stats["rate"] is None:
            final_price = original_activity if original_activity is not None else sale
            final_rate = 1 - final_price / sale if final_price is not None else None
            result = {
                **base_result,
                "SPU容量": capacity,
                "SPU净利率标签": margin,
                "竞争差值档位": gap,
                "参考类型": "参考商品组无有效补贴率，保留原活动价",
                "参考门店": reference["store"],
                "参考商品组编码": reference["group"],
                "参考商品组名称": clean(data["group_rows"].get((reference["store"], reference["group"]), {}).get("展示商品名称")),
                "参考竞对SKU": linked_comp_sku,
                "参考补贴率层级": None,
                "参考锚定补贴率": bundle["anchor"]["rate"],
                "参考非锚定补贴率": bundle["non_anchor"]["rate"],
                "参考商品组加权补贴率": bundle["all"]["rate"],
                "实际采用参考补贴率": None,
                "加点": 0.0,
                "原始目标补贴率": final_rate,
                "净利率底线": None,
                "综合费率": fee_rate,
                "净利率底线价": None,
                "净利率补贴率上限": None,
                "角色补贴率上限": None,
                "建议活动价": final_price,
                "建议补贴率": final_rate,
                "建议活动价下净利率": ((sale - cost) / sale - fee_rate - final_rate) if cost is not None and final_rate is not None else None,
                "建议动作": "保留原活动价",
                "活动价测算详细逻辑": "参考商品组存在，但没有可用售价、活动价和销量形成补贴率，按规则保留原活动价。",
                "最终规则状态": "通过",
            }
            preserved += 1
            own_results.append(result)
            rule_states.update(
                {
                    "R06参考商品组": "通过",
                    "R07竞对SKU对标": "不适用：无有效严格SKU补贴率",
                    "R08加权补贴率": "不适用：参考池无有效补贴率，保留原价",
                    "R09容量净利率矩阵": "通过",
                    "R10净利率兜底": "不适用：保留原价",
                    "R11角色补贴率上限": "不适用：保留原价",
                    "R12售价封顶": "通过",
                }
            )
            sku_audit.append({**base_result, **rule_states, "最终规则状态": "通过"})
            continue

        bump, _, _ = matrix_values(capacity, gap, role, margin)
        # Multi-spec non-anchor SKU does not receive the strategic bump.
        effective_bump = 0.0 if sku_role == "非锚定品" else bump
        raw_rate = max(min(reference_stats["rate"] + effective_bump, 1.0), 0.0)
        floor_rate = None
        floor_price = None
        net_cap = None
        role_cap = None
        floor_conflict = False
        target_price = sale * (1 - raw_rate)
        final_price = min(sale, ceil_cent(max(target_price, 0.0)))
        final_rate = max(0.0, min(1.0, 1 - final_price / sale))
        new_net = (sale - cost) / sale - fee_rate - final_rate if cost is not None else None

        current_price = original_activity if original_activity is not None else sale
        if final_price < current_price - 0.005:
            action = "建议降活动价"
        elif final_price > current_price + 0.005:
            action = "建议回收补贴"
        else:
            action = "建议保持"

        group_row = data["group_rows"].get((reference["store"], reference["group"]), {})
        link_note = (
            ref_data["link_basis"].get(sku)
            if linked_comp_sku
            else "该SKU未命中严格一对一关系，按同商品组SKU角色加权补贴率承接"
        )
        logic = (
            f"规则版本={PROMPT_VERSION}；正式SPU={spu}；商品组角色={role}；SKU口径={sku_role}；"
            f"容量={capacity}；净利率标签={margin}；竞争差值档位={gap}；"
            f"参考类型={reference['type']}；参考门店={reference['store']}；参考商品组={reference['group']}；"
            f"SKU对标={link_note}；参考层级={reference_label}；参考补贴率={pct(reference_stats['rate'])}；"
            f"加点={pct(effective_bump)}（非锚定品不加点）；原始目标补贴率={pct(raw_rate)}；"
            f"综合费率={pct(fee_rate)}，来源={fee_source}，仅用于展示建议活动价下净利率；"
            f"净利率兜底=已取消，不参与定价；补贴率/角色上限=已取消，不参与定价；"
            f"售价封顶={sale:.2f}；"
            f"最终建议活动价={final_price:.2f}；建议补贴率={pct(final_rate)}；"
            f"建议活动价下净利率={pct(new_net)}。"
        )
        result = {
            **base_result,
            "SPU容量": capacity,
            "SPU净利率标签": margin,
            "竞争差值档位": gap,
            "参考类型": reference["type"],
            "参考门店": reference["store"],
            "参考商品组编码": reference["group"],
            "参考商品组名称": clean(group_row.get("展示商品名称")),
            "参考竞对SKU": linked_comp_sku,
            "参考补贴率层级": reference_label,
            "参考锚定补贴率": bundle["anchor"]["rate"],
            "参考非锚定补贴率": bundle["non_anchor"]["rate"],
            "参考商品组加权补贴率": bundle["all"]["rate"],
            "实际采用参考补贴率": reference_stats["rate"],
            "参考补贴率加权分子": reference_stats["numerator"],
            "参考补贴率加权分母": reference_stats["denominator"],
            "参考有效SKU数": reference_stats["sku_count"],
            "参考补贴率计算方式": reference_stats["weight_mode"],
            "加点": effective_bump,
            "原始目标补贴率": raw_rate,
            "净利率底线": floor_rate,
            "综合费率": fee_rate,
            "净利率底线价": floor_price,
            "净利率补贴率上限": net_cap,
            "净利率兜底状态": "已取消，不参与定价",
            "角色补贴率上限": role_cap,
            "建议活动价": final_price,
            "建议补贴率": final_rate,
            "建议活动价下净利率": new_net,
            "建议动作": action,
            "活动价测算详细逻辑": logic,
            "最终规则状态": "通过",
        }
        priced += 1
        own_results.append(result)
        rule_states.update(
            {
                "R06参考商品组": "通过",
                "R07竞对SKU对标": "通过：严格SKU" if linked_comp_sku else "不适用：未命中严格SKU，按角色池承接",
                "R08加权补贴率": "通过",
                "R09容量净利率矩阵": "通过：仅用于读取加点",
                "R10净利率兜底": "不适用：用户已取消净利率兜底",
                "R11角色补贴率上限": "不适用：用户已取消补贴率及角色上限",
                "R12售价封顶": "通过",
            }
        )
        sku_audit.append({**base_result, **rule_states, "最终规则状态": "通过"})

        own_group_result[group] = {
            "商品组编码": group,
            "活动价规则版本": PROMPT_VERSION,
            "活动价参考类型": reference["type"],
            "活动价参考门店": reference["store"],
            "活动价参考商品组编码": reference["group"],
            "活动价参考商品组名称": clean(group_row.get("展示商品名称")),
            "活动价参考补贴率": bundle["all"]["rate"],
            "活动价参考锚定补贴率": bundle["anchor"]["rate"],
            "活动价是否市场第一": reference["market_first"],
            "活动价差值档位": gap,
            "活动价加点": bump,
            "活动价净利率兜底": floor_rate,
            "活动价测算说明": logic,
        }

    result_df = pd.DataFrame(own_results)
    audit_df = pd.DataFrame(sku_audit)
    grouped_results = {
        norm_id(group): frame.copy()
        for group, frame in result_df.groupby("所属商品组编码", dropna=False)
        if norm_id(group)
    }
    group_output_rows = []
    for _, source_group in sheets["own_group"].iterrows():
        group = norm_id(source_group.get("商品组编码"))
        frame = grouped_results.get(group)
        if frame is None or frame.empty:
            group_output_rows.append(
                {
                    "商品组编码": group,
                    "活动价规则版本": PROMPT_VERSION,
                    "活动价参考类型": "无商品池SKU，保留原商品组数据",
                    "活动价测算说明": "当前商品组在我方商品池中没有可用SKU记录，不进入活动价测算。",
                    "活动价规则状态": "不适用",
                }
            )
            continue
        first = frame.iloc[0]
        valid_weight = frame[
            frame["我方售价"].notna()
            & frame["建议活动价"].notna()
            & (frame["我方销量"].fillna(0) > 0)
        ].copy()
        denominator = (valid_weight["我方售价"] * valid_weight["我方销量"]).sum()
        numerator = (
            (valid_weight["我方售价"] - valid_weight["建议活动价"])
            * valid_weight["我方销量"]
        ).sum()
        anchor = valid_weight[valid_weight["SKU口径"] == "锚定品"]
        non_anchor = valid_weight[valid_weight["SKU口径"] == "非锚定品"]

        def weighted_rate(part):
            den = (part["我方售价"] * part["我方销量"]).sum()
            if den <= 0:
                return None
            return (
                (part["我方售价"] - part["建议活动价"]) * part["我方销量"]
            ).sum() / den

        group_output_rows.append(
            {
                "商品组编码": group,
                "活动价规则版本": PROMPT_VERSION,
                "活动价参考类型": clean(first.get("参考类型")),
                "活动价参考门店": clean(first.get("参考门店")),
                "活动价参考商品组编码": norm_id(first.get("参考商品组编码")),
                "活动价参考商品组名称": clean(first.get("参考商品组名称")),
                "活动价参考补贴率": num(first.get("参考商品组加权补贴率")),
                "活动价参考锚定补贴率": num(first.get("参考锚定补贴率")),
                "活动价是否市场第一": clean(
                    own_group_result.get(group, {}).get("活动价是否市场第一")
                ),
                "活动价差值档位": clean(first.get("竞争差值档位")),
                "活动价加点": num(first.get("加点")),
                "活动价锚定目标补贴率": weighted_rate(anchor),
                "活动价非锚定目标补贴率": weighted_rate(non_anchor),
                "活动价目标加权补贴率": numerator / denominator if denominator > 0 else None,
                "活动价净利率兜底": num(first.get("净利率底线")),
                "活动价测算说明": clean(first.get("活动价测算详细逻辑")),
                "活动价规则状态": (
                    "通过"
                    if (frame["最终规则状态"] == "通过").any()
                    else "不适用"
                ),
            }
        )
    group_df = pd.DataFrame(group_output_rows)

    # Build the complete matching view: every own SKU plus every competitor SKU.
    used_competitor = set()
    for _, result in result_df.iterrows():
        own_sku = norm_id(result.get("商品编码"))
        ref_store = normalize_store_name(result.get("参考门店"))
        ref_group = norm_id(result.get("参考商品组编码"))
        competitor_rows = data["comp_by_group"].get((ref_store, ref_group), []) if ref_store and ref_group else []
        own_group = norm_id(result.get("所属商品组编码"))
        cache = reference_cache.get((own_group, ref_store, ref_group))
        linked = norm_id(result.get("参考竞对SKU"))
        if linked:
            competitor = competitor_lookup.get((ref_store, linked))
            used_competitor.add((ref_store, linked))
            full_match_rows.append(full_match_record(result, competitor, "已匹配"))
        else:
            full_match_rows.append(full_match_record(result, None, "我方SKU无严格竞对SKU"))
        # Competitor SKUs in the selected reference group without an own strict link remain visible.
        if cache:
            linked_values = set(cache["links"].values())
            for competitor in competitor_rows:
                comp_key = (ref_store, competitor["_sku"])
                if competitor["_sku"] in linked_values or comp_key in used_competitor:
                    continue
                used_competitor.add(comp_key)
                full_match_rows.append(full_match_record(None, competitor, "竞对SKU无严格我方SKU"))

    # Competitor SKUs outside selected groups are independently listed.
    for competitor in data["comp_rows"]:
        comp_key = (competitor["_store"], competitor["_sku"])
        if comp_key in used_competitor:
            continue
        full_match_rows.append(full_match_record(None, competitor, "竞对完整商品池独立SKU"))
    full_match_df = pd.DataFrame(full_match_rows)

    # New weighted subsidy rate by level-1 category, durable/fast-moving, and total.
    effective = result_df[
        (result_df["是否目标品牌商品"] == "是")
        & (result_df["是否上线"] == "是")
        & result_df["我方售价"].notna()
        & result_df["建议活动价"].notna()
        & (result_df["我方销量"].fillna(0) > 0)
    ].copy()
    effective["_den"] = effective["我方售价"] * effective["我方销量"]
    effective["_num"] = (effective["我方售价"] - effective["建议活动价"]) * effective["我方销量"]

    category_rows = []
    for level1, frame in effective.groupby("一级分类", dropna=False):
        den = frame["_den"].sum()
        category_rows.append(
            {
                "匹配类型": "一级类目",
                "匹配值": clean(level1),
                "我方新加权补贴率": frame["_num"].sum() / den if den > 0 else None,
                "加权补贴额": frame["_num"].sum(),
                "加权销售额": den,
                "有效SKU数": len(frame),
            }
        )
    big_map = {"快消品": "快消", "耐用品": "耐用"}
    for big, label in big_map.items():
        frame = effective[effective["大类"] == big]
        den = frame["_den"].sum()
        category_rows.append(
            {
                "匹配类型": "汇总",
                "匹配值": label,
                "我方新加权补贴率": frame["_num"].sum() / den if den > 0 else None,
                "加权补贴额": frame["_num"].sum(),
                "加权销售额": den,
                "有效SKU数": len(frame),
            }
        )
    den = effective["_den"].sum()
    category_rows.append(
        {
            "匹配类型": "汇总",
            "匹配值": "汇总",
            "我方新加权补贴率": effective["_num"].sum() / den if den > 0 else None,
            "加权补贴额": effective["_num"].sum(),
            "加权销售额": den,
            "有效SKU数": len(effective),
        }
    )
    category_df = pd.DataFrame(category_rows)

    activity_summary_source = result_df.copy()
    activity_summary_source["_summary_role"] = activity_summary_source.apply(
        lambda row: (
            "下线商品组"
            if row.get("是否上线") == "否"
            else clean(row.get("商品组角色")) or "未分层商品组"
        ),
        axis=1,
    )
    activity_summary_rows = []
    for role_name in (
        "SPU引流商品组",
        "SPU常规商品组",
        "SPU长尾商品组",
        "下线商品组",
        "未分层商品组",
    ):
        frame = activity_summary_source[
            activity_summary_source["_summary_role"] == role_name
        ]
        if frame.empty:
            continue
        activity_summary_rows.append(
            {
                "商品组角色": role_name,
                "SKU数": len(frame),
                "建议降活动价SKU数": int((frame["建议动作"] == "建议降活动价").sum()),
                "建议回收补贴SKU数": int((frame["建议动作"] == "建议回收补贴").sum()),
                "建议保持SKU数": int((frame["建议动作"] == "建议保持").sum()),
                "保留原活动价SKU数": int((frame["建议动作"] == "保留原活动价").sum()),
                "售价下无法满足净利率底线SKU数": int(
                    frame["建议动作"].astype(str).str.startswith("售价下无法满足").sum()
                ),
            }
        )
    activity_summary_df = pd.DataFrame(activity_summary_rows)

    summary = {
        "source": str(SOURCE),
        "prompt_version": PROMPT_VERSION,
        "total_own_sku": len(result_df),
        "target_brand_sku": int((result_df["是否目标品牌商品"] == "是").sum()),
        "excluded_brand_sku": int((result_df["是否目标品牌商品"] == "否").sum()),
        "online_target_sku": int(
            ((result_df["是否目标品牌商品"] == "是") & (result_df["是否上线"] == "是")).sum()
        ),
        "priced_sku": priced,
        "preserved_sku": preserved,
        "failed_sku": failures,
        "rule_pass_sku": int((audit_df["最终规则状态"] == "通过").sum()),
        "rule_not_applicable_sku": int((audit_df["最终规则状态"] == "不适用").sum()),
        "rule_failed_sku": int((audit_df["最终规则状态"] == "失败").sum()),
        "new_weighted_subsidy_total": float(
            category_df.loc[category_df["匹配值"] == "汇总", "我方新加权补贴率"].iloc[0]
        ),
    }

    rule_rows = []
    rule_columns = [column for column in audit_df.columns if re.match(r"R\d+", column)]
    for column in rule_columns:
        values = audit_df[column].fillna("").astype(str)
        rule_rows.append(
            {
                "规则编号": column.split("目标")[0] if column.startswith("R01") else re.match(r"R\d+", column).group(0),
                "规则名称": re.sub(r"^R\d+", "", column),
                "覆盖SKU数": len(values),
                "通过SKU数": int(values.str.startswith("通过").sum()),
                "不适用SKU数": int(values.str.startswith("不适用").sum()),
                "失败SKU数": int(values.str.startswith("失败").sum()),
                "规则结论": "通过" if int(values.str.startswith("失败").sum()) == 0 else "失败",
            }
        )
    static_tests = [
        ("T01", "高容量引流竞对领先>1000高净利率加点", PARAMS[("高容量", "竞对领先>1000", "SPU引流商品组")]["bumps"][0] == 0.10),
        ("T02", "高容量常规竞对领先>1000高净利率加点", PARAMS[("高容量", "竞对领先>1000", "SPU常规商品组")]["bumps"][0] == 0.05),
        ("T03", "中容量引流竞对领先>1000高净利率加点", PARAMS[("中容量", "竞对领先>1000", "SPU引流商品组")]["bumps"][0] == 0.05),
        ("T04", "中容量常规200至1000高净利率加点", PARAMS[("中容量", "200<竞对领先<1000", "SPU常规商品组")]["bumps"][0] == 0.02),
        (
            "T05",
            "净利率兜底已取消",
            result_df.loc[result_df["最终规则状态"] == "通过", "净利率底线价"].isna().all()
            and result_df.loc[result_df["最终规则状态"] == "通过", "净利率补贴率上限"].isna().all(),
        ),
        (
            "T06",
            "补贴率及角色上限已取消",
            result_df.loc[result_df["最终规则状态"] == "通过", "角色补贴率上限"].isna().all(),
        ),
        (
            "T07",
            "正加点SKU原始目标补贴率不低于参考",
            (
                result_df.loc[result_df["加点"].fillna(0) > 0, "原始目标补贴率"]
                + 1e-9
                >= result_df.loc[result_df["加点"].fillna(0) > 0, "实际采用参考补贴率"]
            ).all(),
        ),
        ("T08", "所有SKU均有最终规则状态", result_df["最终规则状态"].notna().all()),
        ("T09", "所有有效售价SKU均有建议活动价", result_df.loc[result_df["我方售价"].fillna(0) > 0, "建议活动价"].notna().all()),
        ("T10", "建议活动价不超过售价", (result_df["建议活动价"].fillna(0) <= result_df["我方售价"].fillna(0) + 1e-9).all()),
        ("T11", "无负活动价", (result_df["建议活动价"].fillna(0) >= 0).all()),
        ("T12", "规则失败SKU为零", summary["rule_failed_sku"] == 0),
    ]
    for code, name, passed in static_tests:
        rule_rows.append(
            {
                "规则编号": code,
                "规则名称": name,
                "覆盖SKU数": len(result_df),
                "通过SKU数": len(result_df) if passed else 0,
                "不适用SKU数": 0,
                "失败SKU数": 0 if passed else len(result_df),
                "规则结论": "通过" if passed else "失败",
            }
        )
    rule_check_df = pd.DataFrame(rule_rows)
    summary["all_applicable_rules_passed"] = bool(
        (rule_check_df["规则结论"] == "通过").all()
    )
    summary["rule_check_rows"] = len(rule_check_df)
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


def full_match_record(own, competitor, status):
    record = {
        "SKU对标状态": status,
        "我方SPU商品组标签": clean(own.get("商品组角色")) if own is not None else None,
        "正式SPU": clean(own.get("正式SPU")) if own is not None else clean(competitor.get("_spu")) if competitor else None,
        "我方商品组编码": norm_id(own.get("所属商品组编码")) if own is not None else None,
        "我方商品编码": norm_id(own.get("商品编码")) if own is not None else None,
        "我方SKU角色": clean(own.get("SKU口径")) if own is not None else None,
        "我方商品名称": clean(own.get("商品名称")) if own is not None else None,
        "我方规格": clean(own.get("规格")) if own is not None else None,
        "我方售价": num(own.get("我方售价")) if own is not None else None,
        "我方原活动价": num(own.get("原活动价")) if own is not None else None,
        "我方销量": num(own.get("我方销量")) if own is not None else None,
        "竞对门店": clean(competitor.get("_store")) if competitor else None,
        "竞对商品组编码": norm_id(competitor.get("_group")) if competitor else None,
        "竞对sku_id": norm_id(competitor.get("_sku")) if competitor else None,
        "竞对SKU角色": clean(competitor.get("sku_role")) if competitor else None,
        "竞对商品名称": clean(competitor.get("商品名称")) if competitor else None,
        "竞对规格": clean(competitor.get("规格")) if competitor else None,
        "竞对售价": num(competitor.get("售价")) if competitor else None,
        "竞对活动价": num(competitor.get("活动价_数值")) if competitor else None,
        "竞对平均销量": num(competitor.get("分摊销量")) if competitor else None,
        "竞对补贴率": num(competitor.get("补贴率")) if competitor else None,
        "参考类型": clean(own.get("参考类型")) if own is not None else None,
        "参考补贴率层级": clean(own.get("参考补贴率层级")) if own is not None else None,
        "实际采用参考补贴率": num(own.get("实际采用参考补贴率")) if own is not None else None,
        "加点": num(own.get("加点")) if own is not None else None,
        "净利率底线价": num(own.get("净利率底线价")) if own is not None else None,
        "建议活动价": num(own.get("建议活动价")) if own is not None else None,
        "建议补贴率": num(own.get("建议补贴率")) if own is not None else None,
        "建议活动价下净利率": num(own.get("建议活动价下净利率")) if own is not None else None,
        "活动价测算详细逻辑": clean(own.get("活动价测算详细逻辑")) if own is not None else None,
    }
    return record


def write_outputs(
    result_df,
    group_df,
    audit_df,
    full_match_df,
    category_df,
    rule_check_df,
    activity_summary_df,
    summary,
):
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    result_df.to_csv(OUT_DIR / "own_activity_results.csv", index=False, encoding="utf-8-sig")
    group_df.to_csv(OUT_DIR / "group_activity_results.csv", index=False, encoding="utf-8-sig")
    audit_df.to_csv(OUT_DIR / "sku_rule_audit.csv", index=False, encoding="utf-8-sig")
    full_match_df.to_csv(OUT_DIR / "full_sku_matches.csv", index=False, encoding="utf-8-sig")
    category_df.to_csv(OUT_DIR / "level1_new_weighted_subsidy.csv", index=False, encoding="utf-8-sig")
    rule_check_df.to_csv(OUT_DIR / "rule_check_summary.csv", index=False, encoding="utf-8-sig")
    activity_summary_df.to_csv(
        OUT_DIR / "activity_summary.csv", index=False, encoding="utf-8-sig"
    )
    result_df.to_json(
        OUT_DIR / "own_activity_results.jsonl",
        orient="records",
        lines=True,
        force_ascii=False,
    )
    group_df.to_json(
        OUT_DIR / "group_activity_results.jsonl",
        orient="records",
        lines=True,
        force_ascii=False,
    )
    category_df.to_json(
        OUT_DIR / "level1_new_weighted_subsidy.json",
        orient="records",
        force_ascii=False,
    )
    rule_check_df.to_json(
        OUT_DIR / "rule_check_summary.json",
        orient="records",
        force_ascii=False,
    )
    activity_summary_df.to_json(
        OUT_DIR / "activity_summary.json",
        orient="records",
        force_ascii=False,
    )
    (OUT_DIR / "summary.json").write_text(
        json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def main():
    sheets = load_inputs()
    data = prepare_data(sheets)
    outputs = calculate(sheets, data)
    write_outputs(*outputs)
    print(json.dumps(outputs[-1], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
