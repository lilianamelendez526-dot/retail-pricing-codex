#!/usr/bin/env python3
"""Run the final full-SPU, full-group, full-SKU activity-price rules.

The legacy calculator remains untouched for traceability. This module reuses
its data preparation and SKU matching helpers, then applies the confirmed
2026-07-30 pricing rules with explicit per-SKU audit states.
"""

from __future__ import annotations

import json
import math
import re
from collections import defaultdict

import pandas as pd

import calc_full_activity_prices as legacy


PROMPT_VERSION = "2026-07-30-全量SKU分层补位加点引流校准-取消全部风险及进价限制版"
COMPETITOR_STORES = legacy.COMPETITOR_STORES
TARGET_BRAND = legacy.TARGET_BRAND
DEFAULT_FEE_RATE = legacy.DEFAULT_FEE_RATE


def weighted_stats(rows, rate_field=None):
    denominator = 0.0
    numerator = 0.0
    sku_count = 0
    for row in rows:
        metrics = row.get("_metrics")
        if not metrics or metrics["sales"] <= 0:
            continue
        rate = row.get(rate_field) if rate_field else metrics["rate"]
        rate = legacy.num(rate)
        if rate is None:
            continue
        weight = metrics["sale"] * metrics["sales"]
        if weight <= 0:
            continue
        denominator += weight
        numerator += rate * weight
        sku_count += 1
    return {
        "rate": numerator / denominator if denominator > 0 else None,
        "denominator": denominator,
        "numerator": numerator,
        "sku_count": sku_count,
        "weight_mode": "按补贴额加权：sum((售价-活动价)×销量)/sum(售价×销量)"
        if denominator > 0
        else "无正销量有效SKU，不使用算术平均",
    }


def rate_bundle(rows):
    return {
        "anchor": weighted_stats(
            [row for row in rows if row.get("sku_role") == "锚定品"]
        ),
        "non_anchor": weighted_stats(
            [row for row in rows if row.get("sku_role") == "非锚定品"]
        ),
        "all": weighted_stats(rows),
    }


def choose_bundle_rate(bundle, sku_role):
    if sku_role == "锚定品":
        order = (
            ("参考锚定补贴率", bundle["anchor"]),
            ("参考商品组加权补贴率", bundle["all"]),
        )
    elif sku_role == "非锚定品":
        order = (
            ("参考非锚定补贴率", bundle["non_anchor"]),
            ("参考商品组加权补贴率", bundle["all"]),
        )
    else:
        order = (("参考商品组加权补贴率", bundle["all"]),)
    for label, stats in order:
        if stats["rate"] is not None:
            return label, stats
    return None, None


def category_name(row, own=False):
    if own:
        return legacy.clean(row.get("三级分类"))
    return legacy.clean(row.get("三级类目")) or legacy.clean(
        row.get("三级类目名称")
    )


def sku_fee_rate(sale, city):
    if sale is None or sale <= 0:
        return None, None, "缺少有效售价，综合费率留空"
    cap = 12.6 if str(city or "").strip() == "北京" else 11.4
    amount = min(0.30 * sale, cap)
    city_label = "北京" if str(city or "").strip() == "北京" else "非北京"
    return amount / sale, amount, f"{city_label}：min(30%×售价,{cap})"


def is_multispec_sku(sku_role):
    return sku_role in {"锚定品", "非锚定品"}


HIGH_NON_ANCHOR_BUMPS = {
    ("竞对领先>1000", "SPU引流商品组"): [0.03, 0.02, 0.01, 0.0, 0.0],
    ("竞对领先>1000", "SPU常规商品组"): [0.02, 0.01, 0.0, 0.0, 0.0],
    ("200<竞对领先<1000", "SPU引流商品组"): [0.02, 0.01, 0.0, 0.0, 0.0],
    ("200<竞对领先<1000", "SPU常规商品组"): [0.01, 0.0, 0.0, 0.0, 0.0],
}


def bump_value(capacity, gap, role, margin, sku_role, market_first):
    if market_first == "是":
        return 0.0, "我方同角色市场第一，参考有效市场第二，不再加点"
    main_bump, _, _ = legacy.matrix_values(capacity, gap, role, margin)
    if capacity == "高容量" and sku_role == "非锚定品":
        values = HIGH_NON_ANCHOR_BUMPS.get((gap, role), [0, 0, 0, 0, 0])
        return values[legacy.MARGIN_INDEX[margin]], "高容量多规格非锚定品专用加点矩阵"
    if capacity == "中容量" and sku_role == "非锚定品":
        return main_bump, "中容量非锚定品执行已确认的中容量主矩阵"
    return main_bump, "单规格或锚定品执行容量主矩阵"


def risk_values(capacity, gap, role, sale, cost, fee_rate):
    gross_margin = (
        (sale - cost) / sale
        if cost is not None and sale is not None and sale > 0
        else None
    )
    return {
        "min_net_margin": None,
        "role_cap": None,
        "gross_margin": gross_margin,
        "net_cap": None,
        "floor_price": None,
        "status": (
            "已全局取消，不参与定价"
            if cost is not None
            else "已全局取消；缺少进价也不阻断定价"
        ),
    }


def prepare_extended_data(sheets):
    data = legacy.prepare_data(sheets)
    own_by_spu_role = defaultdict(list)
    own_by_category = defaultdict(list)
    for _, row in data["own_pool"].iterrows():
        record = row.to_dict()
        group = record["_group"]
        role = legacy.normalize_role(
            data["own_group_lookup"].get(group, {}).get("最终商品组角色")
            or record.get("所属商品组角色")
        )
        record["_role"] = role
        record["_category"] = category_name(record, own=True)
        if (
            record["_target"]
            and record["_online"]
            and record["_spu"]
            and role
            and record["_metrics"]
        ):
            own_by_spu_role[(record["_spu"], role)].append(record)
            if record["_category"]:
                own_by_category[record["_category"]].append(record)

    comp_by_category = defaultdict(list)
    for record in data["comp_rows"]:
        record["_category"] = category_name(record, own=False)
        if record["_category"]:
            comp_by_category[record["_category"]].append(record)
    data["own_by_spu_role"] = own_by_spu_role
    data["own_by_category"] = own_by_category
    data["comp_by_category"] = comp_by_category
    return data


def build_reference_cache(reference, own_group, data):
    competitor_rows = data["comp_by_group"].get(
        (reference["store"], reference["group"]), []
    )
    own_rows = [
        row
        for row in data["own_rows_by_group"].get(own_group, [])
        if row["_target"] and row["_online"]
    ]
    links, link_basis = legacy.build_sku_links(
        reference, own_rows, competitor_rows
    )
    return {
        "competitor_rows": competitor_rows,
        "bundle": rate_bundle(competitor_rows),
        "links": links,
        "link_basis": link_basis,
    }


def make_reference_stats(rate, label, denominator=0.0, numerator=0.0, count=0):
    if rate is None:
        return None, None
    return label, {
        "rate": rate,
        "denominator": denominator,
        "numerator": numerator,
        "sku_count": count,
        "weight_mode": label,
    }


def external_original_rate(row):
    metrics = row.get("_metrics")
    return metrics["rate"] if metrics else None


def weighted_resolved(records, selector):
    rows = []
    for record in records:
        if record.get("_base_reference_rate") is None:
            continue
        source = record["_source"]
        metrics = source.get("_metrics")
        if not metrics:
            continue
        rows.append(
            {
                "_metrics": metrics,
                "_resolved_rate": record["_base_reference_rate"],
            }
        )
    return weighted_stats(rows, "_resolved_rate")


def build_initial_records(sheets, data):
    refs = legacy.build_reference_matches(sheets)
    competitor_lookup = {
        (row["_store"], row["_sku"]): row
        for row in data["comp_rows"]
        if row["_sku"]
    }
    reference_cache = {}
    records = []

    for _, source_row in data["own_pool"].iterrows():
        row = source_row.to_dict()
        sku = row["_sku"]
        group = row["_group"]
        spu = row["_spu"]
        role = legacy.normalize_role(
            data["own_group_lookup"].get(group, {}).get("最终商品组角色")
            or row.get("所属商品组角色")
        )
        sku_role = row["_sku_role"]
        metrics = row["_metrics"]
        sale = metrics["sale"] if metrics else legacy.num(row.get("我方售价"))
        original_activity = (
            metrics["activity"] if metrics else legacy.num(row.get("我方活动价"))
        )
        cost = legacy.num(row.get("我方进价"))
        target = bool(row["_target"])
        online = bool(row["_online"])

        spu_meta = data["spu_lookup"].get(spu, {})
        capacity = legacy.capacity_key(
            spu_meta.get("SPU容量") or row.get("SPU容量")
        )
        margin = legacy.margin_key(
            spu_meta.get("净利率标签") or row.get("SPU净利率标签")
        )
        gap = legacy.gap_key(
            spu_meta.get("除我方外市场第一交易额-我方交易额")
        )
        city = legacy.clean(row.get("城市"))
        fee_rate, fee_amount, fee_source = sku_fee_rate(sale, city)
        if fee_rate is None:
            fee_rate = DEFAULT_FEE_RATE
            fee_source = "SKU综合费率无法计算，采用30%默认综合费率"

        reference = None
        ref_data = None
        linked_comp_sku = None
        linked_comp_row = None
        reference_label = None
        reference_stats = None

        eligible = target and online and bool(spu) and bool(role) and sale is not None and sale > 0
        if eligible:
            reference = legacy.select_reference_group(
                group, spu, role, refs, data
            )
        if reference:
            cache_key = (group, reference["store"], reference["group"])
            if cache_key not in reference_cache:
                reference_cache[cache_key] = build_reference_cache(
                    reference, group, data
                )
            ref_data = reference_cache[cache_key]
            linked_comp_sku = ref_data["links"].get(sku)
            linked_comp_row = (
                competitor_lookup.get((reference["store"], linked_comp_sku))
                if linked_comp_sku
                else None
            )
            if linked_comp_row and linked_comp_row.get("_metrics"):
                metrics_ref = linked_comp_row["_metrics"]
                reference_label = "严格匹配竞对SKU补贴率"
                reference_stats = {
                    "rate": metrics_ref["rate"],
                    "denominator": metrics_ref["sale"] * metrics_ref["sales"],
                    "numerator": metrics_ref["subsidy"] * metrics_ref["sales"],
                    "sku_count": 1,
                    "weight_mode": "严格匹配竞对SKU直接采用",
                }
            if reference_stats is None:
                label, stats = choose_bundle_rate(ref_data["bundle"], sku_role)
                if stats and stats["rate"] is not None:
                    reference_label = f"已匹配竞对商品组对应SKU角色补贴率/{label}"
                    reference_stats = stats

        records.append(
            {
                "_source": row,
                "_sku": sku,
                "_group": group,
                "_spu": spu,
                "_role": role,
                "_sku_role": sku_role,
                "_category": category_name(row, own=True),
                "_target": target,
                "_online": online,
                "_eligible": eligible,
                "_sale": sale,
                "_cost": cost,
                "_original_activity": original_activity,
                "_capacity": capacity,
                "_margin": margin,
                "_gap": gap,
                "_fee_rate": fee_rate,
                "_fee_amount": fee_amount,
                "_fee_source": fee_source,
                "_reference": reference,
                "_ref_data": ref_data,
                "_linked_comp_sku": linked_comp_sku,
                "_linked_comp_row": linked_comp_row,
                "_reference_label": reference_label,
                "_reference_stats": reference_stats,
                "_base_reference_rate": (
                    reference_stats["rate"] if reference_stats else None
                ),
            }
        )
    return records, reference_cache, competitor_lookup


def apply_fallback_chain(records, data):
    by_spu_role = defaultdict(list)
    by_category = defaultdict(list)
    for record in records:
        if record["_eligible"]:
            by_spu_role[(record["_spu"], record["_role"])].append(record)
            if record["_category"]:
                by_category[record["_category"]].append(record)

    # Layer 3: same SPU + same group role + own weighted rate, using only
    # higher-priority resolved own SKUs to avoid circular self-reference.
    for key, group_records in by_spu_role.items():
        stats = weighted_resolved(group_records, key)
        if stats["rate"] is None:
            continue
        for record in group_records:
            if record["_base_reference_rate"] is None:
                record["_reference_label"] = "同SPU+同商品组角色+我方加权补贴率"
                record["_reference_stats"] = stats
                record["_base_reference_rate"] = stats["rate"]

    # Layer 4: same SPU + same group role + competitor market weighted rate.
    for record in records:
        if not record["_eligible"] or record["_base_reference_rate"] is not None:
            continue
        rows = data["comp_by_spu_role"].get(
            (record["_spu"], record["_role"]), []
        )
        stats = weighted_stats(rows)
        if stats["rate"] is not None:
            record["_reference_label"] = "同SPU+同商品组角色+市场加权补贴率"
            record["_reference_stats"] = stats
            record["_base_reference_rate"] = stats["rate"]

    # Layer 5: own weighted rate in the SKU's level-3 category, again based on
    # higher-priority resolved own SKUs only.
    for category, category_records in by_category.items():
        stats = weighted_resolved(category_records, category)
        if stats["rate"] is None:
            continue
        for record in category_records:
            if record["_base_reference_rate"] is None:
                record["_reference_label"] = "SPU所属三级类目我方加权补贴率"
                record["_reference_stats"] = stats
                record["_base_reference_rate"] = stats["rate"]

    # Layer 6: competitor market weighted rate in the level-3 category.
    for record in records:
        if not record["_eligible"] or record["_base_reference_rate"] is not None:
            continue
        stats = weighted_stats(
            data["comp_by_category"].get(record["_category"], [])
        )
        if stats["rate"] is not None:
            record["_reference_label"] = "SPU所属三级类目市场加权补贴率"
            record["_reference_stats"] = stats
            record["_base_reference_rate"] = stats["rate"]


def apply_bumps_and_inflow_floor(records, data):
    group_records = defaultdict(list)
    for record in records:
        if not record["_eligible"] or record["_base_reference_rate"] is None:
            continue
        reference = record["_reference"]
        market_first = reference["market_first"] if reference else "否"
        bump, bump_source = bump_value(
            record["_capacity"],
            record["_gap"],
            record["_role"],
            record["_margin"],
            record["_sku_role"],
            market_first,
        )
        record["_bump"] = bump
        record["_bump_source"] = bump_source
        record["_pre_floor_target_rate"] = min(
            max(record["_base_reference_rate"] + bump, 0.0), 1.0
        )
        record["_inflow_floor_rate"] = None
        record["_inflow_delta"] = 0.0
        record["_inflow_floor_source"] = "不适用：非SPU引流商品组"
        group_records[record["_group"]].append(record)

    for group, rows in group_records.items():
        if not rows or rows[0]["_role"] != "SPU引流商品组":
            continue
        reference = rows[0]["_reference"]
        floor_rate = None
        floor_source = None
        if reference:
            bundle = rows[0]["_ref_data"]["bundle"]
            floor_rate = bundle["all"]["rate"]
            floor_source = (
                f"最高销量有效对标竞对引流商品组"
                f"{reference['store']}/{reference['group']}加权补贴率"
            )
        if floor_rate is None:
            stats = weighted_stats(
                data["comp_by_spu_role"].get(
                    (rows[0]["_spu"], "SPU引流商品组"), []
                )
            )
            floor_rate = stats["rate"]
            floor_source = "同SPU竞对引流组市场加权补贴率"
        if floor_rate is None:
            for record in rows:
                record["_inflow_floor_source"] = "不适用：无有效市场引流组补贴率"
            continue

        denominator = 0.0
        numerator = 0.0
        for record in rows:
            metrics = record["_source"].get("_metrics")
            if not metrics or metrics["sales"] <= 0:
                continue
            weight = metrics["sale"] * metrics["sales"]
            denominator += weight
            numerator += record["_pre_floor_target_rate"] * weight
        own_rate = numerator / denominator if denominator > 0 else None
        delta = max(floor_rate - own_rate, 0.0) if own_rate is not None else 0.0
        for record in rows:
            record["_inflow_floor_rate"] = floor_rate
            record["_inflow_delta"] = delta
            record["_inflow_floor_source"] = (
                f"{floor_source}；加点后我方组内加权补贴率="
                f"{legacy.pct(own_rate)}；统一校准点位={legacy.pct(delta)}"
                if own_rate is not None
                else f"{floor_source}；我方组内无正销量，无法执行组内加权校准"
            )


def preserve_result(record, reason, status="不适用"):
    sale = record["_sale"]
    final_price = (
        record["_original_activity"]
        if record["_original_activity"] is not None
        else sale
    )
    final_rate = (
        1 - final_price / sale
        if sale is not None and sale > 0 and final_price is not None
        else None
    )
    return {
        "参考类型": reason,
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
        "引流组市场补贴率底线": None,
        "引流组补贴率校准点位": 0.0,
        "引流组补贴率校准状态": "不适用",
        "原始目标补贴率": final_rate,
        "净利率底线": None,
        "综合费率": record["_fee_rate"],
        "我方毛利率": None,
        "净利率底线价": None,
        "净利率补贴率上限": None,
        "净利率兜底状态": f"不适用：{reason}",
        "角色补贴率上限": None,
        "建议活动价": final_price,
        "建议补贴率": final_rate,
        "建议活动价下净利率": None,
        "建议动作": "保留原活动价",
        "活动价测算详细逻辑": f"{reason}；为避免无依据或无风险数据定价，保留外部实际原活动价。",
        "最终规则状态": status,
    }


def finalize_prices(records):
    for record in records:
        if not record["_eligible"]:
            if not record["_target"]:
                reason = "非乐心宜目标商品"
            elif not record["_online"]:
                reason = "下线商品不参与匹配"
            elif not record["_spu"]:
                reason = "缺少正式SPU"
            elif not record["_role"]:
                reason = "缺少最终商品组角色"
            else:
                reason = "缺少有效售价"
            record["_result"] = preserve_result(record, reason)
            continue
        if record["_base_reference_rate"] is None:
            record["_result"] = preserve_result(
                record, "六层补位链均无有效正销量加权补贴率"
            )
            continue
        risk = risk_values(
            record["_capacity"],
            record["_gap"],
            record["_role"],
            record["_sale"],
            record["_cost"],
            record["_fee_rate"],
        )
        target_before_cap = min(
            max(
                record["_pre_floor_target_rate"] + record["_inflow_delta"],
                0.0,
            ),
            1.0,
        )
        effective_cap = 1.0
        final_target_rate = target_before_cap
        target_price = record["_sale"] * (1 - target_before_cap)
        final_price = legacy.ceil_cent(
            min(record["_sale"], max(target_price, 0.0))
        )
        final_rate = max(
            min(1 - final_price / record["_sale"], 1.0), 0.0
        )
        new_net = (
            (record["_sale"] - record["_cost"]) / record["_sale"]
            - record["_fee_rate"]
            - final_rate
            if record["_cost"] is not None
            else None
        )
        current_price = (
            record["_original_activity"]
            if record["_original_activity"] is not None
            else record["_sale"]
        )
        if final_price < current_price - 0.005:
            action = "建议降活动价"
        elif final_price > current_price + 0.005:
            action = "建议回收补贴"
        else:
            action = "建议保持"

        reference = record["_reference"]
        ref_data = record["_ref_data"]
        bundle = ref_data["bundle"] if ref_data else None
        group_row = (
            legacy.clean(
                record["_source"].get("活动价参考商品组名称")
            )
            or None
        )
        if reference:
            group_row = legacy.clean(
                record["_source"].get("活动价参考商品组名称")
            )
        link_note = (
            ref_data["link_basis"].get(record["_sku"])
            if ref_data and record["_linked_comp_sku"]
            else "未形成严格SKU关系，按确认的补位优先级取得参考补贴率"
        )
        cap_note = "净利率、补贴率上限和缺进价限制已全局取消"
        logic = (
            f"规则版本={PROMPT_VERSION}；正式SPU={record['_spu']}；"
            f"商品组角色={record['_role']}；SKU口径={record['_sku_role']}；"
            f"容量={record['_capacity']}；净利率标签={record['_margin']}；"
            f"竞争差值档位={record['_gap']}；"
            f"参考优先级={record['_reference_label']}；"
            f"参考门店={reference['store'] if reference else '无直接参考商品组'}；"
            f"参考商品组={reference['group'] if reference else '无'}；"
            f"SKU对标={link_note}；"
            f"基础参考补贴率={legacy.pct(record['_base_reference_rate'])}；"
            f"加点={legacy.pct(record['_bump'])}，依据={record['_bump_source']}；"
            f"引流组校准={record['_inflow_floor_source']}；"
            f"最终目标补贴率={legacy.pct(final_target_rate)}；"
            f"我方毛利率={legacy.pct(risk['gross_margin'])}；"
            f"综合费率={legacy.pct(record['_fee_rate'])}，来源={record['_fee_source']}；"
            f"{cap_note}；进价仅用于观察毛利率和净利率，不参与定价；"
            f"建议活动价={final_price:.2f}；建议补贴率={legacy.pct(final_rate)}；"
            f"建议活动价下净利率={legacy.pct(new_net)}。"
        )
        record["_effective_cap"] = effective_cap
        record["_result"] = {
            "参考类型": (
                reference["type"] if reference else "六层补位链参考"
            ),
            "参考门店": reference["store"] if reference else None,
            "参考商品组编码": reference["group"] if reference else None,
            "参考商品组名称": group_row,
            "参考竞对SKU": record["_linked_comp_sku"],
            "参考补贴率层级": record["_reference_label"],
            "参考锚定补贴率": (
                bundle["anchor"]["rate"] if bundle else None
            ),
            "参考非锚定补贴率": (
                bundle["non_anchor"]["rate"] if bundle else None
            ),
            "参考商品组加权补贴率": (
                bundle["all"]["rate"] if bundle else None
            ),
            "实际采用参考补贴率": record["_base_reference_rate"],
            "参考补贴率加权分子": record["_reference_stats"]["numerator"],
            "参考补贴率加权分母": record["_reference_stats"]["denominator"],
            "参考有效SKU数": record["_reference_stats"]["sku_count"],
            "参考补贴率计算方式": record["_reference_stats"]["weight_mode"],
            "加点": record["_bump"],
            "引流组市场补贴率底线": record["_inflow_floor_rate"],
            "引流组补贴率校准点位": record["_inflow_delta"],
            "引流组补贴率校准状态": record["_inflow_floor_source"],
            "原始目标补贴率": target_before_cap,
            "净利率底线": risk["min_net_margin"],
            "综合费率": record["_fee_rate"],
            "我方毛利率": risk["gross_margin"],
            "净利率底线价": risk["floor_price"],
            "净利率补贴率上限": risk["net_cap"],
            "净利率兜底状态": risk["status"],
            "角色补贴率上限": risk["role_cap"],
            "建议活动价": final_price,
            "建议补贴率": final_rate,
            "建议活动价下净利率": new_net,
            "建议动作": action,
            "活动价测算详细逻辑": logic,
            "最终规则状态": "通过",
        }


def calibrate_rounded_inflow_groups(records):
    groups = defaultdict(list)
    for record in records:
        if (
            record.get("_result", {}).get("最终规则状态") == "通过"
            and record["_role"] == "SPU引流商品组"
            and record["_inflow_floor_rate"] is not None
        ):
            groups[record["_group"]].append(record)

    for rows in groups.values():
        denominator = 0.0
        numerator = 0.0
        for record in rows:
            metrics = record["_source"].get("_metrics")
            if not metrics or metrics["sales"] <= 0:
                continue
            denominator += metrics["sale"] * metrics["sales"]
            numerator += (
                record["_sale"] - record["_result"]["建议活动价"]
            ) * metrics["sales"]
        if denominator <= 0:
            continue
        floor_rate = rows[0]["_inflow_floor_rate"]
        current_rate = numerator / denominator
        deficit = max((floor_rate - current_rate) * denominator, 0.0)
        if deficit <= 1e-9:
            for record in rows:
                record["_result"]["引流组补贴率校准状态"] += (
                    f"；取整后组内加权补贴率={legacy.pct(current_rate)}，已达底线"
                )
            continue

        candidates = sorted(
            rows,
            key=lambda record: -(
                record["_source"]["_metrics"]["sales"]
                if record["_source"].get("_metrics")
                else 0
            ),
        )
        for record in candidates:
            metrics = record["_source"].get("_metrics")
            if not metrics or metrics["sales"] <= 0:
                continue
            minimum_price = record["_sale"] * (1 - record["_effective_cap"])
            current_price = record["_result"]["建议活动价"]
            max_cents = max(
                int(math.floor((current_price - minimum_price + 1e-9) * 100)),
                0,
            )
            if max_cents <= 0:
                continue
            needed_cents = int(
                math.ceil(deficit / (0.01 * metrics["sales"]) - 1e-9)
            )
            used_cents = min(max_cents, needed_cents)
            if used_cents <= 0:
                continue
            new_price = round(current_price - used_cents * 0.01, 2)
            record["_result"]["建议活动价"] = new_price
            record["_result"]["建议补贴率"] = 1 - new_price / record["_sale"]
            record["_result"]["建议活动价下净利率"] = (
                (record["_sale"] - record["_cost"]) / record["_sale"]
                - record["_fee_rate"]
                - record["_result"]["建议补贴率"]
                if record["_cost"] is not None
                else None
            )
            deficit -= used_cents * 0.01 * metrics["sales"]
            if deficit <= 1e-9:
                break

        denominator = 0.0
        numerator = 0.0
        for record in rows:
            metrics = record["_source"].get("_metrics")
            if not metrics or metrics["sales"] <= 0:
                continue
            denominator += metrics["sale"] * metrics["sales"]
            numerator += (
                record["_sale"] - record["_result"]["建议活动价"]
            ) * metrics["sales"]
        final_rate = numerator / denominator if denominator > 0 else None
        reached = final_rate is not None and final_rate + 1e-9 >= floor_rate
        for record in rows:
            record["_result"]["引流组补贴率校准状态"] += (
                f"；分币校准后组内加权补贴率={legacy.pct(final_rate)}；"
                + ("达到底线" if reached else "受活动价0元下限或分币取整约束，未达到市场引流组补贴率")
            )
            record["_result"]["活动价测算详细逻辑"] += (
                f" 分币校准后引流组加权补贴率={legacy.pct(final_rate)}，"
                + ("达到市场底线。" if reached else "因活动价0元下限或分币取整约束未达到市场底线。")
            )


def base_output(record):
    row = record["_source"]
    return {
        "原表行号": row["_row"],
        "商品编码": record["_sku"],
        "所属商品组编码": record["_group"],
        "正式SPU": record["_spu"],
        "大类": legacy.clean(row.get("大类")),
        "一级分类": legacy.clean(row.get("一级分类")),
        "二级分类": legacy.clean(row.get("二级分类")),
        "三级分类": legacy.clean(row.get("三级分类")),
        "商品名称": legacy.clean(row.get("商品名称")),
        "规格": legacy.clean(row.get("规格")),
        "商品组角色": record["_role"],
        "SKU口径": record["_sku_role"],
        "我方售价": record["_sale"],
        "我方进价": record["_cost"],
        "原活动价": record["_original_activity"],
        "原补贴率": external_original_rate(row),
        "我方销量": legacy.safe_num(row.get("我方销量")),
        "交易额": legacy.safe_num(row.get("交易额")),
        "目标品牌": TARGET_BRAND,
        "城市": legacy.clean(row.get("城市")),
        "综合费率金额": record.get("_fee_amount"),
        "综合费率来源": record.get("_fee_source"),
        "是否目标品牌商品": "是" if record["_target"] else "否",
        "是否上线": "是" if record["_online"] else "否",
        "规则版本": PROMPT_VERSION,
        "SPU容量": record["_capacity"],
        "SPU净利率标签": record["_margin"],
        "竞争差值档位": record["_gap"],
    }


def build_audit(record):
    result = record["_result"]
    eligible = record["_eligible"]
    has_reference = record["_base_reference_rate"] is not None
    return {
        **base_output(record),
        "R01目标品牌范围": (
            "通过"
            if record["_target"]
            else f"不适用：非{TARGET_BRAND}目标商品"
        ),
        "R02上下线过滤": "通过" if record["_online"] else "不适用：下线商品",
        "R03正式SPU": "通过" if record["_spu"] else "不适用：缺少正式SPU，保留原价",
        "R04商品组角色": "通过" if record["_role"] else "不适用：缺少最终商品组角色",
        "R05SKU角色": "通过" if record["_sku_role"] else "失败：缺少SKU角色",
        "R06参考商品组": (
            "通过：已确认商品组参考"
            if record["_reference"]
            else "不适用：进入六层补位链"
        ),
        "R07严格SKU对标": (
            "通过：严格SKU补贴率"
            if record["_linked_comp_sku"]
            else "不适用：未形成严格SKU配对"
        ),
        "R08六层补位链": (
            f"通过：{record['_reference_label']}"
            if has_reference
            else "不适用：六层均无正销量加权率"
        ),
        "R09单多规格加点": (
            f"通过：{record.get('_bump_source')}"
            if eligible and has_reference
            else "不适用：未进入重新定价"
        ),
        "R10引流组校准": (
            f"通过：{result.get('引流组补贴率校准状态')}"
            if record["_role"] == "SPU引流商品组" and eligible and has_reference
            else "不适用：非引流组或未进入重新定价"
        ),
        "R11净利率及进价限制": "不适用：已全局取消，不参与定价",
        "R12角色补贴率上限": "不适用：已全局取消，不参与定价",
        "R13分币取整售价封顶": (
            "通过"
            if result.get("建议活动价") is None
            or record["_sale"] is None
            or 0 <= result["建议活动价"] <= record["_sale"] + 1e-9
            else "失败：活动价越界"
        ),
        "R14全过程说明": (
            "通过" if result.get("活动价测算详细逻辑") else "失败：缺少说明"
        ),
        "最终规则状态": result["最终规则状态"],
    }


def weighted_result_rate(frame, role=None):
    part = frame if role is None else frame[frame["SKU口径"] == role]
    part = part[
        part["我方售价"].notna()
        & part["建议活动价"].notna()
        & (part["我方销量"].fillna(0) > 0)
    ]
    denominator = (part["我方售价"] * part["我方销量"]).sum()
    if denominator <= 0:
        return None
    numerator = (
        (part["我方售价"] - part["建议活动价"]) * part["我方销量"]
    ).sum()
    return numerator / denominator


def build_group_output(result_df, sheets):
    grouped = {
        legacy.norm_id(group): frame
        for group, frame in result_df.groupby("所属商品组编码", dropna=False)
        if legacy.norm_id(group)
    }
    rows = []
    for _, source in sheets["own_group"].iterrows():
        group = legacy.norm_id(source.get("商品组编码"))
        frame = grouped.get(group)
        if frame is None or frame.empty:
            rows.append(
                {
                    "商品组编码": group,
                    "活动价规则版本": PROMPT_VERSION,
                    "活动价参考类型": "无商品池SKU",
                    "活动价测算说明": "当前商品组在我方商品池中没有SKU记录。",
                    "活动价规则状态": "不适用",
                }
            )
            continue
        first = frame.iloc[0]
        rows.append(
            {
                "商品组编码": group,
                "活动价规则版本": PROMPT_VERSION,
                "活动价参考类型": first.get("参考类型"),
                "活动价参考门店": first.get("参考门店"),
                "活动价参考商品组编码": first.get("参考商品组编码"),
                "活动价参考商品组名称": first.get("参考商品组名称"),
                "活动价参考补贴率": first.get("参考商品组加权补贴率"),
                "活动价参考锚定补贴率": first.get("参考锚定补贴率"),
                "活动价是否市场第一": (
                    "是" if "市场第一" in str(first.get("参考类型") or "") else "否"
                ),
                "活动价差值档位": first.get("竞争差值档位"),
                "活动价加点": first.get("加点"),
                "活动价锚定目标补贴率": weighted_result_rate(frame, "锚定品"),
                "活动价非锚定目标补贴率": weighted_result_rate(frame, "非锚定品"),
                "活动价目标加权补贴率": weighted_result_rate(frame),
                "活动价净利率兜底": first.get("净利率底线"),
                "活动价测算说明": first.get("活动价测算详细逻辑"),
                "活动价规则状态": (
                    "通过"
                    if (frame["最终规则状态"] == "通过").any()
                    else "不适用"
                ),
            }
        )
    return pd.DataFrame(rows)


def build_full_matches(records, data, competitor_lookup):
    rows = []
    used = set()
    for record in records:
        result = {**base_output(record), **record["_result"]}
        competitor = (
            competitor_lookup.get(
                (
                    record["_reference"]["store"],
                    record["_linked_comp_sku"],
                )
            )
            if record["_reference"] and record["_linked_comp_sku"]
            else None
        )
        rows.append(legacy.full_match_record(result, competitor, "已匹配" if competitor else "我方SKU无严格竞对SKU"))
        if competitor:
            used.add((competitor["_store"], competitor["_sku"]))
    for competitor in data["comp_rows"]:
        key = (competitor["_store"], competitor["_sku"])
        if key not in used:
            rows.append(
                legacy.full_match_record(
                    None, competitor, "竞对完整商品池独立SKU"
                )
            )
    return pd.DataFrame(rows)


def build_category_output(result_df):
    effective = result_df[
        (result_df["是否目标品牌商品"] == "是")
        & (result_df["是否上线"] == "是")
        & result_df["我方售价"].notna()
        & result_df["建议活动价"].notna()
        & (result_df["我方销量"].fillna(0) > 0)
    ].copy()
    effective["_den"] = effective["我方售价"] * effective["我方销量"]
    effective["_num"] = (
        effective["我方售价"] - effective["建议活动价"]
    ) * effective["我方销量"]
    rows = []

    def append_row(kind, value, frame):
        denominator = frame["_den"].sum()
        rows.append(
            {
                "匹配类型": kind,
                "匹配值": value,
                "我方新加权补贴率": (
                    frame["_num"].sum() / denominator
                    if denominator > 0
                    else None
                ),
                "加权补贴额": frame["_num"].sum(),
                "加权销售额": denominator,
                "有效SKU数": len(frame),
            }
        )

    for level1, frame in effective.groupby("一级分类", dropna=False):
        append_row("一级类目", legacy.clean(level1), frame)
    append_row("汇总", "快消", effective[effective["大类"] == "快消品"])
    append_row("汇总", "耐用", effective[effective["大类"] == "耐用品"])
    append_row("汇总", "汇总", effective)
    return pd.DataFrame(rows)


def build_activity_summary(result_df):
    source = result_df.copy()
    source["_summary_role"] = source.apply(
        lambda row: (
            "下线商品组"
            if row.get("是否上线") == "否"
            else legacy.clean(row.get("商品组角色")) or "未分层商品组"
        ),
        axis=1,
    )
    rows = []
    for role in (
        "SPU引流商品组",
        "SPU常规商品组",
        "SPU长尾商品组",
        "下线商品组",
        "未分层商品组",
    ):
        frame = source[source["_summary_role"] == role]
        if frame.empty:
            continue
        rows.append(
            {
                "商品组角色": role,
                "SKU数": len(frame),
                "建议降活动价SKU数": int((frame["建议动作"] == "建议降活动价").sum()),
                "建议回收补贴SKU数": int((frame["建议动作"] == "建议回收补贴").sum()),
                "建议保持SKU数": int((frame["建议动作"] == "建议保持").sum()),
                "保留原活动价SKU数": int((frame["建议动作"] == "保留原活动价").sum()),
                "缺进价保留原价SKU数": int(
                    frame["参考类型"].astype(str).str.contains("缺少进价").sum()
                ),
            }
        )
    return pd.DataFrame(rows)


def build_rule_check(audit_df, result_df):
    rows = []
    rule_columns = [
        column for column in audit_df.columns if re.match(r"R\d+", column)
    ]
    for column in rule_columns:
        values = audit_df[column].fillna("").astype(str)
        failed = int(values.str.startswith("失败").sum())
        rows.append(
            {
                "规则编号": re.match(r"R\d+", column).group(0),
                "规则名称": re.sub(r"^R\d+", "", column),
                "覆盖SKU数": len(values),
                "通过SKU数": int(values.str.startswith("通过").sum()),
                "不适用SKU数": int(values.str.startswith("不适用").sum()),
                "失败SKU数": failed,
                "规则结论": "通过" if failed == 0 else "失败",
            }
        )
    tests = [
        (
            "T01",
            "高容量引流主矩阵高净利率加点10%",
            legacy.PARAMS[
                ("高容量", "竞对领先>1000", "SPU引流商品组")
            ]["bumps"][0]
            == 0.10,
        ),
        (
            "T02",
            "高容量非锚定引流高净利率专用加点3%",
            HIGH_NON_ANCHOR_BUMPS[
                ("竞对领先>1000", "SPU引流商品组")
            ][0]
            == 0.03,
        ),
        (
            "T03",
            "单规格与多规格均执行加点",
            (
                result_df.loc[
                    (result_df["最终规则状态"] == "通过")
                    & (result_df["实际采用参考补贴率"].notna()),
                    "加点",
                ].notna().all()
            ),
        ),
        (
            "T04",
            "净利率、角色补贴率及缺进价限制已全部取消",
            (
                result_df.loc[
                    result_df["最终规则状态"] == "通过",
                    "净利率补贴率上限",
                ].isna().all()
                and result_df.loc[
                    result_df["最终规则状态"] == "通过",
                    "角色补贴率上限",
                ].isna().all()
                and not result_df["参考类型"].astype(str).str.contains(
                    "缺少进价"
                ).any()
            ),
        ),
        (
            "T05",
            "全部SKU均有最终规则状态",
            result_df["最终规则状态"].notna().all(),
        ),
        (
            "T06",
            "所有有效售价SKU均有建议活动价",
            result_df.loc[
                result_df["我方售价"].fillna(0) > 0, "建议活动价"
            ].notna().all(),
        ),
        (
            "T07",
            "建议活动价不超过售价",
            (
                result_df.loc[
                    result_df["我方售价"].notna()
                    & result_df["我方售价"].gt(0),
                    "建议活动价",
                ].fillna(0)
                <= result_df.loc[
                    result_df["我方售价"].notna()
                    & result_df["我方售价"].gt(0),
                    "我方售价",
                ]
                + 1e-9
            ).all(),
        ),
        (
            "T08",
            "建议活动价不为负",
            (result_df["建议活动价"].fillna(0) >= 0).all(),
        ),
        (
            "T09",
            "全部计算SKU均有活动价详细说明",
            result_df["活动价测算详细逻辑"].fillna("").ne("").all(),
        ),
    ]
    for code, name, passed in tests:
        rows.append(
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
    return pd.DataFrame(rows)


def calculate(sheets, data):
    records, reference_cache, competitor_lookup = build_initial_records(
        sheets, data
    )
    apply_fallback_chain(records, data)
    apply_bumps_and_inflow_floor(records, data)
    finalize_prices(records)
    calibrate_rounded_inflow_groups(records)

    result_df = pd.DataFrame(
        [{**base_output(record), **record["_result"]} for record in records]
    )
    audit_df = pd.DataFrame([build_audit(record) for record in records])
    group_df = build_group_output(result_df, sheets)
    full_match_df = build_full_matches(records, data, competitor_lookup)
    category_df = build_category_output(result_df)
    activity_summary_df = build_activity_summary(result_df)
    rule_check_df = build_rule_check(audit_df, result_df)

    total_row = category_df[category_df["匹配值"] == "汇总"]
    summary = {
        "source": str(legacy.SOURCE),
        "prompt_version": PROMPT_VERSION,
        "total_own_sku": len(result_df),
        "target_brand_sku": int(
            (result_df["是否目标品牌商品"] == "是").sum()
        ),
        "excluded_brand_sku": int(
            (result_df["是否目标品牌商品"] == "否").sum()
        ),
        "online_target_sku": int(
            (
                (result_df["是否目标品牌商品"] == "是")
                & (result_df["是否上线"] == "是")
            ).sum()
        ),
        "priced_sku": int(
            (result_df["最终规则状态"] == "通过").sum()
        ),
        "preserved_sku": int(
            (result_df["建议动作"] == "保留原活动价").sum()
        ),
        "failed_sku": int(
            (result_df["最终规则状态"] == "失败").sum()
        ),
        "rule_pass_sku": int(
            (audit_df["最终规则状态"] == "通过").sum()
        ),
        "rule_not_applicable_sku": int(
            (audit_df["最终规则状态"] == "不适用").sum()
        ),
        "rule_failed_sku": int(
            (audit_df["最终规则状态"] == "失败").sum()
        ),
        "new_weighted_subsidy_total": (
            float(total_row["我方新加权补贴率"].iloc[0])
            if not total_row.empty
            else None
        ),
        "all_applicable_rules_passed": bool(
            (rule_check_df["规则结论"] == "通过").all()
        ),
        "rule_check_rows": len(rule_check_df),
        "fallback_layer_counts": result_df["参考补贴率层级"]
        .fillna("无有效参考")
        .value_counts()
        .to_dict(),
        "inflow_floor_trigger_sku": int(
            (result_df["引流组补贴率校准点位"].fillna(0) > 0).sum()
        ),
        "missing_cost_preserved_sku": int(
            result_df["参考类型"].astype(str).str.contains("缺少进价").sum()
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


def main():
    legacy.PROMPT_VERSION = PROMPT_VERSION
    sheets = legacy.load_inputs()
    data = prepare_extended_data(sheets)
    outputs = calculate(sheets, data)
    legacy.write_outputs(*outputs)
    print(json.dumps(outputs[-1], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
