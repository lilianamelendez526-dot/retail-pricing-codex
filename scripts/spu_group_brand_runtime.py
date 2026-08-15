from __future__ import annotations

import json
import math
from collections import Counter, defaultdict
from functools import lru_cache
from pathlib import Path
from typing import Iterable

import pandas as pd

import build_all_spu_group_labels_full_rules as full
import build_spu_group_role_outputs as roles
import build_spu_inflow_match_detail as base
import run_spu_group_stage1_regression as stage1
from retail_calc_web.runtime_assets import resolve_runtime_paths


FIXED_DURABLE_ROLE_PATH = (
    resolve_runtime_paths(
        project_root=Path(__file__).resolve().parents[1]
    ).internal_inputs_dir
    / "耐用固定商品组角色.json"
)
ROLE_INFLOW = "SPU引流商品组"
ROLE_REGULAR = "SPU常规商品组"
ROLE_TAIL = "SPU长尾商品组"


@lru_cache(maxsize=1)
def load_fixed_durable_roles() -> dict[tuple[str, str], dict[str, object]]:
    if not FIXED_DURABLE_ROLE_PATH.exists():
        raise FileNotFoundError(
            f"缺少耐用固定商品组角色文件：{FIXED_DURABLE_ROLE_PATH}"
        )
    payload = json.loads(FIXED_DURABLE_ROLE_PATH.read_text(encoding="utf-8"))
    rows = payload.get("fixed_roles") or []
    return {
        (
            clean(row.get("SPU名称")),
            full.current_product_code(row.get("商品组编码")),
        ): row
        for row in rows
        if clean(row.get("SPU名称"))
        and full.current_product_code(row.get("商品组编码"))
    }


def clean(value: object) -> str:
    return full.clean(value)


def number(value: object) -> float:
    try:
        return float(str(value).replace(",", "") or 0)
    except (TypeError, ValueError):
        return 0.0


def first_value(
    row: pd.Series | dict[str, object],
    columns: Iterable[str],
) -> object:
    for column in columns:
        value = row.get(column)
        if clean(value):
            return value
    return ""


def ensure_alias(
    frame: pd.DataFrame,
    target: str,
    sources: Iterable[str],
) -> None:
    if target not in frame.columns:
        frame[target] = ""
    target_blank = frame[target].map(clean) == ""
    for source in sources:
        if source not in frame.columns:
            continue
        source_valid = frame[source].map(clean) != ""
        fill_mask = target_blank & source_valid
        if fill_mask.any():
            frame.loc[fill_mask, target] = frame.loc[fill_mask, source]
            target_blank = frame[target].map(clean) == ""
        if not target_blank.any():
            break


def is_explicit_single_spec(
    row: pd.Series | dict[str, object],
) -> bool:
    signals = " ".join(
        clean(row.get(column))
        for column in (
            "是否多规格",
            "多规格商品类型",
            "是否多规格商品",
            "SKU口径",
        )
    )
    return "单规格" in signals and "多规格" not in signals.replace("单规格", "")


def row_group_code(row: pd.Series | dict[str, object]) -> str:
    explicit_group = full.current_product_code(
        first_value(row, ("所属商品组编码", "商品组编码"))
    )
    product_code = full.current_product_code(row.get("商品编码"))
    spuid = full.norm_id(row.get("spuid"))
    if is_explicit_single_spec(row):
        # 单规格商品的商品组就是商品自身；spuid 仅是商品族标识。
        return product_code or explicit_group
    # 多规格商品必须以 spuid 聚合，避免残留的“所属商品组编码”覆盖正式分组。
    return spuid or explicit_group or product_code


def build_own_group_products(
    own_product_frame: pd.DataFrame,
) -> tuple[dict[str, str], dict[str, list[dict[str, object]]]]:
    product_to_group: dict[str, str] = {}
    group_products: dict[str, list[dict[str, object]]] = defaultdict(list)
    for _, row in own_product_frame.iterrows():
        group_code = row_group_code(row)
        product_code = full.current_product_code(row.get("商品编码"))
        if not group_code:
            continue
        if product_code and product_code not in product_to_group:
            product_to_group[product_code] = group_code
        group_products[group_code].append(row.to_dict())
    return product_to_group, group_products


def is_online_product(row: dict[str, object]) -> bool:
    status = clean(
        first_value(
            row,
            (
                "商品上下线标签",
                "本店上下线状态",
                "商品上下线",
                "是否本店上线",
            ),
        )
    )
    return (
        status == "上线"
        or status.startswith("部分上线")
        or status.lower() in {"是", "1", "true"}
    )


def is_anchor_product(row: dict[str, object]) -> bool:
    return (
        clean(row.get("是否多规格锚定品")) == "是"
        or clean(row.get("多规格锚定品标签")) == "锚定品"
    )


def choose_anchor(
    product_rows: list[dict[str, object]],
) -> dict[str, object]:
    anchors = [row for row in product_rows if is_anchor_product(row)]
    candidates = anchors or [row for row in product_rows if is_online_product(row)]
    candidates = candidates or product_rows
    return sorted(
        candidates,
        key=lambda row: (
            -number(row.get("我方销量")),
            number(row.get("我方售价")) if number(row.get("我方售价")) > 0 else 10**18,
            full.current_product_code(row.get("商品编码")),
        ),
    )[0]


def choose_group_spu(
    product_rows: list[dict[str, object]],
) -> tuple[str, str]:
    weights: dict[str, float] = defaultdict(float)
    counts: Counter[str] = Counter()
    for row in product_rows:
        spu = clean(row.get("final_spu"))
        if not spu:
            continue
        weights[spu] += number(row.get("我方销量")) or 1.0
        counts[spu] += 1
    if not weights:
        return "", ""
    winner = sorted(
        weights,
        key=lambda value: (weights[value], counts[value], value),
        reverse=True,
    )[0]
    conflicts = sorted(value for value in weights if value != winner)
    return winner, "；".join(conflicts)


CAPACITY_HIGH_LIMIT = 100
CAPACITY_MEDIUM_LIMIT = 600
LEGACY_NON_DURABLE_CAPACITY_MEDIUM_LIMIT = 400
FMCG_HIGH_FIRST_SALES_THRESHOLD = 100
FMCG_HIGH_TOP3_SALES_THRESHOLD = 150
FMCG_MEDIUM_FIRST_SALES_THRESHOLD = 20
FMCG_MEDIUM_TOP3_SALES_THRESHOLD = 50


def capacity_tier_from_rank(
    capacity_rank: int,
    high_limit: int = CAPACITY_HIGH_LIMIT,
    medium_limit: int = CAPACITY_MEDIUM_LIMIT,
) -> str:
    if capacity_rank <= high_limit:
        return "高容量SPU"
    if capacity_rank <= medium_limit:
        return "中容量SPU"
    return "低容量SPU"


def assign_capacity_tiers(
    metrics_by_spu: dict[str, dict[str, object]],
    high_limit: int = CAPACITY_HIGH_LIMIT,
    medium_limit: int = CAPACITY_MEDIUM_LIMIT,
    *,
    require_full_sample_sales: bool = False,
) -> dict[str, dict[str, object]]:
    """Rank active own-store SPUs by total market sales only."""
    metric_rows: list[dict[str, object]] = []
    for spu, values in metrics_by_spu.items():
        has_full_sample_sales = any(
            column in values
            for column in (
                "SPU市场全样本销量之和",
                "市场全样本销量之和",
            )
        )
        if require_full_sample_sales and not has_full_sample_sales:
            raise ValueError(
                f"耐用SPU容量缺少市场全样本销量：{clean(spu) or '<空SPU>'}"
            )
        sales_metric = (
            values.get("SPU市场全样本销量之和")
            if "SPU市场全样本销量之和" in values
            else values.get("市场全样本销量之和")
            if "市场全样本销量之和" in values
            else values.get("SPU市场前三销量之和")
        )
        trade_metric = (
            values.get("SPU市场全样本交易额之和")
            if clean(values.get("SPU市场全样本交易额之和"))
            else values.get("市场全样本交易额之和")
            if clean(values.get("市场全样本交易额之和"))
            else values.get("SPU市场前三交易额之和")
        )
        metric_rows.append(
            {
                "SPU": clean(spu),
                "SPU容量销量指标": max(number(sales_metric), 0),
                "SPU容量交易额指标": max(number(trade_metric), 0),
                "SPU容量指标来源": (
                    "市场全样本总销量（我方+全部竞对）"
                    if has_full_sample_sales
                    else "市场Top3销量兼容口径"
                ),
            }
        )

    sales_order = sorted(
        metric_rows,
        key=lambda row: (
            -number(row["SPU容量销量指标"]),
            clean(row["SPU"]),
        ),
    )
    trade_order = sorted(
        metric_rows,
        key=lambda row: (
            -number(row["SPU容量交易额指标"]),
            clean(row["SPU"]),
        ),
    )
    sales_rank = {
        clean(row["SPU"]): position
        for position, row in enumerate(sales_order, start=1)
    }
    trade_rank = {
        clean(row["SPU"]): position
        for position, row in enumerate(trade_order, start=1)
    }

    capacity_order = sales_order

    result: dict[str, dict[str, object]] = {}
    for capacity_rank, row in enumerate(capacity_order, start=1):
        spu = clean(row["SPU"])
        result[spu] = {
            "SPU容量标签": capacity_tier_from_rank(
                capacity_rank,
                high_limit=high_limit,
                medium_limit=medium_limit,
            ),
            "SPU销量排名": sales_rank[spu],
            "SPU交易额排名": trade_rank[spu],
            "SPU容量排名": capacity_rank,
            "SPU容量排名依据": (
                f"指标来源={row['SPU容量指标来源']}；"
                f"市场全样本总销量={number(row['SPU容量销量指标']):g}；"
                f"容量排名=销量排名={sales_rank[spu]}；"
                "交易额不参与容量计算或并列决胜；同销量按SPU名称升序稳定排序"
            ),
        }
    return result


def assign_capacity_tiers_for_fmcg(
    metrics_by_spu: dict[str, dict[str, object]],
) -> dict[str, dict[str, object]]:
    """Assign FMCG tiers using the legacy first-sales/top-three-sales union."""
    if not metrics_by_spu:
        return {}

    # Keep rank audit fields for reporting, but FMCG tiering itself is sales-only.
    ranked = assign_capacity_tiers(metrics_by_spu)
    normalized_metrics = {
        clean(spu): values for spu, values in metrics_by_spu.items()
    }
    for spu, assignment in ranked.items():
        values = normalized_metrics[spu]
        market_first_sales = max(
            number(
                values.get("SPU市场第一销量")
                or values.get("市场第一销量")
            ),
            0,
        )
        market_top3_sales = max(
            number(
                values.get("SPU市场前三销量之和")
                or values.get("市场前三销量之和")
            ),
            0,
        )
        if (
            market_first_sales >= FMCG_HIGH_FIRST_SALES_THRESHOLD
            or market_top3_sales >= FMCG_HIGH_TOP3_SALES_THRESHOLD
        ):
            tier = "高容量SPU"
            tier_reason = (
                "快消销量阈值命中高容量："
                f"市场第一销量={market_first_sales:g}（门槛100）或"
                f"Top3销量和={market_top3_sales:g}（门槛150）"
            )
        elif (
            market_first_sales >= FMCG_MEDIUM_FIRST_SALES_THRESHOLD
            or market_top3_sales >= FMCG_MEDIUM_TOP3_SALES_THRESHOLD
        ):
            tier = "中容量SPU"
            tier_reason = (
                "快消未命中高容量，销量阈值命中中容量："
                f"市场第一销量={market_first_sales:g}（门槛20）或"
                f"Top3销量和={market_top3_sales:g}（门槛50）"
            )
        else:
            tier = "低容量SPU"
            tier_reason = (
                "快消未命中高、中容量："
                f"市场第一销量={market_first_sales:g}，"
                f"Top3销量和={market_top3_sales:g}"
            )
        assignment["SPU容量标签"] = tier
        assignment["SPU容量排名依据"] = (
            f"{tier_reason}；销量/交易额排名仅供审计，"
            "不参与快消容量分层"
        )
    return ranked


def assign_capacity_tiers_for_durable(
    metrics_by_spu: dict[str, dict[str, object]],
    durable_spus: Iterable[str],
    fmcg_spus: Iterable[str] | None = None,
) -> dict[str, dict[str, object]]:
    """Assign independent capacity tiers for durable and FMCG SPUs."""
    result = assign_capacity_tiers(
        metrics_by_spu,
        medium_limit=LEGACY_NON_DURABLE_CAPACITY_MEDIUM_LIMIT,
    )
    durable_keys = {clean(spu) for spu in durable_spus if clean(spu)}
    durable_metrics = {
        spu: values
        for spu, values in metrics_by_spu.items()
        if clean(spu) in durable_keys
    }
    result.update(
        assign_capacity_tiers(
            durable_metrics,
            require_full_sample_sales=True,
        )
    )
    if fmcg_spus is not None:
        fmcg_keys = {clean(spu) for spu in fmcg_spus if clean(spu)}
        fmcg_metrics = {
            spu: values
            for spu, values in metrics_by_spu.items()
            if clean(spu) in fmcg_keys
        }
        result.update(assign_capacity_tiers_for_fmcg(fmcg_metrics))
    return result


def competition_state(own_sales: float, competitor_sales: float) -> str:
    """Legacy five-state classifier retained for non-durable compatibility."""
    difference = competitor_sales - own_sales
    if abs(difference) < 20:
        return "双方焦灼"
    if difference > 0:
        ratio = competitor_sales / max(own_sales, 1)
        return "竞对强领先" if ratio >= 2 else "竞对弱领先"
    ratio = own_sales / max(competitor_sales, 1)
    return "我方强领先" if ratio >= 2 else "我方弱领先"


DURABLE_STRONG_LEAD_RATIO = 0.10


def _ceil_ratio_count(count: int, ratio: float) -> int:
    """Round a positive ratio quota upward."""
    if count <= 0 or ratio <= 0:
        return 0
    return math.ceil(count * ratio)


def assign_relative_competition_states_for_durable(
    metrics_by_spu: dict[str, dict[str, object]],
    durable_spus: Iterable[str],
    strong_ratio: float = DURABLE_STRONG_LEAD_RATIO,
) -> dict[str, dict[str, object]]:
    """Assign four durable-SPU states within each store's two lead pools.

    The market Top1 competitor is always competitor-only. A non-negative
    competitor-minus-own sales gap belongs to the competitor-leading pool;
    otherwise it belongs to the own-leading pool. Each pool is ranked by the
    absolute sales lead and its first 10% of SPUs are marked strong.
    """
    durable_keys = {clean(spu) for spu in durable_spus if clean(spu)}
    rows: list[dict[str, object]] = []
    for raw_spu, values in metrics_by_spu.items():
        spu = clean(raw_spu)
        if not spu or spu not in durable_keys:
            continue
        own_sales = number(
            first_value(values, ("我方SPU销量", "我方销量"))
        )
        competitor_sales = number(
            first_value(
                values,
                ("除我方外市场第一销量", "SPUTop1竞对销量"),
            )
        )
        sales_gap = competitor_sales - own_sales
        market_trade = number(
            first_value(
                values,
                (
                    "SPU市场全样本交易额之和",
                    "市场全样本交易额之和",
                    "SPU市场前三交易额之和",
                    "市场前三交易额之和",
                    "SPU市场第一交易额",
                    "市场第一交易额",
                ),
            )
        )
        rows.append(
            {
                "SPU": spu,
                "领先方向": "竞对领先" if sales_gap >= 0 else "我方领先",
                "领先销量": abs(sales_gap),
                "销量差": sales_gap,
                "市场交易额": market_trade,
            }
        )

    assignments: dict[str, dict[str, object]] = {}
    for direction, strong_label, weak_label in (
        ("竞对领先", "竞对强领先", "竞对弱领先"),
        ("我方领先", "我方强领先", "我方弱领先"),
    ):
        pool = sorted(
            (row for row in rows if row["领先方向"] == direction),
            key=lambda row: (
                -number(row["领先销量"]),
                -number(row["市场交易额"]),
                clean(row["SPU"]),
            ),
        )
        strong_count = _ceil_ratio_count(len(pool), strong_ratio)
        for rank, row in enumerate(pool, start=1):
            is_strong = rank <= strong_count
            label = strong_label if is_strong else weak_label
            assignments[clean(row["SPU"])] = {
                "SPU竞争态势标签": label,
                "领先方向": direction,
                "领先销量": number(row["领先销量"]),
                "方向内领先销量排名": rank,
                "方向内SPU数": len(pool),
                "方向内强领先名额": strong_count,
                "方向内强领先SPU数量占比": (
                    strong_count / len(pool) if pool else 0.0
                ),
                "SPU竞争态势判断依据": (
                    f"除我方外Top1竞对销量-我方销量={number(row['销量差']):.2f}；"
                    f"归入{direction}池；按领先销量降序排名{rank}/{len(pool)}；"
                    f"向上取整({len(pool)}*{strong_ratio:.0%})="
                    f"{strong_count}个强领先名额；判定={label}"
                ),
            }
    return assignments


def net_margin_label(value: float | None) -> str:
    if value is None:
        return "净利率标签缺少数据"
    if value > 0.08:
        return "高净利率"
    if value >= 0.03:
        return "中净利率"
    if value >= 0:
        return "低净利率"
    if value >= -0.05:
        return "负净利率"
    return "极低净利率"


STRICT_BASE_MATCH_METHODS = {
    "我方自身",
    "UPC严格匹配",
    "映射关系严格匹配",
    "乐购达映射关系匹配",
}


def match_succeeded(result: tuple[str, str, str, str]) -> bool:
    method = clean(result[2]) if len(result) >= 3 else ""
    return method in STRICT_BASE_MATCH_METHODS


def prefer_market_match_result(
    base_result: tuple[str, str, str, str],
    engine_result: tuple[str, str, str, str],
) -> tuple[str, str, str, str]:
    """Accept only own, UPC, or unique-code strict relations."""
    base_method = clean(base_result[2]) if len(base_result) >= 3 else ""
    if base_method in STRICT_BASE_MATCH_METHODS:
        return base_result
    engine_method = clean(engine_result[2]) if len(engine_result) >= 3 else ""
    if engine_method in STRICT_BASE_MATCH_METHODS:
        return engine_result
    return (
        "",
        "",
        "未匹配",
        "仅允许UPC严格匹配或唯一编码严格映射；近似、同名同规格和文本语义关系均不参与匹配。",
    )


def profile_net_margin(profile: object) -> float | None:
    raw = getattr(profile, "raw", {}) or {}
    for field in ("SPU净利率", "净利率", "我方净利率"):
        value = raw.get(field)
        if clean(value):
            parsed = number(value)
            if parsed:
                return parsed / 100 if parsed > 1 else parsed
            if str(value).strip() in {"0", "0.0", "0%"}:
                return 0.0
    return None


def profile_big_category(profile: object) -> str:
    raw = getattr(profile, "raw", {}) or {}
    value = clean(first_value(raw, ("大类",)))
    return {"快消品": "快消", "耐用品": "耐用"}.get(value, value)


def build_spu_sales_meta(
    profiles_by_store: dict[str, dict[str, object]],
) -> dict[str, dict[str, object]]:
    sales_by_spu_store: dict[str, dict[str, float]] = defaultdict(
        lambda: defaultdict(float)
    )
    trade_by_spu_store: dict[str, dict[str, float]] = defaultdict(
        lambda: defaultdict(float)
    )
    margin_values: dict[str, list[tuple[float, float]]] = defaultdict(list)
    active_own_spus = {
        clean(profile.spu)
        for profile in profiles_by_store.get("我方", {}).values()
        if profile.online and clean(profile.spu)
    }
    active_own_durable_spus = {
        clean(profile.spu)
        for profile in profiles_by_store.get("我方", {}).values()
        if profile.online
        and clean(profile.spu)
        and profile_big_category(profile) == "耐用"
    }
    active_own_fmcg_spus = {
        clean(profile.spu)
        for profile in profiles_by_store.get("我方", {}).values()
        if profile.online
        and clean(profile.spu)
        and profile_big_category(profile) == "快消"
    }
    for store, profiles in profiles_by_store.items():
        for profile in profiles.values():
            spu = clean(profile.spu)
            if not spu or spu not in active_own_spus:
                continue
            sales_by_spu_store[spu][store] += (
                max(number(profile.sales), 0) if profile.online else 0
            )
            trade_by_spu_store[spu][store] += (
                max(number(profile.trade), 0) if profile.online else 0
            )
            if store == "我方":
                margin = profile_net_margin(profile)
                if margin is not None:
                    margin_values[spu].append(
                        (margin, max(number(profile.sales), 1))
                    )

    metadata: dict[str, dict[str, object]] = {}
    for spu in sorted(active_own_spus):
        store_sales = sales_by_spu_store[spu]
        own_sales = store_sales.get("我方", 0.0)
        competitor_items = [
            (store, value)
            for store, value in store_sales.items()
            if store != "我方"
        ]
        first_competitor, competitor_sales = (
            sorted(
                competitor_items,
                key=lambda item: (
                    -item[1],
                    -trade_by_spu_store[spu].get(item[0], 0.0),
                    item[0],
                ),
            )[0]
            if competitor_items
            else ("", 0.0)
        )
        market_first_store, market_first_sales = max(
            store_sales.items(), key=lambda item: (item[1], item[0])
        )
        market_top3_sales = sum(
            sorted(store_sales.values(), reverse=True)[:3]
        )
        store_trade = trade_by_spu_store[spu]
        market_first_trade = max(store_trade.values(), default=0.0)
        market_top3_trade = sum(
            sorted(store_trade.values(), reverse=True)[:3]
        )
        margins = margin_values.get(spu, [])
        weighted_margin = (
            sum(value * weight for value, weight in margins)
            / sum(weight for _, weight in margins)
            if margins
            else None
        )
        metadata[spu] = {
            "SPU竞争态势标签": competition_state(own_sales, competitor_sales),
            "大类": (
                "耐用"
                if spu in active_own_durable_spus
                else "快消"
                if spu in active_own_fmcg_spus
                else ""
            ),
            "SPU净利率标签": net_margin_label(weighted_margin),
            "我方SPU销量": own_sales,
            "除我方外市场第一销量": competitor_sales,
            "除我方外市场第一品牌": first_competitor,
            "SPUTop1竞对品牌": first_competitor,
            "SPUTop1竞对销量": competitor_sales,
            "SPUTop1竞对交易额": trade_by_spu_store[spu].get(
                first_competitor,
                0.0,
            ),
            "SPU市场第一销量": market_first_sales,
            "SPU市场前三销量之和": market_top3_sales,
            "SPU市场全样本销量之和": sum(store_sales.values()),
            "SPU市场第一交易额": market_first_trade,
            "SPU市场前三交易额之和": market_top3_trade,
            "SPU市场全样本交易额之和": sum(store_trade.values()),
            "SPU市场第一品牌": market_first_store,
            "SPU销量差值": competitor_sales - own_sales,
            "领先倍数": (
                max(own_sales, competitor_sales)
                / max(min(own_sales, competitor_sales), 1)
            ),
        }
    capacity_assignments = assign_capacity_tiers_for_durable(
        metadata,
        active_own_durable_spus,
        active_own_fmcg_spus,
    )
    for spu, assignment in capacity_assignments.items():
        metadata[spu].update(assignment)
    competition_assignments = assign_relative_competition_states_for_durable(
        metadata,
        active_own_durable_spus,
    )
    for spu, assignment in competition_assignments.items():
        metadata[spu].update(assignment)
    return metadata


def _quota_from_ratio(count: int, ratio: float) -> int:
    if count <= 0 or ratio <= 0:
        return 0
    return math.ceil(count * ratio)


def build_tiered_role_maps(
    profiles_by_store: dict[str, dict[str, object]],
) -> tuple[
    dict[tuple[str, str], dict[str, object]],
    dict[str, int],
    dict[str, int],
    dict[str, dict[str, object]],
]:
    metadata = build_spu_sales_meta(profiles_by_store)
    by_store_spu: dict[str, dict[str, list[object]]] = defaultdict(
        lambda: defaultdict(list)
    )
    for store, profiles in profiles_by_store.items():
        for profile in profiles.values():
            by_store_spu[store][profile.spu].append(profile)

    role_map: dict[tuple[str, str], dict[str, object]] = {}
    inflow_quota_by_spu: dict[str, int] = {}
    regular_quota_by_spu: dict[str, int] = {}
    all_spus = sorted(metadata)
    fixed_durable_roles = load_fixed_durable_roles()

    for spu in all_spus:
        meta = metadata[spu]
        tier = clean(meta["SPU容量标签"])
        first_store = clean(meta["除我方外市场第一品牌"])
        first_active = sorted(
            [
                profile
                for profile in by_store_spu.get(first_store, {}).get(spu, [])
                if profile.online
            ],
            key=lambda item: (item.sales, item.trade, item.code),
            reverse=True,
        )
        high_cap = roles.quota(len(first_active))
        inflow_ratio = (
            sum(profile.sales >= 20 for profile in first_active) / len(first_active)
            if first_active
            else 0.0
        )
        first_inflow_count = min(
            _quota_from_ratio(len(first_active), inflow_ratio),
            high_cap,
            sum(profile.sales >= 20 for profile in first_active),
        )
        first_remaining = first_active[first_inflow_count:]
        regular_ratio = (
            sum(profile.sales >= 5 for profile in first_remaining)
            / len(first_remaining)
            if first_remaining
            else 0.0
        )

        for store, by_spu in by_store_spu.items():
            items = by_spu.get(spu, [])
            active = sorted(
                [profile for profile in items if profile.online],
                key=lambda item: (item.sales, item.trade, item.code),
                reverse=True,
            )
            active_count = len(active)
            store_high_cap = roles.quota(active_count)

            is_own_durable = store == "我方" and any(
                profile_big_category(profile) == "耐用" for profile in items
            )
            if is_own_durable:
                fixed_by_code = {
                    profile.code: fixed_durable_roles.get((spu, profile.code), {})
                    for profile in active
                }

                def fixed_inflow_order(profile: object) -> tuple[object, ...]:
                    row = fixed_by_code.get(profile.code, {})
                    return (
                        int(number(row.get("固定角色内优先级")) or 10**9),
                        -number(row.get("竞对引流匹配销量之和")),
                        -number(row.get("匹配全部竞对销量之和")),
                        profile.code,
                    )

                def matched_sales_order(profile: object) -> tuple[object, ...]:
                    row = fixed_by_code.get(profile.code, {})
                    return (
                        -number(row.get("匹配全部竞对销量之和")),
                        -number(row.get("竞对引流匹配销量之和")),
                        int(number(row.get("SPU内全部竞对销量优先级")) or 10**9),
                        profile.code,
                    )

                if tier in {"高容量SPU", "中容量SPU"}:
                    inflow_quota = min(
                        _quota_from_ratio(active_count, 0.10), active_count
                    )
                    fixed_inflow = sorted(
                        [
                            profile
                            for profile in active
                            if clean(
                                fixed_by_code.get(profile.code, {}).get(
                                    "固定商品组角色"
                                )
                            )
                            == ROLE_INFLOW
                        ],
                        key=fixed_inflow_order,
                    )
                    inflow_candidates = fixed_inflow[:inflow_quota]
                    inflow_codes = {
                        profile.code for profile in inflow_candidates
                    }
                    for profile in sorted(active, key=matched_sales_order):
                        if len(inflow_candidates) >= inflow_quota:
                            break
                        if profile.code in inflow_codes:
                            continue
                        inflow_candidates.append(profile)
                        inflow_codes.add(profile.code)

                    remaining = [
                        profile
                        for profile in active
                        if profile.code not in inflow_codes
                    ]
                    regular_quota = min(
                        _quota_from_ratio(active_count, 0.20), len(remaining)
                    )
                    regular_candidates = sorted(
                        remaining, key=matched_sales_order
                    )[:regular_quota]
                    basis = (
                        f"耐用{tier}固定角色动态落店：引流=ceil({active_count}*10%)="
                        f"{inflow_quota}，先取上线固定引流并按固定优先级截断，"
                        "不足从全部剩余商品组按59店严格匹配竞对销量补位；"
                        f"常规=ceil({active_count}*20%)={regular_quota}，"
                        "剔除引流后按同一竞对销量降序选择"
                    )
                else:
                    inflow_quota = 0
                    inflow_candidates = []
                    regular_quota = min(
                        math.floor(active_count * 0.30), active_count
                    )
                    regular_candidates = sorted(
                        active, key=matched_sales_order
                    )[:regular_quota]
                    basis = (
                        f"耐用低容量SPU固定无引流；常规=floor({active_count}*30%)="
                        f"{regular_quota}，按59店严格匹配竞对销量降序选择"
                    )

                inflow_codes = {
                    profile.code for profile in inflow_candidates
                }
                regular_codes = {
                    profile.code for profile in regular_candidates
                }
                role_order = (
                    list(inflow_candidates)
                    + list(regular_candidates)
                    + sorted(
                        [
                            profile
                            for profile in active
                            if profile.code not in inflow_codes
                            and profile.code not in regular_codes
                        ],
                        key=matched_sales_order,
                    )
                )
                role_rank = {
                    profile.code: index
                    for index, profile in enumerate(role_order, start=1)
                }
                inflow_quota_by_spu[spu] = inflow_quota
                regular_quota_by_spu[spu] = regular_quota

                for profile in active:
                    fixed_row = fixed_by_code.get(profile.code, {})
                    if profile.code in inflow_codes:
                        role = ROLE_INFLOW
                    elif profile.code in regular_codes:
                        role = ROLE_REGULAR
                    else:
                        role = ROLE_TAIL
                    role_map[(store, profile.code)] = {
                        "本店商品组角色": role,
                        "本店角色排序": role_rank[profile.code],
                        "SPU内本店商品组数量": active_count,
                        "SPU内本店单层名额": max(
                            inflow_quota, regular_quota
                        ),
                        "SPU内本店引流名额": inflow_quota,
                        "SPU内本店常规名额": regular_quota,
                        "耐用固定商品组角色": fixed_row.get(
                            "固定商品组角色", "未命中固定角色"
                        ),
                        "耐用固定角色内优先级": fixed_row.get(
                            "固定角色内优先级", ""
                        ),
                        "耐用竞对引流匹配销量之和": fixed_row.get(
                            "竞对引流匹配销量之和", 0
                        ),
                        "耐用匹配全部竞对销量之和": fixed_row.get(
                            "匹配全部竞对销量之和", 0
                        ),
                        "本店角色判断说明": (
                            f"门店={store}；SPU={spu}；{basis}；"
                            f"上线商品组数={active_count}；引流名额={inflow_quota}；"
                            f"常规名额={regular_quota}；最终位次={role_rank[profile.code]}；"
                            f"固定角色={fixed_row.get('固定商品组角色', '未命中')}；"
                            f"最终判定={role}。"
                        ),
                        **meta,
                    }
                for profile in items:
                    if profile.online:
                        continue
                    role_map[(store, profile.code)] = {
                        "本店商品组角色": "下线商品组",
                        "本店角色排序": "",
                        "SPU内本店商品组数量": active_count,
                        "SPU内本店单层名额": max(
                            inflow_quota, regular_quota
                        ),
                        "SPU内本店引流名额": inflow_quota,
                        "SPU内本店常规名额": regular_quota,
                        "本店角色判断说明": (
                            f"门店={store}；SPU={spu}；耐用商品组未上线，"
                            "不参与本店引流、常规或长尾配额。"
                        ),
                        **meta,
                    }
                continue

            if tier == "高容量SPU":
                inflow_quota = store_high_cap
                regular_quota = store_high_cap
                inflow_candidates = active[:inflow_quota]
                remaining = active[inflow_quota:]
                regular_candidates = remaining[:regular_quota]
                basis = (
                    f"高容量SPU沿用原规则：ceil({active_count}*10%+1)="
                    f"{store_high_cap}"
                )
            else:
                if tier == "中容量SPU":
                    eligible_inflow = [
                        profile for profile in active if profile.sales >= 20
                    ]
                    inflow_quota = min(
                        _quota_from_ratio(active_count, inflow_ratio),
                        store_high_cap,
                        len(eligible_inflow),
                    )
                    inflow_candidates = eligible_inflow[:inflow_quota]
                else:
                    eligible_inflow = []
                    inflow_quota = 0
                    inflow_candidates = []
                inflow_codes = {profile.code for profile in inflow_candidates}
                remaining = [
                    profile for profile in active if profile.code not in inflow_codes
                ]
                eligible_regular = [
                    profile for profile in remaining if profile.sales >= 5
                ]
                regular_quota = min(
                    _quota_from_ratio(len(remaining), regular_ratio),
                    store_high_cap,
                    len(eligible_regular),
                )
                if store == "我方" and eligible_regular:
                    regular_quota = max(regular_quota, 1)
                regular_candidates = eligible_regular[:regular_quota]
                basis = (
                    f"{tier}：第一竞对={first_store or '无'}；"
                    f"第一竞对引流销量>=20占比={inflow_ratio:.2%}；"
                    f"剩余常规销量>=5占比={regular_ratio:.2%}；"
                    f"本店高容量规则上限={store_high_cap}"
                )

            inflow_codes = {profile.code for profile in inflow_candidates}
            regular_codes = {profile.code for profile in regular_candidates}
            if store == "我方":
                inflow_quota_by_spu[spu] = inflow_quota
                regular_quota_by_spu[spu] = regular_quota

            for index, profile in enumerate(active, start=1):
                if profile.code in inflow_codes:
                    role = "SPU引流商品组"
                elif profile.code in regular_codes:
                    role = "SPU常规商品组"
                else:
                    role = "SPU长尾商品组"
                role_map[(store, profile.code)] = {
                    "本店商品组角色": role,
                    "本店角色排序": index,
                    "SPU内本店商品组数量": active_count,
                    "SPU内本店单层名额": max(inflow_quota, regular_quota),
                    "SPU内本店引流名额": inflow_quota,
                    "SPU内本店常规名额": regular_quota,
                    "本店角色判断说明": (
                        f"门店={store}；SPU={spu}；{basis}；"
                        f"本店有效商品组数={active_count}；"
                        f"引流名额={inflow_quota}；常规名额={regular_quota}；"
                        f"按销量、交易额降序位次={index}；当前判定={role}。"
                    ),
                    **meta,
                }
            for profile in items:
                if profile.online:
                    continue
                role_map[(store, profile.code)] = {
                    "本店商品组角色": "下线商品组",
                    "本店角色排序": "",
                    "SPU内本店商品组数量": active_count,
                    "SPU内本店单层名额": max(inflow_quota, regular_quota),
                    "SPU内本店引流名额": inflow_quota,
                    "SPU内本店常规名额": regular_quota,
                    "本店角色判断说明": (
                        f"门店={store}；SPU={spu}；当前商品组未上线，"
                        "不参与引流、常规或长尾候选。"
                    ),
                    **meta,
                }
    return (
        role_map,
        inflow_quota_by_spu,
        regular_quota_by_spu,
        metadata,
    )


def rebuild_own_group_frame(
    original_group_frame: pd.DataFrame,
    group_products: dict[str, list[dict[str, object]]],
) -> pd.DataFrame:
    original_by_code: dict[str, pd.Series] = {}
    for _, row in original_group_frame.iterrows():
        code = full.current_product_code(row.get("商品组编码"))
        if code and code not in original_by_code:
            original_by_code[code] = row

    rows: list[dict[str, object]] = []
    for code, product_rows in group_products.items():
        source = original_by_code.get(code)
        row = (
            source.to_dict()
            if source is not None
            else {column: "" for column in original_group_frame.columns}
        )
        anchor = choose_anchor(product_rows)
        spu, conflicts = choose_group_spu(product_rows)
        online_count = sum(is_online_product(value) for value in product_rows)
        if online_count == len(product_rows):
            status = "上线"
        elif online_count > 0:
            status = "部分上线"
        else:
            status = "下线"

        product_codes: list[str] = []
        specs: list[str] = []
        for product in product_rows:
            product_code = full.current_product_code(product.get("商品编码"))
            spec = clean(product.get("规格"))
            if product_code and product_code not in product_codes:
                product_codes.append(product_code)
            if spec and spec not in specs:
                specs.append(spec)

        row.update(
            {
                "商品组编码": code,
                "商品编码清单": "；".join(product_codes),
                "锚定商品编码": full.current_product_code(anchor.get("商品编码")),
                "锚定商品名称": clean(anchor.get("商品名称")),
                "锚定商品售价": number(anchor.get("我方售价")),
                "锚定商品进价": number(anchor.get("我方进价")),
                "锚定商品活动价": number(
                    first_value(anchor, ("我方活动价", "原活动价", "最终活动价"))
                ),
                "组内规格清单": "；".join(specs),
                "我方销量": sum(number(value.get("我方销量")) for value in product_rows),
                "交易额": sum(
                    number(first_value(value, ("交易额", "我方交易额")))
                    for value in product_rows
                ),
                "商品上下线标签": status,
                "建议新spu": spu,
                "final_spu": spu,
                "乐心宜有效SKU数": len(product_rows),
                "商品组SPU冲突": conflicts,
            }
        )
        rows.append(row)
    return pd.DataFrame(rows).fillna("")


def prepare_runtime(
    engine: full.FullRuleEngine,
    target_spus: Iterable[str] | None = None,
) -> dict[str, object]:
    targets = set(target_spus or [])
    for store, frame in engine.product_frames.items():
        frame["final_spu"] = frame.apply(
            lambda row: engine.formal_spu(row, store), axis=1
        )
    for store, frame in engine.group_frames.items():
        frame["final_spu"] = frame.apply(
            lambda row: engine.formal_spu(row, store), axis=1
        )

    own_product = engine.product_frames["我方"]
    competitor_stores = [
        store for store in engine.product_frames if store != "我方"
    ]
    competitor_products = {
        store: engine.product_frames[store]
        for store in competitor_stores
    }
    for frame in competitor_products.values():
        ensure_alias(frame, "商品组编码", ("商品ID", "spuid"))
        ensure_alias(frame, "UPC", ("upc码", "upc"))
        ensure_alias(frame, "售价", ("原价",))
        ensure_alias(frame, "活动价_数值", ("活动价",))
        ensure_alias(frame, "销量", ("商品月售", "分摊销量"))
        ensure_alias(frame, "分摊销量", ("商品月售", "销量"))
    product_to_group, own_group_products = build_own_group_products(own_product)
    own_group = rebuild_own_group_frame(
        engine.group_frames["我方"].copy(), own_group_products
    )
    competitor_groups = {
        store: engine.group_frames[store]
        for store in competitor_stores
    }
    for frame in competitor_groups.values():
        ensure_alias(frame, "展示商品名称", ("商品组名称", "锚定商品名称"))
        ensure_alias(frame, "展示商品规格", ("商品组规格", "锚定规格"))
        ensure_alias(frame, "销量", ("商品组月售", "我方销量"))
        ensure_alias(frame, "交易额", ("商品组交易额",))
        ensure_alias(frame, "展示商品售价", ("锚定原价",))
        ensure_alias(frame, "展示商品活动价", ("锚定活动价",))
        ensure_alias(frame, "补贴率", ("商品组原活动补贴率",))
    competitor_group_products = {
        store: base.build_competitor_group_products(frame)
        for store, frame in competitor_products.items()
    }

    own_profiles = base.make_group_profiles(
        "我方",
        own_group,
        own_group_products,
        sales_col="我方销量",
        name_col="锚定商品名称",
        spec_col="组内规格清单",
        price_cols=["锚定商品售价", "锚定商品活动价", "我方售价", "我方活动价"],
        status_col="商品上下线标签",
    )
    competitor_profiles = {
        store: base.make_group_profiles(
            store,
            group_frame,
            competitor_group_products[store],
            sales_col="销量",
            name_col="展示商品名称",
            spec_col="展示商品规格",
            price_cols=["展示商品售价", "展示商品活动价", "售价", "活动价_数值"],
            status_col=None,
        )
        for store, group_frame in competitor_groups.items()
    }
    if targets:
        own_profiles = {
            code: profile
            for code, profile in own_profiles.items()
            if clean(profile.spu) in targets
        }
        competitor_profiles = {
            store: {
                code: profile
                for code, profile in profiles.items()
                if clean(profile.spu) in targets
            }
            for store, profiles in competitor_profiles.items()
        }
    profiles_by_store = {"我方": own_profiles, **competitor_profiles}
    runtime_stores = list(profiles_by_store)
    base.ALL_STORES = runtime_stores
    roles.ALL_STORES = runtime_stores

    own_candidates_by_spu = base.build_our_candidates(own_profiles)
    token_freq_by_spu = base.build_token_freq_by_spu(own_candidates_by_spu)
    name_reverse = base.build_name_reverse(own_candidates_by_spu)
    le_reverse, le_raw_reverse = base.build_reverse_relation_maps(
        own_group, own_product, product_to_group
    )
    (
        role_map,
        inflow_quota_by_spu,
        regular_quota_by_spu,
        spu_meta_by_spu,
    ) = build_tiered_role_maps(profiles_by_store)
    match_context = {
        "our_candidates_by_spu": own_candidates_by_spu,
        "our_profiles": own_profiles,
        "competitor_profiles": competitor_profiles,
        "competitor_group_products": competitor_group_products,
        "le_reverse": le_reverse,
        "le_raw_reverse": le_raw_reverse,
        "name_reverse": name_reverse,
        "token_freq_by_spu": token_freq_by_spu,
    }

    def broad_market_matcher(**kwargs):
        engine_result = engine.match(**kwargs)
        return prefer_market_match_result(("", "", "未匹配", ""), engine_result)

    return {
        "own_product": own_product,
        "own_group": own_group,
        "own_group_products": own_group_products,
        "profiles_by_store": profiles_by_store,
        "role_map": role_map,
        "quota_by_spu": inflow_quota_by_spu,
        "inflow_quota_by_spu": inflow_quota_by_spu,
        "regular_quota_by_spu": regular_quota_by_spu,
        "spu_meta_by_spu": spu_meta_by_spu,
        "match_context": match_context,
        "own_profiles": own_profiles,
        "market_matcher": broad_market_matcher,
    }


def build_results(
    engine: full.FullRuleEngine,
    runtime: dict[str, object],
    trade_module: object,
) -> dict[str, object]:
    profiles_by_store = runtime["profiles_by_store"]
    role_map = runtime["role_map"]
    inflow_quota_by_spu = runtime["inflow_quota_by_spu"]
    regular_quota_by_spu = runtime["regular_quota_by_spu"]
    spu_meta_by_spu = runtime["spu_meta_by_spu"]
    match_context = runtime["match_context"]
    own_profiles = runtime["own_profiles"]
    market_matcher = runtime["market_matcher"]

    roles.match_to_our_group = market_matcher
    trade_module.roles.match_to_our_group = market_matcher

    inflow_rows = roles.build_market_rows(
        "SPU引流商品组", profiles_by_store, role_map, match_context
    )
    inflow_rows, selected_inflow = roles.final_scan(
        rows=inflow_rows,
        our_quota_by_spu=inflow_quota_by_spu,
        final_flag_col="是否进入最终我方SPU引流商品组",
        final_explain_col="最终引流选择说明",
    )
    selected_inflow = defaultdict(set)
    for profile in own_profiles.values():
        role_meta = role_map.get(("我方", profile.code), {})
        if (
            profile.online
            and clean(role_meta.get("本店商品组角色")) == ROLE_INFLOW
        ):
            selected_inflow[clean(profile.spu)].add(profile.code)
    stage1.enrich_market_rows(
        engine,
        inflow_rows,
        own_profiles,
        "是否进入最终我方SPU引流商品组",
        "最终引流选择说明",
    )
    inflow_covered_sources: set[tuple[str, str, str]] = set()
    for row in inflow_rows:
        spu = clean(row.get("SPU标签"))
        matched_code = base.norm_id(row.get("我方匹配商品组编码"))
        source_code = base.norm_id(row.get("市场来源商品组编码"))
        if (
            source_code
            and matched_code
            and matched_code in selected_inflow.get(spu, set())
        ):
            inflow_covered_sources.add(
                (spu, clean(row.get("门店品牌")), source_code)
            )

    all_online_rows = trade_module.build_all_online_rows(
        profiles_by_store, role_map, match_context
    )
    covered_rows: list[dict[str, object]] = []
    remaining_rows: list[dict[str, object]] = []
    for row in all_online_rows:
        spu = clean(row.get("SPU标签"))
        inflow_codes = selected_inflow.get(spu, set())
        matched_code = base.norm_id(row.get("我方匹配商品组编码"))
        source_code = base.norm_id(row.get("市场来源商品组编码"))
        source_is_selected_own = (
            clean(row.get("门店品牌")) == "我方"
            and source_code in inflow_codes
        )
        source_locked_by_inflow = (
            spu,
            clean(row.get("门店品牌")),
            source_code,
        ) in inflow_covered_sources
        if (
            source_is_selected_own
            or source_locked_by_inflow
            or matched_code in inflow_codes
        ):
            row["引流覆盖状态"] = "已被引流覆盖并剔除"
            row["引流覆盖说明"] = (
                f"市场商品组来源已在引流阶段覆盖我方引流组，或本阶段仍匹配到"
                f"锁定引流组{matched_code or source_code}；整体不再参与常规候选。"
            )
            covered_rows.append(row)
        else:
            row["引流覆盖状态"] = "未被引流覆盖"
            row["引流覆盖说明"] = "进入四品牌剩余常规候选池。"
            remaining_rows.append(row)

    store_order = {
        store: index
        for index, store in enumerate(profiles_by_store)
    }
    remaining_rows.sort(
        key=lambda row: (
            clean(row.get("SPU标签")),
            -number(row.get("市场来源交易额")),
            -number(row.get("市场来源销量")),
            store_order.get(clean(row.get("门店品牌")), 99),
            base.norm_id(row.get("市场来源商品组编码")),
        )
    )
    rank_by_spu: dict[str, int] = defaultdict(int)
    for row in remaining_rows:
        spu = clean(row.get("SPU标签"))
        rank_by_spu[spu] += 1
        row["剩余池交易额排序"] = rank_by_spu[spu]
        row["SPU内市场排序"] = rank_by_spu[spu]
        row["市场排序"] = rank_by_spu[spu]

    regular_rows, selected_regular, protected_regular = (
        trade_module.final_scan_with_own_trade_protection(
            rows=remaining_rows,
            our_quota_by_spu=regular_quota_by_spu,
            blocked_by_spu=selected_inflow,
        )
    )
    selected_regular = defaultdict(set)
    for profile in own_profiles.values():
        role_meta = role_map.get(("我方", profile.code), {})
        if (
            profile.online
            and clean(role_meta.get("本店商品组角色")) == ROLE_REGULAR
        ):
            selected_regular[clean(profile.spu)].add(profile.code)
    stage1.enrich_market_rows(
        engine,
        regular_rows,
        own_profiles,
        "是否进入最终我方SPU常规商品组",
        "最终常规选择说明",
    )
    own_role_rows, role_updates = roles.build_our_role_rows(
        own_profiles, role_map, selected_inflow, selected_regular
    )
    for collection in (inflow_rows, regular_rows, covered_rows, own_role_rows):
        for row in collection:
            spu = clean(row.get("SPU标签"))
            meta = spu_meta_by_spu.get(spu, {})
            row.update(meta)
            role_meta = role_map.get(
                (
                    clean(row.get("门店品牌")),
                    base.norm_id(
                        row.get("商品组编码")
                        or row.get("市场来源商品组编码")
                    ),
                ),
                {},
            )
            if role_meta:
                row["SPU内本店引流名额"] = role_meta.get(
                    "SPU内本店引流名额", ""
                )
                row["SPU内本店常规名额"] = role_meta.get(
                    "SPU内本店常规名额", ""
                )
            if collection is own_role_rows:
                process = (
                    f"SPU容量={meta.get('SPU容量标签', '')}；"
                    f"竞争态势={meta.get('SPU竞争态势标签', '')}；"
                    f"净利率层级={meta.get('SPU净利率标签', '')}；"
                    f"我方SPU销量={meta.get('我方SPU销量', 0):.2f}；"
                    f"除我方外第一品牌={meta.get('除我方外市场第一品牌', '')}；"
                    f"除我方外第一销量={meta.get('除我方外市场第一销量', 0):.2f}；"
                    f"引流名额={inflow_quota_by_spu.get(spu, 0)}；"
                    f"常规名额={regular_quota_by_spu.get(spu, 0)}；"
                    f"本店排序={role_meta.get('本店角色排序') or '下线未参与'}；"
                    f"最终是否入选SPU引流商品组={row.get('是否最终SPU引流商品组', '否')}；"
                    f"最终是否入选SPU常规商品组={row.get('是否最终SPU常规商品组', '否')}；"
                    f"最终角色={row.get('最终商品组角色', '')}。"
                )
                row["商品角色判断过程"] = process
                row["本店角色判断说明"] = clean(
                    role_meta.get("本店角色判断说明")
                )
                code = base.norm_id(row.get("商品组编码"))
                role_updates[code] = {
                    "本店商品组角色": row.get("本店商品组角色", ""),
                    "本店角色判断说明": row.get("本店角色判断说明", ""),
                    "是否最终SPU引流商品组": row.get(
                        "是否最终SPU引流商品组", ""
                    ),
                    "是否最终SPU常规商品组": row.get(
                        "是否最终SPU常规商品组", ""
                    ),
                    "最终商品组角色": row.get("最终商品组角色", ""),
                    "商品角色判断过程": process,
                    **meta,
                }
    for row in own_role_rows:
        for field in stage1.SUB_SPU_FIELDS:
            row.pop(field, None)
        row["目标品牌"] = engine.target_brand or "未指定"
    return {
        "inflow_rows": inflow_rows,
        "regular_rows": regular_rows,
        "covered_rows": covered_rows,
        "own_role_rows": own_role_rows,
        "role_updates": role_updates,
        "selected_inflow": selected_inflow,
        "selected_regular": selected_regular,
        "protected_regular": protected_regular,
        "quota_by_spu": inflow_quota_by_spu,
        "inflow_quota_by_spu": inflow_quota_by_spu,
        "regular_quota_by_spu": regular_quota_by_spu,
        "spu_meta_by_spu": spu_meta_by_spu,
    }
