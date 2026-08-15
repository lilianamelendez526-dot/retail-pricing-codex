from __future__ import annotations

import importlib.util
import json
import math
import os
import re
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd

from retail_calc_web.runtime_assets import resolve_runtime_paths


ROOT = Path(__file__).resolve().parents[2]
BASE_WORKBOOK = ROOT / "input" / "competitor_product_groups.xlsx"
OWN_WORKBOOK = ROOT / "input" / "own_product_groups.xlsx"
SEARCH_WORKBOOK = (
    resolve_runtime_paths(project_root=ROOT).internal_inputs_dir / "北京搜索词.xlsx"
)
HELPER_PATH = Path(__file__).resolve().with_name("review_manual_spu_v2.py")


def load_helper():
    spec = importlib.util.spec_from_file_location("helper_v2", HELPER_PATH)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载辅助规则文件：{HELPER_PATH}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


helper = load_helper()
clean_text = helper.clean_text
normalize_text = helper.normalize_text
normalize_code = helper.normalize_code
to_float = helper.to_float
unique_nonempty = helper.unique_nonempty
split_terms = helper.split_terms
split_code_list = helper.split_code_list
derive_search_initial_candidates = helper.derive_search_initial_candidates
detect_prompt_semantic_target = helper.detect_prompt_semantic_target
extract_object_phrase = helper.extract_object_phrase
base_object_key = helper.base_object_key


def contains_any(text: str, keywords: list[str]) -> bool:
    return any(keyword in text for keyword in keywords)


def ensure_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.columns = [clean_text(column) for column in out.columns]
    return out


def preview(values: list[str], limit: int = 8) -> str:
    values = unique_nonempty([clean_text(value) for value in values if clean_text(value)])
    if not values:
        return "空"
    shown = values[:limit]
    suffix = "" if len(values) <= limit else f" 等{len(values)}个"
    return " / ".join(shown) + suffix


def build_spu_candidate_index(pool: list[str]) -> dict[str, dict[str, list[str]]]:
    char_index: dict[str, list[str]] = defaultdict(list)
    bigram_index: dict[str, list[str]] = defaultdict(list)
    for label in pool:
        normalized = normalize_text(label)
        for character in set(normalized):
            char_index[character].append(label)
        for index in range(max(0, len(normalized) - 1)):
            bigram_index[normalized[index : index + 2]].append(label)
    return {
        "char": dict(char_index),
        "bigram": dict(bigram_index),
    }


def load_search_meta() -> dict[str, dict[str, object]]:
    search_workbook = Path(os.environ.get("SPU_SEARCH_WORKBOOK", str(SEARCH_WORKBOOK)))
    df = pd.read_excel(search_workbook)
    df = ensure_columns(df)
    if {"省份", "二级城市名称"}.issubset(df.columns):
        city_mask = df["省份"].astype(str).str.contains("北京", na=False) | df["二级城市名称"].astype(str).str.contains("北京", na=False)
        df = df[city_mask].copy()
    meta: dict[str, dict[str, object]] = {}
    for _, row in df.iterrows():
        category = clean_text(row.get("三级商品类目名称"))
        if not category:
            continue
        meta[category] = {
            "terms": split_terms(row.get("用户高搜词")),
            "search_total": int(to_float(row.get("搜索需求总量"))),
        }
    return meta


def load_own_item_reference() -> dict[str, object]:
    own = pd.read_excel(OWN_WORKBOOK, sheet_name="我方商品")
    own = ensure_columns(own)
    item_spu_by_code: dict[str, str] = {}
    upc_to_labels: dict[str, set[str]] = defaultdict(set)
    category_pool: dict[str, list[str]] = {}
    category_label_stats: dict[str, dict[str, dict[str, float]]] = {}
    category_sku_counts: dict[str, int] = defaultdict(int)
    by_category: dict[str, list[tuple[str, float, float]]] = defaultdict(list)
    all_label_stats: dict[str, dict[str, float]] = defaultdict(
        lambda: {"count": 0.0, "sales": 0.0, "trade": 0.0}
    )

    for _, row in own.iterrows():
        code = normalize_code(row.get("商品编码"))
        upc = normalize_code(row.get("UPC"))
        category = clean_text(row.get("三级分类"))
        label = clean_text(row.get("建议新spu"))
        if not category:
            continue
        category_sku_counts[category] += 1
        if not label or label == "待复核":
            continue
        item_spu_by_code[code] = label
        if upc:
            upc_to_labels[upc].add(label)
        by_category[category].append((label, to_float(row.get("我方销量")), to_float(row.get("交易额"))))
        all_label_stats[label]["count"] += 1
        all_label_stats[label]["sales"] += to_float(row.get("我方销量"))
        all_label_stats[label]["trade"] += to_float(row.get("交易额"))

    for category, rows in by_category.items():
        stats: dict[str, dict[str, float]] = defaultdict(lambda: {"count": 0.0, "sales": 0.0, "trade": 0.0})
        for label, sales, trade in rows:
            stats[label]["count"] += 1
            stats[label]["sales"] += sales
            stats[label]["trade"] += trade
        ranked = sorted(stats.items(), key=lambda item: (-item[1]["count"], -item[1]["trade"], -item[1]["sales"], item[0]))
        category_pool[category] = [label for label, _ in ranked]
        category_label_stats[category] = {
            label: dict(values) for label, values in stats.items()
        }

    unique_upc_map = {upc: next(iter(labels)) for upc, labels in upc_to_labels.items() if len(labels) == 1}
    all_spu_pool = [
        label
        for label, _ in sorted(
            all_label_stats.items(),
            key=lambda item: (
                -item[1]["count"],
                -item[1]["trade"],
                -item[1]["sales"],
                item[0],
            ),
        )
    ]
    return {
        "item_spu_by_code": item_spu_by_code,
        "unique_upc_map": unique_upc_map,
        "category_pool": category_pool,
        "category_label_stats": category_label_stats,
        "category_sku_counts": dict(category_sku_counts),
        "all_spu_pool": all_spu_pool,
        "all_spu_label_stats": {
            label: dict(values) for label, values in all_label_stats.items()
        },
        "all_spu_candidate_index": build_spu_candidate_index(all_spu_pool),
    }


def umbrella_axis_match(candidate: str, semantic_target: str, full_text: str) -> int:
    candidate_text = clean_text(candidate)
    score = 0
    if not semantic_target:
        return score
    if semantic_target == "一次性雨衣" and "一次性" in candidate_text and "雨衣" in candidate_text:
        score += 18
    if semantic_target == "骑行/分体雨衣" and any(key in candidate_text for key in ["电动车", "骑行", "分体"]) and "雨衣" in candidate_text:
        score += 18
    if semantic_target == "防雨罩" and any(key in candidate_text for key in ["车罩", "防雨罩", "遮雨罩"]):
        score += 18
    if semantic_target in {"一次性雨鞋套", "非一次性雨鞋套"} and "雨鞋套" in candidate_text:
        score += 18
        if "一次性" in semantic_target and "一次性" in candidate_text:
            score += 4
    if semantic_target == "非一次性雨衣" and "雨衣" in candidate_text and "一次性" not in candidate_text:
        score += 14
    if semantic_target == "雨伞" and "雨伞" in candidate_text:
        score += 14
    if semantic_target == "雨披" and "雨披" in candidate_text:
        score += 14
    if semantic_target == "雨靴" and "雨靴" in candidate_text and "鞋套" not in candidate_text:
        score += 14
    return score


def remap_semantic_target(full_text: str, semantic_target: str, semantic_reason: str) -> tuple[str, str]:
    text = clean_text(full_text)
    if "非一次性" in text and semantic_target == "一次性雨衣":
        return "非一次性雨衣", "标题出现“非一次性+雨衣/雨披”，应回到非一次性雨衣，不按一次性雨衣处理。"
    return semantic_target, semantic_reason


def map_semantic_target_to_pool_candidate(full_text: str, semantic_target: str, pool: list[str]) -> tuple[str, str]:
    text = clean_text(full_text)
    if not semantic_target:
        return "", ""

    def find_candidate(preferred_keywords: list[str], object_keyword: str = "", excluded_keywords: list[str] | None = None) -> str:
        excluded_keywords = excluded_keywords or []
        for candidate in pool:
            candidate_text = clean_text(candidate)
            if object_keyword and object_keyword not in candidate_text:
                continue
            if any(keyword in candidate_text for keyword in preferred_keywords) and not any(keyword in candidate_text for keyword in excluded_keywords):
                return candidate_text
        return ""

    if semantic_target == "骑行/分体雨衣":
        candidate = find_candidate(["电动车", "骑行", "分体"], "雨衣")
        if candidate:
            return candidate, f"语义目标是“{semantic_target}”，在我方同三级类目SPU池中映射到更具体标签“{candidate}”。"
    if semantic_target == "一次性雨衣":
        candidate = find_candidate(["一次性"], "雨衣")
        if candidate:
            return candidate, f"语义目标是“{semantic_target}”，在我方同三级类目SPU池中映射到“{candidate}”。"
    if semantic_target == "非一次性雨衣":
        candidate = find_candidate(["雨衣"], "雨衣", ["一次性", "电动车", "骑行", "分体"])
        if candidate:
            return candidate, f"语义目标是“{semantic_target}”，在我方同三级类目SPU池中映射到“{candidate}”。"
    if semantic_target == "防雨罩":
        candidate = find_candidate(["车罩", "防雨罩", "遮雨罩"])
        if candidate:
            return candidate, f"语义目标是“{semantic_target}”，在我方同三级类目SPU池中映射到“{candidate}”。"
    if semantic_target in {"一次性雨鞋套", "非一次性雨鞋套"}:
        candidate = find_candidate(["雨鞋套", "鞋套"])
        if candidate:
            return candidate, f"语义目标是“{semantic_target}”，在我方同三级类目SPU池中统一落到“{candidate}”。"
    if semantic_target in {"雨伞", "雨披", "雨靴"}:
        candidate = find_candidate([semantic_target])
        if candidate:
            return candidate, f"语义目标是“{semantic_target}”，在我方同三级类目SPU池中直接命中“{candidate}”。"

    if contains_any(text, ["电动车", "电瓶车", "骑行", "摩托车", "分体"]) and contains_any(text, ["雨衣", "雨披", "雨裤"]):
        candidate = find_candidate(["电动车", "骑行", "分体"], "雨衣")
        if candidate:
            return candidate, f"标题命中电动车/骑行/分体雨衣场景，在我方池中优先映射到“{candidate}”。"
    if "非一次性" in text and contains_any(text, ["雨衣", "雨披"]):
        candidate = find_candidate(["雨衣"], "雨衣", ["一次性", "电动车", "骑行", "分体"])
        if candidate:
            return candidate, f"标题明确为非一次性雨衣，在我方池中优先映射到“{candidate}”。"
    if "一次性" in text and contains_any(text, ["雨衣", "雨披"]) and "非一次性" not in text:
        candidate = find_candidate(["一次性"], "雨衣")
        if candidate:
            return candidate, f"标题明确为一次性雨衣，在我方池中优先映射到“{candidate}”。"
    return "", ""


def score_candidate(candidate: str, full_text: str, search_terms: list[str], semantic_target: str, object_phrase: str, current_label: str) -> tuple[int, list[str]]:
    score = 0
    reasons: list[str] = []
    candidate_text = clean_text(candidate)
    candidate_norm = normalize_text(candidate_text)
    full_norm = normalize_text(full_text)
    object_key = base_object_key(candidate_text)
    semantic_norm = normalize_text(semantic_target)
    object_norm = normalize_text(object_phrase)

    if candidate_norm and candidate_norm in full_norm:
        score += 24
        reasons.append("标题直接命中该标签")
    if object_key and object_key in full_norm:
        score += 8
        reasons.append("标题主对象与该标签一致")
    if semantic_target:
        if candidate_norm and (candidate_norm in semantic_norm or semantic_norm in candidate_norm):
            score += 18
            reasons.append(f"语义目标接近“{semantic_target}”")
        elif object_key and object_key == base_object_key(semantic_target):
            score += 14
            reasons.append(f"语义目标与该标签同主对象“{semantic_target}”")
        axis_score = umbrella_axis_match(candidate_text, semantic_target, full_text)
        if axis_score:
            score += axis_score
            reasons.append(f"命中场景细分“{semantic_target}”")
        if semantic_target == "骑行/分体雨衣":
            if contains_any(candidate_text, ["电动车", "骑行", "分体"]) and "雨衣" in candidate_text:
                score += 40
                reasons.append("与骑行/分体雨衣语义完全对齐")
            elif candidate_text == "雨衣":
                score -= 18
                reasons.append("当前标签偏上级，低于同池更具体雨衣标签")
        if semantic_target == "一次性雨衣":
            if "一次性" in candidate_text and "雨衣" in candidate_text:
                score += 40
                reasons.append("与一次性雨衣语义完全对齐")
            elif candidate_text == "雨衣":
                score -= 18
                reasons.append("当前标签偏上级，低于同池更具体一次性雨衣标签")
        if semantic_target == "非一次性雨衣":
            if candidate_text == "雨衣" or ("雨衣" in candidate_text and not contains_any(candidate_text, ["一次性", "电动车", "骑行", "分体"])):
                score += 24
                reasons.append("与非一次性通用雨衣语义对齐")
            if "一次性" in candidate_text:
                score -= 40
                reasons.append("标题为非一次性，不应落到一次性雨衣")
    if object_phrase:
        if candidate_norm and (candidate_norm in object_norm or object_norm in candidate_norm):
            score += 12
            reasons.append(f"商品对象接近“{object_phrase}”")
        elif object_key and object_key == base_object_key(object_phrase):
            score += 10
            reasons.append(f"商品对象与该标签同主对象“{object_phrase}”")

    term_hits = [term for term in search_terms if normalize_text(term) and (candidate_norm in normalize_text(term) or normalize_text(term) in candidate_norm)]
    if term_hits:
        score += 6
        reasons.append(f"北京搜索词命中“{term_hits[0]}”")

    if current_label and candidate_text == current_label:
        score += 2
        reasons.append("与当前标签一致")

    return score, unique_nonempty(reasons)


OBJECT_FORM_GROUPS = (
    frozenset({"杆", "架", "篮", "网", "绳"}),
    frozenset({"夹", "夹子", "夹具"}),
    frozenset({"袋", "包", "套", "盒", "箱"}),
    frozenset({"瓶", "罐", "桶", "杯"}),
)


def category_root_candidates(category_text: str, pool: list[str]) -> set[str]:
    """Return formal pool labels explicitly named by the category path."""
    tokens = {
        normalize_text(token)
        for token in re.split(r"[\s/、,，;；|>]+", clean_text(category_text))
        if normalize_text(token)
    }
    return {
        candidate
        for candidate in pool
        if normalize_text(candidate) in tokens
    }


def same_object_form(candidate: str, full_text: str) -> tuple[bool, str]:
    candidate_norm = normalize_text(candidate)
    full_norm = normalize_text(full_text)
    for forms in OBJECT_FORM_GROUPS:
        candidate_forms = [form for form in forms if candidate_norm.endswith(form)]
        text_forms = [form for form in forms if form in full_norm]
        if candidate_forms and text_forms:
            return True, f"商品形态接近（{candidate_forms[0]}~{text_forms[0]}）"
    return False, ""


def conflicting_object_form(candidate: str, full_text: str) -> tuple[bool, str]:
    """Reject a shared modifier when the sold object form is clearly different."""
    candidate_norm = normalize_text(candidate)
    full_norm = normalize_text(full_text)
    candidate_group = next(
        (
            forms
            for forms in OBJECT_FORM_GROUPS
            if any(candidate_norm.endswith(form) for form in forms)
        ),
        None,
    )
    if candidate_group is None:
        return False, ""
    if any(form in full_norm for form in candidate_group):
        return False, ""
    other_forms = [
        form
        for forms in OBJECT_FORM_GROUPS
        if forms is not candidate_group
        for form in forms
        if form in full_norm
    ]
    if not other_forms:
        return False, ""
    candidate_forms = [
        form for form in candidate_group if candidate_norm.endswith(form)
    ]
    return (
        True,
        f"主商品形态冲突（候选={'/'.join(sorted(candidate_forms))}，标题={'/'.join(sorted(set(other_forms))) }）",
    )


def closest_pool_similarity(
    candidate: str,
    full_text: str,
    object_phrase: str,
    category_text: str,
    pool: list[str],
    label_stats: dict[str, dict[str, float]] | None,
) -> tuple[float, list[str]]:
    """Score the nearest legal SPU without inventing a label outside the pool."""
    candidate_norm = normalize_text(candidate)
    evidence_norm = normalize_text(f"{full_text} {object_phrase}")
    if not candidate_norm:
        return 0.0, []

    character_frequency: dict[str, int] = defaultdict(int)
    for pool_candidate in pool:
        for character in set(normalize_text(pool_candidate)):
            character_frequency[character] += 1

    overlap = [character for character in set(candidate_norm) if character in evidence_norm]
    score = sum(6.0 / max(character_frequency.get(character, 1), 1) for character in overlap)
    reasons: list[str] = []
    if overlap:
        reasons.append(f"主商品对象共享关键字“{'/'.join(sorted(overlap))}”")

    candidate_bigrams = {
        candidate_norm[index : index + 2]
        for index in range(max(0, len(candidate_norm) - 1))
    }
    matching_bigrams = [bigram for bigram in candidate_bigrams if bigram in evidence_norm]
    if matching_bigrams:
        score += 8.0 * len(matching_bigrams)
        reasons.append(f"连续对象词命中“{'/'.join(sorted(matching_bigrams))}”")

    form_match, form_reason = same_object_form(candidate_norm, evidence_norm)
    if form_match:
        score += 6.0
        reasons.append(form_reason)
    form_conflict, conflict_reason = conflicting_object_form(candidate_norm, evidence_norm)
    if form_conflict:
        score -= 16.0
        reasons.append(f"{conflict_reason}，排除仅共享修饰词的错误候选")

    roots = category_root_candidates(category_text, pool)
    if candidate in roots:
        candidate_tail = candidate_norm[-1:]
        if candidate_tail and candidate_tail in evidence_norm:
            score += 8.0
            reasons.append("与三级类目主轴中的基础对象一致")

    # Child labels require their distinguishing modifier to exist in the title.
    # This blocks an incidental shared noun from selecting a random child label.
    for parent in pool:
        parent_norm = normalize_text(parent)
        if not parent_norm or parent == candidate or parent_norm not in candidate_norm:
            continue
        modifiers = [part for part in candidate_norm.split(parent_norm) if part]
        if modifiers and not all(modifier in evidence_norm for modifier in modifiers):
            score -= 8.0
            reasons.append(f"未出现子级区分词“{'/'.join(modifiers)}”，降低子级优先级")
        break

    stats = label_stats or {}
    support = float(stats.get(candidate, {}).get("count", 0) or 0)
    if support > 0:
        score += min(2.0, math.log1p(support) / 2.0)
        reasons.append(f"我方正式池支持SKU数={support:g}")

    return score, unique_nonempty(reasons)


def match_explicit_pool_candidate(full_text: str, pool: list[str]) -> tuple[str, str]:
    """Prefer an explicitly evidenced product object before auxiliary semantics."""
    full_norm = normalize_text(full_text)
    if not full_norm:
        return "", ""

    pool_values = unique_nonempty([clean_text(candidate) for candidate in pool])
    pool_norms = {candidate: normalize_text(candidate) for candidate in pool_values}
    ranked: list[tuple[int, int, int, str, str]] = []

    for candidate, candidate_norm in pool_norms.items():
        if not candidate_norm:
            continue
        position = full_norm.find(candidate_norm)
        if position >= 0:
            ranked.append(
                (
                    100 + len(candidate_norm) * 5,
                    -position,
                    len(candidate_norm),
                    candidate,
                    f"商品名称+规格直接出现正式池主商品对象“{candidate}”",
                )
            )

        # A stable child can be written with qualifiers separated from its
        # parent object, e.g. "落地折叠晾衣架" -> "落地衣架".  Require both the
        # parent object and every distinguishing child fragment to be present.
        for parent, parent_norm in pool_norms.items():
            if not parent_norm or parent == candidate or parent_norm not in candidate_norm:
                continue
            modifier_parts = [part for part in candidate_norm.split(parent_norm) if part]
            if not modifier_parts:
                continue
            if parent_norm in full_norm and all(part in full_norm for part in modifier_parts):
                first_position = min(
                    [full_norm.find(parent_norm)]
                    + [full_norm.find(part) for part in modifier_parts]
                )
                ranked.append(
                    (
                        120 + len(candidate_norm) * 5,
                        -first_position,
                        len(candidate_norm),
                        candidate,
                        (
                            f"商品名称+规格同时出现上级对象“{parent}”和子级区分词"
                            f"“{'/'.join(modifier_parts)}”，明确命中正式池“{candidate}”"
                        ),
                    )
                )

    if not ranked:
        return "", ""
    ranked.sort(key=lambda item: (-item[0], -item[1], -item[2], item[3]))
    _, _, _, candidate, reason = ranked[0]
    return candidate, reason


WEAK_USAGE_MODIFIERS = {"晾", "晒", "挂"}


def coarsen_competitor_nested_candidate(
    candidate: str,
    pool: list[str],
    label_stats: dict[str, dict[str, float]] | None,
    strict_label_stats: dict[str, int] | None = None,
) -> tuple[str, str]:
    candidate_norm = normalize_text(candidate)
    parents = [
        parent
        for parent in pool
        if normalize_text(parent)
        and normalize_text(parent) != candidate_norm
        and normalize_text(parent) in candidate_norm
    ]
    if not parents:
        return candidate, ""
    parents.sort(key=lambda value: len(normalize_text(value)), reverse=True)
    parent = parents[0]
    parent_norm = normalize_text(parent)
    modifier = candidate_norm.replace(parent_norm, "", 1)
    stats = label_stats or {}
    strict_stats = strict_label_stats or {}
    child_count = float(stats.get(candidate, {}).get("count", 0) or 0)
    parent_count = float(stats.get(parent, {}).get("count", 0) or 0)
    child_strict_count = int(strict_stats.get(candidate, 0) or 0)
    parent_strict_count = int(strict_stats.get(parent, 0) or 0)
    weak_usage = modifier in WEAK_USAGE_MODIFIERS
    low_support_child = (
        parent_count > 0
        and child_count > 0
        and child_count <= parent_count * 0.2
    )
    if weak_usage and (parent_count == 0 or child_count == 0 or low_support_child):
        return (
            parent,
            f"父子粒度复核：候选“{candidate}”只比上级“{parent}”多出弱使用场景词"
            f"“{modifier}”，且我方正式池支持数为{child_count:g}/{parent_count:g}；"
            "竞对标签按较粗、稳定的主商品对象收口。",
        )

    # A slash label can be an isolated historical synonym rather than a real
    # child object.  Strict competitor-to-own inheritance is stronger evidence
    # than literal title length, so use it to keep the whole category on the
    # stable own-SPU label (for example 拉杆箱/行李箱 -> 行李箱).
    components = unique_nonempty(
        [clean_text(part) for part in re.split(r"[/／、|]+", candidate)]
    )
    parent_is_component = parent in components
    stable_parent = parent_count >= max(child_count * 3, child_count + 2)
    strict_parent_dominates = (
        parent_strict_count > 0 and parent_strict_count > child_strict_count
    )
    if parent_is_component and stable_parent and strict_parent_dominates:
        return (
            parent,
            f"严格继承样本收口：候选“{candidate}”包含上级正式SPU“{parent}”，"
            f"同三级类目严格继承样本为{child_strict_count}/{parent_strict_count}，"
            f"我方正式池支持SKU数为{child_count:g}/{parent_count:g}；"
            "按严格继承样本与我方主流正式标签统一归入上级SPU。",
        )
    return candidate, ""


def choose_from_own_pool(
    full_text: str,
    search_terms: list[str],
    pool: list[str],
    current_label: str,
    category_text: str,
    spec_text: str,
    label_stats: dict[str, dict[str, float]] | None = None,
    strict_label_stats: dict[str, int] | None = None,
) -> tuple[str, str, str, str]:
    explicit_candidate, explicit_reason = match_explicit_pool_candidate(full_text, pool)
    if explicit_candidate:
        explicit_candidate, coarsen_reason = coarsen_competitor_nested_candidate(
            explicit_candidate,
            pool,
            label_stats,
            strict_label_stats,
        )
        basis = explicit_reason
        if coarsen_reason:
            basis = f"{basis}；{coarsen_reason}"
        return explicit_candidate, "我方三级类目SPU池匹配", "同三级类目SPU池继承", basis

    semantic_target, semantic_reason, _ = detect_prompt_semantic_target(full_text, spec_text, category_text, pool)
    semantic_target, semantic_reason = remap_semantic_target(full_text, semantic_target, semantic_reason)
    direct_candidate, direct_reason = map_semantic_target_to_pool_candidate(full_text, semantic_target, pool)
    if direct_candidate:
        direct_candidate, coarsen_reason = coarsen_competitor_nested_candidate(
            direct_candidate,
            pool,
            label_stats,
            strict_label_stats,
        )
        basis = f"{semantic_reason or f'语义目标={semantic_target}'}；{direct_reason}"
        if coarsen_reason:
            basis = f"{basis}；{coarsen_reason}"
        return direct_candidate, "我方三级类目SPU池匹配", "同三级类目SPU池继承", basis
    if semantic_target:
        semantic_norm = normalize_text(semantic_target)
        semantic_supported = any(
            normalize_text(candidate) in semantic_norm
            or semantic_norm in normalize_text(candidate)
            or base_object_key(candidate) == base_object_key(semantic_target)
            for candidate in pool
        )
        if not semantic_supported:
            semantic_reason = (
                f"辅助语义曾识别为“{semantic_target}”，但不属于当前三级类目我方正式SPU池，"
                "按附带词处理并忽略"
            )
            semantic_target = ""
    object_phrase = extract_object_phrase(full_text)
    ranked: list[tuple[float, str, list[str]]] = []
    for candidate in pool:
        score, reasons = score_candidate(candidate, full_text, search_terms, semantic_target, object_phrase, current_label)
        nearest_score, nearest_reasons = closest_pool_similarity(
            candidate,
            full_text,
            object_phrase,
            category_text,
            pool,
            label_stats,
        )
        ranked.append((score + nearest_score, candidate, unique_nonempty(reasons + nearest_reasons)))
    ranked.sort(key=lambda item: (-item[0], len(normalize_text(item[1])), item[1]))
    best_score, best_candidate, reasons = ranked[0]
    best_candidate, coarsen_reason = coarsen_competitor_nested_candidate(
        best_candidate,
        pool,
        label_stats,
        strict_label_stats,
    )
    if coarsen_reason:
        reasons.append(coarsen_reason)
    reason_text = "；".join(reasons) if reasons else "标题与该标签最接近。"
    semantic_text = semantic_reason or (f"语义目标={semantic_target}" if semantic_target else "未形成稳定语义目标")
    source = "我方三级类目SPU池匹配"
    action = "同三级类目SPU池继承"
    if best_score < 12:
        source = "我方三级类目SPU池低置信相近归类"
        action = "低置信相近归类"
    basis = (
        f"{semantic_text}；我方该三级类目SPU池内综合匹配后，最接近“{best_candidate}”"
        f"（匹配分={best_score:.2f}）；{reason_text}；最终标签严格限制在我方正式SPU池内。"
    )
    return best_candidate, source, action, basis


def choose_from_global_own_pool(
    full_text: str,
    search_terms: list[str],
    own_ref: dict[str, object],
    current_label: str,
    category_text: str,
    spec_text: str,
) -> tuple[str, str, str, str]:
    """Choose a legal fallback only from the complete formal own-SPU pool."""
    pool = list(own_ref.get("all_spu_pool", []))
    if not pool:
        raise ValueError("我方全量正式SPU池为空，无法执行竞对SPU强制归类")
    candidate_index = own_ref.get("all_spu_candidate_index", {})
    evidence = normalize_text(
        " ".join(
            [
                full_text,
                extract_object_phrase(full_text),
                " ".join(search_terms[:20]),
            ]
        )
    )
    votes: Counter[str] = Counter()
    for index in range(max(0, len(evidence) - 1)):
        for candidate in candidate_index.get("bigram", {}).get(
            evidence[index : index + 2], []
        ):
            votes[candidate] += 4
    for character in set(evidence):
        for candidate in candidate_index.get("char", {}).get(character, []):
            votes[candidate] += 1
    stats = own_ref.get("all_spu_label_stats", {})
    strict_stats = own_ref.get("all_strict_label_stats", {})
    ranked_candidates = sorted(
        votes,
        key=lambda candidate: (
            -votes[candidate],
            -float(stats.get(candidate, {}).get("count", 0) or 0),
            -float(stats.get(candidate, {}).get("trade", 0) or 0),
            candidate,
        ),
    )
    shortlist = unique_nonempty(ranked_candidates[:200] + pool[:40])
    label, _, _, pool_basis = choose_from_own_pool(
        full_text,
        search_terms,
        shortlist,
        current_label,
        category_text,
        spec_text,
        stats,
        strict_stats,
    )
    pool_basis = pool_basis.replace(
        "我方该三级类目SPU池内",
        "我方全量正式SPU池内",
    )
    basis = (
        "同三级类目不存在可用的我方正式SPU池；搜索词仅作为语义证据，不生成最终标签；"
        f"先按主商品对象字符与连续词从全部{len(pool)}个我方正式SPU中索引出"
        f"{len(shortlist)}个相近候选；{pool_basis}；最终标签来自我方全量正式SPU池。"
    )
    return label, "我方全量SPU池跨类目相近归类", "无同类目池相近归类", basis


def choose_from_search_pool(full_text: str, third_category: str, search_terms: list[str], category_text: str, spec_text: str) -> tuple[str, str, str, str, list[str]]:
    initial_pool = derive_search_initial_candidates(third_category, search_terms)
    semantic_target, semantic_reason, _ = detect_prompt_semantic_target(full_text, spec_text, category_text, initial_pool)
    object_phrase = extract_object_phrase(full_text)
    if semantic_target:
        for candidate in initial_pool:
            if normalize_text(candidate) == normalize_text(semantic_target) or base_object_key(candidate) == base_object_key(semantic_target):
                basis = f"{semantic_reason or f'语义目标={semantic_target}'}；我方该三级类目无现成SPU池，先按搜索词初稿收口到“{candidate}”。"
                return candidate, "搜索词初稿补建SPU池", "按搜索词初稿补建", basis, initial_pool

    ranked: list[tuple[int, str]] = []
    for candidate in initial_pool:
        score = 0
        cand_norm = normalize_text(candidate)
        if cand_norm and cand_norm in normalize_text(full_text):
            score += 20
        if object_phrase and (cand_norm in normalize_text(object_phrase) or normalize_text(object_phrase) in cand_norm):
            score += 10
        score += min(len(cand_norm), 8)
        ranked.append((score, candidate))
    ranked.sort(key=lambda item: (-item[0], -len(normalize_text(item[1])), item[1]))
    if ranked:
        basis = f"我方该三级类目无现成SPU池；搜索词初稿集合中与标题最接近的标签为“{ranked[0][1]}”。"
        source = "搜索词初稿补建SPU池" if ranked[0][0] >= 12 else "搜索词初稿低置信补位"
        action = "按搜索词初稿补建" if ranked[0][0] >= 12 else "待复核候选补位"
        return ranked[0][1], source, action, basis, initial_pool

    object_phrase = clean_text(extract_object_phrase(full_text))
    candidate_text = f"；最接近的主商品对象候选为“{object_phrase}”" if object_phrase else ""
    basis = f"我方该三级类目无SKU，且北京搜索词未能形成稳定SPU初稿{candidate_text}；禁止使用三级类目名称兜底。"
    return "待复核", "无我方SKU且搜索词初稿不足", "待复核", basis, initial_pool


def pending_review_candidate(
    full_text: str,
    spec_text: str,
    category_text: str,
) -> str:
    """Extract a review-only object without creating a formal SPU label."""
    semantic_target, _, _ = detect_prompt_semantic_target(
        full_text,
        spec_text,
        category_text,
        [],
    )
    return clean_text(semantic_target or extract_object_phrase(full_text) or "主商品对象不明确")


def strict_match(row: pd.Series, own_ref: dict[str, object]) -> tuple[str, str, str]:
    item_map = own_ref["item_spu_by_code"]
    unique_code = normalize_code(row.get("匹配我方唯一商品编码"))
    if unique_code and unique_code in item_map:
        label = item_map[unique_code]
        return label, "严格继承-唯一商品编码", f"命中我方唯一商品编码={unique_code}，直接继承我方商品池建议新spu“{label}”。"

    matched_codes = split_code_list(row.get("匹配我方商品编码清单"))
    matched_labels = unique_nonempty([item_map.get(code, "") for code in matched_codes if item_map.get(code)])
    if len(matched_labels) == 1:
        label = matched_labels[0]
        return label, "严格继承-商品编码清单唯一", f"匹配我方商品编码清单最终唯一收敛到我方建议新spu“{label}”。"

    upc = normalize_code(row.get("UPC") or row.get("upc码"))
    unique_upc_map = own_ref["unique_upc_map"]
    if upc and upc in unique_upc_map:
        label = unique_upc_map[upc]
        return label, "严格继承-UPC唯一", f"UPC={upc} 在我方商品池中唯一对应建议新spu“{label}”。"

    return "", "", ""


def review_row(row: pd.Series, own_ref: dict[str, object], search_meta: dict[str, dict[str, object]]) -> dict[str, object]:
    name = clean_text(row.get("商品名称"))
    spec = clean_text(row.get("规格"))
    full_text = f"{name} {spec}".strip()
    third_category = clean_text(row.get("三级类目") or row.get("三级类目名称"))
    current_label = clean_text(row.get("确认后spu标签") or row.get("最终SPU标签") or row.get("spu标签"))
    search_terms = search_meta.get(third_category, {}).get("terms", [])
    search_total = int(search_meta.get(third_category, {}).get("search_total", 0) or 0)
    category_text = " ".join(
        [
            clean_text(row.get("一级类目")),
            clean_text(row.get("二级类目")),
            third_category,
        ]
    ).strip()

    pool = own_ref["category_pool"].get(third_category, [])
    own_sku_count = int(own_ref["category_sku_counts"].get(third_category, 0) or 0)
    final_label, source, basis = strict_match(row, own_ref)
    detail_parts = [
        f"三级类目={third_category or '空值'}",
        f"商品名称+规格={full_text or '空值'}",
        f"当前表内SPU={current_label or '空值'}",
    ]
    if final_label:
        detail_parts.append(f"严格对标=命中；{basis}")
        detail_parts.append("我方正式SPU池校验=通过；唯一映射优先于竞对三级类目池校验。")
        detail_parts.append(f"最终结论=直接继承我方商品池建议新spu“{final_label}”")
        action = "严格继承修正" if current_label and current_label != final_label else "严格继承保留"
        return {
            "sku_id": normalize_code(row.get("sku_id")),
            "final_label": final_label,
            "source": source,
            "action": action,
            "basis": basis,
            "detail": "；".join(detail_parts),
        }
    detail_parts.append("严格对标=未命中唯一继承。")
    detail_parts.append(f"我方该三级类目建议新spu池={preview(pool, 12)}")
    detail_parts.append(f"我方该三级类目SKU数={own_sku_count}")
    detail_parts.append(f"北京搜索词={preview(search_terms, 12)}；搜索需求总量={search_total or 0}")

    if pool:
        final_label, source, action, basis = choose_from_own_pool(
            full_text,
            search_terms,
            pool,
            current_label,
            category_text,
            spec,
            own_ref.get("category_label_stats", {}).get(third_category, {}),
            own_ref.get("category_strict_label_stats", {}).get(
                third_category, {}
            ),
        )
        detail_parts.append(f"池内匹配={basis}")
        detail_parts.append(f"最终结论=在我方三级类目建议新spu池内匹配到“{final_label}”")
    else:
        final_label, source, action, basis = choose_from_global_own_pool(
            full_text,
            search_terms,
            own_ref,
            current_label,
            category_text,
            spec,
        )
        detail_parts.append(
            f"同三级类目正式池缺失=我方该三级类目SKU数为{own_sku_count}；{basis}"
        )
        detail_parts.append(
            f"最终结论=从我方全量正式SPU池选择最接近标签“{final_label}”"
        )

    return {
        "sku_id": normalize_code(row.get("sku_id")),
        "final_label": final_label,
        "source": source,
        "action": action,
        "basis": basis,
        "detail": "；".join(detail_parts),
    }


def main() -> int:
    import sys

    if len(sys.argv) not in {3, 4}:
        print("Usage: review_lgd_item_new_prompt.py <payload.json> <summary.json> [input.xlsx]")
        return 1

    payload_path = Path(sys.argv[1])
    summary_path = Path(sys.argv[2])
    input_workbook = Path(sys.argv[3]) if len(sys.argv) == 4 else BASE_WORKBOOK

    own_ref = load_own_item_reference()
    search_meta = load_search_meta()
    lgd = pd.read_excel(input_workbook, sheet_name="乐购达-商品池")
    lgd = ensure_columns(lgd)

    rows: list[dict[str, object]] = []
    source_counts: dict[str, int] = defaultdict(int)
    for _, row in lgd.iterrows():
        reviewed = review_row(row, own_ref, search_meta)
        rows.append(reviewed)
        source_counts[clean_text(reviewed["source"])] += 1

    payload = {
        "sheets": {
            "乐购达-商品池": {
                "sheet_type": "item",
                "row_count": len(rows),
                "rows": rows,
            }
        }
    }
    summary = {
        "乐购达-商品池": {
            "row_count": len(rows),
            "source_counts": dict(source_counts),
        }
    }

    payload_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"saved {payload_path}")
    print(f"saved {summary_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
