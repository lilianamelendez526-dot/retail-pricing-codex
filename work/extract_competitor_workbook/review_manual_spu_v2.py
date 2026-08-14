from __future__ import annotations

import json
import math
import os
import re
import sys
from collections import defaultdict
from pathlib import Path

import pandas as pd


CONFIRMED_OWN_SOURCE_PATH = Path(
    os.environ.get(
        "CONFIRMED_OWN_SOURCE_PATH",
        str(
            Path(__file__).resolve().parents[2]
            / "input"
            / "confirmed_own_spu.xlsx"
        ),
    )
)
PACKAGING_SUFFIX_PATTERN = re.compile(r"(罐装整箱|整箱装|整箱|箱装|袋装|盒装|瓶装|桶装|整提|组合装)$")
OBJECT_HINT_ENDINGS = (
    "带", "笔", "伞", "衣", "裤", "靴", "套", "奶", "膏", "杯", "巾", "垫", "袜", "纸", "酒", "糖", "棒", "片",
    "贴", "罩", "架", "刷", "胶", "面", "盘", "鞋", "瓜", "条", "爪", "排", "锅", "灯", "封", "冻", "布", "壶",
    "袖", "皂", "夹", "箱", "球", "果冻", "口罩", "牙刷", "香皂", "卷纸", "抽纸", "果汁", "酸奶",
    "菜", "料", "乳",
)
COMMON_QUALIFIERS = (
    "一次性", "非一次性", "低脂", "脱脂", "高钙", "有机", "无乳糖", "原味", "风味", "常温", "低温",
    "女士", "男士", "儿童", "通用", "日用", "夜用", "纯", "鲜",
)
PACKAGING_LOOSE_TOKENS = ("单盒", "单袋", "单瓶", "单提", "袋装", "盒装", "瓶装", "散装")
PACKAGING_BOX_TOKENS = ("整箱", "箱装", "整提", "一箱")
PACKAGING_CORE_PREFIX_PATTERN = re.compile(r"^(单盒|单袋|单瓶|单提|袋装|盒装|瓶装|散装|整箱|箱装|整提)")
PACKAGING_COUNT_PATTERN = re.compile(r"(?<!\d)(\d+)\s*(盒|袋|瓶|包|提)(?:装|/箱)?")
DISPOSABLE_PREFIXES = ("一次性", "非一次性")
AUDIENCE_PREFIXES = ("女士", "男士", "儿童", "通用")
DAYNIGHT_PREFIXES = ("日用", "夜用")


def clean_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and math.isnan(value):
        return ""
    text = str(value).strip()
    if text.lower() in {"nan", "none", "<na>"}:
        return ""
    return text


def normalize_text(value: object) -> str:
    raw = clean_text(value).lower()
    return re.sub(r"[\s\-_/,，。；;:：·*xX()（）\[\]【】]+", "", raw)


def normalize_code(value: object) -> str:
    raw = clean_text(value)
    return re.sub(r"\.0+$", "", raw) if raw else ""


def to_float(value: object) -> float:
    raw = clean_text(value)
    if not raw:
        return 0.0
    raw = raw.replace(",", "")
    match = re.search(r"-?\d+(?:\.\d+)?", raw)
    return float(match.group()) if match else 0.0


def unique_nonempty(values: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        item = clean_text(value)
        if not item or item in seen:
            continue
        seen.add(item)
        result.append(item)
    return result


def unique_keep_order(values: list[str]) -> list[str]:
    return unique_nonempty(values)


def split_terms(value: object) -> list[str]:
    raw = clean_text(value)
    if not raw or raw == "-":
        return []
    return unique_nonempty([item.strip() for item in re.split(r"[，,；;\n、]+", raw) if item.strip() and item.strip() != "-"])


def split_spu_list(value: object) -> list[str]:
    raw = clean_text(value)
    if not raw:
        return []
    return unique_nonempty([item.strip() for item in re.split(r"[；;，,\n]+", raw) if item.strip()])


def split_code_list(value: object) -> list[str]:
    raw = clean_text(value)
    if not raw:
        return []
    return unique_nonempty([normalize_code(item) for item in re.split(r"[；;，,\s]+", raw) if normalize_code(item)])


def contains_any(text: str, keywords: list[str]) -> bool:
    return any(keyword in text for keyword in keywords)


def preview_terms(row_terms: list[str], category_terms: list[str]) -> str:
    terms = row_terms or category_terms
    return " / ".join(terms[:3]) if terms else ""


def detect_prefixed_axis(
    candidates: list[str],
    prefixes: tuple[str, ...],
) -> dict[str, str]:
    prefix_hits: list[tuple[str, str]] = []
    for candidate in unique_nonempty(candidates):
        text = clean_text(candidate)
        for prefix in prefixes:
            if text.startswith(prefix) and len(text) > len(prefix):
                core = clean_text(text[len(prefix):])
                if core:
                    prefix_hits.append((prefix, core))
                break
    if len(prefix_hits) < 2:
        return {}

    core_counter: dict[str, set[str]] = defaultdict(set)
    for prefix, core in prefix_hits:
        core_counter[core].add(prefix)

    ranked = sorted(core_counter.items(), key=lambda item: (-len(item[1]), -len(normalize_text(item[0])), item[0]))
    if not ranked:
        return {}

    core, prefix_set = ranked[0]
    if len(prefix_set) < 2:
        return {}
    return {"core": core, "prefixes": " / ".join(sorted(prefix_set))}


def detect_axis_bucket(axis: str, signal_text: str) -> tuple[str, str]:
    text = clean_text(signal_text)
    if axis == "packaging":
        return detect_packaging_bucket(text)
    if axis == "disposable":
        if "一次性" in text:
            return "一次性", "标题命中“一次性”表达。"
        if contains_any(text, ["耐用", "可重复", "重复使用", "加厚", "牛津布", "分体", "骑行"]):
            return "非一次性", "标题未命中一次性，且出现耐用品或重复使用信号。"
        return "", ""
    if axis == "audience":
        if contains_any(text, ["儿童", "宝宝", "婴儿", "幼儿", "男童", "女童"]):
            return "儿童", "标题命中儿童/宝宝/婴儿等人群词。"
        if contains_any(text, ["女士", "女款", "女生", "女"]):
            return "女士", "标题命中女士/女款等人群词。"
        if contains_any(text, ["男士", "男款", "男生", "男"]):
            return "男士", "标题命中男士/男款等人群词。"
        if contains_any(text, ["通用", "中性", "男女同款", "男女通用"]):
            return "通用", "标题命中通用/中性等人群词。"
        return "", ""
    if axis == "daynight":
        if contains_any(text, ["夜用", "超熟睡", "夜安", "加长夜用", "超长夜用", "350mm", "360mm", "410mm", "420mm", "430mm", "480mm"]):
            return "夜用", "标题命中夜用或超长规格信号。"
        if contains_any(text, ["日用", "240mm", "245mm", "250mm", "260mm", "280mm", "290mm"]):
            return "日用", "标题命中日用或常规日用规格信号。"
        return "", ""
    return "", ""


def match_terms_for_label(label: str, category_terms: list[str]) -> list[tuple[int, str]]:
    label_norm = normalize_text(label)
    matches: list[tuple[int, str]] = []
    if not label_norm:
        return matches
    for idx, term in enumerate(category_terms):
        term_text = clean_text(term)
        term_norm = normalize_text(term_text)
        if not term_norm:
            continue
        if label_norm in term_norm or term_norm in label_norm:
            matches.append((idx, term_text))
    return matches


def search_signal_for_label(label: str, category_terms: list[str], search_total: int) -> dict[str, object]:
    matches = match_terms_for_label(label, category_terms)
    if not matches:
        return {"score": 0, "level": "弱", "reason": "北京搜索词中未出现可直接承接该SPU的独立高搜词。"}

    best_rank = matches[0][0] + 1
    examples = " / ".join([term for _, term in matches[:3]])
    if best_rank <= 3:
        level = "高"
        score = 3
    elif best_rank <= 8:
        level = "中"
        score = 2
    else:
        level = "低"
        score = 1
    total_text = f"，该三级类目搜索需求总量={int(search_total)}" if search_total else ""
    return {
        "score": score,
        "level": level,
        "reason": f"北京搜索词命中“{examples}”，最高排序第{best_rank}位{total_text}，搜索信号={level}。",
    }


def build_category_text(review: dict[str, object]) -> str:
    return " ".join(
        [
            clean_text(review.get("一级分类")),
            clean_text(review.get("二级分类")),
            clean_text(review.get("三级分类")),
        ]
    ).strip()


def extract_object_phrase(signal_text: str) -> str:
    text = clean_text(signal_text)
    if not text:
        return ""
    endings = sorted(unique_nonempty(list(OBJECT_HINT_ENDINGS)), key=len, reverse=True)
    pattern = r"([\u4e00-\u9fffA-Za-z0-9]{1,12}(?:" + "|".join(re.escape(item) for item in endings) + r"))"
    candidates = re.findall(pattern, text)
    cleaned: list[str] = []
    for candidate in candidates:
        value = clean_text(candidate)
        if not value:
            continue
        value = re.sub(r"^[0-9xX*＋+mlg克袋盒瓶包提片只条支个枚]+", "", value)
        value = re.sub(r"(香辣味|麻辣味|原味|草莓味|黄桃味|黑鸭味|蒜香味|湘辣味|泡菜味)$", "", value)
        value = value.strip("【】[]（）() ")
        if len(normalize_text(value)) < 2:
            continue
        cleaned.append(value)
    cleaned = unique_nonempty(cleaned)
    if not cleaned:
        return ""
    cleaned.sort(key=lambda item: (-len(normalize_text(item)), item))
    return cleaned[0]


def choose_label_from_pool(
    signal_text: str,
    category: str,
    candidate_pool: list[str],
    semantic_target: str = "",
) -> str:
    pool = unique_nonempty([clean_text(candidate) for candidate in candidate_pool if clean_text(candidate) not in {"", "待复核"}])
    if not pool:
        return ""
    exact = pick_exact_manual_candidate(signal_text, category, pool, "")
    if exact:
        return exact

    full_norm = normalize_text(signal_text)
    semantic_key = base_object_key(semantic_target) if semantic_target else ""
    ranked: list[tuple[int, str]] = []
    for idx, candidate in enumerate(pool):
        candidate_norm = normalize_text(candidate)
        object_key = base_object_key(candidate)
        score = 0
        if candidate_norm and candidate_norm in full_norm:
            score += 8
        if object_key and object_key in full_norm:
            score += 6
        if semantic_key and object_key == semantic_key:
            score += 5
        if semantic_target and (normalize_text(semantic_target) in candidate_norm or candidate_norm in normalize_text(semantic_target)):
            score += 4
        if len(candidate_norm) >= 2 and any(token in signal_text and token in candidate for token in ["酸奶", "牛奶", "饮料", "藕片", "魔芋", "辣条", "雨衣", "雨伞", "中性笔", "卫生巾"]):
            score += 2
        score -= idx
        ranked.append((score, candidate))
    ranked.sort(key=lambda item: (-item[0], -len(normalize_text(item[1])), item[1]))
    best_score, best_candidate = ranked[0]
    return best_candidate if best_score >= 6 else ""


def fill_pending_review_candidates(
    item_reviews: list[dict[str, object]],
    category_meta: dict[str, dict[str, object]],
    manual_candidates_by_category: dict[str, list[str]],
) -> list[dict[str, object]]:
    reviews_by_category: dict[str, list[dict[str, object]]] = defaultdict(list)
    for review in item_reviews:
        reviews_by_category[clean_text(review.get("三级分类"))].append(review)

    for category, reviews in reviews_by_category.items():
        category_terms = category_meta.get(category, {}).get("terms", [])
        search_candidates = derive_search_initial_candidates(category, category_terms) if category_terms else []

        label_counter: dict[str, dict[str, float]] = defaultdict(lambda: {"count": 0.0, "trade": 0.0, "sales": 0.0})
        for review in reviews:
            label = clean_text(review.get("建议新spu"))
            if label in {"", "待复核"}:
                continue
            label_counter[label]["count"] += 1
            label_counter[label]["trade"] += float(review.get("交易额", 0.0) or 0.0)
            label_counter[label]["sales"] += float(review.get("我方销量", 0.0) or 0.0)
        stable_pool = [
            label
            for label, _ in sorted(
                label_counter.items(),
                key=lambda item: (-item[1]["count"], -item[1]["trade"], -item[1]["sales"], item[0]),
            )
        ]

        for review in reviews:
            if clean_text(review.get("复核状态")) != "待复核" or clean_text(review.get("建议新spu")) != "待复核":
                continue

            product_name = clean_text(review.get("商品名称"))
            spec = clean_text(review.get("规格"))
            signal_text = f"{product_name} {spec}".strip()
            category_text = build_category_text(review)
            semantic_target, _, _ = detect_prompt_semantic_target(signal_text, spec, category_text, stable_pool or search_candidates)

            fallback_label = choose_label_from_pool(signal_text, category, stable_pool, semantic_target)
            reason = ""
            if fallback_label:
                reason = (
                    f"待复核补候选：搜索词初稿未能唯一落标，但同三级类目已存在稳定新spu池；"
                    f"当前商品按标题/规格更接近“{fallback_label}”，因此先补候选为“{fallback_label}”，仍保留待复核。"
                )
            else:
                object_label = semantic_target or extract_object_phrase(signal_text)
                if object_label:
                    fallback_label = object_label
                    reason = (
                        f"待复核补候选：同三级类目内暂无稳定可承接新spu，"
                        f"先按商品名称/规格识别主商品对象为“{fallback_label}”，暂作待复核候选。"
                    )
                else:
                    fallback_label = category_root_label(category) or category
                    if fallback_label:
                        reason = (
                            f"待复核补候选：搜索词初稿、类目内稳定新spu池与商品对象识别都不足以直接落单一SPU，"
                            f"先以三级类目“{fallback_label}”作为待复核候选兜底。"
                        )

            if not fallback_label or fallback_label == "待复核":
                continue

            previous_reason = clean_text(review.get("判断依据基础"))
            review["建议新spu"] = fallback_label
            review["判断依据基础"] = f"{previous_reason}；{reason}" if previous_reason else reason
            review["需要经营指标"] = True
            add_rule_hit(review, "R05_候选型待复核输出")

    return item_reviews


def add_rule_hit(review: dict[str, object], rule_id: str) -> None:
    hits = review.setdefault("规则命中", [])
    if isinstance(hits, list) and rule_id not in hits:
        hits.append(rule_id)


def add_group_rule_hit(review: dict[str, str], rule_id: str) -> None:
    hits = review.setdefault("规则命中", [])
    if isinstance(hits, list) and rule_id not in hits:
        hits.append(rule_id)


def derive_search_initial_candidates(third_category: str, category_terms: list[str]) -> list[str]:
    candidates: list[str] = []
    for term in category_terms:
        raw = clean_text(term)
        if not raw:
            continue
        variants = [raw]
        stripped = PACKAGING_SUFFIX_PATTERN.sub("", raw).strip()
        if stripped and stripped != raw:
            variants.append(stripped)
        for candidate in variants:
            if not is_viable_search_candidate(candidate, third_category):
                continue
            candidates.append(candidate)
    return unique_nonempty(candidates)


def is_viable_search_candidate(candidate: str, third_category: str) -> bool:
    text = clean_text(candidate)
    if not text:
        return False
    norm = normalize_text(text)
    if len(norm) < 2:
        return False
    if text == third_category:
        return True
    if len(norm) <= 2:
        return text.endswith(OBJECT_HINT_ENDINGS)
    return True


def is_dirty_manual_spu(spu: str) -> bool:
    text = clean_text(spu)
    if not text:
        return False
    norm = normalize_text(text)
    if len(norm) < 2:
        return True
    if text.endswith(("的", "地", "得")):
        return True
    return False


def clean_manual_candidate_pool(values: list[str]) -> list[str]:
    return unique_nonempty([value for value in values if value and not is_dirty_manual_spu(value)])


def match_candidates_in_text(full_text: str, candidates: list[str]) -> list[dict[str, object]]:
    full_norm = normalize_text(full_text)
    matches: list[dict[str, object]] = []
    for idx, candidate in enumerate(candidates):
        candidate_norm = normalize_text(candidate)
        if not candidate_norm:
            continue
        if candidate_norm in full_norm:
            matches.append(
                {
                    "candidate": candidate,
                    "index": idx,
                    "length": len(candidate_norm),
                }
            )
    matches.sort(key=lambda item: (item["index"], -item["length"], str(item["candidate"])))
    return matches


def has_object_hint(candidate: str, third_category: str) -> bool:
    text = clean_text(candidate)
    if not text:
        return False
    if text == third_category:
        return True
    if contains_any(text, list(OBJECT_HINT_ENDINGS)):
        return True
    return False


def choose_candidate_from_matches(matches: list[dict[str, object]], manual_spu: str, third_category: str) -> tuple[str, str, bool]:
    if not matches:
        return "", "", False
    ordered_candidates = unique_nonempty([clean_text(item["candidate"]) for item in matches])
    matched_candidates = [candidate for candidate in ordered_candidates if has_object_hint(candidate, third_category)] or ordered_candidates
    if len(matched_candidates) == 1:
        candidate = matched_candidates[0]
        if has_object_hint(candidate, third_category):
            return candidate, f"标题直接命中初稿候选“{candidate}”。", False
        return candidate, f"标题只命中品牌型候选“{candidate}”，当前仍建议人工复核。", True
    if manual_spu and manual_spu in matched_candidates:
        return manual_spu, f"标题同时命中多个初稿候选，其中包含当前人工spu“{manual_spu}”，先沿用该候选。", False
    if third_category in matched_candidates:
        return third_category, f"标题同时命中多个初稿候选，其中包含三级类目本体“{third_category}”，先收口到该候选。", False
    top_candidate = matched_candidates[0]
    second_candidate = matched_candidates[1]
    top_norm = normalize_text(top_candidate)
    second_norm = normalize_text(second_candidate)
    if top_norm in second_norm or second_norm in top_norm:
        return top_candidate, f"标题同时命中相近候选“{top_candidate}”“{second_candidate}”，按搜索词顺序优先“{top_candidate}”。", False
    return top_candidate, f"标题同时命中多个初稿候选，按搜索词顺序优先候选“{top_candidate}”，但仍需人工复核。", True


def category_root_label(third_category: str) -> str:
    root = re.sub(r"[（(].*?[）)]", "", clean_text(third_category)).strip()
    return root


def strip_common_qualifiers(text: str) -> str:
    value = clean_text(text)
    changed = True
    while changed:
        changed = False
        for qualifier in COMMON_QUALIFIERS:
            if value.startswith(qualifier) and len(value) > len(qualifier):
                value = value[len(qualifier) :].strip()
                changed = True
    return value


def base_object_key(label: str) -> str:
    stripped = strip_common_qualifiers(label)
    return normalize_text(stripped or label)


def is_parent_child_pair(parent_label: str, child_label: str) -> bool:
    parent_norm = normalize_text(parent_label)
    child_norm = normalize_text(child_label)
    return bool(parent_norm and child_norm and parent_norm != child_norm and parent_norm in child_norm)


def strip_packaging_axis_prefix(label: str) -> str:
    value = clean_text(label)
    value = PACKAGING_CORE_PREFIX_PATTERN.sub("", value).strip()
    return value


def detect_packaging_bucket(signal_text: str) -> tuple[str, str]:
    text = clean_text(signal_text)
    if not text:
        return "", ""
    if contains_any(text, list(PACKAGING_BOX_TOKENS)):
        return "box", "标题/规格直接命中“整箱/箱装/一箱”等包装词。"
    for match in PACKAGING_COUNT_PATTERN.finditer(text):
        count = int(match.group(1))
        unit = match.group(2)
        if count > 1:
            return "box", f"标题/规格出现“{count}{unit}”多包装表达，按包装主轴归入整箱侧。"
        return "loose", f"标题/规格出现“{count}{unit}”单件表达，按包装主轴归入散装侧。"
    if contains_any(text, list(PACKAGING_LOOSE_TOKENS)):
        return "loose", "标题/规格命中“单盒/单袋/袋装”等散装侧包装词。"
    return "loose", "标题/规格未见整箱词，按默认单件/散装侧处理。"


def infer_manual_axis_override(
    signal_texts: list[str],
    category_terms: list[str],
    manual_candidates: list[str],
) -> dict[str, str]:
    text_samples = [clean_text(text) for text in signal_texts if clean_text(text)]
    search_terms = [clean_text(term) for term in category_terms if clean_text(term)]
    manuals = unique_nonempty(manual_candidates)

    packaging_manuals = [candidate for candidate in manuals if contains_any(candidate, list(PACKAGING_LOOSE_TOKENS) + list(PACKAGING_BOX_TOKENS))]
    if len(packaging_manuals) >= 2:
        core_counter: dict[str, int] = defaultdict(int)
        for candidate in packaging_manuals:
            core = strip_packaging_axis_prefix(candidate)
            if core:
                core_counter[core] += 1
        if core_counter:
            core, core_count = sorted(core_counter.items(), key=lambda item: (-item[1], -len(item[0]), item[0]))[0]
            if core_count >= 2:
                loose_manuals = [
                    candidate
                    for candidate in packaging_manuals
                    if contains_any(candidate, list(PACKAGING_LOOSE_TOKENS)) and strip_packaging_axis_prefix(candidate) == core
                ]
                box_term_exists = any(contains_any(term, list(PACKAGING_BOX_TOKENS)) for term in search_terms)
                box_like_rows = sum(1 for signal_text in text_samples if detect_packaging_bucket(signal_text)[0] == "box")
                if loose_manuals and box_term_exists and (box_like_rows > 0 or len(text_samples) <= 1):
                    return {
                        "axis": "packaging",
                        "core": core,
                        "reason": (
                            f"人工spu已体现“{ ' / '.join(unique_nonempty(loose_manuals[:2])) }”这类包装侧划分，"
                            "且北京搜索词存在“整箱/箱装/一箱”等表达，因此按包装主轴统一收口。"
                        ),
                    }

    for axis, prefixes, axis_name in [
        ("disposable", DISPOSABLE_PREFIXES, "一次性/非一次性"),
        ("audience", AUDIENCE_PREFIXES, "人群"),
        ("daynight", DAYNIGHT_PREFIXES, "日夜场景"),
    ]:
        axis_meta = detect_prefixed_axis(manuals, prefixes)
        if not axis_meta:
            continue
        core = clean_text(axis_meta.get("core"))
        prefix_text = clean_text(axis_meta.get("prefixes"))
        signal_hit = any(contains_any(text, list(prefixes)) for text in text_samples)
        term_hit = any(contains_any(term, list(prefixes)) for term in search_terms)
        if not core or not (signal_hit or term_hit):
            continue
        return {
            "axis": axis,
            "core": core,
            "reason": (
                f"人工spu已体现“{prefix_text} + {core}”的{axis_name}主轴，"
                "同时标题或北京搜索词中也出现相同划分线索，因此按该主轴统一标准化命名。"
            ),
        }
    return {}


def resolve_axis_standardized_label(
    signal_text: str,
    category_terms: list[str],
    manual_candidates: list[str],
) -> tuple[str, str]:
    manual_axis_override = infer_manual_axis_override([signal_text], category_terms, manual_candidates)
    axis = clean_text(manual_axis_override.get("axis"))
    if not axis:
        return "", ""
    core_label = manual_axis_override.get("core", "")
    if not core_label:
        return "", ""
    bucket, bucket_reason = detect_axis_bucket(axis, signal_text)
    if not bucket:
        return "", ""
    if axis == "packaging":
        final_label = f"整箱{core_label}" if bucket == "box" else f"散装{core_label}"
    else:
        final_label = f"{bucket}{core_label}"
    axis_reason = clean_text(manual_axis_override.get("reason"))
    bucket_desc = {
        "packaging": "整箱侧" if bucket == "box" else "散装侧",
        "disposable": bucket,
        "audience": bucket,
        "daynight": bucket,
    }.get(axis, bucket)
    extra_reason = (
        f"主轴收口：{axis_reason}"
        f" 当前商品按标题/规格判断为“{bucket_desc}”；{bucket_reason}"
        f" 为避免上下级、品牌词或修饰词与主轴混用，最终标准化收口为“{final_label}”。"
    )
    return final_label, extra_reason


def apply_category_level_cleanup(
    item_reviews: list[dict[str, object]],
    category_meta: dict[str, dict[str, object]],
    manual_candidates_by_category: dict[str, list[str]],
) -> list[dict[str, object]]:
    reviews_by_category: dict[str, list[dict[str, object]]] = defaultdict(list)
    for review in item_reviews:
        reviews_by_category[clean_text(review.get("三级分类"))].append(review)

    for category, reviews in reviews_by_category.items():
        labels = [clean_text(review.get("建议新spu")) for review in reviews if clean_text(review.get("建议新spu")) not in {"", "待复核"}]
        if not labels:
            continue

        category_terms = category_meta.get(category, {}).get("terms", [])
        search_total = int(category_meta.get(category, {}).get("search_total", 0) or 0)
        initial_candidates = derive_search_initial_candidates(category, category_terms) if category_terms else []
        root_label = category_root_label(category)
        canonical_label = root_label if root_label and root_label in initial_candidates else ""
        manual_axis_override = infer_manual_axis_override(
            [f"{clean_text(review.get('商品名称'))} {clean_text(review.get('规格'))}".strip() for review in reviews],
            category_terms,
            manual_candidates_by_category.get(category, []),
        )

        if manual_axis_override.get("axis"):
            for review in reviews:
                original_label = clean_text(review.get("建议新spu"))
                if original_label in {"", "待复核"}:
                    continue
                signal_text = f"{clean_text(review.get('商品名称'))} {clean_text(review.get('规格'))}".strip()
                final_label, extra_reason = resolve_axis_standardized_label(
                    signal_text,
                    category_terms,
                    manual_candidates_by_category.get(category, []),
                )
                if not final_label:
                    continue
                previous_reason = clean_text(review.get("判断依据基础"))
                review["建议新spu"] = final_label
                if clean_text(review.get("人工spu")) == final_label:
                    review["复核状态"] = "保留人工spu"
                elif not clean_text(review.get("人工spu")):
                    review["复核状态"] = "建议补标"
                else:
                    review["复核状态"] = "建议修改"
                review["判断依据基础"] = f"{previous_reason}；{extra_reason}" if previous_reason else extra_reason
                review["需要经营指标"] = True
                add_rule_hit(review, "R08_人工主轴学习与标准化命名")
            continue

        stats_by_label: dict[str, dict[str, float]] = defaultdict(lambda: {"sku": 0.0, "sales": 0.0, "trade": 0.0})
        total_sales = 0.0
        total_trade = 0.0
        for review in reviews:
            label = clean_text(review.get("建议新spu"))
            if label in {"", "待复核"}:
                continue
            sales = float(review.get("我方销量", 0.0) or 0.0)
            trade = float(review.get("交易额", 0.0) or 0.0)
            stats_by_label[label]["sku"] += 1
            stats_by_label[label]["sales"] += sales
            stats_by_label[label]["trade"] += trade
            total_sales += sales
            total_trade += trade

        merge_map: dict[str, str] = {}
        if canonical_label:
            for label in list(stats_by_label.keys()):
                if label == canonical_label:
                    continue
                same_object_cluster = base_object_key(label) == base_object_key(canonical_label)
                sales_share = (stats_by_label[label]["sales"] / total_sales) if total_sales else 0.0
                trade_share = (stats_by_label[label]["trade"] / total_trade) if total_trade else 0.0
                sku_count = stats_by_label[label]["sku"]
                search_signal = search_signal_for_label(label, category_terms, search_total)
                search_score = int(search_signal.get("score", 0) or 0)

                if is_parent_child_pair(label, canonical_label):
                    merge_map[label] = canonical_label
                    continue

                if same_object_cluster and sku_count < 5 and sales_share < 0.1 and trade_share < 0.1 and search_score <= 1:
                    merge_map[label] = canonical_label

        if not merge_map:
            continue

        for review in reviews:
            label = clean_text(review.get("建议新spu"))
            if label not in merge_map:
                continue
            merged_label = merge_map[label]
            previous_reason = clean_text(review.get("判断依据基础"))
            sales = float(review.get("我方销量", 0.0) or 0.0)
            trade = float(review.get("交易额", 0.0) or 0.0)
            sales_share = (stats_by_label[label]["sales"] / total_sales) if total_sales else 0.0
            trade_share = (stats_by_label[label]["trade"] / total_trade) if total_trade else 0.0
            sku_count = int(stats_by_label[label]["sku"])
            search_signal = search_signal_for_label(label, category_terms, search_total)

            extra_reason = (
                f"同层级收口：当前类目下“{label}”与“{merged_label}”存在上下级或小体量细分关系；"
                f"其中“{label}”SKU数={sku_count}，销量占比={sales_share:.1%}，交易额占比={trade_share:.1%}；"
                f"{clean_text(search_signal.get('reason'))}"
                f" 按不重不漏与小体量细分并回规则，最终并回“{merged_label}”。"
            )
            review["建议新spu"] = merged_label
            if clean_text(review.get("人工spu")) == merged_label:
                review["复核状态"] = "保留人工spu"
            elif not clean_text(review.get("人工spu")):
                review["复核状态"] = "建议补标"
            else:
                review["复核状态"] = "建议修改"
            review["判断依据基础"] = f"{previous_reason}；{extra_reason}" if previous_reason else extra_reason
            review["需要经营指标"] = True
            review["我方销量"] = sales
            review["交易额"] = trade
            add_rule_hit(review, "R06_父子去重与同层级收口")

    return item_reviews


def enforce_target_with_initial_candidates(
    target: str,
    initial_candidates: list[str],
    full_text: str,
) -> tuple[str, str]:
    if not target or target == "待复核" or not initial_candidates:
        return target, ""
    if target in initial_candidates:
        return target, ""

    target_norm = normalize_text(target)
    best_candidate = ""
    best_score = -1
    for candidate in initial_candidates:
        candidate_norm = normalize_text(candidate)
        score = 0
        if candidate_norm in target_norm or target_norm in candidate_norm:
            score += 5
        if base_object_key(candidate) == base_object_key(target):
            score += 4
        if any(keyword in full_text and keyword in candidate for keyword in ["一次性", "热可擦", "雨衣", "雨伞", "雨鞋套", "卫生巾", "护垫", "牙膏", "奶酪", "黄油", "杯子", "内裤", "中性笔"]):
            score += 2
        if score > best_score:
            best_score = score
            best_candidate = candidate

    if best_candidate and best_score >= 4:
        return best_candidate, f"标题命中对象“{target}”，但该对象不在搜索词初稿集合内，按最近可承接候选回退到“{best_candidate}”。"
    return "待复核", f"标题命中对象“{target}”，但该对象不在搜索词初稿集合内，且没有稳定可回退候选，建议待复核。"


def pick_exact_manual_candidate(full_text: str, third_category: str, manual_candidates: list[str], current_spu: str) -> str:
    full_norm = normalize_text(full_text)
    third_norm = normalize_text(third_category)
    current_norm = normalize_text(current_spu)
    matched: list[tuple[int, str]] = []
    for candidate in unique_nonempty(manual_candidates):
        candidate_text = clean_text(candidate)
        candidate_norm = normalize_text(candidate_text)
        if not candidate_norm or candidate_norm in {third_norm, current_norm}:
            continue
        if len(candidate_norm) < 2:
            continue
        if candidate_norm in full_norm:
            matched.append((len(candidate_norm), candidate_text))
    if not matched:
        return ""
    matched.sort(key=lambda item: (-item[0], item[1]))
    top_length = matched[0][0]
    top_items = unique_nonempty([item for length, item in matched if length == top_length])
    return top_items[0] if len(top_items) == 1 else ""


def detect_umbrella_spu(full_text: str) -> tuple[str, str]:
    if contains_any(full_text, ["雨鞋套", "防水鞋套", "防雨鞋套"]):
        if "一次性" in full_text or contains_any(full_text, ["卡片式", "独立包装"]):
            return "一次性雨鞋套", "标题命中“雨鞋套/防水鞋套”且带有“一次性/独立包装”特征，主商品对象判断为一次性雨鞋套。"
        return "非一次性雨鞋套", "标题命中“雨鞋套/防水鞋套”，未见一次性特征，主商品对象判断为非一次性雨鞋套。"
    if contains_any(full_text, ["防雨罩", "遮雨罩", "车罩"]):
        return "防雨罩", "标题命中“防雨罩/车罩”，主商品对象是罩类，不是伞或通用雨衣。"
    if "雨靴" in full_text:
        return "雨靴", "标题明确是雨靴，属于雨具类中的独立商品对象。"
    if "一次性" in full_text and contains_any(full_text, ["雨衣", "雨披"]):
        if contains_any(full_text, ["牛津布", "反光", "镜套", "双帽檐", "尺码", "可视窗", "电动车专用", "摩托车专用"]):
            return "待复核", "标题同时出现“一次性”和明显耐用品证据，按规则进入待复核。"
        return "一次性雨衣", "标题同时出现“一次性”和“雨衣/雨披”，且未见明确耐用品证据，按规则优先回到一次性雨衣。"
    if contains_any(full_text, ["电动车", "摩托车", "骑行", "分体", "套装"]) and contains_any(full_text, ["雨衣", "雨披", "雨裤"]):
        return "骑行/分体雨衣", "标题命中“电动车/骑行/分体/套装”等场景词，且商品主体为雨衣类套装，优先归入骑行/分体雨衣。"
    if "雨衣" in full_text:
        return "非一次性雨衣", "标题明确是雨衣，且未命中一次性或骑行分体特征；为避免与“一次性雨衣/骑行雨衣”父子同池，收口为非一次性雨衣。"
    if "雨裤" in full_text:
        if "一次性" in full_text:
            return "一次性雨裤", "标题命中“一次性+雨裤”，先按一次性场景独立识别为一次性雨裤。"
        return "雨裤", "标题明确是雨裤，主商品对象不是伞也不是普通雨衣。"
    if "雨披" in full_text and not contains_any(full_text, ["雨衣雨披", "雨衣/雨披"]):
        return "雨披", "标题明确出现“雨披”，主商品对象优先判断为雨披。"
    if contains_any(full_text, ["雨伞", "晴雨伞", "遮阳伞", "防晒伞", "折叠伞", "长柄伞", "黑胶伞", "胶囊伞", "太阳伞"]):
        return "雨伞", "标题命中“雨伞/晴雨伞/遮阳伞/防晒伞”等伞类词，主商品对象判断为雨伞。"
    return "", ""


def detect_sock_gender(full_text: str) -> str:
    if contains_any(full_text, ["男女同款", "男女通用", "中性", "通用"]):
        return "通用"
    if contains_any(full_text, ["女士", "女款", "女袜", "女童", "女生", "女"]) or contains_any(full_text, ["jk", "堆堆袜", "过膝袜", "长筒袜女"]):
        return "女"
    if contains_any(full_text, ["男士", "男款", "男袜", "男童", "男生", "男"]) or contains_any(full_text, ["篮球袜", "商务男袜"]):
        return "男"
    return "通用"


def detect_sock_length(full_text: str) -> str:
    if contains_any(full_text, ["船袜", "短袜", "浅口", "隐形袜", "低帮", "低筒", "短筒"]):
        return "短"
    if contains_any(full_text, ["长筒", "高筒", "过膝", "及膝", "膝上"]):
        return "长"
    if contains_any(full_text, ["中筒", "中帮"]):
        return "中"
    return ""


def detect_sock_spu(full_text: str) -> tuple[str, str]:
    if contains_any(full_text, ["瑜伽袜", "普拉提袜", "蹦床袜", "地板袜", "防滑袜"]):
        return "瑜伽/普拉提袜", "标题命中“瑜伽/普拉提/蹦床/地板防滑”等功能词，属于独立使用场景袜。"
    if "一次性袜" in full_text:
        return "一次性袜子", "标题明确是一次性袜子，按一次性场景优先单独识别。"
    if contains_any(full_text, ["舞蹈袜", "练功袜", "连裤袜"]) and contains_any(full_text, ["儿童", "女童", "宝宝"]):
        return "儿童舞蹈袜裤", "标题命中“儿童/女童”与“舞蹈袜/连裤袜”，主商品对象属于儿童功能袜裤。"
    gender = detect_sock_gender(full_text)
    length = detect_sock_length(full_text)
    if not length and contains_any(full_text, ["袜子", "袜"]):
        length = "中"
    if not length:
        return "", ""
    if length == "短":
        mapping = {"男": "男士船袜/短袜", "女": "女士船袜/短袜", "通用": "通用船袜/短袜"}
        return mapping[gender], f"标题命中短袜/船袜特征，且人群判断为{gender}，建议归入同层级短袜SPU。"
    if length == "长":
        mapping = {"男": "男士长筒袜", "女": "女士长筒袜", "通用": "通用长筒袜"}
        return mapping[gender], f"标题命中长筒/过膝特征，且人群判断为{gender}，建议归入同层级长筒袜SPU。"
    mapping = {"男": "男士中筒袜", "女": "女士中筒袜", "通用": "通用中筒袜"}
    return mapping[gender], f"标题命中中筒或普通袜子特征，且人群判断为{gender}，建议归入同层级中筒袜SPU。"


def detect_sanitary_spu(full_text: str, spec_text: str) -> tuple[str, str]:
    signal_text = f"{spec_text} {full_text}".strip()
    if contains_any(signal_text, ["组合装", "日夜组合", "日夜两用"]):
        return "待复核", "标题出现“组合装/日夜两用”等混合表达，无法仅靠机器稳定落到单一最终SPU。"
    if contains_any(signal_text, ["安睡裤", "安心裤", "裤型卫生巾", "晚安裤"]):
        return "安睡裤/安心裤", "标题明确是安睡裤/安心裤，主商品对象不是普通片装卫生巾。"
    if contains_any(spec_text, ["护垫", "迷你巾"]) or contains_any(spec_text, ["150mm", "155mm", "180mm", "190mm"]):
        return "护垫/迷你卫生巾", "标题命中“护垫/迷你巾/190mm”等信号，主商品对象判断为护垫或迷你卫生巾。"
    if contains_any(spec_text, ["夜用", "超熟睡", "夜安"]) or contains_any(spec_text, ["350mm", "360mm", "410mm", "420mm", "430mm", "480mm"]):
        return "夜用卫生巾", "标题命中“夜用/超熟睡/420mm”等夜用信号，主商品对象判断为夜用卫生巾。"
    if contains_any(spec_text, ["日用"]) or contains_any(spec_text, ["240mm", "245mm", "250mm", "260mm"]):
        return "日用卫生巾", "标题命中“日用/240-290mm”等日用信号，主商品对象判断为日用卫生巾。"
    if contains_any(signal_text, ["护垫", "迷你巾"]) or contains_any(signal_text, ["150mm", "155mm", "180mm", "190mm"]):
        return "护垫/迷你卫生巾", "标题命中“护垫/迷你巾/190mm”等信号，主商品对象判断为护垫或迷你卫生巾。"
    if contains_any(signal_text, ["夜用", "超熟睡", "夜安", "加长夜用", "超长夜用"]) or contains_any(signal_text, ["350mm", "360mm", "410mm", "420mm", "430mm", "480mm"]):
        return "夜用卫生巾", "标题命中“夜用/超熟睡/420mm”等夜用信号，主商品对象判断为夜用卫生巾。"
    if contains_any(signal_text, ["日用"]) or contains_any(signal_text, ["240mm", "245mm", "250mm", "260mm"]):
        return "日用卫生巾", "标题命中“日用/240-290mm”等日用信号，主商品对象判断为日用卫生巾。"
    if "卫生巾" in full_text:
        return "", "标题只体现到泛化“卫生巾”，未能稳定区分日用/夜用/护垫。"
    return "", ""


def detect_disposable_underwear_spu(full_text: str) -> tuple[str, str]:
    if "一次性内裤" not in full_text:
        return "", ""
    if contains_any(full_text, ["儿童", "宝宝", "婴儿", "男童", "女童"]):
        return "儿童一次性内裤", "标题命中“儿童/宝宝/婴儿”等人群词，主商品对象判断为儿童一次性内裤。"
    if contains_any(full_text, ["男士", "男款", "平角", "桑拿男裤", "男"]):
        return "男士一次性内裤", "标题命中“男士/平角”等人群词，主商品对象判断为男士一次性内裤。"
    if contains_any(full_text, ["女士", "女款", "孕妇", "产妇", "月子", "经期", "女"]):
        return "女士一次性内裤", "标题命中“女士/孕妇/月子”等人群词，主商品对象判断为女士一次性内裤。"
    return "待复核", "标题虽为一次性内裤，但人群不够明确，按规则不硬填。"


def detect_disposable_cup_spu(full_text: str, category_text: str) -> tuple[str, str]:
    if contains_any(category_text, ["杯", "餐具"]) and contains_any(full_text, ["纸杯", "塑杯", "航空杯", "一次性水杯", "一次性杯子", "一次性塑料杯"]):
        if not contains_any(full_text, ["玻璃杯", "陶瓷杯", "马克杯", "保温杯"]):
            return "一次性杯子", "标题命中纸杯/塑杯/航空杯等词，主商品对象为一次性杯具。"
    return "", ""


def detect_toothpaste_spu(full_text: str, category_text: str, initial_candidates: list[str]) -> tuple[str, str]:
    if "牙膏" in full_text and ("牙" in category_text or any("牙膏" in candidate for candidate in initial_candidates)):
        return "牙膏", "标题明确是牙膏，可直接落到牙膏。"
    return "", ""


def detect_middle_pen_spu(full_text: str) -> tuple[str, str]:
    if contains_any(full_text, ["秀丽笔", "纤秀笔", "软头钢笔式毛笔", "练字笔"]):
        return "秀丽笔", "标题命中“秀丽笔/纤秀笔/练字笔”等词，主商品对象已不是普通中性笔。"
    if contains_any(full_text, ["热可擦", "可擦笔", "热敏擦", "可擦中性笔"]):
        return "热可擦笔", "标题命中“可擦/热可擦/热敏擦”等词，使用场景独立，保留为热可擦笔。"
    if "走珠笔" in full_text:
        return "走珠笔", "标题直接以“走珠笔”为主商品对象，建议保留走珠笔这一独立对象。"
    if contains_any(full_text, ["中性笔", "签字笔", "按动笔", "按动中性笔", "子弹头", "全针管", "直液式", "水笔", "刷题笔", "碳素笔"]):
        return "中性笔", "标题虽包含“刷题笔/碳素笔”等卖点或墨水描述，但主商品对象仍是中性笔，建议并回中性笔。"
    return "", ""


def detect_dairy_spu(full_text: str, category_text: str, initial_candidates: list[str]) -> tuple[str, str]:
    dairy_context = contains_any(full_text, ["牛奶", "纯奶", "奶酪", "芝士", "黄油", "奶油", "调制乳"]) or any(contains_any(candidate, ["牛奶", "奶酪", "芝士", "黄油", "奶油", "调制乳"]) for candidate in initial_candidates)
    if not dairy_context and "奶" not in category_text:
        return "", ""
    if contains_any(full_text, ["纯牛奶", "纯奶", "水牛奶", "有机纯牛奶", "脱脂牛奶", "低脂牛奶"]):
        return "纯牛奶", "标题核心商品对象是纯牛奶，规格和整箱/单盒信息不改变SPU主对象。"
    if contains_any(full_text, ["复原乳", "旺仔", "调制乳"]):
        return "调制乳", "标题命中“复原乳/调制乳”等词，主商品对象更接近调制乳。"
    if contains_any(full_text, ["早餐奶", "高钙牛奶", "巧克力牛奶", "可可牛奶", "草莓牛奶", "甜牛奶", "风味奶", "舒化", "无乳糖牛奶"]):
        return "风味奶", "标题命中“早餐奶/高钙牛奶/风味牛奶/舒化”等词，主商品对象建议收口为风味奶。"
    if "奶酪棒" in full_text:
        return "奶酪棒", "标题明确是奶酪棒，属于独立奶酪对象。"
    if "芝士片" in full_text:
        return "芝士片", "标题明确是芝士片，建议直接落为芝士片。"
    if contains_any(full_text, ["奶酪", "芝士", "酸奶疙瘩", "乳酪"]):
        return "奶酪", "标题主商品对象仍为奶酪/芝士类，建议收口为奶酪。"
    if "黄油" in full_text:
        return "黄油", "标题明确是黄油，建议直接落为黄油。"
    if "淡奶油" in full_text:
        return "淡奶油", "标题明确是淡奶油，主商品对象不是泛化奶油。"
    if contains_any(full_text, ["喷射奶油", "奶油喷射"]):
        return "喷射奶油", "标题明确是喷射奶油，属于独立奶油对象。"
    return "", ""


def load_confirmed_own_spu_maps() -> tuple[dict[str, str], dict[str, str]]:
    if not CONFIRMED_OWN_SOURCE_PATH.exists():
        return {}, {}

    workbook = pd.read_excel(CONFIRMED_OWN_SOURCE_PATH, sheet_name=None)
    item_map: dict[str, str] = {}
    group_map: dict[str, str] = {}

    item_df = workbook.get("我方商品")
    if item_df is not None:
        item_df = item_df.copy()
        item_df.columns = [clean_text(column) for column in item_df.columns]
        for _, row in item_df.iterrows():
            code = normalize_code(row.get("商品编码"))
            confirmed_spu = clean_text(row.get("新SPU")) or clean_text(row.get("品类确认SPU"))
            if code and confirmed_spu and not is_dirty_manual_spu(confirmed_spu):
                item_map[code] = confirmed_spu

    group_df = workbook.get("我方商品组")
    if group_df is not None:
        group_df = group_df.copy()
        group_df.columns = [clean_text(column) for column in group_df.columns]
        for _, row in group_df.iterrows():
            code = normalize_code(row.get("商品组编码"))
            confirmed_spu = clean_text(row.get("SPU标签"))
            if code and confirmed_spu and not is_dirty_manual_spu(confirmed_spu):
                group_map[code] = confirmed_spu

    return item_map, group_map


def detect_prompt_semantic_target(
    full_text: str,
    spec_text: str,
    category_text: str,
    initial_candidates: list[str],
) -> tuple[str, str, str]:
    candidate_text = " ".join(initial_candidates)

    if contains_any(full_text + candidate_text, ["雨伞", "雨衣", "雨披", "雨鞋套", "雨靴", "防雨罩", "车罩"]):
        target, reason = detect_umbrella_spu(full_text)
        if target:
            return target, reason, "R12_雨具信号规则"

    if contains_any(full_text + candidate_text, ["中性笔", "签字笔", "走珠笔", "可擦笔", "秀丽笔", "按动笔", "水笔"]):
        target, reason = detect_middle_pen_spu(full_text)
        if target:
            return target, reason, "R13_笔类信号规则"

    if contains_any(full_text + spec_text + candidate_text, ["卫生巾", "护垫", "安睡裤", "安心裤", "迷你巾", "夜用", "日用"]):
        target, reason = detect_sanitary_spu(full_text, spec_text)
        if target:
            return target, reason, "R14_卫生护理信号规则"

    target, reason = detect_toothpaste_spu(full_text, category_text, initial_candidates)
    if target:
        return target, reason, "R15_牙膏信号规则"

    target, reason = detect_dairy_spu(full_text, category_text, initial_candidates)
    if target:
        return target, reason, "R16_乳品信号规则"

    if contains_any(full_text + category_text + candidate_text, ["纸杯", "塑杯", "航空杯", "一次性水杯", "一次性杯子", "一次性塑料杯", "杯子"]):
        target, reason = detect_disposable_cup_spu(full_text, category_text)
        if target:
            return target, reason, "R11_杯类信号规则"

    if "一次性内裤" in full_text or "一次性内裤" in candidate_text:
        target, reason = detect_disposable_underwear_spu(full_text)
        if target:
            return target, reason, "R10_人群信号规则"

    if contains_any(full_text + candidate_text, ["袜子", "船袜", "长筒袜", "中筒袜", "瑜伽袜", "防滑袜", "一次性袜"]):
        target, reason = detect_sock_spu(full_text)
        if target:
            return target, reason, "R17_袜类信号规则"

    return "", "", ""


def map_semantic_target_to_candidates(
    target: str,
    initial_candidates: list[str],
    manual_spu: str,
    full_text: str,
    has_search_terms: bool,
) -> tuple[str, str]:
    if not target:
        return "", ""
    if not has_search_terms:
        return target, ""

    enforced_target, enforced_reason = enforce_target_with_initial_candidates(target, initial_candidates, full_text)
    if enforced_target != target or enforced_reason:
        return enforced_target, enforced_reason
    if target in initial_candidates:
        return target, ""

    parent_candidates = [candidate for candidate in initial_candidates if normalize_text(candidate) in normalize_text(target)]
    if parent_candidates:
        parent_candidates.sort(key=lambda value: (-len(normalize_text(value)), value))
        candidate = parent_candidates[0]
        return candidate, f"语义规则识别出“{target}”，但该词不在搜索词初稿集合内，按最近可承接父级回退到“{candidate}”。"

    child_candidates = [candidate for candidate in initial_candidates if normalize_text(target) in normalize_text(candidate)]
    if child_candidates:
        child_candidates.sort(key=lambda value: (len(normalize_text(value)), value))
        candidate = child_candidates[0]
        return candidate, f"语义规则识别出“{target}”，搜索词初稿集合中存在更细同对象候选“{candidate}”，按初稿集合约束回到该候选。"

    if manual_spu and manual_spu in initial_candidates:
        return manual_spu, f"语义规则识别出“{target}”，但该词不在搜索词初稿集合内；当前人工spu“{manual_spu}”位于初稿集合内，先回退到人工候选。"

    return "待复核", f"语义规则识别出“{target}”，但该词不在搜索词初稿集合内；按不硬造新SPU规则，建议待复核。"


def build_item_review(
    row: pd.Series,
    category_meta: dict[str, object],
    manual_candidates: list[str],
    confirmed_item_spu_by_code: dict[str, str],
) -> dict[str, object]:
    item_code = normalize_code(row.get("商品编码"))
    third_category = clean_text(row.get("三级分类"))
    manual_spu = clean_text(row.get("人工spu"))
    product_name = clean_text(row.get("商品名称"))
    spec = clean_text(row.get("规格"))
    full_text = f"{product_name} {spec}".strip()
    category_text = " ".join(
        [
            clean_text(row.get("一级分类")),
            clean_text(row.get("二级分类")),
            third_category,
        ]
    )
    row_terms = split_terms(row.get("北京搜索词"))
    category_terms = category_meta.get("terms", [])
    cleaned_manual_candidates = clean_manual_candidate_pool(manual_candidates)
    has_search_terms = bool(category_terms)
    initial_candidates = derive_search_initial_candidates(third_category, category_terms) if has_search_terms else cleaned_manual_candidates
    search_total = int(category_meta.get("search_total", 0) or 0)
    search_preview = preview_terms(row_terms, category_terms)

    target = ""
    review_candidate = ""
    object_reason = ""
    metric_needed = False
    rule_hits: list[str] = []

    confirmed_spu = clean_text(confirmed_item_spu_by_code.get(item_code))
    if confirmed_spu:
        rule_hits.append("R01_已确认SPU直接继承")
        reason_parts = [
            f"人工spu={manual_spu or '空值'}",
            f"商品编码={item_code} 在已确认商品池中命中确认SPU“{confirmed_spu}”，按规则直接继承，不再做机器修正。",
            f"三级类目={third_category}，建议标签保持在该类目边界内，不跨类目套用SPU。",
        ]
        if search_preview:
            reason_parts.append(f"北京搜索词参考：{search_preview}；搜索需求总量={search_total}。")
        return {
            "商品编码": item_code,
            "三级分类": third_category,
            "人工spu": manual_spu,
            "建议新spu": confirmed_spu,
            "复核状态": "保留人工spu" if manual_spu == confirmed_spu else ("建议补标" if not manual_spu else "建议修改"),
            "判断依据基础": "；".join(reason_parts),
            "需要经营指标": True,
            "我方销量": to_float(row.get("我方销量")),
            "交易额": to_float(row.get("交易额")),
            "商品名称": product_name,
            "规格": spec,
            "规则命中": rule_hits,
        }

    if has_search_terms:
        rule_hits.append("R02_搜索词初稿优先")
    else:
        rule_hits.append("R03_人工SPU池回退")

    if manual_spu and is_dirty_manual_spu(manual_spu):
        object_reason = f"当前人工spu“{manual_spu}”属于明显异常词，不能直接作为初稿候选。"
        rule_hits.append("R04_脏人工SPU清洗")

    semantic_target, semantic_reason, semantic_rule = detect_prompt_semantic_target(full_text, spec, category_text, initial_candidates)
    if semantic_target:
        mapped_target, mapping_reason = map_semantic_target_to_candidates(
            target=semantic_target,
            initial_candidates=initial_candidates,
            manual_spu=manual_spu,
            full_text=full_text,
            has_search_terms=has_search_terms,
        )
        if semantic_rule:
            rule_hits.append(semantic_rule)
        if mapped_target == "待复核":
            review_candidate = manual_spu if manual_spu and manual_spu in initial_candidates else semantic_target
            object_reason = "；".join([part for part in [semantic_reason, mapping_reason] if part])
        elif mapped_target:
            target = mapped_target
            object_reason = "；".join([part for part in [semantic_reason, mapping_reason] if part])

    if not target and not review_candidate:
        matched_candidates = match_candidates_in_text(full_text, initial_candidates)
        chosen_candidate, match_reason, needs_review = choose_candidate_from_matches(matched_candidates, manual_spu, third_category)
        if chosen_candidate:
            if needs_review:
                review_candidate = chosen_candidate
            else:
                target = chosen_candidate
            object_reason = match_reason
        elif has_search_terms:
            if manual_spu and manual_spu in initial_candidates:
                review_candidate = manual_spu
                object_reason = f"该三级类目北京搜索词非空，但标题未直接命中唯一候选；当前人工spu“{manual_spu}”位于搜索词初稿集合内，先作为待复核候选。"
            else:
                object_reason = "该三级类目北京搜索词非空，但标题未能直接命中唯一搜索词候选。"
        else:
            if manual_spu and manual_spu in cleaned_manual_candidates:
                target = manual_spu
                object_reason = f"该三级类目北京搜索词为空，且当前人工spu“{manual_spu}”通过清洗校验，先作为初稿候选保留。"
            elif matched_candidates:
                target = chosen_candidate
                object_reason = match_reason
            else:
                object_reason = "该三级类目北京搜索词为空，且清洗后的人工spu候选也未能支持唯一判断。"

    status = "保留人工spu"
    suggested_spu = manual_spu
    changed = False

    if target:
        suggested_spu = target
        if not manual_spu:
            status = "建议补标"
        elif target != manual_spu:
            status = "建议修改"
            changed = True
        else:
            status = "保留人工spu"
    elif review_candidate:
        suggested_spu = review_candidate
        status = "待复核"
        changed = manual_spu != review_candidate
        rule_hits.append("R05_候选型待复核输出")
    elif not manual_spu:
        if target:
            suggested_spu = target
            status = "建议补标"
        else:
            suggested_spu = "待复核"
            status = "待复核"
            changed = False
            rule_hits.append("R09_低置信度待复核保护")
    else:
        suggested_spu = "待复核"
        status = "待复核"
        changed = manual_spu != "待复核"
        rule_hits.append("R09_低置信度待复核保护")

    reason_parts: list[str] = []
    reason_parts.append(f"人工spu={manual_spu or '空值'}")
    if object_reason:
        reason_parts.append(object_reason)
    else:
        keep_target = suggested_spu if suggested_spu != "待复核" else (manual_spu or third_category or "当前类目")
        reason_parts.append(f"完整阅读商品名称和规格后，主商品对象仍判断为{keep_target}。")
    if third_category:
        reason_parts.append(f"三级类目={third_category}，建议标签保持在该类目边界内，不跨类目套用SPU。")
    if search_preview:
        reason_parts.append(f"北京搜索词参考：{search_preview}；搜索需求总量={search_total}。")
    elif search_total:
        reason_parts.append(f"该三级类目北京搜索需求总量={search_total}，但当前行未提供可直接命中的高搜词。")
    if initial_candidates:
        source_label = "搜索词初稿集合" if has_search_terms else "清洗后人工spu初稿集合"
        reason_parts.append(f"{source_label}={ ' / '.join(initial_candidates) }。")
    elif has_search_terms:
        reason_parts.append("该三级类目虽有北京搜索词，但当前未能提取出可用的初稿候选。")
    else:
        reason_parts.append("该三级类目北京搜索词为空，且清洗后人工spu初稿集合为空。")

    if status == "保留人工spu":
        reason_parts.append("当前证据支持继续保留人工spu。")
    elif status == "建议修改":
        reason_parts.append(f"人工spu与按规则复核后的主商品对象不完全一致，因此建议新spu={suggested_spu}。")
    elif status == "建议补标":
        reason_parts.append(f"人工spu为空，但当前证据足以支持补为{suggested_spu}。")
    else:
        if suggested_spu and suggested_spu != "待复核":
            reason_parts.append(f"当前证据不足以直接定为最终SPU，但已收敛到候选“{suggested_spu}”，建议人工复核。")
        else:
            reason_parts.append("当前证据不足以稳定落到单一最终SPU，建议人工复核。")

    return {
        "商品编码": item_code,
        "三级分类": third_category,
        "人工spu": manual_spu,
        "建议新spu": suggested_spu,
        "复核状态": status,
        "判断依据基础": "；".join(reason_parts),
        "需要经营指标": metric_needed or changed or suggested_spu not in {"", "待复核"},
        "我方销量": to_float(row.get("我方销量")),
        "交易额": to_float(row.get("交易额")),
        "商品名称": product_name,
        "规格": spec,
        "规则命中": unique_keep_order(rule_hits),
    }


def append_metric_reason(
    base_reason: str,
    suggestion: str,
    third_category: str,
    review_state: str,
    stats_by_category: dict[str, dict[str, dict[str, float]]],
    totals_by_category: dict[str, dict[str, float]],
    category_meta: dict[str, dict[str, object]],
) -> str:
    if suggestion in {"", "待复核"}:
        return base_reason
    category_totals = totals_by_category.get(third_category, {})
    label_stats = stats_by_category.get(third_category, {}).get(suggestion, {})
    if not label_stats:
        return base_reason
    total_sales = category_totals.get("销量", 0.0)
    total_trade = category_totals.get("交易额", 0.0)
    sales_share = (label_stats.get("销量", 0.0) / total_sales) if total_sales else 0.0
    trade_share = (label_stats.get("交易额", 0.0) / total_trade) if total_trade else 0.0
    category_terms = category_meta.get(third_category, {}).get("terms", [])
    search_total = int(category_meta.get(third_category, {}).get("search_total", 0) or 0)
    search_signal = search_signal_for_label(suggestion, category_terms, search_total)
    metric_text = f"按本次整表复核结果，在三级类目“{third_category}”下，该建议新spu对应销量占比={sales_share:.1%}，交易额占比={trade_share:.1%}。"
    search_text = clean_text(search_signal.get("reason"))
    if review_state == "待复核":
        tail = "经营权重可作为复核参考，但当前仍建议人工确认。"
    elif sales_share >= 0.1 or trade_share >= 0.1 or int(search_signal.get("score", 0) or 0) >= 2:
        tail = "该细分已有明显经营承接价值，建议保留为独立SPU。"
    else:
        tail = "该细分经营占比和搜索信号都不强，若同时属于同对象小体量细分，可优先并回更稳定主轴。"
    return f"{base_reason}；{metric_text}{search_text}{tail}"


def build_group_review(
    row: pd.Series,
    item_reviews_by_code: dict[str, dict[str, object]],
    category_meta: dict[str, dict[str, object]],
    manual_candidates_by_category: dict[str, list[str]],
    confirmed_group_spu_by_code: dict[str, str],
) -> dict[str, str]:
    manual_spu = clean_text(row.get("人工spu"))
    group_code = clean_text(row.get("商品组编码"))
    third_category = clean_text(row.get("三级分类"))
    is_multi_spec = clean_text(row.get("是否多规格"))
    if not is_multi_spec:
        group_type = clean_text(row.get("商品组类型"))
        multi_type = clean_text(row.get("多规格商品类型"))
        sku_count = int(to_float(row.get("SKU数")))
        is_multi_spec = "是" if ("多规格" in group_type or "多规格" in multi_type or sku_count > 1) else "否"
    codes = split_code_list(row.get("商品编码清单"))
    members = [item_reviews_by_code[code] for code in codes if code in item_reviews_by_code]
    anchor_name = clean_text(row.get("锚定商品名称"))
    anchor_spec = clean_text(row.get("组内规格清单"))
    rule_hits: list[str] = []

    confirmed_group_spu = clean_text(confirmed_group_spu_by_code.get(normalize_code(group_code)))
    if confirmed_group_spu:
        rule_hits.append("G01_商品组确认SPU直接继承")
        return {
            "商品组编码": group_code,
            "建议新spu": confirmed_group_spu,
            "新spu判断依据": f"人工spu={manual_spu or '空值'}；商品组编码={group_code} 在已确认商品组池中命中确认SPU“{confirmed_group_spu}”，按规则直接继承，不再做机器修正。",
            "复核状态": "保留人工spu" if manual_spu == confirmed_group_spu else ("建议补标" if not manual_spu else "建议修改"),
            "规则命中": rule_hits,
        }

    def fallback_from_anchor() -> tuple[str, str]:
        synthetic_row = pd.Series(
            {
                "三级分类": third_category,
                "一级分类": clean_text(row.get("一级分类")),
                "二级分类": clean_text(row.get("二级分类")),
                "商品名称": anchor_name,
                "规格": anchor_spec,
                "人工spu": manual_spu,
                "北京搜索词": clean_text(row.get("北京搜索词")),
                "我方销量": clean_text(row.get("我方销量")),
                "交易额": clean_text(row.get("交易额")),
                "商品编码": clean_text(row.get("锚定商品编码")),
            }
        )
        review = build_item_review(
            synthetic_row,
            category_meta.get(third_category, {}),
            manual_candidates_by_category.get(third_category, []),
            {},
        )
        signal_text = f"{anchor_name} {anchor_spec}".strip()
        axis_label, axis_reason = resolve_axis_standardized_label(
            signal_text,
            category_meta.get(third_category, {}).get("terms", []),
            manual_candidates_by_category.get(third_category, []),
        )
        if axis_label:
            review["建议新spu"] = axis_label
            if manual_spu == axis_label:
                review["复核状态"] = "保留人工spu"
            elif not manual_spu:
                review["复核状态"] = "建议补标"
            else:
                review["复核状态"] = "建议修改"
            base_reason = clean_text(review.get("判断依据基础"))
            review["判断依据基础"] = f"{base_reason}；{axis_reason}" if base_reason else axis_reason
        return (
            clean_text(review.get("建议新spu")),
            clean_text(review.get("判断依据基础")),
            clean_text(review.get("复核状态")),
        )

    if not members:
        if is_multi_spec == "是":
            rule_hits.append("G04_多规格商品组冲突待复核")
            reason = f"人工spu={manual_spu or '空值'}；当前商品组标记为多规格，但未找到可关联的组内商品编码明细；按规则不能仅凭锚定品单独决定商品组SPU，建议人工复核。"
            return {"商品组编码": group_code, "建议新spu": manual_spu or "待复核", "新spu判断依据": reason, "复核状态": "待复核", "规则命中": rule_hits}
        fallback_suggestion, fallback_reason, fallback_status = fallback_from_anchor()
        if fallback_suggestion and fallback_suggestion != "待复核":
            rule_hits.append("G02_单规格商品组继承商品SPU")
            reason = (
                f"人工spu={manual_spu or '空值'}；组内编码未能稳定关联到商品池成员，且当前商品组非多规格；"
                f"读取锚定商品={anchor_name or '空值'} 作为单规格代理；{fallback_reason}；因此商品组建议新spu={fallback_suggestion}。"
            )
            return {"商品组编码": group_code, "建议新spu": fallback_suggestion, "新spu判断依据": reason, "复核状态": fallback_status or "待复核", "规则命中": rule_hits}
        suggestion = manual_spu or "待复核"
        reason = f"人工spu={manual_spu or '空值'}；未找到可关联的组内商品编码明细，且锚定商品也不足以稳定判断；建议人工复核。"
        rule_hits.append("G05_商品组待复核保护")
        return {"商品组编码": group_code, "建议新spu": suggestion if manual_spu else "待复核", "新spu判断依据": reason, "复核状态": "待复核", "规则命中": rule_hits}

    label_stats: dict[str, dict[str, float]] = defaultdict(lambda: {"商品数": 0.0, "销量": 0.0, "交易额": 0.0})
    member_statuses: list[str] = []
    for member in members:
        label = clean_text(member.get("建议新spu"))
        member_statuses.append(clean_text(member.get("复核状态")))
        label_stats[label]["商品数"] += 1
        label_stats[label]["销量"] += float(member.get("我方销量", 0.0) or 0.0)
        label_stats[label]["交易额"] += float(member.get("交易额", 0.0) or 0.0)

    labels = [label for label in label_stats.keys() if label]
    total_count = sum(value["商品数"] for value in label_stats.values()) or 0.0
    total_sales = sum(value["销量"] for value in label_stats.values()) or 0.0
    total_trade = sum(value["交易额"] for value in label_stats.values()) or 0.0

    if len(labels) == 1:
        label = labels[0]
        if label == "待复核":
            rule_hits.append("G05_商品组待复核保护")
            reason = f"人工spu={manual_spu or '空值'}；组内商品编码数={int(total_count)}；组内成员结果均为待复核，当前不强行合并商品组SPU，建议人工复核。"
            return {"商品组编码": group_code, "建议新spu": manual_spu or "待复核", "新spu判断依据": reason, "复核状态": "待复核", "规则命中": rule_hits}
        suggestion = label
        review_status = "待复核" if "待复核" in member_statuses else "保留人工spu"
        rule_hits.append("G02_单规格商品组继承商品SPU" if is_multi_spec != "是" else "G03_多规格组内一致继承")
        reason = (
            f"人工spu={manual_spu or '空值'}；组内商品编码数={int(total_count)}；"
            f"组内成员复核结果一致，均为“{label}”；"
            f"锚定商品={anchor_name or '空值'}；因此商品组建议新spu={label}。"
        )
        if review_status == "待复核" and suggestion != "待复核":
            reason = f"{reason}；当前该候选仍建议人工复核。"
        return {"商品组编码": group_code, "建议新spu": suggestion, "新spu判断依据": reason, "复核状态": review_status, "规则命中": rule_hits}

    ranked = sorted(
        label_stats.items(),
        key=lambda item: (-item[1]["交易额"], -item[1]["销量"], -item[1]["商品数"], item[0]),
    )
    dist_text = "；".join(
        [
            f"{label}(商品数={int(stats['商品数'])},销量={stats['销量']:.0f},交易额={stats['交易额']:.2f})"
            for label, stats in ranked[:6]
        ]
    )

    suggestion = manual_spu if manual_spu else "待复核"
    reason = (
        f"人工spu={manual_spu or '空值'}；组内商品编码数={int(total_count)}；"
        f"成员建议新spu分布为：{dist_text}；"
        "组内成员SPU不一致；按规则不强行合并，建议人工复核。"
    )
    rule_hits.append("G04_多规格商品组冲突待复核" if is_multi_spec == "是" else "G05_商品组待复核保护")
    return {"商品组编码": group_code, "建议新spu": suggestion, "新spu判断依据": reason, "复核状态": "待复核", "规则命中": rule_hits}


def build_rule_coverage_rows(
    item_reviews: list[dict[str, object]],
    group_reviews: list[dict[str, str]],
    categories_present: list[str],
    category_meta: dict[str, dict[str, object]],
    manual_candidates_by_category: dict[str, list[str]],
    confirmed_item_spu_by_code: dict[str, str],
    confirmed_group_spu_by_code: dict[str, str],
) -> list[dict[str, object]]:
    rule_meta = [
        ("R01_已确认SPU直接继承", "商品", "已接入", "外部确认商品编码命中"),
        ("R02_搜索词初稿优先", "商品", "已接入", "三级类目存在北京搜索词"),
        ("R03_人工SPU池回退", "商品", "已接入", "三级类目北京搜索词为空"),
        ("R04_脏人工SPU清洗", "商品", "已接入", "人工spu出现脏候选"),
        ("R05_候选型待复核输出", "商品", "已接入", "能收敛候选但证据不足"),
        ("R06_父子去重与同层级收口", "商品", "已接入", "同三级类目出现父子同池或小体量细分并回"),
        ("R07_经营指标复核", "商品", "已接入", "建议新spu非空且可计算销量/交易额占比，并纳入搜索信号共同复核"),
        ("R08_人工主轴学习与标准化命名", "商品", "已接入", "人工spu呈现稳定主轴且标题/搜索词可识别该主轴"),
        ("R09_低置信度待复核保护", "商品", "已接入", "无法稳定落单一最终SPU"),
        ("R10_人群信号规则", "商品", "已接入", "标题或候选命中一次性内裤等强人群信号"),
        ("R11_杯类信号规则", "商品", "已接入", "标题或候选命中纸杯/塑杯/航空杯等杯类信号"),
        ("R12_雨具信号规则", "商品", "已接入", "标题或候选命中雨伞/雨衣/雨鞋套/雨靴等雨具信号"),
        ("R13_笔类信号规则", "商品", "已接入", "标题或候选命中中性笔/走珠笔/可擦笔等笔类信号"),
        ("R14_卫生护理信号规则", "商品", "已接入", "标题或候选命中卫生巾/护垫/安睡裤等卫生护理信号"),
        ("R15_牙膏信号规则", "商品", "已接入", "标题或候选命中牙膏信号"),
        ("R16_乳品信号规则", "商品", "已接入", "标题或候选命中牛奶/奶酪/黄油/奶油等乳品信号"),
        ("R17_袜类信号规则", "商品", "已接入", "标题或候选命中船袜/长筒袜/瑜伽袜等袜类信号"),
        ("G01_商品组确认SPU直接继承", "商品组", "已接入", "外部确认商品组编码命中"),
        ("G02_单规格商品组继承商品SPU", "商品组", "已接入", "非多规格且成员SPU一致"),
        ("G03_多规格组内一致继承", "商品组", "已接入", "多规格且成员SPU一致"),
        ("G04_多规格商品组冲突待复核", "商品组", "已接入", "多规格且成员SPU不一致或缺明细"),
        ("G05_商品组待复核保护", "商品组", "已接入", "商品组证据不足"),
    ]

    item_hit_counter: dict[str, int] = defaultdict(int)
    item_hit_categories: dict[str, set[str]] = defaultdict(set)
    for review in item_reviews:
        category = clean_text(review.get("三级分类"))
        for rule_id in review.get("规则命中", []) or []:
            item_hit_counter[rule_id] += 1
            if category:
                item_hit_categories[rule_id].add(category)

    group_hit_counter: dict[str, int] = defaultdict(int)
    group_hit_categories: dict[str, set[str]] = defaultdict(set)
    for review in group_reviews:
        category = clean_text(review.get("三级分类"))
        for rule_id in review.get("规则命中", []) or []:
            group_hit_counter[rule_id] += 1
            if category:
                group_hit_categories[rule_id].add(category)

    rule_rows: list[dict[str, object]] = []
    categories_with_search = {category for category, meta in category_meta.items() if meta.get("terms")}
    categories_without_search = set(categories_present) - categories_with_search

    for rule_id, scope, code_status, condition_text in rule_meta:
        hit_counter = item_hit_counter if scope == "商品" else group_hit_counter
        hit_categories = item_hit_categories if scope == "商品" else group_hit_categories
        hits = hit_counter.get(rule_id, 0)
        category_count = len(hit_categories.get(rule_id, set()))
        applicable = 0
        note = ""
        if rule_id == "R01_已确认SPU直接继承":
            applicable = len(confirmed_item_spu_by_code)
            note = "" if hits else "当前输出中没有命中外部确认商品编码，或命中后与现有人工spu一致未形成明显改动。"
        elif rule_id == "R02_搜索词初稿优先":
            applicable = len(categories_with_search)
        elif rule_id == "R03_人工SPU池回退":
            applicable = len(categories_without_search)
        elif rule_id == "R04_脏人工SPU清洗":
            applicable = int(sum(1 for review in item_reviews if clean_text(review.get("人工spu")) and is_dirty_manual_spu(clean_text(review.get("人工spu")))))
            note = "" if hits else "本次数据中未发现脏人工spu，或未触发清洗。"
        elif rule_id == "R07_经营指标复核":
            applicable = len(categories_present)
            note = ""
        elif rule_id == "R08_人工主轴学习与标准化命名":
            applicable = len(categories_present)
            note = ""
        elif rule_id.startswith("R1"):
            applicable = len(categories_present)
        elif rule_id == "G01_商品组确认SPU直接继承":
            applicable = len(confirmed_group_spu_by_code)
            note = "" if hits else "当前输出中没有命中外部确认商品组编码，或命中后与现有人工spu一致未形成明显改动。"
        elif rule_id in {"G02_单规格商品组继承商品SPU", "G03_多规格组内一致继承", "G04_多规格商品组冲突待复核", "G05_商品组待复核保护"}:
            applicable = len(group_reviews)

        trigger_status = "已触发" if hits else ("未触发" if applicable else "当前不适用")
        rule_rows.append(
            {
                "规则ID": rule_id,
                "作用范围": scope,
                "代码接入状态": code_status,
                "本次触发状态": trigger_status,
                "触发行数": hits,
                "涉及三级类目数": category_count,
                "触发条件": condition_text,
                "未完全落地原因": note,
            }
        )

    return rule_rows


def build_category_coverage_rows(
    item_reviews: list[dict[str, object]],
    category_meta: dict[str, dict[str, object]],
    manual_candidates_by_category: dict[str, list[str]],
    confirmed_item_spu_by_code: dict[str, str],
) -> list[dict[str, object]]:
    reviews_by_category: dict[str, list[dict[str, object]]] = defaultdict(list)
    for review in item_reviews:
        reviews_by_category[clean_text(review.get("三级分类"))].append(review)

    rows: list[dict[str, object]] = []
    for category in sorted(reviews_by_category):
        reviews = reviews_by_category[category]
        rule_hits = {rule for review in reviews for rule in review.get("规则命中", []) or []}
        has_search_terms = bool(category_meta.get(category, {}).get("terms"))
        confirmed_hits = sum(1 for review in reviews if "R01_已确认SPU直接继承" in (review.get("规则命中", []) or []))
        axis_hit = "R08_人工主轴学习与标准化命名" in rule_hits
        semantic_hits = [rule for rule in sorted(rule_hits) if rule.startswith("R1") and rule not in {"R01_已确认SPU直接继承"}]
        search_total = int(category_meta.get(category, {}).get("search_total", 0) or 0)
        candidate_count = len(manual_candidates_by_category.get(category, []))

        if semantic_hits or axis_hit:
            overall = "通用语义/主轴规则已命中"
            reason = "该三级类目本次命中了通用语义信号规则或主轴规则。"
        else:
            overall = "基础流程已落地"
            reason = "该三级类目本次未命中额外通用语义信号，按统一基础流程完成判断。"

        rows.append(
            {
                "三级类目": category,
                "商品行数": len(reviews),
                "统一基础流程": "已落地",
                "北京搜索词规则": "搜索词初稿优先" if has_search_terms else "搜索词为空，走人工池回退",
                "搜索需求总量": search_total,
                "人工spu候选数": candidate_count,
                "外部确认继承": f"已触发{confirmed_hits}行" if confirmed_hits else "已接入未触发",
                "通用语义规则命中": " / ".join(semantic_hits) if semantic_hits else "未命中",
                "主轴规则": "已触发" if axis_hit else "未触发",
                "整体状态": overall,
                "说明": reason,
            }
        )

    return rows


def main() -> None:
    if len(sys.argv) != 5:
        raise SystemExit("Usage: review_manual_spu_v2.py <input.xlsx> <searchwords.xlsx> <payload.json> <summary.json>")

    input_path = Path(sys.argv[1])
    searchwords_path = Path(sys.argv[2])
    payload_path = Path(sys.argv[3])
    summary_path = Path(sys.argv[4])
    payload_path.parent.mkdir(parents=True, exist_ok=True)
    summary_path.parent.mkdir(parents=True, exist_ok=True)

    workbook = pd.read_excel(input_path, sheet_name=None)
    item_df = workbook["我方商品"].copy()
    group_df = workbook["我方商品组"].copy()
    search_df = pd.read_excel(searchwords_path)

    item_df.columns = [clean_text(column) for column in item_df.columns]
    group_df.columns = [clean_text(column) for column in group_df.columns]
    search_df.columns = [clean_text(column) for column in search_df.columns]
    confirmed_item_spu_by_code, confirmed_group_spu_by_code = load_confirmed_own_spu_maps()

    category_meta: dict[str, dict[str, object]] = {}
    for _, row in search_df.iterrows():
        category = clean_text(row.get("三级商品类目名称"))
        if not category:
            continue
        category_meta[category] = {
            "terms": split_terms(row.get("用户高搜词")),
            "search_total": int(to_float(row.get("搜索需求总量"))),
        }

    manual_candidates_by_category: dict[str, list[str]] = defaultdict(list)
    for frame in [item_df[["三级分类", "人工spu"]], group_df[["三级分类", "人工spu"]]]:
        for _, row in frame.iterrows():
            category = clean_text(row.get("三级分类"))
            for spu in split_spu_list(row.get("人工spu")):
                if category and spu:
                    manual_candidates_by_category[category].append(spu)
    for category, values in list(manual_candidates_by_category.items()):
        manual_candidates_by_category[category] = clean_manual_candidate_pool(unique_nonempty(values))

    item_reviews: list[dict[str, object]] = []
    for _, row in item_df.iterrows():
        item_reviews.append(
            build_item_review(
                row,
                category_meta.get(clean_text(row.get("三级分类")), {}),
                manual_candidates_by_category.get(clean_text(row.get("三级分类")), []),
                confirmed_item_spu_by_code,
            )
        )

    item_reviews = apply_category_level_cleanup(item_reviews, category_meta, manual_candidates_by_category)
    item_reviews = fill_pending_review_candidates(item_reviews, category_meta, manual_candidates_by_category)

    item_review_df = pd.DataFrame(item_reviews)
    stats_by_category: dict[str, dict[str, dict[str, float]]] = defaultdict(lambda: defaultdict(lambda: {"销量": 0.0, "交易额": 0.0, "商品数": 0.0}))
    totals_by_category: dict[str, dict[str, float]] = defaultdict(lambda: {"销量": 0.0, "交易额": 0.0, "商品数": 0.0})
    for _, row in item_review_df.iterrows():
        category = clean_text(row.get("三级分类"))
        label = clean_text(row.get("建议新spu"))
        sales = float(row.get("我方销量", 0.0) or 0.0)
        trade = float(row.get("交易额", 0.0) or 0.0)
        totals_by_category[category]["销量"] += sales
        totals_by_category[category]["交易额"] += trade
        totals_by_category[category]["商品数"] += 1
        if label and label != "待复核":
            stats_by_category[category][label]["销量"] += sales
            stats_by_category[category][label]["交易额"] += trade
            stats_by_category[category][label]["商品数"] += 1

    item_output_rows: list[dict[str, str]] = []
    item_reviews_by_code: dict[str, dict[str, object]] = {}
    for review in item_reviews:
        category = clean_text(review.get("三级分类"))
        base_reason = clean_text(review.get("判断依据基础"))
        final_reason = base_reason
        if review.get("需要经营指标"):
            add_rule_hit(review, "R07_经营指标复核")
            final_reason = append_metric_reason(
                base_reason=base_reason,
                suggestion=clean_text(review.get("建议新spu")),
                third_category=category,
                review_state=clean_text(review.get("复核状态")),
                stats_by_category=stats_by_category,
                totals_by_category=totals_by_category,
                category_meta=category_meta,
            )
        output_row = {
            "建议新spu": clean_text(review.get("建议新spu")),
            "新spu判断依据": final_reason,
            "复核状态": clean_text(review.get("复核状态")),
        }
        item_output_rows.append(output_row)
        item_reviews_by_code[clean_text(review.get("商品编码"))] = {
            **review,
            **output_row,
        }

    group_reviews: list[dict[str, str]] = []
    for _, row in group_df.iterrows():
        enriched = build_group_review(
            row,
            item_reviews_by_code,
            category_meta,
            manual_candidates_by_category,
            confirmed_group_spu_by_code,
        )
        enriched["三级分类"] = clean_text(row.get("三级分类"))
        group_reviews.append(enriched)

    payload = {
        "我方商品": item_output_rows,
        "我方商品组": [{"建议新spu": row["建议新spu"], "新spu判断依据": row["新spu判断依据"], "复核状态": row["复核状态"]} for row in group_reviews],
    }
    payload_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

    categories_present = sorted(set(clean_text(value) for value in item_df["三级分类"].tolist() if clean_text(value)))
    rule_coverage_rows = build_rule_coverage_rows(
        item_reviews=item_reviews,
        group_reviews=group_reviews,
        categories_present=categories_present,
        category_meta=category_meta,
        manual_candidates_by_category=manual_candidates_by_category,
        confirmed_item_spu_by_code=confirmed_item_spu_by_code,
        confirmed_group_spu_by_code=confirmed_group_spu_by_code,
    )
    category_coverage_rows = build_category_coverage_rows(
        item_reviews=item_reviews,
        category_meta=category_meta,
        manual_candidates_by_category=manual_candidates_by_category,
        confirmed_item_spu_by_code=confirmed_item_spu_by_code,
    )

    summary = {
        "我方商品_总行数": len(item_output_rows),
        "我方商品_建议修改或补标": int(sum(1 for review in item_reviews if clean_text(review.get("复核状态")) in {"建议修改", "建议补标"})),
        "我方商品_待复核": int(sum(1 for review in item_reviews if clean_text(review.get("复核状态")) == "待复核")),
        "我方商品组_总行数": len(group_reviews),
        "我方商品组_待复核": int(sum(1 for row in group_reviews if clean_text(row.get("复核状态")) == "待复核")),
        "规则覆盖": rule_coverage_rows,
        "三级类目覆盖": category_coverage_rows,
    }
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    coverage_json_path = summary_path.with_name(summary_path.stem.replace("_summary", "_coverage") + ".json")
    coverage_json_path.write_text(
        json.dumps({"规则覆盖": rule_coverage_rows, "三级类目覆盖": category_coverage_rows}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )

    coverage_xlsx_path = summary_path.with_name(summary_path.stem.replace("_summary", "_coverage_report") + ".xlsx")
    with pd.ExcelWriter(coverage_xlsx_path) as writer:
        pd.DataFrame(rule_coverage_rows).to_excel(writer, sheet_name="规则覆盖", index=False)
        pd.DataFrame(category_coverage_rows).to_excel(writer, sheet_name="三级类目覆盖", index=False)


if __name__ == "__main__":
    main()
