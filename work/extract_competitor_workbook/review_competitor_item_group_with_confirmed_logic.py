from __future__ import annotations

import importlib.util
import json
import re
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[2]
LGD_LOGIC_PATH = ROOT / "work/extract_competitor_workbook/review_lgd_item_new_prompt.py"


def load_module(module_path: Path, module_name: str):
    spec = importlib.util.spec_from_file_location(module_name, module_path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载模块：{module_path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


lgd_logic = load_module(LGD_LOGIC_PATH, "review_lgd_item_new_prompt")

clean_text = lgd_logic.clean_text
normalize_code = lgd_logic.normalize_code
unique_nonempty = lgd_logic.unique_nonempty
split_code_list = lgd_logic.split_code_list
preview = lgd_logic.preview
ensure_columns = lgd_logic.ensure_columns
to_float = lgd_logic.to_float


def load_own_item_reference(input_workbook: Path) -> dict[str, object]:
    own_item = pd.read_excel(input_workbook, sheet_name="我方商品")
    own_item = ensure_columns(own_item)

    item_spu_by_code: dict[str, str] = {}
    upc_to_labels: dict[str, set[str]] = defaultdict(set)
    category_pool: dict[str, list[str]] = {}
    category_label_stats: dict[str, dict[str, dict[str, float]]] = {}
    category_sku_counts: dict[str, int] = defaultdict(int)
    by_category: dict[str, list[tuple[str, float, float, float]]] = defaultdict(list)
    all_label_stats: dict[str, dict[str, float]] = defaultdict(
        lambda: {"count": 0.0, "sales": 0.0, "trade": 0.0}
    )

    for _, row in own_item.iterrows():
        code = normalize_code(row.get("商品编码"))
        upc = normalize_code(row.get("UPC"))
        category = clean_text(row.get("三级分类"))
        label = clean_text(row.get("建议新spu"))
        if not category:
            continue
        category_sku_counts[category] += 1
        if not label or label == "待复核":
            continue
        if code:
            item_spu_by_code[code] = label
        if upc:
            upc_to_labels[upc].add(label)
        by_category[category].append((label, 1.0, to_float(row.get("我方销量")), to_float(row.get("交易额"))))
        all_label_stats[label]["count"] += 1
        all_label_stats[label]["sales"] += to_float(row.get("我方销量"))
        all_label_stats[label]["trade"] += to_float(row.get("交易额"))

    for category, rows in by_category.items():
        stats: dict[str, dict[str, float]] = defaultdict(lambda: {"count": 0.0, "sales": 0.0, "trade": 0.0})
        for label, count, sales, trade in rows:
            stats[label]["count"] += count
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
        "all_spu_candidate_index": lgd_logic.build_spu_candidate_index(
            all_spu_pool
        ),
    }


def load_own_group_reference(input_workbook: Path) -> dict[str, str]:
    """Map each own group to a unique formal SPU from the own item pool.

    The own group sheet can retain a historical group-level SPU that differs
    from the confirmed item-pool SPU.  Strict competitor inheritance must use
    only the formal ``我方商品`` labels, otherwise the rule engine can first
    accept a historical label and then fail the formal-pool quality gate.
    """
    own_item = pd.read_excel(input_workbook, sheet_name="我方商品")
    own_item = ensure_columns(own_item)
    labels_by_group: dict[str, set[str]] = defaultdict(set)
    for _, row in own_item.iterrows():
        group_code = normalize_code(row.get("spuid") or row.get("商品组编码"))
        label = clean_text(row.get("建议新spu"))
        if group_code and label and label != "待复核":
            labels_by_group[group_code].add(label)
    return {
        group_code: next(iter(labels))
        for group_code, labels in labels_by_group.items()
        if len(labels) == 1
    }


def parse_sku_list(value: object) -> list[str]:
    raw = clean_text(value)
    if not raw:
        return []
    return unique_nonempty([normalize_code(item) for item in re.split(r"[；;，,\s]+", raw) if normalize_code(item)])


def _check_row(
    rule_id: str,
    rule_name: str,
    applicable: int,
    failures: list[str],
    evidence: str,
) -> dict[str, object]:
    if applicable == 0:
        status = "不适用"
    else:
        status = "通过" if not failures else "失败"
    return {
        "规则编号": rule_id,
        "规则名称": rule_name,
        "适用记录数": applicable,
        "失败记录数": len(failures),
        "执行状态": status,
        "测试依据": evidence,
        "失败样例": failures[:10],
    }


def _is_strict_mapping_result(result: dict[str, object]) -> bool:
    evidence = " ".join(
        [
            clean_text(result.get("source")),
            clean_text(result.get("action")),
            clean_text(result.get("basis")),
            clean_text(result.get("detail")),
        ]
    )
    return "严格继承" in evidence and "唯一" in evidence


def review_pretagged_item(
    row: pd.Series,
    own_item_ref: dict[str, object],
) -> dict[str, object] | None:
    label = clean_text(row.get("竞对基准预标SPU"))
    own_codes = split_code_list(row.get("匹配我方商品编码清单"))
    if not label or len(own_codes) != 1:
        return None
    own_code = own_codes[0]
    current_label = clean_text(
        own_item_ref.get("item_spu_by_code", {}).get(own_code)
    )
    if not current_label or current_label != label:
        return None
    existing_label = clean_text(
        row.get("确认后spu标签")
        or row.get("最终SPU标签")
        or row.get("spu标签")
    )
    basis = clean_text(row.get("竞对基准预标依据")) or (
        f"系统内置竞对基准商品池唯一映射到我方商品编码{own_code}，"
        f"提前继承我方正式SPU“{label}”。"
    )
    action = (
        "严格继承修正"
        if existing_label and existing_label != label
        else "严格继承保留"
    )
    category = clean_text(
        row.get("三级类目")
        or row.get("三级类目名称")
        or row.get("三级分类")
    )
    return {
        "sku_id": normalize_code(row.get("sku_id")),
        "final_label": label,
        "source": "严格继承-竞对基准SPU预标唯一",
        "action": action,
        "basis": f"{basis}；运行时已用本次我方正式SPU再次校验一致。",
        "detail": (
            f"三级类目={category}；"
            f"商品名称+规格={clean_text(row.get('商品名称'))} "
            f"{clean_text(row.get('规格'))}；"
            f"基准预标SPU={label}；映射我方商品编码={own_code}；"
            "基准文件、竞对SPU Prompt或我方正式SPU变化时缓存自动失效重建；"
            "最终结论=直接继承基准预标SPU，不重复执行近似SPU匹配。"
        ),
    }


def build_strict_label_support(
    input_workbook: Path,
    own_item_ref: dict[str, object],
) -> tuple[dict[str, dict[str, int]], dict[str, int]]:
    """Collect strict UPC/unique-code SPU evidence across every competitor.

    This support is used only to classify an unmatched competitor into an
    existing own SPU.  It never creates a competitor-to-own product match.
    """
    by_category: dict[str, Counter[str]] = defaultdict(Counter)
    overall: Counter[str] = Counter()
    excel = pd.ExcelFile(input_workbook)
    for sheet_name in excel.sheet_names:
        if not sheet_name.endswith("-商品池"):
            continue
        frame = ensure_columns(pd.read_excel(input_workbook, sheet_name=sheet_name))
        for _, row in frame.iterrows():
            reviewed = review_pretagged_item(row, own_item_ref)
            if reviewed is None:
                label, source, basis = lgd_logic.strict_match(row, own_item_ref)
                if not label:
                    continue
                reviewed = {
                    "final_label": label,
                    "source": source,
                    "basis": basis,
                    "action": "严格继承保留",
                    "detail": basis,
                }
            if not _is_strict_mapping_result(reviewed):
                continue
            label = clean_text(reviewed.get("final_label"))
            category = clean_text(
                row.get("三级类目")
                or row.get("三级类目名称")
                or row.get("三级分类")
            )
            if not label:
                continue
            overall[label] += 1
            if category:
                by_category[category][label] += 1
    return (
        {category: dict(counts) for category, counts in by_category.items()},
        dict(overall),
    )


def build_rule_checks(
    item_df: pd.DataFrame,
    group_df: pd.DataFrame,
    item_rows: list[dict[str, object]],
    group_rows: list[dict[str, object]],
    own_item_ref: dict[str, object],
) -> list[dict[str, object]]:
    item_pairs = list(zip(item_df.to_dict("records"), item_rows))
    group_pairs = list(zip(group_df.to_dict("records"), group_rows))
    category_pool = own_item_ref["category_pool"]
    category_sku_counts = own_item_ref["category_sku_counts"]
    all_spu_pool = set(own_item_ref["all_spu_pool"])
    item_by_sku = {
        normalize_code(result.get("sku_id")): result
        for result in item_rows
        if normalize_code(result.get("sku_id"))
    }

    checks: list[dict[str, object]] = []
    checks.append(
        _check_row(
            "C01",
            "商品池行数完整",
            len(item_df),
            [] if len(item_df) == len(item_rows) else [f"输入={len(item_df)}，输出={len(item_rows)}"],
            f"输入商品池={len(item_df)}；输出商品池={len(item_rows)}。",
        )
    )

    strict_pairs = [
        (source, result)
        for source, result in item_pairs
        if clean_text(result.get("source")).startswith("严格继承")
    ]
    strict_failures = [
        normalize_code(result.get("sku_id"))
        for _, result in strict_pairs
        if not clean_text(result.get("final_label"))
        or clean_text(result.get("final_label")) == "待复核"
        or "唯一" not in clean_text(result.get("source"))
    ]
    checks.append(
        _check_row(
            "C02",
            "严格映射唯一继承",
            len(strict_pairs),
            strict_failures,
            f"严格继承记录={len(strict_pairs)}；全部要求来源明确为唯一映射且标签非空。",
        )
    )

    pool_pairs = []
    pool_failures = []
    for source, result in item_pairs:
        category = clean_text(source.get("三级类目") or source.get("三级类目名称"))
        pool = category_pool.get(category, [])
        if not pool:
            continue
        if _is_strict_mapping_result(result):
            continue
        pool_pairs.append((source, result))
        label = clean_text(result.get("final_label"))
        if label not in pool:
            pool_failures.append(f"{normalize_code(result.get('sku_id'))}:{category}->{label}")
    checks.append(
        _check_row(
            "C03",
            "同三级类目正式池收口",
            len(pool_pairs),
            pool_failures,
            f"有正式SPU池记录={len(pool_pairs)}；池外标签={len(pool_failures)}。",
        )
    )

    abnormal_pairs = []
    abnormal_failures = []
    no_own_pairs = []
    no_own_failures = []
    for source, result in item_pairs:
        category = clean_text(source.get("三级类目") or source.get("三级类目名称"))
        own_count = int(category_sku_counts.get(category, 0) or 0)
        pool = category_pool.get(category, [])
        label = clean_text(result.get("final_label"))
        source_name = clean_text(result.get("source"))
        detail = clean_text(result.get("detail"))
        if own_count > 0 and not pool and not _is_strict_mapping_result(result):
            abnormal_pairs.append((source, result))
            if (
                label not in all_spu_pool
                or "全量SPU池" not in source_name
                or "我方全量正式SPU池" not in detail
            ):
                abnormal_failures.append(normalize_code(result.get("sku_id")))
        # Strict unique mappings are governed by C02 and do not enter the
        # global fallback path.
        if own_count == 0 and not _is_strict_mapping_result(result):
            no_own_pairs.append((source, result))
            if (
                label not in all_spu_pool
                or "全量SPU池" not in source_name
                or "我方全量正式SPU池" not in detail
            ):
                no_own_failures.append(normalize_code(result.get("sku_id")))
    checks.append(
        _check_row(
            "C04",
            "有我方SKU但同类目正式池缺失",
            len(abnormal_pairs),
            abnormal_failures,
            f"同类目池缺失记录={len(abnormal_pairs)}；未从我方全量正式SPU池归类={len(abnormal_failures)}。",
        )
    )
    checks.append(
        _check_row(
            "C05",
            "无我方SKU时全量正式池补位",
            len(no_own_pairs),
            no_own_failures,
            f"我方无SKU且非严格唯一映射记录={len(no_own_pairs)}；"
            f"未从我方全量正式SPU池归类={len(no_own_failures)}。",
        )
    )

    semantic_failures = []
    standard_failures = []
    legacy_failures = []
    detail_failures = []
    pending_failures = []
    for source, result in item_pairs:
        sku = normalize_code(result.get("sku_id"))
        label = clean_text(result.get("final_label"))
        basis = clean_text(result.get("basis"))
        action = clean_text(result.get("action"))
        source_name = clean_text(result.get("source"))
        detail = clean_text(result.get("detail"))
        full_text = f"{clean_text(source.get('商品名称'))} {clean_text(source.get('规格'))}".strip()
        if not full_text or not basis or "商品名称+规格=" not in detail:
            semantic_failures.append(sku)
        category = clean_text(source.get("三级类目") or source.get("三级类目名称"))
        legal_pool = set(category_pool.get(category, [])) or all_spu_pool
        if "低置信" in source_name and not (
            label in legal_pool
            and "最接近" in basis
            and "正式SPU池内" in basis
        ):
            semantic_failures.append(f"{sku}:低置信相近归类缺少池内候选或完整依据={label}")
        pool = category_pool.get(category, [])
        if pool and label not in pool and not _is_strict_mapping_result(result):
            standard_failures.append(f"{sku}:{label}")
        if "原spu" in source_name.lower() or "旧spu" in source_name.lower():
            legacy_failures.append(sku)
        if not all(token in detail for token in ("三级类目=", "商品名称+规格=", "最终结论=")):
            detail_failures.append(sku)
        if label not in all_spu_pool or label in {"", "待复核"} or action == "待复核":
            pending_failures.append(f"{sku}:{label or '空值'}")
    for _, result in group_pairs:
        group_code = normalize_code(result.get("group_code"))
        label = clean_text(result.get("final_label"))
        action = clean_text(result.get("action"))
        if label not in all_spu_pool or label in {"", "待复核"} or action == "待复核":
            pending_failures.append(f"商品组{group_code}:{label or '空值'}")
    checks.append(
        _check_row(
            "C06",
            "主商品对象优先",
            len(item_pairs) + len(group_pairs),
            semantic_failures,
            f"逐行检查商品名称+规格及判断依据；缺失={len(semantic_failures)}。",
        )
    )
    checks.append(
        _check_row(
            "C07",
            "上下级与同义词标准化",
            len(pool_pairs),
            standard_failures,
            f"以同三级类目正式池作为标准名集合；非法标准名={len(standard_failures)}。",
        )
    )
    checks.append(
        _check_row(
            "C08",
            "禁止读取竞对旧SPU作来源",
            len(item_pairs),
            legacy_failures,
            f"检查全部来源字段；旧SPU直接继承={len(legacy_failures)}。",
        )
    )

    group_inherit_pairs = []
    group_inherit_failures = []
    group_pool_pairs = []
    group_pool_failures = []
    group_consistency_failures = []
    for source, result in group_pairs:
        group_code = normalize_code(result.get("group_code"))
        category = clean_text(source.get("三级分类"))
        pool = category_pool.get(category, [])
        label = clean_text(result.get("final_label"))
        members = [
            item_by_sku[sku]
            for sku in parse_sku_list(source.get("sku_id清单"))
            if sku in item_by_sku
        ]
        member_labels = {
            clean_text(member.get("final_label"))
            for member in members
            if clean_text(member.get("final_label")) not in {"", "待复核"}
        }
        if members:
            group_inherit_pairs.append((source, result))
        if len(member_labels) == 1 and label != next(iter(member_labels)):
            group_inherit_failures.append(group_code)
            group_consistency_failures.append(group_code)
        if pool:
            group_pool_pairs.append((source, result))
            member_strict = bool(members) and all(
                _is_strict_mapping_result(member) for member in members
            )
            if (
                label not in pool
                and not _is_strict_mapping_result(result)
                and not member_strict
            ):
                group_pool_failures.append(f"{group_code}:{label}")
    checks.append(
        _check_row(
            "C09",
            "商品组继承商品池",
            len(group_inherit_pairs),
            group_inherit_failures,
            f"有成员结果商品组={len(group_inherit_pairs)}；成员唯一一致但未继承={len(group_inherit_failures)}。",
        )
    )
    checks.append(
        _check_row(
            "C10",
            "商品组严格映射校验",
            len(group_pool_pairs),
            group_pool_failures,
            f"有正式SPU池商品组={len(group_pool_pairs)}；池外标签={len(group_pool_failures)}。",
        )
    )
    checks.append(
        _check_row(
            "C11",
            "全部竞对商品归入我方正式SPU池",
            len(item_pairs),
            pending_failures,
            f"空值、待复核或我方正式SPU池外标签={len(pending_failures)}。",
        )
    )
    checks.append(
        _check_row(
            "C12",
            "详情链路完整",
            len(item_pairs),
            detail_failures,
            f"逐行要求三级类目、商品名称+规格和最终结论；缺失={len(detail_failures)}。",
        )
    )

    item_source_total = sum(
        Counter(clean_text(row.get("source")) for row in item_rows).values()
    )
    group_source_total = sum(
        Counter(clean_text(row.get("source")) for row in group_rows).values()
    )
    source_failures = []
    if item_source_total != len(item_rows):
        source_failures.append(f"商品池来源合计={item_source_total}")
    if group_source_total != len(group_rows):
        source_failures.append(f"商品组来源合计={group_source_total}")
    checks.append(
        _check_row(
            "C13",
            "来源统计守恒",
            len(item_rows) + len(group_rows),
            source_failures,
            f"商品池来源={item_source_total}/{len(item_rows)}；商品组来源={group_source_total}/{len(group_rows)}。",
        )
    )
    checks.append(
        _check_row(
            "C14",
            "商品组行数完整",
            len(group_df),
            [] if len(group_df) == len(group_rows) else [f"输入={len(group_df)}，输出={len(group_rows)}"],
            f"输入商品组={len(group_df)}；输出商品组={len(group_rows)}。",
        )
    )
    checks.append(
        _check_row(
            "C15",
            "商品池商品组口径一致",
            len(group_inherit_pairs),
            group_consistency_failures,
            f"成员结果可复核商品组={len(group_inherit_pairs)}；一致成员未同步={len(group_consistency_failures)}。",
        )
    )
    return checks


def strict_group_match(row: pd.Series, own_group_ref: dict[str, str]) -> tuple[str, str, str]:
    matched_group_codes = split_code_list(row.get("匹配我方商品组编码清单"))
    matched_labels = unique_nonempty([own_group_ref.get(code, "") for code in matched_group_codes if own_group_ref.get(code)])
    if len(matched_labels) == 1:
        label = matched_labels[0]
        return label, "严格继承-商品组编码唯一", f"匹配我方商品组编码清单={preview(matched_group_codes, 6)}，最终唯一收敛到我方商品池正式建议新spu“{label}”。"
    return "", "", ""


def review_group_row(
    competitor: str,
    row: pd.Series,
    item_results: dict[str, dict[str, object]],
    own_item_ref: dict[str, object],
    own_group_ref: dict[str, str],
    search_meta: dict[str, dict[str, object]],
) -> dict[str, object]:
    third_category = clean_text(row.get("三级分类"))
    display_name = clean_text(row.get("展示商品名称"))
    display_spec = clean_text(row.get("展示商品规格"))
    display_text = f"{display_name} {display_spec}".strip()
    current_label = clean_text(row.get("确认后spu标签") or row.get("spu标签"))
    sku_list = parse_sku_list(row.get("sku_id清单"))
    search_terms = search_meta.get(third_category, {}).get("terms", [])
    search_total = int(search_meta.get(third_category, {}).get("search_total", 0) or 0)
    category_text = " ".join([clean_text(row.get("一级分类")), clean_text(row.get("二级分类")), third_category]).strip()
    pool = own_item_ref["category_pool"].get(third_category, [])
    detail_parts = [
        f"门店品牌={competitor}",
        f"三级类目={third_category or '空值'}",
        f"展示商品={display_text or '空值'}",
        f"当前表内SPU={current_label or '空值'}",
        f"组内sku数={len(sku_list)}",
    ]

    member_results = [item_results[sku] for sku in sku_list if sku in item_results]
    if member_results:
        label_counter = Counter(
            [
                clean_text(item.get("final_label"))
                for item in member_results
                if clean_text(item.get("final_label")) not in {"", "待复核"}
            ]
        )
        dist_text = " / ".join([f"{label}*{count}" for label, count in label_counter.most_common(8)]) or "空"
        detail_parts.append(f"组内商品池SPU分布={dist_text}")
        labels = [label for label in label_counter if label]
        if len(labels) == 1:
            label = labels[0]
            all_member_strict = all(
                _is_strict_mapping_result(member) for member in member_results
            )
            if not pool or label in pool or all_member_strict:
                basis = f"组内商品池复核结果完全一致，全部收敛到“{label}”，商品组直接继承商品池结果。"
                detail_parts.append(f"最终结论=组内成员一致，确定为“{label}”")
                return {
                    "group_code": normalize_code(row.get("商品组编码")),
                    "final_label": label,
                    "source": (
                        "商品组继承商品池-严格继承"
                        if all_member_strict
                        else "商品组继承商品池"
                    ),
                    "action": "商品组继承商品池SPU",
                    "basis": basis,
                    "detail": "；".join(detail_parts),
                }
            detail_parts.append(
                f"组内成员虽一致为“{label}”，但未全部命中严格唯一映射且标签不属于同三级类目正式池，不能直接继承。"
            )
        if labels:
            dominant_label, dominant_count = label_counter.most_common(1)[0]
        else:
            dominant_label, dominant_count = "", 0
        if (
            dominant_label
            and dominant_count / len(member_results) >= 0.8
            and (not pool or dominant_label in pool)
        ):
            basis = f"组内商品池结果存在少量分歧，但“{dominant_label}”占比={dominant_count / len(member_results):.1%}，商品组先收口到主导标签。"
            detail_parts.append(f"最终结论=组内成员以“{dominant_label}”为主，商品组收口到该标签")
            return {
                "group_code": normalize_code(row.get("商品组编码")),
                "final_label": dominant_label,
                "source": "商品组继承商品池-主导标签",
                "action": "商品组继承商品池SPU",
                "basis": basis,
                "detail": "；".join(detail_parts),
            }
        if dominant_label and dominant_count / len(member_results) >= 0.8 and pool:
            detail_parts.append(
                f"组内主导标签“{dominant_label}”占比={dominant_count / len(member_results):.1%}，但不属于同三级类目正式池，不能直接继承。"
            )

    strict_label, strict_source, strict_basis = strict_group_match(row, own_group_ref)
    if strict_label:
        detail_parts.append(f"严格对标=命中且标签通过我方全量正式SPU池校验；{strict_basis}")
        detail_parts.append("唯一映射优先于竞对三级类目池校验。")
        detail_parts.append(f"最终结论=继承映射标签“{strict_label}”")
        action = "严格继承修正" if current_label and current_label != strict_label else "严格继承保留"
        return {
            "group_code": normalize_code(row.get("商品组编码")),
            "final_label": strict_label,
            "source": strict_source,
            "action": action,
            "basis": f"{strict_basis}；标签属于我方全量正式SPU池，唯一映射严格继承。",
            "detail": "；".join(detail_parts),
        }

    detail_parts.append("严格对标=未命中唯一商品组继承；继续按展示商品走与乐购达确认版一致的池内收口链路。")
    detail_parts.append(f"我方该三级类目建议新spu池={preview(pool, 12)}")
    detail_parts.append(f"北京搜索词={preview(search_terms, 12)}；搜索需求总量={search_total or 0}")
    own_sku_count = int(own_item_ref["category_sku_counts"].get(third_category, 0) or 0)
    detail_parts.append(f"我方该三级类目SKU数={own_sku_count}")

    if pool:
        final_label, source, action, basis = lgd_logic.choose_from_own_pool(
            display_text,
            search_terms,
            pool,
            current_label,
            category_text,
            display_spec,
            own_item_ref.get("category_label_stats", {}).get(
                third_category, {}
            ),
            own_item_ref.get("category_strict_label_stats", {}).get(
                third_category, {}
            ),
        )
        detail_parts.append(f"池内匹配={basis}")
        detail_parts.append(f"最终结论=在我方三级类目建议新spu池内匹配到“{final_label}”")
    else:
        final_label, source, action, basis = lgd_logic.choose_from_global_own_pool(
            display_text,
            search_terms,
            own_item_ref,
            current_label,
            category_text,
            display_spec,
        )
        detail_parts.append(
            f"同三级类目正式池缺失=我方该三级类目SKU数为{own_sku_count}；{basis}"
        )
        detail_parts.append(
            f"最终结论=从我方全量正式SPU池选择最接近标签“{final_label}”"
        )

    return {
        "group_code": normalize_code(row.get("商品组编码")),
        "final_label": final_label,
        "source": source,
        "action": action,
        "basis": basis,
        "detail": "；".join(detail_parts),
    }


def main() -> int:
    import sys

    if len(sys.argv) != 5:
        print("Usage: review_competitor_item_group_with_confirmed_logic.py <competitor_prefix> <input.xlsx> <payload.json> <summary.json>")
        return 1

    competitor = sys.argv[1]
    input_workbook = Path(sys.argv[2])
    payload_path = Path(sys.argv[3])
    summary_path = Path(sys.argv[4])

    item_sheet = f"{competitor}-商品池"
    group_sheet = f"{competitor}-商品组"

    workbook = pd.read_excel(input_workbook, sheet_name=[item_sheet, group_sheet])
    workbook = {name: ensure_columns(df) for name, df in workbook.items()}
    own_item_ref = load_own_item_reference(input_workbook)
    category_strict_stats, all_strict_stats = build_strict_label_support(
        input_workbook,
        own_item_ref,
    )
    own_item_ref["category_strict_label_stats"] = category_strict_stats
    own_item_ref["all_strict_label_stats"] = all_strict_stats
    own_group_ref = load_own_group_reference(input_workbook)
    search_meta = lgd_logic.load_search_meta()

    item_df = workbook[item_sheet].copy()
    item_rows: list[dict[str, object]] = []
    item_result_map: dict[str, dict[str, object]] = {}
    item_source_counts: dict[str, int] = defaultdict(int)
    for _, row in item_df.iterrows():
        reviewed = review_pretagged_item(row, own_item_ref)
        if reviewed is None:
            reviewed = lgd_logic.review_row(row, own_item_ref, search_meta)
        item_rows.append(reviewed)
        sku_id = normalize_code(reviewed.get("sku_id"))
        if sku_id:
            item_result_map[sku_id] = reviewed
        item_source_counts[clean_text(reviewed["source"])] += 1

    group_df = workbook[group_sheet].copy()
    group_rows: list[dict[str, object]] = []
    group_source_counts: dict[str, int] = defaultdict(int)
    for _, row in group_df.iterrows():
        reviewed = review_group_row(competitor, row, item_result_map, own_item_ref, own_group_ref, search_meta)
        group_rows.append(reviewed)
        group_source_counts[clean_text(reviewed["source"])] += 1

    rule_checks = build_rule_checks(
        item_df,
        group_df,
        item_rows,
        group_rows,
        own_item_ref,
    )

    payload = {
        "sheets": {
            item_sheet: {
                "sheet_type": "item",
                "row_count": len(item_rows),
                "rows": item_rows,
            },
            group_sheet: {
                "sheet_type": "group",
                "row_count": len(group_rows),
                "rows": group_rows,
            },
        }
    }
    summary = {
        "规则检查": rule_checks,
        "item_sheets": {
            item_sheet: {
                "row_count": len(item_rows),
                "source_counts": dict(item_source_counts),
            }
        },
        "group_sheets": {
            group_sheet: {
                "row_count": len(group_rows),
                "source_counts": dict(group_source_counts),
            }
        },
    }

    payload_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"saved {payload_path}")
    print(f"saved {summary_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
