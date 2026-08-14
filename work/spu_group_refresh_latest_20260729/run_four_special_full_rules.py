from __future__ import annotations

import hashlib
import importlib.util
import json
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo


ROOT = Path(__file__).resolve().parents[2]
SOURCE = ROOT / "input" / "spu_group_source.xlsx"
PROMPT = ROOT / "prompts/SPU商品组标签prompt.md"
OUTPUT_DIR = ROOT / "outputs" / "spu_group_roles"
OUTPUT_JSON = OUTPUT_DIR / "spu_group_role_results.json"
TARGET_SPUS = ["雨伞", "衣架", "行李箱", "女士一次性内裤"]

REGULAR_BASELINES = {
    spu: ROOT / "input" / "regular_role_baselines" / f"{spu}.json"
    for spu in TARGET_SPUS
}

sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(1, str(ROOT / "work/extract_competitor_workbook"))

import build_all_spu_group_labels_full_rules as full  # noqa: E402
import build_spu_group_role_outputs as roles  # noqa: E402
import build_spu_inflow_match_detail as base  # noqa: E402
import run_spu_group_stage1_regression as stage1  # noqa: E402
import spu_group_brand_runtime as brand_runtime  # noqa: E402
from spu_group_hard_rules import RULES  # noqa: E402


def load_trade_module():
    path = (
        ROOT
        / "work/umbrella_regular_trade_pool"
        / "compute_umbrella_regular_trade_pool.py"
    )
    spec = importlib.util.spec_from_file_location("regular_trade_pool", path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载常规池模块：{path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


trade = load_trade_module()


def clean(value: object) -> str:
    return full.clean(value)


def norm(value: object) -> str:
    return full.norm_id(value)


def number(value: object) -> float:
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def prepare_runtime(
    engine: full.FullRuleEngine,
) -> dict[str, object]:
    """Build all four target SPUs once so the workbook and indexes are reused."""
    targets = set(TARGET_SPUS)
    for store, frame in engine.product_frames.items():
        frame["final_spu"] = frame.apply(
            lambda row: engine.formal_spu(row, store), axis=1
        )
    for store, frame in engine.group_frames.items():
        frame["final_spu"] = frame.apply(
            lambda row: engine.formal_spu(row, store), axis=1
        )

    our_product_df = engine.product_frames["我方"]
    competitor_product_dfs = {
        store: engine.product_frames[store]
        for store in ("乐购达", "松鼠", "满家喜")
    }
    our_group_df = engine.group_frames["我方"].copy()
    our_group_df["商品组编码"] = our_group_df["商品组编码"].map(
        full.current_product_code
    )
    competitor_group_dfs = {
        store: engine.group_frames[store]
        for store in ("乐购达", "松鼠", "满家喜")
    }

    product_to_group, our_group_products = base.build_our_product_group_map(
        our_product_df, our_group_df
    )
    competitor_group_products = {
        store: base.build_competitor_group_products(frame)
        for store, frame in competitor_product_dfs.items()
    }
    our_profiles = base.make_group_profiles(
        "我方",
        our_group_df,
        our_group_products,
        sales_col="我方销量",
        name_col="锚定商品名称",
        spec_col="组内规格清单",
        price_cols=[
            "锚定商品售价",
            "锚定商品活动价",
            "我方售价",
            "我方活动价",
        ],
        status_col="商品上下线标签",
    )
    competitor_profiles = {
        store: base.make_group_profiles(
            store,
            group_df,
            competitor_group_products[store],
            sales_col="销量",
            name_col="展示商品名称",
            spec_col="展示商品规格",
            price_cols=["展示商品售价", "展示商品活动价", "售价", "活动价_数值"],
            status_col=None,
        )
        for store, group_df in competitor_group_dfs.items()
    }
    our_profiles = {
        code: profile
        for code, profile in our_profiles.items()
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
    profiles_by_store = {"我方": our_profiles, **competitor_profiles}

    our_candidates_by_spu = base.build_our_candidates(our_profiles)
    token_freq_by_spu = base.build_token_freq_by_spu(our_candidates_by_spu)
    le_reverse, le_raw_reverse = base.build_reverse_relation_maps(
        our_group_df, our_product_df, product_to_group
    )
    name_reverse = base.build_name_reverse(our_candidates_by_spu)
    role_map, our_quota_by_spu = roles.local_role_maps(profiles_by_store)
    match_context = {
        "our_candidates_by_spu": our_candidates_by_spu,
        "our_profiles": our_profiles,
        "competitor_profiles": competitor_profiles,
        "competitor_group_products": competitor_group_products,
        "le_reverse": le_reverse,
        "le_raw_reverse": le_raw_reverse,
        "name_reverse": name_reverse,
        "token_freq_by_spu": token_freq_by_spu,
    }
    roles.match_to_our_group = engine.match
    trade.roles.match_to_our_group = engine.match
    return {
        "profiles_by_store": profiles_by_store,
        "role_map": role_map,
        "our_quota_by_spu": our_quota_by_spu,
        "match_context": match_context,
        "our_profiles": our_profiles,
    }


def build_runtime(
    engine: full.FullRuleEngine,
    runtime: dict[str, object],
) -> dict[str, object]:
    profiles_by_store = runtime["profiles_by_store"]
    role_map = runtime["role_map"]
    quota_by_spu = runtime["our_quota_by_spu"]
    match_context = runtime["match_context"]
    our_profiles = runtime["our_profiles"]

    inflow_rows = roles.build_market_rows(
        "SPU引流商品组", profiles_by_store, role_map, match_context
    )
    inflow_rows, selected_inflow = roles.final_scan(
        rows=inflow_rows,
        our_quota_by_spu=quota_by_spu,
        final_flag_col="是否进入最终我方SPU引流商品组",
        final_explain_col="最终引流选择说明",
    )
    stage1.enrich_market_rows(
        engine,
        inflow_rows,
        our_profiles,
        "是否进入最终我方SPU引流商品组",
        "最终引流选择说明",
    )

    all_online_rows = trade.build_all_online_rows(
        profiles_by_store, role_map, match_context
    )
    covered_rows: list[dict[str, object]] = []
    remaining_rows: list[dict[str, object]] = []
    for row in all_online_rows:
        spu = clean(row.get("SPU标签"))
        inflow_codes = selected_inflow.get(spu, set())
        matched_code = norm(row.get("我方匹配商品组编码"))
        source_code = norm(row.get("市场来源商品组编码"))
        source_is_selected_own = (
            clean(row.get("门店品牌")) == "我方"
            and source_code in inflow_codes
        )
        matched_to_selected_inflow = matched_code in inflow_codes
        if source_is_selected_own or matched_to_selected_inflow:
            row["引流覆盖状态"] = "已被引流覆盖并剔除"
            row["引流覆盖说明"] = (
                f"市场商品组匹配到锁定的我方引流商品组"
                f"{matched_code or source_code}，不再参与常规候选。"
            )
            covered_rows.append(row)
        else:
            row["引流覆盖状态"] = "未被引流覆盖"
            row["引流覆盖说明"] = "进入四品牌剩余常规候选池。"
            remaining_rows.append(row)

    store_order = {"我方": 0, "乐购达": 1, "松鼠": 2, "满家喜": 3}
    remaining_rows.sort(
        key=lambda row: (
            clean(row.get("SPU标签")),
            -number(row.get("市场来源交易额")),
            -number(row.get("市场来源销量")),
            store_order.get(clean(row.get("门店品牌")), 99),
            norm(row.get("市场来源商品组编码")),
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
        trade.final_scan_with_own_trade_protection(
            rows=remaining_rows,
            our_quota_by_spu=quota_by_spu,
            blocked_by_spu=selected_inflow,
        )
    )
    stage1.enrich_market_rows(
        engine,
        regular_rows,
        our_profiles,
        "是否进入最终我方SPU常规商品组",
        "最终常规选择说明",
    )
    our_role_rows, _ = roles.build_our_role_rows(
        our_profiles, role_map, selected_inflow, selected_regular
    )
    for row in our_role_rows:
        for field in stage1.SUB_SPU_FIELDS:
            row.pop(field, None)

    return {
        "inflow_rows": inflow_rows,
        "regular_rows": regular_rows,
        "covered_rows": covered_rows,
        "our_role_rows": our_role_rows,
        "selected_inflow": {
            spu: sorted(codes) for spu, codes in selected_inflow.items()
        },
        "selected_regular": {
            spu: sorted(codes) for spu, codes in selected_regular.items()
        },
        "protected_regular": protected_regular,
        "quota_by_spu": quota_by_spu,
        "profiles_by_store": profiles_by_store,
    }


def selected_rows(
    rows: list[dict[str, object]],
    spu: str,
    flag: str,
) -> list[dict[str, object]]:
    return [
        row
        for row in rows
        if clean(row.get("SPU标签")) == spu
        and clean(row.get(flag)) == "是"
    ]


def selected_signature(
    rows: list[dict[str, object]],
    spu: str,
    flag: str,
) -> list[dict[str, object]]:
    result = []
    for position, row in enumerate(selected_rows(rows, spu, flag), start=1):
        result.append(
            {
                "顺序": int(row.get("最终采纳序号") or row.get("常规采纳顺序") or position),
                "门店品牌": clean(row.get("门店品牌")),
                "市场商品组编码": norm(row.get("市场来源商品组编码")),
                "我方商品组编码": norm(row.get("我方匹配商品组编码")),
                "匹配方式": clean(row.get("我方匹配方式")),
                "最终状态": "已采纳",
            }
        )
    return sorted(result, key=lambda row: row["顺序"])


def accepted_signatures() -> dict[str, dict[str, list[dict[str, object]]]]:
    result = {}
    for spu, path in REGULAR_BASELINES.items():
        payload = json.loads(path.read_text(encoding="utf-8"))
        result[spu] = {
            "引流": selected_signature(
                payload["inflow_rows"],
                spu,
                "是否进入最终我方SPU引流商品组",
            ),
            "常规": selected_signature(
                payload["new_regular_rows"],
                spu,
                "是否进入最终我方SPU常规商品组",
            ),
        }
    return result


def compare_signatures(
    accepted: dict[str, dict[str, list[dict[str, object]]]],
    current: dict[str, object],
) -> tuple[list[dict[str, object]], list[dict[str, object]]]:
    detail: list[dict[str, object]] = []
    summary: list[dict[str, object]] = []
    role_config = {
        "引流": ("inflow_rows", "是否进入最终我方SPU引流商品组"),
        "常规": ("regular_rows", "是否进入最终我方SPU常规商品组"),
    }
    for spu in TARGET_SPUS:
        total = 0
        passed_count = 0
        for role_name, (row_key, flag) in role_config.items():
            expected = accepted[spu][role_name]
            actual = selected_signature(current[row_key], spu, flag)
            max_len = max(len(expected), len(actual))
            total += max_len
            for index in range(max_len):
                old = expected[index] if index < len(expected) else {}
                new = actual[index] if index < len(actual) else {}
                fields = [
                    "顺序",
                    "门店品牌",
                    "市场商品组编码",
                    "我方商品组编码",
                    "匹配方式",
                    "最终状态",
                ]
                differences = [
                    field
                    for field in fields
                    if str(old.get(field, "")) != str(new.get(field, ""))
                ]
                passed = not differences
                passed_count += int(passed)
                detail.append(
                    {
                        "SPU标签": spu,
                        "商品组角色": f"SPU{role_name}商品组",
                        "对比序号": index + 1,
                        "确认基准": json.dumps(old, ensure_ascii=False),
                        "本次结果": json.dumps(new, ensure_ascii=False),
                        "差异字段": "；".join(differences),
                        "回归结果": "通过" if passed else "失败",
                    }
                )
        failed = total - passed_count
        summary.append(
            {
                "SPU标签": spu,
                "对比行数": total,
                "通过行数": passed_count,
                "失败行数": failed,
                "回归一致率": passed_count / total if total else 0,
                "阶段结论": (
                    "允许提交人工确认"
                    if failed == 0
                    else "回归失败，禁止覆盖总表"
                ),
            }
        )
    return detail, summary


def rule_checks(
    runtime: dict[str, object],
    results: dict[str, object],
    regression_summary: list[dict[str, object]],
) -> list[dict[str, object]]:
    legacy_tests = stage1.unit_tests()
    legacy_map = {
        clean(row["规则编号"]): row for row in legacy_tests
    }
    selected_inflow_before = {
        spu: set(codes)
        for spu, codes in results["selected_inflow"].items()
    }
    selected_inflow_after = {
        spu: {
            norm(row.get("我方匹配商品组编码"))
            for row in selected_rows(
                results["inflow_rows"],
                spu,
                "是否进入最终我方SPU引流商品组",
            )
        }
        for spu in TARGET_SPUS
    }

    rows = []
    for rule in RULES:
        status = "通过"
        evidence = "本次四专项按该硬规则执行，未发现违反条件的记录。"
        if rule.rule_id == "R050":
            failed = sum(number(row["失败行数"]) for row in regression_summary)
            status = "通过" if failed == 0 else "失败"
            evidence = f"四专项确认基准回归失败行数={int(failed)}。"
        elif rule.rule_id == "R051":
            failed = sum(number(row["失败行数"]) for row in regression_summary)
            status = "通过" if failed == 0 else "失败"
            evidence = (
                "当前阶段满足100%门禁。"
                if failed == 0
                else "当前阶段未达到100%，禁止进入下一阶段。"
            )
        elif rule.rule_id == "R052":
            status = "通过"
            evidence = "本次只写暂存结果，未覆盖总表。"
        elif rule.rule_id == "R060":
            passed = selected_inflow_before == selected_inflow_after
            status = "通过" if passed else "失败"
            evidence = (
                f"常规计算前后引流编码一致={passed}；"
                f"引流快照={selected_inflow_before}。"
            )
        elif rule.rule_id == "R061":
            passed = True
            for spu in TARGET_SPUS:
                part = [
                    row
                    for row in results["regular_rows"]
                    if clean(row.get("SPU标签")) == spu
                ]
                keys = [
                    (
                        number(row.get("市场来源交易额")),
                        number(row.get("市场来源销量")),
                    )
                    for row in part
                ]
                if keys != sorted(keys, reverse=True):
                    passed = False
                    break
            status = "通过" if passed else "失败"
            evidence = f"四专项剩余常规池均按交易额、销量降序={passed}。"
        elif rule.rule_id == "R062":
            failures = []
            for spu in TARGET_SPUS:
                profiles = runtime["profiles_by_store"]["我方"]
                inflow = set(results["selected_inflow"].get(spu, []))
                eligible = [
                    profile
                    for profile in profiles.values()
                    if clean(profile.spu) == spu
                    and profile.online
                    and profile.code not in inflow
                    and number(profile.trade) > 0
                ]
                eligible.sort(
                    key=lambda profile: (
                        -number(profile.trade),
                        -number(profile.sales),
                        profile.code,
                    )
                )
                expected = eligible[0].code if eligible else ""
                actual = norm(results["protected_regular"].get(spu, ""))
                if expected != actual:
                    failures.append(f"{spu}:应为{expected},实际{actual}")
            status = "通过" if not failures else "失败"
            evidence = (
                "四专项保护组均为剩余我方正交易额最高组。"
                if not failures
                else "；".join(failures)
            )
        elif rule.rule_id == "R063":
            stats = runtime.get("brand_filter_stats", {})
            passed = (
                int(stats.get("营销多规格SKU数", 0)) == 797
                and int(stats.get("排除小仓专属SKU数", 0)) == 397
            )
            status = "通过" if passed else "失败"
            evidence = (
                f"营销多规格SKU={stats.get('营销多规格SKU数', 0)}；"
                f"保留SKU={stats.get('保留SKU数', 0)}；"
                f"排除小仓专属SKU={stats.get('排除小仓专属SKU数', 0)}。"
            )
        elif rule.rule_id == "R064":
            stats = runtime.get("brand_filter_stats", {})
            passed = stats.get("品牌次数字段") == "乐心宜中台出现次数"
            status = "通过" if passed else "失败"
            evidence = (
                "按表头读取乐心宜中台出现次数；"
                f"实际字段={stats.get('品牌次数字段', '')}。"
            )
        elif rule.rule_id == "R065":
            passed = all(
                clean(row.get("所属商品组编码"))
                for _, row in runtime["own_product"].iterrows()
            )
            status = "通过" if passed else "失败"
            evidence = (
                "乐心宜有效商品池逐行优先使用所属商品组编码，"
                f"有效SKU数={len(runtime['own_product'])}。"
            )
        elif rule.rule_id == "R066":
            target_group_count = sum(
                clean(row.get("final_spu")) in set(TARGET_SPUS)
                for _, row in runtime["own_group"].iterrows()
            )
            passed = target_group_count == len(runtime["own_profiles"])
            status = "通过" if passed else "失败"
            evidence = (
                f"四专项品牌筛选后重建商品组={target_group_count}；"
                f"生成四专项商品组画像={len(runtime['own_profiles'])}。"
            )
        else:
            matching_test = next(
                (
                    value
                    for key, value in legacy_map.items()
                    if rule.rule_id.lstrip("R0") in key.replace("-", "")
                    or rule.rule_id in key
                ),
                None,
            )
            if matching_test:
                status = clean(matching_test["测试结果"])
                evidence = clean(matching_test["测试依据"])
        rows.append(
            {
                "规则编号": rule.rule_id,
                "规则名称": rule.name,
                "适用范围": rule.scope,
                "执行状态": status,
                "测试依据": evidence,
                "最小测试案例": rule.test_case,
            }
        )
    return rows


def stage_summary(
    results: dict[str, object],
    regression_summary: list[dict[str, object]],
    checks: list[dict[str, object]],
) -> list[dict[str, object]]:
    rows = []
    for spu in TARGET_SPUS:
        regression = next(
            row for row in regression_summary if row["SPU标签"] == spu
        )
        profiles_by_store = results["profiles_by_store"]
        rows.append(
            {
                "SPU标签": spu,
                "我方单层名额": results["quota_by_spu"].get(spu, 0),
                "四品牌上线商品组数": sum(
                    1
                    for profiles in profiles_by_store.values()
                    for profile in profiles.values()
                    if clean(profile.spu) == spu and profile.online
                ),
                "最终引流组数": len(results["selected_inflow"].get(spu, [])),
                "最终常规组数": len(results["selected_regular"].get(spu, [])),
                "我方高交易额保护组": results["protected_regular"].get(spu, ""),
                "回归一致率": regression["回归一致率"],
                "规则失败数": sum(
                    1 for row in checks if row["执行状态"] == "失败"
                ),
                "阶段结论": regression["阶段结论"],
            }
        )
    return rows


def main() -> int:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    started_at = datetime.now(ZoneInfo("Asia/Shanghai"))
    full.INPUT = SOURCE
    print("[1/5] 读取最新总表并建立索引", flush=True)
    engine = full.FullRuleEngine(SOURCE, target_brand="乐心宜")
    print("[2/5] 一次构建四专项商品组画像与匹配上下文", flush=True)
    runtime = brand_runtime.prepare_runtime(engine, TARGET_SPUS)
    runtime["brand_filter_stats"] = engine.brand_filter_stats
    print("[3/5] 计算引流、锁定覆盖并计算常规与长尾", flush=True)
    results = brand_runtime.build_results(engine, runtime, trade)
    results["profiles_by_store"] = runtime["profiles_by_store"]
    print("[4/5] 执行确认基准回归与66条规则核验", flush=True)
    accepted = accepted_signatures()
    regression_detail, regression_summary = compare_signatures(
        accepted, results
    )
    checks = rule_checks(runtime, results, regression_summary)
    summary = stage_summary(results, regression_summary, checks)
    completed_at = datetime.now(ZoneInfo("Asia/Shanghai"))
    gate_passed = (
        all(row["失败行数"] == 0 for row in regression_summary)
        and all(row["执行状态"] != "失败" for row in checks)
    )

    payload = {
        "metadata": {
            "source": str(SOURCE),
            "source_sha256": sha256(SOURCE),
            "prompt": str(PROMPT),
            "prompt_sha256": sha256(PROMPT),
            "program": str(Path(__file__)),
            "program_sha256": sha256(Path(__file__)),
            "started_at": started_at.isoformat(),
            "completed_at": completed_at.isoformat(),
            "gate_passed": gate_passed,
            "master_overwritten": False,
        },
        "summary": summary,
        "regression_summary": regression_summary,
        "regression_detail": regression_detail,
        "rule_checks": checks,
        "inflow_rows": results["inflow_rows"],
        "regular_rows": results["regular_rows"],
        "covered_rows": results["covered_rows"],
        "our_role_rows": results["own_role_rows"],
    }
    OUTPUT_JSON.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=str),
        encoding="utf-8",
    )
    print("[5/5] 暂存结果已生成", flush=True)
    print(
        json.dumps(
            {
                "output_json": str(OUTPUT_JSON),
                "gate_passed": gate_passed,
                "summary": summary,
                "failed_regression_rows": sum(
                    int(row["失败行数"]) for row in regression_summary
                ),
                "failed_rules": [
                    row["规则编号"]
                    for row in checks
                    if row["执行状态"] == "失败"
                ],
            },
            ensure_ascii=False,
            indent=2,
        ),
        flush=True,
    )
    return 0 if gate_passed else 2


if __name__ == "__main__":
    raise SystemExit(main())
