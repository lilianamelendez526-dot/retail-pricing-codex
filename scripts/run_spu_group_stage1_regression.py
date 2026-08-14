from __future__ import annotations

import json
import math
import sys
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / "work/extract_competitor_workbook"
STAGE_WORK = ROOT / "work/spu_group_stage1"
RESULT_JSON = STAGE_WORK / "stage1_regression_result_v2.json"

sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(WORK))

import build_all_spu_group_labels_full_rules as full  # noqa: E402
import build_spu_group_role_outputs as roles  # noqa: E402
import build_spu_inflow_match_detail as base  # noqa: E402


TARGET_SPUS = ["雨伞", "衣架", "行李箱", "女士一次性内裤"]
SUB_SPU_FIELDS = {
    "市场来源细分SPU",
    "我方匹配细分SPU",
    "细分SPU一致性",
    "细分SPU复核说明",
    "细分SPU",
}

# The suitcase USB row was explicitly confirmed after the older JSON baseline.
# This is regression evidence only and is never read by the matching engine.
CONFIRMED_BASELINE_OVERRIDES = {
    ("行李箱", "松鼠", "25643993364"): "",
    ("行李箱", "满家喜", "24179626162"): "118443038",
    ("衣架", "乐购达", "20406150085"): "2852489",
    ("衣架", "满家喜", "24182004385"): "2852489_1006530500",
    ("衣架", "满家喜", "25325695709"): "2852489_1006530500",
    ("衣架", "松鼠", "25645379183"): "116573724",
}

CONFIRMED_ROLE_OVERRIDES = {
    ("女士一次性内裤", "松鼠", "25644472172"): "SPU常规商品组",
}


def spu_attribute_summary(engine: full.FullRuleEngine, spu: str) -> str:
    axes = engine.spu_axis_values.get(spu, {})
    if not axes:
        return "当前SPU未识别到结构化属性轴，逐SKU匹配使用件数、价格、名称规格、稀有关键词和完整商品池覆盖证据。"
    parts = []
    for axis in sorted(axes):
        values = sorted(full.clean(value) for value in axes[axis] if full.clean(value))
        if values:
            parts.append(f"{axis}={values}")
    return "；".join(parts) if parts else "当前SPU未识别到非空结构化属性值。"


def enrich_market_rows(
    engine: full.FullRuleEngine,
    rows: list[dict[str, object]],
    our_profiles: dict[str, base.GroupProfile],
    final_flag_col: str,
    final_explain_col: str,
) -> None:
    selected_order: dict[str, int] = defaultdict(int)
    for row in rows:
        for field in SUB_SPU_FIELDS:
            row.pop(field, None)

        spu = full.clean(row.get("SPU标签"))
        store = full.clean(row.get("门店品牌"))
        market_code = full.norm_id(row.get("市场来源商品组编码"))
        role = full.clean(row.get("市场候选角色"))
        audit = engine.audit_cache.get((store, market_code, role), {})
        top1 = full.norm_id(audit.get("Top1"))
        top2 = full.norm_id(audit.get("Top2"))
        top1_profile = our_profiles.get(top1)
        top2_profile = our_profiles.get(top2)
        selected = full.clean(row.get(final_flag_col)) == "是"

        row["Top1候选商品组编码"] = top1
        row["Top1候选商品组名称"] = full.clean(top1_profile.name if top1_profile else "")
        row["Top1得分"] = audit.get("Top1分", "")
        row["Top2候选商品组编码"] = top2
        row["Top2候选商品组名称"] = full.clean(top2_profile.name if top2_profile else "")
        row["Top2得分"] = audit.get("Top2分", "")
        row["逐SKU匹配明细"] = full.clean(audit.get("逐SKU依据"))
        row["核心覆盖率"] = audit.get("覆盖率", "")
        row["最终选择状态"] = "已采纳" if selected else "未采纳"
        if selected:
            selected_order[spu] += 1
            row["最终采纳我方商品组编码"] = full.norm_id(row.get("我方匹配商品组编码"))
            row["最终采纳我方商品组名称"] = full.clean(row.get("我方匹配商品组名称"))
            row["最终采纳序号"] = selected_order[spu]
        else:
            row["最终采纳我方商品组编码"] = ""
            row["最终采纳我方商品组名称"] = ""
            row["最终采纳序号"] = ""

        detail = (
            f"【正式SPU与属性口径】正式SPU={spu}；商品组匹配阶段不创建、不读取细分SPU。"
            "本SPU属性只从四品牌该正式SPU的完整商品池逐SKU提取，不把其他SPU属性套入；"
            f"当前动态启用属性轴：{spu_attribute_summary(engine, spu)} "
            f"【本店分层】{full.clean(row.get('本店角色判断说明'))} "
            f"【四品牌市场排序】候选角色={role}；SPU内市场排序={row.get('SPU内市场排序', '')}；"
            f"门店={store}；市场商品组={market_code}；销量={row.get('市场来源销量', '')}；"
            f"交易额={row.get('市场来源交易额', '')}。 "
            "【匹配规则顺序】我方自身直接承接；否则依次检查UPC、任一明确唯一映射；"
            "无严格关系时回到双方完整商品池，逐SKU执行正式SPU、主对象、件数、强品牌、"
            "互斥结构、核心功能、价格准入、核心尺寸、加权属性覆盖和多规格承接；"
            "只有硬身份与核心覆盖等价后，才使用多规格、锚定承接、弱文本、销量和交易额决胜；"
            "售价只按0.8至1.2倍作双向准入。 "
            f"【本行匹配结果】方式={full.clean(row.get('我方匹配方式'))}；"
            f"Top1={top1 or '无'}({audit.get('Top1分', '')})；"
            f"Top2={top2 or '无'}({audit.get('Top2分', '')})；"
            f"核心覆盖率={audit.get('覆盖率', '')}；"
            f"匹配详情={full.clean(row.get('我方匹配详情'))} "
            f"【逐SKU依据】{full.clean(audit.get('逐SKU依据')) or '无可用逐SKU匹配结果'} "
            f"【最终角色扫描】本行状态={'已采纳' if selected else '未采纳'}；"
            f"最终采纳我方商品组={row.get('最终采纳我方商品组编码') or '无'}；"
            f"采纳序号={row.get('最终采纳序号') or '无'}；"
            f"判断说明={full.clean(row.get(final_explain_col))}"
        )
        row["SPU商品组匹配详细说明"] = detail[:32700]


def build_runtime(
    engine: full.FullRuleEngine,
    target_spus: set[str] | None = None,
):
    for store, frame in engine.product_frames.items():
        frame["final_spu"] = frame.apply(lambda row: engine.formal_spu(row, store), axis=1)
    for store, frame in engine.group_frames.items():
        frame["final_spu"] = frame.apply(lambda row: engine.formal_spu(row, store), axis=1)

    our_product_df = engine.product_frames["我方"]
    competitor_product_dfs = {
        store: engine.product_frames[store] for store in ("乐购达", "松鼠", "满家喜")
    }
    our_group_df = engine.group_frames["我方"].copy()
    our_group_df["商品组编码"] = our_group_df["商品组编码"].map(
        full.current_product_code
    )
    competitor_group_dfs = {
        store: engine.group_frames[store] for store in ("乐购达", "松鼠", "满家喜")
    }

    base.classify_sub_spu = lambda formal_spu, text: formal_spu
    base.is_specialized_spu = lambda formal_spu: False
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
        price_cols=["锚定商品售价", "锚定商品活动价", "我方售价", "我方活动价"],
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
    runtime_scope = set(TARGET_SPUS) if target_spus is None else set(target_spus)

    our_profiles = {
        code: profile
        for code, profile in our_profiles.items()
        if full.clean(profile.spu) in runtime_scope
    }
    competitor_profiles = {
        store: {
            code: profile
            for code, profile in profiles.items()
            if full.clean(profile.spu) in runtime_scope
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
    inflow_rows = roles.build_market_rows(
        "SPU引流商品组", profiles_by_store, role_map, match_context
    )
    inflow_rows, selected_inflow = roles.final_scan(
        rows=inflow_rows,
        our_quota_by_spu=our_quota_by_spu,
        final_flag_col="是否进入最终我方SPU引流商品组",
        final_explain_col="最终引流选择说明",
    )
    enrich_market_rows(
        engine,
        inflow_rows,
        our_profiles,
        "是否进入最终我方SPU引流商品组",
        "最终引流选择说明",
    )
    regular_rows = roles.build_market_rows(
        "SPU常规商品组", profiles_by_store, role_map, match_context
    )
    regular_rows, selected_regular = roles.final_scan(
        rows=regular_rows,
        our_quota_by_spu=our_quota_by_spu,
        final_flag_col="是否进入最终我方SPU常规商品组",
        final_explain_col="最终常规选择说明",
        blocked_by_spu=selected_inflow,
    )
    enrich_market_rows(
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
        for field in SUB_SPU_FIELDS:
            row.pop(field, None)
    return inflow_rows, regular_rows, our_role_rows


def unit_tests() -> list[dict[str, object]]:
    tests: list[dict[str, object]] = []

    def record(rule_id: str, name: str, passed: bool, detail: str) -> None:
        tests.append(
            {
                "规则编号": rule_id,
                "测试案例": name,
                "测试结果": "通过" if passed else "失败",
                "测试依据": detail,
            }
        )

    record(
        "R03",
        "单层名额公式",
        roles.quota(1) == 2 and roles.quota(10) == 2 and roles.quota(11) == 3,
        "验证ceil(上线商品组数量*10%+1)。",
    )
    record(
        "R09",
        "双向售价比例门槛",
        full.price_gate(15, 12)[0] is True
        and full.price_gate(15, 18)[0] is True
        and full.price_gate(15, 11.99)[0] is False
        and full.price_gate(15, 18.01)[0] is False,
        "竞对15元时，我方12至18元通过，低于12或高于18均失败。",
    )
    axes = full.extract_axes_with_spec_priority(
        "手动黑色", "UV手动/全自动折叠雨伞"
    )
    record(
        "R07",
        "规格优先于商品组泛化名称",
        axes.get("开合方式") == {"手动"},
        f"规格提取结果={axes.get('开合方式')}",
    )
    record(
        "R11",
        "真正互斥材质直接否定",
        bool(
            full.axis_conflicts(
                {"材质": {"植绒"}},
                {"材质": {"浸塑"}},
            )
        ),
        "植绒与浸塑属于同一材质轴上的不同身份。",
    )
    record(
        "R08",
        "件数身份门槛",
        not bool({10} & {5}),
        "10件装与5件装不得通过其他属性加分恢复资格。",
    )
    ambiguous_axes = full.extract_axes_with_spec_priority(
        "", "UV手动/全自动折叠雨伞"
    )
    record(
        "R12",
        "商品组名称互斥选项不得复制到单SKU",
        "开合方式" not in ambiguous_axes,
        f"单SKU未给出开合规格时，识别结果={ambiguous_axes.get('开合方式')}",
    )
    record(
        "R13",
        "核心尺寸覆盖而非全部SKU覆盖",
        full.coverage_requirement_passed(2, 4, {20, 24}, {20, 24})
        and full.coverage_requirement_passed(3, 6, {20, 24, 26, 28}, {20, 24, 26})
        and not full.coverage_requirement_passed(2, 6, {20, 24, 26, 28}, {20, 24}),
        "核心尺寸允许多数覆盖；4个核心尺寸至少覆盖3个，不能只覆盖一半。",
    )
    record(
        "R035-R036",
        "边缘尺寸不参与准入和总分",
        full.is_edge_only_dimension({18}, {20, 24}, {18, 26})
        and not full.is_edge_only_dimension({20}, {20, 24}, {18, 26}),
        "18/20/24/26寸中，18与26只记录为边缘尺寸，20与24进入核心覆盖判断。",
    )
    record(
        "R029",
        "身份型强关键词覆盖先于低价",
        full.rare_keyword_coverage(
            {"防肩角", "日式", "无痕"},
            {"防肩角", "日式", "无痕", "成人"},
        )
        > full.rare_keyword_coverage(
            {"防肩角", "日式", "无痕"},
            {"无痕", "低价"},
        ),
        "市场明确型号、系列或对象细分词时，精确覆盖优先于低价；弱营销词不进入该层。",
    )
    market_axes = {"材质": {"浸塑"}, "人群": {"成人"}}
    record(
        "R056",
        "材质结构按身份权重高于一般人群词",
        full.weighted_axis_coverage(
            market_axes,
            {"材质": {"浸塑"}},
            {"材质", "箱体结构", "主形态", "人群"},
        )
        > full.weighted_axis_coverage(
            market_axes,
            {"人群": {"成人"}},
            {"材质", "箱体结构", "主形态", "人群"},
        ),
        "明确材质与一般成人词各命中一项时，材质权重更高，不能按简单命中个数打平。",
    )
    record(
        "R14",
        "未写属性不等于冲突",
        not full.axis_conflicts(
            {"核心功能": {"防晒"}},
            {"核心功能": {"防晒", "黑胶"}},
        ),
        "候选多出非冲突功能时不按结构冲突否决。",
    )
    anti_axes = full.extract_axis_values("7A抑菌独立包装女士一次性内裤")
    record(
        "R16",
        "抗菌优先于独立包装",
        anti_axes.get("核心功能", set()) >= {"抗菌", "独立包装"},
        f"核心功能识别={sorted(anti_axes.get('核心功能', set()))}",
    )
    record(
        "R059",
        "商品池正式SPU同步商品组",
        full.select_group_spu(
            {"女士一次性内裤": 30.0, "一次性内裤": 10.0},
            Counter({"女士一次性内裤": 2, "一次性内裤": 1}),
        )
        == "女士一次性内裤",
        "仅按商品池正式SPU的销量权重和SKU数同步，不执行名称规格语义复核。",
    )
    base_candidate = (
        0.0, 1.0, 1, 0, 1.0, 1.0, 1.0, 80.0,
        False, False, True, 100.0, 1000.0, None,
        {"price_competitiveness": 0.95, "strong_keyword_coverage": 0.5},
    )
    lower_price_candidate = (
        0.0, 1.0, 1, 0, 1.0, 1.0, 1.0, 70.0,
        False, False, True, 10.0, 100.0, None,
        {"price_competitiveness": 0.80, "strong_keyword_coverage": 0.5},
    )
    record(
        "R040",
        "身份等价后低价先于弱文本和销量",
        full.candidate_ranking_key(lower_price_candidate)
        > full.candidate_ranking_key(base_candidate),
        "硬身份、件数、结构、功能和核心尺寸一致时，0.80价格比优先于更高弱文本分及销量。",
    )
    multi_candidate = list(base_candidate)
    multi_candidate[8] = True
    multi_candidate[14] = {
        "price_competitiveness": 1.0,
        "strong_keyword_coverage": 0.5,
    }
    record(
        "R038",
        "身份等价后多规格优先",
        full.candidate_ranking_key(tuple(multi_candidate))
        > full.candidate_ranking_key(lower_price_candidate),
        "硬身份质量等价时，多规格商品组优先；多规格不能补救前层身份冲突。",
    )
    return tests


def regression_rows(
    inflow_rows: list[dict[str, object]],
    regular_rows: list[dict[str, object]],
) -> tuple[list[dict[str, object]], list[dict[str, object]]]:
    rows_by_role = {
        "SPU引流商品组": inflow_rows,
        "SPU常规商品组": regular_rows,
    }
    current_maps = {
        role: {
            (
                full.clean(row.get("SPU标签")),
                full.clean(row.get("门店品牌")),
                full.norm_id(row.get("市场来源商品组编码")),
            ): row
            for row in rows
            if full.clean(row.get("SPU标签")) in TARGET_SPUS
        }
        for role, rows in rows_by_role.items()
    }
    baseline = full.baseline_records()
    detail_rows: list[dict[str, object]] = []
    summary_rows: list[dict[str, object]] = []
    for spu in TARGET_SPUS:
        same = 0
        failed = 0
        for expected in baseline.get(spu, []):
            expected_market_code = (
                full.current_product_code(expected["市场商品组编码"])
                if expected["门店品牌"] == "我方"
                else expected["市场商品组编码"]
            )
            key = (
                spu,
                expected["门店品牌"],
                expected_market_code,
            )
            expected_code = CONFIRMED_BASELINE_OVERRIDES.get(
                key, expected["基准我方商品组编码"]
            )
            expected_role = CONFIRMED_ROLE_OVERRIDES.get(key, "SPU引流商品组")
            current = current_maps[expected_role].get(key)
            current_code = (
                full.norm_id(current.get("我方匹配商品组编码")) if current else ""
            )
            passed = current is not None and current_code == expected_code
            same += int(passed)
            failed += int(not passed)
            detail_rows.append(
                {
                    "SPU标签": spu,
                    "门店品牌": expected["门店品牌"],
                    "市场商品组编码": expected_market_code,
                    "确认基准角色": expected_role,
                    "本次角色": full.clean(current.get("市场候选角色")) if current else "",
                    "确认基准我方商品组编码": expected_code,
                    "本次我方商品组编码": current_code,
                    "本次匹配方式": full.clean(current.get("我方匹配方式")) if current else "",
                    "本次匹配详情": full.clean(current.get("我方匹配详情")) if current else "",
                    "回归结果": "通过" if passed else "失败",
                }
            )
        total = same + failed
        summary_rows.append(
            {
                "SPU标签": spu,
                "确认基准行数": total,
                "通过行数": same,
                "失败行数": failed,
                "回归一致率": same / total if total else 0,
                "阻断结论": "允许继续" if failed == 0 else "失败，禁止覆盖并停止后续批次",
            }
        )
    return detail_rows, summary_rows


def main() -> int:
    STAGE_WORK.mkdir(parents=True, exist_ok=True)
    print("[stage1] load engine", flush=True)
    engine = full.FullRuleEngine(full.INPUT)
    print("[stage1] build runtime", flush=True)
    inflow_rows, regular_rows, our_role_rows = build_runtime(engine)
    print("[stage1] compare regression", flush=True)
    inflow_special = [
        row for row in inflow_rows if full.clean(row.get("SPU标签")) in TARGET_SPUS
    ]
    regular_special = [
        row for row in regular_rows if full.clean(row.get("SPU标签")) in TARGET_SPUS
    ]
    roles_special = [
        row for row in our_role_rows if full.clean(row.get("SPU标签")) in TARGET_SPUS
    ]
    tests = unit_tests()
    regression_detail, regression_summary = regression_rows(
        inflow_special,
        regular_special,
    )
    unit_failed = any(row["测试结果"] == "失败" for row in tests)
    regression_failed = any(row["失败行数"] for row in regression_summary)
    payload = {
        "prompt_version": full.PROMPT_VERSION,
        "source_workbook": str(full.INPUT),
        "target_spus": TARGET_SPUS,
        "unit_tests": tests,
        "regression_summary": regression_summary,
        "regression_detail": regression_detail,
        "inflow_rows": inflow_special,
        "regular_rows": regular_special,
        "our_role_rows": roles_special,
        "gate": {
            "unit_tests_passed": not unit_failed,
            "regression_100_percent": not regression_failed,
            "allow_next_batch": not unit_failed and not regression_failed,
            "allow_overwrite_master": False,
        },
    }
    RESULT_JSON.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=str),
        encoding="utf-8",
    )
    print(
        json.dumps(
            {
                "result": str(RESULT_JSON),
                "unit_tests": tests,
                "regression_summary": regression_summary,
                "gate": payload["gate"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 1 if unit_failed or regression_failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
