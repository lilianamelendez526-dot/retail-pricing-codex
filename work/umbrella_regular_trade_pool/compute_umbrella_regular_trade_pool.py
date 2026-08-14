from __future__ import annotations

import json
import sys
from collections import defaultdict
from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]
SNAPSHOT = ROOT / "input" / "spu_group_snapshot"
OUTPUT_DIR = ROOT / "outputs" / "spu_group_roles"
OUTPUT_JSON = OUTPUT_DIR / "umbrella_regular_role_result.json"
TARGET_SPU = "雨伞"

sys.path.insert(0, str(SNAPSHOT))
sys.path.insert(0, str(ROOT / "scripts"))

import build_all_spu_group_labels_full_rules as full  # noqa: E402
import build_spu_group_role_outputs as roles  # noqa: E402
import build_spu_inflow_match_detail as base  # noqa: E402


def number(value: object) -> float:
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def prepare_runtime(engine: full.FullRuleEngine) -> dict[str, object]:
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
        if full.clean(profile.spu) == TARGET_SPU
    }
    competitor_profiles = {
        store: {
            code: profile
            for code, profile in profiles.items()
            if full.clean(profile.spu) == TARGET_SPU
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
    return {
        "profiles_by_store": profiles_by_store,
        "role_map": role_map,
        "our_quota_by_spu": our_quota_by_spu,
        "match_context": match_context,
        "our_profiles": our_profiles,
    }


def match_market_row(
    row: dict[str, object],
    match_context: dict[str, object],
) -> None:
    match_code, match_name, match_method, match_detail = roles.match_to_our_group(
        row=row,
        our_candidates_by_spu=match_context["our_candidates_by_spu"],
        our_profiles=match_context["our_profiles"],
        competitor_profile_map=match_context["competitor_profiles"],
        competitor_group_products=match_context["competitor_group_products"],
        le_reverse=match_context["le_reverse"],
        le_raw_reverse=match_context["le_raw_reverse"],
        name_reverse=match_context["name_reverse"],
        token_freq_by_spu=match_context["token_freq_by_spu"],
    )
    row["我方匹配商品组编码"] = match_code
    row["我方匹配商品组名称"] = match_name
    row["我方匹配方式"] = match_method
    row["我方匹配详情"] = match_detail


def build_all_online_rows(
    profiles_by_store: dict[str, dict[str, base.GroupProfile]],
    role_map: dict[tuple[str, str], dict[str, object]],
    match_context: dict[str, object],
) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    for store in base.ALL_STORES:
        for profile in profiles_by_store[store].values():
            if not profile.online:
                continue
            meta = role_map.get((store, profile.code))
            if meta is None:
                # Competitor-only SPUs are outside the target store's online
                # SPU capacity pool and must not consume role quotas.
                continue
            row = {
                "SPU标签": profile.spu,
                "门店品牌": store,
                "市场来源商品组编码": profile.code,
                "市场来源商品组编码类型": profile.code_type,
                "市场来源商品组类型": profile.group_type,
                "市场来源商品组名称": roles.group_display_name(profile),
                "市场来源商品组规格": roles.group_display_spec(profile),
                "市场来源销量": profile.sales,
                "市场来源交易额": profile.trade,
                "市场来源补贴率": profile.subsidy_rate,
                "原本店商品组角色": meta["本店商品组角色"],
                "原本店角色排序": meta["本店角色排序"],
                "市场候选角色": "SPU常规商品组（全市场剩余池）",
            }
            match_market_row(row, match_context)
            rows.append(row)
    return rows


def selected_rows(
    rows: list[dict[str, object]], flag: str
) -> list[dict[str, object]]:
    return [row for row in rows if full.clean(row.get(flag)) == "是"]


def selected_index(
    rows: list[dict[str, object]], flag: str
) -> dict[str, dict[str, object]]:
    result: dict[str, dict[str, object]] = {}
    for order, row in enumerate(selected_rows(rows, flag), start=1):
        code = base.norm_id(row.get("我方匹配商品组编码"))
        if code and code not in result:
            result[code] = {
                **row,
                "采纳顺序": row.get("常规采纳顺序") or order,
            }
    return result


def final_scan_with_own_trade_protection(
    rows: list[dict[str, object]],
    our_quota_by_spu: dict[str, int],
    blocked_by_spu: dict[str, set[str]],
) -> tuple[list[dict[str, object]], dict[str, set[str]], dict[str, str]]:
    """Reserve one regular slot by transaction amount before the market scan."""
    selected_by_spu: dict[str, set[str]] = defaultdict(set)
    protected_by_spu: dict[str, str] = {}
    protected_row_ids: set[int] = set()

    own_candidates_by_spu: dict[str, list[dict[str, object]]] = defaultdict(list)
    for row in rows:
        spu = full.clean(row.get("SPU标签"))
        if full.clean(row.get("门店品牌")) != "我方":
            continue
        source_code = base.norm_id(row.get("市场来源商品组编码"))
        matched_code = base.norm_id(row.get("我方匹配商品组编码")) or source_code
        if not matched_code or matched_code in blocked_by_spu.get(spu, set()):
            continue
        if number(row.get("市场来源交易额")) <= 0:
            continue
        own_candidates_by_spu[spu].append(row)

    for spu, candidates in own_candidates_by_spu.items():
        if our_quota_by_spu.get(spu, 0) <= 0:
            continue
        candidates.sort(
            key=lambda row: (
                -number(row.get("市场来源交易额")),
                -number(row.get("市场来源销量")),
                base.norm_id(row.get("市场来源商品组编码")),
            )
        )
        protected_row = candidates[0]
        protected_code = (
            base.norm_id(protected_row.get("我方匹配商品组编码"))
            or base.norm_id(protected_row.get("市场来源商品组编码"))
        )
        if protected_code:
            protected_by_spu[spu] = protected_code
            protected_row_ids.add(id(protected_row))
            selected_by_spu[spu].add(protected_code)

    for row in rows:
        spu = full.clean(row.get("SPU标签"))
        quota = our_quota_by_spu.get(spu, 0)
        code = (
            base.norm_id(row.get("我方匹配商品组编码"))
            or (
                base.norm_id(row.get("市场来源商品组编码"))
                if full.clean(row.get("门店品牌")) == "我方"
                else ""
            )
        )
        blocked = blocked_by_spu.get(spu, set())
        protected_code = protected_by_spu.get(spu, "")

        row["我方高交易额保护商品组编码"] = protected_code
        if quota <= 0:
            row["是否进入最终我方SPU常规商品组"] = "否"
            row["最终常规选择说明"] = f"我方SPU={spu}下无上线商品组，名额为0。"
            continue
        if not code:
            row["是否进入最终我方SPU常规商品组"] = "否"
            row["最终常规选择说明"] = "未找到可承接的我方商品组，不进入最终角色。"
            continue
        if code in blocked:
            row["是否进入最终我方SPU常规商品组"] = "否"
            row["最终常规选择说明"] = f"我方商品组{code}已被引流组占用，本行跳过。"
            continue
        if id(row) in protected_row_ids:
            row["是否进入最终我方SPU常规商品组"] = "是"
            row["常规保护状态"] = "我方最高交易额保护名额"
            row["常规采纳顺序"] = 1
            row["最终常规选择说明"] = (
                f"我方商品组{code}是剔除引流组后、我方剩余上线商品组中"
                "交易额大于0且交易额最高者，使用1个常规保护名额直接选入。"
            )
            continue
        if code == protected_code:
            row["是否进入最终我方SPU常规商品组"] = "否"
            row["常规保护状态"] = "重复命中保护组"
            row["最终常规选择说明"] = (
                f"本行也匹配我方受保护商品组{code}，该商品组已占用1个常规名额；"
                "本行不重复占名额，也不因此自动改选其他候选。"
            )
            continue
        if len(selected_by_spu[spu]) >= quota:
            row["是否进入最终我方SPU常规商品组"] = "否"
            row["最终常规选择说明"] = (
                f"我方SPU={spu}常规组名额已满（{quota}个），本行停止选入。"
            )
            continue
        if code in selected_by_spu[spu]:
            row["是否进入最终我方SPU常规商品组"] = "否"
            row["最终常规选择说明"] = (
                f"我方商品组{code}已在更高交易额候选中入选，本行不重复选入。"
            )
            continue

        selected_by_spu[spu].add(code)
        row["是否进入最终我方SPU常规商品组"] = "是"
        row["常规采纳顺序"] = len(selected_by_spu[spu])
        row["最终常规选择说明"] = (
            f"保护名额后，按SPU={spu}的四品牌剩余上线池交易额降序、销量降序扫描，"
            f"本行为第{len(selected_by_spu[spu])}个选入的我方常规商品组{code}。"
        )

    return rows, selected_by_spu, protected_by_spu


def comparison_rows(
    old_rows: list[dict[str, object]],
    new_rows: list[dict[str, object]],
) -> list[dict[str, object]]:
    old = selected_index(old_rows, "是否进入最终我方SPU常规商品组")
    new = selected_index(new_rows, "是否进入最终我方SPU常规商品组")
    result: list[dict[str, object]] = []
    for code in sorted(set(old) | set(new)):
        old_row = old.get(code, {})
        new_row = new.get(code, {})
        if code in old and code in new:
            if (
                base.norm_id(old_row.get("市场来源商品组编码"))
                == base.norm_id(new_row.get("市场来源商品组编码"))
                and full.clean(old_row.get("门店品牌"))
                == full.clean(new_row.get("门店品牌"))
            ):
                change = "保留"
            else:
                change = "保留但承接来源变化"
        elif code in new:
            change = "新增"
        else:
            change = "移除"
        result.append(
            {
                "变化类型": change,
                "我方商品组编码": code,
                "我方商品组名称": full.clean(
                    new_row.get("我方匹配商品组名称")
                    or old_row.get("我方匹配商品组名称")
                ),
                "原采纳顺序": old_row.get("采纳顺序", ""),
                "新采纳顺序": new_row.get("采纳顺序", ""),
                "原来源门店": old_row.get("门店品牌", ""),
                "原来源商品组编码": old_row.get("市场来源商品组编码", ""),
                "原来源销量": old_row.get("市场来源销量", ""),
                "原来源交易额": old_row.get("市场来源交易额", ""),
                "新来源门店": new_row.get("门店品牌", ""),
                "新来源商品组编码": new_row.get("市场来源商品组编码", ""),
                "新来源原角色": new_row.get("原本店商品组角色", ""),
                "新来源销量": new_row.get("市场来源销量", ""),
                "新来源交易额": new_row.get("市场来源交易额", ""),
                "新匹配方式": new_row.get("我方匹配方式", ""),
                "变化原因": (
                    "新规则先保护剔除引流组后我方剩余上线商品组中交易额最高者，"
                    "其余名额再从四品牌全部剩余上线组按交易额降序、销量降序扫描；"
                    "原规则仅扫描四品牌本店常规组，并按销量降序、交易额降序。"
                ),
            }
        )
    return result


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    engine = full.FullRuleEngine(full.INPUT)
    runtime = prepare_runtime(engine)
    profiles_by_store = runtime["profiles_by_store"]
    role_map = runtime["role_map"]
    quota_by_spu = runtime["our_quota_by_spu"]
    match_context = runtime["match_context"]

    inflow_rows = roles.build_market_rows(
        "SPU引流商品组", profiles_by_store, role_map, match_context
    )
    inflow_rows, selected_inflow = roles.final_scan(
        rows=inflow_rows,
        our_quota_by_spu=quota_by_spu,
        final_flag_col="是否进入最终我方SPU引流商品组",
        final_explain_col="最终引流选择说明",
    )

    old_regular_rows = roles.build_market_rows(
        "SPU常规商品组", profiles_by_store, role_map, match_context
    )
    old_regular_rows, _ = roles.final_scan(
        rows=old_regular_rows,
        our_quota_by_spu=quota_by_spu,
        final_flag_col="是否进入最终我方SPU常规商品组",
        final_explain_col="最终常规选择说明",
        blocked_by_spu=selected_inflow,
    )

    all_online_rows = build_all_online_rows(
        profiles_by_store, role_map, match_context
    )
    inflow_codes = selected_inflow.get(TARGET_SPU, set())
    covered_rows: list[dict[str, object]] = []
    remaining_rows: list[dict[str, object]] = []
    for row in all_online_rows:
        matched_code = base.norm_id(row.get("我方匹配商品组编码"))
        source_is_selected_own = (
            full.clean(row.get("门店品牌")) == "我方"
            and base.norm_id(row.get("市场来源商品组编码")) in inflow_codes
        )
        matched_to_selected_inflow = matched_code in inflow_codes
        if source_is_selected_own or matched_to_selected_inflow:
            row["引流覆盖状态"] = "已被引流覆盖并剔除"
            row["引流覆盖说明"] = (
                f"市场商品组匹配到已确定的我方引流商品组{matched_code or row.get('市场来源商品组编码')}；"
                "不再参与常规组候选。"
            )
            covered_rows.append(row)
        else:
            row["引流覆盖状态"] = "未被引流覆盖"
            row["引流覆盖说明"] = "进入四品牌剩余常规候选池。"
            remaining_rows.append(row)

    remaining_rows.sort(
        key=lambda row: (
            number(row.get("市场来源交易额")),
            number(row.get("市场来源销量")),
        ),
        reverse=True,
    )
    for rank, row in enumerate(remaining_rows, start=1):
        row["剩余池交易额排序"] = rank
        row["SPU内市场排序"] = rank
        row["市场排序"] = rank

    new_regular_rows, selected_regular, protected_regular = (
        final_scan_with_own_trade_protection(
            rows=remaining_rows,
            our_quota_by_spu=quota_by_spu,
            blocked_by_spu=selected_inflow,
        )
    )

    summary = {
        "SPU标签": TARGET_SPU,
        "数据源": str(full.INPUT),
        "我方单层名额": quota_by_spu.get(TARGET_SPU, 0),
        "确定我方引流组数": len(inflow_codes),
        "四品牌上线商品组数": len(all_online_rows),
        "被引流覆盖剔除商品组数": len(covered_rows),
        "剩余常规候选商品组数": len(new_regular_rows),
        "原规则常规候选商品组数": len(old_regular_rows),
        "原最终常规组数": len(
            selected_rows(
                old_regular_rows, "是否进入最终我方SPU常规商品组"
            )
        ),
        "新最终常规组数": len(selected_regular.get(TARGET_SPU, set())),
        "我方高交易额保护商品组编码": protected_regular.get(TARGET_SPU, ""),
        "新规则": (
            "先汇总四品牌全部上线商品组；剔除匹配到已确定我方引流组的全部市场商品组；"
            "先保留1个名额给交易额大于0的我方剩余上线商品组中交易额最高者；"
            "其余名额从剩余池按交易额降序、销量降序扫描，匹配尚未入选引流或常规的"
            "我方商品组；按我方商品组编码去重后选满常规名额。"
        ),
    }
    payload = {
        "summary": summary,
        "inflow_rows": inflow_rows,
        "covered_rows": covered_rows,
        "old_regular_rows": old_regular_rows,
        "new_regular_rows": new_regular_rows,
        "comparison_rows": comparison_rows(old_regular_rows, new_regular_rows),
    }
    OUTPUT_JSON.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, default=str),
        encoding="utf-8",
    )
    print(
        json.dumps(
            {
                "output_json": str(OUTPUT_JSON),
                "summary": summary,
                "comparison": payload["comparison_rows"],
            },
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    main()
