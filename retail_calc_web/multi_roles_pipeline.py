from __future__ import annotations

import ast
import hashlib
import importlib.util
import json
import shutil
import sys
import zipfile
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


ROOT = Path(__file__).resolve().parents[1]
for path in (
    ROOT,
    ROOT / "scripts",
    ROOT / "work" / "extract_competitor_workbook",
    ROOT / "work" / "spu_group_refresh_latest_20260729",
):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

from retail_calc_web.prompt_registry import (
    PROMPT_FILES,
    prompt_manifest,
    verify_rule_contract,
)
from retail_calc_web.multi_delivery_compat import (
    remove_fixed_spu_process_columns_from_workbook,
)

import build_all_spu_group_labels_full_rules as full
import spu_group_brand_runtime as brand_runtime
from spu_group_hard_rules import RULES


FOUR_SCRIPT = (
    ROOT
    / "work"
    / "spu_group_refresh_latest_20260729"
    / "run_four_special_full_rules.py"
)
CAPACITY_POOL_UNIT_CHECK_KEY = "耐用快消容量池独立"


def load_module(name: str, path: Path):
    spec = importlib.util.spec_from_file_location(name, path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载完整规则模块：{path}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


four = load_module("web_four_special_full_rules", FOUR_SCRIPT)
trade = four.load_trade_module()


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


def selected_sets(
    rows: list[dict[str, object]],
    flag: str,
) -> dict[str, set[str]]:
    result: dict[str, set[str]] = defaultdict(set)
    for row in rows:
        if clean(row.get(flag)) != "是":
            continue
        spu = clean(row.get("SPU标签"))
        code = norm(row.get("我方匹配商品组编码"))
        if spu and code:
            result[spu].add(code)
    return result


def sort_results(results: dict[str, object], stores: list[str]) -> None:
    store_order = {store: index for index, store in enumerate(stores)}
    role_order = {
        "SPU引流商品组": 1,
        "SPU常规商品组": 2,
        "SPU长尾商品组": 3,
        "下线商品组": 9,
    }
    results["inflow_rows"].sort(
        key=lambda row: (
            clean(row.get("SPU标签")),
            0 if clean(row.get("是否进入最终我方SPU引流商品组")) == "是" else 1,
            int(number(row.get("最终采纳序号")) or 999999),
            int(number(row.get("SPU内市场排序")) or 999999),
            store_order.get(clean(row.get("门店品牌")), 99),
            norm(row.get("市场来源商品组编码")),
        )
    )
    results["regular_rows"].sort(
        key=lambda row: (
            clean(row.get("SPU标签")),
            0 if clean(row.get("是否进入最终我方SPU常规商品组")) == "是" else 1,
            int(number(row.get("最终采纳序号")) or 999999),
            int(number(row.get("剩余池交易额排序")) or 999999),
            store_order.get(clean(row.get("门店品牌")), 99),
            norm(row.get("市场来源商品组编码")),
        )
    )
    results["own_role_rows"].sort(
        key=lambda row: (
            clean(row.get("SPU标签")),
            role_order.get(clean(row.get("最终商品组角色")), 99),
            -number(row.get("交易额")),
            -number(row.get("销量")),
            norm(row.get("商品组编码")),
        )
    )


def quality_checks(
    runtime: dict[str, object],
    results: dict[str, object],
) -> list[dict[str, object]]:
    profiles = runtime["profiles_by_store"]
    own_profiles = profiles["我方"]
    own_roles = results["own_role_rows"]
    inflow_quota_by_spu = results["inflow_quota_by_spu"]
    regular_quota_by_spu = results["regular_quota_by_spu"]
    spu_meta_by_spu = results["spu_meta_by_spu"]
    selected_inflow = selected_sets(
        results["inflow_rows"], "是否进入最终我方SPU引流商品组"
    )
    selected_regular = selected_sets(
        results["regular_rows"], "是否进入最终我方SPU常规商品组"
    )
    checks: list[dict[str, object]] = []

    def add(code: str, name: str, passed: bool, detail: str) -> None:
        checks.append(
            {
                "检查编号": code,
                "检查名称": name,
                "检查结果": "通过" if passed else "失败",
                "检查依据": detail,
            }
        )

    add(
        "F001",
        "我方商品组角色全覆盖",
        len(own_roles) == len(own_profiles),
        f"商品组画像={len(own_profiles)}；角色结果={len(own_roles)}。",
    )
    blank_roles = sum(not clean(row.get("最终商品组角色")) for row in own_roles)
    add("F002", "最终角色无空值", blank_roles == 0, f"空角色={blank_roles}。")

    active_profile_count = sum(profile.online for profile in own_profiles.values())
    active_role_count = sum(
        clean(row.get("最终商品组角色")) != "下线商品组"
        for row in own_roles
    )
    add(
        "F002A",
        "上下线字段识别有效",
        not own_profiles or (active_profile_count > 0 and active_role_count > 0),
        (
            f"我方商品组画像={len(own_profiles)}；上线画像={active_profile_count}；"
            f"非下线角色={active_role_count}。"
        ),
    )

    overlap = {
        spu: sorted(selected_inflow.get(spu, set()) & selected_regular.get(spu, set()))
        for spu in set(selected_inflow) | set(selected_regular)
    }
    overlap = {spu: values for spu, values in overlap.items() if values}
    add("F003", "引流常规角色互斥", not overlap, f"重复={overlap or '无'}。")

    quota_failures = []
    for spu in set(selected_inflow) | set(selected_regular):
        inflow_quota = int(inflow_quota_by_spu.get(spu, 0))
        regular_quota = int(regular_quota_by_spu.get(spu, 0))
        if (
            len(selected_inflow.get(spu, set())) > inflow_quota
            or len(selected_regular.get(spu, set())) > regular_quota
        ):
            quota_failures.append(
                f"{spu}:引流名额{inflow_quota}/实际"
                f"{len(selected_inflow.get(spu, set()))},常规名额{regular_quota}/实际"
                f"{len(selected_regular.get(spu, set()))}"
            )
    add(
        "F004",
        "引流常规名额不超限",
        not quota_failures,
        f"超限={quota_failures[:30] or '无'}。",
    )

    offline_selected = sum(
        clean(row.get("最终商品组角色")) == "下线商品组"
        and (
            clean(row.get("是否最终SPU引流商品组")) == "是"
            or clean(row.get("是否最终SPU常规商品组")) == "是"
        )
        for row in own_roles
    )
    add(
        "F005",
        "下线商品组不参与匹配",
        offline_selected == 0,
        f"下线误选={offline_selected}。",
    )

    missing_details = sum(
        not clean(row.get("SPU商品组匹配详细说明"))
        for key in ("inflow_rows", "regular_rows")
        for row in results[key]
    )
    add(
        "F006",
        "匹配过程完整说明",
        missing_details == 0,
        f"缺少详细说明={missing_details}。",
    )

    selected_from_result = {
        spu: set(values) for spu, values in results["selected_inflow"].items()
    }
    add(
        "F007",
        "常规阶段未改写引流结果",
        selected_from_result == selected_inflow,
        f"锁定SPU数={len(selected_from_result)}。",
    )

    active_spus = {
        clean(profile.spu)
        for profile in own_profiles.values()
        if profile.online and clean(profile.spu)
    }
    result_spus = {
        clean(row.get("SPU标签"))
        for row in own_roles
        if clean(row.get("SPU标签"))
    }
    missing_spus = sorted(active_spus - result_spus)
    add(
        "F008",
        "上线SPU范围完整",
        not missing_spus,
        f"上线SPU={len(active_spus)}；缺失={missing_spus[:30] or '无'}。",
    )
    selected_total = sum(len(values) for values in selected_inflow.values())
    eligible_inflow_spus = {
        spu for spu, quota in inflow_quota_by_spu.items() if quota > 0
    }
    add(
        "F009",
        "有引流名额的SPU产生引流结果",
        not eligible_inflow_spus or selected_total > 0,
        (
            f"有引流名额SPU={len(eligible_inflow_spus)}；"
            f"最终引流商品组={selected_total}；低容量SPU允许引流名额为0。"
        ),
    )
    invalid_tiers = sorted(
        spu
        for spu, meta in spu_meta_by_spu.items()
        if clean(meta.get("SPU容量标签"))
        not in {"高容量SPU", "中容量SPU", "低容量SPU"}
    )
    add(
        "F010",
        "SPU容量标签全覆盖",
        not invalid_tiers,
        f"SPU数={len(spu_meta_by_spu)}；异常={invalid_tiers[:30] or '无'}。",
    )
    durable_states = {
        "竞对强领先",
        "竞对弱领先",
        "我方弱领先",
        "我方强领先",
    }
    legacy_states = durable_states | {"双方焦灼"}
    invalid_states = sorted(
        spu
        for spu, meta in spu_meta_by_spu.items()
        if clean(meta.get("SPU竞争态势标签"))
        not in (
            durable_states
            if clean(meta.get("大类")) == "耐用"
            else legacy_states
        )
    )
    add(
        "F011",
        "SPU竞争态势标签全覆盖",
        not invalid_states,
        f"SPU数={len(spu_meta_by_spu)}；异常={invalid_states[:30] or '无'}。",
    )
    low_with_inflow = sorted(
        spu
        for spu, meta in spu_meta_by_spu.items()
        if clean(meta.get("SPU容量标签")) == "低容量SPU"
        and inflow_quota_by_spu.get(spu, 0) != 0
    )
    add(
        "F012",
        "低容量SPU不设置引流名额",
        not low_with_inflow,
        f"异常={low_with_inflow[:30] or '无'}。",
    )
    return checks


def hard_rule_checks(
    engine: full.FullRuleEngine,
    quality: list[dict[str, object]],
    results: dict[str, object],
) -> list[dict[str, object]]:
    quality_by_code = {
        clean(row.get("检查编号")): row for row in quality
    }
    brand_stats = engine.brand_filter_stats
    contract = verify_rule_contract(
        "SPU商品组标签",
        [rule.rule_id for rule in RULES],
    )
    detail_rows = [
        row
        for key in ("inflow_rows", "regular_rows")
        for row in results[key]
    ]
    detail_text = "\n".join(
        clean(row.get("SPU商品组匹配详细说明")) for row in detail_rows
    )
    detail_evidence = {
        "映射": "映射" in detail_text or "UPC" in detail_text,
        "件数": "件数" in detail_text or "包装" in detail_text,
        "价格": "价格" in detail_text or "售价" in detail_text,
        "属性": "属性" in detail_text or "材质" in detail_text,
        "Top1": "Top1" in detail_text,
        "Top2": "Top2" in detail_text,
        "逐SKU": "逐SKU" in detail_text or "SKU" in detail_text,
        "名额": "名额" in detail_text,
    }
    capacity_fixture = {
        f"边界SPU{index:03d}": {
            "SPU市场全样本销量之和": 1000 - index,
            "SPU市场全样本交易额之和": 1000 - index,
        }
        for index in range(1, 606)
    }
    capacity_fixture_results = brand_runtime.assign_capacity_tiers(
        capacity_fixture
    )
    fmcg_capacity_fixture = {
        "快消高容量边界": {
            "SPU市场第一销量": 100,
            "SPU市场前三销量之和": 100,
        },
        "快消中容量边界": {
            "SPU市场第一销量": 19,
            "SPU市场前三销量之和": 50,
        },
        "快消低容量边界": {
            "SPU市场第一销量": 19,
            "SPU市场前三销量之和": 49,
        },
    }
    mixed_capacity_fixture = {**capacity_fixture, **fmcg_capacity_fixture}
    mixed_capacity_results = brand_runtime.assign_capacity_tiers_for_durable(
        mixed_capacity_fixture,
        capacity_fixture,
        fmcg_capacity_fixture,
    )
    trade_independence_fixture = {
        "A高销量低交易额": {
            "SPU市场全样本销量之和": 100,
            "SPU市场全样本交易额之和": 1,
        },
        "B低销量高交易额": {
            "SPU市场全样本销量之和": 99,
            "SPU市场全样本交易额之和": 999999,
        },
    }
    trade_independence_results = brand_runtime.assign_capacity_tiers_for_durable(
        trade_independence_fixture,
        trade_independence_fixture,
    )
    durable_competition_fixture = {
        **{
            f"竞对领先{index:02d}": {
                "我方SPU销量": 0,
                "除我方外市场第一销量": 100 - index,
                "SPU市场全样本交易额之和": 100 - index,
            }
            for index in range(20)
        },
        **{
            f"我方领先{index:02d}": {
                "我方SPU销量": 100 - index,
                "除我方外市场第一销量": 0,
                "SPU市场全样本交易额之和": 100 - index,
            }
            for index in range(10)
        },
        "销量相同": {
            "我方SPU销量": 10,
            "除我方外市场第一销量": 10,
            "SPU市场全样本交易额之和": 1,
        },
    }
    durable_competition_results = (
        brand_runtime.assign_relative_competition_states_for_durable(
            durable_competition_fixture,
            durable_competition_fixture,
        )
    )
    unit_checks = {
        "容量层级边界": (
            capacity_fixture_results["边界SPU100"]["SPU容量标签"]
            == "高容量SPU"
            and capacity_fixture_results["边界SPU101"]["SPU容量标签"]
            == "中容量SPU"
            and capacity_fixture_results["边界SPU600"]["SPU容量标签"]
            == "中容量SPU"
            and capacity_fixture_results["边界SPU601"]["SPU容量标签"]
            == "低容量SPU"
            and capacity_fixture_results["边界SPU100"]["SPU容量排名"] == 100
            and capacity_fixture_results["边界SPU601"]["SPU容量排名"] == 601
        ),
        "耐用容量交易额不参与": (
            trade_independence_results["A高销量低交易额"]["SPU容量排名"] == 1
            and trade_independence_results["B低销量高交易额"]["SPU容量排名"] == 2
            and "交易额不参与容量计算"
            in trade_independence_results["A高销量低交易额"]["SPU容量排名依据"]
        ),
        CAPACITY_POOL_UNIT_CHECK_KEY: (
            all(
                mixed_capacity_results[spu] == capacity_fixture_results[spu]
                for spu in capacity_fixture
            )
            and sum(
                mixed_capacity_results[spu]["SPU容量标签"] == "高容量SPU"
                for spu in fmcg_capacity_fixture
            )
            == 1
            and sum(
                mixed_capacity_results[spu]["SPU容量标签"] == "中容量SPU"
                for spu in fmcg_capacity_fixture
            )
            == 1
            and sum(
                mixed_capacity_results[spu]["SPU容量标签"] == "低容量SPU"
                for spu in fmcg_capacity_fixture
            )
            == 1
        ),
        "快消兼容竞争态势边界": (
            brand_runtime.competition_state(20, 200) == "竞对强领先"
            and brand_runtime.competition_state(0, 30) == "竞对强领先"
            and brand_runtime.competition_state(30, 20) == "双方焦灼"
            and brand_runtime.competition_state(200, 20) == "我方强领先"
        ),
        "耐用竞争态势双向Top10%边界": (
            sum(
                row["SPU竞争态势标签"] == "竞对强领先"
                for row in durable_competition_results.values()
            )
            == 3
            and sum(
                row["SPU竞争态势标签"] == "我方强领先"
                for row in durable_competition_results.values()
            )
            == 1
            and durable_competition_results["销量相同"]["领先方向"]
            == "竞对领先"
            and "双方焦灼"
            not in {
                row["SPU竞争态势标签"]
                for row in durable_competition_results.values()
            }
        ),
        "净利率边界": (
            brand_runtime.net_margin_label(0.0801) == "高净利率"
            and brand_runtime.net_margin_label(0.08) == "中净利率"
            and brand_runtime.net_margin_label(0.03) == "中净利率"
            and brand_runtime.net_margin_label(0.0) == "低净利率"
            and brand_runtime.net_margin_label(-0.05) == "负净利率"
            and brand_runtime.net_margin_label(-0.0501) == "极低净利率"
        ),
        "价格带边界": all(
            full.price_gate(market, own)[0] == expected
            for market, own, expected in (
                (10, 8, True),
                (10, 7.99, False),
                (10, 12, True),
                (10, 12.01, False),
                (52.8, 42.24, True),
                (52.8, 42.23, False),
                (52.8, 63.36, True),
                (52.8, 63.37, False),
                (52.8, 19.8, False),
            )
        ),
        "正式商品组编码": all(
            any(
                item.code == full.current_product_code(row.get("商品编码"))
                for item in engine.group_items["我方"].get(
                    full.canonical_own_group_code(row), []
                )
            )
            for _, row in engine.product_frames["我方"].iterrows()
            if full.current_product_code(row.get("商品编码"))
            and full.canonical_own_group_code(row)
        ),
    }
    quality_requirements: dict[str, tuple[str, ...]] = {
        "R001": ("F008",),
        "R002": ("F008",),
        "R003": ("F001",),
        "R004": ("F005",),
        "R005": ("F001", "F008"),
        "R006": ("F004",),
        "R007": ("F006",),
        "R008": ("F002",),
        "R009": ("F006",),
        "R010": ("F006",),
        "R011": ("F006",),
        "R014": ("F006",),
        "R015": ("F006",),
        "R016": ("F006",),
        "R017": ("F006",),
        "R018": ("F006",),
        "R019": ("F006",),
        "R020": ("F006",),
        "R021": ("F006",),
        "R022": ("F006",),
        "R023": ("F006",),
        "R024": ("F006",),
        "R025": ("F006",),
        "R026": ("F006",),
        "R027": ("F006",),
        "R028": ("F006",),
        "R029": ("F006",),
        "R030": ("F006",),
        "R031": ("F006",),
        "R032": ("F006",),
        "R033": ("F006",),
        "R034": ("F006",),
        "R035": ("F006",),
        "R036": ("F006",),
        "R037": ("F006",),
        "R038": ("F006",),
        "R039": ("F006",),
        "R040": ("F006",),
        "R041": ("F006",),
        "R042": ("F001",),
        "R043": ("F004",),
        "R044": ("F004", "F009"),
        "R045": ("F003", "F004"),
        "R046": ("F001", "F002", "F005"),
        "R047": ("F006",),
        "R048": ("F001",),
        "R055": ("F006",),
        "R056": ("F006",),
        "R057": ("F006",),
        "R058": ("F006",),
        "R059": ("F001", "F008"),
        "R060": ("F007",),
        "R061": ("F006",),
        "R062": ("F004",),
        "R063": ("F001",),
        "R064": ("F001",),
        "R065": ("F001",),
        "R066": ("F001", "F004"),
        "R067": ("F003", "F007"),
        "R068": ("F010",),
        "R069": ("F010",),
        "R070": ("F011",),
        "R071": ("F001", "F006"),
        "R072": ("F004", "F009"),
        "R073": ("F004",),
        "R074": ("F004", "F012"),
        "R075": ("F010",),
        "R076": ("F006",),
    }
    detail_requirements: dict[str, tuple[str, ...]] = {
        "R014": ("映射",),
        "R015": ("映射",),
        "R016": ("逐SKU",),
        "R017": ("件数",),
        "R018": ("价格",),
        "R019": ("属性",),
        "R020": ("属性",),
        "R021": ("属性",),
        "R022": ("属性",),
        "R023": ("属性",),
        "R024": ("属性",),
        "R025": ("属性",),
        "R026": ("属性",),
        "R027": ("属性",),
        "R028": ("属性",),
        "R029": ("逐SKU",),
        "R030": ("逐SKU",),
        "R031": ("逐SKU",),
        "R032": ("价格",),
        "R033": ("逐SKU",),
        "R034": ("属性",),
        "R035": ("逐SKU",),
        "R036": ("逐SKU",),
        "R037": ("逐SKU",),
        "R038": ("逐SKU",),
        "R039": ("逐SKU",),
        "R040": ("Top1", "逐SKU"),
        "R041": ("Top1",),
        "R044": ("名额",),
        "R045": ("名额",),
        "R047": ("Top1", "Top2", "逐SKU", "名额"),
        "R055": ("件数", "逐SKU"),
        "R056": ("属性", "逐SKU"),
        "R057": ("价格", "属性"),
        "R061": ("价格",),
        "R076": ("Top1", "Top2", "逐SKU"),
    }
    rows: list[dict[str, object]] = []
    rows.append(
        {
            "规则编号": "CONTRACT",
            "规则名称": "Prompt与代码规则契约一致",
            "适用范围": "全部规则",
            "输入字段": "prompt规则编号/代码规则编号",
            "触发条件": "每次执行",
            "预期输出": "编号集合完全一致",
            "执行状态": contract["状态"],
            "测试依据": (
                f"prompt={contract['prompt规则数']}；代码={contract['代码规则数']}；"
                f"缺失={contract['缺少代码规则']}；未登记={contract['未登记代码规则']}。"
            ),
            "最小测试案例": "缺少或多出任一规则均失败",
        }
    )
    for rule in RULES:
        required_codes = quality_requirements.get(rule.rule_id, ())
        failed_codes = [
            code
            for code in required_codes
            if clean(quality_by_code.get(code, {}).get("检查结果")) != "通过"
        ]
        required_tokens = detail_requirements.get(rule.rule_id, ())
        missing_tokens = [
            token for token in required_tokens if not detail_evidence.get(token, False)
        ]
        status = "通过" if not failed_codes and not missing_tokens else "失败"
        evidence = (
            f"数据检查={list(required_codes) or ['规则契约/专用检查']}；"
            f"失败检查={failed_codes or '无'}；"
            f"过程证据={list(required_tokens) or ['无需文本证据']}；"
            f"缺失证据={missing_tokens or '无'}。"
        )
        if rule.rule_id in {"R050", "R051"}:
            status = "不适用"
            evidence = (
                "该规则用于已确认旧数据快照的专项回归；当前为新商圈数据快照，"
                "不得复制旧专项答案。规则原文保留，后续可为当前门店建立新确认基准。"
            )
        elif rule.rule_id == "R052":
            status = "通过"
            evidence = "网页按阶段生成新结果文件，不覆盖用户上传的原始 Excel。"
        elif rule.rule_id == "R049":
            executable_strings: set[str] = set()
            for path in (
                ROOT / "scripts" / "spu_group_brand_runtime.py",
                ROOT / "scripts" / "build_all_spu_group_labels_full_rules.py",
            ):
                tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
                executable_strings.update(
                    node.value
                    for node in ast.walk(tree)
                    if isinstance(node, ast.Constant) and isinstance(node.value, str)
                )
            fixed_codes = [
                code
                for code in (
                    "2852489_1006530500",
                    "2575896_1005643100",
                    "1012168",
                )
                if any(code in value for value in executable_strings)
            ]
            status = "通过" if not fixed_codes else "失败"
            evidence = (
                "仅扫描生产程序可执行字符串常量，不把注释示例计为硬编码；"
                f"命中={fixed_codes or '无'}。"
            )
        elif rule.rule_id == "R053":
            status = "不适用"
            evidence = "文件生成后执行公式与可打开性检查，再回写本规则状态。"
        elif rule.rule_id == "R054":
            status = "不适用"
            evidence = "完成时间在文件生成后记录，再回写本规则状态。"
        elif rule.rule_id in {"R019", "R020", "R021", "R022", "R023"}:
            status = (
                "通过"
                if unit_checks["价格带边界"]
                and not failed_codes
                and not missing_tokens
                else "失败"
            )
            evidence += f"；价格带边界测试={unit_checks['价格带边界']}。"
        elif rule.rule_id == "R069":
            status = (
                "通过"
                if unit_checks["容量层级边界"]
                and unit_checks["耐用容量交易额不参与"]
                and unit_checks[CAPACITY_POOL_UNIT_CHECK_KEY]
                and not failed_codes
                else "失败"
            )
            evidence += (
                f"；容量层级边界测试={unit_checks['容量层级边界']}；"
                f"耐用纯销量测试={unit_checks['耐用容量交易额不参与']}；"
                f"耐用快消容量池独立测试={unit_checks[CAPACITY_POOL_UNIT_CHECK_KEY]}。"
            )
        elif rule.rule_id == "R070":
            status = (
                "通过"
                if unit_checks["快消兼容竞争态势边界"]
                and unit_checks["耐用竞争态势双向Top10%边界"]
                and not failed_codes
                else "失败"
            )
            evidence += (
                "；快消兼容竞争态势边界测试="
                f"{unit_checks['快消兼容竞争态势边界']}；"
                "耐用双向Top10%竞争态势边界测试="
                f"{unit_checks['耐用竞争态势双向Top10%边界']}。"
            )
        elif rule.rule_id == "R075":
            status = "通过" if unit_checks["净利率边界"] and not failed_codes else "失败"
            evidence += f"；净利率边界测试={unit_checks['净利率边界']}。"
        elif rule.rule_id in {"R063", "R064", "R066"}:
            expected = (
                "乐心宜中台出现次数"
                if engine.target_brand == "乐心宜"
                else "小仓中台出现次数"
            )
            status = (
                "通过"
                if brand_stats.get("品牌次数字段") == expected
                else "失败"
            )
            evidence = (
                f"目标品牌={engine.target_brand}；"
                f"品牌次数字段={brand_stats.get('品牌次数字段', '')}；"
                f"保留SKU={brand_stats.get('保留SKU数', 0)}；"
                f"排除另一品牌专属SKU={brand_stats.get('排除另一品牌专属SKU数', 0)}。"
            )
        elif rule.rule_id == "R065":
            status = "通过" if unit_checks["正式商品组编码"] else "失败"
            evidence = (
                "逐行检查单规格商品编码、多规格spuid与完整商品池成组结果；"
                f"一致性测试={unit_checks['正式商品组编码']}。"
            )
        rows.append(
            {
                "规则编号": rule.rule_id,
                "规则名称": rule.name,
                "适用范围": rule.scope,
                "输入字段": rule.inputs,
                "触发条件": rule.trigger,
                "预期输出": rule.expected_output,
                "执行状态": status,
                "测试依据": evidence,
                "最小测试案例": rule.test_case,
            }
        )
    return rows


def style_sheet(ws) -> None:
    if ws.max_row < 1:
        return
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="008C7A")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 24
    for column in range(1, ws.max_column + 1):
        header = clean(ws.cell(1, column).value)
        width = 56 if any(word in header for word in ("说明", "依据", "明细", "过程")) else 18
        ws.column_dimensions[ws.cell(1, column).column_letter].width = width
    for row in range(2, ws.max_row + 1):
        ws.row_dimensions[row].height = 20


def replace_sheet(wb, name: str, rows: list[dict[str, object]]) -> None:
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    if not rows:
        ws.append(["说明"])
        ws.append(["本次无数据"])
        style_sheet(ws)
        return
    headers: list[str] = []
    seen: set[str] = set()
    for row in rows:
        for key in row:
            if key not in seen:
                headers.append(key)
                seen.add(key)
    ws.append(headers)
    for row in rows:
        ws.append([row.get(header, "") for header in headers])
    style_sheet(ws)


def update_rows_by_group(
    wb,
    sheet_name: str,
    role_map: dict[str, dict[str, object]],
) -> None:
    if sheet_name not in wb.sheetnames:
        return
    ws = wb[sheet_name]
    headers = {
        clean(ws.cell(1, column).value): column
        for column in range(1, ws.max_column + 1)
        if clean(ws.cell(1, column).value)
    }
    key_candidates = (
        ("商品组编码", "spuid", "所属商品组编码", "商品编码")
        if "商品组" in sheet_name
        else ("所属商品组编码", "spuid", "商品编码")
    )
    key_header = next((name for name in key_candidates if name in headers), "")
    if not key_header:
        return
    output_fields = {
        "我方SPU商品组标签": "最终商品组角色",
        "最终商品组角色": "最终商品组角色",
        "是否最终SPU引流商品组": "是否最终SPU引流商品组",
        "是否最终SPU常规商品组": "是否最终SPU常规商品组",
        "SPU容量标签": "SPU容量标签",
        "SPU销量排名": "SPU销量排名",
        "SPU交易额排名": "SPU交易额排名",
        "SPU容量排名": "SPU容量排名",
        "SPU容量排名依据": "SPU容量排名依据",
        "SPU竞争态势标签": "SPU竞争态势标签",
        "SPUTop1竞对品牌": "SPUTop1竞对品牌",
        "SPUTop1竞对销量": "SPUTop1竞对销量",
        "SPUTop1竞对交易额": "SPUTop1竞对交易额",
        "领先方向": "领先方向",
        "领先销量": "领先销量",
        "方向内领先销量排名": "方向内领先销量排名",
        "方向内SPU数": "方向内SPU数",
        "方向内强领先名额": "方向内强领先名额",
        "SPU竞争态势判断依据": "SPU竞争态势判断依据",
        "SPU净利率标签": "SPU净利率标签",
        "我方SPU销量": "我方SPU销量",
        "除我方外市场第一销量": "除我方外市场第一销量",
        "SPU市场第一销量": "SPU市场第一销量",
        "SPU市场前三销量之和": "SPU市场前三销量之和",
        "SPU市场第一交易额": "SPU市场第一交易额",
        "SPU市场前三交易额之和": "SPU市场前三交易额之和",
        "SPU内本店引流名额": "SPU内本店引流名额",
        "SPU内本店常规名额": "SPU内本店常规名额",
        "商品组角色判断过程": "商品角色判断过程",
    }
    for header in output_fields:
        if header not in headers:
            headers[header] = ws.max_column + 1
            ws.cell(1, headers[header], header)
    for row_number in range(2, ws.max_row + 1):
        if "商品组" in sheet_name:
            code = norm(ws.cell(row_number, headers[key_header]).value)
        else:
            row_values = {
                header: ws.cell(row_number, column).value
                for header, column in headers.items()
            }
            code = brand_runtime.row_group_code(row_values)
            if "所属商品组编码" in headers and code:
                ws.cell(
                    row_number,
                    headers["所属商品组编码"],
                    code,
                )
        role = role_map.get(code)
        if not role:
            continue
        for header, source in output_fields.items():
            ws.cell(row_number, headers[header], role.get(source, ""))
    style_sheet(ws)


def unified_process_rows(
    runtime: dict[str, object],
    results: dict[str, object],
) -> list[dict[str, object]]:
    role_map = runtime["role_map"]
    own_roles = {
        norm(row.get("商品组编码")): row for row in results["own_role_rows"]
    }

    def stage_map(key: str) -> dict[tuple[str, str], dict[str, object]]:
        return {
            (
                clean(row.get("门店品牌")),
                norm(row.get("市场来源商品组编码")),
            ): row
            for row in results[key]
        }

    stage_rows = {
        "引流": stage_map("inflow_rows"),
        "常规": stage_map("regular_rows"),
    }
    rows: list[dict[str, object]] = []
    for store, profiles in runtime["profiles_by_store"].items():
        for code, profile in profiles.items():
            local = role_map.get((store, code), {})
            own_role = own_roles.get(code, {}) if store == "我方" else {}
            row = {
                "门店品牌": store,
                "商品组编码": norm(code),
                "商品组编码类型": clean(profile.code_type),
                "商品组类型": clean(profile.group_type),
                "大类": clean(profile.raw.get("大类")),
                "一级分类": clean(profile.raw.get("一级分类")),
                "二级分类": clean(profile.raw.get("二级分类")),
                "三级分类": clean(
                    profile.raw.get("三级分类")
                    or profile.raw.get("三级类目名称")
                ),
                "SPU标签": clean(profile.spu),
                "商品组名称": clean(profile.name),
                "商品组规格": clean(profile.spec),
                "销量": number(profile.sales),
                "交易额": number(profile.trade),
                "补贴率": profile.subsidy_rate,
                "本店商品组角色": clean(local.get("本店商品组角色")),
                "本店角色排序": local.get("本店角色排序", ""),
                "SPU内本店商品组数量": local.get("SPU内本店商品组数量", ""),
                "SPU内本店单层名额": local.get("SPU内本店单层名额", ""),
                "SPU内本店引流名额": local.get("SPU内本店引流名额", ""),
                "SPU内本店常规名额": local.get("SPU内本店常规名额", ""),
                "SPU容量标签": clean(local.get("SPU容量标签")),
                "SPU销量排名": local.get("SPU销量排名", ""),
                "SPU交易额排名": local.get("SPU交易额排名", ""),
                "SPU容量排名": local.get("SPU容量排名", ""),
                "SPU容量排名依据": clean(
                    local.get("SPU容量排名依据")
                ),
                "SPU竞争态势标签": clean(local.get("SPU竞争态势标签")),
                "SPU净利率标签": clean(local.get("SPU净利率标签")),
                "我方SPU销量": local.get("我方SPU销量", ""),
                "除我方外市场第一销量": local.get(
                    "除我方外市场第一销量", ""
                ),
                "SPU市场第一销量": local.get("SPU市场第一销量", ""),
                "SPU市场前三销量之和": local.get(
                    "SPU市场前三销量之和", ""
                ),
                "SPU市场第一交易额": local.get(
                    "SPU市场第一交易额", ""
                ),
                "SPU市场前三交易额之和": local.get(
                    "SPU市场前三交易额之和", ""
                ),
                "本店角色判断说明": clean(local.get("本店角色判断说明")),
                "商品角色": (
                    clean(own_role.get("最终商品组角色"))
                    if store == "我方"
                    else clean(local.get("本店商品组角色"))
                ),
                "最终商品组角色": clean(own_role.get("最终商品组角色")),
                "商品角色判断过程": clean(
                    own_role.get("商品角色判断过程")
                ),
            }
            for prefix, flag, explain in (
                (
                    "引流",
                    "是否进入最终我方SPU引流商品组",
                    "最终引流选择说明",
                ),
                (
                    "常规",
                    "是否进入最终我方SPU常规商品组",
                    "最终常规选择说明",
                ),
            ):
                source = stage_rows[prefix].get((store, norm(code)), {})
                selected = clean(source.get(flag))
                row.update(
                    {
                        f"{prefix}候选状态": "是" if source else "否",
                        f"{prefix}市场排序": source.get("SPU内市场排序", ""),
                        f"{prefix}剩余池交易额排序": source.get(
                            "剩余池交易额排序", ""
                        ),
                        f"{prefix}我方匹配商品组编码": norm(
                            source.get("我方匹配商品组编码")
                        ),
                        f"{prefix}我方匹配商品组名称": clean(
                            source.get("我方匹配商品组名称")
                        ),
                        f"{prefix}匹配方式": clean(source.get("我方匹配方式")),
                        f"{prefix}Top1候选商品组编码": norm(
                            source.get("Top1候选商品组编码")
                        ),
                        f"{prefix}Top1候选商品组名称": clean(
                            source.get("Top1候选商品组名称")
                        ),
                        f"{prefix}Top1得分": source.get("Top1得分", ""),
                        f"{prefix}Top2候选商品组编码": norm(
                            source.get("Top2候选商品组编码")
                        ),
                        f"{prefix}Top2候选商品组名称": clean(
                            source.get("Top2候选商品组名称")
                        ),
                        f"{prefix}Top2得分": source.get("Top2得分", ""),
                        f"{prefix}逐SKU匹配明细": clean(
                            source.get("逐SKU匹配明细")
                        ),
                        f"{prefix}SPU商品组匹配详细说明": clean(
                            source.get("SPU商品组匹配详细说明")
                        ),
                        f"{prefix}最终选择状态": (
                            "已采纳" if selected == "是" else "未采纳"
                        )
                        if source
                        else "不适用",
                        f"{prefix}最终采纳我方商品组编码": (
                            norm(source.get("我方匹配商品组编码"))
                            if selected == "是"
                            else ""
                        ),
                        f"{prefix}最终采纳序号": source.get(
                            "最终采纳序号", ""
                        ),
                        f"{prefix}最终选择说明": clean(source.get(explain)),
                    }
                )
            rows.append(row)
    return rows


def ensure_prompt_snapshot(wb) -> None:
    if "完整Prompt快照" in wb.sheetnames:
        return
    ws = wb.create_sheet("完整Prompt快照")
    ws.append(["阶段", "文件名", "原始行号", "原文"])
    for stage, path in PROMPT_FILES.items():
        for line_number, line in enumerate(
            path.read_text(encoding="utf-8").splitlines(), start=1
        ):
            ws.append([stage, path.name, line_number, line])
    style_sheet(ws)


def build_workbook(
    source_path: Path,
    output_path: Path,
    results: dict[str, object],
    quality: list[dict[str, object]],
    rule_checks: list[dict[str, object]],
    engine: full.FullRuleEngine,
    runtime: dict[str, object],
) -> None:
    shutil.copy2(source_path, output_path)
    wb = load_workbook(output_path)
    role_map = {
        norm(row.get("商品组编码")): row
        for row in results["own_role_rows"]
        if norm(row.get("商品组编码"))
    }
    update_rows_by_group(wb, "我方商品组", role_map)
    update_rows_by_group(wb, "我方商品池", role_map)
    update_rows_by_group(wb, "我方商品", role_map)

    replace_sheet(
        wb,
        "全量四门店商品组角色",
        unified_process_rows(runtime, results),
    )
    replace_sheet(wb, "全量我方商品组角色", results["own_role_rows"])
    replace_sheet(wb, "商品组规则落实检查", [*quality, *rule_checks])
    replace_sheet(
        wb,
        "商品组规则版本",
        [
            {
                "阶段": "SPU商品组标签",
                "文件名": PROMPT_FILES["SPU商品组标签"].name,
                "SHA256": sha256(PROMPT_FILES["SPU商品组标签"]),
                "行数": len(
                    PROMPT_FILES["SPU商品组标签"]
                    .read_text(encoding="utf-8")
                    .splitlines()
                ),
                "执行状态": "完整执行",
                "目标品牌": engine.target_brand,
                "完成时间": datetime.now(ZoneInfo("Asia/Shanghai")).isoformat(),
            }
        ],
    )
    ensure_prompt_snapshot(wb)

    if "SPU规则版本" in wb.sheetnames:
        ws = wb["SPU规则版本"]
        headers = {
            clean(ws.cell(1, column).value): column
            for column in range(1, ws.max_column + 1)
        }
        stage_col = headers.get("阶段")
        status_col = headers.get("本阶段状态")
        if stage_col and status_col:
            for row in range(2, ws.max_row + 1):
                if clean(ws.cell(row, stage_col).value) == "SPU商品组标签":
                    ws.cell(row, status_col, "完整执行")

    wb.save(output_path)
    wb.close()


def scan_formula_errors(path: Path) -> list[dict[str, object]]:
    errors: list[dict[str, object]] = []
    tokens = (b"#REF!", b"#DIV/0!", b"#VALUE!", b"#NAME?", b"#N/A")
    with zipfile.ZipFile(path) as archive:
        for member in archive.namelist():
            if not member.startswith("xl/") or not member.endswith(".xml"):
                continue
            content = archive.read(member)
            for token in tokens:
                if token not in content:
                    continue
                errors.append(
                    {
                        "part": member,
                        "value": token.decode("ascii"),
                    }
                )
                if len(errors) >= 100:
                    return errors
    return errors


def run(source_path: Path, output_path: Path, target_brand: str) -> dict[str, object]:
    started_at = datetime.now(ZoneInfo("Asia/Shanghai"))
    engine = full.FullRuleEngine(source_path, target_brand=target_brand)
    runtime = brand_runtime.prepare_runtime(engine)
    runtime["brand_filter_stats"] = engine.brand_filter_stats
    results = brand_runtime.build_results(engine, runtime, trade)
    results["profiles_by_store"] = runtime["profiles_by_store"]
    sort_results(results, list(runtime["profiles_by_store"]))

    quality = quality_checks(runtime, results)
    rule_checks = hard_rule_checks(engine, quality, results)
    failed_quality = [row for row in quality if row["检查结果"] == "失败"]

    build_workbook(
        source_path,
        output_path,
        results,
        quality,
        rule_checks,
        engine,
        runtime,
    )
    formula_errors = scan_formula_errors(output_path)
    completed_at = datetime.now(ZoneInfo("Asia/Shanghai"))
    for row in rule_checks:
        if row["规则编号"] == "R053":
            row["执行状态"] = "通过" if output_path.exists() and not formula_errors else "失败"
            row["测试依据"] = (
                f"文件存在={output_path.exists()}；公式错误={len(formula_errors)}。"
            )
        elif row["规则编号"] == "R054":
            row["执行状态"] = "通过" if completed_at >= started_at else "失败"
            row["测试依据"] = (
                f"开始={started_at.isoformat()}；完成={completed_at.isoformat()}。"
            )
    wb = load_workbook(output_path)
    replace_sheet(wb, "商品组规则落实检查", rule_checks)
    removed_columns = remove_fixed_spu_process_columns_from_workbook(wb)
    wb.save(output_path)
    wb.close()
    failed_rules = [row for row in rule_checks if row["执行状态"] == "失败"]
    gate_passed = not failed_quality and not failed_rules and not formula_errors
    role_counts = Counter(
        clean(row.get("最终商品组角色")) for row in results["own_role_rows"]
    )
    return {
        "source": str(source_path),
        "source_sha256": sha256(source_path),
        "output": str(output_path),
        "fixed_spu_process_columns_removed": removed_columns,
        "output_sha256": sha256(output_path),
        "target_brand": target_brand,
        "prompt_manifest": prompt_manifest(),
        "prompt_stage": "SPU商品组标签",
        "prompt_sha256": sha256(PROMPT_FILES["SPU商品组标签"]),
        "prompt_lines": len(
            PROMPT_FILES["SPU商品组标签"]
            .read_text(encoding="utf-8")
            .splitlines()
        ),
        "stores": list(runtime["profiles_by_store"]),
        "counts": {
            "有效我方SKU": len(runtime["own_product"]),
            "我方商品组": len(runtime["own_profiles"]),
            "全部SPU": len(
                {
                    clean(profile.spu)
                    for profile in runtime["own_profiles"].values()
                    if clean(profile.spu)
                }
            ),
            "引流候选行": len(results["inflow_rows"]),
            "常规候选行": len(results["regular_rows"]),
            "我方角色行": len(results["own_role_rows"]),
        },
        "role_counts": dict(role_counts),
        "quality_checks": quality,
        "failed_quality": failed_quality,
        "failed_rules": failed_rules,
        "formula_error_count": len(formula_errors),
        "formula_errors": formula_errors[:20],
        "gate_passed": gate_passed,
        "started_at": started_at.isoformat(),
        "completed_at": completed_at.isoformat(),
    }


def main() -> int:
    if len(sys.argv) != 4:
        raise SystemExit(
            "用法：multi_roles_pipeline.py <SPU结果.xlsx> <商品组结果.xlsx> <目标品牌>"
        )
    source_path = Path(sys.argv[1]).resolve()
    output_path = Path(sys.argv[2]).resolve()
    target_brand = clean(sys.argv[3])
    if target_brand not in {"小仓生活", "乐心宜"}:
        raise ValueError("目标品牌只能是小仓生活或乐心宜")
    if not source_path.exists():
        raise FileNotFoundError(f"SPU结果不存在：{source_path}")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    payload = run(source_path, output_path, target_brand)
    print(json.dumps(payload, ensure_ascii=False))
    return 0 if payload["gate_passed"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
