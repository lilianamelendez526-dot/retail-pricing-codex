from __future__ import annotations

import json
import os
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

from retail_calc_web.split_delivery_workbook import split_delivery_workbook
from retail_calc_web.subsidy_comparison_report import build_subsidy_comparison_report
from retail_calc_web.pricing_modes import (
    DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
    fmcg_net_margin_floor_label,
    normalize_fmcg_net_margin_floor_mode,
)


ROOT = Path(__file__).resolve().parents[1]
BASE_SCRIPT = ROOT / "retail_calc_web" / "multi_competitor_pipeline.py"
SPU_SCRIPT = ROOT / "retail_calc_web" / "multi_spu_pipeline.py"
ROLES_SCRIPT = ROOT / "retail_calc_web" / "multi_roles_pipeline.py"
PRICING_SCRIPT = ROOT / "retail_calc_web" / "multi_pricing_pipeline.py"

STAGE_PROGRESS = {
    "base": ("基础数据", 8, 25),
    "spu": ("SPU 标签", 25, 42),
    "roles": ("商品组角色", 42, 62),
    "pricing": ("多竞对活动价", 62, 92),
    "split": ("交付文件整理", 92, 100),
}


def progress_path_from_env() -> Path | None:
    value = os.environ.get("MULTI_PROGRESS_PATH", "").strip()
    return Path(value).resolve() if value else None


def stage_estimates_from_env() -> dict[str, float]:
    defaults = {
        "base": 95.0,
        "spu": 140.0,
        "roles": 110.0,
        "pricing": 460.0,
        "split": 90.0,
    }
    raw = os.environ.get("MULTI_STAGE_ESTIMATES", "").strip()
    if not raw:
        return defaults
    try:
        supplied = json.loads(raw)
    except json.JSONDecodeError:
        return defaults
    if not isinstance(supplied, dict):
        return defaults
    for key in defaults:
        try:
            value = float(supplied.get(key, defaults[key]))
        except (TypeError, ValueError):
            continue
        if value > 0:
            defaults[key] = value
    return defaults


def write_progress(
    progress_path: Path | None,
    *,
    state: str,
    stage_key: str,
    percent: int,
    message: str,
    started_at_epoch: float,
    stage_started_at_epoch: float,
    estimates: dict[str, float],
    **extra: object,
) -> None:
    if progress_path is None:
        return
    label, start_percent, end_percent = STAGE_PROGRESS[stage_key]
    payload: dict[str, object] = {
        "tool": "multi",
        "state": state,
        "stage_key": stage_key,
        "stage_label": label,
        # The upload/validation step is reported by the web process itself.
        "stage_index": list(STAGE_PROGRESS).index(stage_key) + 2,
        "stage_total": len(STAGE_PROGRESS) + 1,
        "percent": percent,
        "stage_start_percent": start_percent,
        "stage_end_percent": end_percent,
        "message": message,
        "started_at_epoch": started_at_epoch,
        "stage_started_at_epoch": stage_started_at_epoch,
        "stage_expected_seconds": estimates.get(stage_key, 0),
        "overall_expected_seconds": 15.0 + sum(estimates.values()),
        "updated_at": datetime.now().astimezone().isoformat(timespec="seconds"),
    }
    payload.update(extra)
    progress_path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = progress_path.with_suffix(progress_path.suffix + ".tmp")
    temp_path.write_text(
        json.dumps(payload, ensure_ascii=False),
        encoding="utf-8",
    )
    temp_path.replace(progress_path)


def announce_stage(
    progress_path: Path | None,
    stage_key: str,
    *,
    started_at_epoch: float,
    estimates: dict[str, float],
) -> float:
    stage_started_at = time.time()
    label, start_percent, _ = STAGE_PROGRESS[stage_key]
    write_progress(
        progress_path,
        state="running",
        stage_key=stage_key,
        percent=start_percent,
        message=f"正在执行{label}",
        started_at_epoch=started_at_epoch,
        stage_started_at_epoch=stage_started_at,
        estimates=estimates,
    )
    return stage_started_at


def complete_stage(
    progress_path: Path | None,
    stage_key: str,
    *,
    started_at_epoch: float,
    stage_started_at_epoch: float,
    estimates: dict[str, float],
) -> None:
    label, _, end_percent = STAGE_PROGRESS[stage_key]
    write_progress(
        progress_path,
        state="running",
        stage_key=stage_key,
        percent=end_percent,
        message=f"{label}已完成",
        started_at_epoch=started_at_epoch,
        stage_started_at_epoch=stage_started_at_epoch,
        estimates=estimates,
    )


def safe_stem(value: str) -> str:
    return Path(value).stem.replace("/", "_").replace("\\", "_")


def parse_json_output(stdout: str) -> dict[str, object]:
    # Stage scripts may print the final payload as pretty-printed, multi-line JSON.
    # Parse the complete output first, then fall back to a trailing JSON block or
    # the legacy single-line format when diagnostic text precedes the payload.
    text = stdout.strip()
    if text:
        try:
            value = json.loads(text)
        except json.JSONDecodeError:
            value = None
        if isinstance(value, dict):
            return value

        decoder = json.JSONDecoder()
        for index, character in enumerate(text):
            if character != "{":
                continue
            try:
                value, end = decoder.raw_decode(text[index:])
            except json.JSONDecodeError:
                continue
            if isinstance(value, dict) and not text[index + end :].strip():
                return value

    for line in reversed(stdout.splitlines()):
        candidate = line.strip()
        if not candidate:
            continue
        try:
            value = json.loads(candidate)
        except json.JSONDecodeError:
            continue
        if isinstance(value, dict):
            return value
    return {}


def format_gate_failure_details(result: dict[str, object], limit: int = 5) -> str:
    """Return concise rule-level failure details for the progress page."""
    details: list[str] = []
    failed_rules = result.get("failed_rules", [])
    if isinstance(failed_rules, list):
        for row in failed_rules[:limit]:
            if not isinstance(row, dict):
                continue
            subject = str(row.get("对象", "")).strip()
            rule = str(row.get("规则或指标", "")).strip()
            explanation = str(row.get("说明", "")).strip()
            prefix = "/".join(value for value in (subject, rule) if value)
            detail = f"{prefix}：{explanation}" if prefix else explanation
            if detail:
                details.append(detail[:500])
    formula_errors = result.get("formula_errors", [])
    if isinstance(formula_errors, list) and formula_errors:
        details.append(f"公式错误样例：{formula_errors[0]}")
    return "；".join(details)


def pricing_gate_failure_detail(summary: dict[str, object]) -> str:
    """Return concise, user-facing reasons for a failed pricing gate."""
    details: list[str] = []

    rule_failed = int(summary.get("rule_failed_sku", 0) or 0)
    if not bool(summary.get("all_applicable_rules_passed")) or rule_failed:
        check_failed = int(summary.get("rule_failed_check_sku", rule_failed) or 0)
        check_details = summary.get("rule_failed_check_details")
        failed_labels = []
        if isinstance(check_details, list):
            for item in check_details:
                if not isinstance(item, dict):
                    continue
                rule_id = str(item.get("规则编号", "")).strip()
                rule_name = str(item.get("规则名称", "")).strip()
                failed_count = int(item.get("失败SKU数", 0) or 0)
                failed_labels.append(
                    f"{rule_id}{rule_name}={failed_count}个SKU"
                )
        if failed_labels:
            details.append(f"活动价规则校验失败（{'；'.join(failed_labels)}）")
        else:
            details.append(f"活动价规则校验失败SKU={check_failed}")

    reference_quality = summary.get("activity_reference_write_quality")
    if isinstance(reference_quality, dict) and reference_quality.get("状态") != "通过":
        reference_parts = []
        for key in (
            "字段不一致行数",
            "参考关系矛盾行数",
            "商品组已匹配但活动价未承接行数",
        ):
            value = int(reference_quality.get(key, 0) or 0)
            if value:
                reference_parts.append(f"{key}={value}")
        suffix = "，".join(reference_parts) or "状态未通过"
        details.append(f"活动价参考关系核验失败（{suffix}）")

    reporting_quality = summary.get("reporting_write_quality")
    if isinstance(reporting_quality, dict) and reporting_quality.get("状态") != "通过":
        failed_layers = []
        layers = reporting_quality.get("各层汇总")
        if isinstance(layers, dict):
            failed_layers = [
                str(name)
                for name, value in layers.items()
                if isinstance(value, dict) and value.get("状态") != "通过"
            ]
        suffix = "、".join(failed_layers) if failed_layers else "写入结果与内存汇总不一致"
        details.append(f"报表汇总核验失败（{suffix}）")

    simplified_quality = summary.get("simplified_write_quality")
    if isinstance(simplified_quality, dict) and simplified_quality.get("状态") != "通过":
        mismatch = int(simplified_quality.get("字段不一致数", 0) or 0)
        details.append(f"简化版写回核验失败（字段不一致={mismatch}）")

    formula_error_count = sum(
        int(summary.get(key, 0) or 0)
        for key in (
            "formula_error_count",
            "audit_formula_error_count",
            "simplified_formula_error_count",
        )
    )
    if formula_error_count:
        details.append(f"Excel公式错误={formula_error_count}")

    return "；".join(details) or "未记录具体失败项，请查看任务目录中的04_pricing_summary.json"


def run_stage(
    label: str,
    args: list[str],
    *,
    timeout: int,
) -> tuple[dict[str, object], float]:
    started = time.monotonic()
    execution = subprocess.run(
        [sys.executable, *args],
        cwd=str(ROOT),
        env={**os.environ, "PYTHONPATH": str(ROOT)},
        text=True,
        capture_output=True,
        timeout=timeout,
        check=False,
    )
    duration = round(time.monotonic() - started, 3)
    if execution.returncode != 0:
        raw_error = (
            execution.stderr.strip()
            or execution.stdout.strip()
            or f"{label}执行失败"
        )
        lines = [line.strip() for line in raw_error.splitlines() if line.strip()]
        detail = lines[-1] if lines else raw_error
        raise RuntimeError(f"{label}未完成：{detail}")
    return parse_json_output(execution.stdout), duration


def run_all(
    config_path: Path,
    searchwords_path: Path,
    output_path: Path,
    audit_path: Path,
    target_brand: str,
    city: str,
    summary_path: Path,
) -> dict[str, object]:
    started_at_epoch = time.time()
    progress_path = progress_path_from_env()
    estimates = stage_estimates_from_env()
    work_dir = output_path.parent
    work_dir.mkdir(parents=True, exist_ok=True)
    config = json.loads(config_path.read_text(encoding="utf-8"))
    store_name = str(config.get("store_name", "门店")).strip() or "门店"
    output_format = str(config.get("output_format", "durable_upload")).strip()
    if output_format not in {"detailed", "simplified", "durable_upload"}:
        raise ValueError("输出格式只能选择详细版、简化版或耐用上传版")
    direct_output_format = output_format in {"simplified", "durable_upload"}
    direct_output_key = (
        "durable_upload_output"
        if output_format == "durable_upload"
        else "simplified_output"
    )
    fmcg_net_margin_floor_mode = normalize_fmcg_net_margin_floor_mode(
        config.get(
            "fmcg_net_margin_floor_mode",
            DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
        )
    )
    manual_activity_path = str(config.get("manual_activity_prices", "")).strip()
    beijing_activity_path = str(config.get("beijing_activity_prices", "")).strip()
    if not beijing_activity_path or not Path(beijing_activity_path).is_file():
        raise ValueError("系统内置北京活动价底表缺失")
    delivery_stamp = (
        str(config.get("delivery_stamp", "")).strip()
        or datetime.now().strftime("%m%d_%H%M")
    )
    prefix = safe_stem(f"{target_brand}_{city}_{store_name}")

    base_path = work_dir / f"01_{prefix}_多竞对基础商品池商品组.xlsx"
    spu_path = work_dir / f"02_{prefix}_完整SPU标签结果.xlsx"
    roles_path = work_dir / f"03_{prefix}_完整商品组角色结果.xlsx"
    pricing_summary_path = work_dir / "04_pricing_summary.json"

    stage_started_at = announce_stage(
        progress_path,
        "base",
        started_at_epoch=started_at_epoch,
        estimates=estimates,
    )
    base_result, base_seconds = run_stage(
        "第1步基础数据",
        [str(BASE_SCRIPT), str(config_path), str(base_path)],
        timeout=1800,
    )
    if not base_path.exists():
        raise RuntimeError("第1步基础数据未完成：没有生成基础商品池商品组 Excel")
    complete_stage(
        progress_path,
        "base",
        started_at_epoch=started_at_epoch,
        stage_started_at_epoch=stage_started_at,
        estimates=estimates,
    )

    stage_started_at = announce_stage(
        progress_path,
        "spu",
        started_at_epoch=started_at_epoch,
        estimates=estimates,
    )
    spu_result, spu_seconds = run_stage(
        "第2步SPU标签",
        [str(SPU_SCRIPT), str(base_path), str(searchwords_path), str(spu_path)],
        timeout=7200,
    )
    if not spu_path.exists():
        raise RuntimeError("第2步SPU标签未完成：没有生成完整 SPU 标签 Excel")
    if not bool(spu_result.get("gate_passed")):
        failure_details = format_gate_failure_details(spu_result)
        raise RuntimeError(
            "第2步SPU标签质量门禁未通过，流程已停止，未执行商品组角色和活动价"
            + (f"。失败明细：{failure_details}" if failure_details else "")
        )
    complete_stage(
        progress_path,
        "spu",
        started_at_epoch=started_at_epoch,
        stage_started_at_epoch=stage_started_at,
        estimates=estimates,
    )

    stage_started_at = announce_stage(
        progress_path,
        "roles",
        started_at_epoch=started_at_epoch,
        estimates=estimates,
    )
    roles_result, roles_seconds = run_stage(
        "第3步商品组角色",
        [str(ROLES_SCRIPT), str(spu_path), str(roles_path), target_brand],
        timeout=14400,
    )
    if not roles_path.exists():
        raise RuntimeError("第3步商品组角色未完成：没有生成完整商品组角色 Excel")
    if not bool(roles_result.get("gate_passed")):
        raise RuntimeError(
            "第3步商品组角色质量门禁未通过，流程已停止，未执行活动价"
        )
    complete_stage(
        progress_path,
        "roles",
        started_at_epoch=started_at_epoch,
        stage_started_at_epoch=stage_started_at,
        estimates=estimates,
    )

    stage_started_at = announce_stage(
        progress_path,
        "pricing",
        started_at_epoch=started_at_epoch,
        estimates=estimates,
    )
    pricing_result, pricing_seconds = run_stage(
        "第4步多竞对活动价",
        [
            str(PRICING_SCRIPT),
            str(roles_path),
            str(output_path),
            str(audit_path),
            target_brand,
            city,
            str(pricing_summary_path),
            manual_activity_path or "-",
            output_format,
            fmcg_net_margin_floor_mode,
            beijing_activity_path,
        ],
        timeout=14400,
    )
    if pricing_summary_path.exists():
        pricing_result = json.loads(
            pricing_summary_path.read_text(encoding="utf-8")
        )
    if direct_output_format:
        direct_output_raw = str(pricing_result.get(direct_output_key, "")).strip()
        if not direct_output_raw or not Path(direct_output_raw).is_file():
            version_label = "耐用上传版" if output_format == "durable_upload" else "简化版"
            raise RuntimeError(
                f"第4步多竞对活动价未完成：{version_label} Excel 缺失"
            )
    elif not output_path.exists() or not audit_path.exists():
        raise RuntimeError("第4步多竞对活动价未完成：正式结果或审计 Excel 缺失")
    if not bool(pricing_result.get("gate_passed")):
        raise RuntimeError(
            "第4步多竞对活动价质量门禁未通过："
            f"{pricing_gate_failure_detail(pricing_result)}。"
            "结果不得作为正式运营结果"
        )
    complete_stage(
        progress_path,
        "pricing",
        started_at_epoch=started_at_epoch,
        stage_started_at_epoch=stage_started_at,
        estimates=estimates,
    )

    stage_started_at = announce_stage(
        progress_path,
        "split",
        started_at_epoch=started_at_epoch,
        estimates=estimates,
    )
    split_monotonic_started = time.monotonic()
    split_result: dict[str, object] = {}
    comparison_result: dict[str, object] = {}
    direct_output = ""
    if direct_output_format:
        direct_output = str(pricing_result.get(direct_output_key, "")).strip()
        if not direct_output or not Path(direct_output).is_file():
            version_label = "耐用上传版" if output_format == "durable_upload" else "简化版"
            raise RuntimeError(f"{version_label}交付文件没有生成")
    else:
        delivery_prefix = safe_stem(f"{store_name}_详细版")
        pool_group_path = output_path.with_name(
            f"{delivery_prefix}_商品池商品组_{delivery_stamp}.xlsx"
        )
        analysis_path = output_path.with_name(
            f"{delivery_prefix}_分析结果_{delivery_stamp}.xlsx"
        )
        split_result = split_delivery_workbook(
            output_path,
            pool_group_path=pool_group_path,
            analysis_path=analysis_path,
        )
        comparison_path = output_path.with_name(
            f"{delivery_prefix}_补贴率净利率净利润对比_{delivery_stamp}.xlsx"
        )
        comparison_result = build_subsidy_comparison_report(
            output_path,
            comparison_path,
        )
    split_seconds = round(time.monotonic() - split_monotonic_started, 3)
    complete_stage(
        progress_path,
        "split",
        started_at_epoch=started_at_epoch,
        stage_started_at_epoch=stage_started_at,
        estimates=estimates,
    )

    summary: dict[str, object] = {
        "gate_passed": True,
        "target_brand": target_brand,
        "city": city,
        "store_name": store_name,
        "output_format": output_format,
        "fmcg_net_margin_floor_mode": fmcg_net_margin_floor_mode,
        "pricing_mode": fmcg_net_margin_floor_label(fmcg_net_margin_floor_mode),
        "final_output": direct_output if direct_output_format else str(output_path),
        "audit_output": "" if direct_output_format else str(audit_path),
        "simplified_output": direct_output if output_format == "simplified" else "",
        "durable_upload_output": direct_output if output_format == "durable_upload" else "",
        "pool_group_output": split_result.get("pool_group_output", ""),
        "analysis_output": split_result.get("analysis_output", ""),
        "comparison_output": comparison_result.get("comparison_output", ""),
        "comparison_result": comparison_result,
        "delivery_split": split_result,
        "stages": {
            "基础数据": {
                "status": "通过",
                "seconds": base_seconds,
                "output": str(base_path),
                "result": base_result,
            },
            "SPU标签": {
                "status": "通过",
                "seconds": spu_seconds,
                "output": str(spu_path),
                "result": spu_result,
            },
            "商品组角色": {
                "status": "通过",
                "seconds": roles_seconds,
                "output": str(roles_path),
                "result": roles_result,
            },
            "多竞对活动价": {
                "status": "通过",
                "seconds": pricing_seconds,
                "output": direct_output if direct_output_format else str(output_path),
                "audit": "" if direct_output_format else str(audit_path),
                "result": pricing_result,
            },
            "交付文件整理": {
                "status": "通过",
                "seconds": split_seconds,
                "outputs": (
                    [direct_output]
                    if direct_output_format
                    else [
                        split_result["pool_group_output"],
                        split_result["analysis_output"],
                        comparison_result["comparison_output"],
                    ]
                ),
            },
        },
        "total_seconds": round(
            base_seconds
            + spu_seconds
            + roles_seconds
            + pricing_seconds
            + split_seconds,
            3,
        ),
    }
    summary_path.write_text(
        json.dumps(summary, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return summary


def main() -> None:
    if len(sys.argv) != 8:
        raise SystemExit(
            "用法：multi_all_pipeline.py 配置.json 搜索词.xlsx "
            "最终结果.xlsx 审计.xlsx 目标品牌 城市 摘要.json"
        )
    config_path = Path(sys.argv[1]).resolve()
    searchwords_path = Path(sys.argv[2]).resolve()
    output_path = Path(sys.argv[3]).resolve()
    audit_path = Path(sys.argv[4]).resolve()
    target_brand = sys.argv[5].strip()
    city = sys.argv[6].strip() or "其他"
    summary_path = Path(sys.argv[7]).resolve()
    if target_brand not in {"小仓生活", "乐心宜"}:
        raise ValueError("目标品牌只能是小仓生活或乐心宜")
    summary = run_all(
        config_path,
        searchwords_path,
        output_path,
        audit_path,
        target_brand,
        city,
        summary_path,
    )
    print(json.dumps(summary, ensure_ascii=False))


if __name__ == "__main__":
    main()
