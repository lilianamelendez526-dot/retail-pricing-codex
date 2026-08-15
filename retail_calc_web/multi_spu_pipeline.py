from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
from collections import defaultdict
from copy import copy
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from retail_calc_web.prompt_registry import (
    PROMPT_FILES,
    prompt_manifest,
    prompt_rule_ids,
    verify_rule_contract,
)
from retail_calc_web.multi_delivery_compat import remove_fixed_spu_process_columns
from retail_calc_web.runtime_assets import resolve_runtime_paths


COMPETITOR_REVIEW_SCRIPT = (
    ROOT
    / "work"
    / "extract_competitor_workbook"
    / "review_competitor_item_group_with_confirmed_logic.py"
)

OWN_POOL_SHEET = "我方商品池"
OWN_GROUP_SHEET = "我方商品组"
OWN_ITEM_ALIAS = "我方商品"
COMPETITOR_SPU_OVERRIDE_PATH = (
    resolve_runtime_paths(project_root=ROOT).internal_inputs_dir
    / "competitor_baselines"
    / "竞对商品组SPU人工复核_0806.xlsx"
)


def clean(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        return text[:-2]
    return text


def load_competitor_spu_overrides(
    path: Path = COMPETITOR_SPU_OVERRIDE_PATH,
) -> dict[str, dict[str, str]]:
    """Load the reviewed brand/group SPU map used after machine labeling."""
    if not path.is_file():
        return {}
    frame = pd.read_excel(path, sheet_name="竞对商品组SPU", dtype=object)
    required = {"竞对品牌", "商品组编码", "人工复核SPU"}
    missing = required - set(frame.columns)
    if missing:
        raise ValueError(f"竞对商品组SPU人工复核基准缺少字段：{sorted(missing)}")

    result: dict[str, dict[str, str]] = defaultdict(dict)
    conflicts: list[str] = []
    for brand, group_code, spu in frame[
        ["竞对品牌", "商品组编码", "人工复核SPU"]
    ].itertuples(index=False):
        brand_key = clean(brand)
        group_key = clean(group_code)
        spu_value = clean(spu)
        if not brand_key or not group_key or not spu_value:
            continue
        previous = result[brand_key].get(group_key)
        if previous and previous != spu_value:
            conflicts.append(f"{brand_key}/{group_key}={previous}|{spu_value}")
            continue
        result[brand_key][group_key] = spu_value
    if conflicts:
        raise ValueError(
            "竞对商品组SPU人工复核基准存在冲突：" + "；".join(conflicts[:20])
        )
    return dict(result)


def apply_competitor_spu_overrides(
    frame: pd.DataFrame,
    brand: str,
    object_type: str,
    overrides: dict[str, dict[str, str]],
) -> tuple[pd.DataFrame, dict[str, int]]:
    """Apply reviewed group SPU without overriding strict own inheritance."""
    out = frame.copy()
    brand_map = overrides.get(brand, {})
    if not brand_map:
        return out, {
            "命中商品组数": 0,
            "命中记录数": 0,
            "与机器SPU不同记录数": 0,
            "严格继承保护记录数": 0,
        }

    if object_type == "商品组":
        if "商品组编码" not in out.columns:
            raise ValueError(f"{brand}-商品组缺少商品组编码，无法继承人工复核SPU")
        group_keys = out["商品组编码"].map(clean)
    elif object_type == "商品池":
        if "商品ID" not in out.columns or "sku_id" not in out.columns:
            raise ValueError(f"{brand}-商品池缺少商品ID或sku_id，无法继承商品组SPU")
        product_ids = out["商品ID"].map(clean)
        fallback = "SKU:" + out["sku_id"].map(clean)
        group_keys = product_ids.where(product_ids.ne(""), fallback)
    else:
        raise ValueError(f"不支持的竞对SPU覆盖对象：{object_type}")

    reviewed = group_keys.map(brand_map).fillna("").map(clean)
    requested_hit = reviewed.ne("")
    strict_evidence = (
        out.get("SPU标签来源", pd.Series("", index=out.index)).map(clean)
        + " "
        + out.get("SPU确认动作", pd.Series("", index=out.index)).map(clean)
        + " "
        + out.get("SPU确认依据", pd.Series("", index=out.index)).map(clean)
    )
    protected = requested_hit & strict_evidence.str.contains("严格继承", na=False)
    hit = requested_hit & ~protected
    original = out["最终SPU标签"].map(clean)
    changed = hit & original.ne(reviewed)
    basis = pd.Series("", index=out.index, dtype=object)
    basis.loc[hit] = [
        f"竞对品牌={brand}；商品组编码={group_key}；人工复核SPU={spu}；"
        "商品组内全部商品自动继承商品组SPU。"
        for group_key, spu in zip(group_keys.loc[hit], reviewed.loc[hit])
    ]
    out.loc[hit, "最终SPU标签"] = reviewed.loc[hit]
    out.loc[hit, "SPU标签来源"] = "人工复核商品组SPU基准"
    out.loc[hit, "SPU确认动作"] = "人工复核覆盖"
    out.loc[hit, "SPU确认依据"] = basis.loc[hit]
    out.loc[hit, "spu详情"] = basis.loc[hit]
    return out, {
        "命中商品组数": int(group_keys.loc[hit].nunique()),
        "命中记录数": int(hit.sum()),
        "与机器SPU不同记录数": int(changed.sum()),
        "严格继承保护记录数": int(protected.sum()),
    }


def split_codes(value: object) -> list[str]:
    return [
        clean(part)
        for part in re.split(r"[\s,，;；|、]+", clean(value))
        if clean(part)
    ]


def unique(values: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for value in values:
        value = clean(value)
        if value and value not in seen:
            result.append(value)
            seen.add(value)
    return result


def ensure_column(frame: pd.DataFrame, name: str, source: str | None = None) -> None:
    if name in frame.columns:
        return
    frame[name] = frame[source] if source and source in frame.columns else ""


def normalize_own_item(frame: pd.DataFrame) -> pd.DataFrame:
    out = frame.copy()
    out.columns = [clean(column) for column in out.columns]
    # The baseline workbook's “建议新spu” column is the confirmed SPU source.
    if "建议新spu" in out.columns:
        out["spu"] = out["建议新spu"]
    ensure_column(out, "三级分类", "三级类目名称")
    ensure_column(out, "交易额", "我方交易额")
    ensure_column(out, "人工spu", "spu")
    ensure_column(out, "新SPU", "spu")
    ensure_column(out, "建议新spu", "spu")
    ensure_column(out, "规格")
    ensure_column(out, "商品名称")
    ensure_column(out, "我方销量")
    ensure_column(out, "商品编码")
    ensure_column(out, "UPC")
    ensure_column(out, "spuid")
    return out


def normalize_own_group(frame: pd.DataFrame) -> pd.DataFrame:
    out = frame.copy()
    out.columns = [clean(column) for column in out.columns]
    # Keep product-group SPU aligned with the confirmed baseline label.
    if "建议新spu" in out.columns:
        out["spu"] = out["建议新spu"]
    ensure_column(out, "三级分类", "三级类目名称")
    ensure_column(out, "交易额", "商品组交易额")
    ensure_column(out, "我方销量", "商品组销量")
    ensure_column(out, "人工spu", "spu")
    ensure_column(out, "新SPU", "spu")
    ensure_column(out, "建议新spu", "spu")
    ensure_column(out, "商品组编码")
    ensure_column(out, "商品编码清单")
    return out


def lock_own_spu(frame: pd.DataFrame, object_name: str) -> pd.DataFrame:
    """Use the baseline workbook SPU verbatim without generating a replacement."""
    out = frame.copy()
    if "spu" not in out.columns:
        raise ValueError(f"{object_name}缺少基准SPU字段“spu”")
    locked = out["spu"].map(clean)
    out["建议新spu"] = locked
    out["新spu判断依据"] = locked.map(
        lambda value: (
            f"基准商品池输入正式SPU锁定为“{value}”；本阶段不重新计算我方SPU。"
            if value
            else "基准商品池输入正式SPU为空；按输入原样锁定为空，本阶段不自动补齐。"
        )
    )
    out["复核状态"] = "基准SPU锁定"
    return out


def own_group_by_item(own_item: pd.DataFrame) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for _, row in own_item.iterrows():
        code = clean(row.get("商品编码"))
        group = clean(row.get("spuid"))
        if code and group:
            mapping[code] = group
    return mapping


def normalize_competitor_item(frame: pd.DataFrame) -> pd.DataFrame:
    out = frame.copy()
    out.columns = [clean(column) for column in out.columns]
    ensure_column(out, "三级分类", "三级类目名称")
    ensure_column(out, "三级类目名称", "三级分类")
    ensure_column(out, "UPC", "upc码")
    ensure_column(out, "规格")
    ensure_column(out, "商品名称")
    ensure_column(out, "sku_id")
    ensure_column(out, "确认后spu标签")

    matched = (
        out["匹配我方商品编码"].map(clean)
        if "匹配我方商品编码" in out.columns
        else pd.Series([""] * len(out), index=out.index)
    )
    out["匹配我方商品编码清单"] = matched
    out["匹配我方唯一商品编码"] = matched.map(
        lambda value: split_codes(value)[0] if len(split_codes(value)) == 1 else ""
    )
    return out


def normalize_competitor_group(
    frame: pd.DataFrame,
    group_by_item: dict[str, str],
) -> pd.DataFrame:
    out = frame.copy()
    out.columns = [clean(column) for column in out.columns]
    ensure_column(out, "三级分类", "三级类目名称")
    ensure_column(out, "展示商品名称", "商品组名称")
    ensure_column(out, "展示商品规格", "商品组规格")
    ensure_column(out, "sku_id清单", "SKU清单")
    ensure_column(out, "确认后spu标签")
    ensure_column(out, "商品组编码")

    matched_codes = (
        out["匹配我方商品编码"].map(clean)
        if "匹配我方商品编码" in out.columns
        else pd.Series([""] * len(out), index=out.index)
    )
    out["匹配我方商品组编码清单"] = matched_codes.map(
        lambda value: "；".join(
            unique([group_by_item.get(code, "") for code in split_codes(value)])
        )
    )
    return out


def run_checked(command: list[str], env: dict[str, str], label: str) -> None:
    execution = subprocess.run(
        command,
        cwd=str(ROOT),
        env=env,
        text=True,
        capture_output=True,
        timeout=1800,
        check=False,
    )
    if execution.returncode != 0:
        raise RuntimeError(
            f"{label}执行失败："
            + (
                execution.stderr.strip()
                or execution.stdout.strip()
                or f"退出码={execution.returncode}"
            )
        )


def load_json(path: Path) -> dict[str, object]:
    return json.loads(path.read_text(encoding="utf-8"))


def build_working_copy(
    source_path: Path,
    working_path: Path,
) -> tuple[list[str], dict[str, pd.DataFrame]]:
    source = pd.read_excel(source_path, sheet_name=None)
    if OWN_POOL_SHEET not in source or OWN_GROUP_SHEET not in source:
        raise ValueError("基础 Excel 必须包含“我方商品池”和“我方商品组”")

    own_item = normalize_own_item(source[OWN_POOL_SHEET])
    own_group = normalize_own_group(source[OWN_GROUP_SHEET])
    group_by_item = own_group_by_item(own_item)

    competitor_names = sorted(
        name.removesuffix("-商品池")
        for name in source
        if name.endswith("-商品池") and name != OWN_POOL_SHEET
    )
    if not competitor_names:
        raise ValueError("基础 Excel 中没有竞对商品池")

    normalized: dict[str, pd.DataFrame] = {
        OWN_ITEM_ALIAS: own_item,
        OWN_GROUP_SHEET: own_group,
    }
    for brand in competitor_names:
        item_sheet = f"{brand}-商品池"
        group_sheet = f"{brand}-商品组"
        if group_sheet not in source:
            raise ValueError(f"缺少与“{item_sheet}”配套的“{group_sheet}”")
        normalized[item_sheet] = normalize_competitor_item(source[item_sheet])
        normalized[group_sheet] = normalize_competitor_group(
            source[group_sheet],
            group_by_item,
        )

    with pd.ExcelWriter(working_path, engine="openpyxl") as writer:
        for sheet_name, frame in normalized.items():
            frame.to_excel(writer, sheet_name=sheet_name, index=False)
    return competitor_names, normalized


def apply_rows_to_frame(
    frame: pd.DataFrame,
    rows: list[dict[str, object]],
    mapping: dict[str, str],
) -> pd.DataFrame:
    if len(frame) != len(rows):
        raise RuntimeError(
            f"结果行数不一致：原数据={len(frame)}，规则结果={len(rows)}"
        )
    out = frame.copy()
    for output_column, payload_key in mapping.items():
        out[output_column] = [clean(row.get(payload_key)) for row in rows]
    return out


def style_sheet(ws, detail_headers: set[str]) -> None:
    if ws.max_row < 1:
        return
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="008C7A")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 24
    headers = {clean(cell.value): cell.column for cell in ws[1]}
    for header, column in headers.items():
        letter = ws.cell(1, column).column_letter
        ws.column_dimensions[letter].width = 55 if header in detail_headers else 18
    for row in range(2, ws.max_row + 1):
        ws.row_dimensions[row].height = 20


def append_result_columns(
    ws,
    frame: pd.DataFrame,
    result_columns: list[str],
) -> None:
    headers = {
        clean(ws.cell(1, column).value): column
        for column in range(1, ws.max_column + 1)
        if clean(ws.cell(1, column).value)
    }
    source_col = max(1, ws.max_column)
    for name in result_columns:
        if name not in headers:
            target_col = ws.max_column + 1
            ws.cell(1, target_col, name)
            source = ws.cell(1, source_col)
            target = ws.cell(1, target_col)
            if source.has_style:
                target.font = copy(source.font)
                target.fill = copy(source.fill)
                target.border = copy(source.border)
                target.alignment = copy(source.alignment)
            headers[name] = target_col
    if len(frame) != ws.max_row - 1:
        raise RuntimeError(
            f"{ws.title}写回前行数不一致：sheet={ws.max_row - 1}，结果={len(frame)}"
        )
    for row_number, (_, row) in enumerate(frame.iterrows(), start=2):
        for name in result_columns:
            ws.cell(row_number, headers[name], row.get(name, ""))
    for name in result_columns:
        letter = ws.cell(1, headers[name]).column_letter
        ws.column_dimensions[letter].width = 58 if "依据" in name or "详情" in name else 22


def add_audit_sheets(
    output_path: Path,
    own_summary: dict[str, object],
    competitor_summaries: dict[str, dict[str, object]],
    result_frames: dict[str, pd.DataFrame],
) -> list[dict[str, object]]:
    wb = load_workbook(output_path)
    for name in ("SPU规则版本", "SPU规则落实检查", "SPU待复核", "完整Prompt快照"):
        if name in wb.sheetnames:
            del wb[name]

    version = wb.create_sheet("SPU规则版本")
    version.append(["阶段", "文件名", "SHA256", "行数", "本阶段状态"])
    for row in prompt_manifest():
        stage = str(row["阶段"])
        version.append(
            [
                stage,
                row["文件名"],
                row["SHA256"],
                row["行数"],
                (
                    "基准输入锁定，本阶段不执行生成规则"
                    if stage == "我方SPU标签"
                    else (
                        "完整执行"
                        if stage == "竞对SPU标签"
                        else "锁定版本，本阶段不执行"
                    )
                ),
            ]
        )

    check_rows: list[dict[str, object]] = []
    checks = wb.create_sheet("SPU规则落实检查")
    checks.append(
        ["对象", "规则或指标", "触发条件/检查范围", "触发行数/检查行数", "状态", "说明"]
    )
    own_prompt_ids = prompt_rule_ids("我方SPU标签")
    bypass_detail = (
        "用户指定我方基准商品池输入SPU为唯一真值；我方SPU生成规则本次不调用，"
        "不得据商品名称、搜索词或历史标签改写。"
    )
    checks.append(
        [
            "我方SPU",
            "执行模式",
            "我方商品池及我方商品组全部记录",
            len(result_frames[OWN_POOL_SHEET]) + len(result_frames[OWN_GROUP_SHEET]),
            "通过",
            f"基准SPU锁定；Prompt规则数={len(own_prompt_ids)}；{bypass_detail}",
        ]
    )
    check_rows.append(
        {
            "对象": "我方SPU",
            "规则或指标": "执行模式",
            "状态": "通过",
            "说明": f"基准SPU锁定；{bypass_detail}",
        }
    )
    for rule_id in own_prompt_ids:
        checks.append(
            [
                "我方SPU",
                rule_id,
                "仅在重新生成我方SPU时触发",
                0,
                "不适用",
                bypass_detail,
            ]
        )
        check_rows.append(
            {
                "对象": "我方SPU",
                "规则或指标": rule_id,
                "状态": "不适用",
                "说明": bypass_detail,
            }
        )

    own_item = result_frames[OWN_POOL_SHEET]
    own_group = result_frames[OWN_GROUP_SHEET]
    for name, frame in ((OWN_POOL_SHEET, own_item), (OWN_GROUP_SHEET, own_group)):
        source_spu = frame["spu"].map(clean)
        output_spu = frame["建议新spu"].map(clean)
        changed = int(source_spu.ne(output_spu).sum())
        blank_label = int(output_spu.eq("").sum())
        blank_basis = int(frame["新spu判断依据"].map(clean).eq("").sum())
        invalid_status = int(frame["复核状态"].map(clean).ne("基准SPU锁定").sum())
        status = "通过" if changed == 0 and blank_basis == 0 and invalid_status == 0 else "失败"
        detail = (
            f"记录={len(frame)}；输入输出SPU不一致={changed}；"
            f"输入即为空且原样保留={blank_label}；判断依据空值={blank_basis}；"
            f"锁定状态异常={invalid_status}。"
        )
        checks.append(["我方SPU", f"{name}基准SPU守恒", "全部记录", len(frame), status, detail])
        check_rows.append(
            {
                "对象": "我方SPU",
                "规则或指标": f"{name}基准SPU守恒",
                "状态": status,
                "说明": detail,
            }
        )

    competitor_contract = verify_rule_contract(
        "竞对SPU标签",
        [
            clean(row.get("规则编号"))
            for summary in competitor_summaries.values()
            for row in summary.get("规则检查", [])
            if clean(row.get("规则编号"))
        ],
    )
    competitor_contract_detail = (
        f"prompt={competitor_contract['prompt规则数']}；代码={competitor_contract['代码规则数']}；"
        f"缺失={competitor_contract['缺少代码规则']}；"
        f"未登记={competitor_contract['未登记代码规则']}。"
    )
    checks.append(
        [
            "竞对SPU",
            "规则契约一致",
            "全部prompt规则",
            competitor_contract["代码规则数"],
            competitor_contract["状态"],
            competitor_contract_detail,
        ]
    )
    check_rows.append(
        {
            "对象": "竞对SPU",
            "规则或指标": "规则契约一致",
            "状态": competitor_contract["状态"],
            "说明": competitor_contract_detail,
        }
    )
    for brand, summary in competitor_summaries.items():
        for row in summary.get("规则检查", []):
            detail = (
                f"{row.get('测试依据', '')}；失败样例="
                f"{json.dumps(row.get('失败样例', []), ensure_ascii=False)}"
            )
            checks.append(
                [
                    f"{brand}SPU",
                    f"{row.get('规则编号', '')}_{row.get('规则名称', '')}",
                    "竞对商品池/商品组逐行检查",
                    row.get("适用记录数", 0),
                    row.get("执行状态", "失败"),
                    detail,
                ]
            )
            check_rows.append(
                {
                    "对象": f"{brand}SPU",
                    "规则或指标": row.get("规则编号", ""),
                    "状态": row.get("执行状态", "失败"),
                    "说明": detail,
                }
            )

    review = wb.create_sheet("SPU待复核")
    review.append(["sheet", "原行号", "对象编码", "三级类目", "商品名称", "建议SPU", "状态", "判断详情"])
    for sheet_name, frame in result_frames.items():
        status_column = "复核状态" if "复核状态" in frame.columns else "SPU确认动作"
        label_column = "建议新spu" if "建议新spu" in frame.columns else "最终SPU标签"
        detail_column = "新spu判断依据" if "新spu判断依据" in frame.columns else "SPU确认依据"
        code_column = "商品编码" if "商品编码" in frame.columns else ("sku_id" if "sku_id" in frame.columns else "商品组编码")
        category_column = "三级分类" if "三级分类" in frame.columns else "三级类目名称"
        for index, row in frame.iterrows():
            status = clean(row.get(status_column))
            label = clean(row.get(label_column))
            if status != "待复核" and label != "待复核" and label:
                continue
            review.append(
                [
                    sheet_name,
                    int(index) + 2,
                    clean(row.get(code_column)),
                    clean(row.get(category_column)),
                    clean(row.get("商品名称") or row.get("商品组名称")),
                    label,
                    status,
                    clean(row.get(detail_column)),
                ]
            )

    snapshot = wb.create_sheet("完整Prompt快照")
    snapshot.append(["阶段", "文件名", "行号", "完整原文"])
    for stage, path in PROMPT_FILES.items():
        for line_number, line in enumerate(path.read_text(encoding="utf-8").splitlines(), start=1):
            snapshot.append([stage, path.name, line_number, line])

    for ws in (version, checks, review, snapshot):
        style_sheet(ws, {"说明", "判断详情", "完整原文"})
    wb.save(output_path)
    return check_rows


def scan_formula_errors(path: Path) -> list[dict[str, object]]:
    wb = load_workbook(path, read_only=True, data_only=False)
    errors: list[dict[str, object]] = []
    tokens = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and any(token in cell.value for token in tokens):
                    errors.append({"sheet": ws.title, "cell": cell.coordinate, "value": cell.value})
                    if len(errors) >= 100:
                        return errors
    return errors


def run(source_path: Path, searchwords_path: Path, output_path: Path) -> dict[str, object]:
    source_path = source_path.resolve()
    searchwords_path = searchwords_path.resolve()
    output_path = output_path.resolve()
    if not source_path.exists():
        raise FileNotFoundError(source_path)
    if not searchwords_path.exists():
        raise FileNotFoundError(searchwords_path)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source_path, output_path)
    working_path = output_path.with_name(f"{output_path.stem}_规则执行临时底表.xlsx")
    competitor_names, normalized = build_working_copy(source_path, working_path)

    env = {
        **os.environ,
        "PYTHONPATH": str(ROOT),
        "CONFIRMED_OWN_SOURCE_PATH": str(working_path),
        "SPU_SEARCH_WORKBOOK": str(searchwords_path),
    }
    result_frames: dict[str, pd.DataFrame] = {}
    own_item_result = lock_own_spu(normalized[OWN_ITEM_ALIAS], OWN_POOL_SHEET)
    own_group_result = lock_own_spu(normalized[OWN_GROUP_SHEET], OWN_GROUP_SHEET)
    own_summary: dict[str, object] = {
        "执行模式": "基准SPU锁定",
        "我方商品池记录数": len(own_item_result),
        "我方商品组记录数": len(own_group_result),
        "我方商品池SPU空值数": int(own_item_result["建议新spu"].map(clean).eq("").sum()),
        "我方商品组SPU空值数": int(own_group_result["建议新spu"].map(clean).eq("").sum()),
        "输入输出SPU变化数": 0,
    }
    result_frames[OWN_POOL_SHEET] = own_item_result
    result_frames[OWN_GROUP_SHEET] = own_group_result

    # 竞对完整 prompt 必须读取我方正式“建议新spu”，因此先更新兼容底表。
    normalized[OWN_ITEM_ALIAS] = own_item_result
    normalized[OWN_GROUP_SHEET] = own_group_result
    with pd.ExcelWriter(working_path, engine="openpyxl") as writer:
        for sheet_name, frame in normalized.items():
            frame.to_excel(writer, sheet_name=sheet_name, index=False)

    competitor_summaries: dict[str, dict[str, object]] = {}
    competitor_overrides = load_competitor_spu_overrides()
    competitor_override_stats: dict[str, dict[str, dict[str, int]]] = {}
    for brand in competitor_names:
        payload_path = output_path.with_name(f"{brand}_SPU规则结果.json")
        summary_path = output_path.with_name(f"{brand}_SPU规则结果_summary.json")
        run_checked(
            [
                sys.executable,
                str(COMPETITOR_REVIEW_SCRIPT),
                brand,
                str(working_path),
                str(payload_path),
                str(summary_path),
            ],
            env,
            f"{brand}完整竞对SPU prompt",
        )
        payload = load_json(payload_path)
        competitor_summaries[brand] = load_json(summary_path)
        brand_override_stats: dict[str, dict[str, int]] = {}
        for suffix in ("商品池", "商品组"):
            sheet_name = f"{brand}-{suffix}"
            rows = payload["sheets"][sheet_name]["rows"]
            frame = normalized[sheet_name]
            result_frame = apply_rows_to_frame(
                frame,
                rows,
                {
                    "最终SPU标签": "final_label",
                    "SPU标签来源": "source",
                    "SPU确认动作": "action",
                    "SPU确认依据": "basis",
                    "spu详情": "detail",
                },
            )
            result_frame, override_stats = apply_competitor_spu_overrides(
                result_frame,
                brand,
                suffix,
                competitor_overrides,
            )
            result_frames[sheet_name] = result_frame
            brand_override_stats[suffix] = override_stats
        competitor_override_stats[brand] = brand_override_stats

    wb = load_workbook(output_path)
    for sheet_name, frame in result_frames.items():
        target_sheet = OWN_POOL_SHEET if sheet_name == OWN_ITEM_ALIAS else sheet_name
        result_columns = (
            ["建议新spu", "新spu判断依据", "复核状态"]
            if target_sheet in {OWN_POOL_SHEET, OWN_GROUP_SHEET}
            else ["最终SPU标签", "SPU标签来源", "SPU确认动作", "SPU确认依据", "spu详情"]
        )
        append_result_columns(wb[target_sheet], frame, result_columns)
    wb.save(output_path)

    rule_checks = add_audit_sheets(
        output_path,
        own_summary,
        competitor_summaries,
        result_frames,
    )
    removed_columns = remove_fixed_spu_process_columns(output_path)
    formula_errors = scan_formula_errors(output_path)
    failed_rules = [
        row for row in rule_checks if clean(row.get("状态")) == "失败"
    ]
    gate_passed = not failed_rules and not formula_errors

    # 临时底表和 JSON 只用于后台核验，不作为运营交付。
    working_path.unlink(missing_ok=True)
    return {
        "output": str(output_path),
        "fixed_spu_process_columns_removed": removed_columns,
        "competitors": competitor_names,
        "prompt_manifest": prompt_manifest(),
        "own_summary": own_summary,
        "competitor_summaries": competitor_summaries,
        "competitor_spu_overrides": {
            "基准文件": str(COMPETITOR_SPU_OVERRIDE_PATH),
            "品牌数": len(competitor_overrides),
            "人工复核商品组数": sum(
                len(groups) for groups in competitor_overrides.values()
            ),
            "本次命中统计": competitor_override_stats,
        },
        "gate_passed": gate_passed,
        "failed_rule_count": len(failed_rules),
        "failed_rules": failed_rules[:50],
        "formula_error_count": len(formula_errors),
        "formula_errors": formula_errors[:50],
    }


if __name__ == "__main__":
    if len(sys.argv) != 4:
        raise SystemExit(
            "Usage: multi_spu_pipeline.py <source.xlsx> <searchwords.xlsx> <output.xlsx>"
        )
    result = run(Path(sys.argv[1]), Path(sys.argv[2]), Path(sys.argv[3]))
    print(
        json.dumps(
            {
                "output": result["output"],
                "competitors": result["competitors"],
                "competitor_spu_overrides": result["competitor_spu_overrides"],
                "prompt_manifest": result["prompt_manifest"],
                "gate_passed": result["gate_passed"],
                "failed_rule_count": result["failed_rule_count"],
                "formula_error_count": result["formula_error_count"],
                "own_counts": {
                    key: value
                    for key, value in result["own_summary"].items()
                    if key not in {"规则覆盖", "三级类目覆盖"}
                },
            },
            ensure_ascii=False,
            indent=2,
        )
    )
