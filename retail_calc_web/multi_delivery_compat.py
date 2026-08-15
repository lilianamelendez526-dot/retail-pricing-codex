from __future__ import annotations

from copy import copy
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

from retail_calc_web.runtime_assets import resolve_runtime_paths


ROOT = Path(__file__).resolve().parents[1]
REFERENCE_TEMPLATE = (
    resolve_runtime_paths(project_root=ROOT).templates_dir
    / "多竞对完整结果参考模板.xlsx"
)

REFERENCE_SHEETS = [
    "我方商品",
    "我方商品组",
    "乐购达-商品池",
    "乐购达-商品组",
    "松鼠-商品池",
    "松鼠-商品组",
    "满佳喜-商品池",
    "满佳喜-商品组",
    "我方毛利率目标值",
    "一级类目",
    "三级类目",
    "spu对比",
    "全量四门店商品组角色",
    "全量我方商品组角色",
]

DYNAMIC_REPORTING_SHEETS = {"一级类目", "三级类目", "spu对比"}

OWN_PRODUCT_DELIVERY_EXTRA_FIELDS = (
    "门店一级标签",
    "门店二级标签",
    "是否净利率兜底",
    "是否补贴率兜底",
    "北京活动价",
    "北京活动开始时间",
    "北京活动价匹配状态",
    "北京活动价源文件行号",
    "乐购达匹配sku_id",
    "乐购达售价",
    "乐购达活动价",
    "乐购达销量",
    "犀牛匹配sku_id",
    "犀牛售价",
    "犀牛活动价",
    "犀牛销量",
    "满佳喜匹配sku_id",
    "满佳喜售价",
    "满佳喜活动价",
    "满佳喜销量",
    "松鼠匹配sku_id",
    "松鼠售价",
    "松鼠活动价",
    "松鼠销量",
    "小柴购匹配sku_id",
    "小柴购售价",
    "小柴购活动价",
    "小柴购销量",
    "商品组市场第一销量品牌",
    "最终匹配竞对品牌",
    "最终匹配竞对售价",
    "最终匹配竞对活动价",
    "最终匹配竞对销量",
    "我方竞对一致活动价",
    "我方系统价",
)

SHEET_RENAMES = {
    "我方商品池": "我方商品",
    "满家喜-商品池": "满佳喜-商品池",
    "满家喜-商品组": "满佳喜-商品组",
}

# 新参考模板已统一使用“满佳喜”，保留容器供测试和历史调用兼容。
REFERENCE_TEMPLATE_SHEET_ALIASES: dict[str, str] = {}

FIXED_SPU_PROCESS_COLUMNS = (
    "人工spu",
    "spu优化建议",
    "建议状态",
)
FIXED_SPU_OUTPUT_SHEETS = ("我方商品", "我方商品池")

KEY_FIELDS = {
    "我方商品": ("商品编码",),
    "我方商品组": ("商品组编码",),
    "乐购达-商品池": ("sku_id",),
    "松鼠-商品池": ("sku_id",),
    "满佳喜-商品池": ("sku_id",),
    "乐购达-商品组": ("商品组编码",),
    "松鼠-商品组": ("商品组编码",),
    "满佳喜-商品组": ("商品组编码",),
    "一级类目": ("大类", "一级类目"),
    "三级类目": ("大类", "一级类目", "二级类目", "三级类目"),
    "spu对比": ("大类", "一级类目", "二级类目", "三级类目", "SPU"),
    "全量四门店商品组角色": ("门店品牌", "商品组编码"),
    "全量我方商品组角色": ("门店品牌", "商品组编码"),
}

GENERAL_ALIASES = {
    "一级类目": ("一级分类",),
    "二级类目": ("二级分类",),
    "三级类目": ("三级分类", "三级类目名称"),
    "确认后spu标签": ("最终SPU标签",),
    "SPU": ("正式SPU",),
    "SPU容量": ("SPU容量标签",),
    "SPU净利率标签": ("净利率标签",),
}

SHEET_ALIASES = {
    "我方商品": {
        "商品上下线标签": ("本店上下线状态", "商品上下线"),
        "我方活动价": ("原活动价",),
        "交易额": ("我方交易额", "去重计入交易额"),
        "商品商家补贴": ("我方补贴额", "去重计入我方补贴额"),
        "补贴率": ("原活动补贴率",),
        "所属商品组编码": ("spuid",),
        "所属商品组角色": ("我方SPU商品组标签", "商品组角色"),
        "活动价SKU口径": ("SKU口径",),
        "活动价参考类型": ("参考类型",),
        "活动价参考门店": ("参考门店",),
        "活动价参考商品组编码": ("参考商品组编码",),
        "活动价参考商品组名称": ("参考商品组名称",),
        "活动价目标补贴率": ("目标补贴率",),
        "活动价测算说明": ("活动价测算详细逻辑",),
        "活动价规则版本": ("规则版本",),
        "活动价原补贴率": ("原补贴率",),
        "活动价参考竞对SKU": ("参考竞对SKU",),
        "实际采用参考补贴率": ("竞对补贴率",),
        "原始目标补贴率": ("目标补贴率",),
        "活动价综合费率": ("综合费率率",),
        "活动价规则状态": ("最终规则状态",),
        "最终活动价": ("建议活动价",),
    },
    "我方商品组": {
        "商品上下线标签": ("商品组上下线",),
        "我方销量": ("商品组销量",),
        "交易额": ("商品组交易额",),
        "补贴额": ("商品组商品商家补贴",),
        "补贴率": ("商品组原活动补贴率",),
        "最终商品组角色": ("我方SPU商品组标签",),
        "活动价参考类型": ("参考类型",),
        "活动价参考门店": ("参考门店",),
        "活动价参考商品组编码": ("参考商品组编码",),
        "活动价参考商品组名称": ("参考商品组名称",),
        "活动价参考补贴率": ("活动价目标加权补贴率",),
        "活动价测算说明": ("商品组角色判断过程",),
    },
    "竞对商品池": {
        "门店": ("门店品牌",),
        "sku_norm": ("sku_id",),
        "UPC": ("upc码",),
        "销量原始": ("商品月售",),
        "售价": ("原价",),
        "活动价_数值": ("活动价",),
        "商品组编码": ("商品ID",),
        "分摊销量": ("商品月售",),
        "销量_去重后": ("商品月售",),
        "确认后spu标签": ("最终SPU标签",),
        "门店品牌": ("门店品牌", "门店"),
        "spu详情": ("SPU确认依据", "spu详情"),
    },
    "竞对商品组": {
        "商品组编码类型": ("商品组类型",),
        "大类": ("大类",),
        "一级分类": ("一级分类",),
        "二级分类": ("二级分类",),
        "三级分类": ("三级类目名称", "三级分类"),
        "sku_id清单": ("SKU清单",),
        "展示商品sku_id": ("锚定sku_id",),
        "展示商品名称": ("商品组名称",),
        "展示商品规格": ("商品组规格", "锚定规格"),
        "展示商品售价": ("锚定原价",),
        "展示商品活动价": ("锚定活动价",),
        "销量": ("商品组月售",),
        "交易额": ("商品组交易额",),
        "确认后spu标签": ("最终SPU标签",),
        "spu详情": ("SPU确认依据", "spu详情"),
        "本店商品组角色": ("本店商品组角色",),
    },
    "全量四门店商品组角色": {
        "展示商品名称": ("商品组名称",),
        "展示商品规格": ("商品组规格",),
        "商品角色": ("最终商品组角色", "本店商品组角色"),
        "目标品牌最终承接角色": ("最终商品组角色",),
        "最终采纳我方商品组编码": (
            "引流最终采纳我方商品组编码",
            "常规最终采纳我方商品组编码",
        ),
        "最终采纳我方商品组名称": (
            "引流我方匹配商品组名称",
            "常规我方匹配商品组名称",
        ),
        "引流SPU内市场排序": ("引流市场排序",),
        "引流最终选择状态": ("引流最终选择状态",),
        "常规最终选择状态": ("常规最终选择状态",),
    },
}

AUDIT_SHEETS = (
    "完整商品池SKU对标",
    "活动价逐SKU审计",
    "活动价规则落实检查",
    "活动价执行概览",
    "运行摘要",
)

# 这些字段必须来自本次活动价计算，不能在当前值为空时从历史参考模板
# 回填。否则会出现“参考商品组编码仍有值，但本次按无竞对计算”的假象。
LIVE_CALCULATED_FIELDS = {
    "我方商品": {
        "所属商品组角色",
        "活动价SKU口径",
        "活动价参考类型",
        "活动价参考门店",
        "活动价参考商品组编码",
        "活动价参考商品组名称",
        "活动价目标补贴率",
        "活动价测算说明",
        "活动价规则版本",
        "活动价原补贴率",
        "活动价参考竞对SKU",
        "实际采用参考补贴率",
        "原始目标补贴率",
        "活动价综合费率",
        "活动价规则状态",
        "最终活动价",
        "建议活动价",
        "建议补贴率",
        "建议动作",
        "门店一级标签",
        "门店二级标签",
        "是否净利率兜底",
        "是否补贴率兜底",
        "北京活动价",
        "北京活动开始时间",
        "北京活动价匹配状态",
        "北京活动价源文件行号",
    },
    "我方商品组": {
        "最终商品组角色",
        "活动价参考类型",
        "活动价参考门店",
        "活动价参考商品组编码",
        "活动价参考商品组名称",
        "活动价参考补贴率",
        "活动价测算说明",
    },
}


def clean(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "null"} else text


def norm(value: object) -> str:
    text = clean(value)
    if text.endswith(".0") and text[:-2].replace("-", "").isdigit():
        return text[:-2]
    return text


def remove_fixed_spu_process_columns(
    workbook_path: Path,
    *,
    sheet_names: Iterable[str] = FIXED_SPU_OUTPUT_SHEETS,
) -> dict[str, list[str]]:
    """Remove review-only columns from user-facing fixed-SPU outputs."""
    wb = load_workbook(workbook_path)
    removed = remove_fixed_spu_process_columns_from_workbook(
        wb,
        sheet_names=sheet_names,
    )
    if removed:
        wb.save(workbook_path)
    wb.close()
    return removed


def remove_fixed_spu_process_columns_from_workbook(
    wb,
    *,
    sheet_names: Iterable[str] = FIXED_SPU_OUTPUT_SHEETS,
) -> dict[str, list[str]]:
    """Remove review-only columns from an already-open workbook."""
    removed: dict[str, list[str]] = {}
    for sheet_name in sheet_names:
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        matching_columns = [
            (index, clean(cell.value))
            for index, cell in enumerate(ws[1], start=1)
            if clean(cell.value) in FIXED_SPU_PROCESS_COLUMNS
        ]
        if not matching_columns:
            continue
        for column_index, _ in sorted(matching_columns, reverse=True):
            ws.delete_cols(column_index, 1)
        ws.auto_filter.ref = ws.dimensions
        removed[sheet_name] = [
            name for _, name in sorted(matching_columns)
        ]
    return removed


def headers(ws) -> list[str]:
    return [clean(cell.value).replace("满家喜", "满佳喜") for cell in ws[1]]


def header_map(ws) -> dict[str, int]:
    return {
        clean(cell.value).replace("满家喜", "满佳喜"): cell.column
        for cell in ws[1]
        if clean(cell.value)
    }


def reference_sheet(reference_wb, sheet_name: str):
    reference_name = REFERENCE_TEMPLATE_SHEET_ALIASES.get(sheet_name, sheet_name)
    return reference_wb[reference_name]


def aliases_for(sheet_name: str) -> dict[str, tuple[str, ...]]:
    aliases = dict(GENERAL_ALIASES)
    if sheet_name.endswith("-商品池"):
        aliases.update(SHEET_ALIASES["竞对商品池"])
    elif sheet_name.endswith("-商品组") and sheet_name != "我方商品组":
        aliases.update(SHEET_ALIASES["竞对商品组"])
    aliases.update(SHEET_ALIASES.get(sheet_name, {}))
    return aliases


def first_value(
    record: dict[str, object],
    field: str,
    aliases: dict[str, tuple[str, ...]],
) -> object:
    for candidate in (field, *aliases.get(field, ())):
        value = record.get(candidate)
        if clean(value):
            return value
    return None


def record_key(
    record: dict[str, object],
    fields: tuple[str, ...],
    aliases: dict[str, tuple[str, ...]],
) -> tuple[str, ...]:
    return tuple(norm(first_value(record, field, aliases)) for field in fields)


def iter_records(ws) -> Iterable[dict[str, object]]:
    names = headers(ws)
    for values in ws.iter_rows(min_row=2, values_only=True):
        yield {
            name: value
            for name, value in zip(names, values)
            if name
        }


def copy_header_style(source_ws, target_ws, column_count: int) -> None:
    for column in range(1, column_count + 1):
        source_cell = source_ws.cell(1, min(column, source_ws.max_column))
        target_cell = target_ws.cell(1, column)
        if source_cell.has_style:
            target_cell.font = copy(source_cell.font)
            target_cell.fill = copy(source_cell.fill)
            target_cell.border = copy(source_cell.border)
            target_cell.alignment = copy(source_cell.alignment)
            target_cell.number_format = source_cell.number_format
            target_cell.protection = copy(source_cell.protection)
        else:
            target_cell.fill = PatternFill("solid", fgColor="008C7A")
            target_cell.font = Font(color="FFFFFF", bold=True)
            target_cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )
    target_ws.freeze_panes = "A2"
    target_ws.row_dimensions[1].height = 24


def set_column_widths(source_ws, target_ws, columns: list[str]) -> None:
    source_headers = header_map(source_ws)
    for index, field in enumerate(columns, start=1):
        source_index = source_headers.get(field)
        width = (
            58
            if any(token in field for token in ("说明", "依据", "逻辑", "过程"))
            else 18
        )
        target_ws.column_dimensions[target_ws.cell(1, index).column_letter].width = width


def merge_sheet(wb, reference_wb, sheet_name: str) -> None:
    current_ws = wb[sheet_name]
    reference_ws = reference_sheet(reference_wb, sheet_name)
    reference_headers = headers(reference_ws)
    aliases = aliases_for(sheet_name)
    # 类目和SPU分析必须保留本次实际竞对的动态字段，不能被旧三竞对模板裁掉。
    # 其他运营sheet仍以确认模板为字段白名单，避免过程列持续膨胀。
    current_headers = headers(current_ws)
    if sheet_name in DYNAMIC_REPORTING_SHEETS:
        output_headers = current_headers
    elif sheet_name == "我方商品":
        output_headers = reference_headers + [
            field
            for field in OWN_PRODUCT_DELIVERY_EXTRA_FIELDS
            if field in current_headers and field not in reference_headers
        ]
    else:
        output_headers = reference_headers

    merged_rows: list[list[object]] = []
    for current in iter_records(current_ws):
        row = []
        for field in output_headers:
            # 参考文件只定义运营交付的表头和样式，不能回填其中的历史数据。
            row.append(first_value(current, field, aliases))
        merged_rows.append(row)

    if sheet_name == "全量四门店商品组角色":
        positions = {field: index for index, field in enumerate(output_headers)}
        for row in merged_rows:
            def value(field: str) -> object:
                index = positions.get(field)
                return row[index] if index is not None else ""

            status = clean(value("引流最终选择状态"))
            sequence = clean(value("引流最终采纳序号"))
            selected = status == "已采纳" or bool(sequence)
            flag_index = positions.get("是否进入最终我方SPU引流商品组")
            if flag_index is not None:
                row[flag_index] = "是" if selected else "否"
            status_index = positions.get("引流最终选择状态")
            if status_index is not None and selected:
                row[status_index] = "已采纳"
            if not selected:
                sequence_index = positions.get("引流最终采纳序号")
                if sequence_index is not None:
                    row[sequence_index] = ""

            if selected and clean(value("门店品牌")) == "我方":
                for field in (
                    "商品角色",
                    "目标品牌最终承接角色",
                    "最终商品组角色",
                ):
                    index = positions.get(field)
                    if index is not None:
                        row[index] = "SPU引流商品组"

    index = wb.sheetnames.index(sheet_name)
    temp_name = f"__{index}_{sheet_name}"[:31]
    if temp_name in wb.sheetnames:
        del wb[temp_name]
    target_ws = wb.create_sheet(temp_name, index)
    target_ws.append(output_headers)
    for row in merged_rows:
        target_ws.append(row)
    copy_header_style(reference_ws, target_ws, len(output_headers))
    set_column_widths(reference_ws, target_ws, output_headers)
    target_ws.auto_filter.ref = target_ws.dimensions
    wrapped_columns = [
        index
        for index, field in enumerate(output_headers, start=1)
        if any(token in field for token in ("说明", "逻辑", "过程"))
    ]
    for row_index in range(2, target_ws.max_row + 1):
        line_count = 1
        for column_index in wrapped_columns:
            cell = target_ws.cell(row_index, column_index)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            line_count = max(
                line_count,
                str(cell.value or "").count("\n") + 1,
            )
        target_ws.row_dimensions[row_index].height = min(
            max(20, line_count * 16),
            180,
        )
    del wb[sheet_name]
    target_ws.title = sheet_name


def copy_small_sheet(wb, reference_wb, sheet_name: str) -> None:
    source = reference_sheet(reference_wb, sheet_name)
    index = REFERENCE_SHEETS.index(sheet_name)
    target = wb.create_sheet(sheet_name, index)
    for row in source.iter_rows():
        target.append([cell.value for cell in row])
    for row_index, row in enumerate(source.iter_rows(), start=1):
        for column_index, cell in enumerate(row, start=1):
            target_cell = target.cell(row_index, column_index)
            if getattr(cell, "has_style", False):
                target_cell.font = copy(cell.font)
                target_cell.fill = copy(cell.fill)
                target_cell.border = copy(cell.border)
                target_cell.alignment = copy(cell.alignment)
                target_cell.protection = copy(cell.protection)
            if getattr(cell, "number_format", None):
                target_cell.number_format = cell.number_format
    target.freeze_panes = "A2"
    target.auto_filter.ref = target.dimensions
    for column in range(1, target.max_column + 1):
        target.column_dimensions[target.cell(1, column).column_letter].width = 18
    target.row_dimensions[1].height = 24


def copy_audit_sheets(wb, audit_path: Path | None) -> None:
    if audit_path is None or not audit_path.exists():
        return
    audit_wb = load_workbook(audit_path, read_only=True, data_only=False)
    for sheet_name in AUDIT_SHEETS:
        if sheet_name not in audit_wb.sheetnames:
            continue
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
        source = audit_wb[sheet_name]
        target = wb.create_sheet(sheet_name)
        for values in source.iter_rows(values_only=True):
            target.append(list(values))
        if target.max_row:
            for cell in target[1]:
                cell.fill = PatternFill("solid", fgColor="008C7A")
                cell.font = Font(color="FFFFFF", bold=True)
                cell.alignment = Alignment(
                    horizontal="center",
                    vertical="center",
                )
            target.freeze_panes = "A2"
            target.auto_filter.ref = target.dimensions
            for column in range(1, target.max_column + 1):
                field = clean(target.cell(1, column).value)
                target.column_dimensions[
                    target.cell(1, column).column_letter
                ].width = (
                    58
                    if any(token in field for token in ("说明", "依据", "逻辑", "过程"))
                    else 18
                )
    audit_wb.close()


def add_structure_check(wb, reference_wb) -> None:
    if "输出结构核验" in wb.sheetnames:
        del wb["输出结构核验"]
    ws = wb.create_sheet("输出结构核验")
    ws.append(
        [
            "参考sheet",
            "参考字段数",
            "输出字段数",
            "缺失参考字段数",
            "缺失参考字段",
            "结构状态",
        ]
    )
    for sheet_name in REFERENCE_SHEETS:
        reference_headers = headers(reference_sheet(reference_wb, sheet_name))
        output_headers = headers(wb[sheet_name])
        missing = [field for field in reference_headers if field not in output_headers]
        ws.append(
            [
                sheet_name,
                len(reference_headers),
                len(output_headers),
                len(missing),
                "、".join(missing),
                "完整" if not missing else "缺失",
            ]
        )
    for cell in ws[1]:
        cell.fill = PatternFill("solid", fgColor="008C7A")
        cell.font = Font(color="FFFFFF", bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths = (26, 14, 14, 18, 80, 12)
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(1, index).column_letter].width = width


def apply_reference_delivery_structure(
    workbook_path: Path,
    *,
    audit_path: Path | None = None,
    reference_path: Path = REFERENCE_TEMPLATE,
) -> None:
    if not reference_path.exists():
        raise FileNotFoundError(f"缺少多竞对完整结果参考模板：{reference_path}")

    wb = load_workbook(workbook_path)
    for old_name, new_name in SHEET_RENAMES.items():
        if old_name in wb.sheetnames and new_name not in wb.sheetnames:
            wb[old_name].title = new_name

    reference_wb = load_workbook(reference_path, read_only=True, data_only=False)
    for sheet_name in REFERENCE_SHEETS:
        if sheet_name not in wb.sheetnames:
            copy_small_sheet(wb, reference_wb, sheet_name)
        elif sheet_name in KEY_FIELDS:
            merge_sheet(wb, reference_wb, sheet_name)

    copy_audit_sheets(wb, audit_path)
    add_structure_check(wb, reference_wb)
    validate_role_selection_consistency(wb)

    ordered = [
        name for name in REFERENCE_SHEETS if name in wb.sheetnames
    ] + [
        name
        for name in wb.sheetnames
        if name not in REFERENCE_SHEETS
    ]
    wb._sheets = [wb[name] for name in ordered]
    wb.save(workbook_path)
    reference_wb.close()


def validate_role_selection_consistency(wb) -> None:
    sheet_name = "全量四门店商品组角色"
    if sheet_name not in wb.sheetnames:
        return
    ws = wb[sheet_name]
    headers = {
        clean(cell.value): index
        for index, cell in enumerate(ws[1], start=1)
        if clean(cell.value)
    }
    flag_col = headers.get("是否进入最终我方SPU引流商品组")
    status_col = headers.get("引流最终选择状态")
    sequence_col = headers.get("引流最终采纳序号")
    if not all((flag_col, status_col, sequence_col)):
        return

    conflicts: list[int] = []
    for row in range(2, ws.max_row + 1):
        flag = clean(ws.cell(row, flag_col).value)
        status = clean(ws.cell(row, status_col).value)
        sequence = clean(ws.cell(row, sequence_col).value)
        selected = status == "已采纳" or bool(sequence)
        if (flag == "是") != selected:
            conflicts.append(row)
            if len(conflicts) >= 20:
                break
    if conflicts:
        raise ValueError(
            "全量四门店商品组角色的引流选择字段不一致，冲突行："
            + "、".join(map(str, conflicts))
        )
