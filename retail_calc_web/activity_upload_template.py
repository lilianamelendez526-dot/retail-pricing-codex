from __future__ import annotations

import math
import re
from copy import copy
from numbers import Number
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment

from retail_calc_web.runtime_assets import resolve_runtime_paths


ROOT = Path(__file__).resolve().parents[1]
RUNTIME_PATHS = resolve_runtime_paths(project_root=ROOT)
DEFAULT_UPLOAD_TEMPLATE_PATH = (
    RUNTIME_PATHS.internal_inputs_dir
    / "批量添加直降活动商品-导入模板V2.0.xlsx"
)
DEFAULT_STORE_CODE_PATH = (
    RUNTIME_PATHS.internal_inputs_dir / "仓店编码.xlsx"
)
LEGACY_UPLOAD_SHEET_NAME = "活动上传模版"
# 旧名称仅用于清理历史输出；新输出按大类拆分。
EXPLOSIVE_UPLOAD_SHEET_NAME = "爆品"
EXPLOSIVE_UPLOAD_SHEET_NAMES = {
    "快消": "爆品-快消",
    "耐用": "爆品-耐用",
}
DISCOUNT_UPLOAD_SHEET_PREFIX = "折扣"
DISCOUNT_SHEET_MAX_ROWS = 4800
UPLOAD_FIELD_COUNT = 15
ONLINE_STATUS_COLUMN_ALIASES = (
    "是否本店上线",
    "是否上线",
    "商品上下线标签",
    "本店上下线状态",
    "商品上下线",
)


def clean(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "null"} else text


def normalize_identifier(value: object) -> str:
    text = clean(value)
    if not text:
        return ""
    if re.fullmatch(r"-?\d+\.0+", text):
        return text.split(".", 1)[0]
    if re.fullmatch(r"\d+(?:\.\d+)?[Ee][+-]?\d+", text):
        try:
            return str(int(float(text)))
        except (ValueError, OverflowError):
            return text
    return text


def is_explicitly_online(value: object) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, Number) and not pd.isna(value):
        return float(value) == 1.0
    text = re.sub(r"[\s_\-]+", "", clean(value)).lower()
    if not text:
        return False
    if text in {"是", "1", "true", "yes", "y", "上线", "已上线", "本店上线"}:
        return True
    if any(marker in text for marker in ("下线", "未上线", "未命中")):
        return False
    return "上线" in text


def resolve_online_status_column(own_frame: pd.DataFrame) -> str:
    column = next(
        (name for name in ONLINE_STATUS_COLUMN_ALIASES if name in own_frame.columns),
        None,
    )
    if column is None:
        aliases = "、".join(ONLINE_STATUS_COLUMN_ALIASES)
        raise ValueError(
            f"活动上传模版缺少本店上线状态字段；允许字段：{aliases}。"
            "爆品和折扣Sheet禁止包含下线商品"
        )
    return column


def canonical_store_name(value: object) -> str:
    text = clean(value).replace("满家喜", "满佳喜").lower()
    return re.sub(r"[\s（）()【】\[\]·_\-]+", "", text)


def store_core_name(value: object) -> str:
    text = canonical_store_name(value)
    for prefix in ("小仓生活", "乐心宜超市", "乐心宜"):
        if text.startswith(prefix):
            text = text[len(prefix) :]
            break
    return text[:-1] if text.endswith("店") else text


def extract_store_name(own_frame: pd.DataFrame) -> str:
    for column in ("门店名称", "仓店名称", "商家门店名称"):
        if column not in own_frame.columns:
            continue
        values = own_frame[column].map(clean)
        values = values[values.ne("")]
        if values.empty:
            continue
        counts = values.value_counts(dropna=False)
        if len(counts) > 1 and counts.iloc[0] == counts.iloc[1]:
            raise ValueError(
                f"活动上传模版无法唯一识别门店名称：{counts.index.tolist()[:5]}"
            )
        return clean(counts.index[0])
    raise ValueError("活动上传模版无法从品类竞对报表识别门店名称")


def load_store_code_rows(path: Path = DEFAULT_STORE_CODE_PATH) -> list[tuple[str, str]]:
    if not path.exists():
        raise FileNotFoundError(f"仓店编码文件不存在：{path}")
    workbook = load_workbook(path, read_only=True, data_only=True)
    rows: list[tuple[str, str]] = []
    try:
        for sheet in workbook.worksheets:
            header_row = None
            name_index = None
            code_index = None
            for row_index in range(1, min(sheet.max_row, 10) + 1):
                headers = [clean(cell.value) for cell in sheet[row_index]]
                if "仓店名称" not in headers or "仓店编码" not in headers:
                    continue
                header_row = row_index
                name_index = headers.index("仓店名称") + 1
                code_index = headers.index("仓店编码") + 1
                break
            if header_row is None or name_index is None or code_index is None:
                continue
            for row_index in range(header_row + 1, sheet.max_row + 1):
                name = clean(sheet.cell(row_index, name_index).value)
                code = normalize_identifier(sheet.cell(row_index, code_index).value)
                if name and code:
                    rows.append((name, code))
    finally:
        workbook.close()
    if not rows:
        raise ValueError("仓店编码文件未找到“仓店名称/仓店编码”有效数据")
    return rows


def resolve_store_code(
    store_name: str,
    path: Path = DEFAULT_STORE_CODE_PATH,
) -> str:
    rows = load_store_code_rows(path)
    exact_key = canonical_store_name(store_name)
    exact_codes = {code for name, code in rows if canonical_store_name(name) == exact_key}
    if len(exact_codes) == 1:
        return next(iter(exact_codes))
    if len(exact_codes) > 1:
        raise ValueError(f"门店“{store_name}”对应多个仓店编码：{sorted(exact_codes)}")

    core_key = store_core_name(store_name)
    core_matches = [
        (name, code) for name, code in rows if store_core_name(name) == core_key
    ]
    core_codes = {code for _, code in core_matches}
    if len(core_codes) == 1:
        return next(iter(core_codes))
    if len(core_codes) > 1:
        raise ValueError(
            f"门店“{store_name}”按简称对应多个仓店编码：{core_matches[:10]}"
        )
    raise ValueError(f"仓店编码文件未找到门店“{store_name}”")


def build_activity_upload_rows(
    own_frame: pd.DataFrame,
) -> list[tuple[str, float, bool, str]]:
    code_column = next(
        (column for column in ("我方商品编码", "商品编码", "原商品编码") if column in own_frame.columns),
        None,
    )
    if code_column is None:
        raise ValueError("活动上传模版缺少商品编码字段")
    if "最终活动价" not in own_frame.columns:
        raise ValueError("活动上传模版缺少最终活动价字段")
    if "我方售价" not in own_frame.columns:
        raise ValueError("活动上传模版缺少我方售价字段，无法判断爆品")
    if "大类" not in own_frame.columns:
        raise ValueError("活动上传模版缺少大类字段，无法拆分快消与耐用")
    online_column = resolve_online_status_column(own_frame)

    rows: list[tuple[str, float, bool, str]] = []
    seen: dict[str, tuple[float, bool, str]] = {}
    invalid_rows: list[int] = []
    invalid_categories: list[tuple[int, str]] = []
    for row_number, (
        raw_code,
        raw_price,
        raw_sale_price,
        raw_big_category,
        raw_online_status,
    ) in enumerate(
        zip(
            own_frame[code_column],
            own_frame["最终活动价"],
            own_frame["我方售价"],
            own_frame["大类"],
            own_frame[online_column],
        ),
        start=2,
    ):
        if not is_explicitly_online(raw_online_status):
            continue
        code = normalize_identifier(raw_code)
        try:
            price = float(raw_price)
        except (TypeError, ValueError):
            price = math.nan
        try:
            sale_price = float(raw_sale_price)
        except (TypeError, ValueError):
            sale_price = math.nan
        if (
            not code
            or not math.isfinite(price)
            or price <= 0
            or not math.isfinite(sale_price)
            or sale_price <= 0
        ):
            invalid_rows.append(row_number)
            continue
        price = round(price + 1e-12, 2)
        is_explosive = price < sale_price * 0.30 - 1e-9
        category_text = clean(raw_big_category)
        if "快消" in category_text:
            big_category = "快消"
        elif "耐用" in category_text:
            big_category = "耐用"
        else:
            invalid_categories.append((row_number, category_text or "空"))
            continue
        previous = seen.get(code)
        if previous is not None:
            previous_price, previous_is_explosive, previous_big_category = previous
            if (
                abs(previous_price - price) > 1e-9
                or previous_is_explosive != is_explosive
                or previous_big_category != big_category
            ):
                raise ValueError(
                    f"商品编码 {code} 存在冲突的活动价、爆品判断或大类："
                    f"{previous_price:g}/{previous_big_category}、{price:g}/{big_category}"
                )
            continue
        seen[code] = (price, is_explosive, big_category)
        rows.append((code, price, is_explosive, big_category))

    if invalid_rows:
        raise ValueError(
            "活动上传模版存在商品编码、我方售价或最终活动价为空/无效的行："
            + "、".join(map(str, invalid_rows[:20]))
            + ("…" if len(invalid_rows) > 20 else "")
        )
    if invalid_categories:
        examples = "、".join(
            f"第{row_number}行={value}"
            for row_number, value in invalid_categories[:20]
        )
        raise ValueError(f"活动上传模版存在无法识别为快消或耐用的大类：{examples}")
    return rows


def build_activity_upload_sheet_rows(
    own_frame: pd.DataFrame,
    *,
    big_categories: tuple[str, ...] = ("耐用", "快消"),
) -> dict[str, list[tuple[str, float]]]:
    unsupported = [
        big_category
        for big_category in big_categories
        if big_category not in EXPLOSIVE_UPLOAD_SHEET_NAMES
    ]
    if unsupported:
        raise ValueError(f"活动上传模版不支持的大类：{'、'.join(unsupported)}")
    if len(set(big_categories)) != len(big_categories):
        raise ValueError("活动上传模版的大类不能重复")
    if not big_categories:
        raise ValueError("活动上传模版至少需要选择一个大类")

    rows = build_activity_upload_rows(own_frame)
    sheet_rows: dict[str, list[tuple[str, float]]] = {}
    for big_category in big_categories:
        explosive_rows = [
            (code, price)
            for code, price, is_explosive, category in rows
            if category == big_category and is_explosive
        ]
        sheet_rows[EXPLOSIVE_UPLOAD_SHEET_NAMES[big_category]] = explosive_rows
        discount_rows = [
            (code, price)
            for code, price, is_explosive, category in rows
            if category == big_category and not is_explosive
        ]
        starts = list(range(0, len(discount_rows), DISCOUNT_SHEET_MAX_ROWS))
        for chunk_index, start in enumerate(starts, start=1):
            if big_category == "快消" and len(starts) == 1:
                sheet_name = "折扣-快消"
            else:
                sheet_name = f"折扣{chunk_index}-{big_category}"
            sheet_rows[sheet_name] = discount_rows[
                start : start + DISCOUNT_SHEET_MAX_ROWS
            ]
    return sheet_rows


def is_activity_upload_sheet_name(name: str) -> bool:
    return (
        name
        in {
            LEGACY_UPLOAD_SHEET_NAME,
            EXPLOSIVE_UPLOAD_SHEET_NAME,
            *EXPLOSIVE_UPLOAD_SHEET_NAMES.values(),
            "折扣-快消",
        }
        or re.fullmatch(rf"{re.escape(DISCOUNT_UPLOAD_SHEET_PREFIX)}\d+", name)
        is not None
        or re.fullmatch(rf"{re.escape(DISCOUNT_UPLOAD_SHEET_PREFIX)}\d+-(?:快消|耐用)", name)
        is not None
    )


def _copy_template_header(source, target) -> list[object]:
    for column_index in range(1, source.max_column + 1):
        source_cell = source.cell(1, column_index)
        target_cell = target.cell(1, column_index, source_cell.value)
        if source_cell.has_style:
            # Style IDs are workbook-local, so copy the concrete components.
            target_cell.font = copy(source_cell.font)
            target_cell.fill = copy(source_cell.fill)
            target_cell.border = copy(source_cell.border)
            target_cell.alignment = copy(source_cell.alignment)
            target_cell.number_format = source_cell.number_format
            target_cell.protection = copy(source_cell.protection)
        if source_cell.comment is not None:
            target_cell.comment = copy(source_cell.comment)
        if source_cell.hyperlink is not None:
            target_cell._hyperlink = copy(source_cell.hyperlink)
        source_dimension = source.column_dimensions[source_cell.column_letter]
        target_dimension = target.column_dimensions[source_cell.column_letter]
        target_dimension.width = source_dimension.width
        target_dimension.hidden = source_dimension.hidden
        target_dimension.bestFit = source_dimension.bestFit
        target_dimension.outlineLevel = source_dimension.outlineLevel

    source_row = source.row_dimensions[1]
    target_row = target.row_dimensions[1]
    target_row.height = source_row.height
    target_row.hidden = source_row.hidden
    target.sheet_view.showGridLines = source.sheet_view.showGridLines
    target.freeze_panes = source.freeze_panes
    target.sheet_properties = copy(source.sheet_properties)
    target.sheet_format = copy(source.sheet_format)
    target.page_margins = copy(source.page_margins)
    target.page_setup = copy(source.page_setup)
    target.print_options = copy(source.print_options)
    return [source.cell(1, index).value for index in range(1, source.max_column + 1)]


def _cell_style_signature(cell) -> tuple[str, ...]:
    return (
        str(cell.font),
        str(cell.fill),
        str(cell.border),
        str(cell.alignment),
        cell.number_format,
        str(cell.protection),
    )


def append_activity_upload_sheet(
    output_path: Path,
    own_frame: pd.DataFrame,
    *,
    store_name: str | None = None,
    template_path: Path = DEFAULT_UPLOAD_TEMPLATE_PATH,
    store_code_path: Path = DEFAULT_STORE_CODE_PATH,
    big_categories: tuple[str, ...] = ("耐用", "快消"),
) -> dict[str, object]:
    if not template_path.exists():
        raise FileNotFoundError(f"活动上传模板不存在：{template_path}")
    resolved_store_name = store_name or extract_store_name(own_frame)
    store_code = resolve_store_code(resolved_store_name, store_code_path)
    upload_sheet_rows = build_activity_upload_sheet_rows(
        own_frame,
        big_categories=big_categories,
    )

    template_workbook = load_workbook(template_path, data_only=False)
    output_workbook = load_workbook(output_path)
    try:
        for sheet_name in list(output_workbook.sheetnames):
            if is_activity_upload_sheet_name(sheet_name):
                output_workbook.remove(output_workbook[sheet_name])
        source = template_workbook[template_workbook.sheetnames[0]]
        for sheet_index, (sheet_name, upload_rows) in enumerate(
            upload_sheet_rows.items()
        ):
            target = output_workbook.create_sheet(sheet_name, index=sheet_index)
            headers = _copy_template_header(source, target)
            if len(headers) != UPLOAD_FIELD_COUNT:
                raise ValueError(
                    f"活动上传模板字段数应为{UPLOAD_FIELD_COUNT}，实际为{len(headers)}"
                )

            for row_index, (code, price) in enumerate(upload_rows, start=2):
                target.cell(row_index, 3, code).number_format = "@"
                target.cell(row_index, 4, store_code).number_format = "@"
                target.cell(row_index, 6, price).number_format = source.cell(
                    1, 6
                ).number_format
                target.cell(row_index, 8, 1).number_format = "0"
                for column_index in range(1, UPLOAD_FIELD_COUNT + 1):
                    target.cell(row_index, column_index).alignment = Alignment(
                        vertical="center"
                    )
                target.row_dimensions[row_index].height = 22
        output_workbook.save(output_path)
    finally:
        output_workbook.close()
        template_workbook.close()

    quality = validate_activity_upload_sheet(
        output_path,
        own_frame,
        resolved_store_name,
        template_path=template_path,
        store_code_path=store_code_path,
        big_categories=big_categories,
    )
    if quality["状态"] != "通过":
        raise ValueError(f"活动上传模版回读校验失败：{quality}")
    return quality


def validate_activity_upload_sheet(
    output_path: Path,
    own_frame: pd.DataFrame,
    store_name: str,
    *,
    template_path: Path = DEFAULT_UPLOAD_TEMPLATE_PATH,
    store_code_path: Path = DEFAULT_STORE_CODE_PATH,
    big_categories: tuple[str, ...] = ("耐用", "快消"),
) -> dict[str, object]:
    expected_sheet_rows = build_activity_upload_sheet_rows(
        own_frame,
        big_categories=big_categories,
    )
    online_column = resolve_online_status_column(own_frame)
    code_column = next(
        (column for column in ("我方商品编码", "商品编码", "原商品编码") if column in own_frame.columns),
        None,
    )
    online_codes: set[str] = set()
    offline_codes: set[str] = set()
    if code_column is not None:
        for raw_code, raw_status in zip(own_frame[code_column], own_frame[online_column]):
            code = normalize_identifier(raw_code)
            if not code:
                continue
            if is_explicitly_online(raw_status):
                online_codes.add(code)
            else:
                offline_codes.add(code)
    expected_code = resolve_store_code(store_name, store_code_path)
    template_workbook = load_workbook(template_path, read_only=True, data_only=False)
    output_workbook = load_workbook(output_path, read_only=True, data_only=True)
    try:
        template_sheet = template_workbook[template_workbook.sheetnames[0]]
        expected_headers = [
            template_sheet.cell(1, index).value
            for index in range(1, template_sheet.max_column + 1)
        ]
        mismatches: list[dict[str, object]] = []
        expected_sheet_names = list(expected_sheet_rows)
        actual_upload_sheet_names = [
            name for name in output_workbook.sheetnames if is_activity_upload_sheet_name(name)
        ]
        if actual_upload_sheet_names != expected_sheet_names:
            mismatches.append(
                {
                    "字段": "上传Sheet",
                    "实际": actual_upload_sheet_names,
                    "预期": expected_sheet_names,
                }
            )

        for sheet_name, expected_rows in expected_sheet_rows.items():
            if sheet_name not in output_workbook.sheetnames:
                if len(mismatches) < 20:
                    mismatches.append(
                        {"工作表": sheet_name, "字段": "工作表", "实际": "缺失"}
                    )
                continue
            sheet = output_workbook[sheet_name]
            row_iterator = sheet.iter_rows(
                min_row=1,
                max_col=UPLOAD_FIELD_COUNT,
                values_only=True,
            )
            actual_headers = list(next(row_iterator, ()))
            if actual_headers != expected_headers and len(mismatches) < 20:
                mismatches.append(
                    {
                        "工作表": sheet_name,
                        "字段": "表头",
                        "实际": actual_headers,
                        "预期": expected_headers,
                    }
                )
            for column_index in range(1, UPLOAD_FIELD_COUNT + 1):
                if _cell_style_signature(sheet.cell(1, column_index)) == (
                    _cell_style_signature(template_sheet.cell(1, column_index))
                ):
                    continue
                if len(mismatches) < 20:
                    mismatches.append(
                        {
                            "工作表": sheet_name,
                            "字段": "表头样式",
                            "列号": column_index,
                        }
                    )

            actual_row_count = 0
            for row_index, expected_row in enumerate(expected_rows, start=2):
                actual_row = next(row_iterator, None)
                if actual_row is None:
                    if len(mismatches) < 20:
                        mismatches.append(
                            {
                                "工作表": sheet_name,
                                "行号": row_index,
                                "字段": "整行",
                                "实际": None,
                                "预期": expected_row,
                            }
                        )
                    continue
                actual_row_count += 1
                expected_product, expected_price = expected_row
                expected_values = {
                    3: expected_product,
                    4: expected_code,
                    6: expected_price,
                    8: 1,
                }
                for column_index, actual in enumerate(actual_row, start=1):
                    if column_index in expected_values:
                        expected = expected_values[column_index]
                        if column_index == 6:
                            try:
                                matches = abs(float(actual) - float(expected)) <= 1e-9
                            except (TypeError, ValueError):
                                matches = False
                        elif column_index == 8:
                            matches = actual == expected
                        else:
                            matches = normalize_identifier(actual) == normalize_identifier(
                                expected
                            )
                    else:
                        matches = actual is None or clean(actual) == ""
                    if matches:
                        continue
                    if len(mismatches) < 20:
                        mismatches.append(
                            {
                                "工作表": sheet_name,
                                "行号": row_index,
                                "列号": column_index,
                                "实际": actual,
                                "预期": expected_values.get(column_index),
                            }
                        )
            extra_row_count = sum(1 for _ in row_iterator)
            actual_row_count += extra_row_count
            if actual_row_count != len(expected_rows):
                mismatches.append(
                    {
                        "工作表": sheet_name,
                        "字段": "行数",
                        "实际": actual_row_count,
                        "预期": len(expected_rows),
                    }
                )
    finally:
        output_workbook.close()
        template_workbook.close()

    return {
        "状态": "通过" if not mismatches else "失败",
        "工作表": list(expected_sheet_rows),
        "门店名称": store_name,
        "商家门店编码": expected_code,
        "上线候选商品数": len(online_codes),
        "下线排除商品数": len(offline_codes - online_codes),
        "上传商品数": sum(len(rows) for rows in expected_sheet_rows.values()),
        "爆品商品数": sum(
            len(expected_sheet_rows.get(sheet_name, []))
            for sheet_name in EXPLOSIVE_UPLOAD_SHEET_NAMES.values()
        ),
        "快消上传商品数": sum(
            len(rows) for name, rows in expected_sheet_rows.items() if name.endswith("-快消")
        ),
        "耐用上传商品数": sum(
            len(rows) for name, rows in expected_sheet_rows.items() if name.endswith("-耐用")
        ),
        "折扣商品数": sum(
            len(rows)
            for name, rows in expected_sheet_rows.items()
            if name.startswith(DISCOUNT_UPLOAD_SHEET_PREFIX)
        ),
        "折扣Sheet数": sum(
            1
            for name in expected_sheet_rows
            if name.startswith(DISCOUNT_UPLOAD_SHEET_PREFIX)
        ),
        "每个折扣Sheet上限": DISCOUNT_SHEET_MAX_ROWS,
        "分Sheet商品数": {
            name: len(rows) for name, rows in expected_sheet_rows.items()
        },
        "字段数": len(expected_headers),
        "不一致数": len(mismatches),
        "不一致示例": mismatches,
    }


def retain_activity_upload_sheets_only(
    output_path: Path,
    *,
    big_categories: tuple[str, ...] = ("耐用",),
) -> list[str]:
    allowed_suffixes = tuple(f"-{big_category}" for big_category in big_categories)
    workbook = load_workbook(output_path)
    try:
        retained = [
            name
            for name in workbook.sheetnames
            if is_activity_upload_sheet_name(name) and name.endswith(allowed_suffixes)
        ]
        if not retained:
            raise ValueError("耐用上传版没有生成可保留的上传Sheet")
        for sheet_name in list(workbook.sheetnames):
            if sheet_name not in retained:
                workbook.remove(workbook[sheet_name])
        workbook.save(output_path)
        return retained
    finally:
        workbook.close()
