from __future__ import annotations

import math
import re
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


CODE_ALIASES = ("我方商品编码", "商品编码", "原商品编码")
PRICE_ALIASES = ("手动活动价", "活动价", "促销价")
SIMPLIFIED_COLUMNS = (
    "商品编码",
    "UPC",
    "spuid",
    "多规格商品类型",
    "是否多规格锚定品",
    "大类",
    "一级分类",
    "二级分类",
    "三级分类",
    "商品名称",
    "规格",
    "我方售价",
    "我方进价",
    "我方活动价",
    "北京活动价",
    "我方销量",
    "补贴率",
    "建议新spu",
    "所属商品组角色",
    "小仓海博id",
    "乐心宜海博id",
    "城市",
    "门店名称",
    "是否本店上线",
    "最终商品组角色",
    "门店一级标签",
    "门店二级标签",
    "竞对商品名称",
    "竞对规格",
    "竞对售价",
    "竞对活动价",
    "竞对销量修正值",
    "我方商品组总销量",
    "系统活动价",
    "我方新补贴率",
    "是否净利率兜底",
    "是否补贴率兜底",
    "新增-活动类型",
    "我方商品编码",
    "海博id",
    "系统活动价活动类型",
    "手动活动价",
    "手动活动价类型",
    "最终活动价",
    "最终活动价来源",
    "活动价计算竞对编码",
    "活动价计算完整说明",
)

SIMPLIFIED_IDENTIFIER_COLUMNS = {
    "商品编码",
    "UPC",
    "spuid",
    "小仓海博id",
    "乐心宜海博id",
    "我方商品编码",
    "海博id",
    "活动价计算竞对编码",
}

TEXT_FIELD_ALIASES: dict[str, tuple[str, ...]] = {
    "商品编码": ("商品编码", "原商品编码"),
    "UPC": ("UPC", "upc"),
    "spuid": ("spuid", "所属商品组编码", "商品组编码"),
    "多规格商品类型": ("多规格商品类型", "是否多规格"),
    "是否多规格锚定品": ("是否多规格锚定品",),
    "大类": ("大类",),
    "一级分类": ("一级分类", "一级类目"),
    "二级分类": ("二级分类", "二级类目"),
    "三级分类": ("三级分类", "三级类目"),
    "商品名称": ("商品名称",),
    "规格": ("规格",),
    "建议新spu": ("建议新spu", "正式SPU", "spu"),
    "所属商品组角色": ("所属商品组角色",),
    "小仓海博id": ("小仓海博id",),
    "乐心宜海博id": ("乐心宜海博id",),
    "城市": ("城市",),
    "门店名称": ("门店名称",),
    "是否本店上线": ("是否本店上线", "是否上线"),
    "最终商品组角色": ("最终商品组角色", "所属商品组角色"),
    "门店一级标签": ("门店一级标签",),
    "门店二级标签": ("门店二级标签",),
    "是否净利率兜底": ("是否净利率兜底",),
    "是否补贴率兜底": ("是否补贴率兜底",),
    "竞对商品名称": ("竞对商品名称", "活动价参考商品组名称"),
    "竞对规格": ("竞对规格",),
    "我方商品编码": ("商品编码", "原商品编码"),
    "新增-活动类型": ("新增-活动类型", "系统活动价活动类型"),
    "系统活动价活动类型": ("系统活动价活动类型",),
    "手动活动价类型": ("手动活动价类型",),
    "最终活动价来源": ("最终活动价来源",),
    "活动价计算竞对编码": (
        "活动价计算竞对编码",
        "参考竞对SKU",
        "活动价参考竞对SKU",
        "匹配上的竞对商品编码",
    ),
    "活动价计算完整说明": (
        "活动价计算完整说明",
        "活动价测算详细逻辑",
        "活动价测算详细说明",
        "计算说明",
    ),
}

NUMBERED_LOGIC_FIELDS = {
    "活动价测算详细逻辑",
    "活动价计算完整说明",
    "全流程判断逻辑",
}

NUMERIC_FIELD_ALIASES: dict[str, tuple[str, ...]] = {
    "我方售价": ("我方售价",),
    "我方进价": ("我方进价",),
    "我方活动价": ("我方活动价", "原活动价"),
    "北京活动价": ("北京活动价",),
    "我方销量": ("我方销量",),
    "补贴率": ("补贴率", "原活动补贴率", "活动价原补贴率"),
    "竞对售价": ("竞对售价",),
    "竞对活动价": ("竞对活动价",),
    "竞对销量修正值": ("竞对销量修正值",),
    "我方商品组总销量": ("我方商品组总销量",),
    "系统活动价": ("系统活动价",),
    "我方新补贴率": ("我方新补贴率",),
    "手动活动价": ("手动活动价",),
    "最终活动价": ("最终活动价",),
}


def clean(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "null"} else text


def format_numbered_logic(value: object) -> str:
    """Format semicolon-delimited rule layers as numbered Excel lines."""
    text = clean(value)
    if not text:
        return ""
    parts = []
    for raw_part in re.split(r"[；\n]+", text):
        part = clean(raw_part)
        if not part:
            continue
        part = re.sub(r"^\s*\d+\s*[、.]\s*", "", part)
        if part:
            parts.append(part)
    return "\n".join(
        f"{index}、{part}" for index, part in enumerate(parts, start=1)
    )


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


def _find_header_row(raw: pd.DataFrame) -> tuple[int, str, str] | None:
    for row_index in range(min(len(raw), 15)):
        headers = [clean(value) for value in raw.iloc[row_index].tolist()]
        code = next((alias for alias in CODE_ALIASES if alias in headers), "")
        price = next((alias for alias in PRICE_ALIASES if alias in headers), "")
        if code and price:
            return row_index, code, price
    return None


def load_manual_activity_prices(path: Path | None) -> dict[str, float]:
    if path is None:
        return {}
    path = path.resolve()
    if not path.exists():
        raise FileNotFoundError(f"手动活动价文件不存在：{path.name}")

    workbook = pd.ExcelFile(path)
    prices: dict[str, float] = {}
    matched_sheet = False
    for sheet_name in workbook.sheet_names:
        raw = pd.read_excel(
            workbook,
            sheet_name=sheet_name,
            header=None,
            dtype=object,
            nrows=15,
        )
        located = _find_header_row(raw)
        if located is None:
            continue
        matched_sheet = True
        header_row, code_column, price_column = located
        frame = pd.read_excel(
            workbook,
            sheet_name=sheet_name,
            header=header_row,
            dtype=object,
        )
        for excel_row, record in enumerate(frame.to_dict("records"), start=header_row + 2):
            code = normalize_identifier(record.get(code_column))
            raw_price = record.get(price_column)
            if not code or not clean(raw_price):
                continue
            try:
                price = float(raw_price)
            except (TypeError, ValueError) as exc:
                raise ValueError(
                    f"手动活动价文件 {sheet_name} 第{excel_row}行价格不是数字"
                ) from exc
            if not math.isfinite(price):
                raise ValueError(
                    f"手动活动价文件 {sheet_name} 第{excel_row}行价格无效"
                )
            previous = prices.get(code)
            if previous is not None and abs(previous - price) > 1e-9:
                raise ValueError(
                    f"手动活动价文件中商品编码 {code} 存在两个不同价格："
                    f"{previous:g}、{price:g}"
                )
            prices[code] = price

    if not matched_sheet:
        raise ValueError(
            "手动活动价文件未找到表头：需同时包含“我方商品编码/商品编码”"
            "和“手动活动价/活动价/促销价”"
        )
    return prices


def classify_activity_price(activity_price: object, sale_price: object) -> str:
    if activity_price is None or pd.isna(activity_price):
        return ""
    try:
        activity = float(activity_price)
        sale = float(sale_price)
    except (TypeError, ValueError):
        return "异常"
    if not math.isfinite(activity) or not math.isfinite(sale) or sale <= 0:
        return "异常"
    ratio = activity / sale
    if ratio < 0 or ratio > 1 + 1e-9:
        return "异常"
    if ratio < 0.3:
        return "爆品"
    if ratio < 1 - 1e-9:
        return "折扣"
    if abs(ratio - 1) <= 1e-9:
        return "原价"
    return "异常"


def apply_manual_activity_prices(
    result_df: pd.DataFrame,
    manual_path: Path | None,
) -> tuple[pd.DataFrame, dict[str, object]]:
    result = result_df.copy()
    manual_prices = load_manual_activity_prices(manual_path)
    codes = result["商品编码"].map(normalize_identifier)
    sale = pd.to_numeric(result["我方售价"], errors="coerce")

    system_candidates = ("系统活动价", "最终活动价2", "建议活动价")
    system_price = pd.Series(np.nan, index=result.index, dtype=float)
    for column in system_candidates:
        if column in result.columns:
            candidate = pd.to_numeric(result[column], errors="coerce")
            system_price = system_price.where(system_price.notna(), candidate)
    manual_price = pd.to_numeric(codes.map(manual_prices), errors="coerce")
    final_price = manual_price.where(manual_price.notna(), system_price)

    result["系统活动价"] = system_price
    result["系统活动价活动类型"] = [
        classify_activity_price(price, own_sale)
        for price, own_sale in zip(system_price, sale)
    ]
    result["新增-活动类型"] = result["系统活动价活动类型"]
    result["手动活动价"] = manual_price
    result["手动活动价类型"] = [
        classify_activity_price(price, own_sale)
        for price, own_sale in zip(manual_price, sale)
    ]
    result["最终活动价"] = final_price
    result["最终活动价来源"] = np.where(
        manual_price.notna(),
        "手动版",
        "系统版",
    )
    result["最终活动价活动类型"] = np.where(
        manual_price.notna(),
        result["手动活动价类型"],
        result["系统活动价活动类型"],
    )
    result["活动价计算竞对编码"] = _first_identifier(
        result,
        TEXT_FIELD_ALIASES["活动价计算竞对编码"],
    )
    system_explanation = _first_text(
        result,
        TEXT_FIELD_ALIASES["活动价计算完整说明"],
    )
    result["活动价计算完整说明"] = [
        format_numbered_logic(
            "；".join(
                part
                for part in (
                    clean(base),
                    f"活动价计算竞对编码={competitor_code or '无'}",
                    f"系统活动价={system:g}" if pd.notna(system) else "系统活动价=空",
                    f"手动活动价={manual:g}" if pd.notna(manual) else "手动活动价=空",
                    f"最终活动价={final:g}" if pd.notna(final) else "最终活动价=空",
                    f"最终活动价来源={source}",
                )
                if part
            )
        )
        for base, competitor_code, system, manual, final, source in zip(
            system_explanation,
            result["活动价计算竞对编码"],
            system_price,
            manual_price,
            final_price,
            result["最终活动价来源"],
        )
    ]

    matched_codes = set(codes[codes.isin(manual_prices)])
    unmatched_codes = set(manual_prices) - set(codes)
    return result, {
        "手动活动价输入商品数": len(manual_prices),
        "手动活动价命中商品数": len(matched_codes),
        "手动活动价未命中商品数": len(unmatched_codes),
        "手动活动价未命中商品编码": sorted(unmatched_codes),
    }


def _first_text(frame: pd.DataFrame, candidates: tuple[str, ...]) -> pd.Series:
    result = pd.Series("", index=frame.index, dtype=object)
    for column in candidates:
        if column not in frame.columns:
            continue
        values = frame[column].map(clean)
        result = result.where(result.ne(""), values)
    return result


def _first_identifier(
    frame: pd.DataFrame,
    candidates: tuple[str, ...],
) -> pd.Series:
    return _first_text(frame, candidates).map(normalize_identifier)


def _first_numeric(
    frame: pd.DataFrame,
    candidates: tuple[str, ...],
) -> pd.Series:
    result = pd.Series(np.nan, index=frame.index, dtype=float)
    for column in candidates:
        if column not in frame.columns:
            continue
        values = pd.to_numeric(frame[column], errors="coerce")
        result = result.where(result.notna(), values)
    return result


def _own_product_rows(frame: pd.DataFrame, target_brand: str) -> pd.DataFrame:
    if "是否目标品牌商品" in frame.columns:
        target_flag = frame["是否目标品牌商品"].map(clean)
        if target_flag.eq("是").any():
            return frame.loc[target_flag.eq("是")].copy()
    for column in ("目标品牌", "门店品牌"):
        if column not in frame.columns:
            continue
        brand = frame[column].map(clean)
        if brand.eq(target_brand).any():
            return frame.loc[brand.eq(target_brand)].copy()
    return frame.copy()


def build_simplified_activity_frame(
    result_df: pd.DataFrame,
    target_brand: str,
) -> pd.DataFrame:
    frame = _own_product_rows(result_df, target_brand)
    haibo_candidates = (
        ("小仓海博id", "海博id", "海博ID", "商品ID")
        if target_brand == "小仓生活"
        else ("乐心宜海博id", "海博id", "海博ID", "商品ID")
    )
    values: dict[str, pd.Series] = {}
    for column in SIMPLIFIED_COLUMNS:
        if column == "海博id":
            values[column] = _first_identifier(frame, haibo_candidates)
        elif column == "新增-活动类型":
            source_type = _first_text(frame, TEXT_FIELD_ALIASES[column])
            system_price = _first_numeric(
                frame,
                ("系统活动价", "最终活动价2", "建议活动价"),
            )
            sale_price = _first_numeric(frame, ("我方售价",))
            calculated_type = pd.Series(
                [
                    classify_activity_price(price, sale)
                    for price, sale in zip(system_price, sale_price)
                ],
                index=frame.index,
                dtype=object,
            )
            values[column] = source_type.where(source_type.ne(""), calculated_type)
        elif column == "活动价计算完整说明":
            values[column] = _first_text(
                frame,
                TEXT_FIELD_ALIASES[column],
            ).map(format_numbered_logic)
        elif column in NUMERIC_FIELD_ALIASES:
            values[column] = _first_numeric(
                frame,
                NUMERIC_FIELD_ALIASES[column],
            )
        elif column in SIMPLIFIED_IDENTIFIER_COLUMNS:
            values[column] = _first_identifier(
                frame,
                TEXT_FIELD_ALIASES[column],
            )
        else:
            values[column] = _first_text(
                frame,
                TEXT_FIELD_ALIASES.get(column, (column,)),
            )
    simplified = pd.DataFrame(values, index=frame.index)
    return simplified[list(SIMPLIFIED_COLUMNS)]


def build_simplified_activity_workbook(
    result_df: pd.DataFrame,
    output_path: Path,
    target_brand: str,
    simplified: pd.DataFrame | None = None,
) -> dict[str, object]:
    if simplified is None:
        simplified = build_simplified_activity_frame(result_df, target_brand)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "我方商品池"
    sheet.append(list(simplified.columns))
    for values in simplified.itertuples(index=False, name=None):
        sheet.append([None if pd.isna(value) else value for value in values])

    header_fill = PatternFill("solid", fgColor="0B6E5B")
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 28
    price_columns = {
        "我方售价",
        "我方进价",
        "我方活动价",
        "北京活动价",
        "竞对售价",
        "竞对活动价",
        "系统活动价",
        "手动活动价",
        "最终活动价",
    }
    rate_columns = {"补贴率", "我方新补贴率"}
    wrapped_columns = {
        "商品名称",
        "规格",
        "竞对商品名称",
        "竞对规格",
        "活动价计算完整说明",
    }
    for index, column in enumerate(SIMPLIFIED_COLUMNS, start=1):
        width = 42 if column in {"商品名称", "竞对商品名称"} else 18
        if column in {"规格", "竞对规格"}:
            width = 24
        if column == "活动价计算完整说明":
            width = 80
        sheet.column_dimensions[get_column_letter(index)].width = width
    for row in range(2, sheet.max_row + 1):
        for column_index, column in enumerate(SIMPLIFIED_COLUMNS, start=1):
            cell = sheet.cell(row, column_index)
            if column in SIMPLIFIED_IDENTIFIER_COLUMNS:
                cell.number_format = "@"
            elif column in price_columns:
                cell.number_format = "0.00"
            elif column in rate_columns:
                cell.number_format = "0.00%"
            if column in wrapped_columns:
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        logic_value = sheet.cell(
            row,
            SIMPLIFIED_COLUMNS.index("活动价计算完整说明") + 1,
        ).value
        logic_lines = max(str(logic_value or "").count("\n") + 1, 1)
        sheet.row_dimensions[row].height = min(max(22, logic_lines * 16), 180)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()
    return {
        "simplified_output": str(output_path),
        "simplified_rows": len(simplified),
        "simplified_columns": list(simplified.columns),
    }


def validate_simplified_activity_workbook(
    output_path: Path,
    expected: pd.DataFrame,
) -> dict[str, object]:
    def numeric_value(value: object) -> float | None:
        if value is None or pd.isna(value):
            return None
        try:
            numeric = float(value)
        except (TypeError, ValueError):
            return None
        return numeric if math.isfinite(numeric) else None

    workbook = load_workbook(output_path, read_only=True, data_only=True)
    try:
        if "我方商品池" not in workbook.sheetnames:
            return {
                "核对行数": 0,
                "字段不一致数": len(expected),
                "工作表": workbook.sheetnames,
                "状态": "失败",
            }
        sheet = workbook["我方商品池"]
        row_iterator = sheet.iter_rows(values_only=True)
        actual_headers = list(next(row_iterator, ()))
        expected_headers = list(SIMPLIFIED_COLUMNS)
        if actual_headers != expected_headers:
            return {
                "核对行数": 0,
                "字段不一致数": len(expected),
                "实际字段": actual_headers,
                "预期字段": expected_headers,
                "状态": "失败",
            }

        mismatch_count = 0
        checked_rows = 0
        mismatch_examples: list[dict[str, object]] = []
        actual_rows = list(row_iterator)
        if len(actual_rows) != len(expected):
            mismatch_count += abs(len(actual_rows) - len(expected))

        for row_index, (actual_row, expected_row) in enumerate(
            zip(actual_rows, expected.itertuples(index=False, name=None)),
            start=2,
        ):
            checked_rows += 1
            for column, actual_value, expected_value in zip(
                expected_headers,
                actual_row,
                expected_row,
            ):
                if column in NUMERIC_FIELD_ALIASES:
                    actual_number = numeric_value(actual_value)
                    expected_number = numeric_value(expected_value)
                    matches = (
                        actual_number is None
                        and expected_number is None
                        or actual_number is not None
                        and expected_number is not None
                        and abs(actual_number - expected_number) <= 1e-10
                    )
                elif column in SIMPLIFIED_IDENTIFIER_COLUMNS:
                    matches = (
                        normalize_identifier(actual_value)
                        == normalize_identifier(expected_value)
                    )
                else:
                    matches = clean(actual_value) == clean(expected_value)
                if matches:
                    continue
                mismatch_count += 1
                if len(mismatch_examples) < 20:
                    mismatch_examples.append(
                        {
                            "行号": row_index,
                            "字段": column,
                            "写入值": actual_value,
                            "预期值": expected_value,
                        }
                    )
        return {
            "核对行数": checked_rows,
            "字段不一致数": mismatch_count,
            "不一致示例": mismatch_examples,
            "状态": "通过" if mismatch_count == 0 else "失败",
        }
    finally:
        workbook.close()
