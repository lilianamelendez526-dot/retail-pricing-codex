from __future__ import annotations

import json
import math
from pathlib import Path

import xlsxwriter


def is_identifier_column(name: str) -> bool:
    normalized = str(name).lower()
    return (
        "编码" in normalized
        or "sku" in normalized
        or "spuid" in normalized
        or "商品id" in normalized
        or normalized == "upc"
        or "upc码" in normalized
        or "清单" in normalized
    )


def column_width(name: str) -> int:
    if name in {
        "商品名称",
        "商品组名称",
        "锚定商品名称",
        "商品详情内容",
        "描述",
        "锚定品判断逻辑",
    }:
        return 36
    if name in {
        "商品编码清单",
        "UPC清单",
        "SKU清单",
        "全部规格清单",
        "规格清单",
        "匹配竞对sku_id",
        "匹配竞对spuid",
        "匹配我方商品编码",
        "匹配我方spuid",
    }:
        return 42
    if name in {
        "我方售价来源",
        "我方进价来源",
        "原活动价来源",
        "进价规则",
        "匹配活动名称",
    }:
        return 30
    if name == "图片链接":
        return 30
    if name in {"规格", "商品组规格", "锚定规格", "锚定商品规格"}:
        return 22
    if is_identifier_column(name):
        return 20
    if "分类" in name or "类目" in name:
        return 16
    if "状态" in name or "类型" in name:
        return 16
    return 13


def normalized_value(value: object) -> object:
    if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
        return None
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def export_json_workbook(work_dir: Path, output_path: Path) -> None:
    manifest = json.loads(
        (work_dir / "manifest.json").read_text(encoding="utf-8")
    )
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = xlsxwriter.Workbook(
        str(output_path),
        {
            "constant_memory": True,
            "strings_to_formulas": False,
            "strings_to_urls": False,
            "nan_inf_to_errors": False,
        },
    )
    workbook.use_zip64()
    header_format = workbook.add_format(
        {
            "bg_color": "#008F7A",
            "font_color": "#FFFFFF",
            "font_name": "Microsoft YaHei",
            "font_size": 10,
            "bold": True,
            "align": "center",
            "valign": "vcenter",
            "text_wrap": True,
            "border": 1,
            "border_color": "#D7E7E3",
        }
    )
    text_format = workbook.add_format({"num_format": "@"})
    currency_format = workbook.add_format({"num_format": "#,##0.00"})
    percentage_format = workbook.add_format({"num_format": "0.00%"})
    count_format = workbook.add_format({"num_format": "#,##0"})

    try:
        for sheet_name in manifest["sheetOrder"]:
            payload_path = Path(manifest["sheets"][sheet_name]["file"])
            payload = json.loads(payload_path.read_text(encoding="utf-8"))
            columns = [str(column) for column in payload["columns"]]
            rows = payload["rows"]
            formats = payload.get("formats", {})
            currency_columns = set(formats.get("currencyColumns", []))
            percentage_columns = set(formats.get("percentageColumns", []))
            count_columns = set(formats.get("countColumns", []))

            worksheet = workbook.add_worksheet(sheet_name[:31])
            worksheet.hide_gridlines(2)
            worksheet.freeze_panes(1, min(4, len(columns)))
            worksheet.set_row(0, 38)
            worksheet.write_row(0, 0, columns, header_format)
            worksheet.autofilter(0, 0, len(rows), max(0, len(columns) - 1))

            column_formats = []
            for column_index, name in enumerate(columns):
                if is_identifier_column(name):
                    cell_format = text_format
                elif name in percentage_columns:
                    cell_format = percentage_format
                elif name in currency_columns:
                    cell_format = currency_format
                elif name in count_columns:
                    cell_format = count_format
                else:
                    cell_format = None
                column_formats.append(cell_format)
                worksheet.set_column(
                    column_index,
                    column_index,
                    column_width(name),
                )

            for row_index, row in enumerate(rows, start=1):
                for column_index, value in enumerate(row):
                    worksheet.write(
                        row_index,
                        column_index,
                        normalized_value(value),
                        column_formats[column_index],
                    )
    finally:
        workbook.close()
