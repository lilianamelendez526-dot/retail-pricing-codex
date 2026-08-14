from __future__ import annotations

import json
import re
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_WORK_DIR = Path(__file__).resolve().parent
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "outputs" / "module1_competitor_match"
DEFAULT_OUTPUT_NAME = "乐购达百子湾-竞对数据匹配结果.xlsx"

THIN_BORDER = Border(
    left=Side(style="thin", color="E5E7EB"),
    right=Side(style="thin", color="E5E7EB"),
    top=Side(style="thin", color="E5E7EB"),
    bottom=Side(style="thin", color="E5E7EB"),
)
HEADER_STYLES = {
    "汇总": "0F766E",
    "竞对匹配底表-完整口径": "155E75",
    "我方门店同商圈匹配数据": "1D4ED8",
    "未命中输入项3商品池": "9A3412",
    "我方基准值数据": "1D4ED8",
}


def normalize_value(value: object) -> object:
    if value in {"", None}:
        return None
    return value


def is_identifier_header(header: str) -> bool:
    return bool(re.search(r"编码|SPUID|sku|UPC|商品id|商品ID|行号|图片ID", header))


def set_column_widths(ws, headers: list[str]) -> None:
    for idx, header in enumerate(headers, start=1):
        if "名称" in header or "说明" in header or "原因" in header:
            width = 34
        elif "规格" in header:
            width = 18
        elif is_identifier_header(header):
            width = 18
        elif "类型" in header or "方式" in header or "结果" in header:
            width = 16
        else:
            width = 12
        ws.column_dimensions[get_column_letter(idx)].width = width


def write_sheet(wb: Workbook, name: str, headers: list[str], rows: list[list[object]]) -> None:
    ws = wb.create_sheet(title=name)
    ws.freeze_panes = "A2"
    ws.append(headers)
    fill = PatternFill(fill_type="solid", fgColor=HEADER_STYLES.get(name, "0F766E"))
    for cell in ws[1]:
        cell.fill = fill
        cell.font = Font(bold=True, color="FFFFFF")
        cell.border = THIN_BORDER

    for row in rows:
        ws.append([normalize_value(v) for v in row])

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for idx, cell in enumerate(row, start=1):
            cell.border = THIN_BORDER
            header = headers[idx - 1]
            if is_identifier_header(header) and cell.value is not None:
                cell.number_format = "@"
                cell.value = str(cell.value)

    set_column_widths(ws, headers)
    ws.auto_filter.ref = ws.dimensions
    if name == "汇总":
        ws.column_dimensions["B"].width = 90


def main() -> None:
    work_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_WORK_DIR
    output_dir = Path(sys.argv[2]) if len(sys.argv) > 2 else DEFAULT_OUTPUT_DIR
    output_name = sys.argv[3] if len(sys.argv) > 3 else DEFAULT_OUTPUT_NAME

    data_path = work_dir / "module1_competitor_match.json"
    output_path = output_dir / output_name
    payload = json.loads(data_path.read_text(encoding="utf-8"))

    wb = Workbook()
    wb.remove(wb.active)

    write_sheet(wb, "汇总", payload["summary_headers"], payload["summary_rows"])
    write_sheet(wb, "竞对匹配底表-完整口径", payload["full_headers"], payload["full_rows"])
    write_sheet(wb, "我方门店同商圈匹配数据", payload["final_headers"], payload["final_rows"])
    write_sheet(wb, "未命中输入项3商品池", payload["unmatched_headers"], payload["unmatched_rows"])
    write_sheet(wb, "我方基准值数据", payload["my_base_headers"], payload["my_base_rows"])

    output_dir.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(json.dumps({"outputPath": str(output_path)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
