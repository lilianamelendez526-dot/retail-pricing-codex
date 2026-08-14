from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

from retail_calc_web.subsidy_comparison_data import build_report


HEADERS = (
    "容量层级",
    "净利率类型",
    "竞对/市场第一销量",
    "我方销量",
    "销量差值",
    "竞对/市场第一交易额",
    "我方交易额",
    "交易额差值",
    "竞对/市场第一补贴率",
    "我方历史补贴率",
    "补贴率差值",
    "我方新补贴率",
    "竞对/市场第一净利率",
    "我方历史补贴净利率",
    "我方新补贴净利率",
    "竞对/市场第一净利润",
    "我方历史净利润",
    "我方新补贴净利润",
)


def write_comparison_workbook(report: dict[str, object], output_path: Path) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    header_fill = PatternFill("solid", fgColor="008D76")
    band_fill = PatternFill("solid", fgColor="E8F6F2")
    total_fill = PatternFill("solid", fgColor="FFF2CC")

    sheets = report.get("sheets", {})
    if not isinstance(sheets, dict) or not sheets:
        raise RuntimeError("补贴率与净利润对比报表没有可写入的数据")

    for table_index, (sheet_name, rows) in enumerate(sheets.items(), start=1):
        if not isinstance(rows, list) or len(rows) != 21:
            raise RuntimeError(f"{sheet_name} 期望21行，实际{len(rows) if isinstance(rows, list) else 0}行")
        sheet = workbook.create_sheet(str(sheet_name)[:31])
        sheet.append(HEADERS)
        for row_index, row in enumerate(rows, start=2):
            sheet.append(
                (
                    row["capacity"],
                    row["margin"],
                    row["competitor_sales"],
                    row["own_sales"],
                    f"=C{row_index}-D{row_index}",
                    row["competitor_trade"],
                    row["own_trade"],
                    f"=F{row_index}-G{row_index}",
                    row["competitor_rate"],
                    row["own_old_rate"],
                    f"=I{row_index}-J{row_index}",
                    row["own_new_rate"],
                    row["competitor_net_margin"],
                    row["own_old_net_margin"],
                    row["own_new_net_margin"],
                    row["competitor_net_profit"],
                    row["own_old_net_profit"],
                    row["own_new_net_profit"],
                )
            )

        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = Font(color="FFFFFF", bold=True, size=11)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet.row_dimensions[1].height = 42

        for row_index in range(2, 23):
            if row_index % 2 == 0:
                for cell in sheet[row_index]:
                    cell.fill = band_fill
            for cell in sheet[row_index]:
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            sheet.cell(row_index, 1).alignment = Alignment(horizontal="center", vertical="center")
            sheet.cell(row_index, 2).alignment = Alignment(horizontal="center", vertical="center")
            for column in range(3, 9):
                sheet.cell(row_index, column).number_format = "#,##0.00"
            for column in range(9, 16):
                sheet.cell(row_index, column).number_format = "0.00%"
            for column in range(16, 19):
                sheet.cell(row_index, column).number_format = "#,##0.00"

        for cell in sheet[22]:
            cell.fill = total_fill
            cell.font = Font(bold=True, color="4D3A00")

        for column in ("A", "B"):
            sheet.column_dimensions[column].width = 17
        for column in ("C", "D", "E", "F", "G", "H"):
            sheet.column_dimensions[column].width = 16
        for column in ("I", "J", "K", "L", "M", "N", "O", "P", "Q", "R"):
            sheet.column_dimensions[column].width = 19
        sheet.freeze_panes = "A2"
        sheet.sheet_view.showGridLines = False

        table = Table(displayName=f"ComparisonTable{table_index}", ref="A1:R22")
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium4",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=False,
            showColumnStripes=False,
        )
        sheet.add_table(table)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def build_subsidy_comparison_report(source_path: Path, output_path: Path) -> dict[str, object]:
    source_path = source_path.resolve()
    output_path = output_path.resolve()
    report = build_report(source_path)
    write_comparison_workbook(report, output_path)
    if not output_path.exists():
        raise RuntimeError("补贴率与净利润对比报表未生成")
    sheets = report["sheets"]
    return {
        "comparison_output": str(output_path),
        "comparison_sheet_count": len(sheets),
        "comparison_sheets": list(sheets),
        "competitors": report["competitors"],
        "spu_count": report["spu_count"],
    }


def main() -> None:
    if len(sys.argv) != 3:
        raise SystemExit("用法：subsidy_comparison_report.py 完整结果.xlsx 输出.xlsx")
    result = build_subsidy_comparison_report(Path(sys.argv[1]), Path(sys.argv[2]))
    print(result)


if __name__ == "__main__":
    main()
