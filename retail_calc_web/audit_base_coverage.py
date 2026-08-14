from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import load_workbook


def normalize_id(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text


def find_header(ws, candidates: set[str], max_rows: int = 10) -> tuple[int, int] | None:
    for row_idx in range(1, min(ws.max_row, max_rows) + 1):
        for col_idx in range(1, ws.max_column + 1):
            value = ws.cell(row_idx, col_idx).value
            if value is not None and str(value).strip() in candidates:
                return row_idx, col_idx
    return None


def read_order_codes(order_path: Path) -> set[str]:
    workbook = load_workbook(order_path, read_only=True, data_only=True)
    try:
        for ws in workbook.worksheets:
            header = find_header(ws, {"仓店商品编码"})
            if not header:
                continue
            header_row, code_col = header
            return {
                normalize_id(row[0])
                for row in ws.iter_rows(
                    min_row=header_row + 1,
                    min_col=code_col,
                    max_col=code_col,
                    values_only=True,
                )
                if normalize_id(row[0])
            }
    finally:
        workbook.close()
    raise ValueError(f"订单文件未找到仓店商品编码列: {order_path}")


def audit_workbook(path: Path, order_codes: set[str]) -> list[tuple[str, str, int, int, int]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    results: list[tuple[str, str, int, int, int]] = []
    try:
        for ws in workbook.worksheets:
            header = find_header(ws, {"商品编码", "仓店商品编码"})
            if not header:
                continue
            header_row, code_col = header
            codes = {
                normalize_id(row[0])
                for row in ws.iter_rows(
                    min_row=header_row + 1,
                    min_col=code_col,
                    max_col=code_col,
                    values_only=True,
                )
                if normalize_id(row[0])
            }
            overlap = len(codes & order_codes)
            missing = len(order_codes - codes)
            results.append((ws.title, str(ws.cell(header_row, code_col).value), len(codes), overlap, missing))
    finally:
        workbook.close()
    return results


def main() -> None:
    if len(sys.argv) < 3:
        raise SystemExit("用法: audit_base_coverage.py 订单文件 候选文件...")
    order_path = Path(sys.argv[1])
    order_codes = read_order_codes(order_path)
    print(f"ORDER_UNIQUE_CODES={len(order_codes)}")
    for raw_path in sys.argv[2:]:
        path = Path(raw_path)
        print(f"\nFILE={path}")
        try:
            results = audit_workbook(path, order_codes)
        except Exception as exc:
            print(f"ERROR={type(exc).__name__}: {exc}")
            continue
        for sheet, header, unique_codes, overlap, missing in results:
            print(
                f"SHEET={sheet}\tHEADER={header}\tUNIQUE={unique_codes}"
                f"\tOVERLAP={overlap}\tMISSING={missing}"
            )


if __name__ == "__main__":
    main()
