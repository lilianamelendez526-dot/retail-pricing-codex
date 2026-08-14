from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import pandas as pd

from retail_calc_web.beijing_activity_prices import (
    attach_beijing_activity_prices,
    load_beijing_activity_prices,
)


class BeijingActivityPriceTests(unittest.TestCase):
    def build_source(self, directory: str) -> Path:
        path = Path(directory) / "北京活动价.xlsx"
        pd.DataFrame(
            {
                "商品编码": [1001.0, "1001", "1002", "1002", ""],
                "促销价": [9.0, 8.0, 7.0, 6.0, 5.0],
                "活动开始时间": [
                    "2026-08-01",
                    "2026-08-10",
                    "2026-08-09",
                    "2026-08-09",
                    "2026-08-10",
                ],
            }
        ).to_excel(path, index=False, sheet_name="活动价")
        return path

    def test_latest_date_and_later_source_row_win(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            lookup, summary = load_beijing_activity_prices(
                self.build_source(temp_dir)
            )
            by_code = lookup.set_index("_商品编码键")

            self.assertEqual(by_code.at["1001", "北京活动价"], 8.0)
            self.assertEqual(by_code.at["1002", "北京活动价"], 6.0)
            self.assertEqual(summary["unique_codes"], 2)
            self.assertEqual(summary["duplicate_codes"], 2)
            self.assertEqual(
                summary["latest_same_date_conflicting_price_codes"],
                1,
            )

    def test_all_own_rows_receive_price_and_match_status(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            own_pool = pd.DataFrame(
                {
                    "商品编码": ["1001", "1002", "9999"],
                    "商品名称": ["商品一", "商品二", "商品三"],
                }
            )
            result, summary = attach_beijing_activity_prices(
                own_pool,
                self.build_source(temp_dir),
            )

            self.assertEqual(result["北京活动价"].tolist()[:2], [8.0, 6.0])
            self.assertTrue(pd.isna(result.loc[2, "北京活动价"]))
            self.assertEqual(
                result["北京活动价匹配状态"].tolist(),
                ["已匹配", "已匹配", "未匹配"],
            )
            self.assertEqual(summary["matched_own_rows"], 2)
            self.assertEqual(summary["unmatched_own_rows"], 1)


if __name__ == "__main__":
    unittest.main()
