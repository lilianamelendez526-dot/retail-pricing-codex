from __future__ import annotations

import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pandas as pd

from retail_calc_web.multi_competitor_pipeline import load_own_group_spu_map


class OwnGroupSpuSourceTest(unittest.TestCase):
    def test_reads_group_code_and_fixed_spu_column(self) -> None:
        workbook = SimpleNamespace(sheet_names=["我方商品组"])
        groups = pd.DataFrame(
            {
                "商品组编码": ["1012168"],
                "spu": ["雨伞"],
                "建议新spu": ["旧字段不应优先"],
            }
        )

        with patch(
            "retail_calc_web.multi_competitor_pipeline.pd.ExcelFile",
            return_value=workbook,
        ), patch(
            "retail_calc_web.multi_competitor_pipeline.pd.read_excel",
            return_value=groups,
        ):
            result = load_own_group_spu_map(Path("我方商品基准值.xlsx"))

        self.assertEqual(result, {"1012168": "雨伞"})


if __name__ == "__main__":
    unittest.main()
