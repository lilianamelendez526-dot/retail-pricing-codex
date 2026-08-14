from __future__ import annotations

import unittest

import pandas as pd

from retail_calc_web.multi_spu_pipeline import apply_competitor_spu_overrides


class CompetitorSpuOverrideTests(unittest.TestCase):
    def setUp(self) -> None:
        self.overrides = {
            "乐购达": {
                "10001": "人工复核SPU-A",
                "SKU:90003": "人工复核SPU-B",
            }
        }

    def test_all_items_in_same_group_inherit_reviewed_spu(self) -> None:
        frame = pd.DataFrame(
            {
                "商品ID": [10001, 10001, None, 20002],
                "sku_id": ["90001", "90002", "90003", "90004"],
                "最终SPU标签": ["旧SPU-1", "旧SPU-2", "旧SPU-3", "不变SPU"],
                "SPU标签来源": ["机器"] * 4,
                "SPU确认动作": ["机器"] * 4,
                "SPU确认依据": [""] * 4,
                "spu详情": [""] * 4,
            }
        )

        result, stats = apply_competitor_spu_overrides(
            frame, "乐购达", "商品池", self.overrides
        )

        self.assertEqual(
            result["最终SPU标签"].tolist(),
            ["人工复核SPU-A", "人工复核SPU-A", "人工复核SPU-B", "不变SPU"],
        )
        self.assertEqual(stats["命中商品组数"], 2)
        self.assertEqual(stats["命中记录数"], 3)
        self.assertEqual(stats["与机器SPU不同记录数"], 3)
        self.assertTrue(
            result.loc[:2, "SPU确认依据"].str.contains("商品组内全部商品自动继承").all()
        )

    def test_group_sheet_uses_group_code_and_unmatched_keeps_original(self) -> None:
        frame = pd.DataFrame(
            {
                "商品组编码": [10001, 20002],
                "最终SPU标签": ["旧SPU", "保留SPU"],
                "SPU标签来源": ["机器", "机器"],
                "SPU确认动作": ["机器", "机器"],
                "SPU确认依据": ["", ""],
                "spu详情": ["", ""],
            }
        )

        result, stats = apply_competitor_spu_overrides(
            frame, "乐购达", "商品组", self.overrides
        )

        self.assertEqual(result["最终SPU标签"].tolist(), ["人工复核SPU-A", "保留SPU"])
        self.assertEqual(stats["命中商品组数"], 1)
        self.assertEqual(stats["命中记录数"], 1)

    def test_reviewed_group_does_not_override_strict_inheritance(self) -> None:
        frame = pd.DataFrame(
            {
                "商品ID": [10001, 10001],
                "sku_id": ["90001", "90002"],
                "最终SPU标签": ["我方严格SPU", "机器SPU"],
                "SPU标签来源": ["严格继承-UPC唯一", "机器语义归类"],
                "SPU确认动作": ["严格继承保留", "机器归类"],
                "SPU确认依据": ["UPC唯一命中", ""],
                "spu详情": ["", ""],
            }
        )

        result, stats = apply_competitor_spu_overrides(
            frame, "乐购达", "商品池", self.overrides
        )

        self.assertEqual(result["最终SPU标签"].tolist(), ["我方严格SPU", "人工复核SPU-A"])
        self.assertEqual(stats["严格继承保护记录数"], 1)
        self.assertEqual(stats["命中记录数"], 1)


if __name__ == "__main__":
    unittest.main()
