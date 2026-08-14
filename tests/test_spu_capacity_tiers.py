from __future__ import annotations

import sys
import unittest
from pathlib import Path
from types import SimpleNamespace


ROOT = Path(__file__).resolve().parents[1]
for path in (ROOT, ROOT / "scripts"):
    if str(path) not in sys.path:
        sys.path.insert(0, str(path))

from scripts.spu_group_brand_runtime import (
    assign_capacity_tiers_for_durable,
    assign_capacity_tiers_for_fmcg,
    assign_relative_competition_states_for_durable,
    build_spu_sales_meta,
)


class SpuCapacityTierTests(unittest.TestCase):
    def test_durable_competition_uses_top10_percent_in_each_direction(self) -> None:
        metrics = {
            **{
                f"竞对领先{index:02d}": {
                    "我方SPU销量": 0,
                    "除我方外市场第一销量": 200 - index,
                    "SPU市场全样本交易额之和": 200 - index,
                }
                for index in range(20)
            },
            **{
                f"我方领先{index:02d}": {
                    "我方SPU销量": 100 - index,
                    "除我方外市场第一销量": 0,
                    "SPU市场全样本交易额之和": 100 - index,
                }
                for index in range(10)
            },
            "销量相同": {
                "我方SPU销量": 10,
                "除我方外市场第一销量": 10,
                "SPU市场全样本交易额之和": 1,
            },
        }

        result = assign_relative_competition_states_for_durable(metrics, metrics)

        self.assertEqual(
            sum(row["SPU竞争态势标签"] == "竞对强领先" for row in result.values()),
            3,
        )
        self.assertEqual(
            sum(row["SPU竞争态势标签"] == "我方强领先" for row in result.values()),
            1,
        )
        self.assertEqual(result["销量相同"]["领先方向"], "竞对领先")
        self.assertEqual(result["销量相同"]["SPU竞争态势标签"], "竞对弱领先")
        self.assertNotIn(
            "双方焦灼",
            {row["SPU竞争态势标签"] for row in result.values()},
        )

    def test_durable_top1_brand_excludes_own_brand(self) -> None:
        def profile(spu: str, sales: float, trade: float) -> SimpleNamespace:
            return SimpleNamespace(
                spu=spu,
                online=True,
                sales=sales,
                trade=trade,
                raw={"大类": "耐用"},
            )

        metadata = build_spu_sales_meta(
            {
                "我方": {"own": profile("测试SPU", 100, 1000)},
                "竞对A": {"a": profile("测试SPU", 90, 900)},
                "竞对B": {"b": profile("测试SPU", 80, 800)},
            }
        )

        self.assertEqual(metadata["测试SPU"]["SPUTop1竞对品牌"], "竞对A")
        self.assertEqual(metadata["测试SPU"]["SPUTop1竞对销量"], 90)
        self.assertEqual(metadata["测试SPU"]["SPU竞争态势标签"], "我方强领先")

    def test_durable_prefers_full_sample_metrics_over_top3_compatibility(self) -> None:
        metrics = {
            "全样本领先": {
                "SPU市场全样本销量之和": 1000,
                "SPU市场全样本交易额之和": 1000,
                "SPU市场前三销量之和": 1,
                "SPU市场前三交易额之和": 1,
            },
            "Top3领先": {
                "SPU市场全样本销量之和": 10,
                "SPU市场全样本交易额之和": 10,
                "SPU市场前三销量之和": 9999,
                "SPU市场前三交易额之和": 9999,
            },
        }

        result = assign_capacity_tiers_for_durable(metrics, metrics)

        self.assertEqual(result["全样本领先"]["SPU容量排名"], 1)
        self.assertEqual(result["Top3领先"]["SPU容量排名"], 2)
        self.assertIn(
            "指标来源=市场全样本总销量（我方+全部竞对）",
            result["全样本领先"]["SPU容量排名依据"],
        )

    def test_durable_trade_does_not_change_capacity_rank(self) -> None:
        metrics = {
            "A高销量低交易额": {
                "SPU市场全样本销量之和": 100,
                "SPU市场全样本交易额之和": 1,
            },
            "B低销量高交易额": {
                "SPU市场全样本销量之和": 99,
                "SPU市场全样本交易额之和": 999999,
            },
            "C同销量高交易额": {
                "SPU市场全样本销量之和": 100,
                "SPU市场全样本交易额之和": 9999999,
            },
        }

        result = assign_capacity_tiers_for_durable(metrics, metrics)

        self.assertEqual(result["A高销量低交易额"]["SPU容量排名"], 1)
        self.assertEqual(result["C同销量高交易额"]["SPU容量排名"], 2)
        self.assertEqual(result["B低销量高交易额"]["SPU容量排名"], 3)
        self.assertIn(
            "交易额不参与容量计算或并列决胜",
            result["A高销量低交易额"]["SPU容量排名依据"],
        )

    def test_fmcg_uses_first_and_top3_sales_union_thresholds(self) -> None:
        metrics = {
            "第一销量命中高": {
                "SPU市场第一销量": 100,
                "SPU市场前三销量之和": 100,
            },
            "Top3命中高": {
                "SPU市场第一销量": 80,
                "SPU市场前三销量之和": 150,
            },
            "第一销量命中中": {
                "SPU市场第一销量": 20,
                "SPU市场前三销量之和": 20,
            },
            "Top3命中中": {
                "SPU市场第一销量": 19,
                "SPU市场前三销量之和": 50,
            },
            "低容量": {
                "SPU市场第一销量": 19,
                "SPU市场前三销量之和": 49,
            },
        }

        result = assign_capacity_tiers_for_fmcg(metrics)
        self.assertEqual(result["第一销量命中高"]["SPU容量标签"], "高容量SPU")
        self.assertEqual(result["Top3命中高"]["SPU容量标签"], "高容量SPU")
        self.assertEqual(result["第一销量命中中"]["SPU容量标签"], "中容量SPU")
        self.assertEqual(result["Top3命中中"]["SPU容量标签"], "中容量SPU")
        self.assertEqual(result["低容量"]["SPU容量标签"], "低容量SPU")

    def test_durable_and_fmcg_are_ranked_independently(self) -> None:
        durable = {
            f"耐用SPU{index:03d}": {
                "SPU市场全样本销量之和": 2000 - index,
                "SPU市场全样本交易额之和": 2000 - index,
            }
            for index in range(1, 602)
        }
        fmcg = {
            f"快消SPU{index:03d}": {
                "SPU市场第一销量": 10,
                "SPU市场前三销量之和": 10,
                "SPU市场前三交易额之和": 3000 - index,
            }
            for index in range(1, 41)
        }

        result = assign_capacity_tiers_for_durable(
            {**durable, **fmcg},
            durable,
            fmcg,
        )

        self.assertEqual(result["耐用SPU100"]["SPU容量标签"], "高容量SPU")
        self.assertEqual(result["耐用SPU101"]["SPU容量标签"], "中容量SPU")
        self.assertEqual(result["耐用SPU600"]["SPU容量标签"], "中容量SPU")
        self.assertEqual(result["耐用SPU601"]["SPU容量标签"], "低容量SPU")
        self.assertEqual(
            sum(
                result[spu]["SPU容量标签"] == "低容量SPU"
                for spu in fmcg
            ),
            40,
        )

    def test_fmcg_trade_rank_does_not_change_sales_tier(self) -> None:
        metrics = {
            "高交易额低销量": {
                "SPU市场第一销量": 1,
                "SPU市场前三销量之和": 2,
                "SPU市场前三交易额之和": 999999,
            },
            "低交易额高销量": {
                "SPU市场第一销量": 100,
                "SPU市场前三销量之和": 100,
                "SPU市场前三交易额之和": 1,
            },
        }

        result = assign_capacity_tiers_for_fmcg(metrics)

        self.assertEqual(result["高交易额低销量"]["SPU容量标签"], "低容量SPU")
        self.assertEqual(result["低交易额高销量"]["SPU容量标签"], "高容量SPU")


if __name__ == "__main__":
    unittest.main()
