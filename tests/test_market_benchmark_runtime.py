from __future__ import annotations

import unittest

from retail_calc_web.market_benchmark_runtime import (
    MarketBenchmarkContext,
    MarketGroup,
    evaluate_layer,
)


def group(
    group_id: str,
    *,
    spu: str = "测试SPU",
    level3: str = "测试三级",
    role: str = "SPU引流商品组",
    total_sales: float = 10.0,
    sale: float = 10.0,
    activity: float = 8.0,
    is_multi: bool = False,
    sku_role: str = "单规格",
    market: str = "当前商圈",
) -> MarketGroup:
    return MarketGroup(
        source="测试",
        market=market,
        brand=f"品牌{group_id}",
        group_id=group_id,
        spu=spu,
        level3=level3,
        role=role,
        is_multi=is_multi,
        total_sales=total_sales,
        name_key=group_id,
        upc_set=(group_id,),
        sku_set=(group_id,),
        sku_rows=(
            {
                "sku_id": group_id,
                "upc": group_id,
                "sale": sale,
                "activity": activity,
                "allocated_sales": total_sales,
                "sku_role": sku_role,
            },
        ),
    )


class MarketBenchmarkRuntimeTests(unittest.TestCase):
    def test_group_weight_cap_prevents_one_group_from_dominating(self) -> None:
        result = evaluate_layer(
            [
                group("g1", total_sales=1000),
                group("g2", total_sales=10),
                group("g3", total_sales=10),
                group("g4", total_sales=10),
            ],
            own_price=10.0,
            identity="单规格",
        )
        self.assertEqual(result["count"], 4)
        self.assertGreaterEqual(result["n_eff"], 3.0)
        self.assertLessEqual(result["max_share"], 0.4)
        self.assertTrue(result["eligible"])

    def test_zero_sales_is_excluded_but_point_zero_one_activity_is_valid(self) -> None:
        result = evaluate_layer(
            [
                group("g1", activity=0.01),
                group("g2", activity=0.01),
                group("g3", activity=0.01),
                group("g4", activity=0.01),
                group("zero", total_sales=0, activity=0.01),
            ],
            own_price=10.0,
            identity="单规格",
        )
        self.assertEqual(result["count"], 4)
        self.assertTrue(result["eligible"])
        self.assertAlmostEqual(result["rate"], 0.999)

    def test_lookup_expands_only_to_same_level3_and_role(self) -> None:
        local = [
            group("spu1"),
            group("spu2"),
            group("l3-1", spu="其他SPU"),
            group("l3-2", spu="其他SPU"),
            group("wrong-role", role="SPU常规商品组"),
        ]
        context = MarketBenchmarkContext(local, [])
        result = context.lookup(
            {
                "_sale": 10.0,
                "_role": "SPU引流商品组",
                "_spu": "测试SPU",
                "_source": {"三级分类": "测试三级"},
                "_sku_role": "单规格",
            },
            2,
        )
        self.assertIsNotNone(result)
        self.assertTrue(result["eligible"])
        self.assertEqual(result["scope"], "当前商圈同三级类目同角色")
        self.assertEqual(result["count"], 4)

    def test_type6_anchor_and_non_anchor_samples_are_isolated(self) -> None:
        groups = [
            group(
                f"g{index}",
                is_multi=True,
                sku_role="锚定品",
            )
            for index in range(4)
        ]
        context = MarketBenchmarkContext(groups, [])
        result = context.lookup(
            {
                "_sale": 10.0,
                "_role": "SPU引流商品组",
                "_spu": "测试SPU",
                "_source": {"三级分类": "测试三级"},
                "_sku_role": "非锚定品",
            },
            6,
        )
        self.assertIsNotNone(result)
        self.assertFalse(result["eligible"])
        self.assertEqual(result["count"], 0)


if __name__ == "__main__":
    unittest.main()
