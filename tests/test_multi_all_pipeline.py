import json
import unittest

from retail_calc_web.multi_all_pipeline import (
    parse_json_output,
    pricing_gate_failure_detail,
)
from retail_calc_web.multi_roles_pipeline import CAPACITY_POOL_UNIT_CHECK_KEY


class ParseJsonOutputTests(unittest.TestCase):
    def test_capacity_pool_check_uses_one_shared_key(self) -> None:
        self.assertEqual(CAPACITY_POOL_UNIT_CHECK_KEY, "耐用快消容量池独立")

    def test_parses_pretty_printed_stage_result(self) -> None:
        payload = {
            "gate_passed": True,
            "failed_rule_count": 0,
            "formula_error_count": 0,
        }

        self.assertEqual(parse_json_output(json.dumps(payload, indent=2)), payload)

    def test_parses_pretty_json_after_diagnostic_output(self) -> None:
        payload = {"gate_passed": True, "competitors": ["乐购达", "松鼠"]}
        stdout = "阶段执行完成\n" + json.dumps(payload, ensure_ascii=False, indent=2)

        self.assertEqual(parse_json_output(stdout), payload)

    def test_keeps_legacy_single_line_fallback(self) -> None:
        payload = {"gate_passed": True}
        stdout = "普通日志\n" + json.dumps(payload) + "\n"

        self.assertEqual(parse_json_output(stdout), payload)


class PricingGateFailureDetailTests(unittest.TestCase):
    def test_reports_reference_and_reporting_failures(self) -> None:
        summary = {
            "all_applicable_rules_passed": True,
            "rule_failed_sku": 0,
            "activity_reference_write_quality": {
                "状态": "失败",
                "商品组已匹配但活动价未承接行数": 2977,
            },
            "reporting_write_quality": {
                "状态": "失败",
                "各层汇总": {
                    "一级类目": {"状态": "通过"},
                    "spu对比": {"状态": "失败"},
                },
            },
        }

        detail = pricing_gate_failure_detail(summary)

        self.assertIn("商品组已匹配但活动价未承接行数=2977", detail)
        self.assertIn("报表汇总核验失败（spu对比）", detail)

    def test_reports_rule_and_formula_failures(self) -> None:
        summary = {
            "all_applicable_rules_passed": False,
            "rule_failed_sku": 3,
            "formula_error_count": 1,
            "audit_formula_error_count": 2,
        }

        detail = pricing_gate_failure_detail(summary)

        self.assertIn("活动价规则校验失败SKU=3", detail)
        self.assertIn("Excel公式错误=3", detail)

    def test_reports_real_failed_rule_details(self) -> None:
        summary = {
            "all_applicable_rules_passed": False,
            "rule_failed_sku": 0,
            "rule_failed_check_sku": 1,
            "rule_failed_check_details": [
                {
                    "规则编号": "R13",
                    "规则名称": "引流商品组竞对补贴率保护",
                    "失败SKU数": 1,
                }
            ],
        }

        detail = pricing_gate_failure_detail(summary)

        self.assertIn("R13引流商品组竞对补贴率保护=1个SKU", detail)
        self.assertNotIn("SKU=0", detail)

if __name__ == "__main__":
    unittest.main()
