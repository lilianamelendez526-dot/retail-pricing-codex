import unittest

from retail_calc_web.pricing_modes import (
    DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
    fmcg_net_margin_floor_enabled,
    fmcg_net_margin_floor_label,
    normalize_fmcg_net_margin_floor_mode,
)


class PricingModeTests(unittest.TestCase):
    def test_default_is_fmcg_net_margin_floor_enabled(self) -> None:
        self.assertEqual(DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE, "enabled")
        self.assertTrue(fmcg_net_margin_floor_enabled("enabled"))
        self.assertEqual(fmcg_net_margin_floor_label("enabled"), "净利率兜底版")

    def test_disabled_mode_is_supported(self) -> None:
        self.assertEqual(normalize_fmcg_net_margin_floor_mode("不兜底"), "disabled")
        self.assertFalse(fmcg_net_margin_floor_enabled("disabled"))
        self.assertEqual(fmcg_net_margin_floor_label("disabled"), "净利率不兜底版")

    def test_invalid_mode_is_rejected(self) -> None:
        with self.assertRaisesRegex(ValueError, "净利率版本"):
            normalize_fmcg_net_margin_floor_mode("other")


if __name__ == "__main__":
    unittest.main()
