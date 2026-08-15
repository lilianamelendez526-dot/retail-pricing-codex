from pathlib import Path
import tempfile
import unittest

import pandas as pd

from retail_calc_web.app import (
    builtin_baseline_pools,
    classify_batch_upload_paths,
    delivery_output_name,
    html_page,
    infer_city_from_result_workbook,
)
from retail_calc_web.multi_competitor_pipeline import (
    baseline_sources,
    infer_city_from_orders,
    infer_own_brand_from_orders,
    infer_store_name_from_orders,
)


def test_multi_base_page_reuses_retained_uploads(tmp_path: Path) -> None:
    own_base = tmp_path / "我方商品基准值.xlsx"
    orders = tmp_path / "品类订单.xlsx"
    business = tmp_path / "乐购达商圈池.xlsx"
    for path in (own_base, orders, business):
        path.write_bytes(b"test")

    page = html_page(
        tool="multi",
        multi_stage="base",
        resume_job_id="a" * 32,
        resume_config={
            "own_brand": "乐心宜",
            "city": "天津",
            "store_name": "乐心宜（咸水沽店）",
            "own_base": str(own_base),
            "orders": str(orders),
            "business_pools": {
                "乐购达": {
                    "path": str(business),
                    "store_name": "乐购达（咸水沽店）",
                }
            },
        },
    ).decode("utf-8")

    assert 'name="resume_job" type="hidden" value="aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa"' in page
    assert "当前正在沿用上一轮已保留附件" in page
    assert "我方商品基准值.xlsx" in page
    assert "乐购达商圈池.xlsx" in page
    assert "已从订单表D列读取：乐心宜" in page
    assert "订单表C列读取：乐心宜" not in page
    assert 'name="own_brand"' not in page
    assert 'name="city"' not in page
    assert "已从订单表读取：天津" in page
    assert 'name="store_name"' not in page
    assert 'id="ownBase" class="requiredMultiInput" name="own_base" type="file" accept=".xlsx" data-retained="true"' in page
    assert 'id="legoudaBusiness" class="businessPoolInput" name="legouda_business" type="file" accept=".xlsx" data-retained="true"' in page
    assert 'data-clear-name="clear_own_base"' in page
    assert 'name="manual_activity_prices"' in page
    assert 'name="output_format"' in page
    assert 'name="output_format" type="radio" value="durable_upload" checked' in page
    assert 'name="output_format" type="radio" value="detailed"' in page
    assert 'name="output_format" type="radio" value="simplified"' in page
    assert 'name="output_format" type="radio" value="simplified" checked' not in page
    assert 'name="fmcg_net_margin_floor_mode" type="radio" value="enabled" checked' in page
    assert 'name="fmcg_net_margin_floor_mode" type="radio" value="disabled"' in page
    assert "快消、耐用分别按对应净利率矩阵终审" in page
    assert 'data-clear-name="clear_legouda_business"' in page
    assert 'class="removeFileButton removeRetainedFile"' in page
    assert 'list.className = "selectedFileList"' in page
    assert "input.dispatchEvent(new Event(\"change\"" in page
    assert 'name="batch_folder_files"' in page
    assert "webkitdirectory" in page
    assert 'id="batchMatchPanel"' in page
    assert "文件夹匹配成功，已自动填充到下方入口" in page
    assert "assignBatchFile" in page


def test_batch_folder_classifies_own_and_competitor_files(tmp_path: Path) -> None:
    paths = [
        tmp_path / "我方商品基准值0805.xlsx",
        tmp_path / "品类商品关联订单分析.xlsx",
        tmp_path / "活动商品列表批量导出.xlsx",
        tmp_path / "台东上下架.xlsx",
        tmp_path / "2026数据导出-乐购达观象山.xlsx",
        tmp_path / "2026数据导出-犀牛百货万达.xlsx",
        tmp_path / "竞对商品匹配-松鼠便利-基准.xlsx",
        tmp_path / "说明.xlsx",
    ]

    result = classify_batch_upload_paths(paths)

    assert set(result["single"]) == {"own_base", "orders", "activities", "statuses"}
    assert set(result["business"]) == {"乐购达", "犀牛"}
    assert {path.name for path in result["ignored"]} == {
        "竞对商品匹配-松鼠便利-基准.xlsx",
        "说明.xlsx",
    }


def test_batch_folder_rejects_duplicate_input_type(tmp_path: Path) -> None:
    paths = [
        tmp_path / "活动商品列表_第一份.xlsx",
        tmp_path / "活动商品列表_第二份.xlsx",
    ]

    with unittest.TestCase().assertRaisesRegex(ValueError, "同一输入类型存在多份文件"):
        classify_batch_upload_paths(paths)


def test_delivery_output_name_uses_store_version_and_minute_stamp() -> None:
    assert delivery_output_name("小仓生活（市北店）", "durable_upload", "0805_1117") == (
        "小仓生活（市北店）_耐用上传版_0805_1117.xlsx"
    )
    assert delivery_output_name("小仓生活（市北店）", "simplified", "0805_1117") == (
        "小仓生活（市北店）_简化版_0805_1117.xlsx"
    )
    assert delivery_output_name("百子湾", "detailed", "0805_1117") == (
        "百子湾_详细版_0805_1117.xlsx"
    )


def test_multi_pricing_page_inherits_city_and_defaults_to_durable_upload() -> None:
    page = html_page(tool="multi", multi_stage="pricing").decode("utf-8")

    assert 'name="city"' not in page
    assert "从完整商品组角色 Excel 自动继承" in page
    assert 'id="pricingCity"' not in page
    assert 'name="output_format" type="radio" value="durable_upload" checked' in page
    assert 'name="output_format" type="radio" value="detailed"' in page
    assert 'name="output_format" type="radio" value="simplified"' in page
    assert 'name="output_format" type="radio" value="simplified" checked' not in page
    assert 'name="fmcg_net_margin_floor_mode" type="radio" value="enabled" checked' in page
    assert 'name="fmcg_net_margin_floor_mode" type="radio" value="disabled"' in page
    assert "快消、耐用分别执行对应净利率矩阵" in page
    assert 'id="pricingOutputFormat"' not in page


def test_store_name_is_read_from_order_column_c() -> None:
    orders = pd.DataFrame(
        {
            "仓店商品编码": ["1001", "1002"],
            "商品数量": [1, 2],
            "订单门店": ["小仓生活（百子湾店）", "小仓生活（百子湾店）"],
            "品牌名称": ["小仓生活", "小仓生活"],
        }
    )
    assert infer_store_name_from_orders(orders) == "小仓生活（百子湾店）"
    assert infer_own_brand_from_orders(orders) == "小仓生活"

    orders.loc[1, "订单门店"] = "小仓生活（李村店）"
    with unittest.TestCase().assertRaisesRegex(ValueError, "多个门店名称"):
        infer_store_name_from_orders(orders)


def test_own_brand_is_mapped_from_order_column_d() -> None:
    orders = pd.DataFrame(
        {
            "订单城市": ["青岛市"],
            "商品数量": [1],
            "订单门店": ["台东"],
            "品牌名称": ["小仓生活乐心宜"],
            "仓店商品编码": ["1001"],
        }
    )
    assert infer_own_brand_from_orders(orders) == "乐心宜"

    orders["品牌名称"] = "小仓生活"
    assert infer_own_brand_from_orders(orders) == "小仓生活"

    orders["品牌名称"] = "乐心宜"
    with unittest.TestCase().assertRaisesRegex(ValueError, "物理D列品牌名称仅支持"):
        infer_own_brand_from_orders(orders)


def test_own_brand_does_not_fall_back_to_store_name() -> None:
    orders = pd.DataFrame(
        {
            "订单城市": ["天津市"],
            "商品数量": [1],
            "订单门店": ["乐心宜超市(咸水沽店)"],
            "渠道名称": ["美团外卖"],
            "仓店商品编码": ["1001"],
        }
    )

    with unittest.TestCase().assertRaisesRegex(ValueError, "物理D列品牌名称仅支持"):
        infer_own_brand_from_orders(orders)


def test_city_is_read_from_order_column_a() -> None:
    orders = pd.DataFrame(
        {
            "订单城市": ["青岛市", "青岛市"],
            "商品数量": [1, 2],
            "订单门店": ["台东", "台东"],
            "仓店商品编码": ["1001", "1002"],
        }
    )
    assert infer_city_from_orders(orders) == "青岛"

    orders.loc[1, "订单城市"] = "北京"
    with unittest.TestCase().assertRaisesRegex(ValueError, "多个城市"):
        infer_city_from_orders(orders)


def test_order_identity_prefers_named_columns_for_daily_detail_export() -> None:
    orders = pd.DataFrame(
        {
            "日期": ["2026-07-08", "2026-07-09"],
            "城市": ["盐城市", "盐城市"],
            "门店名称": ["小仓生活（盐城店）", "小仓生活（盐城店）"],
            "品牌名称": ["小仓生活", "小仓生活"],
            "仓店商品编码": ["1001", "1002"],
            "商品数量": [1, 2],
        }
    )

    assert infer_city_from_orders(orders) == "盐城"
    assert infer_store_name_from_orders(orders) == "小仓生活（盐城店）"
    assert infer_own_brand_from_orders(orders) == "小仓生活"


def test_city_is_inherited_from_result_workbook(tmp_path: Path) -> None:
    workbook = tmp_path / "商品组角色.xlsx"
    pd.DataFrame(
        {
            "商品编码": ["1001", "1002"],
            "城市": ["北京市", "北京市"],
        }
    ).to_excel(workbook, sheet_name="我方商品池", index=False)

    assert infer_city_from_result_workbook(workbook) == "北京"


def test_multi_base_page_uses_fixed_competitor_baselines(tmp_path: Path) -> None:
    baseline_one = tmp_path / "基准池一.xlsx"
    baseline_two = tmp_path / "基准池二.xlsx"
    for path in (baseline_one, baseline_two):
        path.write_bytes(b"test")

    page = html_page(
        tool="multi",
        multi_stage="base",
        resume_job_id="b" * 32,
        resume_config={
            "baseline_pools": {
                "乐购达": [str(baseline_one), str(baseline_two)],
            },
        },
    ).decode("utf-8")

    assert 'name="legouda_baseline"' not in page
    assert 'name="xiniu_baseline"' not in page
    assert 'name="songshu_baseline"' not in page
    assert 'name="manjiaxi_baseline"' not in page
    assert "竞对商品匹配-乐购达-北京百子湾马家堡天津红旗南路青岛观象山-去重版.xlsx" in page
    assert "竞对商品匹配-松鼠便利-济南奥体中路.xlsx" in page
    assert "竞对商品匹配-犀牛-青岛万达.xlsx" in page
    assert "竞对商品匹配-满佳喜-天津津南中心.xlsx" in page
    assert page.count("系统固定 UPC 唯一匹配策略") == 1
    assert "基准策略由运行数据包提供，只上传本次商圈池" in page
    assert "基准池一.xlsx" not in page
    assert "基准池二.xlsx" not in page


def test_builtin_competitor_baselines_have_expected_columns() -> None:
    try:
        pools = builtin_baseline_pools()
    except ValueError as exc:
        raise unittest.SkipTest("requires private competitor baseline workbooks") from exc

    assert set(pools) == {"乐购达", "松鼠", "犀牛", "满佳喜"}
    sources = baseline_sources({"baseline_pools": pools, "city": "青岛"})
    assert [(item["brand"], item["own_col"]) for item in sources] == [
        ("乐购达", "AF"),
        ("松鼠", "AC"),
        ("满佳喜", "AC"),
        ("犀牛", "AC"),
    ]


class BatchUploadRegressionTests(unittest.TestCase):
    def test_builtin_manjiaxi_baseline_includes_0811_unique_code_updates(
        self,
    ) -> None:
        try:
            baseline_path = Path(builtin_baseline_pools()["满佳喜"][0])
        except ValueError as exc:
            self.skipTest("requires private competitor baseline workbooks")
        frame = pd.read_excel(baseline_path, sheet_name="匹配表", dtype=object)

        self.assertIn("商品编码统一", str(frame.columns[28]).replace("\n", ""))

        def normalized_code(value: object) -> str:
            text = str(value).strip()
            return text[:-2] if text.endswith(".0") else text

        mappings = {
            normalized_code(sku_id): normalized_code(own_code)
            for sku_id, own_code in frame[["sku_id", frame.columns[28]]].itertuples(
                index=False
            )
            if pd.notna(sku_id) and pd.notna(own_code)
        }
        self.assertEqual(mappings["44621053738"], "4765009")
        self.assertEqual(mappings["44620499934"], "1361353")

    def test_page_contains_folder_picker_without_native_required_block(self) -> None:
        page = html_page(tool="multi", multi_stage="base").decode("utf-8")

        self.assertIn('name="batch_folder_files"', page)
        self.assertIn("webkitdirectory", page)
        self.assertNotIn(
            'name="own_base" type="file" accept=".xlsx" data-retained="false" required',
            page,
        )
        self.assertIn('id="batchMatchPanel"', page)
        self.assertIn("batchFolderInput.addEventListener(\"change\", classifyBatchFolder)", page)
        self.assertIn('value="durable_upload" checked', page)
        self.assertNotIn('name="city"', page)

    def test_folder_classifier_recognizes_inputs_and_ignores_baseline(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            result = classify_batch_upload_paths(
                [
                    root / "我方商品基准值0805.xlsx",
                    root / "品类商品关联订单分析.xlsx",
                    root / "活动商品列表批量导出.xlsx",
                    root / "台东上下架.xlsx",
                    root / "2026数据导出-乐购达观象山.xlsx",
                    root / "2026数据导出-犀牛百货万达.xlsx",
                    root / "竞对商品匹配-松鼠便利-基准.xlsx",
                ]
            )

        self.assertEqual(
            set(result["single"]),
            {"own_base", "orders", "activities", "statuses"},
        )
        self.assertEqual(set(result["business"]), {"乐购达", "犀牛"})
        self.assertEqual(
            [path.name for path in result["ignored"]],
            ["竞对商品匹配-松鼠便利-基准.xlsx"],
        )

    def test_folder_classifier_rejects_duplicate_type(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            with self.assertRaisesRegex(ValueError, "同一输入类型存在多份文件"):
                classify_batch_upload_paths(
                    [
                        root / "活动商品列表_第一份.xlsx",
                        root / "活动商品列表_第二份.xlsx",
                    ]
                )

    def test_delivery_filename_contract(self) -> None:
        self.assertEqual(
            delivery_output_name("小仓生活（市北店）", "simplified", "0805_1117"),
            "小仓生活（市北店）_简化版_0805_1117.xlsx",
        )
        self.assertEqual(
            delivery_output_name("百子湾", "detailed", "0805_1117"),
            "百子湾_详细版_0805_1117.xlsx",
        )
