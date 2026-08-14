import tempfile
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from retail_calc_web.activity_upload_template import (
    DEFAULT_UPLOAD_TEMPLATE_PATH,
    DISCOUNT_SHEET_MAX_ROWS,
    EXPLOSIVE_UPLOAD_SHEET_NAMES,
    LEGACY_UPLOAD_SHEET_NAME,
    append_activity_upload_sheet,
    retain_activity_upload_sheets_only,
)

from retail_calc_web.manual_activity_prices import (
    SIMPLIFIED_COLUMNS,
    apply_manual_activity_prices,
    build_simplified_activity_frame,
    build_simplified_activity_workbook,
    classify_activity_price,
    format_numbered_logic,
    validate_simplified_activity_workbook,
)
from retail_calc_web.multi_pricing_pipeline import (
    restore_source_reporting_fields,
    validate_activity_references_in_memory,
)


class ManualActivityPriceTests(unittest.TestCase):
    def test_rule_logic_is_numbered_one_layer_per_line(self) -> None:
        self.assertEqual(
            format_numbered_logic("规则A；规则B\n3、规则C"),
            "1、规则A\n2、规则B\n3、规则C",
        )

    @unittest.skipUnless(
        DEFAULT_UPLOAD_TEMPLATE_PATH.is_file(),
        "requires the private activity-upload workbook template",
    )
    def test_activity_upload_sheet_matches_template_and_store_code(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "活动价结果.xlsx"
            pd.DataFrame({"商品编码": ["占位"]}).to_excel(
                output_path,
                sheet_name="我方商品池",
                index=False,
            )
            frame = pd.DataFrame(
                {
                    "商品编码": ["1001", "1002", "1003", "1004", "1005", "1006"],
                    "我方售价": [10.0] * 6,
                    "最终活动价": [2.99, 2.5, 3.0, 5.0, 1.0, 8.0],
                    "大类": ["快消", "耐用", "快消", "耐用", "快消", "耐用"],
                    "是否本店上线": ["是", "上线", 1, True, "下线", "否"],
                    "门店名称": [
                        "乐心宜超市(咸水沽店)",
                        "乐心宜超市(咸水沽店)",
                        "乐心宜超市(咸水沽店)",
                        "乐心宜超市(咸水沽店)",
                        "乐心宜超市(咸水沽店)",
                        "乐心宜超市(咸水沽店)",
                    ],
                }
            )
            workbook = load_workbook(output_path)
            workbook.create_sheet(LEGACY_UPLOAD_SHEET_NAME)
            workbook.save(output_path)
            workbook.close()

            quality = append_activity_upload_sheet(output_path, frame)

            workbook = load_workbook(output_path, read_only=True, data_only=True)
            template_workbook = load_workbook(
                DEFAULT_UPLOAD_TEMPLATE_PATH,
                read_only=False,
                data_only=False,
            )
            template_sheet = template_workbook[template_workbook.sheetnames[0]]
            expected_headers = [cell.value for cell in template_sheet[1]]
            quick_explosive_sheet = workbook[
                EXPLOSIVE_UPLOAD_SHEET_NAMES["快消"]
            ]
            durable_explosive_sheet = workbook[
                EXPLOSIVE_UPLOAD_SHEET_NAMES["耐用"]
            ]
            quick_discount_sheet = workbook["折扣-快消"]
            durable_discount_sheet = workbook["折扣1-耐用"]
            quick_explosive_headers = [cell.value for cell in quick_explosive_sheet[1]]
            durable_explosive_headers = [cell.value for cell in durable_explosive_sheet[1]]
            quick_discount_headers = [cell.value for cell in quick_discount_sheet[1]]
            durable_discount_headers = [cell.value for cell in durable_discount_sheet[1]]
            quick_explosive_row = [
                quick_explosive_sheet.cell(2, column).value for column in range(1, 16)
            ]
            durable_explosive_row = [
                durable_explosive_sheet.cell(2, column).value for column in range(1, 16)
            ]
            quick_discount_row = [
                quick_discount_sheet.cell(2, column).value for column in range(1, 16)
            ]
            durable_discount_row = [
                durable_discount_sheet.cell(2, column).value for column in range(1, 16)
            ]
            sheet_names = workbook.sheetnames
            all_upload_codes = {
                str(sheet.cell(row_index, 3).value)
                for sheet_name in sheet_names
                if sheet_name != "我方商品池"
                for sheet in [workbook[sheet_name]]
                for row_index in range(2, sheet.max_row + 1)
                if sheet.cell(row_index, 3).value is not None
            }
            workbook.close()
            output_style_workbook = load_workbook(output_path, read_only=False)
            output_explosive_sheet = output_style_workbook[
                EXPLOSIVE_UPLOAD_SHEET_NAMES["快消"]
            ]
            style_mismatches = []
            for column in range(1, 16):
                source_cell = template_sheet.cell(1, column)
                target_cell = output_explosive_sheet.cell(1, column)
                for component in (
                    "font",
                    "fill",
                    "border",
                    "alignment",
                    "number_format",
                    "protection",
                ):
                    source_value = getattr(source_cell, component)
                    target_value = getattr(target_cell, component)
                    matches = (
                        source_value == target_value
                        if component == "number_format"
                        else str(source_value) == str(target_value)
                    )
                    if not matches:
                        style_mismatches.append((column, component))
            output_style_workbook.close()
            template_workbook.close()

        self.assertEqual(quality["状态"], "通过")
        self.assertEqual(quality["商家门店编码"], "068")
        self.assertEqual(quality["上线候选商品数"], 4)
        self.assertEqual(quality["下线排除商品数"], 2)
        self.assertEqual(quality["上传商品数"], 4)
        self.assertEqual(quality["爆品商品数"], 2)
        self.assertEqual(quality["折扣商品数"], 2)
        self.assertEqual(quality["快消上传商品数"], 2)
        self.assertEqual(quality["耐用上传商品数"], 2)
        self.assertEqual(
            quality["分Sheet商品数"],
            {
                "爆品-耐用": 1,
                "折扣1-耐用": 1,
                "爆品-快消": 1,
                "折扣-快消": 1,
            },
        )
        self.assertNotIn(LEGACY_UPLOAD_SHEET_NAME, sheet_names)
        self.assertEqual(
            sheet_names,
            [
                "爆品-耐用",
                "折扣1-耐用",
                "爆品-快消",
                "折扣-快消",
                "我方商品池",
            ],
        )
        self.assertEqual(quick_explosive_headers, expected_headers)
        self.assertEqual(durable_explosive_headers, expected_headers)
        self.assertEqual(quick_discount_headers, expected_headers)
        self.assertEqual(durable_discount_headers, expected_headers)
        self.assertEqual(style_mismatches, [])
        self.assertEqual(quick_explosive_row[2], "1001")
        self.assertEqual(quick_explosive_row[3], "068")
        self.assertEqual(quick_explosive_row[5], 2.99)
        self.assertEqual(quick_explosive_row[7], 1)
        self.assertTrue(
            all(quick_explosive_row[index] is None for index in (0, 1, 4, 6))
        )
        self.assertEqual(durable_explosive_row[2], "1002")
        self.assertEqual(durable_explosive_row[5], 2.5)
        self.assertEqual(quick_discount_row[2], "1003")
        self.assertEqual(quick_discount_row[5], 3)
        self.assertEqual(durable_discount_row[2], "1004")
        self.assertEqual(durable_discount_row[5], 5)
        self.assertNotIn("1005", all_upload_codes)
        self.assertNotIn("1006", all_upload_codes)

    @unittest.skipUnless(
        DEFAULT_UPLOAD_TEMPLATE_PATH.is_file(),
        "requires the private activity-upload workbook template",
    )
    def test_activity_upload_discount_rows_are_split_every_4800_rows(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "活动价结果.xlsx"
            pd.DataFrame({"商品编码": ["占位"]}).to_excel(
                output_path,
                sheet_name="我方商品池",
                index=False,
            )
            row_count = DISCOUNT_SHEET_MAX_ROWS + 1
            frame = pd.DataFrame(
                {
                    "商品编码": [str(100000 + index) for index in range(row_count)],
                    "我方售价": [10.0] * row_count,
                    "最终活动价": [8.0] * row_count,
                    "大类": ["耐用"] * row_count,
                    "是否本店上线": ["是"] * row_count,
                    "门店名称": ["乐心宜超市(咸水沽店)"] * row_count,
                }
            )

            quality = append_activity_upload_sheet(output_path, frame)

            workbook = load_workbook(output_path, read_only=True, data_only=True)
            sheet_names = workbook.sheetnames
            quick_explosive_rows = workbook["爆品-快消"].max_row - 1
            durable_explosive_rows = workbook["爆品-耐用"].max_row - 1
            first_discount_rows = workbook["折扣1-耐用"].max_row - 1
            second_discount_rows = workbook["折扣2-耐用"].max_row - 1
            first_code = workbook["折扣1-耐用"].cell(2, 3).value
            last_code = workbook["折扣2-耐用"].cell(2, 3).value
            workbook.close()

        self.assertEqual(quality["状态"], "通过")
        self.assertEqual(quality["折扣Sheet数"], 2)
        self.assertEqual(
            sheet_names,
            [
                "爆品-耐用",
                "折扣1-耐用",
                "折扣2-耐用",
                "爆品-快消",
                "我方商品池",
            ],
        )
        self.assertEqual(quick_explosive_rows, 0)
        self.assertEqual(durable_explosive_rows, 0)
        self.assertEqual(first_discount_rows, DISCOUNT_SHEET_MAX_ROWS)
        self.assertEqual(second_discount_rows, 1)
        self.assertEqual(first_code, "100000")
        self.assertEqual(last_code, str(100000 + DISCOUNT_SHEET_MAX_ROWS))

    @unittest.skipUnless(
        DEFAULT_UPLOAD_TEMPLATE_PATH.is_file(),
        "requires the private activity-upload workbook template",
    )
    def test_durable_upload_version_retains_only_durable_upload_sheets(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "耐用上传版.xlsx"
            with pd.ExcelWriter(output_path) as writer:
                pd.DataFrame({"商品编码": ["占位"]}).to_excel(
                    writer,
                    sheet_name="我方商品池",
                    index=False,
                )
                pd.DataFrame({"指标": [1]}).to_excel(
                    writer,
                    sheet_name="分析结果",
                    index=False,
                )
            frame = pd.DataFrame(
                {
                    "商品编码": ["1001", "1002", "2001", "2002", "3001"],
                    "我方售价": [10.0] * 5,
                    "最终活动价": [2.9, 8.0, 2.9, 8.0, 1.0],
                    "大类": ["耐用", "耐用", "快消", "快消", "耐用"],
                    "是否本店上线": ["是", "是", "是", "是", "下线"],
                    "门店名称": ["乐心宜超市(咸水沽店)"] * 5,
                }
            )

            quality = append_activity_upload_sheet(
                output_path,
                frame,
                big_categories=("耐用",),
            )
            retained = retain_activity_upload_sheets_only(
                output_path,
                big_categories=("耐用",),
            )

            workbook = load_workbook(output_path, read_only=True, data_only=True)
            sheet_names = workbook.sheetnames
            durable_codes = {
                str(sheet.cell(row_index, 3).value)
                for sheet in workbook.worksheets
                for row_index in range(2, sheet.max_row + 1)
                if sheet.cell(row_index, 3).value is not None
            }
            workbook.close()

        self.assertEqual(quality["状态"], "通过")
        self.assertEqual(quality["耐用上传商品数"], 2)
        self.assertEqual(quality["快消上传商品数"], 0)
        self.assertEqual(retained, ["爆品-耐用", "折扣1-耐用"])
        self.assertEqual(sheet_names, ["爆品-耐用", "折扣1-耐用"])
        self.assertEqual(durable_codes, {"1001", "1002"})

    def test_activity_price_types_cover_operational_boundaries(self) -> None:
        self.assertEqual(classify_activity_price(-0.01, 10), "异常")
        self.assertEqual(classify_activity_price(0, 10), "爆品")
        self.assertEqual(classify_activity_price(2.99, 10), "爆品")
        self.assertEqual(classify_activity_price(3, 10), "折扣")
        self.assertEqual(classify_activity_price(9.99, 10), "折扣")
        self.assertEqual(classify_activity_price(10, 10), "原价")
        self.assertEqual(classify_activity_price(10.01, 10), "异常")

    def test_manual_price_overrides_only_nonblank_rows(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            manual_path = Path(temp_dir) / "手动活动价.xlsx"
            pd.DataFrame(
                {
                    "我方商品编码": ["1001", "1002", "9999"],
                    "手动活动价": [1.99, None, 0.01],
                }
            ).to_excel(manual_path, index=False)
            source = pd.DataFrame(
                {
                    "商品编码": ["1001", "1002"],
                    "我方售价": [10.0, 20.0],
                    "系统活动价": [8.0, 20.0],
                    "spuid": ["2001", "2002"],
                    "小仓海博id": ["3001", "3002"],
                    "商品名称": ["商品一", "商品二"],
                    "参考竞对SKU": ["COMP-1", ""],
                    "活动价测算详细逻辑": ["系统定价规则说明一", "系统定价规则说明二"],
                }
            )

            result, summary = apply_manual_activity_prices(source, manual_path)

            self.assertEqual(result["最终活动价"].tolist(), [1.99, 20.0])
            self.assertEqual(result["最终活动价来源"].tolist(), ["手动版", "系统版"])
            self.assertEqual(result["手动活动价类型"].tolist(), ["爆品", ""])
            self.assertEqual(result["系统活动价活动类型"].tolist(), ["折扣", "原价"])
            self.assertEqual(result["活动价计算竞对编码"].tolist(), ["COMP-1", ""])
            self.assertIn("系统定价规则说明一", result.loc[0, "活动价计算完整说明"])
            self.assertIn("最终活动价来源=手动版", result.loc[0, "活动价计算完整说明"])
            self.assertEqual(summary["手动活动价输入商品数"], 2)
            self.assertEqual(summary["手动活动价命中商品数"], 1)
            self.assertEqual(summary["手动活动价未命中商品编码"], ["9999"])

    def test_simplified_workbook_has_attachment_fields_and_own_rows_only(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            frame = pd.DataFrame(
                {
                    "商品编码": ["1001", "9001"],
                    "UPC": ["6900000000001", "6900000000002"],
                    "spuid": ["2001", "9002"],
                    "小仓海博id": ["3001", "9003"],
                    "商品名称": ["商品一", "竞对商品"],
                    "我方售价": [10.0, 10.0],
                    "我方进价": [5.0, 5.0],
                    "我方活动价": [8.5, 8.5],
                    "我方销量": [12, 2],
                    "补贴率": [0.15, 0.15],
                    "竞对商品名称": ["参考商品", ""],
                    "参考竞对SKU": ["COMP-1", ""],
                    "活动价测算详细逻辑": ["完整系统计算链路", ""],
                    "系统活动价": [8.0, 8.0],
                    "我方新补贴率": [0.2, 0.2],
                    "门店一级标签": ["门店引流", "门店长尾"],
                    "门店二级标签": ["竞对强领先", "我方独有长尾"],
                    "是否净利率兜底": ["是", "否"],
                    "是否补贴率兜底": ["否", "是"],
                    "系统活动价活动类型": ["折扣", "折扣"],
                    "手动活动价": [7.0, 7.0],
                    "手动活动价类型": ["折扣", "折扣"],
                    "最终活动价": [7.0, 7.0],
                    "最终活动价来源": ["手动版", "手动版"],
                    "是否目标品牌商品": ["是", "否"],
                }
            )
            output_path = Path(temp_dir) / "简化版.xlsx"

            build_simplified_activity_workbook(frame, output_path, "小仓生活")

            workbook = load_workbook(output_path, read_only=True, data_only=True)
            self.assertEqual(workbook.sheetnames, ["我方商品池"])
            sheet = workbook["我方商品池"]
            headers = [cell.value for cell in sheet[1]]
            values = [cell.value for cell in sheet[2]]
            max_row = sheet.max_row
            workbook.close()
            self.assertEqual(headers, list(SIMPLIFIED_COLUMNS))
            self.assertEqual(max_row, 2)
            self.assertEqual(values[headers.index("商品编码")], "1001")
            self.assertEqual(values[headers.index("我方商品编码")], "1001")
            self.assertEqual(values[headers.index("海博id")], "3001")
            self.assertEqual(values[headers.index("竞对商品名称")], "参考商品")
            self.assertEqual(values[headers.index("活动价计算竞对编码")], "COMP-1")
            explanation = values[headers.index("活动价计算完整说明")]
            self.assertEqual(explanation, "1、完整系统计算链路")
            self.assertEqual(values[headers.index("最终活动价")], 7)
            self.assertEqual(values[headers.index("最终活动价来源")], "手动版")
            self.assertEqual(values[headers.index("门店一级标签")], "门店引流")
            self.assertEqual(values[headers.index("门店二级标签")], "竞对强领先")
            self.assertEqual(values[headers.index("是否净利率兜底")], "是")
            self.assertEqual(values[headers.index("是否补贴率兜底")], "否")
            self.assertEqual(len(headers), 47)
            self.assertEqual(
                headers.index("门店一级标签"),
                headers.index("最终商品组角色") + 1,
            )
            self.assertEqual(
                headers.index("门店二级标签"),
                headers.index("门店一级标签") + 1,
            )
            self.assertEqual(
                headers.index("是否净利率兜底"),
                headers.index("我方新补贴率") + 1,
            )
            self.assertEqual(
                headers.index("是否补贴率兜底"),
                headers.index("是否净利率兜底") + 1,
            )

    @unittest.skipUnless(
        DEFAULT_UPLOAD_TEMPLATE_PATH.is_file(),
        "requires the private activity-upload workbook template",
    )
    def test_simplified_workbook_also_contains_category_upload_sheets(self) -> None:
        frame = pd.DataFrame(
            {
                "商品编码": ["1001", "1002", "1003", "1004"],
                "商品名称": ["快消爆品", "耐用爆品", "快消折扣", "耐用折扣"],
                "我方售价": [10.0, 10.0, 10.0, 10.0],
                "系统活动价": [2.0, 2.5, 8.0, 7.0],
                "最终活动价": [2.0, 2.5, 8.0, 7.0],
                "大类": ["快消", "耐用", "快消", "耐用"],
                "是否上线": ["是"] * 4,
                "门店名称": ["乐心宜超市(咸水沽店)"] * 4,
                "是否目标品牌商品": ["是"] * 4,
            }
        )

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "简化版.xlsx"
            simplified = build_simplified_activity_frame(frame, "乐心宜")
            build_simplified_activity_workbook(
                frame,
                output_path,
                "乐心宜",
                simplified=simplified,
            )
            quality = append_activity_upload_sheet(output_path, simplified)

            workbook = load_workbook(output_path, read_only=True, data_only=True)
            sheet_names = workbook.sheetnames
            row_counts = {
                name: workbook[name].max_row - 1
                for name in sheet_names
                if name != "我方商品池"
            }
            workbook.close()

        self.assertEqual(quality["状态"], "通过")
        self.assertEqual(
            sheet_names,
            [
                "爆品-耐用",
                "折扣1-耐用",
                "爆品-快消",
                "折扣-快消",
                "我方商品池",
            ],
        )
        self.assertEqual(
            row_counts,
            {
                "爆品-快消": 1,
                "爆品-耐用": 1,
                "折扣-快消": 1,
                "折扣1-耐用": 1,
            },
        )

    def test_simplified_workbook_restores_source_metadata_and_activity_type(self) -> None:
        result = pd.DataFrame(
            {
                "原表行号": [2],
                "商品编码": ["1001"],
                "是否目标品牌商品": ["是"],
                "是否上线": ["是"],
                "我方售价": [10.0],
                "系统活动价": [8.0],
                "最终活动价": [8.0],
            }
        )
        source = pd.DataFrame(
            {
                "_row": [2],
                "UPC": ["6900000000001"],
                "spuid": ["2001"],
                "多规格商品类型": ["同售价多规格"],
                "是否多规格锚定品": ["是"],
                "补贴率": [0.15],
                "所属商品组角色": ["SPU引流商品组"],
                "小仓海博id": ["3001"],
                "乐心宜海博id": ["8001"],
                "门店名称": ["百子湾"],
                "最终商品组角色": ["SPU引流商品组"],
            }
        )
        restored = restore_source_reporting_fields(result, source)

        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "简化版字段复核.xlsx"
            build_simplified_activity_workbook(restored, output_path, "小仓生活")
            workbook = load_workbook(output_path, read_only=True, data_only=True)
            sheet = workbook["我方商品池"]
            headers = [cell.value for cell in sheet[1]]
            values = [cell.value for cell in sheet[2]]
            workbook.close()

        expected = {
            "UPC": "6900000000001",
            "多规格商品类型": "同售价多规格",
            "是否多规格锚定品": "是",
            "补贴率": 0.15,
            "所属商品组角色": "SPU引流商品组",
            "小仓海博id": "3001",
            "乐心宜海博id": "8001",
            "门店名称": "百子湾",
            "最终商品组角色": "SPU引流商品组",
            "新增-活动类型": "折扣",
        }
        for field, expected_value in expected.items():
            self.assertEqual(values[headers.index(field)], expected_value)

    def test_simplified_workbook_round_trip_validation_checks_every_field(self) -> None:
        frame = pd.DataFrame(
            {
                "商品编码": ["1001"],
                "UPC": ["6900000000001"],
                "spuid": ["2001"],
                "商品名称": ["商品一"],
                "我方售价": [10.0],
                "系统活动价": [8.0],
                "最终活动价": [8.0],
                "我方新补贴率": [0.2],
                "门店一级标签": ["门店常规"],
                "门店二级标签": ["我方独有高价低销"],
                "是否净利率兜底": ["否"],
                "是否补贴率兜底": ["是"],
                "是否目标品牌商品": ["是"],
            }
        )
        expected = build_simplified_activity_frame(frame, "小仓生活")
        with tempfile.TemporaryDirectory() as temp_dir:
            output_path = Path(temp_dir) / "简化版回读校验.xlsx"
            build_simplified_activity_workbook(
                frame,
                output_path,
                "小仓生活",
                simplified=expected,
            )
            quality = validate_simplified_activity_workbook(output_path, expected)

        self.assertEqual(quality["状态"], "通过")
        self.assertEqual(quality["核对行数"], 1)
        self.assertEqual(quality["字段不一致数"], 0)

    def test_in_memory_reference_gate_keeps_detailed_delivery_spu_scope(self) -> None:
        result = pd.DataFrame(
            {
                "原表行号": [2],
                "正式SPU": ["测试SPU"],
                "所属商品组编码": ["G1"],
                "七类型编号": [2],
                "七类型名称": ["无竞对"],
                "参考类型": ["未匹配竞对"],
                "参考商品组编码": [""],
                "目标补贴率": [0.1],
            }
        )
        roles = pd.DataFrame(
            {
                "商品组编码": ["C1"],
                "引流最终采纳我方商品组编码": ["G1"],
                "引流匹配方式": ["商品组Prompt匹配"],
            }
        )
        own_pool = pd.DataFrame({"_row": [2]})

        quality = validate_activity_references_in_memory(
            result,
            roles,
            own_pool,
        )

        self.assertEqual(quality["状态"], "通过")
        self.assertEqual(quality["商品组已匹配但活动价未承接行数"], 0)
        self.assertIn("不适用", quality["商品组承接检查口径"])


if __name__ == "__main__":
    unittest.main()
