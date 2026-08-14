from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from retail_calc_web import app


class BatchQueueTests(unittest.TestCase):
    def test_folder_classifier_recognizes_product_online_status_name(self) -> None:
        paths = [
            Path("1-我方商品基准值.xlsx"),
            Path("2-品类商品关联订单.xlsx"),
            Path("3-活动商品列表.xlsx"),
            Path("4-某门店商品上线状态表.xlsx"),
            Path("数据导出-乐购达超市.xlsx"),
        ]
        result = app.classify_batch_upload_paths(paths)
        self.assertEqual(result["single"]["statuses"].name, paths[3].name)
        self.assertEqual(result["business"]["乐购达"].name, paths[4].name)

    def test_copy_outputs_keeps_all_results_in_one_folder_and_avoids_overwrite(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "source.xlsx"
            source.write_bytes(b"xlsx-result")
            output = root / "results"
            output.mkdir()
            result = {"output_format": "simplified", "simplified_output": str(source)}

            first = app.copy_batch_queue_outputs(result, output)
            second = app.copy_batch_queue_outputs(result, output)

            self.assertEqual(Path(first[0]).parent, output)
            self.assertEqual(Path(second[0]).parent, output)
            self.assertNotEqual(first[0], second[0])
            self.assertEqual(Path(first[0]).read_bytes(), b"xlsx-result")

    def test_copy_outputs_supports_durable_upload_version(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "耐用上传版.xlsx"
            source.write_bytes(b"durable-upload")
            output = root / "results"
            output.mkdir()

            copied = app.copy_batch_queue_outputs(
                {
                    "output_format": "durable_upload",
                    "durable_upload_output": str(source),
                },
                output,
            )

            self.assertEqual(len(copied), 1)
            self.assertEqual(Path(copied[0]).read_bytes(), b"durable-upload")

    def test_pause_and_resume_are_persisted(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            state_path = Path(directory) / "queue.json"
            with (
                patch.object(app, "batch_queue_state_path", return_value=state_path),
                patch.object(app, "write_batch_queue_summary"),
            ):
                app.save_batch_queue_state(app.default_batch_queue_state())
                app.apply_batch_queue_action("pause")
                self.assertTrue(app.load_batch_queue_state()["paused"])
                app.apply_batch_queue_action("resume")
                self.assertFalse(app.load_batch_queue_state()["paused"])

    def test_new_session_clears_only_error_records(self) -> None:
        state = app.default_batch_queue_state()
        state["items"] = [
            {"id": "queued", "state": "queued"},
            {"id": "running", "state": "running"},
            {"id": "complete", "state": "complete"},
            {"id": "failed", "state": "failed"},
            {"id": "invalid", "state": "invalid"},
        ]

        removed = app.clear_batch_queue_errors_for_new_session(state)

        self.assertEqual(removed, 2)
        self.assertEqual(
            [item["id"] for item in state["items"]],
            ["queued", "running", "complete"],
        )
        self.assertTrue(state["error_records_reset_at"])

    def test_batch_page_exposes_both_net_margin_versions(self) -> None:
        page = app.batch_queue_page().decode("utf-8")

        self.assertNotIn('name="own_brand"', page)
        self.assertIn("每家门店读取品类关联订单物理D列", page)
        self.assertIn('value="durable_upload" selected>耐用上传版（默认）', page)
        self.assertIn("小仓生活乐心宜映射为乐心宜", page)
        self.assertIn('name="fmcg_net_margin_floor_mode"', page)
        self.assertIn('value="enabled">兜底版（推荐）', page)
        self.assertIn('value="disabled">不兜底版', page)
        self.assertIn("兜底版对快消、耐用分别执行对应净利率矩阵", page)
        self.assertIn("历史“运行失败”和“校验未通过”记录会自动清零", page)


if __name__ == "__main__":
    unittest.main()
