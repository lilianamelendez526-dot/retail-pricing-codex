from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from retail_calc_web.app import multi_progress_page, write_job_status
from retail_calc_web.multi_all_pipeline import write_progress


class MultiProgressTests(unittest.TestCase):
    def test_job_status_updates_keep_existing_progress_fields(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            job_dir = Path(folder)
            write_job_status(
                job_dir,
                tool="multi",
                state="running",
                message="正在执行基础数据",
                stage_key="base",
                percent=12,
                started_at_epoch=100.0,
            )
            write_job_status(
                job_dir,
                tool="multi",
                state="failed",
                message="基础数据未通过",
                error="缺少必填字段",
            )

            status = json.loads(
                (job_dir / "job_status.json").read_text(encoding="utf-8")
            )
            self.assertEqual(status["stage_key"], "base")
            self.assertEqual(status["percent"], 12)
            self.assertEqual(status["error"], "缺少必填字段")

    def test_pipeline_progress_uses_complete_six_stage_contract(self) -> None:
        with tempfile.TemporaryDirectory() as folder:
            progress_path = Path(folder) / "job_status.json"
            estimates = {
                "base": 10.0,
                "spu": 20.0,
                "roles": 30.0,
                "pricing": 40.0,
                "split": 50.0,
            }
            write_progress(
                progress_path,
                state="running",
                stage_key="base",
                percent=8,
                message="正在执行基础数据",
                started_at_epoch=100.0,
                stage_started_at_epoch=105.0,
                estimates=estimates,
            )

            status = json.loads(progress_path.read_text(encoding="utf-8"))
            self.assertEqual(status["stage_index"], 2)
            self.assertEqual(status["stage_total"], 6)
            self.assertEqual(status["overall_expected_seconds"], 165.0)

    def test_progress_page_shows_stage_percent_and_eta(self) -> None:
        page = multi_progress_page("a" * 32).decode("utf-8")

        self.assertIn("上传与校验", page)
        self.assertIn("SPU 标签", page)
        self.assertIn("商品组角色", page)
        self.assertIn("多竞对活动价", page)
        self.assertIn("预计剩余约", page)
        self.assertIn("job-status", page)


if __name__ == "__main__":
    unittest.main()
