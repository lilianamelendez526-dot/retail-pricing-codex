import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from retail_calc_web.app import build_multi_delivery_cards


class MultiDeliveryCardTests(unittest.TestCase):
    def test_durable_upload_job_exposes_only_durable_upload_workbook(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            jobs_dir = Path(temp_dir)
            job_id = "b" * 32
            job_dir = jobs_dir / job_id
            job_dir.mkdir()
            upload_path = job_dir / "活动价耐用上传版.xlsx"
            upload_path.write_bytes(b"test")
            (job_dir / "multi_all_summary.json").write_text(
                json.dumps(
                    {
                        "gate_passed": True,
                        "output_format": "durable_upload",
                        "durable_upload_output": str(upload_path),
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            with patch("retail_calc_web.app.JOBS_DIR", jobs_dir):
                cards, counts = build_multi_delivery_cards(job_id)

            self.assertEqual(len(cards), 1)
            self.assertEqual(cards[0]["label"], "耐用活动价上传版")
            self.assertEqual(cards[0]["save_button_text"], "保存耐用活动价上传版 Excel")
            self.assertEqual(counts["formal_file_count"], 1)

    def test_simplified_job_exposes_only_simplified_workbook(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            jobs_dir = Path(temp_dir)
            job_id = "a" * 32
            job_dir = jobs_dir / job_id
            job_dir.mkdir()
            simplified_path = job_dir / "活动价简化版.xlsx"
            simplified_path.write_bytes(b"test")
            (job_dir / "multi_all_summary.json").write_text(
                json.dumps(
                    {
                        "gate_passed": True,
                        "output_format": "simplified",
                        "simplified_output": str(simplified_path),
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )

            with patch("retail_calc_web.app.JOBS_DIR", jobs_dir):
                cards, counts = build_multi_delivery_cards(job_id)

            self.assertEqual(len(cards), 1)
            self.assertEqual(cards[0]["label"], "活动价简化版")
            self.assertEqual(counts["formal_file_count"], 1)


if __name__ == "__main__":
    unittest.main()
