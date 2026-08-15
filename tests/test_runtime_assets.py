from __future__ import annotations

import hashlib
import json
import tempfile
import unittest
from pathlib import Path

from retail_calc_web.runtime_assets import (
    DEFAULT_ASSETS,
    INTERNAL_INPUTS_DIR_ENV,
    RUNTIME_DIR_ENV,
    TEMPLATES_DIR_ENV,
    RuntimeAssetsError,
    asset_path,
    required_assets,
    require_runtime_assets,
    resolve_runtime_paths,
    validate_runtime_assets,
)


class RuntimeAssetTests(unittest.TestCase):
    def test_path_priority_and_project_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            project = root / "project"
            runtime = root / "runtime"
            dedicated_internal = root / "private-inputs"
            dedicated_templates = root / "private-templates"
            resolved_project = project.resolve()

            fallback = resolve_runtime_paths(env={}, project_root=project)
            self.assertEqual(
                fallback.runtime_dir, resolved_project / "retail_calc_web"
            )
            self.assertEqual(
                fallback.internal_inputs_dir,
                resolved_project / "retail_calc_web" / "internal_inputs",
            )
            self.assertEqual(
                fallback.templates_dir,
                resolved_project / "retail_calc_web" / "templates",
            )

            shared = resolve_runtime_paths(
                env={RUNTIME_DIR_ENV: str(runtime)}, project_root=project
            )
            self.assertEqual(
                shared.internal_inputs_dir, runtime.resolve() / "internal_inputs"
            )
            self.assertEqual(shared.templates_dir, runtime.resolve() / "templates")
            self.assertEqual(shared.manifest_path, runtime.resolve() / "manifest.json")

            specific = resolve_runtime_paths(
                env={
                    RUNTIME_DIR_ENV: str(runtime),
                    INTERNAL_INPUTS_DIR_ENV: str(dedicated_internal),
                    TEMPLATES_DIR_ENV: str(dedicated_templates),
                },
                project_root=project,
            )
            self.assertEqual(
                specific.internal_inputs_dir, dedicated_internal.resolve()
            )
            self.assertEqual(specific.templates_dir, dedicated_templates.resolve())
            self.assertEqual(
                specific.manifest_path, runtime.resolve() / "manifest.json"
            )

    def test_missing_report_lists_all_default_assets_once(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            report = validate_runtime_assets(project_root=Path(temp_dir), env={})

        self.assertFalse(report.ok)
        self.assertEqual(len(DEFAULT_ASSETS), 11)
        self.assertEqual(len(report.missing), 11)
        self.assertEqual(len(report.invalid), 0)
        self.assertIn("耐用固定商品组角色", report.error_message())
        self.assertIn("缺少 11 个", report.error_message())
        self.assertIn(RUNTIME_DIR_ENV, report.error_message())
        self.assertEqual(report.to_dict()["counts"]["missing"], 11)
        with self.assertRaises(RuntimeAssetsError) as raised:
            require_runtime_assets(project_root=Path(temp_dir), env={})
        self.assertEqual(len(raised.exception.report.missing), 11)

    def test_detailed_format_requires_one_additional_template(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            project = Path(temp_dir)
            paths = resolve_runtime_paths(env={}, project_root=project)
            self._write_assets(paths, DEFAULT_ASSETS)

            simple = validate_runtime_assets(
                "simplified", project_root=project, env={}
            )
            detailed = validate_runtime_assets(
                "detailed", project_root=project, env={}
            )

            self.assertTrue(simple.ok)
            self.assertFalse(detailed.ok)
            self.assertEqual(len(required_assets("detailed")), 12)
            self.assertEqual(
                [asset.key for asset in detailed.missing],
                ["detailed_result_template"],
            )

            self._write_assets(paths, required_assets("detailed")[-1:])
            detailed = validate_runtime_assets(
                "detailed", project_root=project, env={}
            )
            self.assertTrue(detailed.ok)

    def test_manifest_validates_version_size_and_sha256(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            project = Path(temp_dir)
            paths = resolve_runtime_paths(env={}, project_root=project)
            self._write_assets(paths, DEFAULT_ASSETS)
            manifest = {
                "version": "synthetic-v1",
                "files": {
                    spec.manifest_path: self._metadata(asset_path(spec, paths))
                    for spec in DEFAULT_ASSETS
                },
            }
            paths.manifest_path.parent.mkdir(parents=True, exist_ok=True)
            paths.manifest_path.write_text(
                json.dumps(manifest, ensure_ascii=False), encoding="utf-8"
            )

            valid = validate_runtime_assets(
                project_root=project,
                env={},
                expected_version="synthetic-v1",
            )
            self.assertTrue(valid.ok)
            self.assertTrue(valid.manifest_present)
            self.assertEqual(valid.manifest_version, "synthetic-v1")

            changed = asset_path(DEFAULT_ASSETS[0], paths)
            changed.write_bytes(changed.read_bytes() + b"changed")
            invalid = validate_runtime_assets(
                project_root=project,
                env={},
                expected_version="synthetic-v2",
            )

            self.assertFalse(invalid.ok)
            self.assertEqual([asset.key for asset in invalid.invalid], ["category_map"])
            self.assertIn("文件大小不匹配", invalid.invalid[0].issues[0])
            self.assertIn("sha256 不匹配", invalid.invalid[0].issues)
            self.assertIn("资源包版本不匹配", "\n".join(invalid.manifest_issues))

    def test_expected_version_requires_manifest(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            project = Path(temp_dir)
            paths = resolve_runtime_paths(env={}, project_root=project)
            self._write_assets(paths, DEFAULT_ASSETS)

            report = validate_runtime_assets(
                project_root=project,
                env={},
                expected_version="synthetic-v1",
            )

            self.assertFalse(report.ok)
            self.assertEqual(len(report.missing), 0)
            self.assertEqual(len(report.invalid), 0)
            self.assertIn(
                "缺少 manifest.json，无法校验资源包版本和完整性",
                report.manifest_issues,
            )
            with self.assertRaises(RuntimeAssetsError):
                require_runtime_assets(
                    project_root=project,
                    env={},
                    expected_version="synthetic-v1",
                )

    def test_minimum_pack_manifest_can_register_external_detailed_template(
        self,
    ) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            project = root / "project"
            runtime = root / "runtime"
            external_templates = root / "external-templates"
            env = {
                RUNTIME_DIR_ENV: str(runtime),
                TEMPLATES_DIR_ENV: str(external_templates),
            }
            paths = resolve_runtime_paths(env=env, project_root=project)
            specs = required_assets("detailed")
            self._write_assets(paths, specs)
            manifest = {
                "version": "synthetic-v1",
                "files": {
                    spec.manifest_path: self._metadata(asset_path(spec, paths))
                    for spec in specs
                },
            }
            paths.manifest_path.parent.mkdir(parents=True, exist_ok=True)
            paths.manifest_path.write_text(
                json.dumps(manifest, ensure_ascii=False), encoding="utf-8"
            )

            report = validate_runtime_assets(
                "detailed",
                project_root=project,
                env=env,
                expected_version="synthetic-v1",
            )

            self.assertTrue(report.ok)
            detailed = next(
                asset
                for asset in report.assets
                if asset.key == "detailed_result_template"
            )
            self.assertEqual(detailed.path.parent, external_templates.resolve())

    @staticmethod
    def _write_assets(paths, specs) -> None:
        for index, spec in enumerate(specs, start=1):
            path = asset_path(spec, paths)
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(f"synthetic asset {index}: {spec.key}".encode("utf-8"))

    @staticmethod
    def _metadata(path: Path) -> dict[str, object]:
        payload = path.read_bytes()
        return {
            "size": len(payload),
            "sha256": hashlib.sha256(payload).hexdigest(),
        }


if __name__ == "__main__":
    unittest.main()
