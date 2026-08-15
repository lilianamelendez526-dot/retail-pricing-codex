"""Resolve and validate the private runtime assets used by the calculator.

The public repository deliberately does not contain these files.  This module
keeps their locations configurable and provides one preflight report so the
web application can fail once, before a batch job starts, instead of failing
at a different pipeline stage for every missing file.
"""

from __future__ import annotations

import hashlib
import json
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Mapping, Sequence


PROJECT_ROOT = Path(__file__).resolve().parents[1]
RUNTIME_DIR_ENV = "RETAIL_CALC_RUNTIME_DIR"
INTERNAL_INPUTS_DIR_ENV = "RETAIL_CALC_INTERNAL_INPUTS_DIR"
TEMPLATES_DIR_ENV = "RETAIL_CALC_TEMPLATES_DIR"
EXPECTED_RUNTIME_VERSION = "20260815"
SUPPORTED_OUTPUT_FORMATS = {"durable_upload", "simplified", "detailed"}


@dataclass(frozen=True)
class RuntimeAssetSpec:
    """A required file, expressed without any private content fingerprint."""

    key: str
    label: str
    area: str
    relative_path: Path
    detailed_only: bool = False

    @property
    def manifest_path(self) -> str:
        return (Path(self.area) / self.relative_path).as_posix()


DEFAULT_ASSETS: tuple[RuntimeAssetSpec, ...] = (
    RuntimeAssetSpec(
        "category_map",
        "美团三级类目底表",
        "internal_inputs",
        Path("美团三级类目-0719.xlsx"),
    ),
    RuntimeAssetSpec(
        "searchwords",
        "北京搜索词与搜索需求底表",
        "internal_inputs",
        Path("北京搜索词.xlsx"),
    ),
    RuntimeAssetSpec(
        "beijing_activity_prices",
        "北京活动价底表",
        "internal_inputs",
        Path("北京活动价.xlsx"),
    ),
    RuntimeAssetSpec(
        "single_competitor_city_labels",
        "单竞对城市一级标签",
        "internal_inputs",
        Path("单竞对城市一级标签.json"),
    ),
    RuntimeAssetSpec(
        "activity_upload_template",
        "批量添加直降活动商品导入模板",
        "internal_inputs",
        Path("批量添加直降活动商品-导入模板V2.0.xlsx"),
    ),
    RuntimeAssetSpec(
        "store_codes",
        "仓店编码",
        "internal_inputs",
        Path("仓店编码.xlsx"),
    ),
    RuntimeAssetSpec(
        "durable_fixed_group_roles",
        "耐用固定商品组角色",
        "internal_inputs",
        Path("耐用固定商品组角色.json"),
    ),
    RuntimeAssetSpec(
        "legouda_baseline",
        "乐购达竞对商品映射基准",
        "internal_inputs",
        Path(
            "competitor_baselines/乐购达/"
            "竞对商品匹配-乐购达-北京百子湾马家堡天津红旗南路青岛观象山-去重版.xlsx"
        ),
    ),
    RuntimeAssetSpec(
        "xiniu_baseline",
        "犀牛竞对商品映射基准",
        "internal_inputs",
        Path("competitor_baselines/犀牛/竞对商品匹配-犀牛-青岛万达.xlsx"),
    ),
    RuntimeAssetSpec(
        "songshu_baseline",
        "松鼠竞对商品映射基准",
        "internal_inputs",
        Path("competitor_baselines/松鼠/竞对商品匹配-松鼠便利-济南奥体中路.xlsx"),
    ),
    RuntimeAssetSpec(
        "manjiaxi_baseline",
        "满佳喜竞对商品映射基准",
        "internal_inputs",
        Path("competitor_baselines/满佳喜/竞对商品匹配-满佳喜-天津津南中心.xlsx"),
    ),
)

DETAILED_ASSETS: tuple[RuntimeAssetSpec, ...] = (
    RuntimeAssetSpec(
        "detailed_result_template",
        "多竞对完整结果参考模板",
        "templates",
        Path("多竞对完整结果参考模板.xlsx"),
        detailed_only=True,
    ),
)


@dataclass(frozen=True)
class RuntimePaths:
    project_root: Path
    runtime_dir: Path
    internal_inputs_dir: Path
    templates_dir: Path
    manifest_path: Path

    def to_dict(self) -> dict[str, str]:
        return {
            "project_root": str(self.project_root),
            "runtime_dir": str(self.runtime_dir),
            "internal_inputs_dir": str(self.internal_inputs_dir),
            "templates_dir": str(self.templates_dir),
            "manifest_path": str(self.manifest_path),
        }


@dataclass(frozen=True)
class RuntimeAssetStatus:
    key: str
    label: str
    manifest_path: str
    path: Path
    exists: bool
    actual_size: int | None
    expected_size: int | None
    actual_sha256: str | None
    expected_sha256: str | None
    issues: tuple[str, ...]

    @property
    def ok(self) -> bool:
        return self.exists and not self.issues

    def to_dict(self) -> dict[str, object]:
        return {
            "key": self.key,
            "label": self.label,
            "manifest_path": self.manifest_path,
            "path": str(self.path),
            "exists": self.exists,
            "ok": self.ok,
            "actual_size": self.actual_size,
            "expected_size": self.expected_size,
            "actual_sha256": self.actual_sha256,
            "expected_sha256": self.expected_sha256,
            "issues": list(self.issues),
        }


@dataclass(frozen=True)
class RuntimeAssetReport:
    output_format: str
    paths: RuntimePaths
    assets: tuple[RuntimeAssetStatus, ...]
    manifest_present: bool
    manifest_version: str | None
    expected_version: str | None
    manifest_issues: tuple[str, ...]

    @property
    def missing(self) -> tuple[RuntimeAssetStatus, ...]:
        return tuple(asset for asset in self.assets if not asset.exists)

    @property
    def invalid(self) -> tuple[RuntimeAssetStatus, ...]:
        return tuple(asset for asset in self.assets if asset.exists and asset.issues)

    @property
    def ok(self) -> bool:
        return not self.missing and not self.invalid and not self.manifest_issues

    def to_dict(self) -> dict[str, object]:
        return {
            "ok": self.ok,
            "output_format": self.output_format,
            "paths": self.paths.to_dict(),
            "manifest": {
                "present": self.manifest_present,
                "path": str(self.paths.manifest_path),
                "version": self.manifest_version,
                "expected_version": self.expected_version,
                "issues": list(self.manifest_issues),
            },
            "counts": {
                "required": len(self.assets),
                "missing": len(self.missing),
                "invalid": len(self.invalid),
            },
            "missing": [asset.to_dict() for asset in self.missing],
            "invalid": [asset.to_dict() for asset in self.invalid],
            "assets": [asset.to_dict() for asset in self.assets],
            "message": self.error_message() if not self.ok else "运行资源检查通过。",
        }

    def error_message(self) -> str:
        if self.ok:
            return "运行资源检查通过。"

        format_labels = {
            "durable_upload": "耐用上传版",
            "simplified": "简化版",
            "detailed": "详细版",
        }
        lines = [
            f"运行资源预检失败（{format_labels[self.output_format]}）："
            f"缺少 {len(self.missing)} 个，校验失败 {len(self.invalid)} 个。"
        ]
        if self.missing:
            lines.append("缺少文件：")
            lines.extend(
                f"- {asset.label}：{asset.manifest_path}"
                for asset in self.missing
            )
        if self.invalid:
            lines.append("校验失败：")
            lines.extend(
                f"- {asset.label}：{'；'.join(asset.issues)}"
                for asset in self.invalid
            )
        if self.manifest_issues:
            lines.append("资源清单异常：")
            lines.extend(f"- {issue}" for issue in self.manifest_issues)
        lines.extend(
            (
                "系统只会显示资源逻辑名称和相对路径；不会在页面公开本机目录或文件摘要。",
                "请获取与当前代码匹配的生产运行数据包，并设置 "
                f"{RUNTIME_DIR_ENV}；也可以分别设置 "
                f"{INTERNAL_INPUTS_DIR_ENV} 和 {TEMPLATES_DIR_ENV}。",
            )
        )
        return "\n".join(lines)


class RuntimeAssetsError(RuntimeError):
    """Raised when a runtime asset preflight does not pass."""

    def __init__(self, report: RuntimeAssetReport) -> None:
        self.report = report
        super().__init__(report.error_message())


def _absolute_path(value: str | os.PathLike[str], base: Path | None = None) -> Path:
    path = Path(value).expanduser()
    if not path.is_absolute() and base is not None:
        path = base / path
    return path.resolve()


def resolve_runtime_paths(
    env: Mapping[str, str] | None = None,
    project_root: Path | str | None = None,
) -> RuntimePaths:
    """Resolve directories, with specific variables overriding the shared root."""

    values = os.environ if env is None else env
    root = _absolute_path(project_root or PROJECT_ROOT)
    runtime_value = str(values.get(RUNTIME_DIR_ENV, "")).strip()
    runtime_dir = (
        _absolute_path(runtime_value, root)
        if runtime_value
        else root / "retail_calc_web"
    )

    internal_value = str(values.get(INTERNAL_INPUTS_DIR_ENV, "")).strip()
    templates_value = str(values.get(TEMPLATES_DIR_ENV, "")).strip()
    internal_inputs_dir = (
        _absolute_path(internal_value, root)
        if internal_value
        else runtime_dir / "internal_inputs"
    )
    templates_dir = (
        _absolute_path(templates_value, root)
        if templates_value
        else runtime_dir / "templates"
    )
    return RuntimePaths(
        project_root=root,
        runtime_dir=runtime_dir,
        internal_inputs_dir=internal_inputs_dir,
        templates_dir=templates_dir,
        manifest_path=runtime_dir / "manifest.json",
    )


def required_assets(output_format: str = "durable_upload") -> tuple[RuntimeAssetSpec, ...]:
    if output_format not in SUPPORTED_OUTPUT_FORMATS:
        allowed = "、".join(sorted(SUPPORTED_OUTPUT_FORMATS))
        raise ValueError(f"不支持的输出格式 {output_format!r}；允许值：{allowed}")
    if output_format == "detailed":
        return DEFAULT_ASSETS + DETAILED_ASSETS
    return DEFAULT_ASSETS


def asset_path(spec: RuntimeAssetSpec, paths: RuntimePaths) -> Path:
    if spec.area == "internal_inputs":
        return paths.internal_inputs_dir / spec.relative_path
    if spec.area == "templates":
        return paths.templates_dir / spec.relative_path
    raise ValueError(f"未知运行资源区域：{spec.area}")


def _normalize_manifest_key(value: object) -> str | None:
    if not isinstance(value, str) or not value.strip():
        return None
    normalized = value.strip().replace("\\", "/")
    while normalized.startswith("./"):
        normalized = normalized[2:]
    parts = Path(normalized).parts
    if Path(normalized).is_absolute() or ".." in parts:
        return None
    return Path(*parts).as_posix()


def _manifest_files(
    payload: object,
) -> tuple[str | None, dict[str, Mapping[str, object]], list[str]]:
    if not isinstance(payload, dict):
        return None, {}, ["manifest.json 顶层必须是 JSON 对象"]

    issues: list[str] = []
    version_value = payload.get("version")
    version = str(version_value).strip() if version_value is not None else ""
    if not version:
        issues.append("manifest.json 缺少非空 version")

    raw_files = payload.get("files")
    if raw_files is None:
        raw_files = payload.get("assets")
    files: dict[str, Mapping[str, object]] = {}
    if isinstance(raw_files, dict):
        rows: Sequence[tuple[object, object]] = tuple(raw_files.items())
    elif isinstance(raw_files, list):
        rows = tuple(
            (row.get("path"), row)
            for row in raw_files
            if isinstance(row, dict)
        )
        if len(rows) != len(raw_files):
            issues.append("manifest.json 的 assets 每一项都必须是对象")
    else:
        rows = ()
        issues.append("manifest.json 必须包含 files 对象或 assets 数组")

    for raw_path, raw_meta in rows:
        path = _normalize_manifest_key(raw_path)
        if path is None:
            issues.append(f"manifest.json 包含无效文件路径：{raw_path!r}")
            continue
        if not isinstance(raw_meta, dict):
            issues.append(f"manifest.json 的 {path} 元数据必须是对象")
            continue
        if path in files:
            issues.append(f"manifest.json 包含重复文件路径：{path}")
            continue
        files[path] = raw_meta
    return version or None, files, issues


def _expected_metadata(
    manifest_files: Mapping[str, Mapping[str, object]],
    spec: RuntimeAssetSpec,
) -> tuple[int | None, str | None, list[str]]:
    metadata = manifest_files.get(spec.manifest_path)
    if metadata is None:
        return None, None, [f"manifest.json 未登记 {spec.manifest_path}"]

    issues: list[str] = []
    raw_size = metadata.get("size")
    expected_size: int | None
    if isinstance(raw_size, bool) or not isinstance(raw_size, int) or raw_size < 0:
        expected_size = None
        issues.append("manifest.json 的 size 必须是非负整数")
    else:
        expected_size = raw_size

    raw_sha256 = metadata.get("sha256")
    expected_sha256 = (
        str(raw_sha256).strip().lower() if raw_sha256 is not None else ""
    )
    if len(expected_sha256) != 64 or any(
        character not in "0123456789abcdef" for character in expected_sha256
    ):
        expected_sha256 = None
        issues.append("manifest.json 的 sha256 必须是 64 位十六进制字符串")
    return expected_size, expected_sha256, issues


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as source:
        for block in iter(lambda: source.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def validate_runtime_assets(
    output_format: str = "durable_upload",
    *,
    env: Mapping[str, str] | None = None,
    project_root: Path | str | None = None,
    manifest_path: Path | str | None = None,
    expected_version: str | None = None,
    verify_integrity: bool = True,
) -> RuntimeAssetReport:
    """Return a complete missing/integrity report for one output format."""

    paths = resolve_runtime_paths(env=env, project_root=project_root)
    if manifest_path is not None:
        paths = RuntimePaths(
            project_root=paths.project_root,
            runtime_dir=paths.runtime_dir,
            internal_inputs_dir=paths.internal_inputs_dir,
            templates_dir=paths.templates_dir,
            manifest_path=_absolute_path(manifest_path, paths.project_root),
        )

    manifest_present = paths.manifest_path.is_file()
    manifest_version: str | None = None
    manifest_files: dict[str, Mapping[str, object]] = {}
    manifest_issues: list[str] = []
    manifest_parsed = False
    if not manifest_present and expected_version is not None:
        manifest_issues.append(
            "缺少 manifest.json，无法校验资源包版本和完整性"
        )
    if manifest_present:
        try:
            manifest_payload = json.loads(paths.manifest_path.read_text(encoding="utf-8"))
        except (OSError, UnicodeError, json.JSONDecodeError) as exc:
            manifest_issues.append(
                f"无法读取 manifest.json（{exc.__class__.__name__}）"
            )
        else:
            manifest_parsed = True
            manifest_version, manifest_files, parsing_issues = _manifest_files(
                manifest_payload
            )
            manifest_issues.extend(parsing_issues)
            if expected_version is not None and manifest_version != str(expected_version):
                manifest_issues.append(
                    "资源包版本不匹配："
                    f"期望 {expected_version}，实际 {manifest_version or '未声明'}"
                )

    statuses: list[RuntimeAssetStatus] = []
    for spec in required_assets(output_format):
        path = asset_path(spec, paths)
        exists = path.is_file()
        expected_size: int | None = None
        expected_sha256: str | None = None
        actual_size: int | None = None
        actual_sha256: str | None = None
        issues: list[str] = []
        if manifest_parsed:
            expected_size, expected_sha256, metadata_issues = _expected_metadata(
                manifest_files, spec
            )
            issues.extend(metadata_issues)

        if exists and verify_integrity:
            try:
                actual_size = path.stat().st_size
            except OSError as exc:
                issues.append(
                    f"无法读取文件大小（{exc.__class__.__name__}）"
                )
            if expected_size is not None and actual_size != expected_size:
                issues.append(
                    f"文件大小不匹配（期望 {expected_size}，实际 {actual_size}）"
                )
            if expected_sha256 is not None:
                try:
                    actual_sha256 = _sha256(path)
                except OSError as exc:
                    issues.append(
                        f"无法计算 sha256（{exc.__class__.__name__}）"
                    )
                if actual_sha256 is not None and actual_sha256 != expected_sha256:
                    issues.append("sha256 不匹配")

        statuses.append(
            RuntimeAssetStatus(
                key=spec.key,
                label=spec.label,
                manifest_path=spec.manifest_path,
                path=path,
                exists=exists,
                actual_size=actual_size,
                expected_size=expected_size,
                actual_sha256=actual_sha256,
                expected_sha256=expected_sha256,
                issues=tuple(issues),
            )
        )

    return RuntimeAssetReport(
        output_format=output_format,
        paths=paths,
        assets=tuple(statuses),
        manifest_present=manifest_present,
        manifest_version=manifest_version,
        expected_version=str(expected_version) if expected_version is not None else None,
        manifest_issues=tuple(manifest_issues),
    )


def require_runtime_assets(
    output_format: str = "durable_upload",
    **kwargs: object,
) -> RuntimeAssetReport:
    """Validate resources and raise one Chinese error containing every issue."""

    report = validate_runtime_assets(output_format, **kwargs)
    if not report.ok:
        raise RuntimeAssetsError(report)
    return report


__all__ = [
    "DEFAULT_ASSETS",
    "DETAILED_ASSETS",
    "INTERNAL_INPUTS_DIR_ENV",
    "EXPECTED_RUNTIME_VERSION",
    "RUNTIME_DIR_ENV",
    "TEMPLATES_DIR_ENV",
    "RuntimeAssetReport",
    "RuntimeAssetSpec",
    "RuntimeAssetStatus",
    "RuntimeAssetsError",
    "RuntimePaths",
    "asset_path",
    "required_assets",
    "require_runtime_assets",
    "resolve_runtime_paths",
    "validate_runtime_assets",
]
