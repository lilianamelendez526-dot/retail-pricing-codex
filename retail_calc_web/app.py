from __future__ import annotations

import cgi
import html
import json
import os
import re
import shutil
import statistics
import subprocess
import sys
import threading
import time
import uuid
import zipfile
from decimal import Decimal, InvalidOperation
from datetime import datetime
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

import pandas as pd
from openpyxl import Workbook

from retail_calc_web.multi_competitor_pipeline import (
    infer_city_from_order_file,
    infer_own_brand_from_order_file,
    infer_store_name_from_order_file,
    normalize_city_name,
)
from retail_calc_web.split_delivery_workbook import split_delivery_workbook
from retail_calc_web.pricing_modes import (
    DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
    fmcg_net_margin_floor_label,
    normalize_fmcg_net_margin_floor_mode,
)
from retail_calc_web.runtime_assets import (
    EXPECTED_RUNTIME_VERSION,
    INTERNAL_INPUTS_DIR_ENV,
    RUNTIME_DIR_ENV,
    TEMPLATES_DIR_ENV,
    require_runtime_assets,
    resolve_runtime_paths,
    validate_runtime_assets,
)


ROOT = Path(__file__).resolve().parents[1]
RUNTIME_PATHS = resolve_runtime_paths(project_root=ROOT)
CALC_DIR = ROOT / "work" / "retail_full_calc"
MODULE1_DIR = ROOT / "work" / "module1_competitor_match"
JOBS_DIR = ROOT / "retail_calc_web" / "jobs"
INTERNAL_INPUTS_DIR = RUNTIME_PATHS.internal_inputs_dir
DEFAULT_OUTPUT_DIR = Path.home() / "Desktop"
RULE_VERSION = "2026-08-14-天津之眼两阶段相对竞争-净利率矩阵版"
DEFAULT_MULTI_OUTPUT_FORMAT = "durable_upload"
MULTI_OUTPUT_FORMAT_LABELS = {
    "durable_upload": "耐用上传版",
    "simplified": "简化版",
    "detailed": "详细版",
}
DIRECT_MULTI_OUTPUT_FORMATS = {"durable_upload", "simplified"}
PYTHON = Path(sys.executable)
NODE = Path(os.environ.get("RETAIL_CALC_NODE") or shutil.which("node") or "node")
NODE_MODULES = Path(os.environ["NODE_PATH"]).resolve() if os.environ.get("NODE_PATH") else None
CALC_SCRIPT = CALC_DIR / "build_retail_data.py"
WORKBOOK_SCRIPT = CALC_DIR / "build_workbook.mjs"
MODULE1_SCRIPT = MODULE1_DIR / "build_module1_competitor_match.py"
MODULE1_WORKBOOK_SCRIPT = MODULE1_DIR / "build_module1_competitor_match_workbook.py"
MULTI_COMPETITOR_SCRIPT = ROOT / "retail_calc_web" / "multi_competitor_pipeline.py"
MULTI_SPU_SCRIPT = ROOT / "retail_calc_web" / "multi_spu_pipeline.py"
MULTI_ROLES_SCRIPT = ROOT / "retail_calc_web" / "multi_roles_pipeline.py"
MULTI_PRICING_SCRIPT = ROOT / "retail_calc_web" / "multi_pricing_pipeline.py"
MULTI_ALL_SCRIPT = ROOT / "retail_calc_web" / "multi_all_pipeline.py"
INPUT3_SHEET = "门店数据"
STATUS_FILENAME = "job_status.json"
MULTI_DRAFT_FILENAME = "multi_competitor_config.json"
BATCH_QUEUE_STATE_FILENAME = "batch_queue_state.json"
BATCH_QUEUE_SUMMARY_FILENAME = "批量运行结果汇总.xlsx"
MULTI_SINGLE_UPLOADS = {
    "own_base": "我方商品基准值",
    "orders": "品类关联订单",
    "activities": "活动商品列表",
    "statuses": "本店上下线状态",
    "manual_activity_prices": "手动活动价",
}
BATCH_UPLOAD_FIELD = "batch_folder_files"
BATCH_SINGLE_FILE_HINTS = {
    "own_base": ("我方商品基准值", "我方商品基准"),
    "orders": ("品类商品关联订单",),
    "activities": ("活动商品列表",),
    "statuses": ("上下架", "上下线", "上线状态", "商品上线状态"),
    "manual_activity_prices": ("手动活动价",),
}
BATCH_COMPETITOR_ALIASES = {
    "乐购达": ("乐购达",),
    "犀牛": ("犀牛", "犀牛百货"),
    "松鼠": ("松鼠", "松鼠便利"),
    "满佳喜": ("满佳喜", "满家喜"),
    "小柴购": ("小柴购",),
}
MULTI_INTERNAL_INPUTS = {
    "category_map": {
        "label": "美团三级类目底表",
        "filename": "美团三级类目-0719.xlsx",
        "candidates": (
            "*/category_map_美团三级类目-0719.xlsx",
            "*/category_map_美团三级类目.xlsx",
        ),
        "usage": "统一补齐竞对商品池和商品组的一级、二级、三级类目。",
    },
    "searchwords_workbook": {
        "label": "北京搜索词与搜索需求底表",
        "filename": "北京搜索词.xlsx",
        "candidates": (
            "*/searchwords_workbook_北京搜索词.xlsx",
            "*/searchwords_北京搜索词.xlsx",
        ),
        "usage": "SPU 标签阶段读取三级商品类目名称、用户高搜词和搜索需求总量。",
    },
    "beijing_activity_prices": {
        "label": "北京活动价底表",
        "filename": "北京活动价.xlsx",
        "candidates": (
            "*/beijing_activity_prices_北京活动价.xlsx",
            "*/北京活动价.xlsx",
        ),
        "usage": "仅作为输出与审计字段，不参与当前耐用匹配或未匹配SKU定价。",
    },
}
JOB_RETENTION_DAYS = 14
JOB_MIN_KEEP_COUNT = 40
COMPETITOR_FIELDS = {
    "乐购达": "legouda",
    "犀牛": "xiniu",
    "松鼠": "songshu",
    "满佳喜": "manjiaxi",
    "小柴购": "xiachaigou",
}
MULTI_COMPETITOR_BASELINES = {
    "乐购达": {
        "files": (
            "乐购达/竞对商品匹配-乐购达-北京百子湾马家堡天津红旗南路青岛观象山-去重版.xlsx",
        ),
        "own_column": "AF",
        "usage": "按 sku_id、UPC、商品名称+规格依次查找唯一我方商品编码映射。",
    },
    "犀牛": {
        "files": ("犀牛/竞对商品匹配-犀牛-青岛万达.xlsx",),
        "own_column": "AC",
        "usage": "按 sku_id、UPC、商品名称+规格依次查找唯一我方商品编码映射。",
    },
    "松鼠": {
        "files": ("松鼠/竞对商品匹配-松鼠便利-济南奥体中路.xlsx",),
        "own_column": "AC",
        "usage": "按 sku_id、UPC、商品名称+规格依次查找唯一我方商品编码映射。",
    },
    "满佳喜": {
        "files": ("满佳喜/竞对商品匹配-满佳喜-天津津南中心.xlsx",),
        "own_column": "AC",
        "usage": "按 sku_id、UPC、商品名称+规格依次查找唯一我方商品编码映射。",
    },
    "小柴购": {
        "files": (),
        "own_column": "",
        "usage": "当前没有有效历史映射基准表，按我方 UPC 唯一关系直接匹配。",
    },
}
COMPETITOR_BASELINES_DIR = INTERNAL_INPUTS_DIR / "competitor_baselines"


def internal_input_path(field_name: str) -> Path:
    meta = MULTI_INTERNAL_INPUTS[field_name]
    return INTERNAL_INPUTS_DIR / str(meta["filename"])


def internal_competitor_baseline_paths(brand: str) -> list[Path]:
    meta = MULTI_COMPETITOR_BASELINES.get(brand, {})
    return [COMPETITOR_BASELINES_DIR / str(value) for value in meta.get("files", ())]


def builtin_baseline_pools() -> dict[str, list[str]]:
    pools: dict[str, list[str]] = {}
    missing: list[str] = []
    for brand in COMPETITOR_FIELDS:
        paths = internal_competitor_baseline_paths(brand)
        missing.extend(f"{brand}：{path.name}" for path in paths if not path.is_file())
        if paths:
            pools[brand] = [str(path) for path in paths]
    if missing:
        raise ValueError(f"运行数据包中的竞对基准商品池缺失：{'、'.join(missing)}")
    return pools


def runtime_asset_status_html(
    output_format: str = DEFAULT_MULTI_OUTPUT_FORMAT,
) -> str:
    """Render a data-safe runtime package status for operator-facing pages."""

    if output_format not in MULTI_OUTPUT_FORMAT_LABELS:
        output_format = DEFAULT_MULTI_OUTPUT_FORMAT
    report = validate_runtime_assets(
        output_format,
        expected_version=EXPECTED_RUNTIME_VERSION,
        verify_integrity=False,
    )
    format_label = MULTI_OUTPUT_FORMAT_LABELS[output_format]
    version = report.manifest_version or "未提供清单版本"
    status_class = "ready" if report.ok else "blocked"
    status_label = "已就绪" if report.ok else "未就绪"
    title = "生产运行数据包已就绪" if report.ok else "生产运行数据包未就绪"
    count_text = (
        f"{len(report.assets)} 项资源校验通过"
        if report.ok
        else f"缺少 {len(report.missing)} 项，校验失败 {len(report.invalid)} 项"
    )
    issue_assets = tuple(report.missing) + tuple(report.invalid)
    issue_rows = "".join(
        "<li><strong>{}</strong><span>{}</span></li>".format(
            html.escape(asset.label),
            html.escape(asset.manifest_path),
        )
        for asset in issue_assets
    )
    manifest_rows = "".join(
        f"<li><strong>资源清单</strong><span>{html.escape(issue)}</span></li>"
        for issue in report.manifest_issues
    )
    details = ""
    if issue_rows or manifest_rows:
        details = (
            f"<details><summary>查看全部问题（{len(issue_assets) + len(report.manifest_issues)}）</summary>"
            f"<ul>{issue_rows}{manifest_rows}</ul></details>"
        )
    next_step = (
        "资源完整，可以开始生产测算。"
        if report.ok
        else (
            "请从受控内部渠道取得运行数据包，设置 RETAIL_CALC_RUNTIME_DIR，"
            "重新启动网页后再提交任务。"
        )
    )
    detailed_note = (
        "选择详细版时，系统还会单独校验详细版参考模板。"
        if output_format != "detailed"
        else "当前按详细版要求校验，包含详细版参考模板。"
    )
    configured_externally = any(
        str(os.environ.get(name, "")).strip()
        for name in (
            RUNTIME_DIR_ENV,
            INTERNAL_INPUTS_DIR_ENV,
            TEMPLATES_DIR_ENV,
        )
    )
    location_label = (
        "已配置仓库外运行数据包"
        if configured_externally
        else "使用源码兼容目录（尚未配置外部数据包）"
    )
    return f"""
    <section class="runtimeStatus {status_class}" aria-live="polite">
      <div class="runtimeStatusTop">
        <div>
          <span class="runtimeStatusKicker">生产资源 / {html.escape(format_label)}</span>
          <strong>{html.escape(title)}</strong>
        </div>
        <span class="runtimeStatusBadge">{status_label}</span>
      </div>
      <p>{html.escape(count_text)} · 版本 {html.escape(version)}</p>
      <div class="runtimeStatusPath">资源位置：{html.escape(location_label)}</div>
      {details}
      <small>{html.escape(next_step)} {html.escape(detailed_note)}</small>
    </section>
    """


def latest_job_attachment(patterns: tuple[str, ...]) -> Path | None:
    latest: Path | None = None
    latest_mtime = -1.0
    for pattern in patterns:
        for path in JOBS_DIR.glob(pattern):
            if not path.is_file():
                continue
            try:
                mtime = path.stat().st_mtime
            except OSError:
                continue
            if mtime > latest_mtime:
                latest = path
                latest_mtime = mtime
    return latest


def ensure_internal_inputs() -> None:
    if any(
        str(os.environ.get(name, "")).strip()
        for name in (
            RUNTIME_DIR_ENV,
            INTERNAL_INPUTS_DIR_ENV,
        )
    ):
        # A controlled package is immutable from the web application's point
        # of view. Never backfill it with retained job attachments.
        return
    INTERNAL_INPUTS_DIR.mkdir(parents=True, exist_ok=True)
    COMPETITOR_BASELINES_DIR.mkdir(parents=True, exist_ok=True)
    for field_name, meta in MULTI_INTERNAL_INPUTS.items():
        target = internal_input_path(field_name)
        if target.exists():
            continue
        source = latest_job_attachment(tuple(meta["candidates"]))
        if source is None:
            continue
        shutil.copy2(source, target)


def cleanup_old_jobs() -> None:
    cutoff = time.time() - JOB_RETENTION_DAYS * 24 * 60 * 60
    candidates = []
    for path in JOBS_DIR.iterdir():
        if not path.is_dir():
            continue
        try:
            mtime = path.stat().st_mtime
        except OSError:
            continue
        candidates.append((mtime, path))
    candidates.sort(key=lambda item: item[0], reverse=True)
    keep_paths = {path for _, path in candidates[:JOB_MIN_KEEP_COUNT]}
    for mtime, path in candidates[JOB_MIN_KEEP_COUNT:]:
        if path in keep_paths or mtime >= cutoff:
            continue
        status_path = path / STATUS_FILENAME
        if status_path.exists():
            try:
                status = json.loads(status_path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                status = {}
            if str(status.get("state", "")).strip() == "running":
                continue
        shutil.rmtree(path, ignore_errors=True)


def ensure_runtime() -> None:
    JOBS_DIR.mkdir(parents=True, exist_ok=True)
    ensure_internal_inputs()
    cleanup_old_jobs()
    if NODE_MODULES and NODE_MODULES.exists():
        for work_dir in (CALC_DIR, MODULE1_DIR):
            link = work_dir / "node_modules"
            if not link.exists():
                try:
                    link.symlink_to(NODE_MODULES, target_is_directory=True)
                except OSError:
                    # Windows may disallow symlink creation without elevated rights.
                    pass


def safe_filename(name: str) -> str:
    name = Path(name or "上传文件.xlsx").name
    name = re.sub(r'[\\/:*?"<>|]+', "_", name).strip()
    return name or "上传文件.xlsx"


def delivery_timestamp(now: datetime | None = None) -> str:
    return (now or datetime.now()).strftime("%m%d_%H%M")


def delivery_output_name(store_name: str, output_format: str, stamp: str) -> str:
    version = MULTI_OUTPUT_FORMAT_LABELS.get(output_format)
    if version is None:
        raise ValueError("输出格式只能选择耐用上传版、简化版或详细版")
    return safe_filename(f"{store_name}_{version}_{stamp}.xlsx")


def infer_store_name_from_result_workbook(path: Path) -> str:
    try:
        workbook = pd.ExcelFile(path)
        candidates = [
            sheet_name
            for sheet_name in ("我方商品池", "我方商品", "我方商品组")
            if sheet_name in workbook.sheet_names
        ]
        for sheet_name in candidates:
            frame = pd.read_excel(path, sheet_name=sheet_name, dtype=str, nrows=500)
            for column in ("门店名称", "订单门店"):
                if column not in frame.columns:
                    continue
                values = [
                    str(value).strip()
                    for value in frame[column].dropna().tolist()
                    if str(value).strip()
                ]
                unique = list(dict.fromkeys(values))
                if len(unique) == 1:
                    return unique[0]
    except Exception:
        pass
    return safe_filename(path.stem)


def infer_city_from_result_workbook(path: Path) -> str:
    try:
        workbook = pd.ExcelFile(path)
        candidates = [
            sheet_name
            for sheet_name in ("我方商品池", "我方商品", "我方商品组")
            if sheet_name in workbook.sheet_names
        ]
        for sheet_name in candidates:
            frame = pd.read_excel(path, sheet_name=sheet_name, dtype=str, nrows=1000)
            if "城市" not in frame.columns:
                continue
            values = [
                normalize_city_name(value)
                for value in frame["城市"].dropna().tolist()
                if normalize_city_name(value)
            ]
            unique = list(dict.fromkeys(values))
            if len(unique) == 1:
                return unique[0]
            if len(unique) > 1:
                raise ValueError(
                    "完整商品组角色 Excel 的城市列存在多个城市："
                    + "、".join(unique[:5])
                )
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"无法读取完整商品组角色 Excel 的城市信息：{exc}") from exc
    raise ValueError("完整商品组角色 Excel 没有可用的城市列，无法自动确定城市")


def classify_batch_upload_paths(paths: list[Path]) -> dict[str, object]:
    """Classify a selected folder without silently resolving ambiguous files."""
    singles: dict[str, Path] = {}
    business: dict[str, Path] = {}
    ignored: list[Path] = []
    conflicts: list[str] = []

    def assign(target: dict[str, Path], key: str, path: Path, label: str) -> None:
        previous = target.get(key)
        if previous is not None:
            conflicts.append(f"{label}：{previous.name}、{path.name}")
            return
        target[key] = path

    for path in paths:
        name = safe_filename(path.name)
        if not name.lower().endswith(".xlsx"):
            ignored.append(path)
            continue

        matched_single = False
        for field_name, hints in BATCH_SINGLE_FILE_HINTS.items():
            if any(hint in name for hint in hints):
                assign(singles, field_name, path, MULTI_SINGLE_UPLOADS[field_name])
                matched_single = True
                break
        if matched_single:
            continue

        # Historical mapping files are built-in baselines, not this store's market pool.
        if "竞对商品匹配" in name or ("基准" in name and "匹配" in name):
            ignored.append(path)
            continue

        matched_brand = ""
        for brand, aliases in BATCH_COMPETITOR_ALIASES.items():
            if any(alias in name for alias in aliases):
                matched_brand = brand
                break
        if matched_brand:
            assign(business, matched_brand, path, f"{matched_brand}本次商圈商品池")
        else:
            ignored.append(path)

    if conflicts:
        raise ValueError(
            "文件夹中同一输入类型存在多份文件，请删除重复文件或改用单项入口覆盖："
            + "；".join(conflicts)
        )
    return {"single": singles, "business": business, "ignored": ignored}


def safe_output_dir(value: str) -> Path:
    value = (value or str(DEFAULT_OUTPUT_DIR)).strip()
    folder = Path(value).expanduser()
    if not folder.is_absolute():
        raise ValueError("结果保存目录请填写完整路径，例如桌面上的结果文件夹")
    folder.mkdir(parents=True, exist_ok=True)
    if not folder.is_dir():
        raise ValueError("结果保存目录不是有效文件夹")
    return folder


def unique_target_path(folder: Path, filename: str) -> Path:
    target = folder / safe_filename(filename)
    if not target.exists():
        return target
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = folder / f"{target.stem}_{stamp}{target.suffix}"
    sequence = 2
    while candidate.exists():
        candidate = folder / f"{target.stem}_{stamp}_{sequence}{target.suffix}"
        sequence += 1
    return candidate


BATCH_QUEUE_LOCK = threading.RLock()
BATCH_QUEUE_WAKE = threading.Event()
BATCH_QUEUE_WORKER_STARTED = False


def batch_queue_state_path() -> Path:
    return JOBS_DIR / BATCH_QUEUE_STATE_FILENAME


def default_batch_queue_state() -> dict[str, object]:
    return {
        "paused": False,
        "output_dir": "",
        "items": [],
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    }


def load_batch_queue_state() -> dict[str, object]:
    path = batch_queue_state_path()
    if not path.is_file():
        return default_batch_queue_state()
    try:
        state = json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return default_batch_queue_state()
    if not isinstance(state, dict) or not isinstance(state.get("items"), list):
        return default_batch_queue_state()
    state.setdefault("paused", False)
    state.setdefault("output_dir", "")
    return state


def save_batch_queue_state(state: dict[str, object]) -> None:
    JOBS_DIR.mkdir(parents=True, exist_ok=True)
    state["updated_at"] = datetime.now().isoformat(timespec="seconds")
    path = batch_queue_state_path()
    temp = path.with_suffix(".json.tmp")
    temp.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(path)


def clear_batch_queue_errors_for_new_session(state: dict[str, object]) -> int:
    """Clear stale terminal errors while preserving actionable queue work."""
    items = state.get("items", [])
    if not isinstance(items, list):
        state["items"] = []
        return 0
    retained = [
        item
        for item in items
        if not isinstance(item, dict) or item.get("state") not in {"failed", "invalid"}
    ]
    removed = len(items) - len(retained)
    state["items"] = retained
    state["error_records_reset_at"] = datetime.now().isoformat(timespec="seconds")
    return removed


def batch_queue_item(state: dict[str, object], item_id: str) -> dict[str, object] | None:
    for item in state.get("items", []):
        if isinstance(item, dict) and item.get("id") == item_id:
            return item
    return None


def validate_batch_store_folder(folder: Path) -> dict[str, object]:
    if not folder.is_dir():
        raise ValueError("门店文件夹不存在")
    paths = sorted(
        path
        for path in folder.iterdir()
        if path.is_file()
        and path.suffix.lower() == ".xlsx"
        and not path.name.startswith(("~$", ".~"))
    )
    if not paths:
        raise ValueError("文件夹内没有可识别的 Excel")
    classified = classify_batch_upload_paths(paths)
    singles = dict(classified["single"])
    business = dict(classified["business"])
    required = ["own_base", "orders", "activities", "statuses"]
    missing = [MULTI_SINGLE_UPLOADS[key] for key in required if key not in singles]
    if missing:
        raise ValueError("缺少：" + "、".join(missing))
    if not business:
        raise ValueError("未识别到竞对商圈商品池")
    city = infer_city_from_order_file(Path(singles["orders"]))
    store_name = infer_store_name_from_order_file(Path(singles["orders"]))
    own_brand = infer_own_brand_from_order_file(Path(singles["orders"]))
    return {
        "folder": str(folder.resolve()),
        "folder_name": folder.name,
        "city": city,
        "store_name": store_name,
        "own_brand": own_brand,
        "single_files": {key: str(path.resolve()) for key, path in singles.items()},
        "business_files": {
            brand: str(path.resolve()) for brand, path in business.items()
        },
        "competitors": list(business),
        "ignored_files": [path.name for path in classified["ignored"]],
    }


def discover_batch_store_folders(source_root: Path) -> list[Path]:
    if not source_root.is_dir():
        raise ValueError("待跑数据文件夹不存在")
    children = sorted(
        path
        for path in source_root.iterdir()
        if path.is_dir() and not path.name.startswith(".")
    )
    return children or [source_root]


def enqueue_batch_folders(
    source_root: Path,
    output_dir: Path,
    *,
    output_format: str,
    fmcg_net_margin_floor_mode: str = DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
) -> dict[str, int]:
    if output_format not in MULTI_OUTPUT_FORMAT_LABELS:
        raise ValueError("输出格式只能选择耐用上传版、简化版或详细版")
    fmcg_net_margin_floor_mode = normalize_fmcg_net_margin_floor_mode(
        fmcg_net_margin_floor_mode
    )
    output_dir = safe_output_dir(str(output_dir))
    folders = discover_batch_store_folders(source_root.resolve())
    added = invalid = skipped = 0
    with BATCH_QUEUE_LOCK:
        state = load_batch_queue_state()
        active_sources = {
            str(item.get("source_folder", ""))
            for item in state.get("items", [])
            if isinstance(item, dict) and item.get("state") in {"queued", "running"}
        }
        state["output_dir"] = str(output_dir)
        items = state["items"]
        assert isinstance(items, list)
        for folder in folders:
            source_folder = str(folder.resolve())
            if source_folder in active_sources:
                skipped += 1
                continue
            now = datetime.now().isoformat(timespec="seconds")
            item: dict[str, object] = {
                "id": uuid.uuid4().hex,
                "source_folder": source_folder,
                "folder_name": folder.name,
                "output_format": output_format,
                "fmcg_net_margin_floor_mode": fmcg_net_margin_floor_mode,
                "output_dir": str(output_dir),
                "state": "queued",
                "message": "已进入等待队列",
                "created_at": now,
                "started_at": "",
                "completed_at": "",
                "job_id": "",
                "outputs": [],
            }
            try:
                item.update(validate_batch_store_folder(folder))
                added += 1
            except Exception as exc:
                item["state"] = "invalid"
                item["message"] = str(exc)
                item["error"] = str(exc)
                invalid += 1
            items.append(item)
            active_sources.add(source_folder)
        save_batch_queue_state(state)
        write_batch_queue_summary(state)
    BATCH_QUEUE_WAKE.set()
    return {"added": added, "invalid": invalid, "skipped": skipped}


def write_batch_queue_summary(state: dict[str, object]) -> None:
    output_value = str(state.get("output_dir", "")).strip()
    if not output_value:
        return
    try:
        output_dir = safe_output_dir(output_value)
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "运行汇总"
        sheet.append(
            [
                "序号",
                "门店文件夹",
                "城市",
                "门店名称",
                "竞对品牌",
                "净利率版本",
                "状态",
                "当前信息",
                "开始时间",
                "完成时间",
                "结果文件",
                "失败原因",
            ]
        )
        state_labels = {
            "queued": "排队中",
            "running": "运行中",
            "complete": "已完成",
            "failed": "失败",
            "invalid": "校验未通过",
        }
        for index, item in enumerate(state.get("items", []), start=1):
            if not isinstance(item, dict):
                continue
            outputs = item.get("outputs", [])
            output_names = "；".join(
                Path(str(value)).name for value in outputs if str(value).strip()
            ) if isinstance(outputs, list) else ""
            competitors = item.get("competitors", [])
            sheet.append(
                [
                    index,
                    item.get("folder_name", ""),
                    item.get("city", ""),
                    item.get("store_name", ""),
                    "、".join(competitors) if isinstance(competitors, list) else "",
                    fmcg_net_margin_floor_label(
                        item.get(
                            "fmcg_net_margin_floor_mode",
                            DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
                        )
                    ),
                    state_labels.get(str(item.get("state", "")), item.get("state", "")),
                    item.get("message", ""),
                    item.get("started_at", ""),
                    item.get("completed_at", ""),
                    output_names,
                    item.get("error", ""),
                ]
            )
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = cell.font.copy(bold=True, color="FFFFFF")
            cell.fill = cell.fill.copy(fill_type="solid", fgColor="0F766E")
        widths = [8, 24, 12, 28, 26, 22, 14, 42, 22, 22, 44, 48]
        for column, width in enumerate(widths, start=1):
            sheet.column_dimensions[chr(64 + column)].width = width
        target = output_dir / BATCH_QUEUE_SUMMARY_FILENAME
        temp = output_dir / f".{BATCH_QUEUE_SUMMARY_FILENAME}.tmp.xlsx"
        workbook.save(temp)
        temp.replace(target)
    except Exception:
        # 汇总表失败不能中断门店主流程，队列状态 JSON 仍是正式状态源。
        return


def copy_queue_input(source: str, job_dir: Path, prefix: str) -> Path:
    source_path = Path(source)
    target = job_dir / safe_filename(f"{prefix}_{source_path.name}")
    shutil.copy2(source_path, target)
    return target


def prepare_batch_queue_job(item: dict[str, object]) -> dict[str, object]:
    require_runtime_assets(
        str(item.get("output_format", DEFAULT_MULTI_OUTPUT_FORMAT)),
        expected_version=EXPECTED_RUNTIME_VERSION,
    )
    validated = validate_batch_store_folder(Path(str(item["source_folder"])))
    item.update(validated)
    job_id = uuid.uuid4().hex
    job_dir = JOBS_DIR / job_id
    job_dir.mkdir(parents=True, exist_ok=False)
    singles = {
        key: copy_queue_input(value, job_dir, key)
        for key, value in dict(validated["single_files"]).items()
    }
    business_files = dict(validated["business_files"])
    business_pools: dict[str, dict[str, str]] = {}
    for brand, value in business_files.items():
        key = COMPETITOR_FIELDS[brand]
        copied = copy_queue_input(value, job_dir, f"{key}_business")
        business_pools[brand] = {"path": str(copied), "store_name": brand}
    category_path = available_internal_input("category_map")
    searchwords_path = available_internal_input("searchwords_workbook")
    beijing_activity_path = available_internal_input("beijing_activity_prices")
    if (
        category_path is None
        or searchwords_path is None
        or beijing_activity_path is None
    ):
        raise ValueError("运行数据包中的类目、搜索词或北京活动价底表缺失")
    config: dict[str, object] = {
        "own_brand": validated["own_brand"],
        "output_format": item["output_format"],
        "fmcg_net_margin_floor_mode": normalize_fmcg_net_margin_floor_mode(
            item.get(
                "fmcg_net_margin_floor_mode",
                DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
            )
        ),
        **{key: str(path) for key, path in singles.items()},
        "baseline_pools": builtin_baseline_pools(),
        "business_pools": business_pools,
        "category_map": str(category_path),
        "searchwords_workbook": str(searchwords_path),
        "beijing_activity_prices": str(beijing_activity_path),
        "city": validated["city"],
        "store_name": validated["store_name"],
        "delivery_stamp": delivery_timestamp(),
        "delivery_version": MULTI_OUTPUT_FORMAT_LABELS[str(item["output_format"])],
    }
    config_path = job_dir / MULTI_DRAFT_FILENAME
    config_path.write_text(
        json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    output_path = job_dir / delivery_output_name(
        str(validated["store_name"]), str(item["output_format"]), str(config["delivery_stamp"])
    )
    audit_path = job_dir / safe_filename(
        f"{validated['store_name']}_后台审计_{config['delivery_stamp']}.xlsx"
    )
    summary_path = job_dir / "multi_all_summary.json"
    started_at = time.time()
    estimates = historical_multi_stage_estimates()
    write_job_status(
        job_dir,
        tool="multi",
        state="running",
        message="排队任务已启动，正在校验输入文件",
        stage_key="upload",
        stage_label="上传与校验",
        stage_index=1,
        stage_total=6,
        percent=3,
        started_at_epoch=started_at,
        stage_started_at_epoch=started_at,
        stage_expected_seconds=15.0,
        overall_expected_seconds=15.0 + sum(estimates.values()),
    )
    return {
        "job_id": job_id,
        "job_dir": job_dir,
        "config": config,
        "config_path": config_path,
        "output_path": output_path,
        "audit_path": audit_path,
        "summary_path": summary_path,
        "estimates": estimates,
    }


def copy_batch_queue_outputs(
    result: dict[str, object], output_dir: Path
) -> list[str]:
    output_format = str(result.get("output_format", DEFAULT_MULTI_OUTPUT_FORMAT))
    if output_format in DIRECT_MULTI_OUTPUT_FORMATS:
        output_key = (
            "durable_upload_output"
            if output_format == "durable_upload"
            else "simplified_output"
        )
        sources = [Path(str(result.get(output_key) or result.get("final_output", "")))]
    else:
        sources = [
            Path(str(result.get("pool_group_output", ""))),
            Path(str(result.get("analysis_output", ""))),
            Path(str(result.get("comparison_output", ""))),
        ]
    copied: list[str] = []
    for source in sources:
        if not source.is_file():
            raise RuntimeError(f"交付文件不存在：{source.name or '未知文件'}")
        target = unique_target_path(output_dir, source.name)
        temp = target.with_name(f".{target.name}.part")
        shutil.copy2(source, temp)
        temp.replace(target)
        if target.stat().st_size != source.stat().st_size:
            raise RuntimeError(f"结果文件保存校验失败：{target.name}")
        copied.append(str(target))
    return copied


def run_batch_queue_item(item_id: str) -> None:
    with BATCH_QUEUE_LOCK:
        state = load_batch_queue_state()
        item = batch_queue_item(state, item_id)
        if item is None:
            return
        item["state"] = "running"
        item["message"] = "正在准备门店数据"
        item["started_at"] = datetime.now().isoformat(timespec="seconds")
        item["error"] = ""
        save_batch_queue_state(state)
        write_batch_queue_summary(state)
    try:
        prepared = prepare_batch_queue_job(item)
        job_id = str(prepared["job_id"])
        with BATCH_QUEUE_LOCK:
            state = load_batch_queue_state()
            current = batch_queue_item(state, item_id)
            if current is None:
                return
            current["job_id"] = job_id
            current["message"] = "正在执行完整活动价流程"
            save_batch_queue_state(state)
        config = dict(prepared["config"])
        run_multi_all_background(
            job_id=job_id,
            job_dir=Path(prepared["job_dir"]),
            config_path=Path(prepared["config_path"]),
            searchwords_path=Path(str(config["searchwords_workbook"])),
            output_path=Path(prepared["output_path"]),
            audit_path=Path(prepared["audit_path"]),
            own_brand=str(config["own_brand"]),
            city=str(config["city"]),
            summary_path=Path(prepared["summary_path"]),
            estimates=dict(prepared["estimates"]),
        )
        job_status = load_job_status(job_id) or {}
        if job_status.get("state") != "complete":
            raise RuntimeError(str(job_status.get("error") or job_status.get("message") or "任务失败"))
        result = json.loads(Path(prepared["summary_path"]).read_text(encoding="utf-8"))
        output_dir = safe_output_dir(str(item["output_dir"]))
        outputs = copy_batch_queue_outputs(result, output_dir)
        with BATCH_QUEUE_LOCK:
            state = load_batch_queue_state()
            current = batch_queue_item(state, item_id)
            if current is None:
                return
            current["state"] = "complete"
            current["message"] = "计算完成，结果已保存到统一文件夹"
            current["completed_at"] = datetime.now().isoformat(timespec="seconds")
            current["outputs"] = outputs
            current["result_url"] = f"/multi-result?job={job_id}"
            save_batch_queue_state(state)
            write_batch_queue_summary(state)
    except Exception as exc:
        with BATCH_QUEUE_LOCK:
            state = load_batch_queue_state()
            current = batch_queue_item(state, item_id)
            if current is not None:
                current["state"] = "failed"
                current["message"] = "运行失败，已跳过并开始下一家"
                current["error"] = str(exc)
                current["completed_at"] = datetime.now().isoformat(timespec="seconds")
            save_batch_queue_state(state)
            write_batch_queue_summary(state)


def batch_queue_worker() -> None:
    while True:
        BATCH_QUEUE_WAKE.wait(timeout=2.0)
        with BATCH_QUEUE_LOCK:
            state = load_batch_queue_state()
            if bool(state.get("paused")):
                BATCH_QUEUE_WAKE.clear()
                continue
            next_item = next(
                (
                    item
                    for item in state.get("items", [])
                    if isinstance(item, dict) and item.get("state") == "queued"
                ),
                None,
            )
            if next_item is None:
                BATCH_QUEUE_WAKE.clear()
                continue
            item_id = str(next_item["id"])
        run_batch_queue_item(item_id)


def start_batch_queue_worker() -> None:
    global BATCH_QUEUE_WORKER_STARTED
    with BATCH_QUEUE_LOCK:
        if BATCH_QUEUE_WORKER_STARTED:
            return
        state = load_batch_queue_state()
        for item in state.get("items", []):
            if isinstance(item, dict) and item.get("state") == "running":
                item["state"] = "failed"
                item["message"] = "服务重启导致任务中断，可重新排队"
                item["error"] = "服务重启导致任务中断"
                item["completed_at"] = datetime.now().isoformat(timespec="seconds")
        clear_batch_queue_errors_for_new_session(state)
        save_batch_queue_state(state)
        write_batch_queue_summary(state)
        BATCH_QUEUE_WORKER_STARTED = True
    threading.Thread(
        target=batch_queue_worker,
        daemon=True,
        name="multi-store-batch-queue",
    ).start()
    BATCH_QUEUE_WAKE.set()


def batch_queue_snapshot() -> dict[str, object]:
    with BATCH_QUEUE_LOCK:
        state = json.loads(json.dumps(load_batch_queue_state(), ensure_ascii=False))
    items = state.get("items", [])
    if isinstance(items, list):
        for item in items:
            if not isinstance(item, dict) or item.get("state") != "running":
                continue
            job_id = str(item.get("job_id", ""))
            status = load_job_status(job_id) if job_id else None
            if status:
                item["progress"] = int(status.get("percent", 0) or 0)
                item["stage_label"] = str(status.get("stage_label", ""))
                item["live_message"] = str(status.get("message", ""))
            else:
                item["progress"] = 1
                item["stage_label"] = "任务准备"
                item["live_message"] = str(item.get("message", ""))
    state["counts"] = {
        key: sum(
            1
            for item in items
            if isinstance(item, dict) and item.get("state") == key
        )
        for key in ("running", "queued", "complete", "failed", "invalid")
    }
    return state


def apply_batch_queue_action(action: str, item_id: str = "") -> str:
    with BATCH_QUEUE_LOCK:
        state = load_batch_queue_state()
        items = state.get("items", [])
        if not isinstance(items, list):
            raise ValueError("队列状态损坏")
        if action == "pause":
            state["paused"] = True
            message = "队列已暂停，当前门店会继续跑完，下一家暂不启动"
        elif action == "resume":
            state["paused"] = False
            message = "队列已继续运行"
        elif action == "clear_completed":
            state["items"] = [
                item
                for item in items
                if not isinstance(item, dict) or item.get("state") != "complete"
            ]
            message = "已清理完成记录，结果文件不会删除"
        else:
            index = next(
                (
                    position
                    for position, item in enumerate(items)
                    if isinstance(item, dict) and item.get("id") == item_id
                ),
                -1,
            )
            if index < 0:
                raise ValueError("没有找到该队列任务")
            item = items[index]
            assert isinstance(item, dict)
            if action == "retry":
                if item.get("state") not in {"failed", "invalid", "complete"}:
                    raise ValueError("只有失败、校验未通过或已完成任务可以重新排队")
                validated = validate_batch_store_folder(Path(str(item["source_folder"])))
                item.update(validated)
                item["state"] = "queued"
                item["message"] = "已重新进入等待队列"
                item["error"] = ""
                item["started_at"] = ""
                item["completed_at"] = ""
                item["job_id"] = ""
                item["outputs"] = []
                message = "任务已重新排队"
            elif action == "remove":
                if item.get("state") not in {"queued", "invalid", "failed"}:
                    raise ValueError("运行中和已完成任务不能直接移出")
                items.pop(index)
                message = "任务已移出队列"
            elif action in {"move_up", "move_down"}:
                if item.get("state") != "queued":
                    raise ValueError("只有等待中的任务可以调整顺序")
                direction = -1 if action == "move_up" else 1
                target = index + direction
                while 0 <= target < len(items):
                    candidate = items[target]
                    if isinstance(candidate, dict) and candidate.get("state") == "queued":
                        items[index], items[target] = items[target], items[index]
                        break
                    target += direction
                message = "排队顺序已调整"
            else:
                raise ValueError("不支持的队列操作")
        save_batch_queue_state(state)
        write_batch_queue_summary(state)
    BATCH_QUEUE_WAKE.set()
    return message


def normalize_tool(value: str) -> str:
    aliases = {
        "pipeline": "single",
        "pricing": "single",
        "match": "single",
        "single": "single",
        "multi": "multi",
    }
    return aliases.get(value, "multi")


def summary_lookup(rows: list[list[object]], key: str) -> str:
    for row in rows:
        if row and str(row[0]) == key:
            return str(row[1])
    return ""


def write_job_status(
    job_dir: Path,
    *,
    tool: str,
    state: str,
    message: str,
    output_name: str = "",
    secondary_output_name: str = "",
    **details: object,
) -> None:
    path = job_dir / STATUS_FILENAME
    payload: dict[str, object] = {}
    if path.exists():
        try:
            existing = json.loads(path.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            existing = {}
        if isinstance(existing, dict):
            payload.update(existing)
    payload.update({
        "tool": normalize_tool(tool),
        "state": state,
        "message": message,
        "output_name": output_name,
        "secondary_output_name": secondary_output_name,
        "updated_at": datetime.now().isoformat(timespec="seconds"),
    })
    payload.update(details)
    temp_path = job_dir / f"{STATUS_FILENAME}.tmp"
    temp_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    temp_path.replace(path)


def load_job_status(job_id: str) -> dict[str, object] | None:
    if not re.fullmatch(r"[0-9a-f]{32}", job_id):
        return None
    path = JOBS_DIR / job_id / STATUS_FILENAME
    if not path.exists():
        return None
    return json.loads(path.read_text(encoding="utf-8"))


def historical_multi_stage_estimates() -> dict[str, float]:
    defaults = {
        "base": 95.0,
        "spu": 140.0,
        "roles": 110.0,
        "pricing": 460.0,
        "split": 90.0,
    }
    samples: dict[str, list[float]] = {key: [] for key in defaults}
    stage_names = {
        "base": "基础数据",
        "spu": "SPU标签",
        "roles": "商品组角色",
        "pricing": "多竞对活动价",
        "split": "交付文件整理",
    }
    summary_paths = sorted(
        JOBS_DIR.glob("*/multi_all_summary.json"),
        key=lambda path: path.stat().st_mtime,
        reverse=True,
    )[:20]
    for summary_path in summary_paths:
        try:
            summary = json.loads(summary_path.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            continue
        if not bool(summary.get("gate_passed")):
            continue
        stages = summary.get("stages", {})
        if not isinstance(stages, dict):
            continue
        for key, stage_name in stage_names.items():
            stage = stages.get(stage_name, {})
            if not isinstance(stage, dict):
                continue
            try:
                seconds = float(stage.get("seconds", 0) or 0)
            except (TypeError, ValueError):
                continue
            if seconds > 0:
                samples[key].append(seconds)
    for key, values in samples.items():
        if values:
            defaults[key] = round(statistics.median(values), 1)
    return defaults


def load_multi_draft(job_id: str) -> dict[str, object]:
    if not re.fullmatch(r"[0-9a-f]{32}", job_id):
        return {}
    path = JOBS_DIR / job_id / MULTI_DRAFT_FILENAME
    if not path.exists():
        return {}
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    return payload if isinstance(payload, dict) else {}


def retained_file(path_value: object) -> Path | None:
    if not path_value:
        return None
    path = Path(str(path_value))
    return path if path.exists() and path.is_file() else None


def available_internal_input(field_name: str) -> Path | None:
    try:
        path = internal_input_path(field_name)
    except KeyError:
        return None
    return path if path.exists() and path.is_file() else None


def internal_input_card(field_name: str) -> str:
    meta = MULTI_INTERNAL_INPUTS[field_name]
    path = available_internal_input(field_name)
    filename = path.name if path else str(meta["filename"])
    status = "当前运行数据包已启用" if path else "当前运行数据包文件缺失"
    detail = "无需重复上传。" if path else "请先安装完整运行数据包，再执行流程。"
    badge_class = "builtinReady" if path else "builtinMissing"
    return (
        f'<div class="builtinInputCard {badge_class}">'
        f'<strong>{html.escape(str(meta["label"]))}</strong>'
        f'<span>{html.escape(filename)}</span>'
        f'<small>{html.escape(str(meta["usage"]))} {html.escape(status)}，{html.escape(detail)}</small>'
        "</div>"
    )


def retained_file_note(
    path_value: object,
    *,
    input_id: str,
    multiple: bool = False,
    clear_name: str = "",
    remove_name: str = "",
) -> str:
    values = path_value if isinstance(path_value, list) else [path_value]
    retained = [path for value in values if (path := retained_file(value))]
    if not retained:
        return ""
    suffix = "重新选择文件将替换这一组已保留附件。" if multiple else "重新选择文件将只替换这一项。"
    rows = []
    for path in retained:
        if multiple:
            remove_attrs = (
                f' data-remove-name="{html.escape(remove_name, quote=True)}"'
                f' data-remove-value="{html.escape(str(path), quote=True)}"'
            )
        else:
            remove_attrs = f' data-clear-name="{html.escape(clear_name, quote=True)}"'
        rows.append(
            f'<div class="retainedFileRow" data-retained-for="{html.escape(input_id, quote=True)}">'
            f'<span><strong>沿用上一轮：</strong>{html.escape(path.name)}</span>'
            f'<button class="removeFileButton removeRetainedFile" type="button"'
            f' data-input-id="{html.escape(input_id, quote=True)}"{remove_attrs}>删除</button>'
            "</div>"
        )
    return (
        f'<div class="retainedFileList" data-retained-list-for="{html.escape(input_id, quote=True)}">'
        + "".join(rows)
        + f'<small>{html.escape(suffix)}</small></div>'
    )


def has_retained_file(path_value: object) -> bool:
    if isinstance(path_value, list):
        return any(retained_file(value) for value in path_value)
    return retained_file(path_value) is not None


def cell_text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if text.endswith(".0"):
        head = text[:-2]
        if head.isdigit():
            return head
    return text


def normalize_numeric_identifier(value: object) -> str:
    text = cell_text(value)
    if not text:
        return ""

    compact = re.sub(r"\s+", "", text).replace(",", "")
    compact = compact.strip("'").strip('"')
    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?", compact):
        try:
            numeric = Decimal(compact)
            if numeric == numeric.to_integral_value():
                return format(numeric.quantize(Decimal("1")), "f")
            return format(numeric.normalize(), "f").rstrip("0").rstrip(".")
        except InvalidOperation:
            pass
    return re.sub(r"\.0+$", "", compact)


def cell_num(value: object) -> float | None:
    if value is None or pd.isna(value):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if text == "":
        return None
    try:
        return float(text)
    except ValueError:
        return None


def parse_manual_codes(raw: str) -> set[str]:
    parts = re.split(r"[\s,，;；|]+", raw or "")
    return {normalize_numeric_identifier(part) for part in parts if normalize_numeric_identifier(part)}


def load_first_sheet(path: Path) -> pd.DataFrame:
    return pd.read_excel(path, sheet_name=0)


def load_manual_overrides_from_excel(path: Path) -> dict[str, dict[str, object]]:
    df = load_first_sheet(path).copy()
    df.columns = [cell_text(col) for col in df.columns]
    if df.empty or len(df.columns) == 0:
        return {}
    code_col = next((col for col in df.columns if "商品编码" in col), df.columns[0])
    type_col = df.columns[1] if df.shape[1] >= 2 else None
    price_col = df.columns[2] if df.shape[1] >= 3 else None
    overrides: dict[str, dict[str, object]] = {}
    for _, row in df.iterrows():
        code = normalize_numeric_identifier(row.get(code_col))
        if not code:
            continue
        overrides[code] = {
            "manual_type": cell_text(row.get(type_col)) if type_col else "",
            "manual_price": cell_num(row.get(price_col)) if price_col else None,
        }
    return overrides


def build_updated_input3(
    input3_path: Path,
    input4_path: Path,
    input5_path: Path,
    job_dir: Path,
) -> tuple[Path, dict[str, int]]:
    workbook = pd.read_excel(input3_path, sheet_name=None)
    if INPUT3_SHEET not in workbook:
        raise ValueError(f"输入项3缺少 sheet：{INPUT3_SHEET}")
    base_df = workbook[INPUT3_SHEET].copy()
    base_df.columns = [cell_text(col) for col in base_df.columns]
    required_cols = ["商品编码", "我方售价", "我方活动价", "我方交易额", "我方销量", "我方订单量"]
    missing_cols = [col for col in required_cols if col not in base_df.columns]
    if missing_cols:
        raise ValueError(f"输入项3缺少字段：{', '.join(missing_cols)}")
    for col in ["我方活动价", "我方交易额", "我方销量", "我方订单量"]:
        base_df[col] = base_df[col].astype(object)

    base_df["商品编码_KEY"] = base_df["商品编码"].map(normalize_numeric_identifier)
    base_df["我方活动价"] = base_df["我方售价"].map(cell_num)
    base_df["我方交易额"] = 0.0
    base_df["我方销量"] = 0.0
    base_df["我方订单量"] = 0.0

    input4_df = load_first_sheet(input4_path)
    input4_df.columns = [cell_text(col) for col in input4_df.columns]
    if input4_df.shape[1] < 14:
        raise ValueError("输入项4列数不足，至少需要包含 C 列商品编码、M 列活动价和 N 列活动开始时间")
    input4_code_col = input4_df.columns[2]
    input4_activity_col = input4_df.columns[12]
    input4_start_col = input4_df.columns[13]
    input4_candidates: dict[str, list[tuple[pd.Timestamp | None, int, float]]] = {}
    for row_idx, row in input4_df.iterrows():
        code = normalize_numeric_identifier(row.get(input4_code_col))
        if not code:
            continue
        activity = cell_num(row.get(input4_activity_col))
        if activity is None:
            continue
        raw_start = row.get(input4_start_col)
        parsed_start = pd.to_datetime(raw_start, errors="coerce")
        start_time = None if pd.isna(parsed_start) else parsed_start
        input4_candidates.setdefault(code, []).append((start_time, int(row_idx), activity))
    input4_map: dict[str, float] = {}
    for code, candidates in input4_candidates.items():
        candidates.sort(
            key=lambda item: (
                item[0] is not None,
                item[0] if item[0] is not None else pd.Timestamp.min,
                item[1],
            )
        )
        input4_map[code] = candidates[-1][2]

    input5_df = load_first_sheet(input5_path)
    input5_df.columns = [cell_text(col) for col in input5_df.columns]
    if input5_df.shape[1] < 16:
        raise ValueError("输入项5列数不足，至少需要包含 J/L/O/P 列")
    input5_code_col = input5_df.columns[9]
    input5_order_col = input5_df.columns[11]
    input5_trade_col = input5_df.columns[14]
    input5_sales_col = input5_df.columns[15]
    input5_map: dict[str, dict[str, float]] = {}
    for _, row in input5_df.iterrows():
        code = normalize_numeric_identifier(row.get(input5_code_col))
        if not code:
            continue
        bucket = input5_map.setdefault(code, {"orders": 0.0, "trade": 0.0, "sales": 0.0})
        bucket["orders"] += cell_num(row.get(input5_order_col)) or 0.0
        bucket["trade"] += cell_num(row.get(input5_trade_col)) or 0.0
        bucket["sales"] += cell_num(row.get(input5_sales_col)) or 0.0

    activity_hits = 0
    metric_hits = 0
    for idx, row in base_df.iterrows():
        code = row["商品编码_KEY"]
        if code in input4_map:
            base_df.at[idx, "我方活动价"] = input4_map[code]
            activity_hits += 1

        if code in input5_map:
            metrics = input5_map[code]
            base_df.at[idx, "我方订单量"] = metrics["orders"]
            base_df.at[idx, "我方交易额"] = metrics["trade"]
            base_df.at[idx, "我方销量"] = metrics["sales"]
            metric_hits += 1

    base_df.drop(columns=["商品编码_KEY"], inplace=True)
    workbook[INPUT3_SHEET] = base_df

    output_path = job_dir / "输入项3-更新后门店基准值.xlsx"
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, df in workbook.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    meta = {
        "rows": int(len(base_df)),
        "activity_hits": int(activity_hits),
        "metric_hits": int(metric_hits),
    }
    return output_path, meta


def build_activity_sheet(
    pricing_output_path: Path,
    job_dir: Path,
    output_name: str,
    manual_overrides: dict[str, dict[str, object]],
) -> Path:
    detail_df = pd.read_excel(pricing_output_path, sheet_name="测算明细")
    required_cols = {"商品编码", "最终活动价2", "我方售价", "我方进价", "单品综合费用"}
    if not required_cols.issubset(set(detail_df.columns)):
        raise ValueError("测算结果缺少生成活动表所需字段")

    result = detail_df[["商品编码", "最终活动价2", "我方售价", "我方进价", "单品综合费用"]].copy()
    result["商品编码"] = result["商品编码"].map(normalize_numeric_identifier)
    result["最终活动价2"] = result["最终活动价2"].map(cell_num)
    result["我方售价"] = result["我方售价"].map(cell_num)
    result["我方进价"] = result["我方进价"].map(cell_num)
    result["单品综合费用"] = result["单品综合费用"].map(cell_num)

    def system_subsidy_rate(row: pd.Series) -> float | None:
        sale_price = row.get("我方售价")
        final_price = row.get("最终活动价2")
        if sale_price in (None, 0) or final_price is None:
            return None
        return cell_num((sale_price - final_price) / sale_price)

    def system_subsidy_amount(row: pd.Series) -> float | None:
        sale_price = row.get("我方售价")
        final_price = row.get("最终活动价2")
        if sale_price is None or final_price is None:
            return None
        return cell_num(sale_price - final_price)

    def system_margin_rate(row: pd.Series) -> float | None:
        sale_price = row.get("我方售价")
        final_price = row.get("最终活动价2")
        cost = row.get("我方进价")
        fee = row.get("单品综合费用")
        if sale_price in (None, 0) or final_price is None or cost is None or fee is None:
            return None
        return cell_num((final_price - cost - fee) / sale_price)

    def activity_type(row: pd.Series) -> str:
        sale_price = row.get("我方售价")
        final_price = row.get("最终活动价2")
        if sale_price in (None, 0) or final_price is None:
            return ""
        ratio = final_price / sale_price
        if ratio < 0.3:
            return "爆品"
        if abs(ratio - 1) < 1e-9:
            return "原价"
        return "折扣"

    result["新补贴率（系统价）"] = result.apply(system_subsidy_rate, axis=1)
    result["单品补贴金额（系统价）"] = result.apply(system_subsidy_amount, axis=1)
    result["新净利率（系统价）"] = result.apply(system_margin_rate, axis=1)
    result["活动类型"] = result.apply(activity_type, axis=1)
    result["是否手动覆盖"] = result["商品编码"].map(
        lambda code: "手动覆盖" if code in manual_overrides else "系统价"
    )
    result["手动覆盖类型"] = result["商品编码"].map(
        lambda code: manual_overrides.get(code, {}).get("manual_type", "")
    )
    result["手动覆盖活动价"] = result["商品编码"].map(
        lambda code: manual_overrides.get(code, {}).get("manual_price")
    )
    result = result[
        [
            "商品编码",
            "最终活动价2",
            "我方售价",
            "我方进价",
            "新补贴率（系统价）",
            "单品补贴金额（系统价）",
            "新净利率（系统价）",
            "活动类型",
            "是否手动覆盖",
            "手动覆盖类型",
            "手动覆盖活动价",
        ]
    ]

    output_path = job_dir / output_name
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        result.to_excel(writer, sheet_name="活动表", index=False)
    return output_path


def render_result_cards(tool: str, result_cards: list[dict[str, str]]) -> str:
    if not result_cards:
        return ""
    blocks: list[str] = []
    for idx, card in enumerate(result_cards):
        label = card.get("label", "结果文件")
        save_url = card.get("save_url", "")
        download_url = card.get("download_url", "")
        default_filename = card.get("default_filename", "")
        local_path = card.get("local_path", "")
        save_button_text = card.get("save_button_text", "保存结果 Excel")
        continue_url = card.get("continue_url", "")
        continue_text = card.get("continue_text", "进入下一步")
        path_html = ""
        if local_path:
            path_html = f'<div class="filePath">结果文件已保存到：<code>{html.escape(local_path)}</code></div>'
        save_form = ""
        if save_url:
            save_form = f'''
          <form class="saveForm" method="post" action="{html.escape(save_url)}">
            <input name="tool" type="hidden" value="{html.escape(tool)}">
            <div class="field compact">
              <label for="saveFilename{idx}">保存文件名</label>
              <input id="saveFilename{idx}" class="saveFilename" name="filename" type="text" value="{html.escape(default_filename)}" autocomplete="off">
            </div>
            <div class="field compact">
              <label for="saveOutputDir{idx}">保存到文件夹</label>
              <div class="folderPicker">
                <input id="saveOutputDir{idx}" class="saveOutputDir" name="output_dir" type="text" value="{html.escape(str(DEFAULT_OUTPUT_DIR))}" readonly autocomplete="off">
                <button class="chooseFolderButton" type="button">选择文件夹</button>
              </div>
            </div>
            <button class="saveButton" type="submit">{html.escape(save_button_text)}</button>
          </form>'''
        direct_link = ""
        if download_url:
            direct_link = f'<a class="download secondary" href="{html.escape(download_url)}" download>浏览器直接下载</a>'
        continue_link = ""
        if continue_url:
            continue_link = f'<a class="download nextStep" href="{html.escape(continue_url)}">{html.escape(continue_text)}</a>'
        blocks.append(
            f'''
        <section class="resultCard">
          <h2>{html.escape(label)}</h2>
          <div class="downloadArea">
            {save_form}
            {direct_link}
            {continue_link}
            {path_html}
          </div>
        </section>'''
        )
    return "".join(blocks)


def build_pipeline_result_cards(job_id: str, local_paths: dict[str, str] | None = None) -> list[dict[str, str]]:
    job_dir = JOBS_DIR / job_id
    local_paths = local_paths or {}
    cards: list[dict[str, str]] = []
    preferred = [
        ("活动价测算结果.xlsx", "测算结果表", "保存测算结果 Excel"),
        ("活动表.xlsx", "活动表", "保存活动表 Excel"),
    ]
    files = [p for p in job_dir.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx"]

    for suffix, label, button_text in preferred:
        match = next((p for p in files if p.name.endswith(suffix)), None)
        if not match:
            continue
        cards.append(
            {
                "label": label,
                "save_url": f"/save/{job_id}/{match.name}",
                "download_url": f"/download/{job_id}/{match.name}",
                "default_filename": match.name,
                "local_path": local_paths.get(match.name, ""),
                "save_button_text": button_text,
            }
        )
    return cards


def build_multi_delivery_cards(
    job_id: str,
    local_paths: dict[str, str] | None = None,
) -> tuple[list[dict[str, str]], dict[str, int]]:
    """Build all formal multi-competitor delivery cards, including older two-file jobs."""
    if not re.fullmatch(r"[0-9a-f]{32}", job_id):
        raise ValueError("任务编号无效")
    job_dir = JOBS_DIR / job_id
    summary_path = job_dir / "multi_all_summary.json"
    if not summary_path.exists():
        raise ValueError("完整结果尚未生成")

    result = json.loads(summary_path.read_text(encoding="utf-8"))
    if not bool(result.get("gate_passed")):
        raise ValueError("完整流程质量门禁尚未通过")

    local_paths = local_paths or {}
    output_format = str(result.get("output_format", "detailed"))
    if output_format in DIRECT_MULTI_OUTPUT_FORMATS:
        output_key = (
            "durable_upload_output"
            if output_format == "durable_upload"
            else "simplified_output"
        )
        direct_path = Path(str(result.get(output_key) or result.get("final_output", "")))
        version_label = MULTI_OUTPUT_FORMAT_LABELS[output_format]
        if not direct_path.is_file():
            raise ValueError(f"{version_label}正式交付文件不完整")
        cards = [
            {
                "label": "耐用活动价上传版" if output_format == "durable_upload" else "活动价简化版",
                "save_url": f"/save/{job_id}/{direct_path.name}",
                "download_url": f"/download/{job_id}/{direct_path.name}",
                "default_filename": direct_path.name,
                "local_path": local_paths.get(direct_path.name, ""),
                "save_button_text": (
                    "保存耐用活动价上传版 Excel"
                    if output_format == "durable_upload"
                    else "保存活动价简化版 Excel"
                ),
            }
        ]
        return cards, {
            "formal_file_count": 1,
            "pool_group_sheet_count": 0,
            "analysis_sheet_count": 0,
            "comparison_sheet_count": 0,
            "omitted_sheet_count": 0,
        }

    split = result.get("delivery_split", {})
    split = split if isinstance(split, dict) else {}
    comparison_result = result.get("comparison_result", {})
    comparison_result = comparison_result if isinstance(comparison_result, dict) else {}

    definitions = [
        (
            "pool_group_output",
            "我方与竞对商品池、商品组",
            int(split.get("pool_group_sheet_count", 0) or 0),
            "保存商品池商品组 Excel",
        ),
        (
            "analysis_output",
            "类目、SPU与商品组角色分析",
            int(split.get("analysis_sheet_count", 0) or 0),
            "保存分析结果 Excel",
        ),
        (
            "comparison_output",
            "补贴率、净利率与净利润对比",
            int(comparison_result.get("comparison_sheet_count", 0) or 0),
            "保存补贴与利润对比 Excel",
        ),
    ]
    outputs: list[tuple[Path, str, int, str]] = []
    for key, label, sheet_count, button_text in definitions:
        raw_path = str(result.get(key, "") or "").strip()
        if not raw_path:
            continue
        path = Path(raw_path)
        if path.is_file():
            outputs.append((path, label, sheet_count, button_text))

    if len(outputs) < 2:
        raise ValueError("正式交付文件不完整")

    first_path = outputs[0][0]
    archive_path = job_dir / (
        f"{first_path.stem.removesuffix('_商品池商品组')}_{len(outputs)}份完整结果.zip"
    )
    newest_source_time = max(path.stat().st_mtime for path, *_ in outputs)
    if not archive_path.exists() or archive_path.stat().st_mtime < newest_source_time:
        with zipfile.ZipFile(archive_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for path, *_ in outputs:
                archive.write(path, arcname=path.name)

    cards = [
        {
            "label": f"一键获取全部（ZIP，内含{len(outputs)}份正式Excel）",
            "save_url": f"/save/{job_id}/{archive_path.name}",
            "download_url": f"/download/{job_id}/{archive_path.name}",
            "default_filename": archive_path.name,
            "local_path": local_paths.get(archive_path.name, ""),
            "save_button_text": "保存全部结果",
        }
    ]
    for path, label, sheet_count, button_text in outputs:
        count_text = f"（{sheet_count}个sheet）" if sheet_count else ""
        cards.append(
            {
                "label": f"{label}{count_text}",
                "save_url": f"/save/{job_id}/{path.name}",
                "download_url": f"/download/{job_id}/{path.name}",
                "default_filename": path.name,
                "local_path": local_paths.get(path.name, ""),
                "save_button_text": button_text,
            }
        )

    counts = {
        "formal_file_count": len(outputs),
        "pool_group_sheet_count": outputs[0][2],
        "analysis_sheet_count": outputs[1][2],
        "comparison_sheet_count": outputs[2][2] if len(outputs) > 2 else 0,
        "omitted_sheet_count": int(split.get("omitted_sheet_count", 0) or 0),
    }
    return cards, counts


def render_competitor_upload_cards(draft: dict[str, object] | None = None) -> str:
    draft = draft or {}
    draft_business = draft.get("business_pools", {})
    business_pools = draft_business if isinstance(draft_business, dict) else {}
    cards = []
    for brand, key in COMPETITOR_FIELDS.items():
        baseline_meta = MULTI_COMPETITOR_BASELINES[brand]
        baseline_paths = internal_competitor_baseline_paths(brand)
        baseline_files = "、".join(path.name for path in baseline_paths)
        if baseline_paths:
            missing_paths = [path for path in baseline_paths if not path.is_file()]
            baseline_title = (
                f"运行数据包基准已启用（我方编码列 {baseline_meta['own_column']}）"
                if not missing_paths
                else "运行数据包基准文件缺失"
            )
            baseline_detail = baseline_files
            baseline_status = "builtinReady" if not missing_paths else "builtinMissing"
        else:
            baseline_title = "系统固定 UPC 唯一匹配策略"
            baseline_detail = "无需上传历史基准文件"
            baseline_status = "builtinReady"
        business_entry = business_pools.get(brand, {})
        business_entry = business_entry if isinstance(business_entry, dict) else {}
        business_path = business_entry.get("path", "")
        business_note = retained_file_note(
            business_path,
            input_id=f"{key}Business",
            clear_name=f"clear_{key}_business",
        )
        business_retained = "true" if has_retained_file(business_path) else "false"
        store_name = str(business_entry.get("store_name", brand) or brand)
        cards.append(
            f"""
      <section class="competitorCard" data-brand="{html.escape(brand)}">
        <div class="cardHeading">
          <div>
            <span class="brandIndex">{len(cards) + 1:02d}</span>
            <h3>{html.escape(brand)}</h3>
          </div>
          <span class="optionalTag">按需参与</span>
        </div>
        <div class="builtinInputCard {baseline_status}">
          <strong>{html.escape(baseline_title)}</strong>
          <span>{html.escape(baseline_detail)}</span>
          <small>{html.escape(str(baseline_meta['usage']))} 无需运营重复上传。</small>
        </div>
        <div class="field slim">
          <label for="{key}Business">本次商圈商品池</label>
          <input id="{key}Business" class="businessPoolInput" name="{key}_business" type="file" accept=".xlsx" data-retained="{business_retained}">
          {business_note}
          <small>系统先按 sku_id 去重，再生成该品牌商品池和商品组。</small>
        </div>
        <div class="field slim">
          <label for="{key}Store">竞对门店名称</label>
          <input id="{key}Store" name="{key}_store" type="text" value="{html.escape(store_name)}" autocomplete="off">
        </div>
      </section>
            """
        )
    return "".join(cards)


def html_page(
    tool: str = "multi",
    message: str = "",
    download_url: str = "",
    save_url: str = "",
    default_filename: str = "",
    local_path: str = "",
    result_cards: list[dict[str, str]] | None = None,
    is_error: bool = False,
    multi_stage: str = "base",
    source_job_id: str = "",
    source_filename: str = "",
    resume_job_id: str = "",
    resume_config: dict[str, object] | None = None,
) -> bytes:
    tool = normalize_tool(tool)
    batch_single_hints_json = json.dumps(BATCH_SINGLE_FILE_HINTS, ensure_ascii=False)
    batch_competitor_aliases_json = json.dumps(
        BATCH_COMPETITOR_ALIASES, ensure_ascii=False
    )
    batch_single_input_ids_json = json.dumps(
        {
            "own_base": "ownBase",
            "orders": "orders",
            "activities": "activities",
            "statuses": "statuses",
            "manual_activity_prices": "manualActivityPrices",
        },
        ensure_ascii=False,
    )
    batch_business_input_ids_json = json.dumps(
        {
            brand: f"{key}Business"
            for brand, key in COMPETITOR_FIELDS.items()
        },
        ensure_ascii=False,
    )
    batch_single_labels_json = json.dumps(MULTI_SINGLE_UPLOADS, ensure_ascii=False)
    message_html = ""
    if message:
        cls = "notice error" if is_error else "notice"
        message_html = f'<div class="{cls}">{html.escape(message)}</div>'
    runtime_status_html = ""
    if tool == "multi":
        runtime_output_format = str(
            (resume_config or {}).get(
                "output_format", DEFAULT_MULTI_OUTPUT_FORMAT
            )
        )
        runtime_status_html = runtime_asset_status_html(runtime_output_format)

    cards = list(result_cards or [])
    if not cards and (save_url or download_url):
        cards = [{
            "label": "结果文件",
            "save_url": save_url,
            "download_url": download_url,
            "default_filename": default_filename or ("活动价测算结果.xlsx" if tool == "pricing" else "竞对数据匹配结果.xlsx"),
            "local_path": local_path,
            "save_button_text": "保存测算结果 Excel" if tool == "pricing" else "保存匹配结果 Excel",
        }]
    download_html = render_result_cards(tool, cards)

    if tool == "multi":
        multi_stage = multi_stage if multi_stage in {"base", "spu", "roles", "pricing"} else "base"
        title = "多竞对活动价工作台"
        intro = "上传一次数据即可自动执行“基础数据 → SPU 标签 → 商品组角色 → 多竞对活动价”并输出完整结果；分步入口保留用于复核和排错。"
        stage_nav = f"""
    <nav class="stageNav" aria-label="多竞对计算步骤">
      <a class="stageStep {"active" if multi_stage == "base" else ""}" href="/?tool=multi&stage=base"><span>01</span>基础数据</a>
      <a class="stageStep {"active" if multi_stage == "spu" else ""}" href="/?tool=multi&stage=spu"><span>02</span>SPU 标签</a>
      <a class="stageStep {"active" if multi_stage == "roles" else ""}" href="/?tool=multi&stage=roles"><span>03</span>商品组角色</a>
      <a class="stageStep {"active" if multi_stage == "pricing" else ""}" href="/?tool=multi&stage=pricing"><span>04</span>多竞对活动价</a>
    </nav>
        """
        if multi_stage == "base":
            resume_config = resume_config or {}
            competitor_cards = render_competitor_upload_cards(resume_config)
            own_brand = str(resume_config.get("own_brand", "")).strip()
            own_brand_status = (
                f"已从订单表D列读取：{own_brand}"
                if own_brand
                else "上传后从订单表D列自动读取"
            )
            city = str(resume_config.get("city", "")).strip()
            city_status = f"已从订单表读取：{city}" if city else "上传后自动读取"
            output_format = str(
                resume_config.get("output_format", DEFAULT_MULTI_OUTPUT_FORMAT)
            )
            fmcg_net_margin_floor_mode = normalize_fmcg_net_margin_floor_mode(
                resume_config.get(
                    "fmcg_net_margin_floor_mode",
                    DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
                )
            )

            def selected(value: str, expected: str) -> str:
                return " selected" if value == expected else ""

            def checked(value: str, expected: str) -> str:
                return " checked" if value == expected else ""

            def upload_input(
                *,
                input_id: str,
                name: str,
                css_class: str = "",
                required: bool = False,
            ) -> str:
                path_value = resume_config.get(name, "")
                retained = has_retained_file(path_value)
                required_attr = " required" if required and not retained else ""
                class_attr = f' class="{css_class}"' if css_class else ""
                return (
                    f'<input id="{input_id}"{class_attr} name="{name}" type="file" '
                    f'accept=".xlsx" data-retained="{str(retained).lower()}"{required_attr}>'
                    f'{retained_file_note(path_value, input_id=input_id, clear_name=f"clear_{name}")}'
                )

            resume_notice = ""
            if resume_job_id:
                resume_notice = (
                    '<div class="sourceReady draftReady reuseNotice"><strong>当前正在沿用上一轮已保留附件</strong>'
                    '<span>未重新选择的项目不是这次新上传文件，而是继续使用上一轮保留附件；重新上传只替换对应项。系统会自动清理 14 天前且不在运行中的旧任务附件。</span></div>'
                )
            builtin_inputs_html = (
                internal_input_card("searchwords_workbook")
                + internal_input_card("category_map")
                + internal_input_card("beijing_activity_prices")
            )
            form_html = f"""
    {stage_nav}
    <form id="multiForm" method="post" action="/run-multi" enctype="multipart/form-data">
      <input name="resume_job" type="hidden" value="{html.escape(resume_job_id)}">
      {resume_notice}
      <section class="setupPanel focusPanel">
        <div class="sectionEyebrow">快捷入口 / 整个文件夹</div>
        <h2>一次选择我方与竞对数据文件夹</h2>
        <p class="sectionIntro">系统会按文件名自动识别我方基准、品类关联订单、活动商品、上下架状态，以及五个竞对品牌的本次商圈商品池。</p>
        <div class="field">
          <label for="batchFolderFiles">选择门店数据文件夹（可选）</label>
          <input id="batchFolderFiles" name="{BATCH_UPLOAD_FIELD}" type="file" accept=".xlsx" multiple webkitdirectory directory>
          <small>选择后会立即显示识别结果，并把成功匹配的文件自动填入下方对应入口；运行数据包中的竞对基准表会自动忽略。</small>
        </div>
        <div id="batchMatchPanel" class="batchMatchPanel" hidden>
          <div class="batchMatchHeading">
            <strong id="batchMatchTitle">正在识别文件</strong>
            <span id="batchMatchCount"></span>
          </div>
          <div id="batchMatchRows" class="batchMatchRows"></div>
          <div id="batchIgnoredFiles" class="batchIgnoredFiles" hidden></div>
        </div>
      </section>
      <section class="setupPanel">
        <div class="sectionEyebrow">01 / 门店口径</div>
        <h2>先确定测算门店</h2>
        <div class="formGrid two">
          <div class="field slim">
            <label>我方品牌</label>
            <div class="autoReadCard">
              <strong>{html.escape(own_brand_status)}</strong>
              <span>系统读取品类关联订单物理D列：小仓生活乐心宜=乐心宜，小仓生活=小仓生活。</span>
            </div>
          </div>
          <div class="field slim">
            <label>城市</label>
            <div class="autoReadCard">
              <strong>{html.escape(city_status)}</strong>
              <span>系统优先读取“品类关联订单”的城市字段，旧版文件兼容A列；一次任务只能包含一个城市。</span>
            </div>
          </div>
        </div>
        <div class="feeHint">
          <strong>综合费率口径</strong>
          <span>北京上限 12.6 元；其他城市上限 11.4 元。提交后按订单表城市自动应用。</span>
        </div>
      </section>

      <section class="setupPanel">
        <div class="sectionEyebrow">02 / 我方商品池</div>
        <h2>上传我方数据</h2>
        <div class="formGrid two">
          <div class="field">
            <label for="ownBase">我方商品基准值</label>
            {upload_input(input_id="ownBase", name="own_base", css_class="requiredMultiInput")}
            <small>读取商品池、商品组、SPU、售价、进价和营销多规格标记。</small>
          </div>
          <div class="field">
            <label for="orders">品类关联订单</label>
            {upload_input(input_id="orders", name="orders", css_class="requiredMultiInput")}
            <small>城市、门店名称、品牌分别按品类订单物理A/C/D列识别，并按商品编码汇总商品数量、交易额和商品商家补贴。</small>
          </div>
          <div class="field">
            <label for="activities">活动商品列表</label>
            {upload_input(input_id="activities", name="activities", css_class="requiredMultiInput")}
            <small>必须包含C列“商品编码”和M列“促销价”；同商品多个进行中活动时，按最新开始时间取活动价。</small>
          </div>
          <div class="field">
            <label for="statuses">本店上下线状态</label>
            {upload_input(input_id="statuses", name="statuses", css_class="requiredMultiInput")}
            <small>本店未命中的商品按下线处理。</small>
          </div>
          <div class="field">
            <label for="manualActivityPrices">手动活动价（可选）</label>
            {upload_input(input_id="manualActivityPrices", name="manual_activity_prices")}
            <small>需包含“我方商品编码/商品编码”和“手动活动价/活动价/促销价”。命中后最终活动价优先采用手动价，空白商品仍采用系统价。</small>
          </div>
        </div>
      </section>

      <section class="setupPanel">
        <div class="sectionEyebrow">03 / 生产运行数据包</div>
        <h2>固定底表由运行数据包提供，无需重复上传</h2>
        <div class="builtinInputGrid">
          {builtin_inputs_html}
        </div>
        <small>后续更新请领取新版完整运行数据包，不要自行拼接或替换单个底表。</small>
      </section>

      <section class="setupPanel">
        <div class="sectionEyebrow">04 / 竞对商品池</div>
        <h2>基准策略由运行数据包提供，只上传本次商圈池</h2>
        <p class="sectionIntro">至少上传一个参与测算品牌的本次商圈商品池；历史基准文件、基准商品 SPU 预标缓存和无基准品牌的 UPC 匹配策略均由系统固定管理。严格命中直接继承，只有未命中或冲突商品才重新执行 SPU 判断。</p>
        <div class="competitorGrid">
          {competitor_cards}
        </div>
      </section>

      <section class="setupPanel">
        <div class="sectionEyebrow">05 / 输出版本</div>
        <h2>先选择交付格式，再开始计算</h2>
        <div class="formGrid two">
          <div class="field slim">
            <label>输出格式</label>
            <div class="choiceGrid" role="radiogroup" aria-label="输出格式">
              <label class="choiceOption">
                <input name="output_format" type="radio" value="durable_upload"{checked(output_format, "durable_upload")}>
                <span><strong>耐用上传版（默认）</strong><small>只输出上线耐用品的爆品和折扣 Sheet，可直接用于活动上传；不含快消和分析明细</small></span>
              </label>
              <label class="choiceOption">
                <input name="output_format" type="radio" value="detailed"{checked(output_format, "detailed")}>
                <span><strong>详细版</strong><small>保留三份正式 Excel 和完整审计信息</small></span>
              </label>
              <label class="choiceOption">
                <input name="output_format" type="radio" value="simplified"{checked(output_format, "simplified")}>
                <span><strong>简化版</strong><small>仅输出我方商品池的 47 个交付字段，含门店一二级标签、两项兜底触发标记、北京活动价、对标竞对编码和完整计算说明</small></span>
              </label>
            </div>
          </div>
          <div class="field slim">
            <label>净利率版本</label>
            <div class="choiceGrid" role="radiogroup" aria-label="净利率版本">
              <label class="choiceOption">
                <input name="fmcg_net_margin_floor_mode" type="radio" value="enabled"{checked(fmcg_net_margin_floor_mode, "enabled")}>
                <span><strong>兜底版</strong><small>快消、耐用分别按对应净利率矩阵终审</small></span>
              </label>
              <label class="choiceOption">
                <input name="fmcg_net_margin_floor_mode" type="radio" value="disabled"{checked(fmcg_net_margin_floor_mode, "disabled")}>
                <span><strong>不兜底版</strong><small>快消、耐用均跳过净利率矩阵</small></span>
              </label>
            </div>
          </div>
        </div>
        <div class="feeHint">
          <strong>两版共同口径</strong>
          <span>快消与耐用均按“严格低于3折才算爆品”筛选，“手动活动价非空优先，否则系统价”等规则在两个版本中保持一致。</span>
        </div>
      </section>

      <section class="submitBar">
        <div>
          <strong>推荐：一键生成完整结果</strong>
          <span>自动执行基础数据 → SPU 标签 → 商品组角色 → 多竞对活动价</span>
        </div>
        <div class="submitActions">
          <button id="multiSubmitButton" class="secondaryButton" type="submit">仅生成基础数据</button>
          <button id="multiAllSubmitButton" type="submit" formaction="/run-multi-all">一键生成完整结果</button>
        </div>
      </section>
    </form>
            """
            meta_html = """
    <div class="meta">
      默认可一键运行全部四段；“仅生成基础数据”保留给运营排查或分步复核使用。
      竞对商圈商品池会先按 sku_id 去重；有运行数据包基准时优先继承唯一映射，无历史基准的品牌按我方 UPC 唯一匹配。
    </div>
            """
        elif multi_stage == "spu":
            has_source = bool(source_job_id and source_filename)
            source_notice = (
                f'<div class="sourceReady"><strong>已接入上一步结果</strong><span>{html.escape(source_filename)}</span></div>'
                if has_source
                else ""
            )
            required_attr = "" if has_source else "required"
            form_html = f"""
    {stage_nav}
    <form id="multiSpuForm" method="post" action="/run-multi-spu" enctype="multipart/form-data">
      <input name="source_job" type="hidden" value="{html.escape(source_job_id)}">
      <input name="source_file" type="hidden" value="{html.escape(source_filename)}">
      <section class="setupPanel focusPanel">
        <div class="sectionEyebrow">02 / SPU 标签</div>
        <h2>生成我方与竞对统一 SPU 标签</h2>
        <p class="sectionIntro">
          我方以商品池中的正式 SPU 为准；商品关系只认 UPC 与已确认唯一编码。未严格匹配的竞对商品按名称和规格识别主商品对象，并结合同类目严格继承样本，在同三级类目的我方正式 SPU 池中智能选择最接近标签，不留待复核；语义归类不会生成商品匹配关系。耐用商品组角色以完整基准池固定结果为底座，门店按实际上线商品组数用“10%+1标准四舍五入”重算名额，先选基准引流，不足只从基准常规补位，禁止基准长尾补入引流。
        </p>
        {source_notice}
        <div class="field">
          <label for="spuSourceWorkbook">基础商品池与商品组 Excel</label>
          <input id="spuSourceWorkbook" name="source_workbook" type="file" accept=".xlsx" {required_attr}>
          <small>可直接使用上一步结果，也可单独上传已生成的多竞对基础数据 Excel。</small>
        </div>
        <div class="builtinInputGrid">
          {internal_input_card("searchwords_workbook")}
        </div>
        <div class="ruleChecklist">
          <span>完整执行我方 SPU prompt</span>
          <span>完整执行竞对 SPU prompt</span>
          <span>严格映射必须唯一</span>
          <span>候选池限定同三级类目</span>
          <span>严格样本带动近似商品统一 SPU</span>
          <span>禁止近似商品编码匹配</span>
          <span>未落实规则禁止进入下一步</span>
        </div>
      </section>
      <section class="submitBar">
        <div>
          <strong>第二段输出</strong>
          <span>原工作簿全部 sheet + SPU 标签字段 + 执行概览 + 质量检查清单</span>
        </div>
        <button id="multiSpuSubmitButton" type="submit">生成 SPU 标签结果</button>
      </section>
    </form>
            """
            meta_html = """
    <div class="meta">
      此步骤原样锁定四份正式 prompt；当前只完整执行我方和竞对 SPU 两份，商品组与活动价两份仅登记版本，不会提前执行或互相改写。
    </div>
            """
        elif multi_stage == "roles":
            has_source = bool(source_job_id and source_filename)
            source_notice = (
                f'<div class="sourceReady"><strong>已接入上一步结果</strong><span>{html.escape(source_filename)}</span></div>'
                if has_source
                else ""
            )
            required_attr = "" if has_source else "required"
            form_html = f"""
    {stage_nav}
    <form id="multiRolesForm" method="post" action="/run-multi-roles" enctype="multipart/form-data">
      <input name="source_job" type="hidden" value="{html.escape(source_job_id)}">
      <input name="source_file" type="hidden" value="{html.escape(source_filename)}">
      <section class="setupPanel focusPanel">
        <div class="sectionEyebrow">03 / SPU 商品组角色</div>
        <h2>完整计算引流、常规、长尾商品组</h2>
        <p class="sectionIntro">
          直接执行正式《SPU商品组标签prompt》全文。耐用SPU容量只在本店上线SPU池内按“我方+当前商圈全部竞对”总销量排名：Top100为高容量、101～600为中容量、其余为低容量。耐用SPU竞争类型从竞对品牌池选择销量Top1竞对，竞对领先和我方领先两个方向各取销量差Top10%（向上取整）为强领先，其余为弱领先。固定角色由59店样本一次性写入系统：高/中容量引流10%、常规20%，低容量无引流、常规30%；门店再按上线商品组数用相同配额动态落位。
        </p>
        {source_notice}
        <div class="formGrid two">
          <div class="field">
            <label for="rolesSourceWorkbook">完整 SPU 标签 Excel</label>
            <input id="rolesSourceWorkbook" name="source_workbook" type="file" accept=".xlsx" {required_attr}>
            <small>可直接使用第 2 步结果，也可单独上传包含我方与竞对正式 SPU 的 Excel。</small>
          </div>
          <div class="field">
            <label for="rolesTargetBrand">本次测算品牌</label>
            <select id="rolesTargetBrand" name="target_brand">
              <option value="小仓生活">小仓生活</option>
              <option value="乐心宜">乐心宜</option>
            </select>
            <small>营销多规格商品按对应品牌中台出现次数筛选，其他来源商品全部保留。</small>
          </div>
        </div>
        <div class="ruleChecklist">
          <span>完整执行最新商品组 Prompt 全文</span>
          <span>容量、竞争态势、净利率三标签</span>
          <span>耐用容量=我方+全部竞对SPU总销量，交易额不参与</span>
          <span>耐用Top100高容量、101～600中容量、其余低容量</span>
          <span>耐用SPU的Top1竞对只从竞对品牌池选择</span>
          <span>耐用两个领先方向均按Top10%向上取整强领先名额</span>
          <span>销量相同归竞对领先，耐用SPU总体不设焦灼</span>
          <span>高/中容量固定引流=ceil(全部商品组10%)，固定常规=ceil(全部商品组20%)</span>
          <span>低容量固定无引流，固定常规=floor(全部商品组30%)</span>
          <span>引流先按匹配竞对引流销量，再按匹配全部竞对销量补位</span>
          <span>常规剔除引流后按匹配全部竞对销量选择</span>
          <span>下线商品组不参与匹配</span>
          <span>门店按上线商品组数重算10%/20%/30%名额并动态补位</span>
          <span>低容量SPU不设置引流组</span>
          <span>所有过程写入统一角色表</span>
        </div>
      </section>
      <section class="submitBar">
        <div>
          <strong>第三段输出</strong>
          <span>原工作簿全部 sheet + 商品组角色 + 完整市场匹配过程 + 逐条规则审计</span>
        </div>
        <button id="multiRolesSubmitButton" type="submit">生成商品组角色结果</button>
      </section>
    </form>
            """
            meta_html = """
    <div class="meta">
      本阶段读取正式商品组 Prompt 原文，不使用摘要版。耐用固定角色由59店样本一次性固化：高/中容量引流10%、常规20%，低容量无引流、常规30%；排序只使用UPC/唯一编码严格匹配得到的竞对销量。门店只在上线商品组内按相同配额落位，固定引流不足时从其余上线组按匹配全部竞对销量补位。活动价直接使用门店最终角色。
    </div>
            """
        else:
            has_source = bool(source_job_id and source_filename)
            source_notice = (
                f'<div class="sourceReady"><strong>已接入上一步结果</strong><span>{html.escape(source_filename)}</span></div>'
                if has_source
                else ""
            )
            required_attr = "" if has_source else "required"
            form_html = f"""
    {stage_nav}
    <form id="multiPricingForm" method="post" action="/run-multi-pricing" enctype="multipart/form-data">
      <input name="source_job" type="hidden" value="{html.escape(source_job_id)}">
      <input name="source_file" type="hidden" value="{html.escape(source_filename)}">
      <section class="setupPanel focusPanel">
        <div class="sectionEyebrow">04 / 多竞对活动价</div>
        <h2>完整计算全部 SPU、商品组和 SKU 活动价</h2>
        <p class="sectionIntro">
          直接执行正式《多竞对模式商品组活动价prompt》全文。活动价阶段只读取已经确认的 SPU 与商品组角色，不会反向改写前两步结果。
        </p>
        {source_notice}
        <div class="formGrid three">
          <div class="field">
            <label for="pricingSourceWorkbook">完整商品组角色 Excel</label>
            <input id="pricingSourceWorkbook" name="source_workbook" type="file" accept=".xlsx" {required_attr}>
            <small>可直接使用第 3 步结果，也可单独上传包含统一角色过程表的 Excel。</small>
          </div>
          <div class="field slim">
            <label for="pricingTargetBrand">本次测算品牌</label>
            <select id="pricingTargetBrand" name="target_brand">
              <option value="小仓生活">小仓生活</option>
              <option value="乐心宜">乐心宜</option>
            </select>
            <small>营销多规格商品只计算对应品牌商品池。</small>
          </div>
          <div class="field slim">
            <label>城市</label>
            <div class="autoReadCard">
              <strong>从完整商品组角色 Excel 自动继承</strong>
              <span>无需手动选择；系统会校验文件中的“城市”列只有一个有效值。</span>
            </div>
          </div>
        </div>
        <div class="formGrid two">
          <div class="field">
            <label for="pricingManualActivityPrices">手动活动价（可选）</label>
            <input id="pricingManualActivityPrices" name="manual_activity_prices" type="file" accept=".xlsx">
            <small>按商品编码覆盖最终采用价；留空时全部使用系统活动价。</small>
          </div>
          <div class="field slim">
            <label>输出格式</label>
            <div class="choiceGrid" role="radiogroup" aria-label="输出格式">
              <label class="choiceOption">
                <input name="output_format" type="radio" value="durable_upload" checked>
                <span><strong>耐用上传版（默认）</strong><small>只输出上线耐用品的爆品和折扣 Sheet</small></span>
              </label>
              <label class="choiceOption">
                <input name="output_format" type="radio" value="detailed">
                <span><strong>详细版</strong><small>保留完整结果和审计信息</small></span>
              </label>
              <label class="choiceOption">
                <input name="output_format" type="radio" value="simplified">
                <span><strong>简化版</strong><small>仅输出我方商品池的交付字段</small></span>
              </label>
            </div>
          </div>
        </div>
        <div class="field slim">
          <label>净利率版本</label>
          <div class="choiceGrid" role="radiogroup" aria-label="净利率版本">
            <label class="choiceOption">
              <input name="fmcg_net_margin_floor_mode" type="radio" value="enabled" checked>
              <span><strong>兜底版</strong><small>快消、耐用分别执行对应净利率矩阵</small></span>
            </label>
            <label class="choiceOption">
              <input name="fmcg_net_margin_floor_mode" type="radio" value="disabled">
              <span><strong>不兜底版</strong><small>快消、耐用均跳过净利率矩阵</small></span>
            </label>
          </div>
        </div>
        <div class="ruleChecklist">
          <span>四份正式 Prompt 全文原样锁定</span>
          <span>七种商品组结构逐 SKU 唯一归类</span>
          <span>竞对匹配只保留UPC和唯一编码严格映射</span>
          <span>竞对售价固定读取J列原价，竞对活动价固定读取L列活动价</span>
          <span>多个严格竞对候选先按竞对商品组归集，组内有效SKU销量去重求和一次</span>
          <span>主竞对选择商品组总销量最高者，禁止按单个SKU销量选择</span>
          <span>多规格竞对组把同一组总销量传入各规格，后续禁止再次求和</span>
          <span>耐用SPU总体按两个领先方向各自Top10%划分四类，不设焦灼</span>
          <span>SPUTop1竞对仅从竞对品牌池按销量选择，销量相同归竞对领先</span>
          <span>耐用严格匹配以我方商品组为唯一相对竞争排名单位，多规格先汇总我方与主竞对商品组销量</span>
          <span>竞对领先商品组执行天津之眼两阶段筛选：全池Top10%且销量倍数不低于2.6为强领先</span>
          <span>移除强领先后，剩余池Top20%且销量倍数不低于1.6为弱领先，其余统一为竞对焦灼</span>
          <span>我方领先商品组池前20%为我方强领先，其余为我方弱领先；各切点按商品组数向上取整</span>
          <span>同一我方商品组内全部SKU继承同一五类标签、组级销量、总体排名、阶段排名和销量倍数</span>
          <span>竞对强弱领先与我方强弱领先复用单竞对类型1、3、4、5原分支；竞对焦灼固定按竞对活动价×0.97</span>
          <span>输出实际采用竞对编码和逐 SKU 完整计算说明</span>
          <span>详细版追加五品牌逐一严格匹配价格销量及最终竞对字段</span>
          <span>耐用固定角色高/中容量按10%引流、20%常规，低容量按30%常规</span>
          <span>门店仅在上线商品组内重算同配额并按严格匹配竞对销量动态补位</span>
          <span>商品池按类目、SPU、引流/常规/长尾及多SKU商品组统一排序</span>
          <span>每次运行可选择净利率兜底版或不兜底版</span>
          <span>耐用匹配SKU不读取SPU容量矩阵；由商品组天津之眼五类标签决定基础活动价分支</span>
          <span>耐用未匹配SKU才读取SPU容量矩阵，并统一以订单表计算的我方原活动价为基准</span>
          <span>北京活动价仅作输出审计；我方原活动价无效时保留当前活动价并留痕</span>
          <span>耐用门店最终商品组角色用于未匹配容量矩阵及统一净利率矩阵</span>
          <span>耐用净利率兜底只读取SPU容量、SPU商品组角色和7个售价带</span>
          <span>耐用门店一级、二级标签仅兼容输出，不参与定价或净利率兜底</span>
          <span>详细版和简化版我方商品池逐SKU输出“是否净利率兜底”和“是否补贴率兜底”</span>
          <span>详细版和简化版我方商品池逐SKU输出门店一级标签和门店二级标签</span>
          <span>活动价规则说明按判断层级逐行编号并在Excel内自动换行</span>
          <span>耐用容量只在本店上线SPU池内排名，汇总我方及当前商圈全部竞对的全样本总销量；交易额不参与</span>
          <span>匹配SKU基础价=单竞对类型1、3、4、5原始基础活动价动作结果</span>
          <span>未匹配SKU按矩阵使用a～f档；h档直接采用我方原活动价（售价-R/O）</span>
          <span>未匹配容量矩阵覆盖三种SPU容量、四种SPU竞争类型与三种门店角色</span>
          <span>已匹配快消继续采用单竞对最终活动价2；耐用复用单竞对原始基础动作后统一执行现行兜底</span>
          <span>每店自然爆品最多90个；仅保留正常定价后已低于3折的上线、高/中容量、售价不高于3元的SPU引流或常规商品组，不足90个不补位</span>
          <span>仅活动价低于3折才算爆品，正好3折不算</span>
          <span>未入选原爆品统一回收到不低于3折</span>
          <span>历史固定0.01元业务价已由0.5×竞对活动价替代，0.01元只作为全局价格下限</span>
          <span>竞对补贴率仅作展示，不参与反推或最低补贴率保护</span>
          <span>近似商品组、同角色和售价接近补位均不参与活动价</span>
          <span>UPC/唯一编码严格命中后，售价差只作审计，不否决匹配</span>
          <span>模型结果可增加或回撤补贴；禁止使用历史活动价锁住模型结果</span>
          <span>上传Sheet只含本店上线商品并置于最前：先耐用爆品/折扣，再快消爆品/折扣，最后其余Sheet</span>
          <span>默认输出耐用上传版，只保留上线耐用品的爆品和折扣Sheet，不含快消和分析明细</span>
          <span>一级、三级、SPU 全部重新汇总</span>
          <span>规则失败禁止标记为正式结果</span>
        </div>
        <div class="matrixCard">
          <div class="matrixHeading">
            <div>
              <strong>耐用天津之眼两阶段相对竞争 + 单竞对1/3/4/5复用</strong>
              <span>匹配SKU按商品组两阶段排名及销量倍数选择分支；未匹配SKU读取SPU容量 × SPU竞争类型 × 门店角色矩阵</span>
            </div>
            <small>匹配SKU不读取SPU矩阵系数；竞对焦灼固定按竞对活动价的97%计算，未匹配SKU统一以订单表计算的我方原活动价为基准。</small>
          </div>
          <div class="matrixScroll">
            <table class="ruleMatrix">
              <thead>
                <tr><th>我方售价</th><th>a</th><th>b</th><th>c</th><th>d</th><th>e</th><th>f</th><th>g</th><th>h</th></tr>
              </thead>
              <tbody>
                <tr><td>0～3元</td><td>0.50</td><td>0.60</td><td>0.70</td><td>0.80</td><td>0.85</td><td>0.90</td><td rowspan="7">参考活动价-0.01元</td><td rowspan="7">我方原活动价（售价-R/O）</td></tr>
                <tr><td>3～5元</td><td>0.70</td><td>0.80</td><td>0.88</td><td>0.90</td><td>0.92</td><td>0.95</td></tr>
                <tr><td>5～10元</td><td>0.90</td><td>0.90</td><td>0.90</td><td>0.92</td><td>0.95</td><td>0.97</td></tr>
                <tr><td>10～20元</td><td>0.90</td><td>0.90</td><td>0.90</td><td>0.92</td><td>0.95</td><td>0.97</td></tr>
                <tr><td>20～30元</td><td>0.90</td><td>0.90</td><td>0.90</td><td>0.92</td><td>0.95</td><td>0.97</td></tr>
                <tr><td>30～50元</td><td>0.92</td><td>0.92</td><td>0.92</td><td>0.95</td><td>0.95</td><td>0.97</td></tr>
                <tr><td>50元以上</td><td>0.95</td><td>0.95</td><td>0.95</td><td>0.97</td><td>0.97</td><td>0.97</td></tr>
              </tbody>
            </table>
          </div>
          <div class="matrixScroll">
            <table class="ruleMatrix">
              <thead>
                <tr><th>SPU容量</th><th>SPU竞争类型</th><th>引流组</th><th>常规组</th><th>长尾组</th></tr>
              </thead>
              <tbody>
                <tr><td rowspan="4">高容量</td><td>竞对强领先</td><td>a</td><td>b</td><td>f</td></tr>
                <tr><td>竞对弱领先</td><td>b</td><td>c</td><td>f</td></tr>
                <tr><td>我方弱领先</td><td>h</td><td>h</td><td>h</td></tr>
                <tr><td>我方强领先</td><td>h</td><td>h</td><td>h</td></tr>
                <tr><td rowspan="4">中容量</td><td>竞对强领先</td><td>b</td><td>c</td><td>f</td></tr>
                <tr><td>竞对弱领先</td><td>c</td><td>d</td><td>f</td></tr>
                <tr><td>我方弱领先</td><td>h</td><td>h</td><td>h</td></tr>
                <tr><td>我方强领先</td><td>h</td><td>h</td><td>h</td></tr>
                <tr><td rowspan="4">低容量</td><td>竞对强领先</td><td>c</td><td>d</td><td>f</td></tr>
                <tr><td>竞对弱领先</td><td>d</td><td>e</td><td>f</td></tr>
                <tr><td>我方弱领先</td><td>h</td><td>h</td><td>h</td></tr>
                <tr><td>我方强领先</td><td>h</td><td>h</td><td>h</td></tr>
              </tbody>
            </table>
          </div>
          <div class="matrixFoot">
            <span>匹配SKU：选择严格匹配商品组总销量最高竞对，执行单竞对类型1、3、4、5原始基础活动价动作</span>
            <span>未匹配SKU：a～f档按我方原活动价 × 矩阵系数；h档直接采用我方原活动价</span>
            <span>统一终审：基础活动价 → 容量角色7售价带净利率底线 → 耐用长尾20%上限 → 售价封顶 → 0.01元下限 → 自然爆品最多90个后处理</span>
            <span>模型结果可增加或回撤补贴，历史活动价不锁定模型结果</span>
          </div>
        </div>
        <div class="outputContract">
          <strong>59 店标准分析输出</strong>
          <span><b>我方基准spu：</b>SPU名称、SPU销量排名、固定商品组角色、商品组编码、是否多规格、商品组内SKU数、59个门店上架次数，并按引流、常规、长尾及角色内优先级排序。</span>
          <span><b>门店耐用补贴率：</b>门店总耐用、匹配/未匹配，以及竞对强领先、竞对弱领先、我方弱领先、我方强领先分层补贴率。</span>
        </div>
      </section>
      <section class="submitBar">
        <div>
          <strong>第四段输出</strong>
          <span>默认输出耐用上传版，仅含上线耐用爆品/折扣Sheet；也可选择详细版或47列我方商品池简化版</span>
        </div>
        <button id="multiPricingSubmitButton" type="submit">生成多竞对活动价</button>
      </section>
    </form>
            """
            meta_html = """
    <div class="meta">
      当前规则版本：{rule_version}。默认输出“耐用上传版”。耐用SPU容量按本店上线SPU的我方+全部竞对总销量排名，Top100高容量、101至600中容量、其余低容量；SPU总体竞争类型从竞对品牌池选销量Top1竞对，竞对领先和我方领先两个方向各取销量差Top10%（向上取整）为强领先。固定角色由59店样本一次性固化：高/中容量引流10%、常规20%，低容量无引流、常规30%；门店只在上线商品组内重算配额并按严格匹配竞对销量补位。严格匹配只保留UPC和唯一编码；多个候选先按竞对商品组归集，组内原始SKU销量去重求和一次，选择商品组总销量最高者。耐用严格匹配以我方商品组为唯一相对竞争排名单位，执行天津之眼两阶段筛选：竞对领先池第一阶段取全池Top10%候选且销量倍数不低于2.6者为竞对强领先；移除强领先后，第二阶段取剩余池Top20%候选且销量倍数不低于1.6者为竞对弱领先；其余竞对领先组统一为竞对焦灼。我方领先池Top20%为我方强领先，其余为我方弱领先。同组全部SKU继承五类标签、组级销量、阶段排名及销量倍数。竞对强/弱领先与我方强/弱领先复用单竞对类型1、3、4、5对应分支；竞对焦灼固定执行竞对活动价×0.97；匹配SKU不读取SPU容量矩阵。未匹配SKU才读取容量矩阵，统一以品类订单表计算的我方原活动价为基准：a至f档乘对应矩阵系数，h档直接采用原活动价；北京活动价只作输出审计。之后依次执行新版SPU容量×SPU商品组角色×7售价带净利率底线、耐用长尾20%上限、售价封顶、0.01元下限和自然爆品上限90个后处理；爆品仅从正常定价后已经严格低于3折，且上线、售价不高于3元、高/中容量的SPU引流商品组或SPU常规商品组中选择，按高容量四类再中容量四类排序。自然候选不足90个时按实际数量输出，禁止额外降价补足。门店一级、二级标签不参与耐用定价或兜底。
    </div>
            """.format(rule_version=html.escape(RULE_VERSION))
    else:
        title = "门店经营全流程测算工具"
        intro = "上传历史竞对匹配数据、当前同商圈竞对原始数据、门店基准值，以及我方活动价和经营数据原始表；系统会先更新输入项3，再完成全流程测算，输出测算结果和活动表。"
        form_html = """
    <form id="pipelineForm" method="post" action="/run-pipeline" enctype="multipart/form-data">
      <div class="field">
        <label for="pipelineInput1File">输入项1：历史竞对匹配数据</label>
        <input id="pipelineInput1File" name="input1_file" type="file" accept=".xlsx" required>
      </div>
      <div class="field">
        <label for="pipelineInput2File">输入项2：同商圈竞对门店原始数据</label>
        <input id="pipelineInput2File" name="input2_file" type="file" accept=".xlsx" required>
      </div>
      <div class="field">
        <label for="pipelineInput3File">输入项3：门店基准值（含商品编码与 SPUID）</label>
        <input id="pipelineInput3File" name="input3_file" type="file" accept=".xlsx" required>
      </div>
      <div class="field">
        <label for="pipelineInput4File">输入项4：我方活动价更新表</label>
        <input id="pipelineInput4File" name="input4_file" type="file" accept=".xlsx" required>
      </div>
      <div class="field">
        <label for="pipelineInput5File">输入项5：我方交易额/销量/订单量更新表</label>
        <input id="pipelineInput5File" name="input5_file" type="file" accept=".xlsx" required>
      </div>
      <div class="field">
        <label for="pipelineInput6Codes">输入项6：手动覆盖商品编码</label>
        <input id="pipelineInput6Codes" name="input6_file" type="file" accept=".xlsx">
      </div>
      <button id="pipelineSubmitButton" type="submit">开始全流程测算</button>
    </form>
        """
        meta_html = """
    <div class="meta">
      输出分为两个 Excel：一个是原测算结果表，一个是活动表。活动表输出商品编码、最终活动价2、我方售价、我方进价、新补贴率（系统价）、单品补贴金额（系统价）、新净利率（系统价）、活动类型、是否手动覆盖、手动覆盖类型、手动覆盖活动价，方便直接做覆盖动作。
    </div>
    <div class="ruleBox">
      <strong>当前规则版本：{rule_version}</strong>
      当前页面执行完整流程：模块1 竞对数据匹配 + 模块2/模块3 活动价测算。<br>
      竞对匹配只保留UPC严格匹配和唯一编码严格映射；近似商品组、同名同规格、文本语义、同角色及售价接近补位全部取消。当前我方SKU未严格命中时按未匹配处理。<br>
      竞对商圈数据及竞对基础数据均固定读取J列“原价”作为竞对售价、L列“活动价”作为竞对活动价；不得用I列现价、K列商品预估价或M列到手价替代，列位不符时直接提示修正文件。<br>
      UPC或唯一编码严格命中后，售价差异只作审计，不再执行单竞对的疑似非同品二次否决；即使竞对售价/我方售价超出0.8～1.2且绝对价差大于1元，仍按有效竞对进入类型1、3、4、5计算。<br>
      同一我方SKU命中多个严格竞对时，先按竞对商品组归集候选。每个商品组的总销量只对组内有效原始SKU销量去重求和一次，再选择商品组总销量最高者；不得按单个SKU销量选主竞对，也不得把多规格行上重复存储的组总销量再次相加。总销量相同再按商品组交易额、UPC证据优先、代表SKU销量及稳定编码顺序决胜。<br>
      详细版“我方商品”末尾固定追加乐购达、犀牛、满佳喜、松鼠、小柴购五个品牌各自的严格匹配sku_id、售价、活动价和销量；同品牌多个候选也先按竞对商品组总销量选择，无严格匹配时留空。并追加商品组市场第一销量品牌、最终匹配竞对品牌及价格销量、我方竞对一致活动价和我方系统价。<br>
      大类=快消且严格匹配有效竞对SKU时，继续按类型1、3、4、5完整复用单竞对引擎及其最终活动价2，不再由快消旧规则覆盖。<br>
      耐用执行“天津之眼两阶段相对竞争 + 单竞对1/3/4/5复用”：多规格我方商品先汇总组内销量；竞对候选按商品组归集并对原始SKU销量去重求和一次，选择总销量最高的竞对商品组。我方商品组是唯一排名单位。竞对领先池第一阶段取全池前10%候选且销量倍数不低于2.6者为SKU竞对强领先；移除强领先后，第二阶段取剩余池前20%候选且销量倍数不低于1.6者为SKU竞对弱领先；其余为SKU竞对焦灼。我方领先池前20%为SKU我方强领先，其余为SKU我方弱领先。所有切点按商品组数向上取整，同一我方商品组内全部SKU继承同一标签、组级销量、总体排名、阶段排名、阶段池规模和销量倍数。竞对强/弱领先与我方强/弱领先复用单竞对类型1、3、4、5对应分支，竞对焦灼固定按最终匹配竞对活动价×0.97计算。匹配SKU不读取SPU容量矩阵。未匹配SKU才读取三种SPU容量×四种SPU竞争类型×三种门店最终商品组角色矩阵，并统一以订单表计算的我方原活动价为基准。a至f档为我方原活动价乘矩阵系数，h档直接采用我方原活动价；北京活动价仅作输出审计。我方原活动价无效时保留当前活动价并留痕。<br>
      SPU容量按大类独立计算，且只覆盖我方本店上线SPU。耐用汇总我方及当前商圈全部竞对的SPU总销量，仅按市场全样本总销量降序排名；同销量只按SPU名称升序，交易额不参与容量计算或并列决胜。前100为高容量、101至600为中容量、其余为低容量；不得只取Top3。快消继续使用已确认的独立口径。<br>
      耐用SPU总体竞争类型先从竞对品牌池选择销量Top1竞对，明确排除我方；销量相同按竞对SPU交易额和品牌名称决胜。Top1竞对销量减我方销量大于等于0进入竞对领先池，否则进入我方领先池；两池分别按领先销量、SPU全样本交易额和SPU名称排序，各池SPU数量的前10%向上取整为强领先，其余为弱领先。耐用总体只输出四类且不设焦灼；该标签用于未匹配矩阵和分析，不得替代严格匹配商品组的天津之眼五类。<br>
      耐用严格匹配天津之眼五类只在本店上线、参与定价且已选出最终UPC/唯一编码竞对的我方商品组池内一次性计算：竞对商品组总销量减我方商品组总销量大于等于0进入竞对领先池，按组级差值降序；第一阶段取全池前10%候选且销量倍数不低于2.6者为SKU竞对强领先；移除强领先后，第二阶段取剩余池前20%候选且销量倍数不低于1.6者为SKU竞对弱领先；其余为SKU竞对焦灼。我方商品组总销量大于竞对商品组总销量时进入我方领先池，前20%为SKU我方强领先、其余为SKU我方弱领先。所有切点按商品组数向上取整，不按SPU、商品组角色或竞对品牌拆池；组内全部SKU继承同一结果。<br>
      固定耐用商品组角色由59店样本一次性写入系统：高/中容量引流名额为全部商品组10%向上取整，常规20%向上取整；低容量无引流，常规30%向下取整。引流优先按匹配竞对引流组销量，再按匹配全部竞对销量；常规按匹配全部竞对销量。<br>
      具体门店只在上线商品组内重算相同配额：先选上线固定引流，超额按固定优先级截断，不足从其余上线商品组按匹配全部竞对销量补位；常规剔除门店引流后按同一销量选择。门店最终商品组角色用于未匹配容量矩阵和容量角色净利率矩阵；门店一级、二级标签仅作兼容输出，不参与耐用计算。<br>
      a至f七档售价系数依次为：0～3元0.50/0.60/0.70/0.80/0.85/0.90；3～5元0.70/0.80/0.88/0.90/0.92/0.95；5～10元0.90/0.90/0.90/0.92/0.95/0.97；10～20元与20～30元同上；30～50元0.92/0.92/0.92/0.95/0.95/0.97；50元以上0.95/0.95/0.95/0.97/0.97/0.97。g档固定为参考活动价减0.01元；订单表先计算单品补贴额=R列商品商家补贴÷O列商品原价金额，再计算我方原活动价=我方售价-单品补贴额，h档直接采用该我方原活动价。<br>
      耐用净利率兜底唯一按SPU容量×SPU商品组角色×7个售价带矩阵执行；售价带依次为0～3、3～5、5～10、10～20、20～30、30～50、50元以上。高容量引流=-80%/-50%/-30%/-25%/-25%/-20%/0%，高容量常规=-60%/-40%/-20%/-15%/-15%/-10%/0%，高容量长尾全为0%；中容量引流=-60%/-40%/-20%/-15%/-15%/-10%/0%，中容量常规=-50%/-30%/-10%/-5%/-5%/0%/0%，中容量长尾全为0%；低容量引流全为0%，低容量常规=0%/0%/3%/3%/3%/3%/3%，低容量长尾=0%/3%/5%/5%/5%/5%/5%。历史门店一二级标签净利率矩阵全部停用。<br>
      耐用SPU长尾商品组补贴率最高20%，对应系统活动价不得低于我方售价的80%；本次调整只作用于大类=耐用，快消既有上限不变。<br>
      天津之眼五类既保留为输出审计字段，也参与匹配SKU基础价：竞对强领先固定使用强领先重度系数；竞对弱领先按售价0～3元、3～5元、5元以上分别使用0.60、0.85、0.95；竞对焦灼固定执行竞对活动价×0.97；我方强/弱领先复用对应单竞对分支。标签确定后不再按实际销量差是否达到50、20或10二次分档；SPU容量、SPU竞争类型和商品组角色只参与后续统一净利率兜底。<br>
      每店最多90个耐用爆品。候选必须是正常活动价逻辑及全部兜底执行后已经严格低于3折的商品，同时只允许上线、售价不高于3元、高/中容量的SPU引流商品组或SPU常规商品组；多规格只允许锚定品且同商品组最多1个。长尾组和低容量SPU均不参与。优先级固定为高容量的我方强领先、我方弱领先、竞对强领先、竞对弱领先，再到中容量的同一四档顺序。候选不足90个时按实际数量输出，禁止额外降价硬凑；超过90个或不合格的原爆品回收到不低于3折。<br>
      模型结果双向直落：需要增加补贴时活动价下降，需要回撤补贴时活动价上升；任何历史活动价锁定模型结果都触发质量门禁失败。<br>
      匹配竞对的直接跟价、减价、乘系数、最大值和最小值动作均直接比较绝对金额；竞对补贴率只作展示审计，不反推我方活动价，也不作为保护值。<br>
      候选活动价低于0.01元时统一取全局价格下限0.01元。<br>
      七种类型中，第1/2/3/4/5/6/7类都已同步到执行逻辑；第5类已覆盖 5-A / 5-B / 5-C / 5-D。<br>
      多规格前置规则只用于分类完成后的执行层修正，只修正锚定品比价基础，不直接改变第4类和第5类的分类结果。<br>
      第5类已覆盖：5-A=同售价×同售价，5-B=同售价×异售价，5-C=异售价×同售价，5-D=异售价×异售价。<br>
      最终活动价2 = min(最终活动价, 我方售价)，调价结果和新口径经营测算均按最终活动价2计算。<br>
      详细版和简化版均新增相同的分类上传Sheet：候选池仅取“是否本店上线=是”的商品，下线、否、0、本店未命中、空白或不可识别状态全部排除；严格低于3折进入对应大类爆品，其余商品每4800条分页。上传Sheet统一置于文件最前，先排“爆品-耐用、折扣N-耐用”，再排“爆品-快消、折扣N-快消”，最后保留其余业务Sheet原有顺序。每个Sheet都完整复制相同的15列表头，仅填写商品编码、商家门店编码、最终活动价和每单限购1，其余字段留空；我方商品池仍保留全量商品用于审计。默认“耐用上传版”只保留上述耐用爆品和耐用折扣Sheet，不输出快消或其他Sheet。<br>
      原净利率 =（我方活动价 - 我方进价 - 单品综合费用）/ 我方售价；新净利率 =（最终活动价2 - 我方进价 - 单品综合费用）/ 我方售价。<br>
      北京单品综合费用 = min(我方售价 * 30%, 12.6元)；天津单品综合费用 = min(我方售价 * 30%, 11.2元)；其他城市单品综合费用 = min(我方售价 * 30%, 11.2元)。
    </div>
        """.format(rule_version=html.escape(RULE_VERSION))
    nav_html = f"""
    <nav class="toolSwitch">
      <a class="toolTab {"active" if tool == "single" else ""}" href="/?tool=single">单竞对模式</a>
      <a class="toolTab {"active" if tool == "multi" else ""}" href="/?tool=multi">多竞对模式</a>
      <a class="toolTab" href="/batch-queue">批量门店队列</a>
    </nav>
    """

    page = f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>门店经营测算工具</title>
  <style>
    :root {{
      color-scheme: light;
      --bg: #f3f1ea;
      --panel: rgba(255, 255, 252, 0.94);
      --text: #17322d;
      --muted: #65716d;
      --line: #d8ddd5;
      --primary: #007d68;
      --primary-dark: #005d4f;
      --accent: #f06b45;
      --accent-soft: #fff0e8;
      --error: #b42318;
      --ok-bg: #edf7f4;
      --err-bg: #fff1f0;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      min-height: 100vh;
      background:
        radial-gradient(circle at 8% 8%, rgba(0, 125, 104, 0.12), transparent 28rem),
        radial-gradient(circle at 92% 18%, rgba(240, 107, 69, 0.12), transparent 24rem),
        linear-gradient(145deg, #f5f2e9 0%, #edf4ef 48%, #f7eee8 100%);
      color: var(--text);
      font-family: "Avenir Next", "PingFang SC", "Microsoft YaHei", sans-serif;
    }}
    main {{
      width: min(1180px, calc(100vw - 32px));
      margin: 32px auto 72px;
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 28px;
      padding: clamp(24px, 4vw, 48px);
      box-shadow: 0 28px 80px rgba(23, 50, 45, 0.12);
      backdrop-filter: blur(18px);
    }}
    h1 {{
      margin: 0 0 8px;
      font-family: "Songti SC", "STSong", serif;
      font-size: clamp(30px, 4vw, 48px);
      line-height: 1.3;
      letter-spacing: -0.04em;
    }}
    h2 {{
      margin: 4px 0 18px;
      font-family: "Songti SC", "STSong", serif;
      font-size: 24px;
      letter-spacing: -0.02em;
    }}
    h3 {{
      display: inline;
      margin: 0;
      font-size: 18px;
    }}
    p {{
      margin: 0 0 24px;
      color: var(--muted);
      line-height: 1.7;
    }}
    form {{
      display: grid;
      gap: 22px;
    }}
    .field {{
      border: 1px dashed #afbbb5;
      border-radius: 16px;
      padding: 20px;
      background: rgba(255, 255, 255, 0.78);
    }}
    .field.slim {{
      padding: 14px;
      border-style: solid;
    }}
    .choiceGrid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 10px;
    }}
    .choiceOption {{
      position: relative;
      margin: 0;
      cursor: pointer;
    }}
    .choiceOption input {{
      position: absolute;
      width: 1px;
      height: 1px;
      opacity: 0;
      pointer-events: none;
    }}
    .choiceOption > span {{
      display: block;
      min-height: 82px;
      padding: 14px 16px;
      border: 1px solid var(--line);
      border-radius: 14px;
      background: #fff;
      color: var(--text);
      transition: border-color 160ms ease, background 160ms ease, box-shadow 160ms ease;
    }}
    .choiceOption strong {{
      display: block;
      margin-bottom: 5px;
      font-size: 16px;
    }}
    .choiceOption small {{
      margin: 0;
      font-weight: 500;
    }}
    .choiceOption input:checked + span {{
      border-color: var(--primary);
      background: #e8f5f0;
      color: var(--primary-dark);
      box-shadow: inset 0 -3px 0 var(--primary);
    }}
    .choiceOption input:focus-visible + span {{
      outline: 3px solid rgba(0, 125, 104, 0.2);
      outline-offset: 2px;
    }}
    label {{
      display: block;
      font-weight: 650;
      margin-bottom: 12px;
    }}
    input[type="file"], select {{
      width: 100%;
      padding: 12px;
      border: 1px solid var(--line);
      border-radius: 10px;
      background: #fff;
      font-size: 15px;
    }}
    input[type="text"] {{
      width: 100%;
      padding: 12px;
      border: 1px solid var(--line);
      border-radius: 10px;
      background: #fff;
      font-size: 15px;
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
    }}
    input[readonly] {{
      background: #f8fafc;
      color: #334155;
    }}
    .folderPicker {{
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 10px;
      align-items: center;
    }}
    .field.compact {{
      padding: 18px 24px;
      border-style: solid;
    }}
    .toolSwitch {{
      display: flex;
      gap: 10px;
      margin: 0 0 30px;
      flex-wrap: wrap;
    }}
    .toolTab {{
      min-height: 40px;
      padding: 0 14px;
      border: 1px solid var(--line);
      border-radius: 999px;
      background: #f8fafc;
      color: #334155;
      text-decoration: none;
      display: inline-flex;
      align-items: center;
      font-size: 14px;
      font-weight: 650;
    }}
    .toolTab.active {{
      background: var(--text);
      border-color: var(--text);
      color: #fff;
    }}
    .stageNav {{
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 10px;
      margin: 24px 0;
    }}
    .stageStep {{
      display: flex;
      align-items: center;
      gap: 10px;
      min-height: 54px;
      padding: 10px 14px;
      border: 1px solid var(--line);
      border-radius: 14px;
      background: #f8faf7;
      color: var(--muted);
      font-size: 14px;
      font-weight: 700;
      text-decoration: none;
    }}
    .stageStep span {{
      display: inline-flex;
      width: 30px;
      height: 30px;
      align-items: center;
      justify-content: center;
      border-radius: 50%;
      background: #e5ebe7;
      color: var(--text);
      font-size: 11px;
    }}
    .stageStep.active {{
      border-color: var(--primary);
      background: #e8f5f0;
      color: var(--primary-dark);
      box-shadow: inset 0 -3px 0 var(--primary);
    }}
    .stageStep.active span {{
      background: var(--primary);
      color: #fff;
    }}
    button, .download {{
      width: fit-content;
      min-height: 42px;
      border: 0;
      border-radius: 999px;
      padding: 0 18px;
      background: var(--primary);
      color: #fff;
      font-size: 15px;
      font-weight: 650;
      cursor: pointer;
      text-decoration: none;
      display: inline-flex;
      align-items: center;
      justify-content: center;
    }}
    button:hover, .download:hover {{ background: var(--primary-dark); }}
    .download.secondary {{
      width: fit-content;
      background: #eef2f7;
      color: #334155;
      border: 1px solid #cbd5e1;
    }}
    .download.secondary:hover {{
      background: #e2e8f0;
    }}
    .download.nextStep {{
      background: var(--accent);
    }}
    .download.nextStep:hover {{
      background: #c94f2f;
    }}
    .notice {{
      margin: 20px 0;
      padding: 14px 16px;
      border-radius: 6px;
      border: 1px solid #bbddd6;
      background: var(--ok-bg);
      line-height: 1.6;
      white-space: pre-line;
    }}
    .notice.error {{
      border-color: #ffccc7;
      background: var(--err-bg);
      color: var(--error);
    }}
    .notice.hidden {{
      display: none;
    }}
    .runtimeStatus {{
      margin: 20px 0 24px;
      padding: 18px 20px;
      border: 1px solid #edb7ab;
      border-radius: 18px;
      background: #fff7f3;
    }}
    .runtimeStatus.ready {{
      border-color: #9fd2c5;
      background: #edf8f4;
    }}
    .runtimeStatusTop {{
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 16px;
    }}
    .runtimeStatusTop strong {{
      display: block;
      margin-top: 4px;
      font-size: 18px;
    }}
    .runtimeStatusKicker {{
      color: var(--accent);
      font-size: 12px;
      font-weight: 800;
      letter-spacing: .08em;
    }}
    .runtimeStatus.ready .runtimeStatusKicker {{ color: var(--primary); }}
    .runtimeStatusBadge {{
      flex: 0 0 auto;
      padding: 5px 10px;
      border-radius: 999px;
      background: #ffe1d8;
      color: #9a3824;
      font-size: 12px;
      font-weight: 800;
    }}
    .runtimeStatus.ready .runtimeStatusBadge {{
      background: #cfeee4;
      color: #075f50;
    }}
    .runtimeStatus p {{ margin: 10px 0 4px; }}
    .runtimeStatusPath {{
      color: var(--muted);
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 12px;
      overflow-wrap: anywhere;
    }}
    .runtimeStatus details {{ margin-top: 12px; }}
    .runtimeStatus summary {{ cursor: pointer; font-weight: 750; }}
    .runtimeStatus ul {{ margin: 10px 0 0; padding-left: 22px; }}
    .runtimeStatus li {{ margin: 7px 0; }}
    .runtimeStatus li span {{
      display: block;
      color: var(--muted);
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      font-size: 12px;
      overflow-wrap: anywhere;
    }}
    .meta {{
      margin-top: 22px;
      padding-top: 18px;
      border-top: 1px solid var(--line);
      font-size: 13px;
      color: var(--muted);
      line-height: 1.7;
    }}
    .ruleBox {{
      margin-top: 18px;
      padding: 14px 16px;
      border: 1px solid var(--line);
      border-radius: 6px;
      background: #f8fafc;
      color: #334155;
      line-height: 1.7;
      font-size: 13px;
    }}
    .ruleBox strong {{
      display: block;
      margin-bottom: 6px;
      color: #17202a;
    }}
    .matrixCard {{
      margin-top: 22px;
      border: 1px solid #b8d8cf;
      border-radius: 16px;
      background: linear-gradient(145deg, #f8fffc, #edf7f3);
      overflow: hidden;
    }}
    .matrixHeading {{
      display: flex;
      justify-content: space-between;
      gap: 24px;
      align-items: flex-end;
      padding: 18px 20px;
      color: #123f35;
    }}
    .matrixHeading strong {{ display: block; font-size: 17px; }}
    .matrixHeading span, .matrixHeading small {{ color: #56756d; }}
    .matrixScroll {{ overflow-x: auto; }}
    .ruleMatrix {{ width: 100%; min-width: 820px; border-collapse: collapse; background: #fff; }}
    .ruleMatrix th, .ruleMatrix td {{
      padding: 11px 14px;
      border-top: 1px solid #d8e8e2;
      border-right: 1px solid #e4efeb;
      text-align: left;
      vertical-align: middle;
    }}
    .ruleMatrix th {{ background: #0b7f68; color: #fff; font-weight: 700; }}
    .ruleMatrix td:first-child {{ color: #0d5d4f; font-weight: 700; background: #f1faf7; }}
    .matrixFoot {{ display: grid; gap: 5px; padding: 14px 20px; color: #486a61; font-size: 13px; }}
    .outputContract {{
      display: grid;
      gap: 8px;
      margin-top: 16px;
      padding: 16px 18px;
      border-left: 4px solid #ef6b43;
      background: #fff7f3;
      color: #5f463e;
      line-height: 1.65;
    }}
    .outputContract > strong {{ color: #9d3d25; }}
    .downloadArea {{
      display: grid;
      gap: 12px;
      margin: 12px 0 22px;
    }}
    .resultCard {{
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 18px;
      background: #fbfcfe;
      margin: 18px 0 0;
    }}
    .resultCard h2 {{
      margin: 0 0 12px;
      font-size: 16px;
    }}
    .filePath {{
      padding: 12px 14px;
      border: 1px solid var(--line);
      border-radius: 6px;
      background: #f8fafc;
      color: var(--muted);
      line-height: 1.6;
      word-break: break-all;
    }}
    code {{
      font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
      color: #17202a;
    }}
    small {{
      display: block;
      margin-top: 9px;
      color: var(--muted);
      line-height: 1.55;
    }}
    .setupPanel {{
      padding: clamp(20px, 3vw, 32px);
      border: 1px solid rgba(216, 221, 213, 0.92);
      border-radius: 22px;
      background: rgba(252, 253, 249, 0.72);
    }}
    .focusPanel {{
      background:
        radial-gradient(circle at 90% 0%, rgba(240, 107, 69, 0.12), transparent 22rem),
        rgba(252, 253, 249, 0.9);
    }}
    .sourceReady {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      margin-bottom: 16px;
      padding: 14px 16px;
      border: 1px solid #a9d8cd;
      border-radius: 14px;
      background: #e8f5f0;
      color: #235b50;
    }}
    .sourceReady span {{
      color: var(--muted);
      font-size: 13px;
      word-break: break-all;
    }}
    .draftReady {{
      margin: 0 0 18px;
      border-color: #79b9aa;
    }}
    .reuseNotice {{
      align-items: flex-start;
      border-color: #e3c078;
      background: #fff8e8;
      color: #8a5a12;
    }}
    .reuseNotice span {{
      color: #7a622f;
    }}
    .autoReadCard {{
      min-height: 74px;
      padding: 14px 16px;
      border: 1px solid #a9d8cd;
      border-radius: 14px;
      background: #eef7f3;
      color: #235b50;
    }}
    .autoReadCard strong, .autoReadCard span {{
      display: block;
    }}
    .autoReadCard span {{
      margin-top: 6px;
      color: var(--muted);
      font-size: 13px;
      line-height: 1.5;
    }}
    .batchMatchPanel {{
      margin-top: 16px;
      padding: 16px;
      border: 1px solid #b8ccc4;
      border-radius: 16px;
      background: rgba(255, 255, 255, 0.82);
    }}
    .batchMatchHeading {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 12px;
    }}
    .batchMatchHeading span {{
      color: var(--muted);
      font-size: 13px;
    }}
    .batchMatchRows {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px;
    }}
    .batchMatchRow {{
      display: grid;
      grid-template-columns: auto minmax(0, 1fr);
      gap: 6px 10px;
      padding: 10px 12px;
      border-radius: 12px;
      background: #f4f6f3;
    }}
    .batchMatchRow strong {{
      grid-row: 1 / span 2;
      align-self: center;
      font-size: 12px;
      white-space: nowrap;
    }}
    .batchMatchRow span, .batchMatchRow small {{
      min-width: 0;
      margin: 0;
      word-break: break-all;
    }}
    .batchMatchRow span {{
      color: #243b35;
      font-weight: 650;
    }}
    .batchMatchRow small {{
      font-size: 12px;
    }}
    .batchMatchRow.success {{ background: #e8f5f0; }}
    .batchMatchRow.success strong {{ color: #14725f; }}
    .batchMatchRow.warning {{ background: #fff8e8; }}
    .batchMatchRow.warning strong {{ color: #9a650f; }}
    .batchMatchRow.error {{ background: #fff0ed; }}
    .batchMatchRow.error strong {{ color: #b93822; }}
    .batchIgnoredFiles {{
      margin-top: 10px;
      padding: 10px 12px;
      border-radius: 10px;
      background: #f3f4f6;
      color: var(--muted);
      font-size: 12px;
      line-height: 1.6;
      word-break: break-all;
    }}
    .selectedFileList, .retainedFileList {{
      display: grid;
      gap: 7px;
      margin-top: 8px;
    }}
    .selectedFileList:empty {{
      display: none;
    }}
    .selectedFileRow, .retainedFileRow {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      padding: 9px 11px;
      border: 1px solid #a9d8cd;
      border-radius: 10px;
      background: #e8f5f0;
      color: #235b50;
      word-break: break-all;
    }}
    .selectedFileRow span, .retainedFileRow span {{
      min-width: 0;
    }}
    .retainedFileList small {{
      margin: 0 2px;
      color: var(--muted);
      font-size: 12px;
    }}
    .builtinInputGrid {{
      display: grid;
      gap: 14px;
      grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
    }}
    .builtinInputCard {{
      padding: 14px 16px;
      border: 1px solid rgba(121, 185, 170, 0.56);
      border-radius: 14px;
      background: #eef7f3;
      color: #235b50;
    }}
    .builtinInputCard strong {{
      display: block;
      margin-bottom: 6px;
    }}
    .builtinInputCard span {{
      display: block;
      font-size: 13px;
      color: #3b6e64;
      word-break: break-all;
    }}
    .builtinInputCard small {{
      margin-top: 6px;
    }}
    .builtinMissing {{
      border-color: #efb0a3;
      background: #fff2ef;
      color: #a03420;
    }}
    button.removeFileButton {{
      flex: 0 0 auto;
      min-height: 30px;
      padding: 0 12px;
      border: 1px solid #efb0a3;
      background: #fff7f5;
      color: #b93822;
      font-size: 13px;
    }}
    button.removeFileButton:hover {{
      border-color: #d95b41;
      background: #ffebe6;
      color: #982b18;
    }}
    .ruleChecklist {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 10px;
      margin-top: 16px;
    }}
    .ruleChecklist span {{
      padding: 11px 13px;
      border-radius: 12px;
      background: #f0f4f1;
      color: #355149;
      font-size: 13px;
      font-weight: 650;
    }}
    .ruleChecklist span::before {{
      content: "✓";
      margin-right: 8px;
      color: var(--primary);
    }}
    .lockedPanel {{
      padding: clamp(28px, 5vw, 54px);
      border: 1px solid var(--line);
      border-radius: 22px;
      background: linear-gradient(145deg, #fbfcf8, #eef3ef);
      text-align: center;
    }}
    .sectionEyebrow {{
      color: var(--accent);
      font-size: 12px;
      font-weight: 800;
      letter-spacing: 0.16em;
      text-transform: uppercase;
    }}
    .sectionIntro {{
      margin-bottom: 18px;
    }}
    .formGrid {{
      display: grid;
      gap: 14px;
    }}
    .formGrid.two {{
      grid-template-columns: repeat(2, minmax(0, 1fr));
    }}
    .formGrid.three {{
      grid-template-columns: repeat(3, minmax(0, 1fr));
    }}
    .competitorGrid {{
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 14px;
    }}
    .competitorCard {{
      padding: 18px;
      border: 1px solid #d7ddd7;
      border-radius: 18px;
      background: linear-gradient(155deg, #ffffff, #f2f7f3);
    }}
    .competitorCard:last-child {{
      grid-column: 1 / -1;
    }}
    .competitorCard p {{
      min-height: 42px;
      margin: 10px 0 14px;
      font-size: 13px;
    }}
    .competitorCard .field + .field {{
      margin-top: 10px;
    }}
    .competitorCard .builtinInputCard + .field {{
      margin-top: 14px;
    }}
    .cardHeading {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }}
    .brandIndex {{
      display: inline-flex;
      width: 34px;
      height: 34px;
      margin-right: 8px;
      align-items: center;
      justify-content: center;
      border-radius: 50%;
      background: var(--text);
      color: #fff;
      font-size: 12px;
      font-weight: 800;
    }}
    .optionalTag {{
      padding: 5px 9px;
      border-radius: 999px;
      background: var(--accent-soft);
      color: #a84427;
      font-size: 12px;
      font-weight: 700;
    }}
    .feeHint {{
      display: flex;
      align-items: center;
      gap: 12px;
      margin-top: 14px;
      padding: 12px 14px;
      border-radius: 12px;
      background: #e8f5f0;
      color: #235b50;
      font-size: 13px;
    }}
    .submitBar {{
      position: sticky;
      bottom: 16px;
      z-index: 3;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 18px;
      padding: 16px 18px;
      border: 1px solid #cad5cf;
      border-radius: 18px;
      background: rgba(255, 255, 252, 0.94);
      box-shadow: 0 14px 40px rgba(23, 50, 45, 0.16);
      backdrop-filter: blur(16px);
    }}
    .submitBar span {{
      display: block;
      margin-top: 3px;
      color: var(--muted);
      font-size: 13px;
    }}
    .submitActions {{
      display: flex;
      align-items: center;
      gap: 10px;
    }}
    button.secondaryButton {{
      border: 1px solid #aebbb4;
      background: #f5f7f5;
      color: var(--text);
    }}
    button.secondaryButton:hover {{
      background: #e7ece9;
    }}
    @media (max-width: 760px) {{
      main {{
        width: min(100% - 20px, 1180px);
        margin: 10px auto 48px;
        padding: 20px;
        border-radius: 20px;
      }}
      .formGrid.two, .formGrid.three, .competitorGrid {{
        grid-template-columns: 1fr;
      }}
      .choiceGrid {{
        grid-template-columns: 1fr;
      }}
      .batchMatchRows {{
        grid-template-columns: 1fr;
      }}
      .stageNav, .ruleChecklist {{
        grid-template-columns: 1fr;
      }}
      .competitorCard:last-child {{
        grid-column: auto;
      }}
      .submitBar {{
        align-items: stretch;
        flex-direction: column;
      }}
      .submitBar button {{
        width: 100%;
      }}
      .submitActions {{
        width: 100%;
        flex-direction: column-reverse;
      }}
    }}
  </style>
</head>
<body>
  <main>
    {nav_html}
    <h1>{html.escape(title)}</h1>
      <p>{html.escape(intro)}</p>
    {runtime_status_html}
    {message_html}
    <div id="clientNotice" class="notice hidden"></div>
    {form_html}
    {download_html}
    {meta_html}
  </main>
  <script>
    const notice = document.getElementById("clientNotice");
    const pricingForm = document.getElementById("pricingForm");
    const pricingFileInput = document.getElementById("pricingFile");
    const pricingButton = document.getElementById("pricingSubmitButton");
    const pipelineForm = document.getElementById("pipelineForm");
    const pipelineButton = document.getElementById("pipelineSubmitButton");
    const pipelineFileInputs = [
      "pipelineInput1File",
      "pipelineInput2File",
      "pipelineInput3File",
      "pipelineInput4File",
      "pipelineInput5File",
    ]
      .map((id) => document.getElementById(id))
      .filter(Boolean);
    const multiForm = document.getElementById("multiForm");
    const multiButton = document.getElementById("multiSubmitButton");
    const multiAllButton = document.getElementById("multiAllSubmitButton");
    const multiSpuForm = document.getElementById("multiSpuForm");
    const multiSpuButton = document.getElementById("multiSpuSubmitButton");
    const multiSpuFile = document.getElementById("spuSourceWorkbook");
    const requiredMultiInputs = Array.from(document.querySelectorAll(".requiredMultiInput"));
    const businessPoolInputs = Array.from(document.querySelectorAll(".businessPoolInput"));
    const batchFolderInput = document.getElementById("batchFolderFiles");
    const batchMatchPanel = document.getElementById("batchMatchPanel");
    const batchMatchTitle = document.getElementById("batchMatchTitle");
    const batchMatchCount = document.getElementById("batchMatchCount");
    const batchMatchRows = document.getElementById("batchMatchRows");
    const batchIgnoredFiles = document.getElementById("batchIgnoredFiles");
    const batchSingleHints = {batch_single_hints_json};
    const batchCompetitorAliases = {batch_competitor_aliases_json};
    const batchSingleInputIds = {batch_single_input_ids_json};
    const batchBusinessInputIds = {batch_business_input_ids_json};
    const batchSingleLabels = {batch_single_labels_json};
    const matchForm = document.getElementById("matchForm");
    const matchButton = document.getElementById("matchSubmitButton");
    const matchFileInputs = ["input1File", "input2File", "input3File"]
      .map((id) => document.getElementById(id))
      .filter(Boolean);
    const saveForms = Array.from(document.querySelectorAll(".saveForm"));
    const chooseFolderButtons = Array.from(document.querySelectorAll(".chooseFolderButton"));
    const uploadInputs = Array.from(document.querySelectorAll('input[type="file"]'));

    const retainedRowsFor = (input) => Array.from(
      document.querySelectorAll(`.retainedFileRow[data-retained-for="${{input.id}}"]`)
    );

    const updateRetainedDisplay = (input) => {{
      const list = document.querySelector(`.retainedFileList[data-retained-list-for="${{input.id}}"]`);
      if (!list) return;
      const hasSelectedFiles = Boolean(input.files && input.files.length);
      list.hidden = hasSelectedFiles;
      input.dataset.retained = retainedRowsFor(input).length > 0 ? "true" : "false";
    }};

    const appendClearMarker = (input, name, value) => {{
      if (!name || !input.form) return;
      const duplicate = Array.from(input.form.querySelectorAll('input[type="hidden"]'))
        .some((item) => item.name === name && item.value === value);
      if (duplicate) return;
      const marker = document.createElement("input");
      marker.type = "hidden";
      marker.name = name;
      marker.value = value;
      input.form.appendChild(marker);
    }};

    const renderSelectedFiles = (input) => {{
      let list = document.querySelector(`.selectedFileList[data-file-list-for="${{input.id}}"]`);
      if (!list) {{
        list = document.createElement("div");
        list.className = "selectedFileList";
        list.dataset.fileListFor = input.id;
        input.insertAdjacentElement("afterend", list);
      }}
      list.replaceChildren();
      Array.from(input.files || []).forEach((file, index) => {{
        const row = document.createElement("div");
        row.className = "selectedFileRow";
        const name = document.createElement("span");
        const prefix = document.createElement("strong");
        prefix.textContent = "已选择：";
        name.append(prefix, document.createTextNode(file.webkitRelativePath || file.name));
        const remove = document.createElement("button");
        remove.type = "button";
        remove.className = "removeFileButton";
        remove.textContent = "删除";
        remove.addEventListener("click", () => {{
          const files = Array.from(input.files || []);
          if (typeof DataTransfer === "undefined") {{
            input.value = "";
          }} else {{
            const transfer = new DataTransfer();
            files.forEach((candidate, candidateIndex) => {{
              if (candidateIndex !== index) transfer.items.add(candidate);
            }});
            input.files = transfer.files;
          }}
          input.dispatchEvent(new Event("change", {{ bubbles: true }}));
        }});
        row.append(name, remove);
        list.appendChild(row);
      }});
      updateRetainedDisplay(input);
    }};

    uploadInputs.forEach((input) => {{
      input.addEventListener("change", (event) => {{
        if (event.isTrusted && input !== batchFolderInput) {{
          input.dataset.batchFilled = "false";
        }}
        renderSelectedFiles(input);
      }});
      renderSelectedFiles(input);
    }});

    const clearPreviousBatchFills = () => {{
      [...Object.values(batchSingleInputIds), ...Object.values(batchBusinessInputIds)]
        .forEach((inputId) => {{
          const input = document.getElementById(inputId);
          if (!input || input.dataset.batchFilled !== "true") return;
          input.value = "";
          input.dataset.batchFilled = "false";
          renderSelectedFiles(input);
        }});
    }};

    const assignBatchFile = (inputId, file) => {{
      const input = document.getElementById(inputId);
      if (!input || typeof DataTransfer === "undefined") return false;
      const transfer = new DataTransfer();
      transfer.items.add(file);
      input.files = transfer.files;
      input.dataset.batchFilled = "true";
      input.dispatchEvent(new Event("change", {{ bubbles: true }}));
      return true;
    }};

    const appendBatchStatus = (state, badge, label, detail) => {{
      if (!batchMatchRows) return;
      const row = document.createElement("div");
      row.className = `batchMatchRow ${{state}}`;
      const status = document.createElement("strong");
      status.textContent = badge;
      const title = document.createElement("span");
      title.textContent = label;
      const description = document.createElement("small");
      description.textContent = detail;
      row.append(status, title, description);
      batchMatchRows.appendChild(row);
    }};

    const classifyBatchFolder = () => {{
      if (!batchFolderInput || !batchMatchPanel || !batchMatchRows) return;
      clearPreviousBatchFills();
      batchMatchRows.replaceChildren();
      batchIgnoredFiles?.replaceChildren();
      batchFolderInput.dataset.matchReady = "false";

      const files = Array.from(batchFolderInput.files || []).filter(
        (file) => file.name.toLowerCase().endsWith(".xlsx")
      );
      if (!files.length) {{
        batchMatchPanel.hidden = true;
        return;
      }}

      const singleBuckets = Object.fromEntries(
        Object.keys(batchSingleHints).map((key) => [key, []])
      );
      const businessBuckets = Object.fromEntries(
        Object.keys(batchCompetitorAliases).map((key) => [key, []])
      );
      const ignored = [];

      files.forEach((file) => {{
        const name = file.name;
        const singleKey = Object.keys(batchSingleHints).find((key) =>
          batchSingleHints[key].some((hint) => name.includes(hint))
        );
        if (singleKey) {{
          singleBuckets[singleKey].push(file);
          return;
        }}
        if (name.includes("竞对商品匹配") || (name.includes("基准") && name.includes("匹配"))) {{
          ignored.push(file);
          return;
        }}
        const brand = Object.keys(batchCompetitorAliases).find((key) =>
          batchCompetitorAliases[key].some((alias) => name.includes(alias))
        );
        if (brand) {{
          businessBuckets[brand].push(file);
        }} else {{
          ignored.push(file);
        }}
      }});

      let successCount = 0;
      let conflictCount = 0;
      let missingRequiredCount = 0;
      let autoFillSupported = typeof DataTransfer !== "undefined";
      const requiredKeys = new Set(["own_base", "orders", "activities", "statuses"]);

      Object.entries(singleBuckets).forEach(([key, matches]) => {{
        const label = batchSingleLabels[key] || key;
        if (matches.length === 1) {{
          const assigned = assignBatchFile(batchSingleInputIds[key], matches[0]);
          autoFillSupported = autoFillSupported && assigned;
          successCount += 1;
          appendBatchStatus("success", "识别成功", label, matches[0].name);
        }} else if (matches.length > 1) {{
          conflictCount += 1;
          appendBatchStatus(
            "error", "存在冲突", label,
            matches.map((file) => file.name).join("、")
          );
        }} else if (requiredKeys.has(key)) {{
          missingRequiredCount += 1;
          appendBatchStatus("warning", "待补充", label, "文件夹中未识别到，请在下方单独上传");
        }}
      }});

      Object.entries(businessBuckets).forEach(([brand, matches]) => {{
        if (matches.length === 1) {{
          const assigned = assignBatchFile(batchBusinessInputIds[brand], matches[0]);
          autoFillSupported = autoFillSupported && assigned;
          successCount += 1;
          appendBatchStatus("success", "识别成功", `${{brand}}本次商圈商品池`, matches[0].name);
        }} else if (matches.length > 1) {{
          conflictCount += 1;
          appendBatchStatus(
            "error", "存在冲突", `${{brand}}本次商圈商品池`,
            matches.map((file) => file.name).join("、")
          );
        }}
      }});

      if (!Object.values(businessBuckets).some((matches) => matches.length === 1)) {{
        appendBatchStatus(
          "warning", "待补充", "竞对本次商圈商品池",
          "至少需要一个品牌，请在下方检查或单独上传"
        );
      }}

      if (ignored.length && batchIgnoredFiles) {{
        batchIgnoredFiles.hidden = false;
        batchIgnoredFiles.textContent = `未自动填充（系统底表或无法识别）：${{ignored.map((file) => file.name).join("、")}}`;
      }} else if (batchIgnoredFiles) {{
        batchIgnoredFiles.hidden = true;
      }}

      if (!autoFillSupported) {{
        batchMatchTitle.textContent = "文件已识别，但当前浏览器不支持自动回填";
      }} else if (conflictCount) {{
        batchMatchTitle.textContent = "部分文件存在冲突，请在下方确认";
      }} else if (missingRequiredCount) {{
        batchMatchTitle.textContent = "部分匹配成功，请补充缺少文件";
      }} else {{
        batchMatchTitle.textContent = "文件夹匹配成功，已自动填充到下方入口";
      }}
      batchMatchCount.textContent = `成功 ${{successCount}} 项 · 冲突 ${{conflictCount}} 项`;
      batchMatchPanel.hidden = false;
      batchFolderInput.dataset.matchReady = autoFillSupported ? "true" : "false";
    }};

    if (batchFolderInput) {{
      batchFolderInput.addEventListener("change", classifyBatchFolder);
    }}

    document.querySelectorAll(".removeRetainedFile").forEach((button) => {{
      button.addEventListener("click", () => {{
        const input = document.getElementById(button.dataset.inputId || "");
        if (!input) return;
        if (button.dataset.clearName) {{
          appendClearMarker(input, button.dataset.clearName, "1");
        }} else if (button.dataset.removeName && button.dataset.removeValue) {{
          appendClearMarker(input, button.dataset.removeName, button.dataset.removeValue);
        }}
        button.closest(".retainedFileRow")?.remove();
        const retainedList = document.querySelector(
          `.retainedFileList[data-retained-list-for="${{input.id}}"]`
        );
        if (retainedList && retainedRowsFor(input).length === 0) retainedList.remove();
        updateRetainedDisplay(input);
      }});
    }});

    if (multiForm) {{
      multiForm.addEventListener("submit", (event) => {{
        notice.className = "notice hidden";
        notice.textContent = "";
        const runAll = event.submitter === multiAllButton;
        const hasBatchFolderFiles = Boolean(
          batchFolderInput && batchFolderInput.files && batchFolderInput.files.length
        );
        const batchWasAutoFilled = Boolean(
          batchFolderInput && batchFolderInput.dataset.matchReady === "true"
        );

        const missingRequired = requiredMultiInputs.some(
          (input) => (
            (!input.files || input.files.length === 0)
            && input.dataset.retained !== "true"
          )
        );
        if (missingRequired && (!hasBatchFolderFiles || batchWasAutoFilled)) {{
          event.preventDefault();
          notice.textContent = "请先上传我方四类数据。";
          notice.className = "notice error";
          return;
        }}
        const hasBusinessPool = businessPoolInputs.some(
          (input) => (
            (input.files && input.files.length > 0)
            || input.dataset.retained === "true"
          )
        );
        if (!hasBusinessPool && (!hasBatchFolderFiles || batchWasAutoFilled)) {{
          event.preventDefault();
          notice.textContent = "请至少上传一个竞对品牌的本次商圈商品池。";
          notice.className = "notice error";
          return;
        }}
        const allFiles = Array.from(multiForm.querySelectorAll('input[type="file"]'))
          .filter((input) => input !== batchFolderInput)
          .flatMap((input) => Array.from(input.files || []));
        if (allFiles.some((file) => !file.name.toLowerCase().endsWith(".xlsx"))) {{
          event.preventDefault();
          notice.textContent = "当前只支持 .xlsx 格式的 Excel 文件。";
          notice.className = "notice error";
          return;
        }}
        if (batchWasAutoFilled) {{
          batchFolderInput.disabled = true;
        }}
        multiButton.disabled = true;
        multiAllButton.disabled = true;
        if (runAll) {{
          multiAllButton.textContent = "正在提交附件...";
          notice.textContent = "文件上传完成后会进入实时进度页，逐步展示基础数据、SPU 标签、商品组角色、多竞对活动价和交付整理的进度与预计剩余时间。";
        }} else {{
          multiButton.textContent = "正在生成基础数据...";
          notice.textContent = "文件已提交。系统正在构建我方商品池、竞对映射和商品组，大文件需要几分钟，请不要关闭页面。";
        }}
        notice.className = "notice";
      }});
    }}

    if (multiSpuForm) {{
      multiSpuForm.addEventListener("submit", (event) => {{
        notice.className = "notice hidden";
        notice.textContent = "";
        const sourceJob = multiSpuForm.querySelector('input[name="source_job"]').value;
        const sourceFile = multiSpuForm.querySelector('input[name="source_file"]').value;
        const uploaded = multiSpuFile && multiSpuFile.files && multiSpuFile.files.length > 0;
        if (!uploaded && !(sourceJob && sourceFile)) {{
          event.preventDefault();
          notice.textContent = "请上传基础商品池与商品组 Excel，或先完成第一步基础数据。";
          notice.className = "notice error";
          return;
        }}
        if (uploaded && !multiSpuFile.files[0].name.toLowerCase().endsWith(".xlsx")) {{
          event.preventDefault();
          notice.textContent = "当前只支持 .xlsx 格式的 Excel 文件。";
          notice.className = "notice error";
          return;
        }}
        multiSpuButton.disabled = true;
        multiSpuButton.textContent = "正在生成 SPU 标签...";
        notice.textContent = "正在按两份完整 SPU prompt 逐行计算，并核验规则覆盖。大文件需要几分钟，请不要关闭页面。";
        notice.className = "notice";
      }});
    }}

    if (pipelineForm) {{
      pipelineForm.addEventListener("submit", (event) => {{
        notice.className = "notice hidden";
        notice.textContent = "";

        const missing = pipelineFileInputs.some((input) => !input.files || input.files.length === 0);
        if (missing) {{
          event.preventDefault();
          notice.textContent = "请把前 5 个 .xlsx 文件都选齐后再开始全流程测算。";
          notice.className = "notice error";
          return;
        }}

        const invalid = pipelineFileInputs.some((input) => {{
          const name = (input.files && input.files[0] && input.files[0].name) || "";
          return !name.toLowerCase().endsWith(".xlsx");
        }});
        if (invalid) {{
          event.preventDefault();
          notice.textContent = "请上传 .xlsx 格式的 Excel 文件。";
          notice.className = "notice error";
          return;
        }}

        pipelineButton.disabled = true;
        pipelineButton.textContent = "正在全流程测算，请稍候...";
        notice.textContent = "文件已提交，系统将先完成竞对匹配，再继续计算最终活动价并生成两个 Excel 结果。";
        notice.className = "notice";
      }});
    }}

    if (pricingForm) {{
      pricingForm.addEventListener("submit", (event) => {{
        notice.className = "notice hidden";
        notice.textContent = "";

        if (!pricingFileInput.files || pricingFileInput.files.length === 0) {{
          event.preventDefault();
          notice.textContent = "请先选择一个 .xlsx 文件。";
          notice.className = "notice error";
          return;
        }}

        const fileName = pricingFileInput.files[0].name || "";
        if (!fileName.toLowerCase().endsWith(".xlsx")) {{
          event.preventDefault();
          notice.textContent = "请上传 .xlsx 格式的 Excel 文件。";
          notice.className = "notice error";
          return;
        }}

        pricingButton.disabled = true;
        pricingButton.textContent = "正在测算，请稍候...";
        notice.textContent = "文件已提交，正在按固定规则计算并生成 Excel。大文件通常需要几十秒。";
        notice.className = "notice";
      }});
    }}

    if (matchForm) {{
      matchForm.addEventListener("submit", (event) => {{
        notice.className = "notice hidden";
        notice.textContent = "";

        const missing = matchFileInputs.some((input) => !input.files || input.files.length === 0);
        if (missing) {{
          event.preventDefault();
          notice.textContent = "请把 3 个 .xlsx 文件都选齐后再开始匹配。";
          notice.className = "notice error";
          return;
        }}

        const invalid = matchFileInputs.some((input) => {{
          const name = (input.files && input.files[0] && input.files[0].name) || "";
          return !name.toLowerCase().endsWith(".xlsx");
        }});
        if (invalid) {{
          event.preventDefault();
          notice.textContent = "请上传 .xlsx 格式的 Excel 文件。";
          notice.className = "notice error";
          return;
        }}

        matchButton.disabled = true;
        matchButton.textContent = "正在匹配，请稍候...";
        notice.textContent = "文件已提交，正在按固定口径匹配并生成结果 Excel。";
        notice.className = "notice";
      }});
    }}

    if (saveForms.length) {{
      chooseFolderButtons.forEach((button) => button.addEventListener("click", async (event) => {{
        const form = event.currentTarget.closest(".saveForm");
        const outputDirInput = form.querySelector(".saveOutputDir");
        notice.className = "notice";
        notice.textContent = "正在打开文件夹选择窗口...";
        button.disabled = true;

        try {{
          const response = await fetch("/choose-folder");
          const data = await response.json();
          if (!response.ok) {{
            throw new Error(data.error || "没有选择文件夹。");
          }}
          outputDirInput.value = data.path;
          notice.textContent = `已选择保存文件夹：${{data.path}}`;
          notice.className = "notice";
        }} catch (error) {{
          notice.textContent = error.message || "选择文件夹失败。";
          notice.className = "notice error";
        }} finally {{
          button.disabled = false;
        }}
      }}));

      saveForms.forEach((form) => form.addEventListener("submit", (event) => {{
        const outputDirInput = form.querySelector(".saveOutputDir");
        const filenameInput = form.querySelector(".saveFilename");
        const saveButton = form.querySelector(".saveButton");
        const target = (outputDirInput.value || "").trim();
        const filename = (filenameInput.value || "").trim();
        const isAbsolutePath = target.startsWith("/") || /^[A-Za-z]:[\\\\/]/.test(target) || target.startsWith("\\\\");
        if (!isAbsolutePath) {{
          event.preventDefault();
          notice.textContent = "保存目录请填写完整路径，例如桌面上的结果文件夹。";
          notice.className = "notice error";
          return;
        }}
        if (!filename) {{
          event.preventDefault();
          notice.textContent = "请填写保存文件名。";
          notice.className = "notice error";
          return;
        }}
        if (!filename.toLowerCase().endsWith(".xlsx")) {{
          filenameInput.value = `${{filename}}.xlsx`;
        }}

        const finalName = filenameInput.value;
        const confirmed = window.confirm(`结果文件将保存为：\\n${{target}}/${{finalName}}\\n\\n确认保存吗？`);
        if (!confirmed) {{
          event.preventDefault();
          return;
        }}

        saveButton.disabled = true;
        saveButton.textContent = "正在保存...";
        notice.textContent = "正在把结果 Excel 保存到指定文件夹。";
        notice.className = "notice";
      }}));
    }}
  </script>
</body>
</html>"""
    return page.encode("utf-8")


def run_calculation(input_path: Path, job_dir: Path, output_name: str) -> tuple[Path, dict]:
    env = os.environ.copy()
    env["PYTHONPATH"] = str(PYTHON.parent.parent)
    calc = subprocess.run(
        [str(PYTHON), str(CALC_SCRIPT), str(input_path), str(job_dir)],
        cwd=str(ROOT),
        env=env,
        text=True,
        capture_output=True,
        timeout=180,
        check=False,
    )
    if calc.returncode != 0:
        raise RuntimeError(calc.stderr.strip() or calc.stdout.strip() or "计算失败")

    export = subprocess.run(
        [str(NODE), "--max-old-space-size=12288", str(WORKBOOK_SCRIPT), str(job_dir), str(job_dir), output_name],
        cwd=str(CALC_DIR),
        text=True,
        capture_output=True,
        timeout=240,
        check=False,
    )
    if export.returncode != 0:
        raise RuntimeError(export.stderr.strip() or export.stdout.strip() or "导出 Excel 失败")

    output_path = job_dir / output_name
    if not output_path.exists():
        raise RuntimeError("结果文件没有生成")

    inspect_path = job_dir / f"{output_name}.inspect.ndjson"
    if inspect_path.exists():
        inspect_path.unlink()

    meta_path = job_dir / "retail_calc_data.json"
    meta = {}
    if meta_path.exists():
        data = json.loads(meta_path.read_text(encoding="utf-8"))
        meta = data.get("meta", {})
    return output_path, meta


def run_module1_matching(
    input1_path: Path,
    input2_path: Path,
    input3_path: Path,
    job_dir: Path,
    output_name: str,
) -> tuple[Path, dict]:
    env = os.environ.copy()
    env["PYTHONPATH"] = str(PYTHON.parent.parent)
    match_run = subprocess.run(
        [
            str(PYTHON),
            str(MODULE1_SCRIPT),
            str(input1_path),
            str(input2_path),
            str(input3_path),
            str(job_dir),
        ],
        cwd=str(ROOT),
        env=env,
        text=True,
        capture_output=True,
        timeout=180,
        check=False,
    )
    if match_run.returncode != 0:
        raise RuntimeError(match_run.stderr.strip() or match_run.stdout.strip() or "竞对匹配失败")

    export = subprocess.run(
        [str(PYTHON), str(MODULE1_WORKBOOK_SCRIPT), str(job_dir), str(job_dir), output_name],
        cwd=str(MODULE1_DIR),
        env=env,
        text=True,
        capture_output=True,
        timeout=240,
        check=False,
    )
    if export.returncode != 0:
        raise RuntimeError(export.stderr.strip() or export.stdout.strip() or "导出 Excel 失败")

    output_path = job_dir / output_name
    if not output_path.exists():
        raise RuntimeError("结果文件没有生成")

    inspect_path = job_dir / f"{output_name}.inspect.ndjson"
    if inspect_path.exists():
        inspect_path.unlink()

    summary_rows: list[list[object]] = []
    meta_path = job_dir / "module1_competitor_match.json"
    if meta_path.exists():
        data = json.loads(meta_path.read_text(encoding="utf-8"))
        summary_rows = data.get("summary_rows", [])

    meta = {
        "full_rows": summary_lookup(summary_rows, "竞对匹配底表-完整口径输出行数"),
        "rows": summary_lookup(summary_rows, "最终输出行数"),
        "matched": summary_lookup(summary_rows, "成功回填我方商品编码行数"),
        "pool_hit": summary_lookup(summary_rows, "命中输入项3商品池行数"),
        "my_base_rows": summary_lookup(summary_rows, "我方基准值数据行数"),
    }
    return output_path, meta


def run_pipeline(
    input1_path: Path,
    input2_path: Path,
    input3_path: Path,
    job_dir: Path,
    match_output_name: str,
    pricing_output_name: str,
) -> tuple[Path, dict, Path, dict]:
    match_output_path, match_meta = run_module1_matching(
        input1_path=input1_path,
        input2_path=input2_path,
        input3_path=input3_path,
        job_dir=job_dir,
        output_name=match_output_name,
    )
    pricing_output_path, pricing_meta = run_calculation(
        input_path=match_output_path,
        job_dir=job_dir,
        output_name=pricing_output_name,
    )
    return match_output_path, match_meta, pricing_output_path, pricing_meta


def run_multi_all_background(
    *,
    job_id: str,
    job_dir: Path,
    config_path: Path,
    searchwords_path: Path,
    output_path: Path,
    audit_path: Path,
    own_brand: str,
    city: str,
    summary_path: Path,
    estimates: dict[str, float],
) -> None:
    try:
        execution = subprocess.run(
            [
                str(PYTHON),
                str(MULTI_ALL_SCRIPT),
                str(config_path),
                str(searchwords_path),
                str(output_path),
                str(audit_path),
                own_brand,
                city,
                str(summary_path),
            ],
            cwd=str(ROOT),
            env={
                **os.environ,
                "PYTHONPATH": str(ROOT),
                "MULTI_PROGRESS_PATH": str(job_dir / STATUS_FILENAME),
                "MULTI_STAGE_ESTIMATES": json.dumps(estimates),
            },
            text=True,
            capture_output=True,
            timeout=36000,
            check=False,
        )
        result: dict[str, object] = {}
        if summary_path.exists():
            result = json.loads(summary_path.read_text(encoding="utf-8"))
        elif execution.stdout.strip():
            try:
                result = json.loads(execution.stdout.strip().splitlines()[-1])
            except json.JSONDecodeError:
                result = {}
        if execution.returncode != 0:
            raw_error = (
                execution.stderr.strip()
                or execution.stdout.strip()
                or "一键完整流程执行失败"
            )
            lines = [line.strip() for line in raw_error.splitlines() if line.strip()]
            detail = lines[-1] if lines else raw_error
            detail = re.sub(r"^(?:ValueError|RuntimeError):\s*", "", detail)
            raise RuntimeError(detail)
        output_format = str(result.get("output_format", "detailed"))
        direct_raw = str(result.get("final_output", "")).strip()
        expected_files_exist = (
            bool(direct_raw) and Path(direct_raw).is_file()
            if output_format in DIRECT_MULTI_OUTPUT_FORMATS
            else output_path.exists() and audit_path.exists()
        )
        if not expected_files_exist or not bool(result.get("gate_passed")):
            raise RuntimeError("完整流程质量门禁未通过，未生成可正式使用的最终结果")

        if output_format in DIRECT_MULTI_OUTPUT_FORMATS:
            direct_path = Path(direct_raw) if direct_raw else Path()
            version_label = MULTI_OUTPUT_FORMAT_LABELS[output_format]
            if not direct_raw or not direct_path.is_file():
                raise RuntimeError(f"最终结果整理失败，没有生成{version_label} Excel")
            primary_name = direct_path.name
            secondary_name = ""
            comparison_name = ""
            completion_message = (
                f"全部计算和质量检查已完成，正在打开{version_label}下载页。"
            )
        else:
            pool_group_path = Path(str(result.get("pool_group_output", "")))
            analysis_path = Path(str(result.get("analysis_output", "")))
            comparison_path = Path(str(result.get("comparison_output", "")))
            if (
                not pool_group_path.exists()
                or not analysis_path.exists()
                or not comparison_path.exists()
            ):
                raise RuntimeError("最终结果整理失败，没有生成三份完整交付 Excel")
            primary_name = pool_group_path.name
            secondary_name = analysis_path.name
            comparison_name = comparison_path.name
            completion_message = "全部计算和质量检查已完成，正在打开下载页。"
        total_seconds = float(result.get("total_seconds", 0) or 0)
        write_job_status(
            job_dir,
            tool="multi",
            state="complete",
            message=completion_message,
            output_name=primary_name,
            secondary_output_name=secondary_name,
            comparison_output_name=comparison_name,
            stage_key="split",
            stage_label="交付文件整理",
            stage_index=6,
            stage_total=6,
            percent=100,
            stage_start_percent=92,
            stage_end_percent=100,
            total_seconds=total_seconds,
            result_url=f"/multi-result?job={job_id}",
        )
    except Exception as exc:
        current = load_job_status(job_id) or {}
        write_job_status(
            job_dir,
            tool="multi",
            state="failed",
            message=str(exc),
            stage_key=str(current.get("stage_key", "base")),
            stage_label=str(current.get("stage_label", "基础数据")),
            percent=int(current.get("percent", 0) or 0),
            error=str(exc),
            resume_url=f"/?tool=multi&stage=base&resume_job={job_id}",
        )


def multi_progress_page(job_id: str) -> bytes:
    safe_job_id = html.escape(job_id)
    return f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>多竞对完整流程进度</title>
  <style>
    :root {{ --ink:#143a32; --muted:#68746f; --line:#d9dfd8; --paper:#fbfcf7; --green:#087f69; --mint:#e4f4ee; --orange:#e8683c; --red:#c93424; }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; min-height:100vh; color:var(--ink); background:radial-gradient(circle at 12% 10%, #edf4df 0, transparent 30%), linear-gradient(145deg,#f7f5ed,#eef4ef); font-family:"PingFang SC","Microsoft YaHei",sans-serif; }}
    main {{ width:min(980px,calc(100% - 32px)); margin:42px auto; padding:clamp(28px,5vw,58px); border:1px solid rgba(20,58,50,.13); border-radius:32px; background:rgba(255,255,252,.92); box-shadow:0 24px 70px rgba(20,58,50,.09); }}
    .eyebrow {{ color:var(--orange); font-size:13px; font-weight:800; letter-spacing:.15em; }}
    h1 {{ margin:14px 0 8px; font-family:"Songti SC","STSong",serif; font-size:clamp(34px,6vw,62px); font-weight:700; }}
    .lead {{ margin:0 0 30px; color:var(--muted); font-size:16px; line-height:1.8; }}
    .progressShell {{ padding:22px; border-radius:22px; background:#f2f6f2; }}
    .progressTop {{ display:flex; align-items:flex-end; justify-content:space-between; gap:16px; }}
    #percent {{ font-size:42px; font-weight:850; color:var(--green); }}
    #message {{ font-size:18px; font-weight:750; }}
    .bar {{ height:14px; margin:18px 0; overflow:hidden; border-radius:999px; background:#d9e3dd; }}
    #barFill {{ width:3%; height:100%; border-radius:inherit; background:linear-gradient(90deg,var(--green),#44b892); transition:width .8s ease; }}
    .timing {{ display:flex; gap:24px; color:var(--muted); font-size:14px; }}
    .stages {{ display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); gap:12px; margin:24px 0; }}
    .stage {{ padding:15px; border:1px solid var(--line); border-radius:16px; color:var(--muted); background:#fff; }}
    .stage strong {{ display:block; margin-top:5px; color:inherit; }}
    .stage.done {{ color:var(--green); background:var(--mint); border-color:#9dd4c4; }}
    .stage.active {{ color:var(--ink); border-color:var(--green); box-shadow:inset 0 -4px 0 var(--green); }}
    .notice {{ padding:16px 18px; border-left:4px solid var(--orange); background:#fff7ef; color:#744029; line-height:1.7; }}
    .notice.error {{ border-color:var(--red); background:#fff1ef; color:#8e2b21; }}
    .actions {{ display:flex; gap:12px; margin-top:18px; }}
    .actions a {{ display:inline-flex; min-height:44px; padding:0 18px; align-items:center; justify-content:center; border-radius:999px; background:var(--ink); color:#fff; font-weight:750; text-decoration:none; }}
    @media(max-width:700px) {{ .stages {{ grid-template-columns:1fr 1fr; }} .progressTop,.timing {{ align-items:flex-start; flex-direction:column; gap:6px; }} }}
  </style>
</head>
<body>
<main>
  <div class="eyebrow">完整流程 / 实时进度</div>
  <h1>正在生成多竞对活动价</h1>
  <p class="lead">附件已经保留在本次任务中。页面可以关闭，任务仍会继续；重新打开本进度页即可继续查看。</p>
  <section class="progressShell">
    <div class="progressTop"><div id="message">正在校验上传文件</div><div id="percent">3%</div></div>
    <div class="bar"><div id="barFill"></div></div>
    <div class="timing"><span id="elapsed">已用时 0秒</span><span id="remaining">正在估算剩余时间</span></div>
  </section>
  <section class="stages" id="stages">
    <div class="stage active" data-key="upload">01<strong>上传与校验</strong></div>
    <div class="stage" data-key="base">02<strong>基础数据</strong></div>
    <div class="stage" data-key="spu">03<strong>SPU 标签</strong></div>
    <div class="stage" data-key="roles">04<strong>商品组角色</strong></div>
    <div class="stage" data-key="pricing">05<strong>多竞对活动价</strong></div>
    <div class="stage" data-key="split">06<strong>交付文件整理</strong></div>
  </section>
  <div id="notice" class="notice">预计时间依据最近成功任务估算；大文件会随数据量有所波动，阶段完成后百分比会自动校正。</div>
  <div id="actions" class="actions"></div>
</main>
<script>
  const jobId = "{safe_job_id}";
  const keys = ["upload","base","spu","roles","pricing","split"];
  const startedFallback = Date.now() / 1000;
  const formatTime = (seconds) => {{
    const value = Math.max(0, Math.round(seconds || 0));
    if (value < 60) return `${{value}}秒`;
    const minutes = Math.floor(value / 60);
    const rest = value % 60;
    return rest ? `${{minutes}}分${{rest}}秒` : `${{minutes}}分钟`;
  }};
  const render = (data) => {{
    const now = Date.now() / 1000;
    const started = Number(data.started_at_epoch || startedFallback);
    const elapsed = Math.max(0, now - started);
    let percent = Number(data.percent || 0);
    if (
      data.state === "running"
      && data.stage_started_at_epoch
      && Number(data.percent || 0) < Number(data.stage_end_percent ?? 100)
    ) {{
      const stageElapsed = Math.max(0, now - Number(data.stage_started_at_epoch));
      const expected = Math.max(1, Number(data.stage_expected_seconds || 1));
      const start = Number(data.stage_start_percent ?? percent);
      const end = Number(data.stage_end_percent ?? percent);
      const fraction = Math.min(.92, stageElapsed / expected);
      percent = Math.max(percent, start + (end - start) * fraction);
      percent = Math.min(end - .2, percent);
    }}
    if (data.state === "complete") percent = 100;
    percent = Math.max(0, Math.min(100, percent));
    document.getElementById("percent").textContent = `${{Math.floor(percent)}}%`;
    document.getElementById("barFill").style.width = `${{percent}}%`;
    document.getElementById("message").textContent = data.message || "正在执行完整流程";
    document.getElementById("elapsed").textContent = `已用时 ${{formatTime(elapsed)}}`;
    const expectedTotal = Number(data.overall_expected_seconds || 0);
    const eta = expectedTotal > 0 ? Math.max(0, expectedTotal - elapsed) : 0;
    document.getElementById("remaining").textContent = expectedTotal > 0
      ? `预计剩余约 ${{formatTime(eta)}}`
      : "正在估算剩余时间";
    const currentIndex = Math.max(0, keys.indexOf(data.stage_key || "upload"));
    document.querySelectorAll(".stage").forEach((node, index) => {{
      node.classList.toggle("done", index < currentIndex || data.state === "complete");
      node.classList.toggle("active", index === currentIndex && data.state === "running");
    }});
    const notice = document.getElementById("notice");
    const actions = document.getElementById("actions");
    if (data.state === "failed") {{
      notice.className = "notice error";
      notice.textContent = `${{data.stage_label || "当前阶段"}}未通过：${{data.error || data.message || "未知错误"}}。已上传附件仍保留，可返回只替换有问题的文件。`;
      actions.innerHTML = `<a href="${{data.resume_url || '/?tool=multi&stage=base'}}">返回修改输入文件</a>`;
    }} else if (data.state === "complete") {{
      notice.className = "notice";
      notice.textContent = "全部质量门禁已通过，正在打开最终下载页。";
      actions.innerHTML = `<a href="${{data.result_url}}">查看并下载结果</a>`;
      setTimeout(() => window.location.href = data.result_url, 900);
    }}
  }};
  const poll = async () => {{
    try {{
      const response = await fetch(`/job-status/${{jobId}}`, {{ cache:"no-store" }});
      if (!response.ok) throw new Error("暂时无法读取任务状态");
      const data = await response.json();
      render(data);
      if (data.state === "running" || data.state === "queued") setTimeout(poll, 1500);
    }} catch (error) {{
      document.getElementById("notice").textContent = "正在重新连接任务状态，计算不会因此中断。";
      setTimeout(poll, 3000);
    }}
  }};
  poll();
</script>
</body>
</html>""".encode("utf-8")


def multi_result_page(job_id: str) -> bytes:
    cards, counts = build_multi_delivery_cards(job_id)
    summary_path = JOBS_DIR / job_id / "multi_all_summary.json"
    result = json.loads(summary_path.read_text(encoding="utf-8"))
    formal_count = counts["formal_file_count"]
    pool_count = counts["pool_group_sheet_count"]
    analysis_count = counts["analysis_sheet_count"]
    comparison_count = counts["comparison_sheet_count"]
    omitted_count = counts["omitted_sheet_count"]
    total_seconds = float(result.get("total_seconds", 0) or 0)
    output_format = str(result.get("output_format", "detailed"))
    if output_format in DIRECT_MULTI_OUTPUT_FORMATS:
        manual_summary = result.get("stages", {}).get(
            "多竞对活动价", {}
        ).get("result", {}).get("manual_activity_prices", {})
        manual_summary = manual_summary if isinstance(manual_summary, dict) else {}
        matched = int(manual_summary.get("手动活动价命中商品数", 0) or 0)
        version_label = MULTI_OUTPUT_FORMAT_LABELS[output_format]
        version_detail = (
            "文件只包含上线耐用品的爆品和折扣上传Sheet，不包含快消或分析明细；"
            if output_format == "durable_upload"
            else ""
        )
        message = (
            f"完整流程及全部质量检查已通过，总耗时约 {total_seconds / 60:.1f} 分钟。"
            f"本次选择{version_label}，已生成 1 份正式 Excel；{version_detail}"
            f"手动活动价命中 {matched:,} 个商品，"
            "其余商品采用系统活动价。"
        )
        return html_page(
            tool="multi",
            multi_stage="pricing",
            message=message,
            result_cards=cards,
        )
    comparison_text = (
        f"，补贴率净利率净利润对比 {comparison_count} 个 sheet。"
        if comparison_count
        else "。"
    )
    message = (
        f"完整流程及全部质量检查已通过，总耗时约 {total_seconds / 60:.1f} 分钟。"
        f"本任务正式运营交付共 {formal_count} 份：商品池商品组 {pool_count} 个 sheet，"
        f"类目与 SPU 分析 {analysis_count} 个 sheet"
        f"{comparison_text}"
        f"另有 {omitted_count} 个规则检查、逐 SKU 依据等过程 sheet 保留在后台审计文件中，"
        "未丢失，也不会混入运营下载文件。"
    )
    return html_page(
        tool="multi",
        multi_stage="pricing",
        message=message,
        result_cards=cards,
    )


def batch_queue_page(message: str = "", is_error: bool = False) -> bytes:
    state = load_batch_queue_state()
    output_dir = html.escape(str(state.get("output_dir", "")))
    runtime_status = runtime_asset_status_html(DEFAULT_MULTI_OUTPUT_FORMAT)
    notice = (
        f'<div class="notice {"error" if is_error else ""}">{html.escape(message)}</div>'
        if message
        else ""
    )
    return f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>批量门店活动价队列</title>
  <style>
    :root {{ --ink:#153c34; --muted:#66736e; --line:#d8e0db; --paper:#f8faf5; --green:#087f69; --mint:#e6f5ef; --orange:#e56a3d; --red:#bf3a2b; --blue:#2e7ba7; }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; color:var(--ink); background:radial-gradient(circle at 8% 0,#dff5f3 0,transparent 28%),linear-gradient(135deg,#f9fbf5,#eef3ea); font-family:"PingFang SC","Microsoft YaHei",sans-serif; }}
    header {{ padding:28px 4vw 20px; display:flex; justify-content:space-between; align-items:end; gap:20px; }}
    header small {{ color:var(--orange); font-weight:700; letter-spacing:.08em; }}
    h1 {{ margin:5px 0 0; font-family:"STSong","SimSun",serif; font-size:clamp(34px,5vw,62px); line-height:1; }}
    header a {{ color:var(--green); text-decoration:none; font-weight:700; }}
    main {{ padding:0 4vw 40px; display:grid; grid-template-columns:minmax(340px,.8fr) minmax(520px,1.35fr); gap:22px; align-items:start; }}
    .panel {{ background:rgba(255,255,252,.92); border:1px solid rgba(21,60,52,.12); border-radius:24px; padding:24px; box-shadow:0 16px 45px rgba(36,67,57,.08); }}
    .setup {{ position:sticky; top:18px; }}
    .eyebrow {{ color:var(--orange); font-weight:800; font-size:13px; letter-spacing:.08em; }}
    h2 {{ margin:8px 0 18px; font-size:25px; }}
    label {{ display:block; margin:16px 0 7px; font-weight:750; }}
    input,select {{ width:100%; border:1px solid var(--line); border-radius:12px; padding:12px 13px; font:inherit; color:var(--ink); background:#fff; }}
    .pathRow {{ display:grid; grid-template-columns:1fr auto; gap:8px; }}
    button {{ border:0; border-radius:12px; padding:11px 15px; background:var(--green); color:#fff; font:inherit; font-weight:750; cursor:pointer; }}
    button.secondary {{ color:var(--green); background:var(--mint); }}
    button.ghost {{ color:var(--ink); background:#eef1ed; padding:8px 10px; }}
    button.danger {{ color:var(--red); background:#fff0ed; }}
    button:disabled {{ opacity:.45; cursor:not-allowed; }}
    .two {{ display:grid; grid-template-columns:1fr 1fr; gap:12px; }}
    .submit {{ width:100%; margin-top:20px; padding:14px; font-size:16px; }}
    .hint {{ color:var(--muted); font-size:13px; line-height:1.65; margin-top:9px; }}
    .notice {{ margin:0 4vw 18px; border-left:4px solid var(--green); padding:13px 16px; background:#edf9f4; white-space:pre-line; }}
    .notice.error {{ border-color:var(--red); background:#fff0ed; color:var(--red); }}
    .runtimeStatus {{ margin:0 4vw 18px; padding:18px 20px; border:1px solid #edb7ab; border-radius:18px; background:#fff7f3; }}
    .runtimeStatus.ready {{ border-color:#9fd2c5; background:#edf8f4; }}
    .runtimeStatusTop {{ display:flex; align-items:flex-start; justify-content:space-between; gap:16px; }}
    .runtimeStatusTop strong {{ display:block; margin-top:4px; font-size:18px; }}
    .runtimeStatusKicker {{ color:var(--orange); font-size:12px; font-weight:800; letter-spacing:.08em; }}
    .runtimeStatus.ready .runtimeStatusKicker {{ color:var(--green); }}
    .runtimeStatusBadge {{ flex:0 0 auto; padding:5px 10px; border-radius:999px; background:#ffe1d8; color:#9a3824; font-size:12px; font-weight:800; }}
    .runtimeStatus.ready .runtimeStatusBadge {{ background:#cfeee4; color:#075f50; }}
    .runtimeStatus p {{ margin:10px 0 4px; color:var(--muted); line-height:1.6; }}
    .runtimeStatusPath {{ color:var(--muted); font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace; font-size:12px; overflow-wrap:anywhere; }}
    .runtimeStatus details {{ margin-top:12px; }} .runtimeStatus summary {{ cursor:pointer; font-weight:750; }}
    .runtimeStatus ul {{ margin:10px 0 0; padding-left:22px; }} .runtimeStatus li {{ margin:7px 0; }}
    .runtimeStatus li span {{ display:block; color:var(--muted); font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace; font-size:12px; overflow-wrap:anywhere; }}
    .queueHead {{ display:flex; justify-content:space-between; gap:10px; align-items:center; flex-wrap:wrap; }}
    .queueActions {{ display:flex; gap:8px; flex-wrap:wrap; }}
    .metrics {{ display:grid; grid-template-columns:repeat(4,1fr); gap:10px; margin:18px 0; }}
    .metric {{ padding:14px; border-radius:15px; background:#f0f4ef; }}
    .metric strong {{ display:block; font-size:24px; }} .metric span {{ color:var(--muted); font-size:12px; }}
    .sectionTitle {{ display:flex; justify-content:space-between; margin:22px 0 10px; font-weight:800; }}
    .task {{ border:1px solid var(--line); border-radius:16px; padding:15px; margin:9px 0; background:#fff; }}
    .task.running {{ border-color:#64bba6; background:linear-gradient(135deg,#f5fffb,#e9f7f1); }}
    .task.failed,.task.invalid {{ border-color:#efb1a6; }}
    .taskTop {{ display:flex; justify-content:space-between; gap:12px; }}
    .taskName {{ font-weight:850; font-size:16px; }}
    .badge {{ border-radius:999px; padding:4px 9px; font-size:12px; font-weight:800; background:#eef2ef; white-space:nowrap; }}
    .badge.running {{ background:#cff1e5; color:#066b59; }} .badge.complete {{ background:#dcefff; color:#24688d; }} .badge.failed,.badge.invalid {{ background:#ffe1dc; color:#9e3024; }}
    .meta {{ margin-top:7px; color:var(--muted); font-size:13px; line-height:1.55; }}
    .errorText {{ color:var(--red); margin-top:7px; font-size:13px; }}
    .progress {{ height:8px; border-radius:8px; background:#dce5df; overflow:hidden; margin:12px 0 5px; }} .progress i {{ display:block; height:100%; background:linear-gradient(90deg,#087f69,#48b893); }}
    .taskButtons {{ display:flex; gap:7px; flex-wrap:wrap; margin-top:11px; }}
    .empty {{ color:var(--muted); padding:18px; text-align:center; border:1px dashed var(--line); border-radius:14px; }}
    @media(max-width:960px) {{ main {{ grid-template-columns:1fr; }} .setup {{ position:static; }} .metrics {{ grid-template-columns:repeat(2,1fr); }} }}
  </style>
</head>
<body>
  <header><div><small>多门店 / 串行队列</small><h1>批量活动价控制台</h1></div><a href="/?tool=multi">返回单店工作台</a></header>
  {notice}
  {runtime_status}
  <main>
    <section class="panel setup">
      <div class="eyebrow">01 / 添加门店</div><h2>选择待跑总文件夹</h2>
      <form method="post" action="/batch-queue/enqueue">
        <label for="sourceRoot">待跑数据总文件夹</label>
        <div class="pathRow"><input id="sourceRoot" name="source_root" placeholder="选择包含多个门店子文件夹的目录" required><button class="secondary" type="button" onclick="chooseFolder('sourceRoot','/choose-input-folder')">选择</button></div>
        <div class="hint">每个一级子文件夹视为一家门店；可在队列运行中继续添加新的总文件夹或单个门店文件夹。</div>
        <label for="outputDir">统一结果文件夹</label>
        <div class="pathRow"><input id="outputDir" name="output_dir" value="{output_dir}" placeholder="所有门店结果平铺保存到这里" required><button class="secondary" type="button" onclick="chooseFolder('outputDir','/choose-folder')">选择</button></div>
        <div class="hint"><strong>我方品牌自动读取：</strong>每家门店读取品类关联订单物理D列；小仓生活乐心宜映射为乐心宜，小仓生活映射为小仓生活，不再从门店名称猜测。</div>
        <label>输出版本</label><select name="output_format"><option value="durable_upload" selected>耐用上传版（默认）</option><option value="simplified">简化版</option><option value="detailed">详细版</option></select>
        <label>净利率版本</label>
        <select name="fmcg_net_margin_floor_mode"><option value="enabled">兜底版（推荐）</option><option value="disabled">不兜底版</option></select>
        <div class="hint">兜底版对快消、耐用分别执行对应净利率矩阵；不兜底版两类都跳过矩阵。两个版本的快消与耐用都按“严格低于3折才算爆品”执行筛选。</div>
        <button class="submit" type="submit">扫描并加入队列</button>
      </form>
      <div class="hint">系统会先识别我方四类文件和竞对文件。缺文件的门店只显示“校验未通过”，不会阻塞其他门店。</div>
    </section>
    <section class="panel">
      <div class="queueHead"><div><div class="eyebrow">02 / 实时调度</div><h2 style="margin-bottom:0">门店运行状态</h2></div><div class="queueActions"><button id="pauseButton" class="secondary" onclick="queueAction('pause')">暂停下一家</button><button class="ghost" onclick="queueAction('clear_completed')">清理完成记录</button><button class="ghost" onclick="openOutput()">打开结果文件夹</button></div></div>
      <div id="metrics" class="metrics"></div>
      <div class="hint">每次重新启动网页版，历史“运行失败”和“校验未通过”记录会自动清零；已完成、排队中和正常运行记录不受影响。</div>
      <div id="queueContent"><div class="empty">正在读取队列状态…</div></div>
    </section>
  </main>
<script>
  const esc = value => String(value ?? '').replace(/[&<>\"']/g, ch => ({{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',"'":'&#39;'}}[ch]));
  async function chooseFolder(inputId,url) {{ const r=await fetch(url); const d=await r.json(); if(!r.ok) return alert(d.error||'已取消'); document.getElementById(inputId).value=d.path||''; }}
  async function queueAction(action,item='') {{ const body=new URLSearchParams({{action,item_id:item}}); const r=await fetch('/batch-queue/action',{{method:'POST',headers:{{'Content-Type':'application/x-www-form-urlencoded'}},body}}); const d=await r.json(); if(!r.ok) alert(d.error||'操作失败'); await poll(); }}
  async function openOutput() {{ const r=await fetch('/batch-queue/open-output',{{method:'POST'}}); const d=await r.json(); if(!r.ok) alert(d.error||'无法打开文件夹'); }}
  const labels={{queued:'排队中',running:'运行中',complete:'已完成',failed:'运行失败',invalid:'校验未通过'}};
  function taskButtons(item) {{
    const id=esc(item.id); let b='';
    if(item.state==='queued') b=`<button class="ghost" onclick="queueAction('move_up','${{id}}')">上移</button><button class="ghost" onclick="queueAction('move_down','${{id}}')">下移</button><button class="danger" onclick="queueAction('remove','${{id}}')">移出</button>`;
    if(['failed','invalid','complete'].includes(item.state)) b+=`<button class="secondary" onclick="queueAction('retry','${{id}}')">重新排队</button>`;
    if(item.result_url) b+=`<a href="${{esc(item.result_url)}}" style="text-decoration:none"><button>查看结果</button></a>`;
    return b ? `<div class="taskButtons">${{b}}</div>` : '';
  }}
  function taskCard(item) {{ const progress=Number(item.progress||0); const live=item.live_message||item.message||''; const pricingMode=item.fmcg_net_margin_floor_mode==='disabled'?'净利率不兜底版':'净利率兜底版'; const outputs=Array.isArray(item.outputs)&&item.outputs.length?`<div class="meta">已保存：${{item.outputs.map(v=>esc(v.split(/[\\/]/).pop())).join('；')}}</div>`:''; return `<article class="task ${{esc(item.state)}}"><div class="taskTop"><div><div class="taskName">${{esc(item.store_name||item.folder_name)}}</div><div class="meta">${{esc(item.city||'待识别')}} · ${{esc((item.competitors||[]).join('、')||'竞对待识别')}} · ${{pricingMode}}</div></div><span class="badge ${{esc(item.state)}}">${{labels[item.state]||esc(item.state)}}</span></div>${{item.state==='running'?`<div class="progress"><i style="width:${{progress}}%"></i></div><div class="meta">${{esc(item.stage_label)}} · ${{progress}}% · ${{esc(live)}}</div>`:`<div class="meta">${{esc(live)}}</div>`}}${{item.error?`<div class="errorText">${{esc(item.error)}}</div>`:''}}${{outputs}}${{taskButtons(item)}}</article>`; }}
  async function poll() {{
    const r=await fetch('/batch-queue/status',{{cache:'no-store'}}); if(!r.ok) return; const d=await r.json(); const c=d.counts||{{}};
    document.getElementById('metrics').innerHTML=`<div class="metric"><strong>${{c.running||0}}</strong><span>正在运行</span></div><div class="metric"><strong>${{c.queued||0}}</strong><span>等待队列</span></div><div class="metric"><strong>${{c.complete||0}}</strong><span>已完成</span></div><div class="metric"><strong>${{(c.failed||0)+(c.invalid||0)}}</strong><span>异常记录</span></div>`;
    const pause=document.getElementById('pauseButton'); pause.textContent=d.paused?'继续队列':'暂停下一家'; pause.onclick=()=>queueAction(d.paused?'resume':'pause');
    const items=d.items||[]; const groups=[['正在运行',items.filter(x=>x.state==='running')],['等待队列',items.filter(x=>x.state==='queued')],['已完成',items.filter(x=>x.state==='complete')],['异常与未通过',items.filter(x=>['failed','invalid'].includes(x.state))]];
    document.getElementById('queueContent').innerHTML=groups.map(([name,list])=>`<div class="sectionTitle"><span>${{name}}</span><span>${{list.length}}</span></div>${{list.length?list.map(taskCard).join(''):'<div class="empty">暂无记录</div>'}}`).join('');
  }}
  poll(); setInterval(poll,3000);
</script>
</body></html>""".encode("utf-8")


class Handler(BaseHTTPRequestHandler):
    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        query = parse_qs(parsed.query)
        if parsed.path == "/batch-queue/status":
            self.respond_json(batch_queue_snapshot())
            return
        if parsed.path == "/batch-queue":
            self.respond_html(batch_queue_page())
            return
        if parsed.path == "/choose-input-folder":
            self.choose_source_folder()
            return
        if parsed.path.startswith("/job-status/"):
            job_id = parsed.path.removeprefix("/job-status/").strip("/")
            status = load_job_status(job_id)
            if status is None:
                self.respond_json(
                    {"state": "missing", "message": "没有找到该任务状态"},
                    status=HTTPStatus.NOT_FOUND,
                )
            else:
                self.respond_json(status)
            return
        if parsed.path == "/multi-progress":
            job_id = query.get("job", [""])[0]
            if load_job_status(job_id) is None:
                self.respond_html(
                    html_page(
                        tool="multi",
                        message="没有找到该任务，可能尚未提交或任务编号已失效。",
                        is_error=True,
                    ),
                    status=HTTPStatus.NOT_FOUND,
                )
            else:
                self.respond_html(multi_progress_page(job_id))
            return
        if parsed.path == "/multi-result":
            job_id = query.get("job", [""])[0]
            try:
                self.respond_html(multi_result_page(job_id))
            except Exception as exc:
                self.respond_html(
                    html_page(tool="multi", message=str(exc), is_error=True),
                    status=HTTPStatus.BAD_REQUEST,
                )
            return
        tool = normalize_tool(query.get("tool", ["multi"])[0])
        multi_stage = query.get("stage", ["base"])[0]
        source_job_id = query.get("source_job", [""])[0]
        source_filename = safe_filename(query.get("source_file", [""])[0]) if query.get("source_file") else ""
        resume_job_id = query.get("resume_job", [""])[0]
        resume_config: dict[str, object] = {}
        if re.fullmatch(r"[0-9a-f]{32}", resume_job_id):
            resume_config = load_multi_draft(resume_job_id)
            if not resume_config:
                resume_job_id = ""
        else:
            resume_job_id = ""
        if not re.fullmatch(r"[0-9a-f]{32}", source_job_id):
            source_job_id = ""
            source_filename = ""
        if parsed.path == "/":
            self.respond_html(
                html_page(
                    tool=tool,
                    multi_stage=multi_stage,
                    source_job_id=source_job_id,
                    source_filename=source_filename,
                    resume_job_id=resume_job_id,
                    resume_config=resume_config,
                )
            )
            return
        if parsed.path == "/run-multi":
            self.respond_html(
                html_page(
                    tool="multi",
                    message="请先上传我方四类数据和至少一个竞对商圈商品池。",
                    is_error=True,
                )
            )
            return
        if parsed.path == "/run-multi-all":
            self.respond_html(
                html_page(
                    tool="multi",
                    message="请先上传我方四类数据和至少一个竞对商圈商品池。",
                    is_error=True,
                )
            )
            return
        if parsed.path == "/run-multi-spu":
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="spu",
                    message="请先上传基础商品池与商品组 Excel，或从第一步结果进入。",
                    is_error=True,
                )
            )
            return
        if parsed.path == "/run-multi-roles":
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="roles",
                    message="请先上传完整 SPU 标签 Excel，或从第二步结果进入。",
                    is_error=True,
                )
            )
            return
        if parsed.path == "/run-multi-pricing":
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="pricing",
                    message="请先上传完整商品组角色 Excel，或从第三步结果进入。",
                    is_error=True,
                )
            )
            return
        if parsed.path == "/run-pipeline":
            self.respond_html(html_page(tool="pipeline", message="请先把前 5 个 .xlsx 文件选齐，再点击开始全流程测算；输入项6可不传。", is_error=True))
            return
        if parsed.path == "/calculate":
            self.respond_html(html_page(tool="pricing", message="请先选择 .xlsx 文件，再点击开始测算。", is_error=True))
            return
        if parsed.path == "/match-competitor":
            self.respond_html(html_page(tool="match", message="请先把 3 个 .xlsx 文件选齐，再点击开始匹配。", is_error=True))
            return
        if parsed.path == "/favicon.ico":
            self.send_response(HTTPStatus.NO_CONTENT)
            self.end_headers()
            return
        if parsed.path == "/choose-folder":
            self.choose_folder()
            return
        if parsed.path.startswith("/download/"):
            self.serve_download(parsed.path)
            return
        self.send_error(HTTPStatus.NOT_FOUND, "Not found")

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path == "/batch-queue/enqueue":
            self.handle_batch_queue_enqueue()
            return
        if parsed.path == "/batch-queue/action":
            self.handle_batch_queue_action()
            return
        if parsed.path == "/batch-queue/open-output":
            self.handle_batch_queue_open_output()
            return
        if parsed.path.startswith("/save/"):
            self.handle_save(parsed.path)
            return
        if parsed.path == "/run-multi":
            self.handle_multi_competitor()
            return
        if parsed.path == "/run-multi-all":
            self.handle_multi_all()
            return
        if parsed.path == "/run-multi-spu":
            self.handle_multi_spu()
            return
        if parsed.path == "/run-multi-roles":
            self.handle_multi_roles()
            return
        if parsed.path == "/run-multi-pricing":
            self.handle_multi_pricing()
            return
        if parsed.path == "/run-pipeline":
            self.handle_pipeline()
            return
        if parsed.path == "/calculate":
            self.handle_pricing_calculation()
            return
        if parsed.path == "/match-competitor":
            self.handle_module1_matching()
            return
        if parsed.path != "/calculate":
            self.send_error(HTTPStatus.NOT_FOUND, "Not found")
            return

    def parse_form(self) -> cgi.FieldStorage:
        return cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={
                "REQUEST_METHOD": "POST",
                "CONTENT_TYPE": self.headers.get("Content-Type", ""),
                "CONTENT_LENGTH": self.headers.get("Content-Length", "0"),
            },
        )

    def extract_uploaded_file(self, form: cgi.FieldStorage, field_name: str, label: str) -> tuple[cgi.FieldStorage, str]:
        file_item = form[field_name] if field_name in form else None
        if file_item is None or not getattr(file_item, "filename", ""):
            raise ValueError(f"请先上传{label}")

        filename = safe_filename(file_item.filename)
        if not filename.lower().endswith(".xlsx"):
            raise ValueError(f"{label}请上传 .xlsx 格式的 Excel 文件")
        return file_item, filename

    def extract_optional_uploaded_file(self, form: cgi.FieldStorage, field_name: str, label: str) -> tuple[cgi.FieldStorage | None, str]:
        file_item = form[field_name] if field_name in form else None
        if file_item is None or not getattr(file_item, "filename", ""):
            return None, ""
        filename = safe_filename(file_item.filename)
        if not filename.lower().endswith(".xlsx"):
            raise ValueError(f"{label}请上传 .xlsx 格式的 Excel 文件")
        return file_item, filename

    def extract_optional_uploaded_files(
        self,
        form: cgi.FieldStorage,
        field_name: str,
        label: str,
        *,
        ignore_other_extensions: bool = False,
    ) -> list[tuple[cgi.FieldStorage, str]]:
        if field_name not in form:
            return []
        raw_items = form[field_name]
        items = raw_items if isinstance(raw_items, list) else [raw_items]
        result: list[tuple[cgi.FieldStorage, str]] = []
        for item in items:
            if not getattr(item, "filename", ""):
                continue
            filename = safe_filename(item.filename)
            if not filename.lower().endswith(".xlsx"):
                if ignore_other_extensions:
                    continue
                raise ValueError(f"{label}请上传 .xlsx 格式的 Excel 文件")
            result.append((item, filename))
        return result

    @staticmethod
    def save_upload(
        item: cgi.FieldStorage,
        job_dir: Path,
        filename: str,
        prefix: str,
    ) -> Path:
        target = job_dir / f"{prefix}_{safe_filename(filename)}"
        counter = 2
        while target.exists():
            target = job_dir / f"{prefix}_{counter}_{safe_filename(filename)}"
            counter += 1
        with target.open("wb") as file_handle:
            shutil.copyfileobj(item.file, file_handle)
        return target

    def prepare_multi_job(
        self,
        form: cgi.FieldStorage,
    ) -> tuple[str, Path, dict[str, object]]:
        requested_job = str(form.getfirst("resume_job", "")).strip()
        if re.fullmatch(r"[0-9a-f]{32}", requested_job):
            requested_dir = JOBS_DIR / requested_job
            draft = load_multi_draft(requested_job)
            if requested_dir.is_dir() and draft:
                return requested_job, requested_dir, draft

        job_id = uuid.uuid4().hex
        job_dir = JOBS_DIR / job_id
        job_dir.mkdir(parents=True, exist_ok=True)
        return job_id, job_dir, {}

    def capture_multi_draft(
        self,
        form: cgi.FieldStorage,
        job_dir: Path,
        previous: dict[str, object],
        *,
        require_searchwords: bool,
    ) -> dict[str, object]:
        config = dict(previous)
        config.update(
            {
                "output_format": str(
                    form.getfirst(
                        "output_format",
                        config.get("output_format", DEFAULT_MULTI_OUTPUT_FORMAT),
                    )
                ).strip(),
                "fmcg_net_margin_floor_mode": normalize_fmcg_net_margin_floor_mode(
                    form.getfirst(
                        "fmcg_net_margin_floor_mode",
                        config.get(
                            "fmcg_net_margin_floor_mode",
                            DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
                        ),
                    )
                ),
            }
        )
        config.pop("own_brand", None)
        config.pop("store_name", None)

        try:
            batch_items = self.extract_optional_uploaded_files(
                form,
                BATCH_UPLOAD_FIELD,
                "门店数据文件夹",
                ignore_other_extensions=True,
            )
            if batch_items:
                batch_paths = [
                    self.save_upload(
                        item,
                        job_dir,
                        filename,
                        f"batch_{index:03d}",
                    )
                    for index, (item, filename) in enumerate(batch_items, start=1)
                ]
                classified = classify_batch_upload_paths(batch_paths)
                classified_singles = dict(classified["single"])
                classified_business = dict(classified["business"])
                for field_name in MULTI_SINGLE_UPLOADS:
                    config.pop(field_name, None)
                for field_name, path in classified_singles.items():
                    config[field_name] = str(path)
                config["business_pools"] = {
                    brand: {"path": str(path), "store_name": brand}
                    for brand, path in classified_business.items()
                }
                config["batch_upload_summary"] = {
                    "recognized_single": {
                        field_name: path.name
                        for field_name, path in classified_singles.items()
                    },
                    "recognized_business": {
                        brand: path.name
                        for brand, path in classified_business.items()
                    },
                    "ignored": [path.name for path in classified["ignored"]],
                }

            for field_name, label in MULTI_SINGLE_UPLOADS.items():
                if str(form.getfirst(f"clear_{field_name}", "")).strip() == "1":
                    config.pop(field_name, None)
                item, filename = self.extract_optional_uploaded_file(
                    form,
                    field_name,
                    label,
                )
                if item is not None:
                    config[field_name] = str(
                        self.save_upload(item, job_dir, filename, field_name)
                    )

            config["baseline_pools"] = builtin_baseline_pools()
            previous_business = config.get("business_pools", {})
            business_pools = dict(previous_business) if isinstance(previous_business, dict) else {}
            for brand, key in COMPETITOR_FIELDS.items():
                business_item, business_name = self.extract_optional_uploaded_file(
                    form,
                    f"{key}_business",
                    f"{brand}本次商圈商品池",
                )
                old_entry = business_pools.get(brand, {})
                entry = dict(old_entry) if isinstance(old_entry, dict) else {}
                if str(form.getfirst(f"clear_{key}_business", "")).strip() == "1":
                    entry.pop("path", None)
                if business_item is not None:
                    entry["path"] = str(
                        self.save_upload(
                            business_item,
                            job_dir,
                            business_name,
                            f"{key}_business",
                        )
                    )
                entry["store_name"] = (
                    str(form.getfirst(f"{key}_store", entry.get("store_name", brand))).strip()
                    or brand
                )
                if retained_file(entry.get("path")):
                    business_pools[brand] = entry
                else:
                    business_pools.pop(brand, None)

            config["business_pools"] = business_pools
            for field_name, meta in MULTI_INTERNAL_INPUTS.items():
                internal_path = available_internal_input(field_name)
                if internal_path is None:
                    raise ValueError(
                        f"运行数据包中的{meta['label']}缺失，请先安装完整数据包"
                    )
                config[field_name] = str(internal_path)
        finally:
            (job_dir / MULTI_DRAFT_FILENAME).write_text(
                json.dumps(config, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

        if config.get("output_format") not in MULTI_OUTPUT_FORMAT_LABELS:
            raise ValueError("输出格式只能选择耐用上传版、简化版或详细版")
        config["fmcg_net_margin_floor_mode"] = normalize_fmcg_net_margin_floor_mode(
            config.get(
                "fmcg_net_margin_floor_mode",
                DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
            )
        )

        required_names = ["own_base", "orders", "activities", "statuses"]
        missing = [
            MULTI_SINGLE_UPLOADS[field_name]
            for field_name in required_names
            if not retained_file(config.get(field_name))
        ]
        if missing:
            raise ValueError(f"请上传：{'、'.join(missing)}")
        order_path = Path(str(config["orders"]))
        config["city"] = infer_city_from_order_file(order_path)
        config["store_name"] = infer_store_name_from_order_file(order_path)
        config["own_brand"] = infer_own_brand_from_order_file(order_path)

        business_pools = config.get("business_pools", {})
        valid_business = {
            brand: entry
            for brand, entry in business_pools.items()
            if isinstance(entry, dict) and retained_file(entry.get("path"))
        } if isinstance(business_pools, dict) else {}
        if not valid_business:
            raise ValueError("请至少上传一个竞对品牌的本次商圈商品池")
        config["business_pools"] = valid_business
        (job_dir / MULTI_DRAFT_FILENAME).write_text(
            json.dumps(config, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return config

    def handle_multi_all(self) -> None:
        job_id = ""
        job_dir: Path | None = None
        config: dict[str, object] = {}
        try:
            form = self.parse_form()
            requested_output_format = str(
                form.getfirst("output_format", "")
            ).strip()
            if not requested_output_format:
                requested_job = str(form.getfirst("resume_job", "")).strip()
                previous_draft = (
                    load_multi_draft(requested_job)
                    if re.fullmatch(r"[0-9a-f]{32}", requested_job)
                    else {}
                )
                requested_output_format = str(
                    previous_draft.get(
                        "output_format", DEFAULT_MULTI_OUTPUT_FORMAT
                    )
                ).strip()
            require_runtime_assets(
                requested_output_format,
                expected_version=EXPECTED_RUNTIME_VERSION,
            )
            job_id, job_dir, previous = self.prepare_multi_job(form)
            config = self.capture_multi_draft(
                form,
                job_dir,
                previous,
                require_searchwords=True,
            )
            own_brand = str(config["own_brand"])
            city = str(config["city"])
            store_name = str(config["store_name"])
            output_format = str(config["output_format"])
            searchwords_path = Path(str(config["searchwords_workbook"]))
            business_pools = dict(config["business_pools"])
            config_path = job_dir / MULTI_DRAFT_FILENAME
            stamp = delivery_timestamp()
            config["delivery_stamp"] = stamp
            config["delivery_version"] = MULTI_OUTPUT_FORMAT_LABELS[output_format]
            config_path.write_text(
                json.dumps(config, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            output_name = delivery_output_name(store_name, output_format, stamp)
            audit_name = safe_filename(f"{store_name}_后台审计_{stamp}.xlsx")
            summary_name = "multi_all_summary.json"
            output_path = job_dir / output_name
            audit_path = job_dir / audit_name
            summary_path = job_dir / summary_name
            estimates = historical_multi_stage_estimates()
            started_at = time.time()
            overall_expected = 15.0 + sum(estimates.values())
            write_job_status(
                job_dir,
                tool="multi",
                state="running",
                message="附件已保存，正在校验输入文件",
                stage_key="upload",
                stage_label="上传与校验",
                stage_index=1,
                stage_total=6,
                percent=3,
                stage_start_percent=0,
                stage_end_percent=8,
                started_at_epoch=started_at,
                stage_started_at_epoch=started_at,
                stage_expected_seconds=15.0,
                overall_expected_seconds=overall_expected,
            )
            worker = threading.Thread(
                target=run_multi_all_background,
                kwargs={
                    "job_id": job_id,
                    "job_dir": job_dir,
                    "config_path": config_path,
                    "searchwords_path": searchwords_path,
                    "output_path": output_path,
                    "audit_path": audit_path,
                    "own_brand": own_brand,
                    "city": city,
                    "summary_path": summary_path,
                    "estimates": estimates,
                },
                daemon=True,
                name=f"multi-all-{job_id[:8]}",
            )
            worker.start()
            self.send_response(HTTPStatus.SEE_OTHER)
            self.send_header("Location", f"/multi-progress?job={job_id}")
            self.end_headers()
        except Exception as exc:
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="base",
                    message=f"一键完整流程已停止：{exc}",
                    is_error=True,
                    resume_job_id=job_id if job_dir else "",
                    resume_config=config or (load_multi_draft(job_id) if job_id else {}),
                ),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_multi_competitor(self) -> None:
        job_id = ""
        job_dir: Path | None = None
        config: dict[str, object] = {}
        try:
            form = self.parse_form()
            job_id, job_dir, previous = self.prepare_multi_job(form)
            config = self.capture_multi_draft(
                form,
                job_dir,
                previous,
                require_searchwords=False,
            )
            own_brand = str(config["own_brand"])
            city = str(config["city"])
            store_name = str(config["store_name"])
            business_pools = dict(config["business_pools"])
            config_path = job_dir / MULTI_DRAFT_FILENAME
            output_name = safe_filename(
                f"{own_brand}_{city}_{store_name}_多竞对基础商品池商品组.xlsx"
            )
            output_path = job_dir / output_name
            execution = subprocess.run(
                [
                    str(PYTHON),
                    str(MULTI_COMPETITOR_SCRIPT),
                    str(config_path),
                    str(output_path),
                ],
                cwd=str(ROOT),
                env={**os.environ, "PYTHONPATH": str(ROOT)},
                text=True,
                capture_output=True,
                timeout=900,
                check=False,
            )
            if execution.returncode != 0:
                raw_error = (
                    execution.stderr.strip()
                    or execution.stdout.strip()
                    or "多竞对基础数据生成失败"
                )
                error_lines = [line.strip() for line in raw_error.splitlines() if line.strip()]
                readable_error = error_lines[-1] if error_lines else raw_error
                readable_error = re.sub(
                    r"^(?:ValueError|RuntimeError):\s*",
                    "",
                    readable_error,
                )
                raise RuntimeError(
                    f"基础数据没有生成：{readable_error}"
                )
            if not output_path.exists():
                raise RuntimeError("多竞对基础数据 Excel 没有生成")

            competitor_names = "、".join(business_pools)
            sheet_count = 2 + len(business_pools) * 2
            summary_path = job_dir / "multi_competitor_summary.json"
            activity_note = ""
            if summary_path.exists():
                summary = json.loads(summary_path.read_text(encoding="utf-8"))
                activity_warning = str(
                    summary.get("own", {}).get("activity_warning", "")
                ).strip()
                if activity_warning:
                    activity_note = f" 活动价输入提示：{activity_warning}"
            message = (
                f"基础数据生成完成：我方品牌 {own_brand}，城市 {city}，"
                f"参与竞对 {competitor_names}，共 {sheet_count} 个 sheet。"
                "本次没有改写 SPU、商品组角色或活动价。"
                f"{activity_note}"
            )
            self.respond_html(
                html_page(
                    tool="multi",
                    message=message,
                    result_cards=[
                        {
                            "label": "多竞对基础商品池与商品组",
                            "save_url": f"/save/{job_id}/{output_path.name}",
                            "download_url": f"/download/{job_id}/{output_path.name}",
                            "default_filename": output_path.name,
                            "save_button_text": "保存基础数据 Excel",
                            "continue_url": (
                                f"/?tool=multi&stage=spu&source_job={job_id}"
                                f"&source_file={quote(output_path.name)}"
                            ),
                            "continue_text": "进入第 2 步：完整 SPU 标签",
                        }
                    ],
                )
            )
        except Exception as exc:
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="base",
                    message=str(exc),
                    is_error=True,
                    resume_job_id=job_id if job_dir else "",
                    resume_config=config or (load_multi_draft(job_id) if job_id else {}),
                ),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_multi_spu(self) -> None:
        try:
            form = self.parse_form()
            source_job = str(form.getfirst("source_job", "")).strip()
            source_file = safe_filename(str(form.getfirst("source_file", "")).strip())
            uploaded_item, uploaded_name = self.extract_optional_uploaded_file(
                form,
                "source_workbook",
                "基础商品池与商品组 Excel",
            )
            search_path = available_internal_input("searchwords_workbook")
            if search_path is None:
                raise ValueError(
                    "运行数据包中的北京搜索词与搜索需求底表缺失"
                )

            if uploaded_item is not None:
                job_id = uuid.uuid4().hex
                job_dir = JOBS_DIR / job_id
                job_dir.mkdir(parents=True, exist_ok=True)
                source_path = self.save_upload(
                    uploaded_item,
                    job_dir,
                    uploaded_name,
                    "source",
                )
            else:
                if not re.fullmatch(r"[0-9a-f]{32}", source_job) or not source_file:
                    raise ValueError("请上传基础商品池与商品组 Excel，或先完成第一步")
                source_path = JOBS_DIR / source_job / source_file
                if not source_path.exists():
                    raise ValueError("上一步基础数据文件不存在，请重新上传")
                job_id = uuid.uuid4().hex
                job_dir = JOBS_DIR / job_id
                job_dir.mkdir(parents=True, exist_ok=True)
            output_name = safe_filename(
                f"{source_path.stem}_完整SPU标签结果.xlsx"
            )
            output_path = job_dir / output_name
            execution = subprocess.run(
                [
                    str(PYTHON),
                    str(MULTI_SPU_SCRIPT),
                    str(source_path),
                    str(search_path),
                    str(output_path),
                ],
                cwd=str(ROOT),
                env={**os.environ, "PYTHONPATH": str(ROOT)},
                text=True,
                capture_output=True,
                timeout=3600,
                check=False,
            )
            if execution.returncode != 0:
                raise RuntimeError(
                    execution.stderr.strip()
                    or execution.stdout.strip()
                    or "完整 SPU prompt 执行失败"
                )
            if not output_path.exists():
                raise RuntimeError("SPU 标签结果 Excel 没有生成")

            result = json.loads(execution.stdout)
            competitors = "、".join(result.get("competitors", []))
            manifest = result.get("prompt_manifest", [])
            locked_lines = sum(int(row.get("行数", 0)) for row in manifest)
            message = (
                f"完整 SPU 标签执行完成：竞对 {competitors or '无'}。"
                f"四份正式 prompt 共 {locked_lines:,} 行已锁定；"
                "本阶段完整执行我方和竞对 SPU，商品组与活动价未提前运行。"
            )
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="spu",
                    message=message,
                    result_cards=[
                        {
                            "label": "完整 SPU 标签结果",
                            "save_url": f"/save/{job_id}/{output_path.name}",
                            "download_url": f"/download/{job_id}/{output_path.name}",
                            "default_filename": output_path.name,
                            "save_button_text": "保存 SPU 标签 Excel",
                            "continue_url": (
                                f"/?tool=multi&stage=roles&source_job={job_id}"
                                f"&source_file={quote(output_path.name)}"
                            ),
                            "continue_text": "进入第 3 步：完整商品组角色",
                        }
                    ],
                )
            )
        except Exception as exc:
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="spu",
                    message=str(exc),
                    is_error=True,
                ),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_multi_roles(self) -> None:
        try:
            form = self.parse_form()
            source_job = str(form.getfirst("source_job", "")).strip()
            source_file = safe_filename(str(form.getfirst("source_file", "")).strip())
            target_brand = str(form.getfirst("target_brand", "小仓生活")).strip()
            if target_brand not in {"小仓生活", "乐心宜"}:
                raise ValueError("本次测算品牌只能选择小仓生活或乐心宜")
            uploaded_item, uploaded_name = self.extract_optional_uploaded_file(
                form,
                "source_workbook",
                "完整 SPU 标签 Excel",
            )

            if uploaded_item is not None:
                job_id = uuid.uuid4().hex
                job_dir = JOBS_DIR / job_id
                job_dir.mkdir(parents=True, exist_ok=True)
                source_path = self.save_upload(
                    uploaded_item,
                    job_dir,
                    uploaded_name,
                    "source",
                )
            else:
                if not re.fullmatch(r"[0-9a-f]{32}", source_job) or not source_file:
                    raise ValueError("请上传完整 SPU 标签 Excel，或先完成第二步")
                source_path = JOBS_DIR / source_job / source_file
                if not source_path.exists():
                    raise ValueError("上一步 SPU 标签文件不存在，请重新上传")
                job_id = uuid.uuid4().hex
                job_dir = JOBS_DIR / job_id
                job_dir.mkdir(parents=True, exist_ok=True)

            output_name = safe_filename(
                f"{source_path.stem}_完整商品组角色结果.xlsx"
            )
            output_path = job_dir / output_name
            execution = subprocess.run(
                [
                    str(PYTHON),
                    str(MULTI_ROLES_SCRIPT),
                    str(source_path),
                    str(output_path),
                    target_brand,
                ],
                cwd=str(ROOT),
                env={**os.environ, "PYTHONPATH": str(ROOT)},
                text=True,
                capture_output=True,
                timeout=7200,
                check=False,
            )
            result = {}
            if execution.stdout.strip():
                try:
                    result = json.loads(execution.stdout)
                except json.JSONDecodeError:
                    result = {}
            if not output_path.exists():
                raise RuntimeError(
                    execution.stderr.strip()
                    or execution.stdout.strip()
                    or "完整商品组 prompt 执行失败"
                )

            gate_passed = bool(result.get("gate_passed"))
            counts = result.get("counts", {})
            roles = result.get("role_counts", {})
            message = (
                f"完整商品组规则执行完成：目标品牌 {target_brand}，"
                f"正式 Prompt {int(result.get('prompt_lines', 0)):,} 行原样锁定；"
                f"我方商品组 {int(counts.get('我方商品组', 0)):,} 个，"
                f"SPU {int(counts.get('全部SPU', 0)):,} 个。"
                f"角色分布：{json.dumps(roles, ensure_ascii=False)}。"
            )
            if not gate_passed:
                message += "质量门禁未全部通过，结果仅供排查，禁止进入活动价阶段。"

            card = {
                "label": "完整商品组角色结果",
                "save_url": f"/save/{job_id}/{output_path.name}",
                "download_url": f"/download/{job_id}/{output_path.name}",
                "default_filename": output_path.name,
                "save_button_text": "保存商品组角色 Excel",
            }
            if gate_passed:
                card.update(
                    {
                        "continue_url": (
                            f"/?tool=multi&stage=pricing&source_job={job_id}"
                            f"&source_file={quote(output_path.name)}"
                        ),
                        "continue_text": "进入第 4 步：完整多竞对活动价",
                    }
                )
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="roles",
                    message=message,
                    is_error=not gate_passed,
                    result_cards=[card],
                ),
                status=HTTPStatus.OK,
            )
        except Exception as exc:
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="roles",
                    message=str(exc),
                    is_error=True,
                ),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_multi_pricing(self) -> None:
        try:
            form = self.parse_form()
            source_job = str(form.getfirst("source_job", "")).strip()
            source_file_raw = str(form.getfirst("source_file", "")).strip()
            target_brand = str(form.getfirst("target_brand", "小仓生活")).strip()
            output_format = str(
                form.getfirst("output_format", DEFAULT_MULTI_OUTPUT_FORMAT)
            ).strip()
            fmcg_net_margin_floor_mode = normalize_fmcg_net_margin_floor_mode(
                form.getfirst(
                    "fmcg_net_margin_floor_mode",
                    DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
                )
            )
            if target_brand not in {"小仓生活", "乐心宜"}:
                raise ValueError("本次测算品牌只能选择小仓生活或乐心宜")
            if output_format not in MULTI_OUTPUT_FORMAT_LABELS:
                raise ValueError("输出格式只能选择耐用上传版、简化版或详细版")
            uploaded_item, uploaded_name = self.extract_optional_uploaded_file(
                form,
                "source_workbook",
                "完整商品组角色 Excel",
            )
            manual_item, manual_name = self.extract_optional_uploaded_file(
                form,
                "manual_activity_prices",
                "手动活动价",
            )

            if uploaded_item is not None:
                job_id = uuid.uuid4().hex
                job_dir = JOBS_DIR / job_id
                job_dir.mkdir(parents=True, exist_ok=True)
                source_path = self.save_upload(
                    uploaded_item,
                    job_dir,
                    uploaded_name,
                    "source",
                )
            else:
                if not re.fullmatch(r"[0-9a-f]{32}", source_job) or not source_file_raw:
                    raise ValueError("请上传完整商品组角色 Excel，或先完成第三步")
                source_file = safe_filename(source_file_raw)
                source_path = JOBS_DIR / source_job / source_file
                if not source_path.exists():
                    raise ValueError("上一步商品组角色文件不存在，请重新上传")
                job_id = uuid.uuid4().hex
                job_dir = JOBS_DIR / job_id
                job_dir.mkdir(parents=True, exist_ok=True)

            manual_path = (
                self.save_upload(
                    manual_item,
                    job_dir,
                    manual_name,
                    "manual_activity_prices",
                )
                if manual_item is not None
                else None
            )
            store_name = infer_store_name_from_result_workbook(source_path)
            city = infer_city_from_result_workbook(source_path)
            stamp = delivery_timestamp()
            output_name = delivery_output_name(store_name, output_format, stamp)
            audit_name = safe_filename(f"{store_name}_后台审计_{stamp}.xlsx")
            summary_name = "pricing_summary.json"
            output_path = job_dir / output_name
            audit_path = job_dir / audit_name
            summary_path = job_dir / summary_name
            beijing_activity_path = available_internal_input(
                "beijing_activity_prices"
            )
            if beijing_activity_path is None:
                raise ValueError("运行数据包中的北京活动价底表缺失")
            execution = subprocess.run(
                [
                    str(PYTHON),
                    str(MULTI_PRICING_SCRIPT),
                    str(source_path),
                    str(output_path),
                    str(audit_path),
                    target_brand,
                    city,
                    str(summary_path),
                    str(manual_path) if manual_path else "-",
                    output_format,
                    fmcg_net_margin_floor_mode,
                    str(beijing_activity_path),
                ],
                cwd=str(ROOT),
                env={**os.environ, "PYTHONPATH": str(ROOT)},
                text=True,
                capture_output=True,
                timeout=7200,
                check=False,
            )
            result: dict[str, object] = {}
            if summary_path.exists():
                result = json.loads(summary_path.read_text(encoding="utf-8"))
            elif execution.stdout.strip():
                try:
                    result = json.loads(execution.stdout.strip().splitlines()[-1])
                except json.JSONDecodeError:
                    result = {}
            direct_raw = str(
                result.get(
                    "durable_upload_output"
                    if output_format == "durable_upload"
                    else "simplified_output",
                    "",
                )
            ).strip()
            expected_files_exist = (
                bool(direct_raw) and Path(direct_raw).is_file()
                if output_format in DIRECT_MULTI_OUTPUT_FORMATS
                else output_path.exists() and audit_path.exists()
            )
            if not expected_files_exist:
                raise RuntimeError(
                    execution.stderr.strip()
                    or execution.stdout.strip()
                    or "完整多竞对活动价 Prompt 执行失败"
                )

            gate_passed = bool(result.get("gate_passed"))
            prompt_lines = int(result.get("prompt_lines", 0) or 0)
            rule_failed = int(result.get("rule_failed_sku", 0) or 0)
            formula_errors = int(result.get("formula_error_count", 0) or 0)
            audit_formula_errors = int(
                result.get("audit_formula_error_count", 0) or 0
            )
            message = (
                f"完整多竞对活动价已计算：目标品牌 {target_brand}，城市 {city}；"
                f"净利率版本 {fmcg_net_margin_floor_label(fmcg_net_margin_floor_mode)}；"
                f"活动价 Prompt {prompt_lines:,} 行全文执行；"
                f"规则失败 SKU {rule_failed:,} 个，"
                f"运营结果公式错误 {formula_errors:,} 个，"
                f"审计结果公式错误 {audit_formula_errors:,} 个。"
            )
            if gate_passed:
                message += "质量门禁通过，结果可作为正式运营结果。"
            else:
                message += "质量门禁未通过，结果仅供排查，禁止作为正式运营结果。"

            if output_format in DIRECT_MULTI_OUTPUT_FORMATS:
                direct_path = Path(direct_raw) if direct_raw else Path()
                version_label = MULTI_OUTPUT_FORMAT_LABELS[output_format]
                if not direct_raw or not direct_path.is_file():
                    raise RuntimeError(f"活动价{version_label} Excel 没有生成")
                cards = [
                    {
                        "label": (
                            "耐用活动价上传版"
                            if output_format == "durable_upload"
                            else "活动价简化版"
                        ),
                        "save_url": f"/save/{job_id}/{direct_path.name}",
                        "download_url": f"/download/{job_id}/{direct_path.name}",
                        "default_filename": direct_path.name,
                        "save_button_text": f"保存{version_label} Excel",
                    }
                ]
            else:
                cards = [
                    {
                        "label": "完整多竞对活动价运营结果",
                        "save_url": f"/save/{job_id}/{output_path.name}",
                        "download_url": f"/download/{job_id}/{output_path.name}",
                        "default_filename": output_path.name,
                        "save_button_text": "保存运营结果 Excel",
                    },
                    {
                        "label": "完整 SKU 对标与活动价规则审计",
                        "save_url": f"/save/{job_id}/{audit_path.name}",
                        "download_url": f"/download/{job_id}/{audit_path.name}",
                        "default_filename": audit_path.name,
                        "save_button_text": "保存后台审计 Excel",
                    },
                ]
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="pricing",
                    message=message,
                    is_error=not gate_passed,
                    result_cards=cards,
                ),
                status=HTTPStatus.OK,
            )
        except Exception as exc:
            self.respond_html(
                html_page(
                    tool="multi",
                    multi_stage="pricing",
                    message=str(exc),
                    is_error=True,
                ),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_pricing_calculation(self) -> None:
        try:
            form = self.parse_form()
            file_item, filename = self.extract_uploaded_file(form, "file", "Excel 文件")

            job_id = uuid.uuid4().hex
            job_dir = JOBS_DIR / job_id
            job_dir.mkdir(parents=True, exist_ok=True)
            input_path = job_dir / filename
            with input_path.open("wb") as f:
                shutil.copyfileobj(file_item.file, f)

            stem = Path(filename).stem
            output_name = safe_filename(f"{stem}-活动价测算结果.xlsx")
            output_path, meta = run_calculation(input_path, job_dir, output_name)
            download_url = f"/download/{job_id}/{output_path.name}"
            save_url = f"/save/{job_id}/{output_path.name}"
            rows = meta.get("rows", "")
            calculated = meta.get("calculated", "")
            message = f"计算完成。输出行数：{rows}；已计算：{calculated}。请选择保存目录后保存结果 Excel。"
            self.respond_html(
                html_page(
                    tool="pricing",
                    message=message,
                    download_url=download_url,
                    save_url=save_url,
                    default_filename=output_path.name,
                )
            )
        except Exception as exc:
            self.respond_html(
                html_page(tool="pricing", message=str(exc), is_error=True),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_pipeline(self) -> None:
        try:
            form = self.parse_form()
            input1_item, input1_name = self.extract_uploaded_file(form, "input1_file", "输入项1：历史竞对匹配数据")
            input2_item, input2_name = self.extract_uploaded_file(form, "input2_file", "输入项2：同商圈竞对门店原始数据")
            input3_item, input3_name = self.extract_uploaded_file(form, "input3_file", "输入项3：门店基准值")
            input4_item, input4_name = self.extract_uploaded_file(form, "input4_file", "输入项4：我方活动价更新表")
            input5_item, input5_name = self.extract_uploaded_file(form, "input5_file", "输入项5：我方交易额/销量/订单量更新表")
            input6_item, input6_name = self.extract_optional_uploaded_file(form, "input6_file", "输入项6：手动覆盖商品编码")

            job_id = uuid.uuid4().hex
            job_dir = JOBS_DIR / job_id
            job_dir.mkdir(parents=True, exist_ok=True)
            input1_path = job_dir / input1_name
            input2_path = job_dir / input2_name
            input3_path = job_dir / input3_name
            input4_path = job_dir / input4_name
            input5_path = job_dir / input5_name
            input6_path = job_dir / input6_name if input6_name else None
            with input1_path.open("wb") as f:
                shutil.copyfileobj(input1_item.file, f)
            with input2_path.open("wb") as f:
                shutil.copyfileobj(input2_item.file, f)
            with input3_path.open("wb") as f:
                shutil.copyfileobj(input3_item.file, f)
            with input4_path.open("wb") as f:
                shutil.copyfileobj(input4_item.file, f)
            with input5_path.open("wb") as f:
                shutil.copyfileobj(input5_item.file, f)
            if input6_item is not None and input6_path is not None:
                with input6_path.open("wb") as f:
                    shutil.copyfileobj(input6_item.file, f)

            manual_overrides = load_manual_overrides_from_excel(input6_path) if input6_path is not None else {}

            updated_input3_path, update_meta = build_updated_input3(
                input3_path=input3_path,
                input4_path=input4_path,
                input5_path=input5_path,
                job_dir=job_dir,
            )

            stem = Path(input2_name).stem
            match_output_name = safe_filename(f"{stem}-竞对数据匹配结果.xlsx")
            pricing_output_name = safe_filename(f"{stem}-活动价测算结果.xlsx")
            activity_output_name = safe_filename(f"{stem}-活动表.xlsx")
            match_output_path, match_meta, pricing_output_path, pricing_meta = run_pipeline(
                input1_path=input1_path,
                input2_path=input2_path,
                input3_path=updated_input3_path,
                job_dir=job_dir,
                match_output_name=match_output_name,
                pricing_output_name=pricing_output_name,
            )
            activity_output_path = build_activity_sheet(
                pricing_output_path=pricing_output_path,
                job_dir=job_dir,
                output_name=activity_output_name,
                manual_overrides=manual_overrides,
            )

            message = (
                f"全流程测算完成。输入项3更新行数：{update_meta.get('rows', '')}；"
                f"命中输入项4活动价：{update_meta.get('activity_hits', '')}；"
                f"命中输入项5经营数据：{update_meta.get('metric_hits', '')}；"
                f"中间匹配底表行数：{match_meta.get('full_rows', '')}；"
                f"命中输入项3商品池：{match_meta.get('pool_hit', '')}；"
                f"最终测算输出行数：{pricing_meta.get('rows', '')}；"
                f"已计算：{pricing_meta.get('calculated', '')}。"
                "下方分别保存测算结果和活动表。"
            )
            result_cards = [
                {
                    "label": "测算结果表",
                    "save_url": f"/save/{job_id}/{pricing_output_path.name}",
                    "download_url": f"/download/{job_id}/{pricing_output_path.name}",
                    "default_filename": pricing_output_path.name,
                    "save_button_text": "保存最终测算结果 Excel",
                },
                {
                    "label": "活动表",
                    "save_url": f"/save/{job_id}/{activity_output_path.name}",
                    "download_url": f"/download/{job_id}/{activity_output_path.name}",
                    "default_filename": activity_output_path.name,
                    "save_button_text": "保存活动表 Excel",
                },
            ]
            self.respond_html(
                html_page(
                    tool="pipeline",
                    message=message,
                    result_cards=result_cards,
                )
            )
        except Exception as exc:
            self.respond_html(
                html_page(tool="pipeline", message=str(exc), is_error=True),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_module1_matching(self) -> None:
        try:
            form = self.parse_form()
            input1_item, input1_name = self.extract_uploaded_file(form, "input1_file", "输入项1：历史竞对匹配数据")
            input2_item, input2_name = self.extract_uploaded_file(form, "input2_file", "输入项2：同商圈竞对门店原始数据")
            input3_item, input3_name = self.extract_uploaded_file(form, "input3_file", "输入项3：门店基准值")

            job_id = uuid.uuid4().hex
            job_dir = JOBS_DIR / job_id
            job_dir.mkdir(parents=True, exist_ok=True)
            input1_path = job_dir / input1_name
            input2_path = job_dir / input2_name
            input3_path = job_dir / input3_name
            with input1_path.open("wb") as f:
                shutil.copyfileobj(input1_item.file, f)
            with input2_path.open("wb") as f:
                shutil.copyfileobj(input2_item.file, f)
            with input3_path.open("wb") as f:
                shutil.copyfileobj(input3_item.file, f)

            stem = Path(input2_name).stem
            output_name = safe_filename(f"{stem}-竞对数据匹配结果.xlsx")
            output_path, meta = run_module1_matching(input1_path, input2_path, input3_path, job_dir, output_name)
            download_url = f"/download/{job_id}/{output_path.name}"
            save_url = f"/save/{job_id}/{output_path.name}"
            rows = meta.get("rows", "")
            matched = meta.get("matched", "")
            pool_hit = meta.get("pool_hit", "")
            full_rows = meta.get("full_rows", "")
            my_base_rows = meta.get("my_base_rows", "")
            message = (
                f"匹配完成。完整竞对底表行数：{full_rows}；我方门店同商圈匹配数据：{rows}；"
                f"成功回填我方商品编码：{matched}；命中输入项3商品池：{pool_hit}；"
                f"我方基准值数据：{my_base_rows}。请选择保存目录后保存结果 Excel。"
            )
            self.respond_html(
                html_page(
                    tool="match",
                    message=message,
                    download_url=download_url,
                    save_url=save_url,
                    default_filename=output_path.name,
                )
            )
        except Exception as exc:
            self.respond_html(
                html_page(tool="match", message=str(exc), is_error=True),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_batch_queue_enqueue(self) -> None:
        try:
            form = self.parse_form()
            source_root = Path(str(form.getfirst("source_root", "")).strip()).expanduser()
            output_dir = Path(str(form.getfirst("output_dir", "")).strip()).expanduser()
            output_format = str(
                form.getfirst("output_format", DEFAULT_MULTI_OUTPUT_FORMAT)
            ).strip()
            require_runtime_assets(
                output_format,
                expected_version=EXPECTED_RUNTIME_VERSION,
            )
            result = enqueue_batch_folders(
                source_root,
                output_dir,
                output_format=output_format,
                fmcg_net_margin_floor_mode=str(
                    form.getfirst(
                        "fmcg_net_margin_floor_mode",
                        DEFAULT_FMCG_NET_MARGIN_FLOOR_MODE,
                    )
                ).strip(),
            )
            message = (
                f"已加入 {result['added']} 家门店；校验未通过 {result['invalid']} 家；"
                f"重复跳过 {result['skipped']} 家。队列会按顺序自动运行。"
            )
            self.respond_html(batch_queue_page(message))
        except Exception as exc:
            self.respond_html(
                batch_queue_page(str(exc), is_error=True),
                status=HTTPStatus.BAD_REQUEST,
            )

    def handle_batch_queue_action(self) -> None:
        try:
            form = self.parse_form()
            message = apply_batch_queue_action(
                str(form.getfirst("action", "")).strip(),
                str(form.getfirst("item_id", "")).strip(),
            )
            self.respond_json({"ok": True, "message": message})
        except Exception as exc:
            self.respond_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)

    def handle_batch_queue_open_output(self) -> None:
        try:
            state = load_batch_queue_state()
            folder = safe_output_dir(str(state.get("output_dir", "")))
            if sys.platform == "darwin":
                command = ["open", str(folder)]
            elif os.name == "nt":
                command = ["explorer", str(folder)]
            else:
                command = ["xdg-open", str(folder)]
            subprocess.Popen(command, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            self.respond_json({"ok": True, "path": str(folder)})
        except Exception as exc:
            self.respond_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)

    def handle_save(self, request_path: str) -> None:
        try:
            parts = [unquote(p) for p in request_path.split("/") if p]
            if len(parts) != 3:
                raise ValueError("结果文件不存在")
            _, job_id, filename = parts
            if not re.fullmatch(r"[0-9a-f]{32}", job_id):
                raise ValueError("结果文件不存在")

            source_path = JOBS_DIR / job_id / safe_filename(filename)
            if not source_path.exists():
                raise ValueError("结果文件不存在")

            form = self.parse_form()
            output_dir = safe_output_dir(form.getfirst("output_dir", str(DEFAULT_OUTPUT_DIR)))
            requested_name = safe_filename(form.getfirst("filename", source_path.name))
            tool = normalize_tool(form.getfirst("tool", "pricing"))
            source_suffix = source_path.suffix or ".xlsx"
            if Path(requested_name).suffix.lower() != source_suffix.lower():
                requested_name = f"{Path(requested_name).stem}{source_suffix}"
            saved_path = unique_target_path(output_dir, requested_name)
            shutil.copy2(source_path, saved_path)
            message = "保存完成。"
            result_cards: list[dict[str, str]] | None = None
            download_url = ""
            save_url = ""
            if tool == "single":
                result_cards = build_pipeline_result_cards(job_id, {source_path.name: str(saved_path)})
            elif tool == "multi":
                result_cards, _ = build_multi_delivery_cards(
                    job_id,
                    {source_path.name: str(saved_path)},
                )
            else:
                download_url = f"/download/{job_id}/{source_path.name}"
                save_url = f"/save/{job_id}/{source_path.name}"
            self.respond_html(
                html_page(
                    tool=tool,
                    message=message,
                    download_url=download_url,
                    save_url=save_url,
                    default_filename=saved_path.name,
                    local_path=str(saved_path),
                    result_cards=result_cards,
                )
            )
        except Exception as exc:
            self.respond_html(
                html_page(message=str(exc), is_error=True),
                status=HTTPStatus.BAD_REQUEST,
            )

    def choose_source_folder(self) -> None:
        try:
            if sys.platform == "darwin":
                script = (
                    'POSIX path of (choose folder with prompt '
                    '"请选择待跑数据总文件夹" default location (path to desktop folder))'
                )
                command = ["osascript", "-e", script]
            else:
                picker = (
                    "import tkinter as tk; "
                    "from tkinter import filedialog; "
                    "root=tk.Tk(); root.withdraw(); root.attributes('-topmost', True); "
                    "folder=filedialog.askdirectory(title='请选择待跑数据总文件夹'); "
                    "print(folder); root.destroy()"
                )
                command = [sys.executable, "-c", picker]
            result = subprocess.run(
                command,
                text=True,
                capture_output=True,
                timeout=120,
                check=False,
            )
            folder = result.stdout.strip()
            if result.returncode != 0 or not folder or not Path(folder).is_dir():
                raise RuntimeError("已取消选择文件夹")
            self.respond_json({"path": folder})
        except Exception as exc:
            self.respond_json({"error": str(exc)}, status=HTTPStatus.BAD_REQUEST)

    def choose_folder(self) -> None:
        try:
            if sys.platform == "darwin":
                script = (
                    'POSIX path of (choose folder with prompt '
                    '"请选择测算结果保存文件夹" default location (path to desktop folder))'
                )
                command = ["osascript", "-e", script]
            else:
                picker = (
                    "import tkinter as tk; "
                    "from tkinter import filedialog; "
                    "root=tk.Tk(); root.withdraw(); root.attributes('-topmost', True); "
                    "folder=filedialog.askdirectory(title='请选择测算结果保存文件夹'); "
                    "print(folder); root.destroy()"
                )
                command = [sys.executable, "-c", picker]
            result = subprocess.run(
                command,
                text=True,
                capture_output=True,
                timeout=120,
                check=False,
            )
            if result.returncode != 0:
                raise RuntimeError("已取消选择文件夹")
            folder = result.stdout.strip()
            safe_output_dir(folder)
            body = json.dumps({"path": folder}, ensure_ascii=False).encode("utf-8")
            self.send_response(HTTPStatus.OK)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        except Exception as exc:
            body = json.dumps({"error": str(exc)}, ensure_ascii=False).encode("utf-8")
            self.send_response(HTTPStatus.BAD_REQUEST)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

    def serve_download(self, request_path: str) -> None:
        parts = [unquote(p) for p in request_path.split("/") if p]
        if len(parts) != 3:
            self.send_error(HTTPStatus.NOT_FOUND, "File not found")
            return
        _, job_id, filename = parts
        if not re.fullmatch(r"[0-9a-f]{32}", job_id):
            self.send_error(HTTPStatus.NOT_FOUND, "File not found")
            return
        file_path = JOBS_DIR / job_id / safe_filename(filename)
        if not file_path.exists():
            self.send_error(HTTPStatus.NOT_FOUND, "File not found")
            return
        data = file_path.read_bytes()
        encoded_name = quote(filename)
        self.send_response(HTTPStatus.OK)
        content_type = (
            "application/zip"
            if file_path.suffix.lower() == ".zip"
            else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        fallback_name = "results.zip" if file_path.suffix.lower() == ".zip" else "result.xlsx"
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Content-Disposition", f"attachment; filename=\"{fallback_name}\"; filename*=UTF-8''{encoded_name}")
        self.end_headers()
        self.wfile.write(data)

    def respond_html(self, body: bytes, status: HTTPStatus = HTTPStatus.OK) -> None:
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def respond_json(
        self,
        payload: dict[str, object],
        status: HTTPStatus = HTTPStatus.OK,
    ) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, format: str, *args) -> None:
        sys.stderr.write("%s - %s\n" % (self.address_string(), format % args))


def main() -> None:
    ensure_runtime()
    start_batch_queue_worker()
    host = "127.0.0.1"
    port = int(os.environ.get("PORT", "8765"))
    server = ThreadingHTTPServer((host, port), Handler)
    print(f"门店活动价测算工具已启动：http://{host}:{port}")
    server.serve_forever()


if __name__ == "__main__":
    main()
