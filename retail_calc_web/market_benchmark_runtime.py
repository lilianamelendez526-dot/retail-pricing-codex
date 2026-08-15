from __future__ import annotations

import gzip
import json
import math
import re
from collections import defaultdict
from dataclasses import asdict, dataclass
from functools import lru_cache
from pathlib import Path
from typing import Iterable

import numpy as np
import pandas as pd

from retail_calc_web.runtime_assets import resolve_runtime_paths


ROOT = Path(__file__).resolve().parents[1]
MARKET_BENCHMARK_ROOT = (
    resolve_runtime_paths(project_root=ROOT).internal_inputs_dir / "market_benchmarks"
)
MIN_GROUP_COUNT = 3
MIN_EFFECTIVE_SAMPLE_SIZE = 3.0
LOWER_PRICE_RATIO = 0.67
UPPER_PRICE_RATIO = 1.50


def clean(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "null"} else text


def norm_id(value: object) -> str:
    text = clean(value)
    if text.endswith(".0"):
        text = text[:-2]
    return text


def norm_text(value: object) -> str:
    return re.sub(r"[^0-9a-zA-Z\u4e00-\u9fff]+", "", clean(value).lower())


def split_ids(value: object) -> list[str]:
    return [
        identifier
        for token in re.split(r"[;,，；|\s]+", clean(value))
        if (identifier := norm_id(token))
    ]


def number(value: object) -> float | None:
    try:
        parsed = float(value)
    except (TypeError, ValueError):
        return None
    return parsed if math.isfinite(parsed) else None


def first_number(source: object, *columns: str) -> float | None:
    for column in columns:
        value = number(source.get(column))
        if value is not None:
            return value
    return None


def first_text(source: object, *columns: str) -> str:
    for column in columns:
        value = clean(source.get(column))
        if value:
            return value
    return ""


def normalize_role(value: object) -> str:
    text = clean(value)
    if "引流" in text:
        return "SPU引流商品组"
    if "常规" in text:
        return "SPU常规商品组"
    if "长尾" in text:
        return "SPU长尾商品组"
    return text


@dataclass(frozen=True)
class MarketGroup:
    source: str
    market: str
    brand: str
    group_id: str
    spu: str
    level3: str
    role: str
    is_multi: bool
    total_sales: float
    name_key: str
    upc_set: tuple[str, ...]
    sku_set: tuple[str, ...]
    sku_rows: tuple[dict[str, object], ...]

    @property
    def uid(self) -> str:
        return f"{self.market}|{self.brand}|{self.group_id}"


def same_group(left: MarketGroup, right: MarketGroup) -> bool:
    if left.brand != right.brand:
        return False
    if left.group_id and left.group_id == right.group_id:
        return True
    if left.upc_set and right.upc_set and left.upc_set == right.upc_set:
        return True
    if left.sku_set and right.sku_set and left.sku_set == right.sku_set:
        return True
    return bool(left.name_key and left.name_key == right.name_key)


def add_deduped(
    groups: Iterable[MarketGroup],
    additions: Iterable[MarketGroup],
) -> list[MarketGroup]:
    result = list(groups)
    for candidate in additions:
        if any(same_group(candidate, kept) for kept in result):
            continue
        result.append(candidate)
    return result


def _group_type_is_multi(group_row: object, sku_count: int) -> bool:
    declared = clean(
        group_row.get("商品组类型")
        if hasattr(group_row, "get")
        else ""
    )
    if "多规格" in declared:
        return True
    if "单规格" in declared:
        return False
    return sku_count > 1


def _sku_rows_from_frames(
    group_row: object,
    pool_lookup: pd.DataFrame,
    total_sales: float,
) -> tuple[tuple[dict[str, object], ...], tuple[str, ...]]:
    sku_ids = split_ids(group_row.get("SKU清单"))
    if not sku_ids:
        anchor = norm_id(group_row.get("锚定sku_id"))
        sku_ids = [anchor] if anchor else []
    if not sku_ids:
        return tuple(), tuple()
    anchor_sku = norm_id(group_row.get("锚定sku_id"))
    is_multi = _group_type_is_multi(group_row, len(sku_ids))
    allocated_sales = np.float64(total_sales / len(sku_ids)) if total_sales > 0 else np.float64(0.0)
    sku_rows: list[dict[str, object]] = []
    for sku_id in sku_ids:
        if sku_id not in pool_lookup.index:
            continue
        source = pool_lookup.loc[sku_id]
        if isinstance(source, pd.DataFrame):
            source = source.iloc[0]
        sale = first_number(source, "现价", "售价")
        activity = number(source.get("活动价"))
        sku_role = (
            "单规格"
            if not is_multi
            else "锚定品"
            if sku_id == anchor_sku
            else "非锚定品"
        )
        sku_rows.append(
            {
                "sku_id": sku_id,
                "upc": norm_id(first_text(source, "upc码", "UPC")),
                "sale": sale,
                "activity": activity,
                "allocated_sales": float(allocated_sales),
                "sku_role": sku_role,
            }
        )
    return tuple(sku_rows), tuple(sku_ids)


def build_market_groups_from_workbook(
    role_book: Path,
    market_label: str,
) -> list[MarketGroup]:
    excel = pd.ExcelFile(role_book)
    role_all = pd.read_excel(excel, sheet_name="全量四门店商品组角色")
    role_all = role_all.copy()
    role_all["_group"] = role_all["商品组编码"].map(norm_id)
    brands = sorted(
        sheet.removesuffix("-商品组")
        for sheet in excel.sheet_names
        if sheet.endswith("-商品组") and sheet != "我方商品组"
    )
    result: list[MarketGroup] = []
    for brand in brands:
        group_frame = pd.read_excel(excel, sheet_name=f"{brand}-商品组")
        pool_frame = pd.read_excel(excel, sheet_name=f"{brand}-商品池")
        group_frame["_group"] = group_frame["商品组编码"].map(norm_id)
        pool_frame["_sku"] = pool_frame["sku_id"].map(norm_id)
        pool_lookup = pool_frame.set_index("_sku", drop=False)
        role_meta = role_all[
            role_all["门店品牌"].map(clean).eq(brand)
        ].drop_duplicates("_group")
        role_lookup = role_meta.set_index("_group", drop=False)
        for _, group_row in group_frame.iterrows():
            group_id = norm_id(group_row.get("商品组编码"))
            if not group_id or group_id not in role_lookup.index:
                continue
            role_row = role_lookup.loc[group_id]
            if isinstance(role_row, pd.DataFrame):
                role_row = role_row.iloc[0]
            total_sales = number(role_row.get("销量")) or 0.0
            sku_rows, sku_ids = _sku_rows_from_frames(
                group_row,
                pool_lookup,
                total_sales,
            )
            if not sku_rows:
                continue
            result.append(
                MarketGroup(
                    source="四商圈冻结样本",
                    market=market_label,
                    brand=brand,
                    group_id=group_id,
                    spu=clean(role_row.get("SPU标签")),
                    level3=clean(role_row.get("三级分类")),
                    role=normalize_role(role_row.get("本店商品组角色")),
                    is_multi=_group_type_is_multi(group_row, len(sku_ids)),
                    total_sales=float(total_sales),
                    name_key=(
                        norm_text(group_row.get("商品组名称"))
                        + "|"
                        + norm_text(
                            first_text(group_row, "全部规格清单", "商品组规格")
                        )
                    ),
                    upc_set=tuple(sorted({row["upc"] for row in sku_rows if row["upc"]})),
                    sku_set=tuple(sorted({row["sku_id"] for row in sku_rows if row["sku_id"]})),
                    sku_rows=sku_rows,
                )
            )
    return result


def benchmark_version_dir() -> Path:
    pointer = json.loads((MARKET_BENCHMARK_ROOT / "current.json").read_text(encoding="utf-8"))
    return MARKET_BENCHMARK_ROOT / pointer["active_version"]


def build_frozen_cache() -> Path:
    version_dir = benchmark_version_dir()
    manifest = json.loads((version_dir / "manifest.json").read_text(encoding="utf-8"))
    groups_by_market: dict[str, list[dict[str, object]]] = {}
    for store in manifest.get("stores", []):
        label = clean(store.get("store_label"))
        source_file = version_dir / clean(store.get("saved_file"))
        groups = build_market_groups_from_workbook(source_file, label)
        groups_by_market[label] = [asdict(group) for group in groups]
    payload = {
        "version": manifest.get("version"),
        "policy": {
            "minimum_group_count": MIN_GROUP_COUNT,
            "minimum_n_eff": MIN_EFFECTIVE_SAMPLE_SIZE,
            "price_ratio": [LOWER_PRICE_RATIO, UPPER_PRICE_RATIO],
            "group_weight_cap": "样本商品组销量中位数的2倍",
        },
        "markets": groups_by_market,
    }
    cache_path = version_dir / "market_groups.json.gz"
    with gzip.open(cache_path, "wt", encoding="utf-8") as handle:
        json.dump(payload, handle, ensure_ascii=False, separators=(",", ":"))
    load_frozen_market_groups.cache_clear()
    return cache_path


@lru_cache(maxsize=1)
def load_frozen_market_groups() -> tuple[MarketGroup, ...]:
    cache_path = benchmark_version_dir() / "market_groups.json.gz"
    if not cache_path.exists():
        raise FileNotFoundError(
            f"四商圈市场样本缓存不存在：{cache_path}。请先运行 build_market_benchmark_cache.py。"
        )
    with gzip.open(cache_path, "rt", encoding="utf-8") as handle:
        payload = json.load(handle)
    groups: list[MarketGroup] = []
    for market, records in payload.get("markets", {}).items():
        for record in records:
            record["market"] = clean(record.get("market")) or market
            record["upc_set"] = tuple(record.get("upc_set", []))
            record["sku_set"] = tuple(record.get("sku_set", []))
            record["sku_rows"] = tuple(record.get("sku_rows", []))
            groups.append(MarketGroup(**record))
    return tuple(groups)


def build_local_market_groups(data: dict[str, object], roles: pd.DataFrame) -> list[MarketGroup]:
    role_frame = roles.copy()
    role_frame["_group"] = role_frame["商品组编码"].map(norm_id)
    role_lookup: dict[tuple[str, str], dict[str, object]] = {}
    for row in role_frame.to_dict("records"):
        brand = clean(row.get("门店品牌"))
        group_id = norm_id(row.get("商品组编码"))
        if brand and brand != "我方" and group_id:
            role_lookup.setdefault((brand, group_id), row)

    result: list[MarketGroup] = []
    comp_by_group = data.get("comp_by_group", {})
    group_rows = data.get("group_rows", {})
    for (brand, group_id), rows in comp_by_group.items():
        role_row = role_lookup.get((clean(brand), norm_id(group_id)))
        if not role_row:
            continue
        valid_rows = [row for row in rows if row.get("_metrics")]
        if not valid_rows:
            continue
        group_row = group_rows.get((brand, group_id), {})
        total_sales = number(role_row.get("销量"))
        if total_sales is None:
            total_sales = sum(number(row["_metrics"].get("sales")) or 0.0 for row in valid_rows)
        allocated_sales = np.float64(total_sales / len(valid_rows)) if total_sales > 0 else np.float64(0.0)
        anchor_sku = norm_id(group_row.get("锚定sku_id"))
        is_multi = _group_type_is_multi(group_row, len(valid_rows))
        sku_rows: list[dict[str, object]] = []
        for row in valid_rows:
            sku_id = norm_id(row.get("_sku") or row.get("sku_id"))
            metrics = row["_metrics"]
            sku_rows.append(
                {
                    "sku_id": sku_id,
                    "upc": norm_id(first_text(row, "UPC", "upc码")),
                    "sale": number(metrics.get("sale")),
                    "activity": number(metrics.get("activity")),
                    "allocated_sales": float(allocated_sales),
                    "sku_role": (
                        "单规格"
                        if not is_multi
                        else "锚定品"
                        if sku_id == anchor_sku or clean(row.get("sku_role")) == "锚定品"
                        else "非锚定品"
                    ),
                }
            )
        result.append(
            MarketGroup(
                source="当前商圈",
                market="当前商圈",
                brand=clean(brand),
                group_id=norm_id(group_id),
                spu=clean(role_row.get("SPU标签")),
                level3=clean(role_row.get("三级分类")),
                role=normalize_role(role_row.get("本店商品组角色")),
                is_multi=is_multi,
                total_sales=float(total_sales),
                name_key=(
                    norm_text(group_row.get("商品组名称"))
                    + "|"
                    + norm_text(
                        first_text(group_row, "全部规格清单", "商品组规格")
                    )
                ),
                upc_set=tuple(sorted({row["upc"] for row in sku_rows if row["upc"]})),
                sku_set=tuple(sorted({row["sku_id"] for row in sku_rows if row["sku_id"]})),
                sku_rows=tuple(sku_rows),
            )
        )
    return result


def _identity_matches(group: MarketGroup, identity: str) -> bool:
    if identity == "单规格":
        return not group.is_multi
    return group.is_multi and identity in {"锚定品", "非锚定品"}


def _evaluate_group(
    group: MarketGroup,
    own_price: float,
    identity: str,
) -> dict[str, object] | None:
    if own_price <= 0 or group.total_sales <= 0 or not _identity_matches(group, identity):
        return None
    lower = own_price * LOWER_PRICE_RATIO
    upper = own_price * UPPER_PRICE_RATIO
    weights: list[float] = []
    rates: list[float] = []
    eligible_skus = 0
    for row in group.sku_rows:
        if identity != "单规格" and clean(row.get("sku_role")) != identity:
            continue
        sale = number(row.get("sale"))
        activity = number(row.get("activity"))
        allocated_sales = number(row.get("allocated_sales"))
        if sale is None or not lower <= sale <= upper:
            continue
        if activity is None:
            activity = sale
        if activity <= 0 or activity > sale or allocated_sales is None or allocated_sales <= 0:
            continue
        eligible_skus += 1
        weights.append(float(allocated_sales))
        rates.append(1.0 - activity / sale)
    if not weights:
        return None
    weight_array = np.asarray(weights, dtype="float64")
    rate_array = np.asarray(rates, dtype="float64")
    return {
        "group": group,
        "weight": float(weight_array.sum()),
        "rate": float(np.average(rate_array, weights=weight_array)),
        "eligible_skus": eligible_skus,
    }


def evaluate_layer(
    groups: Iterable[MarketGroup],
    own_price: float,
    identity: str,
) -> dict[str, object]:
    evaluated = [
        item
        for group in groups
        if (item := _evaluate_group(group, own_price, identity)) is not None
    ]
    weights = np.asarray([item["weight"] for item in evaluated], dtype="float64")
    if len(weights) == 0:
        return {
            "count": 0,
            "n_eff": 0.0,
            "rate": None,
            "max_share": None,
            "eligible": False,
            "items": [],
        }
    median_weight = float(np.median(weights))
    capped = np.minimum(weights, 2.0 * median_weight)
    weight_sum = float(capped.sum())
    n_eff = float(weight_sum**2 / np.square(capped).sum()) if weight_sum > 0 else 0.0
    rates = np.asarray([item["rate"] for item in evaluated], dtype="float64")
    return {
        "count": len(evaluated),
        "n_eff": n_eff,
        "rate": float(np.average(rates, weights=capped)),
        "max_share": float(capped.max() / weight_sum) if weight_sum > 0 else None,
        "eligible": len(evaluated) >= MIN_GROUP_COUNT and n_eff >= MIN_EFFECTIVE_SAMPLE_SIZE,
        "items": evaluated,
    }


class MarketBenchmarkContext:
    def __init__(
        self,
        local_groups: Iterable[MarketGroup],
        frozen_groups: Iterable[MarketGroup],
    ) -> None:
        self.local_by_role_spu: dict[tuple[str, str], list[MarketGroup]] = defaultdict(list)
        self.local_by_role_level3: dict[tuple[str, str], list[MarketGroup]] = defaultdict(list)
        self.frozen_by_role_level3: dict[tuple[str, str], list[MarketGroup]] = defaultdict(list)
        for group in local_groups:
            self.local_by_role_spu[(group.role, group.spu)].append(group)
            self.local_by_role_level3[(group.role, group.level3)].append(group)
        for group in frozen_groups:
            self.frozen_by_role_level3[(group.role, group.level3)].append(group)

    @classmethod
    def from_pipeline_data(
        cls,
        data: dict[str, object],
        roles: pd.DataFrame,
    ) -> "MarketBenchmarkContext":
        return cls(build_local_market_groups(data, roles), load_frozen_market_groups())

    def lookup(self, record: dict[str, object], type_no: int) -> dict[str, object] | None:
        sale = number(record.get("_sale"))
        role = normalize_role(record.get("_role"))
        spu = clean(record.get("_spu"))
        source = record.get("_source") or {}
        level3 = clean(
            source.get("三级分类")
            or source.get("三级类目")
            or source.get("三级类目名称")
        )
        identity = "单规格" if type_no == 2 else clean(record.get("_sku_role"))
        if sale is None or not all((role, spu, level3, identity)):
            return None

        layer1 = add_deduped([], self.local_by_role_spu.get((role, spu), []))
        layer2 = add_deduped(
            layer1,
            self.local_by_role_level3.get((role, level3), []),
        )
        layer3 = add_deduped(
            layer2,
            self.frozen_by_role_level3.get((role, level3), []),
        )
        evaluations = [
            evaluate_layer(layer1, sale, identity),
            evaluate_layer(layer2, sale, identity),
            evaluate_layer(layer3, sale, identity),
        ]
        adopted = next(
            (index for index, result in enumerate(evaluations, start=1) if result["eligible"]),
            0,
        )
        final = evaluations[adopted - 1] if adopted else evaluations[-1]
        layer_label = {
            1: "当前商圈同SPU同角色",
            2: "当前商圈同三级类目同角色",
            3: "四商圈同三级类目同角色",
            0: "四商圈严格同角色样本仍不足",
        }[adopted]
        if not adopted:
            return {
                "eligible": False,
                "rate": None,
                "count": final["count"],
                "n_eff": final["n_eff"],
                "scope": layer_label,
                "identity": identity,
                "sample_groups": [],
                "reason": (
                    f"无有效竞对商品组；{layer_label}；独立商品组数={final['count']}，"
                    f"n_eff={final['n_eff']:.4f}；保持原活动价"
                ),
            }
        sample_groups = [
            f"{item['group'].market}/{item['group'].brand}/{item['group'].group_id}"
            for item in final["items"]
        ]
        return {
            "eligible": True,
            "rate": final["rate"],
            "count": final["count"],
            "n_eff": final["n_eff"],
            "max_share": final["max_share"],
            "scope": layer_label,
            "identity": identity,
            "sample_groups": sample_groups,
            "reason": (
                f"无有效竞对商品组；命中{layer_label}；商品组角色={role}，"
                f"SKU身份={identity}，竞对售价范围=我方售价的{LOWER_PRICE_RATIO:.2f}~{UPPER_PRICE_RATIO:.2f}倍；"
                f"独立商品组数={final['count']}，n_eff={final['n_eff']:.4f}，"
                f"市场加权补贴率={final['rate']:.2%}"
            ),
        }
