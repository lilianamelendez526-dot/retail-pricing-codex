import json
import hashlib
import re
import sys
from collections import defaultdict
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from retail_calc_web.competitor_price_fields import (
    validate_competitor_price_schema,
)
from retail_calc_web.runtime_assets import resolve_runtime_paths


WORK_DIR = ROOT / "outputs" / "multi_competitor_runtime"
OWN_PAYLOAD_PATH = ROOT / "input" / "own_pool_payload.json"
OWN_BRAND = ""
OWN_CITY = ""
OWN_STORE_NAME = ""
OWN_GROUP_SPU_MAP = {}
RUNTIME_INPUTS_DIR = resolve_runtime_paths(project_root=ROOT).internal_inputs_dir
CATEGORY_MAP_PATH = RUNTIME_INPUTS_DIR / "美团三级类目-0719.xlsx"

# 网页流水线会按本次上传配置覆盖这两个集合；默认保持为空，避免绑定某家门店。
BUSINESS_POOLS = {}
BASELINE_SOURCES = []
# Auto-generated cache belongs to the writable job area, not the immutable
# production data package.
BASELINE_SPU_CACHE_DIR = (
    ROOT / "retail_calc_web" / "jobs" / "runtime_cache" / "spu_cache"
)

IDENTIFIER_COLUMNS = {
    "商品编码",
    "UPC",
    "spuid",
    "原商品编码",
    "小仓海博id",
    "乐心宜海博id",
    "sku_id",
    "商品ID",
    "upc码",
    "三级类目id",
    "商品组编码",
    "锚定sku_id",
    "锚定商品编码",
}

CURRENCY_COLUMNS = {
    "我方售价",
    "我方进价",
    "我方交易额",
    "订单商品原价金额",
    "商品商家补贴",
    "原活动价",
    "综合费率金额",
    "去重计入交易额",
    "去重计入商品商家补贴",
    "现价",
    "原价",
    "商品预估价",
    "活动价",
    "到手价",
    "包装费",
    "锚定现价",
    "锚定原价",
    "锚定活动价",
    "商品组交易额",
    "锚定商品售价",
    "锚定商品进价",
    "商品组商品商家补贴",
}

PERCENTAGE_COLUMNS = {
    "综合费率率",
    "原活动补贴率",
    "商品组原活动补贴率",
}

COUNT_COLUMNS = {
    "我方销量",
    "去重计入销量",
    "基准表原始行号",
    "商品月售",
    "库存",
    "起订",
    "SKU数",
    "商品组月售",
    "已匹配我方商品编码数",
    "商品组销量",
}


def excel_col_to_index(column):
    index = 0
    for char in column.upper():
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index - 1


def code_text(value):
    if pd.isna(value):
        return ""
    if isinstance(value, (int, np.integer)):
        return str(value)
    if isinstance(value, (float, np.floating)) and float(value).is_integer():
        return str(int(value))
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        return text[:-2]
    return text


def valid_own_code(value):
    text = code_text(value)
    if not text or text.lower() in {"nan", "none"}:
        return ""
    if text in {"0", "-", "待补充", "未匹配", "无", "空"}:
        return ""
    return text if re.fullmatch(r"\d+(?:_\d+)*", text) else ""


def normalize_text(value):
    text = code_text(value).lower()
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", text)


def normalize_name_spec(name, spec):
    return f"{normalize_text(name)}|{normalize_text(spec)}"


def number_series(frame, column):
    if column not in frame.columns:
        return pd.Series(np.nan, index=frame.index, dtype=float)
    return pd.to_numeric(frame[column], errors="coerce")


def load_category_mapping():
    mapping = pd.read_excel(
        CATEGORY_MAP_PATH,
        sheet_name="商品类目表",
        dtype=object,
    )
    required = {"一级类目名称", "二级类目名称", "三级类目名称", "三级类目id"}
    missing = required - set(mapping.columns)
    if missing:
        raise ValueError(f"美团三级类目底表缺少字段: {sorted(missing)}")

    by_id = {}
    by_name = {}
    id_conflicts = set()
    name_conflicts = set()
    for row in mapping.to_dict("records"):
        level_1 = code_text(row.get("一级类目名称"))
        level_2 = code_text(row.get("二级类目名称"))
        level_3 = code_text(row.get("三级类目名称"))
        level_3_id = code_text(row.get("三级类目id"))
        pair = (level_1, level_2)
        if level_3_id:
            if level_3_id in by_id and by_id[level_3_id] != pair:
                id_conflicts.add(level_3_id)
            else:
                by_id[level_3_id] = pair
        normalized_name = normalize_text(level_3)
        if normalized_name:
            if normalized_name in by_name and by_name[normalized_name] != pair:
                name_conflicts.add(normalized_name)
            else:
                by_name[normalized_name] = pair

    for key in id_conflicts:
        by_id.pop(key, None)
    for key in name_conflicts:
        by_name.pop(key, None)
    return by_id, by_name, {
        "sourceRows": len(mapping),
        "uniqueIdMappings": len(by_id),
        "uniqueNameMappings": len(by_name),
        "idConflictCount": len(id_conflicts),
        "nameConflictCount": len(name_conflicts),
    }


def apply_category_mapping(pool, by_id, by_name):
    result = pool.copy()
    matched_by_id = 0
    matched_by_name = 0
    unmatched = 0
    for row_index, row in result.iterrows():
        category_id = code_text(row.get("三级类目id"))
        category_name = normalize_text(row.get("三级类目名称"))
        pair = by_id.get(category_id)
        if pair:
            matched_by_id += 1
        else:
            pair = by_name.get(category_name)
            if pair:
                matched_by_name += 1
        if not pair:
            unmatched += 1
            continue
        result.at[row_index, "一级分类"] = pair[0]
        result.at[row_index, "二级分类"] = pair[1]
    return result, {
        "matchedByCategoryId": matched_by_id,
        "matchedByCategoryName": matched_by_name,
        "unmatchedRows": unmatched,
    }


def json_ready(frame):
    result = frame.copy()
    for column in IDENTIFIER_COLUMNS.intersection(result.columns):
        result[column] = result[column].map(code_text)
    result = result.replace({np.nan: None, pd.NaT: None})
    return result


def write_payload(name, frame):
    frame = json_ready(frame)
    payload = {
        "columns": list(frame.columns),
        "rows": frame.values.tolist(),
        "formats": {
            "identifierColumns": [c for c in frame.columns if c in IDENTIFIER_COLUMNS],
            "currencyColumns": [c for c in frame.columns if c in CURRENCY_COLUMNS],
            "percentageColumns": [c for c in frame.columns if c in PERCENTAGE_COLUMNS],
            "countColumns": [c for c in frame.columns if c in COUNT_COLUMNS],
        },
    }
    path = WORK_DIR / f"{name}.json"
    path.write_text(json.dumps(payload, ensure_ascii=False, default=str), encoding="utf-8")
    return {
        "file": str(path),
        "rows": len(frame),
        "columns": len(frame.columns),
    }


def load_own_pool():
    payload = json.loads(OWN_PAYLOAD_PATH.read_text(encoding="utf-8"))
    return pd.DataFrame(payload["rows"], columns=payload["columns"])


def build_own_upc_map(own_pool):
    upc_map = defaultdict(set)
    source = own_pool[["UPC", "商品编码"]].copy()
    source["UPC"] = source["UPC"].map(code_text)
    source["商品编码"] = source["商品编码"].map(valid_own_code)
    for upc, own_code in source.itertuples(index=False):
        if upc and own_code:
            upc_map[upc].add(own_code)
    return upc_map


def build_own_spu_map(own_pool):
    labels = defaultdict(set)
    spu_column = next(
        (
            column
            for column in ("建议新spu", "spu", "正式SPU")
            if column in own_pool.columns
        ),
        "",
    )
    if not spu_column:
        return {}
    for own_code, spu in own_pool[["商品编码", spu_column]].itertuples(index=False):
        own_code = valid_own_code(own_code)
        spu = code_text(spu)
        if own_code and spu and spu != "待复核":
            labels[own_code].add(spu)
    return {
        own_code: next(iter(spus))
        for own_code, spus in labels.items()
        if len(spus) == 1
    }


def sha256_path(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for block in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def baseline_cache_key(config, own_spu_map):
    prompt_path = ROOT / "prompts" / "竞对商品SPU标签prompt.md"
    payload = {
        "brand": config["brand"],
        "source": config["source"],
        "sheet": config["sheet"],
        "own_col": config["own_col"],
        "baseline_sha256": sha256_path(config["path"]),
        "prompt_sha256": sha256_path(prompt_path),
        "own_spu_map": sorted(own_spu_map.items()),
    }
    encoded = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest(), payload


def load_or_build_baseline_source_index(config, own_spu_map):
    baseline_headers = pd.read_excel(
        config["path"],
        sheet_name=config["sheet"],
        dtype=object,
        nrows=0,
    )
    validate_competitor_price_schema(
        baseline_headers,
        source_label=(
            f"竞对基础数据“{Path(config['path']).name}”"
            f"sheet“{config['sheet']}”"
        ),
    )
    cache_key, cache_meta = baseline_cache_key(config, own_spu_map)
    cache_path = BASELINE_SPU_CACHE_DIR / f"{config['brand']}_{cache_key}.json"
    if cache_path.is_file():
        cached = json.loads(cache_path.read_text(encoding="utf-8"))
        source_index = {
            "source": config["source"],
            "sku": defaultdict(set, {key: set(values) for key, values in cached["sku"].items()}),
            "upc": defaultdict(set, {key: set(values) for key, values in cached["upc"].items()}),
            "name_spec": defaultdict(
                set,
                {key: set(values) for key, values in cached["name_spec"].items()},
            ),
            "spu_by_own_code": cached.get("spu_by_own_code", {}),
        }
        return source_index, cached["audit"], True, cache_path

    frame = pd.read_excel(config["path"], sheet_name=config["sheet"], dtype=object)
    own_index = excel_col_to_index(config["own_col"])
    own_header = frame.columns[own_index]
    source_index = {
        "source": config["source"],
        "sku": defaultdict(set),
        "upc": defaultdict(set),
        "name_spec": defaultdict(set),
        "spu_by_own_code": own_spu_map,
    }
    used = 0
    pretagged = 0
    for _, row in frame.iterrows():
        own_code = valid_own_code(row.iloc[own_index])
        if not own_code:
            continue
        used += 1
        if own_spu_map.get(own_code):
            pretagged += 1
        keys = {
            "sku": code_text(row.get("sku_id")),
            "upc": code_text(row.get("upc码")),
            "name_spec": normalize_name_spec(row.get("商品名称"), row.get("规格")),
        }
        for key_type, key in keys.items():
            if key and key != "|":
                source_index[key_type][key].add(own_code)
    audit = {
        "brand": config["brand"],
        "source": config["source"],
        "sheet": config["sheet"],
        "configured_column": config["own_col"],
        "actual_header": str(own_header),
        "rows": len(frame),
        "valid_mapping_rows": used,
        "pretagged_spu_rows": pretagged,
        "cache_key": cache_key,
        "baseline_sha256": cache_meta["baseline_sha256"],
        "prompt_sha256": cache_meta["prompt_sha256"],
        "own_spu_map_sha256": hashlib.sha256(
            json.dumps(
                cache_meta["own_spu_map"],
                ensure_ascii=False,
                separators=(",", ":"),
            ).encode("utf-8")
        ).hexdigest(),
    }
    BASELINE_SPU_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    cache_payload = {
        "sku": {key: sorted(values) for key, values in source_index["sku"].items()},
        "upc": {key: sorted(values) for key, values in source_index["upc"].items()},
        "name_spec": {
            key: sorted(values) for key, values in source_index["name_spec"].items()
        },
        "spu_by_own_code": own_spu_map,
        "audit": audit,
    }
    cache_path.write_text(
        json.dumps(cache_payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return source_index, audit, False, cache_path


def build_baseline_indexes(own_spu_map):
    configured_brands = {config["brand"] for config in BASELINE_SOURCES}
    indexes = {
        brand: {
            "priority_sources": [],
        }
        for brand in configured_brands
    }
    audit = []
    for config in BASELINE_SOURCES:
        source_index, source_audit, cache_hit, cache_path = (
            load_or_build_baseline_source_index(config, own_spu_map)
        )
        indexes[config["brand"]]["priority_sources"].append(source_index)
        audit.append({**source_audit, "cache_hit": cache_hit, "cache_path": str(cache_path)})
    return indexes, audit


def resolve_from_baseline(row, brand_index):
    candidates = [
        ("sku_id唯一映射", "sku", code_text(row.get("sku_id"))),
        ("UPC唯一映射", "upc", code_text(row.get("upc码"))),
        (
            "商品名称+规格唯一映射",
            "name_spec",
            normalize_name_spec(row.get("商品名称"), row.get("规格")),
        ),
    ]
    for source_index in brand_index["priority_sources"]:
        for method, key_type, key in candidates:
            if not key or key == "|":
                continue
            codes = source_index[key_type].get(key, set())
            if len(codes) == 1:
                own_code = next(iter(codes))
                return (
                    own_code,
                    method,
                    source_index["source"],
                    "",
                    source_index.get("spu_by_own_code", {}).get(own_code, ""),
                )
            if len(codes) > 1:
                return (
                    "",
                    "",
                    source_index["source"],
                    f"{source_index['source']}{method}冲突：{'；'.join(sorted(codes))}",
                    "",
                )
    return "", "", "", "基准商品池未命中", ""


def resolve_direct_upc(row, own_upc_map):
    upc = code_text(row.get("upc码"))
    if not upc:
        return "", "", "", "UPC为空", ""
    codes = own_upc_map.get(upc, set())
    if len(codes) == 1:
        return next(iter(codes)), "我方UPC唯一匹配", "我方商品池", "", ""
    if len(codes) > 1:
        return "", "", "", f"我方UPC对应多个商品编码：{'；'.join(sorted(codes))}", ""
    return "", "", "", "我方UPC未命中", ""


def dedupe_business_pool(frame):
    result = frame.copy()
    result["_原始顺序"] = np.arange(len(result))
    result["_sku_key"] = result["sku_id"].map(code_text)
    result["_完整度"] = result.notna().sum(axis=1)
    result["_月售数"] = number_series(result, "商品月售").fillna(0)
    nonblank = result["_sku_key"].ne("")
    with_sku = (
        result.loc[nonblank]
        .sort_values(
            ["_sku_key", "_完整度", "_月售数", "_原始顺序"],
            ascending=[True, False, False, True],
            kind="stable",
        )
        .drop_duplicates("_sku_key", keep="first")
    )
    without_sku = result.loc[~nonblank]
    deduped = pd.concat([with_sku, without_sku], ignore_index=True)
    deduped = deduped.sort_values("_原始顺序", kind="stable").reset_index(drop=True)
    duplicate_rows_removed = len(result) - len(deduped)
    return deduped, duplicate_rows_removed


def choose_competitor_anchor(group):
    candidates = group.copy()
    activity = number_series(candidates, "活动价")
    original = number_series(candidates, "原价")
    candidates["_有效展示价"] = activity.where(activity.gt(0), original)
    candidates["_库存数"] = number_series(candidates, "库存").fillna(0)
    candidates["_原始序号"] = np.arange(len(candidates))
    candidates = candidates.sort_values(
        ["_有效展示价", "_库存数", "_原始序号"],
        ascending=[True, False, True],
        na_position="last",
        kind="stable",
    )
    return candidates.iloc[0]


def unique_join(values):
    seen = []
    for value in values:
        text = code_text(value)
        if text and text not in seen:
            seen.append(text)
    return "；".join(seen)


def build_competitor_groups(pool, brand, store):
    group_keys = pool["商品ID"].map(code_text)
    fallback = "SKU:" + pool["sku_id"].map(code_text)
    pool = pool.copy()
    pool["_商品组键"] = group_keys.where(group_keys.ne(""), fallback)
    rows = []
    for group_key, group in pool.groupby("_商品组键", sort=False, dropna=False):
        anchor = choose_competitor_anchor(group)
        group_sales = number_series(group, "商品月售").max()
        group_sales = 0.0 if pd.isna(group_sales) else float(group_sales)
        anchor_original = pd.to_numeric(
            pd.Series([anchor.get("原价")]), errors="coerce"
        ).iloc[0]
        group_trade = (
            float(anchor_original) * group_sales
            if pd.notna(anchor_original)
            else None
        )
        own_codes = []
        for value in group["匹配我方商品编码"]:
            code = valid_own_code(value)
            if code and code not in own_codes:
                own_codes.append(code)
        own_spuids = []
        for value in group["匹配我方spuid"]:
            for spu_id in code_text(value).split("；"):
                if spu_id and spu_id not in own_spuids:
                    own_spuids.append(spu_id)
        rows.append(
            {
                "门店品牌": brand,
                "门店名称": store,
                "商品组编码": group_key,
                "商品组类型": "多规格商品" if group["sku_id"].map(code_text).nunique() > 1 else "单规格商品",
                "SKU数": int(group["sku_id"].map(code_text).replace("", np.nan).nunique()),
                "一级分类": code_text(anchor.get("一级分类")),
                "二级分类": code_text(anchor.get("二级分类")),
                "三级类目名称": code_text(anchor.get("三级类目名称")),
                "商品组名称": code_text(anchor.get("商品名称")),
                "商品组规格": code_text(anchor.get("规格")),
                "SKU清单": unique_join(group["sku_id"]),
                "UPC清单": unique_join(group["upc码"]),
                "全部规格清单": unique_join(group["规格"]),
                "锚定sku_id": code_text(anchor.get("sku_id")),
                "锚定规格": code_text(anchor.get("规格")),
                "锚定现价": pd.to_numeric(pd.Series([anchor.get("现价")]), errors="coerce").iloc[0],
                "锚定原价": pd.to_numeric(pd.Series([anchor.get("原价")]), errors="coerce").iloc[0],
                "锚定活动价": pd.to_numeric(pd.Series([anchor.get("活动价")]), errors="coerce").iloc[0],
                "商品组月售": group_sales,
                "商品组交易额": group_trade,
                "匹配我方商品编码": "；".join(own_codes),
                "匹配我方spuid": "；".join(own_spuids),
                "已匹配我方商品编码数": len(own_codes),
            }
        )
    result = pd.DataFrame(rows)
    return result.sort_values(
        ["商品组月售", "商品组交易额", "商品组编码"],
        ascending=[False, False, True],
        kind="stable",
    ).reset_index(drop=True)


def choose_own_anchor(group):
    candidates = group.copy()
    candidates["_锚定标识"] = (
        candidates["是否多规格锚定品"].astype(str).str.strip().eq("是").astype(int)
    )
    candidates["_销量数"] = number_series(candidates, "我方销量").fillna(0)
    candidates["_售价数"] = number_series(candidates, "我方售价")
    candidates["_原始序号"] = np.arange(len(candidates))
    return candidates.sort_values(
        ["_锚定标识", "_销量数", "_售价数", "_原始序号"],
        ascending=[False, False, True, True],
        na_position="last",
        kind="stable",
    ).iloc[0]


def build_own_groups(own_pool):
    pool = own_pool.copy()
    pool["商品编码"] = pool["商品编码"].map(code_text)
    pool["spuid"] = pool["spuid"].map(code_text)
    is_multi = pool["是否多规格"].astype(str).str.strip().eq("多规格商品")
    pool["_商品组编码"] = np.where(
        is_multi & pool["spuid"].ne(""),
        pool["spuid"],
        pool["商品编码"],
    )
    pool["_商品组编码类型"] = np.where(
        is_multi & pool["spuid"].ne(""),
        "spuid",
        "商品编码",
    )
    rows = []
    for group_code, full_group in pool.groupby("_商品组编码", sort=False, dropna=False):
        group = (
            full_group.sort_values("基准表原始行号", kind="stable")
            .drop_duplicates("商品编码", keep="first")
            .copy()
        )
        anchor = choose_own_anchor(group)
        sales_column = (
            "去重计入销量" if "去重计入销量" in group.columns else "我方销量"
        )
        trade_column = (
            "去重计入交易额" if "去重计入交易额" in group.columns else "我方交易额"
        )
        sales = number_series(group, sales_column).fillna(0)
        trade = number_series(group, trade_column).fillna(0)
        subsidy_column = (
            "去重计入我方补贴额"
            if "去重计入我方补贴额" in group.columns
            else (
                "我方补贴额"
                if "我方补贴额" in group.columns
                else "商品商家补贴"
            )
        )
        subsidy = number_series(group, subsidy_column).fillna(0)
        selling = number_series(group, "我方售价")
        activity = number_series(group, "原活动价")
        valid_sales = sales.gt(0) & selling.gt(0) & activity.notna()
        weighted_base = float((selling[valid_sales] * sales[valid_sales]).sum())
        weighted_subsidy = float(
            ((selling[valid_sales] - activity[valid_sales]) * sales[valid_sales]).sum()
        )
        rate = weighted_subsidy / weighted_base if weighted_base > 0 else None
        marketing_column = next(
            (
                column
                for column in ("是否营销 多规格", "是否营销多规格", "营销多规格标签")
                if column in group.columns
            ),
            "",
        )
        marketing = (
            "是"
            if marketing_column
            and group[marketing_column].astype(str).str.strip().eq("是").all()
            else "否"
        )
        rows.append(
            {
                "门店品牌": OWN_BRAND,
                "城市": OWN_CITY,
                "门店名称": OWN_STORE_NAME,
                "商品组编码": group_code,
                "商品组编码类型": code_text(anchor.get("_商品组编码类型")),
                "商品组类型": code_text(anchor.get("多规格商品类型")) or code_text(anchor.get("是否多规格")),
                "是否营销多规格": marketing,
                "大类": code_text(anchor.get("大类")),
                "一级分类": code_text(anchor.get("一级分类")),
                "二级分类": code_text(anchor.get("二级分类")),
                "三级分类": code_text(anchor.get("三级分类")),
                "spu": code_text(
                    OWN_GROUP_SPU_MAP.get(code_text(group_code), anchor.get("spu"))
                ),
                "SKU数": int(group["商品编码"].nunique()),
                "商品编码清单": unique_join(group["商品编码"]),
                "UPC清单": unique_join(group["UPC"]),
                "商品组名称": code_text(anchor.get("商品名称")),
                "规格清单": unique_join(group["规格"]),
                "锚定商品编码": code_text(anchor.get("商品编码")),
                "锚定商品名称": code_text(anchor.get("商品名称")),
                "锚定商品规格": code_text(anchor.get("规格")),
                "锚定商品售价": pd.to_numeric(pd.Series([anchor.get("我方售价")]), errors="coerce").iloc[0],
                "锚定商品进价": pd.to_numeric(pd.Series([anchor.get("我方进价")]), errors="coerce").iloc[0],
                "商品组上下线": "上线" if group["是否本店上线"].astype(str).eq("是").any() else "下线",
                "商品组销量": float(sales.sum()),
                "商品组交易额": float(trade.sum()),
                "商品组商品商家补贴": float(subsidy.sum()),
                "商品组原活动补贴率": rate,
                "匹配竞对品牌": unique_join(group["匹配竞对品牌"]),
                "匹配竞对sku_id": unique_join(group["匹配竞对sku_id"]),
                "匹配竞对spuid": unique_join(group["匹配竞对spuid"]),
            }
        )
    result = pd.DataFrame(rows)
    return result.sort_values(
        ["商品组销量", "商品组交易额", "商品组编码"],
        ascending=[False, False, True],
        kind="stable",
    ).reset_index(drop=True)


def main():
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    own_pool = load_own_pool()
    own_upc_map = build_own_upc_map(own_pool)
    own_spu_map = build_own_spu_map(own_pool)
    baseline_indexes, baseline_audit = build_baseline_indexes(own_spu_map)
    category_by_id, category_by_name, category_map_audit = load_category_mapping()

    sheet_payloads = {}
    stats = {
        "baseline_audit": baseline_audit,
        "category_map_audit": category_map_audit,
        "business_pools": {},
    }
    own_spuid_map = defaultdict(set)
    for own_code, spu_id in own_pool[["商品编码", "spuid"]].itertuples(index=False):
        own_code = valid_own_code(own_code)
        spu_id = code_text(spu_id)
        if own_code and spu_id:
            own_spuid_map[own_code].add(spu_id)

    reverse_brand = defaultdict(set)
    reverse_sku = defaultdict(set)
    reverse_spuid = defaultdict(set)
    competitor_product_pools = {}
    competitor_group_pools = {}

    for brand, (store, path) in BUSINESS_POOLS.items():
        raw = pd.read_excel(
            path,
            sheet_name="商品详情-多规格多行显示",
            dtype=object,
        )
        validate_competitor_price_schema(
            raw,
            source_label=(
                f"竞对商圈数据“{Path(path).name}”"
                "sheet“商品详情-多规格多行显示”"
            ),
        )
        deduped, duplicate_rows_removed = dedupe_business_pool(raw)
        deduped, category_mapping_stats = apply_category_mapping(
            deduped,
            category_by_id,
            category_by_name,
        )
        match_rows = []
        conflict_count = 0
        for _, row in deduped.iterrows():
            if brand in baseline_indexes:
                match = resolve_from_baseline(row, baseline_indexes[brand])
            else:
                match = resolve_direct_upc(row, own_upc_map)
            if match[3] and ("冲突" in match[3] or "多个商品编码" in match[3]):
                conflict_count += 1
            match_rows.append(match)
        match_frame = pd.DataFrame(
            match_rows,
            columns=[
                "匹配我方商品编码",
                "_匹配方式",
                "_匹配来源",
                "_未匹配原因",
                "竞对基准预标SPU",
            ],
        )
        matched = deduped.reset_index(drop=True).join(match_frame)
        matched["竞对基准预标依据"] = matched.apply(
            lambda row: (
                f"{row.get('_匹配来源')}按{row.get('_匹配方式')}唯一映射到我方商品编码"
                f"{valid_own_code(row.get('匹配我方商品编码'))}，提前继承正式SPU="
                f"{code_text(row.get('竞对基准预标SPU'))}"
                if code_text(row.get("竞对基准预标SPU"))
                else ""
            ),
            axis=1,
        )
        matched["匹配我方spuid"] = matched["匹配我方商品编码"].map(
            lambda value: "；".join(sorted(own_spuid_map.get(valid_own_code(value), set())))
        )
        output_columns = (
            ["门店品牌", "门店名称"]
            + list(raw.columns)
            + [
                "匹配我方商品编码",
                "匹配我方spuid",
                "竞对基准预标SPU",
                "竞对基准预标依据",
            ]
        )
        matched["门店品牌"] = brand
        matched["门店名称"] = store
        product_pool = matched[output_columns].copy()
        groups = build_competitor_groups(product_pool, brand, store)

        competitor_product_pools[brand] = product_pool
        competitor_group_pools[brand] = groups

        for _, row in matched.iterrows():
            own_code = valid_own_code(row.get("匹配我方商品编码"))
            if not own_code:
                continue
            sku_id = code_text(row.get("sku_id"))
            competitor_spuid = code_text(row.get("商品ID"))
            reverse_brand[own_code].add(brand)
            if sku_id:
                reverse_sku[own_code].add(f"{brand}:{sku_id}")
            if competitor_spuid:
                reverse_spuid[own_code].add(f"{brand}:{competitor_spuid}")

        method_counts = matched["_匹配方式"].replace("", "未匹配").value_counts().to_dict()
        stats["business_pools"][brand] = {
            "store": store,
            "source_rows": len(raw),
            "deduped_sku_rows": len(deduped),
            "duplicate_sku_rows_removed": duplicate_rows_removed,
            "unique_product_groups": len(groups),
            "matched_sku_rows": int(matched["匹配我方商品编码"].map(valid_own_code).ne("").sum()),
            "unmatched_sku_rows": int(matched["匹配我方商品编码"].map(valid_own_code).eq("").sum()),
            "conflict_rows": conflict_count,
            "match_methods": method_counts,
            "baseline_pretagged_spu_rows": int(
                matched["竞对基准预标SPU"].map(code_text).ne("").sum()
            ),
            "category_mapping": category_mapping_stats,
        }

        internal = matched[
            [
                "sku_id",
                "商品ID",
                "upc码",
                "商品名称",
                "规格",
                "匹配我方商品编码",
                "匹配我方spuid",
                "竞对基准预标SPU",
                "竞对基准预标依据",
                "_匹配方式",
                "_匹配来源",
                "_未匹配原因",
            ]
        ].copy()
        internal.to_csv(
            WORK_DIR / f"{brand}_内部匹配审计.csv",
            index=False,
            encoding="utf-8-sig",
        )

    own_pool = own_pool.copy()
    own_pool["_商品编码键"] = own_pool["商品编码"].map(valid_own_code)
    own_pool["匹配竞对品牌"] = own_pool["_商品编码键"].map(
        lambda value: "；".join(sorted(reverse_brand.get(value, set())))
    )
    own_pool["匹配竞对sku_id"] = own_pool["_商品编码键"].map(
        lambda value: "；".join(sorted(reverse_sku.get(value, set())))
    )
    own_pool["匹配竞对spuid"] = own_pool["_商品编码键"].map(
        lambda value: "；".join(sorted(reverse_spuid.get(value, set())))
    )
    own_pool = own_pool.drop(columns=["_商品编码键"])
    own_groups = build_own_groups(own_pool)

    sheet_payloads["我方商品池"] = write_payload("我方商品池", own_pool)
    sheet_payloads["我方商品组"] = write_payload("我方商品组", own_groups)
    for brand in BUSINESS_POOLS:
        sheet_payloads[f"{brand}-商品池"] = write_payload(
            f"{brand}-商品池", competitor_product_pools[brand]
        )
        sheet_payloads[f"{brand}-商品组"] = write_payload(
            f"{brand}-商品组", competitor_group_pools[brand]
        )

    sheet_order = ["我方商品池", "我方商品组"]
    for brand in BUSINESS_POOLS:
        sheet_order.extend([f"{brand}-商品池", f"{brand}-商品组"])
    manifest = {
        "sheetOrder": sheet_order,
        "sheets": sheet_payloads,
        "stats": stats,
    }
    (WORK_DIR / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2, default=str),
        encoding="utf-8",
    )
    print(json.dumps(stats, ensure_ascii=False, indent=2, default=str))


if __name__ == "__main__":
    main()
