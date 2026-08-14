from __future__ import annotations

import json
import math
import re
from collections import defaultdict
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[2]
WORKBOOK_PATH = ROOT / "input" / "spu_group_source.xlsx"
OUT_JSON = ROOT / "outputs" / "spu_group_roles" / "spu_inflow_match_detail.json"

OUR_PRODUCT_SHEET = "我方商品"
OUR_GROUP_SHEET = "我方商品组"
COMPETITOR_PRODUCT_SHEETS = {
    "乐购达": "乐购达-商品池",
    "松鼠": "松鼠-商品池",
    "满家喜": "满家喜-商品池",
}
COMPETITOR_GROUP_SHEETS = {
    "乐购达": "乐购达-商品组",
    "松鼠": "松鼠-商品组",
    "满家喜": "满家喜-商品组",
}
ALL_STORES = ["我方", "乐购达", "松鼠", "满家喜"]


def clean_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() in {"nan", "none"}:
        return ""
    return text


def to_num(series: pd.Series | list[object]) -> pd.Series:
    return pd.to_numeric(pd.Series(series).map(clean_text).str.replace(",", "", regex=False), errors="coerce")


def norm_id(value: object) -> str:
    text = clean_text(value)
    if not text:
        return ""
    compact = re.sub(r"\s+", "", text)
    # Product-group identifiers may intentionally contain an underscore after
    # code replacement. Python treats underscores as numeric separators, so
    # float("2575896_1005643100") would silently destroy the identifier.
    if "_" in compact:
        return compact
    try:
        number = float(compact)
        if number.is_integer():
            return str(int(number))
    except Exception:
        pass
    return compact


def norm_upc(value: object) -> str:
    text = clean_text(value).upper()
    if not text:
        return ""
    try:
        number = float(text)
        if number.is_integer():
            text = str(int(number))
    except Exception:
        pass
    return re.sub(r"[^0-9A-Z]", "", text)


def split_codes(value: object) -> list[str]:
    text = clean_text(value)
    if not text:
        return []
    parts = re.split(r"[,，、;/；\s]+", text)
    return [norm_id(part) for part in parts if norm_id(part)]


def choose_first_nonblank(row: pd.Series, candidates: list[str]) -> str:
    for col in candidates:
        if col in row.index:
            value = clean_text(row[col])
            if value:
                return value
    return ""


def quota(count: int) -> int:
    if count <= 0:
        return 0
    return math.ceil(count * 0.10 + 1)


def is_online_status(value: object) -> bool:
    text = clean_text(value)
    return text == "上线" or text.startswith("部分上线")


def normalize_for_similarity(value: str) -> str:
    text = clean_text(value).lower()
    text = re.sub(r"[\s\r\n\t]+", "", text)
    text = re.sub(r"[^0-9a-z\u4e00-\u9fff]", "", text)
    return text


def token_set(value: str) -> set[str]:
    text = normalize_for_similarity(value)
    tokens: set[str] = set()
    for token in re.findall(r"[a-z]+[0-9]*|[0-9]+(?:ml|l|g|kg|mm|cm|片|盒|袋|支|条|双|包|寸)?|[\u4e00-\u9fff]{2,8}", text):
        if len(token) >= 2:
            tokens.add(token)
    chinese_only = re.sub(r"[^一-龥]", "", text)
    for size in (2, 3, 4):
        for idx in range(0, max(len(chinese_only) - size + 1, 0)):
            token = chinese_only[idx : idx + size]
            if token:
                tokens.add(token)
    return tokens


def similarity_score(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, normalize_for_similarity(a), normalize_for_similarity(b)).ratio()


def price_band(value: float | None) -> int | None:
    if value is None or pd.isna(value):
        return None
    if value <= 3:
        return 1
    if value <= 5:
        return 2
    if value <= 10:
        return 3
    if value <= 20:
        return 4
    if value <= 30:
        return 5
    if value <= 50:
        return 6
    if value <= 100:
        return 7
    return 8


def price_band_match(comp_values: list[float], our_values: list[float]) -> tuple[bool, str]:
    comp_prices = sorted(
        float(value)
        for value in comp_values
        if value is not None and not pd.isna(value) and float(value) > 0
    )
    our_prices = sorted(
        float(value)
        for value in our_values
        if value is not None and not pd.isna(value) and float(value) > 0
    )
    if not comp_prices or not our_prices:
        return False, "缺少可比正常售价"

    pairs = [
        (abs(our_price / comp_price - 1), comp_price, our_price)
        for comp_price in comp_prices
        for our_price in our_prices
    ]
    _, closest_comp_price, closest_our_price = min(pairs)
    ratio = closest_our_price / closest_comp_price
    if 0.8 - 1e-9 <= ratio <= 1.2 + 1e-9:
        return (
            True,
            "售价比例满足0.8~1.2"
            f"（竞对售价={closest_comp_price:g}，我方售价={closest_our_price:g}，"
            f"我方/竞对={ratio:.4f}）",
        )
    return (
        False,
        "售价比例不满足0.8~1.2"
        f"（最接近竞对售价={closest_comp_price:g}，我方售价={closest_our_price:g}，"
        f"我方/竞对={ratio:.4f}）",
    )


@dataclass
class GroupProfile:
    store: str
    code: str
    spu: str
    sub_spu: str
    group_type: str
    code_type: str
    name: str
    spec: str
    sales: float
    trade: float
    subsidy_rate: float | None
    upcs: set[str]
    text: str
    tokens: set[str]
    price_values: list[float]
    online: bool
    raw: dict[str, object]


def contains_any(text: str, keywords: list[str]) -> bool:
    return any(keyword in text for keyword in keywords)


def classify_sub_spu(formal_spu: str, text: str) -> str:
    normalized = normalize_for_similarity(text)
    chinese = re.sub(r"[^一-龥0-9a-z]", "", normalized)

    if formal_spu == "雨伞":
        has_transparent = contains_any(chinese, ["透明"])
        has_long = contains_any(chinese, ["长柄", "直柄", "长伞"])
        has_fold = contains_any(chinese, ["折叠", "三折", "五折"])
        has_auto = contains_any(chinese, ["自动", "全自动", "一键开收", "自动开收"])
        has_mini = contains_any(chinese, ["mini", "迷你", "胶囊", "便携"])

        if has_transparent and has_long and not has_fold and not has_mini:
            return "透明长柄雨伞"
        if has_mini:
            return "mini胶囊雨伞"
        if has_fold and has_auto and not has_mini:
            return "自动折叠雨伞"
        if has_long and not has_transparent and not has_fold and not has_mini:
            return "长柄雨伞"
        return formal_spu

    if formal_spu in {"女士中筒袜", "女士中筒袜子"}:
        if contains_any(chinese, ["压力袜", "静脉曲张", "瘦腿袜", "医用弹力", "弹力袜"]):
            return "压力女士中筒袜"
        if contains_any(chinese, ["保暖", "加厚", "加绒", "羊毛", "兔毛", "冬季", "秋冬"]):
            return "保暖女士中筒袜"
        if contains_any(chinese, ["运动袜", "篮球袜", "跑步袜", "健身袜", "毛巾底"]):
            return "运动女士中筒袜"
        if contains_any(chinese, ["堆堆袜", "堆堆", "jk", "日系"]):
            return "堆堆女士中筒袜"
        return "基础女士中筒袜"

    return formal_spu


def is_specialized_spu(formal_spu: str) -> bool:
    return formal_spu in {"雨伞", "女士中筒袜", "女士中筒袜子"}


def sub_spu_review(formal_spu: str, market_sub_spu: str, our_sub_spu: str, match_method: str) -> tuple[str, str]:
    if not our_sub_spu:
        return "未匹配", "未匹配到我方商品组，无法做细分SPU复核。"
    if not is_specialized_spu(formal_spu):
        return "未细分", f"{formal_spu} 当前未启用专门细分SPU规则，细分SPU默认等于正式SPU。"
    if market_sub_spu == our_sub_spu:
        return "一致", f"市场来源细分SPU={market_sub_spu}，我方匹配细分SPU={our_sub_spu}，两侧一致。"
    if match_method in {"UPC严格匹配", "乐购达映射关系匹配"}:
        return "强匹配待复核", f"{match_method} 允许强匹配保留，但细分SPU不一致：市场={market_sub_spu}，我方={our_sub_spu}。"
    return "不一致", f"细分SPU不一致：市场={market_sub_spu}，我方={our_sub_spu}。"


def build_our_product_group_map(our_product_df: pd.DataFrame, our_group_df: pd.DataFrame) -> tuple[dict[str, str], dict[str, list[dict[str, object]]]]:
    product_to_group: dict[str, str] = {}
    group_products: dict[str, list[dict[str, object]]] = defaultdict(list)

    code_to_group: dict[str, str] = {}
    for _, row in our_group_df.iterrows():
        group_code = norm_id(row.get("商品组编码"))
        if not group_code:
            continue
        for code in split_codes(row.get("商品编码清单")):
            code_to_group[code] = group_code
        anchor_code = norm_id(row.get("锚定商品编码"))
        if anchor_code:
            code_to_group[anchor_code] = group_code

    for _, row in our_product_df.iterrows():
        product_code = norm_id(row.get("商品编码"))
        spuid = norm_id(row.get("spuid"))
        group_code = code_to_group.get(product_code)
        if not group_code and spuid:
            group_code = spuid
        if not group_code and product_code:
            group_code = product_code
        if not group_code:
            continue
        product_to_group[product_code] = group_code
        group_products[group_code].append(row.to_dict())

    return product_to_group, group_products


def load_all_data() -> tuple[pd.DataFrame, dict[str, pd.DataFrame], pd.DataFrame, dict[str, pd.DataFrame]]:
    our_product = pd.read_excel(WORKBOOK_PATH, sheet_name=OUR_PRODUCT_SHEET, dtype=str).fillna("")
    our_group = pd.read_excel(WORKBOOK_PATH, sheet_name=OUR_GROUP_SHEET, dtype=str).fillna("")

    our_product["final_spu"] = our_product.apply(lambda row: choose_first_nonblank(row, ["建议新spu", "建议spu", "人工spu"]), axis=1)
    our_group["final_spu"] = our_group.apply(lambda row: choose_first_nonblank(row, ["建议新spu", "建议spu", "人工spu"]), axis=1)

    competitor_products: dict[str, pd.DataFrame] = {}
    competitor_groups: dict[str, pd.DataFrame] = {}
    for store, sheet in COMPETITOR_PRODUCT_SHEETS.items():
        df = pd.read_excel(WORKBOOK_PATH, sheet_name=sheet, dtype=str).fillna("")
        df["final_spu"] = df["确认后spu标签"].map(clean_text)
        competitor_products[store] = df
    for store, sheet in COMPETITOR_GROUP_SHEETS.items():
        df = pd.read_excel(WORKBOOK_PATH, sheet_name=sheet, dtype=str).fillna("")
        df["final_spu"] = df["确认后spu标签"].map(clean_text)
        competitor_groups[store] = df
    return our_product, competitor_products, our_group, competitor_groups


def make_group_profiles(
    store: str,
    group_df: pd.DataFrame,
    product_rows_by_group: dict[str, list[dict[str, object]]],
    sales_col: str,
    name_col: str,
    spec_col: str,
    price_cols: list[str],
    status_col: str | None = None,
) -> dict[str, GroupProfile]:
    profiles: dict[str, GroupProfile] = {}
    for _, row in group_df.iterrows():
        code = norm_id(row.get("商品组编码"))
        spu = clean_text(row.get("final_spu"))
        if not code or not spu:
            continue
        product_rows = product_rows_by_group.get(code, [])
        name = clean_text(row.get(name_col))
        spec = clean_text(row.get(spec_col))
        if not spec and store == "我方":
            spec = clean_text(row.get("组内规格清单"))
        all_text_parts = [name, spec]
        upcs: set[str] = set()
        prices: list[float] = []
        for col in ["UPC", "upc码", "upc"]:
            upc = norm_upc(row.get(col))
            if upc:
                upcs.add(upc)
        for col in price_cols:
            num = to_num([row.get(col)]).iloc[0]
            if pd.notna(num):
                prices.append(float(num))
        for product_row in product_rows:
            all_text_parts.append(clean_text(product_row.get("商品名称")))
            all_text_parts.append(clean_text(product_row.get("规格")))
            for col in ["UPC", "upc码", "upc"]:
                upc = norm_upc(product_row.get(col))
                if upc:
                    upcs.add(upc)
            for col in price_cols:
                num = to_num([product_row.get(col)]).iloc[0]
                if pd.notna(num):
                    prices.append(float(num))

        sales_value = to_num([row.get(sales_col)]).iloc[0]
        trade_value = to_num([row.get("交易额")]).iloc[0]
        subsidy_value = to_num([row.get("补贴率")]).iloc[0]
        text = " ".join(part for part in all_text_parts if part)
        online = True if status_col is None else is_online_status(row.get(status_col))
        sub_spu = classify_sub_spu(spu, text)

        profiles[code] = GroupProfile(
            store=store,
            code=code,
            spu=spu,
            sub_spu=sub_spu,
            group_type=clean_text(row.get("商品组类型")),
            code_type=clean_text(row.get("商品组编码类型")),
            name=name,
            spec=spec,
            sales=0.0 if pd.isna(sales_value) else float(sales_value),
            trade=0.0 if pd.isna(trade_value) else float(trade_value),
            subsidy_rate=None if pd.isna(subsidy_value) else float(subsidy_value),
            upcs=upcs,
            text=text,
            tokens=token_set(text),
            price_values=prices,
            online=online,
            raw=row.to_dict(),
        )
    return profiles


def build_competitor_group_products(product_df: pd.DataFrame) -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = defaultdict(list)
    for _, row in product_df.iterrows():
        code = norm_id(row.get("商品组编码"))
        if not code:
            continue
        out[code].append(row.to_dict())
    return out


def build_reverse_relation_maps(
    our_group_df: pd.DataFrame,
    our_product_df: pd.DataFrame,
    product_to_group: dict[str, str],
) -> tuple[dict[str, set[str]], dict[str, set[str]]]:
    le_reverse: dict[str, set[str]] = defaultdict(set)
    le_raw_reverse: dict[str, set[str]] = defaultdict(set)

    def add_reverse(target_map: dict[str, set[str]], keys: list[str], group_code: str) -> None:
        for key in keys:
            normalized = norm_id(key)
            if normalized:
                target_map[normalized].add(group_code)

    for _, row in our_group_df.iterrows():
        group_code = norm_id(row.get("商品组编码"))
        if not group_code:
            continue
        add_reverse(le_reverse, split_codes(row.get("乐购达商品组编码匹配")), group_code)

    for _, row in our_product_df.iterrows():
        own_code = norm_id(row.get("商品编码"))
        group_code = product_to_group.get(own_code)
        if not group_code:
            continue
        add_reverse(le_reverse, split_codes(row.get("乐购达商品组编码匹配")), group_code)
        add_reverse(le_raw_reverse, split_codes(row.get("乐购达商品id匹配")), group_code)
        add_reverse(le_raw_reverse, split_codes(row.get("乐购达skuid匹配")), group_code)

    return le_reverse, le_raw_reverse


def local_inflow_rows(store: str, profiles: dict[str, GroupProfile], status_missing: bool) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    by_spu: dict[str, list[GroupProfile]] = defaultdict(list)
    for profile in profiles.values():
        by_spu[profile.spu].append(profile)

    for spu, items in by_spu.items():
        active = [item for item in items if item.online]
        active_count = len(active)
        quota_value = quota(active_count)
        ranked = sorted(active, key=lambda item: (item.sales, item.trade), reverse=True)
        selected = ranked[:quota_value]
        for index, item in enumerate(selected, start=1):
            rows.append(
                {
                    "大类": clean_text(item.raw.get("大类")),
                    "一级分类": clean_text(item.raw.get("一级分类")),
                    "二级分类": clean_text(item.raw.get("二级分类")),
                    "三级分类": clean_text(item.raw.get("三级分类")),
                    "SPU标签": spu,
                    "市场来源细分SPU": item.sub_spu,
                    "门店品牌": store,
                    "市场来源商品组编码": item.code,
                    "市场来源商品组编码类型": item.code_type,
                    "市场来源商品组类型": item.group_type,
                    "市场来源商品组名称": item.name,
                    "市场来源商品组规格": item.spec,
                    "市场来源销量": item.sales,
                    "市场来源交易额": item.trade,
                    "市场来源补贴率": item.subsidy_rate,
                    "SPU内本店商品组数量": active_count,
                    "SPU内本店引流名额": quota_value,
                    "SPU内本店排序": index,
                    "本店引流判断说明": (
                        f"门店={store}；SPU={spu}；"
                        f"{'缺少上下线字段，按全部商品组参与计算；' if status_missing else ''}"
                        f"本店有效商品组数={active_count}；引流名额=ceil({active_count}*10%+1)={quota_value}；"
                        f"按销量降序、交易额降序排序后，本组位次={index}，进入本店SPU引流商品组。"
                    ),
                }
            )
    return rows


def build_our_candidates(our_profiles: dict[str, GroupProfile]) -> dict[str, list[GroupProfile]]:
    by_spu: dict[str, list[GroupProfile]] = defaultdict(list)
    for profile in our_profiles.values():
        if profile.online:
            by_spu[profile.spu].append(profile)
    return by_spu


def build_token_freq_by_spu(our_candidates_by_spu: dict[str, list[GroupProfile]]) -> dict[str, dict[str, int]]:
    out: dict[str, dict[str, int]] = {}
    for spu, items in our_candidates_by_spu.items():
        freq: dict[str, int] = defaultdict(int)
        for item in items:
            for token in item.tokens:
                freq[token] += 1
        out[spu] = dict(freq)
    return out


def best_candidate_from_codes(codes: set[str], our_candidates: list[GroupProfile]) -> GroupProfile | None:
    candidate_map = {candidate.code: candidate for candidate in our_candidates}
    matched = [candidate_map[code] for code in codes if code in candidate_map]
    if not matched:
        return None
    return sorted(matched, key=lambda item: (item.sales, item.trade), reverse=True)[0]


def build_name_reverse(our_candidates_by_spu: dict[str, list[GroupProfile]]) -> dict[tuple[str, str], list[GroupProfile]]:
    out: dict[tuple[str, str], list[GroupProfile]] = defaultdict(list)
    for spu, items in our_candidates_by_spu.items():
        for item in items:
            key = normalize_for_similarity(f"{item.name}{item.spec}")
            if key:
                out[(spu, key)].append(item)
    return out


def match_to_our_group(
    row: dict[str, object],
    our_candidates_by_spu: dict[str, list[GroupProfile]],
    our_profiles: dict[str, GroupProfile],
    competitor_profile_map: dict[str, dict[str, GroupProfile]],
    competitor_group_products: dict[str, dict[str, list[dict[str, object]]]],
    le_reverse: dict[str, set[str]],
    le_raw_reverse: dict[str, set[str]],
    name_reverse: dict[tuple[str, str], list[GroupProfile]],
    token_freq_by_spu: dict[str, dict[str, int]],
) -> tuple[str, str, str, str]:
    store = clean_text(row["门店品牌"])
    spu = clean_text(row["SPU标签"])
    group_code = norm_id(row["市场来源商品组编码"])

    if store == "我方":
        profile = our_profiles.get(group_code)
        return group_code, clean_text(profile.name if profile else ""), "我方自身", "该行本身就是我方商品组，天然匹配自身。"

    our_candidates = our_candidates_by_spu.get(spu, [])
    if not our_candidates:
        return "", "", "未匹配", f"我方在SPU={spu}下无可承接的上线商品组。"

    comp_profile = competitor_profile_map[store].get(group_code)
    if comp_profile is None:
        return "", "", "未匹配", "未找到竞对商品组画像，无法匹配。"

    candidate_pool = our_candidates
    if is_specialized_spu(spu):
        same_sub_candidates = [candidate for candidate in our_candidates if candidate.sub_spu == comp_profile.sub_spu]
        if same_sub_candidates:
            candidate_pool = same_sub_candidates
        else:
            candidate_pool = []

    upc_candidates: list[GroupProfile] = []
    for candidate in our_candidates:
        hit = comp_profile.upcs & candidate.upcs
        if hit:
            upc_candidates.append(candidate)
    if upc_candidates:
        best = sorted(upc_candidates, key=lambda item: (item.sales, item.trade), reverse=True)[0]
        hit = sorted(comp_profile.upcs & best.upcs)
        return best.code, best.name, "UPC严格匹配", f"命中UPC交集={hit}；同SPU={spu}；按我方销量/交易额优先选定商品组{best.code}。"

    reverse_codes: set[str] = set()
    if store == "乐购达":
        reverse_codes.update(le_reverse.get(group_code, set()))
        reverse_codes.update(le_raw_reverse.get(group_code, set()))
        product_rows = competitor_group_products[store].get(group_code, [])
        for product_row in product_rows:
            reverse_codes.update(le_raw_reverse.get(norm_id(product_row.get("sku_id")), set()))
            reverse_codes.update(le_raw_reverse.get(norm_id(product_row.get("商品ID")), set()))
            reverse_codes.update(le_reverse.get(norm_id(product_row.get("商品组编码")), set()))
    best_relation = best_candidate_from_codes(reverse_codes, our_candidates)
    if best_relation is not None:
        return (
            best_relation.code,
            best_relation.name,
            "乐购达映射关系匹配",
            f"命中乐购达显式映射关系；竞对门店={store}；竞对商品组={group_code}；可回填我方候选={sorted(reverse_codes)}；最终选定{best_relation.code}。",
        )

    if not candidate_pool:
        return "", "", "未匹配", f"细分SPU候选为空：正式SPU={spu}，市场细分SPU={comp_profile.sub_spu}，我方无同细分SPU上线商品组。"

    exact_key = normalize_for_similarity(f"{comp_profile.name}{comp_profile.spec}")
    exact_candidates = [candidate for candidate in name_reverse.get((spu, exact_key), []) if candidate.code in {item.code for item in candidate_pool}]
    if len(exact_candidates) == 1:
        best = exact_candidates[0]
        return best.code, best.name, "同SPU展示名规格一致", f"同SPU下展示商品名称+规格完全一致，唯一命中我方商品组{best.code}。"

    similarity_candidates: list[tuple[float, int, GroupProfile, str]] = []
    comp_text = comp_profile.text or f"{comp_profile.name} {comp_profile.spec}"
    comp_tokens = comp_profile.tokens
    token_freq = token_freq_by_spu.get(spu, {})
    for candidate in candidate_pool:
        shared = sorted(comp_tokens & candidate.tokens)
        ratio = similarity_score(comp_text, candidate.text)
        if not shared and ratio < 0.50:
            continue
        ok_price, price_reason = price_band_match(comp_profile.price_values, candidate.price_values)
        if not ok_price:
            continue
        if ratio < 0.42 and len(shared) < 3:
            continue
        rarity_score = sum(1 / token_freq.get(token, 1) for token in shared)
        detail = f"细分SPU={comp_profile.sub_spu}；文本相似度={ratio:.2f}；共同特征={shared[:8]}；稀有特征权重={rarity_score:.2f}；{price_reason}"
        similarity_candidates.append((rarity_score, ratio, len(shared), candidate.sales, candidate.trade, candidate, detail))

    if similarity_candidates:
        similarity_candidates.sort(key=lambda item: (item[0], item[1], item[2], item[3], item[4]), reverse=True)
        _, _, _, _, _, best, detail = similarity_candidates[0]
        return best.code, best.name, "近似商品组匹配", f"同SPU={spu}；{detail}；选定我方商品组{best.code}。"

    return "", "", "未匹配", f"未命中UPC、乐购达映射关系、同细分SPU展示名规格一致或同细分SPU近似商品组规则；SPU={spu}；细分SPU={comp_profile.sub_spu}。"


def build_detail_rows() -> list[dict[str, object]]:
    our_product_df, competitor_product_dfs, our_group_df, competitor_group_dfs = load_all_data()

    product_to_group, our_group_products = build_our_product_group_map(our_product_df, our_group_df)
    competitor_group_products = {
        store: build_competitor_group_products(df) for store, df in competitor_product_dfs.items()
    }

    our_profiles = make_group_profiles(
        "我方",
        our_group_df,
        our_group_products,
        sales_col="我方销量",
        name_col="锚定商品名称",
        spec_col="组内规格清单",
        price_cols=["锚定商品售价", "锚定商品活动价", "我方售价", "我方活动价"],
        status_col="商品上下线标签",
    )
    competitor_profiles = {
        store: make_group_profiles(
            store,
            group_df,
            competitor_group_products[store],
            sales_col="销量",
            name_col="展示商品名称",
            spec_col="展示商品规格",
            price_cols=["展示商品售价", "展示商品活动价", "售价", "活动价_数值"],
            status_col=None,
        )
        for store, group_df in competitor_group_dfs.items()
    }

    our_candidates_by_spu = build_our_candidates(our_profiles)
    token_freq_by_spu = build_token_freq_by_spu(our_candidates_by_spu)
    le_reverse, le_raw_reverse = build_reverse_relation_maps(our_group_df, our_product_df, product_to_group)
    name_reverse = build_name_reverse(our_candidates_by_spu)

    inflow_rows: list[dict[str, object]] = []
    inflow_rows.extend(local_inflow_rows("我方", our_profiles, status_missing=False))
    for store in ["乐购达", "松鼠", "满家喜"]:
        inflow_rows.extend(local_inflow_rows(store, competitor_profiles[store], status_missing=True))

    inflow_rows.sort(key=lambda row: (float(row["市场来源销量"] or 0), float(row["市场来源交易额"] or 0)), reverse=True)

    for index, row in enumerate(inflow_rows, start=1):
        row["市场排序"] = index

    by_spu_order: dict[str, int] = defaultdict(int)
    for row in inflow_rows:
        spu = clean_text(row["SPU标签"])
        by_spu_order[spu] += 1
        row["SPU内市场排序"] = by_spu_order[spu]
        row["是否我方商品组"] = "是" if clean_text(row["门店品牌"]) == "我方" else "否"
        match_code, match_name, match_method, match_detail = match_to_our_group(
            row,
            our_candidates_by_spu,
            our_profiles,
            competitor_profiles,
            competitor_group_products,
            le_reverse,
            le_raw_reverse,
            name_reverse,
            token_freq_by_spu,
        )
        row["我方匹配商品组编码"] = match_code
        row["我方匹配商品组名称"] = match_name
        row["我方匹配方式"] = match_method
        row["我方匹配详情"] = match_detail
        matched_profile = our_profiles.get(norm_id(match_code))
        row["我方匹配细分SPU"] = matched_profile.sub_spu if matched_profile else ""
        review_status, review_note = sub_spu_review(
            formal_spu=spu,
            market_sub_spu=clean_text(row.get("市场来源细分SPU")),
            our_sub_spu=clean_text(row.get("我方匹配细分SPU")),
            match_method=match_method,
        )
        row["细分SPU一致性"] = review_status
        row["细分SPU复核说明"] = review_note

    own_quota_map: dict[str, tuple[int, int]] = {}
    for spu, items in our_candidates_by_spu.items():
        own_quota_map[spu] = (len(items), quota(len(items)))

    selected_by_spu: dict[str, list[str]] = defaultdict(list)
    for row in inflow_rows:
        spu = clean_text(row["SPU标签"])
        own_count, q = own_quota_map.get(spu, (0, 0))
        row["我方上线商品组数量"] = own_count
        row["我方SPU引流名额"] = q
        code = norm_id(row["我方匹配商品组编码"])
        if q <= 0:
            row["是否进入最终我方SPU引流商品组"] = "否"
            row["最终引流选择说明"] = "我方该SPU下无上线商品组，引流名额为0。"
            continue
        if not code:
            row["是否进入最终我方SPU引流商品组"] = "否"
            row["最终引流选择说明"] = "未找到可承接的我方商品组，不进入最终引流。"
            continue
        selected = selected_by_spu[spu]
        if len(selected) >= q:
            row["是否进入最终我方SPU引流商品组"] = "否"
            row["最终引流选择说明"] = f"我方SPU={spu}引流名额已满（{q}个），该行停止选入。"
            continue
        if code in selected:
            row["是否进入最终我方SPU引流商品组"] = "否"
            row["最终引流选择说明"] = f"我方商品组{code}已在更高销量市场商品组中入选，本行不重复选入。"
            continue
        selected.append(code)
        row["是否进入最终我方SPU引流商品组"] = "是"
        row["最终引流选择说明"] = f"按SPU={spu}的市场引流候选池从高销量向下扫描，第{len(selected)}个选入我方商品组{code}。"

    ordered_columns = [
        "大类",
        "一级分类",
        "二级分类",
        "三级分类",
        "SPU标签",
        "市场来源细分SPU",
        "门店品牌",
        "市场来源商品组编码",
        "市场来源商品组编码类型",
        "市场来源商品组类型",
        "市场来源商品组名称",
        "市场来源商品组规格",
        "市场来源销量",
        "市场来源交易额",
        "市场来源补贴率",
        "市场排序",
        "SPU内市场排序",
        "SPU内本店商品组数量",
        "SPU内本店引流名额",
        "我方上线商品组数量",
        "我方SPU引流名额",
        "是否我方商品组",
        "我方匹配商品组编码",
        "我方匹配商品组名称",
        "我方匹配细分SPU",
        "我方匹配方式",
        "我方匹配详情",
        "细分SPU一致性",
        "细分SPU复核说明",
        "本店引流判断说明",
        "是否进入最终我方SPU引流商品组",
        "最终引流选择说明",
    ]
    # For review usage, keep same-SPU rows contiguous and order by销量 descending first,
    # otherwise the same SPU may appear split across different三级类目 buckets.
    inflow_rows.sort(
        key=lambda row: (
            clean_text(row.get("SPU标签")),
            -float(row.get("市场来源销量") or 0),
            -float(row.get("市场来源交易额") or 0),
            clean_text(row.get("门店品牌")),
            clean_text(row.get("一级分类")),
            clean_text(row.get("二级分类")),
            clean_text(row.get("三级分类")),
        )
    )
    return [{col: row.get(col, "") for col in ordered_columns} for row in inflow_rows]


def main() -> None:
    rows = build_detail_rows()
    OUT_JSON.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"rows={len(rows)}")
    print(OUT_JSON)


if __name__ == "__main__":
    main()
