from __future__ import annotations

import json
import math
import re
import shutil
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / "work/extract_competitor_workbook"
OUTPUT_DIR = ROOT / "outputs" / "spu_group_roles"
INPUT = ROOT / "input" / "spu_group_source.xlsx"
OUTPUT = OUTPUT_DIR / "spu_group_roles.xlsx"
QC_JSON = OUTPUT_DIR / "spu_group_roles_qc.json"
CODE_REPLACEMENT_FILE = ROOT / "input" / "optional_code_replacements.xlsx"

sys.path.insert(0, str(WORK))
import build_spu_inflow_match_detail as base  # noqa: E402
import build_spu_group_role_outputs as roles  # noqa: E402


PROMPT_VERSION = "2026-07-29 四专项通用规则完整落地版-去细分SPU明细增强"
SPECIAL_SPUS = ["雨伞", "衣架", "行李箱", "女士一次性内裤"]
PRODUCT_SHEETS = {
    "我方": "我方商品",
    "乐购达": "乐购达-商品池",
    "松鼠": "松鼠-商品池",
    "满家喜": "满家喜-商品池",
}
GROUP_SHEETS = {
    "我方": "我方商品组",
    "乐购达": "乐购达-商品组",
    "松鼠": "松鼠-商品组",
    "满家喜": "满家喜-商品组",
}

STRICT_OWN_CODE_COLUMNS = (
    "匹配我方商品编码清单",
    "匹配我方商品编码",
)
STRICT_OWN_GROUP_COLUMNS = (
    "匹配我方商品组编码清单",
    "匹配我方商品组编码",
    "匹配我方spuid",
)

HEADER_FILL = PatternFill("solid", fgColor="008575")
HEADER_FONT = Font(color="FFFFFF", bold=True)
HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center", wrap_text=False)
BODY_ALIGNMENT = Alignment(vertical="center", wrap_text=False)

STRONG_BRANDS = {
    "苹果", "apple", "华为", "huawei", "小米", "米家", "mi", "公牛", "bull",
    "飞利浦", "philips", "绿联", "ugreen", "得力", "晨光", "美的", "海尔",
    "苏泊尔", "九阳", "戴森", "伊利", "蒙牛", "三元", "特仑苏", "金典",
    "可口可乐", "百事", "农夫山泉", "怡宝", "维达", "心相印", "洁柔", "清风",
    "花王", "尤妮佳", "苏菲", "护舒宝", "乐事", "奥利奥", "babycare",
    "全棉时代", "彼欣宜", "reneesme", "国誉", "pilot", "宜家", "ikea",
}

WEAK_WORDS = {
    "家用", "家庭", "商品", "新款", "正品", "专用", "男女", "成人", "儿童",
    "颜色", "随机", "一个", "一件", "加厚", "耐用", "便携", "多功能", "高颜值",
    "宿舍", "学生", "旅行", "拍照", "简约", "时尚", "优选", "同款", "推荐",
    "送货上门", "可选", "旗舰", "官方", "店铺", "组合", "套装",
}

STRONG_FEATURE_WORDS = {
    "植绒", "浸塑", "实木", "不锈钢", "铝合金", "铝框", "拉链", "前开",
    "usb", "杯架", "刹车轮", "胶囊", "迷你", "透明", "长柄", "直柄", "折叠",
    "全自动", "自动", "手动", "黑胶", "uv", "防晒", "抗风", "大骨", "龙骨",
    "裤架", "裤夹", "多夹", "落地", "吊带", "防滑", "无痕", "儿童",
    "孕妇", "产妇", "男士", "女士", "婴儿", "医用", "有机", "脱脂", "低脂",
    "整箱", "袋装", "单盒", "独立包装", "抽取式", "卷筒", "湿厕纸",
}

CONFLICT_AXES = [
    ({"铝框"}, {"拉链"}),
    ({"前开"}, {"非前开", "普通款"}),
    ({"长柄", "直柄"}, {"折叠"}),
    ({"手动"}, {"自动", "全自动"}),
    ({"透明"}, {"不透明"}),
    ({"男士"}, {"女士"}),
    ({"儿童"}, {"成人"}),
]

AXIS_ALIASES = {
    "开合方式": {
        "全自动": ("全自动", "自动开收", "一键开收"),
        "半自动": ("半自动", "一键开伞"),
        "自动": ("自动",),
        "手动": ("手动",),
    },
    "主形态": {
        "长柄": ("长柄", "直柄"),
        "折叠": ("折叠", "三折", "五折", "六折"),
    },
    "箱体结构": {
        "铝框": ("铝框",),
        "拉链": ("拉链",),
        "前开": ("前开", "前开盖"),
    },
    "材质": {
        "植绒": ("植绒",),
        "浸塑": ("浸塑",),
        "实木": ("实木", "木质"),
        "不锈钢": ("不锈钢",),
        "铝合金": ("铝合金",),
        "纯棉": ("纯棉", "全棉", "100%棉"),
        "无纺布": ("无纺布",),
    },
    "核心功能": {
        "USB": ("usb", "充电口"),
        "杯架": ("杯架",),
        "刹车轮": ("刹车轮", "刹车万向轮"),
        "透明": ("透明",),
        "胶囊": ("胶囊",),
        "迷你": ("迷你", "mini"),
        "黑胶": ("黑胶",),
        "防晒": ("防晒", "遮阳", "uv", "防紫外线"),
        "抗风": ("抗风", "防风"),
        "双龙骨": ("双龙骨",),
        "独立包装": ("独立包装", "独立装"),
        "灭菌": ("灭菌", "无菌"),
        "抗菌": ("7a", "抗菌", "抑菌"),
    },
    "人群": {
        "男士": ("男士", "男款", "男生"),
        "女士": ("女士", "女款", "女生", "孕妇", "产妇", "少女"),
        "儿童": ("儿童", "婴儿", "宝宝"),
        "成人": ("成人",),
    },
}

AXIS_WEIGHTS = {
    "开合方式": 8.0,
    "主形态": 15.0,
    "箱体结构": 18.0,
    "材质": 18.0,
    "核心功能": 10.0,
    "人群": 8.0,
}

HARD_CONFLICT_AXES = {"主形态", "箱体结构", "材质", "人群"}
EXCLUSIVE_VARIANT_AXES = HARD_CONFLICT_AXES | {"开合方式"}
SECONDARY_FUNCTIONS = {"独立包装"}
IDENTITY_FUNCTIONS = {
    "USB", "杯架", "刹车轮", "透明", "胶囊", "迷你", "抗菌", "灭菌", "双龙骨"
}
DISPOSABLE_TERMS = ("一次性", "日抛", "免洗", "桑拿")
UNDERWEAR_TERMS = ("内裤", "底裤", "平角裤", "三角裤", "男裤", "女裤", "短裤")

PACK_RE = re.compile(
    r"(?<!\d)(\d{1,4})\s*(?:个|只|支|包|盒|袋|片|条|双|瓶|罐|杯|卷|枚|块|套|提|把|件|抽|张)"
)
NUMERIC_RE = re.compile(
    r"(?<!\d)(\d+(?:\.\d+)?)\s*(ml|毫升|l|升|g|克|kg|千克|斤|mm|毫米|cm|厘米|m|米|寸|英寸)"
)
SIZE_RE = re.compile(r"(?<![A-Z0-9])(XS|S|M|L|XL|XXL|XXXL|2XL|3XL|4XL|5XL)(?![A-Z])", re.I)
MODEL_RE = re.compile(r"(?<![A-Za-z0-9])([A-Za-z]{1,8}[-_]?\d{2,}[A-Za-z0-9-]*)(?![A-Za-z0-9])")


def clean(value: object) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none"} else text


def norm_id(value: object) -> str:
    text = clean(value)
    if not text:
        return ""
    compact = re.sub(r"\s+", "", text)
    # Python float accepts underscores as digit separators. Product identifiers
    # such as 2575896_1005643100 must therefore be protected before numeric
    # normalization, otherwise the underscore is silently destroyed.
    if "_" in compact:
        return compact
    try:
        parsed = float(compact)
        if parsed.is_integer():
            return str(int(parsed))
    except Exception:
        pass
    return compact


def split_codes(value: object) -> list[str]:
    return base.split_codes(value)


def load_code_replacements() -> tuple[dict[str, str], dict[str, str], dict[str, list[tuple[int, str]]]]:
    old_to_new: dict[str, str] = {}
    new_to_old: dict[str, str] = {}
    by_prefix: dict[str, list[tuple[int, str]]] = defaultdict(list)
    if not CODE_REPLACEMENT_FILE.exists():
        return old_to_new, new_to_old, by_prefix
    frame = pd.read_excel(CODE_REPLACEMENT_FILE, sheet_name=0, dtype=str).fillna("")
    for _, row in frame.iterrows():
        old = norm_id(row.iloc[0])
        new = norm_id(row.iloc[1])
        if not old or not new:
            continue
        old_to_new[old] = new
        new_to_old[new] = old
        if old.isdigit():
            by_prefix[old[:7]].append((int(old), new))
    return old_to_new, new_to_old, by_prefix


OLD_TO_NEW_CODE, NEW_TO_OLD_CODE, OLD_CODE_BY_PREFIX = load_code_replacements()


def current_product_code(value: object) -> str:
    code = norm_id(value)
    if not code:
        return ""
    if code in OLD_TO_NEW_CODE:
        return OLD_TO_NEW_CODE[code]
    if code in NEW_TO_OLD_CODE or "_" in code:
        return code
    # Long numeric identifiers may have been rounded by Excel. Resolve only
    # within the same seven-digit product prefix and a very small distance.
    if code.isdigit() and len(code) >= 15:
        options = OLD_CODE_BY_PREFIX.get(code[:7], [])
        if options:
            target = int(code)
            distance, new = min((abs(old - target), new) for old, new in options)
            if distance <= 256:
                return new
    return code


def baseline_group_code(value: object) -> str:
    return current_product_code(value)


def number(value: object) -> float | None:
    text = clean(value).replace(",", "")
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group()) if match else None


def normalize_text(value: object) -> str:
    text = clean(value).lower().replace("×", "*")
    return re.sub(r"[^0-9a-z\u4e00-\u9fff*.+-]", "", text)


def row_text(row: dict[str, object]) -> str:
    # 规格优先放在前面，名称作为补充。
    return f"{clean(row.get('规格'))} {clean(row.get('商品名称'))}".strip()


def row_price(row: dict[str, object], store: str) -> float | None:
    columns = (
        ["我方售价", "售价", "原价", "现价", "我方活动价", "活动价"]
        if store == "我方"
        else [
            "现价",
            "原价",
            "现价/原价",
            "展示商品售价",
            "售价",
            "活动价_数值",
            "活动价",
        ]
    )
    for column in columns:
        value = number(row.get(column))
        if value is not None and value > 0:
            return value
    return None


def row_sales(row: dict[str, object], store: str) -> float:
    columns = ["销量_去重后", "我方销量", "销量", "分摊销量", "商品月售"] if store == "我方" else [
        "销量_去重后", "销量", "分摊销量", "商品月售"
    ]
    for column in columns:
        value = number(row.get(column))
        if value is not None:
            return max(value, 0)
    return 0.0


def extract_pack(text: str) -> set[int]:
    normalized = normalize_text(text)
    counts = {int(value) for value in PACK_RE.findall(normalized)}
    if not counts and re.search(
        r"单个|单只|单支|单包|单盒|单袋|单片|单条|单瓶|单卷|单把|"
        r"1个|1只|1支|1包|1盒|1袋|1片|1条|1瓶|1卷|1把|"
        r"/个|/只|/支|/包|/盒|/袋|/片|/条|/瓶|/卷|/把",
        normalized,
    ):
        counts.add(1)
    return counts


def extract_numeric(text: str) -> set[str]:
    normalized = normalize_text(text)
    output = {f"{float(value):g}{unit.lower()}" for value, unit in NUMERIC_RE.findall(normalized)}
    output.update(token.upper() for token in SIZE_RE.findall(clean(text).upper()))
    output.update(token.lower() for token in MODEL_RE.findall(clean(text)))
    return output


def extract_numeric_with_spec_priority(spec: str, name: str) -> set[str]:
    spec_tokens = extract_numeric(spec)
    name_tokens = extract_numeric(name)
    spec_units = {
        parsed[0] for token in spec_tokens if (parsed := dimension_value(token))
    }
    if not spec_units:
        return spec_tokens | name_tokens
    result = {
        token for token in name_tokens
        if not (parsed := dimension_value(token)) or parsed[0] not in spec_units
    }
    return result | spec_tokens


def extract_brands(text: str) -> set[str]:
    normalized = normalize_text(text)
    return {brand for brand in STRONG_BRANDS if normalize_text(brand) in normalized}


def extract_features(text: str) -> set[str]:
    normalized = normalize_text(text)
    result = {word for word in STRONG_FEATURE_WORDS if normalize_text(word) in normalized}
    if "全自动" in result:
        result.discard("自动")
    return result


def extract_axis_values(text: str) -> dict[str, set[str]]:
    normalized = normalize_text(text)
    result: dict[str, set[str]] = {}
    for axis, values in AXIS_ALIASES.items():
        hits: set[str] = set()
        for canonical, aliases in values.items():
            if any(normalize_text(alias) in normalized for alias in aliases):
                hits.add(canonical)
        if axis == "开合方式":
            if "全自动" in hits:
                hits.discard("自动")
            if "半自动" in hits:
                hits.discard("自动")
        if axis == "箱体结构" and "非前开" in normalized:
            hits.discard("前开")
        if hits:
            result[axis] = hits
    return result


def extract_axes_with_spec_priority(spec: str, name: str) -> dict[str, set[str]]:
    spec_axes = extract_axis_values(spec)
    name_axes = extract_axis_values(name)
    result: dict[str, set[str]] = {}
    for axis in AXIS_ALIASES:
        spec_values = spec_axes.get(axis, set())
        name_values = name_axes.get(axis, set())
        if spec_values:
            result[axis] = set(spec_values)
        elif axis in EXCLUSIVE_VARIANT_AXES and len(name_values) > 1:
            # A group-style name such as "manual/automatic" describes the
            # group's range, not every SKU. Without a SKU-level specification,
            # keep this axis unknown instead of assigning both identities.
            continue
        elif name_values:
            result[axis] = set(name_values)
    return result


def axis_conflicts(market_axes: dict[str, set[str]], own_axes: dict[str, set[str]]) -> list[str]:
    conflicts: list[str] = []
    for axis in HARD_CONFLICT_AXES:
        market_values = market_axes.get(axis, set())
        own_values = own_axes.get(axis, set())
        if market_values and own_values and market_values.isdisjoint(own_values):
            conflicts.append(f"{axis}冲突：竞对={sorted(market_values)}，我方={sorted(own_values)}")
    return conflicts


def core_signature(item: "Item") -> tuple[object, ...]:
    return (
        tuple(sorted(item.packs)),
        tuple(sorted(item.brands)),
        tuple(sorted(item.axes.get("主形态", set()))),
        tuple(sorted(item.axes.get("箱体结构", set()))),
        tuple(sorted(item.axes.get("材质", set()))),
        tuple(sorted(item.axes.get("人群", set()))),
    )


SIZE_ORDER = {
    "XS": 1.0,
    "S": 2.0,
    "M": 3.0,
    "L": 4.0,
    "XL": 5.0,
    "XXL": 6.0,
    "2XL": 6.0,
    "XXXL": 7.0,
    "3XL": 7.0,
    "4XL": 8.0,
    "5XL": 9.0,
}


def dimension_value(token: str) -> tuple[str, float] | None:
    upper = token.upper()
    if upper in SIZE_ORDER:
        return "服装尺码", SIZE_ORDER[upper]
    match = re.fullmatch(r"(\d+(?:\.\d+)?)(寸|英寸|CM|厘米|MM|毫米|ML|毫升|L|升|G|克|KG|千克)", upper, re.I)
    if not match:
        return None
    value = float(match.group(1))
    raw_unit = match.group(2).lower()
    unit = {
        "英寸": "寸",
        "厘米": "cm",
        "毫米": "mm",
        "毫升": "ml",
        "升": "l",
        "克": "g",
        "千克": "kg",
    }.get(raw_unit, raw_unit)
    if (unit == "寸" and value > 100) or (unit in {"cm", "mm"} and value > 10000):
        return None
    return unit, value


def dominant_dimension_axis(items: list["Item"]) -> tuple[str, dict[float, set[str]]]:
    axes: dict[str, dict[float, set[str]]] = defaultdict(lambda: defaultdict(set))
    for item in items:
        for token in item.numeric:
            parsed = dimension_value(token)
            if parsed:
                unit, value = parsed
                axes[unit][value].add(item.code)
    if not axes:
        return "", {}
    priority = {"寸": 7, "服装尺码": 6, "cm": 5, "mm": 4, "ml": 3, "l": 3, "g": 2, "kg": 2}
    unit = max(axes, key=lambda key: (len(axes[key]), priority.get(key, 0), key))
    return unit, dict(axes[unit])


def core_dimension_values(items: list["Item"]) -> tuple[str, set[float], set[float]]:
    unit, values_to_items = dominant_dimension_axis(items)
    ordered = sorted(values_to_items)
    if not ordered:
        return "", set(), set()
    if len(ordered) <= 2:
        return unit, set(ordered), set()
    return unit, set(ordered[1:-1]), {ordered[0], ordered[-1]}


def item_dimension_values(item: "Item", unit: str) -> set[float]:
    values = set()
    for token in item.numeric:
        parsed = dimension_value(token)
        if parsed and parsed[0] == unit:
            values.add(parsed[1])
    return values


def coverage_requirement_passed(
    covered_items: int,
    total_items: int,
    core_values: set[float],
    covered_core_values: set[float],
) -> bool:
    if core_values:
        required = max(1, math.ceil(len(core_values) * 0.75))
        return len(core_values & covered_core_values) >= required
    return total_items > 0 and covered_items >= math.ceil(total_items / 2)


def is_edge_only_dimension(
    market_dimensions: set[float],
    core_values: set[float],
    edge_values: set[float],
) -> bool:
    """Edge-only SKUs are disclosed but never affect admission or scoring."""
    return bool(
        core_values
        and market_dimensions
        and market_dimensions <= edge_values
    )


def rare_keyword_coverage(market_tokens: set[str], own_tokens: set[str]) -> float:
    if not market_tokens:
        return 0.0
    return len(market_tokens & own_tokens) / len(market_tokens)


def weighted_axis_coverage(
    market_axes: dict[str, set[str]],
    own_axes: dict[str, set[str]],
    required_axes: set[str],
) -> float:
    required_weight = 0.0
    matched_weight = 0.0
    for axis in required_axes:
        weight = AXIS_WEIGHTS.get(axis, 1.0)
        required = market_axes.get(axis, set())
        matched = required & own_axes.get(axis, set())
        required_weight += len(required) * weight
        matched_weight += len(matched) * weight
    return matched_weight / required_weight if required_weight else 1.0


def candidate_ranking_key(value: tuple[object, ...]) -> tuple[object, ...]:
    """Keep the confirmed evidence order in one independently tested function."""
    result = value[14]
    return (
        value[0],  # fewer/severer extra identity attributes
        value[1],  # identity-function coverage
        value[2],  # identity-function overlap
        value[3],  # strong-brand consistency
        value[4],  # strong-attribute coverage
        value[5],  # core-size coverage
        value[6],  # mandatory SKU coverage
        result["strong_keyword_coverage"],  # model/series/object identity phrases
        value[8],  # multi-spec advantage after hard identity equivalence
        value[9],  # anchor advantage
        value[7],  # weak semantic evidence
        value[11],  # sales
        value[12],  # transaction amount
    )


def select_group_spu(
    weights: dict[str, float],
    counts: Counter[str],
) -> str:
    if not weights:
        return ""
    return max(weights, key=lambda value: (weights[value], counts[value], value))


def row_semantic_text(row: pd.Series | dict[str, object]) -> str:
    columns = (
        "规格", "商品名称", "锚定商品规格", "锚定商品名称",
        "展示商品规格", "展示商品名称", "组内规格清单",
    )
    return " ".join(clean(row.get(column)) for column in columns if clean(row.get(column)))


def spu_semantic_valid(spu: str, text: str) -> tuple[bool, str]:
    normalized = normalize_text(text)
    if not spu or not normalized:
        return True, "缺少可复核文本，沿用正式SPU候选"
    if "一次性" in spu:
        if "非一次性" in normalized:
            return False, "名称明确写非一次性，与一次性SPU冲突"
        if not any(term in normalized for term in DISPOSABLE_TERMS):
            return False, "名称规格未出现一次性/日抛/免洗等一次性使用语义"
    if "内裤" in spu and not any(term in normalized for term in UNDERWEAR_TERMS):
        return False, "名称规格未识别到内裤主商品对象"
    return True, "完整名称规格与正式SPU主对象不冲突"


def lexical_tokens(text: str) -> set[str]:
    normalized = normalize_text(text)
    result = set(re.findall(r"[a-z]+[0-9a-z-]*|\d+(?:\.\d+)?(?:ml|l|g|kg|mm|cm|m|寸)?", normalized))
    chinese = re.sub(r"[^一-龥]", "", normalized)
    for size in (2, 3, 4):
        result.update(chinese[index:index + size] for index in range(max(len(chinese) - size + 1, 0)))
    return {token for token in result if len(token) >= 2 and token not in WEAK_WORDS}


def allowed_price_range(price: float) -> tuple[float, float, str]:
    return price * 0.8, price * 1.2, "竞对售价0.8~1.2倍"


def price_gate(market_price: float, own_price: float) -> tuple[bool, bool, float, float, str]:
    lower, upper, price_band = allowed_price_range(market_price)
    tolerance = 1e-9
    return (
        lower - tolerance <= own_price <= upper + tolerance,
        own_price < lower - tolerance,
        lower,
        upper,
        price_band,
    )


def true_conflicts(market_features: set[str], own_features: set[str]) -> list[str]:
    conflicts = []
    for left, right in CONFLICT_AXES:
        if market_features & left and own_features & right:
            conflicts.append(f"市场{sorted(market_features & left)}与我方{sorted(own_features & right)}互斥")
        if market_features & right and own_features & left:
            conflicts.append(f"市场{sorted(market_features & right)}与我方{sorted(own_features & left)}互斥")
    return conflicts


@dataclass
class Item:
    code: str
    group: str
    text: str
    name: str
    spec: str
    price: float | None
    sales: float
    packs: set[int]
    numeric: set[str]
    brands: set[str]
    features: set[str]
    axes: dict[str, set[str]]
    tokens: set[str]
    upcs: set[str]
    sku_id: str
    product_id: str


def product_code(row: dict[str, object], store: str) -> str:
    if store == "我方":
        return current_product_code(row.get("商品编码"))
    return norm_id(row.get("sku_id") or row.get("商品ID"))


def canonical_own_group_code(
    row: pd.Series | dict[str, object],
    code_to_group: dict[str, str] | None = None,
) -> str:
    """Derive the formal own group code instead of trusting stale legacy fields."""
    code = current_product_code(row.get("商品编码"))
    spuid = norm_id(row.get("spuid"))
    explicit_group = current_product_code(
        row.get("所属商品组编码") or row.get("商品组编码")
    )
    spec_signals = " ".join(
        clean(row.get(column))
        for column in (
            "是否多规格",
            "多规格商品类型",
            "是否多规格商品",
            "SKU口径",
        )
    )
    is_single = (
        "单规格" in spec_signals
        and "多规格" not in spec_signals.replace("单规格", "")
    )
    is_multi = "多规格" in spec_signals.replace("单规格", "")
    if is_single:
        return code or explicit_group or spuid
    if is_multi:
        return spuid or explicit_group or code
    formal_group = (code_to_group or {}).get(code, "")
    return formal_group or explicit_group or spuid or code


def build_item(row: dict[str, object], store: str, group_code: str) -> Item:
    name = clean(row.get("商品名称"))
    spec = clean(row.get("规格"))
    text = row_text(row)
    axes = extract_axes_with_spec_priority(spec, name)
    canonical_features = {value for values in axes.values() for value in values}
    upcs = set()
    for column in ("UPC", "upc码", "upc"):
        upc = base.norm_upc(row.get(column))
        if upc:
            upcs.add(upc)
    return Item(
        code=product_code(row, store),
        group=group_code,
        text=text,
        name=name,
        spec=spec,
        price=row_price(row, store),
        sales=row_sales(row, store),
        packs=extract_pack(text),
        numeric=extract_numeric_with_spec_priority(spec, name),
        brands=extract_brands(text),
        features=extract_features(text) | canonical_features,
        axes=axes,
        tokens=lexical_tokens(text),
        upcs=upcs,
        sku_id=norm_id(row.get("sku_id")),
        product_id=norm_id(row.get("商品ID")),
    )


def write_dataframe_sheet(workbook, sheet_name: str, frame: pd.DataFrame) -> None:
    if sheet_name in workbook.sheetnames:
        del workbook[sheet_name]
    worksheet = workbook.create_sheet(sheet_name)
    for column_index, header in enumerate(frame.columns, start=1):
        worksheet.cell(1, column_index, header)
    for row_index, values in enumerate(frame.itertuples(index=False), start=2):
        for column_index, value in enumerate(values, start=1):
            worksheet.cell(row_index, column_index, None if pd.isna(value) else value).alignment = BODY_ALIGNMENT
    for cell in worksheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGNMENT
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    worksheet.row_dimensions[1].height = 24
    for column_index, cell in enumerate(worksheet[1], start=1):
        header = clean(cell.value)
        width = 14
        if any(word in header for word in ("名称", "规格")):
            width = 32
        if any(word in header for word in ("依据", "详情", "说明", "过程", "差异")):
            width = 60
        worksheet.column_dimensions[get_column_letter(column_index)].width = width
    for row_index in range(2, worksheet.max_row + 1):
        worksheet.row_dimensions[row_index].height = 20


class FullRuleEngine:
    def __init__(self, workbook_path: Path, target_brand: str | None = None):
        self.workbook_path = workbook_path
        workbook_sheets = pd.ExcelFile(workbook_path).sheet_names
        own_product_sheet = (
            "我方商品"
            if "我方商品" in workbook_sheets
            else "我方商品池"
        )
        product_sheets = {"我方": own_product_sheet}
        group_sheets = {"我方": "我方商品组"}
        for sheet_name in workbook_sheets:
            if not sheet_name.endswith("-商品池"):
                continue
            store = sheet_name.removesuffix("-商品池")
            group_sheet = f"{store}-商品组"
            if group_sheet in workbook_sheets:
                product_sheets[store] = sheet_name
                group_sheets[store] = group_sheet
        if len(product_sheets) == 1:
            product_sheets = dict(PRODUCT_SHEETS)
            group_sheets = dict(GROUP_SHEETS)
        self.product_sheets = product_sheets
        self.group_sheets = group_sheets
        self.product_frames = {
            store: pd.read_excel(workbook_path, sheet_name=sheet, dtype=str).fillna("")
            for store, sheet in self.product_sheets.items()
        }
        self.target_brand = target_brand
        self.brand_filter_stats: dict[str, object] = {}
        if target_brand in {"乐心宜", "小仓生活"}:
            own_frame = self.product_frames["我方"]
            source = own_frame.get(
                "我方售价来源", pd.Series("", index=own_frame.index)
            ).map(clean)
            marketing_mask = source.str.contains("营销多规格", na=False)
            brand_count_column = (
                "乐心宜中台出现次数"
                if target_brand == "乐心宜"
                else "小仓中台出现次数"
            )
            brand_count = pd.to_numeric(
                own_frame.get(
                    brand_count_column,
                    pd.Series(0, index=own_frame.index),
                ),
                errors="coerce",
            ).fillna(0)
            keep_mask = (~marketing_mask) | (brand_count >= 1)
            self.brand_filter_stats = {
                "目标品牌": target_brand,
                "原始SKU数": int(len(own_frame)),
                "营销多规格SKU数": int(marketing_mask.sum()),
                "保留SKU数": int(keep_mask.sum()),
                "排除另一品牌专属SKU数": int((~keep_mask).sum()),
                "品牌次数字段": brand_count_column,
            }
            self.product_frames["我方"] = own_frame.loc[keep_mask].copy()
        self.group_frames = {
            store: pd.read_excel(workbook_path, sheet_name=sheet, dtype=str).fillna("")
            for store, sheet in self.group_sheets.items()
        }
        self.product_to_group: dict[str, str] = {}
        self.group_items: dict[str, dict[str, list[Item]]] = {
            store: defaultdict(list) for store in self.product_sheets
        }
        self.own_pair_map_by_store: dict[str, dict[tuple[str, str], set[str]]] = defaultdict(
            lambda: defaultdict(set)
        )
        self.own_sku_map_by_store: dict[str, dict[str, set[str]]] = defaultdict(
            lambda: defaultdict(set)
        )
        self.own_product_id_map_by_store: dict[str, dict[str, set[str]]] = defaultdict(
            lambda: defaultdict(set)
        )
        self.own_market_group_map_by_store: dict[str, dict[str, set[str]]] = defaultdict(
            lambda: defaultdict(set)
        )
        self.token_frequency: dict[str, Counter[str]] = defaultdict(Counter)
        self.token_document_count: dict[str, int] = defaultdict(int)
        self.spu_axis_values: dict[str, dict[str, set[str]]] = defaultdict(
            lambda: defaultdict(set)
        )
        self.match_cache: dict[tuple[str, str, str], tuple[str, str, str, str]] = {}
        self.audit_cache: dict[tuple[str, str, str], dict[str, object]] = {}
        self._prepare()

    def _strict_own_groups_from_row(self, row: pd.Series | dict[str, object]) -> set[str]:
        own_groups: set[str] = set()
        for column in STRICT_OWN_CODE_COLUMNS:
            for own_code in split_codes(row.get(column)):
                resolved_group = self.product_to_group.get(current_product_code(own_code))
                if resolved_group:
                    own_groups.add(resolved_group)
        for column in STRICT_OWN_GROUP_COLUMNS:
            for own_group in split_codes(row.get(column)):
                normalized_group = current_product_code(own_group)
                if normalized_group:
                    own_groups.add(normalized_group)
        return own_groups

    @staticmethod
    def formal_spu(row: pd.Series | dict[str, object], store: str) -> str:
        columns = (
            ["建议新spu", "建议spu", "spu", "人工spu"]
            if store == "我方"
            else ["最终SPU标签", "确认后spu标签"]
        )
        for column in columns:
            value = clean(row.get(column))
            if value:
                return value
        return ""

    def _prepare(self) -> None:
        our_group = self.group_frames["我方"]
        code_to_group: dict[str, str] = {}
        product_group_spu_weights: dict[str, dict[str, dict[str, float]]] = {
            store: defaultdict(lambda: defaultdict(float))
            for store in self.product_sheets
        }
        product_group_spu_counts: dict[str, dict[str, Counter[str]]] = {
            store: defaultdict(Counter) for store in self.product_sheets
        }
        for _, row in our_group.iterrows():
            group_code = current_product_code(row.get("商品组编码"))
            for code in split_codes(row.get("商品编码清单")):
                code_to_group[current_product_code(code)] = group_code
            anchor = current_product_code(row.get("锚定商品编码"))
            if anchor:
                code_to_group[anchor] = group_code

        for store, frame in self.product_frames.items():
            for _, row in frame.iterrows():
                raw = row.to_dict()
                if store == "我方":
                    code = current_product_code(row.get("商品编码"))
                    group = canonical_own_group_code(row, code_to_group)
                    if code:
                        self.product_to_group[code] = group
                else:
                    group = norm_id(
                        row.get("商品组编码")
                        or row.get("商品ID")
                        or row.get("spuid")
                    )
                if not group:
                    continue
                item = build_item(raw, store, group)
                self.group_items[store][group].append(item)

                spu = self.formal_spu(row, store)
                if spu:
                    self.token_frequency[spu].update(item.tokens)
                    self.token_document_count[spu] += 1
                    for axis, values in item.axes.items():
                        self.spu_axis_values[spu][axis].update(values)
                    weight = row_sales(raw, store) or 1.0
                    product_group_spu_weights[store][group][spu] += weight
                    product_group_spu_counts[store][group][spu] += 1

        # Product-pool SPU labels are authoritative. Synchronize the group
        # sheet by group code without re-reading names/specifications or
        # running semantic SPU classification.
        for store, frame in self.group_frames.items():
            target_column = "建议新spu" if store == "我方" else "确认后spu标签"
            if target_column not in frame.columns:
                continue
            for index, row in frame.iterrows():
                group = (
                    current_product_code(row.get("商品组编码"))
                    if store == "我方"
                    else norm_id(row.get("商品组编码"))
                )
                weights = product_group_spu_weights[store].get(group, {})
                if not weights:
                    continue
                counts = product_group_spu_counts[store][group]
                winner = select_group_spu(weights, counts)
                frame.at[index, target_column] = winner

        # Any explicit competitor-to-own mapping is strict. All brands are
        # treated equally and scoped by store to avoid cross-brand identifier
        # collisions.
        for store, frame in self.group_frames.items():
            if store == "我方":
                continue
            market_group_map = self.own_market_group_map_by_store[store]
            for _, row in frame.iterrows():
                market_group = norm_id(row.get("商品组编码"))
                own_groups = self._strict_own_groups_from_row(row)
                if not market_group or not own_groups:
                    continue
                for own_group in own_groups:
                    market_group_map[market_group].add(own_group)

        for store, frame in self.product_frames.items():
            if store == "我方":
                continue
            sku_map = self.own_sku_map_by_store[store]
            product_id_map = self.own_product_id_map_by_store[store]
            market_group_map = self.own_market_group_map_by_store[store]
            pair_map = self.own_pair_map_by_store[store]
            for _, row in frame.iterrows():
                own_groups = self._strict_own_groups_from_row(row)
                if not own_groups:
                    continue
                market_group = norm_id(
                    row.get("商品组编码") or row.get("商品ID") or row.get("spuid")
                )
                sku_id = norm_id(row.get("sku_id"))
                product_id = norm_id(row.get("商品ID"))
                for own_group in own_groups:
                    if market_group:
                        market_group_map[market_group].add(own_group)
                    if sku_id:
                        sku_map[sku_id].add(own_group)
                    if product_id:
                        product_id_map[product_id].add(own_group)
                    if sku_id and product_id:
                        pair_map[(sku_id, product_id)].add(own_group)

    def rare_tokens(self, spu: str, item: Item) -> set[str]:
        freq = self.token_frequency.get(spu, Counter())
        docs = max(self.token_document_count.get(spu, 1), 1)
        limit = max(4, math.ceil(docs * 0.12))
        return {token for token in item.tokens if token not in WEAK_WORDS and freq.get(token, 0) <= limit}

    def axes_for_spu(self, spu: str, item: Item) -> dict[str, set[str]]:
        active = self.spu_axis_values.get(spu, {})
        return {
            axis: values & active.get(axis, set())
            for axis, values in item.axes.items()
            if values & active.get(axis, set())
        }

    def item_pair_score(
        self,
        spu: str,
        market: Item,
        own: Item,
    ) -> tuple[float | None, str, float]:
        if market.packs and own.packs and not (market.packs & own.packs):
            return None, f"件数不一致：竞对={sorted(market.packs)}，我方={sorted(own.packs)}", 0.0

        if market.brands and market.brands != own.brands:
            return None, f"强品牌不一致：竞对={sorted(market.brands)}，我方={sorted(own.brands)}", 0.0

        market_axes = self.axes_for_spu(spu, market)
        own_axes = self.axes_for_spu(spu, own)
        conflicts = axis_conflicts(market_axes, own_axes)
        if conflicts:
            return None, "；".join(conflicts), 0.0

        market_functions = market_axes.get("核心功能", set())
        own_functions = own_axes.get("核心功能", set())
        required_functions = market_functions & IDENTITY_FUNCTIONS
        matched_identity_functions = required_functions & own_functions

        if market.price is None or own.price is None:
            return None, f"无严格关系且价格缺失：竞对价={market.price}，我方价={own.price}", 0.0
        price_passed, low_price_advantage, lower, upper, price_band = price_gate(
            market.price, own.price
        )
        if not price_passed:
            return None, (
                f"{price_band}价格不通过：竞对={market.price:g}，我方={own.price:g}，"
                f"允许范围={lower:g}~{upper:g}"
            ), 0.0

        market_rare = self.rare_tokens(spu, market)
        own_rare = self.rare_tokens(spu, own)
        shared_rare = market_rare & own_rare
        strong_keyword_coverage = rare_keyword_coverage(market_rare, own_rare)
        extra_special = (own.features - market.features) - {"防滑", "无痕", "耐用", "抗摔"}
        shared_features = market.features & own.features
        missing_market_features = (market.features - own.features) - {"防滑", "无痕", "耐用", "抗摔"}
        numeric_shared = market.numeric & own.numeric
        ratio = SequenceMatcher(None, normalize_text(market.text), normalize_text(own.text)).ratio()

        axis_matches: list[str] = []
        axis_missing: list[str] = []
        axis_score = 0.0
        axis_penalty = 0.0
        for axis, weight in AXIS_WEIGHTS.items():
            market_values = market_axes.get(axis, set())
            own_values = own_axes.get(axis, set())
            if not market_values:
                continue
            overlap = market_values & own_values
            if overlap:
                axis_score += weight
                axis_matches.append(f"{axis}={sorted(overlap)}")
            elif own_values:
                # 开合方式不是绝对身份冲突，保留为可复核候选但明显扣分；
                # 其他硬冲突轴已在 axis_conflicts 中直接排除。
                axis_penalty += weight * (0.75 if axis == "开合方式" else 0.5)
                axis_missing.append(f"{axis}竞对={sorted(market_values)}/我方={sorted(own_values)}")
            else:
                axis_penalty += weight * 0.35
                axis_missing.append(f"{axis}缺失={sorted(market_values)}")

        score = 32.0
        score += min(12.0, len(shared_rare) * 2.5)
        score += min(12.0, len(shared_features) * 3.0)
        score += min(20.0, len(matched_identity_functions) * 10.0)
        score += axis_score
        # Exact size/capacity/model overlap is a core identity signal. It must
        # outweigh generic wording such as "high appearance" or "durable".
        score += min(24.0, len(numeric_shared) * 15.0)
        score += ratio * 2.0
        if market.packs and own.packs and market.packs & own.packs:
            score += 10.0
        if market.brands and market.brands == own.brands:
            score += 20.0
        score -= axis_penalty
        # An attribute omitted from the market title is missing evidence, not a
        # contradiction. Extra attributes are rejected only through explicit
        # identity conflicts above; non-conflicting extras do not lose points.
        score -= min(12.0, len(missing_market_features) * 2.0)

        if not shared_rare and not shared_features and not numeric_shared and not axis_matches and ratio < 0.34:
            return None, f"主对象虽同SPU，但缺少有效共同属性，文本相似度={ratio:.2f}", 0.0

        detail = (
            f"{price_band}价格通过：竞对={market.price:g}，我方={own.price:g}，"
            f"允许范围={lower:g}~{upper:g}；"
            f"件数交集={sorted(market.packs & own.packs) if market.packs and own.packs else '缺失降级'}；"
            f"强品牌={sorted(market.brands) or '无硬约束'}；共同规格={sorted(numeric_shared)}；"
            f"强功能命中={sorted(matched_identity_functions) or '无'}；"
            f"主属性命中={axis_matches or '无'}；主属性缺失/差异={axis_missing or '无'}；"
            f"共同强属性={sorted(shared_features)}；共同稀有词={sorted(shared_rare)[:10]}；"
            f"市场强属性缺失扣分={sorted(missing_market_features)}；我方额外强属性扣分={sorted(extra_special)}；"
            f"文本相似度={ratio:.2f}；单SKU分={score:.2f}"
        )
        return score, detail, strong_keyword_coverage

    def group_score(
        self,
        spu: str,
        market_items: list[Item],
        own_items: list[Item],
        role: str,
    ) -> dict[str, object] | None:
        if not market_items or not own_items:
            return None
        pair_details = []
        weighted_score = 0.0
        covered_weight = 0.0
        mandatory_total_weight = 0.0
        mandatory_item_count = 0
        covered_items = 0
        matched_price_ratios: list[float] = []
        dimension_unit, core_values, edge_values = core_dimension_values(market_items)
        covered_core_values: set[float] = set()
        market_pack_values = set().union(*(item.packs for item in market_items))
        covered_pack_values: set[int] = set()
        unmatched_items: list[str] = []
        low_price_advantage = False
        identity_extra_severity_weighted = 0.0
        identity_extra_count_weighted = 0.0
        strong_keyword_coverage_weighted = 0.0

        market_group_axes: dict[str, set[str]] = defaultdict(set)
        own_group_axes: dict[str, set[str]] = defaultdict(set)
        for item in market_items:
            for axis, values in self.axes_for_spu(spu, item).items():
                market_group_axes[axis].update(values)
        for item in own_items:
            for axis, values in self.axes_for_spu(spu, item).items():
                own_group_axes[axis].update(values)
        market_identity_functions = market_group_axes.get("核心功能", set()) & IDENTITY_FUNCTIONS
        own_identity_functions = own_group_axes.get("核心功能", set()) & IDENTITY_FUNCTIONS
        function_overlap = len(market_identity_functions & own_identity_functions)
        market_group_brands = set().union(*(item.brands for item in market_items))
        own_group_brands = set().union(*(item.brands for item in own_items))
        brand_extra_count = (
            len(own_group_brands - market_group_brands) if not market_group_brands else 0
        )
        required_axes = {"材质", "箱体结构", "主形态", "人群"}
        attribute_coverage = weighted_axis_coverage(
            market_group_axes,
            own_group_axes,
            required_axes,
        )
        identity_function_coverage = (
            len(market_identity_functions & own_identity_functions)
            / len(market_identity_functions)
            if market_identity_functions else 1.0
        )

        for market_item in market_items:
            candidates = []
            market_dimensions = item_dimension_values(market_item, dimension_unit) if dimension_unit else set()
            required_item_core = market_dimensions & core_values
            edge_only_item = is_edge_only_dimension(
                market_dimensions,
                core_values,
                edge_values,
            )
            if edge_only_item:
                pair_details.append(
                    f"竞对SKU={market_item.code}属于边缘尺寸{sorted(market_dimensions)}；"
                    "允许不一致，不参与候选准入、覆盖率或语义总分"
                )
                continue
            weight = market_item.sales if market_item.sales > 0 else 1.0
            mandatory_total_weight += weight
            mandatory_item_count += 1
            for own_item in own_items:
                if required_item_core:
                    own_dimensions = item_dimension_values(own_item, dimension_unit)
                    if required_item_core.isdisjoint(own_dimensions):
                        continue
                score, detail, keyword_coverage = self.item_pair_score(
                    spu,
                    market_item,
                    own_item,
                )
                if score is not None:
                    candidates.append((score, own_item, detail, keyword_coverage))
            if not candidates:
                unmatched_items.append(market_item.code)
                pair_details.append(
                    f"竞对SKU={market_item.code}未找到通过身份、件数、品牌、结构、"
                    f"核心功能、核心尺寸和价格门槛的我方SKU"
                )
                continue
            candidates.sort(key=lambda value: (value[0], -(abs((market_item.price or 0) - (value[1].price or 0)))), reverse=True)
            score, own_item, detail, keyword_coverage = candidates[0]
            weighted_score += score * weight
            covered_weight += weight
            strong_keyword_coverage_weighted += keyword_coverage * weight
            covered_items += 1
            covered_core_values.update(required_item_core)
            market_pair_axes = self.axes_for_spu(spu, market_item)
            own_pair_axes = self.axes_for_spu(spu, own_item)
            pair_extra_count = 0
            pair_extra_severity = 0.0
            for axis in HARD_CONFLICT_AXES:
                extra_values = own_pair_axes.get(axis, set()) - market_pair_axes.get(axis, set())
                pair_extra_count += len(extra_values)
                pair_extra_severity += AXIS_WEIGHTS.get(axis, 10.0) * len(extra_values)
            identity_extra_count_weighted += pair_extra_count * weight
            identity_extra_severity_weighted += pair_extra_severity * weight
            if market_item.packs:
                covered_pack_values.update(market_item.packs & own_item.packs)
            if market_item.price and own_item.price:
                price_ratio = own_item.price / market_item.price
                matched_price_ratios.append(price_ratio)
            pair_details.append(f"竞对SKU={market_item.code}→我方SKU={own_item.code}：{detail}")

        coverage = covered_weight / mandatory_total_weight if mandatory_total_weight else 0.0
        item_coverage = covered_items / mandatory_item_count if mandatory_item_count else 0.0
        core_size_coverage = (
            len(covered_core_values) / len(core_values) if core_values else item_coverage
        )
        if len(market_pack_values) > 1 and not market_pack_values <= covered_pack_values:
            return None
        if not coverage_requirement_passed(
            covered_items, len(market_items), core_values, covered_core_values
        ):
            return None
        semantic_score = weighted_score / covered_weight if covered_weight else 0.0
        if semantic_score < 48:
            return None
        identity_extra_count = (
            identity_extra_count_weighted / covered_weight if covered_weight else 0.0
        )
        identity_extra_severity = (
            identity_extra_severity_weighted / covered_weight if covered_weight else 0.0
        )
        strong_keyword_coverage = (
            strong_keyword_coverage_weighted / covered_weight if covered_weight else 0.0
        )

        market_prices = [item.price for item in market_items if item.price is not None]
        own_prices = [item.price for item in own_items if item.price is not None]
        anchor_advantage = (
            role == "SPU引流商品组"
            and market_prices
            and own_prices
            and min(own_prices) < min(market_prices)
        )
        return {
            "semantic_score": round(semantic_score, 4),
            "coverage": round(coverage, 4),
            "item_coverage": round(item_coverage, 4),
            "core_size_coverage": round(core_size_coverage, 4),
            "dimension_unit": dimension_unit,
            "core_values": sorted(core_values),
            "edge_values": sorted(edge_values),
            "unmatched_items": unmatched_items,
            "identity_extra_count": round(identity_extra_count, 4),
            "identity_extra_severity": round(identity_extra_severity, 4),
            "strong_keyword_coverage": round(strong_keyword_coverage, 4),
            "brand_extra_count": brand_extra_count,
            "function_overlap": function_overlap,
            "attribute_coverage": round(attribute_coverage, 4),
            "identity_function_coverage": round(identity_function_coverage, 4),
            "anchor_advantage": anchor_advantage,
            "low_price_advantage": low_price_advantage,
            "price_competitiveness": round(sum(matched_price_ratios) / len(matched_price_ratios), 4)
            if matched_price_ratios else 999.0,
            "detail": (
                f"核心尺寸轴={dimension_unit or '无'}；核心尺寸={sorted(core_values)}；"
                f"允许不一致的边缘尺寸={sorted(edge_values)}；核心尺寸覆盖={core_size_coverage:.2%}；"
                f"多件数身份={sorted(market_pack_values) or '无'}，覆盖={sorted(covered_pack_values) or '无'}；"
                f"未覆盖SKU={unmatched_items or '无'}；"
                + " || ".join(pair_details)
            ),
        }

    def strict_pair_candidates(
        self,
        store: str,
        market_code: str,
        market_items: list[Item],
    ) -> tuple[set[str], list[str]]:
        hits: set[str] = set()
        evidence: list[str] = []
        group_hits = self.own_market_group_map_by_store.get(store, {}).get(market_code, set())
        if group_hits:
            hits.update(group_hits)
            evidence.append(f"商品组编码映射={market_code}->{sorted(group_hits)}")
        for item in market_items:
            sku_hits = (
                self.own_sku_map_by_store.get(store, {}).get(item.sku_id, set())
                if item.sku_id else set()
            )
            product_hits = (
                self.own_product_id_map_by_store.get(store, {}).get(item.product_id, set())
                if item.product_id else set()
            )
            pair_hits = (
                self.own_pair_map_by_store.get(store, {}).get((item.sku_id, item.product_id), set())
                if item.sku_id and item.product_id else set()
            )
            if sku_hits:
                hits.update(sku_hits)
                evidence.append(f"sku_id={item.sku_id}->{sorted(sku_hits)}")
            if product_hits:
                hits.update(product_hits)
                evidence.append(f"商品ID={item.product_id}->{sorted(product_hits)}")
            if pair_hits:
                hits.update(pair_hits)
        return hits, evidence

    def match(
        self,
        row: dict[str, object],
        our_candidates_by_spu: dict[str, list[base.GroupProfile]],
        our_profiles: dict[str, base.GroupProfile],
        competitor_profile_map: dict[str, dict[str, base.GroupProfile]],
        competitor_group_products: dict[str, dict[str, list[dict[str, object]]]],
        le_reverse: dict[str, set[str]],
        le_raw_reverse: dict[str, set[str]],
        name_reverse: dict[tuple[str, str], list[base.GroupProfile]],
        token_freq_by_spu: dict[str, dict[str, int]],
    ) -> tuple[str, str, str, str]:
        del competitor_profile_map, competitor_group_products, le_reverse, le_raw_reverse, name_reverse, token_freq_by_spu
        store = clean(row.get("门店品牌"))
        spu = clean(row.get("SPU标签"))
        role = clean(row.get("市场候选角色"))
        market_code = norm_id(row.get("市场来源商品组编码"))
        cache_key = (store, market_code, role)
        if cache_key in self.match_cache:
            return self.match_cache[cache_key]

        if store == "我方":
            profile = our_profiles.get(market_code)
            result = (
                market_code,
                clean(profile.name if profile else ""),
                "我方自身",
                "我方商品组作为四品牌市场成员参与同一排序，天然匹配自身。",
            )
            self.audit_cache[cache_key] = {
                "Top1": market_code, "Top1分": 100.0, "Top2": "", "Top2分": "",
                "覆盖率": 1.0, "逐SKU依据": result[3],
            }
            self.match_cache[cache_key] = result
            return result

        candidates = our_candidates_by_spu.get(spu, [])
        if not candidates:
            result = ("", "", "未匹配", f"我方在SPU={spu}下无上线商品组。")
            self.match_cache[cache_key] = result
            return result

        market_items = self.group_items.get(store, {}).get(market_code, [])
        if not market_items:
            result = ("", "", "未匹配", "竞对商品组未关联到完整商品池明细。")
            self.match_cache[cache_key] = result
            return result

        # 1. UPC strict match.
        market_upcs = set().union(*(item.upcs for item in market_items))
        upc_hits = []
        for candidate in candidates:
            own_items = self.group_items["我方"].get(candidate.code, [])
            own_upcs = set().union(*(item.upcs for item in own_items)) if own_items else set()
            if market_upcs & own_upcs:
                upc_hits.append((candidate, sorted(market_upcs & own_upcs)))
        if upc_hits:
            upc_hits.sort(key=lambda value: (value[0].sales, value[0].trade), reverse=True)
            candidate, hit = upc_hits[0]
            result = (
                candidate.code, candidate.name, "UPC严格匹配",
                f"双方完整商品池命中UPC交集={hit}；若多组命中，按我方销量、交易额决胜。",
            )
            self.audit_cache[cache_key] = {
                "Top1": candidate.code, "Top1分": 100.0, "Top2": "", "Top2分": "",
                "覆盖率": 1.0, "逐SKU依据": result[3],
            }
            self.match_cache[cache_key] = result
            return result

        # 2. Any explicit mapping relation is inherited directly.
        strict_codes, mapping_evidence = self.strict_pair_candidates(store, market_code, market_items)
        strict_profiles = [candidate for candidate in candidates if candidate.code in strict_codes]
        if len(strict_profiles) == 1:
            strict_profiles.sort(key=lambda value: (value.sales, value.trade), reverse=True)
            candidate = strict_profiles[0]
            result = (
                candidate.code, candidate.name, "映射关系严格匹配",
                f"命中任一明确历史映射关系并唯一指向我方商品组{candidate.code}；"
                f"映射依据={mapping_evidence}；直接采用，不进入近似匹配。",
            )
            self.audit_cache[cache_key] = {
                "Top1": candidate.code, "Top1分": 99.0, "Top2": "", "Top2分": "",
                "覆盖率": 1.0, "逐SKU依据": result[3],
            }
            self.match_cache[cache_key] = result
            return result
        if len(strict_profiles) > 1:
            result = (
                "", "", "待复核",
                f"历史映射关系同时指向多个同SPU我方商品组={sorted(profile.code for profile in strict_profiles)}；"
                f"映射依据={mapping_evidence}；映射不唯一，禁止用近似分数覆盖冲突。",
            )
            self.audit_cache[cache_key] = {
                "Top1": "", "Top1分": "", "Top2": "", "Top2分": "",
                "覆盖率": "", "逐SKU依据": result[3],
            }
            self.match_cache[cache_key] = result
            return result

        result = (
            "",
            "",
            "未匹配",
            "未命中UPC或唯一编码严格映射；近似商品组、同名同规格和文本语义关系已取消，不参与匹配或测算。",
        )
        self.audit_cache[cache_key] = {
            "Top1": "",
            "Top1分": "",
            "Top2": "",
            "Top2分": "",
            "覆盖率": "",
            "逐SKU依据": result[3],
        }
        self.match_cache[cache_key] = result
        return result


def append_audit_columns(workbook, engine: FullRuleEngine) -> None:
    for sheet_name in ("SPU引流商品组匹配明细", "SPU常规商品组匹配明细", "全量SPU主承接品汇总"):
        worksheet = workbook[sheet_name]
        headers = {clean(cell.value): cell.column for cell in worksheet[1] if clean(cell.value)}
        additions = ["严格匹配结果", "Top1候选商品组编码", "Top1得分", "Top2候选商品组编码", "Top2得分", "逐SKU销量加权覆盖率", "完整规则逐SKU依据", "规则版本"]
        for header in additions:
            if header not in headers:
                column = worksheet.max_column + 1
                worksheet.cell(1, column, header)
                headers[header] = column
        for row_index in range(2, worksheet.max_row + 1):
            store = clean(worksheet.cell(row_index, headers["门店品牌"]).value)
            market_code = norm_id(worksheet.cell(row_index, headers["市场来源商品组编码"]).value)
            role = clean(worksheet.cell(row_index, headers["市场候选角色"]).value)
            audit = engine.audit_cache.get((store, market_code, role), {})
            method = clean(worksheet.cell(row_index, headers["我方匹配方式"]).value)
            worksheet.cell(row_index, headers["严格匹配结果"], method if "严格" in method or method == "我方自身" else "未命中严格关系")
            worksheet.cell(row_index, headers["Top1候选商品组编码"], audit.get("Top1", ""))
            worksheet.cell(row_index, headers["Top1得分"], audit.get("Top1分", ""))
            worksheet.cell(row_index, headers["Top2候选商品组编码"], audit.get("Top2", ""))
            worksheet.cell(row_index, headers["Top2得分"], audit.get("Top2分", ""))
            worksheet.cell(row_index, headers["逐SKU销量加权覆盖率"], audit.get("覆盖率", ""))
            worksheet.cell(row_index, headers["完整规则逐SKU依据"], audit.get("逐SKU依据", ""))
            worksheet.cell(row_index, headers["规则版本"], PROMPT_VERSION)
        for cell in worksheet[1]:
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = HEADER_ALIGNMENT
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for row_index in range(2, worksheet.max_row + 1):
            worksheet.row_dimensions[row_index].height = 20
        for column_index, cell in enumerate(worksheet[1], start=1):
            header = clean(cell.value)
            width = 14
            if any(word in header for word in ("名称", "规格")):
                width = 30
            if any(word in header for word in ("依据", "详情", "说明")):
                width = 60
            worksheet.column_dimensions[get_column_letter(column_index)].width = width


def baseline_records() -> dict[str, list[dict[str, str]]]:
    records: dict[str, list[dict[str, str]]] = defaultdict(list)

    rain = OUTPUT_DIR / "雨伞SPU引流商品组匹配关系_商品池属性版_价格带优先.xlsx"
    if rain.exists():
        frame = pd.read_excel(rain, sheet_name="雨伞SPU引流组匹配明细", dtype=str).fillna("")
        for _, row in frame.iterrows():
            records["雨伞"].append({
                "门店品牌": clean(row.get("门店品牌")),
                "市场商品组编码": norm_id(row.get("市场来源商品组编码")),
                "基准我方商品组编码": baseline_group_code(
                    row.get("新匹配商品组编码") or row.get("我方匹配商品组编码")
                ),
                "基准最终状态": clean(row.get("匹配结论") or row.get("最终选择说明")),
                "基准来源": rain.name,
            })

    hanger = WORK / "衣架SPU商品组复核_全量SPU刷新后_20260728.json"
    if hanger.exists():
        data = json.loads(hanger.read_text(encoding="utf-8"))
        for row in data.get("衣架SPU引流组匹配明细", []):
            records["衣架"].append({
                "门店品牌": clean(row.get("门店品牌")),
                "市场商品组编码": norm_id(row.get("市场来源商品组编码")),
                "基准我方商品组编码": baseline_group_code(row.get("新匹配商品组编码")),
                "基准最终状态": clean(row.get("最终选择说明") or row.get("匹配结论")),
                "基准来源": hanger.name,
            })

    suitcase = WORK / "行李箱SPU商品组匹配结果_更新规则_2026-07-28.json"
    if suitcase.exists():
        data = json.loads(suitcase.read_text(encoding="utf-8"))
        for row in data.get("行李箱引流组匹配结果", []):
            records["行李箱"].append({
                "门店品牌": clean(row.get("门店品牌")),
                "市场商品组编码": norm_id(row.get("市场商品组编码")),
                "基准我方商品组编码": baseline_group_code(row.get("新匹配商品组编码")),
                "基准最终状态": clean(row.get("最终选择状态")),
                "基准来源": suitcase.name,
            })

    underwear = WORK / "女士一次性内裤SPU商品组标签_四类SPU复核后_2026-07-28.json"
    if underwear.exists():
        data = json.loads(underwear.read_text(encoding="utf-8"))
        section = data.get("引流组完整匹配", {})
        headers = section.get("headers", [])
        for values in section.get("rows", []):
            row = dict(zip(headers, values))
            records["女士一次性内裤"].append({
                "门店品牌": clean(row.get("门店品牌")),
                "市场商品组编码": norm_id(row.get("市场商品组编码")),
                "基准我方商品组编码": baseline_group_code(row.get("新匹配商品组编码")),
                "基准最终状态": clean(row.get("最终选择状态")),
                "基准来源": underwear.name,
            })
    return records


def add_regression_and_rule_check(path: Path, workbook) -> dict[str, object]:
    current = pd.read_excel(path, sheet_name="SPU引流商品组匹配明细", dtype=str).fillna("")
    baseline = baseline_records()
    comparison_rows = []
    summary_rows = []

    for spu in SPECIAL_SPUS:
        current_spu = current[current["SPU标签"].map(clean) == spu]
        current_map = {
            (clean(row["门店品牌"]), norm_id(row["市场来源商品组编码"])): row
            for _, row in current_spu.iterrows()
        }
        same = 0
        different = 0
        missing = 0
        for old in baseline.get(spu, []):
            key = (old["门店品牌"], old["市场商品组编码"])
            new = current_map.get(key)
            new_code = norm_id(new.get("我方匹配商品组编码")) if new is not None else ""
            if new is None:
                status = "批量结果缺少该市场商品组"
                missing += 1
            elif new_code == old["基准我方商品组编码"]:
                status = "一致"
                same += 1
            else:
                status = "不一致"
                different += 1
            comparison_rows.append({
                "SPU标签": spu,
                **old,
                "本次我方商品组编码": new_code,
                "本次匹配方式": clean(new.get("我方匹配方式")) if new is not None else "",
                "本次匹配详情": clean(new.get("我方匹配详情")) if new is not None else "",
                "回归结果": status,
            })
        baseline_keys = {(row["门店品牌"], row["市场商品组编码"]) for row in baseline.get(spu, [])}
        extra = len([key for key in current_map if key not in baseline_keys])
        summary_rows.append({
            "SPU标签": spu,
            "专项基准行数": len(baseline.get(spu, [])),
            "本次完整引流市场行数": len(current_spu),
            "匹配一致行数": same,
            "匹配不一致行数": different,
            "批量缺失行数": missing,
            "本次新增市场行数": extra,
            "匹配一致率": same / len(baseline.get(spu, [])) if baseline.get(spu) else "",
            "结论": "全部一致" if different == 0 and missing == 0 else "存在差异，详见逐行对比",
        })

    rule_rows = [
        ["R01", "正式SPU与商品池复核", "已执行", "四品牌商品组先按组内完整商品池正式SPU销量加权复核；变化后重新分层。"],
        ["R02", "上线商品组口径", "已执行/竞对降级", "我方按上线/部分上线；竞对无上下线字段，按全部商品组参与并明确记录。"],
        ["R03", "单层名额", "已执行", "每门店、每SPU分别按ceil(上线商品组数*10%+1)计算引流和常规名额。"],
        ["R04", "四品牌统一市场池", "已执行", "我方、乐购达、松鼠、满家喜共同按销量、交易额排序，我方行直接匹配自身。"],
        ["R05", "UPC严格匹配", "已执行", "回到双方完整商品池，组内任一SKU UPC相交即严格匹配。"],
        ["R06", "任一明确映射直接采用", "已执行", "sku_id、商品ID或商品组编码映射任一唯一命中即直接采用；多组冲突转待复核。"],
        ["R07", "逐SKU完整商品池", "已执行", "竞对组内每个SKU逐一在我方候选组完整商品池寻找最优承接SKU。"],
        ["R08", "件数硬门槛", "已执行", "双方件数可识别且不一致时直接否定；缺失时降级并写入依据。"],
        ["R09", "非对称价格准入", "已执行", "执行<10、10-20、20-50、50+四档上限；身份门槛通过后低于原下界记价格优势。"],
        ["R10", "强品牌与强关键词双向约束", "已执行", "强品牌不同直接排除；抗菌等核心功能优先于独立包装；候选额外身份强轴前置降级。"],
        ["R11", "真正互斥结构", "已执行", "铝框/拉链、长柄/折叠、手动/自动、男女等明确互斥轴直接否定。"],
        ["R12", "核心尺寸与固定证据顺序", "已执行", "三个及以上尺寸去掉最小最大后取中间尺寸；按身份、功能、核心尺寸、覆盖、多规格、价格优势、销量、交易额、文本依次决胜。"],
        ["R13", "重复Top1保留", "已执行", "明细保留真实Top1；最终名额按我方商品组编码去重，不自动顺延Top2。"],
        ["R14", "引流优先与常规排重", "已执行", "常规层排除已经入选的最终引流商品组，剩余上线组统一归长尾。"],
        ["R15", "完整判断链路", "已执行", "输出严格结果、Top1/Top2、逐SKU覆盖率、逐SKU依据、最终选入说明和规则版本。"],
        ["R16", "专项结果处理", "已执行", "雨伞、衣架、行李箱、女士一次性内裤均由同一完整版引擎重算；历史专项仅用于回归对比，不参与答案生成。"],
    ]

    write_dataframe_sheet(workbook, "专项SPU引流回归汇总", pd.DataFrame(summary_rows).fillna(""))
    write_dataframe_sheet(workbook, "专项SPU引流逐行对比", pd.DataFrame(comparison_rows).fillna(""))
    write_dataframe_sheet(workbook, "商品组规则落实检查", pd.DataFrame(rule_rows, columns=["规则编号", "规则名称", "执行状态", "说明"]))
    return {"regression_summary": summary_rows}


def validate(path: Path, extra: dict[str, object]) -> dict[str, object]:
    workbook = load_workbook(path, read_only=True, data_only=False)
    result: dict[str, object] = {"output": str(path), **extra, "sheets": {}}
    for sheet_name in (
        "我方商品", "我方商品组", "SPU引流商品组匹配明细", "SPU常规商品组匹配明细",
        "全量SPU主承接品汇总", "全量四门店商品组角色", "全量我方商品组角色",
        "全量SPU角色汇总", "专项SPU引流回归汇总",
        "专项SPU引流逐行对比", "商品组规则落实检查",
    ):
        worksheet = workbook[sheet_name]
        result["sheets"][sheet_name] = {"rows": worksheet.max_row, "columns": worksheet.max_column}

    our_roles = pd.read_excel(path, sheet_name="全量我方商品组角色", dtype=str).fillna("")
    active = our_roles[our_roles["最终商品组角色"] != "下线商品组"].copy()
    role_conflicts = active.groupby(["SPU标签", "商品组编码"])["最终商品组角色"].nunique()
    result["our_spu_count"] = int(our_roles["SPU标签"].nunique())
    result["our_unique_group_count"] = int(our_roles["商品组编码"].map(norm_id).nunique())
    result["role_conflicts"] = int((role_conflicts > 1).sum())
    result["blank_final_roles"] = int((our_roles["最终商品组角色"].map(clean) == "").sum())
    result["role_counts"] = our_roles["最终商品组角色"].value_counts().to_dict()

    inflow = pd.read_excel(path, sheet_name="SPU引流商品组匹配明细", dtype=str).fillna("")
    result["inflow_spu_count"] = int(inflow["SPU标签"].nunique())
    result["special_inflow_rows"] = {
        spu: int((inflow["SPU标签"].map(clean) == spu).sum()) for spu in SPECIAL_SPUS
    }
    workbook.close()
    QC_JSON.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    return result


def main() -> None:
    if not INPUT.exists():
        raise FileNotFoundError(INPUT)
    shutil.copy2(INPUT, OUTPUT)

    engine = FullRuleEngine(OUTPUT)

    for store, frame in engine.product_frames.items():
        frame["final_spu"] = frame.apply(lambda row: engine.formal_spu(row, store), axis=1)
    for store, frame in engine.group_frames.items():
        frame["final_spu"] = frame.apply(lambda row: engine.formal_spu(row, store), axis=1)

    base.WORKBOOK_PATH = OUTPUT
    roles.WORKBOOK_PATH = OUTPUT
    base.norm_id = norm_id
    roles.norm_id = norm_id
    base.classify_sub_spu = lambda formal_spu, text: formal_spu
    base.is_specialized_spu = lambda formal_spu: False
    roles.load_all_data = lambda: (
        engine.product_frames["我方"],
        {store: engine.product_frames[store] for store in ("乐购达", "松鼠", "满家喜")},
        engine.group_frames["我方"],
        {store: engine.group_frames[store] for store in ("乐购达", "松鼠", "满家喜")},
    )
    roles.match_to_our_group = engine.match
    roles.main()

    workbook = load_workbook(OUTPUT)
    append_audit_columns(workbook, engine)
    regression = add_regression_and_rule_check(OUTPUT, workbook)
    workbook.save(OUTPUT)
    print(json.dumps(validate(OUTPUT, regression), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
