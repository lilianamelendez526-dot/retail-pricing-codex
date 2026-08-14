import json
import math
import re
import sys
from pathlib import Path

import pandas as pd


PROJECT_ROOT = Path(__file__).resolve().parents[2]
INPUT_FILE = Path(sys.argv[1]) if len(sys.argv) > 1 else PROJECT_ROOT / "input" / "store_baseline.xlsx"
WORK_DIR = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(__file__).resolve().parent
OUT_JSON = WORK_DIR / "retail_calc_data.json"


def clean_columns(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def code_text(value):
    if pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def id_text(value):
    value = code_text(value)
    if not value:
        return ""
    if re.fullmatch(r"-?\d+\.0+", value):
        return value.split(".", 1)[0]
    return value


def text(value):
    if value is None or pd.isna(value):
        return ""
    return str(value).strip()


def num(value):
    if value is None or pd.isna(value):
        return None
    try:
        value = float(value)
    except (TypeError, ValueError):
        return None
    if math.isnan(value) or math.isinf(value):
        return None
    return value


def valid_positive(value):
    value = num(value)
    return value is not None and value > 0


def round_price(value):
    value = num(value)
    if value is None:
        return None
    return max(round(value + 1e-9, 2), 0.01)


def ceil_price(value):
    value = num(value)
    if value is None:
        return None
    return max(math.ceil(value * 100 - 1e-9) / 100, 0.01)


def round_money(value):
    value = num(value)
    if value is None:
        return None
    return round(value + 1e-9, 2)


def safe_div(a, b):
    a = num(a)
    b = num(b)
    if a is None or b in (None, 0):
        return None
    return a / b


def is_suspected_non_same_product(my_price, competitor_price):
    ratio = safe_div(competitor_price, my_price)
    my_price = num(my_price)
    competitor_price = num(competitor_price)
    price_gap = None
    if my_price is not None and competitor_price is not None:
        price_gap = abs(competitor_price - my_price)
    return (
        ratio is not None
        and (ratio > 1.2 or ratio < 0.8)
        and price_gap is not None
        and price_gap > 1
    )


def between(value, lower, upper):
    value = num(value)
    return value is not None and lower <= value < upper


def ge(value, threshold):
    value = num(value)
    return value is not None and value >= threshold


def price_band(price):
    price = num(price)
    if price is None or price <= 0:
        return None
    if price <= 3:
        return "0<我方售价<=3"
    if price <= 5:
        return "3<我方售价<=5"
    if price <= 10:
        return "5<我方售价<=10"
    if price <= 50:
        return "10<我方售价<=50"
    return "我方售价>50"


def split_pipe(value):
    raw = text(value)
    if not raw:
        return []
    parts = [p.strip() for p in raw.split("|")]
    result = []
    for part in parts:
        if part and part not in result:
            result.append(part)
    return result


def split_pipe_numeric(value):
    nums = []
    for part in split_pipe(value):
        parsed = num(part)
        if parsed is None:
            continue
        parsed = round(parsed + 1e-9, 4)
        if parsed not in nums:
            nums.append(parsed)
    return nums


TYPE3_PRICE_FACTOR = [
    (0, 3, 0.60),
    (3, 5, 0.85),
    (5, 10, 0.90),
    (10, 20, 0.90),
    (20, 30, 0.90),
    (30, 50, 0.92),
    (50, float("inf"), 0.95),
]


def type3_price_factor(price):
    price = num(price)
    if price is None or price <= 0:
        return None
    for lo, hi, factor in TYPE3_PRICE_FACTOR:
        if price > lo and price <= hi:
            return factor
    return None


TYPE4_FACTOR_TABLE = {
    "竞对强领先-重度": [0.50, 0.50, 0.90, 0.90, 0.90, 0.92, 0.95],
    "竞对强领先-中度": [0.50, 0.70, 0.90, 0.90, 0.90, 0.92, 0.95],
    "竞对弱领先-重度": [0.60, 0.85, 0.95, 0.95, 0.95, 0.95, 0.95],
    "竞对弱领先-中度": [0.70, 0.88, 0.90, 0.90, 0.90, 0.92, 0.95],
}

FOCUS_FACTOR_TABLE = {
    "竞对领先>=10": [0.70, 0.88, 0.90, 0.90, 0.90, 0.92, 0.95],
    "竞对领先0~9": [0.80, 0.90, 0.92, 0.92, 0.92, 0.95, 0.97],
    "我方领先0~9": [0.85, 0.92, 0.95, 0.95, 0.95, 0.95, 0.97],
    "我方领先>=10": [0.90, 0.95, 0.95, 0.95, 0.95, 0.95, 0.97],
}

TYPE4_MARGIN_BUMP = {
    "竞对强领先-重度": 0.03,
    "竞对强领先-中度": 0.03,
    "竞对弱领先-重度": 0.03,
    "竞对弱领先-中度": 0.03,
    "双方焦灼": 0.06,
    "我方弱领先": 0.10,
    "我方强领先": 0.10,
}


def type4_band_index(price):
    price = num(price)
    if price is None or price <= 0:
        return None
    if price <= 3:
        return 0
    if price <= 5:
        return 1
    if price <= 10:
        return 2
    if price <= 20:
        return 3
    if price <= 30:
        return 4
    if price <= 50:
        return 5
    return 6


def type4_sales_type(my_group_sales, competitor_sales):
    my_group_sales = num(my_group_sales) or 0
    competitor_sales = num(competitor_sales)
    if competitor_sales is None:
        return ""
    competitor_lead = competitor_sales - my_group_sales
    my_lead = my_group_sales - competitor_sales
    competitor_multiple = safe_div(competitor_sales, max(my_group_sales, 1)) or 0
    my_multiple = safe_div(my_group_sales, max(competitor_sales, 1)) or 0
    if competitor_lead >= 50 and competitor_multiple >= 2:
        return "竞对强领先-重度"
    if competitor_lead >= 20 and competitor_lead < 50 and competitor_multiple >= 2:
        return "竞对强领先-中度"
    if competitor_lead >= 50 and competitor_multiple < 2:
        return "竞对弱领先-重度"
    if competitor_lead >= 20 and competitor_lead < 50 and competitor_multiple < 2:
        return "竞对弱领先-中度"
    if abs(competitor_sales - my_group_sales) < 20:
        return "双方焦灼"
    if my_lead >= 20 and my_multiple >= 2:
        return "我方强领先"
    if my_lead >= 20 and my_multiple < 2:
        return "我方弱领先"
    return ""


RELATIVE_SKU_COMPETITION_STATES = {
    "SKU竞对强领先",
    "SKU竞对弱领先",
    "SKU竞对焦灼",
    "SKU竞对焦灼强领先",
    "SKU竞对焦灼弱领先",
    "SKU我方强领先",
    "SKU我方弱领先",
}
RELATIVE_SKU_COMPETITION_STATE_ALIASES = {
    "SKU竞对焦灼强领先": "SKU竞对焦灼",
    "SKU竞对焦灼弱领先": "SKU竞对焦灼",
}


def normalize_relative_sku_competition_state(value):
    state = text(value)
    state = RELATIVE_SKU_COMPETITION_STATE_ALIASES.get(state, state)
    return state if state in RELATIVE_SKU_COMPETITION_STATES else ""


def relative_type4_sales_type(state, my_group_sales, competitor_sales):
    """Map relative product-group ranks directly onto type-4/5 branches."""
    state = normalize_relative_sku_competition_state(state)
    if not state:
        return ""
    if state == "SKU竞对强领先":
        return "竞对强领先-重度"
    if state == "SKU竞对弱领先":
        return "竞对弱领先-重度"
    if state == "SKU竞对焦灼":
        return "双方焦灼"
    if state == "SKU我方强领先":
        return "我方强领先"
    if state == "SKU我方弱领先":
        return "我方弱领先"
    return ""


def relative_sku_price_factor(state, price):
    """Return the fixed price-band factor selected by a relative SKU label."""
    state = normalize_relative_sku_competition_state(state)
    idx = type4_band_index(price)
    if not state or idx is None:
        return None
    factor_rows = {
        "SKU竞对强领先": TYPE4_FACTOR_TABLE["竞对强领先-重度"],
        "SKU竞对弱领先": TYPE4_FACTOR_TABLE["竞对弱领先-重度"],
        "SKU竞对焦灼": [0.97] * 7,
    }
    row = factor_rows.get(state)
    return row[idx] if row is not None else None


def relative_type3_sales_type(state):
    state = normalize_relative_sku_competition_state(state)
    if state in {"SKU竞对强领先", "SKU竞对弱领先"}:
        return "竞对明显领先"
    if state == "SKU竞对焦灼":
        return "双方接近"
    if state in {"SKU我方强领先", "SKU我方弱领先"}:
        return "我方明显领先"
    return ""


def relative_type1_secondary_label(state):
    state = normalize_relative_sku_competition_state(state)
    mapping = {
        "SKU竞对强领先": "竞对强领先",
        "SKU竞对弱领先": "竞对弱领先",
        "SKU竞对焦灼": "双方焦灼",
        "SKU我方强领先": "我方强领先",
        "SKU我方弱领先": "我方弱领先",
    }
    return mapping.get(state, "")


def relative_focus_sales_difference(state, actual_difference):
    """Force the two relative focal bands into their legacy factor branches."""
    state = normalize_relative_sku_competition_state(state)
    if state == "SKU竞对焦灼":
        return 0.0
    return actual_difference


def type4_price_factor(sales_type, anchor_sale_price):
    idx = type4_band_index(anchor_sale_price)
    if idx is None:
        return None
    row = TYPE4_FACTOR_TABLE.get(sales_type)
    if row is None:
        return None
    return row[idx]


def type4_margin_bump(sales_type):
    return TYPE4_MARGIN_BUMP.get(sales_type)


BOTTOM_RATE_TABLE = {
    "竞对低价领先": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "同价竞对领先": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "我方低价竞对领先": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "竞对低价均势": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "同价均势": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "我方低价均势": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "竞对低价我方领先": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "同价我方领先": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "我方低价领先": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "我方独有高价低销": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "我方独有低价低销": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "我方独有高价高销": [-0.30, -0.10, 0.00, 0.03, 0.05],
    "我方独有低价高销": [-0.30, -0.10, 0.00, 0.03, 0.05],
}


def bottom_rate(label, price):
    band = price_band(price)
    if label not in BOTTOM_RATE_TABLE or band is None:
        return None
    idx = ["0<我方售价<=3", "3<我方售价<=5", "5<我方售价<=10", "10<我方售价<=50", "我方售价>50"].index(band)
    return BOTTOM_RATE_TABLE[label][idx]


TRAFFIC_BOTTOM_RATE_TABLE = {
    "商圈机会品": [-0.50, -0.30, -0.10, -0.05, 0.00],
    "我方独有机会": [-0.50, -0.30, -0.10, -0.05, 0.00],
    "竞对强领先": [-0.80, -0.50, -0.20, -0.10, 0.00],
    "竞对弱领先": [-0.80, -0.50, -0.20, -0.10, 0.00],
    "双方焦灼": [-0.80, -0.50, -0.20, -0.10, 0.00],
    "我方弱领先": [-0.80, -0.50, -0.20, -0.10, 0.00],
    "我方强领先": [-0.80, -0.50, -0.20, -0.10, 0.00],
    "我方独有高销": [-0.80, -0.50, -0.20, -0.10, 0.00],
}


def traffic_bottom_rate(label, price):
    band = price_band(price)
    if label not in TRAFFIC_BOTTOM_RATE_TABLE or band is None:
        return None
    idx = ["0<我方售价<=3", "3<我方售价<=5", "5<我方售价<=10", "10<我方售价<=50", "我方售价>50"].index(band)
    return TRAFFIC_BOTTOM_RATE_TABLE[label][idx]


LONGTAIL_BOTTOM_RATE_TABLE = {
    "竞对低价长尾": [0.05, 0.05, 0.08, 0.08, 0.08],
    "同价长尾": [0.05, 0.05, 0.08, 0.08, 0.08],
    "我方低价长尾": [0.05, 0.05, 0.08, 0.08, 0.08],
    "我方独有长尾": [0.05, 0.05, 0.08, 0.08, 0.08],
}


def longtail_bottom_rate(label, price):
    band = price_band(price)
    if label not in LONGTAIL_BOTTOM_RATE_TABLE or band is None:
        return None
    idx = ["0<我方售价<=3", "3<我方售价<=5", "5<我方售价<=10", "10<我方售价<=50", "我方售价>50"].index(band)
    return LONGTAIL_BOTTOM_RATE_TABLE[label][idx]


def apply_primary_role_floor(
    primary_label,
    base_activity,
    traffic_bottom_price,
    regular_bottom_price,
    longtail_bottom_price,
    longtail_cap_price,
):
    candidates = [base_activity]
    if primary_label == "门店引流":
        candidates.append(traffic_bottom_price)
    elif primary_label == "门店常规":
        candidates.append(regular_bottom_price)
    elif primary_label == "门店长尾":
        candidates.extend([longtail_bottom_price, longtail_cap_price])
    valid_candidates = [value for value in candidates if value is not None]
    return max(valid_candidates) if valid_candidates else None


def traffic_price_factor(label, price, city_sales_multiple, competitor_sales_lead):
    price = num(price)
    city_sales_multiple = num(city_sales_multiple) or 0
    competitor_sales_lead = num(competitor_sales_lead) or 0
    if price is None or price <= 0:
        return None

    bands = [
        (0, 3),
        (3, 5),
        (5, 10),
        (10, 20),
        (20, 30),
        (30, 50),
        (50, float("inf")),
    ]
    idx = None
    for i, (lo, hi) in enumerate(bands):
        if price > lo and price <= hi:
            idx = i
            break
    if idx is None:
        return None

    if label in {"商圈机会品", "我方独有机会"}:
        table_hi = [0.60, 0.85, 0.90, 0.90, 0.92, 0.92, 0.92]
        table_lo = [0.70, 0.88, 0.92, 0.92, 0.95, 0.95, 0.95]
        return table_hi[idx] if city_sales_multiple >= 2 else table_lo[idx]
    if label == "竞对强领先":
        table_hi = [0.50, 0.50, 0.90, 0.90, 0.90, 0.92, 0.95]
        table_lo = [0.50, 0.70, 0.90, 0.90, 0.90, 0.92, 0.95]
        return table_hi[idx] if competitor_sales_lead >= 50 else table_lo[idx]
    if label == "竞对弱领先":
        table_hi = [0.60, 0.85, 0.90, 0.90, 0.90, 0.92, 0.95]
        table_lo = [0.70, 0.88, 0.90, 0.90, 0.90, 0.92, 0.95]
        return table_hi[idx] if competitor_sales_lead >= 50 else table_lo[idx]
    return None


def focus_price_factor(price, competitor_sales_lead):
    price = num(price)
    competitor_sales_lead = num(competitor_sales_lead)
    if price is None or price <= 0 or competitor_sales_lead is None:
        return None
    idx = type4_band_index(price)
    if idx is None:
        return None
    if competitor_sales_lead >= 10:
        factor_key = "竞对领先>=10"
    elif competitor_sales_lead >= 0:
        factor_key = "竞对领先0~9"
    elif competitor_sales_lead > -10:
        factor_key = "我方领先0~9"
    else:
        factor_key = "我方领先>=10"
    return FOCUS_FACTOR_TABLE[factor_key][idx]


def apply_type4_lead_rule(reference_activity, sales_type, anchor_sale_price):
    reference_activity = num(reference_activity)
    if reference_activity is not None and sales_type == "双方焦灼":
        return max(reference_activity - 0.01, 0.01), None
    factor = type4_price_factor(sales_type, anchor_sale_price)
    if reference_activity is not None and factor is not None:
        return reference_activity * factor, factor
    return reference_activity, factor


def unit_fee(city, my_sale_price):
    my_sale_price = num(my_sale_price)
    if my_sale_price is None:
        return None
    city = text(city)
    if city == "北京":
        cap = 12.6
    elif city == "天津":
        cap = 11.2
    else:
        cap = 11.2
    return min(my_sale_price * 0.30, cap)


def fmt_money(value):
    value = num(value)
    return "空" if value is None else f"{value:.2f}"


def fmt_rate(value):
    value = num(value)
    return "空" if value is None else f"{value:.2%}"


def is_competitor_leading_band(sales_type):
    return sales_type in {"竞对强领先-重度", "竞对强领先-中度", "竞对弱领先-重度", "竞对弱领先-中度"}


def best_competitor_row(rows):
    if rows is None:
        return None
    if isinstance(rows, pd.DataFrame):
        df = rows.copy()
    else:
        df = pd.DataFrame(list(rows))
    if df.empty:
        return None
    if "竞对活动价_NUM" not in df.columns:
        return None
    df = df[df["竞对活动价_NUM"].map(valid_positive)].copy()
    if df.empty:
        return None
    if "竞对售价_NUM" not in df.columns:
        df["竞对售价_NUM"] = None
    if "竞对销量_NUM" not in df.columns:
        df["竞对销量_NUM"] = None
    if "竞对skuid_KEY" not in df.columns:
        df["竞对skuid_KEY"] = ""
    df["_竞对销量排序"] = df["竞对销量_NUM"].map(lambda v: -(num(v) if num(v) is not None else -1))
    df = df.sort_values(
        by=["竞对活动价_NUM", "竞对售价_NUM", "_竞对销量排序", "竞对skuid_KEY"],
        ascending=[True, True, True, True],
    )
    return df.iloc[0]


def cheapest_competitor_row(rows):
    if rows is None:
        return None
    if isinstance(rows, pd.DataFrame):
        df = rows.copy()
    else:
        df = pd.DataFrame(list(rows))
    if df.empty:
        return None
    if "竞对售价_NUM" not in df.columns:
        return None
    df = df[df["竞对售价_NUM"].map(valid_positive) & df["竞对活动价_NUM"].map(valid_positive)].copy()
    if df.empty:
        return None
    if "竞对销量_NUM" not in df.columns:
        df["竞对销量_NUM"] = None
    if "竞对skuid_KEY" not in df.columns:
        df["竞对skuid_KEY"] = ""
    df["_竞对销量排序"] = df["竞对销量_NUM"].map(lambda v: -(num(v) if num(v) is not None else -1))
    df = df.sort_values(
        by=["竞对售价_NUM", "竞对活动价_NUM", "_竞对销量排序", "竞对skuid_KEY"],
        ascending=[True, True, True, True],
    )
    return df.iloc[0]


def prepare_type5_context(df, competitor_full):
    df = df.copy()
    defaults = {
        "_类型5主竞对商品id": "",
        "_类型5主竞对价格类型": "",
        "_类型5组销量": None,
        "_类型5组订单量": None,
        "_类型5竞对组销量": None,
        "_类型5销量类型": "",
        "_类型5锚定品售价": None,
        "_类型5锚定品进价": None,
        "_类型5锚定品当前活动价": None,
        "_类型5竞对锚定品skuid": "",
        "_类型5竞对锚定品售价": None,
        "_类型5竞对锚定品活动价": None,
        "_类型5竞对展示价": None,
        "_类型5锚定品命中竞对锚定品": "否",
        "_类型5扩展参考竞对skuid": "",
        "_类型5扩展参考竞对售价": None,
        "_类型5扩展参考竞对活动价": None,
        "_类型5回退参考竞对skuid": "",
        "_类型5回退参考竞对售价": None,
        "_类型5回退参考竞对活动价": None,
        "_类型5当前行竞对skuid": "",
        "_类型5当前行竞对售价": None,
        "_类型5当前行竞对活动价": None,
    }
    for key, value in defaults.items():
        df[key] = value

    if df.empty or competitor_full.empty:
        return df

    competitor_full = competitor_full.copy()
    competitor_full["竞对商品id_KEY"] = competitor_full.get("竞对商品id", pd.Series(dtype=object)).map(id_text)
    competitor_full["竞对skuid_KEY"] = competitor_full.get("竞对skuid", pd.Series(dtype=object)).map(id_text)
    competitor_full["竞对售价_NUM"] = competitor_full.get("原价", pd.Series(dtype=object)).map(num)
    competitor_full["竞对活动价_NUM"] = competitor_full.get("活动价", pd.Series(dtype=object)).map(num)
    competitor_full["竞对销量_NUM"] = competitor_full.get("商品月售", pd.Series(dtype=object)).map(num)
    competitor_full["是否多规格"] = competitor_full.get("是否多规格", pd.Series(dtype=object)).map(text)
    competitor_full["竞对多规格价格类型"] = competitor_full.get("竞对多规格价格类型", pd.Series(dtype=object)).map(text)
    competitor_full["竞对是否锚定品"] = competitor_full.get("竞对是否锚定品", pd.Series(dtype=object)).map(text)
    competitor_full["竞对展示价_NUM"] = competitor_full.get("竞对展示价", pd.Series(dtype=object)).map(num)
    competitor_full = competitor_full[competitor_full["竞对skuid_KEY"] != ""].drop_duplicates(subset=["竞对skuid_KEY"], keep="first")
    competitor_multi = competitor_full[competitor_full["是否多规格"] == "多规格商品"].copy()
    if competitor_multi.empty:
        return df

    competitor_group_map = {}
    for gid, group in competitor_multi.groupby("竞对商品id_KEY", dropna=False):
        gid = text(gid)
        if not gid:
            continue
        group = group.copy()
        anchor_rows = group[group["竞对是否锚定品"] == "是"].copy()
        if anchor_rows.empty:
            anchor_rows = group[group["竞对售价_NUM"].notna()].sort_values(["竞对售价_NUM", "竞对skuid_KEY"]).head(1).copy()
        anchor_row = anchor_rows.iloc[0] if not anchor_rows.empty else None
        sales_values = sorted({round(v + 1e-9, 4) for v in group["竞对销量_NUM"].tolist() if num(v) is not None})
        group_sales = sales_values[0] if len(sales_values) == 1 else None
        display_values = [num(v) for v in group["竞对展示价_NUM"].tolist() if num(v) is not None]
        display_price = display_values[0] if display_values else (num(anchor_row.get("竞对活动价_NUM")) if anchor_row is not None else None)
        competitor_group_map[gid] = {
            "group": group,
            "price_type": text(group["竞对多规格价格类型"].iloc[0]),
            "anchor_row": anchor_row,
            "group_sales": group_sales,
            "display_price": display_price,
            "sku_keys": set(group["竞对skuid_KEY"].tolist()),
        }

    by_spuid = {}
    for idx, row in df.iterrows():
        spuid = text(row.get("SPUID"))
        if spuid:
            by_spuid.setdefault(spuid, []).append((idx, row))

    for spuid, items in by_spuid.items():
        if not items:
            continue
        if text(items[0][1].get("多规格/单规格")) != "多规格商品":
            continue

        group_sales = sum(num(r.get("我方销量")) or 0 for _, r in items)
        group_orders = sum(num(r.get("我方订单量")) or 0 for _, r in items)
        anchor_code = ""
        anchor_row = None
        for _, row in items:
            if text(row.get("锚定品商品编码")):
                anchor_code = code_text(row.get("锚定品商品编码"))
                break
        if anchor_code:
            for _, row in items:
                if code_text(row.get("商品编码")) == anchor_code:
                    anchor_row = row
                    break
        if anchor_row is None:
            anchor_row = items[0][1]
            anchor_code = code_text(anchor_row.get("商品编码"))

        gid_scores = {}
        for _, row in items:
            row_gids = [gid for gid in split_pipe(row.get("匹配上的竞对多规格商品id")) if gid in competitor_group_map]
            matched_skus = split_pipe(row.get("匹配上的竞对商品编码"))
            for gid in row_gids:
                score = gid_scores.setdefault(gid, {"rows": 0, "sku_hits": 0, "anchor_hit": 0})
                score["rows"] += 1
                score["sku_hits"] += sum(1 for sku in matched_skus if sku in competitor_group_map[gid]["sku_keys"])
                if code_text(row.get("商品编码")) == anchor_code:
                    competitor_anchor_sku = id_text(competitor_group_map[gid]["anchor_row"].get("竞对skuid_KEY")) if competitor_group_map[gid]["anchor_row"] is not None else ""
                    if competitor_anchor_sku and competitor_anchor_sku in matched_skus:
                        score["anchor_hit"] = 1
        if not gid_scores:
            continue
        primary_gid = sorted(
            gid_scores.items(),
            key=lambda kv: (-kv[1]["anchor_hit"], -kv[1]["sku_hits"], -kv[1]["rows"], kv[0]),
        )[0][0]
        competitor_ctx = competitor_group_map.get(primary_gid)
        if competitor_ctx is None:
            continue

        anchor_sale = num(anchor_row.get("我方售价"))
        anchor_cost = num(anchor_row.get("我方进价"))
        anchor_activity = num(anchor_row.get("我方活动价"))
        competitor_anchor_row = competitor_ctx["anchor_row"]
        competitor_anchor_sku = id_text(competitor_anchor_row.get("竞对skuid_KEY")) if competitor_anchor_row is not None else ""
        competitor_anchor_sale = num(competitor_anchor_row.get("竞对售价_NUM")) if competitor_anchor_row is not None else None
        competitor_anchor_activity = num(competitor_anchor_row.get("竞对活动价_NUM")) if competitor_anchor_row is not None else None
        competitor_display_price = competitor_ctx["display_price"]
        competitor_group_sales = competitor_ctx["group_sales"]
        relative_state = next(
            (
                normalize_relative_sku_competition_state(
                    row.get("_相对SKU竞争类型覆盖")
                )
                for _, row in items
                if normalize_relative_sku_competition_state(
                    row.get("_相对SKU竞争类型覆盖")
                )
            ),
            "",
        )
        sales_type = (
            relative_type4_sales_type(
                relative_state,
                group_sales,
                competitor_group_sales,
            )
            if relative_state
            else type4_sales_type(group_sales, competitor_group_sales)
        )

        anchor_matched_skus = []
        for _, row in items:
            if code_text(row.get("商品编码")) == anchor_code:
                for sku in split_pipe(row.get("匹配上的竞对商品编码")):
                    if sku in competitor_ctx["sku_keys"] and sku not in anchor_matched_skus:
                        anchor_matched_skus.append(sku)

        same_price_rows = []
        if anchor_sale is not None:
            for _, row in items:
                if num(row.get("我方售价")) != anchor_sale:
                    continue
                row_skus = [sku for sku in split_pipe(row.get("匹配上的竞对商品编码")) if sku in competitor_ctx["sku_keys"]]
                if row_skus:
                    same_price_rows.append((row, row_skus))

        initial_candidate_skus = []
        for _, row_skus in same_price_rows:
            for sku in row_skus:
                if sku not in initial_candidate_skus:
                    initial_candidate_skus.append(sku)

        expanded_pool = []
        for sku in initial_candidate_skus:
            comp_row = competitor_ctx["group"][competitor_ctx["group"]["竞对skuid_KEY"] == sku]
            if comp_row.empty:
                continue
            comp_row = comp_row.iloc[0]
            comp_sale = num(comp_row.get("竞对售价_NUM"))
            if comp_sale is None:
                continue
            same_sale_rows = competitor_ctx["group"][competitor_ctx["group"]["竞对售价_NUM"] == comp_sale].copy()
            if not same_sale_rows.empty:
                expanded_pool.append(same_sale_rows)
        expanded_best = best_competitor_row(pd.concat(expanded_pool, ignore_index=True) if expanded_pool else None)

        matched_group_rows = []
        for _, row in items:
            row_skus = [sku for sku in split_pipe(row.get("匹配上的竞对商品编码")) if sku in competitor_ctx["sku_keys"]]
            if not row_skus:
                continue
            matched_rows = competitor_ctx["group"][competitor_ctx["group"]["竞对skuid_KEY"].isin(row_skus)].copy()
            if not matched_rows.empty:
                matched_group_rows.append(matched_rows)
        fallback_best = cheapest_competitor_row(pd.concat(matched_group_rows, ignore_index=True) if matched_group_rows else None)

        for idx, row in items:
            row_skus = [sku for sku in split_pipe(row.get("匹配上的竞对商品编码")) if sku in competitor_ctx["sku_keys"]]
            current_best = best_competitor_row(
                competitor_ctx["group"][competitor_ctx["group"]["竞对skuid_KEY"].isin(row_skus)].copy()
                if row_skus else None
            )

            df.at[idx, "_类型5主竞对商品id"] = primary_gid
            df.at[idx, "_类型5主竞对价格类型"] = competitor_ctx["price_type"]
            df.at[idx, "_类型5组销量"] = group_sales
            df.at[idx, "_类型5组订单量"] = group_orders
            df.at[idx, "_类型5竞对组销量"] = competitor_group_sales
            df.at[idx, "_类型5销量类型"] = sales_type
            df.at[idx, "_类型5锚定品售价"] = anchor_sale
            df.at[idx, "_类型5锚定品进价"] = anchor_cost
            df.at[idx, "_类型5锚定品当前活动价"] = anchor_activity
            df.at[idx, "_类型5竞对锚定品skuid"] = competitor_anchor_sku
            df.at[idx, "_类型5竞对锚定品售价"] = competitor_anchor_sale
            df.at[idx, "_类型5竞对锚定品活动价"] = competitor_anchor_activity
            df.at[idx, "_类型5竞对展示价"] = competitor_display_price
            df.at[idx, "_类型5锚定品命中竞对锚定品"] = "是" if competitor_anchor_sku and competitor_anchor_sku in anchor_matched_skus else "否"

            if expanded_best is not None:
                df.at[idx, "_类型5扩展参考竞对skuid"] = id_text(expanded_best.get("竞对skuid_KEY"))
                df.at[idx, "_类型5扩展参考竞对售价"] = num(expanded_best.get("竞对售价_NUM"))
                df.at[idx, "_类型5扩展参考竞对活动价"] = num(expanded_best.get("竞对活动价_NUM"))

            if fallback_best is not None:
                df.at[idx, "_类型5回退参考竞对skuid"] = id_text(fallback_best.get("竞对skuid_KEY"))
                df.at[idx, "_类型5回退参考竞对售价"] = num(fallback_best.get("竞对售价_NUM"))
                df.at[idx, "_类型5回退参考竞对活动价"] = num(fallback_best.get("竞对活动价_NUM"))

            if current_best is not None:
                df.at[idx, "_类型5当前行竞对skuid"] = id_text(current_best.get("竞对skuid_KEY"))
                df.at[idx, "_类型5当前行竞对售价"] = num(current_best.get("竞对售价_NUM"))
                df.at[idx, "_类型5当前行竞对活动价"] = num(current_best.get("竞对活动价_NUM"))

    return df


def prepare_type4_context(df):
    df = df.copy()
    df["_类型4组销量"] = None
    df["_类型4组订单量"] = None
    df["_类型4组有效单竞对数"] = 0
    df["_类型4参考商品编码"] = ""
    df["_类型4参考来源"] = ""
    df["_类型4参考竞对售价"] = None
    df["_类型4参考竞对活动价"] = None
    df["_类型4参考竞对销量"] = None
    df["_类型4锚定品售价"] = None
    df["_类型4锚定品进价"] = None
    df["_类型4锚定品当前活动价"] = None

    def valid_source_row(row):
        my_sale = num(row.get("我方售价"))
        comp_price = num(row.get("竞对售价"))
        comp_activity = num(row.get("竞对活动价"))
        matched_sku = text(row.get("匹配上的竞对商品编码"))
        group_type = text(row.get("匹配上的竞对多规格价格类型_组级"))
        suspected = is_suspected_non_same_product(my_sale, comp_price)
        return (
            text(row.get("多规格/单规格")) == "多规格商品"
            and group_type == ""
            and matched_sku != ""
            and valid_positive(comp_price)
            and valid_positive(comp_activity)
            and not suspected
        )

    by_spuid = {}
    for idx, row in df.iterrows():
        spuid = text(row.get("SPUID"))
        if spuid:
            by_spuid.setdefault(spuid, []).append((idx, row))

    for spuid, items in by_spuid.items():
        if not items:
            continue
        group_sales = sum(num(r.get("我方销量")) or 0 for _, r in items)
        group_orders = sum(num(r.get("我方订单量")) or 0 for _, r in items)
        anchor_code = ""
        anchor_row = None
        for _, row in items:
            if text(row.get("锚定品商品编码")):
                anchor_code = code_text(row.get("锚定品商品编码"))
                break
        if anchor_code:
            for _, row in items:
                if code_text(row.get("商品编码")) == anchor_code:
                    anchor_row = row
                    break

        valid_matches = []
        for idx, row in items:
            if valid_source_row(row):
                valid_matches.append((idx, row))

        anchor_match = None
        if anchor_code:
            for idx, row in valid_matches:
                if code_text(row.get("商品编码")) == anchor_code:
                    anchor_match = (idx, row)
                    break

        unique_match = valid_matches[0] if len(valid_matches) == 1 else None

        for idx, row in items:
            if text(row.get("多规格/单规格")) != "多规格商品":
                continue

            df.at[idx, "_类型4组销量"] = group_sales
            df.at[idx, "_类型4组订单量"] = group_orders
            df.at[idx, "_类型4组有效单竞对数"] = len(valid_matches)

            if anchor_row is not None:
                df.at[idx, "_类型4锚定品售价"] = num(anchor_row.get("我方售价"))
                df.at[idx, "_类型4锚定品进价"] = num(anchor_row.get("我方进价"))
                df.at[idx, "_类型4锚定品当前活动价"] = num(anchor_row.get("我方活动价"))

            ref = None
            ref_source = ""
            if valid_source_row(row):
                ref = row
                ref_source = "当前商品"
            elif anchor_match is not None:
                ref = anchor_match[1]
                ref_source = "锚定品"
            elif unique_match is not None:
                ref = unique_match[1]
                ref_source = "唯一对标品"

            if ref is not None and text(row.get("匹配上的竞对多规格价格类型_组级")) == "":
                df.at[idx, "_类型4参考商品编码"] = code_text(ref.get("商品编码"))
                df.at[idx, "_类型4参考来源"] = ref_source
                df.at[idx, "_类型4参考竞对售价"] = num(ref.get("竞对售价"))
                df.at[idx, "_类型4参考竞对活动价"] = num(ref.get("竞对活动价"))
                df.at[idx, "_类型4参考竞对销量"] = num(ref.get("竞对销量"))

    return df


def map_row(row):
    relative_sku_competition_state = normalize_relative_sku_competition_state(
        row.get("_相对SKU竞争类型覆盖")
    )
    my_sale_price = num(row.get("我方售价"))
    cost = num(row.get("我方进价"))
    my_trade = num(row.get("我方交易额"))
    my_sales = num(row.get("我方销量")) or 0
    my_activity = num(row.get("我方活动价"))
    my_orders = num(row.get("我方订单量")) or 0
    raw_competitor_price = num(row.get("竞对售价"))
    raw_competitor_activity = num(row.get("竞对活动价"))
    raw_competitor_sales = num(row.get("竞对销量"))
    city_sales = num(row.get("小仓城市店均销量"))
    city_orders = num(row.get("小仓城市店均月订单量"))
    city_activity = num(row.get("小仓城市活动价"))
    city_trade = num(row.get("小仓城市店均交易额"))
    city_label = text(row.get("城市一级标签"))
    my_spec_type = text(row.get("多规格/单规格"))
    my_group_price_type = text(row.get("多规格商品类型"))
    current_code = code_text(row.get("商品编码"))
    anchor_code = code_text(row.get("锚定品商品编码"))
    competitor_group_price_types = split_pipe(row.get("匹配上的竞对多规格价格类型_组级"))
    competitor_group_anchor_skus = split_pipe(row.get("匹配上的竞对锚定品skuid_组级"))
    matched_competitor_skus = split_pipe(row.get("匹配上的竞对商品编码"))
    competitor_group_display_prices = split_pipe_numeric(row.get("匹配上的竞对展示价_组级"))
    type4_group_sales = num(row.get("_类型4组销量")) or my_sales
    type4_group_orders = num(row.get("_类型4组订单量")) or my_orders
    type4_ref_count = int(num(row.get("_类型4组有效单竞对数")) or 0)
    type4_ref_code = code_text(row.get("_类型4参考商品编码"))
    type4_ref_source = text(row.get("_类型4参考来源"))
    type4_ref_price = num(row.get("_类型4参考竞对售价"))
    type4_ref_activity = num(row.get("_类型4参考竞对活动价"))
    type4_ref_sales = num(row.get("_类型4参考竞对销量"))
    type4_anchor_sale_price = num(row.get("_类型4锚定品售价")) or num(row.get("锚定品价格"))
    type4_anchor_cost = num(row.get("_类型4锚定品进价"))
    type4_anchor_current_activity = num(row.get("_类型4锚定品当前活动价"))
    type5_primary_gid = text(row.get("_类型5主竞对商品id"))
    type5_competitor_group_price_type = text(row.get("_类型5主竞对价格类型"))
    type5_group_sales = num(row.get("_类型5组销量")) or my_sales
    type5_group_orders = num(row.get("_类型5组订单量")) or my_orders
    type5_competitor_group_sales = num(row.get("_类型5竞对组销量"))
    type5_sales_band = text(row.get("_类型5销量类型"))
    type5_anchor_sale_price = num(row.get("_类型5锚定品售价")) or num(row.get("锚定品价格"))
    type5_anchor_cost = num(row.get("_类型5锚定品进价"))
    type5_anchor_current_activity = num(row.get("_类型5锚定品当前活动价"))
    type5_comp_anchor_sku = id_text(row.get("_类型5竞对锚定品skuid"))
    type5_comp_anchor_price = num(row.get("_类型5竞对锚定品售价"))
    type5_comp_anchor_activity = num(row.get("_类型5竞对锚定品活动价"))
    type5_comp_display_price = num(row.get("_类型5竞对展示价"))
    type5_anchor_hit_comp_anchor = text(row.get("_类型5锚定品命中竞对锚定品")) == "是"
    type5_expanded_ref_sku = id_text(row.get("_类型5扩展参考竞对skuid"))
    type5_expanded_ref_price = num(row.get("_类型5扩展参考竞对售价"))
    type5_expanded_ref_activity = num(row.get("_类型5扩展参考竞对活动价"))
    type5_fallback_ref_sku = id_text(row.get("_类型5回退参考竞对skuid"))
    type5_fallback_ref_price = num(row.get("_类型5回退参考竞对售价"))
    type5_fallback_ref_activity = num(row.get("_类型5回退参考竞对活动价"))
    type5_row_ref_sku = id_text(row.get("_类型5当前行竞对skuid"))
    type5_row_ref_price = num(row.get("_类型5当前行竞对售价"))
    type5_row_ref_activity = num(row.get("_类型5当前行竞对活动价"))
    matched_competitor_group_ids = split_pipe(row.get("匹配上的竞对多规格商品id"))

    raw_ratio = safe_div(raw_competitor_price, my_sale_price)
    force_valid_competitor = text(row.get("_强制竞对有效同品")) == "是"
    raw_price_gap_warning = is_suspected_non_same_product(my_sale_price, raw_competitor_price)
    raw_suspected = (
        "否"
        if force_valid_competitor
        else "是"
        if raw_price_gap_warning
        else "否"
    )
    raw_competitor_status = "竞对有有效同品" if valid_positive(raw_competitor_price) and valid_positive(raw_competitor_activity) and raw_suspected == "否" else "竞对无有效同品"

    type4_ref_available = my_spec_type == "多规格商品" and not competitor_group_price_types and valid_positive(type4_ref_activity)
    competitor_price = type4_ref_price if type4_ref_available else raw_competitor_price
    competitor_activity = type4_ref_activity if type4_ref_available else raw_competitor_activity
    competitor_sales = type4_ref_sales if type4_ref_available else raw_competitor_sales
    competitor_source = type4_ref_source if type4_ref_available else ("当前商品" if raw_competitor_status == "竞对有有效同品" else "")
    ratio = safe_div(competitor_price, my_sale_price)
    suspected = "否" if type4_ref_available and current_code != type4_ref_code else raw_suspected
    competitor_status = "竞对有有效同品" if (type4_ref_available or raw_competitor_status == "竞对有有效同品") else "竞对无有效同品"

    strategy_class = ""
    type3_category = ""
    type3_competitor_activity = None
    type3_sales_gap = None
    type3_sales_band = ""
    type3_price_factor_value = None
    type3_hit_anchor = ""
    suspicious_better_anchor = "否"
    enter_expand_list = "否"
    type4_category = ""
    type4_sales_band = ""
    type4_anchor_relation = ""
    type4_role = ""
    type4_price_factor_value = None
    type4_anchor_base_activity = None
    type4_direct_base_activity = None
    type4_margin_bump_value = None
    type4_anchor_margin = None
    type4_target_margin = None
    type4_competitor_rate = None
    type4_target_rate = None
    type5_category = ""
    type5_anchor_relation = ""
    type5_role = ""
    type5_price_factor_value = None
    type5_anchor_base_activity = None
    type5_direct_base_activity = None
    type5_margin_bump_value = None
    type5_anchor_margin = None
    type5_target_margin = None
    type5_reference_sku = ""
    type5_reference_source = ""
    type5_reference_price = None
    type5_reference_activity = None
    type5_reference_rate = None
    type5_target_rate = None
    # 旧的“我方强领先直接采用竞对活动价”字段保留用于兼容历史输出，
    # 新规则由统一的我方领先减一分覆盖字段审计。
    own_strong_market_activity_override = False
    own_strong_market_activity = None
    own_lead_minus_cent_override = False
    own_lead_competition_state = ""
    own_lead_market_activity = None
    own_lead_minus_cent_price = None
    focus_minus_cent_override = False
    focus_minus_cent_source = ""
    focus_minus_cent_reference = None
    focus_factor_override = False
    focus_sales_difference = None
    focus_factor_key = ""
    focus_factor_value = None
    focus_reference_activity = None
    if my_spec_type == "多规格商品":
        if competitor_group_price_types:
            strategy_class = "我方多规格，竞对多规格"
        elif type4_ref_available or competitor_status == "竞对有有效同品":
            strategy_class = "我方多规格，竞对单规格"
        else:
            strategy_class = "我方多规格，未匹配/无法进入竞对测算"
    else:
        if competitor_group_price_types:
            strategy_class = "我方单规格，竞对多规格"
        elif competitor_status == "竞对有有效同品":
            strategy_class = "我方单规格，竞对单规格"
        else:
            strategy_class = "我方单规格，未匹配/无法进入竞对测算"

    if len(competitor_group_price_types) > 1:
        strategy_class = "异常数据"

    if strategy_class == "我方单规格，竞对多规格":
        if len(competitor_group_price_types) != 1:
            strategy_class = "异常数据"
        else:
            group_type = competitor_group_price_types[0]
            display_price = competitor_group_display_prices[0] if len(competitor_group_display_prices) == 1 else None
            hit_anchor = any(sku in competitor_group_anchor_skus for sku in matched_competitor_skus if sku)
            type3_hit_anchor = "是" if hit_anchor else "否"
            if group_type == "同售价多规格":
                type3_category = "可直接对标-同售价多规格"
                type3_competitor_activity = display_price
            elif group_type == "异售价多规格" and hit_anchor:
                type3_category = "可直接对标-异售价已命中锚定品"
                type3_competitor_activity = display_price
            elif group_type == "异售价多规格":
                type3_category = "不可直接对标-异售价未命中竞对锚定品"
                type3_competitor_activity = competitor_activity
                suspicious_better_anchor = "是"
                enter_expand_list = "是"
            else:
                strategy_class = "异常数据"

            if strategy_class != "异常数据" and competitor_sales is not None:
                type3_sales_gap = competitor_sales - my_sales
                if type3_sales_gap > 20:
                    type3_sales_band = "竞对明显领先"
                elif abs(type3_sales_gap) < 20:
                    type3_sales_band = "双方接近"
                elif my_sales - competitor_sales >= 20:
                    type3_sales_band = "我方明显领先"
            relative_type3_band = relative_type3_sales_type(
                relative_sku_competition_state
            )
            if relative_type3_band:
                type3_sales_band = relative_type3_band
            type3_price_factor_value = (
                relative_sku_price_factor(
                    relative_sku_competition_state,
                    my_sale_price,
                )
                or type3_price_factor(my_sale_price)
            )

    if strategy_class == "我方多规格，竞对单规格":
        calc_my_sales = type4_group_sales
        calc_my_orders = type4_group_orders
    elif strategy_class == "我方多规格，竞对多规格":
        calc_my_sales = type5_group_sales
        calc_my_orders = type5_group_orders
        if type5_competitor_group_sales is not None:
            competitor_sales = type5_competitor_group_sales
            competitor_status = "竞对有有效同品" if type5_primary_gid else competitor_status
    else:
        calc_my_sales = my_sales
        calc_my_orders = my_orders

    relative_group_sales_band = relative_type4_sales_type(
        relative_sku_competition_state,
        calc_my_sales,
        competitor_sales,
    )

    forced_primary_label = text(row.get("_强制门店一级标签"))
    ignore_order_labels = text(row.get("_忽略订单量标签")).lower() in {
        "是",
        "1",
        "true",
    }
    order_reaches_inflow = (
        not ignore_order_labels and ge(calc_my_orders, 8)
    )
    order_reaches_regular = (
        not ignore_order_labels and between(calc_my_orders, 3, 8)
    )
    if forced_primary_label in {"门店引流", "门店常规", "门店长尾"}:
        primary_label = forced_primary_label
        primary_rule = "由上游明确指定门店一级标签"
    elif "引流" in city_label:
        primary_label = "门店引流"
        primary_rule = "城市一级标签包含引流"
    elif city_label == "城市常规":
        if ge(competitor_sales, 20) or ge(calc_my_sales, 20) or order_reaches_inflow:
            primary_label = "门店引流"
            primary_rule = (
                "城市常规且满足商圈竞对销量>=20或我方销量>=20；多竞对模式不使用订单量"
                if ignore_order_labels
                else "城市常规且满足商圈竞对销量>=20或我方销量>=20或我方订单量>=8"
            )
        elif (
            between(competitor_sales, 5, 20)
            or between(calc_my_sales, 5, 20)
            or order_reaches_regular
        ):
            primary_label = "门店常规"
            primary_rule = (
                "城市常规且不满足门店引流，但满足5<=商圈竞对销量<20或5<=我方销量<20；多竞对模式不使用订单量"
                if ignore_order_labels
                else "城市常规且不满足门店引流，但满足5<=商圈竞对销量<20或5<=我方销量<20或3<=我方订单量<8"
            )
        else:
            primary_label = "门店长尾"
            primary_rule = (
                "城市常规但竞我销量均未达到5；多竞对模式不使用订单量"
                if ignore_order_labels
                else "城市常规但不满足门店引流或门店常规"
            )
    else:
        primary_label = "门店长尾"
        primary_rule = "既非城市引流，也非城市常规"

    competitor_sales_lead = (competitor_sales or 0) - calc_my_sales if competitor_sales is not None else None
    my_sales_lead = calc_my_sales - (competitor_sales or 0) if competitor_sales is not None else None
    competitor_sales_multiple = safe_div(competitor_sales, max(calc_my_sales, 1)) if competitor_sales is not None else None
    my_sales_multiple = safe_div(calc_my_sales, max(competitor_sales or 0, 1)) if competitor_sales is not None else None
    city_sales_multiple = safe_div(city_sales, max(calc_my_sales, 1)) if city_sales is not None else None

    secondary_label = ""
    business_meaning = ""
    regular_price_adv = ""
    regular_sales_adv = ""
    longtail_price_pos = ""
    price_factor = None
    base_activity = None
    final_activity = None
    traffic_bottom_rate_value = None
    traffic_bottom_price = None
    regular_bottom_rate = None
    regular_bottom_price = None
    longtail_bottom_rate_value = None
    longtail_bottom_price = None
    longtail_cap_price = None
    logic = []

    fee = unit_fee(row.get("城市"), my_sale_price)

    legacy_secondary_label = ""
    legacy_business_meaning = ""
    legacy_price_factor = None
    legacy_base_activity = None
    legacy_final_activity = None

    if primary_label == "门店引流":
        orders_below_inflow = (
            True if ignore_order_labels else calc_my_orders < 8
        )
        if competitor_status == "竞对有有效同品":
            if (
                (competitor_sales or 0) < 20
                and calc_my_sales < 20
                and orders_below_inflow
            ):
                secondary_label = "商圈机会品"
            elif (competitor_sales_lead or 0) >= 20 and (competitor_sales_multiple or 0) >= 2:
                secondary_label = "竞对强领先"
            elif (competitor_sales_lead or 0) >= 20 and (competitor_sales_multiple or 0) < 2:
                secondary_label = "竞对弱领先"
            elif competitor_sales is not None and abs(calc_my_sales - competitor_sales) < 20:
                secondary_label = "双方焦灼"
            elif (my_sales_lead or 0) >= 20 and (my_sales_multiple or 0) < 2:
                secondary_label = "我方弱领先"
            elif (my_sales_lead or 0) >= 20 and (my_sales_multiple or 0) >= 2:
                secondary_label = "我方强领先"
            business_meaning = "门店引流商品，按竞对销量领先关系进行活动价测算"
        else:
            secondary_label = (
                "我方独有高销"
                if calc_my_sales >= 20
                or (not ignore_order_labels and calc_my_orders >= 8)
                else "我方独有机会"
            )
            business_meaning = "门店引流商品，无有效同品竞对，按我方独有规则测算"

        relative_secondary_label = relative_type1_secondary_label(
            relative_sku_competition_state
        )
        if competitor_status == "竞对有有效同品" and relative_secondary_label:
            secondary_label = relative_secondary_label
            business_meaning = (
                "门店引流商品，按多竞对商品组相对竞争类型复用单竞对活动价分支"
            )

        price_factor = traffic_price_factor(
            secondary_label,
            my_sale_price,
            city_sales_multiple,
            competitor_sales_lead,
        )
        relative_direct_factor = relative_sku_price_factor(
            relative_sku_competition_state,
            my_sale_price,
        )
        if relative_direct_factor is not None:
            price_factor = relative_direct_factor
        if secondary_label == "商圈机会品":
            if city_activity is not None and price_factor is not None:
                base_activity = city_activity * price_factor
                candidates = [v for v in [base_activity, my_activity, competitor_activity] if v is not None]
                final_activity = min(candidates) if candidates else None
        elif secondary_label == "竞对强领先":
            if competitor_activity is not None and price_factor is not None:
                base_activity = competitor_activity * price_factor
                final_activity = base_activity
        elif secondary_label == "竞对弱领先":
            if competitor_activity is not None and price_factor is not None:
                base_activity = competitor_activity * price_factor
                final_activity = base_activity
        elif secondary_label == "双方焦灼":
            type1_focus_sales_difference = relative_focus_sales_difference(
                relative_sku_competition_state,
                competitor_sales_lead,
            )
            focus_factor_value = focus_price_factor(
                my_sale_price,
                type1_focus_sales_difference,
            )
            if competitor_activity is not None and focus_factor_value is not None:
                base_activity = competitor_activity * focus_factor_value
                price_factor = focus_factor_value
            else:
                base_activity = competitor_activity
                price_factor = focus_factor_value
            final_activity = base_activity
        elif secondary_label == "我方弱领先":
            competitor_activity_minus = (competitor_activity - 0.01) if competitor_activity is not None else None
            base_candidates = [v for v in [my_activity, competitor_activity_minus] if v is not None]
            base_activity = max(base_candidates) if base_candidates else None
            final_activity = base_activity
        elif secondary_label == "我方强领先":
            competitor_activity_minus = (competitor_activity - 0.01) if competitor_activity is not None else None
            base_candidates = [v for v in [my_activity, competitor_activity_minus] if v is not None]
            base_activity = max(base_candidates) if base_candidates else None
            final_activity = base_activity
        elif secondary_label == "我方独有高销":
            base_activity = my_activity
            final_activity = my_activity
        elif secondary_label == "我方独有机会":
            if city_activity is not None and price_factor is not None:
                base_activity = city_activity * price_factor
                final_activity = base_activity
        traffic_bottom_rate_value = traffic_bottom_rate(secondary_label, my_sale_price)
        if (
            traffic_bottom_rate_value is not None
            and my_sale_price is not None
            and cost is not None
            and fee is not None
        ):
            traffic_bottom_price = ceil_price(
                my_sale_price * traffic_bottom_rate_value + cost + fee
            )
        if base_activity is not None and traffic_bottom_price is not None:
            final_activity = max(base_activity, traffic_bottom_price)
        elif final_activity is None:
            final_activity = base_activity
        logic.append(f"门店一级标签={primary_label}，门店二级标签={secondary_label}，按门店引流规则计算。")

    elif primary_label == "门店常规":
        if competitor_status == "竞对有有效同品" and valid_positive(my_activity):
            activity_ratio = safe_div(competitor_activity, my_activity)
            if activity_ratio is not None and activity_ratio <= 0.97:
                regular_price_adv = "竞对低价"
            elif activity_ratio is not None and activity_ratio < 1.03:
                regular_price_adv = "价格持平"
            elif activity_ratio is not None:
                regular_price_adv = "我方低价"
            if competitor_sales is not None and competitor_sales - calc_my_sales >= 5:
                regular_sales_adv = "竞对销量领先"
            elif competitor_sales is not None and abs(competitor_sales - calc_my_sales) < 5:
                regular_sales_adv = "势均力敌"
            elif competitor_sales is not None:
                regular_sales_adv = "我方销量领先"

            grid = {
                ("竞对低价", "竞对销量领先"): ("竞对低价领先", competitor_activity * 0.97 if competitor_activity is not None else None),
                ("竞对低价", "势均力敌"): ("竞对低价均势", (competitor_activity - 0.01) if competitor_activity is not None else None),
                ("竞对低价", "我方销量领先"): ("竞对低价我方领先", (competitor_activity - 0.01) if competitor_activity is not None else None),
                ("价格持平", "竞对销量领先"): ("同价竞对领先", (competitor_activity - 0.01) if competitor_activity is not None else None),
                ("价格持平", "势均力敌"): ("同价均势", (competitor_activity - 0.01) if competitor_activity is not None else None),
                ("价格持平", "我方销量领先"): ("同价我方领先", (competitor_activity - 0.01) if competitor_activity is not None else None),
                ("我方低价", "竞对销量领先"): ("我方低价竞对领先", max(my_activity or 0, (competitor_activity or 0) * 0.97)),
                ("我方低价", "势均力敌"): ("我方低价均势", (competitor_activity - 0.01) if competitor_activity is not None else None),
                ("我方低价", "我方销量领先"): ("我方低价领先", (competitor_activity - 0.01) if competitor_activity is not None else None),
            }
            secondary_label, base_activity = grid.get((regular_price_adv, regular_sales_adv), ("", None))
        else:
            regular_price_adv = "我方高价" if my_activity is not None and city_activity is not None and my_activity >= city_activity else "我方低价"
            regular_sales_adv = "城市店均销量领先" if city_sales is not None and calc_my_sales < city_sales else "我方销量领先"
            grid = {
                ("我方高价", "城市店均销量领先"): ("我方独有高价低销", city_activity),
                ("我方高价", "我方销量领先"): ("我方独有高价高销", (competitor_activity - 0.01) if competitor_activity is not None else my_activity),
                ("我方低价", "城市店均销量领先"): ("我方独有低价低销", my_activity),
                ("我方低价", "我方销量领先"): ("我方独有低价高销", city_activity),
            }
            secondary_label, base_activity = grid.get((regular_price_adv, regular_sales_adv), ("", None))

        regular_bottom_rate = bottom_rate(secondary_label, my_sale_price)
        if regular_bottom_rate is not None and my_sale_price is not None and cost is not None and fee is not None:
            regular_bottom_price = ceil_price(
                my_sale_price * regular_bottom_rate + cost + fee
            )
        if base_activity is not None and regular_bottom_price is not None:
            final_activity = max(base_activity, regular_bottom_price)
        elif base_activity is not None:
            final_activity = base_activity
        business_meaning = "门店常规商品，使用门店常规净利率底线价保护"
        logic.append(f"门店一级标签={primary_label}，门店二级标签={secondary_label}，基础活动价={round_money(base_activity)}，底线价={round_money(regular_bottom_price)}，最终活动价取二者较高值。")

    else:
        if competitor_status == "竞对有有效同品" and valid_positive(my_activity):
            activity_ratio = safe_div(competitor_activity, my_activity)
            if activity_ratio is not None and activity_ratio <= 0.97:
                longtail_price_pos = "竞对低价"
                secondary_label = "竞对低价长尾"
                base_activity = my_activity
            elif activity_ratio is not None and activity_ratio < 1.03:
                longtail_price_pos = "价格持平"
                secondary_label = "同价长尾"
                base_activity = my_activity
            elif activity_ratio is not None:
                longtail_price_pos = "我方低价"
                secondary_label = "我方低价长尾"
                base_activity = max(my_activity or 0, (competitor_activity or 0) * 0.99)
        else:
            longtail_price_pos = "我方独有"
            secondary_label = "我方独有长尾"
            base_activity = my_activity
        if my_sale_price is not None:
            longtail_cap_price = ceil_price(my_sale_price * 0.85)
        if secondary_label == "我方独有长尾":
            candidates = [v for v in [my_activity, longtail_cap_price] if v is not None]
            base_activity = max(candidates) if candidates else None
        longtail_bottom_rate_value = longtail_bottom_rate(secondary_label, my_sale_price)
        if longtail_bottom_rate_value is not None and my_sale_price is not None and cost is not None and fee is not None:
            longtail_bottom_price = ceil_price(
                my_sale_price * longtail_bottom_rate_value + cost + fee
            )
        final_candidates = [v for v in [base_activity, longtail_bottom_price, longtail_cap_price] if v is not None]
        final_activity = max(final_candidates) if final_candidates else None
        business_meaning = "门店长尾商品，使用净利率底线价与补贴率15%上限价双重保护"
        logic.append(f"门店一级标签={primary_label}，门店二级标签={secondary_label}，基础活动价={round_money(base_activity)}，净利率底线价={round_money(longtail_bottom_price)}，补贴率15%上限价={round_money(longtail_cap_price)}，最终活动价取三者较高值。")

    legacy_secondary_label = secondary_label
    legacy_business_meaning = business_meaning
    legacy_price_factor = price_factor
    legacy_base_activity = base_activity
    legacy_final_activity = final_activity

    # 多规格结构规则会覆盖前置门店角色基础价，审计标记也必须按最终生效分支重算。
    if strategy_class in {
        "我方单规格，竞对多规格",
        "我方多规格，竞对单规格",
        "我方多规格，竞对多规格",
    }:
        focus_minus_cent_override = False
        focus_minus_cent_source = ""
        focus_minus_cent_reference = None

    if strategy_class == "我方单规格，竞对多规格" and type3_category and type3_competitor_activity is not None:
        secondary_label = type3_category
        business_meaning = "第3类商品：我方单规格、竞对多规格，按类型2三分类与价格系数规则测算"
        price_factor = type3_price_factor_value

        if type3_sales_band == "竞对明显领先" and type3_competitor_activity is not None and type3_price_factor_value is not None:
            base_activity = type3_competitor_activity * type3_price_factor_value
        elif type3_sales_band == "双方接近" and my_activity is not None and type3_competitor_activity is not None:
            base_activity = max(type3_competitor_activity - 0.01, 0.01)
            focus_minus_cent_override = True
            focus_minus_cent_source = "类型3焦灼原max/min直接价分支"
            focus_minus_cent_reference = type3_competitor_activity
        elif type3_sales_band == "我方明显领先" and my_activity is not None and type3_competitor_activity is not None:
            base_activity = max(my_activity, type3_competitor_activity)
        else:
            base_activity = legacy_base_activity

        final_activity = apply_primary_role_floor(
            primary_label,
            base_activity,
            traffic_bottom_price,
            regular_bottom_price,
            longtail_bottom_price,
            longtail_cap_price,
        )

        logic = [
            f"门店一级标签={primary_label}，七种类型={strategy_class}，第3类细分={type3_category}。",
            f"类型2竞对活动价取值={fmt_money(type3_competitor_activity)}，销量差值={fmt_money(type3_sales_gap)}，销量差值档位={type3_sales_band or '未识别'}。",
            f"基础活动价按第3类规则计算为{fmt_money(base_activity)}；最终活动价在现有托底逻辑下取{fmt_money(final_activity)}。"
        ]

    if strategy_class == "我方多规格，竞对单规格" and valid_positive(competitor_activity):
        type4_sales_band = (
            relative_group_sales_band
            or type4_sales_type(calc_my_sales, competitor_sales)
        )
        anchor_hits_direct = bool(anchor_code) and anchor_code == type4_ref_code
        is_anchor_row = bool(anchor_code) and current_code == anchor_code
        is_direct_row = bool(type4_ref_code) and current_code == type4_ref_code

        if my_group_price_type == "同售价多规格":
            type4_category = "第4类-A"
        elif anchor_hits_direct:
            type4_category = "第4类-B1"
        elif type4_anchor_sale_price is not None and type4_anchor_sale_price < competitor_activity and valid_positive(competitor_price):
            type4_category = "第4类-B2"
        else:
            type4_category = "第4类-B3"

        type4_anchor_relation = "锚定品命中直接对标品" if anchor_hits_direct else "锚定品未命中直接对标品"
        if is_anchor_row and is_direct_row:
            type4_role = "锚定品兼直接对标品"
        elif is_anchor_row:
            type4_role = "锚定品"
        elif is_direct_row:
            type4_role = "直接对标品"
        else:
            type4_role = "其他非对标品"

        anchor_fee = unit_fee(row.get("城市"), type4_anchor_sale_price)
        type4_competitor_rate = safe_div((competitor_price or 0) - competitor_activity, competitor_price)
        if type4_category == "第4类-B2":
            if type4_anchor_sale_price is not None and type4_competitor_rate is not None:
                type4_anchor_base_activity = type4_anchor_sale_price * (1 - type4_competitor_rate)
                type4_price_factor_value = None
            else:
                type4_anchor_base_activity, type4_price_factor_value = apply_type4_lead_rule(
                    competitor_activity,
                    type4_sales_band,
                    type4_anchor_sale_price or my_sale_price,
                )
        else:
            type4_anchor_base_activity, type4_price_factor_value = apply_type4_lead_rule(
                competitor_activity,
                type4_sales_band,
                type4_anchor_sale_price or my_sale_price,
            )

        type4_direct_base_activity = (
            max(competitor_activity - 0.01, 0.01)
            if type4_sales_band == "双方焦灼"
            else competitor_activity
        )
        type4_margin_bump_value = type4_margin_bump(type4_sales_band)

        if (
            type4_anchor_base_activity is not None
            and type4_anchor_sale_price is not None
            and type4_anchor_cost is not None
            and anchor_fee is not None
        ):
            type4_anchor_margin = safe_div(
                type4_anchor_base_activity - type4_anchor_cost - anchor_fee,
                type4_anchor_sale_price,
            )

        secondary_label = type4_category
        business_meaning = "第4类商品：我方多规格、竞对单规格，按组销量、锚定品关系与价格系数矩阵测算"
        price_factor = type4_price_factor_value

        if type4_role in {"锚定品", "锚定品兼直接对标品"}:
            base_activity = type4_anchor_base_activity
        elif type4_role == "直接对标品":
            base_activity = type4_direct_base_activity
        else:
            if (
                my_sale_price is not None
                and type4_margin_bump_value is not None
                and type4_anchor_base_activity is not None
            ):
                reference_rate = type4_competitor_rate if type4_competitor_rate is not None else 0.10
                type4_target_rate = max(reference_rate - type4_margin_bump_value, 0)
                target_activity = my_sale_price * (1 - type4_target_rate)
                base_activity = max(type4_anchor_base_activity, target_activity)
            else:
                base_activity = type4_anchor_base_activity

        if type4_sales_band == "双方焦灼" and (
            type4_role == "直接对标品"
            or (
                type4_role in {"锚定品", "锚定品兼直接对标品"}
                and type4_category != "第4类-B2"
            )
        ):
            focus_minus_cent_override = True
            focus_minus_cent_source = f"类型4焦灼{type4_role}原直接竞对活动价分支"
            focus_minus_cent_reference = competitor_activity

        final_activity = apply_primary_role_floor(
            primary_label,
            base_activity,
            traffic_bottom_price,
            regular_bottom_price,
            longtail_bottom_price,
            longtail_cap_price,
        )

        logic = [
            f"门店一级标签={primary_label}，七种类型={strategy_class}，第4类分类={type4_category}，当前商品角色={type4_role or '未识别'}。",
            f"类型4参考竞对商品编码={type4_ref_code or '空'}，参考来源={competitor_source or '空'}，我方组销量={fmt_money(calc_my_sales)}，竞对销量={fmt_money(competitor_sales)}，销量类型={type4_sales_band or '未识别'}。",
            f"锚定品基础活动价={fmt_money(type4_anchor_base_activity)}，直接对标品基础活动价={fmt_money(type4_direct_base_activity)}，当前商品基础活动价={fmt_money(base_activity)}，最终活动价在现有托底逻辑下取{fmt_money(final_activity)}。"
        ]

    if (
        strategy_class == "我方多规格，竞对多规格"
        and type5_primary_gid
        and valid_positive(type5_comp_display_price)
    ):
        is_anchor_row = bool(anchor_code) and current_code == anchor_code
        is_direct_row = bool(type5_row_ref_sku)
        type5_expanded_available = valid_positive(type5_expanded_ref_activity)
        type5_display_sale_price = type5_comp_anchor_price
        type5_display_activity = type5_comp_display_price
        type5_anchor_defended = (
            type5_anchor_current_activity is not None
            and type5_display_activity is not None
            and type5_anchor_current_activity <= type5_display_activity
        )
        if is_anchor_row and is_direct_row:
            type5_role = "锚定品兼直接对标品"
        elif is_anchor_row:
            type5_role = "锚定品"
        elif is_direct_row:
            type5_role = "直接对标品"
        else:
            type5_role = "其他非对标品"

        type5_anchor_basis_raw = None
        type5_apply_factor = False

        if my_group_price_type == "同售价多规格" and type5_competitor_group_price_type == "同售价多规格":
            if type5_anchor_hit_comp_anchor:
                type5_category = "第5类-A1"
                type5_anchor_relation = "我方锚定品=竞对锚定品"
            else:
                type5_category = "第5类-A2"
                type5_anchor_relation = "我方锚定品!=竞对锚定品"
            if type5_expanded_available:
                type5_reference_sku = type5_expanded_ref_sku
                type5_reference_source = "竞对二级锚定品"
                type5_reference_price = type5_expanded_ref_price
                type5_reference_activity = type5_expanded_ref_activity
                type5_anchor_basis_raw = type5_expanded_ref_activity
            else:
                type5_reference_sku = type5_comp_anchor_sku
                type5_reference_source = "竞对展示价"
                type5_reference_price = type5_display_sale_price
                type5_reference_activity = type5_display_activity
                type5_anchor_basis_raw = type5_display_activity
            type5_apply_factor = is_competitor_leading_band(type5_sales_band)
        elif my_group_price_type == "同售价多规格" and type5_competitor_group_price_type == "异售价多规格":
            if type5_anchor_hit_comp_anchor:
                type5_category = "第5类-B1"
                type5_anchor_relation = "我方锚定品=竞对锚定品"
                if type5_expanded_available:
                    type5_reference_sku = type5_expanded_ref_sku
                    type5_reference_source = "竞对二级锚定品"
                    type5_reference_price = type5_expanded_ref_price
                    type5_reference_activity = type5_expanded_ref_activity
                    type5_anchor_basis_raw = type5_expanded_ref_activity
                else:
                    type5_reference_sku = type5_comp_anchor_sku
                    type5_reference_source = "竞对展示价"
                    type5_reference_price = type5_display_sale_price
                    type5_reference_activity = type5_display_activity
                    type5_anchor_basis_raw = type5_display_activity
                type5_apply_factor = is_competitor_leading_band(type5_sales_band)
            elif type5_anchor_sale_price is not None and type5_display_sale_price is not None and type5_anchor_sale_price <= type5_display_sale_price:
                type5_category = "第5类-B2"
                type5_anchor_relation = "我方锚定品!=竞对锚定品，且我方锚定品售价<=竞对展示位对应商品售价"
                if type5_anchor_defended and type5_anchor_current_activity is not None:
                    type5_reference_sku = ""
                    type5_reference_source = "我方锚定品当前活动价-已守住展示位"
                    type5_anchor_basis_raw = type5_anchor_current_activity
                else:
                    if type5_expanded_available:
                        type5_reference_sku = type5_expanded_ref_sku
                        type5_reference_source = "竞对二级锚定品"
                        type5_reference_price = type5_expanded_ref_price
                        type5_reference_activity = type5_expanded_ref_activity
                        type5_anchor_basis_raw = type5_expanded_ref_activity
                    else:
                        type5_reference_sku = type5_comp_anchor_sku
                        type5_reference_source = "竞对展示价"
                        type5_reference_price = type5_display_sale_price
                        type5_reference_activity = type5_display_activity
                        type5_anchor_basis_raw = type5_display_activity
                    type5_apply_factor = is_competitor_leading_band(type5_sales_band)
            else:
                type5_category = "第5类-B3"
                type5_anchor_relation = "我方锚定品!=竞对锚定品，且我方锚定品售价>竞对展示位对应商品售价"
                if type5_anchor_defended and type5_anchor_current_activity is not None:
                    type5_reference_sku = ""
                    type5_reference_source = "我方锚定品当前活动价-已守住展示位"
                    type5_anchor_basis_raw = type5_anchor_current_activity
                else:
                    if type5_expanded_available:
                        type5_reference_sku = type5_expanded_ref_sku
                        type5_reference_source = "竞对二级锚定品"
                        type5_reference_price = type5_expanded_ref_price
                        type5_reference_activity = type5_expanded_ref_activity
                        type5_anchor_basis_raw = type5_expanded_ref_activity
                    else:
                        type5_reference_sku = type5_comp_anchor_sku
                        type5_reference_source = "竞对展示价"
                        type5_reference_price = type5_display_sale_price
                        type5_reference_activity = type5_display_activity
                        type5_anchor_basis_raw = type5_display_activity
                    type5_apply_factor = is_competitor_leading_band(type5_sales_band)
        elif my_group_price_type == "异售价多规格" and type5_competitor_group_price_type == "同售价多规格":
            if type5_anchor_hit_comp_anchor:
                type5_category = "第5类-C1"
                type5_anchor_relation = "我方锚定品=竞对锚定品"
                type5_reference_sku = type5_comp_anchor_sku
                type5_reference_source = "竞对展示价"
                type5_reference_price = type5_display_sale_price
                type5_reference_activity = type5_display_activity
                type5_anchor_basis_raw = type5_display_activity
                type5_apply_factor = is_competitor_leading_band(type5_sales_band)
            elif type5_expanded_available:
                type5_category = "第5类-C1b"
                type5_anchor_relation = "我方锚定品未命中竞对锚定品，但命中前置增强链路"
                type5_reference_sku = type5_expanded_ref_sku
                type5_reference_source = "竞对二级锚定品"
                type5_reference_price = type5_expanded_ref_price
                type5_reference_activity = type5_expanded_ref_activity
                type5_anchor_basis_raw = type5_expanded_ref_activity
                type5_apply_factor = is_competitor_leading_band(type5_sales_band)
            elif type5_anchor_sale_price is not None and type5_display_sale_price is not None and type5_anchor_sale_price <= type5_display_sale_price:
                type5_category = "第5类-C2"
                type5_anchor_relation = "未命中前置规则，且我方锚定品售价<=竞对展示位对应商品售价"
                if type5_anchor_defended and type5_anchor_current_activity is not None:
                    type5_reference_source = "我方锚定品当前活动价-已守住展示位"
                    type5_anchor_basis_raw = type5_anchor_current_activity
                else:
                    ref_price = type5_expanded_ref_price if type5_expanded_available else type5_display_sale_price
                    ref_activity = type5_expanded_ref_activity if type5_expanded_available else type5_display_activity
                    ref_sku = type5_expanded_ref_sku if type5_expanded_available else type5_comp_anchor_sku
                    type5_reference_sku = ref_sku
                    type5_reference_source = "竞对二级锚定品补贴率" if type5_expanded_available else "竞对展示价补贴率"
                    type5_reference_price = ref_price
                    type5_reference_activity = ref_activity
                    type5_reference_rate = safe_div((ref_price or 0) - (ref_activity or 0), ref_price)
                    if type5_reference_rate is not None and type5_anchor_sale_price is not None:
                        type5_anchor_basis_raw = type5_anchor_sale_price * (1 - type5_reference_rate)
                    else:
                        type5_anchor_basis_raw = type5_anchor_current_activity
            else:
                type5_category = "第5类-C3"
                type5_anchor_relation = "未命中前置规则，且我方锚定品售价>竞对展示位对应商品售价"
                if type5_anchor_defended and type5_anchor_current_activity is not None:
                    type5_reference_source = "我方锚定品当前活动价-已守住展示位"
                    type5_anchor_basis_raw = type5_anchor_current_activity
                else:
                    if type5_expanded_available:
                        type5_reference_sku = type5_expanded_ref_sku
                        type5_reference_source = "竞对二级锚定品"
                        type5_reference_price = type5_expanded_ref_price
                        type5_reference_activity = type5_expanded_ref_activity
                        type5_anchor_basis_raw = type5_expanded_ref_activity
                    else:
                        type5_reference_sku = type5_comp_anchor_sku
                        type5_reference_source = "竞对展示价"
                        type5_reference_price = type5_display_sale_price
                        type5_reference_activity = type5_display_activity
                        type5_anchor_basis_raw = type5_display_activity
                    type5_apply_factor = is_competitor_leading_band(type5_sales_band)
        else:
            if type5_anchor_hit_comp_anchor:
                type5_category = "第5类-D1"
                type5_anchor_relation = "我方锚定品=竞对锚定品"
                type5_reference_sku = type5_comp_anchor_sku
                type5_reference_source = "竞对锚定品"
                type5_reference_price = type5_comp_anchor_price
                type5_reference_activity = type5_comp_anchor_activity
                type5_anchor_basis_raw = type5_comp_anchor_activity
            elif type5_expanded_available:
                type5_category = "第5类-D2"
                type5_anchor_relation = "锚定品未命中竞对锚定品，但命中二级锚定品链路"
                type5_reference_sku = type5_expanded_ref_sku
                type5_reference_source = "竞对二级锚定品"
                type5_reference_price = type5_expanded_ref_price
                type5_reference_activity = type5_expanded_ref_activity
                type5_anchor_basis_raw = type5_expanded_ref_activity
            else:
                type5_category = "第5类-D3"
                type5_anchor_relation = "锚定品未命中有效锚定链路，改用可匹配竞对最低售价补贴率"
                type5_reference_sku = type5_fallback_ref_sku
                type5_reference_source = "组内最低售价可匹配竞对品"
                type5_reference_price = type5_fallback_ref_price
                type5_reference_activity = type5_fallback_ref_activity
                type5_reference_rate = safe_div(
                    (type5_fallback_ref_price or 0) - (type5_fallback_ref_activity or 0),
                    type5_fallback_ref_price,
                )
                if type5_reference_rate is not None and type5_anchor_sale_price is not None:
                    target_anchor_activity = type5_anchor_sale_price * (1 - type5_reference_rate)
                    if type5_anchor_current_activity is not None:
                        type5_anchor_basis_raw = min(type5_anchor_current_activity, target_anchor_activity)
                    else:
                        type5_anchor_basis_raw = target_anchor_activity
                else:
                    type5_anchor_basis_raw = type5_anchor_current_activity

            type5_apply_factor = is_competitor_leading_band(type5_sales_band) and type5_category in {"第5类-D1", "第5类-D2"}

        if type5_apply_factor:
            type5_anchor_base_activity, type5_price_factor_value = apply_type4_lead_rule(
                type5_anchor_basis_raw,
                type5_sales_band,
                type5_anchor_sale_price or my_sale_price,
            )
        else:
            type5_anchor_base_activity = type5_anchor_basis_raw

        focus_direct_sources = {
            "竞对二级锚定品",
            "竞对展示价",
            "竞对锚定品",
            "我方锚定品当前活动价-已守住展示位",
        }
        if type5_sales_band == "双方焦灼" and type5_reference_source in focus_direct_sources:
            focus_reference_activity = (
                type5_reference_activity
                if valid_positive(type5_reference_activity)
                else type5_row_ref_activity
                if valid_positive(type5_row_ref_activity)
                else competitor_activity
            )
            if valid_positive(focus_reference_activity):
                type5_anchor_base_activity = max(focus_reference_activity - 0.01, 0.01)

        type5_direct_base_activity = (
            max(type5_row_ref_activity - 0.01, 0.01)
            if type5_sales_band == "双方焦灼" and valid_positive(type5_row_ref_activity)
            else type5_row_ref_activity
        )
        type5_margin_bump_value = type4_margin_bump(type5_sales_band)
        type5_direct_reference_rate = safe_div(
            (type5_row_ref_price or 0) - (type5_row_ref_activity or 0),
            type5_row_ref_price,
        )

        anchor_fee = unit_fee(row.get("城市"), type5_anchor_sale_price)
        if (
            type5_anchor_base_activity is not None
            and type5_anchor_sale_price is not None
            and type5_anchor_cost is not None
            and anchor_fee is not None
        ):
            type5_anchor_margin = safe_div(
                type5_anchor_base_activity - type5_anchor_cost - anchor_fee,
                type5_anchor_sale_price,
            )

        secondary_label = type5_category
        business_meaning = f"第5类商品：我方多规格、竞对多规格（{my_group_price_type or '未识别'}×{type5_competitor_group_price_type or '未识别'}），按锚定品链路、组销量与利润回收规则测算"
        price_factor = type5_price_factor_value

        if type5_role in {"锚定品", "锚定品兼直接对标品"}:
            base_activity = type5_anchor_base_activity
        elif type5_role == "直接对标品":
            base_activity = type5_direct_base_activity
        else:
            if (
                my_sale_price is not None
                and type5_margin_bump_value is not None
                and type5_anchor_base_activity is not None
            ):
                reference_rate = type5_direct_reference_rate if type5_direct_reference_rate is not None else 0.10
                type5_target_rate = max(reference_rate - type5_margin_bump_value, 0)
                target_activity = my_sale_price * (1 - type5_target_rate)
                base_activity = max(type5_anchor_base_activity, target_activity)
            else:
                base_activity = type5_anchor_base_activity

        if type5_sales_band == "双方焦灼":
            if (
                type5_role in {"锚定品", "锚定品兼直接对标品"}
                and type5_reference_source in focus_direct_sources
                and valid_positive(focus_reference_activity)
            ):
                focus_minus_cent_override = True
                focus_minus_cent_source = f"类型5焦灼{type5_role}原直接价分支"
                focus_minus_cent_reference = focus_reference_activity
            elif type5_role == "直接对标品" and valid_positive(type5_row_ref_activity):
                focus_minus_cent_override = True
                focus_minus_cent_source = "类型5焦灼直接对标品原等于竞对活动价分支"
                focus_minus_cent_reference = type5_row_ref_activity

        final_activity = apply_primary_role_floor(
            primary_label,
            base_activity,
            traffic_bottom_price,
            regular_bottom_price,
            longtail_bottom_price,
            longtail_cap_price,
        )

        logic = [
            f"门店一级标签={primary_label}，七种类型={strategy_class}，第5类分类={type5_category}，当前商品角色={type5_role or '未识别'}。",
            f"主竞对商品id={type5_primary_gid}，我方组销量={fmt_money(calc_my_sales)}，竞对组销量={fmt_money(competitor_sales)}，销量类型={type5_sales_band or '未识别'}，锚定品关系={type5_anchor_relation or '未识别'}。",
            f"锚定品参考来源={type5_reference_source or '空'}，参考竞对skuid={type5_reference_sku or '空'}，锚定品基础活动价={fmt_money(type5_anchor_base_activity)}，直接对标品基础活动价={fmt_money(type5_direct_base_activity)}，当前商品基础活动价={fmt_money(base_activity)}，最终活动价在现有托底逻辑下取{fmt_money(final_activity)}。"
        ]

    matched_competition_state = (
        relative_group_sales_band
        or type4_sales_type(calc_my_sales, competitor_sales)
    )
    own_lead_market_activity = (
        raw_competitor_activity
        if valid_positive(raw_competitor_activity)
        else competitor_activity
        if valid_positive(competitor_activity)
        else None
    )
    own_strong_market_activity = (
        own_lead_market_activity
        if matched_competition_state == "我方强领先"
        else None
    )
    actual_focus_sales_difference = (
        (num(competitor_sales) or 0) - (num(calc_my_sales) or 0)
        if competitor_sales is not None
        else None
    )
    focus_sales_difference = relative_focus_sales_difference(
        relative_sku_competition_state,
        actual_focus_sales_difference,
    )
    focus_factor_value = focus_price_factor(
        my_sale_price,
        focus_sales_difference,
    )
    focus_factor_key = (
        "竞对领先>=10"
        if focus_sales_difference is not None and focus_sales_difference >= 10
        else "竞对领先0~9"
        if focus_sales_difference is not None and focus_sales_difference >= 0
        else "我方领先0~9"
        if focus_sales_difference is not None and focus_sales_difference > -10
        else "我方领先>=10"
        if focus_sales_difference is not None
        else ""
    )
    if (
        strategy_class
        in {
            "我方单规格，竞对单规格",
            "我方单规格，竞对多规格",
            "我方多规格，竞对单规格",
            "我方多规格，竞对多规格",
        }
        and competitor_status == "竞对有有效同品"
        and matched_competition_state == "双方焦灼"
        and focus_sales_difference is not None
        and own_lead_market_activity is not None
        and focus_factor_value is not None
    ):
        focus_factor_override = True
        focus_reference_activity = own_lead_market_activity
        base_activity = focus_reference_activity * focus_factor_value
        price_factor = focus_factor_value
        focus_minus_cent_override = False
        focus_minus_cent_source = ""
        focus_minus_cent_reference = None
        final_activity = apply_primary_role_floor(
            primary_label,
            base_activity,
            traffic_bottom_price,
            regular_bottom_price,
            longtail_bottom_price,
            longtail_cap_price,
        )
        logic = [
            f"门店一级标签={primary_label}，七种类型={strategy_class}，竞争状态=双方焦灼。",
            f"销量差（竞对-我方）={fmt_money(focus_sales_difference)}，焦灼系数档位={focus_factor_key}，我方售价={fmt_money(my_sale_price)}，价格系数={fmt_money(focus_factor_value)}。",
            f"最终匹配竞对市场活动价={fmt_money(focus_reference_activity)}，基础活动价=竞对活动价×价格系数={fmt_money(base_activity)}。",
            f"最终活动价在{primary_label}现有兜底与价格边界下取{fmt_money(final_activity)}。",
        ]
    if (
        strategy_class
        in {
            "我方单规格，竞对单规格",
            "我方单规格，竞对多规格",
            "我方多规格，竞对单规格",
            "我方多规格，竞对多规格",
        }
        and competitor_status == "竞对有有效同品"
        and matched_competition_state in {"我方弱领先", "我方强领先"}
        and own_lead_market_activity is not None
    ):
        own_lead_minus_cent_override = True
        own_lead_competition_state = matched_competition_state
        own_lead_minus_cent_price = max(own_lead_market_activity - 0.01, 0.01)
        base_activity = own_lead_minus_cent_price
        price_factor = None
        final_activity = apply_primary_role_floor(
            primary_label,
            base_activity,
            traffic_bottom_price,
            regular_bottom_price,
            longtail_bottom_price,
            longtail_cap_price,
        )
        logic = [
            f"门店一级标签={primary_label}，七种类型={strategy_class}，竞争状态={matched_competition_state}。",
            f"最终匹配竞对市场活动价={fmt_money(own_lead_market_activity)}，基础活动价=max(竞对活动价-0.01,0.01)={fmt_money(base_activity)}；不再与我方原活动价取高，不做补贴率换算。",
            f"最终活动价在{primary_label}现有兜底与价格边界下取{fmt_money(final_activity)}。",
        ]

    base_activity = round_price(base_activity) if base_activity is not None else None
    final_activity = round_price(final_activity) if final_activity is not None else None
    final_activity2 = min(final_activity, my_sale_price) if final_activity is not None and my_sale_price is not None else final_activity
    final_activity2 = round_price(final_activity2) if final_activity2 is not None else None
    regular_bottom_price = round_money(regular_bottom_price)
    longtail_cap_price = round_money(longtail_cap_price)

    calc_status = "已计算" if secondary_label and base_activity is not None and final_activity2 is not None else "未计算"
    if calc_status == "已计算" and my_activity is not None:
        if final_activity2 > my_activity:
            adjust_result = "涨价"
        elif final_activity2 < my_activity:
            adjust_result = "降价"
        else:
            adjust_result = "持平"
    else:
        adjust_result = "未计算"

    original_subsidy = (my_sale_price - my_activity) * my_sales if my_sale_price is not None and my_activity is not None else None
    new_subsidy = (my_sale_price - final_activity2) * my_sales if my_sale_price is not None and final_activity2 is not None else None
    original_profit = (my_activity - cost - fee) * my_sales if my_activity is not None and cost is not None and fee is not None else None
    new_profit = (final_activity2 - cost - fee) * my_sales if final_activity2 is not None and cost is not None and fee is not None else None
    trade_amount = my_sale_price * my_sales if my_sale_price is not None else None
    original_margin = safe_div(my_activity - cost - fee, my_sale_price) if my_activity is not None and cost is not None and fee is not None else None
    new_margin = safe_div(final_activity2 - cost - fee, my_sale_price) if final_activity2 is not None and cost is not None and fee is not None else None
    net_profit_prompt = trade_amount * new_margin if trade_amount is not None and new_margin is not None else None

    if primary_label == "门店引流":
        role_floor_detail = (
            f"门店引流净利率底线活动价={fmt_money(traffic_bottom_price)}，"
            f"最终活动价=max(基础活动价{fmt_money(base_activity)},引流底线价{fmt_money(traffic_bottom_price)})={fmt_money(final_activity)}"
        )
    elif primary_label == "门店常规":
        role_floor_detail = (
            f"门店常规净利率底线价={fmt_money(regular_bottom_price)}，"
            f"最终活动价=max(基础活动价{fmt_money(base_activity)},常规底线价{fmt_money(regular_bottom_price)})={fmt_money(final_activity)}"
        )
    else:
        role_floor_detail = (
            f"门店长尾净利率底线价={fmt_money(longtail_bottom_price)}，补贴率15%上限价={fmt_money(longtail_cap_price)}，"
            f"最终活动价=max(基础活动价{fmt_money(base_activity)},长尾底线价{fmt_money(longtail_bottom_price)},"
            f"补贴率15%上限价{fmt_money(longtail_cap_price)})={fmt_money(final_activity)}"
        )

    if calc_status == "已计算":
        cap_text = (
            f"第5步：用最终活动价{fmt_money(final_activity)}与我方售价{fmt_money(my_sale_price)}比较，"
            f"最终活动价2=min({fmt_money(final_activity)},{fmt_money(my_sale_price)})={fmt_money(final_activity2)}，"
            f"因为最终活动价高于我方售价，所以按我方售价封顶。"
            if final_activity is not None and my_sale_price is not None and final_activity > my_sale_price
            else f"第5步：用最终活动价{fmt_money(final_activity)}与我方售价{fmt_money(my_sale_price)}比较，"
            f"最终活动价2=min({fmt_money(final_activity)},{fmt_money(my_sale_price)})={fmt_money(final_activity2)}，"
            f"因为最终活动价未高于我方售价，所以最终活动价2直接等于最终活动价。"
        )
        if focus_factor_override:
            rule_detail = (
                f"第3步：商品组竞争状态=双方焦灼，销量差（竞对-我方）="
                f"{fmt_money(focus_sales_difference)}，命中焦灼系数档位="
                f"{focus_factor_key}；我方售价={fmt_money(my_sale_price)}，"
                f"价格系数={fmt_money(focus_factor_value)}，最终匹配竞对市场活动价="
                f"{fmt_money(focus_reference_activity)}，基础活动价=竞对活动价×价格系数="
                f"{fmt_money(base_activity)}。"
                f"第4步：{role_floor_detail}。"
            )
        elif own_lead_minus_cent_override:
            rule_detail = (
                f"第3步：商品组竞争状态={own_lead_competition_state}，最终匹配竞对市场活动价="
                f"{fmt_money(own_lead_market_activity)}，基础活动价=max(竞对活动价-0.01,0.01)="
                f"{fmt_money(base_activity)}，"
                f"不与我方原活动价取高，也不按竞对补贴率反推。"
                f"第4步：{role_floor_detail}。"
            )
        elif strategy_class == "我方单规格，竞对多规格" and type3_category:
            rule_detail = (
                f"第3步：第3类细分={type3_category}，类型2竞对活动价={fmt_money(type3_competitor_activity)}，"
                f"销量差值={fmt_money(type3_sales_gap)}，销量差值档位={type3_sales_band or '未识别'}；"
                f"价格系数={fmt_money(type3_price_factor_value) if type3_price_factor_value is not None else '空'}，"
                f"基础活动价={fmt_money(base_activity)}。"
                f"第4步：{role_floor_detail}。"
            )
        elif strategy_class == "我方多规格，竞对单规格" and type4_category:
            factor_text = (
                f"价格系数={fmt_money(type4_price_factor_value)}"
                if type4_price_factor_value is not None
                else "当前场景按跟价或竞对补贴率一致规则，不使用价格系数"
            )
            rate_text = (
                f"竞对补贴率={fmt_rate(type4_competitor_rate)}，"
                if type4_competitor_rate is not None
                else ""
            )
            margin_text = ""
            if type4_role == "其他非对标品":
                target_rate_text = fmt_rate(type4_target_rate) if type4_target_rate is not None else "空"
                fallback_text = "；无可参考对标品补贴率时，按10%补贴率兜底" if type4_competitor_rate is None else ""
                margin_text = (
                    f"其他非对标品按竞对对标品补贴率回收：参考补贴率={fmt_rate(type4_competitor_rate) if type4_competitor_rate is not None else '10%'}，"
                    f"减点={fmt_rate(type4_margin_bump_value)}，目标补贴率={target_rate_text}{fallback_text}。"
                )
            rule_detail = (
                f"第3步：第4类分类={type4_category}，当前商品角色={type4_role or '未识别'}，"
                f"参考竞对商品编码={type4_ref_code or '空'}，参考来源={competitor_source or '空'}；"
                f"我方组销量={fmt_money(calc_my_sales)}，竞对销量={fmt_money(competitor_sales)}，销量类型={type4_sales_band or '未识别'}；"
                f"{factor_text}。"
                f"第4步：锚定品基础活动价={fmt_money(type4_anchor_base_activity)}，直接对标品基础活动价={fmt_money(type4_direct_base_activity)}，"
                f"{rate_text}当前商品基础活动价={fmt_money(base_activity)}。"
                f"{margin_text}"
                f"{role_floor_detail}。"
            )
        elif strategy_class == "我方多规格，竞对多规格" and type5_category:
            factor_text = (
                f"价格系数={fmt_money(type5_price_factor_value)}"
                if type5_price_factor_value is not None
                else "当前场景不额外使用价格系数"
            )
            rate_text = (
                f"参考竞对补贴率={fmt_rate(type5_reference_rate)}，"
                if type5_reference_rate is not None
                else ""
            )
            margin_text = ""
            if type5_role == "其他非对标品":
                direct_rate = safe_div((type5_row_ref_price or 0) - (type5_row_ref_activity or 0), type5_row_ref_price)
                target_rate_text = fmt_rate(type5_target_rate) if type5_target_rate is not None else "空"
                fallback_text = "；当前商品无可参考对标品补贴率，按10%补贴率兜底" if direct_rate is None else ""
                margin_text = (
                    f"其他非对标品按竞对对标品补贴率回收：参考补贴率={fmt_rate(direct_rate) if direct_rate is not None else '10%'}，"
                    f"减点={fmt_rate(type5_margin_bump_value)}，目标补贴率={target_rate_text}{fallback_text}。"
                )
            rule_detail = (
                f"第3步：第5类分类={type5_category}，当前商品角色={type5_role or '未识别'}，"
                f"主竞对商品id={type5_primary_gid or '空'}，我方组销量={fmt_money(calc_my_sales)}，竞对组销量={fmt_money(competitor_sales)}，销量类型={type5_sales_band or '未识别'}；"
                f"锚定品关系={type5_anchor_relation or '未识别'}，参考来源={type5_reference_source or '空'}，参考竞对skuid={type5_reference_sku or '空'}；"
                f"{factor_text}。"
                f"第4步：锚定品基础活动价={fmt_money(type5_anchor_base_activity)}，直接对标品基础活动价={fmt_money(type5_direct_base_activity)}，"
                f"{rate_text}当前商品基础活动价={fmt_money(base_activity)}。"
                f"{margin_text}"
                f"{role_floor_detail}。"
            )
        elif primary_label == "门店常规":
            rule_detail = (
                f"第3步：门店常规净利率底线值按门店二级标签与我方售价区间匹配为{fmt_rate(regular_bottom_rate)}，"
                f"我方进价为{fmt_money(cost)}，单品综合费用为{fmt_money(fee)}，门店常规净利率底线价="
                f"我方售价{fmt_money(my_sale_price)}*{fmt_rate(regular_bottom_rate)}+我方进价{fmt_money(cost)}+单品综合费用{fmt_money(fee)}={fmt_money(regular_bottom_price)}。"
                f"第4步：最终活动价=max(基础活动价{fmt_money(base_activity)},门店常规净利率底线价{fmt_money(regular_bottom_price)})="
                f"{fmt_money(final_activity)}。"
            )
        elif primary_label == "门店长尾":
            rule_detail = (
                f"第3步：门店长尾净利率底线值按门店二级标签与我方售价区间匹配为{fmt_rate(longtail_bottom_rate_value)}，"
                f"门店长尾净利率底线价=我方售价{fmt_money(my_sale_price)}*{fmt_rate(longtail_bottom_rate_value)}+我方进价{fmt_money(cost)}+单品综合费用{fmt_money(fee)}={fmt_money(longtail_bottom_price)}。"
                f"第4步：门店长尾补贴率15%上限价=我方售价{fmt_money(my_sale_price)}*0.85={fmt_money(longtail_cap_price)}。"
                f"第5步：最终活动价=max(基础活动价{fmt_money(base_activity)},门店长尾净利率底线价{fmt_money(longtail_bottom_price)},补贴率15%上限价{fmt_money(longtail_cap_price)})="
                f"{fmt_money(final_activity)}。"
            )
        else:
            if secondary_label in {"我方弱领先", "我方强领先"}:
                factor_text = (
                    f"{secondary_label}时，基础活动价=max(最终匹配竞对市场活动价"
                    f"{fmt_money(own_lead_market_activity)}-0.01,0.01)={fmt_money(base_activity)}"
                )
            elif secondary_label == "我方独有高销":
                factor_text = f"该二级标签直接取我方活动价{fmt_money(my_activity)}作为基础活动价"
            elif secondary_label == "双方焦灼":
                if my_sales_lead is not None and my_sales_lead >= 10:
                    factor_text = f"双方焦灼且我方销量领先>=10，原直接价分支改为基础活动价=竞对活动价{fmt_money(competitor_activity)}-0.01={fmt_money(base_activity)}"
                elif my_sales_lead is not None and 0 <= my_sales_lead < 10:
                    factor_text = f"双方焦灼且0<=我方销量领先<10，基础活动价=竞对活动价{fmt_money(competitor_activity)}-0.01={fmt_money(base_activity)}"
                elif competitor_sales_lead is not None and 0 < competitor_sales_lead < 10:
                    factor_text = f"双方焦灼且0<竞对销量领先<10，基础活动价=竞对活动价{fmt_money(competitor_activity)}-0.03={fmt_money(base_activity)}"
                elif competitor_sales_lead is not None and competitor_sales_lead >= 10:
                    factor_text = f"双方焦灼且竞对销量领先>=10，价格系数为{price_factor:.2f}，基础活动价=竞对活动价{fmt_money(competitor_activity)}*{price_factor:.2f}={fmt_money(base_activity)}" if price_factor is not None else f"双方焦灼且竞对销量领先>=10，但价格系数缺失，基础活动价按竞对活动价{fmt_money(base_activity)}执行"
                else:
                    factor_text = f"双方焦灼时基础活动价按竞对活动价口径计算为{fmt_money(base_activity)}"
            elif secondary_label == "我方弱领先":
                factor_text = f"我方弱领先时，我方销量倍数=我方销量{fmt_money(calc_my_sales)}/max(竞对销量{fmt_money(competitor_sales)},1)={fmt_money(my_sales_multiple)}，基础活动价=max(我方活动价{fmt_money(my_activity)},竞对活动价{fmt_money(competitor_activity)}-0.01)={fmt_money(base_activity)}"
            elif price_factor is None:
                factor_text = f"该二级标签本次未使用价格系数，基础活动价为{fmt_money(base_activity)}"
            else:
                factor_text = f"价格系数为{price_factor:.2f}"
            if traffic_bottom_rate_value is not None and traffic_bottom_price is not None:
                traffic_bottom_text = (
                    f"第4步：引流净利率底线值按门店二级标签与我方售价区间匹配为{fmt_rate(traffic_bottom_rate_value)}，"
                    f"引流净利率底线活动价=我方售价{fmt_money(my_sale_price)}*{fmt_rate(traffic_bottom_rate_value)}+我方进价{fmt_money(cost)}+单品综合费用{fmt_money(fee)}={fmt_money(traffic_bottom_price)}。"
                    f"第5步：最终活动价=max(基础活动价{fmt_money(base_activity)},引流净利率底线活动价{fmt_money(traffic_bottom_price)})={fmt_money(final_activity)}。"
                )
            else:
                traffic_bottom_text = f"第4步：未匹配到引流净利率底线值，最终活动价={fmt_money(final_activity)}。"
            rule_detail = (
                f"第3步：{factor_text}，按门店引流二级标签规则计算基础活动价={fmt_money(base_activity)}。"
                f"{traffic_bottom_text}"
            )
        calculation_note = (
            f"第1步：城市一级标签为{city_label or '空'}，{primary_rule}，所以门店一级标签={primary_label}。"
            f"第2步：竞对有效同品状态={competitor_status}，据此识别门店二级标签={secondary_label}；"
            f"基础活动价={fmt_money(base_activity)}。"
            f"{rule_detail}"
            f"{cap_text}"
            f"第6步：调价结果按最终活动价2={fmt_money(final_activity2)}与我方活动价{fmt_money(my_activity)}比较，结果为{adjust_result}。"
        )
    else:
        calculation_note = (
            f"第1步：城市一级标签为{city_label or '空'}，{primary_rule}，所以门店一级标签={primary_label}。"
            f"第2步：竞对有效同品状态={competitor_status}，门店二级标签={secondary_label or '未生成'}。"
            f"后续因基础活动价、最终活动价或最终活动价2缺失，当前计算状态为未计算。"
        )

    return {
        "商品编码": code_text(row.get("商品编码")),
        "城市商品名称": text(row.get("城市商品名称")),
        "规格": text(row.get("规格")),
        "一级类目": text(row.get("一级类目")),
        "二级类目": text(row.get("二级类目")),
        "三级类目": text(row.get("三级类目")),
        "商品大类": text(row.get("商品大类")),
        "城市": text(row.get("城市")),
        "店型": text(row.get("店型")),
        "门店名称": text(row.get("门店名称")),
        "_我方SPUID": text(row.get("SPUID")),
        "城市一级标签": city_label,
        "七种类型": strategy_class,
        "第3类细分": type3_category,
        "第4类分类": type4_category,
        "第4类销量类型": type4_sales_band,
        "第4类锚定品关系": type4_anchor_relation,
        "第4类当前商品角色": type4_role,
        "第5类分类": type5_category,
        "第5类销量类型": type5_sales_band,
        "第5类锚定品关系": type5_anchor_relation,
        "第5类当前商品角色": type5_role,
        "门店一级标签": primary_label,
        "门店二级标签": secondary_label,
        "业务含义": business_meaning,
        "我方售价": round_money(my_sale_price),
        "我方进价": round_money(cost),
        "我方交易额": round_money(my_trade),
        "我方销量": my_sales,
        "竞对销量": round_money(competitor_sales),
        "我方活动价": round_money(my_activity),
        "竞对活动价": round_money(competitor_activity),
        "类型2竞对活动价": round_money(type3_competitor_activity),
        "第4类竞对活动价": round_money(competitor_activity) if strategy_class == "我方多规格，竞对单规格" else None,
        "第4类竞对售价": round_money(competitor_price) if strategy_class == "我方多规格，竞对单规格" else None,
        "第4类竞对销量": round_money(competitor_sales) if strategy_class == "我方多规格，竞对单规格" else None,
        "第4类参考竞对商品编码": type4_ref_code,
        "第4类参考来源": competitor_source,
        "第4类我方组销量": round_money(calc_my_sales) if strategy_class == "我方多规格，竞对单规格" else None,
        "第4类我方组订单量": round_money(calc_my_orders) if strategy_class == "我方多规格，竞对单规格" else None,
        "第5类主竞对商品id": type5_primary_gid if strategy_class == "我方多规格，竞对多规格" else None,
        "第5类参考竞对skuid": type5_reference_sku if strategy_class == "我方多规格，竞对多规格" else None,
        "第5类参考来源": type5_reference_source if strategy_class == "我方多规格，竞对多规格" else None,
        "第5类竞对组销量": round_money(competitor_sales) if strategy_class == "我方多规格，竞对多规格" else None,
        "第5类我方组销量": round_money(calc_my_sales) if strategy_class == "我方多规格，竞对多规格" else None,
        "第5类我方组订单量": round_money(calc_my_orders) if strategy_class == "我方多规格，竞对多规格" else None,
        "我方订单量": my_orders,
        "小仓店均交易额": round_money(city_trade),
        "小仓店均月销量": round_money(city_sales),
        "小仓店均月订单量": round_money(city_orders),
        "小仓店均活动价": round_money(city_activity),
        "门店一级标签判断规则": primary_rule,
        "计算状态": calc_status,
        "竞对有效同品状态": competitor_status,
        "竞对有品判断": "有竞对价且通过有效同品判断（严格匹配可放行售价差）" if competitor_status == "竞对有有效同品" else "无有效同品竞对",
        "商圈竞对售价_识别值": round_money(competitor_price),
        "商圈竞对活动价_识别值": round_money(competitor_activity),
        "商圈竞对销量_识别值": round_money(competitor_sales),
        "我方订单量_识别值": my_orders,
        "竞对售价/我方售价": ratio,
        "_测算明细严格对标": (
            "是"
            if (
                (strategy_class == "我方多规格，竞对单规格" and competitor_source == "当前商品")
                or (strategy_class == "我方多规格，竞对多规格" and bool(type5_row_ref_sku))
                or (strategy_class not in {"我方多规格，竞对单规格", "我方多规格，竞对多规格"} and raw_competitor_status == "竞对有有效同品")
            )
            else "否"
        ),
        "_竞对是否多规格汇总口径": "是" if strategy_class in {"我方单规格，竞对多规格", "我方多规格，竞对多规格"} else "否",
        "_竞对汇总键": (
            (type5_primary_gid or (matched_competitor_group_ids[0] if matched_competitor_group_ids else code_text(row.get("商品编码"))))
            if strategy_class == "我方多规格，竞对多规格"
            else ((matched_competitor_group_ids[0] if matched_competitor_group_ids else code_text(row.get("商品编码"))) if strategy_class == "我方单规格，竞对多规格" else code_text(row.get("商品编码")))
        ),
        "竞对数据有但疑似非同品": suspected,
        "严格匹配售价差预警": "是" if force_valid_competitor and raw_price_gap_warning else "否",
        "我方匹配到的竞对SKU是否为竞对锚定品": type3_hit_anchor,
        "是否疑似竞对有更优锚定品": suspicious_better_anchor,
        "是否进入增品清单": enter_expand_list,
        "类型2销量差值": round_money(type3_sales_gap),
        "类型2销量差值档位": type3_sales_band,
        "竞对销量领先": round_money(competitor_sales_lead),
        "我方销量领先": round_money(my_sales_lead),
        "竞对销量倍数": competitor_sales_multiple,
        "我方销量倍数": my_sales_multiple,
        "城市销量倍数": city_sales_multiple,
        "门店常规价格优势": regular_price_adv,
        "门店常规销量优势": regular_sales_adv,
        "引流净利率底线值": traffic_bottom_rate_value,
        "引流净利率底线活动价": traffic_bottom_price,
        "门店常规净利率底线值": regular_bottom_rate,
        "门店常规净利率底线价": regular_bottom_price,
        "门店长尾净利率底线值": longtail_bottom_rate_value,
        "门店长尾净利率底线价": longtail_bottom_price,
        "门店长尾价格位置": longtail_price_pos,
        "门店长尾补贴率15%上限价": longtail_cap_price,
        "价格系数": price_factor,
        "类型2价格系数": type3_price_factor_value,
        "第4类价格系数": type4_price_factor_value,
        "第5类价格系数": type5_price_factor_value,
        "第4类竞对补贴率": type4_competitor_rate,
        "第4类锚定品基础活动价": round_money(type4_anchor_base_activity),
        "第4类直接对标品基础活动价": round_money(type4_direct_base_activity),
        "第4类其他非对标品补贴率减点": type4_margin_bump_value,
        "第4类锚定品净利率": type4_anchor_margin,
        "第4类目标补贴率": type4_target_rate,
        "第5类参考竞对补贴率": type5_reference_rate,
        "第5类锚定品基础活动价": round_money(type5_anchor_base_activity),
        "第5类直接对标品基础活动价": round_money(type5_direct_base_activity),
        "第5类其他非对标品补贴率减点": type5_margin_bump_value,
        "第5类锚定品净利率": type5_anchor_margin,
        "第5类目标补贴率": type5_target_rate,
        "基础活动价": base_activity,
        "类型2基础活动价": base_activity if strategy_class == "我方单规格，竞对多规格" else None,
        "第4类基础活动价": base_activity if strategy_class == "我方多规格，竞对单规格" else None,
        "第5类基础活动价": base_activity if strategy_class == "我方多规格，竞对多规格" else None,
        "最终活动价": final_activity,
        "最终活动价2": final_activity2,
        "类型2最终活动价": final_activity if strategy_class == "我方单规格，竞对多规格" else None,
        "类型2最终活动价2": final_activity2 if strategy_class == "我方单规格，竞对多规格" else None,
        "第4类最终活动价": final_activity if strategy_class == "我方多规格，竞对单规格" else None,
        "第4类最终活动价2": final_activity2 if strategy_class == "我方多规格，竞对单规格" else None,
        "第5类最终活动价": final_activity if strategy_class == "我方多规格，竞对多规格" else None,
        "第5类最终活动价2": final_activity2 if strategy_class == "我方多规格，竞对多规格" else None,
        "我方强领先市场活动价覆盖": "是" if own_strong_market_activity_override else "否",
        "我方强领先市场活动价": round_money(own_strong_market_activity),
        "我方领先竞对活动价减0.01覆盖": "是" if own_lead_minus_cent_override else "否",
        "我方领先竞争状态": own_lead_competition_state,
        "我方领先竞对活动价": round_money(own_lead_market_activity),
        "我方领先竞对活动价减0.01": round_money(own_lead_minus_cent_price),
        "焦灼分档系数覆盖": "是" if focus_factor_override else "否",
        "焦灼销量差（竞对-我方）": round_money(focus_sales_difference),
        "焦灼系数档位": focus_factor_key,
        "焦灼价格系数": focus_factor_value,
        "焦灼参考竞对活动价": round_money(focus_reference_activity),
        "焦灼直接价减0.01覆盖": "是" if focus_minus_cent_override else "否",
        "焦灼直接价原分支": focus_minus_cent_source,
        "焦灼竞对活动价": round_money(focus_minus_cent_reference),
        "焦灼竞对活动价减0.01": round_money(
            max(focus_minus_cent_reference - 0.01, 0.01)
            if focus_minus_cent_reference is not None
            else None
        ),
        "调价结果": adjust_result,
        "全流程判断逻辑": "；".join(logic),
        "原补贴额": round_money(original_subsidy),
        "新补贴额": round_money(new_subsidy),
        "补贴额变化": round_money((new_subsidy or 0) - (original_subsidy or 0)) if original_subsidy is not None and new_subsidy is not None else None,
        "单品综合费用": round_money(fee),
        "总综合费用": round_money(fee * my_sales) if fee is not None else None,
        "原净利润": round_money(original_profit),
        "新净利润": round_money(new_profit),
        "净利润变化": round_money((new_profit or 0) - (original_profit or 0)) if original_profit is not None and new_profit is not None else None,
        "总交易额": round_money(trade_amount),
        "新净利率": new_margin,
        "原净利率": original_margin,
        "净利率变化": (new_margin or 0) - (original_margin or 0) if new_margin is not None and original_margin is not None else None,
        "交易额": round_money(trade_amount),
        "净利润": round_money(net_profit_prompt),
        "计算说明": calculation_note,
        "_触发门店引流净利率底线托底": "是" if primary_label == "门店引流" and base_activity is not None and traffic_bottom_price is not None and traffic_bottom_price > base_activity else "否",
        "_触发门店常规净利率底线托底": "是" if primary_label == "门店常规" and base_activity is not None and regular_bottom_price is not None and regular_bottom_price > base_activity else "否",
        "_触发门店长尾净利率底线托底": "是" if primary_label == "门店长尾" and base_activity is not None and longtail_bottom_price is not None and longtail_bottom_price > base_activity else "否",
        "_触发门店长尾补贴率上限托底": "是" if primary_label == "门店长尾" and base_activity is not None and longtail_cap_price is not None and longtail_cap_price > base_activity else "否",
        "_竞对强领先低价05": "是" if primary_label == "门店引流" and secondary_label == "竞对强领先" and my_sale_price is not None and 0 < my_sale_price <= 3 and price_factor == 0.50 else "否",
    }


def aggregate(df, dims):
    rows = []
    grouped = df.groupby(dims, dropna=False)
    for keys, g in grouped:
        if not isinstance(keys, tuple):
            keys = (keys,)
        trade = g["交易额"].fillna(0).sum()
        original_subsidy = g["原补贴额"].fillna(0).sum()
        new_subsidy = g["新补贴额"].fillna(0).sum()
        original_profit = g["原净利润"].fillna(0).sum()
        new_profit = g["新净利润"].fillna(0).sum()
        rows.append(list(keys) + [
            len(g),
            round_money(trade),
            round_money(g["我方销量"].fillna(0).sum()),
            round_money(original_subsidy),
            round_money(new_subsidy),
            round_money(new_subsidy - original_subsidy),
            safe_div(original_subsidy, trade),
            safe_div(new_subsidy, trade),
            safe_div(new_subsidy - original_subsidy, trade),
            round_money(original_profit),
            round_money(new_profit),
            round_money(new_profit - original_profit),
            safe_div(original_profit, trade),
            safe_div(new_profit, trade),
            safe_div(new_profit - original_profit, trade),
        ])
    return rows


def aggregate_competitor(df, dims):
    rows = []
    grouped = df.groupby(dims, dropna=False)
    for keys, g in grouped:
        if not isinstance(keys, tuple):
            keys = (keys,)
        my_trade = g["我方交易额"].fillna(0).sum()
        my_sales = g["我方销量"].fillna(0).sum()
        competitor_trade = 0.0
        competitor_sales = 0.0
        seen_multi_keys: set[str] = set()
        for _, row in g.iterrows():
            price = num(row.get("商圈竞对售价_识别值"))
            sales = num(row.get("商圈竞对销量_识别值"))
            if price is None or sales is None:
                continue
            if text(row.get("_竞对是否多规格汇总口径")) == "是":
                multi_key = text(row.get("_竞对汇总键"))
                if not multi_key or multi_key in seen_multi_keys:
                    continue
                seen_multi_keys.add(multi_key)
            competitor_trade += price * sales
            competitor_sales += sales
        original_subsidy = g["原补贴额"].fillna(0).sum()
        new_subsidy = g["新补贴额"].fillna(0).sum()
        original_profit = g["原净利润"].fillna(0).sum()
        new_profit = g["新净利润"].fillna(0).sum()
        rows.append(list(keys) + [
            len(g),
            round_money(my_trade),
            round_money(competitor_trade),
            round_money(competitor_trade - my_trade),
            round_money(my_sales),
            round_money(competitor_sales),
            round_money(competitor_sales - my_sales),
            round_money(original_subsidy),
            round_money(new_subsidy),
            round_money(new_subsidy - original_subsidy),
            safe_div(original_subsidy, my_trade),
            safe_div(new_subsidy, my_trade),
            safe_div(new_subsidy - original_subsidy, my_trade),
            round_money(original_profit),
            round_money(new_profit),
            round_money(new_profit - original_profit),
            safe_div(original_profit, my_trade),
            safe_div(new_profit, my_trade),
            safe_div(new_profit - original_profit, my_trade),
        ])
    return rows


def json_safe(value):
    if isinstance(value, dict):
        return {k: json_safe(v) for k, v in value.items()}
    if isinstance(value, list):
        return [json_safe(v) for v in value]
    if isinstance(value, tuple):
        return [json_safe(v) for v in value]
    if pd.isna(value):
        return None
    return value


def distribution(df, dim):
    rows = []
    for value, g in df.groupby(dim, dropna=False):
        rows.append([text(value), len(g), round_money(g["交易额"].fillna(0).sum()), round_money(g["新净利润"].fillna(0).sum())])
    return rows


def build_multispec_review_rows(raw, competitor_full):
    headers = [
        "我方SPUID",
        "复核原因类型",
        "匹配竞对商品id",
        "我方多规格商品类型",
        "我方锚定品商品编码",
        "我方锚定品商品名称",
        "我方锚定品售价",
        "竞对锚定品skuid",
        "竞对锚定品商品名称",
        "竞对锚定品售价",
        "我方组商品个数",
        "竞对组商品个数",
        "详细说明",
    ]
    if raw.empty or competitor_full.empty:
        return headers, []

    my_multi = raw[raw["多规格/单规格"].map(text) == "多规格商品"].copy()
    if my_multi.empty:
        return headers, []

    competitor_full = competitor_full.copy()
    competitor_full["竞对商品id_KEY"] = competitor_full.get("竞对商品id", pd.Series(dtype=object)).map(id_text)
    competitor_full["竞对skuid_KEY"] = competitor_full.get("竞对skuid", pd.Series(dtype=object)).map(id_text)
    competitor_full["竞对售价_NUM"] = competitor_full.get("原价", pd.Series(dtype=object)).map(num)
    competitor_full["是否多规格"] = competitor_full.get("是否多规格", pd.Series(dtype=object)).map(text)
    competitor_full["竞对是否锚定品"] = competitor_full.get("竞对是否锚定品", pd.Series(dtype=object)).map(text)
    competitor_full = competitor_full[competitor_full["竞对skuid_KEY"] != ""].drop_duplicates(subset=["竞对skuid_KEY"], keep="first")
    competitor_multi = competitor_full[competitor_full["是否多规格"] == "多规格商品"].copy()
    if competitor_multi.empty:
        return headers, []

    competitor_group_map = {}
    competitor_sku_map = {}
    for gid, group in competitor_multi.groupby("竞对商品id_KEY", dropna=False):
        gid = text(gid)
        if not gid:
            continue
        group = group.copy()
        sku_keys = [id_text(v) for v in group["竞对skuid_KEY"].tolist() if id_text(v)]
        anchor_rows = group[group["竞对是否锚定品"] == "是"].copy()
        if anchor_rows.empty:
            anchor_rows = group[group["竞对售价_NUM"].notna()].sort_values(["竞对售价_NUM", "竞对skuid_KEY"]).head(1).copy()
        competitor_group_map[gid] = {
            "group": group,
            "sku_keys": set(sku_keys),
            "count": int(group["竞对skuid_KEY"].nunique()),
            "anchor_row": anchor_rows.iloc[0] if not anchor_rows.empty else None,
        }
        for _, row in group.iterrows():
            sku = id_text(row.get("竞对skuid_KEY"))
            if sku:
                competitor_sku_map[sku] = row

    my_multi["SPUID_KEY"] = my_multi["SPUID"].map(id_text)
    my_multi["商品编码_KEY"] = my_multi["商品编码"].map(id_text)
    my_multi["我方售价_NUM"] = my_multi["我方售价"].map(num)
    my_multi["匹配竞对商品id_KEY"] = my_multi.get("匹配上的竞对多规格商品id", pd.Series(dtype=object)).map(split_pipe)

    review_rows = []
    emitted = set()

    for spuid, group in my_multi.groupby("SPUID_KEY", dropna=False):
        spuid = text(spuid)
        if not spuid:
            continue

        group = group.copy()
        my_count = int(group["商品编码_KEY"].nunique())
        my_group_type = text(group["多规格商品类型"].iloc[0])
        anchor_candidates = group[group["是否锚定品"].map(text) == "是"].copy()
        anchor_row = anchor_candidates.iloc[0] if not anchor_candidates.empty else group.iloc[0]
        anchor_code = id_text(anchor_row.get("商品编码_KEY"))
        anchor_name = text(anchor_row.get("城市商品名称"))
        anchor_price = num(anchor_row.get("我方售价_NUM"))

        group_ids = []
        for value in group.get("匹配上的竞对多规格商品id", pd.Series(dtype=object)).tolist():
            for gid in split_pipe(value):
                gid = id_text(gid)
                if gid and gid in competitor_group_map and gid not in group_ids:
                    group_ids.append(gid)

        if not group_ids:
            continue

        same_price_matched_rows = pd.DataFrame()
        if anchor_price is not None:
            same_price_matched_rows = group[
                group["我方售价_NUM"].map(lambda x: num(x) == anchor_price)
                & group["匹配上的竞对商品编码"].map(lambda x: bool(split_pipe(x)))
            ].copy()

        for gid in group_ids:
            competitor_ctx = competitor_group_map.get(gid)
            if competitor_ctx is None:
                continue
            anchor_comp_row = competitor_ctx["anchor_row"]
            competitor_anchor_sku = id_text(anchor_comp_row.get("竞对skuid_KEY")) if anchor_comp_row is not None else ""
            competitor_anchor_name = text(anchor_comp_row.get("竞对商品名称")) if anchor_comp_row is not None else ""
            competitor_anchor_price = num(anchor_comp_row.get("竞对售价_NUM")) if anchor_comp_row is not None else None
            competitor_count = competitor_ctx["count"]

            if my_count < competitor_count:
                reason = "我方多规格商品个数少于竞对"
                key = (spuid, gid, reason)
                if key not in emitted:
                    emitted.add(key)
                    review_rows.append([
                        spuid,
                        reason,
                        gid,
                        my_group_type,
                        anchor_code,
                        anchor_name,
                        round_money(anchor_price),
                        competitor_anchor_sku,
                        competitor_anchor_name,
                        round_money(competitor_anchor_price),
                        my_count,
                        competitor_count,
                        f"我方 SPUID={spuid} 组内共有{my_count}个商品，竞对商品id={gid} 组内共有{competitor_count}个商品；竞对规格更多，建议复核是否存在我方未纳入的规格或竞对多出的展示规格。",
                    ])

            if (
                anchor_price is not None
                and competitor_anchor_price is not None
                and anchor_price > 0
                and competitor_anchor_price / anchor_price < 0.8
            ):
                reason = "竞对锚定品售价显著低于我方锚定品售价"
                key = (spuid, gid, reason)
                if key not in emitted:
                    emitted.add(key)
                    review_rows.append([
                        spuid,
                        reason,
                        gid,
                        my_group_type,
                        anchor_code,
                        anchor_name,
                        round_money(anchor_price),
                        competitor_anchor_sku,
                        competitor_anchor_name,
                        round_money(competitor_anchor_price),
                        my_count,
                        competitor_count,
                        f"我方锚定品售价={fmt_money(anchor_price)}，竞对锚定品售价={fmt_money(competitor_anchor_price)}，竞对/我方={competitor_anchor_price / anchor_price:.2%}；当前按竞对锚定品售价低于我方锚定品售价 20% 以上判定为显著低于，说明竞对展示位价格更有优势，建议优先复核该组锚定策略。",
                    ])

            candidate_rows = []
            for _, my_row in same_price_matched_rows.iterrows():
                if id_text(my_row.get("商品编码_KEY")) == anchor_code:
                    continue
                matched_skus = [id_text(v) for v in split_pipe(my_row.get("匹配上的竞对商品编码"))]
                matched_skus = [sku for sku in matched_skus if sku in competitor_ctx["sku_keys"]]
                for sku in matched_skus:
                    competitor_row = competitor_sku_map.get(sku)
                    if competitor_row is None:
                        continue
                    competitor_sale = num(competitor_row.get("竞对售价_NUM"))
                    if competitor_sale is None:
                        continue
                    candidate_rows.append({
                        "my_code": id_text(my_row.get("商品编码_KEY")),
                        "my_name": text(my_row.get("城市商品名称")),
                        "my_price": num(my_row.get("我方售价_NUM")),
                        "sku": sku,
                        "competitor_name": text(competitor_row.get("竞对商品名称")),
                        "competitor_price": competitor_sale,
                    })

            unique_prices = sorted({round(v["competitor_price"] + 1e-9, 2) for v in candidate_rows})
            if len(candidate_rows) >= 2 and len(unique_prices) >= 2:
                reason = "我方近似商品疑似售价不同列表"
                key = (spuid, gid, reason)
                if key not in emitted:
                    emitted.add(key)
                    details = []
                    for item in candidate_rows[:6]:
                        details.append(
                            f"我方{item['my_code']}({fmt_money(item['my_price'])})→竞对{item['sku']}({fmt_money(item['competitor_price'])})"
                        )
                    review_rows.append([
                        spuid,
                        reason,
                        gid,
                        my_group_type,
                        anchor_code,
                        anchor_name,
                        round_money(anchor_price),
                        competitor_anchor_sku,
                        competitor_anchor_name,
                        round_money(competitor_anchor_price),
                        my_count,
                        competitor_count,
                        f"我方锚定品同价层内已命中的近似商品，对应到竞对商品id={gid} 后出现多个售价层级：{', '.join(f'{p:.2f}' for p in unique_prices)}。示例：{'；'.join(details)}。建议复核这些近似商品是否属于同一可比价层。",
                    ])

    review_rows.sort(key=lambda row: (row[0], row[1], row[2]))
    return headers, review_rows


def build_multispec_analysis_rows(raw, competitor_full):
    headers = [
        "我方SPUID",
        "匹配竞对商品id",
        "我方规格类型",
        "竞对规格类型",
        "我方组SKU数",
        "竞对组SKU数",
        "SKU数对比结果",
        "我方锚定品商品编码",
        "我方锚定品商品名称",
        "我方锚定品售价",
        "竞对锚定品skuid",
        "竞对锚定品商品名称",
        "竞对锚定品售价",
        "竞对锚定品售价/我方锚定品售价",
        "多规格商品组对比结论",
        "详细说明",
    ]
    if raw.empty or competitor_full.empty:
        return headers, []

    source = raw.copy()
    source["SPUID_KEY"] = source["SPUID"].map(id_text)
    source["商品编码_KEY"] = source["商品编码"].map(id_text)
    source["我方售价_NUM"] = source["我方售价"].map(num)
    if source.empty:
        return headers, []

    competitor_full = competitor_full.copy()
    competitor_full["竞对商品id_KEY"] = competitor_full.get("竞对商品id", pd.Series(dtype=object)).map(id_text)
    competitor_full["竞对skuid_KEY"] = competitor_full.get("竞对skuid", pd.Series(dtype=object)).map(id_text)
    competitor_full["竞对售价_NUM"] = competitor_full.get("原价", pd.Series(dtype=object)).map(num)
    competitor_full["是否多规格"] = competitor_full.get("是否多规格", pd.Series(dtype=object)).map(text)
    competitor_full["竞对多规格价格类型"] = competitor_full.get("竞对多规格价格类型", pd.Series(dtype=object)).map(text)
    competitor_full["竞对是否锚定品"] = competitor_full.get("竞对是否锚定品", pd.Series(dtype=object)).map(text)
    competitor_full = competitor_full[competitor_full["竞对skuid_KEY"] != ""].drop_duplicates(subset=["竞对skuid_KEY"], keep="first")
    if competitor_full.empty:
        return headers, []

    competitor_multi = competitor_full[competitor_full["是否多规格"] == "多规格商品"].copy()
    competitor_group_map = {}
    competitor_sku_map = {}
    for _, row in competitor_full.iterrows():
        sku = id_text(row.get("竞对skuid_KEY"))
        if sku:
            competitor_sku_map[sku] = row

    for gid, group in competitor_multi.groupby("竞对商品id_KEY", dropna=False):
        gid = text(gid)
        if not gid:
            continue
        group = group.copy()
        anchor_rows = group[group["竞对是否锚定品"] == "是"].copy()
        if anchor_rows.empty:
            anchor_rows = group[group["竞对售价_NUM"].notna()].sort_values(["竞对售价_NUM", "竞对skuid_KEY"]).head(1).copy()
        competitor_group_map[gid] = {
            "group": group,
            "count": int(group["竞对skuid_KEY"].nunique()),
            "price_type": text(group["竞对多规格价格类型"].iloc[0]),
            "anchor_row": anchor_rows.iloc[0] if not anchor_rows.empty else None,
        }

    rows = []
    emitted = set()
    for spuid, group in source.groupby("SPUID_KEY", dropna=False):
        spuid = text(spuid)
        if not spuid:
            continue
        group = group.copy()
        my_spec_type = text(group["多规格/单规格"].iloc[0])
        my_group_type = my_spec_type if my_spec_type else "未知"
        my_count = int(group["商品编码_KEY"].nunique()) if my_spec_type == "多规格商品" else 1
        anchor_candidates = group[group["是否锚定品"].map(text) == "是"].copy() if my_spec_type == "多规格商品" else pd.DataFrame()
        anchor_row = anchor_candidates.iloc[0] if not anchor_candidates.empty else group.iloc[0]
        my_anchor_code = id_text(anchor_row.get("商品编码_KEY"))
        my_anchor_name = text(anchor_row.get("城市商品名称"))
        my_anchor_price = num(anchor_row.get("我方售价_NUM"))

        competitor_multi_ids = []
        for value in group.get("匹配上的竞对多规格商品id", pd.Series(dtype=object)).tolist():
            for gid in split_pipe(value):
                gid = id_text(gid)
                if gid and gid in competitor_group_map and gid not in competitor_multi_ids:
                    competitor_multi_ids.append(gid)

        matched_competitor_skus = []
        for value in group.get("匹配上的竞对商品编码", pd.Series(dtype=object)).tolist():
            for sku in split_pipe(value):
                sku = id_text(sku)
                if sku and sku in competitor_sku_map and sku not in matched_competitor_skus:
                    matched_competitor_skus.append(sku)

        if my_spec_type == "多规格商品" and competitor_multi_ids:
            for gid in competitor_multi_ids:
                if (spuid, gid) in emitted:
                    continue
                emitted.add((spuid, gid))
                competitor_ctx = competitor_group_map.get(gid)
                if competitor_ctx is None:
                    continue
                competitor_count = competitor_ctx["count"]
                competitor_price_type = text(competitor_ctx["price_type"] or "多规格商品")
                competitor_anchor_row = competitor_ctx["anchor_row"]
                competitor_anchor_sku = id_text(competitor_anchor_row.get("竞对skuid_KEY")) if competitor_anchor_row is not None else ""
                competitor_anchor_name = text(competitor_anchor_row.get("竞对商品名称")) if competitor_anchor_row is not None else ""
                competitor_anchor_price = num(competitor_anchor_row.get("竞对售价_NUM")) if competitor_anchor_row is not None else None
                price_ratio = safe_div(competitor_anchor_price, my_anchor_price) if competitor_anchor_price is not None and my_anchor_price is not None else None

                if competitor_count > my_count:
                    sku_compare = "竞对SKU数更多"
                    conclusion = "竞对领先"
                    detail = f"规格结构=我方多规格，竞对多规格。先比较多规格商品组 SKU 数：竞对组 {competitor_count} 个，我方组 {my_count} 个，竞对规格更多，因此直接判定竞对领先。"
                elif competitor_count < my_count:
                    sku_compare = "我方SKU数更多"
                    conclusion = "我方领先"
                    detail = f"规格结构=我方多规格，竞对多规格。先比较多规格商品组 SKU 数：我方组 {my_count} 个，竞对组 {competitor_count} 个，我方规格更多，因此直接判定我方领先。"
                else:
                    sku_compare = "SKU数一致"
                    if my_anchor_price is None or competitor_anchor_price is None or my_anchor_price <= 0:
                        conclusion = "持平"
                        detail = f"规格结构=我方多规格，竞对多规格。双方多规格商品组 SKU 数都为 {my_count}，但锚定品售价缺失，当前先按 SKU 数一致暂记为持平。"
                    elif price_ratio < 0.8:
                        conclusion = "竞对领先"
                        detail = (
                            f"规格结构=我方多规格，竞对多规格。双方 SKU 数一致，继续比较锚定品售价；"
                            f"竞对锚定品售价 {fmt_money(competitor_anchor_price)}，我方锚定品售价 {fmt_money(my_anchor_price)}，"
                            f"竞对/我方={price_ratio:.2%}，低于 80%，判定竞对领先。"
                        )
                    elif price_ratio > 1.2:
                        conclusion = "我方领先"
                        detail = (
                            f"规格结构=我方多规格，竞对多规格。双方 SKU 数一致，继续比较锚定品售价；"
                            f"竞对锚定品售价 {fmt_money(competitor_anchor_price)}，我方锚定品售价 {fmt_money(my_anchor_price)}，"
                            f"竞对/我方={price_ratio:.2%}，高于 120%，判定我方领先。"
                        )
                    else:
                        conclusion = "持平"
                        detail = (
                            f"规格结构=我方多规格，竞对多规格。双方 SKU 数一致，继续比较锚定品售价；"
                            f"竞对锚定品售价 {fmt_money(competitor_anchor_price)}，我方锚定品售价 {fmt_money(my_anchor_price)}，"
                            f"竞对/我方={price_ratio:.2%}，处于 80%~120% 之间，判定持平。"
                        )

                rows.append([
                    spuid,
                    gid,
                    my_group_type,
                    competitor_price_type,
                    my_count,
                    competitor_count,
                    sku_compare,
                    my_anchor_code,
                    my_anchor_name,
                    round_money(my_anchor_price),
                    competitor_anchor_sku,
                    competitor_anchor_name,
                    round_money(competitor_anchor_price),
                    price_ratio,
                    conclusion,
                    detail,
                ])

        elif my_spec_type == "多规格商品" and matched_competitor_skus:
            competitor_product_ids = []
            for sku in matched_competitor_skus:
                comp_row = competitor_sku_map.get(sku)
                if comp_row is None:
                    continue
                gid = id_text(comp_row.get("竞对商品id_KEY"))
                if gid and gid not in competitor_product_ids:
                    competitor_product_ids.append(gid)
            for gid in competitor_product_ids:
                if (spuid, gid) in emitted:
                    continue
                emitted.add((spuid, gid))
                single_rows = [competitor_sku_map[sku] for sku in matched_competitor_skus if id_text(competitor_sku_map[sku].get("竞对商品id_KEY")) == gid]
                if not single_rows:
                    continue
                single_rows = sorted(single_rows, key=lambda r: (num(r.get("竞对售价_NUM")) if num(r.get("竞对售价_NUM")) is not None else 999999, id_text(r.get("竞对skuid_KEY"))))
                comp_row = single_rows[0]
                rows.append([
                    spuid,
                    gid,
                    my_group_type,
                    "单规格商品",
                    my_count,
                    1,
                    "我方SKU数更多",
                    my_anchor_code,
                    my_anchor_name,
                    round_money(my_anchor_price),
                    id_text(comp_row.get("竞对skuid_KEY")),
                    text(comp_row.get("竞对商品名称")),
                    round_money(num(comp_row.get("竞对售价_NUM"))),
                    safe_div(num(comp_row.get("竞对售价_NUM")), my_anchor_price) if num(comp_row.get("竞对售价_NUM")) is not None and my_anchor_price not in (None, 0) else None,
                    "我方领先",
                    f"规格结构=我方多规格，竞对单规格。按结构先验直接判定我方领先；我方组SKU数按 {my_count} 计，竞对单规格按 1 计。",
                ])

        elif my_spec_type != "多规格商品" and competitor_multi_ids:
            for gid in competitor_multi_ids:
                if (spuid, gid) in emitted:
                    continue
                emitted.add((spuid, gid))
                competitor_ctx = competitor_group_map.get(gid)
                if competitor_ctx is None:
                    continue
                competitor_count = competitor_ctx["count"]
                competitor_price_type = text(competitor_ctx["price_type"] or "多规格商品")
                competitor_anchor_row = competitor_ctx["anchor_row"]
                competitor_anchor_sku = id_text(competitor_anchor_row.get("竞对skuid_KEY")) if competitor_anchor_row is not None else ""
                competitor_anchor_name = text(competitor_anchor_row.get("竞对商品名称")) if competitor_anchor_row is not None else ""
                competitor_anchor_price = num(competitor_anchor_row.get("竞对售价_NUM")) if competitor_anchor_row is not None else None
                price_ratio = safe_div(competitor_anchor_price, my_anchor_price) if competitor_anchor_price is not None and my_anchor_price is not None else None
                rows.append([
                    spuid,
                    gid,
                    "单规格商品",
                    competitor_price_type,
                    1,
                    competitor_count,
                    "竞对SKU数更多",
                    my_anchor_code,
                    my_anchor_name,
                    round_money(my_anchor_price),
                    competitor_anchor_sku,
                    competitor_anchor_name,
                    round_money(competitor_anchor_price),
                    price_ratio,
                    "竞对领先",
                    f"规格结构=我方单规格，竞对多规格。按结构先验直接判定竞对领先；我方单规格按 1 个 SKU 计，竞对多规格组按 {competitor_count} 个 SKU 计。",
                ])

    rows.sort(key=lambda row: (row[0], row[1]))
    return headers, rows


def detail_columns(columns):
    columns = [c for c in columns if not c.startswith("_")]
    anchor_prefix = [
        "商品编码",
        "城市商品名称",
        "规格",
        "一级类目",
        "二级类目",
        "三级类目",
        "商品大类",
        "城市",
        "店型",
        "门店名称",
        "城市一级标签",
        "门店一级标签",
        "门店二级标签",
        "我方销量",
        "竞对销量",
    ]
    after_m = ["我方活动价", "竞对活动价", "最终活动价", "最终活动价2"]
    tail_cols = ["计算说明"]
    ordered = [c for c in anchor_prefix if c in columns] + [c for c in after_m if c in columns]
    ordered_set = set(ordered)
    ordered.extend([c for c in columns if c not in ordered_set and c not in tail_cols])
    ordered.extend([c for c in tail_cols if c in columns and c not in ordered])
    return ordered


def apply_detail_output_mask(detail: pd.DataFrame) -> pd.DataFrame:
    return detail.copy()


def main():
    WORK_DIR.mkdir(parents=True, exist_ok=True)
    xl = pd.ExcelFile(INPUT_FILE)
    if "我方基准值数据" in xl.sheet_names:
        sheet_name = "我方基准值数据"
    elif "门店数据" in xl.sheet_names:
        sheet_name = "门店数据"
    else:
        sheet_name = xl.sheet_names[0]
    raw = clean_columns(pd.read_excel(INPUT_FILE, sheet_name=sheet_name))
    competitor_full = clean_columns(pd.read_excel(INPUT_FILE, sheet_name="竞对匹配底表-完整口径")) if "竞对匹配底表-完整口径" in xl.sheet_names else pd.DataFrame()
    raw["商品编码"] = raw["商品编码"].map(code_text)
    raw = prepare_type4_context(raw)
    raw = prepare_type5_context(raw, competitor_full)
    records = [map_row(row) for _, row in raw.iterrows()]
    detail = pd.DataFrame(records)
    display_detail = apply_detail_output_mask(detail)
    multispec_analysis_headers, multispec_analysis_rows = build_multispec_analysis_rows(raw, competitor_full)

    public_cols = detail_columns(list(display_detail.columns))
    detail_rows = display_detail[public_cols].where(pd.notna(display_detail[public_cols]), None).values.tolist()

    result_headers = [
        "七种活动价类型", "一级标签/一级分类", "二级标签/二级分类", "SKU数", "交易额", "销量", "原补贴额", "新补贴额", "补贴额变化",
        "原补贴率", "新补贴率", "补贴率变化", "原净利润", "新净利润", "净利润变化", "原净利率", "新净利率", "净利率变化"
    ]
    result_rows = aggregate(detail, ["七种类型", "门店一级标签", "门店二级标签"])
    competitor_headers = [
        "七种活动价类型", "一级标签/一级分类", "二级标签/二级分类", "SKU数", "我方交易额", "竞对交易额", "竞对交易额领先值",
        "我方销量", "竞对销量", "竞对销量领先值", "原补贴额", "新补贴额", "补贴额变化",
        "原补贴率", "新补贴率", "补贴率变化", "原净利润", "新净利润", "净利润变化", "原净利率", "新净利率", "净利率变化"
    ]
    competitor_detail = detail[detail["竞对有效同品状态"] == "竞对有有效同品"].copy()
    competitor_rows = aggregate_competitor(competitor_detail, ["七种类型", "门店一级标签", "门店二级标签"])

    summary_headers = result_headers
    summary_rows = result_rows

    primary_rows = distribution(detail, "门店一级标签")
    price_factor_rows = distribution(detail.assign(价格系数分布=detail["价格系数"].map(lambda x: "" if pd.isna(x) else str(x))), "价格系数分布")
    bottom_rows = distribution(detail.assign(底线值=detail["门店常规净利率底线值"].map(lambda x: "" if pd.isna(x) else f"{x:.0%}")), "底线值")
    longtail_rows = distribution(detail.assign(触发上限=detail["_触发门店长尾补贴率上限托底"]), "触发上限")

    source_count = len(raw)
    calc_count = int((detail["计算状态"] == "已计算").sum())
    data_quality_rows = [
        ["门店活动价文件原始行数", source_count],
        ["城市基准值文件原始行数", source_count],
        ["最终测算明细行数", len(detail)],
        ["是否存在输出行数膨胀", "否" if len(detail) == source_count else "是"],
        ["进入活动价测算 SKU 数", len(detail)],
        ["进入门店引流活动价测算 SKU 数", int((detail["门店一级标签"] == "门店引流").sum())],
        ["进入门店常规活动价测算 SKU 数", int((detail["门店一级标签"] == "门店常规").sum())],
        ["进入门店长尾活动价测算 SKU 数", int((detail["门店一级标签"] == "门店长尾").sum())],
        ["已计算 SKU 数", calc_count],
        ["未计算 SKU 数", len(detail) - calc_count],
        ["竞对疑似非同品 SKU 数", int((detail["竞对数据有但疑似非同品"] == "是").sum())],
        ["价格系数规则来源", "Prompt 内置固定价格系数表"],
        ["门店引流触发净利率底线托底 SKU 数", int((detail["_触发门店引流净利率底线托底"] == "是").sum())],
        ["门店常规触发净利率底线托底 SKU 数", int((detail["_触发门店常规净利率底线托底"] == "是").sum())],
        ["门店长尾触发净利率底线托底 SKU 数", int((detail["_触发门店长尾净利率底线托底"] == "是").sum())],
        ["门店长尾触发补贴率15%上限托底 SKU 数", int((detail["_触发门店长尾补贴率上限托底"] == "是").sum())],
        ["竞对强领先低价0.5系数 SKU 数", int((detail["_竞对强领先低价05"] == "是").sum())],
        ["城市常规分层是否仅适用于城市一级标签=城市常规", "是"],
        ["测算明细是否包含门店长尾价格位置", "是"],
        ["测算明细是否包含门店长尾补贴率15%上限价", "是"],
        ["门店常规净利率底线值是否按门店二级标签 × 我方售价区间匹配", "是"],
        ["多规格商品分析行数", len(multispec_analysis_rows)],
    ]

    field_quality_rows = [
        ["商圈竞对售价_识别值", "竞对售价", int(raw.get("竞对售价").notna().sum()) if "竞对售价" in raw else 0],
        ["商圈竞对活动价_识别值", "竞对活动价", int(raw.get("竞对活动价").notna().sum()) if "竞对活动价" in raw else 0],
        ["商圈竞对销量_识别值", "竞对销量", int(raw.get("竞对销量").notna().sum()) if "竞对销量" in raw else 0],
        ["我方订单量_识别值", "我方订单量", int(raw.get("我方订单量").notna().sum()) if "我方订单量" in raw else 0],
    ]

    questionable = detail[detail["竞对数据有但疑似非同品"] == "是"][
        ["商品编码", "城市商品名称", "门店名称", "我方售价", "商圈竞对售价_识别值", "竞对售价/我方售价", "商圈竞对活动价_识别值", "商圈竞对销量_识别值"]
    ]

    rules_rows = [
        ["输入文件", f"本次源文件为{INPUT_FILE.name}，Sheet={sheet_name}，需同时包含城市基准与门店活动价字段。"],
        ["门店一级标签", "城市引流直接判门店引流；城市常规先判门店引流，再判门店常规，剩余为门店长尾；其他城市标签为门店长尾。"],
        ["门店引流-竞对强领先", "门店一级标签=门店引流时，竞对强领先按领先值和售价区间匹配价格系数；当0<我方售价<=3且竞对销量领先>=20时，重度和中度强领先均使用0.5系数，基础活动价=竞对活动价*0.5；最终活动价=max(基础活动价,引流净利率底线活动价)。"],
        ["门店引流-双方焦灼", "门店一级标签=门店引流且识别为双方焦灼时，统一计算销量差=竞对商品组销量-我方商品组销量，并按竞对领先>=10、竞对领先0~9、我方领先0~9、我方领先>=10四档销量关系及七档我方售价取焦灼系数；基础活动价=最终匹配竞对活动价*焦灼系数。该规则覆盖旧焦灼直接价、减0.01/0.03元及多规格焦灼公式；最终活动价仍执行引流净利率底线。"],
        ["我方弱/强领先-竞对活动价减0.01", "类型1、3、4、5只要商品组竞争状态为我方弱领先或我方强领先且存在严格匹配竞对SKU，基础活动价=max(最终匹配竞对活动价-0.01元,0.01元)；不再与我方原活动价取高，不直接等于竞对活动价，也不按补贴率反推。之后仍执行门店引流、常规或长尾对应兜底。"],
        ["门店引流底线价", "引流净利率底线活动价=我方售价*引流净利率底线值+我方进价+单品综合费用；最终活动价=max(基础活动价,引流净利率底线活动价)。"],
        ["门店常规基础活动价", "门店常规中，竞对低价均势/竞对低价我方领先/同价竞对领先/同价均势/同价我方领先/我方低价均势/我方低价领先统一改为竞对活动价-0.01元；我方低价竞对领先改为max(我方活动价,竞对活动价*0.97)；我方独有高价高销改为竞对活动价-0.01元，若竞对活动价为空则回退我方活动价。"],
        ["门店常规底线值", "按门店二级标签 × 我方售价区间矩阵匹配，前9个竞对标签为0/1/3/5/7%，4个我方独有标签为1/5/7/8/9%。"],
        ["门店常规底线价", "门店常规净利率底线价=我方售价*门店常规净利率底线值+我方进价+单品综合费用。"],
        ["门店长尾保护", "门店长尾净利率底线价=我方售价*门店长尾净利率底线值+我方进价+单品综合费用；补贴率15%上限价=我方售价*0.85；最终活动价=max(基础活动价, 门店长尾净利率底线价, 补贴率15%上限价)。"],
        ["七种类型状态", "当前七种类型中，第1/2/3/4/5/6/7类都已同步到执行逻辑；其中第5类已覆盖 5-A / 5-B / 5-C / 5-D。"],
        ["多规格前置规则", "多规格前置规则只用于分类完成后的执行层修正，只修正锚定品比价基础，不直接改变第4类和第5类的分类结果。"],
        ["第4类多规格×竞对单规格", "第4类先按组销量识别竞对强领先/弱领先/焦灼/我方领先，再按同售价/异售价及锚定品是否命中拆分为第4类-A/B1/B2/B3；锚定品、直接对标品、其他非对标品分别按第四类规则测算。其他非对标品不再按锚定品净利率加点，改为按竞对对标品活动价补贴率减点回收；若对标品补贴率缺失，则按10%补贴率兜底。"],
        ["第5类-A/B/C/D", "当前版本已同步第5类全量执行逻辑：5-A=同售价×同售价，5-B=同售价×异售价，5-C=异售价×同售价，5-D=异售价×异售价。锚定品按各子类型规则执行价格动作，非锚定直接对标品平价对标；其他非对标品统一按参考竞对对标品活动价补贴率减点回收利润，若拿不到可参考对标品补贴率，则按10%补贴率兜底。第6类与第7类不存在非对标品补贴率回收公式。"],
        ["最终活动价2", "最终活动价2=min(最终活动价, 我方售价)。调价结果、新补贴额、新净利润、新净利率均按最终活动价2计算。"],
        ["计算说明", "测算明细最后一列为计算说明，按第1步到第6步文字展示最终活动价2从标签识别、基础活动价、托底或上限价、最终活动价到封顶比较的完整过程。即使当前商品不是严格一对一对标，只要系统内部实际借用了锚定品、直接对标品或参考竞对品完成测算，也必须完整展示参考来源、参考补贴率或价格基准、减点规则与最终推导过程。"],
        ["多规格商品分析", "sheet“多规格商品分析”当前覆盖三类结构：我方单规格×竞对多规格、我方多规格×竞对单规格、我方多规格×竞对多规格。O列结论规则：我方单规格×竞对多规格，直接判竞对领先；我方多规格×竞对单规格，直接判我方领先；我方多规格×竞对多规格时，若竞对 SKU 数比我方多，则判竞对领先；若 SKU 数一致且竞对锚定品售价显著低于我方，则判竞对领先；若 SKU 数一致且锚定品售价近似，则判持平；其余情况判我方领先。"],
        ["多规格商品分析-显著低于", "当双方 SKU 数一致时，若竞对锚定品售价 / 我方锚定品售价 < 80%，判定竞对领先；若 > 120%，判定我方领先。"],
        ["多规格商品分析-持平口径", "当双方多规格商品组 SKU 数一致，且竞对锚定品售价 / 我方锚定品售价处于 80%~120% 之间时，按锚定品售价基本近似处理，判定双方持平。"],
        ["疑似非同品", "仅当竞对售价/我方售价>1.2或<0.8，且竞对售价与我方售价绝对差值>1元时，才按竞对无有效同品处理。"],
        ["单品综合费用", "北京：单品综合费用=min(我方售价*30%, 12.6元)；天津：单品综合费用=min(我方售价*30%, 11.2元)。其他城市：单品综合费用=min(我方售价*30%, 11.2元)。"],
        ["经营测算", "原净利率=（我方活动价-我方进价-单品综合费用）/我方售价；新净利率=（最终活动价2-我方进价-单品综合费用）/我方售价。"],
    ]

    payload = {
        "sheets": {
            "测算明细": [public_cols, detail_rows],
            "结果测算": [result_headers, result_rows],
            "竞对分析": [competitor_headers, competitor_rows],
            "汇总": [summary_headers, summary_rows],
            "多规格商品分析": [multispec_analysis_headers, multispec_analysis_rows],
            "门店一级标签分布": [["门店一级标签", "SKU数", "交易额", "新净利润"], primary_rows],
            "价格系数分布": [["价格系数", "SKU数", "交易额", "新净利润"], price_factor_rows],
            "门店常规净利率底线分布": [["门店常规净利率底线值", "SKU数", "交易额", "新净利润"], bottom_rows],
            "门店长尾补贴率上限分布": [["是否触发补贴率15%上限托底", "SKU数", "交易额", "新净利润"], longtail_rows],
            "数据质检": [["检查项", "结果"], data_quality_rows],
            "竞对字段识别质检": [["标准字段", "识别来源字段", "非空数量"], field_quality_rows],
            "竞对疑似非同品": [list(questionable.columns), questionable.where(pd.notna(questionable), None).values.tolist()],
            "规则说明": [["规则项", "说明"], rules_rows],
        },
        "meta": {
            "rows": len(detail),
            "calculated": calc_count,
            "traffic": int((detail["门店一级标签"] == "门店引流").sum()),
            "trafficBottomTriggered": int((detail["_触发门店引流净利率底线托底"] == "是").sum()),
            "regular": int((detail["门店一级标签"] == "门店常规").sum()),
            "longtail": int((detail["门店一级标签"] == "门店长尾").sum()),
            "regularBottomTriggered": int((detail["_触发门店常规净利率底线托底"] == "是").sum()),
            "longtailBottomTriggered": int((detail["_触发门店长尾净利率底线托底"] == "是").sum()),
            "longtailCapTriggered": int((detail["_触发门店长尾补贴率上限托底"] == "是").sum()),
            "suspected": int((detail["竞对数据有但疑似非同品"] == "是").sum()),
            "strong_lead_low_price_factor_05": int((detail["_竞对强领先低价05"] == "是").sum()),
            "multispecAnalysisRows": len(multispec_analysis_rows),
        },
    }
    payload = json_safe(payload)
    OUT_JSON.write_text(json.dumps(payload, ensure_ascii=False, allow_nan=False), encoding="utf-8")
    print(json.dumps(payload["meta"], ensure_ascii=False))


if __name__ == "__main__":
    main()
