from __future__ import annotations

from collections import defaultdict
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from build_spu_inflow_match_detail import (
    ALL_STORES,
    COMPETITOR_GROUP_SHEETS,
    GroupProfile,
    OUR_GROUP_SHEET,
    WORKBOOK_PATH,
    build_competitor_group_products,
    build_name_reverse,
    build_our_candidates,
    build_our_product_group_map,
    build_reverse_relation_maps,
    build_token_freq_by_spu,
    clean_text,
    is_specialized_spu,
    load_all_data,
    make_group_profiles,
    match_to_our_group,
    norm_id,
    quota,
    sub_spu_review,
)


ROOT = Path(__file__).resolve().parents[2]

INFLOW_SHEET = "SPU引流商品组匹配明细"
REGULAR_SHEET = "SPU常规商品组匹配明细"
MARKET_SUMMARY_SHEET = "全量SPU主承接品汇总"
ALL_ROLE_SHEET = "全量四门店商品组角色"
OUR_ROLE_SHEET = "全量我方商品组角色"
ROLE_SUMMARY_SHEET = "全量SPU角色汇总"

ROLE_ORDER = {"SPU引流商品组": 1, "SPU常规商品组": 2, "SPU长尾商品组": 3, "下线商品组": 9}
BASE_GROUP_SHEETS = [OUR_GROUP_SHEET, *COMPETITOR_GROUP_SHEETS.values()]

HEADER_FILL = PatternFill("solid", fgColor="008575")
HEADER_FONT = Font(color="FFFFFF", bold=True)
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=False)
BODY_ALIGN = Alignment(vertical="center", wrap_text=False)

WIDTH_MAP = {
    "门店品牌": 10,
    "商品组编码": 18,
    "市场来源商品组编码": 18,
    "商品组编码类型": 16,
    "市场来源商品组编码类型": 16,
    "商品组类型": 14,
    "市场来源商品组类型": 14,
    "大类": 10,
    "一级分类": 14,
    "二级分类": 16,
    "三级分类": 18,
    "SPU标签": 18,
    "细分SPU": 20,
    "市场来源细分SPU": 20,
    "商品名称": 28,
    "展示商品名称": 32,
    "市场来源商品组名称": 32,
    "展示商品规格": 26,
    "市场来源商品组规格": 26,
    "销量": 12,
    "交易额": 14,
    "补贴率": 12,
    "本店商品组角色": 18,
    "商品角色": 18,
    "市场候选角色": 18,
    "本店角色判断说明": 48,
    "商品角色判断过程": 64,
    "我方匹配商品组编码": 18,
    "我方匹配商品组名称": 24,
    "我方匹配细分SPU": 20,
    "我方匹配方式": 18,
    "我方匹配详情": 70,
    "细分SPU一致性": 16,
    "细分SPU复核说明": 48,
    "最终引流选择说明": 50,
    "最终常规选择说明": 50,
    "是否最终SPU引流商品组": 18,
    "是否最终SPU常规商品组": 18,
    "最终商品组角色": 18,
}


def group_display_name(profile: GroupProfile) -> str:
    return clean_text(profile.name)


def group_display_spec(profile: GroupProfile) -> str:
    return clean_text(profile.spec)


def local_role_maps(
    profiles_by_store: dict[str, dict[str, GroupProfile]]
) -> tuple[dict[tuple[str, str], dict[str, object]], dict[str, int]]:
    role_map: dict[tuple[str, str], dict[str, object]] = {}
    our_quota_by_spu: dict[str, int] = {}

    for store, profiles in profiles_by_store.items():
        by_spu: dict[str, list[GroupProfile]] = defaultdict(list)
        for profile in profiles.values():
            by_spu[profile.spu].append(profile)

        for spu, items in by_spu.items():
            active = [item for item in items if item.online]
            active_count = len(active)
            q = quota(active_count)
            ranked = sorted(active, key=lambda item: (item.sales, item.trade), reverse=True)
            inflow_codes = {item.code for item in ranked[:q]}
            regular_codes = {item.code for item in ranked[q : q * 2]}

            if store == "我方":
                our_quota_by_spu[spu] = q

            for idx, item in enumerate(ranked, start=1):
                if item.code in inflow_codes:
                    role = "SPU引流商品组"
                elif item.code in regular_codes:
                    role = "SPU常规商品组"
                else:
                    role = "SPU长尾商品组"

                role_map[(store, item.code)] = {
                    "本店商品组角色": role,
                    "本店角色排序": idx,
                    "SPU内本店商品组数量": active_count,
                    "SPU内本店单层名额": q,
                    "本店角色判断说明": (
                        f"门店={store}；SPU={spu}；本店有效商品组数={active_count}；"
                        f"单层名额=ceil({active_count}*10%+1)={q}；"
                        f"按销量降序、交易额降序排序后，本组位次={idx}；"
                        f"前{q}个为SPU引流商品组，接下来的{q}个为SPU常规商品组，其余为SPU长尾商品组；"
                        f"当前判定为{role}。"
                    ),
                }

            for item in items:
                if not item.online:
                    role_map[(store, item.code)] = {
                        "本店商品组角色": "下线商品组",
                        "本店角色排序": "",
                        "SPU内本店商品组数量": active_count,
                        "SPU内本店单层名额": q,
                        "本店角色判断说明": (
                            f"门店={store}；SPU={spu}；当前商品组未上线，"
                            "不参与本店引流/常规/长尾分层。"
                        ),
                    }
    return role_map, our_quota_by_spu


def build_market_rows(
    target_role: str,
    profiles_by_store: dict[str, dict[str, GroupProfile]],
    role_map: dict[tuple[str, str], dict[str, object]],
    match_context: dict[str, object],
) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    for store in ALL_STORES:
        profiles = profiles_by_store[store]
        for profile in profiles.values():
            meta = role_map.get((store, profile.code))
            if meta is None or meta["本店商品组角色"] != target_role:
                continue
            rows.append(
                {
                    "大类": clean_text(profile.raw.get("大类")),
                    "一级分类": clean_text(profile.raw.get("一级分类")),
                    "二级分类": clean_text(profile.raw.get("二级分类")),
                    "三级分类": clean_text(profile.raw.get("三级分类")),
                    "SPU标签": profile.spu,
                    "市场候选角色": target_role,
                    "市场来源细分SPU": profile.sub_spu,
                    "门店品牌": store,
                    "市场来源商品组编码": profile.code,
                    "市场来源商品组编码类型": profile.code_type,
                    "市场来源商品组类型": profile.group_type,
                    "市场来源商品组名称": group_display_name(profile),
                    "市场来源商品组规格": group_display_spec(profile),
                    "市场来源销量": profile.sales,
                    "市场来源交易额": profile.trade,
                    "市场来源补贴率": profile.subsidy_rate,
                    "SPU内本店商品组数量": meta["SPU内本店商品组数量"],
                    "SPU内本店单层名额": meta["SPU内本店单层名额"],
                    "SPU内本店排序": meta["本店角色排序"],
                    "本店角色判断说明": meta["本店角色判断说明"],
                }
            )

    rows.sort(key=lambda row: (float(row["市场来源销量"] or 0), float(row["市场来源交易额"] or 0)), reverse=True)
    for index, row in enumerate(rows, start=1):
        row["市场排序"] = index

    by_spu_order: dict[str, int] = defaultdict(int)
    for row in rows:
        spu = clean_text(row["SPU标签"])
        by_spu_order[spu] += 1
        row["SPU内市场排序"] = by_spu_order[spu]

        match_code, match_name, match_method, match_detail = match_to_our_group(
            row=row,
            our_candidates_by_spu=match_context["our_candidates_by_spu"],
            our_profiles=match_context["our_profiles"],
            competitor_profile_map=match_context["competitor_profiles"],
            competitor_group_products=match_context["competitor_group_products"],
            le_reverse=match_context["le_reverse"],
            le_raw_reverse=match_context["le_raw_reverse"],
            name_reverse=match_context["name_reverse"],
            token_freq_by_spu=match_context["token_freq_by_spu"],
        )
        row["我方匹配商品组编码"] = match_code
        row["我方匹配商品组名称"] = match_name
        row["我方匹配方式"] = match_method
        row["我方匹配详情"] = match_detail
        matched_profile = match_context["our_profiles"].get(norm_id(match_code))
        row["我方匹配细分SPU"] = matched_profile.sub_spu if matched_profile else ""
        review_status, review_note = sub_spu_review(
            formal_spu=spu,
            market_sub_spu=clean_text(row.get("市场来源细分SPU")),
            our_sub_spu=clean_text(row.get("我方匹配细分SPU")),
            match_method=match_method,
        )
        row["细分SPU一致性"] = review_status
        row["细分SPU复核说明"] = review_note

    return rows


def final_scan(
    rows: list[dict[str, object]],
    our_quota_by_spu: dict[str, int],
    final_flag_col: str,
    final_explain_col: str,
    blocked_by_spu: dict[str, set[str]] | None = None,
) -> tuple[list[dict[str, object]], dict[str, set[str]]]:
    selected_by_spu: dict[str, set[str]] = defaultdict(set)
    blocked_by_spu = blocked_by_spu or {}

    for row in rows:
        spu = clean_text(row["SPU标签"])
        q = our_quota_by_spu.get(spu, 0)
        code = norm_id(row.get("我方匹配商品组编码"))
        blocked = blocked_by_spu.get(spu, set())

        if q <= 0:
            row[final_flag_col] = "否"
            row[final_explain_col] = f"我方SPU={spu}下无上线商品组，名额为0。"
            continue
        if not code:
            row[final_flag_col] = "否"
            row[final_explain_col] = "未找到可承接的我方商品组，不进入最终角色。"
            continue
        if code in blocked:
            row[final_flag_col] = "否"
            row[final_explain_col] = f"我方商品组{code}已被更高优先级角色占用，本行跳过。"
            continue
        if len(selected_by_spu[spu]) >= q:
            row[final_flag_col] = "否"
            row[final_explain_col] = f"我方SPU={spu}该层名额已满（{q}个），本行停止选入。"
            continue
        if code in selected_by_spu[spu]:
            row[final_flag_col] = "否"
            row[final_explain_col] = f"我方商品组{code}已在更高销量候选中入选，本行不重复选入。"
            continue

        selected_by_spu[spu].add(code)
        row[final_flag_col] = "是"
        row[final_explain_col] = (
            f"按SPU={spu}的{clean_text(row['市场候选角色'])}市场候选池从高销量向下扫描，"
            f"本行为该层第{len(selected_by_spu[spu])}个选入我方商品组{code}。"
        )

    return rows, selected_by_spu


def order_market_rows(rows: list[dict[str, object]]) -> list[dict[str, object]]:
    return sorted(
        rows,
        key=lambda row: (
            clean_text(row.get("SPU标签")),
            ROLE_ORDER.get(clean_text(row.get("市场候选角色")), 9),
            -float(row.get("市场来源销量") or 0),
            -float(row.get("市场来源交易额") or 0),
            clean_text(row.get("门店品牌")),
        ),
    )


def build_all_role_rows(
    profiles_by_store: dict[str, dict[str, GroupProfile]],
    role_map: dict[tuple[str, str], dict[str, object]],
) -> list[dict[str, object]]:
    rows: list[dict[str, object]] = []
    for store in ALL_STORES:
        for profile in profiles_by_store[store].values():
            meta = role_map[(store, profile.code)]
            rows.append(
                {
                    "门店品牌": store,
                    "商品组编码": profile.code,
                    "商品组编码类型": profile.code_type,
                    "商品组类型": profile.group_type,
                    "大类": clean_text(profile.raw.get("大类")),
                    "一级分类": clean_text(profile.raw.get("一级分类")),
                    "二级分类": clean_text(profile.raw.get("二级分类")),
                    "三级分类": clean_text(profile.raw.get("三级分类")),
                    "SPU标签": profile.spu,
                    "细分SPU": profile.sub_spu,
                    "展示商品名称": group_display_name(profile),
                    "展示商品规格": group_display_spec(profile),
                    "销量": profile.sales,
                    "交易额": profile.trade,
                    "补贴率": profile.subsidy_rate,
                    "商品角色": meta["本店商品组角色"],
                    "本店角色判断说明": meta["本店角色判断说明"],
                }
            )
    return sorted(
        rows,
        key=lambda row: (
            clean_text(row["SPU标签"]),
            ROLE_ORDER.get(clean_text(row["商品角色"]), 9),
            -float(row["销量"] or 0),
            -float(row["交易额"] or 0),
            clean_text(row["门店品牌"]),
        ),
    )


def build_our_role_rows(
    our_profiles: dict[str, GroupProfile],
    role_map: dict[tuple[str, str], dict[str, object]],
    selected_inflow: dict[str, set[str]],
    selected_regular: dict[str, set[str]],
) -> tuple[list[dict[str, object]], dict[str, dict[str, object]]]:
    rows: list[dict[str, object]] = []
    update_map: dict[str, dict[str, object]] = {}

    for code, profile in our_profiles.items():
        meta = role_map.get(("我方", code))
        if meta is None:
            if profile.online:
                raise KeyError(("我方", code))
            meta = {
                "本店商品组角色": "下线商品组",
                "本店角色排序": "",
                "SPU内本店商品组数量": 0,
                "SPU内本店单层名额": 0,
                "本店角色判断说明": (
                    f"门店=我方；SPU={profile.spu}；本店无上线商品组，"
                    "不参与容量排名及引流、常规、长尾名额。"
                ),
            }
        spu = profile.spu
        is_inflow = code in selected_inflow.get(spu, set())
        is_regular = code in selected_regular.get(spu, set())
        if not profile.online:
            final_role = "下线商品组"
        elif is_inflow:
            final_role = "SPU引流商品组"
        elif is_regular:
            final_role = "SPU常规商品组"
        else:
            final_role = "SPU长尾商品组"

        process = (
            f"SPU={spu}；本店角色={meta['本店商品组角色']}；"
            f"本店有效商品组数={meta['SPU内本店商品组数量']}；"
            f"单层名额=ceil({meta['SPU内本店商品组数量']}*10%+1)={meta['SPU内本店单层名额']}；"
            f"本店排序={meta['本店角色排序'] or '下线未参与'}；"
            f"最终是否入选SPU引流商品组={'是' if is_inflow else '否'}；"
            f"最终是否入选SPU常规商品组={'是' if is_regular else '否'}；"
            f"最终角色={final_role}。"
        )
        if final_role == "SPU长尾商品组":
            process += " 未进入最终引流或常规名额，因此归为SPU长尾商品组。"
        elif final_role == "下线商品组":
            process += " 当前商品组未上线，不参与活动价策略角色测算。"

        row = {
            "门店品牌": "我方",
            "商品组编码": code,
            "商品组编码类型": profile.code_type,
            "商品组类型": profile.group_type,
            "大类": clean_text(profile.raw.get("大类")),
            "一级分类": clean_text(profile.raw.get("一级分类")),
            "二级分类": clean_text(profile.raw.get("二级分类")),
            "三级分类": clean_text(profile.raw.get("三级分类")),
            "SPU标签": spu,
            "细分SPU": profile.sub_spu,
            "展示商品名称": group_display_name(profile),
            "展示商品规格": group_display_spec(profile),
            "销量": profile.sales,
            "交易额": profile.trade,
            "补贴率": profile.subsidy_rate,
            "本店商品组角色": meta["本店商品组角色"],
            "本店角色判断说明": meta["本店角色判断说明"],
            "是否最终SPU引流商品组": "是" if is_inflow else "否",
            "是否最终SPU常规商品组": "是" if is_regular else "否",
            "最终商品组角色": final_role,
            "商品角色判断过程": process,
        }
        rows.append(row)
        update_map[code] = {
            "本店商品组角色": meta["本店商品组角色"],
            "本店角色判断说明": meta["本店角色判断说明"],
            "是否最终SPU引流商品组": row["是否最终SPU引流商品组"],
            "是否最终SPU常规商品组": row["是否最终SPU常规商品组"],
            "最终商品组角色": final_role,
            "商品角色判断过程": process,
        }

    rows = sorted(
        rows,
        key=lambda row: (
            clean_text(row["SPU标签"]),
            ROLE_ORDER.get(clean_text(row["最终商品组角色"]), 9),
            -float(row["销量"] or 0),
            -float(row["交易额"] or 0),
        ),
    )
    return rows, update_map


def build_role_summary(rows: list[dict[str, object]]) -> list[dict[str, object]]:
    acc: dict[tuple[str, str, str], dict[str, float]] = defaultdict(lambda: {"商品组数": 0, "销量": 0.0, "交易额": 0.0, "补贴额": 0.0})
    for row in rows:
        key = (clean_text(row["门店品牌"]), clean_text(row["SPU标签"]), clean_text(row["商品角色"]))
        trade = float(row["交易额"] or 0)
        subsidy_rate = row.get("补贴率")
        subsidy = trade * float(subsidy_rate) if subsidy_rate not in {"", None} else 0.0
        acc[key]["商品组数"] += 1
        acc[key]["销量"] += float(row["销量"] or 0)
        acc[key]["交易额"] += trade
        acc[key]["补贴额"] += subsidy

    out: list[dict[str, object]] = []
    for (store, spu, role), item in sorted(acc.items(), key=lambda kv: (kv[0][1], kv[0][0], ROLE_ORDER.get(kv[0][2], 9))):
        trade = item["交易额"]
        out.append(
            {
                "门店品牌": store,
                "SPU标签": spu,
                "商品角色": role,
                "商品组数": item["商品组数"],
                "销量": round(item["销量"], 2),
                "交易额": round(trade, 2),
                "加权补贴额": round(item["补贴额"], 2),
                "加权补贴率": item["补贴额"] / trade if trade else "",
            }
        )
    return out


def rows_to_df(rows: list[dict[str, object]]) -> pd.DataFrame:
    return pd.DataFrame(rows).fillna("")


def normalize_group_sheet(df: pd.DataFrame, updates: dict[str, dict[str, object]], include_final: bool) -> pd.DataFrame:
    out = df.copy()
    if "final_spu" in out.columns:
        out = out.drop(columns=["final_spu"])
    role_cols = ["本店商品组角色", "本店角色判断说明"]
    final_cols = ["是否最终SPU引流商品组", "是否最终SPU常规商品组", "最终商品组角色", "商品角色判断过程"]
    for col in role_cols + final_cols:
        if col in out.columns:
            out = out.drop(columns=[col])

    out["本店商品组角色"] = out["商品组编码"].map(lambda x: clean_text(updates.get(norm_id(x), {}).get("本店商品组角色")))
    out["本店角色判断说明"] = out["商品组编码"].map(lambda x: clean_text(updates.get(norm_id(x), {}).get("本店角色判断说明")))
    if include_final:
        out["是否最终SPU引流商品组"] = out["商品组编码"].map(lambda x: clean_text(updates.get(norm_id(x), {}).get("是否最终SPU引流商品组")))
        out["是否最终SPU常规商品组"] = out["商品组编码"].map(lambda x: clean_text(updates.get(norm_id(x), {}).get("是否最终SPU常规商品组")))
        out["最终商品组角色"] = out["商品组编码"].map(lambda x: clean_text(updates.get(norm_id(x), {}).get("最终商品组角色")))
        out["商品角色判断过程"] = out["商品组编码"].map(lambda x: clean_text(updates.get(norm_id(x), {}).get("商品角色判断过程")))
    return out.fillna("")


def write_sheet(ws, df: pd.DataFrame) -> None:
    headers = list(df.columns)
    if ws.max_column > len(headers):
        ws.delete_cols(len(headers) + 1, ws.max_column - len(headers))
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(1, col_idx, header)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = HEADER_ALIGN
        ws.column_dimensions[get_column_letter(col_idx)].width = WIDTH_MAP.get(header, 14)

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        for col_idx, value in enumerate(row, start=1):
            cell = ws.cell(row_idx, col_idx, None if pd.isna(value) else value)
            cell.alignment = BODY_ALIGN
            header = headers[col_idx - 1]
            if header in {"销量", "市场来源销量", "商品组数", "市场排序", "SPU内市场排序", "SPU内本店排序", "SPU内本店商品组数量", "SPU内本店单层名额"} and value not in {"", None}:
                cell.number_format = "#,##0"
            elif header in {"交易额", "市场来源交易额", "加权补贴额"} and value not in {"", None}:
                cell.number_format = "#,##0.00"
            elif header in {"补贴率", "市场来源补贴率", "加权补贴率"} and value not in {"", None}:
                cell.number_format = "0.00%"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 24
    for row_idx in range(2, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 20


def replace_sheet(wb, sheet_name: str, df: pd.DataFrame) -> None:
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    write_sheet(ws, df)


def main() -> None:
    our_product_df, competitor_product_dfs, our_group_df, competitor_group_dfs = load_all_data()
    product_to_group, our_group_products = build_our_product_group_map(our_product_df, our_group_df)
    competitor_group_products = {store: build_competitor_group_products(df) for store, df in competitor_product_dfs.items()}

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
    profiles_by_store: dict[str, dict[str, GroupProfile]] = {"我方": our_profiles, **competitor_profiles}

    our_candidates_by_spu = build_our_candidates(our_profiles)
    token_freq_by_spu = build_token_freq_by_spu(our_candidates_by_spu)
    le_reverse, le_raw_reverse = build_reverse_relation_maps(our_group_df, our_product_df, product_to_group)
    name_reverse = build_name_reverse(our_candidates_by_spu)
    role_map, our_quota_by_spu = local_role_maps(profiles_by_store)

    match_context = {
        "our_candidates_by_spu": our_candidates_by_spu,
        "our_profiles": our_profiles,
        "competitor_profiles": competitor_profiles,
        "competitor_group_products": competitor_group_products,
        "le_reverse": le_reverse,
        "le_raw_reverse": le_raw_reverse,
        "name_reverse": name_reverse,
        "token_freq_by_spu": token_freq_by_spu,
    }

    inflow_rows = build_market_rows("SPU引流商品组", profiles_by_store, role_map, match_context)
    inflow_rows, selected_inflow = final_scan(
        rows=inflow_rows,
        our_quota_by_spu=our_quota_by_spu,
        final_flag_col="是否进入最终我方SPU引流商品组",
        final_explain_col="最终引流选择说明",
    )
    inflow_rows = order_market_rows(inflow_rows)

    regular_rows = build_market_rows("SPU常规商品组", profiles_by_store, role_map, match_context)
    regular_rows, selected_regular = final_scan(
        rows=regular_rows,
        our_quota_by_spu=our_quota_by_spu,
        final_flag_col="是否进入最终我方SPU常规商品组",
        final_explain_col="最终常规选择说明",
        blocked_by_spu=selected_inflow,
    )
    regular_rows = order_market_rows(regular_rows)

    all_role_rows = build_all_role_rows(profiles_by_store, role_map)
    our_role_rows, our_update_map = build_our_role_rows(our_profiles, role_map, selected_inflow, selected_regular)

    competitor_update_maps: dict[str, dict[str, dict[str, object]]] = {}
    for store in COMPETITOR_GROUP_SHEETS:
        updates: dict[str, dict[str, object]] = {}
        for code in competitor_profiles[store]:
            updates[code] = {
                "本店商品组角色": role_map[(store, code)]["本店商品组角色"],
                "本店角色判断说明": role_map[(store, code)]["本店角色判断说明"],
            }
        competitor_update_maps[store] = updates

    market_summary_rows = []
    for row in inflow_rows:
        copied = dict(row)
        copied["最终是否入选"] = copied.pop("是否进入最终我方SPU引流商品组", "")
        copied["最终选择说明"] = copied.pop("最终引流选择说明", "")
        market_summary_rows.append(copied)
    for row in regular_rows:
        copied = dict(row)
        copied["最终是否入选"] = copied.pop("是否进入最终我方SPU常规商品组", "")
        copied["最终选择说明"] = copied.pop("最终常规选择说明", "")
        market_summary_rows.append(copied)
    market_summary_rows = order_market_rows(market_summary_rows)

    role_summary_rows = build_role_summary(all_role_rows)

    wb = load_workbook(WORKBOOK_PATH)

    updated_our_group = normalize_group_sheet(our_group_df, our_update_map, include_final=True)
    write_sheet(wb[OUR_GROUP_SHEET], updated_our_group)
    for store, sheet_name in COMPETITOR_GROUP_SHEETS.items():
        updated = normalize_group_sheet(competitor_group_dfs[store], competitor_update_maps[store], include_final=False)
        write_sheet(wb[sheet_name], updated)

    replace_sheet(wb, INFLOW_SHEET, rows_to_df(inflow_rows))
    replace_sheet(wb, REGULAR_SHEET, rows_to_df(regular_rows))
    replace_sheet(wb, MARKET_SUMMARY_SHEET, rows_to_df(market_summary_rows))
    replace_sheet(wb, ALL_ROLE_SHEET, rows_to_df(all_role_rows))
    replace_sheet(wb, OUR_ROLE_SHEET, rows_to_df(our_role_rows))
    replace_sheet(wb, ROLE_SUMMARY_SHEET, rows_to_df(role_summary_rows))

    wb.save(WORKBOOK_PATH)
    print(WORKBOOK_PATH)
    print(f"inflow_rows={len(inflow_rows)}")
    print(f"regular_rows={len(regular_rows)}")
    print(f"our_role_rows={len(our_role_rows)}")


if __name__ == "__main__":
    main()
