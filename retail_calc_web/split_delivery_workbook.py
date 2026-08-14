from __future__ import annotations

import shutil
from pathlib import Path

from openpyxl import load_workbook


OWN_POOL_GROUP_SHEETS = {"我方商品", "我方商品池", "我方商品组"}

# 运营交付只保留附件《输出格式.xlsx》中的分析结果 sheet。
# 规则版本、逐 SKU 审计和运行检查等过程 sheet 仍留在后台完整结果中。
ANALYSIS_DELIVERY_SHEETS = (
    "我方毛利率目标值",
    "一级类目",
    "三级类目",
    "spu对比",
    "全量四门店商品组角色",
    "全量我方商品组角色",
)


def is_pool_group_sheet(sheet_name: str) -> bool:
    """Return whether a sheet belongs in the operational pool/group workbook."""
    name = str(sheet_name).strip()
    if name in OWN_POOL_GROUP_SHEETS:
        return True
    return name.endswith("-商品池") or name.endswith("-商品组")


def keep_only_sheets(workbook_path: Path, keep_names: set[str]) -> None:
    workbook = load_workbook(workbook_path)
    for sheet_name in list(workbook.sheetnames):
        if sheet_name not in keep_names:
            workbook.remove(workbook[sheet_name])
    if not workbook.sheetnames:
        raise ValueError(f"拆分结果不能为空：{workbook_path.name}")
    workbook.save(workbook_path)
    workbook.close()


def split_delivery_workbook(
    source_path: Path,
    pool_group_path: Path | None = None,
    analysis_path: Path | None = None,
) -> dict[str, object]:
    """Split a complete result into two compact user-facing workbooks."""
    source_path = source_path.resolve()
    if not source_path.exists():
        raise FileNotFoundError(f"待拆分的完整结果不存在：{source_path}")

    pool_group_path = (
        pool_group_path
        or source_path.with_name(f"{source_path.stem}_商品池商品组.xlsx")
    ).resolve()
    analysis_path = (
        analysis_path
        or source_path.with_name(f"{source_path.stem}_分析结果.xlsx")
    ).resolve()

    source_workbook = load_workbook(source_path, read_only=True, data_only=False)
    source_sheets = list(source_workbook.sheetnames)
    source_workbook.close()

    pool_group_sheets = [
        sheet_name for sheet_name in source_sheets if is_pool_group_sheet(sheet_name)
    ]
    analysis_sheets = [
        sheet_name
        for sheet_name in ANALYSIS_DELIVERY_SHEETS
        if sheet_name in source_sheets
    ]
    if not pool_group_sheets:
        raise ValueError("完整结果中没有找到我方或竞对商品池/商品组 sheet")
    if not analysis_sheets:
        raise ValueError("完整结果中没有可写入分析结果的 sheet")

    competitor_pool_brands = {
        sheet_name[: -len("-商品池")]
        for sheet_name in pool_group_sheets
        if sheet_name.endswith("-商品池")
    }
    competitor_group_brands = {
        sheet_name[: -len("-商品组")]
        for sheet_name in pool_group_sheets
        if sheet_name.endswith("-商品组")
    }
    if competitor_pool_brands != competitor_group_brands:
        raise ValueError(
            "竞对商品池/商品组输出不成对："
            f"仅商品池={sorted(competitor_pool_brands - competitor_group_brands)}；"
            f"仅商品组={sorted(competitor_group_brands - competitor_pool_brands)}"
        )

    pool_group_path.parent.mkdir(parents=True, exist_ok=True)
    analysis_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source_path, pool_group_path)
    keep_only_sheets(pool_group_path, set(pool_group_sheets))
    shutil.copy2(source_path, analysis_path)
    keep_only_sheets(analysis_path, set(analysis_sheets))

    delivered_sheets = pool_group_sheets + analysis_sheets
    omitted_sheets = [
        sheet_name for sheet_name in source_sheets if sheet_name not in delivered_sheets
    ]
    if set(pool_group_sheets) & set(analysis_sheets):
        raise RuntimeError("两份交付文件包含重复 sheet")

    return {
        "source": str(source_path),
        "pool_group_output": str(pool_group_path),
        "analysis_output": str(analysis_path),
        "source_sheet_count": len(source_sheets),
        "pool_group_sheet_count": len(pool_group_sheets),
        "analysis_sheet_count": len(analysis_sheets),
        "pool_group_sheets": pool_group_sheets,
        "competitor_count": len(competitor_pool_brands),
        "competitor_brands": sorted(competitor_pool_brands),
        "analysis_sheets": analysis_sheets,
        "omitted_sheet_count": len(omitted_sheets),
        "omitted_sheets": omitted_sheets,
    }
