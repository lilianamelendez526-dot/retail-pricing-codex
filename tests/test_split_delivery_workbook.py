from pathlib import Path

from openpyxl import Workbook, load_workbook

from retail_calc_web.split_delivery_workbook import split_delivery_workbook


def test_split_delivery_workbook_uses_compact_delivery_schema(tmp_path: Path) -> None:
    source = tmp_path / "完整结果.xlsx"
    workbook = Workbook()
    workbook.active.title = "我方商品池"
    for sheet_name in (
        "我方商品组",
        "乐购达-商品池",
        "乐购达-商品组",
        "满佳喜-商品池",
        "满佳喜-商品组",
        "我方毛利率目标值",
        "一级类目",
        "三级类目",
        "spu对比",
        "全量四门店商品组角色",
        "全量我方商品组角色",
        "活动价逐SKU审计",
        "运行摘要",
    ):
        workbook.create_sheet(sheet_name)
    for sheet in workbook.worksheets:
        sheet["A1"] = sheet.title
    workbook.save(source)

    result = split_delivery_workbook(source)
    pool_group_path = Path(str(result["pool_group_output"]))
    analysis_path = Path(str(result["analysis_output"]))

    pool_group = load_workbook(pool_group_path, read_only=True)
    analysis = load_workbook(analysis_path, read_only=True)
    assert pool_group.sheetnames == [
        "我方商品池",
        "我方商品组",
        "乐购达-商品池",
        "乐购达-商品组",
        "满佳喜-商品池",
        "满佳喜-商品组",
    ]
    assert analysis.sheetnames == [
        "我方毛利率目标值",
        "一级类目",
        "三级类目",
        "spu对比",
        "全量四门店商品组角色",
        "全量我方商品组角色",
    ]
    assert set(pool_group.sheetnames).isdisjoint(analysis.sheetnames)
    assert result["omitted_sheets"] == ["活动价逐SKU审计", "运行摘要"]
    assert result["omitted_sheet_count"] == 2
    pool_group.close()
    analysis.close()


def test_split_delivery_workbook_accepts_legacy_own_product_sheet(tmp_path: Path) -> None:
    source = tmp_path / "历史完整结果.xlsx"
    workbook = Workbook()
    workbook.active.title = "我方商品"
    for sheet_name in (
        "我方商品组",
        "乐购达-商品池",
        "乐购达-商品组",
        "一级类目",
    ):
        workbook.create_sheet(sheet_name)
    workbook.save(source)

    result = split_delivery_workbook(source)
    pool_group = load_workbook(result["pool_group_output"], read_only=True)
    assert pool_group.sheetnames == [
        "我方商品",
        "我方商品组",
        "乐购达-商品池",
        "乐购达-商品组",
    ]
    pool_group.close()
