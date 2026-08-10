"""诊断Excel列名与FIELD_SYNONYMS匹配情况"""
import pandas as pd
from openpyxl import load_workbook
import re

# 复制FIELD_SYNONYMS
FIELD_SYNONYMS = {
    "sku_code": ["SKU编码", "商品编码", "商品id", "sku", "编码"],
    "product_name": ["商品名称", "商品名称*", "商品通用名"],
    "spec": ["规格", "规格*"],
    "manufacturer": ["生产厂商", "生产厂家*", "厂家"],
    "brand": ["品牌", "品牌*"],
    "region": ["城市", "战区", "经营区域", "药房名称（总部）", "铺货城市*\n全国包含广深"],
    "purchaser": ["采购", "采购负责人", "采购经理负责人*"],
    "procurement_type": ["集地", "集采&地采"],
    "new_product_date": ["新品确认日期"],
    "enabled_time": ["启用时间"],
    "dt": ["dt", "日期"],
    "third_dept": ["三级部门名称"],
    "fourth_dept": ["四级部门名称"],
    "enabled_store_count": ["启用门店数", "O2O启用门店数", "O2O_启用门店数（不含药机和仓前店）"],
    "out_of_stock_store_count": ["缺货门店数", "O2O_缺货门店数（不含药机和仓前店）"],
    "physical_stock_qty": ["门店现货库存"],
    "available_stock_qty": ["门店可用库存"],
    "qty_with_yph": ["总销量_含一盘货"],
    "qty_without_yph": ["总销量_剔除一盘货"],
    "sales_amount": ["总销售额"],
    "gross_profit": ["总毛利额"],
    "o2o_qty": ["O2O销量"],
    "o2o_amount": ["O2O销售额"],
    "o2o_profit": ["O2O毛利额"],
    "offline_qty": ["线下销量"],
    "offline_amount": ["线下销售额"],
    "offline_profit": ["线下毛利额"],
}

def _field_mapping(columns):
    normalized = {str(c).strip(): str(c) for c in columns}
    mapping = {}
    for standard, names in FIELD_SYNONYMS.items():
        found = None
        for name in names:
            if name in normalized:
                found = normalized[name]
                break
        if not found:
            for col in normalized:
                compact = re.sub(r"\s+", "", col).lower()
                if any(re.sub(r"\s+", "", n).lower() in compact for n in names):
                    found = normalized[col]
                    break
        mapping[standard] = found
    return mapping

# 测试新品基础数据
print("=" * 60)
print("新品基础数据.xlsx")
print("=" * 60)
path = "新品基础数据/新品基础数据.xlsx"
wb = load_workbook(path, read_only=True)
print(f"Sheet names: {wb.sheetnames}")
wb.close()

xl = pd.ExcelFile(path)
for sheet in xl.sheet_names:
    df = pd.read_excel(xl, sheet_name=sheet, nrows=3, dtype=str, keep_default_na=False)
    cols = [str(c).strip() for c in df.columns]
    print(f"\nSheet: {sheet}")
    print(f"Column count: {len(cols)}")
    if len(cols) <= 30:
        for i, c in enumerate(cols):
            print(f"  [{i}] repr={repr(c)}")
    else:
        for i, c in enumerate(cols[:30]):
            print(f"  [{i}] repr={repr(c)}")
        print(f"  ... and {len(cols)-30} more columns")
    
    if len(df.columns) > 3:
        print("\n>>> This sheet would be selected by _read_excel_safe")
        mapping = _field_mapping(cols)
        print("\nField mapping results:")
        for k, v in mapping.items():
            status = "✓" if v else "✗"
            print(f"  {status} {k} -> {v}")
        break
xl.close()

# 测试周五数据
print("\n" + "=" * 60)
print("周五数据")
print("=" * 60)
path2 = "启用、库存、动销数据/静姐每周五销售明细数据.xlsx"
xl2 = pd.ExcelFile(path2)
for sheet in xl2.sheet_names:
    df = pd.read_excel(xl2, sheet_name=sheet, nrows=3, dtype=str, keep_default_na=False)
    cols = [str(c).strip() for c in df.columns]
    print(f"\nSheet: {sheet}")
    print(f"Column count: {len(cols)}")
    if len(cols) <= 30:
        for i, c in enumerate(cols):
            print(f"  [{i}] repr={repr(c)}")
    else:
        for i, c in enumerate(cols[:30]):
            print(f"  [{i}] repr={repr(c)}")
        print(f"  ... and {len(cols)-30} more columns")
    
    if len(df.columns) > 3:
        print("\n>>> This sheet would be selected by _read_excel_safe")
        mapping = _field_mapping(cols)
        print("\nField mapping results:")
        for k, v in mapping.items():
            status = "✓" if v else "✗"
            print(f"  {status} {k} -> {v}")
        break
xl2.close()