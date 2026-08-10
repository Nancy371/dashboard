"""检查铺货范围字段是否包含'集采'关键词(含全国)"""
import sys
sys.path.insert(0, 'backend')
from app.services.update_service import _read_excel_safe, _field_mapping

np_df = _read_excel_safe(r'新品基础数据\新品基础数据.xlsx', kind='new_product')
sp_df = _read_excel_safe(r'新品基础数据\运动式补品基础数据.xlsx', kind='new_product')

for label, df in [("新品", np_df), ("运动式补品", sp_df)]:
    if df is None:
        continue
    cols = df.columns.tolist()
    m = _field_mapping(cols)
    rc = m.get("region")
    sc = m.get("sku_code")
    count = 0
    for _, r in df.iterrows():
        v = str(r[rc]) if rc else ""
        sku = str(r[sc]) if sc else ""
        if "集采" in v:
            count += 1
            if count <= 5:
                print(f"  {label} SKU={sku} scope='{v[:60]}'")
    print(f"{label}: 铺货范围含'集采'的SKU数={count}")