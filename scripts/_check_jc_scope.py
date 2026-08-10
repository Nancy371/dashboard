"""检查集采SKU的铺货范围字段是否包含'集采'关键词"""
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
    tc = m.get("procurement_type")
    sc = m.get("sku_code")
    jc_with_jc_in_scope = 0
    jc_total = 0
    for _, r in df.iterrows():
        v = str(r[rc]) if rc else ""
        pt = str(r[tc]) if tc else ""
        sku = str(r[sc]) if sc else ""
        if "集采" in pt:
            jc_total += 1
            if "集采" in v and "全国" not in v:
                jc_with_jc_in_scope += 1
                print(f"  {label} SKU={sku} scope='{v[:50]}'")
    print(f"{label}: 集采SKU总数={jc_total}, 铺货范围含'集采'但不含'全国'={jc_with_jc_in_scope}")