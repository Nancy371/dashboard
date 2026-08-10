"""P1验证: approval_month派生逻辑和样例"""
import pandas as pd

df = pd.read_csv('versions/candidate_20260624_152752/candidate_sku_summary.csv',
                  dtype=str, encoding='utf-8-sig', keep_default_na=False)

print("=== approval_month列值分布 ===")
print(df['approval_month'].value_counts().head(20))
print(f"\n空值数: {(df['approval_month'].isin(['', 'nan', 'NaN', '不适用'])).sum()}")
print(f"非空非不适用数: {(~df['approval_month'].isin(['', 'nan', 'NaN', '不适用'])).sum()}")

# 验证派生: approval_month是否从approval_date提取
print("\n=== 派生验证: approval_month vs approval_date[:7] ===")
df_check = df[df['approval_date'].ne('') & df['approval_date'].ne('nan') & df['approval_date'].ne('NaN')]
mismatch = 0
for _, row in df_check.head(100).iterrows():
    ad = row['approval_date']
    am = row['approval_month']
    expected = ad[:7] if len(ad) >= 7 else ad
    if am != expected and am != '不适用':
        mismatch += 1
        if mismatch <= 5:
            print(f"  MISMATCH: sku={row['sku_code']}, approval_date={ad}, approval_month={am}, expected={expected}")
print(f"Mismatch count (first 100): {mismatch}")

# 样例: 3个新品会SKU
print("\n=== 样例验证 ===")
# 检查procurement_type_standard列
pt_col = 'procurement_type_standard' if 'procurement_type_standard' in df.columns else 'procurement_type'
tag_col = 'product_tag' if 'product_tag' in df.columns else None

# 新品会SKU (approval_month非空且非不适用)
xph = df[df['approval_month'].ne('') & df['approval_month'].ne('不适用') & df['approval_month'].ne('nan')]
print(f"\n新品会SKU (有approval_month): {len(xph)}")
for _, r in xph.head(3).iterrows():
    print(f"  sku={r['sku_code']}, approval_date={r['approval_date']}, approval_month={r['approval_month']}, name={r.get('product_name','')}")

# 纯运动式补品 (approval_month为不适用或空)
yds = df[df['approval_month'].isin(['不适用', '', 'nan'])]
print(f"\n纯运动式补品/无过会日期SKU: {len(yds)}")
for _, r in yds.head(3).iterrows():
    print(f"  sku={r['sku_code']}, approval_date={r['approval_date']}, approval_month={r['approval_month']}, name={r.get('product_name','')}")

# 无过会日期 (approval_date为空)
no_date = df[df['approval_date'].isin(['', 'nan', 'NaN'])]
print(f"\n无过会日期SKU: {len(no_date)}")
for _, r in no_date.head(2).iterrows():
    print(f"  sku={r['sku_code']}, approval_date={r['approval_date']}, approval_month={r['approval_month']}")

# 跨年度日期
cross_year = xph[xph['approval_date'].str.contains('2025', na=False)]
print(f"\n跨年度日期SKU (2025年): {len(cross_year)}")
for _, r in cross_year.head(1).iterrows():
    print(f"  sku={r['sku_code']}, approval_date={r['approval_date']}, approval_month={r['approval_month']}")

# 双标签SKU (检查是否有相关标记)
dual_tag_col = None
for c in df.columns:
    if 'dual' in c.lower() or '双标签' in c or 'tag' in c.lower():
        dual_tag_col = c
        break
if dual_tag_col:
    print(f"\n双标签列: {dual_tag_col}")
    dual = df[df[dual_tag_col].str.contains('双', na=False)]
    print(f"双标签SKU数: {len(dual)}")
    for _, r in dual.head(3).iterrows():
        print(f"  sku={r['sku_code']}, approval_date={r['approval_date']}, approval_month={r['approval_month']}")
else:
    print("\n无双标签列，检查procurement_type分布:")
    print(df[pt_col].value_counts())