from pathlib import Path
import pandas as pd
ROOT=Path(__file__).resolve().parents[1]
for name in ['monthly_sales_cleaned.csv','candidate_sku_summary.csv','candidate_sku_region_detail.csv']:
    p=ROOT/'data-output'/name if name.startswith('monthly') else ROOT/'versions'/'candidate_20260623_154357'/name
    df=pd.read_csv(p,dtype=str,encoding='utf-8-sig',keep_default_na=False,nrows=2)
    print('\n',name)
    print('\n'.join(df.columns))
    print(df.head(1).to_dict('records'))
