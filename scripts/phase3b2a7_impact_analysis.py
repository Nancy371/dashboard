import os, json, re, math, hashlib, csv
from pathlib import Path
from datetime import datetime, date
from collections import Counter, defaultdict
import openpyxl

ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'data-output'
DOC=ROOT/'docs-output'
WEEKLY_DIR=ROOT/'启用、库存、动销数据'
BASE_DIR=ROOT/'新品基础数据'
VERSIONS=ROOT/'versions'
CURRENT_CANDIDATE='candidate_20260623_154357' if (VERSIONS/'candidate_20260623_154357').exists() else 'candidate_20260623_150948'
REGIONS=['杭州','成都','湖北','重庆','广州','深圳','北京','上海','天津','南京','长丰']
REGION_MAP={'武汉':'湖北','湖北':'湖北','杭州':'杭州','成都':'成都','重庆':'重庆','广州':'广州','深圳':'深圳','北京':'北京','上海':'上海','天津':'天津','南京':'南京','长丰':'长丰'}

OUT.mkdir(exist_ok=True); DOC.mkdir(exist_ok=True)

def norm(v):
    if v is None: return ''
    return str(v).strip()

def is_num(v):
    if v is None or v=='': return False
    try:
        float(v); return True
    except Exception:
        return False

def pct(n,d):
    return None if d==0 else n/d

def find_header(ws, max_rows=30):
    best=(1,-1)
    keywords=['城市','SKU','sku','编码','商品','门店','库存','动销','销售']
    for row in ws.iter_rows(min_row=1,max_row=min(max_rows, ws.max_row), values_only=True):
        idx=row[0] if False else None
    for r in range(1, min(max_rows, ws.max_row)+1):
        vals=[norm(ws.cell(r,c).value) for c in range(1,min(ws.max_column,20)+1)]
        score=sum(1 for v in vals for k in keywords if k in v)
        if norm(ws.cell(r,2).value) or norm(ws.cell(r,3).value):
            score += 1
        if score>best[1]: best=(r,score)
    return best[0]

def col_letter(i): return openpyxl.utils.get_column_letter(i)

def workbook_info(path):
    wb=openpyxl.load_workbook(path, read_only=True, data_only=True)
    infos=[]
    for ws in wb.worksheets:
        hr=find_header(ws)
        headers=[norm(ws.cell(hr,c).value) for c in range(1, ws.max_column+1)]
        data_rows=max(ws.max_row-hr,0)
        infos.append({'sheet':ws.title,'header_row':hr,'max_row':ws.max_row,'max_col':ws.max_column,'data_rows':data_rows,'headers':headers})
    wb.close()
    return infos

def scan_weekly(path):
    wb=openpyxl.load_workbook(path, read_only=True, data_only=True)
    sheet_results=[]
    chosen=None
    for ws in wb.worksheets:
        hr=find_header(ws)
        headers={c:norm(ws.cell(hr,c).value) for c in range(1, ws.max_column+1)}
        if ws.max_column>=10 and ws.max_row>hr:
            chosen=(ws,hr,headers); break
    if chosen is None:
        ws=wb.worksheets[0]; hr=find_header(ws); headers={c:norm(ws.cell(hr,c).value) for c in range(1, ws.max_column+1)}; chosen=(ws,hr,headers)
    ws,hr,headers=chosen
    target_cols=[2,3,6,7,8,9,10]
    field_rows=[]
    samples=[]
    city_counter=Counter(); std_counter=Counter()
    duplicate=Counter(); dup_values=defaultdict(list)
    blank_city=blank_sku=0; sci_sku=0; leading_zero_suspect=0; neg_cells=[]; nonint_cells=[]
    minmax={c:[None,None] for c in target_cols}
    miss={c:0 for c in target_cols}; total=0
    date_values=[]
    for ridx,row in enumerate(ws.iter_rows(min_row=hr+1, values_only=True), start=hr+1):
        if all(v is None or str(v).strip()=='' for v in row):
            continue
        total+=1
        raw_city=norm(row[1] if len(row)>=2 else '')
        sku=norm(row[2] if len(row)>=3 else '')
        if raw_city=='': blank_city+=1
        if sku=='': blank_sku+=1
        if re.search(r'\d+\.\d+E\+?\d+', sku, re.I): sci_sku+=1
        if sku and sku.isdigit() and len(sku)<6: leading_zero_suspect+=1
        city_counter[raw_city]+=1
        std=REGION_MAP.get(raw_city.replace('市',''), raw_city.replace('市','')) if raw_city else ''
        if std=='湖南': pass
        std_counter[std]+=1
        if raw_city and sku:
            duplicate[(std,sku)]+=1
            vals=tuple(row[c-1] if len(row)>=c else None for c in target_cols)
            if len(dup_values[(std,sku)])<5: dup_values[(std,sku)].append((ridx, vals))
        for c in target_cols:
            val=row[c-1] if len(row)>=c else None
            if val is None or str(val).strip()=='' if not isinstance(val,(int,float)) else False:
                miss[c]+=1
            if isinstance(val,(int,float)):
                mn,mx=minmax[c]
                minmax[c]=[val if mn is None or val<mn else mn, val if mx is None or val>mx else mx]
                if val<0: neg_cells.append({'excel_row':ridx,'column':col_letter(c),'field':headers.get(c,''),'value':val,'region':raw_city,'sku_code':sku})
                if c in [6,7,8,9,10] and abs(val-round(val))>1e-9:
                    nonint_cells.append({'excel_row':ridx,'column':col_letter(c),'field':headers.get(c,''),'value':val,'region':raw_city,'sku_code':sku})
            if isinstance(val,(datetime,date)):
                date_values.append(val)
        if len(samples)<10: samples.append([ridx]+list(row[:min(12,len(row))]))
    duplicate_items=[{'standard_region':k[0],'sku_code':k[1],'duplicate_count':v,'sample_rows':';'.join(str(x[0]) for x in dup_values[k])} for k,v in duplicate.items() if v>1]
    field_map=[]
    std_suggest={2:'region',3:'sku_code'}
    for c in target_cols:
        h=headers.get(c,'')
        hs=h.lower()
        suggested=''
        if c==2: suggested='region'
        elif c==3: suggested='sku_code'
        elif '启用' in h: suggested='enabled_store_count'
        elif ('有库存' in h or '现货' in h) and '门店' in h: suggested='in_stock_store_count'
        elif ('剔除' in h or '剔一盘' in h or '不含' in h) and ('动销' in h or '销售门店' in h): suggested='sales_store_count_excluding_yipan'
        elif (('含' in h and '一盘' in h) or (h.startswith('动销门店数') and '剔除' not in h)) and ('动销' in h or '销售门店' in h): suggested='sales_store_count_including_yipan'
        elif '库存数量' in h: suggested='inventory_quantity'
        elif '动销' in h and not suggested: suggested='sales_store_count_unknown'
        elif '销售' in h and '门店' in h and not suggested: suggested='sales_store_count_unknown'
        vals=[]
        for row in ws.iter_rows(min_row=hr+1, max_row=min(ws.max_row, hr+200), min_col=c, max_col=c, values_only=True):
            v=row[0]
            if v is not None and str(v).strip()!='': vals.append(v)
        dtype='numeric' if vals and sum(isinstance(v,(int,float)) for v in vals)/len(vals)>0.7 else 'text'
        field_map.append({'excel_column':col_letter(c),'original_field_name':h,'suggested_standard_field':suggested,'data_type':dtype,'missing_rate':miss[c]/total if total else None,'min_value':minmax[c][0],'max_value':minmax[c][1]})
    wb.close()
    file_dates=re.findall(r'(20\d{2}[-_.年]?\d{1,2}[-_.月]?\d{1,2}|\d{6,14}|\d{1,2}[./-]\d{1,2})', path.name + ' ' + ws.title)
    return {
        'file_name':path.name,'file_format':path.suffix,'file_modified_time':path.stat().st_mtime,
        'file_modified_time_text':datetime.fromtimestamp(path.stat().st_mtime).strftime('%Y-%m-%d %H:%M:%S'),
        'business_date_from_filename':'；'.join(file_dates) or '未识别',
        'sheet_name':ws.title,'header_row':hr,'data_rows':total,'field_map':field_map,'city_counts':city_counter,'std_counts':std_counter,
        'blank_city':blank_city,'blank_sku':blank_sku,'sci_sku':sci_sku,'leading_zero_suspect':leading_zero_suspect,
        'duplicate_count':len(duplicate_items),'duplicate_rows':sum(x['duplicate_count'] for x in duplicate_items),'duplicates':duplicate_items,
        'negative_cells':neg_cells[:5000],'negative_count':len(neg_cells),'nonint_cells':nonint_cells[:5000],'nonint_count':len(nonint_cells),
        'date_range': f"{min(date_values).date()} to {max(date_values).date()}" if date_values else '未识别',
        'samples':samples
    }

def read_basic(path, product_type):
    wb=openpyxl.load_workbook(path, read_only=True, data_only=True)
    # prefer sheet with many rows and headers
    chosen=None
    preferred = '过会通过汇总--仅商品编辑' if product_type == '新品' else 'Sheet1'
    if preferred in wb.sheetnames:
        ws = wb[preferred]
        hr = find_header(ws, 50)
        heads = [norm(ws.cell(hr, c).value) for c in range(1, ws.max_column + 1)]
        chosen = (ws, hr, heads)
    for ws in wb.worksheets:
        if chosen is not None:
            break
        hr=find_header(ws,50)
        heads=[norm(ws.cell(hr,c).value) for c in range(1,ws.max_column+1)]
        if any('编码' in h or h.lower()=='sku' for h in heads) and ws.max_row>hr:
            chosen=(ws,hr,heads); break
    if chosen is None:
        ws=wb.worksheets[0]; hr=find_header(ws,50); heads=[norm(ws.cell(hr,c).value) for c in range(1,ws.max_column+1)]; chosen=(ws,hr,heads)
    ws,hr,heads=chosen
    # map likely columns
    def find_col(cands):
        for i,h in enumerate(heads,1):
            for cand in cands:
                if cand and cand in h: return i
        return None
    cols={
        'sku_code': find_col(['编码','SKU','sku','商品id','商品ID']),
        'product_name': find_col(['商品名称','商品名']),
        'specification': find_col(['规格']),
        'manufacturer': find_col(['生产厂商','厂家','生产厂家']),
        'brand': find_col(['品牌']),
        'purchaser': find_col(['采购']),
        'raw_procurement_type': find_col(['集地','采购类型']),
        'raw_scope': find_col(['城市','铺货','范围']),
        'approval_date': find_col(['新品确认日期','过会','确认日期']),
    }
    rows=[]; blank_scope=0; unresolved_scope=0; sku_blank=0
    for ridx,row in enumerate(ws.iter_rows(min_row=hr+1, values_only=True), start=hr+1):
        if all(v is None or str(v).strip()=='' for v in row): continue
        rec={'monitoring_product_type':product_type,'source_file':path.name,'sheet_name':ws.title,'excel_row':ridx}
        for k,c in cols.items(): rec[k]=norm(row[c-1]) if c and len(row)>=c else ''
        if not rec['sku_code']: sku_blank+=1
        if not rec['raw_scope']:
            blank_scope+=1
            unresolved_scope+=1
        rows.append(rec)
    wb.close()
    return {'file_name':path.name,'sheet_name':ws.title,'header_row':hr,'headers':heads,'cols':cols,'rows':rows,'sku_count':len({r['sku_code'] for r in rows if r['sku_code']}),'data_rows':len(rows),'blank_scope_count':blank_scope,'unresolved_scope_count':unresolved_scope,'blank_sku_count':sku_blank}

def write_xlsx(path, sheets):
    wb=openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws=wb.create_sheet(name[:31])
        if not rows:
            ws.append(['无数据'])
            continue
        if isinstance(rows, list) and rows and isinstance(rows[0], dict):
            headers=list(rows[0].keys())
            ws.append(headers)
            for r in rows:
                ws.append([r.get(h,'') for h in headers])
        else:
            for r in rows: ws.append(r)
        ws.freeze_panes='A2'
        ws.auto_filter.ref=ws.dimensions
        for col in ws.columns:
            maxlen=max((len(str(c.value)) if c.value is not None else 0) for c in col[:200])
            ws.column_dimensions[col[0].column_letter].width=min(max(maxlen+2,10),45)
    wb.save(path)

def main():
    weekly_files=[p for p in WEEKLY_DIR.glob('*') if p.suffix.lower() in ['.xlsx','.xls'] and not p.name.startswith('~$')]
    weekly_scans=[scan_weekly(p) for p in weekly_files]
    latest=weekly_scans[0] if len(weekly_scans)==1 else None
    # basis
    basic_files=[p for p in BASE_DIR.glob('*.xlsx') if not p.name.startswith('~$')]
    new_file=next((p for p in basic_files if '新品' in p.name and '运动' not in p.name), None)
    sport_file=next((p for p in basic_files if '运动' in p.name), None)
    new_basic=read_basic(new_file,'新品') if new_file else None
    sport_basic=read_basic(sport_file,'运动式补品') if sport_file else None
    new_skus={r['sku_code']:r for r in (new_basic or {}).get('rows',[]) if r['sku_code']}
    sport_skus={r['sku_code']:r for r in (sport_basic or {}).get('rows',[]) if r['sku_code']}
    dup_skus=sorted(set(new_skus)&set(sport_skus))
    dup_rows=[]
    for sku in dup_skus:
        a,b=new_skus[sku],sport_skus[sku]
        dup_rows.append({'sku_code':sku,'new_product_name':a.get('product_name'),'sport_product_name':b.get('product_name'),'product_name_same':a.get('product_name')==b.get('product_name'),'new_purchaser':a.get('purchaser'),'sport_purchaser':b.get('purchaser'),'purchaser_same':a.get('purchaser')==b.get('purchaser'),'new_procurement_type':a.get('raw_procurement_type'),'sport_procurement_type':b.get('raw_procurement_type'),'procurement_same':a.get('raw_procurement_type')==b.get('raw_procurement_type'),'new_scope':a.get('raw_scope'),'sport_scope':b.get('raw_scope'),'scope_same':a.get('raw_scope')==b.get('raw_scope')})
    # replacement relation
    repl=[
        {'old_field':'启用门店数','old_source':'全品库存分析数据','new_field':'enabled_store_count','new_source':'静姐每周五销售明细数据','replacement_status':'可替代' if latest and any(x['suggested_standard_field']=='enabled_store_count' for x in latest['field_map']) else '缺字段/待确认','note':'以城市×SKU为粒度'},
        {'old_field':'缺货门店数','old_source':'全品库存分析数据','new_field':'不再直接使用','new_source':'静姐每周五销售明细数据','replacement_status':'不再提供','note':'新口径直接读取有库存门店数'},
        {'old_field':'当前有库存门店数','old_source':'启用-缺货推导','new_field':'in_stock_store_count','new_source':'静姐每周五销售明细数据','replacement_status':'可替代' if latest and any(x['suggested_standard_field']=='in_stock_store_count' for x in latest['field_map']) else '缺字段/待确认','note':'不得再由缺货门店数倒推'},
        {'old_field':'门店现货库存','old_source':'全品库存分析数据','new_field':'无','new_source':'静姐每周五销售明细数据','replacement_status':'无法继续提供','note':'如新文件无库存数量，页面应删除或标记不可用'},
        {'old_field':'门店可用库存','old_source':'全品库存分析数据','new_field':'无','new_source':'静姐每周五销售明细数据','replacement_status':'无法继续提供','note':'如新文件无库存数量，页面应删除或标记不可用'},
        {'old_field':'现货率','old_source':'旧库存源','new_field':'in_stock_store_count / enabled_store_count','new_source':'静姐每周五销售明细数据','replacement_status':'口径切换','note':'汇总采用SUM分子/SUM分母'},
        {'old_field':'动销率','old_source':'未启用','new_field':'sales_store_count_excluding_yipan / in_stock_store_count','new_source':'静姐每周五销售明细数据','replacement_status':'新增','note':'低动销率阈值待业务确认'},
    ]
    # impact metrics
    blockers=[]
    if not latest: blockers.append('周五文件无法唯一确定')
    if latest:
        sugg={x['suggested_standard_field'] for x in latest['field_map']}
        for req in ['enabled_store_count','in_stock_store_count','sales_store_count_excluding_yipan']:
            if req not in sugg: blockers.append(f'周五文件缺少或无法映射字段：{req}')
        if '长丰' not in latest['std_counts']: blockers.append('周五数据中未识别到长丰经营区域')
        if latest['duplicate_count']>0: blockers.append('城市×SKU存在重复记录，处理规则待业务确认')
    if dup_skus: blockers.append('新品与运动式补品存在重复SKU，需业务确认后才能重算')
    if sport_basic and sport_basic['unresolved_scope_count']>0: blockers.append('运动式补品存在空白或无法解析铺货范围，需业务确认')
    # write workbooks
    if latest:
        write_xlsx(OUT/'周五启用库存动销数据字段核验.xlsx', {
            '文件识别':[{'file_name':x['file_name'],'format':x['file_format'],'modified_time':x['file_modified_time_text'],'business_date_from_filename':x['business_date_from_filename'],'sheet_name':x['sheet_name'],'header_row':x['header_row'],'data_rows':x['data_rows'],'data_date_range':x['date_range'],'is_latest_effective':'是' if x is latest else '否'} for x in weekly_scans],
            'B_C_F-J字段核验':latest['field_map'],
            '城市取值':[{'raw_region':k,'row_count':v,'standard_region':REGION_MAP.get(k.replace('市',''), k.replace('市','')) if k else ''} for k,v in latest['city_counts'].items()],
            '负数样例':latest['negative_cells'][:1000],
            '非整数门店数样例':latest['nonint_cells'][:1000],
        })
        write_xlsx(OUT/'周五数据城市SKU粒度与重复核验.xlsx', {
            '粒度汇总':[{'item':'data_rows','value':latest['data_rows']},{'item':'blank_city','value':latest['blank_city']},{'item':'blank_sku','value':latest['blank_sku']},{'item':'sku_scientific_notation','value':latest['sci_sku']},{'item':'duplicate_city_sku_keys','value':latest['duplicate_count']},{'item':'duplicate_city_sku_rows','value':latest['duplicate_rows']},{'item':'negative_cells','value':latest['negative_count']},{'item':'non_integer_store_counts','value':latest['nonint_count']}],
            '重复城市SKU明细':latest['duplicates'][:50000],
            '城市汇总':[{'standard_region':k,'row_count':v} for k,v in latest['std_counts'].items()],
        })
    write_xlsx(OUT/'新旧库存数据源字段替代关系.xlsx', {'字段替代关系':repl})
    comp=[]
    for info in [new_basic,sport_basic]:
        if info:
            comp.append({'file_name':info['file_name'],'product_type':info['rows'][0]['monitoring_product_type'] if info['rows'] else '','sheet_name':info['sheet_name'],'header_row':info['header_row'],'data_rows':info['data_rows'],'sku_count':info['sku_count'],'blank_sku_count':info['blank_sku_count'],'blank_scope_count':info['blank_scope_count'],'unresolved_scope_count':info['unresolved_scope_count'],'mapped_sku_col':info['cols'].get('sku_code'),'mapped_scope_col':info['cols'].get('raw_scope'),'mapped_purchaser_col':info['cols'].get('purchaser')})
    write_xlsx(OUT/'新品与运动式补品基础数据结构对比.xlsx', {
        '结构对比':comp,
        '新品字段':[{'column':i+1,'field':h} for i,h in enumerate((new_basic or {}).get('headers',[]))],
        '运动式补品字段':[{'column':i+1,'field':h} for i,h in enumerate((sport_basic or {}).get('headers',[]))],
    })
    write_xlsx(OUT/'新品与运动式补品SKU重合核验.xlsx', {
        '汇总':[{'new_sku_count':len(new_skus),'sport_sku_count':len(sport_skus),'duplicate_sku_count':len(dup_skus),'can_recalculate_candidate':'否' if dup_skus else '待其他阻断项确认'}],
        '重复SKU清单':dup_rows,
    })
    impact=[
        {'metric':'监控SKU总数','impact':'新增运动式补品后增加','calculation_note':'新品SKU + 运动式补品SKU，重复SKU需业务确认，不能重复计入'},
        {'metric':'新品SKU数','impact':'保持单独展示','calculation_note':'monitoring_product_type=新品'},
        {'metric':'运动式补品SKU数','impact':'新增','calculation_note':'monitoring_product_type=运动式补品；过会时间不适用'},
        {'metric':'启用门店数','impact':'数据源切换','calculation_note':'来自周五文件 enabled_store_count'},
        {'metric':'有库存门店数','impact':'数据源切换','calculation_note':'来自周五文件 in_stock_store_count'},
        {'metric':'加权现货率','impact':'口径数据源切换','calculation_note':'SUM(in_stock_store_count)/SUM(enabled_store_count)'},
        {'metric':'加权动销率','impact':'新增','calculation_note':'SUM(sales_store_count_excluding_yipan)/SUM(in_stock_store_count)'},
        {'metric':'低动销率SKU数','impact':'暂不实现','calculation_note':'阈值尚未业务确认'},
        {'metric':'GMV/毛利/销量','impact':'继续使用1-6月销售数据','calculation_note':'周五文件不覆盖历史GMV和毛利'},
        {'metric':'库存数量字段','impact':'可能下线','calculation_note':'若周五文件不提供库存数量，页面不得继续展示旧库存数量'},
    ]
    write_xlsx(OUT/'新增数据源候选指标影响评估.xlsx', {'指标影响评估':impact,'实施阻断项':[{'blocker':b} for b in blockers] or [{'blocker':'无'}]})
    # docs
    weekly_summary=latest or {}
    def md_table(rows, cols):
        s='|'+'|'.join(cols)+'|\n|'+'|'.join(['---']*len(cols))+'|\n'
        for r in rows:
            s+='|'+'|'.join(str(r.get(c,'')) for c in cols)+'|\n'
        return s
    (DOC/'phase3b2a7-source-change-impact-report.md').write_text(f'''# 第三阶段B2A.7 数据源切换影响分析报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 执行边界

本轮仅完成周五启用库存动销数据接入可行性、新旧数据源替代关系、运动式补品并入影响分析。未发布候选版本，未覆盖正式看板，未重新计算正式候选。

## 当前候选版本识别

PRD中引用 `candidate_20260623_150948`，项目实际最新未发布候选为 `{CURRENT_CANDIDATE}`。本轮未切换、未发布任何候选版本。

## 周五数据文件识别

- 文件数：{len(weekly_scans)}
- 实际识别文件：{weekly_summary.get('file_name','未识别')}
- 文件业务日期：{weekly_summary.get('business_date_from_filename','未识别')}
- 内部日期范围：{weekly_summary.get('date_range','未识别')}
- 工作表：{weekly_summary.get('sheet_name','')}
- 表头行：{weekly_summary.get('header_row','')}
- 数据行数：{weekly_summary.get('data_rows','')}

## 城市与SKU粒度结论

- 城市为空行数：{weekly_summary.get('blank_city','')}
- SKU为空行数：{weekly_summary.get('blank_sku','')}
- 城市×SKU重复键数：{weekly_summary.get('duplicate_count','')}
- 长丰是否可识别：{'是' if latest and '长丰' in latest['std_counts'] else '否'}

## 新旧数据源影响

旧“全品库存分析数据”在后续候选重构中应停止作为启用、库存、现货率和问题识别来源。新数据源提供的字段可替代性详见 `新旧库存数据源字段替代关系.xlsx`。

## 运动式补品并入影响

- 新品SKU数：{len(new_skus)}
- 运动式补品SKU数：{len(sport_skus)}
- 两类重复SKU数：{len(dup_skus)}
- 运动式补品铺货范围空白/待确认数：{(sport_basic or {}).get('unresolved_scope_count','')}

## 当前实施阻断项

{chr(10).join('- '+b for b in blockers) if blockers else '- 暂未发现阻断项'}

## 结论

在阻断项解决前，不具备直接进入候选版本重构和正式发布的条件。
''', encoding='utf-8')
    (DOC/'phase3b2a7-field-mapping-report.md').write_text(f'''# 第三阶段B2A.7 字段映射报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 周五文件字段映射

{md_table((latest or {}).get('field_map',[]), ['excel_column','original_field_name','suggested_standard_field','data_type','missing_rate','min_value','max_value']) if latest else '未识别到周五文件。'}

## 必需字段检查

- `enabled_store_count`：{'已识别' if latest and any(x['suggested_standard_field']=='enabled_store_count' for x in latest['field_map']) else '未识别'}
- `in_stock_store_count`：{'已识别' if latest and any(x['suggested_standard_field']=='in_stock_store_count' for x in latest['field_map']) else '未识别'}
- `sales_store_count_excluding_yipan`：{'已识别' if latest and any(x['suggested_standard_field']=='sales_store_count_excluding_yipan' for x in latest['field_map']) else '未识别'}
- `sales_store_count_including_yipan`：{'已识别' if latest and any(x['suggested_standard_field']=='sales_store_count_including_yipan' for x in latest['field_map']) else '未识别'}

## 公式口径

- 现货率：`in_stock_store_count / enabled_store_count`，汇总使用 `SUM(in_stock_store_count) / SUM(enabled_store_count)`。
- 动销率：`sales_store_count_excluding_yipan / in_stock_store_count`，汇总使用 `SUM(sales_store_count_excluding_yipan) / SUM(in_stock_store_count)`。
- 分母为0时返回空值，不得显示为0。
- 低动销率阈值尚未确认，本阶段不得生成低动销率问题。
''', encoding='utf-8')
    (DOC/'phase3b2a7-implementation-plan.md').write_text(f'''# 第三阶段B2A.7 后续实施方案

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 推荐实施顺序

1. 业务确认周五文件的唯一有效版本和业务日期。
2. 确认B、C、F-J字段映射，尤其是剔除一盘货动销门店数字段。
3. 处理城市×SKU重复记录规则，确认是否汇总、去重或按渠道拆分。
4. 确认长丰在周五文件中是否可独立识别；若不可识别，不得重构候选。
5. 确认新品与运动式补品重复SKU处理规则。
6. 确认运动式补品空白铺货范围。
7. 在确认后创建新的候选重构版本，不覆盖 `{CURRENT_CANDIDATE}`。
8. 新候选页面新增 `monitoring_product_type` 筛选，并继承B2A.6全部页面修复。

## 数据模型调整建议

新增字段：

- `monitoring_product_type`
- `inventory_enable_source`
- `enabled_store_count`
- `in_stock_store_count`
- `sales_store_count_including_yipan`
- `sales_store_count_excluding_yipan`
- `stock_rate`
- `sell_through_store_rate`

运动式补品：

- `approval_date = 不适用`
- `approval_month = 不适用`

## 不得实施事项

- 不得继续读取旧“全品库存分析数据”作为新候选启用和库存来源。
- 不得用周五文件覆盖1-6月GMV、毛利和历史销量。
- 不得自行设置低动销率阈值。
- 不得因重复SKU自动静默去重。
- 不得给运动式补品补虚假过会时间。

## 当前是否具备进入下一阶段

{'否。存在阻断项：' + '；'.join(blockers) if blockers else '可以在业务确认字段映射后进入候选重构。'}
''', encoding='utf-8')
    result={'current_candidate':CURRENT_CANDIDATE,'weekly_file':weekly_summary.get('file_name'), 'business_date':weekly_summary.get('business_date_from_filename'), 'field_map':weekly_summary.get('field_map'), 'new_sku_count':len(new_skus), 'sport_sku_count':len(sport_skus), 'duplicate_sku_count':len(dup_skus), 'sport_unresolved_scope_count':(sport_basic or {}).get('unresolved_scope_count'), 'blockers':blockers, 'formal_data_modified':False}
    (OUT/'phase3b2a7_result.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(result,ensure_ascii=False,indent=2))

if __name__=='__main__': main()
