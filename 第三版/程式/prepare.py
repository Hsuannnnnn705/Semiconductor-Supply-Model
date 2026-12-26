"""Database and preprocessing; concentration statistics stay outside model.py."""
from common import *
import collections, sqlite3, statistics

def main():
    cfg=config();year=int(cfg['baseline_year'])
    raw=read_csv(ROOT/'資料庫/輸入/月貿易資料.csv')
    catalog=read_csv(ROOT/'資料庫/輸入/材料清單.csv')
    audit={r['material_id']:r for r in read_csv(ROOT/'資料庫/輸入/原資料稽核.csv')}
    cmap={r['country']:r['iso3'] for r in read_csv(ROOT/'資料庫/輸入/國別對照.csv')}
    names={r['material_id']:r for r in catalog}
    ids={k for k,a in audit.items() if a['included_primary'].lower()=='true'}
    if cfg.get('material_ids'):ids=set(cfg['material_ids'])
    # Retain the original label separately; use narrower descriptions where necessary.
    names['M41']['material']='硬質多層印刷電路'
    annual=collections.defaultdict(lambda:[0.,0.,0,0,0])
    monthly=collections.defaultdict(float);codeannual=collections.defaultdict(lambda:[0.,0.]);coverage=collections.defaultdict(set)
    duplicate=set();bad=[]
    for index,r in enumerate(raw):
        mid=r['material_id']; y=int(r['year']);m=int(r['month']);c=r['country'];code=r['code']
        q=num(r['kg']);v=num(r['usd_thousand'])
        if q is None or v is None or q<0 or v<0 or not 1<=m<=12:raise ValueError(f'Invalid row {index+2}')
        key=(mid,y,m,c,code)
        if key in duplicate:raise ValueError(f'Duplicate key: {key}')
        duplicate.add(key)
        coverage[mid,y].add(m)
        a=annual[mid,y,c];a[0]+=q;a[1]+=v;a[2]+=1;a[3]+=int(q==0 and v>0);a[4]+=int(q>0 and v==0)
        if cmap.get(c)!='TWN' or not cfg['exclude_tw_reimports']:
            monthly[mid,y,m]+=q
        z=codeannual[mid,y,c,code];z[0]+=q;z[1]+=v
        if (q==0 and v>0) or (q>0 and v==0):
            bad.append({'row':index+2,'material_id':mid,'year':y,'month':m,'country':c,'kg':q,'usd_thousand':v,'flag':'zero_weight_positive_value' if q==0 else 'positive_weight_zero_value'})
    ar=[]
    for (mid,y,c),(q,v,n,zq,zv) in sorted(annual.items()):
        ar.append(dict(material_id=mid,material=names[mid]['material'],year=y,country=c,iso3=cmap.get(c,''),kg=q,usd_thousand=v,unit_value_usd_kg=1000*v/q if q>0 and v>0 else None,rows=n,zero_weight_value_rows=zq,zero_value_weight_rows=zv,excluded_reimport=int(cfg['exclude_tw_reimports'] and cmap.get(c)=='TWN')))
    pre=[];inputs=[]
    hist_end=min(year-1,int(cfg['history_end'])); hist_start=int(cfg['history_start'])
    recent_start=max(hist_start,year-3)
    for mid in sorted(ids):
        base=[r for r in ar if r['material_id']==mid and r['year']==year and not r['excluded_reimport'] and (r['kg']>0 or r['usd_thousand']>0)]
        Q=sum(r['kg'] for r in base)
        if Q<=0:continue
        pos=sorted((r for r in base if r['kg']>0),key=lambda r:(-r['kg'],r['country']))
        shares=[r['kg']/Q for r in pos]
        vals=[monthly.get((mid,year,m),0.) for m in range(1,13)]
        cv=statistics.stdev(vals)/statistics.mean(vals) if len(coverage[mid,year])==12 and statistics.mean(vals)>0 else None
        if len(coverage[mid,year])!=12:raise ValueError(f'Baseline incomplete for {mid}: select another material/year or fix data coverage')
        pr=dict(material_id=mid,material=names[mid]['material'],stage=names[mid]['stage'],baseline_year=year,total_kg=Q,total_usd_thousand=sum(r['usd_thousand'] for r in base),hhi=sum(s*s for s in shares),cr3=sum(shares[:3]),cr5=sum(shares[:5]),top_country=pos[0]['country'],top_share=shares[0],active_countries=len(pos),cv=cv,baseline_observed_months=len(coverage[mid,year]),code_count=int(names[mid]['codes']),basket_warning=int(int(names[mid]['codes'])>1),small_country_cr_warning=int(len(pos)<5))
        pre.append(pr)
        countries={r['country'] for r in base}
        for c in sorted(countries):
            b=next(r for r in base if r['country']==c)
            history=[r for r in ar if r['material_id']==mid and r['country']==c and hist_start<=r['year']<=hist_end and len(coverage[mid,r['year']])==12]
            recent=[r for r in history if r['year']>=recent_start]
            h=max((r['kg'] for r in history),default=0.)
            hr=max((r['kg'] for r in recent),default=0.)
            item=dict(material_id=mid,material=names[mid]['material'],stage=names[mid]['stage'],country=c,q=b['kg'],p=b['unit_value_usd_kg'],historical_max=h,recent_max=hr,potential=max(0.,h-b['kg']),recent_potential=max(0.,hr-b['kg']),history_years=len(history),history_start=hist_start,history_end=hist_end,share=b['kg']/Q,eligible=b['kg']>0,qualification='assumed_existing_trade_channel',capacity_source='historical_observed_flow_proxy',price_source='baseline_trade_unit_value',price_flag='available' if b['unit_value_usd_kg'] is not None else 'missing_nonpositive_q_or_value',zero_weight_value_rows=b['zero_weight_value_rows'],zero_value_weight_rows=b['zero_value_weight_rows'])
            inputs.append(item)
    write_csv(ROOT/'前處理/國別年度量值.csv',ar)
    write_csv(ROOT/'前處理/來源結構指標.csv',pre)
    write_csv(ROOT/'前處理/模型國別輸入.csv',inputs)
    write_csv(ROOT/'前處理/零值紀錄旗標.csv',bad)
    write_csv(ROOT/'前處理/材料與稅則範圍.csv',catalog)
    # CSV is the editable canonical input; SQLite is a regenerated inspection/query database.
    dbpath=ROOT/'資料庫/研究資料庫.sqlite'
    conn=sqlite3.connect(dbpath)
    def table(name, rows):
        conn.execute(f'DROP TABLE IF EXISTS "{name}"')
        rows=list(rows)
        if not rows:return
        cols=list(rows[0]);conn.execute(f'CREATE TABLE "{name}" ('+','.join('"'+c+'" '+('REAL' if isinstance(rows[0][c],(int,float)) else 'TEXT') for c in cols)+')')
        conn.executemany(f'INSERT INTO "{name}" VALUES ('+','.join('?' for _ in cols)+')',[tuple(r.get(c) for c in cols) for r in rows])
    table('monthly_trade',raw);table('material_catalog',catalog);table('annual_country',ar);table('preprocessing_indicators',pre);table('model_country_inputs',inputs);table('quality_flags',bad)
    conn.execute('CREATE INDEX IF NOT EXISTS idx_monthly_key ON monthly_trade(material_id,year,country)')
    conn.commit();conn.close()
    summary=dict(raw_monthly_rows=len(raw),source_first_year=min(int(r['year']) for r in raw),source_last_year=max(int(r['year']) for r in raw),catalog_materials=len(catalog),selected_materials=len(pre),baseline_year=year,history_start=hist_start,history_end=hist_end,recent_start=recent_start,exclude_tw_reimports=cfg['exclude_tw_reimports'],flag_zero_q_positive_v=sum(r['flag']=='zero_weight_positive_value' for r in bad),flag_positive_q_zero_v=sum(r['flag']=='positive_weight_zero_value' for r in bad),main_flag_zero_q_positive_v=sum(r['flag']=='zero_weight_positive_value' and r['material_id'] in ids for r in bad),main_flag_positive_q_zero_v=sum(r['flag']=='positive_weight_zero_value' and r['material_id'] in ids for r in bad),candidate_rows=len(inputs),missing_baseline_prices=sum(r['p'] is None and r['q']>0 for r in inputs))
    dump(ROOT/'前處理/資料摘要.json',summary)
    dump(ROOT/'前處理/模型輸入.json',{'config':cfg,'summary':summary,'materials':pre,'countries':inputs})
    print('Preprocessing:',json.dumps(summary,ensure_ascii=False))
    return pre,inputs

if __name__=='__main__':main()
