"""Rebuild governance scores from the frozen WGI workbook; partner outputs are audit references."""
from common import *
import collections,zipfile,io,hashlib,statistics,re
from openpyxl import load_workbook

DIMS=['va','pv','ge','rq','rl','cc']

def normalize(s):
    return s.replace('（','(').replace('）',')').replace('(有機封裝基板)','')

def main():
    cfg=config();path=ROOT/'資料庫/外部資料/wgidataset_with_sourcedata-2026.xlsx'
    meta=json.loads((path.parent/'WGI來源紀錄.json').read_text(encoding='utf-8'))
    if hashlib.sha256(path.read_bytes()).hexdigest()!=meta['sha256']:raise ValueError('Frozen WGI hash mismatch')
    wb=load_workbook(path,read_only=True,data_only=True);scores=collections.defaultdict(dict)
    for dim in DIMS:
        rows=wb[dim].iter_rows(values_only=True);head=next(rows)
        for row in rows:
            r=dict(zip(head,row));year=r.get('Year')
            if year is None or not 2017<=int(year)<=2025:continue
            value=r.get('Governance score (0-100)')
            if isinstance(value,(int,float)):
                key=(r['Economy (code)'],int(year))
                if dim in scores[key]:raise ValueError('Duplicate WGI dimensional key')
                scores[key][dim]=float(value)
    wb.close();out=[]
    for (iso,year),ds in sorted(scores.items()):
        mean=statistics.mean(ds.values()) if len(ds)==6 else None
        out.append(dict(iso3=iso,year=year,**{d:ds.get(d) for d in DIMS},dimensions=len(ds),governance_mean=mean,risk=1-mean/100 if mean is not None else None,risk_three=1-statistics.mean(ds[d] for d in ['pv','ge','rl'])/100 if all(d in ds for d in ['pv','ge','rl']) else None))
    write_csv(ROOT/'前處理/國家治理分數.csv',out)
    lookup={(r['iso3'],r['year']):r for r in out}
    cmap={r['country']:r['iso3'] for r in read_csv(ROOT/'資料庫/外部資料/國別對照.csv')}
    cmap.update({r['country']:r['iso3'] for r in read_csv(ROOT/'資料庫/輸入/國別對照.csv')})
    raw=read_csv(ROOT/'資料庫/輸入/月貿易資料.csv');base=json.loads((ROOT/'前處理/第二版模型輸入.json').read_text(encoding='utf-8'))
    ids={m['material_id'] for m in base['materials']};totals=collections.defaultdict(lambda:[0.,0.]);months=collections.defaultdict(lambda:[0.,0.])
    for r in raw:
        if r['material_id'] not in ids or cmap.get(r['country'])=='TWN':continue
        key=(r['material_id'],int(r['year']),r['country']);totals[key][0]+=float(r['kg']);totals[key][1]+=float(r['usd_thousand'])*1000
        if int(r['year']) in cfg['risk_window']:
            k=(r['material_id'],(int(r['year'])-min(cfg['risk_window']))*12+int(r['month'])-1,r['country'])
            months[k][0]+=float(r['kg']);months[k][1]+=float(r['usd_thousand'])*1000
    country=[];mapping=[];missing=[]
    for r in base['countries']:
        iso=cmap.get(r['country'],r.get('iso3',''));g=lookup.get((iso,cfg['risk_year']),{});risk=g.get('risk')
        r.update(iso3=iso,governance_mean=g.get('governance_mean'),governance_risk=risk,risk_lower=risk if risk is not None else 0.,risk_upper=risk if risk is not None else 1.,risk_missing=risk is None)
        country.append(r);mapping.append({k:r[k] for k in ['material_id','country','iso3','q','p','governance_mean','governance_risk','risk_lower','risk_upper','risk_missing']})
        if risk is None:missing.append(mapping[-1])
    write_csv(ROOT/'前處理/模型治理配對.csv',mapping);write_csv(ROOT/'前處理/治理缺值.csv',missing,list(mapping[0]))
    # Recalculate same-window, value-based concentration; keep quantity-based analogue separate.
    indicators=[];contrib=[]
    for m in base['materials']:
        mid=m['material_id'];cs=sorted({c for (i,y,c) in totals if i==mid and y in cfg['risk_window']})
        pooled={c:[sum(totals.get((mid,y,c),[0,0])[j] for y in cfg['risk_window']) for j in [0,1]] for c in cs}
        sums=[sum(v[j] for v in pooled.values()) for j in [0,1]];row=dict(material_id=mid,material=m['material'],stage=m['stage'])
        for j,label in [(0,'quantity'),(1,'value')]:
            lo=hi=hhi=0.
            for c,v in pooled.items():
                # Match governance to each flow year, then value/quantity weight within country.
                vals=[(totals.get((mid,y,c),[0,0])[j],lookup.get((cmap.get(c,''),y),{}).get('risk')) for y in cfg['risk_window']]
                den=sum(vv for vv,rr in vals);known=all(rr is not None for vv,rr in vals if vv>0)
                lower=sum(vv*(rr if rr is not None else 0.) for vv,rr in vals)/den if den else 0.
                upper=sum(vv*(rr if rr is not None else 1.) for vv,rr in vals)/den if den else 0.
                share=v[j]/sums[j] if sums[j] else 0.;hhi+=share**2;lo+=share**2*lower;hi+=share**2*upper
                contrib.append(dict(material_id=mid,country=c,basis=label,share=share,risk_lower=lower,risk_upper=upper,complete=known,contribution_lower=10000*share**2*lower,contribution_upper=10000*share**2*upper))
            row.update({label+'_hhi':10000*hhi,label+'_risk_lower':10000*lo,label+'_risk_upper':10000*hi})
        row['annual_mean_import_usd']=sums[1]/len(cfg['risk_window']);row['value_top_country']=max(cs,key=lambda c:(pooled[c][1],c));row['value_top_share']=pooled[row['value_top_country']][1]/sums[1]
        row['quantity_top_country']=max(cs,key=lambda c:(pooled[c][0],c))
        indicators.append(row)
    write_csv(ROOT/'前處理/材料治理風險指標.csv',indicators);write_csv(ROOT/'前處理/治理風險逐項貢獻.csv',contrib)
    with zipfile.ZipFile(ROOT/'資料庫/組員成果/專題成果.zip') as z:
        name=next(n for n in z.namelist() if n.endswith('.xlsx') and not n.startswith('__MACOSX'))
        wb=load_workbook(io.BytesIO(z.read(name)),read_only=True,data_only=True)
        partner=[];by={normalize(m['material']):m['material_id'] for m in base['materials']}
        for vals in wb['風險排行榜'].iter_rows(min_row=5,max_row=37,values_only=True):
            mid=by.get(normalize(vals[1]))
            if mid is None:raise ValueError('Unmatched partner material '+str(vals[1]))
            partner.append(dict(material_id=mid,material=vals[1],partner_top_country=vals[3],partner_governance_score=vals[5],partner_value_hhi=vals[6],partner_risk_index=vals[7],partner_annual_import_million=vals[8],partner_top_import_million=vals[9],partner_cost_million=vals[11],partner_quadrant=vals[12],partner_bootstrap_share=vals[15],usage='金額與治理指標僅供對照；重算後入模；既有成本與模擬比例不當模型參數'))
        wb.close()
    write_csv(ROOT/'資料庫/組員成果/組員指標對照.csv',partner)
    byind={r['material_id']:r for r in indicators};compare=[]
    for p in partner:
        r=byind[p['material_id']];compare.append(dict(material_id=p['material_id'],material=p['material'],partner_annual_import_million=p['partner_annual_import_million'],recomputed_annual_import_million=r['annual_mean_import_usd']/1e6,annual_import_difference_million=r['annual_mean_import_usd']/1e6-p['partner_annual_import_million'],partner_risk_index=p['partner_risk_index'],recomputed_risk_lower=r['value_risk_lower'],recomputed_risk_upper=r['value_risk_upper'],risk_index_note='治理逐年配對後以各國金額加權；組員未提供計算程式，差異保留不硬調整'))
    write_csv(ROOT/'前處理/組員與重算差異.csv',compare)
    dump(ROOT/'前處理/第三版模型輸入.json',dict(config=cfg,materials=base['materials'],countries=country,indicators=indicators))
    dump(ROOT/'前處理/治理資料摘要.json',dict(score_rows=len(out),matched_model_rows=len(country)-len(missing),missing_model_rows=len(missing),partner_materials=len(partner),partner_high_quadrant=sum(str(p['partner_quadrant']).startswith('高風險：') for p in partner),wgi_sha256=meta['sha256'],risk_year=cfg['risk_year'],risk_window=cfg['risk_window'],not_probability=True,partner_monte_carlo_reused=False))
    print('Governance prepared:',len(out),'scores;',len(missing),'missing candidate rows')

if __name__=='__main__':main()
