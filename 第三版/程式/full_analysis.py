"""Restore all baseline modes, strategy comparisons and parameter sensitivity tables."""
from common import *
from model_v2 import simulate
import collections,itertools,sqlite3,statistics

def main():
    b=json.loads((ROOT/'前處理/第三版模型輸入.json').read_text(encoding='utf-8'));cfg=b['config'];groups=collections.defaultdict(list)
    for r in b['countries']:groups[r['material_id']].append(r)
    grid=[];esens=[];strategies=[];common=[];modes=[]
    args=dict(d=cfg['primary_shock'],realization=cfg['primary_realization'],markup=cfg['primary_markup'],capture=cfg['primary_export_capture'],export_year=cfg['export_year'],include_estimated=cfg['primary_include_estimated'])
    for m in b['materials']:
        mid=m['material_id'];rs=groups[mid];top=sorted(rs,key=lambda r:(-r['q'],r['country']))[0]['country'];identity=dict(material_id=mid,material=m['material'],stage=m['stage'])
        for mode in ['historical','export_screen','export_expand']:
            z,_,_=simulate(rs,top,mode=mode,**args);modes.append(dict(identity,**z))
            for d,g,p,w in itertools.product(sorted(set(cfg['shock_grid']+[cfg['primary_shock']])),sorted(set(cfg['realization_grid']+[cfg['primary_realization']])),sorted(set(cfg['markup_grid']+[cfg['primary_markup']])),['long','recent']):
                z,_,_=simulate(rs,top,d,g,p,w,mode=mode,capture=cfg['primary_export_capture'],export_year=cfg['export_year'],include_estimated=cfg['primary_include_estimated']);grid.append(dict(identity,**z))
            for strategy in ['none','proportional','cost']:
                z,_,_=simulate(rs,top,strategy=strategy,mode=mode,**args);strategies.append(dict(identity,**z))
            for c in cfg['common_shock_countries']:
                z,_,_=simulate(rs,c,mode=mode,**args);common.append(dict(identity,**z))
            if mode!='historical':
                for capture,year,quality in itertools.product(cfg['export_capture_grid'],cfg['export_year_grid'],cfg['export_quality_grid']):
                    z,_,_=simulate(rs,top,mode=mode,**dict(args,capture=capture,export_year=year,include_estimated=quality));esens.append(dict(identity,**z))
    third=read_csv(ROOT/'輸出結果/主情境材料結果.csv');four=modes+[dict(r,**{k:num(r[k]) for k in ['gap_rate','replacement_rate','replacement_spend_usd','delta_cost_usd','governance_exposure_reduction']}) for r in third]
    for f,rs in [('完整敏感度情境.csv',grid),('出口參數敏感度.csv',esens),('配置策略比較.csv',strategies),('共同來源國衝擊.csv',common),('四模式主情境比較.csv',four)]:
        fields=list(dict.fromkeys(k for r in rs for k in r));write_csv(ROOT/'輸出結果'/f,rs,fields)
    ann={ (r['material_id'],r['country']):float(r['usd_thousand'])*1000 for r in read_csv(ROOT/'前處理/國別年度量值.csv') if int(r['year'])==cfg['baseline_year'] and r['excluded_reimport']=='0'}
    countries=[dict(r,baseline_value_usd=ann.get((r['material_id'],r['country']),0.)) for r in b['countries']]
    summary=dict(core_sensitivity=len(grid),export_sensitivity=len(esens),strategy_comparison=len(strategies),common_shocks=len(common),four_mode_comparison=len(four),median_gaps={mode:statistics.median(float(r['gap_rate']) for r in four if r['mode']==mode) for mode in ['historical','export_screen','export_expand','risk_budget']})
    tool=dict(config=cfg,summary=json.loads((ROOT/'前處理/資料摘要.json').read_text(encoding='utf-8')),export_summary=json.loads((ROOT/'前處理/出口資料摘要.json').read_text(encoding='utf-8')),mapping_summary=json.loads((ROOT/'前處理/出口配對摘要.json').read_text(encoding='utf-8')),analysis_summary=summary,materials=b['materials'],countries=countries,indicators=b['indicators'])
    dump(ROOT/'輸出結果/完整工具資料.json',tool);dump(ROOT/'輸出結果/完整分析摘要.json',summary)
    con=sqlite3.connect(ROOT/'資料庫/研究資料庫.sqlite')
    for name,rows in [('v3_sensitivity',grid),('v3_export_sensitivity',esens),('v3_strategy_comparison',strategies),('v3_common_shocks',common),('v3_primary',third),('v3_governance',read_csv(ROOT/'前處理/模型治理配對.csv'))]:
        con.execute(f'DROP TABLE IF EXISTS {name}');cols=list(rows[0]);con.execute(f'CREATE TABLE {name} ('+','.join('"'+k+'"' for k in cols)+')');con.executemany(f'INSERT INTO {name} VALUES ('+','.join('?' for _ in cols)+')',[tuple(r.get(k) for k in cols) for r in rows])
    con.commit();con.close();print('Full analysis restored:',json.dumps(summary,ensure_ascii=False),flush=True)

if __name__=='__main__':main()
