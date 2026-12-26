"""Three explicit information/assumption modes; exports are never identified as spare capacity."""
from common import *
from legacy_model import allocate
import collections,itertools,sqlite3,statistics

MODE_LABELS={'historical':'M0 初版歷史渠道','export_screen':'M1 出口限制既有渠道','export_expand':'M2 新增出口候選探索'}

def simulate(items,shock_country,d=.5,realization=.3,markup=.2,window='long',strategy='cost',mode='export_screen',capture=.05,export_year=2025,include_estimated=False):
    if mode not in MODE_LABELS:raise ValueError('Unknown mode')
    if not all(0<=x<=1 for x in [d,realization,capture]) or markup<0:raise ValueError('Invalid scenario range')
    Q=sum(r['q'] for r in items);k=next((r for r in items if r['country']==shock_country),None)
    if Q<=0:raise ValueError('No positive baseline')
    L=(k['q'] if k else 0.)*d;pk=k['p'] if k else None;cs=[];audit=[]
    key=f'{export_year}:'+('broad' if include_estimated else 'strict')
    for r in items:
        existing=r['existing_positive_import'];A=r['recent_potential'] if window=='recent' else r['potential'];hcap=realization*A if existing and r['eligible'] else 0.
        ctx=r['export_context'].get(key);usable=bool(ctx and ctx['usable']);ecap=capture*ctx['residual_pool_kg'] if usable else None
        cap=0.;reason='not_eligible';bind=False;fallback=False;new=False
        if r['country']==shock_country:reason='disrupted_source_excluded'
        elif r.get('eligibility_override') is False:reason='user_forbids_substitution'
        elif r.get('capacity_override_kg') is not None and (existing or r.get('eligibility_override') is True):
            cap=realization*r['capacity_override_kg'];reason='user_capacity_override_before_realization';new=not existing and cap>0
        elif existing and r['eligible']:
            if mode=='historical':cap=hcap;reason='historical_only'
            elif usable:cap=min(hcap,ecap);bind=ecap<hcap-1e-8;reason='min_historical_export_reference'
            else:cap=hcap;fallback=hcap>0;reason='export_missing_or_inconsistent_keep_history'
        elif mode=='export_expand' and not existing and usable:
            cap=ecap;new=cap>0;reason='new_export_country_unverified_compatibility'
        record=dict(country=r['country'],q=r['q'],potential=A,cap=cap,price=r['p']*(1+markup) if r['p'] is not None else None,p=r['p'],historical_cap=hcap,export_cap=ecap,export_usable=usable,export_pool=ctx['residual_pool_kg'] if usable else None,export_reference_kg=ctx['export_kg'] if usable else None,export_unit_value=ctx['export_unit_value_usd_kg'] if usable else None,new_candidate=new,existing_positive_import=existing,export_binding=bind,fallback=fallback,capacity_reason=reason,export_reason=ctx['reason'] if ctx else 'context_not_available',qualification='assumed_existing_channel' if existing else 'new_country_grade_and_qualification_unverified')
        audit.append(record)
        if cap>0:cs.append(record)
    allocations=allocate(L,cs,strategy);replacement=sum(r['x'] for r in allocations);G=max(0.,L-replacement)
    unknowncap=sum(r['cap'] for r in cs if r['price'] is None);unknownused=sum(r['x'] for r in allocations if r['price'] is None)
    spend=None if unknownused>max(1e-8,Q*1e-12) else sum(r['x']*r['price'] for r in allocations if r['price'] is not None)
    delta=spend-pk*replacement if spend is not None and pk is not None else (0. if replacement==0 else None)
    status='no_loss' if L==0 else 'no_replacement' if strategy=='none' else 'missing_candidate_price_not_certified_optimal' if unknowncap>0 else 'complete_prices_conditional_optimum' if strategy=='cost' else 'complete_prices_comparator'
    out=dict(mode=mode,mode_label=MODE_LABELS[mode],shock_country=shock_country,shock_fraction=d,realization_fraction=realization,markup_fraction=markup,history_window=window,strategy=strategy,export_capture_fraction=capture,export_year=export_year,include_estimated=include_estimated,baseline_kg=Q,loss_kg=L,remaining_original_kg=Q-L,replacement_kg=replacement,gap_kg=G,gap_rate=G/Q,replacement_rate=replacement/L if L>0 else None,effective_capacity_kg=sum(r['cap'] for r in cs),replacement_spend_usd=spend,delta_cost_usd=delta,unpriced_capacity_kg=unknowncap,unpriced_replacement_kg=unknownused,cost_status=status,export_binding_sources=sum(r['export_binding'] for r in audit),history_fallback_capacity_kg=sum(r['cap'] for r in audit if r['fallback']),new_candidate_count=sum(r['new_candidate'] for r in audit),new_source_replacement_kg=sum(r['x'] for r in allocations if r['new_candidate']),qualification_status='HS6_market_scale_does_not_verify_CCC_grade_or_spare_capacity')
    return out,allocations,audit

def main():
    b=json.loads((ROOT/'前處理/第二版模型輸入.json').read_text(encoding='utf-8'));cfg=b['config'];groups=collections.defaultdict(list)
    for r in b['countries']:groups[r['material_id']].append(r)
    comparison=[];primary=[];allocs=[];audits=[];grid=[];esens=[];strategies=[];common=[]
    baseargs=dict(d=cfg['primary_shock'],realization=cfg['primary_realization'],markup=cfg['primary_markup'],capture=cfg['primary_export_capture'],export_year=cfg['export_year'],include_estimated=cfg['primary_include_estimated'])
    for m in b['materials']:
        mid=m['material_id'];rs=groups[mid];top=sorted(rs,key=lambda r:(-r['q'],r['country']))[0]['country'];identity=dict(material_id=mid,material=m['material'],stage=m['stage'],baseline_year=cfg['baseline_year'])
        for mode in MODE_LABELS:
            result,a,au=simulate(rs,top,mode=mode,**baseargs);row=dict(identity,**result);comparison.append(row)
            allocs.extend(dict(identity,mode=mode,shock_country=top,**x) for x in a)
            audits.extend(dict(identity,mode=mode,shock_country=top,**x) for x in au)
            if mode==cfg['primary_mode']:primary.append(row)
            for d,g,p,w in itertools.product(sorted(set(cfg['shock_grid']+[cfg['primary_shock']])),sorted(set(cfg['realization_grid']+[cfg['primary_realization']])),sorted(set(cfg['markup_grid']+[cfg['primary_markup']])),['long','recent']):
                z,_,_=simulate(rs,top,d,g,p,w,mode=mode,capture=cfg['primary_export_capture'],export_year=cfg['export_year'],include_estimated=cfg['primary_include_estimated']);grid.append(dict(identity,**z))
            for s in ['none','proportional','cost']:
                z,_,_=simulate(rs,top,strategy=s,mode=mode,**baseargs);strategies.append(dict(identity,**z))
            for c in cfg['common_shock_countries']:
                z,_,_=simulate(rs,c,mode=mode,**baseargs);common.append(dict(identity,**z))
            if mode!='historical':
                for capture,year,quality in itertools.product(cfg['export_capture_grid'],cfg['export_year_grid'],cfg['export_quality_grid']):
                    opts=dict(baseargs,capture=capture,export_year=year,include_estimated=quality);z,_,_=simulate(rs,top,mode=mode,**opts);esens.append(dict(identity,**z))
    for mode in MODE_LABELS:
        rows=sorted((r for r in comparison if r['mode']==mode),key=lambda r:(-r['gap_rate'],r['material_id']))
        for rank,r in enumerate(rows,1):r['gap_rank']=rank
    primary.sort(key=lambda r:(-r['gap_rate'],r['material_id']))
    index={(r['material_id'],r['mode']):r for r in comparison};deltas=[]
    for m in b['materials']:
        mid=m['material_id'];a=index[mid,'historical'];s=index[mid,'export_screen'];e=index[mid,'export_expand']
        deltas.append(dict(material_id=mid,material=m['material'],m0_gap_rate=a['gap_rate'],m1_gap_rate=s['gap_rate'],m2_gap_rate=e['gap_rate'],screen_change_pp=100*(s['gap_rate']-a['gap_rate']),explore_change_pp=100*(e['gap_rate']-s['gap_rate']),binding_sources=s['export_binding_sources'],new_candidates=e['new_candidate_count'],new_replacement_kg=e['new_source_replacement_kg'],m1_cost_status=s['cost_status'],m2_cost_status=e['cost_status']))
    for f,rs in [('主情境材料結果.csv',primary),('三模式比較.csv',comparison),('新舊差異.csv',deltas),('主情境替代配置.csv',allocs),('容量限制逐項追溯.csv',audits),('敏感度情境結果.csv',grid),('出口參數敏感度.csv',esens),('配置策略比較.csv',strategies),('共同來源國衝擊.csv',common)]:write_csv(ROOT/'輸出結果'/f,rs)
    summary=dict(version='第二版',materials=len(primary),scenario_count=len(grid),export_sensitivity_scenarios=len(esens),comparison_rows=len(comparison),primary_mode=cfg['primary_mode'],m0_median_gap=statistics.median(r['gap_rate'] for r in comparison if r['mode']=='historical'),m1_median_gap=statistics.median(r['gap_rate'] for r in primary),m2_median_gap=statistics.median(r['gap_rate'] for r in comparison if r['mode']=='export_expand'),screen_changed_materials=sum(abs(r['screen_change_pp'])>1e-8 for r in deltas),expanded_improved_materials=sum(r['explore_change_pp']<-1e-8 for r in deltas),m0_zero_gap=sum(r['gap_rate']<1e-9 for r in comparison if r['mode']=='historical'),m1_zero_gap=sum(r['gap_rate']<1e-9 for r in primary),m2_zero_gap=sum(r['gap_rate']<1e-9 for r in comparison if r['mode']=='export_expand'),primary_cost_complete=sum(r['cost_status']=='complete_prices_conditional_optimum' for r in primary),expanded_cost_complete=sum(r['cost_status']=='complete_prices_conditional_optimum' for r in comparison if r['mode']=='export_expand'))
    dump(ROOT/'輸出結果/結果摘要.json',summary)
    payload=dict(config=cfg,summary=b['summary'],export_summary=b['export_summary'],mapping_summary=b['mapping_summary'],materials=b['materials'],countries=b['countries'],primary=primary,comparison=comparison,differences=deltas,sensitivity=grid,export_sensitivity=esens,strategies=strategies,common_shocks=common)
    dump(ROOT/'輸出結果/第二版互動資料.json',payload)
    con=sqlite3.connect(ROOT/'資料庫/研究資料庫.sqlite')
    for name,rows in [('scenario_results',grid),('export_parameter_sensitivity',esens),('model_comparison',comparison)]:
        con.execute(f'DROP TABLE IF EXISTS {name}');cols=list(rows[0]);con.execute(f'CREATE TABLE {name} ('+','.join('"'+k+'"' for k in cols)+')');con.executemany(f'INSERT INTO {name} VALUES ('+','.join('?' for _ in cols)+')',[tuple(r.get(k) for k in cols) for r in rows])
    con.commit();con.close();print('V2 model:',json.dumps(summary,ensure_ascii=False))

if __name__=='__main__':main()
