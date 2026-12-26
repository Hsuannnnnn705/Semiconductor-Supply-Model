"""Lexicographic allocation: maximum replacement, minimum governance exposure within cost budget.

Risk is a governance proxy, never an estimated interruption probability.
Price-incomplete problems retain M1 quantities/allocations and do not claim budget feasibility.
"""
from common import *
from model_v2 import simulate as simulate_v2
from scipy.optimize import linprog
import collections,statistics

def solve(items,shock_country,d=.5,realization=.3,markup=.2,premium=.1,window='long',capture=.05,export_year=2025,include_estimated=False,risk_bound='upper'):
    if premium<0 or risk_bound not in ['lower','upper']:raise ValueError('Invalid budget/risk bound')
    base,alloc,audit=simulate_v2(items,shock_country,d,realization,markup,window,'cost','export_screen',capture,export_year,include_estimated)
    out=dict(base,mode='risk_budget',mode_label='M3 預算內治理配置',budget_premium=premium,risk_bound=risk_bound)
    rr={r['country']:r for r in items};Q=base['baseline_kg'];target=base['replacement_kg']
    rows=[dict(a,risk=rr[a['country']]['risk_'+risk_bound],risk_missing=rr[a['country']]['risk_missing']) for a in alloc]
    def exposure(xs):return sum(r['x']*r['risk'] for r in xs)
    e0=exposure(rows);c0=base['replacement_spend_usd'];status='optimized'
    # An unpriced unused channel also prevents certification of minimum cost and the budget.
    if target<=max(1e-10,Q*1e-13):status='no_replacement'
    elif base['unpriced_capacity_kg']>0:status='fallback_missing_candidate_prices'
    else:
        # Normalize to this replacement target, not the entire material market.
        # Otherwise sub-kg shocks in huge markets disappear inside LP feasibility tolerance.
        scale=target;P=c0/target;costs=[r['price']/P for r in rows];risks=[r['risk'] for r in rows]
        bounds=[(0,min(r['cap']/scale,1.)) for r in rows];t=1.;budget=c0*(1+premium)
        options=dict(primal_feasibility_tolerance=1e-9,dual_feasibility_tolerance=1e-9)
        lp=linprog(risks,A_ub=[costs],b_ub=[budget/(P*scale)],A_eq=[[1.]*len(rows)],b_eq=[t],bounds=bounds,method='highs',options=options)
        if not lp.success:raise RuntimeError('Governance LP failed: '+lp.message)
        # Second objective removes arbitrary cost among governance-equivalent allocations.
        second=linprog(costs,A_ub=[costs,risks],b_ub=[budget/(P*scale),lp.fun+1e-10],A_eq=[[1.]*len(rows)],b_eq=[t],bounds=bounds,method='highs',options=options)
        if not second.success:raise RuntimeError('Cost tie-break LP failed: '+second.message)
        for r,x in zip(rows,second.x):r['x']=max(0.,float(x)*scale)
    spend=None if any(r['price'] is None and r['x']>max(1e-8,Q*1e-12) for r in rows) else sum(r['x']*r['price'] for r in rows if r['price'] is not None)
    e1=exposure(rows);pk=next((r['p'] for r in items if r['country']==shock_country),None)
    out.update(optimization_status=status,budget_certified=status=='optimized',minimum_cost_usd=c0 if base['unpriced_capacity_kg']==0 else None,budget_limit_usd=c0*(1+premium) if c0 is not None and base['unpriced_capacity_kg']==0 else None,replacement_spend_usd=spend,delta_cost_usd=spend-pk*target if spend is not None and pk is not None else (0. if target==0 else None),additional_spend_vs_m1_usd=spend-c0 if spend is not None and c0 is not None else None,base_replacement_governance_exposure=e0/Q,replacement_governance_exposure=e1/Q,governance_exposure_reduction=(e0-e1)/e0 if e0>0 else None,average_replacement_governance_risk=e1/target if target>0 else None,governance_missing_capacity_kg=sum(r['cap'] for r in rows if r['risk_missing']),cost_status='budget_feasible_governance_optimum' if status=='optimized' else base['cost_status'])
    if out['governance_missing_capacity_kg']>0:out['governance_note']='missing_WGI_uses_explicit_'+risk_bound+'_bound'
    else:out['governance_note']='complete_six_dimension_WGI'
    return out,rows,audit

def main():
    b=json.loads((ROOT/'前處理/第三版模型輸入.json').read_text(encoding='utf-8'));cfg=b['config'];groups=collections.defaultdict(list)
    for r in b['countries']:groups[r['material_id']].append(r)
    annual=read_csv(ROOT/'前處理/國別年度量值.csv');v={(r['material_id'],r['country']):float(r['usd_thousand']) for r in annual if int(r['year'])==cfg['baseline_year'] and r['excluded_reimport']=='0'}
    args=dict(realization=cfg['primary_realization'],markup=cfg['primary_markup'],capture=cfg['primary_export_capture'],export_year=cfg['export_year'],include_estimated=cfg['primary_include_estimated'])
    scenarios=[];primary=[];allocation=[];trace=[];selection=[];frontier=[];bounds=[];ui_alloc={};modes=[]
    for m in b['materials']:
        mid=m['material_id'];rs=groups[mid];positive=[r for r in rs if r['q']>0]
        topq=max(positive,key=lambda r:(r['q'],r['country']))['country']
        topv=max(positive,key=lambda r:(v.get((mid,r['country']),0),r['country']))['country']
        riskc=max(positive,key=lambda r:((v.get((mid,r['country']),0)/max(1.,sum(v.get((mid,z['country']),0) for z in positive)))**2*r['risk_upper'],r['country']))['country']
        identity=dict(material_id=mid,material=m['material'],stage=m['stage'])
        for label,c in [('quantity_top',topq),('value_top',topv),('governance_contribution_top',riskc)]:selection.append(dict(identity,selection=label,shock_country=c))
        for mode in ['historical','export_screen','export_expand']:
            z,_,_=simulate_v2(rs,topq,d=cfg['primary_shock'],mode=mode,**args);modes.append(dict(identity,**z))
        for source in positive:
            c=source['country']
            for d in sorted(set(cfg['shock_grid']+[cfg['primary_shock']])):
                z,aa,_=simulate_v2(rs,c,d=d,mode='export_screen',**args);base=dict(identity,**z,optimization_status='cost_baseline',budget_premium=None);scenarios.append(base)
                ui_alloc[mid+'|'+c+'|'+str(d)+'|export_screen|0']=[dict(country=a['country'],x=a['x'],cap=a['cap'],price=a['price'],risk=next(r['risk_upper'] for r in rs if r['country']==a['country'])) for a in aa]
                for premium in cfg['budget_premiums']:
                    z,aa,au=solve(rs,c,d=d,premium=premium,**args);row=dict(identity,**z);scenarios.append(row)
                    ui_alloc[mid+'|'+c+'|'+str(d)+'|risk_budget|'+str(premium)]=[{k:a[k] for k in ['country','x','cap','price','risk']} for a in aa]
                    if c==topq and d==cfg['primary_shock']:
                        frontier.append(row)
                        if premium==cfg['primary_budget_premium']:
                            primary.append(row);allocation.extend(dict(identity,shock_country=c,**a) for a in aa);trace.extend(dict(identity,shock_country=c,**a) for a in au)
                if c in {topq,topv,riskc} and d==cfg['primary_shock']:
                    z,_,_=solve(rs,c,d=d,premium=cfg['primary_budget_premium'],risk_bound='lower',**args);bounds.append(dict(identity,**z))
        print('M3 computed',mid,flush=True)
    for label,rows in [('主情境材料結果.csv',primary),('全部單國情境.csv',scenarios),('預算與治理權衡.csv',frontier),('主情境替代配置.csv',allocation),('容量限制追溯.csv',trace),('中斷來源選擇.csv',selection),('治理缺值下界情境.csv',bounds),('三模式基準重算.csv',modes)]:write_csv(ROOT/'輸出結果'/label,rows)
    idx={r['material_id']:r for r in primary};old={r['material_id']:r for r in read_csv(ROOT/'基準版本/第二版/主情境材料結果.csv')};comparison=[]
    for mid,r in idx.items():
        o=old[mid];comparison.append(dict(material_id=mid,material=r['material'],m1_gap_rate=float(o['gap_rate']),m3_gap_rate=r['gap_rate'],gap_difference_pp=100*(r['gap_rate']-float(o['gap_rate'])),m1_replacement_spend_usd=num(o['replacement_spend_usd']),m3_replacement_spend_usd=r['replacement_spend_usd'],additional_spend_usd=r['additional_spend_vs_m1_usd'],governance_exposure_reduction=r['governance_exposure_reduction'],optimization_status=r['optimization_status']))
    write_csv(ROOT/'輸出結果/第二三版比較.csv',comparison)
    summary=dict(version='第三版',materials=len(primary),scenarios=len(scenarios),budget_frontier_rows=len(frontier),optimized_primary=sum(r['optimization_status']=='optimized' for r in primary),missing_price_fallback_primary=sum(r['optimization_status']=='fallback_missing_candidate_prices' for r in primary),no_replacement_primary=sum(r['optimization_status']=='no_replacement' for r in primary),governance_improved_primary=sum((r['governance_exposure_reduction'] or 0)>1e-6 for r in primary),median_gap=statistics.median(r['gap_rate'] for r in primary),budget_premium=cfg['primary_budget_premium'],baseline_year=cfg['baseline_year'],risk_year=cfg['risk_year'],max_gap_change_vs_v2=max(abs(r['gap_difference_pp']) for r in comparison),not_probability=True)
    dump(ROOT/'輸出結果/結果摘要.json',summary)
    dump(ROOT/'輸出結果/第三版互動資料.json',dict(config=cfg,summary=summary,materials=b['materials'],indicators=b['indicators'],primary=primary,scenarios=scenarios,allocations=ui_alloc,selection=selection,comparison=comparison,frontier=frontier))
    print(json.dumps(summary,ensure_ascii=False),flush=True)

if __name__=='__main__':main()
