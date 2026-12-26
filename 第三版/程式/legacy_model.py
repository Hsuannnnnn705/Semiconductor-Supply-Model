"""Supply loss and bounded replacement model. No concentration-index inputs.

First maximize replacement quantity; conditional on that quantity, minimize
linear acquisition cost. Sorting marginal prices is an exact solution of this
continuous bounded allocation problem, not a heuristic for general networks.
"""
from common import *
import collections,itertools

def apply_overrides(items, overrides):
    items=[dict(r) for r in items]
    for o in overrides:
        if not o.get('material_id') or not o.get('country'):continue
        r=next((r for r in items if r['material_id']==o['material_id'] and r['country']==o['country']),None)
        if r is None:
            sibling=next((s for s in items if s['material_id']==o['material_id']),None)
            if sibling is None:raise ValueError('Unknown override material '+o['material_id'])
            r=dict(sibling,country=o['country'],q=0.,p=None,share=0.,historical_max=0.,recent_max=0.,potential=0.,recent_potential=0.,eligible=False)
            items.append(r)
        if o.get('eligible','').strip():
            if o['eligible'] not in ['0','1']:raise ValueError('eligible must be 0 or 1')
            r['eligible']=o['eligible']=='1';r['qualification']='user_entered_not_independently_verified'
        cap=num(o.get('extra_capacity_kg'));price=num(o.get('unit_cost_usd_per_kg'))
        if cap is not None:
            if cap<0:raise ValueError('Negative extra capacity')
            r['potential']=r['recent_potential']=cap;r['capacity_source']='user_override_before_realization_factor'
        if price is not None:
            if price<=0:raise ValueError('Price must be positive')
            r['p']=price;r['price_source']='user_override';r['price_flag']='user_override'
        r['evidence_note']=o.get('evidence_note','');r['evidence_url']=o.get('evidence_url','')
    return items

def allocate(target, candidates, strategy='cost'):
    """Return allocations; missing prices retain quantity capacity but cost is NA."""
    rows=[dict(r,x=0.) for r in candidates if r['cap']>0]
    if strategy=='none':return rows
    target=min(max(0.,target),sum(r['cap'] for r in rows))
    if strategy=='cost':
        # Unknown price: allocate after priced channels only for a reproducible quantity result.
        # Its presence invalidates claims of a known global cost optimum.
        ordered=sorted(rows,key=lambda r:(r['price'] is None,r['price'] or 0.,r['country']))
        remaining=target
        for r in ordered:r['x']=min(r['cap'],remaining);remaining=max(0.,remaining-r['x'])
    elif strategy=='proportional':
        remaining=target
        active=rows[:]
        while remaining>max(1e-8,target*1e-12) and active:
            sw=sum(r['q'] for r in active)
            weights={r['country']:(r['q']/sw if sw>0 else 1/len(active)) for r in active}
            used=0.
            for r in active:
                add=min(r['cap']-r['x'],remaining*weights[r['country']]);r['x']+=add;used+=add
            if used<=0:break
            remaining=max(0.,remaining-used)
            active=[r for r in active if r['cap']-r['x']>max(1e-9,r['cap']*1e-12)]
    else:raise ValueError(strategy)
    return rows

def simulate(items, shock_country, d=.5, realization=.3, markup=.2, window='long', strategy='cost'):
    for v in [d,realization]:
        if not 0<=v<=1:raise ValueError('Shock and realization must lie in [0,1]')
    if markup<0:raise ValueError('Markup must be nonnegative')
    Q=sum(r['q'] for r in items)
    if Q<=0:raise ValueError('No positive baseline')
    k=next((r for r in items if r['country']==shock_country),None)
    loss=(k['q'] if k else 0.)*d
    pk=k['p'] if k else None
    candidates=[]
    for r in items:
        A=r['recent_potential'] if window=='recent' else r['potential']
        cap=max(0.,realization*A) if r['eligible'] and r['country']!=shock_country else 0.
        if A>0 and r['eligible'] and r['country']!=shock_country:candidates.append(dict(country=r['country'],q=r['q'],potential=A,cap=cap,price=r['p']*(1+markup) if r['p'] is not None else None,p=r['p'],qualification=r['qualification'],capacity_source=r['capacity_source']))
    allocations=allocate(loss,candidates,strategy)
    replaced=sum(r['x'] for r in allocations);gap=max(0.,loss-replaced)
    unknown_used=sum(r['x'] for r in allocations if r['price'] is None)
    unknown_cap=sum(r['cap'] for r in candidates if r['price'] is None)
    spend=None if unknown_used>max(1e-8,Q*1e-12) else sum(r['x']*r['price'] for r in allocations if r['price'] is not None)
    delta=spend-pk*replaced if spend is not None and pk is not None else (0. if replaced==0 else None)
    if loss==0:status='no_loss'
    elif strategy=='none':status='no_replacement'
    elif unknown_cap>0:status='missing_candidate_price_not_certified_optimal'
    else:status='complete_prices_conditional_optimum' if strategy=='cost' else 'complete_prices_comparator'
    out=dict(shock_country=shock_country,shock_fraction=d,realization_fraction=realization,markup_fraction=markup,history_window=window,strategy=strategy,baseline_kg=Q,shock_source_kg=k['q'] if k else 0.,loss_kg=loss,remaining_original_kg=Q-loss,total_potential_kg=sum(r['potential'] for r in candidates),effective_capacity_kg=sum(r['cap'] for r in candidates),replacement_kg=replaced,gap_kg=gap,gap_rate=gap/Q,replacement_rate=replaced/loss if loss>0 else None,replacement_spend_usd=spend,delta_cost_usd=delta,lost_source_unit_value=pk,unpriced_capacity_kg=unknown_cap,unpriced_replacement_kg=unknown_used,cost_status=status,qualification_status='assumed_cross_country_substitutability',shock_critical_fraction=sum(r['cap'] for r in candidates)/k['q'] if k and k['q']>0 else None)
    return out,allocations
