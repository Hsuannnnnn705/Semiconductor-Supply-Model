"""Economic constraints, independent allocation checks, source matching and regression checks."""
from common import *
from model_v3 import solve
import collections,statistics

def main():
    b=json.loads((ROOT/'前處理/第三版模型輸入.json').read_text(encoding='utf-8'));ui=json.loads((ROOT/'輸出結果/第三版互動資料.json').read_text(encoding='utf-8'));checks=[]
    def check(name,ok,n=1,detail=''):checks.append(dict(check=name,passed=bool(ok),observations=n,detail=detail))
    def close(a,b):return abs(a-b)<=max(1e-5,1e-7*max(abs(a),abs(b)))
    check('All 33 materials preserved',len(b['materials'])==33 and len(ui['primary'])==33,33)
    partner=read_csv(ROOT/'資料庫/組員成果/組員指標對照.csv');check('Partner materials matched one to one',len(partner)==len({r['material_id'] for r in partner})==33,33)
    diff=read_csv(ROOT/'前處理/組員與重算差異.csv');check('Partner annual value agrees within stated 0.01 million rounding',all(abs(float(r['annual_import_difference_million']))<.011 for r in diff),len(diff),'Governance scores are independently recalculated, not forced to rounded partner results.')
    old=read_csv(ROOT/'基準版本/第二版/三模式比較.csv');new=read_csv(ROOT/'輸出結果/三模式基準重算.csv');idx={(r['material_id'],r['mode']):r for r in old}
    fields=['baseline_kg','loss_kg','replacement_kg','gap_rate','replacement_spend_usd','delta_cost_usd'];reg=[]
    for r in new:
        o=idx[r['material_id'],r['mode']];reg.append(all((not o[k] and not r[k]) or (o[k] and r[k] and close(float(o[k]),float(r[k]))) for k in fields))
    check('M0/M1/M2 independently reproduce all v2 baseline results',all(reg),len(reg))
    scenarios=ui['scenarios'];bases={(r['material_id'],r['shock_country'],r['shock_fraction']):r for r in scenarios if r['mode']=='export_screen'}
    quantity=[];budget=[];risk=[];fallback=[];allocchecks=[];reported=[]
    for r in scenarios:
        if r['mode']!='risk_budget':continue
        a=bases[r['material_id'],r['shock_country'],r['shock_fraction']]
        quantity.append(close(r['replacement_kg'],a['replacement_kg']) and close(r['gap_kg'],a['gap_kg']) and close(r['replacement_kg']+r['gap_kg'],r['loss_kg']))
        if r['budget_certified']:
            budget.append(r['replacement_spend_usd']<=r['budget_limit_usd']+max(.02,r['budget_limit_usd']*1e-7))
            risk.append(r['replacement_governance_exposure']<=r['base_replacement_governance_exposure']+1e-8)
        if r['optimization_status']=='fallback_missing_candidate_prices':fallback.append(a['unpriced_capacity_kg']>0 and not r['budget_certified'])
        key=r['material_id']+'|'+r['shock_country']+'|'+str(r['shock_fraction'])+'|risk_budget|'+str(r['budget_premium'])
        aa=ui['allocations'][key];Q=r['baseline_kg'];allocchecks.append(all(x['country']!=r['shock_country'] and -1e-7<=x['x']<=x['cap']+max(1e-5,Q*1e-7) for x in aa) and close(sum(x['x'] for x in aa),r['replacement_kg']))
        reported.append(close(sum(x['x']*x['risk'] for x in aa)/Q,r['replacement_governance_exposure']))
    check('Every M3 scenario preserves maximum M1 replacement and mass balance',all(quantity),len(quantity))
    check('Every certified allocation meets acquisition budget',all(budget),len(budget))
    check('Every certified allocation weakly reduces governance exposure',all(risk),len(risk))
    check('Every allocation obeys source capacities and excludes disrupted source',all(allocchecks),len(allocchecks))
    check('Reported exposure independently reaggregates from country allocations',all(reported),len(reported))
    check('Missing candidate prices explicitly prevent budget certification',all(fallback),len(fallback))
    scores=read_csv(ROOT/'前處理/國家治理分數.csv');check('Only complete six-dimensional scores are treated as observed risk',all((int(r['dimensions'])==6 and r['risk']!='' and 0<=float(r['risk'])<=1) or (int(r['dimensions'])<6 and not r['risk']) for r in scores),len(scores))
    paired=read_csv(ROOT/'前處理/模型治理配對.csv');check('Missing governance is bounded explicitly, never silently zero-imputed',all(float(r['risk_lower'])==0 and float(r['risk_upper'])==1 for r in paired if r['risk_missing']=='True'),sum(r['risk_missing']=='True' for r in paired))
    check('No Taiwan reimports in model candidate set',all(r['iso3']!='TWN' for r in b['countries']),len(b['countries']))
    front=collections.defaultdict(list)
    for r in ui['frontier']:front[r['material_id']].append(r)
    monotonic=[]
    for rows in front.values():
        rows.sort(key=lambda r:r['budget_premium']);monotonic.append(all(rows[i+1]['replacement_governance_exposure']<=rows[i]['replacement_governance_exposure']+1e-8 for i in range(len(rows)-1)))
    check('Larger budgets never worsen optimized primary governance exposure',all(monotonic),len(monotonic))
    # Hand-solvable fixture: 100kg shock; cheap/risky $1, safer $2; $150 budget gives 50/50.
    def source(c,q,p,cap,risk):return dict(country=c,q=q,p=p,existing_positive_import=True,potential=cap,recent_potential=cap,eligible=True,export_context={},risk_upper=risk,risk_lower=risk,risk_missing=False)
    fixture=[source('K',100,1,0,.5),source('A',10,1,100,.9),source('B',10,2,100,.1)]
    z,a,_=solve(fixture,'K',d=1,realization=1,markup=0,premium=.5)
    amounts={r['country']:r['x'] for r in a}
    check('Hand-solved binding budget optimum: 50kg cheap + 50kg safer',close(amounts['A'],50) and close(amounts['B'],50) and close(z['replacement_spend_usd'],150))
    zz,_,_=solve(fixture,'K',d=1,realization=1,markup=0,premium=0)
    check('Zero budget premium remains at least-cost spend',close(zz['replacement_spend_usd'],100))
    tiny=[source('K',1.,1,0,.5),source('A',1e9,1,1.,.9),source('B',1e9,2,1.,.1)]
    zz,aa,_=solve(tiny,'K',d=.25,realization=1,markup=0,premium=.5)
    check('Tiny source shock in billion-kg market preserves exact quantity and binding budget',close(sum(r['x'] for r in aa),.25) and close(zz['replacement_spend_usd'],.375) and close(next(r['x'] for r in aa if r['country']=='B'),.125))
    unknown=[dict(r,p=None) if r['country']=='B' else r for r in fixture];zz,_,_=solve(unknown,'K',d=1,realization=1,markup=0)
    check('Unpriced unused capacity also prevents false minimum-cost certification',zz['optimization_status']=='fallback_missing_candidate_prices' and not zz['budget_certified'])
    miss=[dict(r,risk_missing=True,risk_upper=1.,risk_lower=0.) if r['country']=='B' else r for r in fixture]
    upper,_,_=solve(miss,'K',d=1,realization=1,markup=0,premium=1,risk_bound='upper');lower,_,_=solve(miss,'K',d=1,realization=1,markup=0,premium=1,risk_bound='lower')
    check('Missing-score bounds produce different explicit policy scenarios',upper['replacement_governance_exposure']>lower['replacement_governance_exposure'] and upper['governance_missing_capacity_kg']>0)
    check('Zero disruption yields zero replacement without spurious optimization',solve(fixture,'K',d=0)[0]['optimization_status']=='no_replacement')
    reparse=json.loads((ROOT/'驗證/進口重新解析比較.json').read_text(encoding='utf-8'));check('Raw import reparse agrees with bundled normalized snapshot',reparse['changed_keys']==reparse['added_keys']==reparse['removed_keys']==0,reparse['new_rows'])
    write_csv(ROOT/'驗證/第三版模型檢查.csv',checks);dump(ROOT/'驗證/第三版模型檢查摘要.json',dict(checks=len(checks),passed=sum(r['passed'] for r in checks),all_passed=all(r['passed'] for r in checks),failures=[r for r in checks if not r['passed']]))
    print(json.dumps(checks,ensure_ascii=False),flush=True)
    if not all(r['passed'] for r in checks):raise SystemExit('V3 validation failed')

if __name__=='__main__':main()
