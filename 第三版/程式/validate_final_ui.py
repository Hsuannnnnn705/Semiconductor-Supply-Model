"""Validate continuous offline M0-M3 calculations against Python and the delivered UI."""
from common import *
from playwright.sync_api import sync_playwright
from model_v2 import simulate as base_solve
from model_v3 import solve
import random,collections

def main():
    blob=json.loads((ROOT/'輸出結果/完整工具資料.json').read_text(encoding='utf-8'));old=json.loads((ROOT/'輸出結果/第三版互動資料.json').read_text(encoding='utf-8'));groups=collections.defaultdict(list)
    for r in blob['countries']:groups[r['material_id']].append(r)
    cases=[];expected=[]
    for r in old['scenarios']:
        cases.append(dict(mid=r['material_id'],country=r['shock_country'],d=r['shock_fraction'],g=.3,p=.2,w='long',s='cost',mode=r['mode'],rho=.05,year=2025,est=False,budget=r.get('budget_premium') or 0,rb='upper'));expected.append(r)
    rng=random.Random(20261217)
    for m in blob['materials']:
        mid=m['material_id'];rs=groups[mid];positive=[r for r in rs if r['q']>0]
        for n in range(15):
            mode=['historical','export_screen','export_expand','risk_budget'][n%4];c=rng.choice(positive)['country'];d=rng.choice([0.,.17,.63,1.]);g=rng.choice([0.,.13,.77,1.]);markup=.37;capture=.075;year=rng.choice([2024,2025]);est=rng.choice([False,True]);budget=rng.choice([0.,.07,.27,.83]);window=rng.choice(['long','recent']);strategy='cost' if mode=='risk_budget' else rng.choice(['cost','proportional','none']);bound=rng.choice(['upper','lower'])
            case=dict(mid=mid,country=c,d=d,g=g,p=markup,w=window,s=strategy,mode=mode,rho=capture,year=year,est=est,budget=budget,rb=bound);cases.append(case)
            if mode=='risk_budget':z,_,_=solve(rs,c,d,g,markup,budget,window,capture,year,est,bound)
            else:z,_,_=base_solve(rs,c,d,g,markup,window,strategy,mode,capture,year,est)
            expected.append(z)
    checks=[];errors=[];network=[]
    def check(name,ok,n=1):checks.append(dict(check=name,passed=bool(ok),observations=n))
    chrome=Path('C:/Program Files/Google/Chrome/Application/chrome.exe')
    if not chrome.exists():chrome=Path('C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe')
    with sync_playwright() as p:
        browser=p.chromium.launch(executable_path=str(chrome),headless=True,args=['--no-sandbox']);page=browser.new_page(viewport={'width':1480,'height':1100});page.on('pageerror',lambda e:errors.append(str(e)));page.on('request',lambda r:network.append(r.url));page.goto((ROOT/'模型工具.html').as_uri());page.wait_for_selector('#metrics .metric')
        got=page.evaluate('''cases=>cases.map(c=>{let r=MODEL_TEST.simulate(MODEL_TEST.groups[c.mid],c.country,c.d,c.g,c.p,c.w,c.s,c.mode,c.rho,c.year,c.est,c.budget,c.rb);return {baseline_kg:r.baseline_kg,loss_kg:r.loss_kg,replacement_kg:r.replacement_kg,gap_kg:r.gap_kg,gap_rate:r.gap_rate,replacement_rate:r.replacement_rate,replacement_spend_usd:r.replacement_spend_usd,delta_cost_usd:r.delta_cost_usd,replacement_governance_exposure:r.replacement_governance_exposure,optimization_status:r.optimization_status,budget_limit_usd:r.budget_limit_usd,budget_certified:r.budget_certified,solver_duality_gap:r.solver_duality_gap,quantity_sum:r.allocations.reduce((s,a)=>s+a.x,0),within_caps:r.allocations.every(a=>a.x>=-1e-7&&a.x<=a.cap+Math.max(1e-5,a.cap*1e-8))}})''',cases)
        failures=[]
        for i,(a,b) in enumerate(zip(got,expected)):
            fields=['baseline_kg','loss_kg','replacement_kg','gap_kg','gap_rate','replacement_rate','replacement_spend_usd','delta_cost_usd']
            if cases[i]['mode']=='risk_budget':fields+=['replacement_governance_exposure']
            bad=[]
            for k in fields:
                av=a.get(k);bv=b.get(k)
                if (av is None)!=(bv is None) or (av is not None and abs(av-bv)>max(.05 if 'usd' in k else 1e-6,abs(bv)*2e-6)):bad.append((k,av,bv))
            if bad:failures.append(dict(case=cases[i],differences=bad))
        check('Python/browser parity across all delivered cases and continuous off-grid settings',not failures,len(cases));dump(ROOT/'驗證/最終版數值差異.json',failures[:40])
        feasible=all(a['within_caps'] and abs(a['quantity_sum']-a['replacement_kg'])<=max(1e-5,a['replacement_kg']*1e-7) and (not a.get('budget_certified') or a['replacement_spend_usd']<=a['budget_limit_usd']+max(.02,a['budget_limit_usd']*1e-7)) for a in got)
        check('Live allocations conserve quantity and obey capacities and certified budgets',feasible,len(got))
        check('M3 continuous solver duality gap is negligible',all((a.get('solver_duality_gap') or 0)<1e-7 for a in got),len(got))
        for tab in ['database','preprocess','model','results']:
            page.locator('[data-tab="'+tab+'"]').click();check('Restored functional page '+tab,page.locator('#'+tab).is_visible())
        page.locator('[data-tab="model"]').click();page.select_option('#material','M34');page.select_option('#mode','risk_budget')
        page.locator('#budget').fill('17');page.locator('#budget').dispatch_event('input');page.locator('#shock').fill('63');page.locator('#shock').dispatch_event('input')
        check('Continuous budget and shock update immediately off old grid',page.evaluate('CURRENT.budget_premium===.17&&CURRENT.shock_fraction===.63'))
        check('Four-mode comparison and governance tradeoff render',page.locator('#modeCompare tbody tr').count()==4 and page.locator('#budgetCurve .barrow').count()==5)
        with page.expect_download() as ev:page.locator('#export').click()
        ev.value.save_as(ROOT/'驗證/最終版情境匯出.csv');r=read_csv(ROOT/'驗證/最終版情境匯出.csv')[0];check('Downloaded CSV preserves actual live settings',float(r['budget_premium'])==.17 and float(r['shock_fraction'])==.63 and r['mode']=='risk_budget')
        page.select_option('#mode','export_expand');page.select_option('#strategy','proportional');check('M0-M2 retain alternative strategy controls',page.locator('#strategy').is_enabled() and page.evaluate('CURRENT.strategy==="proportional"'))
        page.select_option('#mode','risk_budget');check('M3 clearly uses its own fixed-quantity budget objective',not page.locator('#strategy').is_enabled() and page.evaluate('CURRENT.strategy==="cost"'))
        text=page.locator('body').inner_text();banned=['組員','小組','修改建議','請修改','重跑','待補','草稿','Python','設定檔'];check('Public tool contains no team-directed editing guidance',not any(w in text for w in banned))
        page.locator('#reset').click();check('Reset restores baseline controls',page.evaluate('params().d===.5&&params().g===.3&&params().p===.2&&params().budget===.1&&params().mode==="risk_budget"'))
        page.screenshot(path=str(ROOT/'驗證/第三版工具_桌面.png'),full_page=True);page.set_viewport_size({'width':390,'height':844});page.screenshot(path=str(ROOT/'驗證/第三版工具_手機.png'),full_page=True)
        check('Mobile tool fits viewport',page.evaluate('document.documentElement.scrollWidth<=innerWidth+1'))
        check('No browser script errors',not errors,len(errors));check('Tool operates without remote requests',not any(x.startswith(('http:','https:')) for x in network),len(network))
        browser.close()
    dump(ROOT/'驗證/最終版工具檢查.json',dict(checks=checks,errors=errors,all_passed=all(r['passed'] for r in checks)));print(json.dumps(checks,ensure_ascii=False),flush=True)
    if not all(r['passed'] for r in checks):raise SystemExit('Final UI checks failed')

if __name__=='__main__':main()
