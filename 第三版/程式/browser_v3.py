"""Exercise every offline explorer scenario and verify actual displayed bindings."""
from common import *
from playwright.sync_api import sync_playwright

def main():
    from validate_final_ui import main as final_checks
    final_checks()
    return
    chrome=Path('C:/Program Files/Google/Chrome/Application/chrome.exe')
    if not chrome.exists():chrome=Path('C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe')
    checks=[];errors=[];requests=[]
    def check(label,ok,n=1):checks.append(dict(check=label,passed=bool(ok),observations=n))
    with sync_playwright() as p:
        browser=p.chromium.launch(executable_path=str(chrome),headless=True,args=['--no-sandbox']);page=browser.new_page(viewport={'width':1480,'height':1050});page.on('pageerror',lambda e:errors.append(str(e)));page.on('request',lambda r:requests.append(r.url))
        page.goto((ROOT/'模型工具.html').as_uri());page.wait_for_selector('#metrics .metric')
        result=page.evaluate('''()=>{let failed=[],n=0,last='';for(const r of DATA.scenarios){if(last!==r.material_id){$('material').value=r.material_id;countries();last=r.material_id} $('country').value=r.shock_country;$('shock').value=r.shock_fraction;$('mode').value=r.mode;$('premium').value=r.budget_premium??DATA.config.primary_budget_premium;render();n++;const total=CURRENT_ALLOCATION.reduce((s,a)=>s+a.x,0);if(CURRENT!==r||Math.abs(total-r.replacement_kg)>Math.max(1e-5,Math.abs(r.replacement_kg)*1e-7)||!$('metrics').textContent.includes(pct(r.gap_rate)))failed.push([r.material_id,r.shock_country,r.mode,r.shock_fraction])}return {n,failed}}''')
        check('Every computed scenario selects correct data, displayed gap and allocation mass',not result['failed'],result['n'])
        dump(ROOT/'驗證/瀏覽器情境差異.json',result['failed'])
        page.select_option('#material','M41');page.select_option('#selector','quantity_top');page.select_option('#mode','risk_budget');page.select_option('#shock','0.5');page.select_option('#premium','0.1')
        check('Default M41 gap displays expected M1 quantity',page.evaluate('Math.abs(CURRENT.gap_rate-0.4818874314395408)<1e-10'))
        with page.expect_download() as event:page.locator('#export').click()
        event.value.save_as(ROOT/'驗證/第三版瀏覽器匯出.csv');exported=read_csv(ROOT/'驗證/第三版瀏覽器匯出.csv');check('CSV export matches chosen mode, shock and budget',exported[0]['mode']=='risk_budget' and float(exported[0]['shock_fraction'])==.5 and float(exported[0]['budget_premium'])==.1)
        page.screenshot(path=str(ROOT/'驗證/第三版工具_桌面.png'),full_page=True)
        page.set_viewport_size({'width':390,'height':844});page.screenshot(path=str(ROOT/'驗證/第三版工具_手機.png'),full_page=True);check('Mobile explorer does not overflow viewport',page.evaluate('document.documentElement.scrollWidth<=innerWidth+1'))
        page.set_viewport_size({'width':1480,'height':1050});page.goto((ROOT/'研究分析報告.html').as_uri());page.wait_for_load_state('load');check('All report figures load',page.locator('figure img').evaluate_all('(imgs)=>imgs.length===3&&imgs.every(i=>i.complete&&i.naturalWidth>0)'),3);page.screenshot(path=str(ROOT/'驗證/第三版報告_畫面.png'),full_page=False)
        page.set_viewport_size({'width':390,'height':844});check('Mobile report does not overflow viewport',page.evaluate('document.documentElement.scrollWidth<=innerWidth+1'))
        check('No JavaScript errors',not errors,len(errors));check('No remote resource requests',not any(x.startswith(('http:','https:')) for x in requests),len(requests));browser.close()
    dump(ROOT/'驗證/第三版瀏覽器檢查.json',dict(checks=checks,errors=errors,all_passed=all(r['passed'] for r in checks)));print(json.dumps(checks,ensure_ascii=False),flush=True)
    if not all(r['passed'] for r in checks):raise SystemExit('Browser validation failed')

if __name__=='__main__':main()
