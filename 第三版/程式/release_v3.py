"""Check final documents, create the distributable and preserve source provenance."""
from common import *
import hashlib,zipfile,shutil,re,sqlite3
from playwright.sync_api import sync_playwright

def main():
    import build_final
    build_final.workbook()
    checks=[]
    def check(name,ok,n=1):checks.append(dict(check=name,passed=bool(ok),observations=n))
    chrome=Path('C:/Program Files/Google/Chrome/Application/chrome.exe')
    if not chrome.exists():chrome=Path('C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe')
    with sync_playwright() as p:
        browser=p.chromium.launch(executable_path=str(chrome),headless=True,args=['--no-sandbox']);page=browser.new_page(viewport={'width':1480,'height':1100});page.goto((ROOT/'研究分析報告.html').as_uri());page.wait_for_load_state('load')
        imgs=page.locator('figure img');check('Public report figures load',imgs.evaluate_all('imgs=>imgs.length>=6&&imgs.every(i=>i.complete&&i.naturalWidth>0)'),imgs.count());check('Public report has complete methods/results/sensitivity/validation sections',page.locator('section h2').count()==11,11)
        text=page.locator('body').inner_text();check('Public report has no team-directed editing prompts',not any(w in text for w in ['小組','組員','草稿','請修改','待補','重跑']))
        page.screenshot(path=str(ROOT/'驗證/第三版報告_畫面.png'),full_page=False);page.pdf(path=str(ROOT/'模型說明.pdf'),format='A4',print_background=True,margin=dict(top='14mm',bottom='14mm',left='12mm',right='12mm'),display_header_footer=False)
        page.set_viewport_size({'width':390,'height':844});check('Public report fits mobile width',page.evaluate('document.documentElement.scrollWidth<=innerWidth+1'));browser.close()
    from openpyxl import load_workbook
    wb=load_workbook(ROOT/'輸出結果/第三版分析結果與資料檢查.xlsx',read_only=True,data_only=True)
    for sheet,rows in [('四模式主情境',132),('完整敏感度',7128),('出口參數敏感度',792),('策略比較',297),('共同來源衝擊',495),('全部單國情境',6030)]:check('Workbook row count '+sheet,wb[sheet].max_row==rows+1,rows)
    wb.close();con=sqlite3.connect(ROOT/'資料庫/研究資料庫.sqlite');check('SQLite includes new model tables and remains valid',con.execute('PRAGMA integrity_check').fetchone()[0]=='ok' and con.execute('SELECT COUNT(*) FROM v3_sensitivity').fetchone()[0]==7128);con.close()
    model=json.loads((ROOT/'驗證/第三版模型檢查摘要.json').read_text(encoding='utf-8'));ui=json.loads((ROOT/'驗證/最終版工具檢查.json').read_text(encoding='utf-8'));check('Numerical model checks all passed',model['all_passed'],model['checks']);check('Continuous browser model checks all passed',ui['all_passed'],len(ui['checks']))
    dump(ROOT/'驗證/最終版交付檢查.json',dict(checks=checks,all_passed=all(c['passed'] for c in checks)))
    if not all(c['passed'] for c in checks):raise SystemExit('Release validation failed')
    sources=[]
    for d in ['資料庫/原始進口Excel','資料庫/原始出口Excel','資料庫/外部資料','資料庫/組員成果','設定','程式']:
        for f in sorted((ROOT/d).rglob('*')):
            if f.is_file() and '__pycache__' not in f.parts:sources.append(dict(file=f.relative_to(ROOT).as_posix(),bytes=f.stat().st_size,sha256=hashlib.sha256(f.read_bytes()).hexdigest()))
    dump(ROOT/'資料庫/第三版來源與程式雜湊.json',sources)
    for ext in ['png','svg','pdf']:shutil.copy2(ROOT/f'研究流程架構圖.{ext}',ROOT.parent/f'研究流程架構圖_第三版.{ext}')
    files=[f for f in sorted(ROOT.rglob('*')) if f.is_file() and '__pycache__' not in f.parts and '圖表快取' not in f.parts and f.name!='檔案SHA256.json']
    dump(ROOT/'檔案SHA256.json',[dict(file=f.relative_to(ROOT).as_posix(),bytes=f.stat().st_size,sha256=hashlib.sha256(f.read_bytes()).hexdigest()) for f in files])
    with zipfile.ZipFile(ROOT.parent/'第三版.zip','w',zipfile.ZIP_DEFLATED,compresslevel=6) as z:
        for f in files+[ROOT/'檔案SHA256.json']:z.write(f,Path('第三版')/f.relative_to(ROOT))
    with zipfile.ZipFile(ROOT.parent/'第三版.zip') as z:check('Distributable ZIP integrity',z.testzip() is None,len(z.infolist()))
    if not checks[-1]['passed']:raise SystemExit('ZIP integrity failed')
    print(json.dumps(checks,ensure_ascii=False),flush=True)

if __name__=='__main__':main()
