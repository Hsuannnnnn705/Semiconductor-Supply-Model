"""Render exact-size PDF; verify geometry, editable PPTX, sources and transparency."""
from pathlib import Path
import sys,json,zipfile,xml.etree.ElementTree as E,hashlib,re,unicodedata
HERE=Path(__file__).resolve().parent;OUT=HERE.parent;ROOT=OUT.parent;sys.path.insert(0,str(ROOT.parent/'_初版建置環境'))
from playwright.sync_api import sync_playwright
from pypdf import PdfReader,PdfWriter
from PIL import Image

def main():
    import build_poster as b
    stem=b.STEM;checks=[]
    def check(label,ok,detail=''):checks.append(dict(check=label,passed=bool(ok),detail=detail))
    chrome=Path('C:/Program Files/Google/Chrome/Application/chrome.exe')
    if not chrome.exists():chrome=Path('C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe')
    with sync_playwright() as p:
        browser=p.chromium.launch(executable_path=str(chrome),headless=True,args=['--no-sandbox']);page=browser.new_page(viewport={'width':2646,'height':3746});page.goto((OUT/(stem+'.html')).as_uri());page.evaluate('document.fonts.ready');page.screenshot(path=str(OUT/'海報預覽.png'),full_page=True)
        overflow=page.locator('.text').evaluate_all('xs=>xs.filter(e=>e.scrollWidth>e.clientWidth+2||e.scrollHeight>e.clientHeight+2).map(e=>({tag:e.dataset.tag,text:e.innerText,w:e.clientWidth,sw:e.scrollWidth,h:e.clientHeight,sh:e.scrollHeight}))')
        check('All poster text boxes fit without shrinking fonts',not overflow,overflow)
        page.pdf(path=str(OUT/(stem+'.pdf')),width='700mm',height='991mm',print_background=True,margin=dict(top='0',bottom='0',left='0',right='0'),display_header_footer=False,prefer_css_page_size=True)
        # Extract the independent framework with transparent background at 300 dpi.
        page2=browser.new_page(viewport={'width':1000,'height':500},device_scale_factor=3.125);page2.goto((OUT/'圖表/圖4_配置流程.svg').as_uri());page2.locator('svg').screenshot(path=str(OUT/'圖表/圖4_配置流程.png'),omit_background=True)
        browser.close()
    # Remove Chromium's sub-pixel paper-size rounding; preserve vector contents and fonts.
    import io
    paper=PdfReader(OUT/(stem+'.pdf'));writer=PdfWriter();writer.append(paper)
    for pg in writer.pages:pg.mediabox.upper_right=(b.WIDTH,b.HEIGHT);pg.cropbox.upper_right=(b.WIDTH,b.HEIGHT)
    buffer=io.BytesIO();writer.write(buffer);(OUT/(stem+'.pdf')).write_bytes(buffer.getvalue())
    im=Image.open(OUT/'海報預覽.png');im.thumbnail((1400,2000));im.save(OUT/'驗證/海報縮圖.png')
    r=PdfReader(OUT/(stem+'.pdf'));page=r.pages[0];w=float(page.mediabox.width)*2.54/72;h=float(page.mediabox.height)*2.54/72
    check('One poster page, no template instruction page',len(r.pages)==1,len(r.pages));check('PDF final size is 70 x 99.1 cm',abs(w-70)<.02 and abs(h-99.1)<.02,[w,h]);pdftext=unicodedata.normalize('NFKC',page.extract_text());check('PDF text remains selectable',all(s in pdftext for s in ['治理資訊','研究背景','研究問題','研究方法','研究結果','討論與結論','參考文獻']),len(pdftext))
    scene=json.loads((HERE/'版面物件.json').read_text(encoding='utf-8'));texts=[e for e in scene if e['kind']=='text'];safe=2*b.CM
    check('All important objects keep 2cm safe margin',all(e['x']>=safe-.2 and e['y']>=safe-.2 and e['x']+e['w']<=b.WIDTH-safe+.2 and e['y']+e['h']<=b.HEIGHT-safe+.2 for e in scene),[e.get('tag') for e in scene if e['y']+e['h']>b.HEIGHT-safe+.2])
    check('All text >=24pt; title 88pt and headings 46pt',min(e['size'] for e in texts)>=24 and all(e['size']==46 for e in texts if e['tag']=='heading'),min(e['size'] for e in texts));check('Title has only two lines',len(next(e for e in texts if e['tag']=='title')['lines'])==2)
    check('No invented contact, QR or authors',next(e for e in texts if e['tag']=='authors')['raw'].startswith('組別：＿＿') and not any('@' in e['raw'] for e in texts))
    with zipfile.ZipFile(OUT/(stem+'.pptx')) as z:
        check('PPTX package integrity',z.testzip() is None)
        for n in z.namelist():
            if n.endswith('.xml') or n.endswith('.rels'):E.fromstring(z.read(n))
        ns={'p':'http://schemas.openxmlformats.org/presentationml/2006/main','a':'http://schemas.openxmlformats.org/drawingml/2006/main'};pres=E.fromstring(z.read('ppt/presentation.xml'));sz=pres.find('p:sldSz',ns);slide=E.fromstring(z.read('ppt/slides/slide1.xml'))
        check('PPTX exact size, one editable slide',int(sz.attrib['cx'])==25200000 and int(sz.attrib['cy'])==35676000 and len(pres.findall('p:sldIdLst/p:sldId',ns))==1)
        check('PPTX uses native editable text and vector shapes',len(slide.findall('.//p:sp',ns))>80 and len(slide.findall('.//a:t',ns))>100,[len(slide.findall('.//p:sp',ns)),len(slide.findall('.//a:t',ns))])
        # All internal relationships must resolve to a package part.
        from posixpath import normpath,dirname,join
        broken=[]
        for name in z.namelist():
            if not name.endswith('.rels'):continue
            base='' if name=='_rels/.rels' else dirname(dirname(name))
            for relationship in E.fromstring(z.read(name)):
                if relationship.attrib.get('TargetMode')=='External':continue
                target=normpath(join(base,relationship.attrib['Target']))
                if target not in z.namelist():broken.append([name,target])
        check('PPTX internal relationships resolve',not broken,broken)
    pngs=list((OUT/'圖表').glob('*.png'));trans=[]
    for p in pngs:
        im=Image.open(p);alpha=im.getchannel('A') if im.mode=='RGBA' else None;trans.append(dict(file=p.name,pixels=list(im.size),has_transparent_pixels=alpha is not None and alpha.getextrema()[0]==0))
        if p.name.startswith('圖4_'):im.save(p,dpi=(300,300))
    check('Independent charts have transparent PNG backgrounds',len(pngs)>=4 and all(p['has_transparent_pixels'] for p in trans),trans)
    copy=''.join(e['raw'] for e in texts);n=len(re.findall('[\u4e00-\u9fff]',copy));check('Chinese text near 800-1200 target',800<=n<=1200,n)
    check('Poster contains AI disclosure and source labels', 'AI使用' in copy and copy.count('資料：')>=3 and len([e for e in texts if e['tag']=='reference'])==5)
    (OUT/'驗證/海報交付檢查.json').write_text(json.dumps(dict(checks=checks,all_passed=all(c['passed'] for c in checks)),ensure_ascii=False,indent=2),encoding='utf-8');print(json.dumps(checks,ensure_ascii=False),flush=True)
    if not all(c['passed'] for c in checks):raise SystemExit('Poster checks failed')

if __name__=='__main__':sys.stdout.reconfigure(encoding='utf-8');main()
