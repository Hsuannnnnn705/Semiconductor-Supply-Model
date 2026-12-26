"""Literature synthesis aligned to the actual third-edition files and source records."""
from pathlib import Path
import sys,json,csv,re,html,hashlib,zipfile,collections,datetime
from xml.etree import ElementTree as ET
ROOT=Path(__file__).resolve().parents[1];W=ROOT.parent
sys.path.insert(0,str(W/'_初版建置環境'))
from openpyxl import Workbook,load_workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table,TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.cell.rich_text import CellRichText,TextBlock
from openpyxl.cell.text import InlineFont

DATE='2026-12-17';OUT=ROOT/'文獻統整表.xlsx';USER=Path('C:/Users/yvonn/Downloads/文獻查核表.xlsx')
def read_csv(p):
    with Path(p).open(encoding='utf-8-sig',newline='') as f:return list(csv.DictReader(f))
def clean(s):return html.unescape(str(s or '')).replace('‐','-').replace('–','–').strip()
def doi_of(s):
    m=re.search(r'10\.\d{4,9}/[^\s]+',s,re.I);return m.group(0).rstrip('.,;)').lower() if m else ''

def assemble():
    rows={};originals=[]
    wb=load_workbook(USER,read_only=True,data_only=True)
    for ws in wb:
        if ws.title=='說明':continue
        heads=[clean(v) for v in next(ws.iter_rows(values_only=True))]
        for vals in ws.iter_rows(min_row=2,values_only=True):
            if not vals[1]:continue
            r=dict(zip(heads,vals));originals.append(dict(sheet=ws.title,**r))
            if r['類型']=='事件':continue
            apa=clean(r['APA 7 完整書目']);url=clean(r['原文連結（DOI／官方頁）']);doi=doi_of(url)
            key=doi or ('wgi_data' if 'Worldwide Governance Indicators, 2026 update' in apa else 'customs' if '海關進出口' in apa else 'comtrade' if 'UN Comtrade' in apa else 'book_pfeffer' if 'Pfeffer' in apa else 'rhoades' if 'Rhoades' in apa else 'mohammad')
            rows[key]=dict(key=key,doi=doi,apa=apa,url=url,kind=clean(r['類型']),old_support=clean(r['在本研究的用途']),old_check=clean(r['查核狀態']),old_detail=clean(r['查核方式與結果']),origin='使用者文獻查核表.xlsx／'+ws.title,old_id=str(r['編號']),note=clean(r.get('備註')),legacy=False)
    wb.close()
    apa_lines=(W/'第二版/文獻/參考文獻_APA7.txt').read_text(encoding='utf-8').split('\n\n')
    apas={doi_of(x):clean(x) for x in apa_lines if doi_of(x)}
    meta=json.loads((W/'第二版/文獻/整理後文獻.json').read_text(encoding='utf-8'));metas={r['doi'].lower():r['metadata'] for r in meta}
    for r in read_csv(W/'第二版/文獻/文獻查核表.csv'):
        key=r['doi'].lower()
        if key in rows:
            rows[key]['origin']+='；第二版既有文獻清單';rows[key]['old_id']+='／'+r['id'];continue
        rows[key]=dict(key=key,doi=key,apa=apas.get(key,''),url=r['source_url'],kind='期刊評論' if r['id']=='E01' else '期刊論文',old_support=r['support'],old_check='沿用既有書目紀錄',old_detail=r['fulltext_status'],origin='第二版文獻查核表.csv',old_id=r['id'],note='本次未重新逐篇核對；不能當作最終版已引用。',legacy=True)
    method='https://www.worldbank.org/content/dam/sites/govindicators/doc/The%20Worldwide%20Governance%20Indicators%202026%20Methodology.pdf'
    rows['wgi_method']=dict(key='wgi_method',doi='',apa='World Bank. (2026a). The worldwide governance indicators: Methodology for measuring governance using perception data. '+method,url=method,kind='官方方法報告',old_support='六面向、0–100尺度、測量誤差及適用限制',old_check='本次核對官方方法報告',old_detail='讀取封面、摘要與六面向／聚合方式段落；未宣稱逐頁全文查核。',origin='本次統整新增：World Bank官方方法報告',old_id='',note='',legacy=False)
    rows['wgi_data']['apa']='World Bank. (2026b). Worldwide Governance Indicators, 2026 update [Data set]. https://www.worldbank.org/en/publication/worldwide-governance-indicators'
    rows['customs']['apa']='財政部關務署。（無日期）。海關進出口貿易統計［資料集］。https://portal.sw.nat.gov.tw/APGA/GA30'
    rows['customs']['note']='原表2026-12-12下載日尚無本版獨立證據，不寫成已核實日期；資料使用2017–2025年既有快照。'
    rows['comtrade']['apa']='United Nations Statistics Division. (n.d.). UN Comtrade [Data set]. https://comtradeplus.un.org/'
    # Disambiguate same-author, same-year works in a combined bibliography.
    for key,year in [('10.1016/j.ijpe.2005.12.006','2006a'),('10.1080/13675560500405584','2006b')]:
        rows[key]['apa']=re.sub(r'\(2006[a-z]?\)',f'({year})',rows[key]['apa'])
    order=['10.1016/j.resourpol.2017.05.008','10.1287/mnsc.1060.0515','10.1080/13675560310001627016','wgi_data','wgi_method','10.1080/13675560500405584','10.1021/es203534z','10.1162/isec_a_00351','book_pfeffer','10.1017/s1876404511200046','10.1016/j.ijpe.2005.12.006','10.1177/0149206309343469','10.1016/j.resourpol.2013.06.003','rhoades','mohammad','customs','comtrade']
    order += [k for k in rows if k not in order]
    entries=[]
    for i,key in enumerate(order,1):
        r=rows[key];r['id']=f'L{i:02d}';r['priority']='核心文獻' if i<=3 else '必要資料／方法' if key in ['wgi_data','wgi_method','customs','comtrade'] else '重要補充' if key in ['10.1080/13675560500405584','10.1021/es203534z','10.1016/j.resourpol.2013.06.003'] else '背景補充'
        r['status']='未見第三版正式引用';r['evidence']='目前完整報告、模型公式與海報未見此文的正式引註；原清單列入不等於已使用。';r['check']='沿用來源表之書目紀錄；未完成內容逐頁查核';r['can']=r['old_support'];r['cannot']='不能把文獻的存在視為本研究假設已驗證，也不能稱直接重現原文模型。';r['model']='背景或延伸閱讀';r['rq']='補充';r['location']='尚未配置';r['page']='待以合法原文確認刊本頁碼';r['method']='未於本次逐篇核對；保留既有清單用途';r['risk']='不宣稱已納入最終版';r['peer']='非期刊' if r['kind'] in ['專書','官方方法報告','官方資料庫','官方刊物'] else '研討會論文集，沿用原表' if r['kind']=='研討會論文集' else '期刊評論；不當作實證研究' if r['kind']=='期刊評論' else '期刊論文；沿用來源書目類型'
        entries.append(r)
    by={r['key']:r for r in entries}
    overrides={
      '10.1016/j.resourpol.2017.05.008':dict(label='Blengini et al.（2017）',model='治理加權集中度／前處理',rq='RQ1；RQ2的結構指標',status='核心選定，尚待正式補引',evidence='海報文字稿與第三版正式報告未出現Blengini或此DOI；原組員方法有EU改編脈絡。',can='原料關鍵性評估整合集中度與治理資訊；支持選擇治理加權集中度的概念。',cannot='不能稱完整沿用EU供應風險公式；本研究六項平均、尺度、替代容量與預算式不等於EU原式。',method='政策方法評估與方法修訂；不是台灣33材料的實證檢定。',check='本次核對書目及典藏檢索可讀內容；全文PDF開啟未成功',page='原文頁12–19；請針對HHI/WGI段落再確認精確刊本頁碼',location='背景的既有研究；前處理治理加權HHI定義',risk='重要性高，但尚未形成最終版正文引用證據'),
      '10.1287/mnsc.1060.0515':dict(label='Tomlin（2006）',model='容量限制與替代採購（M0–M3）',rq='RQ3；M3成本取捨',status='核心選定，尚待正式補引',evidence='第二版既有文獻J04已列；第三版海報與正式報告未出現Tomlin或DOI。',can='容量受限且較可靠來源較昂貴時，緩解、存貨與應變策略價值不同。',cannot='不能用該文證明歷史進口最大量就是閒置產能；本研究未重現其雙供應商與動態中斷模型。',method='單產品、雙供應商決策模型；考慮中斷、容量與彈性。',check='本次核對IDEAS完整摘要、作者、卷期頁碼及DOI',page='摘要可核對；刊本639–657之模型式頁碼尚未確認',location='研究方法的容量限制與替代策略理由',url='https://doi.org/10.1287/mnsc.1060.0515',risk='只借用決策問題與假設理由，不宣稱沿用原演算法'),
      '10.1080/13675560310001627016':dict(label='Jüttner et al.（2003）',model='研究架構：來源／後果／緩解策略',rq='RQ1與RQ3的區分',status='海報已正式引用',evidence='海報背景及參考文獻均有作者與DOI；完整研究報告未正式列此引註。',can='風險來源、後果、驅動因素與緩解策略應區分，支持不把來源指標當缺口。',cannot='不能稱其驗證WGI可預測中斷，或推導本研究治理預算公式。',method='文獻與探索性訪談／概念架構。',check='本次核對出版資訊與可讀作者稿核心段落',page='作者稿basic constructs、Risk Sources and Risk Consequences；作者稿約5–8頁，刊本頁碼未逐頁對照',location='海報研究背景；報告的Problem／Gap／Purpose論述',url='https://doi.org/10.1080/13675560310001627016',risk='有海報引用證據，仍不等於整篇逐頁查核完成'),
      'wgi_data':dict(label='World Bank（2026b，資料集）',model='治理原始資料',rq='RQ1、RQ2的治理指標；M3',status='資料已入模，海報已列來源',evidence='第三版資料庫/外部資料含凍結xlsx與SHA256；prepare_risk.py重新解析，海報列資料集。',can='提供六個分開的治理分數與研究資料來源。',cannot='不能當斷供機率；不能把本研究的六項平均或線性治理暴露視為World Bank官方指數。',method='官方感知型跨國治理資料；本研究使用2026歷史重估版本。',check='已核對本地凍結檔與來源紀錄；官網確認2026版本',page='第三版/資料庫/外部資料/WGI來源紀錄.json',location='資料來源與治理指標定義',risk='必要資料來源；不計入三篇期刊論文'),
      'wgi_method':dict(label='World Bank（2026a，方法報告）',model='WGI定義、0–100尺度與限制',rq='RQ1、RQ2的測量限制；M3',status='方法補充，尚未正式補引',evidence='已在對話中提供；目前海報列的是資料集，不能視為也已引用方法報告。',can='六面向、感知資料、不確定性與測量尺度。',cannot='官方明示分開報告六面向；不為本研究自定六項平均與供應中斷可靠度提供直接驗證。',method='官方方法與敏感度說明。',check='本次核對官方74頁PDF之封面、摘要及PDF第6頁六面向聚合說明',page='PDF第6頁（印刷頁6）說明六面向分別呈現；非逐頁全文查核',location='治理指標操作化與研究限制',risk='官方方法報告；不是期刊論文'),
      '10.1080/13675560500405584':dict(label='Tang（2006b，Robust strategies）',model='策略／成本權衡背景',rq='RQ3；M3延伸',status='海報已正式引用',evidence='海報背景與參考文獻有此篇名與DOI；不同於Perspectives那篇。',can='韌性策略兼顧日常波動與中斷，實施策略有成本。',cannot='不等於本研究10%預算假設或治理暴露公式的實證依據。',method='穩健供應鏈策略之概念討論與案例。',check='沿用已核對的出版社書目及摘要紀錄；非全文逐頁完成',page='摘要；策略細節頁碼尚待逐頁核對',location='海報背景與討論；策略成本取捨',risk='與Tang（2006a）不同文；完整書目同時列入時用a/b'),
      '10.1021/es203534z':dict(label='Graedel et al.（2012）',model='材料關鍵性背景',rq='RQ1；RQ3對分類的討論',can='材料關鍵性包含供應風險、環境影響、受限脆弱度等面向。',cannot='本研究沒有環境影響等完整三維度；不能把替代採購費直接當原文脆弱度指標。',check='本次核對PubMed作者、卷期頁碼與摘要',page='摘要；若引用Figure 1需另讀刊本1064頁圖文',risk='背景補引，不聲稱完整沿用其評估方法'),
      '10.1162/isec_a_00351':dict(label='Farrell與Newman（2019）',model='地緣政治／網絡權力背景',rq='中斷背景，不直接對應目前配置目標',can='關鍵網絡節點與國內制度可影響國家運用網絡施壓的能力。',cannot='不能由chokepoint直接推出WGI低分等於不可靠，或把WGI當出口管制機率。',risk='原表「支持用治理衡量可靠度」推論過度，本表不採此說法'),
      'book_pfeffer':dict(label='Pfeffer與Salancik（1978）',model='可選資源依賴理論背景',rq='來源依賴動機',can='可用於解釋對外部資源的依賴與控制問題。',cannot='第三版未正式操作化或檢驗組織層級資源依賴理論；不能說模型驗證該理論。',risk='1978原版與2003再版不可混列年份／出版社'),
      '10.1017/s1876404511200046':dict(label='Kaufmann et al.（2011）',model='WGI較早期方法背景',rq='治理定義與測量誤差',can='說明早期WGI方法與分析議題。',cannot='不能用2011尺度取代2026版資料與0–100方法說明。',risk='與2026版並列須說明方法版本差異'),
      '10.1016/j.ijpe.2005.12.006':dict(label='Tang（2006a，Perspectives）',model='供應鏈風險策略綜述',rq='RQ3背景',risk='原使用者表列此篇；海報實際引用的是Robust strategies，不可視為同篇'),
      '10.1016/j.resourpol.2013.06.003':dict(label='Achzet與Helbig（2013）',model='原料供應風險指標回顧',rq='RQ1及指標適用範圍',can='可用於整理供應風險評估方法的異質性。',cannot='不能據此聲稱以替代公斤衡量一定較準確。'),
      'rhoades':dict(label='Rhoades（1993）',model='HHI定義輔助',rq='RQ1',can='可作集中度基本定義之輔助。',cannot='不能從競爭市場集中度門檻直接推導材料斷供安全門檻。',check='沿用原表部分查核；卷期頁碼未完成原文核對',risk='官方刊物，非三篇核心期刊論文'),
      'mohammad':dict(label='Mohammad et al.（2022）',model='半導體短缺背景',rq='研究情境背景',can='可作產業背景補充。',cannot='不能取代本研究33材料的實際結果，也不當作治理配置方法依據。',check='沿用原表部分書目核對；作者縮寫與DOI仍待確認',risk='研討會論文集，不當作主要模型方法文獻'),
      'customs':dict(label='財政部關務署（無日期）',model='台灣進口量值原始資料',rq='RQ1–RQ3',status='資料已入模，海報已列來源',evidence='第三版資料庫/原始進口Excel有90份XLS；重新解析月紀錄34869筆。',can='本研究進口公斤、金額與來源結構輸入。',cannot='不能把進口最大量當已驗證供應商閒置產能；下載日期不可臆填。',check='本地原始檔、解析紀錄與海報來源可追溯；未重新下載',location='資料與前處理',risk='資料庫，不計為期刊文獻'),
      'comtrade':dict(label='UNSD（無日期）',model='對全球年度出口參考資料',rq='RQ3；M1/M2',status='資料已入模，海報已列來源',evidence='第三版8份出口XLSX，2806筆；model_v2與prepare_v2保留reporter/partner、HS6、質量與估計旗標。',can='國別與HS6出口規模參考；非完整全球供應集合。',cannot='不能視為閒置產能、台灣出口或對台雙邊出口；不可用欄位推測填寫未記錄下載日。',check='本地標準化輸入與UN Comtrade官方資料庫說明可追溯',location='資料來源與出口匹配',risk='公開資料來源不等於已取得完整全球供應範圍')}
    for key,values in overrides.items():by[key].update(values)
    for r in entries:
        if 'label' not in r:
            m=metas.get(r['doi'],{});authors=m.get('author',[]);yr=(m.get('published',{}).get('date-parts') or [[None]])[0][0]
            r['label']=(authors[0].get('family','')+(' et al.' if len(authors)>2 else '與'+authors[1].get('family','') if len(authors)==2 else '')+f'（{yr}）') if authors and yr else r['apa'].split('. (')[0][:55]
        if r['doi'] and not re.search(r'10\.\d{4,9}/',r['apa']):r['apa']=r['apa'].rstrip('.')+'. https://doi.org/'+r['doi']
        m=metas.get(r['doi'],{});r['journal']=(m.get('container-title') or [''])[0];r['volume']=m.get('volume','')
    # Exact APA punctuation and italics metadata for the three selected papers.
    by['10.1016/j.resourpol.2017.05.008'].update(journal='Resources Policy',volume='53')
    by['10.1287/mnsc.1060.0515'].update(journal='Management Science',volume='52')
    by['10.1080/13675560310001627016'].update(journal='International Journal of Logistics Research and Applications',volume='6')
    return entries,originals

def main():
    rows,originals=assemble();by={r['key']:r for r in rows};ids=lambda keys:'；'.join(by[k]['id'] for k in keys)
    wb=Workbook();wb.remove(wb.active)
    tables={};tableidx=0
    def sheet(name,head,data,widths=None):
        nonlocal tableidx
        ws=wb.create_sheet(name);ws.append(head)
        for row in data:ws.append([clean(v) if v is not None else '' for v in row])
        tableidx+=1
        if ws.max_row>1:
            t=Table(displayName='LiteratureTable'+str(tableidx),ref=ws.dimensions);t.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True);ws.add_table(t)
        ws.freeze_panes='C2';ws.sheet_view.showGridLines=False;ws.row_dimensions[1].height=36
        for c in ws[1]:c.font=Font(name='Microsoft JhengHei',bold=True,color='FFFFFF',size=11);c.fill=PatternFill('solid',fgColor='17364D');c.alignment=Alignment(wrap_text=True,vertical='center')
        for row in ws.iter_rows(min_row=2):
            for c in row:c.font=Font(name='Microsoft JhengHei',size=11,color='243746');c.alignment=Alignment(wrap_text=True,vertical='top')
            ws.row_dimensions[row[0].row].height=110 if name in ['文獻總表','三篇核心比較','指標與模型依據'] else 85
        for i in range(1,len(head)+1):ws.column_dimensions[get_column_letter(i)].width=(widths or {}).get(i,30 if i>2 else 18)
        ws.print_options.horizontalCentered=True;ws.sheet_properties.pageSetUpPr.fitToPage=True;ws.page_setup.orientation='landscape';ws.page_setup.paperSize=ws.PAPERSIZE_A3;ws.page_setup.fitToWidth=1;ws.page_setup.fitToHeight=0;ws.print_title_rows='1:1';ws.sheet_properties.outlinePr.summaryRight=False
        return ws
    info=wb.create_sheet('先讀我',0);info.sheet_view.showGridLines=False
    info.merge_cells('A1:H2');info['A1']='第三版研究｜文獻統整與引用對照';info['A1'].font=Font(name='Microsoft JhengHei',size=23,bold=True,color='FFFFFF');info['A1'].fill=PatternFill('solid',fgColor='17364D');info['A1'].alignment=Alignment(vertical='center');info.row_dimensions[1].height=28;info.row_dimensions[2].height=28
    notes=[('統整日期',DATE),('核心三篇','Blengini et al.（2017）、Tomlin（2006）、Jüttner et al.（2003）。核心選定不等於都已正式引用。'),('本檔範圍','合併使用者16項查核紀錄、第二版既有文獻及第三版實際來源；依DOI去重，事件與資料分開標示。'),('實際引用判定','以第三版完整報告、模型公式與海報文字作快照；本檔不自動改寫海報或報告。'),('重要區分','「已核對書目」「讀過摘要／核心段落」「逐頁全文查核」是不同完成程度。本表不把前兩者標成第三者。'),('資料與論文','WGI、台灣進口與全球出口資料屬必要資料來源；World Bank方法報告是官方報告，不能計作期刊論文。'),('書目規則','本總表同時包含Tang兩篇2006論文，使用2006a＝Perspectives、2006b＝Robust strategies；只列其中一篇時可省a/b。World Bank兩筆2026來源按標題排序：2026a＝方法報告、2026b＝資料集。'),('推論界線','六項WGI取平均、治理權重、歷史容量代理與10%預算是本研究設定；文獻不替這些設定提供自動的實證驗證。'),('Excel操作','各資料頁可篩選、搜尋及更新進度；DOI／網址可點擊。欄位寬、凍結列、換行與重要性分級已設定。'),('原檔處理','讀取Downloads/文獻查核表.xlsx，不修改使用者原始檔；原表主張與本次判讀分列。')]
    for i,(k,v) in enumerate(notes,4):info.cell(i,1,k);info.merge_cells(start_row=i,start_column=2,end_row=i,end_column=8);info.cell(i,2,v);info.row_dimensions[i].height=50
    for row in info.iter_rows(min_row=4,max_row=13):
        for c in row:c.font=Font(name='Microsoft JhengHei',size=11,color='243746');c.alignment=Alignment(wrap_text=True,vertical='center')
        row[0].font=Font(name='Microsoft JhengHei',size=11,bold=True,color='17364D')
    for c in 'ABCDEFGH':info.column_dimensions[c].width=16
    info.column_dimensions['A'].width=21
    totalhead=['ID','文獻簡稱','重要性','來源類型','同儕審查／性質','最終版引用狀態','在本研究的角色','對應問題','原文可支持的主張','不能據此主張的內容','APA7完整書目','DOI／官方網址','現有引用證據','建議引用位置','本次查核程度','可定位的段落／頁碼','原表用途（保留原文）','原表查核紀錄','來源表與原編號','注意事項']
    totaldata=[[r['id'],r['label'],r['priority'],r['kind'],r['peer'],r['status'],r['model'],r['rq'],r['can'],r['cannot'],r['apa'],('https://doi.org/'+r['doi']) if r['doi'] else r['url'],r['evidence'],r['location'],r['check'],r['page'],r['old_support'],r['old_check']+'；'+r['old_detail'],r['origin']+'／'+r['old_id'],r['risk']+'；'+r['note']] for r in rows]
    ws=sheet('文獻總表',totalhead,totaldata,{1:9,2:33,3:19,4:18,5:28,6:30,7:34,8:24,9:55,10:58,11:100,12:56,13:62,14:38,15:48,16:48,17:55,18:64,19:45,20:55})
    for i,r in enumerate(rows,2):
        ws.cell(i,12).hyperlink=ws.cell(i,12).value;ws.cell(i,12).font=Font(name='Microsoft JhengHei',color='0563C1',underline='single',size=11)
        if r['priority']=='背景補充':ws.row_dimensions[i].hidden=False
    validation=DataValidation(type='list',formula1='"核心文獻,必要資料／方法,重要補充,背景補充"');ws.add_data_validation(validation);validation.add('C2:C500')
    for token,color in [('核心文獻','DDEEF2'),('必要資料／方法','E2EFDA')]:ws.conditional_formatting.add(f'A2:T{ws.max_row}',FormulaRule(formula=[f'$C2="{token}"'],fill=PatternFill('solid',fgColor=color)))
    core=rows[:3]
    sheet('三篇核心比較',['ID','文獻','核心理由','研究設計／分析單位','可借用觀點','本研究的改編與界線','第三版現況','應放入的位置','查核程度','原文定位','DOI'],[[r['id'],r['label'],r['model'],r['method'],r['can'],r['cannot'],r['status'],r['location'],r['check'],r['page'],'https://doi.org/'+r['doi']] for r in core],{1:9,2:30,3:44,4:56,5:60,6:65,7:32,8:44,9:55,10:58,11:56})
    apa=sheet('核心APA7',['文獻ID','文內引用','APA7完整書目（期刊名及卷號斜體）','DOI'],[[r['id'],r['label'],r['apa'],'https://doi.org/'+r['doi']] for r in sorted(core,key=lambda r:r['apa'])],{1:12,2:30,3:125,4:60})
    for i,r in enumerate(sorted(core,key=lambda r:r['apa']),2):
        text=r['apa'];phrase=r['journal']+', '+r['volume'];pos=text.find(phrase)
        if pos>=0:apa.cell(i,3,CellRichText(text[:pos],TextBlock(InlineFont(rFont='Microsoft JhengHei',i=True,sz=11),phrase),text[pos+len(phrase):]))
        apa.cell(i,4).hyperlink='https://doi.org/'+r['doi'];apa.row_dimensions[i].height=105
    rq=[
      ['RQ1','哪些半導體材料進口來源集中，且依賴治理分數偏低的國家？',ids(['10.1016/j.resourpol.2017.05.008','10.1021/es203534z','rhoades','wgi_data','wgi_method']),'集中度、治理加權HHI及國別貢獻','可回答描述性問題；高低門檻與金額／公斤口徑須明示。','前處理/材料治理風險指標.csv；前處理/治理風險逐項貢獻.csv','不把治理加權集中度當斷供機率。'],
      ['RQ2','在進口結構、治理與價格變動下，哪些材料仍同時具有高治理加權集中度與替代溢價？',ids(['10.1016/j.resourpol.2017.05.008','wgi_method','10.1287/mnsc.1060.0515']),'結構指標、情境價格及替代成本','目前僅部分可答：尚未聯合擾動進口結構與治理分數，亦未重算雙高穩健比例。','輸出結果/完整敏感度情境.csv；前處理/材料治理風險指標.csv','價格漲幅為情境輸入；ΔC與M3相對M1多付費用不同，須先定義「溢價」。'],
      ['RQ3','主要來源國減供時，其他來源能否補足？原風險分類是否漏列難替代材料？',ids(['10.1287/mnsc.1060.0515','10.1080/13675560310001627016','10.1021/es203534z']),'補足率、缺口、來源資格與容量','補貨能力可答；分類漏列已有光罩案例，尚未完整產出分類×缺口交叉統計。','輸出結果/主情境材料結果.csv；資料庫/組員成果/組員指標對照.csv','不把M2未驗證候選當已可交貨來源。'],
      ['M3延伸','固定最大補貨量，在額外採購預算下能否降低替代治理暴露？',ids(['10.1287/mnsc.1060.0515','10.1080/13675560310001627016','10.1080/13675560500405584','wgi_method']),'成本、容量、治理代理及預算約束','已計算：主預算10%下4項改善、20項完成、12項缺價採M1、1項無替代量。','輸出結果/預算與治理權衡.csv；輸出結果/第二三版比較.csv','本研究自定的線性治理目標，不是上述原文共同推導的公式。']]
    sheet('研究問題對應',['問題','研究問題原意','文獻ID','構念與結果','目前可回答程度','對應輸出','解讀限制'],rq,{1:12,2:68,3:28,4:40,5:76,6:67,7:70})
    methods=[
      ['集中度 HHI','Σsᵢ²；前處理治理表另×10000','Blengini；Rhoades','文獻概念＋本研究口徑','公斤與金額分開；2025結構表0–1與三年治理表0–10000不可混寫。','前處理/來源結構指標.csv；前處理/材料治理風險指標.csv'],
      ['治理權重 r','1−WGI六面向平均/100','World Bank（資料／方法）','本研究操作化','官方分開呈現六面向；六項平均與供應可靠度的建構效度未由資料自動證明。','程式/prepare_risk.py'],
      ['治理加權集中度','10000×Σ(sᵢ²rᵢ)','Blengini；World Bank','改編指標','本研究逐年配對後按量值加權；不等於完整EU供應風險。','前處理/材料治理風險指標.csv'],
      ['中斷量 L','qₖ×d','Jüttner；情境設定','本研究設定','d為減供假設，不是估計機率。','程式/model_v2.py'],
      ['歷史額外量 A','max(0,歷史最高量−基準量)','Tomlin（容量觀點）','本研究代理設定','原文支持考慮容量，不能驗證歷史最高進口量等於閒置產能。','程式/prepare.py'],
      ['出口參考池 B','max(0,全球出口−已知對台進口)','UNSD；本研究配對','本研究代理設定','是HS6市場流量參考，不是閒置產能；同HS6不可跨材料加總重複用。','程式/prepare_v2.py'],
      ['M1最大補貨量','X*=min(L,Σuᵢ)','Tomlin（受限供應）','本研究連續配置模型','先最大化數量，並排除中斷來源；不保證品級、認證或交期。','程式/model_v2.py'],
      ['最低費用 Cmin','固定X*，min Σpᵢxᵢ','Tomlin；成本配置概念','本研究目標式','候選價格完整才認定完整成本最優；價格是單位價值，不是報價。','程式/legacy_model.py；程式/model_v3.py'],
      ['M3預算','Σpᵢxᵢ≤Cmin(1+β)','Tang；Tomlin（取捨）','本研究約束','β=10%為主情境；沒有文獻估計它是真實最適預算。','設定/模型設定.json'],
      ['替代治理暴露','Σxᵢrᵢ／基準總公斤','World Bank資料＋自定目標','本研究自定指標','只涵蓋替代訂單；降幅不是整體風險或斷供機率降幅。','程式/model_v3.py'],
      ['費用差額 ΔC','替代採購費−被取代來源同量基準費','成本比較','本研究結果定義','未計缺口及停產損失；與原組員「最大來源金額×30%」不同。','輸出結果/主情境材料結果.csv']]
    sheet('指標與模型依據',['指標／方法','公式／定義','文獻／來源','設計性質','不能超出的解讀','實作位置'],methods,{1:25,2:50,3:36,4:30,5:85,6:55})
    audit=[]
    for r in rows:audit.append([r['id'],r['label'],r['priority'],r['status'],r['evidence'],r['location'],r['check'],r['page'],'待確認' if r['status']=='核心選定，尚待正式補引' else '依實際閱讀更新','', ''])
    au=sheet('引用與閱讀進度',['ID','文獻','重要性','現況快照','可追溯證據','對應論述位置','目前查核程度','原文定位／缺口','人工確認進度','負責人','確認日期'],audit,{1:10,2:34,3:20,4:32,5:70,6:46,7:60,8:64,9:25,10:18,11:18})
    dv=DataValidation(type='list',formula1='"未開始,書目已核對,摘要已讀,核心段落已核對,逐頁全文已核對,待確認"');au.add_data_validation(dv);dv.add('I2:I500')
    for row in au.iter_rows(min_row=2):
        for c in row[8:]:c.fill=PatternFill('solid',fgColor='FFF2CC')
    sources=[r for r in rows if r['key'] in ['wgi_data','wgi_method','customs','comtrade','rhoades']]
    events=[['事件01','2019日本對韓出口管制','事件背景，非資料庫','原使用者查核表列入；第三版沒有用來估計d、價格、容量或機率。','不列為模型校準文獻；目前海報未引用此事件。','原表未查核；未在本次重新查核官方公告',''],['事件02','2023中國鎵鍺出口管制','事件背景，非資料庫','原使用者查核表列入；第三版沒有用來估計d、價格、容量或機率。','不列為模型校準文獻；目前海報未引用此事件。','原表未查核；未在本次重新查核官方公告','']]
    sheet('資料來源與事件',['ID','來源','類型','實際用途','不適用推論','查核程度','網址'],[[r['id'],r['label'],r['kind'],r['model'],r['cannot'],r['check'],r['url']] for r in sources]+events,{1:12,2:40,3:25,4:68,5:72,6:66,7:70})
    corrections=[['Farrell→治理可靠度','網絡節點控制可拒絕接入，所以WGI低分代表來源不可靠。','不能直接推導。網絡位置、制度與施壓能力，不等於WGI分數與供應商可靠度。','原表用途中存在過度延伸；本表保留原文並另列界線。'],['Tang同年兩篇','Perspectives與Robust strategies當成同一篇。','DOI不同；本總表用2006a＝Perspectives、2006b＝Robust。','海報原先只列Robust時可用2006；若加入另一篇需同步全文a/b。'],['World Bank兩類來源','資料集等同方法報告，或兩者都是期刊。','資料集與官方報告分列，不能占三篇核心期刊名額。','WGI取平均與治理暴露是本研究操作化。'],['Blengini原式','本模型直接重現完整EU關鍵原料方法。','只借用來源集中與治理概念，未包含完整EU調整項與經濟重要性等。','正式引用須具體說明保留與省略的部分。'],['Tomlin容量','有引用Tomlin，就證明歷史最高進口等於可用產能。','文獻支持考慮容量；本研究容量代理仍需要個別實證驗證。','不能把概念依據寫成代理量已驗證。'],['治理加權／溢價雙高','第三版已完成聯合擾動與穩健分類。','目前沒有聯合擾動進口結構與治理分數，也未算雙高重現比例。','不得把原組員未重現3000次模擬當作第三版結果。'],['原始下載日期','沿用舊稿日期即視為已核實。','進口／出口來源快照可追溯，但沒有證據的下載日期不臆填。','WGI另有實際凍結與SHA256紀錄。'],['書目與內容查核','已核對DOI／作者，就算全文論述已查核。','書目、摘要、核心段落與逐頁全文分開標示。','人工欄位目前不預填姓名或完成日期。']]
    sheet('引用界線與修正',['項目','容易誤寫的說法','正確界線','本表處理'],corrections,{1:28,2:72,3:85,4:75})
    sh=sheet('原表來源紀錄',['原工作表','原編號','原APA7書目','原用途','原查核狀態','原查核說明'],[[r['sheet'],r['編號'],r['APA 7 完整書目'],r['在本研究的用途'],r['查核狀態'],r['查核方式與結果']] for r in originals],{1:28,2:12,3:110,4:75,5:25,6:90})
    # Navigation and counters are calculated from the actual synthesis table.
    labels=[('來源總筆數',f'=COUNTA(文獻總表!A2:A{ws.max_row})'),('選定核心',f'=COUNTIF(文獻總表!C2:C{ws.max_row},"核心文獻")'),('海報已正式引用（期刊）',f'=COUNTIF(文獻總表!F2:F{ws.max_row},"海報已正式引用")'),('資料已入模且海報列來源',f'=COUNTIF(文獻總表!F2:F{ws.max_row},"資料已入模，海報已列來源")'),('核心尚待補引',f'=COUNTIF(文獻總表!F2:F{ws.max_row},"核心選定，尚待正式補引")')]
    for i,(label,formula) in enumerate(labels,16):info.cell(i,1,label);info.merge_cells(start_row=i,start_column=1,end_row=i,end_column=3);info.cell(i,4,formula);info.cell(i,4).font=Font(size=18,bold=True,color='126E7C');info.row_dimensions[i].height=30
    for i,ws2 in enumerate(list(wb)[1:],23):info.cell(i,1,'開啟 →');info.cell(i,2,ws2.title);info.cell(i,2).hyperlink=f"#'{ws2.title}'!A1";info.cell(i,2).font=Font(name='Microsoft JhengHei',color='0563C1',underline='single',size=11)
    for ws2 in wb:
        ws2.sheet_properties.pageSetUpPr.fitToPage=True
        for col in ws2.columns:
            for c in col:
                if isinstance(c.value,str) and c.value.startswith('https://'):c.hyperlink=c.value
    wb.calculation.fullCalcOnLoad=True;wb.calculation.forceFullCalc=True
    wb.save(OUT)
    # Export machine-readable inventory and a concise creation/verification record.
    fields=['id','label','priority','kind','status','apa','doi','url','model','rq','can','cannot','evidence','check','page','origin']
    with (ROOT/'文件/文獻統整明細.csv').open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fields,extrasaction='ignore');w.writeheader();w.writerows(rows)
    checks=[]
    def check(name,ok):checks.append(dict(check=name,passed=bool(ok)))
    with zipfile.ZipFile(OUT) as z:check('XLSX ZIP integrity',z.testzip() is None)
    saved=load_workbook(OUT,read_only=False,data_only=False,rich_text=True)
    check('Ten useful sheets',len(saved.sheetnames)==10);check('All three selected papers preserved',len(core)==3 and all(x['id'] in ['L01','L02','L03'] for x in core));check('Unique identifiers and DOI deduplication',len({r['id'] for r in rows})==len(rows) and len([r['doi'] for r in rows if r['doi']])==len({r['doi'] for r in rows if r['doi']}));check('Events kept out of literature total',len(rows)==36 and len(events)==2);check('Core three contains one cited and two pending',collections.Counter(r['status'] for r in core)=={'核心選定，尚待正式補引':2,'海報已正式引用':1});check('APA italics saved as rich text',all(isinstance(saved['核心APA7'].cell(i,3).value,CellRichText) for i in [2,3,4]));check('Actual citation status is separate from inherited plan','原表用途（保留原文）' in totalhead and '現有引用證據' in totalhead);check('Human completion fields remain empty',all(saved['引用與閱讀進度'].cell(i,j).value is None for i in range(2,len(rows)+2) for j in [10,11]));check('Filter tables and frozen panes present',all(len(saved[n].tables)==1 and saved[n].freeze_panes=='C2' for n in saved.sheetnames if n!='先讀我'));saved.close()
    result=dict(created_date=DATE,file=OUT.name,source_workbook=str(USER),source_sha256=hashlib.sha256(USER.read_bytes()).hexdigest(),entries=len(rows),core=3,events=2,sheets=wb.sheetnames,status_counts=dict(collections.Counter(r['status'] for r in rows)),checks=checks,all_passed=all(r['passed'] for r in checks))
    (ROOT/'驗證/文獻統整表檢查.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8');print(json.dumps(result,ensure_ascii=False),flush=True)
    if not result['all_passed']:raise SystemExit('Workbook checks failed')

if __name__=='__main__':sys.stdout.reconfigure(encoding='utf-8');main()
