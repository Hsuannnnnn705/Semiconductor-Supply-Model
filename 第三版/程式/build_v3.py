"""Build offline report, explorer, Excel workbook and editable research diagram."""
from common import *
import html,shutil,csv,statistics,os

CSS='''body{font-family:"Microsoft JhengHei",sans-serif;color:#183247;background:#f2f5f9;margin:0;line-height:1.85}header{background:#142e42;color:white;padding:42px max(24px,calc((100vw - 1120px)/2))}main{max-width:1120px;padding:24px;margin:auto}section{background:white;border:1px solid #dce4ec;border-radius:12px;padding:26px;margin-bottom:22px}h1{font-size:32px}h2{font-size:23px;color:#126e7c}h3{font-size:18px}a{color:#126e7c}header a{color:#9bd5dc}table{border-collapse:collapse;width:100%;font-size:14px}td,th{padding:10px;border-bottom:1px solid #dce4ec;text-align:left}th{background:#e9f0f5}.scroll{overflow:auto}img{max-width:100%;height:auto}.note{background:#fff4da;padding:16px;border-left:4px solid #c48f26}.stats{display:flex;gap:18px;flex-wrap:wrap}.stats b{font-size:28px;color:#126e7c;display:block}small{color:#5e7181}.formula{white-space:pre-wrap;background:#eef4f7;padding:18px;border-radius:8px;font-family:Consolas,"Microsoft JhengHei",monospace}@media(max-width:650px){main{padding:10px}section{padding:17px}h1{font-size:26px}}'''

def diagram():
    cache=ROOT/'驗證/圖表快取';cache.mkdir(parents=True,exist_ok=True)
    os.environ['MPLCONFIGDIR']=str(cache.resolve())
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.font_manager import fontManager,FontProperties
    from matplotlib.patches import FancyBboxPatch,FancyArrowPatch
    fp=Path('C:/Windows/Fonts/msjh.ttc')
    if fp.exists():fontManager.addfont(str(fp));font=FontProperties(fname=str(fp)).get_name()
    else:font='sans-serif'
    plt.rcParams.update({'font.family':font,'svg.fonttype':'none','pdf.fonttype':42,'axes.unicode_minus':False})
    fig,ax=plt.subplots(figsize=(16,13));fig.patch.set_facecolor('#f3f6fa');ax.set(xlim=(0,16),ylim=(0,13));ax.axis('off')
    ax.text(.6,12.48,'研究流程架構｜第三版',fontsize=25,weight='bold',color='#183247')
    ax.text(.6,12.04,'來源治理資訊 → 供應中斷 → 有容量與預算限制的替代配置',fontsize=13,color='#526477')
    def box(x,y,w,h,title,body,color='#126e7c'):
        ax.add_patch(FancyBboxPatch((x,y),w,h,boxstyle='round,pad=0.12,rounding_size=0.12',facecolor='white',edgecolor=color,linewidth=1.6))
        ax.text(x+.18,y+h-.22,title,fontsize=13.5,weight='bold',color=color,va='top')
        ax.text(x+.18,y+h-.60,body,fontsize=10.8,color='#263f50',va='top',linespacing=1.35)
    def arrow(a,b):ax.add_patch(FancyArrowPatch(a,b,arrowstyle='-|>',mutation_scale=15,color='#7c91a3',linewidth=1.5,connectionstyle='arc3'))
    box(.7,10.25,14.6,1.08,'研究問題','哪些材料同時具有較高來源治理風險，而且供應中斷後難以補足？能否在有限採購預算下改善替代來源的治理暴露？')
    box(.7,8.2,7.0,1.45,'01A｜原供應資料','90 份進口 XLS：2017–2025 月／年資料\n8 份出口 XLSX：9 經濟體、37 個 HS6 的全球出口')
    box(8.3,8.2,7.0,1.45,'01B｜來源結構與治理資料','33 材料的金額與集中度，由原始月資料重算\n凍結 WGI 2026 工作簿：六面向治理分數重新解析','#795493')
    arrow((4.2,10.2),(4.2,9.8));arrow((11.8,10.2),(11.8,9.8))
    box(.7,6.25,14.6,1.25,'02｜共同前處理與資料稽核','以材料 ID／CCC／HS6／ISO3 配對；排除復進口；保留 33 材料；區分金額與公斤；缺價保留空值，治理缺值列上下界。\n2025 年作配置基準；2023–2025 年作結構風險觀察；來源檔案 SHA256 與新舊差異保留。')
    arrow((4.2,8.08),(4.2,7.62));arrow((11.8,8.08),(11.8,7.62))
    box(.7,4.3,7.0,1.4,'03A｜材料與中斷情境','金額／數量治理加權 HHI 分別計算\n批次減供 25／50／100%；工具可連續調整\n比較數量最大、金額最大與治理貢獻最大來源')
    box(8.3,4.3,7.0,1.4,'03B｜建立可行替代集合','M0：歷史額外供應潛力\nM1：歷史渠道加全球出口規模參考限制\nM2：新出口候選探索，品級與資格未驗證')
    arrow((4.2,6.12),(4.2,5.84));arrow((11.8,6.12),(11.8,5.84))
    box(.7,2.2,7.0,1.5,'04A｜M1 成本基準','先最大化補貨量，再計算該數量的最低採購費 Cmin\n保留缺口、缺價與容量回退旗標\nM0／M1／M2 重新計算以確認第二版可重現')
    box(8.3,2.2,7.0,1.5,'04B｜M3 預算內治理配置','維持 M1 最大補貨量；採購費不超過 Cmin × (1 + β)\n最小化 Σ(替代公斤 × 治理風險權重)\nβ = 0%、5%、10%、25%；主情境 10%','#795493')
    arrow((4.2,4.17),(4.2,3.84));arrow((11.8,4.17),(11.8,3.84));arrow((7.85,2.95),(8.12,2.95))
    box(.7,.4,14.6,1.25,'05｜結果比較、查核與管理意涵','輸出：剩餘缺口率、替代配置、採購費與治理暴露權衡；以條件限制與手算案例查核，形成備援優先順序。\n治理指標不等於斷供機率；缺價不宣稱預算最佳化；未納入停產損失；新增治理資訊不代表供應容量增加。')
    arrow((4.2,2.07),(4.2,1.79));arrow((11.8,2.07),(11.8,1.79))
    for ext in ['svg','png','pdf']:fig.savefig(ROOT/f'圖表/研究流程架構圖.{ext}',dpi=220,bbox_inches='tight',facecolor=fig.get_facecolor())
    plt.close(fig)
    for ext in ['svg','png','pdf']:shutil.copy2(ROOT/f'圖表/研究流程架構圖.{ext}',ROOT/f'研究流程架構圖.{ext}')
    # Two result figures use calculated outputs, not partner image snapshots.
    data=json.loads((ROOT/'輸出結果/第三版互動資料.json').read_text(encoding='utf-8'));by={r['material_id']:r for r in data['indicators']}
    fig,ax=plt.subplots(figsize=(11,6.5));xs=[by[r['material_id']]['value_risk_upper'] for r in data['primary']];ys=[r['gap_rate']*100 for r in data['primary']]
    ax.scatter(xs,ys,s=[35+80*(by[r['material_id']]['annual_mean_import_usd']/1e9)**.5 for r in data['primary']],c='#126e7c',alpha=.65,edgecolors='white')
    for r,x,y in zip(data['primary'],xs,ys):
        if r['material_id'] in ['M41','M12','M05','M19','M09','M20']:ax.annotate(r['material'],(x,y),xytext=(5,6),textcoords='offset points',fontsize=9)
    ax.set(xlabel='2023–2025 金額治理加權 HHI（代理指標）',ylabel='2025 主情境剩餘缺口率（%）',title='結構風險與替代後缺口：保留不同觀察角度');ax.grid(alpha=.2);fig.tight_layout();fig.savefig(ROOT/'圖表/治理風險與供應缺口.png',dpi=180);plt.close(fig)
    improved=[r for r in data['primary'] if (r.get('governance_exposure_reduction') or 0)>1e-6]
    fig,ax=plt.subplots(figsize=(10,5))
    for r in improved:
        rows=sorted([x for x in data['frontier'] if x['material_id']==r['material_id']],key=lambda x:x['budget_premium']);ax.plot([x['budget_premium']*100 for x in rows],[(x['governance_exposure_reduction'] or 0)*100 for x in rows],marker='o',label=r['material'])
    ax.set(xlabel='相對最低替代採購費的預算增幅（%）',ylabel='替代治理暴露降幅（%）',title='補貨量固定下的成本與治理暴露權衡');ax.grid(alpha=.2)
    if improved:ax.legend(fontsize=9)
    fig.tight_layout();fig.savefig(ROOT/'圖表/成本與治理權衡.png',dpi=180);plt.close(fig)

def excel():
    from openpyxl import Workbook
    from openpyxl.styles import Font,PatternFill,Alignment
    from openpyxl.utils import get_column_letter
    wb=Workbook();ws=wb.active;ws.title='先讀我'
    notes=[['第三版：預算內治理配置','內容與口徑'],['研究目的','保留最大補貨量，在限定採購預算內降低替代來源治理暴露。'],['主要設定','2025基準；最大數量來源減供50%；歷史實現30%；單位價值漲20%；出口轉供5%；預算增幅10%。'],['價格缺值','所有有容量來源價格完整才認證預算最佳化；否則沿用M1，成本未必可估。'],['治理指標','六面向平均分數轉成 r=1-score/100，不是斷供機率。'],['資料使用','重算組員金額與治理資訊；不直接使用其30%成本、排名或未重現的3000次模擬。'],['缺口','M3未擴大容量，缺口與同情境M1相同。'],['欄位說明','文件/模型方法與使用說明.md 及 文件/欄位字典.csv'],['情境格點','全部單國情境含全部既有正進口來源；減供25/50/100%；M3預算0/5/10/25%。']]
    for row in notes:ws.append(row)
    specs=[('主情境','輸出結果/主情境材料結果.csv'),('新舊比較','輸出結果/第二三版比較.csv'),('預算治理權衡','輸出結果/預算與治理權衡.csv'),('全部單國情境','輸出結果/全部單國情境.csv'),('替代配置','輸出結果/主情境替代配置.csv'),('容量追溯','輸出結果/容量限制追溯.csv'),('中斷來源選擇','輸出結果/中斷來源選擇.csv'),('治理缺值下界','輸出結果/治理缺值下界情境.csv'),('治理結構指標','前處理/材料治理風險指標.csv'),('治理逐項貢獻','前處理/治理風險逐項貢獻.csv'),('治理配對','前處理/模型治理配對.csv'),('組員重算差異','前處理/組員與重算差異.csv'),('組員指標備查','資料庫/組員成果/組員指標對照.csv'),('資料採用表','文件/資料採用與捨棄.csv'),('欄位字典','文件/欄位字典.csv'),('模型查核','驗證/第三版模型檢查.csv')]
    for name,relative in specs:
        ws=wb.create_sheet(name)
        with (ROOT/relative).open(encoding='utf-8-sig',newline='') as f:
            for i,row in enumerate(csv.reader(f)):
                if i==0:ws.append(row);continue
                converted=[]
                for v in row:
                    if v=='':converted.append(None)
                    elif v in ['True','False']:converted.append(v=='True')
                    else:
                        try:converted.append(float(v) if any(t in v for t in ['.','e','E']) else int(v))
                        except ValueError:converted.append(v)
                ws.append(converted)
    for ws in wb:
        ws.freeze_panes='C2';ws.auto_filter.ref=ws.dimensions
        for c in ws[1]:c.fill=PatternFill('solid',fgColor='183247');c.font=Font(name='Microsoft JhengHei',color='FFFFFF',bold=True);c.alignment=Alignment(wrap_text=True,vertical='center')
        ws.row_dimensions[1].height=42
        for i,col in enumerate(ws.iter_cols(min_row=1,max_row=min(35,ws.max_row)),1):
            width=min(42,max(15,max(len(str(c.value or '')) for c in col)*1.1));ws.column_dimensions[get_column_letter(i)].width=width
    wb['先讀我'].column_dimensions['B'].width=105
    wb.save(ROOT/'輸出結果/第三版分析結果與資料檢查.xlsx')

def docs(data):
    s=data['summary'];cfg=data['config'];check=json.loads((ROOT/'驗證/第三版模型檢查摘要.json').read_text(encoding='utf-8'));risk=json.loads((ROOT/'前處理/治理資料摘要.json').read_text(encoding='utf-8'))
    choices=[dict(item='國別治理資訊與金額結構',decision='採用並重算',reason='以凍結WGI原始工作簿建立所有候選國六面向分數；用原始月進口資料重算金額占比，避免只用最大來源國分數。'),dict(item='組員33材料進口金額',decision='核對與追溯',reason='全部材料一對一配對；三年平均金額在四捨五入誤差內一致，實際計算使用原始月資料。'),dict(item='金額集中度與治理加權HHI',decision='採用框架與獨立計算',reason='與數量口徑並列，協助安排來源情境；不將指標當機率。'),dict(item='最大來源金額乘30%成本',decision='不入模',reason='未限制可替代數量，與M1/M3實際配置後成本定義不同。'),dict(item='綜合排行榜與四象限',decision='不作配置目標或硬篩選',reason='相對中位數及等權平均排名會遺漏小額但難替代材料；保留33項。'),dict(item='3000次模擬判定比例',decision='僅封存備查',reason='沒有產生程式與抽樣紀錄，無法重現；不當斷供機率或模型訓練標籤。'),dict(item='事件檢驗與安慰劑p值',decision='不入模',reason='描述性結果，不能用來校準來源中斷機率或容量。'),dict(item='歷史單價P90漲幅',decision='不自動入模',reason='產品組合與品級混合；沿用透明統一漲幅，可由設定重跑。')]
    write_csv(ROOT/'文件/資料採用與捨棄.csv',choices)
    dictionary={'material_id':'穩定材料識別碼，對應CCC稅則籃子','gap_rate':'剩餘缺口公斤數 / 基準總公斤數','replacement_rate':'補回公斤數 / 中斷公斤數；無中斷時空白','replacement_spend_usd':'實際配置到的替代採購費；用了缺價來源即空白','delta_cost_usd':'替代採購費減被取代來源同量基準費；未計缺口損失，可為負','minimum_cost_usd':'全部有容量候選價格完整時，同補貨量的M1最低採購費','budget_limit_usd':'minimum_cost_usd × (1+budget_premium)','budget_premium':'允許相對最低替代採購費增加的比例；不是總進口成本漲幅','replacement_governance_exposure':'Σ替代公斤×治理風險權重 / 基準總公斤數；不是機率','base_replacement_governance_exposure':'M1配置以相同治理權重計算的替代暴露','governance_exposure_reduction':'(M1暴露-M3暴露)/M1暴露；只衡量替代流量','optimization_status':'optimized=完成；fallback_missing_candidate_prices=缺價沿用M1；no_replacement=無替代量','budget_certified':'僅optimized為真，表示在本模型假設內符合採購預算','value_risk_upper':'2023–2025金額治理加權HHI，治理缺值採r=1上界','value_risk_lower':'相同指標但治理缺值採r=0下界','quantity_risk_upper':'2023–2025公斤治理加權HHI上界','risk_bound':'配置使用治理缺值的upper或lower界；缺值不是觀測分數','risk_upper':'有完整六項分數時為1-平均/100；否則為1','risk_lower':'有完整六項分數時為1-平均/100；否則為0','cap':'可分配替代公斤上限，沿用M1；不是已驗證閒置產能','x':'配置給該來源的替代公斤數'}
    write_csv(ROOT/'文件/欄位字典.csv',[dict(field=k,meaning=v) for k,v in dictionary.items()])
    improved=[r for r in data['primary'] if (r['governance_exposure_reduction'] or 0)>1e-6]
    details='\n'.join(f"- {r['material']}：替代治理暴露下降 {100*r['governance_exposure_reduction']:.2f}%，額外替代採購費 {r['additional_spend_vs_m1_usd']:,.2f} 美元。" for r in improved)
    method=f'''# 第三版模型方法與使用說明

第三版保留第二版可行供應集合，新增組員成果所使用的治理資訊，形成「結構風險觀察 → 單國中斷 → 預算內治理配置」。不將治理指標當成斷供機率，不假設新增資料會增加可供應數量。

## 資料與採用範圍

原始進口90份XLS重新解析，34869筆月紀錄與第二版完全一致。原始出口8份XLSX重算2806筆年度全球出口。組員33材料全部與本模型配對，其2023–2025年均金額核對通過。WGI使用本工作區先前已凍結的2026歷史重估版本，從原始六張工作表重新解析1931筆經濟體年度資料；來源網址與SHA256見資料庫/外部資料/WGI來源紀錄.json。本次不宣稱重新下載或進行外部文獻核對。

組員工作簿只有各材料最大來源治理分數，不能描述全部候選來源，因此用可追溯原始WGI補齊整個網絡。捨棄固定30%成本、綜合排名、事件p值、未重現3000次模擬與人工歷史P90校準；採用清單詳見同目錄CSV。未執行新的bootstrap，不沿用組員的模擬穩健度作模型結果。

## 治理指標與期間

r(c,y) = 1 - 六項治理分數平均 / 100，範圍0–1；六項必須完整。缺少時保留缺值，明列r∈[0,1]，不補法國、不以前後年平均冒充同年觀測。2025配置候選目前全部配對，缺值界線仍保留供未來更新。

2023–2025結構指標採合併三年國別量值占比s；同一國治理r以同年金額（或公斤）加權。R = 10000 × Σ(s²r)，金額與數量分開計算。這是明示的第三版口徑，不強行重現組員未提供程式的四捨五入分數，差異逐項輸出。配置則用2025同年分數，屬事後情境分析，非即時預測。WGI 2026包含對歷史序列的重新估計。

## 模型

對各材料獨立計算。設q_k為中斷國基準公斤、d為減供比例、L=d q_k。沿用M1產生各可用來源容量u_c；中斷國排除。歷史額外量乘實現率，再與可用全球出口規模參考上限取小；缺出口或矛盾沿用歷史並加旗標。出口不是閒置產能；HS6不保證CCC細項品級或供應商資格。

第一階段：X* = min(L, Σu_c)，先最大化補貨量。

第二階段：在Σx_c=X*、0≤x_c≤u_c下，最小化Σp_c x_c，得到Cmin。p_c為2025台灣進口單位價值乘(1+情境漲幅)，含組合差異，不是廠商報價；不以全球出口FOB單價填入。

第三階段（M3）：在同一補貨量與容量限制，加上Σp_c x_c≤Cmin(1+β)，最小化Σr_c x_c。主β=10%，另算0%、5%、25%。β為可審核的研究者預算假設，不是從組員30%推估而來。其後在相同最優治理暴露下再最小化採購費，以消除任意分配。數值採標準化線性規劃及微小容差。

若任一有正容量來源缺價格，即使該來源在基準配置未使用，也不能證明Cmin，因此整個M3回退M1，顯示未完成預算最佳化。若使用缺價來源，採購總費留空。沒有可補量時標示no_replacement。

## 成本與結果解讀

缺口G=L-X*，缺口率G/Q。替代採購費為Σp_c x_c；額外成本為Σp_c x_c-p_kX*，與組員q_k p_k ×30%不同。兩者不可相加。未替代部分的停產損失、庫存、認證、運輸時間與額外運費均未估計。零採購費或負成本差額不表示中斷沒有損失。

替代治理暴露E=Σr_c x_c/Q，降幅=(E_M1-E_M3)/E_M1，只衡量替代流量，不宣稱整體供應風險或真實斷供機率同幅下降。線性治理目標不等於最小化治理加權HHI，也未限制供應集中度；若企業需要供應國數量或集中度限制，需另建約束。13材料共用HS6池，不可把獨立情境直接加總成產業可用備援量。

## 已執行結果

33材料，6030組單國情境，132組主材料預算權衡。主情境20項完成最佳化、12項缺價回退、1項無替代量。4項替代治理暴露改善；缺口中位數仍為{100*s['median_gap']:.2f}%，與第二版相同。

{details}

## 操作與更新

開啟模型工具.html可離線選材料、中斷來源、25/50/100%減供、M1/M3與0/5/10/25%預算，並匯出單情境CSV。頁面查詢的是Python已算好的格點；不在瀏覽器內求解連續LP。其他參數請改設定/模型設定.json，再執行 python 程式/run_all.py。可用 --skip-ingest 重用已標準化輸入；完整更新應重新解析原始Excel。安裝需求見requirements.txt。

原始資料請加在本版資料庫，不需更動初版或第二版。供應參數覆寫.csv可填有證據的容量、單價與資格，必須保留證據說明。更新後重新檢查價格完整性、治理年份、材料稅則範圍與M3可行性。研究流程圖同時提供PNG、SVG、PDF，SVG保留文字便於修改。

## 查核

目前{check['checks']}項查核，通過{check['passed']}項；包含第二版99組三模式基準重現、全部M3數量守恆、來源容量、預算限制、治理暴露獨立加總、預算單調性，以及手算可得50/50配置的測試。瀏覽器檢查另記錄於驗證/第三版瀏覽器檢查.json。資料查核不代表具備真實中斷預測準確率。

組員檔案的8項點估計雙高與文字7項不同；第三版不沿用該分類作模型輸入，保留原ZIP和對照CSV供追溯。
'''
    (ROOT/'文件/模型方法與使用說明.md').write_text(method,encoding='utf-8')
    def table(headers,rows):return '<div class="scroll"><table><tr>'+''.join('<th>'+html.escape(str(x))+'</th>' for x in headers)+'</tr>'+''.join('<tr>'+''.join('<td>'+html.escape(str(x))+'</td>' for x in row)+'</tr>' for row in rows)+'</table></div>'
    rows=[]
    for r in sorted(data['primary'],key=lambda r:-r['gap_rate']):rows.append([r['material'],pct(r['gap_rate']),pct(r['replacement_rate']),r['optimization_status'],pct(r['governance_exposure_reduction']),fmt(r['additional_spend_vs_m1_usd'],2)])
    report=f'''<!doctype html><html lang="zh-Hant"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>第三版｜研究分析報告</title><style>{CSS}</style><header><small style="color:#9bd5dc">RESEARCH MODEL · VERSION 3 · 2026-12-16</small><h1>治理資訊能改善哪些替代採購決策？</h1><p>整合組員的來源風險觀點，保留第二版供應限制，以可核對的預算內配置回答。</p><a href="模型工具.html">開啟第三版模型工具 →</a></header><main>
<section><h2>第三版已算出的結果</h2><div class="stats"><div><b>33</b>全部材料</div><div><b>{s['scenarios']:,}</b>單國情境</div><div><b>{s['optimized_primary']}</b>主情境完成最佳化</div><div><b>{s['governance_improved_primary']}</b>替代治理暴露改善</div></div><p>主情境仍採2025基準、最大數量來源減供50%、歷史潛力實現30%、單位價值漲20%、出口轉供比例5%；第三版新增的採購預算上限為同補貨量最低採購費的110%。</p><p class="note">主情境缺口中位數 {100*s['median_gap']:.2f}%，與第二版相同。治理資訊改善的是在既有容量內如何分配訂單；12項因候選來源缺價回退M1，1項沒有替代量，不宣稱33項都完成預算最佳化。</p></section>
<section><h2>研究流程架構</h2><figure><img src="圖表/研究流程架構圖.svg" alt="第三版研究流程架構圖"></figure><p><a href="研究流程架構圖.png">下載PNG</a> · <a href="研究流程架構圖.svg">下載可編輯SVG</a> · <a href="研究流程架構圖.pdf">下載PDF</a></p></section>
<section><h2>從組員資料採用了什麼</h2>{table(['資料／方法','採用方式','理由'],[[r['item'],r['decision'],r['reason']] for r in choices])}<p>組員33項材料三年平均金額與原始資料在四捨五入誤差內一致。完整治理資料來自工作區已有的凍結WGI原始檔，重新解析所有國家六面向，未以組員工作簿中「最大來源國」的單一分數代表全部替代來源。來源SHA256與原始ZIP均保留。</p></section>
<section><h2>第三版的配置規則</h2><div class="formula">1. 最大補貨量 X* = min(中斷量, 各來源容量加總)\n2. 固定 X*，算最低替代採購費 Cmin\n3. 固定 X*，且採購費 ≤ Cmin × (1 + β)\n   最小化 Σ(替代公斤 × 治理風險權重 r)\n4. 相同治理暴露下，再最小化採購費\n\nr = 1 − 六項WGI平均分數 / 100；β = 0%、5%、10%、25%</div><p>預算是針對替代採購費，不是原總進口費；β是研究者可調假設。所有有正容量候選價格完整才認證Cmin與預算最佳化。治理缺值保留上下界，本次2025候選配對均完整。</p><p>治理權重是代理尺度，不能當成斷供機率；此目標只降低替代流量的線性治理暴露，不等於最小化集中度或整個供應鏈的風險。</p></section>
<section><h2>風險觀察與供應缺口並列</h2><figure><img src="圖表/治理風險與供應缺口.png" alt="金額治理風險與缺口散點圖"></figure><p>金額治理加權HHI使用2023–2025合併期間占比與逐年治理配對，配置使用2025公斤數。每個材料分開模擬，不以排名硬刪小額材料；例如多層光罩即使採購金額較小，最大來源減供仍可能無法補足。</p></section>
<section><h2>預算能換到多少治理暴露改善</h2><figure><img src="圖表/成本與治理權衡.png" alt="採購預算與治理暴露權衡"></figure>{table(['材料','主情境替代治理暴露降幅','比M1多付採購費（美元）'],[[r['material'],pct(r['governance_exposure_reduction']),fmt(r['additional_spend_vs_m1_usd'],2)] for r in improved])}<p>降幅的分母只含M1替代訂單治理暴露，不包括原本仍繼續供應的訂單，也不是未來斷供機率的降幅。無改善可能因可選容量有限，或原成本配置已是可行方案中治理暴露較低者。</p></section>
<section><h2>33項材料主情境</h2>{table(['材料','缺口率','補回中斷量','最佳化狀態','替代治理暴露降幅','多付採購費 USD'],rows)}<p><small>optimized：完成預算內最佳化；fallback_missing_candidate_prices：缺價沿用M1；no_replacement：無可補量。「無法估計」不等於零。完整欄位與其他減供來源請看Excel或模型工具。</small></p></section>
<section><h2>驗證與適用範圍</h2><p>{check['checks']}項模型與資料查核全部通過；99組第二版三模式基準可重現。全部M3情境檢查最大補貨量、數量守恆、容量上限、預算可行性與治理暴露重新加總。手算例子另驗證預算確實會限制便宜／較高治理風險與較貴／較低治理風險之間的轉單。</p><p>全球出口仍不是閒置產能，HS6不保證細項品級或來源資格；缺出口或鏡像矛盾仍沿用歷史並列旗標。未估計停產損失、庫存與交期；單位價值包含組合差異。13材料共用HS6出口池，各獨立情境不能相加。使用2026版歷史重估WGI與同年資料，屬事後情境分析；沒有真實中斷結果可驗證預測準確率。</p><p><a href="輸出結果/第三版分析結果與資料檢查.xlsx">下載完整結果與檢查Excel</a> · <a href="文件/模型方法與使用說明.md">完整公式與重建方法</a> · <a href="驗證/第三版模型檢查摘要.json">查核摘要</a></p></section></main></html>'''
    (ROOT/'研究分析報告.html').write_text(report,encoding='utf-8')
    readme=f'''第三版｜治理資訊與預算內替代配置｜2026-12-16

先開「模型工具.html」或「研究分析報告.html」，均可離線使用。
研究流程架構圖：根目錄與圖表/均提供PNG、SVG、PDF。
完整表格：輸出結果/第三版分析結果與資料檢查.xlsx。
公式、資料採用、欄位與限制：文件/模型方法與使用說明.md。

本版保留33材料，計算{s['scenarios']}組情境。主情境20項完成預算治理最佳化，12項缺價回退M1，1項無替代量，4項替代治理暴露改善。新增治理資訊不增加供應容量，所以主情境缺口中位數仍為{100*s['median_gap']:.2f}%。模型查核{check['passed']}/{check['checks']}通過。

M3：先補到與M1相同的最大量，再在最低替代採購費+10%的主預算下減少治理暴露。另比較0%、5%、25%。治理不等於斷供機率；缺價不宣稱預算最佳化；成本不含缺貨及停產損失。

組員資料採用金額結構與治理觀點，以原始月貿易資料及凍結WGI重新計算。其固定30%成本、綜合排名、未重現3000次模擬與事件p值不作模型參數。原ZIP保留在資料庫/組員成果。

資料夾自含90份進口XLS、8份出口XLSX、WGI原始工作簿、設定、程式、標準化輸入、結果與查核。
Python 3.11+：python -m pip install -r requirements.txt
完整重建：python 程式/run_all.py
瀏覽器查核（需Chrome或Edge及playwright）：python 程式/run_all.py --browser
只重用標準化輸入：加 --skip-ingest
模型工具查詢預先重算格點；修改其他參數後須重新執行。
可直接執行「重新執行.ps1」；若另有Python環境，可用自己的python執行上述指令。
'''
    (ROOT/'閱讀說明.txt').write_text(readme,encoding='utf-8')

def main():
    import build_final
    build_final.main()

if __name__=='__main__':main()
