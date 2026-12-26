"""Build the complete public release. No editing prompts or team-directed notes in the tool."""
from common import *
import html,os,statistics,csv,shutil

LABELS={'historical':'M0 歷史渠道','export_screen':'M1 出口限制','export_expand':'M2 出口候選探索','risk_budget':'M3 治理預算配置'}

def charts(data):
    import build_v3
    build_v3.diagram()
    import matplotlib.pyplot as plt
    import numpy as np
    from matplotlib.colors import ListedColormap,BoundaryNorm
    rows=read_csv(ROOT/'輸出結果/四模式主情境比較.csv');by={(r['material_id'],r['mode']):r for r in rows};order=sorted(data['materials'],key=lambda m:-float(by[m['material_id'],'export_screen']['gap_rate']))
    fig,ax=plt.subplots(figsize=(10,11));arr=np.array([[float(by[m['material_id'],mode]['gap_rate'])*100 for mode in LABELS] for m in order]);im=ax.imshow(arr,aspect='auto',cmap='YlOrRd',vmin=0,vmax=50)
    ax.set_xticks(range(4),['M0 歷史','M1 限制','M2 探索','M3 治理']);ax.set_yticks(range(33),[m['material_id']+' '+m['material'] for m in order],fontsize=8);ax.set_title('四模式主情境：33材料剩餘缺口率')
    for i in range(33):
        for j in range(4):ax.text(j,i,f'{arr[i,j]:.1f}',ha='center',va='center',fontsize=8,color='white' if arr[i,j]>30 else '#183247')
    fig.colorbar(im,ax=ax,label='缺口率（%）',shrink=.65);fig.tight_layout();fig.savefig(ROOT/'圖表/四模式缺口比較.png',dpi=170);plt.close(fig)
    changed=[m for m in order if abs(float(by[m['material_id'],'export_screen']['gap_rate'])-float(by[m['material_id'],'historical']['gap_rate']))>1e-8][::-1]
    fig,ax=plt.subplots(figsize=(11,6))
    for i,m in enumerate(changed):
        a=float(by[m['material_id'],'historical']['gap_rate'])*100;b=float(by[m['material_id'],'export_screen']['gap_rate'])*100;ax.plot([a,b],[i,i],color='#b8cfcd',lw=4);ax.scatter(a,i,color='#788e9c',label='M0 歷史' if i==0 else None);ax.scatter(b,i,color='#126e7c',label='M1 出口限制' if i==0 else None)
    ax.set_yticks(range(len(changed)),[m['material'] for m in changed]);ax.set(xlabel='剩餘缺口率（%）',title='出口規模限制改變9項材料的估計');ax.grid(axis='x',alpha=.2);ax.legend();fig.tight_layout();fig.savefig(ROOT/'圖表/出口限制影響.png',dpi=170);plt.close(fig)
    xs=read_csv(ROOT/'資料庫/輸入/全球出口標準化.csv');isos=sorted({r['reporterISO'] for r in xs});hss=sorted({r['hs6'] for r in xs});look={(r['reporterISO'],r['hs6']):r for r in xs if r['year']=='2025' and r['classificationCode']=='H6'};matrix=[]
    for iso in isos:
        line=[]
        for hs in hss:
            r=look.get((iso,hs));line.append(-1 if r is None else 2 if num(r['strict_mass_kg']) is not None else 1 if num(r['broad_mass_kg']) is not None else 0)
        matrix.append(line)
    fig,ax=plt.subplots(figsize=(12,5));im=ax.imshow(matrix,aspect='auto',cmap=ListedColormap(['#d9e0e5','#e7b784','#a9c8d3','#267b70']),norm=BoundaryNorm([-1.5,-.5,.5,1.5,2.5],4));ax.set_xticks(range(len(hss)),hss,rotation=90,fontsize=8);ax.set_yticks(range(len(isos)),isos);ax.set_title('2025年全球出口資料的質量覆蓋');cb=fig.colorbar(im,ax=ax,ticks=[-1,0,1,2]);cb.ax.set_yticklabels(['無紀錄','無可用質量','含估計質量','無估計旗標質量']);fig.tight_layout();fig.savefig(ROOT/'圖表/出口資料品質.png',dpi=170);plt.close(fig)
    es=read_csv(ROOT/'輸出結果/出口參數敏感度.csv');fig,axes=plt.subplots(1,2,figsize=(12,5),sharey=True)
    for ax,mode in zip(axes,['export_screen','export_expand']):
        for mid in ['M04','M09','M28','M37']:
            rs=sorted([r for r in es if r['material_id']==mid and r['mode']==mode and r['export_year']=='2025' and r['include_estimated']=='False'],key=lambda r:float(r['export_capture_fraction']));ax.plot([float(r['export_capture_fraction'])*100 for r in rs],[float(r['gap_rate'])*100 for r in rs],marker='o',label=rs[0]['material'])
        ax.set(title=LABELS[mode],xlabel='有效轉供比例（%）');ax.grid(alpha=.2)
    axes[0].set_ylabel('缺口率（%）');axes[1].legend(fontsize=8);fig.tight_layout();fig.savefig(ROOT/'圖表/出口參數敏感度.png',dpi=170);plt.close(fig)

def workbook():
    from openpyxl import Workbook
    from openpyxl.styles import Font,PatternFill,Alignment
    from openpyxl.utils import get_column_letter
    wb=Workbook();ws=wb.active;ws.title='使用說明'
    for row in [['第三版完整分析','口徑'],['模型模式','M0歷史、M1出口限制、M2候選探索、M3治理預算配置。'],['主情境','2025基準、最大數量來源減供50%、歷史實現30%、單位價值漲20%、出口轉供5%、M3預算10%。'],['即時操作','模型工具.html支援連續參數、四模式、歷史窗口、出口年份與質量口徑。'],['缺價','有容量來源價格不完整時，M3採M1配置，不認定預算最優；使用缺價來源時費用留空。'],['治理解讀','治理權重不是斷供機率；暴露降幅只衡量替代訂單。'],['成本解讀','費用未包含未補足缺口及停產損失；負成本差不代表中斷有利。'],['批次與即時','本工作簿是固定設定的批次結果；工具匯出CSV保存使用者當下設定。']]:ws.append(row)
    specs=[('四模式主情境','輸出結果/四模式主情境比較.csv'),('M3主情境','輸出結果/主情境材料結果.csv'),('新舊比較','輸出結果/第二三版比較.csv'),('完整敏感度','輸出結果/完整敏感度情境.csv'),('出口參數敏感度','輸出結果/出口參數敏感度.csv'),('策略比較','輸出結果/配置策略比較.csv'),('共同來源衝擊','輸出結果/共同來源國衝擊.csv'),('全部單國情境','輸出結果/全部單國情境.csv'),('預算治理權衡','輸出結果/預算與治理權衡.csv'),('替代配置','輸出結果/主情境替代配置.csv'),('容量追溯','輸出結果/容量限制追溯.csv'),('來源選擇','輸出結果/中斷來源選擇.csv'),('治理結構','前處理/材料治理風險指標.csv'),('治理配對','前處理/模型治理配對.csv'),('資料來源對照','前處理/組員與重算差異.csv'),('欄位字典','文件/欄位字典.csv'),('模型檢查','驗證/第三版模型檢查.csv')]
    if (ROOT/'驗證/最終版工具檢查.json').exists():
        checks=json.loads((ROOT/'驗證/最終版工具檢查.json').read_text(encoding='utf-8'));write_csv(ROOT/'驗證/最終版工具檢查.csv',checks['checks']);specs.append(('即時工具檢查','驗證/最終版工具檢查.csv'))
    for name,rel in specs:
        ws=wb.create_sheet(name)
        with (ROOT/rel).open(encoding='utf-8-sig',newline='') as f:
            for i,row in enumerate(csv.reader(f)):
                vals=[]
                for v in row:
                    if i==0:vals.append(v);continue
                    if v=='':vals.append(None)
                    elif v in ['True','False']:vals.append(v=='True')
                    else:
                        try:vals.append(float(v) if any(c in v for c in '.eE') else int(v))
                        except ValueError:vals.append(v)
                ws.append(vals)
    for ws in wb:
        ws.freeze_panes='C2';ws.auto_filter.ref=ws.dimensions;ws.row_dimensions[1].height=40
        for c in ws[1]:c.fill=PatternFill('solid',fgColor='183247');c.font=Font(name='Microsoft JhengHei',color='FFFFFF',bold=True);c.alignment=Alignment(wrap_text=True)
        for i,col in enumerate(ws.iter_cols(min_row=1,max_row=min(30,ws.max_row)),1):ws.column_dimensions[get_column_letter(i)].width=min(40,max(15,max(len(str(c.value or '')) for c in col)*1.05))
    wb['使用說明'].column_dimensions['B'].width=110;wb.save(ROOT/'輸出結果/第三版分析結果與資料檢查.xlsx')

def documents(data):
    from build_v3 import CSS
    s=json.loads((ROOT/'輸出結果/結果摘要.json').read_text(encoding='utf-8'));a=data['analysis_summary'];qc=json.loads((ROOT/'驗證/第三版模型檢查摘要.json').read_text(encoding='utf-8'));primary=read_csv(ROOT/'輸出結果/主情境材料結果.csv');four=read_csv(ROOT/'輸出結果/四模式主情境比較.csv');index={(r['material_id'],r['mode']):r for r in four};improved=[r for r in primary if num(r['governance_exposure_reduction'],0)>1e-6]
    def table(head,rows):return '<div class="scroll"><table><thead><tr>'+''.join('<th>'+html.escape(str(c))+'</th>' for c in head)+'</tr></thead><tbody>'+''.join('<tr>'+''.join('<td>'+html.escape(str(c))+'</td>' for c in row)+'</tr>' for row in rows)+'</tbody></table></div>'
    sections=[]
    def sec(title,paras,figure=None,tab=None):sections.append(dict(title=title,paragraphs=paras,figure=figure,table=tab))
    sec('研究目的與主要結果',[
        '本研究以台灣33組半導體相關材料為範圍，將來源結構、供應中斷、受限替代量與採購費用放在同一流程，回答兩個問題：既有與出口候選來源能補回多少中斷量？在維持可補數量的條件下，有限額外採購預算能否降低替代訂單的治理暴露？',
        f"基準為2025年；主情境設定各材料最大數量來源減供50%、歷史額外量實現30%、替代單位價值漲20%、有效出口轉供比例5%。M0／M1／M2／M3缺口率中位數分別為{pct(a['median_gaps']['historical'])}、{pct(a['median_gaps']['export_screen'])}、{pct(a['median_gaps']['export_expand'])}、{pct(a['median_gaps']['risk_budget'])}。M3與M1使用同一供應集合，兩者缺口率相同。",
        'M3主預算為相同補貨量最低替代採購費的110%。33項中20項完成預算內治理配置、12項因候選來源缺價採M1配置、1項沒有替代補貨量；4項的替代治理暴露可降低。這些結果是給定條件下的配置比較，未估計未來中斷機率或實際預測準確率。'],tab=(['模式','缺口率中位數','功能'],[[LABELS[k],pct(v),{'historical':'既有歷史渠道','export_screen':'歷史渠道加出口上限','export_expand':'新增出口候選','risk_budget':'M1集合內的預算治理配置'}[k]] for k,v in a['median_gaps'].items()]))
    sec('資料來源與研究範圍',[
        '進口資料包含90份原始XLS，重新解析後有34,869筆2017–2025年月貿易紀錄。44組原材料清單中沿用資料覆蓋完整且可用的33組；排除標示台灣的復進口來源。材料ID與CCC稅則籃子保留，因此名稱簡化不會改變材料識別。多稅則籃子可能含不同直徑、等級或用途，不直接視為同質產品。',
        '8份原始出口XLSX提供2,806筆年度對全球出口，涵蓋9經濟體與37個HS6：中國大陸、美國、日本、南韓、德國、法國、比利時、荷蘭與新加坡。資料不是台灣出口，也不是對台雙邊出口。未出現的國家或品項不視為零出口，這9經濟體不能代表完整全球供應範圍。',
        '治理資料使用隨研究資料封存的World Bank WGI 2026歷史重估工作簿，重新解析六個面向：發聲與問責、政治穩定、政府效能、監管品質、法治與貪腐控制。2017–2025年共有1,931筆可辨識經濟體年度紀錄。來源版本、檔案雜湊與國別ISO3映射保留於資料庫；同年資訊用於事後情境分析，不視為當時已可取得的預測資訊。'],figure='出口資料品質.png')
    sec('資料處理與品質口徑',[
        '每筆進口以材料、年、月、來源國與稅則碼形成唯一鍵，檢查非負量值、月份、重複鍵與年度覆蓋。公斤為數量配置單位，原千美元轉為美元；正金額但零重量、正重量但零金額分別保留旗標。國別基準單位價值只在公斤與金額都正值時估計，缺少價格不填為零。',
        '出口質量優先用正值、且未標估計的netWgt；再使用明確質量單位的qty或altQty，公克換成公斤。立方公尺及化學有效成分重量不直接換作總公斤。嚴格口徑排除所選質量的估計旗標，允許估計口徑提供對照。全期間嚴格可用質量2,020筆，允許估計後2,726筆，另80筆仍無可用質量。',
        'CCC與HS6按稅則籃子對應；同材料重複HS6只計一次。出口參考量依相同年份及分類版本配對，對台已知進口作下界扣除。若出口小於已知對台量、缺紀錄或單位不可用，不能解讀成零容量；M1保留歷史渠道上限並加旗標。13項材料共用部分HS6，獨立情境的出口池不可相加成產業總備援量。'])
    sec('四模式與最佳化公式',[
        '各材料分開計算。設Q為基準總公斤數、qₖ為中斷來源公斤數、d為減供比例，中斷量L=dqₖ。候選來源的歷史額外潛力Aᵢ=max(0,Hᵢ−qᵢ)，Hᵢ取基準年前完整年度的歷史最高量；γ為歷史潛力實現比例。中斷來源不分配自身替代量。',
        'M0採用uᵢ=γAᵢ。M1在出口資料可用時以uᵢ=min(γAᵢ,ρBᵢ)限制既有渠道，Bᵢ=max(0,Eᵢ−Tᵢ)，Eᵢ是全球HS6出口，Tᵢ是本資料可見的對台HS6進口下界；ρ為有效轉供比例。M2在M1外允許基準年沒有正重量進口的出口國候選，其uᵢ=ρBᵢ。出口規模與參考池均不是已驗證閒置產能，M2的細項品級與資格沒有被資料證實。',
        '成本策略先最大化補貨量X*=min(L,Σuᵢ)，再在Σxᵢ=X*、0≤xᵢ≤uᵢ下最小化Σpᵢxᵢ，得到Cmin。pᵢ是基準台灣進口單位價值乘以(1+漲幅)，不是廠商報價。M0／M1／M2另可選占比配置或不替代，作為策略對照；這些策略不宣稱達到同一成本最優。',
        'M3使用M1可行集合與最大補貨量，加入Σpᵢxᵢ≤Cmin(1+β)後，最小化Σrᵢxᵢ；rᵢ=1−六項治理分數平均/100，β是額外替代採購預算比例。相同治理暴露下，再選費用較低的配置。此目標為線性替代治理暴露，不等於最小化HHI或整體供應中斷機率。',
        '只要有正容量候選缺少價格，即使基準配置未使用，也無法認定完整Cmin，因此M3採M1配置並標示缺價。使用缺價來源時採購費留空。治理必須具六項完整分數；否則保留r∈[0,1]的上下界，不以其他國或其他年份冒充同年觀測。本次2025候選來源均有完整治理配對。'])
    sec('四模式結果與來源配置',[
        '加入出口限制後有9項材料的缺口估計相對M0改變；M2有21項材料缺口下降。M2可行集合較大，數量結果較小不構成實際備援資格或精準度的證據。M3固定M1最大補貨量，因此兩者在每個相同設定下的缺口一致；治理權重只改變替代訂單如何分配。',
        '金額較小的材料仍可能難以替代。例如相位漂移多層光罩在主情境沒有可用替代量，缺口率50%；硬質多層印刷電路的缺口率約48.19%。因此本研究保留全部33項，不以採購額或四象限排名硬性排除材料。'],figure='四模式缺口比較.png',tab=(['材料','M0缺口','M1缺口','M2缺口','M3缺口'],[[m['material']]+[pct(float(index[m['material_id'],mode]['gap_rate'])) for mode in LABELS] for m in sorted(data['materials'],key=lambda m:-float(index[m['material_id'],'export_screen']['gap_rate']))]))
    sec('採購預算與治理暴露的權衡',[
        '主情境中石英反應管及支撐器、螢石、鋁、丙二酚型環氧樹脂的替代治理暴露降低。各項同時列出相對M1增加的替代採購費，避免把較低治理權重表達成無代價的改善。其他材料可能受來源容量限制，或原成本配置已處於相同可行集合的治理較佳端點。',
        '替代治理暴露E=Σrᵢxᵢ/Q；降幅=(E_M1−E_M3)/E_M1，只涵蓋替代訂單，不含仍持續取得的原供應，也不含缺口。成本差ΔC=Σpᵢxᵢ−PₖX*，僅比較實際補回的相同數量，未計未補足部分的停產損失。負ΔC或零替代費均不代表中斷對企業有利。'],figure='成本與治理權衡.png',tab=(['材料','替代治理暴露降幅','相對M1增加採購費 USD'],[[r['material'],pct(float(r['governance_exposure_reduction'])),fmt(float(r['additional_spend_vs_m1_usd']),2)] for r in improved]))
    sec('敏感度、策略與共同來源衝擊',[
        f"批次分析保留{a['core_sensitivity']:,}組三模式核心敏感度：減供25／50／100%、歷史實現0／30／60／100%、單位價值漲0／20／50%，搭配長期與近三年窗口。另有{a['export_sensitivity']:,}組出口參數情境，交叉出口轉供1／5／10%、2024／2025參考年及嚴格／允許估計質量。",
        f"另輸出{a['strategy_comparison']}組不替代、占比與成本策略對照，以及{a['common_shocks']}組日本、中國大陸、美國、南韓、德國共同指定來源衝擊。各材料自身最大來源與共同指定來源是不同問題，沒有由共同來源進口者的初始損失為零；各材料公斤與缺口不直接加總。",
        'M3另提供6,030組既有來源逐一減供與預算比較紀錄，其中包含同情境M1基準，以及132組主材料預算權衡。互動工具可連續調整0–100%減供、歷史實現、單位價值漲幅、0–20%出口轉供與0–100%採購預算增幅，並即時計算。批次表為固定格點結果；匯出情境CSV則保存當下的實際設定。'],figure='出口參數敏感度.png')
    sec('工具操作與結果閱讀',[
        '模型工具可直接離線開啟，無須登入、連線或啟動伺服器。資料庫頁可查材料國別基準量、單位價值、出口池與治理資訊；前處理頁提供HHI、CR3／CR5及治理結構；模型頁設定材料、來源、模式與各情境參數；輸出頁比較全部材料及共同來源衝擊。',
        '來源可按數量最大、金額最大、金額治理貢獻最大或自選國家切換。M3採用其固定最大補貨量下的預算目標，所以一般替代策略選單在M3中固定為成本基準；其餘模式可選占比或不替代。模型頁同時顯示四模式對照、歷史實現敏感度與採購預算權衡。',
        '「匯出本次情境與配置」保存參數、數量、費用、治理指標與來源配置；「匯出目前材料比較」保存跨材料結果。恢復基準情境會重設所有情境參數及最大數量來源。缺價以「無法估計」呈現，治理缺值可選上界／下界；這些狀態與模式一起保留於CSV。'])
    sec('驗證與適用範圍',[
        f"{qc['passed']}項資料與模型查核通過，包括原始進口重新解析、33材料配對、99組M0／M1／M2第二版基準重現、全部M3數量守恆、容量、預算、治理暴露重新加總與手算案例。小來源中斷以本次補貨量縮放，避免大市場中的小量被求解容差忽略。",
        '瀏覽器模型另與Python線性規劃獨立對照已交付格點及非格點參數，檢查可行性與最優性對偶差距；介面檢查涵蓋四頁功能、參數即時更新、CSV匯出、手機版面與離線運作。瀏覽器求解採受限線性配置的支持解與預算邊界混合，並保留數值最優性查核。',
        '結果適用於年度靜態情境。未建模庫存耗盡、到貨日、認證時間、供應商個別產能、合約、運輸中斷與停工損失；全球出口不能等同可用餘裕，國別治理不等於出口管制傾向。規格混合、同年事後資訊、9國資料範圍與共用HS6池限制均影響解讀。資料檢查與最優性查核不構成真實中斷事件的因果識別或預測準確率驗證。'])
    sec('治理結構與中斷來源的比較',[
        '結構風險觀察同時保留金額與公斤兩種占比。金額反映採購支出的來源分布，公斤反映模型的供應數量分布；單位價值差異可能使兩種最大來源不同。2023–2025合併期間先形成各國占比，再以同年度量值對治理權重加權，兩種治理加權HHI各自計算，不混成單一物理供應量。',
        '工具的來源選擇以2025年正重量既有渠道為範圍，分別選擇數量最大、金額最大或金額占比平方乘治理權重貢獻最大者；也可直接指定國家。金額治理貢獻用於提出壓力情境，不視為哪個國家最可能斷供。對不同來源施加相同減供比例，影響量仍取決於該國的基準公斤數。',
        '圖中並列三年金額治理結構與2025年主情境缺口，點大小反映年均進口金額。兩軸期間與定義不同，圖形用於描述互補資訊，不能用來估計因果關係。結構指數較低也可能有嚴重替代缺口，因此來源治理與補貨能力必須分別閱讀。'],figure='治理風險與供應缺口.png')
    sec('研究流程與資料追溯',[
        '研究流程為資料收集、量值與稅則處理、來源治理結構、受限替代集合、四模式情境與成本治理權衡。原始Excel、WGI工作簿、國別映射、標準化CSV、SQLite、輸出及來源雜湊隨資料包提供。WGI為凍結的2026歷史重估版本，來源紀錄日期2026-12-10；本版發行日期2026-12-17。'],figure='研究流程架構圖.svg')
    parts=[]
    for i,secdata in enumerate(sections,1):
        body=''.join('<p>'+html.escape(p)+'</p>' for p in secdata['paragraphs'])
        if secdata['figure']:body+='<figure><img src="圖表/'+secdata['figure']+'" alt="'+html.escape(secdata['title'])+'"></figure>'
        if secdata['table']:body+=table(*secdata['table'])
        parts.append('<section id="s'+str(i)+'"><h2>'+str(i)+'. '+secdata['title']+'</h2>'+body+'</section>')
    nav=' · '.join('<a href="#s'+str(i)+'">'+r['title']+'</a>' for i,r in enumerate(sections,1))
    report='<!doctype html><html lang="zh-Hant"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>第三版｜完整研究報告</title><style>'+CSS+' @media print{header{background:white;color:#183247;padding:15px}main{max-width:none;padding:0}section{border:0;padding:10px;break-inside:auto}figure{break-inside:avoid}table{font-size:10px}.scroll{overflow:visible}nav{display:none}a{color:#183247}h2{break-after:avoid}p{orphans:3;widows:3}}</style><header><small style="color:#9bd5dc">THIRD EDITION · PUBLIC RELEASE · 2026-12-17</small><h1>台灣半導體相關材料供應中斷與替代配置</h1><p>歷史渠道、出口規模限制、候選探索與治理預算的四模式分析</p><a href="模型工具.html">使用模型工具</a> · <a href="輸出結果/第三版分析結果與資料檢查.xlsx">完整Excel</a> · <a href="模型說明.pdf">PDF</a></header><main><section><nav>'+nav+'</nav></section>'+''.join(parts)+'</main></html>'
    (ROOT/'研究分析報告.html').write_text(report,encoding='utf-8');(ROOT/'模型說明.html').write_text(report,encoding='utf-8')
    markdown='# 台灣半導體相關材料供應中斷與替代配置｜第三版\n\n發行日期：2026-12-17\n\n'+'\n\n'.join('## '+r['title']+'\n\n'+'\n\n'.join(r['paragraphs']) for r in sections)
    (ROOT/'文件/模型方法與使用說明.md').write_text(markdown,encoding='utf-8')
    from docx import Document
    from docx.shared import Pt,Cm
    from docx.oxml.ns import qn
    doc=Document();normal=doc.styles['Normal'];normal.font.name='Times New Roman';normal.font.size=Pt(12);normal.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'Microsoft JhengHei');normal.paragraph_format.line_spacing=1.15
    doc.add_heading('台灣半導體相關材料供應中斷與替代配置',0);doc.add_paragraph('第三版完整研究報告｜2026年12月17日')
    for r in sections:
        doc.add_heading(r['title'],1)
        for para in r['paragraphs']:doc.add_paragraph(para)
        if r['figure'] and r['figure'].endswith('.png'):doc.add_picture(str(ROOT/'圖表'/r['figure']),width=Cm(15.5))
        if r['table']:
            head,rows=r['table'];t=doc.add_table(rows=1,cols=len(head));t.style='Table Grid'
            for c,v in zip(t.rows[0].cells,head):c.text=str(v)
            for row in rows:
                for c,v in zip(t.add_row().cells,row):c.text=str(v)
    doc.save(ROOT/'研究報告第三版.docx')
    (ROOT/'閱讀說明.txt').write_text('第三版｜台灣半導體相關材料供應中斷與替代配置\n發行日期：2026-12-17\n\n直接開啟「模型工具.html」即可離線使用，不需安裝Python或啟動伺服器。\n四個頁面：資料庫、前處理、模型、輸出結果。\n模式：M0歷史渠道、M1出口限制、M2候選探索、M3治理預算配置。\n可連續調整減供、歷史實現、價格漲幅、出口轉供及M3預算；可切換歷史窗口、出口參考年、估計質量口徑與來源。\n匯出CSV保存畫面當下的情境與配置；跨材料比較可另行匯出。\n\n研究分析報告.html：完整方法、結果與敏感度。\n研究報告第三版.docx、模型說明.pdf：可閱讀與列印的研究報告。\n輸出結果/第三版分析結果與資料檢查.xlsx：全部批次結果與查核。\n研究流程架構圖：PNG、SVG、PDF。\n文件/模型方法與使用說明.md：文字版方法。\n\n模型結果為年度條件式情境。全球出口不是閒置產能，治理不是斷供機率；費用不含缺貨與停產損失。缺價保留空值。\n',encoding='utf-8')

def main():
    import make_final_tool
    make_final_tool.main();data=json.loads((ROOT/'輸出結果/完整工具資料.json').read_text(encoding='utf-8'));template=(ROOT/'程式/tool_v3.html').read_text(encoding='utf-8');payload=json.dumps(data,ensure_ascii=False,separators=(',',':'),allow_nan=False).replace('</','<\\/')
    (ROOT/'模型工具.html').write_text(template.replace('__PAYLOAD__',payload),encoding='utf-8')
    charts(data);documents(data);workbook();print('Complete public third edition built.',flush=True)

if __name__=='__main__':main()
