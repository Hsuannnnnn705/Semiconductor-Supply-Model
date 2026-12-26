"""Extend the complete four-stage tool with offline M3 optimization."""
from common import *

def main():
    s=(ROOT/'程式/完整工具基底.html').read_text(encoding='utf-8')
    s=s.replace('第二版','第三版').replace('SECOND EDITION','THIRD EDITION')
    s=s.replace('加入9個經濟體的全球出口資料，比較歷史渠道、出口限制與新增候選探索。出口規模不是閒置產能，結果是條件式模擬。','整合進口、全球出口與國家治理資料，即時比較四種模式下的供應缺口、替代採購費與治理暴露。')
    s=s.replace('<option value="historical">','<option value="risk_budget">M3 治理預算配置</option><option value="historical">',1)
    s=s.replace('<label for="country">中斷來源國</label>','<label for="sourceSelector">來源選擇方式</label><select id="sourceSelector"><option value="quantity">最大數量來源</option><option value="value">最大金額來源</option><option value="risk">最大金額治理貢獻來源</option><option value="manual">自選來源</option></select><label for="country">中斷來源國</label>')
    s=s.replace('<button id="export">','<label for="riskBound">治理缺值口徑</label><select id="riskBound"><option value="upper">保守上界</option><option value="lower">下界對照</option></select><div class="range-label"><label for="budget">M3 替代採購預算增幅 β</label><output id="budgetValue"></output></div><input id="budget" type="range" min="0" max="100" step="1" value="10"><button id="reset">恢復基準情境</button><button id="export">',1)
    s=s.replace('M0 重現初版歷史渠道','M0 歷史渠道').replace('M1 出口限制既有渠道（主分析）','M1 出口限制既有渠道').replace('M2 新增出口候選（探索）','M2 新增出口候選探索')
    s=s.replace('M0: uᵢ = γ × Aᵢ','M0: uᵢ = γ × Aᵢ').replace('G = L − Σxᵢ ≥ 0','M3: Σxᵢ = X*（M1最大補貨量）<br>Σpᵢxᵢ ≤ Cmin(1+β)<br>min Σrᵢxᵢ<br>G = L − Σxᵢ ≥ 0')
    s=s.replace('只允許既有正重量進口渠道，或更新檔中明確加入的來源。允許跨國替代仍是待查證假設；單價不同也可能反映規格混合。表中美元均為USD。','M0／M1／M3使用既有渠道與明確供應參數；M2另納入出口候選。跨國品級相容為模型假設，單位價值含產品組合差異。美元均為USD。')
    s=s.replace('<div id="curve"></div>','<div id="curve"></div></div><div class="box"><h2>四模式對照</h2><div id="modeCompare" class="table-wrap"></div></div><div class="box"><h2>治理結構與預算權衡</h2><div id="riskSummary"></div><p class="small muted">固定目前中斷與供應條件；下列數字為相對同情境M1的替代治理暴露降幅，未涵蓋原供應與缺貨損失。</p><div id="budgetCurve"></div>',1)
    s=s.replace('HHI、CR3／CR5與第一來源國占比只用於來源結構描述與選擇情境；不作核心模型的目標函數或限制式。以下是2025年，與先前九年平均排名不同。','數量集中度描述2025年來源結構；金額及數量治理加權HHI使用2023–2025年。集中度不作配置目標；M3以替代公斤數的線性治理暴露為目標。')
    s=s.replace('<div id="pretable" class="table-wrap"></div>','<div id="pretable" class="table-wrap"></div></div><div class="box"><h2>金額與數量治理結構</h2><p class="small muted">r=1−六項治理分數平均／100；治理加權HHI=10000×Σ(s²r)。治理權重為代理指標，不是機率。</p><div id="governanceTable" class="table-wrap"></div>',1)
    s=s.replace('示範分類以缺口率10%、30%為分界，僅供閱讀，不是產業標準。沒有事件機率，排序稱為「情境脆弱性排序」。','排序依目前情境的缺口率；不代表未來斷供機率。M3與M1使用相同替代容量，因此缺口率相同，治理配置與採購費可不同。')
    start=s.index('</main><footer>');end=s.index('</footer>',start)
    s=s[:start]+'''</main><footer>第三版｜台灣半導體相關材料供應中斷情境分析。資料：台灣進口貿易資料、提供的9經濟體全球出口資料、World Bank WGI凍結資料。33材料獨立模擬；共用HS6出口池不可直接加總。<br><a href="研究分析報告.html">研究報告</a> · <a href="輸出結果/第三版分析結果與資料檢查.xlsx">完整結果Excel</a> · <a href="研究流程架構圖.pdf">研究流程架構圖</a> · <a href="模型說明.pdf">模型說明PDF</a>'''+s[end:]
    s=s.replace('function simulate(items,','function simulateBase(items,',1)
    start=s.index('function populateCountries()');end=s.index('function renderDB()',start)
    replacement="""function populateCountries(){let a=groups[$('material').value];$('country').innerHTML=a.filter(r=>r.q>0).sort((a,b)=>b.q-a.q).map(r=>'<option value="'+esc(r.country)+'">'+esc(r.country)+'（'+pct(r.q/a.reduce((s,r)=>s+r.q,0))+'）</option>').join('');selectSource()}\n"""
    s=s[:start]+replacement+(ROOT/'程式/live_model.js').read_text(encoding='utf-8')+'\n'+s[end:]
    s=s.replace("['price_source','價格來源']","['governance_risk','治理風險權重',x=>fmt(x,4),1],['price_source','價格來源']")
    s=s.replace("$('material').value='M37'","$('material').value='M41'")
    end="populateCountries();renderDB();window.MODEL_TEST={simulate,DATA,groups};"
    assert end in s
    final="""$('mode').value='risk_budget';$('budget').value=DATA.config.primary_budget_premium*100;
$('sourceSelector').addEventListener('change',selectSource);$('country').addEventListener('change',()=>{$('sourceSelector').value='manual'});$('budget').addEventListener('input',render);$('riskBound').addEventListener('change',render);
$('reset').addEventListener('click',()=>{$('mode').value='risk_budget';$('strategy').value='cost';$('window').value='long';$('shock').value=50;$('realization').value=30;$('markup').value=20;$('capture').value=5;$('exportYear').value='2025';$('quality').value='strict';$('budget').value=10;$('riskBound').value='upper';$('sourceSelector').value='quantity';selectSource();renderDB()});
$('governanceTable').innerHTML=table(DATA.indicators,[['material_id','材料ID'],['material','材料'],['value_risk_lower','金額治理HHI下界',x=>fmt(x,2),1],['value_risk_upper','金額治理HHI上界',x=>fmt(x,2),1],['quantity_risk_upper','數量治理HHI上界',x=>fmt(x,2),1],['annual_mean_import_usd','年均進口額 USD',x=>fmt(x),1]]);
populateCountries();renderDB();window.MODEL_TEST={simulate,simulateBase,DATA,groups,params,render,compute};"""
    s=s.replace(end,final)
    s=s.replace('基準與假設可追溯至壓縮檔CSV、SQLite、設定檔及程式。','')
    s=s.replace('多稅則籃子仍需規格查證。','多稅則籃子包含產品組合差異。')
    s=s.replace('還缺規格、庫存、認證與交期。','不包含規格、庫存、認證與交期資訊。')
    s=s.replace('需先確認規格可替代性。','存在細項品級差異。')
    (ROOT/'程式/tool_v3.html').write_text(s,encoding='utf-8')

if __name__=='__main__':main()
