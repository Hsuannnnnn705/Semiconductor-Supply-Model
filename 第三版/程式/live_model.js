/* Bounded linear allocation with one acquisition budget. Fully offline. */
function simulate(items,country,d,g,markup,window,strategy,mode='export_screen',capture=.05,year=2025,estimated=false,premium=.1,riskBound='upper'){
 const base=simulateBase(items,country,d,g,markup,window,mode==='risk_budget'?'cost':strategy,mode==='risk_budget'?'export_screen':mode,capture,year,estimated);
 const risk=r=>r['risk_'+riskBound]??(riskBound==='upper'?1:0),Q=base.baseline_kg,T=base.replacement_kg;
 let aa=base.allocations.map(r=>({...r,risk:risk(r)}));
 const exp=a=>a.reduce((s,r)=>s+r.x*r.risk,0),e0=exp(aa),C0=base.replacement_spend_usd;
 if(mode!=='risk_budget')return {...base,risk_bound:riskBound,base_replacement_governance_exposure:e0/Q,replacement_governance_exposure:e0/Q,average_replacement_governance_risk:T>0?e0/T:null,optimization_status:'comparison_strategy',budget_certified:false};
 let status='optimized',dualGap=0;
 if(T<=Math.max(1e-10,Q*1e-13))status='no_replacement';
 else if(base.unpriced_capacity_kg>0)status='fallback_missing_candidate_prices';
 else{
  const P=C0/T,B=C0*(1+premium),cost=x=>x.reduce((s,v,i)=>s+v*aa[i].price,0),exposure=x=>x.reduce((s,v,i)=>s+v*aa[i].risk,0);
  function fill(lambda,cheapest=false){let order=aa.map((r,i)=>i).sort((i,j)=>{
   let a=aa[i],b=aa[j];return (cheapest?a.price-b.price:(a.risk+lambda*a.price/P)-(b.risk+lambda*b.price/P))||(cheapest?a.risk-b.risk:a.price-b.price)||(a.country<b.country?-1:a.country>b.country?1:0)});
   let x=aa.map(()=>0),left=T;for(const i of order){x[i]=Math.min(aa[i].cap,left);left=Math.max(0,left-x[i])}return x}
  let x=fill(0),lambda=0;
  if(cost(x)>B+Math.max(1e-8,B*1e-12)){
   if(premium===0){x=fill(0,true)}else{
    let lo=0,hi=1,bad=x,good=fill(hi),guard=0;
    while(cost(good)>B&&guard++<90){hi*=2;good=fill(hi)}
    if(cost(good)>B+Math.max(.0001,B*1e-10))throw Error('預算可行性求解失敗');
    for(let k=0;k<90;k++){let mid=(lo+hi)/2,z=fill(mid);if(cost(z)>B){lo=mid;bad=z}else{hi=mid;good=z}}
    const cb=cost(bad),cg=cost(good),mix=cb>cg?Math.max(0,Math.min(1,(B-cg)/(cb-cg))):0;
    x=good.map((v,i)=>v*(1-mix)+bad[i]*mix);lambda=(lo+hi)/2;
    const supported=fill(lambda),dual=exposure(supported)+lambda*(cost(supported)-B)/P;
    dualGap=Math.max(0,exposure(x)-dual)/Q;
   }
  }
  // Match the Python lexicographic cost tie-break within its 1e-10 normalized risk tolerance.
  const riskLimit=exposure(x)+1e-10*T;
  let cheap=fill(0,true);
  if(exposure(cheap)<=riskLimit){x=cheap}else{
   function fillCost(mu){const order=aa.map((r,i)=>i).sort((i,j)=>(aa[i].price/P+mu*aa[i].risk)-(aa[j].price/P+mu*aa[j].risk)||(aa[i].price-aa[j].price)||(aa[i].country<aa[j].country?-1:1));let z=aa.map(()=>0),left=T;for(const i of order){z[i]=Math.min(aa[i].cap,left);left=Math.max(0,left-z[i])}return z}
   let lo=0,hi=1,bad=cheap,good=fillCost(hi),guard=0;
   while(exposure(good)>riskLimit&&guard++<90){hi*=2;good=fillCost(hi)}
   for(let k=0;k<90;k++){const mu=(lo+hi)/2,z=fillCost(mu);if(exposure(z)>riskLimit){lo=mu;bad=z}else{hi=mu;good=z}}
   const eb=exposure(bad),eg=exposure(good),mix=eb>eg?Math.max(0,Math.min(1,(riskLimit-eg)/(eb-eg))):0;x=good.map((v,i)=>v*(1-mix)+bad[i]*mix);
  }
  aa=aa.map((r,i)=>({...r,x:x[i]}));
 }
 const spend=aa.some(r=>r.price===null&&r.x>Math.max(1e-8,Q*1e-12))?null:aa.reduce((s,r)=>s+r.x*(r.price??0),0),e1=exp(aa),pk=items.find(r=>r.country===country)?.p??null;
 return {...base,mode:'risk_budget',strategy:'cost',budget_premium:premium,risk_bound:riskBound,allocations:aa,optimization_status:status,budget_certified:status==='optimized',minimum_cost_usd:base.unpriced_capacity_kg===0?C0:null,budget_limit_usd:C0!==null&&base.unpriced_capacity_kg===0?C0*(1+premium):null,replacement_spend_usd:spend,delta_cost_usd:spend!==null&&pk!==null?spend-pk*T:T===0?0:null,additional_spend_vs_m1_usd:spend!==null&&C0!==null?spend-C0:null,base_replacement_governance_exposure:e0/Q,replacement_governance_exposure:e1/Q,governance_exposure_reduction:e0>0?(e0-e1)/e0:null,average_replacement_governance_risk:T>0?e1/T:null,governance_missing_capacity_kg:aa.filter(r=>r.risk_missing).reduce((s,r)=>s+r.cap,0),solver_duality_gap:dualGap};
}
function params(){return {d:+$('shock').value/100,g:+$('realization').value/100,p:+$('markup').value/100,w:$('window').value,s:$('strategy').value,mode:$('mode').value,rho:+$('capture').value/100,year:+$('exportYear').value,est:$('quality').value==='broad',budget:+$('budget').value/100,rb:$('riskBound').value}}
function compute(mid,country,p,mode=p.mode,g=p.g){return simulate(groups[mid],country,p.d,g,p.p,p.w,p.s,mode,p.rho,p.year,p.est,p.budget,p.rb)}
const modeName={historical:'M0 歷史渠道',export_screen:'M1 出口限制',export_expand:'M2 候選探索',risk_budget:'M3 治理預算配置'};
function render(){
 const isM3=$('mode').value==='risk_budget';$('strategy').disabled=isM3;if(isM3)$('strategy').value='cost';$('budget').disabled=!isM3;
 const p=params(),mid=$('material').value,m=DATA.materials.find(r=>r.material_id===mid),r=compute(mid,$('country').value,p);CURRENT={material_id:mid,material:m.material,...r};
 ['shock','realization','markup','capture','budget'].forEach(id=>$(id+'Value').textContent=$(id).value+'%');
 $('modeNote').textContent={historical:'採用既有進口渠道的歷史供應潛力。',export_screen:'在既有渠道歷史潛力上，加入可用出口參考池限制。',export_expand:'另納入無基準進口量的出口國候選；細項品級與供應資格尚未驗證。',risk_budget:'固定M1最大補貨量，在採購預算內最小化替代訂單的治理暴露。'}[p.mode];
 $('resultTitle').textContent=m.material+'｜'+modeName[p.mode];$('resultMeta').textContent=DATA.config.baseline_year+' 年基準 '+fmt(r.baseline_kg)+' kg；中斷來源：'+r.shock_country+'；所有參數依畫面設定即時計算。';
 const cards=[['供應損失量',fmt(r.loss_kg,1)+' kg',''],['替代補足量',fmt(r.replacement_kg,1)+' kg','teal'],['未補足缺口率',pct(r.gap_rate),'red'],['替代補足率',pct(r.replacement_rate),'teal'],['替代採購支出',r.replacement_spend_usd===null?'無法估計':'US$ '+fmt(r.replacement_spend_usd),''],['同補足量成本差 ΔC',r.delta_cost_usd===null?'無法估計':(r.delta_cost_usd<0?'−':'+')+'US$ '+fmt(Math.abs(r.delta_cost_usd)),'gold']];
 if(isM3)cards.push(['替代治理暴露降幅',pct(r.governance_exposure_reduction),'teal'],['替代採購預算上限',r.budget_limit_usd===null?'無法認定':'US$ '+fmt(r.budget_limit_usd),''],['相對M1多付採購費',r.additional_spend_vs_m1_usd===null?'無法估計':'US$ '+fmt(r.additional_spend_vs_m1_usd),'gold']);
 $('metrics').innerHTML=cards.map(c=>'<div class="metric"><div class="label">'+c[0]+'</div><div class="value '+c[2]+'">'+c[1]+'</div></div>').join('');
 $('stack').innerHTML=[[r.remaining_original_kg,'#73869a'],[r.replacement_kg,'#36c2ac'],[r.gap_kg,'#f27b7c']].map(([n,c])=>'<div style="width:'+100*n/r.baseline_kg+'%;background:'+c+'" title="'+fmt(n,1)+' kg"></div>').join('');
 let msg=isM3?{optimized:'已完成預算內治理配置；補貨量與同情境M1相同。',fallback_missing_candidate_prices:'有容量的候選來源缺少價格，本情境採M1配置，不認定為預算內最優解。',no_replacement:'本情境無替代補貨量。'}[r.optimization_status]:'目前顯示 '+modeName[p.mode]+' 的 '+{cost:'最大補貨量下最低已知採購費',proportional:'占比配置',none:'不啟動替代供應'}[p.s]+'。';
 msg+=' 成本差額只涵蓋已補回的同量採購，未含缺貨與停產損失；治理指標不是斷供機率。';if(r.unpriced_capacity_kg>0)msg+=' 候選價格不完整，數量結果保留；若使用缺價來源，採購費留空。';if(r.replacement_kg===0)msg+=' 零採購費不代表中斷沒有損失。';$('status').textContent=msg;
 $('allocation').innerHTML=r.allocations.length?table(r.allocations.map(a=>({...a,risk:a['risk_'+p.rb]??(p.rb==='upper'?1:0)})),[['country','來源國'],['q','基準量 kg',x=>fmt(x,1),1],['historical_cap','歷史上限 kg',x=>fmt(x,1),1],['export_cap','出口參考上限 kg',x=>fmt(x,1),1],['cap','有效上限 kg',x=>fmt(x,1),1],['price','情境 USD/kg',x=>fmt(x,3),1],['risk','治理風險權重',x=>fmt(x,4),1],['new_candidate','渠道類型',x=>x?'出口候選':'既有渠道'],['x','替代配置 kg',x=>fmt(x,1),1]]):'<p style="padding:15px">本情境沒有可分配的替代容量。</p>';
 $('curve').innerHTML=[0,.1,.3,.6,1].map(g=>{const z=compute(mid,r.shock_country,p,p.mode,g);return '<div class="barrow"><span>歷史實現 '+pct(g)+'</span><div class="track"><div class="fill" style="width:'+100*z.gap_rate+'%"></div></div><span>'+pct(z.gap_rate)+'</span></div>'}).join('');
 const modes=Object.keys(modeName).map(mode=>({label:modeName[mode],...compute(mid,r.shock_country,p,mode)}));$('modeCompare').innerHTML=table(modes,[['label','模式'],['gap_rate','缺口率',pct,1],['replacement_rate','補足率',pct,1],['replacement_spend_usd','替代採購費 USD',x=>fmt(x),1],['average_replacement_governance_risk','替代量平均治理權重',x=>fmt(x,4),1],['optimization_status','計算狀態',stateName]]);
 const ind=DATA.indicators.find(x=>x.material_id===mid);$('riskSummary').innerHTML='<p>2023–2025 金額治理加權HHI：<b>'+fmt(ind.value_risk_upper,2)+'</b>；數量治理加權HHI：<b>'+fmt(ind.quantity_risk_upper,2)+'</b>。年均進口額：US$ '+fmt(ind.annual_mean_import_usd)+'。</p><p class="small muted">結構指標使用三年合併占比與逐年治理配對；配置使用2025年數量、單位價值與治理。各尺度不互相替代。</p>';
 $('budgetCurve').innerHTML=[0,.05,.1,.25,.5].map(b=>{let z=compute(mid,r.shock_country,{...p,budget:b},'risk_budget');return '<div class="barrow"><span>採購預算增幅 '+pct(b)+'</span><div class="track"><div class="fill" style="width:'+Math.max(0,100*(z.governance_exposure_reduction??0))+'%"></div></div><span>'+pct(z.governance_exposure_reduction)+'</span></div>'}).join('');
 renderRank();window.CURRENT=CURRENT;
}
function stateName(s){return {optimized:'預算內最優',fallback_missing_candidate_prices:'缺價，採M1配置',no_replacement:'無替代量',comparison_strategy:'依所選策略'}[s]??s}
function renderRank(){const p=params(),c=$('comparisonCountry').value;RANK=DATA.materials.map(m=>{const k=c==='__top__'?topCountry(groups[m.material_id]):c,rows={};Object.keys(modeName).forEach(mode=>rows[mode]=compute(m.material_id,k,p,mode));return {...m,...rows[p.mode],m0gap:rows.historical.gap_rate,m1gap:rows.export_screen.gap_rate,m2gap:rows.export_expand.gap_rate,m3gap:rows.risk_budget.gap_rate,m3reduction:rows.risk_budget.governance_exposure_reduction,m3status:stateName(rows.risk_budget.optimization_status)}}).sort((a,b)=>b.gap_rate-a.gap_rate||a.material_id.localeCompare(b.material_id));
 $('rankmeta').textContent=modeName[p.mode]+'；減供 '+pct(p.d)+'；歷史實現 '+pct(p.g)+'；單位價值漲幅 '+pct(p.p)+'；出口轉供 '+pct(p.rho)+'；M3預算增幅 '+pct(p.budget)+'。'+(c==='__top__'?'各材料自身最大數量來源分別中斷。':'共同來源 '+c+'；沒有該國正進口者中斷量為零。');
 $('rankbars').innerHTML=RANK.slice(0,10).map(r=>'<div class="barrow"><span>'+esc(r.material_id+' '+r.material)+'</span><div class="track"><div class="fill" style="width:'+100*r.gap_rate+'%"></div></div><span>'+pct(r.gap_rate)+'</span></div>').join('');
 $('ranktable').innerHTML=table(RANK,[['material_id','材料ID'],['material','材料'],['shock_country','中斷來源'],['gap_rate','目前缺口率',pct,1],['m0gap','M0缺口率',pct,1],['m1gap','M1缺口率',pct,1],['m2gap','M2缺口率',pct,1],['m3gap','M3缺口率',pct,1],['m3reduction','M3替代治理暴露降幅',pct,1],['m3status','M3計算狀態'],['replacement_rate','補足率',pct,1],['delta_cost_usd','成本差 USD',x=>fmt(x),1]]);window.RANK=RANK;
}
function selectSource(){let rs=groups[$('material').value].filter(r=>r.q>0),mode=$('sourceSelector').value;if(mode==='manual')return render();let key=mode==='value'?'baseline_value_usd':'q';let r=[...rs].sort((a,b)=>{let av=mode==='risk'?(a.baseline_value_usd??0)**2*a.risk_upper:a[key]??0,bv=mode==='risk'?(b.baseline_value_usd??0)**2*b.risk_upper:b[key]??0;return bv-av||(a.country<b.country?-1:1)})[0];$('country').value=r.country;render()}
