"""Native editable one-slide PPTX plus a matching exact-size vector poster.

Uses only standard Python and bundled plotting packages. No Office automation required.
"""
from pathlib import Path
import sys,os,json,csv,re,math,zipfile,html,textwrap,hashlib
from xml.sax.saxutils import escape

HERE=Path(__file__).resolve().parent;OUT=HERE.parent;ROOT=OUT.parent
W=ROOT.parent
sys.path.insert(0,str(W/'_初版建置環境'))
from PIL import ImageFont
CM=72/2.54;WIDTH=70*CM;HEIGHT=99.1*CM
FONT='Microsoft JhengHei';AFONT='Arial'
FONTFILE='C:/Windows/Fonts/msjh.ttc';ARIAL='C:/Windows/Fonts/arial.ttf'
STEM='GXX_GovernanceAllocation_Poster'
scene=[]

def loadcsv(name):
    with (ROOT/name).open(encoding='utf-8-sig',newline='') as f:return list(csv.DictReader(f))

def measure(s,size,font=FONT):
    f=ImageFont.truetype(ARIAL if font==AFONT else FONTFILE,round(size*4))
    return f.getlength(s)/4

def wrap(s,width,size,font=FONT):
    result=[]
    for para in s.split('\n'):
        if not para:result.append('');continue
        tokens=re.findall(r"https?://[^\s]+|[A-Za-zÀ-ÖØ-öø-ÿ0-9]+(?:[.'’:/–−+\-][A-Za-zÀ-ÖØ-öøø-ÿ0-9]+)*[%％]?|.",para)
        current=[]
        for c in tokens:
            line=''.join(current)
            if current and measure(line+c,size,font)>width:
                carry=''
                if c in '，。；：、？！）〕】％%' or current[-1] in '（〔【(':carry=current.pop()
                result.append(''.join(current).rstrip());current=[carry,c.lstrip()] if carry else [c.lstrip()]
            else:current.append(c)
        result.append(''.join(current))
    return result

def txt(x,y,w,s,size=30,bold=False,align='left',font=FONT,leading=1.22,maxh=None,tag='body',italic_ranges=None):
    x*=CM;y*=CM;w*=CM;lines=wrap(s,w,size,font);lh=size*leading;h=len(lines)*lh
    if maxh is not None and h>maxh*CM:raise ValueError(f'Text too tall ({h/CM:.2f}cm): {s[:45]}')
    scene.append(dict(kind='text',x=x,y=y,w=w,h=h+size*.2,lines=lines,size=size,bold=bold,align=align,font=font,lh=lh,tag=tag,raw=s,italic_ranges=italic_ranges or []))
    return h/CM

def line(x1,y1,x2,y2,width=.7,color='707070',tag='line'):
    scene.append(dict(kind='line',x=x1*CM,y=y1*CM,w=(x2-x1)*CM,h=(y2-y1)*CM,width=width,color=color,tag=tag))

def rect(x,y,w,h,color=None,stroke=None,tag='shape'):
    scene.append(dict(kind='rect',x=x*CM,y=y*CM,w=w*CM,h=h*CM,color=color,stroke=stroke,tag=tag))

def heading(x,y,w,s):txt(x,y,w,s,46,True,leading=1.12,tag='heading')

def segments(e,s):
    """APA7 journal/volume and dataset-title italics, retained in both PDF and PPTX."""
    if e['tag']!='reference':return [(s,False)]
    phrases=['International Journal of Logistics Research and Applications, 6','International Journal of Logistics: Research and Applications, 9','Worldwide Governance Indicators, 2026 update','海關進出口統計','UN Comtrade']
    pos=e['raw'].find(s);pos=max(0,pos);flags=[False]*len(s)
    for phrase in phrases:
        st=e['raw'].find(phrase)
        if st<0:continue
        for i in range(len(s)):
            if st<=pos+i<st+len(phrase):flags[i]=True
    groups=[]
    for ch,flag in zip(s,flags):
        if groups and groups[-1][1]==flag:groups[-1]=(groups[-1][0]+ch,flag)
        else:groups.append((ch,flag))
    return groups

def render_scene():
    main=json.loads((ROOT/'輸出結果/結果摘要.json').read_text(encoding='utf-8'));analysis=json.loads((ROOT/'輸出結果/完整分析摘要.json').read_text(encoding='utf-8'))
    comp=loadcsv('輸出結果/第二三版比較.csv');imp=[r for r in comp if r['governance_exposure_reduction'] and float(r['governance_exposure_reduction'])>1e-6];imp.sort(key=lambda r:-float(r['governance_exposure_reduction']))
    txt(2,2,66,'治理資訊能改善部分替代採購配置\n但不會增加可補數量',88,True,leading=1.15,maxh=8,tag='title')
    txt(2,10.6,66,'組別：＿＿＿＿　作者：＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿',30,maxh=1.5,tag='authors')
    txt(2,12.3,66,'國立清華大學科技管理學院學士班　｜　管理與科技專題　｜　授課教師：郭孟倫 博士',28,maxh=1.6,tag='affiliation')
    line(2,14.2,68,14.2)
    heading(2,15.1,22,'1 研究背景')
    background='供應鏈風險管理需區分中斷來源與後果（Jüttner et al., 2003）；韌性策略也存在成本取捨（Tang, 2006）。然而，來源集中或治理分數，不能直接回答中斷後能補多少。本研究以台灣33項材料，整合供應數量、出口規模與治理資訊，分析可補數量與採購配置。'
    txt(2,17.2,22,background,30,leading=1.24,maxh=11,tag='background')
    heading(2,29.1,22,'2 研究問題')
    questions='RQ1　加入出口限制與候選來源，供應缺口如何改變？\nRQ2　補貨量不變時，額外預算能否改善替代採購的治理暴露？'
    txt(2,31.3,22,questions,30,leading=1.25,maxh=7,tag='questions')
    heading(2,39.0,22,'3 研究方法')
    method='年度靜態情境分析：2017–2025年進口資料，以2025年為數量與價格基準，排除台灣復進口。資料含90份進口表、8份全球出口表，涵蓋9經濟體與37個HS6；治理採WGI六面向（關務署，無日期；UNSD，無日期；World Bank，2026）。'
    h=txt(2,41.2,22,method,28,leading=1.23,maxh=12,tag='method')
    yy=41.2+h+.7
    for i,st in enumerate(['最大化可補數量','計算同補貨量最低採購費','在預算內最小化治理暴露']):
        rect(2,yy,22,1.8,stroke='888888',tag='framework');txt(2.4,yy+.28,21.2,str(i+1)+'　'+st,28,True,tag='framework')
        if i<2:txt(11.5,yy+1.9,3,'↓',28,align='center',tag='framework')
        yy+=2.8
    definitions='治理權重 r＝1－WGI六面向平均／100。\n替代治理暴露＝Σ（替代公斤×r）／原總進口公斤；它不是斷供機率。'
    h=txt(2,yy+.1,22,definitions,28,leading=1.22,maxh=5.8,tag='definitions');yy+=h+.8
    settings='主情境：最大數量來源減供50%；歷史潛力實現30%、單位價值漲20%、出口轉供5%。M3採購預算上限為同補貨量最低費用的110%。'
    txt(2,yy,22,settings,28,leading=1.23,maxh=74-yy,tag='settings')
    heading(26,15.1,42,'4 研究結果')
    txt(26,17.3,42,'最多增加10%替代採購預算，4／33項材料\n可降低替代治理暴露；補貨量與M1相同。',36,True,leading=1.2,maxh=4,tag='lead')
    # Figure 1, entirely editable shapes and text.
    txt(26,21.3,42,'圖1｜缺口中位數：M3維持M1，M2屬候選探索',32,True,tag='figure_title')
    x0=28.0;y0=36.4;pw=36;ph=10.2
    for tick in [0,5,10,15,20,25]:
        yy=y0-ph*tick/25;line(x0,yy,x0+pw,yy,width=.35,color='D3D3D3',tag='chart1');txt(26,yy-.48,1.8,str(tick),24,align='right',tag='chart1')
    for i,(key,label,col) in enumerate([('historical','M0\n歷史渠道','656565'),('export_screen','M1\n出口限制','929292'),('export_expand','M2\n候選探索','C5C5C5'),('risk_budget','M3\n治理配置','505050')]):
        value=analysis['median_gaps'][key]*100;x=x0+2.0+i*9;bh=ph*value/25
        rect(x,y0-bh,5,bh,color=col,tag='chart1');txt(x-1,y0-bh-1.7,7,f'{value:.2f}%',34,True,align='center',tag='chart1');txt(x-1,y0+.45,7,label,28,align='center',leading=1.14,tag='chart1')
    txt(26,24,42,'剩餘缺口／原總進口量（%）',24,tag='chart1')
    txt(26,40.0,42,'M2缺口較小來自可行集合擴大，不代表來源已通過資格驗證。\n資料：本研究第三版四模式主情境，33材料分別計算。',24,leading=1.2,maxh=2.4,tag='source')
    # Figure 2: risk reduction, actual incremental spend (not the budget itself).
    txt(26,43.0,42,'圖2｜治理暴露下降伴隨額外採購費',32,True,tag='figure_title')
    txt(26,45.0,42,'降幅只涵蓋替代訂單；不等於整體供應風險下降。',28,tag='chart2')
    bx=39.3;bw=18;top=48.2
    txt(60.1,46.2,7.9,'新增支出\n百萬美元',24,align='right',leading=1.1,tag='chart2')
    for i,r in enumerate(imp):
        yy=top+i*2.75;val=float(r['governance_exposure_reduction'])*100;amount=float(r['additional_spend_usd'])/1e6
        name=r['material'].replace('石英反應管及支撐器','石英反應管\n及支撐器')
        txt(26,yy-.23,12.4,name,28,leading=1.1,maxh=2.4,tag='chart2');rect(bx,yy,bw*val/25,1.10,color='737373',tag='chart2');txt(bx+bw*val/25+.35,yy-.15,4.8,f'{val:.2f}%',28,True,tag='chart2');txt(61.5,yy-.15,6.5,f'{amount:.2f}',28,align='right',tag='chart2')
    for tick in [0,10,20,25]:
        xx=bx+bw*tick/25;line(xx,59.9,xx,60.2,width=.5,tag='chart2');txt(xx-1.2,60.4,3,str(tick),24,align='center',tag='chart2')
    txt(39.3,61.8,23,'替代治理暴露降幅（%）',24,tag='chart2')
    txt(26,63.2,42,'資料：本研究第三版M3與同情境M1比較；預算增幅10%。',24,tag='source')
    txt(26,65.5,42,'圖3｜缺價限制了可認定的最佳化範圍',32,True,tag='figure_title')
    for i,(number,label) in enumerate([(20,'完成預算內配置'),(12,'缺價，採M1配置'),(1,'沒有可補量')]):
        xx=26+i*14;txt(xx,68.0,13.4,str(number),76,True,align='center',tag='chart3');txt(xx,71.3,13.4,label,28,align='center',tag='chart3')
    txt(26,73.0,42,'資料：本研究第三版主情境，共33項；缺價不填為零。',24,tag='source')
    line(2,76.0,68,76.0)
    heading(2,76.8,66,'5 討論與結論')
    conclusions='• 對採購管理：先看能否補足，再比較多付多少費用能改善來源治理配置。\n• 本研究將「來源結構」與「中斷後可補量」分開；治理資訊改善配置，不會創造供應容量。\n• 限制：出口不是閒置產能，國別治理不是斷供機率；費用未含停產、庫存與交期。\n• 後續方向：以供應商資格、可交付量與到貨時間，檢驗年度情境的實務可行性。'
    txt(2,79.0,66,conclusions,30,leading=1.23,maxh=7,tag='conclusion')
    line(2,86.3,68,86.3)
    heading(2,86.6,54,'參考文獻 References')
    refs=[
      ('Jüttner, U., Peck, H., & Christopher, M. (2003). Supply chain risk management: Outlining an agenda for future research. International Journal of Logistics Research and Applications, 6(4), 197–210. https://doi.org/10.1080/13675560310001627016',AFONT),
      ('Tang, C. S. (2006). Robust strategies for mitigating supply chain disruptions. International Journal of Logistics: Research and Applications, 9(1), 33–45. https://doi.org/10.1080/13675560500405584',AFONT),
      ('World Bank. (2026). Worldwide Governance Indicators, 2026 update [Data set]. https://www.govindicators.org',AFONT),
      ('財政部關務署。（無日期）。海關進出口統計［資料集］。https://portal.sw.nat.gov.tw/APGA/GA30',FONT),
      ('United Nations Statistics Division. (n.d.). UN Comtrade [Data set]. https://comtradeplus.un.org/',AFONT)]
    yy=88.6
    for s,font in refs:yy+=txt(2,yy,54,s,24,font=font,leading=1.10,tag='reference')+.08
    statement='AI使用：ChatGPT／Codex協助程式、圖表與文字；以原始資料重算、數量與預算約束及跨工具對照查核。'
    txt(2,yy+.15,54,statement,24,leading=1.15,maxh=97.1-yy-.15,tag='AI')
    txt(59,87.2,9,'Contact\n聯絡資訊／QR',24,leading=1.25,tag='contact')
    return dict(summary=main,analysis=analysis,improved=imp,refs=refs,background=background,questions=questions,method=method,definitions=definitions,settings=settings,conclusions=conclusions,AI=statement)

def export_html_svg():
    svg=[f'<svg xmlns="http://www.w3.org/2000/svg" width="700mm" height="991mm" viewBox="0 0 {WIDTH} {HEIGHT}">'];elements=[]
    for n,e in enumerate(scene,1):
        if e['kind']=='text':
            anchor={'left':'start','right':'end','center':'middle'}[e['align']];x=e['x']+({'left':0,'right':e['w'],'center':e['w']/2}[e['align']]);weight='700' if e['bold'] else '400'
            svg.append(f'<text x="{x}" y="{e["y"]+e["size"]*.87}" fill="#202020" font-family="{e["font"]}" font-size="{e["size"]}" font-weight="{weight}" text-anchor="{anchor}">')
            for i,s in enumerate(e['lines']):svg.append(f'<tspan x="{x}" dy="{0 if i==0 else e["lh"]}">'+''.join('<tspan font-style="'+('italic' if flag else 'normal')+'">'+escape(t)+'</tspan>' for t,flag in segments(e,s))+'</tspan>')
            svg.append('</text>');content='<br>'.join(''.join(('<i>'+html.escape(t)+'</i>') if flag else html.escape(t) for t,flag in segments(e,s)) if s else '&nbsp;' for s in e['lines']);elements.append(f'<div class="text" data-tag="{e["tag"]}" data-size="{e["size"]}" style="left:{e["x"]}pt;top:{e["y"]}pt;width:{e["w"]}pt;height:{e["h"]}pt;font-family:\'{e["font"]}\';font-size:{e["size"]}pt;line-height:{e["lh"]}pt;font-weight:{weight};text-align:{e["align"]}">{content}</div>')
        elif e['kind']=='rect':
            fill='#'+e['color'] if e['color'] else 'none';stroke='#'+e['stroke'] if e['stroke'] else 'none';svg.append(f'<rect x="{e["x"]}" y="{e["y"]}" width="{e["w"]}" height="{e["h"]}" fill="{fill}" stroke="{stroke}" stroke-width=".6"/>');elements.append(f'<div style="position:absolute;left:{e["x"]}pt;top:{e["y"]}pt;width:{e["w"]}pt;height:{e["h"]}pt;'+(f'background:#{e["color"]};' if e['color'] else '')+(f'border:.6pt solid #{e["stroke"]};' if e['stroke'] else '')+'"></div>')
        else:
            svg.append(f'<line x1="{e["x"]}" y1="{e["y"]}" x2="{e["x"]+e["w"]}" y2="{e["y"]+e["h"]}" stroke="#{e["color"]}" stroke-width="{e["width"]}"/>');elements.append(f'<div style="position:absolute;left:{e["x"]}pt;top:{e["y"]}pt;width:{max(e["w"],.3)}pt;height:{max(e["h"],.3)}pt;background:#{e["color"]}"></div>')
    svg.append('</svg>');(OUT/(STEM+'.svg')).write_text(''.join(svg),encoding='utf-8')
    poster='<!doctype html><html lang="zh-Hant"><meta charset="utf-8"><title>70 × 99.1 cm｜研究海報</title><style>@page{size:700mm 991mm;margin:0}*{box-sizing:border-box}html,body{margin:0;padding:0;width:700mm;height:991mm;color:#202020;background:transparent}.poster{position:relative;width:700mm;height:991mm;overflow:hidden}.text{position:absolute;white-space:nowrap;font-kerning:normal}body{-webkit-print-color-adjust:exact;print-color-adjust:exact}</style><div class="poster">'+''.join(elements)+'</div></html>'
    (OUT/(STEM+'.html')).write_text(poster,encoding='utf-8')

def export_pptx():
    NS='http://schemas.openxmlformats.org';a='http://schemas.openxmlformats.org/drawingml/2006/main';p='http://schemas.openxmlformats.org/presentationml/2006/main';rel=NS+'/officeDocument/2006/relationships'
    shape=[]
    emu=lambda x:str(round(x*12700))
    for i,e in enumerate(scene,2):
        trans=f'<a:xfrm><a:off x="{emu(e["x"])}" y="{emu(e["y"])}"/><a:ext cx="{emu(max(e["w"],.3))}" cy="{emu(max(e["h"],.3))}"/></a:xfrm>'
        if e['kind']=='text':
            paragraphs=[]
            for s in e['lines']:
                runs=''.join(f'<a:r><a:rPr lang="zh-TW" sz="{round(e["size"]*100)}" b="{int(e["bold"])}" i="{int(flag)}" dirty="0"><a:solidFill><a:srgbClr val="202020"/></a:solidFill><a:latin typeface="{e["font"]}"/><a:ea typeface="{FONT}"/><a:cs typeface="Arial"/></a:rPr><a:t xml:space="preserve">{escape(t)}</a:t></a:r>' for t,flag in segments(e,s))
                paragraphs.append(f'<a:p><a:pPr algn="'+{'left':'l','right':'r','center':'ctr'}[e['align']]+f'"><a:lnSpc><a:spcPts val="{round(e["lh"]*100)}"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>{runs}<a:endParaRPr lang="zh-TW" sz="{round(e["size"]*100)}"/></a:p>')
            shape.append(f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{e["tag"]}_{i}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>{trans}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>'+''.join(paragraphs)+'</p:txBody></p:sp>')
        else:
            if e['kind']=='line':fill='<a:noFill/>';ln=f'<a:ln w="{emu(e["width"])}"><a:solidFill><a:srgbClr val="{e["color"]}"/></a:solidFill></a:ln>';geom='line'
            else:fill=f'<a:solidFill><a:srgbClr val="{e["color"]}"/></a:solidFill>' if e['color'] else '<a:noFill/>';ln=f'<a:ln w="7620"><a:solidFill><a:srgbClr val="{e["stroke"]}"/></a:solidFill></a:ln>' if e['stroke'] else '<a:ln><a:noFill/></a:ln>';geom='rect'
            shape.append(f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{e["tag"]}_{i}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{trans}<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{fill}{ln}</p:spPr></p:sp>')
    group='<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    rels=lambda rs:'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="'+NS+'/package/2006/relationships">'+''.join(f'<Relationship Id="{i}" Type="{rel}/{t}" Target="{target}"/>' for i,t,target in rs)+'</Relationships>'
    theme=f'''<a:theme xmlns:a="{a}" name="Academic monochrome"><a:themeElements><a:clrScheme name="Monochrome"><a:dk1><a:srgbClr val="202020"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="404040"/></a:dk2><a:lt2><a:srgbClr val="F2F2F2"/></a:lt2>'''+''.join(f'<a:accent{i}><a:srgbClr val="808080"/></a:accent{i}>' for i in range(1,7))+f'''<a:hlink><a:srgbClr val="404040"/></a:hlink><a:folHlink><a:srgbClr val="606060"/></a:folHlink></a:clrScheme><a:fontScheme name="Two fonts"><a:majorFont><a:latin typeface="Arial"/><a:ea typeface="{FONT}"/><a:cs typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/><a:ea typeface="{FONT}"/><a:cs typeface="Arial"/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst>'''+''.join('<a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>' for _ in range(3))+'''</a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>'''
    parts={
      '_rels/.rels':rels([('rId1','officeDocument','ppt/presentation.xml')]),
      'ppt/presentation.xml':f'<p:presentation xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{rel}"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="25200000" cy="35676000" type="custom"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
      'ppt/_rels/presentation.xml.rels':rels([('rId1','slideMaster','slideMasters/slideMaster1.xml'),('rId2','slide','slides/slide1.xml'),('rId3','theme','theme/theme1.xml')]),
      'ppt/slides/slide1.xml':f'<p:sld xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{rel}"><p:cSld><p:spTree>{group}'+''.join(shape)+'</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>',
      'ppt/slides/_rels/slide1.xml.rels':rels([('rId1','slideLayout','../slideLayouts/slideLayout1.xml')]),
      'ppt/slideLayouts/slideLayout1.xml':f'<p:sldLayout xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{rel}" type="blank" preserve="1"><p:cSld name="Blank"><p:spTree>{group}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>',
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels':rels([('rId1','slideMaster','../slideMasters/slideMaster1.xml')]),
      'ppt/slideMasters/slideMaster1.xml':f'<p:sldMaster xmlns:p="{p}" xmlns:a="{a}" xmlns:r="{rel}"><p:cSld><p:spTree>{group}</p:spTree></p:cSld><p:clrMap accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" bg1="lt1" bg2="lt2" folHlink="folHlink" hlink="hlink" tx1="dk1" tx2="dk2"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>',
      'ppt/slideMasters/_rels/slideMaster1.xml.rels':rels([('rId1','slideLayout','../slideLayouts/slideLayout1.xml'),('rId2','theme','../theme/theme1.xml')]),
      'ppt/theme/theme1.xml':theme}
    types={'presentation':'presentation','slideMasters/slideMaster1':'slideMaster','slideLayouts/slideLayout1':'slideLayout','slides/slide1':'slide','theme/theme1':'theme'}
    ct='<Types xmlns="'+NS+'/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    for name,t in types.items():ct+=f'<Override PartName="/ppt/{name}.xml" ContentType="application/vnd.openxmlformats-officedocument.'+('theme+xml' if t=='theme' else f'presentationml.{t}'+('.main+xml' if t=='presentation' else '+xml'))+'"/>'
    parts['[Content_Types].xml']=ct+'</Types>'
    with zipfile.ZipFile(OUT/(STEM+'.pptx'),'w',zipfile.ZIP_DEFLATED) as z:
        for name,content in parts.items():z.writestr(name,content)

def assets(content):
    os.environ['MPLCONFIGDIR']=str((OUT/'驗證/圖表快取').resolve());(OUT/'驗證/圖表快取').mkdir(exist_ok=True)
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.font_manager import fontManager
    fontManager.addfont(FONTFILE);plt.rcParams.update({'font.family':FONT,'font.size':25,'svg.fonttype':'none','pdf.fonttype':42,'axes.unicode_minus':False,'axes.spines.top':False,'axes.spines.right':False})
    vals=[content['analysis']['median_gaps'][k]*100 for k in ['historical','export_screen','export_expand','risk_budget']]
    fig,ax=plt.subplots(figsize=(16.54,7.6));ax.bar(range(4),vals,color=['.4','.57','.77','.3'],width=.55);ax.set_xticks(range(4),['M0\n歷史渠道','M1\n出口限制','M2\n候選探索','M3\n治理配置']);ax.set_ylim(0,25);ax.set_ylabel('剩餘缺口率（%）');ax.grid(axis='y',alpha=.18);ax.set_axisbelow(True)
    for i,v in enumerate(vals):ax.text(i,v+.5,f'{v:.2f}%',ha='center',fontsize=30,fontweight='bold')
    fig.tight_layout();save(fig,'圖1_四模式缺口中位數');plt.close(fig)
    imp=content['improved'][::-1];fig,ax=plt.subplots(figsize=(16.54,8.3));v=[100*float(r['governance_exposure_reduction']) for r in imp];ax.barh(range(4),v,color='.46');ax.set_yticks(range(4),[r['material'] for r in imp]);ax.set_xlim(0,37);ax.set_xticks([0,10,20,25]);ax.set_xlabel('替代治理暴露降幅（%）');ax.grid(axis='x',alpha=.18);ax.set_axisbelow(True)
    ax.axvline(28.7,color='.75',linewidth=.7);ax.text(33.3,4.0,'新增支出\n百萬美元',ha='center',va='center',fontsize=22);ax.set_ylim(-.7,4.5)
    for i,(vv,r) in enumerate(zip(v,imp)):
        ax.text(vv+.3,i,f'{vv:.2f}%',va='center',fontsize=25);ax.text(33.3,i,f"{float(r['additional_spend_usd'])/1e6:.2f}",ha='center',va='center',fontsize=25)
    fig.tight_layout();save(fig,'圖2_替代治理暴露降幅');plt.close(fig)
    fig,ax=plt.subplots(figsize=(16.54,4.1));ax.axis('off')
    for i,(n,label) in enumerate([(20,'完成預算內配置'),(12,'缺價，採M1配置'),(1,'沒有可補量')]):ax.text((i+.5)/3,.62,str(n),ha='center',va='center',fontsize=76,weight='bold',transform=ax.transAxes,color='.15');ax.text((i+.5)/3,.17,label,ha='center',fontsize=27,transform=ax.transAxes,color='.15')
    fig.tight_layout();save(fig,'圖3_最佳化可用範圍');plt.close(fig)
    framework=[e for e in scene if e['tag']=='framework'];bounds=(2*CM,min(e['y'] for e in framework),22*CM,max(e['y']+e['h'] for e in framework)-min(e['y'] for e in framework))
    # Framework asset is exported from the same editable SVG primitives.
    full=(OUT/(STEM+'.svg')).read_text(encoding='utf-8');start=full.index('>')+1
    (OUT/'圖表/圖4_配置流程.svg').write_text(f'<svg xmlns="http://www.w3.org/2000/svg" width="220mm" height="90mm" viewBox="{bounds[0]-5} {bounds[1]-5} {bounds[2]+10} {bounds[3]+10}">'+full[start:],encoding='utf-8')
    rows=[dict(material=r['material'],exposure_reduction_pct=100*float(r['governance_exposure_reduction']),additional_spend_usd=float(r['additional_spend_usd'])) for r in content['improved']]
    with (OUT/'圖表/圖2_資料.csv').open('w',encoding='utf-8-sig',newline='') as f:w=csv.DictWriter(f,rows[0]);w.writeheader();w.writerows(rows)

def save(fig,name):
    for ext in ['png','svg','pdf']:fig.savefig(OUT/'圖表'/f'{name}.{ext}',dpi=300,transparent=True,bbox_inches='tight')

def main():
    scene.clear();content=render_scene();export_html_svg();export_pptx();assets(content)
    text='\n'.join('\n'.join(e['lines']) for e in scene if e['kind']=='text');(OUT/'海報文字稿.txt').write_text(text,encoding='utf-8')
    checks={'size_cm':[70,99.1],'slides':1,'min_text_pt':min(e['size'] for e in scene if e['kind']=='text'),'title_pt':88,'headings_pt':46,'chinese_characters':len(re.findall('[\u4e00-\u9fff]',text)),'safe_margin_cm':2,'contact_and_qr':'blank as requested','author_and_group':'editable blank fields','source_result_files':['輸出結果/結果摘要.json','輸出結果/完整分析摘要.json','輸出結果/第二三版比較.csv']}
    (OUT/'驗證/版面規格.json').write_text(json.dumps(checks,ensure_ascii=False,indent=2),encoding='utf-8');(OUT/'製作程式/版面物件.json').write_text(json.dumps(scene,ensure_ascii=False,indent=2),encoding='utf-8');print(json.dumps(checks,ensure_ascii=False),flush=True)

if __name__=='__main__':sys.stdout.reconfigure(encoding='utf-8');main()
