"""Reparse imports and normalize Comtrade exports with source/quality provenance."""
from common import *
import collections,subprocess,sys,shutil,hashlib,sqlite3

def ingest_imports():
    # Stable IDs come from the prior catalog, not positions of newly added files.
    old=read_csv(ROOT/'資料庫/輸入/材料清單.csv');registry={r['code_set']:r['material_id'] for r in old}
    subprocess.run([sys.executable,str(ROOT/'程式/parse_import_xls.py')],check=True,stdout=subprocess.DEVNULL)
    parsed=ROOT/'資料庫/輸入/重新解析';catalog=read_csv(parsed/'material_manifest.csv')
    newid=max(int(r['material_id'][1:]) for r in old)+1;remap={}
    for r in catalog:
        identity=registry.get(r['code_set'])
        if identity is None:identity=f'M{newid:02d}';newid+=1
        remap[r['material_id']]=identity;r['material_id']=identity
    month=read_csv(parsed/'monthly_input.csv');year=read_csv(parsed/'yearly_input.csv')
    for r in month+year:r['material_id']=remap.get(r['material_id'],r['material_id'])
    previous=read_csv(ROOT/'資料庫/輸入/月貿易資料.csv')
    def key(r):return tuple(r[k] for k in ['material_id','year','month','country','code'])
    before={key(r):(float(r['kg']),float(r['usd_thousand'])) for r in previous};after={key(r):(float(r['kg']),float(r['usd_thousand'])) for r in month}
    comp=dict(old_rows=len(previous),new_rows=len(month),same_keys=sum(before[k]==after[k] for k in before.keys()&after.keys()),changed_keys=sum(before[k]!=after[k] for k in before.keys()&after.keys()),added_keys=len(after.keys()-before.keys()),removed_keys=len(before.keys()-after.keys()))
    write_csv(ROOT/'資料庫/輸入/月貿易資料.csv',month);write_csv(ROOT/'資料庫/輸入/年貿易資料.csv',year);write_csv(ROOT/'資料庫/輸入/材料清單.csv',catalog)
    by=collections.defaultdict(list)
    for r in month:by[r['material_id']].append(r)
    audit=[]
    for m in catalog:
        rs=by[m['material_id']];coverage={(int(r['year']),int(r['month'])) for r in rs};full=all((y,mm) in coverage for y in range(2017,2026) for mm in range(1,13));protected='28461000002' in m['code_set'].split('|')
        audit.append(dict(m,rows=len(rs),observed_months=len(coverage),zero_kg=sum(float(r['kg'])==0 for r in rs),zero_kg_positive_value=sum(float(r['kg'])==0 and float(r['usd_thousand'])>0 for r in rs),protected_series=protected,included_primary=full and not protected,exclusion_reason='protected_country_structure' if protected else 'incomplete_108_months' if not full else ''))
    write_csv(ROOT/'資料庫/輸入/原資料稽核.csv',audit)
    dump(ROOT/'驗證/進口重新解析比較.json',comp)
    return comp

def asbool(v):
    if isinstance(v,bool):return v
    if v in [0,1]:return bool(v)
    if v in [None,'']:return None
    return str(v).lower()=='true'

def positive(v):
    n=num(v)
    return n if n is not None and n>0 else None

def select_mass(r,include_estimated):
    """Only use mass units; never convert volume/chemical content to total kg."""
    candidates=[]
    if positive(r.get('netWgt')) is not None:
        candidates.append((float(r['netWgt']),'netWgt',asbool(r.get('isNetWgtEstimated'))))
    units={'kg':1.,'g':.001,'t':1000.,'ton':1000.}
    for prefix,flag in [('qty','isQtyEstimated'),('altQty','isAltQtyEstimated')]:
        unit=str(r.get(prefix+'UnitAbbr','')).strip()
        value=positive(r.get(prefix))
        if unit in units and value is not None:candidates.append((value*units[unit],prefix+':'+unit,asbool(r.get(flag))))
    # Prefer mass fields without estimation flags; this is not an independent measurement audit.
    for mass,basis,estimated in candidates:
        if estimated is False:return mass,basis,False
    if include_estimated:
        for mass,basis,estimated in candidates:
            if estimated is True:return mass,basis,True
    return None,'no_usable_mass',None

def ingest_exports():
    from openpyxl import load_workbook
    rows=[];duplicates=[];seen={};inventory=[]
    keyfields=['refYear','reporterISO','flowCode','partnerISO','partner2ISO','classificationCode','cmdCode','customsCode','motCode']
    for path in sorted((ROOT/'資料庫/原始出口Excel').glob('*.xlsx')):
        wb=load_workbook(path,read_only=True,data_only=True);n=0
        for ws in wb:
            records=ws.iter_rows(values_only=True);head=next(records)
            for number,values in enumerate(records,2):
                if not any(v is not None for v in values):continue
                r=dict(zip(head,values));r.update(source_file=path.name,source_sheet=ws.title,source_row=number);n+=1
                if r['freqCode']!='A' or r['flowCode']!='X' or r['partnerISO']!='W00' or int(r['aggrLevel'])!=6:raise ValueError('Unexpected export scope '+str(r))
                key=tuple(str(r.get(k,'')).strip() for k in keyfields)
                if key in seen:
                    if any(r.get(k)!=seen[key].get(k) for k in ['netWgt','qty','primaryValue']):raise ValueError('Conflicting export duplicate')
                    duplicates.append(dict(source_file=path.name,row=number,retained=seen[key]['source_file']));continue
                seen[key]=r
                strict,sbasis,sflag=select_mass(r,False);broad,bbasis,bflag=select_mass(r,True)
                r.update(year=int(r['refYear']),hs6=str(r['cmdCode']).zfill(6),strict_mass_kg=strict,strict_mass_basis=sbasis,broad_mass_kg=broad,broad_mass_basis=bbasis,broad_mass_estimated=bflag,export_unit_value_usd_kg=float(r['primaryValue'])/broad if broad and positive(r['primaryValue']) else None)
                rows.append(r)
        inventory.append(dict(file=path.name,rows=n,sha256=hashlib.sha256(path.read_bytes()).hexdigest(),bytes=path.stat().st_size));wb.close()
    write_csv(ROOT/'資料庫/輸入/全球出口標準化.csv',rows)
    write_csv(ROOT/'前處理/出口重複紀錄.csv',duplicates,['source_file','row','retained'])
    dump(ROOT/'資料庫/出口檔案清單.json',inventory)
    summary=dict(files=len(inventory),rows=len(rows),reporters=sorted({r['reporterISO'] for r in rows}),reporter_count=len({r['reporterISO'] for r in rows}),hs6_count=len({r['hs6'] for r in rows}),years=sorted({r['year'] for r in rows}),classifications=dict(collections.Counter(r['classificationCode'] for r in rows)),strict_usable_mass_rows=sum(r['strict_mass_kg'] is not None for r in rows),broad_usable_mass_rows=sum(r['broad_mass_kg'] is not None for r in rows),estimated_mass_used_rows=sum(r['broad_mass_estimated'] is True for r in rows),unusable_mass_rows=sum(r['broad_mass_kg'] is None for r in rows),strict_mass_fallback_rows=sum(r['strict_mass_basis']!='netWgt' and r['strict_mass_kg'] is not None for r in rows),net_weight_estimated_flags=sum(asbool(r['isNetWgtEstimated']) is True for r in rows),units=dict(collections.Counter(r['qtyUnitAbbr'] for r in rows)),duplicates=len(duplicates),partner='World',flow='Export',not_taiwan_exports=True)
    dump(ROOT/'前處理/出口資料摘要.json',summary);print('Exports:',json.dumps(summary,ensure_ascii=False));return rows

def main():
    a=ingest_imports();print('Import reparse:',json.dumps(a,ensure_ascii=False));ingest_exports()

if __name__=='__main__':main()
