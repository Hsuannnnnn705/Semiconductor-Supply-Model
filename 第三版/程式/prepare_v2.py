"""Attach HS6 export context; never label world exports as free production capacity."""
from common import *
import prepare,collections,sqlite3

def asnum(r,k):return num(r.get(k))

def main():
    prepare.main()
    cfg=config();blob=json.loads((ROOT/'前處理/模型輸入.json').read_text(encoding='utf-8'))
    catalog=read_csv(ROOT/'資料庫/輸入/材料清單.csv');raw=read_csv(ROOT/'資料庫/輸入/月貿易資料.csv')
    exports=read_csv(ROOT/'資料庫/輸入/全球出口標準化.csv')
    cmap={r['country']:r['iso3'] for r in read_csv(ROOT/'資料庫/輸入/國別對照.csv')}
    inverse={v:k for k,v in cmap.items()}
    # Explicit labels keep country names consistent with the import data.
    inverse.update({'CHN':'中國大陸','USA':'美國','JPN':'日本','KOR':'南韓','DEU':'德國','BEL':'比利時','FRA':'法國','NLD':'荷蘭','SGP':'新加坡'})
    hs_by={m['material_id']:sorted({c[:6] for c in m['code_set'].split('|')}) for m in catalog}
    hs_members=collections.defaultdict(list)
    for mid,hss in hs_by.items():
        for hs in hss:hs_members[hs].append(mid)
    known=collections.defaultdict(float)
    for r in raw:
        if cmap.get(r['country'])=='TWN' and cfg['exclude_tw_reimports']:continue
        known[cmap.get(r['country'],r['country']),r['code'][:6],int(r['year'])]+=float(r['kg'])
    lookup=collections.defaultdict(list)
    for r in exports:lookup[r['reporterISO'],r['hs6'],int(r['year'])].append(r)
    reporters=sorted({r['reporterISO'] for r in exports})
    years=sorted(set(cfg['export_year_grid']+[cfg['export_year']]))
    context=[];crosswalk=[];candidates=[]
    for m in blob['materials']:
        mid=m['material_id'];hss=hs_by[mid]
        for hs in hss:crosswalk.append(dict(material_id=mid,material=m['material'],hs6=hs,ccc_codes=next(x['code_set'] for x in catalog if x['material_id']==mid),materials_sharing_hs6='|'.join(hs_members[hs]),shared_hs6=len(hs_members[hs])>1,scope='CCC narrower than HS6; product-grade compatibility unverified'))
        old=[dict(r,existing_positive_import=r['q']>0,iso3=cmap.get(r['country'],''),export_context={}) for r in blob['countries'] if r['material_id']==mid]
        present={r['iso3'] for r in old}
        for iso in reporters:
            if iso not in present:
                old.append(dict(material_id=mid,material=m['material'],stage=m['stage'],country=inverse[iso],iso3=iso,q=0.,p=None,share=0.,historical_max=0.,recent_max=0.,potential=0.,recent_potential=0.,history_years=0,history_start=blob['summary']['history_start'],history_end=blob['summary']['history_end'],eligible=False,existing_positive_import=False,qualification='no_positive_baseline_import_unverified_export_candidate',capacity_source='no_historical_extra_capacity',price_source='no_comparable_taiwan_import_price',price_flag='missing',export_context={}))
        for r in old:
            for year in years:
                for quality in ['strict','broad']:
                    E=0.;B=0.;value=0.;valid=True;reasons=[];estimated=0;fallback=0;provenance=[]
                    expected_class='H6' if year>=2022 else 'H5' if year>=2017 else 'H4'
                    for hs in hss:
                        rs=lookup.get((r['iso3'],hs,year),[])
                        compatible=[x for x in rs if x['classificationCode']==expected_class]
                        if len(compatible)!=1:
                            valid=False;reasons.append('reporter_not_in_files' if r['iso3'] not in reporters else 'missing_year_hs6_record' if not rs else 'classification_or_duplicate_mismatch');continue
                        x=compatible[0];mass=asnum(x,'strict_mass_kg' if quality=='strict' else 'broad_mass_kg')
                        if mass is None:
                            valid=False;reasons.append('no_reported_mass' if quality=='strict' else 'no_usable_mass');continue
                        b=known.get((r['iso3'],hs,year),0.)
                        if mass+max(.001,1e-9*mass)<b:
                            valid=False;reasons.append('export_smaller_than_known_taiwan_imports')
                        E+=mass;B+=b;value+=asnum(x,'primaryValue') or 0.
                        basis=x['strict_mass_basis'] if quality=='strict' else x['broad_mass_basis']
                        estimated+=int(quality=='broad' and str(x['broad_mass_estimated']).lower()=='true')
                        fallback+=int(basis!='netWgt')
                        provenance.append(f"{x['source_file']}:{x['source_row']}:{expected_class}:{hs}:{basis}")
                    out=dict(material_id=mid,material=m['material'],country=r['country'],iso3=r['iso3'],export_year=year,quality=quality,hs6='|'.join(hss),usable=valid,export_kg=E if valid else None,known_taiwan_hs6_import_kg=B if valid else None,residual_pool_kg=max(0.,E-B) if valid else None,export_unit_value_usd_kg=value/E if valid and E>0 and value>0 else None,estimated_mass_components=estimated,mass_fallback_components=fallback,shared_hs6=any(len(hs_members[h])>1 for h in hss),reason='usable_broad_hs6_proxy' if valid else '|'.join(sorted(set(reasons))),source_rows=';'.join(provenance),scope='World exports minus known TW covered CCC imports; residual is an upper-bound reference, not spare capacity')
                    out.update(matched_component_export_kg=E if provenance else None,matched_component_known_taiwan_kg=B if provenance else None,matched_components=len(provenance))
                    context.append(out);r['export_context'][f'{year}:{quality}']=out
            candidates.append(r)
    # User-supplied capacities/prices are separately labelled; blank template has no effect.
    override_file=ROOT/'設定/供應參數覆寫.csv'
    applied=0
    for o in read_csv(override_file) if override_file.exists() else []:
        if not o.get('material_id') or not o.get('country'):continue
        if cfg['exclude_tw_reimports'] and cmap.get(o['country'])=='TWN':raise ValueError('TWN reimports cannot be added as domestic extra capacity in this scope')
        r=next((x for x in candidates if x['material_id']==o['material_id'] and x['country']==o['country']),None)
        if r is None:
            template=next((x for x in candidates if x['material_id']==o['material_id']),None)
            if template is None:raise ValueError('Unknown override material '+o['material_id'])
            r=dict(template,country=o['country'],iso3=cmap.get(o['country'],''),q=0.,p=None,share=0.,potential=0.,recent_potential=0.,historical_max=0.,recent_max=0.,existing_positive_import=False,eligible=False,export_context={});candidates.append(r)
        if o.get('eligible','').strip():
            if o['eligible'] not in ['0','1']:raise ValueError('eligible must be 0 or 1')
            r['eligibility_override']=o['eligible']=='1'
        cap=num(o.get('extra_capacity_kg'));price=num(o.get('unit_cost_usd_per_kg'))
        if cap is not None:
            if cap<0:raise ValueError('Negative capacity override')
            r['capacity_override_kg']=cap
        if price is not None:
            if price<=0:raise ValueError('Nonpositive override price')
            r['p']=price;r['price_source']='user_override_not_independently_verified'
        r['evidence_note']=o.get('evidence_note','');r['evidence_url']=o.get('evidence_url','');applied+=1
    write_csv(ROOT/'前處理/HS6與材料對照.csv',crosswalk)
    write_csv(ROOT/'前處理/出口配對與品質.csv',context)
    candidate_csv=[{k:v for k,v in r.items() if k!='export_context'} for r in candidates]
    write_csv(ROOT/'前處理/候選來源清單.csv',candidate_csv,sorted({k for r in candidate_csv for k in r}))
    export_summary=json.loads((ROOT/'前處理/出口資料摘要.json').read_text(encoding='utf-8'))
    cs=[r for r in context if r['export_year']==cfg['export_year'] and r['quality']=='strict']
    existing={(r['material_id'],r['country']) for r in candidates if r['existing_positive_import']}
    mapping_summary=dict(context_rows=len(context),candidate_rows=len(candidates),existing_positive_country_rows=len(existing),primary_usable_existing=sum(r['usable'] and (r['material_id'],r['country']) in existing for r in cs),primary_new_export_candidates=sum(r['usable'] and r['residual_pool_kg']>0 and (r['material_id'],r['country']) not in existing for r in cs),primary_unusable_existing=sum(not r['usable'] and (r['material_id'],r['country']) in existing for r in cs),primary_inconsistent_rows=sum('export_smaller' in r['reason'] for r in cs),shared_hs6_materials=len({r['material_id'] for r in crosswalk if r['shared_hs6']}),export_summary=export_summary)
    mapping_summary['parameter_override_rows']=applied
    dump(ROOT/'前處理/出口配對摘要.json',mapping_summary)
    dump(ROOT/'前處理/第二版模型輸入.json',dict(config=cfg,summary=blob['summary'],export_summary=export_summary,mapping_summary=mapping_summary,materials=blob['materials'],countries=candidates))
    con=sqlite3.connect(ROOT/'資料庫/研究資料庫.sqlite')
    for name,rs in [('world_export_raw_normalized',exports),('export_context',context),('hs6_material_crosswalk',crosswalk)]:
        con.execute(f'DROP TABLE IF EXISTS {name}');columns=list(rs[0]);con.execute(f'CREATE TABLE {name} ('+','.join('"'+k+'"' for k in columns)+')');con.executemany(f'INSERT INTO {name} VALUES ('+','.join('?' for _ in columns)+')',[tuple(r.get(k) for k in columns) for r in rs])
    con.commit();con.close();print('Export matching:',json.dumps(mapping_summary,ensure_ascii=False))

if __name__=='__main__':main()
