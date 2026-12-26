"""Read original XLS by header names; retain provenance and export UTF-8 CSV for R.

Usage: python prepare_data.py [source_folder]
Only the output directory beside this script is written. Originals are read-only.
"""
from pathlib import Path
import csv
import hashlib
import json
import re
import sys
from collections import Counter, defaultdict

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE / 'vendor'))
import xlrd

SOURCE = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE.parent / '資料庫/原始進口Excel'
DATA = HERE.parent / '資料庫/輸入/重新解析'
DATA.mkdir(parents=True, exist_ok=True)


def write_csv(name, rows, fields=None):
    with (DATA / name).open('w', newline='', encoding='utf-8-sig') as f:
        w = csv.DictWriter(f, fieldnames=fields or list(rows[0]))
        w.writeheader()
        w.writerows(rows)


HEADERS = {'進出口別': 'flow', '日期': 'period', '國家': 'country',
           '貨品號列': 'code', '中文貨名': 'description', '英文貨名': 'english',
           '美元(千元)': 'usd_thousand', '重量(公斤)': 'kg'}
all_rows, inventory, skipped, excluded = [], [], [], []
for path in sorted(SOURCE.rglob('*.xls')):
    relative = path.relative_to(SOURCE)
    frequency = 'monthly' if relative.parts[0] == '月' else 'yearly'
    stage = {'中端': '晶圓製造', '前端': '上游原料', '後端': '封裝測試'}[relative.parts[1].split('_')[0]]
    book = xlrd.open_workbook(str(path))
    file_rows = []
    for sheet in book.sheets():
        header_row = next(i for i in range(min(10, sheet.nrows)) if '日期' in sheet.row_values(i))
        idx = {HEADERS[str(v).strip()]: j for j, v in enumerate(sheet.row_values(header_row)) if str(v).strip() in HEADERS}
        if set(idx) != set(HEADERS.values()):
            raise ValueError(f'Unrecognised headers: {relative} / {sheet.name}: {idx}')
        for n in range(header_row + 1, sheet.nrows):
            raw = sheet.row_values(n)
            row = {name: raw[j] for name, j in idx.items()}
            period = str(row['period']).strip()
            match = re.fullmatch(r'(\d+)年(?:(\d+)月)?', period)
            if not match:
                skipped.append(dict(source_file=str(relative), sheet=sheet.name, source_row=n+1, period=period, reason='non_date'))
                continue
            year = int(match[1])
            if year < 1911:
                year += 1911
            month = int(match[2]) if match[2] else 0
            if (frequency == 'monthly') != (month != 0) or not 0 <= month <= 12:
                raise ValueError(f'Wrong date frequency: {relative}: {period}')
            for col in ['kg', 'usd_thousand']:
                val = row[col]
                if not isinstance(val, (float, int)) or val < 0:
                    raise ValueError(f'Invalid {col}: {relative} row {n+1}: {val!r}')
            for col in ['flow', 'country', 'description', 'english']:
                row[col] = str(row[col]).strip()
            code = row['code']
            row['code'] = str(int(code)) if isinstance(code, (int, float)) else str(code).strip()
            if not row['country'] or not row['code'] or row['flow'] != '進口總值(含復進口)':
                raise ValueError(f'Unexpected key or trade flow: {relative} row {n+1}: {row}')
            row.update(year=year, month=month, stage=stage, frequency=frequency,
                       source_file=str(relative), source_row=n+1, sheet=sheet.name)
            reason = ''
            if any(c.isalpha() for c in row['code']):
                reason = 'supplementary_protected_product_do_not_sum'
            elif row['country'] == '資訊保護國別':
                reason = 'supplementary_protected_country_do_not_sum'
            elif '鈰之化合物' in path.name and row['code'] != '28461000002':
                reason = 'out_of_scope_code_in_cerium_file'
            if reason:
                row['exclusion_reason'] = reason
                excluded.append(row)
            else:
                file_rows.append(row)
    in_period = [r for r in file_rows if 2017 <= r['year'] <= 2025]
    codes = sorted({r['code'] for r in in_period})
    identity = '|'.join(codes)
    file_id = hashlib.sha256(str(relative).encode('utf-8')).hexdigest()[:12]
    for r in in_period:
        r['file_id'] = file_id
        r['code_set'] = identity
    inventory.append(dict(file_id=file_id, frequency=frequency, stage=stage, source_file=str(relative),
                          file_name=path.name, sha256=hashlib.sha256(path.read_bytes()).hexdigest(),
                          code_set=identity, descriptions=' | '.join(sorted({r['description'] for r in in_period})),
                          raw_rows=len(file_rows), rows=len(in_period),
                          first_year=min(r['year'] for r in file_rows), last_year=max(r['year'] for r in file_rows),
                          periods=len({(r['year'],r['month']) for r in in_period}),
                          zero_kg=sum(r['kg']==0 for r in in_period),
                          zero_kg_positive_value=sum(r['kg']==0 and r['usd_thousand']>0 for r in in_period),
                          codes=len(codes)))
    all_rows.extend(in_period)

# A monthly file defines a material basket. Identical baskets in different folders
# are not additional materials. Pair annual files by actual code sets, not names.
monthly_baskets = defaultdict(list)
annual_baskets = defaultdict(list)
for info in inventory:
    (monthly_baskets if info['frequency']=='monthly' else annual_baskets)[info['code_set']].append(info)

manifest = []
for number, (basket, files) in enumerate(sorted(monthly_baskets.items(), key=lambda x: x[1][0]['source_file']), 1):
    first = files[0]
    name = re.sub(r'_\d+$', '', first['file_name'].removesuffix('.xls'))
    name = re.sub(r'[（(]月[)）]$', '', name)
    aliases = {'1.2氯化氫':'氯化氫（1.2規格）','1.84硫酸':'硫酸（1.84規格）',
               '單經歷積體電路光罩':'積體電路光罩或網線',
               '其他供照相用化學製品（凡立水、膠、接著劑及類似品除外）；供照相用之未經混合產品，已作成劑量或零售包裝立即可用者':'廣義光化學製品',
               '單晶粒積體電路、混合積體電路、多晶粒積體電路、薄膜型積體電路、光積體電路之光罩或網線':'積體電路光罩或網線',
               '矽晶圓(3818001010,3818001011,3818001012,3818001013,3818001014,3818001015)月':'矽晶圓（多細項合計）',
               '陶瓷封裝(待查證85429090001)':'其他積體電路零件（原檔稱陶瓷封裝）'}
    name = aliases.get(name, name)
    material_id = f'M{number:02d}'
    matched = annual_baskets.get(basket, [])
    manifest.append(dict(material_id=material_id, material=name, stage=first['stage'], code_set=basket,
                         codes=first['codes'], monthly_files=len(files), yearly_files=len(matched),
                         source_file=first['source_file'], descriptions=first['descriptions']))
    for info in files + matched:
        info['material_id'] = material_id
        info['material'] = name

for info in inventory:
    if 'material_id' not in info:
        info['material_id'] = 'UNMATCHED'
        info['material'] = info['file_name']

lookup = {i['file_id']: i for i in inventory}
seen, duplicates, monthly, yearly = {}, [], [], []
for row in all_rows:
    info=lookup[row['file_id']]
    row.update(material_id=info['material_id'], material=info['material'])
    key = (row['frequency'], row['material_id'], row['year'], row['month'], row['country'], row['code'])
    if key in seen:
        prev=seen[key]
        equal = row['kg']==prev['kg'] and row['usd_thousand']==prev['usd_thousand']
        duplicates.append(dict(frequency=row['frequency'], material_id=row['material_id'], year=row['year'],
                               month=row['month'], country=row['country'], code=row['code'], equal=equal,
                               retained_file=prev['source_file'], duplicate_file=row['source_file']))
        if not equal:
            raise ValueError(f'Conflicting duplicate: {key}')
        continue
    seen[key]=row
    (monthly if row['frequency']=='monthly' else yearly).append(row)

for name, rows in [('monthly_input.csv',monthly),('yearly_input.csv',yearly),('file_inventory.csv',inventory),('material_manifest.csv',manifest)]:
    write_csv(name,rows)
write_csv('duplicate_records.csv',duplicates,['frequency','material_id','year','month','country','code','equal','retained_file','duplicate_file'])
write_csv('skipped_rows.csv',skipped,['source_file','sheet','source_row','period','reason'])
if excluded:
    write_csv('excluded_source_records.csv', excluded)
summary=dict(source=str(SOURCE), files=len(inventory), monthly_files=sum(i['frequency']=='monthly' for i in inventory),
             yearly_files=sum(i['frequency']=='yearly' for i in inventory), materials=len(manifest),
             stages=dict(Counter(m['stage'] for m in manifest)), monthly_rows=len(monthly), yearly_rows=len(yearly),
             duplicates=len(duplicates), excluded_source_records=len(excluded),
             excluded_reasons=dict(Counter(r['exclusion_reason'] for r in excluded)),
             unmatched=[i['source_file'] for i in inventory if i['material_id']=='UNMATCHED'])
(DATA/'import_summary.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(summary,ensure_ascii=False,indent=2))
for m in manifest:
    infos=[i for i in inventory if i['material_id']==m['material_id'] and i['frequency']=='monthly']
    print(m['material_id'],m['stage'],m['material'],m['code_set'],infos[0]['periods'],'months',m['yearly_files'],'annual files')
