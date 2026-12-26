"""Shared paths and UTF-8 CSV/JSON helpers. Python 3.11+ standard library."""
from pathlib import Path
import csv, json, math

ROOT = Path(__file__).resolve().parents[1]

def read_csv(path):
    with Path(path).open(encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))

def write_csv(path, rows, fields=None):
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    rows=list(rows)
    fields=fields or (list(rows[0]) if rows else [])
    with path.open('w',encoding='utf-8-sig',newline='') as f:
        w=csv.DictWriter(f,fields,extrasaction='ignore');w.writeheader();w.writerows(rows)

def dump(path, obj):
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(json.dumps(obj,ensure_ascii=False,indent=2,allow_nan=False),encoding='utf-8')

def config():
    return json.loads((ROOT/'設定/模型設定.json').read_text(encoding='utf-8'))

def num(x,default=None):
    if x is None or str(x).strip()=='':return default
    x=float(x)
    if not math.isfinite(x):raise ValueError('Nonfinite numeric input')
    return x

def pct(x):return '不適用' if x is None else f'{100*x:.2f}%'
def fmt(x,n=0):return '無法估計' if x is None else f'{x:,.{n}f}'
