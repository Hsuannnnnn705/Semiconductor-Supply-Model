"""Rebuild v3 offline from its bundled original Excel snapshots."""
from pathlib import Path
import sys,os,argparse,json,hashlib
ROOT=Path(__file__).resolve().parents[1]
runtime=ROOT.parent/'_初版建置環境'
if runtime.is_dir():sys.path.insert(0,str(runtime))
sys.stdout.reconfigure(encoding='utf-8')
os.environ.setdefault('MPLCONFIGDIR',str(ROOT/'驗證/圖表快取'))
(ROOT/'驗證/圖表快取').mkdir(parents=True,exist_ok=True)

def main():
    p=argparse.ArgumentParser();p.add_argument('--skip-ingest',action='store_true',help='reuse bundled standardized inputs');p.add_argument('--core-only',action='store_true');p.add_argument('--browser',action='store_true');p.add_argument('--artifacts-only',action='store_true',help='validate existing outputs and rebuild documents');args=p.parse_args()
    import ingest_v2,prepare_v2,prepare_risk,model_v3,full_analysis
    if not args.artifacts_only:
        if not args.skip_ingest:ingest_v2.main()
        prepare_v2.main();prepare_risk.main();model_v3.main();full_analysis.main()
    elif not (ROOT/'輸出結果/完整工具資料.json').exists():full_analysis.main()
    if args.core_only:return
    import validate_v3,build_final
    validate_v3.main();build_final.main()
    if args.browser:
        import validate_final_ui,release_v3
        validate_final_ui.main();release_v3.main()
    sources=[]
    for d in ['資料庫/原始進口Excel','資料庫/原始出口Excel','資料庫/外部資料','資料庫/組員成果','設定','程式']:
        for f in sorted((ROOT/d).rglob('*')):
            if f.is_file() and '__pycache__' not in f.parts:sources.append(dict(file=f.relative_to(ROOT).as_posix(),bytes=f.stat().st_size,sha256=hashlib.sha256(f.read_bytes()).hexdigest()))
    (ROOT/'資料庫/第三版來源與程式雜湊.json').write_text(json.dumps(sources,ensure_ascii=False,indent=2),encoding='utf-8')
    print('第三版完成：原始資料、治理配對、預算限制最佳化、查核、互動工具及研究架構圖。')

if __name__=='__main__':main()
