"""임시 진단: 주요계정 API(fnlttSinglAcnt) 커버리지 확인"""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import dart_valuation as m
code = sys.argv[1]
d = m.Dart(os.environ["DART_API_KEY"])
corp, name = d.find_corp(code); print(name, corp)
for y in range(2015, 2024):
    try:
        rows = d._get("fnlttSinglAcnt.json", corp_code=corp, bsns_year=str(y), reprt_code="11011")
    except Exception as e:
        print(y, "ERR", e); continue
    print(f"{y} rows={len(rows)}")
    for r in rows:
        print(f"     {r.get('fs_div')} | {r.get('sj_div')} | {r.get('account_nm')} | {r.get('thstrm_amount')} | {r.get('frmtrm_amount')}")
