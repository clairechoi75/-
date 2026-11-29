"""임시 진단: 연도별 DART 응답 확인"""
import os, sys, time
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import dart_valuation as m
code = sys.argv[1]
d = m.Dart(os.environ["DART_API_KEY"])
corp, name = d.find_corp(code); print(name, corp)
for y in range(2015, 2026):
    for fs in ("CFS", "OFS"):
        try:
            rows = d._get("fnlttSinglAcntAll.json", corp_code=corp, bsns_year=str(y), reprt_code="11011", fs_div=fs)
        except Exception as e:
            print(y, fs, "ERR", e); continue
        print(f"{y} {fs} rows={len(rows)} sj={sorted(set(r.get('sj_div') for r in rows))}")
        if rows:
            for r in rows:
                n = m._norm(r.get("account_nm"))
                if any(k in n for k in ("주당", "지배기업", "자본총계", "당기순이익")) or r.get("account_id") in (m.EPS_IDS | m.EQUITY_IDS | m.NI_OWNER_IDS):
                    print(f"     {r.get('sj_div')} | {r.get('account_id')} | {r.get('account_nm')} | {r.get('thstrm_amount')}")
            print("     parsed:", m.parse_fin(rows)["cur"])
            break
    try:
        print(f"     shares={d.shares(corp, y)} dps={d.dps(corp, y)}")
    except Exception as e:
        print("     shares/dps ERR", e)
