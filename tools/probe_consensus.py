"""임시: 컨센서스 페이지 구조 확인용"""
import io, re, sys
import pandas as pd, requests
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0 Safari/537.36",
      "Accept-Language": "ko-KR,ko;q=0.9"}
c = sys.argv[1] if len(sys.argv) > 1 else "005930"
urls = {
 "fng_root": "https://comp.fnguide.com/",
 "fng_main": f"https://comp.fnguide.com/SVO2/ASP/SVD_Main.asp?pGB=1&gicode=A{c}",
 "fng_cons": f"https://comp.fnguide.com/SVO2/ASP/SVD_Consensus.asp?pGB=1&gicode=A{c}",
 "wise_c1010001": f"https://navercomp.wisereport.co.kr/v2/company/c1010001.aspx?cmp_cd={c}",
 "wise_ajax_cF1001": f"https://navercomp.wisereport.co.kr/v2/company/ajax/cF1001.aspx?cmp_cd={c}&fin_typ=0&freq_typ=Y",
 "naver_main": f"https://finance.naver.com/item/main.naver?code={c}",
 "naver_m_api": f"https://m.stock.naver.com/api/stock/{c}/finance/annual",
 "hk_consensus": f"https://consensus.hankyung.com/analysis/list",
}
s = requests.Session(); s.headers.update(UA)
for name, url in urls.items():
    try:
        r = s.get(url, timeout=30, allow_redirects=True)
    except Exception as e:
        print("=====", name, "ERR", e); continue
    if r.encoding is None or r.encoding.lower() == "iso-8859-1":
        r.encoding = r.apparent_encoding
    t = re.search(r"<title>(.*?)</title>", r.text, re.S)
    print(f"===== {name} {r.status_code} len={len(r.text)} final={r.url} title={t.group(1).strip()[:60] if t else None}")
    if name == "naver_m_api":
        print(r.text[:3000]); continue
    if "fng_root" == name:
        links = sorted(set(re.findall(r'href="([^"]*(?:Main|Snapshot|SVD|Consensus)[^"]*)"', r.text)))[:30]
        print("links:", links); continue
    if "encparam" in r.text:
        m = re.search(r"encparam\s*[:=]\s*['\"]([^'\"]+)", r.text); print("encparam found", bool(m))
    try:
        tables = pd.read_html(io.StringIO(r.text), flavor="lxml")
    except Exception as e:
        print("  read_html:", str(e)[:100]); continue
    for i, tb in enumerate(tables):
        first = tb.iloc[:, 0].astype(str)
        hit = first[first.str.contains(r"EPS|BPS|ROE", regex=True)]
        if len(hit):
            print(f"  --- table {i} shape={tb.shape}")
            print("  COLUMNS:", [str(x) for x in tb.columns][:16])
            print(tb.loc[hit.index].to_string(max_colwidth=14)[:1500])
