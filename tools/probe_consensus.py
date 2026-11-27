"""임시: 컨센서스 페이지 구조 확인용"""
import io, sys
import pandas as pd, requests
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0 Safari/537.36"}
code = sys.argv[1] if len(sys.argv) > 1 else "005930"
urls = {
 "fnguide": f"https://comp.fnguide.com/SVO2/ASP/SVD_Main.asp?pGB=1&gicode=A{code}&cID=&MenuYn=Y&ReportGB=&NewMenuID=101&stkGb=701",
}
pd.set_option("display.width", 250); pd.set_option("display.max_columns", 20)
for name, url in urls.items():
    r = requests.get(url, headers=UA, timeout=30)
    print("=====", name, r.status_code, len(r.text), r.encoding)
    r.encoding = r.apparent_encoding if not r.encoding or r.encoding.lower()=="iso-8859-1" else r.encoding
    try:
        tables = pd.read_html(io.StringIO(r.text))
    except Exception as e:
        print("read_html fail", e); print(r.text[:2000]); continue
    for i, t in enumerate(tables):
        txt = t.to_string()
        if "EPS" in txt or "ROE" in txt:
            print(f"--- table {i} shape={t.shape}")
            print("COLUMNS:", list(t.columns))
            print(t.to_string()[:4000])
