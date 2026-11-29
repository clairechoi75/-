"""
종목코드를 입력받아 최근 10년 실적과 향후 3년 전망 EPS·BPS·ROE를 .xls 파일로 만든다.

데이터 출처
  - 실적(A)      : OpenDART API (사업보고서, 연결재무제표 우선·없으면 별도)
                   DART에 없는 연도는 다음 해 보고서의 전기값 → 네이버 증권 순으로 보완
  - 컨센서스(E)  : 네이버 증권 연간 재무 컨센서스(추정치)
  - 자체 추정(M) : 컨센서스가 없는 연도·항목을 과거 실적 기반 모델로 채움
                   ROE = 최근 5개 연도(실적+컨센서스) 평균 ROE
                   EPS = ROE × 전년 BPS,  BPS = 전년 BPS + EPS − DPS(평균 배당성향)

계산식
  EPS : 사업보고서 기본주당이익(보통주)
  BPS : 지배기업 소유주지분 ÷ (발행주식총수 − 자기주식수)  [보통주+우선주]
  ROE : 지배주주순이익 ÷ 평균 지배기업 소유주지분(기초·기말) × 100
  액면분할·무상증자: 다음 해 사업보고서의 '전기' 주당이익과 비교해 자동으로 환산

사용법
  pip install -r requirements.txt
  export DART_API_KEY=발급받은키
  python dart_valuation.py 005930
  python dart_valuation.py 000660 --years 10 --forecast 3 --out sk하이닉스.xls
"""

from __future__ import annotations

import argparse
import datetime as dt
import io
import os
import re
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field

import requests

DART = "https://opendart.fss.or.kr/api"
REPORT_ANNUAL = "11011"
CACHE_DIR = os.path.join(os.path.expanduser("~"), ".dart_valuation")
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                    "(KHTML, like Gecko) Chrome/130.0 Safari/537.36"}

EPS_IDS = {"ifrs-full_BasicEarningsLossPerShare", "ifrs_BasicEarningsLossPerShare"}
EQUITY_IDS = {"ifrs-full_EquityAttributableToOwnersOfParent", "ifrs_EquityAttributableToOwnersOfParent"}
NI_OWNER_IDS = {"ifrs-full_ProfitLossAttributableToOwnersOfParent",
                "ifrs_ProfitLossAttributableToOwnersOfParent"}
TOTAL_EQUITY_IDS = {"ifrs-full_Equity", "ifrs_Equity"}
NI_IDS = {"ifrs-full_ProfitLoss", "ifrs_ProfitLoss"}


class DartError(RuntimeError):
    pass


# ───────────────────────── 공통 유틸 ─────────────────────────
def num(value) -> float | None:
    if value is None:
        return None
    s = str(value).replace(",", "").replace("\xa0", "").strip()
    if s in ("", "-", "N/A", "nan", "NaN"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if neg else n


def _norm(s: str | None) -> str:
    return re.sub(r"\s+", "", s or "")


# ───────────────────────── OpenDART ─────────────────────────
class Dart:
    def __init__(self, api_key: str, sleep: float = 0.2):
        self.key = api_key
        self.sleep = sleep
        self.session = requests.Session()

    def _get(self, endpoint: str, **params) -> list[dict]:
        params["crtfc_key"] = self.key
        r = self.session.get(f"{DART}/{endpoint}", params=params, timeout=30)
        r.raise_for_status()
        data = r.json()
        time.sleep(self.sleep)
        status = data.get("status")
        if status == "013":
            return []
        if status != "000":
            raise DartError(f"[{status}] {data.get('message')} ({endpoint} {params.get('bsns_year', '')})")
        return data.get("list", [])

    def find_corp(self, stock_code: str) -> tuple[str, str]:
        """종목코드(6자리) → (DART 고유번호, 회사명). 고유번호 파일은 7일간 캐시"""
        cache = os.path.join(CACHE_DIR, "corpCode.zip")
        content = None
        if os.path.exists(cache) and time.time() - os.path.getmtime(cache) < 7 * 86400:
            with open(cache, "rb") as fh:
                content = fh.read()
        if not content:
            r = self.session.get(f"{DART}/corpCode.xml", params={"crtfc_key": self.key}, timeout=120)
            r.raise_for_status()
            if not r.content.startswith(b"PK"):
                raise DartError(f"고유번호 파일을 받지 못했습니다 (인증키 확인): {r.text[:200]}")
            content = r.content
            try:
                os.makedirs(CACHE_DIR, exist_ok=True)
                with open(cache, "wb") as fh:
                    fh.write(content)
            except OSError:
                pass
        with zipfile.ZipFile(io.BytesIO(content)) as z:
            root = ET.fromstring(z.read(z.namelist()[0]))
        for item in root.iter("list"):
            if (item.findtext("stock_code") or "").strip() == stock_code:
                return item.findtext("corp_code").strip(), item.findtext("corp_name").strip()
        raise DartError(f"종목코드 {stock_code} 에 해당하는 상장사를 찾지 못했습니다.")

    def financials(self, corp: str, year: int) -> tuple[list[dict], str]:
        for fs in ("CFS", "OFS"):
            rows = self._get("fnlttSinglAcntAll.json", corp_code=corp, bsns_year=str(year),
                             reprt_code=REPORT_ANNUAL, fs_div=fs)
            if rows:
                return rows, fs
        return [], ""

    def shares(self, corp: str, year: int) -> float | None:
        rows = self._get("stockTotqySttus.json", corp_code=corp, bsns_year=str(year),
                         reprt_code=REPORT_ANNUAL)
        by = {}
        for r in rows:
            issued = num(r.get("istc_totqy"))
            treasury = num(r.get("tlstk")) or 0.0
            out = num(r.get("distb_stock_co"))
            if out is None and issued is not None:
                out = issued - treasury
            by[_norm(r.get("se"))] = out
        if by.get("합계"):
            return by["합계"]
        total = sum(v for k, v in by.items() if v and k in ("보통주", "우선주"))
        return total or None

    def dps(self, corp: str, year: int) -> float | None:
        """보통주 주당 현금배당금(원)"""
        rows = self._get("alotMatter.json", corp_code=corp, bsns_year=str(year), reprt_code=REPORT_ANNUAL)
        for r in rows:
            if "주당현금배당금" in _norm(r.get("se")) and "보통" in (r.get("stock_knd") or "보통"):
                return num(r.get("thstrm"))
        return None


def _pick(rows, sj, ids, name_test, col="thstrm_amount"):
    cand = [r for r in rows if r.get("sj_div") in sj]
    for r in cand:
        if r.get("account_id") in ids and "우선주" not in (r.get("account_nm") or ""):
            v = num(r.get(col))
            if v is not None:
                return v
    for r in cand:
        if name_test(_norm(r.get("account_nm"))):
            v = num(r.get(col))
            if v is not None:
                return v
    return None


def parse_fin(rows: list[dict]) -> dict:
    IS = ("IS", "CIS")
    eps_t = lambda n: "기본주당" in n and "우선주" not in n
    eq_t = lambda n: "지배기업" in n and "소유주" in n and "지분" in n
    ni_t = lambda n: "지배기업" in n and "소유주" in n and ("순이익" in n or "순손익" in n)
    out = {}
    for key, col in (("cur", "thstrm_amount"), ("prev", "frmtrm_amount"), ("prev2", "bfefrmtrm_amount")):
        eq = _pick(rows, ("BS",), EQUITY_IDS, eq_t, col)
        if eq is None:  # 별도재무제표: 지배지분 구분 없음 → 자본총계
            eq = _pick(rows, ("BS",), TOTAL_EQUITY_IDS, lambda n: n == "자본총계", col)
        ni = _pick(rows, IS, NI_OWNER_IDS, ni_t, col)
        if ni is None:
            ni = _pick(rows, IS, NI_IDS, lambda n: n in ("당기순이익", "당기순이익(손실)", "연결당기순이익"), col)
        out[key] = {"eps": _pick(rows, IS, EPS_IDS, eps_t, col), "equity": eq, "ni": ni}
    return out


# ───────────────────────── 네이버 증권 (실적 보완 + 컨센서스) ─────────────────────────
NAVER_URL = "https://m.stock.naver.com/api/stock/{code}/finance/annual"
NAVER_FIELDS = {"eps": ("EPS",), "bps": ("BPS",), "roe": ("ROE",), "dps": ("주당배당금", "DPS"),
                "ni": ("지배주주순이익",)}


def fetch_naver(stock_code: str) -> tuple[dict[int, dict], dict[int, dict], str]:
    """네이버 증권 연간 재무 → (실적 {연도: 값}, 컨센서스 {연도: 값}, URL)
    값: eps·bps·dps(원), roe(%), ni(지배주주순이익, 원)"""
    url = NAVER_URL.format(code=stock_code)
    r = requests.get(url, headers=UA, timeout=30)
    r.raise_for_status()
    info = r.json().get("financeInfo") or {}
    rows = {_norm(row.get("title")): row.get("columns", {}) for row in info.get("rowList", [])}
    actual: dict[int, dict] = {}
    consensus: dict[int, dict] = {}
    for t in info.get("trTitleList", []):
        key = str(t.get("key", ""))
        if not key[:4].isdigit():
            continue
        vals = {}
        for field, titles in NAVER_FIELDS.items():
            cols = next((rows[x] for x in titles if x in rows), {})
            vals[field] = num((cols.get(key) or {}).get("value"))
        if vals["ni"] is not None:
            vals["ni"] *= 1e8  # 억원 → 원
        if any(v is not None for v in vals.values()):
            (consensus if t.get("isConsensus") == "Y" else actual)[int(key[:4])] = vals
    return actual, consensus, url


def fetch_consensus(stock_code: str) -> tuple[dict[int, dict], str]:
    """하위호환: 컨센서스만 반환"""
    _, consensus, url = fetch_naver(stock_code)
    return consensus, url


# ───────────────────────── 수집·계산 ─────────────────────────
@dataclass
class YearRow:
    year: int
    kind: str  # A(실적) / E(컨센서스) / M(자체추정)
    eps: float | None = None
    bps: float | None = None
    roe: float | None = None
    dps: float | None = None
    ni: float | None = None
    equity: float | None = None
    shares: float | None = None
    fs: str = ""
    notes: list[str] = field(default_factory=list)


def latest_annual_year(dart: Dart, corp: str) -> int:
    y = dt.date.today().year - 1
    for cand in (y, y - 1, y - 2):
        rows, _ = dart.financials(corp, cand)
        if rows:
            return cand
    raise DartError("최근 3년 내 사업보고서 재무제표를 찾지 못했습니다.")


def collect_actuals(dart: Dart, corp: str, end_year: int, n: int, log=print,
                    naver_actual: dict[int, dict] | None = None) -> list[YearRow]:
    """실적 수집. 연도별로 아래 순서대로 채운다.
      1) DART 해당 연도 사업보고서
      2) DART 다음 연도 사업보고서의 '전기' 값
      3) 네이버 증권 연간 실적
      4) 모두 없으면 'DART, NAVER에 데이터 없음'"""
    naver_actual = naver_actual or {}
    years = list(range(end_year - n + 1, end_year + 1))
    raw: dict[int, dict] = {}
    for y in years:
        log(f"  · {y} 사업보고서 조회")
        rows, fs = dart.financials(corp, y)
        raw[y] = {"fin": parse_fin(rows) if rows else None, "fs": fs}
    # 다음 해 보고서(마지막 연도 다음 해는 아직 없음)도 '전기' 값 확인용으로 사용
    for y in years:
        need_prev = raw[y]["fin"] is None and raw.get(y + 1, {}).get("fin")
        if raw[y]["fin"] or need_prev:
            raw[y]["shares"] = dart.shares(corp, y)
            raw[y]["dps"] = dart.dps(corp, y)

    # 액면분할·무상증자 환산계수: Y년 EPS(Y년 보고서) ÷ Y년 EPS(Y+1년 보고서의 전기값)
    step = {}
    for y in years[:-1]:
        a, b = raw[y]["fin"], raw.get(y + 1, {}).get("fin")
        e_cur = a and a["cur"]["eps"]
        e_restated = b and b["prev"]["eps"]
        ratio = 1.0
        if e_cur and e_restated and e_cur * e_restated > 0:
            r = e_cur / e_restated
            if r >= 1.5 or r <= 1 / 1.5:  # 실적 재작성이 아닌 주식수 변화로 판단
                ratio = r
        step[y] = ratio
    factor = {years[-1]: 1.0}
    for y in reversed(years[:-1]):
        factor[y] = factor[y + 1] * step[y]

    out = []
    for y in years:
        d = raw[y]
        row = YearRow(year=y, kind="A", fs={"CFS": "연결", "OFS": "별도"}.get(d["fs"], ""))
        k = factor[y]
        nxt = raw.get(y + 1, {})
        if d["fin"]:
            f = d["fin"]
            row.ni, row.equity = f["cur"]["ni"], f["cur"]["equity"]
            row.eps = f["cur"]["eps"] / k if f["cur"]["eps"] is not None else None
            prev_eq = f["prev"]["equity"]
            src = "DART"
        elif nxt.get("fin"):
            # 다음 해 보고서의 전기 값은 이미 다음 해 기준으로 환산돼 있음
            f, k_next = nxt["fin"], factor[y + 1]
            row.ni, row.equity = f["prev"]["ni"], f["prev"]["equity"]
            row.eps = f["prev"]["eps"] / k_next if f["prev"]["eps"] is not None else None
            prev_eq = f["prev2"]["equity"]
            row.fs = {"CFS": "연결", "OFS": "별도"}.get(nxt["fs"], "")
            src = "DART"
            row.notes.append(f"DART {y + 1} 사업보고서 전기값")
        else:
            prev_eq, src = None, ""

        if src:
            shares = d.get("shares")
            row.shares = shares * k if shares else None
            row.bps = row.equity / row.shares if row.equity and row.shares else None
            row.dps = d["dps"] / k if d.get("dps") is not None else None
            if row.ni is not None and row.equity:
                base = (row.equity + prev_eq) / 2 if prev_eq else row.equity
                row.roe = row.ni / base * 100
            if abs(k - 1) > 1e-9:
                row.notes.append(f"주식수 변동 환산(÷{k:,.4g})")

        # 비어 있는 항목은 네이버 증권 실적으로 보완
        nv = naver_actual.get(y, {})
        filled = []
        for field, label in (("eps", "EPS"), ("bps", "BPS"), ("roe", "ROE"), ("dps", "DPS"), ("ni", "순이익")):
            if getattr(row, field) is None and nv.get(field) is not None:
                setattr(row, field, nv[field])
                filled.append(label)
        if filled:
            row.notes.append(("네이버 금융: " + ", ".join(filled)) if src else "네이버 금융 데이터")
        if not src and not filled:
            row.notes.append("DART, NAVER에 데이터 없음")
        out.append(row)
    return out


def build_forecast(actuals: list[YearRow], consensus: dict[int, dict], n: int) -> tuple[list[YearRow], dict]:
    valid = [r for r in actuals if r.eps is not None and r.bps is not None]
    if not valid:
        return [], {}
    last = valid[-1]
    years = range(last.year + 1, last.year + n + 1)
    # 자체추정 가정: ROE = 최근 5개 연도(실적 + 컨센서스) 평균, 배당성향 = 최근 5년 실적 평균
    recent_roe = [r.roe for r in valid if r.roe is not None]
    recent_roe += [consensus[y]["roe"] for y in years if consensus.get(y, {}).get("roe") is not None]
    recent_roe = recent_roe[-5:]
    payouts = [r.dps / r.eps for r in valid[-5:] if r.dps is not None and r.eps and r.eps > 0]
    assume = {
        "roe": sum(recent_roe) / len(recent_roe) if recent_roe else 0.0,
        "payout": min(max(sum(payouts) / len(payouts), 0.0), 1.0) if payouts else 0.0,
        "roe_src": f"최근 {len(recent_roe)}개 연도(실적+컨센서스) 평균 ROE",
    }
    out, prev_bps = [], last.bps
    for y in years:
        c = consensus.get(y, {})
        row = YearRow(year=y, kind="E" if c else "M")
        filled = []
        row.eps = c.get("eps")
        if row.eps is None:
            row.eps = prev_bps * assume["roe"] / 100
            filled.append("EPS")
        row.dps = c.get("dps")
        if row.dps is None:
            row.dps = max(row.eps, 0) * assume["payout"]
            filled.append("DPS")
        row.bps = c.get("bps")
        if row.bps is None:
            row.bps = prev_bps + row.eps - row.dps
            filled.append("BPS")
        row.roe = c.get("roe")
        if row.roe is None:
            avg = (prev_bps + row.bps) / 2
            row.roe = row.eps / avg * 100 if avg else None
            filled.append("ROE")
        if c and filled:
            row.notes.append("자체추정 보완: " + ", ".join(filled))
        elif not c:
            row.notes.append("컨센서스 없음 → 자체추정")
        prev_bps = row.bps
        out.append(row)
    return out, assume


# ───────────────────────── .xls 출력 ─────────────────────────
KIND_LABEL = {"A": "실적", "E": "컨센서스", "M": "자체추정"}


def write_xls(path: str, stock_code: str, name: str, rows: list[YearRow], assume: dict,
              cons_url: str, cons_note: str) -> None:
    import xlwt

    wb = xlwt.Workbook(encoding="utf-8")
    font = "font: name 맑은 고딕, height 200;"
    title = xlwt.easyxf("font: name 맑은 고딕, height 280, bold on;")
    head = xlwt.easyxf(font + "font: bold on, colour white; pattern: pattern solid, fore_colour dark_blue;"
                       "align: horiz center, vert center; borders: left thin, right thin, top thin, bottom thin;")
    styles = {}
    for kind, colour in (("A", "white"), ("E", "light_yellow"), ("M", "light_turquoise")):
        base = font + f"pattern: pattern solid, fore_colour {colour}; borders: left thin, right thin, top thin, bottom thin;"
        styles[kind] = {
            "txt": xlwt.easyxf(base + "align: horiz center;"),
            "won": xlwt.easyxf(base, num_format_str="#,##0"),
            "pct": xlwt.easyxf(base, num_format_str="0.00"),
            "big": xlwt.easyxf(base, num_format_str="#,##0,,\"\""),  # 백만원
            "note": xlwt.easyxf(base + "align: horiz left;"),
        }

    ws = wb.add_sheet("EPS_BPS_ROE")
    ws.write(0, 0, f"{name} ({stock_code})  EPS · BPS · ROE", title)
    ws.write(1, 0, f"작성일 {dt.date.today():%Y-%m-%d}  |  실적: OpenDART 사업보고서  |  "
                   f"전망: 네이버 증권 컨센서스(E), 부족분 자체추정(M)", xlwt.easyxf(font))
    headers = ["연도", "구분", "EPS(원)", "BPS(원)", "ROE(%)", "DPS(원)",
               "지배주주순이익(백만원)", "지배지분(백만원)", "유통주식수(주)", "재무제표", "비고"]
    widths = [8, 10, 12, 12, 10, 10, 20, 18, 18, 9, 40]
    for c, (h, w) in enumerate(zip(headers, widths)):
        ws.write(3, c, h, head)
        ws.col(c).width = 256 * w

    def put(r, c, v, st):
        ws.write(r, c, "" if v is None else v, st)

    for i, row in enumerate(rows, start=4):
        s = styles[row.kind]
        label = f"{row.year}" + ("" if row.kind == "A" else "(E)")
        put(i, 0, label, s["txt"])
        put(i, 1, KIND_LABEL[row.kind], s["txt"])
        put(i, 2, None if row.eps is None else round(row.eps), s["won"])
        put(i, 3, None if row.bps is None else round(row.bps), s["won"])
        put(i, 4, None if row.roe is None else round(row.roe, 2), s["pct"])
        put(i, 5, None if row.dps is None else round(row.dps), s["won"])
        put(i, 6, row.ni, s["big"])
        put(i, 7, row.equity, s["big"])
        put(i, 8, None if row.shares is None else round(row.shares), s["won"])
        put(i, 9, row.fs, s["txt"])
        put(i, 10, " / ".join(row.notes), s["note"])

    ws2 = wb.add_sheet("계산방법_가정")
    lines = [
        ("항목", "내용"),
        ("EPS(실적)", "사업보고서 손익계산서 기본주당이익(보통주)"),
        ("BPS(실적)", "지배기업 소유주지분 ÷ (발행주식총수 − 자기주식수), 보통주+우선주 기준"),
        ("ROE(실적)", "지배주주순이익 ÷ 평균 지배기업 소유주지분(기초·기말) × 100"),
        ("주식수 변동", "액면분할·무상증자 등은 다음 해 보고서의 전기 EPS와 비교해 과거 주당 값을 자동 환산"),
        ("실적 보완 순서", "① DART 해당 연도 사업보고서 → ② DART 다음 연도 보고서의 전기값 → "
                      "③ 네이버 증권 연간 실적 → ④ 없으면 'DART, NAVER에 데이터 없음' (비고란에 출처 표시)"),
        ("네이버 값 주의", "네이버 증권 값은 네이버(FnGuide) 기준으로 계산된 값이라 DART 기준 계산과 조금 다를 수 있음"),
        ("컨센서스(E)", f"네이버 증권 연간 재무 컨센서스 ({cons_note})"),
        ("컨센서스 URL", cons_url),
        ("자체추정(M)", "EPS = ROE가정 × 전년 BPS, BPS = 전년 BPS + EPS − DPS, DPS = EPS × 평균 배당성향"),
        ("ROE 가정", f"{assume.get('roe_src', '')} = {assume.get('roe', 0):.2f}%"),
        ("배당성향 가정", f"최근 5년 평균 DPS/EPS = {assume.get('payout', 0) * 100:.1f}%"),
        ("주의", "전망치는 참고용이며 투자 판단의 근거로 사용할 수 없습니다."),
    ]
    ws2.col(0).width = 256 * 16
    ws2.col(1).width = 256 * 100
    for r, (a, b) in enumerate(lines):
        st = head if r == 0 else xlwt.easyxf(font + "borders: left thin, right thin, top thin, bottom thin;")
        ws2.write(r, 0, a, st)
        ws2.write(r, 1, b, st)
    wb.save(path)


# ───────────────────────── 실행 ─────────────────────────
def run(stock_code: str, api_key: str, years: int = 10, forecast_years: int = 3,
        end_year: int | None = None, out: str | None = None, out_dir: str = ".", log=print) -> str:
    """수집 → 계산 → .xls 저장. 저장한 파일 경로를 반환"""
    code = stock_code.strip().zfill(6)
    if not re.fullmatch(r"\d{6}", code):
        raise ValueError("종목코드는 6자리 숫자여야 합니다.")
    if not api_key:
        raise ValueError("DART API 인증키가 필요합니다.")

    dart = Dart(api_key.strip())
    log("[1/3] DART 고유번호 확인")
    corp, name = dart.find_corp(code)
    log(f"      {name} ({code})")
    log("[2/3] 네이버 증권 조회 (실적 보완 + 컨센서스)")
    try:
        naver_actual, consensus, cons_url = fetch_naver(code)
        cons_note = f"{len(consensus)}개 연도 수집" if consensus else "추정치 없음"
        log(f"      실적 {sorted(naver_actual) or '없음'} / 컨센서스 {sorted(consensus) or '없음'}")
    except Exception as e:  # 네이버 실패해도 DART + 자체추정으로 계속
        naver_actual, consensus, cons_url, cons_note = {}, {}, "", f"수집 실패: {e}"
        log(f"      {cons_note}")

    log("[3/3] DART 사업보고서 조회")
    end = end_year or latest_annual_year(dart, corp)
    actuals = collect_actuals(dart, corp, end, years, log=log, naver_actual=naver_actual)
    fc, assume = build_forecast(actuals, consensus, forecast_years)

    rows = actuals + fc
    path = out or os.path.join(out_dir, f"{code}_{re.sub(r'[^0-9A-Za-z가-힣]', '', name)}_EPS_BPS_ROE.xls")
    write_xls(path, code, name, rows, assume, cons_url, cons_note)

    log("결과")
    log(f"{'연도':>8} {'구분':<6} {'EPS':>10} {'BPS':>10} {'ROE(%)':>8}  비고")
    f = lambda v, d=0: "-" if v is None else f"{v:,.{d}f}"
    for r in rows:
        y = f"{r.year}" + ("" if r.kind == "A" else "(E)")
        log(f"{y:>8} {KIND_LABEL[r.kind]:<6} {f(r.eps):>10} {f(r.bps):>10} {f(r.roe, 2):>8}  "
            f"{' / '.join(r.notes)}")
    log(f"\n저장: {os.path.abspath(path)}")
    return path


def main() -> int:
    p = argparse.ArgumentParser(description="종목코드로 10년 실적 + 3년 전망 EPS/BPS/ROE를 .xls로 저장")
    p.add_argument("stock_code", help="6자리 종목코드 (예: 005930)")
    p.add_argument("--api-key", default=os.environ.get("DART_API_KEY"))
    p.add_argument("--years", type=int, default=10, help="실적 연수 (기본 10)")
    p.add_argument("--forecast", type=int, default=3, help="전망 연수 (기본 3)")
    p.add_argument("--end-year", type=int, help="마지막 실적 연도 (기본: 최근 사업보고서)")
    p.add_argument("--out", help="출력 파일 (.xls)")
    args = p.parse_args()
    try:
        run(args.stock_code, args.api_key, args.years, args.forecast, args.end_year, args.out)
    except (ValueError, DartError, requests.RequestException) as e:
        print(f"오류: {e}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
