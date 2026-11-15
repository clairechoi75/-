"""
DART(전자공시시스템) Open API로 삼성전자의 최근 10년치 EPS·BPS를 가져온다.

- EPS : 사업보고서 연결재무제표의 '기본주당이익'(보통주) 값을 그대로 사용
- BPS : 지배기업 소유주지분 ÷ 유통주식수(발행주식총수 - 자기주식수, 보통주+우선주)
        ※ DART 재무제표에는 BPS 항목이 없어 위 공식으로 계산한다.

사용법
    1) https://opendart.fss.or.kr 에서 API 인증키 발급
    2) export DART_API_KEY=발급받은키
    3) pip install requests
    4) python samsung_bps_eps.py                 # 최근 10개 사업연도
       python samsung_bps_eps.py --end-year 2024 --years 10 --out result.csv
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import os
import sys
import time

import requests

BASE_URL = "https://opendart.fss.or.kr/api"
SAMSUNG_CORP_CODE = "00126380"  # 삼성전자 DART 고유번호
REPORT_ANNUAL = "11011"          # 사업보고서

# 삼성전자는 2018-05 보통주·우선주 50:1 액면분할. 이전 연도 주당 값을 분할 후 기준으로 맞출 때 사용
SPLIT_YEAR = 2018
SPLIT_RATIO = 50

EPS_ACCOUNT_IDS = {"ifrs-full_BasicEarningsLossPerShare", "ifrs_BasicEarningsLossPerShare"}
EQUITY_ACCOUNT_IDS = {
    "ifrs-full_EquityAttributableToOwnersOfParent",
    "ifrs_EquityAttributableToOwnersOfParent",
}


class DartError(RuntimeError):
    pass


def _get(endpoint: str, params: dict) -> list[dict]:
    """DART API 호출. 데이터가 없으면(status 013) 빈 리스트를 반환."""
    resp = requests.get(f"{BASE_URL}/{endpoint}", params=params, timeout=30)
    resp.raise_for_status()
    data = resp.json()
    status = data.get("status")
    if status == "013":
        return []
    if status != "000":
        raise DartError(f"[{status}] {data.get('message')} ({endpoint}, {params.get('bsns_year')})")
    return data.get("list", [])


def _to_number(value: str | None) -> float | None:
    if value is None:
        return None
    s = str(value).replace(",", "").strip()
    if s in ("", "-"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    s = s.strip("()")
    try:
        n = float(s)
    except ValueError:
        return None
    return -n if neg else n


def fetch_financials(api_key: str, corp_code: str, year: int, fs_div: str = "CFS") -> list[dict]:
    """단일회사 전체 재무제표 (2015년 이후 사업연도 제공)."""
    return _get(
        "fnlttSinglAcntAll.json",
        {
            "crtfc_key": api_key,
            "corp_code": corp_code,
            "bsns_year": str(year),
            "reprt_code": REPORT_ANNUAL,
            "fs_div": fs_div,
        },
    )


def fetch_share_count(api_key: str, corp_code: str, year: int) -> dict:
    """주식의 총수 현황 → {'보통주': {...}, '우선주': {...}, '합계': {...}}"""
    rows = _get(
        "stockTotqySttus.json",
        {
            "crtfc_key": api_key,
            "corp_code": corp_code,
            "bsns_year": str(year),
            "reprt_code": REPORT_ANNUAL,
        },
    )
    result = {}
    for r in rows:
        se = (r.get("se") or "").replace(" ", "")
        result[se] = {
            "issued": _to_number(r.get("istc_totqy")),       # 발행주식총수
            "treasury": _to_number(r.get("tlstk")) or 0.0,   # 자기주식수
            "outstanding": _to_number(r.get("distb_stock_co")),  # 유통주식수
        }
    return result


def extract_eps(rows: list[dict]) -> float | None:
    """손익계산서(IS/CIS)의 기본주당이익(보통주)."""
    candidates = [r for r in rows if r.get("sj_div") in ("IS", "CIS")]
    # 1순위: 표준 계정 ID
    for r in candidates:
        if r.get("account_id") in EPS_ACCOUNT_IDS and "우선주" not in (r.get("account_nm") or ""):
            v = _to_number(r.get("thstrm_amount"))
            if v is not None:
                return v
    # 2순위: 계정명
    for r in candidates:
        name = (r.get("account_nm") or "").replace(" ", "")
        if "기본주당" in name and "우선주" not in name:
            v = _to_number(r.get("thstrm_amount"))
            if v is not None:
                return v
    return None


def extract_owner_equity(rows: list[dict]) -> float | None:
    """재무상태표의 지배기업 소유주지분."""
    bs = [r for r in rows if r.get("sj_div") == "BS"]
    for r in bs:
        if r.get("account_id") in EQUITY_ACCOUNT_IDS:
            v = _to_number(r.get("thstrm_amount"))
            if v is not None:
                return v
    for r in bs:
        name = (r.get("account_nm") or "").replace(" ", "")
        if "지배기업" in name and "소유주" in name and "지분" in name:
            v = _to_number(r.get("thstrm_amount"))
            if v is not None:
                return v
    return None


def outstanding_shares(shares: dict) -> float | None:
    """보통주+우선주 유통주식수(발행주식총수 - 자기주식수)."""
    total = shares.get("합계")
    if total:
        if total["outstanding"]:
            return total["outstanding"]
        if total["issued"]:
            return total["issued"] - total["treasury"]
    s = 0.0
    for kind in ("보통주", "우선주"):
        d = shares.get(kind)
        if d and d["issued"]:
            s += d["outstanding"] or (d["issued"] - d["treasury"])
    return s or None


def collect(api_key: str, corp_code: str, years: list[int], adjust_split: bool = True,
            sleep: float = 0.3) -> list[dict]:
    results = []
    for year in years:
        row = {"year": year, "eps": None, "bps": None, "owner_equity": None,
               "shares": None, "note": ""}
        try:
            fin = fetch_financials(api_key, corp_code, year)
            if not fin:
                row["note"] = "사업보고서 재무제표 없음"
                results.append(row)
                continue
            eps = extract_eps(fin)
            equity = extract_owner_equity(fin)
            time.sleep(sleep)
            shares = outstanding_shares(fetch_share_count(api_key, corp_code, year))

            bps = equity / shares if equity and shares else None
            if adjust_split and corp_code == SAMSUNG_CORP_CODE and year < SPLIT_YEAR:
                eps = eps / SPLIT_RATIO if eps is not None else None
                bps = bps / SPLIT_RATIO if bps is not None else None
                shares = shares * SPLIT_RATIO if shares else None
                row["note"] = f"액면분할({SPLIT_RATIO}:1) 반영 환산"

            row.update(eps=eps, bps=bps, owner_equity=equity, shares=shares)
        except (DartError, requests.RequestException) as e:
            row["note"] = f"오류: {e}"
        results.append(row)
        time.sleep(sleep)
    return results


def _fmt(v: float | None, digits: int = 0) -> str:
    return "-" if v is None else f"{v:,.{digits}f}"


def main() -> int:
    # 사업보고서는 이듬해 3월 말 제출 → 4월 이후면 직전 연도까지 조회 가능
    today = dt.date.today()
    default_end = today.year - 1 if today.month >= 4 else today.year - 2

    p = argparse.ArgumentParser(description="DART에서 삼성전자 EPS/BPS 10년치 조회")
    p.add_argument("--api-key", default=os.environ.get("DART_API_KEY"),
                   help="DART API 인증키 (기본: 환경변수 DART_API_KEY)")
    p.add_argument("--corp-code", default=SAMSUNG_CORP_CODE, help="DART 고유번호 (기본: 삼성전자)")
    p.add_argument("--end-year", type=int, default=default_end, help="마지막 사업연도")
    p.add_argument("--years", type=int, default=10, help="조회 연수")
    p.add_argument("--no-adjust-split", action="store_true",
                   help="2018년 액면분할 이전 값을 환산하지 않고 공시 원본 그대로 출력")
    p.add_argument("--out", default="samsung_bps_eps.csv", help="CSV 저장 경로")
    args = p.parse_args()

    if not args.api_key:
        print("DART API 키가 필요합니다. --api-key 또는 DART_API_KEY 환경변수를 설정하세요.",
              file=sys.stderr)
        return 1

    years = list(range(args.end_year - args.years + 1, args.end_year + 1))
    data = collect(args.api_key, args.corp_code, years, adjust_split=not args.no_adjust_split)

    print(f"{'연도':>6} {'EPS(원)':>12} {'BPS(원)':>12}  비고")
    for r in data:
        print(f"{r['year']:>6} {_fmt(r['eps']):>12} {_fmt(r['bps']):>12}  {r['note']}")

    with open(args.out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["사업연도", "EPS(원)", "BPS(원)", "지배기업소유주지분(원)", "유통주식수(주)", "비고"])
        for r in data:
            w.writerow([r["year"],
                        "" if r["eps"] is None else round(r["eps"]),
                        "" if r["bps"] is None else round(r["bps"]),
                        "" if r["owner_equity"] is None else int(r["owner_equity"]),
                        "" if r["shares"] is None else int(r["shares"]),
                        r["note"]])
    print(f"\nCSV 저장: {args.out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
