"""신스틸(162300) 종가 기록 + 기간별 평균 계산 핵심 로직.

- KRX OPEN API(인증키가 있을 때) 또는 야후 파이낸스(162300.KQ)에서 정규장 공식 종가를 가져옵니다.
  (네이버 시세는 2026-09-14 KRX 애프터마켓 도입 이후 오후 8시 마지막 체결가를 보여줘서
   공식 종가와 다를 수 있으므로 쓰지 않습니다.)
- 오늘 이전(=장이 끝나 확정된) 날짜의 종가만 CSV에 추가합니다.
- 1주/2주/1개월/2개월/6개월 평균을 '거래일 기준' 또는 '달력 기준'으로 계산합니다.
"""
from __future__ import annotations

import re
from datetime import date, datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import requests

TICKER = "162300"
NAME = "신스틸"
KST = ZoneInfo("Asia/Seoul")
DATA_FILE = Path(__file__).with_name("shinsteel_close.csv")

# 기간명: (거래일 수, 달력일 수)
WINDOWS = {
    "1주": (5, 7),
    "2주": (10, 14),
    "1개월": (20, 30),
    "2개월": (40, 60),
    "6개월": (120, 180),
}


def today_kst() -> date:
    return datetime.now(KST).date()


def fetch_daily_closes(ticker: str = TICKER, count: int = 200) -> pd.DataFrame:
    """종가 가져오기: 야후 파이낸스 = KRX 정규장(15:30) 공식 종가.

    네이버는 애프터마켓(16~20시) 마지막 체결가를 종가 자리에 보여주므로 대체 출처로도 쓰지 않는다.
    """
    return fetch_from_yahoo(ticker)


def fetch_from_yahoo(ticker: str = TICKER) -> pd.DataFrame:
    """야후 파이낸스에서 최근 1년 종가 (코스닥 종목은 '.KQ')."""
    import yfinance as yf

    hist = yf.Ticker(f"{ticker}.KQ").history(period="1y", auto_adjust=False)
    if hist.empty:
        raise RuntimeError("야후 파이낸스 데이터 없음")
    return pd.DataFrame({
        "date": [d.date() for d in hist.index],
        "close": hist["Close"].round().astype(int).to_numpy(),
        "volume": hist["Volume"].astype("int64").to_numpy(),
    })


def fetch_from_naver(ticker: str = TICKER, count: int = 200) -> pd.DataFrame:
    """(사용 안 함) 네이버 차트 데이터. 2026-09-14 이후 '종가'가 애프터마켓 마지막 체결가라 공식 종가와 다름."""
    resp = requests.get(
        "https://fchart.stock.naver.com/sise.nhn",
        params={"symbol": ticker, "timeframe": "day", "count": count, "requestType": 0},
        headers={"User-Agent": "Mozilla/5.0"},
        timeout=10,
    )
    resp.raise_for_status()
    # 각 행: data="YYYYMMDD|시가|고가|저가|종가|거래량"
    rows = []
    for raw in re.findall(r'data="([^"]+)"', resp.text):
        parts = raw.split("|")
        if len(parts) < 6:
            continue
        rows.append({
            "date": datetime.strptime(parts[0], "%Y%m%d").date(),
            "close": int(float(parts[4])),
            "volume": int(float(parts[5])),
        })
    if not rows:
        raise RuntimeError("종가 데이터를 받지 못했습니다. 종목코드나 네트워크를 확인하세요.")
    return pd.DataFrame(rows)


def load_log(path: Path = DATA_FILE) -> pd.DataFrame:
    if not path.exists():
        return pd.DataFrame(columns=["date", "close", "volume", "recorded_at", "source"]).astype({"source": str})
    df = pd.read_csv(path, dtype={"close": "int64"})
    df["date"] = pd.to_datetime(df["date"]).dt.date
    if "volume" not in df.columns:  # 거래량 추가 전에 만든 기록 파일
        df["volume"] = pd.NA
    if "source" not in df.columns:  # 출처 기록 전에 만든 기록 파일
        df["source"] = ""
    df["source"] = df["source"].fillna("").astype(str)
    df["volume"] = df["volume"].astype("Int64")
    return df.sort_values("date").reset_index(drop=True)


def save_log(df: pd.DataFrame, path: Path = DATA_FILE) -> None:
    # utf-8-sig: 엑셀에서 열어도 한글이 깨지지 않음
    df.sort_values("date").to_csv(path, index=False, encoding="utf-8-sig")


KRX_DAILY_URL = "http://data-dbg.krx.co.kr/svc/apis/sto/ksq_bydd_trd"   # KRX OPEN API: 코스닥 일별매매정보


def get_krx_key() -> str | None:
    """KRX OPEN API 인증키: 환경변수 KRX_API_KEY 또는 Streamlit Secrets (코드·GitHub에는 저장하지 않음)."""
    import os
    key = os.environ.get("KRX_API_KEY")
    if key:
        return key.strip()
    try:
        import streamlit as st
        key = st.secrets.get("KRX_API_KEY")
        return key.strip() if key else None
    except Exception:
        return None


def fetch_from_krx(key: str, dates, ticker: str = TICKER) -> pd.DataFrame:
    """KRX OPEN API에서 날짜별 공식 종가·거래량. 하루에 한 번 호출(전종목) 후 이 종목만 골라낸다.

    휴장일이나 아직 공시 전인 날짜는 빈 결과라 건너뛴다.
    """
    from concurrent.futures import ThreadPoolExecutor

    session = requests.Session()
    session.headers.update({"AUTH_KEY": key})

    def one(d):
        r = session.get(KRX_DAILY_URL, params={"basDd": d.strftime("%Y%m%d")}, timeout=15)
        if r.status_code != 200:
            raise RuntimeError(f"HTTP {r.status_code} {r.text[:120]}")
        rows = r.json().get("OutBlock_1") or []
        for x in rows:
            code = str(x.get("ISU_CD", ""))
            # ISU_CD가 단축코드(162300)·A162300·표준코드(KR7162300004) 어느 형식이어도 찾도록
            if code.lstrip("A") == ticker or code[3:9] == ticker or x.get("ISU_SRT_CD") == ticker:
                num = lambda v: int(float(str(v).replace(",", "")))
                return {"date": d, "close": num(x["TDD_CLSPRC"]), "volume": num(x["ACC_TRDVOL"]),
                        "list_shares": num(x["LIST_SHRS"]) if x.get("LIST_SHRS") else None}
        return None

    out, errors = [], []
    with ThreadPoolExecutor(max_workers=8) as ex:
        futs = [ex.submit(one, d) for d in dates]
        for f in futs:
            try:
                res = f.result()
                if res:
                    out.append(res)
            except Exception as e:
                errors.append(str(e))
    if errors and not out:
        raise RuntimeError(errors[0])
    return pd.DataFrame(out, columns=["date", "close", "volume", "list_shares"])


def _krx_dates_needed(log: pd.DataFrame, today: date, days_back: int = 300):
    """KRX에서 받아올 날짜: 최근 약 200거래일 중 아직 KRX 값으로 기록되지 않은 평일."""
    done = set(log.loc[log["source"] == "KRX", "date"])
    cal = pd.bdate_range(today - timedelta(days=days_back), today - timedelta(days=1)).date
    return [d for d in cal if d not in done]


def update_log(path: Path = DATA_FILE, fetcher=None, today: date | None = None):
    """확정된 종가(오늘 이전 날짜)를 기록에 반영한다.

    출처 우선순위: KRX OPEN API(인증키가 있을 때) → 야후 파이낸스.
    - 처음 실행하면 최근 약 200거래일을 한꺼번에 채운다.
    - 이미 기록된 날짜라도 더 정확한 값(KRX 공식 값 등)이 오면 고친다. KRX 값은 야후 값으로 덮어쓰지 않는다.
    반환값: (전체 기록, 새로 추가된 행, 고친 기존 행 수, 안내 문구 또는 None)
    """
    today = today or today_kst()
    log = load_log(path)
    note = None
    if fetcher is not None:                      # 테스트용
        fetched, source = fetcher(), "TEST"
    else:
        fetched, source = None, None
        key = get_krx_key()
        if key:
            try:
                fetched, source = fetch_from_krx(key, _krx_dates_needed(log, today)), "KRX"
            except Exception as e:
                note = f"KRX OPEN API에 연결하지 못해 야후 값으로 표시합니다. ({e})"
        if fetched is None:
            fetched, source = fetch_from_yahoo(), "Yahoo"
    fetched = fetched[fetched["date"] < today]  # 당일 장중 가격은 제외

    # 이미 기록된 날짜: 값이 다르면 교체 (단, KRX 공식 값은 다른 출처로 덮어쓰지 않음)
    close_map = dict(zip(fetched["date"], fetched["close"]))
    vol_map = dict(zip(fetched["date"], fetched["volume"]))
    overlap = log["date"].isin(close_map.keys())
    if source != "KRX":
        overlap &= log["source"] != "KRX"
    new_close = log.loc[overlap, "date"].map(close_map)
    new_vol = log.loc[overlap, "date"].map(vol_map)
    changed = (log.loc[overlap, "close"] != new_close) | (
        log.loc[overlap, "volume"].astype("Float64") != new_vol.astype("Float64")).fillna(True)
    fixed_idx = changed[changed].index
    if len(fixed_idx):
        log.loc[fixed_idx, "close"] = new_close[fixed_idx].astype("int64")
        log.loc[fixed_idx, "volume"] = new_vol[fixed_idx].astype("Int64")
    relabel = overlap & (log["source"] != source)   # 값은 같아도 출처 표시는 갱신
    log.loc[relabel, "source"] = source

    known = set(log["date"])
    new_rows = fetched[~fetched["date"].isin(known)][["date", "close", "volume"]].copy()
    if not new_rows.empty:
        new_rows["recorded_at"] = datetime.now(KST).strftime("%Y-%m-%d %H:%M")
        new_rows["source"] = source
        log = pd.concat([log, new_rows], ignore_index=True)
    if len(fixed_idx) or relabel.any() or not new_rows.empty:
        log["volume"] = log["volume"].astype("Int64")
        save_log(log, path)
    return log.sort_values("date").reset_index(drop=True), new_rows, len(fixed_idx), note


def compute_averages(log: pd.DataFrame, basis: str = "거래일") -> pd.DataFrame:
    """최신 기록일 기준 기간별 평균 종가, 거래량 가중평균, 평균 거래량.

    거래량 가중평균 = Σ(종가×거래량) ÷ Σ거래량

    basis="거래일": 1주=5, 2주=10, 1개월=20, 2개월=40, 6개월=120 거래일
    basis="달력":   1주=7, 2주=14, 1개월=30, 2개월=60, 6개월=180 일 안의 거래일
    """
    if log.empty:
        return pd.DataFrame()
    log = log.sort_values("date")
    last_date = log["date"].iloc[-1]
    out = []
    for label, (n_trading, n_days) in WINDOWS.items():
        if basis == "거래일":
            window = log.tail(n_trading)
            enough = len(window) >= n_trading
        else:
            start = last_date - timedelta(days=n_days - 1)
            window = log[log["date"] >= start]
            enough = log["date"].iloc[0] <= start
        out.append({
            "기간": label,
            "평균 종가": round(window["close"].mean(), 1),
            "거래량 가중평균": _vwap(window),
            "평균 거래량": round(float(window["volume"].astype("float64").mean()), 0),
            "포함 거래일": len(window),
            "시작일": window["date"].iloc[0],
            "종료일": window["date"].iloc[-1],
            "데이터 충분": "O" if enough else "부족",
        })
    return pd.DataFrame(out)


def _vwap(window: pd.DataFrame) -> float:
    w = window.dropna(subset=["volume"])
    vol = w["volume"].astype("float64")
    if vol.sum() == 0:
        return float("nan")
    return round(float((w["close"] * vol).sum() / vol.sum()), 1)


def moving_averages(log: pd.DataFrame) -> pd.DataFrame:
    """차트용: 날짜별 종가와 5/10/20/40/120일 이동평균."""
    df = log.sort_values("date").set_index("date")[["close"]].copy()
    for label, (n, _) in WINDOWS.items():
        df[f"{label} 평균"] = df["close"].rolling(n).mean()
    return df.rename(columns={"close": "종가"})


# ── 기준시가 산정 (엑셀 '기준시가 산정' 시트와 같은 계산) ─────────────
SHARES = 41_471_382        # 발행주식수
EOK = 100_000_000          # 억원
CB_PRICE = 1_968           # 3차 CB 주당 전환가액(원)
# 자본총계 (분기보고서 공시값). 새 분기 공시가 나오면 맨 아래에 한 줄 추가.
#   (분기 라벨, 자본총계(원), 분기말일)
EQUITY_BY_QUARTER = [
    ("26.2Q", 85_571_746_693, "2026-06-30"),
    ("26.3Q", 74_555_807_958, "2026-09-30"),
]


# ── 자본총계 자동 업데이트 (OpenDART, 연결재무제표) ─────────────────
DART_BASE = "https://opendart.fss.or.kr/api"
# 보고서 코드 → (분기 번호, 분기말 월-일)
DART_REPORTS = {"11013": (1, "03-31"), "11012": (2, "06-30"), "11014": (3, "09-30"), "11011": (4, "12-31")}


def get_dart_key() -> str | None:
    """OpenDART 인증키: 환경변수 DART_API_KEY 또는 Streamlit Secrets."""
    import os
    key = os.environ.get("DART_API_KEY")
    if key:
        return key.strip()
    try:
        import streamlit as st
        key = st.secrets.get("DART_API_KEY")
        return key.strip() if key else None
    except Exception:
        return None


def dart_corp_code(key: str, stock_code: str = TICKER) -> str:
    """종목코드(162300) → DART 고유번호(corp_code). 전체 목록(zip)에서 찾는다."""
    import io as _io
    import xml.etree.ElementTree as ET
    import zipfile
    r = requests.get(f"{DART_BASE}/corpCode.xml", params={"crtfc_key": key}, timeout=30)
    r.raise_for_status()
    try:
        z = zipfile.ZipFile(_io.BytesIO(r.content))
    except zipfile.BadZipFile:
        raise RuntimeError(f"DART 응답 오류: {r.text[:120]}")
    root = ET.fromstring(z.read(z.namelist()[0]))
    for item in root.iter("list"):
        if (item.findtext("stock_code") or "").strip() == stock_code:
            return item.findtext("corp_code").strip()
    raise RuntimeError(f"DART에서 종목코드 {stock_code}를 찾지 못했습니다.")


def fetch_equity_from_dart(key: str, today: date | None = None, years_back: int = 1):
    """최근 공시된 분기·반기·사업보고서의 연결 자본총계 목록 [(라벨, 자본총계, 분기말), ...] (오래된 순)."""
    today = today or today_kst()
    corp = dart_corp_code(key)
    found = []
    for year in range(today.year - years_back, today.year + 1):
        for code, (q, mmdd) in DART_REPORTS.items():
            q_end = f"{year}-{mmdd}"
            if pd.Timestamp(q_end).date() >= today:
                continue
            r = requests.get(f"{DART_BASE}/fnlttSinglAcnt.json", timeout=15, params={
                "crtfc_key": key, "corp_code": corp, "bsns_year": str(year), "reprt_code": code})
            data = r.json()
            if data.get("status") == "013":          # 해당 보고서 아직 없음
                continue
            if data.get("status") != "000":
                raise RuntimeError(f"DART {data.get('status')}: {data.get('message')}")
            for row in data.get("list", []):
                if row.get("fs_div") == "CFS" and row.get("account_nm", "").replace(" ", "") == "자본총계":
                    amt = str(row.get("thstrm_amount", "")).replace(",", "").strip()
                    if amt.lstrip("-").isdigit():
                        found.append((f"{year % 100}.{q}Q", int(amt), q_end))
                    break
    found.sort(key=lambda x: x[2])
    return found


def load_equity(today: date | None = None):
    """BPS 계산에 쓸 분기별 자본총계. DART 키가 있으면 자동으로 최신 공시값, 없거나 실패하면 코드에 적힌 값.

    반환: (분기 목록, 출처 설명)
    """
    key = get_dart_key()
    if key:
        try:
            dart = fetch_equity_from_dart(key, today)
            if len(dart) >= 2:
                merged = {q_end: (label, eq, q_end) for label, eq, q_end in EQUITY_BY_QUARTER}
                merged.update({q_end: (label, eq, q_end) for label, eq, q_end in dart})
                return [merged[k] for k in sorted(merged)], f"OpenDART 연결재무제표 (최신 {dart[-1][0]})"
        except Exception as e:
            return EQUITY_BY_QUARTER, f"코드에 입력된 값 (DART 연결 실패: {e})"
    return EQUITY_BY_QUARTER, "코드에 입력된 값 (DART 인증키 미설정)"


def bps_info(equity=None):
    """엑셀 I8·I9와 같은 BPS: ROUNDDOWN(자본총계 ÷ 발행주식수, 1). (직전 분기, 최근 분기)"""
    import math
    out = []
    for label, equity_amt, q_end in (equity or EQUITY_BY_QUARTER)[-2:]:
        bps = math.floor(equity_amt / SHARES * 10) / 10
        out.append({"분기": label, "자본총계": equity_amt, "BPS": bps,
                    "분기말": pd.Timestamp(q_end).date()})
    return out


def basis_daily(log: pd.DataFrame, equity=None) -> pd.DataFrame:
    """일자별 기준시가 산정표 (최신일이 위).

    기준시가 = (그날 종가 + 최근 5거래일 거래량가중평균 + 최근 22거래일 거래량가중평균) ÷ 3
    """
    df = log.sort_values("date").reset_index(drop=True)[["date", "close", "volume"]].copy()
    c = df["close"].astype("float64")
    v = df["volume"].astype("float64")
    cv = c * v
    vwap5 = cv.rolling(5).sum() / v.rolling(5).sum()
    vwap22 = cv.rolling(22).sum() / v.rolling(22).sum()
    df["chg_pct"] = c.pct_change()
    df["vwap5"], df["vwap22"] = vwap5, vwap22
    df["basis"] = (c + vwap5 + vwap22) / 3
    df["mcap"] = c * SHARES / EOK
    df["mcap_chg"] = df["mcap"].diff()
    df["mcap_chg_pct"] = df["mcap_chg"] / df["mcap"].shift()
    df["basis_mcap"] = df["basis"] * SHARES / EOK
    df["basis_chg"] = df["basis"].diff()
    df["basis_chg_pct"] = df["basis_chg"] / df["basis"].shift()
    (prev_q, last_q) = bps_info(equity)
    df["bps"] = [last_q["BPS"] if d > last_q["분기말"] else prev_q["BPS"] for d in df["date"]]
    df["pbr"] = c / df["bps"]
    df["cb_diff_pct"] = (c - CB_PRICE) / CB_PRICE
    # 엑셀 P열 검산: 전환가 × (1 + 대비율) = 종가 → TRUE
    df["check"] = [abs(CB_PRICE * (1 + p) - x) < 1e-6 for p, x in zip(df["cb_diff_pct"], c)]
    df["trade_value"] = v * c / EOK
    return df.sort_values("date", ascending=False).reset_index(drop=True)
