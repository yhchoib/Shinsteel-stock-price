"""신스틸(162300) 종가 기록 + 기간별 평균 계산 핵심 로직.

- 네이버 금융 차트 데이터에서 일별 종가를 가져옵니다.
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
    """종가 가져오기: 네이버 금융 우선, 실패하면 야후 파이낸스로 대체."""
    try:
        return fetch_from_naver(ticker, count)
    except Exception as naver_err:
        try:
            return fetch_from_yahoo(ticker)
        except Exception as yahoo_err:
            raise RuntimeError(f"네이버: {naver_err} / 야후: {yahoo_err}") from yahoo_err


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
    """네이버 금융에서 최근 count 거래일의 종가·거래량을 가져온다."""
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
        return pd.DataFrame(columns=["date", "close", "volume", "recorded_at"])
    df = pd.read_csv(path, dtype={"close": "int64"})
    df["date"] = pd.to_datetime(df["date"]).dt.date
    if "volume" not in df.columns:  # 거래량 추가 전에 만든 기록 파일
        df["volume"] = pd.NA
    df["volume"] = df["volume"].astype("Int64")
    return df.sort_values("date").reset_index(drop=True)


def save_log(df: pd.DataFrame, path: Path = DATA_FILE) -> None:
    # utf-8-sig: 엑셀에서 열어도 한글이 깨지지 않음
    df.sort_values("date").to_csv(path, index=False, encoding="utf-8-sig")


def update_log(path: Path = DATA_FILE, fetcher=fetch_daily_closes, today: date | None = None):
    """확정된 종가(오늘 이전 날짜) 중 아직 기록되지 않은 날짜를 추가한다.

    처음 실행하면 최근 약 200거래일을 한꺼번에 채워 넣으므로
    바로 6개월 평균까지 계산할 수 있다.
    반환값: (전체 기록 DataFrame, 이번에 새로 추가된 행 DataFrame)
    """
    today = today or today_kst()
    log = load_log(path)
    fetched = fetcher()
    fetched = fetched[fetched["date"] < today]  # 당일 장중 가격은 제외

    # 예전 기록에 거래량이 비어 있으면 받아온 데이터로 채움
    vol_map = dict(zip(fetched["date"], fetched["volume"]))
    missing = log["volume"].isna() & log["date"].isin(vol_map.keys())
    if missing.any():
        log.loc[missing, "volume"] = log.loc[missing, "date"].map(vol_map).astype("Int64")

    known = set(log["date"])
    new_rows = fetched[~fetched["date"].isin(known)].copy()
    if not new_rows.empty:
        new_rows["recorded_at"] = datetime.now(KST).strftime("%Y-%m-%d %H:%M")
        log = pd.concat([log, new_rows], ignore_index=True)
    if missing.any() or not new_rows.empty:
        log["volume"] = log["volume"].astype("Int64")
        save_log(log, path)
    return log.sort_values("date").reset_index(drop=True), new_rows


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
