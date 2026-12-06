"""신스틸 종가 기록·평균 대시보드 (Streamlit)

실행:  streamlit run app.py
"""
import pandas as pd
import streamlit as st

from close_tracker import (
    DATA_FILE, NAME, TICKER, compute_averages, load_log, moving_averages, today_kst, update_log,
)

st.set_page_config(page_title=f"{NAME} 종가 트래커", page_icon="📈", layout="wide")
st.title(f"📈 {NAME} ({TICKER}) 종가 기록 · 기간별 평균")


@st.cache_data(ttl=60 * 60, show_spinner="종가를 가져오는 중...")
def auto_update(day_key: str):
    """앱을 열면 하루 한 번 자동으로 기록을 갱신 (day_key가 바뀌면 다시 실행)."""
    log, new_rows = update_log()
    return len(new_rows)


# ── 사이드바 ──────────────────────────────────────────
with st.sidebar:
    st.header("설정")
    basis = st.radio(
        "평균 계산 기준",
        ["거래일", "달력"],
        help="거래일: 1주=5, 2주=10, 1개월=20, 3개월=60 거래일\n\n"
             "달력: 1주=7일, 2주=14일, 1개월=30일, 3개월=90일 안의 거래일",
    )
    if st.button("🔄 지금 업데이트", width="stretch"):
        auto_update.clear()
    st.caption(f"기록 파일: `{DATA_FILE.name}`")

# ── 기록 갱신 ─────────────────────────────────────────
try:
    added = auto_update(str(today_kst()))
    if added:
        st.success(f"새 종가 {added}건을 기록했습니다.")
except Exception as e:  # 네트워크 오류 등
    st.warning(f"종가를 가져오지 못했습니다. 저장된 기록만 보여드릴게요. ({e})")

log = load_log()
if log.empty:
    st.info("아직 기록이 없습니다. 인터넷 연결을 확인한 뒤 '지금 업데이트'를 눌러 주세요.")
    st.stop()

last = log.iloc[-1]
prev = log.iloc[-2] if len(log) > 1 else last
st.metric(
    f"최근 종가 ({last['date']})",
    f"{last['close']:,}원",
    f"{last['close'] - prev['close']:+,}원",
)

# ── 기간별 평균 ───────────────────────────────────────
st.subheader(f"기간별 평균 종가 ({basis} 기준, {last['date']} 기준)")
avg = compute_averages(log, basis)
cols = st.columns(len(avg))
for col, (_, r) in zip(cols, avg.iterrows()):
    diff_pct = (last["close"] / r["평균 종가"] - 1) * 100
    col.metric(
        f"{r['기간']} 평균",
        f"{r['평균 종가']:,.0f}원",
        f"현재가 대비 {diff_pct:+.1f}%",
        delta_color="off",
    )
st.dataframe(
    avg.style.format({"평균 종가": "{:,.1f}"}),
    hide_index=True, width="stretch",
)

# ── 차트 ─────────────────────────────────────────────
st.subheader("종가 추이와 이동평균 (거래일 기준)")
st.line_chart(moving_averages(log))

# ── 기록 원본 ─────────────────────────────────────────
st.subheader("일별 종가 기록")
view = log.sort_values("date", ascending=False).rename(
    columns={"date": "날짜", "close": "종가", "recorded_at": "기록 시각"}
)
st.dataframe(view.style.format({"종가": "{:,}"}), hide_index=True, width="stretch")
st.download_button(
    "⬇️ 기록 CSV 다운로드",
    view.to_csv(index=False).encode("utf-8-sig"),
    file_name=f"{NAME}_종가기록.csv",
    mime="text/csv",
)
