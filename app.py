"""신스틸 종가 기록·평균 대시보드 (Streamlit)

실행:  streamlit run app.py
"""
import io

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
        help="거래일: 1주=5, 2주=10, 1개월=20, 2개월=40, 6개월=120 거래일\n\n"
             "달력: 1주=7일, 2주=14일, 1개월=30일, 2개월=60일, 6개월=180일 안의 거래일",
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
        f"평균 대비 현재가 {diff_pct:+.1f}%",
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
def build_excel(log, basis: str) -> bytes:
    """엑셀 한 시트: 왼쪽 A~B열에 일자별 종가(최신일이 위), 오른쪽에 기간별 평균표.

    평균은 =AVERAGE(B2:B6) 같은 수식으로 넣어서, 셀을 누르면
    어느 날짜 구간을 집계했는지 엑셀에서 바로 확인할 수 있다.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    daily = log.sort_values("date", ascending=False).reset_index(drop=True)
    avg_tbl = compute_averages(log, basis)

    wb = Workbook()
    ws = wb.active
    ws.title = "종가_평균"
    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDE5F0")
    thin = Side(style="thin", color="B0B7C3")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── 왼쪽: 일자별 종가 (A=날짜, B=종가) ──
    for col, title in (("A", "날짜"), ("B", "종가")):
        ws[f"{col}1"] = title
        ws[f"{col}1"].font, ws[f"{col}1"].fill = bold, fill
    for i, r in daily.iterrows():
        row = i + 2
        ws.cell(row, 1, pd.Timestamp(r["date"]).to_pydatetime()).number_format = "yyyy-mm-dd"
        ws.cell(row, 2, int(r["close"])).number_format = "#,##0"

    # ── 오른쪽: 기간별 평균표 (D~H열) ──
    ws["D1"] = f"{NAME} ({TICKER}) 기간별 평균 종가"
    ws["D1"].font = Font(bold=True, size=13)
    ws["D2"] = f"기준일 {daily['date'].iloc[0]} · {basis} 기준 · 평균 셀을 누르면 집계 구간이 보입니다"
    headers = ["기간", "평균 종가", "포함 거래일", "시작일", "종료일"]
    for j, h in enumerate(headers):
        c = ws.cell(4, 4 + j, h)
        c.font, c.fill, c.border = bold, fill, box
        c.alignment = Alignment(horizontal="center")

    for k, r in avg_tbl.reset_index(drop=True).iterrows():
        row = 5 + k
        last_row = 1 + int(r["포함 거래일"])  # 최신일(2행)부터 n개 행
        rng = f"B2:B{last_row}"
        cells = [
            (r["기간"], None),
            (f"=AVERAGE({rng})", "#,##0.0"),
            (f"=COUNT({rng})", "0"),
            (f"=A{last_row}", "yyyy-mm-dd"),
            ("=A2", "yyyy-mm-dd"),
        ]
        for j, (v, fmt) in enumerate(cells):
            c = ws.cell(row, 4 + j, v)
            c.border = box
            if fmt:
                c.number_format = fmt
        if r["데이터 충분"] != "O":
            ws.cell(row, 9, "※ 데이터 부족").font = Font(color="C00000")

    for col, w in {"A": 12, "B": 10, "C": 3, "D": 10, "E": 12, "F": 11, "G": 12, "H": 12}.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


c1, c2 = st.columns(2)
c1.download_button(
    "⬇️ 엑셀 다운로드 (일별 종가 + 평균 수식)",
    build_excel(log, basis),
    file_name=f"{NAME}_종가_평균_{last['date']}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    width="stretch",
)
c2.download_button(
    "⬇️ 기록 CSV 다운로드",
    view.to_csv(index=False).encode("utf-8-sig"),
    file_name=f"{NAME}_종가기록.csv",
    mime="text/csv",
    width="stretch",
)
