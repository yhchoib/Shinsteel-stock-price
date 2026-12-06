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
    if new_rows.empty:
        return 0, None, None
    return len(new_rows), str(new_rows["date"].min()), str(new_rows["date"].max())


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
    # 거래량이 빈 기록이 있으면 저장된 결과를 쓰지 않고 바로 다시 받아와 채움
    if load_log()["volume"].isna().any():
        auto_update.clear()
    added, d_from, d_to = auto_update(str(today_kst()))
    if added == 1:
        st.success(f"{d_to} 종가를 기록에 추가했습니다.")
    elif added:
        st.success(f"기록에 없던 종가 {added}건을 추가했습니다 ({d_from} ~ {d_to}).")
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
st.subheader("기간별 거래량 가중평균 종가")
st.caption("거래량 가중평균 = Σ(종가×거래량) ÷ Σ거래량 · 거래가 많았던 날의 종가에 더 큰 비중을 둡니다.")
cols = st.columns(len(avg))
for col, (_, r) in zip(cols, avg.iterrows()):
    vwap = r["거래량 가중평균"]
    if pd.isna(vwap):
        col.metric(f"{r['기간']} 가중평균", "-")
        continue
    diff_pct = (last["close"] / vwap - 1) * 100
    col.metric(
        f"{r['기간']} 가중평균",
        f"{vwap:,.0f}원",
        f"평균 대비 현재가 {diff_pct:+.1f}%",
        delta_color="off",
    )
st.dataframe(
    avg.style.format({"평균 종가": "{:,.1f}", "거래량 가중평균": "{:,.1f}", "평균 거래량": "{:,.0f}"}),
    hide_index=True, width="stretch",
)

# ── 차트 ─────────────────────────────────────────────
st.subheader("종가 추이와 이동평균 (거래일 기준)")
st.line_chart(moving_averages(log))
st.subheader("일별 거래량")
st.bar_chart(log.set_index("date")["volume"].astype("float64").rename("거래량"))

# ── 기록 원본 ─────────────────────────────────────────
st.subheader("일별 종가 기록")
view = log.sort_values("date", ascending=False).rename(
    columns={"date": "날짜", "close": "종가", "volume": "거래량", "recorded_at": "기록 시각"}
)[["날짜", "종가", "거래량", "기록 시각"]]
st.dataframe(
    view.style.format({"종가": "{:,}", "거래량": "{:,}"}, na_rep="-"),
    hide_index=True, width="stretch",
)
def build_excel(log, basis: str) -> bytes:
    """엑셀 한 시트: 왼쪽 A~C열에 일자별 종가·거래량(최신일이 위), 오른쪽에 기간별 평균표.

    평균은 =AVERAGE(B4:B8), =SUMPRODUCT(...)/SUM(...) 같은 수식으로 넣어서,
    셀을 누르면 어느 날짜 구간을 집계했는지 엑셀에서 바로 확인할 수 있다.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    daily = log.sort_values("date", ascending=False).reset_index(drop=True)
    avg_tbl = compute_averages(log, basis)

    wb = Workbook()
    ws = wb.active
    ws.title = "종가_평균"
    FONT = "맑은 고딕"
    white_bold = Font(name=FONT, bold=True, color="FFFFFF")
    navy = PatternFill("solid", fgColor="1F3864")
    red = PatternFill("solid", fgColor="A00000")
    thin = Side(style="thin", color="808080")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # ── 1행: 제목 띠 ──
    for col in range(1, 35):  # A~AH
        ws.cell(1, col).fill = red
    ws["A1"] = f"{NAME} ({TICKER}) 주가 분석"
    ws["A1"].font = Font(name=FONT, bold=True, size=12, color="FFFFFF")
    ws.row_dimensions[1].height = 20

    # ── 왼쪽: 일자별 종가·거래량 (3행 머리글, 4행부터 데이터) ──
    for col, title in ((1, "날짜"), (2, "종가"), (3, "거래량")):
        c = ws.cell(3, col, title)
        c.font, c.fill = white_bold, navy
    first = 4
    for i, r in daily.iterrows():
        row = first + i
        c = ws.cell(row, 1, pd.Timestamp(r["date"]).to_pydatetime())
        c.number_format, c.font = "yyyy-mm-dd", Font(name=FONT)
        c = ws.cell(row, 2, int(r["close"]))
        c.number_format, c.font = "#,##0", Font(name=FONT)
        vol = None if pd.isna(r["volume"]) else int(r["volume"])
        c = ws.cell(row, 3, vol)
        c.number_format, c.font = "#,##0", Font(name=FONT)

    # ── 오른쪽: 기간별 평균표 (E3 제목, E4 머리글, E5부터) ──
    left = 5  # E열
    ws.cell(3, left, f"{NAME} ({TICKER}) 기간별 평균").font = Font(name=FONT, bold=True, size=12)
    headers = ["기간", "평균 종가", "거래량\n가중평균", "평균 거래량", "포함 거래일", "시작일", "종료일"]
    for j, h in enumerate(headers):
        c = ws.cell(4, left + j, h)
        c.font, c.fill, c.border, c.alignment = white_bold, navy, box, center
    ws.row_dimensions[4].height = 30

    for k, r in avg_tbl.reset_index(drop=True).iterrows():
        row = 5 + k
        last_row = first - 1 + int(r["포함 거래일"])  # 최신일(4행)부터 n개 행
        p, v = f"B{first}:B{last_row}", f"C{first}:C{last_row}"
        cells = [
            (r["기간"], None),
            (f"=AVERAGE({p})", "#,##0.0"),
            (f"=SUMPRODUCT({p},{v})/SUM({v})", "#,##0.0"),
            (f"=AVERAGE({v})", "#,##0"),
            (f"=COUNT({p})", "0"),
            (f"=A{last_row}", "yyyy-mm-dd"),
            (f"=A{first}", "yyyy-mm-dd"),
        ]
        for j, (val, fmt) in enumerate(cells):
            c = ws.cell(row, left + j, val)
            c.border, c.font = box, Font(name=FONT)
            if fmt:
                c.number_format = fmt
        if r["데이터 충분"] != "O":
            ws.cell(row, left + len(cells), "※ 데이터 부족").font = Font(name=FONT, color="C00000")

    ws.cell(11, left, "※ 거래량 가중평균 = Σ(종가×거래량) ÷ Σ거래량").font = Font(name=FONT, size=9, color="595959")

    widths = {"A": 13, "B": 10, "C": 13, "D": 2, "E": 9, "F": 11, "G": 11, "H": 12, "I": 10, "J": 11, "K": 11}
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A4"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


c1, c2 = st.columns(2)
c1.download_button(
    "⬇️ 엑셀 다운로드",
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
