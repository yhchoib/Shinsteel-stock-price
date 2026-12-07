"""신스틸 주가 대시보드 (Streamlit)

실행:  streamlit run app.py
"""
import io
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

from close_tracker import (
    CB_PRICE, DATA_FILE, NAME, SHARES, TICKER,
    basis_daily, bps_info, get_krx_key, load_equity, load_log, today_kst, update_log,
)

st.set_page_config(page_title=f"{NAME} ({TICKER})", page_icon="📈", layout="wide")
st.title(f"📈 {NAME} ({TICKER})")


@st.cache_data(ttl=60 * 60, show_spinner="종가를 가져오는 중...")
def auto_update(day_key: str):
    """앱을 열면 하루 한 번 자동으로 기록을 갱신 (day_key가 바뀌면 다시 실행)."""
    log, new_rows, n_fixed, note = update_log()
    if new_rows.empty:
        return 0, None, None, n_fixed, note
    return len(new_rows), str(new_rows["date"].min()), str(new_rows["date"].max()), n_fixed, note


# ── 사이드바 ──────────────────────────────────────────
with st.sidebar:
    st.header("설정")
    if st.button("🔄 지금 업데이트", width="stretch"):
        auto_update.clear()
    st.caption(f"기록 파일: `{DATA_FILE.name}`")
    st.caption("데이터 출처: " + ("KRX OPEN API" if get_krx_key() else "야후 파이낸스 (KRX 인증키 미설정)"))

# ── 기록 갱신 ─────────────────────────────────────────
try:
    # 거래량이 빈 기록이 있으면 저장된 결과를 쓰지 않고 바로 다시 받아와 채움
    if load_log()["volume"].isna().any():
        auto_update.clear()
    added, d_from, d_to, n_fixed, note = auto_update(str(today_kst()))
    if note:
        st.warning(note)
    if n_fixed:
        st.info(f"기존 기록 {n_fixed}건의 종가·거래량을 더 정확한 값으로 고쳤습니다.")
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
@st.cache_data(ttl=6 * 60 * 60, show_spinner="자본총계 공시를 확인하는 중...")
def cached_equity(day_key: str):
    return load_equity()


equity, equity_src = cached_equity(str(today_kst()))
with st.sidebar:
    st.caption(f"자본총계 출처: {equity_src}")
bd = basis_daily(log, equity)    # 일자별 기준시가 산정표 (최신일이 위)
t0 = bd.iloc[0]
t1 = bd.iloc[1] if len(bd) > 1 else t0
prev_q, last_q = bps_info(equity)


def won(x, digits=0):
    return "-" if pd.isna(x) else f"{x:,.{digits}f}원"


def eok(x, digits=0):
    return "-" if pd.isna(x) else f"{x:,.{digits}f}억원"


TEMPLATE = Path(__file__).with_name("basis_template.xlsx")


def build_excel(log, basis: str = "") -> bytes:
    """'기준시가 산정' 시트: 원래 쓰던 양식 그대로, 값은 네이버 종가·거래량.

    모든 계산은 엑셀 수식으로 넣어서 셀을 누르면 집계 구간을 확인할 수 있다.
    """
    from copy import copy
    from openpyxl import load_workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import PatternFill

    wb = load_workbook(TEMPLATE)
    ws = wb.active
    daily = log.sort_values("date", ascending=False).reset_index(drop=True)
    n = len(daily)
    first, last = 12, 12 + n - 1

    # 자본총계: 직전 분기(J8) · 최근 분기(J9)
    (q_prev, eq_prev, _), (q_last, eq_last, q_last_end) = equity[-2:]
    ws["J8"], ws["K8"], ws["J9"], ws["K9"] = eq_prev, q_prev, eq_last, q_last
    q_last_end = pd.Timestamp(q_last_end).date()

    style_first = {c: copy(ws.cell(12, c)._style) for c in range(2, 19)}
    style_rest = {c: copy(ws.cell(13, c)._style) for c in range(2, 19)}

    for i, r in daily.iterrows():
        row = first + i
        styles = style_first if i == 0 else style_rest
        for c, s in styles.items():
            ws.cell(row, c)._style = copy(s)
        ws.row_dimensions[row].height = ws.row_dimensions[12].height

        has_next, has_22 = row < last, row + 21 <= last
        vol = None if pd.isna(r["volume"]) else int(r["volume"])
        ws.cell(row, 2, i + 1)                                   # B No.
        ws.cell(row, 3, pd.Timestamp(r["date"]).to_pydatetime())  # C 일자
        ws.cell(row, 4, int(r["close"]))                         # D 종가
        ws.cell(row, 5, vol)                                     # E 거래량
        if has_next:
            ws.cell(row, 6, f"=(D{row}-D{row+1})/D{row+1}")      # F 등락률
        ws.cell(row, 7, f"=D{row}*$J$4/$L$4")                    # G 종가 시총(억원)
        if i > 0:
            ws.cell(row, 8, f"=G{row-1}-G{row}")                 # H 증감
            ws.cell(row, 9, f"=H{row}/G{row}")                   # I 증감률
        if i == 0:
            ws.cell(row, 11, "=E9")                              # K 기준시가(최근일)
        elif has_22:
            p5, v5 = f"D{row}:D{row+4}", f"E{row}:E{row+4}"
            p22, v22 = f"D{row}:D{row+21}", f"E{row}:E{row+21}"
            ws.cell(row, 11, f"=AVERAGE(D{row},SUMPRODUCT({p5},{v5})/SUM({v5}),"
                             f"SUMPRODUCT({p22},{v22})/SUM({v22}))")
        if i == 0 or has_22:
            ws.cell(row, 10, f"=K{row}*$J$4/$L$4")               # J 기준시가 시총
            if i > 0:
                ws.cell(row, 12, f"=K{row-1}-K{row}")            # L 증감
                ws.cell(row, 13, f"=L{row}/K{row}")              # M 증감률
        bps = "$I$9" if r["date"] > q_last_end else "$I$8"
        ws.cell(row, 14, f'=IF({bps}="","",D{row}/{bps})')      # N PBR (유통주식수 입력 시 계산)
        ws.cell(row, 15, f"=(D{row}-$O$11)/$O$11")               # O CB 전환가 대비
        ws.cell(row, 16, f"=$O$11+($O$11*O{row})=D{row}")        # P 검산
        ws.cell(row, 17, f"=E{row}*D{row}/100000000")            # Q 거래대금(억원)

    # 기준시가 시총 최고(주황)·최저(하늘) 표시 — 원본과 같은 조건부 서식
    k_last = max(first, last - 21)
    jr = f"$J${first}:$J${k_last}"
    hi = PatternFill(bgColor="FFFFC000", fill_type="solid")
    lo = PatternFill(bgColor="FF00B0F0", fill_type="solid")
    for rng in (f"G{first}:G{last}", f"J{first}:J{k_last}"):
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"J{first}=MAX({jr})"], fill=hi))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f"J{first}=MIN({jr})"], fill=lo))

    # 원본과 같은 차트: KRX 종가(G열, 시가총액)와 종가(D열) 꺾은선, 범례·눈금선·세로축 숫자 없음
    from openpyxl.chart import LineChart, Reference
    from openpyxl.chart.axis import DateAxis
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.colors import ColorChoice, SchemeColor
    from openpyxl.drawing.line import LineProperties

    ch = LineChart()
    ch.legend = None
    ch.add_data(Reference(ws, min_col=7, min_row=first, max_row=last), titles_from_data=False)
    ch.add_data(Reference(ws, min_col=4, min_row=first, max_row=last), titles_from_data=False)
    ch.set_categories(Reference(ws, min_col=3, min_row=first, max_row=last))
    for s_, accent in zip(ch.series, ("accent1", "accent2")):
        s_.smooth = False
        s_.marker.symbol = "none"
        s_.graphicalProperties = GraphicalProperties(
            ln=LineProperties(w=28575, solidFill=ColorChoice(schemeClr=SchemeColor(val=accent))))
    ch.x_axis = DateAxis(crossAx=100)
    ch.x_axis.number_format = "mm-dd-yy"
    ch.x_axis.majorTimeUnit = "months"
    ch.x_axis.majorUnit = 1                 # 날짜 눈금은 한 달 간격
    ch.x_axis.delete = False
    ch.x_axis.majorGridlines = None
    ch.y_axis.crossAx = 500
    ch.y_axis.delete = True
    ch.y_axis.majorGridlines = None
    ch.width, ch.height = 18, 13.5          # cm (원본 크기와 비슷하게)
    ws.add_chart(ch, "S18")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


st.download_button(
    "⬇️ 엑셀 다운로드 (기준시가 산정)",
    build_excel(log),
    file_name=f"{NAME}_기준시가_산정_{last['date']}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

tab_basis, tab_daily = st.tabs(["📌 기준시가 산정", "📋 일별 데이터"])

# ═════════════ 탭 1. 기준시가 산정 ═════════════
with tab_basis:
    st.subheader(f"기준시가 산정 ({t0['date']} 기준)")
    c = st.columns(4)
    c[0].metric("최근 일 종가 (1일)", won(t0["close"]),
                f"{t0['close'] - t1['close']:+,.0f}원 ({t0['chg_pct']:+.1%})")
    c[0].caption(f"시가총액 {eok(t0['mcap'])}")
    c[1].metric("최근 일주일 평균 (5일)", won(t0["vwap5"], 1))
    c[1].caption(f"거래량 가중평균 · 시가총액 {eok(t0['vwap5'] * SHARES / 1e8)}")
    c[2].metric("최근 일개월 평균 (22일)", won(t0["vwap22"], 1))
    c[2].caption(f"거래량 가중평균 · 시가총액 {eok(t0['vwap22'] * SHARES / 1e8)}")
    c[3].metric("기준시가 (세 값의 평균)", won(t0["basis"], 1),
                None if pd.isna(t1["basis"]) else f"{t0['basis_chg']:+,.1f}원 ({t0['basis_chg_pct']:+.1%})")
    c[3].caption(f"시가총액 {eok(t0['basis_mcap'])}")

    st.markdown("##### 주요 지표")
    c = st.columns(4)
    c[0].metric("KRX 종가 (시가총액)", eok(t0["mcap"]),
                None if pd.isna(t0["mcap_chg"]) else f"증감 {t0['mcap_chg']:+,.1f}억원 ({t0['mcap_chg_pct']:+.1%})")
    c[1].metric("기준시가 시총", eok(t0["basis_mcap"]),
                None if pd.isna(t0["basis_chg"]) else
                f"증감 {t0['basis_mcap'] - t1['basis_mcap']:+,.1f}억원 ({t0['basis_chg_pct']:+.1%})")
    c[2].metric(f"PBR ({last_q['분기']} BPS 기준)", f"{t0['pbr']:.2f}배")
    c[2].caption(f"BPS {last_q['BPS']:,.1f}원 = 자본총계 {last_q['자본총계'] / 1e8:,.0f}억원 ÷ 발행주식수")
    c[3].metric(f"3차 CB 주당 전환가액 ({CB_PRICE:,}원) 대비", f"{t0['cb_diff_pct']:+.1%}",
                f"{t0['close'] - CB_PRICE:+,.0f}원 (현재가 − 전환가)", delta_color="off")

    st.markdown("##### KRX 종가 · 종가")
    kc = bd.sort_values("date")[["date", "mcap", "close"]].rename(
        columns={"mcap": "KRX 종가(시총, 억원)", "close": "종가(원)"})
    kl = kc.melt(id_vars="date", var_name="항목", value_name="값")
    st.altair_chart(
        alt.Chart(kl).mark_line(strokeWidth=2).encode(
            x=alt.X("date:T", title=None),
            y=alt.Y("값:Q", title=None, axis=alt.Axis(labels=False, ticks=False, grid=False, domain=False)),
            color=alt.Color("항목:N", title=None, legend=alt.Legend(orient="top"),
                            scale=alt.Scale(domain=["KRX 종가(시총, 억원)", "종가(원)"], range=["#4472C4", "#ED7D31"])),
            tooltip=[alt.Tooltip("date:T", title="일자"), "항목:N", alt.Tooltip("값:Q", format=",.0f")],
        ).properties(height=340),
        width="stretch",
    )

# ═════════════ 탭 2. 일별 데이터 ═════════════
with tab_daily:
    table = bd.rename(columns={
        "date": "일자", "close": "종가", "chg_pct": "등락률", "volume": "거래량",
        "mcap": "KRX 종가(억원)", "mcap_chg": "증감", "mcap_chg_pct": "증감률",
        "basis_mcap": "기준시가 시총(억원)", "basis": "기준시가", "basis_chg": "기준시가 증감",
        "basis_chg_pct": "기준시가 증감률", "pbr": "PBR", "cb_diff_pct": "3차 CB 전환가액 대비",
        "check": "검산", "trade_value": "거래대금(억원)",
    })[["일자", "종가", "등락률", "거래량", "KRX 종가(억원)", "증감", "증감률",
        "기준시가 시총(억원)", "기준시가", "기준시가 증감", "기준시가 증감률", "PBR",
        "3차 CB 전환가액 대비", "검산", "거래대금(억원)"]]
    table.insert(0, "No.", range(1, len(table) + 1))
    table["검산"] = table["검산"].map({True: "TRUE", False: "FALSE"})
    st.dataframe(
        table.style.format({
            "종가": "{:,.0f}", "등락률": "{:+.1%}", "거래량": "{:,.0f}", "KRX 종가(억원)": "{:,.0f}",
            "증감": "{:+,.1f}", "증감률": "{:+.1%}", "기준시가 시총(억원)": "{:,.0f}", "기준시가": "{:,.1f}",
            "기준시가 증감": "{:+,.1f}", "기준시가 증감률": "{:+.1%}", "PBR": "{:.2f}",
            "3차 CB 전환가액 대비": "{:+.1%}", "거래대금(억원)": "{:,.1f}",
        }, na_rep="-"),
        hide_index=True, width="stretch", height=700,
    )
    st.caption("증감은 그날 일어난 변화(전일 대비)를 그날 행에 표시합니다. "
               f"PBR은 {last_q['분기']} 분기말({last_q['분기말']}) 이후는 {last_q['분기']} BPS, "
               f"그 이전은 {prev_q['분기']} BPS(발행주식수 기준)로 계산합니다. "
               "기준시가는 22거래일 데이터가 있는 날부터 계산됩니다.")
    view = log.sort_values("date", ascending=False).rename(
        columns={"date": "날짜", "close": "종가", "volume": "거래량", "recorded_at": "기록 시각"}
    )[["날짜", "종가", "거래량", "기록 시각"]]
    st.download_button(
        "⬇️ 기록 CSV 다운로드",
        view.to_csv(index=False).encode("utf-8-sig"),
        file_name=f"{NAME}_종가기록.csv",
        mime="text/csv",
    )
