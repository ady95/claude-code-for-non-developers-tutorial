"""매출 대시보드의 '화면' 부분.

숫자 계산은 하지 않고 calc.py 가 계산한 결과를 그리기만 합니다.
올린 파일은 이 컴퓨터의 메모리에서 화면에 보여 주는 데만 쓰고, 어디에도 저장하거나 보내지 않습니다.
"""

import altair as alt
import pandas as pd
import streamlit as st

import calc

st.set_page_config(page_title="매출 대시보드", page_icon="📊", layout="wide")
st.title("📊 매출 대시보드")

# ------------------------------------------------------------ 1. 엑셀 파일 올리기
uploaded = st.file_uploader(
    "매출 취합 프로그램이 만든 통합 결과 엑셀 파일(.xlsx)을 끌어다 놓거나 'Upload' 단추를 눌러 고르세요.",
    type=["xlsx"],
)
if uploaded is None:
    st.info("파일을 올리면 매출 현황이 나타납니다. 올린 파일은 화면에 보여 주는 데만 쓰고 저장하지 않습니다.")
    st.stop()

try:
    loaded = calc.load_sales(uploaded)
except calc.InputFileError as problem:
    st.error(f"이 파일로는 대시보드를 만들 수 없습니다.\n\n{problem}")
    st.stop()
except Exception:
    st.error("파일을 읽는 중 예상하지 못한 문제가 생겼습니다. 매출 취합 프로그램이 만든 통합 결과 파일이 맞는지 확인해 주세요.")
    st.stop()

data = loaded.data
for note in loaded.notes:
    st.warning(note)

# ------------------------------------------------------------ 3. 걸러 보기 (왼쪽 칸)
with st.sidebar:
    st.header("🔎 걸러 보기")
    st.caption("거래처·상품·담당자는 비워 두면 전체를 봅니다. 여러 개를 고를 수 있습니다.")
    first_day = data["거래일"].min().date()
    last_day = data["거래일"].max().date()
    start = st.date_input("시작일", value=first_day, min_value=first_day, max_value=last_day, format="YYYY-MM-DD")
    end = st.date_input("종료일", value=last_day, min_value=first_day, max_value=last_day, format="YYYY-MM-DD")
    clients = st.multiselect("거래처", sorted(data["거래처"].unique()), placeholder="전체")
    products = st.multiselect("상품", sorted(data["상품"].unique()), placeholder="전체")
    reps = st.multiselect("담당자", sorted(data["담당자"].unique()), placeholder="전체")

if start > end:
    st.error("시작일이 종료일보다 늦습니다. 왼쪽 '걸러 보기'에서 날짜를 다시 골라 주세요.")
    st.stop()

part = calc.filter_sales(data, start=start, end=end, clients=clients, products=products, reps=reps)
is_filtered = len(part) != len(data) or bool(clients or products or reps) or (start, end) != (first_day, last_day)

# ------------------------------------------------------------ 2. 맨 위 숫자
summary = calc.summarize(part)
c1, c2, c3 = st.columns(3)
c1.metric("전체 매출", f"{summary['전체 매출']:,}원")
c2.metric("거래 건수", f"{summary['거래 건수']:,}건")
c3.metric("평균 거래 금액", f"{summary['평균 거래 금액']:,}원" if summary["거래 건수"] else "-")
st.caption(
    f"기간 {start:%Y-%m-%d} ~ {end:%Y-%m-%d}"
    + (" · 걸러 본 결과입니다." if is_filtered else " · 전체 거래입니다.")
)

if part.empty:
    st.warning("고른 조건에 맞는 거래가 없습니다. 왼쪽 '걸러 보기' 조건을 바꿔 보세요.")
    st.stop()

MONEY = st.column_config.NumberColumn(format="localized")

# ------------------------------------------------------------ 4. 거래처별·상품별·담당자별
st.subheader("항목별 매출")
for tab, column in zip(st.tabs(["거래처별", "상품별", "담당자별"]), ["거래처", "상품", "담당자"]):
    with tab:
        table = calc.sales_by(part, column)
        chart = (
            alt.Chart(table)
            .mark_bar(color="#4C78A8")
            .encode(
                x=alt.X("매출:Q", title="매출(원)", axis=alt.Axis(format=",d")),
                y=alt.Y(f"{column}:N", sort="-x", title=None),
                tooltip=[alt.Tooltip(f"{column}:N"), alt.Tooltip("매출:Q", format=",d", title="매출(원)"),
                         alt.Tooltip("거래 건수:Q")],
            )
            .properties(height=max(160, 36 * len(table)))
        )
        left, right = st.columns([3, 2])
        left.altair_chart(chart, use_container_width=True)
        right.dataframe(
            table,
            hide_index=True,
            use_container_width=True,
            column_config={"매출": st.column_config.NumberColumn("매출(원)", format="localized"),
                           "비중(%)": st.column_config.NumberColumn(format="%.1f")},
        )

# ------------------------------------------------------------ 5. 일자별 매출 추이
st.subheader("일자별 매출 추이")
daily = calc.daily_sales(part)
line = (
    alt.Chart(daily)
    .mark_line(point=True, color="#4C78A8")
    .encode(
        x=alt.X("거래일:T", title="거래일", axis=alt.Axis(format="%m-%d")),
        y=alt.Y("매출:Q", title="매출(원)", axis=alt.Axis(format=",d")),
        tooltip=[alt.Tooltip("거래일:T", format="%Y-%m-%d"), alt.Tooltip("매출:Q", format=",d", title="매출(원)")],
    )
    .properties(height=320)
)
st.altair_chart(line, use_container_width=True)
st.caption("거래가 없는 날은 0원으로 표시합니다.")

# ------------------------------------------------------------ 6. 거래 목록과 엑셀 내려받기
st.subheader(f"거래 목록 ({len(part):,}건)")
listing = calc.transaction_list(part)
st.dataframe(
    listing,
    hide_index=True,
    use_container_width=True,
    column_config={
        "거래일": st.column_config.DateColumn(format="YYYY-MM-DD"),
        "수량": MONEY,
        "단가": st.column_config.NumberColumn("단가(원)", format="localized"),
        "금액": st.column_config.NumberColumn("금액(원)", format="localized"),
    },
)
st.download_button(
    "⬇️ 이 목록을 엑셀로 내려받기",
    data=calc.to_excel_bytes(part),
    file_name=f"매출_거래목록_{start:%Y%m%d}-{end:%Y%m%d}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
