"""고객관리 화면 (Streamlit). 데이터 처리는 db.py가 맡는다."""

import os
import threading
from datetime import date

import pandas as pd
import streamlit as st

import db

st.set_page_config(page_title="고객관리", page_icon="📇", layout="wide")


@st.cache_resource
def _startup_backup():
    """프로그램을 켤 때 한 번만 실행: 그날 백업 만들기."""
    return db.make_daily_backup()


backup_made = _startup_backup()
conn = db.connect()

COLUMN_NAMES = {"company": "회사명", "contact": "담당자", "phone": "연락처",
                "email": "이메일", "status": "상태", "memo": "메모"}


def customers_table(rows) -> pd.DataFrame:
    df = pd.DataFrame([dict(r) for r in rows],
                      columns=["id", "company", "contact", "phone", "email", "status", "memo"])
    return df.rename(columns=COLUMN_NAMES)


def label(row) -> str:
    return f"{row['company']} / {row['contact']} ({row['status']})"


# ---------------------------------------------------------------- 옆 메뉴
with st.sidebar:
    st.title("📇 고객관리")
    page = st.radio("메뉴", ["고객 찾기", "고객 상세", "고객 등록", "초기자료 가져오기"])
    st.divider()
    counts = db.count_by_status(conn)
    st.caption("상태별 고객 수")
    st.dataframe(pd.DataFrame({"상태": list(counts), "고객 수": list(counts.values())}),
                 hide_index=True, width="stretch")
    if backup_made:
        st.caption(f"오늘 백업을 만들었습니다: 백업/{backup_made.name}")
    st.divider()
    if st.button("프로그램 끄기", type="secondary"):
        st.warning("프로그램을 껐습니다. 이 브라우저 탭을 닫아 주세요.")
        threading.Timer(1.0, lambda: os._exit(0)).start()
        st.stop()


# ---------------------------------------------------------------- 고객 찾기
if page == "고객 찾기":
    st.header("고객 찾기")
    c1, c2 = st.columns([2, 3])
    keyword = c1.text_input("회사명 또는 담당자 이름 (일부만 적어도 됩니다)")
    statuses = c2.multiselect("상태로 걸러 보기 (비워 두면 전부)", db.STATUSES)
    rows = db.search_customers(conn, keyword, statuses)
    st.write(f"**{len(rows)}명**")
    if rows:
        st.dataframe(customers_table(rows).drop(columns=["id"]),
                     hide_index=True, width="stretch")
        st.download_button(
            "📥 지금 보이는 목록을 엑셀로 내려받기",
            data=db.export_excel(rows),
            file_name=f"고객목록_{date.today().isoformat()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        st.caption("자세히 보려면 왼쪽 메뉴에서 '고객 상세'를 누르세요.")
    else:
        st.info("조건에 맞는 고객이 없습니다.")


# ---------------------------------------------------------------- 고객 상세
elif page == "고객 상세":
    st.header("고객 상세")
    all_rows = db.search_customers(conn)
    if not all_rows:
        st.info("아직 등록된 고객이 없습니다.")
        st.stop()
    keyword = st.text_input("고객 찾기 (회사명·담당자 일부)", key="detail_kw")
    rows = db.search_customers(conn, keyword) if keyword else all_rows
    if not rows:
        st.info("찾는 고객이 없습니다.")
        st.stop()
    ids = [r["id"] for r in rows]
    names = {r["id"]: label(r) for r in rows}
    default = st.session_state.get("selected_id")
    cid = st.selectbox("고객 선택", ids, format_func=names.get,
                       index=ids.index(default) if default in ids else 0)
    st.session_state["selected_id"] = cid
    cust = db.get_customer(conn, cid)

    left, right = st.columns([2, 3])
    with left:
        st.subheader(f"{cust['company']} · {cust['contact']}")
        st.markdown(
            f"- **상태:** {cust['status']}\n"
            f"- **연락처:** {cust['phone'] or '-'}\n"
            f"- **이메일:** {cust['email'] or '-'}\n"
            f"- **등록일:** {cust['created_at'][:10]}"
        )
        st.markdown("**메모**")
        st.text(cust["memo"] or "-")

        st.markdown("---\n**상태 바꾸기**")
        with st.form("status_form"):
            new_status = st.selectbox("새 상태", db.STATUSES,
                                      index=db.STATUSES.index(cust["status"]))
            if st.form_submit_button("상태 바꾸기"):
                if db.change_status(conn, cid, new_status):
                    st.session_state["flash"] = f"상태를 '{cust['status']}'에서 '{new_status}'(으)로 바꿨습니다. 상담 이력에 기록했습니다."
                    st.rerun()
                else:
                    st.info("지금과 같은 상태입니다. 바뀐 것이 없습니다.")

    with right:
        if msg := st.session_state.pop("flash", None):
            st.success(msg)
        st.subheader("상담 이력 추가")
        with st.form("history_form", clear_on_submit=True):
            d = st.date_input("날짜", value=date.today(), format="YYYY-MM-DD")
            kind = st.radio("종류", ["상담", "정정"], horizontal=True,
                            help="이력은 고치거나 지울 수 없습니다. 잘못 적었으면 '정정'으로 바른 내용을 새로 남기세요.")
            content = st.text_area("내용")
            if st.form_submit_button("이력 추가"):
                try:
                    db.add_history(conn, cid, d, content, kind)
                    st.session_state["flash"] = "상담 이력을 추가했습니다."
                    st.rerun()
                except db.CrmError as e:
                    st.error(str(e))

        st.subheader("상담 이력 (최근 것부터)")
        hist = db.list_history(conn, cid)
        if hist:
            st.dataframe(
                pd.DataFrame([{"날짜": h["date"], "종류": h["kind"], "내용": h["content"],
                               "적은 시각": h["recorded_at"]} for h in hist]),
                hide_index=True, width="stretch",
            )
        else:
            st.caption("아직 이력이 없습니다.")


# ---------------------------------------------------------------- 고객 등록
elif page == "고객 등록":
    st.header("고객 등록")
    with st.form("add_form", clear_on_submit=False):
        c1, c2 = st.columns(2)
        company = c1.text_input("회사명 *")
        contact = c2.text_input("담당자 *")
        phone = c1.text_input("연락처")
        email = c2.text_input("이메일")
        status = st.selectbox("상태", db.STATUSES)
        memo = st.text_area("메모")
        submitted = st.form_submit_button("등록하기", type="primary")
    if submitted:
        try:
            db.add_customer(conn, company, contact, phone, email, status, memo)
            st.session_state["add_msg"] = f"등록했습니다: {company.strip()} / {contact.strip()}"
            st.rerun()
        except db.CrmError as e:
            st.error(str(e))
    if msg := st.session_state.pop("add_msg", None):
        st.success(msg)
    st.caption("* 표시는 꼭 적어야 합니다. 회사명과 담당자가 모두 같은 고객은 다시 등록되지 않습니다.")


# ---------------------------------------------------------------- 초기자료
elif page == "초기자료 가져오기":
    st.header("초기자료 가져오기")
    for kind, text in st.session_state.pop("import_msgs", []):
        getattr(st, kind)(text)
    done_at = db.initial_import_done(conn)
    if done_at:
        st.success(f"초기자료는 이미 가져왔습니다 ({done_at}). 처음 한 번만 가져옵니다.")
    else:
        path = db.find_initial_excel()
        if path is None:
            st.warning("'초기자료' 폴더에 엑셀 파일(.xlsx)이 없습니다.")
        else:
            st.write(f"가져올 파일: `초기자료/{path.name}`")
            st.caption("이미 등록된 고객(회사명과 담당자가 같은 고객)은 건너뜁니다. 이 작업은 한 번만 할 수 있습니다.")
            if st.button("가져오기", type="primary"):
                try:
                    r = db.import_initial_excel(conn, path)
                    msgs = [("success", f"{r.imported}명을 가져왔고, 이미 있던 {r.skipped_existing}명은 건너뛰었습니다.")]
                    if r.skipped_invalid:
                        msgs.append(("warning", f"내용에 문제가 있어 {r.skipped_invalid}줄을 건너뛰었습니다:\n\n"
                                     + "\n".join(f"- {p}" for p in r.problems)))
                    st.session_state["import_msgs"] = msgs
                    st.rerun()
                except db.CrmError as e:
                    st.error(str(e))
