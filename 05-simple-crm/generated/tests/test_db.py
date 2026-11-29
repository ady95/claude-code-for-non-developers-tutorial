"""db.py 자동 검사. 모든 검사는 임시 폴더의 임시 DB로 한다 (실제 고객관리.db는 건드리지 않음)."""

import io
import sqlite3
import sys
from datetime import date
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import db  # noqa: E402


@pytest.fixture
def conn(tmp_path):
    c = db.connect(tmp_path / "test.db")
    yield c
    c.close()


def make_excel(path, rows, header=("회사명", "담당자", "연락처", "이메일", "상태", "메모")):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(list(header))
    for r in rows:
        ws.append(list(r))
    wb.save(path)
    return path


# ---------------------------------------------------------------- 등록

def test_add_and_get_customer(conn):
    cid = db.add_customer(conn, "가상상사", "홍길동", "010-0000-0000", "a@example.com", "신규", "메모")
    row = db.get_customer(conn, cid)
    assert row["company"] == "가상상사" and row["status"] == "신규"


def test_same_company_and_contact_is_duplicate(conn):
    db.add_customer(conn, "가상상사", "홍길동")
    with pytest.raises(db.CrmError):
        db.add_customer(conn, "가상상사", "홍길동")
    with pytest.raises(db.CrmError):  # 앞뒤 공백만 다른 것도 같은 고객
        db.add_customer(conn, " 가상상사 ", "홍길동  ")


def test_same_contact_different_company_is_allowed(conn):
    db.add_customer(conn, "가상상사", "홍길동")
    db.add_customer(conn, "테스트물산", "홍길동")
    db.add_customer(conn, "가상상사", "김가상")
    assert len(db.search_customers(conn)) == 3


def test_required_fields(conn):
    with pytest.raises(db.CrmError):
        db.add_customer(conn, "", "홍길동")
    with pytest.raises(db.CrmError):
        db.add_customer(conn, "가상상사", "   ")


def test_only_five_statuses(conn):
    with pytest.raises(db.CrmError):
        db.add_customer(conn, "가상상사", "홍길동", status="완료")
    cid = db.add_customer(conn, "가상상사", "홍길동")
    with pytest.raises(db.CrmError):
        db.change_status(conn, cid, "삭제")
    with pytest.raises(sqlite3.IntegrityError):  # DB 자체도 막는다
        conn.execute("UPDATE customers SET status='이상한값' WHERE id=?", (cid,))


# ---------------------------------------------------------------- 찾기

def test_search_by_partial_name_and_status(conn):
    db.add_customer(conn, "가나상사", "홍길동", status="신규")
    db.add_customer(conn, "다라물산", "김철수", status="계약")
    db.add_customer(conn, "마바상사", "이영희", status="보류")
    assert {r["company"] for r in db.search_customers(conn, "상사")} == {"가나상사", "마바상사"}
    assert [r["contact"] for r in db.search_customers(conn, "철")] == ["김철수"]
    assert [r["company"] for r in db.search_customers(conn, "상사", ["보류"])] == ["마바상사"]
    assert len(db.search_customers(conn, "", ["신규", "계약"])) == 2
    assert db.search_customers(conn, "없는이름") == []


def test_search_special_characters_are_literal(conn):
    db.add_customer(conn, "100%상사", "홍길동")
    db.add_customer(conn, "일반상사", "김가상")
    assert [r["company"] for r in db.search_customers(conn, "%")] == ["100%상사"]


# ---------------------------------------------------------------- 상태 / 이력

def test_change_status_records_history(conn):
    cid = db.add_customer(conn, "가상상사", "홍길동", status="신규")
    assert db.change_status(conn, cid, "상담중") is True
    assert db.get_customer(conn, cid)["status"] == "상담중"
    latest = db.list_history(conn, cid)[0]
    assert latest["kind"] == "상태변경"
    assert "신규 → 상담중" in latest["content"]
    assert latest["date"] == date.today().isoformat()


def test_change_to_same_status_does_nothing(conn):
    cid = db.add_customer(conn, "가상상사", "홍길동", status="신규")
    before = len(db.list_history(conn, cid))
    assert db.change_status(conn, cid, "신규") is False
    assert len(db.list_history(conn, cid)) == before


def test_history_newest_first(conn):
    cid = db.add_customer(conn, "가상상사", "홍길동")
    db.add_history(conn, cid, date(2026, 1, 5), "첫 상담")
    db.add_history(conn, cid, date(2026, 3, 1), "두 번째 상담")
    db.add_history(conn, cid, date(2026, 2, 1), "중간에 적은 상담")
    contents = [h["content"] for h in db.list_history(conn, cid) if h["kind"] == "상담"]
    assert contents == ["두 번째 상담", "중간에 적은 상담", "첫 상담"]


def test_history_requires_content(conn):
    cid = db.add_customer(conn, "가상상사", "홍길동")
    with pytest.raises(db.CrmError):
        db.add_history(conn, cid, date.today(), "   ")


def test_correction_is_new_entry(conn):
    cid = db.add_customer(conn, "가상상사", "홍길동")
    db.add_history(conn, cid, date.today(), "견적 100만원 안내")
    db.add_history(conn, cid, date.today(), "정정: 견적은 120만원", kind="정정")
    kinds = [h["kind"] for h in db.list_history(conn, cid)]
    assert kinds[:2] == ["정정", "상담"]


def test_history_cannot_be_changed_or_deleted(conn):
    cid = db.add_customer(conn, "가상상사", "홍길동")
    hid = db.add_history(conn, cid, date.today(), "원래 내용")
    with pytest.raises(sqlite3.IntegrityError):
        conn.execute("UPDATE history SET content='바꿈' WHERE id=?", (hid,))
    with pytest.raises(sqlite3.IntegrityError):
        conn.execute("DELETE FROM history WHERE id=?", (hid,))


def test_customer_cannot_be_deleted(conn):
    cid = db.add_customer(conn, "가상상사", "홍길동")
    with pytest.raises(sqlite3.IntegrityError):
        conn.execute("DELETE FROM customers WHERE id=?", (cid,))
    assert db.get_customer(conn, cid) is not None


def test_count_by_status(conn):
    db.add_customer(conn, "A", "가", status="신규")
    db.add_customer(conn, "B", "나", status="신규")
    db.add_customer(conn, "C", "다", status="계약")
    assert db.count_by_status(conn) == {"신규": 2, "상담중": 0, "견적발송": 0, "계약": 1, "보류": 0}


# ---------------------------------------------------------------- 엑셀 내보내기

def test_export_excel(conn):
    db.add_customer(conn, "가상상사", "홍길동", "010-0000-0000", "a@example.com", "계약", "=1+1")
    data = db.export_excel(db.search_customers(conn))
    ws = openpyxl.load_workbook(io.BytesIO(data)).active
    rows = list(ws.iter_rows(values_only=True))
    assert list(rows[0][:6]) == db.EXCEL_COLUMNS
    assert rows[1][:5] == ("가상상사", "홍길동", "010-0000-0000", "a@example.com", "계약")
    assert rows[1][5] == "=1+1" and ws["F2"].data_type == "s"  # 수식이 아니라 글자


# ---------------------------------------------------------------- 초기자료 가져오기

def test_import_skips_existing_and_in_file_duplicates(conn, tmp_path):
    db.add_customer(conn, "이미있음", "홍길동")
    path = make_excel(tmp_path / "목록.xlsx", [
        ("이미있음", "홍길동", "", "", "신규", ""),       # 이미 등록된 고객 → 건너뜀
        ("새회사", "김가상", "010", "k@example.com", "계약", "m"),
        ("새회사", "김가상", "010", "k@example.com", "계약", "m"),  # 파일 안 중복 → 건너뜀
        ("새회사", "이가상", "", "", "보류", ""),
        (None, None, None, None, None, None),            # 빈 줄 무시
    ])
    r = db.import_initial_excel(conn, path)
    assert (r.imported, r.skipped_existing, r.skipped_invalid) == (2, 2, 0)
    assert db.find_customer(conn, "새회사", "김가상")["status"] == "계약"


def test_import_reports_invalid_rows(conn, tmp_path):
    path = make_excel(tmp_path / "목록.xlsx", [
        ("좋은회사", "김가상", "", "", "신규", ""),
        ("나쁜회사", "이가상", "", "", "완료", ""),   # 없는 상태
        ("", "박가상", "", "", "신규", ""),            # 회사명 없음
    ])
    r = db.import_initial_excel(conn, path)
    assert (r.imported, r.skipped_invalid) == (1, 2)
    assert len(r.problems) == 2


def test_import_only_once(conn, tmp_path):
    path = make_excel(tmp_path / "목록.xlsx", [("A", "가", "", "", "신규", "")])
    assert db.initial_import_done(conn) is None
    db.import_initial_excel(conn, path)
    assert db.initial_import_done(conn) is not None
    with pytest.raises(db.CrmError):
        db.import_initial_excel(conn, path)


def test_import_real_initial_file_into_temp_db(conn):
    """실제 초기자료 파일을 임시 DB에 가져와 본다 (19명 가져오고 1명 건너뜀이 맞는지)."""
    path = db.find_initial_excel()
    if path is None:
        pytest.skip("초기자료 파일 없음")
    r = db.import_initial_excel(conn, path)
    assert (r.imported, r.skipped_existing, r.skipped_invalid) == (19, 1, 0)


# ---------------------------------------------------------------- 백업

def test_daily_backup_once_per_day(tmp_path):
    db_file = tmp_path / "고객관리.db"
    c = db.connect(db_file)
    db.add_customer(c, "가상상사", "홍길동")
    c.close()
    backup_dir = tmp_path / "백업"
    day = date(2026, 11, 30)

    first = db.make_daily_backup(db_file, backup_dir, day)
    assert first is not None and first.name == "고객관리_2026-11-30.db"
    bc = db.connect(first)
    assert len(db.search_customers(bc)) == 1  # 복사본에 데이터가 들어 있음
    bc.close()

    assert db.make_daily_backup(db_file, backup_dir, day) is None   # 같은 날 두 번째는 안 만듦
    assert db.make_daily_backup(db_file, backup_dir, date(2026, 12, 1)) is not None  # 다음 날은 만듦
    assert len(list(backup_dir.iterdir())) == 2


def test_no_backup_when_db_missing(tmp_path):
    assert db.make_daily_backup(tmp_path / "없음.db", tmp_path / "백업") is None
