"""고객 데이터를 저장하고 찾는 부분 (화면과 무관).

업무 규칙(CLAUDE.md)을 이 파일에서 지킨다.
- 회사명 + 담당자 이름이 같으면 같은 고객 → 다시 등록하지 않음
- 상태는 다섯 가지뿐
- 고객 삭제 금지, 상담 이력 수정·삭제 금지 (DB 트리거로도 막음)
- 상태를 바꾸면 상담 이력에 자동 기록
"""

from __future__ import annotations

import io
import sqlite3
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import openpyxl

STATUSES = ["신규", "상담중", "견적발송", "계약", "보류"]
EXCEL_COLUMNS = ["회사명", "담당자", "연락처", "이메일", "상태", "메모"]

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "고객관리.db"
BACKUP_DIR = BASE_DIR / "백업"
INITIAL_DIR = BASE_DIR / "초기자료"

INITIAL_IMPORT_KEY = "초기자료_가져온_시각"

SCHEMA = """
CREATE TABLE IF NOT EXISTS customers (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    company     TEXT NOT NULL,
    contact     TEXT NOT NULL,
    phone       TEXT NOT NULL DEFAULT '',
    email       TEXT NOT NULL DEFAULT '',
    status      TEXT NOT NULL CHECK (status IN ('신규','상담중','견적발송','계약','보류')),
    memo        TEXT NOT NULL DEFAULT '',
    created_at  TEXT NOT NULL,
    UNIQUE (company, contact)
);

CREATE TABLE IF NOT EXISTS history (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    customer_id  INTEGER NOT NULL REFERENCES customers(id),
    date         TEXT NOT NULL,          -- 상담한 날짜 (YYYY-MM-DD)
    content      TEXT NOT NULL,
    kind         TEXT NOT NULL DEFAULT '상담',  -- 상담 / 정정 / 상태변경 / 등록
    recorded_at  TEXT NOT NULL           -- 실제로 적은 시각
);

CREATE TABLE IF NOT EXISTS settings (
    key   TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TRIGGER IF NOT EXISTS no_delete_customer
BEFORE DELETE ON customers
BEGIN SELECT RAISE(ABORT, '고객은 삭제할 수 없습니다. 상태를 보류로 바꾸세요.'); END;

CREATE TRIGGER IF NOT EXISTS no_update_history
BEFORE UPDATE ON history
BEGIN SELECT RAISE(ABORT, '상담 이력은 고칠 수 없습니다. 정정 이력을 새로 남기세요.'); END;

CREATE TRIGGER IF NOT EXISTS no_delete_history
BEFORE DELETE ON history
BEGIN SELECT RAISE(ABORT, '상담 이력은 지울 수 없습니다.'); END;
"""


class CrmError(ValueError):
    """사용자에게 그대로 보여 줄 수 있는 오류."""


@dataclass
class ImportResult:
    imported: int = 0
    skipped_existing: int = 0
    skipped_invalid: int = 0
    problems: list[str] = field(default_factory=list)


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _clean(value) -> str:
    if value is None:
        return ""
    return " ".join(str(value).split())  # 앞뒤 공백 제거, 연속 공백 하나로


# ---------------------------------------------------------------- 연결 / 백업

def connect(db_path: Path | str = DB_PATH) -> sqlite3.Connection:
    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.executescript(SCHEMA)
    return conn


def make_daily_backup(db_path: Path | str = DB_PATH,
                      backup_dir: Path | str = BACKUP_DIR,
                      today: date | None = None) -> Path | None:
    """그날 날짜의 백업을 만든다. 이미 있거나 DB가 없으면 만들지 않고 None."""
    db_path, backup_dir = Path(db_path), Path(backup_dir)
    if not db_path.exists():
        return None
    today = today or date.today()
    target = backup_dir / f"고객관리_{today.isoformat()}.db"
    if target.exists():
        return None
    backup_dir.mkdir(parents=True, exist_ok=True)
    src = sqlite3.connect(str(db_path))
    dst = sqlite3.connect(str(target))
    try:
        src.backup(dst)  # 사용 중이어도 안전하게 복사
    finally:
        dst.close()
        src.close()
    return target


# ---------------------------------------------------------------- 고객

def find_customer(conn, company: str, contact: str):
    return conn.execute(
        "SELECT * FROM customers WHERE company = ? AND contact = ?",
        (_clean(company), _clean(contact)),
    ).fetchone()


def _insert_customer(conn, company, contact, phone, email, status, memo, note) -> int:
    company, contact = _clean(company), _clean(contact)
    if not company or not contact:
        raise CrmError("회사명과 담당자는 꼭 적어야 합니다.")
    status = _clean(status)
    if status not in STATUSES:
        raise CrmError(f"상태는 {', '.join(STATUSES)} 중 하나여야 합니다. (받은 값: {status or '빈칸'})")
    if find_customer(conn, company, contact):
        raise CrmError(f"이미 등록된 고객입니다: {company} / {contact}")
    now = _now()
    cur = conn.execute(
        "INSERT INTO customers (company, contact, phone, email, status, memo, created_at) "
        "VALUES (?, ?, ?, ?, ?, ?, ?)",
        (company, contact, _clean(phone), _clean(email), status,
         str(memo or "").strip(), now),
    )
    cid = cur.lastrowid
    conn.execute(
        "INSERT INTO history (customer_id, date, content, kind, recorded_at) VALUES (?, ?, ?, '등록', ?)",
        (cid, now[:10], f"{note} (처음 상태: {status})", now),
    )
    return cid


def add_customer(conn, company, contact, phone="", email="", status="신규", memo="") -> int:
    """새 고객 등록. 같은 회사명+담당자가 있으면 CrmError."""
    with conn:
        return _insert_customer(conn, company, contact, phone, email, status, memo, "고객 등록")


def get_customer(conn, customer_id: int):
    return conn.execute("SELECT * FROM customers WHERE id = ?", (customer_id,)).fetchone()


def search_customers(conn, keyword: str = "", statuses: list[str] | None = None) -> list[sqlite3.Row]:
    """회사명이나 담당자 이름의 일부로 찾기. statuses가 주어지면 그 상태만."""
    sql = "SELECT * FROM customers WHERE 1=1"
    params: list = []
    keyword = _clean(keyword)
    if keyword:
        like = "%" + keyword.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_") + "%"
        sql += " AND (company LIKE ? ESCAPE '\\' OR contact LIKE ? ESCAPE '\\')"
        params += [like, like]
    if statuses:
        sql += f" AND status IN ({','.join('?' * len(statuses))})"
        params += list(statuses)
    sql += " ORDER BY company, contact"
    return conn.execute(sql, params).fetchall()


def change_status(conn, customer_id: int, new_status: str) -> bool:
    """상태를 바꾸고 상담 이력에 자동 기록. 같은 상태면 아무것도 안 하고 False."""
    if new_status not in STATUSES:
        raise CrmError(f"상태는 {', '.join(STATUSES)} 중 하나여야 합니다.")
    with conn:
        row = get_customer(conn, customer_id)
        if row is None:
            raise CrmError("고객을 찾을 수 없습니다.")
        old = row["status"]
        if old == new_status:
            return False
        now = _now()
        conn.execute("UPDATE customers SET status = ? WHERE id = ?", (new_status, customer_id))
        conn.execute(
            "INSERT INTO history (customer_id, date, content, kind, recorded_at) VALUES (?, ?, ?, '상태변경', ?)",
            (customer_id, now[:10], f"상태 변경: {old} → {new_status} ({now})", now),
        )
    return True


def count_by_status(conn) -> dict[str, int]:
    counts = {s: 0 for s in STATUSES}
    for r in conn.execute("SELECT status, COUNT(*) AS n FROM customers GROUP BY status"):
        counts[r["status"]] = r["n"]
    return counts


# ---------------------------------------------------------------- 상담 이력

def add_history(conn, customer_id: int, when: date | str, content: str, kind: str = "상담") -> int:
    content = str(content or "").strip()
    if not content:
        raise CrmError("상담 내용을 적어 주세요.")
    if kind not in ("상담", "정정"):
        raise CrmError("이력 종류는 '상담' 또는 '정정'만 직접 남길 수 있습니다.")
    when_str = when.isoformat() if isinstance(when, date) else str(when)
    try:
        date.fromisoformat(when_str)
    except ValueError:
        raise CrmError("날짜 형식이 올바르지 않습니다.") from None
    with conn:
        if get_customer(conn, customer_id) is None:
            raise CrmError("고객을 찾을 수 없습니다.")
        cur = conn.execute(
            "INSERT INTO history (customer_id, date, content, kind, recorded_at) VALUES (?, ?, ?, ?, ?)",
            (customer_id, when_str, content, kind, _now()),
        )
    return cur.lastrowid


def list_history(conn, customer_id: int) -> list[sqlite3.Row]:
    """최근 것부터 (날짜가 같으면 나중에 적은 것이 위)."""
    return conn.execute(
        "SELECT * FROM history WHERE customer_id = ? ORDER BY date DESC, id DESC",
        (customer_id,),
    ).fetchall()


# ---------------------------------------------------------------- 엑셀

def export_excel(rows) -> bytes:
    """고객 목록을 엑셀 파일 내용(bytes)으로 만든다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "고객목록"
    ws.append(EXCEL_COLUMNS + ["등록일"])
    keys = ["company", "contact", "phone", "email", "status", "memo"]
    for r in rows:
        values = [r[k] for k in keys] + [r["created_at"][:10]]
        ws.append(values)
        for cell in ws[ws.max_row]:
            # '='로 시작하는 글자가 엑셀에서 수식으로 실행되지 않게 글자로 고정
            if isinstance(cell.value, str) and cell.value.startswith("="):
                cell.data_type = "s"
    for col, width in zip("ABCDEFG", [18, 10, 16, 26, 10, 40, 12]):
        ws.column_dimensions[col].width = width
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def find_initial_excel(folder: Path | str = INITIAL_DIR) -> Path | None:
    files = sorted(p for p in Path(folder).glob("*.xlsx") if not p.name.startswith("~$"))
    return files[0] if files else None


def initial_import_done(conn) -> str | None:
    """초기자료를 이미 가져왔으면 그 시각, 아니면 None."""
    row = conn.execute("SELECT value FROM settings WHERE key = ?", (INITIAL_IMPORT_KEY,)).fetchone()
    return row["value"] if row else None


def import_initial_excel(conn, path: Path | str) -> ImportResult:
    """초기자료 엑셀을 한 번만 가져온다. 이미 있는 고객은 건너뛴다."""
    if initial_import_done(conn):
        raise CrmError("초기자료는 이미 가져왔습니다. 처음 한 번만 가져올 수 있습니다.")
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        rows = list(wb.active.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        raise CrmError("엑셀 파일이 비어 있습니다.")
    header = [_clean(h) for h in rows[0]]
    missing = [c for c in ("회사명", "담당자") if c not in header]
    if missing:
        raise CrmError(f"엑셀 첫 줄에 {', '.join(missing)} 칸이 없습니다.")
    idx = {name: header.index(name) for name in EXCEL_COLUMNS if name in header}

    def get(row, name):
        i = idx.get(name)
        return row[i] if i is not None and i < len(row) else None

    result = ImportResult()
    with conn:  # 전부 성공하거나 전부 취소
        for line_no, row in enumerate(rows[1:], start=2):
            if all(v in (None, "") for v in row):
                continue  # 빈 줄
            company, contact = get(row, "회사명"), get(row, "담당자")
            if find_customer(conn, company, contact):
                result.skipped_existing += 1
                continue
            status = _clean(get(row, "상태")) or "신규"
            try:
                _insert_customer(conn, company, contact, get(row, "연락처"), get(row, "이메일"),
                                 status, get(row, "메모"), "초기자료에서 가져옴")
                result.imported += 1
            except CrmError as e:
                result.skipped_invalid += 1
                result.problems.append(f"{line_no}번째 줄: {e}")
        conn.execute("INSERT INTO settings (key, value) VALUES (?, ?)", (INITIAL_IMPORT_KEY, _now()))
    return result
