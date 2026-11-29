"""매출 대시보드의 '계산' 부분.

화면에 보이는 모든 숫자(전체 매출, 건수, 평균, 거래처별·상품별·담당자별 합계,
일자별 합계)는 이 파일의 함수로만 계산합니다. 화면(app.py)은 이 결과를 그리기만 합니다.
검사(test_calc.py)도 이 파일의 함수를 그대로 불러서 확인합니다.

업무 규칙 (CLAUDE.md)
- 금액 단위는 원.
- 입력은 매출 취합 프로그램이 만든 통합 결과 엑셀 파일의 "통합" 시트.
- 거래는 이미 검증을 거쳤으므로 여기서 추가로 빼거나 고치지 않는다.
  (단, 시트 맨 아래의 빈 줄과 "합계" 줄은 거래가 아니므로 읽을 때 건너뛴다.)
"""

from __future__ import annotations

import io
from dataclasses import dataclass, field
from datetime import date

import pandas as pd

SHEET_NAME = "통합"

# 대시보드가 동작하려면 반드시 있어야 하는 열
REQUIRED_COLUMNS = ["거래일", "거래처", "상품", "담당자", "금액"]

# 거래 목록 표에 보여 줄 열의 순서 (파일에 있는 것만 보여 줌)
DISPLAY_COLUMNS = ["거래일", "거래번호", "거래처", "상품", "담당자", "수량", "단가", "금액", "상태"]

# 거래처·상품·담당자 칸이 비어 있을 때 대신 보여 줄 이름 (그 거래도 빼지 않기 위해)
BLANK_LABEL = "(비어 있음)"


class InputFileError(Exception):
    """올린 파일에 문제가 있을 때 사용자에게 보여 줄 안내 문장을 담는 오류."""


@dataclass
class LoadResult:
    data: pd.DataFrame
    notes: list[str] = field(default_factory=list)  # 화면에 보여 줄 참고 안내


# ---------------------------------------------------------------- 파일 읽기

def load_sales(file) -> LoadResult:
    """엑셀 파일(경로 또는 올린 파일)에서 "통합" 시트를 읽어 거래 표로 돌려줍니다.

    문제가 있으면 InputFileError 를 일으키며, 그 안의 문장이 그대로 화면 안내가 됩니다.
    원본 파일은 읽기만 하고 고치지 않습니다.
    """
    try:
        book = pd.ExcelFile(file, engine="openpyxl")
    except Exception:
        raise InputFileError(
            "엑셀 파일(.xlsx)을 열 수 없습니다. 매출 취합 프로그램이 만든 통합 결과 파일이 맞는지 확인해 주세요."
        )

    sheet_names = [str(s) for s in book.sheet_names]
    if SHEET_NAME not in sheet_names:
        raise InputFileError(
            f'이 파일에는 "{SHEET_NAME}" 시트가 없습니다. '
            f"(파일에 있는 시트: {', '.join(sheet_names) or '없음'}) "
            "매출 취합 프로그램이 만든 통합 결과 파일을 올려 주세요."
        )

    raw = pd.read_excel(book, sheet_name=SHEET_NAME, dtype=object)
    raw.columns = [str(c).strip() for c in raw.columns]

    missing = [c for c in REQUIRED_COLUMNS if c not in raw.columns]
    if missing:
        raise InputFileError(
            f'"{SHEET_NAME}" 시트 첫 줄(제목줄)에 꼭 필요한 열이 없습니다: {", ".join(missing)}. '
            f"필요한 열: {', '.join(REQUIRED_COLUMNS)}"
        )

    df = _drop_non_transaction_rows(raw)
    notes: list[str] = []

    # 금액: 숫자로 바꿀 수 없는 값이 있으면 계산이 틀리므로 안내하고 멈춤
    amount = pd.to_numeric(df["금액"], errors="coerce")
    bad_amount = df.index[amount.isna()]
    if len(bad_amount):
        rows = ", ".join(str(i + 2) for i in bad_amount[:10])  # +2: 제목줄 1줄 + 0부터 세는 번호
        raise InputFileError(
            f'"금액" 열에 숫자가 아니거나 비어 있는 칸이 있습니다 (엑셀 행 번호: {rows}). '
            "통합 결과 파일이 맞는지 확인해 주세요."
        )
    df["금액"] = amount

    # 거래일: 날짜로 바꿀 수 없는 값이 있으면 안내하고 멈춤
    when = pd.to_datetime(df["거래일"], errors="coerce")
    bad_date = df.index[when.isna()]
    if len(bad_date):
        rows = ", ".join(str(i + 2) for i in bad_date[:10])
        raise InputFileError(
            f'"거래일" 열에 날짜가 아니거나 비어 있는 칸이 있습니다 (엑셀 행 번호: {rows}). '
            "통합 결과 파일이 맞는지 확인해 주세요."
        )
    df["거래일"] = when.dt.normalize()

    # 거래처·상품·담당자가 비어 있어도 거래는 빼지 않고 "(비어 있음)"으로 보여 줌
    for col in ["거래처", "상품", "담당자"]:
        blank = df[col].isna() | (df[col].astype(str).str.strip() == "")
        if blank.any():
            notes.append(f'"{col}" 칸이 비어 있는 거래 {int(blank.sum())}건은 "{BLANK_LABEL}"으로 표시합니다.')
        df[col] = df[col].where(~blank, BLANK_LABEL).astype(str).str.strip()

    if df.empty:
        raise InputFileError(f'"{SHEET_NAME}" 시트에 거래가 한 건도 없습니다.')

    # 파일에 적힌 "합계" 줄이 있으면 우리가 계산한 합계와 맞는지 확인해서 알려 줌
    file_total = _find_file_total(raw)
    if file_total is not None and file_total != df["금액"].sum():
        notes.append(
            f"참고: 파일 맨 아래 합계 줄({file_total:,.0f}원)과 거래를 더한 값({df['금액'].sum():,.0f}원)이 다릅니다."
        )

    return LoadResult(data=df.reset_index(drop=True), notes=notes)


def _is_total_row(row: pd.Series) -> bool:
    """시트 맨 아래의 '합계' 줄인지: 어느 칸에 '합계'라고 적혀 있고 거래일·거래처가 비어 있는 줄."""
    has_label = any(isinstance(v, str) and v.strip() == "합계" for v in row.values)
    return has_label and pd.isna(row["거래일"]) and pd.isna(row["거래처"])


def _drop_non_transaction_rows(raw: pd.DataFrame) -> pd.DataFrame:
    """완전히 빈 줄과 '합계' 줄만 건너뜁니다. 거래 줄은 하나도 빼지 않습니다."""
    empty = raw.isna().all(axis=1)
    total = raw.apply(_is_total_row, axis=1) if len(raw) else empty
    return raw[~empty & ~total].copy()


def _find_file_total(raw: pd.DataFrame):
    for _, row in raw.iterrows():
        if _is_total_row(row):
            value = pd.to_numeric(pd.Series([row["금액"]]), errors="coerce").iloc[0]
            return None if pd.isna(value) else value
    return None


# ---------------------------------------------------------------- 걸러 보기

def filter_sales(
    df: pd.DataFrame,
    start: date | None = None,
    end: date | None = None,
    clients: list[str] | None = None,
    products: list[str] | None = None,
    reps: list[str] | None = None,
) -> pd.DataFrame:
    """조건에 맞는 거래만 남깁니다. 비워 둔 조건(None 또는 빈 목록)은 '전체'를 뜻합니다.
    기간은 시작일과 종료일을 모두 포함합니다."""
    keep = pd.Series(True, index=df.index)
    if start is not None:
        keep &= df["거래일"] >= pd.Timestamp(start)
    if end is not None:
        keep &= df["거래일"] <= pd.Timestamp(end)
    if clients:
        keep &= df["거래처"].isin(clients)
    if products:
        keep &= df["상품"].isin(products)
    if reps:
        keep &= df["담당자"].isin(reps)
    return df[keep]


# ---------------------------------------------------------------- 숫자 계산

def summarize(df: pd.DataFrame) -> dict:
    """맨 위 세 숫자: 전체 매출, 거래 건수, 평균 거래 금액(원 단위 반올림)."""
    total = int(df["금액"].sum())
    count = int(len(df))
    average = round(total / count) if count else 0
    return {"전체 매출": total, "거래 건수": count, "평균 거래 금액": average}


def sales_by(df: pd.DataFrame, column: str) -> pd.DataFrame:
    """거래처별/상품별/담당자별 매출 합계·건수·비중 표 (매출 큰 순)."""
    grouped = (
        df.groupby(column, sort=False)["금액"]
        .agg(["sum", "count"])
        .rename(columns={"sum": "매출", "count": "거래 건수"})
        .reset_index()
        .sort_values(["매출", column], ascending=[False, True])
        .reset_index(drop=True)
    )
    grouped["매출"] = grouped["매출"].astype("int64")
    total = grouped["매출"].sum()
    grouped["비중(%)"] = (grouped["매출"] / total * 100).round(1) if total else 0.0
    return grouped


def daily_sales(df: pd.DataFrame) -> pd.DataFrame:
    """일자별 매출 합계. 거래가 없는 날도 0원으로 넣어서 추이가 끊기지 않게 합니다."""
    if df.empty:
        return pd.DataFrame({"거래일": pd.Series(dtype="datetime64[ns]"), "매출": pd.Series(dtype="int64")})
    per_day = df.groupby("거래일")["금액"].sum()
    all_days = pd.date_range(per_day.index.min(), per_day.index.max(), freq="D")
    per_day = per_day.reindex(all_days, fill_value=0).astype("int64")
    return pd.DataFrame({"거래일": all_days, "매출": per_day.values})


def transaction_list(df: pd.DataFrame) -> pd.DataFrame:
    """거래 목록 표 (거래일 순). 파일에 있는 열만 보여 줍니다."""
    cols = [c for c in DISPLAY_COLUMNS if c in df.columns]
    sort_cols = [c for c in ["거래일", "거래번호"] if c in df.columns]
    return df.sort_values(sort_cols, kind="stable")[cols].reset_index(drop=True)


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    """걸러 본 거래 목록을 엑셀 파일 내용으로 만듭니다 (컴퓨터 메모리 안에서만 만들고 저장하지 않음)."""
    out = transaction_list(df).copy()
    out["거래일"] = out["거래일"].dt.date
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        out.to_excel(writer, sheet_name="거래 목록", index=False)
        sheet = writer.sheets["거래 목록"]
        for i, col in enumerate(out.columns, start=1):
            letter = sheet.cell(row=1, column=i).column_letter
            sheet.column_dimensions[letter].width = 14
            if col in ("수량", "단가", "금액"):
                for cell in sheet[letter][1:]:
                    cell.number_format = "#,##0"
            if col == "거래일":
                for cell in sheet[letter][1:]:
                    cell.number_format = "yyyy-mm-dd"
        sheet.freeze_panes = "A2"
    return buffer.getvalue()
