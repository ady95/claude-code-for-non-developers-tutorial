"""
11월 매출 취합 프로그램

- "받은파일" 폴더의 엑셀 파일(매출_이름.xlsx)을 모두 읽어 하나로 합친다.
- CLAUDE.md의 업무 규칙에 따라 합계에 넣을 거래와 제외할 거래를 나눈다.
- 결과는 "결과" 폴더에 새 엑셀 파일로 저장한다. (원본은 읽기만 한다)
- 2026-11-30 Hook 동작 확인용으로 한 줄 추가
"""

import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
INPUT_DIR = BASE / "받은파일"
OUTPUT_DIR = BASE / "결과"

# 파일 안에서 찾아야 하는 열 이름 (순서는 파일마다 달라도 됨)
COLUMNS = ["거래번호", "거래일", "거래처", "상품", "수량", "단가", "금액", "상태"]

# 제외 이유 (한 줄에 여러 문제가 있으면 위에 있는 이유를 대표 이유로 씀)
R_CANCEL = "취소된 거래"
R_NO_CLIENT = "거래처 비어 있음"
R_NO_AMOUNT = "금액 비어 있음"
R_MISMATCH = "금액이 수량×단가와 다름"
R_DUP = "중복 거래번호"
REASON_ORDER = [R_CANCEL, R_NO_CLIENT, R_NO_AMOUNT, R_MISMATCH, R_DUP]


def is_blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def to_number(v):
    """숫자로 바꿀 수 있으면 바꾸고, 아니면 None."""
    if is_blank(v):
        return None
    if isinstance(v, (int, float)):
        return v
    try:
        return float(str(v).replace(",", "").replace("원", "").strip())
    except ValueError:
        return None


def read_file(path):
    """엑셀 파일 하나를 읽어 줄 목록을 돌려준다."""
    name = path.stem.split("_", 1)[1] if "_" in path.stem else path.stem
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(rows, [])]

    missing = [c for c in COLUMNS if c not in header]
    if missing:
        wb.close()
        raise ValueError(f"{path.name} 파일에 다음 열이 없습니다: {', '.join(missing)}")
    pos = {c: header.index(c) for c in COLUMNS}

    result = []
    for excel_row, values in enumerate(rows, start=2):  # 1행은 제목줄
        values = list(values) + [None] * (len(header) - len(values))
        if all(is_blank(v) for v in values):
            continue  # 완전히 빈 줄은 거래가 아니므로 건너뜀
        rec = {c: values[pos[c]] for c in COLUMNS}
        rec["담당자"] = name
        rec["파일"] = path.name
        rec["행"] = excel_row
        result.append(rec)
    wb.close()
    return result


def classify(records):
    """규칙에 따라 합계 포함/제외로 나눈다."""
    included, excluded = [], []
    seen = {}  # 거래번호 -> 처음 나온 위치
    for rec in records:
        reasons = []
        if str(rec["상태"] or "").strip() == "취소":
            reasons.append(R_CANCEL)
        if is_blank(rec["거래처"]):
            reasons.append(R_NO_CLIENT)

        amount = to_number(rec["금액"])
        qty, price = to_number(rec["수량"]), to_number(rec["단가"])
        if amount is None:
            reasons.append(R_NO_AMOUNT)
        elif qty is None or price is None or abs(qty * price - amount) > 0.5:
            reasons.append(R_MISMATCH)

        no = str(rec["거래번호"] or "").strip()
        dup_note = ""
        if no:
            if no in seen:
                reasons.append(R_DUP)
                dup_note = f"먼저 나온 곳: {seen[no]}"
            else:
                seen[no] = f"{rec['파일']} {rec['행']}행"

        if reasons:
            rec["제외 이유"] = reasons[0]
            others = reasons[1:]
            note = []
            if others:
                note.append("다른 문제도 있음: " + ", ".join(others))
            if dup_note:
                note.append(dup_note)
            if R_MISMATCH in reasons and qty is not None and price is not None:
                note.append(f"수량×단가 = {qty * price:,.0f}원")
            rec["참고"] = " / ".join(note)
            excluded.append(rec)
        else:
            rec["금액"] = amount
            included.append(rec)
    return included, excluded


def write_sheet(ws, headers, rows, money_cols=(), date_cols=()):
    ws.append(headers)
    for r in rows:
        ws.append([r.get(h) for h in headers])
    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="DDEBF7")
    for cell in ws[1]:
        cell.font = bold
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")
    for i, h in enumerate(headers, start=1):
        col = get_column_letter(i)
        width = max([len(str(h))] + [len(str(r.get(h) or "")) for r in rows]) * 1.6 + 2
        ws.column_dimensions[col].width = min(max(width, 8), 60)
        for cell in ws[col][1:]:
            if h in money_cols:
                cell.number_format = "#,##0"
            if h in date_cols:
                cell.number_format = "yyyy-mm-dd"
    ws.freeze_panes = "A2"


class MergeError(Exception):
    """취합을 계속할 수 없는 문제 (보고서를 만들면 안 되는 경우)."""


def run(input_dir=INPUT_DIR, output_dir=OUTPUT_DIR, prefix="11월"):
    """취합을 실행하고 결과 숫자를 돌려준다. 문제가 있으면 MergeError를 낸다."""
    input_dir, output_dir = Path(input_dir), Path(output_dir)
    if not input_dir.is_dir():
        raise MergeError(f"받은 파일 폴더를 찾을 수 없습니다: {input_dir}")
    files = sorted(p for p in input_dir.glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        raise MergeError(f'"{input_dir}" 폴더에 엑셀 파일이 없습니다.')

    records = []
    for f in files:  # 파일 이름순으로 읽음 (중복 판단 기준)
        try:
            rows = read_file(f)
        except PermissionError:
            raise MergeError(f"{f.name} 파일을 열 수 없습니다. 엑셀에서 열려 있으면 닫고 다시 실행해 주세요.")
        except ValueError as e:
            raise MergeError(str(e))
        except Exception as e:
            raise MergeError(f"{f.name} 파일을 읽는 중 문제가 생겼습니다: {e}")
        print(f"  읽음: {f.name}  ({len(rows)}줄)")
        records.extend(rows)

    included, excluded = classify(records)
    total = sum(r["금액"] for r in included)

    wb = Workbook()
    ws = wb.active
    ws.title = "통합"
    main_cols = ["담당자"] + COLUMNS + ["파일", "행"]
    write_sheet(ws, main_cols, included, money_cols={"수량", "단가", "금액"}, date_cols={"거래일"})
    ws.append([])
    ws.append(["합계"] + [None] * (main_cols.index("금액") - 1) + [total])
    ws.cell(ws.max_row, 1).font = Font(bold=True)
    ws.cell(ws.max_row, main_cols.index("금액") + 1).font = Font(bold=True)
    ws.cell(ws.max_row, main_cols.index("금액") + 1).number_format = "#,##0"

    ws2 = wb.create_sheet("제외목록")
    ex_cols = ["제외 이유", "파일", "행", "담당자"] + COLUMNS + ["참고"]
    write_sheet(ws2, ex_cols, excluded, money_cols={"수량", "단가", "금액"}, date_cols={"거래일"})

    counts = Counter(r["제외 이유"] for r in excluded)
    ws3 = wb.create_sheet("요약")
    summary = [
        ("항목", "값"),
        ("읽은 파일 수", len(files)),
        ("전체 줄 수", len(records)),
        ("합계에 넣은 줄 수", len(included)),
        ("제외한 줄 수", len(excluded)),
    ]
    summary += [(f"  - {reason}", counts.get(reason, 0)) for reason in REASON_ORDER]
    summary += [("전체 합계(원)", total), ("", ""),
                ("※ 한 줄에 문제가 여러 개면 위 순서에서 먼저 나오는 이유 하나로만 셉니다.", ""),
                ("※ \"행\"은 원본 엑셀 파일의 행 번호입니다 (1행은 제목줄).", ""),
                ("만든 시각", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))]
    for row in summary:
        ws3.append(list(row))
    for cell in ws3[1]:
        cell.font = Font(bold=True)
    ws3.column_dimensions["A"].width = 34
    ws3.column_dimensions["B"].width = 20
    for row in ws3.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].number_format = "#,##0"
        row[0].alignment = Alignment(horizontal="right")

    output_dir.mkdir(parents=True, exist_ok=True)
    out = output_dir / f"{prefix}_매출_통합_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(out)

    print()
    print("========== 요약 ==========")
    for label, value in summary[1:-4]:
        print(f"{label:<24} {value:>14,}" if isinstance(value, (int, float)) else label)
    print("==========================")
    print(f"저장한 파일: {out}")
    return {
        "파일수": len(files), "전체": len(records), "포함": len(included),
        "제외": len(excluded), "합계": total, "제외이유": dict(counts),
        "포함목록": included, "결과파일": out,
    }


def main():
    try:
        run()
    except MergeError as e:
        print(f"\n[문제] {e}")
        return 1
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:  # 오류가 나도 창이 바로 닫히지 않게 메시지를 보여 줌
        print(f"\n[오류] {e}")
        sys.exit(1)
