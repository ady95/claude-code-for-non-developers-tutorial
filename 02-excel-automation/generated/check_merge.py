"""
취합 결과 자동 검사

취합 프로그램(merge_sales.py)을 고친 뒤 이 검사를 돌리면,
"받은파일" 폴더의 자료로 취합을 실제로 실행해 아래 기준값과 같은지 비교한다.

- 취합 결과 파일은 컴퓨터의 임시 폴더에 만들었다가 검사가 끝나면 지운다.
- "결과" 폴더, "실행기록.txt", "받은파일" 폴더에는 아무것도 남기거나 바꾸지 않는다.
  (검사 전후로 이 세 곳을 비교해서 정말 그대로인지도 확인한다)
- 계산은 merge_sales.py를 그대로 불러서 쓴다. 이 파일에는 계산 규칙이 없다.

기준값이 바뀌어야 할 때(예: 받은파일이 바뀐 경우)는 아래 EXPECTED만 고치면 된다.
"""

import sys

sys.dont_write_bytecode = True  # 검사 때문에 폴더에 캐시 파일이 생기지 않게 함

import hashlib
import tempfile
from pathlib import Path

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

import merge_sales  # noqa: E402
from openpyxl import load_workbook  # noqa: E402

# ------------------------------------------------------------------ 기준값
EXPECTED = {
    "전체 줄 수": 62,
    "합계에 넣은 줄 수": 53,
    "제외한 줄 수": 9,
    "제외 - 취소": 3,
    "제외 - 중복": 2,
    "제외 - 금액 불일치": 2,
    "제외 - 값 누락(거래처·금액 빈칸)": 2,
    "전체 합계(원)": 42_910_500,
}

# 기준값의 제외 이유 이름 -> 취합 프로그램의 제외 이유 이름
REASON_MAP = {
    "제외 - 취소": [merge_sales.R_CANCEL],
    "제외 - 중복": [merge_sales.R_DUP],
    "제외 - 금액 불일치": [merge_sales.R_MISMATCH],
    "제외 - 값 누락(거래처·금액 빈칸)": [merge_sales.R_NO_CLIENT, merge_sales.R_NO_AMOUNT],
}

INPUT_DIR = merge_sales.INPUT_DIR
WATCHED = [merge_sales.OUTPUT_DIR, BASE / "실행기록.txt", INPUT_DIR]


# ------------------------------------------------------------------ 폴더 상태 기록
def snapshot(path):
    """파일/폴더 안의 모든 파일 이름과 내용(지문)을 기록한다. 없으면 '없음'."""
    path = Path(path)
    if not path.exists():
        return "없음"
    files = [path] if path.is_file() else sorted(p for p in path.rglob("*") if p.is_file())
    return {str(p.relative_to(path.parent)): hashlib.sha256(p.read_bytes()).hexdigest() for p in files}


def describe_change(before, after):
    if before == "없음" or after == "없음":
        return f"{'없던 것이 생김' if before == '없음' else '사라짐'}"
    added = sorted(set(after) - set(before))
    removed = sorted(set(before) - set(after))
    changed = sorted(k for k in set(before) & set(after) if before[k] != after[k])
    parts = []
    if added:
        parts.append("새로 생긴 파일: " + ", ".join(added))
    if removed:
        parts.append("사라진 파일: " + ", ".join(removed))
    if changed:
        parts.append("내용이 바뀐 파일: " + ", ".join(changed))
    return " / ".join(parts)


# ------------------------------------------------------------------ 검사
def read_summary_sheet(xlsx):
    """저장된 통합 파일의 '요약' 시트를 {항목: 값}으로 읽는다."""
    wb = load_workbook(xlsx, read_only=True, data_only=True)
    try:
        return {str(a).strip(): b for a, b, *_ in wb["요약"].iter_rows(values_only=True) if a}
    finally:
        wb.close()


def actual_values(counts, total_lines, included, excluded, total):
    got = {
        "전체 줄 수": total_lines,
        "합계에 넣은 줄 수": included,
        "제외한 줄 수": excluded,
        "전체 합계(원)": total,
    }
    for label, reasons in REASON_MAP.items():
        got[label] = sum(counts.get(r, 0) for r in reasons)
    return got


def main():
    results = []  # (항목, 기준, 실제, 통과여부)
    problems = []

    before = {str(p): snapshot(p) for p in WATCHED}

    print("취합을 임시 폴더에서 실행합니다...\n")
    with tempfile.TemporaryDirectory(prefix="매출검사_") as tmp:
        try:
            merged = merge_sales.run(INPUT_DIR, tmp, prefix="검사")
        except merge_sales.MergeError as e:
            print(f"\n[검사 실패] 취합이 중간에 멈췄습니다: {e}")
            return 1

        counts = merged["제외이유"]
        unknown = sorted(set(counts) - {r for rs in REASON_MAP.values() for r in rs})
        if unknown:
            problems.append("기준값에 없는 제외 이유가 나왔습니다: "
                            + ", ".join(f"{r} {counts[r]}줄" for r in unknown))

        got = actual_values(counts, merged["전체"], merged["포함"], merged["제외"], merged["합계"])
        for k, exp in EXPECTED.items():
            results.append((k, exp, got[k], got[k] == exp))

        # 저장된 엑셀 파일의 '요약' 시트도 같은 숫자인지 확인
        sheet = read_summary_sheet(merged["결과파일"])
        sheet_counts = {k.strip().lstrip("-").strip(): v for k, v in sheet.items() if k.startswith("-") or k.startswith(" ")}
        sheet_got = actual_values(sheet_counts, sheet.get("전체 줄 수"), sheet.get("합계에 넣은 줄 수"),
                                  sheet.get("제외한 줄 수"), sheet.get("전체 합계(원)"))
        sheet_diff = [k for k in EXPECTED if sheet_got[k] != EXPECTED[k]]
        results.append(("저장된 엑셀 '요약' 시트도 같은 숫자", "일치",
                        "일치" if not sheet_diff else "다름: " + ", ".join(sheet_diff), not sheet_diff))

    # 결과 폴더 / 실행기록.txt / 받은파일이 그대로인지 확인
    for p in WATCHED:
        after = snapshot(p)
        same = after == before[str(p)]
        results.append((f"'{Path(p).name}' 그대로 유지", "변화 없음",
                        "변화 없음" if same else describe_change(before[str(p)], after), same))

    # ---------------------------------------------------------- 결과 표시
    def fmt(v):
        return f"{v:,}" if isinstance(v, (int, float)) and not isinstance(v, bool) else str(v)

    print("\n" + "=" * 72)
    print(" 검사 결과")
    print("=" * 72)
    for name, exp, act, ok in results:
        mark = "통과" if ok else "실패"
        print(f" [{mark}] {name:<30} 기준 {fmt(exp):>12}   실제 {fmt(act)}")
    for msg in problems:
        print(f" [실패] {msg}")
    print("=" * 72)

    failed = [r for r in results if not r[3]] + problems
    if failed:
        print(f" 실패한 항목이 {len(failed)}개 있습니다. 위에서 [실패] 줄을 확인해 주세요.")
        return 1
    print(f" 모든 항목({len(results)}개)을 통과했습니다.")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:
        print(f"\n[검사 오류] 예상하지 못한 문제가 생겼습니다: {e}")
        sys.exit(1)
