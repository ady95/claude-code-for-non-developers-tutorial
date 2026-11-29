"""연습용 매출 엑셀 파일을 만듭니다. (「비개발자를 위한 Claude Code 따라하기」 프로젝트 2)

'받은파일' 폴더를 만들고, 영업 담당자 다섯 명이 보낸 것처럼 꾸민 엑셀 파일 5개를 넣습니다.
담당자 이름, 거래처, 금액은 모두 지어낸 것입니다.
검증 연습을 위해 일부러 문제 있는 줄을 섞어 두었습니다. 어떤 줄인지는 README.md 의 기준값에 있습니다.

openpyxl 이 필요합니다.  설치: python -m pip install openpyxl

사용 예:
    python make_sample.py            # 현재 폴더에 '받은파일' 을 만듭니다
    python make_sample.py 다른폴더
"""
import random
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook

REPS = ["김하늘", "이바다", "박나무", "최구름", "정노을"]
CUSTOMERS = ["가나상사", "다라물산", "마바유통", "사아전자", "자차식품", "카타건설"]
PRODUCTS = {
    "복사용지 A4": 25000,
    "토너 카트리지": 89000,
    "사무용 의자": 120000,
    "파일 박스": 3500,
    "모니터 받침대": 32000,
    "화이트보드": 150000,
}
ROWS_PER_REP = 12
HEADER = ["거래번호", "거래일", "거래처", "상품", "수량", "단가", "금액", "상태"]
# 정노을 담당자의 파일만 열 순서가 다릅니다. 실제 업무에서 흔한 상황입니다.
HEADER_OTHER_ORDER = ["거래일", "거래번호", "상품", "거래처", "단가", "수량", "금액", "상태"]

CANCELLED = {"T-11-007", "T-11-026", "T-11-044"}
WRONG_AMOUNT = {"T-11-015": 10000, "T-11-052": -27000}
MISSING_CUSTOMER = {"T-11-033"}
MISSING_AMOUNT = {"T-11-020"}
# (원래 담당자의 거래번호, 같은 거래를 또 적어 낸 담당자)
DUPLICATED = [("T-11-004", "이바다"), ("T-11-030", "최구름")]


def build_rows():
    """담당자별 거래 목록을 만듭니다. 실행할 때마다 같은 자료가 나옵니다."""
    rng = random.Random(202611)
    rows = {rep: [] for rep in REPS}
    number = 1
    for rep in REPS:
        for _ in range(ROWS_PER_REP):
            product = rng.choice(list(PRODUCTS))
            price = PRODUCTS[product]
            qty = rng.randint(1, 20)
            rows[rep].append({
                "거래번호": f"T-11-{number:03d}",
                "거래일": date(2026, 11, rng.randint(2, 27)),
                "거래처": rng.choice(CUSTOMERS),
                "상품": product,
                "수량": qty,
                "단가": price,
                "금액": qty * price,
                "상태": "완료",
            })
            number += 1
    by_number = {row["거래번호"]: row for rep in REPS for row in rows[rep]}
    for no in CANCELLED:
        by_number[no]["상태"] = "취소"
    for no, delta in WRONG_AMOUNT.items():
        by_number[no]["금액"] += delta
    for no in MISSING_CUSTOMER:
        by_number[no]["거래처"] = None
    for no in MISSING_AMOUNT:
        by_number[no]["금액"] = None
    for no, other_rep in DUPLICATED:
        rows[other_rep].append(dict(by_number[no]))
    for rep in REPS:
        rows[rep].sort(key=lambda row: (row["거래일"], row["거래번호"]))
    return rows


def baseline(rows):
    """규칙대로 계산한 기준값을 구합니다. (파일 이름순으로 읽고, 먼저 나온 거래를 남깁니다)"""
    seen = set()
    result = {"전체 줄": 0, "합계에 넣은 줄": 0, "취소": [], "중복": [], "금액 불일치": [],
              "값 누락": [], "거래처별": {}, "상품별": {}, "담당자별": {}, "전체 합계": 0}
    for rep in sorted(REPS):
        for row in rows[rep]:
            result["전체 줄"] += 1
            no = row["거래번호"]
            if no in seen:
                result["중복"].append(f"{no}({rep})")
                continue
            seen.add(no)
            if row["상태"] == "취소":
                result["취소"].append(no)
                continue
            if row["거래처"] is None or row["금액"] is None:
                result["값 누락"].append(no)
                continue
            if row["금액"] != row["수량"] * row["단가"]:
                result["금액 불일치"].append(no)
                continue
            result["합계에 넣은 줄"] += 1
            result["전체 합계"] += row["금액"]
            for key, name in (("거래처별", row["거래처"]), ("상품별", row["상품"]), ("담당자별", rep)):
                result[key][name] = result[key].get(name, 0) + row["금액"]
    return result


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    folder = Path(sys.argv[1] if len(sys.argv) > 1 else "받은파일")
    if folder.exists() and any(folder.iterdir()):
        print(f"'{folder}' 폴더가 이미 있고 비어 있지 않습니다. 다른 이름을 쓰거나 폴더를 비운 뒤 다시 실행하세요.")
        return 1
    folder.mkdir(parents=True, exist_ok=True)
    rows = build_rows()
    for rep in REPS:
        header = HEADER_OTHER_ORDER if rep == "정노을" else HEADER
        book = Workbook()
        sheet = book.active
        sheet.title = "11월"
        sheet.append(header)
        for row in rows[rep]:
            sheet.append([row[name] for name in header])
        for cells in sheet.iter_rows(min_row=2):
            for cell in cells:
                if isinstance(cell.value, date):
                    cell.number_format = "yyyy-mm-dd"
        book.save(folder / f"매출_{rep}.xlsx")
    print(f"'{folder}' 폴더에 엑셀 파일 {len(REPS)}개를 만들었습니다.")
    if "--baseline" in sys.argv:
        result = baseline(rows)
        for key, value in result.items():
            if isinstance(value, dict):
                print(f"[{key}]")
                for name in sorted(value):
                    print(f"  {name}: {value[name]:,}")
            else:
                print(f"{key}: {value:,}" if isinstance(value, int) else f"{key}: {value}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
