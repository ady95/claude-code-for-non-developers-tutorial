"""연습용 견적 자료를 만듭니다. (「비개발자를 위한 Claude Code 따라하기」 프로젝트 3)

'입력자료' 폴더를 만들고 엑셀 파일 2개를 넣습니다.
- 견적요청.xlsx  : 견적번호, 거래처, 상품, 수량, 단가  (견적 3건, 품목 9줄)
- 거래처정보.xlsx: 거래처, 사업자등록번호, 담당자, 주소
회사 이름, 번호, 주소는 모두 지어낸 것입니다.

openpyxl 이 필요합니다.  설치: python -m pip install openpyxl

사용 예:
    python make_sample.py
    python make_sample.py --baseline     # 기준값도 함께 보여 줍니다
"""
import sys
from pathlib import Path

from openpyxl import Workbook

REQUESTS = [
    ("Q-2026-031", "가나상사", "복사용지 A4", 10, 25000),
    ("Q-2026-031", "가나상사", "토너 카트리지", 2, 89000),
    ("Q-2026-031", "가나상사", "파일 박스", 30, 3500),
    ("Q-2026-032", "다라물산", "볼펜 세트", 3, 1255),
    ("Q-2026-032", "다라물산", "사무용 의자", 4, 120000),
    ("Q-2026-033", "마바유통", "화이트보드", 1, 150000),
    ("Q-2026-033", "마바유통", "모니터 받침대", 6, 32000),
    ("Q-2026-033", "마바유통", "복사용지 A4", 15, 25000),
    ("Q-2026-033", "마바유통", "메모지", 11, 990),
]
CUSTOMERS = [
    ("가나상사", "000-00-00001", "구매팀 담당자", "가상시 예시구 연습로 1"),
    ("다라물산", "000-00-00002", "총무팀 담당자", "가상시 예시구 연습로 2"),
    ("마바유통", "000-00-00003", "관리팀 담당자", "가상시 예시구 연습로 3"),
]


def baseline():
    """부가세는 견적 한 건의 공급가액 합계에 10%를 곱하고 원 미만을 버립니다."""
    totals = {}
    for no, customer, _item, qty, price in REQUESTS:
        entry = totals.setdefault(no, {"거래처": customer, "공급가액": 0})
        entry["공급가액"] += qty * price
    for entry in totals.values():
        entry["부가세"] = entry["공급가액"] * 10 // 100
        entry["합계"] = entry["공급가액"] + entry["부가세"]
    return totals


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    folder = Path(args[0] if args else "입력자료")
    if folder.exists() and any(folder.iterdir()):
        print(f"'{folder}' 폴더가 이미 있고 비어 있지 않습니다. 다른 이름을 쓰거나 폴더를 비운 뒤 다시 실행하세요.")
        return 1
    folder.mkdir(parents=True, exist_ok=True)

    book = Workbook()
    sheet = book.active
    sheet.title = "견적요청"
    sheet.append(["견적번호", "거래처", "상품", "수량", "단가"])
    for row in REQUESTS:
        sheet.append(list(row))
    book.save(folder / "견적요청.xlsx")

    book = Workbook()
    sheet = book.active
    sheet.title = "거래처"
    sheet.append(["거래처", "사업자등록번호", "담당자", "주소"])
    for row in CUSTOMERS:
        sheet.append(list(row))
    book.save(folder / "거래처정보.xlsx")

    print(f"'{folder}' 폴더에 견적요청.xlsx 와 거래처정보.xlsx 를 만들었습니다.")
    if "--baseline" in sys.argv:
        for no, entry in baseline().items():
            print(f"{no} {entry['거래처']}: 공급가액 {entry['공급가액']:,} / "
                  f"부가세 {entry['부가세']:,} / 합계 {entry['합계']:,}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
