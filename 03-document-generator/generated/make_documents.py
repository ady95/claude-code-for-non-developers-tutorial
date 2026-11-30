# -*- coding: utf-8 -*-
"""
견적서·거래명세서 자동 작성 프로그램

  입력: 입력자료/견적요청.xlsx, 입력자료/거래처정보.xlsx  (읽기만 하고 절대 수정하지 않음)
  출력: 발행문서/견적서_<견적번호>_<거래처>.xlsx
        발행문서/거래명세서_<견적번호>_<거래처>.xlsx

업무 규칙(CLAUDE.md)
  품목 금액 = 수량 × 단가
  공급가액 = 견적 한 건의 품목 금액 합계
  부가세   = 공급가액의 10%, 원 미만 버림 (합계에 한 번만 계산)
  합계     = 공급가액 + 부가세
  유효기간 = 작성일로부터 30일
"""
import datetime
import re
import sys
from collections import OrderedDict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ---------------------------------------------------------------- 설정
BASE = Path(__file__).resolve().parent
INPUT_DIR = BASE / "입력자료"
OUTPUT_DIR = BASE / "발행문서"
REQUEST_FILE = INPUT_DIR / "견적요청.xlsx"
CUSTOMER_FILE = INPUT_DIR / "거래처정보.xlsx"

SUPPLIER = {
    "상호": "예시사무용품",
    "사업자등록번호": "000-00-00000",
    "주소": "가상시 예시구 연습로 100",
    "담당": "영업지원팀",
}
VALID_DAYS = 30


class InputError(Exception):
    """입력 파일 자체에 문제가 있어 진행할 수 없을 때"""


# ---------------------------------------------------------------- 계산
def calc_vat(supply: int) -> int:
    """부가세: 공급가액의 10%, 원 미만 버림 (정수 연산으로 오차 없이)"""
    return supply // 10


_DIGITS = ["", "일", "이", "삼", "사", "오", "육", "칠", "팔", "구"]
_SMALL = ["천", "백", "십", ""]
_BIG = ["", "만", "억", "조", "경"]


def to_korean_amount(n: int) -> str:
    """123000 -> '일십이만삼천'  (숫자 1도 '일'로 적는 공문서식 표기)"""
    if n == 0:
        return "영"
    if n < 0:
        return "마이너스 " + to_korean_amount(-n)
    groups = []
    while n > 0:
        groups.append(n % 10000)
        n //= 10000
    parts = []
    for idx in range(len(groups) - 1, -1, -1):
        g = groups[idx]
        if g == 0:
            continue
        s = ""
        for pos, d in enumerate(f"{g:04d}"):
            d = int(d)
            if d:
                s += _DIGITS[d] + _SMALL[pos]
        parts.append(s + _BIG[idx])
    return "".join(parts)


def korean_total_text(n: int) -> str:
    return f"금 {to_korean_amount(n)} 원정"


# ---------------------------------------------------------------- 입력 읽기
def _clean(v):
    if isinstance(v, str):
        v = v.strip()
        return v if v else None
    return v


def read_table(path: Path, required: list[str]) -> list[dict]:
    """첫 번째 시트를 읽어, 첫 줄 제목을 기준으로 각 줄을 {제목: 값} 형태로 돌려준다."""
    if not path.exists():
        raise InputError(f"파일을 찾을 수 없습니다: {path.relative_to(BASE)}")
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise InputError(f"파일이 다른 프로그램에서 열려 있어 읽을 수 없습니다: {path.name}")
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        raise InputError(f"{path.name} 파일이 비어 있습니다.")
    header = [_clean(h) for h in rows[0]]
    missing = [c for c in required if c not in header]
    if missing:
        raise InputError(
            f"{path.name} 첫 줄에 '{', '.join(missing)}' 제목이 없습니다. "
            f"(현재 제목: {', '.join(str(h) for h in header if h)})"
        )
    result = []
    for line_no, r in enumerate(rows[1:], start=2):
        rec = {h: _clean(r[i]) if i < len(r) else None for i, h in enumerate(header) if h}
        if all(v is None for v in rec.values()):
            continue  # 빈 줄은 건너뜀
        rec["_줄"] = line_no
        result.append(rec)
    return result


def to_int(v):
    """숫자로 바꿀 수 있으면 정수로, 아니면 None. '1,200' 같은 글자도 허용."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else None
    if isinstance(v, str):
        s = v.replace(",", "").replace("원", "").strip()
        if re.fullmatch(r"-?\d+(\.0+)?", s):
            return int(float(s))
    return None


def load_customers() -> dict:
    customers = {}
    for rec in read_table(CUSTOMER_FILE, ["거래처", "사업자등록번호", "담당자", "주소"]):
        name = rec["거래처"]
        if name and name not in customers:
            customers[name] = rec
    return customers


def load_quotes() -> "OrderedDict[str, dict]":
    """견적번호별로 품목을 묶는다. 입력 순서를 유지한다."""
    quotes: "OrderedDict[str, dict]" = OrderedDict()
    for rec in read_table(REQUEST_FILE, ["견적번호", "거래처", "상품", "수량", "단가"]):
        qno = rec["견적번호"]
        if qno is None:
            continue
        qno = str(qno)
        q = quotes.setdefault(qno, {"견적번호": qno, "거래처들": [], "품목": [], "문제": []})
        if rec["거래처"] and rec["거래처"] not in q["거래처들"]:
            q["거래처들"].append(rec["거래처"])
        qty, price = to_int(rec["수량"]), to_int(rec["단가"])
        if not rec["상품"]:
            q["문제"].append(f"{rec['_줄']}번째 줄에 상품명이 비어 있음")
        if qty is None or qty <= 0:
            q["문제"].append(f"{rec['_줄']}번째 줄 수량이 올바른 숫자가 아님({rec['수량']})")
        if price is None or price < 0:
            q["문제"].append(f"{rec['_줄']}번째 줄 단가가 올바른 숫자가 아님({rec['단가']})")
        if qty is not None and price is not None:
            q["품목"].append({"상품": rec["상품"], "수량": qty, "단가": price, "금액": qty * price})
    return quotes


# ---------------------------------------------------------------- 엑셀 서식
THIN = Side(style="thin", color="000000")
MED = Side(style="medium", color="000000")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill("solid", fgColor="D9E1F2")
LABEL_FILL = PatternFill("solid", fgColor="F2F2F2")
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
FONT = "맑은 고딕"
WON = '#,##0'

# 열 폭: A~F (A4 세로 한 장 폭에 맞춘 값)
COL_WIDTHS = {"A": 14, "B": 28, "C": 9, "D": 13, "E": 15, "F": 13}


def _style_range(ws, rng, *, border=BOX, fill=None, font=None, align=None, fmt=None):
    for row in ws[rng]:
        for c in row:
            if border:
                c.border = border
            if fill:
                c.fill = fill
            if font:
                c.font = font
            if align:
                c.alignment = align
            if fmt:
                c.number_format = fmt


def _put(ws, rng, value, **style):
    """범위를 병합하고 값을 넣은 뒤 서식을 적용"""
    first = rng.split(":")[0]
    if ":" in rng:
        ws.merge_cells(rng)
    ws[first] = value
    _style_range(ws, rng if ":" in rng else f"{rng}:{rng}", **style)


def build_document(kind: str, quote: dict, customer: dict, today: datetime.date) -> Workbook:
    """kind: '견적서' 또는 '거래명세서'"""
    f = lambda size=10, bold=False: Font(name=FONT, size=size, bold=bold)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    right = Alignment(horizontal="right", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = kind
    for col, w in COL_WIDTHS.items():
        ws.column_dimensions[col].width = w

    supply, vat, total = quote["공급가액"], quote["부가세"], quote["합계"]

    # 1) 제목
    ws.row_dimensions[1].height = 42
    _put(ws, "A1:F1", " ".join(kind), border=None, font=f(24, True), align=center)
    for c in ws["A1:F1"][0]:
        c.border = Border(bottom=MED)
    ws.row_dimensions[2].height = 8

    # 2) 문서 정보
    r = 3
    info = [("견적번호", quote["견적번호"]), ("작성일", today.strftime("%Y년 %m월 %d일"))]
    if kind == "견적서":
        valid_until = today + datetime.timedelta(days=VALID_DAYS)
        info.append(("유효기간", f"{valid_until:%Y년 %m월 %d일}까지 (작성일로부터 {VALID_DAYS}일)"))
    else:
        info.append(("거래일자", today.strftime("%Y년 %m월 %d일")))
    for label, value in info:
        _put(ws, f"A{r}", label, fill=LABEL_FILL, font=f(10, True), align=center)
        _put(ws, f"B{r}:F{r}", value, font=f(), align=left)
        ws.row_dimensions[r].height = 20
        r += 1
    r += 1

    # 3) 공급받는자(왼쪽) / 공급자(오른쪽)
    _put(ws, f"A{r}:B{r}", "공급받는자", fill=HEAD_FILL, font=f(11, True), align=center)
    _put(ws, f"C{r}:F{r}", "공급자", fill=HEAD_FILL, font=f(11, True), align=center)
    ws.row_dimensions[r].height = 22
    r += 1
    buyer = [
        ("상호", customer["거래처"]),
        ("사업자등록번호", customer["사업자등록번호"]),
        ("담당", customer["담당자"]),
        ("주소", customer["주소"]),
    ]
    seller = [(k, SUPPLIER[k]) for k in ("상호", "사업자등록번호", "담당", "주소")]
    for (bl, bv), (sl, sv) in zip(buyer, seller):
        _put(ws, f"A{r}", bl, fill=LABEL_FILL, font=f(9, True), align=center)
        _put(ws, f"B{r}", bv or "", font=f(), align=left)
        _put(ws, f"C{r}:D{r}", sl, fill=LABEL_FILL, font=f(9, True), align=center)
        _put(ws, f"E{r}:F{r}", sv, font=f(), align=left)
        ws.row_dimensions[r].height = 30 if bl == "주소" else 20
        r += 1
    r += 1

    # 4) 합계 요약 (한글 + 숫자)
    lead = "아래와 같이 견적합니다." if kind == "견적서" else "아래와 같이 거래 내역을 알려 드립니다."
    _put(ws, f"A{r}:F{r}", lead, border=None, font=f(10), align=Alignment(vertical="center"))
    r += 1
    _put(ws, f"A{r}", "합계금액\n(부가세 포함)", fill=TOTAL_FILL, font=f(10, True), align=center)
    _put(ws, f"B{r}:D{r}", korean_total_text(total), fill=TOTAL_FILL, font=f(12, True), align=left)
    _put(ws, f"E{r}:F{r}", f"(₩{total:,})", fill=TOTAL_FILL, font=f(12, True), align=center)
    ws.row_dimensions[r].height = 34
    r += 2

    # 5) 품목표
    _put(ws, f"A{r}", "번호", fill=HEAD_FILL, font=f(10, True), align=center)
    _put(ws, f"B{r}", "상품", fill=HEAD_FILL, font=f(10, True), align=center)
    _put(ws, f"C{r}", "수량", fill=HEAD_FILL, font=f(10, True), align=center)
    _put(ws, f"D{r}", "단가", fill=HEAD_FILL, font=f(10, True), align=center)
    _put(ws, f"E{r}", "금액", fill=HEAD_FILL, font=f(10, True), align=center)
    _put(ws, f"F{r}", "비고", fill=HEAD_FILL, font=f(10, True), align=center)
    ws.row_dimensions[r].height = 22
    r += 1
    MIN_ROWS = 10  # 품목이 적어도 표 모양이 갖춰지도록 빈 줄을 채움
    items = quote["품목"]
    for i in range(max(MIN_ROWS, len(items))):
        it = items[i] if i < len(items) else None
        _put(ws, f"A{r}", i + 1 if it else "", font=f(), align=center)
        _put(ws, f"B{r}", it["상품"] if it else "", font=f(), align=left)
        _put(ws, f"C{r}", it["수량"] if it else None, font=f(), align=right, fmt=WON)
        _put(ws, f"D{r}", it["단가"] if it else None, font=f(), align=right, fmt=WON)
        _put(ws, f"E{r}", it["금액"] if it else None, font=f(), align=right, fmt=WON)
        _put(ws, f"F{r}", "", font=f(), align=center)
        ws.row_dimensions[r].height = 20
        r += 1

    # 6) 공급가액 / 부가세 / 합계
    for label, value, bold, fill in [
        ("공급가액", supply, False, LABEL_FILL),
        ("부가세 (10%)", vat, False, LABEL_FILL),
        ("합계", total, True, TOTAL_FILL),
    ]:
        _put(ws, f"A{r}:D{r}", label, fill=fill, font=f(10, True), align=center)
        _put(ws, f"E{r}", value, fill=fill, font=f(10, bold), align=right, fmt=WON)
        _put(ws, f"F{r}", "원", fill=fill, font=f(10), align=center)
        ws.row_dimensions[r].height = 22
        r += 1
    _put(ws, f"A{r}", "합계 (한글)", fill=TOTAL_FILL, font=f(10, True), align=center)
    _put(ws, f"B{r}:F{r}", f"{korean_total_text(total)} (₩{total:,})", fill=TOTAL_FILL,
         font=f(10, True), align=left)
    ws.row_dimensions[r].height = 22
    r += 2

    # 7) 안내 문구
    notes = ["※ 부가세는 공급가액 합계의 10%이며, 원 미만은 버립니다."]
    if kind == "견적서":
        notes.append(f"※ 본 견적은 {valid_until:%Y년 %m월 %d일}까지 유효합니다.")
    else:
        notes.append("")
        notes.append("인수자 :                              (인)")
    for n in notes:
        _put(ws, f"A{r}:F{r}", n, border=None, font=f(9), align=Alignment(vertical="center"))
        r += 1

    # 8) A4 한 장 인쇄 설정
    ps = ws.page_setup
    ps.paperSize = ws.PAPERSIZE_A4
    ps.orientation = "portrait"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ps.fitToWidth = 1
    ps.fitToHeight = 1
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    ws.print_area = f"A1:F{r - 1}"
    ws.sheet_view.showGridLines = False
    return wb


def safe_filename(s: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", s).strip()


# ---------------------------------------------------------------- 실행
def main() -> int:
    today = datetime.date.today()
    print("=" * 64)
    print(" 견적서·거래명세서 만들기")
    print(f" 작성일: {today:%Y-%m-%d}")
    print("=" * 64)

    try:
        customers = load_customers()
        quotes = load_quotes()
    except InputError as e:
        print(f"\n[중단] {e}")
        return 1

    OUTPUT_DIR.mkdir(exist_ok=True)
    made, skipped, summary = [], [], []

    for qno, q in quotes.items():
        names = q["거래처들"]
        if not names:
            skipped.append((qno, "-", "거래처 이름이 비어 있습니다."))
            continue
        if len(names) > 1:
            skipped.append((qno, "/".join(names),
                            f"한 견적번호에 거래처가 여러 개 적혀 있습니다({', '.join(names)})."))
            continue
        name = names[0]
        if name not in customers:
            skipped.append((qno, name, f"거래처정보.xlsx에 '{name}' 거래처가 없습니다."))
            continue
        if q["문제"]:
            skipped.append((qno, name, "견적요청 내용 오류: " + "; ".join(q["문제"])))
            continue
        if not q["품목"]:
            skipped.append((qno, name, "품목이 없습니다."))
            continue

        q["공급가액"] = sum(it["금액"] for it in q["품목"])
        q["부가세"] = calc_vat(q["공급가액"])
        q["합계"] = q["공급가액"] + q["부가세"]

        outs = {kind: OUTPUT_DIR / safe_filename(f"{kind}_{qno}_{name}.xlsx")
                for kind in ("견적서", "거래명세서")}

        # 이미 발행한 문서는 덮어쓰지 않는다. 고객에게 보낸 문서가 바뀌면 안 되기 때문이다.
        # 다시 만들어야 할 때는 사람이 기존 파일을 직접 옮기거나 이름을 바꾼다.
        existing = [p.name for p in outs.values() if p.exists()]
        if existing:
            skipped.append((qno, name, "이미 발행한 문서가 있어 건너뛰었습니다("
                            + ", ".join(existing) + "). 다시 만들려면 기존 파일을 "
                            "다른 폴더로 옮기거나 이름을 바꾼 뒤 실행해 주세요."))
            continue

        ok = True
        for kind, out in outs.items():
            try:
                build_document(kind, q, customers[name], today).save(out)
                made.append(out)
            except PermissionError:
                skipped.append((qno, name, f"{out.name} 파일이 엑셀에서 열려 있어 저장하지 못했습니다. "
                                           "파일을 닫고 다시 실행해 주세요."))
                ok = False
        if ok:
            summary.append(q)

    # ---- 결과 보고
    print(f"\n만든 문서: {len(made)}개  (저장 위치: 발행문서 폴더)")
    for p in made:
        print(f"  - {p.name}")

    if summary:
        import unicodedata

        def pad(s, w, align="<"):
            s = str(s)
            width = sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in s)
            sp = " " * max(0, w - width)
            return s + sp if align == "<" else sp + s

        print("\n견적번호별 금액")
        print("  " + pad("견적번호", 14) + pad("공급가액", 12, ">") + pad("부가세", 12, ">")
              + pad("합계", 12, ">") + "   한글 금액")
        for q in summary:
            print("  " + pad(q["견적번호"], 14) + pad(f"{q['공급가액']:,}", 12, ">")
                  + pad(f"{q['부가세']:,}", 12, ">") + pad(f"{q['합계']:,}", 12, ">")
                  + "   " + korean_total_text(q["합계"]))

    print(f"\n만들지 못한 견적: {len(skipped)}건")
    for qno, name, why in skipped:
        print(f"  - {qno} ({name}): {why}")
    if not skipped:
        print("  (없음)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
