"""
월간 보고 초안 숫자 대조 프로그램 (check_report_numbers.py)

하는 일
1. 월간 보고 초안(결과/월간보고_연월.md)을 한 줄씩 읽는다.
2. 단위가 붙은 숫자(원, 건, 줄, 개, 명, %)를 모두 찾는다.
   - 단위가 없는 숫자(날짜, 순위, "상위 3" 같은 것)는 금액·건수가 아니므로 보지 않는다.
3. 그 숫자가 분석 보고서 엑셀이나 통합 엑셀에 실제로 있는 값인지 찾는다.
   - 비율(%)은 보고서의 비중 값(예: 0.2136)을 %로 바꿔 소수 자리까지 반올림해 비교한다.
4. "(계산식: 42,910,500원 ÷ 53건 = 809,632원)"처럼 계산식이 적힌 값은
   - 계산식 안의 숫자들이 엑셀에 있는 값인지 확인하고,
   - 계산을 다시 해서 적힌 결과와 같은지 확인한다. (반올림·버림 차이는 허용)
5. 근거를 찾지 못한 숫자를 초안의 줄 번호와 함께 보여 준다.

쓰는 법
- 더블클릭: "숫자대조실행.bat" → 결과 폴더의 가장 최근 월간보고_*.md 를 대조한다.
- 직접 지정: .venv\\Scripts\\python.exe -X utf8 check_report_numbers.py 결과\\월간보고_2026-11.md

근거 파일 고르는 법
- 초안에 엑셀 파일 이름(…분석보고서….xlsx, …통합….xlsx)이 적혀 있으면 그 파일을 쓴다.
- 적혀 있지 않으면 결과 폴더에서 가장 최근에 만든 파일을 쓴다.

끝날 때 알려 주는 값 (다른 프로그램이나 Claude가 결과를 알 수 있게)
- 0: 모든 숫자의 근거를 찾음
- 1: 근거를 찾지 못한 숫자가 있음
- 2: 프로그램이 대조를 하지 못함 (파일이 없음 등)

이 프로그램은 어떤 파일도 고치거나 만들지 않는다. 읽기만 한다.
"""

import argparse
import re
import sys
from decimal import Decimal, ROUND_HALF_UP, ROUND_DOWN
from fractions import Fraction
from pathlib import Path

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    print("엑셀을 읽는 도구(openpyxl)가 없습니다. 이 폴더의 가상 환경(.venv)으로 실행해 주세요.")
    sys.exit(2)

BASE = Path(__file__).resolve().parent
RESULT_DIR = BASE / "결과"

# 숫자 모양: 1,234,000 / 1234 / 21.4 / 1,234.5
NUM_PATTERN = r"\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?"
# 숫자 뒤에 붙는 단위. "개월"의 "개"는 단위로 보지 않는다.
UNIT_PATTERN = r"만\s*원|억\s*원|원|건|줄|개(?!월)|명|%|퍼센트"
# 단위가 붙은 숫자. 앞에 숫자·쉼표·점·영문이 붙어 있으면(예: T-11-004, 파일 이름) 보지 않는다.
NUM_UNIT_RE = re.compile(
    rf"(?<![\dA-Za-z.,_-])(?P<num>{NUM_PATTERN})\s*(?P<unit>{UNIT_PATTERN})"
)
NUM_RE = re.compile(NUM_PATTERN)
# 파일 이름은 숫자 검사에서 뺀다 (날짜·시각이 들어 있으므로)
FILENAME_RE = re.compile(r"[^\s`'\"()\[\]|]+\.(?:xlsx|md|txt|bat|py)")
FORMULA_START_RE = re.compile(r"계산식\s*[:：]")

PERCENT_UNITS = ("%", "퍼센트")


# ------------------------------------------------------------------
# 작은 도구들
# ------------------------------------------------------------------
def to_fraction(text):
    """'1,234.5' 같은 글자를 정확한 숫자로 바꾼다."""
    return Fraction(text.replace(",", ""))


def decimals_of(text):
    """소수점 아래 자릿수 ('21.4' → 1, '1,000' → 0)"""
    t = text.replace(",", "")
    return len(t.split(".")[1]) if "." in t else 0


def unit_multiplier(unit):
    u = unit.replace(" ", "")
    if u == "만원":
        return 10_000
    if u == "억원":
        return 100_000_000
    return 1


def is_percent(unit):
    return unit in PERCENT_UNITS


def fmt(value, places=2):
    """화면에 보여 줄 숫자 (천 단위 쉼표)"""
    d = Decimal(value.numerator) / Decimal(value.denominator)
    if d == d.to_integral_value():
        return f"{int(d):,}"
    return f"{d.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP):,}"


def rounds_to(value, written, places):
    """value를 소수 places자리로 반올림 또는 버림했을 때 written과 같은가"""
    d = Decimal(value.numerator) / Decimal(value.denominator)
    q = Decimal(1).scaleb(-places)
    w = Decimal(written.numerator) / Decimal(written.denominator)
    return (d.quantize(q, rounding=ROUND_HALF_UP) == w
            or d.quantize(q, rounding=ROUND_DOWN) == w)


# ------------------------------------------------------------------
# 근거(엑셀 값) 모으기
# ------------------------------------------------------------------
class Evidence:
    def __init__(self):
        self.values = {}  # 숫자(절댓값) → ["어느 파일 어느 시트 어느 칸", ...]

    def add(self, value, where):
        self.values.setdefault(abs(value), []).append(where)

    def find_exact(self, value):
        return self.values.get(abs(value), [])

    def find_percent(self, written, places):
        """%로 적힌 값: 엑셀의 비율(0.2136)을 %로 바꿔 반올림해 같으면 근거로 본다.
        (엑셀의 '12건' 같은 숫자를 '12%'의 근거로 잘못 쓰지 않도록, 비율 값만 본다.)"""
        found = []
        for v, wheres in self.values.items():
            if v > 1:
                continue
            # 소수 자리 없이 적은 %(예: 12%)는 반올림하면 우연히 맞는 값이 많으므로
            # 엑셀 값과 정확히 같을 때만(예: 1 → 100%) 인정한다.
            if (v * 100 == written) if places == 0 else rounds_to(v * 100, written, places):
                found.extend(f"{w} (값 {fmt(v * 100, places + 2)}%)" for w in wheres)
        return found


def load_evidence(report_path, merged_path):
    """근거 숫자를 모은다. 화면에 근거를 보여 줄 때 의미가 분명한 곳이 먼저 나오도록
    통합 파일의 '요약' 시트 → 분석 보고서 → 통합 파일의 나머지 시트 순서로 읽는다."""
    ev = Evidence()
    books = []
    try:
        for path in (report_path, merged_path):
            books.append((path, openpyxl.load_workbook(path, read_only=True, data_only=True)))
        order = []
        for path, wb in books:
            for ws in wb.worksheets:
                if ws.title == "요약":
                    rank = 0
                elif path == report_path:
                    rank = 1
                else:
                    rank = 2
                order.append((rank, len(order), path, ws))
        order.sort(key=lambda x: (x[0], x[1]))
        for _, _, path, ws in order:
            read_sheet(ev, path.name, ws)
    finally:
        for _, wb in books:
            wb.close()
    return ev


def read_sheet(ev, short, ws):
    """시트 하나의 모든 숫자(글자 칸 안의 숫자 포함)를 근거로 모은다."""
    rank_rows = 0
    header_first = None
    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        if r_idx == 1 and row:
            header_first = row[0]
        for c_idx, v in enumerate(row, start=1):
            if v is None or isinstance(v, bool):
                continue
            where = f"{short} '{ws.title}' 시트 {get_column_letter(c_idx)}{r_idx}칸"
            if isinstance(v, float):
                ev.add(Fraction(repr(v)), where)
            elif isinstance(v, int):
                ev.add(Fraction(v), where)
            elif isinstance(v, str):
                for m in NUM_RE.finditer(v):
                    ev.add(to_fraction(m.group()), where + " (글자 안)")
        if r_idx > 1 and header_first == "순위" and row and isinstance(row[0], int):
            rank_rows += 1
    # "순위" 표의 항목 수 (예: 거래처 6곳, 담당자 5명)
    if rank_rows:
        ev.add(Fraction(rank_rows), f"{short} '{ws.title}' 시트의 항목 수")


# ------------------------------------------------------------------
# 계산식 읽고 다시 계산하기
# ------------------------------------------------------------------
class FormulaError(Exception):
    pass


def find_formula_spans(line):
    """줄 안의 '계산식: ...' 부분의 (시작, 끝) 위치 목록.
    '(계산식: ...)'처럼 괄호로 감싸 있으면 짝이 맞는 닫는 괄호까지, 아니면 줄 끝까지."""
    spans = []
    for m in FORMULA_START_RE.finditer(line):
        start = m.end()
        depth = 0
        end = len(line)
        for i in range(start, len(line)):
            ch = line[i]
            if ch in "(（":
                depth += 1
            elif ch in ")）":
                if depth == 0:
                    end = i
                    break
                depth -= 1
        spans.append((m.start(), start, end))
    return spans


def tokenize(expr, offset):
    """계산식을 숫자·기호로 나눈다. 숫자 사이의 설명 글자(예: '전체 매출')는 건너뛴다."""
    tokens = []
    i = 0
    num_unit = re.compile(rf"(?P<num>{NUM_PATTERN})\s*(?P<unit>{UNIT_PATTERN})?")
    while i < len(expr):
        ch = expr[i]
        if ch.isdigit():
            m = num_unit.match(expr, i)
            unit = (m.group("unit") or "")
            value = to_fraction(m.group("num")) * unit_multiplier(unit)
            tokens.append(("num", value, m.group("num"), unit, offset + i, offset + m.end()))
            i = m.end()
        elif ch in "+＋":
            tokens.append(("op", "+")); i += 1
        elif ch in "-−–":
            tokens.append(("op", "-")); i += 1
        elif ch in "×xX*✕":
            # 영문 x 는 숫자 사이에 있을 때만 곱하기로 본다
            if ch in "xX" and not (tokens and tokens[-1][0] in ("num", "rp")):
                i += 1
                continue
            tokens.append(("op", "*")); i += 1
        elif ch in "÷/":
            tokens.append(("op", "/")); i += 1
        elif ch in "(（":
            tokens.append(("lp",)); i += 1
        elif ch in ")）":
            tokens.append(("rp",)); i += 1
        else:
            i += 1  # 설명 글자·띄어쓰기는 건너뜀
    return tokens


def evaluate(tokens):
    """+ - × ÷ 와 괄호만 있는 계산을 정확하게(분수로) 한다."""
    pos = 0

    def peek():
        return tokens[pos] if pos < len(tokens) else None

    def take():
        nonlocal pos
        t = tokens[pos]
        pos += 1
        return t

    def factor():
        t = peek()
        if t is None:
            raise FormulaError("계산식이 중간에 끝났습니다")
        if t[0] == "op" and t[1] == "-":
            take()
            return -factor()
        if t[0] == "num":
            take()
            return t[1]
        if t[0] == "lp":
            take()
            v = expr()
            if peek() is None or peek()[0] != "rp":
                raise FormulaError("괄호 짝이 맞지 않습니다")
            take()
            return v
        raise FormulaError("계산식을 읽을 수 없습니다")

    def term():
        v = factor()
        while peek() is not None and peek()[0] == "op" and peek()[1] in "*/":
            op = take()[1]
            r = factor()
            if op == "*":
                v *= r
            else:
                if r == 0:
                    raise FormulaError("0으로 나누는 계산입니다")
                v /= r
        return v

    def expr():
        v = term()
        while peek() is not None and peek()[0] == "op" and peek()[1] in "+-":
            op = take()[1]
            r = term()
            v = v + r if op == "+" else v - r
        return v

    if not tokens:
        raise FormulaError("계산식에 숫자가 없습니다")
    v = expr()
    if pos != len(tokens):
        raise FormulaError("계산식을 끝까지 읽지 못했습니다")
    return v


# ------------------------------------------------------------------
# 초안 대조
# ------------------------------------------------------------------
def blank_out(line, pattern):
    """파일 이름 같은 부분을 같은 길이의 빈칸으로 바꾼다 (위치는 그대로 유지)."""
    return pattern.sub(lambda m: " " * len(m.group()), line)


def check_number(ev, value, num_text, unit, computed_results):
    """숫자 하나의 근거를 찾는다. 찾으면 근거 설명 목록, 못 찾으면 빈 목록."""
    if is_percent(unit):
        found = ev.find_percent(value, decimals_of(num_text))
    else:
        found = list(ev.find_exact(value))
    if not found:
        for (cv, cunit, cline) in computed_results:
            if cv == value and is_percent(cunit) == is_percent(unit):
                found.append(f"{cline}번째 줄 계산식으로 확인한 값")
                break
    return found


def check_draft(draft_path, ev):
    lines = draft_path.read_text(encoding="utf-8-sig").splitlines()
    ok_items = []    # (줄, 숫자 글자, 근거)
    bad_items = []   # (줄, 숫자 글자, 이유, 줄 내용)
    computed_results = []  # 계산식으로 확인한 결과 (값, 단위, 줄)

    # 1차: 계산식 확인 (계산식 결과는 다른 줄에서 다시 나와도 근거로 쓸 수 있게 먼저 모은다)
    formula_info = {}  # 줄 번호 → [(식 시작, 식 끝, 확인 결과 목록)]
    for no, raw in enumerate(lines, start=1):
        line = blank_out(raw, FILENAME_RE)
        for label_start, start, end in find_formula_spans(line):
            body = line[start:end]
            parts = body.split("=")
            lhs = parts[0]
            lhs_tokens = tokenize(lhs, start)
            result_match = None
            if len(parts) >= 2:
                rhs_off = start + len(body) - len(parts[-1])
                result_match = NUM_UNIT_RE.search(line, rhs_off, end)
            else:
                # '= 결과'가 없으면 계산식 바로 앞의 숫자를 결과로 본다
                before = list(NUM_UNIT_RE.finditer(line, 0, label_start))
                result_match = before[-1] if before else None
            items = []
            try:
                computed = evaluate(lhs_tokens)
            except FormulaError as e:
                items.append(("bad", body.strip(), f"계산식을 다시 계산하지 못했습니다: {e}"))
                formula_info.setdefault(no, []).append((label_start, end, items, None))
                continue
            # 계산식 안의 숫자 하나하나의 근거
            operands = [t for t in lhs_tokens if t[0] == "num"]
            # 결과 확인
            if result_match is None:
                items.append(("bad", body.strip(), "계산식의 결과 값(= 뒤의 숫자)을 찾지 못했습니다"))
                res = None
            else:
                r_text, r_unit = result_match.group("num"), result_match.group("unit")
                r_val = to_fraction(r_text) * unit_multiplier(r_unit)
                places = decimals_of(r_text)
                candidates = [computed]
                if is_percent(r_unit):
                    candidates.append(computed * 100)
                matched = next((c for c in candidates if rounds_to(c, r_val, places)), None)
                if matched is not None:
                    items.append(("ok", f"{r_text}{r_unit}", f"계산식을 다시 계산함 = {fmt(matched, 4)}"))
                    computed_results.append((r_val, r_unit, no))
                else:
                    shown = candidates[-1] if is_percent(r_unit) else computed
                    items.append(("bad", f"{r_text}{r_unit}",
                                  f"계산식을 다시 계산하면 {fmt(shown, 4)}인데 초안에는 {r_text}{r_unit}로 적혀 있습니다"))
                res = (result_match.start(), result_match.end())
            formula_info.setdefault(no, []).append((label_start, end, items, (operands, res)))

    # 2차: 줄마다 숫자 확인
    for no, raw in enumerate(lines, start=1):
        line = blank_out(raw, FILENAME_RE)
        covered = []  # 계산식이 처리한 위치
        already_bad = set()  # 이 줄에서 계산이 맞지 않는다고 이미 알린 값 (두 번 알리지 않음)
        for label_start, end, items, extra in formula_info.get(no, []):
            covered.append((label_start, end))
            for kind, text, reason in items:
                if kind == "ok":
                    ok_items.append((no, text, [reason]))
                else:
                    bad_items.append((no, text, reason, raw.strip()))
                    already_bad.add(text)
            if extra is None:
                continue
            operands, res = extra
            if res:
                covered.append(res)
            for t in operands:
                _, value, num_text, unit, s, e = t
                covered.append((s, e))
                if not unit and value == 100:
                    continue  # ×100 (백분율로 바꾸는 숫자)은 근거가 필요 없음
                found = check_number(ev, value, num_text, unit, computed_results)
                if found:
                    ok_items.append((no, f"{num_text}{unit}", ["계산식 안의 값: " + found[0]] + found[1:]))
                else:
                    bad_items.append((no, f"{num_text}{unit}",
                                      "계산식 안의 숫자인데 보고서·통합 파일에서 찾지 못했습니다", raw.strip()))

        for m in NUM_UNIT_RE.finditer(line):
            if any(s <= m.start() < e for s, e in covered):
                continue
            num_text, unit = m.group("num"), m.group("unit")
            if f"{num_text}{unit}" in already_bad:
                continue
            value = to_fraction(num_text) * unit_multiplier(unit)
            found = check_number(ev, value, num_text, unit, computed_results)
            if found:
                ok_items.append((no, f"{num_text}{unit}", found))
            else:
                bad_items.append((no, f"{num_text}{unit}",
                                  "보고서·통합 파일에서 같은 값을 찾지 못했고, 계산식도 없습니다", raw.strip()))
    return ok_items, bad_items


# ------------------------------------------------------------------
# 파일 고르기
# ------------------------------------------------------------------
def newest(pattern):
    files = [p for p in RESULT_DIR.glob(pattern) if not p.name.startswith("~$")]
    return max(files, key=lambda p: p.stat().st_mtime) if files else None


def pick_sources(draft_text, report_arg, merged_arg):
    """근거 엑셀 두 개를 고른다. (보고서, 통합, 고른 방법 설명)"""
    notes = []
    named = {Path(m.group()).name for m in re.finditer(r"[^\s`'\"()\[\]|:]+\.xlsx", draft_text)}
    named_report = [n for n in named if "분석보고서" in n]
    named_merged = [n for n in named if "통합" in n]

    def resolve(arg, names, pattern, label):
        if arg:
            p = Path(arg)
            p = p if p.is_absolute() else (BASE / p)
            notes.append(f"{label}: 실행할 때 지정한 파일")
            return p
        if len(names) == 1:
            notes.append(f"{label}: 초안에 적힌 파일 이름으로 찾음")
            return RESULT_DIR / names[0]
        if len(names) > 1:
            raise SystemExit(f"[대조 불가] 초안에 {label} 파일 이름이 여러 개 적혀 있어 어느 것을 쓸지 정할 수 없습니다: {', '.join(sorted(names))}")
        p = newest(pattern)
        notes.append(f"{label}: 초안에 파일 이름이 없어 결과 폴더의 가장 최근 파일을 씀")
        return p

    report = resolve(report_arg, named_report, "*분석보고서*.xlsx", "분석 보고서")
    merged = resolve(merged_arg, named_merged, "*통합*.xlsx", "통합 파일")
    return report, merged, notes


# ------------------------------------------------------------------
# 실행
# ------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="월간 보고 초안의 숫자를 보고서·통합 엑셀과 대조합니다.")
    ap.add_argument("draft", nargs="?", help="월간 보고 초안 (생략하면 결과 폴더의 가장 최근 월간보고_*.md)")
    ap.add_argument("--report", help="분석 보고서 엑셀 (생략하면 초안에 적힌 이름 → 가장 최근 파일)")
    ap.add_argument("--merged", help="통합 엑셀 (생략하면 초안에 적힌 이름 → 가장 최근 파일)")
    ap.add_argument("--quiet", action="store_true", help="근거를 찾은 숫자 목록은 보여 주지 않음")
    args = ap.parse_args()

    print("=" * 60)
    print(" 월간 보고 초안 숫자 대조")
    print("=" * 60)

    if args.draft:
        draft = Path(args.draft)
        draft = draft if draft.is_absolute() else (BASE / draft)
    else:
        draft = newest("월간보고_*.md")
    if draft is None or not draft.exists():
        print("[대조 불가] 월간 보고 초안 파일을 찾지 못했습니다." + (f" ({draft})" if draft else ""))
        print("  결과 폴더에 '월간보고_연월.md' 파일이 있는지 확인해 주세요.")
        return 2

    draft_text = draft.read_text(encoding="utf-8-sig")
    try:
        report, merged, notes = pick_sources(draft_text, args.report, args.merged)
    except SystemExit as e:
        print(e)
        return 2

    for label, p in (("분석 보고서", report), ("통합 파일", merged)):
        if p is None or not p.exists():
            print(f"[대조 불가] {label} 엑셀 파일을 찾지 못했습니다." + (f" ({p.name})" if p else ""))
            return 2

    print(f"초안      : {draft.name}")
    print(f"분석 보고서: {report.name}")
    print(f"통합 파일  : {merged.name}")
    for n in notes:
        print(f"  ※ {n}")
    print()

    try:
        ev = load_evidence(report, merged)
    except Exception as e:  # 엑셀이 열려 있거나 손상된 경우
        print(f"[대조 불가] 엑셀 파일을 읽지 못했습니다: {e}")
        return 2

    ok_items, bad_items = check_draft(draft, ev)
    total = len(ok_items) + len(bad_items)
    if total == 0:
        print("[대조 불가] 초안에서 단위(원·건·줄·개·명·%)가 붙은 숫자를 하나도 찾지 못했습니다.")
        print("  올바른 초안 파일인지 확인해 주세요.")
        return 2

    print(f"확인한 숫자: {total}개  (근거 찾음 {len(ok_items)}개 / 근거 못 찾음 {len(bad_items)}개)")
    print()

    if bad_items:
        print("-" * 60)
        print(" [근거를 찾지 못한 숫자]")
        print("-" * 60)
        for no, text, reason, content in sorted(bad_items, key=lambda x: x[0]):
            print(f"  {no}번째 줄  {text}")
            print(f"     이유: {reason}")
            print(f"     줄 내용: {content}")
        print()

    if not args.quiet:
        print("-" * 60)
        print(" [근거를 찾은 숫자]")
        print("-" * 60)
        for no, text, found in sorted(ok_items, key=lambda x: x[0]):
            extra = f" 외 {len(found) - 1}곳" if len(found) > 1 else ""
            print(f"  {no}번째 줄  {text}  ← {found[0]}{extra}")
        print()

    if bad_items:
        print(f"결과: 근거를 찾지 못한 숫자 {len(bad_items)}개가 있습니다. 위 목록의 줄을 확인해 주세요.")
        return 1
    print("결과: 모든 숫자의 근거를 찾았습니다.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
