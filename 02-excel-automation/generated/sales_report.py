"""
11월 매출 분석 보고서 프로그램

- "결과" 폴더에서 가장 최근의 통합 결과 파일(11월_매출_통합_*.xlsx)을 읽는다.
  (다른 파일을 쓰고 싶으면 실행할 때 파일 경로를 붙여 주면 된다)
- 통합 파일은 읽기만 하고 고치지 않는다.
- 분석 보고서를 "결과" 폴더에 새 엑셀 파일로 저장한다.

보고서 시트
  거래처별 / 상품별 / 담당자별 : 매출 합계, 거래 건수, 비중(%) - 매출 큰 순서
  주차별                       : 주차별 매출 추이 (표 + 꺾은선 그래프)
  거래처 그래프                : 거래처별 매출 막대그래프
  검증                         : 각 표의 합계가 "통합" 시트의 전체 합계와 같은지 확인
"""

import sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
RESULT_DIR = BASE / "결과"
MERGED_PATTERN = "11월_매출_통합_*.xlsx"
NEEDED = ["담당자", "거래일", "거래처", "상품", "금액"]
BLANK_LABEL = "(비어 있음)"

BOLD = Font(bold=True)
HEAD_FILL = PatternFill("solid", fgColor="DDEBF7")
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
OK_FILL = PatternFill("solid", fgColor="E2EFDA")
NG_FILL = PatternFill("solid", fgColor="FCE4D6")
WEEKDAY = "월화수목금토일"


# ---------------------------------------------------------------- 읽기
def find_merged_file():
    """명령줄에 파일을 주면 그 파일, 아니면 '결과' 폴더의 가장 최근 통합 파일."""
    if len(sys.argv) > 1:
        p = Path(sys.argv[1])
        if not p.exists():
            raise FileNotFoundError(f"파일을 찾을 수 없습니다: {p}")
        return p
    files = sorted(p for p in RESULT_DIR.glob(MERGED_PATTERN) if not p.name.startswith("~$"))
    if not files:
        raise FileNotFoundError(
            f'"결과" 폴더에 통합 결과 파일({MERGED_PATTERN})이 없습니다. 먼저 취합 프로그램을 실행해 주세요.')
    return files[-1]  # 파일 이름 끝의 날짜·시각이 가장 늦은 것


def clean_number(v):
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def read_merged(path):
    """'통합' 시트의 거래 줄들과 '합계' 줄의 값을 읽는다."""
    wb = load_workbook(path, read_only=True, data_only=True)
    if "통합" not in wb.sheetnames:
        wb.close()
        raise ValueError(f'{path.name} 파일에 "통합" 시트가 없습니다.')
    rows = wb["통합"].iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else "" for h in next(rows, [])]
    missing = [c for c in NEEDED if c not in header]
    if missing:
        wb.close()
        raise ValueError(f'"통합" 시트에 다음 열이 없습니다: {", ".join(missing)}')
    pos = {c: header.index(c) for c in header if c}

    records, sheet_total = [], None
    for values in rows:
        values = list(values) + [None] * (len(header) - len(values))
        first = values[0]
        if isinstance(first, str) and first.strip() == "합계":
            sheet_total = clean_number(values[pos["금액"]])
            break
        if all(v is None or str(v).strip() == "" for v in values):
            continue  # 표와 합계 줄 사이의 빈 줄
        rec = {c: values[i] for c, i in pos.items()}
        if not isinstance(rec["금액"], (int, float)):
            wb.close()
            raise ValueError(f'"통합" 시트에 금액이 숫자가 아닌 줄이 있습니다: {rec}')
        rec["금액"] = clean_number(rec["금액"])
        records.append(rec)
    wb.close()
    if sheet_total is None:
        raise ValueError('"통합" 시트에서 "합계" 줄을 찾지 못했습니다.')
    return records, sheet_total


# ---------------------------------------------------------------- 집계
def label_of(v):
    return BLANK_LABEL if v is None or str(v).strip() == "" else str(v).strip()


def group_by(records, key):
    """key 열 기준으로 [이름, 합계, 건수] 목록을 매출 큰 순서로 돌려준다."""
    sums, counts = defaultdict(int), defaultdict(int)
    for r in records:
        k = label_of(r[key])
        sums[k] += r["금액"]
        counts[k] += 1
    return sorted(([k, sums[k], counts[k]] for k in sums), key=lambda x: (-x[1], x[0]))


def to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        try:
            return datetime.strptime(v.strip()[:10], "%Y-%m-%d").date()
        except ValueError:
            return None
    return None


def month_weeks(year, month):
    """그 달을 월요일~일요일 단위로 나눈 주 목록 [(시작일, 끝일)]. 달 밖의 날은 자른다."""
    first = date(year, month, 1)
    last = (date(year + month // 12, month % 12 + 1, 1)) - timedelta(days=1)
    weeks, start = [], first
    while start <= last:
        end = min(start + timedelta(days=6 - start.weekday()), last)
        weeks.append((start, end))
        start = end + timedelta(days=1)
    return weeks


def weekly(records, ym=None):
    """주차별 [주차, 기간, 합계, 건수] 목록과, 날짜를 알 수 없어 넣지 못한 줄 수.
    ym=(연, 월)을 주면 그 달 기준, 안 주면 가장 많이 나온 연·월 기준."""
    dated = [(to_date(r["거래일"]), r["금액"]) for r in records]
    known = [d for d, _ in dated if d]
    if ym:
        year, month = ym
    elif not known:
        return [], len(records), (datetime.now().year, 11)
    else:
        # 가장 많이 나온 연·월을 보고서의 달로 본다
        ym_count = defaultdict(int)
        for d in known:
            ym_count[(d.year, d.month)] += 1
        year, month = max(ym_count, key=ym_count.get)

    weeks = month_weeks(year, month)
    sums, counts = [0] * len(weeks), [0] * len(weeks)
    unplaced = 0
    for d, amt in dated:
        idx = next((i for i, (s, e) in enumerate(weeks) if d and s <= d <= e), None)
        if idx is None:
            unplaced += 1
            continue
        sums[idx] += amt
        counts[idx] += 1

    def fmt(d):
        return f"{d.month}/{d.day}({WEEKDAY[d.weekday()]})"

    result = []
    for i, (s, e) in enumerate(weeks):
        period = fmt(s) if s == e else f"{fmt(s)} ~ {fmt(e)}"
        result.append([f"{i + 1}주차", period, sums[i], counts[i]])
    return result, unplaced, (year, month)


# ---------------------------------------------------------------- 쓰기
def style_header(ws, row=1):
    for cell in ws[row]:
        if cell.value is not None:
            cell.font = BOLD
            cell.fill = HEAD_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center")


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_ranking(wb, title, name_col, rows, grand_total):
    """거래처별/상품별/담당자별 표. 표 합계를 돌려준다."""
    ws = wb.create_sheet(title)
    ws.append(["순위", name_col, "매출 합계(원)", "거래 건수", "비중(%)"])
    style_header(ws)
    for rank, (name, amt, cnt) in enumerate(rows, start=1):
        share = amt / grand_total if grand_total else 0
        ws.append([rank, name, amt, cnt, share])
    table_sum = sum(r[1] for r in rows)
    table_cnt = sum(r[2] for r in rows)
    ws.append([None, "합계", table_sum, table_cnt, table_sum / grand_total if grand_total else 0])
    last = ws.max_row
    for cell in ws[last]:
        cell.font = BOLD
        cell.fill = TOTAL_FILL
    for row in ws.iter_rows(min_row=2, max_row=last):
        row[0].alignment = Alignment(horizontal="center")
        row[2].number_format = "#,##0"
        row[3].number_format = "#,##0"
        row[4].number_format = "0.0%"
    ws.append([])
    ws.append(["※ 비중 = 각 항목의 매출 ÷ 전체 매출. 소수점 반올림 때문에 비중을 더하면 100.0%와 조금 다를 수 있습니다."])
    set_widths(ws, [7, 18, 16, 11, 10])
    ws.freeze_panes = "A2"
    return ws, table_sum, table_cnt


def write_weekly(wb, rows, unplaced, ym, grand_total):
    ws = wb.create_sheet("주차별")
    ws.append(["주차", "기간", "매출 합계(원)", "거래 건수", "비중(%)", "전주 대비 증감(원)"])
    style_header(ws)
    prev = None
    for week, period, amt, cnt in rows:
        diff = None if prev is None else amt - prev
        ws.append([week, period, amt, cnt, amt / grand_total if grand_total else 0, diff])
        prev = amt
    table_sum = sum(r[2] for r in rows)
    table_cnt = sum(r[3] for r in rows)
    ws.append(["합계", None, table_sum, table_cnt, table_sum / grand_total if grand_total else 0, None])
    last = ws.max_row
    for cell in ws[last]:
        cell.font = BOLD
        cell.fill = TOTAL_FILL
    for row in ws.iter_rows(min_row=2, max_row=last):
        row[0].alignment = Alignment(horizontal="center")
        row[2].number_format = "#,##0"
        row[3].number_format = "#,##0"
        row[4].number_format = "0.0%"
        row[5].number_format = "+#,##0;-#,##0;0"
    ws.append([])
    ws.append([f"※ 주차는 {ym[0]}년 {ym[1]}월을 월요일~일요일 단위로 나눈 것입니다. "
               "달의 첫 주와 마지막 주는 그 달에 속한 날만 셉니다."])
    if unplaced:
        ws.append([f"※ 거래일이 비어 있거나 다른 달이라 주차에 넣지 못한 줄: {unplaced}줄"])
    set_widths(ws, [8, 24, 16, 11, 10, 18])
    ws.freeze_panes = "A2"

    if rows:
        chart = LineChart()
        chart.title = "주차별 매출 추이"
        chart.y_axis.title = "매출(원)"
        chart.y_axis.numFmt = "#,##0"
        chart.y_axis.majorGridlines = None
        chart.legend = None
        chart.height, chart.width = 8, 16
        data = Reference(ws, min_col=3, min_row=1, max_row=1 + len(rows))
        cats = Reference(ws, min_col=1, min_row=2, max_row=1 + len(rows))
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        chart.series[0].marker.symbol = "circle"
        chart.series[0].dLbls = DataLabelList()
        chart.series[0].dLbls.showVal = True
        chart.series[0].dLbls.numFmt = "#,##0"
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        ws.add_chart(chart, "H2")
    return table_sum, table_cnt


def write_client_chart(wb, client_ws, n):
    ws = wb.create_sheet("거래처 그래프")
    ws["A1"] = "거래처별 매출 (매출 큰 순서)"
    ws["A1"].font = Font(bold=True, size=13)
    chart = BarChart()
    chart.type = "bar"  # 가로 막대 (거래처 이름이 길어도 읽기 쉬움)
    chart.title = "거래처별 매출"
    chart.x_axis.title = None
    chart.y_axis.title = "매출(원)"
    chart.y_axis.numFmt = "#,##0"
    chart.y_axis.majorGridlines = None
    chart.x_axis.scaling.orientation = "maxMin"  # 1위가 맨 위에 오도록
    chart.legend = None
    chart.height, chart.width = max(7, 1.3 * n + 3), 18
    data = Reference(client_ws, min_col=3, min_row=1, max_row=1 + n)
    cats = Reference(client_ws, min_col=2, min_row=2, max_row=1 + n)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.series[0].dLbls = DataLabelList()
    chart.series[0].dLbls.showVal = True
    chart.series[0].dLbls.numFmt = "#,##0"
    chart.gapWidth = 60
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    ws.add_chart(chart, "A3")


def write_check(wb, source_name, sheet_total, row_sum, row_count, checks):
    ws = wb.create_sheet("검증")
    ws.append(["검증 항목", "표의 매출 합계(원)", "통합 시트 전체 합계(원)", "차이(원)",
               "표의 거래 건수", "통합 시트 거래 줄 수", "결과"])
    style_header(ws)
    all_ok = True
    for name, t_sum, t_cnt, required in checks:
        ok = (t_sum == sheet_total) and (t_cnt == row_count)
        if required:
            all_ok = all_ok and ok
        ws.append([name, t_sum, sheet_total, t_sum - sheet_total, t_cnt, row_count,
                   "일치" if ok else "불일치"])
        ws.cell(ws.max_row, 7).fill = OK_FILL if ok else NG_FILL
    ok = row_sum == sheet_total
    ws.append(["(참고) 통합 시트 거래 줄 금액을 직접 더한 값", row_sum, sheet_total, row_sum - sheet_total,
               row_count, row_count, "일치" if ok else "불일치"])
    ws.cell(ws.max_row, 7).fill = OK_FILL if ok else NG_FILL
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in row[1:6]:
            c.number_format = "#,##0"
        row[6].alignment = Alignment(horizontal="center")
        row[6].font = BOLD

    ws.append([])
    ws.append(["종합 결과", "모두 일치" if all_ok else "불일치 있음 - 확인 필요"])
    ws.cell(ws.max_row, 1).font = BOLD
    ws.cell(ws.max_row, 2).font = BOLD
    ws.cell(ws.max_row, 2).fill = OK_FILL if all_ok else NG_FILL
    ws.append([])
    for note in [
        f"원본 통합 파일: 결과\\{source_name}",
        '"통합 시트 전체 합계"는 통합 시트 맨 아래 "합계" 줄에 적힌 값입니다.',
        "거래처별·상품별·담당자별 표의 합계와 건수가 통합 시트와 같으면 \"일치\"입니다.",
        "주차별 표는 참고용으로 함께 확인했습니다 (거래일이 비어 있으면 주차에 들어가지 않아 다를 수 있음).",
        f"만든 시각: {datetime.now():%Y-%m-%d %H:%M:%S}",
    ]:
        ws.append([note])
    set_widths(ws, [44, 20, 24, 12, 15, 20, 10])
    return all_ok


# ---------------------------------------------------------------- 실행
def main():
    all_ok, _ = run(find_merged_file())
    return 0 if all_ok else 2


def run(src, result_dir=RESULT_DIR, prefix="11월", ym=None):
    """통합 파일 src로 보고서를 만든다. (검증 통과 여부, 보고서 파일 경로)를 돌려준다."""
    src, result_dir = Path(src), Path(result_dir)
    print(f"  읽는 파일: {src.name}")
    records, sheet_total = read_merged(src)
    row_sum = sum(r["금액"] for r in records)
    row_count = len(records)
    print(f"  거래 줄 수: {row_count}줄,  통합 시트 합계: {sheet_total:,}원")

    by_client = group_by(records, "거래처")
    by_item = group_by(records, "상품")
    by_person = group_by(records, "담당자")
    weeks, unplaced, ym = weekly(records, ym)

    wb = Workbook()
    wb.remove(wb.active)
    client_ws, c_sum, c_cnt = write_ranking(wb, "거래처별", "거래처", by_client, sheet_total)
    _, i_sum, i_cnt = write_ranking(wb, "상품별", "상품", by_item, sheet_total)
    _, p_sum, p_cnt = write_ranking(wb, "담당자별", "담당자", by_person, sheet_total)
    w_sum, w_cnt = write_weekly(wb, weeks, unplaced, ym, sheet_total)
    write_client_chart(wb, client_ws, len(by_client))
    all_ok = write_check(wb, src.name, sheet_total, row_sum, row_count, [
        ("거래처별 표 합계", c_sum, c_cnt, True),
        ("상품별 표 합계", i_sum, i_cnt, True),
        ("담당자별 표 합계", p_sum, p_cnt, True),
        ("(참고) 주차별 표 합계", w_sum, w_cnt, False),
    ])

    result_dir.mkdir(parents=True, exist_ok=True)
    out = result_dir / f"{prefix}_매출_분석보고서_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(out)

    for title, rows in [("거래처별", by_client), ("상품별", by_item), ("담당자별", by_person)]:
        print(f"\n[{title}]")
        for name, amt, cnt in rows:
            print(f"  {name:<12} {amt:>14,}원  {cnt:>3}건  {amt / sheet_total:6.1%}")
        print(f"  {'합계':<12} {sum(r[1] for r in rows):>14,}원  {sum(r[2] for r in rows):>3}건")
    print(f"\n검증 결과: {'모두 일치' if all_ok else '불일치 있음 - 검증 시트를 확인하세요'}")
    print(f"저장한 파일: {out}")
    return all_ok, out


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:  # 오류가 나도 창이 바로 닫히지 않게 메시지를 보여 줌
        print(f"\n[오류] {e}")
        sys.exit(1)
