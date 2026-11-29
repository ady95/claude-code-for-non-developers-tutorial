"""계산 부분(calc.py)이 맞는지 확인하는 검사.

실행: "검사_실행.bat" 더블클릭 (또는 .venv\\Scripts\\python.exe -m unittest -v test_calc)
"""

import io
import unittest
from datetime import date
from pathlib import Path

import openpyxl

import calc

SAMPLE = Path(__file__).parent / "샘플" / "2026년11월_매출_통합.xlsx"


class SampleBaselineTest(unittest.TestCase):
    """샘플 파일에서 화면 숫자가 기준값과 같은지."""

    @classmethod
    def setUpClass(cls):
        cls.df = calc.load_sales(SAMPLE).data

    def check(self, expected_total, expected_count, **filters):
        part = calc.filter_sales(self.df, **filters)
        s = calc.summarize(part)
        self.assertEqual(s["전체 매출"], expected_total)
        self.assertEqual(s["거래 건수"], expected_count)
        # 같은 조건에서 표·그래프 숫자도 맨 위 숫자와 맞아야 함
        for col in ["거래처", "상품", "담당자"]:
            table = calc.sales_by(part, col)
            self.assertEqual(int(table["매출"].sum()), expected_total, col)
            self.assertEqual(int(table["거래 건수"].sum()), expected_count, col)
        self.assertEqual(int(calc.daily_sales(part)["매출"].sum()), expected_total)
        self.assertEqual(len(calc.transaction_list(part)), expected_count)

    def test_1_걸러보지_않음(self):
        self.check(42_910_500, 53)

    def test_2_거래처_사아전자(self):
        self.check(9_167_000, 9, clients=["사아전자"])

    def test_3_담당자_최구름(self):
        self.check(11_143_000, 11, reps=["최구름"])

    def test_4_기간_11월2일부터_8일(self):
        self.check(12_473_000, 11, start=date(2026, 11, 2), end=date(2026, 11, 8))

    def test_5_거래처_사아전자_마바유통_상품_화이트보드(self):
        self.check(6_600_000, 4, clients=["사아전자", "마바유통"], products=["화이트보드"])

    def test_평균_거래_금액(self):
        s = calc.summarize(self.df)
        self.assertEqual(s["평균 거래 금액"], round(42_910_500 / 53))

    def test_엑셀_내려받기_내용이_목록과_같음(self):
        part = calc.filter_sales(self.df, clients=["사아전자"])
        book = openpyxl.load_workbook(io.BytesIO(calc.to_excel_bytes(part)))
        rows = list(book["거래 목록"].iter_rows(min_row=2, values_only=True))
        header = [c.value for c in book["거래 목록"][1]]
        amount_col = header.index("금액")
        self.assertEqual(len(rows), 9)
        self.assertEqual(sum(r[amount_col] for r in rows), 9_167_000)

    def test_조건에_맞는_거래가_없을_때(self):
        part = calc.filter_sales(self.df, clients=["사아전자"], reps=["없는사람"])
        self.assertEqual(calc.summarize(part), {"전체 매출": 0, "거래 건수": 0, "평균 거래 금액": 0})
        self.assertTrue(calc.daily_sales(part).empty)


def make_book(sheet_name="통합", header=None, rows=()):
    """검사용 엑셀 파일을 메모리 안에서만 만듭니다 (디스크에 저장하지 않음)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(header or ["담당자", "거래번호", "거래일", "거래처", "상품", "수량", "단가", "금액", "상태"])
    for r in rows:
        ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


class WrongFileTest(unittest.TestCase):
    """잘못된 파일을 올리면 오류 화면 대신 안내 문장이 나오는지."""

    def test_통합_시트가_없음(self):
        with self.assertRaises(calc.InputFileError) as e:
            calc.load_sales(make_book(sheet_name="Sheet1"))
        self.assertIn('"통합" 시트가 없습니다', str(e.exception))
        self.assertIn("Sheet1", str(e.exception))

    def test_필요한_열이_없음(self):
        with self.assertRaises(calc.InputFileError) as e:
            calc.load_sales(make_book(header=["담당자", "거래일", "상품"]))
        self.assertIn("거래처", str(e.exception))
        self.assertIn("금액", str(e.exception))

    def test_엑셀이_아닌_파일(self):
        with self.assertRaises(calc.InputFileError):
            calc.load_sales(io.BytesIO("엑셀이 아님".encode("utf-8")))

    def test_거래가_없음(self):
        with self.assertRaises(calc.InputFileError):
            calc.load_sales(make_book())

    def test_금액이_숫자가_아님(self):
        rows = [["김하늘", "T-1", "2026-11-02", "가나", "펜", 1, 100, "백원", "완료"]]
        with self.assertRaises(calc.InputFileError) as e:
            calc.load_sales(make_book(rows=rows))
        self.assertIn("금액", str(e.exception))


if __name__ == "__main__":
    unittest.main(verbosity=2)
