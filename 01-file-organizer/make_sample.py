"""연습용 파일을 만듭니다. (「비개발자를 위한 Claude Code 따라하기」 프로젝트 1)

'정리연습' 폴더를 만들고 그 안에 가짜 업무 파일 20개를 넣습니다.
내용은 모두 의미 없는 연습용 글자이며, 실제 문서 형식이 아니라서 열리지 않는 파일도 있습니다.
파일 정리 프로그램을 시험하는 데에는 이름, 확장자, 날짜만 있으면 충분합니다.

사용 예:
    python make_sample.py            # 현재 폴더에 '정리연습' 을 만듭니다
    python make_sample.py 다른이름
"""
import os
import sys
from datetime import datetime
from pathlib import Path

# (파일 이름, 수정한 날짜, 내용) — 내용이 같은 두 쌍은 중복 검사를 시험하기 위한 것입니다.
SAMPLES = [
    ("2026년 9월 매출집계.xlsx", "2026-09-30", "매출집계 9월"),
    ("2026년 10월 매출집계.xlsx", "2026-10-31", "매출집계 10월"),
    ("2026년 10월 매출집계 - 복사본.xlsx", "2026-11-02", "매출집계 10월"),
    ("거래처 목록.csv", "2026-08-12", "거래처,담당자\n가나상사,홍길동"),
    ("견적서_가나상사.docx", "2026-09-05", "견적서 가나상사"),
    ("견적서_다라물산.docx", "2026-10-14", "견적서 다라물산"),
    ("계약서 초안.hwp", "2026-08-20", "계약서 초안"),
    ("회의록 10월 2주차.txt", "2026-10-10", "회의록 10월 2주차"),
    ("회의록 11월 1주차.txt", "2026-11-06", "회의록 11월 1주차"),
    ("제품 소개서.pdf", "2026-09-18", "제품 소개서"),
    ("제품 소개서 최종.pdf", "2026-09-25", "제품 소개서 최종"),
    ("분기 보고 발표자료.pptx", "2026-10-28", "분기 보고"),
    ("신제품 발표자료.pptx", "2026-11-12", "신제품 발표"),
    ("매장 사진 1.jpg", "2026-08-03", "사진 1"),
    ("매장 사진 2.jpg", "2026-08-03", "사진 2"),
    ("로고.png", "2026-09-01", "로고"),
    ("로고 (1).png", "2026-11-15", "로고"),
    ("화면 캡처.png", "2026-11-20", "화면 캡처"),
    ("자료 모음.zip", "2026-10-02", "자료 모음"),
    ("메모", "2026-11-21", "확장자가 없는 파일"),
]


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    folder = Path(sys.argv[1] if len(sys.argv) > 1 else "정리연습")
    if folder.exists() and any(folder.iterdir()):
        print(f"'{folder}' 폴더가 이미 있고 비어 있지 않습니다. 다른 이름을 쓰거나 폴더를 비운 뒤 다시 실행하세요.")
        return 1
    folder.mkdir(exist_ok=True)
    for name, day, content in SAMPLES:
        path = folder / name
        path.write_text(content, encoding="utf-8")
        stamp = datetime.strptime(day + " 10:00", "%Y-%m-%d %H:%M").timestamp()
        os.utime(path, (stamp, stamp))
    print(f"'{folder}' 폴더에 연습용 파일 {len(SAMPLES)}개를 만들었습니다.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
