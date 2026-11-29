"""연습용 공고 피드(RSS)를 만듭니다. (「비개발자를 위한 Claude Code 따라하기」 프로젝트 6)

'sample' 폴더에 가상의 공고 피드 두 개를 만듭니다.
- feed_day1.xml : 첫날의 공고 12건
- feed_day2.xml : 다음 날의 공고 15건 (첫날의 12건 + 새 공고 3건, 그중 한 건은 제목이 정정됨)
기관 이름, 공고 내용, 주소는 모두 지어낸 것입니다. 주소는 example.com 이라 실제로 열리지 않습니다.

사용 예:
    python make_sample.py
    python make_sample.py --baseline     # 기준값도 함께 보여 줍니다
"""
import sys
from datetime import datetime, timedelta
from email.utils import format_datetime
from pathlib import Path
from xml.sax.saxutils import escape

ORG = "예시진흥원 (가상 기관)"
# (번호, 제목, 설명, 분류)
DAY1 = [
    (101, "2027년 소상공인 디지털 전환 지원사업 참여기업 모집", "온라인 판매와 업무 자동화 도입 비용을 지원합니다. 신청 기한 12월 15일.", "지원사업"),
    (102, "청사 주차장 공사에 따른 이용 제한 안내", "12월 첫째 주 주차장 일부 구역을 이용할 수 없습니다.", "안내"),
    (103, "중소기업 AI 활용 교육 과정 수강생 모집", "실무자를 위한 AI 업무 활용 교육을 무료로 운영합니다.", "교육"),
    (104, "2026년 하반기 직원 채용 최종 합격자 발표", "최종 합격자 명단은 개별 통보합니다.", "채용"),
    (105, "지역 특산품 온라인 판로 개척 지원사업 공고", "온라인 쇼핑몰 입점과 홍보를 지원합니다.", "지원사업"),
    (106, "소상공인 경영 컨설팅 지원 신청 마감 안내", "신청이 마감되었습니다. 결과는 추후 안내합니다.", "지원사업"),
    (107, "스마트 공장 구축 지원사업 설명회 개최", "제조 중소기업 대상 설명회를 엽니다.", "설명회"),
    (108, "정보 시스템 점검에 따른 누리집 일시 중단 안내", "12월 3일 새벽 2시부터 4시까지 서비스가 중단됩니다.", "안내"),
    (109, "1인 기업 업무 자동화 도구 도입 지원 시범사업", "업무 자동화 도구 구독료를 일부 지원합니다. 디지털 역량 진단 포함.", "지원사업"),
    (110, "전통시장 상인 대상 온라인 교육 취소 안내", "신청 인원 미달로 12월 교육이 취소되었습니다.", "교육"),
    (111, "수출 초보기업 해외 전시회 참가 지원", "해외 전시회 부스 임차료를 지원합니다.", "지원사업"),
    (112, "소상공인 정책자금 융자 계획 공고", "2027년 1분기 정책자금 융자 계획을 안내합니다.", "지원사업"),
]
DAY2_NEW = [
    (113, "소상공인 AI 상담 도우미 도입 지원사업 공고", "고객 상담 자동화 도입 비용을 지원합니다.", "지원사업"),
    (114, "연말 사무실 이전에 따른 방문 접수 중단 안내", "12월 넷째 주 방문 접수를 받지 않습니다.", "안내"),
    (115, "디지털 마케팅 실무 교육 2기 수강생 모집", "온라인 광고와 데이터 분석 실무 교육입니다.", "교육"),
]
# 둘째 날에는 103번 공고의 제목이 정정됩니다. 주소(식별자)는 그대로입니다.
CORRECTED = {103: "[정정] 중소기업 AI 활용 교육 과정 수강생 모집 (신청 기한 연장)"}

INTEREST = ["소상공인", "디지털", "AI", "자동화"]
EXCLUDE = ["마감", "취소"]
BASE = datetime(2026, 11, 30, 9, 0)


def link(no):
    return f"https://example.com/notice/{no}"


def build(items, corrected=None):
    corrected = corrected or {}
    parts = ['<?xml version="1.0" encoding="UTF-8"?>', '<rss version="2.0">', "<channel>",
             f"<title>{escape(ORG)} 공고</title>", "<link>https://example.com/notice</link>",
             "<description>연습용 가상 공고 피드입니다. 실제 기관의 공고가 아닙니다.</description>"]
    for no, title, desc, cat in sorted(items, key=lambda x: -x[0]):
        when = BASE + timedelta(hours=(no - 101) * 5)
        parts += ["<item>", f"<title>{escape(corrected.get(no, title))}</title>", f"<link>{link(no)}</link>",
                  f'<guid isPermaLink="true">{link(no)}</guid>', f"<category>{escape(cat)}</category>",
                  f"<pubDate>{format_datetime(when.astimezone())}</pubDate>",
                  f"<description>{escape(desc)}</description>", "</item>"]
    parts += ["</channel>", "</rss>"]
    return "\n".join(parts) + "\n"


def is_interest(title, desc):
    text = title + " " + desc
    return any(k in text for k in INTEREST) and not any(k in text for k in EXCLUDE)


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    folder = Path(__file__).resolve().parent / "sample"
    folder.mkdir(exist_ok=True)
    (folder / "feed_day1.xml").write_text(build(DAY1), encoding="utf-8", newline="\n")
    (folder / "feed_day2.xml").write_text(build(DAY1 + DAY2_NEW, CORRECTED), encoding="utf-8", newline="\n")
    print(f"'{folder.name}' 폴더에 feed_day1.xml 과 feed_day2.xml 을 만들었습니다.")
    if "--baseline" in sys.argv:
        d1 = [no for no, t, d, _ in DAY1 if is_interest(t, d)]
        d2new = [no for no, t, d, _ in DAY2_NEW if is_interest(t, d)]
        print("관심 키워드:", INTEREST, "/ 제외 키워드:", EXCLUDE)
        print(f"1일차: 전체 {len(DAY1)}건, 새 공고 {len(DAY1)}건, 그중 관심 공고 {len(d1)}건 {d1}")
        print(f"2일차: 전체 {len(DAY1) + len(DAY2_NEW)}건, 새 공고 {len(DAY2_NEW)}건, 그중 관심 공고 {len(d2new)}건 {d2new}")
        print("2일차에 제목이 정정된 공고:", list(CORRECTED))
    return 0


if __name__ == "__main__":
    sys.exit(main())
