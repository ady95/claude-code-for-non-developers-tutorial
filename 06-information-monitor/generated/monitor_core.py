"""
공고를 가려내고 분류하는 부분입니다. (인터넷에 접속하지 않습니다)

- 설정 파일 읽기
- 공고 피드(RSS) 내용을 공고 목록으로 바꾸기
- 새 공고 / 관심 공고 / 제목이 바뀐 공고 가려내기
- 결과 파일에 들어갈 글 만들기
"""
import sqlite3
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field


# ---------------------------------------------------------------- 자료 모양

@dataclass
class Notice:
    """공고 한 건"""
    link: str          # 공고 주소 (공고를 구분하는 기준)
    title: str
    date: str
    description: str


@dataclass
class Settings:
    """설정 파일 내용"""
    urls: list
    include: list      # 관심 키워드
    exclude: list      # 제외 키워드


@dataclass
class CheckResult:
    """한 번 확인한 결과"""
    new: list = field(default_factory=list)            # 새 공고 전체
    interesting: list = field(default_factory=list)    # (공고, 걸린 키워드 목록)
    others: list = field(default_factory=list)         # 관심 공고가 아닌 새 공고
    title_changed: list = field(default_factory=list)  # (예전 제목, 공고)


# ---------------------------------------------------------------- 설정 파일

_SECTIONS = {"주소": "urls", "관심키워드": "include", "제외키워드": "exclude"}


def parse_settings(text):
    """설정 파일의 글을 읽어 Settings 로 바꿉니다."""
    values = {"urls": [], "include": [], "exclude": []}
    current = None
    for line_no, raw in enumerate(text.splitlines(), start=1):
        line = raw.strip()
        if not line or line.startswith("#"):
            continue
        if line.startswith("[") and line.endswith("]"):
            name = line[1:-1].replace(" ", "")
            if name not in _SECTIONS:
                raise ValueError(
                    f"설정 파일 {line_no}번째 줄: [{line[1:-1]}] 은(는) 알 수 없는 항목입니다. "
                    "[주소], [관심 키워드], [제외 키워드] 중 하나를 써 주세요.")
            current = _SECTIONS[name]
            continue
        if current is None:
            raise ValueError(
                f"설정 파일 {line_no}번째 줄: 항목 이름([주소] 등) 아래에 적어 주세요.")
        if current == "urls":
            values["urls"].append(line)
        else:
            values[current].extend(w.strip() for w in line.split(",") if w.strip())

    urls = list(dict.fromkeys(values["urls"]))  # 같은 주소가 두 번 적혀도 한 번만
    for url in urls:
        if not url.lower().startswith(("http://", "https://")):
            raise ValueError(f"설정 파일의 주소가 올바르지 않습니다: {url}")
    if not urls:
        raise ValueError("설정 파일의 [주소] 아래에 주소가 하나도 없습니다.")
    return Settings(urls=urls, include=values["include"], exclude=values["exclude"])


def load_settings(path):
    """설정 파일을 엽니다. (메모장의 UTF-8, ANSI 저장 방식 모두 읽음)"""
    with open(path, "rb") as f:
        data = f.read()
    try:
        text = data.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = data.decode("cp949")
    return parse_settings(text)


# ---------------------------------------------------------------- 피드 읽기

_ATOM = "{http://www.w3.org/2005/Atom}"


def _text(elem, tag):
    found = elem.find(tag)
    return (found.text or "").strip() if found is not None else ""


def parse_feed(data):
    """피드(RSS 2.0 또는 Atom) 내용을 공고 목록으로 바꿉니다."""
    root = ET.fromstring(data)
    notices = []
    for item in root.iter("item"):                       # RSS
        link = _text(item, "link") or _text(item, "guid")
        if link:
            notices.append(Notice(link, _text(item, "title"),
                                  _text(item, "pubDate"), _text(item, "description")))
    for entry in root.iter(_ATOM + "entry"):             # Atom
        link_el = entry.find(_ATOM + "link")
        link = (link_el.get("href", "") if link_el is not None else "") or _text(entry, _ATOM + "id")
        if link:
            notices.append(Notice(link.strip(), _text(entry, _ATOM + "title"),
                                  _text(entry, _ATOM + "updated") or _text(entry, _ATOM + "published"),
                                  _text(entry, _ATOM + "summary")))
    return notices


# ---------------------------------------------------------------- 키워드

def find_keywords(text, keywords):
    """글 안에 들어 있는 키워드 목록 (영문 대소문자는 구분하지 않음)"""
    lowered = text.casefold()
    return [k for k in keywords if k.casefold() in lowered]


def interest_keywords(notice, settings):
    """관심 공고이면 걸린 관심 키워드 목록을, 아니면 빈 목록을 돌려줍니다."""
    text = notice.title + "\n" + notice.description
    if find_keywords(text, settings.exclude):
        return []
    return find_keywords(text, settings.include)


# ---------------------------------------------------------------- 기록(데이터베이스)

def open_db(path):
    conn = sqlite3.connect(path)
    conn.execute("""CREATE TABLE IF NOT EXISTS seen (
                        link TEXT PRIMARY KEY,
                        title TEXT,
                        first_seen TEXT,
                        last_seen TEXT)""")
    return conn


def check_notices(notices, conn, settings, now_text):
    """공고 목록을 이전 기록과 비교해 분류하고, 기록을 고칩니다.
    기록은 conn.commit() 을 불러야 최종 저장됩니다."""
    result = CheckResult()
    handled = set()
    for n in notices:
        if n.link in handled:          # 여러 피드에 같은 공고가 있으면 한 번만
            continue
        handled.add(n.link)
        row = conn.execute("SELECT title FROM seen WHERE link = ?", (n.link,)).fetchone()
        if row is None:
            result.new.append(n)
            keywords = interest_keywords(n, settings)
            if keywords:
                result.interesting.append((n, keywords))
            else:
                result.others.append(n)
            conn.execute("INSERT INTO seen VALUES (?, ?, ?, ?)",
                         (n.link, n.title, now_text, now_text))
        else:
            if row[0] != n.title:
                result.title_changed.append((row[0], n))
            conn.execute("UPDATE seen SET title = ?, last_seen = ? WHERE link = ?",
                         (n.title, now_text, n.link))
    return result


# ---------------------------------------------------------------- 결과 글

def make_report(now_text, fetch_counts, failed, total, result):
    """결과 파일에 쓸 글을 만듭니다.
    fetch_counts: [(주소, 건수)], failed: [(주소, 이유)]"""
    out = []
    out.append("공고 확인 결과")
    out.append("=" * 40)
    out.append(f"실행 시각: {now_text}")
    out.append("")
    out.append("[주소별로 가져온 건수]")
    for url, count in fetch_counts:
        out.append(f"- {url} : {count}건")
    if not fetch_counts:
        out.append("- (가져온 주소 없음)")
    out.append(f"  합계 {total}건")
    out.append("")
    out.append(f"[새 공고 수] {len(result.new)}건")
    out.append("")
    out.append(f"[관심 공고] {len(result.interesting)}건")
    for i, (n, keywords) in enumerate(result.interesting, start=1):
        out.append(f"{i}. {n.title}")
        out.append(f"   날짜: {n.date}")
        out.append(f"   주소: {n.link}")
        out.append(f"   걸린 키워드: {', '.join(keywords)}")
    if not result.interesting:
        out.append("- 없음")
    out.append("")
    out.append(f"[그 밖의 새 공고] {len(result.others)}건")
    for n in result.others:
        out.append(f"- {n.title}")
    if not result.others:
        out.append("- 없음")
    out.append("")
    out.append(f"[제목이 바뀐 공고] {len(result.title_changed)}건")
    for old, n in result.title_changed:
        out.append(f"- 주소: {n.link}")
        out.append(f"  예전 제목: {old}")
        out.append(f"  바뀐 제목: {n.title}")
    if not result.title_changed:
        out.append("- 없음")
    out.append("")
    out.append(f"[가져오지 못한 주소] {len(failed)}개")
    for url, reason in failed:
        out.append(f"- {url}")
        out.append(f"  이유: {reason}")
    if not failed:
        out.append("- 없음")
    return "\n".join(out) + "\n"


def make_log_line(now_text, url_count, fetch_counts, failed, total, result, report_name):
    return (f"{now_text} | 주소 {url_count}개 중 {len(fetch_counts)}개 성공"
            f" | 가져온 공고 {total}건 | 새 공고 {len(result.new)}건"
            f" | 관심 공고 {len(result.interesting)}건"
            f" | 제목 바뀜 {len(result.title_changed)}건"
            f" | 실패 주소 {len(failed)}개 | {report_name}")
