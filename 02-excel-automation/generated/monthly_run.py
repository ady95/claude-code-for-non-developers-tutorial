"""
매월 매출 취합 + 분석 보고서 한 번에 실행

1. "설정.txt"에서 받은 파일 폴더, 결과 폴더, 대상 연월을 읽는다.
2. 취합(merge_sales.py)을 실행한다. 문제가 생기면 여기서 멈추고 보고서는 만들지 않는다.
3. 분석 보고서(sales_report.py)를 방금 만든 통합 파일로 만든다.
4. 성공이든 실패든 "실행기록.txt"에 한 줄을 덧붙인다.

계산 규칙은 merge_sales.py / sales_report.py 그대로 쓴다. (이 파일은 순서만 정한다)
"""

import configparser
import re
import sys
import time
from datetime import date, datetime
from pathlib import Path

BASE = Path(__file__).resolve().parent
CONFIG_FILE = BASE / "설정.txt"
LOG_FILE = BASE / "실행기록.txt"


class StopRun(Exception):
    """보고서를 만들지 않고 멈춰야 하는 문제. stage = 어느 단계에서 멈췄는지."""

    def __init__(self, stage, message):
        super().__init__(message)
        self.stage = stage


# ---------------------------------------------------------------- 설정 읽기
def read_text(path):
    """메모장이 UTF-8로 저장하든 ANSI(한글 Windows)로 저장하든 읽는다."""
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "cp949"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise StopRun("설정", f"{path.name} 파일의 글자를 읽을 수 없습니다. 메모장에서 UTF-8로 다시 저장해 주세요.")


def to_path(text):
    p = Path(text.strip().strip('"'))
    return p if p.is_absolute() else BASE / p


def load_config():
    if not CONFIG_FILE.exists():
        raise StopRun("설정", f'설정 파일이 없습니다: {CONFIG_FILE.name} (이 프로그램과 같은 폴더에 있어야 합니다)')
    cp = configparser.ConfigParser(comment_prefixes=("#", ";"), inline_comment_prefixes=None)
    try:
        cp.read_string(read_text(CONFIG_FILE))
    except configparser.Error as e:
        raise StopRun("설정", f"설정 파일 형식이 잘못되었습니다. [설정] 줄과 '이름 = 값' 형식을 확인해 주세요. ({e})")
    if not cp.has_section("설정"):
        raise StopRun("설정", "설정 파일에 [설정] 줄이 없습니다.")
    sec = cp["설정"]

    missing = [k for k in ("받은파일폴더", "결과폴더", "대상연월") if not sec.get(k, "").strip()]
    if missing:
        raise StopRun("설정", f"설정 파일에 다음 값이 비어 있거나 없습니다: {', '.join(missing)}")

    ym_text = sec["대상연월"].strip()
    m = re.fullmatch(r"(\d{4})\s*[-./년]\s*(\d{1,2})\s*월?", ym_text)
    if not m or not 1 <= int(m.group(2)) <= 12:
        raise StopRun("설정", f'대상연월 "{ym_text}"을(를) 알아볼 수 없습니다. 2026-11 처럼 적어 주세요.')
    ym = (int(m.group(1)), int(m.group(2)))

    return {"받은파일폴더": to_path(sec["받은파일폴더"]),
            "결과폴더": to_path(sec["결과폴더"]),
            "대상연월": ym}


# ---------------------------------------------------------------- 대상 연월 확인
def check_month(included, ym):
    """합계에 넣은 거래의 거래일이 대상 연월과 맞는지 확인한다.
    - 하나도 맞지 않으면: 폴더나 연월 설정이 틀린 것으로 보고 멈춘다.
    - 일부만 다르면: 멈추지 않고 경고 문구를 돌려준다. (합계 계산은 바꾸지 않음)"""
    from sales_report import to_date

    outside = []
    for r in included:
        d = to_date(r["거래일"])
        if not (d and (d.year, d.month) == ym):
            outside.append(r)
    if included and len(outside) == len(included):
        raise StopRun("취합", f"합계에 넣은 거래 {len(included)}줄 중 대상 연월({ym[0]}-{ym[1]:02d})의 거래가 "
                            "하나도 없습니다. 설정.txt의 대상연월이나 받은파일폴더가 맞는지 확인해 주세요.")
    if outside:
        where = ", ".join(f"{r['파일']} {r['행']}행" for r in outside[:5])
        more = f" 외 {len(outside) - 5}줄" if len(outside) > 5 else ""
        return (f"거래일이 대상 연월이 아니거나 비어 있는 줄 {len(outside)}줄 ({where}{more}) "
                "- 합계에는 그대로 포함됨, 주차별 표에는 빠짐")
    return ""


# ---------------------------------------------------------------- 실행 기록
def write_log(info):
    """실행기록.txt에 한 줄 덧붙인다. 처음이면 맨 위에 설명 줄을 넣는다."""
    def num(key, unit):
        v = info.get(key)
        return "-" if v is None else f"{v:,.0f}{unit}"

    parts = [
        info["시각"],
        info["결과"],
        f"대상 {info.get('대상연월', '-')}",
        f"읽은 파일 {num('파일수', '개')}",
        f"전체 {num('전체', '줄')}",
        f"합계에 넣음 {num('포함', '줄')}",
        f"제외 {num('제외', '줄')}",
        f"전체 합계 {num('합계', '원')}",
        f"걸린 시간 {info['걸린시간']:.1f}초",
    ]
    if info.get("비고"):
        parts.append(f"비고: {info['비고']}")
    line = " | ".join(parts)

    new = not LOG_FILE.exists()
    with open(LOG_FILE, "a", encoding="utf-8-sig" if new else "utf-8", newline="\r\n") as f:
        if new:
            f.write("# 매출 취합 실행기록 (실행할 때마다 맨 아래에 한 줄씩 추가됩니다)\n")
        f.write(line + "\n")
    return line


# ---------------------------------------------------------------- 실행
def run(info):
    cfg = load_config()
    ym = cfg["대상연월"]
    info["대상연월"] = f"{ym[0]}-{ym[1]:02d}"
    prefix = f"{ym[0]}년{ym[1]:02d}월"
    print(f"대상 연월   : {ym[0]}년 {ym[1]}월")
    print(f"받은 파일   : {cfg['받은파일폴더']}")
    print(f"결과 저장   : {cfg['결과폴더']}")

    # 1단계: 취합
    print("\n[1/2] 취합을 시작합니다.")
    import merge_sales
    try:
        merged = merge_sales.run(cfg["받은파일폴더"], cfg["결과폴더"], prefix)
    except merge_sales.MergeError as e:
        raise StopRun("취합", str(e))
    except Exception as e:
        raise StopRun("취합", f"예상하지 못한 문제가 생겼습니다: {e}")
    for k in ("파일수", "전체", "포함", "제외", "합계"):
        info[k] = merged[k]
    if merged["제외이유"]:
        info["비고"] = "제외 이유 - " + ", ".join(f"{k} {v}줄" for k, v in merged["제외이유"].items())

    if merged["포함"] == 0:
        raise StopRun("취합", "합계에 넣을 수 있는 거래가 한 줄도 없습니다. 받은 파일과 제외목록을 확인해 주세요.")
    warning = check_month(merged["포함목록"], ym)
    if warning:
        print(f"\n[주의] {warning}")
        info["비고"] = "; ".join(x for x in (info.get("비고"), warning) if x)

    # 2단계: 보고서
    print("\n[2/2] 분석 보고서를 만듭니다.")
    import sales_report
    try:
        all_ok, _ = sales_report.run(merged["결과파일"], cfg["결과폴더"], prefix, ym)
    except Exception as e:
        raise StopRun("보고서", f"보고서를 만드는 중 문제가 생겼습니다: {e}")
    if not all_ok:
        raise StopRun("보고서", "보고서는 저장했지만 검증에서 합계가 맞지 않습니다. 보고서의 '검증' 시트를 확인해 주세요.")


def main():
    start = time.perf_counter()
    info = {"시각": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "결과": "성공"}
    code = 0
    try:
        run(info)
    except StopRun as e:
        code = 1
        info["결과"] = f"실패({e.stage})"
        info["비고"] = "; ".join(x for x in (str(e), info.get("비고")) if x)
        print("\n" + "!" * 60)
        print(f" [{e.stage} 단계에서 멈춤] {e}")
        if e.stage in ("설정", "취합"):
            print(" 보고서는 만들지 않았습니다.")
        print("!" * 60)
    except Exception as e:
        code = 1
        info["결과"] = "실패"
        info["비고"] = f"예상하지 못한 문제: {e}"
        print(f"\n[오류] 예상하지 못한 문제가 생겼습니다: {e}")
    info["걸린시간"] = time.perf_counter() - start

    try:
        line = write_log(info)
        print(f"\n실행기록.txt에 남긴 내용:\n  {line}")
    except PermissionError:
        print("\n[주의] 실행기록.txt가 다른 프로그램에서 열려 있어 기록하지 못했습니다.")
    print("\n" + ("모든 작업을 마쳤습니다." if code == 0 else "작업이 중간에 멈췄습니다. 위 내용을 확인해 주세요."))
    return code


if __name__ == "__main__":
    sys.exit(main())
