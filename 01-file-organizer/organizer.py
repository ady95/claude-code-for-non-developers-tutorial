"""파일 자동 정리 도구 (「비개발자를 위한 Claude Code 따라하기」 프로젝트 1 완성 예시)

한 폴더 안의 파일을 종류별 또는 날짜별 하위 폴더로 옮깁니다.
- preview : 무엇이 어디로 옮겨질지 보여 주기만 합니다. 파일은 건드리지 않습니다.
- run     : 실제로 옮기고, 옮긴 내역을 정리기록.json 에 남깁니다.
- undo    : 마지막 run 을 되돌려 파일을 원래 자리로 옮깁니다.

파일을 지우지 않습니다. 내용이 같은 파일은 '중복_확인필요' 폴더로 옮기기만 합니다.
하위 폴더 안의 파일은 건드리지 않습니다.

사용 예:
    python organizer.py preview 정리연습
    python organizer.py run 정리연습 --by date
    python organizer.py undo 정리연습
"""
import argparse
import hashlib
import json
import shutil
import sys
from datetime import datetime
from pathlib import Path

LOG_NAME = "정리기록.json"
DUP_DIR = "중복_확인필요"
ETC_DIR = "기타"

CATEGORIES = {
    "문서": [".doc", ".docx", ".hwp", ".hwpx", ".pdf", ".txt", ".md"],
    "스프레드시트": [".xls", ".xlsx", ".csv"],
    "프레젠테이션": [".ppt", ".pptx"],
    "이미지": [".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp"],
    "압축파일": [".zip", ".7z", ".rar", ".tar", ".gz"],
}


def category_of(path):
    """확장자로 종류 폴더 이름을 정합니다."""
    ext = path.suffix.lower()
    for name, exts in CATEGORIES.items():
        if ext in exts:
            return name
    return ETC_DIR


def month_of(path):
    """수정한 날짜로 '2026-11' 같은 폴더 이름을 정합니다."""
    return datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m")


def file_hash(path):
    """파일 내용의 지문(SHA-256)을 구합니다. 내용이 같으면 지문도 같습니다."""
    digest = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def unique_dest(dest, taken):
    """같은 이름이 이미 있으면 '이름 (2).확장자' 처럼 번호를 붙입니다."""
    candidate = dest
    number = 2
    while candidate.exists() or candidate in taken:
        candidate = dest.with_name(f"{dest.stem} ({number}){dest.suffix}")
        number += 1
    taken.add(candidate)
    return candidate


def make_plan(folder, by):
    """옮길 계획을 만듭니다. 이 함수는 파일을 옮기지 않습니다."""
    # 먼저 만들어진(수정한 날짜가 이른) 파일을 원본으로 보고, 나중 파일을 중복으로 봅니다.
    files = sorted(
        (p for p in folder.iterdir()
         if p.is_file() and p.name != LOG_NAME and not p.name.startswith(".")),
        key=lambda p: (p.stat().st_mtime, len(p.name), p.name),
    )
    first_seen = {}
    taken = set()
    plan = []
    for path in files:
        digest = file_hash(path)
        if digest in first_seen:
            target_dir = DUP_DIR
            note = f"중복 (같은 내용: {first_seen[digest].name})"
        else:
            first_seen[digest] = path
            target_dir = month_of(path) if by == "date" else category_of(path)
            note = ""
        dest = unique_dest(folder / target_dir / path.name, taken)
        plan.append({"src": path, "dest": dest, "note": note})
    return plan


def print_plan(folder, plan):
    if not plan:
        print("정리할 파일이 없습니다.")
        return
    by_dir = {}
    for item in plan:
        by_dir.setdefault(item["dest"].parent.name, []).append(item)
    for dir_name in sorted(by_dir):
        items = sorted(by_dir[dir_name], key=lambda item: item["src"].name)
        print(f"\n[{dir_name}] {len(items)}개")
        for item in items:
            line = f"  {item['src'].name}"
            if item["dest"].name != item["src"].name:
                line += f"  ->  {item['dest'].name}"
            if item["note"]:
                line += f"   ({item['note']})"
            print(line)
    duplicates = sum(1 for item in plan if item["note"])
    print(f"\n전체 {len(plan)}개 파일, 그중 중복 {duplicates}개")


def load_log(folder):
    log_path = folder / LOG_NAME
    if not log_path.exists():
        return []
    return json.loads(log_path.read_text(encoding="utf-8"))


def save_log(folder, runs):
    log_path = folder / LOG_NAME
    if runs:
        log_path.write_text(json.dumps(runs, ensure_ascii=False, indent=2), encoding="utf-8")
    elif log_path.exists():
        log_path.unlink()


def cmd_preview(folder, by):
    plan = make_plan(folder, by)
    print(f"미리보기입니다. 파일은 옮기지 않았습니다. (대상 폴더: {folder})")
    print_plan(folder, plan)
    return 0


def cmd_run(folder, by):
    plan = make_plan(folder, by)
    if not plan:
        print("정리할 파일이 없습니다.")
        return 0
    moves = []
    for item in plan:
        item["dest"].parent.mkdir(exist_ok=True)
        shutil.move(str(item["src"]), str(item["dest"]))
        moves.append({
            "from": item["src"].name,
            "to": str(item["dest"].relative_to(folder).as_posix()),
        })
    runs = load_log(folder)
    runs.append({
        "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "by": by,
        "moves": moves,
    })
    save_log(folder, runs)
    print(f"정리를 마쳤습니다. (대상 폴더: {folder})")
    print_plan(folder, plan)
    print(f"\n되돌리려면: python organizer.py undo \"{folder}\"")
    return 0


def cmd_undo(folder):
    runs = load_log(folder)
    if not runs:
        print("되돌릴 정리 기록이 없습니다.")
        return 1
    last = runs.pop()
    restored = 0
    skipped = []
    for move in reversed(last["moves"]):
        current = folder / move["to"]
        original = folder / move["from"]
        if not current.exists():
            skipped.append(f"{move['to']} (파일이 그 자리에 없음)")
            continue
        if original.exists():
            skipped.append(f"{move['from']} (원래 자리에 같은 이름의 파일이 있음)")
            continue
        shutil.move(str(current), str(original))
        restored += 1
    for dir_name in {Path(move["to"]).parts[0] for move in last["moves"]}:
        directory = folder / dir_name
        if directory.is_dir() and not any(directory.iterdir()):
            directory.rmdir()
    save_log(folder, runs)
    print(f"{last['time']} 에 한 정리를 되돌렸습니다. 원래 자리로 옮긴 파일: {restored}개")
    if skipped:
        print("되돌리지 못한 파일:")
        for line in skipped:
            print(f"  {line}")
        return 1
    return 0


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    parser = argparse.ArgumentParser(description="한 폴더의 파일을 종류별 또는 날짜별로 정리합니다.")
    parser.add_argument("command", choices=["preview", "run", "undo"],
                        help="preview=미리보기, run=실제 정리, undo=마지막 정리 되돌리기")
    parser.add_argument("folder", help="정리할 폴더")
    parser.add_argument("--by", choices=["type", "date"], default="type",
                        help="type=종류별(기본), date=수정한 달별")
    args = parser.parse_args()

    folder = Path(args.folder).resolve()
    if not folder.is_dir():
        print(f"폴더를 찾을 수 없습니다: {folder}")
        return 1
    if args.command == "preview":
        return cmd_preview(folder, args.by)
    if args.command == "run":
        return cmd_run(folder, args.by)
    return cmd_undo(folder)


if __name__ == "__main__":
    sys.exit(main())
