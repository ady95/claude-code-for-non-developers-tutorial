"""
Claude Code가 파일을 고친 직후 자동으로 실행되는 스크립트 (PostToolUse Hook)

하는 일
1. Claude Code가 방금 고친 파일 이름을 받는다.
2. 이 폴더 안의 .py 파일이 아니면 아무것도 하지 않고 끝낸다. (기록도 남기지 않음)
3. .py 파일이면 기준값 검사(check_merge.py)를 실행한다.
4. "hook기록.txt"에 한 줄을 남긴다:  실행 시각 | 고친 파일 | 통과/실패
5. 검사가 실패하면 결과를 Claude에게 돌려보내 다음 작업 전에 알게 한다.
   (종료 코드 2 + 오류 출력 = Claude Code가 Claude에게 전달하는 약속된 방식)
"""

import json
import os
import subprocess
import sys
from datetime import datetime
from pathlib import Path

# 작업 폴더: Claude Code가 알려 주는 프로젝트 폴더, 없으면 이 파일 기준 두 단계 위
PROJECT = Path(os.environ.get("CLAUDE_PROJECT_DIR") or Path(__file__).resolve().parents[2]).resolve()
PYTHON = PROJECT / ".venv" / "Scripts" / "python.exe"  # 이 폴더의 가상 환경 파이썬
CHECK = PROJECT / "check_merge.py"                     # 기준값 검사 프로그램
LOG = PROJECT / "hook기록.txt"                          # 실행 기록 파일
TIMEOUT_SEC = 100                                      # 검사가 이보다 오래 걸리면 실패로 본다


def write_log(file_label, result):
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG, "a", encoding="utf-8") as f:
        f.write(f"{now} | {file_label} | {result}\n")


def main():
    # Claude Code가 보내 주는 정보(JSON)에서 고친 파일 경로를 꺼낸다
    try:
        data = json.loads(sys.stdin.buffer.read().decode("utf-8") or "{}")
    except ValueError:
        return 0
    tool_input = data.get("tool_input") or {}
    raw = tool_input.get("file_path") or tool_input.get("notebook_path") or ""
    if not raw:
        return 0

    path = Path(raw).resolve()

    # .py 가 아니면 검사하지 않는다
    if path.suffix.lower() != ".py":
        return 0
    # 이 폴더 밖의 파일이거나 가상 환경(.venv) 안의 파일이면 검사하지 않는다
    try:
        rel = path.relative_to(PROJECT)
    except ValueError:
        return 0
    if rel.parts and rel.parts[0] == ".venv":
        return 0

    label = str(rel)

    # 기준값 검사 실행
    try:
        proc = subprocess.run(
            [str(PYTHON), "-X", "utf8", str(CHECK)],
            cwd=str(PROJECT),
            capture_output=True,
            timeout=TIMEOUT_SEC,
        )
        output = (proc.stdout + proc.stderr).decode("utf-8", errors="replace")
        passed = proc.returncode == 0
    except subprocess.TimeoutExpired:
        output = f"검사가 {TIMEOUT_SEC}초 안에 끝나지 않았습니다."
        passed = False
    except OSError as e:
        output = f"검사 프로그램을 실행하지 못했습니다: {e}"
        passed = False

    write_log(label, "통과" if passed else "실패")

    if passed:
        return 0

    # 실패: Claude에게 전달할 메시지 (검사 출력의 마지막 60줄)
    tail = "\n".join(output.strip().splitlines()[-60:])
    msg = (
        f"[자동 기준값 검사 실패] '{label}'을(를) 고친 뒤 check_merge.py 검사가 실패했습니다.\n"
        f"다음 작업으로 넘어가기 전에 원인을 확인하고 사용자에게 알리세요.\n\n{tail}\n"
    )
    sys.stderr.buffer.write(msg.encode("utf-8"))
    sys.stderr.flush()
    return 2


if __name__ == "__main__":
    sys.exit(main())
