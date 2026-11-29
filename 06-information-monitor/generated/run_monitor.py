"""
공고 확인을 한 번 실행합니다. ("공고확인.bat" 을 더블클릭하면 이 파일이 실행됩니다)
"""
import os
import sys
import time
from datetime import datetime

import monitor_core as core
import monitor_fetch

HERE = os.path.dirname(os.path.abspath(__file__))
SETTINGS_FILE = "설정.txt"
DB_FILE = "공고기록.db"
RESULT_DIR = "결과"
LOG_FILE = "실행기록.txt"


def append_log(base_dir, line):
    with open(os.path.join(base_dir, LOG_FILE), "a", encoding="utf-8") as f:
        f.write(line + "\n")


def run(base_dir=HERE, fetch_func=monitor_fetch.fetch, sleep=time.sleep, now=None):
    """한 번 실행하고 결과 파일 경로를 돌려줍니다."""
    now = now or datetime.now()
    now_text = now.strftime("%Y-%m-%d %H:%M:%S")

    settings = core.load_settings(os.path.join(base_dir, SETTINGS_FILE))

    fetch_counts, failed, notices = [], [], []
    for url, data, error in monitor_fetch.fetch_all(settings.urls, fetch_func, sleep):
        if error is None:
            try:
                items = core.parse_feed(data)
            except Exception as e:
                error = f"피드 형식을 읽을 수 없음 ({type(e).__name__}: {e})"
        if error is not None:
            failed.append((url, error))
            continue
        fetch_counts.append((url, len(items)))
        notices.extend(items)
    total = len(notices)

    conn = core.open_db(os.path.join(base_dir, DB_FILE))
    try:
        result = core.check_notices(notices, conn, settings, now_text)
        report = core.make_report(now_text, fetch_counts, failed, total, result)

        result_dir = os.path.join(base_dir, RESULT_DIR)
        os.makedirs(result_dir, exist_ok=True)
        stem = "결과_" + now.strftime("%Y-%m-%d_%H-%M-%S")
        path = os.path.join(result_dir, stem + ".txt")
        n = 2
        while os.path.exists(path):
            path = os.path.join(result_dir, f"{stem}_{n}.txt")
            n += 1
        with open(path, "w", encoding="utf-8-sig") as f:   # 메모장에서 한글이 잘 보이게
            f.write(report)
        conn.commit()   # 결과 파일을 쓴 뒤에 기록을 확정
    finally:
        conn.close()

    append_log(base_dir, core.make_log_line(
        now_text, len(settings.urls), fetch_counts, failed, total, result,
        os.path.join(RESULT_DIR, os.path.basename(path))))
    return path, report


def main():
    try:
        path, report = run()
    except Exception as e:
        message = f"실행 중 문제가 생겼습니다: {e}"
        print(message)
        try:
            append_log(HERE, datetime.now().strftime("%Y-%m-%d %H:%M:%S") + " | 실패 | " + str(e))
        except Exception:
            pass
        return 1
    print(report)
    print(f"결과 파일: {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
