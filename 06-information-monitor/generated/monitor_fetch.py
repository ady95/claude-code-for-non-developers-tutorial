"""
인터넷에서 피드를 가져오는 부분입니다.

수집 예절
- 주소 하나에 한 번만 요청합니다. (실패해도 다시 시도하지 않음)
- 주소가 여러 개면 요청 사이에 2초 이상 쉽니다.
"""
import time
import urllib.request

WAIT_SECONDS = 2
TIMEOUT_SECONDS = 30
MAX_BYTES = 5 * 1024 * 1024   # 피드 하나에 5MB 까지만 받음


def fetch(url):
    """주소 하나의 내용을 가져옵니다. 실패하면 오류가 납니다."""
    request = urllib.request.Request(url, headers={"User-Agent": "notice-monitor/1.0"})
    with urllib.request.urlopen(request, timeout=TIMEOUT_SECONDS) as response:
        data = response.read(MAX_BYTES + 1)
    if len(data) > MAX_BYTES:
        raise ValueError("내용이 너무 큽니다 (5MB 초과)")
    return data


def fetch_all(urls, fetch_func=fetch, sleep=time.sleep):
    """주소 목록을 차례로 가져옵니다.
    돌려주는 값: [(주소, 내용 또는 None, 실패 이유 또는 None)]"""
    results = []
    for i, url in enumerate(urls):
        if i > 0:
            sleep(WAIT_SECONDS)
        try:
            results.append((url, fetch_func(url), None))
        except Exception as e:
            results.append((url, None, f"{type(e).__name__}: {e}"))
    return results
