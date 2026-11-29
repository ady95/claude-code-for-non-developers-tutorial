"""
자동 검사입니다. 인터넷에 접속하지 않고 "sample" 폴더의 파일과 임시 데이터베이스로 검사합니다.
"검사실행.bat" 을 더블클릭하면 실행됩니다.
"""
import os
import shutil
import tempfile
import unittest
from datetime import datetime

import monitor_core as core
import monitor_fetch
import run_monitor

HERE = os.path.dirname(os.path.abspath(__file__))
SAMPLE = os.path.join(HERE, "sample")
SETTINGS = core.Settings(urls=["x"], include=["소상공인", "디지털", "AI", "자동화"],
                         exclude=["마감", "취소"])


def read_sample(name):
    with open(os.path.join(SAMPLE, name), "rb") as f:
        return core.parse_feed(f.read())


def ends(notices):
    return sorted(n.link.rsplit("/", 1)[-1] for n in notices)


class SampleScenario(unittest.TestCase):
    """요청서의 검사 시나리오: day1 → day2 → day2 한 번 더"""

    def test_day1_day2_day2(self):
        conn = core.open_db(":memory:")   # 임시 데이터베이스

        day1 = read_sample("feed_day1.xml")
        r1 = core.check_notices(day1, conn, SETTINGS, "1일차")
        conn.commit()
        self.assertEqual(len(day1), 12)
        self.assertEqual(len(r1.new), 12)
        self.assertEqual(ends(n for n, _ in r1.interesting), ["101", "103", "109", "112"])
        self.assertEqual(len(r1.title_changed), 0)

        day2 = read_sample("feed_day2.xml")
        r2 = core.check_notices(day2, conn, SETTINGS, "2일차")
        conn.commit()
        self.assertEqual(len(day2), 15)
        self.assertEqual(len(r2.new), 3)
        self.assertEqual(ends(n for n, _ in r2.interesting), ["113", "115"])
        self.assertEqual(ends(n for _, n in r2.title_changed), ["103"])

        r3 = core.check_notices(read_sample("feed_day2.xml"), conn, SETTINGS, "3회차")
        self.assertEqual(len(r3.new), 0)
        self.assertEqual(len(r3.title_changed), 0)


class KeywordRules(unittest.TestCase):
    def notice(self, title, desc=""):
        return core.Notice("https://e.com/1", title, "", desc)

    def test_exclude_wins(self):
        self.assertEqual(core.interest_keywords(self.notice("소상공인 지원 마감"), SETTINGS), [])

    def test_description_counts(self):
        self.assertEqual(core.interest_keywords(self.notice("교육 안내", "업무 자동화"), SETTINGS),
                         ["자동화"])

    def test_case_insensitive(self):
        self.assertEqual(core.interest_keywords(self.notice("ai 교육"), SETTINGS), ["AI"])

    def test_no_keyword(self):
        self.assertEqual(core.interest_keywords(self.notice("주차장 안내"), SETTINGS), [])


class SettingsFile(unittest.TestCase):
    def test_parse(self):
        s = core.parse_settings("# 설명\n[주소]\nhttps://a.com/f.xml\n\n"
                                "[관심 키워드]\n소상공인, AI\n디지털\n[제외키워드]\n마감\n")
        self.assertEqual(s.urls, ["https://a.com/f.xml"])
        self.assertEqual(s.include, ["소상공인", "AI", "디지털"])
        self.assertEqual(s.exclude, ["마감"])

    def test_no_url(self):
        with self.assertRaises(ValueError):
            core.parse_settings("[관심 키워드]\nAI\n")

    def test_unknown_section(self):
        with self.assertRaises(ValueError):
            core.parse_settings("[주소들]\nhttps://a.com\n")

    def test_real_settings_file_reads(self):
        s = core.load_settings(os.path.join(HERE, "설정.txt"))
        self.assertEqual(len(s.urls), 1)
        self.assertEqual(s.include, ["소상공인", "디지털", "AI", "자동화"])
        self.assertEqual(s.exclude, ["마감", "취소"])


class Politeness(unittest.TestCase):
    def test_wait_between_requests_and_no_retry(self):
        calls, waits = [], []

        def fake_fetch(url):
            calls.append(url)
            if url == "bad":
                raise OSError("연결 실패")
            return b"<rss/>"

        out = monitor_fetch.fetch_all(["a", "bad", "c"], fake_fetch, waits.append)
        self.assertEqual(calls, ["a", "bad", "c"])          # 주소마다 딱 한 번
        self.assertEqual(waits, [2, 2])                     # 요청 사이 2초
        self.assertIsNone(out[1][1])
        self.assertIn("연결 실패", out[1][2])


class WholeRun(unittest.TestCase):
    """실행 전체(설정 → 가져오기 → 결과 파일 → 실행기록)를 임시 폴더에서 검사"""

    def setUp(self):
        self.dir = tempfile.mkdtemp()
        with open(os.path.join(self.dir, "설정.txt"), "w", encoding="utf-8") as f:
            f.write("[주소]\nhttps://e.com/feed\nhttps://e.com/broken\n"
                    "[관심 키워드]\n소상공인, 디지털, AI, 자동화\n[제외 키워드]\n마감, 취소\n")
        self.feed = "feed_day1.xml"

    def tearDown(self):
        shutil.rmtree(self.dir)

    def fake_fetch(self, url):
        if url.endswith("broken"):
            raise OSError("가짜 오류")
        with open(os.path.join(SAMPLE, self.feed), "rb") as f:
            return f.read()

    def test_run_twice(self):
        path1, report1 = run_monitor.run(self.dir, self.fake_fetch, lambda s: None,
                                         datetime(2026, 12, 1, 9, 0, 0))
        self.assertTrue(os.path.basename(path1).startswith("결과_2026-12-01_09-00-00"))
        self.assertIn("[새 공고 수] 12건", report1)
        self.assertIn("[관심 공고] 4건", report1)
        self.assertIn("https://e.com/broken", report1.split("[가져오지 못한 주소]")[1])

        self.feed = "feed_day2.xml"
        _, report2 = run_monitor.run(self.dir, self.fake_fetch, lambda s: None,
                                     datetime(2026, 12, 2, 9, 0, 0))
        self.assertIn("[새 공고 수] 3건", report2)
        self.assertIn("[제목이 바뀐 공고] 1건", report2)

        with open(os.path.join(self.dir, "실행기록.txt"), encoding="utf-8") as f:
            self.assertEqual(len(f.read().splitlines()), 2)


if __name__ == "__main__":
    unittest.main(verbosity=2)
