"""Generated workbooks and rebuilt summaries must agree about unobserved metrics."""
import json
import os
from pathlib import Path
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import test_report_overview as report


def digest(path):
    with ZipFile(path) as book:
        return json.loads(ET.fromstring(book.read("customXml/item1.xml")).text)


def summary(path):
    return "\n".join(report.read_sheets(path)["サマリー"].values())


def copy_with_digest(book, dest, data):
    with ZipFile(book) as src, ZipFile(dest / book.name, "w", ZIP_DEFLATED) as target:
        for name in src.namelist():
            payload = src.read(name)
            if name == "customXml/item1.xml":
                xml = ET.fromstring(payload)
                xml.text = json.dumps(data)
                payload = ET.tostring(xml, encoding="utf-8")
            target.writestr(name, payload)


class ReportFixes31214(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        report.SHELL = os.environ.get("HPROF_TEST_POWERSHELL", report.SHELL)
        work = tempfile.TemporaryDirectory()
        cls.addClassCleanup(work.cleanup)
        cls.root = root = Path(work.name)
        start = 1792851105
        tasks = root / "in/front/logs/intra-api/mid"
        for task in ("off", "mixed"):
            perf = tasks / task / "perf"
            perf.mkdir(parents=True)
            report.write_csv(perf / "cpu_sched.csv", "timestamp,epoch,jboss_cpu_cores", [
                ("2026-10-24 23:11:45", start, 0.1), ("2026-10-24 23:12:35", start + 50, 0.2)])
            # Measurements on either side of a disabled period are independent.
            periods = [("false", 0)] * 6 if task == "off" else [
                ("false", 0), ("true", 500), ("true", 600), ("false", 0), ("true", 10), ("true", 30)]
            report.write_csv(perf / "cli_undertow.csv",
                             "epoch,listener,statistics_enabled,request-count,error-count,record_request_start_time,processing-time",
                             [(start + i * 10, "main", flag, n, 0, "true", n * 10000000)
                              for i, (flag, n) in enumerate(periods)])
            report.write_csv(perf / "cli_transactions.csv",
                             "epoch,statistics_enabled,number-of-committed-transactions",
                             [(start + i * 10, flag, n) for i, (flag, n) in enumerate(periods)])
            report.write_csv(perf / "cli_datasource.csv",
                             "epoch,ds_type,ds_name,max_pool_size,statistics_enabled,InUseCount,ActiveCount,WaitCount",
                             [(start + i * 10, "ds", name, size, enabled, used, active, wait)
                              for name, size, enabled, used, active, waits in [
                                  ("Mixed", 50, "true", 1, 1, ["", ""] if task == "mixed" else [0, 0]),
                                  ("Waiting", 15, "true", "", 2, [0, 5]),
                                  ("NoStats", 20, "false", 0, 0, [0, 0]),
                                  ("NoWait", 30, "true", 2, 2, ["", ""])]
                              for i, wait in enumerate(waits)])
        cls.perf = tasks / "mixed/perf"
        out = root / "out"
        report.run_report("-InputPath", root / "in", "-OutputPath", out, "-NoItemGuide")
        cls.off, cls.mixed = [next(out.rglob(f"perf_report_*_{task}.xlsx")) for task in ("off", "mixed")]
        cls.guide_name = next(out.rglob("perf_summary_*.xlsx")).name.replace("perf_summary_", "perf_item_guide_", 1)
        report.run_report("-SummaryFrom", out, "-SummaryAll")
        cls.summaries = [summary(path) for path in out.rglob("perf_summary_*.xlsx")]

    def test_disabled_statistics_are_unknown(self):
        data = digest(self.off)
        self.assertFalse(set(data["metrics"]) & {"req", "rps", "err", "errp", "ptime", "tps"})
        self.assertFalse(data["httpIntervals"])
        text = summary(self.off)
        self.assertIn("HTTP の統計が無効", text)
        self.assertIn("トランザクションの統計が無効", text)
        self.assertNotIn("HTTP のリクエストは 0 件", text)

    def test_reenabled_statistics_need_new_baselines(self):
        data = digest(self.mixed)
        self.assertEqual([100, 20], [row["Requests"] for row in data["httpIntervals"]])
        self.assertEqual(120, data["metrics"]["req"])
        self.assertEqual(6, data["metrics"]["tps"])
        self.assertEqual(10, data["metrics"]["ptime"])
        self.assertNotIn("rps", data["metrics"])
        self.assertNotIn("msreq", data["metrics"])
        self.assertNotIn("累計値のリセットを", summary(self.mixed))

    def test_missing_peak_is_not_zero(self):
        pools = {p["Name"]: p for p in digest(self.mixed)["ana"]["Db"]["Pools"]}
        self.assertIsNone(pools["Waiting"]["PeakUse"])
        self.assertIsNone(pools["Waiting"]["UseR"])
        self.assertEqual(5, pools["Waiting"]["Wait"])
        self.assertNotIn("最大 0 本・ピーク使用率 0%", summary(self.mixed))

    def test_pool_baseline_after_statistics_resume(self):
        perf = self.root / "restart" / "perf"
        perf.mkdir(parents=True)
        rows = [("true", 1, 100), ("true", 2, 140), ("FALSE", 99, 2000), ("true", 3, 180), ("true", 1, 187)]
        report.write_csv(perf / "cli_datasource.csv",
                         "epoch,ds_type,ds_name,statistics_enabled,max_pool_size,InUseCount,WaitCount",
                         [(1792851105 + i * 10, "ds", name, flag, 20, used, waits)
                          for i, (flag, n, wait) in enumerate(rows)
                          for name, used, waits in (("Resume", n, wait), ("Low", 1, 0), ("Idle", 0, 0))])
        path = self.root / "restart.xlsx"
        report.run_report("-InputPath", perf, "-OutputPath", path, "-NoItemGuide")
        pools = {p["Name"]: p for p in digest(path)["ana"]["Db"]["Pools"]}
        pool = pools["Resume"]
        self.assertEqual(3, pool["PeakUse"])
        self.assertEqual(47, pool["Wait"])
        self.assertFalse(pool["HitMax"])
        self.assertIn("一部の期間で統計が無効", summary(path))
        for name in ("Low", "Idle"):
            self.assertEqual("判断できません (データ不足)", pools[name]["Eval"])
            self.assertEqual(20, pools[name]["RecMax"])

    def test_zero_during_enabled_intervals_is_measured(self):
        perf = self.root / "zero" / "perf"
        perf.mkdir(parents=True)
        rows = [(1792851105 + i * 10, "main", flag, val)
                for i, (flag, val) in enumerate([("false", 0), ("true", 40), ("true", 40), ("false", 0)])]
        report.write_csv(perf / "cli_undertow.csv", "epoch,listener,statistics_enabled,request-count", rows)
        path = self.root / "zero.xlsx"
        report.run_report("-InputPath", perf, "-OutputPath", path, "-NoItemGuide")
        data = digest(path)
        self.assertEqual(0, data["metrics"]["req"])
        self.assertEqual(0, data["metrics"]["rps"])
        self.assertEqual([0], [row["Requests"] for row in data["httpIntervals"]])

    def test_no_shrink_based_on_another_task(self):
        self.assertEqual(2, len(self.summaries))
        for text in self.summaries:
            self.assertIn("Mixed: 現在 100 接続", text)
            self.assertNotIn("Mixed: 現在 100 → 推奨 10", text)
            self.assertNotIn("現在の上限合計 60（統計無効）", text)
            self.assertIn("Waiting: 同時使用数は不明", text)
            self.assertIn("期間中の待ち 10 件", text)
            # 100 (hold) + 2 * 19 (measured waits) + 40 (disabled) + 60 (no wait data)
            self.assertIn("推奨値にした場合 238 本", text)
            self.assertIn("最大使用数の合計は算出していません", text)

    def test_explicit_task_name_cannot_be_overwritten_by_guide(self):
        dest = self.root / "collision"
        path = dest / self.guide_name
        report.run_report("-InputPath", self.perf, "-OutputPath", path)
        self.assertEqual("mixed", digest(path)["who"]["LogId"])
        self.assertTrue(path.with_name(path.stem + "_2.xlsx").is_file())
        report.run_report("-SummaryFrom", dest, "-SummaryAll")
        self.assertEqual(1, len(list(dest.rglob("perf_summary_*.xlsx"))))

    def test_existing_directory_with_xlsx_suffix_is_a_directory(self):
        dest = self.root / "reports.xlsx"
        dest.mkdir()
        report.run_report("-InputPath", self.perf, "-OutputPath", dest, "-NoItemGuide")
        self.assertEqual("mixed", digest(next(dest.rglob("perf_report_*.xlsx")))["who"]["LogId"])
        self.assertEqual([], list(dest.rglob(".perfrpt_*.tmp")))

    def test_invalid_excel_date_does_not_block_other_reports(self):
        dest = self.root / "bad-date"
        dest.mkdir()
        data = digest(self.off)
        data["tMax"] = 1792851155  # Unix seconds are outside the Excel serial date range.
        copy_with_digest(self.off, dest, data)
        (dest / self.mixed.name).write_bytes(self.mixed.read_bytes())
        report.run_report("-SummaryFrom", dest, "-SummaryAll")
        text = summary(next(dest.rglob("perf_summary_*.xlsx")))
        self.assertIn("期間中の待ち 5 件", text)
        self.assertNotIn("期間中の待ち 10 件", text)

    def test_rebuild_handles_separate_windows_and_bad_intervals(self):
        # The two windows have equal lengths. Only the earlier window is used.
        for bad in (False, True):
            dest = self.root / ("bad" if bad else "tie")
            dest.mkdir()
            for book in (self.off, self.mixed):
                data = digest(book)
                rows = digest(self.mixed)["httpIntervals"]
                if book == self.off:
                    rows[1]["Requests"] = "invalid" if bad else 1000
                data["httpIntervals"] = rows
                copy_with_digest(book, dest, data)
            report.run_report("-SummaryFrom", dest, "-SummaryAll")
            text = summary(next(dest.rglob("perf_summary_*.xlsx")))
            self.assertIn("期間中の待ち 10 件", text)
            if bad:
                self.assertIn("ALB のリクエストの分配は比較できません", text)
            else:
                self.assertRegex(text, r"同期区間 10(?:\.0)? 秒・リクエスト 毎秒 中央値 10(?:\.0)? ")


if __name__ == "__main__":
    unittest.main()
