"""ALB balance is evaluated only on synchronized, observed Undertow intervals."""
import json
import os
from pathlib import Path
import re
import tempfile
import unittest
from zipfile import ZipFile

import test_report_overview as report


class AlignedTaskRps(unittest.TestCase):
    def test_live_and_rebuilt_summaries(self):
        report.SHELL = os.environ.get("HPROF_TEST_POWERSHELL", report.SHELL)
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            epoch = 1797330000
            prefix = Path("front/logs/inter-api/mid")
            header = "epoch,server,listener_type,listener,request-count,error-count,processing-time,record_request_start_time\n"
            # Use a different rate outside the overlapping window. Only the complete
            # shared 10-second intervals (T+10..30) are comparable for the second run.
            for case, a, b in (
                ("disjoint", [(0, 0), (10, 100), (20, 200), (30, 300)],
                 [(1000, 0), (1010, 1000), (1020, 2000), (1030, 3000)]),
                ("shared", [(0, 0), (10, 100), (20, 200), (30, 300)],
                 [(10, 0), (20, 100), (30, 200), (40, 3200)]),
                ("uneven", [(0, 0), (10, 100), (20, 200)],
                 [(0, 0), (10, 1000), (20, 2000)]),
            ):
                for task, series in (("task-A", a), ("task-B", b)):
                    perf = root / case / prefix / task / "perf"
                    perf.mkdir(parents=True)
                    (perf / "cli_undertow.csv").write_text(
                        header + "".join(f"{epoch + sec},default,http,default,{n},0,{n * 1000000},true\n"
                                         for sec, n in series), encoding="utf-8")
                report.run_report("-InputPath", root / case, "-OutputPath", root / (case + "-out"),
                                  "-NoItemGuide")

            def summary(folder):
                path = next(folder.rglob("perf_summary_*.xlsx"))
                sheets = report.read_sheets(path)
                return "\n".join(v for cells in sheets.values() for v in cells.values())

            neg = summary(root / "disjoint-out")
            self.assertIn("ALB のリクエストの分配は比較できません", neg)
            self.assertNotIn("タスク間のリクエスト 毎秒に偏りがあります", neg)
            pos = summary(root / "shared-out")
            self.assertRegex(pos, r"同期区間 20(?:\.0)? 秒・リクエスト 毎秒 中央値 10(?:\.0)? ")
            self.assertNotIn("タスク間のリクエスト 毎秒に偏りがあります", pos)
            self.assertIn("タスク間のリクエスト 毎秒に偏りがあります", summary(root / "uneven-out"))

            books = list((root / "shared-out").rglob("perf_report_*.xlsx"))
            rebuilt = root / "rebuilt"
            rebuilt.mkdir()
            for book in books:
                (rebuilt / book.name).write_bytes(book.read_bytes())
            report.run_report("-SummaryFrom", rebuilt, "-SummaryAll")
            self.assertRegex(summary(rebuilt), r"同期区間 20(?:\.0)? 秒・リクエスト 毎秒 中央値 10(?:\.0)? ")
            # Simulate legacy digest: whole-run averages remain, synchronized samples do not.
            legacy = root / "legacy"
            legacy.mkdir()
            digest_entry = "customXml/item1.xml"
            for book in books:
                with ZipFile(book) as old, ZipFile(legacy / book.name, "w") as new:
                    for name in old.namelist():
                        payload = old.read(name)
                        if name == digest_entry:
                            xml = payload.decode("utf-8")
                            match = re.search(r"<!\[CDATA\[(.*?)\]\]>", xml, flags=re.S)
                            data = json.loads(match[1])
                            self.assertTrue(data.pop("httpIntervals"))
                            payload = (xml[:match.start(1)] + json.dumps(data) + xml[match.end(1):]).encode("utf-8")
                        new.writestr(name, payload)
            report.run_report("-SummaryFrom", legacy, "-SummaryAll")
            self.assertIn("ALB のリクエストの分配は比較できません", summary(legacy))


if __name__ == "__main__":
    unittest.main()
