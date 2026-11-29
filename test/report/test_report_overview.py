"""Generate small reports and verify their opening analysis. Pass powershell.exe or pwsh as argv[1]."""
import csv
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
import uuid
from xml.etree import ElementTree as ET
from zipfile import ZipFile


SCRIPT = Path(__file__).resolve().parents[2] / "report" / "New-PerfMetricsReport.ps1"
SHELL = "powershell.exe" if os.name == "nt" else "pwsh"
TITLE = "概要（要旨）・雑感"
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def run_report(*args):
    result = subprocess.run([SHELL, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                             str(SCRIPT), *map(str, args)], stdout=subprocess.PIPE,
                            stderr=subprocess.STDOUT)
    if result.returncode:
        try:
            message = result.stdout.decode("utf-8")
        except UnicodeDecodeError:
            message = result.stdout.decode("mbcs" if os.name == "nt" else "utf-8", "replace")
        raise AssertionError(message)


def read_sheets(path):
    with ZipFile(path) as book:
        names = ET.fromstring(book.read("xl/workbook.xml")).findall(".//m:sheet", NS)
        sheets = {}
        for index, sheet in enumerate(names, 1):
            root = ET.fromstring(book.read(f"xl/worksheets/sheet{index}.xml"))
            sheets[sheet.get("name")] = {
                cell.get("r"): "".join(cell.itertext())
                for cell in root.findall(".//m:sheetData/m:row/m:c", NS)
            }
        return sheets


def write_csv(path, header, rows):
    with path.open("w", newline="", encoding="utf-8") as out:
        writer = csv.writer(out)
        writer.writerow(header.split(","))
        writer.writerows(rows)


class ReportOverview(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        root = Path(tempfile.gettempdir()).resolve() / ("perf_overview_" + uuid.uuid4().hex)
        root.mkdir()
        cls.addClassCleanup(shutil.rmtree, root)
        cls.out = root / "output"
        source = root / "input"
        front = source / "front/logs/intra-web/mid/task-front/perf"
        back = source / "back/logs/intra-api/mid/task-back/perf"
        for directory in (front, back):
            directory.mkdir(parents=True)
        # Two simultaneous listeners (10 + 20 requests/s), a 45 s collection gap,
        # and slower requests during that gap. Expected weighted mean = 60.625 ms.
        counts = [0, 5, 10, 15, 60, 65, 70, 75, 80]
        rows = []
        for sec in counts:
            for listener, rate in (("http", 10), ("https", 20)):
                slow = min(max(sec - 15, 0), 45)
                total_ns = rate * ((sec - slow) * 10 + slow * 100) * 1_000_000
                rows.append((1792800000 + sec, "main", listener, listener, "true",
                             sec * rate, 0, total_ns))
        write_csv(front / "cli_undertow.csv",
                  "epoch,server,listener_type,listener,record_request_start_time,request-count,error-count,processing-time", rows)
        # One snapshot gives a cumulative request count, but no interval throughput.
        write_csv(back / "cli_undertow.csv", "epoch,server,listener_type,listener,request-count",
                  [(1792800000, "main", "http", "http", 52)])
        # top reports percent of a core. All points represent 0.5 cores.
        write_csv(back / "os_top_summary.csv", "epoch,cpu_id",
                  [(1792800000 + sec, 90) for sec in counts])
        write_csv(back / "os_top_process.csv", "epoch,role,pid,cpu_pct",
                  [(1792800000 + sec, "jboss", 10, 50) for sec in counts])
        write_csv(back / "cli_datasource.csv", "epoch,ds_name,ds_type,InUseCount,max_pool_size,WaitCount",
                  [(1792800000 + sec, "AppDS", "xa", 5, 5, i) for i, sec in enumerate(counts)])
        run_report("-InputPath", source, "-OutputPath", cls.out, "-UseRecordedTime", "-NoItemGuide")
        cls.front = next(cls.out.glob("perf_report_*task-front.xlsx"))
        cls.back = next(cls.out.glob("perf_report_*task-back.xlsx"))
        cls.input_back = back
        cls.summary = next(cls.out.glob("perf_summary_*.xlsx"))

    def test_container_report(self):
        sheet = read_sheets(self.front)["サマリー"]
        self.assertIn(TITLE, sheet["A5"])
        self.assertEqual(("要旨", "雑感"), (sheet["A6"], sheet["A7"]))
        details = sheet[next("B" + ref[1:] for ref, text in sheet.items() if text == "試験の概要")]
        self.assertIn("2,400 件", details)
        self.assertIn("ピークは 30.0 件/秒", details)
        self.assertIn("60.6 ms", details)
        self.assertIn("00:01:05～00:01:20", details)
        with ZipFile(self.front) as book:
            metrics = json.loads(ET.fromstring(book.read("customXml/item1.xml")).text)["metrics"]
        self.assertEqual(2400, metrics["req"])
        self.assertAlmostEqual(60.625, metrics["ptime"])

    def test_sparse_data_and_top_fallback(self):
        sheet = read_sheets(self.back)["サマリー"]
        details = sheet[next("B" + ref[1:] for ref, text in sheet.items() if text == "試験の概要")]
        self.assertIn("集計できません", details)
        self.assertIn("0.50 コア", details)
        with ZipFile(self.back) as book:
            metrics = json.loads(ET.fromstring(book.read("customXml/item1.xml")).text)["metrics"]
        self.assertNotIn("req", metrics)
        self.assertNotIn("err", metrics)

    def test_comparison_scopes_and_rebuild(self):
        original = read_sheets(self.summary)
        self.assertIn(TITLE, original["サマリー"]["A5"])
        self.assertIn("2 件", original["サマリー"]["B6"])
        grids = [name for name in original if name.startswith(("サービス間比較", "タスク比較"))]
        self.assertEqual(4, len(grids))
        for name in grids:
            overview = original[name]["A2"]
            self.assertTrue(overview.startswith(TITLE), name)
            self.assertIn("要旨", overview)
            self.assertIn("雑感", overview)
            self.assertIn("1 件", overview)
            expected = "DB 接続待ちあり " + ("1/1 件" if "バック" in name else "集計不可")
            self.assertIn(expected, overview)
        self.assertIn("DB 接続待ちあり 1/1 件", original["サマリー"]["B8"])
        run_report("-SummaryFrom", self.out, "-SummaryAll")
        rebuilt = read_sheets(next(p for p in self.out.glob("perf_summary_*.xlsx") if p != self.summary))
        for name in grids:
            self.assertEqual(original[name]["A2"], rebuilt[name]["A2"])
        for cell in ("A5", "A6", "B6", "A7", "B7"):
            self.assertEqual(original["サマリー"][cell], rebuilt["サマリー"][cell])

    def test_legacy_digest_and_single_finding(self):
        legacy = self.out.parent / "legacy"
        legacy.mkdir()
        with ZipFile(self.back) as src, ZipFile(legacy / "old.xlsx", "w") as dest:
            for entry in src.infolist():
                data = src.read(entry)
                if entry.filename == "customXml/item1.xml":
                    xml = ET.fromstring(data)
                    digest = json.loads(xml.text)
                    del digest["eval"]["bneck"]
                    digest["metrics"].update(f3=0, f2=1)
                    digest["findings"] = [[2, "収集", "旧形式の所見が一つ", 0]]
                    xml.text = json.dumps(digest, ensure_ascii=False)
                    data = ET.tostring(xml, encoding="utf-8")
                dest.writestr(entry, data)
        run_report("-SummaryFrom", legacy, "-SummaryFiles", "old.xlsx")
        sheets = read_sheets(next(legacy.glob("perf_summary_*.xlsx")))
        self.assertIn("注意のみ 1 件", sheets["サマリー"]["B6"])
        self.assertIn("保存されていません", sheets["サマリー"]["B7"])
        self.assertIn("旧形式の所見が一つ", sheets["所見一覧"].values())

    @unittest.skipUnless(os.name == "nt", "requires Windows file sharing semantics")
    def test_failed_replace_preserves_previous_workbook(self):
        locked = self.out.parent / "locked.xlsx"
        previous = self.front.read_bytes()
        locked.write_bytes(previous)
        with locked.open("rb"), self.assertRaises(AssertionError):
            run_report("-InputPath", self.input_back, "-OutputPath", locked, "-NoItemGuide")
        self.assertEqual(previous, locked.read_bytes())
        self.assertEqual([], list(locked.parent.glob(".locked.xlsx.*.tmp")))
        run_report("-InputPath", self.input_back, "-OutputPath", locked, "-NoItemGuide")
        with ZipFile(locked) as book:
            digest = json.loads(ET.fromstring(book.read("customXml/item1.xml")).text)
        self.assertEqual("task-back", digest["who"]["LogId"])


if __name__ == "__main__":
    if len(sys.argv) > 1:
        SHELL = sys.argv.pop(1)
    unittest.main()
