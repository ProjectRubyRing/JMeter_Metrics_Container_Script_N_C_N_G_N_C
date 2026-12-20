"""Run the production PowerShell entry point and check numeric claims in XLSX and its digest."""
import json
import os
from pathlib import Path
import subprocess
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import test_report_overview as report


class ReportCalculationRegressions(unittest.TestCase):
    def setUp(self):
        report.SHELL = os.environ.get("HPROF_TEST_POWERSHELL", report.SHELL)

    def test_unrecognized_jfr_converter_fails_without_a_csv_and_keeps_existing_data(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            perf = root / "input/perf"
            jfr = perf / "jfr"
            jfr.mkdir(parents=True)
            (jfr / "PerfJfrCsv.java").write_text("// unrecognized source", encoding="utf-8")
            (jfr / "recording.jfr").write_bytes(b"sample")
            book = root / "report.xlsx"
            args = ["-InputPath", perf.parent, "-OutputPath", book, "-ConvertJfr", "-NoPremise", "-NoItemGuide"]
            failed = subprocess.run([report.SHELL, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                                     report.SCRIPT, *args], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
            self.assertNotEqual(0, failed.returncode)
            self.assertIn(b"SHA-256", failed.stdout)
            self.assertFalse(book.exists())
            report.write_csv(perf / "jfr_gc.csv", "epoch_ms,gc_id,longest_pause_ms", [(1792800000000, 1, 10)])
            self.assertIn("SHA-256", report.run_report(*args))
            self.assertIn("A7", report.read_sheets(book)["②GC（JFR）"])

    def test_placeholder_log_id_uses_task_path_before_deduplication(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            archive = root / "tasks.zip"
            with ZipFile(archive, "w") as z:
                for task, placeholder in (("a", "current"), ("b", "current"), ("c", "perf")):
                    prefix = f"front/logs/intra-web/mid/{task}/perf/"
                    z.writestr(prefix + "perf_meta.csv", f"category,key,value\ncontainer,log_id,{placeholder}\n")
                    z.writestr(prefix + "cpu_sched.csv", "epoch,jboss_cpu_cores\n1792800000,1\n")
            out = root / "out"
            report.run_report("-InputPath", archive, "-OutputPath", out, "-NoPremise", "-NoItemGuide")
            ids = []
            for book in out.rglob("perf_report_*.xlsx"):
                with ZipFile(book) as z:
                    who = json.loads(ET.fromstring(z.read("customXml/item1.xml")).text)["who"]
                self.assertTrue(who["HasStableId"])
                ids.append(who["LogId"])
            self.assertCountEqual(["a", "b", "c"], ids)

    def test_http_error_rate_requires_paired_baseline_after_reset(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            t = 1792800000
            # The reset and subsequent poll each supply only one counter. The
            # first complete pair is a baseline, not an interval across the reset.
            report.write_csv(root / "cli_undertow.csv", "epoch,listener,request-count,error-count", [
                (t, "http", 100, 10), (t + 5, "http", 2, ""), (t + 10, "http", "", 1),
                (t + 15, "http", 10, 3), (t + 20, "http", 30, 4)])
            book = root / "report.xlsx"
            report.run_report("-InputPath", root, "-OutputPath", book, "-NoPremise", "-NoItemGuide")
            sheet = report.read_sheets(book)["①HTTP"]
            col = next(ref[:-1] for ref, text in sheet.items() if text == "Δ error÷Δ request")
            self.assertEqual("", sheet.get(col + "10", ""))
            self.assertAlmostEqual(0.05, float(sheet[col + "11"]))
            with ZipFile(book) as z:
                payload = json.loads(ET.fromstring(z.read("customXml/item1.xml")).text)
            self.assertAlmostEqual(0.05, payload["metrics"]["errp"])
            self.assertEqual([{"From": t + 5, "To": t + 15, "Requests": 8},
                              {"From": t + 15, "To": t + 20, "Requests": 20}], payload["httpIntervals"])

    def test_invalid_epoch_does_not_break_valid_rows_or_latest_selection(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            for tag, epoch in (("old", 1792800000), ("new", 1792800100)):
                perf = root / "input/front/logs/intra-web/mid" / tag / "perf"
                perf.mkdir(parents=True)
                report.write_csv(perf / "cpu_sched.csv", "epoch,jboss_cpu_cores", [
                    (epoch, 1), (epoch + 5, 2), (9999999999999 if tag == "old" else 999999999999, 3)])
                report.write_csv(perf / "jfr_gc.csv", "epoch_ms,epoch,gc_id,longest_pause_ms", [
                    (9999999999999999, epoch, 1, 10)])
            out = root / "out"
            report.run_report("-InputPath", root / "input", "-OutputPath", out, "-LatestPerService", 1,
                              "-NoPremise", "-NoItemGuide", "-UseRecordedTime")
            books = list(out.rglob("perf_report_*.xlsx"))
            self.assertEqual(1, len(books))
            self.assertTrue(books[0].name.endswith("_new.xlsx"))
            sheets = report.read_sheets(books[0])
            cpu = sheets["③CPUスケジューリング"]
            self.assertIn("A8", cpu)
            self.assertNotIn("A9", cpu)
            self.assertEqual(cpu["A7"], sheets["②GC（JFR）"]["A7"])

    def test_listener_mean_uses_elapsed_time_and_unknown_errors_are_not_zero(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            t = 1792800000
            report.write_csv(root / "cli_undertow.csv", "epoch,listener,request-count", [
                (t, "main", 0), (t + 5, "main", 100), (t + 25, "main", 200), (t + 30, "main", 300)])
            book = root / "report.xlsx"
            report.run_report("-InputPath", root, "-OutputPath", book, "-NoPremise", "-NoItemGuide")
            sheets = report.read_sheets(book)
            summary = sheets["サマリー"]
            header = next(ref for ref, text in summary.items() if text == "毎秒（合計÷秒）")
            # 300 / 30 = 10, while the sample mean of 20, 5, 20 is 15.
            self.assertEqual(10, float(summary[header[0] + str(int(header[1:]) + 1)]))
            self.assertIn("HTTP 500 エラーは集計できません", "\n".join(summary.values()))
            self.assertIn("平均 10.0 件/秒", "\n".join(sheets["グラフ"].values()))

    def test_allocation_windows_and_full_gc_unknown(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "input/front/logs/intra-web/mid"
            t0 = 1792800000
            mb = 1048576
            for tag in ["zero", "match", "reset", "missingedge", "unknown"]:
                perf = source / tag / "perf"
                perf.mkdir(parents=True)
                report.write_csv(perf / "cli_jvm.csv", "epoch,cli_ok,heap_used,heap_committed,heap_max",
                                 [(t0 + s, 1, 300 * mb, 1024 * mb, 1024 * mb) for s in range(0, 111, 10)])
                if tag == "unknown":
                    report.write_csv(perf / "jvm_jstat_gc.csv", "epoch,uptime_s,YGC,CGC,FGC,FGCT,GCT,LGCC,OC,OU", [
                        (t0, 10, 0, 0, 0, 0.0, 0.0, "No GC", 500000, 100000),
                        (t0 + 10, 20, 0, 0, 3, 0.06, 0.06, "System.gc()", 500000, 100000)])
                    continue
                counts = []
                for s in range(0, 111, 10):
                    for listener in ("A", "B"):
                        if tag == "missingedge" and listener == "B" and s == 50:
                            continue
                        n = min(s, 50) * 100 if tag == "zero" else s * 50
                        if tag == "reset" and listener == "B" and s >= 80:
                            n = (s - 80) * 50
                        counts.append((t0 + s, "main", "http", listener, n))
                report.write_csv(perf / "cli_undertow.csv", "epoch,server,listener_type,listener,request-count", counts)
                report.write_csv(perf / "jfr_gc.csv",
                                 "epoch_ms,gc_id,name,cause,sum_of_pauses_ms,longest_pause_ms,duration_ms,heap_before_mb,heap_after_mb,heap_committed_mb,jvm_start_ms", [
                                     ((t0 + s) * 1000, i, "G1New", "G1 Evacuation Pause", 5, 5, 5, 300, 200, 1024, (t0 - 5) * 1000)
                                     for i, s in enumerate(range(50, 101, 10), 1)])
            out = root / "out"
            report.run_report("-InputPath", root / "input", "-OutputPath", out, "-NoPremise", "-NoItemGuide")
            for tag in ["zero", "match", "reset", "missingedge", "unknown"]:
                with self.subTest(tag=tag):
                    book = next(out.rglob(f"perf_report_*_{tag}.xlsx"))
                    summary = "\n".join(report.read_sheets(book)["サマリー"].values())
                    if tag == "unknown":
                        with ZipFile(book) as zipf:
                            xml = ET.fromstring(zipf.read("customXml/item1.xml"))
                            digest = json.loads(xml.text or "".join(xml.itertext()))
                        heap = digest["ana"]["Heap"]
                        self.assertEqual((1, 0, 2), (heap["FullSys"], heap["FullOther"], heap["FullUnknown"]))
                        self.assertEqual(3, digest["metrics"]["fgc"])
                        self.assertIn("原因不明 2", summary)
                        self.assertNotIn("Full GC が 2 回 (System.gc() 以外)", summary)
                    else:
                        self.assertIn("約 10 MB/秒", summary)
                        if tag == "match":
                            self.assertIn("102 KB / リクエスト", summary)
                            self.assertIn("同じ区間の全リスナー 5,000 件", summary)
                        else:
                            self.assertNotIn(" KB / リクエスト", summary)
                            self.assertIn("ため未算出", summary)


if __name__ == "__main__":
    unittest.main()
