"""Run the production PowerShell entry point and check numeric claims in XLSX and its digest."""
import json
import os
from pathlib import Path
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import test_report_overview as report


class ReportCalculationRegressions(unittest.TestCase):
    def test_allocation_windows_and_full_gc_unknown(self):
        report.SHELL = os.environ.get("HPROF_TEST_POWERSHELL", report.SHELL)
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
