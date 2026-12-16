"""Exercise the report CLI with short and multi-day data, then inspect its Excel layout."""
import csv
from datetime import datetime, timezone
import os
from pathlib import Path
import posixpath
import re
import subprocess
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

SCRIPT = Path(__file__).resolve().parents[2] / "report" / "New-PerfMetricsReport.ps1"
SHELL = os.environ.get("HPROF_TEST_POWERSHELL", "powershell.exe" if os.name == "nt" else "pwsh")
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "x": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
      "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
REL = "{" + NS["r"] + "}id"


def column(name):
    n = 0
    for ch in name:
        n = n * 26 + ord(ch) - ord("A") + 1
    return n


def fixtures(root, cases):
    for name, span, start, samples in cases:
        folder = root / "front" / "logs" / "intra-api" / "mid" / name / "perf"
        folder.mkdir(parents=True)
        for filename, header, values in [
            ("cli_jvm.csv", "epoch,heap_used,heap_committed,thread_count",
             lambda i: (2048 + i, 8192, 40 + i % 17)),
            ("cli_undertow.csv", "epoch,server,listener_type,listener,request-count,error-count,processing-time",
             lambda i: ("main", "http", "default", i * 432, i, i * 432 * 5_000_000)),
            ("os_top_process.csv", "epoch,role,pid,cpu_pct",
             lambda i: ("jboss", 50, 10 + i % 31)),
        ]:
            with (folder / filename).open("w", newline="", encoding="utf-8") as out:
                wr = csv.writer(out)
                wr.writerow(header.split(","))
                for i in range(samples):
                    wr.writerow((start + (span * i) // (samples - 1), *values(i)))


def execute(root, out, unit, recorded=True, env=None):
    result = subprocess.run([SHELL, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(SCRIPT),
                    "-InputPath", str(root), "-OutputPath", str(out), "-ChartTimeUnit", unit,
                    "-NoItemGuide", "-NoPremise"] + (["-UseRecordedTime"] if recorded else []),
                   stdout=subprocess.PIPE, stderr=subprocess.STDOUT, timeout=150, env=env)
    if result.returncode:
        raise AssertionError(result.stdout.decode("utf-8", "replace"))


class ChartLayout(unittest.TestCase):
    def check_book(self, path, cols, chart_cols, samples=None, min_intervals=0, same_units=None, expect_thinned=False):
        with ZipFile(path) as z:
            wb = ET.fromstring(z.read("xl/workbook.xml"))
            i = next(i for i, s in enumerate(wb.findall("m:sheets/m:sheet", NS), 1) if "グラフ" == s.get("name"))
            worksheet = ET.fromstring(z.read(f"xl/worksheets/sheet{i}.xml"))
            drawing = ET.fromstring(z.read("xl/drawings/drawing1.xml"))
            rels = {e.get("Id"): e.get("Target") for e in ET.fromstring(z.read("xl/drawings/_rels/drawing1.xml.rels"))}
            col = worksheet.find("m:cols/m:col", NS)
            self.assertEqual(int(col.get("max")), cols)
            zoom = int(worksheet.find(".//m:sheetView", NS).get("zoomScale"))
            self.assertEqual(zoom, 65 if cols >= 30 else (75 if cols >= 22 else 85))
            area = next(e.text for e in wb.findall("m:definedNames/m:definedName", NS)
                        if e.get("name") == "_xlnm.Print_Area" and int(e.get("localSheetId")) == i - 1)
            end = re.search(r":\$([A-Z]+)\$(\d+)$", area)
            self.assertEqual(column(end[1]), cols)
            merges = {m.get("ref") for m in worksheet.findall("m:mergeCells/m:mergeCell", NS)}
            rows = {int(r.get("r")): r for r in worksheet.findall("m:sheetData/m:row", NS)}
            breaks = [int(b.get("id")) for b in worksheet.findall("m:rowBreaks/m:brk", NS)]
            self.assertEqual(sorted(set(breaks)), breaks)
            anchors = drawing.findall("x:twoCellAnchor", NS)
            self.assertGreaterEqual(len(anchors), 2)
            layout = []
            axes = set()
            for anchor in anchors:
                def coord(point, axis):
                    return int(anchor.findtext(f"x:{point}/x:{axis}", namespaces=NS))
                x1, x2, y1, y2 = (coord("from", "col"), coord("to", "col"),
                                  coord("from", "row"), coord("to", "row"))
                self.assertIn(x1, (0,) if chart_cols == cols else (0, chart_cols))
                self.assertEqual(x2 - x1, chart_cols)
                expected_height = 15 if chart_cols != cols else (22 if cols >= 36 else (20 if cols >= 30 else 16))
                self.assertEqual(y2 - y1, expected_height)
                self.assertLess(y2 + 1, int(end[2]))
                self.assertFalse(any(y1 < b <= y2 for b in breaks))
                desc = rows[y2 + 1]
                self.assertGreater(float(desc.get("ht")), 0)
                self.assertTrue(any(int(re.search(r"\d+$", a)[0]) == y2 + 1 for a in merges))
                self.assertTrue(any("概況：" in "".join(cell.itertext()) for cell in desc))
                for ax1, ax2, ay1, ay2 in layout:
                    self.assertFalse(x1 < ax2 and x2 > ax1 and y1 < ay2 and y2 > ay1)
                layout.append((x1, x2, y1, y2))
                rid = anchor.find(".//c:chart", NS).get(REL)
                chart = ET.fromstring(z.read(posixpath.normpath("xl/drawings/" + rels[rid])))
                legend = chart.find(".//c:legend", NS)
                if samples is not None or legend is not None:
                    self.assertEqual(legend.find("c:overlay", NS).get("val"), "0")
                time_axis = next((a for a in chart.findall(".//c:valAx", NS)
                                  if a.find("c:axPos", NS).get("val") == "b"), None)
                if samples is None:
                    self.assertIsNone(time_axis)  # summary series are categorical
                    continue
                self.assertIsNotNone(time_axis)
                actual = float(time_axis.find("c:majorUnit", NS).get("val"))
                lo = float(time_axis.find("c:scaling/c:min", NS).get("val"))
                hi = float(time_axis.find("c:scaling/c:max", NS).get("val"))
                fmt = time_axis.find("c:numFmt", NS).get("formatCode")
                axes.add((actual, lo, hi, fmt))
                self.assertEqual(time_axis.find("c:majorGridlines", NS) is not None, chart_cols == cols)
                intervals = round((hi - lo) / actual)
                self.assertLessEqual(intervals, min(36, cols))
                self.assertGreaterEqual(intervals, min_intervals)
                if same_units is not None:
                    self.assertAlmostEqual(actual * 24, same_units)
                for ref in chart.findall(".//c:xVal/c:numRef/c:f", NS):
                    bounds = re.findall(r"\$[A-Z]+\$(\d+)", ref.text)
                    self.assertEqual(int(bounds[1]) - int(bounds[0]) + 1, samples)
            if samples is not None:
                self.assertEqual(len(axes), 1)
                note = "".join(rows[2].itertext())
                self.assertIn("横軸の実際の目盛り間隔", note)
                self.assertEqual("目盛りだけを間引き" in note, expect_thinned)
                return next(iter(axes))

    @unittest.skipUnless(os.name == "posix", "TZ override uses the POSIX time-zone database")
    def test_elapsed_width_across_clock_change(self):
        # 24h30 elapsed over New York's fall-back appears as only 23h30 on the local axis.
        start = int(datetime(2026, 11, 1, 0, 0, tzinfo=timezone.utc).timestamp())
        with tempfile.TemporaryDirectory(prefix="chart-clock-") as raw:
            root = Path(raw)
            fixtures(root / "in", [("fallback", 24 * 3600 + 1800, start, 7)])
            execute(root / "in", root / "out", "auto", recorded=False, env=dict(os.environ, TZ="America/New_York"))
            self.check_book(next((root / "out").rglob("perf_report_*_fallback.xlsx")), 22, 22, 7)

    def test_width_and_tick_density(self):
        start = int(datetime(2026, 12, 31, 6, 23, 41, tzinfo=timezone.utc).timestamp())
        cases = [("short", 4 * 3600, start, 9, 18), ("exact24", 24 * 3600, start, 9, 18),
                 ("over24", 24 * 3600 + 1, start, 9, 22), ("exact48", 48 * 3600, start, 9, 22),
                 ("over48", 48 * 3600 + 1, start, 9, 26), ("over72", 72 * 3600 + 1, start, 9, 30),
                 ("exact120", 120 * 3600, start, 9, 30), ("week", 7 * 86400, start, 1009, 36),
                 ("month", 30 * 86400, start, 31, 36)]
        with tempfile.TemporaryDirectory(prefix="chart-layout-") as raw:
            tmp = Path(raw)
            def generate(suite, unit):
                target = tmp / unit
                fixtures(target, (c[:4] for c in suite))
                out = tmp / (unit + "-out")
                execute(target, out, unit)
                return out
            out = generate(cases, "auto")
            for name, _, _, samples, cols in cases:
                with self.subTest(unit="auto", name=name):
                    path = next(out.rglob(f"perf_report_*_{name}.xlsx"))
                    _, _, _, fmt = self.check_book(path, cols, cols if cols > 18 else 9, samples)
                    if name == "week":
                        self.assertIn("yy/", fmt)
            self.check_book(next(out.rglob("perf_summary_*.xlsx")), 18, 9)
            for unit in ("1h", "3h", "6h", "12h"):
                suite = [cases[0], cases[-1]]
                out = generate(suite, unit)
                for name, _, _, samples, _ in suite:
                    with self.subTest(unit=unit, name=name):
                        path = next(out.rglob(f"perf_report_*_{name}.xlsx"))
                        fixed = int(unit[:-1])
                        if name == "short":
                            self.check_book(path, 18, 18 if unit == "1h" else 9, samples, same_units=fixed)
                        else:
                            actual, lo, hi, _ = self.check_book(path, 36, 36, samples, min_intervals=8,
                                                                expect_thinned=True)
                            self.assertAlmostEqual((actual * 24 / fixed) % 1, 0, places=6)
                            self.assertGreaterEqual((hi - lo) * 24, 720)


if __name__ == "__main__":
    unittest.main()
