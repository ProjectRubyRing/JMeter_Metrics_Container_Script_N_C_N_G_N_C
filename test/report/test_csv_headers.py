"""Check CSV-to-workbook bindings through the report entry point (optional argv[1]: shell)."""
import csv
import json
from pathlib import Path
import re
import shutil
import sys
import tempfile
import unittest
import uuid
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import test_report_overview as report


def csv_file(path, headers, *rows):
    with path.open("w", newline="", encoding="utf-8-sig") as out:
        writer = csv.writer(out)
        writer.writerow(headers)
        writer.writerows(rows)


def console(out):
    """Undo the line wrapping of Windows PowerShell 5.1: when the output is redirected, it wraps long
    warning lines at the console width with CR LF (its own line ends are LF only), which splits the
    messages checked here when the temporary path is long."""
    return out.replace("\r\n", "")


def data_column(sheet, key):
    return next(re.fullmatch(r"([A-Z]+)6", ref)[1] for ref, text in sheet.items()
                if re.fullmatch(r"[A-Z]+6", ref) and text == key)


class CsvHeaders(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        root = Path(tempfile.gettempdir()) / ("perf_headers_" + uuid.uuid4().hex)
        root.mkdir()
        cls.addClassCleanup(shutil.rmtree, root)
        cls.root = root
        source = root / "input"
        for name, scale in (("first", 1), ("second", 2)):
            perf = source / name
            perf.mkdir(parents=True)
            csv_file(perf / "perf_meta.csv", ["extra", " VALUE ", "KEY", "category"],
                     ["meta-01", name, "log_id", "container"],
                     ["meta-02", "front", "component_role", "container"],
                     ["meta-03", "intra-web", "service_name", "container"],
                     ["meta-04", "2026-11-05 00:00:00", "start_time", "perf"])
            # Column A looks like a date but is not the timestamp used for naming.
            csv_file(perf / "cpu_sched.csv", ["decoy", "epoch", "jboss_cpu_cores"],
                     ["2001-01-01 00:00:00", 1793846288, scale])
            csv_file(perf / "cli_undertow.csv",
                     ["unused", " extra,\"label\" ", "request-count", "epoch", "listener"],
                     ["", "001,first\ncontinued", 10 * scale, 1793846288, "https"],
                     ["", "0002", 35 * scale, 1793846298, "https"])
            csv_file(perf / "jfr_gc.csv", ["longest_pause_ms", "gc_id", "epoch"],
                     [42, 999, 1793846288], [61, 1000, 1793846298])
            csv_file(perf / "jvm_nmt.csv", ["reserved_kb", "category", "epoch"],
                     [4096, "Total", 1793846288], [1024, "Code", 1793846288])
            csv_file(perf / "jvm_jstat_gc.csv", ["EU", "epoch", "YGC"],
                     [4096, 1793846288, 0], [8192, 1793846298, 1])
            csv_file(perf / "os_top_summary.csv", ["load1", "epoch", "cpu.jboss"],
                     [2, 1793846288, "raw-value"])
            csv_file(perf / "os_top_process.csv", ["pid", "epoch", "role"],
                     [42, 1793846288, "jboss"])
            csv_file(perf / "jfr_io.csv", ["target", "rank", "extra_io", "bytes", "timestamp"],
                     ["server", 4, "io-01", 2048, "from recorder"])
        cls.out = root / "out"
        report.run_report("-InputPath", source, "-OutputPath", cls.out, "-UseRecordedTime")

    def task(self):
        path = next(self.out.glob("05_イントラWEBコンテナ-フロント/perf_report_*first.xlsx"))
        return path, report.read_sheets(path)

    def test_identity_detail_and_digest(self):
        path, sheets = self.task()
        self.assertIn("フロントコンテナ_intra-webサービス_20261105_000000", path.name)
        self.assertNotIn("20010101", path.name)
        web = sheets["①HTTP"]
        extra = data_column(web, 'extra,"label"')
        self.assertEqual(["001,first\ncontinued", "0002"], [web[extra + r] for r in ("7", "8")])
        self.assertNotIn("Δ error÷Δ request", web.values())
        with ZipFile(path) as book:
            digest = json.loads(ET.fromstring(book.read("customXml/item1.xml")).text)
        self.assertEqual(25, digest["metrics"]["req"])
        self.assertEqual("first", digest["who"]["LogId"])
        self.assertIn("meta-01", [v for sheet in sheets.values() for v in sheet.values()])

    def test_pivots_charts_and_auxiliary_sections(self):
        path, sheets = self.task()
        nmt = sheets["②NMT"]
        self.assertFalse(any("committed" in v.lower() for v in nmt.values()))
        self.assertEqual("4", nmt[data_column(nmt, "Total reserved") + "7"])
        self.assertNotIn("EU+S0U+S1U+OU", sheets["②ヒープ・GC（jstat）"].values())
        top = sheets["③top概要"]
        self.assertEqual("raw-value", top[data_column(top, "cpu.jboss") + "7"])
        self.assertNotIn("cpu_pct (role=jboss)", top.values())
        gc = sheets["②GC（JFR）"]
        t = data_column(gc, "epoch")
        self.assertAlmostEqual(1793846288 / 86400 + 25569, float(gc[t + "7"]))
        with ZipFile(path) as book:
            charts = [ET.fromstring(book.read(n)) for n in book.namelist()
                      if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]
        refs = [f.text for chart in charts for f in chart.findall(".//{*}xVal//{*}f")
                if "②GC（JFR）" in f.text]
        self.assertTrue(refs and all(f"!${t}$7:" in ref for ref in refs), refs)
        jfr_values = sheets["②JFR上位"].values()
        self.assertIn("io-01", jfr_values)
        self.assertIn("from recorder", jfr_values)
        self.assertIn("2", jfr_values)
        self.assertNotIn("合計（ms）", jfr_values)

    def test_guide_and_comparison_follow_the_data(self):
        guide = report.read_sheets(next(self.out.glob("perf_item_guide_*.xlsx")))
        guide_values = [v for sheet in guide.values() for v in sheet.values()]
        for key in ('extra,"label"', 'extra_io', 'decoy'):
            self.assertTrue(key in guide_values, key)
        summary = report.read_sheets(next(self.out.glob("01_全体サマリーレポート/perf_summary_*.xlsx")))
        self.assertIn("25", summary["タスク一覧"].values())
        self.assertIn("50", summary["タスク一覧"].values())

    def test_all_fixture_headers_reordered(self):
        fixture = report.SCRIPT.parents[1] / "test/fixtures/perf_sample"
        changed = self.root / "reordered"
        changed.mkdir()
        for source in fixture.iterdir():
            if source.suffix != ".csv":
                if source.is_file():
                    shutil.copyfile(source, changed / source.name)
                continue
            with source.open(encoding="utf-8-sig", newline="") as f:
                rows = csv.reader(f)
                heads = (["category", "key", "value"] if source.name == "perf_meta.csv"
                         else next(rows))
                csv_file(changed / source.name, heads[::-1], *(r[::-1] for r in rows))

        def details(sheet):
            # Computed and raw columns can share a source; compare each named column's
            # full sequence (text and numbers) independently of its Excel address.
            columns = {}
            for ref, value in sheet.items():
                m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
                if m and int(m[2]) >= 5:
                    columns.setdefault(m[1], []).append(value)
            return sorted(columns.values())

        books = []
        for label, directory in [("original", fixture), ("shuffled", changed)]:
            book = self.root / (label + ".xlsx")
            report.run_report("-InputPath", directory, "-OutputPath", book, "-UseRecordedTime",
                              "-From", "2026-10-24 23:12:00", "-To", "2026-10-24 23:13:30",
                              "-NoItemGuide")
            books.append(book)
        original, shuffled = map(report.read_sheets, books)
        self.assertEqual(original.keys(), shuffled.keys())
        for name, sheet in original.items():
            if "A6" in sheet and "A5" in sheet and name.startswith(("①", "②", "③")):
                with self.subTest(sheet=name):
                    self.assertEqual(details(sheet), details(shuffled[name]))
        with ZipFile(books[0]) as a, ZipFile(books[1]) as b:
            def metrics(archive):
                return json.loads(ET.fromstring(archive.read("customXml/item1.xml")).text)["metrics"]

            self.assertEqual(metrics(a), metrics(b))
            charts = [n for n in a.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]
            self.assertTrue(charts)
            for n in charts:
                self.assertEqual(a.read(n), b.read(n), n)

    def test_blank_and_duplicate_headers_are_read_with_warning(self):
        # A trailing comma gives an empty header; a duplicated header keeps the first column.
        cases = [("trailing", ["epoch", "thread_count", ""], [1793846288, 3, ""], "見出しが空"),
                 ("duplicate", ["epoch", "thread_count", " EPOCH "], [1793846288, 3, 1], "重複")]
        for label, headers, row, warning in cases:
            perf = self.root / ("header-" + label)
            perf.mkdir()
            csv_file(perf / "cli_jvm.csv", headers, row)
            path = self.root / ("header-" + label + ".xlsx")
            with self.subTest(header=label):
                out = console(report.run_report("-InputPath", perf, "-OutputPath", path, "-NoItemGuide"))
                self.assertIn("cli_jvm.csv", out)
                self.assertIn(warning, out)
                values = [v for sheet in report.read_sheets(path).values() for v in sheet.values()]
                self.assertFalse(any(v.startswith("(見出しなし") for v in values))

    def test_unclosed_quote_is_reported(self):
        perf = self.root / "unclosed"
        perf.mkdir()
        with (perf / "cli_jvm.csv").open("w", encoding="utf-8", newline="") as out:
            out.write("epoch,thread_count,note\n1793846288,3,ok\n1793846298,4,\"cut\n1793846308,5,ok\n")
        path = self.root / "unclosed.xlsx"
        out = console(report.run_report("-InputPath", perf, "-OutputPath", path, "-NoItemGuide"))
        self.assertIn("3 行目から引用符", out)

    def test_standard_collector_output_has_no_raw_columns(self):
        # Columns that perf-metrics.sh writes are either shown by a definition or intentionally omitted.
        fixture = report.SCRIPT.parents[1] / "test/fixtures/perf_sample"
        path = self.root / "standard.xlsx"
        report.run_report("-InputPath", fixture, "-OutputPath", path, "-NoItemGuide")
        for name, sheet in report.read_sheets(path).items():
            with self.subTest(sheet=name):
                self.assertNotIn("CSV 原文", sheet.values())

    def test_unknown_column_in_pivot_is_shown(self):
        perf = self.root / "pivot-extra"
        perf.mkdir()
        csv_file(perf / "os_jboss_threads.csv",
                 ["timestamp", "epoch", "pid", "group", "threads", "running", "cpu_pct", "custom_metric"],
                 ["2026-11-05 00:00:00", 1793846288, 42, "all", 10, 1, 50, "c-all"],
                 ["2026-11-05 00:00:00", 1793846288, 42, "gc", 2, 0, 5, "c-gc"])
        path = self.root / "pivot-extra.xlsx"
        report.run_report("-InputPath", perf, "-OutputPath", path, "-NoItemGuide")
        values = [v for sheet in report.read_sheets(path).values() for v in sheet.values()]
        self.assertIn("all.custom_metric", values)
        self.assertIn("c-gc", values)
        self.assertNotIn("all.pid", values)

    def test_wide_header_and_missing_pivot_key(self):
        perf = self.root / "wide"
        perf.mkdir()
        extra = [f"field{i}" for i in range(735)]
        csv_file(perf / "jvm_thread_states.csv", ["epoch", *extra],
                 [1793846288, *[f"value{i}" for i in range(len(extra))]])
        path = self.root / "wide.xlsx"
        report.run_report("-InputPath", perf, "-OutputPath", path, "-NoItemGuide")
        sheet = report.read_sheets(path)["②スレッド状態"]
        for i, name in enumerate(extra):
            self.assertEqual(f"value{i}", sheet[data_column(sheet, name) + "7"])
        self.assertNotIn("all.total", sheet.values())

    def test_jfr_millisecond_header_is_sufficient(self):
        perf = self.root / "jfr-millis"
        perf.mkdir()
        csv_file(perf / "jfr_gc.csv", ["gc_id", "epoch_ms", "longest_pause_ms"],
                 [123, 1793846288125, 90])
        path = self.root / "jfr-millis.xlsx"
        report.run_report("-InputPath", perf, "-OutputPath", path, "-UseRecordedTime", "-NoItemGuide")
        sheet = report.read_sheets(path)["②GC（JFR）"]
        self.assertAlmostEqual(1793846288.125 / 86400 + 25569,
                               float(sheet[data_column(sheet, "epoch_ms") + "7"]))
        self.assertNotIn("epoch", sheet.values())


if __name__ == "__main__":
    if len(sys.argv) > 1:
        report.SHELL = sys.argv.pop(1)
    unittest.main()
