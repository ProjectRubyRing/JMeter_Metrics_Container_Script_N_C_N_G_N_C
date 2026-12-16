"""Generate small reports and verify their opening analysis. Pass powershell.exe or pwsh as argv[1]."""
import csv
import gzip
import json
import os
from pathlib import Path
import shutil
import struct
import tarfile
from datetime import datetime, timezone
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
    try:
        return result.stdout.decode("utf-8")
    except UnicodeDecodeError:
        return result.stdout.decode("mbcs" if os.name == "nt" else "utf-8", "replace")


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
        cls.front = next(cls.out.glob("05_イントラWEBコンテナ-フロント/perf_report_*task-front.xlsx"))
        cls.back = next(cls.out.glob("02_イントラAPIコンテナ-バック/perf_report_*task-back.xlsx"))
        cls.input_back = back
        cls.summary = next(cls.out.glob("01_全体サマリーレポート/perf_summary_*.xlsx"))

    def test_service_output_directories(self):
        source = self.out.parent / "layout-input"
        out = self.out.parent / "layout-output"
        services = {
            "intra-api": "02_イントラAPIコンテナ",
            "sf-api": "03_salesforceAPIコンテナ",
            "inter-api": "04_インターネットAPIコンテナ",
            "intra-web": "05_イントラWEBコンテナ",
        }
        expected = set()
        for role, suffix in (("front", "フロント"), ("back", "バック")):
            for service, folder in services.items():
                perf = source / role / "logs" / service / "mid/task/perf"
                perf.mkdir(parents=True)
                write_csv(perf / "cli_jvm.csv", "epoch,heap_used", [(1792800000, 1024)])
                name = f"perf_report_{suffix}コンテナ_{service}サービス_task.xlsx"
                expected.add(Path(f"{folder}-{suffix}") / name)

        run_report("-InputPath", source, "-OutputPath", out, "-NoItemGuide")
        books = {p.relative_to(out) for p in out.rglob("perf_report_*.xlsx")}
        self.assertEqual(expected, books)

    def test_unsorted_counters_follow_time_order(self):
        """Counter rows written out of time order still sum to last-minus-first."""
        root = self.out.parent / "unsorted"
        perf = root / "front/logs/intra-web/mid/task-unsorted/perf"
        perf.mkdir(parents=True)
        # File order 30, 10, 20. Time order yields (50-10)+(100-50) = 90, not the reset-inflated total.
        write_csv(perf / "cli_undertow.csv", "epoch,server,listener_type,listener,request-count", [
            (1792800030, "main", "http", "http", 100),
            (1792800010, "main", "http", "http", 10),
            (1792800020, "main", "http", "http", 50),
        ])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoRecommendedMetrics")
        book = next(out.glob("05_イントラWEBコンテナ-フロント/perf_report_*.xlsx"))
        with ZipFile(book) as archive:
            metrics = json.loads(ET.fromstring(archive.read("customXml/item1.xml")).text)["metrics"]
        self.assertEqual(90, metrics["req"])

    def test_http_processing_mean_pairs_counters_across_missing_samples(self):
        root = self.out.parent / "http-missing"
        perf = root / "front/logs/intra-web/mid/task-http-missing/perf"
        perf.mkdir(parents=True)
        write_csv(perf / "cli_undertow.csv",
                  "epoch,server,listener_type,listener,record_request_start_time,request-count,error-count,processing-time", [
            (1792800000, "main", "http", "http", "true", 0, 0, 0),
            (1792800010, "main", "http", "http", "true", 90, 0, ""),
            (1792800020, "main", "http", "http", "true", 100, 0, 1_000_000_000),
            (1792800030, "main", "http", "http", "true", 110, 0, 2_000_000_000),
            (1792800040, "main", "http", "http", "false", 120, 0, 2_000_000_000),
            (1792800050, "main", "http", "http", "true", 130, 0, 2_900_000_000),
            (1792800060, "main", "http", "http", "true", 140, 0, 3_100_000_000),
        ])
        write_csv(perf / "cpu_sched.csv", "epoch,cpus,jboss_cpu_cores", [
            (1792800000 + seconds, 2, 0.5) for seconds in range(0, 61, 10)
        ])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-NoItemGuide", "-NoRecommendedMetrics")
        book = next(out.rglob("perf_report_*.xlsx"))
        with ZipFile(book) as archive:
            metrics = json.loads(ET.fromstring(archive.read("customXml/item1.xml")).text)["metrics"]
        self.assertEqual(140, metrics["req"])
        self.assertAlmostEqual(2200 / 120, metrics["ptime"])
        self.assertAlmostEqual(30_000 / 140, metrics["msreq"])

        truncated = root / "truncated"
        run_report("-InputPath", perf, "-OutputPath", truncated, "-NoItemGuide",
                   "-NoRecommendedMetrics", "-MaxRows", 3)
        book = next(truncated.rglob("perf_report_*.xlsx"))
        with ZipFile(book) as archive:
            metrics = json.loads(ET.fromstring(archive.read("customXml/item1.xml")).text)["metrics"]
        self.assertEqual(100, metrics["req"])
        self.assertNotIn("msreq", metrics)

    def test_gc_rates_use_jvm_uptime_and_restart_baseline(self):
        root = self.out.parent / "gc-uptime"
        perf = root / "front/logs/intra-web/mid/task-gc-uptime/perf"
        perf.mkdir(parents=True)
        write_csv(perf / "jvm_jstat_gc.csv", "epoch,uptime_s,YGC,GCT,YGCT", [
            (1792800000, 100, 2, 0.1, ""),
            (1792800010, 108, 4, 0.3, 0.2),
            (1792800020, 2, 5, 0.4, 0.6),
            (1792800030, 6, 6, 0.5, 0.9),
            (1792800040, 0, "", 0.1, ""),
        ])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-NoItemGuide", "-NoRecommendedMetrics", "-MaxRows", 2)
        book = next(out.rglob("perf_report_*.xlsx"))
        with ZipFile(book) as archive:
            metrics = json.loads(ET.fromstring(archive.read("customXml/item1.xml")).text)["metrics"]
        self.assertAlmostEqual(0.7 / 14, metrics["gcr"])
        self.assertAlmostEqual(8 * 60 / 14, metrics["ygcm"])
        self.assertAlmostEqual(150, metrics["ygca"])
        summary = "\n".join(read_sheets(book)["サマリー"].values())
        self.assertIn("GC 時間 0.70 秒", summary)

    def test_full_gc_cause_ignores_mixed_interval(self):
        """LGCC is the last GC in the interval, so a mixed Young+Full interval is not System.gc()."""
        root = self.out.parent / "fullgc"
        perf = root / "front/logs/intra-web/mid/task-fullgc/perf"
        perf.mkdir(parents=True)
        header = "epoch,YGC,FGC,YGCT,FGCT,GCT,LGCC,EU,EC,S0U,S1U,S0C,S1C,OU,OC,MU,MC"
        rows = [
            (1792800000, 0, 0, 0, 0, 0, "", 10, 20, 0, 0, 1, 1, 30, 40, 8, 16),
            (1792800010, 1, 1, 0.01, 0.2, 0.21, "System.gc()", 10, 20, 0, 0, 1, 1, 30, 40, 8, 16),
            (1792800020, 1, 2, 0.01, 0.4, 0.41, "System.gc()", 10, 20, 0, 0, 1, 1, 30, 40, 8, 16),
        ]
        write_csv(perf / "jvm_jstat_gc.csv", header, rows)
        write_csv(perf / "cli_jvm.csv", "epoch,heap_max,heap_used", [
            (1792800000, 256 * 1048576, 40 * 1048576),
            (1792800020, 256 * 1048576, 40 * 1048576),
        ])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoRecommendedMetrics")
        book = next(out.glob("05_イントラWEBコンテナ-フロント/perf_report_*.xlsx"))
        summary = read_sheets(book)["サマリー"]
        text = "\n".join(summary.values())
        self.assertIn("System.gc() による Full GC が 1 回", text)
        self.assertNotIn("System.gc() による Full GC が 2 回", text)
        # Bug 4 regression: cli_jvm.csv without server_state column must not read last column (-1).
        self.assertNotIn("サーバーの状態が running 以外の回がありました", text)
        self.assertNotIn("server_state 列に JBoss EAP の正規状態", text)

    def _run_cli_jvm_case(self, name, header, rows):
        root = self.out.parent / name
        perf = root / f"front/logs/intra-web/mid/task-{name}/perf"
        perf.mkdir(parents=True)
        write_csv(perf / "cli_jvm.csv", header, rows)
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoRecommendedMetrics")
        book = next(out.glob("05_イントラWEBコンテナ-フロント/perf_report_*.xlsx"))
        summary = read_sheets(book)["サマリー"]
        with ZipFile(book) as archive:
            digest = json.loads(ET.fromstring(archive.read("customXml/item1.xml")).text)
        return "\n".join(summary.values()), digest

    def test_server_state_invalid_values_not_reported_as_reload_required(self):
        """Non-canonical values like 1009/1026/1034 or uppercase RUNNING are flagged as collection anomalies, not JBoss reload-required."""
        text, digest = self._run_cli_jvm_case(
            "ss_invalid",
            "epoch,cli_ok,server_state,heap_max,heap_used",
            [
                (1792800000, 1, "running", 256 * 1048576, 40 * 1048576),
                (1792800010, 1, "1009", 256 * 1048576, 40 * 1048576),
                (1792800020, 1, "1026", 256 * 1048576, 40 * 1048576),
                (1792800030, 1, "1034", 256 * 1048576, 40 * 1048576),
                (1792800040, 1, "RUNNING", 256 * 1048576, 40 * 1048576),
            ],
        )
        self.assertNotIn("サーバーの状態が running 以外の回がありました", text)
        self.assertNotIn("reload-required のときは", text)
        self.assertIn("server_state 列に JBoss EAP の正規状態", text)
        self.assertIn("4 行: 1009、1026、1034、RUNNING", text)
        self.assertEqual(0, digest["metrics"]["f2"])
        self.assertEqual([], digest["findings"])
        # f1 = 2: 1 for missing CPU data (詳細分析: CPU) + 1 for invalid server_state (収集)
        self.assertEqual(2, digest["metrics"]["f1"])

    def test_server_state_ignores_cli_ok_zero_rows(self):
        """Rows with cli_ok=0 are excluded from server_state evaluation."""
        text, digest = self._run_cli_jvm_case(
            "ss_cli_ok_zero",
            "epoch,cli_ok,server_state,heap_max,heap_used",
            [
                (1792800000, 1, "running", 256 * 1048576, 40 * 1048576),
                (1792800010, 0, "reload-required", 256 * 1048576, 40 * 1048576),
                (1792800020, 0, "1009", 256 * 1048576, 40 * 1048576),
            ],
        )
        self.assertIn("jboss-cli の取得に失敗した回が 2 回", text)
        self.assertNotIn("サーバーの状態が running 以外の回がありました", text)
        self.assertNotIn("server_state 列に JBoss EAP の正規状態", text)
        self.assertEqual(1, digest["metrics"]["f2"])
        self.assertEqual(1, digest["metrics"]["f1"])

    def test_server_state_canonical_messages_match_actual_states(self):
        """Non-running canonical states only include the explanation for the states actually observed."""
        text_start, digest_start = self._run_cli_jvm_case(
            "ss_starting",
            "epoch,cli_ok,server_state,heap_max,heap_used",
            [
                (1792800000, 1, "starting", 256 * 1048576, 40 * 1048576),
                (1792800010, 1, "running", 256 * 1048576, 40 * 1048576),
            ],
        )
        self.assertIn("サーバーの状態が running 以外の回がありました (starting)。", text_start)
        self.assertIn("起動直後・停止中の取得でないか確認してください。", text_start)
        self.assertNotIn("reload-required", text_start)
        self.assertEqual(1, digest_start["metrics"]["f2"])

        text_restart, _ = self._run_cli_jvm_case(
            "ss_restart",
            "epoch,cli_ok,server_state,heap_max,heap_used",
            [
                (1792800000, 1, "restart-required", 256 * 1048576, 40 * 1048576),
            ],
        )
        self.assertIn("サーバーの状態が running 以外の回がありました (restart-required)。", text_restart)
        self.assertIn("restart-required のときはサーバーの再起動が必要な設定変更が反映されていません。", text_restart)
        self.assertNotIn("reload-required", text_restart)

        text_reload, _ = self._run_cli_jvm_case(
            "ss_reload",
            "epoch,cli_ok,server_state,heap_max,heap_used",
            [
                (1792800000, 1, "reload-required", 256 * 1048576, 40 * 1048576),
            ],
        )
        self.assertIn("サーバーの状態が running 以外の回がありました (reload-required)。", text_reload)
        self.assertIn("reload-required のときは設定の変更が反映されていません", text_reload)

    def test_server_state_missing_column_does_not_read_last_column(self):
        """Missing server_state column in cli_jvm.csv must not fall back to index -1 (last column)."""
        text, digest = self._run_cli_jvm_case(
            "ss_missing_col",
            "epoch,cli_ok,heap_max,heap_used,system_load_average",
            [
                (1792800000, 1, 256 * 1048576, 40 * 1048576, 1.25),
                (1792800010, 1, 256 * 1048576, 40 * 1048576, 2.50),
            ],
        )
        self.assertNotIn("サーバーの状態が running 以外の回がありました", text)
        self.assertNotIn("server_state 列に JBoss EAP の正規状態", text)
        self.assertEqual(0, digest["metrics"]["f2"])
        self.assertEqual([], digest["findings"])
        # Only the missing CPU data notice (詳細分析: CPU), no server_state finding.
        self.assertEqual(1, digest["metrics"]["f1"])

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
        rebuilt_path, = (p for p in self.summary.parent.glob("perf_summary_*.xlsx") if p != self.summary)
        for summary in (self.summary, rebuilt_path):
            with ZipFile(summary) as book:
                targets = [
                    rel.attrib["Target"]
                    for entry in book.namelist() if entry.startswith("xl/worksheets/_rels/")
                    for rel in ET.fromstring(book.read(entry))
                    if rel.attrib["Type"].endswith("/hyperlink")
                ]
            self.assertCountEqual(targets, [f"../{p.relative_to(self.out).as_posix()}"
                                            for p in (self.front, self.back)])
        rebuilt = read_sheets(rebuilt_path)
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
        sheets = read_sheets(next(legacy.glob("01_全体サマリーレポート/perf_summary_*.xlsx")))
        self.assertIn("注意のみ 1 件", sheets["サマリー"]["B6"])
        self.assertIn("保存されていません", sheets["サマリー"]["B7"])
        self.assertIn("旧形式の所見が一つ", sheets["所見一覧"].values())

    def test_notes_without_perf_meta(self):
        """3.9.1: without perf_meta.csv the sheet notes leave out the missing values instead of '③ 。' or '( 秒間隔)'."""
        fixture = SCRIPT.parents[1] / "test/fixtures/perf_sample"
        root = self.out.parent / "nometa"
        perf = root / "front/logs/intra-web/mid/task-nometa/perf"
        perf.mkdir(parents=True)
        for f in fixture.iterdir():
            if f.is_file() and f.name != "perf_meta.csv":
                shutil.copy(f, perf / f.name)
        out = root / "out"
        run_report("-InputPath", perf, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide")
        sheets = read_sheets(next(out.glob("05_イントラWEBコンテナ-フロント/perf_report_*.xlsx")))
        notes = {name: cells.get("A2", "") for name, cells in sheets.items()}
        for name, note in notes.items():
            for broken in ("③ 。", "( 秒間隔", "  件", "を  秒", "、)"):
                self.assertNotIn(broken, note, name)
        self.assertTrue(notes["③top概要"].startswith("③ top。"), notes["③top概要"])
        self.assertTrue(notes["③ps"].startswith("③ ps。"), notes["③ps"])
        self.assertTrue(notes["②ヒープ・GC（jstat）"].startswith("② jstat。"), notes["②ヒープ・GC（jstat）"])
        self.assertIn("/task/* を読み、", notes["③JBossスレッド"])
        # The ActiveProcessorCount values are written as values, not as "推奨 =1" / "場合は =3".
        text = "\n".join(sheets["サマリー"].values())
        self.assertIn("(推奨値 1", text)
        self.assertNotIn("推奨 =", text)
        self.assertNotIn("場合は =", text)
        # The load average note falls back to the CPU count of cpu_sched.csv.
        self.assertNotRegex(text, r"CPU 数 \n")

    def _db_task(self, root, task, max_pool, in_use, waits):
        perf = root / f"front/logs/intra-web/mid/{task}/perf"
        perf.mkdir(parents=True)
        write_csv(perf / "cli_datasource.csv",
                  "epoch,ds_name,ds_type,InUseCount,ActiveCount,max_pool_size,WaitCount",
                  [(1792800000 + 10 * i, "AppDS", "xa", in_use, in_use, max_pool, w) for i, w in enumerate(waits)])
        return perf

    def test_db_pool_reducible_and_unified_proposal(self):
        """3.9.1: a DB pool that can be reduced is ● 参考 (as the legend says), and the comparison summary
        does not call a recommended max-pool-size at or below the current one an increase."""
        root = self.out.parent / "dbpool"
        self._db_task(root, "task-db-big", 50, 2, [0, 0, 0, 0])     # 4% used -> can be reduced
        self._db_task(root, "task-db-wait", 20, 20, [0, 5, 9, 12])  # waits -> 20 + 5 = 25
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide")
        big = read_sheets(next(out.glob("05_イントラWEBコンテナ-フロント/perf_report_*task-db-big.xlsx")))["サマリー"]
        rows = {}
        for ref, value in big.items():
            col, row = ref[0], int(ref[1:])
            rows.setdefault(row, {})[col] = value
        found = [r for r in rows.values() if r.get("B") == "詳細分析: DB 接続プール"]
        self.assertEqual(1, len(found))
        self.assertEqual("● 参考", found[0].get("A"))
        self.assertIn("余裕が大きい (減らせる)", found[0].get("C", ""))
        summary = "\n".join(read_sheets(next(out.glob("01_全体サマリーレポート/perf_summary_*.xlsx")))["サマリー"].values())
        self.assertIn("max-pool-size を全タスクで 25 に統一", summary)
        self.assertIn("value=25", summary)
        self.assertNotIn("50 → 25 に拡大", summary)

    def test_cli_command_quotes_data_source_name(self):
        """3.9.1: a data source name with a space is quoted in the jboss-cli address (as pm_cli_quote does)."""
        root = self.out.parent / "dsname"
        perf = root / "front/logs/intra-web/mid/task-dsname/perf"
        perf.mkdir(parents=True)
        write_csv(perf / "cli_datasource.csv",
                  "epoch,ds_name,ds_type,statistics_enabled,InUseCount,ActiveCount,max_pool_size,WaitCount",
                  [(1792800000 + 10 * i, "My DS", "ds", "false", 0, 1, 20, 0) for i in range(3)])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide")
        text = "\n".join(read_sheets(next(out.glob("05_イントラWEBコンテナ-フロント/perf_report_*.xlsx")))["サマリー"].values())
        self.assertIn("--command='/subsystem=datasources/data-source=\"My DS\"/statistics=pool:"
                      "write-attribute(name=statistics-enabled,value=true)'", text)

    def _single_task(self, name, files, *args):
        """Write the CSVs {file name: (header, rows)} as one front/intra-web task and return its sheets."""
        root = self.out.parent / name
        perf = root / f"front/logs/intra-web/mid/task-{name}/perf"
        perf.mkdir(parents=True)
        for file_name, (header, rows) in files.items():
            write_csv(perf / file_name, header, rows)
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoRecommendedMetrics", *args)
        return read_sheets(next(out.glob("05_イントラWEBコンテナ-フロント/perf_report_*.xlsx")))

    @staticmethod
    def _column(sheet, key):
        """Values (row 7 down) of the data column whose CSV name (row 6) is key."""
        col = next(ref[:-1] for ref, text in sheet.items() if ref[-1:] == "6" and ref[:-1].isalpha() and text == key)
        last = max(int(ref[len(col):]) for ref in sheet if ref.startswith(col) and ref[len(col):].isdigit())
        return [sheet.get(f"{col}{r}", "") for r in range(7, last + 1)]

    def _task_digest(self, name):
        path = next((self.out.parent / name / "out").rglob("perf_report_*.xlsx"))
        with ZipFile(path) as book:
            return json.loads(ET.fromstring(book.read("customXml/item1.xml")).text)

    def test_cpu_wait_and_partial_breakdown(self):
        t = 1792800000
        for name, peak, expected in (("wait-increase", 0.7, 1.25), ("wait-review", 0.5, 1)):
            sheets = self._single_task(name, {
                "cpu_env.csv": ("category,key,value", [("ecs", "container_cpu_units", 1024),
                                                         ("judgement", "share_vcpu", 1)]),
                "cpu_sched.csv": ("epoch,jboss_cpu_cores,gc_cpu_cores,jit_cpu_cores,cfs_throttled", [
                    (t, peak, peak * 0.14, "", 1), (t + 5, 0.2, "", 0.06, 0),
                    (t + 10, 0.2, "", 0.02, 0)]),
            }, "-NoPremise")
            cpu = self._task_digest(name)["ana"]["Cpu"]
            text = "\n".join(sheets["サマリー"].values())
            with self.subTest(name=name):
                self.assertAlmostEqual(0.14, cpu["GcRatio"])
                self.assertAlmostEqual(0.20, cpu["JitRatio"])
                self.assertEqual(expected, cpu["FinalVcpu"])
                self.assertNotEqual("適正", cpu["Eval"])
                self.assertNotIn("CPU の待ちもありません", text)
                self.assertNotIn("GC の CPU を減らす", text)

    def test_db_conclusions_require_matching_observations(self):
        t = 1792800000
        sheets = self._single_task("db-last", {
            "cli_datasource.csv": ("epoch,ds_type,ds_name,max_pool_size,InUseCount,WaitCount", [
                (t, "ds", "Earlier", 20, 1, 0), (t + 10, "ds", "Earlier", 20, 1, 0),
                (t, "ds", "Paired", 20, 1, 0), (t + 20, "ds", "Paired", 20, 2, 0),
                (t, "ds", "Missing", 20, 1, ""), (t + 20, "ds", "Missing", 20, 0, "")]),
            "cli_jvm.csv": ("epoch,active_requests", [(t, 1), (t + 10, 1), (t + 20, 0)]),
        })
        pools = {p["Name"]: p for p in self._task_digest("db-last")["ana"]["Db"]["Pools"]}
        self.assertFalse(pools["Earlier"]["Leak"])
        self.assertTrue(pools["Paired"]["Leak"])
        self.assertEqual(20, pools["Missing"]["RecMax"])
        self.assertIn("待ちの件数を確認できません", "\n".join(sheets["サマリー"].values()))

    def test_uneven_intervals_use_elapsed_seconds(self):
        t = 1792800000
        sheets = self._single_task("uneven", {
            "cli_transactions.csv": ("epoch,number-of-committed-transactions", [
                (t, 0), (t + 5, 100), (t + 10, ""), (t + 25, 200), (t + 30, 300)]),
            "cli_jvm.csv": ("epoch,active_requests", [(t + 5, 1), (t + 25, 4), (t + 30, 1)]),
            "cli_undertow.csv": ("epoch,listener,request-count", [
                (t, "a", 0), (t + 5, "a", 100), (t + 25, "a", 200), (t + 30, "a", 300)]),
        })
        metrics = self._task_digest("uneven")["metrics"]
        self.assertAlmostEqual(10, metrics["tps"])  # 300 commits in 30 seconds
        self.assertAlmostEqual(300, metrics["rtest"])  # (1*5 + 4*20 + 1*5) / 300 s
        self.assertIn("コミットは平均 10.0 件/秒", "\n".join(sheets["サマリー"].values()))

    def test_thread_limits_are_compared_at_the_same_time(self):
        t = 1792800000
        sheets = self._single_task("worker-limit", {
            "cli_io_worker.csv": ("epoch,worker,busy-task-thread-count,max-pool-size,queue-size", [
                (t, "Reduced", 8, 16, 0), (t + 10, "Reduced", 1, 4, 0),
                (t, "Raised", 4, 4, 0), (t + 10, "Raised", 2, 16, 0)]),
            "cli_threadpool.csv": ("epoch,pool_type,pool,active,max", [
                (t, "ejb", "ReducedPool", 8, 16), (t + 10, "ejb", "ReducedPool", 1, 4),
                (t, "ejb", "RaisedPool", 4, 4), (t + 10, "ejb", "RaisedPool", 2, 16)]),
            "cli_transactions.csv": ("epoch,number-of-timed-out-transactions", [(t, 0), (t + 10, 1)]),
        })
        summary = sheets["サマリー"]
        text = "\n".join(summary.values())
        self.assertIn("IO ワーカー「Raised」", summary["B6"])
        self.assertNotIn("IO ワーカー「Reduced」", summary["B6"])
        self.assertNotRegex(text, r"ReducedPool」の実行中のスレッドが")
        self.assertRegex(text, r"RaisedPool」の実行中のスレッドが")
        self.assertIn("上限に対する使用率は最大 50%", "\n".join(sheets["グラフ"].values()))
        self.assertNotIn("ヒューリスティックは 0 件", text)

    def test_disjoint_http_windows_do_not_imply_continuous_load(self):
        t = 1792800000
        sheets = self._single_task("disjoint", {
            "cli_undertow.csv": ("epoch,listener,request-count", [
                (t, "a", 0), (t + 10, "a", 100), (t + 90, "b", 0), (t + 100, "b", 100)]),
            "cpu_sched.csv": ("epoch,jboss_cpu_cores", [(t + i, 1) for i in range(0, 101, 10)]),
        })
        metrics = self._task_digest("disjoint")["metrics"]
        self.assertEqual(200, metrics["req"])
        self.assertNotIn("rps", metrics)
        self.assertNotIn("msreq", metrics)
        self.assertIn("リスナーごとに観測期間が異なる", "\n".join(sheets["サマリー"].values()))

    def test_sparse_heap_and_idle_cpu_are_not_sizing_evidence(self):
        t = 1792800000
        sheets = self._single_task("sparse-sizing", {
            "cli_jvm.csv": ("epoch,heap_max", [(t, 1024 ** 3)]),
            "jvm_jstat_gc.csv": ("epoch,FGC,GCT", [(t, 0, 0)]),
            "cpu_sched.csv": ("epoch,jboss_cpu_cores", [(t + i, i / 1000) for i in range(30)]),
        })
        digest = self._task_digest("sparse-sizing")
        text = "\n".join(sheets["サマリー"].values())
        self.assertNotIn("recxmx", digest["metrics"])
        self.assertIn("判断できません", digest["eval"]["heapv"])
        self.assertNotIn("ヒープの大きさ・GC・メモリ全体に問題はありません", text)
        self.assertNotIn("最大ヒープが分からない", text)
        self.assertNotIn("reccpu", digest["metrics"])
        self.assertIn("負荷中の基準", text)

    def test_top_missing_process_is_not_a_zero_cpu_sample(self):
        t = 1792800000
        self._single_task("top-missing", {
            "os_top_summary.csv": ("epoch,cpu_id", [(t + s, 90) for s in (0, 5, 10, 15)]),
            "os_top_process.csv": ("epoch,role,pid,cpu_pct", [
                (t, "other", 11, 5), (t + 5, "jboss", 10, ""),
                (t + 10, "jboss", 10, 0), (t + 15, "jboss", 10, 10)]),
        })
        metrics = self._task_digest("top-missing")["metrics"]
        self.assertEqual(0.05, metrics["cpu"])
        self.assertEqual(0.1, metrics["cpumax"])

    def test_missing_wait_count_in_comparison_and_rebuild(self):
        root = self.out.parent / "unmeasured-waits"
        for task in ("task-one", "task-two"):
            self._db_task(root, task, 20, 2, ["", ""])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-NoItemGuide", "-NoRecommendedMetrics")
        run_report("-SummaryFrom", out, "-SummaryAll")
        summaries = list(out.rglob("perf_summary_*.xlsx"))
        self.assertEqual(2, len(summaries))
        for path in summaries:
            text = "\n".join(read_sheets(path)["サマリー"].values())
            self.assertIn("待ち件数が不明", text)
            self.assertNotIn("期間の待ち 0 件", text)

    def test_comparison_uses_each_tasks_own_limits(self):
        root = self.out.parent / "different-limits"
        t = 1792800000
        for tid, cores, share, used, mem, heap in [
                ("aaaa1111", 1, 0.5, 0.30, 700, 400), ("bbbb2222", 8, 3.25, 1.25, 3000, 1200)]:
            for comp in ("front", "back"):
                perf = root / "in" / comp / "logs" / "intra-web" / "mid" / tid / "perf"
                perf.mkdir(parents=True)
                write_csv(perf / "cpu_env.csv", "category,key,value", [
                    ("ecs", "task_cpu_vcpu", cores), ("ecs", "container_cpu_units", int(share * 1024)),
                    ("judgement", "share_vcpu", share), ("ecs", "task_memory_mib", mem * 2),
                    ("ecs", "container_memory_mib", mem)])
                write_csv(perf / "cpu_sched.csv", "epoch,jboss_cpu_cores", [(t, used), (t + 5, used)])
                write_csv(perf / "cli_jvm.csv", "epoch,heap_max", [(t, heap * 1048576)])
        out = root / "out"
        run_report("-InputPath", root / "in", "-OutputPath", out, "-NoPremise", "-NoItemGuide",
                   "-NoRecommendedMetrics")
        text = "\n".join(read_sheets(next(out.rglob("perf_summary_*.xlsx")))["サマリー"].values())
        # The larger task has the highest absolute demand but the smaller one has the highest ratios.
        self.assertIn("0.60/1.00 vCPU (60%)", text)
        self.assertNotIn("タスク定義の vCPU を 8.00 vCPU 以上に調整", text)
        # Even without GC counters we can compare the estimated JVM footprint to the memory limit.
        self.assertIn("840/700 MiB (120%)", text)
        self.assertIn("1,680/1,400 MiB (120%)", text)
        self.assertIn("OOM", text)

    def test_http_counter_window_and_cpu_coverage(self):
        t = 1792800000
        http = ("epoch,server,listener_type,listener,request-count,error-count", [
            (t + sec, "main", "http", "a", req, err)
            for sec, req, err in [(0, "", ""), (5, 10, ""), (10, 60, 4), (15, 110, 9), (30, "", "")]])
        for case, middle in (("edges", 1), ("missing", "")):
            name = "window-" + case
            self._single_task(name, {
                "cli_undertow.csv": http,
                "cpu_sched.csv": ("epoch,jboss_cpu_cores", [
                    (t, ""), (t + 8, 2), (t + 12, middle), (t + 20, 3), (t + 30, 4)]),
            })
            metrics = self._task_digest(name)["metrics"]
            with self.subTest(case=case):
                self.assertEqual(100, metrics["req"])
                self.assertAlmostEqual(10, metrics["rps"])  # only t+5 through t+15
                self.assertEqual(5, metrics["err"])
                self.assertAlmostEqual(0.1, metrics["errp"])  # paired interval t+10 through t+15
                if case == "edges":
                    self.assertAlmostEqual(190, metrics["msreq"])  # (3*2 + 4*1 + 3*3) CPU seconds
                else:
                    self.assertNotIn("msreq", metrics)

    def test_http_error_chart_keeps_listener_missing_request_count(self):
        t = 1792800000
        sheets = self._single_task("errors-only", {
            "cli_undertow.csv": ("epoch,server,listener_type,listener,request-count,error-count", [
                (t, "main", "http", "a", 0, 0), (t + 10, "main", "http", "a", 100, 0),
                (t, "main", "http", "b", "", 1), (t + 10, "main", "http", "b", "", 4)]),
        })
        metrics = self._task_digest("errors-only")["metrics"]
        self.assertEqual(3, metrics["err"])
        self.assertEqual(0, metrics["errp"])  # only listener a has both counters
        self.assertNotIn("rps", metrics)
        self.assertNotIn("全リスナーで計測区間がそろったときのピーク", "\n".join(sheets["サマリー"].values()))
        charts = "\n".join(sheets["グラフ"].values())
        self.assertIn("「main / http / b」で 3 件", charts)
        self.assertNotIn("HTTP 500 エラー (Undertow error-count) はありませんでした", charts)

    def test_duration_uses_epoch_seconds_at_ten_minute_boundary(self):
        for start, seconds, clock in ((1792800000, 10, "00:00:10"),
                                      (1792800002, 599, "00:09:59"),
                                      (1792800002, 600, "00:10:00")):
            with self.subTest(seconds=seconds):
                sheets = self._single_task(f"duration-{seconds}", {
                    "cpu_sched.csv": ("epoch,jboss_cpu_cores", [(start, 1), (start + seconds, 1)]),
                })
                text = "\n".join(value for sheet in sheets.values() for value in sheet.values())
                self.assertIn(f"（{clock}）", text)
                self.assertEqual(seconds < 600, "試験時間が 10 分未満" in text)

    def test_db_pool_demand_and_bounds(self):
        t = 1792800000
        hdr = ("epoch,ds_type,ds_name,min_pool_size,max_pool_size,InUseCount,WaitCount,"
               "TotalUsageTime,TotalBlockingTime,MaxUsedCount")
        sheets = self._single_task("db-bounds", {
            "cli_datasource.csv": (hdr, [
                (t, "ds", "Floor", 15, 20, 1, 0, 0, 0, 1),
                (t + 10, "ds", "Floor", 15, 20, 1, 0, 10000, 0, 1),
                (t, "ds", "Demand", 0, 10, 1, 0, 0, 0, 1),
                (t + 10, "ds", "Demand", 0, 10, 1, 1, 10000, "", 1),
                (t + 20, "ds", "Demand", 0, 10, 9, 2, 100000, 200000, 9),
                (t, "ds", "Between", 0, 10, 0, 0, 0, 0, 0),
                (t + 10, "ds", "Between", 0, 10, 0, 0, 1000, 0, 10)]),
            "cli_io_worker.csv": ("epoch,worker,max-pool-size", [(t, "a", 8), (t, "b", 16)]),
        })
        pools = {p["Name"]: p for p in self._task_digest("db-bounds")["ana"]["Db"]["Pools"]}
        with self.subTest("min-pool-size"):
            self.assertEqual(15, pools["Floor"]["RecMax"])
        with self.subTest("common interval"):
            self.assertEqual(15, pools["Demand"]["DMax"])  # (100000 + 200000) / 20000 ms
            self.assertIn("平均使用 + 平均待ち の最大) は 15.0", "\n".join(
                value for cells in sheets.values() for value in cells.values()))
        with self.subTest("worker limits"):
            self.assertEqual(18, pools["Demand"]["RecMax"])  # ceil(15 * 1.2), within 8+16
        with self.subTest("activity between samples"):
            self.assertIn("Between", pools)
            self.assertTrue(pools["Between"]["HitMax"])

    def test_full_gc_outside_displayed_rows(self):
        t = 1792800000
        for case in ("jstat", "partial", "partial-cause", "jfr"):
            name = "fullgc-" + case
            files = {"cli_jvm.csv": ("epoch,heap_max,heap_used", [(t, 256 * 1048576, 40 * 1048576)])}
            if case != "jfr":
                samples = [(t, 1, 1, ""), (t + 10, 2, 1, "")]
                if case != "partial-cause":
                    samples.append((t + 20, 2, 2, "System.gc()"))
                samples.append((t + 30, 2, 3, "Allocation Failure"))
                files["jvm_jstat_gc.csv"] = ("epoch,YGC,FGC,LGCC", samples)
            if case != "jstat":
                rows = [(t, "G1New", "", 10), (t + 10, "G1New", "", 15)]
                if case in ("partial-cause", "jfr"):
                    rows.append((t + 20, "G1Full", "System.gc()", 800))
                if case == "jfr":
                    rows.append((t + 30, "G1Full", "Allocation Failure", 1200))
                files["jfr_gc.csv"] = ("epoch,name,cause,longest_pause_ms", rows)
            self._single_task(name, files, "-MaxRows", 2)
            digest = self._task_digest(name)
            with self.subTest(case=case):
                heap = digest["ana"]["Heap"]
                self.assertEqual(1, heap["FullSys"])
                self.assertEqual(1, heap["FullOther"])
                self.assertEqual(2, digest["metrics"]["fgc"])
                if case == "jfr":
                    self.assertEqual(1200, digest["metrics"]["gcmax"])
                    self.assertEqual(1200, heap["GcPauseMax"])

    def test_legacy_cpu_share_keeps_unit_precision(self):
        t = 1792800000
        sheets = self._single_task("unit-precision", {
            "cpu_env.csv": ("epoch,pid,category,key,value", [
                (t, 1, "ecs", "container_cpu_units", 128),
                (t, 1, "judgement", "share_vcpu", 0.13),
                (t, 1, "judgement", "share_source", "container")]),
            "cpu_sched.csv": ("epoch,jboss_cpu_cores", [(t, 0.125), (t + 10, 0.125)]),
        })
        digest = self._task_digest("unit-precision")
        self.assertEqual(0.125, digest["metrics"]["share"])
        self.assertEqual(1, digest["metrics"]["cpushr"])
        self.assertEqual(128, digest["ana"]["Cpu"]["ContUnits"])
        self.assertEqual(["0.125", "0.125"],
                         self._column(sheets["③CPUスケジューリング"], "cpu_env: share_vcpu"))

    def test_interval_after_failed_cli_row_is_not_lost(self):
        """3.9.2: a row without the counter (jboss-cli did not answer, cli_ok=0) does not erase the next increase:
        the next row is compared with the last row that had the value, and 毎秒 divides by the time since that row."""
        t = 1792800000
        sheets = self._single_task("cligap", {
            "cli_jvm.csv": ("epoch,cli_ok,os_threads,started_threads,unloaded_classes,heap_used,heap_max", [
                (t, 1, 80, 100, 0, 50 * 1048576, 256 * 1048576),
                (t + 10, 1, 81, 130, 0, 60 * 1048576, 256 * 1048576),
                (t + 20, 0, 85, "", "", "", ""),
                (t + 30, 1, 86, 190, 2, 70 * 1048576, 256 * 1048576)]),
            "cli_transactions.csv": ("epoch,number-of-transactions,number-of-committed-transactions", [
                (t, 100, 100), (t + 10, 110, 110), (t + 20, "", ""), (t + 40, 170, 170)]),
        })
        jvm = sheets["①JVM（CLI）"]
        self.assertEqual(["", "30", "", "60"], self._column(jvm, "Δ started_threads"))
        self.assertEqual(["", "0", "", "2"], self._column(jvm, "Δ unloaded_classes"))
        self.assertEqual("", self._column(jvm, "heap_used")[2])  # the failed row stays blank, not 0
        tx = sheets["①トランザクション"]
        self.assertEqual(["", "10", "", "60"], self._column(tx, "Δ committed"))
        self.assertEqual(["", "1", "", "2"], self._column(tx, "Δ committed÷経過"))  # 60 / 30 s, not 60 / 20 s

    def test_cpu_breakdown_blank_while_total_blank(self):
        """3.9.2: cpu_sched.csv of perf-metrics.sh 3.1.0 has GC / JIT / app 0.000 while the total is blank
        (no previous CPU time just after JBoss started); the report treats them as blank, not as measured 0."""
        t = 1792800000
        sheets = self._single_task("schedfirst", {
            "cpu_sched.csv": ("epoch,cpus,jboss_cpu_cores,jboss_threads_running,gc_cpu_cores,jit_cpu_cores,app_cpu_cores", [
                (t, 4, "", 6, "0.000", "0.000", "0.000"),
                (t + 5, 4, "0.740", 0, "0.033", "0.306", "0.000"),
                (t + 10, 4, "1.461", 1, "0.216", "0.367", "0.038")]),
        })
        cpu = sheets["③CPUスケジューリング"]
        for key, values in (("gc_cpu_cores", ["", "0.033", "0.216"]), ("jit_cpu_cores", ["", "0.306", "0.367"]),
                            ("app_cpu_cores", ["", "0", "0.038"]), ("jboss_threads_running", ["6", "0", "1"])):
            self.assertEqual(values, self._column(cpu, key), key)
        self.assertIn("合計とは一致しません", cpu["A2"])
        self.assertIn("前回の値が無く計算できない区間", cpu["A2"])

    def test_thread_states_use_the_same_groups_as_proc(self):
        """3.9.2: jcmd thread groups jit / jfr (perf-metrics.sh 3.2.0) get their own columns; with older data
        (JIT and JFR inside jvm) the sheet says so. GC threads are not Java threads and are never counted."""
        t = 1792800000
        header = "epoch,group,total,runnable,blocked,waiting,timed_waiting,busy"
        new = self._single_task("tsnew", {"jvm_thread_states.csv": (header, [
            (t, "all", 20, 8, 0, 2, 10, 12), (t, "jvm", 8, 5, 0, 1, 2, 8), (t, "jit", 2, 2, 0, 0, 0, 2),
            (t, "jfr", 2, 1, 0, 0, 1, 2), (t, "http-task", 8, 0, 0, 1, 7, 0)])})["②スレッド状態"]
        self.assertEqual(["2"], self._column(new, "jit.total"))
        self.assertEqual(["2"], self._column(new, "jfr.total"))
        self.assertIn("分類は ③JBossスレッド と同じ", new["A2"])
        self.assertIn("GC のスレッド・VM Thread は Java の状態を持たないため含みません", new["A2"])
        self.assertNotIn("「JVM 内部」に含めています", new["A2"])
        old = self._single_task("tsold", {"jvm_thread_states.csv": (header, [
            (t, "all", 20, 8, 0, 2, 10, 12), (t, "jvm", 12, 8, 0, 1, 3, 12), (t, "http-task", 8, 0, 0, 1, 7, 0)])})["②スレッド状態"]
        self.assertNotIn("jit.total", old.values())
        self.assertIn("JIT コンパイラーと JFR のスレッドを「JVM 内部」に含めています", old["A2"])

    def test_pack_tar_with_work_fifo_is_read(self):
        """3.9.2: a pack .tar of perf-metrics.sh 3.1.0 that holds .work/cli.in (a FIFO, when the work directory had to be
        under perf/) is read; tar.exe on Windows cannot create a FIFO and used to fail the whole archive."""
        import io
        import tarfile
        root = self.out.parent / "fifotar"
        root.mkdir()
        archive = root / "perf_task-fifo_20261024_231417.tar"
        rows = "\n".join(f"{1792800000 + 10 * i},4,0.5" for i in range(3))
        with tarfile.open(archive, "w") as tar:
            for name, data in (("perf/cpu_sched.csv", "epoch,cpus,jboss_cpu_cores\n" + rows + "\n"),
                               ("perf/.work/cli.out", "x\n")):
                info = tarfile.TarInfo(name)
                info.size = len(data.encode())
                tar.addfile(info, io.BytesIO(data.encode()))
            fifo = tarfile.TarInfo("perf/.work/cli.in")
            fifo.type = tarfile.FIFOTYPE
            tar.addfile(fifo)
        out = root / "out"
        run_report("-InputPath", archive, "-OutputPath", out, "-NoItemGuide", "-NoRecommendedMetrics")
        self.assertEqual(1, len(list(out.rglob("perf_report_*.xlsx"))))

    def test_jfr_heading_and_cpu_units_in_legend(self):
        """3.9.2: the hot-method ranking says it includes JDK methods (top of the stack), the JFR sheet says -From / -To
        is not applied, and the legend has a table of what 100% means on each sheet (only rows for sheets in the book)."""
        fixture = SCRIPT.parents[1] / "test/fixtures/perf_sample"
        out = self.out.parent / "units"
        out.mkdir()
        run_report("-InputPath", fixture, "-OutputPath", out / "full.xlsx", "-UseRecordedTime", "-NoItemGuide",
                   "-From", "2026-10-24 23:12:00", "-To", "2026-10-24 23:13:30")
        sheets = read_sheets(out / "full.xlsx")
        jfr = "\n".join(sheets["②JFR上位"].values())
        self.assertIn("CPU を使ったメソッド（実行サンプルの上位、JDK 内部を含む）", jfr)
        self.assertIn("-From / -To の期間指定は反映されません", sheets["②JFR上位"]["A2"])
        legend = sheets["凡例"]
        rows = {}
        for ref, text in legend.items():
            col, row = ref[0], int(ref[1:])
            rows.setdefault(row, {})[col] = text
        units = {r.get("A"): r for r in rows.values() if r.get("A") in (
            "CPU%（1 コア = 100）", "CPU（%、全 CPU）", "CPU（コア）・取り分（vCPU）", "JVM の CPU（%、全 CPU）", "ロードアベレージ")}
        self.assertEqual(5, len(units), sorted(units))
        self.assertIn("1 コアを使い切ると 100%", units["CPU%（1 コア = 100）"]["B"])
        self.assertIn("②JVM統計（JFR）", units["JVM の CPU（%、全 CPU）"]["C"])
        # A perf/ with only cpu_sched.csv: only the rows (and sheet names) of the sheets in that book.
        small = self._single_task("unitsmall", {"cpu_sched.csv": ("epoch,cpus,jboss_cpu_cores,load1", [
            (1792800000 + 10 * i, 4, 0.5, 1.0) for i in range(3)])})
        names = {text for ref, text in small["凡例"].items() if ref.startswith("A")}
        self.assertIn("CPU（コア）・取り分（vCPU）", names)
        self.assertNotIn("CPU%（1 コア = 100）", names)
        self.assertNotIn("JVM の CPU（%、全 CPU）", names)
        self.assertFalse(any("③top概要" in text for ref, text in small["凡例"].items() if ref.startswith("C")))
        # the chart titles carry the same unit words
        with ZipFile(out / "full.xlsx") as book:
            charts = "".join(book.read(n).decode("utf-8") for n in book.namelist() if n.startswith("xl/charts/chart"))
        self.assertIn("JVM の CPU（%、全 CPU）", charts)
        self.assertIn("CPU の steal・iowait（%、全 CPU）", charts)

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

    def test_cli_validation_settings_feed_summary(self):
        """jboss-cli の接続検証とアイドル保持は、要旨・雑感・評価の材料になる。プロキシの秒数は測定値として書かない。"""
        t = 1792800000
        header = ("epoch,ds_name,ds_type,InUseCount,ActiveCount,AvailableCount,max_pool_size,WaitCount,"
                  "CreatedCount,DestroyedCount,AverageBlockingTime,validate_on_match,background_validation,"
                  "background_validation_millis,idle_timeout_minutes,use_fast_fail,no_tx_separate_pool")
        rows = []
        for i, (inu, avail, wait, cre, des) in enumerate((
                (1, 14, 0, 2, 0),
                (15, 0, 0, 2, 0),
                (15, 0, 4, 6, 4),
                (8, 7, 4, 8, 6))):
            rows.append((t + 10 * i, "INF_DATA_SOURCE", "xa", inu, inu, avail, 15, wait, cre, des, 40,
                         "true", "true", 60000, 300, "false", "true"))
        sheets = self._single_task("dsval", {"cli_datasource.csv": (header, rows)})
        text = "\n".join(sheets["サマリー"].values())
        self.assertIn("validate-on-match と background-validation が両方 true", text)
        self.assertIn("同時に有効にしない", text)
        self.assertIn("60000", text)
        self.assertIn("300", text)
        self.assertIn("no-tx-separate-pool=true", text)
        self.assertIn("XA", text)
        self.assertIn("Aurora MySQL", text)
        self.assertIn("断定しません", text)
        self.assertIn("JTL", text)
        self.assertIn("max-pool-size の合計は 15 本", text)
        self.assertIn("サブプール考慮後の合計保管上限は 30 本", text)
        self.assertNotIn("IdleClientTimeout は 30", text)
        self.assertIn("validate-on-match と background-validation の一方だけを true", text)

    def test_report_xa_subpool_capacity_and_wait_counts(self):
        t = 1792800000
        header = ("epoch,ds_type,ds_name,no_tx_separate_pool,statistics_enabled,max_pool_size,"
                  "InUseCount,ActiveCount,IdleCount,AvailableCount,WaitCount,BlockingFailureCount")
        files = {"cli_datasource.csv": (header, [
            (t, "xa", "SplitDS", "true", "true", 20, 10, 14, 4, 10, 100, 0),
            (t + 10, "xa", "SplitDS", "true", "true", 20, 20, 24, 4, 0, 105, 0),
            (t + 20, "xa", "SplitDS", "true", "true", 20, "", "", "", "", "", ""),
            (t + 30, "xa", "SplitDS", "true", "true", 20, 8, 12, 4, 12, 106, 0),
            (t, "ds", "LocalDS", "false", "false", 20, 0, 0, 0, 0, 0, 0),
        ])}
        sheets = self._single_task("subpools-auto", files)
        sheet = sheets["①DB接続プール"]

        def values(key, source="SplitDS"):
            return [value for name, value in zip(self._column(sheet, "ds_name"), self._column(sheet, key))
                    if name == source]

        self.assertIn("サブプール考慮", sheet.values())
        self.assertIn("待ち発生（件）", sheet.values())
        self.assertIn("今回の計測時点の接続数", sheet["A2"])
        self.assertEqual(["10", "0", "", "12"], values("AvailableCount"))
        self.assertEqual(["40"] * 4, values("max-pool-size × プール数"))
        self.assertEqual(["30", "20", "", "32"], values("合計上限 − InUseCount（下限 0）"))
        self.assertEqual(["0.25", "0.5", "", "0.2"], values("InUseCount ÷ 合計上限"))
        self.assertEqual(["", "5", "", "1"], values("Δ WaitCount"))
        self.assertEqual(["20"], values("max-pool-size × プール数", "LocalDS"))
        self.assertEqual([""], values("InUseCount ÷ 合計上限", "LocalDS"))

        workbook = next((self.out.parent / "subpools-auto/out").rglob("perf_report_*.xlsx"))
        with ZipFile(workbook) as book:
            digest = json.loads(ET.fromstring(book.read("customXml/item1.xml")).text)
            split = next(p for p in digest["ana"]["Db"]["Pools"] if p["Name"] == "SplitDS")
            self.assertEqual((40, 0.5, 6, False),
                             (split["PoolCapacity"], split["UseR"], split["Wait"], split["HitMax"]))
            charts = [book.read(name).decode("utf-8") for name in book.namelist()
                      if name.startswith("xl/charts/chart") and name.endswith(".xml")]
            pool_chart = next(chart for chart in charts if "SplitDS：接続数" in chart)
            self.assertIn("最大プール（サブプール考慮）", pool_chart)
            cap_col = next(ref[:-1] for ref, value in sheet.items() if ref.endswith("6")
                           and value == "max-pool-size × プール数")
            self.assertIn(f"!${cap_col}$7:${cap_col}$10</c:f>", pool_chart)

        forced_false = self._single_task("subpools-false", files, "-NoTxSeparatePool", "false")
        self.assertNotIn("サブプール考慮", forced_false["①DB接続プール"].values())
        self.assertIn("20 / 20", forced_false["サマリー"].values())

        comparison = self.out.parent / "subpool-comparison"
        comparison.mkdir()
        shutil.copy(workbook, comparison)
        unsplit = next((self.out.parent / "subpools-false/out").rglob("perf_report_*.xlsx"))
        shutil.copy(unsplit, comparison)
        run_report("-SummaryFrom", comparison, "-SummaryAll", "-NoItemGuide")
        compared = read_sheets(next(comparison.rglob("perf_summary_*.xlsx")))
        comparison_text = "\n".join(value for cells in compared.values() for value in cells.values())
        self.assertIn("SplitDS: 現在 60 → 推奨 75 接続", comparison_text)

        legacy = {"cli_datasource.csv": ("epoch,ds_type,ds_name,InUseCount", [(t, "xa", "OldXA", 12)])}
        forced_true = self._single_task("subpools-true", legacy, "-NoTxSeparatePool", "true")["①DB接続プール"]
        self.assertEqual(["40"], self._column(forced_true, "max-pool-size × プール数"))
        self.assertEqual(["0.3"], self._column(forced_true, "InUseCount ÷ 合計上限"))

    @unittest.skipUnless(shutil.which("javac") and shutil.which("java"), "requires JDK javac/java")
    def test_b1_b2_perfjfrcsv_staging_and_multijvm(self):
        """B1/B2: PerfJfrCsv atomic staging, exit 3 on corrupt JFR preserving old CSVs,
        and multi-JVM jvmStartTime separation + crashed same-PID repo preservation."""
        import hashlib
        import re
        pm_text = (SCRIPT.parents[1] / "docker/base/perf-metrics.sh").read_text(encoding="utf-8")
        m = re.search(r"PM_JFR_JAVA='(.*?)'\n", pm_text, re.S)
        self.assertIsNotNone(m)
        java_src = m.group(1) + "\n"
        self.assertNotIn("'", java_src)
        sha = hashlib.sha256(java_src.encode("utf-8")).hexdigest().upper()
        ps_text = SCRIPT.read_text(encoding="utf-8-sig")
        self.assertTrue(sha in ps_text, f"SHA {sha} not in $JfrJavaSha256")

        work = self.out.parent / "b1b2"
        src_dir = work / "src"
        jfr_dir = work / "jfr"
        out_dir = work / "out"
        for d in (src_dir, jfr_dir, out_dir):
            d.mkdir(parents=True)
        (src_dir / "PerfJfrCsv.java").write_text(java_src, encoding="utf-8")
        (src_dir / "GcGen.java").write_text(
            "public class GcGen { public static void main(String[] a) throws Exception { "
            "byte[] b = new byte[4*1024*1024]; System.gc(); Thread.sleep(80); System.out.println(b.length); } }\n",
            encoding="utf-8")
        subprocess.run(["javac", str(src_dir / "PerfJfrCsv.java"), str(src_dir / "GcGen.java")], check=True)

        j1 = work / "jvm1.jfr"
        j2 = work / "jvm2.jfr"
        for jf in (j1, j2):
            subprocess.run([
                "java", f"-XX:StartFlightRecording=settings=default,dumponexit=true,filename={jf}",
                "-Xmx64m", "-cp", str(src_dir), "GcGen"
            ], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

        # Simulate same-PID prior crashed JVM chunk (repo1) + current JVM exit dump & repo2 (must skip repo2, keep repo1)
        repo1 = jfr_dir / "2026_01_01_00_00_00_1234"
        repo2 = jfr_dir / "2026_01_01_00_01_00_1234"
        repo1.mkdir(); repo2.mkdir()
        shutil.copy2(j1, repo1 / "chunk1.jfr")
        shutil.copy2(j2, repo2 / "chunk1.jfr")
        shutil.copy2(j2, jfr_dir / "perf_1234_2026_01_01_00_01_00.jfr")

        r = subprocess.run(["java", "-cp", str(src_dir), "PerfJfrCsv", str(out_dir), "10", str(jfr_dir)],
                           stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        self.assertEqual(0, r.returncode, r.stderr)
        gc_csv = out_dir / "jfr_gc.csv"
        with gc_csv.open(encoding="utf-8") as fh:
            gc_rows = list(csv.reader(fh))
        self.assertEqual("jvm_start_ms", gc_rows[0][-1])
        starts = {row[-1] for row in gc_rows[1:] if row[-1]}
        self.assertEqual(2, len(starts), f"expected 2 distinct jvm_start_ms, got {starts}")
        # Confirm repo2 was skipped (only 1 row per (jvm_start_ms, gc_id))
        keys = [(row[-1], row[gc_rows[0].index("gc_id")]) for row in gc_rows[1:]]
        self.assertEqual(len(keys), len(set(keys)), f"duplicate GC rows: {keys}")

        # Corrupt JFR added -> exit 3 AND existing jfr_gc.csv preserved untouched
        prev_bytes = gc_csv.read_bytes()
        (jfr_dir / "perf_9999_corrupt.jfr").write_bytes(b"FLR\x00corrupt-truncated")
        r_bad = subprocess.run(["java", "-cp", str(src_dir), "PerfJfrCsv", str(out_dir), "10", str(jfr_dir)],
                               stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        self.assertEqual(3, r_bad.returncode, r_bad.stderr)
        self.assertEqual(prev_bytes, gc_csv.read_bytes())

        # Valid 0-event recording -> exit 0
        j0_dir = work / "j0"; j0_out = work / "j0_out"; j0_dir.mkdir(); j0_out.mkdir()
        subprocess.run([
            "java", f"-XX:StartFlightRecording=dumponexit=true,filename={j0_dir / 'empty.jfr'}",
            "-Xmx32m", "-version"
        ], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        r0 = subprocess.run(["java", "-cp", str(src_dir), "PerfJfrCsv", str(j0_out), "10", str(j0_dir)],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        self.assertEqual(0, r0.returncode, r0.stderr)

        # Report AllocTotals & ②GC（JFR） jvm_start_ms separation (no cross-JVM diff across 3600s downtime or blank row)
        t0 = 1792800000000
        sheets = self._single_task("jfrjsm", {
            "cli_jvm.csv": ("epoch,cli_ok,heap_used,heap_max", [
                (1792800000, 1, 150 * 1048576, 512 * 1048576),
            ]),
            "jfr_gc.csv": (
                "timestamp,epoch_ms,gc_id,name,cause,pause_ms,heap_before_mb,heap_after_mb,heap_committed_mb,jvm_start_ms", [
                    ("2026-10-24 00:00:00", t0, 1, "G1New", "Alloc", 10, 200, 100, 512, 1792799900000),
                    ("2026-10-24 00:00:10", t0 + 10000, 2, "G1New", "Alloc", 10, 250, 100, 512, 1792799900000),
                    ("2026-10-24 00:00:20", t0 + 20000, 3, "G1New", "Alloc", 10, 250, 100, 512, 1792799900000),
                    ("2026-10-24 00:00:30", t0 + 30000, 4, "G1New", "Alloc", 10, 250, 100, 512, 1792799900000),
                    ("2026-10-24 00:30:00", t0 + 1800000, 5, "G1New", "Alloc", 10, 900, 50, 1024, ""),
                    ("2026-10-24 01:00:00", t0 + 3600000, 1, "G1New", "Alloc", 10, 200, 100, 512, 1792803500000),
                    ("2026-10-24 01:00:10", t0 + 3610000, 2, "G1New", "Alloc", 10, 250, 100, 512, 1792803500000),
                    ("2026-10-24 01:00:20", t0 + 3620000, 3, "G1New", "Alloc", 10, 250, 100, 512, 1792803500000),
                    ("2026-10-24 01:00:30", t0 + 3630000, 4, "G1New", "Alloc", 10, 250, 100, 512, 1792803500000),
                ])
        })
        gc_sh = sheets["②GC（JFR）"]
        self.assertIn("jvm_start_ms", gc_sh.values())
        summary_txt = "\n".join(sheets["サマリー"].values())
        self.assertIn("1 行で jvm_start_ms が空欄", summary_txt)
        # Two active JVM segments: 6 * 150 MB = 900 MB over 2 * 30 s = 60 s -> 約 15 MB/秒 (NOT diluted by 3600s downtime or +800 MB blank row)
        self.assertIn("約 15 MB/秒", summary_txt)
        self.assertIn("合計 900 MB ÷ 60 秒", summary_txt)
        self.assertIn("GC 8 回", summary_txt)

    def test_b3_a3_sibling_archives_and_anonymous_dedup(self):
        """B3/A3: verified sibling pack .tar is silently skipped, other .zip is processed,
        and flat tasks without container.log_id are neither collapsed nor falsely paired in comparison."""
        import io
        import tarfile
        root = self.out.parent / "b3a3"
        parent = root / "front/logs/intra-web/mid/task-a"
        perf = parent / "perf"
        perf.mkdir(parents=True)
        meta_txt = "category,key,value\ncontainer,log_id,task-a\n"
        sched_txt = "epoch,cpus,jboss_cpu_cores\n1792800000,2,0.5\n1792800010,2,0.6\n"
        (perf / "perf_meta.csv").write_text(meta_txt, encoding="utf-8")
        (perf / "cpu_sched.csv").write_text(sched_txt, encoding="utf-8")
        # Verified sibling pack .tar matching perf/
        pack = parent / "perf_task-a_20261024_231417_99_deadbeef.tar"
        with tarfile.open(pack, "w") as tf:
            for nm, data in (("perf/perf_meta.csv", meta_txt), ("perf/cpu_sched.csv", sched_txt)):
                ti = tarfile.TarInfo(nm); b = data.encode("utf-8"); ti.size = len(b)
                tf.addfile(ti, io.BytesIO(b))
        # Different task in sibling other-task.zip MUST NOT be skipped
        other_zip = parent / "other-task.zip"
        with ZipFile(other_zip, "w") as zf:
            zf.writestr("front/logs/intra-web/mid/task-b/perf/perf_meta.csv",
                        "category,key,value\ncontainer,log_id,task-b\n")
            zf.writestr("front/logs/intra-web/mid/task-b/perf/cpu_sched.csv",
                        "epoch,cpus,jboss_cpu_cores\n1792800020,2,0.7\n1792800030,2,0.8\n")
        out = root / "out"
        stdout = run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoRecommendedMetrics")
        self.assertNotIn(".tar", stdout)
        reports = list(out.rglob("perf_report_*.xlsx"))
        self.assertEqual(2, len(reports), [p.name for p in reports])

        # Two anonymous flat tasks lacking container.log_id -> NOT deduped into 1, NOT paired in byTid
        anon_root = root / "anon"
        for sub, cpu in (("run1/perf", 0.3), ("run2/perf", 0.9)):
            d = anon_root / sub
            d.mkdir(parents=True)
            write_csv(d / "cpu_sched.csv", "epoch,cpus,jboss_cpu_cores",
                      [(1792800000, 2, cpu), (1792800010, 2, cpu)])
        anon_out = root / "anon_out"
        run_report("-InputPath", anon_root, "-OutputPath", anon_out, "-UseRecordedTime", "-NoItemGuide", "-NoRecommendedMetrics")
        self.assertEqual(2, len(list(anon_out.rglob("perf_report_*.xlsx"))))

    def test_b4_make_patches_atomic_on_errors(self):
        """B4: make_patches.py fails non-zero on missing/partial base or broken anchor and keeps existing .patch bytes."""
        import hashlib
        repo = SCRIPT.parents[1]
        work = self.out.parent / "b4"
        fake_repo = work / "repo"
        (fake_repo / "patches").mkdir(parents=True)
        shutil.copy2(repo / "patches/make_patches.py", fake_repo / "patches/make_patches.py")
        for rel in ("docker/base/entrypoint.sh", "docker/base/perf-metrics.sh",
                    "docker/front/Dockerfile", "docker/back/Dockerfile", "ecs/taskdef-perf.example.jsonc"):
            dst = fake_repo / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(repo / rel, dst)
        p_pin = fake_repo / "patches/pin_method.patch"
        p_cl = fake_repo / "patches/container_link_method.patch"
        p_pin.write_bytes(b"ORIG-PIN\n")
        p_cl.write_bytes(b"ORIG-CL\n")
        h_pin = hashlib.sha256(p_pin.read_bytes()).hexdigest()
        h_cl = hashlib.sha256(p_cl.read_bytes()).hexdigest()
        # 1) missing src
        r1 = subprocess.run([sys.executable, "-B", str(fake_repo / "patches/make_patches.py"), str(work / "missing")],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        self.assertNotEqual(0, r1.returncode)
        # 2) partial pin_method (missing Dockerfiles)
        base = work / "base"
        (base / "pin_method/docker/base").mkdir(parents=True)
        (base / "pin_method/docker/base/entrypoint.sh").write_text("#!/bin/sh\n", encoding="utf-8")
        r2 = subprocess.run([sys.executable, "-B", str(fake_repo / "patches/make_patches.py"), str(base)],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        self.assertNotEqual(0, r2.returncode)
        # 3) broken anchor in base Dockerfile
        for prefix in (base / "pin_method", base):
            for rel in ("docker/base/entrypoint.sh", "docker/front/Dockerfile",
                        "docker/back/Dockerfile", "ecs/taskdef-perf.example.jsonc"):
                dst = prefix / rel
                dst.parent.mkdir(parents=True, exist_ok=True)
                dst.write_text("dummy without anchor\n", encoding="utf-8")
        r3 = subprocess.run([sys.executable, "-B", str(fake_repo / "patches/make_patches.py"), str(base)],
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        self.assertNotEqual(0, r3.returncode)
        self.assertEqual(h_pin, hashlib.sha256(p_pin.read_bytes()).hexdigest())
        self.assertEqual(h_cl, hashlib.sha256(p_cl.read_bytes()).hexdigest())
        self.assertEqual([], list((fake_repo / "patches").glob("*.tmp.*")))

    def test_r1_maxrows_keeps_full_period_jstat_gc_totals(self):
        """R1: -MaxRows truncation does not alter full-period jstat GC counter totals or digest metrics."""
        t = 1792800000
        # 8 rows with a counter reset after row 3 (YGC: 10->12->15->20, reset 1->5->9->15; total Δ=10+14=24)
        rows = [
            (t + 0, 10, 0.10, 1, 0.20, 1000, 10000, 50000, 50000),
            (t + 10, 12, 0.14, 1, 0.20, 1000, 10000, 50000, 50000),
            (t + 20, 15, 0.20, 2, 0.40, 1000, 10000, 50000, 50000),
            (t + 30, 20, 0.30, 2, 0.40, 1000, 10000, 50000, 50000),
            (t + 40, 1, 0.02, 0, 0.00, 1000, 10000, 50000, 50000),
            (t + 50, 5, 0.10, 0, 0.00, 1000, 10000, 50000, 50000),
            (t + 60, 9, 0.18, 1, 0.30, 1000, 10000, 50000, 50000),
            (t + 70, 15, 0.30, 1, 0.30, 1000, 10000, 50000, 50000),
        ]
        hdr = "epoch,YGC,YGCT,FGC,FGCT,EU,EC,OU,OC"
        digests = {}
        for tag, extra in (("full", []), ("trunc", ["-MaxRows", "2"])):
            root = self.out.parent / f"r1_{tag}"
            perf = root / "front/logs/intra-web/mid/task-r1/perf"
            perf.mkdir(parents=True)
            write_csv(perf / "jvm_jstat_gc.csv", hdr, rows)
            out = root / "out"
            run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide",
                       "-NoRecommendedMetrics", *extra)
            book_path = next(out.rglob("perf_report_*.xlsx"))
            with ZipFile(book_path) as book:
                digests[tag] = json.loads(ET.fromstring(book.read("customXml/item1.xml")).text)
        for k in ("ygcm", "ygca", "fgc"):
            self.assertIsNotNone(digests["full"]["metrics"].get(k), k)
            self.assertEqual(digests["full"]["metrics"].get(k), digests["trunc"]["metrics"].get(k), k)

    def test_r2_r3_r4_r10_jfr_ms_http500_record_flag_colkey(self):
        """R2/R3/R4/R10: sub-second jfr_gc -From/-To + dtms, HTTP 500 error-count wording,
        mixed/unknown record_request_start_time + KRow + CLI name, ①HTTP row 6 wrapText & height."""
        t0 = 1792800000  # 2026-10-24 00:00:00 UTC
        root = self.out.parent / "r23410"
        perf = root / "front/logs/intra-web/mid/task-r2/perf"
        perf.mkdir(parents=True)
        write_csv(perf / "perf_meta.csv", "category,key,value", [("perf", "utc_offset", "+0000")])
        write_csv(perf / "jfr_gc.csv", "epoch_ms,gc_id,name,cause,pause_ms,heap_before_mb,heap_after_mb", [
            (t0 * 1000 + 100, 1, "G1New", "Alloc", 5, 100, 50),
            (t0 * 1000 + 500, 2, "G1New", "Alloc", 7, 120, 60),
            (t0 * 1000 + 900, 3, "G1New", "Alloc", 9, 140, 70),
        ])
        out_jfr = root / "out_jfr"
        run_report("-InputPath", root, "-OutputPath", out_jfr, "-UseRecordedTime", "-NoItemGuide",
                   "-NoRecommendedMetrics", "-From", "2026-10-24 00:00:00.200", "-To", "2026-10-24 00:00:00.800")
        jfr_book = next(out_jfr.rglob("perf_report_*.xlsx"))
        gc_sh = read_sheets(jfr_book)["②GC（JFR）"]
        self.assertEqual(["2"], self._column(gc_sh, "gc_id"))
        with ZipFile(jfr_book) as zf:
            styles_xml = zf.read("xl/styles.xml").decode("utf-8")
            self.assertIn("yyyy/mm/dd hh:mm:ss.000", styles_xml)

        # R3 / R4 / R10
        sheets_root = self.out.parent / "r3410"
        p2 = sheets_root / "front/logs/intra-web/mid/task-r3/perf"
        p2.mkdir(parents=True)
        write_csv(p2 / "cli_undertow.csv",
                  "epoch,server,listener_type,listener,record_request_start_time,request-count,error-count,processing-time", [
                      (t0, "default-server", "http", "my-http", "true", 100, 0, 1_000_000_000),
                      (t0 + 10, "default-server", "http", "my-http", "true", 200, 5, 3_000_000_000),
                      (t0 + 20, "default-server", "http", "my-http", "false", 250, 5, 3_000_000_000),
                      (t0, "default-server", "http", "unk-http", "", 10, 0, 0),
                      (t0 + 10, "default-server", "http", "unk-http", "", 20, 0, 0),
                  ])
        out2 = sheets_root / "out"
        run_report("-InputPath", sheets_root, "-OutputPath", out2, "-UseRecordedTime", "-NoItemGuide",
                   "-NoRecommendedMetrics")
        b2 = next(out2.rglob("perf_report_*.xlsx"))
        all_sheets = read_sheets(b2)
        all_text = "\n".join(v for sh in all_sheets.values() for v in sh.values())
        self.assertNotIn("500 番台", all_text)
        self.assertIn("HTTP 500", all_text)
        self.assertIn("my-http", all_text)
        self.assertIn("記録状態不明", all_text)
        self.assertIn("20", "\n".join(all_sheets["サマリー"].values()))
        http_sh = all_sheets["①HTTP"]
        self.assertIn("Δ error÷Δ request", http_sh.values())
        with ZipFile(b2) as zf:
            styles_xml = zf.read("xl/styles.xml").decode("utf-8")
            self.assertNotIn('shrinkToFit="1"', styles_xml)
            self.assertIn('wrapText="1"', styles_xml)
            wb = ET.fromstring(zf.read("xl/workbook.xml")).findall(".//m:sheet", NS)
            idx = next(i for i, s in enumerate(wb, 1) if s.get("name") == "①HTTP")
            sxml = ET.fromstring(zf.read(f"xl/worksheets/sheet{idx}.xml"))
            r6 = sxml.find(".//m:sheetData/m:row[@r='6']", NS)
            self.assertIsNotNone(r6)
            self.assertGreater(float(r6.get("ht", "0")), 13.5)

    def test_r5_filtered_jfr_io_and_partial_overall(self):
        """R5: filtered jfr_io socket-read goes to reference note (not scored bottleneck ranking),
        and partial-series overall finding names evaluated/unobserved series."""
        t0 = 1792800000
        sheets = self._single_task("r5", {
            "perf_meta.csv": ("category,key,value", [("perf", "utc_offset", "+0000")]),
            "cpu_sched.csv": ("epoch,cpus,jboss_cpu_cores", [
                (t0, 4, 0.1), (t0 + 10, 4, 0.1), (t0 + 20, 4, 0.1), (t0 + 60, 4, 0.1)]),
            "jfr_io.csv": ("kind,target,count,total_ms,max_ms,bytes", [
                ("socket-read", "db.internal:3306", 500, 180000, 1200, 102400)]),
            "jfr_contention.csv": ("monitor_class,count,total_ms,max_ms", [
                ("com.example.Lock", 200, 90000, 500)]),
        }, "-From", "2026-10-24 00:00:00", "-To", "2026-10-24 00:00:30")
        txt = "\n".join(sheets["サマリー"].values())
        self.assertIn("【参考・記録全体（イベント時刻なし）】", txt)
        self.assertIn("未観測", txt)

    def test_r6_epoch_only_latest_per_service_dir_and_zip(self):
        """R6: epoch-only cpu_sched.csv without perf.start_time picks A-new over Z-old for dir and ZIP."""
        for mode in ("dir", "zip"):
            root = self.out.parent / f"r6_{mode}"
            root.mkdir()
            tasks = [("A-new", 1792900000), ("Z-old", 1792800000)]
            if mode == "dir":
                for name, ep in tasks:
                    d = root / f"front/logs/intra-web/mid/{name}/perf"
                    d.mkdir(parents=True)
                    write_csv(d / "cpu_sched.csv", "epoch,cpus,jboss_cpu_cores", [(ep, 2, 0.4), (ep + 10, 2, 0.4)])
                inp = root
            else:
                inp = root / "bundle.zip"
                with ZipFile(inp, "w") as zf:
                    for name, ep in tasks:
                        zf.writestr(f"front/logs/intra-web/mid/{name}/perf/cpu_sched.csv",
                                    f"epoch,cpus,jboss_cpu_cores\n{ep},2,0.4\n{ep+10},2,0.4\n")
            out = root / "out"
            run_report("-InputPath", inp, "-OutputPath", out, "-LatestPerService", "1",
                       "-UseRecordedTime", "-NoItemGuide", "-NoRecommendedMetrics")
            reports = list(out.rglob("perf_report_*.xlsx"))
            self.assertEqual(1, len(reports), mode)
            self.assertIn("A-new", reports[0].name, mode)

    def test_r7_fargate_sizes_and_pv_and_overflow(self):
        """R7: Fargate table covers 32 vCPU (61440/122880/249856 MiB), enforces PV 1.4.0 for 8+ vCPU, returns null past max."""
        import re
        ps_text = SCRIPT.read_text(encoding="utf-8-sig")
        m = re.search(r"(function Fg-StepMems.*?function FgMemDesc.*?\r?\n\})", ps_text, re.S)
        self.assertIsNotNone(m, "Fg-StepMems..FgMemDesc block not found")
        probe = self.out.parent / "fg_probe.ps1"
        probe.write_text(
            "$ErrorActionPreference = 'Stop'\n"
            + m.group(1) + "\n"
            "$m32 = FgMatch 20 100000 '1.4.0'\n"
            "$out = [ordered]@{\n"
            "  p16 = (FgPick 16 '1.4.0')[0]\n"
            "  p32 = (FgPick 32 '1.4.0')[0]\n"
            "  p33 = (FgPick 33 '1.4.0')\n"
            "  pv13_8 = (FgPick 8 '1.3.0')\n"
            "  m244 = (FgForMem 249856 '1.4.0')[0]\n"
            "  m245 = (FgForMem 249857 '1.4.0')\n"
            "  match32_v = $m32.Vcpu\n"
            "  match32_m = $m32.Mem\n"
            "}\n"
            "$out | ConvertTo-Json -Compress\n",
            encoding="utf-8-sig")
        res = subprocess.run([SHELL, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(probe)],
                             stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        self.assertEqual(0, res.returncode, res.stderr)
        data = json.loads(res.stdout.strip())
        self.assertEqual(16, data["p16"])
        self.assertEqual(32, data["p32"])
        self.assertIsNone(data["p33"])
        self.assertIsNone(data["pv13_8"])
        self.assertEqual(32, data["m244"])
        self.assertIsNone(data["m245"])
        self.assertEqual(32, data["match32_v"])
        self.assertEqual(122880, data["match32_m"])

    def test_r9_a1_a2_share_source_and_item_guide_complete(self):
        """R9/A1/A2: cgroup-quota share_source suppresses ECS container-cpu suggestion in both task and summary,
        and runtime Item Guide has 0 missing descriptions for new cpu_env/jfr_gc columns."""
        t0 = 1792800000
        root = self.out.parent / "r9a1a2"
        perf = root / "front/logs/intra-web/mid/task-cg/perf"
        perf.mkdir(parents=True)
        write_csv(perf / "cpu_env.csv", "timestamp,epoch,pid,category,key,value,note", [
            ("2026-10-24 00:00:00", t0, 100, "cgroup", "quota_cpus", "2.0", ""),
            ("2026-10-24 00:00:00", t0, 100, "jvm", "effective_cpus", "4", ""),
            ("2026-10-24 00:00:00", t0, 100, "judgement", "result", "要", ""),
            ("2026-10-24 00:00:00", t0, 100, "judgement", "recommended", "2", ""),
            ("2026-10-24 00:00:00", t0, 100, "judgement", "share", "2", ""),
            ("2026-10-24 00:00:00", t0, 100, "judgement", "share_source", "cgroup-quota", ""),
        ])
        write_csv(perf / "cpu_sched.csv", "epoch,cpus,jboss_cpu_cores", [(t0, 4, 1.8), (t0 + 10, 4, 1.9)])
        write_csv(perf / "jfr_gc.csv", "epoch_ms,gc_id,name,cause,pause_ms,heap_before_mb,heap_after_mb,jvm_start_ms", [
            (t0 * 1000, 1, "G1New", "Alloc", 5, 100, 50, (t0 - 10) * 1000),
        ])
        out = root / "out"
        stdout = run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoRecommendedMetrics")
        self.assertNotIn("説明が未登録", stdout)
        task_txt = "\n".join(read_sheets(next(out.rglob("perf_report_*.xlsx")))["サマリー"].values())
        self.assertNotIn("コンテナ定義に cpu を指定", task_txt)
        sum_books = list(out.rglob("perf_summary_*.xlsx"))
        if sum_books:
            sum_txt = "\n".join(v for sh in read_sheets(sum_books[0]).values() for v in sh.values())
            self.assertNotIn("コンテナ定義に cpu を明示指定", sum_txt)
        guide_book = next(out.rglob("*item_guide*.xlsx"))
        guide_txt = "\n".join(v for sh in read_sheets(guide_book).values() for v in sh.values())
        self.assertIn("share_source", guide_txt)
        self.assertIn("jvm_start_ms", guide_txt)

    def test_r11_datasource_used_and_flat_prior_maxused(self):
        """R11: InUseCount>0 counts as Used; flat carried-over MaxUsedCount neither expands nor shrinks (>=30%)."""
        t0 = 1792800000
        hdr = "epoch,ds_name,ds_type,InUseCount,ActiveCount,AvailableCount,MaxUsedCount,max_pool_size,WaitCount"
        sheets = self._single_task("r11", {
            "cli_datasource.csv": (hdr, [
                # Flat carried-over MaxUsedCount=18 on pool=20, InUse=1, Active=0 -> Used, no expand, withhold shrink
                (t0, "FlatDS", "ds", 1, 0, 19, 18, 20, 0),
                (t0 + 10, "FlatDS", "ds", 1, 0, 19, 18, 20, 0),
                (t0 + 20, "FlatDS", "ds", 1, 0, 19, 18, 20, 0),
                # In-period MaxUsedCount jump 5 -> 19
                (t0, "GrowDS", "ds", 2, 2, 18, 5, 20, 0),
                (t0 + 10, "GrowDS", "ds", 4, 4, 16, 19, 20, 0),
            ])
        })
        txt = "\n".join(sheets["サマリー"].values())
        self.assertIn("縮小推奨は控えています", txt)
        self.assertIn("期間内に更新された累計最大 (MaxUsedCount) 19", txt)

    def test_p2_large_nested_zip_spills_to_disk_and_cleans_up(self):
        """P2: nested ZIP > 8 MiB is processed via temp FileStream spill without leaking temp files."""
        import zipfile
        root = self.out.parent / "p2"
        root.mkdir()
        inner = root / "inner.zip"
        with ZipFile(inner, "w", compression=zipfile.ZIP_STORED) as zf:
            zf.writestr("front/logs/intra-web/mid/task-p2/perf/cpu_sched.csv",
                        "epoch,cpus,jboss_cpu_cores\n1792800000,2,0.5\n1792800010,2,0.6\n")
            zf.writestr("padding.bin", b"\x00" * (9 * 1024 * 1024))
        outer = root / "outer.zip"
        with ZipFile(outer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.write(inner, "nested/inner.zip")
        inner.unlink()
        tmp_dir = Path(tempfile.gettempdir())
        before = set(tmp_dir.glob("perf_nzip_*"))
        out = root / "out"
        run_report("-InputPath", outer, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoRecommendedMetrics")
        after = set(tmp_dir.glob("perf_nzip_*"))
        self.assertEqual(1, len(list(out.rglob("perf_report_*.xlsx"))))
        self.assertEqual(before, after)

    def test_cpu_charts_task_edge_cases_and_summary(self):
        """New CPU charts cover ungraphed task-level CPU metrics, conditional PSI/throttling,
        hot-method ranking, CPU judgement bars, and all 10 summary CPU metrics + composite bars."""
        import re
        cns = {
            "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
            "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        }

        def parse_charts(xlsx_path):
            out_charts = []
            with ZipFile(xlsx_path) as zf:
                names = sorted(
                    [n for n in zf.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)],
                    key=lambda x: int(re.search(r"\d+", x).group()),
                )
                for n in names:
                    root = ET.fromstring(zf.read(n))
                    title = "".join(t.text or "" for t in root.findall("./c:chart/c:title//a:t", cns))
                    bdir_el = root.find(".//c:barDir", cns)
                    series = [
                        "".join(t.text or "" for t in s.findall("./c:tx//c:v", cns))
                        for s in root.findall(".//c:ser", cns)
                    ]
                    out_charts.append((title, bdir_el.attrib["val"] if bdir_el is not None else "scatter", series, root))
            return out_charts

        # 1. Full fixture: verify new CPU charts, horizontal bar axis rules, blank startup jcr, and item guide.
        fixture = SCRIPT.parents[1] / "test/fixtures/perf_sample"
        full_out = self.out.parent / "cpu_charts_full"
        stdout = run_report("-InputPath", fixture, "-OutputPath", full_out, "-UseRecordedTime")
        self.assertNotIn("説明の無い項目", stdout)
        full_book = next(full_out.rglob("perf_report_*.xlsx"))
        full_sheets = read_sheets(full_book)
        self.assertEqual(29, len(full_sheets))
        by_title = {t: (k, s, r) for t, k, s, r in parse_charts(full_book)}
        for expected_title in (
            "ロードアベレージ・CPU 数（JVM）",
            "JVM の CPU（%、全 CPU）",
            "CPU を使ったメソッド上位（割合 %、記録全体）",
            "ロードアベレージ・実行中のタスク",
            "CPU の内訳（%、全 CPU）",
            "上位スレッドの CPU（%、1 コア = 100）",
            "JBoss の CPU（コア、補助用途別）",
            "JBoss の CPU 使用率（%、対取り分）",
            "VM の CPU 内訳（%、全 CPU）",
            "CPU の nice・割り込み（%、全 CPU）",
            "実行可能なスレッドと CPU 数",
            "ロードアベレージ（1 分、CPU スケジューリング）",
            "コンテキストスイッチ（毎秒、CPU スケジューリング）",
            "CPU 数の比較（取り分・推奨値・JVM・OS）",
            "CPU 使用量の実測サマリー（コア）",
        ):
            self.assertIn(expected_title, by_title, expected_title)
        self.assertIn("JVM 合計", by_title["JVM の CPU（%、全 CPU）"][1])
        self.assertIn("15 分", by_title["ロードアベレージ・実行中のタスク"][1])
        self.assertIn("id", by_title["CPU の内訳（%、全 CPU）"][1])
        self.assertIn("I/O 待ち（全体）", by_title["実行可能なスレッドと CPU 数"][1])
        self.assertEqual(["最大", "95% 値", "平均", "最小"], by_title["CPU 使用量の実測サマリー（コア）"][1])
        # Horizontal bar chart axis crossing must anchor bars at 0 on the left with #1 at top.
        hot_kind, _, hot_root = by_title["CPU を使ったメソッド上位（割合 %、記録全体）"]
        self.assertEqual("bar", hot_kind)
        self.assertEqual("maxMin", hot_root.find(".//c:catAx/c:scaling/c:orientation", cns).attrib["val"])
        self.assertEqual("autoZero", hot_root.find(".//c:catAx/c:crosses", cns).attrib["val"])
        self.assertEqual("ctr", hot_root.find(".//c:catAx/c:lblAlgn", cns).attrib["val"])
        self.assertEqual("max", hot_root.find(".//c:valAx/c:crosses", cns).attrib["val"])
        # Row 7 of cpu_sched has blank jboss_cpu_cores (startup interval) -> derived jcr must stay blank.
        cpu_sh = full_sheets["③CPUスケジューリング"]
        jcr_col = next(re.fullmatch(r"([A-Z]+)6", k)[1] for k, v in cpu_sh.items()
                       if re.fullmatch(r"[A-Z]+6", k) and v == "jboss_cpu_cores÷取り分×100")
        self.assertEqual("", cpu_sh.get(jcr_col + "7", ""))
        self.assertAlmostEqual(148.0, float(cpu_sh[jcr_col + "8"]), places=1)
        self.assertAlmostEqual(292.2, float(cpu_sh[jcr_col + "9"]), places=1)
        # Item guide has zero missing explanations.
        guide_sheets = read_sheets(next(full_out.rglob("perf_item_guide_*.xlsx")))
        guide_all = "\n".join(v for sh in guide_sheets.values() for v in sh.values())
        self.assertNotIn("この項目の説明はまだありません", guide_all)

        # 2. Conditional CPU charts + negative load guard + samples-only hot methods + non-overlapping top_threads.
        t0 = 1792800000
        edge_root = self.out.parent / "cpu_charts_edge"
        edge_perf = edge_root / "front/logs/intra-web/mid/edge1/perf"
        edge_perf.mkdir(parents=True)
        write_csv(edge_perf / "cli_jvm.csv", "epoch,available_processors,system_load_average", [
            (t0, 2, -1.0), (t0 + 10, 2, -1.0),
        ])
        write_csv(edge_perf / "jfr_stats.csv", "epoch,jvm_user_pct,jvm_system_pct,throttled_slices,throttled_ms", [
            (t0, 10.0, 2.0, 0, 0.0), (t0 + 10, 20.0, 4.0, 3, 45.0),
        ])
        write_csv(edge_perf / "jfr_hot_methods.csv", "rank,method,samples", [
            (1, "com.example.App.work", 40), (2, "com.example.App.parse", 12),
        ])
        write_csv(edge_perf / "cpu_sched.csv",
                  "epoch,cpus,jboss_cpu_cores,psi_some_avg10,psi_full_avg10,psi_some_ms,cfs_periods,cfs_throttled,cfs_throttled_ms", [
            (t0, 2, 0.8, 12.5, 2.5, 120.0, 100, 4, 50.0),
            (t0 + 10, 2, 1.1, 18.0, 4.0, 210.0, 100, 8, 95.0),
        ])
        write_csv(edge_perf / "os_top_summary.csv", "epoch,cpu_us,cpu_sy,cpu_id", [
            (t0, 30.0, 5.0, 65.0), (t0 + 10, 40.0, 6.0, 54.0),
        ])
        # Non-overlapping epoch in os_top_threads -> must not inject all-blank t1/tsum columns.
        write_csv(edge_perf / "os_top_threads.csv", "epoch,rank,tid,thread,cpu_pct", [
            (t0 + 5, 1, 101, "worker-1", 55.0),
        ])
        edge_out = self.out.parent / "cpu_charts_edge_out"
        edge_stdout = run_report("-InputPath", edge_root, "-OutputPath", edge_out, "-UseRecordedTime",
                                 "-From", "2026-10-24 00:00:00", "-To", "2026-10-24 00:01:00")
        self.assertNotIn("説明の無い項目", edge_stdout)
        edge_book = next(edge_out.rglob("perf_report_*.xlsx"))
        edge_charts = {t: (k, s, r) for t, k, s, r in parse_charts(edge_book)}
        self.assertEqual(["CPU 数（JVM）"], edge_charts["ロードアベレージ・CPU 数（JVM）"][1])
        self.assertIn("CPU スロットリング（JFR、区間）", edge_charts)
        self.assertIn("CPU を使ったメソッド上位（サンプル数、記録全体）", edge_charts)
        self.assertIn("PSI full avg10 (%)", edge_charts["CPU の待ち（PSI）・スロットリング"][1])
        self.assertIn("CPU の待ち時間（PSI、区間 ms）", edge_charts)
        self.assertIn("CPU スロットリング周期（区間）", edge_charts)
        self.assertNotIn("上位スレッドの CPU（%、1 コア = 100）", edge_charts)
        edge_sheets = read_sheets(edge_book)
        self.assertNotIn("os_top_threads max(cpu_pct)", edge_sheets["③top概要"].values())
        chart_sheet_txt = "\n".join(edge_sheets["グラフ"].values())
        self.assertIn("-From / -To の期間指定は反映されません", chart_sheet_txt)

        # 3. Comparison summary: all populated CPU metrics graphed for both service and task + composite CPU charts.
        cmp_root = self.out.parent / "cpu_charts_cmp"
        for svc, tid, core, gc_c, psi_v, st_v in (
            ("intra-web", "t1", 0.6, 0.1, 5.0, 1.0),
            ("intra-web", "t2", 1.2, 0.2, 12.0, 2.0),
            ("sf-api", "t3", 0.4, 0.05, 3.0, 0.5),
        ):
            pd = cmp_root / f"front/logs/{svc}/mid/{tid}/perf"
            pd.mkdir(parents=True)
            write_csv(pd / "perf_meta.csv", "category,key,value", [
                ("ecs", "container.Limits.CPU", "1024"),
            ])
            write_csv(pd / "cli_undertow.csv", "epoch,server,listener_type,listener,request-count,error-count", [
                (t0, "default-server", "http", "default", 0, 0),
                (t0 + 10, "default-server", "http", "default", 200, 0),
            ])
            write_csv(pd / "cpu_sched.csv",
                      "epoch,cpus,jboss_cpu_cores,gc_cpu_cores,psi_some_avg10,cpu_steal_pct", [
                (t0, 2, core, gc_c, psi_v, st_v),
                (t0 + 10, 2, core * 1.1, gc_c, psi_v, st_v),
            ])
        cmp_out = self.out.parent / "cpu_charts_cmp_out"
        run_report("-InputPath", cmp_root, "-OutputPath", cmp_out, "-UseRecordedTime", "-NoItemGuide")
        sum_book = next(cmp_out.rglob("perf_summary_*.xlsx"))
        sum_charts = parse_charts(sum_book)
        self.assertTrue(all(k == "col" for _, k, _, _ in sum_charts))
        title_counts = {}
        for t, _, _, _ in sum_charts:
            title_counts[t] = title_counts.get(t, 0) + 1
        self.assertEqual(1, title_counts.get("CPU 比較（中央値：使用量 95% 値・取り分・推奨コア数）", 0))
        self.assertEqual(1, title_counts.get("CPU 比較（使用量 95% 値・取り分・推奨コア数）", 0))
        for metric_label in (
            "JBoss の CPU 使用量（平均）",
            "JBoss の CPU 使用量（95% 値）",
            "JBoss の CPU 使用量（最大）",
            "CPU の取り分",
            "CPU 使用率（負荷中の 95% 値 ÷ 取り分）",
            "うち GC の CPU（平均）",
            "1 リクエストあたりの CPU",
            "CPU の待ち（PSI some avg10、95% 値）",
            "CPU の steal（95% 値）",
            "推奨コア数",
        ):
            self.assertEqual(2, title_counts.get(metric_label, 0), metric_label)

    def test_394_stats_off_pool_is_not_unused(self):
        """3.9.4: a data source whose pool statistics stay disabled (every counter 0) is "cannot judge", not "unused":
        no 0 is shown as a measured value, the statistics are asked for, and the comparison summary does not count
        it as a pool without waits."""
        root = self.out.parent / "statsoff"
        t0 = 1792800000
        hdr = "epoch,ds_type,ds_name,statistics_enabled,max_pool_size,InUseCount,ActiveCount,AvailableCount,WaitCount,BlockingFailureCount,TotalBlockingTime,TotalUsageTime"
        for task in ("task-off1", "task-off2"):
            perf = root / f"front/logs/intra-web/mid/{task}/perf"
            perf.mkdir(parents=True)
            write_csv(perf / "cli_datasource.csv", hdr,
                      [(t0 + 10 * i, "ds", "OffDS", "false", 10, 0, 0, 0, 0, 0, 0, 0) for i in range(4)])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide")
        book = next(out.glob("05_イントラWEBコンテナ-フロント/perf_report_*task-off1.xlsx"))
        text = "\n".join(read_sheets(book)["サマリー"].values())
        self.assertNotIn("使われなかったデータソース", text)
        self.assertIn("詳細分析: DB 接続プール「OffDS」", text)
        self.assertIn("判断できません (統計が無効)", text)
        self.assertIn("不明 (統計が無効)", text)
        self.assertIn("OffDS (統計無効)", text)
        self.assertNotIn("同時使用 最大 0 / 10", text)
        self.assertIn("プールの統計（「OffDS」の statistics-enabled=true）", text)
        self.assertIn("/subsystem=datasources/data-source=OffDS/statistics=pool:write-attribute(name=statistics-enabled,value=true)", text)
        with ZipFile(book) as archive:
            metrics = json.loads(ET.fromstring(archive.read("customXml/item1.xml")).text)["metrics"]
        for key in ("dbwait", "dbfail", "dbus", "dbin"):
            self.assertNotIn(key, metrics)
        summary = "\n".join(read_sheets(next(out.glob("01_全体サマリーレポート/perf_summary_*.xlsx")))["サマリー"].values())
        self.assertIn("OffDS: プールの統計が無効 (2/2 タスク", summary)
        self.assertIn("2/2 タスクでプール統計が無効", summary)
        self.assertNotIn("OffDS: 最大 0/10", summary)

    def test_394_jstat_concurrent_pauses_weighted_young_pause_and_uptime_rate(self):
        """3.9.4: jstat CGC counts the Remark / Cleanup pauses (2 per G1 concurrent cycle), not the cycles; the Young GC
        average pause is the period total ÷ count (not the mean of the interval averages); the interval GC and safepoint
        ratios divide by the JVM uptime between the samples (the epoch is the second the collector read the line)."""
        t = 1792800000
        hdr = "epoch,uptime_s,YGC,YGCT,FGC,FGCT,CGC,CGCT,GCT,SPT,EU,EC,S0U,S1U,S0C,S1C,OU,OC"
        rows = [
            (t, 100.0, 0, 0.000, 0, 0.0, 0, 0.000, 0.000, 0.000, 1024, 4096, 0, 0, 0, 1024, 20480, 40960),
            (t + 10, 109.0, 10, 0.050, 0, 0.0, 2, 0.004, 0.054, 0.060, 1024, 4096, 0, 0, 0, 1024, 20480, 40960),
            (t + 20, 118.0, 11, 0.100, 0, 0.0, 2, 0.004, 0.104, 0.120, 1024, 4096, 0, 0, 0, 1024, 20480, 40960),
            (t + 30, 127.0, 11, 0.100, 0, 0.0, 4, 0.010, 0.110, 0.130, 1024, 4096, 0, 0, 0, 1024, 20480, 40960),
        ]
        sheets = self._single_task("jstat394", {
            "jvm_jstat_gc.csv": (hdr, rows),
            "cli_jvm.csv": ("epoch,heap_used,heap_committed,heap_max", [(t + 10 * i, 30 * 1048576, 64 * 1048576, 256 * 1048576) for i in range(4)]),
        })
        js = sheets["②ヒープ・GC（jstat）"]
        # 0.054 / 9.0 s, 0.050 / 9.0 s, 0.006 / 9.0 s (with the epoch it would be 0.0054, 0.005, 0.0006)
        self.assertEqual(["", "0.006", "0.0056", "0.0007"], self._column(js, "Δ GCT÷Δ uptime_s"))
        self.assertEqual(["", "0.0067", "0.0067", "0.0011"], self._column(js, "Δ SPT÷Δ uptime_s"))
        self.assertIn("並行して動く時間は含みません", js["A2"])
        text = "\n".join(sheets["サマリー"].values())
        # 100 ms / 11 GCs = 9.1 ms (the mean of the interval averages 5.0 and 50.0 would be 27.5 ms)
        self.assertIn("平均停止 9.1 ms (区間ごとの平均の最大 50.0 ms)", text)
        self.assertNotIn("27.5", text)
        self.assertIn("Concurrent GC の停止 (G1 の並行マーキングの Remark・Cleanup) 4 回", text)
        self.assertNotIn("並行マーキング (Concurrent)", text)
        charts = "\n".join(sheets["グラフ"].values())
        self.assertIn("Young GC 1 回の平均停止は 9.1 ms", charts)
        self.assertIn("Concurrent GC の停止 (G1 の並行マーキングの Remark・Cleanup。1 回の並行マーキングで 2 回) は 4 回", charts)
        self.assertIn("期間全体の停止率は 0.5%", charts)  # 130 ms / 27 s

    def test_394_jfr_live_data_needs_an_old_collection(self):
        """3.9.4: with JFR only, the GC-after heap is the live data only when an old collection (G1Old / Full GC)
        happened; with Young GCs only it is an upper bound, as with jstat."""
        t = 1792800000000
        hdr = "epoch_ms,gc_id,name,cause,sum_of_pauses_ms,longest_pause_ms,duration_ms,heap_before_mb,heap_after_mb,heap_committed_mb"
        afters = [20, 25, 30, 35, 40, 45, 50, 55, 60]
        young = [(t + 2000 * i, i + 1, "G1New", "G1 Evacuation Pause", 3.0, 3.0, 3.0, a + 30, a, 128) for i, a in enumerate(afters)]
        jvm = ("epoch,heap_used,heap_committed,heap_max", [(1792800000 + 5 * i, 40 * 1048576, 128 * 1048576, 256 * 1048576) for i in range(5)])
        only_young = "\n".join(self._single_task("jfr394young", {"jfr_gc.csv": (hdr, young), "cli_jvm.csv": jvm})["サマリー"].values())
        self.assertIn("60 MB 以下 (23% 以下)", only_young)
        self.assertIn("GC 直後のヒープの最大値を上限として扱いました", only_young)
        mixed = young[:2] + [(t + 2000 + 500, 90, "G1Old", "G1 Evacuation Pause", 4.0, 3.9, 40.0, 60, 32, 128)] + young[2:]
        with_old = "\n".join(self._single_task("jfr394old", {"jfr_gc.csv": (hdr, mixed), "cli_jvm.csv": jvm})["サマリー"].values())
        self.assertIn("約 50 MB (最大ヒープの 20%)", with_old)
        self.assertIn("期間中に Old の回収 (並行マーキング 1 回 (JFR)) あり", with_old)
        self.assertNotIn("上限として扱いました", with_old)

    def test_396_alloc_rate_skips_concurrent_cycle_overlapping_next_gc(self):
        """3.9.6: a concurrent GC (G1Old) records the heap before at its start and the heap after at its end. When a
        Young GC starts before it ends, chaining 'heap before - previous heap after' in start order mixes up the order
        (here +40 MB counted). Such cycles are left out; one that ends before the next GC is kept (its heap after has
        the regions freed by Cleanup, here 60 MB)."""
        t = 1792800000000
        jvm = ("epoch,heap_used,heap_committed,heap_max", [(1792800000 + 5 * i, 40 * 1048576, 256 * 1048576, 256 * 1048576) for i in range(11)])
        # epoch_ms offset, name, sum_of_pauses_ms, duration_ms, heap before, heap after (MB)
        events = [(0, "G1New", 10, 10, 200, 100), (10000, "G1New", 10, 10, 250, 100),
                  (10010, "G1Old", 5, 15000, 100, 60),  # ends at +25010, after the Young GC at +20000
                  (20000, "G1New", 10, 10, 250, 100), (30000, "G1New", 10, 10, 250, 100), (40000, "G1New", 10, 10, 250, 100),
                  (40010, "G1Old", 5, 2000, 100, 40),  # ends at +42010, before the next GC
                  (50000, "G1New", 10, 10, 190, 100)]
        hdr = "epoch_ms,gc_id,name,cause,sum_of_pauses_ms,longest_pause_ms,duration_ms,heap_before_mb,heap_after_mb,heap_committed_mb"
        rows = [(t + off, i + 1, nm, "G1 Evacuation Pause", sp, sp, du, b, a, 256) for i, (off, nm, sp, du, b, a) in enumerate(events)]
        text = "\n".join(self._single_task("alloc396", {"jfr_gc.csv": (hdr, rows), "cli_jvm.csv": jvm})["サマリー"].values())
        # 150 + 150 (the Young GC after the overlapping cycle, from the previous Young GC) + 150 + 150 + 0 + 150 = 750 MB over 50 s
        self.assertIn("合計 750 MB ÷ 50 秒", text)
        self.assertIn("約 15 MB/秒", text)
        self.assertIn("GC 7 回", text)
        self.assertIn("GC 1 回は除いています", text)
        self.assertAlmostEqual(15.0, self._task_digest("alloc396")["metrics"]["alloc"])
        # Without duration_ms / sum_of_pauses_ms the end of a G1Old is unknown, so both are left out:
        # 150 + 150 + 150 + 150 + (190 - 100) = 690 MB over 50 s
        hdr2 = "epoch_ms,gc_id,name,cause,heap_before_mb,heap_after_mb"
        rows2 = [(t + off, i + 1, nm, "G1 Evacuation Pause", b, a) for i, (off, nm, sp, du, b, a) in enumerate(events)]
        text2 = "\n".join(self._single_task("alloc396b", {"jfr_gc.csv": (hdr2, rows2), "cli_jvm.csv": jvm})["サマリー"].values())
        self.assertIn("合計 690 MB ÷ 50 秒", text2)
        self.assertIn("GC 6 回", text2)
        self.assertIn("GC 2 回は除いています", text2)

    def test_396_cpu_vs_share_uses_unrounded_share(self):
        """3.9.6: the share column keeps 3 decimals (1 vCPU / 3 JVM containers = 0.333), but the usage-vs-share
        column divides by the unrounded share: 0.25 / (1/3) = 75.00%, not 0.25 / 0.333 = 75.08%."""
        t = 1792800000
        env = ("timestamp,epoch,pid,category,key,value,note", [
            ("2026-10-24 00:00:00", t, 100, cat, key, val, "")
            for cat, key, val in [("ecs", "task_cpu_vcpu", "1"), ("ecs", "jvm_containers", "3"),
                                  ("judgement", "share_vcpu", "0.3333333333"), ("judgement", "share_source", "task-split"),
                                  ("judgement", "jvm_cpus", "2")]])
        sched = ("epoch,cpus,jboss_cpu_cores", [(t + 10 * i, 2, 0.25) for i in range(6)])
        sheets = self._single_task("share396", {"cpu_env.csv": env, "cpu_sched.csv": sched})
        jcr = [v for v in self._column(sheets["③CPUスケジューリング"], "jboss_cpu_cores÷取り分×100") if v != ""]
        self.assertEqual(6, len(jcr))
        for v in jcr:
            self.assertAlmostEqual(75.0, float(v), places=6)

    def test_396_latest_per_service_epoch_fallback_in_recorded_time(self):
        """3.9.6: a task whose cpu_sched.csv has no timestamp (perf_meta.csv has the start time) is ordered for
        -LatestPerService by its last epoch in the recorded time (UTC+09:00), like the timestamp of the other task.
        As UTC it would look 9 hours older and lose to the task that really ended 2 hours earlier."""
        import calendar
        root = self.out.parent / "latest396"
        e_a = calendar.timegm((2026, 10, 24, 1, 0, 0))  # 10:00:00 at UTC+09:00
        e_b = e_a + 7200  # 12:00:00 at UTC+09:00
        a = root / "front/logs/intra-web/mid/task-a/perf"
        b = root / "front/logs/intra-web/mid/task-b/perf"
        for d, lid in ((a, "task-a"), (b, "task-b")):
            d.mkdir(parents=True)
            write_csv(d / "perf_meta.csv", "category,key,value",
                      [("perf", "utc_offset", "+0900"), ("container", "log_id", lid)] +
                      ([("perf", "start_time", "2026-10-24 11:00:00")] if lid == "task-b" else []))
        write_csv(a / "cpu_sched.csv", "timestamp,epoch,cpus,jboss_cpu_cores",
                  [("2026-10-24 09:59:50", e_a - 10, 2, 0.4), ("2026-10-24 10:00:00", e_a, 2, 0.4)])
        write_csv(b / "cpu_sched.csv", "epoch,cpus,jboss_cpu_cores", [(e_b - 10, 2, 0.4), (e_b, 2, 0.4)])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-LatestPerService", "1", "-NoItemGuide", "-NoRecommendedMetrics")
        reports = list(out.rglob("perf_report_*.xlsx"))
        self.assertEqual(1, len(reports))
        self.assertIn("task-b", reports[0].name)


    # ---- 3.10.0: 構成の前提 (評価項目・概要の記載に使う ECS・JVM・ALB・DB の構成) ----
    def _premise_task(self, name, comp, svc, files, *args, task=None):
        """Write {file name: (header, rows)} as one task of the given container / ECS service and return (sheets, digest)."""
        root = self.out.parent / name
        perf = root / f"{comp}/logs/{svc}/mid/{task or 'task-' + name}/perf"
        perf.mkdir(parents=True)
        for file_name, (header, rows) in files.items():
            write_csv(perf / file_name, header, rows)
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", *args)
        book = next(out.rglob("perf_report_*.xlsx"))
        with ZipFile(book) as zf:
            digest = json.loads(ET.fromstring(zf.read("customXml/item1.xml")).text)
        return read_sheets(book), digest

    @staticmethod
    def _premise_rows(summary):
        """Rows of the summary section 構成の前提とメトリクスの照合: {item: (premise, metric, used)}."""
        head = next(ref for ref, text in summary.items() if text.startswith("■ 構成の前提とメトリクスの照合"))
        row = int(head[1:]) + 3  # title, note, header
        rows = {}
        while summary.get(f"A{row}", "") not in ("", ) and not summary[f"A{row}"].startswith("■"):
            rows[summary[f"A{row}"]] = (summary.get(f"B{row}", ""), summary.get(f"C{row}", ""), summary.get(f"H{row}", ""))
            row += 1
        return rows

    @staticmethod
    def _premise_minimal_files(t0=1792800000, heap_used_mb=1500, committed_mb=5460, heap_max_mb=None, extra_ds=None):
        mb = 1048576
        secs = list(range(0, 660, 10))
        jvm_h = "epoch,cli_ok,heap_used,heap_committed,live_threads" + (",heap_max" if heap_max_mb else "")
        files = {
            "cpu_sched.csv": ("epoch,jboss_cpu_cores", [(t0 + s, 2.4 if s % 30 == 0 else 2.0) for s in secs]),
            "cli_jvm.csv": (jvm_h, [(t0 + s, 1, heap_used_mb * mb, committed_mb * mb, 180) + ((heap_max_mb * mb,) if heap_max_mb else ()) for s in secs]),
            "cli_datasource.csv": ("epoch,ds_name,ds_type,InUseCount,max_pool_size,WaitCount,idle_timeout_minutes,background_validation,validate_on_match",
                                   [(t0 + s, ds, "normal", 5 + (s % 3), 30, 0, 30, "false", "true") for s in secs for ds in ("AppDS", "InfraDS")]),
            "cli_undertow.csv": ("epoch,server,listener_type,listener,request-count", [(t0 + s, "default-server", "http", "default", s * 100) for s in secs]),
        }
        return files

    def test_3100_premise_fills_values_missing_from_metrics(self):
        """3.10.0: an intra-api back task without ECS metadata and max heap is evaluated with the premise
        (task 8 vCPU / 20,480 MiB, container 3.711 vCPU = 3,800 units / 8,192 MiB, -Xms5460m -Xmx5460m, the front container
        as the other container), and the summary shows which values came from the premise."""
        sheets, digest = self._premise_task("premise-fill", "back", "intra-api", self._premise_minimal_files())
        summary = sheets["サマリー"]
        text = "\n".join(summary.values())
        rows = self._premise_rows(summary)
        for item in ("タスクの cpu", "タスクの memory", "このコンテナ (バック) の cpu", "このコンテナ (バック) の memory",
                     "ほかのコンテナ", "最大ヒープ (-Xmx)", "初期ヒープ (-Xms)", "ヒープの指定方法", "負荷分散", "DB の接続先", "DB"):
            self.assertEqual("構成の前提", rows[item][2], item)
        self.assertEqual("8 vCPU (8,192 ユニット)", rows["タスクの cpu"][0])
        self.assertEqual("3.711 vCPU (3,800 ユニット)", rows["このコンテナ (バック) の cpu"][0])
        self.assertEqual("ヒープの確保量 (committed) の最小 5,460 MB (推定)", rows["初期ヒープ (-Xms)"][1])
        self.assertEqual("データソース: AppDS・InfraDS (cli_datasource.csv)", rows["DB の接続先"][1])
        cpu, heap = digest["ana"]["Cpu"], digest["ana"]["Heap"]
        self.assertAlmostEqual(3800 / 1024, digest["metrics"]["share"])
        self.assertTrue(cpu["SharePre"])
        self.assertEqual(8, cpu["TaskCpu"])
        self.assertEqual(3800, cpu["OthersUnits"])
        self.assertEqual(5460, digest["metrics"]["xmx"])
        self.assertEqual(5460, heap["Xms"])
        self.assertEqual(8192, heap["MemLim"])
        self.assertIs(False, heap["XmxErg"])
        self.assertEqual("premise", heap["XmxSrc"])
        self.assertEqual("", digest["eval"]["prediff"])
        self.assertIn("このコンテナの cpu (取り分)", digest["eval"]["preused"])
        self.assertTrue(digest["premise"]["Enabled"])
        # CPU: 95% value 2.40 cores / 3.71 vCPU = 65% -> 適正; the task size uses the front container (3,800 units) as the other container
        self.assertEqual("適正", digest["eval"]["cpuv"])
        self.assertIn("取り分 = コンテナ定義の cpu 3,800 ユニット (構成の前提の 3.711 vCPU。", text)
        self.assertIn("ほかのコンテナ (構成の前提: フロント 3.711 vCPU / 8,192 MiB) の cpu 3,800 ユニットと合わせて 7.42 vCPU", text)
        self.assertIn("最大ヒープ 5,460 MB (構成の前提の -Xmx5460m。メトリクスに最大ヒープがありません)", text)
        self.assertIn("コンテナのメモリ 8,192 MiB (コンテナ定義の memory (構成の前提。", text)
        # overview row and the RDS Proxy / Aurora wording in the DB pool analysis
        self.assertIn("・ECS: intra-api（イントラAPI） サービスのバックコンテナ。タスク 8 vCPU (8,192 ユニット) / 20,480 MiB (20 GiB)", text)
        self.assertIn("・DB: RDS Proxy (アプリ DB・インフラ DB とも同じエンドポイント) → Aurora Serverless v2 (MySQL 8.4.7 互換)", text)
        self.assertIn("接続先は RDS Proxy のエンドポイント (アプリ DB・インフラ DB 共通) → Aurora Serverless v2 (MySQL 8.4.7 互換) のライター (AZ3) です (構成の前提)。", text)
        self.assertIn("IdleClientTimeout (既定 1,800 秒 = 30 分)", text)
        self.assertNotIn("途中のプロキシ", text)
        # the jstat sheet is absent, but the CPU sheet draws the share line from the premise
        self.assertIn("取り分 (vCPU)", "\n".join(sheets["③CPUスケジューリング"].values()))

    def test_3100_metrics_take_priority_over_premise(self):
        """3.10.0: the bundled sample (intra-web front, task 1 vCPU / 4,096 MiB, container 512 units / 2,048 MiB, max heap 512 MB)
        keeps its metric values; every value that differs from the premise is marked and listed in the overview."""
        root = self.out.parent / "premise-metrics"
        shutil.copytree(Path(__file__).resolve().parents[1] / "fixtures" / "perf_sample", root / "perf")
        out = root / "out"
        run_report("-InputPath", root / "perf", "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide")
        book = next(out.rglob("perf_report_*.xlsx"))
        summary = read_sheets(book)["サマリー"]
        with ZipFile(book) as zf:
            digest = json.loads(ET.fromstring(zf.read("customXml/item1.xml")).text)
        rows = self._premise_rows(summary)
        diff = "メトリクス（前提と異なる）"
        for item in ("タスクの cpu", "タスクの memory", "このコンテナ (フロント) の cpu", "このコンテナ (フロント) の memory", "最大ヒープ (-Xmx)", "初期ヒープ (-Xms)"):
            self.assertEqual(diff, rows[item][2], item)
        self.assertEqual("1 vCPU (cpu_env.csv)", rows["タスクの cpu"][1])
        self.assertEqual("メトリクス", rows["ほかのコンテナ"][2])
        self.assertAlmostEqual(0.5, digest["metrics"]["share"])
        self.assertEqual(512, digest["metrics"]["xmx"])
        self.assertFalse(digest["ana"]["Cpu"]["SharePre"])
        self.assertIn("タスクの cpu (前提 4 / メトリクス 1 vCPU)", digest["eval"]["prediff"])
        self.assertEqual("", digest["eval"]["preused"])
        text = "\n".join(summary.values())
        self.assertIn("・前提と違う値: タスクの cpu (前提 4 / メトリクス 1 vCPU)", text)
        self.assertIn("構成の前提 (タスク 4 vCPU・このコンテナ 0.996 vCPU) とタスク定義の値が違うため、タスク定義 (メトリクス) の値で評価しています", text)

    def test_3100_no_premise_keeps_metric_only_behaviour(self):
        """3.10.0: -NoPremise leaves out the premise section and evaluates only with the metrics (share unknown)."""
        sheets, digest = self._premise_task("premise-off", "back", "intra-api", self._premise_minimal_files(), "-NoPremise")
        text = "\n".join(sheets["サマリー"].values())
        self.assertNotIn("構成の前提とメトリクスの照合", text)
        self.assertNotIn("構成の前提", text)
        self.assertNotIn("share", digest["metrics"])
        self.assertEqual("取り分が不明 (実測から算出)", digest["eval"]["cpuv"])
        self.assertIn("途中のプロキシ", text)
        self.assertFalse(digest["premise"]["Enabled"])

    def test_3100_any_ecs_conflict_disables_ecs_premise(self):
        """3.10.0: when one ECS value in the metrics differs from the premise (here the container memory 4,096 MiB vs 8,192 MiB),
        the task does not follow the premise, so no ECS premise value is used (not even the task cpu that the metrics lack);
        the heap premise is checked on its own and still fills the missing max heap."""
        files = self._premise_minimal_files()
        files["perf_meta.csv"] = ("category,key,value", [("ecs", "container.Limits.Memory", "4096"), ("perf", "utc_offset", "+0900")])
        sheets, digest = self._premise_task("premise-conflict", "back", "intra-api", files)
        rows = self._premise_rows(sheets["サマリー"])
        self.assertEqual("メトリクス（前提と異なる）", rows["このコンテナ (バック) の memory"][2])
        self.assertEqual("4,096 MiB (perf_meta.csv)", rows["このコンテナ (バック) の memory"][1])
        for item in ("タスクの cpu", "タスクの memory", "このコンテナ (バック) の cpu", "ほかのコンテナ"):
            self.assertEqual("－", rows[item][2], item)
        self.assertNotIn("share", digest["metrics"])
        self.assertEqual("取り分が不明 (実測から算出)", digest["eval"]["cpuv"])
        self.assertNotIn("タスクの cpu", digest["eval"]["preused"])
        self.assertEqual(4096, digest["ana"]["Heap"]["MemLim"])
        self.assertEqual(5460, digest["metrics"]["xmx"])
        self.assertIn("このコンテナ (バック) の memory (前提 8,192 MiB)", digest["eval"]["prediff"])

    def test_3100_premise_heap_checked_against_observed_heap(self):
        """3.10.0: a premise -Xmx that the observed heap exceeds is not used; a committed heap below the premise -Xms
        means the JVM did not start with that -Xms (JVM never commits less than -Xms), so the estimate is used."""
        sheets, digest = self._premise_task("premise-xmx", "back", "intra-api", self._premise_minimal_files(heap_used_mb=6000, committed_mb=6200))
        rows = self._premise_rows(sheets["サマリー"])
        self.assertEqual("メトリクス（前提と異なる）", rows["最大ヒープ (-Xmx)"][2])
        self.assertIn("実測のヒープ (使用量・確保量の最大 6,200 MB) が前提の -Xmx を上回るため", rows["最大ヒープ (-Xmx)"][1])
        self.assertNotIn("xmx", digest["metrics"])
        sheets, digest = self._premise_task("premise-xms", "back", "intra-api", self._premise_minimal_files(heap_used_mb=800, committed_mb=1024, heap_max_mb=5460))
        rows = self._premise_rows(sheets["サマリー"])
        self.assertEqual("メトリクス", rows["最大ヒープ (-Xmx)"][2])
        self.assertEqual("メトリクス（前提と異なる）", rows["初期ヒープ (-Xms)"][2])
        self.assertEqual(1024, digest["ana"]["Heap"]["Xms"])
        self.assertIs(False, digest["ana"]["Heap"]["XmxErg"])

    def test_3100_premise_cross_check_in_comparison_and_rebuild(self):
        """3.10.0: the comparison summary checks ALB round robin / AZ balancing, the total of all pools behind the
        RDS Proxy, the Aurora side and the tasks that differ from the premise; a rebuild uses the premise stored in the books."""
        root = self.out.parent / "premise-cmp"
        mb = 1048576
        t0 = 1792800000
        secs = list(range(0, 660, 10))
        def task(comp, svc, tid, rps, az, wait=0, heap_max=None):
            perf = root / "in" / comp / "logs" / svc / "mid" / tid / "perf"
            perf.mkdir(parents=True)
            write_csv(perf / "cpu_sched.csv", "epoch,jboss_cpu_cores", [(t0 + s, 1.0) for s in secs])
            h = "epoch,cli_ok,heap_used,heap_committed" + (",heap_max" if heap_max else "")
            committed = heap_max or 5460
            write_csv(perf / "cli_jvm.csv", h, [(t0 + s, 1, min(1500, committed // 2) * mb, committed * mb) + ((heap_max * mb,) if heap_max else ()) for s in secs])
            write_csv(perf / "cli_datasource.csv", "epoch,ds_name,ds_type,InUseCount,max_pool_size,WaitCount",
                      [(t0 + s, ds, "normal", 8, 20, i * wait) for i, s in enumerate(secs) for ds in ("AppDS", "InfraDS")])
            write_csv(perf / "cli_undertow.csv", "epoch,server,listener_type,listener,request-count", [(t0 + s, "default-server", "http", "default", s * rps) for s in secs])
            write_csv(perf / "perf_meta.csv", "category,key,value", [("ecs", "AvailabilityZone", az), ("perf", "utc_offset", "+0900")])
        task("back", "intra-api", "aaaa1111", 100, "ap-northeast-1a")
        task("back", "intra-api", "bbbb2222", 100, "ap-northeast-1c")
        task("back", "intra-api", "cccc3333", 160, "ap-northeast-1a", wait=3)
        task("front", "intra-web", "dddd4444", 50, "ap-northeast-1d", heap_max=1024)
        out = root / "out"
        run_report("-InputPath", root / "in", "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide")
        summary_path = next(out.glob("01_全体サマリーレポート/perf_summary_*.xlsx"))
        def cross(path):
            s = read_sheets(path)["サマリー"]
            head = next(ref for ref, text in s.items() if text.startswith("■ 構成の前提に基づく横断確認（ALB・RDS Proxy・Aurora）"))
            r = int(head[1:]) + 3
            rows = {}
            while s.get(f"A{r}", ""):
                rows[s[f"A{r}"]] = (s.get(f"B{r}", ""), s.get(f"C{r}", ""), s.get(f"D{r}", ""), s.get(f"G{r}", ""))
                r += 1
            return s, rows
        s, rows = cross(summary_path)
        self.assertEqual(["負荷分散（ALB・AZ）", "RDS Proxy（接続の合計）", "Aurora（DB 側の確認）", "構成の前提との差"], list(rows))
        self.assertIn("リクエスト 毎秒 中央値 100.0 (最小 100.0・最大 160.0、CV 29%)、AZ: ap-northeast-1a 2・ap-northeast-1c 1", rows["負荷分散（ALB・AZ）"][0])
        self.assertTrue(rows["負荷分散（ALB・AZ）"][1].startswith("▲ 注意"))
        self.assertIn("cccc3333 (中央値の 1.60 倍)", rows["負荷分散（ALB・AZ）"][2])
        self.assertIn("プールの上限の合計 160 本 (AppDS 80・InfraDS 80)", rows["RDS Proxy（接続の合計）"][0])
        self.assertIn("バック intra-api cccc3333", rows["RDS Proxy（接続の合計）"][2])
        self.assertIn("MaxDatabaseConnectionsAllowed", rows["RDS Proxy（接続の合計）"][3])
        self.assertIn("ライター (AZ3) の ACUUtilization", rows["Aurora（DB 側の確認）"][3])
        self.assertIn("メトリクスと前提が違うタスク 1 / 4", rows["構成の前提との差"][0])
        self.assertIn("フロント intra-web dddd4444: 最大ヒープ (-Xmx) (前提 -Xmx4096m)", rows["構成の前提との差"][2])
        self.assertIn("構成の前提 (ALB・RDS Proxy・Aurora) に基づく確認では、", "\n".join(s.values()))
        run_report("-SummaryFrom", out, "-SummaryAll")
        rebuilt = next(p for p in summary_path.parent.glob("perf_summary_*.xlsx") if p != summary_path)
        _, rows2 = cross(rebuilt)
        self.assertEqual(rows, rows2)
        # -NoPremise on the rebuild leaves the section out
        run_report("-SummaryFrom", out, "-SummaryAll", "-NoPremise")
        third = [p for p in summary_path.parent.glob("perf_summary_*.xlsx") if p not in (summary_path, rebuilt)]
        self.assertEqual(1, len(third))
        self.assertNotIn("構成の前提に基づく横断確認", "\n".join(read_sheets(third[0])["サマリー"].values()))


    # ---- 3.11.0: メモリリーク調査 (-MemoryLeakGuide) ----
    @staticmethod
    def _leak_files(t0=1792800000, leak=True):
        """JFR GCs with one Old collection: the heap after GC rises from 300 MB to 900 MB (max heap 2,048 MB) when leak,
        else it stays at 300 MB; the open files rise from 200 to 500 when leak. perf_meta.csv has the ECS values."""
        mb = 1048576
        n = 30
        gcs = []
        for i in range(n):
            after = 300 + (600 * i // (n - 1) if leak else 0)
            gcs.append(((t0 + 20 * i) * 1000, i + 1, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, after + 200, after, 2048))
        gcs.insert(10, ((t0 + 185) * 1000, 99, "G1Old", "G1 Evacuation Pause", 4.0, 3.9, 40.0, gcs[9][8] + 150, gcs[9][8], 2048))
        secs = range(0, 600, 20)
        return {
            "jfr_gc.csv": ("epoch_ms,gc_id,name,cause,sum_of_pauses_ms,longest_pause_ms,duration_ms,heap_before_mb,heap_after_mb,heap_committed_mb", gcs),
            "cli_jvm.csv": ("epoch,cli_ok,heap_used,heap_committed,heap_max,live_threads,loaded_classes",
                            [(t0 + s, 1, 600 * mb, 2048 * mb, 2048 * mb, 120, 15000) for s in secs]),
            "os_jboss_proc.csv": ("epoch,pid,threads,fd_count,fd_limit,vm_rss_kb",
                                  [(t0 + s, 750, 130, 200 + (s // 2 if leak else 0), 65536, 2500 * 1024) for s in secs]),
            "perf_meta.csv": ("category,key,value", [
                ("perf", "utc_offset", "+0900"), ("perf", "output_dir", "/mnt/logs/front/logs/intra-web/mid/leak-task/perf"),
                ("perf", "jfr_mode", "startup"), ("ecs", "Cluster", "arn:aws:ecs:ap-northeast-1:123456789012:cluster/perf-cluster"),
                ("ecs", "TaskARN", "arn:aws:ecs:ap-northeast-1:123456789012:task/perf-cluster/abcdef0123456789"),
                ("ecs", "container.Name", "intra-web-front"),
                ("jvm", "jcmd_command", "/usr/lib/jvm/java-21-openjdk/bin/jcmd")]),
        }

    @staticmethod
    def _sec_rows(sheet, title, cols):
        """Rows of a section (title prefix) of a sections sheet: {column A: (cols...)}, from the header row to the next section."""
        head = next(ref for ref, text in sheet.items() if ref.startswith("A") and text.startswith("■ " + title))
        r = int(head[1:]) + 1
        while sheet.get(f"A{r}", "") not in ("観点", "優先度", "項目", "No.", "行", "手順"):
            r += 1
        r += 1
        rows = []
        while not sheet.get(f"A{r}", "").startswith("■") and (f"A{r}" in sheet or f"B{r}" in sheet):
            rows.append(tuple([sheet.get(f"A{r}", "")] + [sheet.get(f"{c}{r}", "") for c in cols]))
            r += 1
        return rows

    def test_3110_memory_leak_guide_summary_sheet_and_samples(self):
        """3.11.0: -MemoryLeakGuide adds the leak indicators (here the heap after GC rises: リークの疑いあり, and the open
        files: 要確認) and the metrics needed to find the program to the summary, a next action, and the メモリリーク調査
        sheet with the commands for this task and both samples (method 1 = additions to perf-metrics.sh, method 2 =
        the standalone perf-leak.sh), one code line per cell in column B in a monospace style."""
        root = self.out.parent / "leak3110"
        perf = root / "front/logs/intra-web/mid/leak-task/perf"
        perf.mkdir(parents=True)
        for file_name, (header, rows) in self._leak_files().items():
            write_csv(perf / file_name, header, rows)
        out = root / "out"
        stdout = run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-MemoryLeakGuide")
        self.assertNotIn("説明の無い項目", stdout)
        self.assertIn("メモリリーク調査: サマリーに", stdout)
        book = next(out.rglob("perf_report_*.xlsx"))
        sheets = read_sheets(book)
        summary = sheets["サマリー"]
        signs = {r[0]: r for r in self._sec_rows(summary, "メモリリークの兆候（このブックのデータ）", ("B", "C", "E"))}
        self.assertEqual("リークの疑いあり", signs["総合"][2])
        self.assertEqual("増加（リークの疑い）", signs["ヒープ（GC の後に残る量）"][2])
        self.assertIn("②GC（JFR）の GC 直後のヒープ", signs["ヒープ（GC の後に残る量）"][1])
        self.assertEqual("増加（要確認）", signs["ファイル記述子"][2])
        self.assertEqual("増えていない", signs["スレッド数"][2])
        self.assertIn("ほかに ファイル記述子 も増加", signs["総合"][3])
        self.assertIn("期間が 10 分と短いため", signs["総合"][3])
        need = self._sec_rows(summary, "原因のプログラムを特定するために必要なメトリクス", ("B", "C", "G"))
        self.assertEqual(("高", "クラス別ヒストグラムの時系列（GC.class_histogram）"), need[0][:2])
        self.assertEqual(["高", "高", "高", "高"], [r[0] for r in need[:4]])
        self.assertIn("ファイル記述子の一覧の時系列（/proc/<PID>/fd）", [r[1] for r in need[:4]])
        self.assertIn("JFR を記録しています", next(r[3] for r in need if r[1].startswith("JFR の OldObjectSample")))
        text = "\n".join(summary.values())
        self.assertIn("メモリリークの原因を特定する: 「メモリリーク調査」シートの方法 1 (PERF_COLLECTORS に leak) か方法 2 (perf-leak.sh)", text)
        self.assertIn("原因のプログラムの特定のしかたは「メモリリーク調査」シートにあります。", text)
        # the sheet: commands with this task's values, both methods and the full scripts
        names = list(sheets)
        self.assertEqual(names.index("グラフ") + 1, names.index("メモリリーク調査"))
        leak = sheets["メモリリーク調査"]
        values = {r[0]: r[1] for r in self._sec_rows(leak, "このタスクの値", ("B",))}
        self.assertEqual("perf-cluster", values["<クラスター>"])
        self.assertEqual("abcdef0123456789", values["<タスク ID>"])
        self.assertEqual("/mnt/logs/front/logs/intra-web/mid/leak-task", values["<ログ>"])
        manual = [r[1] for r in self._sec_rows(leak, "1-2. ", ("B",))]
        self.assertEqual('aws ecs execute-command --cluster perf-cluster --task abcdef0123456789 --container intra-web-front --interactive --command "/bin/sh"', manual[0])
        self.assertEqual("JCMD=/usr/lib/jvm/java-21-openjdk/bin/jcmd", manual[1])
        self.assertIn('"$JCMD" "$PID" GC.heap_dump -gz=1 "$OUT/heap_$(date +%Y%m%d_%H%M%S).hprof.gz"', manual)
        self.assertIn('"$JCMD" "$PID" JFR.dump name=perf-metrics path-to-gc-roots=true filename="$OUT/leak_$(date +%s).jfr"', manual)
        auto = [r[1] for r in self._sec_rows(leak, "1-1. ", ("B",))]
        self.assertIn('{ "name": "PERF_COLLECTORS", "value": "cli jstat jcmd top ps proc leak" },', auto)
        self.assertIn('{ "name": "PERF_LEAK_ENABLED", "value": "true" },', auto)
        method1 = [r[1] for r in self._sec_rows(leak, "2-3. ", ("B",))]
        self.assertTrue(method1[0].startswith("# ===== (1)"))
        self.assertIn("pm_run_leak() {", method1)
        self.assertIn('PM_COLLECTOR_NAMES="cli jstat jcmd top ps proc leak"', method1)
        script = [r[1] for r in self._sec_rows(leak, "3-3. ", ("B",))]
        self.assertEqual("#!/bin/sh", script[0])
        self.assertEqual('leak_main "$@"', script[-1])
        self.assertIn("leak_jfr_dump() {  # pid [maxage]", script)
        self.assertTrue(all(isinstance(r, str) for r in script))
        sh = shutil.which("sh")
        if sh:
            src = root / "perf-leak.sh"
            src.write_bytes(("\n".join(script) + "\n").encode("utf-8"))
            self.assertEqual(0, subprocess.run([sh, "-n", str(src)]).returncode)
        compare = {r[0]: r for r in self._sec_rows(leak, "4. 2 つの方法の比較", ("B", "C"))}
        self.assertIn("リークの疑いがある", compare["おすすめ"][1])
        with ZipFile(book) as zf:
            styles = zf.read("xl/styles.xml").decode("utf-8")
        self.assertIn('<name val="ＭＳ ゴシック"/>', styles)
        self.assertIn('<cellXfs count="34">', styles)
        guide = next(out.rglob("*item_guide*.xlsx"))
        guide_txt = "\n".join(v for sh2 in read_sheets(guide).values() for v in sh2.values())
        self.assertIn("メモリリーク調査", guide_txt)
        self.assertIn("クラス別ヒストグラム", guide_txt)

    def test_3110_without_memory_leak_guide_nothing_is_added(self):
        """3.11.0: without -MemoryLeakGuide (the default) the summary, the sheets and the item guide's glossary are as before."""
        root = self.out.parent / "leak3110off"
        perf = root / "front/logs/intra-web/mid/leak-task/perf"
        perf.mkdir(parents=True)
        for file_name, (header, rows) in self._leak_files(leak=False).items():
            write_csv(perf / file_name, header, rows)
        out = root / "out"
        stdout = run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime")
        self.assertNotIn("メモリリーク調査:", stdout)
        sheets = read_sheets(next(out.rglob("perf_report_*.xlsx")))
        self.assertNotIn("メモリリーク調査", sheets)
        text = "\n".join(sheets["サマリー"].values())
        self.assertNotIn("メモリリークの兆候", text)
        self.assertNotIn("原因のプログラムを特定するために必要なメトリクス", text)
        self.assertNotIn("メモリリーク調査", "\n".join(sheets["凡例"].values()))
        guide_txt = "\n".join(v for sh in read_sheets(next(out.rglob("*item_guide*.xlsx"))).values() for v in sh.values())
        self.assertNotIn("クラス別ヒストグラム", guide_txt)
        # the same data with -MemoryLeakGuide: no growth -> 兆候なし, the histogram is still the first to collect
        out2 = root / "out2"
        run_report("-InputPath", root, "-OutputPath", out2, "-UseRecordedTime", "-NoItemGuide", "-MemoryLeakGuide")
        summary = read_sheets(next(out2.rglob("perf_report_*.xlsx")))["サマリー"]
        signs = {r[0]: r for r in self._sec_rows(summary, "メモリリークの兆候（このブックのデータ）", ("B", "C", "E"))}
        self.assertEqual("兆候なし", signs["総合"][2])
        self.assertEqual("増えていない", signs["ヒープ（GC の後に残る量）"][2])
        need = self._sec_rows(summary, "原因のプログラムを特定するために必要なメトリクス", ("B",))
        self.assertEqual(("中", "クラス別ヒストグラムの時系列（GC.class_histogram）"), need[0][:2])
        self.assertNotIn("メモリリークの原因を特定する", "\n".join(summary.values()))

    def test_regression_zero_load_cpu_oom_without_gc_and_http_without_rr(self):
        """Regression: zero-load CPU (<0.05 cores) does not report missing CPU data; OOM without GC data emits
        container memory recommendation; HTTP without record_request_start_time clears avg/max; blank-epoch DS row does not crash."""
        root = self.out.parent / "reg-single1"
        perf = root / "front/logs/intra-web/mid/reg11111/perf"
        perf.mkdir(parents=True)
        t0 = 1792800000
        mb = 1048576
        secs = list(range(0, 120, 10))
        write_csv(perf / "cpu_sched.csv", "epoch,jboss_cpu_cores", [(t0 + s, 0.01) for s in secs])
        write_csv(perf / "cli_jvm.csv", "epoch,cli_ok,heap_used,heap_committed,heap_max",
                  [(t0 + s, 1, 400 * mb, 1024 * mb, 1024 * mb) for s in secs])
        write_csv(perf / "os_jboss_proc.csv", "epoch,pid,threads,fd_count,fd_limit,vm_rss_kb",
                  [(t0 + s, 100, 50, 100, 65536, 1200 * 1024) for s in secs])
        write_csv(perf / "cli_undertow.csv",
                  "epoch,server,listener_type,listener,request-count,error-count,processing-time,max-processing-time",
                  [(t0 + s, "default-server", "http", "default", i * 10, 0, i * 50000000, 20000000) for i, s in enumerate(secs)])
        write_csv(perf / "cli_datasource.csv",
                  "epoch,ds_name,ds_type,InUseCount,max_pool_size,WaitCount,TotalUsageTime,TotalBlockingTime",
                  [("", "AppDS", "normal", 1, 20, 0, 0, 0)] + [(t0 + s, "AppDS", "normal", 2, 20, 0, i * 100, 0) for i, s in enumerate(secs)])
        write_csv(perf / "perf_meta.csv", "category,key,value",
                  [("perf", "utc_offset", "+0900"), ("ecs", "container.Limits.Memory", "1024"), ("ecs", "Limits.Memory", "2048")])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoPremise")
        book = next(out.rglob("perf_report_*.xlsx"))
        sheets = read_sheets(book)
        summary_txt = "\n".join(sheets["サマリー"].values())
        self.assertNotIn("JBoss の CPU 使用量のデータがありません", summary_txt)
        self.assertIn("負荷中の観測点がありません", summary_txt)
        self.assertIn("memory 1,536 MiB", summary_txt)
        self.assertIn("コンテナの memory を 1,536 MiB に増やす", summary_txt)
        http_sheet = sheets["①HTTP"]
        # Columns G (avg) and H (max) must be empty because record_request_start_time column is absent
        for r in range(7, 7 + len(secs)):
            self.assertEqual("", http_sheet.get(f"G{r}", ""), f"avg should be cleared at row {r}")
            self.assertEqual("", http_sheet.get(f"H{r}", ""), f"max should be cleared at row {r}")

    def test_regression_partial_http_chart_and_alloc_totals_multi_jvm(self):
        """Regression: partial record_request_start_time listener is charted in 平均処理時間; AllocTotals skips
        1-GC JVM segments so totalN and MB/s rate are not inflated."""
        root = self.out.parent / "reg-single2"
        perf = root / "front/logs/intra-web/mid/reg22222/perf"
        perf.mkdir(parents=True)
        t0 = 1792800000
        mb = 1048576
        secs = list(range(0, 120, 10))
        http_rows = []
        for i, s in enumerate(secs):
            rec = "true" if i >= 4 else "false"
            http_rows.append((t0 + s, "default-server", "http", "default", i * 100, 0, i * 1000000000, 30000000, rec))
        write_csv(perf / "cli_undertow.csv",
                  "epoch,server,listener_type,listener,request-count,error-count,processing-time,max-processing-time,record_request_start_time",
                  http_rows)
        write_csv(perf / "cli_jvm.csv", "epoch,cli_ok,heap_used,heap_committed,heap_max",
                  [(t0 + s, 1, 300 * mb, 1024 * mb, 1024 * mb) for s in secs])
        gc_rows = [
            # JVM 1: 1-GC segment (must be skipped: Count < 2)
            ((t0 + 10) * 1000, 1, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, 500.0, 200.0, 1024.0, 1000),
            # JVM 2: 2-GC segment with 0 ms span (must be skipped: span <= 0, must NOT add 900 MB or 2 GCs!)
            ((t0 + 15) * 1000, 1, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, 1000.0, 100.0, 1024.0, 1500),
            ((t0 + 15) * 1000, 2, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, 1000.0, 100.0, 1024.0, 1500),
            # JVM 3: 5-GC segment over 40s allocating 400 MB -> exact 10 MB/s, GC 5 回
            ((t0 + 20) * 1000, 1, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, 300.0, 200.0, 1024.0, 2000),
            ((t0 + 30) * 1000, 2, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, 300.0, 200.0, 1024.0, 2000),
            ((t0 + 40) * 1000, 3, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, 300.0, 200.0, 1024.0, 2000),
            ((t0 + 50) * 1000, 4, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, 300.0, 200.0, 1024.0, 2000),
            ((t0 + 60) * 1000, 5, "G1New", "G1 Evacuation Pause", 5.0, 5.0, 5.0, 300.0, 200.0, 1024.0, 2000),
        ]
        write_csv(perf / "jfr_gc.csv",
                  "epoch_ms,gc_id,name,cause,sum_of_pauses_ms,longest_pause_ms,duration_ms,heap_before_mb,heap_after_mb,heap_committed_mb,jvm_start_ms",
                  gc_rows)
        write_csv(perf / "perf_meta.csv", "category,key,value", [("perf", "utc_offset", "+0900")])
        out = root / "out"
        run_report("-InputPath", root, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoPremise")
        book = next(out.rglob("perf_report_*.xlsx"))
        sheets = read_sheets(book)
        summary_txt = "\n".join(sheets["サマリー"].values())
        self.assertIn("約 10 MB/秒", summary_txt)
        self.assertIn("JFR の GC の記録 (GC 5 回) から", summary_txt)
        self.assertIn("合計 400 MB ÷ 40 秒", summary_txt)
        self.assertNotIn("JFR の GC の記録 (GC 8 回)", summary_txt)
        charts_txt = "\n".join(sheets["グラフ"].values())
        self.assertIn("区間ごとの平均処理時間 (サーバー側)", charts_txt)
        with ZipFile(book) as zf:
            chart_xmls = "\n".join(zf.read(n).decode("utf-8") for n in zf.namelist() if n.startswith("xl/charts/chart") and n.endswith(".xml"))
        self.assertIn("平均処理時間（ミリ秒、リスナー別）", chart_xmls)

    def test_regression_comparison_oom_no_gc_apc_scale_up_single_az_and_proxy_total(self):
        """Regression: comparison summary detects single-AZ concentration, matches RDS Proxy recommended total
        with Eval-SvcDb service-wide total, proposes updating ActiveProcessorCount when scaling up from 1, and
        recommends raising container memory on OOM without GC data."""
        root = self.out.parent / "reg-cmp"
        t0 = 1792800000
        mb = 1048576
        secs = list(range(0, 200, 10))
        def make_task(tid, wait):
            perf = root / "in" / "back" / "logs" / "intra-api" / "mid" / tid / "perf"
            perf.mkdir(parents=True)
            write_csv(perf / "cpu_sched.csv", "epoch,jboss_cpu_cores", [(t0 + s, 1.4) for s in secs])
            write_csv(perf / "cli_jvm.csv", "epoch,cli_ok,heap_used,heap_committed,heap_max",
                      [(t0 + s, 1, 500 * mb, 1024 * mb, 1024 * mb) for s in secs])
            write_csv(perf / "os_jboss_proc.csv", "epoch,pid,threads,fd_count,fd_limit,vm_rss_kb",
                      [(t0 + s, 200, 60, 100, 65536, 1200 * 1024) for s in secs])
            write_csv(perf / "cli_datasource.csv", "epoch,ds_name,ds_type,InUseCount,max_pool_size,WaitCount",
                      [(t0 + s, "AppDS", "normal", 8, 20, i * wait) for i, s in enumerate(secs)])
            write_csv(perf / "cli_undertow.csv", "epoch,server,listener_type,listener,request-count",
                      [(t0 + s, "default-server", "http", "default", s * 50) for s in secs])
            write_csv(perf / "cpu_env.csv", "category,key,value,note", [
                ("ecs", "task_cpu_vcpu", "2", ""),
                ("ecs", "task_memory_mib", "2048", ""),
                ("ecs", "container_cpu_units", "1024", ""),
                ("ecs", "container_memory_mib", "1024", ""),
                ("jvm", "ActiveProcessorCount", "1", ""),
                ("jvm", "available_processors", "1", ""),
                ("judgement", "result", "設定済み", ""),
                ("judgement", "share_vcpu", "1.0", ""),
                ("judgement", "share_source", "container", ""),
                ("judgement", "jvm_cpus", "1", ""),
                ("judgement", "message", "-XX:ActiveProcessorCount=1 が指定されています。", ""),
            ])
            write_csv(perf / "perf_meta.csv", "category,key,value",
                      [("ecs", "AvailabilityZone", "ap-northeast-1a"), ("perf", "utc_offset", "+0900")])
        make_task("t1111111", wait=3)
        make_task("t2222222", wait=0)
        make_task("t3333333", wait=0)
        out = root / "out"
        run_report("-InputPath", root / "in", "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide")
        summary_path = next(out.glob("01_全体サマリーレポート/perf_summary_*.xlsx"))
        s = read_sheets(summary_path)["サマリー"]
        full_txt = "\n".join(s.values())
        # 1. Single-AZ concentration detected
        self.assertIn("ap-northeast-1a 3 に集中", full_txt)
        # 2. RDS Proxy recommended total matches Eval-SvcDb service-wide total (3 tasks * 25 = 75, NOT 25+20+20=65)
        self.assertIn("AppDS: 現在 60 → 推奨 75 接続", full_txt)
        self.assertIn("プールの上限の合計 60 本 (AppDS 60)、推奨値にした場合 75 本", full_txt)
        # 3. Scaling up from ActiveProcessorCount=1 proposes ActiveProcessorCount=2
        self.assertIn("-XX:ActiveProcessorCount=2", full_txt)
        # 4. OOM without GC data still proposes raising container memory
        self.assertIn("コンテナの memory を 1,536 MiB 以上に引き上げ", full_txt)

    @staticmethod
    def _build_hprof(path, ts_ms, payload_count, extra_duplicate_loader=False, gzip_out=False, non_static_col_size=0, end_record=True):
        """Build a valid HPROF 1.0.2 binary (optionally gzipped) with static HashMap leak,
        ThreadLocalMap$Entry strong value leak, WeakReference exclusion, optional duplicate ClassLoader,
        and optional non-static oversized HashMap owned by SessionLeak."""
        strings = {}
        next_sid = [1]
        def sid(text):
            if text not in strings:
                strings[text] = next_sid[0]
                next_sid[0] += 1
            return strings[text]

        next_oid = [0x1000]
        def oid():
            v = next_oid[0]
            next_oid[0] += 8
            return v

        load_classes = []
        class_serial = [1]
        def reg_class(internal_name):
            cid = oid()
            load_classes.append((class_serial[0], cid, sid(internal_name)))
            class_serial[0] += 1
            return cid

        c_obj = reg_class("java/lang/Object")
        c_cl = reg_class("java/lang/ClassLoader")
        c_app_cl = reg_class("com/example/loader/AppClassLoader")
        c_ref = reg_class("java/lang/ref/Reference")
        c_wref = reg_class("java/lang/ref/WeakReference")
        c_tl_entry = reg_class("java/lang/ThreadLocal$ThreadLocalMap$Entry")
        c_tl_map = reg_class("java/lang/ThreadLocal$ThreadLocalMap")
        c_thread = reg_class("java/lang/Thread")
        c_hashmap = reg_class("java/util/HashMap")
        c_cache = reg_class("com/example/order/OrderCache")
        c_payload = reg_class("com/example/order/OrderPayload")
        c_session = reg_class("com/example/order/SessionLeak")
        c_weak_blob = reg_class("com/example/order/WeakCachedBlob")
        c_obj_arr = reg_class("[Ljava/lang/Object;")
        c_entry_arr = reg_class("[Ljava/lang/ThreadLocal$ThreadLocalMap$Entry;")
        c_payload_dup = reg_class("com/example/order/OrderPayload") if extra_duplicate_loader else None

        # Pre-allocate key object IDs
        loader1 = oid()
        loader2 = oid()
        hmap_id = oid()
        table_arr_id = oid()
        thread_id = oid()
        tl_map_id = oid()
        tl_arr_id = oid()
        tl_entry_id = oid()
        wref_id = oid()
        weak_blob_id = oid()
        weak_bytes_id = oid()

        # Payloads inside static HashMap (payload_count * 4KB)
        payload_ids = []
        payload_bytes_ids = []
        for _ in range(payload_count):
            payload_ids.append(oid())
            payload_bytes_ids.append(oid())

        # Session leak retained via ThreadLocalMap$Entry.value (strong ref, 64KB)
        sess_id = oid()
        sess_bytes_id = oid()
        sess_col_id = oid() if non_static_col_size > 0 else 0
        sess_col_arr_id = oid() if non_static_col_size > 0 else 0
        sess_col_bytes_id = oid() if non_static_col_size > 0 else 0

        heap_parts = []
        def add_root_sticky(cid):
            heap_parts.append(b"\x05" + struct.pack(">Q", cid))
        def add_root_thread(tid, tser):
            heap_parts.append(b"\x08" + struct.pack(">QII", tid, tser, 0))
        def add_class_dump(cid, super_cid, loader_id, inst_size, statics, inst_fields):
            buf = bytearray()
            buf.append(0x20)
            buf += struct.pack(">QIQQ", cid, 0, super_cid, loader_id)
            buf += struct.pack(">QQQQI", 0, 0, 0, 0, inst_size)
            buf += struct.pack(">H", 0)  # cp count
            buf += struct.pack(">H", len(statics))
            for fn, ftype, fval in statics:
                buf += struct.pack(">QB", sid(fn), ftype) + fval
            buf += struct.pack(">H", len(inst_fields))
            for fn, ftype in inst_fields:
                buf += struct.pack(">QB", sid(fn), ftype)
            heap_parts.append(bytes(buf))
        def add_instance(obj_id, cid, data):
            heap_parts.append(b"\x21" + struct.pack(">QIQI", obj_id, 0, cid, len(data)) + data)
        def add_obj_array(obj_id, arr_cid, elems):
            buf = bytearray(b"\x22" + struct.pack(">QIIQ", obj_id, 0, len(elems), arr_cid))
            for e in elems:
                buf += struct.pack(">Q", e)
            heap_parts.append(bytes(buf))
        def add_byte_array(obj_id, nbytes):
            heap_parts.append(b"\x23" + struct.pack(">QIIB", obj_id, 0, nbytes, 8) + (b"\x00" * nbytes))

        # GC roots
        add_root_sticky(c_cache)
        add_root_sticky(c_app_cl)
        add_root_thread(thread_id, 1)

        # Class dumps (HPROF types: 2=OBJECT, 10=INT)
        add_class_dump(c_obj, 0, 0, 0, [], [])
        add_class_dump(c_cl, c_obj, 0, 0, [], [])
        add_class_dump(c_app_cl, c_cl, 0, 0, [], [])
        add_class_dump(c_ref, c_obj, 0, 8, [], [("referent", 2)])
        add_class_dump(c_wref, c_ref, 0, 8, [], [])
        add_class_dump(c_tl_entry, c_wref, 0, 16, [], [("value", 2)])
        add_class_dump(c_tl_map, c_obj, 0, 8, [], [("table", 2)])
        add_class_dump(c_thread, c_obj, 0, 8, [], [("threadLocals", 2)])
        add_class_dump(c_hashmap, c_obj, 0, 12, [], [("table", 2), ("size", 10)])
        add_class_dump(c_cache, c_obj, loader1, 0, [
            ("CACHE", 2, struct.pack(">Q", hmap_id)),
            ("WEAK_HOLD", 2, struct.pack(">Q", wref_id)),
        ], [])
        add_class_dump(c_payload, c_obj, loader1, 8, [], [("data", 2)])
        if non_static_col_size > 0:
            add_class_dump(c_session, c_obj, loader1, 16, [], [("buf", 2), ("items", 2)])
        else:
            add_class_dump(c_session, c_obj, loader1, 8, [], [("buf", 2)])
        add_class_dump(c_weak_blob, c_obj, loader1, 8, [], [("raw", 2)])
        if c_payload_dup is not None:
            add_class_dump(c_payload_dup, c_obj, loader2, 8, [], [("data", 2)])

        # ClassLoader instances
        add_instance(loader1, c_app_cl, b"")
        add_instance(loader2, c_app_cl, b"")

        # Static HashMap -> Object[] -> OrderPayload -> byte[4096]
        add_instance(hmap_id, c_hashmap, struct.pack(">QI", table_arr_id, payload_count))
        add_obj_array(table_arr_id, c_obj_arr, payload_ids)
        for pid, bid in zip(payload_ids, payload_bytes_ids):
            add_instance(pid, c_payload, struct.pack(">Q", bid))
            add_byte_array(bid, 4096)

        # WeakReference -> WeakCachedBlob -> byte[131072] (must NOT be strongly retained)
        add_instance(wref_id, c_wref, struct.pack(">Q", weak_blob_id))
        add_instance(weak_blob_id, c_weak_blob, struct.pack(">Q", weak_bytes_id))
        add_byte_array(weak_bytes_id, 131072)

        # Thread -> ThreadLocalMap -> Entry[] -> Entry (value=sess_id strong, referent=0) -> SessionLeak -> byte[65536]
        add_instance(thread_id, c_thread, struct.pack(">Q", tl_map_id))
        add_instance(tl_map_id, c_tl_map, struct.pack(">Q", tl_arr_id))
        add_obj_array(tl_arr_id, c_entry_arr, [tl_entry_id])
        # Own field (value) first, then superclass Reference field (referent)
        add_instance(tl_entry_id, c_tl_entry, struct.pack(">QQ", sess_id, 0))
        if non_static_col_size > 0:
            add_instance(sess_id, c_session, struct.pack(">QQ", sess_bytes_id, sess_col_id))
            add_instance(sess_col_id, c_hashmap, struct.pack(">QI", sess_col_arr_id, non_static_col_size))
            add_obj_array(sess_col_arr_id, c_obj_arr, [sess_col_bytes_id])
            add_byte_array(sess_col_bytes_id, 600000)
        else:
            add_instance(sess_id, c_session, struct.pack(">Q", sess_bytes_id))
        add_byte_array(sess_bytes_id, 65536)

        # Assemble HPROF stream
        out = bytearray()
        out += b"JAVA PROFILE 1.0.2\x00"
        out += struct.pack(">IQ", 8, ts_ms)
        def add_rec(tag, body):
            out.append(tag)
            out.extend(struct.pack(">II", 0, len(body)))
            out.extend(body)
        for text, s_id in strings.items():
            add_rec(0x01, struct.pack(">Q", s_id) + text.encode("utf-8"))
        for ser, cid, name_sid in load_classes:
            add_rec(0x02, struct.pack(">IQIQ", ser, cid, 0, name_sid))
        heap_blob = b"".join(heap_parts)
        add_rec(0x1C, heap_blob)
        if end_record:
            add_rec(0x2C, b"")  # HEAP_DUMP_END (jcmd / HotSpot の HPROF 1.0.2 は必ず最後に書く)

        if gzip_out:
            with gzip.open(path, "wb") as f:
                f.write(out)
        else:
            Path(path).write_bytes(bytes(out))

    @staticmethod
    def _gzip_members(raw, chunk, levels=(6,)):
        """jcmd GC.heap_dump -gz=N と同じく、chunk バイトごとに独立した gzip メンバーを連結する (levels を順に使う)。"""
        parts = []
        for i in range(0, len(raw), chunk):
            parts.append(gzip.compress(raw[i:i + chunk], compresslevel=levels[(i // chunk) % len(levels)], mtime=0))
        return b"".join(parts)

    @staticmethod
    def _leak_task_dir(stage, rel, tid, t0=1792800000):
        pdir = stage / rel
        pdir.mkdir(parents=True)
        mb = 1048576
        write_csv(pdir / "cpu_sched.csv", "epoch,jboss_cpu_cores", [(t0 + s, 0.25) for s in (0, 10, 20, 30)])
        write_csv(pdir / "cli_jvm.csv", "epoch,cli_ok,heap_used,heap_committed,heap_max",
                  [(t0 + s, 1, 200 * mb, 512 * mb, 512 * mb) for s in (0, 10, 20, 30)])
        write_csv(pdir / "perf_meta.csv", "category,key,value", [("perf", "utc_offset", "+0900"), ("container", "log_id", tid)])
        return pdir

    @staticmethod
    def _build_streaming_hprof(path, filler, cache_size, holder_size, slots_len, member_chunk=0):
        """static フィールドがコレクション・配列を保持するヒープダンプ。filler 個の長さ 0 の int[] を足してオブジェクト数を増やす
        (2,500,000 個を超えるとストリーミング解析になる)。CACHE (static → HashMap)、INSTANCE.orders (static → 保持クラス → ArrayList)、
        SLOTS (static → Object[])。"""
        strings = {}
        def sid(text):
            if text not in strings:
                strings[text] = len(strings) + 1
            return strings[text]
        nxt = [0x1000]
        def oid():
            v = nxt[0]
            nxt[0] += 8
            return v
        loads = []
        def reg(name):
            cid = oid()
            loads.append((len(loads) + 1, cid, sid(name)))
            return cid
        c_obj = reg("java/lang/Object")
        c_hashmap = reg("java/util/HashMap")
        c_alist = reg("java/util/ArrayList")
        c_cache = reg("com/example/order/OrderCache")
        c_holder = reg("com/example/order/OrderHolder")
        c_obj_arr = reg("[Ljava/lang/Object;")
        hmap_id, holder_id, alist_id, slots_id = oid(), oid(), oid(), oid()
        parts = [b"\x05" + struct.pack(">Q", c_cache)]
        def class_dump(cid, sup, inst_size, statics, fields):
            buf = bytearray(b"\x20" + struct.pack(">QIQQ", cid, 0, sup, 0) + struct.pack(">QQQQI", 0, 0, 0, 0, inst_size))
            buf += struct.pack(">H", 0) + struct.pack(">H", len(statics))
            for fn, ft, fv in statics:
                buf += struct.pack(">QB", sid(fn), ft) + fv
            buf += struct.pack(">H", len(fields))
            for fn, ft in fields:
                buf += struct.pack(">QB", sid(fn), ft)
            parts.append(bytes(buf))
        class_dump(c_obj, 0, 0, [], [])
        class_dump(c_hashmap, c_obj, 12, [], [("table", 2), ("size", 10)])
        class_dump(c_alist, c_obj, 12, [], [("elementData", 2), ("size", 10)])
        class_dump(c_cache, c_obj, 0, [("CACHE", 2, struct.pack(">Q", hmap_id)), ("INSTANCE", 2, struct.pack(">Q", holder_id)),
                                       ("SLOTS", 2, struct.pack(">Q", slots_id))], [])
        class_dump(c_holder, c_obj, 8, [], [("orders", 2)])
        parts.append(b"\x21" + struct.pack(">QIQI", hmap_id, 0, c_hashmap, 12) + struct.pack(">QI", 0, cache_size))
        parts.append(b"\x21" + struct.pack(">QIQI", holder_id, 0, c_holder, 8) + struct.pack(">Q", alist_id))
        parts.append(b"\x21" + struct.pack(">QIQI", alist_id, 0, c_alist, 12) + struct.pack(">QI", 0, holder_size))
        parts.append(b"\x22" + struct.pack(">QIIQ", slots_id, 0, slots_len, c_obj_arr) + b"\x00" * (8 * slots_len))
        base = nxt[0]
        pack = struct.Struct(">BQIIB").pack
        parts.append(b"".join(pack(0x23, base + 8 * i, 0, 0, 10) for i in range(filler)))
        out = bytearray(b"JAVA PROFILE 1.0.2\x00" + struct.pack(">IQ", 8, 1797242700000))
        def rec(tag, body):
            out.extend(bytes([tag]) + struct.pack(">II", 0, len(body)))
            out.extend(body)
        for text, s_id in strings.items():
            rec(0x01, struct.pack(">Q", s_id) + text.encode("utf-8"))
        for ser, cid, nsid in loads:
            rec(0x02, struct.pack(">IQIQ", ser, cid, 0, nsid))
        rec(0x1C, b"".join(parts))
        rec(0x2C, b"")
        raw = bytes(out)
        Path(path).write_bytes(ReportOverview._gzip_members(raw, member_chunk) if member_chunk else raw)

    @staticmethod
    def _cell_in_row(sheet, row_text, header_text, start_marker=None, end_marker=None):
        """sheet (read_sheets の 1 シート) から、row_text を持つ行の header_text 列の値を返す (セルが無ければ None)。"""
        import re as _re
        def split(ref):
            m = _re.match(r"([A-Z]+)(\d+)$", ref)
            return m.group(1), int(m.group(2))
        rows = {}
        for ref, val in sheet.items():
            col, row = split(ref)
            rows.setdefault(row, {})[col] = val
        order = sorted(rows)
        lo, hi = order[0], order[-1]
        if start_marker is not None:
            lo = min(r for r in order if any(start_marker in v for v in rows[r].values()))
            if end_marker is not None:
                hi = min([r for r in order if r > lo and any(end_marker in v for v in rows[r].values())] + [hi + 1]) - 1
        hcol = None
        for r in order:
            if lo <= r <= hi:
                for c, v in rows[r].items():
                    if v == header_text:
                        hcol = c
        assert hcol is not None, "header not found: " + header_text
        for r in order:
            if lo <= r <= hi and row_text in rows[r].values():
                return rows[r].get(hcol)
        raise AssertionError("row not found: " + row_text)

    @staticmethod
    def _histo_text(rows, include_module=True):
        """Format OpenJDK GC.class_histogram output."""
        lines = [
            " num     #instances         #bytes  class name (module)" if include_module else " num     #instances         #bytes  class name",
            "-------------------------------------------------------",
        ]
        total_inst = 0
        total_bytes = 0
        for idx, (inst, nbytes, cname, mod) in enumerate(rows, 1):
            total_inst += inst
            total_bytes += nbytes
            suffix = f" ({mod})" if (include_module and mod) else ""
            lines.append(f"{idx:4d}: {inst:13d} {nbytes:14d}  {cname}{suffix}")
        lines.append(f"Total {total_inst:13d} {total_bytes:14d}")
        return "\n".join(lines) + "\n"

    @staticmethod
    def _snapshot_meta(path, phase, second, *, start="1284", trial="load-A", mode="live"):
        kind = "histogram" if path.name.endswith(".txt") else "hprof"
        captured = datetime.fromtimestamp(1797242400 + second, timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        fields = dict(schema="1", task_id="task-test", container_id="container-test",
                      boot_id="boot-test", pid="721", jvm_start_ticks=start,
                      trial_id=trial, phase=phase, kind=kind, mode=mode, capture_utc=captured)
        path.with_name(path.name + ".meta.tsv").write_text(
            "".join(f"{key}\t{val}\n" for key, val in fields.items()), encoding="utf-8")

    def _mark_phases(self, folder):
        for path in folder.rglob("*"):
            if not path.is_file() or not path.name.endswith((".txt", ".hprof", ".hprof.gz")):
                continue
            for phase, sec in (("before", 0), ("after", 300)):
                if phase in path.name:
                    self._snapshot_meta(path, phase, sec)

    def test_3120_memory_leak_analysis_end_to_end_and_selective_containers(self):
        """3.12.0: -MemoryLeakAnalysis analyzes histogram + HPROF (.hprof / .hprof.gz) with flexible before/after
        filename order, outputs メモリリーク分析 ONLY for containers with target files, integrates with summary,
        comparison summary (-SummaryFrom roundtrip), and item guide (0 missing items), and outputs nothing when OFF."""
        root = self.out.parent / "leak3120_e2e"
        stage = root / "stage"
        p_leak = stage / "front/logs/intra-web/mid/leak01/perf"
        p_clean = stage / "back/logs/intra-api/mid/clean02/perf"
        p_leak.mkdir(parents=True)
        p_clean.mkdir(parents=True)
        t0 = 1792800000
        mb = 1048576
        for pdir, tid in ((p_leak, "leak01"), (p_clean, "clean02")):
            write_csv(pdir / "cpu_sched.csv", "epoch,jboss_cpu_cores", [(t0 + s, 0.25) for s in (0, 10, 20, 30)])
            write_csv(pdir / "cli_jvm.csv", "epoch,cli_ok,heap_used,heap_committed,heap_max",
                      [(t0 + s, 1, 200 * mb, 512 * mb, 512 * mb) for s in (0, 10, 20, 30)])
            write_csv(pdir / "perf_meta.csv", "category,key,value", [
                ("perf", "utc_offset", "+0900"),
                ("container", "log_id", tid),
            ])

        # Swapped before/after filename orders + duplicate ClassLoader rows in after + .hprof.gz on leak01 ONLY
        histo_before = self._histo_text([
            (120, 520000, "[B", "java.base@21.0.1"),
            (50, 1600, "com.example.order.OrderPayload", ""),
            (40, 2560, "java.util.HashMap$Node", "java.base@21.0.1"),
            (200, 16000, "java.lang.String", "java.base@21.0.1"),
        ])
        histo_after = self._histo_text([
            (1400, 12800000, "[B", "java.base@21.0.1"),
            (450, 14400, "com.example.order.OrderPayload", ""),
            (200, 6400, "com.example.order.OrderPayload", ""),
            (650, 41600, "java.util.HashMap$Node", "java.base@21.0.1"),
            (210, 16800, "java.lang.String", "java.base@21.0.1"),
            (15, 720, "com.example.order.OrderPayload$InnerItem", ""),
        ])
        (p_leak / "before_heap_histogram_20261214_100000.txt").write_text(histo_before, encoding="utf-8")
        (p_leak / "heap_histogram_20261214_100500_after.txt").write_text(histo_after, encoding="utf-8")
        self._build_hprof(p_leak / "before_heap_20261214_100000.hprof", ts_ms=1797242400000, payload_count=50)
        self._build_hprof(p_leak / "heap_20261214_100500_after.hprof.gz", ts_ms=1797242700000, payload_count=650,
                          extra_duplicate_loader=True, gzip_out=True)

        self._mark_phases(p_leak)

        # Pack into a zip to also verify zip extraction skips/includes .hprof based on -MemoryLeakAnalysis
        zip_in = root / "perf_bundle.zip"
        with ZipFile(zip_in, "w") as zf:
            for f in sorted(stage.rglob("*")):
                if f.is_file():
                    zf.write(f, f.relative_to(stage).as_posix())

        # 1) OFF (default): neither book gets メモリリーク分析, summary & guide stay clean
        out_off = root / "out_off"
        stdout_off = run_report("-InputPath", zip_in, "-OutputPath", out_off, "-UseRecordedTime", "-NoPremise")
        self.assertNotIn("説明の無い項目", stdout_off)
        self.assertNotIn("メモリリーク分析", stdout_off)
        b_leak_off = next(out_off.rglob("*leak01.xlsx"))
        b_clean_off = next(out_off.rglob("*clean02.xlsx"))
        s_leak_off = read_sheets(b_leak_off)
        s_clean_off = read_sheets(b_clean_off)
        self.assertNotIn("メモリリーク分析", s_leak_off)
        self.assertNotIn("メモリリーク分析", s_clean_off)
        self.assertNotIn("メモリリーク分析結果", "\n".join(s_leak_off["サマリー"].values()))
        cmp_off = read_sheets(next(out_off.rglob("perf_summary_*.xlsx")))
        self.assertNotIn("メモリリーク分析結果", "\n".join(cmp_off["サマリー"].values()))
        gd_off_txt = "\n".join(v for sh in read_sheets(next(out_off.rglob("perf_item_guide_*.xlsx"))).values() for v in sh.values())
        self.assertNotIn("メモリリーク分析", gd_off_txt)

        # 2) ON (-MemoryLeakAnalysis): ONLY leak01 gets メモリリーク分析, clean02 omits it cleanly
        out_on = root / "out_on"
        stdout_on = run_report("-InputPath", zip_in, "-OutputPath", out_on, "-UseRecordedTime", "-NoPremise", "-MemoryLeakAnalysis")
        self.assertNotIn("説明の無い項目", stdout_on)
        b_leak_on = next(out_on.rglob("*leak01.xlsx"))
        b_clean_on = next(out_on.rglob("*clean02.xlsx"))
        s_leak_on = read_sheets(b_leak_on)
        s_clean_on = read_sheets(b_clean_on)
        self.assertIn("メモリリーク分析", s_leak_on)
        self.assertNotIn("メモリリーク分析", s_clean_on)

        # Check style count invariant (<cellXfs count="34">)
        with ZipFile(b_leak_on) as zf:
            styles_xml = zf.read("xl/styles.xml").decode("utf-8")
        self.assertIn('<cellXfs count="34">', styles_xml)

        leak_sheet = s_leak_on["メモリリーク分析"]
        leak_txt = "\n".join(leak_sheet.values())
        self.assertIn("■ リーク疑い（高）", leak_txt)
        # Swapped before/after filenames properly paired
        self.assertIn("before_heap_histogram_20261214_100000.txt", leak_txt)
        self.assertIn("heap_histogram_20261214_100500_after.txt", leak_txt)
        self.assertIn("before_heap_20261214_100000.hprof", leak_txt)
        self.assertIn("heap_20261214_100500_after.hprof.gz", leak_txt)
        # Program / class identification & static retainer & GC root path
        self.assertIn("com.example.order.OrderCache", leak_txt)
        self.assertIn("com.example.order.OrderPayload", leak_txt)
        self.assertIn("[Static] com.example.order.OrderCache.CACHE", leak_txt)
        # ThreadLocal strong value retained while WeakReference referent is excluded from Dominator Tree (Section 7)
        self.assertIn("ThreadLocal$ThreadLocalMap$Entry.value", leak_txt)
        sec7_start = leak_txt.index("■ ヒープダンプ解析: 保持サイズ（Retained Size）上位・Static 保持元")
        sec7_end = leak_txt.index("■ ヒープダンプ解析: 増加クラスの参照元", sec7_start)
        sec7_txt = leak_txt[sec7_start:sec7_end]
        self.assertIn("com.example.order.SessionLeak", sec7_txt)
        self.assertNotIn("WeakCachedBlob", sec7_txt)
        self.assertNotIn("WEAK_HOLD", sec7_txt)
        # Oversized collection growth 50 -> 650 (+600)
        self.assertIn("java.util.HashMap", leak_txt)
        # Duplicate loaded class across 2 ClassLoaders detected in Section 9b
        self.assertIn("重複ロードクラス", leak_txt)
        self.assertIn("com.example.loader.AppClassLoader", leak_txt)

        # Summary & Legend integration on leak01
        sum_on_txt = "\n".join(s_leak_on["サマリー"].values())
        self.assertIn("メモリリーク分析結果（ヒストグラム・ヒープダンプ）", sum_on_txt)
        self.assertIn("メモリリーク分析", "\n".join(s_leak_on["凡例"].values()))

        # Comparison summary contains leak01 with container/service populated, NOT clean02
        cmp_on_path = next(out_on.rglob("perf_summary_*.xlsx"))
        cmp_on_txt = "\n".join(read_sheets(cmp_on_path)["サマリー"].values())
        self.assertIn("メモリリーク分析結果（対象コンテナ一覧）", cmp_on_txt)
        self.assertIn("leak01", cmp_on_txt)
        self.assertIn("■ リーク疑い（高）", cmp_on_txt)
        self.assertIn("com.example.order.OrderPayload", cmp_on_txt)

        # Item guide has 0 missing items and documents メモリリーク分析
        gd_on_txt = "\n".join(v for sh in read_sheets(next(out_on.rglob("perf_item_guide_*.xlsx"))).values() for v in sh.values())
        self.assertNotIn("説明はまだありません", gd_on_txt)
        self.assertIn("メモリリーク分析", gd_on_txt)
        self.assertIn("Retained Size", gd_on_txt)

        # -SummaryFrom rebuild preserves leak analysis summary table via customXml digest
        run_report("-SummaryFrom", out_on, "-SummaryAll", "-NoPremise")
        rebuilt_summaries = sorted(out_on.rglob("perf_summary_*.xlsx"), key=lambda p: p.stat().st_mtime)
        self.assertGreaterEqual(len(rebuilt_summaries), 2)
        rebuilt_txt = "\n".join(read_sheets(rebuilt_summaries[-1])["サマリー"].values())
        self.assertIn("メモリリーク分析結果（対象コンテナ一覧）", rebuilt_txt)
        self.assertIn("leak01", rebuilt_txt)
        self.assertIn("■ リーク疑い（高）", rebuilt_txt)

    def test_3120_memory_leak_analysis_edge_cases(self):
        """3.12.0: edge cases — timestamp-only HPROF pairing (reverse lexical names), reversed timestamp warning,
        single-side snapshot, healthy/no-growth baseline, and standalone leak-only perf/ directory without CSVs."""
        root = self.out.parent / "leak3120_edges"
        t0 = 1792800000
        mb = 1048576

        def mk_base(sub, tid):
            p = root / sub / "front/logs/intra-web/mid" / tid / "perf"
            p.mkdir(parents=True)
            write_csv(p / "cpu_sched.csv", "epoch,jboss_cpu_cores", [(t0, 0.1), (t0 + 10, 0.1)])
            write_csv(p / "cli_jvm.csv", "epoch,cli_ok,heap_used,heap_committed,heap_max",
                      [(t0, 1, 100 * mb, 512 * mb, 512 * mb), (t0 + 10, 1, 100 * mb, 512 * mb, 512 * mb)])
            write_csv(p / "perf_meta.csv", "category,key,value", [("perf", "utc_offset", "+0900")])
            return p

        # A. No before/after tokens; z_snap.hprof is OLDER than a_snap.hprof by HPROF header timestamp
        p_a = mk_base("case_a", "edgeA")
        self._build_hprof(p_a / "z_snap.hprof", ts_ms=1797242400000, payload_count=20)
        self._build_hprof(p_a / "a_snap.hprof", ts_ms=1797242700000, payload_count=520)
        out_a = root / "out_a"
        run_report("-InputPath", root / "case_a", "-OutputPath", out_a, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis", "-TrustLeakSnapshots")
        s_a = read_sheets(next(out_a.rglob("perf_report_*.xlsx")))["メモリリーク分析"]
        txt_a = "\n".join(s_a.values())
        self.assertIn("z_snap.hprof", txt_a)
        self.assertIn("a_snap.hprof", txt_a)
        # Positive growth proves z_snap (20) was paired as BEFORE and a_snap (520) as AFTER
        self.assertIn("■ リーク疑い（高）", txt_a)

        # B. Reversed timestamps (before timestamp > after timestamp) -> emits warning
        p_b = mk_base("case_b", "edgeB")
        (p_b / "heap_histogram_before_20261214_110000.txt").write_text(self._histo_text([
            (100, 100000, "com.example.order.Item", ""),
        ]), encoding="utf-8")
        (p_b / "heap_histogram_after_20261214_100000.txt").write_text(self._histo_text([
            (900, 9000000, "com.example.order.Item", ""),
        ]), encoding="utf-8")
        out_b = root / "out_b"
        run_report("-InputPath", root / "case_b", "-OutputPath", out_b, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis")
        txt_b = "\n".join(read_sheets(next(out_b.rglob("perf_report_*.xlsx")))["メモリリーク分析"].values())
        self.assertIn("より新しいため", txt_b)
        self.assertNotIn("■ リーク疑い（高）", txt_b)

        # C. Single-side snapshot only (after only)
        p_c = mk_base("case_c", "edgeC")
        (p_c / "heap_histogram_after_20261214_100500.txt").write_text(self._histo_text([
            (500, 4000000, "com.example.order.SingleOnly", ""),
        ]), encoding="utf-8")
        out_c = root / "out_c"
        run_report("-InputPath", root / "case_c", "-OutputPath", out_c, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis")
        txt_c = "\n".join(read_sheets(next(out_c.rglob("perf_report_*.xlsx")))["メモリリーク分析"].values())
        self.assertIn("単一時点分析（前後比較なし）", txt_c)
        self.assertIn("片側のスナップショットのみのため", txt_c)
        self.assertIn("com.example.order.SingleOnly", txt_c)

        # D. Healthy / no-growth baseline -> ○ 顕著な増加なし
        p_d = mk_base("case_d", "edgeD")
        same_h = self._histo_text([
            (100, 200000, "com.example.order.Steady", ""),
            (500, 500000, "[B", "java.base@21.0.1"),
        ])
        (p_d / "heap_histogram_before_20261214_100000.txt").write_text(same_h, encoding="utf-8")
        (p_d / "heap_histogram_after_20261214_100500.txt").write_text(same_h, encoding="utf-8")
        self._mark_phases(p_d)
        out_d = root / "out_d"
        run_report("-InputPath", root / "case_d", "-OutputPath", out_d, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis")
        s_d = read_sheets(next(out_d.rglob("perf_report_*.xlsx")))
        self.assertIn("○ 顕著な増加なし", "\n".join(s_d["メモリリーク分析"].values()))
        self.assertNotIn("■ リーク疑い（高）", "\n".join(s_d["サマリー"].values()))

        # E. Standalone leak-only perf/ directory (no CSVs at all)
        p_e = root / "case_e/back/logs/sf-api/mid/edgeE/perf"
        p_e.mkdir(parents=True)
        (p_e / "before_histo_20261214_100000.txt").write_text(self._histo_text([
            (50, 50000, "com.example.sf.SyncBuffer", ""),
        ]), encoding="utf-8")
        (p_e / "after_histo_20261214_100500.txt").write_text(self._histo_text([
            (2500, 8500000, "com.example.sf.SyncBuffer", ""),
        ]), encoding="utf-8")
        out_e = root / "out_e"
        run_report("-InputPath", root / "case_e", "-OutputPath", out_e, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis")
        s_e = read_sheets(next(out_e.rglob("perf_report_*.xlsx")))
        self.assertIn("メモリリーク分析", s_e)
        self.assertIn("com.example.sf.SyncBuffer", "\n".join(s_e["メモリリーク分析"].values()))

    def test_3121_memory_leak_single_source_and_before_only_and_split_dirs(self):
        """Verify before-only single HPROF analysis completeness, dynamic single-source wording
        (histogram-only / hprof-only) with item guide parity, and split perf/ + perf/leak/ placement."""
        root = self.out.parent / "leak3121_edges"
        t0 = 1792800000
        mb = 1048576

        def mk_base(sub, tid):
            p = root / sub / "front/logs/intra-web/mid" / tid / "perf"
            p.mkdir(parents=True)
            write_csv(p / "cpu_sched.csv", "epoch,jboss_cpu_cores", [(t0, 0.1), (t0 + 10, 0.1)])
            write_csv(p / "cli_jvm.csv", "epoch,cli_ok,heap_used,heap_committed,heap_max",
                      [(t0, 1, 100 * mb, 512 * mb, 512 * mb), (t0 + 10, 1, 100 * mb, 512 * mb, 512 * mb)])
            write_csv(p / "perf_meta.csv", "category,key,value", [
                ("perf", "utc_offset", "+0900"),
                ("container", "log_id", tid),
            ])
            return p

        def row_map(sheet_cells):
            rows = {}
            for ref, val in sheet_cells.items():
                i = 0
                while i < len(ref) and ref[i].isalpha():
                    i += 1
                col = ref[:i]
                rnum = int(ref[i:])
                rows.setdefault(rnum, {})[col] = val
            return rows

        # F. Before-only single HPROF (no after, no histogram) with duplicate ClassLoader & non-static ThreadLocal HashMap
        p_f = mk_base("case_f", "edgeF")
        self._build_hprof(
            p_f / "before_heap_20261214_100000.hprof",
            ts_ms=1797242400000,
            payload_count=650,
            extra_duplicate_loader=True,
            non_static_col_size=1200,
        )
        out_f = root / "out_f"
        stdout_f = run_report("-InputPath", root / "case_f", "-OutputPath", out_f, "-UseRecordedTime", "-NoPremise", "-MemoryLeakAnalysis")
        self.assertNotIn("説明の無い項目", stdout_f)
        s_f = read_sheets(next(out_f.rglob("perf_report_*.xlsx")))
        leak_f = s_f["メモリリーク分析"]
        sum_f = s_f["サマリー"]
        leak_f_txt = "\n".join(leak_f.values())
        sum_f_txt = "\n".join(sum_f.values())
        # Dynamic wording for hprof-only single snapshot
        self.assertIn("メモリリーク分析結果（ヒープダンプ）", sum_f_txt)
        self.assertNotIn("メモリリーク分析結果（ヒストグラム・ヒープダンプ）", sum_f_txt)
        self.assertIn("ヒープダンプ分析（単一時点）で", sum_f_txt)
        self.assertIn("メモリリーク分析（ヒープダンプ単一時点）", leak_f_txt)
        self.assertIn("テスト前のヒープダンプから Leak Suspects レポート", leak_f_txt)
        # Suspect table (Section 3) includes before-only ThreadLocal collection, ClassLoader duplicate, and class retained size
        sec3_start = leak_f_txt.index("■ メモリリーク疑い候補（プログラム・クラスファイル特定）")
        sec3_end = leak_f_txt.index("■ プログラム（ソースクラス）・パッケージ別 増加集計", sec3_start)
        sec3_txt = leak_f_txt[sec3_start:sec3_end]
        self.assertIn("ThreadLocal 保持", sec3_txt)
        self.assertIn("com.example.order.SessionLeak.items", sec3_txt)
        self.assertIn("ClassLoader 重複", sec3_txt)
        self.assertIn("コレクション要素数: 650 件", sec3_txt)
        # Section 5 retains '[保持サイズ: ... MB]' annotation for before-only HPROF
        sec5_start = leak_f_txt.index("■ クラス別ヒストグラム 前後比較（アプリ・業務 / ミドルウェア上位）")
        sec5_end = leak_f_txt.index("■ クラス別ヒストグラム 前後比較（全クラス 増加量上位）", sec5_start)
        self.assertIn("[保持サイズ:", leak_f_txt[sec5_start:sec5_end])
        # Section 7 places before-only Retained Size in Before column (E) with occupancy rate (H) populated and After (F) empty
        rows_f = row_map(leak_f)
        sec7_header_r = next(r for r, cols in rows_f.items() if cols.get("A") == "順位" and cols.get("D") == "保持元オブジェクト / Static フィールド")
        found_static_row = False
        found_dom_row = False
        for r in range(sec7_header_r + 1, sec7_header_r + 25):
            cols = rows_f.get(r, {})
            if not cols or str(cols.get("A", "")).startswith("■"):
                break
            name = cols.get("D", "")
            if "[Static] com.example.order.OrderCache.CACHE" in name:
                found_static_row = True
                self.assertTrue(cols.get("E", "") != "", "before-only static retainer should populate Before column E")
                self.assertEqual(cols.get("F", ""), "", "before-only static retainer should leave After column F empty")
                self.assertTrue(cols.get("H", "") != "", "before-only static retainer should populate occupancy rate column H")
            elif "SessionLeak" in name:
                found_dom_row = True
                self.assertTrue(cols.get("E", "") != "", "before-only dominator should populate Before column E")
                self.assertEqual(cols.get("F", ""), "", "before-only dominator should leave After column F empty")
                self.assertTrue(cols.get("H", "") != "", "before-only dominator should populate occupancy rate column H")
        self.assertTrue(found_static_row)
        self.assertTrue(found_dom_row)
        # Section 9b places before-only ClassLoader count in Before column (E), leaving After (F) empty
        sec9b_header_r = next(r for r, cols in rows_f.items() if cols.get("A") == "順位" and cols.get("D") == "ClassLoader / 重複クラス名")
        found_cl_row = False
        for r in range(sec9b_header_r + 1, sec9b_header_r + 20):
            cols = rows_f.get(r, {})
            if not cols or str(cols.get("A", "")).startswith("■"):
                break
            if cols.get("B") == "ClassLoader" and "AppClassLoader" in cols.get("D", ""):
                found_cl_row = True
                self.assertTrue(cols.get("E", "") != "", "before-only ClassLoader should populate Before column E")
                self.assertEqual(cols.get("F", ""), "", "before-only ClassLoader should leave After column F empty")
        self.assertTrue(found_cl_row)
        # Item guide matches dynamic summary title without missing descriptions
        gd_f_txt = "\n".join(v for sh in read_sheets(next(out_f.rglob("perf_item_guide_*.xlsx"))).values() for v in sh.values())
        self.assertNotIn("説明はまだありません", gd_f_txt)

        # G. Histogram-only before/after pair with high suspect: wording excludes HPROF-only phrasing
        p_g = mk_base("case_g", "edgeG")
        (p_g / "before_histo_20261214_100000.txt").write_text(self._histo_text([
            (50, 50000, "com.example.order.HistoOnlyLeak", ""),
        ]), encoding="utf-8")
        (p_g / "after_histo_20261214_100500.txt").write_text(self._histo_text([
            (3000, 12500000, "com.example.order.HistoOnlyLeak", ""),
        ]), encoding="utf-8")
        self._mark_phases(p_g)
        out_g = root / "out_g"
        stdout_g = run_report("-InputPath", root / "case_g", "-OutputPath", out_g, "-UseRecordedTime", "-NoPremise", "-MemoryLeakAnalysis")
        self.assertNotIn("説明の無い項目", stdout_g)
        s_g = read_sheets(next(out_g.rglob("perf_report_*.xlsx")))
        sum_g_txt = "\n".join(s_g["サマリー"].values())
        leak_g_txt = "\n".join(s_g["メモリリーク分析"].values())
        self.assertIn("メモリリーク分析結果（ヒストグラム）", sum_g_txt)
        self.assertNotIn("メモリリーク分析結果（ヒストグラム・ヒープダンプ）", sum_g_txt)
        self.assertIn("ヒストグラム分析でメモリリーク疑い（高）を検出しました", sum_g_txt)
        self.assertNotIn("保持元参照経路 (GC ルート経路) と解放漏れ", sum_g_txt)
        self.assertIn("GC.heap_dump を取得", sum_g_txt)
        self.assertIn("メモリリーク分析（ヒストグラム前後比較）", leak_g_txt)
        self.assertNotIn("■ ヒープダンプ解析:", leak_g_txt)
        gd_g_txt = "\n".join(v for sh in read_sheets(next(out_g.rglob("perf_item_guide_*.xlsx"))).values() for v in sh.values())
        self.assertNotIn("説明はまだありません", gd_g_txt)

        # H1. Split placement with CSVs: .txt directly in perf/ and .hprof in perf/leak/ (+ decoy .txt in perf/leak/ ignored)
        p_h1 = mk_base("case_h1", "edgeH1")
        (p_h1 / "leak").mkdir()
        (p_h1 / "before_histo_20261214_100000.txt").write_text(self._histo_text([
            (50, 1600, "com.example.order.OrderPayload", ""),
        ]), encoding="utf-8")
        (p_h1 / "after_histo_20261214_100500.txt").write_text(self._histo_text([
            (650, 20800, "com.example.order.OrderPayload", ""),
        ]), encoding="utf-8")
        (p_h1 / "leak" / "decoy_histo_20261214_101000.txt").write_text(self._histo_text([
            (9999, 9999999, "com.example.order.DecoyShouldNotLoad", ""),
        ]), encoding="utf-8")
        self._build_hprof(p_h1 / "leak" / "before_heap_20261214_100000.hprof", ts_ms=1797242400000, payload_count=50)
        self._build_hprof(p_h1 / "leak" / "after_heap_20261214_100500.hprof", ts_ms=1797242700000, payload_count=650)
        self._mark_phases(p_h1)
        out_h1 = root / "out_h1"
        run_report("-InputPath", root / "case_h1", "-OutputPath", out_h1, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis")
        reports_h1 = list(out_h1.rglob("perf_report_*.xlsx"))
        self.assertEqual(len(reports_h1), 1)
        s_h1 = read_sheets(reports_h1[0])
        leak_h1_txt = "\n".join(s_h1["メモリリーク分析"].values())
        self.assertIn("before_histo_20261214_100000.txt", leak_h1_txt)
        self.assertIn("leak/before_heap_20261214_100000.hprof", leak_h1_txt)
        self.assertIn("leak/after_heap_20261214_100500.hprof", leak_h1_txt)
        self.assertIn("参考（比較対象外）", leak_h1_txt)
        self.assertIn("leak/decoy_histo_20261214_101000.txt", leak_h1_txt)
        self.assertNotIn("DecoyShouldNotLoad", leak_h1_txt)
        self.assertIn("メモリリーク分析結果（ヒストグラム・ヒープダンプ）", "\n".join(s_h1["サマリー"].values()))

        # H2. CSV-less standalone perf/ with split placement: .hprof directly in perf/ and .txt in perf/leak/ -> single report
        p_h2 = root / "case_h2/back/logs/sf-api/mid/edgeH2/perf"
        (p_h2 / "leak").mkdir(parents=True)
        self._build_hprof(p_h2 / "before_heap_20261214_100000.hprof", ts_ms=1797242400000, payload_count=50)
        self._build_hprof(p_h2 / "after_heap_20261214_100500.hprof", ts_ms=1797242700000, payload_count=650)
        (p_h2 / "leak" / "before_histo_20261214_100000.txt").write_text(self._histo_text([
            (50, 1600, "com.example.order.OrderPayload", ""),
        ]), encoding="utf-8")
        (p_h2 / "leak" / "after_histo_20261214_100500.txt").write_text(self._histo_text([
            (650, 20800, "com.example.order.OrderPayload", ""),
        ]), encoding="utf-8")
        self._mark_phases(p_h2)
        out_h2 = root / "out_h2"
        run_report("-InputPath", root / "case_h2", "-OutputPath", out_h2, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis")
        reports_h2 = list(out_h2.rglob("perf_report_*.xlsx"))
        self.assertEqual(len(reports_h2), 1, f"expected single merged report, got {reports_h2}")
        leak_h2_txt = "\n".join(read_sheets(reports_h2[0])["メモリリーク分析"].values())
        self.assertIn("before_heap_20261214_100000.hprof", leak_h2_txt)
        self.assertIn("leak/before_histo_20261214_100000.txt", leak_h2_txt)
        self.assertIn("leak/after_histo_20261214_100500.txt", leak_h2_txt)
        self.assertIn("■ リーク疑い（高）", leak_h2_txt)


    def test_3121_leak_comparison_contract(self):
        root = self.out.parent / "contract"
        bad_total = self._histo_text([(1, 16, "com.example.Tiny", "")]).replace("16\n", "17\n")
        hi = self._histo_text([(1500, 16 * 1048576, "com.example.Payload", "")])
        lo = self._histo_text([(1, 16, "com.example.Tiny", "")])
        cases = {
            "broken": (lo.rsplit("Total", 1)[0], hi, {}),
            "total": (bad_total, hi, {}),
            "restart": (lo, hi, {"start": "12345"}),
            "allmode": (lo, hi, {"mode": "all"}),
            "trialmix": (lo, hi, {"trial": "other"}),
            "verified": (lo, hi, {}),
            "reference": (hi, hi, {}),
        }
        for tid, (before, after, after_meta) in cases.items():
            p = root / "front/logs/intra-web/mid" / tid / "perf"
            p.mkdir(parents=True)
            b = p / "before.txt"
            a = p / "after.txt"
            if tid == "verified":
                (p / "leak").mkdir()
                a = p / "leak" / "after.txt"
            b.write_text("721:\n" + before, encoding="utf-8")
            a.write_text(after, encoding="utf-8")
            self._snapshot_meta(b, "before", 0)
            self._snapshot_meta(a, "after", 300, **after_meta)
            if tid == "reference":
                old = p / "before.hprof"
                self._build_hprof(old, ts_ms=1797242400000, payload_count=3000)
                self._snapshot_meta(old, "before", 0)
        p = root / "front/logs/intra-web/mid/legacy/perf"
        p.mkdir(parents=True)
        (p / "before_20261214_120000.txt").write_text(lo, encoding="utf-8")
        (p / "taken_20261214_100000.txt").write_text(hi, encoding="utf-8")
        target = root.parent / "contract-out"
        run_report("-InputPath", root, "-OutputPath", target, "-MemoryLeakAnalysis", "-NoItemGuide", "-NoPremise")
        books = {k: next(target.rglob(f"perf_report_*_{k}.xlsx")) for k in (*cases, "legacy")}
        for tid, msg in [
            ("broken", "Total 行が見つかりません"),
            ("total", "Total 行がクラス行の合計と一致しません"),
            ("restart", "取得元・JVM起動"),
            ("allmode", "採取条件"),
            ("trialmix", "試験ID"),
            ("legacy", "より新しいため"),
        ]:
            cells = read_sheets(books[tid])["メモリリーク分析"].values()
            txt = "\n".join(cells)
            self.assertIn(msg, txt, tid)
            self.assertNotIn("■ リーク疑い（高）", txt, tid)
        verified = "\n".join(read_sheets(books["verified"])["メモリリーク分析"].values())
        self.assertIn("leak/after.txt", verified)
        self.assertIn("■ リーク疑い（高）", verified)
        reference = "\n".join(read_sheets(books["reference"])["メモリリーク分析"].values())
        self.assertIn("参考資料として分離", reference)
        self.assertIn("○ 顕著な増加なし", reference)
        section = reference.split("■ メモリリーク疑い候補", 1)[1].split("\n■ ", 1)[0]
        self.assertNotIn("OrderCache.CACHE", section)
        # Explicit trust cannot override a reversed, known chronology.
        legacy_target = root.parent / "contract-legacy"
        run_report("-InputPath", p, "-OutputPath", legacy_target, "-MemoryLeakAnalysis",
                   "-TrustLeakSnapshots", "-NoItemGuide", "-NoPremise")
        legacy = "\n".join(read_sheets(next(legacy_target.rglob("perf_report_*.xlsx")))["メモリリーク分析"].values())
        self.assertNotIn("■ リーク疑い（高）", legacy)
        self.assertIn("より新しいため", legacy)

    def test_3121_leak_mixed_graph_does_not_invent_retained_delta(self):
        root = self.out.parent / "mode-transition"
        p = root / "front/logs/intra-web/mid/task-mode/perf"
        p.mkdir(parents=True)
        a = p / "after.hprof"
        self._build_hprof(a, ts_ms=1797242700000, payload_count=3000)
        raw = bytearray(a.read_bytes()[:-9])   # insert segment before HEAP_DUMP_END
        struct.pack_into(">Q", raw, 23, 1797242400000)
        b = p / "before.hprof"
        extra = 2500001
        with b.open("wb") as f:
            f.write(raw)
            f.write(struct.pack(">BII", 0x1C, 0, 18 * extra))
            buffer_len = 4096
            buf = bytearray(18 * buffer_len)
            for base in range(0, extra, buffer_len):
                n = min(buffer_len, extra - base)
                for j in range(n):
                    struct.pack_into(">BQ I I B", buf, j * 18, 0x23, 0x100000 + (base + j) * 8, 0, 0, 8)
                f.write(memoryview(buf)[:18 * n])
            f.write(struct.pack(">BII", 0x2C, 0, 0))
        self._snapshot_meta(b, "before", 0)
        self._snapshot_meta(a, "after", 300)
        out = root.parent / "mode-out"
        run_report("-InputPath", root, "-OutputPath", out, "-MemoryLeakAnalysis", "-NoItemGuide", "-NoPremise")
        leak = "\n".join(read_sheets(next(out.rglob("perf_report_*.xlsx")))["メモリリーク分析"].values())
        self.assertIn("コレクション増分は未計測", leak)
        self.assertNotIn("■ リーク疑い（高）", leak)
        self.assertNotIn("0 → 3,000 件", leak)

    @unittest.skipUnless(shutil.which("tar") or os.name == "nt", "requires a local tar implementation")
    def test_3121_leak_sibling_pack_keeps_archive_only_evidence(self):
        root = self.out.parent / "sibling"
        p = root / "front/logs/intra-web/mid/task-tar/perf"
        p.mkdir(parents=True)
        meta = [("perf", "utc_offset", "+0900"), ("container", "log_id", "task-tar")]
        write_csv(p / "perf_meta.csv", "category,key,value", meta)
        staged = root.parent / "staged-perf"
        staged.mkdir()
        write_csv(staged / "perf_meta.csv", "category,key,value", meta)
        (staged / "after.txt").write_text(self._histo_text([(101, 10000, "com.example.ArchivedOnly", "")]), encoding="utf-8")
        with tarfile.open(p.parent / "perf_task-tar_20261214_123456.tar.gz", "w:gz") as f:
            f.add(staged, arcname="perf")
        out = root.parent / "sibling-out"
        run_report("-InputPath", root, "-OutputPath", out, "-MemoryLeakAnalysis", "-NoItemGuide", "-NoPremise")
        with_leak = [read_sheets(f) for f in out.rglob("perf_report_*.xlsx")]
        self.assertTrue(any("com.example.ArchivedOnly" in "\n".join(d.get("メモリリーク分析", {}).values()) for d in with_leak))
        # Exact diagnostic duplicates are still skipped, avoiding duplicate reports.
        shutil.copy2(staged / "after.txt", p / "after.txt")
        out2 = root.parent / "sibling-dup"
        run_report("-InputPath", root, "-OutputPath", out2, "-MemoryLeakAnalysis", "-NoItemGuide", "-NoPremise")
        self.assertEqual(1, len(list(out2.rglob("perf_report_*.xlsx"))))

    def test_3122_hprof_multi_member_gzip(self):
        """3.12.6 (JMC-01、PR #6 の 3.12.1 から移植): jcmd -gz の複数メンバー gzip (無圧縮メンバー内の偽の gzip ヘッダーを含む) を
        PowerShell 5.1 でも最後まで読み、static HashMap の増加を検出する。途中で切れた・HEAP_DUMP_END の無い・
        ヘッダーだけのダンプは現行 main の実装どおり「読込不可」になる (JMC-02 は main 側で対応済み)。"""
        root = self.out.parent / "leak3122"
        stage = root / "stage"
        before_raw_path = root / "before_raw.hprof"
        root.mkdir(parents=True)
        self._build_hprof(before_raw_path, ts_ms=1797242400000, payload_count=50)
        after_raw_path = root / "after_raw.hprof"
        self._build_hprof(after_raw_path, ts_ms=1797242700000, payload_count=650)
        after_raw = after_raw_path.read_bytes()
        noend_path = root / "noend.hprof"
        self._build_hprof(noend_path, ts_ms=1797242700000, payload_count=650, end_record=False)
        decoy = b"\x01" + struct.pack(">II", 0, 8 + 4096) + struct.pack(">Q", 0x7FFFFFF0) + (b"\x1f\x8b\x08\x00\x00\x00\x00\x00\x00\xff" * 410)[:4096]
        hdr_len = len(b"JAVA PROFILE 1.0.2\x00") + 12
        after_decoy = after_raw[:hdr_len] + decoy + after_raw[hdr_len:]
        multi = self._gzip_members(after_decoy, 4096, levels=(0, 6, 0, 1))
        self.assertGreater(multi.count(b"\x1f\x8b\x08"), len(after_decoy) // 4096 + 5)
        cases = {
            "gzmulti01": ("heap_20261214_100500_after.hprof.gz", multi),
            "gztrunc02": ("heap_20261214_100500_after.hprof.gz", multi[: len(multi) * 6 // 10]),
            "rawtrunc03": ("heap_20261214_100500_after.hprof", after_raw[: len(after_raw) * 7 // 10]),
            "noend04": ("heap_20261214_100500_after.hprof", noend_path.read_bytes()),
            "hdronly05": ("heap_20261214_100500_after.hprof", after_raw[:hdr_len]),
        }
        for tid, (name, data) in cases.items():
            pdir = self._leak_task_dir(stage, f"front/logs/intra-web/mid/{tid}/perf", tid)
            shutil.copyfile(before_raw_path, pdir / "before_heap_20261214_100000.hprof")
            (pdir / name).write_bytes(data)
        out = root / "out"
        run_report("-InputPath", stage, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis")
        txt = {}
        for tid in cases:
            txt[tid] = "\n".join(read_sheets(next(out.rglob(f"*{tid}.xlsx")))["メモリリーク分析"].values())
        self.assertIn("■ リーク疑い（高）", txt["gzmulti01"])
        self.assertIn("[Static] com.example.order.OrderCache.CACHE", txt["gzmulti01"])
        self.assertNotIn("途中で切れています", txt["gzmulti01"])
        self.assertNotIn("読込不可", txt["gzmulti01"])
        for tid in ("gztrunc02", "rawtrunc03"):
            with self.subTest(case=tid, check="truncated"):
                self.assertIn("途中で切れています", txt[tid])
        with self.subTest(case="noend04", check="no-end-record"):
            self.assertIn("終端 0x2C がありません", txt["noend04"])
        with self.subTest(case="hdronly05", check="header-only"):
            self.assertIn("終端 0x2C がありません", txt["hdronly05"])
        for tid in ("gztrunc02", "rawtrunc03", "noend04", "hdronly05"):
            t = txt[tid]
            with self.subTest(case=tid, check="excluded"):
                self.assertIn("読込不可", t)
            with self.subTest(case=tid, check="no-high-from-partial"):
                self.assertNotIn("■ リーク疑い（高）", t)


    def test_3123_streaming_mode_static_retainers_and_no_misleading_zero(self):
        """3.12.6 (PR #6 の 3.12.1 から移植、JMC-05): オブジェクト数が 2,500,000 個を超えるストリーミング解析でも、static フィールドが直接・1 段先で
        保持するコレクション・配列の増加を検出し、「解析の制約」を明記する。テスト前 (詳細グラフ解析) とテスト後 (ストリーミング解析) の
        保持サイズは比べず、0 MB と表示しない。"""
        root = self.out.parent / "leak3123"
        stage = root / "stage"
        pdir = self._leak_task_dir(stage, "front/logs/intra-web/mid/stream01/perf", "stream01")
        self._build_streaming_hprof(pdir / "before_heap_20261214_100000.hprof", filler=0, cache_size=1000, holder_size=600, slots_len=600)
        self._build_streaming_hprof(pdir / "heap_20261214_100500_after.hprof.gz", filler=2600000, cache_size=130000,
                                    holder_size=50000, slots_len=5000, member_chunk=1048576)
        out = root / "out"
        run_report("-InputPath", stage, "-OutputPath", out, "-UseRecordedTime", "-NoItemGuide", "-NoPremise", "-MemoryLeakAnalysis")
        book = next(out.rglob("*stream01.xlsx"))
        sheet = read_sheets(book)["メモリリーク分析"]
        # NC-11: Build-Report のローカル変数 $t2 と大文字小文字だけ違う $T2 が衝突し、メモリリーク分析シートのタブ色が空 (rgb="") になっていた
        with self.subTest(check="tab-color"):
            with ZipFile(book) as zf:
                names = [s.get("name") for s in ET.fromstring(zf.read("xl/workbook.xml")).findall(".//m:sheet", NS)]
                sx = zf.read(f"xl/worksheets/sheet{names.index('メモリリーク分析') + 1}.xml").decode("utf-8")
            self.assertIn('<tabColor rgb="FF595959"/>', sx)
        t = "\n".join(sheet.values())
        with self.subTest(check="limitation"):
            self.assertIn("解析の制約", t)
            self.assertIn("保持サイズ (Retained Size)・Dominator Tree", t)
        with self.subTest(check="static-detected"):
            self.assertIn("■ リーク疑い（高）", t)
            self.assertIn("Static 保持コレクション（要素数）", t)
            self.assertIn("[Static] com.example.order.OrderCache.CACHE", t)
            self.assertIn("com.example.order.OrderHolder.orders", t)
            self.assertIn("com.example.order.OrderCache.SLOTS", t)
            # 「メモリリーク疑い候補」の行として出る (肥大化コレクション一覧に出るだけでは不十分)
            self.assertIn("[Static] com.example.order.OrderCache.CACHE (java.util.HashMap)", t)
            self.assertIn("com.example.order.OrderHolder.orders (java.util.ArrayList)", t)
            self.assertIn("[Static] com.example.order.OrderCache.SLOTS (java.lang.Object[])", t)
        # 片方だけストリーミング解析: 保持サイズを 0 やテスト前の値で埋めない (比較できないので空欄)
        import re as _re
        with self.subTest(check="no-misleading-retained"):
            self.assertIsNone(_re.search(r"保持サイズ: [0-9.,]+→0\.00 MB", t))
            sec9a = "■ 肥大化コレクション検出"
            self.assertIn(self._cell_in_row(sheet, "[Static] com.example.order.OrderCache.CACHE", "保持 (MB)", sec9a, "■ "), (None, ""))
            self.assertIn(self._cell_in_row(sheet, "com.example.order.OrderHolder.orders", "保持 (MB)", sec9a, "■ "), (None, ""))
        sec7 = "■ ヒープダンプ解析: 保持サイズ（Retained Size）上位・Static 保持元"
        if sec7 in t:
            after_cell = self._cell_in_row(sheet, "[Static] com.example.order.OrderCache.CACHE", "保持 後 (MB)", sec7, "■ ヒープダンプ解析: 増加クラスの参照元")
            delta_cell = self._cell_in_row(sheet, "[Static] com.example.order.OrderCache.CACHE", "保持増加 (MB)", sec7, "■ ヒープダンプ解析: 増加クラスの参照元")
            self.assertIn(after_cell, (None, ""))
            self.assertIn(delta_cell, (None, ""))

    def test_zzz_every_generated_workbook_loads_and_tab_colors_are_argb(self):
        """3.12.6 (NC-11、PR #6 の 3.12.1 から移植): このテストで作ったすべてのブック (.xlsx) の tabColor が ARGB 16 進 8 桁で、openpyxl で開けること。"""
        import re as _re
        books = sorted(self.out.parent.rglob("*.xlsx"))
        self.assertTrue(books)
        bad = []
        for b in books:
            with ZipFile(b) as zf:
                for n in zf.namelist():
                    if n.startswith("xl/worksheets/") and n.endswith(".xml"):
                        for v in _re.findall(r'<tabColor\b[^>]*\brgb="([^"]*)"', zf.read(n).decode("utf-8")):
                            if not _re.fullmatch(r"[0-9A-Fa-f]{8}", v):
                                bad.append(f"{b.name}:{n}:{v}")
        self.assertEqual([], bad[:20])
        try:
            import openpyxl
        except ImportError:
            self.skipTest("openpyxl が無いため読み込み確認を省略")
        failed = []
        for b in books:
            try:
                openpyxl.load_workbook(b, read_only=False).close()
            except Exception as ex:  # noqa: BLE001
                failed.append(f"{b.name}: {type(ex).__name__}: {ex}")
        self.assertEqual([], failed[:20])


if __name__ == "__main__":
    if len(sys.argv) > 1:
        SHELL = sys.argv.pop(1)
    unittest.main()
