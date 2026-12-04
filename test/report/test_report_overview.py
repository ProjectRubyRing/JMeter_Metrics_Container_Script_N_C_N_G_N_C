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
