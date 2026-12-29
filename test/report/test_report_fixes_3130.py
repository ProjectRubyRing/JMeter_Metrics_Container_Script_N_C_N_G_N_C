"""Regression tests for report 3.13.0 and 3.13.1: perf/ made by the lite collector (perf-metrics.sh whose version ends with -lite).

The lite collector is a separate implementation: other column names, cumulative cgroup counters, no epoch column, no cpu_env.csv
and only the subcommands start / status / stop. test/fixtures/perf_lite is a real output of 3.1.0-lite (WildFly 35 on Red Hat build
of OpenJDK 21), cut to 80 seconds, with neutral names. It keeps the defects of that version: cli_datasource.csv has only the
header line, and the heap_used_bytes column has the text "heap_used". test/fixtures/perf_lite_fixed is a real output of the script
after both were fixed on 2026-12-28 (the version text is still 3.1.0-lite), until JBoss was stopped with SIGTERM.
"""
from concurrent.futures import ThreadPoolExecutor
import csv
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile

import test_report_overview as report
from test_report_fixes_31213 import MISSING_IN_SENTENCE, STRAY_SPACE, hidden_texts, rows_of, text_of

ROOT = Path(__file__).resolve().parents[2]
FIXTURE = ROOT / 'test' / 'fixtures' / 'perf_lite'
FIXED = ROOT / 'test' / 'fixtures' / 'perf_lite_fixed'
TASK = '0f1e2d3c4b5a69788796a5b4c3d2e1f0'
# subcommands and settings that the lite collector does not have: the workbook must not tell the user to use them
NOT_IN_LITE = re.compile(r'perf-metrics\.sh (?:cpu-check|jfr-|pack|threaddump|heapdump)|PERF_(?:COLLECTORS|ENABLE_STATISTICS|CLI_ENABLE_DS_STATS|'
                         r'PROC_INTERVAL|NMT|JFR|THREADDUMP|PACK)|PREPEND_JAVA_OPTS|JBOSS_JAVA_SIZING|-ConvertJfr')
DS_HEADER = (FIXTURE / 'cli_datasource.csv').read_text(encoding='utf-8').strip()


def digest(path):
    with ZipFile(path) as book:
        return json.loads(ET.fromstring(book.read('customXml/item1.xml')).text)


def read_table(path):
    with path.open(encoding='utf-8', newline='') as source:
        rows = list(csv.reader(source))
    return rows[0], rows[1:]


def write_table(path, header, rows):
    with path.open('w', encoding='utf-8', newline='') as out:
        csv.writer(out, lineterminator='\n').writerows([header] + rows)


def set_column(path, name, values):
    """Replace a column (values = a list, or a function of the row number)."""
    header, rows = read_table(path)
    at = header.index(name)
    for i, row in enumerate(rows):
        row[at] = str(values(i) if callable(values) else values[i])
    write_table(path, header, rows)


def set_meta(perf, **values):
    path = perf / 'perf_meta.csv'
    text = path.read_text(encoding='utf-8')
    for key, value in values.items():
        category, name = key.split('__', 1)
        name = name.replace('__', '.').replace('_dash_', '-')
        text, n = re.subn(r'(?m)^%s,%s,".*"$' % (re.escape(category), re.escape(name)), '%s,%s,"%s"' % (category, name, value), text)
        assert n == 1, key
    path.write_text(text, encoding='utf-8', newline='')


def set_flag(perf, name, value, origin):
    path = perf / 'jvm_info.txt'
    text, n = re.subn(r'(?m)^(\s*\w+\s+%s\s+=).*(\{product\}) \{.*\}$' % name, r'\g<1> %s   \g<2> {%s}' % (value, origin), path.read_text(encoding='utf-8'))
    assert n == 1, name
    path.write_text(text, encoding='utf-8', newline='')


def column(sheet, label):
    """Values of a data sheet column (row 5 = the headings, data from row 7), top to bottom."""
    letters = [ref[:-1] for ref, value in sheet.items() if ref.endswith('5') and ref[:-1].isalpha() and value == label]
    assert len(letters) == 1, (label, letters)
    rows = rows_of(sheet)
    return [rows[r].get(letters[0], '') for r in sorted(rows) if r >= 7]


def source_name(sheet, label):
    """Row 6 (the CSV column or the formula) of a column."""
    letter = next(ref[:-1] for ref, value in sheet.items() if ref.endswith('5') and ref[:-1].isalpha() and value == label)
    return sheet[letter + '6']


def item(sheet, name):
    """Texts of the summary rows whose first cell is name."""
    return [' | '.join(str(v) for v in row.values()) for row in rows_of(sheet).values() if row.get('A') == name]


class LiteCollector(unittest.TestCase):
    """All cases are perf/ directories of one input, so the report runs only a few times."""

    @classmethod
    def setUpClass(cls):
        report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)
        work = tempfile.TemporaryDirectory()
        cls.addClassCleanup(work.cleanup)
        cls.root = Path(work.name)
        source = cls.root / 'in'

        def task(name, comp='front', service='intra-web', fixture=FIXTURE):
            perf = source / comp / 'logs' / service / 'mid' / name / 'perf'
            shutil.copytree(fixture, perf)
            meta = perf / 'perf_meta.csv'
            text = meta.read_text(encoding='utf-8').replace('/mnt/logs/front/logs/intra-web/mid/' + TASK, '/mnt/logs/%s/logs/%s/mid/%s' % (comp, service, name))
            text = text.replace('log_id,"%s"' % TASK, 'log_id,"%s"' % name).replace('service_name,"intra-web"', 'service_name,"%s"' % service)
            text = text.replace('component_name,"front"', 'component_name,"%s"' % comp).replace('component_role,"front"', 'component_role,"%s"' % comp)
            meta.write_text(text, encoding='utf-8', newline='')
            return perf

        task('plain')
        # a repaired collector: heap_used_bytes is a number, the datasources are listed (rows of one round 1 second apart),
        # 2 throttled periods, the process ID changes once, and the JBoss process ends before the collector
        perf = task('repaired', 'back')
        set_column(perf / 'cli_jvm.csv', 'heap_used_bytes', lambda i: 200000000 + i * 1000000)
        stamps = [row[0] for row in read_table(perf / 'cli_jvm.csv')[1]]
        rows = []
        for i, stamp in enumerate(stamps):
            late = stamp[:17] + '%02d' % (int(stamp[17:19]) + 1) + stamp[19:]
            rows.append([stamp, 'APP_JDS', 'xa', 'java:/jdbc/APP_JDS', 6 + i % 3, 8, 2 - i % 3, 14 - i % 3, 2, 20, 0, 0, 0, 80, 20, 1, 8, 0, 0])
            rows.append([late, 'INF_JDS', 'xa', 'java:/jdbc/INF_JDS', 1, 2, 1, 19, 'undefined', 20, 0, 0, 0, 5, 2, 0, 2, 0, 0])
        write_table(perf / 'cli_datasource.csv', DS_HEADER.split(','), rows)
        set_column(perf / 'cpu_sched.csv', 'cgroup_nr_periods', lambda i: 1000 + i * 50)
        set_column(perf / 'cpu_sched.csv', 'cgroup_nr_throttled', lambda i: 7 if i < 5 else 9)
        set_column(perf / 'cpu_sched.csv', 'cgroup_throttled_usec', lambda i: 5000 if i < 5 else 17500)
        set_column(perf / 'cpu_sched.csv', 'jboss_pid', lambda i: 193 if i < 10 else 877)
        with (perf / 'collector.log').open('a', encoding='utf-8', newline='') as log:
            log.write('2026-10-24T20:39:10+0900 WARN,JBoss CLI timed out: command=:read-resource\n'
                      'java.io.IOException: connection refused\n'
                      '2026-10-24T20:40:05+0900 ERROR,JBoss process exited: pid=877\n'
                      '2026-10-24T20:40:05+0900 ERROR,collector stopped abnormally: rc=1\n')
        # no metadata of the ECS task: the CPU share is unknown
        perf = task('noecs', service='inter-api')
        text = (perf / 'perf_meta.csv').read_text(encoding='utf-8')
        (perf / 'perf_meta.csv').write_text(''.join(line + '\n' for line in text.splitlines() if not line.startswith('ecs,')), encoding='utf-8', newline='')
        # ActiveProcessorCount already set, a CPU quota, and an initial heap that is smaller than the maximum
        perf = task('apcset', service='intra-api')
        text = (perf / 'jvm_info.txt').read_text(encoding='utf-8').replace('-Xms512m', '-Xms256m')
        (perf / 'jvm_info.txt').write_text(text, encoding='utf-8', newline='')
        set_flag(perf, 'InitialHeapSize', 256 * 1048576, 'command line')
        set_flag(perf, 'ActiveProcessorCount', 2, 'command line')
        set_flag(perf, 'ParallelGCThreads', 2, 'default')
        set_column(perf / 'cpu_sched.csv', 'cpu_quota_us', lambda i: 150000)
        # the statistics of the datasources are disabled: the collector writes no rows and marks every round with cli_ok=0
        perf = task('statoff', 'back', 'inter-api')
        set_column(perf / 'cli_jvm.csv', 'cli_ok', lambda i: 0)
        with (perf / 'collector.log').open('a', encoding='utf-8', newline='') as log:
            log.write(''.join('%s WARN,datasource statistics is disabled: address=/subsystem=datasources/xa-data-source=APP_JDS\n' % stamp for stamp in stamps))
        # 3 rounds without the datasources, 2 rounds without any answer
        perf = task('clifail', 'back', 'intra-api')
        header, rows = read_table(perf / 'cli_jvm.csv')
        for i in range(2, 7):
            rows[i][1] = '0'
            if i >= 5:
                rows[i][2:] = [''] * len(rows[i][2:])
        write_table(perf / 'cli_jvm.csv', header, rows)
        with (perf / 'collector.log').open('a', encoding='utf-8', newline='') as log:
            log.write('2026-10-24T20:40:05+0900 ERROR,collector stopped abnormally: rc=143\n')
        # the script fixed on 2026-12-28: as it is, and with no datasource
        task('fixed', 'back', 'sf-api', FIXED)
        perf = task('nods', fixture=FIXED)
        write_table(perf / 'cli_datasource.csv', DS_HEADER.split(','), [])
        # the memory of the JVM is larger than memoryReservation (6,144 MiB) but smaller than the task (16,384 MiB)
        perf = task('bigheap', service='sf-api')
        set_meta(perf, ecs__Limits__CPU=8, ecs__Limits__Memory=20480, ecs__container__Limits__CPU=3800)
        write_table(perf / 'cli_datasource.csv', DS_HEADER.split(','), [
            [stamp, 'SUB_JDS', 'xa', 'java:/jdbc/SUB_JDS', 3 + i % 2, 5, 2 - i % 2, 2 - i % 2, 1, 5, 0, 0, 0, 30, 1, 0, 5, 0, 0] for i, stamp in enumerate(stamps)])
        text = (perf / 'jvm_info.txt').read_text(encoding='utf-8').replace('-Xms512m -Xmx512m', '-Xms8000m -Xmx8000m').replace('536870912', str(8000 * 1048576))
        (perf / 'jvm_info.txt').write_text(text, encoding='utf-8', newline='')
        for name in ('heap_init_bytes', 'heap_committed_bytes', 'heap_max_bytes'):
            set_column(perf / 'cli_jvm.csv', name, lambda i: 8000 * 1048576)
        cores = [row[2] for row in read_table(perf / 'cpu_sched.csv')[1]]
        set_column(perf / 'cpu_sched.csv', 'jboss_cpu_cores', [c and '%.3f' % (float(c) * 0.3) for c in cores])
        set_column(perf / 'cpu_sched.csv', 'procs_running', lambda i: 1)
        set_column(perf / 'cpu_sched.csv', 'psi_some_avg10', lambda i: '0.00')

        out = cls.root / 'out'
        cls.console = report.run_report('-InputPath', source, '-OutputPath', out, '-MemoryLeakGuide')
        cls.paths = {name: next(out.rglob('perf_report_*_%s.xlsx' % name)) for name in ('plain', 'repaired', 'noecs', 'apcset', 'bigheap', 'statoff', 'clifail', 'fixed', 'nods')}
        cls.books = {name: report.read_sheets(path) for name, path in cls.paths.items()}
        cls.summary = report.read_sheets(next(out.rglob('perf_summary_*.xlsx')))
        cls.out = out
        cls.guide = report.read_sheets(next(out.rglob('perf_item_guide_*.xlsx')))

    # ---- columns ----
    def test_sheets(self):
        self.assertIn('軽量版です (perf-metrics.sh 3.1.0-lite)', self.console)
        self.assertEqual(['サマリー', 'グラフ', 'メモリリーク調査', '①JVM（CLI）', '②ヒープ・GC（jstat）', '③CPUスケジューリング', '④CPU判定', '収集ログ', '収集情報', '凡例'],
                         list(self.books['plain']))
        self.assertIn('①DB接続プール', self.books['repaired'])
        for name, book in self.books.items():
            for sheet, cells in book.items():
                self.assertNotIn('CSV 原文', [v for ref, v in cells.items() if ref.endswith('4')], (name, sheet))

    def test_heap_used_from_percent(self):
        sheet = self.books['plain']['①JVM（CLI）']
        header, rows = read_table(FIXTURE / 'cli_jvm.csv')
        self.assertEqual({'heap_used'}, {row[header.index('heap_used_bytes')] for row in rows})
        want = [512 * float(row[header.index('heap_used_percent')]) / 100 for row in rows]
        got = [float(v) for v in column(sheet, '使用')]
        self.assertEqual(len(want), len(got))
        for a, b in zip(want, got):
            self.assertAlmostEqual(a, b, delta=0.01)
        self.assertEqual('heap_max_bytes × heap_used_percent', source_name(sheet, '使用'))
        self.assertEqual({'512'}, set(column(sheet, '上限')))
        self.assertEqual({'512'}, set(column(sheet, '初期')))
        self.assertEqual('heap_max_bytes', source_name(sheet, '上限'))
        text = text_of(self.books['plain']['サマリー'])
        self.assertIn('heap_used_bytes は、16 行で数値ではない文字', text)
        # a number is used as it is
        sheet = self.books['repaired']['①JVM（CLI）']
        self.assertAlmostEqual(200000000 / 1048576, float(column(sheet, '使用')[0]), delta=0.01)
        self.assertEqual('heap_used_bytes', source_name(sheet, '使用'))
        self.assertNotIn('数値ではない文字', text_of(self.books['repaired']['サマリー']))

    def test_cgroup_counters_are_deltas(self):
        sheet = self.books['repaired']['③CPUスケジューリング']
        self.assertEqual([''] + ['50'] * 15, column(sheet, '周期'))
        self.assertEqual([''] + ['0'] * 4 + ['2'] + ['0'] * 10, column(sheet, '制限された周期'))
        self.assertEqual('12.5', column(sheet, '制限時間 ms')[5])
        self.assertEqual('Δ cgroup_nr_throttled', source_name(sheet, '制限された周期'))
        self.assertIn('cgroup の CPU 上限によるスロットリングが 2 周期ありました', text_of(self.books['repaired']['サマリー']))
        self.assertNotIn('スロットリングが', text_of(self.books['plain']['サマリー']).split('■ 主要指標')[0])

    def test_cpu_base_lines(self):
        sheet = self.books['plain']['③CPUスケジューリング']
        self.assertEqual({'4'}, set(column(sheet, 'CPU 数（OS）')))
        self.assertEqual({'4'}, set(column(sheet, 'JVM の CPU 数')))
        self.assertEqual({'0.996'}, set(column(sheet, '取り分 (vCPU)')))
        self.assertEqual({'193'}, set(column(sheet, 'JBoss の PID')))
        note = sheet['A2']
        self.assertIn('最大で約 20% の誤差', note)
        self.assertNotIn('JBossスレッド', note)
        self.assertIn('Δ GCT÷経過', self.books['plain']['②ヒープ・GC（jstat）'].values())

    # ---- (4) ActiveProcessorCount ----
    def test_judgement(self):
        text = text_of(self.books['plain']['サマリー'])
        self.assertIn('要 — JVM は CPU を 4 個と認識していますが、このコンテナの取り分は約 0.996 vCPU (コンテナ定義の cpu 1,020 ユニット) です', text)
        self.assertIn('JAVA_EXTRA_OPTS に -XX:ActiveProcessorCount=1 を追加', text)
        sheet = text_of(self.books['plain']['④CPU判定'])
        for want in ('-XX:ActiveProcessorCount=1', 'JAVA_EXTRA_OPTS', '収集した値（perf_meta.csv・jvm_info.txt・cpu_sched.csv）', 'perf_meta.csv の ecs.container.Limits.CPU',
                     'jvm_info.txt の ParallelGCThreads (4。JVM が CPU 数から自動で決めた値) からの逆算'):
            self.assertIn(want, sheet)
        self.assertEqual('要 (推奨値 1)', digest(self.paths['plain'])['eval']['apc'])

    def test_judgement_set_and_unknown(self):
        text = text_of(self.books['apcset']['サマリー'])
        self.assertIn('設定済み — -XX:ActiveProcessorCount=2 が指定されています。取り分の目安は 1', text)
        self.assertIn('1.5 コア', text_of(self.books['apcset']['④CPU判定']))
        self.assertIn('判定不可 — ECS メタデータ・クォータが無く、割り当てられた CPU が分かりません (JVM は 4 CPU と認識)', text_of(self.books['noecs']['サマリー']))

    def test_task_threads_limit_is_mentioned(self):
        """ActiveProcessorCount also lowers the default task-max-threads of Undertow (CPU x 16)."""
        text = ' '.join(item(self.books['bigheap']['サマリー'], '改善案'))
        self.assertIn('task-max-threads。設定していなければ CPU 数 × 16) も 64 → 16 に減ります', text)
        self.assertIn('も 64 → 16 に減ります', text_of(self.books['plain']['④CPU判定']))
        self.assertIn('HTTP の処理スレッドの上限も 64 → 16 に減るため', ' '.join(item(self.books['plain']['サマリー'], '次の一手')))

    # ---- texts ----
    def test_only_existing_commands(self):
        for name, book in self.books.items():
            for sheet in ('サマリー', '④CPU判定', 'メモリリーク調査', '③CPUスケジューリング', '①JVM（CLI）'):
                found = NOT_IN_LITE.findall(text_of(book[sheet]))
                self.assertEqual([], found, (name, sheet))
        self.assertEqual([], NOT_IN_LITE.findall(text_of(self.summary['サマリー'])))
        text = text_of(self.books['plain']['サマリー'])
        # where to change the heap size is written only when a value has to be changed
        self.assertIn('最大ヒープは現在の 512 MB のままで足ります (初期ヒープも同じ値です)。', text)
        self.assertNotIn('JVM_HEAP_INIT_SIZE', text)
        self.assertIn('のままで足ります。-Xms・-Xmx は、タスク定義の環境変数 JVM_HEAP_INIT_SIZE・JVM_HEAP_MAX_SIZE', text_of(self.books['apcset']['サマリー']))
        self.assertNotIn(')にします', text)
        self.assertIn('"GC_LOG", "value": "true"', text)
        guide = text_of(self.books['plain']['メモリリーク調査'])
        self.assertIn('軽量版のため、このシートの方法 1', guide)
        self.assertNotIn('2-3. 方法 1', guide)
        self.assertIn('3-3. 方法 2', guide)

    def test_no_broken_sentences(self):
        for name, book in self.books.items():
            for sheet in ('サマリー', 'グラフ', '④CPU判定'):
                for ref, value in book[sheet].items():
                    self.assertIsNone(MISSING_IN_SENTENCE.search(str(value)), (name, sheet, ref, value))
                    self.assertIsNone(STRAY_SPACE.search(str(value)), (name, sheet, ref, value))
                    self.assertNotRegex(str(value), r'(\d[\d,]*)〜\1 (?:MB|MiB)', (name, sheet, ref))
                    self.assertNotRegex(str(value), r'memory(?:は|の|を|が)', (name, sheet, ref))

    def test_every_text_is_visible(self):
        for path in self.out.rglob('*.xlsx'):
            self.assertEqual([], hidden_texts(path), path.name)

    def test_item_guide_has_every_explanation(self):
        self.assertNotIn('説明の無い項目', self.console)
        self.assertNotIn('この項目の説明はまだありません', ''.join(text_of(sheet) for sheet in self.guide.values()))
        self.assertIn('perf-metrics.sh の軽量版', text_of(self.guide['用語集']))

    def test_rebuilt_summary_says_the_same(self):
        report.run_report('-SummaryFrom', self.out, '-SummaryAll')
        first, second = [report.read_sheets(path)['サマリー'] for path in sorted(self.out.rglob('perf_summary_*.xlsx'), key=lambda p: len(p.name))]
        pick = lambda sheet: [row for row in map(tuple, (r.values() for r in rows_of(sheet).values())) if row[0] in ('JVM ヒープ', 'DB 接続プール', 'CPU')]
        self.assertEqual(pick(first), pick(second))
        self.assertIn('予約量に占める割合', ' '.join(map(str, pick(first))))

    # ---- datasources ----
    def test_header_only_datasource_file(self):
        text = text_of(self.books['plain']['サマリー'])
        self.assertIn('cli_datasource.csv は見出しだけで、データソースの行がありません', text)
        self.assertIn('2026-12-28 の修正より前の perf-metrics.sh 3.1.0-lite は、', text)
        self.assertIn('データソースがあっても行を書きません (list_children', text)
        self.assertIn('修正した perf-metrics.sh で再計測するか、', text)
        self.assertIn('read-children-names(child-type=xa-data-source)', text)
        cross = text_of(self.summary['サマリー'])
        self.assertIn('cli_datasource.csv は見出しだけで、データソースの行なし', cross)
        self.assertIn('収集スクリプトの入れ替え: 2026-12-28 の修正より前の perf-metrics.sh (3.1.0-lite) は、', cross)

    def test_fixed_collector(self):
        book = self.books['fixed']
        text = text_of(book['サマリー'])
        for word in ('見出しだけ', '数値ではない文字', 'list_children', '修正した perf-metrics.sh', '収集ログに WARN'):
            self.assertNotIn(word, text)
        header, rows = read_table(FIXED / 'cli_datasource.csv')
        sheet = book['①DB接続プール']
        self.assertEqual(sorted(row[1] for row in rows), sorted(column(sheet, 'データソース')))
        self.assertEqual(sorted(int(row[header.index('InUseCount')]) for row in rows), sorted(int(v) for v in column(sheet, '使用中')))
        self.assertIn('詳細分析: DB 接続プール「INF_JDS」', text)
        header, rows = read_table(FIXED / 'cli_jvm.csv')
        heap = [int(row[header.index('heap_used_bytes')]) / 1048576 for row in rows]
        self.assertEqual('heap_used_bytes', source_name(book['①JVM（CLI）'], '使用'))
        self.assertTrue(all(abs(a - float(b)) < 0.01 for a, b in zip(heap, column(book['①JVM（CLI）'], '使用'))))
        self.assertIn('perf_meta.csv の JBoss の available-processors', text)     # was empty before the fix

    def test_header_only_file_of_the_fixed_collector(self):
        text = text_of(self.books['nods']['サマリー'])
        self.assertIn('データソースが無いか、データソースが 1 つだけの種類 (XA / XA 以外) の名前を', text)
        self.assertIn('データソースの有無を確かめて再計測するか、', text)
        for word in ('list_children', '2026-12-28', '修正した perf-metrics.sh'):
            self.assertNotIn(word, text)
        self.assertIn('データソースの確認: cli_datasource.csv が見出しだけのため', text_of(self.summary['サマリー']))

    def test_rounds_that_failed_in_part(self):
        text = text_of(self.books['statoff']['サマリー'])
        self.assertIn('jboss-cli によるデータソースの取得に 16 回失敗しました (cli_ok=0)。スレッドとヒープの値は取得できています。', text)
        self.assertNotIn('失敗した時点の値は不明です', text)
        self.assertIn('データソースの統計が無効 (statistics-enabled が true ではない) のため、perf-metrics.sh が行を書いていません', text)
        self.assertNotIn('list_children', text)
        self.assertIn('データソースの statistics-enabled を true にして再計測するか、', text)
        text = text_of(self.books['clifail']['サマリー'])
        self.assertIn('jboss-cli によるデータ取得に 5 回失敗しました (うち 3 回は、スレッドとヒープの値は取得できています)。', text)
        self.assertIn('失敗した時点の値は不明です', text)
        self.assertIn('list_children', text)
        self.assertIn('統計の有効化: データソースの statistics-enabled を true にして再計測', text_of(self.summary['サマリー']))

    def test_datasource_rows(self):
        sheet = self.books['repaired']['①DB接続プール']
        times, names = column(sheet, '日時'), column(sheet, 'データソース')
        by = {name: [t for t, n in zip(times, names) if n == name] for name in ('APP_JDS', 'INF_JDS')}
        self.assertEqual(16, len(by['APP_JDS']))
        self.assertEqual(by['APP_JDS'], by['INF_JDS'])      # one time for the rows of a round
        self.assertNotIn('undefined', sheet.values())
        data = digest(self.paths['repaired'])
        self.assertEqual(9, data['metrics']['dbinmax'])     # 8 + 1 at the same time
        self.assertIn('構成の前提の no-tx-separate-pool=true で計算しています', sheet['A2'])
        self.assertEqual({'40'}, set(column(sheet, '最大プール（合計）')))
        self.assertNotIn('見出しだけ', text_of(self.books['repaired']['サマリー']))

    def test_split_pool_option_and_no_premise(self):
        perf = self.root / 'in/back/logs/intra-web/mid/repaired/perf'
        for args, total, note in ((('-NoTxSeparatePool', 'false'), None, 'no-tx-separate-pool=false です'),
                                  (('-NoPremise',), None, 'no-tx-separate-pool=false として計算しています')):
            path = self.root / ('split_%s.xlsx' % args[0].strip('-'))
            report.run_report('-InputPath', perf, '-OutputPath', path, '-NoItemGuide', *args)
            sheets = report.read_sheets(path)
            self.assertNotIn('最大プール（合計）', sheets['①DB接続プール'].values())
            self.assertIn(note, sheets['①DB接続プール']['A2'])
        self.assertIn('タスクの memory (コンテナの memory が未指定のため、ほかのコンテナと共有)', text_of(sheets['サマリー']))

    def test_one_sub_pool_may_be_near_its_limit(self):
        # 4 of 10 connections in all, but 4 of 5 when all of them belong to one of the two sub pools
        self.assertIn('要確認 (サブプールの上限に近い可能性)', text_of(self.books['bigheap']['サマリー']))
        rows = [' '.join(map(str, row.values())) for row in rows_of(self.summary['サマリー']).values() if row.get('A') == 'DB 接続プール']
        rows = [row for row in rows if 'SUB_JDS' in row]
        self.assertEqual(1, len(rows))
        self.assertIn('● 参考', rows[0])
        self.assertIn('使用中の最大 (4 本) が 1 つのサブプールの上限の 80% 以上です', rows[0])
        self.assertIn('max-pool-size は現在の 5 のままとし', rows[0])

    # ---- log and restart ----
    def test_collector_log(self):
        rows = rows_of(self.books['repaired']['収集ログ'])
        self.assertEqual(['2026-10-24 20:38:16', 'INFO'], [rows[7]['A'], rows[7]['B']])
        text = text_of(self.books['repaired']['サマリー'])
        self.assertIn('収集ログに WARN / ERROR が 1 件あります (例: JBoss CLI timed out', text)
        self.assertIn('JBoss の終了に合わせて収集を終えた記録 (ERROR の 2 行) は数えていません', text)
        for name in ('plain', 'clifail'):       # clifail: only the line of a stop by TERM
            self.assertNotIn('収集ログに WARN', text_of(self.books[name]['サマリー']))
        self.assertIn('collector stopped abnormally: rc=143', text_of(self.books['clifail']['収集ログ']))

    def test_restart_by_process_id(self):
        self.assertIn('PID が 193 → 877 と変わりました', text_of(self.books['repaired']['サマリー']))
        self.assertNotIn('再起動した可能性', text_of(self.books['plain']['サマリー']))

    # ---- memory and task size ----
    def test_memory_reservation_is_not_a_limit(self):
        text = text_of(self.books['plain']['サマリー'])
        self.assertIn('予約量 (memoryReservation) 6,144 MiB に対して', text)
        self.assertNotIn('上限を超えるとコンテナは OOM', text)
        self.assertIn('6,144 MiB (6 GiB)（memoryReservation = 予約量）', text)
        big = self.books['bigheap']['サマリー']
        text = text_of(big)
        self.assertIn('メモリ全体が予約量を超える見込み', text)
        self.assertIn('タスクの memory (20,480 MiB) に達すると', text)
        self.assertRegex(text, r'コンテナの memoryReservation を [\d,]+ MiB に')
        self.assertNotIn('■ 要対応', ' '.join(row.get('A', '') for row in rows_of(big).values() if row.get('B') == '詳細分析: ヒープ'))
        self.assertEqual(2, digest(self.paths['bigheap'])['ana']['Heap']['MemLv'])

    def test_sidecars_are_mentioned(self):
        text = ' '.join(item(self.books['plain']['サマリー'], '推奨コア数'))
        self.assertIn('サイドカー (cwagent・adot など) の cpu を含めていません', text)
        self.assertIn('割り当てていない分は 2,056 ユニットです', text)

    def test_collection_info(self):
        text = text_of(self.books['plain']['収集情報'])
        self.assertNotIn('perf.jcmd_interval', text)        # the lite collector writes the keys it does not use with an empty value
        self.assertIn('perf.cpu_interval', text)
        self.assertIn('行は省きました', text)
        self.assertNotIn('AlwaysPreTouch', text)
        self.assertIn('CICompilerCount', text)
        self.assertIn('jboss-cli 5 / jstat 5 / cpu 5 秒', text_of(self.books['plain']['サマリー']))


class StandardCollector(unittest.TestCase):
    """perf/ of perf-metrics.sh 3.x: nothing of the lite collector, and the side effect of ActiveProcessorCount."""

    def test_bundled_sample(self):
        with tempfile.TemporaryDirectory() as work:
            out = Path(work) / 'out'
            console = report.run_report('-InputPath', FIXTURE.parent / 'perf_sample', '-OutputPath', out, '-NoItemGuide', '-MemoryLeakGuide')
            book = report.read_sheets(next(out.rglob('perf_report_*.xlsx')))
        self.assertNotIn('軽量版', console)
        for name, sheet in book.items():
            self.assertNotIn('軽量版', text_of(sheet), name)
        self.assertIn('2-3. 方法 1', text_of(book['メモリリーク調査']))
        # the CSV has task-max-threads = 64, the default value for 4 CPUs that JBoss returns also when it is not set
        self.assertEqual({'64'}, set(column(book['①IOワーカー'], 'task-max-threads')))
        self.assertIn('も 64 → 16 に減ります', text_of(book['④CPU判定']))
        self.assertIn('PREPEND_JAVA_OPTS に -XX:ActiveProcessorCount=1 を追加', ' '.join(item(book['サマリー'], '次の一手')))
        self.assertIn('HTTP の処理スレッドの上限も 64 → 16 に減るため', ' '.join(item(book['サマリー'], '次の一手')))


class ItemGuideTool(unittest.TestCase):
    """docs/make_report_item_guide.py reads the version, the sheets and the columns out of the report script."""

    def test_definitions_are_the_first_match(self):
        # readers of the script (tests, tools) take the first match: the part before the program must not have the same text
        text = report.SCRIPT.read_text(encoding='utf-8-sig')
        self.assertRegex(re.search(r"\$Version = '([^']+)'", text).group(1), r'^\d+\.\d+\.\d+$')
        self.assertTrue(re.search(r"(?s)\$PerfRptSource = @'(.*?)'@", text).group(1).lstrip().startswith('using System'))
        self.assertTrue(re.search(r"(?s)\$PerfLeakSource = @'(.*?)'@", text).group(1).lstrip().startswith('using System'))

    def test_every_column_has_an_explanation(self):
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            self.skipTest('openpyxl is not installed')
        with tempfile.TemporaryDirectory() as work:
            run = subprocess.run([sys.executable, str(ROOT / 'docs' / 'make_report_item_guide.py'), '--strict', '--out', str(Path(work) / 'guide.xlsx')],
                                 stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=dict(os.environ, PYTHONIOENCODING='utf-8'))
        self.assertEqual(0, run.returncode, run.stdout.decode('utf-8', 'replace'))


class CompileHeadStart(unittest.TestCase):
    """The C# part is compiled on another thread while PowerShell parses the program (3.13.0)."""

    def run_copy(self, work, change):
        text = report.SCRIPT.read_text(encoding='utf-8-sig')
        changed = change(text)
        script = Path(work) / 'New-PerfMetricsReport.ps1'
        script.write_text(changed, encoding='utf-8-sig', newline='')
        out = Path(work) / 'out'
        result = subprocess.run([os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL), '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(script),
                                 str(FIXTURE), '-OutputPath', str(out), '-NoItemGuide'], stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        self.assertEqual(0, result.returncode, result.stdout[-2000:])
        return next(out.rglob('perf_report_*.xlsx'))

    def test_result_is_the_same_without_it(self):
        """A failed head start (no source found, or an error of the compiler) is not an error of the report."""
        marker = "`n`$PerfRptSource = @"
        add_type = "Add-Type -TypeDefinition $source @opt -ErrorAction Stop\n            }.ToString())"
        cases = {'used': lambda t: t.replace("Add-PerfType $PerfRptSource }", "throw 'compiled twice' }"),
                 'not found': lambda t: t.replace(marker, marker.replace('Rpt', 'Xyz')),
                 'failed': lambda t: t.replace(add_type, add_type.replace('$source', "('no C#' + $source)"))}
        text = report.SCRIPT.read_text(encoding='utf-8-sig')
        with tempfile.TemporaryDirectory() as root:
            for name, change in cases.items():
                self.assertNotEqual(text, change(text), name)
                (Path(root) / name).mkdir()
            with ThreadPoolExecutor(len(cases)) as pool:
                paths = pool.map(lambda name: self.run_copy(Path(root) / name, cases[name]), cases)
                books = {name: report.read_sheets(path) for name, path in zip(cases, paths)}
        for name in ('not found', 'failed'):
            self.assertEqual(list(books['used']), list(books[name]))
            self.assertEqual(books['used']['①JVM（CLI）'], books[name]['①JVM（CLI）'])


class LiteFunctions(unittest.TestCase):
    """The functions of the (4) judgement, called directly."""

    def run_code(self, code):
        source = report.SCRIPT.read_text(encoding='utf-8-sig')
        main = re.search(r'(?s)<#PERFRPT-MAIN\r?\n(.*?)\r?\nPERFRPT-MAIN#>', source).group(1)
        names = ('N0', 'Get-JvmCpuFromFlags', 'Get-ApcJudgement')
        parts = [re.search(r'(?ms)^function %s\b.*?^}\r?$' % re.escape(n), main) or re.search(r'(?m)^function %s\b.*$' % re.escape(n), main) for n in names]
        text = "$Inv = [Globalization.CultureInfo]::InvariantCulture\n" + '\n'.join(p.group(0) for p in parts)
        text = text.replace('$PerfRpt::D(', '(D ') + '\nfunction D($s) { $v = 0.0; if ([double]::TryParse([string]$s, [Globalization.NumberStyles]::Float, $Inv, [ref]$v)) { return $v }; return $null }\n' + code
        with tempfile.TemporaryDirectory() as work:
            path = Path(work) / 'run.ps1'
            path.write_text('[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)\n' + text, encoding='utf-8-sig')
            result = subprocess.run([os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL), '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(path)],
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        self.assertEqual(0, result.returncode, result.stdout.decode('utf-8', 'replace'))
        return result.stdout.decode('utf-8').splitlines()

    def test_cpu_count_from_gc_threads(self):
        threads = lambda n: n if n <= 8 else 8 + (n - 8) * 5 // 8      # WorkerPolicy::parallel_worker_threads of the JVM
        code = """
        function F($p, $origin, $gc, $apc) { return @{ ParallelGCThreads = @([string]$p, $origin); UseG1GC = @($gc, 'ergonomic'); ActiveProcessorCount = @([string]$apc, 'default') } }
        foreach ($p in 1..64) { $r = Get-JvmCpuFromFlags (F $p 'default' 'true' -1) $null; $(if ($null -eq $r) { '-' } else { $r.N }) }
        foreach ($n in 1..96) { $p = $(if ($n -le 8) { $n } else { 8 + [Math]::Floor(($n - 8) * 5 / 8) }); (Get-JvmCpuFromFlags (F $p 'default' 'true' -1) $n).N }
        $(if ($null -eq (Get-JvmCpuFromFlags (F 4 'command line' 'true' -1) 4)) { 'none' })
        $(if ($null -eq (Get-JvmCpuFromFlags (F 0 'default' 'false' -1) 1)) { 'none' })
        (Get-JvmCpuFromFlags (F 2 'default' 'true' 2) 8).N
        """
        lines = self.run_code(code)
        for p in range(1, 65):
            got = lines[p - 1]
            self.assertEqual(p, threads(int(got)), p)
            self.assertTrue(int(got) <= 8 or int(got) % 2 == 0 or threads(int(got) + 1) != p, (p, got))
        self.assertEqual([str(n) for n in range(1, 97)], lines[64:160])
        self.assertEqual(['none', 'none', '2'], lines[160:163])

    @unittest.skipUnless(shutil.which('awk'), 'awk is needed')
    def test_same_rule_as_the_collector(self):
        """Result and recommended value are the same as PM_JUDGE_AWK of docker/base/perf-metrics.sh."""
        awk = re.search(r"(?s)PM_JUDGE_AWK='\n(.*?)\n'\n", (ROOT / 'docker/base/perf-metrics.sh').read_text(encoding='utf-8')).group(1)
        cases = [(t, c, q, e, a) for t in ('', '0.25', '4', '8') for c in ('', '2', '256', '512', '1020', '1536', '3800') for q in ('', '1.5')
                 for e in ('', '1', '2', '4', '8') for a in ('', '1', '4', '16')]
        value = lambda v: '$null' if v == '' else v
        lines = self.run_code('\n'.join('$r = Get-ApcJudgement %s %s %s %s %s "G1" $false; $r.Res + "`t" + $r.Rec' % tuple(map(value, case)) for case in cases))
        self.assertEqual(len(cases), len(lines))
        with tempfile.TemporaryDirectory() as work:
            program = Path(work) / 'judge.awk'
            program.write_text(awk.replace('BEGIN {', 'function judge(tcpu, ccpu, napp, q, eff, apc, gc, gco,   share, how, src, rec, minnote, low, r, msg, n, eff_ok) {', 1)
                               + '\n{ judge(($1 == "-") ? "" : $1, ($2 == "-") ? "" : $2, "", ($3 == "-") ? "" : $3, ($4 == "-") ? "" : $4, ($5 == "-") ? "" : $5, "G1", "") }\n',
                               encoding='utf-8', newline='')
            data = '\n'.join(' '.join(v or '-' for v in case) for case in cases) + '\n'
            result = subprocess.run(['awk', '-f', str(program)], input=data.encode(), stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        self.assertEqual(b'', result.stderr)
        want = ['\t'.join(line.split('\t')[:2]) for line in result.stdout.decode('utf-8').splitlines()]
        self.assertEqual(want, lines)


class ReportImprovementsRegression(unittest.TestCase):
    """Regression coverage for tar path fallback, C# layout/grid helpers, and unified Japanese wording."""

    def test_resolve_tar_exe_handles_empty_system_root(self):
        source = report.SCRIPT.read_text(encoding='utf-8-sig')
        main = re.search(r'(?s)<#PERFRPT-MAIN\r?\n(.*?)\r?\nPERFRPT-MAIN#>', source).group(1)
        fn_tar = re.search(r'(?ms)^function Resolve-TarExe\b.*?^}\r?$', main).group(0)
        fn_pack = re.search(r'(?ms)^function Test-PackTarName\b.*?^}\r?$', main).group(0)
        fn_zip = re.search(r'(?ms)^function Test-ZipSiblingPackTar\b.*?^}\r?$', main).group(0)
        code = '\n'.join([
            '[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)',
            fn_tar, fn_pack, fn_zip,
            "$env:SystemRoot = ''",
            '$resolved = Resolve-TarExe',
            'Write-Output ("RESOLVED_TYPE=" + $resolved.GetType().Name)',
            '$ok = Test-ZipSiblingPackTar "nonexistent.tar" "perf_task_20261020_120000.tar" "perf" @("perf") @{}',
            'Write-Output ("ZIP_TAR_NO_THROW=" + $ok)',
        ])
        with tempfile.TemporaryDirectory() as work:
            p = Path(work) / 'tar_test.ps1'
            p.write_text(code, encoding='utf-8-sig')
            r = subprocess.run([os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL), '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(p)],
                               stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        out = r.stdout.decode('utf-8', 'replace')
        self.assertEqual(0, r.returncode, out)
        self.assertIn('RESOLVED_TYPE=String', out)
        self.assertIn('ZIP_TAR_NO_THROW=False', out)

    def test_sec_row_span_matches_sec_rows_including_long_split(self):
        source = report.SCRIPT.read_text(encoding='utf-8-sig')
        cs = re.search(r"(?s)\$PerfRptSource = @'\r?\n(.*?)\r?\n'@", source).group(1).replace('@@PERFRPT_VERSION@@', 'test')
        code = """
        [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
        $cs = [IO.File]::ReadAllText($args[0], [Text.Encoding]::UTF8)
        Add-Type -TypeDefinition $cs -ErrorAction Stop
        $coln = [PerfRpt]::ExcelColumnNames()
        $styles = @{ key = 12; wrap = 16; text = 5; code = 33 }
        $longText = ('長い説明文の折り返しテストです。' * 120)
        $rows = @(
            ,@('短い項目', '1行の説明'),
            ,@('分割項目', $longText),
            ,@('コード行', @{ V = ('line ' * 80); F = 'code' })
        )
        $fms = [string[]]@('key', 'wrap')
        $pos = [int[]]@(1, 2)
        $spans = [int[]]@(0, 1)
        $widths = [double[]]@(18.0, 24.0, 24.0)
        $sb = [Text.StringBuilder]::new()
        $merges = [Collections.Generic.List[string]]::new()
        $endRow = [PerfRpt]::SecRows($rows, $fms, $pos, $spans, $styles, 5, $widths, $coln, 10, $sb, $merges)
        $span = [PerfRpt]::SecRowSpan($rows, $fms, $pos, $spans, $styles, $widths)
        Write-Output ("ACTUAL=" + ($endRow - 10) + " SPAN=" + $span)
        """
        with tempfile.TemporaryDirectory() as work:
            cs_path = Path(work) / 'PerfRpt.cs'
            ps_path = Path(work) / 'span_test.ps1'
            cs_path.write_text(cs, encoding='utf-8')
            ps_path.write_text(code, encoding='utf-8-sig')
            r = subprocess.run([os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL), '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(ps_path), str(cs_path)],
                               stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        out = r.stdout.decode('utf-8', 'replace').strip()
        self.assertEqual(0, r.returncode, out)
        m = re.search(r'ACTUAL=(\d+) SPAN=(\d+)', out)
        self.assertIsNotNone(m, out)
        self.assertGreater(int(m.group(1)), 3, 'long row should split across >1 Excel rows')
        self.assertEqual(m.group(1), m.group(2), out)

    def test_wording_unification_and_guide_completeness_across_multi_task(self):
        with tempfile.TemporaryDirectory() as work:
            inp = Path(work) / 'in'
            for idx, tid in enumerate(('task_alpha_001', 'task_beta_002')):
                dst = inp / 'front' / 'logs' / 'intra-api' / 'mid' / tid / 'perf'
                shutil.copytree(FIXTURE.parent / 'perf_sample', dst)
                meta = dst / 'perf_meta.csv'
                mtxt = meta.read_text(encoding='utf-8')
                mtxt = re.sub(r'(?m)^container,log_id,.*$', f'container,log_id,"{tid}"', mtxt)
                if idx == 1:
                    mtxt = mtxt.replace('/mid/', f'/mid/{tid}_x/')
                meta.write_text(mtxt, encoding='utf-8', newline='\n')
            out = Path(work) / 'out'
            report.run_report('-InputPath', inp, '-OutputPath', out, '-MemoryLeakGuide')
            task_books = sorted(out.rglob('perf_report_*.xlsx'))
            cmp_books = sorted(out.rglob('perf_summary_*.xlsx'))
            guide_books = sorted(out.rglob('perf_item_guide_*.xlsx'))
            self.assertEqual(2, len(task_books))
            self.assertEqual(1, len(cmp_books))
            self.assertEqual(1, len(guide_books))
            guide = report.read_sheets(guide_books[0])
            guide_blob = '\n'.join(text_of(sh) for sh in guide.values())
            self.assertNotIn('この項目の説明はまだありません', guide_blob)
            self.assertIn('実行中に CPU の実行権を奪われた回数', guide_blob)
            self.assertIn('スレッドの生成と破棄が繰り返されています', guide_blob)
            self.assertIn('停止時間が GC 時間より大幅に長い', guide_blob)
            self.assertIn('出力先のフォルダー構成ごと移動してください', guide_blob)
            for stale in ('CPU を取り上げられた回数', 'スレッドを作っては捨てています', '停止が GC 時間より大きく多い', '仕事を待っていない'):
                self.assertNotIn(stale, guide_blob)
            tbook = report.read_sheets(task_books[0])
            tblob = '\n'.join(text_of(sh) for sh in tbook.values())
            for stale in ('CPU を取り上げられた回数', '仕事を待っていない'):
                self.assertNotIn(stale, tblob)


if __name__ == '__main__':
    unittest.main()
