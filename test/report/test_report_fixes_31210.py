"""Regression tests for collector 3.3.6 / report 3.12.10 (review follow-up: -ConvertJfr status, jstat pid, cpu_env with -To,
JFR JVM fallback wording, leak pairing wording, CPU chart 95th percentiles, PSI / average wording)."""
import datetime
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZipFile

import test_report_overview as report
from test_report_fixes_3129 import FIXTURE, add_jvm_column

JST = datetime.timezone(datetime.timedelta(hours=9))


def iso(epoch):
    return datetime.datetime.fromtimestamp(epoch, JST).isoformat()


def text_of(sheet):
    return '\n'.join(str(v) for v in sheet.values() if v is not None)


class ReportFixes31210(unittest.TestCase):
    def setUp(self):
        report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)
        self.work = Path(tempfile.mkdtemp(prefix='perf31210_'))
        self.addCleanup(shutil.rmtree, self.work, True)

    def task(self, name, files, *args):
        """{file: (header, rows)} as one front/intra-web task -> (sheets, digest)."""
        root = self.work / name
        perf = root / f'front/logs/intra-web/mid/task-{name}/perf'
        perf.mkdir(parents=True)
        for file_name, (header, rows) in files.items():
            report.write_csv(perf / file_name, header, rows)
        out = root / 'out'
        report.run_report('-InputPath', root, '-OutputPath', out, '-UseRecordedTime', '-NoItemGuide',
                          '-NoRecommendedMetrics', '-NoPremise', *args)
        book = next(out.rglob('perf_report_*.xlsx'))
        with ZipFile(book) as z:
            digest = json.loads(ET.fromstring(z.read('customXml/item1.xml')).text)
        return report.read_sheets(book), digest

    def test_b1_jfr_status_accepts_ok_prefixed_and_skipped(self):
        ps = report.SCRIPT.read_text(encoding='utf-8-sig').replace('\r\n', '\n')
        func = re.search(r'^function Test-JfrFileStatusOk\(.*?^\}\n', ps, re.S | re.M).group(0)
        cases = {
            'bytes=10 ok': True,
            'bytes=10 ok (last chunk: java.io.EOFException)': True,
            'bytes=10 skipped (truncated; repository chunks used instead)': True,
            'bytes=10 error: boom': False,
            'bytes=10 partial: IOException x': False,
            'bytes=10 truncated': False,
        }
        script = func + ''.join("Write-Output ('{0}=' + (Test-JfrFileStatusOk '{0}'))\n".format(k) for k in cases)
        r = subprocess.run([report.SHELL, '-NoProfile', '-Command', script], stdout=subprocess.PIPE,
                           stderr=subprocess.STDOUT, text=True, encoding='utf-8')
        got = dict(line.rsplit('=', 1) for line in r.stdout.splitlines() if '=' in line)
        for k, v in cases.items():
            self.assertEqual(str(v), got.get(k), (k, r.stdout))

    def test_b1_partial_last_chunk_is_noted_in_findings(self):
        for name, detail, expect in (('partial', 'bytes=10 ok (last chunk: java.io.EOFException)', True),
                                     ('complete', 'bytes=10 ok', False)):
            root = self.work / name
            perf = root / 'front/logs/intra-web/mid/20261024141140-6jlezcax/perf'
            shutil.copytree(FIXTURE, perf)
            lines = (perf / 'jfr_summary.csv').read_text(encoding='utf-8').splitlines()
            lines = [re.sub(r'bytes=\d+ ok$', detail, ln) if ln.startswith('file,') else ln for ln in lines]
            (perf / 'jfr_summary.csv').write_text('\n'.join(lines) + '\n', encoding='utf-8')
            out = root / 'out'
            report.run_report('-InputPath', root, '-OutputPath', out, '-NoItemGuide', '-NoPremise')
            summary = text_of(report.read_sheets(next(out.rglob('perf_report_*.xlsx')))['サマリー'])
            with self.subTest(name=name):
                self.assertEqual(expect, 'JFR の最新チャンクは書き込み中か途中で切れていたため' in summary)

    def test_b2_jstat_pid_keeps_clock_step_from_counting_as_restart(self):
        head = 'timestamp,epoch,uptime_s,YGC,YGCT,GCT,LGCC'
        t = 1792800000
        for name, cols, rows, restart in (
            ('same-pid', head + ',pid', [('a', t, 100, 1000, 1.0, 1.0, 'x', 111), ('b', t + 40, 110, 1002, 1.02, 1.02, 'x', 111)], False),
            ('new-pid', head + ',pid', [('a', t, 100, 1000, 1.0, 1.0, 'x', 111), ('b', t + 40, 110, 1002, 1.02, 1.02, 'x', 222)], True),
            ('no-pid', head, [('a', t, 100, 1000, 1.0, 1.0, 'x'), ('b', t + 40, 110, 1002, 1.02, 1.02, 'x')], True),
        ):
            sheets, _ = self.task('b2' + name, {'jvm_jstat_gc.csv': (cols, rows)})
            with self.subTest(name=name):
                self.assertEqual(restart, 'JBoss の JVM が再起動した可能性があります' in text_of(sheets['サマリー']))

    def test_b4_cpu_env_uses_the_jvm_running_at_to(self):
        t = 1792800000
        env = ('timestamp,epoch,pid,category,key,value,note', [
            ('a', t, 111, 'ecs', 'container_cpu_units', 256, ''), ('a', t, 111, 'judgement', 'share_vcpu', 0.25, ''),
            ('b', t + 1000, 222, 'ecs', 'container_cpu_units', 2048, ''), ('b', t + 1000, 222, 'judgement', 'share_vcpu', 2, ''),
        ])
        sched = ('epoch,jboss_cpu_cores', [(t + i * 10, 0.24) for i in range(41)] + [(t + 1000 + i * 10, 1.0) for i in range(5)])
        _, cut = self.task('b4cut', {'cpu_env.csv': env, 'cpu_sched.csv': sched}, '-To', iso(t + 500))
        _, full = self.task('b4full', {'cpu_env.csv': env, 'cpu_sched.csv': sched})
        self.assertAlmostEqual(0.25, cut['ana']['Cpu']['Share'])
        self.assertAlmostEqual(2.0, full['ana']['Cpu']['Share'])

    def test_b5_jfr_jvm_fallback_and_blank_rows_are_explained(self):
        root = self.work / 'b5'
        perf = root / 'front/logs/intra-web/mid/20261024141140-6jlezcax/perf'
        shutil.copytree(FIXTURE, perf)
        late1, late2 = 1792851300000, 1792851400000   # 23:15:00 / 23:16:40 +09:00, after -To
        add_jvm_column(perf / 'jfr_hot_methods.csv', [(late1, [['1', 'app.Late1.hot', '10', '100.000']]),
                                                      (late2, [['1', 'app.Late2.hot', '10', '100.000']])])
        out = root / 'out'
        report.run_report('-InputPath', root, '-OutputPath', out, '-NoItemGuide', '-NoPremise', '-To', '2026-10-24T23:13:00+09:00')
        top = text_of(report.read_sheets(next(out.rglob('perf_report_*.xlsx')))['②JFR上位'])
        self.assertIn('app.Late1.hot', top)
        self.assertIn('最も古い起動時刻', top)
        self.assertNotIn('対象期間の終わりに動いていた', top)

        root2 = self.work / 'b5blank'
        perf2 = root2 / 'front/logs/intra-web/mid/20261024141140-6jlezcax/perf'
        shutil.copytree(FIXTURE, perf2)
        add_jvm_column(perf2 / 'jfr_hot_methods.csv', [(1792851000000, [['1', 'app.Known.hot', '10', '100.000']]),
                                                       ('', [['1', 'app.Unknown.hot', '10', '100.000']])])
        out2 = root2 / 'out'
        report.run_report('-InputPath', root2, '-OutputPath', out2, '-NoItemGuide', '-NoPremise')
        top2 = text_of(report.read_sheets(next(out2.rglob('perf_report_*.xlsx')))['②JFR上位'])
        self.assertIn('app.Known.hot', top2)
        self.assertNotIn('app.Unknown.hot', top2)
        self.assertIn('起動時刻 (jvm_start_ms) が空の行は、どの JVM か確定できないため載せていません', top2)

    def test_r1_histograms_without_metadata_are_not_called_date_ordered(self):
        builder = report.ReportOverview()
        root = self.work / 'r1'
        perf = root / 'front/logs/intra-web/mid/task-r1/perf'
        perf.mkdir(parents=True)
        report.write_csv(perf / 'cpu_sched.csv', 'epoch,jboss_cpu_cores', [(1792800000, 0.5), (1792800010, 0.5)])
        for name, n in (('histo_1.txt', 10), ('histo_2.txt', 50)):
            (perf / name).write_text(builder._histo_text([(n, n * 16, 'org.example.Sample', '')]), encoding='utf-8')
        out = root / 'out'
        report.run_report('-InputPath', root, '-OutputPath', out, '-NoItemGuide', '-NoPremise', '-MemoryLeakAnalysis')
        leak = text_of(report.read_sheets(next(out.rglob('perf_report_*.xlsx')))['メモリリーク分析'])
        self.assertNotIn('日時順で前後を判定します', leak)
        self.assertIn('メタデータが無いファイルは既定では比べません', leak)
        self.assertTrue('比較できません' in leak or '単一時点' in leak)
        self.assertNotIn('テスト前後の ', leak.split('検出・分析対象ファイル一覧')[0])

    def test_r8_cpu_chart_separates_all_samples_and_busy_p95(self):
        t = 1792800000
        sched = [(t + i * 5, 0.01) for i in range(95)] + [(t + 475 + i * 5, 0.90) for i in range(5)]
        sheets, digest = self.task('r8', {
            'cpu_env.csv': ('category,key,value', [('ecs', 'container_cpu_units', 1024), ('judgement', 'share_vcpu', 1)]),
            'cpu_sched.csv': ('epoch,jboss_cpu_cores', sched),
        })
        charts = '\n'.join(text_of(s) for n, s in sheets.items() if 'グラフ' in n)
        self.assertIn('アイドルを含む全取得', charts)
        self.assertIn('負荷中（最大の 25% 以上かつ 0.05 コア以上）の 95% 値', charts)
        self.assertNotIn('取り分 (100%) 以内に収まっています', charts)
        self.assertEqual(1.5, digest['ana']['Cpu']['FinalVcpu'])

    def test_wording_psi_and_throughput(self):
        ps = report.SCRIPT.read_text(encoding='utf-8-sig')
        self.assertIn('20% 以上で ▲ 注意です。10% 以上 20% 未満は所見にはせず、推奨コア数だけ 1.2 倍します。', ps)
        self.assertNotIn('10% 以上は CPU の待ちがあります', ps)
        self.assertIn('全リスナーのスループット（リクエスト合計 ÷ 観測秒）は ', ps)
        self.assertNotIn('未名 (アプリ/ライブラリ)', ps)
        self.assertIn('（90% 以上で ▲ 注意。満杯が 1 回以上なら ■ 要対応で、JIT が止まります）', ps)


if __name__ == '__main__':
    unittest.main()
