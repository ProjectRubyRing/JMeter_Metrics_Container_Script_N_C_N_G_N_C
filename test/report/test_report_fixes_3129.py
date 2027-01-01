"""Regression tests for report 3.12.9 (JFR aggregates per JVM, leak guide pack setting, stale types, XML-invalid characters, cell length limit, C# row scans)."""
import csv
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

import test_report_overview as report

FIXTURE = Path(__file__).resolve().parents[1] / 'fixtures' / 'perf_sample'
# 2026-10-24 23:11:40 +09:00 = 1792851100 (perf_meta.csv の start_epoch)。データは 23:11:45 ～ 23:14:15
OLD_JVM = 1792851000000      # 23:10:00 +09:00 に起動した JVM
NEW_JVM = 1792851200000      # 23:13:20 +09:00 に起動した JVM (再起動)


def add_jvm_column(path, rows_by_jvm):
    """jfr_*.csv を perf-metrics.sh 3.3.2 以降の形 (末尾に jvm_start_ms、JVM ごとの行) にする。"""
    with path.open(newline='', encoding='utf-8') as f:
        reader = list(csv.reader(f))
    header = reader[0] + ['jvm_start_ms']
    body = []
    for jvm, rows in rows_by_jvm:
        body.extend(r + [str(jvm)] for r in rows)
    with path.open('w', newline='', encoding='utf-8') as f:
        w = csv.writer(f, lineterminator='\n')
        w.writerow(header)
        w.writerows(body)


def make_two_jvm_perf(root):
    perf = root / 'front' / 'logs' / 'intra-web' / 'mid' / '20261024141140-6jlezcax' / 'perf'
    shutil.copytree(FIXTURE, perf)
    # 上位の表: 古い JVM と新しい JVM で別のメソッド・ロック・I/O・VM 操作・環境の値にする
    add_jvm_column(perf / 'jfr_hot_methods.csv', [
        (OLD_JVM, [[str(i), 'app.OldJvm.method%d' % i, str(100 - i), '10.000'] for i in range(1, 51)]),
        (NEW_JVM, [['1', 'app.NewJvm.hot', '70', '70.000'], ['2', 'app.NewJvm.warm', '30', '30.000']]),
    ])
    add_jvm_column(perf / 'jfr_contention.csv', [
        (OLD_JVM, [['1', 'monitor-enter', 'java.lang.Object', 'app.OldJvm.lock', '10', '99999.000', '50.000']]),
        (NEW_JVM, [['1', 'monitor-enter', 'java.lang.Object', 'app.NewJvm.lock', '5', '2000.000', '20.000']]),
    ])
    add_jvm_column(perf / 'jfr_io.csv', [
        (OLD_JVM, [['1', 'socket-read', 'old-db:3306', '10', '50000.000', '100.000', '1024']]),
        (NEW_JVM, [['1', 'socket-read', 'new-db:3306', '10', '12000.000', '100.000', '1024']]),
    ])
    add_jvm_column(perf / 'jfr_vm_operations.csv', [
        (OLD_JVM, [['1', 'vm-operation', 'OldOperation (safepoint)', '1', '1.000', '1.000']]),
        (NEW_JVM, [['1', 'vm-operation', 'NewOperation (safepoint)', '1', '1.000', '1.000']]),
    ])
    add_jvm_column(perf / 'jfr_env.csv', [
        (OLD_JVM, [['jvm', 'jvmVersion', 'old-jvm-version']]),
        (NEW_JVM, [['jvm', 'jvmVersion', 'new-jvm-version']]),
    ])
    with (perf / 'jfr_stats.csv').open(newline='', encoding='utf-8') as f:
        stats = list(csv.reader(f))
    add_jvm_column(perf / 'jfr_stats.csv', [(NEW_JVM, stats[1:])])
    return perf.parents[4]


def sheet_text(sheet):
    return '\n'.join(str(v) for v in sheet.values() if v is not None)


class ReportFixes3129(unittest.TestCase):
    def setUp(self):
        report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)

    def test_jfr_aggregates_use_the_jvm_running_at_the_end_of_the_period(self):
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            source = make_two_jvm_perf(root)
            out = root / 'out'
            log = report.run_report('-InputPath', source, '-OutputPath', out, '-NoItemGuide', '-NoPremise', '-MemoryLeakGuide')
            self.assertIn('JFR の上位の集計', log)
            sheets = report.read_sheets(next(out.rglob('perf_report_*.xlsx')))
            top = sheet_text(sheets['②JFR上位'])
            # 期間の終わりに動いていた (新しい) JVM の順位だけ。古い JVM の 50 件で上限が埋まらない
            self.assertIn('app.NewJvm.hot', top)
            self.assertIn('app.NewJvm.lock', top)
            self.assertIn('new-db:3306', top)
            self.assertIn('NewOperation (safepoint)', top)
            self.assertNotIn('app.OldJvm', top)
            self.assertNotIn('old-db', top)
            self.assertIn('JBoss の JVM が 2 個', top)
            rec = sheet_text(sheets['②JFR記録'])
            self.assertIn('new-jvm-version', rec)
            self.assertNotIn('old-jvm-version', rec)
            # jvm_start_ms は JVM を区別するための列で、表示する列ではない
            for name in ('②JFR上位', '②JFR記録', '②JVM統計（JFR）'):
                self.assertNotIn('jvm_start_ms', sheets[name].values(), name)
            summary = sheet_text(sheets['サマリー'])
            self.assertIn('最も CPU を使ったメソッド: app.NewJvm.hot', summary)
            self.assertIn('JFR の記録には JBoss の JVM が 2 個 (途中で再起動) 含まれています', summary)
            # メモリリーク調査のシート: pack にヒープダンプを含める設定は perf-metrics.sh の PERF_PACK_HPROF
            leak = sheet_text(sheets['メモリリーク調査'])
            self.assertIn('PERF_PACK_HPROF=true', leak)
            self.assertNotIn('PERF_PACK_HEAPDUMP', leak)
            self.assertIn('perf-metrics.sh 3.3.1 ～ 3.3.9 に追加できます', leak)
            self.assertIn('9 か所に追加・置き換え', leak)

            # -To で再起動の前に絞ると、そのときに動いていた (古い) JVM の集計になる
            out2 = root / 'out2'
            report.run_report('-InputPath', source, '-OutputPath', out2, '-NoItemGuide', '-NoPremise',
                              '-To', '2026-10-24T23:13:00+09:00')
            top2 = sheet_text(report.read_sheets(next(out2.rglob('perf_report_*.xlsx')))['②JFR上位'])
            self.assertIn('app.OldJvm.method1', top2)
            self.assertNotIn('app.NewJvm', top2)

    def test_types_left_by_an_older_version_stop_with_guidance(self):
        # 同じ PowerShell で以前の版を実行した後は、その版の C# の型 (PerfRpt) が残る。新しいメソッドが無いまま途中で
        # 失敗せず、最初に PowerShell の開き直しを案内して止まる
        with tempfile.TemporaryDirectory() as work:
            cmd = ("Add-Type -TypeDefinition 'public class PerfRpt { }'; "
                   "try { & '%s' -InputPath '%s' -OutputPath '%s' -NoItemGuide -NoPremise | Out-Null; 'NO ERROR' } "
                   "catch { 'ERR ' + $_.Exception.Message }") % (report.SCRIPT, FIXTURE, Path(work) / 'out')
            result = subprocess.run([report.SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', cmd],
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
            try:
                out = result.stdout.decode('utf-8')
            except UnicodeDecodeError:
                out = result.stdout.decode('mbcs' if os.name == 'nt' else 'utf-8', 'replace')
            self.assertIn('ERR ', out)
            self.assertIn('3.12.8 以前', out)
            self.assertIn('PowerShell のウィンドウを開き直してから実行してください', out)
            self.assertFalse(list((Path(work) / 'out').rglob('*.xlsx')))

    def test_characters_not_allowed_in_xml_are_dropped(self):
        # 難読化されたクラス名・スレッド名などに XML 1.0 で使えない U+FFFE・U+FFFF があっても、ブックの XML が壊れず
        # (Excel が修復を求めない)、比較サマリーの再出力 (-SummaryFrom) でそのブックの比較用の情報を読み直せる
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            perf = root / 'front' / 'logs' / 'intra-web' / 'mid' / '20261024141140-6jlezcax' / 'perf'
            shutil.copytree(FIXTURE, perf)
            hot = perf / 'jfr_hot_methods.csv'
            with hot.open(newline='', encoding='utf-8') as f:
                rows = list(csv.reader(f))
            rows[1][1] = 'app.Bad\uffffName\ufffe.run'
            with hot.open('w', newline='', encoding='utf-8') as f:
                csv.writer(f, lineterminator='\n').writerows(rows)
            out = root / 'out'
            report.run_report('-InputPath', perf.parents[4], '-OutputPath', out, '-NoItemGuide', '-NoPremise')
            book = next(out.rglob('perf_report_*.xlsx'))
            with zipfile.ZipFile(book) as z:
                for name in z.namelist():
                    if name.endswith('.xml') or name.endswith('.rels'):
                        try:
                            ET.fromstring(z.read(name))
                        except ET.ParseError as e:
                            self.fail('%s: %s' % (name, e))
            sheets = report.read_sheets(book)
            self.assertIn('最も CPU を使ったメソッド: app.BadName.run', sheet_text(sheets['サマリー']))
            self.assertIn('app.BadName.run', sheet_text(sheets['②JFR上位']))
            before = set(out.rglob('perf_summary_*.xlsx'))
            log = report.run_report('-SummaryFrom', out, '-SummaryAll', '-NoItemGuide')
            self.assertNotIn('読めないファイル', log)
            self.assertTrue(set(out.rglob('perf_summary_*.xlsx')) - before)

    def test_text_longer_than_an_excel_cell_is_clipped(self):
        # Excel のセルに入るのは 32,767 文字まで (超えるとブックを開けない)。収集ログ・jvm_info.txt の長い行は省いて書く
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            perf = root / 'front' / 'logs' / 'intra-web' / 'mid' / '20261024141140-6jlezcax' / 'perf'
            shutil.copytree(FIXTURE, perf)
            with (perf / 'collector.log').open('a', encoding='utf-8', newline='\n') as f:
                f.write('2026-10-24 23:14:00 [perf-metrics] [main] WARN ' + 'x' * 40000 + '\n')
            with (perf / 'jvm_info.txt').open('a', encoding='utf-8', newline='\n') as f:
                f.write('# long line\n' + 'y' * 40000 + '\n')
            out = root / 'out'
            report.run_report('-InputPath', perf.parents[4], '-OutputPath', out, '-NoItemGuide', '-NoPremise')
            sheets = report.read_sheets(next(out.rglob('perf_report_*.xlsx')))
            for name, sheet in sheets.items():
                for ref, value in sheet.items():
                    self.assertLessEqual(len(str(value)), 32767, (name, ref))
            mark = ' …(以下省略。全 40,000 文字)'
            log = [v for v in sheets['収集ログ'].values() if str(v).startswith('x' * 100)]
            self.assertEqual(len(log), 1)
            self.assertTrue(log[0].endswith(mark))
            self.assertEqual(len(log[0]), 32767)
            info = [v for v in sheets['収集情報'].values() if str(v).startswith('y' * 100)]
            self.assertEqual(len(info), 1)
            self.assertTrue(info[0].endswith(mark))

    def test_row_scan_helpers_keep_the_powershell_semantics(self):
        # グラフの概況・所見の行ごとの走査を移した C# のメソッド (文字・空欄のセルは数えない、同じ最大値は先の行、など)
        text = report.SCRIPT.read_bytes().decode('utf-8-sig')
        src = re.search(r"\$PerfRptSource = @'\r?\n(.*?)\r?\n'@", text, re.S).group(1)
        with tempfile.TemporaryDirectory() as work:
            cs = Path(work) / 'perfrpt.cs'
            cs.write_text(src, encoding='utf-8')
            ps = Path(work) / 'probe.ps1'
            ps.write_text(r'''
$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition ([IO.File]::ReadAllText($args[0]))
$rows = New-Object 'System.Collections.Generic.List[object]'
# 列 0 = 日時 (シリアル値)、列 1 = 値 (文字・空欄を含む)、列 2 = 上限
foreach ($r in @(@(1.0, 2.0, 4.0), @(2.0, '－', 4.0), @(3.0, 5.0, 4.0), @(4.0, $null, 4.0), @(5.0, 5.0, 0.0), @(6.0, 1.5, 4.0))) { $rows.Add([object[]]$r) }
$o = [ordered]@{}
$o.series = [PerfRpt]::SeriesStat($rows, 1, 0, 5)
$o.peak = [PerfRpt]::PeakTime($rows, 1, 0, 0, 5)
$o.span = [PerfRpt]::SpanTimes($rows, 1, 0, 0, 5, 4.5)
$o.gt2 = [PerfRpt]::CountCmp($rows, 1, 0, 5, 1, 2.0)
$o.atLimit = [PerfRpt]::CountAtLimit($rows, 1, 2, 0, 5)
$o.cpu = [PerfRpt]::CpuPart($rows, 1, 2, 1.0)
$l = New-Object 'System.Collections.Generic.List[double]'
foreach ($v in @(9, 1, 1, 2, 2, 3, 3, 4, 5, 6)) { $l.Add([double]$v) }
$o.trend = [PerfRpt]::Trend($l)
$o.trough = [PerfRpt]::TroughOf($l)
$o.short = ($null -eq [PerfRpt]::TroughOf((New-Object 'System.Collections.Generic.List[double]')))
$o | ConvertTo-Json -Compress
''', encoding='utf-8-sig')  # Windows PowerShell 5.1 は BOM の無いファイルを ANSI で読む
            result = subprocess.run([report.SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(ps), str(cs)],
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
            out = result.stdout.decode('utf-8', 'replace')
            self.assertEqual(0, result.returncode, out)
            v = json.loads(out.strip().splitlines()[-1])
        self.assertEqual([4, 5.0, 13.5, 0], v['series'])       # 2.0・5.0・5.0・1.5 (文字・空欄は除く)。1.5 があるので整数ではない
        self.assertEqual(3.0, v['peak'])                       # 最大 5.0 が 2 回: 先の行 (日時 3.0)
        self.assertEqual([3.0, 5.0], v['span'])               # 4.5 以上だった最初と最後
        self.assertEqual(2, v['gt2'])
        self.assertEqual(1, v['atLimit'])                      # 5.0 ≧ 4.0 (上限 0 の行は数えない)
        self.assertEqual([3, 8.5, 12.0], v['cpu'])            # 合計の列が 1.0 以上で、両方が数値の行 (2.0・5.0・1.5)
        self.assertEqual([5.0, 5.5, 0], v['trend'])            # 最初の 2 個の平均 5.0 → 最後の 2 個の平均 5.5 (差が最大 9 の 10% 未満 = 横ばい)
        self.assertEqual([1.0, 4.0, 6.0, 6.0], v['trough'])    # 先頭 1 個を除き 3 等分: 前半の最小 1、後半の最小 4、最大 6、後半の最大 6
        self.assertTrue(v['short'])


if __name__ == '__main__':
    unittest.main()
