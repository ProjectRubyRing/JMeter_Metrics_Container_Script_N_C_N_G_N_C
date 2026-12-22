"""Regression tests for collector 3.3.7 / report 3.12.11 (class names differing only in case, stable order of the leak
candidates, NMT columns inside メモリ（MB）, comparison summary without missing wait times, wording, C# cell writers)."""
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import tempfile
import unittest
import xml.etree.ElementTree as ET

import test_report_overview as report
from test_report_fixes_3129 import FIXTURE


def text_of(sheet):
    return '\n'.join(str(v) for v in sheet.values() if v is not None)


class ReportFixes31211(unittest.TestCase):
    def setUp(self):
        report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)
        self.work = Path(tempfile.mkdtemp(prefix='perf31211_'))
        self.addCleanup(shutil.rmtree, self.work, True)

    def powershell(self, body):
        """Run a script with the embedded C# types and the small text helpers of the report loaded."""
        ps = report.SCRIPT.read_text(encoding='utf-8-sig').replace('\r\n', '\n')
        source = max(re.findall(r"^\$\w+ = @'\n(.*?)\n'@", ps, re.S | re.M), key=lambda s: 'public class PerfRpt' in s)
        self.assertIn('public class PerfRpt', source)
        (self.work / 'PerfRpt.cs').write_text(source, encoding='utf-8')
        helpers = [re.search(r'^function Dur-Jp\(.*?^\}\n', ps, re.S | re.M).group(0)]
        for start in ('function Dur-JpIn(', '$JpSpaceRe = ', 'function Tidy-Jp(', 'function Cmp-FindText('):
            helpers.append(next(line for line in ps.split('\n') if line.startswith(start)) + '\n')
        script = self.work / 'probe.ps1'
        script.write_text(
            "$ErrorActionPreference = 'Stop'\n[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false\n"
            + "Add-Type -TypeDefinition ([IO.File]::ReadAllText('" + str(self.work / 'PerfRpt.cs') + "'))"
            + (' -ReferencedAssemblies ' + re.search(r'Add-Type -TypeDefinition \$PerfRptSource.*?-ReferencedAssemblies ([^\n]+)', ps).group(1)
               if re.search(r'Add-Type -TypeDefinition \$PerfRptSource.*?-ReferencedAssemblies ', ps) else '')
            + '\n' + ''.join(helpers) + body, encoding='utf-8-sig')
        r = subprocess.run([report.SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(script)],
                           stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        out = r.stdout.decode('utf-8', 'replace').replace('\r\n', '\n')
        self.assertEqual(0, r.returncode, out)
        return out

    def leak_sheets(self, name, before, after):
        builder = report.ReportOverview()
        root = self.work / name
        perf = root / f'front/logs/intra-web/mid/task-{name}/perf'
        perf.mkdir(parents=True)
        report.write_csv(perf / 'cpu_sched.csv', 'epoch,jboss_cpu_cores', [(1792800000, 0.5), (1792800010, 0.5)])
        for phase, rows in (('before', before), ('after', after)):
            (perf / f'histo_{phase}.txt').write_text(builder._histo_text(rows), encoding='utf-8')
        builder._mark_phases(perf)
        out = root / 'out'
        report.run_report('-InputPath', root, '-OutputPath', out, '-NoItemGuide', '-NoPremise', '-MemoryLeakAnalysis')
        return report.read_sheets(next(out.rglob('perf_report_*.xlsx')))

    def candidates(self, sheet):
        """Text of the メモリリーク疑い候補 section, line by line."""
        lines = text_of(sheet).split('\n')
        first = next(i for i, line in enumerate(lines) if line.startswith('■ メモリリーク疑い候補'))
        last = next((i for i in range(first + 1, len(lines)) if lines[i].startswith('■ ') and '集計' in lines[i]), len(lines))
        return lines[first:last]

    def test_leak_class_names_are_case_sensitive(self):
        """Obfuscated classes can differ only in case (a.b.C / a.b.c). They are two classes in Java and two candidates."""
        mb = 1048576
        cand = self.candidates(self.leak_sheets(
            'case',
            [(100, 2 * mb, 'org.example.Cache', ''), (100, 2 * mb, 'org.example.cache', '')],
            [(9000, 60 * mb, 'org.example.Cache', ''), (7000, 40 * mb, 'org.example.cache', '')])['メモリリーク分析'])
        self.assertTrue(any('org.example.Cache' in line for line in cand), cand)
        self.assertTrue(any('org.example.cache' in line for line in cand), cand)

    def test_leak_candidates_with_equal_scores_are_in_name_order(self):
        """Candidates with the same score were listed in the order of a hash table, which changes on every run."""
        mb = 1048576
        names = ['org.example.p%02d.Holder' % i for i in range(1, 9)]
        cand = self.candidates(self.leak_sheets(
            'order', [(100, 2 * mb, n, '') for n in names], [(9000, 60 * mb, n, '') for n in reversed(names)])['メモリリーク分析'])
        seen = []
        for line in cand:
            for n in re.findall(r'org\.example\.p\d\d\.Holder', line):
                if n not in seen:
                    seen.append(n)
        self.assertEqual(names, seen)

    def test_nmt_columns_stay_inside_the_memory_group(self):
        """The band メモリ（MB） of ②JVM統計（JFR） is one continuous range (the NIO buffers follow it)."""
        root = self.work / 'nmt'
        perf = root / 'front/logs/intra-web/mid/20261024141140-6jlezcax/perf'
        shutil.copytree(FIXTURE, perf)
        lines = (perf / 'jfr_stats.csv').read_text(encoding='utf-8').splitlines()
        head = lines[0].split(',')
        res, com = head.index('nmt_reserved_mb'), head.index('nmt_committed_mb')
        rows = [line.split(',') for line in lines[1:]]
        for r in rows:
            r[res], r[com] = '4096.0', '2048.0'
        (perf / 'jfr_stats.csv').write_text('\n'.join(','.join(r) for r in [head] + rows) + '\n', encoding='utf-8')
        out = root / 'out'
        report.run_report('-InputPath', root, '-OutputPath', out, '-NoItemGuide', '-NoPremise')
        sheet = report.read_sheets(next(out.rglob('perf_report_*.xlsx')))['②JVM統計（JFR）']
        bands = [v for ref, v in sheet.items() if re.fullmatch(r'[A-Z]+4', ref) and v]
        self.assertEqual(1, bands.count('メモリ（MB）'), bands)
        self.assertEqual(1, bands.count('NIO バッファ'), bands)
        self.assertEqual(len(bands), len(set(bands)), bands)
        order = [v for ref, v in sheet.items() if re.fullmatch(r'[A-Z]+6', ref) and v]
        self.assertLess(order.index('nmt_committed_mb'), order.index('direct_buffer_count'))

    def test_comparison_shows_only_the_wait_values_that_were_measured(self):
        """Without AverageBlockingTime etc. the summary said 最大待ち － ms・平均待ちスレッド最大 －."""
        builder = report.ReportOverview()
        root = self.work / 'waits'
        for task in ('task-one', 'task-two'):
            builder._db_task(root, task, 20, 20, [0, 5, 9, 12])
        out = root / 'out'
        report.run_report('-InputPath', root, '-OutputPath', out, '-NoItemGuide', '-NoRecommendedMetrics', '-NoPremise')
        text = text_of(report.read_sheets(next(out.rglob('perf_summary_*.xlsx')))['サマリー'])
        line = next(ln for ln in text.split('\n') if '空き接続の待ちが計' in ln)
        self.assertNotIn('－', line)
        self.assertNotIn('最大の待ち時間', line)
        # The per-task report had the same gaps: (最大待ち時間 － ms、…), 平均保持 － ms, 失敗 － 件
        for book in out.rglob('perf_report_*.xlsx'):
            for ln in text_of(report.read_sheets(book)['サマリー']).split('\n'):
                self.assertNotRegex(ln, r'－ (?:ms|件|回)|最大 －', ln)
                self.assertNotRegex(ln, r'(?:ms|MB)(?:です|でした)', ln)

    def test_types_of_another_build_with_the_same_version_stop_with_guidance(self):
        """The version number alone does not tell two builds of 3.12.11 apart (the C# source of the first one lacks methods)."""
        version = re.search(r"^\$Version = '([\d.]+)'", report.SCRIPT.read_text(encoding='utf-8-sig'), re.M).group(1)
        cmd = ("Add-Type -TypeDefinition 'public class PerfRpt { public const string BuildVersion = \"%s\"; }'; "
               "[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false; "
               "try { & '%s' -InputPath '%s' -OutputPath '%s' -NoItemGuide -NoPremise | Out-Null; 'NO ERROR' } "
               "catch { 'ERR ' + $_.Exception.Message }") % (version, report.SCRIPT, FIXTURE, self.work / 'out')
        r = subprocess.run([report.SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', cmd],
                           stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        out = r.stdout.decode('utf-8', 'replace')
        self.assertIn('ERR ', out)
        self.assertIn('PowerShell のウィンドウを開き直してから実行してください', out)

    def test_japanese_spacing_helpers(self):
        out = self.powershell(r'''
$in = @('最大は 17 本 でした。 次の文', '期間が 約 9 分 です', '使用量は 20 MB です。', 'Old ÷ 最大ヒープ', '（A） の値', '「x」 が増加', 'P95 (95% 値) は 3 ms')
$rows = @{ tidy = @($in | ForEach-Object { Tidy-Jp $_ })
    dur = @((Dur-JpIn 45), (Dur-JpIn 130), (Dur-JpIn $null))
    find = @((Cmp-FindText '根拠は下の「詳細分析: CPU」'), (Cmp-FindText '下の「詳細分析: ヒープ」を参照')) }
'JSON:' + ($rows | ConvertTo-Json -Compress)
''')
        got = json.loads(out.split('JSON:', 1)[1])
        self.assertEqual(['最大は 17 本でした。次の文', '期間が約 9 分です', '使用量は 20 MB です。', 'Old ÷ 最大ヒープ', '（A）の値',
                          '「x」が増加', 'P95 (95% 値) は 3 ms'], got['tidy'])
        self.assertEqual([' 45 秒', '約 2 分 10 秒', '－'], got['dur'])
        self.assertEqual(['根拠は、タスクごとのブックの「詳細分析: CPU」', 'タスクごとのブックの「詳細分析: ヒープ」を参照'], got['find'])

    def test_csharp_writers_keep_the_powershell_output(self):
        """The JSON strings and the rows of the small tables are written by C# since 3.12.11."""
        out = self.powershell(r'''
$sb = New-Object System.Text.StringBuilder
foreach ($c in (@(0..0x2FF) + @(0x3042, 0xD7FF, 0xE000, 0xFFFD, 0xFFFE, 0xFFFF))) { [void]$sb.Append([char]$c) }
$all = $sb.ToString()
$leaf = @('x"y\z', 1.5, 3, $true, $null, [double]::NaN, ([datetime]'2026-12-21T01:02:03')) | ForEach-Object { [PerfRpt]::JsonLeaf($_) }
'JSON:{"all":' + [PerfRpt]::JsonLeaf($all) + ',"leaf":[' + ($leaf -join ',') + '],"list":' + ($(if ($null -eq [PerfRpt]::JsonLeaf(@(1, 2))) { 'true' } else { 'false' })) + '}'
$xml = New-Object System.Text.StringBuilder
$merges = New-Object System.Collections.Generic.List[string]
$rows = New-Object System.Collections.Generic.List[object]
$rows.Add(@('a<b', 1.25, $null)); $rows.Add(@(@{ V = '改行あり' + "`n" + '2 行目'; F = 'wrap' }, 'text', ''))
$next = [PerfRpt]::SecRows($rows, [string[]]@('text', 'dec2', 'wrap'), [int[]]@(1, 2, 3), [int[]]@(0, 0, 1), @{ text = 5; dec2 = 6; wrap = 7 }, 1,
    [double[]]@(10, 10, 10, 10), [string[]]@('', 'A', 'B', 'C', 'D'), 9, $xml, $merges)
'NEXT:' + $next + ' MERGES:' + ($merges -join ' ')
'XML:<r>' + $xml.ToString().Replace("`n", '&#10;') + '</r>'
''')
        got = json.loads(next(ln for ln in out.split('\n') if ln.startswith('JSON:'))[5:])
        self.assertEqual(''.join(map(chr, list(range(0x300)) + [0x3042, 0xD7FF, 0xE000, 0xFFFD, 0xFFFE, 0xFFFF])), got['all'])
        self.assertEqual(['x"y\\z', 1.5, 3, True, None, None, '2026-12-21T01:02:03'], got['leaf'])
        self.assertTrue(got['list'])
        self.assertIn('NEXT:11 MERGES:C9:D9 C10:D10', out)
        root = ET.fromstring(next(ln for ln in out.split('\n') if ln.startswith('XML:'))[4:])
        self.assertEqual([('9', None), ('10', '33')], [(r.get('r'), r.get('ht')) for r in root])
        self.assertEqual([('A9', '5', 'a<b'), ('B9', '6', '1.25'), ('C9', '7', ''), ('D9', '7', ''),
                          ('A10', '7', '改行あり\n2 行目'), ('B10', '6', 'text'), ('C10', '7', ''), ('D10', '7', '')],
                         [(c.get('r'), c.get('s'), ''.join(c.itertext())) for r in root for c in r])


if __name__ == '__main__':
    unittest.main()
