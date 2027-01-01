"""Regression tests for report 3.13.2 / collector 3.3.9: top threads whose sampling times differ from the summary, one tar out of
several on PATH, a script that can be saved as ANSI (CP932), and the wording of the metaspace / NMT / comparison descriptions.

usage: python test/report/test_report_fixes_3132.py   (HPROF_TEST_POWERSHELL = the PowerShell to use)
"""
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import unittest

import test_report_overview as report

FIXTURES = Path(__file__).resolve().parents[1] / 'fixtures'
SAMPLE = FIXTURES / 'perf_sample'
TOP_SUMMARY = 'timestamp,epoch,load1,cpu_us,cpu_sy,cpu_id'
TOP_THREADS = 'timestamp,epoch,rank,tid,thread,state,cpu_pct,time'
JSTAT = 'timestamp,epoch,uptime_s,EC,EU,OC,OU,MC,MU,YGC,YGCT,FGC,FGCT,GCT'
DATASOURCE = ('timestamp,epoch,ds_type,ds_name,jndi_name,statistics_enabled,min_pool_size,max_pool_size,blocking_timeout_ms,ActiveCount,AvailableCount,'
              'InUseCount,IdleCount,MaxUsedCount,WaitCount,BlockingFailureCount,TimedOut,CreatedCount,DestroyedCount,AverageUsageTime,TotalUsageTime,TotalBlockingTime')
START = 1792851100


def texts(sheet):
    return [str(v) for v in sheet.values() if v is not None]


def find(sheet, start):
    """The first cell text that contains start."""
    return next((t for t in texts(sheet) if start in t), '')


def section_row(sheet, title, label):
    """Column C of the first row below the heading title whose column A is label."""
    rows = sorted(int(k[1:]) for k in sheet if re.fullmatch(r'A\d+', k))
    top = next(r for r in rows if str(sheet['A%d' % r]).startswith(title))
    return next(sheet.get('C%d' % r, '') for r in rows if r > top and sheet['A%d' % r] == label)


def column(sheet, header):
    """Values of the data column whose heading (row 5) is header."""
    col = next(re.sub(r'\d', '', k) for k, v in sheet.items() if v == header and re.sub(r'\D', '', k) == '5')
    return [sheet.get('%s%d' % (col, r), '') for r in range(7, 7 + 40) if sheet.get('A%d' % r)]


def relabel(meta, path):
    """Move a copied perf_meta.csv to another container / service / task (the report reads them from the log path)."""
    text = re.sub(r'/mnt/logs/[\w-]+/logs/[\w-]+/mid/[^/,"]+', '/mnt/logs/' + path, meta.read_text(encoding='utf-8'))
    text = re.sub(r'(?m)^(container,log_id,).*$', lambda m: m.group(1) + path.rsplit('/', 1)[1], text)
    with open(meta, 'w', encoding='utf-8', newline='') as out:
        out.write(text)


def program(name, indent=''):
    """One function of the program part of the report script (indent = the indentation of a function inside another one)."""
    source = report.SCRIPT.read_text(encoding='utf-8-sig')
    main = re.search(r'(?s)<#PERFRPT-MAIN\r?\n(.*?)\r?\nPERFRPT-MAIN#>', source).group(1)
    return re.search(r'(?ms)^%sfunction %s\b.*?^%s}\r?$' % (indent, re.escape(name), indent), main).group(0)


def powershell(code, env=None):
    with tempfile.TemporaryDirectory() as work:
        script = Path(work) / 'run.ps1'
        script.write_text('[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)\n' + code, encoding='utf-8-sig')
        r = subprocess.run([report.SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(script)],
                           stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env)
    out = r.stdout.decode('utf-8', 'replace')
    if r.returncode:
        raise AssertionError(out)
    return out


class ReportFixes3132(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)
        work = tempfile.TemporaryDirectory()
        cls.addClassCleanup(work.cleanup)
        root = Path(work.name)

        def perf(comp, svc, task):
            d = root / 'in' / comp / 'logs' / svc / 'mid' / task / 'perf'
            d.mkdir(parents=True)
            return d

        # 実際の top: 概要 (top) とスレッド (top -H) は別のプロセスなので、取得の時刻が 2 秒ずれる。最後のスレッドは離れすぎている
        d = perf('front', 'intra-web', 'shifted')
        report.write_csv(d / 'os_top_summary.csv', TOP_SUMMARY,
                         [('', START + 10 * i, 1.0, 50.0, 5.0, 45.0) for i in range(6)])
        report.write_csv(d / 'os_top_threads.csv', TOP_THREADS,
                         [('', START + 10 * i + 2, rank, 700 + rank, 'default task-%d' % rank, 'S', cpu, '0:01.00')
                          for i in range(5) for rank, cpu in ((1, 20.0 + i), (2, 5.0))] + [('', START + 300, 1, 701, 'default task-1', 'S', 99.0, '0:01.00')])
        # メタスペース: 起動直後だけ増える / 負荷中も増え続ける / ほぼ一定 / 途中まで増えて後半は横ばい (GC 時間率 6% にする)。
        # CPU・NMT のデータは起動直後だけ増えるタスクに入れる
        shapes = {'startup': [26.0] + [80.0 + 0.1 * i for i in range(19)], 'growing': [60.0 + 3.0 * i for i in range(20)], 'steady': [80.0 + 0.01 * i for i in range(20)],
                  'plateau': [14.0, 30.0, 53.0, 60.0, 67.0, 74.0, 80.0, 81.0] + [81.5 + 0.01 * i for i in range(12)]}
        for name, mu in shapes.items():
            d = perf('front', 'intra-web', name)
            gct = 0.6 if name == 'plateau' else 0.01
            report.write_csv(d / 'jvm_jstat_gc.csv', JSTAT,
                             [('', START + 10 * i, 10 * (i + 1), 102400, 51200, 409600, 102400, int(m * 1024) + 2048, int(m * 1024), i, gct * i, 0, 0, gct * i)
                              for i, m in enumerate(mu)])
            heap = [64, 128, 256, 512, 512, 512, 512, 512]
            rest = [200, 205, 210, 210, 210, 210, 210, 210] if name == 'startup' else [200, 220, 240, 260, 280, 300, 320, 340]
            report.write_csv(d / 'jvm_nmt.csv', 'timestamp,epoch,category,reserved_kb,committed_kb',
                             [('', START + 20 * i, cat, 2097152, kb * 1024) for i, (h, r) in enumerate(zip(heap, rest))
                              for cat, kb in (('Total', h + r), ('Java Heap', h), ('Thread', r))])
        # 待ちの件数は 0 のままだが、待ち時間の合計が増えるプール (区間の平均で、使用中 5 本 + 待ち 4 本) と、上限に達しただけのプール
        report.write_csv(root / 'in/front/logs/intra-web/mid/growing/perf/cli_datasource.csv', DATASOURCE, [
            ('', START + 10 * i, 'ds', name, 'java:/' + name, 'true', 0, 5, 30000, 5, 0, 5, 0, 5, 0, 0, 0, 5, 0, 80, usage * i, blocked * i)
            for i in range(8) for name, usage, blocked in (('BlockedDS', 50000, 40000), ('FullDS', 53000, 0))])
        for f in ('cpu_env.csv', 'cpu_sched.csv', 'perf_meta.csv'):
            shutil.copy(SAMPLE / f, root / 'in/front/logs/intra-web/mid/startup/perf' / f)
        relabel(root / 'in/front/logs/intra-web/mid/startup/perf/perf_meta.csv', 'front/logs/intra-web/mid/startup')
        # 待ちがあっても、接続を使うスレッドの上限 (HTTP 2 + EJB 1) のため増やさないプールと、足りているプール
        d = perf('front', 'intra-web', 'pools')
        report.write_csv(d / 'cli_datasource.csv', DATASOURCE, [
            ('', START + 10 * i, 'ds', name, 'java:/' + name, 'true', 0, size, 30000, used, size - used, used, 0, used, waits * i, 0, 0, 5, 0, 80, usage * i, blocked * i)
            for i in range(8) for name, size, used, waits, usage, blocked in (('CappedDS', 3, 3, 4, 20000, 12000), ('FittingDS', 20, 8, 0, 20000, 20))])
        report.write_csv(d / 'cli_io_worker.csv', 'timestamp,epoch,worker,io-thread-count,busy-task-thread-count,core-pool-size,max-pool-size,queue-size',
                         [('', START + 10 * i, 'default', 2, 1, 2, 2, 0) for i in range(8)])
        report.write_csv(d / 'cli_threadpool.csv', 'timestamp,epoch,pool_type,pool,active,current,largest,queue,completed,tasks,rejected,hung,max',
                         [('', START + 10 * i, 'ejb3', 'default', 0, 0, 0, 0, 0, 0, 0, '', 1) for i in range(8)])
        # 軽量版 (コンテナの memory の上限なし = タスクの memory をほかのコンテナと共有) を別のサービスとして入れる
        shutil.copytree(FIXTURES / 'perf_lite_fixed', root / 'in/back/logs/sf-api/mid/lite/perf')
        relabel(root / 'in/back/logs/sf-api/mid/lite/perf/perf_meta.csv', 'back/logs/sf-api/mid/lite')
        cls.root = root
        cls.out = root / 'out'
        cls.log = report.run_report('-InputPath', root / 'in', '-OutputPath', cls.out)
        cls.books = {}
        for path in cls.out.rglob('perf_report_*.xlsx'):
            cls.books[path.stem.rsplit('_', 1)[1]] = report.read_sheets(path)
        cls.summary = report.read_sheets(next(cls.out.rglob('perf_summary_*.xlsx')))
        cls.guide = report.read_sheets(next(cls.out.rglob('perf_item_guide_*.xlsx')))

    def test_script_can_be_saved_as_ansi_without_losing_characters(self):
        text = report.SCRIPT.read_text(encoding='utf-8-sig')
        lost = sorted({'U+%04X line %d' % (ord(c), i) for i, line in enumerate(text.split('\n'), 1) for c in line
                       if ord(c) > 127 and not c.encode('cp932', 'ignore')})
        self.assertEqual([], lost)

    def test_resolve_tar_exe_returns_one_path_when_several_are_on_path(self):
        with tempfile.TemporaryDirectory() as work:
            dirs = []
            for name in ('one', 'two'):
                d = Path(work) / name
                d.mkdir()
                tar = d / ('tar.cmd' if sys.platform == 'win32' else 'tar')
                tar.write_text('@exit /b 0\n' if sys.platform == 'win32' else '#!/bin/sh\nexit 0\n')
                tar.chmod(0o755)
                dirs.append(str(d))
            code = '\n'.join([program('Resolve-TarExe'), "$env:SystemRoot = ''",
                              '$env:PATH = %s' % ' + [IO.Path]::PathSeparator + '.join("'%s'" % d.replace("'", "''") for d in dirs),
                              '$t = Resolve-TarExe',
                              "Write-Output ('TAR=' + $t.GetType().Name + '|' + $t)"])
            out = powershell(code)
        m = re.search(r'TAR=(\w+)\|(.*)', out)
        self.assertIsNotNone(m, out)
        self.assertEqual('String', m.group(1), out)
        self.assertEqual(os.path.realpath(dirs[0]).lower(), os.path.realpath(os.path.dirname(m.group(2).strip())).lower(), out)

    def test_top_threads_are_matched_to_the_nearest_summary(self):
        sheets = self.books['shifted']
        top = sheets['③top概要']
        # 2 秒ずれた取得でも、いちばん近い行に 1 位と合計が入る。対応する取得の無い行は空欄のまま (離れすぎた取得は使わない)
        self.assertEqual(['20', '21', '22', '23', '24', ''], column(top, '1 位スレッド'))
        self.assertEqual(['25', '26', '27', '28', '29', ''], column(top, '上位合計'))
        self.assertIn('上位スレッド', find(sheets['グラフ'], '1 位スレッドは最大 24'))
        self.assertIn('時刻がいちばん近い', '\n'.join(texts(self.guide['データシートの項目'])))

    def test_top_threads_by_time_keeps_exact_matches_and_prefers_the_nearest(self):
        source = report.SCRIPT.read_text(encoding='utf-8-sig')
        cs = re.search(r"(?s)\$PerfRptSource = @'\r?\n(.*?)\r?\n'@", source).group(1).replace('@@PERFRPT_VERSION@@', 'test')
        with tempfile.TemporaryDirectory() as work:
            src = Path(work) / 'perfrpt.cs'
            src.write_text(cs, encoding='utf-8')
            out = powershell("""
Add-Type -TypeDefinition ([IO.File]::ReadAllText('%s', [Text.Encoding]::UTF8)) -ErrorAction Stop
$s = 1.0 / 86400
function Rows($pairs) { $l = [Collections.Generic.List[object]]::new(); foreach ($p in $pairs) { $l.Add([object[]]@(($p[0] * $s), [double]$p[1])) }; return , $l }
function Show([string]$name, $top, $thr) {
    $r = [PerfRpt]::TopThreadsByTime((Rows $top), 0, (Rows $thr), 0, 1)
    Write-Output ($name + ': ' + ((@($top | ForEach-Object { $k = $_[0] * $s; if ($r[0].ContainsKey($k)) { '{0}/{1}' -f $r[0][$k], $r[1][$k] } else { '-' } })) -join ' '))
}
$top = @(@(100, 0), @(110, 0), @(120, 0), @(130, 0))
Show 'exact' $top @(@(100, 10), @(100, 5), @(110, 20), @(130, 30))
Show 'exact-wins' $top @(@(100, 10), @(103, 99), @(110, 20))
Show 'nearest' $top @(@(108, 1), @(111, 2), @(124, 3), @(126, 4))
Show 'too-far' $top @(@(90, 1), @(140, 2), @(95, 3), @(135, 4))
Show 'one-summary' @(, @(100, 0)) @(@(98, 7), @(108, 8))
Show 'unordered' @(@(120, 0), @(100, 0), @(110, 0)) @(@(121, 3), @(101, 1), @(111, 2))
""" % str(src).replace("'", "''"))
        got = dict(re.findall(r'(?m)^([a-z-]+): (.*?)\r?$', out))
        self.assertEqual({
            'exact': '10/15 20/20 - 30/30',
            'exact-wins': '10/10 20/20 - -',
            'nearest': '- 2/2 3/3 4/4',
            'too-far': '3/3 - - 4/4',
            'one-summary': '7/7',
            'unordered': '3/3 1/1 2/2',
        }, got, out)

    def test_metaspace_growth_at_start_up_is_not_growth_under_load(self):
        line = {k: find(self.books[k]['グラフ'], 'メタスペースの使用は') for k in ('startup', 'growing', 'steady')}
        self.assertIn('増えたのは期間の初めだけで、その後はほぼ横ばいです', line['startup'])
        self.assertIn('負荷中も増えています (最初の 10% を除くと、前半の最小', line['growing'])
        self.assertIn('安定しています', line['steady'])
        self.assertIn('期間の途中まで増え、後半はほぼ横ばいです (最初の 10% を除くと、前半の最小 53.0 MB → 後半の最小 81.6 MB)', find(self.books['plateau']['グラフ'], 'メタスペースの使用は'))

    def test_leak_signs_tell_a_plateau_from_growth(self):
        root = self.root / 'signs'
        for task in ('plateau', 'growing'):
            shutil.copytree(self.root / 'in/front/logs/intra-web/mid' / task, root / 'in/front/logs/intra-web/mid' / task)
        report.run_report('-InputPath', root / 'in', '-OutputPath', root / 'out', '-NoItemGuide', '-MemoryLeakGuide')
        signs = {}
        for path in (root / 'out').rglob('perf_report_*.xlsx'):
            sheet = report.read_sheets(path)['サマリー']
            top = next(int(k[1:]) for k, v in sheet.items() if k.startswith('A') and v.startswith('■ メモリリークの兆候'))
            signs[path.stem.rsplit('_', 1)[1]] = {sheet['A%d' % r]: (sheet.get('C%d' % r), sheet.get('E%d' % r)) for r in range(top + 2, top + 12) if sheet.get('A%d' % r)}
        self.assertEqual('増加（要確認）', signs['growing']['メタスペース'][0])
        self.assertEqual('増加後は横ばい', signs['plateau']['メタスペース'][0])
        self.assertIn('後半はほぼ横ばいです', signs['plateau']['メタスペース'][1])
        self.assertEqual('兆候なし', signs['plateau']['総合'][0])
        self.assertTrue(signs['plateau']['総合'][1].startswith('メタスペースは期間の途中まで増えましたが、後半はほぼ横ばいです。短い試験'), signs['plateau']['総合'][1])

    def test_gc_finding_names_the_threshold_and_the_target(self):
        found = [t for t in texts(self.books['plateau']['サマリー']) if '期間中の GC 時間率が 6.0% です (5% 以上で ▲ 注意、目標は 2% 未満)。' in t]
        self.assertEqual(2, len(found), found)    # 所見と、要旨の「そのほかの要対応・注意」

    def test_first_sentence_is_not_cut_inside_brackets(self):
        out = powershell(program('OvCut', indent='        ') + '''
foreach ($s in '一。二。', '率は 6% です (5% 以上。目標は 2%)。次の文。', '値（例。１）です。次', 'かっこが閉じない (一。二', '文末なし', '') { Write-Output ('[' + (OvCut $s) + ']') }
''')
        self.assertEqual(['[一]', '[率は 6% です (5% 以上。目標は 2%)]', '[値（例。１）です]', '[かっこが閉じない (一。二]', '[文末なし]', '[]'], out.replace('\r', '').strip().split('\n'))

    def test_pool_charts_explain_small_waits_and_averages_above_the_pool(self):
        pools, growing = self.books['pools']['グラフ'], self.books['growing']
        self.assertIn('平均待ちスレッド数はほぼ 0 です', '\n'.join(texts(pools)))
        self.assertNotIn('平均待ちスレッド数は最大 0.00', '\n'.join(texts(pools)))
        full = section_row(growing['サマリー'], '■ 詳細分析: DB 接続プール「FullDS」', '同時使用')
        self.assertIn('最大 5.30 (区間の長さは秒単位の取得時刻から求めるため、上限を少し超えることがあります)', full)
        # 待ちが無いのに、必要な接続数が上限を超えたとは書かない
        self.assertNotIn('待っていたスレッドを含めて', section_row(growing['サマリー'], '■ 詳細分析: DB 接続プール「FullDS」', '改善案'))

    def test_native_memory_growth_separates_the_heap(self):
        find_row = lambda k: find(self.books[k]['サマリー'], 'JVM のネイティブメモリ (NMT のコミット量) が期間中に')
        self.assertIn('264 → 722 MB。うちヒープ 64 → 512 MB、ヒープ以外 200 → 210 MB)。増えた分の大半はヒープを広げた分で', find_row('startup'))
        self.assertIn('うちヒープ 64 → 512 MB、ヒープ以外 200 → 340 MB)。増え続ける場合は「②NMT」シートで', find_row('growing'))
        self.assertIn('ヒープ以外に大きな増加はありません。', find(self.books['startup']['グラフ'], '合計 (コミット) は最初'))

    def test_cpu_counts_are_whole_numbers_and_shared_memory_is_named(self):
        text = find(self.books['startup']['グラフ'], 'コンテナの取り分 0.50 vCPU・推奨値')
        self.assertIn('推奨値 (ActiveProcessorCount) 1 個', text)
        self.assertIn('OS オンライン CPU 数 4 個', text)
        lite = self.books['lite']['サマリー']
        self.assertIn('JVM 全体のメモリはタスクの memory の', find(lite, 'JVM 全体のメモリは'))
        self.assertIn('タスクのコンテナの合計がこの値に達すると、OOM で強制終了されます', find(lite, '(ほかのコンテナと共有) に対して'))

    def test_pool_that_stays_the_same_has_a_reason_and_no_command(self):
        sheet = self.books['pools']['サマリー']
        capped, fitting = (section_row(sheet, '■ 詳細分析: DB 接続プール「%s」' % ds, '推奨設定') for ds in ('CappedDS', 'FittingDS'))
        self.assertEqual('最大プールは現在の 3 のままとします。接続を使うのは HTTP の処理スレッド (上限 2) と EE・EJB のスレッド (上限の合計 1) のため、それより多くしても効果はありません。', capped)
        self.assertEqual('最大プールは現在の 20 のままとします。', fitting)
        self.assertEqual(2, sum('(現状維持)' in t for t in texts(sheet)))

    def test_recommended_pool_is_not_smaller_than_the_measured_need(self):
        text = find(self.books['growing']['サマリー'], '「BlockedDS」: 上限に到達')
        self.assertIn('推奨 max-pool-size=11 (現在 5・', text)
        self.assertIn('必要な接続数 約 9)', text)
        self.assertIn('待っていたスレッドを含めて同時に約 9 本', find(self.books['growing']['サマリー'], '最大プールを 5 → 11 にします'))
        self.assertIn('「BlockedDS」の max-pool-size を 5 → 11、「FullDS」の max-pool-size を 5 → 7 にする (使用中の接続が最大プールに達したため',
                      find(self.books['growing']['サマリー'], '1. '))

    def test_next_step_names_the_differing_settings_in_full(self):
        text = find(self.books['startup']['サマリー'], '構成の前提と違う値 (')
        self.assertRegex(text, r'構成の前提と違う値 \(タスクの cpu・タスクの memory・このコンテナの cpu など \d+ 項目\) を確認する')

    def test_comparison_texts_have_units_and_no_empty_comparison(self):
        charts = '\n'.join(texts(self.summary['グラフ']))
        self.assertRegex(charts, r'この指標を取得できたタスクは 1 個だけです \([0-9.,]+ (コア|MB|スレッド|ミリ秒|本|個|回|接続)\)')
        self.assertNotRegex(charts, r'最も高いのは [^。]*\([0-9.,]+\)')
        # バックは 1 サービス・1 タスクなので、「中央値から離れたタスクはありません」とは書かない
        back = charts[charts.index('（バックコンテナ）'):] if '（バックコンテナ）' in charts else ''
        self.assertNotIn('離れたタスクはありません', back)

    def test_wording_of_busy_threads_and_no_change_needed(self):
        source = report.SCRIPT.read_text(encoding='utf-8-sig')
        for old in ('待機中でない', 'タスク待機中のスレッドプール', '必要性は認められません', '該当する Fargate タスク構成なし', 'JVM が数 % 重く'):
            self.assertNotIn(old, source, old)
        self.assertIn('スレッドプールで次の仕事を待っているスレッドを除いた数', source)

    def test_small_tables_are_not_logged_one_by_one(self):
        self.assertNotIn('シートを書いています', self.log)
        self.assertNotIn('集計: ', self.log)
        self.assertIn('[進捗 100%]', self.log)
        body = program('Write-BigInfo')
        self.assertIn('$LogBigRows', body)
        out = powershell('$LogBigRows = 10000\nfunction Write-Info([string]$m) { Write-Output $m }\n' + body +
                         "\nWrite-BigInfo 9999 'SMALL'\nWrite-BigInfo 10000 'LARGE'\n")
        self.assertNotIn('SMALL', out)
        self.assertIn('LARGE', out)


if __name__ == '__main__':
    unittest.main()
