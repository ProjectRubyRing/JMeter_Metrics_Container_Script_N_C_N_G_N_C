"""Regression tests for report 3.12.8 (leak sheet columns, page header, summary rebuild, ANSI bootstrap)."""
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

import test_report_overview as report
from test_leak_scoring_regressions import static_payload

FIXTURE = Path(__file__).resolve().parents[1] / 'fixtures' / 'perf_sample'


def all_text(book):
    return '\n'.join(str(v) for sheet in report.read_sheets(book).values() for v in sheet.values() if v is not None)


class ReportFixes3128(unittest.TestCase):
    def setUp(self):
        report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)

    def test_leak_columns_follow_class_source_and_hide_static_edge_label(self):
        # HPROF の前後があり、ヒストグラムは後だけ: クラスの行は HPROF から作る
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            archive = root / 'input.zip'
            hist = report.ReportOverview._histo_text([(100, 1600, 'fixture.RootHolder', '')])
            with ZipFile(archive, 'w') as z:
                p = 'front/logs/intra-web/mid/t1/perf/'
                z.writestr(p + 'before.hprof', static_payload(1024, 1700000000000))
                z.writestr(p + 'after.hprof', static_payload(12 * 1048576, 1700000006000))
                z.writestr(p + 'after.txt', hist)
            out = root / 'out'
            report.run_report('-InputPath', archive, '-OutputPath', out, '-MemoryLeakAnalysis',
                              '-TrustLeakSnapshots', '-NoItemGuide', '-NoPremise')
            sheet = report.read_sheets(next(out.rglob('perf_report_*_t1.xlsx')))['メモリリーク分析']
            text = '\n'.join(str(v) for v in sheet.values() if v is not None)
            # 内部の辺の名前 "static <フィールド>" を表示しない
            self.assertNotIn('.static payload', text)
            self.assertIn('fixture.RootHolder.payloadA (static)', text)
            # HPROF の行にはモジュールの情報が無い (「無名モジュール」と書かない)
            self.assertNotIn('未名', text)
            head = next(k for k, v in sheet.items() if v == '増加寄与率')
            row = int(''.join(ch for ch in head if ch.isdigit())) + 1
            self.assertEqual('byte[]', sheet.get('D%d' % row))
            self.assertEqual('－', sheet.get('C%d' % row))
            # 増加寄与率は HPROF のヒープ全体の増加を分母に求める (以前は空欄)
            self.assertNotIn(sheet.get('K%d' % row), (None, ''))
            self.assertGreater(float(sheet.get('K%d' % row)), 0.9)

    def test_header_escape_and_summary_rebuild_dedup_keeps_percent_names(self):
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            out = root / 'out'
            report.run_report('-InputPath', FIXTURE, '-OutputPath', out, '-NoItemGuide', '-NoPremise',
                              '-Title', 'R&D 2nd')
            book = next(out.rglob('perf_report_*.xlsx'))
            with ZipFile(book) as z:
                sheet1 = z.read('xl/worksheets/sheet1.xml').decode('utf-8')
            # & はヘッダーの制御コードなので && にする。文字サイズはフォント名の前 (数字のタイトルが続いても崩れない)
            self.assertIn('<oddHeader>&amp;L&amp;9&amp;&quot;Meiryo UI,Regular&quot;R&amp;&amp;D 2nd&amp;R', sheet1)

            # 同じタスクのレポートを 2 つ置いて比較サマリーを再出力する。ファイル名の %41 は文字に戻さない
            rebuild = root / 'rebuild'
            (rebuild / 'a%41b').mkdir(parents=True)
            (rebuild / 'backup').mkdir()
            shutil.copy(book, rebuild / 'a%41b' / book.name)
            shutil.copy(book, rebuild / 'backup' / book.name)
            log = report.run_report('-SummaryFrom', rebuild, '-SummaryAll', '-NoPremise')
            self.assertIn('重複しているため', log)
            summary = next(rebuild.rglob('perf_summary_*.xlsx'))
            text = all_text(summary)
            self.assertIn('出力済みのタスクのブック 1 個から', text)
            self.assertIn('重複していた 1 個は、1 つにまとめました', text)
            self.assertIn('a%41b/' + book.name, text)
            self.assertNotIn('aAb/', text)

    @unittest.skipUnless(sys.platform.startswith('linux'), 'ANSI (CP932) は日本語ロケールで確かめる')
    def test_ansi_saved_script_runs_on_powershell_7(self):
        # Shift_JIS で保存したスクリプトも動く (PowerShell 7 の Encoding.Default は常に UTF-8 のため、ANSI のコードページを使う)
        shell = report.SHELL
        if 'pwsh' not in os.path.basename(shell).lower():
            self.skipTest('PowerShell 7 で確かめる')
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            text = report.SCRIPT.read_bytes().decode('utf-8-sig')
            copy = root / 'New-PerfMetricsReport.ps1'
            copy.write_bytes(text.encode('cp932'))  # CP932 に無い文字を使うと、ANSI で保存したときに失われる
            env = dict(os.environ, LANG='ja_JP.UTF-8', LC_ALL='ja_JP.UTF-8')
            result = subprocess.run([shell, '-NoProfile', '-File', str(copy), '-InputPath', str(FIXTURE),
                                     '-OutputPath', str(root / 'out'), '-NoItemGuide', '-NoPremise'],
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT, env=env)
            out = result.stdout.decode('utf-8', 'replace')
            self.assertEqual(0, result.returncode, out[-2000:])
            self.assertTrue(list((root / 'out').rglob('perf_report_*.xlsx')), out[-2000:])


if __name__ == '__main__':
    unittest.main()
