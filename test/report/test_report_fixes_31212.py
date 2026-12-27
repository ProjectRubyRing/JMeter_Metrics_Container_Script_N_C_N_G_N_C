"""Regression tests for collector 3.3.8 / report 3.12.12 (formula text of a ratio with a constant denominator, number
formatting of counts, wording of the DB pool waits, the CPU count, the container UTC offset and the chart overviews)."""
import os
from pathlib import Path
import re
import shutil
import tempfile
import unittest

import test_report_overview as report

FIXTURE = Path(__file__).resolve().parents[1] / 'fixtures' / 'perf_sample'


def text_of(sheet):
    return '\n'.join(str(v) for v in sheet.values() if v is not None)


class ReportFixes31212(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)
        cls.work = Path(tempfile.mkdtemp(prefix='perf31212_'))
        perf = cls.work / 'in' / 'front' / 'logs' / 'intra-web' / 'mid' / '20261024141140-6jlezcax' / 'perf'
        shutil.copytree(FIXTURE, perf)
        out = cls.work / 'out'
        cls.console = report.run_report('-InputPath', cls.work / 'in', '-OutputPath', out, '-NoPremise')
        cls.book = report.read_sheets(next(out.rglob('perf_report_*.xlsx')))
        cls.guide = report.read_sheets(next(out.rglob('perf_item_guide_*.xlsx')))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.work, True)

    def test_ratio_with_constant_denominator_names_the_constant(self):
        """Old ÷ max heap has no denominator column. The formula text was 'OU ÷  ( が空欄のときは 524288)'."""
        items = self.guide['データシートの項目']
        row = next(k[1:] for k, v in items.items() if k.startswith('C') and v == 'Old ÷ 最大ヒープ')
        self.assertEqual('OU ÷ 524,288 (分母は固定の値)', items['F' + row])
        self.assertNotIn(' ( が空欄のときは', text_of(items))

    def test_gc_cause_counts_use_thousands_separators(self):
        summary = text_of(self.book['サマリー'])
        self.assertIn('原因: G1 Evacuation Pause 1,095 回', summary)
        self.assertNotIn('1095 回', summary)

    def test_db_pool_waits_are_called_waits_during_the_period(self):
        summary = text_of(self.book['サマリー'])
        # The first row has statistics disabled. The first valid WaitCount is 132.
        self.assertIn('期間中の待ち 7,178 件', summary)
        self.assertIn('期間中の待ち（件）', summary)
        self.assertNotIn('期間の待ち', summary)

    def test_old_ratio_note_has_no_stray_space(self):
        self.assertIn('最大ヒープに対して最大 80%', text_of(self.book['サマリー']))

    def test_jvm_cpu_count_line_has_single_spaces(self):
        cpu = self.book['④CPU判定']
        self.assertIn('4 個 (OS のオンライン CPU 4 個・cgroup の CPU 上限なし)', text_of(cpu))
        self.assertNotIn('個  (', text_of(cpu))

    def test_collection_start_shows_the_offset_with_a_colon(self):
        summary = text_of(self.book['サマリー'])
        self.assertIn('(コンテナの時刻、UTC+09:00)', summary)
        self.assertNotIn('UTC+0900', summary)

    def test_chart_overviews_read_naturally(self):
        charts = text_of(self.book['グラフ'])
        self.assertRegex(charts, r'件/秒 \([0-9:]+\) \(集計対象 21,232 件\) ?でした')
        self.assertNotIn('（集計対象', charts)
        self.assertIn('受信側の確立 (JMeter などからの接続) は最大 25 本、送信側の確立 (DB などへの接続) は最大 6 本', charts)
        # the 95th percentile of the share ratio is written like the maximum and the mean (no decimals at 100% or more)
        self.assertRegex(charts, r'対取り分 CPU 使用率は最大 [0-9,]+%.*・95% 値 [0-9,]+% です')
        self.assertIn('ほかのコンテナが CPU を使っていない時間だけです', charts)

    def test_progress_lines_are_still_logged(self):
        """Write-Progress is throttled, the console log lines of the milestones are not."""
        self.assertIn('[進捗   0%]', self.console)
        self.assertIn('[進捗 100%]', self.console)
        self.assertRegex(self.console, r'\[進捗 +[0-9]+%\] レポート出力処理中 \(1/1\)')


if __name__ == '__main__':
    unittest.main()
