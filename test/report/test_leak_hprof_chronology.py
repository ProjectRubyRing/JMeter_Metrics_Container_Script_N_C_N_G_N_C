"""Check actual HPROF chronology, old sidecars and metadata-less compatibility via XLSX."""
import os
from pathlib import Path
import tempfile
import unittest

import test_report_overview as report


class HprofChronology(unittest.TestCase):
    def test_3124_native_stamp_cannot_be_overridden_by_capture_completion(self):
        builder = report.ReportOverview()
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            data = root / 'input' / 'front/logs/intra-web/mid'
            read = {
                'reversed': (0, -60, 60, 120, None),
                'slow': (0, 1800, 1200, 3000, None),
                'impossible': (0, 1800, 300, 1600, None),
                'legacy': (0, 300, None, None, None),
                'fusion-stale': (0, 3600, 2400, 3600, (2400, 3600)),
            }
            for task, (begin, end, bmeta, ameta, hist) in read.items():
                folder = data / task / 'perf'
                folder.mkdir(parents=True)
                for phase, native, completion, size in [
                    ('before', begin, bmeta, 2), ('after', end, ameta, 80)
                ]:
                    path = folder / (phase + '.hprof')
                    builder._build_hprof(path, ts_ms=1797242400000 + native * 1000, payload_count=size)
                    if completion is not None:
                        builder._snapshot_meta(path, phase, completion)
                if hist:
                    for phase, ts in zip(('before', 'after'), hist):
                        path = folder / (phase + '_histogram.txt')
                        path.write_text(builder._histo_text([(1, 16, 'org.example.Sample', '')]), encoding='utf-8')
                        builder._snapshot_meta(path, phase, ts)

            report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)
            out = root / 'out'
            report.run_report('-InputPath', root / 'input', '-OutputPath', out, '-MemoryLeakAnalysis',
                              '-NoItemGuide', '-NoPremise', '-TrustLeakSnapshots')

            def sheet(task):
                return '\n'.join(report.read_sheets(next(out.rglob('perf_report_*_' + task + '.xlsx')))
                                 ['メモリリーク分析'].values())

            self.assertIn('同じかより新しいため、前後比較を行いません', sheet('reversed'))
            self.assertIn('完了時刻より新しい', sheet('impossible'))
            for task in ('slow', 'legacy'):
                self.assertIn('テスト前 (Before)', sheet(task))
                self.assertIn('テスト後 (After)', sheet(task))
                self.assertNotIn('比較不能（片側の参考値のみ）', sheet(task))
            self.assertIn('HPROF をヒストグラム差分と統合せず参考資料として分離', sheet('fusion-stale'))


if __name__ == '__main__':
    unittest.main()
