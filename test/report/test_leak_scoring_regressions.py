"""Static retention and ClassLoader regression tests through the XLSX CLI."""
import os
from pathlib import Path
import struct
import tempfile
import unittest
from zipfile import ZipFile

import test_report_overview as report
from test_leak_hprof_integrity import hprof


def static_payload(size, timestamp, alias=False):
    original = hprof(alias=alias)
    header = len(b"JAVA PROFILE 1.0.2\0") + 4
    offset = header + 8
    while original[offset] != 0x1C:
        offset += 9 + struct.unpack_from(">I", original, offset + 5)[0]
    arr_header = b"\x23" + struct.pack(">QIIB", 501, 0, 32768, 8)
    arr_start = original.index(arr_header, offset + 9)
    replacement = b"\x23" + struct.pack(">QIIB", 501, 0, size, 8) + bytes(size)
    old_length = struct.unpack_from(">I", original, offset + 5)[0]
    return (original[:header] + struct.pack(">Q", timestamp) + original[header + 8:offset + 5]
            + struct.pack(">I", old_length + size - 32768) + original[offset + 9:arr_start]
            + replacement + original[arr_start + len(arr_header) + 32768:])


class LeakScoringTests(unittest.TestCase):
    def test_static_small_baseline_and_duplicate_count_without_sidecars(self):
        with tempfile.TemporaryDirectory() as d:
            root = Path(d)
            archive = root / 'input.zip'
            hist = report.ReportOverview._histo_text(
                [(100, 1600, 'com.example.Duplicated', ''), (50, 800, 'com.example.Duplicated', '')])
            with ZipFile(archive, 'w') as z:
                prefix = 'front/logs/intra-web/mid/'
                for label, alias in [('static-small', False), ('static-shared', True)]:
                    p = prefix + label + '/perf/'
                    z.writestr(p + 'before.hprof', static_payload(1024, 1700000000000, alias))
                    z.writestr(p + 'after.hprof', static_payload(12 * 1048576, 1700000006000))
                z.writestr(prefix + 'dupes/perf/before.txt', hist)
                z.writestr(prefix + 'dupes/perf/after.txt', hist)
            report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)
            out = root / 'out'
            report.run_report('-InputPath', archive, '-OutputPath', out, '-MemoryLeakAnalysis',
                              '-TrustLeakSnapshots', '-NoItemGuide', '-NoPremise')

            def sheet(task):
                return report.read_sheets(next(out.rglob('perf_report_*_' + task + '.xlsx')))['メモリリーク分析']

            small = sheet('static-small')
            self.assertIn('■ リーク疑い（高）', small.values())
            rows = [coordinate[1:] for coordinate, value in small.items()
                    if coordinate.startswith('C') and value == 'Static 保持元']
            self.assertTrue(any('fixture.RootHolder.payloadA' in small.get('D' + r, '')
                                and small.get('F' + r) == '12' for r in rows), small)
            shared = sheet('static-shared')
            self.assertIn('Static 保持元（増分未計測）', shared.values())
            self.assertNotIn('■ リーク疑い（高）', shared.values())
            dupes = sheet('dupes')
            rows = [coordinate[1:] for coordinate, value in dupes.items()
                    if coordinate.startswith('C') and value == 'ClassLoader 重複']
            self.assertTrue(rows)
            self.assertTrue(all(not dupes.get('G' + r, '') for r in rows), dupes)
            self.assertTrue(any('同名定義 2 → 2 件（差分 0 件）' in cell for cell in dupes.values()))


if __name__ == '__main__':
    unittest.main()
