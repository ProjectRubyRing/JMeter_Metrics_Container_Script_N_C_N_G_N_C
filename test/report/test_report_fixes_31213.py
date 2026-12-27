"""Regression tests for report 3.12.13: texts built only from measured values, the premise -Xmx against the measured memory,
huge numbers in the comparison summary, the item guide rows of the memory leak sections, numbers that were rounded twice, and the
parts that were rewritten for speed (CSV reader, row calculation on several threads, workbook writer), which must give the same
result as before."""
import csv
from decimal import Decimal, ROUND_HALF_UP
import json
import os
from pathlib import Path
import random
import re
import shutil
import struct
import subprocess
import tempfile
import unittest
import xml.etree.ElementTree as ET
from zipfile import ZIP_DEFLATED, ZIP_STORED, ZipFile

import test_report_overview as report

M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
FIXTURE = Path(__file__).resolve().parents[1] / 'fixtures' / 'perf_sample'
# a value that is missing must not appear in a sentence as "－ 件" or "－%"
MISSING_IN_SENTENCE = re.compile(r'－ ?(?:件|回|個|本|ms|MB|MiB|コア|%|秒|vCPU)')
# a half-width space between Japanese words, left over where a value was put into a sentence ('平均は アプリ', 'スレッド の数')
STRAY_SPACE = re.compile(r'[ぁ-んァ-ヶー一-龥」）] +(?:でした|です|の|は|が|を|に|から|まで|など)(?=[ぁ-んァ-ヶー一-龥、。）)])|[はがをに] +[ァ-ヶ一-龥「]')


def text_of(sheet):
    return '\n'.join(str(v) for v in sheet.values() if v is not None)


def rows_of(sheet):
    """{row number: {column: text}}"""
    rows = {}
    for ref, value in sheet.items():
        column = ref.rstrip('0123456789')
        rows.setdefault(int(ref[len(column):]), {})[column] = value
    return rows


def drop_columns(path, *names):
    """Remove columns from a CSV file (an older collector, or a value that the environment does not have)."""
    with path.open(encoding='utf-8-sig', newline='') as source:
        rows = list(csv.reader(source))
    keep = [i for i, name in enumerate(rows[0]) if name not in names]
    assert len(keep) == len(rows[0]) - len(names), (path.name, names)
    with path.open('w', encoding='utf-8', newline='') as out:
        csv.writer(out, lineterminator='\n').writerows([row[i] for i in keep] for row in rows if len(row) == len(rows[0]))


def shown(value, digits):
    """The number as Excel displays it: 15 significant digits, then rounded half up."""
    return Decimal('%.15g' % float(value)).quantize(Decimal(1).scaleb(-digits), ROUND_HALF_UP)


def column_number(ref):
    number = 0
    for letter in ref.rstrip('0123456789'):
        number = number * 26 + ord(letter) - 64
    return number


# advance widths of ' ' to '~' in the font Meiryo UI (regular, bold), in 1/100 em
GLYPHS = [[int(w) for w in re.findall('..', line)] for line in (
    '3438458062997326444462803544354562626262626262626262434380808053996867677562577374404466568374766076686364736899676365446244806262'
    '586151615834616225335525966259616141503862578356575160446080',
    '3338548368998330494968833547355968686868686868686868404083838358997473697965627781515174609181806980756766787399737067496849836868'
    '636755676239676831376331996865676747554368618964615765506583')]


def text_width(text, font):
    """Width in em. font = (size, bold, monospaced)"""
    if font[2]:
        return sum(.5 if c < '\x80' else 1 for c in text)
    return sum(GLYPHS[font[1]][ord(c) - 32] / 100 if ' ' <= c <= '~' else .5 if c in '・「」『』【】' else .66 if c in '、。' else
               (.81 if font[1] else .76) if 'ぁ' <= c <= 'ヿ' else 1 for c in text)


def wrapped_lines(text, points, font):
    """Number of lines of a wrapped text. Excel breaks a Latin word only after a hyphen, or when it is longer than the line."""
    count = 0
    for paragraph in text.split('\n'):
        count, used = count + 1, 0
        for word in re.findall('[!-,.-~]*-|[!-~]+|.', paragraph):
            width = text_width(word, font) * font[0]
            if used and used + width > points and word != ' ':
                count, used = count + 1, 0
            while width > points:
                count, width = count + 1, width - points
            used += width
    return count


def hidden_texts(path):
    """Texts that are not completely visible in Excel: hidden by the next cell (no wrapping) or higher than the row. The columns are
    taken as wide as on a screen without scaling (6 points for each unit), where they are narrower than with 125 % or on paper."""
    found = []
    with ZipFile(path) as book:
        styles = ET.fromstring(book.read('xl/styles.xml'))
        fonts = [(float(f.find(M + 'sz').get('val')), f.find(M + 'b') is not None, 'ゴシック' in f.find(M + 'name').get('val')) for f in styles.find(M + 'fonts')]
        wraps = [x.find(M + 'alignment') is not None and x.find(M + 'alignment').get('wrapText') == '1' for x in styles.find(M + 'cellXfs')]
        fonts = [fonts[int(x.get('fontId', 0))] for x in styles.find(M + 'cellXfs')]
        for index, sheet in enumerate(ET.fromstring(book.read('xl/workbook.xml')).find(M + 'sheets'), 1):
            root = ET.fromstring(book.read('xl/worksheets/sheet%d.xml' % index))
            width = {i: float(c.get('width')) for c in root.iter(M + 'col') for i in range(int(c.get('min')), int(c.get('max')) + 1)}
            merged = dict(m.get('ref').split(':') for m in root.iter(M + 'mergeCell'))
            rows = {int(r.get('r')): r for r in root.iter(M + 'row')}
            table = root.find(M + 'autoFilter') is not None
            for number, row in rows.items():
                if table and number > 6:
                    break                                       # long texts in the rows of a data sheet are cut on purpose
                texts = {column_number(c.get('r')): ''.join(c.itertext()) for c in row}
                for cell in row:
                    ref, style = cell.get('r'), int(cell.get('s', 0))
                    first = column_number(ref)
                    text, last = texts[first], column_number(merged.get(ref, ref))
                    if cell.get('t') != 'inlineStr' or not text:
                        continue
                    if not wraps[style] and ref not in merged:  # the text runs into the empty cells on the right
                        filled = [column for column, other in texts.items() if other and column > last]
                        if not filled:
                            continue
                        last = min(filled) - 1
                    points = sum(6 * width.get(i, 8.43) + 3.75 for i in range(first, last + 1)) - 3.75
                    font = fonts[style]
                    if not wraps[style]:
                        hidden = max(text_width(t, font) for t in text.split('\n')) * font[0] > points
                    elif row.get('ht') is None and ref not in merged:
                        continue                                # Excel makes the row as high as the text
                    else:
                        end = int(merged.get(ref, ref).lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))
                        height = sum(float(rows[n].get('ht', 13.5)) for n in range(number, end + 1))
                        hidden = wrapped_lines(text, points, font) * font[0] * (1.2 if font[2] else 1.42) > height + 1.5
                    if hidden:
                        found.append('%s!%s %s' % (sheet.get('name'), ref, text[:60]))
    return found


def script_text():
    return report.SCRIPT.read_bytes().decode('utf-8-sig')


def script_constant(name):
    return re.search(r"(?m)^\$" + name + r"\s*=\s*'([^']+)'", script_text()).group(1)


class ReportFixes31213(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        report.SHELL = os.environ.get('HPROF_TEST_POWERSHELL', report.SHELL)
        cls.work = Path(tempfile.mkdtemp(prefix='perf31213_'))
        cls.addClassCleanup(shutil.rmtree, cls.work, True)
        perf = cls.work / 'in' / 'front' / 'logs' / 'intra-web' / 'mid' / '20261024141140-6jlezcax' / 'perf'
        shutil.copytree(FIXTURE, perf)
        cls.console = report.run_report('-InputPath', cls.work / 'in', '-OutputPath', cls.work / 'out', '-NoPremise', '-MemoryLeakGuide')
        cls.book_path = next((cls.work / 'out').rglob('perf_report_*.xlsx'))
        cls.book = report.read_sheets(cls.book_path)
        cls.guide = report.read_sheets(next((cls.work / 'out').rglob('perf_item_guide_*.xlsx')))
        cls.two = cls._two_tasks_with_few_metrics()

    @classmethod
    def _two_tasks_with_few_metrics(cls):
        """Two back tasks with 4 CSV files only. Both pools validate the connections twice, one pool size is absurdly large."""
        root = cls.work / 'two'
        for n, size in ((1, 30), (2, '1E+20')):
            files = report.ReportOverview._premise_minimal_files(t0=1792800000 + n * 3600)
            header = 'epoch,ds_name,ds_type,InUseCount,max_pool_size,WaitCount,idle_timeout_minutes,background_validation,validate_on_match'
            files['cli_datasource.csv'] = (header, [r[:4] + (size, r[5], r[6], 'true', 'true') for r in files['cli_datasource.csv'][1]])
            perf = root / 'back' / 'logs' / 'intra-api' / 'mid' / ('task-%d' % n) / 'perf'
            perf.mkdir(parents=True)
            for name, (head, rows) in files.items():
                report.write_csv(perf / name, head, rows)
        done = True
        try:
            console = report.run_report('-InputPath', root, '-OutputPath', root / 'out', '-NoPremise', '-NoItemGuide')
        except AssertionError as error:  # shown by the test of the comparison summary
            done, console = False, str(error)
        tasks = [report.read_sheets(p) for p in sorted((root / 'out').rglob('perf_report_*.xlsx'))]
        summary = [report.read_sheets(p) for p in (root / 'out').rglob('perf_summary_*.xlsx')]
        return done, console, tasks, summary

    def test_comparison_summary_is_made_with_a_huge_pool_size(self):
        """max_pool_size 1E+20 does not fit in an integer. The cast failed and the whole comparison summary was missing."""
        done, console, tasks, summary = self.two
        self.assertTrue(done, console)
        self.assertEqual(2, len(tasks), console)
        self.assertEqual(1, len(summary), console)

    def test_missing_values_are_left_out_of_sentences(self):
        """Without some of the columns the texts said for example 'Young GC － 回' and 'softirq は最大 －%'."""
        perf = self.work / 'less' / 'front' / 'logs' / 'intra-web' / 'mid' / 'task-less' / 'perf'
        shutil.copytree(FIXTURE, perf)
        drop_columns(perf / 'cpu_sched.csv', 'cpu_softirq_pct', 'cpu_iowait_pct', 'cpu_nice_pct')
        drop_columns(perf / 'cli_datasource.csv', 'WaitCount', 'MaxUsedCount', 'CreatedCount')
        drop_columns(perf / 'jvm_jstat_gc.csv', 'YGC')
        drop_columns(perf / 'jfr_gc.csv', 'sum_of_pauses_ms')
        report.run_report('-InputPath', self.work / 'less', '-OutputPath', self.work / 'less_out', '-NoPremise', '-NoItemGuide')
        less = report.read_sheets(next((self.work / 'less_out').rglob('perf_report_*.xlsx')))
        for sheets in [less] + self.two[2] + self.two[3]:
            for name, sheet in sheets.items():
                for ref, value in sheet.items():
                    self.assertNotRegex(str(value), MISSING_IN_SENTENCE, '%s!%s' % (name, ref))

    def test_no_stray_spaces_between_japanese_words(self):
        sheets = {name: self.book[name] for name in ('サマリー', 'グラフ', '凡例', '④CPU判定')}
        for name, sheet in list(sheets.items()) + list(self.guide.items()):
            for ref, value in sheet.items():
                self.assertNotRegex(str(value), STRAY_SPACE, '%s!%s' % (name, ref))

    def test_long_item_names_are_not_cut(self):
        """The first column of the summary did not wrap: a long item name was cut at the width of the column."""
        with ZipFile(self.book_path) as book:
            rows = ET.fromstring(book.read('xl/worksheets/sheet1.xml')).iter(M + 'row')
            row, cell = next((r, c) for r in rows for c in r if ''.join(c.itertext()) == 'ヒープ（GC の後に残る量）')
            style = ET.fromstring(book.read('xl/styles.xml')).find(M + 'cellXfs')[int(cell.get('s'))]
        self.assertEqual('1', style.find(M + 'alignment').get('wrapText'))
        self.assertGreaterEqual(float(row.get('ht')), 33)

    def test_no_text_is_hidden(self):
        """Texts were hidden by the value in the next cell, and the first and last lines of long texts were outside of the row."""
        books = [p for d in ('out', 'two/out') for p in (self.work / d).rglob('*.xlsx')]
        self.assertGreaterEqual(len(books), 5)
        for path in books:
            self.assertEqual([], hidden_texts(path), path.name)

    def test_cells_show_the_exact_value(self):
        """Cells were rounded to one digit more than displayed and Excel rounded them again: 8.1848 -> 8.185 -> 8.19."""
        exact, last = {}, {}
        with (FIXTURE / 'cli_datasource.csv').open(encoding='utf-8-sig', newline='') as source:
            for row in csv.DictReader(source):
                before, name = last.get(row['ds_name']), row['ds_name']
                if before is not None:
                    if 'false' in (before['statistics_enabled'], row['statistics_enabled']):
                        exact.setdefault(name, []).append(None)
                        last[name] = row
                        continue
                    ms = (int(row['epoch']) - int(before['epoch'])) * 1000
                    exact.setdefault(name, []).append([(int(row[c]) - int(before[c])) / ms for c in ('TotalBlockingTime', 'TotalUsageTime')])
                last[name] = row
        rows = rows_of(self.book['①DB接続プール']).values()
        self.assertEqual(['Δ TotalBlockingTime÷経過', 'Δ TotalUsageTime÷経過'], [r[c] for r in rows for c in 'LM' if r.get('A') == 'timestamp'])
        twice = 0
        for name, values in exact.items():
            cells = [(r['L'], r['M']) for r in rows if r.get('B') == name][1:]
            self.assertEqual(len(values), len(cells), name)
            for pair, cell in zip(values, cells):
                if pair is None:
                    self.assertEqual(('', ''), cell, name)
                    continue
                self.assertEqual([shown(v, 2) for v in pair], [shown(c, 2) for c in cell], (name, pair, cell))
                twice += sum(shown(shown(v, 3), 2) != shown(v, 2) for v in pair)
        self.assertGreater(twice, 0)     # the sample has such values

    def test_rows_with_equal_values_are_listed_by_name(self):
        """Sort-Object does not keep the order of equal rows: classes with the same growth were in a different order in each PowerShell."""
        perf = self.work / 'tie' / 'front' / 'logs' / 'intra-web' / 'mid' / 'task-tie' / 'perf'
        perf.mkdir(parents=True)
        shutil.copyfile(FIXTURE / 'cli_jvm.csv', perf / 'cli_jvm.csv')
        names = ['com.example.order.' + n for n in ('Quote', 'Basket', 'Zone', 'Address', 'Order$Line', 'Order', 'Mail', 'basket', 'Cart', 'Item', 'Voucher')]
        for name, count in (('heap_histogram_before_20261214_100000.txt', 100), ('heap_histogram_after_20261214_110000.txt', 900)):
            (perf / name).write_text(report.ReportOverview._histo_text([(count, count * 64, n, '') for n in names]), encoding='utf-8')
        report.run_report('-InputPath', self.work / 'tie', '-OutputPath', self.work / 'tie_out', '-MemoryLeakAnalysis', '-TrustLeakSnapshots', '-NoPremise', '-NoItemGuide')
        sheet = report.read_sheets(next((self.work / 'tie_out').rglob('perf_report_*.xlsx')))['メモリリーク分析']
        tables = {}
        for _, row in sorted(rows_of(sheet).items()):
            if str(row.get('A', '')).startswith('■'):
                title = row['A']
            elif row.get('D') in names:
                tables.setdefault(title, []).append(row['D'])
        tables = {t: v for t, v in tables.items() if t.startswith('■ クラス別ヒストグラム')}
        self.assertEqual(2, len(tables))
        for title, listed in tables.items():
            self.assertEqual(sorted(names), listed, title)

    def test_only_measured_cpu_wait_indicators_are_named(self):
        """cpu_sched.csv with the JBoss CPU only says nothing about waiting for the CPU."""
        rows = rows_of(self.two[2][0]['サマリー']).values()
        row = next(r for r in rows if 'CPU の待ち' in r.values())
        text = '\n'.join(row.values())
        self.assertIn('分かりません', text)
        self.assertNotIn('不足を示す値はありませんでした', text)

    def test_validation_advice_for_two_pools_is_one_line(self):
        """The same advice for AppDS and InfraDS took two of the lines of the next steps."""
        text = text_of(self.two[2][0]['サマリー'])
        self.assertEqual(1, text.count('の一方だけを true にして、同じ負荷で'), text)
        self.assertRegex(text, r'「(?:AppDS|InfraDS)」「(?:AppDS|InfraDS)」は validate-on-match と background-validation の一方だけを true にして')

    def test_premise_heap_that_does_not_fit_in_the_measured_memory_is_not_used(self):
        """The premise -Xmx5460m with a measured container memory of 2,048 MiB was judged as 'the memory exceeds the limit'."""
        case = report.ReportOverview()
        report.ReportOverview.out = self.work / 'premise' / 'output'
        files = case._premise_minimal_files(heap_used_mb=700, committed_mb=1024)
        files['perf_meta.csv'] = ('category,key,value', [('ecs', 'container.Limits.Memory', '2048'), ('perf', 'utc_offset', '+0900')])
        sheets, digest = case._premise_task('premise-small', 'back', 'intra-api', files)
        row = case._premise_rows(sheets['サマリー'])['最大ヒープ (-Xmx)']
        self.assertEqual('メトリクス（前提と異なる）', row[2])
        self.assertIn('前提の -Xmx がこのコンテナの memory (2,048 MiB) に収まらないため、前提を使っていません', row[1])
        self.assertNotIn('xmx', digest['metrics'])
        self.assertNotIn('5,460 MB (構成の前提', text_of(sheets['サマリー']))

    def test_item_guide_explains_the_memory_leak_rows(self):
        """Six rows of the section 'signs of a memory leak' had been registered under another section."""
        rows = [r for r in rows_of(self.guide['サマリーの項目']).values() if r.get('A') == 'メモリリークの兆候']
        names = {r.get('C') for r in rows}
        for item in ('メタスペース', 'ロード済みのクラス数', 'スレッド数', 'ファイル記述子'):
            self.assertIn(item, names)
        self.assertTrue(all(r.get('D') for r in rows))
        for name, sheet in self.guide.items():
            self.assertNotIn('この項目の説明はまだありません', text_of(sheet), name)
        self.assertNotIn('説明の無い項目', self.console)

    def test_item_guide_names_the_collector_versions_of_the_script(self):
        """The guide said 3.3.7 although the leak sample applies to a later collector: the versions come from the script now."""
        text = '\n'.join(text_of(s) for s in self.guide.values())
        self.assertNotIn('{LEAK_', text)
        self.assertIn('%s ～ %s の同じ場所に追加できる' % (script_constant('LeakPerfMetricsVersion'), script_constant('LeakPerfMetricsApplies')), text)

    def test_workbook_is_a_plain_zip_without_gaps(self):
        """The workbook writer compresses the parts on several threads and writes the zip structure itself."""
        with ZipFile(self.book_path) as book:
            self.assertIsNone(book.testzip())
            names = [i.filename for i in book.infolist()]
            self.assertEqual(len(names), len(set(names)))
            self.assertIn('[Content_Types].xml', names)
            raw, position = self.book_path.read_bytes(), 0
            for i in book.infolist():
                self.assertEqual(position, i.header_offset, i.filename)
                signature, _, flags, method, _, _, crc, packed, size, name, extra = struct.unpack('<IHHHHHIIIHH', raw[position:position + 30])
                self.assertEqual((0x04034B50, 0, ZIP_DEFLATED, i.CRC, i.compress_size, i.file_size, 0), (signature, flags, method, crc, packed, size, extra), i.filename)
                position += 30 + name + packed
            self.assertEqual(position, book.start_dir)
        # nothing is left of the temporary file
        self.assertEqual([], [p.name for p in (self.work / 'out').rglob('.perfrpt_*')])

    def test_reader_row_calculation_and_writer(self):
        """C# parts: records of the CSV reader, rows calculated on several threads, rounding of the cells, texts that do not fit into
        a cell or a row, Zip64 and errors of the workbook writer."""
        source = re.search(r"\$PerfRptSource = @'\r?\n(.*?)\r?\n'@", script_text(), re.S).group(1)
        work = self.work / 'cs'
        work.mkdir()
        (work / 'perfrpt.cs').write_text(source, encoding='utf-8')
        pick = random.Random(31213)
        numbers = [152.748, 152.7523, 152.75, 0.611450225, -2.7546, 0.1 + 0.2, 1e13 + 0.25, 0.0] + [k / 8 for k in range(-20, 60)]
        numbers += [pick.uniform(-1, 1) * 10 ** pick.randint(-3, 7) for _ in range(500)]
        numbers += [round(pick.uniform(0, 300), pick.randint(0, 5)) for _ in range(500)]
        cells = [(v, n) for v in numbers for n in (0, 2, 3, 4)]
        (work / 'cells.txt').write_text('\n'.join('%r %d' % c for c in cells), encoding='ascii')
        (work / 'probe.ps1').write_text(r'''
$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition ([IO.File]::ReadAllText($args[0]))
$dir = [string]$args[1]; $o = [ordered]@{}
# CSV: 空の行・引用符・値の中の改行 (CR LF・CR・LF)・閉じていない引用符
$q = [string][char]34; $cr = [string][char]13; $lf = [string][char]10
$csv = 'a,b' + $cr + $lf + $cr + $lf + '1,' + $q + 'x,' + $q + $q + 'y' + $q + $q + $cr + $lf + 'z' + $q + $cr + '3,' + $lf + ',,' + $lf + $q + 'open,4' + $lf + 'more'
$reader = [PerfCsvReader]::new((New-Object IO.StringReader($csv)))
$o.csv = @(while ($null -ne ($r = $reader.Read())) { ($r -join '|').Replace($lf, '~') })
$o.unclosed = $reader.UnclosedAt
# 長い行 (バッファの大きさを超える) と、同じ文字列の使い回し
$long = 'v' * 70000
$reader = [PerfCsvReader]::new((New-Object IO.StringReader($long + ',same' + $lf + $long + ',same')))
$r1 = $reader.Read(); $r2 = $reader.Read()
$o.long = ($r1[0] -ceq $long -and $r2[0] -ceq $long -and $r1[1] -ceq 'same')
$o.shared = [object]::ReferenceEquals($r1[1], $r2[1])
# 行ごとの計算: 複数のスレッドに分ける行数 (10,000) と、分けない行数 (4,000 以下) で同じ結果になる
$rows = New-Object 'System.Collections.Generic.List[string[]]'
for ($i = 0; $i -lt 10000; $i++) { $rows.Add([string[]]@([string](1792851106 + [Math]::Floor($i / 7)), [string]($i / 8), $(if ($i % 5) { 'name' + ($i % 3) } else { '' }), [string]($i % 4))) }
$op = [int[]]@(0, 1, 1, 2, 5, 11); $src = [object[]]@([int[]]@(), [int[]]@(1), [int[]]@(2), [int[]]@(1), [int[]]@(1, 3), [int[]]@(2, 3))
$tx = [bool[]]@($false, $false, $true, $false, $false, $true); $rd = [int[]]@(-1, 1, -1, 2, 3, -1)
function Calc($list, [int]$max) {
    $out = New-Object 'System.Collections.Generic.List[object]'
    $all = [PerfRpt]::EvalAll($list, $out, $max, 0, $op, $src, [double[]]@(1, 1, 1, 0.5, 1, 1), [object[]]::new(6), $tx, $rd, $null)
    return [pscustomobject]@{ All = $all; Text = @($out | ForEach-Object { $_ -join '|' }) }
}
$whole = Calc $rows 200000
$parts = @(for ($i = 0; $i -lt 10000; $i += 4000) { (Calc $rows.GetRange($i, [Math]::Min(4000, 10000 - $i)) 200000).Text })
$o.rows = $whole.Text.Count; $o.sameRows = (($whole.Text -join $lf) -ceq ($parts -join $lf))
$cut = Calc $rows 9000
$o.cut = @($whole.All, $cut.All, $cut.Text.Count)
# 表のセルの丸め
$inv = [Globalization.CultureInfo]::InvariantCulture
$o.cells = @([IO.File]::ReadAllLines((Join-Path $dir 'cells.txt')) | ForEach-Object { $p = $_.Split(' '); [PerfRpt]::CellRnd([double]::Parse($p[0], $inv), [int]$p[1]).ToString('G17', $inv) })
# 表の行: 右隣の値に隠れて切れる文字は折り返し、行の高さの上限を超える文章は複数の行に分けて縦に結合する
$names = 'intra-web・intra-api・sf-api'; $lines = (@(1..60 | ForEach-Object { '行 ' + $_ }) -join $lf)
$list = @(@($names, 1.5), @('sf-api', 1.5), @($names, $null), @(@{ V = $lines; F = 'wrap' }, 2.5))
$sb = New-Object Text.StringBuilder; $merges = New-Object 'System.Collections.Generic.List[string]'
$o.next = [PerfRpt]::SecRows($list, [string[]]@('text', 'dec2'), [int[]]@(1, 2), [int[]]@(0, 1), @{ text = 5; dec2 = 9; wrap = 16 }, 5, [double[]]@(14, 10, 10), [PerfRpt]::ExcelColumnNames(), 11, $sb, $merges)
$o.table = $sb.ToString(); $o.merges = $merges.ToArray()
# ブックの書き出し: 複数のブロックに分かれる表・空のファイル・Zip64 (しきい値を下げて確かめる)・失敗したパーツの名前
$table = New-Object 'System.Collections.Generic.List[object]'
for ($i = 0; $i -lt 5000; $i++) { $table.Add([object[]]@([double]$i, ('<' + $i + '&>'), $null)) }
$style = [PerfRowStyle]::new([string[]]@('int', 'text', 'int'), [int[]]@(1, 2, 3), 2, [PerfRpt]::ExcelColumnNames())
$limit = [PerfZipWriter].GetField('Max32', [Reflection.BindingFlags]'NonPublic,Static')
foreach ($max in @(4294967295, 3000)) {
    $limit.SetValue($null, [long]$max)
    $file = [IO.File]::Create((Join-Path $dir ('limit' + $max + '.zip'))); $zip = [PerfZipWriter]::new($file)
    try { $zip.AddText('first.txt', 'x' * 5000); $zip.AddText('empty.txt', ''); $zip.AddTable('table.xml', '<t>', $table, $style, 7, '</t>'); $zip.AddText('last.txt', 'end'); $zip.Close() }
    finally { $zip.Dispose(); $file.Dispose() }
}
$limit.SetValue($null, [long]4294967295)
$file = [IO.File]::Create((Join-Path $dir 'broken.bin')); $zip = [PerfZipWriter]::new($file)
try { $zip.AddTable('sheet3.xml', '', $table, $null, 7, ''); $zip.Close(); $o.error = '' } catch { $o.error = $_.Exception.GetBaseException().GetType().Name + ' ' + $_.Exception.InnerException.Message } finally { $zip.Dispose(); $file.Dispose() }
[IO.File]::WriteAllText((Join-Path $dir 'result.json'), ($o | ConvertTo-Json -Compress), (New-Object Text.UTF8Encoding($false)))
''', encoding='utf-8-sig')  # Windows PowerShell 5.1 は BOM の無いファイルを ANSI で読む
        result = subprocess.run([report.SHELL, '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(work / 'probe.ps1'), str(work / 'perfrpt.cs'), str(work)],
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
        self.assertEqual(0, result.returncode, result.stdout.decode('utf-8', 'replace'))
        value = json.loads((work / 'result.json').read_text(encoding='utf-8'))
        self.assertEqual(['a|b', '1|x,"y"~z', '3|', '||'], value['csv'])
        self.assertEqual(7, value['unclosed'])          # 閉じていない引用符があるレコードの最初の行
        self.assertTrue(value['long'])
        self.assertTrue(value['shared'])
        self.assertEqual(10000, value['rows'])
        self.assertTrue(value['sameRows'])
        self.assertEqual([True, False, 9000], value['cut'])
        self.assertEqual(len(cells), len(value['cells']))
        longer = 0
        for (v, n), cell in zip(cells, value['cells']):
            self.assertEqual(shown(v, max(n - 1, 0)), shown(cell, max(n - 1, 0)), (v, n, cell))
            longer += abs(float(cell) - round(float(cell), n)) > abs(v) * 1e-14
        self.assertLess(longer, len(cells) * 0.05)     # more digits only where they are needed
        rows = [dict(re.findall(r'(\w+)="([^"]*)"', head), cells=cells) for head, cells in re.findall(r'<row ([^>]*)>(.*?)</row>', value['table'], re.S)]
        self.assertEqual([str(n) for n in range(11, 17)], [r['r'] for r in rows])
        self.assertEqual(['16', '5', '5', '16', '16', '16'], [re.search(r'<c r="A\d+" s="(\d+)"', r['cells']).group(1) for r in rows])
        self.assertGreaterEqual(float(rows[0]['ht']), 33)
        self.assertEqual([None, None, '301', '301', '301'], [r.get('ht') for r in rows[1:]])     # 60 行 × 15 + 3 = 903 pt を 3 行に分ける
        self.assertEqual(['B11:C11', 'B12:C12', 'B13:C13', 'A14:A16', 'B14:C16'], value['merges'])
        self.assertEqual(17, value['next'])
        self.assertTrue(value['error'].startswith('NullReferenceException sheet3.xml を書けませんでした: '), value['error'])
        contents = []
        for name, zip64 in (('limit4294967295.zip', False), ('limit3000.zip', True)):
            with ZipFile(work / name) as book:
                self.assertIsNone(book.testzip())
                self.assertEqual([ZIP_DEFLATED, ZIP_STORED, ZIP_DEFLATED, ZIP_DEFLATED], [i.compress_type for i in book.infolist()])
                contents.append({i.filename: book.read(i) for i in book.infolist()})
            self.assertEqual(zip64, b'PK\x06\x06' in (work / name).read_bytes(), name)
        self.assertEqual(contents[0], contents[1])
        self.assertEqual((b'x' * 5000, b'', b'end'), tuple(contents[0][n] for n in ('first.txt', 'empty.txt', 'last.txt')))
        table = contents[0]['table.xml'].decode('utf-8')
        self.assertTrue(table.startswith('<t><row r="7">') and table.endswith('</row></t>'))
        self.assertEqual([str(n) for n in range(7, 5007)], re.findall(r'<row r="(\d+)">', table))
        self.assertIn('<row r="5006"><c r="A5006" s="1"><v>4999</v></c><c r="B5006" s="2" t="inlineStr"><is><t xml:space="preserve">&lt;4999&amp;&gt;</t></is></c><c r="C5006" s="3"/></row>', table)


if __name__ == '__main__':
    unittest.main()
