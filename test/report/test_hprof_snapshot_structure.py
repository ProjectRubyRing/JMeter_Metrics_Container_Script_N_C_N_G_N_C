"""Regression tests for HPROF snapshot/instance integrity."""
import os
from pathlib import Path
import shutil
import struct
import subprocess
import tempfile
import unittest

from test_leak_hprof_integrity import hprof


def scan_segments(data):
    r = len(b"JAVA PROFILE 1.0.2\0") + 12
    while r < len(data):
        tag, _, length = struct.unpack_from(">BII", data, r)
        yield r, tag, length
        r += 9 + length


class HprofStructureTest(unittest.TestCase):
    def test_exactly_one_snapshot_and_complete_instance(self):
        shell = os.environ.get("HPROF_TEST_POWERSHELL") or shutil.which("pwsh") or shutil.which("powershell")
        if not shell:
            self.skipTest("PowerShell unavailable")
        repo = Path(__file__).resolve().parents[2]
        data = hprof()
        offset, _, length = next(x for x in scan_segments(data) if x[1] == 0x1C)
        end = offset + 9 + length
        instance = b"\x21" + struct.pack(">QIQI", 502, 0, 104, 8)
        pos = data.index(instance, offset + 9, end)
        empty = data[:offset] + struct.pack(">BII", 0x0C, 0, 0)
        missing_fields = (
            data[:offset + 5] + struct.pack(">I", length - 8) + data[offset + 9:pos + 21]
            + b"\0" * 4 + data[pos + 33:]
        )
        duplicate_id = (
            data[:offset + 5] + struct.pack(">I", length + 33) + data[offset + 9:end]
            + data[pos:pos + 33] + data[end:]
        )
        legacy = data[:offset] + b"\x0C" + data[offset + 1:end]
        with tempfile.TemporaryDirectory() as work:
            root = Path(work)
            for name, content in {
                "complete.hprof": data,
                "legacy.hprof": legacy,
                "twice.hprof": data + data[offset:],
                "empty.hprof": empty,
                "missing-fields.hprof": missing_fields,
                "duplicate-id.hprof": duplicate_id,
            }.items():
                (root / name).write_bytes(content)
            probe = root / "probe.ps1"
            probe.write_text(r"""
param($ReportPath,$FixtureDir)
$ErrorActionPreference = 'Stop'
$s = [IO.File]::ReadAllText($ReportPath)
$src = [regex]::Match($s, '(?ms)^\$PerfLeakSource = @''\r?\n(.*?)\r?\n''@').Groups[1].Value
Add-Type -TypeDefinition $src -ErrorAction Stop
function Read-Heap($Name,$Limit) {
    return [PerfLeakAnalyzer]::AnalyzeHprof((Join-Path $FixtureDir $Name), [string[]]@(), $Limit)
}
foreach ($name in @('complete.hprof','legacy.hprof')) {
    $r=Read-Heap $name 20000
    if (-not ($r.Valid -and $r.IsDetailedGraph)) { throw "Rejected valid heap: $name / $($r.Warning)" }
}
foreach ($name in @('twice.hprof','empty.hprof','missing-fields.hprof','duplicate-id.hprof')) {
    $r=Read-Heap $name 20000
    if ($r.Valid -or $r.IsDetailedGraph) { throw "Accepted malformed heap: $name" }
}
$r=Read-Heap 'missing-fields.hprof' 1
if ($r.Valid -or $r.IsDetailedGraph) { throw "Streaming accepted missing inherited field payload" }
'HPROF snapshot structure assertions passed'
""", encoding="utf-8-sig")
            result = subprocess.run([shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(probe),
                                     str(repo / "report" / "New-PerfMetricsReport.ps1"), str(root)],
                                    text=True, capture_output=True, timeout=60)
            self.assertEqual(0, result.returncode, result.stdout + result.stderr)
            self.assertIn("snapshot structure assertions passed", result.stdout)


if __name__ == "__main__":
    unittest.main()
