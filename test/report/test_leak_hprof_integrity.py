"""Focused HPROF engine tests. Set HPROF_TEST_POWERSHELL to powershell or pwsh."""
import gzip
import os
from pathlib import Path
import shutil
import struct
import subprocess
import tempfile
import unittest


def hprof(alias=True, nested=False):
    def record(tag, body):
        return struct.pack(">BII", tag, 0, len(body)) + body

    def ident(n):
        return struct.pack(">Q", n)

    def cls(cid, parent, fields=(), statics=()):
        return (
            b"\x20" + ident(cid) + struct.pack(">I", 0) + ident(parent) + b"\0" * 40
            + struct.pack(">IHH", 16, 0, len(statics))
            + b"".join(ident(name) + b"\x02" + ident(target) for name, target in statics)
            + struct.pack(">H", len(fields))
            + b"".join(ident(field[0]) + bytes([field[1]]) if isinstance(field, tuple) else ident(field) + b"\x02" for field in fields)
        )

    def instance(oid, cid, fields):
        return b"\x21" + struct.pack(">QIQI", oid, 0, cid, len(fields) * 8) + b"".join(map(ident, fields))

    classes = {101: "java/lang/Object", 102: "fixture/RootHolder", 103: "java/lang/ref/Reference",
               104: "java/lang/ref/WeakReference", 105: "fixture/WeakOnly"}
    strings = {**classes, 41: "payloadA", 42: "payloadB", 43: "referent", 44: "ref"}
    if nested:
        classes[106] = "java/util/HashMap"
        strings.update({106: classes[106], 45: "next", 46: "size", 47: "other"})
        def map_inst(oid, target, size):
            return b"\x21" + struct.pack(">QIQI", oid, 0, 106, 12) + ident(target) + struct.pack(">I", size)
        maps = (cls(106, 101, fields=(45, (46, 10)))
                + map_inst(504, 505, 31) + map_inst(505, 501, 30)
                + map_inst(506, 507, 40)
                + b"\x23" + struct.pack(">QIIB", 507, 0, 50000, 8) + b"\0" * 50000)
    else:
        maps = b""
    statics = [(41, 504 if nested else 501), (44, 502)] + ([(42, 501)] if alias else [])
    if nested:
        # A separate owner must not be affected by subtree deduplication.
        statics.append((47, 506))
    payload = (
        cls(101, 0) + cls(102, 101, statics=statics) + cls(103, 101, fields=(43,))
        + cls(104, 103) + cls(105, 101) + instance(502, 104, (503,)) + instance(503, 105, ())
        + maps + b"\x23" + struct.pack(">QIIB", 501, 0, 32768, 8) + b"\0" * 32768
    )
    return (
        b"JAVA PROFILE 1.0.2\x00" + struct.pack(">IQ", 8, 1700000000000)
        + b"".join(record(1, ident(1000 + k) + v.encode()) for k, v in strings.items())
        + b"".join(record(2, struct.pack(">IQIQ", cid, cid, 0, 1000 + cid)) for cid in classes)
        # The fixture uses bare field IDs; populate those aliases as strings.
        + b"".join(record(1, ident(k) + strings[k].encode()) for k in (41, 42, 43, 44, 45, 46, 47) if k in strings)
        + record(0x1C, payload) + record(0x2C, b"")
    )


def hotspot_members(payload):
    length = 16384
    parts = [gzip.compress(payload[i:i + length]) for i in range(0, len(payload), length)]
    first = parts[0]
    parts[0] = first[:3] + bytes([first[3] | 16]) + first[4:10] + b"HPROF BLOCKSIZE=16384\0" + first[10:]
    return b"".join(parts)


class HprofIntegrityTests(unittest.TestCase):
    def test_hprof_integrity_and_strong_graph(self):
        shell = os.environ.get("HPROF_TEST_POWERSHELL") or shutil.which("pwsh") or shutil.which("powershell")
        if not shell:
            self.skipTest("PowerShell unavailable")
        repo = Path(__file__).resolve().parents[2]
        with tempfile.TemporaryDirectory() as work:
            tmp = Path(work)
            payload = hprof()
            members = hotspot_members(payload)
            values = {
                "alias.hprof": payload,
                "unique.hprof": hprof(alias=False),
                "nested.hprof": hprof(alias=False, nested=True),
                "short.hprof": payload[:-9],
                "wrong-record-size.hprof": payload[:-1] + b"\x01",
                "single.hprof.gz": gzip.compress(payload),
                "native-style.hprof.gz": members,
                "short.hprof.gz": gzip.compress(payload)[:-8],
                "short-native.hprof.gz": members[:-5],
            }
            for name, data in values.items():
                (tmp / name).write_bytes(data)
            script = tmp / "probe.ps1"
            script.write_text(r"""
param($ReportPath,$FixtureDir)
$ErrorActionPreference = 'Stop'
$s = [IO.File]::ReadAllText($ReportPath)
$src = [regex]::Match($s, '(?ms)^\$PerfLeakSource = @''\r?\n(.*?)\r?\n''@').Groups[1].Value
Add-Type -TypeDefinition $src -ErrorAction Stop
function Check($Value,$Label) { if (-not $Value) { throw $Label } }
function Read-Heap($Name,$Limit) {
    return [PerfLeakAnalyzer]::AnalyzeHprof((Join-Path $FixtureDir $Name), [string[]]@(), $Limit)
}
$alias = Read-Heap 'alias.hprof' 20000
Check ($alias.Valid -and $alias.IsDetailedGraph) 'Complete heap graph expected'
Check (@($alias.StaticRetainers | Where-Object { $_.Key -like 'fixture.RootHolder.payload*' }).Count -eq 0) 'Aliased static fields must not receive individual retained size'
Check ($alias.ByClass['fixture.WeakOnly'].RetainedBytes -eq 0) 'Weak referent was counted as strong'
$single = Read-Heap 'unique.hprof' 20000
Check ($single.Valid -and @($single.StaticRetainers | Where-Object { $_.Key -eq 'fixture.RootHolder.payloadA' }).Count -eq 1) 'One exclusive static field expected'
$wide = [PerfLeakAnalyzer]::AnalyzeHprof((Join-Path $FixtureDir 'unique.hprof'), [string[]]@(), 20000, $true)
Check ($single.ByClass['java.lang.ref.WeakReference'].ShallowBytes -eq 16 -and $wide.ByClass['java.lang.ref.WeakReference'].ShallowBytes -eq 24) 'HPROF ID width must not set heap reference layout'
$nested = Read-Heap 'nested.hprof' 20000
Check ($nested.Valid -and $nested.IsDetailedGraph) 'Nested fixture must be valid'
$parent = $nested.LargeCollections | Where-Object OwnerLabel -eq '[Static] fixture.RootHolder.payloadA'
$other = $nested.LargeCollections | Where-Object OwnerLabel -eq '[Static] fixture.RootHolder.other'
Check ($parent.ElementCount -eq 31 -and $parent.RetainedBytes -eq (32784 + 24 + 24)) 'Count only the outer retained subtree, while preserving maximum elements'
Check ($other.ElementCount -eq 40 -and $other.RetainedBytes -eq (50016 + 24)) 'Do not drop another owner group'
$limited = Read-Heap 'unique.hprof' 1
Check ($limited.Valid -and -not $limited.IsDetailedGraph -and $limited.ReachableObjects -eq 0 -and $limited.StaticRetainers.Count -eq 0) 'Over-limit graph must fall back; streaming is not reachability evidence'
Check ((Read-Heap 'single.hprof.gz' 20000).Valid) 'Complete single-member gzip should be accepted'
$multi = Read-Heap 'native-style.hprof.gz' 20000
if ($PSVersionTable.PSEdition -eq 'Core') {
    Check ($multi.Valid -and $multi.IsDetailedGraph) 'Complete HotSpot-like gzip should be accepted by PS7'
} elseif ($multi.Valid) {
    Check ($multi.IsDetailedGraph -and $multi.TotalObjects -eq $alias.TotalObjects) 'Accepted concatenated gzip must be complete'
}
foreach ($name in @('short.hprof','wrong-record-size.hprof','short.hprof.gz','short-native.hprof.gz')) {
    $bad = Read-Heap $name 20000
    Check (-not $bad.Valid -and -not $bad.IsDetailedGraph -and $bad.StaticRetainers.Count -eq 0) "Incomplete heap was accepted: $name"
}
'HPROF integrity and strong graph assertions passed'
""", encoding="utf-8-sig")
            result = subprocess.run([shell, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script),
                                     str(repo / "report" / "New-PerfMetricsReport.ps1"), str(tmp)],
                                    text=True, capture_output=True, timeout=60)
            self.assertEqual(0, result.returncode, result.stdout + result.stderr)
            self.assertIn("strong graph assertions passed", result.stdout)


if __name__ == "__main__":
    unittest.main()
