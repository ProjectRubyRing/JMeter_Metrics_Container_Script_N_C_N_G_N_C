"""Synthetic jstat/Undertow restart regression through the real report CLI."""
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

base = Path(__file__).resolve().parents[2]
pwsh = sys.argv[1] if len(sys.argv) > 1 else os.environ.get("HPROF_TEST_POWERSHELL", "pwsh")
with tempfile.TemporaryDirectory() as work:
    root = Path(work)
    perf = root / "perf"
    perf.mkdir()
    (perf / "jvm_jstat_gc.csv").write_text(
        "epoch,uptime_s,YGC,YGCT,FGC,FGCT,CGC,CGCT,GCT,LGCC\n"
        "1797330000,10,100,1,0,0,0,0,1,No GC\n"
        "1797330100,50,150,5,0,0,0,0,5,Allocation Failure\n", encoding="ascii")
    (perf / "cli_undertow.csv").write_text(
        "epoch,server,listener_type,listener,request-count,error-count,processing-time,record_request_start_time\n"
        "1797330000,default-server,http,default,100,9,100000000000,true\n"
        "1797330100,default-server,http,default,150,0,1500000000,true\n"
        "1797330110,default-server,http,default,170,1,2300000000,true\n", encoding="ascii")
    result = subprocess.run(
        [pwsh, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(base / "report/New-PerfMetricsReport.ps1"),
         "-InputPath", str(perf), "-OutputPath", str(root / "output"), "-NoItemGuide", "-NoPremise"],
        stdout=subprocess.PIPE, stderr=subprocess.STDOUT, check=False)
    assert result.returncode == 0, result.stdout.decode(errors="replace")
    with ZipFile(next((root / "output").glob("*.xlsx"))) as book:
        def sheet(name):
            xml = ET.fromstring(book.read(name))
            return [[''.join(cell.itertext()) for cell in row] for row in xml.findall(".//{*}row")]
        summary = sheet("xl/worksheets/sheet1.xml")
        overview = "\n".join(" ".join(r) for r in summary)
        assert "再起動した可能性" in overview, overview
        assert any("Young GC 回数" in r and "150" in r and any("33.3 ms" in c for c in r) for r in summary), summary
        assert "平均処理時間は 「default-server / http / default」40.0 ms" in overview, overview
        assert "累計値のリセットを 1 区間検出" in overview, overview
        http = sheet("xl/worksheets/sheet3.xml")
        reset = next(row for row in http if len(row) == 10 and row[7] == "150")
        assert reset[2:7] == [""] * 5, reset
        next_ = next(row for row in http if len(row) == 10 and row[7] == "170")
        assert next_[2:7] == ["20", "2", "1", "0.05", "40"], next_
print("jstat growing uptime restart and Undertow reset generation: PASS")
