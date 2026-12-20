"""Execute the documented collector example offline against a small jcmd stub."""
import os
from pathlib import Path
import subprocess
import tempfile
import unittest

REPO = Path(__file__).resolve().parents[2]


class LeakCaptureGuide(unittest.TestCase):
    def test_publish_only_verified_heapdump(self):
        ps = (REPO / "report/New-PerfMetricsReport.ps1").read_text(encoding="utf-8-sig")
        script = ps.split("$LeakSampleScript = @'\n", 1)[1].split("\n'@", 1)[0] + "\n"
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / "sample.sh").write_text(script, encoding="utf-8")
            stub = root / "jcmd"
            stub.write_text("""#!/bin/sh
for f do :; done
if [ "$MOCK" = bad_gzip ]; then
    printf 'partial' > "$f"
else
    printf 'synthetic only' | gzip > "$f"
fi
case "$MOCK" in
    no_completion) echo 'Unable to write heap dump';;
    *) echo 'Heap dump file created [123 bytes in 0.001 secs]';;
esac
exit 0
""", encoding="utf-8")
            stub.chmod(0o700)
            subprocess.run(["sh", "-n", str(root / "sample.sh")], check=True)
            for mode in ("no_completion", "bad_gzip", "valid"):
                output = root / mode
                env = dict(os.environ, JCMD=str(stub), LEAK_PID=str(os.getpid()),
                           LEAK_OUT=str(output), LEAK_TRIAL_ID="", MOCK=mode)
                r = subprocess.run(["sh", str(root / "sample.sh"), "heapdump"], env=env,
                                   stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=15)
                valid = mode == "valid"
                self.assertEqual(r.returncode == 0, valid, (mode, r.stdout, r.stderr))
                self.assertEqual(len(list(output.glob("*.hprof.gz"))), int(valid))
                self.assertFalse(list(output.glob(".heap-capture-*")))

    def test_method1_markers_still_match_the_collector(self):
        """I2: the method 1 snippets are pasted at markers of perf-metrics.sh; each marker must exist exactly once,
        and the collector with every snippet inserted must still pass sh -n (the repository file is not changed)."""
        ps = (REPO / "report/New-PerfMetricsReport.ps1").read_text(encoding="utf-8-sig").replace("\r\n", "\n")
        body = ps.split("$LeakSampleMethod1 = @'\n", 1)[1].split("\n'@", 1)[0]
        snippets = {}
        for part in body.split("# ===== (")[1:]:
            num, rest = part.split(")", 1)
            snippets[int(num)] = rest.split("\n", 1)[1].rstrip("\n") if "\n" in rest else ""
        pm_path = REPO / "docker/base/perf-metrics.sh"
        pm = pm_path.read_text(encoding="utf-8")
        markers = {
            2: ': "${PERF_PROCPS:=auto}"',
            3: "PM_JCMD_TS_H=",
            4: "pm_run_jcmd() {",
            5: "cli|jstat|jcmd|top|ps|proc) ;;",
            6: "PERF_JVM_CONTAINERS PERF_WAIT_TIMEOUT PERF_TOOL_JAVA_OPTS PERF_ENABLE_STATISTICS",
            7: 'PM_COLLECTOR_NAMES="cli jstat jcmd top ps proc"',
            8: "proc) pm_run_proc ;;",
            9: "threaddump)",
        }
        bad = ["%s (%d 回)" % (m, pm.count(m)) for m in markers.values() if pm.count(m) != 1]
        self.assertEqual([], bad, "方法 1 の目印が perf-metrics.sh に 1 回だけありません: " + ", ".join(bad))
        lines = pm.split("\n")

        def find(marker):
            return next(i for i, line in enumerate(lines) if marker in line)

        def end_of(start, closing):
            return next(i for i in range(start + 1, len(lines)) if lines[i].rstrip() == closing)

        # 後ろの位置から順に入れる (前の行番号をずらさない)
        edits = [
            (find(markers[2]), "after", snippets[2]),
            (find(markers[3]), "after", snippets[3]),
            (end_of(find(markers[4]), "}"), "after", snippets[4]),
            (find(markers[5]), "replace", snippets[5]),
            (find(markers[6]), "export", snippets[6]),
            (find(markers[7]), "replace", snippets[7]),
            (find(markers[8]), "after", snippets[8]),
            (end_of(find(markers[9]), "            ;;"), "after", snippets[9]),
        ]
        for idx, how, text in sorted(edits, key=lambda e: e[0], reverse=True):
            new = text.split("\n")
            if how == "after":
                lines[idx + 1:idx + 1] = new
            elif how == "replace":
                lines[idx:idx + 1] = new
            else:
                lines[idx] = lines[idx] + " \\"
                lines[idx + 1:idx + 1] = new
        with tempfile.TemporaryDirectory() as tmp:
            patched = Path(tmp) / "perf-metrics.sh"
            patched.write_text("\n".join(lines), encoding="utf-8")
            r = subprocess.run(["sh", "-n", str(patched)], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
            self.assertEqual(0, r.returncode, r.stderr)
            self.assertIn("pm_run_leak()", patched.read_text(encoding="utf-8"))
            self.assertIn("leak) pm_run_leak ;;", patched.read_text(encoding="utf-8"))
        self.assertEqual(pm, pm_path.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()
