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


if __name__ == "__main__":
    unittest.main()
