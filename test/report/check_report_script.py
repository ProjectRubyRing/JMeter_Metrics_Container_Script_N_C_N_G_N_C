"""Static checks for report/New-PerfMetricsReport.ps1 (run after editing the report).

  - the bootstrap part (before the program block) is ASCII only, so Windows PowerShell 5.1
    can parse it whatever the file encoding is
  - the program block <#PERFRPT-MAIN ... PERFRPT-MAIN#> does not contain "#>" (it would end the block comment)
  - no tab characters
  - every character can be saved as CP932 (Windows ANSI in Japanese): PowerShell 5.1 and the ANSI bootstrap accept such a copy,
    and a character like U+00B5 (micro sign) would be lost in it
  - the SHA-256 in $JfrJavaSha256 is the one of the PerfJfrCsv.java that perf-metrics.sh writes
    (perf-metrics.sh: printf '%s\n' "${PM_JFR_JAVA}"), so -ConvertJfr accepts it
  - the thread-name groups of the report (C# ThreadGroup, used for top -H) are the same patterns, in the
    same order, as tgroup in perf-metrics.sh (PM_TGROUP_AWK, used for /proc and jcmd Thread.print)
  - the file is UTF-8 (BOM) with CRLF line endings
  - both distribution patches carry the current collector byte for byte

usage: python test/report/check_report_script.py
"""
import hashlib
import io
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
REPORT = os.path.join(ROOT, 'report', 'New-PerfMetricsReport.ps1')
PERF = os.path.join(ROOT, 'docker', 'base', 'perf-metrics.sh')
problems = []

raw = open(REPORT, 'rb').read()
if not raw.startswith(b'\xef\xbb\xbf'):
    problems.append('report: no UTF-8 BOM')
if raw.count(b'\n') != raw.count(b'\r\n'):
    problems.append('report: not CRLF everywhere (LF=%d CRLF=%d)' % (raw.count(b'\n'), raw.count(b'\r\n')))
s = raw.decode('utf-8-sig').replace('\r\n', '\n')
nl = chr(10)
start = s.index(nl + '<#PERFRPT-MAIN' + nl) + 1
end = s.rindex('PERFRPT-MAIN#>')
boot = s[s.index('#requires'):start]
bad = sorted(set(c for c in boot if ord(c) > 127))
if bad:
    problems.append('report: non-ASCII characters in the bootstrap: %r' % bad[:10])
body = s[start + len('<#PERFRPT-MAIN'):end]
if '#>' in body:
    problems.append('report: "#>" inside the program block at line %d' % (s[:start + len('<#PERFRPT-MAIN') + body.index('#>')].count(nl) + 1))
if '\t' in s:
    problems.append('report: tab character at line %d' % (s[:s.index('\t')].count(nl) + 1))
lost = ['U+%04X at line %d' % (ord(ch), i) for i, line in enumerate(s.split(nl), 1) for ch in line
        if ord(ch) > 127 and not ch.encode('cp932', 'ignore')]
if lost:
    problems.append('report: characters that CP932 does not have: %s' % ', '.join(lost[:5]))

pm = io.open(PERF, encoding='utf-8').read()
for patch_name in ('pin_method.patch', 'container_link_method.patch'):
    with open(os.path.join(ROOT, 'patches', patch_name), 'rb') as patch:
        part = patch.read().partition(b'+++ b/docker/base/perf-metrics.sh\n')[2].split(b'diff --git ', 1)[0]
    rows = part.splitlines(keepends=True)[1:]
    if not all(row.startswith(b'+') for row in rows) or b''.join(row[1:] for row in rows) != pm.encode('utf-8'):
        problems.append('%s: collector differs from docker/base/perf-metrics.sh' % patch_name)
a = pm.index("PM_JFR_JAVA='") + len("PM_JFR_JAVA='")
b = pm.index(nl + "}'" + nl, a) + 2
expect = hashlib.sha256((pm[a:b] + nl).encode('utf-8')).hexdigest().upper()
m = re.search(r"\$JfrJavaSha256 = @\(([^)]*)\)", s)
found = re.findall(r"'([0-9A-F]{64})'", m.group(1)) if m else []
if expect not in found:
    problems.append('report: $JfrJavaSha256 %s does not contain the PerfJfrCsv.java hash %s of perf-metrics.sh' % (found, expect))


def alternatives(regex):
    """'^(A|B)' -> ['^A', '^B'], '( X$| Y$)' -> [' X$', ' Y$'], awk's '\\/' -> '/'."""
    regex = regex.replace('\\/', '/')
    if regex.startswith('^(') and regex.endswith(')'):
        return ['^' + a for a in regex[2:-1].split('|')]
    if regex.startswith('(') and regex.endswith(')'):
        return regex[1:-1].split('|')
    return [regex]


# perf-metrics.sh: if (n ~ /re/ [|| n ~ /re/]) return "group"
a = pm.index("PM_TGROUP_AWK='")
awk_body = pm[a:pm.index(nl + "'" + nl, a)]
shell_groups = []
for cond, group in re.findall(r'if \((n ~ /.*/)\) return "([a-z-]+)"', awk_body):
    pats = [p for r in re.findall(r'n ~ /(.*?)/(?: \|\||$)', cond) for p in alternatives(r)]
    shell_groups.append((group, sorted(pats)))
# report: static readonly Regex TgXx = new Regex("re", ...); ThreadGroup: if (TgXx.IsMatch(n)) return "group";
cs_regex = {name: rx.replace('\\\\', '\\') for name, rx in re.findall(r'static readonly Regex (Tg\w+) = new Regex\("(.*?)", RegexOptions', s)}
cs_groups = [(group, sorted(alternatives(cs_regex.get(name, '?'))))
             for name, group in re.findall(r'if \((Tg\w+)\.IsMatch\(n\)\) return "([a-z-]+)";', s)]
if not shell_groups or shell_groups != cs_groups:
    problems.append('report: the C# ThreadGroup %s differs from tgroup of perf-metrics.sh %s' % (cs_groups, shell_groups))

readme_path = os.path.join(ROOT, 'README.md')
cmp_count = len(re.findall(r"\(CmpDef\s+'[^']+'", s))
readme_text = io.open(readme_path, encoding='utf-8').read()
readme_counts = sorted(set(int(x) for x in re.findall(r'([0-9]+)\s*指標', readme_text)))
if not readme_counts or any(c != cmp_count for c in readme_counts):
    problems.append('README.md: metric count(s) %s do not match CmpDef count %d' % (readme_counts, cmp_count))

for p in problems:
    print('NG ', p)
print('report checks: %s (PerfJfrCsv.java sha256 %s...)' % ('NG' if problems else 'OK', expect[:16]))
sys.exit(1 if problems else 0)
