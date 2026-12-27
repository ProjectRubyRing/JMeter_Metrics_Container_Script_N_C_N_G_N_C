<#
.SYNOPSIS
    Regression test for report/New-PerfMetricsReport.ps1 (Windows PowerShell 5.1 / PowerShell 7).

.DESCRIPTION
    Runs the report against test/fixtures/perf_sample in several shapes and checks the results:
      1. a perf/ directory                      -> file name has the container / service names and
                                                   the time range (first row - last row of cpu_sched.csv)
      2. a parent directory with front/back, a duplicate mid/current copy and a pack .tar
                                                -> two workbooks, the duplicate is skipped, the .tar
                                                   next to perf/ is not extracted again
      3. service / component name variants      -> sf_api / interapi / back are normalized
      4. a .tar made by perf-metrics.sh pack    -> extracted and reported
      5. -From / -To with -UseRecordedTime      -> the period is shown on the summary
      6. zip of zips (front_perf_all.zip -> front_logs_<svc>_mid_<task id>_perf.zip -> front/logs/<svc>/
         mid/<task id>/perf/ with 6 files), a work-date directory with front_perf_all.zip and
         back_perf_all.zip, -LatestPerService, the start-time fallback (no cpu_sched.csv)
      7. every workbook: all parts are well-formed XML, chart formulas and defined names point
         to existing sheets, rows / cells are in order, merged ranges do not overlap
      8. (-Excel) every workbook opens in Excel without a repair log
      9. the summary has the detailed analysis (recommended CPU, heap settings, DB pool size) and,
         for the 6-file perf/, the proposal of the missing metrics; cpu_sched.csv is the (3) sheet
     10. the legend lists only the sheets of the workbook and the files used; an overview text under every
         chart; the Y axis labels of every chart are all different; low load (under 0.1 core) gives the CPU
         axis 0.00 / 0.02 / ... / 0.10; (-Excel) the chart sheet has no automatic page break
     11. every row of the recommended additional metrics has the commands to get it and a priority (high / middle /
         low, sorted high to low within each analysis); the section names a collection group (1) - (4) only when the
         workbook has a sheet of that group (no (4) for cpu_env.csv in the 6-file perf/, only (1) in a perf/ with
         jboss-cli files only); a collector.log in another
         format gives a collector log sheet with only the content column; a perf_meta.csv without the expected data
         hides the collection info sheet (state="hidden"), leaves it out of the legend and of the summary's excerpt title
     12. the comparison summary (perf_summary_*.xlsx, a separate workbook): made only when 2 or more task workbooks are
         made; one sheet per container for the services (average / median / relative values) and per service for the
         tasks; with one sf-api task at twice the CPU, sf-api's relative average is 1.25 / 1.083 = 1.154 while its
         relative median stays 1.00, the task is highlighted and listed as an outlier; the task list links to the task
         workbooks; (-Excel) it opens without a repair log
     13. the item guide (perf_item_guide_*.xlsx, a separate workbook): Meiryo UI / #333333 / #1A2B4C / #800020; its sheet
         list is the sheets of the workbooks made, one row per data column, every chart title, no item without an
         explanation (also the priority column of the recommended additional metrics); with 2 or more workbooks the
         comparison summary items and the book counts (7 / 7); -NoItemGuide makes none; (-Excel) it opens without a
         repair log
     14. -NoRecommendedMetrics leaves the recommended additional metrics out of the summary and the legend (and the
         detailed analysis and the item guide do not point to the section); -Service makes the workbooks, the
         comparison summary and the item guide of the given ECS services only (name variants accepted), an unknown
         name or no matching perf/ is an error
    (The summary and item guide workbooks are not counted in the per-task file checks of 1 - 6.)
    This file is ASCII only on purpose (Windows PowerShell 5.1 reads a BOM-less file as ANSI);
    Japanese strings are built from character codes.

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\test\report\Test-PerfMetricsReport.ps1 -Excel
#>
[CmdletBinding()]
param([switch]$Excel, [switch]$Keep)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$report = Join-Path $root 'report\New-PerfMetricsReport.ps1'
$fixture = Join-Path $root 'test\fixtures\perf_sample'
$work = Join-Path ([IO.Path]::GetTempPath()) ('perfrpt_test_' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
$script:pass = 0; $script:fail = 0
function Ok([bool]$cond, [string]$name) {
    if ($cond) { $script:pass++; Write-Host ('  PASS  ' + $name) } else { $script:fail++; Write-Host ('  FAIL  ' + $name) -ForegroundColor Red }
}
$FRONT = -join [char[]](0x30D5, 0x30ED, 0x30F3, 0x30C8, 0x30B3, 0x30F3, 0x30C6, 0x30CA)   # front container
$BACK = -join [char[]](0x30D0, 0x30C3, 0x30AF, 0x30B3, 0x30F3, 0x30C6, 0x30CA)           # back container
$SVC = -join [char[]](0x30B5, 0x30FC, 0x30D3, 0x30B9)                                     # service
$LOGID = '20261024141140-6jlezcax'
$STAMP = '20261024_231145-20261024_231415'  # first - last data row of the fixture's cpu_sched.csv (2026-10-24 23:11:45 - 23:14:15)
$T0 = [DateTime]::new(2026, 10, 24, 23, 11, 45)
$T1 = [DateTime]::new(2026, 10, 24, 23, 14, 15)
$Inv = [Globalization.CultureInfo]::InvariantCulture
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$SIX = @('perf_meta.csv', 'jvm_jstat_gc.csv', 'cpu_sched.csv', 'collector.log', 'cli_jvm.csv', 'cli_datasource.csv')
$SIX_SHEETS = 9                     # summary, charts, 2 x CLI, jstat, cpu_sched, collector log, meta, legend
function U([int[]]$codes) { return -join [char[]]$codes }
$SCHED = 'CPU' + (U 0x30B9, 0x30B1, 0x30B8, 0x30E5, 0x30FC, 0x30EA, 0x30F3, 0x30B0)   # CPU scheduling
$SCHED3 = (U 0x2462) + $SCHED                                                        # (3)CPU scheduling sheet
$SCHED4 = (U 0x2463) + $SCHED                                                        # old name (4)CPU scheduling
$ANA = U 0x8A73, 0x7D30, 0x5206, 0x6790                                               # detailed analysis
$ANA_CPU = $ANA + ': CPU'
$ANA_HEAP = $ANA + ': ' + (U 0x30D2, 0x30FC, 0x30D7, 0x30E1, 0x30E2, 0x30EA)          # ...: heap memory
$ANA_DB = $ANA + ': DB ' + (U 0x63A5, 0x7D9A, 0x30D7, 0x30FC, 0x30EB)                 # ...: DB connection pool
$NEED = U 0x8FFD, 0x52A0, 0x3092, 0x63A8, 0x5968, 0x3059, 0x308B, 0x30E1, 0x30C8, 0x30EA, 0x30AF, 0x30B9   # recommended additional metrics
$LEGEND = U 0x51E1, 0x4F8B                                                            # legend sheet
$GAIKYO = U 0x6982, 0x6CC1                                                            # "overview" text under each chart
$SHARE = (U 0x53D6, 0x308A, 0x5206) + ' (vCPU)'                                       # share line (series name)
$JBTOTAL = 'JBoss ' + (U 0x5408, 0x8A08)                                               # "JBoss total" (series of the CPU chart)
$JVMCPU = 'JVM ' + (U 0x306E) + ' CPU ' + (U 0x6570)                                   # "CPU count of the JVM" (series)
$OSCPU = 'CPU ' + (U 0x6570, 0xFF08) + 'OS' + (U 0xFF09)                               # "CPU count (OS)" (series)
# sheets that the 6-file perf/ does not make (must not be in its legend)
$ABSENT = @(((U 0x2460) + 'HTTP'), ((U 0x2462) + 'top' + (U 0x6982, 0x8981)), ((U 0x2463) + 'CPU' + (U 0x5224, 0x5B9A)), ((U 0x2461) + 'JFR' + (U 0x4E0A, 0x4F4D)))
$LOGSHEET = U 0x53CE, 0x96C6, 0x30ED, 0x30B0                                            # collector log sheet
$METASHEET = U 0x53CE, 0x96C6, 0x60C5, 0x5831                                           # collection info sheet
$MSGCOL = U 0x5185, 0x5BB9                                                              # "content" column of the collector log
$TIMECOL = U 0x6642, 0x523B, 0xFF08, 0x30B3, 0x30F3, 0x30C6, 0x30CA, 0xFF09             # "time (container)" column of the collector log
$CMDHEAD = U 0x3010, 0x53D6, 0x5F97, 0x30B3, 0x30DE, 0x30F3, 0x30C9, 0x3011             # "[commands]" in the reason / how-to cell
$MARKS = @((U 0x2460), (U 0x2461), (U 0x2462), (U 0x2463))                              # (1) - (4): collection groups = first character of the sheet names
$PRIHEAD = U 0x512A, 0x5148, 0x5EA6                                                     # "priority" column of the recommended additional metrics
$PRI = @((U 0x9AD8), (U 0x4E2D), (U 0x4F4E))                                            # priority: high / middle / low
$METAREF = U 0x5168, 0x9805, 0x76EE, 0x306F, 0x300C, 0x53CE, 0x96C6, 0x60C5, 0x5831, 0x300D, 0x30B7, 0x30FC, 0x30C8   # "all items: the collection info sheet"
# comparison summary workbook (12.)
$SUMMARY = U 0x30B5, 0x30DE, 0x30EA, 0x30FC                                                          # summary sheet
$GRAPH = U 0x30B0, 0x30E9, 0x30D5                                                                    # chart sheet
$SVCCMP = U 0x30B5, 0x30FC, 0x30D3, 0x30B9, 0x9593, 0x6BD4, 0x8F03, 0xFF08                           # "service comparison (" sheet
$TCMP = U 0x30BF, 0x30B9, 0x30AF, 0x6BD4, 0x8F03, 0xFF08                                             # "task comparison (" sheet
# ($bk is a loop variable below: PowerShell variable names ignore case)
$FRONTJ = U 0x30D5, 0x30ED, 0x30F3, 0x30C8                                                           # front
$BACKJ = U 0x30D0, 0x30C3, 0x30AF                                                                    # back
$DOT = U 0x30FB; $RP = U 0xFF09
$TASKLIST = U 0x30BF, 0x30B9, 0x30AF, 0x4E00, 0x89A7                                                 # task list sheet
$FINDLIST = U 0x6240, 0x898B, 0x4E00, 0x89A7                                                         # findings list sheet
$CPUAVG = 'JBoss ' + (U 0x306E) + ' CPU ' + (U 0x4F7F, 0x7528, 0x91CF, 0xFF08, 0x5E73, 0x5747, 0xFF09)   # "JBoss CPU usage (average)"
# item guide workbook (13.)
$GD_COVER = U 0x8868, 0x7D19                                                                         # cover
$GD_SHEETS = U 0x30B7, 0x30FC, 0x30C8, 0x4E00, 0x89A7                                                # sheet list
$GD_SUM = U 0x30B5, 0x30DE, 0x30EA, 0x30FC, 0x306E, 0x9805, 0x76EE                                   # items of the summary
$GD_CHART = U 0x30B0, 0x30E9, 0x30D5, 0x306E, 0x9805, 0x76EE                                         # items of the charts
$GD_DATA = U 0x30C7, 0x30FC, 0x30BF, 0x30B7, 0x30FC, 0x30C8, 0x306E, 0x9805, 0x76EE                   # items of the data sheets
$GD_AUX = U 0x88DC, 0x52A9, 0x30B7, 0x30FC, 0x30C8, 0x306E, 0x9805, 0x76EE                           # items of the section sheets
$GD_CMP = U 0x6BD4, 0x8F03, 0x30B5, 0x30DE, 0x30EA, 0x30FC, 0x306E, 0x9805, 0x76EE                   # items of the comparison summary
$GD_JUDGE = U 0x5224, 0x5B9A, 0x57FA, 0x6E96                                                         # criteria
$GD_GLOS = U 0x7528, 0x8A9E, 0x96C6                                                                  # glossary
$GD_NODESC = U 0x8AAC, 0x660E, 0x306F, 0x307E, 0x3060, 0x3042, 0x308A, 0x307E, 0x305B, 0x3093       # "no explanation yet"
$GD_MISSMSG = U 0x8AAC, 0x660E, 0x306E, 0x7121, 0x3044, 0x9805, 0x76EE                               # "items without explanation" (output)
$GD_JFRTOP = (U 0x2461) + 'JFR' + (U 0x4E0A, 0x4F4D); $GD_JFRREC = (U 0x2461) + 'JFR' + (U 0x8A18, 0x9332); $GD_CPUJ = (U 0x2463) + 'CPU' + (U 0x5224, 0x5B9A)

function Invoke-Report([string[]]$argv) {
    # run the report with the same PowerShell as this script (powershell.exe 5.1 or pwsh 7)
    $exe = (Get-Process -Id $PID).Path
    # stderr of the child (an error message) must not stop this script ($ErrorActionPreference = 'Stop' + 2>&1)
    $old = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try { $out = & $exe -NoProfile -ExecutionPolicy Bypass -File $report @argv 2>&1 } finally { $ErrorActionPreference = $old }
    return @{ Code = $LASTEXITCODE; Out = (@($out) -join "`n") }
}
function Copy-Perf([string]$dest, [string]$comp, [string]$svc, [string]$newId) {
    New-Item -ItemType Directory -Force -Path $dest | Out-Null
    Copy-Item -Path (Join-Path $fixture '*') -Destination $dest -Recurse -Force
    $meta = Join-Path $dest 'perf_meta.csv'
    $t = [IO.File]::ReadAllText($meta, (New-Object System.Text.UTF8Encoding($false)))
    $t = $t.Replace('/mnt/logs/front/logs/intra-web/mid/' + $LOGID + '/perf', "/mnt/logs/$comp/logs/$svc/mid/$newId/perf")
    $t = [regex]::Replace($t, '(?m)^container,log_id,.*$', 'container,log_id,"' + $newId + '"')
    [IO.File]::WriteAllText($meta, $t, (New-Object System.Text.UTF8Encoding($false)))
}
# Move every time stamp of a perf/ copy by $sec seconds (timestamp,epoch are the first two columns
# of the time-series CSVs; perf_meta.csv has perf,start_time / perf,start_epoch).
function Move-PerfTime([string]$dir, [int]$sec) {
    foreach ($f in (Get-ChildItem -LiteralPath $dir -File -Filter '*.csv')) {
        $lines = [IO.File]::ReadAllLines($f.FullName, $Utf8NoBom)
        for ($i = 0; $i -lt $lines.Length; $i++) {
            $m = [regex]::Match($lines[$i], '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\d+),')
            if ($m.Success) {
                $t = [DateTime]::ParseExact($m.Groups[1].Value, 'yyyy-MM-dd HH:mm:ss', $Inv).AddSeconds($sec)
                $lines[$i] = $t.ToString('yyyy-MM-dd HH:mm:ss', $Inv) + ',' + ([long]$m.Groups[2].Value + $sec) + ',' + $lines[$i].Substring($m.Length)
                continue
            }
            $m = [regex]::Match($lines[$i], '^perf,start_time,"(.+)"$')
            if ($m.Success) { $lines[$i] = 'perf,start_time,"' + [DateTime]::ParseExact($m.Groups[1].Value, 'yyyy-MM-dd HH:mm:ss', $Inv).AddSeconds($sec).ToString('yyyy-MM-dd HH:mm:ss', $Inv) + '"'; continue }
            $m = [regex]::Match($lines[$i], '^perf,start_epoch,"(\d+)"$')
            if ($m.Success) { $lines[$i] = 'perf,start_epoch,"' + ([long]$m.Groups[1].Value + $sec) + '"' }
        }
        [IO.File]::WriteAllText($f.FullName, (($lines -join "`n") + "`n"), $Utf8NoBom)
    }
}
# A zip with "/" separators like zip on Linux (optionally with directory entries)
function New-TestZip([string]$srcDir, [string]$zipPath, [bool]$dirEntries) {
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $zipPath) | Out-Null
    $root = (Resolve-Path -LiteralPath $srcDir).ProviderPath.TrimEnd('\') + '\'
    $fs = [IO.File]::Open($zipPath, [IO.FileMode]::Create)
    $za = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
    try {
        if ($dirEntries) { foreach ($d in (Get-ChildItem -LiteralPath $srcDir -Recurse -Directory | Sort-Object FullName)) { [void]$za.CreateEntry($d.FullName.Substring($root.Length).Replace('\', '/') + '/') } }
        foreach ($f in (Get-ChildItem -LiteralPath $srcDir -Recurse -File | Sort-Object FullName)) {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($za, $f.FullName, $f.FullName.Substring($root.Length).Replace('\', '/'))
        }
    } finally { $za.Dispose(); $fs.Dispose() }
}
# One task as the user's tool receives it: <comp>_logs_<svc>_mid_<id>_perf.zip containing
# <comp>/logs/<svc>/mid/<id>/perf/ with the 6 files, the times moved by $sec seconds
function New-TaskZip([string]$destDir, [string]$comp, [string]$svc, [string]$id, [int]$sec, [bool]$dirEntries, [double]$cpu = 1.0) {
    $stage = Join-Path $work ('stage\' + $id)
    $perf = Join-Path $stage "$comp\logs\$svc\mid\$id\perf"
    Copy-Perf $perf $comp $svc $id
    foreach ($f in (Get-ChildItem -LiteralPath $perf)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    Move-PerfTime $perf $sec
    if ($cpu -ne 1.0) { Scale-Cpu $perf $cpu }
    New-TestZip $stage (Join-Path $destDir ($comp + '_logs_' + $svc + '_mid_' + $id + '_perf.zip')) $dirEntries
}
# (the service parameter must not be called $svc: PowerShell variable names ignore case and $SVC is taken)
function Report-Name([string]$cont, [string]$service, [int]$sec, [string]$id) {
    return 'perf_report_' + $cont + '_' + $service + $SVC + '_' + $T0.AddSeconds($sec).ToString('yyyyMMdd_HHmmss', $Inv) + '-' + $T1.AddSeconds($sec).ToString('yyyyMMdd_HHmmss', $Inv) + '_' + $id + '.xlsx'
}
# task workbooks (the comparison summary perf_summary_*.xlsx is checked separately in 12., the item guide perf_item_guide_*.xlsx in 13.)
function Find-OutputBook([string]$dir, [string]$name) {
    $matchesByName = @(Get-ChildItem -LiteralPath $dir -Recurse -File -Filter $name)
    if ($matchesByName.Count -ne 1) { throw "Expected one workbook named $name under $dir, found $($matchesByName.Count)" }
    return $matchesByName[0].FullName
}
function Xlsx-Names([string]$dir) { return @(Get-ChildItem -LiteralPath $dir -Recurse -File -Filter '*.xlsx' -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike 'perf_summary_*' -and $_.Name -notlike 'perf_item_guide_*' } | ForEach-Object { $_.Name } | Sort-Object) }
function Summary-Names([string]$dir) { return @(Get-ChildItem -LiteralPath $dir -Recurse -File -Filter 'perf_summary_*.xlsx' -ErrorAction SilentlyContinue | ForEach-Object { $_.Name }) }
function Guide-Names([string]$dir) { return @(Get-ChildItem -LiteralPath $dir -Filter 'perf_item_guide_*.xlsx' -ErrorAction SilentlyContinue | ForEach-Object { $_.Name }) }
# texts of the inline-string cells of column $col of a sheet, in row order
function Col-Texts([string]$xml, [string]$col) { return @([regex]::Matches($xml, '<c r="' + $col + '\d+"[^>]*t="inlineStr"><is><t[^>]*>([^<]*)</t>') | ForEach-Object { $_.Groups[1].Value }) }
# row number of the cell in column $col whose text is $text (0 = none), and the number in a cell ($null = none)
function Row-With([string]$xml, [string]$col, [string]$text) {
    $m = [regex]::Match($xml, '<c r="' + $col + '(\d+)"[^>]*t="inlineStr"><is><t[^>]*>' + [regex]::Escape($text) + '</t>')
    if ($m.Success) { return [int]$m.Groups[1].Value }; return 0
}
function Cell-Num([string]$xml, [string]$ref) {
    $m = [regex]::Match($xml, '<c r="' + $ref + '"[^>]*><v>([^<]*)</v>')
    if ($m.Success) { return [double]::Parse($m.Groups[1].Value, $Inv) }; return $null
}
# multiply the JBoss CPU columns of cpu_sched.csv by $k (a task that uses more CPU than the others)
function Scale-Cpu([string]$dir, [double]$k) {
    $p = Join-Path $dir 'cpu_sched.csv'; $lines = [IO.File]::ReadAllLines($p, $Utf8NoBom); $hd = $lines[0].Split(',')
    $ci = @(foreach ($c in @('jboss_cpu_cores', 'gc_cpu_cores', 'jit_cpu_cores', 'app_cpu_cores')) { [Array]::IndexOf($hd, $c) })
    for ($i = 1; $i -lt $lines.Length; $i++) { $fs = $lines[$i].Split(','); foreach ($j in $ci) { if ($j -ge 0 -and $j -lt $fs.Length -and $fs[$j] -ne '') { $fs[$j] = ([double]::Parse($fs[$j], $Inv) * $k).ToString('0.000', $Inv) } }; $lines[$i] = $fs -join ',' }
    [IO.File]::WriteAllText($p, (($lines -join "`n") + "`n"), $Utf8NoBom)
}
function Same-Set([string[]]$a, [string[]]$b) {
    if (@($a).Count -ne @($b).Count) { return $false }
    foreach ($x in $a) { if ($b -notcontains $x) { return $false } }
    return $true
}

# ---- structural check of one .xlsx --------------------------------------------------------
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function ColNum([string]$c) { $n = 0; foreach ($ch in $c.ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }; return $n }
function Test-Xlsx([string]$path) {
    $problems = New-Object System.Collections.Generic.List[string]
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $xml = @{}
        foreach ($e in $zip.Entries) {
            if ($e.FullName -notmatch '\.(xml|rels)$') { continue }
            $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
            try { $d = New-Object Xml.XmlDocument; $d.LoadXml($sr.ReadToEnd()); $xml[$e.FullName] = $d } catch { $problems.Add('xml: ' + $e.FullName + ' ' + $_.Exception.Message) } finally { $sr.Dispose() }
        }
        $wb = $xml['xl/workbook.xml']
        $ns = New-Object Xml.XmlNamespaceManager($wb.NameTable)
        $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
        $ns.AddNamespace('c', 'http://schemas.openxmlformats.org/drawingml/2006/chart')
        $sheets = @($wb.SelectNodes('//m:sheets/m:sheet', $ns) | ForEach-Object { $_.GetAttribute('name') })
        foreach ($s in $sheets) { if ($s.Length -gt 31 -or $s -match '[\[\]:*?/\\]') { $problems.Add('bad sheet name ' + $s) } }
        foreach ($k in @($xml.Keys | Where-Object { $_ -like 'xl/charts/chart*.xml' })) {
            $cd = $xml[$k]; $cns = New-Object Xml.XmlNamespaceManager($cd.NameTable); $cns.AddNamespace('c', 'http://schemas.openxmlformats.org/drawingml/2006/chart')
            foreach ($f in $cd.SelectNodes('//c:f', $cns)) { $m = [regex]::Match($f.InnerText, "^'(.+)'!"); if ($m.Success -and $sheets -notcontains $m.Groups[1].Value) { $problems.Add('chart ref ' + $f.InnerText) } }
            foreach ($el in $cd.SelectNodes('//c:max | //c:min | //c:majorUnit | //c:minorUnit', $cns)) {
                $valStr = $el.GetAttribute('val')
                $numV = 0.0
                if (-not [double]::TryParse($valStr, [Globalization.NumberStyles]::Float, $Inv, [ref]$numV) -or [double]::IsNaN($numV) -or [double]::IsInfinity($numV)) {
                    $problems.Add($k + ' invalid axis num ' + $el.LocalName + '=' + $valStr)
                } elseif (($el.LocalName -eq 'majorUnit' -or $el.LocalName -eq 'minorUnit' -or $el.LocalName -eq 'max') -and $numV -le 0.0) {
                    $problems.Add($k + ' non-positive axis num ' + $el.LocalName + '=' + $valStr)
                }
            }
        }
        foreach ($dn in $wb.SelectNodes('//m:definedNames/m:definedName', $ns)) {
            $m = [regex]::Match($dn.InnerText, "^'(.+)'!")
            if ($m.Success -and $sheets[[int]$dn.GetAttribute('localSheetId')] -ne $m.Groups[1].Value) { $problems.Add('defined name ' + $dn.InnerText) }
        }
        for ($i = 1; $i -le $sheets.Count; $i++) {
            $sd = $xml['xl/worksheets/sheet' + $i + '.xml']
            if ($null -eq $sd) { $problems.Add('missing sheet' + $i); continue }
            $sns = New-Object Xml.XmlNamespaceManager($sd.NameTable); $sns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $lastR = 0
            foreach ($row in $sd.SelectNodes('//m:sheetData/m:row', $sns)) {
                $rn = [int]$row.GetAttribute('r'); if ($rn -le $lastR) { $problems.Add($sheets[$i - 1] + ' row order ' + $rn) }; $lastR = $rn
                $lastC = 0
                foreach ($c in $row.ChildNodes) {
                    $m = [regex]::Match($c.GetAttribute('r'), '^([A-Z]+)(\d+)$')
                    if ([int]$m.Groups[2].Value -ne $rn) { $problems.Add($sheets[$i - 1] + ' cell row ' + $c.GetAttribute('r')) }
                    $cn = ColNum $m.Groups[1].Value; if ($cn -le $lastC) { $problems.Add($sheets[$i - 1] + ' cell order ' + $c.GetAttribute('r')) }; $lastC = $cn
                }
            }
            $seen = @{}
            foreach ($mc in $sd.SelectNodes('//m:mergeCells/m:mergeCell', $sns)) {
                $p = $mc.GetAttribute('ref').Split(':'); $a = [regex]::Match($p[0], '^([A-Z]+)(\d+)$'); $b = [regex]::Match($p[1], '^([A-Z]+)(\d+)$')
                for ($r = [int]$a.Groups[2].Value; $r -le [int]$b.Groups[2].Value; $r++) {
                    for ($c = (ColNum $a.Groups[1].Value); $c -le (ColNum $b.Groups[1].Value); $c++) { $k = "$r,$c"; if ($seen.ContainsKey($k)) { $problems.Add($sheets[$i - 1] + ' merge overlap ' + $mc.GetAttribute('ref')) }; $seen[$k] = 1 }
                }
            }
        }
        $li = [Array]::IndexOf($sheets, $LEGEND)
        $hidden = @($wb.SelectNodes('//m:sheets/m:sheet', $ns) | Where-Object { $_.GetAttribute('state') -eq 'hidden' } | ForEach-Object { $_.GetAttribute('name') })
        return [pscustomobject]@{ Sheets = $sheets; Hidden = $hidden; Docs = $xml; Charts = @($xml.Keys | Where-Object { $_ -like 'xl/charts/chart*.xml' }).Count; Problems = $problems; Summary = $xml['xl/worksheets/sheet1.xml'].OuterXml
            Legend = $(if ($li -ge 0) { $xml['xl/worksheets/sheet' + ($li + 1) + '.xml'].OuterXml } else { '' }); ChartSheet = $xml['xl/worksheets/sheet2.xml'].OuterXml
            ChartXml = @($xml.Keys | Where-Object { $_ -like 'xl/charts/chart*.xml' } | ForEach-Object { $xml[$_].OuterXml }) }
    } finally { $zip.Dispose() }
}
# texts of the column A cells (inline strings) of a sheet
function ColA-Texts([string]$sheetXml) {
    $h = @{}
    foreach ($m in [regex]::Matches($sheetXml, '<c r="A\d+"[^>]*t="inlineStr"><is><t[^>]*>([^<]*)</t>')) { $h[$m.Groups[1].Value] = 1 }
    return $h
}
# XML of a sheet by name ('' when the workbook has no such sheet)
function Sheet-Xml($chk, [string]$name) {
    $i = [Array]::IndexOf($chk.Sheets, $name)
    if ($i -lt 0) { return '' }
    return $chk.Docs['xl/worksheets/sheet' + ($i + 1) + '.xml'].OuterXml
}
# rows of the summary section whose title contains $title: one hashtable (column letter -> text) per row with
# 3 or more texts (the first one is the header of the section; the note under the title has one text only)
function Sec-Cells([string]$xml, [string]$title) {
    $out = New-Object System.Collections.Generic.List[object]; $on = $false
    foreach ($rm in [regex]::Matches($xml, '(?s)<row [^>]*>(.*?)</row>')) {
        $h = @{}
        foreach ($cm in [regex]::Matches($rm.Groups[1].Value, '<c r="([A-Z]+)\d+"[^>]*t="inlineStr"><is><t[^>]*>([^<]*)</t>')) { $h[$cm.Groups[1].Value] = $cm.Groups[2].Value }
        $a = [string]$h['A']
        if ($a.StartsWith((U 0x25A0) + ' ')) { $on = $a.Contains($title); continue }
        if ($on -and $h.Count -ge 3) { $out.Add($h) }
    }
    return , $out
}
# recommended additional metrics: the collection groups (1) - (4) named in the section although the workbook has
# no sheet of that group (the user saw "cpu_env.csv ((4) ...)" in a workbook without a (4) sheet)
function Need-MarkProblems($chk) {
    $bad = @()
    $cells = Sec-Cells $chk.Summary $NEED
    foreach ($mk in $MARKS) {
        if (@($chk.Sheets | Where-Object { $_.StartsWith($mk) }).Count -gt 0) { continue }
        foreach ($h in $cells) { foreach ($k in @($h.Keys)) { if (([string]$h[$k]).Contains($mk)) { $bad += ($mk + ' in ' + $k + ': ' + [string]$h['B']) } } }
    }
    return $bad
}
# Y axis of every chart: with an explicit major unit, the labels 0, major, 2 x major, ... up to max, shown with the
# number format of the axis, must all be different (the user saw 0.0, 0.0, 0.0, 0.1, 0.1 ...) and be 1 to 10 steps
function Axis-Problems($chartXmls) {
    $bad = @()
    foreach ($cx in $chartXmls) {
        # the Y axis is the 2nd value axis of a scatter chart, the only one of a bar chart (comparison summary)
        $parts = $cx -split '<c:valAx>'
        $yi = $(if ($cx.Contains('<c:barChart>')) { 1 } else { 2 })
        if ($parts.Count -le $yi) { continue }
        $ax = $parts[$yi]
        $mj = [regex]::Match($ax, '<c:majorUnit val="([^"]+)"'); if (-not $mj.Success) { continue }
        $mxm = [regex]::Match($ax, '<c:max val="([^"]+)"')
        $fm = [regex]::Match($ax, '<c:numFmt formatCode="([^"]+)"').Groups[1].Value
        $maj = [double]::Parse($mj.Groups[1].Value, $Inv); $top = [double]::Parse($mxm.Groups[1].Value, $Inv)
        # a percent format (0.0%) shows the value x 100
        $pc = $fm.EndsWith('%'); $f0 = $fm.TrimEnd('%'); $sc = $(if ($pc) { 100.0 } else { 1.0 })
        $dec = 0; $p = $f0.IndexOf('.'); if ($p -ge 0) { $dec = $f0.Length - $p - 1 }
        $n = [int][Math]::Round($top / $maj)
        $labels = @{}; for ($k = 0; $k -le $n; $k++) { $labels[([Math]::Round($k * $maj * $sc, $dec)).ToString('F' + $dec, $Inv)] = 1 }
        if ($labels.Count -ne $n + 1 -or $n -lt 1 -or $n -gt 10 -or $mxm.Groups[1].Value.Length -gt 12) {
            $bad += ([regex]::Match($cx, '<a:t>([^<]*)</a:t>').Groups[1].Value + ' max=' + $mxm.Groups[1].Value + ' major=' + $maj + ' fmt=' + $fm)
        }
    }
    # (not "return , $bad": the caller collects the problems of several workbooks with += @(...))
    return $bad
}
function Test-Excel([string]$path) {
    $before = @(Get-ChildItem -Path $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false
    $auto = -1
    try {
        $wb = $xl.Workbooks.Open($path, 0, $true); $n = $wb.Worksheets.Count
        # print layout of the chart sheet: only the manual page breaks of the report (an automatic break = a chart cut in two)
        try { $hb = $wb.Worksheets.Item(2).HPageBreaks; $auto = 0; for ($i = 1; $i -le $hb.Count; $i++) { if ($hb.Item($i).Type -ne -4135) { $auto++ } } } catch { $auto = -1 }
        $wb.Close($false)
    } finally {
        # Excel ends only when every reference is gone (workbook, sheets, page breaks): without the collection one hidden Excel (about 250 MB)
        # per workbook stays until the end of the test and the PC runs out of memory
        $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        $hb = $null; $wb = $null; $xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
    }
    $after = @(Get-ChildItem -Path $env:TEMP -Filter 'error*.xml' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    return [pscustomobject]@{ Sheets = $n; Repaired = (@($after | Where-Object { $before -notcontains $_ }).Count -gt 0); AutoBreaks = $auto }
}
$created = New-Object System.Collections.Generic.List[string]

try {
    Write-Host '== 1. perf/ directory'
    $o1 = Join-Path $work 'out1'
    $r = Invoke-Report @($fixture, '-OutputPath', $o1); $out1Text = $r.Out
    $name = 'perf_report_' + $FRONT + '_intra-web' + $SVC + '_' + $STAMP + '_' + $LOGID + '.xlsx'
    Ok ($r.Code -eq 0) 'exit code 0'
    Ok (Test-Path -LiteralPath (Find-OutputBook $o1 $name)) ('file name ' + $name)
    Ok ((Summary-Names $o1).Count -eq 0) 'one task workbook -> no comparison summary'
    $created.Add((Find-OutputBook $o1 $name))
    $summaries = New-Object System.Collections.Generic.List[string]

    Write-Host '== 2. parent directory: front + back + duplicate mid/current + pack .tar next to perf/'
    $tree = Join-Path $work 'tree\logs'
    Copy-Perf (Join-Path $tree "front\logs\intra-web\mid\$LOGID\perf") 'front' 'intra-web' $LOGID
    Copy-Perf (Join-Path $tree 'front\logs\intra-web\mid\current\perf') 'front' 'intra-web' $LOGID
    Copy-Perf (Join-Path $tree "back\logs\intra-api\mid\$LOGID\perf") 'back' 'intra-api' $LOGID
    $packDir = Join-Path $tree "front\logs\intra-web\mid\$LOGID"
    & (Join-Path $env:SystemRoot 'System32\tar.exe') -cf (Join-Path $packDir ('perf_' + $LOGID + '_20261024_231417.tar')) -C $packDir perf
    $o2 = Join-Path $work 'out2'
    $r = Invoke-Report @($tree, '-OutputPath', $o2)
    Ok ($r.Code -eq 0) 'exit code 0'
    $files = Xlsx-Names $o2
    Ok ($files.Count -eq 2) ('two workbooks (' + ($files -join ', ') + ')')
    Ok ($files -contains ('perf_report_' + $BACK + '_intra-api' + $SVC + '_' + $STAMP + '_' + $LOGID + '.xlsx')) 'back container / intra-api service'
    Ok ($files -contains ('perf_report_' + $FRONT + '_intra-web' + $SVC + '_' + $STAMP + '_' + $LOGID + '.xlsx')) 'front container / intra-web service'
    Ok ($r.Out -match 'current') 'duplicate mid/current copy reported as skipped'
    Ok ($r.Out -notmatch '\.tar') 'pack .tar next to perf/ is not extracted again'
    foreach ($f in $files) { $created.Add((Find-OutputBook $o2 $f)) }
    # front intra-web + back intra-api: one service per container, one task per service (no charts to make)
    $sum2 = Find-OutputBook $o2 ('perf_summary_' + $STAMP + '.xlsx')
    Ok ((Summary-Names $o2).Count -eq 1 -and (Test-Path -LiteralPath $sum2)) ('two task workbooks (front + back) -> comparison summary perf_summary_' + $STAMP + '.xlsx (' + ((Summary-Names $o2) -join ', ') + ')')
    if (Test-Path -LiteralPath $sum2) {
        $summaries.Add($sum2)
        $c2 = Test-Xlsx $sum2
        $want2 = @($SUMMARY, ($SVCCMP + $FRONTJ + $RP), ($SVCCMP + $BACKJ + $RP), ($TCMP + $FRONTJ + $DOT + 'intra-web' + $RP), ($TCMP + $BACKJ + $DOT + 'intra-api' + $RP), $TASKLIST, $FINDLIST, $LEGEND)
        Ok ($c2.Problems.Count -eq 0 -and ($c2.Sheets -join '|') -eq ($want2 -join '|') -and $c2.Charts -eq 0) ('summary sheets per container / service, no chart sheet when no service has 2 tasks (' + ($c2.Sheets -join ', ') + $(if ($c2.Problems.Count) { ' ' + (($c2.Problems | Select-Object -First 3) -join '; ') } else { '' }) + ')')
    }

    Write-Host '== 3. name variants (sf_api, interapi, Component_name = <service>-front / -back)'
    $o3 = Join-Path $work 'out3'
    $variants = @(
        @('back', 'sf_api', 'L1', $BACK, 'sf-api'),
        @('front', 'interapi', 'L2', $FRONT, 'inter-api'),
        @('interapi-front', 'interapi', 'L3', $FRONT, 'inter-api'),
        @('sfapi-back', 'sfapi', 'L4', $BACK, 'sf-api'),
        @('intra-api-back', 'intra-api', 'L5', $BACK, 'intra-api')
    )
    foreach ($v in $variants) {
        $p = Join-Path $work ('v\' + $v[2] + '\logs\' + $v[0] + '\logs\' + $v[1] + '\mid\' + $v[2] + '\perf')
        Copy-Perf $p $v[0] $v[1] $v[2]
        [void](Invoke-Report @($p, '-OutputPath', $o3))
        $expect = 'perf_report_' + $v[3] + '_' + $v[4] + $SVC + '_' + $STAMP + '_' + $v[2] + '.xlsx'
        Ok (Test-Path -LiteralPath (Find-OutputBook $o3 $expect)) ('/mnt/logs/' + $v[0] + '/logs/' + $v[1] + ' -> ' + $expect)
    }

    Write-Host '== 4. tar archive (perf-metrics.sh pack)'
    $tarDir = Join-Path $work 'tar'; Copy-Perf (Join-Path $tarDir 'perf') 'front' 'intra-web' $LOGID
    $tarExe = Join-Path $env:SystemRoot 'System32\tar.exe'
    $tarFile = Join-Path $work ('perf_' + $LOGID + '_20261024_231417.tar')
    & $tarExe -cf $tarFile -C $tarDir perf
    $o4 = Join-Path $work 'out4\from_tar.xlsx'
    $r = Invoke-Report @($tarFile, '-OutputPath', $o4)
    Ok ($r.Code -eq 0 -and (Test-Path -LiteralPath $o4)) 'report from .tar'
    $created.Add($o4)

    Write-Host '== 5. -From / -To with -UseRecordedTime'
    $o5 = Join-Path $work 'out5\period.xlsx'
    $r = Invoke-Report @($fixture, '-OutputPath', $o5, '-From', '2026-10-24 23:12:00', '-To', '2026-10-24 23:13:30', '-UseRecordedTime')
    Ok ($r.Code -eq 0 -and (Test-Path -LiteralPath $o5)) 'report with period'
    $created.Add($o5)
    $chk = Test-Xlsx $o5
    Ok ($chk.Summary.Contains('-From 2026-10-24 23:12:00 -To 2026-10-24 23:13:30')) 'period shown on the summary'
    Ok ($chk.Summary.Contains('2026/10/24 23:12:00')) 'range starts at -From (recorded time)'
    # only -From: the summary shows '-From ...' alone (no empty '-To')
    $o5b = Join-Path $work 'out5b\period_from.xlsx'
    $r = Invoke-Report @($fixture, '-OutputPath', $o5b, '-From', '2026-10-24 23:12:00', '-UseRecordedTime')
    Ok ($r.Code -eq 0 -and (Test-Path -LiteralPath $o5b)) 'report with -From only'
    $created.Add($o5b)
    $chk = Test-Xlsx $o5b
    Ok ($chk.Summary.Contains('(-From 2026-10-24 23:12:00)') -and -not $chk.Summary.Contains('-To )') -and -not $chk.Summary.Contains('-To)')) 'only -From shown on the summary (no empty -To)'

    Write-Host '== 6. zip of zips (front_perf_all.zip / back_perf_all.zip), 6 files per perf/, -LatestPerService'
    # task id, service, seconds from the fixture's start (2026-10-24 23:11:45)
    $D = 86400
    $frontTasks = @(
        @('0f2304907bc3421c9f3caf8fa55ac9a1', 'sf-api', (-2 * $D)),
        @('0f2304907bc3421c9f3caf8fa55ac9a2', 'sf-api', (-1 * $D)),
        @('0f2304907bc3421c9f3caf8fa55ac9a3', 'sf-api', 0, 2.0),       # uses twice the CPU of the others (12.)
        @('0f2304907bc3421c9f3caf8fa55ac9a4', 'sf-api', 0),            # started in the same second as a3
        @('1a2304907bc3421c9f3caf8fa55ac9b1', 'intra-web', (-1 * $D + 3600)),
        @('1a2304907bc3421c9f3caf8fa55ac9b2', 'intra-web', 600),
        @('2b2304907bc3421c9f3caf8fa55ac9c1', 'inter-api', -3600)
    )
    $backTasks = @(
        @('3c2304907bc3421c9f3caf8fa55ac9d1', 'sf-api', (-1 * $D)),
        @('3c2304907bc3421c9f3caf8fa55ac9d2', 'sf-api', 0),
        @('4d2304907bc3421c9f3caf8fa55ac9e1', 'intra-api', 120)
    )
    $day = Join-Path $work 'input\20261106'
    $inner = Join-Path $work 'inner_front'
    foreach ($x in $frontTasks) { New-TaskZip $inner 'front' $x[1] $x[0] $x[2] $false $(if ($x.Count -gt 3) { $x[3] } else { 1.0 }) }
    New-TestZip $inner (Join-Path $day 'front_perf_all.zip') $false
    # back: inner zips under a folder of the outer zip, with directory entries (zip -r on Linux)
    $innerB = Join-Path $work 'inner_back\back_perf_all'
    foreach ($x in $backTasks) { New-TaskZip $innerB 'back' $x[1] $x[0] $x[2] $true }
    New-TestZip (Split-Path -Parent $innerB) (Join-Path $day 'back_perf_all.zip') $true

    $o6a = Join-Path $work 'out6a'
    $r = Invoke-Report @((Join-Path $day 'front_perf_all.zip'), '-OutputPath', $o6a); $out6aText = $r.Out
    $expect = @($frontTasks | ForEach-Object { Report-Name $FRONT $_[1] $_[2] $_[0] })
    $files = Xlsx-Names $o6a
    Ok ($r.Code -eq 0 -and (Same-Set $files $expect)) ('front_perf_all.zip -> all 7 workbooks with the start time in the name (' + $files.Count + ')')
    Ok ($files -contains (Report-Name $FRONT 'sf-api' 0 '0f2304907bc3421c9f3caf8fa55ac9a3') -and $files -contains (Report-Name $FRONT 'sf-api' 0 '0f2304907bc3421c9f3caf8fa55ac9a4')) 'two tasks started in the same second get separate workbooks'
    Ok ($r.Out.Contains('front_perf_all.zip > front_logs_sf-api_mid_0f2304907bc3421c9f3caf8fa55ac9a1_perf.zip > front/logs/sf-api/mid/0f2304907bc3421c9f3caf8fa55ac9a1/perf')) 'input shown as outer zip > inner zip > perf/'
    $sixBook = Find-OutputBook $o6a (Report-Name $FRONT 'inter-api' -3600 '2b2304907bc3421c9f3caf8fa55ac9c1')
    $created.Add($sixBook)
    $sum6a = Find-OutputBook $o6a ('perf_summary_' + $FRONT + '_' + $T0.AddSeconds(-2 * $D).ToString('yyyyMMdd_HHmmss', $Inv) + '-' + $T1.AddSeconds(600).ToString('yyyyMMdd_HHmmss', $Inv) + '.xlsx')
    Ok (Test-Path -LiteralPath $sum6a) ('7 task workbooks -> comparison summary ' + [IO.Path]::GetFileName($sum6a) + ' (container + earliest start - latest end)')

    $o6b = Join-Path $work 'out6b'
    $r = Invoke-Report @((Join-Path $day 'front_perf_all.zip'), '-OutputPath', $o6b, '-LatestPerService', '2')
    $expect = @($frontTasks | Where-Object { $_[0] -notmatch 'a1$|a2$' } | ForEach-Object { Report-Name $FRONT $_[1] $_[2] $_[0] })
    $files = Xlsx-Names $o6b
    Ok ($r.Code -eq 0 -and (Same-Set $files $expect)) ('-LatestPerService 2 -> latest 2 of sf-api, both intra-web, the inter-api (' + $files.Count + ')')

    $o6c = Join-Path $work 'out6c'
    $r = Invoke-Report @($day, '-OutputPath', $o6c, '-LatestPerService', '1')
    $files = Xlsx-Names $o6c
    $expect = @((Report-Name $FRONT 'intra-web' 600 '1a2304907bc3421c9f3caf8fa55ac9b2'), (Report-Name $FRONT 'inter-api' -3600 '2b2304907bc3421c9f3caf8fa55ac9c1'),
        (Report-Name $BACK 'sf-api' 0 '3c2304907bc3421c9f3caf8fa55ac9d2'), (Report-Name $BACK 'intra-api' 120 '4d2304907bc3421c9f3caf8fa55ac9e1'))
    $sfFront = @($files | Where-Object { $_ -like ('perf_report_' + $FRONT + '_sf-api*') })
    Ok ($r.Code -eq 0 -and $files.Count -eq 5) ('work-date directory (front + back zips), -LatestPerService 1 -> 5 workbooks (' + $files.Count + ')')
    Ok (@($expect | Where-Object { $files -notcontains $_ }).Count -eq 0) 'latest per container and service (front intra-web / inter-api, back sf-api / intra-api)'
    Ok ($sfFront.Count -eq 1 -and $sfFront[0] -match '_20261024_231145-20261024_231415_0f2304907bc3421c9f3caf8fa55ac9a[34]\.xlsx$') ('front sf-api: one of the two latest (' + ($sfFront -join ', ') + ')')
    $created.Add((Find-OutputBook $o6c (Report-Name $BACK 'intra-api' 120 '4d2304907bc3421c9f3caf8fa55ac9e1')))
    $sum6c = @(Summary-Names $o6c)
    Ok ($sum6c.Count -eq 1 -and $sum6c[0] -eq ('perf_summary_' + $T0.AddSeconds(-3600).ToString('yyyyMMdd_HHmmss', $Inv) + '-' + $T1.AddSeconds(600).ToString('yyyyMMdd_HHmmss', $Inv) + '.xlsx')) ('front + back, -LatestPerService 1 -> one comparison summary without the container in the name (' + ($sum6c -join ', ') + ')')
    if ($sum6c.Count -eq 1) {
        $summaries.Add((Find-OutputBook $o6c $sum6c[0]))
        $c6c = Test-Xlsx (Find-OutputBook $o6c $sum6c[0])
        $tl = Sheet-Xml $c6c $TASKLIST
        Ok ($c6c.Problems.Count -eq 0 -and $c6c.Summary.Contains('-LatestPerService 1') -and ([regex]::Matches($tl, '<hyperlink ')).Count -eq 5) 'the summary covers the 5 task workbooks made with -LatestPerService 1 (and says so)'
    }

    $o6d = Join-Path $work 'out6d'
    $mixed = Join-Path $work 'mixed'
    Copy-Perf (Join-Path $mixed "back\logs\intra-web\mid\$LOGID\perf") 'back' 'intra-web' $LOGID
    Copy-Item -LiteralPath (Join-Path $day 'front_perf_all.zip') -Destination $mixed
    $r = Invoke-Report @($mixed, '-OutputPath', $o6d, '-LatestPerService', '1')
    $files = Xlsx-Names $o6d
    Ok ($r.Code -eq 0 -and $files.Count -eq 4 -and $files -contains ('perf_report_' + $BACK + '_intra-web' + $SVC + '_' + $STAMP + '_' + $LOGID + '.xlsx')) ('directory with a perf/ and a zip -> both are used (' + $files.Count + ')')

    $o6e = Join-Path $work 'out6e'
    $nos = Join-Path $work 'nosched\front\logs\sf-api\mid\T9\perf'
    Copy-Perf $nos 'front' 'sf-api' 'T9'
    Remove-Item -LiteralPath (Join-Path $nos 'cpu_sched.csv')
    $r = Invoke-Report @($nos, '-OutputPath', $o6e)
    Ok ($r.Code -eq 0 -and (Test-Path -LiteralPath (Find-OutputBook $o6e ('perf_report_' + $FRONT + '_sf-api' + $SVC + '_20261024_231140_T9.xlsx')))) 'no cpu_sched.csv -> start time from perf_meta.csv (perf.start_time)'

    $r = Invoke-Report @((Join-Path $day 'front_perf_all.zip'), '-OutputPath', (Join-Path $work 'out6f'), '-LatestPerService', '-1')
    # (Windows PowerShell 5.1 cuts the child's error message into pieces: compare without white space)
    Ok ($r.Code -ne 0 -and ($r.Out -replace '\s', '') -match 'LatestPerService' -and -not (Test-Path -LiteralPath (Join-Path $work 'out6f'))) '-LatestPerService -1 is rejected by the parameter validation'

    Write-Host '== 7. workbook structure'
    foreach ($f in $created) {
        $chk = Test-Xlsx $f
        $want = $(if ($f -eq $sixBook -or $f -like '*out6c*') { $SIX_SHEETS } else { 29 })
        Ok ($chk.Problems.Count -eq 0) ([IO.Path]::GetFileName($f) + ': sheets=' + $chk.Sheets.Count + ' charts=' + $chk.Charts + $(if ($chk.Problems.Count) { ' ' + ($chk.Problems | Select-Object -First 3) -join '; ' } else { '' }))
        Ok ($chk.Sheets.Count -eq $want) ('all ' + $want + ' sheets present')
    }
    $chk = Test-Xlsx $created[0]
    Ok ($chk.Summary.Contains('-XX:ActiveProcessorCount=1')) 'summary shows the ActiveProcessorCount recommendation'

    Write-Host '== 9. detailed analysis on the summary (CPU / heap / DB pool) and the sheet name of cpu_sched.csv'
    Ok ($chk.Sheets -contains $SCHED3 -and $chk.Sheets -notcontains $SCHED4) 'cpu_sched.csv sheet is named (3)CPU-scheduling (was (4))'
    Ok ($chk.Summary.Contains($ANA_CPU) -and $chk.Summary.Contains($ANA_HEAP) -and $chk.Summary.Contains($ANA_DB)) 'summary has the detailed analysis of CPU, heap and DB pool'
    Ok ($chk.Summary.Contains('2.50 vCPU') -and $chk.Summary.Contains('-XX:ActiveProcessorCount=3')) 'CPU: 2.50 vCPU and ActiveProcessorCount=3 (p95 1.41 cores / share 0.5, run queue > CPUs)'
    Ok ($chk.Summary.Contains('-Xms768m -Xmx768m')) 'heap: -Xms768m -Xmx768m (Xmx 512, GC time 4.3%, live data about 178 MB)'
    Ok ($chk.Summary.Contains('xa-data-source=ExampleXADS:write-attribute(name=max-pool-size,value=10)')) 'DB pool: ExampleXADS (max 5, 7178 waits) -> max-pool-size=10 with the jboss-cli command'
    # ($six would be the same variable as $SIX, the file list: PowerShell ignores the case of variable names)
    $sixChk = Test-Xlsx $sixBook
    Ok ($sixChk.Sheets -contains $SCHED3 -and $sixChk.Summary.Contains($NEED) -and $sixChk.Summary.Contains('cpu_env.csv') -and $sixChk.Summary.Contains('jfr_gc.csv')) '6-file perf/: the summary proposes the missing metrics (cpu_env.csv, jfr_gc.csv, ...)'
    Ok ($sixChk.Summary.Contains('-XX:ActiveProcessorCount=1') -and $sixChk.Summary.Contains('collector.log')) '6-file perf/ (no cpu_env.csv): the ActiveProcessorCount judgement comes from collector.log'

    Write-Host '== 10. legend = sheets / files of this workbook only, an overview under every chart, readable Y axes'
    $full = Test-Xlsx $created[0]
    $colA = ColA-Texts $full.Legend
    $miss = @($full.Sheets | Where-Object { $_ -ne $LEGEND -and -not $colA.ContainsKey($_) })
    Ok ($miss.Count -eq 0 -and $full.Legend.Contains('cpu_env.csv') -and $full.Legend.Contains('jfr_gc.csv') -and $full.Legend.Contains('os_top_summary.csv')) ('full perf/: the legend lists every sheet with its files' + $(if ($miss.Count) { ' (missing: ' + ($miss -join ', ') + ')' } else { '' }))
    $colA6 = ColA-Texts $sixChk.Legend
    $extra6 = @($ABSENT | Where-Object { $colA6.ContainsKey($_) }); $miss6 = @($sixChk.Sheets | Where-Object { $_ -ne $LEGEND -and -not $colA6.ContainsKey($_) })
    $noFile = @('cpu_env.csv', 'cli_undertow.csv', 'os_top_', 'jfr_', 'jvm_codecache.csv') | Where-Object { $sixChk.Legend.Contains($_) }
    Ok ($extra6.Count -eq 0 -and $miss6.Count -eq 0 -and @($noFile).Count -eq 0) ('6-file perf/: the legend lists only the sheets made and the files used' + $(if ($extra6.Count + $miss6.Count + @($noFile).Count) { ' (extra: ' + (@($extra6) + @($noFile) -join ', ') + ' / missing: ' + ($miss6 -join ', ') + ')' } else { '' }))
    foreach ($bk in @(@('full', $full), @('6-file', $sixChk))) {
        $nG = [regex]::Matches($bk[1].ChartSheet, '<t xml:space="preserve">' + $GAIKYO).Count
        Ok ($nG -eq $bk[1].Charts -and $bk[1].Charts -gt 0) ($bk[0] + ' perf/: an overview under every chart (' + $nG + ' / ' + $bk[1].Charts + ')')
    }
    $shareChart = @($sixChk.ChartXml | Where-Object { $_.Contains('<c:v>' + $SHARE + '</c:v>') -and $_.Contains('<c:v>' + $JBTOTAL + '</c:v>') })
    $cpuCount = @($sixChk.ChartXml | Where-Object { $_.Contains('<c:v>' + $JVMCPU + '</c:v>') -and $_.Contains('<c:v>' + $OSCPU + '</c:v>') })
    Ok ($shareChart.Count -eq 1 -and $cpuCount.Count -eq 1) '6-file perf/ (no cpu_env.csv): share line from perf_meta.csv in the CPU chart, the JVM CPU count next to the OS CPU count'
    # low load like the user's data: JBoss under 0.1 core, the share unknown (no container cpu, no RESULT line)
    $lowDir = Join-Path $work 'low\front\logs\sf-api\mid\LOW1\perf'
    Copy-Perf $lowDir 'front' 'sf-api' 'LOW1'
    foreach ($f in (Get-ChildItem -LiteralPath $lowDir)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $p = Join-Path $lowDir 'cpu_sched.csv'; $lines = [IO.File]::ReadAllLines($p, $Utf8NoBom); $hd = $lines[0].Split(',')
    $ci = @(foreach ($c in @('jboss_cpu_cores', 'gc_cpu_cores', 'jit_cpu_cores', 'app_cpu_cores')) { [Array]::IndexOf($hd, $c) })
    for ($i = 1; $i -lt $lines.Length; $i++) { $fs = $lines[$i].Split(','); foreach ($j in $ci) { if ($j -ge 0 -and $j -lt $fs.Length -and $fs[$j] -ne '') { $fs[$j] = ([double]::Parse($fs[$j], $Inv) * 0.06).ToString('0.000', $Inv) } }; $lines[$i] = $fs -join ',' }
    [IO.File]::WriteAllText($p, (($lines -join "`n") + "`n"), $Utf8NoBom)
    $p = Join-Path $lowDir 'perf_meta.csv'; [IO.File]::WriteAllText($p, [regex]::Replace([IO.File]::ReadAllText($p, $Utf8NoBom), '(?m)^ecs,container\.Limits\.CPU,.*\n', ''), $Utf8NoBom)
    $p = Join-Path $lowDir 'collector.log'; [IO.File]::WriteAllText($p, ((@([IO.File]::ReadAllLines($p, $Utf8NoBom) | Where-Object { $_ -notmatch 'RESULT' }) -join "`n") + "`n"), $Utf8NoBom)
    $oLow = Join-Path $work 'outlow'
    $r = Invoke-Report @($lowDir, '-OutputPath', $oLow)
    $lowBook = @(Get-ChildItem -LiteralPath $oLow -Recurse -File -Filter 'perf_report_*.xlsx' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    Ok ($r.Code -eq 0 -and $lowBook.Count -eq 1) 'low load perf/: report created'
    if ($lowBook.Count -eq 1) {
        $created.Add($lowBook[0])
        $low = Test-Xlsx $lowBook[0]
        $lc = @($low.ChartXml | Where-Object { $_.Contains('<c:v>' + $JBTOTAL + '</c:v>') })
        $ax = $(if ($lc.Count -eq 1) { ($lc[0] -split '<c:valAx>')[2] } else { '' })
        Ok ($low.Problems.Count -eq 0 -and $ax -match '<c:majorUnit val="0\.02"\s*/>' -and $ax.Contains('formatCode="#,##0.00"') -and $ax -match '<c:max val="0\.1"\s*/>' -and -not $lc[0].Contains('<c:v>' + $SHARE + '</c:v>')) 'low load (JBoss < 0.1 core, share unknown): the CPU axis is 0.00 / 0.02 / ... / 0.10 (was 0.0 0.0 0.0 0.1 0.1)'
    }
    $axBad = @(); foreach ($f in $created) { $axBad += @(Axis-Problems (Test-Xlsx $f).ChartXml) }
    Ok ($axBad.Count -eq 0) ('Y axis labels are all different in every chart of ' + $created.Count + ' workbooks' + $(if ($axBad.Count) { ': ' + (($axBad | Select-Object -First 3) -join '; ') } else { '' }))

    Write-Host '== 11. commands for the missing metrics, collector.log in another format, perf_meta.csv without the expected data'
    # columns of the section: A = analysis, B = item to add, C = priority, D = reason / how to get it
    $needCells = Sec-Cells $sixChk.Summary $NEED
    $needHead = $(if ($needCells.Count -gt 0) { $needCells[0] } else { @{} })
    $needRows = @($needCells | Select-Object -Skip 1)
    $noCmd = @($needRows | Where-Object { -not ([string]$_['D']).Contains($CMDHEAD) })
    Ok ($needRows.Count -ge 3 -and $noCmd.Count -eq 0) ('6-file perf/: every row of the missing metrics (' + $needRows.Count + ' rows) has the commands to get it' + $(if ($noCmd.Count) { ' (without: ' + (($noCmd | ForEach-Object { $_['B'] }) -join ', ') + ')' } else { '' }))
    # priority: high / middle / low on every row, sorted high to low within each analysis (column A)
    $badPri = @($needRows | Where-Object { $PRI -notcontains [string]$_['C'] })
    $unsorted = @(); $prevA = ''; $prevP = -1
    foreach ($h in $needRows) {
        $pi = [Array]::IndexOf($PRI, [string]$h['C'])
        if ([string]$h['A'] -eq $prevA -and $pi -lt $prevP) { $unsorted += [string]$h['B'] }
        $prevA = [string]$h['A']; $prevP = $pi
    }
    $priSeen = @($PRI | Where-Object { $p = $_; @($needRows | Where-Object { [string]$_['C'] -eq $p }).Count -gt 0 })
    Ok ([string]$needHead['C'] -eq $PRIHEAD -and $badPri.Count -eq 0 -and $unsorted.Count -eq 0 -and $priSeen.Count -eq 3) ('6-file perf/: every row has a priority (high / middle / low: ' + $priSeen.Count + ' of 3 used), high to low within each analysis' + $(if ($badPri.Count + $unsorted.Count) { ' (no priority: ' + $badPri.Count + ', out of order: ' + ($unsorted -join ', ') + ')' } else { '' }))
    # the section names a collection group (1) - (4) only when the workbook has a sheet of that group
    $envRow = @($needRows | Where-Object { ([string]$_['B']).StartsWith('cpu_env.csv') })
    $mkBad = @(Need-MarkProblems $sixChk)
    Ok ($envRow.Count -eq 1 -and @($sixChk.Sheets | Where-Object { $_.StartsWith($MARKS[3]) }).Count -eq 0 -and $mkBad.Count -eq 0) ('6-file perf/ (no (4) sheet): cpu_env.csv is proposed without naming the group (4)' + $(if ($mkBad.Count) { ' (' + (($mkBad | Select-Object -First 3) -join '; ') + ')' } else { '' }))
    Ok (@($needRows | Where-Object { ([string]$_['B']).Contains($MARKS[2]) }).Count -gt 0 -and @(Need-MarkProblems $full).Count -eq 0) '6-file perf/: the groups with a sheet in the workbook ((3) of os_jboss_threads.csv ...) are still named; full perf/: no group without a sheet'
    # jboss-cli files only: the workbook has (1) sheets only, so (2) (3) (4) are not named
    $cliDir = Join-Path $work 'cli\front\logs\sf-api\mid\CLI1\perf'
    Copy-Perf $cliDir 'front' 'sf-api' 'CLI1'
    foreach ($f in (Get-ChildItem -LiteralPath $cliDir)) { if (@('perf_meta.csv', 'cli_jvm.csv', 'cli_datasource.csv') -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $oCli = Join-Path $work 'outcli'
    $r = Invoke-Report @($cliDir, '-OutputPath', $oCli)
    $cliBook = @(Get-ChildItem -LiteralPath $oCli -Recurse -File -Filter 'perf_report_*.xlsx' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    Ok ($r.Code -eq 0 -and $cliBook.Count -eq 1) 'perf/ with jboss-cli files only: report created'
    if ($cliBook.Count -eq 1) {
        $created.Add($cliBook[0])
        $cl = Test-Xlsx $cliBook[0]
        $clCells = Sec-Cells $cl.Summary $NEED
        $clRows = @($clCells | Select-Object -Skip 1)
        $clItems = @($clRows | ForEach-Object { [string]$_['B'] })
        $mkBad = @(Need-MarkProblems $cl)
        Ok ($cl.Problems.Count -eq 0 -and $mkBad.Count -eq 0 -and @($clItems | Where-Object { $_.StartsWith('cpu_sched.csv') }).Count -eq 1 -and @($clItems | Where-Object { $_.StartsWith('jfr_gc.csv') }).Count -eq 1 -and @($clItems | Where-Object { $_.Contains($MARKS[0]) }).Count -gt 0) ('jboss-cli files only ((1) sheets only): cpu_sched.csv, jfr_gc.csv ... are proposed without (2) (3) (4), (1) is still named' + $(if ($mkBad.Count) { ' (' + (($mkBad | Select-Object -First 3) -join '; ') + ')' } else { '' }))
    }
    Ok ($sixChk.Summary.Contains('perf-metrics.sh cpu-check') -and $sixChk.Summary.Contains('VM.flags -all') -and $sixChk.Summary.Contains('aws ecs execute-command --cluster')) '6-file perf/: the commands (perf-metrics.sh cpu-check, jcmd VM.flags, ECS Exec) are on the summary'
    foreach ($bk in @(@('full', $full), @('6-file', $sixChk))) {
        $lx = Sheet-Xml $bk[1] $LOGSHEET
        Ok ($lx.Contains('>' + $TIMECOL + '<') -and @($bk[1].Hidden).Count -eq 0 -and (ColA-Texts $bk[1].Legend).ContainsKey($METASHEET) -and $bk[1].Summary.Contains($METAREF)) ($bk[0] + ' perf/: collector log with the time / collector / level columns, the collection info sheet shown and in the legend')
    }
    # collector.log written in another format (ISO 8601 time, no [perf-metrics] tag): the time / collector / level columns
    # stay empty; perf_meta.csv without the category,key,value rows the collection info sheet expects
    $fmtDir = Join-Path $work 'fmt\front\logs\sf-api\mid\FMT1\perf'
    Copy-Perf $fmtDir 'front' 'sf-api' 'FMT1'
    foreach ($f in (Get-ChildItem -LiteralPath $fmtDir)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $p = Join-Path $fmtDir 'collector.log'
    $lines = @([IO.File]::ReadAllLines($p, $Utf8NoBom) | ForEach-Object { [regex]::Replace($_, '^(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2}:\d{2}) \[perf-metrics\] ', '$1T$2+09:00 ') })
    [IO.File]::WriteAllText($p, (($lines -join "`n") + "`n"), $Utf8NoBom)
    [IO.File]::WriteAllText((Join-Path $fmtDir 'perf_meta.csv'), "key,value`nstart,2026-10-24 23:11:40`n", $Utf8NoBom)
    $oFmt = Join-Path $work 'outfmt'
    $r = Invoke-Report @($fmtDir, '-OutputPath', $oFmt)
    $fmtBook = @(Get-ChildItem -LiteralPath $oFmt -Recurse -File -Filter 'perf_report_*.xlsx' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    Ok ($r.Code -eq 0 -and $fmtBook.Count -eq 1) 'collector.log in another format, perf_meta.csv without the expected data: report created'
    if ($fmtBook.Count -eq 1) {
        $created.Add($fmtBook[0])
        $fm = Test-Xlsx $fmtBook[0]
        $lx = Sheet-Xml $fm $LOGSHEET
        Ok ($fm.Problems.Count -eq 0 -and $lx.Contains('>' + $MSGCOL + '<') -and -not $lx.Contains($TIMECOL) -and -not ($lx -match '<c r="[B-Z]\d+"')) 'collector log: only the content column when the time / collector / level columns are all empty'
        Ok ($fm.Sheets.Count -eq $SIX_SHEETS -and @($fm.Hidden).Count -eq 1 -and @($fm.Hidden)[0] -eq $METASHEET) 'collection info sheet is hidden (state="hidden") when perf_meta.csv has none of the expected data'
        Ok (-not (ColA-Texts $fm.Legend).ContainsKey($METASHEET) -and -not $fm.Legend.Contains('perf_meta.csv')) 'legend: no row for the collection info sheet, perf_meta.csv not counted as a used file'
        Ok (-not $fm.Summary.Contains($METAREF) -and -not $fm.Summary.Contains('jboss-cli  /')) 'summary: the collection info excerpt does not point to the hidden sheet and has no empty fragments'
        $mkBad = @(Need-MarkProblems $fm)
        Ok ($mkBad.Count -eq 0 -and $fm.Summary.Contains($NEED)) ('collector.log in another format: the missing metrics name no group without a sheet' + $(if ($mkBad.Count) { ' (' + (($mkBad | Select-Object -First 3) -join '; ') + ')' } else { '' }))
    }

    Write-Host '== 12. comparison summary (separate workbook): tasks within a service, services by average / median'
    if (Test-Path -LiteralPath $sum6a) {
        $summaries.Add($sum6a)
        $cs6 = Test-Xlsx $sum6a
        $want6 = @($SUMMARY, $GRAPH, ($SVCCMP + $FRONTJ + $RP), ($TCMP + $FRONTJ + $DOT + 'intra-web' + $RP), ($TCMP + $FRONTJ + $DOT + 'inter-api' + $RP), ($TCMP + $FRONTJ + $DOT + 'sf-api' + $RP), $TASKLIST, $FINDLIST, $LEGEND)
        Ok ($cs6.Problems.Count -eq 0 -and ($cs6.Sheets -join '|') -eq ($want6 -join '|') -and $cs6.Charts -gt 0) ('sheets: summary, charts (' + $cs6.Charts + '), services (front), tasks of intra-web / inter-api / sf-api, task list, findings, legend' + $(if ($cs6.Problems.Count) { ' ' + (($cs6.Problems | Select-Object -First 3) -join '; ') } else { '' }))
        # services (columns: A-C, average D-F, median G-I, relative average J-L, relative median M-O; intra-web, inter-api, sf-api)
        $sx = Sheet-Xml $cs6 ($SVCCMP + $FRONTJ + $RP); $r = Row-With $sx 'B' $CPUAVG
        $ra = Cell-Num $sx ('L' + $r); $rm = Cell-Num $sx ('O' + $r); $rw = Cell-Num $sx ('J' + $r)
        Ok ($r -gt 0 -and $null -ne $ra -and [Math]::Abs($ra - 1.25 / (3.25 / 3)) -lt 0.002 -and $rm -eq 1 -and [Math]::Abs($rw - 1 / (3.25 / 3)) -lt 0.002) ('services, JBoss CPU (average): sf-api relative average ' + $ra + ' (= 1.25 / 1.083), relative median ' + $rm + ' (one task at x2 does not move the median), intra-web ' + $rw)
        Ok ($sx.Contains('<conditionalFormatting sqref="J' + $r + ':O' + $r + '">') -and $sx.Contains('ROUND(J' + $r + ',2)&gt;=1.2')) 'services: the relative values are shaded (rule on the displayed value)'
        # tasks of sf-api (columns: D-G = a1 a2 a3 a4, then average / median / min / max / CV)
        $tx6 = Sheet-Xml $cs6 ($TCMP + $FRONTJ + $DOT + 'sf-api' + $RP); $r = Row-With $tx6 'B' $CPUAVG
        $v1 = Cell-Num $tx6 ('D' + $r); $v3 = Cell-Num $tx6 ('F' + $r); $md = Cell-Num $tx6 ('I' + $r); $cv = Cell-Num $tx6 ('L' + $r)
        Ok ($r -gt 0 -and $null -ne $v1 -and [Math]::Abs($v3 / $v1 - 2) -lt 0.01 -and [Math]::Abs($md - $v1) -lt 0.001 -and [Math]::Abs($cv - 0.4) -lt 0.001 -and $tx6.Contains('<conditionalFormatting sqref="D' + $r + ':G' + $r + '">')) ('tasks of sf-api: a3 = 2 x a1 (' + $v3 + ' / ' + $v1 + '), median = a1, CV 40%, deviation from the median shaded')
        Ok ($tx6.Contains('>a55ac9a3<') -or $tx6.Contains("`na55ac9a3<")) 'task headers use the short id (last 8 characters when the first 8 are the same)'
        Ok ($cs6.Summary.Contains('a55ac9a3') -and $cs6.Summary.Contains('0.4')) 'summary: a3 is listed among the tasks far from the service median'
        # task list: links to the 7 task workbooks (relative to the comparison workbook)
        $ti = [Array]::IndexOf($cs6.Sheets, $TASKLIST) + 1
        $rels = $cs6.Docs['xl/worksheets/_rels/sheet' + $ti + '.xml.rels']
        $targets = @(); if ($null -ne $rels) { $targets = @($rels.DocumentElement.ChildNodes | ForEach-Object { $_.GetAttribute('Target') }) }
        $expect = @($frontTasks | ForEach-Object { Report-Name $FRONT $_[1] $_[2] $_[0] })
        $linkedBooks = @($targets | ForEach-Object { (Get-Item -LiteralPath (Join-Path (Split-Path -Parent $sum6a) $_)).Name })
        Ok ($targets.Count -eq 7 -and (Same-Set $linkedBooks $expect)) ('task list: hyperlinks to the 7 task workbooks (' + $targets.Count + ')')
        $axBad = @(Axis-Problems $cs6.ChartXml)
        Ok ($axBad.Count -eq 0 -and @($cs6.ChartXml | Where-Object { $_.Contains('<c:barChart>') }).Count -eq $cs6.Charts) ('bar charts with readable Y axes (' + $cs6.Charts + ')' + $(if ($axBad.Count) { ': ' + (($axBad | Select-Object -First 3) -join '; ') } else { '' }))
        $nG = [regex]::Matches($cs6.ChartSheet, '<t xml:space="preserve">' + $GAIKYO).Count
        Ok ($nG -eq $cs6.Charts) ('an overview under every chart (' + $nG + ' / ' + $cs6.Charts + ')')
        # ECS service cross-cutting evaluation sections on the comparison summary sheet
        $CROSS = 'ECS ' + (U 0x30B5, 0x30FC, 0x30D3, 0x30B9, 0x6A2A, 0x65AD, 0x8A55, 0x4FA1)
        $COL_EVAL = U 0x8A55, 0x4FA1; $COL_PROB = U 0x554F, 0x984C, 0x70B9; $COL_IMP = U 0x6539, 0x5584, 0x63D0, 0x6848
        $ROW_HEAP = 'JVM ' + (U 0x30D2, 0x30FC, 0x30D7); $ROW_DB = 'DB ' + (U 0x63A5, 0x7D9A, 0x30D7, 0x30FC, 0x30EB)
        $sfSec = Sec-Cells $cs6.Summary ($CROSS + (U 0xFF1A) + 'sf-api')
        $iwSec = Sec-Cells $cs6.Summary ($CROSS + (U 0xFF1A) + 'intra-web')
        $iaSec = Sec-Cells $cs6.Summary ($CROSS + (U 0xFF1A) + 'inter-api')
        Ok ($sfSec.Count -eq 4 -and $iwSec.Count -eq 4 -and $iaSec.Count -eq 4) ('comparison summary has ECS service cross-cutting evaluation sections for all 3 services (rows: sf-api=' + $sfSec.Count + ', intra-web=' + $iwSec.Count + ', inter-api=' + $iaSec.Count + ')')
        if ($sfSec.Count -eq 4) {
            $hd = $sfSec[0]
            Ok ([string]$hd['C'] -eq $COL_EVAL -and [string]$hd['D'] -eq $COL_PROB -and [string]$hd['G'] -eq $COL_IMP) 'cross-cutting table has evaluation, problems, and improvement columns'
            Ok ([string]$sfSec[1]['A'] -eq $ROW_HEAP -and [string]$sfSec[2]['A'] -eq $ROW_DB -and [string]$sfSec[3]['A'] -eq 'CPU') 'cross-cutting table covers JVM heap, DB connection pool, and CPU in order'
            Ok (([string]$sfSec[1]['G']).Contains('-Xms768m -Xmx768m')) 'sf-api JVM heap cross-cutting improvement proposes -Xms768m -Xmx768m'
            Ok (([string]$sfSec[2]['B']).Contains('ExampleXADS') -and ([string]$sfSec[2]['G']).Contains('max-pool-size,value=10') -and ([string]$sfSec[2]['B']).Contains((U 0x6700, 0x5927, 0x63A5, 0x7D9A, 0x6570, 0x306E, 0x5408, 0x8A08))) 'sf-api DB pool cross-cutting result summarizes ExampleXADS, service total max connections, and jboss-cli recommendation'
            Ok (([string]$sfSec[3]['D']).Contains('a55ac9a3') -and ([string]$sfSec[3]['G']).Contains('2.50 vCPU') -and ([string]$sfSec[3]['G']).Contains('5.00 vCPU') -and ([string]$sfSec[3]['G']).Contains('ActiveProcessorCount')) 'sf-api CPU cross-cutting analysis flags outlier a55ac9a3 and gives both median/peak core and ActiveProcessorCount proposals'
        }
    }

    Write-Host '== 13. item guide (separate workbook): only the sheets / columns / charts / sections of the workbooks made'
    $guides = New-Object System.Collections.Generic.List[string]
    $wantGuide = @($GD_COVER, $GD_SHEETS, $GD_SUM, $GD_CHART, $GD_DATA, $GD_AUX, $GD_JUDGE, $GD_GLOS)
    # one full perf/ (29 sheets, 1.)
    $g1 = Join-Path $o1 ('perf_item_guide_' + $FRONT + '_' + $STAMP + '.xlsx')
    Ok ((Guide-Names $o1).Count -eq 1 -and (Test-Path -LiteralPath $g1)) ('one task workbook -> item guide ' + [IO.Path]::GetFileName($g1))
    if (Test-Path -LiteralPath $g1) {
        $guides.Add($g1)
        $gc = Test-Xlsx $g1
        Ok ($gc.Problems.Count -eq 0 -and ($gc.Sheets -join '|') -eq ($wantGuide -join '|')) ('sheets: cover, sheet list, items of the summary / charts / data sheets / section sheets, criteria, glossary (no comparison summary items for one workbook)' + $(if ($gc.Problems.Count) { ' ' + (($gc.Problems | Select-Object -First 3) -join '; ') } else { '' }))
        $allXml = (@($gc.Docs.Keys | Where-Object { $_ -like 'xl/worksheets/sheet*.xml' } | ForEach-Object { $gc.Docs[$_].OuterXml }) -join '')
        Ok (-not $allXml.Contains($GD_NODESC) -and -not $out1Text.Contains($GD_MISSMSG)) 'full perf/: every sheet / column / chart / section has an explanation'
        $st = $gc.Docs['xl/styles.xml'].OuterXml
        $fonts = @([regex]::Matches($st, '<name val="([^"]+)"') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
        Ok (($fonts -join '|') -eq 'Meiryo UI' -and $st.Contains('FF333333') -and $st.Contains('FF1A2B4C') -and $st.Contains('FF800020')) 'style: Meiryo UI only, text #333333, accent #1A2B4C, warnings #800020'
        # the sheet list = the sheets of the workbook in order (column C after the header)
        $sl = @(Col-Texts (Sheet-Xml $gc $GD_SHEETS) 'C' | Select-Object -Skip 1)
        Ok (($sl -join '|') -eq ($full.Sheets -join '|')) ('sheet list = the ' + $full.Sheets.Count + ' sheets of the workbook (' + $sl.Count + ')')
        # one row per column of the data sheets ((1) - (3) tables and the collector log; row 6 = the source column names)
        $dataSheets = @($full.Sheets | Where-Object { ($_.Length -gt 0 -and [int]$_[0] -ge 0x2460 -and [int]$_[0] -le 0x2462 -and $_ -ne $GD_JFRTOP -and $_ -ne $GD_JFRREC) -or $_ -eq $LOGSHEET })
        $nCol = 0; foreach ($s in $dataSheets) { $nCol += [regex]::Matches((Sheet-Xml $full $s), '<c r="[A-Z]+6"[^>]*t="inlineStr"').Count }
        $nRow = @(Col-Texts (Sheet-Xml $gc $GD_DATA) 'A' | Where-Object { $dataSheets -contains $_ }).Count
        Ok ($nCol -gt 300 -and $nRow -eq $nCol) ('data sheet items: one row per column of the ' + $dataSheets.Count + ' data sheets (' + $nRow + ' / ' + $nCol + ')')
        $gx = Sheet-Xml $gc $GD_CHART
        $titles = @($full.ChartXml | ForEach-Object { [regex]::Match($_, '<a:t>([^<]*)</a:t>').Groups[1].Value } | Select-Object -Unique)
        $noT = @($titles | Where-Object { -not $gx.Contains($_) })
        Ok ($titles.Count -gt 30 -and $noT.Count -eq 0) ('chart items: all ' + $titles.Count + ' chart titles of the workbook' + $(if ($noT.Count) { ' (missing: ' + (($noT | Select-Object -First 3) -join ', ') + ')' } else { '' }))
        $ax = Sheet-Xml $gc $GD_AUX
        Ok ($ax.Contains('>' + $GD_JFRTOP + '<') -and $ax.Contains('>' + $GD_CPUJ + '<') -and $ax.Contains('>perf.version<') -and $ax.Contains('>' + (U 0x5224, 0x5B9A) + ' / result<')) 'section sheet items: (2)JFR top, (4)CPU judgement, the perf_meta.csv keys and the cpu_env.csv values'
    }
    # 7 six-file workbooks with a comparison summary (6.)
    $g6 = Join-Path $o6a ('perf_item_guide_' + $FRONT + '_' + $T0.AddSeconds(-2 * $D).ToString('yyyyMMdd_HHmmss', $Inv) + '-' + $T1.AddSeconds(600).ToString('yyyyMMdd_HHmmss', $Inv) + '.xlsx')
    Ok ((Guide-Names $o6a).Count -eq 1 -and (Test-Path -LiteralPath $g6)) ('7 task workbooks -> one item guide ' + [IO.Path]::GetFileName($g6) + ' (named like the comparison summary)')
    if (Test-Path -LiteralPath $g6) {
        $guides.Add($g6)
        $gc6 = Test-Xlsx $g6
        $want6g = @($GD_COVER, $GD_SHEETS, $GD_SUM, $GD_CHART, $GD_DATA, $GD_AUX, $GD_CMP, $GD_JUDGE, $GD_GLOS)
        Ok ($gc6.Problems.Count -eq 0 -and ($gc6.Sheets -join '|') -eq ($want6g -join '|')) ('with a comparison summary: its items are added (' + ($gc6.Sheets -join ', ') + ')')
        $sl6 = @(Col-Texts (Sheet-Xml $gc6 $GD_SHEETS) 'C' | Select-Object -Skip 1)
        Ok (($sl6 -join '|') -eq ($sixChk.Sheets -join '|')) ('6-file perf/: sheet list = the ' + $sixChk.Sheets.Count + ' sheets of the workbooks (' + $sl6.Count + ')')
        $gd6 = Sheet-Xml $gc6 $GD_DATA
        Ok (-not $gd6.Contains('>' + $ABSENT[0] + '<') -and $gd6.Contains('>7 / 7<') -and -not $gd6.Contains($GD_NODESC)) '6-file perf/: no rows for sheets that were not made ((1)HTTP), the book column shows 7 / 7'
        # the recommended additional metrics of the 6-file perf/ (11.) have the priority column: it is explained too
        Ok ((Sheet-Xml $gc6 $GD_SUM).Contains('>' + $PRIHEAD + '<') -and -not $out6aText.Contains($GD_MISSMSG)) '6-file perf/: the priority column of the recommended additional metrics is explained, no item without an explanation'
    }
    # -NoItemGuide
    $oNoGuide = Join-Path $work 'out13'
    $r = Invoke-Report @($fixture, '-OutputPath', $oNoGuide, '-NoItemGuide')
    Ok ($r.Code -eq 0 -and (Xlsx-Names $oNoGuide).Count -eq 1 -and (Guide-Names $oNoGuide).Count -eq 0) '-NoItemGuide: the task workbook only'

    Write-Host '== 14. -NoRecommendedMetrics, -Service'
    $noDir = Join-Path $work 'norec\front\logs\sf-api\mid\NOREC1\perf'
    Copy-Perf $noDir 'front' 'sf-api' 'NOREC1'
    foreach ($f in (Get-ChildItem -LiteralPath $noDir)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $oNo = Join-Path $work 'outnorec'
    $r = Invoke-Report @($noDir, '-OutputPath', $oNo, '-NoRecommendedMetrics')
    # (the item guide is made in the same folder: count the task workbooks only)
    $noBook = @(Get-ChildItem -LiteralPath $oNo -Recurse -File -Filter 'perf_report_*.xlsx' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    Ok ($r.Code -eq 0 -and $noBook.Count -eq 1) '-NoRecommendedMetrics: report created'
    if ($noBook.Count -eq 1) {
        $created.Add($noBook[0])
        $nr = Test-Xlsx $noBook[0]
        Ok ($nr.Problems.Count -eq 0 -and $nr.Sheets.Count -eq $SIX_SHEETS -and -not $nr.Summary.Contains($NEED) -and -not $nr.Legend.Contains($NEED)) '-NoRecommendedMetrics: no recommended additional metrics on the summary, none in the legend, nothing points to the section'
        Ok ($nr.Summary.Contains($ANA_CPU) -and $nr.Summary.Contains($ANA_HEAP) -and $nr.Summary.Contains($ANA_DB) -and $nr.Summary.Contains('2.50 vCPU')) '-NoRecommendedMetrics: the detailed analysis is unchanged'
        Ok ($sixChk.Summary.Contains($NEED) -and $sixChk.Legend.Contains($NEED)) 'without the switch: the section is on the summary and in the legend (default)'
    }
    # the item guide does not point to the section either (only its cover says that the section is not output)
    $noGuide = @(Guide-Names $oNo)
    if ($noGuide.Count -eq 1) {
        $guides.Add((Join-Path $oNo $noGuide[0]))
        $gn = Test-Xlsx (Join-Path $oNo $noGuide[0])
        $gnRef = @($gn.Sheets | Where-Object { $_ -ne $GD_COVER -and (Sheet-Xml $gn $_).Contains($NEED) })
        Ok ($gn.Problems.Count -eq 0 -and $gnRef.Count -eq 0 -and (Sheet-Xml $gn $GD_COVER).Contains('-NoRecommendedMetrics') -and -not $r.Out.Contains($GD_MISSMSG)) ('-NoRecommendedMetrics: the item guide does not point to the section, its cover shows the switch' + $(if ($gnRef.Count) { ' (in: ' + ($gnRef -join ', ') + ')' } else { '' }))
    } else { Ok $false ('-NoRecommendedMetrics: one item guide (' + $noGuide.Count + ')') }
    # -Service: front sf-api x 4, intra-web x 2, inter-api x 1; back sf-api x 2, intra-api x 1 (the work-date directory of 6.)
    $oSv = Join-Path $work 'outsvc'
    $r = Invoke-Report @($day, '-OutputPath', $oSv, '-Service', 'sf_api,INTRA-API', '-LatestPerService', '1')
    $files = Xlsx-Names $oSv
    $svOther = @($files | Where-Object { $_ -match '_intra-web|_inter-api' })
    Ok ($r.Code -eq 0 -and $files.Count -eq 3 -and $svOther.Count -eq 0) ('-Service sf_api,INTRA-API -LatestPerService 1 -> front sf-api, back sf-api, back intra-api only (' + ($files -join ', ') + ')')
    Ok (@($files | Where-Object { $_ -like ('perf_report_' + $FRONT + '_sf-api*') }).Count -eq 1 -and $files -contains (Report-Name $BACK 'sf-api' 0 '3c2304907bc3421c9f3caf8fa55ac9d2') -and $files -contains (Report-Name $BACK 'intra-api' 120 '4d2304907bc3421c9f3caf8fa55ac9e1')) '-Service: name variants (sf_api, INTRA-API) are accepted, the latest task of each service is made'
    $svSum = @(Summary-Names $oSv)
    Ok ($svSum.Count -eq 1 -and $r.Out.Contains('-Service sf-api,intra-api')) ('-Service: one comparison summary of the 3 tasks (' + ($svSum -join ', ') + '), the services are shown in the output')
    if ($svSum.Count -eq 1) {
        $summaries.Add((Find-OutputBook $oSv $svSum[0]))
        $sv = Test-Xlsx (Find-OutputBook $oSv $svSum[0])
        Ok ($sv.Problems.Count -eq 0 -and $sv.Summary.Contains('-Service sf-api,intra-api') -and @($sv.Sheets | Where-Object { $_ -match 'intra-web|inter-api' }).Count -eq 0 -and @($sv.Sheets | Where-Object { $_ -match 'sf-api' }).Count -eq 2) '-Service: the comparison summary has the given services only and shows -Service on its summary'
    }
    $svGuide = @(Guide-Names $oSv)
    $svCover = $(if ($svGuide.Count -eq 1) { Sheet-Xml (Test-Xlsx (Join-Path $oSv $svGuide[0])) $GD_COVER } else { '' })
    Ok ($svGuide.Count -eq 1 -and $svCover.Contains('-Service sf-api,intra-api') -and -not $svCover.Contains('intra-web') -and -not $svCover.Contains('inter-api')) ('-Service: one item guide of the 3 tasks, its cover shows -Service (' + ($svGuide -join ', ') + ')')
    $oSv2 = Join-Path $work 'outsvc2'
    $r = Invoke-Report @($day, '-OutputPath', $oSv2, '-Service', 'sf-app')
    Ok ($r.Code -ne 0 -and $r.Out.Contains('intra-web / intra-api / inter-api / sf-api') -and -not (Test-Path -LiteralPath $oSv2)) '-Service with an unknown name: error with the names that can be given, nothing made'
    $r = Invoke-Report @((Join-Path $day 'back_perf_all.zip'), '-OutputPath', $oSv2, '-Service', 'intra-web')
    Ok ($r.Code -ne 0 -and $r.Out.Contains('sf-api') -and -not (Test-Path -LiteralPath $oSv2)) '-Service with no perf/ of the service (back has no intra-web): error with the services found, nothing made'

    Write-Host '== 15. tiny positive metric values (no drawing1.xml repair) & -ChartTimeUnit 1h wide chart sheet layout'
    $extraExcelCharts = New-Object System.Collections.Generic.List[string]
    $tinySrc = Join-Path $work 'tiny_src'
    foreach ($tp in @(
        @('front', 'intra-web', 'TINY1'),
        @('front', 'sf-api', 'TINY2'),
        @('back', 'intra-api', 'TINY3'),
        @('back', 'sf-api', 'TINY4')
    )) {
        $td = Join-Path $tinySrc ($tp[0] + '\logs\' + $tp[1] + '\mid\' + $tp[2] + '\perf')
        Copy-Perf $td $tp[0] $tp[1] $tp[2]
        foreach ($f in (Get-ChildItem -LiteralPath $td)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
        # Tiny GC time -> gcr ~ 6.7e-7 (previously caused Get-YAxis majorUnit=0 / max=NaN -> Excel drawing1.xml repair)
        $jp = Join-Path $td 'jvm_jstat_gc.csv'
        $jl = [IO.File]::ReadAllLines($jp, $Utf8NoBom); $jh = $jl[0].Split(',')
        $cY = [Array]::IndexOf($jh, 'YGCT'); $cF = [Array]::IndexOf($jh, 'FGCT'); $cG = [Array]::IndexOf($jh, 'GCT')
        for ($i = 1; $i -lt $jl.Length; $i++) {
            $fs = $jl[$i].Split(',')
            if ($cY -ge 0 -and $cY -lt $fs.Length) { $fs[$cY] = $(if ($i -eq 1) { '0.000' } else { '0.0001' }) }
            if ($cF -ge 0 -and $cF -lt $fs.Length) { $fs[$cF] = '0.000' }
            if ($cG -ge 0 -and $cG -lt $fs.Length) { $fs[$cG] = $(if ($i -eq 1) { '0.000' } else { '0.0001' }) }
            $jl[$i] = $fs -join ','
        }
        [IO.File]::WriteAllText($jp, (($jl -join "`n") + "`n"), $Utf8NoBom)
        # Tiny CPU value (0.000004 cores) -> exercises scatter-chart Get-YAxis too
        $cp = Join-Path $td 'cpu_sched.csv'
        $cl = [IO.File]::ReadAllLines($cp, $Utf8NoBom); $ch = $cl[0].Split(',')
        $cJ = [Array]::IndexOf($ch, 'jboss_cpu_cores')
        for ($i = 1; $i -lt $cl.Length; $i++) {
            $fs = $cl[$i].Split(',')
            if ($cJ -ge 0 -and $cJ -lt $fs.Length) { $fs[$cJ] = '0.000004' }
            $cl[$i] = $fs -join ','
        }
        [IO.File]::WriteAllText($cp, (($cl -join "`n") + "`n"), $Utf8NoBom)
    }
    $oTiny = Join-Path $work 'out_tiny_1h'
    $r = Invoke-Report @($tinySrc, '-OutputPath', $oTiny, '-NoItemGuide', '-NoRecommendedMetrics', '-ChartTimeUnit', '1h')
    $tinySums = @(Summary-Names $oTiny)
    $tinyReps = @(Xlsx-Names $oTiny)
    Ok ($r.Code -eq 0 -and $tinySums.Count -eq 1 -and $tinyReps.Count -eq 4) ('tiny metrics + -ChartTimeUnit 1h: 4 task books + 1 comparison summary created')
    if ($tinySums.Count -eq 1) {
        $tsPath = Find-OutputBook $oTiny $tinySums[0]
        $summaries.Add($tsPath)
        $tsChk = Test-Xlsx $tsPath
        $tsAxBad = @(Axis-Problems $tsChk.ChartXml)
        $tsDr = $tsChk.Docs['xl/drawings/drawing1.xml'].OuterXml
        $tsToCols = @([regex]::Matches($tsDr, '<xdr:to><xdr:col>(\d+)</xdr:col>') | ForEach-Object { [int]$_.Groups[1].Value } | Select-Object -Unique | Sort-Object)
        Ok ($tsChk.Problems.Count -eq 0 -and $tsAxBad.Count -eq 0 -and $tsChk.Charts -gt 0) ('tiny-gcr perf_summary has valid chart XML (no NaN / majorUnit=0) and readable Y axes (' + $tsChk.Charts + ' charts)' + $(if ($tsChk.Problems.Count) { ' ' + (($tsChk.Problems | Select-Object -First 3) -join '; ') } else { '' }))
        Ok (($tsToCols -join ',') -eq '18') ('perf_summary keeps standard 1-column 18-col bar-chart layout even under -ChartTimeUnit 1h (to.col=' + ($tsToCols -join ',') + ')')
    }
    if ($tinyReps.Count -gt 0) {
        $trPath = Find-OutputBook $oTiny $tinyReps[0]
        $extraExcelCharts.Add($trPath)
        $trChk = Test-Xlsx $trPath
        $trAxBad = @(Axis-Problems $trChk.ChartXml)
        $trDr = $trChk.Docs['xl/drawings/drawing1.xml'].OuterXml
        $trFrom = @([regex]::Matches($trDr, '<xdr:from><xdr:col>(\d+)</xdr:col>') | ForEach-Object { [int]$_.Groups[1].Value } | Select-Object -Unique)
        $trTo = @([regex]::Matches($trDr, '<xdr:to><xdr:col>(\d+)</xdr:col>') | ForEach-Object { [int]$_.Groups[1].Value } | Select-Object -Unique)
        $trXGrid = @($trChk.ChartXml | Where-Object { (($_ -split '<c:valAx>')[1]).Contains('<c:majorGridlines>') }).Count
        Ok ($trChk.Problems.Count -eq 0 -and $trAxBad.Count -eq 0 -and ($trFrom -join ',') -eq '0' -and ($trTo -join ',') -eq '18' -and $trXGrid -eq $trChk.Charts) ('tiny-cpu perf_report with -ChartTimeUnit 1h: valid XML, 1-column wide charts (0..18), X-axis gridlines on all ' + $trChk.Charts + ' charts')
    }
    # Long 24h and 48h spans with -ChartTimeUnit 1h -> wider sheet columns (22 cols A..V / 30 cols A..AD)
    foreach ($spCase in @(@(24, 22, 'V', 75), @(48, 30, 'AD', 65))) {
        $hrs = [int]$spCase[0]; $expCols = [int]$spCase[1]; $expColL = [string]$spCase[2]; $expZoom = [int]$spCase[3]
        $spDir = Join-Path $work ('span_' + $hrs + 'h\front\logs\intra-web\mid\SP' + $hrs + '\perf')
        Copy-Perf $spDir 'front' 'intra-web' ('SP' + $hrs)
        $tBase = [DateTime]::new(2026, 10, 24, 0, 0, 0); $eBase = 1792767600L
        foreach ($cf in (Get-ChildItem -LiteralPath $spDir -File -Filter '*.csv')) {
            if ($cf.Name -eq 'perf_meta.csv') { continue }
            $ls = [IO.File]::ReadAllLines($cf.FullName, $Utf8NoBom)
            $cnt = $ls.Length - 1; if ($cnt -lt 2) { continue }
            for ($i = 1; $i -lt $ls.Length; $i++) {
                $m = [regex]::Match($ls[$i], '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\d+),')
                if ($m.Success) {
                    $off = [long][Math]::Round(([double]($i - 1) / [double]($cnt - 1)) * $hrs * 3600.0)
                    $ls[$i] = $tBase.AddSeconds($off).ToString('yyyy-MM-dd HH:mm:ss', $Inv) + ',' + ($eBase + $off) + ',' + $ls[$i].Substring($m.Length)
                }
            }
            [IO.File]::WriteAllText($cf.FullName, (($ls -join "`n") + "`n"), $Utf8NoBom)
        }
        $oSp = Join-Path $work ('out_span_' + $hrs + 'h')
        $rSp = Invoke-Report @($spDir, '-OutputPath', $oSp, '-NoItemGuide', '-NoRecommendedMetrics', '-ChartTimeUnit', '1h')
        $spBooks = @(Xlsx-Names $oSp)
        Ok ($rSp.Code -eq 0 -and $spBooks.Count -eq 1) ('-ChartTimeUnit 1h over ' + $hrs + 'h full perf/: report created')
        if ($spBooks.Count -eq 1) {
            $spPath = Find-OutputBook $oSp $spBooks[0]
            $extraExcelCharts.Add($spPath)
            $spChk = Test-Xlsx $spPath
            $spDr = $spChk.Docs['xl/drawings/drawing1.xml'].OuterXml
            $spFrom = @([regex]::Matches($spDr, '<xdr:from><xdr:col>(\d+)</xdr:col>') | ForEach-Object { [int]$_.Groups[1].Value } | Select-Object -Unique)
            $spTo = @([regex]::Matches($spDr, '<xdr:to><xdr:col>(\d+)</xdr:col>') | ForEach-Object { [int]$_.Groups[1].Value } | Select-Object -Unique)
            $spWb = $spChk.Docs['xl/workbook.xml'].OuterXml
            $colsOk = $spChk.ChartSheet.Contains('max="' + $expCols + '" width="9.5"')
            $zoomOk = $spChk.ChartSheet.Contains('zoomScale="' + $expZoom + '"')
            $mergeOk = $spChk.ChartSheet.Contains('ref="A2:' + $expColL + '2"')
            $paOk = $spWb.Contains('!$A$1:$' + $expColL + '$')
            Ok ($spChk.Problems.Count -eq 0 -and ($spFrom -join ',') -eq '0' -and ($spTo -join ',') -eq [string]$expCols -and $colsOk -and $zoomOk -and $mergeOk -and $paOk) ('-ChartTimeUnit 1h (' + $hrs + 'h): 1-column charts span 0..' + $expCols + ' (A:' + $expColL + '), zoom=' + $expZoom + ', Print_Area & merges adjusted')
        }
    }

    Write-Host '== 16. ECS service cross-cutting evaluation (front+back pairing, healthy service, mismatch & missing CSV)'
    $xcSrc = Join-Path $work 'xc_src'
    $CROSS = 'ECS ' + (U 0x30B5, 0x30FC, 0x30D3, 0x30B9, 0x6A2A, 0x65AD, 0x8A55, 0x4FA1)
    $ROW_HEAP = 'JVM ' + (U 0x30D2, 0x30FC, 0x30D7); $ROW_DB = 'DB ' + (U 0x63A5, 0x7D9A, 0x30D7, 0x30FC, 0x30EB)
    $SEV_HIGH = (U 0x25A0) + ' ' + (U 0x8981, 0x5BFE, 0x5FDC)
    $SEV_MED = (U 0x25B2) + ' ' + (U 0x6CE8, 0x610F)
    $SEV_OK = (U 0x25CB) + ' ' + (U 0x9069, 0x6B63)
    $PAIR_TAG = U 0x30BF, 0x30B9, 0x30AF, 0x5408, 0x7B97
    $NO_PROB = U 0x91CD, 0x5927, 0x306A, 0x554F, 0x984C, 0x306F, 0x3042, 0x308A, 0x307E, 0x305B, 0x3093
    $MISMATCH = U 0x8A2D, 0x5B9A, 0x304C, 0x4E0D, 0x4E00, 0x81F4
    $FAIL_TXT = U 0x53D6, 0x5F97, 0x5931, 0x6557
    $DS_NONE = 'cli_datasource.csv ' + (U 0x306A, 0x3057)
    # Helper to tune a copied perf/ directory into a clean healthy baseline
    function Make-HealthyPerf([string]$dir, [string]$comp, [string]$svc, [string]$id) {
        Copy-Perf $dir $comp $svc $id
        # Remove JFR / thread_states to keep scenario clean and deterministic
        foreach ($rm in @('jfr_gc.csv', 'jfr_stats.csv', 'jfr_hot_methods.csv', 'jfr_contention.csv', 'jfr_io.csv', 'jfr_vm_operations.csv', 'jfr_env.csv', 'jfr_summary.csv', 'jvm_thread_states.csv', 'os_jboss_proc.csv')) {
            $rp = Join-Path $dir $rm; if (Test-Path -LiteralPath $rp) { Remove-Item -LiteralPath $rp -Force }
        }
        # CPU: 0.25 cores / 0.50 vCPU share = 50% (healthy), procs_running <= cpus, no steal/wait
        $cpuPath = Join-Path $dir 'cpu_sched.csv'; $cl = [IO.File]::ReadAllLines($cpuPath, $Utf8NoBom); $ch = $cl[0].Split(',')
        $colJc = [Array]::IndexOf($ch, 'jboss_cpu_cores'); $colGc = [Array]::IndexOf($ch, 'gc_cpu_cores'); $colJit = [Array]::IndexOf($ch, 'jit_cpu_cores'); $colApp = [Array]::IndexOf($ch, 'app_cpu_cores'); $colPr = [Array]::IndexOf($ch, 'procs_running'); $colIdle = [Array]::IndexOf($ch, 'cpu_idle_pct')
        for ($i = 1; $i -lt $cl.Length; $i++) {
            $fs = $cl[$i].Split(',')
            if ($colJc -ge 0 -and $fs[$colJc] -ne '') { $fs[$colJc] = '0.250' }
            if ($colGc -ge 0) { $fs[$colGc] = '0.010' }; if ($colJit -ge 0) { $fs[$colJit] = '0.010' }; if ($colApp -ge 0) { $fs[$colApp] = '0.230' }
            if ($colPr -ge 0) { $fs[$colPr] = '1' }; if ($colIdle -ge 0) { $fs[$colIdle] = '70.0' }
            $cl[$i] = $fs -join ','
        }
        [IO.File]::WriteAllText($cpuPath, (($cl -join "`n") + "`n"), $Utf8NoBom)
        # cpu_env.csv: ActiveProcessorCount=1 already set, judgement=configured, jvm_cpus=1
        $ep = Join-Path $dir 'cpu_env.csv'; $et = [IO.File]::ReadAllText($ep, $Utf8NoBom)
        $et = $et.Replace('jvm,ActiveProcessorCount,"-1","{default}"', 'jvm,ActiveProcessorCount,"1","{command line}"')
        $et = $et.Replace('judgement,result,"' + (U 0x8981) + '"', 'judgement,result,"' + (U 0x8A2D, 0x5B9A, 0x6E08, 0x307F) + '"')
        $et = $et.Replace('judgement,jvm_cpus,"4"', 'judgement,jvm_cpus,"1"')
        [IO.File]::WriteAllText($ep, $et, $Utf8NoBom)
        # jvm_info.txt: -Xms512m -Xmx512m -XX:ActiveProcessorCount=1 explicit
        $ip = Join-Path $dir 'jvm_info.txt'; $it = [IO.File]::ReadAllText($ip, $Utf8NoBom)
        $it = [regex]::Replace($it, '(?m)^jvm_args:.*$', 'jvm_args: -Xms512m -Xmx512m -XX:ActiveProcessorCount=1 -XX:+UseG1GC')
        [IO.File]::WriteAllText($ip, $it, $Utf8NoBom)
        # cli_jvm.csv: available_processors=1, heap_committed=536870912, heap_used=120000000
        $jv = Join-Path $dir 'cli_jvm.csv'; $jl = [IO.File]::ReadAllLines($jv, $Utf8NoBom); $jh = $jl[0].Split(',')
        $cHu = [Array]::IndexOf($jh, 'heap_used'); $cHc = [Array]::IndexOf($jh, 'heap_committed'); $cAp = [Array]::IndexOf($jh, 'available_processors')
        for ($i = 1; $i -lt $jl.Length; $i++) {
            $fs = $jl[$i].Split(',')
            if ($cHu -ge 0) { $fs[$cHu] = '120000000' }; if ($cHc -ge 0) { $fs[$cHc] = '536870912' }; if ($cAp -ge 0) { $fs[$cAp] = '1' }
            $jl[$i] = $fs -join ','
        }
        [IO.File]::WriteAllText($jv, (($jl -join "`n") + "`n"), $Utf8NoBom)
        # jvm_jstat_gc.csv: low OU (110MB = 21% of 512MB), low GC time (< 0.5%), Full GC = 0
        $js = Join-Path $dir 'jvm_jstat_gc.csv'; $sl = [IO.File]::ReadAllLines($js, $Utf8NoBom); $sh = $sl[0].Split(',')
        $cOu = [Array]::IndexOf($sh, 'OU'); $cEu = [Array]::IndexOf($sh, 'EU'); $cYt = [Array]::IndexOf($sh, 'YGCT'); $cGt = [Array]::IndexOf($sh, 'GCT'); $cCt = [Array]::IndexOf($sh, 'CGCT')
        for ($i = 1; $i -lt $sl.Length; $i++) {
            $fs = $sl[$i].Split(',')
            if ($cOu -ge 0) { $fs[$cOu] = '112640.0' }; if ($cEu -ge 0) { $fs[$cEu] = '10240.0' }
            $gSec = (0.01 * $i).ToString('0.000', $Inv)
            if ($cYt -ge 0) { $fs[$cYt] = $gSec }; if ($cGt -ge 0) { $fs[$cGt] = $gSec }; if ($cCt -ge 0) { $fs[$cCt] = '0.000' }
            $sl[$i] = $fs -join ','
        }
        [IO.File]::WriteAllText($js, (($sl -join "`n") + "`n"), $Utf8NoBom)
        # cli_datasource.csv: only ExampleDS (max 20, in-use 7-9 = 45%, 0 waits, 0 failures, min_pool_size=8 already set)
        $dp = Join-Path $dir 'cli_datasource.csv'; $dl = [IO.File]::ReadAllLines($dp, $Utf8NoBom); $dh = $dl[0].Split(',')
        $cMin = [Array]::IndexOf($dh, 'min_pool_size'); $cCr = [Array]::IndexOf($dh, 'CreatedCount')
        $keep = New-Object System.Collections.Generic.List[string]; $keep.Add($dl[0])
        for ($i = 1; $i -lt $dl.Length; $i++) {
            if ($dl[$i].Contains(',ExampleXADS,')) { continue }
            $fs = $dl[$i].Split(',')
            if ($cMin -ge 0) { $fs[$cMin] = '12' }; if ($cCr -ge 0) { $fs[$cCr] = '0' }
            $keep.Add($fs -join ',')
        }
        [IO.File]::WriteAllText($dp, (($keep.ToArray() -join "`n") + "`n"), $Utf8NoBom)
    }
    # Service 1 (intra-web): front + back paired on the SAME task IDs (PAIR0001, PAIR0002), back has Full GC + DB BlockingFailure
    foreach ($pid0 in @('PAIR0001', 'PAIR0002')) {
        $fDir = Join-Path $xcSrc "front\logs\intra-web\mid\$pid0\perf"
        $bDir = Join-Path $xcSrc "back\logs\intra-web\mid\$pid0\perf"
        Copy-Perf $fDir 'front' 'intra-web' $pid0
        Copy-Perf $bDir 'back' 'intra-web' $pid0
        if ($pid0 -eq 'PAIR0002') {
            # Inject Full GC in back jstat and BlockingFailureCount=3 in back cli_datasource
            $jp = Join-Path $bDir 'jvm_jstat_gc.csv'; $jl = [IO.File]::ReadAllLines($jp, $Utf8NoBom); $jh = $jl[0].Split(',')
            $cF = [Array]::IndexOf($jh, 'FGC'); $cFt = [Array]::IndexOf($jh, 'FGCT')
            for ($i = 15; $i -lt $jl.Length; $i++) {
                $fs = $jl[$i].Split(','); $fs[$cF] = '2'; $fs[$cFt] = '0.800'; $jl[$i] = $fs -join ','
            }
            [IO.File]::WriteAllText($jp, (($jl -join "`n") + "`n"), $Utf8NoBom)
            # Young and concurrent GCs also ran in this interval, so jstat LGCC cannot identify
            # the Full GCs. Give one a recorded cause and leave the other unattributed.
            $sample = $jl[15].Split(',')
            $gcEpoch = $sample[[Array]::IndexOf($jh, 'epoch')]
            $jfr = Join-Path $bDir 'jfr_gc.csv'
            $fullEvent = "$($sample[0]),$gcEpoch,${gcEpoch}000,99999,G1Full,Allocation Failure,400,400,400,420,280,512"
            [IO.File]::AppendAllText($jfr, $fullEvent + "`n", $Utf8NoBom)
            $dp = Join-Path $bDir 'cli_datasource.csv'; $dl = [IO.File]::ReadAllLines($dp, $Utf8NoBom); $dh = $dl[0].Split(',')
            $cBf = [Array]::IndexOf($dh, 'BlockingFailureCount')
            for ($i = 10; $i -lt $dl.Length; $i++) {
                if ($dl[$i].Contains(',ExampleXADS,')) { $fs = $dl[$i].Split(','); $fs[$cBf] = '3'; $dl[$i] = $fs -join ',' }
            }
            [IO.File]::WriteAllText($dp, (($dl -join "`n") + "`n"), $Utf8NoBom)
        }
    }
    # Service 2 (intra-api): 2 healthy front tasks -> all 3 views should evaluate as OK (proper)
    Make-HealthyPerf (Join-Path $xcSrc 'front\logs\intra-api\mid\OK000001\perf') 'front' 'intra-api' 'OK000001'
    Make-HealthyPerf (Join-Path $xcSrc 'front\logs\intra-api\mid\OK000002\perf') 'front' 'intra-api' 'OK000002'
    # Service 3 (sf-api): front config mismatch (-Xmx 512 vs 1024, max_pool_size 5 vs 15) + back missing cli_datasource.csv
    $m1 = Join-Path $xcSrc 'front\logs\sf-api\mid\MIS00001\perf'
    $m2 = Join-Path $xcSrc 'front\logs\sf-api\mid\MIS00002\perf'
    $mb = Join-Path $xcSrc 'back\logs\sf-api\mid\MISB0001\perf'
    Copy-Perf $m1 'front' 'sf-api' 'MIS00001'
    Copy-Perf $m2 'front' 'sf-api' 'MIS00002'
    Copy-Perf $mb 'back' 'sf-api' 'MISB0001'
    # Change MIS00002 -Xmx to 1024MB (1073741824) and ExampleXADS max_pool_size to 15
    $ep2 = Join-Path $m2 'cpu_env.csv'; [IO.File]::WriteAllText($ep2, ([IO.File]::ReadAllText($ep2, $Utf8NoBom)).Replace('"536870912"', '"1073741824"'), $Utf8NoBom)
    $dp2 = Join-Path $m2 'cli_datasource.csv'; [IO.File]::WriteAllText($dp2, ([IO.File]::ReadAllText($dp2, $Utf8NoBom)).Replace(',true,,5,,', ',true,,15,,'), $Utf8NoBom)
    Remove-Item -LiteralPath (Join-Path $mb 'cli_datasource.csv') -Force

    $oXc = Join-Path $work 'out_xc'
    $rXc = Invoke-Report @($xcSrc, '-OutputPath', $oXc)
    $xcSums = @(Summary-Names $oXc); $xcGuides = @(Guide-Names $oXc)
    Ok ($rXc.Code -eq 0 -and $xcSums.Count -eq 1 -and $xcGuides.Count -eq 1) ('cross-cutting scenarios: 9 task books + comparison summary + item guide created (code=' + $rXc.Code + ')')
    if ($xcSums.Count -eq 1) {
        $xcPath = Find-OutputBook $oXc $xcSums[0]
        $summaries.Add($xcPath)
        $xcChk = Test-Xlsx $xcPath
        Ok ($xcChk.Problems.Count -eq 0) ('cross-cutting perf_summary XML valid' + $(if ($xcChk.Problems.Count) { ' (' + (($xcChk.Problems | Select-Object -First 3) -join '; ') + ')' } else { '' }))
        # Service 1: intra-web (front + back paired, Full GC, DB failure, paired task CPU > 1.0 vCPU)
        $iwX = Sec-Cells $xcChk.Summary ($CROSS + (U 0xFF1A) + 'intra-web')
        Ok ($iwX.Count -eq 4) ('intra-web: front + back combined into a single ECS service cross-cutting section (rows=' + $iwX.Count + ')')
        if ($iwX.Count -eq 4) {
            Ok (([string]$iwX[1]['B']).Contains($FRONTJ) -and ([string]$iwX[1]['B']).Contains($BACKJ) -and ([string]$iwX[1]['B']).Contains($PAIR_TAG) -and ([string]$iwX[1]['C']).StartsWith($SEV_HIGH) -and ([string]$iwX[1]['D']).Contains('Full GC')) 'intra-web JVM heap: covers front+back+paired task sum and escalates to HIGH on Full GC'
            $unknown = U 0x539F, 0x56E0, 0x4E0D, 0x660E
            Ok (([string]$iwX[1]['B']).Contains('Full GC 2 ') -and ([string]$iwX[1]['B']).Contains($unknown + ' 1 ')) 'intra-web JVM heap: only one of the two Full GCs has a recorded cause'
            Ok (([string]$iwX[2]['B']).Contains($FRONTJ) -and ([string]$iwX[2]['B']).Contains($BACKJ) -and ([string]$iwX[2]['C']).StartsWith($SEV_HIGH) -and ([string]$iwX[2]['D']).Contains($FAIL_TXT)) 'intra-web DB pool: covers front+back and escalates to HIGH on connection failure'
            Ok (([string]$iwX[3]['B']).Contains($PAIR_TAG) -and ([string]$iwX[3]['C']).StartsWith($SEV_HIGH) -and ([string]$iwX[3]['G']).Contains('ActiveProcessorCount')) 'intra-web CPU: checks paired task CPU sum vs task vCPU and escalates to HIGH'
        }
        # Service 2: intra-api (fully healthy)
        $iaX = Sec-Cells $xcChk.Summary ($CROSS + (U 0xFF1A) + 'intra-api')
        Ok ($iaX.Count -eq 4) ('intra-api: healthy service section present (rows=' + $iaX.Count + ')')
        if ($iaX.Count -eq 4) {
            Ok (([string]$iaX[1]['C']) -eq $SEV_OK -and ([string]$iaX[1]['D']).Contains($NO_PROB)) ('intra-api JVM heap: evaluated as OK (' + [string]$iaX[1]['C'] + ')')
            Ok (([string]$iaX[2]['C']) -eq $SEV_OK -and ([string]$iaX[2]['D']).Contains($NO_PROB)) ('intra-api DB pool: evaluated as OK (' + [string]$iaX[2]['C'] + ')')
            Ok (([string]$iaX[3]['C']) -eq $SEV_OK -and ([string]$iaX[3]['D']).Contains($NO_PROB)) ('intra-api CPU: evaluated as OK (' + [string]$iaX[3]['C'] + ')')
        }
        # Service 3: sf-api (config mismatch + missing cli_datasource.csv in back)
        $sfX = Sec-Cells $xcChk.Summary ($CROSS + (U 0xFF1A) + 'sf-api')
        Ok ($sfX.Count -eq 4) ('sf-api: mismatch & missing-CSV section present (rows=' + $sfX.Count + ')')
        if ($sfX.Count -eq 4) {
            Ok (([string]$sfX[1]['D']).Contains($MISMATCH) -and ([string]$sfX[1]['D']).Contains('512') -and ([string]$sfX[1]['D']).Contains('1,024')) 'sf-api JVM heap: detects -Xmx config mismatch across tasks (512 vs 1,024 MB)'
            Ok (([string]$sfX[2]['D']).Contains($MISMATCH) -and ([string]$sfX[2]['B']).Contains($DS_NONE)) 'sf-api DB pool: detects max-pool-size mismatch and handles missing cli_datasource.csv cleanly'
        }
    }
    if ($xcGuides.Count -eq 1) {
        $xgPath = Join-Path $oXc $xcGuides[0]
        $guides.Add($xgPath)
        $xgChk = Test-Xlsx $xgPath
        $xgCmp = Sheet-Xml $xgChk $GD_CMP
        Ok ($xgChk.Problems.Count -eq 0 -and $xgCmp.Contains($CROSS) -and -not $rXc.Out.Contains($GD_MISSMSG)) 'item guide explains ECS service cross-cutting evaluation with zero missing descriptions'
    }

    Write-Host '== 17. cpu_sched.csv last-row -LatestPerService selection, start-end filenames, large tail-seek, single-row'
    $lrSrc = Join-Path $work 'lr_src'
    # Task LONG0001: started earlier (2026-10-20 08:00:00), ended LATER (2026-10-24 23:30:00)
    $longDir = Join-Path $lrSrc 'front\logs\sf-api\mid\LONG0001\perf'
    Copy-Perf $longDir 'front' 'sf-api' 'LONG0001'
    foreach ($f in (Get-ChildItem -LiteralPath $longDir)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $lp = Join-Path $longDir 'cpu_sched.csv'
    $ll = [IO.File]::ReadAllLines($lp, $Utf8NoBom)
    $ll[1] = [regex]::Replace($ll[1], '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\d+),', '2026-10-20 08:00:00,1792450800,')
    $ll[$ll.Length - 1] = [regex]::Replace($ll[$ll.Length - 1], '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\d+),', '2026-10-24 23:30:00,1792852200,')
    [IO.File]::WriteAllText($lp, (($ll -join "`n") + "`n"), $Utf8NoBom)

    # Task SHORT002: started later (2026-10-23 12:00:00), ended EARLIER (2026-10-23 13:00:00)
    $shortDir = Join-Path $lrSrc 'front\logs\sf-api\mid\SHORT002\perf'
    Copy-Perf $shortDir 'front' 'sf-api' 'SHORT002'
    foreach ($f in (Get-ChildItem -LiteralPath $shortDir)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $sp = Join-Path $shortDir 'cpu_sched.csv'
    $sl = [IO.File]::ReadAllLines($sp, $Utf8NoBom)
    $sl[1] = [regex]::Replace($sl[1], '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\d+),', '2026-10-23 12:00:00,1792724400,')
    $sl[$sl.Length - 1] = [regex]::Replace($sl[$sl.Length - 1], '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\d+),', '2026-10-23 13:00:00,1792728000,')
    [IO.File]::WriteAllText($sp, (($sl -join "`n") + "`n"), $Utf8NoBom)

    $oLr1 = Join-Path $work 'out_lr1'
    $rLr1 = Invoke-Report @($lrSrc, '-OutputPath', $oLr1, '-LatestPerService', '1', '-NoItemGuide')
    $lr1Files = @(Xlsx-Names $oLr1)
    $expectLong = 'perf_report_' + $FRONT + '_sf-api' + $SVC + '_20261020_080000-20261024_233000_LONG0001.xlsx'
    Ok ($rLr1.Code -eq 0 -and $lr1Files.Count -eq 1 -and $lr1Files[0] -eq $expectLong) ('-LatestPerService 1 selects earlier-start/later-end LONG0001 by cpu_sched.csv last row (' + ($lr1Files -join ', ') + ')')

    $oLrAll = Join-Path $work 'out_lr_all'
    $rLrAll = Invoke-Report @($lrSrc, '-OutputPath', $oLrAll)
    $lrSums = @(Summary-Names $oLrAll)
    $lrGuides = @(Guide-Names $oLrAll)
    $expectLrSum = 'perf_summary_' + $FRONT + '_20261020_080000-20261024_233000.xlsx'
    $expectLrGuide = 'perf_item_guide_' + $FRONT + '_20261020_080000-20261024_233000.xlsx'
    Ok ($rLrAll.Code -eq 0 -and $lrSums.Count -eq 1 -and $lrSums[0] -eq $expectLrSum -and $lrGuides.Count -eq 1 -and $lrGuides[0] -eq $expectLrGuide) ('summary & item guide span earliest 1st row to latest last row (' + ($lrSums -join ', ') + ' / ' + ($lrGuides -join ', ') + ')')

    # Large cpu_sched.csv (> 65536 bytes, exercising tail-seek) + trailing blank & broken lines
    $bigDir = Join-Path $work 'big_csv\front\logs\intra-web\mid\BIG00001\perf'
    Copy-Perf $bigDir 'front' 'intra-web' 'BIG00001'
    foreach ($f in (Get-ChildItem -LiteralPath $bigDir)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $bp = Join-Path $bigDir 'cpu_sched.csv'
    $bl0 = [IO.File]::ReadAllLines($bp, $Utf8NoBom)
    $bTail = [regex]::Replace($bl0[2], '^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),(\d+),', '')
    $bigLines = New-Object System.Collections.Generic.List[string]
    $bigLines.Add($bl0[0])
    $bt0 = [DateTime]::new(2026, 10, 24, 0, 0, 0); $be0 = 1792767600L
    for ($bi = 0; $bi -lt 1000; $bi++) {
        $off = $bi * 5
        $bigLines.Add($bt0.AddSeconds($off).ToString('yyyy-MM-dd HH:mm:ss', $Inv) + ',' + ($be0 + $off) + ',' + $bTail)
    }
    $bigLines.Add('')
    $bigLines.Add('broken_partial_tail')
    [IO.File]::WriteAllText($bp, (($bigLines.ToArray() -join "`n") + "`n"), $Utf8NoBom)
    $oBig = Join-Path $work 'out_big'
    $rBig = Invoke-Report @($bigDir, '-OutputPath', $oBig, '-NoItemGuide')
    $bigFiles = @(Xlsx-Names $oBig)
    $expectBig = 'perf_report_' + $FRONT + '_intra-web' + $SVC + '_20261024_000000-20261024_012315_BIG00001.xlsx'
    Ok ($rBig.Code -eq 0 -and (Get-Item -LiteralPath $bp).Length -gt 65536 -and $bigFiles.Count -eq 1 -and $bigFiles[0] -eq $expectBig) ('large cpu_sched.csv (>64KB) with trailing corrupt line -> ' + ($bigFiles -join ', '))

    # Single-row cpu_sched.csv -> start-start filename
    $oneDir = Join-Path $work 'one_row\back\logs\intra-api\mid\ONE00001\perf'
    Copy-Perf $oneDir 'back' 'intra-api' 'ONE00001'
    foreach ($f in (Get-ChildItem -LiteralPath $oneDir)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $op = Join-Path $oneDir 'cpu_sched.csv'
    $ol0 = [IO.File]::ReadAllLines($op, $Utf8NoBom)
    [IO.File]::WriteAllText($op, ($ol0[0] + "`n" + $ol0[1] + "`n"), $Utf8NoBom)
    $oOne = Join-Path $work 'out_one'
    $rOne = Invoke-Report @($oneDir, '-OutputPath', $oOne, '-NoItemGuide')
    $oneFiles = @(Xlsx-Names $oOne)
    $expectOne = 'perf_report_' + $BACK + '_intra-api' + $SVC + '_20261024_231145-20261024_231145_ONE00001.xlsx'
    Ok ($rOne.Code -eq 0 -and $oneFiles.Count -eq 1 -and $oneFiles[0] -eq $expectOne) ('single-row cpu_sched.csv -> start-start filename (' + ($oneFiles -join ', ') + ')')

    if ($Excel) {
        foreach ($f in $guides) { $e = Test-Excel $f; Ok (-not $e.Repaired -and $e.Sheets -gt 0) ([IO.Path]::GetFileName($f) + ' (item guide) opens without repair') }
        Write-Host '== 8. open in Excel'
        foreach ($f in $summaries) {
            $e = Test-Excel $f; Ok (-not $e.Repaired -and $e.Sheets -gt 0) ([IO.Path]::GetFileName($f) + ' (comparison summary) opens without repair')
            if ($f -eq $sum6a -or $f -like '*out_tiny_1h*') { Ok ($e.AutoBreaks -eq 0) ('  chart sheet prints without cutting a chart (automatic page breaks: ' + $e.AutoBreaks + ')') }
        }
        foreach ($f in $created) {
            $want = $(if ($f -eq $sixBook -or $f -like '*out6c*' -or $f -like '*outlow*' -or $f -like '*outfmt*' -or $f -like '*outnorec*') { $SIX_SHEETS } else { 29 })
            if ($f -like '*outcli*') { $want = 6 }    # summary, charts, 2 x CLI, meta, legend
            $e = Test-Excel $f; Ok ($e.Sheets -eq $want -and -not $e.Repaired) ([IO.Path]::GetFileName($f) + ' opens without repair')
            Ok ($e.AutoBreaks -eq 0) ('  chart sheet prints without cutting a chart (automatic page breaks: ' + $e.AutoBreaks + ')')
        }
        foreach ($f in $extraExcelCharts) {
            $e = Test-Excel $f; Ok (-not $e.Repaired -and $e.Sheets -gt 0) ([IO.Path]::GetFileName($f) + ' (1h wide / tiny) opens without repair')
            Ok ($e.AutoBreaks -eq 0) ('  1h wide chart sheet prints without cutting a chart (automatic page breaks: ' + $e.AutoBreaks + ')')
        }
    }
} finally {
    if (-not $Keep) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue } else { Write-Host "kept: $work" }
}
Write-Host ('PASS={0} FAIL={1}' -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
