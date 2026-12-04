<#
.SYNOPSIS
    Tests for rebuilding the comparison summary from report workbooks already written
    under a directory (New-PerfMetricsReport.ps1 -SummaryFrom).

.DESCRIPTION
    1. Digest JSON round-trips single-element arrays (DB pools, CPU wait text, findings).
    2. The mode dialog and the report-selection dialog default to every eligible report
       and do not list summary workbooks.
    3. Generating task workbooks still writes the simultaneous comparison summary, and
       each task workbook contains the digest part.
    4. -SummaryFrom -SummaryAll rebuilds a summary from reports in subfolders and skips
       summary workbooks, item guides, digest-less reports, and other files.
    5. -SummaryFiles limits the summary to the chosen reports.
       Naming a summary workbook is an error.
    This file is ASCII only (Windows PowerShell 5.1 reads a BOM-less file as ANSI).
#>
[CmdletBinding()]
param([switch]$Keep)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$report = Join-Path $root 'report\New-PerfMetricsReport.ps1'
$fixture = Join-Path $root 'test\fixtures\perf_sample'
$work = Join-Path ([IO.Path]::GetTempPath()) ('perfrpt_sumreb_' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
$script:pass = 0
$script:fail = 0
function Ok([bool]$cond, [string]$name) {
    if ($cond) { $script:pass++; Write-Host ('  PASS  ' + $name) }
    else { $script:fail++; Write-Host ('  FAIL  ' + $name) -ForegroundColor Red }
}
function U([int[]]$codes) { return -join [char[]]$codes }
$Inv = [Globalization.CultureInfo]::InvariantCulture
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$LOGID = '20261024141140-6jlezcax'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Invoke-Report([string[]]$argv) {
    $exe = (Get-Process -Id $PID).Path
    $old = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { $out = & $exe -NoProfile -ExecutionPolicy Bypass -File $report @argv 2>&1 } finally { $ErrorActionPreference = $old }
    return @{ Code = $LASTEXITCODE; Out = (@($out) -join "`n") }
}
function Copy-Perf([string]$dest, [string]$comp, [string]$svc, [string]$newId) {
    New-Item -ItemType Directory -Force -Path $dest | Out-Null
    Copy-Item -Path (Join-Path $fixture '*') -Destination $dest -Recurse -Force
    $meta = Join-Path $dest 'perf_meta.csv'
    $t = [IO.File]::ReadAllText($meta, $Utf8NoBom)
    $t = $t.Replace('/mnt/logs/front/logs/intra-web/mid/' + $LOGID + '/perf', "/mnt/logs/$comp/logs/$svc/mid/$newId/perf")
    $t = [regex]::Replace($t, '(?m)^container,log_id,.*$', 'container,log_id,"' + $newId + '"')
    [IO.File]::WriteAllText($meta, $t, $Utf8NoBom)
}
function Read-ZipText([string]$path, [string]$entry) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $e = $zip.GetEntry($entry)
        if ($null -eq $e) { return $null }
        $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8, $true)
        try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
    } finally { $zip.Dispose() }
}
function Remove-Digest([string]$path) {
    $zip = [IO.Compression.ZipFile]::Open($path, [IO.Compression.ZipArchiveMode]::Update)
    try {
        foreach ($n in @('customXml/item1.xml', 'customXml/itemProps1.xml', 'customXml/_rels/item1.xml.rels')) {
            $e = $zip.GetEntry($n)
            if ($null -ne $e) { $e.Delete() }
        }
    } finally { $zip.Dispose() }
}
function Test-XlsxXml([string]$path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        foreach ($e in $zip.Entries) {
            if ($e.FullName -notmatch '\.(xml|rels)$') { continue }
            $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8, $true)
            try {
                $d = New-Object Xml.XmlDocument
                $d.LoadXml($sr.ReadToEnd())
            } finally { $sr.Dispose() }
        }
    } finally { $zip.Dispose() }
}
function Sheet-Blob([string]$path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        $sb = New-Object System.Text.StringBuilder
        foreach ($e in $zip.Entries) {
            if ($e.FullName -notlike 'xl/worksheets/sheet*.xml') { continue }
            $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8, $true)
            try { [void]$sb.Append($sr.ReadToEnd()) } finally { $sr.Dispose() }
        }
        return $sb.ToString()
    } finally { $zip.Dispose() }
}

try {
    $rawText = [IO.File]::ReadAllText($report, [Text.Encoding]::UTF8)
    $mMain = [regex]::Match($rawText, '(?s)<#PERFRPT-MAIN\r?\n(.*?)\r?\nPERFRPT-MAIN#>')
    if (-not $mMain.Success) { throw 'PERFRPT-MAIN block not found' }
    $body = $mMain.Groups[1].Value
    $mainMarker = '#------------------------------------------------------------------------------' + "`r`n" + '# ' + (U 0x30E1, 0x30A4, 0x30F3)
    $idxMain = $body.IndexOf($mainMarker)
    if ($idxMain -lt 0) { throw 'Main marker not found' }
    $BootScriptDir = $work
    $BootBoundParams = @{}
    . ([ScriptBlock]::Create($body.Substring(0, $idxMain)))

    Write-Host '== 1. digest JSON round-trip (single-element arrays stay arrays)'
    $who = [pscustomobject]@{
        Comp = 'front'; CompLabel = 'FRONT'; Svc = 'sf-api'; SvcLabel = 'sf-api-svc'; LogId = 'taskfront01'
        From = ''; Start = [datetime]::new(2026, 10, 24, 23, 11, 45); End = [datetime]::new(2026, 10, 24, 23, 14, 15); StartSrc = 'cpu_sched.csv'; Stamp = '20261024_231145-20261024_231415'
        Input = 'in'; Label = 'L'; FileName = 'perf_report_x.xlsx'; Key = 'front|sf-api|taskfront01'
    }
    $metrics = @{ cpu = 1.25; f3 = 2.0; f2 = 0.0; f1 = 1.0 }
    $eval = @{ cpuv = 'ok'; heapv = ''; dsv = 'pool-a'; apc = '' }
    $find = New-Object System.Collections.Generic.List[object]
    $find.Add(@(3, 'cat-a', 'message one', 0))
    $find.Add(@(2, 'cat-b', 'message two', 1))
    $pool = [pscustomobject]@{
        Name = 'AppDS'; Type = 'non-xa'; CurMax = 20.0; PeakUse = 4.0; UseR = 0.2; RecMax = 20.0
        Wait = 0.0; Fail = 0.0; HitMax = $false; Eval = 'fit'; StatsOff = $false; Leak = $false
        MinRec = $null; Au = $null; DMax = $null; Mut = $null; MaxWait = $null; BwMax = $null
    }
    $waitText = 'PSI wait text that must stay one string'
    $ana = [pscustomobject]@{
        Heap = [pscustomobject]@{
            Xmx = 1024.0; Xms = $null; HasGc = $true; XmxErg = $false; RamPctSet = $false
            HeapV = 'ok'; MemLv = 0; FullOther = 0.0; FullSys = 0.0
        }
        Db = [pscustomobject]@{ HasFile = $true; Pools = @($pool); Unused = @('UnusedDS'); DbWaitThrMax = $null }
        Cpu = [pscustomobject]@{ HasCpu = $true; Wait = @($waitText); Eval = 'ok'; ApcNew = 2; GcErg = $false; Share = 1.0 }
    }
    $payload = [pscustomobject]@{
        Who = $who; V = $metrics; T = $eval; Find = $find; Ana = $ana; UseRecorded = $false; TMin = 45954.965; TMax = 45955.01
    }
    $json = ConvertTo-DigestJson (New-DigestPayload $payload)
    $back = ConvertFrom-TaskDigestJson $json
    Ok ($null -ne $back -and $back.V -is [hashtable] -and $back.V.ContainsKey('cpu') -and [Math]::Abs([double]$back.V['cpu'] - 1.25) -lt 0.000001 -and [double]$back.V['f3'] -eq 2) 'metrics hashtable round-trips (cpu, f3)'
    Ok ($back.T -is [hashtable] -and $back.T['cpuv'] -eq 'ok' -and $back.T['dsv'] -eq 'pool-a') 'eval hashtable round-trips'
    Ok ($back.Find.Count -eq 2 -and [int]$back.Find[0][0] -eq 3 -and [string]$back.Find[0][1] -eq 'cat-a' -and [string]$back.Find[1][2] -eq 'message two') 'two findings stay rows, not a flat list'
    Ok ($back.Who.LogId -eq 'taskfront01' -and $back.Who.Key -eq 'front|sf-api|taskfront01' -and $back.Who.Start -eq $who.Start -and $back.Who.End -eq $who.End -and $back.Who.Stamp -eq $who.Stamp) 'who identity, start/end times, and stamp round-trip'
    $pools = $back.Ana.Db.Pools
    Ok ($pools -is [System.Array] -and $pools.Count -eq 1 -and $pools[0].Name -eq 'AppDS' -and [double]$pools[0].CurMax -eq 20) 'one DB pool stays a 1-element array'
    $unused = $back.Ana.Db.Unused
    Ok ($unused -is [System.Array] -and $unused.Count -eq 1 -and [string]$unused[0] -eq 'UnusedDS') 'one unused datasource stays one string, not characters'
    $waits = $back.Ana.Cpu.Wait
    Ok ($waits -is [System.Array] -and $waits.Count -eq 1 -and [string]$waits[0] -eq $waitText) 'one CPU-wait sentence stays one string'
    Ok ($back.Ana.Heap.HasGc -eq $true -and $back.Ana.Heap.XmxErg -eq $false -and $null -eq $back.Ana.Heap.Xms -and -not $back.UseRecorded) 'bools and nulls round-trip'
    Ok ($null -ne $back.TMin -and [Math]::Abs([double]$back.TMin - 45954.965) -lt 0.0000001) 'period serial round-trips'

    Write-Host '== 2. dialogs: mode choice, and every eligible report checked by default'
    Initialize-WinForms
    $mode = New-ReportModeForm
    try {
        $mode.Form.Opacity = 0
        $mode.Form.ShowInTaskbar = $false
        $mode.Form.TopMost = $false
        $mode.Form.Show()
        [System.Windows.Forms.Application]::DoEvents()
        $mode.BtnSum.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        Ok ($mode.Form.Tag -eq 'Summary') 'mode dialog Summary button selects summary rebuild'
    } finally { $mode.Form.Close(); $mode.Form.Dispose() }
    $mode2 = New-ReportModeForm
    try {
        $mode2.Form.Opacity = 0
        $mode2.Form.ShowInTaskbar = $false
        $mode2.Form.TopMost = $false
        $mode2.Form.Show()
        [System.Windows.Forms.Application]::DoEvents()
        $mode2.BtnNew.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        Ok ($mode2.Form.Tag -eq 'New') 'mode dialog New button keeps report creation'
    } finally { $mode2.Form.Close(); $mode2.Form.Dispose() }

    $fakeWho = [pscustomobject]@{ Comp = 'front'; CompLabel = 'F'; Svc = 'sf-api'; LogId = 'abc'; Start = [datetime]::new(2026, 1, 2, 3, 4, 5); Key = 'front|sf-api|abc' }
    $fakeWho2 = [pscustomobject]@{ Comp = 'back'; CompLabel = 'B'; Svc = 'intra-api'; LogId = 'def'; Start = [datetime]::new(2026, 1, 2, 4, 0, 0); Key = 'back|intra-api|def' }
    $fake = [pscustomobject]@{
        Reportable = @(
            [pscustomobject]@{ RelPath = 'a.xlsx'; FileName = 'a.xlsx'; SizeText = '1 KB'; Who = $fakeWho; PeriodText = 'p'; Path = 'C:\a.xlsx' }
            [pscustomobject]@{ RelPath = 'sub\b.xlsx'; FileName = 'b.xlsx'; SizeText = '2 KB'; Who = $fakeWho2; PeriodText = 'p'; Path = 'C:\sub\b.xlsx' }
        )
        Skipped = @(
            [pscustomobject]@{ Kind = 'summary'; Reason = 'summary'; RelPath = 'perf_summary_x.xlsx'; FileName = 'perf_summary_x.xlsx'; Path = 'C:\perf_summary_x.xlsx' }
            [pscustomobject]@{ Kind = 'other'; Reason = 'other'; RelPath = 'notes.txt'; FileName = 'notes.txt'; Path = 'C:\notes.txt' }
        )
    }
    $selForm = New-SummarySelectForm $fake 'C:\reports'
    try {
        $selForm.Form.Opacity = 0
        $selForm.Form.ShowInTaskbar = $false
        $selForm.Form.TopMost = $false
        $selForm.Form.Show()
        [System.Windows.Forms.Application]::DoEvents()
        Ok ($selForm.ListView.Items.Count -eq 2 -and $selForm.ListView.CheckedItems.Count -eq 2 -and $selForm.BtnRun.Enabled) 'selection dialog lists only eligible reports and checks all of them'
        $names = @($selForm.ListView.Items | ForEach-Object { $_.Text })
        Ok (($names -join '|') -eq 'a.xlsx|sub\b.xlsx') 'summary workbook and other files are not in the selection list'
        $selForm.BtnNone.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        Ok ($selForm.ListView.CheckedItems.Count -eq 0 -and -not $selForm.BtnRun.Enabled) 'clearing the selection disables create'
        $selForm.BtnAll.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        $picked = @(& $selForm.GetSelected $selForm)
        Ok ($picked.Count -eq 2 -and $picked[0].FileName -eq 'a.xlsx' -and $picked[1].FileName -eq 'b.xlsx') 'select all returns both report objects'
    } finally { $selForm.Form.Close(); $selForm.Form.Dispose() }

    Write-Host '== 3. task workbooks embed a digest; simultaneous summary is unchanged'
    $srcRoot = Join-Path $work 'src'
    Copy-Perf (Join-Path $srcRoot 'front\logs\sf-api\mid\taskfront01\perf') 'front' 'sf-api' 'taskfront01'
    Copy-Perf (Join-Path $srcRoot 'back\logs\intra-api\mid\taskback01\perf') 'back' 'intra-api' 'taskback01'
    $out1 = Join-Path $work 'out1'
    $gen = Invoke-Report @($srcRoot, '-OutputPath', $out1, '-NoItemGuide', '-NoRecommendedMetrics')
    $books = @(Get-ChildItem -LiteralPath $out1 -Recurse -File -Filter 'perf_report_*.xlsx' -ErrorAction SilentlyContinue)
    $sums = @(Get-ChildItem -LiteralPath $out1 -Recurse -File -Filter 'perf_summary_*.xlsx' -ErrorAction SilentlyContinue)
    Ok ($gen.Code -eq 0 -and $books.Count -eq 2 -and $sums.Count -eq 1) ('simultaneous run still writes 2 task books and 1 summary (code ' + $gen.Code + ', books ' + $books.Count + ', summaries ' + $sums.Count + ')')
    $frontBook = @($books | Where-Object { (Read-ZipText $_.FullName 'customXml/item1.xml') -match 'taskfront01' } | Select-Object -First 1)
    $backBook = @($books | Where-Object { (Read-ZipText $_.FullName 'customXml/item1.xml') -match 'taskback01' } | Select-Object -First 1)
    Ok ($frontBook.Count -eq 1 -and $backBook.Count -eq 1) 'each task workbook contains its own digest (log id)'
    $xmlOk = $true
    foreach ($b in $books + $sums) { try { Test-XlsxXml $b.FullName } catch { $xmlOk = $false } }
    Ok $xmlOk 'task books and the simultaneous summary stay well-formed XML after the digest is added'
    $real = $null
    if ($frontBook.Count -eq 1) { $real = Read-TaskDigest $frontBook[0].FullName }
    $realOk = $false
    if ($null -ne $real) {
        $realOk = ($real.Who.LogId -eq 'taskfront01' -and $null -ne $real.Who.Start -and $null -ne $real.Who.End -and $real.Who.Stamp -eq '20261024_231145-20261024_231415' -and $real.V -is [hashtable] -and $real.V.ContainsKey('f3') -and $null -ne $real.Ana -and $null -ne $real.Ana.Heap -and $null -ne $real.Ana.Cpu)
        if ($null -ne $real.Ana.Cpu.Wait -and $real.Ana.Cpu.Wait -is [string]) { $realOk = $false }
        if ($null -ne $real.Ana.Db -and $null -ne $real.Ana.Db.Pools -and $real.Ana.Db.Pools -isnot [System.Array]) { $realOk = $false }
    }
    Ok $realOk 'digest read back from a real workbook keeps start/end, metrics, heap, cpu, and array shapes'

    Write-Host '== 4. -SummaryFrom classifies the directory and rebuilds from the chosen reports'
    $mix = Join-Path $work 'mix'
    $sub = Join-Path $mix 'sub'
    New-Item -ItemType Directory -Force -Path $sub | Out-Null
    Copy-Item -LiteralPath $frontBook[0].FullName -Destination (Join-Path $mix 'kept-front.xlsx')
    Copy-Item -LiteralPath $backBook[0].FullName -Destination (Join-Path $sub 'kept-back.xlsx')
    Copy-Item -LiteralPath $sums[0].FullName -Destination (Join-Path $mix 'perf_summary_already.xlsx')
    Copy-Item -LiteralPath $sums[0].FullName -Destination (Join-Path $mix 'perf_item_guide_already.xlsx')
    Set-Content -LiteralPath (Join-Path $mix 'notes.txt') -Value 'not a report' -Encoding ascii
    Copy-Item -LiteralPath $frontBook[0].FullName -Destination (Join-Path $mix 'perf_report_old.xlsx')
    Remove-Digest (Join-Path $mix 'perf_report_old.xlsx')
    Copy-Item -LiteralPath $frontBook[0].FullName -Destination (Join-Path $mix 'random.xlsx')
    Remove-Digest (Join-Path $mix 'random.xlsx')
    $scan = Find-SummarySourceReports $mix
    $elig = @($scan.Reportable | ForEach-Object { $_.RelPath.Replace('\', '/') })
    $kinds = @{}
    foreach ($sk in @($scan.Skipped)) { if ($kinds.ContainsKey($sk.Kind)) { $kinds[$sk.Kind]++ } else { $kinds[$sk.Kind] = 1 } }
    Ok (($elig | Sort-Object) -join '|' -eq 'kept-front.xlsx|sub/kept-back.xlsx') ('eligible reports are the two task books, including the subfolder (' + ($elig -join ', ') + ')')
    Ok ($kinds['summary'] -eq 1 -and $kinds['guide'] -eq 1 -and $kinds['nodigest'] -eq 1 -and $kinds['otherxlsx'] -eq 1 -and $kinds['other'] -eq 1) 'summary, item guide, digest-less report, other xlsx, and text are excluded from selection'

    $rebuiltDir = Join-Path $work 'mix'
    $before = @(Get-ChildItem -LiteralPath $mix -Recurse -Filter 'perf_summary_*.xlsx' | ForEach-Object { $_.FullName })
    $all = Invoke-Report @('-SummaryFrom', $mix, '-SummaryAll', '-NoItemGuide')
    $after = @(Get-ChildItem -LiteralPath $mix -Recurse -Filter 'perf_summary_*.xlsx' | Where-Object { $before -notcontains $_.FullName })
    $blob = ''
    $xmlRe = $true
    if ($after.Count -eq 1) {
        try { Test-XlsxXml $after[0].FullName } catch { $xmlRe = $false }
        $blob = Sheet-Blob $after[0].FullName
    }
    $made = U 0x518D, 0x4F5C, 0x6210
    Ok ($all.Code -eq 0 -and $after.Count -eq 1 -and $after[0].Name -eq 'perf_summary_20261024_231145-20261024_231415.xlsx' -and $xmlRe -and $blob.Contains('taskfront01') -and $blob.Contains('taskback01') -and $blob.Contains('sub/kept-back.xlsx') -and $blob.Contains($made)) ('SummaryAll writes one new summary over both reports (' + $(if ($after.Count -eq 1) { $after[0].Name } else { 'none' }) + ')')
    Ok ($before.Count -eq 1 -and (Test-Path -LiteralPath $before[0])) 'the summary workbook that was already in the folder is left in place'

    $onlyFront = Join-Path $work 'onlyfront'
    New-Item -ItemType Directory -Force -Path $onlyFront | Out-Null
    Copy-Item -LiteralPath (Join-Path $mix 'kept-front.xlsx') -Destination (Join-Path $onlyFront 'kept-front.xlsx')
    Copy-Item -LiteralPath (Join-Path $sub 'kept-back.xlsx') -Destination (Join-Path $onlyFront 'kept-back.xlsx')
    Copy-Item -LiteralPath (Join-Path $mix 'perf_summary_already.xlsx') -Destination (Join-Path $onlyFront 'perf_summary_already.xlsx')
    $one = Invoke-Report @('-SummaryFrom', $onlyFront, '-SummaryFiles', 'kept-front.xlsx', '-NoItemGuide')
    $oneSums = @(Get-ChildItem -LiteralPath $onlyFront -Recurse -File -Filter 'perf_summary_*.xlsx' | Where-Object { $_.Name -ne 'perf_summary_already.xlsx' })
    $oneBlob = ''
    if ($oneSums.Count -eq 1) { $oneBlob = Sheet-Blob $oneSums[0].FullName }
    Ok ($one.Code -eq 0 -and $oneSums.Count -eq 1 -and $oneBlob.Contains('taskfront01') -and -not $oneBlob.Contains('taskback01')) 'SummaryFiles keeps only the chosen report in the new summary'

    $bad = Invoke-Report @('-SummaryFrom', $onlyFront, '-SummaryFiles', 'perf_summary_already.xlsx')
    Ok ($bad.Code -ne 0 -and $bad.Out.Contains('perf_summary_already.xlsx')) 'naming a summary workbook is rejected'
    $none = Invoke-Report @('-SummaryAll')
    Ok ($none.Code -ne 0) '-SummaryAll without -SummaryFrom is rejected'
    $missing = Invoke-Report @('-SummaryFrom', (Join-Path $work 'no-such-dir'), '-SummaryAll')
    Ok ($missing.Code -ne 0) 'a missing -SummaryFrom directory is rejected'
} catch {
    Write-Host ('  FAIL  uncaught: ' + $_.Exception.Message) -ForegroundColor Red
    Write-Host $_.ScriptStackTrace
    $script:fail++
} finally {
    if (-not $Keep) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue } else { Write-Host "kept: $work" }
}
Write-Host ('PASS={0} FAIL={1}' -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
