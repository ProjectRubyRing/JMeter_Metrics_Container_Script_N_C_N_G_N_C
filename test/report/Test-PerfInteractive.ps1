<#
.SYNOPSIS
    Regression tests for the interactive zip auto-detection, selection/options dialogs,
    default input/output directories, and option handling of report/New-PerfMetricsReport.ps1.

.DESCRIPTION
    Tests:
      1. Find-ReportableZips auto-recognizes valid perf zips (nested front/back zips under
         work-date subfolders, direct task zips, root-level CSV zips, zip wrapping a .tar,
         timestamp-only CSV without epoch column) and excludes invalid/non-reportable zips
         (empty zip, corrupt zip, unrelated files, perf_meta.csv only, header-only CSV).
      2. Format-ZipChoiceName produces clear, distinguishable, unique display names with
         folder, container, services/counts, period, and zip filename, sorted newest first
         with front before back.
      3. Get-SelectionAggregate accurately combines multiple selected zips (front + back),
         deduplicates mid/current duplicates, and computes service counts and time ranges.
      4. Test-InteractiveOptions validates all 6 options (LatestPerService, Service multi-select,
         MaxRows default vs increase with boundary/full-width checks, NoItemGuide,
         NoRecommendedMetrics, From/To datetime parsing, full-width normalization, ordering,
         and out-of-range detection).
      5. WinForms dialog builders (New-ZipSelectForm / New-ReportOptionsForm) construct all
         controls cleanly, toggle dependent inputs dynamically, select/deselect services and zips,
         validate inputs, and dispose without errors.
      5b. Premise (report 3.10.0): value parsing (units, full-width), Test-PremiseInput validation,
         Get-PremiseFor lookup, and the options dialog group 9 (defaults, edit, reset, disable, Back).
      6. End-to-end execution with an isolated copy of New-PerfMetricsReport.ps1 + .bat:
         default output directory (<scriptDir>\output when -OutputPath omitted), multi-zip
         Resolve-PerfInputs, MaxRows expansion/truncation, NoItemGuide, NoRecommendedMetrics,
         Service filtering, LatestPerService, and From/To filtering.
    This file is ASCII only for Windows PowerShell 5.1 compatibility.
#>
[CmdletBinding()]
param([switch]$Keep)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$reportSrc = Join-Path $root 'report\New-PerfMetricsReport.ps1'
$batSrc = Join-Path $root 'report\New-PerfMetricsReport.bat'
$fixture = Join-Path $root 'test\fixtures\perf_sample'
$work = Join-Path ([IO.Path]::GetTempPath()) ('perfrpt_ui_test_' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$Inv = [Globalization.CultureInfo]::InvariantCulture
$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$LOGID = '20261024141140-6jlezcax'
$SIX = @('perf_meta.csv', 'jvm_jstat_gc.csv', 'cpu_sched.csv', 'collector.log', 'cli_jvm.csv', 'cli_datasource.csv')
$script:pass = 0
$script:fail = 0
function U([int[]]$codes) { return -join [char[]]$codes }
function Ok([bool]$cond, [string]$name) {
    if ($cond) { $script:pass++; Write-Host ('  PASS  ' + $name) }
    else { $script:fail++; Write-Host ('  FAIL  ' + $name) -ForegroundColor Red }
}

$FRONT = U 0x30D5, 0x30ED, 0x30F3, 0x30C8, 0x30B3, 0x30F3, 0x30C6, 0x30CA
$BACK = U 0x30D0, 0x30C3, 0x30AF, 0x30B3, 0x30F3, 0x30C6, 0x30CA
$NEED = U 0x8FFD, 0x52A0, 0x3092, 0x63A8, 0x5968, 0x3059, 0x308B, 0x30E1, 0x30C8, 0x30EA, 0x30AF, 0x30B9
$DEFAULT_LBL = U 0x65E2, 0x5B9A
$INIT_SEL = U 0x521D, 0x671F, 0x5024             # "initial value" in the Step 2 note (report 3.12.8 changed the wording)
$TASK_CNT = U 0x30BF, 0x30B9, 0x30AF, 0x6570
$SIX_ITEMS = '6 ' + (U 0x4EF6)
$PROG_TAG = U 0x9032, 0x6357
$HOUR_LBL = U 0x6642, 0x9593
$UNIT_LBL = U 0x5358, 0x4F4D
$AUTO_LBL = U 0x81EA, 0x52D5
$FW6_HOUR = (U 0xFF16, 0x6642, 0x9593)

function Copy-Perf([string]$dest, [string]$comp, [string]$svc, [string]$newId) {
    New-Item -ItemType Directory -Force -Path $dest | Out-Null
    Copy-Item -Path (Join-Path $fixture '*') -Destination $dest -Recurse -Force
    $meta = Join-Path $dest 'perf_meta.csv'
    $t = [IO.File]::ReadAllText($meta, $Utf8NoBom)
    $t = $t.Replace('/mnt/logs/front/logs/intra-web/mid/' + $LOGID + '/perf', "/mnt/logs/$comp/logs/$svc/mid/$newId/perf")
    $t = [regex]::Replace($t, '(?m)^container,log_id,.*$', 'container,log_id,"' + $newId + '"')
    [IO.File]::WriteAllText($meta, $t, $Utf8NoBom)
}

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

function New-TestZip([string]$srcDir, [string]$zipPath, [bool]$dirEntries = $false) {
    New-Item -ItemType Directory -Force -Path (Split-Path -Parent $zipPath) | Out-Null
    $rootDir = (Resolve-Path -LiteralPath $srcDir).ProviderPath.TrimEnd('\') + '\'
    $fs = [IO.File]::Open($zipPath, [IO.FileMode]::Create)
    $za = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
    try {
        if ($dirEntries) {
            foreach ($d in (Get-ChildItem -LiteralPath $srcDir -Recurse -Directory | Sort-Object FullName)) {
                [void]$za.CreateEntry($d.FullName.Substring($rootDir.Length).Replace('\', '/') + '/')
            }
        }
        foreach ($f in (Get-ChildItem -LiteralPath $srcDir -Recurse -File | Sort-Object FullName)) {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($za, $f.FullName, $f.FullName.Substring($rootDir.Length).Replace('\', '/'))
        }
    } finally { $za.Dispose(); $fs.Dispose() }
}

function New-TaskZip([string]$destDir, [string]$comp, [string]$svc, [string]$id, [int]$sec, [bool]$dirEntries = $false) {
    $stage = Join-Path $work ('stage\' + $comp + '_' + $svc + '_' + $id + '_' + [Guid]::NewGuid().ToString('N').Substring(0, 6))
    $perf = Join-Path $stage "$comp\logs\$svc\mid\$id\perf"
    Copy-Perf $perf $comp $svc $id
    foreach ($f in (Get-ChildItem -LiteralPath $perf)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    Move-PerfTime $perf $sec
    New-TestZip $stage (Join-Path $destDir ($comp + '_logs_' + $svc + '_mid_' + $id + '_perf.zip')) $dirEntries
}

function Invoke-ReportScript([string]$scriptPath, [string[]]$argv) {
    $exe = (Get-Process -Id $PID).Path
    $old = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try { $out = & $exe -NoProfile -ExecutionPolicy Bypass -File $scriptPath @argv 2>&1 } finally { $ErrorActionPreference = $old }
    return @{ Code = $LASTEXITCODE; Out = (@($out) -join "`n") }
}

function Read-TestZipEntryText([string]$xlsxPath, [string]$entryName) {
    $zip = [IO.Compression.ZipFile]::OpenRead($xlsxPath)
    try {
        $e = $zip.GetEntry($entryName)
        if ($null -eq $e) { return '' }
        $sr = New-Object IO.StreamReader($e.Open(), [Text.Encoding]::UTF8)
        try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
    } finally { $zip.Dispose() }
}
function Read-SheetXml([string]$xlsxPath, [int]$sheetNum) {
    return Read-TestZipEntryText $xlsxPath "xl/worksheets/sheet$sheetNum.xml"
}

try {
    # Load production functions from report/New-PerfMetricsReport.ps1 without running # main
    $rawText = [IO.File]::ReadAllText($reportSrc, [Text.Encoding]::UTF8)
    $mMain = [regex]::Match($rawText, '(?s)<#PERFRPT-MAIN\r?\n(.*?)\r?\nPERFRPT-MAIN#>')
    if (-not $mMain.Success) { throw 'PERFRPT-MAIN block not found' }
    $body = $mMain.Groups[1].Value
    $mainMarker = '#------------------------------------------------------------------------------' + "`r`n" + '# ' + (U 0x30E1, 0x30A4, 0x30F3)
    $idxMain = $body.IndexOf($mainMarker)
    if ($idxMain -lt 0) {
        $mainMarkerLf = '#------------------------------------------------------------------------------' + "`n" + '# ' + (U 0x30E1, 0x30A4, 0x30F3)
        $idxMain = $body.IndexOf($mainMarkerLf)
    }
    if ($idxMain -lt 0) { throw 'Main marker not found in PERFRPT-MAIN' }
    $libCode = $body.Substring(0, $idxMain)
    $BootScriptDir = $work
    $BootBoundParams = @{}
    . ([ScriptBlock]::Create($libCode))

    Write-Host '== 1. Auto-recognition of reportable vs non-reportable zips in input/'
    $inDir = Join-Path $work 'sandbox\input'
    New-Item -ItemType Directory -Force -Path $inDir | Out-Null
    $D = 86400

    # Discovery must not run Java or require a previously converted CSV.
    $jfrRoot = Join-Path $work 'only_jfr'
    $jfrPerf = Join-Path $jfrRoot 'front\logs\intra-web\mid\jfr01\perf'
    $jfrSub = Join-Path $jfrPerf 'jfr'
    New-Item -ItemType Directory -Force -Path (Join-Path $jfrSub 'chunks') | Out-Null
    $jfrZip = Join-Path $work 'only_jfr.zip'
    [IO.File]::WriteAllText((Join-Path $jfrSub 'PerfJfrCsv.java'), '// discovery only', $Utf8NoBom)
    $ConvertJfr = $true
    Ok (-not (Test-PerfDir $jfrPerf)) 'JFR converter without recordings does not qualify'
    [IO.File]::WriteAllText((Join-Path $jfrSub 'chunks\recording.jfr'), 'test', $Utf8NoBom)
    New-TestZip $jfrRoot $jfrZip
    $ConvertJfr = $false
    Ok (-not (Test-PerfDir $jfrPerf) -and -not (Inspect-PerfZipFile $jfrZip $work).IsReportable) 'JFR-only discovery requires -ConvertJfr'
    $ConvertJfr = $true
    $jfrFound = New-Object System.Collections.Generic.List[object]
    Find-PerfDirs $jfrRoot $jfrRoot $false 0 $jfrFound
    Ok ($jfrFound.Count -eq 1 -and $jfrFound[0].Dir -eq $jfrPerf) 'Directory scan finds the parent of jfr/ exactly once'
    Ok ($null -ne (Inspect-PerfDirOnDisk $jfrPerf $jfrPerf)) 'Disk preview recognizes JFR without CSV'
    $jfrInfo = Inspect-PerfZipFile $jfrZip $work
    Ok ($jfrInfo.IsReportable -and $jfrInfo.TaskCount -eq 1) 'Zip preview recognizes JFR even without an explicit perf/ entry'
    $ConvertJfr = $false

    # 1a. Work-date 20261106: front_perf_all.zip (sf-api x2, intra-web x1, plus mid/current dup) and back_perf_all.zip (sf-api x1, intra-api x1)
    $inF1 = Join-Path $work 'build\f1'
    New-TaskZip $inF1 'front' 'sf-api' 'aaaa0001' (-1 * $D)
    New-TaskZip $inF1 'front' 'sf-api' 'aaaa0002' 0
    New-TaskZip $inF1 'front' 'intra-web' 'bbbb0001' 300
    # Add a duplicate mid/current task inside front_perf_all.zip with same log_id aaaa0002
    $dupStage = Join-Path $work 'build\dup_cur'
    $dupPerf = Join-Path $dupStage 'front\logs\sf-api\mid\current\perf'
    Copy-Perf $dupPerf 'front' 'sf-api' 'aaaa0002'
    foreach ($f in (Get-ChildItem -LiteralPath $dupPerf)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    New-TestZip $dupStage (Join-Path $inF1 'front_logs_sf-api_mid_current_perf.zip')
    New-TestZip $inF1 (Join-Path $inDir '20261106\front_perf_all.zip')

    $inB1 = Join-Path $work 'build\b1\back_perf_all'
    New-TaskZip $inB1 'back' 'sf-api' 'cccc0001' 0 $true
    New-TaskZip $inB1 'back' 'intra-api' 'dddd0001' 120 $true
    New-TestZip (Split-Path -Parent $inB1) (Join-Path $inDir '20261106\back_perf_all.zip') $true

    # 1b. Work-date 20261115 (newer): front_perf_all.zip (inter-api x1)
    $inF2 = Join-Path $work 'build\f2'
    New-TaskZip $inF2 'front' 'inter-api' 'eeee0001' (9 * $D)
    New-TestZip $inF2 (Join-Path $inDir '20261115\front_perf_all.zip')

    # 1c. Root-level direct CSV zip (no subdirectory inside zip) with timestamp-only CSV (no epoch column)
    $rootStage = Join-Path $work 'build\root_tsonly'
    New-Item -ItemType Directory -Force -Path $rootStage | Out-Null
    $metaCsv = "value,info,category,key`nHEADER-ID,,container,log_id`nfront,,container,component_role`nintra-web,,container,service_name`n+0900,,perf,utc_offset`n"
    [IO.File]::WriteAllText((Join-Path $rootStage 'perf_meta.csv'), $metaCsv, $Utf8NoBom)
    $tsCsv = "note,jboss_cpu_cores,timestamp`n`"two`nlines`",0.45,2026-10-24T23:11:45+0900`n,0.55,2026-10-24T23:12:45+0900`n"
    [IO.File]::WriteAllText((Join-Path $rootStage 'cpu_sched.csv'), $tsCsv, $Utf8NoBom)
    New-TestZip $rootStage (Join-Path $inDir 'root_tsonly.zip')

    # 1d. Zip wrapping a .tar archive
    $tarStage = Join-Path $work 'build\tar_wrap'
    $tarPerf = Join-Path $tarStage 'perf'
    Copy-Perf $tarPerf 'back' 'sf-api' 'ffff0001'
    foreach ($f in (Get-ChildItem -LiteralPath $tarPerf)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    $tarHolder = Join-Path $work 'build\tar_holder'
    New-Item -ItemType Directory -Force -Path $tarHolder | Out-Null
    $tarExe = Join-Path $env:SystemRoot 'System32\tar.exe'
    & $tarExe -cf (Join-Path $tarHolder 'perf_ffff0001.tar') -C $tarStage perf
    New-TestZip $tarHolder (Join-Path $inDir 'wrapped_tar.zip')

    # 1e. Non-reportable zips (must be automatically excluded!)
    #  - empty zip
    $fsE = [IO.File]::Open((Join-Path $inDir 'empty.zip'), [IO.FileMode]::Create)
    $zaE = New-Object IO.Compression.ZipArchive($fsE, [IO.Compression.ZipArchiveMode]::Create)
    $zaE.Dispose(); $fsE.Dispose()
    #  - corrupted non-zip file
    [IO.File]::WriteAllText((Join-Path $inDir 'corrupt.zip'), 'not a zip archive at all', $Utf8NoBom)
    #  - unrelated files zip
    $unrel = Join-Path $work 'build\unrel'
    New-Item -ItemType Directory -Force -Path $unrel | Out-Null
    [IO.File]::WriteAllText((Join-Path $unrel 'readme.txt'), "hello`n", $Utf8NoBom)
    [IO.File]::WriteAllText((Join-Path $unrel 'other.csv'), "a,b`n1,2`n", $Utf8NoBom)
    New-TestZip $unrel (Join-Path $inDir 'unrelated.zip')
    #  - perf_meta.csv only (no time-series CSV -> Build-Report outputs nothing)
    $metaOnly = Join-Path $work 'build\metaonly\perf'
    New-Item -ItemType Directory -Force -Path $metaOnly | Out-Null
    Copy-Item (Join-Path $fixture 'perf_meta.csv') $metaOnly
    New-TestZip (Split-Path -Parent $metaOnly) (Join-Path $inDir 'meta_only.zip')
    #  - header-only time-series CSV (0 data rows -> Build-Report outputs nothing)
    $hdrOnly = Join-Path $work 'build\hdronly\perf'
    New-Item -ItemType Directory -Force -Path $hdrOnly | Out-Null
    Copy-Item (Join-Path $fixture 'perf_meta.csv') $hdrOnly
    [IO.File]::WriteAllText((Join-Path $hdrOnly 'cpu_sched.csv'), "timestamp,epoch,jboss_cpu_cores`n", $Utf8NoBom)
    New-TestZip (Split-Path -Parent $hdrOnly) (Join-Path $inDir 'header_only.zip')
    #  - non-zip file in input/ (ignored)
    [IO.File]::WriteAllText((Join-Path $inDir 'notes.txt'), 'ignore me', $Utf8NoBom)

    $scan = Find-ReportableZips $inDir $false
    Ok ($scan.Reportable.Count -eq 5) ('5 reportable zips detected (got ' + $scan.Reportable.Count + ')')
    Ok ($scan.Skipped.Count -eq 5) ('5 non-reportable zips excluded (got ' + $scan.Skipped.Count + ')')
    $repRels = @($scan.Reportable | ForEach-Object { $_.RelPath })
    Ok ($repRels -contains '20261115\front_perf_all.zip' -and $repRels -contains '20261106\front_perf_all.zip' -and $repRels -contains '20261106\back_perf_all.zip' -and $repRels -contains 'root_tsonly.zip' -and $repRels -contains 'wrapped_tar.zip') 'all valid zip shapes recognized'
    $skipRels = @($scan.Skipped | ForEach-Object { $_.RelPath })
    Ok ($skipRels -contains 'empty.zip' -and $skipRels -contains 'corrupt.zip' -and $skipRels -contains 'unrelated.zip' -and $skipRels -contains 'meta_only.zip' -and $skipRels -contains 'header_only.zip') 'all invalid zip shapes excluded'

    Write-Host '== 2. DisplayName clarity, deduplication, and ordering'
    $z20261115 = $scan.Reportable[0]
    Ok ($z20261115.RelPath -eq '20261115\front_perf_all.zip') ('newest work-date zip sorted first (' + $z20261115.RelPath + ')')
    $idxF = [Array]::IndexOf($repRels, '20261106\front_perf_all.zip')
    $idxB = [Array]::IndexOf($repRels, '20261106\back_perf_all.zip')
    Ok ($idxF -ge 0 -and $idxB -ge 0 -and $idxF -lt $idxB) 'within same work-date, front sorted before back'
    $zFront = $scan.Reportable[$idxF]
    $zBack = $scan.Reportable[$idxB]
    Ok ($zFront.TaskCount -eq 3) ('front_perf_all.zip deduplicated mid/current -> 3 tasks (got ' + $zFront.TaskCount + ')')
    Ok ($zBack.TaskCount -eq 2) ('back_perf_all.zip -> 2 tasks (got ' + $zBack.TaskCount + ')')
    Ok ($zFront.DisplayName.Contains('[20261106]') -and $zFront.DisplayName.Contains($FRONT) -and $zFront.DisplayName.Contains('sf-api(2)') -and $zFront.DisplayName.Contains('intra-web(1)') -and $zFront.DisplayName.Contains('front_perf_all.zip')) ('front display name is clear: ' + $zFront.DisplayName)
    Ok ($zBack.DisplayName.Contains('[20261106]') -and $zBack.DisplayName.Contains($BACK) -and $zBack.DisplayName.Contains('sf-api(1)') -and $zBack.DisplayName.Contains('intra-api(1)') -and $zBack.DisplayName.Contains('back_perf_all.zip')) ('back display name is clear: ' + $zBack.DisplayName)
    $uniqNames = @($scan.Reportable | ForEach-Object { $_.DisplayName } | Select-Object -Unique)
    Ok ($uniqNames.Count -eq $scan.Reportable.Count) 'all display names are unique'
    $zTsOnly = @($scan.Reportable | Where-Object { $_.RelPath -eq 'root_tsonly.zip' } | Select-Object -First 1)
    Ok ($zTsOnly[0].Tasks[0].Who.LogId -eq 'HEADER-ID') 'ZIP preview uses named metadata fields'
    Ok ($zTsOnly.Count -eq 1 -and $zTsOnly[0].Tasks.Count -eq 1 -and $zTsOnly[0].Tasks[0].Who.Stamp -eq '20261024_231145-20261024_231245' -and $zTsOnly[0].Tasks[0].Who.End -eq [DateTime]::new(2026, 10, 24, 23, 12, 45)) 'zip inspection populates Who.End and start-end Stamp from cpu_sched.csv'

    Write-Host '== 3. Multi-zip aggregation (front + back)'
    $agg = Get-SelectionAggregate @($zFront, $zBack) $false
    Ok ($agg.TaskCount -eq 5) ('combined front + back = 5 tasks (got ' + $agg.TaskCount + ')')
    Ok (($agg.AvailableServices -join ',') -eq 'intra-web,intra-api,sf-api') ('available services in order: ' + ($agg.AvailableServices -join ','))
    Ok ($agg.ServiceCounts['sf-api'] -eq 3 -and $agg.ServiceCounts['intra-web'] -eq 1 -and $agg.ServiceCounts['intra-api'] -eq 1) 'per-service task counts accurate across front + back'
    Ok ($null -ne $agg.MinDt -and $null -ne $agg.MaxDt -and $agg.MinDt -lt $agg.MaxDt) ('combined period computed: ' + $agg.PeriodText)

    Write-Host '== 4. Validation of all 6 interactive options (Test-InteractiveOptions)'
    $minD = [DateTime]::new(2026, 10, 24, 23, 11, 45)
    $maxD = [DateTime]::new(2026, 10, 24, 23, 14, 15)

    # 4a. Default valid
    $v1 = Test-InteractiveOptions @('intra-web', 'sf-api') @('intra-web', 'sf-api') 0 $false '' 200000 $true $true $false '' '' $minD $maxD
    Ok ($v1.Valid -and $v1.Options.Service.Count -eq 0 -and $v1.Options.LatestPerService -eq 0 -and $v1.Options.MaxRows -eq 200000 -and -not $v1.Options.NoItemGuide -and -not $v1.Options.NoRecommendedMetrics -and $v1.Options.From -eq '' -and $v1.Options.To -eq '') 'all defaults valid (all available services -> empty -Service filter)'

    # 4b. Subset services + LatestPerService + increased MaxRows (with commas / full-width) + NoItemGuide + NoRecommendedMetrics + From/To
    $fwRows = (U 0xFF13, 0xFF15, 0xFF10, 0xFF0C, 0xFF10, 0xFF10, 0xFF10)  # full-width 350,000
    $fwFrom = (U 0xFF12, 0xFF10, 0xFF12, 0xFF16, 0xFF0D, 0xFF11, 0xFF10, 0xFF0D, 0xFF12, 0xFF14, 0x3000, 0xFF12, 0xFF13, 0xFF1A, 0xFF11, 0xFF12)
    $v2 = Test-InteractiveOptions @('intra-web', 'intra-api', 'sf-api') @('intra-api', 'sf-api') 6 $true $fwRows 200000 $false $false $true $fwFrom '2026-10-24 23:14:00' $minD $maxD
    Ok ($v2.Valid -and ($v2.Options.Service -join ',') -eq 'intra-api,sf-api' -and $v2.Options.LatestPerService -eq 6 -and $v2.Options.MaxRows -eq 350000 -and $v2.Options.NoItemGuide -and $v2.Options.NoRecommendedMetrics -and $v2.Options.From -eq '2026-10-24 23:12' -and $v2.Options.To -eq '2026-10-24 23:14:00' -and $v2.OutOfRangeWarning -eq '') 'custom valid options with full-width normalization'

    # 4c. From-only and To-only allowed
    $v3 = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $false '' 200000 $true $true $true '2026-10-24 23:12:00' '' $minD $maxD
    $v4 = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $false '' 200000 $true $true $true '' '2026-10-24 23:13:00' $minD $maxD
    Ok ($v3.Valid -and $v3.Options.From -eq '2026-10-24 23:12:00' -and $v3.Options.To -eq '') 'From-only time range allowed'
    Ok ($v4.Valid -and $v4.Options.From -eq '' -and $v4.Options.To -eq '2026-10-24 23:13:00') 'To-only time range allowed'

    # 4d. Negative & boundary tests
    $badSvc = Test-InteractiveOptions @('intra-web', 'sf-api') @() 0 $false '' 200000 $true $true $false '' '' $minD $maxD
    Ok (-not $badSvc.Valid -and $badSvc.FocusField -eq 'Service') '0 checked services rejected when known services exist'
    $unkOnly = Test-InteractiveOptions @() @() 0 $false '' 200000 $true $true $false '' '' $minD $maxD
    Ok ($unkOnly.Valid -and $unkOnly.Options.Service.Count -eq 0) 'unknown-service-only zip allowed without service selection'

    $badRowsEq = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $true '200000' 200000 $true $true $false '' '' $minD $maxD
    $badRowsHi = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $true '1048571' 200000 $true $true $false '' '' $minD $maxD
    $badRowsTxt = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $true 'abc' 200000 $true $true $false '' '' $minD $maxD
    $badRowsBig = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $true '999999999999' 200000 $true $true $false '' '' $minD $maxD
    $okRowsMax = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $true '1048570' 200000 $true $true $false '' '' $minD $maxD
    $okRowsMin = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $true '200001' 200000 $true $true $false '' '' $minD $maxD
    Ok (-not $badRowsEq.Valid -and $badRowsEq.FocusField -eq 'MaxRows') 'MaxRows increase with 200000 rejected'
    Ok (-not $badRowsHi.Valid -and $badRowsHi.FocusField -eq 'MaxRows') 'MaxRows increase above Excel limit (1048571) rejected'
    Ok (-not $badRowsTxt.Valid -and $badRowsTxt.FocusField -eq 'MaxRows') 'MaxRows non-numeric rejected'
    Ok (-not $badRowsBig.Valid -and $badRowsBig.FocusField -eq 'MaxRows') 'MaxRows Int32 overflow rejected safely'
    Ok ($okRowsMax.Valid -and $okRowsMax.Options.MaxRows -eq 1048570) 'MaxRows boundary 1048570 accepted'
    Ok ($okRowsMin.Valid -and $okRowsMin.Options.MaxRows -eq 200001) 'MaxRows boundary 200001 accepted'

    $badTimeEmpty = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $false '' 200000 $true $true $true '' '' $minD $maxD
    $badTimeFrom = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $false '' 200000 $true $true $true 'not-a-date' '' $minD $maxD
    $badTimeTo = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $false '' 200000 $true $true $true '' '2026-13-45 99:99' $minD $maxD
    $badTimeOrder = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $false '' 200000 $true $true $true '2026-10-24 23:14:00' '2026-10-24 23:12:00' $minD $maxD
    $outRange = Test-InteractiveOptions @('sf-api') @('sf-api') 0 $false '' 200000 $true $true $true '2026-11-01 00:00:00' '2026-11-01 01:00:00' $minD $maxD
    Ok (-not $badTimeEmpty.Valid -and $badTimeEmpty.FocusField -eq 'From') 'time range enabled with both empty rejected'
    Ok (-not $badTimeFrom.Valid -and $badTimeFrom.FocusField -eq 'From') 'invalid -From rejected'
    Ok (-not $badTimeTo.Valid -and $badTimeTo.FocusField -eq 'To') 'invalid -To rejected'
    Ok (-not $badTimeOrder.Valid -and $badTimeOrder.FocusField -eq 'From') '-From > -To rejected'
    Ok ($outRange.Valid -and $outRange.OutOfRangeWarning -ne '') 'out-of-range time triggers warning while remaining overridable'

    # 4e. ChartTimeUnit validation (auto / 1h / 3h / 6h / 12h + invalid)
    $cuOk = $true
    foreach ($cu in @('auto', '1h', '3h', '6h', '12h')) {
        $vc = Test-InteractiveOptions @('sf-api') @('sf-api') 6 $false '' 200000 $false $false $false '' '' $minD $maxD $cu
        if (-not $vc.Valid -or $vc.Options.ChartTimeUnit -ne $cu) { $cuOk = $false }
    }
    Ok $cuOk 'Test-InteractiveOptions accepts auto / 1h / 3h / 6h / 12h ChartTimeUnit'
    $badCu = Test-InteractiveOptions @('sf-api') @('sf-api') 6 $false '' 200000 $false $false $false '' '' $minD $maxD '2h'
    Ok (-not $badCu.Valid -and $badCu.FocusField -eq 'ChartTimeUnit') 'invalid ChartTimeUnit (2h) rejected with FocusField=ChartTimeUnit'

    Write-Host '== 5. WinForms dialog construction & control interaction (no blocking)'
    Initialize-WinForms
    function Test-CtrlInForm($form, $ctrl) {
        $pt = $form.PointToClient($ctrl.Parent.PointToScreen($ctrl.Location))
        return ($pt.X -ge 0 -and $pt.Y -ge 0 -and ($pt.X + $ctrl.Width) -le $form.ClientSize.Width -and ($pt.Y + $ctrl.Height) -le $form.ClientSize.Height)
    }
    $ctx1 = New-ZipSelectForm $scan.Reportable $scan.Skipped $inDir @() $false
    try {
        $ctx1.Form.Opacity = 0; $ctx1.Form.ShowInTaskbar = $false; $ctx1.Form.TopMost = $false
        $ctx1.Form.Show(); [System.Windows.Forms.Application]::DoEvents()
        Ok ((Test-CtrlInForm $ctx1.Form $ctx1.BtnAll) -and (Test-CtrlInForm $ctx1.Form $ctx1.BtnNone) -and (Test-CtrlInForm $ctx1.Form $ctx1.BtnNext) -and (Test-CtrlInForm $ctx1.Form $ctx1.BtnCancel)) 'Step 1 all footer buttons rendered inside client bounds'
        Ok ($ctx1.ListView.Items.Count -eq 5) 'Step 1 ListView populated with 5 reportable zips'
        Ok (-not $ctx1.BtnNext.Enabled) 'Step 1 Next button disabled when 0 zips checked'
        $ctx1.BtnAll.PerformClick(); [System.Windows.Forms.Application]::DoEvents()
        Ok ($ctx1.ListView.CheckedItems.Count -eq 5 -and $ctx1.BtnNext.Enabled) 'Step 1 Select All checks all 5 and enables Next'
        $ctx1.BtnNone.PerformClick(); [System.Windows.Forms.Application]::DoEvents()
        Ok ($ctx1.ListView.CheckedItems.Count -eq 0 -and -not $ctx1.BtnNext.Enabled) 'Step 1 Clear All unchecks all and disables Next'
        $ctx1.ListView.Items[$idxF].Checked = $true
        $ctx1.ListView.Items[$idxB].Checked = $true
        [System.Windows.Forms.Application]::DoEvents()
        $sel1 = @(& $ctx1.GetSelected $ctx1)
        Ok ($sel1.Count -eq 2 -and $ctx1.BtnNext.Enabled) 'Step 1 multi-select returns 2 checked zip objects'
    } finally { $ctx1.Form.Close(); $ctx1.Form.Dispose() }

    # Single-zip auto-check behavior
    $ctx1Single = New-ZipSelectForm @($zFront) @() $inDir @() $false
    try {
        $ctx1Single.Form.Opacity = 0; $ctx1Single.Form.ShowInTaskbar = $false; $ctx1Single.Form.TopMost = $false
        $ctx1Single.Form.Show(); [System.Windows.Forms.Application]::DoEvents()
        Ok ($ctx1Single.ListView.CheckedItems.Count -eq 1 -and $ctx1Single.BtnNext.Enabled) 'Step 1 pre-checks when only 1 reportable zip exists'
    } finally { $ctx1Single.Form.Close(); $ctx1Single.Form.Dispose() }

    # Step 2 Initial state helper tests (interactive defaults & CLI overrides)
    $stDef = New-InteractiveInitialState @{} @() 0 200000 $false $false '' ''
    Ok ($stDef.LatestPerService -eq 6 -and -not $stDef.CreateItemGuide -and -not $stDef.IncludeRecommendedMetrics -and -not $stDef.IncreaseMaxRows -and -not $stDef.SpecifyTimeRange -and $stDef.ChartTimeUnit -eq 'auto') 'New-InteractiveInitialState defaults: LatestPerService=6, CreateItemGuide=false, IncludeRecommendedMetrics=false, ChartTimeUnit=auto'
    $stOvr = New-InteractiveInitialState @{ LatestPerService = 0; NoItemGuide = $false; NoRecommendedMetrics = $false; ChartTimeUnit = '6h' } @('sf-api') 0 300000 $false $false '2026-10-24 23:12' '' '6h'
    Ok ($stOvr.LatestPerService -eq 0 -and $stOvr.CreateItemGuide -and $stOvr.IncludeRecommendedMetrics -and $stOvr.IncreaseMaxRows -and $stOvr.MaxRowsText -eq '300000' -and $stOvr.SpecifyTimeRange -and ($stOvr.SelectedServices -join ',') -eq 'sf-api' -and $stOvr.ChartTimeUnit -eq '6h') 'New-InteractiveInitialState respects explicit CLI overrides (LatestPerService=0, NoItemGuide:$false, NoRecommendedMetrics:$false, ChartTimeUnit=6h)'
    $stOvr2 = New-InteractiveInitialState @{ LatestPerService = 12; NoItemGuide = $true; NoRecommendedMetrics = $true } @() 12 200000 $true $true '' ''
    Ok ($stOvr2.LatestPerService -eq 12 -and -not $stOvr2.CreateItemGuide -and -not $stOvr2.IncludeRecommendedMetrics -and $stOvr2.ChartTimeUnit -eq 'auto') 'New-InteractiveInitialState respects explicit LatestPerService=12 and true switches'

    # Step 2 Options Form (default interactive initial state)
    $initState = New-InteractiveInitialState @{} @() 0 200000 $false $false '' ''
    $outDirPreview = Join-Path $work 'sandbox\output'
    $ctx2 = New-ReportOptionsForm @($zFront, $zBack) $agg $initState $outDirPreview $false
    try {
        $ctx2.Form.Opacity = 0; $ctx2.Form.ShowInTaskbar = $false; $ctx2.Form.TopMost = $false
        $ctx2.Form.Show(); [System.Windows.Forms.Application]::DoEvents()
        Ok ((Test-CtrlInForm $ctx2.Form $ctx2.BtnBack) -and (Test-CtrlInForm $ctx2.Form $ctx2.BtnRun) -and (Test-CtrlInForm $ctx2.Form $ctx2.BtnCancel)) 'Step 2 all footer buttons rendered inside client bounds'
        Ok ($ctx2.NumLatest.Value -eq 6) ('Step 2 LatestPerService defaults to 6 (got ' + $ctx2.NumLatest.Value + ')')
        Ok ($ctx2.LblLatestNote.Text.Contains($TASK_CNT) -and $ctx2.LblLatestNote.Text.Contains('6') -and $ctx2.LblLatestNote.Text.Contains($INIT_SEL) -and $ctx2.LblLatestNote.Text.Contains($SIX_ITEMS)) 'Step 2 LatestPerService note explains why 6 is initially selected'
        Ok ($ctx2.LblLatestHint.Text.Contains($DEFAULT_LBL) -and $ctx2.LblLatestHint.Text.Contains($SIX_ITEMS)) 'Step 2 LatestPerService hint indicates default 6 items'
        Ok ($ctx2.RbGuideNo.Checked -and -not $ctx2.RbGuideYes.Checked -and $ctx2.RbGuideNo.Text.Contains($DEFAULT_LBL) -and -not $ctx2.RbGuideYes.Text.Contains($DEFAULT_LBL)) 'Step 2 ItemGuide defaults to Do Not Create with default label'
        Ok ($ctx2.RbRecNo.Checked -and -not $ctx2.RbRecYes.Checked -and $ctx2.RbRecNo.Text.Contains($DEFAULT_LBL) -and -not $ctx2.RbRecYes.Text.Contains($DEFAULT_LBL)) 'Step 2 RecommendedMetrics defaults to Do Not Output with default label'
        $resDef = & $ctx2.ValidateAndCollect $ctx2
        Ok ($resDef.Valid -and $resDef.Options.LatestPerService -eq 6 -and $resDef.Options.NoItemGuide -and $resDef.Options.NoRecommendedMetrics -and $resDef.Options.MaxRows -eq 200000 -and $resDef.Options.Service.Count -eq 0) 'Step 2 untouched default form yields LatestPerService=6, NoItemGuide=true, NoRecommendedMetrics=true'
        $ctx2.NumLatest.Value = 0
        $ctx2.RbGuideYes.Checked = $true
        $ctx2.RbRecYes.Checked = $true
        [System.Windows.Forms.Application]::DoEvents()
        $resAlt = & $ctx2.ValidateAndCollect $ctx2
        Ok ($resAlt.Valid -and $resAlt.Options.LatestPerService -eq 0 -and -not $resAlt.Options.NoItemGuide -and -not $resAlt.Options.NoRecommendedMetrics) 'Step 2 toggling to 0 / Create Guide / Output Recommended Metrics works'
        Ok ($ctx2.SvcChecks['intra-web'].Enabled -and $ctx2.SvcChecks['intra-web'].Checked) 'Step 2 intra-web enabled & checked'
        Ok ($ctx2.SvcChecks['intra-api'].Enabled -and $ctx2.SvcChecks['intra-api'].Checked) 'Step 2 intra-api enabled & checked'
        Ok (-not $ctx2.SvcChecks['inter-api'].Enabled -and -not $ctx2.SvcChecks['inter-api'].Checked) 'Step 2 absent inter-api disabled & unchecked'
        Ok ($ctx2.SvcChecks['sf-api'].Enabled -and $ctx2.SvcChecks['sf-api'].Checked) 'Step 2 sf-api enabled & checked'
        $ctx2.BtnSvcNone.PerformClick(); [System.Windows.Forms.Application]::DoEvents()
        Ok (-not $ctx2.SvcChecks['intra-web'].Checked -and -not $ctx2.SvcChecks['sf-api'].Checked) 'Step 2 Service Clear All unchecks all'
        $ctx2.BtnSvcAll.PerformClick(); [System.Windows.Forms.Application]::DoEvents()
        Ok ($ctx2.SvcChecks['intra-web'].Checked -and $ctx2.SvcChecks['sf-api'].Checked -and -not $ctx2.SvcChecks['inter-api'].Checked) 'Step 2 Service Select All checks only available services'
        Ok (-not $ctx2.TxtMaxRows.Enabled) 'Step 2 MaxRows textbox initially disabled'
        $ctx2.RbMaxIncrease.Checked = $true; [System.Windows.Forms.Application]::DoEvents()
        Ok ($ctx2.TxtMaxRows.Enabled) 'Step 2 MaxRows textbox enables when Increase selected'
        $ctx2.TxtMaxRows.Text = '400000'
        $ctx2.NumLatest.Value = 2
        $ctx2.SvcChecks['intra-web'].Checked = $false
        $ctx2.RbGuideNo.Checked = $true
        $ctx2.RbRecNo.Checked = $true
        Ok (-not $ctx2.TxtFrom.Enabled -and -not $ctx2.TxtTo.Enabled) 'Step 2 From/To initially disabled'
        $ctx2.RbTimeRange.Checked = $true; [System.Windows.Forms.Application]::DoEvents()
        Ok ($ctx2.TxtFrom.Enabled -and $ctx2.TxtTo.Enabled -and $ctx2.TxtFrom.Text -ne '' -and $ctx2.TxtTo.Text -ne '') 'Step 2 From/To enable and auto-fill detected data period'
        $ctx2.BtnClearTime.PerformClick(); [System.Windows.Forms.Application]::DoEvents()
        Ok ($ctx2.TxtFrom.Text -eq '' -and $ctx2.TxtTo.Text -eq '') 'Step 2 Clear Time clears From/To'
        $ctx2.BtnFillTime.PerformClick(); [System.Windows.Forms.Application]::DoEvents()
        Ok ($ctx2.TxtFrom.Text -ne '' -and $ctx2.TxtTo.Text -ne '') 'Step 2 Fill Time restores detected period'
        Ok ($ctx2.ChartUnitRadios['auto'].Checked -and $ctx2.ChartUnitRadios.Count -eq 5) 'Step 2 ChartTimeUnit defaults to auto with 5 options (auto/1h/3h/6h/12h)'
        $unitClickOk = $true
        foreach ($uk in @('1h', '3h', '6h', '12h')) {
            $ctx2.ChartUnitRadios[$uk].Checked = $true; [System.Windows.Forms.Application]::DoEvents()
            $ru = & $ctx2.ValidateAndCollect $ctx2
            if (-not $ru.Valid -or $ru.Options.ChartTimeUnit -ne $uk) { $unitClickOk = $false }
        }
        Ok $unitClickOk 'Step 2 switching ChartTimeUnit radio buttons (1h/3h/6h/12h) collects matching option'
        Ok ($ctx2.PoolRadios['auto'].Checked) 'Step 2 no-tx-separate-pool defaults to the CSV setting'
        foreach ($mode in @('true', 'false')) {
            $ctx2.PoolRadios[$mode].Checked = $true
            $poolResult = & $ctx2.ValidateAndCollect $ctx2
            $saved = & $ctx2.CaptureState $ctx2
            Ok ($poolResult.Valid -and $poolResult.Options.NoTxSeparatePool -eq $mode -and $saved.NoTxSeparatePool -eq $mode) "Step 2 validates and saves no-tx-separate-pool=$mode"
        }
        $ctx2.ChartUnitRadios['3h'].Checked = $true; [System.Windows.Forms.Application]::DoEvents()
        $res2 = & $ctx2.ValidateAndCollect $ctx2
        Ok ($res2.Valid -and $res2.Options.LatestPerService -eq 2 -and ($res2.Options.Service -join ',') -eq 'intra-api,sf-api' -and $res2.Options.MaxRows -eq 400000 -and $res2.Options.NoItemGuide -and $res2.Options.NoRecommendedMetrics -and $res2.Options.From -ne '' -and $res2.Options.To -ne '' -and $res2.Options.ChartTimeUnit -eq '3h') 'Step 2 ValidateAndCollect returns all 7 configured options accurately'
    } finally { $ctx2.Form.Close(); $ctx2.Form.Dispose() }

    # Step 2 Options Form with empty state hashtable falls back safely to defaults
    $ctx2Empty = New-ReportOptionsForm @($zFront, $zBack) $agg @{} $outDirPreview $false
    try {
        Ok ($ctx2Empty.NumLatest.Value -eq 6 -and $ctx2Empty.RbGuideNo.Checked -and $ctx2Empty.RbRecNo.Checked -and $ctx2Empty.ChartUnitRadios['auto'].Checked) 'Step 2 empty state falls back to LatestPerService=6, NoItemGuide, NoRecommendedMetrics, ChartTimeUnit=auto'
    } finally { $ctx2Empty.Form.Dispose() }

    Write-Host '== 5b. Premise (configuration assumed for evaluations): parsing, validation, lookup and dialog group 9'
    $UNITS = U 0x30E6, 0x30CB, 0x30C3, 0x30C8
    $cvU = ConvertFrom-PremiseValue ('3800' + $UNITS) 'cpu'
    $cvG = ConvertFrom-PremiseValue '8GiB' 'mem'
    $cvH = ConvertFrom-PremiseValue '5g' 'heap'
    $cvM = ConvertFrom-PremiseValue '5460m' 'heap'
    $cvS = ConvertFrom-PremiseValue ' 1.5 vCPU ' 'cpu'
    $cvFw = ConvertFrom-PremiseValue ([string][char]0xFF16 + [char]0xFF47) 'heap'
    $cvE = ConvertFrom-PremiseValue '' 'mem'
    $cvX = ConvertFrom-PremiseValue 'x' 'cpu'
    $cvBad = ConvertFrom-PremiseValue '8GiB' 'cpu'
    Ok ($cvU.Ok -and [Math]::Abs($cvU.Value - 3800 / 1024) -lt 1e-9 -and $cvG.Value -eq 8192 -and $cvH.Value -eq 5120 -and $cvM.Value -eq 5460 -and $cvS.Value -eq 1.5 -and $cvFw.Value -eq 6144) 'ConvertFrom-PremiseValue: units (3800 units, 8GiB, 5g, 5460m, 1.5 vCPU, full-width 6g)'
    Ok ($cvE.Ok -and $null -eq $cvE.Value -and -not $cvX.Ok -and -not $cvBad.Ok) 'ConvertFrom-PremiseValue: blank = no premise, invalid text and memory unit on cpu are rejected'
    $pDef = New-DefaultPremise
    $pf = Get-PremiseFor $pDef 'sf-api' 'front'
    $pb = Get-PremiseFor $pDef 'intra-web' 'back'
    Ok ($pf.TaskCpu -eq 8 -and $pf.TaskMem -eq 20480 -and $pf.Cpu -eq 3.711 -and $pf.Mem -eq 8192 -and $pf.Xms -eq 5460 -and $pf.Xmx -eq 5460 -and $pf.OtherUnits -eq 3800 -and $pf.OtherMem -eq 8192) 'Get-PremiseFor sf-api front: task 8 vCPU / 20480 MiB, 3.711 vCPU / 8192 MiB, -Xms5460m -Xmx5460m, other container 3800 units / 8192 MiB'
    Ok ($pb.TaskCpu -eq 4 -and $pb.TaskMem -eq 16384 -and $pb.Cpu -eq 0.996 -and $pb.Mem -eq 6144 -and $pb.Xmx -eq 4096 -and $pb.OtherUnits -eq 1020) 'Get-PremiseFor intra-web back: task 4 vCPU / 16384 MiB, 0.996 vCPU / 6144 MiB, -Xmx4096m, other container 1020 units'
    Ok ($null -eq (Get-PremiseFor $pDef 'other-svc' 'front') -and $null -eq (Get-PremiseFor $pDef 'sf-api' '') -and $null -eq (Get-PremiseFor (New-DisabledPremise) 'sf-api' 'front')) 'Get-PremiseFor returns nothing for unknown service / container and for a disabled premise'
    $ptDef = ConvertTo-PremiseText $pDef
    $tvDef = Test-PremiseInput $ptDef
    Ok ($tvDef.Valid -and $tvDef.Premise.Enabled -and -not $tvDef.Premise.Edited -and $tvDef.Premise.LbAlgorithm -eq 'round_robin' -and $tvDef.Premise.RdsProxy -and $tvDef.Premise.ProxyShared -and $tvDef.Premise.GlobalDb -and $tvDef.Premise.WriterAz -eq 'AZ3' -and $tvDef.Premise.SecondaryRegion -eq 'ap-northeast-3') 'Test-PremiseInput accepts the defaults unchanged (round robin, RDS Proxy shared, global DB, writer AZ3)'
    $ptBad = ConvertTo-PremiseText $pDef; $ptBad.Services['intra-api']['FrontXms'] = '6g'
    $tvXms = Test-PremiseInput $ptBad
    $ptBad = ConvertTo-PremiseText $pDef; $ptBad.Services['intra-api']['FrontCpu'] = '9'
    $tvCpu = Test-PremiseInput $ptBad
    $ptBad = ConvertTo-PremiseText $pDef; $ptBad.Services['intra-api']['BackCpu'] = '4.5'
    $tvSum = Test-PremiseInput $ptBad
    $ptBad = ConvertTo-PremiseText $pDef; $ptBad.Services['inter-api']['BackXmx'] = '6g'
    $tvMem = Test-PremiseInput $ptBad
    Ok (-not $tvXms.Valid -and $tvXms.FocusField -eq 'Premise:intra-api.FrontXms' -and -not $tvCpu.Valid -and $tvCpu.FocusField -eq 'Premise:intra-api.FrontCpu' -and -not $tvSum.Valid -and $tvSum.FocusField -eq 'Premise:intra-api.BackCpu' -and -not $tvMem.Valid -and $tvMem.FocusField -eq 'Premise:inter-api.BackXmx') 'Test-PremiseInput rejects -Xms > -Xmx, container > task, front + back > task, -Xmx >= container memory (with the field to focus)'
    $ptBlank = ConvertTo-PremiseText $pDef; $ptBlank.Services['sf-api']['BackCpu'] = ''
    $tvBlank = Test-PremiseInput $ptBlank
    $pbBlank = Get-PremiseFor $tvBlank.Premise 'sf-api' 'back'
    $pfBlank = Get-PremiseFor $tvBlank.Premise 'sf-api' 'front'
    Ok ($tvBlank.Valid -and $tvBlank.Premise.Edited -and $null -eq $pbBlank.Cpu -and $null -eq $pfBlank.OtherUnits -and $pfBlank.OtherMem -eq 8192) 'Test-PremiseInput: a blank value means no premise for that value (and the other container total becomes unknown)'
    $ptOff = ConvertTo-PremiseText $pDef; $ptOff.Enabled = $false
    $tvOff = Test-PremiseInput $ptOff
    Ok ($tvOff.Valid -and -not $tvOff.Premise.Enabled) 'Test-PremiseInput with Enabled = false returns a disabled premise'
    $vNoPre = Test-InteractiveOptions @('sf-api') @('sf-api') 6 $false '' 200000 $false $false $false '' '' $minD $maxD
    Ok ($vNoPre.Valid -and $vNoPre.Options.Premise.Enabled -and -not $vNoPre.Options.Premise.Edited) 'Test-InteractiveOptions without premise text returns the default premise'
    $stPre = New-InteractiveInitialState @{} @() 0 200000 $false $false '' ''
    $stPreOff = New-InteractiveInitialState @{ NoPremise = $true } @() 0 200000 $false $false '' '' 'auto' 'auto' $true
    Ok ($stPre.PremiseText.Enabled -and $stPre.PremiseText.Services['intra-api']['TaskCpu'] -eq '8' -and -not $stPreOff.PremiseText.Enabled) 'New-InteractiveInitialState: premise shown by default, unchecked with -NoPremise'

    $ctxP = New-ReportOptionsForm @($zFront, $zBack) $agg $stPre $outDirPreview $false
    try {
        $ctxP.Form.Opacity = 0; $ctxP.Form.ShowInTaskbar = $false; $ctxP.Form.TopMost = $false
        $ctxP.Form.Show(); [System.Windows.Forms.Application]::DoEvents()
        Ok ((Test-CtrlInForm $ctxP.Form $ctxP.BtnRun) -and (Test-CtrlInForm $ctxP.Form $ctxP.BtnCancel)) 'Step 2 (premise) footer buttons still inside the client area'
        Ok ($ctxP.PreEnabled.Checked -and $ctxP.PreCtl['intra-api.TaskCpu'].Text -eq '8' -and $ctxP.PreCtl['intra-api.TaskMem'].Text -eq '20480' -and $ctxP.PreCtl['intra-api.FrontCpu'].Text -eq '3.711' -and $ctxP.PreCtl['intra-api.FrontMem'].Text -eq '8192' -and $ctxP.PreCtl['intra-api.FrontXms'].Text -eq '5460m' -and $ctxP.PreCtl['sf-api.BackXmx'].Text -eq '5460m') 'Step 2 group 9 shows the intra-api / sf-api defaults (8 vCPU / 20480 MiB, 3.711 vCPU / 8192 MiB, 5460m)'
        Ok ($ctxP.PreCtl['inter-api.TaskCpu'].Text -eq '4' -and $ctxP.PreCtl['intra-web.TaskMem'].Text -eq '16384' -and $ctxP.PreCtl['intra-web.FrontCpu'].Text -eq '0.996' -and $ctxP.PreCtl['intra-web.BackMem'].Text -eq '6144' -and $ctxP.PreCtl['inter-api.BackXms'].Text -eq '4096m') 'Step 2 group 9 shows the inter-api / intra-web defaults (4 vCPU / 16384 MiB, 0.996 vCPU / 6144 MiB, 4096m)'
        Ok ($ctxP.PreCtl['LbAlgorithm'].SelectedIndex -eq 0 -and $ctxP.PreAz.Checked -and $ctxP.PreHeap.Checked -and $ctxP.PreProxy.Checked -and $ctxP.PreShared.Checked -and $ctxP.PreGlobal.Checked -and $ctxP.PreCtl['PrimaryRegion'].Text -eq 'ap-northeast-1' -and $ctxP.PreCtl['WriterAz'].Text -eq 'AZ3' -and $ctxP.PreCtl['ReaderAzs'].Text -eq 'AZ1, AZ4' -and $ctxP.PreCtl['SecondaryRegion'].Text -eq 'ap-northeast-3') 'Step 2 group 9 shows round robin + AZ balancing, -Xms/-Xmx, RDS Proxy shared, global DB (ap-northeast-1 writer AZ3 / readers AZ1, AZ4 / ap-northeast-3)'
        $rP0 = & $ctxP.ValidateAndCollect $ctxP
        Ok ($rP0.Valid -and $rP0.Options.Premise.Enabled -and -not $rP0.Options.Premise.Edited -and $rP0.Options.Premise.Services['intra-api'].Front.Cpu -eq 3.711) 'Step 2 untouched premise is collected as the default (not edited)'
        $ctxP.PreCtl['sf-api.BackXmx'].Text = ([string][char]0xFF16 + [char]0xFF47)
        $ctxP.PreCtl['sf-api.BackMem'].Text = '10GiB'
        $ctxP.PreCtl['sf-api.TaskMem'].Text = '24GiB'
        $ctxP.PreCtl['LbAlgorithm'].SelectedIndex = 1
        $ctxP.PreCtl['WriterAz'].Text = 'AZ1'
        $rP1 = & $ctxP.ValidateAndCollect $ctxP
        $sfB = $rP1.Options.Premise.Services['sf-api']
        Ok ($rP1.Valid -and $rP1.Options.Premise.Edited -and $sfB.Back.Xmx -eq 6144 -and $sfB.Back.Mem -eq 10240 -and $sfB.TaskMem -eq 24576 -and $rP1.Options.Premise.LbAlgorithm -eq 'least_outstanding_requests' -and $rP1.Options.Premise.WriterAz -eq 'AZ1') 'Step 2 edited premise values are used (full-width 6g, 10GiB, 24GiB, LOR, writer AZ1)'
        $ctxP.PreCtl['sf-api.BackXmx'].Text = '12g'
        $rP2 = & $ctxP.ValidateAndCollect $ctxP
        Ok (-not $rP2.Valid -and $rP2.FocusField -eq 'Premise:sf-api.BackXmx') 'Step 2 premise validation error points at the field (-Xmx >= container memory)'
        $ctxP.PreReset.PerformClick(); [System.Windows.Forms.Application]::DoEvents()
        $rP3 = & $ctxP.ValidateAndCollect $ctxP
        Ok ($ctxP.PreCtl['sf-api.BackXmx'].Text -eq '5460m' -and $ctxP.PreCtl['sf-api.BackMem'].Text -eq '8192' -and $ctxP.PreCtl['LbAlgorithm'].SelectedIndex -eq 0 -and $rP3.Valid -and -not $rP3.Options.Premise.Edited) 'Step 2 Reset restores the default premise'
        $ctxP.PreProxy.Checked = $false; [System.Windows.Forms.Application]::DoEvents()
        Ok (-not $ctxP.PreShared.Enabled) 'Step 2 shared-endpoint box is disabled without RDS Proxy'
        $ctxP.PreGlobal.Checked = $false; [System.Windows.Forms.Application]::DoEvents()
        Ok (-not $ctxP.PreCtl['SecondaryRegion'].Enabled -and -not $ctxP.PreCtl['SecondaryInst'].Enabled) 'Step 2 secondary region boxes are disabled without a global database'
        $stBack = & $ctxP.CaptureState $ctxP
        $ctxP.PreEnabled.Checked = $false; [System.Windows.Forms.Application]::DoEvents()
        Ok (-not $ctxP.PreCtl['intra-api.TaskCpu'].Enabled -and -not $ctxP.PreReset.Enabled -and -not $ctxP.PreProxy.Enabled) 'Step 2 unchecking the premise disables its inputs'
        $rP4 = & $ctxP.ValidateAndCollect $ctxP
        Ok ($rP4.Valid -and -not $rP4.Options.Premise.Enabled) 'Step 2 unchecked premise yields a disabled premise'
    } finally { $ctxP.Form.Close(); $ctxP.Form.Dispose() }
    $ctxPB = New-ReportOptionsForm @($zFront, $zBack) $agg $stBack $outDirPreview $false
    try {
        Ok ($ctxPB.PreEnabled.Checked -and -not $ctxPB.PreProxy.Checked -and -not $ctxPB.PreShared.Enabled -and -not $ctxPB.PreGlobal.Checked) 'Step 2 premise state survives Back (rebuilt form keeps RDS Proxy / global DB choices)'
    } finally { $ctxPB.Form.Dispose() }

    Write-Host '== 5b2. Memory leak guide (-MemoryLeakGuide): options, initial state and dialog group 10'
    $vLk0 = Test-InteractiveOptions @('sf-api') @('sf-api') 6 $false '' 200000 $false $false $false '' '' $minD $maxD
    $vLk1 = Test-InteractiveOptions @('sf-api') @('sf-api') 6 $false '' 200000 $false $false $false '' '' $minD $maxD 'auto' 'auto' $null $true
    Ok ($vLk0.Valid -and $vLk0.Options.MemoryLeakGuide -eq $false -and $vLk1.Valid -and $vLk1.Options.MemoryLeakGuide -eq $true) 'Test-InteractiveOptions: MemoryLeakGuide is off by default and on when requested'
    $stLk0 = New-InteractiveInitialState @{} @() 0 200000 $false $false '' ''
    $stLk1 = New-InteractiveInitialState @{ MemoryLeakGuide = $true } @() 0 200000 $false $false '' '' 'auto' 'auto' $false $true
    Ok ($stLk0.MemoryLeakGuide -eq $false -and $stLk1.MemoryLeakGuide -eq $true) 'New-InteractiveInitialState: memory leak guide off by default, on with -MemoryLeakGuide'
    $ctxL = New-ReportOptionsForm @($zFront, $zBack) $agg $stLk0 $outDirPreview $false
    try {
        $ctxL.Form.Opacity = 0; $ctxL.Form.ShowInTaskbar = $false; $ctxL.Form.TopMost = $false
        $ctxL.Form.Show(); [System.Windows.Forms.Application]::DoEvents()
        $gLeak = $ctxL.RbLeakYes.Parent.Parent.Parent
        Ok ($gLeak -is [System.Windows.Forms.GroupBox] -and $gLeak.Text.StartsWith('10. ') -and $gLeak.Text.Contains('-MemoryLeakGuide')) 'Step 2 group 10 is the memory leak guide (-MemoryLeakGuide)'
        Ok ($ctxL.RbLeakNo.Checked -and -not $ctxL.RbLeakYes.Checked -and $ctxL.RbLeakNo.Text.Contains($DEFAULT_LBL) -and -not $ctxL.RbLeakYes.Text.Contains($DEFAULT_LBL)) 'Step 2 memory leak guide defaults to Do Not Add with default label'
        $lLeak = @($gLeak.Controls[0].Controls | Where-Object { $_ -is [System.Windows.Forms.Label] })[0]
        Ok ((Test-CtrlInForm $ctxL.Form $ctxL.BtnRun) -and $null -ne $lLeak -and $lLeak.Right -le $gLeak.ClientSize.Width) 'Step 2 (memory leak guide) footer buttons inside the client area and the group 10 text fits the group'
        $rL0 = & $ctxL.ValidateAndCollect $ctxL
        Ok ($rL0.Valid -and $rL0.Options.MemoryLeakGuide -eq $false) 'Step 2 untouched group 10 yields MemoryLeakGuide = false'
        $ctxL.RbLeakYes.Checked = $true
        $rL1 = & $ctxL.ValidateAndCollect $ctxL
        Ok ($rL1.Valid -and $rL1.Options.MemoryLeakGuide -eq $true) 'Step 2 choosing Add yields MemoryLeakGuide = true'
        $stLkBack = & $ctxL.CaptureState $ctxL
        Ok ($stLkBack.MemoryLeakGuide -eq $true) 'Step 2 captured state keeps the memory leak guide choice'
    } finally { $ctxL.Form.Close(); $ctxL.Form.Dispose() }
    $ctxLB = New-ReportOptionsForm @($zFront, $zBack) $agg $stLkBack $outDirPreview $false
    try {
        Ok ($ctxLB.RbLeakYes.Checked -and -not $ctxLB.RbLeakNo.Checked) 'Step 2 memory leak guide choice survives Back (rebuilt form)'
    } finally { $ctxLB.Form.Dispose() }

    Write-Host '== 5b3. Memory leak analysis (-MemoryLeakAnalysis): options, zip detection, initial state and dialog group 11'
    $vLa0 = Test-InteractiveOptions @('sf-api') @('sf-api') 6 $false '' 200000 $false $false $false '' '' $minD $maxD
    $vLa1 = Test-InteractiveOptions @('sf-api') @('sf-api') 6 $false '' 200000 $false $false $false '' '' $minD $maxD 'auto' 'auto' $null $false $true
    Ok ($vLa0.Valid -and $vLa0.Options.MemoryLeakAnalysis -eq $false -and $vLa1.Valid -and $vLa1.Options.MemoryLeakAnalysis -eq $true) 'Test-InteractiveOptions: MemoryLeakAnalysis is off by default and on when requested'
    $stLa0 = New-InteractiveInitialState @{} @() 0 200000 $false $false '' ''
    $stLa1 = New-InteractiveInitialState @{ MemoryLeakAnalysis = $true } @() 0 200000 $false $false '' '' 'auto' 'auto' $false $false $true
    Ok ($stLa0.MemoryLeakAnalysis -eq $false -and $stLa1.MemoryLeakAnalysis -eq $true) 'New-InteractiveInitialState: memory leak analysis off by default, on with -MemoryLeakAnalysis'
    Ok ($agg.LeakAnyTasks -eq 0 -and $agg.LeakHistoTasks -eq 0 -and $agg.LeakHprofTasks -eq 0) 'Get-SelectionAggregate reports 0 leak files for standard metric-only zips'
    # Build a zip containing 2 tasks: taskA has histogram + hprof, taskB has neither
    $leakStage = Join-Path $work 'stage_leak_zip'
    $pLeakA = Join-Path $leakStage 'front\logs\intra-web\mid\leaktask01\perf'
    $pLeakB = Join-Path $leakStage 'front\logs\intra-web\mid\leaktask02\perf'
    Copy-Perf $pLeakA 'front' 'intra-web' 'leaktask01'
    Copy-Perf $pLeakB 'front' 'intra-web' 'leaktask02'
    foreach ($pTmp in @($pLeakA, $pLeakB)) {
        foreach ($f in (Get-ChildItem -LiteralPath $pTmp)) { if ($SIX -notcontains $f.Name) { Remove-Item -LiteralPath $f.FullName -Recurse -Force } }
    }
    [IO.File]::WriteAllText((Join-Path $pLeakA 'before_heap_histogram_20261214_100000.txt'), " num     #instances         #bytes  class name`n-------------------------------------------------------`n   1:           100           4096  com.example.App`nTotal           100           4096`n", $Utf8NoBom)
    [IO.File]::WriteAllBytes((Join-Path $pLeakA 'heap_20261214_100500_after.hprof'), ([Text.Encoding]::ASCII.GetBytes("JAVA PROFILE 1.0.2") + [byte[]]@(0, 0, 0, 0, 8, 0, 0, 0, 0, 0, 0, 0, 0)))
    $leakZipPath = Join-Path $work 'leak_detect_test.zip'
    New-TestZip $leakStage $leakZipPath
    $zLeakInfo = Inspect-PerfZipFile $leakZipPath $work
    $aggLeak = Get-SelectionAggregate @($zLeakInfo)
    Ok ($aggLeak.LeakAnyTasks -eq 1 -and $aggLeak.LeakHistoTasks -eq 1 -and $aggLeak.LeakHprofTasks -eq 1) ('Get-SelectionAggregate detects histogram + hprof in 1 of 2 tasks (any=' + $aggLeak.LeakAnyTasks + ', histo=' + $aggLeak.LeakHistoTasks + ', hprof=' + $aggLeak.LeakHprofTasks + ')')
    $UNFOUND_LBL = U 0x672A, 0x691C, 0x51FA
    $ctxLA = New-ReportOptionsForm @($zLeakInfo) $aggLeak $stLa0 $outDirPreview $false
    try {
        $ctxLA.Form.Opacity = 0; $ctxLA.Form.ShowInTaskbar = $false; $ctxLA.Form.TopMost = $false
        $ctxLA.Form.Show(); [System.Windows.Forms.Application]::DoEvents()
        $gLeakAna = $ctxLA.RbLeakAnaYes.Parent.Parent.Parent
        Ok ($gLeakAna -is [System.Windows.Forms.GroupBox] -and $gLeakAna.Text.StartsWith('11. ') -and $gLeakAna.Text.Contains('-MemoryLeakAnalysis')) 'Step 2 group 11 is the memory leak analysis (-MemoryLeakAnalysis)'
        Ok ($ctxLA.RbLeakAnaNo.Checked -and -not $ctxLA.RbLeakAnaYes.Checked -and $ctxLA.RbLeakAnaNo.Text.Contains($DEFAULT_LBL) -and -not $ctxLA.RbLeakAnaYes.Text.Contains($DEFAULT_LBL)) 'Step 2 memory leak analysis defaults to Do Not Run with default label'
        $lLeakAna = @($gLeakAna.Controls[0].Controls | Where-Object { $_ -is [System.Windows.Forms.Label] })[0]
        Ok ((Test-CtrlInForm $ctxLA.Form $ctxLA.BtnRun) -and $null -ne $lLeakAna -and $lLeakAna.Right -le $gLeakAna.ClientSize.Width) 'Step 2 (memory leak analysis) footer buttons inside client area and group 11 label fits the group'
        Ok ($null -ne $lLeakAna -and -not $lLeakAna.Text.Contains($UNFOUND_LBL) -and $lLeakAna.Text.Contains('1')) 'Step 2 group 11 displays detected task count when leak files exist'
        $rLA0 = & $ctxLA.ValidateAndCollect $ctxLA
        Ok ($rLA0.Valid -and $rLA0.Options.MemoryLeakAnalysis -eq $false) 'Step 2 untouched group 11 yields MemoryLeakAnalysis = false'
        $ctxLA.RbLeakAnaYes.Checked = $true
        $rLA1 = & $ctxLA.ValidateAndCollect $ctxLA
        Ok ($rLA1.Valid -and $rLA1.Options.MemoryLeakAnalysis -eq $true) 'Step 2 choosing Run yields MemoryLeakAnalysis = true'
        $stLaBack = & $ctxLA.CaptureState $ctxLA
        Ok ($stLaBack.MemoryLeakAnalysis -eq $true) 'Step 2 captured state keeps the memory leak analysis choice'
    } finally { $ctxLA.Form.Close(); $ctxLA.Form.Dispose() }
    $ctxLANone = New-ReportOptionsForm @($zFront, $zBack) $agg $stLa0 $outDirPreview $false
    try {
        $gLA0 = $ctxLANone.RbLeakAnaYes.Parent.Parent.Parent
        $lLA0 = @($gLA0.Controls[0].Controls | Where-Object { $_ -is [System.Windows.Forms.Label] })[0]
        Ok ($null -ne $lLA0 -and $lLA0.Text.Contains($UNFOUND_LBL)) 'Step 2 group 11 displays not-detected status when selected zips have no leak files'
    } finally { $ctxLANone.Form.Dispose() }
    $ctxLAB = New-ReportOptionsForm @($zLeakInfo) $aggLeak $stLaBack $outDirPreview $false
    try {
        Ok ($ctxLAB.RbLeakAnaYes.Checked -and -not $ctxLAB.RbLeakAnaNo.Checked) 'Step 2 memory leak analysis choice survives Back (rebuilt form)'
    } finally { $ctxLAB.Form.Dispose() }

    Write-Host '== 5c. ChartTimeUnit normalization and X-Scale calculation (auto/1h/3h/6h/12h)'
    Ok ((Normalize-ChartTimeUnit '') -eq 'auto' -and (Normalize-ChartTimeUnit $AUTO_LBL) -eq 'auto' -and (Normalize-ChartTimeUnit '1') -eq '1h' -and (Normalize-ChartTimeUnit ('3' + $HOUR_LBL + $UNIT_LBL)) -eq '3h' -and (Normalize-ChartTimeUnit $FW6_HOUR) -eq '6h' -and (Normalize-ChartTimeUnit '12H') -eq '12h' -and (Normalize-ChartTimeUnit '2h') -eq '') 'Normalize-ChartTimeUnit handles canonical, numeric, Japanese, full-width, and invalid values'
    $script:TMin = ([DateTime]::new(2026, 10, 24, 23, 11, 45)).ToOADate()
    $script:TMax = ([DateTime]::new(2026, 10, 24, 23, 14, 15)).ToOADate()
    X-Scale 'auto'
    $uAuto = [double]::Parse($script:XMAJ, $Inv)
    Ok ($uAuto -lt (1.0 / 24.0) -and $script:XFMT -eq 'hh:mm') ('X-Scale auto for 2.5m span uses sub-hour majorUnit (' + $script:XMAJ + ')')
    foreach ($pair in @(@('1h', 1.0, 23, 0), @('3h', 3.0, 21, 0), @('6h', 6.0, 18, 0), @('12h', 12.0, 12, 0))) {
        X-Scale $pair[0]
        $uGot = [double]::Parse($script:XMAJ, $Inv)
        $uExp = [double]$pair[1] / 24.0
        $loGot = [double]::Parse([regex]::Match($script:XSCL, '<c:min val="([^"]+)"').Groups[1].Value, $Inv)
        $hiGot = [double]::Parse([regex]::Match($script:XSCL, '<c:max val="([^"]+)"').Groups[1].Value, $Inv)
        $loDt = [DateTime]::FromOADate($loGot)
        $hiDt = [DateTime]::FromOADate($hiGot)
        Ok ([Math]::Abs($uGot - $uExp) -lt 1e-12 -and $loDt.Hour -eq $pair[2] -and $loDt.Minute -eq 0 -and $hiDt.Hour -eq $pair[3] -and [Math]::Abs(($hiGot - $loGot) - $uExp) -lt 1e-9) ('X-Scale ' + $pair[0] + ': majorUnit=' + $script:XMAJ + ' range=' + $loDt.ToString('HH:mm') + '..' + $hiDt.ToString('HH:mm'))
    }
    $script:TMin = ([DateTime]::new(2026, 10, 24, 10, 0, 0)).ToOADate()
    $script:TMax = ([DateTime]::new(2026, 10, 25, 12, 0, 0)).ToOADate()
    X-Scale '6h'
    Ok ([Math]::Abs([double]::Parse($script:XMAJ, $Inv) - 0.25) -lt 1e-12 -and $script:XFMT -eq 'm/d hh:mm') 'X-Scale 6h over 26h span switches X axis format to m/d hh:mm'
    X-Scale '12h'
    Ok ([Math]::Abs([double]::Parse($script:XMAJ, $Inv) - 0.5) -lt 1e-12 -and $script:XFMT -eq 'm/d hh:mm') 'X-Scale 12h over 26h span switches X axis format to m/d hh:mm'

    Write-Host '== 5d. Get-YAxis edge cases (tiny/NaN/Infinity) & Get-ChartSheetLayout (1h wide layout)'
    $yEdgeOk = $true
    foreach ($mv in @(0.0, 1e-12, 5e-7, 4e-6, 8e-6, 1e-5, 2.5e-5, 0.00018, 0.084, 1.0, 100.0, 1e9, [double]::NaN, [double]::PositiveInfinity)) {
        $ax = Get-YAxis @([pscustomobject]@{ M = $mv; I = $false }) '#,##0.0' $null
        $mxS = Axis-Num $ax.Max $true; $mjS = Axis-Num $ax.Major $true
        if ($mxS -eq '' -or $mjS -eq '' -or [double]::IsNaN($ax.Max) -or [double]::IsInfinity($ax.Max) -or $ax.Max -le 0 -or [double]::IsNaN($ax.Major) -or [double]::IsInfinity($ax.Major) -or $ax.Major -le 0) { $yEdgeOk = $false }
        $stCnt = [int][Math]::Round($ax.Max / $ax.Major)
        if ($stCnt -lt 1 -or $stCnt -gt 10) { $yEdgeOk = $false }
    }
    $axIntTiny = Get-YAxis @([pscustomobject]@{ M = 1e-8; I = $true }) '#,##0' $null
    if ($axIntTiny.Major -ne 1.0 -or $axIntTiny.Max -ne 1.0) { $yEdgeOk = $false }
    Ok $yEdgeOk 'Get-YAxis & Axis-Num return finite positive Major/Max (1..10 steps) for all edge cases including 1e-12..8e-6, NaN, Infinity'
    $lAuto = Get-ChartSheetLayout 'auto' 24 $true
    $l3h = Get-ChartSheetLayout '3h' 24 $true
    $l1hCmp = Get-ChartSheetLayout '1h' 24 $false
    $l1h12 = Get-ChartSheetLayout '1h' 12 $true
    $l1h24 = Get-ChartSheetLayout '1h' 24 $true
    $l1h36 = Get-ChartSheetLayout '1h' 36 $true
    $l1h48 = Get-ChartSheetLayout '1h' 48 $true
    $l1h72 = Get-ChartSheetLayout '1h' 72 $true
    Ok ((-not $lAuto.Wide) -and $lAuto.PerRow -eq 1 -and $lAuto.ChartCols -eq 18 -and (-not $l3h.Wide) -and (-not $l1hCmp.Wide) -and $l1hCmp.PerRow -eq 1 -and $l1hCmp.ChartCols -eq 18) 'Get-ChartSheetLayout uses standard 1-column 18-col layout for auto/3h and comparison summary'
    Ok ($l1h12.Wide -and $l1h12.PerRow -eq 1 -and $l1h12.ChartCols -eq 18 -and $l1h12.Zoom -eq 85 -and $l1h24.ChartCols -eq 22 -and $l1h24.Zoom -eq 75 -and $l1h36.ChartCols -eq 26 -and $l1h48.ChartCols -eq 30 -and $l1h48.Zoom -eq 65 -and $l1h72.ChartCols -eq 36) 'Get-ChartSheetLayout widens 1h time-series charts into 1-column layout (18/22/26/30/36 cols by tick count)'
    $l3hLong = Get-ChartSheetLayout '3h' 24 $true 72.0
    $lAutoLong = Get-ChartSheetLayout 'auto' 12 $true 200.0
    $l6hMid = Get-ChartSheetLayout '6h' 9 $true 30.0
    $l3hEdge = Get-ChartSheetLayout '3h' 24 $true 24.0
    $lCmpLong = Get-ChartSheetLayout '1h' 24 $false 200.0
    Ok ($l3hLong.Wide -and $l3hLong.PerRow -eq 1 -and $l3hLong.ChartCols -eq 26 -and $lAutoLong.Wide -and $lAutoLong.ChartCols -eq 36 -and $lAutoLong.Zoom -eq 65 -and $l6hMid.Wide -and $l6hMid.ChartCols -eq 22 -and (-not $l3hEdge.Wide) -and $l3hEdge.PerRow -eq 1 -and $l3hEdge.ChartCols -eq 18 -and (-not $lCmpLong.Wide)) 'Get-ChartSheetLayout widens time-series charts when the span exceeds 24h (22/26/36 cols by span), regardless of the time unit'

    Write-Host '== 5b. Console progress calculation, formatting, and monotonic tracking'
    $pl1 = Get-ReportProgressPlan 1 $false $false
    Ok ($pl1.PrepEnd -eq 10 -and $pl1.TaskSpan -eq 90 -and $pl1.TasksEnd -eq 100) 'ProgressPlan (1 task, no cmp, no guide): Prep=10, TaskSpan=90, TasksEnd=100'
    $pl2 = Get-ReportProgressPlan 24 $true $false
    Ok ($pl2.PrepEnd -eq 10 -and $pl2.TasksEnd -eq 95 -and $pl2.CmpStart -eq 95 -and $pl2.CmpEnd -eq 100 -and [Math]::Abs(($pl2.TaskSpan * 24) - 85) -lt 0.001) 'ProgressPlan (24 tasks, cmp, no guide): TasksEnd=95, Cmp=95..100'
    $pl3 = Get-ReportProgressPlan 24 $true $true
    Ok ($pl3.PrepEnd -eq 10 -and $pl3.TasksEnd -eq 90 -and $pl3.CmpStart -eq 90 -and $pl3.CmpEnd -eq 95 -and $pl3.GuideStart -eq 95 -and $pl3.GuideEnd -eq 100) 'ProgressPlan (24 tasks, cmp, guide): TasksEnd=90, Cmp=90..95, Guide=95..100'
    $fmt0 = Format-ProgressLine -5 'start' 'detail'
    $fmt100 = Format-ProgressLine 120 'done' ''
    Ok ($fmt0 -eq ('[' + $PROG_TAG + '   0%] start - detail') -and $fmt100 -eq ('[' + $PROG_TAG + ' 100%] done')) ('Format-ProgressLine clamps and formats cleanly (' + $fmt0 + ' / ' + $fmt100 + ')')
    Reset-ReportProgress
    Update-ReportProgress 0 'step0' '' $false
    $p0 = $script:ProgressLastPct
    Update-ReportProgress 42 'step42' '' $false
    $p42 = $script:ProgressLastPct
    Update-ReportProgress 20 'stepBack' '' $false
    $pBack = $script:ProgressLastPct
    Complete-ReportProgress '' $false
    Ok ($p0 -eq 0 -and $p42 -eq 42 -and $pBack -eq 42 -and -not $script:ProgressActive -and $script:ProgressLastPct -eq -1) 'Update-ReportProgress stays monotonic and Complete-ReportProgress resets cleanly'

    Write-Host '== 6. End-to-end: default output dir (<scriptDir>\output), multi-zip, .bat launcher, all options'
    $sandbox = Join-Path $work 'e2e_sandbox'
    New-Item -ItemType Directory -Force -Path $sandbox | Out-Null
    Copy-Item -LiteralPath $reportSrc -Destination (Join-Path $sandbox 'New-PerfMetricsReport.ps1')
    Copy-Item -LiteralPath $batSrc -Destination (Join-Path $sandbox 'New-PerfMetricsReport.bat')
    $sbPs1 = Join-Path $sandbox 'New-PerfMetricsReport.ps1'
    $sbBat = Join-Path $sandbox 'New-PerfMetricsReport.bat'
    $sbOut = Join-Path $sandbox 'output'

    # 6a. Omitting -OutputPath writes to <scriptDir>\output (NOT current working directory!)
    $otherCwd = Join-Path $work 'other_cwd'
    New-Item -ItemType Directory -Force -Path $otherCwd | Out-Null
    Push-Location $otherCwd
    try {
        $r = Invoke-ReportScript $sbPs1 @((Join-Path $inDir '20261106\back_perf_all.zip'), '-NoItemGuide', '-NoRecommendedMetrics', '-LatestPerService', '1', '-Service', 'sf-api')
    } finally { Pop-Location }
    Ok ($r.Code -eq 0) ('CLI without -OutputPath exited 0 (out: ' + ($r.Out.Substring(0, [Math]::Min(120, $r.Out.Length))) + ')')
    Ok ((Get-ChildItem -LiteralPath $otherCwd -Recurse -File -Filter '*.xlsx' -ErrorAction SilentlyContinue).Count -eq 0) 'nothing written to current working directory'
    $outXlsx = @(Get-ChildItem -LiteralPath $sbOut -Recurse -File -Filter '*.xlsx' -ErrorAction SilentlyContinue)
    Ok ($outXlsx.Count -eq 1 -and $outXlsx[0].Name -like ('perf_report_' + $BACK + '_sf-api*')) ('default output written to <scriptDir>\output (' + (($outXlsx | ForEach-Object { $_.Name }) -join ', ') + ')')
    if ($outXlsx.Count -eq 1) {
        $sumXml = Read-SheetXml $outXlsx[0].FullName 1
        Ok (-not $sumXml.Contains($NEED)) '-NoRecommendedMetrics respected in default output'
    }
    function Get-ProgressPercents([string]$text) {
        $rx = '\[' + [regex]::Escape($PROG_TAG) + '\s+(\d{1,3})%\]'
        return @([regex]::Matches($text, $rx) | ForEach-Object { [int]$_.Groups[1].Value })
    }
    function Test-ProgressSequence([int[]]$pcts) {
        if ($pcts.Count -lt 3) { return $false }
        if ($pcts[0] -ne 0 -or $pcts[$pcts.Count - 1] -ne 100) { return $false }
        $hasMid = $false
        for ($k = 1; $k -lt $pcts.Count; $k++) {
            if ($pcts[$k] -lt $pcts[$k - 1]) { return $false }
            if ($pcts[$k] -gt 0 -and $pcts[$k] -lt 100) { $hasMid = $true }
        }
        return $hasMid
    }
    $pctsSingle = Get-ProgressPercents $r.Out
    Ok (Test-ProgressSequence $pctsSingle) ('Console progress percentage shown monotonically 0%..100% for single task (' + ($pctsSingle -join ' -> ') + ')')

    # 6b. Running via New-PerfMetricsReport.bat without -OutputPath also outputs to <scriptDir>\output
    Remove-Item -LiteralPath $sbOut -Recurse -Force
    $old = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try {
        $batOut = & cmd.exe /c ('"' + $sbBat + '" "' + (Join-Path $inDir '20261106\front_perf_all.zip') + '" -LatestPerService 1 -MaxRows 250000') 2>&1
        $batCode = $LASTEXITCODE
    } finally { $ErrorActionPreference = $old }
    $batFiles = @(Get-ChildItem -LiteralPath $sbOut -Recurse -File -Filter '*.xlsx' -ErrorAction SilentlyContinue | ForEach-Object { $_.Name })
    Ok ($batCode -eq 0 -and ($batFiles | Where-Object { $_ -like 'perf_report_*' }).Count -eq 2 -and ($batFiles | Where-Object { $_ -like 'perf_summary_*' }).Count -eq 1 -and ($batFiles | Where-Object { $_ -like 'perf_item_guide_*' }).Count -eq 1) ('New-PerfMetricsReport.bat defaults to <scriptDir>\output with task books + summary + item guide (' + ($batFiles -join ', ') + ')')
    $pctsBat = Get-ProgressPercents ((@($batOut) -join "`n"))
    Ok (Test-ProgressSequence $pctsBat) ('Console progress percentage shown monotonically 0%..100% via .bat multi-task run (' + ($pctsBat -join ' -> ') + ')')

    # 6c. Resolve-PerfInputs handles multiple selected zip paths together
    $multiFound = Resolve-PerfInputs @((Join-Path $inDir '20261106\front_perf_all.zip'), (Join-Path $inDir '20261106\back_perf_all.zip')) @('20261106\front_perf_all.zip', '20261106\back_perf_all.zip')
    Ok ($multiFound.Count -eq 6) ('Resolve-PerfInputs merges multiple zips (6 raw dirs including current dup -> got ' + $multiFound.Count + ')')

    # 6d. End-to-end -ChartTimeUnit (1h / 3h / 6h / 12h + invalid) verified directly in chart1.xml
    foreach ($uCase in @(@('1h', (1.0 / 24.0), ('1' + $HOUR_LBL + $UNIT_LBL)), @('3h', 0.125, ('3' + $HOUR_LBL + $UNIT_LBL)), @('6h', 0.25, ('6' + $HOUR_LBL + $UNIT_LBL)), @('12h', 0.5, ('12' + $HOUR_LBL + $UNIT_LBL)))) {
        $uOut = Join-Path $work ('out_unit_' + $uCase[0])
        $ru = Invoke-ReportScript $sbPs1 @((Join-Path $inDir '20261106\back_perf_all.zip'), '-OutputPath', $uOut, '-NoItemGuide', '-NoRecommendedMetrics', '-LatestPerService', '1', '-Service', 'sf-api', '-ChartTimeUnit', $uCase[0])
        $uFiles = @(Get-ChildItem -LiteralPath $uOut -Recurse -File -Filter 'perf_report_*.xlsx' -ErrorAction SilentlyContinue)
        $xOk = $false; $noteOk = $false; $layOk = $false
        if ($ru.Code -eq 0 -and $uFiles.Count -eq 1) {
            $cx = Read-TestZipEntryText $uFiles[0].FullName 'xl/charts/chart1.xml'
            $valAxes = $cx -split '<c:valAx>'
            if ($valAxes.Count -ge 2) {
                $xAx = $valAxes[1]
                $mjM = [regex]::Match($xAx, '<c:majorUnit val="([^"]+)"')
                $mnM = [regex]::Match($xAx, '<c:min val="([^"]+)"')
                $mxM = [regex]::Match($xAx, '<c:max val="([^"]+)"')
                if ($mjM.Success -and $mnM.Success -and $mxM.Success) {
                    $mjV = [double]::Parse($mjM.Groups[1].Value, $Inv)
                    $mnV = [double]::Parse($mnM.Groups[1].Value, $Inv)
                    $mxV = [double]::Parse($mxM.Groups[1].Value, $Inv)
                    $steps = ($mxV - $mnV) / $mjV
                    $xOk = ([Math]::Abs($mjV - [double]$uCase[1]) -lt 1e-12 -and $steps -ge 1 -and [Math]::Abs($steps - [Math]::Round($steps)) -lt 1e-6)
                }
            }
            $chSh = Read-SheetXml $uFiles[0].FullName 2
            $noteOk = $chSh.Contains($uCase[2])
            $drXml = Read-TestZipEntryText $uFiles[0].FullName 'xl/drawings/drawing1.xml'
            $fromCols = @([regex]::Matches($drXml, '<xdr:from><xdr:col>(\d+)</xdr:col>') | ForEach-Object { [int]$_.Groups[1].Value } | Select-Object -Unique | Sort-Object)
            $toCols = @([regex]::Matches($drXml, '<xdr:to><xdr:col>(\d+)</xdr:col>') | ForEach-Object { [int]$_.Groups[1].Value } | Select-Object -Unique | Sort-Object)
            if ($uCase[0] -eq '1h') {
                $layOk = (($fromCols -join ',') -eq '0' -and ($toCols -join ',') -eq '18' -and $valAxes[1].Contains('<c:majorGridlines>'))
            } else {
                $layOk = (($fromCols -join ',') -eq '0' -and ($toCols -join ',') -eq '18')
            }
        }
        Ok ($ru.Code -eq 0 -and $xOk -and $noteOk -and $layOk) ('E2E -ChartTimeUnit ' + $uCase[0] + ' writes exact X-axis majorUnit, chart sheet note & layout')
    }
    $badUnitOut = Join-Path $work 'out_unit_bad'
    $rBadU = Invoke-ReportScript $sbPs1 @((Join-Path $inDir '20261106\back_perf_all.zip'), '-OutputPath', $badUnitOut, '-ChartTimeUnit', '2h')
    Ok ($rBadU.Code -ne 0 -and $rBadU.Out.Contains('-ChartTimeUnit') -and -not (Test-Path -LiteralPath $badUnitOut)) 'E2E invalid -ChartTimeUnit 2h fails with clear error and writes nothing'
    # 6e. XML NUL stripping, Quote-Sheet escaping, and CLI -From > -To validation
    $nulStr = "ab" + [char]0 + "cd<&>"
    Ok ((X $nulStr) -eq 'abcd&lt;&amp;&gt;') 'X / [PerfRpt]::X strips NUL (U+0000) and escapes XML metacharacters'
    Ok ((Quote-Sheet "a'b") -eq "'a''b'") 'Quote-Sheet escapes single quotes for Excel definedNames'
    $badRangeOut = Join-Path $work 'out_range_bad'
    $rBadRange = Invoke-ReportScript $sbPs1 @((Join-Path $inDir '20261106\back_perf_all.zip'), '-OutputPath', $badRangeOut, '-NoItemGuide', '-Service', 'sf-api', '-From', '2026-10-25 00:00:00', '-To', '2026-10-24 00:00:00')
    Ok ($rBadRange.Code -ne 0 -and $rBadRange.Out.Contains('-From') -and $rBadRange.Out.Contains('-To')) 'E2E CLI -From > -To fails with clear error'
    foreach ($td in $TempDirs) { Remove-Item -LiteralPath $td -Recurse -Force -ErrorAction SilentlyContinue }
    $TempDirs.Clear()
} finally {
    if (-not $Keep) { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue } else { Write-Host "kept: $work" }
}
Write-Host ('PASS={0} FAIL={1}' -f $script:pass, $script:fail)
if ($script:fail -gt 0) { exit 1 }
