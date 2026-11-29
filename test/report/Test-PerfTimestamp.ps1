<#
.SYNOPSIS
    Timestamp regression tests for Windows PowerShell 5.1 and PowerShell 7.
.DESCRIPTION
    Tests epoch fallback, offsets, filtering and numeric worksheet/chart output.
    Uses built-in APIs only. This file is ASCII only for Windows PowerShell 5.1.
#>
[CmdletBinding()]
param([switch]$Keep)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$report = Join-Path $root 'report/New-PerfMetricsReport.ps1'
$fixture = Join-Path $root 'test/fixtures/perf_sample'
$work = Join-Path ([IO.Path]::GetTempPath()) ('perfrpt_timestamp_' + [Guid]::NewGuid().ToString('N'))
[void](New-Item -ItemType Directory -Path $work)
$utf8 = New-Object Text.UTF8Encoding($false)
$script:passed = 0
function Assert([bool]$condition, [string]$message) {
    if (-not $condition) { throw "FAIL: $message" }
    $script:passed++; Write-Host "PASS: $message"
}
function Near($actual, [double]$expected, [string]$message) {
    Assert ($null -ne $actual -and [Math]::Abs([double]$actual - $expected) -lt 0.000001) $message
}
function Read-TestCsv([string]$contents, [double]$from = [double]::MinValue, [double]$to = [double]::MaxValue) {
    $path = Join-Path $work 'input.csv'
    [IO.File]::WriteAllText($path, $contents, $utf8)
    return $reader::ReadCsv($path, 'test', $from, $to)
}
function Invoke-Report([string]$inputDir, [string]$outputFile, [string[]]$extra = @()) {
    $exe = (Get-Process -Id $PID).Path
    $output = & $exe -NoProfile -ExecutionPolicy Bypass -File $report -InputPath $inputDir -OutputPath $outputFile -UseRecordedTime @extra 2>&1
    if ($LASTEXITCODE -ne 0) { throw (@($output) -join "`n") }
    Assert (Test-Path -LiteralPath $outputFile) "report created: $outputFile"
}
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
function Workbook-Numbers([string]$path) {
    $result = @{}
    $zip = [IO.Compression.ZipFile]::OpenRead($path)
    try {
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName -notmatch '^xl/(worksheets/sheet[0-9]+|charts/chart[0-9]+)\.xml$') { continue }
            $sr = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
            try { [xml]$xml = $sr.ReadToEnd() } finally { $sr.Dispose() }
            # Summary includes creation time; compare actual metric/chart numbers.
            if ($entry.FullName -eq 'xl/worksheets/sheet1.xml') { continue }
            $ns = New-Object Xml.XmlNamespaceManager($xml.NameTable)
            $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $ns.AddNamespace('c', 'http://schemas.openxmlformats.org/drawingml/2006/chart')
            $values = @($xml.SelectNodes('//m:c[m:v] | //c:numCache/c:pt | //c:scaling/*', $ns) | ForEach-Object { $_.OuterXml })
            $result[$entry.FullName] = $values -join "`n"
        }
    } finally { $zip.Dispose() }
    return $result
}
try {
    # Load the production reader without running the report entry point.
    # The hot path is compiled C# embedded in the report script.
    $source = [IO.File]::ReadAllText($report, [Text.Encoding]::UTF8)
    $hot = [regex]::Match($source, '(?s)\$PerfRptSource = @''(.*?)''@')
    if (-not $hot.Success) { throw 'PerfRpt source block was not found' }
    if (-not ('PerfRpt' -as [type])) { Add-Type -TypeDefinition $hot.Groups[1].Value -ErrorAction Stop }
    $reader = [PerfRpt]
    $reader::RecOffset = 32400; $reader::UseRecorded = $true
    $epoch = 1793846288.0
    foreach ($culture in @('en-US', 'ja-JP', 'de-DE')) {
        $previous = [Threading.Thread]::CurrentThread.CurrentCulture
        try {
            [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo($culture)
            foreach ($s in @('2026-11-05T11:38:08+0900', '2026-11-05T11:38:08+09:00',
                '2026-11-05T02:38:08Z', '2026-11-04T21:08:08-0530',
                '2026-11-05 11:38:08', '2026-11-05T11:38:08', '1793846288',
                ' 2026-11-05T11:38:08+0900 ')) {
                Near ($reader::TimestampEpoch($s)) $epoch "$culture $s"
            }
            Near ($reader::TimestampEpoch('2026-11-05T11:38:08.125+0900')) ($epoch + 0.125) "$culture fractional seconds"
        } finally { [Threading.Thread]::CurrentThread.CurrentCulture = $previous }
    }
    foreach ($s in @('', '-', 'NaN', 'Infinity', 'broken', '2026-02-30T11:38:08+0900', '2026-11-05T11:38:08+2500')) {
        Assert ($null -eq $reader::TimestampEpoch($s)) "invalid timestamp: $s"
    }
    $t = Read-TestCsv "timestamp,value`n2026-11-05T11:38:08+0900,12`n2026-11-05T11:38:18+0900,32"
    Assert ($t.Rows.Count -eq 2 -and $t.H.Length -eq 3 -and $t.I['epoch'] -eq 2) 'timestamp-only CSV gets an epoch column'
    Near $t.Rows[0][2] $epoch 'timestamp-only epoch'
    Assert ($t.Rows[0][0] -eq '2026-11-05T11:38:08+0900' -and $t.Rows[0][1] -eq '12') 'timestamp and metrics are preserved'
    # (32 - 12) / 10 seconds = 2 / second, using the actual report evaluator.
    $values = $reader::Eval($t.Rows[1], $t.Rows[0], 2, [int[]]@(0, 7), [object[]]@([int[]]@(), [int[]]@(1)),
        [double[]]@(1, 1), [object[]]@($null, $null), [bool[]]@($false, $false), [int[]]@(-1, -1))
    Near $values[0] (($epoch + 10 + 32400) / 86400 + 25569) 'Excel time keeps the recorded +0900 offset'
    Near $values[1] 2 'rate calculation uses elapsed seconds'
    $reader::UseRecorded = $false
    $offset = [TimeZoneInfo]::Local.GetUtcOffset([DateTimeOffset]::FromUnixTimeSeconds([long]$epoch).UtcDateTime).TotalSeconds
    Near ($reader::XT($epoch)) (($epoch + $offset) / 86400 + 25569) 'default display uses the PC timezone'
    $reader::UseRecorded = $true
    $t = Read-TestCsv "timestamp,epoch,value`nnot-a-date,1793846288,1`n2026-11-05T11:38:08+0900,,2`n2026-11-05T11:38:08+0900,broken,3`n2026-11-05T11:38:08+0900,NaN,4`n2026-11-05T11:38:08+0900,Infinity,5"
    Assert ($t.Rows.Count -eq 5) 'valid epoch wins; blank/invalid/nonfinite epoch falls back to timestamp'
    foreach ($row in $t.Rows) { Near $row[1] $epoch 'normalized epoch value' }
    $t = Read-TestCsv " timestamp ,value`n`"2026-11-05T11:38:08+0900`",12`nbroken,4`n,5`n2026-11-05T11:38:08+0900"
    Assert ($t.Rows.Count -eq 1) 'quoted timestamp and whitespace header work; invalid/truncated rows are skipped'
    $t = Read-TestCsv "value,timestamp`n1,2026-11-05T11:38:07+0900`n2,2026-11-05T11:38:08+0900`n3,2026-11-05T11:38:09+0900" $epoch $epoch
    Assert ($t.Rows.Count -eq 1 -and $t.Rows[0][0] -eq '2') 'inclusive filtering with timestamp in a nonfirst column'
    $t = Read-TestCsv "epoch,value`n1793846288.125,1"
    Near $t.Rows[0][0] ($epoch + 0.125) 'epoch-only CSV keeps fractional seconds'
    $t = Read-TestCsv "category,key,value`nruntime,name,test"
    Assert ($t.Rows.Count -eq 1 -and -not $t.I.ContainsKey('epoch')) 'nontime metadata is preserved'

    # Full reports exercise grouping, joins, rates, graphs and -From/-To.
    $period = @('-From', '2026-10-24 23:12:00', '-To', '2026-10-24 23:13:30')
    $baseline = Join-Path $work 'baseline.xlsx'
    Invoke-Report $fixture $baseline $period
    $expected = Workbook-Numbers $baseline
    Assert ($expected.Count -ge 28) 'baseline includes metric sheets and charts'
    foreach ($shape in @('iso-with-epoch', 'iso-without-epoch', 'iso-blank-epoch')) {
        $dir = Join-Path $work $shape
        [void](New-Item -ItemType Directory -Path $dir)
        Copy-Item (Join-Path $fixture '*') $dir -Recurse
        foreach ($csv in (Get-ChildItem -LiteralPath $dir -Filter '*.csv')) {
            $rows = @(Import-Csv -LiteralPath $csv.FullName -Encoding UTF8)
            if ($rows.Count -eq 0 -or -not $rows[0].PSObject.Properties['timestamp']) { continue }
            foreach ($row in $rows) {
                $row.timestamp = $row.timestamp.Replace(' ', 'T') + '+0900'
                if ($shape -eq 'iso-without-epoch') { $row.PSObject.Properties.Remove('epoch') }
                elseif ($shape -eq 'iso-blank-epoch') { $row.epoch = '' }
            }
            $rows | Export-Csv -LiteralPath $csv.FullName -NoTypeInformation -Encoding UTF8
        }
        $before = @{}; foreach ($csv in (Get-ChildItem -LiteralPath $dir -Filter '*.csv')) { $before[$csv.Name] = (Get-FileHash -LiteralPath $csv.FullName).Hash }
        $outputFile = Join-Path $work ($shape + '.xlsx')
        Invoke-Report $dir $outputFile $period
        $actual = Workbook-Numbers $outputFile
        Assert ($actual.Count -eq $expected.Count) "$shape worksheet/chart count"
        foreach ($part in $expected.Keys) { Assert ($actual[$part] -eq $expected[$part]) "$shape $part numeric values match" }
        foreach ($csv in (Get-ChildItem -LiteralPath $dir -Filter '*.csv')) { Assert ((Get-FileHash -LiteralPath $csv.FullName).Hash -eq $before[$csv.Name]) "$shape input unchanged: $($csv.Name)" }
    }
    Write-Host "PASS=$script:passed FAIL=0"
} finally {
    if ($Keep) { Write-Host "kept: $work" } else { Remove-Item -LiteralPath $work -Recurse -Force }
}
