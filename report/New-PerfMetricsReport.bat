@echo off
rem ===========================================================================
rem  New-PerfMetricsReport.bat - launcher for New-PerfMetricsReport.ps1 (Windows 11)
rem  Converts the perf/ directories written by perf-metrics.sh (a perf/ directory,
rem  its parent such as mid/ or logs/, a pack .tar / .tar.gz, or .zip files) into
rem  monochrome Excel reports (.xlsx). When two or more task books are created,
rem  it also creates the comparison summary, and it creates the item guide of
rem  the sheets / columns / charts actually written (-NoItemGuide to skip it).
rem  Exit code: 0 = done, 1 = error (the reason is shown by the script).
rem  Runs the PowerShell script with "-ExecutionPolicy Bypass" for this process
rem  only, so it works even when running .ps1 files is restricted.
rem  Usage: New-PerfMetricsReport.bat D:\perf-results\perf -OutputPath D:\reports
rem         New-PerfMetricsReport.bat input\20261106 -OutputPath output\20261106 -LatestPerService 6
rem         New-PerfMetricsReport.bat input\20261106 -Service intra-api,sf-api -NoRecommendedMetrics
rem         New-PerfMetricsReport.bat -SummaryFrom D:\reports\20261106
rem         New-PerfMetricsReport.bat -SummaryFrom D:\reports\20261106 -SummaryAll
rem         New-PerfMetricsReport.bat -SummaryFrom D:\reports\20261106 -SummaryFiles report-a.xlsx,report-b.xlsx
rem         New-PerfMetricsReport.bat -Help
rem  NOTE: this file is intentionally ASCII only (cmd.exe reads .bat files in
rem        the console code page, so Japanese text would break it).
rem ===========================================================================
setlocal
set "PMR_PS1=%~dp0New-PerfMetricsReport.ps1"
if not exist "%PMR_PS1%" (
  echo [ERROR] New-PerfMetricsReport.ps1 not found: "%PMR_PS1%"
  exit /b 1
)
if /i "%~1"=="-Help" goto help
if /i "%~1"=="-h" goto help
if "%~1"=="/?" goto help
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%PMR_PS1%" %*
exit /b %ERRORLEVEL%

:help
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -Command "Get-Help -Detailed -Name $env:PMR_PS1"
exit /b 0
