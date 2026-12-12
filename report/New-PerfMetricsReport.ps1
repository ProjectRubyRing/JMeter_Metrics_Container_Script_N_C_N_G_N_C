<#
.SYNOPSIS
    perf-metrics.sh (性能試験用メトリクス収集) が出力した perf/ ディレクトリを、
    モノトーンの Excel レポート (.xlsx) に変換します (Windows 11 / Windows PowerShell 5.1・PowerShell 7)。

.DESCRIPTION
    ① jboss-cli (DB 接続プール・HTTP・セッション・スレッドプール・IO ワーカー・トランザクション・JVM)
    ② jstat / jcmd / JFR (ヒープ・GC・コードキャッシュ・ネイティブメモリ・スレッド状態・GC 停止・ロック競合)
    ③ top / ps / proc (プロセス・スレッド別 CPU・JBoss のスレッド用途別 CPU・FD・TCP)
    ④ -XX:ActiveProcessorCount の要否 (判定結果と根拠・CPU の待ち・steal)
    の CSV を読み込み、サマリー・グラフ・各データのシートを持つブックを作成します。

    ・出力ファイル名は perf_report_<コンテナ>_<サービス>_<1行目の日時>-<最終行の日時>_<LOG_ID>.xlsx です。
      コンテナ・サービスは、ログの出力先 (/mnt/logs/<front|back>/logs/<サービス>/mid/<LOG_ID>/perf) から
      「フロントコンテナ / バックコンテナ」「intra-webサービス / intra-apiサービス / inter-apiサービス / sf-apiサービス」とします。
      日時は、cpu_sched.csv の最初と最後のデータ行の timestamp 列 (コンテナの時刻) をそれぞれ yyyyMMdd_HHmmss にして
      「-」でつないだものです (cpu_sched.csv が無いときは perf_meta.csv の収集開始時刻 perf.start_time のみ)。
        例: perf_report_フロントコンテナ_sf-apiサービス_20261106_101530-20261106_113045_f2304907bc3421c9f3caf8fa55ac926.xlsx
    ・タスクのブックを 2 つ以上作成したときは、別のブックとして比較サマリー
      perf_summary_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx
      (フロント・バックの両方のときは perf_summary_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx) も作成します。
      作成した全タスクについて、タスクごとに期間全体の値 (CPU・ヒープ・GC・DB 接続プール・スレッド・所見の件数など) を 1 つずつ求め、
      サマリーシートに ECS サービス単位で含まれる全タスク・コンテナの JVM ヒープ・DB 接続プール・CPU を横断確認した評価・問題点・
      改善提案をまとめるほか、ECS サービス (intra-web / intra-api / inter-api / sf-api) 内のタスク間の比較と、サービスごとのタスクの
      平均・中央値によるサービス間の比較 (相対値 = 値 ÷ 全サービスの平均) を載せます。フロントコンテナとバックコンテナは別々に比べます。
    ・-SummaryFrom で、出力済みのタスクのレポートがあるディレクトリを指定すると、その配下のレポートから比較サマリーだけを
      後から再出力できます (タスクのブックは作り直しません)。含めるレポートは画面で選びます (既定は対象のレポートをすべて選択。
      比較サマリー自身・項目説明書・比較用の情報を含まないファイルは選択に出ません)。ディレクトリにレポートを追加して選び直すと、
      範囲を変えて再出力できます。タスクのブックと同時に出す従来の比較サマリーはそのままです。
    ・あわせて項目説明書 perf_item_guide_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx を作成します (-NoItemGuide で省略)。
      その実行で作成したブックに実際に出力したシート・列・グラフ・サマリーのセクション・収集情報の項目だけを、
      一覧で説明します (Meiryo UI、文字は濃いグレー #333333、見出しはミッドナイトネイビー #1A2B4C、警告・注意はバーガンディ #800020)。
    ・フォント Meiryo UI、黒・グレーのモノトーン。グラフは線の種類で系列を区別します。
    ・Excel のインストールは不要です (Office Open XML を直接生成します)。
    ・時刻は既定で「この PC のタイムゾーン」に換算して表示します (JMeter の結果と突き合わせやすくするため)。
      コンテナで記録した時刻のまま表示する場合は -UseRecordedTime を指定します。

    ・-InputPath を省略して実行した場合 (New-PerfMetricsReport.bat のダブルクリックや引数なし実行) は、
      最初に「レポートを新規作成」か「既存レポートから比較サマリーを再出力」を選びます。新規作成では、
      既定でこのスクリプトと同階層の input ディレクトリに配置された .zip を読み取り、レポートとして出力可能な .zip を
      自動認識して選択ダイアログを表示します。選択した .zip に対し、-LatestPerService (サービスごとのタスク数が 6 のため既定 6 件)・
      -Service (複数選択可)・-MaxRows (既定 200000 から増やすか)・-NoItemGuide (既定: 作成しない)・
      -NoRecommendedMetrics (既定: 出力しない)・-From / -To・-ChartTimeUnit (既定: 自動、1h/3h/6h/12h)・
      -NoTxSeparatePool (既定: CSV の設定を使用) をダイアログで指定できます。
      再出力では、レポートがあるフォルダーを選び、比較サマリーに含めるレポートを画面で選びます (既定はすべて選択)。
    ・-OutputPath を省略した場合、既定でこのスクリプトと同階層の output ディレクトリにレポートを出力します。

    ※ 保存時の文字コードは UTF-8 (BOM 付き・なしのどちらでも可) または ANSI (Shift_JIS) で動作します。

.PARAMETER InputPath
    省略時は対話モードで起動し、このスクリプトと同階層の input ディレクトリ配下の .zip からレポート出力可能なものを
    自動認識して選択ダイアログと出力条件の設定ダイアログを表示します。
    直接指定する場合は次のいずれかを渡します。
      ・perf/ ディレクトリ (perf_meta.csv・cli_datasource.csv・jvm_jstat_gc.csv などを含む)
      ・その親ディレクトリ (mid/ や logs/ など)。下にある perf/ をすべて探し、1 つずつブックを作成します
      ・perf-metrics.sh pack で作った .tar / .tar.gz、または perf/ を固めた .zip
      ・perf/ を固めた .zip をさらにまとめた .zip。例: front_perf_all.zip の中に
        front_logs_<サービス>_mid_<ECS タスク ID>_perf.zip が並び、その中に front/logs/<サービス>/mid/<ECS タスク ID>/perf/ がある
      ・それらの .zip を置いたディレクトリ (例: input\20261106 に front_perf_all.zip と back_perf_all.zip)
    ディレクトリの下の .zip / .tar も展開して perf/ を探します (perf/ と同じ場所にある pack の .tar は、同じ内容のため展開しません)。

.PARAMETER OutputPath
    出力先のディレクトリ (無ければ作成し、サービス・コンテナ別のサブフォルダーに perf_report_<コンテナ>_<サービス>_<1行目の日時>-<最終行の日時>_<LOG_ID>.xlsx を作成)。
    パスが .xlsx で終わるときは、そのファイル名で作成します (perf/ が 1 つのときだけ)。
    省略時はこのスクリプトと同階層の output ディレクトリに作成します。

.PARAMETER Title
    レポートのタイトル (既定: 性能試験メトリクス レポート)。

.PARAMETER From
    この時刻以降のデータだけを使います (例: "2026-10-20 13:00")。JMeter の実行時間帯に絞るときに指定します。

.PARAMETER To
    この時刻以前のデータだけを使います。

.PARAMETER UseRecordedTime
    時刻を PC のタイムゾーンに換算せず、コンテナで記録した時刻 (perf_meta.csv の utc_offset) のまま表示します。

.PARAMETER ConvertJfr
    perf/jfr/ の .jfr を、この PC の JDK (17 以降) で CSV に変換してから読み込みます
    (コンテナで perf-metrics.sh jfr-csv を実行していない場合)。変換結果は一時ディレクトリに置き、入力は変更しません。

.PARAMETER JavaPath
    -ConvertJfr で使う java.exe (省略時は JAVA_HOME、PATH の順に探します)。

.PARAMETER MaxRows
    1 シートの最大行数 (既定: 200000)。超えた分は CSV を参照してください。

.PARAMETER LatestPerService
    ECS サービスごと (フロントコンテナ / バックコンテナは別に数える) に、最終日時 (cpu_sched.csv の最後のデータ行の
    timestamp 列。無ければ perf_meta.csv の開始時刻) の新しいものからこの件数だけブックを作成します。
    例: 6 → サービスごとに最新の 6 件。0 または省略で、見つかった perf/ をすべて作成します
    (対話モードのレポート出力条件画面では、サービスごとのタスク数が 6 のため既定で 6 件を初期選択します)。
    比較サマリーは、作成したブックのタスク (サービスごとに最新の N 件) を対象にします。

.PARAMETER Service
    ブックを作成する ECS サービス (intra-web / intra-api / inter-api / sf-api)。カンマ区切りで複数指定できます
    (例: -Service intra-api,sf-api)。指定したサービスの perf/ だけを対象にし、ほかのサービスのブックは作成しません
    (比較サマリー・項目説明書も、指定したサービスのタスクだけが対象)。interapi・sf_api などの表記ゆれも受け付けます。
    省略時は、見つかったすべてのサービスを対象にします。-LatestPerService と合わせて指定できます。

.PARAMETER NoRecommendedMetrics
    サマリーの「追加を推奨するメトリクス」の欄を出力しません (所見・詳細分析・項目説明書からこの欄を案内する文も載せません)。
    コマンドライン直接実行時の省略時は出力します (対話モードのレポート出力条件画面では既定で「出力しない」です)。

.PARAMETER NoItemGuide
    項目説明書 (perf_item_guide_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx) を作成しません。
    コマンドライン直接実行時の省略時は作成します (対話モードのレポート出力条件画面では既定で「作成しない」です)。

.PARAMETER NoTxSeparatePool
    XA 接続プールの扱い。auto (既定) は各行の CSV 設定を使用し、未記録は false として扱います。
    true / false は XA データソースにその設定を適用してレポートを作ります。

.PARAMETER ChartTimeUnit
    グラフの横軸 (時間軸) の目盛り間隔を指定します (データは元の計測間隔のまま描画します)。
    指定できる値: auto (既定・期間に応じて自動設定) / 1h (1時間単位) / 3h (3時間単位) / 6h (6時間単位) / 12h (12時間単位)。
    1 / 3 / 6 / 12 や 1時間 / 3時間 / 6時間 / 12時間 の表記も受け付けます。
    1h (1時間単位) を指定した場合は、目盛りや推移を見やすくするためグラフシートを横広の 1 列レイアウトに調整します。

.PARAMETER SummaryFrom
    出力済みのタスクのレポート (.xlsx) があるディレクトリ。この配下のレポートから比較サマリーだけを再出力します
    (タスクのブックは作りません。-InputPath とは同時に指定できません)。
    含めるレポートは画面で選びます (既定は、比較サマリーに含められるレポートをすべて選択)。
    比較サマリー (perf_summary_*.xlsx)・項目説明書 (perf_item_guide_*.xlsx)・比較用の情報を含まないファイルは選択に出ません。
    比較サマリーは、このディレクトリの 01_全体サマリーレポート 配下に perf_summary_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx として作成します
    (同名があるときは _2、_3 … を付け、既存のファイルは上書きしません)。
    タスクのブックと同時に比較サマリーを出す従来の動作は変わりません。

.PARAMETER SummaryAll
    -SummaryFrom のとき、選択画面を出さず、含められるレポートをすべて比較サマリーの対象にします。

.PARAMETER SummaryFiles
    -SummaryFrom のとき、比較サマリーに含めるレポートのファイル名、または -SummaryFrom からの相対パス。
    カンマ区切りで複数指定できます。指定したとき選択画面は出しません。比較サマリーや対象外のファイルを指定するとエラーです。

.PARAMETER Open
    作成後に Excel で開きます。

.EXAMPLE
    .\New-PerfMetricsReport.ps1

    同階層の input ディレクトリに配置された .zip からレポート出力可能なものを自動認識し、選択ダイアログと出力条件の
    設定ダイアログを表示して、同階層の output ディレクトリへレポートを出力します。

.EXAMPLE
    .\New-PerfMetricsReport.ps1 -InputPath .\perf

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\New-PerfMetricsReport.ps1 .\perf_20261024141140-6jlezcax_20261024_231417.tar -From "2026-10-24 23:12" -To "2026-10-24 23:14" -Open

.EXAMPLE
    .\New-PerfMetricsReport.ps1 \\fileserver\efs-copy\logs -OutputPath .\reports

.EXAMPLE
    .\New-PerfMetricsReport.ps1 C:\tools\JMeter_Container_Metrics_Report_Tool\input\20261106\front_perf_all.zip -OutputPath C:\tools\JMeter_Container_Metrics_Report_Tool\output\20261106 -LatestPerService 6

    フロントコンテナの各サービスについて、最新の 6 件のブックと、それらを比べる比較サマリー (perf_summary_フロントコンテナ_<日時>.xlsx) を作成します。
    input\20261106 (ディレクトリ) を指定すると、front_perf_all.zip と back_perf_all.zip の両方を処理します。

.EXAMPLE
    .\New-PerfMetricsReport.ps1 C:\tools\JMeter_Container_Metrics_Report_Tool\input\20261106 -OutputPath .\reports -Service intra-api,sf-api -NoRecommendedMetrics

    intra-api と sf-api のタスクだけのブックと比較サマリーを作成し、サマリーに「追加を推奨するメトリクス」の欄を出力しません。

.EXAMPLE
    .\New-PerfMetricsReport.ps1 -SummaryFrom D:\reports\20261106

    D:\reports\20261106 配下のタスクのレポートから、含めるファイルを画面で選んで比較サマリーを再出力します (既定はすべて選択)。

.EXAMPLE
    .\New-PerfMetricsReport.ps1 -SummaryFrom D:\reports\20261106 -SummaryAll

    選択画面を出さず、そのディレクトリ配下の含められるレポートすべてで比較サマリーを再出力します。

.EXAMPLE
    .\New-PerfMetricsReport.ps1 -SummaryFrom D:\reports\20261106 -SummaryFiles perf_report_front.xlsx,back\perf_report_back.xlsx

    指定したレポートだけを対象に、比較サマリーを再出力します。
#>
#requires -Version 5.1
[CmdletBinding()]
param(
    [Parameter(Position = 0)][string]$InputPath = '',
    [Parameter(Position = 1)][string]$OutputPath = '',
    [string]$Title = '',
    [string]$From = '',
    [string]$To = '',
    [switch]$UseRecordedTime,
    [switch]$ConvertJfr,
    [string]$JavaPath = '',
    [ValidateRange(1, 1048570)][int]$MaxRows = 200000,
    [ValidateRange(0, 100000)][int]$LatestPerService = 0,
    [string[]]$Service = @(),
    [switch]$NoRecommendedMetrics,
    [switch]$NoItemGuide,
    [string]$ChartTimeUnit = 'auto',
    [string]$SummaryFrom = '',
    [switch]$SummaryAll,
    [string[]]$SummaryFiles = @(),
    [switch]$Open,
    [ValidateSet('auto', 'true', 'false')][string]$NoTxSeparatePool = 'auto'
)

#------------------------------------------------------------------------------
# Bootstrap (ASCII only).
# Windows PowerShell 5.1 reads a .ps1 saved without a BOM in the ANSI code page
# (CP932 on Japanese Windows) and the Japanese text in the program would break it.
# The program is therefore kept in the block comment below and is read back from
# this file with the right encoding: UTF-8 (with or without BOM), otherwise ANSI.
#------------------------------------------------------------------------------
if (-not $PSCommandPath) { throw 'Run this script from a saved .ps1 file (e.g. powershell -ExecutionPolicy Bypass -File .\New-PerfMetricsReport.ps1 ...).' }
$BootScriptDir = Split-Path -Parent $PSCommandPath
$BootBoundParams = @{}
foreach ($bk in $PSBoundParameters.Keys) { $BootBoundParams[$bk] = $PSBoundParameters[$bk] }
try {
    $BootText = [IO.File]::ReadAllText($PSCommandPath, (New-Object System.Text.UTF8Encoding($false, $true)))
} catch {
    $BootText = [IO.File]::ReadAllText($PSCommandPath, [System.Text.Encoding]::Default)
}
$BootMain = [regex]::Match($BootText, '(?s)<#PERFRPT-MAIN\r?\n(.*?)\r?\nPERFRPT-MAIN#>')
if (-not $BootMain.Success) { throw 'The program block (<#PERFRPT-MAIN ... PERFRPT-MAIN#>) was not found. Copy the whole script again.' }
& ([ScriptBlock]::Create($BootMain.Groups[1].Value)) @PSBoundParameters
return

<#PERFRPT-MAIN
[CmdletBinding()]
param(
    [string]$InputPath = '',
    [string]$OutputPath = '',
    [string]$Title = '',
    [string]$From = '',
    [string]$To = '',
    [switch]$UseRecordedTime,
    [switch]$ConvertJfr,
    [string]$JavaPath = '',
    [int]$MaxRows = 200000,
    [int]$LatestPerService = 0,
    [string[]]$Service = @(),
    [switch]$NoRecommendedMetrics,
    [switch]$NoItemGuide,
    [string]$ChartTimeUnit = 'auto',
    [string]$SummaryFrom = '',
    [switch]$SummaryAll,
    [string[]]$SummaryFiles = @(),
    [switch]$Open,
    [ValidateSet('auto', 'true', 'false')][string]$NoTxSeparatePool = 'auto'
)
# 比較サマリーのタイトル (-Title を指定したときは、その後ろに「比較サマリー」を付ける)
$CmpTitle = $(if ($Title) { $Title + '　比較サマリー' } else { '性能試験メトリクス 比較サマリー' })
if (-not $Title) { $Title = '性能試験メトリクス レポート' }
$ErrorActionPreference = 'Stop'
$Version = '3.9.6'
$ScriptDir = $(if ($BootScriptDir) { $BootScriptDir } else { (Get-Location).ProviderPath })
$DefaultInputDir = Join-Path $ScriptDir 'input'
$DefaultOutputDir = Join-Path $ScriptDir 'output'
$DefaultMaxRows = 200000
$DefaultInteractiveLatestPerService = 6
$ExcelMaxDataRows = 1048570
# perf-metrics.sh 3.0.0 ～ 3.3.1 が perf/jfr/ に書く PerfJfrCsv.java の SHA-256 (-ConvertJfr で実行してよいものか確かめる)
#   1 件目: 3.0.0 ～ 3.3.0 旧版 (2026-12-06 まで) / 2 件目: 3.3.0 以降 (ステージング書出し・jvm_start_ms 分離・マスク拡張)
$JfrJavaFrom = 'perf-metrics.sh 3.0.0 ～ 3.3.1'
$JfrJavaSha256 = @(
    'FF12E2218FF562D8E4F849FF0C749A757FC7E334F068121A845CC4A8BA5CCA7A',
    '7DDD6FD2E4FB43F4B4C329EB4745E4ECE572999B122A5F8B13D4E212E3556446'
)
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$Inv = [Globalization.CultureInfo]::InvariantCulture
$Utf8 = New-Object System.Text.UTF8Encoding($false)

function Write-Info([string]$Message) { Write-Host ('[{0}] {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message) }

#------------------------------------------------------------------------------
# コンソール進捗表示 (進捗率 0%～100% のログ行 + Write-Progress バー)
#------------------------------------------------------------------------------
$script:ProgressActivity = '性能試験メトリクス レポート出力処理中'
$script:ProgressId = 1
$script:ProgressActive = $false
$script:ProgressLastPct = -1
$script:ProgressInputBase = 0.0
$script:ProgressInputSpan = 0.0
$script:ProgressTaskBase = 0.0
$script:ProgressTaskSpan = 0.0
$script:ProgressTaskLabel = ''
$script:ProgressTaskIndex = 0
$script:ProgressTaskTotal = 0

function Get-ReportProgressPlan([int]$taskCount, [bool]$expectCmp, [bool]$expectGuide) {
    $prepEnd = 10.0
    $cmpSpan = $(if ($expectCmp) { 5.0 } else { 0.0 })
    $guideSpan = $(if ($expectGuide) { 5.0 } else { 0.0 })
    $tasksEnd = 100.0 - $cmpSpan - $guideSpan
    $taskSpan = $(if ($taskCount -gt 0) { ($tasksEnd - $prepEnd) / [double]$taskCount } else { 0.0 })
    return [pscustomobject]@{
        PrepEnd    = $prepEnd
        TaskSpan   = $taskSpan
        TasksEnd   = $tasksEnd
        CmpStart   = $tasksEnd
        CmpEnd     = $tasksEnd + $cmpSpan
        GuideStart = $tasksEnd + $cmpSpan
        GuideEnd   = 100.0
    }
}

function Format-ProgressLine([int]$percent, [string]$status, [string]$detail = '') {
    $p = [Math]::Max(0, [Math]::Min(100, $percent))
    $msg = ("[進捗 {0,3}%] {1}" -f $p, $status)
    if (-not [string]::IsNullOrEmpty($detail)) { $msg += ' - ' + $detail }
    return $msg
}

function Reset-ReportProgress() {
    $script:ProgressActive = $false
    $script:ProgressLastPct = -1
    $script:ProgressInputBase = 0.0
    $script:ProgressInputSpan = 0.0
    $script:ProgressTaskBase = 0.0
    $script:ProgressTaskSpan = 0.0
    $script:ProgressTaskLabel = ''
    $script:ProgressTaskIndex = 0
    $script:ProgressTaskTotal = 0
}

function Update-ReportProgress([double]$percent, [string]$status, [string]$detail = '', [bool]$log = $true) {
    $p = [int][Math]::Round($percent)
    if ($p -lt 0) { $p = 0 }
    if ($p -gt 100) { $p = 100 }
    if ($script:ProgressLastPct -ge 0 -and $p -lt $script:ProgressLastPct) { $p = $script:ProgressLastPct }
    $script:ProgressLastPct = $p
    $script:ProgressActive = $true
    $statusText = ("{0}% - {1}" -f $p, $status)
    try {
        if (-not [string]::IsNullOrEmpty($detail)) {
            Write-Progress -Id $script:ProgressId -Activity $script:ProgressActivity -Status $statusText -CurrentOperation $detail -PercentComplete $p
        } else {
            Write-Progress -Id $script:ProgressId -Activity $script:ProgressActivity -Status $statusText -PercentComplete $p
        }
    } catch { }
    if ($log) {
        Write-Info (Format-ProgressLine $p $status $detail)
    }
}

function Update-TaskSubProgress([double]$fraction, [string]$subDetail, [bool]$logIfWide = $false) {
    if (-not $script:ProgressActive -or $script:ProgressTaskSpan -le 0.0) { return }
    $f = [Math]::Max(0.0, [Math]::Min(0.99, $fraction))
    $pct = $script:ProgressTaskBase + ($script:ProgressTaskSpan * $f)
    $st = ("レポート出力処理中 ({0}/{1}): {2}" -f $script:ProgressTaskIndex, $script:ProgressTaskTotal, $script:ProgressTaskLabel)
    $shouldLog = ($logIfWide -and $script:ProgressTaskSpan -ge 15.0)
    Update-ReportProgress $pct $st $subDetail $shouldLog
}

function Complete-ReportProgress([string]$summary = '', [bool]$log = $true) {
    if ($log -and $summary -ne '') {
        Update-ReportProgress 100 $summary '' $true
    }
    if ($script:ProgressActive) {
        try {
            Write-Progress -Id $script:ProgressId -Activity $script:ProgressActivity -Status '100% - 完了' -Completed
        } catch { }
    }
    Reset-ReportProgress
}

#------------------------------------------------------------------------------
# スタイル (styles.xml の cellXfs の並び)
#------------------------------------------------------------------------------
$S_TITLE = 1; $S_NOTE = 2; $S_SEC = 3; $S_HDR = 4; $S_TEXT = 5; $S_TEXTC = 6; $S_INT = 7; $S_DEC1 = 8; $S_DEC2 = 9
$S_PCT = 10; $S_DT = 11; $S_KEY = 12; $S_SEVH = 13; $S_SEVM = 14; $S_SEVL = 15; $S_WRAP = 16; $S_BAND = 17; $S_MUTED = 18
$S_DEC3 = 19; $S_TEXTB = 20; $S_NOTEW = 21; $S_DEC1B = 22; $S_INTB = 23; $S_COLKEY = 24; $S_HEAD = 25; $S_PCTB = 26
$S_BIG = 27; $S_WRAPB = 28; $S_DEC2B = 29; $S_DESC = 30; $S_DTS = 31; $S_DTMS = 32
$FMTS = @{ text = $S_TEXT; textc = $S_TEXTC; wrap = $S_WRAP; int = $S_INT; dec1 = $S_DEC1; dec2 = $S_DEC2; dec3 = $S_DEC3; pct = $S_PCT; dt = $S_DT; dts = $S_DTS; dtms = $S_DTMS }
# 値を丸める桁数 (ファイルを小さくするため。表示は書式に従う)
$ROUND = @{ int = 0; dec1 = 2; dec2 = 3; dec3 = 4; pct = 4 }
$NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
$FONT = '<a:latin typeface="Meiryo UI"/><a:ea typeface="Meiryo UI"/><a:cs typeface="Meiryo UI"/>'

$StylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="8">
<numFmt numFmtId="164" formatCode="yyyy/mm/dd hh:mm:ss"/>
<numFmt numFmtId="165" formatCode="yyyy/mm/dd hh:mm"/>
<numFmt numFmtId="166" formatCode="#,##0.0"/>
<numFmt numFmtId="167" formatCode="0.0%"/>
<numFmt numFmtId="170" formatCode="#,##0.00"/>
<numFmt numFmtId="171" formatCode="#,##0.000"/>
<numFmt numFmtId="172" formatCode="mm/dd hh:mm"/>
<numFmt numFmtId="173" formatCode="yyyy/mm/dd hh:mm:ss.000"/>
</numFmts>
<fonts count="10">
<font><sz val="10"/><color rgb="FF000000"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="10"/><color rgb="FF000000"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="16"/><color rgb="FF000000"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><sz val="9"/><color rgb="FF595959"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="11"/><color rgb="FF000000"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><i/><sz val="9"/><color rgb="FF808080"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><sz val="8"/><color rgb="FF7F7F7F"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="12"/><color rgb="FF000000"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><sz val="9"/><color rgb="FF262626"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
</fonts>
<fills count="8">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF404040"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFD9D9D9"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF262626"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFBFBFBF"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE7E7E7"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="4">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>
<border><left style="thin"><color rgb="FF808080"/></left><right style="thin"><color rgb="FF808080"/></right><top style="thin"><color rgb="FF808080"/></top><bottom style="thin"><color rgb="FF808080"/></bottom><diagonal/></border>
<border><left/><right/><top/><bottom style="medium"><color rgb="FF000000"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="33">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="5" fillId="0" borderId="3" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="2" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="3" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="170" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="2" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="6" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="171" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="166" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="3" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="7" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="8" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="167" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="8" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="170" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="9" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="172" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="173" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="3">
<dxf><font><b/><color rgb="FFFFFFFF"/></font><fill><patternFill patternType="solid"><fgColor rgb="FF404040"/><bgColor rgb="FF404040"/></patternFill></fill></dxf>
<dxf><font><b/><color rgb="FF000000"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFBFBFBF"/><bgColor rgb="FFBFBFBF"/></patternFill></fill></dxf>
<dxf><font><color rgb="FF000000"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFE7E7E7"/><bgColor rgb="FFE7E7E7"/></patternFill></fill></dxf>
</dxfs>
<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>
'@

#------------------------------------------------------------------------------
# 共通関数
#------------------------------------------------------------------------------
function X([string]$s) { return [PerfRpt]::X($s) }
function Quote-Sheet([string]$s) { return "'" + $s.Replace("'", "''") + "'" }
# jboss-cli のアドレスに書く名前。英数字・_ . - 以外を含むときは " で囲む (perf-metrics.sh の pm_cli_quote と同じ規則)
function Cli-Name([string]$s) { if ($s -cmatch '^[A-Za-z0-9_.-]+$') { return $s }; return '"' + $s.Replace('\', '\\').Replace('"', '\"') + '"' }
function V2([object]$v, [string]$f) { return @{ V = $v; F = $f } }
function N0($v) { if ($null -eq $v) { return '－' }; return ([double]$v).ToString('#,0', $Inv) }
function N1($v) { if ($null -eq $v) { return '－' }; return ([double]$v).ToString('#,0.0', $Inv) }
function N2($v) { if ($null -eq $v) { return '－' }; return ([double]$v).ToString('#,0.00', $Inv) }
function P0($v) { if ($null -eq $v) { return '－' }; return ([double]$v * 100).ToString('0', $Inv) + '%' }
function P1($v) { if ($null -eq $v) { return '－' }; return ([double]$v * 100).ToString('0.0', $Inv) + '%' }
function RUp([double]$x, [double]$step) { return [Math]::Ceiling($x / $step - 0.000001) * $step }
# Fargate (Linux) のタスクサイズ: vCPU・最小/最大メモリ (MiB)・有効メモリ一覧 (MiB)・必要 Linux プラットフォームバージョン
#   8 / 16 / 32 vCPU は AWS Fargate Linux プラットフォームバージョン 1.4.0 以上が必要。
#   32 vCPU は離散値 (60 GB = 61440 / 120 GB = 122880 / 244 GB = 249856 MiB)。上限超過時は $null を返す。
function Fg-StepMems([int]$minM, [int]$maxM, [int]$stepM) {
    $a = New-Object System.Collections.Generic.List[double]
    for ($m = $minM; $m -le $maxM; $m += $stepM) { $a.Add([double]$m) }
    return , $a.ToArray()
}
$FgSize = @(
    @(0.25, 512,   2048,   [double[]]@(512, 1024, 2048), ''),
    @(0.5,  1024,  4096,   (Fg-StepMems 1024 4096 1024), ''),
    @(1,    2048,  8192,   (Fg-StepMems 2048 8192 1024), ''),
    @(2,    4096,  16384,  (Fg-StepMems 4096 16384 1024), ''),
    @(4,    8192,  30720,  (Fg-StepMems 8192 30720 1024), ''),
    @(8,    16384, 61440,  (Fg-StepMems 16384 61440 4096), '1.4.0'),
    @(16,   32768, 122880, (Fg-StepMems 32768 122880 8192), '1.4.0'),
    @(32,   61440, 249856, [double[]]@(61440, 122880, 249856), '1.4.0')
)
function FgPvAllows([string]$minPv, [string]$pv) {
    if ([string]::IsNullOrEmpty($minPv) -or [string]::IsNullOrWhiteSpace($pv) -or $pv -ieq 'LATEST') { return $true }
    try { return ([Version]($pv -replace '[^0-9.]', '') -ge [Version]$minPv) } catch { return $true }
}
function FgPick([double]$v, [string]$pv = '') {
    foreach ($z in $FgSize) {
        if (-not (FgPvAllows ([string]$z[4]) $pv)) { continue }
        if ([double]$z[0] -ge $v - 0.000001) { return , $z }
    }
    return $null
}
function FgForMem([double]$mem, [string]$pv = '') {
    foreach ($z in $FgSize) {
        if (-not (FgPvAllows ([string]$z[4]) $pv)) { continue }
        if ([double]$z[2] -ge $mem - 0.000001) { return , $z }
    }
    return $null
}
function FgMinMem($z, [double]$needMem) {
    if ($null -eq $z) { return $null }
    foreach ($m in $z[3]) { if ([double]$m -ge $needMem - 0.000001) { return [double]$m } }
    return $null
}
function FgMatch([double]$needVcpu, [double]$needMem, [string]$pv = '') {
    foreach ($z in $FgSize) {
        if (-not (FgPvAllows ([string]$z[4]) $pv)) { continue }
        if ([double]$z[0] -lt $needVcpu - 0.000001) { continue }
        $mm = FgMinMem $z $needMem
        if ($null -ne $mm) {
            return [pscustomobject]@{ Vcpu = [double]$z[0]; Mem = [double]$mm; MinMem = [double]$z[1]; MaxMem = [double]$z[2]; MinPv = [string]$z[4]; Row = $z }
        }
    }
    return $null
}
function FgPvNote($z) {
    if ($null -ne $z -and [string]$z[4] -ne '') { return ' (Linux プラットフォームバージョン ' + [string]$z[4] + ' 以上が必要)' }
    return ''
}
function FgMemDesc($z) {
    if ($null -eq $z) { return '' }
    if ([double]$z[0] -eq 32) { return '61,440 / 122,880 / 249,856 MiB (60 / 120 / 244 GB)' }
    return (N0 $z[1]) + '〜' + (N0 $z[2]) + ' MiB'
}
function SerialText([double]$x) {
    $dt = [DateTime]::FromOADate($x)
    return $dt.ToString('yyyy/MM/dd HH:mm:ss', $Inv)
}
# 期間の長さ (秒) → 「時:分:秒」。24 時間以上は時間を通算する (26 時間 = 26:00:00)
function Dur-Text($sec) {
    if ($null -eq $sec) { return '－' }
    $ts = [TimeSpan]::FromSeconds([Math]::Round([Math]::Max(0.0, [double]$sec)))
    return ([int][Math]::Floor($ts.TotalHours)).ToString('00', $Inv) + ':' + $ts.ToString('mm\:ss', $Inv)
}
# 期間の長さ (秒) → 「約 N 時間 M 分」「約 N 分 S 秒」「N 秒」(概要の文章用)
function Dur-Jp($sec) {
    if ($null -eq $sec) { return '－' }
    $s = [int][Math]::Round([Math]::Max(0.0, [double]$sec))
    if ($s -ge 3600) { $h = [int][Math]::Floor($s / 3600); $m = [int][Math]::Round(($s % 3600) / 60.0); if ($m -eq 60) { $h++; $m = 0 }; return '約 ' + $h + ' 時間' + $(if ($m -gt 0) { ' ' + $m + ' 分' } else { '' }) }
    if ($s -ge 60) { $m = [int][Math]::Floor($s / 60); $r = $s % 60; return '約 ' + $m + ' 分' + $(if ($r -gt 0) { ' ' + $r + ' 秒' } else { '' }) }
    return [string]$s + ' 秒'
}
# 表示幅の目安 (全角 = 2、半角 = 1 に近い値)
function Units([string]$s) {
    if ([string]::IsNullOrEmpty($s)) { return 0.0 }
    $nb = $Utf8.GetByteCount($s); $asc = 0
    foreach ($ch in $s.ToCharArray()) { if ([int]$ch -lt 128) { $asc++ } }
    $na = $nb - $asc
    return ($nb - $na) + $na / 3 * 2
}
function WrapHt([string]$s, [double]$width) {
    if ([string]::IsNullOrEmpty($s)) { return 0 }
    $l = 0
    foreach ($part in $s.Split("`n")) { $l += [Math]::Truncate((Units $part) / ($width * 0.95)) + 1 }
    if ($l -le 1) { return 0 }
    return [Math]::Min(409, $l * 15 + 3)
}
# 6 行目 ($S_COLKEY、8pt 折り返し) の行高を列幅から求める
function ColKeyHt([string]$s, [double]$width) {
    if ([string]::IsNullOrEmpty($s)) { return 13.5 }
    $cap = [Math]::Max(4.0, $width * 1.15)
    $l = 0
    foreach ($part in $s.Split("`n")) { $l += [int][Math]::Ceiling([Math]::Max(1.0, (Units $part)) / $cap) }
    if ($l -le 1) { return 13.5 }
    return [Math]::Min(42.0, [Math]::Round($l * 10.5 + 3.0, 1))
}

# セル
function StrC([string]$ref, [string]$s, [int]$st) { return '<c r="' + $ref + '" s="' + $st + '" t="inlineStr"><is><t xml:space="preserve">' + (X $s) + '</t></is></c>' }
function NumC([string]$ref, $v, [int]$st) { $t = [PerfRpt]::NStr($v); if ($t -eq '') { return '<c r="' + $ref + '" s="' + $st + '"/>' }; return '<c r="' + $ref + '" s="' + $st + '"><v>' + $t + '</v></c>' }
function EmptyC([string]$ref, [int]$st) { return '<c r="' + $ref + '" s="' + $st + '"/>' }
function Row([int]$r, [string]$cells, [double]$ht) {
    if ($ht -gt 0) { return '<row r="' + $r + '" ht="' + $ht.ToString($Inv) + '" customHeight="1">' + $cells + '</row>' }
    return '<row r="' + $r + '">' + $cells + '</row>'
}
function Ws-Begin([string]$tab, [bool]$fit, [int]$xs, [int]$ys, [bool]$selected, [int]$zoom) {
    $s = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<worksheet ' + $NS + '>'
    $s += '<sheetPr><tabColor rgb="' + $tab + '"/>' + $(if ($fit) { '<pageSetUpPr fitToPage="1"/>' } else { '' }) + '</sheetPr>'
    $s += '<sheetViews><sheetView' + $(if ($selected) { ' tabSelected="1"' } else { '' }) + ' showGridLines="0" zoomScale="' + $zoom + '" zoomScaleNormal="' + $zoom + '" workbookViewId="0">'
    if ($xs -gt 0 -or $ys -gt 0) {
        $tl = $COLN[$xs + 1] + ($ys + 1)
        $pane = $(if ($xs -gt 0 -and $ys -gt 0) { 'bottomRight' } elseif ($ys -gt 0) { 'bottomLeft' } else { 'topRight' })
        $s += '<pane' + $(if ($xs -gt 0) { ' xSplit="' + $xs + '"' } else { '' }) + $(if ($ys -gt 0) { ' ySplit="' + $ys + '"' } else { '' }) + ' topLeftCell="' + $tl + '" activePane="' + $pane + '" state="frozen"/>'
        $s += '<selection pane="' + $pane + '" activeCell="' + $tl + '" sqref="' + $tl + '"/>'
    } else { $s += '<selection activeCell="A1" sqref="A1"/>' }
    $s += '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
    return $s
}
function Ws-End([string]$orient, [bool]$fit, [bool]$drawing, [string]$repTitle, [string]$extra) {
    $s = $extra
    $s += '<pageMargins left="0.4" right="0.4" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>'
    $s += '<pageSetup paperSize="9" orientation="' + $orient + '"' + $(if ($fit) { ' fitToWidth="1" fitToHeight="0"' } else { '' }) + '/>'
    $hf = '&L&"Meiryo UI,Regular"&9' + $repTitle + '&R&"Meiryo UI,Regular"&9&A'
    $s += '<headerFooter><oddHeader>' + (X $hf) + '</oddHeader><oddFooter>' + (X '&C&"Meiryo UI,Regular"&9&P / &N') + '</oddFooter></headerFooter>'
    if ($drawing) { $s += '<drawing r:id="rId1"/>' }
    return $s + '</worksheet>'
}
function Merges([System.Collections.Generic.List[string]]$m) {
    if ($m.Count -eq 0) { return '' }
    $s = '<mergeCells count="' + $m.Count + '">'; foreach ($x in $m) { $s += '<mergeCell ref="' + $x + '"/>' }; return $s + '</mergeCells>'
}
function Wrap-Stat($s) {
    if ($null -eq $s) { return $null }
    return [pscustomobject]@{ Max = $s.Max; Min = $s.Min; Avg = $s.Avg; P95 = $s.P95; N = [int]$s.N; Sum = $s.Sum }
}
function Stat($list) {
    if ($null -eq $list -or $list.Count -eq 0) { return $null }
    return Wrap-Stat ([PerfRpt]::StatOf($list))
}
function NewList() { return , (New-Object 'System.Collections.Generic.List[double]') }

#------------------------------------------------------------------------------
# 行ごとに何度も呼ぶ処理 (CSV の分解・数値化・列の計算・丸め・時刻・行の XML 出力)。
# PowerShell の関数呼び出しは 1 回が重いため、同じ計算をコンパイルした静的メソッドで行う。
# セルの値・丸め・XML は元の実装と同じになるようにしてある。
#------------------------------------------------------------------------------
$PerfRptSource = @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;

public class PerfRptTable {
    public string Name;
    public string[] H;
    public bool SyntheticEpoch;
    public Hashtable I;
    public List<string[]> Rows;
}

public class PerfPivot {
    public PerfRptTable T;
    public List<string> Groups;
}

public class PerfCsvRange {
    public double MinEp, MaxEp;
    public double FirstEp, LastEp;
    public bool HasEpoch;
    public string FirstTs, LastTs;
}

public class PerfStat {
    public double Max;
    public double Min;
    public double Avg;
    public double P95;
    public double Sum;
    public int N;
}

public class PerfRpt {
    public static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    public static bool UseRecorded = false;
    public static double RecOffset = 0;
    public static string PendingWarning = "";
    static Dictionary<long, double> Off = new Dictionary<long, double>();
    static readonly int[] EmptyInts = new int[0];
    static readonly Regex OffNoColon = new Regex("([+-][0-9]{2})([0-9]{2})$", RegexOptions.Compiled);
    static readonly Regex WallClock = new Regex(@"^\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})[ T]+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?", RegexOptions.Compiled);
    static readonly Regex Zulu = new Regex("Z$", RegexOptions.Compiled);
    static readonly string[] TsOff = new string[] {
        "yyyy-MM-dd'T'HH:mm:sszzz", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFFzzz",
        "yyyy-MM-dd HH:mm:sszzz", "yyyy-MM-dd HH:mm:ss.FFFFFFFzzz" };
    static readonly string[] TsPlain = new string[] {
        "yyyy-MM-dd'T'HH:mm:ss", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFF",
        "yyyy-MM-dd HH:mm:ss", "yyyy-MM-dd HH:mm:ss.FFFFFFF" };
    // スレッド名 (top -H の 15 文字) → 用途。perf-metrics.sh の tgroup (PM_TGROUP_AWK) と同じ型・順序にしてある
    // (変えるときは両方を直す。test/report/check_report_script.py が食い違いを調べる)
    static readonly Regex TgGc = new Regex("^(GC Thread|G1 |ZWorker|ZDirector|ZDriver|ZUncommit|ZStat|Shenandoah|ParGC|PSPromo|ConcGC)", RegexOptions.Compiled);
    static readonly Regex TgJit = new Regex("^(C1 CompilerThre|C2 CompilerThre|JVMCI)", RegexOptions.Compiled);
    static readonly Regex TgJfr = new Regex("^JFR ", RegexOptions.Compiled);
    static readonly Regex TgVm = new Regex("^(VM Thread|VM Periodic|Service Thread|Monitor Deflati|Signal Dispatch|Reference Handl|Finalizer|Common-Cleaner|Notification Th|Attach Listene|Sweeper|process reaper)", RegexOptions.Compiled);
    static readonly Regex TgJboss = new Regex("^(MSC service|ServerService|management|DeploymentScan|Transaction|Periodic Recov|IdleRemover|Reference Reape|Controller Boo|ElytronTimer)", RegexOptions.Compiled);
    static readonly Regex TgIo = new Regex("( I/O-[0-9]*$| Accept$)", RegexOptions.Compiled);
    static readonly Regex TgTask = new Regex(" task-[0-9]*$", RegexOptions.Compiled);
    static readonly Regex TgEe = new Regex("^(EE-Managed|EJB default|EJB )", RegexOptions.Compiled);

    public static string[] ExcelColumnNames() {
        string[] names = new string[16385]; // A through XFD (Open XML worksheet limit)
        names[0] = "";
        for (int i = 1; i < names.Length; i++) names[i] = names[(i - 1) / 26] + (char)('A' + (i - 1) % 26);
        return names;
    }

    public static void ResetTz() { Off = new Dictionary<long, double>(); }

    static object Unwrap(object o) {
        if (o == null) return null;
        Type t = o.GetType();
        if (t == typeof(string) || t == typeof(double) || t == typeof(int) || t == typeof(long) || t == typeof(float) || t == typeof(decimal)) return o;
        if (t.FullName == "System.Management.Automation.PSObject") {
            PropertyInfo p = t.GetProperty("BaseObject");
            if (p != null) return p.GetValue(o, null);
        }
        return o;
    }

    public static object D(object s) {
        if (s == null) return null;
        s = Unwrap(s);
        if (s == null) return null;
        if (s is double) return s;
        if (s is int) return (double)(int)s;
        if (s is long) return (double)(long)s;
        if (s is decimal) return (double)(decimal)s;
        if (s is float) return (double)(float)s;
        if (s is short) return (double)(short)s;
        if (s is byte) return (double)(byte)s;
        string t = s as string;
        if (t == null) t = Convert.ToString(s, Inv);
        if (t == null || t.Length == 0 || t == "-") return null;
        double v;
        if (double.TryParse(t, NumberStyles.Float, Inv, out v)) {
            if (double.IsNaN(v) || double.IsInfinity(v)) return null;
            return v;
        }
        return null;
    }

    static object AsPsDouble(object o) {
        o = Unwrap(o);
        if (o == null) return null;
        if (o is double) return o;
        if (o is int) return (double)(int)o;
        if (o is long) return (double)(long)o;
        if (o is float) return (double)(float)o;
        if (o is decimal) return (double)(decimal)o;
        if (o is short) return (double)(short)o;
        if (o is byte) return (double)(byte)o;
        return Convert.ToDouble(o, Inv);
    }

    public static DateTime? RecordedDateTime(string s) {
        if (string.IsNullOrEmpty(s)) return null;
        Match m = WallClock.Match(s);
        if (!m.Success) return null;
        try {
            return new DateTime(int.Parse(m.Groups[1].Value, Inv), int.Parse(m.Groups[2].Value, Inv),
                int.Parse(m.Groups[3].Value, Inv), int.Parse(m.Groups[4].Value, Inv), int.Parse(m.Groups[5].Value, Inv),
                m.Groups[6].Success ? int.Parse(m.Groups[6].Value, Inv) : 0);
        } catch (ArgumentOutOfRangeException) { return null; }
    }

    public static object TimestampEpoch(string s) {
        if (string.IsNullOrWhiteSpace(s)) return null;
        s = s.Trim();
        object number = D(s);
        if (number != null) return number;
        s = OffNoColon.Replace(s, "$1:$2");
        s = Zulu.Replace(s, "+00:00");
        DateTimeOffset dto;
        if (DateTimeOffset.TryParseExact(s, TsOff, Inv, DateTimeStyles.None, out dto)) {
            return (dto.UtcDateTime - new DateTime(1970, 1, 1)).TotalSeconds;
        }
        DateTime dt;
        if (DateTime.TryParseExact(s, TsPlain, Inv, DateTimeStyles.None, out dt)) {
            return (dt - new DateTime(1970, 1, 1)).TotalSeconds - RecOffset;
        }
        return null;
    }

    public static string[] SplitCsv(string line) {
        if (line == null) return new string[0];
        if (line.IndexOf('"') < 0) return line.Split(',');
        List<string> fields = new List<string>();
        StringBuilder value = new StringBuilder();
        bool quoted = false;
        for (int i = 0; i < line.Length; i++) {
            char c = line[i];
            if (c == '"') {
                if (quoted && i + 1 < line.Length && line[i + 1] == '"') { value.Append('"'); i++; }
                else quoted = !quoted;
            } else if (c == ',' && !quoted) {
                fields.Add(value.ToString());
                value.Length = 0;
            } else value.Append(c);
        }
        fields.Add(value.ToString());
        return fields.ToArray();
    }

    // 読み込み中の物理行の番号と、引用符が閉じないままファイルが終わったレコードの開始行 (0 = なし)。
    // ReadCsv / ReadMetadata / TimeRange の先頭で ResetReader() で戻す。
    [ThreadStatic] static int LineNo;
    [ThreadStatic] static int UnclosedAt;
    [ThreadStatic] static string HeaderNote;

    static void ResetReader() { LineNo = 0; UnclosedAt = 0; HeaderNote = ""; }

    // ヘッダの補正・引用符の閉じ忘れの警告 (ファイル名付き)。何も無ければ空文字列
    static string ReaderWarnings(string source) {
        string w = HeaderNote ?? "";
        if (UnclosedAt > 0)
            w += string.Format(Inv, " {0}: {1} 行目から引用符 (\") が閉じていないため、そこからファイルの終わりまでを読み飛ばしました", source, UnclosedAt);
        return w.Trim();
    }

    // A quoted value can span physical lines. Use the same record boundaries for
    // report generation, metadata and the directory/ZIP selection preview.
    static string[] ReadRecord(TextReader reader) {
        string line;
        do { line = reader.ReadLine(); if (line != null) LineNo++; } while (line != null && line.Length == 0);
        if (line == null) return null;
        if (line.IndexOf('"') < 0) return line.Split(',');
        int start = LineNo;
        StringBuilder record = null;
        bool open = false;
        for (;;) {
            for (int i = line.IndexOf('"'); i >= 0; i = line.IndexOf('"', i + 1)) open = !open;
            if (record != null) record.Append('\n').Append(line);
            if (!open) return SplitCsv(record == null ? line : record.ToString());
            if (record == null) record = new StringBuilder(line);
            line = reader.ReadLine();
            if (line == null) {
                // 収集中のファイルの最後の行が途中で切れている場合など。黙って捨てず、警告に出す
                UnclosedAt = start;
                return null;
            }
            LineNo++;
        }
    }

    // ヘッダ補正で付けた名前 (見出しが空の列)。値も空なら「CSV 原文」に載せない
    public const string UnnamedPrefix = "(見出しなし ";
    public static bool IsUnnamed(string key) { return key != null && key.StartsWith(UnnamedPrefix, StringComparison.Ordinal); }
    public static bool ColumnEmpty(PerfRptTable t, string key) {
        int c = Col(t, key);
        if (c < 0) return true;
        foreach (string[] r in t.Rows) if (c < r.Length && !string.IsNullOrEmpty(r[c])) return false;
        return true;
    }

    static PerfRptTable FromHeader(string source, string[] header) {
        PerfRptTable t = new PerfRptTable();
        t.Name = source;
        t.H = header;
        t.I = new Hashtable(StringComparer.OrdinalIgnoreCase);
        t.Rows = new List<string[]>();
        // 見出しが空の列は「(見出しなし N 列目)」、重複した見出しは 2 つ目以降を「名前 (N 列目)」にして読み続ける
        // (最初の列を正として使う)。どちらも警告に出す。行末のカンマで空の見出しが付いた CSV も読める。
        int empty = 0;
        List<string> dup = new List<string>();
        for (int i = 0; i < header.Length; i++) {
            string key = header[i] == null ? "" : header[i].Trim();
            if (key.Length == 0) { key = UnnamedPrefix + (i + 1).ToString(Inv) + " 列目)"; empty++; }
            else if (t.I.ContainsKey(key)) { dup.Add(string.Format(Inv, "'{0}' ({1} 列目)", key, i + 1)); key = key + " (" + (i + 1).ToString(Inv) + " 列目)"; }
            while (t.I.ContainsKey(key)) key = key + "_";
            header[i] = key;
            t.I.Add(key, i);
        }
        if (empty > 0) HeaderNote += string.Format(Inv, " {0}: 見出しが空の列が {1} 個あります (列番号を見出しにして読み込みました)", source, empty);
        if (dup.Count > 0) HeaderNote += string.Format(Inv, " {0}: 見出しが重複しています: {1} (最初の列を使い、重複した列は列番号付きの名前にしました)", source, string.Join(", ", dup.ToArray()));
        return t;
    }

    static int JfrMillis(PerfRptTable t, string source) {
        return string.Equals(Path.GetFileName(source), "jfr_gc.csv", StringComparison.OrdinalIgnoreCase) ? Col(t, "epoch_ms") : -1;
    }

    static object RowEpoch(string[] row, int ei, int ti, int mi) {
        if (mi >= 0) {
            object em = V(row, mi);
            if (em != null) return (double)em / 1000.0;
        }
        object e = V(row, ei);
        if (e == null && ti >= 0) e = TimestampEpoch(row[ti]);
        return e;
    }

    public static PerfCsvRange TimeRange(TextReader reader, string source) {
        ResetReader();
        string[] header = ReadRecord(reader);
        if (header == null) return null;
        PerfRptTable t = FromHeader(source, header);
        int ei = Col(t, "epoch"), ti = Col(t, "timestamp"), mi = JfrMillis(t, source);
        if (ei < 0 && ti < 0 && mi < 0) return null;
        PerfCsvRange range = null;
        string[] row;
        while ((row = ReadRecord(reader)) != null) {
            if (row.Length != header.Length) continue;
            bool rowHasEp = (mi >= 0 && V(row, mi) != null) || (ei >= 0 && V(row, ei) != null);
            object value = RowEpoch(row, ei, ti, mi);
            if (value == null) continue;
            double e = (double)value;
            if (range == null) range = new PerfCsvRange { MinEp = e, MaxEp = e, FirstEp = e, LastEp = e, HasEpoch = rowHasEp };
            else {
                if (e < range.MinEp) range.MinEp = e;
                if (e > range.MaxEp) range.MaxEp = e;
                range.LastEp = e;
                if (rowHasEp) range.HasEpoch = true;
            }
            if (ti >= 0 && RecordedDateTime(row[ti]).HasValue) {
                if (range.FirstTs == null) range.FirstTs = row[ti];
                range.LastTs = row[ti];
            }
        }
        return range;
    }

    public static PerfRptTable ReadMetadata(TextReader reader, string source, string[] legacyCategories) {
        ResetReader();
        PendingWarning = "";
        string[] first = ReadRecord(reader);
        if (first == null) return null;
        // The original collector starts with a data row (normally perf,version,...).
        // Recognize its category, never infer this format from the number of columns.
        bool legacy = Array.Exists(legacyCategories, delegate(string cat) {
            return string.Equals(first[0], cat, StringComparison.OrdinalIgnoreCase);
        }) && !Array.Exists(first, delegate(string field) {
            string key = field.Trim();
            return string.Equals(key, "category", StringComparison.OrdinalIgnoreCase)
                || string.Equals(key, "key", StringComparison.OrdinalIgnoreCase)
                || string.Equals(key, "value", StringComparison.OrdinalIgnoreCase);
        });
        PerfRptTable t = FromHeader(source, legacy ? new string[] { "category", "key", "value" } : first);
        string[] row = legacy ? first : ReadRecord(reader);
        while (row != null) {
            if (row.Length == t.H.Length) t.Rows.Add(row);
            row = ReadRecord(reader);
        }
        PendingWarning = ReaderWarnings(source);
        return t;
    }

    public static object ReadCsv(string path, string name, double from, double to) {
        return ReadCsv(path, name, from, to, true);
    }

    public static object ReadCsv(string path, string name, double from, double to, bool useTime) {
        PendingWarning = "";
        ResetReader();
        if (string.IsNullOrEmpty(path) || !File.Exists(path)) return null;
        using (StreamReader sr = new StreamReader(path, new UTF8Encoding(false), true, 1048576)) {
            string[] header = ReadRecord(sr);
            if (header == null) return null;
            PerfRptTable t = FromHeader(path, header);
            t.Name = name;
            int ei = useTime ? Col(t, "epoch") : -1, ti = useTime ? Col(t, "timestamp") : -1;
            int mi = useTime ? JfrMillis(t, name) : -1;
            bool addEpoch = ei < 0 && (ti >= 0 || mi >= 0);
            if (addEpoch) {
                t.SyntheticEpoch = true;
                Array.Resize(ref t.H, header.Length + 1);
                t.H[header.Length] = "epoch";
                t.I.Add("epoch", header.Length);
            }
            int invalidTime = 0, invalidWidth = 0;
            string[] row;
            while ((row = ReadRecord(sr)) != null) {
                if (row.Length != header.Length) { invalidWidth++; continue; }
                if (ei >= 0 || ti >= 0 || mi >= 0) {
                    object e = RowEpoch(row, ei, ti, mi);
                    if (e == null) { invalidTime++; continue; }
                    double ed = (double)e;
                    if (ed < from || ed > to) continue;
                    if (addEpoch) Array.Resize(ref row, t.H.Length);
                    row[addEpoch ? header.Length : ei] = ed.ToString("R", Inv);
                }
                t.Rows.Add(row);
            }
            if (invalidTime > 0) PendingWarning = string.Format(Inv, "{0}: timestamp/epoch を解釈できない {1} 行をスキップしました", path, invalidTime);
            if (invalidWidth > 0) PendingWarning += string.Format(Inv, " {0}: ヘッダと列数が異なる {1} 行をスキップしました", path, invalidWidth);
            string rw = ReaderWarnings(path);
            if (rw.Length > 0) PendingWarning += " " + rw;
            PendingWarning = PendingWarning.Trim();
            if (useTime) SortByEpoch(t);
            return t;
        }
    }

    static double EpochSortKey(string[] row, int ei) {
        if (row == null || ei >= row.Length) return double.PositiveInfinity;
        string s = row[ei];
        if (s == null) return double.PositiveInfinity;
        int len = s.Length;
        if (len == 0 || (len == 1 && s[0] == '-')) return double.PositiveInfinity;
        // Fast path for plain non-negative ASCII integer/decimal epochs (e.g. "1700000000" or "1700000000.123")
        long intPart = 0;
        int i = 0;
        if (len <= 18 && s[0] >= '0' && s[0] <= '9') {
            while (i < len) {
                char c = s[i];
                if (c < '0' || c > '9') break;
                intPart = intPart * 10 + (c - '0');
                i++;
            }
            if (i == len) return (double)intPart;
            if (s[i] == '.' && i + 1 < len && (len - i - 1) <= 6) {
                i++;
                long frac = 0;
                double div = 1.0;
                bool ok = true;
                while (i < len) {
                    char c = s[i++];
                    if (c < '0' || c > '9') { ok = false; break; }
                    frac = frac * 10 + (c - '0');
                    div *= 10.0;
                }
                if (ok) return (double)intPart + (double)frac / div;
            }
        }
        double v;
        if (double.TryParse(s, NumberStyles.Float, Inv, out v) && !double.IsNaN(v) && !double.IsInfinity(v)) return v;
        return double.PositiveInfinity;
    }

    // Interval calculations need chronological order, stable within an epoch.
    // Fast path: scan without allocations when already non-decreasing.
    public static void SortByEpoch(PerfRptTable t) {
        if (t == null || t.Rows == null || t.Rows.Count < 2) return;
        int ei = Col(t, "epoch");
        if (ei < 0) return;
        List<string[]> src = t.Rows;
        int n = src.Count;
        double prev = double.NegativeInfinity;
        int invAt = -1;
        for (int i = 0; i < n; i++) {
            double e = EpochSortKey(src[i], ei);
            if (e < prev) { invAt = i; break; }
            prev = e;
        }
        if (invAt < 0) return;
        int[] order = new int[n];
        double[] key = new double[n];
        for (int i = 0; i < n; i++) {
            order[i] = i;
            key[i] = EpochSortKey(src[i], ei);
        }
        Array.Sort(order, delegate(int a, int b) {
            int c = key[a].CompareTo(key[b]);
            if (c != 0) return c;
            return a.CompareTo(b);
        });
        List<string[]> rows = new List<string[]>(n);
        for (int i = 0; i < n; i++) rows.Add(src[order[i]]);
        t.Rows = rows;
    }

    // key の列が数値でない (空欄の) 行の cols の列を空欄にし、変えた行の数を返す。
    // perf-metrics.sh 3.1.0 までの cpu_sched.csv は、前回の CPU 時間が無い区間 (JBoss の起動直後) に
    // 合計 (jboss_cpu_cores) を空欄にしたまま GC・JIT・アプリを 0.000 と書いていたため、その 0 を実測として扱わない
    public static int BlankUnlessPresent(PerfRptTable t, string key, string[] cols) {
        int ki = Col(t, key);
        if (ki < 0 || cols == null || t.Rows == null) return 0;
        List<int> idx = new List<int>();
        foreach (string c in cols) { int i = Col(t, c); if (i >= 0) idx.Add(i); }
        int n = 0;
        foreach (string[] row in t.Rows) {
            if (row == null || (ki < row.Length && D(row[ki]) != null)) continue;
            bool changed = false;
            foreach (int i in idx) { if (i < row.Length && !string.IsNullOrEmpty(row[i])) { row[i] = ""; changed = true; } }
            if (changed) n++;
        }
        return n;
    }

    static int Col(PerfRptTable t, string name) {
        if (t == null || t.I == null || name == null) return -1;
        object o = t.I[name];
        if (o == null) return -1;
        return Convert.ToInt32(o, Inv);
    }

    public static string G(object t, object row, string key) {
        PerfRptTable table = t as PerfRptTable;
        if (table == null || table.I == null || key == null) return "";
        object o = table.I[key];
        if (o == null) return "";
        int i = Convert.ToInt32(o, Inv);
        string[] r = row as string[];
        if (r == null) {
            object[] oa = row as object[];
            if (oa == null || i < 0 || i >= oa.Length || oa[i] == null) return "";
            return Convert.ToString(Unwrap(oa[i]), Inv);
        }
        if (i < 0 || i >= r.Length || r[i] == null) return "";
        return r[i];
    }

    public static object GD(object t, object row, string key) { return D(G(t, row, key)); }

    public static object Dl(object cur, object prev) {
        object c = D(cur);
        object p = D(prev);
        if (c == null || p == null) return null;
        double d = (double)c - (double)p;
        if (d < 0) return (double)c;
        return d;
    }

    // JVM uptime is sampled with the counter and can distinguish restarts even when the new counter is larger.
    static double CounterInterval(string[] r, string[] p, int ei, int ui, out bool restarted) {
        restarted = false;
        object ua = V(r, ui), ub = V(p, ui);
        if (ua != null && ub != null) {
            double a = (double)ua, b = (double)ub;
            if (a > b) return a - b;
            if (a >= 0 && a < b) { restarted = true; return a; }
        }
        object ea = V(r, ei), eb = V(p, ei);
        return ea != null && eb != null ? (double)ea - (double)eb : 0;
    }

    static bool CounterRestarted(string[] r, string[] p, int ui) {
        object a = V(r, ui), b = V(p, ui);
        return a != null && b != null && (double)a >= 0 && (double)a < (double)b;
    }

    static object CounterDelta(string[] r, string[] p, int ci, bool restarted) {
        return restarted ? V(r, ci) : Dl(V(r, ci), V(p, ci));
    }

    public static object Div(object a, object b) {
        object x = D(a);
        object y = D(b);
        if (x == null || y == null || (double)y == 0) return null;
        return (double)x / (double)y;
    }

    public static object Rnd(object v, int n) {
        object x = D(v);
        if (x == null) return null;
        return Math.Round((double)x, n);
    }

    public static void AddV(List<double> list, object v) {
        object x = D(v);
        if (x != null && list != null) list.Add((double)x);
    }

    public static double XT(double ep) {
        if (UseRecorded) return (ep + RecOffset) / 86400.0 + 25569.0;
        long h = (long)Math.Floor(ep / 3600.0);
        double off;
        if (!Off.TryGetValue(h, out off)) {
            off = TimeZoneInfo.Local.GetUtcOffset(DateTimeOffset.FromUnixTimeSeconds((long)ep).UtcDateTime).TotalSeconds;
            Off[h] = off;
        }
        return (ep + off) / 86400.0 + 25569.0;
    }

    public static string ThreadGroup(string n) {
        if (string.IsNullOrEmpty(n)) return "other";
        if (TgGc.IsMatch(n)) return "gc";
        if (TgJit.IsMatch(n)) return "jit";
        if (TgJfr.IsMatch(n)) return "jfr";
        if (TgVm.IsMatch(n)) return "vm";
        if (TgJboss.IsMatch(n)) return "jboss";
        if (TgIo.IsMatch(n)) return "http-io";
        if (TgTask.IsMatch(n)) return "http-task";
        if (TgEe.IsMatch(n)) return "ee-ejb";
        return "other";
    }

    public static object V(string[] r, int i) {
        if (r == null || i < 0 || i >= r.Length) return null;
        return D(r[i]);
    }

    public static object T(string[] r, int i) {
        if (r == null || i < 0 || i >= r.Length) return null;
        string s = r[i];
        if (string.IsNullOrEmpty(s)) return null;
        return s;
    }

    static int[] AsInts(object o) {
        if (o == null) return EmptyInts;
        int[] a = o as int[];
        if (a != null) return a;
        Array arr = o as Array;
        if (arr == null) return EmptyInts;
        int n = arr.Length;
        int[] r = new int[n];
        for (int i = 0; i < n; i++) {
            object v = arr.GetValue(i);
            if (v == null) r[i] = -1;
            else r[i] = Convert.ToInt32(Unwrap(v), Inv);
        }
        return r;
    }

    static string[] AsRow(object o) {
        if (o == null) return new string[0];
        string[] s = o as string[];
        if (s != null) return s;
        object[] oa = o as object[];
        if (oa == null) return new string[0];
        string[] r = new string[oa.Length];
        for (int i = 0; i < oa.Length; i++) {
            if (oa[i] == null) r[i] = null;
            else {
                string t = oa[i] as string;
                r[i] = t != null ? t : Convert.ToString(Unwrap(oa[i]), Inv);
            }
        }
        return r;
    }

    // pb[c] = 列 c の増分 (delta・rate・dratio) の基準にする行 (無ければ null)
    static object EvalOne(string[] r, string[][] pb, int ei, int[] op, int[][] src, double[] f, object[] dv, bool[] tx, int[] rd) {
        int n = op.Length;
        object[] result = new object[n];
        for (int c = 0; c < n; c++) {
            int[] s = src[c];
            int s0 = -1;
            int s1 = -1;
            if (s.Length > 0) s0 = s[0];
            if (s.Length > 1) s1 = s[1];
            object v = null;
            int k = op[c];
            string[] p = pb == null ? null : pb[c];
            if (k == 1) {
                if (tx[c]) v = T(r, s0);
                else v = V(r, s0);
            } else if (k == 0) {
                object e = V(r, ei);
                if (e != null) v = XT((double)e);
            } else if (k == 2) {
                object x = V(r, s0);
                if (x != null) v = (double)x * f[c];
            } else if (k == 3) {
                double sum = 0;
                bool complete = s.Length > 0;
                for (int j = 0; j < s.Length; j++) {
                    object x = V(r, s[j]);
                    if (x == null) { complete = false; break; }
                    sum += (double)x;
                }
                if (complete) v = sum * f[c];
            } else if (k == 4) {
                object x = V(r, s0);
                object y = V(r, s1);
                if (x != null && y != null) v = ((double)x - (double)y) * f[c];
            } else if (k == 5) {
                object x = V(r, s0);
                object y = V(r, s1);
                if (y == null && dv[c] != null) y = AsPsDouble(dv[c]);
                if (x != null && y != null && (double)y != 0) v = (double)x / (double)y * f[c];
            } else if (k == 6) {
                if (p != null) {
                    object x = CounterDelta(r, p, s0, CounterRestarted(r, p, s1));
                    if (x != null) v = (double)x * f[c];
                }
            } else if (k == 7) {
                if (p != null) {
                    bool restarted;
                    double dt = CounterInterval(r, p, ei, s1, out restarted);
                    object x = CounterDelta(r, p, s0, restarted);
                    if (x != null && dt > 0) v = (double)x / dt * f[c];
                }
            } else if (k == 8) {
                if (p != null) {
                    bool restarted = s.Length > 2 && CounterRestarted(r, p, s[2]);
                    object x = CounterDelta(r, p, s0, restarted);
                    object y = CounterDelta(r, p, s1, restarted);
                    if (x != null && y != null && (double)y > 0) v = (double)x / (double)y * f[c];
                }
            } else if (k == 9) {
                v = V(r, s0);
                if (v == null && dv[c] != null) v = AsPsDouble(dv[c]);
            } else if (k == 10) {
                if (dv[c] != null) v = D(dv[c]);
            } else if (k == 11) {
                List<string> parts = null;
                for (int j = 0; j < s.Length; j++) {
                    object x = T(r, s[j]);
                    if (x != null) {
                        if (parts == null) parts = new List<string>();
                        parts.Add((string)x);
                    }
                }
                if (parts != null && parts.Count > 0) v = string.Join(" / ", parts.ToArray());
            } else if (k == 12) {
                object e = V(r, s0);
                if (e != null) v = XT((double)e / 1000.0);
                else {
                    e = V(r, ei);
                    if (e != null) v = XT((double)e);
                }
            } else if (k == 13) {
                object tv = T(r, s0);
                v = ThreadGroup(tv == null ? "" : (string)tv);
            } else if (k >= 14 && k <= 17) {
                int poolCount = DataSourcePoolCount(r, s0, s1, (string)dv[c]);
                object configured = V(r, s[2]);
                double capacity = (configured == null ? 20.0 : (double)configured) * poolCount;
                if (k == 14) v = (double)poolCount;
                else if (capacity > 0) {
                    if (k == 15) v = capacity;
                    else if (!string.Equals(T(r, s[4]) as string, "false", StringComparison.OrdinalIgnoreCase)) {
                        object inUse = V(r, s[3]);
                        if (inUse != null && (double)inUse >= 0) {
                            if (k == 16) v = Math.Max(0.0, capacity - (double)inUse);
                            else v = (double)inUse / capacity;
                        }
                    }
                }
            }
            if (v != null && rd[c] >= 0 && v is double) v = Math.Round((double)v, rd[c]);
            result[c] = v;
        }
        return result;
    }

    static int DataSourcePoolCount(string[] row, int typeIndex, int separateIndex, string mode) {
        string type = T(row, typeIndex) as string;
        if (type == null || !string.Equals(type.Trim(), "xa", StringComparison.OrdinalIgnoreCase)) return 1;
        string separate = mode == "auto" ? T(row, separateIndex) as string : mode;
        return separate != null && string.Equals(separate.Trim(), "true", StringComparison.OrdinalIgnoreCase) ? 2 : 1;
    }

    public static bool HasSeparateXaPool(IList rows, int typeIndex, int separateIndex, string mode) {
        if (typeIndex < 0 || mode == "false" || (mode == "auto" && separateIndex < 0)) return false;
        foreach (object row in rows) {
            if (DataSourcePoolCount(AsRow(row), typeIndex, separateIndex, mode) == 2) return true;
        }
        return false;
    }

    public static object[] Eval(string[] r, string[] p, int ei, int[] op, object[] src, double[] f, object[] dv, bool[] tx, int[] rd) {
        int n = op == null ? 0 : op.Length;
        int[][] srcI = new int[n][];
        string[][] pb = new string[n][];
        for (int c = 0; c < n; c++) { srcI[c] = AsInts(src == null || c >= src.Length ? null : src[c]); pb[c] = p; }
        return (object[])EvalOne(r, pb, ei, op, srcI, f, dv, tx, rd);
    }

    public static bool EvalAll(IList srcRows, List<object> outRows, int max, int ei, int[] op, object[] src, double[] f, object[] dv, bool[] tx, int[] rd) {
        if (srcRows == null || outRows == null || op == null) return true;
        int n = op.Length;
        int[][] srcI = new int[n][];
        for (int c = 0; c < n; c++) srcI[c] = AsInts(src == null || c >= src.Length ? null : src[c]);
        // 増分 (delta・rate・dratio) の基準は、その列の元の値がそろっていた最後の行。jboss-cli が応答しなかった回
        // (cli_ok=0 で値が空の行) をはさんでも、次に値が取れた行は前に値が取れた行からの増分になる
        // (直前の行と比べると、間の増分と次の区間の増分の両方が空欄になって失われる)
        string[][] pb = new string[n][];
        for (int i = 0; i < srcRows.Count; i++) {
            if (outRows.Count >= max) return false;
            string[] r = AsRow(srcRows[i]);
            outRows.Add(EvalOne(r, pb, ei, op, srcI, f, dv, tx, rd));
            for (int c = 0; c < n; c++) {
                int k = op[c];
                if (k < 6 || k > 8) continue;
                int[] s = srcI[c];
                int need = k == 8 ? 2 : 1;
                bool ok = s.Length >= need && (k != 7 || (ei >= 0 && V(r, ei) != null));
                for (int j = 0; ok && j < need; j++) if (V(r, s[j]) == null) ok = false;
                if (ok) pb[c] = r;
            }
        }
        return true;
    }

    public static string X(string s) {
        if (s == null || s.Length == 0) return s;
        int n = s.Length;
        bool need = false;
        for (int i = 0; i < n; i++) {
            char c = s[i];
            if (c == '&' || c == '<' || c == '>' || c == '"' || (c < 0x20 && c != '\t' && c != '\n' && c != '\r')) { need = true; break; }
        }
        if (!need) return s;
        StringBuilder sb = new StringBuilder(n + 16);
        for (int i = 0; i < n; i++) {
            char c = s[i];
            if (c == '&') sb.Append("&amp;");
            else if (c == '<') sb.Append("&lt;");
            else if (c == '>') sb.Append("&gt;");
            else if (c == '"') sb.Append("&quot;");
            else if (c < 0x20 && c != '\t' && c != '\n' && c != '\r') { }
            else sb.Append(c);
        }
        return sb.ToString();
    }

    public static string NStr(object v) {
        object x = D(v);
        if (x == null) return "";
        double d = (double)x;
        if (double.IsNaN(d) || double.IsInfinity(d)) return "";
        return d.ToString("R", Inv);
    }

    // セル参照 (列の文字 + 行番号) は、セルごとに文字列を作らずに直接書く (行数 × 列数のぶん割り当てが減る)
    static void AppendNum(StringBuilder sb, string col, string rs, int style, object v) {
        string t;
        if (v is double) {
            double d = (double)v;
            if (double.IsNaN(d) || double.IsInfinity(d)) t = "";
            else t = d.ToString("R", Inv);
        } else t = NStr(v);
        sb.Append("<c r=\"").Append(col).Append(rs).Append("\" s=\"").Append(style);
        if (t.Length == 0) sb.Append("\"/>");
        else sb.Append("\"><v>").Append(t).Append("</v></c>");
    }

    static string TextOf(object v) {
        if (v == null) return "";
        string s = v as string;
        if (s != null) return s;
        v = Unwrap(v);
        s = v as string;
        if (s != null) return s;
        if (v is double) return ((double)v).ToString(CultureInfo.CurrentCulture);
        return Convert.ToString(v, CultureInfo.CurrentCulture);
    }

    public static void WriteRows(TextWriter w, IList rows, string[] fm, int[] st, int textStyle, int firstRow, string[] coln) {
        if (w == null || rows == null || fm == null) return;
        StringBuilder sb = new StringBuilder(65536);
        int nc = fm.Length;
        // 文字の列か (セルごとに書式の名前を比べない)
        bool[] isText = new bool[nc];
        for (int c = 0; c < nc; c++) {
            string f = fm[c];
            isText[c] = string.Equals(f, "text", StringComparison.OrdinalIgnoreCase) || string.Equals(f, "textc", StringComparison.OrdinalIgnoreCase) || string.Equals(f, "wrap", StringComparison.OrdinalIgnoreCase);
        }
        for (int i = 0; i < rows.Count; i++) {
            object[] vals = AsObjRow(rows[i]);
            string rs = (firstRow + i).ToString(Inv);
            sb.Append("<row r=\"").Append(rs).Append("\">");
            for (int c = 0; c < nc; c++) {
                object v = null;
                if (vals != null && c < vals.Length) v = vals[c];
                string col = coln[c + 1];
                if (v == null) { sb.Append("<c r=\"").Append(col).Append(rs).Append("\" s=\"").Append(st[c]).Append("\"/>"); continue; }
                if (isText[c]) {
                    sb.Append("<c r=\"").Append(col).Append(rs).Append("\" s=\"").Append(st[c]).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">").Append(X(TextOf(v))).Append("</t></is></c>");
                } else if (v is double) {
                    AppendNum(sb, col, rs, st[c], v);
                } else if (v is string || (Unwrap(v) is string)) {
                    string sv = v as string;
                    if (sv == null) sv = (string)Unwrap(v);
                    object d = D(sv);
                    if (d == null) sb.Append("<c r=\"").Append(col).Append(rs).Append("\" s=\"").Append(textStyle).Append("\" t=\"inlineStr\"><is><t xml:space=\"preserve\">").Append(X(sv)).Append("</t></is></c>");
                    else AppendNum(sb, col, rs, st[c], d);
                } else {
                    AppendNum(sb, col, rs, st[c], v);
                }
            }
            sb.Append("</row>");
            if (sb.Length > 262144) { w.Write(sb.ToString()); sb.Length = 0; }
        }
        if (sb.Length > 0) w.Write(sb.ToString());
    }

    public static OrderedDictionary GroupBy(PerfRptTable t, string[] keys) {
        OrderedDictionary od = new OrderedDictionary();
        if (t == null || t.Rows == null) return od;
        if (keys == null) keys = new string[0];
        int[] ix = new int[keys.Length];
        for (int i = 0; i < keys.Length; i++) ix[i] = Col(t, keys[i]);
        for (int r = 0; r < t.Rows.Count; r++) {
            string[] row = t.Rows[r];
            string[] parts = new string[ix.Length];
            for (int i = 0; i < ix.Length; i++) {
                if (ix[i] >= 0 && ix[i] < row.Length) parts[i] = row[ix[i]];
            }
            string k = string.Join("\t", parts);
            List<object> bucket = (List<object>)od[k];
            if (bucket == null) {
                bucket = new List<object>();
                od[k] = bucket;
            }
            bucket.Add(row);
        }
        return od;
    }

    static PerfRptTable NewTable(string name, List<string> h) {
        return FromHeader(name, h.ToArray());
    }

    public static PerfPivot Pivot(PerfRptTable t, string colKey, string[] zeroFields, string[] order) {
        if (t == null || t.Rows == null || t.Rows.Count == 0) return null;
        int ki = Col(t, colKey);
        int ei = Col(t, "epoch");
        int ti = Col(t, "timestamp");
        PerfPivot ungrouped = new PerfPivot { T = t, Groups = new List<string>() };
        if (ki < 0 || ei < 0) return ungrouped;
        List<string> dataFields = new List<string>();
        for (int i = 0; i < t.H.Length; i++) {
            if (i != ki && i != ei && i != ti) dataFields.Add(t.H[i]);
        }
        string[] fields = dataFields.ToArray();
        HashSet<string> zero = new HashSet<string>(zeroFields, StringComparer.OrdinalIgnoreCase);
        List<string> seen = new List<string>();
        HashSet<string> seenSet = new HashSet<string>(StringComparer.Ordinal);
        for (int r = 0; r < t.Rows.Count; r++) {
            string[] row = t.Rows[r];
            string g = (ki >= 0 && ki < row.Length) ? row[ki] : null;
            if (string.IsNullOrEmpty(g)) return ungrouped;
            if (seenSet.Add(g)) seen.Add(g);
        }
        List<string> groups = new List<string>();
        HashSet<string> groupSet = new HashSet<string>(StringComparer.Ordinal);
        if (order != null) {
            for (int i = 0; i < order.Length; i++) {
                if (seenSet.Contains(order[i]) && groupSet.Add(order[i])) groups.Add(order[i]);
            }
        }
        for (int i = 0; i < seen.Count; i++) {
            if (groupSet.Add(seen[i])) groups.Add(seen[i]);
        }
        List<string> h = new List<string>();
        if (ti >= 0) h.Add(t.H[ti]);
        int pivotEpoch = h.Count;
        h.Add(t.H[ei]);
        int firstField = h.Count;
        List<int> zeroColumns = new List<int>();
        HashSet<string> names = new HashSet<string>(h, StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < groups.Count; i++) {
            string g = groups[i] == null ? "" : groups[i];
            for (int j = 0; j < fields.Length; j++) {
                string key = g + "." + fields[j];
                if (!names.Add(key)) return ungrouped;
                if (zero.Contains(fields[j])) zeroColumns.Add(h.Count);
                h.Add(key);
            }
        }
        PerfRptTable nt = NewTable(t.Name + "#pivot", h);
        int[] fi = new int[fields.Length];
        for (int j = 0; j < fields.Length; j++) fi[j] = Col(t, fields[j]);
        Dictionary<string, int> gi = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int i = 0; i < groups.Count; i++) {
            string key = groups[i] == null ? "" : groups[i];
            gi[key] = firstField + i * fields.Length;
        }
        string[] cur = null;
        string curE = null;
        for (int r = 0; r < t.Rows.Count; r++) {
            string[] row = t.Rows[r];
            string e = (ei >= 0 && ei < row.Length) ? row[ei] : null;
            if (!string.Equals(e, curE, StringComparison.Ordinal)) {
                if (cur != null) nt.Rows.Add(cur);
                cur = new string[nt.H.Length];
                foreach (int column in zeroColumns) cur[column] = "0";
                if (ti >= 0) cur[0] = row[ti];
                cur[pivotEpoch] = e;
                curE = e;
            }
            string gk = (ki >= 0 && ki < row.Length && row[ki] != null) ? row[ki] : "";
            int b;
            if (!gi.TryGetValue(gk, out b)) continue;
            for (int j = 0; j < fi.Length; j++) {
                if (fi[j] >= 0 && fi[j] < row.Length) cur[b + j] = row[fi[j]];
            }
        }
        if (cur != null) nt.Rows.Add(cur);
        PerfPivot p = new PerfPivot();
        p.T = nt;
        p.Groups = groups;
        return p;
    }

    public static PerfRptTable SumByEpoch(PerfRptTable t, string catKey, string valKey, Hashtable map, string[] cats) {
        if (t == null || t.Rows == null || t.Rows.Count == 0 || cats == null || cats.Length == 0) return null;
        int ci = Col(t, catKey);
        int vi = Col(t, valKey);
        int ei = Col(t, "epoch");
        if (ci < 0 || vi < 0 || ei < 0) return null;
        int ti = Col(t, "timestamp");
        List<string> h = new List<string>();
        h.Add("timestamp");
        h.Add("epoch");
        for (int i = 0; i < cats.Length; i++) h.Add(cats[i]);
        PerfRptTable nt = NewTable(t.Name + "#sum", h);
        Dictionary<string, int> cix = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int i = 0; i < cats.Length; i++) cix[cats[i]] = i;
        string[] cur = null;
        string curE = null;
        double[] acc = null;
        string fallback = cats[cats.Length - 1];
        for (int r = 0; r < t.Rows.Count; r++) {
            string[] row = t.Rows[r];
            string e = (ei >= 0 && ei < row.Length) ? row[ei] : null;
            if (!string.Equals(e, curE, StringComparison.Ordinal)) {
                if (cur != null) {
                    for (int i = 0; i < cats.Length; i++) cur[2 + i] = acc[i].ToString("R", Inv);
                    nt.Rows.Add(cur);
                }
                cur = new string[h.Count];
                cur[0] = (ti >= 0 && ti < row.Length) ? row[ti] : null;
                cur[1] = e;
                curE = e;
                acc = new double[cats.Length];
            }
            string rawCat = (ci >= 0 && ci < row.Length) ? row[ci] : null;
            object mapped = null;
            if (map != null && rawCat != null) mapped = map[rawCat];
            string cname = mapped == null ? fallback : Convert.ToString(Unwrap(mapped), Inv);
            int ix;
            if (!cix.TryGetValue(cname, out ix)) ix = cats.Length - 1;
            if (vi >= 0 && vi < row.Length) {
                object v = D(row[vi]);
                if (v != null) acc[ix] += (double)v;
            }
        }
        if (cur != null) {
            for (int i = 0; i < cats.Length; i++) cur[2 + i] = acc[i].ToString("R", Inv);
            nt.Rows.Add(cur);
        }
        return nt;
    }

    public static PerfRptTable JoinByEpoch(PerfRptTable b, PerfRptTable extra) {
        if (b == null) return null;
        if (extra == null || extra.H == null) return b;
        List<string> add = new List<string>();
        List<int> ai = new List<int>();
        for (int i = 0; i < extra.H.Length; i++) {
            string hh = extra.H[i];
            if (hh == null) continue;
            if (hh.Equals("timestamp", StringComparison.OrdinalIgnoreCase) || hh.Equals("epoch", StringComparison.OrdinalIgnoreCase)) continue;
            add.Add(hh);
            object ix = extra.I[hh];
            ai.Add(ix == null ? -1 : Convert.ToInt32(ix, Inv));
        }
        List<string> h = new List<string>();
        if (b.H != null) { for (int i = 0; i < b.H.Length; i++) h.Add(b.H[i]); }
        for (int i = 0; i < add.Count; i++) h.Add(add[i]);
        PerfRptTable nt = NewTable((b.Name == null ? "" : b.Name) + "#join", h);
        int ee = Col(extra, "epoch");
        Dictionary<string, string[]> map = new Dictionary<string, string[]>(StringComparer.Ordinal);
        if (extra.Rows != null) {
            for (int i = 0; i < extra.Rows.Count; i++) {
                string[] row = extra.Rows[i];
                if (ee >= 0 && ee < row.Length && row[ee] != null) map[row[ee]] = row;
            }
        }
        int be = Col(b, "epoch");
        int blen = b.H == null ? 0 : b.H.Length;
        if (b.Rows != null) {
            for (int i = 0; i < b.Rows.Count; i++) {
                string[] row = b.Rows[i];
                string[] nr = new string[blen + add.Count];
                int copy = row.Length < blen ? row.Length : blen;
                if (copy > 0) Array.Copy(row, nr, copy);
                string[] x = null;
                if (be >= 0 && be < row.Length && row[be] != null) map.TryGetValue(row[be], out x);
                if (x != null) {
                    for (int j = 0; j < ai.Count; j++) {
                        int ix = ai[j];
                        if (ix >= 0 && ix < x.Length) nr[blen + j] = x[ix];
                    }
                }
                nt.Rows.Add(nr);
            }
        }
        return nt;
    }

    static object[] AsObjRow(object o) {
        if (o == null) return null;
        object[] a = o as object[];
        if (a != null) return a;
        o = Unwrap(o);
        if (o == null) return null;
        a = o as object[];
        if (a != null) return a;
        Array arr = o as Array;
        if (arr == null) return null;
        object[] r = new object[arr.Length];
        for (int i = 0; i < arr.Length; i++) r[i] = arr.GetValue(i);
        return r;
    }

    static object[] RowAt(IList rows, int i) {
        if (rows == null || i < 0 || i >= rows.Count) return null;
        return AsObjRow(rows[i]);
    }

    static bool TryNum(object v, out double d) {
        d = 0;
        if (v == null) return false;
        v = Unwrap(v);
        if (v == null || v is string) return false;
        if (v is double) { d = (double)v; return true; }
        if (v is int) { d = (int)v; return true; }
        if (v is long) { d = (long)v; return true; }
        if (v is float) { d = (float)v; return true; }
        if (v is decimal) { d = (double)(decimal)v; return true; }
        d = Convert.ToDouble(v, CultureInfo.CurrentCulture);
        return true;
    }

    public static void FillDoubles(IList rows, int col, int a, int b, List<double> dest) {
        if (rows == null || dest == null) return;
        if (a < 0) a = 0;
        if (b >= rows.Count) b = rows.Count - 1;
        for (int i = a; i <= b; i++) {
            object[] r = RowAt(rows, i);
            if (r == null || col < 0 || col >= r.Length) continue;
            double d;
            if (TryNum(r[col], out d)) dest.Add(d);
        }
    }

    static PerfStat StatSorted(double[] arr) {
        int n = arr.Length;
        if (n == 0) return null;
        Array.Sort(arr);
        double sum = 0;
        for (int i = 0; i < n; i++) sum += arr[i];
        int k = (int)Math.Ceiling(n * 0.95) - 1;
        if (k < 0) k = 0;
        if (k >= n) k = n - 1;
        PerfStat s = new PerfStat();
        s.Max = arr[n - 1];
        s.Min = arr[0];
        s.Avg = sum / n;
        s.P95 = arr[k];
        s.N = n;
        s.Sum = sum;
        return s;
    }

    public static PerfStat StatOf(IList list) {
        if (list == null || list.Count == 0) return null;
        double[] arr = new double[list.Count];
        for (int i = 0; i < list.Count; i++) {
            double d;
            if (!TryNum(list[i], out d)) d = Convert.ToDouble(Unwrap(list[i]), Inv);
            arr[i] = d;
        }
        return StatSorted(arr);
    }

    public static PerfStat StatColumn(IList rows, int col, int a, int b) {
        if (rows == null) return null;
        if (a < 0) a = 0;
        if (b >= rows.Count) b = rows.Count - 1;
        if (b < a) return null;
        List<double> list = new List<double>();
        FillDoubles(rows, col, a, b, list);
        if (list.Count == 0) return null;
        return StatSorted(list.ToArray());
    }

    public static object MaxColumn(IList rows, int col, int a, int b) {
        if (rows == null || col < 0) return null;
        if (a < 0) a = 0;
        if (b >= rows.Count) b = rows.Count - 1;
        bool any = false;
        double mx = 0;
        for (int i = a; i <= b; i++) {
            object[] r = RowAt(rows, i);
            if (r == null || col >= r.Length) continue;
            double d;
            if (TryNum(r[col], out d)) {
                if (!any || d > mx) { mx = d; any = true; }
            }
        }
        return any ? (object)mx : null;
    }

    // 欠測があると明細の使用時間と待ち時間は異なる区間の平均になる。両方がそろう行を基準に計算する。
    public static PerfStat PoolDemand(PerfRptTable t, IList rows, int count) {
        int ui = Col(t, "TotalUsageTime"), bi = Col(t, "TotalBlockingTime"), ei = Col(t, "epoch");
        if (ui < 0 || bi < 0 || ei < 0) return null;
        var demand = new List<double>();
        string[] prev = null;
        for (int i = 0; i < count; i++) {
            string[] row = AsRow(rows[i]);
            if (V(row, ui) == null || V(row, bi) == null) continue;
            if (prev != null) {
                double seconds = (double)V(row, ei) - (double)V(prev, ei);
                if (seconds > 0) {
                    double used = (double)Dl(V(row, ui), V(prev, ui));
                    double blocked = (double)Dl(V(row, bi), V(prev, bi));
                    demand.Add((used + blocked) / (seconds * 1000.0));
                }
            }
            prev = row;
        }
        return StatSorted(demand.ToArray());
    }

    // Collect totals over all rows before -MaxRows, and rate totals over intervals with a usable duration.
    public static double[] SumCounterDeltas(PerfRptTable t, string colName, double scale) {
        if (t == null || t.Rows == null) return null;
        int ci = Col(t, colName);
        if (ci < 0) return null;
        int ei = Col(t, "epoch"), ui = Col(t, "uptime_s");
        string[] prev = null;
        double sum = 0, timedSum = 0, span = 0;
        int valid = 0, deltas = 0;
        foreach (string[] r in t.Rows) {
            if (V(r, ci) == null) continue;
            valid++;
            if (prev != null) {
                bool restarted;
                double elapsed = CounterInterval(r, prev, ei, ui, out restarted);
                double delta = (double)CounterDelta(r, prev, ci, restarted) * scale;
                sum += delta;
                deltas++;
                if (elapsed > 0) { timedSum += delta; span += elapsed; }
            }
            prev = r;
        }
        return new double[] { sum, span, valid, deltas, timedSum };
    }

    // LGCC は最後の GC の原因のみ。Young と混在する区間では Full GC の原因と断定しない。
    public static int SystemFullGcCount(PerfRptTable t) {
        int fi = Col(t, "FGC"), yi = Col(t, "YGC"), li = Col(t, "LGCC"), ui = Col(t, "uptime_s");
        if (fi < 0 || li < 0) return 0;
        int count = 0;
        string[] prev = null;
        foreach (string[] row in t.Rows) {
            if (V(row, fi) == null) continue;
            if (prev != null && row[li].IndexOf("System.gc", StringComparison.OrdinalIgnoreCase) >= 0) {
                bool restarted = CounterRestarted(row, prev, ui);
                object young = CounterDelta(row, prev, yi, restarted);
                if ((yi < 0 || (young != null && (double)young == 0)) &&
                    (double)CounterDelta(row, prev, fi, restarted) > 0) count++;
            }
            prev = row;
        }
        return count;
    }

    public static object YoungGcMeanMs(PerfRptTable table) {
        if (table == null || table.Rows == null) return null;
        int countCol = Col(table, "YGC"), timeCol = Col(table, "YGCT"), uptimeCol = Col(table, "uptime_s");
        if (countCol < 0 || timeCol < 0) return null;
        string[] prev = null;
        double count = 0, seconds = 0;
        foreach (string[] row in table.Rows) {
            if (V(row, countCol) == null || V(row, timeCol) == null) continue;
            if (prev != null) {
                bool restarted = CounterRestarted(row, prev, uptimeCol);
                double n = (double)CounterDelta(row, prev, countCol, restarted);
                if (n > 0) {
                    count += n;
                    seconds += (double)CounterDelta(row, prev, timeCol, restarted);
                }
            }
            prev = row;
        }
        return count > 0 ? (object)(seconds * 1000.0 / count) : null;
    }

    public static object SumColumn(IList rows, int col, int a, int b) {
        if (rows == null) return null;
        if (a < 0) a = 0;
        if (b >= rows.Count) b = rows.Count - 1;
        bool any = false;
        double s = 0;
        for (int i = a; i <= b; i++) {
            object[] r = RowAt(rows, i);
            if (r == null || col < 0 || col >= r.Length) continue;
            double d;
            if (TryNum(r[col], out d)) { s += d; any = true; }
        }
        if (!any) return null;
        return s;
    }

    public static object LastValue(IList rows, int col, int a, int b) {
        if (rows == null) return null;
        if (b >= rows.Count) b = rows.Count - 1;
        for (int i = b; i >= a && i >= 0; i--) {
            object[] r = RowAt(rows, i);
            if (r == null || col < 0 || col >= r.Length) continue;
            object v = Unwrap(r[col]);
            if (v != null) return v;
        }
        return null;
    }

    public static PerfStat SumByTime(IList rows, int timeCol, int valCol) {
        if (rows == null || rows.Count == 0) return null;
        Dictionary<double, double> acc = new Dictionary<double, double>();
        for (int i = 0; i < rows.Count; i++) {
            object[] r = RowAt(rows, i);
            if (r == null || timeCol < 0 || timeCol >= r.Length || valCol < 0 || valCol >= r.Length) continue;
            double k;
            double x;
            if (!TryNum(r[timeCol], out k) || !TryNum(r[valCol], out x)) continue;
            double cur;
            if (acc.TryGetValue(k, out cur)) acc[k] = cur + x;
            else acc[k] = x;
        }
        if (acc.Count == 0) return null;
        double[] arr = new double[acc.Count];
        int n = 0;
        foreach (double x in acc.Values) arr[n++] = x;
        return StatSorted(arr);
    }

    // epoch 列の最小・最大 (行が時刻順でなくてもよい)。値が 1 つも無ければ null
    public static double[] EpochRange(PerfRptTable t) {
        if (t == null || t.Rows == null) return null;
        int ei = Col(t, "epoch");
        if (ei < 0) return null;
        bool any = false;
        double mn = 0, mx = 0;
        for (int i = 0; i < t.Rows.Count; i++) {
            object v = V(t.Rows[i], ei);
            if (v == null) continue;
            double e = (double)v;
            if (!any) { mn = e; mx = e; any = true; continue; }
            if (e < mn) mn = e;
            if (e > mx) mx = e;
        }
        return any ? new double[] { mn, mx } : null;
    }

    // JFR の GC ごとの「GC 前のヒープ − 直前の GC の後のヒープ」(GC と GC の間に新しく作られた量、正の分だけ) の合計 (MB)。
    // epoch_ms・heap_before_mb・heap_after_mb がそろった行を epoch_ms の順 (同じ時刻は元の行の順) に並べて求める。
    // jvm_start_ms 列がある場合は同一 JVM インスタンス内だけで差分と経過秒を合算し、JVM 再起動をまたぐ差分や停止時間、
    // jvm_start_ms が空欄の行同士・空欄と非空欄の間の差分は加算しない。
    // アプリと並行して動く GC (G1 の並行マーキング G1Old など。所要時間 duration_ms が停止の合計 sum_of_pauses_ms より長いもの) は、
    // GC 前のヒープを開始時、GC 後のヒープを終了時に記録する。その間に Young GC があると、開始時刻の順では「直前の GC の後」が
    // 「GC 前」より後の時刻の値になり、差分が狂う (多く数える区間も少なく数える区間もできる)。そのため、終了より前に次の GC が
    // 始まったもの (次の GC と重なったもの) は差分に使わない。終了してから次の GC が始まったものは使う (GC 後のヒープに、
    // Cleanup で空いた領域の回収が反映されている)。
    // 戻り値: { 使った GC 数, 合計 (MB), 経過秒数 (JVM セグメント合計), jvm_start_ms 欠損行数, 次の GC と重なったため除いた GC 数 }。
    // 列が無ければ null
    public static double[] AllocTotals(PerfRptTable t) {
        if (t == null || t.Rows == null) return null;
        int mi = Col(t, "epoch_ms"), bi = Col(t, "heap_before_mb"), ai = Col(t, "heap_after_mb");
        if (mi < 0 || bi < 0 || ai < 0) return null;
        int si = Col(t, "jvm_start_ms"), di = Col(t, "duration_ms"), pi = Col(t, "sum_of_pauses_ms"), ni = Col(t, "name");
        Dictionary<string, List<double[]>> segs = new Dictionary<string, List<double[]>>(StringComparer.Ordinal);
        int missingStart = 0;
        for (int i = 0; i < t.Rows.Count; i++) {
            string[] r = t.Rows[i];
            object m = V(r, mi), b = V(r, bi), a = V(r, ai);
            if (m == null || b == null || a == null) continue;
            // jvm_start_ms 列が無い (旧版の CSV) ときは全行を 1 つの区切りとして扱う
            string sk = "";
            if (si >= 0) {
                sk = (si < r.Length && r[si] != null) ? r[si].Trim() : "";
                if (sk.Length == 0) { missingStart++; continue; }
            }
            List<double[]> list;
            if (!segs.TryGetValue(sk, out list)) { list = new List<double[]>(); segs[sk] = list; }
            list.Add(new double[] { (double)m, (double)b, (double)a, i, ConcurrentGcEndMs(r, (double)m, di, pi, ni) });
        }
        int totalN = 0, dropped = 0;
        double totalMb = 0, totalSec = 0;
        foreach (List<double[]> all in segs.Values) {
            all.Sort(delegate(double[] x, double[] y) {
                int c = x[0].CompareTo(y[0]);
                return c != 0 ? c : x[3].CompareTo(y[3]);
            });
            List<double[]> g = new List<double[]>(all.Count);
            for (int i = 0; i < all.Count; i++) {
                double end = all[i][4];
                // 並行して動く GC で、終了が分からない (duration_ms 列が無い) もの・終了より前に次の GC が始まったものは除く
                // (epoch_ms はミリ秒に切り捨てた開始時刻のため、1 ms 以内の差は重なりと見なさない)
                if (!double.IsNegativeInfinity(end) && (double.IsNaN(end) || (i + 1 < all.Count && all[i + 1][0] + 1.0 < end))) { dropped++; continue; }
                g.Add(all[i]);
            }
            totalN += g.Count;
            if (g.Count < 2) continue;
            for (int i = 1; i < g.Count; i++) {
                double d = g[i][1] - g[i - 1][2];
                if (d > 0) totalMb += d;
            }
            double span = (g[g.Count - 1][0] - g[0][0]) / 1000.0;
            if (span > 0) totalSec += span;
        }
        return new double[] { totalN, totalMb, totalSec, missingStart, dropped };
    }

    // アプリと並行して動く GC の終了時刻 (epoch_ms)。所要時間 (duration_ms) が停止の合計 (sum_of_pauses_ms) より 1 ms を超えて
    // 長いものを並行の GC とする (両方の列が無いときは、G1 の並行マーキング G1Old を並行の GC とする)。
    // 停止だけの GC (Young GC・Full GC) は -∞、終了が分からない並行の GC は NaN
    static double ConcurrentGcEndMs(string[] r, double startMs, int di, int pi, int ni) {
        object dur = V(r, di), pauses = V(r, pi);
        bool concurrent;
        if (dur != null && pauses != null) concurrent = (double)dur > (double)pauses + 1.0;
        else concurrent = ni >= 0 && ni < r.Length && r[ni] != null && string.Equals(r[ni].Trim(), "G1Old", StringComparison.Ordinal);
        if (!concurrent) return double.NegativeInfinity;
        return dur != null ? startMs + (double)dur : double.NaN;
    }

    // 各行の pos の位置に値を 1 つ差し込む (列を足す)。map を渡したときは、keyCol 列の値 (日時のシリアル値) で
    // map を引いた値を入れる (無い行は空欄)。行ごとの処理を PowerShell でしないため (行数が多いと遅い)
    public static void InsertColumn(IList rows, int pos, object value, int keyCol, IDictionary map) {
        if (rows == null) return;
        Dictionary<double, object> byKey = null;
        if (map != null) {
            byKey = new Dictionary<double, object>();
            foreach (DictionaryEntry de in map) {
                object k = D(de.Key);
                if (k != null) byKey[(double)k] = Unwrap(de.Value);
            }
        }
        value = Unwrap(value);
        for (int i = 0; i < rows.Count; i++) {
            object[] o = AsObjRow(rows[i]);
            if (o == null) o = new object[0];
            int p = pos < 0 ? 0 : (pos > o.Length ? o.Length : pos);
            object[] nr = new object[o.Length + 1];
            Array.Copy(o, 0, nr, 0, p);
            object v = value;
            if (byKey != null) {
                v = null;
                object k = (keyCol >= 0 && keyCol < o.Length) ? D(o[keyCol]) : null;
                object hit;
                if (k != null && byKey.TryGetValue((double)k, out hit)) v = hit;
            }
            nr[p] = v;
            Array.Copy(o, p, nr, p + 1, o.Length - p);
            rows[i] = nr;
        }
    }

    public static bool[] ColumnUsed(IList rows, int nc) {
        bool[] use = new bool[nc < 0 ? 0 : nc];
        if (rows == null || nc <= 0) return use;
        int left = nc;
        for (int i = 0; i < rows.Count && left > 0; i++) {
            object[] r = RowAt(rows, i);
            if (r == null) continue;
            int m = r.Length;
            for (int c = 0; c < nc; c++) {
                if (use[c]) continue;
                if (c < m && r[c] != null) { use[c] = true; left--; }
            }
        }
        return use;
    }

    public static List<object> ProjectRows(IList rows, int[] idx) {
        List<object> list = new List<object>(rows == null ? 0 : rows.Count);
        if (rows == null || idx == null) return list;
        int n = idx.Length;
        for (int i = 0; i < rows.Count; i++) {
            object[] r = RowAt(rows, i);
            object[] nr = new object[n];
            if (r != null) {
                for (int j = 0; j < n; j++) {
                    int c = idx[j];
                    if (c >= 0 && c < r.Length) nr[j] = r[c];
                }
            }
            list.Add(nr);
        }
        return list;
    }
}
'@
if (-not ('PerfRpt' -as [type])) {
    # 同じ PowerShell 7 でも .NET の版が異なる。別の実行環境でビルドした一時 DLL を読み込まない。
    Add-Type -TypeDefinition $PerfRptSource -ErrorAction Stop
}
$PerfRpt = [PerfRpt]
$COLN = [PerfRpt]::ExcelColumnNames()

#------------------------------------------------------------------------------
# 入力 (ディレクトリ / 親ディレクトリ / .zip / .tar.gz / .tar、perf/ の .zip をまとめた .zip、それらを置いたディレクトリ)
#------------------------------------------------------------------------------
$TempDirs = New-Object System.Collections.Generic.List[string]
$ArchiveRe = [regex]'(?i)\.(zip|tar|tgz|tar\.gz)$'
$MaxArchiveDepth = 5
function Test-PerfDir([string]$d) {
    foreach ($f in $DataFiles) { if (Test-Path -LiteralPath (Join-Path $d $f)) { return $true } }
    return $false
}
function New-TempDir() {
    $tmp = Join-Path ([IO.Path]::GetTempPath()) ('perfrpt_' + [Guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp | Out-Null
    $TempDirs.Add($tmp)
    return $tmp
}
# アーカイブを新しい一時ディレクトリに展開して、そのディレクトリを返す
function Expand-PerfArchive([string]$file) {
    $tmp = New-TempDir
    if ([IO.Path]::GetFileName($file).ToLowerInvariant().EndsWith('.zip')) {
        [IO.Compression.ZipFile]::ExtractToDirectory($file, $tmp)
    } else {
        $tarExe = 'tar'
        if ($env:SystemRoot -and (Test-Path -LiteralPath (Join-Path $env:SystemRoot 'System32\tar.exe'))) { $tarExe = Join-Path $env:SystemRoot 'System32\tar.exe' }
        # 作業ディレクトリ .work は展開しない (perf-metrics.sh 3.1.0 までの pack は、/tmp に書けないときの .work と
        # jboss-cli の FIFO (cli.in) も入れていた。Windows の tar.exe は FIFO を作れずに失敗するため)
        & $tarExe -xf $file -C $tmp --exclude .work
        if ($LASTEXITCODE -ne 0) { throw "展開に失敗しました: $file" }
    }
    return $tmp
}
# 表示用のパス。アーカイブの中は「front_perf_all.zip > front_logs_sf-api_mid_<タスク ID>_perf.zip > front/logs/...」
function Sub-Label([string]$label, [string]$root, [string]$path, [bool]$extracted, [bool]$archive) {
    if (-not $extracted -and -not $archive) { return $path }
    $rel = $path
    if ($path.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { $rel = $path.Substring($root.Length).TrimStart('\', '/').Replace('\', '/') }
    if (-not $extracted) { return $rel }
    if ($rel -eq '') { return $label }
    return $label + ' > ' + $rel
}
function Test-PackTarName([string]$arcName, [string]$parentLeaf) {
    if ([string]::IsNullOrEmpty($parentLeaf)) { return $false }
    $pat = '(?i)^perf_' + [regex]::Escape($parentLeaf) + '_\d{8}_\d{6}(?:_[A-Za-z0-9._-]+)?\.(?:tar(?:\.gz)?|tgz)$'
    return ($arcName -match $pat)
}
function Read-TarEntryBytes([string]$tarExe, [string]$arcPath, [string]$entryName) {
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = $tarExe
    $psi.Arguments = '-xOf "' + $arcPath.Replace('"', '\"') + '" "' + $entryName.Replace('"', '\"') + '"'
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $p = [Diagnostics.Process]::Start($psi)
    try {
        $ms = New-Object IO.MemoryStream
        $errTask = $p.StandardError.ReadToEndAsync()
        $p.StandardOutput.BaseStream.CopyTo($ms)
        $p.WaitForExit()
        [void]$errTask.Result
        if ($p.ExitCode -ne 0) { $ms.Dispose(); return $null }
        $bytes = $ms.ToArray()
        $ms.Dispose()
        return , $bytes
    } finally { $p.Dispose() }
}
function List-TarEntries([string]$tarExe, [string]$arcPath) {
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = $tarExe
    $psi.Arguments = '-tf "' + $arcPath.Replace('"', '\"') + '"'
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.CreateNoWindow = $true
    $p = [Diagnostics.Process]::Start($psi)
    try {
        $errTask = $p.StandardError.ReadToEndAsync()
        $txt = $p.StandardOutput.ReadToEnd()
        $p.WaitForExit()
        [void]$errTask.Result
        if ($p.ExitCode -ne 0) { return $null }
        return , @($txt -split "`r?`n" | Where-Object { $_ -ne '' })
    } finally { $p.Dispose() }
}
function Compare-PackIdentity($metaA, $metaB, $trA, $trB, [bool]$hasMetaA, [bool]$hasMetaB, [bool]$hasCpuA, [bool]$hasCpuB) {
    $checked = $false
    if ($hasMetaA -ne $hasMetaB) { return $false }
    if ($hasMetaA -and $hasMetaB) {
        $checked = $true
        foreach ($k in @('container.component_name', 'container.component_role', 'container.service_name', 'container.log_id', 'perf.output_dir', 'perf.start_epoch', 'perf.start_time')) {
            $va = $(if ($metaA.Contains($k)) { [string]$metaA[$k] } else { '' })
            $vb = $(if ($metaB.Contains($k)) { [string]$metaB[$k] } else { '' })
            if ($va -ne $vb) { return $false }
        }
    }
    if ($hasCpuA -ne $hasCpuB) { return $false }
    if ($hasCpuA -and $hasCpuB) {
        if (($null -eq $trA) -ne ($null -eq $trB)) { return $false }
        if ($null -ne $trA) {
            $checked = $true
            if ([Math]::Abs($trA.MinEp - $trB.MinEp) -gt 1e-6 -or [Math]::Abs($trA.MaxEp - $trB.MaxEp) -gt 1e-6) { return $false }
        }
    }
    return $checked
}
# 同じ親ディレクトリにある perf/ の perf-metrics.sh pack 成果物と中身まで一致する tar か検証する。
# 別タスクの .zip や内容が異なる .tar はスキップしない。
function Test-SiblingPackArchive([string]$arcPath, [string]$arcName, [string]$parentDir, [string[]]$sibDirs) {
    $parentLeaf = Split-Path -Leaf $parentDir
    if (-not (Test-PackTarName $arcName $parentLeaf)) { return $false }
    $tarExe = Join-Path $env:SystemRoot 'System32\tar.exe'
    if (-not (Test-Path -LiteralPath $tarExe)) { return $false }
    try {
        $entries = List-TarEntries $tarExe $arcPath
        if ($null -eq $entries -or $entries.Count -eq 0) { return $false }
        $tops = @{}
        $entryMap = @{}
        foreach ($raw in $entries) {
            $norm = $raw.Replace('\', '/') -replace '^\./', ''
            $normTrim = $norm.TrimEnd('/')
            if ($normTrim -eq '') { continue }
            $sl = $normTrim.IndexOf('/')
            $top = $(if ($sl -ge 0) { $normTrim.Substring(0, $sl) } else { $normTrim })
            $tops[$top.ToLowerInvariant()] = $top
            if (-not $norm.EndsWith('/')) { $entryMap[$norm.ToLowerInvariant()] = $raw }
        }
        if ($tops.Count -ne 1) { return $false }
        $topKey = @($tops.Keys)[0]
        $matchDir = $null
        foreach ($sd in $sibDirs) {
            if ((Split-Path -Leaf $sd).ToLowerInvariant() -eq $topKey) { $matchDir = $sd; break }
        }
        if ($null -eq $matchDir) { return $false }
        $metaKey = $topKey + '/perf_meta.csv'
        $cpuKey = $topKey + '/cpu_sched.csv'
        $hasMetaA = $entryMap.ContainsKey($metaKey)
        $sibMetaPath = Join-Path $matchDir 'perf_meta.csv'
        $hasMetaB = [IO.File]::Exists($sibMetaPath)
        $metaA = $null; $metaB = $null
        if ($hasMetaA -and $hasMetaB) {
            $mb = Read-TarEntryBytes $tarExe $arcPath $entryMap[$metaKey]
            if ($null -eq $mb) { return $false }
            $ms = New-Object IO.MemoryStream(, $mb)
            try { $metaA = Get-PerfMeta (Read-MetaTable $ms) } finally { $ms.Dispose() }
            $metaB = Read-Meta $matchDir
        }
        $hasCpuA = $entryMap.ContainsKey($cpuKey)
        $sibCpuPath = Join-Path $matchDir 'cpu_sched.csv'
        $hasCpuB = [IO.File]::Exists($sibCpuPath)
        $trA = $null; $trB = $null
        if ($hasCpuA -and $hasCpuB) {
            $cb = Read-TarEntryBytes $tarExe $arcPath $entryMap[$cpuKey]
            if ($null -eq $cb) { return $false }
            $ms = New-Object IO.MemoryStream(, $cb)
            try { $trA = Get-CsvTimeRangeFromStream $ms (Get-RecOffsetFromMeta $metaA) 'cpu_sched.csv' } finally { $ms.Dispose() }
            $fs = [IO.File]::OpenRead($sibCpuPath)
            try { $trB = Get-CsvTimeRangeFromStream $fs (Get-RecOffsetFromMeta $metaB) $sibCpuPath } finally { $fs.Dispose() }
        }
        return (Compare-PackIdentity $metaA $metaB $trA $trB $hasMetaA $hasMetaB $hasCpuA $hasCpuB)
    } catch {
        return $false
    }
}
# root の下の perf/ を探して found に足す (Dir = 読むディレクトリ、Label = 表示用、Extracted = アーカイブから展開したもの)。
# 下にある .zip / .tar は展開して、その中も同じように探す (front_perf_all.zip の中の
# front_logs_<サービス>_mid_<タスク ID>_perf.zip のように重なっていてもよい)。ただし perf/ と同じ場所にある
# perf-metrics.sh pack 命名の .tar / .tar.gz で中身もその perf/ と一致する場合だけ、重複展開を避けてスキップする。
function Find-PerfDirs([string]$root, [string]$label, [bool]$extracted, [int]$depth, [System.Collections.Generic.List[object]]$found) {
    if (Test-PerfDir $root) { $found.Add([pscustomobject]@{ Dir = $root; Label = $label; Extracted = $extracted }); return }
    $dirs = New-Object System.Collections.Generic.List[string]
    $arcs = New-Object System.Collections.Generic.List[object]
    foreach ($f in (Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue)) {
        if ($DataFiles -contains $f.Name) { if (-not $dirs.Contains($f.DirectoryName)) { $dirs.Add($f.DirectoryName) } }
        elseif ($ArchiveRe.IsMatch($f.Name)) { $arcs.Add($f) }
    }
    $parents = @{}
    foreach ($d in ($dirs | Sort-Object)) {
        $found.Add([pscustomobject]@{ Dir = $d; Label = (Sub-Label $label $root $d $extracted $false); Extracted = $extracted })
        $pd = [IO.Path]::GetDirectoryName($d)
        if (-not $parents.ContainsKey($pd)) { $parents[$pd] = New-Object System.Collections.Generic.List[string] }
        $parents[$pd].Add($d)
    }
    $sortedArcs = @($arcs | Sort-Object -Property FullName | Where-Object {
        -not ($parents.ContainsKey($_.DirectoryName) -and (Test-SiblingPackArchive $_.FullName $_.Name $_.DirectoryName $parents[$_.DirectoryName].ToArray()))
    })
    for ($ai = 0; $ai -lt $sortedArcs.Count; $ai++) {
        $a = $sortedArcs[$ai]
        $al = Sub-Label $label $root $a.FullName $extracted $true
        if ($depth -ge $MaxArchiveDepth) { Write-Warning "アーカイブの入れ子が深すぎるため展開しません: $al"; continue }
        if ($script:ProgressActive -and $depth -eq 1 -and $sortedArcs.Count -gt 1 -and $script:ProgressInputSpan -gt 0.0) {
            $arcPct = $script:ProgressInputBase + ($script:ProgressInputSpan * ([double]($ai + 1) / [double]$sortedArcs.Count))
            Update-ReportProgress $arcPct ("入力アーカイブを展開中 ({0}/{1})" -f ($ai + 1), $sortedArcs.Count) $a.Name $false
        }
        try { $tmp = Expand-PerfArchive $a.FullName } catch { Write-Warning ("展開できないため省略します: {0} ({1})" -f $al, $_.Exception.Message); continue }
        Find-PerfDirs $tmp $al $true ($depth + 1) $found
    }
}
function Resolve-PerfInputs([string[]]$paths, [string[]]$labels = @()) {
    $allFound = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $paths.Count; $i++) {
        $p = $paths[$i]
        $lb = $(if ($i -lt $labels.Count -and -not [string]::IsNullOrEmpty($labels[$i])) { $labels[$i] } else { '' })
        if (-not (Test-Path -LiteralPath $p)) { throw "入力が見つかりません: $p" }
        $item = Get-Item -LiteralPath $p
        if ($script:ProgressActive) {
            $inBase = 2.0 + (7.0 * [double]$i / [Math]::Max(1, $paths.Count))
            $inEnd = 2.0 + (7.0 * [double]($i + 1) / [Math]::Max(1, $paths.Count))
            $script:ProgressInputBase = $inBase
            $script:ProgressInputSpan = ($inEnd - $inBase)
            $dispIn = $(if ($lb -ne '') { $lb } else { $item.Name })
            Update-ReportProgress $inBase ("入力データを展開・検索中 ({0}/{1})" -f ($i + 1), $paths.Count) $dispIn $true
        }
        $found = New-Object System.Collections.Generic.List[object]
        if ($item.PSIsContainer) {
            Find-PerfDirs $item.FullName $item.FullName $false 0 $found
        } elseif ($item.Name.ToLowerInvariant().EndsWith('.csv')) {
            $found.Add([pscustomobject]@{ Dir = $item.DirectoryName; Label = $item.DirectoryName; Extracted = $false })
        } elseif ($ArchiveRe.IsMatch($item.Name)) {
            $useLbl = $(if ($lb -ne '') { $lb } else { $item.Name })
            Find-PerfDirs (Expand-PerfArchive $item.FullName) $useLbl $true 1 $found
        } else {
            throw "対応していない入力です (ディレクトリ / .zip / .tar.gz / .tar): $p"
        }
        if ($found.Count -eq 0) { throw "perf-metrics の出力 (perf_meta.csv・cli_datasource.csv・jvm_jstat_gc.csv・cpu_env.csv など) が見つかりません: $p" }
        foreach ($x in $found) { $allFound.Add($x) }
    }
    if ($allFound.Count -eq 0) { throw "perf-metrics の出力が見つかりません" }
    return , $allFound.ToArray()
}

function Read-PerfTable([string]$path, [string]$name, [double]$from, [double]$to, [bool]$useTime = $true) {
    $t = [PerfRpt]::ReadCsv($path, $name, $from, $to, $useTime)
    $wmsg = [string][PerfRpt]::PendingWarning
    if ($wmsg.Length -gt 0) { Write-Warning $wmsg; [PerfRpt]::PendingWarning = '' }
    return $t
}
function Read-PerfCsv([string]$dir, [string]$name) {
    return Read-PerfTable (Join-Path $dir $name) $name $script:FromEpoch $script:ToEpoch
}
# キーごとに行をまとめる (初出順)
function Group-By($t, [string[]]$keys) {
    if ($null -eq $t) { return (New-Object System.Collections.Specialized.OrderedDictionary) }
    return , [PerfRpt]::GroupBy($t, $keys)
}
function New-Table([string]$name, [string[]]$h) {
    $nt = [PerfRptTable]::new(); $nt.Name = $name; $nt.H = $h; $nt.I = @{}
    for ($i = 0; $i -lt $h.Length; $i++) { $nt.I[$h[$i]] = $i }
    $nt.Rows = New-Object 'System.Collections.Generic.List[string[]]'
    return $nt
}
# 縦持ち (1 行 = 時刻 × グループ) を横持ち (1 行 = 時刻、列 = グループ.項目) にする。
# そのときに無かったグループは 0 とする (スレッド数・メモリの分類など、無い = 0 のもの)。
function Pivot-Table($t, [string]$colKey, [string[]]$fields, [string[]]$order) {
    $p = [PerfRpt]::Pivot($t, $colKey, $fields, $order)
    if ($null -eq $p) { return $null }
    return [pscustomobject]@{ T = $p.T; Groups = $p.Groups }
}
# 時刻ごとに、分類 (map でまとめる) 別の合計を求める (例: top のプロセス別 CPU% → JBoss / 収集処理 / その他)
function Sum-ByEpoch($t, [string]$catKey, [string]$valKey, [hashtable]$map, [string[]]$cats) {
    return [PerfRpt]::SumByEpoch($t, $catKey, $valKey, $map, $cats)
}
# base の各行に、同じ epoch の extra の列を付け足す
function Join-ByEpoch($base, $extra) {
    if ($null -eq $base) { return $null }
    if ($null -eq $extra) { return $base }
    return [PerfRpt]::JoinByEpoch($base, $extra)
}

#------------------------------------------------------------------------------
# シート (表) のモデル
#------------------------------------------------------------------------------
function New-Sheet([string]$name, [string]$title, [string]$note, [int]$freezeCols, [string]$tab) {
    return [pscustomobject]@{
        Name = $name; Title = $title; Note = $note; FreezeCols = $freezeCols; Tab = $tab
        Cols = (New-Object System.Collections.Generic.List[object])
        Rows = (New-Object System.Collections.Generic.List[object])
        Groups = (New-Object System.Collections.Generic.List[object])
        CF = (New-Object System.Collections.Generic.List[object])
        C = @{}
        Truncated = $false
    }
}
# 列を足して列番号 (1 始まり) を返す。 cat=分類 label=見出し key=元の CSV 列名 fmt=書式 w=列幅
# spec = 列の定義 (C。計算方法を項目説明書に載せるため)
function Add-Col($sh, [string]$cat, [string]$label, [string]$key, [string]$fmt, [double]$w, $spec = $null) {
    $sh.Cols.Add([pscustomobject]@{ Cat = $cat; Label = $label; Key = $key; Fmt = $fmt; W = $w; Spec = $spec })
    return $sh.Cols.Count
}
function Add-Row($sh, [object[]]$vals, [string]$group) {
    if ($sh.Rows.Count -ge $MaxRows) { $sh.Truncated = $true; return }
    $n = $sh.Rows.Count
    if ($sh.Groups.Count -eq 0 -or $sh.Groups[$sh.Groups.Count - 1].Key -ne $group) {
        $sh.Groups.Add([pscustomobject]@{ Key = $group; Start = $n; End = $n; R1 = 0; R2 = 0 })
    } else { $sh.Groups[$sh.Groups.Count - 1].End = $n }
    $sh.Rows.Add($vals)
}
# 条件付き書式 (列 ID, 種類, 値, dxf)  種類: ge / gt / lt / eq (数値) / eqs (文字列) / bar
function Add-CF($sh, [string]$id, [string]$kind, [string]$val, [int]$dxf) { if ($sh.C.ContainsKey($id)) { $sh.CF.Add(@($sh.C[$id], $kind, $val, $dxf)) } }
$DATA_ROW = 7
function Fix-Ranges($sh) { foreach ($g in $sh.Groups) { $g.R1 = $DATA_ROW + $g.Start; $g.R2 = $DATA_ROW + $g.End } }

# 列の定義: C <ID> <分類> <見出し> <元の列名 (6 行目に表示)> <書式> <幅> <計算> <元の列 (カンマ区切り)> [倍率] [既定値]
#  計算: time 時刻 / raw そのまま / scale 倍率 / sum 合計 / diff 差 / ratio 比 (既定値 = 分母が無いとき) /
#        delta 前回からの増分 / rate 増分 ÷ 経過秒 / dratio 増分の比 / dflt 無ければ既定値 / const 定数 /
#        join 文字列の連結 / timems ミリ秒の UNIX 時刻 / tgroup スレッド名 → 用途
$OPS = @{ time = 0; raw = 1; scale = 2; sum = 3; diff = 4; ratio = 5; delta = 6; rate = 7; dratio = 8; dflt = 9; const = 10; join = 11; timems = 12; tgroup = 13; dsPools = 14; dsCap = 15; dsAvail = 16; dsUse = 17 }
$DsWaitNote = '【読み方】区間の待ち件数 (Δ WaitCount) は、前回の有効な計測から今回までに接続取得を待ったリクエストの件数です。使用中・アクティブ・アイドル・取得可能 (CSV) は今回の計測時点の接続数です。'
$DsSplitNote = 'XA の no-tx-separate-pool=true では、トランザクションに参加する接続と参加しない接続を別々のサブプールに保管します。設定上限 20 本ずつなら合計の保管上限は 40 本です。合計の空き枠は推定値です。CSV から分かるのはデータソース全体の統計までです。合計に空きがあっても、使う側のサブプールや同時貸出の上限で待ちが発生します。'
function C([string]$id, [string]$cat, [string]$label, [string]$key, [string]$fmt, [double]$w, [string]$op, [string]$src = '', [double]$f = 1.0, $dv = $null) {
    # Only formula definitions use commas as separators. A single CSV header can itself contain a comma.
    [string[]]$sources = @()
    if ($src -ne '') {
        if ($op -in @('sum', 'diff', 'ratio', 'dratio', 'join', 'rate', 'dsPools', 'dsCap', 'dsAvail', 'dsUse')) { $sources = $src.Split(',') }
        else { $sources = @($src) }
    }
    return [pscustomobject]@{ Id = $id; Cat = $cat; Label = $label; Key = $key; Fmt = $fmt; W = $w; Op = $op; Src = $sources; F = $f; Dv = $dv }
}
# 時系列の基本列 (日時)
function CT() { return (C 't' '基本' '日時' 'timestamp' 'dt' 19 'time') }
# perf-metrics.sh が書く列のうち、データシートに載せないもの (以前の版から表示していない列)。
# 「CSV 原文」の列は、表示定義が無く、ここにも無い列 (新しい版の収集スクリプトや手で足した列) だけに出す。
# 横持ちにするシート (NMT・スレッド状態・JBoss スレッド) は、<グループ>.<列> の <列> で判定する。
$CsvOmit = @{
    'cli_datasource'    = @('AverageCreationTime', 'AveragePoolTime', 'MaxPoolTime', 'TotalCreationTime', 'TotalPoolTime', 'XACommitAverageTime', 'XAEndAverageTime', 'XAEndCount', 'XAEndMaxTime', 'XAForgetCount', 'XAPrepareAverageTime', 'XAPrepareMaxTime', 'XARecoverCount', 'XARollbackAverageTime', 'XAStartAverageTime', 'XAStartCount', 'XAStartMaxTime')
    'cli_jvm'           = @('direct_capacity', 'pid', 'total_loaded_classes')
    'jvm_jstat_gc'      = @('CCSC', 'DTHR', 'PTHR')
    'jfr_stats'         = @('elapsed_slices', 'nmethod_code_mb')
    'os_top_summary'    = @('mem_buffcache_mib', 'mem_free_mib', 'swap_free_mib', 'swap_total_mib', 'tasks_stopped')
    'cpu_sched'         = @('load5', 'load15')
    'jvm_nmt'           = @('reserved_kb', 'committed_kb')
    'jvm_thread_states' = @('total', 'runnable', 'blocked', 'waiting', 'timed_waiting', 'busy')
    'os_jboss_threads'  = @('pid', 'threads', 'running', 'sleeping', 'disk_wait', 'other_state', 'cpu_pct', 'nonvol_ctxsw_per_sec')
}
function Test-CsvOmitted([string]$table, [string]$key) {
    # 表の名前は cli_jvm.csv / os_jboss_threads.csv#pivot / os_top_summary.csv#join の形
    $pivot = $table.EndsWith('#pivot')
    $base = ($table -replace '#.*$', '') -replace '\.csv$', ''
    if (-not $CsvOmit.ContainsKey($base)) { return $false }
    foreach ($f in $CsvOmit[$base]) {
        if ($key -eq $f -or ($pivot -and $key.EndsWith('.' + $f, [StringComparison]::OrdinalIgnoreCase))) { return $true }
    }
    return $false
}
function Get-CsvSpecs($t, [object[]]$specs) {
    $used = @{}
    foreach ($s in $specs) {
        if ($null -eq $s) { continue }
        $present = @($s.Src | Where-Object { $t.I.ContainsKey($_) })
        if ($s.Op -eq 'time') {
            if (-not $t.I.ContainsKey('epoch')) { continue }
            $s.Key = $t.H[$(if ($t.I.ContainsKey('timestamp')) { $t.I['timestamp'] } else { $t.I['epoch'] })]
        } elseif ($s.Op -eq 'join') {
            if ($present.Count -eq 0) { continue }
            if ($present.Count -lt $s.Src.Count) { $s.Src = $present; $s.Key = $present -join ' / ' }
        } elseif ($s.Op -eq 'rate' -and $s.Src.Count -eq 2 -and $t.I.ContainsKey($s.Src[0]) -and -not $t.I.ContainsKey($s.Src[1])) {
            # 2 つ目 (経過秒の元の列) が無い CSV は、epoch の差を経過秒にする
            $s.Src = @($s.Src[0])
        } elseif ($s.Op -in @('dsAvail', 'dsUse')) {
            if (-not $t.I.ContainsKey('InUseCount')) { continue }
        } elseif ($s.Op -notin @('dsPools', 'dsCap') -and $present.Count -ne $s.Src.Count) { continue }
        if ($s.Op -in @('time', 'timems')) { $used['timestamp'] = $true; $used['epoch'] = $true }
        # 表示定義のある列 (増分・比率・合計などの計算に使う列を含む) は「CSV 原文」に重ねて載せない。
        # 原文として載せるのは、どの表示定義も使っていない列 (追加列・新しい版の列) だけ。
        foreach ($nm in $s.Src) { if ($nm -ne '' -and $t.I.ContainsKey($nm)) { $used[$nm] = $true } }
        if ($s.Src.Count -eq 1 -and $s.Key -eq $s.Src[0]) { $s.Key = $t.H[$t.I[$s.Src[0]]] }
        $s
    }
    foreach ($key in $t.H) {
        if ([PerfRpt]::IsUnnamed($key) -and [PerfRpt]::ColumnEmpty($t, $key)) { continue }
        if (-not $used.ContainsKey($key) -and -not (Test-CsvOmitted ([string]$t.Name) $key)) {
            C ('csv:' + $key) 'CSV 原文' $key $key 'text' ([Math]::Max(14, [Math]::Min(40, (Units $key) + 2))) 'raw' $key
        }
    }
}
# 値がひとつも無い列を除く (keep の列 ID は残す)
function Drop-EmptyCols($sh, [string[]]$keep) {
    $nc = $sh.Cols.Count
    if ($nc -eq 0) { return }
    $ids = @{}; foreach ($k in $sh.C.Keys) { $ids[[int]$sh.C[$k] - 1] = $k }
    $use = [PerfRpt]::ColumnUsed($sh.Rows, $nc)
    for ($c = 0; $c -lt $nc; $c++) { if ($keep -contains $ids[$c] -or $ids[$c].StartsWith('csv:')) { $use[$c] = $true } }
    $idxList = New-Object System.Collections.Generic.List[int]
    for ($c = 0; $c -lt $nc; $c++) { if ($use[$c]) { $idxList.Add($c) } }
    if ($idxList.Count -eq $nc) { return }
    $idx = $idxList.ToArray()
    $cols = New-Object System.Collections.Generic.List[object]; $C2 = @{}
    foreach ($c in $idx) { $cols.Add($sh.Cols[$c]); $C2[$ids[$c]] = $cols.Count }
    $sh.Cols = $cols; $sh.Rows = [PerfRpt]::ProjectRows($sh.Rows, $idx); $sh.C = $C2
    $cf = New-Object System.Collections.Generic.List[object]
    foreach ($x in $sh.CF) { $old = [int]$x[0] - 1; $k = $ids[$old]; if ($C2.ContainsKey($k)) { $cf.Add(@($C2[$k], $x[1], $x[2], $x[3])) } }
    $sh.CF = $cf
}
function Build-Sheet($t, [string]$name, [string]$title, [string]$note, [int]$freeze, [string]$tab, [object[]]$specs, [string[]]$groupBy = @()) {
    $sh = New-Sheet $name $title $note $freeze $tab
    # 元の CSV に無い列 (古い版・取得できなかった項目) は作らない
    $specs = @(Get-CsvSpecs $t $specs)
    $n = $specs.Count
    if ($n -ge $COLN.Length) { throw "$name : Excel の上限 (16,384 列) を超えています ($n 列)" }
    $op = New-Object 'int[]' $n; $src = New-Object 'object[]' $n; $f = New-Object 'double[]' $n; $dv = New-Object 'object[]' $n
    $tx = New-Object 'bool[]' $n; $rd = New-Object 'int[]' $n
    for ($i = 0; $i -lt $n; $i++) {
        $s = $specs[$i]
        $sh.C[$s.Id] = Add-Col $sh $s.Cat $s.Label $s.Key $s.Fmt $s.W $s
        $o = $OPS[$s.Op]; if ($null -eq $o) { throw "未定義の計算: $($s.Op)" }
        $op[$i] = [int]$o
        $ix = New-Object System.Collections.Generic.List[int]
        foreach ($nm in $s.Src) { if ($nm -ne '') { $q = $t.I[$nm]; $ix.Add($(if ($null -eq $q) { -1 } else { [int]$q })) } }
        if ($t.Name -eq 'jvm_jstat_gc.csv' -and $t.I.ContainsKey('uptime_s') -and $s.Op -in @('delta', 'dratio')) {
            $ix.Add([int]$t.I['uptime_s'])
        }
        $src[$i] = $ix.ToArray()
        $f[$i] = $s.F; $dv[$i] = $s.Dv
        $tx[$i] = ($s.Fmt -eq 'text' -or $s.Fmt -eq 'textc' -or $s.Fmt -eq 'wrap')
        $r0 = $ROUND[$s.Fmt]; $rd[$i] = $(if ($null -eq $r0 -or $s.Op -eq 'time' -or $s.Op -eq 'timems') { -1 } else { [int]$r0 })
    }
    $ei = $(if ($t.I.ContainsKey('epoch')) { [int]$t.I['epoch'] } else { -1 })
    # 行ごとの計算はクラスの中でまとめて行う (PowerShell の関数を行ごとに呼ぶと遅いため)
    $rows = $sh.Rows
    if ($groupBy.Count -gt 0) {
        $grp = Group-By $t $groupBy
        foreach ($key in $grp.Keys) {
            $start = $rows.Count
            $ok = $PerfRpt::EvalAll($grp[$key], $rows, $MaxRows, $ei, $op, $src, $f, $dv, $tx, $rd)
            if ($rows.Count -gt $start) { $sh.Groups.Add([pscustomobject]@{ Key = $key; Start = $start; End = $rows.Count - 1; R1 = 0; R2 = 0 }) }
            if (-not $ok) { $sh.Truncated = $true; break }
        }
    } else {
        $ok = $PerfRpt::EvalAll($t.Rows, $rows, $MaxRows, $ei, $op, $src, $f, $dv, $tx, $rd)
        if ($rows.Count -gt 0) { $sh.Groups.Add([pscustomobject]@{ Key = ''; Start = 0; End = $rows.Count - 1; R1 = 0; R2 = 0 }) }
        if (-not $ok) { $sh.Truncated = $true }
    }
    Fix-Ranges $sh
    return $sh
}
# 列の値の統計 (グループを指定すると、その範囲だけ)
function ColVals($sh, [string]$id, $grp) {
    $l = NewList
    if ($null -eq $sh -or -not $sh.C.ContainsKey($id)) { return , $l }
    $c = [int]$sh.C[$id] - 1
    $a = 0; $b = $sh.Rows.Count - 1
    if ($null -ne $grp) { $a = [int]$grp.Start; $b = [int]$grp.End }
    if ($b -ge $a) { [PerfRpt]::FillDoubles($sh.Rows, $c, $a, $b, $l) }
    return , $l
}
function ColStat($sh, [string]$id, $grp = $null) {
    if ($null -eq $sh -or -not $sh.C.ContainsKey($id)) { return $null }
    $c = [int]$sh.C[$id] - 1
    $a = 0; $b = $sh.Rows.Count - 1
    if ($null -ne $grp) { $a = [int]$grp.Start; $b = [int]$grp.End }
    return Wrap-Stat ([PerfRpt]::StatColumn($sh.Rows, $c, $a, $b))
}
function ColSum($sh, [string]$id, $grp = $null) {
    if ($null -eq $sh -or -not $sh.C.ContainsKey($id)) { return $null }
    $c = [int]$sh.C[$id] - 1
    $a = 0; $b = $sh.Rows.Count - 1
    if ($null -ne $grp) { $a = [int]$grp.Start; $b = [int]$grp.End }
    return [PerfRpt]::SumColumn($sh.Rows, $c, $a, $b)
}
function ColMax($sh, [string]$id, $grp = $null) {
    if ($null -eq $sh -or -not $sh.C.ContainsKey($id)) { return $null }
    $c = [int]$sh.C[$id] - 1
    $a = 0; $b = $sh.Rows.Count - 1
    if ($null -ne $grp) { $a = [int]$grp.Start; $b = [int]$grp.End }
    return [PerfRpt]::MaxColumn($sh.Rows, $c, $a, $b)
}
function ColLast($sh, [string]$id, $grp = $null) {
    if ($null -eq $sh -or -not $sh.C.ContainsKey($id)) { return $null }
    $c = [int]$sh.C[$id] - 1; $a = 0; $b = $sh.Rows.Count - 1
    if ($null -ne $grp) { $a = [int]$grp.Start; $b = [int]$grp.End }
    if ($b -lt $a) { return $null }
    return [PerfRpt]::LastValue($sh.Rows, $c, $a, $b)
}
# 条件を満たした行の数
function ColCount($sh, [string]$id, [scriptblock]$cond, $grp = $null) {
    $n = 0; foreach ($v in (ColVals $sh $id $grp)) { if (& $cond $v) { $n++ } }; return $n
}
# 同じ時刻の行 (データソース・ワーカー・デプロイメントなどのグループ) の値を合計した時系列の統計
function SumByTime($sh, [string]$id) {
    if ($null -eq $sh -or -not $sh.C.ContainsKey($id) -or -not $sh.C.ContainsKey('t')) { return $null }
    $c = [int]$sh.C[$id] - 1; $ct = [int]$sh.C['t'] - 1
    return Wrap-Stat ([PerfRpt]::SumByTime($sh.Rows, $ct, $c))
}

function Write-TableSheet([System.IO.Compression.ZipArchive]$zip, $sh, [int]$sheetIdx) {
    $nc = $sh.Cols.Count; $nr = $sh.Rows.Count
    if ($nc -ge $COLN.Length) { throw "$($sh.Name): Excel の上限 (16,384 列) を超えています ($nc 列)" }
    $e = $zip.CreateEntry("xl/worksheets/sheet$sheetIdx.xml", [IO.Compression.CompressionLevel]::Fastest)
    $w = New-Object IO.StreamWriter($e.Open(), $Utf8, 1048576)
    try {
    $w.Write((Ws-Begin $sh.Tab $true $(if ($nr -gt 0) { $sh.FreezeCols } else { 0 }) $(if ($nr -gt 0) { 6 } else { 0 }) $false 90))
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<cols>')
    for ($c = 1; $c -le $nc; $c++) { [void]$sb.Append('<col min="' + $c + '" max="' + $c + '" width="' + ([double]$sh.Cols[$c - 1].W).ToString($Inv) + '" customWidth="1"/>') }
    [void]$sb.Append('</cols><sheetData>')
    [void]$sb.Append((Row 1 (StrC 'A1' $sh.Title $S_TITLE) 24))
    $note = $sh.Note
    if ($sh.Truncated) { $note += '（行数が多いため先頭 ' + $MaxRows + ' 行だけを載せています。残りは CSV を参照してください）' }
    [void]$sb.Append((Row 2 (StrC 'A2' $note $S_NOTE) 0))
    $merges = New-Object System.Collections.Generic.List[string]
    # 4 行目: 分類 (同じ分類が続く列は結合)、5 行目: 見出し、6 行目: 元の CSV 列名
    $out = New-Object System.Text.StringBuilder
    $c = 1
    while ($c -le $nc) {
        $j = $c; while ($j -lt $nc -and $sh.Cols[$j].Cat -ceq $sh.Cols[$c - 1].Cat) { $j++ }
        [void]$out.Append((StrC ($COLN[$c] + '4') $sh.Cols[$c - 1].Cat $S_BAND))
        for ($i = $c + 1; $i -le $j; $i++) { [void]$out.Append((EmptyC ($COLN[$i] + '4') $S_BAND)) }
        if ($j -gt $c) { $merges.Add($COLN[$c] + '4:' + $COLN[$j] + '4') }
        $c = $j + 1
    }
    [void]$sb.Append((Row 4 $out.ToString() 18))
    [void]$out.Clear(); for ($c = 1; $c -le $nc; $c++) { [void]$out.Append((StrC ($COLN[$c] + '5') $sh.Cols[$c - 1].Label $S_HDR)) }
    # 見出しの行の高さ (HeadHt があればその値。比較サマリーのタスク一覧は見出しが長い)
    $hh = 32; if ($null -ne $sh.PSObject.Properties['HeadHt']) { $hh = [double]$sh.HeadHt }
    [void]$sb.Append((Row 5 $out.ToString() $hh))
    [void]$out.Clear(); $kh = 13.5
    for ($c = 1; $c -le $nc; $c++) {
        $ckTxt = [string]$sh.Cols[$c - 1].Key
        [void]$out.Append((StrC ($COLN[$c] + '6') $ckTxt $S_COLKEY))
        $h6 = ColKeyHt $ckTxt ([double]$sh.Cols[$c - 1].W); if ($h6 -gt $kh) { $kh = $h6 }
    }
    [void]$sb.Append((Row 6 $out.ToString() $kh))
    $w.Write($sb.ToString())
    if ($nr -eq 0) {
        $w.Write((Row 7 (StrC 'A7' '（この期間のデータがありません）' $S_NOTE) 0))
    }
    $fm = New-Object 'string[]' $nc; $st = New-Object 'int[]' $nc
    for ($c = 0; $c -lt $nc; $c++) { $fm[$c] = $sh.Cols[$c].Fmt; $s2 = $FMTS[$fm[$c]]; if ($null -eq $s2) { $s2 = $S_TEXT }; $st[$c] = $s2 }
    $PerfRpt::WriteRows($w, $sh.Rows, $fm, $st, $S_TEXT, $DATA_ROW, $COLN)
    $w.Write('</sheetData>')
    $extra = ''
    $last = $DATA_ROW + [Math]::Max($nr, 1) - 1
    if ($nr -gt 0) {
        $extra += '<autoFilter ref="A6:' + $COLN[$nc] + $last + '"/>'
        Add-DefName $sheetIdx '_xlnm._FilterDatabase' ((Quote-Sheet $sh.Name) + '!$A$6:$' + $COLN[$nc] + '$' + $last)
    }
    $extra += Merges $merges
    if ($nr -gt 0 -and $sh.CF.Count -gt 0) {
        $prio = 1
        foreach ($cf in $sh.CF) {
            $col = $COLN[[int]$cf[0]]; $sq = $col + $DATA_ROW + ':' + $col + $last
            $extra += '<conditionalFormatting sqref="' + $sq + '">'
            switch ($cf[1]) {
                'ge' { $extra += '<cfRule type="cellIs" dxfId="' + $cf[3] + '" priority="' + $prio + '" operator="greaterThanOrEqual"><formula>' + $cf[2] + '</formula></cfRule>' }
                'gt' { $extra += '<cfRule type="cellIs" dxfId="' + $cf[3] + '" priority="' + $prio + '" operator="greaterThan"><formula>' + $cf[2] + '</formula></cfRule>' }
                'lt' { $extra += '<cfRule type="cellIs" dxfId="' + $cf[3] + '" priority="' + $prio + '" operator="lessThan"><formula>' + $cf[2] + '</formula></cfRule>' }
                'eq' { $extra += '<cfRule type="cellIs" dxfId="' + $cf[3] + '" priority="' + $prio + '" operator="equal"><formula>' + $cf[2] + '</formula></cfRule>' }
                'eqs' { $extra += '<cfRule type="cellIs" dxfId="' + $cf[3] + '" priority="' + $prio + '" operator="equal"><formula>' + (X ('"' + $cf[2] + '"')) + '</formula></cfRule>' }
                'bar' { $extra += '<cfRule type="dataBar" priority="' + $prio + '"><dataBar><cfvo type="num" val="0"/><cfvo type="num" val="' + $cf[2] + '"/><color rgb="FFA6A6A6"/></dataBar></cfRule>' }
            }
            $extra += '</conditionalFormatting>'
            $prio++
        }
    }
    # リンク (Links = @(セル, 相対パス) の並び。比較サマリーのタスク一覧 → タスクごとのブック)。
    # 関係のファイル (.rels) は、このシートのエントリを閉じた後に書く (zip は 1 つずつしか書けない)
    $rl = ''
    if ($null -ne $sh.PSObject.Properties['Links'] -and $sh.Links.Count -gt 0) {
        $hl = ''; $k = 0
        foreach ($lk in $sh.Links) {
            $k++
            $hl += '<hyperlink ref="' + $lk[0] + '" r:id="rId' + $k + '"/>'
            $rl += '<Relationship Id="rId' + $k + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' + (X $lk[1]) + '" TargetMode="External"/>'
        }
        $extra += '<hyperlinks>' + $hl + '</hyperlinks>'
    }
    Add-DefName $sheetIdx '_xlnm.Print_Titles' ((Quote-Sheet $sh.Name) + '!$4:$6')
    $w.Write((Ws-End 'landscape' $true $false $sh.Title $extra))
    } finally { $w.Dispose() }
    if ($rl -ne '') { Add-TextEntry $zip ('xl/worksheets/_rels/sheet' + $sheetIdx + '.xml.rels') ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $rl + '</Relationships>') }
}

$DefNames = New-Object System.Collections.Generic.List[object]
function Add-DefName([int]$sheetIdx, [string]$name, [string]$ref) { $DefNames.Add(@(($sheetIdx - 1), $name, $ref)) }

#------------------------------------------------------------------------------
# 見出しつきの小さな表を縦に並べるシート (④ CPU 判定・JFR 上位・JFR 記録・サマリーの一部)
#  書式: text / textc / wrap / key (見出し列) / bold / big (大きな文字) / int / dec1 / dec2 / dec3 / pct / dt
#        末尾に + を付けると、その列から右端までを結合する (長い文章)
#------------------------------------------------------------------------------
function New-Sec([string]$title, [string]$note, [string[]]$head, [string[]]$fmt) {
    return [pscustomobject]@{ Title = $title; Note = $note; Head = $head; Fmt = $fmt; Rows = (New-Object System.Collections.Generic.List[object]) }
}
function Sec-Add($sec, [object[]]$vals) { $sec.Rows.Add($vals) }

# セクションの既知の列は「元の列名、見出し、書式、任意の変換」。追加列は原文で載せる。
function Add-CsvSection($sections, $t, [string]$title, [string]$note, [object[]]$columns,
        [string[]]$omit = @(), [string]$kind = '', [int]$limit = 0) {
    $used = @{}
    foreach ($key in $omit) { $used[$key] = $true }
    $cols = New-Object System.Collections.Generic.List[object]
    foreach ($col in $columns) {
        $sources = @($col[0] -split ',' | Where-Object { $_ -ne '' })
        if (@($sources | Where-Object { -not $t.I.ContainsKey($_) }).Count -gt 0) { continue }
        foreach ($key in $sources) { $used[$key] = $true }
        $cols.Add($col)
    }
    if ($t.SyntheticEpoch) { $used['epoch'] = $true }
    $extras = @($t.H | Where-Object { -not $used.ContainsKey($_) })
    foreach ($key in $extras) { $cols.Add(@($key, $key, 'text')) }
    if ($cols.Count -eq 0) { return }
    $head = @($cols | ForEach-Object { $_[1] })
    $fmt = @($cols | ForEach-Object { $_[2] })
    if ($extras.Count -gt 0) {
        for ($i = 0; $i -lt $fmt.Count; $i++) { $fmt[$i] = $fmt[$i].TrimEnd('+') }
    }
    $sec = New-Sec $title $note $head $fmt
    $sec | Add-Member -NotePropertyName CsvHeaders -NotePropertyValue $extras
    foreach ($r in $t.Rows) {
        if ($kind -ne '' -and [PerfRpt]::G($t, $r, 'kind') -ne $kind) { continue }
        $values = New-Object 'object[]' $cols.Count
        for ($i = 0; $i -lt $cols.Count; $i++) {
            $col = $cols[$i]
            if ($col.Count -gt 3) { $values[$i] = & $col[3] }
            elseif ($col[2] -in @('int', 'dec1', 'dec2')) { $values[$i] = [PerfRpt]::GD($t, $r, $col[0]) }
            else { $values[$i] = [PerfRpt]::G($t, $r, $col[0]) }
        }
        Sec-Add $sec $values
        if ($limit -gt 0 -and $sec.Rows.Count -ge $limit) { break }
    }
    if ($sec.Rows.Count -gt 0) { $sections.Add($sec) }
}
$SEC_STYLE = @{ text = $S_TEXT; textc = $S_TEXTC; wrap = $S_WRAP; key = $S_KEY; bold = $S_WRAPB; big = $S_BIG; int = $S_INT; dec1 = $S_DEC1; dec2 = $S_DEC2; dec3 = $S_DEC3; pct = $S_PCT; dt = $S_DT; dts = $S_DTS; dtms = $S_DTMS; intb = $S_INTB; dec1b = $S_DEC1B; dec2b = $S_DEC2B; pctb = $S_PCTB; muted = $S_MUTED; note = $S_NOTEW; sevh = $S_SEVH; sevm = $S_SEVM; sevl = $S_SEVL }
# 書式の末尾の +N は右へ N 列を結合 (+ だけなら右端まで)。値は @{ V = 値; F = 書式 } で 1 セルだけ書式を変えられる
function Sec-Span([string]$fm, [int]$pos, [int]$nc) {
    $m = [regex]::Match($fm, '^([a-z0-9]+)(\+([0-9]*))?$')
    $base = $m.Groups[1].Value; $span = 0
    if ($m.Groups[2].Success) { if ($m.Groups[3].Value -eq '') { $span = $nc - $pos } else { $span = [int]$m.Groups[3].Value } }
    if ($pos + $span -gt $nc) { $span = [Math]::Max(0, $nc - $pos) }
    return @($base, $span)
}
# セクションを XML の行にする。$r は開始行 ([ref])。結合範囲は $merges に足す
function Sec-Xml($sec, [double[]]$widths, [ref]$r, [System.Collections.Generic.List[string]]$merges) {
    $nc = $widths.Length
    $sb = New-Object System.Text.StringBuilder
    $row = $r.Value
    $total = 0.0; foreach ($x in $widths) { $total += $x }
    if ($sec.Title -ne '') { [void]$sb.Append((Row $row (StrC ('A' + $row) ('■ ' + $sec.Title) $S_SEC) 20)); $row++ }
    if ($sec.Note -ne '') {
        $cells = StrC ('A' + $row) $sec.Note $S_NOTEW
        for ($j = 2; $j -le $nc; $j++) { $cells += EmptyC ($COLN[$j] + $row) $S_NOTEW }
        [void]$sb.Append((Row $row $cells ([Math]::Max(15, (WrapHt $sec.Note ($total * 0.98)))))); $merges.Add('A' + $row + ':' + $COLN[$nc] + $row); $row++
    }
    if ($null -ne $sec.Head -and $sec.Head.Count -gt 0) {
        $cells = ''; $pos = 1; $hh = 20
        for ($i = 0; $i -lt $sec.Head.Count -and $pos -le $nc; $i++) {
            $sp = Sec-Span $sec.Fmt[$i] $pos $nc
            $cells += StrC ($COLN[$pos] + $row) $sec.Head[$i] $S_HDR
            for ($j = $pos + 1; $j -le $pos + $sp[1]; $j++) { $cells += EmptyC ($COLN[$j] + $row) $S_HDR }
            if ($sp[1] -gt 0) { $merges.Add($COLN[$pos] + $row + ':' + $COLN[$pos + $sp[1]] + $row) }
            # 見出しは太字のため少し広めに見積もって折り返しの行数を求める
            $wd = 0.0; for ($j = $pos; $j -le $pos + $sp[1]; $j++) { $wd += $widths[$j - 1] }
            $h = WrapHt $sec.Head[$i] ($wd * 0.85); if ($h -gt $hh) { $hh = $h }
            $pos += $sp[1] + 1
        }
        [void]$sb.Append((Row $row $cells $hh)); $row++
    }
    foreach ($vals in $sec.Rows) {
        $cells = ''; $ht = 0; $pos = 1
        for ($i = 0; $i -lt $sec.Fmt.Count -and $pos -le $nc; $i++) {
            $sp = Sec-Span $sec.Fmt[$i] $pos $nc
            $fm = $sp[0]
            $v = $null; if ($i -lt $vals.Count) { $v = $vals[$i] }
            if ($v -is [hashtable]) { if ($v.ContainsKey('F')) { $fm = $v['F'] }; $v = $v['V'] }
            $st = $SEC_STYLE[$fm]; if ($null -eq $st) { $st = $S_TEXT }
            $ref = $COLN[$pos] + $row
            if ($null -eq $v) { $cells += EmptyC $ref $st }
            elseif ($v -is [string] -or @('text', 'textc', 'wrap', 'key', 'bold', 'big', 'muted', 'sevh', 'sevm', 'sevl', 'note') -contains $fm) { $cells += StrC $ref ([string]$v) $st }
            else { $cells += NumC $ref $v $st }
            $wd = 0.0; for ($j = $pos; $j -le $pos + $sp[1]; $j++) { $wd += $widths[$j - 1] }
            for ($j = $pos + 1; $j -le $pos + $sp[1]; $j++) { $cells += EmptyC ($COLN[$j] + $row) $st }
            if ($sp[1] -gt 0) { $merges.Add($COLN[$pos] + $row + ':' + $COLN[$pos + $sp[1]] + $row) }
            if ($null -ne $v -and @('wrap', 'bold', 'big', 'key', 'text', 'note', 'sevh', 'sevm', 'sevl') -contains $fm) {
                # note は 9 ポイントのため 1 行に入る文字が多い
                $h = WrapHt ([string]$v) $(if ($fm -eq 'note') { $wd * 1.15 } else { $wd })
                if ($fm -eq 'big') { $h = [Math]::Max(30, $h * 1.25) }
                if ($fm -eq 'text' -or $fm -eq 'key') { $h = 0 }
                if ($h -gt $ht) { $ht = $h }
            }
            $pos += $sp[1] + 1
        }
        [void]$sb.Append((Row $row $cells $ht)); $row++
    }
    $r.Value = $row + 1
    return $sb.ToString()
}
function Get-SectionLayout($secs, [double[]]$widths, [bool]$hasSub, [bool]$hasNote) {
    $nc = $widths.Length
    foreach ($sec in $secs) { if ($null -ne $sec) { $nc = [Math]::Max($nc, $sec.Head.Count) } }
    $r = 2
    if ($hasSub) { $r++ }
    if ($hasNote) { $r++ }
    $r++
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($sec in $secs) {
        if ($null -eq $sec) { continue }
        if ($sec.Title -ne '') { $r++ }
        if ($sec.Note -ne '') { $r++ }
        $colOf = @{}
        if ($null -ne $sec.Head -and $sec.Head.Count -gt 0) {
            $pos = 1
            for ($i = 0; $i -lt $sec.Head.Count -and $pos -le $nc; $i++) {
                $sp = Sec-Span $sec.Fmt[$i] $pos $nc
                $hKey = [string]$sec.Head[$i]
                if ($hKey -ne '' -and -not $colOf.ContainsKey($hKey)) { $colOf[$hKey] = $pos }
                $pos += $sp[1] + 1
            }
            $r++
        }
        $r1 = $r
        $r += $sec.Rows.Count
        $r2 = $r - 1
        $out.Add([pscustomobject]@{ Sec = $sec; Title = [string]$sec.Title; R1 = $r1; R2 = $r2; ColOf = $colOf })
        $r++
    }
    return $out
}
function Write-SectionsSheet([int]$sheetIdx, [string]$name, [string]$title, [string]$note, [double[]]$widths, $secs, [string]$tab, [string]$orient, [bool]$selected, [string]$sub = '') {
    $nc = $widths.Length
    foreach ($sec in $secs) { $nc = [Math]::Max($nc, $sec.Head.Count) }
    if ($nc -ge $COLN.Length) { throw "$name : Excel の上限 (16,384 列) を超えています ($nc 列)" }
    if ($nc -gt $widths.Length) { $widths += @(20.0) * ($nc - $widths.Length) }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append((Ws-Begin $tab $true 0 0 $selected 90))
    [void]$sb.Append('<cols>')
    for ($c = 1; $c -le $nc; $c++) { [void]$sb.Append('<col min="' + $c + '" max="' + $c + '" width="' + $widths[$c - 1].ToString($Inv) + '" customWidth="1"/>') }
    [void]$sb.Append('</cols><sheetData>')
    [void]$sb.Append((Row 1 (StrC 'A1' $title $S_TITLE) 26))
    $merges = New-Object System.Collections.Generic.List[string]
    $total = 0.0; foreach ($x in $widths) { $total += $x }
    $r = 2
    if ($sub -ne '') { [void]$sb.Append((Row $r (StrC ('A' + $r) $sub $S_HEAD) 21)); $r++ }
    if ($note -ne '') { [void]$sb.Append((Row $r (StrC ('A' + $r) $note $S_NOTEW) ([Math]::Max(15, (WrapHt $note ($total * 0.98)))))); $merges.Add('A' + $r + ':' + $COLN[$nc] + $r); $r++ }
    $r++
    foreach ($sec in $secs) { if ($null -ne $sec) { [void]$sb.Append((Sec-Xml $sec $widths ([ref]$r) $merges)) } }
    [void]$sb.Append('</sheetData>')
    [void]$sb.Append((Ws-End $orient $true $false $title (Merges $merges)))
    Add-DefName $sheetIdx '_xlnm.Print_Area' ((Quote-Sheet $name) + '!$A$1:$' + $COLN[$nc] + '$' + [Math]::Max($r, 4))
    return $sb.ToString()
}

#------------------------------------------------------------------------------
# グラフ (DrawingML 散布図。時間軸は全グラフ共通)
#------------------------------------------------------------------------------
$LineStyles = @(
    @('000000', 22225, 'solid'), @('595959', 15875, 'dash'), @('8C8C8C', 15875, 'sysDot'),
    @('262626', 12700, 'lgDash'), @('A6A6A6', 15875, 'dashDot'), @('404040', 12700, 'sysDash'), @('7F7F7F', 12700, 'lgDashDot')
)
function C-Title([string]$t, [int]$sz) {
    return '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + $sz + '" b="1"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>' + $FONT + '</a:defRPr></a:pPr><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="' + $sz + '" b="1"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>' + $FONT + '</a:rPr><a:t>' + (X $t) + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
}
function Ax-Title([string]$t, [bool]$horizontal = $false) {
    $bp = $(if ($horizontal) { '<a:bodyPr/>' } else { '<a:bodyPr rot="-5400000" vert="horz"/>' })
    return '<c:title><c:tx><c:rich>' + $bp + '<a:lstStyle/><a:p><a:pPr><a:defRPr sz="800" b="0"><a:solidFill><a:srgbClr val="404040"/></a:solidFill>' + $FONT + '</a:defRPr></a:pPr><a:r><a:rPr lang="ja-JP" altLang="en-US" sz="800" b="0"><a:solidFill><a:srgbClr val="404040"/></a:solidFill>' + $FONT + '</a:rPr><a:t>' + (X $t) + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
}
function Tx-Pr([int]$sz, [string]$rot) {
    return '<c:txPr><a:bodyPr' + $(if ($rot -ne '') { ' rot="' + $rot + '" vert="horz"' } else { '' }) + '/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + $sz + '"><a:solidFill><a:srgbClr val="404040"/></a:solidFill>' + $FONT + '</a:defRPr></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr>'
}
$AXLN = '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="808080"/></a:solidFill></a:ln></c:spPr>'
$GRID = '<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E0E0E0"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>'
function Rng([string]$sheet, [int]$col, [int]$r1, [int]$r2) { return (Quote-Sheet $sheet) + '!$' + $COLN[$col] + '$' + $r1 + ':$' + $COLN[$col] + '$' + $r2 }
function Axis-Num([object]$v, [bool]$positiveOnly = $false) {
    if ($null -eq $v) { return '' }
    $d = [double]$v
    if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return '' }
    if ($positiveOnly -and $d -le 0.0) { return '' }
    $ad = [Math]::Abs($d)
    if ($ad -eq 0.0) { return '0' }
    if ($ad -lt 1e12 -and $ad -ge 1e-6) { return $d.ToString('0.######', $Inv) }
    return $d.ToString('R', $Inv)
}
function Ser-Sc([int]$i, $s) {
    $ln = $LineStyles[$i % $LineStyles.Count]
    $sp = '<c:spPr><a:ln w="' + $ln[1] + '" cap="rnd"><a:solidFill><a:srgbClr val="' + $ln[0] + '"/></a:solidFill><a:prstDash val="' + $ln[2] + '"/><a:round/></a:ln></c:spPr>'
    return '<c:ser><c:idx val="' + $i + '"/><c:order val="' + $i + '"/><c:tx><c:v>' + (X $s.N) + '</c:v></c:tx>' + $sp + '<c:marker><c:symbol val="none"/></c:marker><c:xVal><c:numRef><c:f>' + (X (Rng $s.S $s.X $s.R1 $s.R2)) + '</c:f></c:numRef></c:xVal><c:yVal><c:numRef><c:f>' + (X (Rng $s.S $s.Y $s.R1 $s.R2)) + '</c:f></c:numRef></c:yVal><c:smooth val="0"/></c:ser>'
}
# -From / -To の指定の表示 (片方だけ指定したときは、指定した側だけを出す)
function Get-RangeArgText() {
    $raT = @()
    if ($From -ne '') { $raT += ('-From ' + $From) }
    if ($To -ne '') { $raT += ('-To ' + $To) }
    return ($raT -join ' ')
}
$ChartTimeUnitOrder = @('auto', '1h', '3h', '6h', '12h')
$script:ChartTimeUnitEff = 'auto'
function Normalize-ChartTimeUnit([string]$val) {
    if ([string]::IsNullOrWhiteSpace($val)) { return 'auto' }
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $val.Trim().ToCharArray()) {
        $code = [int]$ch
        if ($code -ge 0xFF01 -and $code -le 0xFF5E) { [void]$sb.Append([char]($code - 0xFEE0)) }
        elseif ($code -eq 0x3000) { [void]$sb.Append(' ') }
        else { [void]$sb.Append($ch) }
    }
    $s = ($sb.ToString().Trim().ToLowerInvariant() -replace '[\s_-]+', '')
    $s = ($s -replace '単位$', '')
    switch ($s) {
        'auto'    { return 'auto' }
        '0'       { return 'auto' }
        '自動'    { return 'auto' }
        '1'       { return '1h' }
        '1h'      { return '1h' }
        '1hr'     { return '1h' }
        '1hour'   { return '1h' }
        '1時間'   { return '1h' }
        '3'       { return '3h' }
        '3h'      { return '3h' }
        '3hr'     { return '3h' }
        '3hours'  { return '3h' }
        '3時間'   { return '3h' }
        '6'       { return '6h' }
        '6h'      { return '6h' }
        '6hr'     { return '6h' }
        '6hours'  { return '6h' }
        '6時間'   { return '6h' }
        '12'      { return '12h' }
        '12h'     { return '12h' }
        '12hr'    { return '12h' }
        '12hours' { return '12h' }
        '12時間'  { return '12h' }
        default   { return '' }
    }
}
function Get-ChartTimeUnitHours([string]$unit) {
    switch ($unit) {
        '1h'  { return 1 }
        '3h'  { return 3 }
        '6h'  { return 6 }
        '12h' { return 12 }
        default { return 0 }
    }
}
function Get-ChartTimeUnitLabel([string]$unit) {
    switch ($unit) {
        '1h'  { return '1時間単位' }
        '3h'  { return '3時間単位' }
        '6h'  { return '6時間単位' }
        '12h' { return '12時間単位' }
        default { return '自動' }
    }
}
$script:XTicks = 0
function X-Scale([string]$unitOverride = '') {
    $script:XSCL = ''; $script:XMAJ = ''; $script:XFMT = 'hh:mm'; $script:XTicks = 0
    if ($null -eq $script:TMin -or $null -eq $script:TMax) { return }
    $x1 = $script:TMin; $x2 = $script:TMax; $span = $x2 - $x1
    if ($span -le 0) { $span = 1.0 / 1440 }
    $effUnit = $(if ($unitOverride -ne '') { $unitOverride } else { $script:ChartTimeUnitEff })
    $fixedHrs = Get-ChartTimeUnitHours $effUnit
    if ($fixedHrs -gt 0) {
        $u = [double]$fixedHrs / 24.0
    } else {
        $units = @((1 / 1440), (2 / 1440), (5 / 1440), (10 / 1440), (15 / 1440), (30 / 1440), (1 / 24), (2 / 24), (3 / 24), (6 / 24), (12 / 24), 1, 2, 7)
        $u = $units[$units.Count - 1]
        foreach ($cand in $units) { if ($span / $cand -le 12) { $u = $cand; break } }
    }
    $lo = [Math]::Floor($x1 / $u + 1e-9) * $u
    $hi = [Math]::Ceiling($x2 / $u - 1e-9) * $u; if ($hi -le $lo) { $hi = $lo + $u }
    $script:XSCL = '<c:max val="' + $hi.ToString('R', $Inv) + '"/><c:min val="' + $lo.ToString('R', $Inv) + '"/>'
    $script:XMAJ = $u.ToString('R', $Inv)
    $script:XTicks = [int][Math]::Max(1, [Math]::Round(($hi - $lo) / $u))
    if ($span -ge 1.5 -or ($fixedHrs -gt 0 -and ($hi - $lo) -ge (1.0 - 1e-9))) { $script:XFMT = 'm/d hh:mm' }
    if ($u -ge 1) { $script:XFMT = 'm/d' }
}
function Chart-Xml($ch, [int]$n) {
    if ($null -ne $ch.PSObject.Properties['Kind'] -and $ch.Kind -eq 'bar') { return Bar-Xml $ch $n }
    $ax1 = 500000 + $n * 10 + 1; $ax2 = $ax1 + 1
    $plot = '<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>'
    $i = 0; foreach ($s in $ch.Series) { $plot += Ser-Sc $i $s; $i++ }
    $plot += '<c:axId val="' + $ax1 + '"/><c:axId val="' + $ax2 + '"/></c:scatterChart>'
    # X (時刻)。1時間単位の横広表示では縦の目盛り線を入れて時刻を追いやすくする
    $xGrid = $(if ($script:ChartTimeUnitEff -eq '1h') { $GRID } else { '' })
    $plot += '<c:valAx><c:axId val="' + $ax1 + '"/><c:scaling><c:orientation val="minMax"/>' + $script:XSCL + '</c:scaling><c:delete val="0"/><c:axPos val="b"/>' + $xGrid
    $plot += '<c:numFmt formatCode="' + (X $script:XFMT) + '" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>' + $AXLN + (Tx-Pr 800 '-2700000')
    $plot += '<c:crossAx val="' + $ax2 + '"/><c:crosses val="min"/><c:crossBetween val="midCat"/>' + $(if ($script:XMAJ -ne '') { '<c:majorUnit val="' + $script:XMAJ + '"/>' } else { '' }) + '</c:valAx>'
    # Y
    $yMaxTxt = Axis-Num $ch.YMax $true
    $yMajTxt = Axis-Num $ch.YMajor $true
    $plot += '<c:valAx><c:axId val="' + $ax2 + '"/><c:scaling><c:orientation val="minMax"/>' + $(if ($yMaxTxt -ne '') { '<c:max val="' + $yMaxTxt + '"/>' } else { '' }) + '<c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>' + $GRID
    if ($ch.YTitle -ne '') { $plot += Ax-Title $ch.YTitle }
    $plot += '<c:numFmt formatCode="' + (X $ch.YFmt) + '" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' + $AXLN + (Tx-Pr 800 '')
    $plot += '<c:crossAx val="' + $ax1 + '"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/>' + $(if ($yMajTxt -ne '') { '<c:majorUnit val="' + $yMajTxt + '"/>' } else { '' }) + '</c:valAx>'
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang val="ja-JP"/><c:roundedCorners val="0"/><c:chart>' + (C-Title $ch.Title 1000) + '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>' + $plot + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/>' + (Tx-Pr 800 '') + '</c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="A6A6A6"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900">' + $FONT + '</a:defRPr></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr></c:chartSpace>'
}
# 系列: 名前・シート・列 ID (X は日時の列)。グループ (データソース別など) の行範囲を使う
function Sr([string]$name, $sh, [string]$id, $grp = $null) {
    if ($null -eq $sh -or $sh.Rows.Count -eq 0 -or -not $sh.C.ContainsKey('t') -or -not $sh.C.ContainsKey($id)) { return $null }
    if ($null -eq $grp) { $r1 = $DATA_ROW; $r2 = $DATA_ROW + $sh.Rows.Count - 1 } else { $r1 = $grp.R1; $r2 = $grp.R2 }
    # 値がひとつも無い列はグラフにしない
    $vals = ColVals $sh $id $grp
    if ($vals.Count -eq 0) { return $null }
    $mx = [double]::MinValue; $sum = 0.0; $int = $true
    foreach ($v in $vals) { if ($v -gt $mx) { $mx = $v }; $sum += $v; if ($int -and [Math]::Abs($v - [Math]::Round($v)) -gt 0.000001) { $int = $false } }
    # M = 最大、A = 平均、I = すべて整数 (Y 軸の目盛りを 1 より細かくしない)
    return [pscustomobject]@{ N = $name; S = $sh.Name; X = [int]$sh.C['t']; Y = [int]$sh.C[$id]; R1 = $r1; R2 = $r2; M = $mx; A = $sum / $vals.Count; I = $int }
}
# 概況の数値の表示 (整数はそのまま、小さい値ほど小数の桁を多く)
function NumTxt($v) {
    if ($null -eq $v) { return '－' }
    $x = [double]$v; $ax = [Math]::Abs($x)
    if ([Math]::Abs($x - [Math]::Round($x)) -lt 0.000001 -or $ax -ge 100) { return $x.ToString('#,0', $Inv) }
    if ($ax -ge 10) { return $x.ToString('#,0.0', $Inv) }
    if ($ax -ge 0.1) { return $x.ToString('#,0.00', $Inv) }
    return $x.ToString('#,0.000', $Inv)
}
$ChartSecs = New-Object System.Collections.Generic.List[object]
function Add-ChartSection([string]$title) { $ChartSecs.Add([pscustomobject]@{ Title = $title; Charts = (New-Object System.Collections.Generic.List[object]) }) }
# desc = グラフの下に載せる概況 (グラフから読み取れる状況)。省略すると系列ごとの最大・平均
function Add-Chart([string]$title, [string]$ytitle, [string]$yfmt, [object[]]$series, $ymax = $null, [string]$desc = '') {
    $ss = @(); foreach ($s in $series) { if ($null -ne $s) { $ss += $s } }
    if ($ss.Count -eq 0) { return }
    $ax = Get-YAxis $ss $yfmt $ymax
    if ($desc -eq '') { $desc = (@($ss | ForEach-Object { $_.N + ' 最大 ' + (NumTxt $_.M) + '・平均 ' + (NumTxt $_.A) }) -join '、') + '。' }
    $ChartSecs[$ChartSecs.Count - 1].Charts.Add([pscustomobject]@{ Title = $title; YTitle = $ytitle; YFmt = $ax.Fmt; Series = $ss; YMax = $ax.Max; YMajor = $ax.Major; Desc = $desc })
}
# Y 軸の目盛り: Excel の自動の目盛りは、値が小さいと 0.02 刻みなどになり、書式の小数の桁が足りないと
# 0.0, 0.0, 0.0, 0.1, 0.1 のように同じ表示が並んで読めない。目盛りの間隔 (1・2・2.5・5 × 10 の n 乗、4～8 目盛り) と
# 上限をここで決め、間隔に合わせた小数の桁数で表示する。すべて整数の系列 (件数・スレッド数) は 1 より細かくしない
# (系列: M = 最大、I = すべて整数。ymax を指定したときは、その上限と yfmt のまま)
function Get-YAxis($ss, [string]$yfmt, $ymax) {
    $dmax = 0.0; $allInt = $true
    foreach ($s in $ss) {
        if ($null -eq $s) { continue }
        $mv = [double]$s.M
        if (-not [double]::IsNaN($mv) -and -not [double]::IsInfinity($mv) -and $mv -gt $dmax) { $dmax = $mv }
        if (-not $s.I) { $allInt = $false }
    }
    if ($null -ne $ymax) {
        $ymv = [double]$ymax
        if ([double]::IsNaN($ymv) -or [double]::IsInfinity($ymv) -or $ymv -le 0.0) { $ymax = $null }
    }
    $ymaj = $null; $dec = 0
    if ($null -eq $ymax) {
        $intAx = ($allInt -and $yfmt -eq '#,##0')
        $minMaj = 0.00001
        if ($dmax -le 0.0) {
            $ymax = 1.0; $ymaj = $(if ($intAx) { 1.0 } else { 0.2 }); $dec = $(if ($intAx) { 0 } else { 1 })
        } else {
            $raw = $dmax / 8.0
            $exp = [int][Math]::Floor([Math]::Log10($raw))
            $mag = [Math]::Pow(10.0, $exp)
            $chosenM = 10.0
            foreach ($m in @(1.0, 2.0, 2.5, 5.0, 10.0)) {
                $c0 = $m * $mag
                # 整数の軸では 2.5 刻み (0.0・2.5・5.0) にしない
                if ($intAx -and [Math]::Abs($c0 - [Math]::Round($c0)) -gt 0.000001) { continue }
                if ($c0 -ge $raw * 0.999999) { $chosenM = $m; break }
            }
            $ymaj = $chosenM * $mag
            if ($intAx -and $ymaj -lt 1.0) { $ymaj = 1.0; $exp = 0; $chosenM = 1.0 }
            # 極小の正の値 (例: 長時間計測で GC 時間率が 0.0004% = 4e-6 等) で目盛りが 0 や NaN に丸まらないよう下限を設ける
            if (-not $intAx -and $ymaj -lt $minMaj) { $ymaj = $minMaj; $exp = -5; $chosenM = 1.0 }
            $dec = -$exp
            if ($chosenM -eq 2.5) { $dec++ }
            elseif ($chosenM -eq 10.0) { $dec-- }
            if ($dec -lt 0) { $dec = 0 }
            if ($dec -gt 6) { $dec = 6 }
            # 0.2 × 7 = 1.4000000000000001 のような誤差を残さない
            $ymaj = [Math]::Round($ymaj, $dec)
            if ($ymaj -le 0.0 -or [double]::IsNaN($ymaj) -or [double]::IsInfinity($ymaj)) { $ymaj = $minMaj; $dec = 5 }
            $steps = [Math]::Ceiling($dmax / $ymaj - 0.000001)
            if ($steps -lt 1.0) { $steps = 1.0 }
            $ymax = [Math]::Round($steps * $ymaj, $dec)
            if ($ymax -le 0.0 -or [double]::IsNaN($ymax) -or [double]::IsInfinity($ymax)) { $ymax = $ymaj }
        }
        $yfmt = '#,##0' + $(if ($dec -gt 0) { '.' + ('0' * $dec) } else { '' })
    }
    return [pscustomobject]@{ Max = $ymax; Major = $ymaj; Fmt = $yfmt; Dec = $dec }
}
# 棒グラフ (集合縦棒 / horizontal=$true で横棒)。系列: N = 名前、Ref = 値の範囲、M = 最大、I = すべて整数 (任意で S = 元のシート名)。
# cat = 項目名の範囲。fmt = 値の書式 (int / dec1 / dec2 / pct)。rot = 項目名の角度 ('' または '-2700000')。labels = 棒の外側に値を表示する
function Add-BarChart([string]$title, [string]$ytitle, [string]$fmt, [object[]]$series, [string]$cat, [string]$desc, [string]$rot, [bool]$labels, [bool]$horizontal = $false) {
    $ss = @($series | Where-Object { $null -ne $_ })
    if ($ss.Count -eq 0) { return }
    # 棒の上に値を表示するときは、最大の棒の上にその分の余白を取る (値がグラフのタイトルに重ならないように)
    $pad = $(if ($horizontal) { 1.18 } else { 1.12 })
    $axs = @($ss | ForEach-Object { [pscustomobject]@{ M = $(if ($labels) { $_.M * $pad } else { $_.M }); I = $_.I } })
    $ax = Get-YAxis $axs $(if ($fmt -eq 'int') { '#,##0' } else { '#,##0.0' }) $null
    $yfmt = $ax.Fmt
    if ($fmt -eq 'pct') {
        # 割合は % で表示する (0.05 刻み → 5%、0.025 刻み → 2.5%、0.00001 刻み → 0.001%)
        $d = [Math]::Max(0, [Math]::Min(4, ([int]$ax.Dec - 2)))
        $yfmt = '0' + $(if ($d -gt 0) { '.' + ('0' * $d) } else { '' }) + '%'
    }
    $lf = switch ($fmt) { 'int' { '#,##0' } 'dec1' { '#,##0.0' } 'pct' { '0.0%' } default { '#,##0.00' } }
    $ChartSecs[$ChartSecs.Count - 1].Charts.Add([pscustomobject]@{ Kind = 'bar'; Horizontal = $horizontal; Title = $title; YTitle = $ytitle; YFmt = $yfmt; Series = $ss; YMax = $ax.Max; YMajor = $ax.Major; Desc = $desc; Cat = $cat; Rot = $rot; Labels = $labels; LFmt = $lf })
}
$BarFills = @('595959', 'BFBFBF', '262626', '8C8C8C')
function Bar-Xml($ch, [int]$n) {
    $isH = ($null -ne $ch.PSObject.Properties['Horizontal'] -and [bool]$ch.Horizontal)
    $ax1 = 500000 + $n * 10 + 1; $ax2 = $ax1 + 1
    $barDir = $(if ($isH) { 'bar' } else { 'col' })
    $plot = '<c:barChart><c:barDir val="' + $barDir + '"/><c:grouping val="clustered"/><c:varyColors val="0"/>'
    $i = 0
    foreach ($s in $ch.Series) {
        $plot += '<c:ser><c:idx val="' + $i + '"/><c:order val="' + $i + '"/><c:tx><c:v>' + (X $s.N) + '</c:v></c:tx>'
        $plot += '<c:spPr><a:solidFill><a:srgbClr val="' + $BarFills[$i % $BarFills.Count] + '"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:ln></c:spPr><c:invertIfNegative val="0"/>'
        # 棒ごとの色 (Pts。タスク間のグラフでサービスごとに色を変える)
        if ($null -ne $s.PSObject.Properties['Pts']) {
            for ($k = 0; $k -lt $s.Pts.Count; $k++) { $plot += '<c:dPt><c:idx val="' + $k + '"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="' + $s.Pts[$k] + '"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:ln></c:spPr></c:dPt>' }
        }
        if ($ch.Labels) {
            $plot += '<c:dLbls><c:numFmt formatCode="' + (X $ch.LFmt) + '" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + (Tx-Pr 700 '') + '<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
        }
        $plot += '<c:cat><c:strRef><c:f>' + (X $ch.Cat) + '</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>' + (X $s.Ref) + '</c:f></c:numRef></c:val></c:ser>'
        $i++
    }
    $gapW = $(if ($isH) { '45' } else { '60' })
    $plot += '<c:gapWidth val="' + $gapW + '"/><c:axId val="' + $ax1 + '"/><c:axId val="' + $ax2 + '"/></c:barChart>'
    # 項目軸 (縦棒 = 下、横棒 = 左・上位を上にするため maxMin。crosses は直交する値軸を横切る位置なので autoZero = 0 起点)
    $catOrient = $(if ($isH) { 'maxMin' } else { 'minMax' })
    $catPos = $(if ($isH) { 'l' } else { 'b' })
    $catTickPos = $(if ($isH) { 'nextTo' } else { 'low' })
    $catSz = $(if ($isH) { 700 } else { 800 })
    $catRot = $(if ($isH) { '' } else { $ch.Rot })
    $plot += '<c:catAx><c:axId val="' + $ax1 + '"/><c:scaling><c:orientation val="' + $catOrient + '"/></c:scaling><c:delete val="0"/><c:axPos val="' + $catPos + '"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="' + $catTickPos + '"/>' + $AXLN + (Tx-Pr $catSz $catRot)
    $plot += '<c:crossAx val="' + $ax2 + '"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
    # 値軸 (縦棒 = 左、横棒 = 下。横棒で項目軸を maxMin にしたときは valAx.crosses="max" で下端に配置)
    $valPos = $(if ($isH) { 'b' } else { 'l' })
    $valCross = $(if ($isH) { 'max' } else { 'autoZero' })
    $yMaxTxt = Axis-Num $ch.YMax $true
    $yMajTxt = Axis-Num $ch.YMajor $true
    $plot += '<c:valAx><c:axId val="' + $ax2 + '"/><c:scaling><c:orientation val="minMax"/>' + $(if ($yMaxTxt -ne '') { '<c:max val="' + $yMaxTxt + '"/>' } else { '' }) + '<c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="' + $valPos + '"/>' + $GRID
    if ($ch.YTitle -ne '') { $plot += Ax-Title $ch.YTitle $isH }
    $plot += '<c:numFmt formatCode="' + (X $ch.YFmt) + '" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' + $AXLN + (Tx-Pr 800 '')
    $plot += '<c:crossAx val="' + $ax1 + '"/><c:crosses val="' + $valCross + '"/><c:crossBetween val="between"/>' + $(if ($yMajTxt -ne '') { '<c:majorUnit val="' + $yMajTxt + '"/>' } else { '' }) + '</c:valAx>'
    $legend = $(if ($ch.Series.Count -gt 1) { '<c:legend><c:legendPos val="b"/><c:overlay val="0"/>' + (Tx-Pr 800 '') + '</c:legend>' } else { '' })
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:date1904 val="0"/><c:lang val="ja-JP"/><c:roundedCorners val="0"/><c:chart>' + (C-Title $ch.Title 1000) + '<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>' + $plot + '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:plotArea>' + $legend + '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="A6A6A6"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900">' + $FONT + '</a:defRPr></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr></c:chartSpace>'
}
# 定数の列 (グラフの基準線) を列 after の右に足す。後ろの列の番号・条件付き書式もずらす
function Add-ConstCol($sh, [string]$id, [string]$after, [string]$cat, [string]$label, [string]$key, [string]$fmt, [double]$w, $value) {
    if ($null -eq $sh -or $sh.C.ContainsKey($id)) { return }
    $pos = $sh.Cols.Count
    if ($sh.C.ContainsKey($after)) { $pos = [int]$sh.C[$after] }
    $sh.Cols.Insert($pos, [pscustomobject]@{ Cat = $cat; Label = $label; Key = $key; Fmt = $fmt; W = $w; Spec = (C $id $cat $label $key $fmt $w 'const') })
    foreach ($k in @($sh.C.Keys)) { if ([int]$sh.C[$k] -gt $pos) { $sh.C[$k] = [int]$sh.C[$k] + 1 } }
    $sh.C[$id] = $pos + 1
    $PerfRpt::InsertColumn($sh.Rows, $pos, $value, -1, $null)
    for ($i = 0; $i -lt $sh.CF.Count; $i++) { $x = $sh.CF[$i]; if ([int]$x[0] -gt $pos) { $sh.CF[$i] = @(([int]$x[0] + 1), $x[1], $x[2], $x[3]) } }
}
# 計算した値の列を列 after の右に足す。byT = 日時 (1 列目の値) → 値 (無い行は空欄)。calc = 計算方法の説明 (項目説明書の「計算方法」)。
# 後ろの列の番号・条件付き書式もずらす (例: ①JVM（CLI）の平均応答時間の推定 = 処理中のリクエスト ÷ 同じ時刻のリクエスト 毎秒)
function Add-ValCol($sh, [string]$id, [string]$after, [string]$cat, [string]$label, [string]$key, [string]$fmt, [double]$w, [hashtable]$byT, [string]$calc) {
    if ($null -eq $sh -or $null -eq $byT -or $byT.Count -eq 0 -or $sh.C.ContainsKey($id) -or -not $sh.C.ContainsKey('t')) { return }
    $ct = [int]$sh.C['t'] - 1
    $pos = $sh.Cols.Count
    if ($sh.C.ContainsKey($after)) { $pos = [int]$sh.C[$after] }
    $sh.Cols.Insert($pos, [pscustomobject]@{ Cat = $cat; Label = $label; Key = $key; Fmt = $fmt; W = $w; Spec = (C $id $cat $label $key $fmt $w 'calc' '' 1.0 $calc) })
    foreach ($k in @($sh.C.Keys)) { if ([int]$sh.C[$k] -gt $pos) { $sh.C[$k] = [int]$sh.C[$k] + 1 } }
    $sh.C[$id] = $pos + 1
    # 各行の日時 (差し込む前の行の ct 列) で byT を引いた値を入れる
    $PerfRpt::InsertColumn($sh.Rows, $pos, $null, $ct, $byT)
    for ($i = 0; $i -lt $sh.CF.Count; $i++) { $x = $sh.CF[$i]; if ([int]$x[0] -gt $pos) { $sh.CF[$i] = @(([int]$x[0] + 1), $x[1], $x[2], $x[3]) } }
}

# グラフ 1 つの高さ (行) と、印刷の 1 ページに入る高さの目安 (シートの pt。横向き A4 で幅を 1 ページに合わせたとき。
# Excel 2021 の Meiryo UI では約 745 pt 入る。余裕を見て 680 pt を超える段の前で改ページする)
$CHART_ROWS = 15
$PAGE_PT = 680
# グラフシートのレイアウト。通常は 2 列並べ (9 列 × 2 = 18 列)。
# 時系列グラフで 1 時間単位 (-ChartTimeUnit 1h) を指定したときは、目盛りと推移を見やすくするため
# 横広の 1 列レイアウトにし、時間軸の目盛り数に応じて横幅 (18～36 列) とズーム・印刷ページ高さを調整する
function Get-ChartSheetLayout([string]$timeUnit, [int]$xTicks, [bool]$isTimeSeries = $true) {
    if ($isTimeSeries -and $timeUnit -eq '1h') {
        $cols = 18; $zoom = 85
        if ($xTicks -gt 48) { $cols = 36; $zoom = 65 }
        elseif ($xTicks -gt 36) { $cols = 30; $zoom = 65 }
        elseif ($xTicks -gt 24) { $cols = 26; $zoom = 75 }
        elseif ($xTicks -gt 18) { $cols = 22; $zoom = 75 }
        $pagePt = [int][Math]::Floor($PAGE_PT * ([double]$cols / 18.0))
        return [pscustomobject]@{
            Wide      = $true
            PerRow    = 1
            ChartCols = $cols
            TotalCols = $cols
            ChartRows = 16
            Zoom      = $zoom
            PagePt    = $pagePt
        }
    }
    return [pscustomobject]@{
        Wide      = $false
        PerRow    = 2
        ChartCols = 9
        TotalCols = 18
        ChartRows = $CHART_ROWS
        Zoom      = 85
        PagePt    = $PAGE_PT
    }
}
# 概況の行の高さ (9 ポイントの文字。列数に応じた幅で折り返しを見積もる)
function Desc-Ht([string]$s, [int]$cols = 9) {
    if ([string]::IsNullOrEmpty($s)) { return 0 }
    $l = 0
    $lineUnits = ($cols * 9.5) * 1.25
    foreach ($part in $s.Split("`n")) { $l += [Math]::Truncate((Units $part) / $lineUnits) + 1 }
    return [Math]::Min(409, $l * 13.5 + 7)
}
function Write-ChartsSheet([System.IO.Compression.ZipArchive]$zip, [int]$sheetIdx, [string]$sheetName, [string]$title, [string]$note, [bool]$isTimeSeries = $true) {
    X-Scale
    $lay = Get-ChartSheetLayout $script:ChartTimeUnitEff $script:XTicks $isTimeSeries
    $perRow = [int]$lay.PerRow
    $chartCols = [int]$lay.ChartCols
    $totalCols = [int]$lay.TotalCols
    $chartRows = [int]$lay.ChartRows
    $pagePt = [int]$lay.PagePt
    $lastCol = $COLN[$totalCols]
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append((Ws-Begin 'FF262626' $true 0 0 $false ([int]$lay.Zoom)))
    [void]$sb.Append('<cols><col min="1" max="' + $totalCols + '" width="9.5" customWidth="1"/></cols><sheetData>')
    [void]$sb.Append((Row 1 (StrC 'A1' $title $S_TITLE) 24))
    $noteWrapW = [double]([Math]::Round(160.0 * ([double]$totalCols / 18.0)))
    $nh = [Math]::Max(15, (WrapHt $note $noteWrapW))
    [void]$sb.Append((Row 2 (StrC 'A2' $note $S_NOTEW) $nh))
    $merges = New-Object System.Collections.Generic.List[string]; $merges.Add('A2:' + $lastCol + '2')
    $anch = New-Object System.Text.StringBuilder; $rels = New-Object System.Text.StringBuilder
    $n = 0; $r = 3; $brk = ''; $nbrk = 0
    $used = 24 + $nh + 15
    foreach ($sec in $ChartSecs) {
        if ($sec.Charts.Count -eq 0) { continue }
        # 区分ごとに改ページ
        if ($n -gt 0) { $brk += '<brk id="' + $r + '" max="16383" man="1"/>'; $nbrk++; $used = 0 }
        $r++
        [void]$sb.Append((Row $r (StrC ('A' + $r) ('■ ' + $sec.Title) $S_HEAD) 21)); $used += 21
        # 通常は 2 つずつ横に並べ (A～I 列・J～R 列)、1時間単位は横広 1 列で配置する。グラフのすぐ下の行に概況を載せる
        for ($k = 0; $k -lt $sec.Charts.Count; $k += $perRow) {
            $pair = @()
            for ($p = 0; $p -lt $perRow -and ($k + $p) -lt $sec.Charts.Count; $p++) { $pair += $sec.Charts[$k + $p] }
            $dh = 0; foreach ($ch in $pair) { $h = Desc-Ht ('概況：' + $ch.Desc) $chartCols; if ($h -gt $dh) { $dh = $h } }
            $top = $r
            $tierH = $chartRows * 15 + $dh + 8
            # 印刷: グラフと概況がページをまたがないよう、入りきらない段の前で改ページする
            if ($k -gt 0 -and $used + $tierH -gt $pagePt) { $brk += '<brk id="' + $top + '" max="16383" man="1"/>'; $nbrk++; $used = 0 }
            $used += $tierH
            $dr = $top + $chartRows + 1
            $cells = ''
            for ($j = 0; $j -lt $pair.Count; $j++) {
                $ch = $pair[$j]; $n++; $col = $j * $chartCols
                $e = $zip.CreateEntry("xl/charts/chart$n.xml", [IO.Compression.CompressionLevel]::Fastest)
                $cw = New-Object IO.StreamWriter($e.Open(), $Utf8)
                try { $cw.Write((Chart-Xml $ch $n)) } finally { $cw.Dispose() }
                [void]$anch.Append('<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>' + $col + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + $top + '</xdr:row><xdr:rowOff>60000</xdr:rowOff></xdr:from><xdr:to><xdr:col>' + ($col + $chartCols) + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + ($top + $chartRows) + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + ($n + 1) + '" name="Chart ' + $n + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId' + $n + '"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
                [void]$rels.Append('<Relationship Id="rId' + $n + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart' + $n + '.xml"/>')
                $cells += StrC ($COLN[$col + 1] + $dr) ('概況：' + $ch.Desc) $S_DESC
                for ($q = $col + 2; $q -le $col + $chartCols; $q++) { $cells += EmptyC ($COLN[$q] + $dr) $S_DESC }
                $merges.Add($COLN[$col + 1] + $dr + ':' + $COLN[$col + $chartCols] + $dr)
            }
            [void]$sb.Append((Row $dr $cells $dh))
            [void]$sb.Append((Row ($dr + 1) '' 8))
            $r = $dr + 1
        }
    }
    if ($n -eq 0) { [void]$sb.Append((Row 4 (StrC 'A4' '（グラフに使える時系列データがありません）' $S_NOTE) 0)); $r = 4 }
    [void]$sb.Append('</sheetData>')
    $extra = ''
    if ($nbrk -gt 0) { $extra = '<rowBreaks count="' + $nbrk + '" manualBreakCount="' + $nbrk + '">' + $brk + '</rowBreaks>' }
    # rowBreaks は pageSetup の後ろに置く必要がある
    $end = Ws-End 'landscape' $true ($n -gt 0) $title (Merges $merges)
    if ($extra -ne '') { $end = $end.Replace('</headerFooter>', '</headerFooter>' + $extra) }
    [void]$sb.Append($end)
    if ($n -gt 0) {
        Add-TextEntry $zip 'xl/drawings/drawing1.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' + $anch.ToString() + '</xdr:wsDr>')
        Add-TextEntry $zip 'xl/drawings/_rels/drawing1.xml.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $rels.ToString() + '</Relationships>')
        Add-TextEntry $zip ('xl/worksheets/_rels/sheet' + $sheetIdx + '.xml.rels') ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>')
    }
    Add-DefName $sheetIdx '_xlnm.Print_Area' ((Quote-Sheet $sheetName) + '!$A$1:$' + $lastCol + '$' + [Math]::Max($r, 4))
    $script:NCH = $n
    return $sb.ToString()
}

function Add-TextEntry([System.IO.Compression.ZipArchive]$zip, [string]$name, [string]$content) {
    $e = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Fastest)
    $w = New-Object IO.StreamWriter($e.Open(), $Utf8)
    try { $w.Write($content) } finally { $w.Dispose() }
}
# ブック (.xlsx) を書き出してグラフの数を返す。シート ($wbBook の Name・Hidden) の中身は $wbWriter
# (引数: zip・シート・シートの番号・パーツ名) が書く。グラフのシートは 1 つまで。一時ファイルに書いてから置き換える。
# ($wbWriter は呼び出し元の変数を使うため、この関数の変数は wb で始めて、呼び出し元の変数と名前が重ならないようにする)
# wbStyles = styles.xml (省略時はレポートのモノトーンのスタイル $StylesXml。項目説明書は $GuideStylesXml)
function Write-Book([string]$wbPath, $wbBook, [scriptblock]$wbWriter, [string]$wbTitle, [string]$wbSubject, [string]$wbStyles = '', $wbDigest = $null) {
    $wbTmp = Join-Path (Split-Path -Parent $wbPath) ('.' + [IO.Path]::GetFileName($wbPath) + '.' + [Guid]::NewGuid().ToString('N') + '.tmp')
    $wbFs = [IO.File]::Open($wbTmp, [IO.FileMode]::CreateNew)
    $wbZip = $null
    $script:NCH = 0
    try {
        try {
            $wbZip = New-Object IO.Compression.ZipArchive($wbFs, [IO.Compression.ZipArchiveMode]::Create)
            for ($wbI = 0; $wbI -lt $wbBook.Count; $wbI++) { [void](& $wbWriter $wbZip $wbBook[$wbI] ($wbI + 1) ('xl/worksheets/sheet' + ($wbI + 1) + '.xml')) }
            $wbN = [int]$script:NCH
            if ($wbStyles -eq '') { $wbStyles = $StylesXml }
            Add-TextEntry $wbZip 'xl/styles.xml' ($wbStyles.Replace("`r`n", "`n").TrimEnd("`n") + "`n")
            $wbSorted = @($DefNames.ToArray())
            [Array]::Sort($wbSorted, [Comparison[object]] { param($p, $q) $c = [string]::CompareOrdinal([string]$p[1], [string]$q[1]); if ($c -ne 0) { return $c }; return ([int]$p[0]).CompareTo([int]$q[0]) })
            $wbX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            $wbX += '<workbookPr/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15600" tabRatio="900" activeTab="0"/></bookViews><sheets>'
            for ($wbI = 0; $wbI -lt $wbBook.Count; $wbI++) { $wbX += '<sheet name="' + (X $wbBook[$wbI].Name) + '" sheetId="' + ($wbI + 1) + '"' + $(if ($wbBook[$wbI].Hidden) { ' state="hidden"' } else { '' }) + ' r:id="rId' + ($wbI + 1) + '"/>' }
            $wbX += '</sheets>'
            if ($wbSorted.Count -gt 0) {
                $wbX += '<definedNames>'
                foreach ($wbD in $wbSorted) {
                    if ($wbD[1] -eq '_xlnm._FilterDatabase') { $wbX += '<definedName name="' + $wbD[1] + '" localSheetId="' + $wbD[0] + '" hidden="1">' + (X $wbD[2]) + '</definedName>' }
                    else { $wbX += '<definedName name="' + $wbD[1] + '" localSheetId="' + $wbD[0] + '">' + (X $wbD[2]) + '</definedName>' }
                }
                $wbX += '</definedNames>'
            }
            $wbX += '<calcPr calcId="191029"/></workbook>'
            Add-TextEntry $wbZip 'xl/workbook.xml' $wbX
            $wbX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            for ($wbI = 0; $wbI -lt $wbBook.Count; $wbI++) { $wbX += '<Relationship Id="rId' + ($wbI + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + ($wbI + 1) + '.xml"/>' }
            $wbX += '<Relationship Id="rId' + ($wbBook.Count + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            if ($null -ne $wbDigest) {
                $wbX += '<Relationship Id="rId' + ($wbBook.Count + 2) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>'
            }
            Add-TextEntry $wbZip 'xl/_rels/workbook.xml.rels' ($wbX + '</Relationships>')
            $wbX = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            $wbX += '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
            $wbX += '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            for ($wbI = 1; $wbI -le $wbBook.Count; $wbI++) { $wbX += '<Override PartName="/xl/worksheets/sheet' + $wbI + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' }
            $wbX += '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            if ($wbN -gt 0) {
                $wbX += '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
                for ($wbI = 1; $wbI -le $wbN; $wbI++) { $wbX += '<Override PartName="/xl/charts/chart' + $wbI + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' }
            }
            if ($null -ne $wbDigest) {
                $wbX += '<Override PartName="/customXml/item1.xml" ContentType="application/xml"/><Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>'
                Add-TaskDigest $wbZip $wbDigest
            }
            $wbX += '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            $wbX += '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'
            Add-TextEntry $wbZip '[Content_Types].xml' $wbX
            Add-TextEntry $wbZip '_rels/.rels' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>')
            $wbW3c = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', $Inv)
            Add-TextEntry $wbZip 'docProps/core.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + (X $wbTitle) + '</dc:title><dc:subject>' + (X $wbSubject) + '</dc:subject><dc:creator>New-PerfMetricsReport.ps1</dc:creator><cp:lastModifiedBy>New-PerfMetricsReport.ps1</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">' + $wbW3c + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + $wbW3c + '</dcterms:modified></cp:coreProperties>')
            Add-TextEntry $wbZip 'docProps/app.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>New-PerfMetricsReport.ps1 ' + $Version + '</Application></Properties>')
        } finally {
            try { if ($null -ne $wbZip) { $wbZip.Dispose() } } finally { $wbFs.Dispose() }
        }
        Move-Item -LiteralPath $wbTmp -Destination $wbPath -Force -ErrorAction Stop
    } finally {
        if ([IO.File]::Exists($wbTmp)) { [IO.File]::Delete($wbTmp) }
    }
    return $wbN
}

#------------------------------------------------------------------------------
# 収集情報 (perf_meta.csv) と、レポートの対象 (コンテナ・サービス)
#------------------------------------------------------------------------------
function Read-MetaTable([IO.Stream]$stream) {
    $sr = New-Object IO.StreamReader($stream, $Utf8, $true)
    try {
        $t = [PerfRpt]::ReadMetadata($sr, 'perf_meta.csv', [string[]]@($MetaCat.Keys))
        $wmsg = [string][PerfRpt]::PendingWarning
        if ($wmsg.Length -gt 0) { Write-Warning $wmsg; [PerfRpt]::PendingWarning = '' }
        return $t
    } finally { $sr.Dispose() }
}
function Get-PerfMeta($t) {
    $meta = [ordered]@{}
    if ($null -eq $t -or -not ($t.I.ContainsKey('category') -and $t.I.ContainsKey('key') -and $t.I.ContainsKey('value'))) { return $meta }
    foreach ($r in $t.Rows) {
        $category = [PerfRpt]::G($t, $r, 'category')
        $key = [PerfRpt]::G($t, $r, 'key')
        if ($category -eq '' -or $key -eq '') { continue }
        $k = $category + '.' + $key
        if ($meta.Contains($k)) { $meta.Remove($k) }
        $meta[$k] = [PerfRpt]::G($t, $r, 'value')
    }
    return $meta
}
function Read-MetaFile([string]$dir) {
    $path = Join-Path $dir 'perf_meta.csv'
    if ([IO.File]::Exists($path)) {
        $fs = [IO.File]::OpenRead($path)
        try { return Read-MetaTable $fs } finally { $fs.Dispose() }
    }
}
function Read-Meta([string]$dir) { return Get-PerfMeta (Read-MetaFile $dir) }
function Get-RecOffsetFromMeta($meta) {
    $uo = $(if ($null -ne $meta -and $meta.Contains('perf.utc_offset')) { [string]$meta['perf.utc_offset'] } else { '' })
    if ($uo -match '^([+-])([0-9]{2})([0-9]{2})$') {
        $sg = $(if ($Matches[1] -eq '-') { -1 } else { 1 })
        return [double]($sg * ([int]$Matches[2] * 3600 + [int]$Matches[3] * 60))
    }
    return 0.0
}
# "2026-11-06 10:15:30" (perf-metrics.sh の timestamp 列の形) → DateTime。読めなければ $null
function ConvertTo-StartTime([string]$s) { return [PerfRpt]::RecordedDateTime($s) }
function Epoch-ToOffsetDateTime([double]$ep, [double]$recOffset) {
    return ([DateTime]::new(1970, 1, 1, 0, 0, 0, [DateTimeKind]::Unspecified)).AddSeconds($ep + $recOffset)
}
function Format-UtcOffsetLabel($meta) {
    $uo = $(if ($null -ne $meta -and $meta.Contains('perf.utc_offset')) { [string]$meta['perf.utc_offset'] } else { '' })
    if ($uo -match '^([+-])([0-9]{2})([0-9]{2})$') { return 'UTC' + $Matches[1] + $Matches[2] + ':' + $Matches[3] }
    if ($uo -ne '') { return 'UTC' + $uo }
    return 'UTC'
}
function Resolve-StartTimeFromCpuRange($tr, $meta) {
    $sortStartEp = $null; $sortEndEp = $null
    if ($null -ne $tr) {
        $sortStartEp = [double]$tr.MinEp; $sortEndEp = [double]$tr.MaxEp
        $tm = ConvertTo-StartTime $tr.FirstTs
        if ($null -ne $tm) {
            return [pscustomobject]@{ Time = $tm; Text = $tr.FirstTs; EndTime = (ConvertTo-StartTime $tr.LastTs); EndText = $tr.LastTs; Src = 'cpu_sched.csv'; SortStartEp = $sortStartEp; SortEndEp = $sortEndEp }
        }
    }
    $v = $(if ($null -ne $meta -and $meta.Contains('perf.start_time')) { [string]$meta['perf.start_time'] } else { '' })
    $tm = ConvertTo-StartTime $v
    if ($null -ne $tm) {
        return [pscustomobject]@{ Time = $tm; Text = $v; EndTime = $null; EndText = ''; Src = 'perf_meta.csv の perf.start_time'; SortStartEp = $sortStartEp; SortEndEp = $sortEndEp }
    }
    if ($null -ne $tr -and $tr.HasEpoch) {
        $off = Get-RecOffsetFromMeta $meta
        $sDt = Epoch-ToOffsetDateTime ([double]$tr.MinEp) $off
        $eDt = Epoch-ToOffsetDateTime ([double]$tr.MaxEp) $off
        $ol = Format-UtcOffsetLabel $meta
        return [pscustomobject]@{
            Time = $sDt; Text = $sDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv)
            EndTime = $eDt; EndText = $eDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv)
            Src = ('cpu_sched.csv (epoch, ' + $ol + ')')
            SortStartEp = $sortStartEp; SortEndEp = $sortEndEp
        }
    }
    return [pscustomobject]@{ Time = $null; Text = ''; EndTime = $null; EndText = ''; Src = ''; SortStartEp = $sortStartEp; SortEndEp = $sortEndEp }
}
# 開始日時・最終日時 = cpu_sched.csv の timestamp (コンテナの時刻のまま)。
# timestamp が無い場合は perf_meta.csv の perf.start_time → cpu_sched.csv の epoch (utc_offset 加算、未指定時は UTC) の順に使う。
function Get-StartTime([string]$dir, $meta) {
    $tr = $null
    $p = Join-Path $dir 'cpu_sched.csv'
    if ([IO.File]::Exists($p)) {
        $fs = [IO.File]::OpenRead($p)
        try { $tr = Get-CsvTimeRangeFromStream $fs (Get-RecOffsetFromMeta $meta) $p } finally { $fs.Dispose() }
    }
    return Resolve-StartTimeFromCpuRange $tr $meta
}
# ログの出力先 /mnt/logs/<front|back>/logs/<サービス>/mid/<LOG_ID>/perf から、コンテナ・サービスの名前を決める
#   front → フロントコンテナ、back → バックコンテナ
#   intra-web / intra-api / inter-api / sf-api → intra-webサービス / intra-apiサービス / inter-apiサービス / sf-apiサービス
# ファイル名: perf_report_<コンテナ>_<サービス>_<1行目の日時 yyyyMMdd_HHmmss>-<最終行の日時 yyyyMMdd_HHmmss>_<LOG_ID>.xlsx
# ECS サービスの名前をそろえる (interapi・sf_api・SF-API → inter-api・sf-api)
function Normalize-Svc([string]$svc) {
    $s = $svc.Trim().ToLowerInvariant().Replace('_', '-')
    $m = [regex]::Match($s, '^(intra|inter|sf)-?(web|api)$')
    if ($m.Success) { $s = $m.Groups[1].Value + '-' + $m.Groups[2].Value }
    return $s
}
function Get-WhoFromData($meta, [string]$dirHint, [string]$fallbackLogId, $st, [string]$label = '') {
    $comp = ''; $svc = ''; $src = ''
    foreach ($p in @([string]$meta['perf.output_dir'], $dirHint)) {
        if ([string]::IsNullOrEmpty($p)) { continue }
        $m = [regex]::Match($p.Replace('\', '/'), '(?i)(?:^|/)([^/]+)/logs/([^/]+)/mid(?:/|$)')
        if ($m.Success) { $comp = $m.Groups[1].Value; $svc = $m.Groups[2].Value; $src = $p; break }
    }
    if ($comp -eq '') { $comp = [string]$meta['container.component_role'] }
    if ($comp -eq '') { $comp = [string]$meta['container.component_name'] }
    if ($svc -eq '') { $svc = [string]$meta['container.service_name'] }
    # Component_name は front / back のほか、pin 方式の設計書の例のように interapi-front・intra-web-back
    # (コンテナ名) の場合もあるため、末尾の front / back で判定する。分からなければ COMPONENT_ROLE を使う
    $c = $comp.Trim().ToLowerInvariant()
    $role = ([string]$meta['container.component_role']).Trim().ToLowerInvariant()
    if ($c -match '(^|[-_.])(front|frontend)$') { $c = 'front' } elseif ($c -match '(^|[-_.])(back|backend)$') { $c = 'back' }
    elseif ($role -eq 'front' -or $role -eq 'back') { $c = $role }
    $cl = $(if ($c -eq 'front') { 'フロントコンテナ' } elseif ($c -eq 'back') { 'バックコンテナ' } elseif ($c -ne '') { $comp.Trim() + 'コンテナ' } else { '' })
    $s = Normalize-Svc $svc
    $sl = $(if ($s -ne '') { $s + 'サービス' } else { '' })
    $metaLid = [string]$meta['container.log_id']
    $lid = $metaLid
    $hasStableId = (-not [string]::IsNullOrWhiteSpace($metaLid) -and $metaLid -notin @('perf', 'current'))
    if (-not $hasStableId) {
        foreach ($p in @([string]$meta['perf.output_dir'], $dirHint)) {
            if ([string]::IsNullOrEmpty($p)) { continue }
            $mm = [regex]::Match($p.Replace('\', '/'), '(?i)(?:^|/)mid/([^/]+)(?:/|$)')
            if ($mm.Success) {
                $seg = $mm.Groups[1].Value
                if ($seg -ne '' -and $seg -notin @('perf', 'current')) {
                    if ($lid -eq '') { $lid = $seg }
                    $hasStableId = $true
                    break
                }
            }
        }
    }
    if ($lid -eq '') { $lid = $fallbackLogId }
    $startTm = $(if ($null -ne $st) { $st.Time } else { $null })
    $endTm = $(if ($null -ne $st -and $st.PSObject.Properties['EndTime']) { $st.EndTime } else { $null })
    $sortStartEp = $(if ($null -ne $st -and $st.PSObject.Properties['SortStartEp']) { $st.SortStartEp } else { $null })
    $sortEndEp = $(if ($null -ne $st -and $st.PSObject.Properties['SortEndEp']) { $st.SortEndEp } else { $null })
    # End (cpu_sched.csv の最後の timestamp) が無いときの最終日時。End と同じコンテナの記録時刻にする
    # (UTC のままにすると、End のあるタスクと比べたときに UTC オフセットの分だけ古い・新しい扱いになる)
    $sortEndLocal = $(if ($null -ne $sortEndEp) { Epoch-ToOffsetDateTime ([double]$sortEndEp) (Get-RecOffsetFromMeta $meta) } else { $null })
    $stamp = ''
    if ($null -ne $startTm -and $null -ne $endTm) {
        $stamp = $startTm.ToString('yyyyMMdd_HHmmss', $Inv) + '-' + $endTm.ToString('yyyyMMdd_HHmmss', $Inv)
    } elseif ($null -ne $startTm) {
        $stamp = $startTm.ToString('yyyyMMdd_HHmmss', $Inv)
    } elseif ($null -ne $endTm) {
        $stamp = $endTm.ToString('yyyyMMdd_HHmmss', $Inv)
    }
    $bad = '[' + [regex]::Escape(-join [IO.Path]::GetInvalidFileNameChars()) + ']'
    $parts = @('perf_report')
    foreach ($x in @($cl, $sl, $stamp, $lid)) { if ($x -ne '') { $parts += [regex]::Replace($x, $bad, '_') } }
    $inpLbl = $(if ($label -ne '') { $label } else { $dirHint })
    $dedupKey = $(if ($hasStableId) { $c + '|' + $s + '|' + $lid } else { 'anon|' + $c + '|' + $s + '|' + $inpLbl })
    return [pscustomobject]@{
        Comp = $c; CompLabel = $cl; Svc = $s; SvcLabel = $sl; LogId = $lid; HasStableId = $hasStableId; From = $src
        Start = $startTm; End = $endTm; SortStartEp = $sortStartEp; SortEndEp = $sortEndEp; SortEndLocal = $sortEndLocal
        StartSrc = $(if ($null -ne $st) { $st.Src } else { '' }); Stamp = $stamp; Input = $inpLbl
        Label = ((@($cl, $sl) | Where-Object { $_ -ne '' }) -join ' / ')
        FileName = ($parts -join '_') + '.xlsx'
        Key = ($c + '|' + $s + '|' + $lid)
        DedupKey = $dedupKey
    }
}
function Get-Who($meta, [string]$dir, [string]$label = '') {
    $fallbackLid = Split-Path -Leaf (Split-Path -Parent $dir)
    $st = Get-StartTime $dir $meta
    return Get-WhoFromData $meta $dir $fallbackLid $st $label
}

#------------------------------------------------------------------------------
# JFR (.jfr) → CSV (-ConvertJfr)。perf/jfr/PerfJfrCsv.java (perf-metrics.sh が書いたもの) を PC の JDK で実行する
#------------------------------------------------------------------------------
function Find-Java() {
    if ($JavaPath -ne '') { if (Test-Path -LiteralPath $JavaPath) { return (Resolve-Path -LiteralPath $JavaPath).ProviderPath }; throw "java が見つかりません: $JavaPath" }
    if ($env:JAVA_HOME) { $j = Join-Path $env:JAVA_HOME 'bin\java.exe'; if (Test-Path -LiteralPath $j) { return $j } }
    $c = Get-Command java -ErrorAction SilentlyContinue
    if ($c) { return $c.Source }
    return $null
}
function Convert-Jfr([string]$dir, [string]$interval) {
    $jd = Join-Path $dir 'jfr'
    $src = Join-Path $jd 'PerfJfrCsv.java'
    if (-not (Test-Path -LiteralPath $src)) { Write-Warning "JFR の変換プログラムがありません: $src"; return $null }
    # 入力に含まれるプログラムを実行するため、perf-metrics.sh 3.0.0 ～ 3.3.1 が書いたものと同じか確かめる
    $hash = (Get-FileHash -LiteralPath $src -Algorithm SHA256).Hash
    if ($JfrJavaSha256 -notcontains $hash) {
        Write-Warning ("$src が $JfrJavaFrom の PerfJfrCsv.java と一致しません (SHA-256 $hash)。安全のため変換しません。コンテナで perf-metrics.sh jfr-csv を実行してください")
        return $null
    }
    $files = @(Get-ChildItem -LiteralPath $jd -Recurse -File -Filter '*.jfr' -ErrorAction SilentlyContinue)
    if ($files.Count -eq 0) { Write-Warning "JFR のファイル (.jfr) がありません: $jd"; return $null }
    $java = Find-Java
    if (-not $java) { Write-Warning 'java (JDK 17 以降) が見つかりません。-JavaPath で java.exe を指定してください'; return $null }
    $out = New-TempDir
    if ($interval -notmatch '^[0-9]+$') { $interval = '10' }
    Write-Info ("JFR を CSV に変換しています ({0} ファイル、{1})..." -f $files.Count, $java)
    $old = $ErrorActionPreference; $ErrorActionPreference = 'Continue'
    try {
        & $java -XX:+UseSerialGC -Xmx1g $src $out $interval $jd 2>&1 | ForEach-Object { Write-Info ('  ' + $_) }
        $rc = $LASTEXITCODE
    } finally { $ErrorActionPreference = $old }
    if ($rc -ne 0) {
        Remove-Item -LiteralPath $out -Recurse -Force -ErrorAction SilentlyContinue
        [void]$TempDirs.Remove($out)
        if ($rc -eq 3) { Write-Warning "JFR の変換を中止しました (終了コード 3: 破損・途中切れの .jfr があります)。既存の jfr_*.csv がある場合はそちらを保持して使います" }
        else { Write-Warning "JFR の変換に失敗しました (終了コード $rc)。既存の jfr_*.csv がある場合はそちらを保持して使います" }
        return $null
    }
    # 旧版 PerfJfrCsv.java (3.0.0～3.3.0 旧版) は破損 .jfr でも終了コード 0 を返すため、jfr_summary.csv の file 状態も検査する
    $sumCsv = Join-Path $out 'jfr_summary.csv'
    if ([IO.File]::Exists($sumCsv)) {
        $st = [PerfRpt]::ReadCsv($sumCsv, 'jfr_summary.csv', [double]::MinValue, [double]::MaxValue, $false)
        [PerfRpt]::PendingWarning = ''
        if ($null -ne $st -and $st.I.ContainsKey('kind') -and $st.I.ContainsKey('detail')) {
            $badFiles = New-Object System.Collections.Generic.List[string]
            foreach ($r in $st.Rows) {
                if ([PerfRpt]::G($st, $r, 'kind') -ne 'file') { continue }
                $det = [string][PerfRpt]::G($st, $r, 'detail')
                if ($det -notmatch '(?i)(?:^|\s)ok\s*$') {
                    $fn = [IO.Path]::GetFileName(([string][PerfRpt]::G($st, $r, 'name')).Replace('\', '/'))
                    $badFiles.Add($fn + ' (' + $det.Trim() + ')')
                }
            }
            if ($badFiles.Count -gt 0) {
                Remove-Item -LiteralPath $out -Recurse -Force -ErrorAction SilentlyContinue
                [void]$TempDirs.Remove($out)
                Write-Warning ('JFR の変換結果に不完全なファイルが含まれていたため破棄しました: ' + ($badFiles.ToArray() -join '、') + '。既存の jfr_*.csv がある場合はそちらを保持して使います')
                return $null
            }
        }
    }
    return $out
}

#------------------------------------------------------------------------------
# 1 つの perf/ ディレクトリからブックを作る
#------------------------------------------------------------------------------
$TsNames = @('cli_datasource', 'cli_undertow', 'cli_session', 'cli_threadpool', 'cli_io_worker', 'cli_transactions', 'cli_jvm',
    'jvm_jstat_gc', 'jvm_jcmd_heap', 'jvm_codecache', 'jvm_nmt', 'jvm_thread_states', 'jfr_gc', 'jfr_stats',
    'os_top_summary', 'os_top_process', 'os_top_threads', 'os_ps', 'os_jboss_threads', 'os_jboss_proc', 'cpu_sched')
$DataFiles = @('perf_meta.csv', 'cpu_env.csv') + @($TsNames | ForEach-Object { $_ + '.csv' })
$AllNames = @('cpu_env', 'jfr_hot_methods', 'jfr_contention', 'jfr_io', 'jfr_vm_operations', 'jfr_env', 'jfr_summary')
$TGL = [ordered]@{ 'all' = '全体'; 'http-task' = 'HTTP 処理'; 'http-io' = 'HTTP I/O'; 'ee-ejb' = 'EE・EJB'; 'jboss' = 'JBoss 内部'; 'gc' = 'GC'; 'jit' = 'JIT'; 'jfr' = 'JFR'; 'vm' = 'JVM 内部'; 'jvm' = 'JVM 内部'; 'other' = 'その他'; 'db-pool-wait' = 'DB 接続待ち' }
function TG([string]$g) { $x = $TGL[$g]; if ($null -eq $x) { return $g }; return $x }
$POOLL = @{ 'ejb3' = 'EJB'; 'ee-executor' = 'EE 管理エグゼキューター'; 'ee-scheduled' = 'EE スケジュール' }
$T1 = 'FF404040'; $T2 = 'FF595959'; $T3 = 'FF7F7F7F'; $T4 = 'FF262626'; $T0 = 'FFA6A6A6'
$MB = 1.0 / 1048576; $KM = 1.0 / 1024

# 連続して基準を満たす観測点を探す。長い欠測の直後の値は、欠測中を含む区間平均になり得る。
function Get-LoadWindow([hashtable]$series, [bool]$http, $interval) {
    if ($series.Count -lt 3) { return $null }
    [double[]]$times = $series.Keys
    [Array]::Sort($times)
    if ($null -eq $interval -or $interval -le 0) {
        $gaps = NewList
        for ($i = 1; $i -lt $times.Length; $i++) { $gaps.Add(($times[$i] - $times[$i - 1]) * 86400.0) }
        $interval = (Cmp-Stat $gaps).Med
    }
    $gapLimit = [Math]::Max(5.0, 2.5 * $interval)
    $peak = ($series.Values | Measure-Object -Maximum).Maximum
    if ($peak -le 0) { return $null }
    $threshold = $(if ($http) { 0.10 * $peak } else { [Math]::Max(0.05, 0.25 * $peak) })
    $band = $(if ($http) { 0.20 } else { 0.25 })
    $busy = NewList
    $first = $null; $last = $null
    foreach ($time in $times) {
        if ($series[$time] -lt $threshold) { continue }
        if ($null -eq $first) { $first = $time }
        $last = $time; $busy.Add($series[$time])
    }
    if ($busy.Count -eq 0) { return $null }
    $median = (Cmp-Stat $busy).Med
    $window = [pscustomobject]@{ From = $first; To = $last; N = $busy.Count; SFrom = $null; STo = $null; SSec = 0.0; SAvg = $null }
    $start = 0; $total = 0.0
    for ($i = 0; $i -lt $times.Length; $i++) {
        $value = $series[$times[$i]]
        $gap = $i -gt 0 -and [Math]::Round(($times[$i] - $times[$i - 1]) * 86400.0, 3) -ge $gapLimit
        if ($gap -or $value -lt $threshold -or [Math]::Abs($value - $median) -gt $median * $band) {
            $start = $i + 1; $total = 0.0; continue
        }
        $total += $value
        $count = $i - $start + 1
        $seconds = [Math]::Round(($times[$i] - $times[$start]) * 86400.0, 3)
        if ($count -ge 3 -and $seconds -gt $window.SSec) {
            $window.SFrom = $times[$start]; $window.STo = $times[$i]; $window.SSec = $seconds; $window.SAvg = $total / $count
        }
    }
    return $window
}

function Build-Report([string]$dir, [string]$outPath, $who) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    Write-Info ('入力: ' + $(if ($who.Input) { $who.Input } else { $dir }))
    $DefNames.Clear(); $ChartSecs.Clear()

    # ---- 収集情報・時刻 ----
    $metaTable = Read-MetaFile $dir
    $meta = Get-PerfMeta $metaTable
    function M([string]$k) { if ($meta.Contains($k)) { return [string]$meta[$k] }; return '' }
    # perf_meta.csv の値を説明の文に入れる (fmt の {0} が値)。値が無いときは fmt ごと省く
    # (perf_meta.csv が無い・古い版のときに「( 秒間隔)」「③ 。」のような欠けた文にしないため)
    function MT([string]$k, [string]$fmt) { $mv = M $k; if ($mv -eq '') { return '' }; return $fmt.Replace('{0}', $mv) }
    # 収集情報シートに載せる「期待されるデータ」= perf_meta.csv の perf・container・ecs などの分類 (category,key,value) の値と、
    # jvm_info.txt。どちらも無いときは、収集情報シートを非表示にして凡例にも載せない (perf_meta.csv は使ったファイルにも数えない)
    $metaOk = $false
    foreach ($k in @($meta.Keys)) { if ($MetaCat.Contains(([string]$k).Split('.')[0]) -and -not [string]::IsNullOrWhiteSpace([string]$meta[$k])) { $metaOk = $true; break } }
    $jvmInfoOk = $false
    $jip0 = Join-Path $dir 'jvm_info.txt'
    if (Test-Path -LiteralPath $jip0) { $jvmInfoOk = ([IO.File]::ReadAllText($jip0, $Utf8).Trim() -ne '') }
    $script:RecOffset = Get-RecOffsetFromMeta $meta
    $PerfRpt::UseRecorded = [bool]$UseRecordedTime; $PerfRpt::RecOffset = [double]$script:RecOffset; $PerfRpt::ResetTz()
    $script:FromEpoch = [double]::MinValue; $script:ToEpoch = [double]::MaxValue
    foreach ($pair in @(@($From, 'FromEpoch', '-From'), @($To, 'ToEpoch', '-To'))) {
        if ($pair[0] -eq '') { continue }
        try {
            $dt = [DateTime]::Parse($pair[0], $Inv)
        } catch {
            throw ("{0} の日時を解釈できません: {1} （例: 2026-10-24 10:00:00）" -f $pair[2], $pair[0])
        }
        if ($UseRecordedTime) {
            $spanDt = $dt - [DateTime]'1970-01-01'
            if (($spanDt.Ticks % [TimeSpan]::TicksPerMillisecond) -eq 0) {
                $ep = ([Math]::Round($spanDt.TotalMilliseconds) - ([double]$script:RecOffset * 1000.0)) / 1000.0
            } else {
                $ep = $spanDt.TotalSeconds - $script:RecOffset
            }
        } else {
            $dto = [DateTimeOffset]::new($dt, [TimeZoneInfo]::Local.GetUtcOffset($dt))
            $spanUtc = $dto.UtcDateTime - [DateTime]'1970-01-01'
            if (($spanUtc.Ticks % [TimeSpan]::TicksPerMillisecond) -eq 0) {
                $ep = [Math]::Round($spanUtc.TotalMilliseconds) / 1000.0
            } else {
                $ep = $spanUtc.TotalSeconds
            }
        }
        Set-Variable -Scope Script -Name $pair[1] -Value ([double]$ep)
    }
    if ($From -ne '' -and $To -ne '' -and $script:FromEpoch -gt $script:ToEpoch) {
        throw ("-From ({0}) が -To ({1}) より後になっています。" -f $From, $To)
    }
    $filtered = ($From -ne '' -or $To -ne '')

    # ---- JFR の CSV (無ければ -ConvertJfr で PC の JDK を使って変換) ----
    $jfrDir = $dir; $jfrNote = ''
    if ($ConvertJfr) {
        $cv = Convert-Jfr $dir (M 'perf.jfr_interval')
        if ($cv) { $jfrDir = $cv; $jfrNote = 'JFR の CSV はこの PC で変換しました (-ConvertJfr)' }
    }

    # ---- CSV ----
    $TB = @{}; $AT = @{}
    foreach ($n in $TsNames) {
        $src = $(if ($n.StartsWith('jfr_')) { $jfrDir } else { $dir })
        $t = Read-PerfCsv $src ($n + '.csv')
        if ($null -ne $t -and -not $t.I.ContainsKey('epoch')) {
            $timeKeys = if ($n -eq 'jfr_gc') { 'timestamp/epoch/epoch_ms' } else { 'timestamp/epoch' }
            Write-Warning ("{0}.csv: {1} 列がないためスキップしました" -f $n, $timeKeys)
            continue
        }
        if ($null -ne $t -and $t.Rows.Count -gt 0) { $TB[$n] = $t; Write-Info ("読み込み: {0}.csv ({1:N0} 行)" -f $n, $t.Rows.Count) }
    }
    # perf-metrics.sh 3.1.0 までの cpu_sched.csv は、JBoss の起動直後の区間に合計を空欄にしたまま GC・JIT・アプリを 0 と書いていた。
    # 合計が空の行は内訳も計算できていないため空欄にする (0 を実測として平均・95% 値・グラフに入れない)
    if ($TB.ContainsKey('cpu_sched')) { [void]$PerfRpt::BlankUnlessPresent($TB['cpu_sched'], 'jboss_cpu_cores', [string[]]@('gc_cpu_cores', 'jit_cpu_cores', 'app_cpu_cores')) }
    foreach ($n in $AllNames) {
        $src = $(if ($n.StartsWith('jfr_')) { $jfrDir } else { $dir })
        $t = Read-PerfTable (Join-Path $src ($n + '.csv')) $n ([double]::MinValue) ([double]::MaxValue) ($n -eq 'cpu_env')
        if ($null -ne $t -and $t.Rows.Count -gt 0) { $AT[$n] = $t; Write-Info ("読み込み: {0}.csv ({1:N0} 行)" -f $n, $t.Rows.Count) }
    }
    $logLines = @()
    $lp = Join-Path $dir 'collector.log'
    if (Test-Path -LiteralPath $lp) { $logLines = [IO.File]::ReadAllLines($lp, $Utf8) }
    if ($TB.Count -eq 0) { Write-Warning "この期間のデータがありません: $dir"; return }
    Update-TaskSubProgress 0.25 ("CSV 読み込み完了 ({0} ファイル)・集計分析中" -f ($TB.Count + $AT.Count)) $true
    $hasJfrFiles = (Test-Path -LiteralPath (Join-Path $dir 'jfr')) -and (@(Get-ChildItem -LiteralPath (Join-Path $dir 'jfr') -Recurse -File -Filter '*.jfr' -ErrorAction SilentlyContinue).Count -gt 0)

    # 全体の時間範囲 (グラフの時間軸。行が時刻順でない場合も考慮し全行の最小・最大を取る)
    $script:TMin = $null; $script:TMax = $null
    $minEpAll = $null; $maxEpAll = $null
    foreach ($t in $TB.Values) {
        # (行ごとの比較は C# で行う。行数の多いファイルで PowerShell のループは遅い)
        $epRange = $PerfRpt::EpochRange($t)
        if ($null -eq $epRange) { continue }
        $firstEp = $epRange[0]; $lastEp = $epRange[1]
        if ($null -eq $minEpAll -or $firstEp -lt $minEpAll) { $minEpAll = $firstEp }
        if ($null -eq $maxEpAll -or $lastEp -gt $maxEpAll) { $maxEpAll = $lastEp }
    }
    # Excel の日付値の差では 600 秒が 599.999999 秒になり得る。経過秒は時差の影響も受けない epoch から求める。
    $durSec = $null
    if ($null -ne $minEpAll) {
        $script:TMin = $PerfRpt::XT($minEpAll); $script:TMax = $PerfRpt::XT($maxEpAll)
        $durSec = $maxEpAll - $minEpAll
    }

    # ---- ④ CPU 環境 (cpu_env.csv。JBoss が再起動していれば最後の JVM) ----
    $CE = [ordered]@{}; $CEN = @{}
    $envTable = $AT['cpu_env']
    $envKeys = $null -ne $envTable -and $envTable.I.ContainsKey('category') -and $envTable.I.ContainsKey('key') -and $envTable.I.ContainsKey('value')
    if ($envKeys) {
        $t = $envTable; $lastPid = $PerfRpt::G($t, $t.Rows[$t.Rows.Count - 1], 'pid')
        foreach ($r in $t.Rows) {
            if ($PerfRpt::G($t, $r, 'pid') -ne $lastPid) { continue }
            $cat = $PerfRpt::G($t, $r, 'category'); $key = $PerfRpt::G($t, $r, 'key')
            if ($cat -eq '' -or $key -eq '') { continue }
            $k = $cat + '.' + $key
            $CE[$k] = $PerfRpt::G($t, $r, 'value'); $CEN[$k] = $PerfRpt::G($t, $r, 'note')
        }
    }
    function CE([string]$k) { if ($CE.Contains($k)) { return [string]$CE[$k] }; return '' }
    $share = $PerfRpt::D((CE 'judgement.share_vcpu')); $jvmCpus = $PerfRpt::D((CE 'judgement.jvm_cpus'))
    # 旧版が小数第 2 位に丸めた取り分を、同じ JVM の元データから復元する。
    $shareSource = (CE 'judgement.share_source').Trim()
    $units = $PerfRpt::D((CE 'ecs.container_cpu_units'))
    $taskVcpu = $PerfRpt::D((CE 'ecs.task_cpu_vcpu'))
    $jvmCount = $PerfRpt::D((CE 'ecs.jvm_containers'))
    $exactShare = $null
    if ($shareSource -in @('', 'container') -and $units -ge 64) {
        $exactShare = $units / 1024.0
    } elseif ($shareSource -in @('', 'task-split') -and $taskVcpu -gt 0 -and $jvmCount -gt 0) {
        $exactShare = $taskVcpu / $jvmCount
    }
    if ($null -ne $share -and $null -ne $exactShare -and [Math]::Abs($share - $exactShare) -le 0.005000001) {
        $share = $exactShare
    }
    # 最大ヒープ (MB) と GC の種類。G1 は Old 領域の容量 (OC) が使用量に合わせて伸び縮みするため、
    # Old の逼迫は OU÷OC ではなく「OU ÷ 最大ヒープ」で見る
    $maxHeapMB = $null
    $x = $PerfRpt::D((CE 'jvm.MaxHeapSize')); if ($null -ne $x -and $x -gt 0) { $maxHeapMB = $x / 1048576 }
    if ($null -eq $maxHeapMB -and $TB.ContainsKey('cli_jvm')) {
        $t = $TB['cli_jvm']
        for ($i = $t.Rows.Count - 1; $i -ge 0; $i--) { $x = $PerfRpt::GD($t, $t.Rows[$i], 'heap_max'); if ($null -ne $x -and $x -gt 0) { $maxHeapMB = $x / 1048576; break } }
    }
    if ($null -eq $maxHeapMB -and $AT.ContainsKey('jfr_env')) {
        $t = $AT['jfr_env']; foreach ($r in $t.Rows) { if ($PerfRpt::G($t, $r, 'category') -eq 'heap' -and $PerfRpt::G($t, $r, 'key') -eq 'maxSize') { $x = $PerfRpt::GD($t, $r, 'value'); if ($null -ne $x -and $x -gt 0) { $maxHeapMB = $x / 1048576 } } }
    }
    $isG1 = ((CE 'jvm.gc') -eq 'G1')
    if (-not $isG1 -and $TB.ContainsKey('jvm_jcmd_heap')) { $t = $TB['jvm_jcmd_heap']; $isG1 = ($PerfRpt::G($t, $t.Rows[0], 'gc') -eq 'G1') }

    $Sheets = New-Object System.Collections.Generic.List[object]
    $SM = @{}
    # 読み込んだ (この期間のデータがある) ファイルだけを返す。凡例のシートの一覧の「元のファイル」に使う
    function UsedOf([string[]]$names) {
        $o = @()
        foreach ($nm in $names) {
            if ($nm -eq '') { continue }
            $b = $nm -replace '\.csv$', ''
            if ($TB.ContainsKey($b) -or $AT.ContainsKey($b)) { $o += ($b + '.csv') }
            elseif ($nm -eq 'perf_meta.csv' -and $metaOk) { $o += $nm }
            elseif ($nm -eq 'collector.log' -and $logLines.Count -gt 0) { $o += $nm }
            elseif ($nm -eq 'jvm_info.txt' -and $jvmInfoOk) { $o += $nm }
        }
        return , $o
    }
    $PutSrc = @{ ds = 'cli_datasource'; web = 'cli_undertow'; ses = 'cli_session'; tp = 'cli_threadpool'; iow = 'cli_io_worker'; tx = 'cli_transactions'; jvm = 'cli_jvm'
        js = 'jvm_jstat_gc'; jh = 'jvm_jcmd_heap'; cc = 'jvm_codecache'; nmt = 'jvm_nmt'; ts = 'jvm_thread_states'; jgc = 'jfr_gc'; jst = 'jfr_stats'
        tops = 'os_top_summary,os_top_process'; topp = 'os_top_process'; topt = 'os_top_threads'; ps = 'os_ps'; jt = 'os_jboss_threads'; fd = 'os_jboss_proc'; cpu = 'cpu_sched,cpu_env'
    }
    function Put([string]$key, $sh) {
        if ($null -eq $sh) { return }
        $sh | Add-Member -NotePropertyName Src -NotePropertyValue (UsedOf ([string]$PutSrc[$key] -split ',')) -Force
        $Sheets.Add($sh); $SM[$key] = $sh
    }

    # ==================== ① jboss-cli ====================
    if ($TB.ContainsKey('cli_datasource')) {
        Write-Info '集計: ① DB 接続プール'
        $dsTable = $TB['cli_datasource']
        $typeIndex = $(if ($dsTable.I.ContainsKey('ds_type')) { [int]$dsTable.I['ds_type'] } else { -1 })
        $separateIndex = $(if ($dsTable.I.ContainsKey('no_tx_separate_pool')) { [int]$dsTable.I['no_tx_separate_pool'] } else { -1 })
        $split = $PerfRpt::HasSeparateXaPool($dsTable.Rows, $typeIndex, $separateIndex, $NoTxSeparatePool)
        $dsNote = $DsWaitNote + ' 平均待ちスレッド数と平均使用接続数は、それぞれ区間の待ち時間・使用時間の合計 ÷ 経過時間です。最大プール未設定時は 20 本、取得タイムアウトの空欄は 30000 ms です。'
        if ($NoTxSeparatePool -ne 'auto') { $dsNote += ' XA のレポート出力条件は no-tx-separate-pool=' + $NoTxSeparatePool + ' です。' }
        $splitSpecs = @()
        if ($split) {
            $dsNote += ' ' + $DsSplitNote
            $poolInputs = 'ds_type,no_tx_separate_pool,max_pool_size,InUseCount,statistics_enabled'
            $splitSpecs = @(
                (C 'spn' 'サブプール考慮' 'プール数（計算用）' 'XA true は 2、それ以外は 1' 'int' 12 'dsPools' $poolInputs 1 $NoTxSeparatePool),
                (C 'spmx' 'サブプール考慮' '最大プール（合計）' 'max-pool-size × プール数' 'int' 14 'dsCap' $poolInputs 1 $NoTxSeparatePool),
                (C 'spav' 'サブプール考慮' '取得可能枠（推定）' '合計上限 − InUseCount（下限 0）' 'int' 15 'dsAvail' $poolInputs 1 $NoTxSeparatePool),
                (C 'spus' 'サブプール考慮' '使用率（合計上限比）' 'InUseCount ÷ 合計上限' 'pct' 15 'dsUse' $poolInputs 1 $NoTxSeparatePool)
            )
        }
        $specs = @(
            (CT), (C 'name' '基本' 'データソース' 'ds_name' 'text' 18 'raw' 'ds_name'), (C 'type' '基本' '種類' 'ds_type' 'textc' 6 'raw' 'ds_type'),
            (C 'in' '接続数（計測時点）' '使用中' 'InUseCount' 'int' 9 'raw' 'InUseCount'),
            (C 'ac' '接続数（計測時点）' 'アクティブ' 'ActiveCount' 'int' 10 'raw' 'ActiveCount'),
            (C 'id' '接続数（計測時点）' 'アイドル' 'IdleCount' 'int' 9 'raw' 'IdleCount'),
            (C 'av' '接続数（計測時点）' '取得可能（CSV）' 'AvailableCount' 'int' 13 'raw' 'AvailableCount'),
            (C 'mx' '設定値と設定値比' '最大プール（設定値）' 'max_pool_size' 'int' 12 'dflt' 'max_pool_size' 1 20),
            (C 'us' '設定値と設定値比' '使用率（設定値比）' 'InUse÷設定値' 'pct' 12 'ratio' 'InUseCount,max_pool_size' 1 20)
        ) + $splitSpecs + @(
            (C 'wd' '待ち（区間）' '待ち発生（件）' 'Δ WaitCount' 'int' 12 'delta' 'WaitCount'),
            (C 'fd' '待ち・失敗（区間）' '取得失敗' 'Δ BlockingFailureCount' 'int' 9 'delta' 'BlockingFailureCount'),
            (C 'bw' '待ち・失敗（区間）' '平均待ちスレッド数' 'Δ TotalBlockingTime÷経過' 'dec2' 11 'rate' 'TotalBlockingTime' 0.001),
            (C 'uc' '待ち・失敗（区間）' '平均使用接続数' 'Δ TotalUsageTime÷経過' 'dec2' 10 'rate' 'TotalUsageTime' 0.001),
            (C 'gt' '待ち・失敗（区間）' '取得時間の合計(ms)' 'Δ TotalGetTime' 'int' 11 'delta' 'TotalGetTime'),
            (C 'wc' '累計' '待ち（累計件数）' 'WaitCount' 'int' 14 'raw' 'WaitCount'),
            (C 'fc' '累計' '取得失敗' 'BlockingFailureCount' 'int' 9 'raw' 'BlockingFailureCount'),
            (C 'mw' '累計' '最大同時待ち' 'MaxWaitCount' 'int' 9 'raw' 'MaxWaitCount'),
            (C 'mu' '累計' '最大使用数' 'MaxUsedCount' 'int' 9 'raw' 'MaxUsedCount'),
            (C 'ag' '時間（ms、累計）' '平均取得' 'AverageGetTime' 'int' 8 'raw' 'AverageGetTime'),
            (C 'mg' '時間（ms、累計）' '最大取得' 'MaxGetTime' 'int' 8 'raw' 'MaxGetTime'),
            (C 'ab' '時間（ms、累計）' '平均待ち' 'AverageBlockingTime' 'int' 8 'raw' 'AverageBlockingTime'),
            (C 'mwt' '時間（ms、累計）' '最大待ち' 'MaxWaitTime' 'int' 8 'raw' 'MaxWaitTime'),
            (C 'au' '時間（ms、累計）' '平均使用' 'AverageUsageTime' 'int' 8 'raw' 'AverageUsageTime'),
            (C 'mut' '時間（ms、累計）' '最大使用' 'MaxUsageTime' 'int' 8 'raw' 'MaxUsageTime'),
            (C 'mc' '時間（ms、累計）' '最大作成' 'MaxCreationTime' 'int' 8 'raw' 'MaxCreationTime'),
            (C 'cr' '物理接続（区間）' '作成' 'Δ CreatedCount' 'int' 7 'delta' 'CreatedCount'),
            (C 'de' '物理接続（区間）' '破棄' 'Δ DestroyedCount' 'int' 7 'delta' 'DestroyedCount'),
            (C 'to' '物理接続（区間）' 'アイドル破棄' 'Δ TimedOut' 'int' 9 'delta' 'TimedOut'),
            (C 'xc' 'XA（区間）' 'コミット' 'Δ XACommitCount' 'int' 8 'delta' 'XACommitCount'),
            (C 'xr' 'XA（区間）' 'ロールバック' 'Δ XARollbackCount' 'int' 9 'delta' 'XARollbackCount'),
            (C 'xp' 'XA（区間）' 'プリペア' 'Δ XAPrepareCount' 'int' 8 'delta' 'XAPrepareCount'),
            (C 'xcm' 'XA（ms、累計）' 'コミット最大' 'XACommitMaxTime' 'int' 12 'raw' 'XACommitMaxTime'),
            (C 'mn' '設定' '最小プール' 'min_pool_size' 'int' 8 'raw' 'min_pool_size'),
            (C 'bt' '設定' '取得タイムアウト(ms)' 'blocking_timeout_ms' 'int' 11 'raw' 'blocking_timeout_ms'),
            (C 'vom' '設定' '貸出時検証' 'validate_on_match' 'textc' 10 'raw' 'validate_on_match'),
            (C 'bgv' '設定' '定期検証' 'background_validation' 'textc' 10 'raw' 'background_validation'),
            (C 'bgm' '設定' '定期検証(ms)' 'background_validation_millis' 'int' 12 'raw' 'background_validation_millis'),
            (C 'idle' '設定' 'アイドル(分)' 'idle_timeout_minutes' 'int' 11 'raw' 'idle_timeout_minutes'),
            (C 'uff' '設定' '即時失敗' 'use_fast_fail' 'textc' 10 'raw' 'use_fast_fail'),
            (C 'nsp' '設定' '非TX別プール' 'no_tx_separate_pool' 'textc' 12 'raw' 'no_tx_separate_pool'),
            (C 'jn' '設定' 'JNDI 名' 'jndi_name' 'text' 30 'raw' 'jndi_name'),
            (C 'se' '設定' '統計' 'statistics_enabled' 'textc' 7 'raw' 'statistics_enabled')
        )
        $sh = Build-Sheet $dsTable '①DB接続プール' 'DB 接続プール（データソース別の時系列）' $dsNote 2 $T1 $specs @('ds_type', 'ds_name')
        $dsMaxCol = $(if ($split) { 'spmx' } else { 'mx' })
        $dsUseCol = $(if ($split) { 'spus' } else { 'us' })
        Add-CF $sh $dsUseCol 'bar' '1' 0; Add-CF $sh $dsUseCol 'ge' '0.8' 1; Add-CF $sh 'wd' 'gt' '0' 1; Add-CF $sh 'fd' 'gt' '0' 0; Add-CF $sh 'bw' 'ge' '1' 1
        Put 'ds' $sh
    }
    if ($TB.ContainsKey('cli_undertow')) {
        Write-Info '集計: ① HTTP'
        $sh = Build-Sheet $TB['cli_undertow'] '①HTTP' 'HTTP リスナー（Undertow、リスナー別の時系列）' ('① jboss-cli の /subsystem=undertow/server=*/http-listener=* など。エラーは Undertow のリスナーが返した HTTP 500 応答の数 (error-count) です (502/503/504 や ALB 等のエラー応答は含まないため、全体のエラーは JMeter やロードバランサーのログでも確認してください)。平均・最大処理時間は、リスナーの record-request-start-time=true のときだけ値が入ります (既定は false のため空欄。応答時間は JMeter の結果で確認してください)。送受信バイト数は Container Insights のネットワーク転送量と重なるため取得していません。') 2 $T1 @(
            (CT), (C 'l' '基本' 'リスナー' 'server / type / listener' 'text' 30 'join' 'server,listener_type,listener'),
            (C 'rq' 'リクエスト（区間）' '件数' 'Δ request-count' 'int' 11 'delta' 'request-count'),
            (C 'rps' 'リクエスト（区間）' '毎秒' 'Δ request-count÷経過' 'dec2' 12 'rate' 'request-count'),
            (C 'er' 'リクエスト（区間）' 'エラー' 'Δ error-count' 'int' 10 'delta' 'error-count'),
            (C 'erp' 'リクエスト（区間）' 'エラー率' 'Δ error÷Δ request' 'pct' 12 'dratio' 'error-count,request-count'),
            (C 'avg' '処理時間（ms）' '平均（区間）' 'Δ processing-time÷Δ request' 'dec2' 14 'dratio' 'processing-time,request-count' 0.000001),
            (C 'max' '処理時間（ms）' '最大（累計）' 'max-processing-time' 'dec1' 12 'scale' 'max-processing-time' 0.000001),
            (C 'tot' '累計' 'リクエスト' 'request-count' 'int' 11 'raw' 'request-count'),
            (C 'etot' '累計' 'エラー' 'error-count' 'int' 9 'raw' 'error-count'),
            (C 'st' '設定' '統計' 'statistics_enabled' 'textc' 7 'raw' 'statistics_enabled'),
            (C 'rr' '設定' '処理時間の記録' 'record_request_start_time' 'textc' 10 'raw' 'record_request_start_time')
        ) @('server', 'listener_type', 'listener')
        Add-CF $sh 'er' 'gt' '0' 0; Add-CF $sh 'erp' 'gt' '0' 1
        Put 'web' $sh
    }
    if ($TB.ContainsKey('cli_session')) {
        Write-Info '集計: ① セッション'
        $sh = Build-Sheet $TB['cli_session'] '①セッション' 'HTTP セッション（デプロイメント別の時系列）' '① jboss-cli の /deployment=*/subsystem=undertow。上限 -1 は無制限です。生存時間は期限切れになったセッションの値です (秒)。セッションはヒープを使うため、作成数が多いときはヒープ使用量と合わせて確認してください。' 2 $T1 @(
            (CT), (C 'dep' '基本' 'デプロイメント' 'deployment' 'text' 22 'raw' 'deployment'), (C 'ctx' '基本' 'コンテキスト' 'context-root' 'text' 14 'raw' 'context-root'),
            (C 'act' 'セッション数' 'アクティブ' 'active-sessions' 'int' 10 'raw' 'active-sessions'),
            (C 'hi' 'セッション数' '最大（累計）' 'highest-session-count' 'int' 10 'raw' 'highest-session-count'),
            (C 'mx' 'セッション数' '上限' 'max-active-sessions' 'int' 8 'raw' 'max-active-sessions'),
            (C 'cr' '区間' '作成' 'Δ sessions-created' 'int' 8 'delta' 'sessions-created'),
            (C 'crs' '区間' '作成 毎秒' 'Δ sessions-created÷経過' 'dec2' 9 'rate' 'sessions-created'),
            (C 'ex' '区間' '期限切れ' 'Δ expired-sessions' 'int' 8 'delta' 'expired-sessions'),
            (C 'rj' '区間' '拒否' 'Δ rejected-sessions' 'int' 7 'delta' 'rejected-sessions'),
            (C 'avg' '生存時間（秒）' '平均' 'session-avg-alive-time' 'int' 8 'raw' 'session-avg-alive-time'),
            (C 'max' '生存時間（秒）' '最大' 'session-max-alive-time' 'int' 8 'raw' 'session-max-alive-time'),
            (C 'ctot' '累計' '作成' 'sessions-created' 'int' 10 'raw' 'sessions-created')
        ) @('deployment')
        Add-CF $sh 'rj' 'gt' '0' 0
        Put 'ses' $sh
    }
    if ($TB.ContainsKey('cli_threadpool')) {
        Write-Info '集計: ① スレッドプール'
        $sh = Build-Sheet $TB['cli_threadpool'] '①スレッドプール' 'EE・EJB のスレッドプール（プール別の時系列）' '① jboss-cli の /subsystem=ejb3/thread-pool=* と /subsystem=ee/managed-executor-service=*・managed-scheduled-executor-service=*。EJB は「最大到達」= largest-thread-count、EE は max-thread-count です。拒否は EJB だけ、ハング (hung-task-threshold 超過) は EE だけの項目です。HTTP の処理スレッドは「①IOワーカー」を見てください。' 2 $T1 @(
            (CT), (C 'ty' '基本' '種類' 'pool_type' 'text' 12 'raw' 'pool_type'), (C 'pl' '基本' 'プール' 'pool' 'text' 16 'raw' 'pool'),
            (C 'ac' 'スレッド' '実行中' 'active' 'int' 8 'raw' 'active'), (C 'cu' 'スレッド' '現在' 'current' 'int' 7 'raw' 'current'),
            (C 'lg' 'スレッド' '最大到達' 'largest' 'int' 8 'raw' 'largest'), (C 'mx' 'スレッド' '上限' 'max' 'int' 7 'raw' 'max'),
            (C 'q' '待ち' 'キュー' 'queue' 'int' 7 'raw' 'queue'), (C 'hg' '待ち' 'ハング' 'hung' 'int' 7 'raw' 'hung'),
            (C 'cp' '区間' '完了' 'Δ completed' 'int' 8 'delta' 'completed'), (C 'rj' '区間' '拒否' 'Δ rejected' 'int' 7 'delta' 'rejected'),
            (C 'tk' '累計' 'タスク' 'tasks' 'int' 9 'raw' 'tasks')
        ) @('pool_type', 'pool')
        Add-CF $sh 'q' 'gt' '0' 1; Add-CF $sh 'rj' 'gt' '0' 0; Add-CF $sh 'hg' 'gt' '0' 1
        Put 'tp' $sh
    }
    if ($TB.ContainsKey('cli_io_worker')) {
        Write-Info '集計: ① IO ワーカー'
        $sh = Build-Sheet $TB['cli_io_worker'] '①IOワーカー' 'IO ワーカー（HTTP の処理スレッド、ワーカー別の時系列）' '① jboss-cli の /subsystem=io/worker=*。タスクスレッド = HTTP リクエストを処理するスレッド (スレッド名 default task-N)。使用中が上限に達するとリクエストはキューで待ちます。I/O スレッド数 (既定 CPU 数 × 2) と上限 (既定 CPU 数 × 16) は、JVM が認識した CPU 数から決まります (④ を参照)。' 2 $T1 @(
            (CT), (C 'wk' '基本' 'ワーカー' 'worker' 'text' 10 'raw' 'worker'),
            (C 'bt' 'タスクスレッド' '使用中' 'busy-task-thread-count' 'int' 8 'raw' 'busy-task-thread-count'),
            (C 'mp' 'タスクスレッド' '上限' 'max-pool-size' 'int' 7 'raw' 'max-pool-size'),
            (C 'tu' 'タスクスレッド' '使用率' '使用中÷上限' 'pct' 8 'ratio' 'busy-task-thread-count,max-pool-size'),
            (C 'cp' 'タスクスレッド' 'コア' 'core-pool-size' 'int' 7 'raw' 'core-pool-size'),
            (C 'q' 'タスクスレッド' 'キュー' 'queue-size' 'int' 7 'raw' 'queue-size'),
            (C 'io' 'I/O スレッド' '数' 'io-thread-count' 'int' 7 'raw' 'io-thread-count'),
            (C 'cc' '接続' '接続数' 'connection-count' 'int' 8 'raw' 'connection-count'),
            (C 'tmx' '設定' 'task-max-threads' 'task-max-threads' 'int' 11 'raw' 'task-max-threads'),
            (C 'tcr' '設定' 'task-core-threads' 'task-core-threads' 'int' 11 'raw' 'task-core-threads'),
            (C 'ios' '設定' 'io-threads' 'io-threads' 'int' 9 'raw' 'io-threads')
        ) @('worker')
        Add-CF $sh 'tu' 'bar' '1' 0; Add-CF $sh 'tu' 'ge' '0.9' 1; Add-CF $sh 'q' 'gt' '0' 1
        Put 'iow' $sh
    }
    if ($TB.ContainsKey('cli_transactions')) {
        Write-Info '集計: ① トランザクション'
        $sh = Build-Sheet $TB['cli_transactions'] '①トランザクション' 'トランザクション（Narayana、時系列）' '① jboss-cli の /subsystem=transactions。「区間」は前回の取得からの増分です。平均コミット時間は統計の有効化以降の平均 (ナノ秒の値をミリ秒に換算) です。タイムアウト・ヒューリスティックは濃淡で表示します。' 1 $T1 @(
            (CT),
            (C 'n' '区間' '開始' 'Δ number-of-transactions' 'int' 8 'delta' 'number-of-transactions'),
            (C 'c' '区間' 'コミット' 'Δ committed' 'int' 8 'delta' 'number-of-committed-transactions'),
            (C 'tps' '区間' 'コミット 毎秒' 'Δ committed÷経過' 'dec2' 9 'rate' 'number-of-committed-transactions'),
            (C 'a' '区間' '中断' 'Δ aborted' 'int' 7 'delta' 'number-of-aborted-transactions'),
            (C 'to' '区間' 'タイムアウト' 'Δ timed-out' 'int' 9 'delta' 'number-of-timed-out-transactions'),
            (C 'ar' '区間' 'ロールバック（アプリ）' 'Δ application-rollbacks' 'int' 11 'delta' 'number-of-application-rollbacks'),
            (C 'rr' '区間' 'ロールバック（リソース）' 'Δ resource-rollbacks' 'int' 11 'delta' 'number-of-resource-rollbacks'),
            (C 'sr' '区間' 'ロールバック（システム）' 'Δ system-rollbacks' 'int' 11 'delta' 'number-of-system-rollbacks'),
            (C 'hs' '区間' 'ヒューリスティック' 'Δ heuristics' 'int' 10 'delta' 'number-of-heuristics'),
            (C 'ns' '区間' 'ネスト' 'Δ nested' 'int' 7 'delta' 'number-of-nested-transactions'),
            (C 'inf' '現在' '実行中' 'number-of-inflight-transactions' 'int' 8 'raw' 'number-of-inflight-transactions'),
            (C 'act' '現在' '平均コミット時間(ms)' 'average-commit-time' 'dec3' 11 'scale' 'average-commit-time' 0.000001),
            (C 'tot' '累計' '開始' 'number-of-transactions' 'int' 11 'raw' 'number-of-transactions'),
            (C 'se' '設定' '統計' 'statistics_enabled' 'textc' 7 'raw' 'statistics_enabled')
        )
        Add-CF $sh 'to' 'gt' '0' 0; Add-CF $sh 'hs' 'gt' '0' 0; Add-CF $sh 'a' 'gt' '0' 1
        Put 'tx' $sh
    }
    if ($TB.ContainsKey('cli_jvm')) {
        Write-Info '集計: ① JVM（jboss-cli）'
        $sh = Build-Sheet $TB['cli_jvm'] '①JVM（CLI）' 'JVM・サーバーの状態（jboss-cli、時系列）' '① jboss-cli で読む platform-mbean (スレッド・クラス・メモリ・NIO バッファ) と、サーバーの状態・処理中のリクエスト数 (request-controller)。OS スレッドは同じ時刻の /proc/<pid>/status の Threads です。応答 0 の行は jboss-cli が応答しなかった回 (高負荷・GC 停止・停止中) で、OS スレッド数だけを記録しています。その次に応答した回の「区間」の値は、前に応答した回からの増分です。' 1 $T1 @(
            (CT),
            (C 'ok' '取得' '応答 (1=成功)' 'cli_ok' 'int' 7 'raw' 'cli_ok'),
            (C 'ms' '取得' '応答時間(ms)' 'cli_ms' 'int' 9 'raw' 'cli_ms'),
            (C 'ss' '状態' 'サーバー' 'server_state' 'textc' 10 'raw' 'server_state'),
            (C 'sus' '状態' '一時停止' 'suspend_state' 'textc' 10 'raw' 'suspend_state'),
            (C 'ar' '状態' '処理中のリクエスト' 'active_requests' 'int' 10 'raw' 'active_requests'),
            (C 'lt' 'スレッド' 'ライブ' 'live_threads' 'int' 7 'raw' 'live_threads'),
            (C 'dt' 'スレッド' 'デーモン' 'daemon_threads' 'int' 7 'raw' 'daemon_threads'),
            (C 'pt' 'スレッド' 'ピーク' 'peak_threads' 'int' 7 'raw' 'peak_threads'),
            (C 'os' 'スレッド' 'OS' 'os_threads' 'int' 7 'raw' 'os_threads'),
            (C 'st' 'スレッド' '開始（区間）' 'Δ started_threads' 'int' 9 'delta' 'started_threads'),
            (C 'cl' 'クラス' 'ロード中' 'loaded_classes' 'int' 9 'raw' 'loaded_classes'),
            (C 'clu' 'クラス' 'アンロード（区間）' 'Δ unloaded_classes' 'int' 10 'delta' 'unloaded_classes'),
            (C 'hu' 'ヒープ（MB）' '使用' 'heap_used' 'dec1' 8 'scale' 'heap_used' $MB),
            (C 'hc' 'ヒープ（MB）' '確保' 'heap_committed' 'dec1' 8 'scale' 'heap_committed' $MB),
            (C 'hm' 'ヒープ（MB）' '上限' 'heap_max' 'dec1' 8 'scale' 'heap_max' $MB),
            (C 'hp' 'ヒープ（MB）' '使用率' 'heap_used÷heap_max' 'pct' 8 'ratio' 'heap_used,heap_max'),
            (C 'nu' '非ヒープ（MB）' '使用' 'nonheap_used' 'dec1' 8 'scale' 'nonheap_used' $MB),
            (C 'nc' '非ヒープ（MB）' '確保' 'nonheap_committed' 'dec1' 8 'scale' 'nonheap_committed' $MB),
            (C 'dbc' 'NIO バッファ' 'ダイレクト 個数' 'direct_count' 'int' 9 'raw' 'direct_count'),
            (C 'dbu' 'NIO バッファ' 'ダイレクト(MB)' 'direct_used' 'dec2' 10 'scale' 'direct_used' $MB),
            (C 'mbc' 'NIO バッファ' 'マップド 個数' 'mapped_count' 'int' 9 'raw' 'mapped_count'),
            (C 'mbu' 'NIO バッファ' 'マップド(MB)' 'mapped_used' 'dec2' 10 'scale' 'mapped_used' $MB),
            (C 'ap' 'CPU' 'CPU 数（JVM）' 'available_processors' 'int' 8 'raw' 'available_processors'),
            (C 'la' 'CPU' 'ロードアベレージ' 'system_load_average' 'dec2' 9 'raw' 'system_load_average')
        )
        Add-CF $sh 'ok' 'eq' '0' 0; Add-CF $sh 'ms' 'ge' '5000' 1; Add-CF $sh 'hp' 'bar' '1' 0; Add-CF $sh 'hp' 'ge' '0.85' 1
        Put 'jvm' $sh
    }

    # ==================== ② jstat / jcmd / JFR ====================
    if ($TB.ContainsKey('jvm_jstat_gc')) {
        Write-Info '集計: ② ヒープ・GC（jstat）'
        $sh = Build-Sheet $TB['jvm_jstat_gc'] '②ヒープ・GC（jstat）' 'ヒープ・GC・セーフポイント・JIT（jstat、時系列）' ('② jstat' + (MT 'jvm.jstat_option' ' ({0})') + '。容量・使用量は MB、GC の「区間」は前回の行からの増分、GC 時間率 = 区間の GC 時間 ÷ 経過時間 (アプリが止まっていた割合の目安。経過時間は JVM の稼働秒の差) です。Concurrent は G1 の並行マーキングの中でアプリを止める停止 (Remark・Cleanup。1 回の並行マーキングで 2 回) の回数・時間で、並行して動く時間は含みません。セーフポイント停止は GC 以外 (コードの最適化の取り消し・スレッドダンプなど) の停止も含みます。Full GC・Old 使用率 85% 以上・GC 時間率 5% 以上は濃淡で表示します。') 1 $T2 @(
            (CT), (C 'up' '基本' 'JVM 稼働(秒)' 'uptime_s' 'dec1' 10 'raw' 'uptime_s'),
            (C 'hu' 'ヒープ（MB）' '使用（合計）' 'EU+S0U+S1U+OU' 'dec1' 10 'sum' 'EU,S0U,S1U,OU' $KM),
            (C 'hc' 'ヒープ（MB）' '容量（合計）' 'EC+S0C+S1C+OC' 'dec1' 10 'sum' 'EC,S0C,S1C,OC' $KM),
            (C 'eu' 'ヒープ（MB）' 'Eden 使用' 'EU' 'dec1' 9 'scale' 'EU' $KM),
            (C 'ec' 'ヒープ（MB）' 'Eden 容量' 'EC' 'dec1' 9 'scale' 'EC' $KM),
            (C 'su' 'ヒープ（MB）' 'Survivor 使用' 'S0U+S1U' 'dec1' 9 'sum' 'S0U,S1U' $KM),
            (C 'sc' 'ヒープ（MB）' 'Survivor 容量' 'S0C+S1C' 'dec1' 9 'sum' 'S0C,S1C' $KM),
            (C 'ou' 'ヒープ（MB）' 'Old 使用' 'OU' 'dec1' 9 'scale' 'OU' $KM),
            (C 'oc' 'ヒープ（MB）' 'Old 容量' 'OC' 'dec1' 9 'scale' 'OC' $KM),
            (C 'op' 'ヒープ（MB）' 'Old 使用率' 'OU÷OC' 'pct' 9 'ratio' 'OU,OC'),
            $(if ($null -ne $maxHeapMB) { (C 'opm' 'ヒープ（MB）' 'Old ÷ 最大ヒープ' ('OU÷' + ([double]$maxHeapMB).ToString('#,0', $Inv) + 'MB') 'pct' 10 'ratio' 'OU' 1 ($maxHeapMB * 1024)) }),
            (C 'mu' 'メタスペース（MB）' '使用' 'MU' 'dec1' 8 'scale' 'MU' $KM),
            (C 'mc' 'メタスペース（MB）' '容量' 'MC' 'dec1' 8 'scale' 'MC' $KM),
            (C 'cu' 'メタスペース（MB）' 'CCS 使用' 'CCSU' 'dec1' 8 'scale' 'CCSU' $KM),
            (C 'yn' 'GC（区間）' 'Young 回数' 'Δ YGC' 'int' 8 'delta' 'YGC'),
            (C 'yt' 'GC（区間）' 'Young 時間 ms' 'Δ YGCT' 'dec1' 9 'delta' 'YGCT' 1000),
            (C 'ya' 'GC（区間）' 'Young 平均停止 ms' 'Δ YGCT÷Δ YGC' 'dec1' 10 'dratio' 'YGCT,YGC' 1000),
            (C 'fn' 'GC（区間）' 'Full 回数' 'Δ FGC' 'int' 8 'delta' 'FGC'),
            (C 'ft' 'GC（区間）' 'Full 時間 ms' 'Δ FGCT' 'dec1' 9 'delta' 'FGCT' 1000),
            (C 'cn' 'GC（区間）' 'Concurrent 回数' 'Δ CGC' 'int' 10 'delta' 'CGC'),
            (C 'ct' 'GC（区間）' 'Concurrent 時間 ms' 'Δ CGCT' 'dec1' 10 'delta' 'CGCT' 1000),
            (C 'gt' 'GC（区間）' 'GC 時間 ms' 'Δ GCT' 'dec1' 9 'delta' 'GCT' 1000),
            (C 'gr' 'GC（区間）' 'GC 時間率' 'Δ GCT÷Δ uptime_s' 'pct' 9 'rate' 'GCT,uptime_s'),
            (C 'lc' 'GC（区間）' '最後の GC の原因' 'LGCC' 'text' 22 'raw' 'LGCC'),
            (C 'spn' 'セーフポイント（区間）' '回数' 'Δ SPN' 'int' 7 'delta' 'SPN'),
            (C 'spt' 'セーフポイント（区間）' '停止 ms' 'Δ SPT' 'dec1' 9 'delta' 'SPT' 1000),
            (C 'sps' 'セーフポイント（区間）' '同期待ち ms' 'Δ SPS' 'dec1' 9 'delta' 'SPS' 1000),
            (C 'spr' 'セーフポイント（区間）' '停止率' 'Δ SPT÷Δ uptime_s' 'pct' 8 'rate' 'SPT,uptime_s'),
            (C 'cmp' 'JIT（区間）' 'コンパイル数' 'Δ CMP' 'int' 9 'delta' 'CMP'),
            (C 'cmt' 'JIT（区間）' 'コンパイル時間 ms' 'Δ CMPT' 'dec1' 10 'delta' 'CMPT' 1000),
            (C 'thr' 'スレッド・クラス' 'ライブスレッド' 'THR' 'int' 9 'raw' 'THR'),
            (C 'cls' 'スレッド・クラス' 'ロード済みクラス' 'CLS' 'int' 10 'raw' 'CLS'),
            (C 'ucl' 'スレッド・クラス' 'アンロード（区間）' 'Δ UCLS' 'int' 10 'delta' 'UCLS'),
            (C 'yc' 'GC（累計）' 'YGC' 'YGC' 'int' 7 'raw' 'YGC'),
            (C 'fc' 'GC（累計）' 'FGC' 'FGC' 'int' 7 'raw' 'FGC'),
            (C 'cc' 'GC（累計）' 'CGC' 'CGC' 'int' 7 'raw' 'CGC'),
            (C 'gc' 'GC（累計）' 'GCT 秒' 'GCT' 'dec3' 8 'raw' 'GCT')
        )
        Add-CF $sh 'op' 'bar' '1' 0; Add-CF $sh 'opm' 'bar' '1' 0; Add-CF $sh 'opm' 'ge' '0.85' 1; Add-CF $sh 'fn' 'gt' '0' 0; Add-CF $sh 'gr' 'ge' '0.05' 1; Add-CF $sh 'spr' 'ge' '0.05' 1
        if (-not $isG1) { Add-CF $sh 'op' 'ge' '0.85' 1 }
        Put 'js' $sh
    }
    if ($TB.ContainsKey('jvm_jcmd_heap')) {
        Write-Info '集計: ② ヒープ（jcmd）'
        $sh = Build-Sheet $TB['jvm_jcmd_heap'] '②ヒープ（jcmd）' 'ヒープ・メタスペースの詳細（jcmd GC.heap_info、時系列）' ('② jcmd <pid> GC.heap_info' + (MT 'perf.jcmd_interval' ' ({0} 秒間隔)') + '。G1 はリージョン (区画) 単位で管理し、Young・Survivor に使っているリージョン数が分かります。クラス空間 (Compressed Class Space) はメタスペースの一部です。使っている GC に無い項目・この収集データに値の無い項目の列は省いています (JDK 21 の G1 の予約は、perf-metrics.sh 3.2.0 からヒープの範囲のアドレスで求めます)。') 1 $T2 @(
            (CT), (C 'gc' '基本' 'GC' 'gc' 'textc' 8 'raw' 'gc'),
            (C 'ht' 'ヒープ（MB）' '確保' 'heap_total_kb' 'dec1' 9 'scale' 'heap_total_kb' $KM),
            (C 'hu' 'ヒープ（MB）' '使用' 'heap_used_kb' 'dec1' 9 'scale' 'heap_used_kb' $KM),
            (C 'hcm' 'ヒープ（MB）' 'コミット' 'heap_committed_kb' 'dec1' 9 'scale' 'heap_committed_kb' $KM),
            (C 'hr' 'ヒープ（MB）' '予約' 'heap_reserved_kb' 'dec1' 9 'scale' 'heap_reserved_kb' $KM),
            (C 'rs' 'G1 リージョン' 'サイズ(KB)' 'region_size_kb' 'int' 9 'raw' 'region_size_kb'),
            (C 'yr' 'G1 リージョン' 'Young 数' 'young_regions' 'int' 8 'raw' 'young_regions'),
            (C 'yk' 'G1 リージョン' 'Young(MB)' 'young_kb' 'dec1' 9 'scale' 'young_kb' $KM),
            (C 'sr' 'G1 リージョン' 'Survivor 数' 'survivor_regions' 'int' 9 'raw' 'survivor_regions'),
            (C 'sk' 'G1 リージョン' 'Survivor(MB)' 'survivor_kb' 'dec1' 10 'scale' 'survivor_kb' $KM),
            (C 'ygt' '世代（MB）' 'Young 確保' 'young_gen_total_kb' 'dec1' 9 'scale' 'young_gen_total_kb' $KM),
            (C 'ygu' '世代（MB）' 'Young 使用' 'young_gen_used_kb' 'dec1' 9 'scale' 'young_gen_used_kb' $KM),
            (C 'ogt' '世代（MB）' 'Old 確保' 'old_gen_total_kb' 'dec1' 9 'scale' 'old_gen_total_kb' $KM),
            (C 'ogu' '世代（MB）' 'Old 使用' 'old_gen_used_kb' 'dec1' 9 'scale' 'old_gen_used_kb' $KM),
            (C 'mu' 'メタスペース（MB）' '使用' 'metaspace_used_kb' 'dec1' 8 'scale' 'metaspace_used_kb' $KM),
            (C 'mc' 'メタスペース（MB）' 'コミット' 'metaspace_committed_kb' 'dec1' 9 'scale' 'metaspace_committed_kb' $KM),
            (C 'mr' 'メタスペース（MB）' '予約' 'metaspace_reserved_kb' 'dec1' 9 'scale' 'metaspace_reserved_kb' $KM),
            (C 'cu' 'クラス空間（MB）' '使用' 'class_used_kb' 'dec1' 8 'scale' 'class_used_kb' $KM),
            (C 'cc' 'クラス空間（MB）' 'コミット' 'class_committed_kb' 'dec1' 9 'scale' 'class_committed_kb' $KM),
            (C 'cr' 'クラス空間（MB）' '予約' 'class_reserved_kb' 'dec1' 9 'scale' 'class_reserved_kb' $KM),
            (C 'jm' '取得' 'jcmd 応答(ms)' 'jcmd_ms' 'int' 9 'raw' 'jcmd_ms')
        )
        Drop-EmptyCols $sh @('t')
        Put 'jh' $sh
    }
    if ($TB.ContainsKey('jvm_codecache')) {
        Write-Info '集計: ② コードキャッシュ'
        $sh = Build-Sheet $TB['jvm_codecache'] '②コードキャッシュ' 'コードキャッシュ（JIT でコンパイルしたコードの置き場、セグメント別の時系列）' '② jcmd <pid> Compiler.codecache。満杯になると JIT コンパイルが止まり、処理が遅くなります (満杯の回数 > 0 は要対応)。profiled = 途中段階のコード、non-profiled = 最適化済みのコード、non-nmethods = JVM 内部のコードです。' 2 $T2 @(
            (CT), (C 'sg' '基本' 'セグメント' 'segment' 'text' 22 'raw' 'segment'),
            (C 'sz' '容量（MB）' 'サイズ' 'size_kb' 'dec1' 8 'scale' 'size_kb' $KM),
            (C 'us' '容量（MB）' '使用' 'used_kb' 'dec1' 8 'scale' 'used_kb' $KM),
            (C 'mu' '容量（MB）' '最大使用' 'max_used_kb' 'dec1' 8 'scale' 'max_used_kb' $KM),
            (C 'fr' '容量（MB）' '空き' 'free_kb' 'dec1' 8 'scale' 'free_kb' $KM),
            (C 'ur' '容量（MB）' '使用率' '使用÷サイズ' 'pct' 8 'ratio' 'used_kb,size_kb'),
            (C 'nm' 'コンパイル済み' 'nmethod 数' 'nmethods' 'int' 9 'raw' 'nmethods'),
            (C 'fc' 'コンパイル済み' '満杯の回数' 'full_count' 'int' 9 'raw' 'full_count')
        ) @('segment')
        Add-CF $sh 'ur' 'bar' '1' 0; Add-CF $sh 'ur' 'ge' '0.9' 1; Add-CF $sh 'fc' 'gt' '0' 0
        Put 'cc' $sh
    }
    $nmtOrder = @()
    if ($TB.ContainsKey('jvm_nmt')) {
        Write-Info '集計: ② ネイティブメモリ（NMT）'
        $t = $TB['jvm_nmt']
        # 最後の時刻のコミット量が大きい順に並べる
        if ($t.I.ContainsKey('category') -and $t.I.ContainsKey('committed_kb')) {
            $ei = [int]$t.I['epoch']
            $lastE = $t.Rows[$t.Rows.Count - 1][$ei]; $lastV = @{}
            foreach ($r in $t.Rows) {
                if ($r[$ei] -ne $lastE) { continue }
                $category = $PerfRpt::G($t, $r, 'category')
                if ($category -ne '') { $lastV[$category] = $PerfRpt::GD($t, $r, 'committed_kb') }
            }
            $nmtOrder = @($lastV.Keys | Where-Object { $_ -ne 'Total' } | Sort-Object -Property @{ Expression = { $lastV[$_] }; Descending = $true }, { $_ })
        }
        $pv = Pivot-Table $t 'category' @('reserved_kb', 'committed_kb') (@('Total') + $nmtOrder)
        $specs = @((CT), (C 'tr' '合計（MB）' '予約' 'Total reserved' 'dec1' 9 'scale' 'Total.reserved_kb' $KM), (C 'tc' '合計（MB）' 'コミット' 'Total committed' 'dec1' 9 'scale' 'Total.committed_kb' $KM))
        foreach ($cat in $nmtOrder) { $specs += C ('nmt:' + $cat) 'コミット（MB、大きい順）' $cat $cat 'dec1' ([Math]::Max(8, [Math]::Min(14, (Units $cat) * 0.9))) 'scale' ($cat + '.committed_kb') $KM }
        if ($pv.Groups.Count -eq 0) { $specs = @((CT)) }
        $sh = Build-Sheet $pv.T '②NMT' 'ネイティブメモリ（Native Memory Tracking、分類別の時系列）' '② jcmd <pid> VM.native_memory summary (PERF_NMT=summary のときだけ)。コミット = 実際に確保したメモリ。Java Heap = ヒープ、Class = クラスの情報 (メタスペース)、Thread = スレッドのスタック、Code = JIT のコード、GC = GC の管理領域、Internal・Other = JVM 内部・ダイレクトバッファなど。コンテナのメモリが足りなくなるとき、どこが増えているかを確認します。' 1 $T2 $specs
        $sh | Add-Member -NotePropertyName Order -NotePropertyValue $nmtOrder
        Put 'nmt' $sh
    }
    if ($TB.ContainsKey('jvm_thread_states')) {
        Write-Info '集計: ② スレッド状態（jcmd）'
        # 用途は ③JBossスレッド (/proc) と同じ分類 (perf-metrics.sh の tgroup)。Thread.print で数えるのは Java スレッドだけなので、
        # GC のスレッド (Java の状態が無い) は無く、JVM 内部の Java スレッドは jvm と書かれる。3.1.0 までの収集は JIT・JFR も jvm に含む
        $pv = Pivot-Table $TB['jvm_thread_states'] 'group' @('total', 'runnable', 'blocked', 'waiting', 'timed_waiting', 'busy') @('all', 'http-task', 'http-io', 'ee-ejb', 'jboss', 'jit', 'jfr', 'jvm', 'other', 'db-pool-wait')
        $specs = @((CT),
            (C 'at' '全体' '合計' 'all.total' 'int' 7 'raw' 'all.total'), (C 'ar' '全体' '実行可能' 'all.runnable' 'int' 8 'raw' 'all.runnable'),
            (C 'ab' '全体' 'ブロック' 'all.blocked' 'int' 8 'raw' 'all.blocked'), (C 'aw' '全体' '待機' 'all.waiting' 'int' 7 'raw' 'all.waiting'),
            (C 'atw' '全体' '時間待機' 'all.timed_waiting' 'int' 8 'raw' 'all.timed_waiting'), (C 'abz' '全体' '処理中' 'all.busy' 'int' 7 'raw' 'all.busy'),
            (C 'dbw' 'DB 接続待ち' 'スレッド' 'db-pool-wait.total' 'int' 9 'raw' 'db-pool-wait.total'))
        foreach ($g in @('http-task', 'http-io', 'ee-ejb', 'jboss', 'jit', 'jfr', 'jvm', 'other')) {
            $specs += C ($g + '.t') (TG $g) '合計' ($g + '.total') 'int' 7 'raw' ($g + '.total')
            $specs += C ($g + '.b') (TG $g) '処理中' ($g + '.busy') 'int' 7 'raw' ($g + '.busy')
            if ($g -eq 'http-task' -or $g -eq 'ee-ejb') { $specs += C ($g + '.k') (TG $g) 'ブロック' ($g + '.blocked') 'int' 8 'raw' ($g + '.blocked') }
        }
        if ($pv.Groups.Count -eq 0) { $specs = @((CT)) }
        $tsSplit = $pv.Groups.Contains('jit') -or $pv.Groups.Contains('jfr')
        $sh = Build-Sheet $pv.T '②スレッド状態' 'Java スレッドの状態（jcmd Thread.print、用途別の時系列）' ('② jcmd <pid> Thread.print' + (MT 'perf.jcmd_interval' ' ({0} 秒間隔)') + ' を用途別に数えたもの。処理中 = 仕事を待っていない (アイドルのスレッドプールの待ちを除いた) スレッド、ブロック = ロック (synchronized) の取得待ち、DB 接続待ち = IronJacamar のプールで空き接続を待っているスレッドです。用途はスレッド名で分類しています (HTTP 処理 = default task-N、HTTP I/O = default I/O-N。分類は ③JBossスレッド と同じ)。数えるのは Java スレッドだけで、GC のスレッド・VM Thread は Java の状態を持たないため含みません (CPU は ③JBossスレッド を見てください)。' + $(if (-not $tsSplit -and $pv.Groups.Contains('jvm')) { 'この収集データ (perf-metrics.sh 3.1.0 まで) では、JIT コンパイラーと JFR のスレッドを「JVM 内部」に含めています。' } else { '' })) 1 $T2 $specs
        Add-CF $sh 'ab' 'gt' '0' 1; Add-CF $sh 'dbw' 'gt' '0' 0; Add-CF $sh 'http-task.k' 'gt' '0' 1
        Put 'ts' $sh
    }
    if ($TB.ContainsKey('jfr_gc')) {
        Write-Info '集計: ② GC（JFR）'
        $jgcHasStart = $TB['jfr_gc'].I.ContainsKey('jvm_start_ms')
        $jgcMissingStart = 0
        if ($jgcHasStart) {
            foreach ($r0 in $TB['jfr_gc'].Rows) {
                if ([string]::IsNullOrWhiteSpace([PerfRpt]::G($TB['jfr_gc'], $r0, 'jvm_start_ms'))) { $jgcMissingStart++ }
            }
        }
        $jgcNote = '② JFR (Flight Recorder) の GC イベント 1 件 = 1 行。停止 = アプリのスレッドが止まった時間 (最長 = 1 回の停止の最大)。所要 = GC の開始から終了まで (G1 の並行マーキングなど、アプリと並行して動く時間を含む)。アプリと並行して動く GC (G1Old など) の GC 前・GC 後は開始時・終了時のヒープのため、回収はその間に作られたオブジェクトの分だけ少なく (負の値にも) なります。最長停止 200 ms 以上は濃淡で表示します (G1 の停止目標 MaxGCPauseMillis の既定値 200 ms)。'
        if ($jgcMissingStart -gt 0) { $jgcNote += ' ※jvm_start_ms が空欄の行が ' + $jgcMissingStart + ' 件あります (jdk.JVMInformation 欠如等。割り当て速度の計算では JVM 境界の誤結合を防ぐため除外します)。' }
        $sh = Build-Sheet $TB['jfr_gc'] '②GC（JFR）' 'GC ごとの停止時間とヒープ（JFR jdk.GarbageCollection）' $jgcNote 1 $T2 @(
            $(if ($TB['jfr_gc'].I.ContainsKey('epoch_ms')) { C 't' '基本' '日時' 'epoch_ms' 'dtms' 22 'timems' 'epoch_ms' } else { CT }),
            (C 'id' '基本' 'GC 番号' 'gc_id' 'int' 8 'raw' 'gc_id'),
            (C 'nm' '基本' '種類' 'name' 'text' 13 'raw' 'name'),
            (C 'cs' '基本' '原因' 'cause' 'text' 26 'raw' 'cause'),
            (C 'sp' '停止（ms）' '合計' 'sum_of_pauses_ms' 'dec2' 9 'raw' 'sum_of_pauses_ms'),
            (C 'lp' '停止（ms）' '最長' 'longest_pause_ms' 'dec2' 9 'raw' 'longest_pause_ms'),
            (C 'du' '所要（ms）' '開始〜終了' 'duration_ms' 'dec1' 10 'raw' 'duration_ms'),
            (C 'hb' 'ヒープ（MB）' 'GC 前' 'heap_before_mb' 'dec1' 9 'raw' 'heap_before_mb'),
            (C 'ha' 'ヒープ（MB）' 'GC 後' 'heap_after_mb' 'dec1' 9 'raw' 'heap_after_mb'),
            (C 'hf' 'ヒープ（MB）' '回収' 'GC 前 − GC 後' 'dec1' 9 'diff' 'heap_before_mb,heap_after_mb'),
            (C 'hc' 'ヒープ（MB）' '確保' 'heap_committed_mb' 'dec1' 9 'raw' 'heap_committed_mb'),
            $(if ($null -ne $maxHeapMB) { (C 'mh' 'ヒープ（MB）' '最大' 'MaxHeapSize' 'dec1' 8 'const' '' 1 $maxHeapMB) }),
            $(if ($jgcHasStart) { (C 'jsm' '基本' 'JVM 起動(ms)' 'jvm_start_ms' 'textc' 15 'raw' 'jvm_start_ms') })
        )
        Add-CF $sh 'lp' 'ge' '200' 1
        Put 'jgc' $sh
    }
    if ($TB.ContainsKey('jfr_stats')) {
        Write-Info '集計: ② JVM 統計（JFR）'
        $sh = Build-Sheet $TB['jfr_stats'] '②JVM統計（JFR）' 'JVM の統計（JFR の定期イベント、時系列）' ('② JFR の定期イベント' + $(if ((M 'perf.jfr_interval') -ne '' -or (M 'perf.jfr_note') -ne '') { ' (' + ((@((MT 'perf.jfr_interval' '{0} 秒間隔'), (M 'perf.jfr_note')) | Where-Object { $_ -ne '' }) -join '、') + ')' } else { '' }) + '。CPU は JVM プロセスの user / system (この JVM が見ている CPU 全体を 100%)、例外 = 作られた Throwable の数 (スタックトレースの作成は重い)、コンテキストスイッチ = OS 全体の 1 秒あたりの切り替え回数。CPU 制限の列は JVM がコンテナと判定したとき (cgroup に上限がある) だけ値が入ります。値の無い列は省いています。') 1 $T2 @(
            (CT),
            (C 'ju' 'CPU（%、全 CPU）' 'JVM user' 'jvm_user_pct' 'dec1' 8 'raw' 'jvm_user_pct'),
            (C 'js' 'CPU（%、全 CPU）' 'JVM system' 'jvm_system_pct' 'dec1' 8 'raw' 'jvm_system_pct'),
            (C 'jt' 'CPU（%、全 CPU）' 'JVM 合計' 'user + system' 'dec1' 8 'sum' 'jvm_user_pct,jvm_system_pct'),
            (C 'mt' 'CPU（%、全 CPU）' 'マシン全体' 'machine_total_pct' 'dec1' 9 'raw' 'machine_total_pct'),
            (C 'ta' 'スレッド' 'アクティブ' 'threads_active' 'int' 8 'raw' 'threads_active'),
            (C 'td' 'スレッド' 'デーモン' 'threads_daemon' 'int' 7 'raw' 'threads_daemon'),
            (C 'tp' 'スレッド' 'ピーク' 'threads_peak' 'int' 7 'raw' 'threads_peak'),
            (C 'tst' 'スレッド' '開始（区間）' 'Δ threads_accumulated' 'int' 9 'delta' 'threads_accumulated'),
            (C 'cl' 'クラス' 'ロード中' 'loaded − unloaded' 'int' 9 'diff' 'classes_loaded,classes_unloaded'),
            (C 'cld' 'クラス' 'ロード（区間）' 'Δ classes_loaded' 'int' 9 'delta' 'classes_loaded'),
            (C 'cmp' 'JIT（区間）' 'コンパイル' 'Δ compiles' 'int' 9 'delta' 'compiles'),
            (C 'osr' 'JIT（区間）' 'OSR' 'Δ osr_compiles' 'int' 7 'delta' 'osr_compiles'),
            (C 'bo' 'JIT（区間）' '中止' 'Δ bailouts' 'int' 7 'delta' 'bailouts'),
            (C 'inv' 'JIT（区間）' '無効化' 'Δ invalidated' 'int' 7 'delta' 'invalidated'),
            (C 'ctm' 'JIT（区間）' 'コンパイル時間 ms' 'Δ compile_time_ms' 'dec1' 10 'delta' 'compile_time_ms'),
            (C 'ccf' 'コードキャッシュ' '空き(MB)' 'code_cache_free_mb' 'dec1' 9 'raw' 'code_cache_free_mb'),
            (C 'ccu' 'コードキャッシュ' '満杯の回数' 'code_cache_full_count' 'int' 9 'raw' 'code_cache_full_count'),
            (C 'ex' '例外' '発生（区間）' 'Δ throwables' 'int' 9 'delta' 'throwables'),
            (C 'exs' '例外' '毎秒' 'Δ throwables÷経過' 'dec1' 8 'rate' 'throwables'),
            (C 'cs' 'OS' 'コンテキストスイッチ/秒' 'ctx_switch_per_sec' 'int' 11 'raw' 'ctx_switch_per_sec'),
            (C 'rss' 'メモリ（MB）' 'RSS' 'rss_mb' 'dec1' 8 'raw' 'rss_mb'),
            (C 'rsp' 'メモリ（MB）' 'RSS ピーク' 'rss_peak_mb' 'dec1' 9 'raw' 'rss_peak_mb'),
            (C 'dbc' 'メモリ（MB）' 'ダイレクト 個数' 'direct_buffer_count' 'int' 9 'raw' 'direct_buffer_count'),
            (C 'dbu' 'メモリ（MB）' 'ダイレクト' 'direct_buffer_used_mb' 'dec2' 9 'raw' 'direct_buffer_used_mb'),
            (C 'nr' 'メモリ（MB）' 'NMT 予約' 'nmt_reserved_mb' 'dec1' 9 'raw' 'nmt_reserved_mb'),
            (C 'nc' 'メモリ（MB）' 'NMT コミット' 'nmt_committed_mb' 'dec1' 9 'raw' 'nmt_committed_mb'),
            (C 'ths' 'CPU 制限（区間）' 'スロットリング回数' 'Δ throttled_slices' 'int' 11 'delta' 'throttled_slices'),
            (C 'tms' 'CPU 制限（区間）' 'スロットリング ms' 'Δ throttled_ms' 'dec1' 11 'delta' 'throttled_ms')
        )
        Drop-EmptyCols $sh @('t')
        Add-CF $sh 'ccu' 'gt' '0' 0
        Put 'jst' $sh
    }

    # ==================== ③ top / ps / proc ====================
    if ($TB.ContainsKey('os_top_summary')) {
        Write-Info '集計: ③ top（概要）'
        $roleSum = $null
        # 合算用の内部名と同名の入力列があっても、元の値と計算結果を区別する。
        $prefix = 'cpu.'
        $summaryIndex = $TB['os_top_summary'].I
        while ($summaryIndex.ContainsKey($prefix + 'jboss') -or $summaryIndex.ContainsKey($prefix + 'collect') -or $summaryIndex.ContainsKey($prefix + 'other')) { $prefix = '_' + $prefix }
        $roleCols = @(($prefix + 'jboss'), ($prefix + 'collect'), ($prefix + 'other'))
        if ($TB.ContainsKey('os_top_process')) {
            $roleMap = @{ 'jboss' = $roleCols[0]; 'jboss-cli' = $roleCols[1]; 'jstat' = $roleCols[1]; 'jcmd' = $roleCols[1]; 'perf-metrics' = $roleCols[1] }
            $roleSum = Sum-ByEpoch $TB['os_top_process'] 'role' 'cpu_pct' $roleMap $roleCols
        }
        $t = Join-ByEpoch $TB['os_top_summary'] $roleSum
        $sh = Build-Sheet $t '③top概要' 'top の概要（ロードアベレージ・タスク・CPU の内訳、時系列）' ('③ ' + $(if ((M 'os.top_source') -ne '') { M 'os.top_source' } else { 'top' }) + '。CPU（%、全 CPU）は VM 全体の CPU 時間の内訳 (us = アプリ、sy = カーネル、wa = I/O 待ち、st = steal: ほかの VM に CPU を取られた時間)。プロセス別 CPU は top の %CPU の合計 (1 コア = 100%) で、収集処理 = jboss-cli・jstat・jcmd・perf-metrics (このレポートのための収集の負荷) です。メモリは参考 (Container Insights で確認できます)。') 1 $T3 @(
            (CT),
            (C 'l1' 'ロードアベレージ' '1 分' 'load1' 'dec2' 7 'raw' 'load1'), (C 'l5' 'ロードアベレージ' '5 分' 'load5' 'dec2' 7 'raw' 'load5'), (C 'l15' 'ロードアベレージ' '15 分' 'load15' 'dec2' 7 'raw' 'load15'),
            (C 'tt' 'タスク（プロセス）' '合計' 'tasks_total' 'int' 7 'raw' 'tasks_total'), (C 'tr' 'タスク（プロセス）' '実行中' 'tasks_running' 'int' 7 'raw' 'tasks_running'),
            (C 'ts' 'タスク（プロセス）' 'スリープ' 'tasks_sleeping' 'int' 8 'raw' 'tasks_sleeping'), (C 'tz' 'タスク（プロセス）' 'ゾンビ' 'tasks_zombie' 'int' 7 'raw' 'tasks_zombie'),
            (C 'us' 'CPU（%、全 CPU）' 'us' 'cpu_us' 'dec1' 6 'raw' 'cpu_us'), (C 'sy' 'CPU（%、全 CPU）' 'sy' 'cpu_sy' 'dec1' 6 'raw' 'cpu_sy'),
            (C 'ni' 'CPU（%、全 CPU）' 'ni' 'cpu_ni' 'dec1' 6 'raw' 'cpu_ni'), (C 'id' 'CPU（%、全 CPU）' 'id' 'cpu_id' 'dec1' 6 'raw' 'cpu_id'),
            (C 'wa' 'CPU（%、全 CPU）' 'wa' 'cpu_wa' 'dec1' 6 'raw' 'cpu_wa'), (C 'hi' 'CPU（%、全 CPU）' 'hi' 'cpu_hi' 'dec1' 6 'raw' 'cpu_hi'),
            (C 'si' 'CPU（%、全 CPU）' 'si' 'cpu_si' 'dec1' 6 'raw' 'cpu_si'), (C 'st' 'CPU（%、全 CPU）' 'st' 'cpu_st' 'dec1' 6 'raw' 'cpu_st'),
            (C 'pj' 'プロセス別 CPU（%、1 コア = 100）' 'JBoss' 'cpu_pct (role=jboss)' 'dec1' 8 'raw' $roleCols[0]),
            (C 'pc' 'プロセス別 CPU（%、1 コア = 100）' '収集処理' 'cpu_pct (収集処理)' 'dec1' 9 'raw' $roleCols[1]),
            (C 'po' 'プロセス別 CPU（%、1 コア = 100）' 'その他' 'cpu_pct (その他)' 'dec1' 8 'raw' $roleCols[2]),
            (C 'mt' 'メモリ（MiB、VM 全体・参考）' '合計' 'mem_total_mib' 'dec1' 9 'raw' 'mem_total_mib'), (C 'mu' 'メモリ（MiB、VM 全体・参考）' '使用' 'mem_used_mib' 'dec1' 9 'raw' 'mem_used_mib'),
            (C 'ma' 'メモリ（MiB、VM 全体・参考）' '利用可能' 'mem_avail_mib' 'dec1' 9 'raw' 'mem_avail_mib'), (C 'swu' 'メモリ（MiB、VM 全体・参考）' 'スワップ使用' 'swap_used_mib' 'dec1' 10 'raw' 'swap_used_mib')
        )
        Add-CF $sh 'st' 'ge' '10' 1; Add-CF $sh 'wa' 'ge' '10' 1
        Put 'tops' $sh
    }
    if ($TB.ContainsKey('os_top_process')) {
        Write-Info '集計: ③ top（プロセス）'
        $sh = Build-Sheet $TB['os_top_process'] '③topプロセス' 'top のプロセス一覧（取得ごと）' ('③ ' + $(if ((M 'os.top_source') -ne '') { M 'os.top_source' } else { 'top' }) + '。CPU% は取得間隔の平均 (1 コア = 100%)。役割: jboss = JBoss の JVM、jboss-cli・jstat・jcmd・perf-metrics = 収集処理、standalone.sh = 起動スクリプト、other = その他。オートフィルターで役割・PID を絞り込めます。') 1 $T3 @(
            (CT), (C 'pid' '基本' 'PID' 'pid' 'int' 7 'raw' 'pid'), (C 'rl' '基本' '役割' 'role' 'textc' 12 'raw' 'role'), (C 'us' '基本' 'ユーザー' 'user' 'text' 9 'raw' 'user'),
            (C 'st' '状態' '状態' 'state' 'textc' 5 'raw' 'state'), (C 'pr' '状態' '優先度' 'pr' 'textc' 6 'raw' 'pr'), (C 'ni' '状態' 'nice' 'ni' 'int' 5 'raw' 'ni'),
            (C 'cpu' '使用量' 'CPU%' 'cpu_pct' 'dec1' 7 'raw' 'cpu_pct'), (C 'mem' '使用量' 'メモリ%' 'mem_pct' 'dec1' 7 'raw' 'mem_pct'),
            (C 'res' '使用量' 'RES(MB)' 'res_kb' 'dec1' 8 'scale' 'res_kb' $KM), (C 'shr' '使用量' 'SHR(MB)' 'shr_kb' 'dec1' 8 'scale' 'shr_kb' $KM),
            (C 'virt' '使用量' 'VIRT(MB)' 'virt_kb' 'dec1' 9 'scale' 'virt_kb' $KM), (C 'tm' '使用量' 'CPU 時間' 'time' 'textc' 10 'raw' 'time'),
            (C 'cmd' 'コマンド' 'コマンド' 'command' 'text' 90 'raw' 'command')
        )
        Put 'topp' $sh
    }
    if ($TB.ContainsKey('os_top_threads')) {
        Write-Info '集計: ③ top（スレッド）'
        $sh = Build-Sheet $TB['os_top_threads'] '③topスレッド' 'JBoss の CPU 使用率が高いスレッド（top -H、取得ごとの上位）' ('③ JBoss の JVM のスレッドを CPU 使用率の高い順に' + $(if ((M 'perf.top_threads') -ne '') { ' ' + (M 'perf.top_threads') + ' 件' } else { '記録したもの' }) + ' (1 コア = 100%)。スレッド名は Linux の制限で 15 文字までです。用途はスレッド名から分類しています (C2 / C1 CompilerThre = JIT、GC Thread・G1 = GC、default task = HTTP 処理、default I/O = HTTP I/O)。スレッドダンプ (threaddump/) の nid (16 進) と TID (10 進) で突き合わせられます。') 1 $T3 @(
            (CT), (C 'rk' '基本' '順位' 'rank' 'int' 5 'raw' 'rank'), (C 'tid' '基本' 'TID' 'tid' 'int' 7 'raw' 'tid'),
            (C 'nm' '基本' 'スレッド名' 'thread' 'text' 18 'raw' 'thread'), (C 'gp' '基本' '用途' '(スレッド名から)' 'textc' 9 'tgroup' 'thread'),
            (C 'st' '状態' '状態' 'state' 'textc' 5 'raw' 'state'), (C 'cpu' '使用量' 'CPU%' 'cpu_pct' 'dec1' 7 'raw' 'cpu_pct'), (C 'tm' '使用量' 'CPU 時間' 'time' 'textc' 10 'raw' 'time')
        )
        Add-CF $sh 'cpu' 'ge' '50' 1
        Put 'topt' $sh
    }
    if ($TB.ContainsKey('os_ps')) {
        Write-Info '集計: ③ ps'
        $sh = Build-Sheet $TB['os_ps'] '③ps' 'ps のプロセス一覧（取得ごと）' ('③ ' + $(if ((M 'os.ps_source') -ne '') { M 'os.ps_source' } else { 'ps' }) + '。%CPU は ps の定義どおり「起動からの平均」です (今の負荷は ③topプロセス を見てください)。スレッド数 (NLWP)・経過秒・親プロセスで、収集処理やスクリプトの起動状況を確認できます。') 1 $T3 @(
            (CT), (C 'pid' '基本' 'PID' 'pid' 'int' 7 'raw' 'pid'), (C 'ppid' '基本' '親 PID' 'ppid' 'int' 7 'raw' 'ppid'), (C 'rl' '基本' '役割' 'role' 'textc' 12 'raw' 'role'),
            (C 'us' '基本' 'ユーザー' 'user' 'text' 9 'raw' 'user'), (C 'st' '状態' '状態' 'stat' 'textc' 6 'raw' 'stat'), (C 'nl' '状態' 'スレッド数' 'nlwp' 'int' 8 'raw' 'nlwp'),
            (C 'rss' '使用量' 'RSS(MB)' 'rss_kb' 'dec1' 8 'scale' 'rss_kb' $KM), (C 'vsz' '使用量' 'VSZ(MB)' 'vsz_kb' 'dec1' 9 'scale' 'vsz_kb' $KM),
            (C 'pc' '使用量' '%CPU（平均）' 'pcpu' 'dec1' 9 'raw' 'pcpu'), (C 'pm' '使用量' '%MEM' 'pmem' 'dec1' 7 'raw' 'pmem'),
            (C 'et' '時間' '経過(秒)' 'etimes' 'int' 9 'raw' 'etimes'), (C 'ct' '時間' 'CPU 時間(秒)' 'cpu_time_s' 'int' 9 'raw' 'cpu_time_s'),
            (C 'cmd' 'コマンド' 'コマンドライン' 'args' 'text' 90 'raw' 'args')
        )
        Put 'ps' $sh
    }
    if ($TB.ContainsKey('os_jboss_threads')) {
        Write-Info '集計: ③ JBoss スレッド（用途別）'
        $grpOrder = @('all', 'http-task', 'http-io', 'ee-ejb', 'jboss', 'gc', 'jit', 'jfr', 'vm', 'other')
        $pv = Pivot-Table $TB['os_jboss_threads'] 'group' @('threads', 'running', 'disk_wait', 'cpu_pct', 'nonvol_ctxsw_per_sec') $grpOrder
        $specs = @((CT),
            (C 'at' '全体' 'スレッド' 'all.threads' 'int' 8 'raw' 'all.threads'), (C 'ar' '全体' '実行中 (R)' 'all.running' 'int' 8 'raw' 'all.running'),
            (C 'ad' '全体' 'ディスク待ち (D)' 'all.disk_wait' 'int' 9 'raw' 'all.disk_wait'), (C 'ac' '全体' 'CPU（コア）' 'all.cpu_pct÷100' 'dec2' 9 'scale' 'all.cpu_pct' 0.01),
            (C 'av' '全体' '非自発的切替/秒' 'all.nonvol_ctxsw_per_sec' 'dec1' 10 'raw' 'all.nonvol_ctxsw_per_sec'))
        foreach ($g in $pv.Groups) { if ($g -ne 'all') { $specs += C ($g + '.c') 'CPU（コア、用途別）' (TG $g) ($g + '.cpu_pct÷100') 'dec2' 8 'scale' ($g + '.cpu_pct') 0.01 } }
        foreach ($g in $pv.Groups) { if ($g -ne 'all') { $specs += C ($g + '.n') 'スレッド数（用途別）' (TG $g) ($g + '.threads') 'int' 8 'raw' ($g + '.threads') } }
        foreach ($g in @('http-task', 'gc')) { if ($pv.Groups.Contains($g)) { $specs += C ($g + '.v') '非自発的切替/秒（用途別）' (TG $g) ($g + '.nonvol_ctxsw_per_sec') 'dec1' 10 'raw' ($g + '.nonvol_ctxsw_per_sec') } }
        if ($pv.Groups.Count -eq 0) { $specs = @((CT)) }
        $sh = Build-Sheet $pv.T '③JBossスレッド' 'JBoss のスレッドの用途別 CPU・状態（/proc、時系列）' ('③ /proc/<JBoss の PID>/task/* を' + (MT 'perf.proc_interval' ' {0} 秒ごとに') + '読み、スレッド名で用途別に集計。CPU（コア）= 区間の CPU 時間 ÷ 経過時間 (1.0 = 1 コアを使い切り)。非自発的切替 = 実行中に CPU を取り上げられた回数 (多いと CPU 不足)。GC・JIT のスレッド数は JVM が認識した CPU 数から決まります (④ を参照)。') 1 $T3 $specs
        $sh | Add-Member -NotePropertyName TGroups -NotePropertyValue $pv.Groups
        Put 'jt' $sh
    }
    if ($TB.ContainsKey('os_jboss_proc')) {
        Write-Info '集計: ③ FD・TCP'
        $sh = Build-Sheet $TB['os_jboss_proc'] '③FD・TCP' 'JBoss のファイル記述子・TCP 接続・RSS（/proc、時系列）' '③ /proc/<pid>/fd・/proc/net/tcp(6)・/proc/<pid>/status。TCP は JBoss が持っているソケットだけを数えます (受信側 = JBoss が待ち受けているポートへの接続、送信側 = JBoss から DB などへの接続)。TIME_WAIT は持ち主のプロセスが無いためタスク全体の数です。CLOSE_WAIT = 相手が切断したのに JBoss 側でまだ閉じていない接続 (増え続けるならクローズ漏れ)。' 1 $T3 @(
            (CT), (C 'pid' '基本' 'PID' 'pid' 'int' 7 'raw' 'pid'), (C 'th' '基本' 'スレッド' 'threads' 'int' 8 'raw' 'threads'),
            (C 'fd' 'ファイル記述子' '使用中' 'fd_count' 'int' 8 'raw' 'fd_count'), (C 'fl' 'ファイル記述子' '上限' 'fd_limit' 'int' 10 'raw' 'fd_limit'),
            (C 'fr' 'ファイル記述子' '使用率' '使用中÷上限' 'pct' 8 'ratio' 'fd_count,fd_limit'),
            (C 'te' 'TCP（JBoss）' '確立' 'tcp_established' 'int' 7 'raw' 'tcp_established'), (C 'ti' 'TCP（JBoss）' '確立（受信側）' 'tcp_established_in' 'int' 9 'raw' 'tcp_established_in'),
            (C 'to' 'TCP（JBoss）' '確立（送信側）' 'tcp_established_out' 'int' 9 'raw' 'tcp_established_out'), (C 'cw' 'TCP（JBoss）' 'CLOSE_WAIT' 'tcp_close_wait' 'int' 10 'raw' 'tcp_close_wait'),
            (C 'li' 'TCP（JBoss）' 'LISTEN' 'tcp_listen' 'int' 7 'raw' 'tcp_listen'), (C 'ot' 'TCP（JBoss）' 'その他' 'tcp_other' 'int' 7 'raw' 'tcp_other'),
            (C 'tsk' 'TCP（JBoss）' 'ソケット合計' 'tcp_sockets' 'int' 9 'raw' 'tcp_sockets'),
            (C 'tw' 'TCP（タスク全体）' 'TIME_WAIT' 'tcp_time_wait_all' 'int' 10 'raw' 'tcp_time_wait_all'),
            (C 'op' '接続先（上位 5）' '送信側（相手のポート:数）' 'est_out_ports' 'text' 24 'raw' 'est_out_ports'),
            (C 'ip' '接続先（上位 5）' '受信側（自分のポート:数）' 'est_in_ports' 'text' 24 'raw' 'est_in_ports'),
            (C 'rss' 'メモリ（MB、参考）' 'RSS' 'vm_rss_kb' 'dec1' 8 'scale' 'vm_rss_kb' $KM), (C 'hwm' 'メモリ（MB、参考）' 'RSS 最大' 'vm_hwm_kb' 'dec1' 9 'scale' 'vm_hwm_kb' $KM),
            (C 'ra' 'メモリ（MB、参考）' '匿名' 'rss_anon_kb' 'dec1' 8 'scale' 'rss_anon_kb' $KM), (C 'rf' 'メモリ（MB、参考）' 'ファイル' 'rss_file_kb' 'dec1' 8 'scale' 'rss_file_kb' $KM)
        )
        Add-CF $sh 'fr' 'bar' '1' 0; Add-CF $sh 'fr' 'ge' '0.8' 0; Add-CF $sh 'cw' 'gt' '0' 1
        Put 'fd' $sh
    }

    # ==================== ③ CPU スケジューリング (proc の収集が書く cpu_sched.csv) ====================
    if ($TB.ContainsKey('cpu_sched')) {
        Write-Info '集計: ③ CPU スケジューリング'
        $sh = Build-Sheet $TB['cpu_sched'] '③CPUスケジューリング' 'CPU の使い方と待ち（/proc・cgroup、時系列）' ('③ /proc/stat・/proc/loadavg・/proc/<pid>/task・cgroup の cpu.stat と PSI。JBoss の CPU（コア）= JBoss のプロセスが区間に使った CPU 時間 ÷ 経過時間 (アプリ = HTTP 処理・HTTP I/O・EE・その他のスレッド)。アプリ・GC・JIT は用途別の内訳の一部で、JBoss 内部 (管理・トランザクションなど)・JVM 内部・JFR のスレッドはどれにも入らないため、合計とは一致しません (全部の用途は ③JBossスレッド)。JBoss の CPU の空欄は、前回の値が無く計算できない区間 (JBoss の起動直後など) です。取り分 = タスク定義から求めたこのコンテナの CPU (vCPU)、JVM の CPU 数 = JVM が前提にしている CPU の数 (cpu_env.csv)。実行可能 = CPU を使っている・待っているスレッドの数 (VM 全体)。steal・PSI (CPU を待った時間の割合)・スロットリング (cgroup の CPU 上限で止められた時間) は、空欄 = この環境では取得できない項目です。') 1 $T4 @(
            (CT), (C 'cpus' '基本' 'CPU 数（OS）' 'cpus' 'int' 8 'raw' 'cpus'),
            (C 'jc' 'JBoss の CPU（コア）' '合計' 'jboss_cpu_cores' 'dec2' 8 'raw' 'jboss_cpu_cores'),
            (C 'ap' 'JBoss の CPU（コア）' 'アプリ' 'app_cpu_cores' 'dec2' 8 'raw' 'app_cpu_cores'),
            (C 'gc' 'JBoss の CPU（コア）' 'GC' 'gc_cpu_cores' 'dec2' 8 'raw' 'gc_cpu_cores'),
            (C 'jit' 'JBoss の CPU（コア）' 'JIT' 'jit_cpu_cores' 'dec2' 8 'raw' 'jit_cpu_cores'),
            $(if ($null -ne $share) { (C 'sh' 'JBoss の CPU（コア）' '取り分 (vCPU)' 'cpu_env: share_vcpu' 'dec2' 9 'const' '' 1 $share) }),
            $(if ($null -ne $jvmCpus) { (C 'jv' 'JBoss の CPU（コア）' 'JVM の CPU 数' 'cpu_env: jvm_cpus' 'int' 9 'const' '' 1 $jvmCpus) }),
            (C 'jr' '実行待ち' 'JBoss 実行中スレッド' 'jboss_threads_running' 'int' 10 'raw' 'jboss_threads_running'),
            (C 'pr' '実行待ち' '実行可能（全体）' 'procs_running' 'int' 9 'raw' 'procs_running'),
            (C 'pb' '実行待ち' 'I/O 待ち（全体）' 'procs_blocked' 'int' 9 'raw' 'procs_blocked'),
            (C 'l1' '実行待ち' 'ロード 1 分' 'load1' 'dec2' 8 'raw' 'load1'),
            (C 'cu' 'CPU（%、全 CPU）' 'user' 'cpu_user_pct' 'dec1' 7 'raw' 'cpu_user_pct'), (C 'cn' 'CPU（%、全 CPU）' 'nice' 'cpu_nice_pct' 'dec1' 6 'raw' 'cpu_nice_pct'),
            (C 'cs' 'CPU（%、全 CPU）' 'system' 'cpu_system_pct' 'dec1' 7 'raw' 'cpu_system_pct'), (C 'cw' 'CPU（%、全 CPU）' 'iowait' 'cpu_iowait_pct' 'dec1' 7 'raw' 'cpu_iowait_pct'),
            (C 'ci' 'CPU（%、全 CPU）' 'irq' 'cpu_irq_pct' 'dec1' 6 'raw' 'cpu_irq_pct'), (C 'csi' 'CPU（%、全 CPU）' 'softirq' 'cpu_softirq_pct' 'dec1' 7 'raw' 'cpu_softirq_pct'),
            (C 'cst' 'CPU（%、全 CPU）' 'steal' 'cpu_steal_pct' 'dec1' 7 'raw' 'cpu_steal_pct'), (C 'cid' 'CPU（%、全 CPU）' 'idle' 'cpu_idle_pct' 'dec1' 7 'raw' 'cpu_idle_pct'),
            (C 'ctx' 'OS' 'コンテキストスイッチ/秒' 'ctxt_per_sec' 'int' 11 'raw' 'ctxt_per_sec'),
            (C 'ps' 'CPU の待ち（PSI）' 'some avg10 (%)' 'psi_some_avg10' 'dec2' 9 'raw' 'psi_some_avg10'),
            (C 'pf' 'CPU の待ち（PSI）' 'full avg10 (%)' 'psi_full_avg10' 'dec2' 9 'raw' 'psi_full_avg10'),
            (C 'pm' 'CPU の待ち（PSI）' '待ち時間（区間 ms）' 'psi_some_ms' 'dec1' 10 'raw' 'psi_some_ms'),
            (C 'cp' 'スロットリング（区間）' '周期' 'cfs_periods' 'int' 8 'raw' 'cfs_periods'),
            (C 'ct' 'スロットリング（区間）' '制限された周期' 'cfs_throttled' 'int' 9 'raw' 'cfs_throttled'),
            (C 'ctm' 'スロットリング（区間）' '制限時間 ms' 'cfs_throttled_ms' 'dec1' 9 'raw' 'cfs_throttled_ms')
        )
        Add-CF $sh 'cst' 'ge' '10' 1; Add-CF $sh 'ct' 'gt' '0' 1; Add-CF $sh 'ps' 'ge' '20' 1
        Put 'cpu' $sh
    }

    # ==================== 収集ログ ====================
    $shLog = $null
    if ($logLines.Count -gt 0) {
        $lt = New-Table 'collector.log' @('time', 'component', 'level', 'message')
        $re = [regex]'^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}) \[perf-metrics\] \[([^\]]*)\] ?(.*)$'
        $lv = [regex]'^(INFO|WARN|ERROR|RESULT) (.*)$'
        foreach ($l in $logLines) {
            if ($l.Trim() -eq '') { continue }
            $m = $re.Match($l)
            if ($m.Success) {
                $msg = $m.Groups[3].Value; $level = ''
                $m2 = $lv.Match($msg); if ($m2.Success) { $level = $m2.Groups[1].Value; $msg = $m2.Groups[2].Value }
                $lt.Rows.Add([string[]]@($m.Groups[1].Value, $m.Groups[2].Value, $level, $msg))
            } else { $lt.Rows.Add([string[]]@('', '', '', $l)) }
        }
        $shLog = Build-Sheet $lt '収集ログ' '収集ログ（perf/collector.log）' 'perf-metrics.sh の動作ログです。WARN = 一時的な失敗や設定の注意 (収集は続けています)、RESULT = ④ の判定結果。時刻はコンテナの時刻のままです。' 0 $T0 @(
            (C 'tm' '基本' '時刻（コンテナ）' 'time' 'textc' 19 'raw' 'time'), (C 'cp' '基本' '収集' 'component' 'textc' 10 'raw' 'component'),
            (C 'lv' '基本' 'レベル' 'level' 'textc' 8 'raw' 'level'), (C 'ms' '内容' '内容' 'message' 'text' 160 'raw' 'message')
        )
        Add-CF $shLog 'lv' 'eqs' 'ERROR' 0; Add-CF $shLog 'lv' 'eqs' 'WARN' 1; Add-CF $shLog 'lv' 'eqs' 'RESULT' 2
        # 行の形式が「日時 [perf-metrics] [収集] レベル 内容」でないと、基本の列 (時刻・収集・レベル) は空欄になる。
        # 空欄だけの列は載せない (すべて空欄なら「内容」の列だけ)
        Drop-EmptyCols $shLog @('ms')
        if ($shLog.Rows.Count -gt 0 -and -not ($shLog.C.ContainsKey('tm') -or $shLog.C.ContainsKey('cp') -or $shLog.C.ContainsKey('lv'))) {
            $shLog.Note = 'perf-metrics.sh の動作ログです。行の形式が「日時 [perf-metrics] [収集] レベル 内容」ではないため、時刻・収集・レベルの列は省き、各行をそのまま「内容」に載せています。'
        }
        $shLog | Add-Member -NotePropertyName Src -NotePropertyValue @('collector.log') -Force
    }

    # ==================== 所見・主要指標 ====================
    $Find = New-Object System.Collections.Generic.List[object]
    function AddF([int]$lv, [string]$cat, [string]$msg) { $Find.Add(@($lv, $cat, $msg, $Find.Count)) }
    function Z($v) { if ($null -eq $v) { return 0.0 }; return [double]$v }
    # 主要指標: 分類, 指標, 統計 (最大 / 95% 値 / 平均 / 最小) または値 1 つ, 単位, 備考, 種類 (1 = 統計、0 = 値), 書式
    $KP = New-Object System.Collections.Generic.List[object]
    function KRow([string]$cat, [string]$name, $st, [string]$unit, [string]$note, [string]$fmt) { if ($null -ne $st) { $KP.Add(@($cat, $name, $st, $unit, $note, 1, $fmt)) } }
    function KOne([string]$cat, [string]$name, $v, [string]$unit, [string]$note, [string]$fmt) { if ($null -ne $v) { $KP.Add(@($cat, $name, $v, $unit, $note, 0, $fmt)) } }
    function GName($g) { return ($g.Key.TrimEnd([char]9) -split "`t")[-1] }
    # 日時 (シリアル値) の表示 (期間が 1 日以上なら日付も)。グラフの概況・所見・概要で使う
    function TFmt([double]$x) { return [DateTime]::FromOADate($x).ToString($(if ($script:TMax - $script:TMin -ge 1) { 'M/d HH:mm:ss' } else { 'HH:mm:ss' }), $Inv) }
    # UNIX 秒 → 表示の日時 (TFmt と同じ形)
    function EpFmt($ep) { if ($null -eq $ep) { return '' }; return TFmt ($PerfRpt::XT([double]$ep)) }

    # ---- ① DB 接続プール ----
    $dsSum = New-Object System.Collections.Generic.List[object]
    $sh = $SM['ds']
    if ($null -ne $sh) {
        $dsGroups = Group-By $dsTable @('ds_type', 'ds_name')
        $cIn = $(if ($sh.C.ContainsKey('in')) { [int]$sh.C['in'] - 1 } else { -1 })
        $cMx = $(if ($sh.C.ContainsKey($dsMaxCol)) { [int]$sh.C[$dsMaxCol] - 1 } else { -1 })
        foreach ($g in $sh.Groups) {
            $name = GName $g; $atMax = 0
            if ($cIn -ge 0 -and $cMx -ge 0) {
                for ($i = $g.Start; $i -le $g.End; $i++) { $a = $sh.Rows[$i][$cIn]; $b = $sh.Rows[$i][$cMx]; if ($null -ne $a -and $null -ne $b -and [double]$a -ge [double]$b -and [double]$b -gt 0) { $atMax++ } }
            }
            $inStat = ColStat $sh 'in' $g
            $wSum = ColSum $sh 'wd' $g
            $fSum = ColSum $sh 'fd' $g
            $hasSplit = ((Z (ColMax $sh 'spn' $g)) -gt 1)
            $capName = $(if ($hasSplit) { '最大プール（サブプール考慮）' } else { '最大プール' })
            $d = [pscustomobject]@{ Name = $name; G = $g; Max = (ColLast $sh $dsMaxCol $g); In = $inStat; Us = (ColStat $sh $dsUseCol $g)
                Demand = $PerfRpt::PoolDemand($dsTable, $dsGroups[$g.Key], ($g.End - $g.Start + 1))
                HasSplit = $hasSplit; CapName = $capName; PoolCount = [Math]::Max(1, (Z (ColLast $sh 'spn' $g)))
                Wait = $wSum; Fail = $fSum; MaxWait = (ColMax $sh 'mwt' $g); AtMax = $atMax; N = ($g.End - $g.Start + 1)
                AvgGet = (ColLast $sh 'ag' $g); Bw = (ColStat $sh 'bw' $g); Uc = (ColStat $sh 'uc' $g); StatsOff = ([string](ColLast $sh 'se' $g) -eq 'false'); XaRb = (Z (ColSum $sh 'xr' $g))
                Used = ((Z (ColMax $sh 'ac' $g)) -gt 0 -or ($null -ne $inStat -and $inStat.Max -gt 0) -or (Z $wSum) -gt 0 -or (Z $fSum) -gt 0) }
            # 取得の合間に借りて返した接続も、使用時間や累計最大の増加に現れる。
            if (-not $d.Used -and ($d.Uc.Max -gt 0 -or $d.Bw.Max -gt 0)) { $d.Used = $true }
            if (-not $d.Used -and $sh.C.ContainsKey('mu')) {
                $prevMax = $null
                for ($i = $g.Start; $i -le $g.End; $i++) {
                    $currentMax = $sh.Rows[$i][[int]$sh.C['mu'] - 1]
                    if ($null -eq $currentMax) { continue }
                    if ($null -ne $prevMax -and $currentMax -gt $prevMax) { $d.Used = $true; break }
                    $prevMax = $currentMax
                }
            }
            $dsSum.Add($d)
            if ($d.Fail -gt 0) { AddF 3 'DB 接続プール' ('「' + $name + '」で接続の取得失敗 (取得タイムアウト) が ' + (N0 $d.Fail) + ' 件ありました。アプリでは IJ000453 などの例外になります。最大プール (' + (N0 $d.Max) + ') と、接続を長く保持している処理を確認してください。') }
            if ($d.AtMax -gt 0) { AddF 2 'DB 接続プール' ('「' + $name + '」の使用中が計測時点の' + $d.CapName + 'に達しました (' + $d.AtMax + ' / ' + $d.N + ' 回)。') }
            if ($d.Wait -gt 0) { AddF 2 'DB 接続プール' ('「' + $name + '」で空き接続の待ちが ' + (N0 $d.Wait) + ' 件発生しました (最大待ち時間 ' + (N0 $d.MaxWait) + ' ms、平均待ちスレッド数 最大 ' + $(if ($null -ne $d.Bw) { N1 $d.Bw.Max } else { '－' }) + ')。') }
            elseif ($null -ne $d.Us -and $d.Us.Max -ge 0.8) { AddF 1 'DB 接続プール' ('「' + $name + '」の使用率が最大 ' + (P0 $d.Us.Max) + ' まで上がりました。' + $(if ($null -ne $d.Wait) { '待ちは発生していません。' })) }
            if ($d.StatsOff) { AddF 1 'DB 接続プール' ('「' + $name + '」のプール統計が無効です。値は 0 のままになります。') }
            if ($d.XaRb -gt 0) { AddF 1 'DB 接続プール' ('「' + $name + '」で XA のロールバックが ' + (N0 $d.XaRb) + ' 件ありました。') }
            if ($d.Used) {
                KRow 'DB 接続プール' ($name + ' 使用中') $d.In '接続' ($d.CapName + ' ' + (N0 $d.Max) + '・期間の待ち ' + (N0 $d.Wait) + ' 件・取得失敗 ' + (N0 $d.Fail) + ' 件') 'int'
                KRow 'DB 接続プール' ($name + ' 平均待ちスレッド数') $d.Bw 'スレッド' '区間に空き接続を待っていたスレッドの平均' 'dec2'
            }
        }
    }
    # ---- ① HTTP・セッション ----
    $webSum = New-Object System.Collections.Generic.List[object]
    $httpRequests = $null; $httpErrors = $null; $httpAvgRps = $null; $httpPeakRps = $null
    $httpStart = $null; $httpEnd = $null
    $pairedErrors = 0.0; $pairedRequests = 0.0
    $timedRequests = 0.0; $totalProcessingMs = 0.0
    # 平均応答時間の推定 (リトルの法則) の値。rpsBy = 日時 → 全リスナーのリクエスト 毎秒、rtBy = 日時 → 推定 (ms)
    $rpsBy = @{}; $rtBy = @{}; $rtEst = $null; $rtSt = $null; $rtN = 0; $rtSrc = ''; $rtLAvg = $null; $rtLamAvg = $null
    $sh = $SM['web']
    if ($null -ne $sh) {
        $httpRaw = $TB['cli_undertow']
        $httpGroups = Group-By $httpRaw @('server', 'listener_type', 'listener')
        foreach ($g in $sh.Groups) {
            $gParts = @($g.Key -split "`t")
            $srvName = $(if ($gParts.Count -ge 1) { [string]$gParts[0] } else { '' })
            $lstType = $(if ($gParts.Count -ge 2) { [string]$gParts[1] } else { '' })
            $lstName = $(if ($gParts.Count -ge 3) { [string]$gParts[2] } else { '' })
            $nm = @($gParts | Where-Object { $_ -ne '' }) -join ' / '
            $rq = ColSum $sh 'rq' $g; $er = ColSum $sh 'er' $g
            # record_request_start_time ごとに区間リクエスト増分・行数を分類 (all / none / partial / unknown)
            $recReq = 0.0; $unrecReq = 0.0; $unkReq = 0.0
            $recRows = 0; $unrecRows = 0; $unkRows = 0
            $count = 0.0; $elapsedMs = 0.0
            $rrCol = $(if ($sh.C.ContainsKey('rr')) { [int]$sh.C['rr'] - 1 } else { -1 })
            $avgCol = $(if ($sh.C.ContainsKey('avg')) { [int]$sh.C['avg'] - 1 } else { -1 })
            $reqCol = $(if ($sh.C.ContainsKey('rq')) { [int]$sh.C['rq'] - 1 } else { -1 })
            $maxCol = $(if ($sh.C.ContainsKey('max')) { [int]$sh.C['max'] - 1 } else { -1 })
            $rawRows = $httpGroups[$g.Key]
            $firstReqEp = $null; $lastReqEp = $null
            $errBase = $null; $reqBase = $null; $errSum = 0.0; $reqSum = 0.0
            $prevReq = $null; $prevNs = $null
            for ($i = $g.Start; $i -le $g.End; $i++) {
                $row = $sh.Rows[$i]
                $rrVal = $(if ($rrCol -ge 0 -and $null -ne $row[$rrCol]) { ([string]$row[$rrCol]).Trim().ToLowerInvariant() } else { '' })
                $rv = $(if ($reqCol -ge 0 -and $null -ne $row[$reqCol] -and $row[$reqCol] -isnot [string]) { [double]$row[$reqCol] } else { $null })
                if ($rrVal -eq 'true') {
                    $recRows++
                    if ($null -ne $rv -and $rv -gt 0) { $recReq += $rv }
                } elseif ($rrVal -eq 'false') {
                    $unrecRows++
                    if ($null -ne $rv -and $rv -gt 0) { $unrecReq += $rv }
                } else {
                    $unkRows++
                    if ($null -ne $rv -and $rv -gt 0) { $unkReq += $rv }
                }
                # 件数の観測範囲を決める。エラー率には両方の累計値が取れた区間だけを使う。
                $rawRow = $rawRows[$i - $g.Start]
                $reqNow = $PerfRpt::GD($httpRaw, $rawRow, 'request-count')
                if ($null -ne $reqNow) {
                    $lastReqEp = $PerfRpt::GD($httpRaw, $rawRow, 'epoch')
                    if ($null -eq $firstReqEp) { $firstReqEp = $lastReqEp }
                    $errNow = $PerfRpt::GD($httpRaw, $rawRow, 'error-count')
                    if ($null -ne $errNow) {
                        if ($null -ne $reqBase) {
                            $reqSum += $PerfRpt::Dl($reqNow, $reqBase)
                            $errSum += $PerfRpt::Dl($errNow, $errBase)
                        }
                        $errBase = $errNow; $reqBase = $reqNow
                    }
                }
                if ($rrCol -lt 0) { continue }
                if ($rrVal -ne 'true' -and $maxCol -ge 0) { $row[$maxCol] = $null }
                if ($avgCol -lt 0) { continue }
                $row[$avgCol] = $null
                $nsNow = $PerfRpt::GD($httpRaw, $rawRow, 'processing-time')
                # 両カウンターの観測区間を揃え、丸め前の処理時間を合算する。
                if ($rrVal -ne 'true') {
                    if ($rrVal -ne '' -or $null -ne $reqNow -or $null -ne $nsNow) { $prevReq = $null; $prevNs = $null }
                    continue
                }
                if ($null -eq $reqNow -or $null -eq $nsNow) { continue }
                if ($null -ne $prevReq) {
                    $reqDelta = $PerfRpt::Dl($reqNow, $prevReq)
                    $msDelta = $PerfRpt::Dl($nsNow, $prevNs) * 0.000001
                    if ($reqDelta -gt 0) {
                        $count += $reqDelta; $elapsedMs += $msDelta
                        $row[$avgCol] = [Math]::Round($msDelta / $reqDelta, $ROUND['dec2'])
                    }
                }
                $prevReq = $reqNow; $prevNs = $nsNow
            }
            if ($lastReqEp -gt $firstReqEp) {
                if ($null -eq $httpStart -or $firstReqEp -lt $httpStart) { $httpStart = $firstReqEp }
                if ($null -eq $httpEnd -or $lastReqEp -gt $httpEnd) { $httpEnd = $lastReqEp }
            }
            $pairedErrors += $errSum; $pairedRequests += $reqSum
            $recState = 'unknown'
            if (($recReq + $unrecReq + $unkReq) -gt 0) {
                if ($recReq -gt 0 -and $unrecReq -eq 0 -and $unkReq -eq 0) { $recState = 'all' }
                elseif ($recReq -eq 0 -and $unrecReq -gt 0 -and $unkReq -eq 0) { $recState = 'none' }
                elseif ($recReq -gt 0) { $recState = 'partial' }
                elseif ($unrecReq -gt 0) { $recState = 'partial' }
                else { $recState = 'unknown' }
            } else {
                if ($recRows -gt 0 -and $unrecRows -eq 0 -and $unkRows -eq 0) { $recState = 'all' }
                elseif ($recRows -eq 0 -and $unrecRows -gt 0 -and $unkRows -eq 0) { $recState = 'none' }
                elseif ($recRows -gt 0 -or $unrecRows -gt 0) { $recState = 'partial' }
            }
            $w = [pscustomobject]@{
                Name = $nm; Server = $srvName; ListenerType = $lstType; Listener = $lstName; G = $g
                Req = $rq; Err = $er; ErrRate = $PerfRpt::Div($errSum, $reqSum); Rps = (ColStat $sh 'rps' $g); Avg = (ColStat $sh 'avg' $g); Max = (ColMax $sh 'max' $g)
                MeanMs = $null; Rec = ($recState -eq 'all'); RecState = $recState
                RecReq = $recReq; UnrecReq = $unrecReq; UnkReq = $unkReq; TimedReq = $count
            }
            if ($count -gt 0) { $w.MeanMs = $elapsedMs / $count }
            $timedRequests += $count; $totalProcessingMs += $elapsedMs
            $webSum.Add($w)
            if ($er -gt 0) { AddF 2 'HTTP' ('リスナー「' + $nm + '」で HTTP 500 エラー (Undertow error-count) が ' + (N0 $er) + ' 件 (同時に計測できた区間のエラー率 ' + (P1 $w.ErrRate) + ') 返されました (502/503/504 や LB 応答は含みません)。server.log のスタックトレースと、JMeter・LB のログを確認してください。') }
            if ($rq -gt 0) {
                KRow 'HTTP' ($nm + ' リクエスト 毎秒') $w.Rps '件/秒' ('期間中 ' + (N0 $rq) + ' 件・HTTP 500 エラー ' + (N0 $er) + ' 件') 'dec1'
                if ($null -ne $w.MeanMs) {
                    $ptNote = '最大 ' + (N1 $w.Max) + ' ms (累計)'
                    if ($w.RecState -ne 'all') { $ptNote += '・記録対象 ' + (N0 $w.TimedReq) + ' / ' + (N0 $rq) + ' 件' }
                    KRow 'HTTP' ($nm + ' 平均処理時間') $w.Avg 'ミリ秒' $ptNote 'dec2'
                }
            }
        }
        # ---- 平均応答時間の推定 (リトルの法則: 処理中のリクエスト数 L = 毎秒のリクエスト λ × 平均応答時間 W → W = L ÷ λ) ----
        # L = request-controller の処理中のリクエスト (active-requests。無ければ IO ワーカーの使用中のタスクスレッドの合計)、
        # λ = 同じ時刻 (同じ jboss-cli の取得) の全リスナーのリクエスト 毎秒の合計。負荷中 (λ が最大の 10% 以上) の区間だけを使い、
        # 期間全体の推定は ΣL ÷ Σλ (区間ごとの比の平均より、リクエストの少ない区間に振られにくい)。Undertow の処理時間
        # (record-request-start-time) を記録していなくても、サーバーの中での平均応答時間の目安が分かる
        if ($sh.C.ContainsKey('t') -and $sh.C.ContainsKey('rps')) {
            $cT0 = [int]$sh.C['t'] - 1
            $cR0 = [int]$sh.C['rps'] - 1
            foreach ($row in $sh.Rows) { $tv = $row[$cT0]; $rv = $row[$cR0]; if ($tv -is [double] -and $null -ne $rv -and $rv -isnot [string]) { $rpsBy[$tv] = [double]$rpsBy[$tv] + [double]$rv } }
        }
        $httpRequests = ColSum $sh 'rq'; $httpErrors = ColSum $sh 'er'
        if ($null -ne $httpRequests -and -not $sh.Truncated -and $null -ne $httpStart -and $httpEnd -gt $httpStart) {
            $httpAvgRps = $httpRequests / ($httpEnd - $httpStart)
        }
        $lBy = @{}
        $shJ0 = $SM['jvm']
        if ($null -ne $shJ0 -and $shJ0.C.ContainsKey('t') -and $shJ0.C.ContainsKey('ar')) {
            $cT1 = [int]$shJ0.C['t'] - 1; $cA1 = [int]$shJ0.C['ar'] - 1
            foreach ($row in $shJ0.Rows) { $tv = $row[$cT1]; $av = $row[$cA1]; if ($tv -is [double] -and $null -ne $av -and $av -isnot [string]) { $lBy[$tv] = [double]$av } }
            if ($lBy.Count -gt 0) { $rtSrc = '処理中のリクエスト (request-controller)' }
        }
        if ($lBy.Count -eq 0 -and $null -ne $SM['iow'] -and $SM['iow'].C.ContainsKey('t') -and $SM['iow'].C.ContainsKey('bt')) {
            $shI0 = $SM['iow']; $cT1 = [int]$shI0.C['t'] - 1; $cB1 = [int]$shI0.C['bt'] - 1
            foreach ($row in $shI0.Rows) { $tv = $row[$cT1]; $bv = $row[$cB1]; if ($tv -is [double] -and $null -ne $bv -and $bv -isnot [string]) { $lBy[$tv] = [double]$lBy[$tv] + [double]$bv } }
            if ($lBy.Count -gt 0) { $rtSrc = 'IO ワーカーの使用中のタスクスレッド' }
        }
        $lamMax = 0.0; foreach ($v in $rpsBy.Values) { if ([double]$v -gt $lamMax) { $lamMax = [double]$v } }
        if ($rpsBy.Count -gt 0) { $httpPeakRps = $lamMax }
        if ($lBy.Count -gt 0 -and $lamMax -gt 0) {
            $sumL = 0.0; $sumLam = 0.0; $wl = NewList
            foreach ($tv in @($rpsBy.Keys)) {
                $lam = [double]$rpsBy[$tv]
                if ($lam -le 0 -or $lam -lt $lamMax * 0.1 -or -not $lBy.ContainsKey($tv)) { continue }
                $l0 = [double]$lBy[$tv]; $sumL += $l0; $sumLam += $lam
                $w0 = $l0 / $lam * 1000.0; $wl.Add($w0); $rtBy[$tv] = [Math]::Round($w0, 2)
            }
            if ($wl.Count -ge 3 -and $sumLam -gt 0) { $rtN = $wl.Count; $rtEst = $sumL / $sumLam * 1000.0; $rtSt = Stat $wl; $rtLAvg = $sumL / $rtN; $rtLamAvg = $sumLam / $rtN }
            else { $rtBy = @{} }
        }
        if ($null -ne $rtEst) {
            KRow 'HTTP' '平均応答時間（推定）' $rtSt 'ミリ秒' ('リトルの法則: ' + $rtSrc + ' ÷ リクエスト 毎秒 (負荷中 ' + $rtN + ' 区間)。期間全体の推定 約 ' + (N0 $rtEst) + ' ms (サーバーの中での時間の目安)') 'dec1'
            # ①JVM（CLI）に区間ごとの推定の列を足す (グラフ「平均応答時間（推定、ミリ秒）」の元)
            Add-ValCol $shJ0 'rte' 'ar' '状態' '平均応答時間 推定(ms)' '処理中÷リクエスト 毎秒' 'dec1' 11 $rtBy ('リトルの法則: ' + $rtSrc + ' ÷ 同じ時刻の全リスナーのリクエスト 毎秒 × 1000 (負荷中 = 毎秒のリクエストが最大の 10% 以上の区間だけ)')
        }
        $act = @($webSum | Where-Object { $_.Req -gt 0 })
        $rrNone = @($act | Where-Object { $_.RecState -eq 'none' })
        $rrPart = @($act | Where-Object { $_.RecState -eq 'partial' })
        $rrUnk = @($act | Where-Object { $_.RecState -eq 'unknown' })
        if ($rrNone.Count -gt 0 -or $rrPart.Count -gt 0 -or $rrUnk.Count -gt 0) {
            function Format-ListenerCli($wItem) {
                $sv = $(if ($wItem.Server -ne '') { Cli-Name $wItem.Server } else { 'default-server' })
                $lt = $(if ($wItem.ListenerType -ne '') { ($wItem.ListenerType -replace '-listener$', '') } else { 'http' })
                $ln = $(if ($wItem.Listener -ne '') { Cli-Name $wItem.Listener } else { 'default' })
                return '/subsystem=undertow/server=' + $sv + '/' + (Cli-Name ($lt + '-listener')) + '=' + $ln + ':write-attribute(name=record-request-start-time,value=true)'
            }
            $sumRec = 0.0; $sumUnrec = 0.0; $sumUnk = 0.0
            foreach ($w0 in $act) { $sumRec += $w0.RecReq; $sumUnrec += $w0.UnrecReq; $sumUnk += $w0.UnkReq }
            $cliList = @(@($rrNone + $rrPart) | ForEach-Object { Format-ListenerCli $_ } | Select-Object -Unique)
            $rtNote = $(if ($null -ne $rtEst) { 'このレポートではリトルの法則による平均応答時間の推定 (約 ' + (N0 $rtEst) + ' ms) も主要指標とグラフに載せています。' } else { '' })
            if ($rrNone.Count -eq $act.Count) {
                $cmdTxt = $(if ($cliList.Count -gt 0) { ($cliList -join ' 、') } else { '/subsystem=undertow/server=default-server/http-listener=default:write-attribute(name=record-request-start-time,value=true)' })
                AddF 1 'HTTP' ('Undertow の処理時間は記録していません (record-request-start-time=false。既定値、未記録 ' + (N0 $sumUnrec) + ' 件)。サーバー側の平均・最大処理時間も見る場合は、jboss-cli で ' + $cmdTxt + ' を実行して reload してください (わずかに負荷が増えます。クライアント側の応答時間は JMeter の結果で別途確認してください)。' + $rtNote)
            } elseif ($rrUnk.Count -eq $act.Count) {
                AddF 1 'HTTP' ('Undertow の処理時間記録設定 (record_request_start_time) が未記録または不明のため、平均・最大処理時間を集計できませんでした (不明 ' + (N0 $sumUnk) + ' 件。応答時間は JMeter の結果で確認してください)。' + $rtNote)
            } else {
                $dParts = @()
                if ($sumRec -gt 0) { $dParts += '記録あり ' + (N0 $sumRec) + ' 件' }
                if ($sumUnrec -gt 0) { $dParts += '未記録 (false) ' + (N0 $sumUnrec) + ' 件' }
                if ($sumUnk -gt 0) { $dParts += '設定不明 ' + (N0 $sumUnk) + ' 件' }
                $msg = 'Undertow の処理時間は一部のリスナーまたは区間のみで記録されています (' + ($dParts -join '・') + ')。平均処理時間は記録ありの区間のみを件数で重み付けしています。'
                if ($cliList.Count -gt 0) { $msg += '未記録のリスナーで有効にするには jboss-cli で ' + ($cliList -join ' 、') + ' を実行して reload してください (わずかに負荷が増えます)。' }
                $msg += 'クライアント側の応答時間は JMeter の結果で別途確認してください。' + $rtNote
                AddF 1 'HTTP' $msg
            }
        }
    }
    $sh = $SM['ses']
    if ($null -ne $sh) {
        $reqTotal = 0.0; foreach ($w in $webSum) { $reqTotal += $w.Req }
        foreach ($g in $sh.Groups) {
            $nm = $g.Key; $rj = Z (ColSum $sh 'rj' $g); $cr = ColSum $sh 'cr' $g; $mxA = ColMax $sh 'act' $g
            if ($rj -gt 0) { AddF 3 'セッション' ('「' + $nm + '」でセッションの作成が ' + (N0 $rj) + ' 件拒否されました (max-active-sessions の上限)。') }
            if ($cr -ge 100 -and $reqTotal -gt 0 -and $cr / $reqTotal -ge 0.5) { AddF 1 'セッション' ('「' + $nm + '」でリクエストの約 ' + (P0 ($cr / $reqTotal)) + ' が新しいセッションを作っています (期間中 ' + (N0 $cr) + ' 件、同時に最大 ' + (N0 $mxA) + ' 個)。JMeter に HTTP Cookie マネージャーがあるか、アプリが不要なセッションを作っていないかを確認してください (セッションはタイムアウトまでヒープに残ります)。') }
            KRow 'セッション' ($nm + ' アクティブ') (ColStat $sh 'act' $g) '個' ('期間中の作成 ' + (N0 $cr) + ' 件・拒否 ' + (N0 $rj) + ' 件') 'int'
        }
    }
    # ---- ① スレッドプール・IO ワーカー・トランザクション・JVM ----
    $sh = $SM['tp']
    if ($null -ne $sh) {
        foreach ($g in $sh.Groups) {
            $k = $g.Key -split "`t"; $pl = $POOLL[$k[0]]; if ($null -eq $pl) { $pl = $k[0] }; $nm = $pl + ' ' + $k[1]
            $rj = Z (ColSum $sh 'rj' $g); $qm = ColMax $sh 'q' $g; $hg = ColMax $sh 'hg' $g; $am = ColMax $sh 'ac' $g; $mx = ColLast $sh 'mx' $g
            if ($rj -gt 0) { AddF 3 'スレッドプール' ('「' + $nm + '」でタスクの実行が ' + (N0 $rj) + ' 件拒否されました。') }
            if ($null -ne $qm -and $qm -gt 0) { AddF 2 'スレッドプール' ('「' + $nm + '」でタスクの待ち (キュー) が最大 ' + (N0 $qm) + ' 件ありました。') }
            if ($null -ne $hg -and $hg -gt 0) { AddF 2 'スレッドプール' ('「' + $nm + '」でハングと判定されたスレッドが最大 ' + (N0 $hg) + ' 本ありました (hung-task-threshold 超過)。') }
            if ($null -ne $am -and $null -ne $mx -and $mx -gt 0 -and $am -ge $mx) { AddF 2 'スレッドプール' ('「' + $nm + '」の実行中のスレッドが上限 (' + (N0 $mx) + ') に達しました。') }
            if ($null -ne $am -and $am -gt 0) { KRow 'スレッドプール' ($nm + ' 実行中') (ColStat $sh 'ac' $g) 'スレッド' ('上限 ' + (N0 $mx)) 'int' }
        }
    }
    $sh = $SM['iow']
    if ($null -ne $sh) {
        $cB = $(if ($sh.C.ContainsKey('bt')) { [int]$sh.C['bt'] - 1 } else { -1 })
        $cM = $(if ($sh.C.ContainsKey('mp')) { [int]$sh.C['mp'] - 1 } else { -1 })
        foreach ($g in $sh.Groups) {
            $nm = $g.Key; $hit = 0
            if ($cB -ge 0 -and $cM -ge 0) { for ($i = $g.Start; $i -le $g.End; $i++) { $a = $sh.Rows[$i][$cB]; $b = $sh.Rows[$i][$cM]; if ($null -ne $a -and $null -ne $b -and [double]$b -gt 0 -and [double]$a -ge [double]$b) { $hit++ } } }
            $qm = ColMax $sh 'q' $g
            if ($hit -gt 0) { AddF 2 'IO ワーカー' ('IO ワーカー「' + $nm + '」のタスクスレッド (HTTP の処理スレッド) が上限 (' + (N0 (ColLast $sh 'mp' $g)) + ') に達しました (' + $hit + ' / ' + ($g.End - $g.Start + 1) + ' 回)。リクエストがキューで待たされます。遅い処理 (DB 待ちなど) と task-max-threads を確認してください。') }
            elseif ($null -ne $qm -and $qm -gt 0) { AddF 2 'IO ワーカー' ('IO ワーカー「' + $nm + '」でタスクの待ち (キュー) が最大 ' + (N0 $qm) + ' 件ありました。') }
            KRow 'IO ワーカー' ($nm + ' 使用中のタスクスレッド') (ColStat $sh 'bt' $g) 'スレッド' ('上限 ' + (N0 (ColLast $sh 'mp' $g)) + '・I/O スレッド ' + (N0 (ColLast $sh 'io' $g)) + '・接続数 最大 ' + (N0 (ColMax $sh 'cc' $g))) 'int'
        }
    }
    $sh = $SM['tx']
    if ($null -ne $sh) {
        $txTo = ColSum $sh 'to'; $hs = ColSum $sh 'hs'; $ab = ColSum $sh 'a'; $cm = ColSum $sh 'c'
        if ($txTo -gt 0) { AddF 3 'トランザクション' ('トランザクションのタイムアウトが ' + (N0 $txTo) + ' 件ありました。長い処理・ロック待ちを確認してください。') }
        if ($hs -gt 0) { AddF 3 'トランザクション' ('ヒューリスティックな結果 (コミットとロールバックが混在した可能性) が ' + (N0 $hs) + ' 件ありました。XA リソースの状態を確認してください。') }
        if ($ab -gt 0) { AddF 2 'トランザクション' ('中断 (ロールバック) が ' + (N0 $ab) + ' 件ありました (アプリ ' + (N0 (ColSum $sh 'ar')) + '・リソース ' + (N0 (ColSum $sh 'rr')) + '・システム ' + (N0 (ColSum $sh 'sr')) + ')。') }
        KRow 'トランザクション' 'コミット 毎秒' (ColStat $sh 'tps') '件/秒' ('期間中のコミット ' + (N0 $cm) + ' 件・中断 ' + (N0 $ab) + ' 件・タイムアウト ' + (N0 $txTo) + ' 件') 'dec1'
        KRow 'トランザクション' '実行中のトランザクション' (ColStat $sh 'inf') '件' '' 'int'
    }
    $sh = $SM['jvm']
    if ($null -ne $sh) {
        $fails = ColCount $sh 'ok' { param($v) $v -eq 0 }
        if ($fails -gt 0) { AddF 2 'jboss-cli' ('jboss-cli の取得に失敗した回が ' + $fails + ' 回ありました (管理インターフェースが応答しない = JBoss の高負荷・長い GC 停止・停止中)。「収集ログ」と GC の停止時間を確認してください。') }
        if ($sh.C.ContainsKey('ss')) {
            $cS = [int]$sh.C['ss'] - 1
            $cOk = $(if ($sh.C.ContainsKey('ok')) { [int]$sh.C['ok'] - 1 } else { -1 })
            # JBoss EAP (WildFly) の管理モデル属性 server-state の正規値 (STRING 型)
            $knownStates = @('starting', 'running', 'reload-required', 'restart-required', 'stopping')
            $bad = @{}; $invalid = @{}; $invalidRows = 0
            foreach ($row in $sh.Rows) {
                # cli_ok 列がある場合は、CLI 取得に成功した行 (1) だけをサーバー状態の判定対象にする
                if ($cOk -ge 0) {
                    $okv = $row[$cOk]
                    if ($null -eq $okv -or $okv -is [string] -or [double]$okv -ne 1) { continue }
                }
                $v = $row[$cS]
                if ($null -eq $v) { continue }
                $sv = ([string]$v).Trim()
                if ($sv -eq '' -or $sv -ceq 'running') { continue }
                if ($knownStates -ccontains $sv) {
                    $bad[$sv] = 1
                } else {
                    $invalid[$sv] = 1
                    $invalidRows++
                }
            }
            if ($bad.Count -gt 0) {
                $stList = @($bad.Keys | Sort-Object)
                $stMsg = 'サーバーの状態が running 以外の回がありました (' + ($stList -join '、') + ')。'
                $stNotes = New-Object System.Collections.Generic.List[string]
                if ($bad.ContainsKey('reload-required')) { $stNotes.Add('reload-required のときは設定の変更が反映されていません (:reload が必要)。') }
                if ($bad.ContainsKey('restart-required')) { $stNotes.Add('restart-required のときはサーバーの再起動が必要な設定変更が反映されていません。') }
                if ($bad.ContainsKey('starting') -or $bad.ContainsKey('stopping')) { $stNotes.Add('starting / stopping が含まれる場合は、起動直後・停止中の取得でないか確認してください。') }
                if ($stNotes.Count -gt 0) { $stMsg += ($stNotes -join '') }
                AddF 2 'JBoss' $stMsg
            }
            if ($invalid.Count -gt 0) {
                $invList = @($invalid.Keys | Sort-Object)
                $invDisp = $(if ($invList.Count -le 10) { $invList -join '、' } else { (($invList | Select-Object -First 10) -join '、') + ' ほか計 ' + $invList.Count + ' 種類' })
                AddF 1 '収集' ('cli_jvm.csv の server_state 列に JBoss EAP の正規状態 (starting / running / reload-required / restart-required / stopping) 以外の値が記録されていました (' + $invalidRows + ' 行: ' + $invDisp + ')。JBoss の異常ではなく、メトリクス収集時の応答解析ずれや CSV 列ずれの可能性があるため、「①JVM（CLI）」シートと元の cli_jvm.csv の該当行を確認してください。')
            }
        }
        KRow 'JVM（jboss-cli）' 'ライブスレッド数' (ColStat $sh 'lt') 'スレッド' ('OS スレッド 最大 ' + (N0 (ColMax $sh 'os'))) 'int'
        KRow 'JVM（jboss-cli）' 'ヒープ使用量' (ColStat $sh 'hu') 'MB' ('上限 ' + (N0 (ColLast $sh 'hm')) + ' MB') 'dec1'
        KRow 'JVM（jboss-cli）' '処理中のリクエスト' (ColStat $sh 'ar') '件' '同時に処理しているリクエスト (request-controller)' 'int'
        KRow 'JVM（jboss-cli）' 'jboss-cli の応答時間' (ColStat $sh 'ms') 'ミリ秒' ('失敗 ' + $fails + ' 回') 'int'
    }
    # ---- ② jstat・jcmd・JFR ----
    # -MaxRows でシート表示が打ち切られても、期間全体の GC 時間率・回数・頻度は分子・分母とも
    # 打ち切り前の raw jvm_jstat_gc テーブルの同一有効行から算出する (R1)。
    $rawJs = $TB['jvm_jstat_gc']
    function JsFullDelta([string]$col, [double]$scale = 1.0) {
        if ($null -eq $rawJs) { return $null }
        $r = [PerfRpt]::SumCounterDeltas($rawJs, $col, $scale)
        if ($null -eq $r -or $r[3] -lt 1) { return $null }
        return [pscustomobject]@{ Sum = [double]$r[0]; Span = [double]$r[1]; Valid = [int]$r[2]; TimedSum = [double]$r[4] }
    }
    $jsD_fgc = JsFullDelta 'FGC' 1.0
    $jsD_fgt = JsFullDelta 'FGCT' 1000.0
    $jsD_ygc = JsFullDelta 'YGC' 1.0
    $jsD_ygt = JsFullDelta 'YGCT' 1000.0
    $yaAll = $PerfRpt::YoungGcMeanMs($rawJs)
    $jsD_cgc = JsFullDelta 'CGC' 1.0
    $jsD_gct = JsFullDelta 'GCT' 1000.0
    $jsD_spt = JsFullDelta 'SPT' 1000.0
    $jsD_cmp = JsFullDelta 'CMP' 1.0
    $jsD_cmt = JsFullDelta 'CMPT' 1000.0
    $gtEl = $null; $sptEl = $null
    $sh = $SM['js']
    if ($null -ne $sh) {
        $jsTruncNote = $(if ($sh.Truncated) { '（※シート表示は先頭 ' + $MaxRows + ' 行、この値は指定期間の全 ' + $rawJs.Rows.Count + ' 行から算出）' } else { '' })
        if ($sh.Truncated) { $sh.Note += '　※表示は先頭 ' + $MaxRows + ' 行に打ち切っていますが、サマリー・比較サマリーの GC 時間率・回数・頻度は指定期間の全 ' + $rawJs.Rows.Count + ' 行から算出しています。' }
        $fgc = $(if ($null -ne $jsD_fgc) { $jsD_fgc.Sum } else { $null })
        $fgt = $(if ($null -ne $jsD_fgt) { $jsD_fgt.Sum } else { $null })
        $ynFull = $(if ($null -ne $jsD_ygc) { $jsD_ygc.Sum } else { $null })
        $ytFull = $(if ($null -ne $jsD_ygt) { $jsD_ygt.Sum } else { $null })
        $gt = $(if ($null -ne $jsD_gct) { $jsD_gct.TimedSum } else { $null })
        $gtEl = $(if ($null -ne $jsD_gct -and $jsD_gct.Valid -ge 2 -and $jsD_gct.Span -gt 0) { $jsD_gct.Span } else { $null })
        $spt = $(if ($null -ne $jsD_spt) { $jsD_spt.TimedSum } else { $null })
        $sptEl = $(if ($null -ne $jsD_spt -and $jsD_spt.Valid -ge 2 -and $jsD_spt.Span -gt 0) { $jsD_spt.Span } else { $null })
        $op = ColStat $sh 'op'; $opm = ColStat $sh 'opm'; $ya = ColStat $sh 'ya'
        if ($null -ne $fgc -and $fgc -gt 0) { AddF 3 'GC' ('Full GC が ' + (N0 $fgc) + ' 回発生しました (合計 ' + (N0 $fgt) + ' ms)。ヒープ不足・メタスペース不足・System.gc() の呼び出しを確認してください。' + $jsTruncNote) }
        if ($null -ne $opm) {
            if ($opm.Max -ge 0.85) { AddF 2 'ヒープ' ('Old 領域の使用量が最大ヒープの ' + (P0 $opm.Max) + ' に達しました (最大ヒープ ' + (N0 $maxHeapMB) + ' MB)。GC 後も下がらない場合はメモリリーク・ヒープ不足を疑います。') }
        } elseif ($null -ne $op -and $op.Max -ge 0.85 -and -not $isG1) { AddF 2 'ヒープ' ('Old 領域の使用率 (OU÷OC) が最大 ' + (P0 $op.Max) + ' に達しました。GC 後も下がらない場合はメモリリーク・ヒープ不足を疑います。') }
        if ($null -ne $gtEl -and $null -ne $gt -and ($gt / 1000.0 / $gtEl) -ge 0.05) { AddF 2 'GC' ('期間中の GC 時間率が ' + (P1 ($gt / 1000.0 / $gtEl)) + ' です (目安 5% 未満)。' + $jsTruncNote) }
        if ($sh.C.ContainsKey('spt') -and $null -ne $sptEl -and $null -ne $spt -and ($spt / 1000.0 / $sptEl) -ge 0.05) { AddF 2 'セーフポイント' ('セーフポイントでアプリが止まっていた時間の割合が ' + (P1 ($spt / 1000.0 / $sptEl)) + ' です (GC 以外の停止を含む)。' + $jsTruncNote) }
        KRow 'ヒープ・GC（jstat）' 'ヒープ使用量' (ColStat $sh 'hu') 'MB' ('容量 最大 ' + (N0 (ColMax $sh 'hc')) + ' MB') 'dec1'
        KRow 'ヒープ・GC（jstat）' 'Old 使用量' (ColStat $sh 'ou') 'MB' $(if ($null -ne $opm) { '最大ヒープに対して 最大 ' + (P0 $opm.Max) } elseif ($null -ne $op) { 'Old 使用率 (OU÷OC) 最大 ' + (P0 $op.Max) } else { '' }) 'dec1'
        KRow 'ヒープ・GC（jstat）' 'メタスペース使用量' (ColStat $sh 'mu') 'MB' '' 'dec1'
        KOne 'ヒープ・GC（jstat）' 'Young GC 回数' $ynFull '回' ('合計 ' + (N0 $ytFull) + ' ms・平均停止 ' + $(if ($null -ne $yaAll) { (N1 $yaAll) + ' ms' + $(if ($null -ne $ya) { ' (区間ごとの平均の最大 ' + (N1 $ya.Max) + ' ms)' } else { '' }) } else { '－' }) + $jsTruncNote) 'int'
        KOne 'ヒープ・GC（jstat）' 'Full GC 回数' $fgc '回' ('合計 ' + (N0 $fgt) + ' ms' + $jsTruncNote) 'int'
        if ($null -ne $gtEl -and $null -ne $gt) { KOne 'ヒープ・GC（jstat）' 'GC 時間率（期間全体）' ([Math]::Round($gt / 1000.0 / $gtEl * 100, 3)) '%' ('GC 時間 ' + (N2 ($gt / 1000.0)) + ' 秒 ÷ 経過 ' + (N0 $gtEl) + ' 秒' + $jsTruncNote) 'dec2' }
        if ($null -ne $sptEl -and $null -ne $spt) { KOne 'ヒープ・GC（jstat）' 'セーフポイント停止率' ([Math]::Round($spt / 1000.0 / $sptEl * 100, 3)) '%' ('停止 ' + (N2 ($spt / 1000.0)) + ' 秒 (GC を含む)' + $jsTruncNote) 'dec2' }
        if ($sh.C.ContainsKey('cmt')) {
            $cmtFull = $(if ($null -ne $jsD_cmt) { $jsD_cmt.Sum } else { $null })
            $cmpFull = $(if ($null -ne $jsD_cmp) { $jsD_cmp.Sum } else { $null })
            KOne 'ヒープ・GC（jstat）' 'JIT のコンパイル時間（期間）' $cmtFull 'ミリ秒' ('コンパイル ' + (N0 $cmpFull) + ' 件' + $jsTruncNote) 'int'
        }
    }
    $sh = $SM['jgc']
    $jfrConcN = 0; $jfrFullN = 0; $jfrFullSys = 0; $jfrGen = $false; $jfrNamed = 0
    $gLp = $null; $haS = $null; $jfrAfter = NewList
    if ($null -ne $sh) {
        if ($jgcMissingStart -gt 0) { AddF 1 'GC（JFR）' ('jfr_gc.csv のうち ' + $jgcMissingStart + ' 行で jvm_start_ms が空欄です (jdk.JVMInformation 欠如等)。JVM 再起動境界の誤結合を防ぐため、これらの行は割り当て速度の差分計算から除外しています。') }
        # 明細の行数上限の後に発生した停止も、原因・回数・停止時間・ヒープの分析には含める。
        $rawGc = $TB['jfr_gc']
        $causes = @{}; $pauses = NewList; $pauseSum = $null
        foreach ($row in $rawGc.Rows) {
            $c = $PerfRpt::G($rawGc, $row, 'cause')
            if ($c -ne '') { $causes[$c]++ }
            $nm = $PerfRpt::G($rawGc, $row, 'name')
            if ($nm -ne '') { $jfrNamed++ }
            if ($nm -eq 'G1Old') { $jfrConcN++ }
            elseif ($nm -match 'Full|SerialOld|ParallelOld') {
                $jfrFullN++
                if ($c -like '*System.gc*') { $jfrFullSys++ }
            } elseif ($nm -match '^(G1New|ParallelScavenge|DefNew|ParNew)$') { $jfrGen = $true }
            $PerfRpt::AddV($pauses, $PerfRpt::GD($rawGc, $row, 'longest_pause_ms'))
            $PerfRpt::AddV($jfrAfter, $PerfRpt::GD($rawGc, $row, 'heap_after_mb'))
            $duration = $PerfRpt::GD($rawGc, $row, 'sum_of_pauses_ms')
            if ($null -ne $duration) { $pauseSum += $duration }
        }
        $gLp = Stat $pauses; $lp = $gLp
        if ($null -ne $lp) {
            if ($lp.Max -ge 1000) { AddF 3 'GC（JFR）' ('GC の最長停止が ' + (N0 $lp.Max) + ' ms でした (1 秒以上アプリが止まりました)。') }
            elseif ($lp.Max -ge 200) { AddF 2 'GC（JFR）' ('GC の最長停止が ' + (N0 $lp.Max) + ' ms でした (G1 の停止目標 200 ms を超えています)。') }
        }
        if ($causes.ContainsKey('System.gc()')) { AddF 2 'GC（JFR）' ('System.gc() による GC が ' + $causes['System.gc()'] + ' 回ありました (アプリ・ライブラリ・RMI の分散 GC など)。呼び出し元を確認するか、-XX:+ExplicitGCInvokesConcurrent を検討してください。') }
        $hum = 0; foreach ($k in $causes.Keys) { if ($k -like '*Humongous*') { $hum += $causes[$k] } }
        if ($hum -gt 0) { AddF 1 'GC（JFR）' ('大きなオブジェクト (G1 のリージョンの半分以上の大きさ) の割り当てによる GC (Humongous) が ' + $hum + ' 回ありました。大きな配列・バッファを作る処理を確認してください。') }
        if ($causes.ContainsKey('Metadata GC Threshold')) { AddF 1 'GC（JFR）' ('メタスペースの拡張による GC (Metadata GC Threshold) が ' + $causes['Metadata GC Threshold'] + ' 回ありました。起動直後だけなら問題ありません。') }
        $haS = Stat $jfrAfter; $ha = $haS
        if ($null -ne $ha -and $null -ne $maxHeapMB -and $maxHeapMB -gt 0 -and $ha.P95 / $maxHeapMB -ge 0.85) { AddF 2 'ヒープ' ('GC の直後でもヒープの ' + (P0 ($ha.P95 / $maxHeapMB)) + ' (95% 値 ' + (N0 $ha.P95) + ' MB / 最大 ' + (N0 $maxHeapMB) + ' MB) が使われています。ヒープ不足・メモリリークの可能性があります。') }
        $top = (@($causes.GetEnumerator() | Sort-Object -Property Value -Descending | Select-Object -First 4) | ForEach-Object { $_.Key + ' ' + $_.Value + ' 回' }) -join '・'
        KRow 'GC（JFR）' 'GC の最長停止（1 回ごと）' $lp 'ミリ秒' ('GC ' + (N0 $rawGc.Rows.Count) + ' 回・停止の合計 ' + (N0 $pauseSum) + ' ms・原因: ' + $top) 'dec1'
    }
    $sh = $SM['jst']
    if ($null -ne $sh) {
        $ex = ColStat $sh 'exs'
        KRow 'JVM 統計（JFR）' 'JVM の CPU（user + system）' (ColStat $sh 'jt') '%' 'この JVM が見ている CPU 全体を 100%' 'dec1'
        KRow 'JVM 統計（JFR）' '例外の発生' $ex '件/秒' '' 'dec1'
        KRow 'JVM 統計（JFR）' 'スレッドの開始（区間）' (ColStat $sh 'tst') 'スレッド' '多い場合はスレッドプールを使わずにスレッドを作っている可能性' 'int'
        if ($null -ne $ex -and $ex.Avg -ge 100) { AddF 1 '例外' ('例外が毎秒平均 ' + (N0 $ex.Avg) + ' 件作られています (最大 ' + (N0 $ex.Max) + ' 件/秒)。スタックトレースの作成は CPU を使います。JFR の記録 (jdk.JavaErrorThrow など) を JDK Mission Control で開くと発生源が分かります。') }
        $cf = ColMax $sh 'ccu'; if ($null -ne $cf -and $cf -gt 0) { AddF 3 'コードキャッシュ' ('JFR でコードキャッシュの満杯が記録されました (' + (N0 $cf) + ' 回)。JIT コンパイルが止まり、処理が遅くなります。-XX:ReservedCodeCacheSize を増やしてください。') }
        $thr = Z (ColSum $sh 'tms'); if ($thr -gt 0) { AddF 2 'CPU' ('JFR で CPU のスロットリング (cgroup の CPU 上限で止められた時間) が合計 ' + (N0 $thr) + ' ms 記録されました。') }
    }
    $sh = $SM['cc']
    if ($null -ne $sh) {
        $tg = $null; foreach ($g in $sh.Groups) { if ($g.Key -like 'CodeCache*') { $tg = $g } }
        if ($null -eq $tg -and $sh.Groups.Count -gt 0) { $tg = $sh.Groups[$sh.Groups.Count - 1] }
        if ($null -ne $tg) {
            $fc = ColMax $sh 'fc' $tg; $ur = ColMax $sh 'ur' $tg
            if ($null -ne $fc -and $fc -gt 0) { AddF 3 'コードキャッシュ' ('コードキャッシュが満杯になりました (' + (N0 $fc) + ' 回)。JIT コンパイルが止まり、処理が遅くなります。-XX:ReservedCodeCacheSize を増やしてください。') }
            elseif ($null -ne $ur -and $ur -ge 0.9) { AddF 2 'コードキャッシュ' ('コードキャッシュの使用率が最大 ' + (P0 $ur) + ' です。') }
            KRow 'コードキャッシュ' '使用量（合計）' (ColStat $sh 'us' $tg) 'MB' ('サイズ ' + (N0 (ColLast $sh 'sz' $tg)) + ' MB・使用率 最大 ' + (P0 $ur)) 'dec1'
        }
    }
    $sh = $SM['nmt']
    if ($null -ne $sh) {
        $tc = ColStat $sh 'tc'
        if ($null -ne $tc) {
            $first = $null; $c0 = [int]$sh.C['tc'] - 1; foreach ($row in $sh.Rows) { if ($null -ne $row[$c0]) { $first = [double]$row[$c0]; break } }
            $last = [double](ColLast $sh 'tc')
            KRow 'ネイティブメモリ（NMT）' 'コミット（合計）' $tc 'MB' ('最初 ' + (N0 $first) + ' MB → 最後 ' + (N0 $last) + ' MB。大きい順: ' + (($sh.Order | Select-Object -First 4) -join '・')) 'dec1'
            if ($null -ne $first -and $first -gt 0 -and $sh.Rows.Count -ge 6 -and ($last - $first) / $first -ge 0.2) { AddF 1 'ネイティブメモリ' ('JVM のネイティブメモリ (NMT のコミット量) が期間中に ' + (P0 (($last - $first) / $first)) + ' 増えました (' + (N0 $first) + ' → ' + (N0 $last) + ' MB)。増え続ける場合は「②NMT」シートで増えている分類を確認してください。') }
        }
    }
    $topLock = ''
    if ($AT.ContainsKey('jfr_contention')) {
        $t = $AT['jfr_contention']; $r0 = $t.Rows[0]
        $tm = $PerfRpt::GD($t, $r0, 'total_ms')
        $tmSec = $(if ($null -ne $tm) { [double]$tm / 1000 } else { $null })
        $topLock = ($PerfRpt::G($t, $r0, 'site')) + ' (' + ($PerfRpt::G($t, $r0, 'kind')) + '、' + ($PerfRpt::G($t, $r0, 'class')) + ') で合計 ' + (N1 $tmSec) + ' 秒・最大 ' + (N0 ($PerfRpt::GD($t, $r0, 'max_ms'))) + ' ms'
        if ($null -ne $tm -and $tm -ge 1000) { AddF 1 'ロック競合（JFR）' ('最も長く待ったロック: ' + $topLock + '。「②JFR上位」シートで上位の待ちを確認してください (待ち時間はスレッドごとの合計)。') }
    }
    if ($AT.ContainsKey('jfr_hot_methods')) {
        $t = $AT['jfr_hot_methods']; $r0 = $t.Rows[0]
        KOne 'JFR（CPU）' ('最も CPU を使ったメソッド: ' + ($PerfRpt::G($t, $r0, 'method'))) ($PerfRpt::GD($t, $r0, 'pct')) '%' ('JFR の実行サンプル ' + (N0 ($PerfRpt::GD($t, $r0, 'samples'))) + ' 件 (記録全体)') 'dec1'
    }
    $sh = $SM['ts']
    if ($null -ne $sh) {
        $dbw = ColMax $sh 'dbw'
        if ($null -ne $dbw -and $dbw -gt 0) { AddF 2 'DB 接続プール' ('DB 接続の空きを待って止まっているスレッドが最大 ' + (N0 $dbw) + ' 本ありました (jcmd Thread.print)。最大プールと、接続を長く保持している処理を確認してください。') }
        $bk = ColMax $sh 'http-task.k'
        if ($null -ne $bk -and $bk -gt 0) { AddF 1 'ロック競合' ('HTTP 処理のスレッドがロック (synchronized) の取得待ちで止まっている時がありました (最大 ' + (N0 $bk) + ' 本)。' + $(if ($topLock -ne '') { 'JFR で最も長く待ったロック: ' + $topLock + '。' } else { '' })) }
        KRow 'スレッド状態（jcmd）' '処理中のスレッド（全体）' (ColStat $sh 'abz') 'スレッド' '仕事を待っていない Java スレッド' 'int'
        KRow 'スレッド状態（jcmd）' 'ブロック中のスレッド' (ColStat $sh 'ab') 'スレッド' 'ロック (synchronized) の取得待ち' 'int'
        KRow 'スレッド状態（jcmd）' 'DB 接続待ちのスレッド' (ColStat $sh 'dbw') 'スレッド' 'IronJacamar のプールで空き接続を待っている' 'int'
    }
    # ---- ③ top・proc ----
    $sh = $SM['tops']
    if ($null -ne $sh) {
        $pc = ColStat $sh 'pc'
        if ($null -ne $pc) { AddF 1 '収集の負荷' ('収集処理 (jboss-cli・jstat・jcmd・perf-metrics) の CPU 使用率は平均 ' + (N1 $pc.Avg) + '%・最大 ' + (N1 $pc.Max) + '% でした (1 コア = 100%)。本番と比べる試験では、収集の有無で条件を揃えてください。') }
        $kCpus = M 'container.cpus_online'; if ($kCpus -eq '' -and $null -ne $SM['cpu']) { $kCpuX = ColLast $SM['cpu'] 'cpus'; if ($null -ne $kCpuX) { $kCpus = N0 $kCpuX } }
        KRow '③ top' 'ロードアベレージ（1 分）' (ColStat $sh 'l1') '' $(if ($kCpus -ne '') { 'CPU 数 ' + $kCpus } else { '' }) 'dec2'
        KRow '③ top' 'JBoss の CPU 使用率' (ColStat $sh 'pj') '%' '1 コア = 100%' 'dec1'
        KRow '③ top' '収集処理の CPU 使用率' $pc '%' 'jboss-cli・jstat・jcmd・perf-metrics の合計' 'dec1'
    }
    $sh = $SM['jt']
    if ($null -ne $sh) {
        foreach ($g in @('http-task', 'gc', 'jit')) { if ($sh.C.ContainsKey($g + '.c')) { KRow '③ JBoss スレッド' ((TG $g) + ' のスレッドの CPU') (ColStat $sh ($g + '.c')) 'コア' ('スレッド数 最大 ' + (N0 (ColMax $sh ($g + '.n')))) 'dec2' } }
        $dw = ColMax $sh 'ad'
        if ($null -ne $dw -and $dw -gt 0) { AddF 1 'ディスク I/O' ('JBoss のスレッドがディスク I/O 待ち (D 状態) になっていた時がありました (最大 ' + (N0 $dw) + ' 本)。ログの出力先 (EFS) への書き込み待ちなどが考えられます。') }
    }
    $sh = $SM['fd']
    if ($null -ne $sh) {
        $fr = ColMax $sh 'fr'; $cw = ColMax $sh 'cw'; $tw = ColMax $sh 'tw'
        if ($null -ne $fr -and $fr -ge 0.8) { AddF 3 'ファイル記述子' ('ファイル記述子の使用率が最大 ' + (P0 $fr) + ' に達しました (上限 ' + (N0 (ColLast $sh 'fl')) + ')。接続・ファイルのクローズ漏れを確認してください。') }
        if ($null -ne $cw -and $cw -gt 0) { AddF 2 'TCP' ('CLOSE_WAIT (相手が切断したのに JBoss 側で閉じていない接続) が最大 ' + (N0 $cw) + ' 本ありました。増え続ける場合は、HTTP クライアント・DB 接続などのクローズ漏れを確認してください。') }
        if ($null -ne $tw -and $tw -ge 1000) { AddF 1 'TCP' ('TIME_WAIT がタスク全体で最大 ' + (N0 $tw) + ' 本ありました。接続を使い回さずに張り直しています (JMeter の Keep-Alive・接続の再利用の設定を確認してください)。') }
        KRow '③ FD・TCP' 'ファイル記述子' (ColStat $sh 'fd') '個' ('上限 ' + (N0 (ColLast $sh 'fl'))) 'int'
        KRow '③ FD・TCP' 'TCP 確立（受信側）' (ColStat $sh 'ti') '本' 'JMeter などから JBoss への接続' 'int'
        KRow '③ FD・TCP' 'TCP 確立（送信側）' (ColStat $sh 'to') '本' 'JBoss から DB などへの接続' 'int'
        KRow '③ FD・TCP' 'TIME_WAIT（タスク全体）' (ColStat $sh 'tw') '本' '' 'int'
    }
    # ---- ④ CPU ----
    $res = CE 'judgement.result'; $rec = CE 'judgement.recommended_active_processor_count'; $jmsg = CE 'judgement.message'
    # cpu_env.csv が無いときは collector.log の RESULT 行 (perf-metrics.sh が判定の結果を書く) を使う (最後の JVM の判定)
    $resFromLog = $false
    if ($res -eq '') {
        foreach ($l in $logLines) {
            $m = [regex]::Match($l, 'RESULT ④ ActiveProcessorCount: (\S+) — (.*?)(?: \(cpu_env\.csv\))?\s*$')
            if ($m.Success) { $res = $m.Groups[1].Value; $jmsg = $m.Groups[2].Value; $resFromLog = $true }
        }
        if ($resFromLog) { $m = [regex]::Match($jmsg, 'ActiveProcessorCount=([0-9]+)'); if ($m.Success) { $rec = $m.Groups[1].Value } }
    }
    if ($res -ne '') {
        $lv = 0
        switch ($res) { '要' { $lv = 3 } '要検討' { $lv = 2 } '要確認' { $lv = 1 } '判定不可' { $lv = 1 } }
        AddF $lv '④ ActiveProcessorCount' ($res + ' — ' + $jmsg)
    }
    $sh = $SM['cpu']
    $cpuEv = @{}
    if ($null -ne $sh) {
        $jc = ColStat $sh 'jc'; $gcS = ColStat $sh 'gc'; $st = ColStat $sh 'cst'; $pr = ColStat $sh 'pr'; $ps = ColStat $sh 'ps'; $thr = ColSum $sh 'ct'
        $cpusOs = ColLast $sh 'cpus'
        $cpuEv = @{ jc = $jc; ap = (ColStat $sh 'ap'); gc = $gcS; jit = (ColStat $sh 'jit'); st = $st; pr = $pr; ps = $ps; thr = $thr; cpus = $cpusOs; jr = (ColStat $sh 'jr'); cw = (ColStat $sh 'cw') }
        if ($null -ne $st -and $st.P95 -ge 10) { AddF 2 'CPU' ('CPU の steal (ほかの VM に CPU を取られた時間) が 95% 値で ' + (N1 $st.P95) + '% ありました。') }
        if ($null -ne $pr -and $null -ne $cpusOs -and $pr.P95 -gt [double]$cpusOs) { AddF 2 'CPU' ('実行可能なスレッドの数 (95% 値 ' + (N0 $pr.P95) + ') が CPU 数 (' + (N0 $cpusOs) + ') を超えていました。CPU が足りずに待っているスレッドがあります。') }
        if ($null -ne $ps -and $ps.P95 -ge 20) { AddF 2 'CPU' ('CPU を待った時間の割合 (PSI some avg10) が 95% 値で ' + (N1 $ps.P95) + '% ありました。') }
        if ($null -ne $thr -and $thr -gt 0) { AddF 2 'CPU' ('cgroup の CPU 上限によるスロットリングが ' + (N0 $thr) + ' 周期ありました。') }
        if ($null -ne $jc -and $null -ne $share -and $share -gt 0 -and $jc.P95 -gt $share) { AddF 1 'CPU' ('JBoss の CPU 使用量 (95% 値 ' + (N2 $jc.P95) + ' コア) が、このコンテナの取り分 (' + (N2 $share) + ' vCPU) を超えていました。同じタスクのほかのコンテナが CPU を使うと、取り分まで減って遅くなります (Fargate は CPU シェアで配分)。') }
        if ($null -ne $jc -and $null -ne $gcS -and $jc.Avg -gt 0.05 -and $gcS.Avg / $jc.Avg -ge 0.2) { AddF 2 'GC' ('JBoss の CPU 時間の ' + (P0 ($gcS.Avg / $jc.Avg)) + ' を GC が使っていました。ヒープの大きさ・オブジェクトの作りすぎを確認してください。') }
        KRow '③ CPU スケジューリング' 'JBoss の CPU 使用量' $jc 'コア' $(if ($null -ne $share) { '取り分 ' + (N2 $share) + ' vCPU・JVM の CPU 数 ' + (N0 $jvmCpus) } else { '' }) 'dec2'
        KRow '③ CPU スケジューリング' 'うち GC' $gcS 'コア' '' 'dec2'
        KRow '③ CPU スケジューリング' 'うち JIT' (ColStat $sh 'jit') 'コア' '' 'dec2'
        KRow '③ CPU スケジューリング' '実行可能なスレッド（VM 全体）' $pr 'スレッド' ('CPU 数 ' + (N0 $cpusOs)) 'int'
        KRow '③ CPU スケジューリング' 'CPU の steal' $st '%' '' 'dec1'
        KRow '③ CPU スケジューリング' 'CPU の待ち（PSI some avg10）' $ps '%' '' 'dec2'
    }
    # ---- 収集・JFR ----
    # (レベルの列が無い = 行の形式が違い WARN / ERROR を判別できないときは数えない)
    if ($null -ne $shLog -and $shLog.C.ContainsKey('lv') -and $shLog.C.ContainsKey('ms')) {
        $cL = [int]$shLog.C['lv'] - 1; $cM = [int]$shLog.C['ms'] - 1; $warns = New-Object System.Collections.Generic.List[string]
        foreach ($row in $shLog.Rows) { if ($row[$cL] -eq 'WARN' -or $row[$cL] -eq 'ERROR') { $warns.Add([string]$row[$cM]) } }
        if ($warns.Count -gt 0) { AddF 1 '収集' ('収集ログに WARN / ERROR が ' + $warns.Count + ' 件あります (例: ' + $warns[0] + ')。「収集ログ」シートを確認してください。') }
    }
    # ---- 取得の抜け: 取得の間隔が収集の間隔の 2.5 倍 (かつ 5 秒) 以上あいた所 ----
    # jboss-cli は応答しなかった回も行を書くため、抜け = 収集そのものが遅れた・止まった時間 (JBoss の高負荷・長い GC 停止・
    # CPU 不足で収集が動けなかった) を表す。その時間帯は値が欠けるため、グラフ・統計を読むときの注意にもなる
    $gapList = New-Object System.Collections.Generic.List[object]
    $cliClock = $(if ($TB.ContainsKey('cli_jvm')) { 'cli_jvm' } else { 'cli_undertow' })
    foreach ($gx in @(@($cliClock, 'cli', '① jboss-cli'), @('jvm_jstat_gc', 'jstat', '② jstat'), @('cpu_sched', 'proc', '③ /proc'), @('os_top_summary', 'top', '③ top'))) {
        if (-not $TB.ContainsKey($gx[0])) { continue }
        $t = $TB[$gx[0]]; $ei = [int]$t.I['epoch']
        $ea = New-Object System.Collections.Generic.List[double]
        foreach ($r in $t.Rows) { $e0 = $PerfRpt::D($r[$ei]); if ($null -ne $e0) { $ea.Add([double]$e0) } }
        $arr = $ea.ToArray(); [Array]::Sort($arr)
        # (同じ時刻の行 = データソース別などの行は 1 つにまとめる)
        $u = New-Object System.Collections.Generic.List[double]; foreach ($e0 in $arr) { if ($u.Count -eq 0 -or $e0 -gt $u[$u.Count - 1]) { $u.Add($e0) } }
        if ($u.Count -lt 3) { continue }
        $iv = $PerfRpt::D((M ('perf.' + $gx[1] + '_interval')))
        if ($null -eq $iv -or $iv -le 0) {
            $ds = New-Object 'double[]' ($u.Count - 1); for ($i = 1; $i -lt $u.Count; $i++) { $ds[$i - 1] = $u[$i] - $u[$i - 1] }
            [Array]::Sort($ds); $iv = $ds[[int][Math]::Floor($ds.Length / 2)]
        }
        if ($null -eq $iv -or $iv -le 0) { continue }
        $lim = [Math]::Max($iv * 2.5, 5.0)
        $gn = 0; $lost = 0.0; $gmx = 0.0; $gAt = $null
        for ($i = 1; $i -lt $u.Count; $i++) { $d0 = $u[$i] - $u[$i - 1]; if ($d0 -ge $lim) { $gn++; $lost += $d0 - $iv; if ($d0 -gt $gmx) { $gmx = $d0; $gAt = $u[$i - 1] } } }
        $gapList.Add([pscustomobject]@{ File = $gx[0] + '.csv'; Name = $gx[2]; Iv = [double]$iv; N = $gn; Lost = $lost; Max = $gmx; At = $gAt; Samples = $u.Count })
    }
    $gapHit = @($gapList | Where-Object { $_.N -gt 0 })
    if ($gapHit.Count -gt 0) {
        $gx = @($gapHit | Sort-Object -Property Max -Descending)[0]
        AddF 1 '収集' ('取得の抜けがありました (' + (@($gapHit | ForEach-Object { $_.Name + ' ' + $_.N + ' 回' }) -join '・') + '。最も長い抜けは ' + $gx.Name + ' の ' + (N0 $gx.Max) + ' 秒 (' + (EpFmt $gx.At) + ' から。収集の間隔は ' + (N0 $gx.Iv) + ' 秒))。JBoss の高負荷・長い GC 停止・CPU 不足で収集が遅れた・止まっていた可能性があります。その時間帯は値が欠けるため、グラフ・統計は前後の値と合わせて見てください。')
    }
    # ---- JBoss の再起動: 期間中に JBoss の JVM の PID が変わった・JVM の稼働時間 (jstat の uptime) が戻った ----
    $pidSet = New-Object System.Collections.Generic.List[string]; $upDrop = 0; $upDropAt = $null
    foreach ($pn in @('cli_jvm', 'os_jboss_proc')) {
        if (-not $TB.ContainsKey($pn) -or -not $TB[$pn].I.ContainsKey('pid')) { continue }
        foreach ($r in $TB[$pn].Rows) { $p0 = $PerfRpt::G($TB[$pn], $r, 'pid'); if ($p0 -match '^[0-9]+$' -and -not $pidSet.Contains($p0)) { $pidSet.Add($p0) } }
        if ($pidSet.Count -gt 0) { break }
    }
    if ($TB.ContainsKey('jvm_jstat_gc') -and $TB['jvm_jstat_gc'].I.ContainsKey('uptime_s')) {
        $t = $TB['jvm_jstat_gc']; $prevU = $null
        foreach ($r in $t.Rows) {
            $u0 = $PerfRpt::GD($t, $r, 'uptime_s')
            if ($null -ne $u0 -and $null -ne $prevU -and [double]$u0 + 1 -lt [double]$prevU) { $upDrop++; if ($null -eq $upDropAt) { $upDropAt = $PerfRpt::GD($t, $r, 'epoch') } }
            if ($null -ne $u0) { $prevU = $u0 }
        }
    }
    $jbRestart = ($pidSet.Count -ge 2 -or $upDrop -gt 0)
    if ($jbRestart) {
        AddF 2 'JBoss' ('期間中に JBoss の JVM が再起動した可能性があります (' + $(if ($pidSet.Count -ge 2) { 'PID が ' + ($pidSet.ToArray() -join ' → ') + ' と変わりました' } else { 'JVM の稼働時間が ' + (EpFmt $upDropAt) + ' ごろに戻りました' }) + ')。再起動の前後で累計・ヒープ・スレッドなどの値が途切れるため、-From / -To で再起動の後だけに絞って評価してください。原因 (OOM による強制終了・ヘルスチェックの失敗・手動の再起動など) は server.log と ECS のタスクの停止理由で確認してください。')
    }
    if (-not $AT.ContainsKey('jfr_summary') -and $hasJfrFiles) { AddF 1 'JFR' 'JFR の記録 (perf/jfr/*.jfr) はありますが、CSV に変換されていません。コンテナで perf-metrics.sh jfr-csv (または pack) を実行するか、このスクリプトに -ConvertJfr を付けて PC の JDK 17 以降で変換してください。' }
    if ($filtered -and ($AT.ContainsKey('jfr_hot_methods') -or $AT.ContainsKey('jfr_contention') -or $AT.ContainsKey('jfr_io') -or $AT.ContainsKey('jfr_vm_operations'))) { AddF 0 'JFR' '「②JFR上位」のランキング (CPU メソッド・ロック・I/O・VM 操作) はイベント時刻を持たない JFR 記録全体の集計です (-From / -To の期間指定は反映されません)。' }

    # ==================== 詳細分析（CPU・ヒープ・DB 接続プール）と追加を推奨するメトリクス ====================
    # 結論は所見に 1 行ずつ、実測・根拠・改善案はサマリーの「詳細分析」に並べる。レポートのデータだけでは
    # 判断できない・推定になる項目は、追加で集めると判断できるものを「追加を推奨するメトリクス」に挙げる。
    $AnaCpu = New-Object System.Collections.Generic.List[object]
    $AnaHeap = New-Object System.Collections.Generic.List[object]
    $AnaDs = New-Object System.Collections.Generic.List[object]
    $AnaNeed = New-Object System.Collections.Generic.List[object]
    $anaNeedSeen = @{}
    # 追加を推奨するメトリクス: 分析・追加する項目・優先度・理由・取得方法と、取得するときのコマンド (1 つずつ改行して「・」で並べる)。
    # コマンドの先頭は実行する場所 (コンテナ内 = ECS Exec で入って実行・タスク定義・PC・AWS CLI など)。
    # <PID>・<perf>・<クラスター> などの意味は、サマリーのセクションの説明に書く
    #   優先度 (pri): 3 = 高 (無いとその分析を判断できない = 判断の確度が「低」、または改善案を実施する前に確認が必要)
    #                 2 = 中 (いまは推定で判断している = 判断の確度が「中」になる理由)
    #                 1 = 低 (判断はできている。原因の切り分け・本番の見積もりに役立つ)
    #   同じ項目を 2 回挙げたとき (データソースごとなど) は、高いほうの優先度にする
    #   収集の区分 ①〜④ は「④ 名前」のように区分 + 空白 + 名前で書く。このブックにシートが無い区分は、サマリーに
    #   載せるときに区分の記号だけを取り除く (ブックに無いシートの区分を案内しないため。下の「サマリー」)
    #   -NoRecommendedMetrics のときは何も挙げない (欄を出力しない)
    $needOn = -not $NoRecommendedMetrics
    # 詳細分析・所見からこの欄を案内する文 (欄に載せる行が無いとき・欄を出力しないときは載せない)
    $needHint = '「追加を推奨するメトリクス」の項目を集めると確度が上がります。'
    $needSee = $(if ($needOn) { '下の「追加を推奨するメトリクス」を参照してください。' } else { '' })
    function ANeed([string]$area, [int]$pri, [string]$item, [string]$why, [string[]]$cmds = @()) {
        if (-not $needOn) { return }
        $nk = $area + '|' + $item
        if ($anaNeedSeen.ContainsKey($nk)) { if ($pri -gt $anaNeedSeen[$nk].Pri) { $anaNeedSeen[$nk].Pri = $pri }; return }
        $txt = $why
        if ($cmds.Count -gt 0) { $txt += "`n" + '【取得コマンド】' + "`n" + '・' + ($cmds -join ("`n" + '・')) }
        $nd = [pscustomobject]@{ Area = $area; Pri = $pri; Item = $item; Text = $txt; Seq = $AnaNeed.Count }
        $anaNeedSeen[$nk] = $nd
        $AnaNeed.Add($nd)
    }
    $cliCmd = '$JBOSS_HOME/bin/jboss-cli.sh --connect --command='
    # 詳細分析の 1 行: 項目 / 結論 (文字列、または @{ V = 値; F = 書式 }) / 分析・根拠・改善案
    function ARow($list, [string]$item, $concl, [string]$text) { $list.Add(@($item, $concl, $text)) }
    function DN($v) { return $PerfRpt::D($v) }
    function RDn([double]$x, [double]$step) { return [Math]::Floor($x / $step + 0.000001) * $step }
    function SevF([int]$lv) { if ($lv -ge 3) { return 'sevh' }; if ($lv -eq 2) { return 'sevm' }; return 'sevl' }
    # 512m・1g・67108864 (バイト) などを MB に
    function SizeMB([string]$s) {
        $sm = [regex]::Match($s, '^([0-9]+)([kKmMgGtT]?)$'); if (-not $sm.Success) { return $null }
        $n = [double]$sm.Groups[1].Value; $u = $sm.Groups[2].Value.ToLowerInvariant()
        if ($u -eq 'k') { return $n / 1024 }
        if ($u -eq 'm') { return $n }
        if ($u -eq 'g') { return $n * 1024 }
        if ($u -eq 't') { return $n * 1048576 }
        return $n / 1048576
    }
    # 負荷中 (key 列が min 以上の行) の id 列の平均
    function BusyAvg($sh, [string]$id, [string]$key, [double]$min) {
        if ($null -eq $sh -or -not $sh.C.ContainsKey($id) -or -not $sh.C.ContainsKey($key)) { return $null }
        $ci = [int]$sh.C[$id] - 1; $ki = [int]$sh.C[$key] - 1; $sum = 0.0; $n = 0
        foreach ($r in $sh.Rows) {
            $kv = $r[$ki]; $v = $r[$ci]
            if ($null -ne $kv -and $kv -isnot [string] -and [double]$kv -ge $min -and $null -ne $v -and $v -isnot [string]) { $sum += [double]$v; $n++ }
        }
        if ($n -eq 0) { return $null }
        return $sum / $n
    }
    # 列の値を時刻順に並べ、前・後の 3 分の 1 の最小値と全体の最大値を返す (最初の 10% は起動・ウォームアップとして除く)
    function Trough($sh, [string]$id, $l = $null) {
        if ($null -eq $l) { $l = ColVals $sh $id $null }
        if ($l.Count -lt 6) { return $null }
        $skip = [int][Math]::Floor($l.Count * 0.1); $k3 = [int][Math]::Max(1, [Math]::Floor(($l.Count - $skip) / 3))
        $e = [double]::MaxValue; $la = [double]::MaxValue; $mx = 0.0
        for ($i = $skip; $i -lt $l.Count; $i++) {
            $v = $l[$i]
            if ($v -gt $mx) { $mx = $v }
            if ($i -lt $skip + $k3 -and $v -lt $e) { $e = $v }
            if ($i -ge $l.Count - $k3 -and $v -lt $la) { $la = $v }
        }
        return [pscustomobject]@{ Early = $e; Late = $la; Max = $mx }
    }
    # 文字列の列の、値ごとの件数
    function ColTexts($sh, [string]$id) {
        $h = @{}
        if ($null -eq $sh -or -not $sh.C.ContainsKey($id)) { return $h }
        $c = [int]$sh.C[$id] - 1
        foreach ($r in $sh.Rows) { $v = $r[$c]; if ($v -is [string] -and $v -ne '') { if ($h.ContainsKey($v)) { $h[$v] = $h[$v] + 1 } else { $h[$v] = 1 } } }
        return $h
    }
    # jvm_info.txt (jcmd VM.command_line・VM.flags) の起動引数とフラグ
    $aFlags = @{}; $aJvmArgs = ''
    $jip = Join-Path $dir 'jvm_info.txt'
    if (Test-Path -LiteralPath $jip) {
        $jsect = ''
        foreach ($l in [IO.File]::ReadAllLines($jip, $Utf8)) {
            if ($l.StartsWith('# ')) { $jsect = $l; continue }
            if ($l.StartsWith('jvm_args:')) { $aJvmArgs = $l.Substring(9).Trim(); continue }
            if ($jsect -like '*VM.flags*' -and $l.StartsWith('-XX:')) {
                foreach ($fm2 in [regex]::Matches($l, '-XX:([+-]?)([A-Za-z0-9_]+)(?:=(\S*))?')) {
                    if ($fm2.Groups[1].Value -ne '') { $aFlags[$fm2.Groups[2].Value] = ($fm2.Groups[1].Value -eq '+') } else { $aFlags[$fm2.Groups[2].Value] = $fm2.Groups[3].Value }
                }
            }
        }
    }
    # 起動引数の最後の指定 (JVM は同じオプションの最後の値を使う)
    function JArg([string]$re) { $mm = [regex]::Matches($aJvmArgs, $re); if ($mm.Count -eq 0) { return $null }; return $mm[$mm.Count - 1].Groups[1].Value }

    # ---------- CPU: 推奨コア数 ----------
    $shC = $SM['cpu']
    $aTaskCpu = DN (CE 'ecs.task_cpu_vcpu'); if ($null -eq $aTaskCpu) { $aTaskCpu = DN (M 'ecs.Limits.CPU') }
    $aContUnits = DN (CE 'ecs.container_cpu_units'); if ($null -eq $aContUnits) { $aContUnits = DN (M 'ecs.container.Limits.CPU') }
    if ($null -ne $aContUnits -and $aContUnits -lt 64) { $aContUnits = $null }
    # aShareFile / aJvmFile = 値を読んだファイル (グラフの基準線の元として ③CPUスケジューリング に示す)。aShareTask = タスク全体の cpu で代用
    # aShareSrc: 'container' / 'task-split' / 'cgroup-quota' / 'unknown' / '' (R9: cpu_env.csv の judgement.share_source を優先し、旧 CSV は PM_JUDGE_AWK と同じ優先順で復元)
    $aQuotaCores = DN (CE 'cgroup.cpu_quota_cores')
    $aJvmConts = CE 'ecs.jvm_containers'
    $aShare = $share; $aShareHow = ''; $aShareSrc = ''; $aShareSure = $true; $aShareFile = 'cpu_env.csv'; $aShareTask = $false
    if ($null -ne $aShare) {
        $rawSrc = $shareSource
        if ($rawSrc -in @('container', 'task-split', 'cgroup-quota')) {
            $aShareSrc = $rawSrc
        } elseif ($null -ne $aContUnits) {
            $aShareSrc = 'container'
        } elseif ($null -ne $aTaskCpu -and $aTaskCpu -gt 0) {
            $aShareSrc = 'task-split'
        } elseif ($null -ne $aQuotaCores -and $aQuotaCores -gt 0) {
            $aShareSrc = 'cgroup-quota'
        } else {
            $aShareSrc = 'unknown'
        }
        switch ($aShareSrc) {
            'container' {
                $aShareHow = $(if ($null -ne $aContUnits) { 'コンテナ定義の cpu ' + (N0 $aContUnits) + ' ユニット' } else { 'コンテナ定義の cpu' })
            }
            'task-split' {
                $nLbl = $(if ($aJvmConts -match '^[1-9][0-9]*$') { $aJvmConts } else { '1' })
                $aShareHow = 'タスクの ' + (N2 $aTaskCpu) + ' vCPU を JVM のコンテナ ' + $nLbl + ' 個で分けた値 (コンテナの cpu が未指定のため、ほかのコンテナの使い方で変わります)'
                $aShareSure = $false
            }
            'cgroup-quota' {
                $aShareHow = 'cgroup のクォータ' + $(if ($null -ne $aQuotaCores -and $aQuotaCores -gt 0) { ' (' + (N2 $aQuotaCores) + ' コア)' } else { '' })
            }
            default {
                $aShareHow = '出典は復元できません (cpu_env.csv に取り分の根拠行がありません)'
                $aShareSure = $false
            }
        }
    } elseif ($null -ne $aContUnits) {
        $aShare = $aContUnits / 1024; $aShareSrc = 'container'; $aShareHow = 'コンテナ定義の cpu ' + (N0 $aContUnits) + ' ユニット (perf_meta.csv)'; $aShareFile = 'perf_meta.csv'
    } else {
        $m = [regex]::Match($jmsg, '取り分(?:は| \()約 ([0-9.]+) vCPU')
        if ($m.Success) { $aShare = DN $m.Groups[1].Value; $aShareSrc = 'unknown'; $aShareHow = 'collector.log の ④ の判定'; $aShareSure = $false; $aShareFile = 'collector.log' }
        elseif ($null -ne $aTaskCpu -and $aTaskCpu -gt 0) { $aShare = [double]$aTaskCpu; $aShareSrc = 'task-split'; $aShareSure = $false; $aShareTask = $true; $aShareFile = 'perf_meta.csv'; $aShareHow = 'タスクの cpu ' + (N2 $aTaskCpu) + ' vCPU (このコンテナの cpu が分からないため、タスク全体を上限として使いました)' }
    }
    $aJvmCpu = $jvmCpus; $aJvmHow = 'cpu_env.csv'; $aJvmFile = 'cpu_env.csv'
    if ($null -eq $aJvmCpu -and $null -ne $SM['jvm']) { $aJvmCpu = ColLast $SM['jvm'] 'ap'; $aJvmHow = 'jboss-cli の availableProcessors'; $aJvmFile = 'cli_jvm.csv' }
    if ($null -ne $aJvmCpu -and $aJvmCpu -le 0) { $aJvmCpu = $null }
    if ($null -eq $aJvmCpu) { $aJvmCpu = DN (M 'jboss.available-processors'); $aJvmHow = 'perf_meta.csv の JBoss の available-processors'; $aJvmFile = 'perf_meta.csv' }
    if ($null -eq $aJvmCpu) { $m = [regex]::Match($jmsg, '(?:CPU を |JVM の認識 \()([0-9]+)'); if ($m.Success) { $aJvmCpu = DN $m.Groups[1].Value; $aJvmHow = 'collector.log の ④ の判定'; $aJvmFile = 'collector.log' } }
    $aCpusOs = ColLast $shC 'cpus'; if ($null -eq $aCpusOs) { $aCpusOs = DN (M 'container.cpus_online') }
    $aApcSet = DN (CE 'jvm.ActiveProcessorCount'); if ($null -ne $aApcSet -and $aApcSet -le 0) { $aApcSet = $null }
    if ($null -eq $aApcSet) { $x = JArg '-XX:ActiveProcessorCount=([0-9]+)'; if ($null -ne $x) { $aApcSet = DN $x } }
    # GC の種類と、JVM が自動で選んだか ($null = 分からない)
    $aGcName = CE 'jvm.gc'; $aGcErg = $null
    if ($aGcName -ne '') { $aGcErg = ([string]$CEN['jvm.gc'] -like '*ergonomic*') }
    else {
        foreach ($gp in @(@('UseG1GC', 'G1'), @('UseZGC', 'ZGC'), @('UseShenandoahGC', 'Shenandoah'), @('UseParallelGC', 'Parallel'), @('UseSerialGC', 'Serial'))) { if ($aFlags[$gp[0]] -eq $true) { $aGcName = $gp[1]; break } }
        if ($aGcName -eq '') { foreach ($k in (ColTexts $SM['js'] 'lc').Keys) { if ([string]$k -like 'G1 *') { $aGcName = 'G1' } } }
        if ($aGcName -eq '' -and $isG1) { $aGcName = 'G1' }
        if ($aJvmArgs -ne '') { $aGcErg = ($aJvmArgs -notmatch '-XX:\+Use(G1|Serial|Parallel|Z|Shenandoah)GC') }
    }
    # JBoss の CPU 使用量 (コア)。負荷中 = 期間中の最大の 25% 以上 (かつ 0.05 コア以上) の取得
    $aJc = NewList; $aUseSrc = ''
    if ($null -ne $shC -and $shC.C.ContainsKey('jc')) { $aJc = ColVals $shC 'jc' $null; $aUseSrc = '③CPUスケジューリング' }
    if ($aJc.Count -eq 0 -and $null -ne $SM['tops'] -and $SM['tops'].C.ContainsKey('pj')) { foreach ($v in (ColVals $SM['tops'] 'pj' $null)) { $aJc.Add($v / 100.0) }; $aUseSrc = '③top概要 の JBoss の %CPU ÷ 100' }
    $aAll = Stat $aJc; $aBusy = $null; $aBusyMin = 0.0
    if ($null -ne $aAll) {
        $aBusyMin = [Math]::Max(0.05, $aAll.Max * 0.25)
        $bl = NewList; foreach ($v in $aJc) { if ($v -ge $aBusyMin) { $bl.Add($v) } }
        $aBusy = Stat $bl
    }
    $aDem = $null
    if ($null -ne $aBusy -and $aBusy.N -ge 3) { $aDem = $aBusy.P95 } elseif ($null -ne $aAll) { $aDem = $aAll.Max }
    $bJc = BusyAvg $shC 'jc' 'jc' $aBusyMin; $bApp = BusyAvg $shC 'ap' 'jc' $aBusyMin; $bGc = BusyAvg $shC 'gc' 'jc' $aBusyMin; $bJit = BusyAvg $shC 'jit' 'jc' $aBusyMin
    # CPU の待ち (CPU 不足のしるし)
    $aWait = New-Object System.Collections.Generic.List[string]
    $evPr = $cpuEv['pr']; $evPs = $cpuEv['ps']; $evSt = $cpuEv['st']; $evThr = $cpuEv['thr']
    if ($null -ne $evPr -and $null -ne $aCpusOs -and $evPr.P95 -gt [double]$aCpusOs) { $aWait.Add('実行可能なスレッドが CPU 数を超えていました (95% 値 ' + (N0 $evPr.P95) + ' / CPU ' + (N0 $aCpusOs) + ' 個)') }
    if ($null -ne $evPs -and $evPs.P95 -ge 10) { $aWait.Add('CPU を待った時間の割合 (PSI some avg10) が 95% 値で ' + (N1 $evPs.P95) + '%') }
    if ($null -ne $evSt -and $evSt.P95 -ge 5) { $aWait.Add('steal (ほかの VM に CPU を取られた時間) が 95% 値で ' + (N1 $evSt.P95) + '%') }
    if ($null -ne $evThr -and $evThr -gt 0) { $aWait.Add('cgroup の CPU 上限によるスロットリングが ' + (N0 $evThr) + ' 周期') }
    $nIdle = ColCount $shC 'cid' { param($v) $v -le 5 }
    if ($nIdle -ge 2) { $aWait.Add('VM の CPU がほぼ使い切られた (idle 5% 以下の) 取得が ' + $nIdle + ' 回') }
    $aNv = ColStat $SM['jt'] 'av'
    # 1 リクエストあたりの CPU 時間 (JBoss の CPU 時間の合計 ÷ リクエスト数)
    $aReq = $httpRequests
    $aCpuSec = $null
    if ($TB.ContainsKey('cpu_sched') -and $aReq -ge 100 -and $null -ne $httpAvgRps) {
        # CPU は直前の取得からの平均。両端は重なった秒数で按分し、欠測区間を 0 秒として扱わない。
        $t = $TB['cpu_sched']; $qPe = $null; $qSum = 0.0; $cpuCoveredSec = 0.0
        foreach ($r in $t.Rows) {
            $qe = $PerfRpt::GD($t, $r, 'epoch')
            if ($null -ne $qPe -and $qe -gt $httpStart -and $qPe -lt $httpEnd) {
                $qv = $PerfRpt::GD($t, $r, 'jboss_cpu_cores')
                if ($null -ne $qv -and $qv -ge 0) {
                    $overlap = [Math]::Min($qe, $httpEnd) - [Math]::Max($qPe, $httpStart)
                    $qSum += $qv * $overlap; $cpuCoveredSec += $overlap
                }
            }
            $qPe = $qe
            if ($qe -ge $httpEnd) { break }
        }
        if ([Math]::Abs($cpuCoveredSec - ($httpEnd - $httpStart)) -lt 0.000001) { $aCpuSec = $qSum }
    }
    $aMsPerReq = $null; if ($null -ne $aCpuSec -and $aReq -ge 100) { $aMsPerReq = $aCpuSec * 1000.0 / $aReq }
    # 推奨コア数 = 負荷中の 95% 値 ÷ 目標使用率 70% (CPU の待ちがあれば 1.2 倍) を 256 ユニット (0.25 vCPU) 単位に切り上げ (下限 512)
    $aCpuV = ''; $aCpuLv = 0; $aFinalUnits = $null; $aRatio = $null; $aNeedCores = $null; $aCpuWhy = ''
    if ($null -ne $aDem) {
        $aNeedCores = $aDem / 0.7
        if ($aWait.Count -gt 0) { $aNeedCores = $aNeedCores * 1.2 }
        $aRecUnits = [Math]::Max(512.0, (RUp ($aNeedCores * 1024) 256))
        if ($null -ne $aShare -and $aShare -gt 0) {
            $aRatio = $aDem / $aShare; $shareUnits = [double]$aShare * 1024
            if ($aRatio -gt 1.0 -or ($aWait.Count -gt 0 -and $aRatio -gt 0.8)) {
                $aCpuV = '不足'; $aCpuLv = 2; $aFinalUnits = [Math]::Max($aRecUnits, (RUp ($shareUnits + 1) 256))
                $aCpuWhy = '負荷中の 95% 値が取り分の ' + (P0 $aRatio) + $(if ($aWait.Count -gt 0) { ' で、CPU の待ちも出ています' } else { ' で、取り分を超えています' })
            } elseif ($aRatio -gt 0.8) {
                $aCpuV = '余裕が少ない'; $aCpuLv = 1; $aFinalUnits = [Math]::Max($aRecUnits, (RUp ($shareUnits + 1) 256))
                $aCpuWhy = '負荷中の 95% 値が取り分の ' + (P0 $aRatio) + ' で、負荷の揺れやほかのコンテナの CPU で遅くなりやすい状態です'
            } elseif ($aRatio -lt 0.35 -and $aWait.Count -eq 0 -and $aRecUnits -lt $shareUnits) {
                $aCpuV = '余裕が大きい (減らせる)'; $aCpuLv = 1; $aFinalUnits = $aRecUnits
                $aCpuWhy = '負荷中の 95% 値が取り分の ' + (P0 $aRatio) + ' しかありません'
            } else {
                $aCpuV = '適正'; $aCpuLv = 0; $aFinalUnits = $shareUnits
                $aCpuWhy = '負荷中の 95% 値は取り分の ' + (P0 $aRatio) + ' で、CPU の待ちもありません'
            }
        } else { $aCpuV = '取り分が不明 (実測から算出)'; $aCpuLv = 1; $aFinalUnits = $aRecUnits; $aCpuWhy = 'このコンテナの CPU の取り分が分からないため、実測の使用量だけから求めました' }
    }
    $aFinalVcpu = $null; if ($null -ne $aFinalUnits) { $aFinalVcpu = $aFinalUnits / 1024 }
    # タスク内のほかのコンテナの cpu・memory (cpu_env.csv の ecs.containers) からタスクのサイズを求める
    $aOthers = $null; $aOthersMem = $null
    $clist = CE 'ecs.containers'; $myName = CE 'ecs.container_name'; if ($myName -eq '') { $myName = M 'ecs.container.Name' }
    if ($clist -ne '') {
        $aOthers = 0.0; $aOthersMem = 0.0
        foreach ($mm in [regex]::Matches($clist, '([^;()]+)\(cpu=([0-9]*),mem=([0-9]*),[a-z]+\)')) {
            if ($mm.Groups[1].Value -ne $myName) { $aOthers += (Z (DN $mm.Groups[2].Value)); $aOthersMem += (Z (DN $mm.Groups[3].Value)) }
        }
    }
    $aTaskRec = $null; $aTaskNeed = $null
    if ($null -ne $aFinalUnits -and $null -ne $aOthers) { $aTaskNeed = ($aOthers + $aFinalUnits) / 1024; $aTaskRec = FgPick $aTaskNeed }
    $aTaskMem = DN (CE 'ecs.task_memory_mib'); if ($null -eq $aTaskMem) { $aTaskMem = DN (M 'ecs.Limits.Memory') }
    $aApcNew = $null; if ($null -ne $aFinalVcpu) { $aApcNew = [Math]::Max(1.0, [Math]::Floor($aFinalVcpu + 0.5)) }
    $aApcCur = $null; if ($null -ne $aShare) { $aApcCur = [Math]::Max(1.0, [Math]::Floor([double]$aShare + 0.5)) }

    $qt = @()
    if ($null -ne $aTaskCpu) { $qt += 'タスク ' + (N2 $aTaskCpu) + ' vCPU、このコンテナ ' + $(if ($null -ne $aContUnits) { 'cpu ' + (N0 $aContUnits) + ' ユニット' } else { 'cpu 未指定' }) }
    if ($null -ne $aShare) { $qt += '取り分 = ' + $aShareHow }
    if ($null -ne $aJvmCpu) { $qt += 'JVM は CPU を ' + (N0 $aJvmCpu) + ' 個として GC・JIT・Undertow のスレッド数を決めています (' + $aJvmHow + ')' + $(if ($null -ne $aApcSet) { '。-XX:ActiveProcessorCount=' + (N0 $aApcSet) + ' を指定済み' } else { '' }) }
    if ($null -ne $aCpusOs) { $qt += 'OS のオンライン CPU ' + (N0 $aCpusOs) + ' 個' }
    if ($aGcName -ne '') { $qt += 'GC: ' + $aGcName + $(if ($aGcErg -eq $true) { ' (JVM が自動で選択)' } elseif ($aGcErg -eq $false) { ' (起動引数で指定)' } else { '' }) }
    $c1 = '取り分 ' + $(if ($null -ne $aShare) { (N2 $aShare) + ' vCPU' } else { '不明' }) + '・JVM の CPU 数 ' + (N0 $aJvmCpu)
    ARow $AnaCpu '現在の割り当て' $c1 (($qt -join '。') + '。')
    if ($null -ne $aAll) {
        $b = $aBusy; if ($null -eq $b) { $b = $aAll }
        $t2 = '負荷中 (JBoss の CPU が期間中の最大の 25% 以上だった ' + $b.N + ' 回の取得) の平均 ' + (N2 $b.Avg) + '・95% 値 ' + (N2 $b.P95) + '・最大 ' + (N2 $b.Max) + ' コア (' + $aUseSrc + ')。'
        if ($b.N -lt 20) { $t2 += '取得が 20 回未満のため、この実装の 95% 値（小さい方から数えて ceil(件数×0.95) 番目）は最大値と同じ点です。単発のピークが推奨コア数にそのまま入ります。' }
        if ($null -ne $aRatio) {
            $t2 += '取り分 ' + (N2 $aShare) + ' vCPU に対して 95% 値で ' + (P0 $aRatio) + ' です。'
            if ($aRatio -gt 1) { $t2 += '取り分を超えて使えたのは、同じタスクのほかのコンテナが CPU を使っていなかったためです。Fargate は CPU を上限ではなくシェア (取り分の比率) で配分するため、ほかのコンテナも忙しくなると取り分まで下がります。' }
        }
        if ($null -ne $bJc -and $bJc -gt 0) { $t2 += '内訳 (負荷中の平均): アプリ ' + (N2 $bApp) + '・GC ' + (N2 $bGc) + ' (' + (P0 ((Z $bGc) / $bJc)) + ')・JIT ' + (N2 $bJit) + ' (' + (P0 ((Z $bJit) / $bJc)) + ') コア。' }
        ARow $AnaCpu 'CPU 使用量' ('負荷中 95% 値 ' + (N2 $aDem) + ' コア') $t2
    }
    if ($null -ne $shC -or $null -ne $SM['jt']) {
        if ($aWait.Count -gt 0) { $t3 = (($aWait.ToArray()) -join '・') + '。CPU を待っていた時間は CPU 使用量に表れないため、本来必要な CPU は実測より大きいと考えられます (推奨コア数では 20% 上乗せしています)。' }
        else { $t3 = '実行可能なスレッドの数・steal・スロットリング' + $(if ($null -ne $evPs) { '・PSI' } else { '' }) + ' に、CPU の不足を示す値はありませんでした。' }
        if ($null -eq $evPs) { $t3 += 'PSI (CPU を待った時間の割合) はこの環境では取得できませんでした。' }
        if ($null -ne $aNv) { $t3 += '非自発的なコンテキストスイッチ (実行中に CPU を取り上げられた回数、JBoss 全体) は平均 ' + (N0 $aNv.Avg) + '・最大 ' + (N0 $aNv.Max) + ' 回/秒。' }
        ARow $AnaCpu 'CPU の待ち' $(if ($aWait.Count -gt 0) { 'あり (' + $aWait.Count + ' 項目)' } else { '検出されませんでした' }) $t3
    }
    if ($null -ne $aMsPerReq) {
        $t4 = 'HTTP の観測期間に重なる JBoss の CPU 時間 ' + (N2 $aCpuSec) + ' 秒 ÷ リクエスト ' + (N0 $aReq) + ' 件 (①HTTP。負荷の無い時間の CPU も含みます)。'
        if ($null -ne $aFinalVcpu -and $aMsPerReq -gt 0) { $t4 += (N2 $aFinalVcpu) + ' vCPU を 70% まで使うときに処理できるスループットの目安は約 ' + (N0 ($aFinalVcpu * 0.7 * 1000 / $aMsPerReq)) + ' 件/秒です' + $(if ($null -ne $httpPeakRps) { ' (この試験のリクエスト 毎秒の最大は ' + (N1 $httpPeakRps) + ' 件/秒)' } else { '' }) + '。本番の目標スループットに必要なコア数 = 目標 (件/秒) × ' + (N2 $aMsPerReq) + ' ms ÷ 1000 ÷ 0.7 で見積もれます。' }
        ARow $AnaCpu '処理あたり CPU' ('約 ' + (N2 $aMsPerReq) + ' ms / リクエスト') $t4
    }
    if ($null -ne $aFinalUnits) {
        ARow $AnaCpu '評価' @{ V = $aCpuV; F = (SevF $aCpuLv) } ($aCpuWhy + '。目安: 負荷中の 95% 値が取り分の 70% 前後 (80% 以下) で、CPU の待ちが無いこと。')
        $t5 = '計算: 負荷中の 95% 値 ' + (N2 $aDem) + ' コア ÷ 目標使用率 70%' + $(if ($aWait.Count -gt 0) { ' × 1.2 (CPU の待ちの分)' } else { '' }) + ' = ' + (N2 $aNeedCores) + ' コア → 0.25 vCPU (256 ユニット) 単位に切り上げ (下限 0.5 vCPU。JBoss の起動時の JIT コンパイルを考慮)。'
        if ($aCpuV -eq '適正') { $t5 += '現在の取り分で目安に収まるため、現状のままで足ります。' }
        if ($null -ne $aTaskRec) {
            $t5 += 'タスク: ほかのコンテナの cpu ' + (N0 $aOthers) + ' ユニットと合わせて ' + (N2 $aTaskNeed) + ' vCPU → Fargate のタスクのサイズは ' + (N2 $aTaskRec[0]) + ' vCPU' + (FgPvNote $aTaskRec)
            if ($null -ne $aTaskCpu -and [double]$aTaskRec[0] -gt $aTaskCpu + 0.000001) {
                $t5 += ' (現在の ' + (N2 $aTaskCpu) + ' vCPU から変更。タスクのサイズを変えると OS の CPU 数 = JVM が認識する CPU 数も変わるため、変更後に ④ の判定を確認してください)。'
                if ($null -ne $aTaskMem -and ($null -eq ($aTaskRec[3] | Where-Object { [Math]::Abs([double]$_ - $aTaskMem) -lt 0.5 }))) { $t5 += 'Fargate の ' + (N2 $aTaskRec[0]) + ' vCPU のタスクで選べるメモリは ' + (FgMemDesc $aTaskRec) + ' のため、タスクの memory (現在 ' + (N0 $aTaskMem) + ' MiB) も変更が必要です。' }
            } elseif ($null -ne $aTaskCpu) { $t5 += ' (現在の ' + (N2 $aTaskCpu) + ' vCPU で足ります)。' } else { $t5 += '。' }
        } elseif ($null -ne $aTaskNeed) {
            $t5 += 'タスク: ほかのコンテナの cpu ' + (N0 $aOthers) + ' ユニットと合わせて ' + (N2 $aTaskNeed) + ' vCPU → 該当する Fargate タスク構成なし (Linux 上限 32 vCPU を超過)。タスク分割またはスケールアウトを検討してください。'
        } else { $t5 += 'タスクの cpu は、ほかのコンテナの cpu との合計以上の Fargate のサイズ (0.25・0.5・1・2・4・8・16・32 vCPU。8 vCPU 以上は Linux PV 1.4.0 以上) にします。' }
        ARow $AnaCpu '推奨コア数' ((N2 $aFinalVcpu) + ' vCPU（cpu ' + (N0 $aFinalUnits) + ' ユニット）' + $(if ($aCpuV -eq '適正') { '・現状維持' } else { '' })) $t5
    } else {
        ARow $AnaCpu '推奨コア数' (@{ V = '判断できません'; F = 'sevl' }) 'JBoss の CPU 使用量のデータ (cpu_sched.csv・os_top_summary.csv) がありません。'
    }
    $impC = 0
    if ($aCpuV -eq '不足' -or $aCpuV -eq '余裕が少ない' -or $aCpuV -like '取り分が不明*') {
        $taskRecMsg = $(if ($null -ne $aTaskRec) { '。タスクの cpu は ' + (N2 $aTaskRec[0]) + ' vCPU 以上' + (FgPvNote $aTaskRec) + 'にします' } elseif ($null -ne $aTaskNeed) { '。なおタスク合計 ' + (N2 $aTaskNeed) + ' vCPU は該当する Fargate タスク構成なし (上限 32 vCPU 超過) のため、タスク分割やスケールアウトを検討してください' } else { '' })
        ARow $AnaCpu '改善案' ('コンテナの cpu を ' + (N0 $aFinalUnits) + ' ユニットに') ('タスク定義のこのコンテナの cpu を ' + (N0 $aFinalUnits) + ' (' + (N2 $aFinalVcpu) + ' vCPU) にして取り分を確保します' + $taskRecMsg + '。変更後に同じ負荷で試験し、負荷中の 95% 値が取り分の 70%〜80% に収まるか、JMeter の応答時間が改善するかを確認してください。'); $impC++
    } elseif ($aCpuV -like '余裕が大きい*') {
        ARow $AnaCpu '改善案' ('cpu を ' + (N0 $aFinalUnits) + ' ユニットに減らせます') ('負荷中の 95% 値 ' + (N2 $aDem) + ' コアは、' + (N2 $aFinalVcpu) + ' vCPU でも 70% 以内です (コストの削減)。本番の想定ピークが試験の負荷より高い場合は、その比率を掛けた値で判断してください。'); $impC++
    }
    if ($null -eq $aContUnits -and $aShareSrc -eq 'task-split' -and $null -ne $aTaskCpu) {
        ARow $AnaCpu '改善案' 'コンテナ定義に cpu を指定' 'コンテナの cpu が未指定のため、取り分は同じタスクのほかのコンテナとの奪い合いで決まり、試験ごとに変わります。コンテナ定義に cpu を指定して取り分を確保すると、結果が安定し、ActiveProcessorCount も決めやすくなります。'; $impC++
    }
    if ($null -ne $aApcNew -and (($null -ne $aJvmCpu -and $aJvmCpu -gt $aApcNew) -or ($null -ne $aApcSet -and $aApcSet -ne $aApcNew))) {
        $t6 = '取り分 ' + (N2 $aFinalVcpu) + ' vCPU に合わせて、JVM が前提にする CPU 数を ' + (N0 $aApcNew) + ' にします (現在 JVM は ' + (N0 $aJvmCpu) + ' 個と認識' + $(if ($null -ne $aApcSet) { '、' + (N0 $aApcSet) + ' を指定済み' } else { '' }) + ')。GC・JIT・Undertow の I/O スレッドが取り分に見合った数になり、CPU の奪い合いが減ります。'
        if ($null -ne $aApcCur -and $aApcCur -ne $aApcNew) { $t6 += 'cpu を変えずに今の取り分 (' + (N2 $aShare) + ' vCPU) のままにする場合は ' + (N0 $aApcCur) + ' です。' }
        $t6 += '指定する場所: タスク定義の環境変数 PREPEND_JAVA_OPTS (または standalone.conf の JAVA_OPTS)。'
        if ($aApcNew -eq 1 -and $aGcErg -ne $false) { $t6 += '1 にすると JVM は G1 ではなく Serial GC を自動で選ぶため、-XX:+UseG1GC も合わせて指定してください。' }
        ARow $AnaCpu '改善案' ('-XX:ActiveProcessorCount=' + (N0 $aApcNew)) $t6; $impC++
    }
    if ($null -ne $bJc -and $bJc -gt 0.05 -and $null -ne $bGc -and $bGc / $bJc -ge 0.15) { ARow $AnaCpu '改善案' 'GC の CPU を減らす' ('負荷中の JBoss の CPU の ' + (P0 ($bGc / $bJc)) + ' を GC が使っています。ヒープが小さい・オブジェクトを作りすぎていると GC が CPU を使い、アプリに回る CPU が減ります。「詳細分析: ヒープメモリ」の推奨設定を先に試してから CPU を見直してください。'); $impC++ }
    if ($null -ne $bJc -and $bJc -gt 0.05 -and $null -ne $bJit -and $bJit / $bJc -ge 0.2) { ARow $AnaCpu '改善案' 'ウォームアップを除いて評価' ('負荷中の JBoss の CPU の ' + (P0 ($bJit / $bJc)) + ' を JIT コンパイルが使っており、JVM のウォームアップ中の値を含んでいます。JMeter のランプアップが終わった後の時間帯に -From / -To で絞ると、定常状態の CPU で判断できます。'); $impC++ }
    if ($impC -eq 0 -and $null -ne $aFinalUnits) { ARow $AnaCpu '改善案' '現在の割り当てを維持' '負荷中の CPU 使用量・CPU の待ちに問題はありません。' }
    $qcr = @(); $qcl = '高'
    if ($null -eq $aAll) { $qcl = '低'; $qcr += 'JBoss の CPU 使用量のデータがありません' }
    if ($null -eq $aShare) { $qcl = '低'; $qcr += 'このコンテナの CPU の取り分が分かりません' }
    elseif (-not $AT.ContainsKey('cpu_env')) { if ($qcl -eq '高') { $qcl = '中' }; $qcr += '取り分を「' + $aShareHow + '」から求めました (cpu_env.csv がありません)' }
    elseif (-not $aShareSure) {
        if ($qcl -eq '高') { $qcl = '中' }
        if ($aShareSrc -eq 'task-split') { $qcr += 'コンテナの cpu が未指定で、取り分がほかのコンテナの使い方で変わります' }
        else { $qcr += '取り分の出典を cpu_env.csv から復元できませんでした' }
    }
    if ($null -ne $aBusy -and $aBusy.N -lt 10) { if ($qcl -eq '高') { $qcl = '中' }; $qcr += '負荷中の取得が ' + $aBusy.N + ' 回と少なく、95% 値が安定しません' }
    if ($null -eq $evPs -and $null -eq $aNv) { if ($qcl -eq '高') { $qcl = '中' }; $qcr += 'CPU の待ち (PSI・非自発的なコンテキストスイッチ) を取得できていません' }
    ARow $AnaCpu '判断の確度' $qcl $(if ($qcr.Count -gt 0) { ($qcr -join '。') + '。' + $needHint } else { '判断に必要なデータがそろっています。' })
    if (-not $AT.ContainsKey('cpu_env')) {
        ANeed 'CPU' $(if ($null -eq $aShare) { 3 } else { 2 }) 'cpu_env.csv（④ ActiveProcessorCount の判定材料）' 'JVM が認識した CPU 数・CPU 数から決まる GC / JIT のスレッド数・タスク内のほかのコンテナの cpu が分かり、ActiveProcessorCount とタスクのサイズを正確に計算できます。perf-metrics.sh (収集 jcmd) が JVM の起動後に perf/ に書くので、zip に含めてください。' @(
            'コンテナ内: perf-metrics.sh cpu-check (④ ActiveProcessorCount の判定と材料を表示。ファイルは <perf>/cpu_env.csv)',
            'コンテナ内 (材料を個別に見る): jcmd <PID> VM.flags -all | grep -E "ActiveProcessorCount|ParallelGCThreads|ConcGCThreads|CICompilerCount"',
            'コンテナ内 (タスク定義の cpu・memory): curl -s ${ECS_CONTAINER_METADATA_URI_V4}/task (Limits.CPU・Limits.Memory = タスク、Containers の Limits = コンテナ)')
    }
    if ($null -eq $aAll) {
        ANeed 'CPU' 3 'cpu_sched.csv（③ CPU スケジューリング）' 'JBoss のプロセスが使った CPU (コア) と、GC・JIT の内訳・実行待ち・steal が分かり、推奨コア数を計算できます (収集 proc)。' @(
            'タスク定義: environment の PERF_COLLECTORS に proc を含める (既定 "cli jstat jcmd top ps proc" で含まれます)',
            'コンテナ内: perf-metrics.sh status (収集プロセスの状態と、cpu_sched.csv の行数・最終更新を確認)',
            'コンテナ内 (その場の確認): cat /proc/<PID>/stat (14・15 番目の utime・stime = JBoss の CPU 時間の累計、単位はクロック tick = 通常 1/100 秒)、cat /proc/loadavg')
    }
    if ($null -eq $SM['jt'] -and $null -eq $evPs) {
        ANeed 'CPU' 2 'os_jboss_threads.csv（③ JBoss スレッド）' 'PSI が取れない環境でも、非自発的なコンテキストスイッチ (実行中に CPU を取り上げられた回数) で CPU の不足を判断できます。HTTP 処理・GC・JIT など用途別の CPU も分かります (収集 proc)。' @(
            'タスク定義: environment の PERF_COLLECTORS に proc を含める (既定で含まれます)',
            'コンテナ内 (その場の確認): grep nonvoluntary_ctxt_switches /proc/<PID>/task/*/status (スレッドごとの非自発的な切り替えの累計。2 回実行した差が区間の回数)',
            'コンテナ内 (PSI。使える環境のみ): cat /proc/pressure/cpu')
    }
    if ($null -eq $aMsPerReq) {
        ANeed 'CPU' 1 'cli_undertow.csv（① HTTP のリクエスト数）または JMeter のスループット' '1 リクエストあたりの CPU 時間が分かり、本番の目標スループットに必要なコア数を見積もれます (いまの推奨は、この試験の負荷のときの値です)。' @(
            'タスク定義: PERF_COLLECTORS に cli を含め、PERF_ENABLE_STATISTICS=true (既定。JBoss を -Dwildfly.undertow.statistics-enabled=true 付きで起動)',
            ('コンテナ内 (その場の確認): ' + $cliCmd + '"/subsystem=undertow/server=*/http-listener=*:read-resource(include-runtime=true)" (request-count = リクエスト数の累計)'),
            'JMeter: jmeter -n -t <試験計画>.jmx -l <結果>.jtl -e -o <HTML レポートの出力先> (HTML レポートの Statistics の Throughput = 件/秒)')
    }
    if ($null -ne $aBusy -and $aBusy.N -lt 10) {
        ANeed 'CPU' 2 '定常負荷の時間が長いデータ' ('負荷中の取得が ' + $aBusy.N + ' 回しかありません。10 分以上の定常負荷で試験するか、PERF_PROC_INTERVAL を短くして取得の回数を増やしてください。') @(
            'タスク定義: environment に {"name": "PERF_PROC_INTERVAL", "value": "5"} (収集 proc = JBoss のスレッド別 CPU・CPU の待ちの取得間隔 (秒)。既定は PERF_INTERVAL = 10)',
            'JMeter: jmeter -n -t <試験計画>.jmx -l <結果>.jtl (スレッドグループの継続時間 (Duration) を 600 秒以上に)')
    }
    if ($null -ne $aFinalUnits) {
        $taskAddTxt = $(if ($null -ne $aTaskRec) { '、タスク ' + (N2 $aTaskRec[0]) + ' vCPU' + (FgPvNote $aTaskRec) } elseif ($null -ne $aTaskNeed) { '、該当する Fargate タスク構成なし (必要 ' + (N2 $aTaskNeed) + ' vCPU)' } else { '' })
        AddF $aCpuLv '詳細分析: CPU' ('推奨コア数 ' + (N2 $aFinalVcpu) + ' vCPU (コンテナの cpu ' + (N0 $aFinalUnits) + ' ユニット' + $taskAddTxt + ')。評価: ' + $aCpuV + ' (負荷中の JBoss の CPU 使用量 95% 値 ' + (N2 $aDem) + ' コア / 取り分 ' + $(if ($null -ne $aShare) { (N2 $aShare) + ' vCPU' } else { '不明' }) + ')。根拠と改善案は下の「詳細分析: CPU」。')
    } else { AddF 1 '詳細分析: CPU' ('推奨コア数を計算できません (JBoss の CPU 使用量のデータがありません)。' + $needSee) }

    # ---------- ヒープメモリ ----------
    $shJs = $SM['js']; $shJv = $SM['jvm']; $shJg = $SM['jgc']
    $aXmx = $maxHeapMB; $aXmxHow = ''
    if ($CE.Contains('jvm.MaxHeapSize')) { $aXmxHow = 'cpu_env.csv の MaxHeapSize ' + [string]$CEN['jvm.MaxHeapSize'] }
    elseif ($null -ne $aXmx -and $null -ne $shJv) { $aXmxHow = 'jboss-cli のヒープの上限' }
    elseif ($null -ne $aXmx) { $aXmxHow = 'JFR の記録' }
    if ($null -eq $aXmx -and $aFlags.ContainsKey('MaxHeapSize')) { $aXmx = SizeMB ([string]$aFlags['MaxHeapSize']); $aXmxHow = 'jvm_info.txt の MaxHeapSize' }
    $aRamPct = DN (CE 'jvm.MaxRAMPercentage'); $x = JArg '-XX:MaxRAMPercentage=([0-9.]+)'; if ($null -ne $x) { $aRamPct = DN $x }
    $aRamPctSet = ([string]$CEN['jvm.MaxRAMPercentage'] -like '*command line*') -or ($null -ne $x)
    $aXmxErg = $null
    if ([string]$CEN['jvm.MaxHeapSize'] -like '*ergonomic*') { $aXmxErg = $true }
    elseif ([string]$CEN['jvm.MaxHeapSize'] -like '*command line*') { $aXmxErg = $false }
    elseif ($aJvmArgs -ne '') { $aXmxErg = (($null -eq (JArg '(?:^|\s)-Xmx([0-9]+[kKmMgG]?)')) -and $aJvmArgs -notmatch '-XX:MaxHeapSize=') }
    $aXms = $null; $aXmsHow = ''
    $x = JArg '(?:^|\s)-Xms([0-9]+[kKmMgG]?)'
    if ($null -ne $x) { $aXms = SizeMB $x; $aXmsHow = '起動引数の -Xms' }
    elseif ($aFlags.ContainsKey('InitialHeapSize')) { $aXms = SizeMB ([string]$aFlags['InitialHeapSize']); $aXmsHow = 'jvm_info.txt の InitialHeapSize' }
    else {
        foreach ($pair in @(@($shJv, 'hc'), @($shJs, 'hc'))) { $s0 = ColStat $pair[0] $pair[1]; if ($null -ne $s0 -and ($null -eq $aXms -or $s0.Min -lt $aXms)) { $aXms = $s0.Min } }
        if ($null -ne $aXms) { $aXmsHow = '推定: ヒープの確保量 (committed) の最小値' }
    }
    $aMetaMax = $null
    $x = JArg '-XX:MaxMetaspaceSize=([0-9]+[kKmMgG]?)'
    if ($null -ne $x) { $aMetaMax = SizeMB $x }
    elseif ($aFlags.ContainsKey('MaxMetaspaceSize')) { $x = SizeMB ([string]$aFlags['MaxMetaspaceSize']); if ($null -ne $x -and $x -lt 1048576) { $aMetaMax = $x } }
    # 実測
    $aHu = ColStat $shJs 'hu'; if ($null -eq $aHu) { $aHu = ColStat $shJv 'hu' }
    $aHcMax = $null; foreach ($pair in @(@($shJv, 'hc'), @($shJs, 'hc'))) { $x = ColMax $pair[0] $pair[1]; if ($null -ne $x -and ($null -eq $aHcMax -or $x -gt $aHcMax)) { $aHcMax = $x } }
    $aOu = ColStat $shJs 'ou'
    $aMu = ColStat $shJs 'mu'; if ($null -eq $aMu) { $aMu = ColStat $SM['jh'] 'mu' }
    $aMc = ColMax $shJs 'mc'; $aNonHeap = ColMax $shJv 'nc'
    $aDirect = ColMax $shJv 'dbu'; if ($null -eq $aDirect) { $aDirect = ColMax $SM['jst'] 'dbu' }
    $aThr = $null; foreach ($pair in @(@($shJv, 'os'), @($shJv, 'lt'), @($shJs, 'thr'), @($SM['fd'], 'th'))) { $x = ColMax $pair[0] $pair[1]; if ($null -ne $x -and ($null -eq $aThr -or $x -gt $aThr)) { $aThr = $x } }
    $aRss = $null; $aRssHow = ''
    foreach ($pair in @(@($SM['fd'], 'hwm', '③FD・TCP の RSS 最大'), @($SM['fd'], 'rss', '③FD・TCP の RSS'), @($SM['jst'], 'rsp', '②JVM統計（JFR）の RSS ピーク'), @($SM['jst'], 'rss', '②JVM統計（JFR）の RSS'))) {
        if ($null -eq $aRss) { $x = ColMax $pair[0] $pair[1]; if ($null -ne $x -and $x -gt 0) { $aRss = $x; $aRssHow = $pair[2] } }
    }
    # GC (打ち切り前の raw jvm_jstat_gc 全行の増分合計と同一有効行スパンを使用。JFR があれば Full GC は GC の名前で数え直す)
    $gYn = $(if ($null -ne $jsD_ygc) { $jsD_ygc.Sum } else { $null })
    $gFn = $(if ($null -ne $jsD_fgc) { $jsD_fgc.Sum } else { $null })
    $gCn = $(if ($null -ne $jsD_cgc) { $jsD_cgc.Sum } else { $null })
    $gRate = $null
    if ($null -ne $gtEl) { $gRate = $gt / 1000.0 / $gtEl }
    $youngInterval = $null
    if ($null -ne $jsD_ygc -and $jsD_ygc.TimedSum -gt 0) { $youngInterval = $jsD_ygc.Span / $jsD_ygc.TimedSum }
    $gRateS = ColStat $shJs 'gr'; $gYa = ColStat $shJs 'ya'
    # JFR と jstat の回数は重複するため足さない。JFR の記録が一部なら jstat の全期間の増分を残す。
    $fullCount = $gFn; $gFullSys = 0.0
    if ($jfrNamed -gt 0 -and ($null -eq $gFn -or $jfrFullN -ge $gFn)) {
        $fullCount = [double]$jfrFullN; $gFullSys = [double]$jfrFullSys
    } elseif ($gFn -gt 0) {
        # jstat の LGCC に残らなかった原因を部分的な JFR が記録していることもある。重複し得るので加算はしない。
        $gFullSys = [Math]::Max([double]$jfrFullSys, [double]$PerfRpt::SystemFullGcCount($rawJs))
    }
    $gFullOther = (Z $fullCount) - $gFullSys
    # オブジェクトの割り当て速度 (MB/秒) = JFR の GC ごとのヒープの「GC 前 − 直前の GC の後」(GC と GC の間に新しく作られた量) の
    # 合計 ÷ 最初の GC から最後の GC までの時間。Young GC の回数・GC の CPU の元になる量で、1 リクエストあたりの量は処理の作りの目安
    # (G1 の並行マーキングのように、アプリと並行して動いている間に次の GC が始まった GC は、ヒープを記録した時刻が前後の GC と
    # 入れ違うため使わない。AllocTotals の 5 番目の値がその数)
    $aAlloc = $null
    if ($TB.ContainsKey('jfr_gc')) {
        # (GC の数だけの並べ替え・合計は C# で行う。PowerShell の比較関数で並べ替えると、GC が数万回の記録では数秒かかる)
        # (変数名は $AT (補助の CSV の表) と重ならないものにする。PowerShell の変数名は大文字・小文字を区別しない)
        $allocT = $PerfRpt::AllocTotals($TB['jfr_gc'])
        if ($null -ne $allocT -and $allocT[0] -ge 5) {
            $allocMb = [double]$allocT[1]; $allocSec = [double]$allocT[2]
            if ($allocSec -ge 10 -and $allocMb -gt 0) {
                $rate = $allocMb / $allocSec; $perReqKb = $null; $rpsAvg = $null
                if ($httpRequests -ge 100 -and $httpAvgRps -gt 0) { $rpsAvg = $httpAvgRps; $perReqKb = $rate * 1024.0 / $rpsAvg }
                $aAlloc = [pscustomobject]@{ Rate = $rate; Mb = $allocMb; Sec = $allocSec; N = [int]$allocT[0]; PerReqKb = $perReqKb; Rps = $rpsAvg; Dropped = $(if ($allocT.Count -gt 4) { [int]$allocT[4] } else { 0 }) }
            }
        }
    }
    # ライブデータ量 (GC で回収できないオブジェクトの量) = 期間の後半の、GC 直後のヒープ・Old 使用量の最小値。
    # 世代別の GC (G1・Parallel・Serial) で期間中に Old の回収 (G1 の並行マーキング・Full GC) が無いときは、Young GC は Old を
    # 回収しないため、GC 直後のヒープにも回収前の古いオブジェクトが残る。jstat・JFR のどちらから求めるときも上限として扱う
    # (jstat の CGC は並行マーキングの回数ではなく、その中の停止 (G1 の Remark・Cleanup。1 回の並行マーキングで 2 回) の回数)
    $trJ = Trough $shJg 'ha' $jfrAfter; $trS = Trough $shJs 'ou'
    $oldCol = (($gCn + $gFn) -gt 0) -or ($jfrConcN + $jfrFullN -gt 0)
    $genGc = $jfrGen -or $isG1 -or ($aGcName -in @('G1', 'Parallel', 'Serial'))
    $oldParts = @()
    if ($jfrConcN -gt 0) { $oldParts += '並行マーキング ' + (N0 $jfrConcN) + ' 回 (JFR)' } elseif ($gCn -gt 0) { $oldParts += 'Concurrent GC の停止 (G1 の Remark・Cleanup) ' + (N0 $gCn) + ' 回' }
    if ($fullCount -gt 0) { $oldParts += 'Full GC ' + (N0 $fullCount) + ' 回' }
    $oldTxt = $oldParts -join '・'
    $aLive = $null; $aLiveUp = $null; $aLiveHow = ''; $aTr = $null
    if ($null -ne $trJ -and ($oldCol -or -not $genGc)) { $aLive = $trJ.Late; $aTr = $trJ; $aLiveHow = 'GC 直後のヒープの、期間の後半 3 分の 1 での最小値 (②GC（JFR）' + $(if ($oldTxt -ne '') { '。期間中に Old の回収 (' + $oldTxt + ') あり' } else { '' }) + ')' }
    elseif ($null -ne $trS -and $oldCol) { $aLive = $trS.Late; $aTr = $trS; $aLiveHow = 'Old 使用量の、期間の後半 3 分の 1 での最小値 (②ヒープ・GC（jstat）。期間中に Old の回収 (' + $oldTxt + ') あり)' }
    elseif ($null -ne $trJ) { $aLiveUp = $trJ.Max; $aTr = $trJ; $aLiveHow = '期間中に Old の回収 (並行マーキング・Full GC) が無かったため、GC 直後のヒープの最大値を上限として扱いました (Young GC は Old を回収しないため、GC 直後の値にも回収前の古いオブジェクトが含まれます。実際のライブデータ量はこれ以下)' }
    elseif ($null -ne $trS) { $aLiveUp = $trS.Max; $aTr = $trS; $aLiveHow = '期間中に Old の回収 (並行マーキング・Full GC) が無かったため、Old 使用量の最大値を上限として扱いました (実際のライブデータ量はこれ以下)' }
    $aGrow = $null
    if ($null -ne $aLive -and $null -ne $aXmx) { $dg = $aTr.Late - $aTr.Early; if ($dg -ge $aXmx * 0.1 -and $dg -ge $aTr.Early * 0.2) { $aGrow = $dg } }
    # 評価と推奨の最大ヒープ (ライブデータ量の 3〜4 倍が目安)
    $aHeapV = ''; $aHeapLv = 0; $aRecHeap = $null; $liveR = $null; $upR = $null
    $hvWhy = New-Object System.Collections.Generic.List[string]
    if ($null -ne $aXmx -and $aXmx -gt 0 -and ($null -ne $shJs -or $null -ne $shJg)) {
        if ($null -ne $aLive) { $liveR = $aLive / $aXmx }
        if ($null -ne $aLiveUp) { $upR = $aLiveUp / $aXmx }
        $short = New-Object System.Collections.Generic.List[string]; $tight = New-Object System.Collections.Generic.List[string]
        if ($gFullOther -gt 0) { $short.Add('Full GC が ' + (N0 $gFullOther) + ' 回 (System.gc() 以外)') }
        if ($null -ne $liveR -and $liveR -ge 0.5) { $short.Add('ライブデータ量が最大ヒープの ' + (P0 $liveR)) }
        elseif ($null -ne $liveR -and $liveR -ge 0.35) { $tight.Add('ライブデータ量が最大ヒープの ' + (P0 $liveR) + ' (目安 25〜33% 以下)') }
        if ($null -ne $gRate -and $gRate -ge 0.05) { $short.Add('GC 時間率 ' + (P1 $gRate)) }
        elseif ($null -ne $gRate -and $gRate -ge 0.02) { $tight.Add('GC 時間率 ' + (P1 $gRate) + ' (目安 2% 未満)') }
        if ($null -ne $haS -and $haS.P95 / $aXmx -ge 0.85) { $short.Add('GC 直後のヒープが 95% 値で最大ヒープの ' + (P0 ($haS.P95 / $aXmx))) }
        if ($short.Count -gt 0) {
            $aHeapV = '不足'; $aHeapLv = 2; foreach ($s in $short) { $hvWhy.Add($s) }
            $aRecHeap = RUp ($aXmx * 1.5) 256; if ($null -ne $aLive) { $aRecHeap = [Math]::Max($aRecHeap, (RUp ($aLive * 3.5) 256)) }
        } elseif ($tight.Count -gt 0) {
            $aHeapV = '余裕が少ない'; $aHeapLv = 1; foreach ($s in $tight) { $hvWhy.Add($s) }
            $aRecHeap = RUp ($aXmx * 1.25) 256; if ($null -ne $aLive) { $aRecHeap = [Math]::Max($aRecHeap, (RUp ($aLive * 3.5) 256)) }
        } elseif ($null -ne $liveR -and $liveR -lt 0.12 -and ($null -eq $gRate -or $gRate -lt 0.01) -and $aXmx -ge 1024 -and [Math]::Max(512.0, (RUp ($aLive * 4) 256)) -lt $aXmx) {
            $aHeapV = '大きめ (減らせる)'; $aHeapLv = 1; $aRecHeap = [Math]::Max(512.0, (RUp ($aLive * 4) 256))
            $hvWhy.Add('ライブデータ量が最大ヒープの ' + (P0 $liveR) + $(if ($null -ne $gRate) { ' しかなく、GC 時間率も ' + (P1 $gRate) + ' です' } else { ' しかありません' }))
        } else {
            $aHeapV = '適正'; $aHeapLv = 0; $aRecHeap = $aXmx
            if ($null -ne $liveR) { $hvWhy.Add('ライブデータ量は最大ヒープの ' + (P0 $liveR)) } elseif ($null -ne $upR) { $hvWhy.Add('Old は最大ヒープの ' + (P0 $upR) + ' までしか増えていません') }
            if ($null -ne $gRate) { $hvWhy.Add('GC 時間率 ' + (P1 $gRate)) }
            if ($null -ne $fullCount) { $hvWhy.Add('Full GC (System.gc() 以外) 0 回') }
        }
    }
    # JVM 全体のメモリ (RSS の実測、無ければ ヒープ + 非ヒープ + スレッド + GC の管理領域 + ダイレクトバッファ + その他 の推定)
    $aFoot = $null; $aFootHow = ''; $aNonPart = $null
    if ($null -ne $aXmx) {
        $nh = $aNonHeap; $nhHow = '非ヒープの確保量の最大 (メタスペース・コードキャッシュなど。①JVM（CLI）)'
        if ($null -eq $nh -and $null -ne $aMc) { $nh = $aMc + 64; $nhHow = 'メタスペースの容量 + コードキャッシュ 64 MB の推定' }
        if ($null -eq $nh) { $nh = 256.0; $nhHow = '推定' }
        $thMB = 100.0; if ($null -ne $aThr) { $thMB = $aThr * 0.5 }
        $gcMB = $aXmx * 0.05; $dirMB = Z $aDirect; $othMB = 64.0
        if ($null -ne $aRss) {
            $grow2 = 0.0; if ($null -ne $aHcMax) { $grow2 = [Math]::Max(0.0, $aXmx - $aHcMax) }
            $aFoot = $aRss + $grow2
            $aFootHow = '実測の RSS ' + (N0 $aRss) + ' MB (' + $aRssHow + ')' + $(if ($grow2 -gt 0) { ' + ヒープを最大まで確保したときの増加分 ' + (N0 $grow2) + ' MB' } else { '' })
        } else {
            $aFoot = $aXmx + $nh + $thMB + $gcMB + $dirMB + $othMB
            $aFootHow = '推定: 最大ヒープ ' + (N0 $aXmx) + ' + 非ヒープ ' + (N0 $nh) + ' (' + $nhHow + ') + スレッドのスタック ' + (N0 $thMB) + ' (' + $(if ($null -ne $aThr) { (N0 $aThr) + ' スレッド × 0.5' } else { '推定' }) + ') + GC の管理領域 ' + (N0 $gcMB) + ' (ヒープの 5%) + ダイレクトバッファ ' + (N0 $dirMB) + ' + その他 ' + (N0 $othMB) + ' MB'
        }
        $aNonPart = $aFoot - $aXmx
    }
    $aMemLim = DN (CE 'ecs.container_memory_mib'); if ($null -eq $aMemLim) { $aMemLim = DN (M 'ecs.container.Limits.Memory') }
    $aMemHow = 'コンテナ定義の memory'
    if ($null -eq $aMemLim -or $aMemLim -le 0) {
        $aMemLim = $null
        if ($null -ne $aTaskMem -and $aTaskMem -gt 0) {
            if ($null -ne $aOthersMem -and $aOthersMem -gt 0 -and $aOthersMem -lt $aTaskMem) { $aMemLim = $aTaskMem - $aOthersMem; $aMemHow = 'タスクの memory ' + (N0 $aTaskMem) + ' MiB − ほかのコンテナの memory ' + (N0 $aOthersMem) + ' MiB' }
            else { $aMemLim = $aTaskMem; $aMemHow = 'タスクの memory (コンテナの memory が未指定のため、ほかのコンテナと共有)' }
        }
    }
    $aFootR = $null; if ($null -ne $aFoot -and $null -ne $aMemLim -and $aMemLim -gt 0) { $aFootR = $aFoot / $aMemLim }
    $aHeapAllowed = $null; if ($null -ne $aNonPart -and $null -ne $aMemLim) { $aHeapAllowed = RDn ($aMemLim * 0.9 - $aNonPart) 128 }
    $aMemV = ''; $aMemLv = 0
    if ($null -ne $aFootR) {
        if ($aFootR -ge 1.0) { $aMemV = '上限を超える危険'; $aMemLv = 3 }
        elseif ($aFootR -ge 0.9) { $aMemV = '余裕が少ない'; $aMemLv = 2 }
        elseif ($aFootR -lt 0.5) { $aMemV = '余裕あり' }
        else { $aMemV = '上限の 90% 以内' }
    }
    $aXmxRec = $aRecHeap; $aMemRec = $null
    if ($null -ne $aXmxRec -and $null -ne $aHeapAllowed -and $aXmxRec -gt $aHeapAllowed) { $aMemRec = RUp (($aXmxRec + $aNonPart) / 0.9) 512 }
    $lvH = [Math]::Max($aHeapLv, $aMemLv)
    $vt = $aHeapV
    if ($aMemLv -ge 2) { $vt = $(if ($vt -ne '' -and $vt -ne '適正') { $vt + '・' } else { '' }) + 'メモリ全体が' + $aMemV }
    if ($vt -eq '') { $vt = '判断できません' }
    if ($null -ne $aXmx) {
        $qt = @('最大ヒープ ' + (N0 $aXmx) + ' MB (' + $aXmxHow + ')')
        if ($null -ne $aXms) { $qt += '初期ヒープ ' + (N0 $aXms) + ' MB (' + $aXmsHow + ')' }
        if ($aGcName -ne '') { $qt += 'GC: ' + $aGcName }
        if ($null -ne $aMetaMax) { $qt += 'メタスペースの上限 ' + (N0 $aMetaMax) + ' MB' } elseif ($aFlags.Count -gt 0) { $qt += 'メタスペースの上限: 指定なし' }
        if ($null -ne $aMemLim) { $qt += 'コンテナのメモリ ' + (N0 $aMemLim) + ' MiB (' + $aMemHow + ')' }
        if ($aXmxErg -eq $true) { $qt += '-Xmx の指定が無く、JVM がメモリの ' + $(if ($null -ne $aRamPct) { (N0 $aRamPct) + '%' } else { '25% (既定)' }) + ' (MaxRAMPercentage) から最大ヒープを決めています' }
        ARow $AnaHeap '現在の設定' ('最大 ' + (N0 $aXmx) + ' MB' + $(if ($null -ne $aXms) { '・初期 ' + (N0 $aXms) + ' MB' } else { '' })) (($qt -join '。') + '。')
        if ($null -ne $aHu -or $null -ne $aOu) {
            $qt = @()
            if ($null -ne $aHu) { $qt += 'ヒープ使用量 (Eden を含む) 最大 ' + (N0 $aHu.Max) + ' MB・平均 ' + (N0 $aHu.Avg) + ' MB' }
            if ($null -ne $aOu) { $qt += 'Old 使用量 最大 ' + (N0 $aOu.Max) + ' MB' }
            if ($null -ne $aHcMax) { $qt += '確保量 (committed) 最大 ' + (N0 $aHcMax) + ' MB' }
            if ($null -ne $aMu) { $qt += 'メタスペース 最大 ' + (N0 $aMu.Max) + ' MB' + $(if ($null -ne $aMetaMax -and $aMetaMax -gt 0) { ' (上限の ' + (P0 ($aMu.Max / $aMetaMax)) + ')' } else { '' }) }
            $c2 = $(if ($null -ne $aHu) { '最大 ' + (N0 $aHu.Max) + ' MB (' + (P0 ($aHu.Max / $aXmx)) + ')' } else { 'Old 最大 ' + (N0 $aOu.Max) + ' MB' })
            ARow $AnaHeap 'ヒープ使用量' $c2 (($qt -join '。') + '。ヒープは空きがある限り使ってから GC するため、使用量の最大が大きいこと自体は問題ではありません。判断には GC 直後の値 (ライブデータ量) を使います。')
        }
        if ($null -ne $shJs) {
            $qt = @()
            $qt += 'Young GC ' + (N0 $gYn) + ' 回 (' + $(if ($null -ne $yaAll) { $(if ($null -ne $youngInterval) { '平均 ' + (N1 $youngInterval) + ' 秒に 1 回、' } else { '' }) + '平均停止 ' + (N1 $yaAll) + ' ms' } else { '平均停止 －' }) + $(if ($null -ne $gYa) { '・区間の最大 ' + (N1 $gYa.Max) + ' ms' } else { '' }) + ')'
            $qt += 'Full GC ' + (N0 $fullCount) + ' 回' + $(if ($gFullSys -gt 0) { ' (うち System.gc() ' + (N0 $gFullSys) + ' 回)' } else { '' })
            # (jstat の CGC は並行マーキングの中の停止 (G1 の Remark・Cleanup) の回数で、並行マーキングの回数ではない。JFR があれば並行マーキングの回数も書く)
            if ($aGcName -eq 'G1' -or $gCn -gt 0) { $qt += 'Concurrent GC の停止 (G1 の並行マーキングの Remark・Cleanup) ' + (N0 $gCn) + ' 回' + $(if ($jfrConcN -gt 0) { '・並行マーキング ' + (N0 $jfrConcN) + ' 回 (JFR)' } else { '' }) }
            if ($null -ne $gRate) { $qt += 'GC 時間率 (期間全体) ' + (P1 $gRate) + $(if ($null -ne $gRateS) { '・区間の最大 ' + (P1 $gRateS.Max) } else { '' }) }
            if ($null -ne $gLp) { $qt += 'JFR の GC の最長停止 ' + (N0 $gLp.Max) + ' ms' }
            ARow $AnaHeap 'GC' ('GC 時間率 ' + $(if ($null -ne $gRate) { P1 $gRate } else { '－' }) + '・Full GC ' + (N0 $fullCount) + ' 回') (($qt -join '。') + '。目安: GC 時間率 2% 未満・Full GC 0 回。')
        }
        if ($null -ne $aAlloc) {
            $t11 = 'JFR の GC の記録 (GC ' + (N0 $aAlloc.N) + ' 回) から、GC と GC の間に新しく作られたオブジェクトの量 (GC 前のヒープ − 直前の GC 後のヒープ) の合計 ' + (N0 $aAlloc.Mb) + ' MB ÷ ' + (N0 $aAlloc.Sec) + ' 秒。'
            if ($aAlloc.Dropped -gt 0) { $t11 += 'G1 の並行マーキング (G1Old) のように、アプリと並行して動いている間に次の GC が始まった GC ' + (N0 $aAlloc.Dropped) + ' 回は除いています (GC 前のヒープを開始時、GC 後のヒープを終了時に記録するため、間に起きた GC と順序が入れ違います)。' }
            if ($null -ne $aAlloc.PerReqKb) { $t11 += '1 リクエストあたり約 ' + $(if ($aAlloc.PerReqKb -ge 1024) { (N1 ($aAlloc.PerReqKb / 1024.0)) + ' MB' } else { (N0 $aAlloc.PerReqKb) + ' KB' }) + ' (平均 ' + (N1 $aAlloc.Rps) + ' 件/秒)。' }
            if ($null -ne $youngInterval) { $t11 += 'Young GC は平均 ' + (N1 $youngInterval) + ' 秒に 1 回です。' }
            $t11 += '割り当てが多いほど Young GC が増え、GC の CPU も増えます。ヒープを広げると GC の回数は減りますが、割り当ての量そのものは減りません。大きな文字列の連結・不要なコピー・大量の一時オブジェクト (ログの文字列の組み立てなど) を減らすと、GC の負担を根本から下げられます (JFR の jdk.ObjectAllocationSample を JDK Mission Control で見ると、割り当ての多い場所が分かります)。'
            ARow $AnaHeap '割り当て速度' ('約 ' + (N0 $aAlloc.Rate) + ' MB/秒' + $(if ($null -ne $aAlloc.PerReqKb) { '・' + $(if ($aAlloc.PerReqKb -ge 1024) { (N1 ($aAlloc.PerReqKb / 1024.0)) + ' MB' } else { (N0 $aAlloc.PerReqKb) + ' KB' }) + ' / リクエスト' } else { '' })) $t11
        }
        if ($null -ne $aLive -or $null -ne $aLiveUp) {
            $lb = $aLive; if ($null -eq $lb) { $lb = $aLiveUp }
            $c3 = $(if ($null -ne $aLive) { '約 ' + (N0 $aLive) + ' MB (最大ヒープの ' + (P0 $liveR) + ')' } else { (N0 $aLiveUp) + ' MB 以下 (' + (P0 $upR) + ' 以下)' })
            $t7 = $aLiveHow + '。最大ヒープの目安はライブデータ量の 3〜4 倍 (' + (N0 (RUp ($lb * 3) 128)) + '〜' + (N0 (RUp ($lb * 4) 128)) + ' MB) です。'
            if ($null -ne $aLive) { $t7 += '期間の前半の最小 ' + (N0 $aTr.Early) + ' MB → 後半の最小 ' + (N0 $aTr.Late) + ' MB' + $(if ($null -ne $aGrow) { ' (' + (N0 $aGrow) + ' MB 増加。メモリリークの可能性があります)' } else { '' }) + '。' }
            ARow $AnaHeap 'ライブデータ量' $c3 $t7
        }
        if ($null -ne $aFoot) {
            $c4 = $(if ($null -ne $aFootR) { '約 ' + (N0 $aFoot) + ' / ' + (N0 $aMemLim) + ' MiB (' + (P0 $aFootR) + ')' } else { '約 ' + (N0 $aFoot) + ' MB (上限は不明)' })
            $t8 = $aFootHow + '。'
            if ($null -ne $aFootR) { $t8 += 'コンテナのメモリ上限 ' + (N0 $aMemLim) + ' MiB に対して ' + (P0 $aFootR) + ' (' + $aMemV + ')。上限を超えるとコンテナは OOM で強制終了されます (終了コード 137)。目安は上限の 90% 以内です。' + $(if ($null -ne $aHeapAllowed -and $aHeapAllowed -gt 0) { 'このコンテナのメモリで設定できる最大ヒープの目安は約 ' + (N0 $aHeapAllowed) + ' MB です。' } else { '' }) }
            ARow $AnaHeap 'メモリ全体' $c4 $t8
        }
        ARow $AnaHeap '評価' @{ V = $vt; F = (SevF $lvH) } ($(if ($hvWhy.Count -gt 0) { ($hvWhy.ToArray() -join '・') + '。' } else { '' }) + '目安: ライブデータ量が最大ヒープの 25〜33% 以下・GC 時間率 2% 未満・Full GC 0 回・JVM 全体のメモリがコンテナの上限の 90% 以内。')
        if ($null -ne $aXmxRec) {
            $xr = [int]$aXmxRec
            $c5 = '-Xms' + $xr + 'm -Xmx' + $xr + 'm' + $(if ($null -ne $aMemRec) { '・memory ' + (N0 $aMemRec) + ' MiB' } else { '' })
            $t9 = $(if ([Math]::Abs($aXmxRec - $aXmx) -ge 1) { '最大ヒープを ' + (N0 $aXmx) + ' → ' + $xr + ' MB にします。' } else { '最大ヒープは現在の ' + $xr + ' MB のままで足ります。' })
            $t9 += '-Xms・-Xmx は standalone.conf の JBOSS_JAVA_SIZING (または JAVA_OPTS) の値を変更します (PREPEND_JAVA_OPTS に書くと、後ろに付く standalone.conf の -Xmx が優先されます)。'
            ARow $AnaHeap '推奨設定' $c5 $t9
        }
        $impH = 0
        if ($null -ne $aXmxRec -and $aXmxRec -gt $aXmx + 1) {
            ARow $AnaHeap '改善案' ('最大ヒープを ' + [int]$aXmxRec + ' MB に') ($(if ($hvWhy.Count -gt 0) { ($hvWhy.ToArray() -join '・') + ' のため、' } else { '' }) + $(if ($null -ne $aLive) { 'ライブデータ量 (約 ' + (N0 $aLive) + ' MB) の 3〜4 倍を目安に' } else { '現在の 1.25〜1.5 倍を目安に' }) + '最大ヒープを増やします。変更後は GC 時間率・Full GC・GC 直後のヒープが目安に収まるかを確認してください。'); $impH++
        } elseif ($null -ne $aXmxRec -and $aXmxRec -lt $aXmx - 1) {
            ARow $AnaHeap '改善案' ('最大ヒープを ' + [int]$aXmxRec + ' MB に減らせます') ('ライブデータ量 (約 ' + (N0 $aLive) + ' MB) に対してヒープが大きく、GC にも余裕があります。減らした分のメモリは、コンテナの memory の削減 (コスト) やほかの用途に回せます。減らしすぎると GC が増えるため、ライブデータ量の 4 倍以上を保ってください。'); $impH++
        }
        if ($null -ne $aXms -and $null -ne $aXmxRec -and $aXms -lt $aXmxRec * 0.9) { ARow $AnaHeap '改善案' '-Xms を -Xmx と同じ値に' ('初期ヒープが ' + (N0 $aXms) + ' MB (' + $aXmsHow + ') で、最大まで必要に応じて広げています。コンテナではメモリの上限が決まっているため、最初から最大まで確保 (-Xms = -Xmx) すると、ヒープを広げる・縮めるための GC と、負荷の立ち上がりの遅れが無くなります。'); $impH++ }
        if ($null -ne $aMemRec) {
            $t10 = '最大ヒープ ' + [int]$aXmxRec + ' MB + ヒープ以外 約 ' + (N0 $aNonPart) + ' MB を、メモリ上限の 90% 以内に収めるための値です (現在 ' + (N0 $aMemLim) + ' MiB)。'
            if ($null -ne $aOthersMem -and $null -ne $aTaskMem) {
                $tmNeed = $aMemRec + $aOthersMem
                if ($tmNeed -gt $aTaskMem) {
                    $tmUp = RUp $tmNeed 1024
                    $memNote = ''
                    $curFg = $(if ($null -ne $aTaskCpu) { FgPick $aTaskCpu } else { $null })
                    $memMatch = FgMatch $(if ($null -ne $aTaskCpu) { [double]$aTaskCpu } else { 0.25 }) $tmUp
                    if ($null -eq $memMatch) {
                        $memNote = ' (該当する Fargate タスク構成なし: 上限 32 vCPU / 249,856 MiB を超過。タスク分割を検討)'
                    } elseif ($null -ne $curFg -and $tmUp -gt [double]$curFg[2]) {
                        $memNote = ' (Fargate では ' + (N2 $memMatch.Vcpu) + ' vCPU / ' + (N0 $memMatch.Mem) + ' MiB 以上のタスクが必要' + (FgPvNote $memMatch.Row) + ')'
                    } elseif ($memMatch.Mem -gt $tmUp + 0.5) {
                        $memNote = ' (Fargate の有効刻みでは ' + (N0 $memMatch.Mem) + ' MiB 以上' + (FgPvNote $memMatch.Row) + ')'
                    }
                    $t10 += 'タスクの memory も、ほかのコンテナの ' + (N0 $aOthersMem) + ' MiB と合わせて ' + (N0 $tmUp) + ' MiB 以上にします' + $memNote + '。'
                }
            } else { $t10 += 'タスクの memory も、ほかのコンテナの memory との合計以上にします。' }
            ARow $AnaHeap '改善案' ('コンテナの memory を ' + (N0 $aMemRec) + ' MiB に') $t10; $impH++
        }
        if ($aXmxErg -eq $true -and -not $aRamPctSet) { ARow $AnaHeap '改善案' '-Xmx を明示' ('-Xmx が指定されておらず、JVM がメモリの ' + $(if ($null -ne $aRamPct) { (N0 $aRamPct) + '%' } else { '25%' }) + ' (MaxRAMPercentage の既定値) から最大ヒープを決めています。コンテナのメモリに合わせて -Xmx (または -XX:MaxRAMPercentage=60〜70) を指定してください。'); $impH++ }
        if ($null -ne $aGrow) { ARow $AnaHeap '改善案' 'メモリリークの確認' ('期間の前半と後半で、GC 直後のヒープ (ライブデータ量) が ' + (N0 $aGrow) + ' MB 増えています。キャッシュが温まる途中の増加か、リークかを区別するため、より長い試験で GC 直後の値が頭打ちになるかを確認し、jcmd <pid> GC.class_histogram を負荷の前後で比べてください (増えたクラスが分かります)。'); $impH++ }
        if ($gFullSys -gt 0) { ARow $AnaHeap '改善案' 'System.gc() の呼び出しを抑える' ('System.gc() による Full GC が ' + (N0 $gFullSys) + ' 回ありました。呼び出し元 (アプリ・ライブラリ・RMI の分散 GC) を確認するか、-XX:+ExplicitGCInvokesConcurrent で並行 GC に置き換えてください。'); $impH++ }
        if ($null -ne $aMu -and $null -ne $aMetaMax -and $aMetaMax -gt 0 -and $aMu.Max -ge $aMetaMax * 0.8) { ARow $AnaHeap '改善案' '-XX:MaxMetaspaceSize を増やす' ('メタスペースが上限 ' + (N0 $aMetaMax) + ' MB の ' + (P0 ($aMu.Max / $aMetaMax)) + ' まで使われています。上限に達すると Full GC・OutOfMemoryError: Metaspace になります。デプロイするアプリが多い・再デプロイを繰り返す場合は上限を増やしてください。'); $impH++ }
        if ($impH -eq 0) { ARow $AnaHeap '改善案' '現在の設定を維持' 'ヒープの大きさ・GC・メモリ全体に問題はありません。' }
        $qcr = @(); $qcl = '高'
        if ($null -eq $shJs -and $null -eq $shJg) { $qcl = '低'; $qcr += 'GC のデータ (jstat・JFR) がありません' }
        elseif ($null -eq $shJg) { $qcl = '中'; $qcr += 'GC ごとのデータ (JFR) が無く、ライブデータ量を jstat の取得間隔ごとの値から推定しています' }
        if ($null -ne $aLiveUp) { $qcl = '中'; $qcr += 'Old の回収が期間中に無く、ライブデータ量は上限しか分かりません' }
        if ($null -eq $aRss) { if ($qcl -eq '高') { $qcl = '中' }; $qcr += 'JBoss のメモリ (RSS) を実測できていないため、メモリ全体は推定です' }
        if ($null -eq $aMemLim) { $qcl = '低'; $qcr += 'コンテナのメモリの上限が分かりません' }
        ARow $AnaHeap '判断の確度' $qcl $(if ($qcr.Count -gt 0) { ($qcr -join '。') + '。' + $needHint } else { '判断に必要なデータがそろっています。' })
        AddF $lvH '詳細分析: ヒープ' ('評価: ' + $vt + '。推奨 ' + $(if ($null -ne $aXmxRec) { '-Xms' + [int]$aXmxRec + 'm -Xmx' + [int]$aXmxRec + 'm' } else { '－' }) + $(if ($null -ne $aMemRec) { '・コンテナの memory ' + (N0 $aMemRec) + ' MiB' } else { '' }) + ' (現在 最大 ' + (N0 $aXmx) + ' MB' + $(if ($null -ne $aLive) { '・ライブデータ量 約 ' + (N0 $aLive) + ' MB' } else { '' }) + $(if ($null -ne $gRate) { '・GC 時間率 ' + (P1 $gRate) } else { '' }) + ')。根拠と改善案は下の「詳細分析: ヒープメモリ」。')
    } else {
        ARow $AnaHeap '評価' @{ V = '判断できません'; F = 'sevl' } '最大ヒープが分かりません (jboss-cli のヒープの上限・cpu_env.csv の MaxHeapSize・jvm_info.txt がありません)。'
        AddF 1 '詳細分析: ヒープ' ('ヒープの設定を判断できません (最大ヒープが分かりません)。' + $needSee)
        if ($null -ne $shJs) {
            ANeed 'ヒープ' 3 'cli_jvm.csv（① JVM のヒープの上限）・cpu_env.csv・jvm_info.txt のどれか' '最大ヒープが分かり、jstat の使用量・GC と比べてヒープの設定を判断できます。' @(
                'コンテナ内: jcmd <PID> VM.flags (-XX:MaxHeapSize= が最大ヒープ、単位はバイト)',
                ('コンテナ内: ' + $cliCmd + '"/core-service=platform-mbean/type=memory:read-attribute(name=heap-memory-usage)" (max = 最大ヒープ)'),
                'タスク定義: PERF_COLLECTORS に cli・jcmd を含める (cli_jvm.csv・cpu_env.csv・jvm_info.txt を書きます。既定で含まれます)')
        } else {
            ANeed 'ヒープ' 3 'cli_jvm.csv（① JVM のヒープ）・jvm_jstat_gc.csv（② ヒープ・GC）' 'ヒープの上限・使用量・GC の回数と時間が分かり、ヒープの設定を判断できます。' @(
                'タスク定義: PERF_COLLECTORS に cli・jstat を含める (既定で含まれます)',
                'コンテナ内 (その場の確認): jstat -gc <PID> 5000 12 (5 秒間隔で 12 回。jstat が無いときは java -m jdk.jcmd/sun.tools.jstat.Jstat -gc <PID> 5000 12)',
                'コンテナ内 (その場の確認): jcmd <PID> GC.heap_info')
        }
    }
    if ($null -eq $shJg) {
        ANeed 'ヒープ' $(if ($null -eq $shJs) { 3 } else { 2 }) 'jfr_gc.csv（② GC（JFR））' 'GC ごとの停止時間と GC 直後のヒープが分かり、ライブデータ量 (最大ヒープを決める基準) を正確に求められます (jstat は取得間隔ごとの値のため推定になります)。JFR の記録 (PERF_JFR=true、既定) を perf-metrics.sh jfr-csv (または pack) で CSV にして集めるか、このスクリプトに -ConvertJfr を付けてください。' @(
            'コンテナ内 (試験の後): perf-metrics.sh jfr-csv (<perf>/jfr/ の記録から jfr_gc.csv などを作成。perf-metrics.sh pack でも実行されます)',
            'PC: .\New-PerfMetricsReport.ps1 <入力> -ConvertJfr (入力に perf/jfr/ を含める。PC の JDK 17 以降で変換し、java.exe は -JavaPath で指定できます)',
            'コンテナ内 (記録中の JFR を書き出す): perf-metrics.sh jfr-dump (<perf>/jfr/dump/ に .jfr を保存)')
    }
    if ($null -ne $aLiveUp) {
        ANeed 'ヒープ' 2 '負荷の後のライブデータ量（jcmd <pid> GC.class_histogram）' '期間中に Old の回収が無く、ライブデータ量は上限しか分かりません。試験の終了後に jcmd <pid> GC.class_histogram を 1 回実行すると (Full GC を伴うため負荷の後に)、生きているオブジェクトの合計とクラス別の内訳が分かります (今の perf-metrics.sh では取得していない項目です)。' @(
            'コンテナ内 (試験の後に 1 回だけ): jcmd <PID> GC.class_histogram > <perf>/class_histogram.txt (最後の Total 行 = 生きているオブジェクトの合計 (バイト)。Full GC を伴います)')
    }
    if ($null -ne $aXmx -and $null -eq $aRss) {
        ANeed 'ヒープ' 2 'os_jboss_proc.csv（③ FD・TCP の RSS）または Container Insights の MemoryUtilized' 'JBoss が実際に使っているメモリ (RSS) が分かり、コンテナのメモリ上限までの余裕を推定ではなく実測で判断できます。' @(
            'タスク定義: PERF_COLLECTORS に proc を含める (既定で含まれます。os_jboss_proc.csv に RSS を書きます)',
            'コンテナ内 (その場の確認): grep -E "VmRSS|VmHWM" /proc/<PID>/status (VmRSS = 今の RSS、VmHWM = 最大)',
            'CloudWatch Logs Insights (ロググループ /aws/ecs/containerinsights/<クラスター>/performance): fields @timestamp, ContainerName, MemoryUtilized | filter Type = "Container" and TaskId = "<タスク ID>" | sort @timestamp')
    }
    if ($aFlags.Count -eq 0 -and -not $AT.ContainsKey('cpu_env')) {
        ANeed 'ヒープ' 1 'jvm_info.txt（起動引数・VM.flags）' '-Xms・-Xmx・MaxMetaspaceSize・GC の種類など、起動時の設定が分かります (今は初期ヒープ・GC の選ばれ方が推定です)。' @(
            'タスク定義: PERF_COLLECTORS に jcmd を含める (JVM の起動後に <perf>/jvm_info.txt を書きます。既定で含まれます)',
            'コンテナ内 (手動で作る): { echo "# jcmd VM.version"; jcmd <PID> VM.version; echo "# jcmd VM.command_line"; jcmd <PID> VM.command_line; echo "# jcmd VM.flags"; jcmd <PID> VM.flags; } > <perf>/jvm_info.txt')
    }
    if ($null -ne $aFootR -and $aFootR -ge 0.8 -and -not $TB.ContainsKey('jvm_nmt')) {
        ANeed 'ヒープ' $(if ($aFootR -ge 0.9) { 3 } else { 2 }) 'jvm_nmt.csv（PERF_NMT=summary）' 'メモリの上限に近いため、ヒープ以外 (スレッド・コードキャッシュ・GC・ダイレクトバッファなど) の内訳が必要です。NMT は JVM が数 % 重くなるため、確認の試験でだけ有効にしてください。' @(
            'タスク定義: environment に {"name": "PERF_NMT", "value": "summary"} (JBoss を -XX:NativeMemoryTracking=summary 付きで起動し、<perf>/jvm_nmt.csv を書きます)',
            'コンテナ内 (その場の確認。NMT が有効な JVM のみ): jcmd <PID> VM.native_memory summary scale=MB')
    }
    if ($null -ne $aXmx -and $null -eq $aMemLim) {
        ANeed 'ヒープ' 3 'コンテナ・タスクの memory（perf_meta.csv の ECS タスクメタデータ）' 'メモリの上限が分からないため、ヒープを増やせる余地を判断できません。' @(
            'コンテナ内: curl -s ${ECS_CONTAINER_METADATA_URI_V4}/task (Limits.Memory = タスクの memory、Containers の Limits.Memory = コンテナの memory、MiB。perf-metrics.sh は起動時に perf_meta.csv に書きます)',
            'AWS CLI: aws ecs describe-task-definition --task-definition <ファミリー>:<リビジョン> --query "taskDefinition.{memory: memory, containers: containerDefinitions[].{name: name, memory: memory, reservation: memoryReservation}}"')
    }

    # ---------- DB 接続プール ----------
    $dsCapText = ''; $dsCliIm = ''
    $shD = $SM['ds']; $rawD = $TB['cli_datasource']
    $ioMax = $null
    if ($null -ne $SM['iow'] -and -not $SM['iow'].Truncated) {
        foreach ($worker in $SM['iow'].Groups) {
            $limit = ColLast $SM['iow'] 'mp' $worker
            if ($limit -le 0) { $ioMax = $null; break }
            $ioMax += $limit
        }
    }
    $eeMax = 0.0; if ($null -ne $SM['tp']) { foreach ($g in $SM['tp'].Groups) { $eeMax += (Z (ColLast $SM['tp'] 'mx' $g)) } }
    $arLast = ColLast $SM['jvm'] 'ar'
    $unusedDs = New-Object System.Collections.Generic.List[string]
    $dgDsList = New-Object System.Collections.Generic.List[object]
    if ($null -eq $shD) {
        ANeed 'DB 接続プール' 3 'cli_datasource.csv（① DB 接続プール）' '接続プールの使用数・待ち・取得時間が無いため、接続数の設定を判断できません。' @(
            'タスク定義: PERF_COLLECTORS に cli を含め、PERF_ENABLE_STATISTICS=true (既定)',
            ('コンテナ内 (その場の確認): ' + $cliCmd + '"/subsystem=datasources/data-source=*/statistics=pool:read-resource(include-runtime=true)" (XA データソースは xa-data-source=*)'))
    } else {
        function DsAttr([string]$name, [string]$kind, [string]$col) {
            if ($null -eq $rawD -or -not $rawD.I.ContainsKey($col)) { return '' }
            $last = ''
            foreach ($r in $rawD.Rows) {
                if ($PerfRpt::G($rawD, $r, 'ds_name') -ne $name) { continue }
                if ($PerfRpt::G($rawD, $r, 'ds_type') -ne $kind) { continue }
                $v = [string]$PerfRpt::G($rawD, $r, $col)
                if ($v -ne '') { $last = $v }
            }
            return $last
        }
        foreach ($d in $dsSum) {
            $g = $d.G; $dtype = ($g.Key -split "`t")[0]
            $vom = DsAttr $d.Name $dtype 'validate_on_match'
            $bgv = DsAttr $d.Name $dtype 'background_validation'
            $bgm = DsAttr $d.Name $dtype 'background_validation_millis'
            $idleMin = DsAttr $d.Name $dtype 'idle_timeout_minutes'
            $fastFail = DsAttr $d.Name $dtype 'use_fast_fail'
            $sepPool = DsAttr $d.Name $dtype 'no_tx_separate_pool'
            $bothVal = ($vom -eq 'true' -and $bgv -eq 'true')
            # プールの統計が無効なデータソースは値が 0 のままで、使われたかどうかが分からない。「未使用」にはせず、
            # 「判断できません (統計が無効)」として評価する (使用状況の行は 0 を実測として見せないよう載せない)
            $noStat = ($d.StatsOff -and -not $d.Used)
            if (-not $d.Used -and -not $noStat) {
                $unusedDs.Add($d.Name + ' (最大 ' + (N0 $d.Max) + ')')
                if ($bothVal) { AddF 2 'DB 接続プール' ('「' + $d.Name + '」は期間中の使用が無くても、validate-on-match と background-validation が両方 true です。JBoss EAP 6.4 と 7.0 の公式ドキュメントは、この二つを同時に有効にしないと定めています。') }
                continue
            }
            # 設定の生の値 (空欄 = 既定値)
            $rawMax = ''; $rawMin = ''; $rawBt = ''; $jndi = ''
            foreach ($r in $rawD.Rows) {
                if ($PerfRpt::G($rawD, $r, 'ds_name') -eq $d.Name -and $PerfRpt::G($rawD, $r, 'ds_type') -eq $dtype) { $rawMax = $PerfRpt::G($rawD, $r, 'max_pool_size'); $rawMin = $PerfRpt::G($rawD, $r, 'min_pool_size'); $rawBt = $PerfRpt::G($rawD, $r, 'blocking_timeout_ms'); $jndi = $PerfRpt::G($rawD, $r, 'jndi_name') }
            }
            $curMax = Z (ColLast $shD 'mx' $g); if ($curMax -le 0) { $curMax = 20.0 }
            $poolCap = Z $d.Max; if ($poolCap -le 0) { $poolCap = $curMax * $d.PoolCount }
            $maxDef = ([string]$rawMax -eq ''); $minDef = ([string]$rawMin -eq ''); $btDef = ([string]$rawBt -eq '')
            $curMin = 0.0; if (-not $minDef) { $curMin = Z (DN $rawMin) }
            $qBt = 30000.0; if (-not $btDef) { $qBt = Z (DN $rawBt) }
            $inS = $d.In; $maxUsed = ColMax $shD 'mu' $g
            # MaxUsedCount は統計有効化からの累計最大。期間先頭から横ばいの値は期間前ピークの持ち越しのため、
            # 期間内の増加 (cur > prev) または統計リセット後の新ピーク (cur < prev) だけを期間内ピークとして扱う (R11)。
            $muFirst = $null; $muInPeriodPeak = $null; $muUseR = 0.0
            if ($shD.C.ContainsKey('mu')) {
                $cMu = [int]$shD.C['mu'] - 1; $prevMu = $null
                for ($i = $g.Start; $i -le $g.End; $i++) {
                    $mv = $shD.Rows[$i][$cMu]
                    if ($null -eq $mv -or $mv -is [string]) { continue }
                    $mvd = [double]$mv
                    if ($null -eq $muFirst) { $muFirst = $mvd }
                    elseif ($mvd -gt $prevMu -or $mvd -lt $prevMu) {
                        if ($null -eq $muInPeriodPeak -or $mvd -gt $muInPeriodPeak) { $muInPeriodPeak = $mvd }
                        $rowCap = $(if ($cMx -ge 0) { Z $shD.Rows[$i][$cMx] } else { $poolCap })
                        if ($rowCap -gt 0) { $muUseR = [Math]::Max($muUseR, $mvd / $rowCap) }
                    }
                    $prevMu = $mvd
                }
            }
            $muPriorFlat = ($null -ne $muFirst -and $muFirst -gt 0 -and ($null -eq $muInPeriodPeak -or $muFirst -gt $muInPeriodPeak))
            $peakUse = 0.0; if ($null -ne $inS) { $peakUse = $inS.Max }; if ($null -ne $muInPeriodPeak -and $muInPeriodPeak -gt $peakUse) { $peakUse = [double]$muInPeriodPeak }
            $useR = [Math]::Max($muUseR, $(if ($null -ne $d.Us) { $d.Us.Max } else { $peakUse / $poolCap }))
            # 区間ごとの需要 = 平均使用接続数 + 平均待ちスレッド数 (リトルの法則。待っていたスレッドも、接続があれば使っていた)
            $ucL = NewList
            if ($shD.C.ContainsKey('uc')) {
                foreach ($u in (ColVals $shD 'uc' $g)) { if ($u -ge 0.05) { $ucL.Add($u) } }
            }
            $demS = $d.Demand; $ucBusy = Stat $ucL
            $dMax = $null; if ($null -ne $demS) { $dMax = $demS.Max }
            $au = ColLast $shD 'au' $g; $mut = ColMax $shD 'mut' $g; $qAb = ColLast $shD 'ab' $g; $mg = ColMax $shD 'mg' $g
            $crN = Z (ColSum $shD 'cr' $g); $deN = Z (ColSum $shD 'de' $g); $toN = Z (ColSum $shD 'to' $g); $mcT = ColMax $shD 'mc' $g
            $inLast = ColLast $shD 'in' $g
            $lam = $null; if ($null -ne $au -and $au -gt 0 -and $null -ne $ucBusy) { $lam = $ucBusy.Avg / ($au / 1000.0) }
            $hitMax = ($d.AtMax -gt 0) -or ($muUseR -ge 1)
            # 評価と推奨の最大プール
            $dv = ''; $dlv = 0; $recMax = $curMax; $why = ''
            $step = [Math]::Max(2.0, [Math]::Ceiling($curMax * 0.25))
            if ($d.StatsOff) { $dv = '判断できません (統計が無効)'; $dlv = 1; $why = 'プールの統計が無効なため、使用数・待ちが 0 のままです' }
            elseif ($d.Fail -gt 0 -or $d.Wait -gt 0) {
                $dv = '不足'; $dlv = 2
                $recMax = $curMax + $step; if ($null -ne $dMax) { $recMax = [Math]::Max($recMax, [Math]::Ceiling($dMax * 1.2)) }
                $why = '空き接続の待ちが ' + (N0 $d.Wait) + ' 件' + $(if ($d.Fail -gt 0) { '・取得失敗が ' + (N0 $d.Fail) + ' 件' } else { '' }) + 'ありました'
            } elseif ($hitMax) {
                $dv = '上限に到達'; $dlv = 1; $recMax = $curMax + $step
                $why = '使用中が計測時点の' + $d.CapName + 'に達しました'
            } elseif ($useR -ge 0.8) {
                $dv = '余裕が少ない'; $dlv = 1; $recMax = [Math]::Max($curMax + 1, [Math]::Ceiling($peakUse * 1.25 / $d.PoolCount))
                $why = $d.CapName + 'に対するピーク使用率は ' + (P0 $useR) + ' です'
            } else {
                $dv = '適正'; $why = '期間内の同時使用の最大は最大プールの ' + (P0 $useR) + ' で、待ちもありません'
                if ($d.HasSplit) {
                    $dv = '合計上限に余裕あり'; $why = '合計上限に対するピーク使用率は ' + (P0 $useR) + ' です。各サブプールのピークは集計値から分からないため、容量の縮小はサブプール別に確認してください'
                } elseif ($muPriorFlat -and $muFirst -ge $curMax * 0.3) {
                    $why += '（なお期間開始時点の累計最大 MaxUsedCount=' + (N0 $muFirst) + ' が期間中に更新されず横ばいだったため、期間内の再到達有無は不明であり縮小推奨は控えています）'
                } elseif ($useR -lt 0.3 -and $curMax -gt 10) {
                    $rr = [Math]::Max([Math]::Max([Math]::Ceiling($peakUse * 1.5), $peakUse + 2), [Math]::Max(5.0, $curMin))
                    # (CPU・ヒープの「減らせる」と同じく ● 参考 にする。凡例の「詳細分析」の行のとおり)
                    if ($rr -lt $curMax) { $dv = '余裕が大きい (減らせる)'; $dlv = 1; $recMax = $rr }
                }
            }
            $capNote = ''
            if ($null -ne $ioMax -and $ioMax -gt 0 -and $recMax -gt $curMax) {
                $cap = $ioMax + $eeMax
                if ($recMax -gt $cap) { $recMax = [Math]::Max($curMax, $cap); $capNote = '接続を使うのは HTTP の処理スレッド (上限 ' + (N0 $ioMax) + ') と EE・EJB のスレッド (上限の合計 ' + (N0 $eeMax) + ') のため、それより多くしても効果はありません。' }
            }
            $minRec = $null
            if (-not $d.HasSplit -and $null -ne $ucBusy -and $crN -gt 0) { $mr = [Math]::Min($recMax, [Math]::Max(1.0, [Math]::Ceiling($ucBusy.Avg))); if ($mr -gt $curMin) { $minRec = $mr } }
            $leak = ($null -ne $inLast -and $inLast -gt 0 -and $null -ne $arLast -and $arLast -eq 0)
            $dsRows = New-Object System.Collections.Generic.List[object]
            $t1 = 'max-pool-size ' + (N0 $curMax) + $(if ($maxDef) { ' (未設定のため IronJacamar の既定値 20)' } else { '' }) + '・min-pool-size ' + (N0 $curMin) + $(if ($minDef) { ' (未設定 = 0)' } else { '' }) + '・取得タイムアウト (blocking-timeout-wait-millis) ' + (N0 $qBt) + ' ms' + $(if ($btDef) { ' (既定値)' } else { '' }) + '。' + $(if ($dtype -eq 'xa') { 'XA データソース' } else { 'データソース' }) + $(if ([string]$jndi -ne '') { ' ' + $jndi } else { '' }) + '。'
            if ($d.HasSplit) { $t1 += ' 最新の' + $d.CapName + 'は ' + (N0 $poolCap) + ' 本です。' + $DsSplitNote }
            ARow $dsRows '現在の設定' ('最大 ' + (N0 $curMax) + $(if ($maxDef) { ' (既定値)' } else { '' }) + '・最小 ' + (N0 $curMin)) $t1
            $t2 = ''
            if ($null -ne $inS) { $t2 += '取得した瞬間の使用中: 最大 ' + (N0 $inS.Max) + '・95% 値 ' + (N0 $inS.P95) + '・平均 ' + (N1 $inS.Avg) + '。' }
            if ($null -ne $muInPeriodPeak) { $t2 += '期間内に更新された累計最大 (MaxUsedCount) ' + (N0 $muInPeriodPeak) + '。' }
            if ($muPriorFlat) { $t2 += '期間開始時点からの持ち越し累計最大 (MaxUsedCount、期間中は横ばいで再到達有無は不明) ' + (N0 $muFirst) + '。' }
            elseif ($null -ne $maxUsed -and $null -eq $muInPeriodPeak) { $t2 += '取得の合間を含む最大 (MaxUsedCount、統計の有効化から) ' + (N0 $maxUsed) + '。' }
            if ($vom -ne '' -or $d.HasSplit) {
                $acM = ColMax $shD 'ac' $g; $avS = ColStat $shD $(if ($d.HasSplit) { 'spav' } else { 'av' }) $g
                if ($null -ne $acM) { $t2 += 'アクティブ接続の最大は ' + (N0 $acM) + '。' }
                if ($null -ne $avS) { $t2 += $(if ($d.HasSplit) { 'サブプール考慮後の取得可能枠（推定）' } else { '取得可能' }) + 'の最小は ' + (N0 $avS.Min) + '。' }
            }
            if ($null -ne $d.Uc) { $t2 += '区間の平均使用接続数 (接続を使っていた時間 ÷ 経過時間): 最大 ' + (N2 $d.Uc.Max) + $(if ($null -ne $ucBusy) { '・使っていた区間の平均 ' + (N2 $ucBusy.Avg) } else { '' }) + '。' }
            if ($noStat) { ARow $dsRows '同時使用' '不明 (統計が無効)' ('プールの統計 (statistics-enabled) が期間を通して無効で、使用中・待ち・取得時間はどれも 0 のまま記録されています。実際に使われたかどうかも分からないため、使用状況の値は載せていません。') }
            else { ARow $dsRows '同時使用' ('最大 ' + (N0 $peakUse) + ' 本・ピーク使用率 ' + (P0 $useR)) $t2 }
            if ($vom -ne '' -or $bgv -ne '' -or $idleMin -ne '') {
                $cfg = @()
                if ($vom -ne '') { $cfg += 'validate-on-match=' + $vom }
                if ($bgv -ne '') { $cfg += 'background-validation=' + $bgv }
                if ($bgm -ne '') { $cfg += 'background-validation-millis=' + $bgm }
                if ($idleMin -ne '') { $cfg += 'idle-timeout-minutes=' + $idleMin }
                if ($fastFail -ne '') { $cfg += 'use-fast-fail=' + $fastFail }
                if ($sepPool -ne '') { $cfg += 'no-tx-separate-pool=' + $sepPool }
                $cfgWhy = 'jboss-cli が読んだ、このデータソースの設定です。'
                if ($bothVal) { $cfgWhy += ' validate-on-match と background-validation が両方 true です。JBoss EAP 6.4 と 7.0 の公式ドキュメントは、この二つを同時に有効にしないと定めています。EAP 8.1 の設定ガイドの例も、どちらか一方だけを true にしています。' }
                $idleN = DN $idleMin
                if ($null -ne $idleN -and $idleN -ge 30) { $cfgWhy += ' アイドル接続の保持は ' + (N0 $idleN) + ' 分です。途中のプロキシがこれより短い無通信でクライアント接続を切ると、プール内の接続が先に無効になります。次の貸出時検証、または定期検証で、破棄と再接続がまとまって起き得ます。プロキシのアイドル秒数はこのレポートには無いため、ここでは断定しません。' }
                if ($fastFail -eq 'false' -and ($vom -eq 'true' -or $bgv -eq 'true') -and ($d.Wait -gt 0 -or $hitMax)) { $cfgWhy += ' use-fast-fail=false のため、検証に失敗した接続をすぐ捨てず、取得タイムアウトまで待つことがあります。' }
                if ($sepPool -ne '' -and $dtype -eq 'xa' -and $NoTxSeparatePool -ne 'auto') { $cfgWhy += ' レポートの計算には出力条件の no-tx-separate-pool=' + $NoTxSeparatePool + ' を使っています。' }
                if ($dtype -eq 'xa' -and ($d.Wait -gt 0 -or $hitMax)) { $cfgWhy += ' このデータソースは XA です。Amazon Aurora MySQL の公式ベストプラクティスは、XA トランザクションを避けるよう案内しています。待ちの原因が XA かどうかは、このプール統計だけでは決まりません。' }
                ARow $dsRows '接続検証' ($cfg -join '、') $cfgWhy
            }
            if ($bothVal) {
                AddF 2 'DB 接続プール' ('「' + $d.Name + '」は validate-on-match と background-validation が両方 true です。JBoss EAP 6.4 と 7.0 の公式ドキュメントは、この二つを同時に有効にしないと定めています。EAP 8.1 の設定ガイドの例も、どちらか一方だけを true にしています。' + $(if ($bgm -ne '') { 'background-validation-millis は ' + $bgm + ' ms です。' } else { '' }))
            }
            if (-not $noStat) {
                $t3 = ''
                if ($d.Wait -gt 0 -or $d.Fail -gt 0) { $t3 += '平均待ちスレッド数 最大 ' + $(if ($null -ne $d.Bw) { N2 $d.Bw.Max } else { '－' }) + '・最大待ち時間 ' + (N0 $d.MaxWait) + ' ms・平均待ち時間 ' + (N0 $qAb) + ' ms。' }
                $t3 += '接続の平均取得時間 ' + (N0 $d.AvgGet) + ' ms (最大 ' + (N0 $mg) + ' ms)。 ' + $DsWaitNote
                ARow $dsRows '期間中の待ち・失敗' ('待ち ' + (N0 $d.Wait) + ' 件・失敗 ' + (N0 $d.Fail) + ' 件') $t3
                $t4 = '1 回の取得で接続を使っていた平均時間 (AverageUsageTime、統計の有効化からの平均) は ' + (N0 $au) + ' ms・最大 ' + (N0 $mut) + ' ms。'
                if ($null -ne $lam) { $t4 += 'リトルの法則 (平均使用接続数 = 取得の頻度 × 平均保持時間) から、接続の取得は約 ' + (N1 $lam) + ' 回/秒です。' }
                $t4 += '物理接続の作成 ' + (N0 $crN) + '・破棄 ' + (N0 $deN) + '・アイドルで破棄 ' + (N0 $toN) + ' 回 (期間中)' + $(if ($null -ne $mcT -and $mcT -gt 0) { '、作成の最大 ' + (N0 $mcT) + ' ms' } else { '' }) + '。'
                ARow $dsRows '接続の使い方' ('平均保持 ' + (N0 $au) + ' ms' + $(if ($null -ne $lam) { '・約 ' + (N1 $lam) + ' 回/秒' } else { '' })) $t4
            }
            if ($null -ne $dMax -and -not $noStat) { ARow $dsRows '必要な接続数' ('約 ' + (N0 ([Math]::Ceiling($dMax)))) ('使用時間と待ち時間の両方を取得できた区間ごとの「平均使用接続数 + 平均待ちスレッド数」の最大 ' + (N2 $dMax) + ' (95% 値 ' + (N2 $demS.P95) + ')。待っていたスレッドも、接続があれば使っていたため、これがこの試験の負荷で本来必要だった同時接続数 (区間の平均) です。瞬間の最大はこれより大きくなります。') }
            ARow $dsRows '評価' @{ V = $dv; F = (SevF $dlv) } ($why + '。目安: 待ち・取得失敗が 0 件で、同時使用の最大が最大プールの 80% 以下。')
            if (-not $d.StatsOff) {
                $cmdPath = '/subsystem=datasources/' + $(if ($dtype -eq 'xa') { 'xa-data-source' } else { 'data-source' }) + '=' + (Cli-Name $d.Name)
                $c6 = 'max-pool-size=' + (N0 $recMax) + $(if ($null -ne $minRec) { '・min-pool-size=' + (N0 $minRec) } else { '' }) + $(if ($recMax -eq $curMax -and $null -eq $minRec) { ' (現状維持)' } else { '' })
                $t6 = 'jboss-cli: ' + $cmdPath + ':write-attribute(name=max-pool-size,value=' + [int]$recMax + ')' + $(if ($null -ne $minRec) { '、' + $cmdPath + ':write-attribute(name=min-pool-size,value=' + [int]$minRec + ')、' + $cmdPath + ':write-attribute(name=pool-prefill,value=true)' } else { '' }) + ' (結果に reload-required と出たら reload)。'
                if ($d.PoolCount -gt 1) { $t6 += ' max-pool-size はサブプールごとの設定値です。変更後の合計保管上限は ' + (N0 ($recMax * $d.PoolCount)) + ' 本です。' }
                ARow $dsRows '推奨設定' $c6 $t6
            }
            $impD = 0
            if ($recMax -gt $curMax) {
                $t7 = '最大プールを ' + (N0 $curMax) + ' → ' + (N0 $recMax) + ' にします (' + $why + ')。' + $capNote
                if ($null -ne $dMax -and ($d.Wait -gt 0 -or $d.Fail -gt 0)) { $t7 += 'この試験の負荷では、待っていたスレッドを含めて同時に約 ' + (N0 ([Math]::Ceiling($dMax))) + ' 本 (区間の平均) の接続が必要でした。' }
                $t7 += '増やす前に、DB の最大接続数 (RDS の max_connections など) が各タスク・各サブプールの上限の合計以上あるか、DB の CPU・待機に余裕があるかを確認してください。DB が遅いことが原因の待ちは、プールを増やしても解消せず DB の負荷が増えるだけです。'
                ARow $dsRows '改善案' ('最大プールを ' + (N0 $recMax) + ' に') $t7; $impD++
            } elseif ($recMax -lt $curMax) {
                ARow $dsRows '改善案' ('最大プールを ' + (N0 $recMax) + ' に減らせます') ('期間中の同時使用は最大 ' + (N0 $peakUse) + ' 本 (最大プールの ' + (P0 $useR) + ') です。ECS のタスク数が多いと DB の接続数の合計 (タスク数 × 最大プール) が大きくなるため、減らすと DB のメモリ・接続の管理の負荷を節約できます。本番の想定ピークが試験の負荷より高い場合は、その比率を掛けた値にしてください。'); $impD++
            }
            if (($d.Wait -gt 0 -or $hitMax) -and $null -ne $au -and $au -ge 50) { ARow $dsRows '改善案' '接続の保持時間を短くする' ('1 回の取得で平均 ' + (N0 $au) + ' ms (最大 ' + (N0 $mut) + ' ms) 接続を使っています。遅い SQL・トランザクションの中での外部呼び出し・大量の行の読み込みがあると、接続が早く返らず待ちが増えます。DB のスロークエリログや JFR の socket-read (②JFR上位) で時間のかかっている処理を確認してください。保持時間が半分になれば、必要な接続数もほぼ半分になります。'); $impD++ }
            if ($null -ne $minRec) { ARow $dsRows '改善案' ('min-pool-size=' + (N0 $minRec) + '・pool-prefill=true') ('期間中に物理接続を ' + (N0 $crN) + ' 回作成しています' + $(if ($deN + $toN -gt 0) { ' (破棄 ' + (N0 ($deN + $toN)) + ' 回)' } else { '' }) + $(if ($null -ne $mcT -and $mcT -gt 0) { '。接続の作成には最大 ' + (N0 $mcT) + ' ms かかっています' } else { '' }) + '。負荷中は平均 ' + (N1 $ucBusy.Avg) + ' 本を使っているため、最小プールをその数にして起動時に作っておく (prefill) と、負荷の立ち上がりでの接続の作成待ちが無くなります。'); $impD++ }
            if ($d.Fail -gt 0) { ARow $dsRows '改善案' '取得タイムアウトの扱い' ('取得失敗 (空き接続を ' + (N0 $qBt) + ' ms 待っても取れなかった) が ' + (N0 $d.Fail) + ' 件ありました。アプリでは例外 (IJ000453 など) になります。まず最大プール・接続の保持時間を見直し、それでも高負荷時に長く待たせたくない場合は blocking-timeout-wait-millis を短くして早く失敗させます。'); $impD++ }
            if ($leak) { ARow $dsRows '改善案' '接続のクローズ漏れの確認' ('処理中のリクエストが 0 になった後も、使用中の接続が ' + (N0 $inLast) + ' 本残っています。閉じ忘れの可能性があります。jca サブシステムの cached-connection-manager に debug=true を設定すると、閉じられていない接続をログに出して閉じます (試験環境で確認してください)。'); $impD++ }
            elseif ($null -ne $mut -and $mut -ge 60000) { ARow $dsRows '改善案' '長時間の保持の確認' ('接続を 1 回で最大 ' + (N0 ($mut / 1000)) + ' 秒使った処理があります。バッチ・長いトランザクション・クローズ漏れを確認してください。'); $impD++ }
            if ($d.StatsOff) {
                $statPath0 = '/subsystem=datasources/' + $(if ($dtype -eq 'xa') { 'xa-data-source' } else { 'data-source' }) + '=' + (Cli-Name $d.Name) + '/statistics=pool'
                ARow $dsRows '改善案' 'プールの統計を有効にして再計測' ('使用数・待ちを評価するには、jboss-cli で ' + $statPath0 + ':write-attribute(name=statistics-enabled,value=true) を実行するか (実行時の変更。設定ファイルは変えません)、perf-metrics.sh を PERF_ENABLE_STATISTICS=true・PERF_CLI_ENABLE_DS_STATS=true (既定) で動かしてから同じ負荷で再計測してください。'); $impD++
            }
            if ($impD -eq 0 -and -not $d.StatsOff) {
                ARow $dsRows '改善案' '現在の設定を維持' $(if ($d.HasSplit) { '使用率は合計上限に対する値です。プールの設定を変更する際は、サブプール別の使用状況と期間中の待ちを確認してください。' } else { '待ち・取得失敗が無く、同時使用にも余裕があります。' })
            }
            $qcr = @(); $qcl = '高'
            if ($d.StatsOff) { $qcl = '低'; $qcr += 'プールの統計が無効です' }
            if ($d.HasSplit) { if ($qcl -eq '高') { $qcl = '中' }; $qcr += 'サブプール別の使用中・取得可能・待ちの内訳がありません' }
            if (($d.Wait -gt 0 -or $hitMax) -and -not $TB.ContainsKey('jvm_thread_states')) { if ($qcl -eq '高') { $qcl = '中' }; $qcr += 'DB 接続を待っていたスレッドの数 (jcmd) がありません' }
            if ($recMax -gt $curMax -and $null -eq $ioMax) { if ($qcl -eq '高') { $qcl = '中' }; $qcr += 'HTTP の処理スレッドの上限 (①IOワーカー) が分からず、増やして効果がある上限を確認できません' }
            if ($recMax -gt $curMax) { if ($qcl -eq '高') { $qcl = '中' }; $qcr += 'DB 側の余裕 (最大接続数・CPU) はこのレポートでは分かりません' }
            ARow $dsRows '判断の確度' $qcl $(if ($qcr.Count -gt 0) { ($qcr -join '。') + '。' + $needHint } else { '判断に必要なデータがそろっています。' })
            $AnaDs.Add([pscustomobject]@{ Name = $d.Name; Rows = $dsRows })
            $dgDsList.Add([pscustomobject]@{
                Name = [string]$d.Name; Type = [string]$dtype
                CurMax = [double]$curMax; CurMin = [double]$curMin; MaxDef = [bool]$maxDef; MinDef = [bool]$minDef
                PeakUse = [double]$peakUse; UseR = [double]$useR; HitMax = [bool]$hitMax; AtMax = [int]$d.AtMax; N = [int]$d.N
                Wait = $d.Wait; Fail = $d.Fail; MaxWait = $d.MaxWait
                BwMax = $(if ($null -ne $d.Bw) { [double]$d.Bw.Max } else { $null })
                Au = $au; Mut = $mut; DMax = $dMax; Bt = [double]$qBt
                Eval = [string]$dv; Lv = [int]$dlv; RecMax = [double]$recMax; MinRec = $minRec
                StatsOff = [bool]$d.StatsOff; NoStat = [bool]$noStat; Leak = [bool]$leak; InLast = $inLast; CrN = [double]$crN; DeN = [double]($deN + $toN)
                XaRb = [double]$d.XaRb
                BothVal = [bool]$bothVal; IdleMin = $idleMin; Bgm = $bgm; SepPool = $d.HasSplit; IsXa = ($dtype -eq 'xa')
                PoolCapacity = $poolCap; PoolCount = $d.PoolCount
            })
            if ($noStat) { AddF $dlv '詳細分析: DB 接続プール' ('「' + $d.Name + '」: ' + $dv + '。プールの統計が無効なため、使用数・待ちが分からず接続数を評価できません (現在の max-pool-size ' + (N0 $curMax) + ')。根拠と改善案は下の「詳細分析: DB 接続プール」。') }
            else { AddF $dlv '詳細分析: DB 接続プール' ('「' + $d.Name + '」: ' + $dv + '。推奨 max-pool-size=' + (N0 $recMax) + ' (現在 ' + (N0 $curMax) + '・同時使用 最大 ' + (N0 $peakUse) + '・待ち ' + (N0 $d.Wait) + ' 件' + $(if ($null -ne $dMax) { '・必要な接続数 約 ' + (N0 ([Math]::Ceiling($dMax))) } else { '' }) + ')。根拠と改善案は下の「詳細分析: DB 接続プール」。') }
            if ($d.StatsOff) {
                $statPath = '/subsystem=datasources/' + $(if ($dtype -eq 'xa') { 'xa-data-source' } else { 'data-source' }) + '=' + (Cli-Name $d.Name) + '/statistics=pool'
                # (名前を " で囲んだときは、シェルに渡す --command= の外側を ' で囲む)
                $cmdQ = $(if ($statPath.Contains('"')) { "'" } else { '"' })
                ANeed 'DB 接続プール' 3 ('プールの統計（「' + $d.Name + '」の statistics-enabled=true）') 'プールの統計が無効なため、使用数・待ちが 0 のままです。perf-metrics.sh の PERF_ENABLE_STATISTICS=true (既定) で起動するか、jboss-cli で statistics-enabled=true にしてください。' @(
                    ('コンテナ内 (実行時に有効化。設定ファイルは変えません): ' + $cliCmd + $cmdQ + $statPath + ':write-attribute(name=statistics-enabled,value=true)' + $cmdQ),
                    'タスク定義: PERF_ENABLE_STATISTICS=true・PERF_CLI_ENABLE_DS_STATS=true (既定。perf-metrics.sh が起動時に有効化します)')
            }
            if ($d.Wait -gt 0 -or $hitMax) {
                if (-not $TB.ContainsKey('jvm_thread_states')) {
                    ANeed 'DB 接続プール' 2 'jvm_thread_states.csv（② スレッド状態）' 'DB 接続の空きを待って止まっているスレッドの数が分かり、待ちの規模と、ロック待ち・DB の応答待ちとの区別ができます (収集 jcmd)。' @(
                        'タスク定義: PERF_COLLECTORS に jcmd を含め、PERF_THREADDUMP=summary (既定)',
                        'コンテナ内 (その場の確認): perf-metrics.sh threaddump (<perf>/threaddump/ に 1 回分を保存)、または jcmd <PID> Thread.print > /tmp/threads.txt (DB 接続の空き待ち = org.jboss.jca.core.connectionmanager.pool の getConnection で WAITING のスレッド)')
                }
                if (-not $TB.ContainsKey('cli_io_worker')) {
                    ANeed 'DB 接続プール' $(if ($recMax -gt $curMax) { 2 } else { 1 }) 'cli_io_worker.csv（① IO ワーカー）' 'HTTP の処理スレッドの上限・使用中の数が分かり、最大プールを増やして効果がある上限 (接続を使うスレッドの数) を判断できます。' @(
                        'タスク定義: PERF_COLLECTORS に cli を含める (既定で含まれます)',
                        ('コンテナ内 (その場の確認): ' + $cliCmd + '"/subsystem=io/worker=*:read-resource(include-runtime=true)" (busy-task-thread-count = 使用中、max-pool-size = 上限)'))
                }
                if (-not $AT.ContainsKey('jfr_io')) {
                    ANeed 'DB 接続プール' 1 'jfr_io.csv（② JFR の socket-read）' 'DB の応答を待っていた時間が分かり、待ちの原因が接続の数か DB の遅さかを区別できます。' @(
                        'コンテナ内 (試験の後): perf-metrics.sh jfr-csv (<perf>/jfr_io.csv などを作成)',
                        'PC: .\New-PerfMetricsReport.ps1 <入力> -ConvertJfr (入力に perf/jfr/ を含める)',
                        'PC (JDK の jfr コマンド): jfr print --events jdk.SocketRead <記録>.jfr (しきい値 (settings=default は 20 ms) を超えたソケットの読み込み)')
                }
            }
            if ($recMax -gt $curMax) {
                ANeed 'DB 接続プール' 3 'DB 側のメトリクス（最大接続数・接続数・CPU・待機イベント）' 'プールを増やしたときの DB 接続枠は、各タスクでサブプールごとの上限を足して見積もります。RDS なら CloudWatch の DatabaseConnections・CPUUtilization と Performance Insights の待機イベント、ECS サービスのタスク数で、DB に余裕があるかを確認してください (perf-metrics.sh では取得しません)。' @(
                    'AWS CLI: aws cloudwatch get-metric-statistics --namespace AWS/RDS --metric-name DatabaseConnections --dimensions Name=DBInstanceIdentifier,Value=<DB インスタンス> --start-time <開始> --end-time <終了> --period 60 --statistics Maximum (CPUUtilization も同じ形)',
                    'AWS CLI: aws pi get-resource-metrics --service-type RDS --identifier <DbiResourceId> --metric-queries ''[{"Metric": "db.load.avg", "GroupBy": {"Group": "db.wait_event"}}]'' --start-time <開始> --end-time <終了> --period-in-seconds 60 (待機イベント別の DB 負荷)',
                    'DB (最大接続数): SHOW max_connections; (PostgreSQL) / SHOW VARIABLES LIKE ''max_connections''; (MySQL) / SELECT value FROM v$parameter WHERE name = ''processes''; (Oracle)',
                    'AWS CLI: aws ecs describe-services --cluster <クラスター> --services <ECS サービス> --query "services[0].runningCount" (タスク数)')
            }
        }
        if ($dgDsList.Count -gt 0) {
            $cap = 0.0; $totalCap = 0.0
            foreach ($p in $dgDsList) { $cap += $p.CurMax; $totalCap += $p.PoolCapacity }
            $dsCapText = 'このコンテナで評価したデータソースの max-pool-size の合計は ' + (N0 $cap) + ' 本です（未設定は既定値 20）。'
            if ($totalCap -ne $cap) { $dsCapText += ' no-tx-separate-pool=true の XA を含めたサブプール考慮後の合計保管上限は ' + (N0 $totalCap) + ' 本です。' }
            $dsCapText += ' タスクやコンテナをまたいだ合計は、このブックだけでは出ません。'
            $bothPs = @($dgDsList | Where-Object { $_.BothVal })
            if ($bothPs.Count -gt 0) {
                $p0 = $bothPs[0]
                $dsCliIm = '「' + ((@($bothPs | ForEach-Object { $_.Name })) -join '」「') + '」は、貸出時の検証と定期検証が同時に有効です。'
                if ($p0.Bgm -ne '') { $dsCliIm += ' 定期検証の周期は ' + $p0.Bgm + ' ms です。' }
                $idleN = DN $p0.IdleMin
                if ($null -ne $idleN -and $idleN -ge 30) { $dsCliIm += ' アイドル接続の保持は ' + (N0 $idleN) + ' 分で、途中のプロキシがこれより短い無通信で切ると、プール内の接続が先に無効になります。' }
                $dsCliIm += ' 無効な接続の破棄、再接続、取得待ちが重なる可能性はあります。プロキシのアイドル秒数と JMeter の JTL 全行はこのレポートに無いため、原因としては断定しません。応答時間がおよそ 1 分ごとに悪化して見えるときは、JTL を全行で見て、抜粋の間隔が周期に見えていないかを確認してください。'
            }
        }
        if ($AnaDs.Count -eq 0) {
            $dsRows = New-Object System.Collections.Generic.List[object]
            ARow $dsRows '評価' @{ V = '判断できません'; F = 'sevl' } '期間中に使われたデータソースがありません。JMeter の負荷をかけた時間帯 (-From / -To) を確認してください。'
            $AnaDs.Add([pscustomobject]@{ Name = ''; Rows = $dsRows })
        }
        if ($unusedDs.Count -gt 0) {
            $lastRows = $AnaDs[$AnaDs.Count - 1].Rows
            ARow $lastRows '未使用' ('使われなかったデータソース ' + $unusedDs.Count + ' 個') (($unusedDs.ToArray() -join '・') + '。期間中に接続が使われていないため分析の対象外です。min-pool-size が 0 より大きい場合は、使わない接続を持ち続けています。')
        }
    }

    if (@($Find | Where-Object { $_[0] -ge 2 }).Count -eq 0) {
        $evOk = New-Object System.Collections.Generic.List[string]
        $evMiss = New-Object System.Collections.Generic.List[string]
        $evUnav = New-Object System.Collections.Generic.List[string]
        if ($null -eq $SM['ds']) { $evMiss.Add('DB 接続プール') }
        elseif ($dsSum.Count -eq 0 -or @($dsSum | Where-Object { -not $_.StatsOff }).Count -eq 0) { $evUnav.Add('DB 接続プール (統計無効)') }
        else { $evOk.Add('DB 接続プール') }
        if ($null -eq $SM['web']) { $evMiss.Add('HTTP') }
        elseif ($SM['web'].Rows.Count -lt 2) { $evUnav.Add('HTTP (行数不足)') }
        else { $evOk.Add('HTTP') }
        if ($null -eq $SM['tp'] -and $null -eq $SM['iow']) { $evMiss.Add('スレッドプール / IO ワーカー') }
        else { $evOk.Add('スレッドプール / IO ワーカー') }
        if ($null -eq $SM['js']) { $evMiss.Add('GC（jstat）') }
        elseif ($null -eq $jsD_gct -or $jsD_gct.Valid -lt 2 -or $jsD_gct.Span -le 0) { $evUnav.Add('GC（jstat、行数不足）') }
        else { $evOk.Add('GC（jstat）') }
        if ($null -eq $SM['jgc']) { $evMiss.Add('GC 停止（JFR）') }
        elseif ($SM['jgc'].Rows.Count -eq 0) { $evUnav.Add('GC 停止（JFR、0 行）') }
        else { $evOk.Add('GC 停止（JFR）') }
        if ($null -eq $SM['cpu']) { $evMiss.Add('CPU スケジューリング') }
        elseif ($SM['cpu'].Rows.Count -eq 0) { $evUnav.Add('CPU スケジューリング (0 行)') }
        else { $evOk.Add('CPU スケジューリング') }
        $gParts = @()
        if ($evOk.Count -gt 0) { $gParts += '評価済み・異常なし: ' + ($evOk.ToArray() -join '、') }
        if ($evUnav.Count -gt 0) { $gParts += '評価不能: ' + ($evUnav.ToArray() -join '、') }
        if ($evMiss.Count -gt 0) { $gParts += '未観測 (データなし): ' + ($evMiss.ToArray() -join '、') }
        AddF 0 '全般' ('要対応・注意の項目はありません (' + ($gParts -join ' / ') + ')。')
    }

    # ==================== グラフ ====================
    # cpu_env.csv が無いときは、詳細分析で求めた取り分・JVM の CPU 数 (perf_meta.csv・collector.log・jboss-cli から) を
    # ③CPUスケジューリング に定数の列として足し、グラフに基準の線を引く (取り分がタスク全体の cpu の代用のときは引かない)
    $shCpu = $SM['cpu']
    if ($null -ne $shCpu) {
        $addSrc = @()
        if (-not $shCpu.C.ContainsKey('sh') -and $null -ne $aShare -and -not $aShareTask) {
            Add-ConstCol $shCpu 'sh' 'jit' 'JBoss の CPU（コア）' '取り分 (vCPU)' ($aShareFile + ': ' + $(if ($aShareFile -eq 'perf_meta.csv') { 'container cpu÷1024' } else { '④ の判定' })) 'dec2' 9 ([Math]::Round([double]$aShare, 3))
            $addSrc += $aShareFile
        }
        if (-not $shCpu.C.ContainsKey('jv') -and $null -ne $aJvmCpu) {
            Add-ConstCol $shCpu 'jv' $(if ($shCpu.C.ContainsKey('sh')) { 'sh' } else { 'jit' }) 'JBoss の CPU（コア）' 'JVM の CPU 数' ($aJvmFile + ': ' + $(if ($aJvmFile -eq 'cli_jvm.csv') { 'available_processors' } elseif ($aJvmFile -eq 'perf_meta.csv') { 'available-processors' } else { '④ の判定' })) 'int' 9 ([Math]::Round([double]$aJvmCpu, 0))
            $addSrc += $aJvmFile
        }
        if ($addSrc.Count -gt 0) {
            $shCpu.Note += '　' + $(if ($AT.ContainsKey('cpu_env')) { 'cpu_env.csv に値が無いため' } else { 'cpu_env.csv が無いため' }) + '、取り分・JVM の CPU 数は詳細分析と同じ方法で ' + (@($addSrc | Select-Object -Unique) -join '・') + ' から求めています (6 行目に元を示しています)。'
            $shCpu.Src = @(@($shCpu.Src) + $addSrc | Select-Object -Unique)
        }
        if ($shCpu.C.ContainsKey('jc') -and $shCpu.C.ContainsKey('sh') -and $shCpu.C.ContainsKey('t')) {
            $ctC = [int]$shCpu.C['t'] - 1; $cjC = [int]$shCpu.C['jc'] - 1; $csC = [int]$shCpu.C['sh'] - 1
            $jcrBy = @{}
            # 取り分の列のセルは小数 3 桁に丸めてある (1 vCPU を 3 つのコンテナで分けた 0.3333… は 0.333)。比は丸める前の取り分で求める
            $shExact = $(if ($null -ne $aShare -and [double]$aShare -gt 0 -and -not $aShareTask) { [double]$aShare } else { $null })
            foreach ($row in $shCpu.Rows) {
                $tv = $row[$ctC]; $jv0 = $row[$cjC]; $sv0 = $row[$csC]
                if ($null -eq $tv -or $tv -isnot [double] -or $null -eq $jv0 -or $jv0 -is [string] -or $null -eq $sv0 -or $sv0 -is [string]) { continue }
                if ([double]$sv0 -le 0.0) { continue }
                $den = $(if ($null -ne $shExact) { $shExact } else { [double]$sv0 })
                $jcrBy[$tv] = [Math]::Round(([double]$jv0 / $den) * 100.0, 2)
            }
            if ($jcrBy.Count -gt 0) {
                $afterCpu = $(if ($shCpu.C.ContainsKey('jv')) { 'jv' } else { 'sh' })
                Add-ValCol $shCpu 'jcr' $afterCpu 'JBoss の CPU（対取り分）' '使用率(%)' 'jboss_cpu_cores÷取り分×100' 'dec1' 10 $jcrBy 'JBoss の CPU 使用量 (合計、コア) ÷ 取り分 (vCPU) × 100。100% が取り分ちょうど。'
            }
        }
    }
    # ③top概要 に ③topスレッド (os_top_threads.csv) の時刻ごとの 1 位・上位合計 CPU% を差し込み、グラフ化する
    $shTop0 = $SM['tops']; $shTopt0 = $SM['topt']
    if ($null -ne $shTop0 -and $null -ne $shTopt0 -and $shTop0.C.ContainsKey('t') -and $shTopt0.C.ContainsKey('t') -and $shTopt0.C.ContainsKey('cpu')) {
        $topTimes = @{}; $ctTop = [int]$shTop0.C['t'] - 1
        foreach ($row in $shTop0.Rows) { $tv = $row[$ctTop]; if ($tv -is [double]) { $topTimes[$tv] = $true } }
        $ctT = [int]$shTopt0.C['t'] - 1; $ccT = [int]$shTopt0.C['cpu'] - 1
        $top1By = @{}; $topSumBy = @{}
        foreach ($row in $shTopt0.Rows) {
            $tv = $row[$ctT]; $cv = $row[$ccT]
            if ($null -eq $tv -or $tv -isnot [double] -or -not $topTimes.ContainsKey($tv) -or $null -eq $cv -or $cv -is [string]) { continue }
            $dv = [double]$cv
            if (-not $top1By.ContainsKey($tv) -or $dv -gt [double]$top1By[$tv]) { $top1By[$tv] = $dv }
            $topSumBy[$tv] = $(if ($topSumBy.ContainsKey($tv)) { [double]$topSumBy[$tv] } else { 0.0 }) + $dv
        }
        if ($top1By.Count -gt 0) {
            foreach ($tk in @($top1By.Keys)) { $top1By[$tk] = [Math]::Round([double]$top1By[$tk], 1) }
            foreach ($tk in @($topSumBy.Keys)) { $topSumBy[$tk] = [Math]::Round([double]$topSumBy[$tk], 1) }
            $afterTop = $(if ($shTop0.C.ContainsKey('po')) { 'po' } elseif ($shTop0.C.ContainsKey('pc')) { 'pc' } elseif ($shTop0.C.ContainsKey('pj')) { 'pj' } else { 'st' })
            Add-ValCol $shTop0 't1' $afterTop '上位スレッド CPU（%、1 コア = 100）' '1 位スレッド' 'os_top_threads max(cpu_pct)' 'dec1' 10 $top1By '同じ時刻の os_top_threads.csv (top -H) の cpu_pct の最大値 (最も CPU を使った 1 スレッド)。'
            Add-ValCol $shTop0 'tsum' 't1' '上位スレッド CPU（%、1 コア = 100）' '上位合計' 'os_top_threads sum(cpu_pct)' 'dec1' 9 $topSumBy '同じ時刻の os_top_threads.csv (top -H) に記録された上位スレッドの cpu_pct の合計。'
            $shTop0.Src = @(@($shTop0.Src) + 'os_top_threads.csv' | Select-Object -Unique)
        }
    }

    # ---- 概況 (各グラフの下に載せる、そのグラフから読み取れる状況) を作る関数。値は各シートの列から求める ----
    # (数値の表示は NumTxt。NV という名前は New-Variable の別名 nv に負けて呼べないため使わない。日時の表示 TFmt は所見の前で定義)
    # 列が最大になった時刻 (値がすべて 0 以下なら '')
    function PeakT($sh, [string]$id, $grp = $null) {
        if ($null -eq $sh -or -not $sh.C.ContainsKey('t') -or -not $sh.C.ContainsKey($id)) { return '' }
        $ct = [int]$sh.C['t'] - 1
        $c = [int]$sh.C[$id] - 1; $a = 0; $b = $sh.Rows.Count - 1
        if ($null -ne $grp) { $a = $grp.Start; $b = $grp.End }
        $bv = $null; $bt = $null
        for ($i = $a; $i -le $b; $i++) {
            $v = $sh.Rows[$i][$c]; $t0 = $sh.Rows[$i][$ct]
            if ($null -ne $v -and $v -isnot [string] -and $t0 -is [double] -and ($null -eq $bv -or [double]$v -gt $bv)) { $bv = [double]$v; $bt = [double]$t0 }
        }
        if ($null -eq $bt -or $bv -le 0) { return '' }
        return TFmt $bt
    }
    function PeakP($sh, [string]$id, $grp = $null) { $pt = PeakT $sh $id $grp; if ($pt -eq '') { return '' }; return ' (' + $pt + ')' }
    # 「<名前> は最大 X (時刻)・平均 Y」 (データが無ければ '')
    function SD([string]$label, $sh, [string]$id, $grp = $null, [string]$unit = '') {
        $st = ColStat $sh $id $grp
        if ($null -eq $st) { return '' }
        if ($label -match '[A-Za-z0-9)]$') { $label += ' ' }
        return $label + 'は最大 ' + (NumTxt $st.Max) + $unit + (PeakP $sh $id $grp) + '・平均 ' + (NumTxt $st.Avg) + $unit
    }
    # 値が min 以上だった時間帯 (最初～最後の取得の時刻)
    function SpanT($sh, [string]$id, $grp, [double]$min) {
        if ($null -eq $sh -or -not $sh.C.ContainsKey('t') -or -not $sh.C.ContainsKey($id)) { return '' }
        $ct = [int]$sh.C['t'] - 1
        $c = [int]$sh.C[$id] - 1; $a = 0; $b = $sh.Rows.Count - 1
        if ($null -ne $grp) { $a = $grp.Start; $b = $grp.End }
        $tf = $null; $tl = $null
        for ($i = $a; $i -le $b; $i++) { $v = $sh.Rows[$i][$c]; $t0 = $sh.Rows[$i][$ct]; if ($null -ne $v -and $v -isnot [string] -and [double]$v -ge $min -and $t0 -is [double]) { if ($null -eq $tf) { $tf = $t0 }; $tl = $t0 } }
        if ($null -eq $tf) { return '' }
        return (TFmt $tf) + '～' + (TFmt $tl)
    }
    # 期間の最初の 4 分の 1 と最後の 4 分の 1 の平均を比べる (Dir: up / down / '' = 横ばい。差が最大値の 10% 未満は横ばい)
    function TrendOf($sh, [string]$id, $grp = $null) {
        $l = ColVals $sh $id $grp
        if ($l.Count -lt 8) { return $null }
        $q = [int][Math]::Floor($l.Count / 4); $fa = 0.0; $la = 0.0
        for ($i = 0; $i -lt $q; $i++) { $fa += $l[$i]; $la += $l[$l.Count - 1 - $i] }
        $fa = $fa / $q; $la = $la / $q
        $mx = 0.0; foreach ($v in $l) { if ([Math]::Abs($v) -gt $mx) { $mx = [Math]::Abs($v) } }
        $df = [Math]::Abs($la - $fa); $dir = ''
        if ($mx -gt 0 -and $df -ge $mx * 0.1 -and $df -ge [Math]::Abs($fa) * 0.1) { $dir = $(if ($la -gt $fa) { 'up' } else { 'down' }) }
        return [pscustomobject]@{ First = $fa; Last = $la; Dir = $dir }
    }
    function TrDir($sh, [string]$id, $grp = $null) { $tr = TrendOf $sh $id $grp; if ($null -eq $tr) { return '' }; return $tr.Dir }
    # 0 より大きい値があった取得の数
    function CountPos($sh, [string]$id, $grp = $null) { $nn = 0; foreach ($v in (ColVals $sh $id $grp)) { if ($v -gt 0) { $nn++ } }; return $nn }
    function FirstV($sh, [string]$id) { foreach ($v in (ColVals $sh $id $null)) { return $v }; return $null }
    # ヒープの概況の共通の結び (詳細分析: ヒープメモリの結果)
    $heapTail = ''
    if ($null -ne $aGrow) { $heapTail += 'GC の後の下限が期間の前半から後半にかけて約 ' + (N0 $aGrow) + ' MB 上がっており、使われ続けるデータ (ライブデータ) が増えています (メモリリークの可能性)。' }
    if ($aHeapV -ne '') { $heapTail += 'サマリーの詳細分析 (ヒープメモリ) の評価は「' + $aHeapV + '」です。' }

    # ---- ① DB 接続プール ----
    $sh = $SM['ds']
    if ($null -ne $sh) {
        Add-ChartSection '① DB 接続プール'
        foreach ($d in $dsSum) {
            if (-not $d.Used) { continue }
            $g = $d.G; $dn = $d.Name; $mxp = Z $d.Max
            $t1 = ''
            if ($null -ne $d.In) {
                $t1 = (SD '使用中の接続' $sh 'in' $g '') + ' でした。'
                if ($null -ne $d.Us) { $t1 += $d.CapName + 'に対する使用率は最大 ' + (P0 $d.Us.Max) + ' です。' }
                if ($d.AtMax -gt 0) { $t1 += '使用中が上限に達した計測が ' + $d.AtMax + ' / ' + $d.N + ' 回ありました。' }
                if ($d.HasSplit) { $t1 += ' 合計上限までの余裕は、各サブプールで貸し出せる接続数とは異なります。' }
            }
            $acS = ColStat $sh 'ac' $g
            if ($null -ne $acS) { $t1 += 'アクティブ (プールが DB と張っている物理接続) は最大 ' + (N0 $acS.Max) + '・最後 ' + (N0 (ColLast $sh 'ac' $g)) + ' です。' }
            Add-Chart ($dn + '：接続数') '接続数' '#,##0' @((Sr '使用中' $sh 'in' $g), (Sr 'アクティブ' $sh 'ac' $g), (Sr $d.CapName $sh $dsMaxCol $g)) -desc $t1
            if ($null -eq $d.Wait -or $null -eq $d.Fail) { $t2 = '' }
            elseif ($d.Wait -le 0 -and $d.Fail -le 0) { $t2 = '期間中に空き接続の待ち・取得失敗はありませんでした (0 のまま)。接続の取得で待たされていません。' }
            else {
                $t2 = '空き接続の待ちが期間中に合計 ' + (N0 $d.Wait) + ' 件 (' + (CountPos $sh 'wd' $g) + ' 区間で発生。1 区間の最大 ' + (N0 (ColMax $sh 'wd' $g)) + ' 件' + (PeakP $sh 'wd' $g) + ')'
                $t2 += $(if ($d.Fail -gt 0) { '、取得失敗 (blocking-timeout を超えてアプリに例外が返ったもの) が ' + (N0 $d.Fail) + ' 件ありました。' } else { 'ありました。取得失敗 (blocking-timeout を超えてアプリに例外が返ったもの) はありません。' })
                if ($null -ne $d.MaxWait) { $t2 += '最大待ち時間は ' + (N0 $d.MaxWait) + ' ms です。' }
                $t2 += $(if ($d.Fail -gt 0) { '取得失敗はアプリのエラーになるため要対応です。' } else { '待ちは応答時間の遅れとして表れます。' })
            }
            Add-Chart ($dn + '：待ち・取得失敗（区間）') '区間の発生件数' '#,##0' @((Sr '待ち発生（Δ WaitCount）' $sh 'wd' $g), (Sr '取得失敗' $sh 'fd' $g)) -desc ($DsWaitNote + ' ' + $t2)
            $need = $(if ($null -ne $d.Demand) { $d.Demand.Max } else { $null })
            $t3 = SD '平均使用接続数' $sh 'uc' $g ''; if ($t3 -ne '') { $t3 += ' でした (区間に接続を使っていた時間の合計 ÷ 経過時間)。' }
            if ($null -ne $d.Bw -and $d.Bw.Max -gt 0) { $t3 += '平均待ちスレッド数は最大 ' + (N2 $d.Bw.Max) + (PeakP $sh 'bw' $g) + ' で、その区間は平均してそれだけのスレッドが空き接続を待っていました。' }
            elseif ($null -ne $d.Bw) { $t3 += '平均待ちスレッド数は 0 (待ちなし) です。' }
            if ($null -ne $need -and $mxp -gt 0) { $t3 += '同時に必要だった接続数の目安 (平均使用 + 平均待ち の最大) は ' + (N1 $need) + ' で、最新の' + $d.CapName + ' ' + (N0 $mxp) + ' の ' + (P0 ($need / $mxp)) + ' です。' }
            Add-Chart ($dn + '：平均待ちスレッド数・平均使用接続数') 'スレッド / 接続' '#,##0.0' @((Sr '平均待ちスレッド数' $sh 'bw' $g), (Sr '平均使用接続数' $sh 'uc' $g)) -desc $t3
        }
    }
    # ---- ① HTTP・セッション ----
    $shW = $SM['web']; $shS = $SM['ses']
    if ($null -ne $shW -or $null -ne $shS) {
        Add-ChartSection '① HTTP・セッション'
        $reqAll = 0.0; foreach ($w in $webSum) { $reqAll += $w.Req }
        if ($null -ne $shW) {
            $s1 = @(); $s2 = @(); $s3 = @(); $d1 = @(); $d2 = @(); $d3 = @(); $busyTxt = ''; $bestRps = -1.0
            foreach ($w in $webSum) {
                # request-count が欠測しても、別に取得できた error-count の増分は表示する。
                if ($w.Req -gt 0 -or $w.Err -gt 0) { $s2 += Sr $w.Name $shW 'er' $w.G }
                if ($w.Err -gt 0 -and $d2.Count -lt 3) { $d2 += '「' + $w.Name + '」で ' + (N0 $w.Err) + ' 件 (同時に計測できた区間のエラー率 ' + (P1 $w.ErrRate) + '。1 区間の最大 ' + (N0 (ColMax $shW 'er' $w.G)) + ' 件' + (PeakP $shW 'er' $w.G) + ')' }
                if ($w.Req -le 0) { continue }
                $s1 += Sr $w.Name $shW 'rps' $w.G; if ($w.Rec) { $s3 += Sr $w.Name $shW 'avg' $w.G }
                if ($d1.Count -lt 3) { $d1 += (SD ('「' + $w.Name + '」のリクエスト') $shW 'rps' $w.G ' 件/秒') + ' (期間中 ' + (N0 $w.Req) + ' 件)' }
                if ($null -ne $w.Rps -and $w.Rps.Max -gt $bestRps) { $bestRps = $w.Rps.Max; $busyTxt = SpanT $shW 'rps' $w.G ($w.Rps.Max * 0.1) }
                if ($null -ne $w.MeanMs -and $d3.Count -lt 3) {
                    $x = '「' + $w.Name + '」は平均 ' + (N1 $w.MeanMs) + ' ms・区間平均の最大 ' + (N1 $w.Avg.Max) + ' ms' + (PeakP $shW 'avg' $w.G)
                    if ($w.MeanMs -gt 0 -and $w.Avg.Max -ge $w.MeanMs * 3) { $x += '。平均の 3 倍以上に遅くなった区間があります' }
                    $d3 += $x
                }
            }
            $t1 = ''
            if ($d1.Count -gt 0) { $t1 = ($d1 -join '。') + ' でした。' }
            if ($busyTxt -ne '') { $t1 += 'リクエストがあった時間帯 (最大の 10% 以上) は ' + $busyTxt + ' です。ほかのグラフはこの時間帯を中心に見てください。' }
            Add-Chart 'リクエスト 毎秒（リスナー別）' '件/秒' '#,##0' $s1 -desc $t1
            # リトルの法則による平均応答時間の推定 (①JVM（CLI）の「平均応答時間 推定(ms)」の列)。Undertow の記録があれば並べる
            if ($null -ne $rtEst -and $null -ne $SM['jvm'] -and $SM['jvm'].C.ContainsKey('rte')) {
                $s4 = @((Sr '推定（リトルの法則）' $SM['jvm'] 'rte'))
                foreach ($w in $webSum) { if ($w.Req -gt 0 -and $w.Rec) { $s4 += Sr ('Undertow の記録「' + $w.Name + '」') $shW 'avg' $w.G } }
                $t4 = 'リトルの法則 (処理中のリクエスト数 = 毎秒のリクエスト × 平均応答時間) から求めた、サーバーの中での平均応答時間の推定です。負荷中の ' + $rtN + ' 区間の全体で約 ' + (N0 $rtEst) + ' ms (' + $rtSrc + ' の平均 ' + (N1 $rtLAvg) + ' ÷ 毎秒のリクエストの平均 ' + (N1 $rtLamAvg) + ' 件/秒)、区間ごとの最大は ' + (N0 $rtSt.Max) + ' ms' + (PeakP $SM['jvm'] 'rte') + ' でした。'
                $trR = TrendOf $SM['jvm'] 'rte'
                if ($null -ne $trR -and $trR.Dir -eq 'up') { $t4 += '期間の終わりにかけて長くなっており (最初の 4 分の 1 の平均 ' + (N0 $trR.First) + ' ms → 最後の 4 分の 1 の平均 ' + (N0 $trR.Last) + ' ms)、処理が負荷に追いついていない可能性があります (CPU・DB 接続の待ち・GC を確認してください)。' }
                elseif ($rtSt.Avg -gt 0 -and $rtSt.Max -ge $rtSt.Avg * 3) { $t4 += '平均の 3 倍以上に長くなった区間があります (同じ時刻の GC・DB 接続の待ち・CPU を確認してください)。' }
                $t4 += 'JMeter の応答時間との差は、ネットワーク・ロードバランサーと JMeter 側の時間です。取得の瞬間の値から求めた目安のため、区間ごとの値は上下します。'
                Add-Chart '平均応答時間（推定、ミリ秒）' 'ミリ秒' '#,##0' $s4 -desc $t4
            }
            if ($httpErrors -le 0) { $t2 = '計測できた区間の HTTP 500 エラー (Undertow error-count) は 0 件でした (502/503/504 や LB 応答は含みません)。' }
            else { $t2 = 'HTTP 500 エラー (Undertow error-count) が ' + ($d2 -join '、') + ' ありました (502/503/504 や LB 応答は含みません)。server.log のスタックトレースと JMeter・LB のログを確認してください。' }
            Add-Chart 'エラー（区間、リスナー別）' '件' '#,##0' $s2 -desc $t2
            $t3 = ''; if ($d3.Count -gt 0) { $t3 = ($d3 -join '。') + '。区間ごとの平均処理時間 (サーバー側) で、JMeter の応答時間との差はネットワーク・JMeter 側の時間です。' }
            Add-Chart '平均処理時間（ミリ秒、リスナー別）' 'ミリ秒' '#,##0.0' $s3 -desc $t3
        }
        if ($null -ne $shS) {
            $s1 = @(); $s2 = @(); $d1 = @(); $d2 = @(); $crAll = 0.0
            foreach ($g in $shS.Groups) {
                $s1 += Sr $g.Key $shS 'act' $g; $s2 += Sr $g.Key $shS 'crs' $g
                $sa = ColStat $shS 'act' $g
                if ($null -ne $sa -and $d1.Count -lt 3) {
                    $x = '「' + $g.Key + '」のアクティブなセッションは最大 ' + (N0 $sa.Max) + ' 個' + (PeakP $shS 'act' $g) + '・最後 ' + (N0 (ColLast $shS 'act' $g)) + ' 個'
                    if ((TrDir $shS 'act' $g) -eq 'up') { $x += 'で、期間の終わりにかけて増えています' }
                    $d1 += $x
                }
                $cr = Z (ColSum $shS 'cr' $g); $crAll += $cr
                $sc = ColStat $shS 'crs' $g
                if ($null -ne $sc -and $d2.Count -lt 3) { $d2 += '「' + $g.Key + '」のセッションの作成は最大 ' + (NumTxt $sc.Max) + ' 件/秒・期間中 ' + (N0 $cr) + ' 件' }
            }
            $t4 = ''; if ($d1.Count -gt 0) { $t4 = ($d1 -join '。') + '。セッションはタイムアウト (既定 30 分) まで残るため、負荷が終わってもすぐには減りません。' }
            Add-Chart 'アクティブなセッション' '個' '#,##0' $s1 -desc $t4
            $t5 = ''; if ($d2.Count -gt 0) { $t5 = ($d2 -join '。') + '。' }
            if ($reqAll -gt 0 -and $crAll -gt 0) { $t5 += 'リクエスト 1 件あたり ' + (N2 ($crAll / $reqAll)) + ' 件のセッションを作っています' + $(if ($crAll / $reqAll -ge 0.5) { ' (多い: JMeter に HTTP Cookie マネージャーが無い、またはアプリが不要なセッションを作っている可能性があります)' } else { '' }) + '。' }
            elseif ($crAll -le 0) { $t5 += '期間中に新しいセッションは作られていません。' }
            Add-Chart 'セッションの作成 毎秒' '件/秒' '#,##0.0' $s2 -desc $t5
        }
    }
    # ---- ① IO ワーカー・スレッドプール ----
    $shI = $SM['iow']; $shT = $SM['tp']
    if ($null -ne $shI -or $null -ne $shT) {
        Add-ChartSection '① IO ワーカー・スレッドプール'
        if ($null -ne $shI) {
            foreach ($g in $shI.Groups) {
                $bs = ColStat $shI 'bt' $g; $mp = Z (ColLast $shI 'mp' $g); $qm = Z (ColMax $shI 'q' $g)
                $hit = 0; if ($mp -gt 0) { foreach ($v in (ColVals $shI 'bt' $g)) { if ($v -ge $mp) { $hit++ } } }
                $t1 = ''
                if ($null -ne $bs) {
                    $t1 = (SD 'タスクスレッド (HTTP の処理スレッド) の使用中' $shI 'bt' $g '') + $(if ($mp -gt 0) { ' で、上限 ' + (N0 $mp) + ' の最大 ' + (P0 ($bs.Max / $mp)) } else { '' }) + ' でした。'
                    if ($hit -gt 0) { $t1 += '上限に達した取得が ' + $hit + ' 回あり、リクエストがキューで待たされています (遅い処理・DB の待ちと task-max-threads を確認してください)。' }
                    elseif ($qm -gt 0) { $t1 += 'キューの待ちが最大 ' + (N0 $qm) + ' 件ありました。' }
                    else { $t1 += 'キューの待ちは無く、HTTP の処理スレッドは足りています。' }
                }
                Add-Chart ('IO ワーカー「' + $g.Key + '」：タスクスレッド') 'スレッド' '#,##0' @((Sr '使用中' $shI 'bt' $g), (Sr '上限' $shI 'mp' $g), (Sr 'キュー' $shI 'q' $g)) -desc $t1
                $t2 = SD '接続数' $shI 'cc' $g ''
                if ($t2 -ne '') {
                    $t2 += ' でした。JMeter などから張られた HTTP の接続の数です (Keep-Alive で接続を使い回すと JMeter のスレッド数に近くなります)。'
                    if ((TrDir $shI 'cc' $g) -eq 'up') { $t2 += '期間の終わりにかけて増えています。' }
                }
                Add-Chart ('IO ワーカー「' + $g.Key + '」：接続数') '接続' '#,##0' @((Sr '接続数' $shI 'cc' $g)) -desc $t2
            }
        }
        if ($null -ne $shT) {
            $s1 = @(); $d1 = @()
            foreach ($g in $shT.Groups) {
                if ((Z (ColMax $shT 'ac' $g)) -gt 0 -or (Z (ColMax $shT 'q' $g)) -gt 0) {
                    $kk = $g.Key -split "`t"; $pl = $POOLL[$kk[0]]; if ($null -eq $pl) { $pl = $kk[0] }
                    $s1 += Sr ($pl + ' ' + $kk[1]) $shT 'ac' $g
                    if ($d1.Count -lt 4) {
                        $x = '「' + $pl + ' ' + $kk[1] + '」は実行中 最大 ' + (N0 (ColMax $shT 'ac' $g)) + ' / 上限 ' + (N0 (ColLast $shT 'mx' $g))
                        $qm = Z (ColMax $shT 'q' $g); $rj = Z (ColSum $shT 'rj' $g)
                        if ($qm -gt 0) { $x += '・キュー 最大 ' + (N0 $qm) }
                        if ($rj -gt 0) { $x += '・拒否 ' + (N0 $rj) + ' 件' }
                        $d1 += $x
                    }
                }
            }
            $t3 = ''; if ($d1.Count -gt 0) { $t3 = ($d1 -join '、') + ' でした。上限に達するとタスクはキューで待ち、キューも満杯になると拒否されます (EJB)。' }
            Add-Chart 'EE・EJB のスレッドプール：実行中' 'スレッド' '#,##0' $s1 -desc $t3
        }
    }
    # ---- ① トランザクション ----
    $sh = $SM['tx']
    if ($null -ne $sh) {
        Add-ChartSection '① トランザクション'
        $t1 = SD 'コミット' $sh 'tps' $null ' 件/秒'; if ($t1 -ne '') { $t1 += ' (期間中 ' + (N0 (ColSum $sh 'c')) + ' 件) でした。' }
        Add-Chart 'コミット 毎秒' '件/秒' '#,##0' @((Sr 'コミット' $sh 'tps')) -desc $t1
        $xab = Z (ColSum $sh 'a'); $xto = Z (ColSum $sh 'to'); $xhs = Z (ColSum $sh 'hs')
        if ($xab + $xto + $xhs -le 0) { $t2 = '期間中に中断 (ロールバック)・タイムアウト・ヒューリスティックはありませんでした (0 のまま)。' }
        else {
            $t2 = '中断が ' + (N0 $xab) + ' 件 (アプリ ' + (N0 (ColSum $sh 'ar')) + '・リソース ' + (N0 (ColSum $sh 'rr')) + '・システム ' + (N0 (ColSum $sh 'sr')) + ')、タイムアウトが ' + (N0 $xto) + ' 件、ヒューリスティックが ' + (N0 $xhs) + ' 件ありました。'
            $t2 += $(if ($xto + $xhs -gt 0) { 'タイムアウト・ヒューリスティックは要対応です。' } else { 'アプリのロールバック (業務エラーなど) なら、想定どおりかを確認してください。' })
        }
        if (-not ($sh.C.ContainsKey('a') -and $sh.C.ContainsKey('to') -and $sh.C.ContainsKey('hs'))) { $t2 = '' }
        Add-Chart '中断・タイムアウト（区間）' '件' '#,##0' @((Sr '中断' $sh 'a'), (Sr 'タイムアウト' $sh 'to'), (Sr 'ヒューリスティック' $sh 'hs')) -desc $t2
        $t3 = SD '実行中のトランザクション' $sh 'inf' $null ' 件'
        if ($t3 -ne '') {
            $lst = Z (ColLast $sh 'inf'); $t3 += '・最後 ' + (N0 $lst) + ' 件でした。'
            if ((TrDir $sh 'inf') -eq 'up' -and $lst -gt 0) { $t3 += '期間の終わりにかけて増えており、終わらないトランザクション (ロック待ち・長い処理) がある可能性があります。' }
            elseif ($lst -le 0) { $t3 += '最後は 0 に戻っており、残り続けるトランザクションはありません。' }
        }
        Add-Chart '実行中のトランザクション' '件' '#,##0' @((Sr '実行中' $sh 'inf')) -desc $t3
    }
    # ---- ① JVM (jboss-cli) ----
    $sh = $SM['jvm']
    if ($null -ne $sh) {
        Add-ChartSection '① JVM（jboss-cli）'
        $t1 = SD 'ライブスレッド' $sh 'lt' $null ''
        if ($t1 -ne '') {
            $t1 += '・最後 ' + (N0 (ColLast $sh 'lt')) + ' でした。'
            $tr = TrendOf $sh 'lt'
            if ($null -ne $tr -and $tr.Dir -eq 'up') { $t1 += '期間の最初の 4 分の 1 の平均 ' + (N0 $tr.First) + ' → 最後の 4 分の 1 の平均 ' + (N0 $tr.Last) + ' に増えています。負荷が終わっても減らない場合はスレッドのリークを疑います。' }
            else { $t1 += '期間を通して増え続けてはいません。' }
            $osm = ColMax $sh 'os'; if ($null -ne $osm) { $t1 += 'OS から見たスレッド数 (JVM 内部のスレッドを含む) は最大 ' + (N0 $osm) + ' です。' }
        }
        Add-Chart 'スレッド数' 'スレッド' '#,##0' @((Sr 'ライブ' $sh 'lt'), (Sr 'デーモン' $sh 'dt'), (Sr 'OS' $sh 'os')) -desc $t1
        $hmx = ColLast $sh 'hm'; $hus = ColStat $sh 'hu'
        $t2 = SD 'ヒープの使用' $sh 'hu' $null ' MB'
        if ($t2 -ne '') {
            if ($null -ne $hmx -and $hmx -gt 0) { $t2 += ' で、上限 ' + (N0 $hmx) + ' MB の最大 ' + (P0 ($hus.Max / $hmx)) }
            $t2 += ' でした。GC のたびに下がる (のこぎり状の) 動きは正常です。' + $heapTail
        }
        Add-Chart 'ヒープ（MB）' 'MB' '#,##0' @((Sr '使用' $sh 'hu'), (Sr '確保' $sh 'hc'), (Sr '上限' $sh 'hm')) -desc $t2
        $t3 = SD '処理中のリクエスト' $sh 'ar' $null ' 件'; if ($t3 -ne '') { $t3 += ' でした (同時に処理していたリクエストの数。request-controller)。' }
        Add-Chart '処理中のリクエスト' '件' '#,##0' @((Sr '処理中' $sh 'ar')) -desc $t3
        $cliFail = ColCount $sh 'ok' { param($v) $v -eq 0 }
        $t4 = SD 'jboss-cli の応答時間' $sh 'ms' $null ' ms'
        if ($t4 -ne '') {
            $t4 += ' でした。'
            if ($cliFail -gt 0) { $t4 += 'jboss-cli が応答しなかった回が ' + $cliFail + ' 回あります (JBoss の高負荷・長い GC の停止・停止中)。' }
            if ((Z (ColMax $sh 'ms')) -ge 5000) { $t4 += '5 秒以上かかった回があり、JBoss が高負荷か GC で止まっていた可能性があります。' }
            elseif ($cliFail -eq 0) { $t4 += '負荷中も管理インターフェースは応答しており、収集の遅れはありません。' }
        }
        Add-Chart 'jboss-cli の応答時間（ミリ秒）' 'ミリ秒' '#,##0' @((Sr '応答時間' $sh 'ms')) -desc $t4
        $laS = ColStat $sh 'la'; $apL = ColLast $sh 'ap'
        $laSr = $(if ($null -ne $laS -and $laS.Max -ge 0) { Sr 'ロードアベレージ' $sh 'la' } else { $null })
        $apSr = $(if ($null -ne $apL -and [double]$apL -gt 0) { Sr 'CPU 数（JVM）' $sh 'ap' } else { $null })
        if ($null -ne $laSr -or $null -ne $apSr) {
            $t5 = ''
            if ($null -ne $laSr) {
                $t5 = SD 'ロードアベレージ (直近 1 分、jboss-cli)' $sh 'la' $null ''
                if ($null -ne $apSr) {
                    $t5 += '、JVM が認識している CPU 数 (availableProcessors) は ' + (N0 $apL) + ' です。'
                    $t5 += $(if ($laS.Max -gt [double]$apL) { 'JVM の CPU 数を超えた時間があり、CPU または I/O の待ちが発生していた可能性があります。' } else { 'JVM の CPU 数以内でした。' })
                } else { $t5 += ' でした。' }
            } else {
                $t5 = 'JVM が認識している CPU 数 (availableProcessors) は ' + (N0 $apL) + ' でした (ロードアベレージは未取得または対象外)。'
            }
            Add-Chart 'ロードアベレージ・CPU 数（JVM）' '' '#,##0.0' @($laSr, $apSr) -desc $t5
        }
    }
    # ---- ② ヒープ・GC (jstat) ----
    $sh = $SM['js']
    if ($null -ne $sh) {
        Add-ChartSection '② ヒープ・GC（jstat）'
        $t1 = SD 'ヒープの使用（合計）' $sh 'hu' $null ' MB'
        if ($t1 -ne '') {
            $t1 += ' でした。'
            $ouS = ColStat $sh 'ou'; $opmS = ColStat $sh 'opm'
            if ($null -ne $ouS) { $t1 += 'Old の使用は最大 ' + (N0 $ouS.Max) + ' MB' + $(if ($null -ne $opmS) { ' (最大ヒープ ' + (N0 $maxHeapMB) + ' MB の ' + (P0 $opmS.Max) + ')' } else { '' }) + '。' }
            $trO = Trough $sh 'ou'
            if ($null -ne $trO) {
                $oUp = ($trO.Late - $trO.Early -ge [Math]::Max(1.0, $trO.Early * 0.2))
                $t1 += 'Old の下限は期間の前半 ' + (N0 $trO.Early) + ' MB → 後半 ' + (N0 $trO.Late) + ' MB'
                if ($oUp -and -not $oldCol) { $t1 += ' に増えていますが、期間中に Old の回収 (並行マーキング・Full GC) が無かったためで、回収されれば下がります。' }
                elseif ($oUp) { $t1 += ' に増えており、Old の回収の後も下がりきらない分が増えています。' }
                else { $t1 += ' で、大きくは増えていません。' }
            }
            $t1 += 'Eden は Young GC のたびに 0 近くまで下がります。' + $heapTail
        }
        Add-Chart 'ヒープ使用量（MB）' 'MB' '#,##0' @((Sr '使用（合計）' $sh 'hu'), (Sr 'Old 使用' $sh 'ou'), (Sr 'Eden 使用' $sh 'eu'), (Sr '容量（合計）' $sh 'hc')) -desc $t1
        # 期間の回数はサマリーと同じ、打ち切り (-MaxRows) 前の全行の増分 (シートの列の合計はシートに載せた行だけになるため)
        $xyn = $(if ($null -ne $jsD_ygc) { $jsD_ygc.Sum } else { Z (ColSum $sh 'yn') }); $xfn = $(if ($null -ne $jsD_fgc) { $jsD_fgc.Sum } else { Z (ColSum $sh 'fn') }); $xcn = $(if ($null -ne $jsD_cgc) { $jsD_cgc.Sum } else { Z (ColSum $sh 'cn') })
        $t2 = 'Young GC は期間中 ' + (N0 $xyn) + ' 回 (1 区間の最大 ' + (N0 (ColMax $sh 'yn')) + ' 回)' + $(if ($sh.C.ContainsKey('cn')) { '、Concurrent GC の停止 (G1 の並行マーキングの Remark・Cleanup。1 回の並行マーキングで 2 回) は ' + (N0 $xcn) + ' 回' + $(if ($jfrConcN -gt 0) { ' (JFR の並行マーキングは ' + (N0 $jfrConcN) + ' 回)' } else { '' }) } else { '' }) + '、Full GC は ' + (N0 $xfn) + ' 回でした。'
        $t2 += $(if ($xfn -gt 0) { 'Full GC はアプリ全体を長く止めるため要対応です。「最後の GC の原因」は、その区間で最後に起きた GC の原因です。同じ区間に Young GC があると Full GC の原因とは限りません。JFR があるときは GC ごとの原因で数えます。' } else { 'Full GC は起きていません。Young GC が負荷に合わせて増えるのは正常です。' })
        if (-not $sh.C.ContainsKey('fn') -or -not $sh.C.ContainsKey('yn')) { $t2 = '' }
        Add-Chart 'GC 回数（区間）' '回' '#,##0' @((Sr 'Young' $sh 'yn'), (Sr 'Full' $sh 'fn'), (Sr 'Concurrent' $sh 'cn')) -desc $t2
        $t3 = SD '1 区間の GC 時間' $sh 'gt' $null ' ms'
        if ($t3 -ne '') {
            $t3 += ' でした。'
            if ($null -ne $gRate) { $t3 += '期間全体の GC 時間率 (アプリが GC で止まっていた割合の目安) は ' + (P1 $gRate) + $(if ($gRate -ge 0.05) { ' で、目安の 5% を超えています (ヒープ不足・オブジェクトの作りすぎ)。' } elseif ($gRate -ge 0.02) { ' で、やや高めです (目安 2% 未満)。' } else { ' で、GC の負担は小さい状態です。' }) }
            # (平均停止は期間の Young GC の時間の合計 ÷ 回数。サマリーの主要指標・詳細分析と同じ値)
            $yaS = ColStat $sh 'ya'; if ($null -ne $yaAll) { $t3 += 'Young GC 1 回の平均停止は ' + (N1 $yaAll) + ' ms' + $(if ($null -ne $yaS) { ' (区間ごとの平均の最大 ' + (N1 $yaS.Max) + ' ms)' } else { '' }) + ' です。' }
        }
        Add-Chart 'GC 時間（区間、ミリ秒）' 'ミリ秒' '#,##0' @((Sr 'GC 合計' $sh 'gt'), (Sr 'Young' $sh 'yt'), (Sr 'Full' $sh 'ft')) -desc $t3
        $t4 = SD 'メタスペースの使用' $sh 'mu' $null ' MB'
        if ($t4 -ne '') {
            $t4 += '。最初 ' + (N1 (FirstV $sh 'mu')) + ' MB → 最後 ' + (N1 (ColLast $sh 'mu')) + ' MB'
            $t4 += $(if ((TrDir $sh 'mu') -eq 'up') { ' で、期間中も増えています (クラスのロードが続いています。再デプロイ・動的なクラスの生成を確認してください)。' } else { ' で、安定しています (起動後のクラスのロードは落ち着いています)。' })
        }
        Add-Chart 'メタスペース（MB）' 'MB' '#,##0' @((Sr '使用' $sh 'mu'), (Sr '容量' $sh 'mc'), (Sr 'CCS 使用' $sh 'cu')) -desc $t4
        $t5 = SD '1 区間のセーフポイント停止' $sh 'spt' $null ' ms'
        if ($t5 -ne '') {
            $t5 += ' でした。'
            # (サマリーの主要指標「セーフポイント停止率」と同じ、打ち切り前の全行の停止時間 ÷ 同じ行の経過秒)
            if ($null -ne $sptEl -and $sptEl -gt 0 -and $null -ne $spt) { $t5 += '期間全体の停止率は ' + (P1 ($spt / 1000 / $sptEl)) + ' です (GC の停止を含みます。GC 時間より大幅に多い場合は、GC 以外の停止 (スレッドダンプ・コードの最適化の取り消しなど) があります)。' }
        }
        Add-Chart 'セーフポイント停止（区間、ミリ秒）' 'ミリ秒' '#,##0' @((Sr '停止' $sh 'spt'), (Sr '同期待ち' $sh 'sps')) -desc $t5
        $cmpSum = Z (ColSum $sh 'cmp')
        $t6 = ''
        if ($sh.C.ContainsKey('cmp')) {
            if ($cmpSum -le 0) { $t6 = '期間中に JIT コンパイルはありませんでした (ウォームアップは終わっています)。' }
            else {
                $t6 = (SD '1 区間のコンパイル数' $sh 'cmp' $null ' 件') + '。期間中 ' + (N0 $cmpSum) + ' 件・合計 ' + (N0 (ColSum $sh 'cmt')) + ' ms です。'
                $dj = TrDir $sh 'cmp'
                $t6 += $(if ($dj -eq 'down') { '起動直後・負荷の始めに多く、その後は減っています (ウォームアップが終わった状態)。' } elseif ($dj -eq 'up') { '期間の後半にもコンパイルが増えています (新しい処理が動き始めた、またはウォームアップ中)。' } else { '期間を通して同じくらい続いています。' })
            }
        }
        Add-Chart 'JIT コンパイル（区間）' '件 / ミリ秒' '#,##0' @((Sr 'コンパイル数' $sh 'cmp'), (Sr 'コンパイル時間 ms' $sh 'cmt')) -desc $t6
    }
    # ---- ② JFR ----
    $shG = $SM['jgc']; $shF = $SM['jst']
    if ($null -ne $shG -or $null -ne $shF) {
        Add-ChartSection '② JFR（GC の停止・JVM の統計）'
        if ($null -ne $shG) {
            $lpS = $gLp; $t1 = ''
            if ($null -ne $lpS) {
                $t1 = 'GC ' + (N0 $lpS.N) + ' 回の、1 回ごとの最長停止は最大 ' + (N1 $lpS.Max) + ' ms' + $(if ($shG.Truncated) { ' (集計は指定期間の全件、グラフは先頭 ' + $MaxRows + ' 件)' } else { PeakP $shG 'lp' }) + '・95% 値 ' + (N1 $lpS.P95) + ' ms・平均 ' + (N1 $lpS.Avg) + ' ms でした。'
                $t1 += $(if ($lpS.Max -ge 1000) { '1 秒以上アプリが止まった GC があり、要対応です。' } elseif ($lpS.Max -ge 200) { 'G1 の停止目標 200 ms を超えた GC があります。' } else { 'すべて 200 ms (G1 の停止目標) 未満です。' })
            }
            Add-Chart 'GC ごとの停止時間（ミリ秒）' 'ミリ秒' '#,##0' @((Sr '最長停止' $shG 'lp')) -desc $t1
            $haS2 = ColStat $shG 'ha'; $t2 = ''
            if ($null -ne $haS2) {
                $t2 = (SD 'GC 直後のヒープ' $shG 'ha' $null ' MB') + '・95% 値 ' + (N0 $haS2.P95) + ' MB' + $(if ($null -ne $maxHeapMB -and $maxHeapMB -gt 0) { ' (最大ヒープ ' + (N0 $maxHeapMB) + ' MB の ' + (P0 ($haS2.P95 / $maxHeapMB)) + ')' } else { '' }) + ' でした。GC 直後のヒープは、その時点で使われ続けているデータの量に近い値です。'
                $trH = Trough $shG 'ha'
                if ($null -ne $trH) { $t2 += '下限は期間の前半 ' + (N0 $trH.Early) + ' MB → 後半 ' + (N0 $trH.Late) + ' MB' + $(if ($trH.Late - $trH.Early -ge [Math]::Max(1.0, $trH.Early * 0.2)) { ' に増えています。' } else { ' で、大きくは増えていません。' }) }
                # (世代別の GC で Old の回収が無いと、GC 直後の値にも回収前の古いオブジェクトが残る。詳細分析のライブデータ量と同じ扱い)
                if ($genGc -and -not $oldCol) { $t2 += 'ただし期間中に Old の回収 (並行マーキング・Full GC) が無かったため、GC 直後の値にも回収前の古いオブジェクトが含まれます (実際に使われ続けているデータはこれ以下)。' }
                if ($null -ne $maxHeapMB -and $maxHeapMB -gt 0 -and $haS2.P95 / $maxHeapMB -ge 0.85) { $t2 += 'GC の直後でも最大ヒープの 85% 以上が使われており、ヒープ不足・メモリリークの可能性があります。' }
                $t2 += $heapTail
            }
            Add-Chart 'GC 直後のヒープ（MB）' 'MB' '#,##0' @((Sr 'GC 後' $shG 'ha'), (Sr '確保' $shG 'hc'), (Sr '最大' $shG 'mh')) -desc $t2
        }
        if ($null -ne $shF) {
            $jtS = ColStat $shF 'jt'; $mtS = ColStat $shF 'mt'; $t3 = ''
            if ($null -ne $jtS) { $t3 = 'JVM (user + system) は最大 ' + (N1 $jtS.Max) + '%' + (PeakP $shF 'jt') + '・平均 ' + (N1 $jtS.Avg) + '%' }
            if ($null -ne $mtS) { $t3 += $(if ($t3 -ne '') { '、' } else { '' }) + 'マシン全体は最大 ' + (N1 $mtS.Max) + '%' }
            if ($t3 -ne '') { $t3 += ' でした (この JVM が見ている CPU 全体を 100% とした値)。' }
            Add-Chart 'JVM の CPU（%、全 CPU）' '%' '#,##0' @((Sr 'JVM 合計' $shF 'jt'), (Sr 'JVM user' $shF 'ju'), (Sr 'JVM system' $shF 'js'), (Sr 'マシン全体' $shF 'mt')) 100 -desc $t3
            $thsSr = Sr 'スロットリング回数' $shF 'ths'; $tmsSr = Sr 'スロットリング ms' $shF 'tms'
            if ($null -ne $thsSr -or $null -ne $tmsSr) {
                $thsSum = Z (ColSum $shF 'ths'); $tmsSum = Z (ColSum $shF 'tms')
                $tThr = 'JFR の CPU スロットリング (cgroup 上限による制限) は期間中 ' + (N0 $thsSum) + ' 回・合計 ' + (N1 $tmsSum) + ' ms'
                $tThr += $(if ($thsSum -gt 0 -or $tmsSum -gt 0) { ' でした。CPU の上限で JVM が止められた時間があります (注意)。' } else { ' でした (制限は発生していません)。' })
                Add-Chart 'CPU スロットリング（JFR、区間）' '回 / ミリ秒' '#,##0.0' @($thsSr, $tmsSr) -desc $tThr
            }
            $exS = ColStat $shF 'exs'; $t4 = ''
            if ($null -ne $exS) { $t4 = (SD '例外の発生' $shF 'exs' $null ' 件/秒') + $(if ($exS.Avg -ge 100) { ' で、平均が毎秒 100 件を超えています。スタックトレースの作成で CPU を使っているため、JFR を JDK Mission Control で開いて発生源を確認してください。' } else { ' で、多くはありません (目安: 平均 100 件/秒 未満)。' }) }
            Add-Chart '例外の発生（毎秒）' '件/秒' '#,##0' @((Sr '例外' $shF 'exs')) -desc $t4
            $tst = Z (ColSum $shF 'tst'); $cld = Z (ColSum $shF 'cld')
            $t5 = 'スレッドの開始は期間中 ' + (N0 $tst) + ' 本 (1 区間の最大 ' + (N0 (ColMax $shF 'tst')) + ')、クラスのロードは ' + (N0 $cld) + ' 個でした。'
            $trT = TrendOf $shF 'tst'
            if ($null -ne $trT -and $trT.Last -ge 1) { $t5 += '期間の終わりにもスレッドが作られ続けています。スレッドプールを使わずにスレッドを作る処理がある可能性があります。' }
            elseif ($tst -gt 0) { $t5 += '期間の終わりには、スレッドの作成は落ち着いています。' }
            Add-Chart 'スレッドの開始・クラスのロード（区間）' '件' '#,##0' @((Sr 'スレッドの開始' $shF 'tst'), (Sr 'クラスのロード' $shF 'cld')) -desc $t5
            $t6 = SD 'コンテキストスイッチ' $shF 'cs' $null ' 回/秒'
            if ($t6 -ne '') { $t6 += ' でした (OS 全体の値。JBoss のスレッドが CPU を取り上げられた回数は、③ JBoss のスレッドの「非自発的なコンテキストスイッチ」で分かります)。' }
            Add-Chart 'コンテキストスイッチ（毎秒、OS 全体）' '回/秒' '#,##0' @((Sr 'コンテキストスイッチ' $shF 'cs')) -desc $t6
        }
    }
    $jfrTopInsertIdx = $ChartSecs.Count
    # ---- ② スレッドの状態 (jcmd) ----
    $sh = $SM['ts']
    if ($null -ne $sh) {
        Add-ChartSection '② スレッドの状態（jcmd）'
        $t1 = SD '実行可能 (RUNNABLE)' $sh 'ar' $null ''
        if ($t1 -ne '') {
            $abm = Z (ColMax $sh 'ab')
            $t1 += '、待機は最大 ' + (N0 (ColMax $sh 'aw')) + '・時間待機は最大 ' + (N0 (ColMax $sh 'atw')) + '、ブロック (synchronized のロックの取得待ち) は最大 ' + (N0 $abm) + ' でした。'
            $t1 += $(if ($abm -gt 0) { 'ロックの取得待ちのスレッドがありました' + $(if ($AT.ContainsKey('jfr_contention')) { ' (待った場所は「②JFR上位」のロック・待ちの上位で分かります)' } else { '' }) + '。' } else { 'ロックの取得待ちはありませんでした。' })
            $t1 += '実行可能には、ソケットの読み込み (DB の応答待ちなど) で止まっているスレッドも含みます。'
        }
        Add-Chart 'Java スレッドの状態（全体）' 'スレッド' '#,##0' @((Sr '実行可能' $sh 'ar'), (Sr 'ブロック' $sh 'ab'), (Sr '待機' $sh 'aw'), (Sr '時間待機' $sh 'atw')) -desc $t1
        $s1 = @((Sr '全体' $sh 'abz')); foreach ($g in @('http-task', 'http-io', 'ee-ejb', 'jboss', 'other')) { $s1 += Sr (TG $g) $sh ($g + '.b') }
        $t2 = SD '処理中のスレッド (全体)' $sh 'abz' $null ''
        if ($t2 -ne '') {
            $t2 += '。うち HTTP 処理は最大 ' + (N0 (ColMax $sh 'http-task.b')) + $(if ($sh.C.ContainsKey('ee-ejb.b')) { '・EE・EJB は最大 ' + (N0 (ColMax $sh 'ee-ejb.b')) } else { '' }) + ' でした。処理中 = 仕事を待っていない (アイドルのスレッドプールの待ちを除いた) スレッドで、同時に処理していた量の目安です。'
        }
        Add-Chart '処理中のスレッド（用途別）' 'スレッド' '#,##0' $s1 -desc $t2
        $dbwm = Z (ColMax $sh 'dbw'); $hkm = Z (ColMax $sh 'http-task.k')
        if ($dbwm -le 0 -and $hkm -le 0 -and (Z (ColMax $sh 'ab')) -le 0) { $t3 = 'DB 接続の空き待ち・ロックの取得待ちで止まっているスレッドはありませんでした (0 のまま)。' }
        else {
            $t3 = 'DB 接続の空き待ちは最大 ' + (N0 $dbwm) + ' 本' + (PeakP $sh 'dbw') + '、HTTP 処理のスレッドのブロックは最大 ' + (N0 $hkm) + ' 本でした。'
            if ($dbwm -gt 0) { $t3 += 'DB 接続待ちがあるときは、最大プールと、接続を長く持つ処理を確認してください。' }
            if ($hkm -gt 0) { $t3 += 'ブロックはロック (synchronized) の競合です。' }
        }
        Add-Chart 'DB 接続待ち・ロック待ちのスレッド' 'スレッド' '#,##0' @((Sr 'DB 接続待ち' $sh 'dbw'), (Sr 'HTTP 処理のブロック' $sh 'http-task.k'), (Sr 'ブロック（全体）' $sh 'ab')) -desc $t3
    }
    # ---- ② コードキャッシュ・ネイティブメモリ ----
    $shK = $SM['cc']; $shN = $SM['nmt']
    if ($null -ne $shK -or $null -ne $shN) {
        Add-ChartSection '② コードキャッシュ・ネイティブメモリ'
        if ($null -ne $shK) {
            $s1 = @(); foreach ($g in $shK.Groups) { $s1 += Sr $g.Key $shK 'us' $g }
            $tg = $null; foreach ($g in $shK.Groups) { if ($g.Key -like 'CodeCache*') { $tg = $g } }
            if ($null -eq $tg -and $shK.Groups.Count -gt 0) { $tg = $shK.Groups[$shK.Groups.Count - 1] }
            $t1 = ''
            if ($null -ne $tg) {
                $fcm = Z (ColMax $shK 'fc' $tg); $urm = ColMax $shK 'ur' $tg
                $t1 = '「' + $tg.Key + '」の使用量は最後 ' + (N1 (ColLast $shK 'us' $tg)) + ' MB / サイズ ' + (N0 (ColLast $shK 'sz' $tg)) + ' MB (使用率 最大 ' + (P0 $urm) + ') でした。'
                $t1 += $(if ($fcm -gt 0) { '満杯になったことがあり (' + (N0 $fcm) + ' 回)、JIT コンパイルが止まります (要対応: -XX:ReservedCodeCacheSize を増やしてください)。' } elseif ($null -ne $urm -and $urm -ge 0.9) { '満杯に近づいています。' } else { '満杯までの余裕があります。' })
                $t1 += 'JIT のコンパイルが進むにつれて増え、ウォームアップが終わると横ばいになるのが正常です。'
            }
            Add-Chart 'コードキャッシュの使用量（MB）' 'MB' '#,##0' $s1 -desc $t1
        }
        if ($null -ne $shN) {
            $s1 = @((Sr '合計（コミット）' $shN 'tc')); $i = 0
            foreach ($cat in $shN.Order) { $i++; if ($i -gt 6) { break }; $s1 += Sr $cat $shN ('nmt:' + $cat) }
            $t2 = ''; $nf = FirstV $shN 'tc'; $nl = ColLast $shN 'tc'
            if ($null -ne $nf -and $null -ne $nl) {
                $ng = $(if ([double]$nf -gt 0) { ([double]$nl - [double]$nf) / [double]$nf } else { 0.0 })
                $t2 = '合計 (コミット) は最初 ' + (N0 $nf) + ' MB → 最後 ' + (N0 $nl) + ' MB (' + $(if ($ng -ge 0) { '+' } else { '' }) + (P0 $ng) + ')。大きい順: ' + (@($shN.Order | Select-Object -First 4) -join '・') + '。'
                $t2 += $(if ($ng -ge 0.2) { '増え続ける場合は、増えている分類 (Thread = スレッドの増加、Internal・Other = ダイレクトバッファなど) を「②NMT」で確認してください。' } else { '大きな増加はありません。' })
            }
            Add-Chart 'ネイティブメモリ（コミット、MB）' 'MB' '#,##0' $s1 -desc $t2
        }
    }
    # ---- ③ top ----
    $sh = $SM['tops']
    if ($null -ne $sh) {
        Add-ChartSection '③ top'
        $ncpu = DN (M 'container.cpus_online'); if ($null -eq $ncpu -and $null -ne $SM['cpu']) { $ncpu = ColLast $SM['cpu'] 'cpus' }
        $t1 = SD 'ロードアベレージ (1 分)' $sh 'l1' $null ''
        if ($t1 -ne '') {
            $l15m = ColMax $sh 'l15'; if ($null -ne $l15m) { $t1 += '・15 分は最大 ' + (NumTxt $l15m) }
            if ($null -ne $ncpu) { $t1 += '、CPU 数は ' + (N0 $ncpu) + ' です。' + $(if ((Z (ColMax $sh 'l1')) -gt $ncpu) { 'CPU 数を超えた時間があり、CPU (またはディスク I/O) を待つ処理がありました。' } else { 'CPU 数以内です。' }) }
            else { $t1 += ' でした。' }
            $t1 += 'ロードアベレージは VM (タスク) 全体の、実行中・実行待ち・I/O 待ちのプロセスの数の平均です。'
        }
        Add-Chart 'ロードアベレージ・実行中のタスク' '' '#,##0.0' @((Sr '1 分' $sh 'l1'), (Sr '5 分' $sh 'l5'), (Sr '15 分' $sh 'l15'), (Sr '実行中のタスク' $sh 'tr')) -desc $t1
        $t2 = ''
        if ($sh.C.ContainsKey('us')) {
            $idMin = $null; $idS = ColStat $sh 'id'; if ($null -ne $idS) { $idMin = $idS.Min }
            $t2 = 'us (アプリ) は最大 ' + (N1 (ColMax $sh 'us')) + '%・sy (カーネル) は最大 ' + (N1 (ColMax $sh 'sy')) + '%・wa (I/O 待ち) は最大 ' + (N1 (ColMax $sh 'wa')) + '%・st (steal) は最大 ' + (N1 (ColMax $sh 'st')) + '%' + $(if ($null -ne $idMin) { '・id (アイドル) は最小 ' + (N1 $idMin) + '%' } else { '' }) + ' でした (VM 全体の CPU を 100%)。'
            $cu0 = [int]$sh.C['us'] - 1; $cs0 = $(if ($sh.C.ContainsKey('sy')) { [int]$sh.C['sy'] - 1 } else { -1 }); $busyMax = 0.0
            foreach ($row in $sh.Rows) { $u0 = $row[$cu0]; if ($null -eq $u0 -or $u0 -is [string]) { continue }; $y0 = 0.0; if ($cs0 -ge 0 -and $null -ne $row[$cs0] -and $row[$cs0] -isnot [string]) { $y0 = [double]$row[$cs0] }; if ([double]$u0 + $y0 -gt $busyMax) { $busyMax = [double]$u0 + $y0 } }
            if ($busyMax -ge 90) { $t2 += 'us + sy が 90% 以上になった時間があり、VM の CPU をほぼ使い切っています。' } else { $t2 += 'us + sy の最大は ' + (N0 $busyMax) + '% で、VM の CPU には空きがあります。' }
            $stS = ColStat $sh 'st'; if ($null -ne $stS -and $stS.P95 -ge 10) { $t2 += 'steal が多く、ほかの VM に CPU を取られています。' }
            if ((Z (ColMax $sh 'wa')) -ge 10) { $t2 += 'I/O 待ちが多い時間があります。' }
        }
        Add-Chart 'CPU の内訳（%、全 CPU）' '%' '#,##0' @((Sr 'us' $sh 'us'), (Sr 'sy' $sh 'sy'), (Sr 'wa' $sh 'wa'), (Sr 'st' $sh 'st'), (Sr 'id' $sh 'id')) 100 -desc $t2
        $t3 = SD 'JBoss' $sh 'pj' $null '%'
        if ($t3 -ne '') {
            $t3 += ' (100% = CPU 1 個分)'
            $pcS = ColStat $sh 'pc'; $poS = ColStat $sh 'po'
            if ($null -ne $pcS) { $t3 += '、収集処理は平均 ' + (N1 $pcS.Avg) + '%' }
            if ($null -ne $poS) { $t3 += '・その他は平均 ' + (N1 $poS.Avg) + '%' }
            $t3 += ' でした。収集処理は jboss-cli・jstat・jcmd・perf-metrics (このレポートのための収集) の負荷です。'
        }
        Add-Chart 'プロセス別の CPU（%、1 コア = 100）' '%' '#,##0' @((Sr 'JBoss' $sh 'pj'), (Sr '収集処理' $sh 'pc'), (Sr 'その他' $sh 'po')) -desc $t3
        if ($sh.C.ContainsKey('t1')) {
            $t4 = SD '1 位スレッド' $sh 't1' $null '%'
            $tsumS = ColStat $sh 'tsum'
            if ($null -ne $tsumS) { $t4 += '、上位スレッド合計は最大 ' + (NumTxt $tsumS.Max) + '%・平均 ' + (NumTxt $tsumS.Avg) + '%' }
            if ($t4 -ne '') { $t4 += ' でした (100% = CPU 1 個分。詳細は「③topスレッド」)。' }
            $shTt = $SM['topt']
            if ($null -ne $shTt -and $shTt.C.ContainsKey('cpu') -and $shTt.C.ContainsKey('nm')) {
                $ccTt = [int]$shTt.C['cpu'] - 1; $cnTt = [int]$shTt.C['nm'] - 1; $ciTt = $(if ($shTt.C.ContainsKey('tid')) { [int]$shTt.C['tid'] - 1 } else { -1 })
                $thrMax = @{}
                foreach ($row in $shTt.Rows) {
                    $cv = $row[$ccTt]; $nm = [string]$row[$cnTt]
                    if ($null -eq $cv -or $cv -is [string] -or $nm -eq '') { continue }
                    $tidStr = $(if ($ciTt -ge 0 -and $null -ne $row[$ciTt]) { [string]$row[$ciTt] } else { '' })
                    $tk = $nm + "`t" + $tidStr
                    $dv = [double]$cv
                    if (-not $thrMax.ContainsKey($tk) -or $dv -gt $thrMax[$tk].M) { $thrMax[$tk] = [pscustomobject]@{ N = $nm; T = $tidStr; M = $dv } }
                }
                $topList = @($thrMax.Values | Sort-Object -Property @{ Expression = { $_.M }; Descending = $true }, @{ Expression = { $_.N } }, @{ Expression = { $_.T } } | Select-Object -First 3)
                if ($topList.Count -gt 0) {
                    $t4 += 'ピーク上位: ' + (@($topList | ForEach-Object { $_.N + $(if ($_.T -ne '') { ' (TID ' + $_.T + ')' } else { '' }) + ' ' + (N1 $_.M) + '%' }) -join '・') + '。'
                }
            }
            Add-Chart '上位スレッドの CPU（%、1 コア = 100）' '%' '#,##0' @((Sr '1 位スレッド' $sh 't1'), (Sr '上位合計' $sh 'tsum')) -desc $t4
        }
    }
    # ---- ③ JBoss のスレッド (用途別) ----
    $sh = $SM['jt']
    if ($null -ne $sh) {
        Add-ChartSection '③ JBoss のスレッド（用途別）'
        $s1 = @((Sr '全体' $sh 'ac')); foreach ($g in @('http-task', 'http-io', 'ee-ejb', 'jboss', 'gc', 'jit')) { $s1 += Sr (TG $g) $sh ($g + '.c') }
        $t1 = SD 'JBoss 全体' $sh 'ac' $null ' コア'
        if ($t1 -ne '') {
            $gl = @()
            foreach ($g in @('http-task', 'http-io', 'ee-ejb', 'jboss', 'gc', 'jit', 'jfr', 'vm', 'other')) { $st0 = ColStat $sh ($g + '.c'); if ($null -ne $st0 -and $st0.Avg -gt 0) { $gl += [pscustomobject]@{ N = (TG $g); A = $st0.Avg } } }
            $gl = @($gl | Sort-Object -Property A -Descending)
            if ($gl.Count -gt 0) { $t1 += '。用途別の平均は ' + (@($gl | Select-Object -First 4 | ForEach-Object { $_.N + ' ' + (N2 $_.A) }) -join '・') + ' コア' }
            $acS = ColStat $sh 'ac'; $gcA = ColStat $sh 'gc.c'
            if ($null -ne $acS -and $null -ne $gcA -and $acS.Avg -gt 0.05) { $t1 += ' (GC は全体の ' + (P0 ($gcA.Avg / $acS.Avg)) + ')' }
            $t1 += ' です。1.0 = CPU 1 個を使い切った量です。'
        }
        Add-Chart 'JBoss の CPU（コア、用途別）' 'コア' '#,##0.0' $s1 -desc $t1
        $sAux = @(); $auxParts = @()
        foreach ($g in @('jfr', 'vm', 'other')) {
            $srA = Sr (TG $g) $sh ($g + '.c')
            if ($null -ne $srA) { $sAux += $srA; $auxParts += (TG $g) + ' 最大 ' + (NumTxt $srA.M) + '・平均 ' + (NumTxt $srA.A) }
        }
        if ($sAux.Count -gt 0) {
            $t1b = ($auxParts -join '、') + ' コアでした (主用途に埋もれないよう、JFR・JVM 内部・その他を別軸で表示しています)。'
            Add-Chart 'JBoss の CPU（コア、補助用途別）' 'コア' '#,##0.0' $sAux -desc $t1b
        }
        $s1 = @(); foreach ($g in @('http-task', 'http-io', 'ee-ejb', 'jboss', 'gc', 'jit', 'other')) { $s1 += Sr (TG $g) $sh ($g + '.n') }
        $nl0 = @(); foreach ($g in @('http-task', 'http-io', 'ee-ejb', 'gc', 'jit')) { $x = ColMax $sh ($g + '.n'); if ($null -ne $x) { $nl0 += (TG $g) + ' ' + (N0 $x) } }
        $t2 = ''
        if ($nl0.Count -gt 0) {
            $t2 = 'スレッド数の最大は ' + ($nl0 -join '・') + ' 本でした。GC・JIT・HTTP I/O のスレッド数は、JVM が認識した CPU 数から決まります。'
            if ((TrDir $sh 'http-task.n') -eq 'up') { $t2 += 'HTTP 処理のスレッドは負荷に合わせて増えています (上限は ①IOワーカー の task-max-threads)。' }
        }
        Add-Chart 'JBoss のスレッド数（用途別）' 'スレッド' '#,##0' $s1 -desc $t2
        $t3 = SD '実行中 (R) のスレッド' $sh 'ar' $null ''
        if ($t3 -ne '') { $dm = Z (ColMax $sh 'ad'); $t3 += '、ディスク待ち (D) は最大 ' + (N0 $dm) + ' でした。' + $(if ($dm -gt 0) { 'ディスク I/O の待ち (ログの出力先 EFS への書き込みなど) がありました。' } else { 'ディスク I/O の待ちはありませんでした。' }) }
        Add-Chart '実行中・ディスク待ちのスレッド' 'スレッド' '#,##0' @((Sr '実行中 (R)' $sh 'ar'), (Sr 'ディスク待ち (D)' $sh 'ad')) -desc $t3
        $t4 = SD 'JBoss 全体' $sh 'av' $null ' 回/秒'
        if ($t4 -ne '') {
            $hv = ColMax $sh 'http-task.v'; $gv = ColMax $sh 'gc.v'
            if ($null -ne $hv -or $null -ne $gv) { $t4 += '。うち HTTP 処理は最大 ' + (N0 $hv) + '・GC は最大 ' + (N0 $gv) + ' 回/秒' }
            $t4 += ' でした。実行中に CPU を取り上げられた回数で、CPU の使用量が取り分に近い時間に多い場合は CPU が足りていません。'
        }
        Add-Chart '非自発的なコンテキストスイッチ（毎秒）' '回/秒' '#,##0' @((Sr '全体' $sh 'av'), (Sr 'HTTP 処理' $sh 'http-task.v'), (Sr 'GC' $sh 'gc.v')) -desc $t4
    }
    # ---- ③ ファイル記述子・TCP ----
    $sh = $SM['fd']
    if ($null -ne $sh) {
        Add-ChartSection '③ ファイル記述子・TCP'
        $cwm = Z (ColMax $sh 'cw')
        $t1 = '確立 (受信側 = JMeter などからの接続) は最大 ' + (N0 (ColMax $sh 'ti')) + ' 本・(送信側 = DB などへの接続) は最大 ' + (N0 (ColMax $sh 'to')) + ' 本、CLOSE_WAIT は最大 ' + (N0 $cwm) + ' 本でした。'
        $t1 += $(if ($cwm -gt 0) { 'CLOSE_WAIT が残り続ける場合は、HTTP クライアント・DB 接続などのクローズ漏れです。' } else { 'CLOSE_WAIT (閉じ忘れの接続) はありません。' })
        Add-Chart 'TCP 接続（JBoss）' '本' '#,##0' @((Sr '確立（受信側）' $sh 'ti'), (Sr '確立（送信側）' $sh 'to'), (Sr 'CLOSE_WAIT' $sh 'cw')) -desc $t1
        $t2 = SD 'TIME_WAIT (タスク全体)' $sh 'tw' $null ' 本'
        if ($t2 -ne '') { $t2 += $(if ((Z (ColMax $sh 'tw')) -ge 1000) { ' で、1000 本以上あります。接続を使い回さずに張り直しています (JMeter の Keep-Alive を確認してください)。' } else { ' でした。' }) }
        $fdm = ColMax $sh 'fd'; $fdl = ColLast $sh 'fl'
        if ($null -ne $fdm) {
            $t2 += 'ファイル記述子は最大 ' + (N0 $fdm) + ' 個' + $(if ($null -ne $fdl -and $fdl -gt 0) { ' (上限 ' + (N0 $fdl) + ' の ' + (P1 ($fdm / $fdl)) + ')' } else { '' }) + $(if ($null -ne $fdl -and $fdl -gt 0 -and $fdm / $fdl -ge 0.8) { ' で、上限に近づいています (クローズ漏れを確認してください)。' } else { ' です。' })
            if ((TrDir $sh 'fd') -eq 'up') { $t2 += 'ファイル記述子は期間の終わりにかけて増えています。' }
        }
        Add-Chart 'TIME_WAIT（タスク全体）・ファイル記述子' '個' '#,##0' @((Sr 'TIME_WAIT' $sh 'tw'), (Sr 'ファイル記述子' $sh 'fd')) -desc $t2
    }
    # ---- ③ CPU スケジューリング ----
    $sh = $SM['cpu']
    if ($null -ne $sh) {
        Add-ChartSection '③ CPU スケジューリング（ActiveProcessorCount の判定材料）'
        $jcS = ColStat $sh 'jc'; $shv = $null; if ($sh.C.ContainsKey('sh')) { $shv = ColLast $sh 'sh' }
        $t1 = ''
        if ($null -ne $jcS) {
            $t1 = (SD 'JBoss 合計' $sh 'jc' $null ' コア') + ' です (1.00 = CPU 1 個を使い切った量。0.10 なら CPU 1 個の 10%)。'
            if ($null -ne $shv -and $shv -gt 0) {
                $t1 += 'このコンテナの取り分 ' + (N2 $shv) + ' vCPU (水平の線) に対して最大 ' + (P0 ($jcS.Max / $shv)) + $(if ($null -ne $aDem -and $null -ne $aRatio) { '・負荷中の 95% 値 ' + (N2 $aDem) + ' コア (' + (P0 $aRatio) + ')' } else { '' }) + ' です。'
                if ($jcS.Max -gt $shv) { $t1 += '取り分を超えた時間があります (同じタスクのほかのコンテナが CPU を使っていないときだけ使える分です)。' }
                if ($aCpuV -ne '') { $t1 += 'サマリーの詳細分析 (CPU) の評価は「' + $aCpuV + '」です。' }
                if (-not $AT.ContainsKey('cpu_env') -and $aShareHow -ne '') { $t1 += '取り分は、' + $aShareHow + ' から求めました (cpu_env.csv がありません)。' }
            } else { $t1 += 'このコンテナの CPU の取り分が分からないため、取り分の線はありません (cpu_env.csv、perf_meta.csv のコンテナの cpu、collector.log の ④ の判定のどれかがあると表示されます)。' }
            $gcS3 = ColStat $sh 'gc'; $jitS = ColStat $sh 'jit'
            if ($null -ne $gcS3 -and $null -ne $jitS) { $t1 += 'うち GC は最大 ' + (N2 $gcS3.Max) + '・JIT は最大 ' + (N2 $jitS.Max) + ' コアです。' }
        }
        Add-Chart 'JBoss の CPU 使用量と取り分（コア）' 'コア' '#,##0.0' @((Sr 'JBoss 合計' $sh 'jc'), (Sr 'アプリ' $sh 'ap'), (Sr 'GC' $sh 'gc'), (Sr 'JIT' $sh 'jit'), (Sr '取り分 (vCPU)' $sh 'sh')) -desc $t1
        if ($sh.C.ContainsKey('jcr') -and $null -ne $shv -and $shv -gt 0) {
            $jcrS = ColStat $sh 'jcr'
            $t1r = ''
            if ($null -ne $jcrS) {
                $t1r = (SD '対取り分 CPU 使用率' $sh 'jcr' $null '%') + '・95% 値 ' + (N1 $jcrS.P95) + '% です (取り分 ' + (N2 $shv) + ' vCPU = 100%、推奨コア数の目安 = 70%)。'
                $overN = ColCount $sh 'jcr' { param($v) $v -gt 100.0 }
                if ($overN -gt 0) { $t1r += '取り分 (100%) を超えた取得が ' + (N0 $overN) + ' 回ありました (同じタスクの他コンテナが空いている時間のみ超過可能)。' }
                elseif ($jcrS.P95 -ge 70.0) { $t1r += '95% 値が 70% 以上で、余裕が少なくなっています。' }
                else { $t1r += '取り分 (100%) 以内に収まっています。' }
            }
            Add-Chart 'JBoss の CPU 使用率（%、対取り分）' '%' '#,##0.0' @((Sr '使用率（対取り分）' $sh 'jcr')) -desc $t1r
        }
        $sVmCpu = @((Sr 'user' $sh 'cu'), (Sr 'system' $sh 'cs'), (Sr 'iowait' $sh 'cw'), (Sr 'steal' $sh 'cst'), (Sr 'idle' $sh 'cid'))
        if (@($sVmCpu | Where-Object { $null -ne $_ }).Count -gt 0) {
            $tVm = ''
            if ($sh.C.ContainsKey('cu') -or $sh.C.ContainsKey('cs')) {
                $tVm = 'user は最大 ' + (N1 (ColMax $sh 'cu')) + '%・system は最大 ' + (N1 (ColMax $sh 'cs')) + '%・iowait は最大 ' + (N1 (ColMax $sh 'cw')) + '%・steal は最大 ' + (N1 (ColMax $sh 'cst')) + '%'
                $cidS = ColStat $sh 'cid'; if ($null -ne $cidS) { $tVm += '・idle は最小 ' + (N1 $cidS.Min) + '%' }
                $tVm += ' でした (VM 全体の CPU を 100%)。'
                $cuIdx = $(if ($sh.C.ContainsKey('cu')) { [int]$sh.C['cu'] - 1 } else { -1 })
                $csIdx = $(if ($sh.C.ContainsKey('cs')) { [int]$sh.C['cs'] - 1 } else { -1 })
                $vmBusyMax = 0.0
                foreach ($row in $sh.Rows) {
                    $uv = $(if ($cuIdx -ge 0 -and $null -ne $row[$cuIdx] -and $row[$cuIdx] -isnot [string]) { [double]$row[$cuIdx] } else { 0.0 })
                    $sv = $(if ($csIdx -ge 0 -and $null -ne $row[$csIdx] -and $row[$csIdx] -isnot [string]) { [double]$row[$csIdx] } else { 0.0 })
                    if ($uv + $sv -gt $vmBusyMax) { $vmBusyMax = $uv + $sv }
                }
                if ($vmBusyMax -ge 90) { $tVm += 'user + system が 90% 以上になった時間があり、VM の CPU をほぼ使い切っています。' }
                else { $tVm += 'user + system の最大は ' + (N0 $vmBusyMax) + '% です。' }
            }
            Add-Chart 'VM の CPU 内訳（%、全 CPU）' '%' '#,##0' $sVmCpu 100 -desc $tVm
        }
        $sIrq = @((Sr 'nice' $sh 'cn'), (Sr 'irq' $sh 'ci'), (Sr 'softirq' $sh 'csi'))
        if (@($sIrq | Where-Object { $null -ne $_ }).Count -gt 0) {
            $tIrq = 'nice は最大 ' + (N1 (ColMax $sh 'cn')) + '%・irq (ハードウェア割り込み) は最大 ' + (N1 (ColMax $sh 'ci')) + '%・softirq (ソフトウェア割り込み: ネットワーク・タイマーなど) は最大 ' + (N1 (ColMax $sh 'csi')) + '% でした (VM 全体の CPU = 100%)。'
            Add-Chart 'CPU の nice・割り込み（%、全 CPU）' '%' '#,##0.0' $sIrq -desc $tIrq
        }
        $prS = ColStat $sh 'pr'; $cpusL = ColLast $sh 'cpus'; $pbM = ColMax $sh 'pb'; $t2 = ''
        if ($null -ne $prS) {
            $t2 = (SD '実行可能なスレッド (VM 全体)' $sh 'pr' $null '') + '・95% 値 ' + (N0 $prS.P95) + $(if ($null -ne $cpusL) { '、CPU 数 (OS) は ' + (N0 $cpusL) } else { '' }) + ' でした。'
            if ($null -ne $cpusL) { $t2 += $(if ($prS.P95 -gt $cpusL) { '95% 値が CPU 数を超えており、CPU の空きを待つスレッドがあります (CPU 不足のしるし)。' } else { 'CPU 数以内で、CPU の空き待ちはほとんどありません。' }) }
        }
        if ($null -ne $pbM) { $t2 += 'I/O 待ち (procs_blocked) は最大 ' + (N0 $pbM) + ' でした。' }
        if ($sh.C.ContainsKey('jv')) {
            $jvv = ColLast $sh 'jv'
            $t2 += 'JVM は CPU を ' + (N0 $jvv) + ' 個と認識しています' + $(if ($null -ne $shv -and $shv -gt 0 -and $jvv -gt $shv * 1.5) { ' (取り分 ' + (N2 $shv) + ' vCPU より多いため、GC・JIT・Undertow のスレッドが多めに作られます。④ の判定を参照)' } else { '' }) + '。'
        }
        if ($t2 -ne '') { $t2 += 'JBoss 実行中 = 取得した瞬間に実行中 (R) だった JBoss のスレッドの数です。' }
        Add-Chart '実行可能なスレッドと CPU 数' 'スレッド / CPU 数' '#,##0' @((Sr '実行可能（全体）' $sh 'pr'), (Sr 'JBoss 実行中' $sh 'jr'), (Sr 'I/O 待ち（全体）' $sh 'pb'), (Sr 'CPU 数（OS）' $sh 'cpus'), (Sr 'JVM の CPU 数' $sh 'jv')) -desc $t2
        $l1SrC = Sr 'ロード 1 分' $sh 'l1'
        if ($null -ne $l1SrC) {
            $tL1 = SD 'ロードアベレージ (1 分)' $sh 'l1' $null ''
            if ($null -ne $cpusL) { $tL1 += '、CPU 数 (OS) は ' + (N0 $cpusL) + ' です。' + $(if ($l1SrC.M -gt $cpusL) { 'CPU 数を超えた時間があり、CPU またはディスク I/O を待つ処理がありました。' } else { 'CPU 数以内です。' }) }
            else { $tL1 += ' でした。' }
            Add-Chart 'ロードアベレージ（1 分、CPU スケジューリング）' '' '#,##0.0' @($l1SrC, (Sr 'CPU 数（OS）' $sh 'cpus')) -desc $tL1
        }
        $stS = ColStat $sh 'cst'; $cwS = ColStat $sh 'cw'; $t3 = ''
        if ($null -ne $stS) { $t3 = 'steal (ほかの VM に CPU を取られた時間) は最大 ' + (N1 $stS.Max) + '%' + (PeakP $sh 'cst') + '・95% 値 ' + (N1 $stS.P95) + '%' + $(if ($stS.P95 -ge 10) { ' で、ほかの VM に CPU を取られています (注意)。' } else { ' で、問題ありません (目安 10% 未満)。' }) }
        if ($null -ne $cwS) { $t3 += 'iowait (ディスク I/O の待ち) は最大 ' + (N1 $cwS.Max) + '%' + $(if ($cwS.Max -ge 10) { ' で、I/O 待ちが多い時間があります。' } else { ' です。' }) }
        Add-Chart 'CPU の steal・iowait（%、全 CPU）' '%' '#,##0.0' @((Sr 'steal' $sh 'cst'), (Sr 'iowait' $sh 'cw')) -desc $t3
        $ctxSr = Sr 'コンテキストスイッチ/秒' $sh 'ctx'
        if ($null -ne $ctxSr) {
            $tCtx = (SD 'OS 全体のコンテキストスイッチ' $sh 'ctx' $null ' 回/秒') + ' でした (/proc/stat の ctxt 増分 ÷ 経過秒)。'
            Add-Chart 'コンテキストスイッチ（毎秒、CPU スケジューリング）' '回/秒' '#,##0' @($ctxSr) -desc $tCtx
        }
        $psS = ColStat $sh 'ps'; $pfS = ColStat $sh 'pf'; $thrN = Z (ColSum $sh 'ct'); $thrMs = Z (ColSum $sh 'ctm')
        if ($null -eq $psS -and $null -eq $pfS) { $t4 = 'PSI (CPU を待った時間の割合) はこの環境では取得できませんでした (線がありません)。' }
        else {
            $t4 = ''
            if ($null -ne $psS) { $t4 += 'PSI some (一部のタスクが CPU を待った時間の割合) は最大 ' + (N1 $psS.Max) + '%' + (PeakP $sh 'ps') + '・95% 値 ' + (N1 $psS.P95) + '%' + $(if ($psS.P95 -ge 20) { ' で、CPU を待つ時間が長い状態です (注意)。' } else { ' です (目安 20% 未満)。' }) }
            if ($null -ne $pfS) { $t4 += 'PSI full (全タスクが待った割合) は最大 ' + (N1 $pfS.Max) + '% です。' }
        }
        $t4 += $(if (-not $sh.C.ContainsKey('ct')) { '' } elseif ($thrN -gt 0) { 'cgroup の CPU 上限によるスロットリングが ' + (N0 $thrN) + ' 周期 (合計 ' + (N0 $thrMs) + ' ms) ありました。' } else { 'スロットリング (cgroup の CPU 上限で止められた時間) はありません (Fargate は CPU の上限を使わないため、通常は 0)。' })
        Add-Chart 'CPU の待ち（PSI）・スロットリング' '' '#,##0.0' @((Sr 'PSI some avg10 (%)' $sh 'ps'), (Sr 'PSI full avg10 (%)' $sh 'pf'), (Sr 'スロットリング ms' $sh 'ctm')) -desc $t4
        $pmSr = Sr '待ち時間（区間 ms）' $sh 'pm'
        if ($null -ne $pmSr) {
            $tPm = (SD 'PSI some 待ち時間 (区間)' $sh 'pm' $null ' ms') + '・期間合計 ' + (N1 (Z (ColSum $sh 'pm'))) + ' ms でした。'
            Add-Chart 'CPU の待ち時間（PSI、区間 ms）' 'ミリ秒' '#,##0.0' @($pmSr) -desc $tPm
        }
        $ctSr = Sr '制限された周期' $sh 'ct'
        if ($null -ne $ctSr -and $ctSr.M -gt 0) {
            $tCt = 'cgroup の CPU クォータで制限された周期は期間合計 ' + (N0 $thrN) + ' 周期 (1 区間の最大 ' + (N0 $ctSr.M) + ' 周期) でした。'
            Add-Chart 'CPU スロットリング周期（区間）' '周期' '#,##0' @($ctSr) -desc $tCt
        }
    }

    # ==================== 補助シート (セクション形式) ====================
    # ---- ② JFR 上位 ----
    $secJfrTop = New-Object System.Collections.Generic.List[object]
    $avgMs = @('total_ms,count', '平均（ms）', 'dec2', { [PerfRpt]::Div([PerfRpt]::GD($t, $r, 'total_ms'), [PerfRpt]::GD($t, $r, 'count')) })
    if ($AT.ContainsKey('jfr_hot_methods')) {
        Add-CsvSection $secJfrTop $AT['jfr_hot_methods'] 'CPU を使ったメソッド（実行サンプルの上位、JDK 内部を含む）' 'JFR の jdk.ExecutionSample (実行中のスレッドを一定間隔で見て、そのとき動いていたメソッドを数えたもの)。割合 = 全サンプルに対する割合。メソッド = そのとき実行していたメソッド (スタックの先頭) で、アプリが JDK のメソッドを呼んでいた間は JDK のメソッドとして数えます (アプリのどこから呼んだかは .jfr を JDK Mission Control で見てください)。' @(
            @('rank', '順位', 'int'), @('', '種類', 'textc', { 'CPU' }), @('samples', 'サンプル数', 'int'),
            @('pct', '割合（%）', 'dec1'), @('method', 'メソッド', 'wrap+')
        ) -limit 50
    }
    if ($AT.ContainsKey('jfr_contention')) {
        Add-CsvSection $secJfrTop $AT['jfr_contention'] 'ロック・待ちの上位（待ち時間の合計が長い順）' 'monitor-enter = synchronized のロック待ち (jdk.JavaMonitorEnter)、thread-park = java.util.concurrent のロック・セマフォなどの待ち (jdk.ThreadPark。仕事を待っているだけのスレッドプールの待ちは除いています)。待った場所 = JDK 以外で最初のメソッド。合計はスレッドごとの待ち時間の合計です。' @(
            @('rank', '順位', 'int'), @('kind', '種類', 'textc'), @('count', '回数', 'int'),
            @('total_ms', '合計（ms）', 'dec1'), @('max_ms', '最大（ms）', 'dec1'), $avgMs,
            @('class', 'ロックの種類（クラス）', 'wrap'), @('site', '待った場所', 'wrap')
        ) -limit 50
    }
    if ($AT.ContainsKey('jfr_io')) {
        Add-CsvSection $secJfrTop $AT['jfr_io'] 'ソケット・ファイルの I/O の上位（待ち時間の合計が長い順）' 'JFR の jdk.SocketRead / SocketWrite / FileRead / FileWrite (既定の設定では 20 ms 以上かかったものだけが記録されます)。socket-read の相手が DB なら、DB の応答待ちの時間です。' @(
            @('rank', '順位', 'int'), @('kind', '種類', 'textc'), @('count', '回数', 'int'),
            @('total_ms', '合計（ms）', 'dec1'), @('max_ms', '最大（ms）', 'dec1'),
            @('bytes', 'KB', 'dec1', { [PerfRpt]::Rnd(([PerfRpt]::Div([PerfRpt]::GD($t, $r, 'bytes'), 1024)), 1) }),
            @('target', '対象', 'wrap+')
        ) -limit 50
    }
    if ($AT.ContainsKey('jfr_vm_operations')) {
        Add-CsvSection $secJfrTop $AT['jfr_vm_operations'] 'VM の操作・セーフポイント（合計時間が長い順）' 'JVM がアプリのスレッドを止めて行う操作 (GC・最適化の取り消し・スレッドダンプなど)。(safepoint) が付いたものは、その間すべてのアプリのスレッドが止まります。' @(
            @('rank', '順位', 'int'), @('kind', '種類', 'textc'), @('count', '回数', 'int'),
            @('total_ms', '合計（ms）', 'dec1'), @('max_ms', '最大（ms）', 'dec1'), $avgMs,
            @('operation', '操作', 'wrap+')
        ) -limit 50
    }
    # ②JFR上位 の「CPU を使ったメソッド」上位 10 件を横棒グラフ化 (② JFR セクションの直後に差し込む)
    if ($secJfrTop.Count -gt 0) {
        $jfrLay = Get-SectionLayout $secJfrTop @(6, 14, 10, 12, 10, 10, 60, 64) $false $true
        $hotInfo = $null
        foreach ($li in $jfrLay) { if ($li.Title -like 'CPU を使ったメソッド*') { $hotInfo = $li; break } }
        if ($null -ne $hotInfo -and $hotInfo.Sec.Rows.Count -gt 0 -and $hotInfo.ColOf.ContainsKey('メソッド')) {
            $valHead = ''; $valUnit = ''; $valFmt = ''; $valTitle = ''
            if ($hotInfo.ColOf.ContainsKey('割合（%）')) { $valHead = '割合（%）'; $valUnit = '%'; $valFmt = 'dec1'; $valTitle = 'CPU を使ったメソッド上位（割合 %、記録全体）' }
            elseif ($hotInfo.ColOf.ContainsKey('サンプル数')) { $valHead = 'サンプル数'; $valUnit = 'サンプル'; $valFmt = 'int'; $valTitle = 'CPU を使ったメソッド上位（サンプル数、記録全体）' }
            if ($valHead -ne '') {
                $hiM = [Array]::IndexOf($hotInfo.Sec.Head, 'メソッド')
                $hiV = [Array]::IndexOf($hotInfo.Sec.Head, $valHead)
                $topN = [Math]::Min(10, $hotInfo.Sec.Rows.Count)
                $mxV = 0.0; $allI = $true; $hasV = $false; $topDesc = @()
                for ($ri = 0; $ri -lt $topN; $ri++) {
                    $rv = $hotInfo.Sec.Rows[$ri]
                    $vv = $rv[$hiV]; $mv = [string]$rv[$hiM]
                    if ($null -ne $vv -and $vv -isnot [string]) {
                        $dv = [double]$vv; $hasV = $true
                        if ($dv -gt $mxV) { $mxV = $dv }
                        if ([Math]::Abs($dv - [Math]::Round($dv)) -gt 0.000001) { $allI = $false }
                        if ($topDesc.Count -lt 3 -and $mv -ne '') {
                            $topDesc += $mv + ' (' + $(if ($valFmt -eq 'int') { (N0 $dv) } else { (N1 $dv) + '%' }) + ')'
                        }
                    }
                }
                if ($hasV) {
                    $cCat = $COLN[[int]$hotInfo.ColOf['メソッド']]
                    $cVal = $COLN[[int]$hotInfo.ColOf[$valHead]]
                    $hr1 = $hotInfo.R1; $hr2 = $hotInfo.R1 + $topN - 1
                    $hDesc = '上位 ' + $topN + ' 件 (全 ' + $hotInfo.Sec.Rows.Count + ' 件を「②JFR上位」に表示)。'
                    if ($topDesc.Count -gt 0) { $hDesc += '上位: ' + ($topDesc -join '・') + '。' }
                    $hDesc += 'スタック先頭のメソッドで JDK 内部を含みます。'
                    if ($filtered) { $hDesc += '※ JFR 記録全体の集計で、-From / -To の期間指定は反映されません。' }
                    $hSer = @([pscustomobject]@{ N = $valHead; S = '②JFR上位'; Ref = ("'②JFR上位'!`$" + $cVal + '$' + $hr1 + ':$' + $cVal + '$' + $hr2); M = $mxV; I = $allI })
                    Add-ChartSection '② JFR 上位（CPU）'
                    Add-BarChart $valTitle $valUnit $valFmt $hSer ("'②JFR上位'!`$" + $cCat + '$' + $hr1 + ':$' + $cCat + '$' + $hr2) $hDesc '' $true $true
                    $hotChartSec = $ChartSecs[$ChartSecs.Count - 1]
                    $ChartSecs.RemoveAt($ChartSecs.Count - 1)
                    $ChartSecs.Insert($jfrTopInsertIdx, $hotChartSec)
                }
            }
        }
    }
    # ---- ② JFR 記録 ----
    $secJfrRec = New-Object System.Collections.Generic.List[object]
    if ($AT.ContainsKey('jfr_summary')) {
        Add-CsvSection $secJfrRec $AT['jfr_summary'] '読み込んだ記録ファイル' ('perf/jfr/ の記録 (JBoss の終了時に書かれる perf_<pid>_<日時>.jfr、記録中のチャンク repo/、jfr-dump で作ったもの)。' + $jfrNote) @(
            @('kind', '種類', 'textc', { 'ファイル' }),
            @('name', 'ファイル', 'wrap', { [IO.Path]::GetFileName(([PerfRpt]::G($t, $r, 'name')).Replace('\', '/')) }),
            @('count', 'イベント数', 'int'),
            @('detail', '状態・パス', 'wrap+', { ([PerfRpt]::G($t, $r, 'detail') + '  ' + [PerfRpt]::G($t, $r, 'name')).Trim() })
        ) -omit @('first', 'last') -kind 'file'
    }
    if ($AT.ContainsKey('jfr_env')) {
        Add-CsvSection $secJfrRec $AT['jfr_env'] 'JVM・OS・GC の情報（JFR の記録から）' '' @(
            @('category', '分類', 'key'), @('key', '項目', 'text'), @('value', '値', 'wrap+')
        )
    }
    if ($AT.ContainsKey('jfr_summary')) {
        Add-CsvSection $secJfrRec $AT['jfr_summary'] 'イベントの件数（種類別）' 'JFR に記録されたイベントの種類と件数。JDK Mission Control (JMC) で .jfr を開くと、ここに無い詳細 (スタックトレース・割り当て・ロックの持ち主など) も見られます。' @(
            @('kind', '種類', 'textc', { 'イベント' }), @('name', 'イベント', 'text'), @('count', '件数', 'int'),
            @('first', '最初', 'textc'), @('last', '最後', 'textc')
        ) -omit @('detail') -kind 'event'
    }

    if ($AT.ContainsKey('jfr_summary') -and -not $AT['jfr_summary'].I.ContainsKey('kind')) {
        Add-CsvSection $secJfrRec $AT['jfr_summary'] 'jfr_summary.csv' '' @()
    }
    # ---- ④ CPU 判定 ----
    $secCpu = New-Object System.Collections.Generic.List[object]
    if ($CE.Count -gt 0) {
        $sec = New-Sec '判定結果' '' @() @('key', 'big', 'wrap+')
        Sec-Add $sec @('-XX:ActiveProcessorCount の要否', $(if ($res -ne '') { $res } else { '－' }), $jmsg)
        $secCpu.Add($sec)
        $sec = New-Sec '' '' @() @('key', 'bold+')
        if ($rec -ne '' -and ($res -eq '要' -or $res -eq '要検討')) { Sec-Add $sec @('推奨する指定', ('-XX:ActiveProcessorCount=' + $rec)) }
        if ($rec -ne '' -and ($res -eq '要' -or $res -eq '要検討')) { Sec-Add $sec @('指定する場所', 'JBoss の JVM オプション (standalone.conf の JAVA_OPTS、またはタスク定義の環境変数 PREPEND_JAVA_OPTS。JAVA_OPTS を環境変数で丸ごと設定すると standalone.conf の既定値 -Xms・-Xmx などが使われなくなるため、PREPEND_JAVA_OPTS への追加を推奨)') }
        $shareSrcDesc = switch ($aShareSrc) {
            'container' { '  (コンテナ定義の cpu ' + $(if ($null -ne $aContUnits) { (N0 $aContUnits) } else { (CE 'ecs.container_cpu_units') }) + ' ユニット)' }
            'task-split' { '  (タスクの ' + (CE 'ecs.task_cpu_vcpu') + ' vCPU ÷ JVM のコンテナ ' + $(if ((CE 'ecs.jvm_containers') -match '^[1-9][0-9]*$') { CE 'ecs.jvm_containers' } else { '1' }) + ' 個)' }
            'cgroup-quota' { '  (cgroup のクォータ' + $(if ((CE 'cgroup.cpu_quota_cores') -ne '') { ' ' + (CE 'cgroup.cpu_quota_cores') + ' コア' } else { '' }) + ')' }
            default { '  (出典は復元できません)' }
        }
        Sec-Add $sec @('このコンテナの CPU の取り分', $(if ($null -ne $share) { (N2 $share) + ' vCPU' + $shareSrcDesc } else { '－' }))
        Sec-Add $sec @('JVM が認識した CPU 数', $(if ($null -ne $jvmCpus) { (N0 $jvmCpus) + ' 個' + $(if ((CE 'os.cpus_online') -ne '') { '  (OS のオンライン CPU ' + (CE 'os.cpus_online') + ' 個・cgroup の CPU 上限 ' + $(if ((CE 'cgroup.cpu_quota_cores') -ne '') { (CE 'cgroup.cpu_quota_cores') + ' コア' } else { 'なし' }) + ')' } else { '' }) } else { '－' }))
        $secCpu.Add($sec)
        $secCmp = New-Sec 'CPU 数の比較' '取り分・推奨値・JVM 認識・OS CPU 数を並べて比べます (「グラフ」シートの棒グラフの元データ)。' @('項目', '値', '単位', '補足') @('key', 'dec2', 'textc', 'wrap+')
        if ($null -ne $share) { Sec-Add $secCmp @('コンテナの取り分', $share, 'vCPU', $shareSrcDesc.Trim()) }
        $recNum = DN $rec
        if ($null -ne $recNum -and $recNum -gt 0 -and ($res -eq '要' -or $res -eq '要検討')) { Sec-Add $secCmp @('推奨値 (APC)', ([Math]::Round([double]$recNum, 2)), '個', ('-XX:ActiveProcessorCount=' + $rec)) }
        elseif ($null -ne $aApcSet -and $aApcSet -gt 0 -and ($res -eq '設定済み' -or $res -eq '要確認')) { Sec-Add $secCmp @('設定値 (APC)', ([Math]::Round([double]$aApcSet, 2)), '個', ('起動引数 -XX:ActiveProcessorCount=' + (N0 $aApcSet))) }
        if ($null -ne $aFinalVcpu -and $aFinalVcpu -gt 0) { Sec-Add $secCmp @('推奨コア数（詳細分析）', ([Math]::Round([double]$aFinalVcpu, 2)), 'vCPU', '負荷中 95% 値から算出した必要コア数') }
        if ($null -ne $jvmCpus -and $jvmCpus -gt 0) { Sec-Add $secCmp @('JVM 認識 CPU 数', ([Math]::Round([double]$jvmCpus, 2)), '個', 'availableProcessors / VM.info') }
        $osCpusNum = DN (CE 'os.cpus_online')
        if ($null -ne $osCpusNum -and $osCpusNum -gt 0) { Sec-Add $secCmp @('OS オンライン CPU 数', ([Math]::Round([double]$osCpusNum, 2)), '個', 'os.cpus_online') }
        if ($null -ne $aQuotaCores -and $aQuotaCores -gt 0) { Sec-Add $secCmp @('cgroup CPU 上限', ([Math]::Round([double]$aQuotaCores, 2)), 'コア', 'cgroup.cpu_quota_cores') }
        if ($secCmp.Rows.Count -ge 2) { $secCpu.Add($secCmp) }
        $sec = New-Sec '判定の裏付け（性能試験中の実測）' '取り分より JBoss の CPU 使用量が大きい・実行可能なスレッドが CPU 数を超える・非自発的な切り替えが多いときは、CPU 数を前提にしたスレッド (GC・JIT・HTTP I/O) が CPU を奪い合っています。' @('項目', '最大', '95% 値', '平均', '最小', '単位', '説明') @('key', 'dec2', 'dec2', 'dec2', 'dec2', 'textc', 'wrap')
        $ev = @(
            @('JBoss の CPU 使用量', 'jc', 'コア', '③CPUスケジューリング: JBoss のプロセスの CPU 時間 ÷ 経過時間'),
            @('うちアプリ', 'ap', 'コア', 'HTTP 処理・HTTP I/O・EE・その他のスレッド'),
            @('うち GC', 'gc', 'コア', 'GC のスレッド (ParallelGCThreads・ConcGCThreads は CPU 数から決まる)'),
            @('うち JIT', 'jit', 'コア', 'JIT コンパイラのスレッド (CICompilerCount は CPU 数から決まる)'),
            @('実行可能なスレッド（VM 全体）', 'pr', 'スレッド', '/proc/stat の procs_running。CPU 数を超えると待ちが発生'),
            @('JBoss の実行中のスレッド', 'jr', 'スレッド', '取得した瞬間に実行中 (R) だった JBoss のスレッド'),
            @('CPU の steal', 'st', '%', 'ほかの VM に CPU を取られた時間の割合'),
            @('CPU の待ち（PSI some avg10）', 'ps', '%', 'CPU を待ったスレッドがあった時間の割合 (取得できる環境のみ)')
        )
        foreach ($e in $ev) { $s = $cpuEv[$e[1]]; if ($null -ne $s) { Sec-Add $sec @($e[0], ([Math]::Round($s.Max, 3)), ([Math]::Round($s.P95, 3)), ([Math]::Round($s.Avg, 3)), ([Math]::Round($s.Min, 3)), $e[2], $e[3]) } }
        $shJ = $SM['jt']
        if ($null -ne $shJ) { $s = ColStat $shJ 'av'; if ($null -ne $s) { Sec-Add $sec @('非自発的なコンテキストスイッチ', ([Math]::Round($s.Max, 1)), ([Math]::Round($s.P95, 1)), ([Math]::Round($s.Avg, 1)), ([Math]::Round($s.Min, 1)), '回/秒', '③JBossスレッド: 実行中に CPU を取り上げられた回数 (JBoss 全体)') } }
        if ($sec.Rows.Count -gt 0) { $secCpu.Add($sec) }
        $sec = New-Sec 'CPU 数から自動で決まる値（この JVM の実際の値）' 'JVM・JBoss は起動時に CPU 数を見て、次のスレッド数などを決めます。CPU 数を多く見積もると、取り分に対してスレッドが多すぎて CPU を奪い合います。' @('項目', '値', '決まり方') @('key', 'wrap+1', 'wrap+')
        foreach ($k in @(@('jvm.ActiveProcessorCount', '-1 = 指定なし (JVM が CPU 数を自分で決める)'), @('jvm.ParallelGCThreads', 'GC の並列スレッド。CPU 8 個までは CPU 数と同じ'), @('jvm.ConcGCThreads', 'G1 の並行マーキングのスレッド (ParallelGCThreads の約 1/4)'), @('jvm.CICompilerCount', 'JIT コンパイラのスレッド (CPU 数の対数に比例)'), @('jvm.gc', 'GC の種類。CPU 1 個・メモリ 1792MB 未満では Serial GC が選ばれる'), @('jvm.UseContainerSupport', 'コンテナの cgroup の上限を JVM が読むか (既定 true)'), @('jvm.MaxHeapSize', '最大ヒープ (バイト)'))) {
            if ($CE.Contains($k[0])) { Sec-Add $sec @(($k[0] -replace '^jvm\.', ''), ((CE $k[0]) + '  ' + [string]$CEN[$k[0]]), $k[1]) }
        }
        $shI = $SM['iow']
        if ($null -ne $shI -and $shI.Groups.Count -gt 0) {
            $g = $shI.Groups[0]
            Sec-Add $sec @('IO ワーカーの I/O スレッド', (N0 (ColLast $shI 'io' $g)), 'Undertow の I/O スレッド。既定 = CPU 数 × 2')
            Sec-Add $sec @('IO ワーカーのタスクスレッドの上限', (N0 (ColLast $shI 'mp' $g)), 'HTTP リクエストを処理するスレッドの上限。既定 = CPU 数 × 16')
        }
        $secCpu.Add($sec)
        $CAT = @{ ecs = 'ECS'; os = 'OS'; cgroup = 'cgroup'; jvm = 'JVM'; jvm_container = 'JVM コンテナ'; probe = '新しい JVM'; judgement = '判定' }
        $pidText = if ($lastPid -ne '') { '、PID ' + $lastPid } else { '' }
        $envHead = if ($envTable.I.ContainsKey('note')) { @('分類 / 項目', '値', '説明') } else { @('分類 / 項目', '値') }
        $envFmt = if ($envTable.I.ContainsKey('note')) { @('key', 'wrap+4', 'wrap') } else { @('key', 'wrap+') }
        $sec = New-Sec ('収集した値（cpu_env.csv' + $pidText + '）') 'perf-metrics.sh が JVM の起動後に 1 回だけ集めた値です (ECS タスクメタデータ v4・/proc・cgroup・jcmd VM.flags / VM.info・オプション無しの新しい JVM)。' $envHead $envFmt
        foreach ($k in $CE.Keys) { $p = $k.Split('.', 2); $cl = $CAT[$p[0]]; if ($null -eq $cl) { $cl = $p[0] }; Sec-Add $sec @(($cl + ' / ' + $p[1]), ([string]$CE[$k]), ([string]$CEN[$k])) }
        $secCpu.Add($sec)
    }
    if ($null -ne $envTable -and (-not $envKeys -or @($envTable.H | Where-Object { $_ -notin @('timestamp', 'epoch', 'pid', 'category', 'key', 'value', 'note') }).Count -gt 0)) {
        Add-CsvSection $secCpu $envTable 'cpu_env.csv' '各行を CSV の見出し順に表示します。' @()
    }
    # ④CPU判定 の棒グラフ (CPU 数の比較・実測サマリー)
    if ($secCpu.Count -gt 0) {
        $cpuLay = Get-SectionLayout $secCpu @(42, 18, 12, 12, 12, 12, 70) $false $true
        $cmpInfo = $null; $evInfo = $null
        foreach ($li in $cpuLay) {
            if ($li.Title -eq 'CPU 数の比較') { $cmpInfo = $li }
            elseif ($li.Title -like '判定の裏付け*') { $evInfo = $li }
        }
        $addedCpuJudgeSec = $false
        if ($null -ne $cmpInfo -and $cmpInfo.Sec.Rows.Count -ge 2) {
            $mxC = 0.0; $allIC = $true; $partsC = @()
            foreach ($rv in $cmpInfo.Sec.Rows) {
                $dv = [double]$rv[1]
                if ($dv -gt $mxC) { $mxC = $dv }
                if ([Math]::Abs($dv - [Math]::Round($dv)) -gt 0.000001) { $allIC = $false }
                $partsC += [string]$rv[0] + ' ' + (N2 $dv) + ' ' + [string]$rv[2]
            }
            $cDesc = ($partsC -join '・') + '。'
            if ($res -ne '') { $cDesc += '判定: ' + $res + $(if ($rec -ne '' -and ($res -eq '要' -or $res -eq '要検討')) { ' (推奨: -XX:ActiveProcessorCount=' + $rec + ')' } else { '' }) + '。' }
            Add-ChartSection '④ CPU 判定（-XX:ActiveProcessorCount）'
            $addedCpuJudgeSec = $true
            $cSer = @([pscustomobject]@{ N = 'CPU 数'; S = '④CPU判定'; Ref = ("'④CPU判定'!`$B$" + $cmpInfo.R1 + ':$B$' + $cmpInfo.R2); M = $mxC; I = $allIC })
            Add-BarChart 'CPU 数の比較（取り分・推奨値・JVM・OS）' 'vCPU / 個' 'dec2' $cSer ("'④CPU判定'!`$A$" + $cmpInfo.R1 + ':$A$' + $cmpInfo.R2) $cDesc $(if ($cmpInfo.Sec.Rows.Count -gt 4) { '-2700000' } else { '' }) $true
        }
        if ($null -ne $evInfo -and $evInfo.Sec.Rows.Count -gt 0) {
            $coreCnt = 0
            foreach ($rv in $evInfo.Sec.Rows) { if ($rv.Count -ge 6 -and [string]$rv[5] -eq 'コア') { $coreCnt++ } else { break } }
            if ($coreCnt -gt 0) {
                $er1 = $evInfo.R1; $er2 = $evInfo.R1 + $coreCnt - 1
                $statCols = @(@('最大', 1, 'B'), @('95% 値', 2, 'C'), @('平均', 3, 'D'), @('最小', 4, 'E'))
                $eSers = @(); $eParts = @()
                foreach ($sc in $statCols) {
                    $mxE = 0.0; $allIE = $true
                    for ($ri = 0; $ri -lt $coreCnt; $ri++) {
                        $dv = [double]$evInfo.Sec.Rows[$ri][[int]$sc[1]]
                        if ($dv -gt $mxE) { $mxE = $dv }
                        if ([Math]::Abs($dv - [Math]::Round($dv)) -gt 0.000001) { $allIE = $false }
                    }
                    $eSers += [pscustomobject]@{ N = [string]$sc[0]; S = '④CPU判定'; Ref = ("'④CPU判定'!`$" + $sc[2] + '$' + $er1 + ':$' + $sc[2] + '$' + $er2); M = $mxE; I = $allIE }
                }
                for ($ri = 0; $ri -lt $coreCnt; $ri++) {
                    $rv = $evInfo.Sec.Rows[$ri]
                    $eParts += [string]$rv[0] + ' (最大 ' + (N2 $rv[1]) + ' / 95% 値 ' + (N2 $rv[2]) + ' / 平均 ' + (N2 $rv[3]) + ')'
                }
                $eDesc = '「④CPU判定」の実測サマリー (コア): ' + ($eParts -join '、') + '。'
                if (-not $addedCpuJudgeSec) { Add-ChartSection '④ CPU 判定（-XX:ActiveProcessorCount）' }
                Add-BarChart 'CPU 使用量の実測サマリー（コア）' 'コア' 'dec2' $eSers ("'④CPU判定'!`$A$" + $er1 + ':$A$' + $er2) $eDesc '' $true
            }
        }
    }
    $metaRaw = New-Object System.Collections.Generic.List[object]
    if ($null -ne $metaTable -and (@($metaTable.H | Where-Object { $_ -notin @('category', 'key', 'value') }).Count -gt 0 -or $meta.Count -eq 0)) {
        Add-CsvSection $metaRaw $metaTable 'perf_meta.csv（原文）' '各行を CSV の見出し順に表示します。' @()
    }

    # ---- サマリー ----
    $secSum = New-Object System.Collections.Generic.List[object]
    $sec = New-Sec '所見' '' @('重要度', '分類', '内容') @('sevl', 'bold', 'wrap+')
    # 重要度の高い順。同じ重要度は追加した順 (Sort-Object は安定ソートではないため 2 番目のキーに追加順を使う)。
    # (所見が 1 件だけのとき、@() が無いと foreach がその 1 件の配列の要素を 1 つずつ回してしまう)
    foreach ($f in @($Find | Sort-Object -Property @{ Expression = { $_[0] }; Descending = $true }, @{ Expression = { $_[3] }; Descending = $false })) {
        $lv = [int]$f[0]
        $lab = switch ($lv) { 3 { '■ 要対応' } 2 { '▲ 注意' } 1 { '● 参考' } default { '○ 良好' } }
        $st = switch ($lv) { 3 { 'sevh' } 2 { 'sevm' } default { 'sevl' } }
        Sec-Add $sec @((V2 $lab $st), $f[1], $f[2])
    }
    $secSum.Add($sec)
    if ($res -ne '') {
        $sec = New-Sec '④ -XX:ActiveProcessorCount の判定' '' @() @('key', 'big', 'wrap+')
        Sec-Add $sec @('判定', $res, ($jmsg + $(if ($rec -ne '' -and ($res -eq '要' -or $res -eq '要検討')) { '  →  推奨: -XX:ActiveProcessorCount=' + $rec } else { '' }) + $(if ($resFromLog) { '  (collector.log の判定結果。根拠の cpu_env.csv が無いため「④CPU判定」シートはありません)' } else { '  (根拠は「④CPU判定」シート)' })))
        $secSum.Add($sec)
    }
    # ---- 詳細分析 (所見の根拠・改善案) と追加を推奨するメトリクス ----
    $anaHead = @('項目', '結論', '分析・根拠・改善案'); $anaFmt = @('key', 'bold', 'wrap+')
    # 「判断の確度」の行は、その分析について「追加を推奨するメトリクス」に載せる行があるときだけ、その欄を案内する
    # (行が無い・-NoRecommendedMetrics で欄を出力しないときに、無い欄を案内しない)
    $needAreas = @{}; foreach ($nd in $AnaNeed) { $needAreas[$nd.Area] = 1 }
    function NeedRef($rows, [string]$area) {
        if ($needAreas.ContainsKey($area)) { return }
        foreach ($nr in $rows) { if ($nr[2] -is [string] -and $nr[2].Contains($needHint)) { $nr[2] = $nr[2].Replace($needHint, '') } }
    }
    NeedRef $AnaCpu 'CPU'; NeedRef $AnaHeap 'ヒープ'
    foreach ($ad in $AnaDs) { NeedRef $ad.Rows 'DB 接続プール' }
    if ($AnaCpu.Count -gt 0) {
        $sec = New-Sec '詳細分析: CPU（推奨コア数と改善案）' '負荷中 = JBoss の CPU 使用量が期間中の最大の 25% 以上だった取得。推奨コア数 = 負荷中の 95% 値 ÷ 目標使用率 70% (CPU の待ちがあれば 20% 上乗せ) を 0.25 vCPU 単位に切り上げた値です。この試験の負荷のときの値のため、本番の想定ピークが試験より高い場合はその比率を掛けてください。' $anaHead $anaFmt
        foreach ($r in $AnaCpu) { Sec-Add $sec $r }
        $secSum.Add($sec)
    }
    if ($AnaHeap.Count -gt 0) {
        $sec = New-Sec '詳細分析: ヒープメモリ（現在の設定と改善案）' 'ライブデータ量 = GC で回収できない (使われ続けている) オブジェクトの量で、期間の後半の GC 直後のヒープ・Old 使用量の最小値から推定します。最大ヒープはその 3〜4 倍を目安にし、ヒープ + ヒープ以外 (メタスペース・コードキャッシュ・スレッドのスタック・GC の管理領域・ダイレクトバッファ) をコンテナのメモリ上限の 90% 以内に収めます。' $anaHead $anaFmt
        foreach ($r in $AnaHeap) { Sec-Add $sec $r }
        $secSum.Add($sec)
    }
    for ($i = 0; $i -lt $AnaDs.Count; $i++) {
        $ad = $AnaDs[$i]
        $sec = New-Sec $(if ($ad.Name -ne '') { '詳細分析: DB 接続プール「' + $ad.Name + '」（接続数から見た設定と改善案）' } else { '詳細分析: DB 接続プール' }) $(if ($i -eq 0) { '必要な接続数 = 区間ごとの「平均使用接続数 + 平均待ちスレッド数」の最大。待ちがある場合は、必要な接続数の 1.2 倍と現在の設定の 1.25 倍を目安にします。XA を分ける場合、使用率の分母は合計保管上限です。設定の見直しでは、各サブプールの使用状況、各タスクの保管上限の合計、DB の負荷を確認してください。' } else { '' }) $anaHead $anaFmt
        foreach ($r in $ad.Rows) { Sec-Add $sec $r }
        $secSum.Add($sec)
    }
    if ($AnaNeed.Count -gt 0) {
        # 取得コマンドの <クラスター>・<タスク ID> などに、このタスクの値が分かれば添える (次の試験では新しいタスクの値になる)
        $kv = @()
        $kvx = M 'ecs.Cluster'; if ($kvx -ne '') { $kv += '<クラスター> = ' + ($kvx -replace '^.*:cluster/', '') }
        $kvx = M 'ecs.TaskARN'
        if ($kvx -ne '') { $kv += '<タスク ID> = ' + ($kvx -replace '^.*/', '') } elseif ($who.LogId -match '^[0-9a-f]{32}$') { $kv += '<タスク ID> = ' + $who.LogId }
        $kvx = M 'ecs.container.Name'; if ($kvx -ne '') { $kv += '<コンテナ名> = ' + $kvx }
        $kvx = M 'perf.output_dir'; if ($kvx -ne '') { $kv += '<perf> = ' + $kvx }
        $kvx = M 'jvm.jcmd_command'; if ($kvx -ne '') { $kv += 'jcmd = ' + $kvx }
        $needNote = 'このレポートのデータだけでは判断できない、または推定になっている項目と、それを判断するために追加で集めるデータです。' +
            '優先度: 高 = 無いとその分析を判断できない (判断の確度が「低」)、または改善案を実施する前に確認が必要なデータ。中 = いまは推定で判断しており、集めると実測で判断できるデータ (判断の確度が「中」になる理由)。低 = 判断はできており、原因の切り分け・本番の見積もりに役立つデータ。分析ごとに、優先度の高い順に並べています。' +
            'perf/ の CSV (perf-metrics.sh が出力するもの) は、zip に含めるだけでこのレポートが読み込みます (コンテナ内で perf-metrics.sh pack を実行すると perf/ の全ファイルが .tar.gz 1 つにまとまり、このレポートはそれもそのまま読めます)。' +
            '【取得コマンド】の「コンテナ内」は、ECS Exec でコンテナに入って実行します: aws ecs execute-command --cluster <クラスター> --task <タスク ID> --container <コンテナ名> --interactive --command "/bin/sh"（※注意: AWS ECS Exec は readonlyRootFilesystem: true をサポートしません。標準運用は readonlyRootFilesystem: true のまま自動収集を EFS から回収し、Windows 側でレポート生成・-ConvertJfr を行います。ECS Exec を使う場合は承認された非本番の試験用タスク定義でのみ readonlyRootFilesystem: false にしてください）。' +
            '<PID> = JBoss の JVM のプロセス ID (コンテナ内で jcmd -l を実行し、jboss-modules.jar の行の先頭の数字)、<perf> = perf/ のディレクトリ (/mnt/logs/<front|back>/logs/<サービス>/mid/<LOG_ID>/perf)。jcmd・jstat が PATH に無いときは $JAVA_HOME/bin/jcmd のように JDK の bin から実行します。「タスク定義」はコンテナ定義の environment (または Dockerfile の ENV) で、次に起動するタスクから有効になります。' +
            $(if ($kv.Count -gt 0) { 'このタスクの値: ' + ($kv -join '、') + ' (次の試験では、新しいタスクの値に読み替えてください)。' } else { '' })
        # このブックにあるシートの収集の区分 (シート名の先頭の ①〜④)。ブックにシートが 1 つも無い区分の記号は、この欄に載せない
        # (例: cpu_env.csv が無いブックには ④ のシートが無いため、「cpu_env.csv（④ …）」の ④ を載せない)
        $bookMarks = @{}
        foreach ($s in $Sheets) { $bookMarks[$s.Name.Substring(0, 1)] = 1 }
        if ($secJfrTop.Count -gt 0 -or $secJfrRec.Count -gt 0) { $bookMarks['②'] = 1 }
        if ($secCpu.Count -gt 0) { $bookMarks['④'] = 1 }
        $noMark = -join @(@('①', '②', '③', '④') | Where-Object { -not $bookMarks.ContainsKey($_) })
        $noMarkRe = $(if ($noMark -ne '') { [regex]('[' + $noMark + '] ?') } else { $null })
        function NeedTx([string]$s) { if ($null -eq $noMarkRe) { return $s }; return $noMarkRe.Replace($s, '') }
        $sec = New-Sec '追加を推奨するメトリクス（判断の確度を上げるため）' $needNote @('分析', '追加する項目', '優先度', '理由・取得方法') @('key', 'bold', 'sevl', 'wrap+')
        # 分析ごと (CPU → ヒープ → DB 接続プール = 挙げた順) に、優先度の高い順。同じ優先度は挙げた順
        $areaSeq = @{}; foreach ($nd in $AnaNeed) { if (-not $areaSeq.ContainsKey($nd.Area)) { $areaSeq[$nd.Area] = $nd.Seq } }
        foreach ($nd in @($AnaNeed | Sort-Object -Property @{ Expression = { $areaSeq[$_.Area] } }, @{ Expression = { $_.Pri }; Descending = $true }, @{ Expression = { $_.Seq } })) {
            $pl = switch ($nd.Pri) { 3 { '高' } 2 { '中' } default { '低' } }
            $pf = switch ($nd.Pri) { 3 { 'sevh' } 2 { 'sevm' } default { 'sevl' } }
            Sec-Add $sec @($nd.Area, (NeedTx $nd.Item), (V2 $pl $pf), (NeedTx $nd.Text))
        }
        $secSum.Add($sec)
    }
    $sec = New-Sec '主要指標' '最大・95% 値・平均・最小は、期間中の取得値 (区間の値) から求めています。値が 1 つの行は期間全体の値です。' @('分類', '指標', '最大', '95% 値', '平均', '最小', '単位', '備考') @('key', 'wrap', 'dec1', 'dec1', 'dec1', 'dec1', 'textc', 'wrap')
    $BF = @{ int = 'intb'; dec1 = 'dec1b'; dec2 = 'dec2b'; pct = 'pctb' }
    foreach ($k in $KP) {
        $fm = $k[6]; $fb = $BF[$fm]; if ($null -eq $fb) { $fb = 'dec1b' }
        if ($k[5] -eq 0) { Sec-Add $sec @($k[0], $k[1], (V2 ([Math]::Round([double]$k[2], 3)) $fb), (V2 '' 'muted'), (V2 '' 'muted'), (V2 '' 'muted'), $k[3], $k[4]) }
        else { $s = $k[2]; Sec-Add $sec @($k[0], $k[1], (V2 ([Math]::Round($s.Max, 3)) $fb), (V2 ([Math]::Round($s.P95, 3)) $fm), (V2 ([Math]::Round($s.Avg, 3)) $fm), (V2 ([Math]::Round($s.Min, 3)) $fm), $k[3], $k[4]) }
    }
    $secSum.Add($sec)
    if ($dsSum.Count -gt 0) {
        $poolSummaryNote = $DsWaitNote
        if ($split) { $poolSummaryNote += ' 使用率と最大プールはサブプール考慮後の値です。最大プール欄は最終計測時点の上限です。' }
        $sec = New-Sec 'DB 接続プール（データソース別）' $poolSummaryNote @('データソース', '使用中 最大 / 最大プール', '使用率 最大', '使用率 平均', '期間の待ち（件）', '取得失敗（件）', '平均待ちスレッド 最大', '平均取得（ms、最終）') @('key', 'textc', 'pctb', 'pct', 'int', 'int', 'dec2', 'int')
        foreach ($d in $dsSum) {
            # (プールの統計が期間を通して無効なデータソースは値が 0 のままのため、使用状況の欄は空欄にする)
            if ($d.StatsOff -and -not $d.Used) { Sec-Add $sec @(($d.Name + ' (統計無効)'), ('－ / ' + (N0 $d.Max)), $null, $null, $null, $null, $null, $null); continue }
            Sec-Add $sec @($d.Name, ((N0 $(if ($null -ne $d.In) { $d.In.Max } else { $null })) + ' / ' + (N0 $d.Max)), $(if ($null -ne $d.Us) { [Math]::Round($d.Us.Max, 4) } else { $null }), $(if ($null -ne $d.Us) { [Math]::Round($d.Us.Avg, 4) } else { $null }),
                (V2 $d.Wait $(if ($d.Wait -gt 0) { 'intb' } else { 'int' })), (V2 $d.Fail $(if ($d.Fail -gt 0) { 'intb' } else { 'int' })), $(if ($null -ne $d.Bw) { [Math]::Round($d.Bw.Max, 3) } else { $null }), $d.AvgGet)
        }
        $secSum.Add($sec)
    }
    $act = @($webSum | Where-Object { $_.Req -gt 0 })
    if ($act.Count -gt 0) {
        $hasPartialRec = (@($act | Where-Object { $_.RecState -eq 'partial' }).Count -gt 0)
        $httpSecNote = $(if ($hasPartialRec) { '平均処理時間は record-request-start-time=true の区間のみをリクエスト件数で重み付けしています (未記録の区間を含むリスナーは主要指標の備考・所見を参照)。エラーは Undertow の HTTP 500 応答 (error-count) です。' } else { '' })
        $sec = New-Sec 'HTTP（リスナー別）' $httpSecNote @('リスナー', 'リクエスト（件）', '毎秒 最大', '毎秒 平均', 'エラー（件）', 'エラー率', '平均処理時間（ms）') @('key+1', 'int', 'dec1', 'dec1', 'int', 'pct', 'dec2')
        foreach ($w in $act) {
            $ptCell = $(if ($null -ne $w.MeanMs) { [Math]::Round($w.MeanMs, 2) } elseif ($w.RecState -eq 'unknown') { '記録状態不明' } else { '記録なし' })
            Sec-Add $sec @($w.Name, $w.Req, $(if ($null -ne $w.Rps) { [Math]::Round($w.Rps.Max, 2) } else { $null }), $(if ($null -ne $w.Rps) { [Math]::Round($w.Rps.Avg, 2) } else { $null }), (V2 $w.Err $(if ($w.Err -gt 0) { 'intb' } else { 'int' })), $($PerfRpt::Rnd($w.ErrRate, 4)), $ptCell)
        }
        $secSum.Add($sec)
    }
    # 収集情報の抜粋。値の無い部分は載せない (perf_meta.csv に期待するデータが無いときは、対象・タスクだけになる)。
    # 収集情報シートを非表示にするときは、見出しでそのシートを案内しない
    $metaHidden = -not ($metaOk -or $jvmInfoOk)
    $sec = New-Sec $(if ($metaHidden) { '収集情報（抜粋）' } else { '収集情報（抜粋。全項目は「収集情報」シート）' }) '' @() @('key', 'text+')
    function JoinNz([string]$sep, [string[]]$parts) { return (@($parts | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join $sep) }
    function MU([string]$k, [string]$unit) { $mv = M $k; if ($mv -eq '') { return '' }; return $mv + $unit }
    $ivp = @()
    foreach ($p in @(@('jboss-cli', 'cli'), @('jstat', 'jstat'), @('jcmd', 'jcmd'), @('top', 'top'), @('ps', 'ps'), @('proc', 'proc'))) { $ivv = M ('perf.' + $p[1] + '_interval'); if ($ivv -ne '') { $ivp += $p[0] + ' ' + $ivv } }
    $iv = $(if ($ivp.Count -gt 0) { ($ivp -join ' / ') + ' 秒' } else { '' })
    $ecsFam = M 'ecs.Family'; if ($ecsFam -ne '' -and (M 'ecs.Revision') -ne '') { $ecsFam += ':' + (M 'ecs.Revision') }
    $taskCm = JoinNz ' / ' @((MU 'ecs.Limits.CPU' ' vCPU'), (MU 'ecs.Limits.Memory' ' MiB'))
    $contCm = JoinNz ' / ' @((MU 'ecs.container.Limits.CPU' ' ユニット'), (MU 'ecs.container.Limits.Memory' ' MiB'))
    $startTx = ''
    if ((M 'perf.start_time') -ne '') { $startTx = (M 'perf.start_time') + ' (コンテナの時刻' + $(if ((M 'perf.utc_offset') -ne '') { '、UTC' + (M 'perf.utc_offset') } else { '' }) + ')' }
    foreach ($it in @(@('対象', $who.Label), @('タスク (LOG_ID)', $who.LogId),
            @('ECS', (JoinNz '  ' @($ecsFam, (M 'ecs.container.Name'), (M 'ecs.LaunchType'), (M 'ecs.AvailabilityZone')))),
            @('CPU・メモリ（タスク定義）', (JoinNz '、' @($(if ($taskCm -ne '') { 'タスク ' + $taskCm } else { '' }), $(if ($contCm -ne '') { 'コンテナ ' + $contCm } else { '' })))),
            @('JBoss / JVM', (JoinNz ' / ' @((JoinNz ' ' @((M 'jboss.product-name'), (M 'jboss.product-version'))), (M 'jvm.version')))), @('OS', (M 'container.os')),
            @('収集間隔', $iv), @('JFR', (M 'perf.jfr_note')), @('出力先', (M 'perf.output_dir')),
            @('収集開始', $startTx))) {
        if ([string]::IsNullOrWhiteSpace($it[1])) { continue }
        Sec-Add $sec @($it[0], $it[1])
    }
    $secSum.Add($sec)

    # ==================== 概要（要旨）・雑感 (サマリーの先頭のセクション) ====================
    # 計算用の変数はこの関数内に閉じ、後続の比較用データに渡す候補だけを返す。
    function Add-TaskOverview {
        $ovBneck = ''
        # ---- 共通の値 ----
        $c3 = 0; $c2 = 0; $c1 = 0
        foreach ($f in $Find) { $l0 = [int]$f[0]; if ($l0 -ge 3) { $c3++ } elseif ($l0 -eq 2) { $c2++ } elseif ($l0 -eq 1) { $c1++ } }
        $ovLv = $(if ($c3 -gt 0) { 3 } elseif ($c2 -gt 0) { 2 } else { 0 })
        $reqAll = $httpRequests; $errAll = $httpErrors
        # 文の最初の「。」まで (所見の 1 文目を要旨に使う)
        function OvCut([string]$s) { $p = $s.IndexOf('。'); if ($p -gt 0) { return $s.Substring(0, $p) }; return $s }
        # シリアル値 → -From / -To に渡せる日時
        function OvDt([double]$x) { return [DateTime]::FromOADate($x).ToString('yyyy-MM-dd HH:mm:ss', $Inv) }
        $gcR = $null; if ($null -ne $bJc -and $bJc -gt 0.05 -and $null -ne $bGc) { $gcR = $bGc / $bJc }
        $exS = ColStat $SM['jst'] 'exs'
        $pcS = ColStat $SM['tops'] 'pc'
        $crAll = Z (ColSum $SM['ses'] 'cr')
        $twM = ColMax $SM['fd'] 'tw'

        # HTTP の増分を優先する。代替の top は 1 コア = 100% なのでコアに換算する。
        $isHttp = $rpsBy.Count -gt 0
        $loadSeries = $rpsBy; $lpSrc = 'HTTP のリクエスト数'; $intervalKey = 'perf.cli_interval'
        if (-not $isHttp) {
            $loadSeries = @{}; $lpSrc = 'JBoss の CPU 使用量'
            foreach ($source in @(@($SM['cpu'], 'jc', 1.0, 'perf.proc_interval'), @($SM['tops'], 'pj', 0.01, 'perf.top_interval'))) {
                $sheet = $source[0]
                if ($null -eq $sheet -or -not $sheet.C.ContainsKey('t') -or -not $sheet.C.ContainsKey($source[1])) { continue }
                $ct = [int]$sheet.C['t'] - 1; $cv = [int]$sheet.C[$source[1]] - 1
                foreach ($row in $sheet.Rows) {
                    if ($row[$ct] -is [double] -and $null -ne $row[$cv]) { $loadSeries[$row[$ct]] = [double]$row[$cv] * $source[2] }
                }
                if ($loadSeries.Count -gt 0) { $intervalKey = $source[3]; break }
            }
        }
        $lp = Get-LoadWindow $loadSeries $isHttp ($PerfRpt::D((M $intervalKey)))

        # ---- ボトルネックの推定 (可能性: 3 = 高、2 = 中、1 = 低。所見・詳細分析の値から) ----
        $bn = New-Object System.Collections.Generic.List[object]
        function BnAdd([int]$sc, [string]$name, [string]$why, [int]$ord) { if ($sc -gt 0) { $bn.Add([pscustomobject]@{ S = $sc; Name = $name; Why = $why; O = $ord }) } }
        # CPU
        $cpuSc = 0
        if ($aCpuV -eq '不足') { $cpuSc = $(if ($aWait.Count -gt 0) { 3 } else { 2 }) } elseif ($aCpuV -eq '余裕が少ない') { $cpuSc = $(if ($aWait.Count -gt 0) { 2 } else { 1 }) } elseif ($aWait.Count -gt 0) { $cpuSc = 1 }
        $wy = @()
        if ($null -ne $aRatio) { $wy += '負荷中の 95% 値 ' + (N2 $aDem) + ' コアが取り分 ' + (N2 $aShare) + ' vCPU の ' + (P0 $aRatio) } elseif ($null -ne $aDem) { $wy += '負荷中の 95% 値 ' + (N2 $aDem) + ' コア (取り分は不明)' }
        if ($aWait.Count -gt 0) { $wy += ([string]$aWait[0]).Replace('を超えていました', 'を超過') }
        BnAdd $cpuSc 'CPU' ($wy -join '・') 1
        # DB 接続プール
        $dbSc = 0; $wy = @()
        foreach ($p in $dgDsList) {
            $s0 = 0
            if ($p.Fail -gt 0) { $s0 = 3 } elseif ($p.Wait -gt 0) { $s0 = $(if ($null -ne $p.BwMax -and $p.BwMax -ge 1) { 3 } else { 2 }) } elseif ($p.HitMax) { $s0 = 1 }
            if ($s0 -gt 0) { $wy += '「' + $p.Name + '」で' + $(if ($p.Fail -gt 0) { '取得失敗 ' + (N0 $p.Fail) + ' 件・' } else { '' }) + '期間の待ち ' + (N0 $p.Wait) + ' 件' + $(if ($null -ne $p.BwMax -and $p.BwMax -gt 0) { ' (平均待ちスレッド 最大 ' + (N1 $p.BwMax) + ')' } else { '' }) + '・使用中 最大 ' + (N0 $p.PeakUse) + ' / ' + (N0 $p.PoolCapacity) }
            if ($s0 -gt $dbSc) { $dbSc = $s0 }
        }
        $dbwM = ColMax $SM['ts'] 'dbw'
        if ($dbSc -gt 0 -and $null -ne $dbwM -and $dbwM -gt 0) { $wy += 'DB 接続待ちのスレッド 最大 ' + (N0 $dbwM) + ' 本' }
        BnAdd $dbSc 'DB 接続プール' ($wy -join '・') 2
        # GC・ヒープ
        $gcSc = 0; $wy = @()
        if ($gFullOther -gt 0 -or ($null -ne $gRate -and $gRate -ge 0.05)) { $gcSc = 3 } elseif (($null -ne $gRate -and $gRate -ge 0.02) -or ($null -ne $gcR -and $gcR -ge 0.15)) { $gcSc = 2 } elseif ($null -ne $gcR -and $gcR -ge 0.1) { $gcSc = 1 }
        if ($null -ne $gRate) { $wy += 'GC 時間率 ' + (P1 $gRate) }
        if ($gFullOther -gt 0) { $wy += 'Full GC ' + (N0 $gFullOther) + ' 回' }
        if ($null -ne $gcR) { $wy += 'GC が負荷中の JBoss の CPU の ' + (P0 $gcR) }
        if ($null -ne $aAlloc) { $wy += 'オブジェクトの割り当て 約 ' + (N0 $aAlloc.Rate) + ' MB/秒' }
        BnAdd $gcSc 'GC・ヒープ' ($wy -join '・') 3
        # HTTP の処理スレッド (IO ワーカー)
        $ioSc = 0; $ioWhy = ''; $shI = $SM['iow']
        if ($null -ne $shI -and $shI.C.ContainsKey('bt')) {
            foreach ($g in $shI.Groups) {
                $mp = ColLast $shI 'mp' $g; $qm = ColMax $shI 'q' $g; $hit = 0
                if ($mp -gt 0) { foreach ($v in (ColVals $shI 'bt' $g)) { if ($v -ge $mp) { $hit++ } } }
                $s0 = $(if ($hit -gt 0 -and $qm -gt 0) { 3 } elseif ($hit -gt 0 -or $qm -gt 0) { 2 } else { 0 })
                if ($s0 -gt $ioSc) {
                    $ioSc = $s0; $evidence = @()
                    if ($hit -gt 0) { $evidence += '使用中のスレッドが上限 ' + (N0 $mp) + ' 本に ' + $hit + ' 回到達' }
                    if ($qm -gt 0) { $evidence += 'キューの長さは最大 ' + (N0 $qm) + ' 件' }
                    $ioWhy = 'IO ワーカー「' + $g.Key + '」で' + ($evidence -join '、')
                }
            }
        }
        BnAdd $ioSc 'HTTP の処理スレッド' $ioWhy 4
        # EE・EJB のスレッドプール
        $tpSc = 0; $tpWhy = ''; $shT0 = $SM['tp']
        if ($null -ne $shT0) {
            foreach ($g in $shT0.Groups) {
                $rj = Z (ColSum $shT0 'rj' $g); $qm = Z (ColMax $shT0 'q' $g)
                $s0 = $(if ($rj -gt 0) { 3 } elseif ($qm -gt 0) { 2 } else { 0 })
                if ($s0 -gt $tpSc) { $kk = $g.Key -split "`t"; $pl = $POOLL[$kk[0]]; if ($null -eq $pl) { $pl = $kk[0] }; $tpSc = $s0; $tpWhy = '「' + $pl + ' ' + $kk[1] + '」' + $(if ($rj -gt 0) { 'で拒否 ' + (N0 $rj) + ' 件' } else { 'のキュー 最大 ' + (N0 $qm) + ' 件' }) }
            }
        }
        BnAdd $tpSc 'EE・EJB のスレッドプール' $tpWhy 5
        # ロック競合 (-From / -To 指定時はイベント時刻のない記録全体集計 jfr_contention でスコアを引き上げない)
        $lkSc = 0; $wy = @()
        $abM = ColMax $SM['ts'] 'ab'; $hkM = ColMax $SM['ts'] 'http-task.k'
        $lockMs = $null; if (-not $filtered -and $AT.ContainsKey('jfr_contention') -and $AT['jfr_contention'].Rows.Count -gt 0) { $lockMs = $PerfRpt::GD($AT['jfr_contention'], $AT['jfr_contention'].Rows[0], 'total_ms') }
        if ($null -ne $hkM -and $hkM -gt 0) { $lkSc = $(if ($hkM -ge 3 -or ($null -ne $lockMs -and $lockMs -ge 10000)) { 2 } else { 1 }); $wy += 'HTTP 処理のスレッドのロック待ち (ブロック) 最大 ' + (N0 $hkM) + ' 本' }
        elseif ($null -ne $abM -and $abM -gt 0) { $lkSc = 1; $wy += 'ロック待ち (ブロック) のスレッド 最大 ' + (N0 $abM) + ' 本' }
        if ($lkSc -gt 0 -and $topLock -ne '') { $wy += '参考 (JFR 記録全体' + $(if ($filtered) { '・期間外を含む可能性あり' } else { '' }) + '): 最長ロックは ' + $topLock }
        BnAdd $lkSc 'ロック競合' ($wy -join '・') 6
        # ディスク I/O
        $dkSc = 0; $wy = @()
        $dM = ColMax $SM['jt'] 'ad'; $iwM = ColMax $SM['cpu'] 'cw'; if ($null -eq $iwM) { $iwM = ColMax $SM['tops'] 'wa' }
        if ($null -ne $dM -and $dM -gt 0) { $dkSc = 1; $wy += 'ディスク待ち (D) のスレッド 最大 ' + (N0 $dM) + ' 本' }
        if ($null -ne $iwM -and $iwM -ge 10) { $dkSc = [Math]::Max($dkSc, $(if ($iwM -ge 30) { 2 } else { 1 })); $wy += 'iowait 最大 ' + (N1 $iwM) + '%' }
        BnAdd $dkSc 'ディスク I/O' ($wy -join '・') 7
        # DB・外部サービスの応答 (JFR の socket-read はイベント時刻のない記録全体集計のため、期間別スコア順位から分離して参考表示する)
        $jfrIoRef = ''
        if ($AT.ContainsKey('jfr_io')) {
            $tio = $AT['jfr_io']
            foreach ($r in @($tio.Rows | Select-Object -First 3)) {
                if ($PerfRpt::G($tio, $r, 'kind') -ne 'socket-read') { continue }
                $tms = $PerfRpt::GD($tio, $r, 'total_ms')
                if ($null -ne $tms -and $tms -ge 10000) {
                    $jfrIoRef = '【参考・記録全体（イベント時刻なし）】JFR の socket-read (' + $PerfRpt::G($tio, $r, 'target') + ') の待機合計は ' + (N1 ($tms / 1000.0)) + ' 秒でした' + $(if ($filtered) { '（-From / -To の指定期間内の事象かは不明のため順位から除外）。' } else { '（記録全体の集計のため期間内順位からは分離）。' })
                }
                break
            }
        }
        if ($null -ne $exS -and $exS.Avg -ge 100) { BnAdd 1 '例外の多発' ('例外が平均 ' + (N0 $exS.Avg) + ' 件/秒 作られています') 9 }
        if ($null -ne $pcS -and $pcS.Avg -ge 5) { BnAdd 1 '収集の負荷' ('収集処理の CPU が平均 ' + (N1 $pcS.Avg) + '% (1 コア = 100%)') 10 }
        $bnS = @($bn | Sort-Object -Property @{ Expression = { $_.S }; Descending = $true }, @{ Expression = { $_.O } })
        $bnTop = @($bnS | Where-Object { $_.S -ge 2 })
        if ($bnTop.Count -gt 0) { $ovBneck = [string]$bnTop[0].Name }
        $bnLbl = @{ 3 = '高'; 2 = '中'; 1 = '低' }; $num = @('①', '②', '③', '④', '⑤')
        $bnTxt = ''
        if ($bnS.Count -gt 0) {
            $bl = @(); $k = 0
            foreach ($b in @($bnS | Select-Object -First 4)) { $bl += $num[$k] + ' ' + $b.Name + '（可能性: ' + $bnLbl[[int]$b.S] + '）: ' + $b.Why + '。'; $k++ }
            $bnTxt = ($bl -join "`n") + "`n" + '(所見・詳細分析の値から自動で推定した順位です。根拠の詳しい値は下の各セクション・グラフ・各シートで確認してください)'
        } else {
            $bnTxt = '取得した指標からは、ボトルネックの候補を特定できませんでした。未取得の資源は評価の対象外です。'
        }
        if ($jfrIoRef -ne '') { $bnTxt += "`n" + $jfrIoRef }

        # ---- データの確からしさ ----
        $dq = New-Object System.Collections.Generic.List[string]; $dqLv = 3; $dqWhy = New-Object System.Collections.Generic.List[string]
        $mainG = @($gapList | Sort-Object -Property @{ Expression = { $_.Samples }; Descending = $true } | Select-Object -First 1)
        if ($null -ne $durSec) { $dq.Add('データの期間は ' + (Dur-Jp $durSec) + $(if ($mainG.Count -gt 0) { '、' + $mainG[0].Name + ' の取得は ' + $mainG[0].Samples + ' 回 (' + (N0 $mainG[0].Iv) + ' 秒間隔)' } else { '' }) + 'です。') }
        if ($gapHit.Count -gt 0) { $dq.Add('取得の抜けが ' + (@($gapHit | ForEach-Object { $_.Name + ' ' + $_.N + ' 回 (最大 ' + (N0 $_.Max) + ' 秒)' }) -join '・') + ' あります。'); $dqLv = [Math]::Min($dqLv, 2); $dqWhy.Add('取得の抜け') }
        elseif ($gapList.Count -gt 0) { $dq.Add('取得の抜けはありません。') }
        $cliFail0 = ColCount $SM['jvm'] 'ok' { param($v) $v -eq 0 }
        if ($cliFail0 -gt 0) { $dq.Add('jboss-cli が応答しなかった回が ' + $cliFail0 + ' 回あります。') }
        if ($jbRestart) { $dq.Add('期間中に JBoss の JVM が再起動した可能性があり、前後の値が途切れています。'); $dqLv = 1; $dqWhy.Add('JBoss の再起動') }
        $marks = @{}; foreach ($s in $Sheets) { $marks[$s.Name.Substring(0, 1)] = 1 }
        if ($secJfrTop.Count -gt 0 -or $secJfrRec.Count -gt 0) { $marks['②'] = 1 }
        if ($secCpu.Count -gt 0) { $marks['④'] = 1 }
        $have = @(@('①', '②', '③', '④') | Where-Object { $marks.ContainsKey($_) }); $lack = @(@('①', '②', '③', '④') | Where-Object { -not $marks.ContainsKey($_) })
        $dq.Add('収集の区分は ' + $(if ($have.Count -gt 0) { $have -join '' } else { '(なし)' }) + ' のデータがあります' + $(if ($lack.Count -gt 0) { ' (' + ($lack -join '') + ' のシートはありません' + $(if ($lack -contains '④' -and $res -ne '') { '。④ の判定は collector.log の結果を使っています' } else { '' }) + ')' } else { '' }) + '。')
        $limitedSheets = @($Sheets | Where-Object { $_.Truncated } | ForEach-Object { $_.Name })
        if ($limitedSheets.Count -gt 0) {
            $dq.Add('行数の上限（-MaxRows ' + $MaxRows + '）に達しました。' + ($limitedSheets -join '、') + ' と、それらを使う集計は表示対象の行に限られます。')
            $dqLv = 1; $dqWhy.Add('行数制限')
        }
        if ($null -eq $aAll -and $null -eq $aXmx -and $dgDsList.Count -eq 0) {
            $dqLv = 1; $dqWhy.Add('CPU・ヒープ・DB 接続プールの評価材料が不足')
        }
        $qs = @()
        foreach ($ar0 in @(@('CPU', $AnaCpu), @('ヒープ', $AnaHeap))) { foreach ($r0 in $ar0[1]) { if ([string]$r0[0] -eq '判断の確度') { $qs += $ar0[0] + ' ' + [string]$r0[1] } } }
        foreach ($ad in $AnaDs) { foreach ($r0 in $ad.Rows) { if ([string]$r0[0] -eq '判断の確度') { $qs += 'DB 接続プール' + $(if ($ad.Name -ne '') { '「' + $ad.Name + '」' } else { '' }) + ' ' + [string]$r0[1] } } }
        if ($qs.Count -gt 0) {
            $qLow = @($qs | Where-Object { $_.EndsWith('低') }).Count; $qMid = @($qs | Where-Object { $_.EndsWith('中') }).Count
            if ($qLow -gt 0) { $dqLv = [Math]::Min($dqLv, 1); $dqWhy.Add('詳細分析の確度が低い項目') } elseif ($qMid -gt 0) { $dqLv = [Math]::Min($dqLv, 2); $dqWhy.Add('詳細分析の確度が中の項目') }
            $dq.Add('詳細分析の判断の確度は ' + ($qs -join '・') + ' です' + $(if ($qLow + $qMid -gt 0) { ' (中・低の理由は各詳細分析の「判断の確度」の行' + $(if ($needOn -and $AnaNeed.Count -gt 0) { '、集めるとよいデータは「追加を推奨するメトリクス」' } else { '' }) + ')' } else { '' }) + '。')
        }
        if ($null -ne $durSec -and $durSec -lt 600) { $dq.Add('試験時間が 10 分未満のため、定常状態の評価としては短めです (結果は傾向として扱ってください)。'); $dqLv = [Math]::Min($dqLv, 2); $dqWhy.Add('試験時間が短い') }
        $busyN = $(if ($null -ne $aBusy) { [int]$aBusy.N } elseif ($null -ne $aAll) { [int]$aAll.N } else { 0 })
        if ($busyN -gt 0 -and $busyN -lt 20) { $dq.Add('CPU の推奨に使った負荷中の取得は ' + $busyN + ' 回です。20 回未満では 95% 値が最大値と同じ点になるため、単発のピークで推奨コア数が変わります。'); $dqLv = [Math]::Min($dqLv, 2); $dqWhy.Add('負荷中の標本が少ない') }
        if ($null -ne $lp -and $null -eq $lp.SFrom) { $dqWhy.Add('定常の時間帯が無い'); $dqLv = [Math]::Min($dqLv, 2) }
        $jitR0 = $null; if ($null -ne $bJc -and $bJc -gt 0.05 -and $null -ne $bJit) { $jitR0 = $bJit / $bJc }
        if ($null -ne $jitR0 -and $jitR0 -ge 0.2) { $dq.Add('負荷中の CPU の ' + (P0 $jitR0) + ' を JIT コンパイルが使っており、ウォームアップ中の値を含んでいます。'); $dqLv = [Math]::Min($dqLv, 2); $dqWhy.Add('ウォームアップを含む') }
        if ($null -ne $pcS) { $dq.Add('収集処理の CPU は平均 ' + (N1 $pcS.Avg) + '% (1 コア = 100%) で、' + $(if ($pcS.Avg -ge 5) { '結果に影響している可能性があります。' } else { '結果への影響は小さいと考えられます。' })) }
        if ($filtered) { $dq.Add('期間を指定して作成しています (' + (Get-RangeArgText) + ')。JFR の上位の集計は、期間の指定に関係なく記録全体です。') }
        $dqHead = '確からしさ: ' + $(switch ($dqLv) { 3 { '高' } 2 { '中' } default { '低' } }) + $(if ($dqWhy.Count -gt 0) { ' (' + (@($dqWhy | Select-Object -Unique) -join '・') + ')' } else { ' (判断に必要なデータがそろっています)' }) + "`n"

        # ---- 要旨 (観点ごとの結論) ----
        $ovKey = New-Object System.Collections.Generic.List[string]
        if ($aCpuV -ne '') {
            $x = '・CPU: 評価は「' + $aCpuV + '」。'
            if ($null -ne $aRatio) { $x += '取り分 ' + (N2 $aShare) + ' vCPU に対して負荷中の 95% 値は ' + (N2 $aDem) + ' コア (' + (P0 $aRatio) + ')' } elseif ($null -ne $aDem) { $x += '負荷中の 95% 値は ' + (N2 $aDem) + ' コア (取り分は不明)' }
            if ($aWait.Count -gt 0) { $x += '、CPU の待ちあり' }
            $x += '。推奨は ' + (N2 $aFinalVcpu) + ' vCPU (cpu ' + (N0 $aFinalUnits) + ' ユニット)' + $(if ($aCpuV -eq '適正') { ' で現状維持' } else { '' }) + '。'
            $ovKey.Add($x)
        } elseif ($null -eq $aAll) { $ovKey.Add('・CPU: JBoss の CPU 使用量のデータが無いため判断できません。') }
        if ($res -ne '') {
            $x = '・-XX:ActiveProcessorCount の判定: 「' + $res + '」'
            if ($rec -ne '' -and ($res -eq '要' -or $res -eq '要検討')) { $x += ' (推奨値 ' + $rec + $(if ($null -ne $aApcNew -and (DN $rec) -ne $aApcNew -and ($aCpuV -eq '不足' -or $aCpuV -eq '余裕が少ない')) { '。cpu を ' + (N2 $aFinalVcpu) + ' vCPU に増やす場合は ' + (N0 $aApcNew) } else { '' }) + ')' }
            $ovKey.Add($x + '。')
        }
        if ($vt -ne '' -and $vt -ne '判断できません' -and $null -ne $aXmx) {
            $x = '・ヒープ: 評価は「' + $vt + '」。最大ヒープ ' + (N0 $aXmx) + ' MB'
            if ($null -ne $aLive) { $x += '、ライブデータ 約 ' + (N0 $aLive) + ' MB (' + (P0 $liveR) + ')' }
            if ($null -ne $gRate) { $x += '、GC 時間率 ' + (P1 $gRate) }
            if ($null -ne $fullCount) { $x += '、Full GC ' + (N0 $fullCount) + ' 回' }
            if ($null -ne $aFootR) { $x += '、JVM 全体のメモリはコンテナの上限の ' + (P0 $aFootR) }
            $x += '。'
            if ($null -ne $aXmxRec -and [Math]::Abs($aXmxRec - $aXmx) -ge 1) { $x += '推奨 -Xms' + [int]$aXmxRec + 'm -Xmx' + [int]$aXmxRec + 'm' + $(if ($null -ne $aMemRec) { '・コンテナの memory ' + (N0 $aMemRec) + ' MiB' } else { '' }) + '。' }
            elseif ($null -ne $aMemRec) { $x += '推奨 コンテナの memory ' + (N0 $aMemRec) + ' MiB。' }
            $ovKey.Add($x)
        } elseif ($AnaHeap.Count -gt 0) { $ovKey.Add('・ヒープ: 最大ヒープが分からないため判断できません。') }
        if ($null -ne $shD) {
            if ($dgDsList.Count -gt 0) {
                $parts = @(foreach ($p in $dgDsList) {
                    # (統計が期間を通して無効なプールは値が 0 のままのため、使用中・待ちの 0 を実測として書かない)
                    if ($p.NoStat) { '「' + $p.Name + '」は' + $p.Eval + ' (プールの統計が無効で、使用中・待ちが分かりません。max-pool-size ' + (N0 $p.CurMax) + ')'; continue }
                    '「' + $p.Name + '」は' + $p.Eval + ' (同時使用 最大 ' + (N0 $p.PeakUse) + ' / ' + (N0 $p.PoolCapacity) + $(if ($p.SepPool) { '（サブプール考慮）' } else { '' }) + '・期間の待ち ' + (N0 $p.Wait) + ' 件' + $(if ($p.Fail -gt 0) { '・取得失敗 ' + (N0 $p.Fail) + ' 件' } else { '' }) + $(if ($p.RecMax -ne $p.CurMax -and -not $p.StatsOff) { '。推奨 max-pool-size=' + (N0 $p.RecMax) } else { '' }) + ')' })
                $ovKey.Add('・DB 接続プール: ' + ($parts -join '、') + '。')
                if ($dsCapText -ne '') { $ovKey.Add('・DB 接続の上限: ' + $dsCapText) }
                $bothNames = @($dgDsList | Where-Object { $_.BothVal } | ForEach-Object { $_.Name })
                if ($bothNames.Count -gt 0) { $ovKey.Add('・接続検証: 「' + ($bothNames -join '」「') + '」は validate-on-match と background-validation が両方 true です。公式ドキュメントが同時に有効にしないと定める組み合わせです。詳細は下の「接続検証」です。') }
            } else { $ovKey.Add('・DB 接続プール: 使用状況を評価できるデータソースがありません。') }
        }
        if ($null -ne $shI -and $shI.C.ContainsKey('bt') -and $shI.Groups.Count -gt 0) {
            $g = $shI.Groups[0]; $bs = ColStat $shI 'bt' $g; $mp = Z (ColLast $shI 'mp' $g)
            if ($ioSc -ge 2) { $ovKey.Add('・HTTP の処理スレッド: ' + $ioWhy + '。') }
            elseif ($null -ne $bs) { $ovKey.Add('・HTTP の処理スレッド: 使用中は最大 ' + (N0 $bs.Max) + $(if ($mp -gt 0) { ' / 上限 ' + (N0 $mp) + ' (' + (P0 ($bs.Max / $mp)) + ')' } else { '' }) + $(if ($mp -gt 0) { ' で、記録した範囲では上限に達していません。' } else { ' 本でした。上限は未取得です。' })) }
        }
        $covered = @('④ ActiveProcessorCount', '詳細分析: CPU', '詳細分析: ヒープ', '詳細分析: DB 接続プール', 'DB 接続プール', 'CPU', 'IO ワーカー')
        $oth = @($Find | Where-Object { [int]$_[0] -ge 2 -and $covered -notcontains [string]$_[1] } | Sort-Object -Property @{ Expression = { $_[0] }; Descending = $true }, @{ Expression = { $_[3] } })
        if ($oth.Count -gt 0) { $ovKey.Add('・そのほかの要対応・注意: ' + (@($oth | Select-Object -First 4 | ForEach-Object { '[' + $_[1] + '] ' + (OvCut ([string]$_[2])) }) -join ' / ') + $(if ($oth.Count -gt 4) { ' ほか ' + ($oth.Count - 4) + ' 件' } else { '' }) + '。') }

        # ---- 試験の概要 (1 文を 1 行にして、セルの中で読みやすくする) ----
        $ovLines = New-Object System.Collections.Generic.List[string]
        if ($null -ne $durSec) { $ovLines.Add('期間は ' + (SerialText $script:TMin) + ' ～ ' + (SerialText $script:TMax) + ' の' + (Dur-Jp $durSec) + 'です。') }
        if ($null -ne $reqAll) {
            $ovLines.Add('HTTP のリクエストは ' + (N0 $reqAll) + ' 件でした。')
            if ($null -ne $httpAvgRps) { $ovLines.Add('全リスナーの平均は ' + (N1 $httpAvgRps) + ' 件/秒です。') }
            if ($null -ne $httpPeakRps) { $ovLines.Add('同じ時刻のリスナーを合計したピークは ' + (N1 $httpPeakRps) + ' 件/秒です。') }
            if ($null -ne $errAll) { $ovLines.Add('HTTP 500 エラー (Undertow error-count) は ' + (N0 $errAll) + ' 件でした。') }
        } elseif ($null -ne $SM['web']) { $ovLines.Add('HTTP のリクエスト数は、カウンターの増分が得られず集計できません。') }
        if ($null -ne $rtEst) { $ovLines.Add('リトルの法則による平均応答時間の推定は約 ' + (N0 $rtEst) + ' ms です (サーバーの中での時間。負荷中の ' + $rtN + ' 区間)。') }
        $recW = @($webSum | Where-Object { $null -ne $_.MeanMs })
        if ($recW.Count -gt 0) { $ovLines.Add('Undertow が記録した平均処理時間は ' + (@($recW | ForEach-Object { '「' + $_.Name + '」' + (N1 $_.MeanMs) + ' ms' }) -join '・') + 'です。') }
        if ($null -ne $lp) {
            $ovLines.Add($lpSrc + 'が負荷の基準に達した観測点は ' + $lp.N + ' 回で、最初は ' + (TFmt $lp.From) + '、最後は ' + (TFmt $lp.To) + ' です。')
            if ($null -ne $lp.SFrom) {
                $mean = $(if ($isHttp) { (N1 $lp.SAvg) + ' 件/秒' } else { (N2 $lp.SAvg) + ' コア' })
                $ovLines.Add('最も長く安定していた時間帯は ' + (TFmt $lp.SFrom) + '～' + (TFmt $lp.STo) + '（' + (Dur-Jp $lp.SSec) + '、平均 ' + $mean + '）でした。')
            } else { $ovLines.Add('安定した値が 3 回以上続く時間帯は確認できませんでした。') }
        }
        $txS = ColStat $SM['tx'] 'tps'
        if ($null -ne $txS) { $ovLines.Add('トランザクションのコミットは平均 ' + (N1 $txS.Avg) + ' 件/秒でした。') }
        $txTo = $null; $txHs = $null
        if ($null -ne $SM['tx'] -and $SM['tx'].C.ContainsKey('to')) { $txTo = ColSum $SM['tx'] 'to' }
        if ($null -ne $SM['tx'] -and $SM['tx'].C.ContainsKey('hs')) { $txHs = ColSum $SM['tx'] 'hs' }
        if (($null -ne $txTo -and $txTo -gt 0) -or ($null -ne $txHs -and $txHs -gt 0)) {
            $ovLines.Add('トランザクションのタイムアウトは ' + (N0 (Z $txTo)) + ' 件、ヒューリスティックは ' + (N0 (Z $txHs)) + ' 件です（jboss-cli の transactions）。サーバログの Narayana（com.arjuna）が FATAL だと、この件数はログに出ません。ログレベルはこの値だけでは分かりません。')
        }
        $ov1 = ($ovLines.ToArray() -join "`n")

        # ---- 雑感 (全体の印象と、値の組み合わせから読み取れること) ----
        $im = New-Object System.Collections.Generic.List[string]
        switch ($ovLv) {
            3 { $im.Add('要対応の所見があります。設定と実測値の対応を、下の所見で確認してください。') }
            2 { $im.Add('注意の所見があります。JMeter で応答時間が伸びた時間帯と、該当する指標の推移を照合してください。') }
            default { $im.Add('取得した指標には要対応・注意の所見がありません。性能目標を満たしたかは JMeter の応答時間とエラー率で確認してください。') }
        }
        if ($bnTop.Count -gt 0) {
            $why0 = [string]$bnTop[0].Why
            $lead = $(if ($why0 -ne '') { 'いちばん気になるのは「' + $bnTop[0].Name + '」で、' + $why0 + ' という状態でした。' } else { 'いちばん気になるのは「' + $bnTop[0].Name + '」です。' })
            if ($bnTop.Count -ge 2) { $lead += '次いで「' + $bnTop[1].Name + '」' + $(if ($bnTop.Count -ge 3) { '・「' + $bnTop[2].Name + '」' } else { '' }) + 'にも詰まりの兆候があります。' }
            $im.Add($lead)
        }
        if (($aCpuV -eq '不足' -or $aCpuV -eq '余裕が少ない') -and $null -ne $gcR -and $gcR -ge 0.15) { $im.Add('CPU のうち約 ' + (P0 $gcR) + ' を GC が使っているため、先にヒープを広げて GC を減らすと、CPU の不足も和らぐ可能性があります。') }
        if ($res -eq '要' -and $null -ne $aJvmCpu -and $null -ne $aShare) { $im.Add('JVM が CPU を ' + (N0 $aJvmCpu) + ' 個と見込んで GC・JIT・Undertow のスレッドを作っている点も、取り分 ' + (N2 $aShare) + ' vCPU に対しては多すぎます。ActiveProcessorCount の指定は JVM オプションの追加だけで済むため、最初に試す価値があります。') }
        $dbWaitDs = @($dgDsList | Where-Object { $_.Wait -gt 0 -or $_.Fail -gt 0 })
        if ($dbWaitDs.Count -gt 0) {
            $p = $dbWaitDs[0]
            if ($null -ne $p.Au -and $p.Au -ge 50) { $im.Add('「' + $p.Name + '」では接続待ちがあり、接続の平均保持時間は ' + (N0 $p.Au) + ' ms でした。プールを広げる前に、待ちが増えた時間帯の SQL とトランザクションの長さを確認してください。') }
            elseif ($null -ne $p.DMax) { $im.Add('「' + $p.Name + '」で接続待ちがありました。必要な接続数の推定は約 ' + (N0 ([Math]::Ceiling($p.DMax))) + ' 本です。DB 側の接続枠と照合してください。') }
        }
        if ($null -ne $aRatio -and $aRatio -gt 1 -and -not $aShareTask) { $im.Add('負荷中の CPU 使用量が設定上の取り分を超えています。同じタスクの他のコンテナにも負荷がかかる条件で再現するか、確認してください。') }
        if ($null -ne $aGrow) { $im.Add('GC の後に残るヒープが期間の後半に増えており、メモリリークの可能性も頭に置いておく必要があります。') }
        if ($null -ne $exS -and $exS.Avg -ge 100) { $im.Add('例外が毎秒 ' + (N0 $exS.Avg) + ' 件作られているのも気になる点です。業務で想定した例外でなければ、発生源を調べる価値があります (スタックトレースの作成は CPU を使います)。') }
        if ($reqAll -gt 0 -and $crAll -ge 100 -and $crAll / $reqAll -ge 0.5) { $im.Add('HTTP リクエスト ' + (N0 $reqAll) + ' 件に対し、新規セッションは ' + (N0 $crAll) + ' 件でした。JMeter の Cookie 管理とアプリでセッションを作る条件を確認してください。') }
        if ($null -ne $twM -and $twM -ge 1000) { $im.Add('TIME_WAIT が最大 ' + (N0 $twM) + ' 本あり、接続の再利用 (Keep-Alive) が効いていない可能性があります。') }
        if ($null -ne $durSec -and $durSec -lt 600) { $im.Add('試験時間が ' + (Dur-Jp $durSec) + ' と短いため、ここでの結論は傾向として扱い、10 分以上の定常負荷で確かめるのがお勧めです。') }
        $imTake = 3
        if ($dsCliIm -ne '') { $im.Insert(0, $dsCliIm); $imTake = 4 }
        $imTxt = @($im | Select-Object -First $imTake)

        # ---- 次の一手 (優先順。影響の大きさと試しやすさの順) ----
        $act0 = New-Object System.Collections.Generic.List[object]
        function ActAdd([double]$pr, [string]$t) { foreach ($a0 in $act0) { if ($a0.T -eq $t) { return } }; $act0.Add([pscustomobject]@{ P = $pr; T = $t; Seq = $act0.Count }) }
        $gRateTx = $(if ($null -ne $gRate) { P1 $gRate } else { '－' })
        if ($null -ne $aFootR -and $aFootR -ge 1.0 -and $null -ne $aMemRec) { ActAdd 3.6 ('コンテナの memory を ' + (N0 $aMemRec) + ' MiB に増やす (JVM 全体のメモリがコンテナの上限を超える危険。OOM で強制終了されるおそれがあります)') }
        foreach ($p in $dgDsList) { if ($p.Fail -gt 0 -and $p.RecMax -gt $p.CurMax) { ActAdd 3.4 ('「' + $p.Name + '」の max-pool-size を ' + (N0 $p.CurMax) + ' → ' + (N0 $p.RecMax) + ' に (接続の取得失敗 ' + (N0 $p.Fail) + ' 件。先に DB の max_connections の余裕を確認)') } }
        foreach ($p in $dgDsList) {
            if ($p.BothVal) { ActAdd 3.3 ('「' + $p.Name + '」は validate-on-match と background-validation の一方だけを true にして、同じ負荷でプールの待ちと接続の破棄を比べる（両方を一度に変えない）') }
        }
        if ($res -eq '要' -and $rec -ne '') { ActAdd 3.0 ('PREPEND_JAVA_OPTS に -XX:ActiveProcessorCount=' + $rec + ' を追加 (JVM のスレッド数を取り分に合わせる。JVM オプションの追加だけで試せます' + $(if ($null -ne $aApcNew -and (DN $rec) -ne $aApcNew -and ($aCpuV -eq '不足' -or $aCpuV -eq '余裕が少ない')) { '。cpu を ' + (N2 $aFinalVcpu) + ' vCPU に増やす場合は -XX:ActiveProcessorCount=' + (N0 $aApcNew) } else { '' }) + ')') }
        if ($aHeapV -eq '不足' -and $null -ne $aXmxRec) { ActAdd 2.7 ('最大ヒープを ' + (N0 $aXmx) + ' → ' + [int]$aXmxRec + ' MB に (-Xms も同じ値に。GC 時間率 ' + $gRateTx + ' を 2% 未満に)') }
        foreach ($p in $dgDsList) { if ($p.Fail -le 0 -and $p.Wait -gt 0 -and $p.RecMax -gt $p.CurMax) { ActAdd 2.6 ('「' + $p.Name + '」の max-pool-size を ' + (N0 $p.CurMax) + ' → ' + (N0 $p.RecMax) + ' に (空き接続の待ち ' + (N0 $p.Wait) + ' 件' + $(if ($null -ne $p.Au -and $p.Au -ge 50) { '。合わせて接続の保持時間 (平均 ' + (N0 $p.Au) + ' ms) の短縮も' } else { '' }) + ')') } }
        if ($aHeapV -eq '余裕が少ない' -and $null -ne $aXmxRec -and $aXmxRec -gt $aXmx + 1) { ActAdd 2.5 ('最大ヒープを ' + (N0 $aXmx) + ' → ' + [int]$aXmxRec + ' MB に (-Xms も同じ値に。GC 時間率 ' + $gRateTx + ' を 2% 未満に)') }
        if ($aCpuV -eq '不足' -or $aCpuV -eq '余裕が少ない' -or $aCpuV -like '取り分が不明*') {
            $actTaskTxt = $(if ($null -ne $aTaskRec) { ' (タスクは ' + (N2 $aTaskRec[0]) + ' vCPU 以上' + (FgPvNote $aTaskRec) + ')' } elseif ($null -ne $aTaskNeed) { ' (該当する Fargate タスク構成なし: タスク分割を検討)' } else { '' })
            ActAdd 2.4 ('コンテナの cpu を ' + (N0 $aFinalUnits) + ' ユニット (' + (N2 $aFinalVcpu) + ' vCPU) に' + $actTaskTxt + $(if ($null -ne $gcR -and $gcR -ge 0.15) { '。ヒープの見直しで GC の CPU が減ってから最終的な値を決めると無駄がありません' } else { '' }))
        }
        if ($ioSc -ge 2) { ActAdd 2.3 ('HTTP の処理スレッドの上限 (task-max-threads) と、遅い処理 (DB の待ちなど) を確認') }
        if ($tpSc -ge 2) { ActAdd 2.2 ('EE・EJB のスレッドプール ' + $tpWhy + ' の上限・キューを確認') }
        if ($lkSc -ge 2) { ActAdd 2.0 $(if ($AT.ContainsKey('jfr_contention')) { '「②JFR上位」でロック待ちの場所と待ち時間を確認' } else { 'スレッドダンプまたは JFR でロック待ちの場所と待ち時間を確認' }) }
        if ($null -ne $aXms -and $null -ne $aXmxRec -and $aXms -lt $aXmxRec * 0.9) { ActAdd 1.6 ('-Xms を -Xmx と同じ値に (ヒープの拡張に伴う GC と、負荷の立ち上がりの遅れを防ぐ)') }
        if ($null -ne $exS -and $exS.Avg -ge 100) { ActAdd 1.5 '例外の発生源を JFR (JDK Mission Control の例外のページ) で確認' }
        if ($reqAll -gt 0 -and $crAll -ge 100 -and $crAll / $reqAll -ge 0.5) { ActAdd 1.4 'JMeter の HTTP Cookie マネージャーの有無と、アプリがセッションを作る処理を確認' }
        if ($aCpuV -like '余裕が大きい*') { ActAdd 1.3 ('コンテナの cpu を ' + (N0 $aFinalUnits) + ' ユニットに減らせる見込み (本番の想定ピークを見込んで判断)') }
        if ($aHeapV -like '大きめ*' -and $null -ne $aXmxRec) { ActAdd 1.2 ('最大ヒープを ' + [int]$aXmxRec + ' MB に減らせる見込み (ライブデータ量の 4 倍以上を保つ)') }
        if ($null -ne $lp -and $null -ne $lp.SFrom -and -not $filtered -and ($lp.SFrom -gt $lp.From -or $lp.STo -lt $lp.To)) {
            ActAdd 1.1 ('定常の時間帯だけで評価し直す: -From "' + (OvDt $lp.SFrom) + '" -To "' + (OvDt $lp.STo) + '" を付けて作成 (立ち上がり・終わりを除いた CPU・GC を見られます)')
        }
        if ($null -ne $durSec -and $durSec -lt 600) { ActAdd 1.0 '10 分以上の定常負荷で再試験し、結果の再現性を確認' }
        $hiNeed = @($AnaNeed | Where-Object { $_.Pri -ge 3 })
        if ($needOn -and $hiNeed.Count -gt 0) { ActAdd 0.9 ('「追加を推奨するメトリクス」の優先度「高」の項目を集める (' + (@($hiNeed | Select-Object -First 3 | ForEach-Object { ([string]$_.Item -split '（')[0] }) -join '、') + ')') }
        if ($act0.Count -eq 0) { ActAdd 0.5 '試験時の応答時間とエラー率を JMeter の結果で確認し、同じ時間帯の資源の推移と照合' }
        $acts = @($act0 | Sort-Object -Property @{ Expression = { $_.P }; Descending = $true }, @{ Expression = { $_.Seq } } | Select-Object -First 5)
        $nx = @(); for ($i = 0; $i -lt $acts.Count; $i++) { $nx += ([string]($i + 1) + '. ' + $acts[$i].T) }

        # ---- 行 ----
        $ovSent = switch ($ovLv) { 3 { '性能・安定性に影響する問題があり、対応が必要です。' } 2 { '性能に影響する可能性のある項目があります。' } default { '取得した指標に要対応・注意の所見はありません。' } }
        $ovHead = switch ($ovLv) { 3 { '■ 要対応あり' } 2 { '▲ 注意あり' } default { '要対応・注意なし' } }
        $secOv = New-Sec '概要（要旨）・雑感' '' @() @('key', 'wrap+')
        $keyText = $(if ($ovKey.Count -gt 0) { $ovKey.ToArray() -join "`n" } else { '資源別の評価に必要なデータが不足しています。' })
        Sec-Add $secOv @('要旨', $keyText)
        Sec-Add $secOv @('雑感', ($imTxt -join "`n"))
        $severity = $(if ($ovLv -ge 3) { 'sevh' } elseif ($ovLv -eq 2) { 'sevm' } else { 'sevl' })
        Sec-Add $secOv @('総合評価', (V2 ($ovHead + '（要対応 ' + $c3 + ' 件、注意 ' + $c2 + ' 件、参考 ' + $c1 + ' 件）。' + $ovSent) $severity))
        if ($ov1 -ne '') { Sec-Add $secOv @('試験の概要', $ov1) }
        Sec-Add $secOv @('ボトルネックの推定', $bnTxt)
        Sec-Add $secOv @('データの確からしさ', ($dqHead + ($dq.ToArray() -join "`n")))
        Sec-Add $secOv @('次の一手', ($nx -join "`n"))
        $secSum.Insert(0, $secOv)
        return $ovBneck
    }
    $ovBneck = Add-TaskOverview

    # ==================== ブックの書き出し ====================
    # 期間の長さは「時:分:秒」(24 時間以上も時間を通算する。hh だと日の部分が落ちて 26 時間が 02:00:00 になる)
    $range = (SerialText $script:TMin) + ' ～ ' + (SerialText $script:TMax) + '（' + (Dur-Text $durSec) + '）'
    # -UseRecordedTime: perf_meta.csv の utc_offset (+0900 など) を表示する (以前は未定義の変数を参照して「(UTC)」だけになっていた)
    $uo = M 'perf.utc_offset'
    $uoTxt = $(if ($uo -match '^([+-])([0-9]{2})([0-9]{2})$') { 'UTC' + $Matches[1] + $Matches[2] + ':' + $Matches[3] } elseif ($uo -ne '') { 'UTC' + $uo } else { 'UTC。perf_meta.csv に utc_offset が無いため UTC として扱っています' })
    $tzNote = $(if ($UseRecordedTime) { 'コンテナで記録した時刻 (' + $uoTxt + ')' } else { 'この PC のタイムゾーン (' + [TimeZoneInfo]::Local.DisplayName + ')' })
    $Book = New-Object System.Collections.Generic.List[object]
    # Desc / Src = 凡例のシートの一覧に載せる内容と元のファイル (このブックの作成に使ったものだけ)。
    # Hidden = 非表示のシート (Excel の「再表示」で見られる。凡例には載せない)
    function BookAdd([string]$name, [string]$kind, $obj, [string]$desc = '', [string[]]$src = @(), [bool]$hidden = $false) { $Book.Add([pscustomobject]@{ Name = $name; Kind = $kind; Obj = $obj; Desc = $desc; Src = $src; Hidden = $hidden }) }
    function TblAdd($s) { $dsc = $SheetDesc[$s.Name]; if ($null -eq $dsc) { $dsc = $s.Title }; BookAdd $s.Name 'table' $s $dsc @($s.Src) }
    $usedFiles = UsedOf (@('perf_meta.csv') + @($TsNames | ForEach-Object { $_ + '.csv' }) + @($AllNames | ForEach-Object { $_ + '.csv' }) + @('collector.log', 'jvm_info.txt'))
    $sumParts = @('概要（要旨）・雑感 (要旨・雑感・総合評価・試験の概要・ボトルネックの推定・データの確からしさ・次の一手)')
    $sumParts += '所見 (要対応・注意・参考)'
    if ($res -ne '') { $sumParts += '④ -XX:ActiveProcessorCount の判定' + $(if ($resFromLog) { ' (collector.log から)' } else { '' }) }
    $ap = @(); if ($AnaCpu.Count -gt 0) { $ap += 'CPU の推奨コア数' }; if ($AnaHeap.Count -gt 0) { $ap += 'ヒープメモリ' }; if ($AnaDs.Count -gt 0) { $ap += 'DB 接続プール' }
    if ($ap.Count -gt 0) { $sumParts += '詳細分析 (' + ($ap -join '・') + ' の評価と改善案)' }
    if ($AnaNeed.Count -gt 0) { $sumParts += '追加を推奨するメトリクス' }
    $sumParts += '主要指標 (最大・95% 値・平均・最小)'
    if ($dsSum.Count -gt 0) { $sumParts += 'データソース別の表' }
    if ($act.Count -gt 0) { $sumParts += 'リスナー別の表' }
    $sumParts += '収集情報の抜粋'
    BookAdd 'サマリー' 'summary' $null ($sumParts -join '、') @('このブックの作成に使ったすべてのファイル (下の一覧)')
    $chSecs = @($ChartSecs | Where-Object { $_.Charts.Count -gt 0 })
    $nCh = 0; $chSrc = @(); $srcBy = @{}; foreach ($s in $Sheets) { $srcBy[$s.Name] = @($s.Src) }
    if ($AT.ContainsKey('jfr_hot_methods')) { $srcBy['②JFR上位'] = (UsedOf @('jfr_hot_methods.csv')) }
    if ($secCpu.Count -gt 0) { $srcBy['④CPU判定'] = (UsedOf @('cpu_env.csv')) }
    foreach ($cs in $chSecs) { foreach ($ch in $cs.Charts) { $nCh++; foreach ($se in $ch.Series) { if ($null -ne $se.S -and $srcBy.ContainsKey($se.S)) { foreach ($f in $srcBy[$se.S]) { if ($chSrc -notcontains $f) { $chSrc += $f } } } } } }
    BookAdd 'グラフ' 'charts' $null $(if ($nCh -gt 0) { (@($chSecs | ForEach-Object { $_.Title }) -join '・') + ' のグラフ ' + $nCh + ' 個 (時系列の時間軸は共通、JFR 上位・CPU 判定は棒グラフ) と、各グラフの下の概況 (グラフから読み取れる状況)' } else { '時系列グラフ (この期間はデータがありません)' }) $chSrc
    foreach ($s in $Sheets) { if ($s.Name.StartsWith('①')) { TblAdd $s } }
    foreach ($s in $Sheets) { if ($s.Name.StartsWith('②')) { TblAdd $s } }
    if ($secJfrTop.Count -gt 0) { BookAdd '②JFR上位' 'jfrtop' $null $SheetDesc['②JFR上位'] (UsedOf @('jfr_hot_methods.csv', 'jfr_contention.csv', 'jfr_io.csv', 'jfr_vm_operations.csv')) }
    if ($secJfrRec.Count -gt 0) { BookAdd '②JFR記録' 'jfrrec' $null $SheetDesc['②JFR記録'] (UsedOf @('jfr_summary.csv', 'jfr_env.csv')) }
    foreach ($s in $Sheets) { if ($s.Name.StartsWith('③')) { TblAdd $s } }
    if ($secCpu.Count -gt 0) { BookAdd '④CPU判定' 'cpujudge' $null $SheetDesc['④CPU判定'] (UsedOf @('cpu_env.csv')) }
    foreach ($s in $Sheets) { if ($s.Name.StartsWith('④')) { TblAdd $s } }
    if ($null -ne $shLog) { TblAdd $shLog }
    # 期待されるデータ (perf_meta.csv の収集条件・環境・ECS の値、jvm_info.txt) が無いときは非表示にする
    BookAdd '収集情報' 'meta' $null $SheetDesc['収集情報'] (UsedOf @('perf_meta.csv', 'jvm_info.txt')) $metaHidden
    BookAdd '凡例' 'legend' $null
    $usedNote = '・このブックの作成に使ったファイル (' + $usedFiles.Count + ' 個): ' + ($usedFiles -join '・') + '。上の表は、このブックにあるシートだけを載せています。'
    if ($jfrDir -ne $dir) { $usedNote += 'jfr_*.csv は perf/jfr/ の .jfr をこの PC で変換したものです (-ConvertJfr)。' }
    if ($filtered) { $usedNote += '-From / -To の期間にデータが無いファイルは使っていません。' }
    $usedNote += 'perf/ にほかの CSV (perf-metrics.sh の出力) を含めると、そのシートとグラフも作ります。'

    # ==================== 比較サマリー (別ブック) に載せる値 ====================
    # タスクごとに期間全体の値を 1 つずつ求める ($CmpDefs の指標)。全タスクのブックを作った後で、ECS サービス内の
    # タスク間・サービス間の比較のブックにまとめる (Write-CmpBook)。ブックを作れたタスクだけを載せる
    $dg = @{}
    function DgSet([string]$id, $v) { if ($null -ne $v) { $x = $PerfRpt::D($v); if ($null -ne $x) { $dg[$id] = [double]$x } } }
    # 詳細分析の「評価」の結論
    function AnaVal($rows) { foreach ($r in $rows) { if ([string]$r[0] -eq '評価') { $v = $r[1]; if ($v -is [hashtable]) { $v = $v['V'] }; return [string]$v } }; return '' }
    # 処理量
    DgSet 'req' $httpRequests; DgSet 'err' $httpErrors; DgSet 'rps' $httpAvgRps
    DgSet 'errp' ($PerfRpt::Div($pairedErrors, $pairedRequests))
    if ($timedRequests -gt 0) { DgSet 'ptime' ($totalProcessingMs / $timedRequests) }
    DgSet 'areq' (ColMax $SM['jvm'] 'ar')
    DgSet 'rtest' $rtEst
    $x = ColStat $SM['tx'] 'tps'; if ($null -ne $x) { DgSet 'tps' $x.Avg }
    # CPU
    if ($null -ne $aAll) { DgSet 'cpu' $aAll.Avg; DgSet 'cpu95' $aAll.P95; DgSet 'cpumax' $aAll.Max }
    DgSet 'share' $aShare
    if ($null -ne $aDem -and $null -ne $aShare -and $aShare -gt 0) { DgSet 'cpushr' ($aDem / $aShare) }
    $x = $cpuEv['gc']; if ($null -ne $x) { DgSet 'gccpu' $x.Avg }
    DgSet 'msreq' $aMsPerReq
    $x = $cpuEv['ps']; if ($null -ne $x) { DgSet 'psi' $x.P95 }
    $x = $cpuEv['st']; if ($null -ne $x) { DgSet 'steal' $x.P95 }
    DgSet 'reccpu' $aFinalVcpu
    # ヒープ・GC
    $x = $maxHeapMB; if ($null -eq $x) { $x = $aXmx }; DgSet 'xmx' $x
    $x = ColStat $SM['js'] 'hu'; if ($null -eq $x) { $x = ColStat $SM['jvm'] 'hu' }
    if ($null -ne $x) { DgSet 'heap' $x.Avg; DgSet 'heapmax' $x.Max }
    DgSet 'oldp' (ColMax $SM['js'] 'opm')
    DgSet 'live' $aLive
    if ($null -ne $SM['js']) {
        $shJ = $SM['js']
        DgSet 'gcr' $gRate
        if ($null -ne $jsD_ygc -and $jsD_ygc.Valid -ge 2 -and $jsD_ygc.Span -gt 0) { DgSet 'ygcm' ($jsD_ygc.TimedSum / ($jsD_ygc.Span / 60.0)) }
        DgSet 'ygca' $yaAll
        DgSet 'meta' (ColMax $shJ 'mu')
    }
    DgSet 'fgc' $fullCount
    if ($null -ne $gLp) { DgSet 'gcmax' $gLp.Max }
    if ($null -ne $aAlloc) { DgSet 'alloc' $aAlloc.Rate }
    DgSet 'recxmx' $aXmxRec
    # DB 接続プール (全データソース)。プールの統計が期間を通して無効なデータソースだけのときは、値が 0 のまま (実測ではない) のため
    # 比較の値に入れない (比較サマリーで「待ちなし」と数えないため)
    if ($null -ne $SM['ds'] -and @($dsSum | Where-Object { -not ($_.StatsOff -and -not $_.Used) }).Count -gt 0) {
        $x = SumByTime $SM['ds'] 'in'; if ($null -ne $x) { DgSet 'dbin' $x.Avg; DgSet 'dbinmax' $x.Max }
        DgSet 'dbus' (ColMax $SM['ds'] $dsUseCol); DgSet 'dbwait' (ColSum $SM['ds'] 'wd'); DgSet 'dbfail' (ColSum $SM['ds'] 'fd'); DgSet 'dbbw' (ColMax $SM['ds'] 'bw')
    }
    # スレッド・接続
    $x = SumByTime $SM['iow'] 'bt'; if ($null -ne $x) { DgSet 'iob' $x.Avg; DgSet 'iobmax' $x.Max }
    $x = ColMax $SM['jvm'] 'lt'; if ($null -eq $x) { $x = ColMax $SM['js'] 'thr' }; DgSet 'thr' $x
    DgSet 'blk' (ColMax $SM['ts'] 'ab'); DgSet 'dbw' (ColMax $SM['ts'] 'dbw')
    $x = SumByTime $SM['ses'] 'act'; if ($null -ne $x) { DgSet 'ses' $x.Max }
    DgSet 'fd' (ColMax $SM['fd'] 'fd'); DgSet 'tcpin' (ColMax $SM['fd'] 'ti'); DgSet 'cw' (ColMax $SM['fd'] 'cw')
    # 所見の件数と、■ 要対応・▲ 注意 の所見 (重要度の高い順)
    $fcnt = @(0, 0, 0, 0); foreach ($f in $Find) { $fcnt[[Math]::Min(3, [Math]::Max(0, [int]$f[0]))]++ }
    DgSet 'f3' $fcnt[3]; DgSet 'f2' $fcnt[2]; DgSet 'f1' $fcnt[1]
    $dgF = New-Object System.Collections.Generic.List[object]
    foreach ($f in $Find) { if ([int]$f[0] -ge 2) { $dgF.Add($f) } }
    $dgF.Sort([Comparison[object]] { param($p, $q) $c = ([int]$q[0]).CompareTo([int]$p[0]); if ($c -ne 0) { return $c }; return ([int]$p[3]).CompareTo([int]$q[3]) })
    # 評価 (詳細分析) と ④ の判定
    $dsv = @(foreach ($ad in $AnaDs) { $v = AnaVal $ad.Rows; if ($v -ne '') { $(if ($ad.Name -ne '') { $ad.Name + ': ' + $v } else { $v }) } })
    # bneck = 概要の「ボトルネックの推定」の 1 位 (可能性 中以上。比較サマリーの概要でタスクを横断して数える)
    $dgT = @{ cpuv = (AnaVal $AnaCpu); heapv = (AnaVal $AnaHeap); dsv = ($dsv -join '・'); bneck = $ovBneck
        apc = $(if ($res -ne '') { $res + $(if ($rec -ne '' -and ($res -eq '要' -or $res -eq '要検討')) { ' (推奨値 ' + $rec + ')' } else { '' }) } else { '' }) }
    $bGcR = $null; $bJitR = $null
    if ($null -ne $bJc -and $bJc -gt 0.05) {
        if ($null -ne $bGc) { $bGcR = $bGc / $bJc }
        if ($null -ne $bJit) { $bJitR = $bJit / $bJc }
    }
    $dgAna = [pscustomobject]@{
        Heap = [pscustomobject]@{
            Xmx = $aXmx; Xms = $aXms; XmxErg = $aXmxErg; RamPctSet = [bool]$aRamPctSet; GcName = [string]$aGcName
            HuMax = $(if ($null -ne $aHu) { [double]$aHu.Max } else { $null })
            OuMax = $(if ($null -ne $aOu) { [double]$aOu.Max } else { $null })
            MuMax = $(if ($null -ne $aMu) { [double]$aMu.Max } else { $null }); MetaMax = $aMetaMax
            Live = $aLive; LiveUp = $aLiveUp; LiveR = $liveR; Grow = $aGrow
            GcRate = $gRate; FullOther = [double]$gFullOther; FullSys = [double]$gFullSys
            GcPauseMax = $(if ($null -ne $gLp) { [double]$gLp.Max } else { $null })
            HaP95 = $(if ($null -ne $haS) { [double]$haS.P95 } else { $null })
            Rss = $aRss; Foot = $aFoot; NonPart = $aNonPart; MemLim = $aMemLim; TaskMem = $aTaskMem; FootR = $aFootR
            HeapV = [string]$aHeapV; HeapLv = [int]$aHeapLv; MemV = [string]$aMemV; MemLv = [int]$aMemLv; Lv = [int]$lvH; Eval = [string]$vt
            XmxRec = $aXmxRec; MemRec = $aMemRec; HasGc = ($null -ne $shJs -or $null -ne $shJg)
            AllocMBs = $(if ($null -ne $aAlloc) { [double]$aAlloc.Rate } else { $null })
        }
        Db = [pscustomobject]@{
            HasFile = ($null -ne $shD); Pools = @($dgDsList.ToArray())
            Unused = @($unusedDs.ToArray()); DbWaitThrMax = (ColMax $SM['ts'] 'dbw')
        }
        Cpu = [pscustomobject]@{
            Share = $aShare; ShareSrc = [string]$aShareSrc; ContUnits = $aContUnits; TaskCpu = $aTaskCpu
            JvmCpu = $aJvmCpu; CpusOs = $aCpusOs; ApcSet = $aApcSet; ApcNew = $aApcNew; ApcCur = $aApcCur
            Dem = $aDem; Ratio = $aRatio; Wait = @($aWait.ToArray())
            Eval = [string]$aCpuV; Lv = [int]$aCpuLv; FinalUnits = $aFinalUnits; FinalVcpu = $aFinalVcpu
            TaskRecVcpu = $(if ($null -ne $aTaskRec) { [double]$aTaskRec[0] } else { $null })
            OthersUnits = $aOthers; OthersMem = $aOthersMem
            GcRatio = $bGcR; JitRatio = $bJitR; GcErg = $aGcErg
            BusyN = $(if ($null -ne $aBusy) { [int]$aBusy.N } else { 0 }); MsPerReq = $aMsPerReq
            ApcRes = [string]$res; ApcRec = [string]$rec
            HasCpu = ($null -ne $aAll)
        }
    }

    $dgObj = [pscustomobject]@{ Who = $who; File = [IO.Path]::GetFileName($outPath); Path = $outPath; TMin = $script:TMin; TMax = $script:TMax; V = $dg; T = $dgT; Find = $dgF; Ana = $dgAna; UseRecorded = [bool]$UseRecordedTime }
    $repTitle = $Title + $(if ($who.Label -ne '') { '　' + $who.Label } else { '' })
    Update-TaskSubProgress 0.50 ("集計分析完了・Excel ブック書き出し中 ({0} シート)" -f $Book.Count) $true
    $nChart = Write-Book $outPath $Book {
        param($zip, $b, $idx, $ent)
        $subFrac = 0.50 + (0.45 * ([double]($idx - 1) / [Math]::Max(1, $Book.Count)))
        Update-TaskSubProgress $subFrac ("シート書き出し中 ({0}/{1}): {2}" -f $idx, $Book.Count, $b.Name) $false
        switch ($b.Kind) {
            'table' { Write-Info ("シートを書いています: {0} ({1:N0} 行)" -f $b.Name, $b.Obj.Rows.Count); Write-TableSheet $zip $b.Obj $idx }
            'summary' {
                $sub = $(if ($who.Label -ne '') { $who.Label + '　　' } else { '' }) + 'タスク ' + $who.LogId + '　　' + $range
                $note = '時刻は ' + $tzNote + ' で表示しています。' + $(if ($filtered) { '期間を指定しています (' + (Get-RangeArgText) + ')。' } else { '' }) + '作成: ' + (Get-Date -Format 'yyyy/MM/dd HH:mm') + '　New-PerfMetricsReport.ps1 ' + $Version
                Add-TextEntry $zip $ent (Write-SectionsSheet $idx $b.Name $Title $note @(16, 34, 12, 12, 12, 12, 9, 46) $secSum 'FF000000' 'portrait' $true $sub)
            }
            'charts' {
                Write-Info 'グラフを作成しています...'
                $xUnitNote = $(if ($script:ChartTimeUnitEff -eq '1h') { '、横軸目盛: 1時間単位（横広 1 列レイアウト）' } elseif ($script:ChartTimeUnitEff -ne 'auto') { '、横軸目盛: ' + (Get-ChartTimeUnitLabel $script:ChartTimeUnitEff) } else { '' })
                Add-TextEntry $zip $ent (Write-ChartsSheet $zip $idx $b.Name ('グラフ　' + $who.Label + '　' + $who.LogId) ('時系列グラフの時間軸は全グラフ共通 (' + $range + '、' + $tzNote + $xUnitNote + ')。モノトーン表示のため、折れ線は線の種類 (実線 → 破線 → 点線 → 長破線 → 一点鎖線 の順)、棒グラフは濃淡で系列を区別しています。各グラフの下の「概況」は、そのグラフのデータから読み取れる状況です。元データは各シートにあります。') $true)
            }
            'jfrtop' { Add-TextEntry $zip $ent (Write-SectionsSheet $idx $b.Name 'JFR の上位（CPU・ロック・I/O・VM の操作）' ('② JFR (Flight Recorder) の記録全体の集計 (perf-metrics.sh jfr-csv)。' + $(if ($filtered) { '-From / -To の期間指定は反映されません。' } else { '' }) + $jfrNote) @(6, 14, 10, 12, 10, 10, 60, 64) $secJfrTop $T2 'landscape' $false) }
            'jfrrec' { Add-TextEntry $zip $ent (Write-SectionsSheet $idx $b.Name 'JFR の記録' '② JFR の記録ファイル・JVM の情報・イベントの件数。.jfr は JDK Mission Control で開けます。' @(14, 40, 12, 19, 19, 80) $secJfrRec $T2 'landscape' $false) }
            'cpujudge' { Add-TextEntry $zip $ent (Write-SectionsSheet $idx $b.Name '④ -XX:ActiveProcessorCount の要否' '④ Fargate は CPU を上限 (クォータ) ではなく CPU シェア (取り分の比率) で配分するため、JVM は cgroup から CPU の上限を読めず、タスクの VM の CPU 数をそのまま使います (JDK 19 以降と、17.0.5・11.0.17 以降の更新版は CPU シェアを CPU 数の計算に使いません: JDK-8281181。元に戻すオプション UseContainerCpuShares も JDK 21 では削除済み)。JVM が CPU を多く見積もると、GC・JIT・Undertow のスレッドが取り分に対して多すぎて CPU を奪い合います。perf-metrics.sh はタスク定義 (ECS タスクメタデータ v4) から取り分を求め、JVM が認識した CPU 数と比べて判定しています。' @(42, 18, 12, 12, 12, 12, 70) $secCpu $T4 'landscape' $false) }
            'meta' { Add-TextEntry $zip $ent (Write-MetaSheet $idx $meta $dir $b.Hidden $metaOk $jvmInfoOk $metaRaw) }
            'legend' { Add-TextEntry $zip $ent (Write-LegendSheet $idx $Book $usedNote) }
        }
    } $repTitle $who.LogId -wbDigest $dgObj
    Write-Info ("作成しました: {0} （シート {1}、グラフ {2}、{3:N1} 秒）" -f $outPath, $Book.Count, $nChart, $sw.Elapsed.TotalSeconds)
    $script:Created.Add($outPath)
    $script:Digests.Add($dgObj)
    # 項目説明書 (別のブック) に載せる、このブックに実際に出力したシート・列・グラフ・セクション
    if (-not $NoItemGuide) {
        try {
            $gAux = @(@('②JFR上位', $secJfrTop), @('②JFR記録', $secJfrRec), @('④CPU判定', $secCpu))
            if (-not $metaHidden) { $gAux += ,@('収集情報', $metaRaw) }
            $gMetaKeys = $(if ($metaOk -or $metaHidden) { @($meta.Keys) } else { @() })
            $script:GuideMans.Add((Get-GuideManifest $Book $secSum $KP $gAux $gMetaKeys $jvmInfoOk $CE $CEN ([IO.Path]::GetFileName($outPath))))
        } catch { Write-Warning ('項目説明書に載せる項目を集められませんでした: ' + $_.Exception.Message) }
    }
}

#------------------------------------------------------------------------------
# 収集情報シート (perf_meta.csv と jvm_info.txt)
#------------------------------------------------------------------------------
$MetaLabel = @{
    'perf.version' = 'perf-metrics.sh の版'; 'perf.start_time' = '収集開始 (コンテナの時刻)'; 'perf.start_epoch' = '収集開始 (UNIX 秒)'
    'perf.utc_offset' = 'コンテナの UTC オフセット'; 'perf.output_dir' = '出力先'; 'perf.work_dir' = '作業ディレクトリ'; 'perf.collectors' = '動かした収集'
    'perf.cli_interval' = '① jboss-cli の間隔 (秒)'; 'perf.jstat_interval' = '② jstat の間隔 (秒)'; 'perf.jcmd_interval' = '② jcmd の間隔 (秒)'
    'perf.jfr_interval' = '② JFR の統計イベントの間隔 (秒)'; 'perf.top_interval' = '③ top の間隔 (秒)'; 'perf.ps_interval' = '③ ps の間隔 (秒)'; 'perf.proc_interval' = '③ /proc の間隔 (秒)'
    'perf.jfr_mode' = 'JFR の記録方法'; 'perf.jfr_note' = 'JFR の記録'; 'perf.nmt' = 'Native Memory Tracking'; 'perf.threaddump' = 'スレッドダンプ'
    'perf.top_threads' = '③ top -H の件数'; 'perf.statistics_opts' = '統計の有効化 (起動引数)'; 'perf.prepend_java_opts' = 'JVM オプション (PREPEND_JAVA_OPTS)'
    'container.hostname' = 'ホスト名'; 'container.service_name' = 'サービス名'; 'container.component_name' = 'コンポーネント名'; 'container.component_role' = 'コンポーネントの役割'
    'container.log_id' = 'LOG_ID (タスク専用ディレクトリ)'; 'container.jboss_home' = 'JBOSS_HOME'; 'container.cpus_online' = 'CPU 数 (OS)'; 'container.mem_total_kb' = 'メモリ (KB、OS)'
    'container.os' = 'OS'; 'container.command' = '起動コマンド'
    'os.top_source' = '③ top の取得方法'; 'os.ps_source' = '③ ps の取得方法'; 'os.proc_sources' = '③ cgroup の CPU 統計・PSI'
    'jvm.jcmd_command' = 'jcmd'; 'jvm.jstat_command' = 'jstat の起動方法'; 'jvm.jstat_option' = 'jstat のオプション'; 'jvm.version' = 'JVM の版'; 'jvm.pid' = 'JBoss の PID'
    'jfr.state' = 'JFR の状態'; 'cli.controller' = 'jboss-cli の接続先'; 'cli.ds_stats_enabled_at_runtime' = 'プール統計を実行時に有効化した時刻'
}
$MetaCat = [ordered]@{ perf = '収集条件'; container = 'コンテナ'; ecs = 'ECS'; os = 'OS'; jvm = 'JVM'; jfr = 'JFR'; jboss = 'JBoss'; cli = 'jboss-cli' }
# hidden = シートを非表示にする (期待されるデータが無い)。metaOk / jvmOk = perf_meta.csv・jvm_info.txt に期待されるデータがある
function Write-MetaSheet([int]$sheetIdx, $meta, [string]$dir, [bool]$hidden, [bool]$metaOk, [bool]$jvmOk, $rawSections) {
    $widths = @(14, 34, 100, 30)
    $secs = New-Object System.Collections.Generic.List[object]
    # perf_meta.csv の節は、期待されるデータがあるとき (非表示のシートでは、何が入っていたか分かるように常に) 載せる
    if ($metaOk -or $hidden) {
        $sec = New-Sec 'perf_meta.csv' '収集開始時の環境・条件と、jboss-cli・jstat・jcmd の接続先・起動方法、ECS タスクメタデータ v4 の値です。パスワードは perf-metrics.sh が ******** に置き換えています。' @('分類', '項目', '値', 'キー') @('key', 'text', 'wrap', 'muted')
        $keys = @($meta.Keys)
        foreach ($cat in @($MetaCat.Keys) + @($keys | ForEach-Object { $_.Split('.')[0] } | Select-Object -Unique)) {
            foreach ($k in $keys) {
                if ($k.Split('.')[0] -ne $cat) { continue }
                $cl = $MetaCat[$cat]; if ($null -eq $cl) { $cl = $cat }
                $lb = $MetaLabel[$k]; if ($null -eq $lb) { $lb = $k.Substring($cat.Length + 1) }
                Sec-Add $sec @($cl, $lb, ([string]$meta[$k]), $k)
            }
            $keys = @($keys | Where-Object { $_.Split('.')[0] -ne $cat })
        }
        if ($sec.Rows.Count -eq 0) { Sec-Add $sec @('－', '（perf_meta.csv が無いか、category,key,value の行がありません）', $null, $null) }
        $secs.Add($sec)
    }
    foreach ($sec in $rawSections) { $secs.Add($sec) }
    $jp = Join-Path $dir 'jvm_info.txt'
    if ($jvmOk) {
        $sec = New-Sec 'jvm_info.txt' 'JVM の起動後に jcmd で取得した版・起動引数・フラグ (VM.version・VM.command_line・VM.flags など)。' @() @('muted', 'text', 'wrap+1')
        $n = 0
        foreach ($l in [IO.File]::ReadAllLines($jp, $Utf8)) {
            $n++; if ($n -gt 2000) { break }
            if ($l.StartsWith('# ')) { Sec-Add $sec @([string]$n, (V2 $l.Substring(2) 'bold'), $null) } else { Sec-Add $sec @([string]$n, $null, $l) }
        }
        $secs.Add($sec)
    }
    $note = $(if ($hidden) { '期待されるデータ (perf_meta.csv の収集条件・環境・ECS タスクメタデータの値、jvm_info.txt) が無いため、このシートは非表示にしています (凡例のシートの一覧にも載せていません)。' } else { '' })
    return Write-SectionsSheet $sheetIdx '収集情報' '収集情報' $note $widths $secs $T0 'landscape' $false
}

#------------------------------------------------------------------------------
# 凡例シート
#------------------------------------------------------------------------------
$LegendText = @'
H|このブックの見方
P|・「サマリー」の先頭の「概要（要旨）・雑感」は、所見・詳細分析・グラフの概況の値から自動でまとめた要約です (要旨・雑感・総合評価・試験の概要・ボトルネックの推定・データの確からしさ・次の一手)。まず要旨と雑感で全体をつかみ、根拠は下の所見・詳細分析・グラフで確かめてください。ボトルネックの推定は値から見た可能性の順位で、原因を確定するものではありません。
P|・時刻は既定で、レポートを作成した PC のタイムゾーンで表示しています (-UseRecordedTime を付けるとコンテナで記録した時刻)。JMeter の結果 (JTL) と突き合わせるときは同じタイムゾーンで比べてください。-From / -To で JMeter の実行時間帯に絞れます。
P|・シート名の ① ～ ④ は収集の区分です。① jboss-cli (JBoss の統計)、② jstat・jcmd・JFR (JVM)、③ top・ps・/proc (OS から見たプロセス・スレッド・CPU の待ち)、④ CPU 数の判定 (-XX:ActiveProcessorCount)。
P|・各データシートは 4 行目が分類、5 行目が見出し、6 行目が元の CSV の列名です。6 行目にオートフィルターがあります。グラフは「グラフ」シートにまとめ、時間軸を全グラフで揃えています。
P|・「グラフ」シートの各グラフの下の「概況」は、そのグラフのデータ (最大・平均・最大になった時刻・期間の前後の変化) と、所見・詳細分析の判定から、読み取れる状況を自動で文章にしたものです。Y 軸の目盛りは値の大きさに合わせて小数の桁数を変えています (例: 0.00・0.02・0.04 … は 0.02 刻み。CPU のコアなら 0.02 コア = CPU 1 個の 2%)。
P|・「区間」は前回の取得からの増分です。値が取れなかった回 (jboss-cli が応答しなかった回など) は飛ばし、次に値が取れた回に、その前に値が取れた回からの増分を載せます。累計カウンタが減った場合 (サーバーの再起動・統計のクリア) は、その回の値をそのまま増分として扱います。「毎秒」は区間の増分 ÷ 経過秒です (値が取れなかった回をはさんだときは、その間を含めた秒数)。
P|・95% 値は、期間中の取得値を小さい順に並べたときに 95% の位置にある値です (ときどき起きる最大値に引きずられない「ほぼ最大」)。
B|
H|シートの一覧
TH|シート|内容|元のファイル
SHEETS|
USED|
B|
H|所見の判定
TH|重要度|内容|判定基準
T|■ 要対応|接続の取得失敗・Full GC・GC の 1 回の停止 1 秒以上・コードキャッシュの満杯・トランザクションのタイムアウト・ヒューリスティック・セッション / タスクの拒否・ファイル記述子 80% 以上・ActiveProcessorCount「要」|期間中に 1 回以上
T|▲ 注意|接続待ち・プールの上限到達・DB 接続待ちのスレッド・Old 領域が最大ヒープの 85% 以上 (G1 以外で最大ヒープが分からないときは OU÷OC)・GC 直後のヒープが最大ヒープの 85% 以上 (95% 値)・GC 時間率 5% 以上・セーフポイントの停止率 5% 以上・GC の停止 200 ms 以上・System.gc()・スレッドプール / IO ワーカーの上限到達・キュー・ハング・500 エラー・トランザクションの中断・CLOSE_WAIT・jboss-cli の応答なし・サーバーの状態が running 以外 (正規状態: starting / reload-required / restart-required / stopping)・CPU の steal 10% 以上 / 実行待ち・PSI 20% 以上・スロットリング・GC が CPU の 20% 以上・ActiveProcessorCount「要検討」・JBoss の JVM の再起動 (PID の変化・稼働時間の戻り)|期間中に 1 回以上 (steal・実行待ち・PSI は 95% 値)
T|● 参考|接続プール使用率 80% 以上 (待ちなし)・統計が無効・XA のロールバック・Undertow の処理時間を記録していない・Humongous / メタスペースによる GC・ロック競合・例外が毎秒 100 件以上・新しいセッションの作りすぎ・TIME_WAIT 1000 以上・ディスク I/O 待ち・ネイティブメモリの増加・取り分を超える CPU 使用・収集の負荷・収集ログの WARN・取得の抜け (収集の間隔の 2.5 倍以上)・server_state 列の正規状態以外の値・JFR の記録が CSV に未変換・ActiveProcessorCount「要確認」「判定不可」|－
T|詳細分析|CPU・ヒープ・DB 接続プールの評価を重要度で示します (不足 = ▲ 注意、余裕が少ない・上限に到達・減らせる・取り分が不明・判断できない = ● 参考、適正 = ○ 良好。JVM 全体のメモリがコンテナの上限以上 = ■ 要対応、90% 以上 = ▲ 注意)|下の「詳細分析の考え方」
B|
H|詳細分析の考え方
TH|分析|評価の基準|推奨値の求め方
T|CPU（推奨コア数）|負荷中 (JBoss の CPU が期間中の最大の 25% 以上) の 95% 値が、このコンテナの取り分の 100% 超 (または CPU の待ちがあって 80% 超) = 不足、80% 超 = 余裕が少ない、35% 未満 = 減らせる。CPU の待ち = 実行可能なスレッド > CPU 数・PSI 10% 以上・steal 5% 以上・スロットリング・VM の idle 5% 以下 (それぞれ 95% 値)|負荷中の 95% 値 ÷ 70% (CPU の待ちがあれば × 1.2) を 0.25 vCPU 単位に切り上げ (下限 0.5 vCPU)。タスクのサイズは、ほかのコンテナの cpu と合わせた Fargate のサイズ。ActiveProcessorCount = 推奨の取り分を四捨五入 (最小 1)
T|ヒープメモリ|Full GC (System.gc() 以外)・ライブデータ量が最大ヒープの 50% 以上・GC 時間率 5% 以上・GC 直後のヒープが 85% 以上 = 不足、ライブデータ量 35% 以上・GC 時間率 2% 以上 = 余裕が少ない、ライブデータ量 12% 未満・GC 時間率 1% 未満 (最大ヒープ 1 GB 以上) = 減らせる。JVM 全体のメモリ (RSS の実測、無ければ推定) ÷ コンテナのメモリ上限|ライブデータ量 (期間の後半の、GC 直後のヒープ・Old 使用量の最小値) の 3.5 倍、かつ現在の 1.5 倍 (不足) / 1.25 倍 (余裕が少ない) 以上を 256 MB 単位に切り上げ。-Xms は -Xmx と同じ値。コンテナの memory = (最大ヒープ + ヒープ以外) ÷ 0.9
T|DB 接続プール|期間の待ち・取得失敗あり = 不足、使用中が最大プールに到達 = 上限に到達、使用率 80% 以上 = 余裕が少ない、単一プールで 30% 未満 (最大プール 10 超) = 減らせる場合あり|必要な接続数 = 区間ごとの「平均使用接続数 + 平均待ちスレッド数」の最大 (リトルの法則)。不足時の設定は必要な接続数 × 1.2 と 現在の設定値 × 1.25 の大きいほうが目安です。XA を分ける場合は保管上限を合計して使用率を計算し、設定の縮小や最小プールにはサブプール別の使用状況を確認します。
B|
HIF|③top概要,③topプロセス,③topスレッド,③ps,③CPUスケジューリング,③JBossスレッド,②JVM統計（JFR）,①JVM（CLI）|CPU の値の単位
TH|表示|読み方 (シートによって 100% の意味が違います)|シート
TIF|③top概要,③topプロセス,③topスレッド,③ps|CPU%（1 コア = 100）|プロセス・スレッドの CPU 使用率。1 コアを使い切ると 100% で、2 コアを使えば 200% になります (最大は CPU 数 × 100%)。
TIF|③top概要,③CPUスケジューリング|CPU（%、全 CPU）|VM の CPU 全体を 100% とした内訳です (user・system・iowait・steal・idle などを足すと 100%)。
TIF|③CPUスケジューリング,③JBossスレッド|CPU（コア）・取り分（vCPU）|% ではなく CPU の個数です。1.00 = CPU 1 個を使い切った量 (CPU% ÷ 100)。取り分と同じ単位で比べます。
TIF|②JVM統計（JFR）|JVM の CPU（%、全 CPU）|JFR で測った JVM の CPU。この JVM が見ているマシン全体の CPU を 100% とした値です (4 CPU で 1 コアを使い切ると 25%)。CPU%（1 コア = 100）とはそのまま比べられません。
TIF|③top概要,③CPUスケジューリング,①JVM（CLI）|ロードアベレージ|実行中・実行待ちのプロセス数の平均。OS から見える CPU の数と比べます (このコンテナの取り分 (vCPU) とは比べません)。
B|
H|Container Insights（拡張）との分担
P|・CloudWatch Container Insights (拡張された可観測性) で確認できる、タスク・コンテナの CPU 使用率 / 使用量・メモリ使用量・ネットワークの送受信量・ストレージの読み書き量・再起動回数などは、このブックでは扱いません (perf-metrics.sh も取得しません)。Undertow の送受信バイト数もネットワーク転送量と重なるため取得していません。
P|・このブックは、Container Insights では見えない「JBoss の中 (接続プール・スレッド・トランザクション)」「JVM の中 (ヒープ・GC・JIT・ロック)」「プロセス・スレッドの用途別の CPU と待ち」「JVM が前提にしている CPU 数」を扱います。
PIF|③top概要|・「③top概要」の CPU の内訳・メモリは、プロセス別の値と比べるための参考です。
B|
H|注意事項
PIF|③top概要|・収集用の jboss-cli・jstat・jcmd・/proc の読み取りも同じコンテナの CPU・メモリを使います (「③top概要」の収集処理の列・サマリーの「収集の負荷」)。本番と比べる試験では、収集の有無で条件を揃えてください。
PNOT|③top概要|・収集用の jboss-cli・jstat・jcmd・/proc の読み取りも同じコンテナの CPU・メモリを使います。本番と比べる試験では、収集の有無で条件を揃えてください。
P|・-Dwildfly.datasources / undertow / transactions.statistics-enabled=true (統計の有効化) と JFR (既定の設定で 1～2% 程度) のわずかな負荷があります。PERF_NMT=summary は 5～10% 程度の負荷とメモリの増加があります。
P|・jstat・jcmd は /tmp が書き込めないと JVM を見つけられません (readonlyRootFilesystem=true のときは /tmp にボリュームが必要。コンテナごとに別のボリュームにしてください)。
PIF|②JFR上位,②JFR記録|・「②JFR上位」「②JFR記録」は JFR の記録全体の集計で、-From / -To は反映されません。詳しい分析は .jfr を JDK Mission Control で開いてください。
P|・グラフはモノトーンのため、線の種類 (実線・破線・点線・長破線・一点鎖線) で系列を区別しています。
'@
# シートの一覧の「内容」(グラフ・サマリーはブックを作るときに中身から決める)
$SheetDesc = @{
    '①DB接続プール' = 'データソース別の接続数・使用率・待ち・取得失敗・取得時間・XA'
    '①HTTP' = 'リスナー別のリクエスト数・エラー・処理時間'
    '①セッション' = 'デプロイメント別のセッション数・作成・期限切れ・拒否'
    '①スレッドプール' = 'EE・EJB のスレッドプールの実行中・キュー・拒否・ハング'
    '①IOワーカー' = 'HTTP を処理する IO ワーカーのスレッド・キュー・接続数'
    '①トランザクション' = 'コミット・中断・タイムアウト・ヒューリスティック・実行中'
    '①JVM（CLI）' = 'スレッド・クラス・ヒープ・NIO バッファ・サーバーの状態・処理中のリクエスト'
    '②ヒープ・GC（jstat）' = 'ヒープ・メタスペース・GC の回数と時間・GC の原因・セーフポイント・JIT'
    '②ヒープ（jcmd）' = 'G1 のリージョン・メタスペースの詳細'
    '②コードキャッシュ' = 'JIT でコンパイルしたコードの置き場の使用量・満杯の回数'
    '②NMT' = 'JVM のネイティブメモリ (PERF_NMT=summary のとき)'
    '②スレッド状態' = 'Java スレッドの状態 (実行可能・ブロック・待機) を用途別に数えたもの、DB 接続待ちのスレッド'
    '②GC（JFR）' = 'GC ごとの停止時間・原因・ヒープ'
    '②JVM統計（JFR）' = 'JVM の CPU・例外・スレッド・クラス・コードキャッシュ・RSS'
    '②JFR上位' = 'CPU を使ったメソッド・ロック待ち・I/O・VM の操作の上位 (JFR の記録全体)'
    '②JFR記録' = 'JFR の記録ファイル・JVM の情報・イベントの件数'
    '③top概要' = 'ロードアベレージ・CPU の内訳・プロセス別の CPU (JBoss・収集処理・その他)'
    '③topプロセス' = 'top のプロセス一覧 (取得ごと)'
    '③topスレッド' = 'JBoss の CPU 使用率が高いスレッド (top -H)'
    '③ps' = 'ps のプロセス一覧 (取得ごと)'
    '③JBossスレッド' = 'JBoss のスレッドの用途別の CPU・スレッド数・状態・非自発的な切り替え'
    '③FD・TCP' = 'JBoss のファイル記述子・TCP 接続の状態・RSS'
    '③CPUスケジューリング' = 'JBoss の CPU 使用量と取り分・実行待ち・steal・PSI・スロットリング'
    '④CPU判定' = '-XX:ActiveProcessorCount の要否と根拠'
    '収集ログ' = 'perf-metrics.sh の動作ログ (WARN・ERROR・④ の判定結果)'
    '収集情報' = '収集の条件・環境・JVM の起動引数'
}
# book = このブックのシート (Name・Kind・Desc・Src)、usedNote = 使ったファイルの一覧の文
function Write-LegendSheet([int]$sheetIdx, $book, [string]$usedNote) {
    $widths = @(34, 72, 48)
    $names = @($book | Where-Object { -not $_.Hidden } | ForEach-Object { $_.Name })
    $secs = New-Object System.Collections.Generic.List[object]
    $sec = $null; $skip = $false
    foreach ($ln in ($LegendText -split "`r?`n")) {
        if ($ln -eq '') { continue }
        $a = $ln.Split('|')
        # HIF|シート名,…|見出し = そのシートのどれかがあるときだけ、次の見出しまでを載せる
        if ($a[0] -eq 'HIF') {
            $skip = -not @($a[1].Split(',') | Where-Object { $names -contains $_ }).Count
            if ($skip) { continue }
            $a = @('H', $a[2])
        } elseif ($a[0] -eq 'H') { $skip = $false }
        if ($skip) { continue }
        # TIF|シート名,…|列 1|列 2 = そのシートのどれかがあるときだけ載せる表の行 (列 3 = そのうちブックにあるシート)
        if ($a[0] -eq 'TIF') {
            $tifIn = @($a[1].Split(',') | Where-Object { $names -contains $_ })
            if ($tifIn.Count -eq 0) { continue }
            $a = @('T', $a[2], $a[3], ($tifIn -join '・'))
        }
        # PIF|シート名,…|文 = そのシートのどれかがあるときだけ、PNOT = どれも無いときだけ載せる
        if ($a[0] -eq 'PIF' -or $a[0] -eq 'PNOT') {
            $hit = $false; foreach ($nm in $a[1].Split(',')) { if ($names -contains $nm) { $hit = $true } }
            if ($hit -ne ($a[0] -eq 'PIF')) { continue }
            $a = @('P', $a[2])
        }
        if ($a[0] -eq 'USED') { $a = @('P', $usedNote) }
        switch ($a[0]) {
            'SHEETS' {
                foreach ($b in $book) {
                    # 非表示のシート (期待されるデータが無い収集情報) は載せない
                    if ($b.Kind -eq 'legend' -or $b.Hidden) { continue }
                    Sec-Add $sec @($b.Name, $b.Desc, (@($b.Src) -join '・'))
                }
            }
            'H' { if ($null -ne $sec) { $secs.Add($sec) }; $sec = New-Sec $a[1] '' @() @('note+') }
            'TH' {
                if ($sec.Rows.Count -eq 0) { $sec.Head = @($a[1], $a[2], $a[3]); $sec.Fmt = @('bold', 'wrap', 'wrap') }
                else { $secs.Add($sec); $sec = New-Sec '' '' @($a[1], $a[2], $a[3]) @('bold', 'wrap', 'wrap') }
            }
            'T' { Sec-Add $sec @($a[1], $a[2], $a[3]) }
            'P' { if ($sec.Fmt.Count -ne 1) { $secs.Add($sec); $sec = New-Sec '' '' @() @('note+') }; Sec-Add $sec @($a[1]) }
            'B' { }
        }
    }
    if ($null -ne $sec) { $secs.Add($sec) }
    return Write-SectionsSheet $sheetIdx '凡例' '凡例・用語の説明' '' $widths $secs $T0 'landscape' $false
}

#------------------------------------------------------------------------------
# 比較サマリー (別ブック): ECS サービス内のタスク間の比較と、ECS サービス間の比較
#------------------------------------------------------------------------------
# 指標: CmpDef <ID> <分類> <指標> <単位> <書式> <向き> <グラフ> <下限> <求め方>
#   向き   1 = 値が大きいほど負荷・問題が大きい、0 = どちらとも言えない (処理量・設定など)
#   グラフ 2 = サービス間とタスク間の棒グラフ、1 = サービス間の棒グラフだけ、0 = グラフなし
#   下限   比べる値の大きいほうがこれより小さいときは差を比べない (濃淡・主な差・ばらつきに出さない)。
#          ごく小さい値どうしの倍率 (0.01 と 0.02 で 2 倍など) は意味が無いため
# 値はタスクごとに Build-Report の「比較サマリー (別ブック) に載せる値」で求める
function CmpDef([string]$id, [string]$cat, [string]$label, [string]$unit, [string]$fmt, [int]$dir, [int]$chart, [double]$floor, [string]$desc) {
    return [pscustomobject]@{ Id = $id; Cat = $cat; Label = $label; Unit = $unit; Fmt = $fmt; Dir = $dir; Chart = $chart; Floor = $floor; Desc = $desc }
}
$CmpDefs = @(
    (CmpDef 'req' '処理量' 'HTTP リクエスト数（期間の合計）' '件' 'int' 0 0 100 '①HTTP の区間のリクエスト数を、全リスナーで合計したもの。期間の長さが違うタスクは「毎秒」で比べます。'),
    (CmpDef 'rps' '処理量' 'HTTP リクエスト 毎秒（平均）' '件/秒' 'dec2' 0 2 1 '期間のリクエスト数の合計 ÷ 増分を計算できたリスナーの最初から最後の有効な request-count までの秒数。'),
    (CmpDef 'err' '処理量' 'HTTP エラー（500 / error-count）' '件' 'int' 1 0 1 '①HTTP の区間のエラー (Undertow error-count の増分。リスナーが返した HTTP 500 応答のみで、502/503/504 や LB 応答は含まない) の全リスナー合計。'),
    (CmpDef 'errp' '処理量' 'HTTP エラー率' '' 'pct' 1 0 0.001 '両方の累計値が取れた区間の HTTP エラー数の合計 ÷ 同じ区間の HTTP リクエスト数の合計。'),
    (CmpDef 'ptime' '処理量' 'HTTP 平均処理時間（Undertow）' 'ミリ秒' 'dec2' 1 1 1 '処理時間を記録した区間について、各区間の平均処理時間をリクエスト件数で重み付けした全リスナーの平均。'),
    (CmpDef 'rtest' '処理量' 'HTTP 平均応答時間（推定、リトルの法則）' 'ミリ秒' 'dec1' 1 1 1 '負荷中 (リクエスト 毎秒が最大の 10% 以上) の区間の、処理中のリクエスト (request-controller。無ければ IO ワーカーの使用中のタスクスレッド) の合計 ÷ リクエスト 毎秒の合計 × 1000。サーバーの中での平均応答時間の目安です (JMeter の応答時間にはネットワークの時間が加わります)。'),
    (CmpDef 'areq' '処理量' '処理中のリクエスト（最大）' '件' 'int' 1 0 2 '①JVM（CLI）の処理中のリクエスト (request-controller の active-requests) の最大。'),
    (CmpDef 'tps' '処理量' 'トランザクションのコミット 毎秒（平均）' '件/秒' 'dec2' 0 0 1 '①トランザクションのコミット 毎秒の平均。'),
    (CmpDef 'cpu' 'CPU' 'JBoss の CPU 使用量（平均）' 'コア' 'dec2' 1 2 0.05 '③CPUスケジューリングの JBoss の CPU 使用量 (cpu_sched.csv が無いときは ③top概要の JBoss の %CPU ÷ 100) の平均。1.00 = CPU 1 個を使い切った量。'),
    (CmpDef 'cpu95' 'CPU' 'JBoss の CPU 使用量（95% 値）' 'コア' 'dec2' 1 2 0.05 '同じ値の 95% 値。'),
    (CmpDef 'cpumax' 'CPU' 'JBoss の CPU 使用量（最大）' 'コア' 'dec2' 1 2 0.05 '同じ値の最大。'),
    (CmpDef 'share' 'CPU' 'CPU の取り分' 'vCPU' 'dec2' 0 2 0.05 'サマリーの詳細分析: CPU の取り分 (cpu_env.csv、無ければタスク定義のコンテナの cpu など)。'),
    (CmpDef 'cpushr' 'CPU' 'CPU 使用率（負荷中の 95% 値 ÷ 取り分）' '' 'pct' 1 2 0.05 '詳細分析: CPU の評価に使う値。負荷中 = JBoss の CPU 使用量が期間中の最大の 25% 以上だった取得。70〜80% が目安です。'),
    (CmpDef 'gccpu' 'CPU' 'うち GC の CPU（平均）' 'コア' 'dec2' 1 2 0.02 '③CPUスケジューリングの GC のスレッドの CPU 使用量の平均。'),
    (CmpDef 'msreq' 'CPU' '1 リクエストあたりの CPU' 'ミリ秒' 'dec2' 1 2 0.5 'HTTP の観測期間に重なる JBoss の CPU 時間 ÷ HTTP リクエスト数 (100 件以上で、CPU が全期間をカバーするとき。両端は秒数で按分)。処理の重さの目安です。'),
    (CmpDef 'psi' 'CPU' 'CPU の待ち（PSI some avg10、95% 値）' '%' 'dec1' 1 2 1 '③CPUスケジューリングの PSI (CPU を待った時間の割合) の 95% 値。10% 以上は CPU の待ちがあります。'),
    (CmpDef 'steal' 'CPU' 'CPU の steal（95% 値）' '%' 'dec1' 1 2 1 '③CPUスケジューリングの steal (ほかの VM に CPU を取られた時間) の 95% 値。'),
    (CmpDef 'reccpu' 'CPU' '推奨コア数' 'vCPU' 'dec2' 0 2 0.25 'サマリーの詳細分析: CPU の推奨コア数。'),
    (CmpDef 'xmx' 'ヒープ・GC' '最大ヒープ' 'MB' 'int' 0 0 1 'JVM の最大ヒープ (cpu_env.csv の MaxHeapSize、無ければ jboss-cli のヒープの上限・jvm_info.txt)。'),
    (CmpDef 'heap' 'ヒープ・GC' 'ヒープ使用量（平均）' 'MB' 'dec1' 1 2 16 '②ヒープ・GC（jstat）のヒープ使用量 (無ければ ①JVM（CLI）のヒープ使用量) の平均。'),
    (CmpDef 'heapmax' 'ヒープ・GC' 'ヒープ使用量（最大）' 'MB' 'dec1' 1 0 16 '同じ値の最大。'),
    (CmpDef 'oldp' 'ヒープ・GC' 'Old 使用量 ÷ 最大ヒープ（最大）' '' 'pct' 1 1 0.05 '②ヒープ・GC（jstat）の Old ÷ 最大ヒープの最大。85% 以上は注意です。'),
    (CmpDef 'live' 'ヒープ・GC' 'ライブデータ量' 'MB' 'dec1' 1 1 16 'サマリーの詳細分析: ヒープのライブデータ量 (期間の後半の、GC 直後のヒープ・Old 使用量の最小値)。'),
    (CmpDef 'gcr' 'ヒープ・GC' 'GC 時間率' '' 'pct' 1 2 0.005 '期間の GC の時間の合計 ÷ 経過時間 (jstat)。5% 以上は注意です。'),
    (CmpDef 'ygcm' 'ヒープ・GC' 'Young GC の回数（毎分）' '回/分' 'dec1' 1 0 1 '期間の Young GC の回数 ÷ 経過時間 (分)。'),
    (CmpDef 'ygca' 'ヒープ・GC' 'Young GC の平均停止' 'ミリ秒' 'dec1' 1 1 1 '期間の Young GC の時間の合計 ÷ 回数。'),
    (CmpDef 'alloc' 'ヒープ・GC' 'オブジェクトの割り当て速度' 'MB/秒' 'dec1' 1 1 1 'JFR の GC ごとのヒープの「GC 前 − 直前の GC 後」の合計 ÷ 時間 (jfr_gc.csv があるとき。アプリと並行して動いている間に次の GC が始まった GC (G1 の並行マーキングなど) は除く)。多いほど Young GC と GC の CPU が増えます。'),
    (CmpDef 'fgc' 'ヒープ・GC' 'Full GC の回数' '回' 'int' 1 0 1 '期間の Full GC の回数 (1 回以上は要対応)。'),
    (CmpDef 'gcmax' 'ヒープ・GC' 'GC の最長停止（JFR）' 'ミリ秒' 'dec1' 1 0 10 '②GC（JFR）の 1 回ごとの停止時間の最大。'),
    (CmpDef 'meta' 'ヒープ・GC' 'メタスペース使用量（最大）' 'MB' 'dec1' 0 0 16 '②ヒープ・GC（jstat）のメタスペース使用量の最大。'),
    (CmpDef 'recxmx' 'ヒープ・GC' '推奨最大ヒープ' 'MB' 'int' 0 0 1 'サマリーの詳細分析: ヒープの推奨設定の -Xmx。'),
    (CmpDef 'dbin' 'DB 接続プール' '使用中の接続数（平均、全データソースの合計）' '接続' 'dec1' 1 0 0.5 '①DB接続プールの使用中を、同じ時刻の全データソースで合計した値の平均。'),
    (CmpDef 'dbinmax' 'DB 接続プール' '使用中の接続数（最大、全データソースの合計）' '接続' 'int' 1 1 1 '同じ合計の最大。'),
    (CmpDef 'dbus' 'DB 接続プール' '使用率（最大）' '' 'pct' 1 2 0.05 '①DB接続プールの使用率 (使用中 ÷ 計測時点の最大プール。分割した XA はサブプール合計上限) の全データソース・全計測時点の最大。'),
    (CmpDef 'dbwait' 'DB 接続プール' '期間の空き接続待ち' '件' 'int' 1 0 1 '計測期間中に接続取得を待ったリクエストの件数 (区間の Δ WaitCount を全データソースで合計)。'),
    (CmpDef 'dbfail' 'DB 接続プール' '接続の取得失敗' '件' 'int' 1 0 1 '期間の取得失敗 (BlockingFailureCount の増分) の、全データソースの合計 (1 件以上は要対応)。'),
    (CmpDef 'dbbw' 'DB 接続プール' '平均待ちスレッド数（最大）' 'スレッド' 'dec2' 1 0 0.1 '①DB接続プールの平均待ちスレッド数の、全データソース・全区間の最大。'),
    (CmpDef 'iob' 'スレッド・接続' 'HTTP の処理スレッド 使用中（平均）' 'スレッド' 'dec1' 1 0 1 '①IOワーカーの使用中のタスクスレッドを、同じ時刻の全ワーカーで合計した値の平均。'),
    (CmpDef 'iobmax' 'スレッド・接続' 'HTTP の処理スレッド 使用中（最大）' 'スレッド' 'int' 1 1 1 '同じ合計の最大。'),
    (CmpDef 'thr' 'スレッド・接続' 'ライブスレッド数（最大）' 'スレッド' 'int' 0 0 10 '①JVM（CLI）のライブスレッド (無ければ ②ヒープ・GC（jstat）のライブスレッド) の最大。'),
    (CmpDef 'blk' 'スレッド・接続' 'ブロック中のスレッド（最大）' 'スレッド' 'int' 1 0 1 '②スレッド状態のブロック中 (synchronized の取得待ち) のスレッドの最大。'),
    (CmpDef 'dbw' 'スレッド・接続' 'DB 接続待ちのスレッド（最大）' 'スレッド' 'int' 1 0 1 '②スレッド状態の DB 接続待ちのスレッドの最大。'),
    (CmpDef 'ses' 'スレッド・接続' 'アクティブセッション（最大、全デプロイメントの合計）' '個' 'int' 0 0 10 '①セッションのアクティブを、同じ時刻の全デプロイメントで合計した値の最大。'),
    (CmpDef 'fd' 'スレッド・接続' 'ファイル記述子（最大）' '個' 'int' 1 0 10 '③FD・TCP のファイル記述子の最大。'),
    (CmpDef 'tcpin' 'スレッド・接続' 'TCP 確立 受信側（最大）' '本' 'int' 0 0 5 '③FD・TCP の TCP 確立 (受信側 = JMeter などから JBoss への接続) の最大。'),
    (CmpDef 'cw' 'スレッド・接続' 'CLOSE_WAIT（最大）' '本' 'int' 1 0 1 '③FD・TCP の CLOSE_WAIT の最大。'),
    (CmpDef 'f3' '所見' '■ 要対応の件数' '件' 'int' 1 1 1 'タスクのブックのサマリーの所見のうち、■ 要対応 の件数。'),
    (CmpDef 'f2' '所見' '▲ 注意の件数' '件' 'int' 1 1 1 '同じく ▲ 注意 の件数。'),
    (CmpDef 'f1' '所見' '● 参考の件数' '件' 'int' 0 0 1 '同じく ● 参考 の件数。')
)
$SummaryFolder = '01_全体サマリーレポート'
$TaskFolders = @{
    'intra-api' = '02_イントラAPIコンテナ'
    'sf-api'    = '03_salesforceAPIコンテナ'
    'inter-api' = '04_インターネットAPIコンテナ'
    'intra-web' = '05_イントラWEBコンテナ'
}
$SvcOrder = @('intra-web', 'intra-api', 'inter-api', 'sf-api')
function Svc-Rank([string]$s) { $i = [Array]::IndexOf($SvcOrder, $s); if ($i -lt 0) { return 99 }; return $i }
function Svc-Name([string]$s) { if ($s -eq '') { return 'サービス不明' }; return $s }
function Comp-Short([string]$c) { if ($c -eq 'front') { return 'フロント' }; if ($c -eq 'back') { return 'バック' }; if ($c -eq '') { return 'コンテナ不明' }; return $c }
function Unit-Text($df) { if ($df.Unit -ne '') { return $df.Unit }; if ($df.Fmt -eq 'pct') { return '%' }; return '－' }
# 平均・中央値の書式 (件数などの整数の指標も、平均・中央値は小数になるため小数 1 桁)
function Stat-Fmt([string]$f) { if ($f -eq 'int') { return 'dec1' }; return $f }
# 値の文 (概況・読み取れること)
function CmpTxt($v, [string]$fmt) {
    if ($null -eq $v) { return '－' }
    $x = [double]$v
    if ($fmt -eq 'pct') { return ($x * 100).ToString('#,0.0', $Inv) + '%' }
    if ($fmt -eq 'int' -and [Math]::Abs($x - [Math]::Round($x)) -lt 0.000001) { return $x.ToString('#,0', $Inv) }
    if ($fmt -eq 'int' -or $fmt -eq 'dec1') { return $x.ToString('#,0.0', $Inv) }
    return $x.ToString('#,0.00', $Inv)
}
function F2([double]$x) { return $x.ToString('0.00', $Inv) }
function Dts([double]$serial) { return [DateTime]::FromOADate($serial).ToString('MM/dd HH:mm', $Inv) }
function Period-Text($a, $b) {
    if ($null -eq $a -or $null -eq $b) { return '' }
    $da = [DateTime]::FromOADate([double]$a); $db = [DateTime]::FromOADate([double]$b)
    $tail = $(if ($da.Date -eq $db.Date) { $db.ToString('HH:mm', $Inv) } elseif ($da.Year -eq $db.Year) { $db.ToString('MM/dd HH:mm', $Inv) } else { $db.ToString('yyyy/MM/dd HH:mm', $Inv) })
    return $da.ToString('yyyy/MM/dd HH:mm', $Inv) + ' ～ ' + $tail
}
# タスクの値 (List[double]) の統計: 個数・平均・中央値・最小・最大・変動係数 (標準偏差 ÷ 平均、2 個以上)
function Cmp-Stat($vals) {
    $n = $vals.Count; if ($n -eq 0) { return $null }
    $arr = $vals.ToArray(); [Array]::Sort($arr)
    $sum = 0.0; foreach ($v in $arr) { $sum += $v }; $avg = $sum / $n
    $h = [int][Math]::Floor($n / 2)
    $med = $(if ($n % 2 -eq 1) { $arr[$h] } else { ($arr[$h - 1] + $arr[$h]) / 2 })
    $cv = $null
    if ($n -ge 2 -and $avg -gt 0) { $ss = 0.0; foreach ($v in $arr) { $ss += ($v - $avg) * ($v - $avg) }; $cv = [Math]::Sqrt($ss / ($n - 1)) / $avg }
    return [pscustomobject]@{ N = $n; Avg = $avg; Med = $med; Min = $arr[0]; Max = $arr[$n - 1]; Cv = $cv }
}
# タスクの略称 (LOG_ID の先頭 8 文字。重なるときは末尾 8 文字、それでも重なるときは全体)
function Short-Ids([string[]]$ids) {
    $u = @($ids | Select-Object -Unique)
    foreach ($mode in @('head', 'tail')) {
        $map = @{}; $seen = @{}; $ok = $true
        foreach ($id in $u) {
            $s = $id
            if ($id.Length -gt 8) { $s = $(if ($mode -eq 'head') { $id.Substring(0, 8) } else { $id.Substring($id.Length - 8) }) }
            if ($seen.ContainsKey($s)) { $ok = $false; break }
            $seen[$s] = 1; $map[$id] = $s
        }
        if ($ok) { return $map }
    }
    $map = @{}; foreach ($id in $u) { $map[$id] = $id }
    return $map
}
# シート名 (使えない文字を _ に、31 文字まで、重なるときは _2・_3 …)
function Sheet-Name([string]$s, [hashtable]$used) {
    $s = [regex]::Replace($s, '[\[\]:*?/\\]', '_'); if ($s.Length -gt 31) { $s = $s.Substring(0, 31) }
    $base = $s; $k = 2
    while ($used.ContainsKey($s)) { $suf = '_' + $k; $s = $(if ($base.Length + $suf.Length -gt 31) { $base.Substring(0, 31 - $suf.Length) } else { $base }) + $suf; $k++ }
    $used[$s] = 1
    return $s
}
# 集計の単位は個別レポート。同じ ECS タスクの front と back にも別々の資源・所見がある。
function Get-ComparisonOverview($tasks, [string]$scope) {
    $high = 0; $warnOnly = 0; $clear = 0; $unknown = 0
    $candidates = @{}; $withCandidateField = 0
    foreach ($task in $tasks) {
        if ($task.V['f3'] -gt 0) { $high++ }
        elseif (-not $task.V.ContainsKey('f3') -or -not $task.V.ContainsKey('f2')) { $unknown++ }
        elseif ($task.V['f2'] -gt 0) { $warnOnly++ }
        else { $clear++ }
        if ($task.Tx.ContainsKey('bneck')) {
            $withCandidateField++
            $name = [string]$task.Tx['bneck']
            if ($name) { $candidates[$name] = 1 + [int]$candidates[$name] }
        }
    }
    $key = $scope + 'の個別レポート ' + $tasks.Count + ' 件を対象にしました。要対応あり ' + $high + ' 件、注意のみ ' + $warnOnly + ' 件、どちらもないものが ' + $clear + ' 件です。'
    if ($unknown) { $key += '所見件数が不明なレポートは ' + $unknown + ' 件です。' }

    if ($candidates.Count -gt 0) {
        $highest = ($candidates.Values | Measure-Object -Maximum).Maximum
        $names = @($candidates.Keys | Where-Object { $candidates[$_] -eq $highest } | Sort-Object)
        if ($tasks.Count -eq 1) { $impression = 'このレポートで最初に確認したいのは「' + $names[0] + '」です。' }
        else { $impression = '最初に確認したい候補として最も多く挙がったのは「' + ($names -join '」「') + '」です（' + $(if ($names.Count -gt 1) { '各 ' }) + $highest + ' 件）。' }
        $impression += '負荷が高かった時間帯と、JMeter で応答が遅れた時間帯を照合してください。'
    } elseif ($withCandidateField -gt 0) {
        $impression = '推定結果のある ' + $withCandidateField + ' 件では、可能性が中以上のボトルネック候補は挙がっていません。'
    } else { $impression = '対象レポートにボトルネックの推定結果が保存されていません。所見と指標から確認してください。' }
    if ($withCandidateField -gt 0 -and $withCandidateField -lt $tasks.Count) {
        $impression += '推定結果を持たない ' + ($tasks.Count - $withCandidateField) + ' 件は、候補の集計から除いています。'
    }

    # 件数の行とは別に、該当があった項目だけを文章にする。List.Add の戻り値を集計に混ぜない。
    $extra = New-Object System.Collections.Generic.List[string]
    $coverage = New-Object System.Collections.Generic.List[string]
    foreach ($metric in @(
            @('cpushr', 'CPU の取り分超過', 'CPU の使用量が設定上の取り分を超えたレポートは {0} 件中 {1} 件です。同じタスクのほかのコンテナと合わせて、cpu の割り当てを確認してください。'),
            @('gcr', 'GC 時間率 5% 以上', 'GC が処理時間の 5% 以上を使ったレポートは {0} 件中 {1} 件です。ヒープを広げる余地を先に確認してください。'),
            @('dbwait', 'DB 接続待ちあり', 'DB 接続の待ちが出たレポートは {0} 件中 {1} 件です。プールの上限と、接続を保持している処理を先に確認してください。'),
            @('err', 'HTTP 500 エラーあり', 'HTTP 500 エラー (Undertow error-count) が出たレポートは {0} 件中 {1} 件です (502/503/504 や LB 応答は含みません)。server.log と JMeter・LB のログを確認してください。'))) {
        $id = $metric[0]; $measured = 0; $hits = 0
        foreach ($task in $tasks) {
            if (-not $task.V.ContainsKey($id)) { continue }
            $measured++
            $value = [double]$task.V[$id]
            if (($id -eq 'cpushr' -and $value -gt 1) -or ($id -eq 'gcr' -and $value -ge 0.05) -or ($id -eq 'dbwait' -and $value -gt 0) -or ($id -eq 'err' -and $value -gt 0)) { $hits++ }
        }
        if ($measured -gt 0 -and $hits -gt 0) { [void]$extra.Add(($metric[2] -f $measured, $hits)) }
        [void]$coverage.Add($metric[1] + ' ' + $(if ($measured -gt 0) { "$hits/$measured 件" } else { '集計不可' }))
    }
    $pt = NewList
    foreach ($task in $tasks) { if ($task.V.ContainsKey('ptime')) { $pt.Add([double]$task.V['ptime']) } }
    $pst = Cmp-Stat $pt
    if ($null -ne $pst -and $pst.N -ge 2 -and $pst.Min -gt 0 -and ($pst.Max / $pst.Min) -ge 1.5) {
        [void]$extra.Add('平均処理時間は ' + (N1 $pst.Min) + '～' + (N1 $pst.Max) + ' ms で、レポートによって差があります。時間が長いほうから確認してください。')
    }
    if ($extra.Count -eq 0 -and @($coverage | Where-Object { $_ -notlike '*集計不可' }).Count -eq 0) {
        [void]$extra.Add('CPU の取り分超過、GC 時間率、DB 接続待ち、HTTP のエラーは、この対象では計測できていません。下の表にある指標だけを比べてください。')
    }
    if ($extra.Count -gt 0) { $impression += "`n" + ($extra.ToArray() -join "`n") }
    return [pscustomobject]@{ Key = $key; Impression = $impression; Coverage = ($coverage.ToArray() -join '、') + '。' }
}

# 3 行の見出し (4 行目 = 分類、5 行目 = 見出し、6 行目 = 補足) と、行ごとに書式を変えられる表 (比較サマリーの比較のシート)。
#  g: Name・Title・Note・Tab・Widths・Bands (@(文字, 列数) の並び)・Heads・Subs・Freeze (左に固定する列数)・
#     Rows (@{ V = 値の配列; F = 書式の配列 (セクションの書式: key・wrap・int・dec1・dec2・pct・dts など) })・CF (@(範囲, 式, dxf) の並び)
function Write-GridSheet([int]$sheetIdx, $g) {
    $nc = $g.Widths.Count; $nr = $g.Rows.Count
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append((Ws-Begin $g.Tab $true $(if ($nr -gt 0) { $g.Freeze } else { 0 }) $(if ($nr -gt 0) { 6 } else { 0 }) $false 90))
    [void]$sb.Append('<cols>')
    for ($c = 1; $c -le $nc; $c++) { [void]$sb.Append('<col min="' + $c + '" max="' + $c + '" width="' + ([double]$g.Widths[$c - 1]).ToString($Inv) + '" customWidth="1"/>') }
    [void]$sb.Append('</cols><sheetData>')
    [void]$sb.Append((Row 1 (StrC 'A1' $g.Title $S_TITLE) 24))
    $merges = New-Object System.Collections.Generic.List[string]
    $total = 0.0; foreach ($x in $g.Widths) { $total += $x }
    # 冒頭の 2 行を使い、グラフ・印刷タイトル・条件付き書式が参照する表の行番号を保つ。
    $intro = '概要（要旨）・雑感' + "`n要旨　" + $g.Overview.Key + "`n雑感　" + $g.Overview.Impression + "`n指標別の該当数　" + $g.Overview.Coverage
    $introWidth = 0.0; $lastCol = 0
    while ($lastCol -lt $nc -and $introWidth -lt 100) { $introWidth += $g.Widths[$lastCol]; $lastCol++ }
    [void]$sb.Append((Row 2 (StrC 'A2' $intro $S_WRAP) (WrapHt $intro ($introWidth * 0.94))))
    if ($lastCol -gt 1) { $merges.Add('A2:' + $COLN[$lastCol] + '2') }
    $cells = StrC 'A3' $g.Note $S_NOTEW
    [void]$sb.Append((Row 3 $cells ([Math]::Max(15, (WrapHt $g.Note ([Math]::Min($total, 160) * 0.98))))))
    if ($nc -gt 1) { $merges.Add('A3:' + $COLN[$nc] + '3') }
    # 4 行目: 分類 (Bands の列数ずつ結合)
    $cells = ''; $c = 1
    foreach ($bd in $g.Bands) {
        $span = [int]$bd[1]; if ($span -le 0) { continue }
        $cells += StrC ($COLN[$c] + '4') ([string]$bd[0]) $S_BAND
        for ($j = $c + 1; $j -lt $c + $span; $j++) { $cells += EmptyC ($COLN[$j] + '4') $S_BAND }
        if ($span -gt 1) { $merges.Add($COLN[$c] + '4:' + $COLN[$c + $span - 1] + '4') }
        $c += $span
    }
    [void]$sb.Append((Row 4 $cells 18))
    # 5 行目: 見出し (折り返しの行数から高さを決める)、6 行目: 補足
    $cells = ''; $hh = 32
    for ($c = 1; $c -le $nc; $c++) {
        $cells += StrC ($COLN[$c] + '5') ([string]$g.Heads[$c - 1]) $S_HDR
        $h = WrapHt ([string]$g.Heads[$c - 1]) ($g.Widths[$c - 1] * 0.85); if ($h -gt $hh) { $hh = $h }
    }
    [void]$sb.Append((Row 5 $cells $hh))
    $cells = ''; $kh = 13.5
    for ($c = 1; $c -le $nc; $c++) {
        $subTxt = [string]$g.Subs[$c - 1]
        $cells += StrC ($COLN[$c] + '6') $subTxt $S_COLKEY
        $h6 = ColKeyHt $subTxt ([double]$g.Widths[$c - 1]); if ($h6 -gt $kh) { $kh = $h6 }
    }
    [void]$sb.Append((Row 6 $cells $kh))
    $r = $DATA_ROW
    foreach ($row in $g.Rows) {
        $cells = ''; $ht = 0
        for ($c = 1; $c -le $nc; $c++) {
            $v = $null; if ($c - 1 -lt $row.V.Count) { $v = $row.V[$c - 1] }
            $fm = [string]$row.F[$c - 1]; $st = $SEC_STYLE[$fm]; if ($null -eq $st) { $st = $S_TEXT }
            $ref = $COLN[$c] + $r
            if ($null -eq $v) { $cells += EmptyC $ref $st }
            elseif ($v -is [string]) {
                $cells += StrC $ref $v $st
                if ($fm -eq 'wrap' -or $fm -eq 'bold') { $h = WrapHt $v $g.Widths[$c - 1]; if ($h -gt $ht) { $ht = $h } }
            } else { $cells += NumC $ref $v $st }
        }
        [void]$sb.Append((Row $r $cells $ht)); $r++
    }
    if ($nr -eq 0) { [void]$sb.Append((Row $DATA_ROW (StrC ('A' + $DATA_ROW) '（比べられる値がありません）' $S_NOTE) 0)) }
    [void]$sb.Append('</sheetData>')
    $extra = Merges $merges
    # 条件付き書式 (同じ範囲の規則は 1 つの conditionalFormatting にまとめる。先に足した規則が優先)
    $byRng = [ordered]@{}
    foreach ($cf in $g.CF) { if (-not $byRng.Contains($cf[0])) { $byRng[$cf[0]] = New-Object System.Collections.Generic.List[object] }; $byRng[$cf[0]].Add($cf) }
    $prio = 1
    foreach ($rng in $byRng.Keys) {
        $extra += '<conditionalFormatting sqref="' + $rng + '">'
        foreach ($cf in $byRng[$rng]) { $extra += '<cfRule type="expression" dxfId="' + $cf[2] + '" priority="' + $prio + '"><formula>' + (X $cf[1]) + '</formula></cfRule>'; $prio++ }
        $extra += '</conditionalFormatting>'
    }
    Add-DefName $sheetIdx '_xlnm.Print_Titles' ((Quote-Sheet $g.Name) + '!$4:$6')
    [void]$sb.Append((Ws-End 'landscape' $true $false $g.Title $extra))
    return $sb.ToString()
}
function New-Grid([string]$name, [string]$title, [string]$note, [string]$tab, $overview) {
    return [pscustomobject]@{ Name = $name; Title = $title; Note = $note; Tab = $tab; Freeze = 3; Overview = $overview
        Widths = (New-Object System.Collections.Generic.List[double]); Bands = (New-Object System.Collections.Generic.List[object])
        Heads = (New-Object System.Collections.Generic.List[string]); Subs = (New-Object System.Collections.Generic.List[string])
        Rows = (New-Object System.Collections.Generic.List[object]); CF = (New-Object System.Collections.Generic.List[object]) }
}
# 列のまとまり (分類・見出し・補足・幅) を足す
function Grid-Cols($g, [string]$band, [string[]]$heads, [string[]]$subs, [double[]]$widths) {
    $g.Bands.Add(@($band, $heads.Count))
    for ($i = 0; $i -lt $heads.Count; $i++) { $g.Heads.Add($heads[$i]); $g.Subs.Add($(if ($i -lt $subs.Count) { $subs[$i] } else { '' })); $g.Widths.Add($widths[[Math]::Min($i, $widths.Count - 1)]) }
}
# 比較の濃淡の式 (top = 範囲の左上のセル、base = 比べる相手のセル。$base が無いときは相対値 (1.00 = 同じ) の範囲)。
# 相対値は表示 (小数 2 桁) と同じ値で比べる (1.1999 が 1.20 と表示されて濃淡が付かない、を避ける)
function Dev-Rule([string]$top, [string]$base, [double]$dev) {
    if ($base -eq '') { return 'AND(ISNUMBER(' + $top + '),OR(ROUND(' + $top + ',2)>=' + (1 + $dev).ToString('R', $Inv) + ',ROUND(' + $top + ',2)<=' + ([Math]::Round(1 / (1 + $dev), 2)).ToString('R', $Inv) + '))' }
    return 'AND(ISNUMBER(' + $top + '),ISNUMBER(' + $base + '),OR(AND(' + $base + '=0,' + $top + '<>0),AND(' + $base + '<>0,ROUND(ABS(' + $top + '/' + $base + '-1),4)>=' + $dev.ToString('R', $Inv) + ')))'
}
# (名前, 値) の並び (List) から、値の最も大きい・小さい名前 (同じ値が複数あれば「・」でつなぐ。4 個目からは「ほか N 個」)
function Hi-Lo($pairs) {
    $mx = $null; $mn = $null
    foreach ($p in $pairs) { $v = [double]$p[1]; if ($null -eq $mx -or $v -gt $mx) { $mx = $v }; if ($null -eq $mn -or $v -lt $mn) { $mn = $v } }
    if ($null -eq $mx) { return $null }
    $eps = 0.000001 * [Math]::Max(1.0, [Math]::Abs($mx))
    $hn = New-Object System.Collections.Generic.List[string]; $ln = New-Object System.Collections.Generic.List[string]
    foreach ($p in $pairs) { $v = [double]$p[1]; if ([Math]::Abs($v - $mx) -le $eps) { $hn.Add([string]$p[0]) }; if ([Math]::Abs($v - $mn) -le $eps) { $ln.Add([string]$p[0]) } }
    $j = { param($l) $s = (@($l | Select-Object -First 3) -join '・'); if ($l.Count -gt 3) { $s += ' ほか ' + ($l.Count - 3) + ' 個' }; return $s }
    return [pscustomobject]@{ Hi = (& $j $hn); Lo = (& $j $ln); Max = $mx; Min = $mn; Same = ([Math]::Abs($mx - $mn) -le $eps) }
}
# 比較サマリーのファイル名: perf_summary_<コンテナ (1 種類のとき)>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx
# prefix = perf_summary (比較サマリー) / perf_item_guide (項目説明書)
function Get-CmpFileName($digests, [string]$prefix = 'perf_summary') {
    $comps = @($digests | ForEach-Object { $_.Who.CompLabel } | Select-Object -Unique)
    $earliest = $null
    $latest = $null
    $hasEnd = $false
    foreach ($d in $digests) {
        $s = $d.Who.Start
        $e = $(if ($d.Who.PSObject.Properties['End']) { $d.Who.End } else { $null })
        if ($null -ne $s -and ($null -eq $earliest -or $s -lt $earliest)) { $earliest = $s }
        if ($null -ne $e) {
            $hasEnd = $true
            if ($null -eq $latest -or $e -gt $latest) { $latest = $e }
        } elseif ($null -ne $s -and ($null -eq $latest -or $s -gt $latest)) {
            $latest = $s
        }
    }
    $stamp = ''
    if ($null -ne $earliest -and $null -ne $latest -and $hasEnd) {
        $stamp = $earliest.ToString('yyyyMMdd_HHmmss', $Inv) + '-' + $latest.ToString('yyyyMMdd_HHmmss', $Inv)
    } elseif ($null -ne $latest) {
        $stamp = $latest.ToString('yyyyMMdd_HHmmss', $Inv)
    } elseif ($null -ne $earliest) {
        $stamp = $earliest.ToString('yyyyMMdd_HHmmss', $Inv)
    } else {
        $stamp = (Get-Date).ToString('yyyyMMdd_HHmmss', $Inv)
    }
    $parts = @($prefix)
    if ($comps.Count -eq 1 -and $comps[0] -ne '') { $parts += $comps[0] }
    $parts += $stamp
    $bad = '[' + [regex]::Escape(-join [IO.Path]::GetInvalidFileNameChars()) + ']'
    return [regex]::Replace(($parts -join '_'), $bad, '_') + '.xlsx'
}

# ---- ECS サービス単位 横断評価 (JVM ヒープ・DB 接続プール・CPU) ----
function Cmp-RangeTxt($vals, [string]$kind, [string]$unit = '') {
    $st = Cmp-Stat $vals
    if ($null -eq $st) { return '－' }
    $fmt = {
        param($x)
        switch ($kind) {
            'n0' { return (N0 $x) }
            'n1' { return (N1 $x) }
            'n2' { return (N2 $x) }
            'p0' { return (P0 $x) }
            'p1' { return (P1 $x) }
            default { return (N2 $x) }
        }
    }
    $u = $(if ($unit -ne '') { ' ' + $unit } else { '' })
    $sMin = (& $fmt $st.Min); $sMax = (& $fmt $st.Max)
    if ($st.N -eq 1 -or $sMin -eq $sMax) { return $sMax + $u }
    $rTxt = $sMin + '～' + $sMax + $u
    if ($st.N -ge 3) { $rTxt += ' (中央値 ' + (& $fmt $st.Med) + $u + ')' }
    return $rTxt
}
function Cmp-TaskJoin([string[]]$shorts, [int]$limit = 3) {
    $u = @($shorts | Select-Object -Unique)
    if ($u.Count -eq 0) { return '' }
    $head = (@($u | Select-Object -First $limit) -join '・')
    if ($u.Count -gt $limit) { return $head + ' ほか ' + ($u.Count - $limit) + ' タスク' }
    return $head
}
function Cmp-SevBadge([int]$lv, [string]$tag = '') {
    $head = switch ($lv) { 3 { '■ 要対応' } 2 { '▲ 注意' } 1 { '● 参考' } default { '○ 適正' } }
    $st = switch ($lv) { 3 { 'sevh' } 2 { 'sevm' } default { 'sevl' } }
    $txt = $(if ($tag -ne '') { $head + "`n（" + $tag + '）' } else { $head })
    return @{ V = $txt; F = $st; Level = $lv }
}
function Cmp-FmtUniqNums($vals, [string]$kind, [string]$unit = '') {
    $u = @($vals | Sort-Object -Unique)
    $parts = @(foreach ($x in $u) {
        switch ($kind) {
            'n0' { (N0 $x) }
            'n1' { (N1 $x) }
            'n2' { (N2 $x) }
            default { (N0 $x) }
        }
    })
    return ($parts -join ' / ') + $(if ($unit -ne '') { ' ' + $unit } else { '' })
}
function Get-SvcOutliers($compGroups, [string[]]$metricIds, [hashtable]$defById, [double]$fmin) {
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($cg in $compGroups) {
        if ($cg.Tasks.Count -lt 2) { continue }
        foreach ($mid in $metricIds) {
            if (-not $defById.ContainsKey($mid)) { continue }
            $df = $defById[$mid]; $x = $cg.St[$mid]
            if ($null -eq $x -or $x.N -lt 2) { continue }
            foreach ($t in $cg.Tasks) {
                if (-not $t.V.ContainsKey($mid)) { continue }
                $v = [double]$t.V[$mid]
                if ([Math]::Max($v, $x.Med) -lt $df.Floor) { continue }
                $dv = $(if ($x.Med -eq 0) { $(if ($v -ne 0) { [double]::PositiveInfinity } else { 0.0 }) } else { [Math]::Round([Math]::Abs($v / $x.Med - 1), 4) })
                if ($dv -lt $fmin) { continue }
                $ratioTxt = $(if ($x.Med -ne 0) { '中央値の ' + (F2 ($v / $x.Med)) + ' 倍' } else { '中央値 0 に対し ' + (CmpTxt $v $df.Fmt) })
                $out.Add([pscustomobject]@{ CompShort = $cg.CompShort; Metric = $df.Label; Short = $t.Short; RatioTxt = $ratioTxt; Dv = $dv; ValTxt = (CmpTxt $v $df.Fmt); MedTxt = (CmpTxt $x.Med $df.Fmt) })
            }
        }
    }
    return , @($out | Sort-Object -Property @{ Expression = { $_.Dv }; Descending = $true })
}

function Cmp-AddTag($tagList, [int]$tl, [string]$t) {
    foreach ($x in $tagList) { if ($x.T -eq $t) { if ($tl -gt $x.Lv) { $x.Lv = $tl }; return } }
    $tagList.Add([pscustomobject]@{ Lv = $tl; T = $t; Seq = $tagList.Count })
}
function Cmp-TagText($tagList, [int]$lv) {
    if ($lv -eq 0 -or $tagList.Count -eq 0) { return '' }
    $top = @($tagList | Where-Object { $_.Lv -ge $lv } | Sort-Object -Property @{ Expression = { $_.Lv }; Descending = $true }, @{ Expression = { $_.Seq } })
    if ($top.Count -eq 0) { $top = @($tagList | Sort-Object -Property @{ Expression = { $_.Lv }; Descending = $true }, @{ Expression = { $_.Seq } }) }
    if ($top.Count -le 2) { return (@($top | ForEach-Object { $_.T }) -join '・') }
    return $top[0].T + '・ほか'
}

function Eval-SvcHeap($sg, [hashtable]$defById, [double]$fmin) {
    $resLines = New-Object System.Collections.Generic.List[string]
    $probH = New-Object System.Collections.Generic.List[string]
    $probM = New-Object System.Collections.Generic.List[string]
    $probL = New-Object System.Collections.Generic.List[string]
    $imps = New-Object System.Collections.Generic.List[string]
    $lv = 0; $tags = New-Object System.Collections.Generic.List[object]
    $anyValid = $false; $anyLeak = $false; $anySysGc = $false; $anyXmsLow = $false; $anyErg = $false; $anyMeta = $false; $anyMismatch = $false
    $compRecMemSum = 0.0; $compRecMemCnt = 0

    foreach ($cg in $sg.CompGroups) {
        $nT = $cg.Tasks.Count; $cLbl = $cg.CompShort
        $xmxL = NewList; $huL = NewList; $liveL = NewList; $liveUpL = NewList; $gcrL = NewList; $footL = NewList; $footRL = NewList; $memLimL = NewList; $xmxRecL = NewList; $memRecL = NewList
        $fullOtherSum = 0.0; $fullSysSum = 0.0; $fullOtherTasks = @(); $fullSysTasks = @()
        $oomTasks = @(); $memTightTasks = @(); $shortTasks = @(); $tightTasks = @(); $reduceTasks = @()
        $leakTasks = @(); $leakMax = 0.0; $pause1sTasks = @(); $pause200Tasks = @(); $pauseMax = 0.0
        $oldHiTasks = @(); $gcr5Tasks = @(); $gcr2Tasks = @(); $metaTasks = @(); $xmsLowTasks = @(); $ergTasks = @(); $noDataTasks = @()
        $xmxUniq = @()
        foreach ($t in $cg.Tasks) {
            $h = $(if ($null -ne $t.D.Ana) { $t.D.Ana.Heap } else { $null })
            if ($null -eq $h -or $null -eq $h.Xmx -or -not $h.HasGc) { $noDataTasks += $t.Short; continue }
            $anyValid = $true
            $xmxL.Add([double]$h.Xmx); $xmxUniq += [Math]::Round([double]$h.Xmx, 0)
            if ($null -ne $h.HuMax) { $huL.Add([double]$h.HuMax) }
            if ($null -ne $h.Live) { $liveL.Add([double]$h.Live) } elseif ($null -ne $h.LiveUp) { $liveUpL.Add([double]$h.LiveUp) }
            if ($null -ne $h.GcRate) {
                $gcrL.Add([double]$h.GcRate)
                if ($h.GcRate -ge 0.05) { $gcr5Tasks += $t.Short } elseif ($h.GcRate -ge 0.02) { $gcr2Tasks += $t.Short }
            }
            if ($null -ne $h.Foot) { $footL.Add([double]$h.Foot) }
            if ($null -ne $h.MemLim) { $memLimL.Add([double]$h.MemLim) }
            if ($null -ne $h.FootR) { $footRL.Add([double]$h.FootR) }
            if ($null -ne $h.XmxRec) { $xmxRecL.Add([double]$h.XmxRec) }
            if ($null -ne $h.MemRec) { $memRecL.Add([double]$h.MemRec) }
            $fOth = [double]$h.FullOther; $fSys = [double]$h.FullSys
            if ($t.V.ContainsKey('fgc')) {
                $fJs = [double]$t.V['fgc']
                if ($fJs -gt ($fOth + $fSys)) { $fOth += ($fJs - ($fOth + $fSys)) }
            }
            if ($fOth -gt 0) { $fullOtherSum += $fOth; $fullOtherTasks += $t.Short }
            if ($fSys -gt 0) { $fullSysSum += $fSys; $fullSysTasks += $t.Short }
            if ($h.MemLv -ge 3) { $oomTasks += $t.Short } elseif ($h.MemLv -eq 2) { $memTightTasks += $t.Short }
            if ($h.HeapV -eq '不足') { $shortTasks += $t.Short }
            elseif ($h.HeapV -eq '余裕が少ない') { $tightTasks += $t.Short }
            elseif ($h.HeapV -like '大きめ*') { $reduceTasks += $t.Short }
            if ($null -ne $h.Grow) { $leakTasks += $t.Short; if ([double]$h.Grow -gt $leakMax) { $leakMax = [double]$h.Grow } }
            if ($null -ne $h.GcPauseMax) {
                if ([double]$h.GcPauseMax -gt $pauseMax) { $pauseMax = [double]$h.GcPauseMax }
                if ($h.GcPauseMax -ge 1000) { $pause1sTasks += $t.Short } elseif ($h.GcPauseMax -ge 200) { $pause200Tasks += $t.Short }
            }
            if ($t.V.ContainsKey('oldp') -and [double]$t.V['oldp'] -ge 0.85) { $oldHiTasks += $t.Short }
            if ($null -ne $h.MuMax -and $null -ne $h.MetaMax -and $h.MetaMax -gt 0 -and $h.MuMax / $h.MetaMax -ge 0.8) { $metaTasks += $t.Short }
            if ($null -ne $h.Xms -and $null -ne $h.XmxRec -and $h.Xms -lt $h.XmxRec * 0.9) { $xmsLowTasks += $t.Short }
            if ($h.XmxErg -eq $true -and -not $h.RamPctSet) { $ergTasks += $t.Short }
        }
        $parts = @()
        if ($xmxL.Count -gt 0) {
            $parts += '-Xmx ' + (Cmp-RangeTxt $xmxL 'n0' 'MB')
            if ($huL.Count -gt 0) { $parts += '使用最大 ' + (Cmp-RangeTxt $huL 'n0' 'MB') }
            if ($liveL.Count -gt 0) { $parts += 'ライブデータ ' + (Cmp-RangeTxt $liveL 'n0' 'MB') }
            elseif ($liveUpL.Count -gt 0) { $parts += 'Old最大 ' + (Cmp-RangeTxt $liveUpL 'n0' 'MB') + ' (上限)' }
            if ($gcrL.Count -gt 0) { $parts += 'GC時間率 ' + (Cmp-RangeTxt $gcrL 'p1') }
            $parts += 'Full GC ' + (N0 ($fullOtherSum + $fullSysSum)) + ' 回'
            if ($footL.Count -gt 0 -and $memLimL.Count -gt 0) {
                $fSt = Cmp-Stat $footL; $mSt = Cmp-Stat $memLimL; $frSt = Cmp-Stat $footRL
                $parts += 'メモリ全体 ' + (N0 $fSt.Max) + '/' + (N0 $mSt.Med) + ' MiB (' + (P0 $frSt.Max) + ')'
                $compRecMemSum += $(if ($memRecL.Count -gt 0) { (Cmp-Stat $memRecL).Max } else { $fSt.Max })
                $compRecMemCnt++
            } elseif ($footL.Count -gt 0) {
                $fSt = Cmp-Stat $footL
                $parts += 'メモリ全体 約 ' + (N0 $fSt.Max) + ' MB'
                $compRecMemSum += $fSt.Max; $compRecMemCnt++
            }
        }
        if ($noDataTasks.Count -gt 0) { $parts += 'データ不足 ' + $noDataTasks.Count + '/' + $nT + ' タスク' }
        $resLines.Add('【' + $cLbl + ' (' + $nT + ' タスク)】' + ($parts -join '、'))

        # 問題点 (深刻度別)
        if ($oomTasks.Count -gt 0) { $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'OOM危険'; $probH.Add($cLbl + ' ' + $oomTasks.Count + '/' + $nT + ' タスクで JVM 全体メモリがコンテナ上限以上 (最大 ' + (P0 (Cmp-Stat $footRL).Max) + ')。OOM 強制終了 (終了コード 137) の危険') }
        if ($fullOtherTasks.Count -gt 0) { $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'Full GC'; $probH.Add($cLbl + ' ' + $fullOtherTasks.Count + '/' + $nT + ' タスクで Full GC が計 ' + (N0 $fullOtherSum) + ' 回発生 (' + (Cmp-TaskJoin $fullOtherTasks) + ')') }
        if ($fullSysTasks.Count -gt 0) { $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'Full GC'; $anySysGc = $true; $probH.Add($cLbl + ' ' + $fullSysTasks.Count + '/' + $nT + ' タスクで System.gc() による Full GC が計 ' + (N0 $fullSysSum) + ' 回発生') }
        if ($pause1sTasks.Count -gt 0) { $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'GC長停止'; $probH.Add($cLbl + ' ' + $pause1sTasks.Count + '/' + $nT + ' タスクで 1 秒以上の GC 停止が発生 (最長 ' + (N0 $pauseMax) + ' ms)') }
        if ($memTightTasks.Count -gt 0) { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'メモリ余裕少'; $probM.Add($cLbl + ' ' + $memTightTasks.Count + '/' + $nT + ' タスクで JVM 全体メモリがコンテナ上限の 90% 以上 (最大 ' + (P0 (Cmp-Stat $footRL).Max) + ')') }
        if ($shortTasks.Count -gt 0) { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'ヒープ不足'; $probM.Add($cLbl + ' ' + $shortTasks.Count + '/' + $nT + ' タスクでヒープ不足 (GC時間率 ' + (Cmp-RangeTxt $gcrL 'p1') + $(if ($liveL.Count -gt 0) { '、ライブデータ ' + (Cmp-RangeTxt $liveL 'n0' 'MB') } else { '' }) + ')') }
        elseif ($tightTasks.Count -gt 0) { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '余裕少'; $probM.Add($cLbl + ' ' + $tightTasks.Count + '/' + $nT + ' タスクでヒープ余裕が少ない (' + $(if ($gcr5Tasks.Count + $gcr2Tasks.Count -gt 0) { 'GC時間率 ' + (Cmp-RangeTxt $gcrL 'p1') } else { 'ライブデータ比率高め' }) + ')') }
        if ($oldHiTasks.Count -gt 0) { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'Old逼迫'; $probM.Add($cLbl + ' ' + $oldHiTasks.Count + '/' + $nT + ' タスクで Old 使用量が最大ヒープの 85% 以上') }
        if ($pause200Tasks.Count -gt 0 -and $pause1sTasks.Count -eq 0) { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'GC停止超過'; $probM.Add($cLbl + ' ' + $pause200Tasks.Count + '/' + $nT + ' タスクで GC 停止が 200 ms 超 (最長 ' + (N0 $pauseMax) + ' ms)') }
        if ($leakTasks.Count -gt 0) { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'リーク疑い'; $anyLeak = $true; $probM.Add($cLbl + ' ' + $leakTasks.Count + '/' + $nT + ' タスクで期間前半→後半にライブデータ量が増加 (最大 +' + (N0 $leakMax) + ' MB、メモリリーク疑い)') }
        if ($metaTasks.Count -gt 0) { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'メタスペース'; $anyMeta = $true; $probM.Add($cLbl + ' ' + $metaTasks.Count + '/' + $nT + ' タスクでメタスペースが上限の 80% 以上') }
        $xmxUniqCnt = @($xmxUniq | Select-Object -Unique).Count
        if ($xmxUniqCnt -ge 2) { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '設定不一致'; $anyMismatch = $true; $probM.Add($cLbl + ' 内でタスク間の最大ヒープ (-Xmx) 設定が不一致 (' + (Cmp-FmtUniqNums $xmxUniq 'n0' 'MB') + ')') }
        if ($reduceTasks.Count -gt 0 -and $shortTasks.Count -eq 0 -and $tightTasks.Count -eq 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '削減余地'; $probL.Add($cLbl + ' ' + $reduceTasks.Count + '/' + $nT + ' タスクはライブデータ量に対してヒープが大きめ (削減余地あり)') }
        if ($xmsLowTasks.Count -gt 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '設定見直し'; $anyXmsLow = $true; $probL.Add($cLbl + ' ' + $xmsLowTasks.Count + '/' + $nT + ' タスクで初期ヒープ (-Xms) が推奨 -Xmx より小さく、拡張時の GC が発生しやすい状態') }
        if ($ergTasks.Count -gt 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '設定見直し'; $anyErg = $true; $probL.Add($cLbl + ' ' + $ergTasks.Count + '/' + $nT + ' タスクで -Xmx が未指定 (JVM の既定比率で自動設定)') }
        if ($noDataTasks.Count -gt 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 'データ不足'; $probL.Add($cLbl + ' ' + $noDataTasks.Count + '/' + $nT + ' タスクで最大ヒープまたは GC データが不足し判断不可') }

        # コンテナ別 改善提案 (推奨設定)
        if ($xmxRecL.Count -gt 0) {
            $recSt = Cmp-Stat $xmxRecL; $curSt = Cmp-Stat $xmxL
            $recMax = [int][Math]::Round($recSt.Max, 0); $recMed = [int][Math]::Round($recSt.Med, 0)
            $needChange = ($shortTasks.Count + $tightTasks.Count -gt 0) -or ($fullOtherTasks.Count -gt 0) -or ($pause1sTasks.Count -gt 0) -or ($reduceTasks.Count -eq $xmxL.Count -and $recMax -lt $curSt.Min - 1) -or ($xmxUniqCnt -ge 2)
            if ($needChange) {
                $dirTxt = $(if ($recMax -gt $curSt.Max + 1) { '拡大' } elseif ($recMax -lt $curSt.Min - 1) { '縮小検討' } else { '統一・見直し' })
                $sImp = '【' + $cLbl + '】standalone.conf (JBOSS_JAVA_SIZING / JAVA_OPTS) を -Xms' + $recMax + 'm -Xmx' + $recMax + 'm に' + $dirTxt + ' (現在 ' + (Cmp-RangeTxt $xmxL 'n0' 'MB')
                if ($recMax -ne $recMed -and $xmxRecL.Count -ge 3) { $sImp += '、全タスク最大基準 ' + $recMax + ' MB / 中央値基準 ' + $recMed + ' MB' }
                $sImp += ')'
                if ($memRecL.Count -gt 0) {
                    $mrMax = (Cmp-Stat $memRecL).Max
                    $sImp += '。合わせてコンテナの memory を ' + (N0 $mrMax) + ' MiB 以上に引き上げ (JVM 全体メモリを上限 90% 以内に収める)'
                }
                $imps.Add($sImp)
            } elseif ($memRecL.Count -gt 0) {
                $mrMax = (Cmp-Stat $memRecL).Max
                $imps.Add('【' + $cLbl + '】コンテナの memory を ' + (N0 $mrMax) + ' MiB 以上に引き上げ (現在 ' + (Cmp-RangeTxt $memLimL 'n0' 'MiB') + '、OOM 回避のため)')
            }
        }
    }

    # 同一タスク (LOG_ID) に複数コンテナがある場合: タスク合算メモリ vs タスク定義 memory を横断チェック
    $pairMemOver = @(); $pairMemTight = @(); $pairFootL = NewList; $pairLimL = NewList; $pairRatioL = NewList
    foreach ($pt in $sg.PairedTasks) {
        $fSum = 0.0; $tLim = $null; $cnt = 0
        foreach ($t in $pt.Tasks) {
            $h = $(if ($null -ne $t.D.Ana) { $t.D.Ana.Heap } else { $null })
            if ($null -ne $h -and $null -ne $h.Foot) { $fSum += [double]$h.Foot; $cnt++ }
            if ($null -ne $h -and $null -ne $h.TaskMem -and ($null -eq $tLim -or [double]$h.TaskMem -lt $tLim)) { $tLim = [double]$h.TaskMem }
        }
        if ($cnt -ge 2 -and $null -ne $tLim -and $tLim -gt 0) {
            $r = $fSum / $tLim; $pairFootL.Add($fSum); $pairLimL.Add($tLim); $pairRatioL.Add($r)
            if ($r -ge 1.0) { $pairMemOver += $pt.Short } elseif ($r -ge 0.9) { $pairMemTight += $pt.Short }
        }
    }
    if ($pairFootL.Count -gt 0) {
        $pfSt = Cmp-Stat $pairFootL; $plSt = Cmp-Stat $pairLimL; $prSt = Cmp-Stat $pairRatioL
        $resLines.Add('【タスク合算 (同一タスク ' + $pairFootL.Count + ' 件)】JVM メモリ合計 ' + (N0 $pfSt.Max) + '/' + (N0 $plSt.Med) + ' MiB (' + (P0 $prSt.Max) + ')')
        if ($pairMemOver.Count -gt 0) {
            $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'タスクメモリ超過'
            $probH.Add('同一タスク内の複数コンテナ合算メモリがタスク定義上限を超過 (' + $pairMemOver.Count + ' タスク、最大 ' + (N0 $pfSt.Max) + '/' + (N0 $plSt.Med) + ' MiB = ' + (P0 $prSt.Max) + ')')
            $recTaskMem = RUp (($pfSt.Max / 0.85)) 1024
            $fgM = FgForMem $recTaskMem
            if ($null -ne $fgM) {
                $imps.Add('タスク定義の memory を ' + (N0 $recTaskMem) + ' MiB 以上に引き上げ (フロント＋バック合算＋サイドカー分を含めて余裕を確保。Fargate では ' + (N2 $fgM[0]) + ' vCPU 以上が必要' + (FgPvNote $fgM) + ')')
            } else {
                $imps.Add('該当する Fargate タスク構成なし (推奨 memory ' + (N0 $recTaskMem) + ' MiB が Linux 上限 249,856 MiB を超過。タスク分割またはスケールアウトを検討)')
            }
        } elseif ($pairMemTight.Count -gt 0) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'タスクメモリ余裕少'
            $probM.Add('同一タスク内の複数コンテナ合算メモリがタスク定義上限の 90% 以上 (' + $pairMemTight.Count + ' タスク、最大 ' + (P0 $prSt.Max) + ')')
            $recTaskMem = RUp (($pfSt.Max / 0.85)) 1024
            $fgM = FgForMem $recTaskMem
            if ($null -ne $fgM) {
                $imps.Add('タスク定義の memory を ' + (N0 $recTaskMem) + ' MiB 以上へ見直し (複数コンテナ合算のメモリ余裕を確保。Fargate では ' + (N2 $fgM[0]) + ' vCPU 以上' + (FgPvNote $fgM) + ')')
            } else {
                $imps.Add('該当する Fargate タスク構成なし (推奨 memory ' + (N0 $recTaskMem) + ' MiB が Linux 上限 249,856 MiB を超過。タスク分割またはスケールアウトを検討)')
            }
        }
    } elseif ($sg.CompGroups.Count -ge 2 -and $compRecMemCnt -ge 2 -and $imps.Count -gt 0) {
        $imps.Add('複数コンテナを同一タスク定義で稼働している場合は、各コンテナのメモリ合計 (見込み約 ' + (N0 $compRecMemSum) + ' MiB + サイドカー分) 以上にタスク定義の memory を調整')
    }

    # タスク間のばらつき (中央値から 50% 以上乖離)
    $outs = Get-SvcOutliers $sg.CompGroups @('heap', 'live', 'gcr', 'ygca') $defById $fmin
    if ($outs.Count -gt 0) {
        $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'タスク間偏り'
        $ex = (@($outs | Select-Object -First 3 | ForEach-Object { $_.CompShort + ' ' + $_.Short + ' (' + $_.Metric + ': ' + $_.RatioTxt + ')' }) -join '、')
        $probM.Add('タスク間のヒープ・GC 負荷に偏りあり (' + $outs.Count + ' 件: ' + $ex + $(if ($outs.Count -gt 3) { ' ほか' } else { '' }) + ')')
        $imps.Add('タスク間の偏り調査: 特定タスクへのリクエスト集中・スティッキーセッション・インメモリキャッシュ偏在を確認し、負荷分散を均一化')
    }

    # 共通の改善提案の補足
    if ($anyLeak) { $imps.Add('メモリリーク確認: より長い定常負荷試験で GC 直後ヒープの頭打ちを確認し、負荷前後で jcmd <PID> GC.class_histogram を比較して増加クラスを特定') }
    if ($anySysGc) { $imps.Add('System.gc() 対策: 呼び出し元 (アプリ・ライブラリ・RMI) を確認するか、-XX:+ExplicitGCInvokesConcurrent を付与して STW Full GC を回避') }
    if ($anyMeta) { $imps.Add('メタスペース対策: -XX:MaxMetaspaceSize の引き上げ、またはクラス動的生成・再デプロイによるリーク有無を確認') }
    if ($anyMismatch) { $imps.Add('設定統一: 同一コンテナ内でタスク定義リビジョンやイメージのバージョンが混在していないか確認し、全タスクの -Xms / -Xmx を統一') }
    if ($anyXmsLow -and $imps.Count -eq 0) { $imps.Add('-Xms を -Xmx と同値に設定し、コンテナ起動後のヒープ拡張に伴う GC と立ち上がり遅延を防止') }
    if ($anyErg) { $imps.Add('-Xmx (または -XX:MaxRAMPercentage=60～70) を明示指定し、コンテナメモリに対するヒープ上限を固定') }
    if (-not $anyValid) {
        $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '判定不可'
        if ($imps.Count -eq 0) { $imps.Add('cli_jvm.csv・jvm_jstat_gc.csv (可能なら jfr_gc.csv・cpu_env.csv) を収集して再評価') }
    } elseif ($imps.Count -eq 0) {
        $imps.Add('現在のヒープ設定・コンテナメモリを維持 (本番の想定ピークが試験負荷を上回る場合は、ピーク倍率を見込んで再確認)')
    }

    $allProbs = @($probH.ToArray()) + @($probM.ToArray()) + @($probL.ToArray())
    $probTxt = $(if ($allProbs.Count -gt 0) { '・' + ($allProbs -join "`n・") } else { '重大な問題はありません（全タスク・コンテナでヒープ使用量・GC 時間率・メモリ全体が目安内です）。' })
    $impTxt = '・' + ($imps.ToArray() -join "`n・")
    return @('JVM ヒープ', ($resLines.ToArray() -join "`n"), (Cmp-SevBadge $lv (Cmp-TagText $tags $lv)), $probTxt, $impTxt)
}

function Eval-SvcDb($sg, [hashtable]$defById, [double]$fmin) {
    $resLines = New-Object System.Collections.Generic.List[string]
    $probH = New-Object System.Collections.Generic.List[string]
    $probM = New-Object System.Collections.Generic.List[string]
    $probL = New-Object System.Collections.Generic.List[string]
    $imps = New-Object System.Collections.Generic.List[string]
    $impsOpt = New-Object System.Collections.Generic.List[string]
    $lv = 0; $tags = New-Object System.Collections.Generic.List[object]
    $anyPool = $false; $anyStatsOff = $false; $anySlowHold = $false; $anyLongHold = $false; $anyFail = $false; $anyLeak = $false; $anyMismatch = $false; $anyIncrease = $false
    $svcCurConnByDs = [ordered]@{}; $svcRecConnByDs = [ordered]@{}; $svcDetailByDs = [ordered]@{}

    foreach ($cg in $sg.CompGroups) {
        $nT = $cg.Tasks.Count; $cLbl = $cg.CompShort
        $byDs = [ordered]@{}
        $noFileCnt = 0; $noUsedCnt = 0; $dbwTasks = @(); $dbwMax = 0.0
        foreach ($t in $cg.Tasks) {
            $db = $(if ($null -ne $t.D.Ana) { $t.D.Ana.Db } else { $null })
            if ($null -eq $db -or -not $db.HasFile) { $noFileCnt++; continue }
            if ($null -ne $db.DbWaitThrMax -and [double]$db.DbWaitThrMax -gt 0) {
                $dbwTasks += $t.Short
                if ([double]$db.DbWaitThrMax -gt $dbwMax) { $dbwMax = [double]$db.DbWaitThrMax }
            }
            if ($db.Pools.Count -eq 0) { $noUsedCnt++; continue }
            foreach ($p in $db.Pools) {
                $dk = $p.Name + '|' + $p.Type
                if (-not $byDs.Contains($dk)) { $byDs[$dk] = [pscustomobject]@{ Name = $p.Name; Type = $p.Type; Items = (New-Object System.Collections.Generic.List[object]) } }
                $byDs[$dk].Items.Add([pscustomobject]@{ Short = $t.Short; P = $p })
            }
        }
        if ($byDs.Count -eq 0) {
            if ($noFileCnt -eq $nT) { $resLines.Add('【' + $cLbl + ' (' + $nT + ' タスク)】cli_datasource.csv なし') }
            else { $resLines.Add('【' + $cLbl + ' (' + $nT + ' タスク)】期間中に使用されたデータソースなし' + $(if ($noFileCnt -gt 0) { ' (データなし ' + $noFileCnt + ' タスク)' } else { '' })) }
            continue
        }
        $anyPool = $true
        $dsSummaries = @()
        foreach ($dk in $byDs.Keys) {
            $dsg = $byDs[$dk]; $dsName = $dsg.Name; $dsType = $dsg.Type; $nDs = $dsg.Items.Count
            $curMaxL = NewList; $peakL = NewList; $useRL = NewList; $recMaxL = NewList; $minRecL = NewList; $auL = NewList; $dMaxL = NewList
            $waitSum = 0.0; $waitTasks = @(); $failSum = 0.0; $failTasks = @(); $hitTasks = @(); $hiUseTasks = @(); $redTasks = @()
            $offTasks = @(); $leakTasks = @(); $slowHoldTasks = @(); $longHoldTasks = @(); $curMaxUniq = @()
            $maxWaitMs = 0.0; $bwMax = 0.0; $mutMax = 0.0; $noStatN = 0
            $sumCur = 0.0; $poolCount = 0; $capacityL = NewList; $minFloor = 0
            foreach ($it in $dsg.Items) {
                $p = $it.P
                $minFloor = [Math]::Max($minFloor, [int]$p.CurMin)
                $curMaxL.Add($p.CurMax); $curMaxUniq += [Math]::Round($p.CurMax, 0)
                # 既存のブックにはサブプール考慮後の値が保存されていないため、保存済みの設定値で比較を再出力する
                $capacity = $(if ($null -ne $p.PoolCapacity) { [double]$p.PoolCapacity } else { [double]$p.CurMax })
                $poolCount += [Math]::Max(1, [int]$p.PoolCount); $sumCur += $capacity; $capacityL.Add($capacity)
                # プールの統計が期間を通して無効なタスクは、使用中・待ち・保持時間が 0 のまま (実測ではない) のため、
                # 設定 (max-pool-size) だけを数え、使用状況の統計・推奨値には入れない
                if ($p.NoStat) { $offTasks += $it.Short; $noStatN++; continue }
                $peakL.Add($p.PeakUse); $useRL.Add($p.UseR); $recMaxL.Add($p.RecMax)
                if ($null -ne $p.MinRec) { $minRecL.Add([double]$p.MinRec) }
                if ($null -ne $p.Au) { $auL.Add([double]$p.Au) }
                if ($null -ne $p.DMax) { $dMaxL.Add([double]$p.DMax) }
                if ($p.Wait -gt 0) { $waitSum += $p.Wait; $waitTasks += $it.Short }
                if ($p.Fail -gt 0) { $failSum += $p.Fail; $failTasks += $it.Short }
                if ($p.HitMax) { $hitTasks += $it.Short }
                if ($p.UseR -ge 0.8) { $hiUseTasks += $it.Short }
                if ($p.Eval -like '余裕が大きい*') { $redTasks += $it.Short }
                if ($p.StatsOff) { $offTasks += $it.Short }
                if ($p.Leak) { $leakTasks += $it.Short }
                if (($p.Wait -gt 0 -or $p.HitMax) -and $null -ne $p.Au -and [double]$p.Au -ge 50) { $slowHoldTasks += $it.Short }
                if ($null -ne $p.Mut) { if ([double]$p.Mut -gt $mutMax) { $mutMax = [double]$p.Mut }; if ([double]$p.Mut -ge 60000) { $longHoldTasks += $it.Short } }
                if ($null -ne $p.MaxWait -and [double]$p.MaxWait -gt $maxWaitMs) { $maxWaitMs = [double]$p.MaxWait }
                if ($null -ne $p.BwMax -and [double]$p.BwMax -gt $bwMax) { $bwMax = [double]$p.BwMax }
            }
            $curSt = Cmp-Stat $curMaxL; $pkSt = Cmp-Stat $peakL; $urSt = Cmp-Stat $useRL; $rcSt = Cmp-Stat $recMaxL
            $curMaxTop = [int][Math]::Round($curSt.Max, 0)
            # (全タスクでプールの統計が無効なときは推奨値が無い。現在の設定のままとして合計を出す)
            $recMax = $(if ($null -ne $rcSt) { [int][Math]::Round($rcSt.Max, 0) } else { $curMaxTop })
            # 旧ブックの推奨値も現在の最小設定を下回らないようにする。全タスクの統計が無効なら現在値をそのまま使う。
            $recMax = [Math]::Max($recMax, $minFloor)
            $sumRec = $(if ($null -eq $rcSt) { $sumCur } else { [double]$poolCount * $recMax })
            if (-not $svcCurConnByDs.Contains($dsName)) { $svcCurConnByDs[$dsName] = 0.0; $svcRecConnByDs[$dsName] = 0.0; $svcDetailByDs[$dsName] = @() }
            $svcCurConnByDs[$dsName] = [double]$svcCurConnByDs[$dsName] + $sumCur
            $svcRecConnByDs[$dsName] = [double]$svcRecConnByDs[$dsName] + $sumRec
            $svcDetailByDs[$dsName] = @($svcDetailByDs[$dsName]) + $(if ($null -eq $rcSt) { $cLbl + ' 現在の上限合計 ' + (N0 $sumCur) + '（統計無効）' } elseif ($poolCount -gt $nDs) { $cLbl + ' ' + $poolCount + 'プール×' + $recMax + '（サブプール考慮）' } else { $cLbl + ' ' + $nDs + 'タスク×' + $recMax })

            if ($null -eq $pkSt) { $dsSummaries += $dsName + ': プールの統計が無効 (' + $noStatN + '/' + $nDs + ' タスク。使用状況は不明、max-pool-size ' + (N0 $curMaxTop) + ')' }
            else {
                $poolRange = Cmp-RangeTxt $capacityL 'n0' '本'
                $dsSummaries += $dsName + ': 使用中 最大 ' + (N0 $pkSt.Max) + ' 本・上限 ' + $poolRange + $(if ($poolCount -gt $nDs) { '（サブプール考慮）' } else { '' }) + '・使用率 最大 ' + (P0 $urSt.Max) + '・期間の待ち ' + (N0 $waitSum) + ' 件' + $(if ($failSum -gt 0) { '・失敗 ' + (N0 $failSum) + ' 件' } else { '' }) + $(if ($auL.Count -gt 0) { '・平均保持 ' + (N0 (Cmp-Stat $auL).Med) + ' ms' } else { '' }) + $(if ($noStatN -gt 0) { ' (統計無効の ' + $noStatN + '/' + $nDs + ' タスクを除く)' } else { '' })
            }

            # 問題点
            if ($failTasks.Count -gt 0) {
                $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 '取得失敗'; $anyFail = $true
                $probH.Add($cLbl + '「' + $dsName + '」' + $failTasks.Count + '/' + $nDs + ' タスクで接続取得失敗が計 ' + (N0 $failSum) + ' 件発生 (例外 IJ000453 相当、' + (Cmp-TaskJoin $failTasks) + ')')
            }
            if ($leakTasks.Count -gt 0) {
                $anyLeak = $true
                if ($waitTasks.Count -gt 0 -or $hitTasks.Count -gt 0) { $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'クローズ漏れ疑い'; $probH.Add($cLbl + '「' + $dsName + '」' + $leakTasks.Count + '/' + $nDs + ' タスクでリクエスト終了後も接続が残りクローズ漏れの疑い (かつ待ち/上限到達あり)') }
                else { $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'クローズ漏れ疑い'; $probM.Add($cLbl + '「' + $dsName + '」' + $leakTasks.Count + '/' + $nDs + ' タスクでリクエスト 0 時に使用中接続が残留 (クローズ漏れ疑い)') }
            }
            if ($waitTasks.Count -gt 0) {
                $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '待ち発生'
                $needTxt = $(if ($dMaxL.Count -gt 0) { '、必要接続数 約 ' + (N0 ([Math]::Ceiling((Cmp-Stat $dMaxL).Max))) } else { '' })
                $probM.Add($cLbl + '「' + $dsName + '」' + $waitTasks.Count + '/' + $nDs + ' タスクで空き接続待ちが計 ' + (N0 $waitSum) + ' 件 (最大待ち ' + (N0 $maxWaitMs) + ' ms・平均待ちスレッド最大 ' + (N1 $bwMax) + $needTxt + ')')
            } elseif ($hitTasks.Count -gt 0) {
                $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '上限到達'
                $probM.Add($cLbl + '「' + $dsName + '」' + $hitTasks.Count + '/' + $nDs + ' タスクで使用中接続が計測時点のプール上限に到達')
            } elseif ($hiUseTasks.Count -gt 0) {
                $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '余裕少'
                $probM.Add($cLbl + '「' + $dsName + '」' + $hiUseTasks.Count + '/' + $nDs + ' タスクでプール使用率が 80% 以上 (最大 ' + (P0 $urSt.Max) + ')')
            }
            if ($slowHoldTasks.Count -gt 0) {
                $lv = [Math]::Max($lv, 2); $anySlowHold = $true
                $probM.Add($cLbl + '「' + $dsName + '」で待ち/上限到達に加え平均保持時間が長い (' + (Cmp-RangeTxt $auL 'n0' 'ms') + '、遅い SQL や長いトランザクションが枯渇を助長)')
            }
            if ($longHoldTasks.Count -gt 0) {
                $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '長時間保持'; $anyLongHold = $true
                $probM.Add($cLbl + '「' + $dsName + '」' + $longHoldTasks.Count + '/' + $nDs + ' タスクで 60 秒以上の長時間接続保持あり (最大 ' + (N0 ($mutMax / 1000)) + ' 秒)')
            }
            $curMaxUniqCnt = @($curMaxUniq | Select-Object -Unique).Count
            if ($curMaxUniqCnt -ge 2) {
                $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '設定不一致'; $anyMismatch = $true
                $probM.Add($cLbl + '「' + $dsName + '」でタスク間の max-pool-size 設定が不一致 (' + (Cmp-FmtUniqNums $curMaxUniq 'n0') + ')')
            }
            if ($offTasks.Count -gt 0) {
                $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '統計無効'; $anyStatsOff = $true
                $probL.Add($cLbl + '「' + $dsName + '」' + $offTasks.Count + '/' + $nDs + ' タスクでプール統計が無効 (statistics-enabled=false)')
            }
            if ($redTasks.Count -gt 0 -and $waitTasks.Count -eq 0 -and $hitTasks.Count -eq 0 -and $hiUseTasks.Count -eq 0) {
                $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '削減余地'
                $probL.Add($cLbl + '「' + $dsName + '」' + $redTasks.Count + '/' + $nDs + ' タスクで最大プールに大きな余裕あり (使用率最大 ' + (P0 $urSt.Max) + ')')
            }

            # 改善提案 (データソース別)
            $cmdPath = '/subsystem=datasources/' + $(if ($dsType -eq 'xa') { 'xa-data-source' } else { 'data-source' }) + '=' + (Cli-Name $dsName)
            $minRecVal = $(if ($minRecL.Count -gt 0) { [int][Math]::Round((Cmp-Stat $minRecL).Max, 0) } else { $null })
            if ($offTasks.Count -lt $nDs) {
                $needMore = ($waitTasks.Count + $failTasks.Count + $hitTasks.Count + $hiUseTasks.Count -gt 0)
                $cmdTxt = 'jboss-cli: ' + $cmdPath + ':write-attribute(name=max-pool-size,value=' + $recMax + ')' + $(if ($null -ne $minRecVal) { '、合わせて min-pool-size=' + $minRecVal + '・pool-prefill=true' } else { '' })
                if ($recMax -gt $curMaxTop) {
                    $anyIncrease = $true
                    $imps.Add('【' + $cLbl + ' / ' + $dsName + '】max-pool-size を ' + (N0 $curMaxTop) + ' → ' + $recMax + ' に拡大 (' + $cmdTxt + ')')
                } elseif ($needMore -and $curMaxUniqCnt -ge 2 -and $recMax -gt $curSt.Min) {
                    # タスクによって max-pool-size が違い、待ち・上限到達のあったタスクの推奨値が、いちばん大きい現在の値以下のとき
                    # (以前は「max-pool-size を <最大の現在値> → <推奨値> に拡大」と、増えない値を拡大と書いていた)
                    $anyIncrease = $true
                    $imps.Add('【' + $cLbl + ' / ' + $dsName + '】max-pool-size を全タスクで ' + $recMax + ' に統一 (現在 ' + (Cmp-FmtUniqNums $curMaxUniq 'n0') + '。待ち・上限到達のあったタスクは増やす。' + $cmdTxt + ')')
                } elseif ($needMore) {
                    # 推奨値が現在の値と同じ = 接続を使うスレッド (HTTP の処理・EE・EJB) の上限で頭打ち (タスクのブックの詳細分析と同じ判断)
                    $imps.Add('【' + $cLbl + ' / ' + $dsName + '】max-pool-size は現在の ' + (N0 $curMaxTop) + ' のまま (待ち・上限到達はありますが、接続を使う HTTP の処理スレッド・EE・EJB のスレッドの上限に達しているため、増やしても効果は限られます)。接続の保持時間の短縮と DB の応答時間の改善を優先')
                } elseif ($redTasks.Count -eq $nDs -and $recMax -lt $curMaxTop) {
                    $impsOpt.Add('【' + $cLbl + ' / ' + $dsName + '】max-pool-size を ' + (N0 $curMaxTop) + ' → ' + $recMax + ' に縮小検討 (タスク数×最大プールの DB 接続枠を節約。本番想定ピーク倍率を加味して決定)')
                } elseif ($null -ne $minRecVal) {
                    $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '設定見直し'
                    $impsOpt.Add('【' + $cLbl + ' / ' + $dsName + '】物理接続の作成待ち軽減のため min-pool-size=' + $minRecVal + '・pool-prefill=true の設定を検討')
                }
            }
        }
        if ($dbwTasks.Count -gt 0) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '接続待ちスレッド'
            $probM.Add($cLbl + ' ' + $dbwTasks.Count + '/' + $nT + ' タスクで DB 接続待ちスレッドを検出 (jcmd Thread.print 最大 ' + (N0 $dbwMax) + ' 本)')
        }
        if ($noFileCnt -gt 0) {
            $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 'データ不足'
            $probL.Add($cLbl + ' ' + $noFileCnt + '/' + $nT + ' タスクで cli_datasource.csv が未取得')
        }
        $resLines.Add('【' + $cLbl + ' (' + $nT + ' タスク)】' + ($dsSummaries -join ' / '))
    }

    # サービス全体の DB 合計最大接続数 (全コンテナ・全タスク合算)
    if ($svcCurConnByDs.Count -gt 0) {
        $totParts = @()
        foreach ($dsName in $svcCurConnByDs.Keys) {
            $cSum = [int][Math]::Round([double]$svcCurConnByDs[$dsName], 0)
            $rSum = [int][Math]::Round([double]$svcRecConnByDs[$dsName], 0)
            $totParts += $dsName + ': 現在 ' + $cSum + $(if ($rSum -ne $cSum) { ' → 推奨 ' + $rSum } else { '' }) + ' 接続 (' + ($svcDetailByDs[$dsName] -join ' + ') + ')'
        }
        $resLines.Add('【サービス最大接続数合計】' + ($totParts -join ' / '))
        if ($anyIncrease) {
            $imps.Add('DB 側の事前確認: プール拡大前に、本サービス合計 (オートスケール最大タスク数 × 1 タスクの各プールの上限合計、今回対象では ' + ($totParts -join ' / ') + ') + 他サービスの合計接続数が DB の max_connections に収まり、DB の CPU・待機イベントに余裕があることを確認')
        }
    }

    # タスク間のばらつき
    $outs = Get-SvcOutliers $sg.CompGroups @('dbin', 'dbinmax', 'dbus', 'dbwait') $defById $fmin
    if ($outs.Count -gt 0) {
        $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'タスク間偏り'
        $ex = (@($outs | Select-Object -First 3 | ForEach-Object { $_.CompShort + ' ' + $_.Short + ' (' + $_.Metric + ': ' + $_.RatioTxt + ')' }) -join '、')
        $probM.Add('タスク間の DB 接続利用・待ちに偏りあり (' + $outs.Count + ' 件: ' + $ex + $(if ($outs.Count -gt 3) { ' ほか' } else { '' }) + ')')
        $imps.Add('タスク間の偏り調査: 特定タスクへの DB 処理集中や接続保持の偏りを確認')
    }

    # 共通の改善提案 (重要事項を優先し、任意の最適化案は後ろに並べる)
    if ($anySlowHold -or $anyLongHold) { $imps.Add('接続保持時間の短縮: DB スロークエリログや JFR の socket-read で遅延 SQL・トランザクション内の外部呼び出し・バッチ長時間保持を特定し改善 (保持時間を半減できれば必要接続数もほぼ半減)') }
    if ($anyFail) { $imps.Add('取得失敗対策: 最大プール拡大と保持時間短縮を優先実施し、高負荷時に長時間待たせたくない場合は blocking-timeout-wait-millis を短縮して早期フェイルさせる') }
    if ($anyLeak) { $imps.Add('クローズ漏れ特定: 試験環境で JCA cached-connection-manager の debug=true を有効化し、未クローズ接続の取得元スタックトレースを特定') }
    if ($anyStatsOff) { $imps.Add('統計有効化: PERF_ENABLE_STATISTICS=true (または対象データソースの statistics-enabled=true) を設定して再計測') }
    if ($anyMismatch) { $imps.Add('設定統一: 同一コンテナ内でタスク間の max-pool-size が異なるため、設定ファイル・タスク定義を統一') }
    foreach ($opt in $impsOpt) { $imps.Add($opt) }
    if (-not $anyPool) {
        $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 'データなし'
        if ($imps.Count -eq 0) { $imps.Add('DB を利用するサービスの場合は cli_datasource.csv (PERF_COLLECTORS に cli、PERF_ENABLE_STATISTICS=true) を収集して再評価') }
    } elseif ($imps.Count -eq 0) {
        $imps.Add('現在の DB 接続プール設定を維持 (本番の想定ピーク・最大タスク数増加時は、各タスクのプール上限の総計と DB の max_connections を再確認)')
    }

    $allProbs = @($probH.ToArray()) + @($probM.ToArray()) + @($probL.ToArray())
    $probTxt = $(if ($allProbs.Count -gt 0) { '・' + ($allProbs -join "`n・") } else { '重大な問題はありません（全タスク・コンテナ・データソースで待ち・取得失敗なく使用率も目安内です）。' })
    $impTxt = '・' + ($imps.ToArray() -join "`n・")
    return @('DB 接続プール', ($resLines.ToArray() -join "`n"), (Cmp-SevBadge $lv (Cmp-TagText $tags $lv)), $probTxt, $impTxt)
}

function Eval-SvcCpu($sg, [hashtable]$defById, [double]$fmin) {
    $resLines = New-Object System.Collections.Generic.List[string]
    $probH = New-Object System.Collections.Generic.List[string]
    $probM = New-Object System.Collections.Generic.List[string]
    $probL = New-Object System.Collections.Generic.List[string]
    $imps = New-Object System.Collections.Generic.List[string]
    $lv = 0; $tags = New-Object System.Collections.Generic.List[object]
    $anyValid = $false; $anyContUnset = $false; $anyGcCpu = $false; $anyJitCpu = $false; $anyMismatch = $false
    $compRecVcpuSum = 0.0; $compRecVcpuCnt = 0
    $hasPairs = ($sg.PairedTasks.Count -gt 0)

    # 先にタスク間の CPU 偏りを検出し、コンテナ別改善提案にも活かせるようにする
    $outs = Get-SvcOutliers $sg.CompGroups @('cpu', 'cpu95', 'cpushr', 'gccpu') $defById $fmin
    $outByComp = @{}
    foreach ($o in $outs) { $outByComp[$o.CompShort] = 1 }

    foreach ($cg in $sg.CompGroups) {
        $nT = $cg.Tasks.Count; $cLbl = $cg.CompShort
        $demL = NewList; $shareL = NewList; $ratioL = NewList; $recVcpuL = NewList; $recUnitsL = NewList; $jvmCpuL = NewList; $apcNewL = NewList
        $shortWaitTasks = @(); $shortNoWaitTasks = @(); $tightTasks = @(); $reduceTasks = @(); $unkShareTasks = @()
        $waitTasks = @(); $waitKinds = New-Object System.Collections.Generic.List[string]
        $apcReqTasks = @(); $apcConsTasks = @(); $apcChkTasks = @(); $apcNeedGcG1 = $false
        $contUnsetTasks = @(); $gcCpuTasks = @(); $jitCpuTasks = @(); $noDataTasks = @()
        $shareUniq = @(); $jvmUniq = @()
        $taskRecVcpuMax = $null

        foreach ($t in $cg.Tasks) {
            $c = $(if ($null -ne $t.D.Ana) { $t.D.Ana.Cpu } else { $null })
            if ($null -eq $c -or -not $c.HasCpu) { $noDataTasks += $t.Short; continue }
            $anyValid = $true
            if ($null -ne $c.Dem) { $demL.Add([double]$c.Dem) }
            if ($null -ne $c.Share) { $shareL.Add([double]$c.Share); $shareUniq += [Math]::Round([double]$c.Share, 2) }
            if ($null -ne $c.Ratio) { $ratioL.Add([double]$c.Ratio) }
            if ($null -ne $c.FinalVcpu) { $recVcpuL.Add([double]$c.FinalVcpu) }
            if ($null -ne $c.FinalUnits) { $recUnitsL.Add([double]$c.FinalUnits) }
            if ($null -ne $c.JvmCpu) { $jvmCpuL.Add([double]$c.JvmCpu); $jvmUniq += [Math]::Round([double]$c.JvmCpu, 0) }
            if ($null -ne $c.ApcNew) { $apcNewL.Add([double]$c.ApcNew) }
            if ($null -ne $c.TaskRecVcpu -and ($null -eq $taskRecVcpuMax -or [double]$c.TaskRecVcpu -gt $taskRecVcpuMax)) { $taskRecVcpuMax = [double]$c.TaskRecVcpu }
            $hasW = ($c.Wait.Count -gt 0)
            if ($hasW) {
                $waitTasks += $t.Short
                foreach ($w in $c.Wait) {
                    $wk = $(if ($w -like '実行可能*') { '実行待ちスレッド超過' } elseif ($w -like '*PSI*') { 'PSI 待ち' } elseif ($w -like '*steal*') { 'steal' } elseif ($w -like '*スロットリング*') { 'スロットリング' } elseif ($w -like '*idle*') { 'VM idle 5% 以下' } else { $w })
                    if (-not $waitKinds.Contains($wk)) { $waitKinds.Add($wk) }
                }
            }
            if ($c.Eval -eq '不足') {
                if ($hasW) { $shortWaitTasks += $t.Short } else { $shortNoWaitTasks += $t.Short }
            } elseif ($c.Eval -eq '余裕が少ない') { $tightTasks += $t.Short }
            elseif ($c.Eval -like '余裕が大きい*') { $reduceTasks += $t.Short }
            elseif ($c.Eval -like '取り分が不明*') { $unkShareTasks += $t.Short }
            if ($c.ApcRes -eq '要') { $apcReqTasks += $t.Short }
            elseif ($c.ApcRes -eq '要検討') { $apcConsTasks += $t.Short }
            elseif ($c.ApcRes -eq '要確認' -or $c.ApcRes -eq '判定不可') { $apcChkTasks += $t.Short }
            if ($null -ne $c.ApcNew -and $c.ApcNew -eq 1 -and $c.GcErg -ne $false) { $apcNeedGcG1 = $true }
            $cShareSrc = $(if ($c.PSObject.Properties['ShareSrc']) { [string]$c.ShareSrc } else { '' })
            if ($null -eq $c.ContUnits -and $null -ne $c.Share -and ($cShareSrc -eq 'task-split' -or ($cShareSrc -eq '' -and $null -ne $c.TaskCpu))) { $contUnsetTasks += $t.Short }
            if ($null -ne $c.GcRatio -and $c.GcRatio -ge 0.15) { $gcCpuTasks += $t.Short }
            if ($null -ne $c.JitRatio -and $c.JitRatio -ge 0.20) { $jitCpuTasks += $t.Short }
        }

        $parts = @()
        if ($demL.Count -gt 0) {
            if ($shareL.Count -gt 0) { $parts += '取り分 ' + (Cmp-RangeTxt $shareL 'n2' 'vCPU') } else { $parts += '取り分 不明' }
            $parts += '負荷中95%値 ' + (Cmp-RangeTxt $demL 'n2' 'コア') + $(if ($ratioL.Count -gt 0) { ' (対取り分 ' + (Cmp-RangeTxt $ratioL 'p0') + ')' } else { '' })
            if ($recVcpuL.Count -gt 0) { $parts += '推奨 ' + (Cmp-RangeTxt $recVcpuL 'n2' 'vCPU') }
            if ($waitTasks.Count -gt 0) { $parts += 'CPU待ち ' + $waitTasks.Count + '/' + $nT + ' タスク' }
            if ($apcReqTasks.Count -gt 0) { $parts += 'APC判定: 要 (' + $apcReqTasks.Count + '/' + $nT + ' タスク)' }
            elseif ($apcConsTasks.Count -gt 0) { $parts += 'APC判定: 要検討 (' + $apcConsTasks.Count + '/' + $nT + ' タスク)' }
            elseif ($jvmCpuL.Count -gt 0) { $parts += 'JVM認識CPU ' + (Cmp-RangeTxt $jvmCpuL 'n0') }
            if ($recVcpuL.Count -gt 0) { $compRecVcpuSum += (Cmp-Stat $recVcpuL).Med; $compRecVcpuCnt++ }
        }
        if ($noDataTasks.Count -gt 0) { $parts += 'データ不足 ' + $noDataTasks.Count + '/' + $nT + ' タスク' }
        $resLines.Add('【' + $cLbl + ' (' + $nT + ' タスク)】' + ($parts -join '、'))

        # 問題点
        if ($shortWaitTasks.Count -gt 0) {
            $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'CPU不足'
            $probH.Add($cLbl + ' ' + $shortWaitTasks.Count + '/' + $nT + ' タスクで CPU 不足かつ待ちが発生 (負荷中95%値 ' + (Cmp-RangeTxt $demL 'n2' 'コア') + ' / 対取り分 ' + (Cmp-RangeTxt $ratioL 'p0') + '、待ち: ' + ($waitKinds.ToArray() -join '・') + ')')
        }
        if ($apcReqTasks.Count -gt 0) {
            $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'APC要設定'
            $probH.Add($cLbl + ' ' + $apcReqTasks.Count + '/' + $nT + ' タスクで -XX:ActiveProcessorCount が「要」(JVM 認識 ' + (Cmp-RangeTxt $jvmCpuL 'n0') + ' CPU に対し取り分 ' + (Cmp-RangeTxt $shareL 'n2' 'vCPU') + '。GC・JIT・Undertow スレッド過多による CPU 競合)')
        }
        if ($shortNoWaitTasks.Count -gt 0) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'CPU不足'
            $probM.Add($cLbl + ' ' + $shortNoWaitTasks.Count + '/' + $nT + ' タスクで CPU 使用量が取り分を超過 (負荷中95%値 ' + (Cmp-RangeTxt $demL 'n2' 'コア') + ' / 対取り分 ' + (Cmp-RangeTxt $ratioL 'p0') + ')')
        }
        if ($tightTasks.Count -gt 0) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '余裕少'
            $probM.Add($cLbl + ' ' + $tightTasks.Count + '/' + $nT + ' タスクで CPU 余裕が少ない (負荷中95%値が取り分の 80% 超)')
        }
        if ($waitTasks.Count -gt 0 -and $shortWaitTasks.Count -eq 0) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'CPU待ち'
            $probM.Add($cLbl + ' ' + $waitTasks.Count + '/' + $nT + ' タスクで CPU の待ちを検出 (' + ($waitKinds.ToArray() -join '・') + ')')
        }
        if ($apcConsTasks.Count -gt 0) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'APC要検討'
            $probM.Add($cLbl + ' ' + $apcConsTasks.Count + '/' + $nT + ' タスクで -XX:ActiveProcessorCount が「要検討」(JVM 認識 CPU 数が取り分より少ない)')
        }
        if ($gcCpuTasks.Count -gt 0) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'GC CPU過多'; $anyGcCpu = $true
            $probM.Add($cLbl + ' ' + $gcCpuTasks.Count + '/' + $nT + ' タスクで負荷中 CPU の 15% 以上を GC が消費')
        }
        $shareUniqCnt = @($shareUniq | Select-Object -Unique).Count
        $jvmUniqCnt = @($jvmUniq | Select-Object -Unique).Count
        if ($shareUniqCnt -ge 2 -or $jvmUniqCnt -ge 2) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 '設定不一致'; $anyMismatch = $true
            $mmParts = @()
            if ($shareUniqCnt -ge 2) { $mmParts += '取り分 ' + (Cmp-FmtUniqNums $shareUniq 'n2' 'vCPU') }
            if ($jvmUniqCnt -ge 2) { $mmParts += 'JVM認識CPU ' + (Cmp-FmtUniqNums $jvmUniq 'n0') }
            $probM.Add($cLbl + ' 内でタスク間の CPU 設定・認識が不一致 (' + ($mmParts -join '、') + ')')
        }
        if ($reduceTasks.Count -gt 0 -and $shortWaitTasks.Count + $shortNoWaitTasks.Count + $tightTasks.Count -eq 0) {
            $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '削減余地'
            $probL.Add($cLbl + ' ' + $reduceTasks.Count + '/' + $nT + ' タスクは取り分に対して CPU 使用率が低く削減余地あり (対取り分 ' + (Cmp-RangeTxt $ratioL 'p0') + ')')
        }
        if ($contUnsetTasks.Count -gt 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '設定見直し'; $anyContUnset = $true; $probL.Add($cLbl + ' ' + $contUnsetTasks.Count + '/' + $nT + ' タスクでコンテナ定義の cpu が未指定 (他コンテナとのシェア競合で変動)') }
        if ($unkShareTasks.Count -gt 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '取り分不明'; $probL.Add($cLbl + ' ' + $unkShareTasks.Count + '/' + $nT + ' タスクでコンテナの CPU 取り分が不明 (実測から算出)') }
        if ($apcChkTasks.Count -gt 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 'APC要確認'; $probL.Add($cLbl + ' ' + $apcChkTasks.Count + '/' + $nT + ' タスクで ActiveProcessorCount が要確認/判定不可') }
        if ($jitCpuTasks.Count -gt 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 'ウォームアップ'; $anyJitCpu = $true; $probL.Add($cLbl + ' ' + $jitCpuTasks.Count + '/' + $nT + ' タスクで JIT コンパイルが負荷中 CPU の 20% 以上 (ウォームアップ区間が混入)') }
        if ($noDataTasks.Count -gt 0) { $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 'データ不足'; $probL.Add($cLbl + ' ' + $noDataTasks.Count + '/' + $nT + ' タスクで CPU 使用量データ (cpu_sched.csv 等) が未取得') }

        # コンテナ別 改善提案
        if ($recVcpuL.Count -gt 0) {
            $rvSt = Cmp-Stat $recVcpuL; $ruSt = Cmp-Stat $recUnitsL
            $hasOut = $outByComp.ContainsKey($cLbl)
            $needResize = ($shortWaitTasks.Count + $shortNoWaitTasks.Count + $tightTasks.Count + $unkShareTasks.Count -gt 0)
            $canReduce = (-not $needResize -and $reduceTasks.Count -eq $demL.Count)
            if ($needResize) {
                if ($hasOut -and $rvSt.Max -gt $rvSt.Med + 0.01) {
                    $sImp = '【' + $cLbl + '】特定タスクへの負荷偏りがあるため、まず負荷分散を均一化した上でコンテナ cpu を中央値基準 ' + (N2 $rvSt.Med) + ' vCPU (' + (N0 $ruSt.Med) + ' ユニット) へ調整 (偏り解消前にピークタスク基準で確保する場合は ' + (N2 $rvSt.Max) + ' vCPU / ' + (N0 $ruSt.Max) + ' ユニット)'
                } else {
                    # 取り分が分からないタスクだけのときは、今より多いとは限らないため「引き上げ」とは書かない
                    $verb = $(if ($shortWaitTasks.Count + $shortNoWaitTasks.Count + $tightTasks.Count -gt 0) { 'に引き上げ' } else { 'に設定 (現在の取り分が分からないため、実測の使用量から求めた値)' })
                    $sImp = '【' + $cLbl + '】タスク定義のコンテナ cpu を ' + (N0 $ruSt.Max) + ' ユニット (' + (N2 $rvSt.Max) + ' vCPU) ' + $verb + $(if (-not $hasPairs -and $null -ne $taskRecVcpuMax) { ' (タスク定義は ' + (N2 $taskRecVcpuMax) + ' vCPU 以上)' } else { '' })
                }
                $imps.Add($sImp)
            } elseif ($canReduce) {
                $imps.Add('【' + $cLbl + '】コンテナ cpu を ' + (N0 $ruSt.Max) + ' ユニット (' + (N2 $rvSt.Max) + ' vCPU) への削減を検討 (本番想定ピークが試験負荷を上回る場合はピーク倍率を掛けて判断)')
            }
            # ActiveProcessorCount 提案
            $apcTarget = $null
            if ($apcNewL.Count -gt 0) {
                $apcSt = Cmp-Stat $apcNewL
                $apcTarget = $(if ($hasOut -and $rvSt.Max -gt $rvSt.Med + 0.01) { [int][Math]::Round($apcSt.Med, 0) } else { [int][Math]::Round($apcSt.Max, 0) })
            }
            $needApcMsg = ($apcReqTasks.Count + $apcConsTasks.Count -gt 0) -or ($null -ne $apcTarget -and $jvmCpuL.Count -gt 0 -and (Cmp-Stat $jvmCpuL).Max -gt $apcTarget)
            if ($needApcMsg -and $null -ne $apcTarget) {
                $sApc = '【' + $cLbl + '】PREPEND_JAVA_OPTS に -XX:ActiveProcessorCount=' + $apcTarget + ' を設定 (推奨取り分に合わせて GC・JIT・Undertow スレッド数を適正化'
                if ($shareL.Count -gt 0) {
                    $curApc = [int][Math]::Max(1, [Math]::Floor((Cmp-Stat $shareL).Med + 0.5))
                    if ($curApc -ne $apcTarget) { $sApc += '。現行 cpu のまま対応する場合は -XX:ActiveProcessorCount=' + $curApc }
                }
                if ($apcTarget -eq 1 -and $apcNeedGcG1) { $sApc += '。1 指定時は Serial GC になるため -XX:+UseG1GC を併用' }
                $sApc += ')'
                $imps.Add($sApc)
            }
        }
    }

    # 同一タスク (LOG_ID) に複数コンテナがある場合: タスク合算 CPU vs タスク定義 vCPU を横断チェック
    $pairCpuOver = @(); $pairCpuTight = @(); $pairDemL = NewList; $pairLimL = NewList; $pairRatioL = NewList; $pairRecSumL = NewList
    foreach ($pt in $sg.PairedTasks) {
        $dSum = 0.0; $rSum = 0.0; $tLim = $null; $cnt = 0; $rCnt = 0
        foreach ($t in $pt.Tasks) {
            $c = $(if ($null -ne $t.D.Ana) { $t.D.Ana.Cpu } else { $null })
            if ($null -ne $c -and $null -ne $c.Dem) { $dSum += [double]$c.Dem; $cnt++ }
            if ($null -ne $c -and $null -ne $c.FinalVcpu) { $rSum += [double]$c.FinalVcpu; $rCnt++ }
            if ($null -ne $c -and $null -ne $c.TaskCpu -and ($null -eq $tLim -or [double]$c.TaskCpu -lt $tLim)) { $tLim = [double]$c.TaskCpu }
        }
        if ($cnt -ge 2 -and $null -ne $tLim -and $tLim -gt 0) {
            $r = $dSum / $tLim; $pairDemL.Add($dSum); $pairLimL.Add($tLim); $pairRatioL.Add($r)
            if ($rCnt -ge 2) { $pairRecSumL.Add($rSum) }
            if ($r -gt 1.0) { $pairCpuOver += $pt.Short } elseif ($r -gt 0.8) { $pairCpuTight += $pt.Short }
        }
    }
    if ($pairDemL.Count -gt 0) {
        $pdSt = Cmp-Stat $pairDemL; $plSt = Cmp-Stat $pairLimL; $prSt = Cmp-Stat $pairRatioL
        $resLines.Add('【タスク合算 (同一タスク ' + $pairDemL.Count + ' 件)】負荷中95%値合計 ' + (N2 $pdSt.Max) + '/' + (N2 $plSt.Med) + ' vCPU (' + (P0 $prSt.Max) + ')')
        if ($pairCpuOver.Count -gt 0) {
            $lv = [Math]::Max($lv, 3); Cmp-AddTag $tags 3 'タスクCPU競合'
            $probH.Add('同一タスク内の複数コンテナ合算 CPU がタスク定義 vCPU を超過 (' + $pairCpuOver.Count + ' タスク、最大 ' + (N2 $pdSt.Max) + '/' + (N2 $plSt.Med) + ' vCPU = ' + (P0 $prSt.Max) + '、コンテナ間で CPU 競合)')
            $needTaskVcpu = $(if ($pairRecSumL.Count -gt 0) { (Cmp-Stat $pairRecSumL).Max } else { $pdSt.Max / 0.7 })
            $fg = FgPick $needTaskVcpu
            if ($null -ne $fg) {
                $imps.Add('タスク定義の vCPU を ' + (N2 $fg[0]) + ' vCPU 以上に引き上げ' + (FgPvNote $fg) + ' (フロント＋バック合算推奨 ' + (N2 $needTaskVcpu) + ' vCPU を収容。変更後は ActiveProcessorCount も再確認)')
            } else {
                $imps.Add('該当する Fargate タスク構成なし (フロント＋バック合算推奨 ' + (N2 $needTaskVcpu) + ' vCPU が上限 32 vCPU を超過。タスク分割またはスケールアウトを検討)')
            }
        } elseif ($pairCpuTight.Count -gt 0) {
            $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'タスクCPU余裕少'
            $probM.Add('同一タスク内の複数コンテナ合算 CPU がタスク定義 vCPU の 80% 超 (' + $pairCpuTight.Count + ' タスク、最大 ' + (P0 $prSt.Max) + ')')
            $needTaskVcpu = $(if ($pairRecSumL.Count -gt 0) { (Cmp-Stat $pairRecSumL).Max } else { $pdSt.Max / 0.7 })
            $fg = FgPick $needTaskVcpu
            if ($null -ne $fg) {
                $imps.Add('タスク定義の vCPU を ' + (N2 $fg[0]) + ' vCPU 以上へ見直し' + (FgPvNote $fg) + ' (フロント＋バック合算での CPU 余裕を確保)')
            } else {
                $imps.Add('該当する Fargate タスク構成なし (フロント＋バック合算推奨 ' + (N2 $needTaskVcpu) + ' vCPU が上限 32 vCPU を超過。タスク分割またはスケールアウトを検討)')
            }
        } elseif ($pairRecSumL.Count -gt 0 -and (Cmp-Stat $pairRecSumL).Max -gt $plSt.Med + 0.000001) {
            $needTaskVcpu = (Cmp-Stat $pairRecSumL).Max; $fg = FgPick $needTaskVcpu
            if ($null -ne $fg) {
                $imps.Add('タスク定義の vCPU を ' + (N2 $fg[0]) + ' vCPU 以上に調整' + (FgPvNote $fg) + ' (フロント＋バック合算推奨 ' + (N2 $needTaskVcpu) + ' vCPU を収容)')
            } else {
                $imps.Add('該当する Fargate タスク構成なし (フロント＋バック合算推奨 ' + (N2 $needTaskVcpu) + ' vCPU が上限 32 vCPU を超過。タスク分割またはスケールアウトを検討)')
            }
        }
    } elseif ($sg.CompGroups.Count -ge 2 -and $compRecVcpuCnt -ge 2 -and $imps.Count -gt 0) {
        $fg = FgPick $compRecVcpuSum
        if ($null -ne $fg) {
            $imps.Add('複数コンテナを同一タスク定義で稼働している場合は、各コンテナの推奨合計 (約 ' + (N2 $compRecVcpuSum) + ' vCPU + サイドカー分) 以上となる Fargate サイズ (' + (N2 $fg[0]) + ' vCPU 等' + (FgPvNote $fg) + ') に調整')
        } else {
            $imps.Add('複数コンテナを同一タスク定義で稼働している場合、推奨合計 (約 ' + (N2 $compRecVcpuSum) + ' vCPU) に該当する Fargate タスク構成なし (上限 32 vCPU 超過)。タスク分割またはスケールアウトを検討')
        }
    }

    # タスク間のばらつき
    if ($outs.Count -gt 0) {
        $lv = [Math]::Max($lv, 2); Cmp-AddTag $tags 2 'タスク間偏り'
        $ex = (@($outs | Select-Object -First 3 | ForEach-Object { $_.CompShort + ' ' + $_.Short + ' (' + $_.Metric + ': ' + $_.RatioTxt + ')' }) -join '、')
        $probM.Add('タスク間の CPU 負荷に偏りあり (' + $outs.Count + ' 件: ' + $ex + $(if ($outs.Count -gt 3) { ' ほか' } else { '' }) + ')')
        $imps.Add('負荷分散の確認: ALB の分散設定・Keep-Alive・スティッキーセッション・特定タスクの処理偏りを確認し、タスク間の CPU 負荷を均一化')
    }

    # 共通の改善提案
    if ($anyGcCpu) { $imps.Add('GC CPU 削減優先: GC が CPU を多く消費しているため、先に「JVM ヒープ」の改善提案を実施してから CPU 割り当てを再評価') }
    if ($anyContUnset) { $imps.Add('コンテナ定義に cpu を明示指定し、タスク内の他コンテナとの CPU シェア奪い合いを抑止して性能を安定化') }
    if ($anyJitCpu) { $imps.Add('ウォームアップ除外: JIT コンパイル負荷が混入しているため、ランプアップ後の定常負荷区間を -From / -To で絞って再評価') }
    if ($anyMismatch) { $imps.Add('設定統一: 同一コンテナ内でタスク間の CPU 割り当て・認識 CPU 数が不一致のため、タスク定義・ActiveProcessorCount を統一') }
    if (-not $anyValid) {
        $lv = [Math]::Max($lv, 1); Cmp-AddTag $tags 1 '判定不可'
        if ($imps.Count -eq 0) { $imps.Add('cpu_sched.csv・cpu_env.csv (PERF_COLLECTORS に proc・jcmd) を収集して再評価') }
    } elseif ($imps.Count -eq 0) {
        $imps.Add('現在の CPU 割り当て・ActiveProcessorCount 設定を維持 (本番の想定ピークが試験負荷を上回る場合はピーク比率を掛けて再確認)')
    }

    $allProbs = @($probH.ToArray()) + @($probM.ToArray()) + @($probL.ToArray())
    $probTxt = $(if ($allProbs.Count -gt 0) { '・' + ($allProbs -join "`n・") } else { '重大な問題はありません（全タスク・コンテナで CPU 使用量・CPU の待ち・ActiveProcessorCount が目安内です）。' })
    $impTxt = '・' + ($imps.ToArray() -join "`n・")
    return @('CPU', ($resLines.ToArray() -join "`n"), (Cmp-SevBadge $lv (Cmp-TagText $tags $lv)), $probTxt, $impTxt)
}

# digests = 作成したタスクのブックの値 (Build-Report)、missing = 対象に選んだがブックを作れなかったもの
# sourceNote = 空でないときは、同時作成ではなく出力済みレポートからの再出力 (対象セクションの説明をこの文にする)
function Write-CmpBook($digests, [string]$outPath, [string[]]$missing, [string]$sourceNote = '') {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $cmpDir = Split-Path -Parent $outPath
    [void][IO.Directory]::CreateDirectory($cmpDir)
    Write-Info ('比較サマリーを作成しています (タスク ' + $digests.Count + ' 個)...')
    $DefNames.Clear(); $ChartSecs.Clear(); $script:TMin = $null; $script:TMax = $null
    # ---- タスク (コンテナ: フロント → バック、サービス: intra-web → intra-api → inter-api → sf-api、開始の古い順) ----
    $sorted = @($digests | Sort-Object -Property @{ Expression = { Comp-Rank $_.Who.Comp } }, @{ Expression = { $_.Who.Comp } }, @{ Expression = { Svc-Rank $_.Who.Svc } }, @{ Expression = { $_.Who.Svc } }, @{ Expression = { $_.TMin } }, @{ Expression = { $_.Who.LogId } })
    $shortOf = Short-Ids ([string[]]@($sorted | ForEach-Object { $_.Who.LogId }))
    $allT = New-Object System.Collections.Generic.List[object]
    foreach ($d in $sorted) {
        $w = $d.Who; $sid = [string]$shortOf[$w.LogId]
        $allT.Add([pscustomobject]@{ D = $d; Comp = $w.Comp; Svc = $w.Svc; Id = $w.LogId; Short = $sid; Disp = (Svc-Name $w.Svc) + ' ' + $sid; Start = $d.TMin; End = $d.TMax; V = $d.V; Tx = $d.T })
    }
    # ---- ECS サービス (コンテナ × サービス) と、指標ごとのタスクの統計 ----
    $groups = New-Object System.Collections.Generic.List[object]; $gIx = @{}
    $comps = New-Object System.Collections.Generic.List[object]; $cIx = @{}
    foreach ($t in $allT) {
        $ck = $t.Comp; $gk = $t.Comp + '|' + $t.Svc
        if (-not $cIx.ContainsKey($ck)) {
            $cl = $t.D.Who.CompLabel; if ($cl -eq '') { $cl = 'コンテナ不明' }
            $cIx[$ck] = [pscustomobject]@{ Comp = $t.Comp; Label = $cl; Short = (Comp-Short $t.Comp); Groups = (New-Object System.Collections.Generic.List[object]); Tasks = (New-Object System.Collections.Generic.List[object]); Grid = $null; RowOf = @{}; R1 = 0; R2 = 0 }
            $comps.Add($cIx[$ck])
        }
        if (-not $gIx.ContainsKey($gk)) {
            $gIx[$gk] = [pscustomobject]@{ Comp = $t.Comp; Svc = $t.Svc; Name = (Svc-Name $t.Svc); CompLabel = $cIx[$ck].Label; CompShort = $cIx[$ck].Short; Tasks = (New-Object System.Collections.Generic.List[object]); St = @{}; Sheet = '' }
            $groups.Add($gIx[$gk]); $cIx[$ck].Groups.Add($gIx[$gk])
        }
        $gIx[$gk].Tasks.Add($t); $cIx[$ck].Tasks.Add($t)
    }
    foreach ($g in $groups) {
        foreach ($df in $CmpDefs) {
            $l = NewList; foreach ($t in $g.Tasks) { if ($t.V.ContainsKey($df.Id)) { $l.Add([double]$t.V[$df.Id]) } }
            $g.St[$df.Id] = Cmp-Stat $l
        }
    }
    $used = @{}; foreach ($n in @('サマリー', 'グラフ', 'タスク一覧', '所見一覧', '凡例')) { $used[$n] = 1 }
    $tzTxt = $(if ($UseRecordedTime) { 'コンテナで記録した時刻' } else { 'この PC のタイムゾーン (' + [TimeZoneInfo]::Local.DisplayName + ')' })
    if ($sourceNote -ne '' -and -not [string]::IsNullOrEmpty($script:SummaryTzTxt)) { $tzTxt = $script:SummaryTzTxt }
    $FMIN = 0.5; $FMID = 0.2

    # ---- サービス間比較 (コンテナごと) ----
    foreach ($cp in $comps) {
        $gs = $cp.Groups; $svcN = $gs.Count; $two = ($svcN -ge 2)
        $name = Sheet-Name ('サービス間比較（' + $cp.Short + '）') $used
        $note = $cp.Label + ' の ECS サービスを、サービス内のタスクの平均・中央値で比べます (値の無いタスクは除いて計算。6 行目はサービスのタスク数)。'
        if ($two) { $note += '相対値 = サービスの値 ÷ 基準。基準 = このコンテナの全サービスの値の平均 (タスク数に関係なく、各サービスを同じ重みで扱う)。1.00 = 基準と同じで、1.5 倍以上・0.67 倍以下はグレーに太字、1.2 倍以上・0.83 倍以下は薄いグレーで表示します (値の大きいほうが指標の下限より小さい行は除く)。最大 ÷ 最小 = サービスの中央値の最大 ÷ 最小。' }
        else { $note += 'このコンテナのサービスは 1 つのため、サービス間の相対値はありません。' }
        $overview = Get-ComparisonOverview $cp.Tasks ($cp.Label + 'の ' + $svcN + ' サービス')
        $g = New-Grid $name ('サービス間の比較（' + $cp.Label + '）') $note $T1 $overview
        $nsub = @($gs | ForEach-Object { 'タスク ' + $_.Tasks.Count })
        $snames = [string[]]@($gs | ForEach-Object { $_.Name })
        Grid-Cols $g '指標' @('分類', '指標', '単位') @('', '', '') @(13, 30, 7)
        Grid-Cols $g '平均' $snames $nsub @(10)
        Grid-Cols $g '中央値' $snames $nsub @(10)
        if ($two) {
            Grid-Cols $g '相対値（平均 ÷ 基準）' $snames $nsub @(8.5)
            Grid-Cols $g '相対値（中央値 ÷ 基準）' $snames $nsub @(8.5)
            Grid-Cols $g '基準（サービスの値の平均）・差' @('基準（平均）', '基準（中央値）', '最大 ÷ 最小（中央値）') @('', '', '') @(10, 10, 10)
        }
        $cA = 4; $cM = 4 + $svcN; $cRA = 4 + 2 * $svcN; $cRM = 4 + 3 * $svcN
        $r = $DATA_ROW
        foreach ($df in $CmpDefs) {
            $st = New-Object 'object[]' $svcN; $n = 0
            for ($i = 0; $i -lt $svcN; $i++) { $st[$i] = $gs[$i].St[$df.Id]; if ($null -ne $st[$i]) { $n++ } }
            if ($n -eq 0) { continue }
            $sf = Stat-Fmt $df.Fmt
            $rv = New-Object System.Collections.Generic.List[object]; $rf = New-Object System.Collections.Generic.List[string]
            $rv.Add($df.Cat); $rf.Add('key'); $rv.Add($df.Label); $rf.Add('wrap'); $rv.Add((Unit-Text $df)); $rf.Add('textc')
            foreach ($x in $st) { $rv.Add($(if ($null -ne $x) { [Math]::Round($x.Avg, 4) } else { $null })); $rf.Add($sf) }
            foreach ($x in $st) { $rv.Add($(if ($null -ne $x) { [Math]::Round($x.Med, 4) } else { $null })); $rf.Add($sf) }
            if ($two) {
                $sa = 0.0; $sm = 0.0; $top = 0.0; $mxM = $null; $mnM = $null
                foreach ($x in $st) {
                    if ($null -eq $x) { continue }
                    $sa += $x.Avg; $sm += $x.Med; $top = [Math]::Max($top, [Math]::Max($x.Avg, $x.Med))
                    if ($null -eq $mxM -or $x.Med -gt $mxM) { $mxM = $x.Med }; if ($null -eq $mnM -or $x.Med -lt $mnM) { $mnM = $x.Med }
                }
                $ba = $sa / $n; $bm = $sm / $n
                foreach ($x in $st) { $rv.Add($(if ($null -ne $x -and $ba -gt 0) { [Math]::Round($x.Avg / $ba, 4) } else { $null })); $rf.Add('dec2') }
                foreach ($x in $st) { $rv.Add($(if ($null -ne $x -and $bm -gt 0) { [Math]::Round($x.Med / $bm, 4) } else { $null })); $rf.Add('dec2') }
                $rv.Add([Math]::Round($ba, 4)); $rf.Add($sf); $rv.Add([Math]::Round($bm, 4)); $rf.Add($sf)
                $rv.Add($(if ($n -ge 2 -and $mnM -gt 0) { [Math]::Round($mxM / $mnM, 4) } else { $null })); $rf.Add('dec2')
                if ($n -ge 2 -and $top -ge $df.Floor) {
                    $rng = $COLN[$cRA] + $r + ':' + $COLN[$cRM + $svcN - 1] + $r
                    $g.CF.Add(@($rng, (Dev-Rule ($COLN[$cRA] + $r) '' $FMIN), 1)); $g.CF.Add(@($rng, (Dev-Rule ($COLN[$cRA] + $r) '' $FMID), 2))
                }
            }
            $g.Rows.Add(@{ V = $rv.ToArray(); F = $rf.ToArray() }); $cp.RowOf[$df.Id] = $r; $r++
        }
        $cp.Grid = $g
    }

    # ---- タスク比較 (サービスごと) ----
    $tgrids = New-Object System.Collections.Generic.List[object]
    foreach ($gp in $groups) {
        $nT = $gp.Tasks.Count
        $name = Sheet-Name ('タスク比較（' + $gp.CompShort + '・' + $gp.Name + '）') $used
        $gp.Sheet = $name
        $note = $gp.CompLabel + ' / ' + $gp.Name + ' サービスのタスクを比べます (左から開始の古い順。6 行目はタスク (LOG_ID))。'
        if ($nT -ge 2) { $note += '濃淡はサービスの中央値からの離れ方で、50% 以上 (中央値が 0 のときは 0 以外) はグレーに太字、20% 以上は薄いグレーです (値の大きいほうが指標の下限より小さい行は除く)。ばらつき (CV) = 標準偏差 ÷ 平均。' }
        $note += 'タスクごとの詳しい値は「タスク一覧」のリンクから、タスクごとのブックで確認できます。'
        $overview = Get-ComparisonOverview $gp.Tasks ($gp.CompLabel + 'の「' + $gp.Name + '」')
        $g = New-Grid $name ('タスク間の比較（' + $gp.CompLabel + ' / ' + $gp.Name + ' サービス）') $note $T2 $overview
        Grid-Cols $g '指標' @('分類', '指標', '単位') @('', '', '') @(13, 30, 7)
        Grid-Cols $g 'タスク' ([string[]]@($gp.Tasks | ForEach-Object { $(if ($null -ne $_.Start) { (Dts $_.Start) + "`n" } else { '' }) + $_.Short })) ([string[]]@($gp.Tasks | ForEach-Object { $_.Id })) @(11)
        Grid-Cols $g ('サービス内の統計（タスク ' + $nT + ' 個）') @('平均', '中央値', '最小', '最大', 'ばらつき（CV）') @('', '', '', '', '標準偏差÷平均') @(10, 10, 10, 10, 9)
        $cMed = 3 + $nT + 2
        $r = $DATA_ROW
        # 期間
        foreach ($pp in @(@('開始', 'Start'), @('終了', 'End'))) {
            $rv = @('期間', $pp[0], '－'); foreach ($t in $gp.Tasks) { $rv += $t.($pp[1]) }; $rv += @($null, $null, $null, $null, $null)
            $g.Rows.Add(@{ V = $rv; F = (@('key', 'wrap', 'textc') + @(1..$nT | ForEach-Object { 'dts' }) + @('dts', 'dts', 'dts', 'dts', 'pct')) }); $r++
        }
        $l = NewList; $rv = @('期間', '時間', '分')
        foreach ($t in $gp.Tasks) { if ($null -ne $t.Start -and $null -ne $t.End) { $m = [Math]::Round(($t.End - $t.Start) * 1440, 2); $l.Add($m); $rv += $m } else { $rv += $null } }
        $x = Cmp-Stat $l
        $rv += $(if ($null -ne $x) { @([Math]::Round($x.Avg, 2), [Math]::Round($x.Med, 2), $x.Min, $x.Max, $(if ($null -ne $x.Cv) { [Math]::Round($x.Cv, 4) } else { $null })) } else { @($null, $null, $null, $null, $null) })
        $g.Rows.Add(@{ V = $rv; F = (@('key', 'wrap', 'textc') + @(1..$nT | ForEach-Object { 'dec1' }) + @('dec1', 'dec1', 'dec1', 'dec1', 'pct')) }); $r++
        # 指標
        foreach ($df in $CmpDefs) {
            $x = $gp.St[$df.Id]; if ($null -eq $x) { continue }
            $rv = @($df.Cat, $df.Label, (Unit-Text $df))
            foreach ($t in $gp.Tasks) { $rv += $(if ($t.V.ContainsKey($df.Id)) { [Math]::Round([double]$t.V[$df.Id], 4) } else { $null }) }
            $rv += @([Math]::Round($x.Avg, 4), [Math]::Round($x.Med, 4), [Math]::Round($x.Min, 4), [Math]::Round($x.Max, 4), $(if ($null -ne $x.Cv) { [Math]::Round($x.Cv, 4) } else { $null }))
            $sf = Stat-Fmt $df.Fmt
            $g.Rows.Add(@{ V = $rv; F = (@('key', 'wrap', 'textc') + @(1..$nT | ForEach-Object { $df.Fmt }) + @($sf, $sf, $df.Fmt, $df.Fmt, 'pct')) })
            if ($x.N -ge 2 -and [Math]::Max([Math]::Abs($x.Max), [Math]::Abs($x.Min)) -ge $df.Floor) {
                $rng = $COLN[4] + $r + ':' + $COLN[3 + $nT] + $r; $base = '$' + $COLN[$cMed] + $r
                $g.CF.Add(@($rng, (Dev-Rule ($COLN[4] + $r) $base $FMIN), 1)); $g.CF.Add(@($rng, (Dev-Rule ($COLN[4] + $r) $base $FMID), 2))
            }
            $r++
        }
        # 評価 (タスクのブックの詳細分析・④ の判定)
        foreach ($ev in @(@('cpuv', 'CPU'), @('heapv', 'ヒープ'), @('dsv', 'DB 接続プール'), @('apc', 'ActiveProcessorCount'))) {
            $tx = @($gp.Tasks | ForEach-Object { [string]$_.Tx[$ev[0]] })
            if (@($tx | Where-Object { $_ -ne '' }).Count -eq 0) { continue }
            $rv = @('評価', $ev[1], '－') + @($tx | ForEach-Object { $(if ($_ -ne '') { $_ } else { '－' }) }) + @($null, $null, $null, $null, $null)
            $g.Rows.Add(@{ V = $rv; F = (@('key', 'wrap', 'textc') + @(1..$nT | ForEach-Object { 'wrap' }) + @('text', 'text', 'text', 'text', 'text')) }); $r++
        }
        $tgrids.Add($g)
    }

    # ---- タスク一覧 (全タスク、オートフィルター・タスクのブックへのリンク) ----
    $shL = New-Sheet 'タスク一覧' 'タスク一覧（全サービス・全タスク）' 'タスクごとの値 (期間全体の値。求め方は「凡例」の指標の一覧) です。6 行目は単位です。「ブック」の列のファイル名をクリックすると、タスクごとのブックを開きます。' 4 $T1
    function LCol([string]$id, [string]$cat, [string]$label, [string]$key, [string]$fmt, [double]$w) { $shL.C[$id] = Add-Col $shL $cat $label $key $fmt $w }
    LCol 'comp' '基本' 'コンテナ' '' 'text' 13; LCol 'svc' '基本' 'サービス' '' 'text' 11; LCol 'id' '基本' 'タスク（LOG_ID）' '' 'text' 34; LCol 'disp' '基本' '略称' 'グラフの項目名' 'text' 19
    LCol 'start' '期間' '開始' '' 'dt' 19; LCol 'end' '期間' '終了' '' 'dt' 19; LCol 'min' '期間' '時間' '分' 'dec1' 8
    LCol 'f3' '所見' '■ 要対応' '件' 'int' 8; LCol 'f2' '所見' '▲ 注意' '件' 'int' 8; LCol 'f1' '所見' '● 参考' '件' 'int' 8
    LCol 'cpuv' '評価' 'CPU' '' 'text' 16; LCol 'heapv' '評価' 'ヒープ' '' 'text' 20; LCol 'dsv' '評価' 'DB 接続プール' '' 'text' 28; LCol 'apc' '評価' 'ActiveProcessorCount' '' 'text' 14
    $mdefs = @($CmpDefs | Where-Object { $_.Id -notmatch '^f[123]$' })
    foreach ($df in $mdefs) {
        $has = $false; foreach ($t in $allT) { if ($t.V.ContainsKey($df.Id)) { $has = $true; break } }
        if ($has) { LCol ('m_' + $df.Id) $df.Cat $df.Label (Unit-Text $df) $df.Fmt ([Math]::Max(9, [Math]::Min(14, (Units $df.Label) / 2.4 + 2))) }
    }
    LCol 'file' 'ブック' 'ブック（クリックで開く）' '' 'text' 90
    $hh = 32; foreach ($col in $shL.Cols) { $h = WrapHt $col.Label ($col.W * 0.85); if ($h -gt $hh) { $hh = $h } }
    $links = New-Object System.Collections.Generic.List[object]
    function LSet([string]$id, $v) { if ($shL.C.ContainsKey($id)) { $vals[[int]$shL.C[$id] - 1] = $v } }
    foreach ($t in $allT) {
        $vals = New-Object 'object[]' $shL.Cols.Count
        LSet 'comp' $t.D.Who.CompLabel; LSet 'svc' (Svc-Name $t.Svc); LSet 'id' $t.Id; LSet 'disp' $t.Disp
        LSet 'start' $t.Start; LSet 'end' $t.End
        if ($null -ne $t.Start -and $null -ne $t.End) { LSet 'min' ([Math]::Round(($t.End - $t.Start) * 1440, 2)) }
        foreach ($k in @('f3', 'f2', 'f1')) { if ($t.V.ContainsKey($k)) { LSet $k $t.V[$k] } }
        foreach ($k in @('cpuv', 'heapv', 'dsv', 'apc')) { $s = [string]$t.Tx[$k]; if ($s -ne '') { LSet $k $s } }
        foreach ($df in $mdefs) { if ($t.V.ContainsKey($df.Id)) { LSet ('m_' + $df.Id) ([Math]::Round([double]$t.V[$df.Id], 4)) } }
        LSet 'file' $t.D.File
        # (Excel は %E3%83… のような URL エンコードを戻さずに開こうとして失敗するため、ファイル名はそのまま書く)
        $links.Add(@(($COLN[[int]$shL.C['file']] + ($DATA_ROW + $shL.Rows.Count)), (Get-RelPathFromDir $cmpDir $t.D.Path)))
        Add-Row $shL $vals $t.Comp
    }
    Fix-Ranges $shL
    Add-CF $shL 'f3' 'gt' '0' 0; Add-CF $shL 'f2' 'gt' '0' 1
    $shL | Add-Member -NotePropertyName HeadHt -NotePropertyValue $hh
    $shL | Add-Member -NotePropertyName Links -NotePropertyValue $links
    foreach ($cp in $comps) { foreach ($gr in $shL.Groups) { if ($gr.Key -eq $cp.Comp) { $cp.R1 = $gr.R1; $cp.R2 = $gr.R2 } } }

    # ---- グラフ (サービス間: 平均・中央値、タスク間: 全タスク) ----
    foreach ($cp in $comps) {
        $gs = $cp.Groups; $svcN = $gs.Count; $gn = $cp.Grid.Name; $gnEsc = $gn.Replace("'", "''")
        if ($svcN -ge 2) {
            Add-ChartSection ('サービス間の比較（' + $cp.Label + '）: サービス内のタスクの平均・中央値')
            $svcCpuComboDone = $false
            foreach ($df in $CmpDefs) {
                if (-not $svcCpuComboDone -and $df.Cat -eq 'CPU') {
                    $svcCpuComboDone = $true
                    $comboDefs = @(@('cpu95', '使用量（95% 値）'), @('share', '取り分 (vCPU)'), @('reccpu', '推奨コア数'))
                    $cSers = @()
                    foreach ($cd in $comboDefs) {
                        $cid = [string]$cd[0]
                        if (-not $cp.RowOf.ContainsKey($cid)) { continue }
                        $cr = [int]$cp.RowOf[$cid]
                        $cVals = @()
                        foreach ($gp in $gs) { $cx = $gp.St[$cid]; if ($null -ne $cx) { $cVals += [Math]::Round($cx.Med, 4) } }
                        if ($cVals.Count -eq 0) { continue }
                        $cm = 0.0; $cInt = $true
                        foreach ($cv in $cVals) { if ($cv -gt $cm) { $cm = $cv }; if ([Math]::Abs($cv - [Math]::Round($cv)) -gt 0.000001) { $cInt = $false } }
                        $cSers += [pscustomobject]@{ N = [string]$cd[1]; Ref = ("'" + $gnEsc + "'!`$" + $COLN[4 + $svcN] + '$' + $cr + ':$' + $COLN[3 + 2 * $svcN] + '$' + $cr); M = $cm; I = $cInt }
                    }
                    if ($cSers.Count -ge 2) {
                        $sParts = @()
                        foreach ($gp in $gs) {
                            $items = @()
                            if ($null -ne $gp.St['cpu95']) { $items += '95% 値 ' + (N2 $gp.St['cpu95'].Med) }
                            if ($null -ne $gp.St['share']) { $items += '取り分 ' + (N2 $gp.St['share'].Med) }
                            if ($null -ne $gp.St['reccpu']) { $items += '推奨 ' + (N2 $gp.St['reccpu'].Med) }
                            if ($items.Count -gt 0) { $sParts += $gp.Name + ' (' + ($items -join ' / ') + ')' }
                        }
                        $cDesc = '各サービスの中央値 (コア / vCPU) を並べて比較します。' + ($sParts -join '、') + '。使用量が取り分を超えるサービスは CPU 不足の可能性があります。'
                        Add-BarChart 'CPU 比較（中央値：使用量 95% 値・取り分・推奨コア数）' 'コア / vCPU' 'dec2' $cSers ("'" + $gnEsc + "'!`$" + $COLN[4] + '$5:$' + $COLN[3 + $svcN] + '$5') $cDesc '' ($svcN -le 8)
                    }
                }
                if ($df.Chart -lt 1 -or -not $cp.RowOf.ContainsKey($df.Id)) { continue }
                $r = [int]$cp.RowOf[$df.Id]
                $avg = @(); $med = @(); $parts = @(); $spread = @(); $pm = New-Object System.Collections.Generic.List[object]
                foreach ($gp in $gs) {
                    $x = $gp.St[$df.Id]; if ($null -eq $x) { continue }
                    # シートのセルに書き出した丸め後の値 (小数 4 桁) で Y 軸の範囲を決める
                    $avg += [Math]::Round($x.Avg, 4); $med += [Math]::Round($x.Med, 4); $parts += $gp.Name + ' ' + (CmpTxt $x.Med $df.Fmt); $pm.Add(@($gp.Name, $x.Med))
                    if ([Math]::Max($x.Avg, $x.Med) -ge $df.Floor -and $x.Med -ne 0 -and [Math]::Abs($x.Avg / $x.Med - 1) -ge $FMID) { $spread += $gp.Name }
                }
                $hl = Hi-Lo $pm
                $isInt = { param($a) foreach ($v in $a) { if ([Math]::Abs($v - [Math]::Round($v)) -gt 0.000001) { return $false } }; return $true }
                $mx = { param($a) $m = 0.0; foreach ($v in $a) { if ($v -gt $m) { $m = $v } }; return $m }
                $ser = @(
                    [pscustomobject]@{ N = '平均'; Ref = ("'" + $gnEsc + "'!`$" + $COLN[4] + '$' + $r + ':$' + $COLN[3 + $svcN] + '$' + $r); M = (& $mx $avg); I = (& $isInt $avg) },
                    [pscustomobject]@{ N = '中央値'; Ref = ("'" + $gnEsc + "'!`$" + $COLN[4 + $svcN] + '$' + $r + ':$' + $COLN[3 + 2 * $svcN] + '$' + $r); M = (& $mx $med); I = (& $isInt $med) }
                )
                $desc = '中央値は ' + ($parts -join '・') + $(if ((Unit-Text $df) -ne '－' -and $df.Fmt -ne 'pct') { ' (' + (Unit-Text $df) + ')' } else { '' }) + '。'
                if ($med.Count -ge 2) {
                    if ($hl.Max -lt $df.Floor) { $desc += 'どのサービスも小さい値で、差はほとんどありません。' }
                    elseif ($hl.Same) { $desc += 'どのサービスも同じ値です。' }
                    elseif ($hl.Min -gt 0) { $desc += '最も高い ' + $hl.Hi + ' は、最も低い ' + $hl.Lo + ' の ' + (F2 ($hl.Max / $hl.Min)) + ' 倍です。' }
                    else { $desc += '最も高いのは ' + $hl.Hi + '、最も低いのは ' + $hl.Lo + ' (0) です。' }
                }
                if ($spread.Count -gt 0) { $desc += ($spread -join '・') + ' は平均と中央値の差が 20% 以上あり、タスクによるばらつきがあります (「タスク比較」シート)。' }
                Add-BarChart $df.Label $(if ($df.Fmt -eq 'pct') { '' } else { Unit-Text $df }) $df.Fmt $ser ("'" + $gnEsc + "'!`$" + $COLN[4] + '$5:$' + $COLN[3 + $svcN] + '$5') $desc '' $true
            }
        }
        $nCT = $cp.Tasks.Count
        if ($nCT -ge 2 -and $cp.R1 -ge $DATA_ROW -and $cp.R2 -ge $cp.R1) {
            Add-ChartSection ('タスク間の比較（' + $cp.Label + '）: 全タスク (サービスごと、開始の古い順)')
            $tskCpuComboDone = $false
            foreach ($df in $CmpDefs) {
                if (-not $tskCpuComboDone -and $df.Cat -eq 'CPU') {
                    $tskCpuComboDone = $true
                    $comboDefs = @(@('cpu95', '使用量（95% 値）'), @('share', '取り分 (vCPU)'), @('reccpu', '推奨コア数'))
                    $tSers = @(); $dc0 = [int]$shL.C['disp']
                    foreach ($cd in $comboDefs) {
                        $cid = [string]$cd[0]
                        if (-not $shL.C.ContainsKey('m_' + $cid)) { continue }
                        $tVals = @()
                        foreach ($t in $cp.Tasks) { if ($t.V.ContainsKey($cid)) { $tVals += [Math]::Round([double]$t.V[$cid], 4) } }
                        if ($tVals.Count -eq 0) { continue }
                        $tm = 0.0; $tInt = $true
                        foreach ($tv in $tVals) { if ($tv -gt $tm) { $tm = $tv }; if ([Math]::Abs($tv - [Math]::Round($tv)) -gt 0.000001) { $tInt = $false } }
                        $mc0 = [int]$shL.C['m_' + $cid]
                        $tSers += [pscustomobject]@{ N = [string]$cd[1]; Ref = ("'タスク一覧'!`$" + $COLN[$mc0] + '$' + $cp.R1 + ':$' + $COLN[$mc0] + '$' + $cp.R2); M = $tm; I = $tInt }
                    }
                    if ($tSers.Count -ge 2) {
                        $overCnt = 0; $pairCnt = 0
                        foreach ($t in $cp.Tasks) {
                            if ($t.V.ContainsKey('cpu95') -and $t.V.ContainsKey('share') -and [double]$t.V['share'] -gt 0) {
                                $pairCnt++
                                if ([double]$t.V['cpu95'] -gt [double]$t.V['share']) { $overCnt++ }
                            }
                        }
                        $tDesc = 'タスク ' + $nCT + ' 個について、CPU 使用量 (95% 値)・取り分 (vCPU)・推奨コア数を並べて比較します。'
                        if ($pairCnt -gt 0) { $tDesc += $(if ($overCnt -gt 0) { '95% 値が取り分を超えたタスクは ' + $overCnt + ' / ' + $pairCnt + ' 個です。' } else { '全 ' + $pairCnt + ' 個で 95% 値が取り分以内です。' }) }
                        Add-BarChart 'CPU 比較（使用量 95% 値・取り分・推奨コア数）' 'コア / vCPU' 'dec2' $tSers ("'タスク一覧'!`$" + $COLN[$dc0] + '$' + $cp.R1 + ':$' + $COLN[$dc0] + '$' + $cp.R2) $tDesc $(if ($nCT -gt 4) { '-2700000' } else { '' }) ($nCT -le 8)
                    }
                }
                if ($df.Chart -lt 2 -or -not $shL.C.ContainsKey('m_' + $df.Id)) { continue }
                $vals = @(); $far = @(); $pv = New-Object System.Collections.Generic.List[object]
                # 棒の色: サービスごとに濃いグレー・薄いグレーを交互に (同じサービスのタスクが同じ色)
                $pts = @(); $si = -1; $prev = $null
                foreach ($t in $cp.Tasks) { if ($t.Svc -ne $prev) { $si++; $prev = $t.Svc }; $pts += $(if ($si % 2 -eq 0) { '595959' } else { 'BFBFBF' }) }
                foreach ($t in $cp.Tasks) {
                    if (-not $t.V.ContainsKey($df.Id)) { continue }
                    $v = [double]$t.V[$df.Id]; $vals += [Math]::Round($v, 4); $pv.Add(@($t.Disp, $v))
                    $x = $gIx[$t.Comp + '|' + $t.Svc].St[$df.Id]
                    if ($null -ne $x -and $x.N -ge 2 -and [Math]::Max($v, $x.Med) -ge $df.Floor) {
                        if ($x.Med -eq 0 -and $v -ne 0) { $far += $t.Disp + ' (中央値 0)' }
                        elseif ($x.Med -ne 0 -and [Math]::Abs($v / $x.Med - 1) -ge $FMIN) { $far += $t.Disp + ' (中央値の ' + (F2 ($v / $x.Med)) + ' 倍)' }
                    }
                }
                if ($vals.Count -eq 0) { continue }
                $mc = [int]$shL.C['m_' + $df.Id]; $dc = [int]$shL.C['disp']
                $m = 0.0; $allI = $true; foreach ($v in $vals) { if ($v -gt $m) { $m = $v }; if ([Math]::Abs($v - [Math]::Round($v)) -gt 0.000001) { $allI = $false } }
                $ser = @([pscustomobject]@{ N = $df.Label; Ref = ("'タスク一覧'!`$" + $COLN[$mc] + '$' + $cp.R1 + ':$' + $COLN[$mc] + '$' + $cp.R2); M = $m; I = $allI; Pts = $pts })
                $hl = Hi-Lo $pv
                if ($hl.Same) { $desc = 'タスク ' + $vals.Count + ' 個。すべて同じ値 (' + (CmpTxt $hl.Max $df.Fmt) + ') です。' }
                else { $desc = 'タスク ' + $vals.Count + ' 個。最も高いのは ' + $hl.Hi + ' (' + (CmpTxt $hl.Max $df.Fmt) + ')、最も低いのは ' + $hl.Lo + ' (' + (CmpTxt $hl.Min $df.Fmt) + ') です。' }
                if ($far.Count -gt 0) { $desc += 'サービスの中央値から 50% 以上離れたタスク: ' + (@($far | Select-Object -First 5) -join '、') + $(if ($far.Count -gt 5) { ' ほか ' + ($far.Count - 5) + ' 個' } else { '' }) + '。' }
                else { $desc += 'サービスの中央値から 50% 以上離れたタスクはありません。' }
                Add-BarChart $df.Label $(if ($df.Fmt -eq 'pct') { '' } else { Unit-Text $df }) $df.Fmt $ser ("'タスク一覧'!`$" + $COLN[$dc] + '$' + $cp.R1 + ':$' + $COLN[$dc] + '$' + $cp.R2) $desc $(if ($nCT -gt 4) { '-2700000' } else { '' }) ($nCT -le 12)
            }
        }
    }
    $chartN = 0; foreach ($cs in $ChartSecs) { $chartN += $cs.Charts.Count }

    # ---- 所見一覧 (■ 要対応・▲ 注意、サービスごと) ----
    $secF = New-Object System.Collections.Generic.List[object]
    foreach ($gp in $groups) {
        $sec = New-Sec ($gp.CompLabel + ' / ' + $gp.Name + ' サービス') '' @('タスク', '開始', '重要度', '分類', '内容') @('text', 'dts', 'sevl', 'bold', 'wrap+')
        foreach ($t in $gp.Tasks) {
            foreach ($f in $t.D.Find) {
                $lv = [int]$f[0]
                Sec-Add $sec @($t.Short, $t.Start, (V2 $(if ($lv -ge 3) { '■ 要対応' } else { '▲ 注意' }) $(if ($lv -ge 3) { 'sevh' } else { 'sevm' })), [string]$f[1], [string]$f[2])
            }
        }
        if ($sec.Rows.Count -eq 0) { Sec-Add $sec @('（■ 要対応・▲ 注意 の所見はありません）') }
        $secF.Add($sec)
    }

    # ---- サマリー ----
    $secS = New-Object System.Collections.Generic.List[object]
    if ($sourceNote -ne '') {
        $note = $sourceNote
    } else {
        $note = 'このとき作成したタスクごとのブック (' + $allT.Count + ' 個) が対象です'
        if ($SvcSel.Count -gt 0) { $note += ' (-Service ' + ($SvcSel -join ',') + ': 指定した ECS サービスのタスクだけ)' }
        if ($LatestPerService -gt 0) { $note += ' (-LatestPerService ' + $LatestPerService + ': サービスごとに最終日時 (cpu_sched.csv 最終行) の新しいものから ' + $LatestPerService + ' 個)' }
        $note += '。タスクごとに期間全体の値を 1 つずつ求め (求め方は「凡例」の指標の一覧)、フロントコンテナとバックコンテナは別々に比べます。'
    }
    if ($missing.Count -gt 0) { $note += 'ブックを作れなかった ' + $missing.Count + ' 個 (' + ($missing -join '・') + ') は含みません。' }
    $sec = New-Sec '対象（ECS サービスごとのタスク）' $note @('コンテナ', 'サービス', 'タスク数', '期間（最初の開始 ～ 最後の終了）', '所見のあるタスク', '評価（タスク数。タスクのブックの詳細分析）') @('key', 'bold', 'int', 'wrap+1', 'text+1', 'wrap')
    foreach ($gp in $groups) {
        $a = $null; $b = $null; $n3 = 0; $n2 = 0
        foreach ($t in $gp.Tasks) {
            if ($null -ne $t.Start -and ($null -eq $a -or $t.Start -lt $a)) { $a = $t.Start }; if ($null -ne $t.End -and ($null -eq $b -or $t.End -gt $b)) { $b = $t.End }
            if ($t.V['f3'] -gt 0) { $n3++ }; if ($t.V['f2'] -gt 0) { $n2++ }
        }
        $ev = @()
        foreach ($e in @(@('cpuv', 'CPU'), @('heapv', 'ヒープ'), @('dsv', 'DB'))) {
            $cnt = [ordered]@{}
            foreach ($t in $gp.Tasks) { $s = [string]$t.Tx[$e[0]]; if ($s -eq '') { continue }; if ($cnt.Contains($s)) { $cnt[$s]++ } else { $cnt[$s] = 1 } }
            # 評価の文 (DB はデータソースごとの評価を「・」でつないだもの) と、その評価だったタスクの数。
            # 以前は「ExampleDS: 適正・ExampleXADS: 不足 2」のように、件数がどの評価の数か読み取りにくかった
            if ($cnt.Count -gt 0) { $ev += $e[1] + ': ' + (@($cnt.Keys | ForEach-Object { $_ + '（' + $cnt[$_] + ' タスク）' }) -join '、') }
        }
        Sec-Add $sec @($gp.CompLabel, $gp.Name, $gp.Tasks.Count, (Period-Text $a $b), $(if ($n3 + $n2 -gt 0) { '■ 要対応 ' + $n3 + '・▲ 注意 ' + $n2 } else { 'なし' }), $(if ($ev.Count -gt 0) { $ev -join "`n" } else { '－' }))
    }
    $secS.Add($sec)
    # ECS サービス単位の横断評価 (含まれる全タスク・コンテナの JVM ヒープ・DB 接続プール・CPU)
    $defById = @{}; foreach ($df in $CmpDefs) { $defById[$df.Id] = $df }
    $svcMap = @{}
    foreach ($gp in $groups) {
        $sk = [string]$gp.Svc
        if (-not $svcMap.ContainsKey($sk)) {
            $svcMap[$sk] = [pscustomobject]@{ Svc = $sk; Name = $gp.Name; CompGroups = (New-Object System.Collections.Generic.List[object]); Tasks = (New-Object System.Collections.Generic.List[object]); PairedTasks = (New-Object System.Collections.Generic.List[object]) }
        }
        $svcMap[$sk].CompGroups.Add($gp)
        foreach ($t in $gp.Tasks) { $svcMap[$sk].Tasks.Add($t) }
    }
    $svcGroups = @($svcMap.Values | Sort-Object -Property @{ Expression = { Svc-Rank $_.Svc } }, @{ Expression = { $_.Svc } })
    $crossAlerts = New-Object System.Collections.Generic.List[string]
    $crossBy = [ordered]@{}
    $svcIdx = 0
    foreach ($sg in $svcGroups) {
        $svcIdx++
        # 同一タスク (安定した LOG_ID を持つもの) に複数コンテナが含まれるペアを抽出 (タスク合算の CPU・メモリ確認用)
        $byTid = [ordered]@{}
        foreach ($t in $sg.Tasks) {
            $hasStab = $true
            if ($null -ne $t.D.Who -and $t.D.Who.PSObject.Properties['HasStableId']) { $hasStab = [bool]$t.D.Who.HasStableId }
            if (-not $hasStab -or [string]::IsNullOrWhiteSpace($t.Id) -or $t.Id -in @('perf', 'current')) { continue }
            if (-not $byTid.Contains($t.Id)) { $byTid[$t.Id] = [pscustomobject]@{ Id = $t.Id; Short = $t.Short; Tasks = (New-Object System.Collections.Generic.List[object]) } }
            $byTid[$t.Id].Tasks.Add($t)
        }
        foreach ($pt in $byTid.Values) {
            $cCnt = @($pt.Tasks | ForEach-Object { $_.Comp } | Select-Object -Unique).Count
            if ($cCnt -ge 2) { $sg.PairedTasks.Add($pt) }
        }
        $a = $null; $b = $null
        foreach ($t in $sg.Tasks) {
            if ($null -ne $t.Start -and ($null -eq $a -or $t.Start -lt $a)) { $a = $t.Start }
            if ($null -ne $t.End -and ($null -eq $b -or $t.End -gt $b)) { $b = $t.End }
        }
        $compParts = @($sg.CompGroups | ForEach-Object { $_.CompShort + ' ' + $_.Tasks.Count + ' タスク' })
        $svcTitleName = $(if ($sg.Svc -eq '') { $sg.Name } else { $sg.Name + ' サービス' })
        $secTitle = 'ECS サービス横断評価：' + $svcTitleName + '（' + ($compParts -join '・') + '）'
        $secNote = '対象: ' + ($compParts -join '、') + $(if ($sg.PairedTasks.Count -gt 0) { '（うち同一タスクで複数コンテナあり ' + $sg.PairedTasks.Count + ' 件）' } else { '' }) + $(if ($null -ne $a -and $null -ne $b) { '　期間: ' + (Period-Text $a $b) } else { '' }) + '。'
        if ($svcIdx -eq 1) {
            $secNote += 'この ECS サービスに含まれる全タスク・コンテナの JVM ヒープ・DB 接続プール・CPU を横断的に確認し、評価（■ 要対応 / ▲ 注意 / ● 参考 / ○ 適正）・問題点・改善提案をまとめています。コンテナ間の競合（同一タスク合算の CPU・メモリ）・サービス全体の DB 接続総数・タスク間の偏り・設定不一致も確認しています。'
        }
        $sec = New-Sec $secTitle $secNote @('観点', '横断確認結果（タスク・コンテナ）', '評価', '問題点', '改善提案') @('key', 'wrap', 'sevl', 'wrap+2', 'wrap+')
        # (評価の結果は、サマリーの先頭の「概要（要旨）・雑感」でも使う)
        $evH = Eval-SvcHeap $sg $defById $FMIN; $evD = Eval-SvcDb $sg $defById $FMIN; $evC = Eval-SvcCpu $sg $defById $FMIN
        Sec-Add $sec $evH; Sec-Add $sec $evD; Sec-Add $sec $evC
        $urgent = @($evH, $evD, $evC | Where-Object { $_[2].Level -ge 3 } | ForEach-Object { $_[0] })
        if ($urgent.Count -gt 0) { $crossAlerts.Add($sg.Name + '（' + ($urgent -join '・') + '）') }
        foreach ($row in @($evH, $evD, $evC)) {
            $lvX = [int]$row[2].Level
            if ($lvX -lt 2) { continue }
            if (-not $crossBy.Contains($sg.Name)) { $crossBy[$sg.Name] = New-Object System.Collections.Generic.List[string] }
            $aspect = [string]$row[0]
            $particle = $(if ($aspect -match '[A-Za-z0-9]$') { ' が' } else { 'が' })
            [void]$crossBy[$sg.Name].Add($aspect + $particle + $(if ($lvX -ge 3) { '要対応' } else { '注意' }))
        }
        $secS.Add($sec)
    }
    $overview = Get-ComparisonOverview $allT ($svcGroups.Count.ToString() + ' サービス')
    if ($crossBy.Count -gt 0) {
        $bits = @($crossBy.Keys | ForEach-Object { $_ + ' は ' + ($crossBy[$_].ToArray() -join '、') + 'です。' })
        $overview.Impression += "`n" + 'サービスを横断した評価は、次のとおりです。' + "`n" + ($bits -join "`n") + "`n" + '問題点と改善提案は、下の「ECS サービス横断評価」にまとめています。'
    }
    $sec = New-Sec '概要（要旨）・雑感' '' @() @('key', 'wrap+')
    Sec-Add $sec @('要旨', $overview.Key)
    Sec-Add $sec @('雑感', $overview.Impression)
    Sec-Add $sec @('指標別の該当数', ($overview.Coverage + "`n" + '分母は、各指標を取得できた個別レポートの件数です。値の無いレポートは分母に入れていません。'))
    if ($crossAlerts.Count -gt 0) { Sec-Add $sec @('横断評価で要対応', ($crossAlerts.ToArray() -join '、')) }
    $secS.Insert(0, $sec)
    # サービス間の主な差 (中央値で 1.25 倍以上)
    foreach ($cp in $comps) {
        if ($cp.Groups.Count -lt 2) { continue }
        $sec = New-Sec ('サービス間の主な差（' + $cp.Label + '、中央値で比較）') ('各サービスのタスクの中央値を比べ、最も高いサービスと最も低いサービスの差 (最大 ÷ 最小) が 1.25 倍以上の指標を、差の大きい順に載せます (値の大きいほうが指標の下限より小さいものは除く)。基準 = 全サービスの中央値の平均。平均での比較とすべての指標は「' + $cp.Grid.Name + '」シート、グラフは「グラフ」シートです。') @('分類', '指標（単位）', '最も高い', '中央値', '最も低い', '中央値', '最大 ÷ 最小', '読み取れること') @('key', 'wrap', 'bold', 'dec2', 'text', 'dec2', 'dec2b', 'wrap')
        $items = New-Object System.Collections.Generic.List[object]; $k = 0
        foreach ($df in $CmpDefs) {
            $k++
            $sm = 0.0; $pm = New-Object System.Collections.Generic.List[object]; $pa = New-Object System.Collections.Generic.List[object]
            foreach ($gp in $cp.Groups) {
                $x = $gp.St[$df.Id]; if ($null -eq $x) { continue }
                $sm += $x.Med; $pm.Add(@($gp.Name, $x.Med)); $pa.Add(@($gp.Name, $x.Avg))
            }
            if ($pm.Count -lt 2) { continue }
            $hl = Hi-Lo $pm; $hla = Hi-Lo $pa
            if ($hl.Max -lt $df.Floor) { continue }
            $sp = $(if ($hl.Min -gt 0) { $hl.Max / $hl.Min } else { [double]::PositiveInfinity })
            if ($sp -lt 1.25) { continue }
            $bm = $sm / $pm.Count
            $txt = $hl.Hi + ' は基準の ' + (F2 ($hl.Max / $bm)) + ' 倍、' + $hl.Lo + ' は ' + (F2 ($hl.Min / $bm)) + ' 倍です。'
            if ($hla.Hi -ne $hl.Hi -or $hla.Lo -ne $hl.Lo) { $txt += '平均で比べると、最も高いのは ' + $hla.Hi + '・最も低いのは ' + $hla.Lo + ' です (タスクによるばらつきの影響)。' }
            $sf = Stat-Fmt $df.Fmt
            $items.Add([pscustomobject]@{ Sp = $sp; K = $k; Row = @($df.Cat, ($df.Label + $(if ((Unit-Text $df) -ne '－') { '（' + (Unit-Text $df) + '）' } else { '' })), $hl.Hi, (V2 ([Math]::Round($hl.Max, 4)) $sf), $hl.Lo, (V2 ([Math]::Round($hl.Min, 4)) $sf), $(if ([double]::IsInfinity($sp)) { V2 '－（最小 0）' 'bold' } else { [Math]::Round($sp, 4) }), $txt) })
        }
        foreach ($it in @($items | Sort-Object -Property @{ Expression = { $_.Sp }; Descending = $true }, @{ Expression = { $_.K } })) { Sec-Add $sec $it.Row }
        if ($items.Count -eq 0) { Sec-Add $sec @('－', '（中央値で 1.25 倍以上の差がある指標はありません）') }
        $secS.Add($sec)
    }
    # タスク間のばらつき (サービスの中央値から 50% 以上離れたタスク)
    $items = New-Object System.Collections.Generic.List[object]; $k = 0
    foreach ($gp in $groups) {
        if ($gp.Tasks.Count -lt 2) { continue }
        foreach ($df in $CmpDefs) {
            $x = $gp.St[$df.Id]; if ($null -eq $x -or $x.N -lt 2) { continue }
            foreach ($t in $gp.Tasks) {
                if (-not $t.V.ContainsKey($df.Id)) { continue }
                $v = [double]$t.V[$df.Id]; $k++
                if ([Math]::Max($v, $x.Med) -lt $df.Floor) { continue }
                $dv = $(if ($x.Med -eq 0) { $(if ($v -ne 0) { [double]::PositiveInfinity } else { 0.0 }) } else { [Math]::Round([Math]::Abs($v / $x.Med - 1), 4) })
                if ($dv -lt $FMIN) { continue }
                $pos = $(if ($v -ge $x.Max) { 'サービスの ' + $x.N + ' タスクで最も高い値です。' } elseif ($v -le $x.Min) { 'サービスの ' + $x.N + ' タスクで最も低い値です。' } else { '' })
                $sf = Stat-Fmt $df.Fmt
                $items.Add([pscustomobject]@{ Dv = $dv; K = $k; Row = @(($gp.CompShort + ' ' + $gp.Name), ($df.Label + $(if ((Unit-Text $df) -ne '－') { '（' + (Unit-Text $df) + '）' } else { '' })), $t.Short, (V2 ([Math]::Round($v, 4)) $df.Fmt), (V2 ([Math]::Round($x.Med, 4)) $sf), $(if ($x.Med -ne 0) { [Math]::Round($v / $x.Med, 4) } else { V2 '－（中央値 0）' 'bold' }), $(if ($null -ne $x.Cv) { [Math]::Round($x.Cv, 4) } else { $null }), ('開始 ' + $(if ($null -ne $t.Start) { Dts $t.Start } else { '不明' }) + '。' + $pos)) })
            }
        }
    }
    $sec = New-Sec 'タスク間のばらつき（サービス内、中央値から 50% 以上離れたタスク）' 'サービス内のタスクの値をそのサービスの中央値と比べ、50% 以上離れたもの (中央値が 0 のときは 0 以外の値) を、離れ方の大きい順に最大 40 件載せます (タスクが 2 個以上のサービス。値の大きいほうが指標の下限より小さいものは除く)。すべての指標の値は各「タスク比較」シート (濃淡で表示) です。' @('サービス', '指標（単位）', 'タスク', '値', '中央値', '中央値比', 'ばらつき（CV）', '読み取れること') @('key', 'wrap', 'text', 'dec2', 'dec2', 'dec2b', 'pct', 'wrap')
    $sortedItems = @($items | Sort-Object -Property @{ Expression = { $_.Dv }; Descending = $true }, @{ Expression = { $_.K } })
    foreach ($it in @($sortedItems | Select-Object -First 40)) { Sec-Add $sec $it.Row }
    if ($items.Count -gt 40) { Sec-Add $sec @('－', ('（ほか ' + ($items.Count - 40) + ' 件。各「タスク比較」シートを参照してください）')) }
    if ($items.Count -eq 0) { Sec-Add $sec @('－', '（サービスの中央値から 50% 以上離れたタスクはありません）') }
    $secS.Add($sec)
    # 所見のあるタスク
    $sec = New-Sec '要対応・注意の所見があるタスク' '件数の多い順。すべての所見は「所見一覧」シート、詳しい根拠はタスクごとのブックのサマリーです。' @('サービス', 'タスク', '開始', '■ 要対応', '▲ 注意', '主な所見（重要度の高いもの 1 件）') @('key', 'text', 'dts', 'int', 'int', 'wrap+')
    $ft = @($allT | Where-Object { $_.V['f3'] + $_.V['f2'] -gt 0 } | Sort-Object -Property @{ Expression = { $_.V['f3'] }; Descending = $true }, @{ Expression = { $_.V['f2'] }; Descending = $true }, @{ Expression = { Comp-Rank $_.Comp } }, @{ Expression = { Svc-Rank $_.Svc } }, @{ Expression = { $_.Start } })
    foreach ($t in $ft) {
        $f0 = $(if ($t.D.Find.Count -gt 0) { '[' + $t.D.Find[0][1] + '] ' + $t.D.Find[0][2] } else { '' })
        Sec-Add $sec @(((Comp-Short $t.Comp) + ' ' + (Svc-Name $t.Svc)), $t.Short, $t.Start, (V2 $t.V['f3'] $(if ($t.V['f3'] -gt 0) { 'intb' } else { 'int' })), $t.V['f2'], $f0)
    }
    if ($ft.Count -eq 0) { Sec-Add $sec @('－', '（■ 要対応・▲ 注意 の所見はありません）') }
    $secS.Add($sec)

    # ---- 凡例 ----
    $book = New-Object System.Collections.Generic.List[object]
    function CBook([string]$name, [string]$kind, $obj, [string]$desc) { $book.Add([pscustomobject]@{ Name = $name; Kind = $kind; Obj = $obj; Desc = $desc; Hidden = $false }) }
    CBook 'サマリー' 'csum' $null '概要（要旨）・雑感・対象 (サービスごとのタスク数・期間・所見・評価)・ECS サービス横断評価 (サービス単位で全タスク・コンテナの JVM ヒープ・DB 接続プール・CPU を横断確認した評価・問題点・改善提案)・サービス間の主な差 (中央値)・タスク間のばらつき・所見のあるタスク'
    if ($chartN -gt 0) { CBook 'グラフ' 'charts' $null ('サービス間 (タスクの平均・中央値) とタスク間の棒グラフ ' + $chartN + ' 個と、各グラフの下の概況') }
    foreach ($cp in $comps) { CBook $cp.Grid.Name 'grid' $cp.Grid ($cp.Label + ' の概要（要旨）・雑感と、ECS サービス別のタスクの平均・中央値' + $(if ($cp.Groups.Count -ge 2) { '・相対値 (÷ 基準)・最大 ÷ 最小' } else { '' })) }
    for ($i = 0; $i -lt $groups.Count; $i++) { CBook $groups[$i].Sheet 'grid' $tgrids[$i] ($groups[$i].CompLabel + ' / ' + $groups[$i].Name + ' の概要（要旨）・雑感と、タスクごとの値と、サービス内の平均・中央値・最小・最大・ばらつき (中央値から離れた値を濃淡で表示)') }
    CBook 'タスク一覧' 'table' $shL '全タスクの値・所見の件数・評価と、タスクごとのブックへのリンク (オートフィルターで絞り込み・並べ替えができます)'
    CBook '所見一覧' 'secs' ([pscustomobject]@{ Title = '所見一覧（■ 要対応・▲ 注意）'; Note = 'タスクごとのブックのサマリーの所見のうち、■ 要対応・▲ 注意 のもの (サービスごと、タスクは開始の古い順)。根拠と改善案はタスクごとのブックのサマリー (詳細分析) を見てください。'; W = @(12, 13, 11, 18, 110); Secs = $secF; Tab = $T3 }) '全タスクの ■ 要対応・▲ 注意 の所見 (サービスごと)'
    $secL = New-Object System.Collections.Generic.List[object]
    $sec = New-Sec 'このブックの見方' '' @() @('note+')
    $madeTxt = $(if ($sourceNote -ne '') {
            '・このブックは、出力済みのタスクごとのブック (' + $allT.Count + ' 個) から後で再作成した比較サマリーです。タスクごとに期間全体の値を 1 つずつ求めて (下の「指標の一覧」の求め方)、ECS サービス内のタスク間と、ECS サービス間で比べたものです。ディレクトリにレポートを追加し、含めるファイルを選び直すと、範囲を変えて再出力できます。'
        } else {
            '・このブックは、New-PerfMetricsReport.ps1 で同時に作成したタスクごとのブック (' + $allT.Count + ' 個) から、タスクごとに期間全体の値を 1 つずつ求めて (下の「指標の一覧」の求め方)、ECS サービス内のタスク間と、ECS サービス間で比べたものです。-LatestPerService を指定したときは、作成したブック (サービスごとに最終日時の新しいもの) だけが対象です。'
        })
    foreach ($p in @(
            $madeTxt,
            '・サマリーの「ECS サービス横断評価」では、各 ECS サービスに含まれる全タスク・コンテナ (フロント・バック) の JVM ヒープ・DB 接続プール・CPU を横断的に確認し、評価 (■ 要対応 / ▲ 注意 / ● 参考 / ○ 適正)・問題点・改善提案をまとめています。同一タスク内の複数コンテナ合算 (CPU・メモリ)・サービス全体の DB 最大接続数・タスク間の負荷偏り・設定不一致も確認します。',
            '・フロントコンテナとバックコンテナは役割が違うため別々に比べます (「サービス間比較」のシートもコンテナごと)。',
            '・平均 = サービス内のタスクの値の平均、中央値 = 小さい順に並べた真ん中の値 (偶数個なら真ん中の 2 つの平均)。中央値は 1 つのタスクだけ極端な値でも動きにくいため、サービスの「ふだんの値」として比べるのに向きます。平均と中央値の差が大きいサービスは、タスクによるばらつきがあります。',
            '・相対値 = サービスの平均 (または中央値) ÷ 基準。基準 = そのコンテナの全サービスの平均 (または中央値) の平均で、タスク数に関係なく各サービスを同じ重みで扱います。1.00 = 基準と同じ、1.50 = 1.5 倍。',
            '・濃淡: 「サービス間比較」の相対値は 1.5 倍以上・0.67 倍以下をグレーに太字、1.2 倍以上・0.83 倍以下を薄いグレーで表示します。「タスク比較」のタスクの値は、サービスの中央値から 50% 以上離れたもの (中央値が 0 のときは 0 以外) をグレーに太字、20% 以上を薄いグレーで表示します。',
            '・ごく小さい値どうしの倍率は意味が無いため、値の大きいほうが指標ごとの下限 (下の「指標の一覧」) より小さいときは、濃淡・サマリーの主な差・ばらつきの対象にしません。',
            '・値の無いタスク (元の CSV が無い・その期間にデータが無い) は、その指標の平均・中央値から除きます。件数の指標 (整数) も、平均・中央値は小数 1 桁で表示します。',
            ('・時刻は ' + $tzTxt + ' で表示しています' + $(if ($sourceNote -eq '' -and ($From -ne '' -or $To -ne '')) { ' (期間を指定: ' + (Get-RangeArgText) + ')' } else { '' }) + '。期間 = タスクのデータの最初と最後の取得時刻です。'),
            '・グラフはモノトーンです。サービス間のグラフは、平均 = 濃いグレー、中央値 = 薄いグレーの棒です。タスク間のグラフは、サービスごとに濃いグレー・薄いグレーを交互に塗り分けています。'
        )) { Sec-Add $sec @($p) }
    $secL.Add($sec)
    $sec = New-Sec 'シートの一覧' '' @('シート', '内容') @('bold', 'wrap+')
    foreach ($b in $book) { Sec-Add $sec @($b.Name, $b.Desc) }
    Sec-Add $sec @('凡例', 'このブックの見方・シートの一覧・指標の一覧・元のブック')
    $secL.Add($sec)
    $sec = New-Sec '指標の一覧' '向き: ↑ = 値が大きいほど負荷・問題が大きい指標、－ = どちらとも言えない指標 (処理量・設定など)。下限: 値の大きいほうがこれより小さいときは差を比べません。' @('分類', '指標', '単位', '求め方', '向き', '下限') @('key', 'bold', 'textc', 'wrap', 'textc', 'textc')
    foreach ($df in $CmpDefs) { Sec-Add $sec @($df.Cat, $df.Label, (Unit-Text $df), $df.Desc, $(if ($df.Dir -eq 1) { '↑' } else { '－' }), (CmpTxt $df.Floor $df.Fmt)) }
    $secL.Add($sec)
    $sec = New-Sec '元のブック' '' @('コンテナ', 'タスク（LOG_ID）', 'サービス', 'ブック', '開始') @('key', 'text', 'text', 'wrap', 'dts')
    foreach ($t in $allT) { Sec-Add $sec @($t.D.Who.CompLabel, $t.Id, (Svc-Name $t.Svc), $t.D.File, $t.Start) }
    $secL.Add($sec)
    CBook '凡例' 'secs' ([pscustomobject]@{ Title = '凡例・用語の説明'; Note = ''; W = @(16, 36, 10, 76, 14, 10); Secs = $secL; Tab = $T0 }) ''

    # ---- 書き出し ----
    $a = $null; $b = $null; foreach ($t in $allT) { if ($null -ne $t.Start -and ($null -eq $a -or $t.Start -lt $a)) { $a = $t.Start }; if ($null -ne $t.End -and ($null -eq $b -or $t.End -gt $b)) { $b = $t.End } }
    $sumSub = (@($comps | ForEach-Object { $_.Label + ' ' + $_.Groups.Count + ' サービス・' + $_.Tasks.Count + ' タスク' }) -join '　') + '　　' + (Period-Text $a $b)
    $sumNote = '時刻は ' + $tzTxt + ' で表示しています。' + $(if ($sourceNote -eq '' -and ($From -ne '' -or $To -ne '')) { '期間を指定しています (' + (Get-RangeArgText) + ')。' } else { '' }) + '作成: ' + (Get-Date -Format 'yyyy/MM/dd HH:mm') + '　New-PerfMetricsReport.ps1 ' + $Version
    $chNote = 'サービス間: 各サービスのタスクの平均 (濃いグレー) と中央値 (薄いグレー) の棒。タスク間: 同じコンテナの全タスク (サービスごと、開始の古い順。項目名 = サービス + タスクの略称。サービスごとに濃いグレー・薄いグレーを交互に塗り分け)。各グラフの下の「概況」は、グラフのデータから読み取れる状況です。元の値は「サービス間比較」「タスク一覧」シートにあります。'
    $nChart = Write-Book $outPath $book {
        param($zip, $b, $idx, $ent)
        switch ($b.Kind) {
            'csum' { Add-TextEntry $zip $ent (Write-SectionsSheet $idx $b.Name $CmpTitle $sumNote @(17, 30, 14, 12, 14, 12, 10, 50) $secS 'FF000000' 'landscape' $true $sumSub) }
            'charts' { Add-TextEntry $zip $ent (Write-ChartsSheet $zip $idx $b.Name 'グラフ　サービス間・タスク間の比較' $chNote $false) }
            'grid' { Add-TextEntry $zip $ent (Write-GridSheet $idx $b.Obj) }
            'table' { Write-TableSheet $zip $b.Obj $idx }
            'secs' { Add-TextEntry $zip $ent (Write-SectionsSheet $idx $b.Name $b.Obj.Title $b.Obj.Note ([double[]]$b.Obj.W) $b.Obj.Secs $b.Obj.Tab 'landscape' $false) }
        }
    } $CmpTitle 'comparison'
    Write-Info ("作成しました: {0} （比較サマリー、シート {1}、グラフ {2}、{3:N1} 秒）" -f $outPath, $book.Count, $nChart, $sw.Elapsed.TotalSeconds)
    $script:Created.Add($outPath)
    # 項目説明書に載せる比較サマリーのシート
    $script:CmpBookInfo = [pscustomobject]@{ File = [IO.Path]::GetFileName($outPath); Sheets = [string[]]@($book | ForEach-Object { $_.Name }) }
}

#------------------------------------------------------------------------------
# 項目説明書 (別ブック perf_item_guide_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx)
#  その実行で作成したブックに実際に出力したシート・列・グラフ・セクションだけを、一覧で説明する。
#  Build-Report がブックごとに出力した項目を集め (Get-GuideManifest)、全ブックを作った後に Write-GuideBook が 1 つのブックにまとめる。
#  書式: Meiryo UI。文字は濃いグレー #333333、見出し・表の見出しはミッドナイトネイビー #1A2B4C、警告・注意はバーガンディ #800020、
#        塗り・罫線はグレー (モノトーン)。
#  説明の文は $GuideText にまとめている。列・グラフ・セクションを足したときはここにも説明を足す
#  (説明の無い項目は「この項目の説明はまだありません」と表示し、作成時に Write-Info で知らせる)。
#
# $GuideText の形式 (| で区切る。; で始まる行はコメント):
#   @COL|<シート>            の後に <列 ID>|<説明>
#   @EXTRA|<シート>          の後に <列 ID>|<補足>
#   @SHEET                   の後に <シート>|<区分>|<内容 (空 = ブックの凡例と同じ)>|<元のファイル (空 = 実際に使ったファイル)>|<作られる条件>|<注意点>
#   @SUM                     の後に <セクション名の先頭>|<表示名>|<内容>|<列・表示>|<読み方>|<注意点>
#   @SUMITEM|<セクション名の先頭>|<表示名>  の後に <項目 (表の見出し・1 列目の値)>|<説明>
#   @KPI                     の後に <分類>|<指標 (* = 任意の文字)>|<表示名 (空 = 指標)>|<元のシート>|<説明>
#   @CHART                   の後に <グラフ名 (* = 任意の文字)>|<表示名 (空 = グラフ名)>|<線 (系列が可変のとき)>|<見方>|<注意する形>
#   @AUX|<シート>|<セクション名の先頭 (空 = 名前の無いセクション)>|<表示名>  の後に <項目>|<説明>|<注意点>
#                            (項目「（全体）」はセクション全体の説明)
#   @META・@CENV・@NMT・@GROUP  の後に <キー>|<説明>
#   @GLOS                    の後に <用語>|<説明>|<主なシート>
#   @CMPSHEET                の後に <シート名の先頭>|<内容>|<作られる条件>|<注意点>
#   @CMPHOW・@TDESC          の後に <文>
#------------------------------------------------------------------------------
$GuideText = @'
@TDESC
取得した日時。既定はレポートを作成した PC のタイムゾーンで表示します (-UseRecordedTime でコンテナで記録した時刻)。グラフの時間軸です。
@SHEET
サマリー|共通||作成に使ったすべてのファイル|常に (先頭のシート)|まず先頭の「概要（要旨）・雑感」の要旨と雑感で主な結果をつかみ、そのあと総合評価・試験の概要・ボトルネックの推定・次の一手を読みます。所見の ■ 要対応・▲ 注意 で詳しく確認します。詳細分析の「判断の確度」が 中・低 のときは、「追加を推奨するメトリクス」の取得コマンドでデータを集めると確度が上がります。
グラフ|共通|||時系列のデータがあるとき|モノトーンのため線の種類で系列を区別します (実線 → 破線 → 点線 → 長破線 → 一点鎖線)。各グラフの下の「概況」は、グラフのデータから自動で書いた文です。
①DB接続プール|①||cli_datasource.csv|cli_datasource.csv があるとき|「待ち発生（件）」は前回の有効な計測から今回までの発生件数です。「接続数（計測時点）」は、その瞬間の状態を示します。XA を分ける場合の「サブプール考慮」は設定上の合計上限で計算します。最大プールの未設定時は既定値 20 を使います。
①HTTP|①||cli_undertow.csv|cli_undertow.csv があるとき|平均・最大処理時間は record-request-start-time=true のときだけ値が入ります (既定は空欄。応答時間は JMeter の結果で確認します)。
①セッション|①||cli_session.csv|cli_session.csv があるとき|セッションはヒープを使います。作成数が多いときは、ヒープの使用量と合わせて確認します。
①スレッドプール|①||cli_threadpool.csv|cli_threadpool.csv があるとき|拒否は EJB だけ、ハングは EE だけの項目です。HTTP の処理スレッドは「①IOワーカー」で見ます。
①IOワーカー|①||cli_io_worker.csv|cli_io_worker.csv があるとき|タスクスレッドが上限に達すると、リクエストはキューで待ちます。上限・I/O スレッド数は JVM が認識した CPU 数から決まります (④)。
①トランザクション|①||cli_transactions.csv|cli_transactions.csv があるとき|タイムアウト・ヒューリスティックは要対応です。
①JVM（CLI）|①||cli_jvm.csv|cli_jvm.csv があるとき|応答 0 の行は jboss-cli が応答しなかった回 (高負荷・長い GC 停止・停止中) で、OS スレッド数だけを記録しています。
②ヒープ・GC（jstat）|②||jvm_jstat_gc.csv|jvm_jstat_gc.csv があるとき|G1 は Old の容量が使用量に合わせて伸び縮みするため、Old の逼迫は「Old ÷ 最大ヒープ」で見ます。Full GC は要対応です。
②ヒープ（jcmd）|②||jvm_jcmd_heap.csv|jvm_jcmd_heap.csv があるとき|使っている GC に無い項目・この収集データに値の無い項目の列は省きます (JDK 21 の G1 の予約は、perf-metrics.sh 3.2.0 からヒープの範囲のアドレスで求めます)。
②コードキャッシュ|②||jvm_codecache.csv|jvm_codecache.csv があるとき|満杯の回数が 1 以上なら、JIT コンパイルが止まり処理が遅くなっています (要対応)。
②NMT|②||jvm_nmt.csv|PERF_NMT=summary で収集したとき|NMT は JVM が 5〜10% 程度重くなるため、確認の試験でだけ有効にします。
②スレッド状態|②||jvm_thread_states.csv|jvm_thread_states.csv があるとき|用途はスレッド名で分類しています (③JBossスレッド と同じ分類)。数えるのは Java スレッドだけで、GC のスレッドは含みません。DB 接続待ちのスレッドが 1 以上なら、接続プールの不足を示します。
②GC（JFR）|②||jfr_gc.csv|jfr_gc.csv があるとき (perf-metrics.sh jfr-csv、または -ConvertJfr)|最長停止 200 ms 以上は、G1 の停止目標 (MaxGCPauseMillis の既定値 200 ms) を超えています。
②JVM統計（JFR）|②||jfr_stats.csv|jfr_stats.csv があるとき|値の無い列は省きます。CPU 制限の列は、JVM がコンテナと判定したとき (cgroup に CPU の上限がある) だけ値が入ります。
②JFR上位|②|||jfr_hot_methods.csv・jfr_contention.csv・jfr_io.csv・jfr_vm_operations.csv のいずれかがあるとき|JFR の記録全体の集計で、-From / -To の期間指定は反映されません。
②JFR記録|②|||jfr_summary.csv・jfr_env.csv のいずれかがあるとき|.jfr は JDK Mission Control で開くと、さらに詳しく分析できます。
③top概要|③|||os_top_summary.csv があるとき|「収集処理」の列は、このレポートのための収集 (jboss-cli・jstat・jcmd・perf-metrics) の負荷です。メモリは参考値です。
③topプロセス|③||os_top_process.csv|os_top_process.csv があるとき|CPU% は取得間隔の平均 (1 コア = 100%) です。
③topスレッド|③||os_top_threads.csv|os_top_threads.csv があるとき|スレッド名は 15 文字までです。TID はスレッドダンプの nid (16 進) と対応します。
③ps|③||os_ps.csv|os_ps.csv があるとき|%CPU は起動からの平均です (今の負荷は ③topプロセス を見ます)。
③JBossスレッド|③||os_jboss_threads.csv|os_jboss_threads.csv があるとき|非自発的なコンテキストスイッチが多いと CPU 不足です。
③FD・TCP|③||os_jboss_proc.csv|os_jboss_proc.csv があるとき|CLOSE_WAIT が増え続けるならクローズ漏れです。ファイル記述子の使用率 80% 以上は要対応です。
③CPUスケジューリング|③|||cpu_sched.csv があるとき (取り分・JVM の CPU 数は cpu_env.csv、無ければ perf_meta.csv・collector.log)|steal・PSI・スロットリングの空欄は、その環境では取得できない項目です。JBoss の CPU の空欄は、前回の値が無く計算できない区間 (JBoss の起動直後など) です。アプリ・GC・JIT は用途別の内訳の一部で、合計とは一致しません (全部の用途は ③JBossスレッド)。
④CPU判定|④||cpu_env.csv|cpu_env.csv があるとき|cpu_env.csv が無いときはシートを作りません (判定はサマリーに collector.log の RESULT 行から表示します)。
収集ログ|共通||collector.log|collector.log があるとき|行の形式が「日時 [perf-metrics] [収集] レベル 内容」でないとき、空欄になる時刻・収集・レベルの列は省き、「内容」の列だけを載せます。
収集情報|共通||perf_meta.csv・jvm_info.txt|常に (期待されるデータが無いときは非表示)|期待されるデータ (perf_meta.csv の perf・container・ecs などの値、jvm_info.txt) が無いときは、シートを非表示にして凡例にも載せません。Excel の「再表示」で中身を確認できます。
凡例|共通|このブックの見方・シートの一覧 (このブックにあるシートと作成に使ったファイル)・所見の判定・詳細分析の考え方・Container Insights との分担・注意事項|－|常に (最後のシート)|このブックにあるシートと、作成に使ったファイルだけを載せます (非表示のシートは載せません)。
@SUM
見出し|見出し|対象 (コンテナ / サービス)・タスク (LOG_ID)・期間・時刻のタイムゾーン・作成日時・スクリプトの版。|－|期間は全データの最初と最後の取得時刻です。-From / -To を指定したときはその旨を表示します。|時刻は既定で PC のタイムゾーンです。JMeter の結果と突き合わせるときは同じタイムゾーンで比べます。
概要（要旨）・雑感|概要（要旨）・雑感|サマリーの先頭。所見・詳細分析・グラフの概況の値から自動でまとめた、この試験の要約 (要旨・雑感・総合評価・試験の概要・ボトルネックの推定・データの確からしさ・次の一手)。|項目・内容 (2 列目以降を結合)|最初に要旨と雑感を読み、気になる点を下の所見・詳細分析・グラフで確かめます。総合評価の色は所見の最も高い重要度 (■ 要対応 = 濃いグレー、▲ 注意 = グレー、それ以外 = 薄いグレー) です。|自動で作った文章です。根拠の値は下の各セクションとグラフで確認します。ボトルネックの推定は、値から見た可能性の順位で、原因を確定するものではありません。
所見|所見|収集したデータから自動で判定した結果の一覧。|重要度・分類・内容|■ 要対応 → ▲ 注意 → ● 参考 → ○ 良好 の順に並びます。分類は判定の元 (DB 接続プール・GC・CPU など) です。|■ 要対応・▲ 注意 は性能の問題の可能性が高い項目です。判定基準は「判定基準」シートを参照します。
④ -XX:ActiveProcessorCount の判定|④ -XX:ActiveProcessorCount の判定|JVM が前提にする CPU 数を指定する必要があるかの判定 (要・要検討・不要) と、推奨値・指定する場所。|判定・内容|cpu_env.csv があれば「④CPU判定」シートに根拠があります。無いときは collector.log の RESULT 行から表示します。|「要」のときは PREPEND_JAVA_OPTS に -XX:ActiveProcessorCount=N を追加します (JAVA_OPTS を丸ごと置き換えると standalone.conf の既定値が使われなくなります)。
詳細分析: CPU|詳細分析: CPU（推奨コア数と改善案）|現在の割り当て・CPU 使用量・CPU の待ち・1 リクエストあたりの CPU・評価・推奨コア数・改善案・判断の確度。|項目・結論・分析・根拠・改善案|推奨コア数 = 負荷中の 95% 値 ÷ 目標使用率 70% (CPU の待ちがあれば × 1.2) を 0.25 vCPU 単位に切り上げた値です。|この試験の負荷のときの値です。本番の想定ピークが試験より高い場合は、その比率を掛けて判断します。
詳細分析: ヒープメモリ|詳細分析: ヒープメモリ（現在の設定と改善案）|現在の設定 (-Xms・-Xmx・GC)・実測・GC・ライブデータ量・評価・推奨設定・改善案・判断の確度。|項目・結論・分析・根拠・改善案|最大ヒープはライブデータ量の 3〜4 倍を目安にし、ヒープ + ヒープ以外をコンテナのメモリ上限の 90% 以内に収めます。|JVM 全体のメモリがコンテナの上限以上は要対応 (OOM で強制終了の危険) です。
詳細分析: DB 接続プール|詳細分析: DB 接続プール「<データソース>」|データソースごとに、現在の設定・同時使用・待ち・失敗・接続の使い方・必要な接続数・評価・推奨設定 (jboss-cli のコマンド)・改善案・判断の確度。|項目・結論・分析・根拠・改善案|必要な接続数 = 区間ごとの「平均使用接続数 + 平均待ちスレッド数」の最大 (リトルの法則)。|プールを増やす前に、各タスクのプール上限の総計と DB の最大接続数・負荷を確認します。
追加を推奨するメトリクス|追加を推奨するメトリクス（判断の確度を上げるため）|このレポートのデータだけでは判断できない・推定になっている項目と、それを判断するために追加で集めるデータ。|分析・追加する項目・優先度・理由・取得方法|優先度: 高 = 無いとその分析を判断できない (判断の確度が「低」)、または改善案を実施する前に確認が必要なデータ。中 = いまは推定で判断しており、集めると実測で判断できるデータ。低 = 判断はできており、原因の切り分け・本番の見積もりに役立つデータ。分析ごとに優先度の高い順に並びます。「理由・取得方法」の【取得コマンド】に、コマンドを実行する場所ごとに載せます。「コンテナ内」= ECS Exec でコンテナに入って実行、「タスク定義」= コンテナ定義の environment、「PC」= このスクリプトを動かす Windows、「AWS CLI」= AWS の CLI。|コマンドの <PID>・<perf>・<クラスター>・<タスク ID>・<コンテナ名> は、セクションの説明に従って読み替えます (分かる値は「このタスクの値」として載せます。次の試験では新しいタスクの値になります)。収集の区分 (①〜④) は、そのブックにその区分のシートがあるときだけ載せます (例: ④CPU判定 シートの無いブックでは「cpu_env.csv（ActiveProcessorCount の判定材料）」)。-NoRecommendedMetrics を付けると、この欄を出力しません。
主要指標|主要指標|各シートの主な指標の、最大・95% 値・平均・最小 (値が 1 つの行は期間全体の値)。|分類・指標・最大・95% 値・平均・最小・単位・備考|最大は太字です。95% 値はときどき起きる最大値に引きずられない「ほぼ最大」です。|－
DB 接続プール（データソース別）|DB 接続プール（データソース別）|データソースごとの、使用中の最大 / 最大プール・使用率・待ち・取得失敗・平均待ちスレッドの最大・平均取得時間。|データソース・使用中 最大 / 最大プール など|待ち・取得失敗が 1 件以上の値は太字です。|取得失敗はアプリでは例外になります。
HTTP（リスナー別）|HTTP（リスナー別）|リスナーごとのリクエスト数・毎秒の最大と平均・エラー・エラー率・平均処理時間。|リスナー・リクエスト（件）など|リクエストが 0 のリスナーは載せません。|平均処理時間は record-request-start-time=true のときだけです (それ以外は「記録なし」)。
収集情報（抜粋|収集情報（抜粋）|対象・タスク・ECS (ファミリー:リビジョン・コンテナ・起動タイプ・AZ)・CPU とメモリ (タスク定義)・JBoss / JVM・OS・収集間隔・JFR・出力先・収集開始。|項目・値|値の無い項目は載せません。|収集情報シートが非表示のとき (期待されるデータが無い) は、見出しを「収集情報（抜粋）」にして、シートを案内しません。
@SUMITEM|概要（要旨）・雑感|概要（要旨）・雑感
要旨|観点ごとの結論 (CPU・-XX:ActiveProcessorCount・ヒープ・DB 接続プール・HTTP の処理スレッド) と推奨値、それ以外の ■ 要対応・▲ 注意 の所見の要点。
雑感|所見と実測値の組み合わせから、優先して確認したい資源や、同じ条件で再試験するときの着眼点を説明します。
総合評価|所見の件数 (■ 要対応・▲ 注意・● 参考) と、最も高い重要度から決めた全体の評価 (■ 要対応あり / ▲ 注意あり / 要対応・注意なし)。
試験の概要|全リスナーのリクエスト件数と同時刻合計のピーク、記録した区間の件数で重み付けした平均処理時間、負荷の推移。負荷中は HTTP が最大の 10% 以上、HTTP の毎秒値が無ければ JBoss の CPU が最大の 25% 以上かつ 0.05 コア以上の観測点です。
ボトルネックの推定|詰まりの原因の候補を、値から見た可能性 (高・中・低) の順に最大 4 つ (CPU・DB 接続プール・GC・ヒープ・HTTP の処理スレッド・EE・EJB のスレッドプール・ロック競合・ディスク I/O・DB・外部サービスの応答・例外の多発・収集の負荷) と、その根拠の値。可能性 高 = 不足・待ち・失敗がはっきり出ている、中 = 余裕が少ない・待ちが出始めている、低 = 兆候がある。
データの確からしさ|結論をどの程度信頼できるか (高・中・低) と理由: データの期間と取得の回数・取得の抜け・jboss-cli の応答なし・JBoss の再起動・収集の区分 (①〜④) のそろい方・詳細分析の判断の確度・試験の長さ (10 分未満は短め)・ウォームアップ (JIT) を含むか・収集の負荷。
次の一手|影響の大きさと試しやすさの順に並べた、次に行うこと (最大 5 つ。設定の変更値・再試験の方法・定常の時間帯に絞る -From / -To の例など)。
@SUMITEM|所見|所見
重要度|■ 要対応・▲ 注意・● 参考・○ 良好 の 4 段階 (基準は「判定基準」シートの「所見の判定」)。
分類|判定の元 (DB 接続プール・GC・CPU・スレッド など)。
内容|判定の内容と、そのときの値・時刻・確認すること。
■ 要対応|性能・安定性の問題があり、対応が必要な項目 (接続の取得失敗・Full GC・1 秒以上の GC 停止など)。
▲ 注意|性能の問題の可能性が高い項目 (接続待ち・GC 時間率 5% 以上・CPU の待ちなど)。
● 参考|すぐに問題ではないが、確認しておくとよい項目。
○ 良好|問題が見つからなかった項目。
@SUMITEM|④ -XX:ActiveProcessorCount の判定|④ -XX:ActiveProcessorCount の判定
判定|要・要検討・不要・設定済み・要確認・判定不可 と、その理由・推奨値 (根拠は「④CPU判定」シート、無いときは collector.log の判定結果)。
@SUMITEM|詳細分析|詳細分析（共通の列）
項目|分析の観点 (現在の設定・使用量・評価・推奨値・改善案・判断の確度 など)。
結論|項目ごとの結論 (値・評価)。評価のセルは重要度の濃淡で表示します。
分析・根拠・改善案|結論の根拠となる値と計算、改善案の具体的な設定値・コマンド。
@SUMITEM|詳細分析: CPU|詳細分析: CPU
現在の割り当て|このコンテナの CPU の取り分 (タスク定義から求めた vCPU)・JVM が認識した CPU 数・タスクの CPU。
CPU 使用量|JBoss の CPU 使用量 (コア) の平均・負荷中の 95% 値・最大と、取り分に対する割合。負荷中 = JBoss の CPU が期間中の最大の 25% 以上だった取得。
CPU の待ち|実行可能なスレッド > CPU 数・PSI・steal・スロットリング・VM の idle (それぞれ 95% 値) から見た、CPU を待っていたか。
処理あたり CPU|1 リクエストあたりの CPU 時間 (JBoss の CPU 時間の合計 ÷ HTTP リクエスト数)。処理の重さの目安です。
評価|不足・余裕が少ない・適正・減らせる (基準は「判定基準」シートの「詳細分析の考え方」)。
推奨コア数|負荷中の 95% 値 ÷ 70% (CPU の待ちがあれば × 1.2) を 0.25 vCPU 単位に切り上げた値と、それに合う Fargate のタスクのサイズ。
改善案|評価に応じた具体的な変更 (タスク定義の cpu・-XX:ActiveProcessorCount・スレッド数など)。
判断の確度|分析に使ったデータがそろっているか (高・中・低)。中・低のときは「追加を推奨するメトリクス」を集めると確度が上がります。
@SUMITEM|詳細分析: ヒープメモリ|詳細分析: ヒープメモリ
現在の設定|-Xms・-Xmx・GC の種類と、その値をどこから読んだか (cpu_env.csv・jvm_info.txt・jboss-cli)。
ヒープ使用量|ヒープの使用量の最大・GC 直後の値と、最大ヒープに対する割合。
GC|Young / Full GC の回数・GC 時間率・最長停止。
割り当て速度|1 秒あたりに新しく作られたオブジェクトの量 (JFR の GC ごとの「GC 前のヒープ − 直前の GC 後のヒープ」の合計 ÷ 時間。jfr_gc.csv があるとき。アプリと並行して動いている間に次の GC が始まった GC (G1 の並行マーキングなど) は、ヒープを記録した時刻が前後の GC と入れ違うため除く) と、1 リクエストあたりの量。Young GC の回数と GC の CPU の元になる量です。
ライブデータ量|期間の後半の、GC 直後のヒープ・Old 使用量の最小値 (使われ続けているデータの量)。最大ヒープはその 3〜4 倍が目安です。
メモリ全体|JVM 全体のメモリ (RSS の実測、無ければヒープ + ヒープ以外の推定) とコンテナのメモリ上限の比較。
評価|不足・余裕が少ない・適正・減らせる (メモリ全体がコンテナの上限以上は ■ 要対応)。
推奨設定|推奨する -Xmx・-Xms とコンテナの memory。
改善案|評価に応じた具体的な変更 (ヒープの大きさ・GC の設定・メモリリークの確認など)。
判断の確度|分析に使ったデータがそろっているか (高・中・低)。
@SUMITEM|詳細分析: DB 接続プール|詳細分析: DB 接続プール
現在の設定|最大プール・最小プール・取得タイムアウト・統計の有効 / 無効。
同時使用|使用中の最大・最大プールに対する割合・上限に達した回数。
期間中の待ち・失敗|期間中に発生した接続取得の待ち・失敗の件数と、最大待ち時間。
接続の使い方|1 回の取得で接続を使っていた平均・最大時間、接続の作成・破棄。
必要な接続数|区間ごとの「平均使用接続数 + 平均待ちスレッド数」の最大 (リトルの法則: 同時に使う接続数 = 取得の頻度 × 1 回の保持時間)。
評価|不足・上限に到達・余裕が少ない・適正・減らせる。
推奨設定|推奨する最大プール・最小プールと、設定する jboss-cli のコマンド。
改善案|評価に応じた具体的な変更 (最大プール・接続の保持時間の短縮・DB 側の確認など)。
判断の確度|分析に使ったデータがそろっているか (高・中・低)。
@SUMITEM|追加を推奨するメトリクス|追加を推奨するメトリクス
分析|どの詳細分析 (CPU・ヒープ・DB 接続プール) の確度を上げるための項目か。
追加する項目|追加で集めるデータ (CSV・設定・コマンドの結果)。収集の区分 (①〜④) は、そのブックにその区分のシートがあるときだけ付けます。
優先度|高・中・低 (濃淡は所見の重要度と同じ)。高 = 無いとその分析を判断できない、または改善案を実施する前に確認が必要。中 = いまは推定で判断している (判断の確度が「中」になる理由)。低 = 原因の切り分け・本番の見積もりに役立つ。同じ分析の中では優先度の高い順に並びます。
理由・取得方法|足りない理由と【取得コマンド】(コンテナ内・タスク定義・PC・AWS CLI ごと)。
@SUMITEM|主要指標|主要指標
分類|指標の分類 (元のシートの区分)。
指標|指標の名前 (下の「主要指標の行」)。
最大|期間中の最大 (太字)。
95% 値|期間中の取得値を小さい順に並べたとき 95% の位置にある値 (ほぼ最大)。
平均|期間中の取得値の平均。
最小|期間中の取得値の最小。
単位|値の単位。
備考|上限・件数など、合わせて見る値。
@SUMITEM|DB 接続プール（データソース別）|DB 接続プール（データソース別）
データソース|データソースの名前。
使用中 最大 / 最大プール|使用中の接続数の最大と、最大プール。
使用率 最大|使用中 ÷ 最大プールの最大。
使用率 平均|使用中 ÷ 最大プールの平均。
期間の待ち（件）|前回の有効な計測から今回までの待ち発生件数 (Δ WaitCount) を、選択した計測期間で合計した値 (1 件以上は太字)。
取得失敗（件）|期間の取得失敗の合計 (1 件以上は太字。アプリでは例外になります)。
平均待ちスレッド 最大|区間に空き接続を待っていたスレッドの平均の、期間中の最大。
平均取得（ms、最終）|接続の取得にかかった平均時間 (最後の取得の値。統計の有効化からの平均)。
@SUMITEM|HTTP（リスナー別）|HTTP（リスナー別）
リスナー|Undertow のサーバー / リスナーの種類 / リスナー名。
リクエスト（件）|期間のリクエスト数。
毎秒 最大|1 秒あたりのリクエスト数の最大。
毎秒 平均|1 秒あたりのリクエスト数の平均。
エラー（件）|期間の HTTP 500 応答の数 (Undertow error-count。502/503/504 や LB 応答は含まない。1 件以上は太字)。
エラー率|エラー ÷ リクエスト。
平均処理時間（ms）|区間の平均処理時間の平均 (record-request-start-time=true でないときは「記録なし」)。
@SUMITEM|収集情報（抜粋|収集情報（抜粋）
対象|コンテナ / サービス (ログの出力先のパスから)。
タスク (LOG_ID)|タスク専用のログディレクトリの名前 (通常 ECS タスク ID)。
ECS|タスク定義のファミリー:リビジョン・コンテナ名・起動タイプ・アベイラビリティーゾーン (ECS タスクメタデータ)。
CPU・メモリ（タスク定義）|タスクとコンテナの CPU・メモリ (タスク定義の値)。
JBoss / JVM|JBoss の製品名・版と JVM の版。
OS|コンテナの OS の名前と版。
収集間隔|jboss-cli・jstat・jcmd・top・ps・/proc の取得間隔 (秒)。
JFR|JFR の記録の設定。
出力先|perf/ の出力先 (コンテナの中のパス)。
収集開始|収集を始めた時刻 (コンテナの時刻と UTC オフセット)。
@KPI
DB 接続プール|* 使用中|<データソース> 使用中|①DB接続プール|データソースごとの使用中の接続数。備考に最大プール・待ち・取得失敗の件数。
DB 接続プール|* 平均待ちスレッド数|<データソース> 平均待ちスレッド数|①DB接続プール|区間に空き接続を待っていたスレッドの平均。0 より大きいと接続が不足しています。
HTTP|* リクエスト 毎秒|<リスナー> リクエスト 毎秒|①HTTP|リスナーごとの 1 秒あたりのリクエスト数。備考に期間のリクエスト数・エラー数。
HTTP|平均応答時間（推定）||①JVM（CLI）・①HTTP|リトルの法則 (処理中のリクエスト数 = 毎秒のリクエスト × 平均応答時間) による、負荷中の区間ごとのサーバーの中での平均応答時間の推定 (処理中のリクエスト ÷ リクエスト 毎秒)。備考に期間全体の推定。JMeter の応答時間にはネットワークの時間が加わります。
HTTP|* 平均処理時間|<リスナー> 平均処理時間|①HTTP|リスナーごとの区間の平均処理時間 (record-request-start-time=true のときだけ)。備考に最大 (累計)。
セッション|* アクティブ|<デプロイメント> アクティブ|①セッション|アクティブなセッションの数。備考に期間の作成・拒否の件数。
スレッドプール|* 実行中|<プール> 実行中|①スレッドプール|EE・EJB のスレッドプールでタスクを実行しているスレッドの数 (実行中が 1 以上のプールだけ)。備考に上限。
IO ワーカー|* 使用中のタスクスレッド|<ワーカー> 使用中のタスクスレッド|①IOワーカー|HTTP リクエストを処理中のタスクスレッドの数。備考に上限・I/O スレッド・接続数。
トランザクション|コミット 毎秒||①トランザクション|1 秒あたりのコミット数。備考に期間のコミット・中断・タイムアウトの件数。
トランザクション|実行中のトランザクション||①トランザクション|取得した瞬間に実行中だったトランザクションの数。
JVM（jboss-cli）|ライブスレッド数||①JVM（CLI）|JVM の Java スレッドの数。備考に OS から見たスレッド数の最大。
JVM（jboss-cli）|ヒープ使用量||①JVM（CLI）|ヒープの使用量。備考にヒープの上限 (-Xmx)。
JVM（jboss-cli）|処理中のリクエスト||①JVM（CLI）|同時に処理していたリクエストの数 (request-controller)。
JVM（jboss-cli）|jboss-cli の応答時間||①JVM（CLI）|収集の jboss-cli 1 回にかかった時間。備考に応答しなかった回数。
ヒープ・GC（jstat）|ヒープ使用量||②ヒープ・GC（jstat）|Eden + Survivor + Old の使用量。備考に容量の最大。
ヒープ・GC（jstat）|Old 使用量||②ヒープ・GC（jstat）|Old 領域の使用量。備考に最大ヒープ (または Old の容量) に対する割合の最大。
ヒープ・GC（jstat）|メタスペース使用量||②ヒープ・GC（jstat）|クラスの情報を置く領域 (メタスペース) の使用量。
ヒープ・GC（jstat）|Young GC 回数||②ヒープ・GC（jstat）|期間の Young GC の回数。備考に合計時間・1 回の平均停止。
ヒープ・GC（jstat）|Full GC 回数||②ヒープ・GC（jstat）|期間の Full GC の回数 (1 回以上は要対応)。備考に合計時間。
ヒープ・GC（jstat）|GC 時間率（期間全体）||②ヒープ・GC（jstat）|期間の GC の時間 ÷ 経過時間 (%)。5% 以上は注意です。
ヒープ・GC（jstat）|セーフポイント停止率||②ヒープ・GC（jstat）|期間のセーフポイントの停止時間 ÷ 経過時間 (%。GC の停止を含む)。
ヒープ・GC（jstat）|JIT のコンパイル時間（期間）||②ヒープ・GC（jstat）|期間の JIT コンパイルの時間の合計。備考にコンパイル数。
GC（JFR）|GC の最長停止（1 回ごと）||②GC（JFR）|GC 1 回ごとの最長の停止時間。備考に GC の回数・停止の合計・多い原因。
JVM 統計（JFR）|JVM の CPU（user + system）||②JVM統計（JFR）|この JVM の CPU 使用率 (この JVM が見ている CPU 全体 = 100%)。
JVM 統計（JFR）|例外の発生||②JVM統計（JFR）|1 秒あたりの例外 (Throwable) の数。
JVM 統計（JFR）|スレッドの開始（区間）||②JVM統計（JFR）|区間に開始したスレッドの数。多い場合はスレッドプールを使わずにスレッドを作っている可能性があります。
コードキャッシュ|使用量（合計）||②コードキャッシュ|コードキャッシュの使用量。備考にサイズ・使用率の最大。
ネイティブメモリ（NMT）|コミット（合計）||②NMT|JVM が確保したネイティブメモリの合計。備考に最初と最後の値・大きい分類。
JFR（CPU）|最も CPU を使ったメソッド: *|最も CPU を使ったメソッド: <メソッド>|②JFR上位|JFR の実行サンプルで最も多かったメソッドの割合 (%。記録全体の集計)。
スレッド状態（jcmd）|処理中のスレッド（全体）||②スレッド状態|仕事を待っていない Java スレッドの数。
スレッド状態（jcmd）|ブロック中のスレッド||②スレッド状態|ロック (synchronized) の取得待ちのスレッドの数。
スレッド状態（jcmd）|DB 接続待ちのスレッド||②スレッド状態|IronJacamar のプールで空き接続を待っているスレッドの数。
③ top|ロードアベレージ（1 分）||③top概要|ロードアベレージ (1 分)。備考に CPU 数。
③ top|JBoss の CPU 使用率||③top概要|JBoss の %CPU (1 コア = 100%)。
③ top|収集処理の CPU 使用率||③top概要|jboss-cli・jstat・jcmd・perf-metrics の %CPU の合計 (このレポートのための収集の負荷)。
③ JBoss スレッド|* のスレッドの CPU|<用途> のスレッドの CPU|③JBossスレッド|HTTP 処理・GC・JIT のスレッドが使った CPU (コア)。備考にスレッド数の最大。
③ FD・TCP|ファイル記述子||③FD・TCP|JBoss が開いているファイル記述子の数。備考に上限。
③ FD・TCP|TCP 確立（受信側）||③FD・TCP|JMeter などから JBoss への接続の数。
③ FD・TCP|TCP 確立（送信側）||③FD・TCP|JBoss から DB などへの接続の数。
③ FD・TCP|TIME_WAIT（タスク全体）||③FD・TCP|TIME_WAIT の接続の数 (タスク全体)。
③ CPU スケジューリング|JBoss の CPU 使用量||③CPUスケジューリング|JBoss が使った CPU (コア)。備考に取り分・JVM の CPU 数。
③ CPU スケジューリング|うち GC||③CPUスケジューリング|GC のスレッドが使った CPU (コア)。
③ CPU スケジューリング|うち JIT||③CPUスケジューリング|JIT コンパイラーのスレッドが使った CPU (コア)。
③ CPU スケジューリング|実行可能なスレッド（VM 全体）||③CPUスケジューリング|VM 全体の実行可能なスレッドの数。備考に CPU 数。
③ CPU スケジューリング|CPU の steal||③CPUスケジューリング|ほかの VM に CPU を取られた時間の割合。
③ CPU スケジューリング|CPU の待ち（PSI some avg10）||③CPUスケジューリング|CPU を待ったスレッドがあった時間の割合。
@CHART
IO ワーカー「*」：タスクスレッド|IO ワーカー「<ワーカー>」：タスクスレッド||使用中 = HTTP リクエストを処理中のタスクスレッド (default task-N) の数。上限との距離とキューの待ちを見ます。|使用中が上限に達する・キューが 1 以上 → ▲ 注意 (リクエストがキューで待っています。遅い処理・DB の待ちと task-max-threads を確認します)。
IO ワーカー「*」：接続数|IO ワーカー「<ワーカー>」：接続数||JMeter などから張られた HTTP の接続の数。Keep-Alive で接続を使い回すと、JMeter のスレッド数に近くなります。|期間の終わりにかけて増え続ける → 接続を閉じていない・張り直しています。
*：待ち・取得失敗（区間）|<データソース>：待ち・取得失敗（区間）||前回の有効な計測から今回までの発生件数 (Δ WaitCount など) です。計測時点の接続数や同時に待っていたスレッド数は、それぞれ別の指標です。|待ちが 1 件以上 → ▲ 注意、取得失敗が 1 件以上 → ■ 要対応。
*：平均待ちスレッド数・平均使用接続数|<データソース>：平均待ちスレッド数・平均使用接続数||平均使用接続数 = 区間の平均の同時使用数。「平均使用 + 平均待ち」の最大が、同時に必要だった接続数の目安です (詳細分析の必要な接続数)。|平均待ちスレッド数が 0 より大きい区間は、接続が足りていません。
*：接続数|<データソース>：接続数||使用中 (アプリが借りている接続) が最大プールの線にどれだけ近づくかを見ます。アクティブ = プールが DB と張っている物理接続 (使用中 + アイドル)。XA を分ける場合は合計保管上限を描きます。|上限への到達や 80% 以上の使用は容量を見直す目安です。実際に発生した待ちは「待ち・取得失敗（区間）」で確認します。
リクエスト 毎秒（リスナー別）||リスナーごと|負荷の形 (立ち上がり・定常・終了) を確認します。ほかのグラフは、リクエストがあった時間帯を中心に見ます。|JMeter の想定のスループットより低い・途中で落ちる → ほかのグラフ (スレッド・DB 接続・GC・CPU) で詰まりの原因を探します。
平均応答時間（推定、ミリ秒）||推定 (リトルの法則) と、record-request-start-time=true のリスナーの Undertow の記録|リトルの法則で求めた、区間ごとのサーバーの中での平均応答時間 (①JVM（CLI）の「平均応答時間 推定(ms)」)。負荷中の区間だけ線があります。Undertow の処理時間を記録していなくても、応答時間の傾向が分かります。|期間の終わりにかけて長くなる → 処理が負荷に追いついていません (CPU・DB 接続の待ち・GC を確認します)。平均の 3 倍以上の区間 → 同じ時刻の GC・DB 接続の待ち・CPU を確認します。
エラー（区間、リスナー別）||リスナーごと|Undertow が返した HTTP 500 応答の数 (error-count。502/503/504 や LB 応答は含まない)。0 のままが正常です。|1 件以上 → ▲ 注意 (server.log のスタックトレースと JMeter・LB のログを確認します)。
平均処理時間（ミリ秒、リスナー別）||リスナーごと (record-request-start-time=true のリスナーだけ)|サーバー (Undertow) の中での 1 リクエストの平均処理時間。JMeter の応答時間との差は、ネットワーク・ロードバランサーの時間です。|平均の 3 倍以上に遅くなった区間 → 同じ時刻の GC・DB 接続の待ち・CPU を確認します。
アクティブなセッション||デプロイメントごと|ログイン中のユーザー・JMeter のスレッド数に見合う数かを見ます。セッションはヒープを使います。|期間の終わりにかけて増え続ける → 期限切れが追いつかず、ヒープを圧迫します。
セッションの作成 毎秒||デプロイメントごと|新しく作られたセッションの数 (毎秒)。概況にリクエスト 1 件あたりの作成数を載せます。|リクエスト 1 件あたり 0.5 件以上 → 作りすぎ (JMeter に HTTP Cookie マネージャーが無く、毎回新しいセッションになっている可能性があります)。
EE・EJB のスレッドプール：実行中||プールごと (実行中・キューが 0 のままのプールは除く)|EE・EJB のスレッドプールでタスクを実行しているスレッドの数。上限は「①スレッドプール」の列で見ます。|上限に達する・キューが 1 以上 → ▲ 注意、拒否 → ■ 要対応。
コミット 毎秒|||1 秒あたりのトランザクションのコミット数 (業務処理の量の目安)。リクエスト 毎秒と形が合うかを見ます。|－
中断・タイムアウト（区間）|||0 のままが正常です。中断の内訳 (アプリ・リソース・システム) は「①トランザクション」の列にあります。|タイムアウト・ヒューリスティックが 1 件以上 → ■ 要対応、中断 → ▲ 注意 (業務エラーによるロールバックなら想定どおりかを確認します)。
実行中のトランザクション|||取得した瞬間に実行中だったトランザクションの数。負荷が終わると 0 に戻るのが正常です。|期間の終わりにかけて増え、0 に戻らない → 終わらないトランザクション (ロック待ち・長い処理) があります。
スレッド数|||ライブ = JVM の Java スレッド、デーモン = そのうちデーモンスレッド、OS = OS から見たスレッド数 (JVM 内部のスレッドを含む)。負荷に合わせて増え、負荷が終わると落ち着くのが正常です。|負荷が終わっても減らずに増え続ける → スレッドのリークの疑い。
ヒープ（MB）|||使用・確保 (committed)・上限 (-Xmx)。GC のたびに下がる「のこぎり状」の動きが正常です。|下がった後の値 (谷) が期間を通して上がり続ける → メモリリーク・ヒープ不足の疑い (「②ヒープ・GC（jstat）」「②GC（JFR）」で確認します)。
処理中のリクエスト|||同時に処理していたリクエストの数 (request-controller の active-requests)。|「①IOワーカー」のタスクスレッドの上限に近い → HTTP の処理スレッドが足りません。
jboss-cli の応答時間（ミリ秒）|||収集の jboss-cli 1 回にかかった時間。負荷中も短いままなら、管理インターフェースは応答しています。|5 秒以上・応答なし (「①JVM（CLI）」の応答が 0) → JBoss の高負荷・長い GC の停止 (▲ 注意)。
ロードアベレージ・CPU 数（JVM）|||jboss-cli (OperatingSystem MXBean) から取得した直近 1 分のロードアベレージと、JVM が認識している CPU 数 (availableProcessors)。|ロードアベレージが CPU 数を超える → CPU または I/O の待ちが発生しています。
ヒープ使用量（MB）|||使用 (合計)・Old 使用・Eden 使用・容量 (合計)。Eden は Young GC のたびに 0 近くまで下がります。Old の谷 (回収後の値) が、使われ続けているデータの量の目安です。|Old の谷が期間の後半に上がり続ける → リーク・ヒープ不足の疑い。Old ÷ 最大ヒープ 85% 以上 → ▲ 注意。
GC 回数（区間）|||区間の Young・Full GC の回数と、Concurrent GC の停止 (G1 の並行マーキングの中の Remark・Cleanup。1 回の並行マーキングで 2 回) の回数。Young GC が負荷に合わせて増えるのは正常です。|Full GC が 1 回以上 → ■ 要対応。「最後の GC の原因」は区間の最後の GC のもので、同じ区間に Young GC があると Full GC の原因とは限りません。JFR があるときは GC ごとの原因を使います。
GC 時間（区間、ミリ秒）|||区間の GC の時間。期間全体の GC 時間率 (GC 時間 ÷ 経過時間) は概況に載せます。|GC 時間率 5% 以上 → ▲ 注意 (2% 以上はやや高め)。
メタスペース（MB）|||使用・容量・CCS (圧縮クラス空間) 使用。起動後のクラスのロードが終わると横ばいになるのが正常です。|期間中も増え続ける → 再デプロイ・動的なクラスの生成 (メタスペースのリーク) を確認します。
セーフポイント停止（区間、ミリ秒）|||停止 = JVM が全スレッドを止めた時間 (GC の停止を含む)、同期待ち = 全スレッドが止まるまでの時間。|停止が GC 時間より大きく多い → GC 以外の停止 (スレッドダンプ・最適化の取り消しなど)。同期待ちが長い → 止まるまでに時間のかかる処理 (長いループなど) があります。
JIT コンパイル（区間）|||区間に JIT でコンパイルしたメソッドの数とコンパイルの時間。起動直後・負荷の始めに多く、その後減るのが正常 (ウォームアップ) です。|期間の後半にも多い → ウォームアップ中のまま測定している可能性があります (測定の前にウォームアップの負荷を流します)。
GC ごとの停止時間（ミリ秒）|||GC 1 回ごとの、アプリのスレッドが止まった最長の時間 (横軸は GC の時刻)。|200 ms 以上 → ▲ 注意 (G1 の停止目標 MaxGCPauseMillis=200 を超過)、1 秒以上 → ■ 要対応。
GC 直後のヒープ（MB）|||GC 直後のヒープは、使われ続けているデータ (ライブデータ) の量に近い値です。最大ヒープはその 3〜4 倍が目安です。|95% 値が最大ヒープの 85% 以上 → ▲ 注意 (ヒープ不足・リーク)。下限が期間の後半に増える → リークの疑い。
JVM の CPU（%、全 CPU）|||JVM 合計 (user + system)・JVM user・JVM system・マシン全体の CPU 使用率 (この JVM が見ている CPU 全体を 100%)。|JVM の CPU が 100% 近くに張り付く → CPU 不足 (「③CPUスケジューリング」・サマリーの詳細分析: CPU で確認します)。
CPU スロットリング（JFR、区間）|||JFR (jdk.ContainerCPUThrottling) で記録された cgroup の CPU 上限によるスロットリング回数と制限時間 (ms)。値がある環境だけ表示します。|回数・時間が 1 以上 → CPU 上限 (クォータ) で JVM が止められています (▲ 注意)。
CPU を使ったメソッド上位（割合 %、記録全体）||棒グラフ (横棒、上位 10 件)|JFR の jdk.ExecutionSample で CPU 実行中だったメソッド上位 10 件の割合 (%)。スタック先頭のメソッドで JDK 内部を含みます。記録全体の集計で、-From / -To は反映されません。|特定のアプリメソッドや例外生成に偏っている → JMC で .jfr の呼び出し元を確認します。
CPU を使ったメソッド上位（サンプル数、記録全体）||棒グラフ (横棒、上位 10 件)|JFR の jdk.ExecutionSample で CPU 実行中だったメソッド上位 10 件のサンプル数 (割合列が無い CSV のとき)。スタック先頭のメソッドで JDK 内部を含みます。記録全体の集計で、-From / -To は反映されません。|特定のアプリメソッドや例外生成に偏っている → JMC で .jfr の呼び出し元を確認します。
例外の発生（毎秒）|||1 秒あたりに作られた例外 (Throwable) の数。業務で使う例外も含みます。|平均 100 件/秒 以上 → ● 参考 (スタックトレースの作成で CPU を使っています。JFR を JDK Mission Control で開いて発生源を確認します)。
スレッドの開始・クラスのロード（区間）|||区間に開始したスレッドとロードしたクラスの数。起動直後・負荷の始めに多く、その後落ち着くのが正常です。|期間の終わりにもスレッドが作られ続ける → スレッドプールを使わずにスレッドを作る処理がある可能性があります。
コンテキストスイッチ（毎秒、OS 全体）|||OS 全体の 1 秒あたりのコンテキストスイッチの回数。JBoss のスレッドが CPU を取り上げられた回数は「③JBossスレッド」の非自発的なコンテキストスイッチで見ます。|－
Java スレッドの状態（全体）|||実行可能 (RUNNABLE)・ブロック (synchronized のロック待ち)・待機・時間待機のスレッドの数。実行可能には、ソケットの読み込み (DB の応答待ちなど) で止まっているスレッドも含みます。|ブロックが 1 以上 → ロックの競合 (待った場所は「②JFR上位」のロック・待ちの上位で分かります)。
処理中のスレッド（用途別）||全体と用途ごと (HTTP 処理・HTTP I/O・EE・EJB・JBoss 内部・その他)|処理中 = 仕事を待っていない (アイドルのスレッドプールの待ちを除いた) スレッド。同時に処理していた量の目安です。|HTTP 処理が「①IOワーカー」の上限に張り付く → HTTP の処理スレッドが足りません。
DB 接続待ち・ロック待ちのスレッド|||DB 接続待ち = IronJacamar のプールで空き接続を待っているスレッド、ブロック = ロック (synchronized) の取得待ち。0 のままが正常です。|DB 接続待ちが 1 以上 → ▲ 注意 (最大プールと、接続を長く持つ処理を確認します)。
コードキャッシュの使用量（MB）||セグメントごと|JIT のコンパイルが進むにつれて増え、ウォームアップが終わると横ばいになるのが正常です。|満杯 (「②コードキャッシュ」の満杯の回数が 1 以上) → ■ 要対応 (-XX:ReservedCodeCacheSize を増やします)。使用率 90% 以上は満杯に近い状態です。
ネイティブメモリ（コミット、MB）||合計と、大きい順の分類 (最大 6 つ)|JVM が確保したネイティブメモリ (ヒープを含む) の合計と、分類ごとの量。PERF_NMT=summary のときだけです。|合計が最初から 20% 以上増える → 増えている分類 (Thread = スレッドの増加、Internal・Other = ダイレクトバッファなど) を確認します (● 参考)。
ロードアベレージ・実行中のタスク|||VM (タスク) 全体の、実行中・実行待ち・I/O 待ちのプロセスの数の平均 (1 分・5 分・15 分) と、取得した瞬間に実行中だったタスク。CPU 数と比べます。|CPU 数を超える → CPU (またはディスク I/O) を待つ処理があります。
CPU の内訳（%、全 CPU）|||us (アプリ)・sy (カーネル)・wa (I/O 待ち)・st (steal)・id (アイドル) の割合 (VM の全 CPU を 100%)。|us + sy が 90% 以上 (id が 10% 以下) → VM の CPU をほぼ使い切っています。st の 95% 値 10% 以上 → ▲ 注意。wa 10% 以上 → I/O 待ちが多い時間があります。
プロセス別の CPU（%、1 コア = 100）|||JBoss・収集処理 (jboss-cli・jstat・jcmd・perf-metrics)・その他のプロセスの %CPU (1 コア = 100%。2 コア使えば 200%)。|収集処理が大きい → このレポートのための収集の負荷です (● 参考。収集の間隔を延ばすと減ります)。
上位スレッドの CPU（%、1 コア = 100）|||「③topスレッド」(top -H) の時刻ごとの 1 位スレッドの %CPU と上位スレッド合計の %CPU (1 コア = 100%)。特定の 1 スレッドへの偏りを見ます。|1 位スレッドが 100% 近くに張り付く → 単一スレッドのボトルネック (JIT・GC・ロック保持など)。スレッド名と TID を「③topスレッド」で確認します。
JBoss の CPU（コア、用途別）||全体と用途ごと (HTTP 処理・HTTP I/O・EE・EJB・JBoss 内部・GC・JIT)|JBoss が区間に使った CPU (1.0 = CPU 1 個を使い切った量) と、その用途別の内訳。どの処理が CPU を使っているかを見ます。|GC が全体の 20% 以上 → ▲ 注意 (ヒープ不足・オブジェクトの作りすぎ)。全体が取り分に近い → CPU 不足 (サマリーの詳細分析: CPU)。
JBoss の CPU（コア、補助用途別）||用途ごと (JFR・JVM 内部・その他)|主用途の線に埋もれないよう、JFR・JVM 内部・その他のスレッドが使った CPU (コア) を別軸で表示します。|JFR が大きい → JFR の記録設定や間隔を見直します。JVM 内部が大きい → セーフポイントや VM 操作を確認します。
JBoss のスレッド数（用途別）||用途ごと|GC・JIT・HTTP I/O のスレッド数は、JVM が認識した CPU 数から決まります (④)。HTTP 処理は負荷に合わせて増えます (上限は task-max-threads)。|GC・JIT のスレッドが取り分に比べて多い → -XX:ActiveProcessorCount の指定を検討します (「④CPU判定」)。
実行中・ディスク待ちのスレッド|||取得した瞬間に実行中 (R)・ディスク待ち (D) だった JBoss のスレッドの数。|ディスク待ちが 1 以上 → ディスク I/O の待ち (ログの出力先への書き込みなど。● 参考)。
非自発的なコンテキストスイッチ（毎秒）|||全体・HTTP 処理・GC のスレッドが、実行中に CPU を取り上げられた回数 (毎秒)。|CPU の使用量が取り分に近い時間に多い → CPU が足りていません。
TCP 接続（JBoss）|||確立 (受信側 = JMeter などからの接続・送信側 = DB などへの接続) と CLOSE_WAIT の数。|CLOSE_WAIT が 1 以上で残り続ける → クローズ漏れ (▲ 注意)。
TIME_WAIT（タスク全体）・ファイル記述子|||TIME_WAIT (タスク全体) と、JBoss が開いているファイル記述子 (ソケットを含む) の数。|TIME_WAIT 1000 以上 → 接続を使い回さずに張り直しています (● 参考。JMeter の Keep-Alive を確認します)。ファイル記述子が上限の 80% 以上 → ■ 要対応。増え続ける → クローズ漏れ。
JBoss の CPU 使用量と取り分（コア）|||JBoss 合計・アプリ・GC・JIT の CPU (コア) と、取り分 (水平の線 = タスク定義から求めたこのコンテナの vCPU)。Fargate は、ほかのコンテナが CPU を使っていなければ取り分を超えて使えます。|負荷中の 95% 値が取り分の 100% 超 (CPU の待ちがあれば 80% 超) → CPU 不足 (サマリーの詳細分析: CPU)。
JBoss の CPU 使用率（%、対取り分）|||JBoss の CPU 使用量 (合計、コア) ÷ 取り分 (vCPU) × 100。100% が取り分ちょうどで、推奨コア数の目安は 70% です (取り分が分かる場合のみ表示)。|100% 超は取り分を超過 (他コンテナの空き分を借用)。70% 超が続くと余裕が少なくなります。
VM の CPU 内訳（%、全 CPU）|||「③CPUスケジューリング」(/proc/stat) から取得した VM 全体の CPU 内訳: user・system・iowait・steal・idle (全 CPU = 100%)。top が無い 6 ファイル構成でも確認できます。|user + system が 90% 以上 (idle が 10% 以下) → VM の CPU をほぼ使い切っています。
CPU の nice・割り込み（%、全 CPU）|||「③CPUスケジューリング」の nice・irq (ハードウェア割り込み)・softirq (ソフトウェア割り込み: ネットワーク・タイマーなど) の割合 (全 CPU = 100%)。|softirq が高い → ネットワーク処理やパケット数の増加を確認します。
実行可能なスレッドと CPU 数|||VM 全体の実行可能なスレッド (CPU を使っている・待っている)、JBoss の実行中のスレッド、I/O 待ち (procs_blocked)、OS の CPU 数、JVM が認識した CPU 数。|実行可能なスレッドの 95% 値が CPU 数を超える → CPU の空き待ち (▲ 注意)。JVM の CPU 数が取り分の 1.5 倍を超える → GC・JIT・Undertow のスレッドが多めに作られます (④)。
ロードアベレージ（1 分、CPU スケジューリング）|||「③CPUスケジューリング」(/proc/loadavg) のロードアベレージ (1 分) と OS の CPU 数。top が無い 6 ファイル構成でも確認できます。|OS の CPU 数を超える → CPU またはディスク I/O の待ちが発生しています。
CPU の steal・iowait（%、全 CPU）|||steal = ほかの VM に CPU を取られた時間、iowait = ディスク I/O の待ちの割合 (VM の全 CPU = 100%)。|steal の 95% 値 10% 以上 → ▲ 注意。iowait 10% 以上 → I/O 待ちが多い時間があります。
コンテキストスイッチ（毎秒、CPU スケジューリング）|||「③CPUスケジューリング」(/proc/stat の ctxt) の OS 全体の 1 秒あたりのコンテキストスイッチ回数。|急増し、実行可能スレッドや CPU 使用率も高い → スレッド競合・CPU 不足を確認します。
CPU の待ち（PSI）・スロットリング|||PSI some avg10 / full avg10 = CPU を待った時間の割合 (取得できる環境だけ)、スロットリング = cgroup の CPU 上限で止められた時間 (ms)。Fargate は CPU の上限を使わないため、スロットリングは通常 0 です。|PSI some の 95% 値 20% 以上 → ▲ 注意。スロットリングあり → ▲ 注意。
CPU の待ち時間（PSI、区間 ms）|||区間に PSI some で CPU を待った時間 (ms)。PSI の待ち時間が取得できる環境だけ表示します。|継続して増加・大きい → CPU の競合でスレッドが待たされています。
CPU スロットリング周期（区間）|||cgroup の CPU クォータで制限された CFS 周期の数 (1 周期以上発生した場合のみ表示)。|1 以上 → CPU クォータの上限に達して止められています (▲ 注意)。
CPU 数の比較（取り分・推奨値・JVM・OS）||棒グラフ (縦棒)|コンテナの取り分 (vCPU)・推奨 (または設定済み) ActiveProcessorCount・推奨コア数 (詳細分析)・JVM 認識 CPU 数・OS オンライン CPU 数・cgroup 上限の比較。|JVM 認識 CPU 数が取り分より大きい → -XX:ActiveProcessorCount の指定を検討します。推奨コア数が取り分より大きい → CPU 増設を検討します。
CPU 使用量の実測サマリー（コア）||棒グラフ (集合縦棒)|「④CPU判定」の判定の裏付け (実測: JBoss 合計・うちアプリ・うち GC・うち JIT) の最大・95% 値・平均・最小 (コア)。|最大・95% 値が取り分を超えている、または GC・JIT の割合が大きい → コア数・ActiveProcessorCount・ヒープを見直します。
@AUX|②JFR上位|CPU を使ったメソッド|CPU を使ったメソッド（実行サンプルの上位、JDK 内部を含む）
（全体）|JFR の jdk.ExecutionSample (実行中のスレッドを一定間隔で見て、そのとき動いていたメソッドを数えたもの) の上位 50 件。|JFR の記録全体の集計で、-From / -To は反映されません。
順位|割合の大きい順。
種類|CPU (実行サンプル)。
サンプル数|そのメソッドが動いていた回数。
割合（%）|全サンプルに対する割合。大きいメソッドほど CPU を使っています。
メソッド|クラス名.メソッド名。サンプルを取ったときに実行していたメソッド (スタックの先頭) で、JDK の内部のメソッドも含みます (アプリが JDK のメソッドを呼んでいた間は JDK のメソッドに数えます)。
@AUX|②JFR上位|ロック・待ちの上位|ロック・待ちの上位
（全体）|ロックの待ち・java.util.concurrent の待ちの、待ち時間の合計が長い順の上位 50 件 (仕事を待っているだけのスレッドプールの待ちは除く)。|合計が大きい場所は、同時実行を妨げている箇所です。
順位|待ち時間の合計が長い順。
種類|monitor-enter = synchronized のロック待ち (jdk.JavaMonitorEnter)、thread-park = java.util.concurrent のロック・セマフォなどの待ち (jdk.ThreadPark)。
回数|待った回数。
合計（ms）|待ち時間の合計 (スレッドごとの待ち時間を足したもの)。
最大（ms）|1 回の待ちの最大。
平均（ms）|合計 ÷ 回数。
ロックの種類（クラス）|待ったロックのクラス。
待った場所|JDK 以外で最初のメソッド (アプリのどこで待ったか)。
@AUX|②JFR上位|ソケット・ファイルの I/O の上位|ソケット・ファイルの I/O の上位
（全体）|JFR の jdk.SocketRead / SocketWrite / FileRead / FileWrite の、待ち時間の合計が長い順の上位 50 件 (既定の設定では 20 ms 以上かかったものだけが記録されます)。|socket-read の相手が DB なら、DB の応答待ちの時間です。
順位|待ち時間の合計が長い順。
種類|socket-read・socket-write・file-read・file-write。
回数|I/O の回数。
合計（ms）|I/O の待ち時間の合計。
最大（ms）|1 回の I/O の最大。
KB|読み書きした量。
対象|ソケットの相手 (ホスト:ポート) またはファイルのパス。
@AUX|②JFR上位|VM の操作・セーフポイント|VM の操作・セーフポイント
（全体）|JVM がアプリのスレッドを止めて行う操作 (GC・最適化の取り消し・スレッドダンプなど) の、合計時間が長い順の上位 50 件。|(safepoint) が付いた操作の間は、すべてのアプリのスレッドが止まります。
順位|合計時間が長い順。
種類|VM の操作の種類。
回数|操作の回数。
合計（ms）|操作にかかった時間の合計。
最大（ms）|1 回の最大。
平均（ms）|合計 ÷ 回数。
操作|操作の名前 (G1CollectForAllocation・Deoptimize・ThreadDump など)。
@AUX|②JFR記録|読み込んだ記録ファイル|読み込んだ記録ファイル
（全体）|perf/jfr/ の .jfr (JBoss の終了時に書かれる perf_<pid>_<日時>.jfr、記録中のチャンク repo/、jfr-dump で作ったもの) の一覧。
種類|ファイル。
ファイル|.jfr のファイル名。
イベント数|そのファイルのイベントの数。
状態・パス|読み込みの状態とファイルのパス。
@AUX|②JFR記録|JVM・OS・GC の情報|JVM・OS・GC の情報（JFR の記録から）
（全体）|JFR の記録にある JVM・OS・GC の設定と環境。
分類|JVM・OS・GC などの分類。
項目|設定・環境の項目。
値|項目の値。
@AUX|②JFR記録|イベントの件数|イベントの件数（種類別）
（全体）|JFR に記録されたイベントの種類と件数。JDK Mission Control で .jfr を開くと、ここに無い詳細 (スタックトレース・割り当て・ロックの持ち主など) も見られます。
種類|イベント。
イベント|JFR のイベントの種類 (jdk.GarbageCollection・jdk.ExecutionSample など)。
件数|記録されたイベントの数。
最初|最初のイベントの時刻。
最後|最後のイベントの時刻。
@AUX|④CPU判定|判定結果|判定結果
（全体）|-XX:ActiveProcessorCount の要否の判定。
-XX:ActiveProcessorCount の要否|要・要検討・不要・設定済み・要確認・判定不可 と、その理由。|「要」のときは PREPEND_JAVA_OPTS に -XX:ActiveProcessorCount=N を追加します。
@AUX|④CPU判定||（判定の要点）
（全体）|判定に使った取り分と CPU 数、推奨する指定。
推奨する指定|-XX:ActiveProcessorCount=N (取り分の vCPU を四捨五入、最小 1)。「要」「要検討」のときだけ載せます。
指定する場所|JBoss の JVM オプション (standalone.conf の JAVA_OPTS、またはタスク定義の環境変数 PREPEND_JAVA_OPTS)。|JAVA_OPTS を環境変数で丸ごと設定すると、standalone.conf の既定値 (-Xms・-Xmx など) が使われなくなります。
このコンテナの CPU の取り分|タスク定義から求めた、このコンテナの CPU (vCPU) と、その求め方 (コンテナ定義の cpu、またはタスクの vCPU ÷ JVM のコンテナの数)。
JVM が認識した CPU 数|JVM が使う CPU 数 (availableProcessors) と、OS のオンライン CPU 数・cgroup の CPU 上限。
@AUX|④CPU判定|CPU 数の比較|CPU 数の比較
（全体）|コンテナの取り分・推奨 (または設定済み) ActiveProcessorCount・推奨コア数 (詳細分析)・JVM 認識 CPU 数・OS オンライン CPU 数・cgroup CPU 上限を並べた表 (「グラフ」シートの棒グラフの元データ)。
項目|比較する CPU 数の名前。
値|数値。
単位|vCPU・個・コア。
補足|出典や指定オプションの補足。
コンテナの取り分|タスク定義または cgroup クォータから求めたこのコンテナの取り分 (vCPU)。
推奨値 (APC)|判定が「要」「要検討」のときの推奨値 (-XX:ActiveProcessorCount=N)。
設定値 (APC)|判定が「設定済み」「要確認」のときの現在の起動引数 (-XX:ActiveProcessorCount=N)。
推奨コア数（詳細分析）|負荷中の 95% 値から算出した必要コア数 (vCPU)。
JVM 認識 CPU 数|JVM が認識している CPU 数 (availableProcessors / VM.info)。
OS オンライン CPU 数|OS から見えるオンラインの CPU 数 (os.cpus_online)。
cgroup CPU 上限|cgroup の CPU クォータから求めた上限 (コア。設定されている環境のみ)。
@AUX|④CPU判定|判定の裏付け|判定の裏付け（性能試験中の実測）
（全体）|取り分より JBoss の CPU 使用量が大きい・実行可能なスレッドが CPU 数を超える・非自発的な切り替えが多いときは、CPU 数を前提にしたスレッド (GC・JIT・HTTP I/O) が CPU を奪い合っています。
項目|実測した値の名前。
最大|期間中の最大。
95% 値|期間中の 95% 値。
平均|期間中の平均。
最小|期間中の最小。
単位|値の単位。
説明|値の意味と元のシート。
JBoss の CPU 使用量|「③CPUスケジューリング」の JBoss のプロセスの CPU 時間 ÷ 経過時間 (コア)。|取り分より大きいときは、CPU を奪い合っています。
うちアプリ|HTTP 処理・HTTP I/O・EE・その他のスレッドの CPU (コア)。
うち GC|GC のスレッドの CPU (ParallelGCThreads・ConcGCThreads は CPU 数から決まる)。
うち JIT|JIT コンパイラーのスレッドの CPU (CICompilerCount は CPU 数から決まる)。
実行可能なスレッド（VM 全体）|/proc/stat の procs_running。|CPU 数を超えると CPU の空き待ちがあります。
JBoss の実行中のスレッド|取得した瞬間に実行中 (R) だった JBoss のスレッドの数。
CPU の steal|ほかの VM に CPU を取られた時間の割合。|95% 値が 10% 以上は注意です。
CPU の待ち（PSI some avg10）|CPU を待ったスレッドがあった時間の割合 (取得できる環境だけ)。|95% 値が 20% 以上は注意です。
非自発的なコンテキストスイッチ|「③JBossスレッド」の、実行中に CPU を取り上げられた回数 (JBoss 全体、毎秒)。
@AUX|④CPU判定|CPU 数から自動で決まる値|CPU 数から自動で決まる値（この JVM の実際の値）
（全体）|JVM・JBoss が起動時に CPU 数を見て決めるスレッド数などの、実際の値。CPU 数を多く見積もると、取り分に対してスレッドが多すぎて CPU を奪い合います。
項目|値の名前。
値|実際の値と、その出どころ (ergonomic = JVM が自動で決めた、command line = 起動引数で指定)。
決まり方|CPU 数との関係。
ActiveProcessorCount|JVM が前提にする CPU 数の指定 (-1 = 指定なし。JVM が CPU 数を自分で決める)。
ParallelGCThreads|GC の並列スレッドの数 (CPU 8 個までは CPU 数と同じ)。
ConcGCThreads|G1 の並行マーキングのスレッドの数 (ParallelGCThreads の約 1/4)。
CICompilerCount|JIT コンパイラーのスレッドの数 (CPU 数の対数に比例)。
gc|GC の種類 (CPU 1 個・メモリ 1792MB 未満では Serial GC が選ばれます)。
UseContainerSupport|コンテナの cgroup の上限を JVM が読むか (既定 true)。
MaxHeapSize|最大ヒープ (バイト)。
IO ワーカーの I/O スレッド|Undertow の I/O スレッドの数 (既定 = CPU 数 × 2)。
IO ワーカーのタスクスレッドの上限|HTTP リクエストを処理するスレッドの上限 (既定 = CPU 数 × 16)。
@AUX|④CPU判定|収集した値|収集した値（cpu_env.csv）
（全体）|perf-metrics.sh が JVM の起動後に 1 回だけ集めた値 (ECS タスクメタデータ v4・/proc・cgroup・jcmd VM.flags / VM.info・オプション無しの新しい JVM)。各項目は下の「④CPU判定の収集した値」の表にあります。
分類 / 項目|cpu_env.csv の分類 (ECS・OS・cgroup・JVM・JVM コンテナ・新しい JVM・判定) と項目。
値|集めた値。
説明|perf-metrics.sh が書いた説明 (cpu_env.csv の note)。
@AUX|収集情報|perf_meta.csv|perf_meta.csv
（全体）|収集開始時の環境・条件と、jboss-cli・jstat・jcmd の接続先・起動方法、ECS タスクメタデータ v4 の値。各キーは下の「収集情報（perf_meta.csv）の項目」の表にあります。|パスワードは perf-metrics.sh が ******** に置き換えています。
分類|収集条件・コンテナ・ECS・OS・JVM・JFR・JBoss・jboss-cli。
項目|キーの日本語の名前 (名前の無いキーはキーのまま)。
値|perf_meta.csv の値。
キー|perf_meta.csv の category.key。
@AUX|収集情報|jvm_info.txt|jvm_info.txt
（全体）|JVM の起動後に jcmd で取得した版・起動引数・フラグ (VM.version・VM.command_line・VM.flags など)。1 列目は行番号、# で始まる行は見出し (太字) です。
@META
perf.version|収集に使った perf-metrics.sh の版。
perf.start_time|収集を始めた時刻 (コンテナの時刻)。
perf.start_epoch|収集を始めた時刻 (UNIX 秒)。
perf.utc_offset|コンテナの時刻の UTC からのずれ (+0900 など)。時刻の換算に使います。
perf.output_dir|perf/ の出力先 (コンテナの中のパス)。
perf.work_dir|収集の作業ディレクトリ (一時ファイルの置き場)。
perf.collectors|動かした収集 (cli・jstat・jcmd・top・ps・proc など)。
perf.cli_interval|① jboss-cli で取得する間隔 (秒)。
perf.jstat_interval|② jstat で取得する間隔 (秒)。
perf.jcmd_interval|② jcmd (ヒープ・コードキャッシュ・NMT・スレッド状態) で取得する間隔 (秒)。
perf.jfr_interval|② JFR の統計イベント (CPU・スレッド・クラスなど) の間隔 (秒)。
perf.top_interval|③ top で取得する間隔 (秒)。
perf.ps_interval|③ ps で取得する間隔 (秒)。
perf.proc_interval|③ /proc (スレッド・FD・TCP・CPU の待ち) を読む間隔 (秒)。
perf.jfr_mode|JFR の記録の始め方 (起動時の JVM オプション・起動後の jcmd など)。
perf.jfr_note|JFR の記録の設定と保存先。
perf.nmt|Native Memory Tracking の設定 (PERF_NMT。summary のとき「②NMT」を作ります)。
perf.threaddump|スレッドダンプの取得の設定。
perf.top_threads|③ top -H で記録するスレッドの件数 (CPU 使用率の高い順)。
perf.statistics_opts|JBoss の統計を有効にする起動引数 (-Dwildfly.*.statistics-enabled=true)。
perf.prepend_java_opts|perf-metrics.sh が PREPEND_JAVA_OPTS に足した JVM オプション (JFR・NMT など)。
container.hostname|コンテナのホスト名。
container.service_name|サービス名 (ログの出力先のパスから)。
container.component_name|コンポーネントの名前。
container.component_role|コンポーネントの役割 (front / back など)。
container.log_id|LOG_ID (タスク専用のログディレクトリの名前。通常 ECS タスク ID)。
container.jboss_home|JBoss のインストール先 (JBOSS_HOME)。
container.cpus_online|OS から見えるオンラインの CPU 数。
container.mem_total_kb|OS から見えるメモリの合計 (KB。Fargate ではタスクの VM のメモリ)。
container.os|コンテナの OS の名前と版。
container.command|JBoss の起動コマンド。
os.top_source|③ top の取得方法 (top コマンド・/proc からの計算など)。
os.ps_source|③ ps の取得方法。
os.proc_sources|③ cgroup の CPU 統計・PSI の読み取り元。
jvm.jcmd_command|jcmd の実行方法 (パス・実行ユーザー)。
jvm.jstat_command|jstat の実行方法。
jvm.jstat_option|jstat のオプション (-gc など)。
jvm.version|JVM の版。
jvm.pid|JBoss の JVM のプロセス ID。
jfr.state|収集開始時の JFR の記録の状態。
cli.controller|jboss-cli の接続先 (管理インターフェースのアドレス・ポート)。
cli.ds_stats_enabled_at_runtime|データソースのプール統計を実行時に有効にした時刻 (起動時に無効だったとき)。
ecs.Cluster|ECS クラスター。
ecs.ServiceName|ECS サービス名。
ecs.TaskARN|タスクの ARN (末尾がタスク ID)。
ecs.Family|タスク定義のファミリー。
ecs.Revision|タスク定義のリビジョン。
ecs.AvailabilityZone|タスクが動いたアベイラビリティーゾーン。
ecs.LaunchType|起動タイプ (FARGATE / EC2)。
ecs.Limits.CPU|タスクの CPU (vCPU)。
ecs.Limits.Memory|タスクのメモリ (MiB)。
ecs.container.Name|コンテナ名。
ecs.container.Limits.CPU|コンテナ定義の cpu (CPU ユニット。1024 = 1 vCPU)。
ecs.container.Limits.Memory|コンテナ定義の memory (MiB)。
ecs.container.Image|コンテナのイメージ。
jboss.product-name|JBoss の製品名 (JBoss EAP・WildFly)。
jboss.product-version|JBoss の製品の版。
jboss.release-version|JBoss のリリースの版。
jboss.server-name|サーバーの名前。
jboss.launch-type|起動の種類 (STANDALONE など)。
jboss.running-mode|動作モード (NORMAL / ADMIN_ONLY)。
jboss.config-file|使っている設定ファイル (standalone.xml など)。
jboss.node-name|ノード名 (jboss.node.name)。
jboss.vm-name|JVM の名前。
jboss.vm-vendor|JVM のベンダー。
jboss.vm-version|JVM の版。
jboss.jvm-start-time|JVM の起動時刻 (UNIX ミリ秒)。
jboss.available-processors|JVM が認識した CPU 数 (availableProcessors)。
@CENV
ecs.launch_type|起動タイプ (FARGATE / EC2)。
ecs.task_cpu_vcpu|タスク定義の cpu (vCPU。1 vCPU = 1024 CPU ユニット)。
ecs.task_memory_mib|タスク定義の memory (MiB)。
ecs.container_name|このコンテナの名前。
ecs.container_cpu_units|コンテナ定義の cpu (CPU ユニット。空欄・64 未満は未指定と見なす)。
ecs.container_memory_mib|コンテナ定義の memory (MiB)。
ecs.containers|タスクのコンテナの一覧 (app = JVM を動かすと見なしたコンテナ、sidecar = 名前・イメージで判別したサイドカー)。
ecs.metadata|ECS タスクメタデータを取得できたか (ECS 外での実行では取得できません)。
ecs.jvm_containers|JVM を動かすコンテナの数 (取り分 = タスクの vCPU ÷ この数。PERF_JVM_CONTAINERS で上書きできます)。
os.nproc|このプロセスが使える CPU 数 (sched_getaffinity)。
os.cpus_online|OS が認識しているオンラインの CPU 数 (Fargate では microVM の vCPU 数)。
os.cpuinfo_processors|/proc/cpuinfo の CPU 数。
os.cpu_model|CPU のモデル名。
os.cpus_allowed_list|JBoss の JVM が使える CPU (EAP の CPU 数は min(availableProcessors, この数))。
os.kernel|カーネルの版。
cgroup.version|cgroup の版 (1 / 2)。
cgroup.cpu.max|cgroup v2 の CPU の上限 (クォータ 周期。max = 上限なし)。
cgroup.cpu.weight|cgroup v2 の CPU の比率 (シェア。上限ではありません)。
cgroup.cpuset.cpus.effective|使える CPU の番号。
cgroup.memory.max|cgroup v2 のメモリの上限。
cgroup.cpu.pressure|PSI (CPU の待ち)。
cgroup.cpu.cfs_quota_us|cgroup v1 の CPU のクォータ (-1 = 上限なし)。
cgroup.cpu.cfs_period_us|cgroup v1 の CPU の周期。
cgroup.cpu.shares|cgroup v1 の CPU の比率 (シェア。上限ではありません)。
cgroup.memory.limit_in_bytes|cgroup v1 のメモリの上限。
cgroup.cpu_quota_cores|クォータから求めた CPU の上限 (空欄 = 上限なし。Fargate は CPU シェアで配分し、クォータを使いません)。
jvm.gc|使っている GC の種類。
jvm.available_processors|jboss-cli の platform-mbean で読んだ、JVM が認識した CPU 数 (Runtime.availableProcessors())。
jvm.initial_active_processors|jcmd VM.info の CPU 行 (JVM がコンテナと判定していないときは、OS の CPU 数をそのまま使います)。
jvm.ActiveProcessorCount|-XX:ActiveProcessorCount の値 (-1 = 指定なし)。
jvm.ParallelGCThreads|GC の並列スレッドの数。
jvm.ConcGCThreads|G1 の並行マーキングのスレッドの数。
jvm.CICompilerCount|JIT コンパイラーのスレッドの数。
jvm.UseContainerSupport|コンテナの cgroup の上限を JVM が読むか。
jvm.MaxHeapSize|最大ヒープ (バイト)。
jvm.MaxRAMPercentage|最大ヒープを物理メモリの何 % にするか (-XX:MaxRAMPercentage)。
probe.containerized|新しい JVM がコンテナと判定したか (false = cgroup に CPU / メモリの上限が無い)。
probe.os_container_log|新しい JVM の -Xlog:os+container=debug (CPU 数を決めた経緯)。
probe.default_flags|オプション無しの JVM がこのコンテナで選ぶ値。
judgement.result|判定 (要 / 要検討 / 不要 / 設定済み / 要確認 / 判定不可)。
judgement.recommended_active_processor_count|推奨する -XX:ActiveProcessorCount の目安 (取り分を四捨五入、最小 1)。
judgement.share_vcpu|このコンテナの CPU の取り分 (vCPU)。
judgement.share_source|このコンテナの CPU の取り分の出典 (container = コンテナ定義の cpu / task-split = タスク vCPU の按分 / cgroup-quota = cgroup のクォータ / 空欄 = 不明)。
judgement.jvm_cpus|JVM が認識した CPU 数。
judgement.message|判定の理由。
@NMT
Java Heap|ヒープ。
Class|クラスの情報 (メタスペース)。
Metaspace|メタスペース。
Thread|スレッドのスタック (スレッドの数に比例)。
Code|JIT でコンパイルしたコード (コードキャッシュ)。
GC|GC の管理領域 (G1 のリージョンの管理など)。
Compiler|JIT コンパイラーの作業領域。
Internal|JVM 内部の領域。
Other|ダイレクトバッファ (NIO) など。
Symbol|クラス名・メソッド名・文字列定数。
Native Memory Tracking|NMT 自身の管理領域。
Shared class space|クラスデータの共有 (CDS) の領域。
Arena Chunk|JVM の一時的な作業領域。
Module|モジュールの情報。
Synchronizer|ロックの管理。
Object Monitors|synchronized のモニター。
Safepoint|セーフポイントの管理。
Serviceability|JVMTI・管理機能。
Logging|JVM のログ。
Arguments|起動引数。
Statistics|統計。
String Deduplication|文字列の重複排除。
Tracing|JFR などのトレース。
@GROUP
http-task|HTTP リクエストを処理するスレッド (default task-N)
http-io|HTTP の通信 (I/O) のスレッド (default I/O-N)
ee-ejb|EE の管理エグゼキューター・EJB のスレッド
jboss|JBoss 内部のスレッド (MSC・管理・デプロイ・トランザクションの回復など)
gc|GC のスレッド
jit|JIT コンパイラーのスレッド (C1・C2)
jfr|JFR (Flight Recorder) のスレッド
vm|JVM 内部のスレッド (VM Thread・Service Thread など)
jvm|JVM 内部の Java スレッド (Reference Handler・Finalizer・Service Thread など。perf-metrics.sh 3.1.0 までの収集では JIT コンパイラー・JFR のスレッドも含む)
other|その他のスレッド (アプリが作ったスレッドなど)
@COL|①DB接続プール
name|データソースの名前 (jboss-cli の data-source / xa-data-source)。
type|ds = 通常のデータソース、xa = XA データソース (2 フェーズコミット)。
in|取得した瞬間に、アプリが借りて使っていた接続の数。
ac|計測時点でプールにある物理接続の数 (使用中 + アイドル)。
id|計測時点で使われず、プールで待機している物理接続の数。
av|計測時点の AvailableCount の CSV 値。既定の IronJacamar 実装では、統計のプール上限と使用中の差です。物理接続のアイドル数は IdleCount で読みます。
mx|max-pool-size の設定値。XA を分ける場合は 1 サブプールの設定上限です。未設定は既定値 20。
us|使用中 ÷ max-pool-size の設定値。XA を分けた場合の合計上限に対する使用率は「サブプール考慮」欄で読みます。
spn|上限の計算に使うプール数。XA の no-tx-separate-pool=true は、トランザクションに参加する接続用と参加しない接続用で 2。それ以外は 1。
spmx|max-pool-size × プール数。両サブプールが設定上限まで物理接続を保管した場合の合計です。
spav|合計上限 − 計測時点の使用中 (下限 0)。容量の比較用の推定値です。サブプール別の空き枠や、同時に貸し出せる数はこの計算から分かりません。
spus|計測時点の使用中 ÷ 合計上限。低い値でも、サブプールや同時貸出の上限により待ちが発生することがあります。
wd|前回の有効な計測から今回までに接続取得を待ったリクエストの件数 (Δ WaitCount)。例えば 10 秒間隔で 5 と出たら、その 10 秒間に 5 件の待ちが発生した意味です。
fd|取得タイムアウト (blocking-timeout-wait-millis) まで待っても接続を取れなかった回数。アプリでは例外 (IJ000453 など) になります。
bw|区間に空き接続を待った時間の合計 ÷ 経過時間 (2.0 = 平均して 2 スレッドが待っていた)。
uc|区間に接続を使っていた時間の合計 ÷ 経過時間 (区間の平均の同時使用数)。必要な接続数の計算に使います。
gt|区間に接続の取得 (待ちを含む) にかかった時間の合計。
wc|接続取得を待ったリクエストの件数 (統計の有効化またはリセットからの累計)。選択した計測期間の待ちを読む場合は「待ち発生（件）」を使います。
fc|統計の有効化からの取得失敗の回数 (累計)。
mw|同時に待っていたスレッドの最大 (累計)。
mu|同時に使われた接続の最大 (取得の合間を含む、累計)。
ag|接続の取得にかかった平均時間 (統計の有効化からの平均)。
mg|接続の取得にかかった最大時間。
ab|空き接続を待った平均時間。
mwt|空き接続を待った最大時間。
au|1 回の取得で接続を使っていた (借りていた) 平均時間。長いほど多くの接続が必要になります。
mut|1 回の取得で接続を使っていた最大時間。極端に長いときはクローズ漏れ・長いトランザクションの疑い。
mc|物理接続の作成にかかった最大時間。
cr|区間に作成した物理接続の数。負荷の立ち上がりで多いときは最小プール・prefill を検討します。
de|区間に破棄した物理接続の数。
to|区間にアイドルのため破棄した物理接続の数 (idle-timeout-minutes)。
xc|区間の XA のコミットの回数。
xr|区間の XA のロールバックの回数。
xp|区間の XA のプリペア (2 フェーズコミットの第 1 段階) の回数。
xcm|XA のコミットにかかった最大時間 (累計)。
mn|最小プール (min-pool-size)。空欄は未設定 (= 0)。
bt|取得タイムアウト (blocking-timeout-wait-millis)。空欄は既定値 30000 ms。
vom|貸出の直前に接続を検証するか (validate-on-match)。background-validation と同時に true にしない、と JBoss EAP 6.4 / 7.0 の公式ドキュメントは定めています。EAP 8.1 の設定ガイドの例も、どちらか一方だけを true にしています。
bgv|一定周期でプール内の接続を検証するか (background-validation)。validate-on-match と同時に true にしない、と上と同じドキュメントが定めています。
bgm|定期検証の周期 (background-validation-millis、ミリ秒)。
idle|使われない物理接続をプールに残す時間 (idle-timeout-minutes、分)。途中のプロキシの無通信切断より長いと、プール内の接続が先に切られることがあります。プロキシの秒数はこの列にはありません。
uff|検証に失敗した接続を、待たずに捨てるか (use-fast-fail)。false のときは取得タイムアウトまで待つことがあります。
nsp|CSV に記録された no-tx-separate-pool。true の XA では、トランザクションに参加する接続と参加しない接続を分けて保管します。出力条件で true / false を選ぶと、XA の計算にはその指定を使います。
jn|JNDI 名 (アプリが接続を探す名前)。
se|プールの統計の有効 / 無効 (statistics-enabled)。false のときは使用数・待ちが 0 のままです。
@COL|①HTTP
l|Undertow のサーバー / リスナーの種類 (http・https・ajp) / リスナー名。
rq|区間に処理したリクエストの数。
rps|1 秒あたりのリクエスト数 (スループット)。
er|区間のエラー (Undertow が返した HTTP 500 応答、error-count。502/503/504 や LB 応答は含まない) の数。
erp|区間のエラー ÷ 区間のリクエスト。
avg|区間の 1 リクエストあたりの平均処理時間。リスナーの record-request-start-time=true のときだけ値が入ります。
max|最大の処理時間 (統計の有効化から)。record-request-start-time=true のときだけ値が入ります。
tot|リクエスト数の累計。
etot|エラー数の累計。
st|Undertow の統計の有効 / 無効 (statistics-enabled)。
rr|処理時間の記録 (record-request-start-time) の有効 / 無効。
@COL|①セッション
dep|デプロイメント (war・ear) の名前。
ctx|コンテキストルート (URL のパス)。
act|アクティブな HTTP セッションの数。
hi|同時のセッション数の最大 (累計)。
mx|セッション数の上限 (max-active-sessions)。-1 は無制限。
cr|区間に作成したセッションの数。
crs|1 秒あたりのセッションの作成数。リクエスト数に近いときはセッションを作りすぎています。
ex|区間に期限切れになったセッションの数。
rj|区間に上限を超えて拒否したセッションの数。
avg|期限切れになったセッションの平均の生存時間 (秒)。
max|期限切れになったセッションの最大の生存時間 (秒)。
ctot|セッションの作成の累計。
@COL|①スレッドプール
ty|ejb3 = EJB のスレッドプール、ee-executor = EE の管理エグゼキューター、ee-scheduled = EE のスケジュールエグゼキューター。
pl|スレッドプールの名前。
ac|タスクを実行しているスレッドの数。
cu|プールにある (作成済みの) スレッドの数。
lg|同時のスレッド数の最大 (EJB = largest-thread-count、EE = max-thread-count)。
mx|スレッド数の上限 (max-threads)。
q|キューで実行を待っているタスクの数。
hg|hung-task-threshold を超えて動き続けているスレッドの数 (EE だけ)。
cp|区間に完了したタスクの数。
rj|区間に拒否したタスクの数 (EJB だけ)。
tk|受け付けたタスクの累計。
@COL|①IOワーカー
wk|IO ワーカーの名前 (通常 default)。HTTP リクエストを処理するスレッドを持ちます。
bt|HTTP リクエストを処理中のタスクスレッド (default task-N) の数。
mp|タスクスレッドの上限 (max-pool-size。既定は JVM が認識した CPU 数 × 16)。
tu|使用中 ÷ 上限。上限に達するとリクエストはキューで待ちます。
cp|タスクスレッドのコア数 (core-pool-size)。
q|処理を待っているリクエストの数 (キュー)。
io|I/O スレッド (default I/O-N) の数。既定は CPU 数 × 2。
cc|このワーカーの HTTP 接続の数。
tmx|設定の task-max-threads (空欄は既定値)。
tcr|設定の task-core-threads。
ios|設定の io-threads。
@COL|①トランザクション
n|区間に開始したトランザクションの数。
c|区間にコミットしたトランザクションの数。
tps|1 秒あたりのコミット数。
a|区間に中断 (ロールバック) したトランザクションの数。
to|区間にタイムアウトしたトランザクションの数。
ar|区間にアプリの指示でロールバックした数。
rr|区間にリソース (DB など) の都合でロールバックした数。
sr|区間にシステム (Narayana) がロールバックした数。
hs|区間のヒューリスティック (2 フェーズコミットの結果が参加者の間で食い違った) の数。
ns|区間のネストしたトランザクションの数。
inf|実行中のトランザクションの数。
act|平均コミット時間 (統計の有効化からの平均。ナノ秒の値をミリ秒に換算)。
tot|開始したトランザクションの累計。
se|トランザクションの統計の有効 / 無効。
@COL|①JVM（CLI）
ok|jboss-cli で値を取得できたか (1 = 成功、0 = 応答なし: 高負荷・長い GC 停止・停止中)。
ms|jboss-cli の 1 回の取得にかかった時間。
ss|サーバーの状態 (正規の値: starting / running / reload-required / restart-required / stopping)。
sus|一時停止の状態 (RUNNING / SUSPENDED)。
ar|同時に処理しているリクエストの数 (request-controller の active-requests)。
rte|リトルの法則 (処理中のリクエスト数 = 毎秒のリクエスト × 平均応答時間) による、区間ごとのサーバーの中での平均応答時間の推定 (ミリ秒)。処理中のリクエスト ÷ 同じ時刻の全リスナーのリクエスト 毎秒 × 1000。負荷中 (リクエスト 毎秒が最大の 10% 以上) の区間だけ値が入ります。Undertow の処理時間 (record-request-start-time) を記録していなくても分かる目安で、取得の瞬間の値から求めるため区間ごとに上下します。
lt|JVM の Java スレッドの数。
dt|デーモンスレッドの数。
pt|JVM の起動からのスレッド数の最大。
os|同じ時刻の /proc/<pid>/status の Threads (JVM 内部のスレッドを含む)。
st|区間に開始したスレッドの数。多いときはスレッドを作っては捨てています。
cl|ロードされているクラスの数。
clu|区間にアンロードされたクラスの数。
hu|ヒープの使用量。
hc|ヒープの確保量 (committed)。
hm|ヒープの上限 (-Xmx)。
hp|ヒープ使用 ÷ 上限。
nu|ヒープ以外 (メタスペース・コードキャッシュなど) の使用量。
nc|ヒープ以外の確保量。
dbc|NIO のダイレクトバッファの個数。
dbu|NIO のダイレクトバッファの使用量 (ヒープ外のメモリ)。
mbc|NIO のマップドバッファの個数。
mbu|NIO のマップドバッファの使用量。
ap|JVM が認識した CPU 数 (availableProcessors。GC・JIT・Undertow のスレッド数の元になる)。
la|OS のロードアベレージ (1 分)。
@COL|②ヒープ・GC（jstat）
up|JVM の起動からの経過秒。
hu|ヒープの使用量の合計 (Eden + Survivor + Old)。
hc|ヒープの容量の合計。
eu|Eden (新しいオブジェクトを置く領域) の使用量。
ec|Eden の容量。
su|Survivor (Young GC を生き延びたオブジェクト) の使用量。
sc|Survivor の容量。
ou|Old (長く生きるオブジェクト) の使用量。
oc|Old の容量。G1 は使用量に合わせて伸び縮みします。
op|Old 使用 ÷ Old 容量 (G1 は容量が伸び縮みするため参考値)。
opm|Old 使用 ÷ 最大ヒープ (最大ヒープが分かるときだけ)。G1 の Old の逼迫はこちらで見ます。
mu|メタスペース (クラスの情報) の使用量。
mc|メタスペースの容量。
cu|圧縮クラス空間 (Compressed Class Space) の使用量。
yn|区間の Young GC の回数。
yt|区間の Young GC の時間 (秒をミリ秒に換算)。
ya|区間の Young GC 1 回あたりの平均停止時間 (区間の Young GC の時間 ÷ 回数)。期間全体の平均停止は、時間と回数の両方が得られた同じ区間の増分合計から求め、サマリーの主要指標の備考に載せます。
fn|区間の Full GC の回数。
ft|区間の Full GC の時間。
cn|区間の Concurrent GC の停止の回数 (jstat の CGC)。G1 では並行マーキングの中でアプリを止める Remark・Cleanup の回数で、1 回の並行マーキングで 2 回増えます (並行マーキングの回数ではありません)。
ct|区間の Concurrent GC の停止時間 (jstat の CGCT。G1 の Remark・Cleanup でアプリが止まった時間)。アプリと並行して動く時間は含みません (並行マーキングの所要は ②GC（JFR）の G1Old の「開始〜終了」)。
gt|区間の GC の時間の合計。
gr|区間の GC 時間 ÷ 経過時間 (アプリが止まっていた割合の目安)。経過時間は JVM の稼働秒 (uptime_s) の差です (GC 時間と同じ瞬間の値のため、1 秒単位の取得時刻の差より正確)。
lc|区間で最後に起きた GC の原因 (G1 Evacuation Pause・Allocation Failure・System.gc() など)。同じ区間に Young GC があると、Full GC の原因とは限りません。
spn|区間のセーフポイント (JVM が全スレッドを止める点) の回数。
spt|区間のセーフポイントでの停止時間 (GC 以外の停止も含む)。
sps|区間のセーフポイントの同期待ち (全スレッドが止まるまで) の時間。
spr|区間のセーフポイント停止 ÷ 経過時間 (経過時間は JVM の稼働秒 uptime_s の差)。
cmp|区間に JIT でコンパイルしたメソッドの数。
cmt|区間の JIT コンパイルの時間。
thr|ライブスレッドの数。
cls|ロード済みのクラスの数。
ucl|区間にアンロードしたクラスの数。
yc|Young GC の回数の累計。
fc|Full GC の回数の累計。
cc|Concurrent GC の停止 (G1 の Remark・Cleanup) の回数の累計。
gc|GC の時間の累計 (秒)。
@COL|②ヒープ（jcmd）
gc|使っている GC の種類 (G1・Parallel・Serial・ZGC など)。
ht|ヒープの確保量 (total)。
hu|ヒープの使用量。
hcm|ヒープのコミット量 (ZGC などが出力)。
hr|ヒープの予約量 (reserved)。
rs|G1 のリージョン (区画) の大きさ。
yr|Young に使っているリージョンの数 (G1 の young。Eden と Survivor の合計で、Survivor 数を含みます)。
yk|Young に使っている量 (Eden + Survivor。Survivor の量を含みます)。
sr|Survivor に使っているリージョンの数。
sk|Survivor に使っている量。
ygt|Young 世代の確保量 (Parallel・Serial)。
ygu|Young 世代の使用量。
ogt|Old 世代の確保量。
ogu|Old 世代の使用量。
mu|メタスペースの使用量。
mc|メタスペースのコミット量。
mr|メタスペースの予約量。
cu|クラス空間 (メタスペースの一部) の使用量。
cc|クラス空間のコミット量。
cr|クラス空間の予約量。
jm|jcmd GC.heap_info の応答時間。
@COL|②コードキャッシュ
sg|コードキャッシュのセグメント (profiled nmethods = 途中段階のコード、non-profiled nmethods = 最適化済みのコード、non-nmethods = JVM 内部のコード)。
sz|セグメントの大きさ。
us|使用量。
mu|使用量の最大。
fr|空き。
ur|使用 ÷ サイズ。
nm|コンパイル済みのメソッド (nmethod) の数。
fc|コードキャッシュが満杯になった回数。満杯になると JIT コンパイルが止まり、処理が遅くなります。
@COL|②NMT
tr|JVM が予約したネイティブメモリの合計。
tc|JVM が実際に確保 (コミット) したネイティブメモリの合計。
@COL|②スレッド状態
at|Java スレッドの合計。
ar|RUNNABLE (実行中または CPU 待ち) のスレッド。
ab|BLOCKED (synchronized のロックの取得待ち) のスレッド。
aw|WAITING (別のスレッドの通知を待っている) のスレッド。
atw|TIMED_WAITING (時間を区切って待っている) のスレッド。
abz|仕事を待っていない (アイドルのスレッドプールの待ちを除いた) スレッド。
dbw|IronJacamar のプールで空き接続を待っているスレッド (DB 接続待ち)。
@COL|②GC（JFR）
t|GC の開始日時 (JFR のイベントの時刻)。
id|GC の通し番号 (gc_id)。
nm|GC の種類 (G1New・G1Old・ParallelScavenge など)。
cs|GC の原因 (G1 Evacuation Pause・Allocation Failure・System.gc()・Metadata GC Threshold・G1 Humongous Allocation など)。
sp|アプリのスレッドが止まった時間の合計。
lp|1 回の停止の最大。
du|GC の開始から終了まで (G1 の並行マーキングなど、アプリと並行して動く時間を含む)。
hb|GC の前のヒープの使用量。
ha|GC の後のヒープの使用量。期間の後半の最小値がライブデータ量 (最大ヒープを決める基準) の目安です。
hf|GC で回収した量 (GC 前 − GC 後)。G1 の並行マーキング (G1Old) など、アプリと並行して動く GC は GC 前を開始時・GC 後を終了時に記録するため、その間に作られたオブジェクトの分だけ少なく (負の値にも) なります。
hc|ヒープの確保量。
mh|最大ヒープ (グラフの基準線。最大ヒープが分かるときだけ)。
jsm|JVM の起動時刻 (UNIX エポックミリ秒、jdk.JVMInformation の jvmStartTime。JVM 再起動時の GC 番号衝突・割り当て速度の誤結合を防ぐ識別子)。
@COL|②JVM統計（JFR）
ju|JVM プロセスの CPU 使用率 (user。この JVM が見ている CPU 全体を 100%)。
js|JVM プロセスの CPU 使用率 (system)。
jt|JVM プロセスの CPU 使用率 (user + system)。
mt|マシン全体の CPU 使用率。
ta|アクティブなスレッドの数。
td|デーモンスレッドの数。
tp|スレッド数の最大。
tst|区間に開始したスレッドの数。
cl|ロードされているクラスの数 (ロード - アンロード)。
cld|区間にロードしたクラスの数。
cmp|区間の JIT コンパイルの数。
osr|区間の OSR コンパイル (ループの途中でコンパイル済みのコードに切り替える) の数。
bo|区間のコンパイルの中止 (bailout) の数。
inv|区間の最適化の取り消し (無効化) の数。
ctm|区間の JIT コンパイルの時間。
ccf|コードキャッシュの空き。
ccu|コードキャッシュが満杯になった回数。
ex|区間に作られた例外 (Throwable) の数。スタックトレースの作成は重い処理です。
exs|1 秒あたりの例外の数。
cs|OS 全体の 1 秒あたりのコンテキストスイッチの回数。
rss|JVM プロセスが実際に使っている物理メモリ (RSS)。
rsp|RSS の最大。
dbc|ダイレクトバッファの個数。
dbu|ダイレクトバッファの使用量。
nr|NMT の予約量の合計 (NMT が有効なときだけ)。
nc|NMT のコミット量の合計 (NMT が有効なときだけ)。
ths|区間に cgroup の CPU 上限で止められた回数 (コンテナとして CPU の上限があるときだけ)。
tms|区間に cgroup の CPU 上限で止められた時間。
@COL|③top概要
l1|ロードアベレージ 1 分 (実行中・実行待ちのプロセス数の平均)。CPU 数より大きいと CPU の待ちがあります。
l5|ロードアベレージ 5 分。
l15|ロードアベレージ 15 分。
tt|プロセス (タスク) の数。
tr|実行中のプロセスの数。
ts|スリープ中のプロセスの数。
tz|ゾンビ (終了したが回収されていない) プロセスの数。
us|ユーザー空間 (アプリ) の CPU 時間の割合 (VM の全 CPU = 100%)。
sy|カーネルの CPU 時間の割合。
ni|nice 値を変えたプロセスの CPU 時間の割合。
id|アイドルの割合。
wa|I/O 待ちの割合。
hi|ハードウェア割り込みの割合。
si|ソフトウェア割り込みの割合。
st|steal (ほかの VM に CPU を取られた時間) の割合。
pj|JBoss の JVM の %CPU (1 コア = 100%)。
pc|収集処理 (jboss-cli・jstat・jcmd・perf-metrics) の %CPU の合計 (このレポートのための収集の負荷)。
po|その他のプロセスの %CPU の合計。
t1|同じ時刻の「③topスレッド」(os_top_threads.csv) のうち、最も CPU% が高かった 1 スレッドの値 (1 コア = 100%)。
tsum|同じ時刻の「③topスレッド」(os_top_threads.csv) に記録された上位スレッドの CPU% の合計 (1 コア = 100%)。
mt|VM 全体のメモリ (参考。Container Insights で確認できます)。
mu|VM 全体の使用メモリ (参考)。
ma|VM 全体の利用可能なメモリ (参考)。
swu|スワップの使用量 (参考)。
@COL|③topプロセス
pid|プロセス ID。
rl|役割 (jboss = JBoss の JVM、jboss-cli・jstat・jcmd・perf-metrics = 収集処理、standalone.sh = 起動スクリプト、other = その他)。
us|実行ユーザー。
st|プロセスの状態 (R = 実行中、S = スリープ、D = ディスク待ち、Z = ゾンビ)。
pr|スケジューリングの優先度。
ni|nice 値。
cpu|取得間隔の平均の CPU 使用率 (1 コア = 100%)。
mem|メモリ使用率。
res|物理メモリの使用量 (RES)。
shr|共有メモリ (SHR)。
virt|仮想メモリ (VIRT)。
tm|起動からの CPU 時間。
cmd|コマンド。
@COL|③topスレッド
rk|CPU 使用率の順位。
tid|スレッド ID。スレッドダンプの nid (16 進) と突き合わせられます。
nm|スレッド名 (Linux の制限で 15 文字まで)。
gp|スレッド名から分類した用途 (HTTP 処理・HTTP I/O・GC・JIT など)。
st|スレッドの状態 (R・S・D)。
cpu|スレッドの CPU 使用率 (1 コア = 100%)。
tm|スレッドの CPU 時間。
@COL|③ps
pid|プロセス ID。
ppid|親プロセスの ID。
rl|役割 (③topプロセス と同じ分類)。
us|実行ユーザー。
st|プロセスの状態 (STAT)。
nl|スレッド数 (NLWP)。
rss|物理メモリの使用量 (RSS)。
vsz|仮想メモリ (VSZ)。
pc|ps の %CPU (起動からの平均。今の負荷は ③topプロセス を見ます)。
pm|メモリ使用率。
et|起動からの経過秒。
ct|起動からの CPU 時間 (秒)。
cmd|コマンドライン。
@COL|③JBossスレッド
at|JBoss の JVM のスレッドの数。
ar|実行中 (R) のスレッドの数。
ad|ディスク待ち (D) のスレッドの数。
ac|JBoss が区間に使った CPU 時間 ÷ 経過時間 (1.0 = 1 コアを使い切り)。
av|1 秒あたりの非自発的なコンテキストスイッチ (実行中に CPU を取り上げられた回数)。多いと CPU 不足です。
@COL|③FD・TCP
pid|JBoss の PID。
th|JBoss のスレッドの数。
fd|開いているファイル記述子の数 (ソケットを含む)。
fl|ファイル記述子の上限 (ulimit -n)。
fr|使用中 ÷ 上限。
te|確立 (ESTABLISHED) した TCP 接続の数。
ti|確立した接続のうち、JBoss が待ち受けているポートへの接続 (JMeter などから)。
to|確立した接続のうち、JBoss から外への接続 (DB など)。
cw|CLOSE_WAIT (相手が切断したのに JBoss 側でまだ閉じていない) の接続の数。増え続けるならクローズ漏れ。
li|待ち受け (LISTEN) のソケットの数。
ot|その他の状態の TCP ソケットの数。
tsk|JBoss が持っている TCP ソケットの合計。
tw|TIME_WAIT の接続の数 (持ち主のプロセスが無いためタスク全体の数)。
op|送信側の接続の、相手のポートごとの数 (上位 5)。
ip|受信側の接続の、自分のポートごとの数 (上位 5)。
rss|JBoss の物理メモリの使用量 (VmRSS、参考)。
hwm|RSS の最大 (VmHWM、参考)。
ra|RSS のうち匿名メモリ (ヒープなど)。
rf|RSS のうちファイル (共有ライブラリ・jar など)。
@COL|③CPUスケジューリング
cpus|OS から見えるオンラインの CPU 数。
jc|JBoss のプロセスが区間に使った CPU 時間 ÷ 経過時間 (コア)。
ap|アプリのスレッド (HTTP 処理・HTTP I/O・EE・その他) の CPU (コア)。
gc|GC スレッドの CPU (コア)。
jit|JIT コンパイラーのスレッドの CPU (コア)。
sh|タスク定義から求めたこのコンテナの CPU の取り分 (vCPU。グラフの基準線)。cpu_env.csv、無ければ perf_meta.csv・collector.log から求めたときだけ。
jv|JVM が前提にしている CPU の数 (グラフの基準線。分かるときだけ)。
jcr|JBoss の CPU 使用量 (合計、コア) ÷ 取り分 (vCPU) × 100。100% が取り分ちょうど (取り分が分かる場合のみ)。
jr|JBoss のスレッドのうち実行中 (R) の数。
pr|VM 全体の実行可能なスレッドの数 (CPU を使っている・待っている)。CPU 数を超えると CPU の待ちがあります。
pb|VM 全体の I/O 待ち (D) のスレッドの数。
l1|ロードアベレージ (1 分)。
cu|user の割合 (VM の全 CPU = 100%)。
cn|nice の割合。
cs|system の割合。
cw|iowait の割合。
ci|irq の割合。
csi|softirq の割合。
cst|steal (ほかの VM に CPU を取られた時間) の割合。
cid|idle の割合。
ctx|OS 全体の 1 秒あたりのコンテキストスイッチの回数。
ps|PSI some avg10: 直近 10 秒に、一部のタスクが CPU を待った時間の割合 (空欄 = この環境では取得できない)。
pf|PSI full avg10: 直近 10 秒に、すべてのタスクが CPU を待った時間の割合。
pm|区間に CPU を待った時間 (PSI some の増分)。
cp|区間の cgroup の CPU の周期 (CFS period) の数。
ct|区間に CPU の上限で止められた周期の数。
ctm|区間に CPU の上限で止められた時間。
@COL|収集ログ
tm|行の先頭の日時 (コンテナの時刻のまま)。
cp|ログを書いた収集 (start・cli・jstat・jcmd・top・ps・proc・stop・threaddump など)。
lv|INFO = 情報、WARN = 一時的な失敗や設定の注意 (収集は続けています)、ERROR = エラー、RESULT = ④ の判定結果。
ms|ログのメッセージ。行の形式が違う行は、行全体をそのまま載せます。
@EXTRA|収集ログ
tm|すべての行で空欄なら、この列は載せません (行の形式が「日時 [perf-metrics] [収集] レベル 内容」でないとき)。
cp|すべての行で空欄なら、この列は載せません。
lv|すべての行で空欄なら、この列は載せません (そのときは WARN / ERROR の件数を所見に出しません)。
ms|時刻・収集・レベルの列がすべて空欄のときは、この列だけを載せます。
@GLOS
サブプール|1 つの XA データソースの接続を、トランザクションに参加する用途と参加しない用途で分けて保管する場所です。max-pool-size が 20 なら合計保管上限は 40 本です。CSV の統計はデータソース全体の値です。|①DB接続プール・サマリー
WaitCount の区間差分 (Δ)|前回の有効な計測から今回までに、接続取得を待ったリクエストの件数です。使用中 (InUseCount)・アクティブ (ActiveCount)・アイドル (IdleCount)・取得可能 (AvailableCount) は今回の計測時点の値です。|①DB接続プール・グラフ・サマリー
区間|前回の取得から今回の取得までの間。累計のカウンタは前回からの増分 (Δ) を区間の値にします。値が取れなかった回は飛ばし、次に値が取れた回に、その前に値が取れた回からの増分を載せます。値が減ったとき (再起動・統計のクリア) は、その回の値をそのまま増分とします。|データシート全般
毎秒|区間の増分 ÷ 経過秒。|データシート全般
累計|統計の有効化 (または JVM の起動) からの合計・最大。|データシート全般
95% 値|期間中の取得値を小さい順に並べたとき 95% の位置にある値。ときどき起きる最大値に引きずられない「ほぼ最大」。|サマリー
負荷中|JBoss の CPU 使用量が期間中の最大の 25% 以上 (かつ 0.05 コア以上) だった取得。推奨コア数の計算に使います。|サマリー (詳細分析: CPU)
取り分|タスク定義から求めた、このコンテナが使える CPU (vCPU)。Fargate は CPU を上限 (クォータ) ではなくシェア (取り分の比率) で配分するため、ほかのコンテナが CPU を使っていないと取り分を超えて使えます。|③CPUスケジューリング・④CPU判定
vCPU・CPU ユニット|ECS の CPU の単位。1 vCPU = 1024 CPU ユニット。|サマリー・④CPU判定
CPU%（1 コア = 100）|top・ps のプロセス・スレッドの CPU 使用率。1 コアを使い切ると 100% で、2 コアを使えば 200% になります (最大は CPU 数 × 100%)。|③top概要・③topプロセス・③topスレッド・③ps
CPU（%、全 CPU）|VM の CPU 全体を 100% とした内訳 (user・system・iowait・steal・idle などを足すと 100%)。JFR の JVM の CPU も、その JVM が見ているマシン全体を 100% とした値です (4 CPU で 1 コアを使い切ると 25%)。CPU%（1 コア = 100）とはそのまま比べられません。|③top概要・③CPUスケジューリング・②JVM統計（JFR）
CPU（コア）|% ではなく CPU の個数。1.00 = CPU 1 個を使い切った量 (CPU% ÷ 100)。取り分 (vCPU) と同じ単位で比べます。|③CPUスケジューリング・③JBossスレッド・サマリー
ActiveProcessorCount|JVM が前提にする CPU 数を指定する JVM オプション (-XX:ActiveProcessorCount=N)。GC・JIT・Undertow のスレッド数がこの数から決まります。|サマリー・④CPU判定
ライブデータ量|GC で回収できない (使われ続けている) オブジェクトの量。期間の後半の GC 直後のヒープ・Old 使用量の最小値から推定します。最大ヒープはその 3〜4 倍が目安。|サマリー (詳細分析: ヒープ)・②GC（JFR）
GC 時間率|区間の GC の時間 ÷ 経過時間。アプリが止まっていた割合の目安で、5% 以上は注意。|②ヒープ・GC（jstat）
Young GC・Full GC・Concurrent GC|Young GC = 新しいオブジェクトの領域だけを回収、Full GC = ヒープ全体を回収 (長い停止、要対応)、Concurrent GC = アプリと並行して動く GC の処理 (G1 の並行マーキングなど)。jstat の CGC・CGCT はその中でアプリを止める停止 (G1 の Remark・Cleanup。1 回の並行マーキングで 2 回) の回数・時間で、並行して動く時間は含みません。|②ヒープ・GC（jstat）・②GC（JFR）
Humongous|G1 でリージョンの半分以上の大きさのオブジェクト。多いと GC が増えます。|②GC（JFR）
セーフポイント|JVM が全スレッドを止める点 (GC・最適化の取り消し・スレッドダンプなど)。停止はアプリの応答時間に表れます。|②ヒープ・GC（jstat）・②JFR上位
JIT・コードキャッシュ|JIT = 実行中にメソッドを機械語にコンパイルする仕組み (C1・C2)。コードキャッシュ = コンパイルしたコードの置き場。満杯になると JIT が止まります。|②コードキャッシュ・②JVM統計（JFR）
メタスペース|クラスの情報を置くヒープ外の領域。|②ヒープ・GC（jstat）・②ヒープ（jcmd）
NMT (Native Memory Tracking)|JVM のヒープ外を含むメモリの内訳を記録する機能。PERF_NMT=summary で有効になります (JVM が数 % 重くなる)。|②NMT
RSS|プロセスが実際に使っている物理メモリ。コンテナのメモリ上限と比べます。|③FD・TCP・②JVM統計（JFR）
JFR (Java Flight Recorder)|JVM の記録機能。GC・CPU・ロック・I/O などのイベントを .jfr に記録します。perf-metrics.sh jfr-csv または -ConvertJfr で CSV にします。|②GC（JFR）・②JVM統計（JFR）・②JFR上位・②JFR記録
PSI|Pressure Stall Information。CPU を待った時間の割合 (some = 一部のタスクが待った、full = 全タスクが待った)。使える環境だけ。|③CPUスケジューリング
steal|ほかの VM に CPU を取られた時間の割合。多いとホストの CPU が混んでいます。|③top概要・③CPUスケジューリング
スロットリング|cgroup の CPU の上限 (クォータ) で止められた時間。|③CPUスケジューリング・②JVM統計（JFR）
非自発的なコンテキストスイッチ|スレッドが実行中に CPU を取り上げられた回数。多いと CPU が足りていません。|③JBossスレッド
ロードアベレージ|実行中・実行待ち (・ディスク待ち) のプロセス数の平均 (1・5・15 分)。OS から見える CPU の数より大きいと CPU の待ちがあります (このコンテナの取り分 (vCPU) とは比べません)。|③top概要・③CPUスケジューリング・①JVM（CLI）
IronJacamar|JBoss の JCA (接続プール) の実装。最大プールの既定値は 20、取得タイムアウトの既定値は 30000 ms。|①DB接続プール
Undertow・IO ワーカー|Undertow = JBoss の Web サーバー。IO ワーカー = その I/O スレッドと、リクエストを処理するタスクスレッド (default task-N)。|①HTTP・①IOワーカー
リトルの法則|同時に使う数 = 取得の頻度 × 1 回の保持時間 (処理中のリクエスト数 = 毎秒のリクエスト × 平均応答時間)。必要な接続数と、平均応答時間の推定の計算に使います。|サマリー (詳細分析: DB 接続プール・主要指標)・①JVM（CLI）
平均応答時間（推定）|リトルの法則で求めた、サーバーの中での平均応答時間の目安 (処理中のリクエスト ÷ リクエスト 毎秒)。JMeter の応答時間には、これにネットワーク・ロードバランサーの時間が加わります。|サマリー・①JVM（CLI）・グラフ
割り当て速度|1 秒あたりに新しく作られるオブジェクトの量 (MB/秒)。多いほど Young GC が増え、GC の CPU も増えます。|サマリー (詳細分析: ヒープメモリ)
定常の時間帯|負荷中の中央値から HTTP は ±20%、CPU は ±25% の範囲に 3 回以上続けて収まった最長の時間帯。取得の抜けと、その直後の区間平均を除きます。|サマリー (概要（要旨）・雑感)
ボトルネック|処理の流れの中で最も詰まっている所 (CPU・DB 接続・GC・スレッド・ロックなど)。ここを改善しないと、ほかを改善しても全体の性能は上がりません。|サマリー (概要（要旨）・雑感)
取得の抜け|収集の間隔の 2.5 倍以上 (かつ 5 秒以上) 取得があいた所。観測の間が空いています。原因を絞るには同じ時間帯の収集ログや JVM の記録を確認します。|サマリー (所見・概要（要旨）・雑感)
CLOSE_WAIT・TIME_WAIT|CLOSE_WAIT = 相手が切断したのに自分がまだ閉じていない接続 (増え続けるならクローズ漏れ)。TIME_WAIT = 自分から閉じた後しばらく残る接続。|③FD・TCP
判断の確度|詳細分析に使ったデータがそろっているか (高・中・低)。中・低のときは「追加を推奨するメトリクス」を集めると確度が上がります。|サマリー (詳細分析)
ECS Exec|aws ecs execute-command で、動いているコンテナの中でコマンドを実行する機能。「追加を推奨するメトリクス」の「コンテナ内」のコマンドはこれで実行します。|サマリー (追加を推奨するメトリクス)
perf-metrics.sh|コンテナの中で性能試験のメトリクスを集めるスクリプト。perf/ に CSV・collector.log・perf_meta.csv を書きます (status・cpu-check・jfr-csv・pack などのサブコマンドがあります)。|全シート
@CMPSHEET
サマリー|冒頭に対象全体の概要（要旨）・雑感と指標別の該当数。対象 (ECS サービスごとのタスク数・期間・所見のあるタスク・評価の内訳)・ECS サービス横断評価 (ECS サービス単位で含まれる全タスク・コンテナの JVM ヒープ・DB 接続プール・CPU を横断確認した評価・問題点・改善提案)・サービス間の主な差 (中央値で 1.25 倍以上の指標)・タスク間のばらつき (サービスの中央値から 50% 以上離れたタスク、最大 40 件)・要対応・注意の所見があるタスク。|常に (先頭のシート)|ECS サービス横断評価ではフロント・バックコンテナおよび全タスクを横断して評価します (同一タスク合算の CPU・メモリ、サービス全体の DB 最大接続数、タスク間の偏り・設定不一致を含む)。主な差は中央値で比べます。1 つのタスクだけ極端な値のときは中央値が動かないため、主な差には出ず、タスク間のばらつきに出ます。
グラフ|サービス間の棒グラフ (サービスごとのタスクの平均 = 濃いグレー・中央値 = 薄いグレー) と、タスク間の棒グラフ (同じコンテナの全タスク、サービスごとに濃淡を交互に)。各グラフの下に概況。|サービスが 2 つ以上、またはタスクが 2 つ以上のコンテナがあるとき|グラフにする指標は、下の「指標」の表の「グラフ」の列のものです。
サービス間比較|コンテナごとの概要（要旨）・雑感と、ECS サービスのタスクの平均・中央値・相対値 (平均 ÷ 基準・中央値 ÷ 基準)・基準・最大 ÷ 最小 (中央値)。|コンテナごとに 1 つ|フロントコンテナとバックコンテナは役割が違うため別々に比べます。サービスが 1 つのコンテナは相対値の列がありません。
タスク比較|対象のコンテナ・サービスの概要（要旨）・雑感と、タスクごとの値 (左から開始の古い順) と、サービス内の平均・中央値・最小・最大・ばらつき (CV = 標準偏差 ÷ 平均)。期間・評価 (CPU・ヒープ・DB 接続プール・ActiveProcessorCount) の行もあります。|ECS サービス (コンテナ × サービス) ごとに 1 つ|タスクの見出しは開始日時とタスクの略称 (LOG_ID の先頭 8 文字。重なるときは末尾 8 文字)。6 行目に LOG_ID の全体。
タスク一覧|全タスクの値 (1 行 = 1 タスク)・所見の件数・評価と、タスクごとのブックへのリンク。オートフィルターで絞り込み・並べ替えができます。|常に|リンクは相対パスです。レポートを移動するときは、出力先のフォルダー構成ごと移動してください。
所見一覧|全タスクの ■ 要対応・▲ 注意 の所見 (サービスごと、タスクは開始の古い順)。|常に|根拠と改善案はタスクごとのブックのサマリー (詳細分析) にあります。
凡例|このブックの見方 (平均・中央値・相対値・濃淡・下限)・シートの一覧・指標の一覧・元のブック。|常に (最後のシート)|－
@CMPHOW
先頭のサマリーは全対象、サービス間比較はそのコンテナ、タスク比較はそのコンテナ・サービスだけを集計します。要対応あり・注意のみを個別レポート単位で数えます。ボトルネック候補は個別レポートの推定のうち可能性が中以上の第 1 候補です。指標別の分母は値があるレポート数です。雑感では、該当があった CPU の取り分超過・GC 時間率・DB 接続待ち・HTTP 500 エラー (error-count) と、平均処理時間の差 (1.5 倍以上) を文章で説明します。先頭のサマリーでは、サービス横断評価で要対応または注意になった観点も雑感に加えます。
タスクのブックを 2 つ以上作成したとき (同じ実行で作ったもの。-LatestPerService N のときはサービスごとに新しい N 件、-Service のときは指定した ECS サービスだけ) に作ります。
サマリーシートの「ECS サービス横断評価」では、各 ECS サービスに含まれる全タスク・コンテナ (フロント・バック) の JVM ヒープ・DB 接続プール・CPU を横断確認し、評価 (■ 要対応 / ▲ 注意 / ● 参考 / ○ 適正)・問題点・改善提案をサービス単位でまとめます。
タスクごとに、期間全体の値 (平均・95% 値・最大・合計など。下の表の「求め方」) を 1 つずつ求めます。値の無いタスク (元の CSV が無い・その期間にデータが無い) は、その指標の平均・中央値から除きます。
平均 = サービス内のタスクの値の平均、中央値 = 小さい順に並べた真ん中の値 (偶数個なら真ん中の 2 つの平均)。中央値は 1 つのタスクだけ極端な値でも動きにくいため、サービスの「ふだんの値」として比べるのに向きます。
相対値 = サービスの平均 (または中央値) ÷ 基準。基準 = そのコンテナの全サービスの平均 (または中央値) の平均 (タスク数に関係なく、各サービスを同じ重みで扱う)。1.00 = 基準と同じ。
濃淡: サービス間比較の相対値は 1.5 倍以上・0.67 倍以下をグレーに太字、1.2 倍以上・0.83 倍以下を薄いグレー (表示の小数 2 桁の値で判定)。タスク比較のタスクの値は、サービスの中央値から 50% 以上離れたもの (中央値が 0 のときは 0 以外) をグレーに太字、20% 以上を薄いグレー。
下限: 比べる値の大きいほうが指標の下限より小さいときは、濃淡・サマリーの主な差・ばらつきの対象にしません (ごく小さい値どうしの倍率は意味が無いため)。
'@

# 説明の文を読む ($Gd)
function Read-GuideText() {
    $rgD = @{ Col = @{}; Extra = @{}; Sheet = @{}; Meta = @{}; CEnv = @{}; Nmt = @{}; Group = @{}; TDesc = ''
        Sum = (New-Object System.Collections.Generic.List[object]); SumItem = (New-Object System.Collections.Generic.List[object])
        Kpi = (New-Object System.Collections.Generic.List[object]); Chart = (New-Object System.Collections.Generic.List[object])
        Aux = (New-Object System.Collections.Generic.List[object]); Glos = (New-Object System.Collections.Generic.List[object])
        CmpSheet = (New-Object System.Collections.Generic.List[object]); CmpHow = (New-Object System.Collections.Generic.List[string]) }
    $rgBlk = ''; $rgArg = @('')
    foreach ($rgLn in ($GuideText -split "`r?`n")) {
        if ($rgLn.Trim() -eq '' -or $rgLn.StartsWith(';')) { continue }
        $rgA = $rgLn.Split('|')
        if ($rgA[0].StartsWith('@')) { $rgBlk = $rgA[0].Substring(1); $rgArg = $rgA; continue }
        switch ($rgBlk) {
            'COL' { if (-not $rgD.Col.ContainsKey($rgArg[1])) { $rgD.Col[$rgArg[1]] = @{} }; $rgD.Col[$rgArg[1]][$rgA[0]] = $rgA[1] }
            'EXTRA' { $rgD.Extra[$rgArg[1] + '|' + $rgA[0]] = $rgA[1] }
            'SHEET' { $rgD.Sheet[$rgA[0]] = $rgA }
            'SUM' { $rgD.Sum.Add($rgA) }
            'SUMITEM' { $rgD.SumItem.Add([string[]]@($rgArg[1], $rgArg[2], $rgA[0], $rgA[1])) }
            'KPI' { $rgD.Kpi.Add($rgA) }
            'CHART' { $rgD.Chart.Add($rgA) }
            'AUX' { $rgD.Aux.Add([string[]]@($rgArg[1], $rgArg[2], $rgArg[3], $rgA[0], $rgA[1], $(if ($rgA.Count -gt 2) { $rgA[2] } else { '' }))) }
            'META' { $rgD.Meta[$rgA[0]] = $rgA[1] }
            'CENV' { $rgD.CEnv[$rgA[0]] = $rgA[1] }
            'NMT' { $rgD.Nmt[$rgA[0]] = $rgA[1] }
            'GROUP' { $rgD.Group[$rgA[0]] = $rgA[1] }
            'GLOS' { $rgD.Glos.Add($rgA) }
            'CMPSHEET' { $rgD.CmpSheet.Add($rgA) }
            'CMPHOW' { $rgD.CmpHow.Add($rgA[0]) }
            'TDESC' { $rgD.TDesc = $rgA[0] }
        }
    }
    return $rgD
}
$Gd = Read-GuideText

$GuideStylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="9">
<font><sz val="10"/><color rgb="FF333333"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="18"/><color rgb="FF1A2B4C"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="12"/><color rgb="FF1A2B4C"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="10"/><color rgb="FF1A2B4C"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><sz val="10"/><color rgb="FF800020"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><sz val="9"/><color rgb="FF333333"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><b/><sz val="12"/><color rgb="FF800020"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
<font><sz val="9"/><color rgb="FF800020"/><name val="Meiryo UI"/><family val="3"/><charset val="128"/></font>
</fonts>
<fills count="4">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF1A2B4C"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="5">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border>
<border><left/><right/><top/><bottom style="medium"><color rgb="FF1A2B4C"/></bottom><diagonal/></border>
<border><left/><right/><top/><bottom style="thin"><color rgb="FF1A2B4C"/></bottom><diagonal/></border>
<border><left/><right/><top/><bottom style="thin"><color rgb="FF800020"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="22">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="2" fillId="0" borderId="3" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="6" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="6" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="top"/></xf>
<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="top"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="6" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="7" fillId="0" borderId="4" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="8" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="0"/>
<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>
</styleSheet>
'@
# 書式の番号 (上の cellXfs の並び)
$G_TITLE = 1; $G_SUB = 2; $G_H = 3; $G_HDR = 4; $G_TXT = 5; $G_KEYZ = 8; $G_WARN = 9; $G_PARA = 17; $G_PARAW = 18; $G_FOOT = 19; $G_HW = 20; $G_FOOTW = 21
# 表のセルの種類 → 書式 (塗り無し・交互の塗り)
$G_KIND = @{ text = @(5, 6); key = @(7, 8); warn = @(9, 10); center = @(11, 12); small = @(13, 14); num = @(15, 16) }
$G_NAVY = 'FF1A2B4C'; $G_BURG = 'FF800020'
# グラフの線の種類 ($LineStyles の並び)
$G_LINES = @('実線', '破線', '点線', '長破線', '一点鎖線', '短破線', '長一点鎖線')
$G_FMT = @{ int = '整数'; dec1 = '小数 1 桁'; dec2 = '小数 2 桁'; dec3 = '小数 3 桁'; pct = '%'; dt = '日時'; dts = '日時'; dtms = '日時（ミリ秒）'; text = '文字'; textc = '文字'; wrap = '文字' }
$G_FACTOR = @(@($MB, 'バイト → MB'), @($KM, 'KB → MB'), @(0.000001, 'ナノ秒 → ミリ秒'), @(1000.0, '秒 → ミリ秒'), @(0.001, 'ミリ秒 → 秒'), @(0.01, '% → コア'))
$G_CECAT = @{ ecs = 'ECS'; os = 'OS'; cgroup = 'cgroup'; jvm = 'JVM'; jvm_container = 'JVM コンテナ'; probe = '新しい JVM'; judgement = '判定' }
$G_NODESC = '（この項目の説明はまだありません）'

# ---- 列の計算方法・強調表示の条件の文 ----
function Gd-CalcText($sp) {
    if ($null -eq $sp) { return '' }
    $ccS = @($sp.Src)
    $ccA = ''; $ccB = ''
    if ($ccS.Count -gt 0) { $ccA = [string]$ccS[0] }
    if ($ccS.Count -gt 1) { $ccB = [string]$ccS[1] }
    $ccF = [double]$sp.F; $ccConv = ''
    foreach ($ccP in $G_FACTOR) { if ([Math]::Abs($ccF - [double]$ccP[0]) -le [Math]::Abs([double]$ccP[0]) * 0.000001) { $ccConv = [string]$ccP[1] } }
    if ($ccConv -eq '' -and [Math]::Abs($ccF - 1.0) -gt 0.000000001) { $ccConv = '× ' + $ccF.ToString('G6', $Inv) }
    $ccT = ''; if ($ccConv -ne '') { $ccT = ' (' + $ccConv + ')' }
    $ccDv = ''; if ($null -ne $sp.Dv) { $ccDv = [string]$sp.Dv }
    switch ([string]$sp.Op) {
        'time' { return 'epoch (UNIX 秒) を日時に換算' }
        'timems' { return $ccA + ' (UNIX ミリ秒) を日時に換算' }
        'raw' { return '取得した値そのまま' }
        'scale' { return $ccA + $ccT }
        'sum' { return ($ccS -join ' + ') + $ccT }
        'diff' { return $ccA + ' - ' + $ccB + $ccT }
        'ratio' { if ($ccDv -ne '') { return $ccA + ' ÷ ' + $ccB + ' (' + $ccB + ' が空欄のときは ' + $ccDv + ')' }; return $ccA + ' ÷ ' + $ccB }
        'delta' { return '前回の取得 (値の無い回は飛ばす) からの ' + $ccA + ' の増分' + $ccT }
        'rate' { if ($ccB -ne '') { return '前回の取得 (値の無い回は飛ばす) からの ' + $ccA + ' の増分 ÷ 経過秒 (' + $ccB + ' の差。' + $ccB + ' が戻ったとき (JVM の再起動) は今の ' + $ccB + '、無いときは epoch の差)' + $ccT }; return '前回の取得 (値の無い回は飛ばす) からの ' + $ccA + ' の増分 ÷ 経過秒' + $ccT }
        'dratio' { return $ccA + ' の増分 ÷ ' + $ccB + ' の増分' + $ccT }
        'dflt' { return $ccA + ' (空欄のときは既定値 ' + $ccDv + ')' }
        'const' { return '定数 (期間を通して同じ値)' }
        'join' { return ($ccS -join ' / ') + ' を連結' }
        'tgroup' { return $ccA + ' (スレッド名) から用途を分類' }
        'dsPools' { return 'no-tx-separate-pool=true の XA は 2、それ以外は 1' }
        'dsCap' { return 'max-pool-size (未設定は 20) × プール数' }
        'dsAvail' { return '最大プール（合計）− InUseCount（下限 0）' }
        'dsUse' { return 'InUseCount ÷ 最大プール（合計）' }
        'calc' { if ($ccDv -ne '') { return $ccDv }; return 'ほかの列・シートの値から計算' }
    }
    return [string]$sp.Op
}
# 条件付き書式 (Add-CF) の条件 → 重要度の文。dxf: 0 = 要対応 (濃いグレー)、1 = 注意 (グレー)、2 = 参考 (薄いグレー)
function Gd-CfText([string]$kind, [string]$val, [int]$dxf, [string]$fmt) {
    $ctX = 0.0; $ctNum = [double]::TryParse($val, [Globalization.NumberStyles]::Float, $Inv, [ref]$ctX)
    $ctV = $val
    if ($ctNum) { if ($fmt -eq 'pct') { $ctV = ($ctX * 100).ToString('0.####', $Inv) + '%' } else { $ctV = $ctX.ToString('0.####', $Inv) } }
    $ctC = '「' + $val + '」のとき'
    switch ($kind) {
        'ge' { $ctC = $ctV + ' 以上' }
        'gt' { if ($ctNum -and $ctX -eq 0) { $ctC = '0 より大きい (1 件以上)' } else { $ctC = $ctV + ' より大きい' } }
        'lt' { $ctC = $ctV + ' 未満' }
        'eq' { $ctC = $ctV + ' のとき' }
    }
    $ctS = '強調'
    switch ($dxf) { 0 { $ctS = '■ 要対応' } 1 { $ctS = '▲ 注意' } 2 { $ctS = '● 参考' } }
    return $ctC + ' → ' + $ctS
}
# データシートの列の説明 (分類・用途ごとの列は、分類名・用途から作る)。無ければ $null
function Gd-ColDesc([string]$sheet, [string]$id, [string]$label, [string]$op) {
    if ($id.StartsWith('csv:')) { return 'CSV の「' + $label + '」列の原文。' }
    $cdT = $Gd.Col[$sheet]
    if ($null -ne $cdT -and $cdT.ContainsKey($id)) { return [string]$cdT[$id] }
    if ($id -eq 't' -and ($op -eq 'time' -or $op -eq 'timems')) { return $Gd.TDesc }
    if ($sheet -eq '②NMT' -and $id.StartsWith('nmt:')) {
        $cdN = $Gd.Nmt[$label]
        return 'NMT の分類「' + $label + '」のコミット量 (最後の時刻のコミットが大きい順に並びます)。' + $(if ($null -ne $cdN) { $label + ' = ' + $cdN } else { '' })
    }
    $cdM = [regex]::Match($id, '^(.+)\.([a-z])$')
    if ($cdM.Success) {
        $cdG = $Gd.Group[$cdM.Groups[1].Value]
        if ($null -ne $cdG) {
            switch ($cdM.Groups[2].Value) {
                't' { return $cdG + ' の数。' }
                'b' { return $cdG + ' のうち、仕事を待っていない (処理中の) 数。' }
                'k' { return $cdG + ' のうち、ロック (synchronized) の取得待ちの数。' }
                'c' { return $cdG + ' が区間に使った CPU (コア)。' }
                'n' { return $cdG + ' の数。' }
                'v' { return $cdG + ' が実行中に CPU を取り上げられた回数 (毎秒)。' }
            }
        }
    }
    return $null
}
function Gd-SumDef([string]$title) { foreach ($sdR in $Gd.Sum) { if ($title.StartsWith([string]$sdR[0], [StringComparison]::Ordinal)) { return , $sdR } }; return $null }
function Gd-ChartDef([string]$title) { foreach ($chR in $Gd.Chart) { if ($title -like [string]$chR[0]) { return , $chR } }; return $null }
function Gd-KpiDef([string]$cat, [string]$name) { foreach ($kdR in $Gd.Kpi) { if ([string]$kdR[0] -eq $cat -and $name -like [string]$kdR[1]) { return , $kdR } }; return $null }
# AUX の定義がセクションに当てはまるか (セクション名の先頭が空の定義は、名前の無いセクションだけ)
function Gd-AuxHit($axDef, [string]$sheet, [string]$title) {
    if ([string]$axDef[0] -ne $sheet) { return $false }
    if ([string]$axDef[1] -eq '') { return ($title -eq '') }
    return $title.StartsWith([string]$axDef[1], [StringComparison]::Ordinal)
}
function Gd-Miss($list, [string]$s) { if (-not $list.Contains($s)) { $list.Add($s) } }
# 順序を保った和集合: seq の要素で order に無いものを、seq の直前の要素の後ろに入れる
function Gd-Merge($order, [string[]]$seq) {
    $mgPrev = -1
    foreach ($mgK in $seq) {
        $mgI = $order.IndexOf($mgK)
        if ($mgI -lt 0) { $mgPrev++; $order.Insert($mgPrev, $mgK) } else { $mgPrev = $mgI }
    }
}

# ---- 1 つのブックに実際に出力した項目 (Build-Report から呼ぶ) ----
# セクション (New-Sec) の見出し (Heads) と 1 列目の文字の値 (Keys)
function Gd-SecRec($srSec, [string]$sheet) {
    $srH = New-Object System.Collections.Generic.List[string]; $srK = New-Object System.Collections.Generic.List[string]
    foreach ($srX in @($srSec.Head)) { $srT = [string]$srX; if ($srT -ne '' -and -not $srH.Contains($srT)) { $srH.Add($srT) } }
    $srN = 0
    foreach ($srR in $srSec.Rows) {
        $srN++; if ($srN -gt 300) { break }
        if ($null -eq $srR -or $srR.Count -eq 0) { continue }
        $srV = $srR[0]; if ($srV -is [hashtable]) { $srV = $srV['V'] }
        if ($srV -is [string] -and $srV -ne '' -and -not $srK.Contains($srV)) { $srK.Add($srV) }
    }
    return [pscustomobject]@{ Sheet = $sheet; Title = [string]$srSec.Title; Heads = $srH.ToArray(); Keys = $srK.ToArray(); CsvHeaders = $srSec.CsvHeaders }
}
# book = ブックのシート ($Book)、sum = サマリーのセクション、kp = 主要指標の行、aux = @(シート名, セクションの一覧) の並び、
# metaKeys = 収集情報シートに載せた perf_meta.csv のキー、jvm = jvm_info.txt を載せたか、ce / cen = cpu_env.csv の値と説明
function Get-GuideManifest($gmBook, $gmSum, $gmKp, $gmAux, $gmMetaKeys, [bool]$gmJvm, $gmCe, $gmCen, [string]$gmFile) {
    $gmM = [pscustomobject]@{ File = $gmFile; Meta = [string[]]@()
        Sheets = (New-Object System.Collections.Generic.List[object]); Cols = (New-Object System.Collections.Generic.List[object])
        Charts = (New-Object System.Collections.Generic.List[object]); Sum = (New-Object System.Collections.Generic.List[object])
        Kpi = (New-Object System.Collections.Generic.List[object]); Aux = (New-Object System.Collections.Generic.List[object])
        Ce = (New-Object System.Collections.Generic.List[object]) }
    $gmTab = @{}
    foreach ($gmB in $gmBook) {
        $gmM.Sheets.Add([pscustomobject]@{ Name = [string]$gmB.Name; Kind = [string]$gmB.Kind; Hidden = [bool]$gmB.Hidden; Desc = [string]$gmB.Desc; Src = [string[]]@($gmB.Src) })
        if ($gmB.Kind -ne 'table') { continue }
        $gmSh = $gmB.Obj; $gmTab[[string]$gmSh.Name] = $gmSh
        $gmIds = @{}; foreach ($gmK in @($gmSh.C.Keys)) { $gmIds[[int]$gmSh.C[$gmK]] = [string]$gmK }
        for ($gmI = 1; $gmI -le $gmSh.Cols.Count; $gmI++) {
            $gmC = $gmSh.Cols[$gmI - 1]; $gmCf = New-Object System.Collections.Generic.List[string]; $gmBar = $false
            foreach ($gmX in $gmSh.CF) {
                if ([int]$gmX[0] -ne $gmI) { continue }
                if ([string]$gmX[1] -eq 'bar') { $gmBar = $true } else { $gmCf.Add((Gd-CfText ([string]$gmX[1]) ([string]$gmX[2]) ([int]$gmX[3]) ([string]$gmC.Fmt))) }
            }
            $gmSp = $null; if ($null -ne $gmC.PSObject.Properties['Spec']) { $gmSp = $gmC.Spec }
            $gmM.Cols.Add([pscustomobject]@{ Sheet = [string]$gmSh.Name; Id = [string]$gmIds[$gmI]; Cat = [string]$gmC.Cat; Label = [string]$gmC.Label; Key = [string]$gmC.Key; Fmt = [string]$gmC.Fmt
                Op = $(if ($null -ne $gmSp) { [string]$gmSp.Op } else { '' }); Calc = (Gd-CalcText $gmSp); Bar = $gmBar; Cf = $gmCf.ToArray() })
        }
    }
    foreach ($gmS in $ChartSecs) {
        foreach ($gmCh in $gmS.Charts) {
            $gmNames = New-Object System.Collections.Generic.List[string]; $gmSrc = New-Object System.Collections.Generic.List[string]
            foreach ($gmSe in $gmCh.Series) { $gmNames.Add([string]$gmSe.N); if (-not $gmSrc.Contains([string]$gmSe.S)) { $gmSrc.Add([string]$gmSe.S) } }
            $gmM.Charts.Add([pscustomobject]@{ Sec = [string]$gmS.Title; Title = [string]$gmCh.Title; Unit = [string]$gmCh.YTitle; Series = $gmNames.ToArray(); Src = $gmSrc.ToArray() })
        }
    }
    foreach ($gmS in $gmSum) { $gmM.Sum.Add((Gd-SecRec $gmS 'サマリー')) }
    foreach ($gmK in $gmKp) { $gmM.Kpi.Add([pscustomobject]@{ Cat = [string]$gmK[0]; Name = [string]$gmK[1]; Unit = [string]$gmK[3] }) }
    foreach ($gmA in $gmAux) { foreach ($gmS in $gmA[1]) { if ($null -ne $gmS) { $gmM.Aux.Add((Gd-SecRec $gmS ([string]$gmA[0]))) } } }
    if (@($gmM.Sheets | Where-Object { $_.Name -eq '収集情報' }).Count -gt 0) {
        $gmM.Meta = [string[]]@($gmMetaKeys)
        if ($gmM.Meta.Count -gt 0) { $gmM.Aux.Add([pscustomobject]@{ Sheet = '収集情報'; Title = 'perf_meta.csv'; Heads = [string[]]@('分類', '項目', '値', 'キー'); Keys = [string[]]@() }) }
        if ($gmJvm) { $gmM.Aux.Add([pscustomobject]@{ Sheet = '収集情報'; Title = 'jvm_info.txt'; Heads = [string[]]@(); Keys = [string[]]@() }) }
    }
    if (@($gmM.Sheets | Where-Object { $_.Kind -eq 'cpujudge' }).Count -gt 0) {
        foreach ($gmK in @($gmCe.Keys)) { $gmM.Ce.Add([pscustomobject]@{ Key = [string]$gmK; Note = [string]$gmCen[$gmK] }) }
    }
    return $gmM
}

# ---- 項目説明書のシートを組み立てる ----
# 文字列が幅 wPt (pt) のセルで何行に折り返されるかの見積もり。Meiryo UI の字幅を、半角 ≒ 0.56 em・かな ≒ 0.86 em・
# 漢字などの全角 = 1 em とし、英数字の続きは単語として折り返す。印刷ではわずかに早く折り返すため、1 行に入る幅を 92% に見積もる
function Gd-Lines([string]$s, [double]$wPt, [double]$size, [bool]$bold) {
    if ([string]::IsNullOrEmpty($s)) { return 1 }
    $lnSz = $size; if ($bold) { $lnSz = $size * 1.05 }
    $lnCap = ($wPt - 5.0) * 0.92; if ($lnCap -lt $lnSz) { $lnCap = $lnSz }
    $lnN = 0
    foreach ($lnP in $s.Split("`n")) {
        $lnL = 1; $lnCur = 0.0; $lnWord = 0.0
        foreach ($lnCh in $lnP.ToCharArray()) {
            $lnC = [int]$lnCh
            if ($lnC -gt 32 -and $lnC -lt 127) { $lnWord += 0.56 * $lnSz; continue }
            if ($lnWord -gt 0) {
                if ($lnCur -gt 0 -and $lnCur + $lnWord -gt $lnCap) { $lnL++; $lnCur = 0.0 }
                while ($lnWord -gt $lnCap) { $lnL++; $lnWord -= $lnCap }
                $lnCur += $lnWord; $lnWord = 0.0
            }
            if ($lnC -eq 13) { continue }
            if ($lnC -eq 32) { $lnW = 0.3 * $lnSz } elseif ($lnC -ge 0x3040 -and $lnC -le 0x30FF) { $lnW = 0.86 * $lnSz } elseif ($lnC -ge 0xFF61 -and $lnC -le 0xFF9F) { $lnW = 0.5 * $lnSz } else { $lnW = $lnSz }
            if ($lnC -ne 32 -and $lnCur + $lnW -gt $lnCap) { $lnL++; $lnCur = 0.0 }
            $lnCur += $lnW
        }
        if ($lnWord -gt 0) {
            if ($lnCur -gt 0 -and $lnCur + $lnWord -gt $lnCap) { $lnL++; $lnCur = 0.0 }
            while ($lnWord -gt $lnCap) { $lnL++; $lnWord -= $lnCap }
        }
        $lnN += $lnL
    }
    return $lnN
}
# 行数 → 行の高さ (pt)。Meiryo UI の 1 行: 9 pt = 12.6、10 pt = 14.4、12 pt = 17.4
function Gd-Ht([int]$n, [double]$size) {
    $htL = 14.4; if ($size -le 9) { $htL = 12.6 } elseif ($size -ge 12) { $htL = 17.4 }
    return [Math]::Min(409.0, [Math]::Round($n * $htL + 5.0, 1))
}
# シート (W = 列幅、R = 次に書く行、Freeze = 固定する見出しの行、Filter = オートフィルターの範囲)
function Gd-New([string]$name, [double[]]$w, [string]$tab, [string]$orient) {
    return [pscustomobject]@{ Name = $name; W = $w; Tab = $tab; Orient = $orient; Sb = (New-Object System.Text.StringBuilder); Merges = (New-Object System.Collections.Generic.List[string]); R = 1; Freeze = 0; Filter = '' }
}
# c1〜c2 列の幅 (pt。既定のフォント Meiryo UI 10 で列幅 w = 6.6 w + 4.2 pt)
function Gd-Pt($gs, [int]$c1, [int]$c2) { $ptS = 0.0; for ($ptI = $c1; $ptI -le $c2; $ptI++) { $ptS += 6.6 * [double]$gs.W[$ptI - 1] + 4.2 }; return $ptS }
# 1 つのセル (span が 2 以上なら右へ結合。結合したセルにも同じ書式 = 罫線・塗り)
function Gd-Cell($gs, [int]$r, [int]$c, $v, [int]$st, [int]$span) {
    $ceRef = $COLN[$c] + $r
    if ($null -eq $v -or ($v -is [string] -and $v -eq '')) { $ceX = EmptyC $ceRef $st }
    elseif ($v -is [string]) { $ceX = StrC $ceRef $v $st }
    else { $ceX = NumC $ceRef $v $st }
    for ($ceJ = $c + 1; $ceJ -lt $c + $span; $ceJ++) { $ceX += EmptyC ($COLN[$ceJ] + $r) $st }
    if ($span -gt 1) { $gs.Merges.Add($ceRef + ':' + $COLN[$c + $span - 1] + $r) }
    return $ceX
}
function Gd-Row($gs, [string]$cells, [double]$ht) { [void]$gs.Sb.Append((Row $gs.R $cells $ht)); $gs.R = $gs.R + 1 }
function Gd-Title($gs, [string]$title, [string]$sub) {
    $tiN = $gs.W.Count
    $gs.R = 1
    Gd-Row $gs (StrC 'A1' $title $G_TITLE) 34
    Gd-Row $gs (Gd-Cell $gs 2 1 $sub $G_SUB $tiN) (Gd-Ht (Gd-Lines $sub (Gd-Pt $gs 1 $tiN) 10 $false) 10)
    $gs.R = 4
}
function Gd-Heading($gs, [string]$text, [bool]$warn = $false) {
    $hdSt = $G_H; if ($warn) { $hdSt = $G_HW }
    $hdX = StrC ('A' + $gs.R) ('■ ' + $text) $hdSt
    for ($hdJ = 2; $hdJ -le $gs.W.Count; $hdJ++) { $hdX += EmptyC ($COLN[$hdJ] + $gs.R) $hdSt }
    Gd-Row $gs $hdX 24
}
# 文 (全列を結合)。st = $G_PARA (説明)・$G_PARAW (注意)・$G_FOOT (9 pt の補足)
function Gd-Para($gs, [string]$text, [int]$st = $G_PARA) {
    $paN = $gs.W.Count; $paSz = 10; if ($st -eq $G_FOOT -or $st -eq $G_FOOTW) { $paSz = 9 }
    Gd-Row $gs (Gd-Cell $gs $gs.R 1 $text $st $paN) (Gd-Ht (Gd-Lines $text (Gd-Pt $gs 1 $paN) $paSz $false) $paSz)
}
# 表。cols = @(@(見出し, 種類, 結合する列の数), …) 種類: text / key / warn / center / small / num。
# rows = 値の配列のリスト。grp = 行の塗りを交互にする基準の列 (値が変わるたびに切り替える。-1 = 塗らない)
function Gd-Table($gs, $cols, $rows, [int]$grp = -1, [bool]$freeze = $false, [bool]$filter = $false) {
    $tbSpec = New-Object System.Collections.Generic.List[object]; $tbP = 1
    foreach ($tbC in $cols) { $tbSp = 1; if ($tbC.Count -gt 2) { $tbSp = [int]$tbC[2] }; $tbSpec.Add(@([string]$tbC[0], [string]$tbC[1], $tbP, $tbSp)); $tbP += $tbSp }
    $tbLast = $tbP - 1; $tbHr = $gs.R; $tbX = ''; $tbH = 1
    foreach ($tbS in $tbSpec) {
        $tbX += Gd-Cell $gs $tbHr $tbS[2] $tbS[0] $G_HDR $tbS[3]
        $tbL = Gd-Lines $tbS[0] (Gd-Pt $gs $tbS[2] ($tbS[2] + $tbS[3] - 1)) 10 $true; if ($tbL -gt $tbH) { $tbH = $tbL }
    }
    Gd-Row $gs $tbX ([Math]::Max(22.0, (Gd-Ht $tbH 10)))
    $tbPrev = $null; $tbZ = $true; $tbFirst = $true
    foreach ($tbV in $rows) {
        if ($grp -ge 0) { $tbG = [string]$tbV[$grp]; if ($tbFirst -or $tbG -ne $tbPrev) { $tbZ = -not $tbZ; $tbPrev = $tbG } } else { $tbZ = $false }
        $tbFirst = $false
        $tbX = ''; $tbHt = 20.0
        for ($tbI = 0; $tbI -lt $tbSpec.Count; $tbI++) {
            $tbS = $tbSpec[$tbI]; $tbK = $G_KIND[$tbS[1]]; if ($null -eq $tbK) { $tbK = $G_KIND['text'] }
            $tbVal = $null; if ($tbI -lt $tbV.Count) { $tbVal = $tbV[$tbI] }
            $tbSt = $tbK[0]; if ($tbZ) { $tbSt = $tbK[1] }
            $tbX += Gd-Cell $gs $gs.R $tbS[2] $tbVal $tbSt $tbS[3]
            if ($null -ne $tbVal -and $tbS[1] -ne 'num') {
                $tbSz = 10; if ($tbS[1] -eq 'small') { $tbSz = 9 }
                $tbH2 = Gd-Ht (Gd-Lines ([string]$tbVal) (Gd-Pt $gs $tbS[2] ($tbS[2] + $tbS[3] - 1)) $tbSz ($tbS[1] -eq 'key')) $tbSz
                if ($tbH2 -gt $tbHt) { $tbHt = $tbH2 }
            }
        }
        Gd-Row $gs $tbX $tbHt
    }
    if ($freeze) { $gs.Freeze = $tbHr }
    if ($filter -and $gs.R -gt $tbHr + 1) { $gs.Filter = 'A' + $tbHr + ':' + $COLN[$tbLast] + ($gs.R - 1) }
    $gs.R = $gs.R + 1
}
# 見出し (ミッドナイトネイビーの太字・グレーの塗り) と値の 2 列の表。kvRows = @(見出し, 値, 注意か) の並び
function Gd-KV($gs, $kvRows, [int]$kw = 1) {
    $kvN = $gs.W.Count
    foreach ($kvR in $kvRows) {
        $kvSt = $G_TXT; if ($kvR[2]) { $kvSt = $G_WARN }
        $kvX = (Gd-Cell $gs $gs.R 1 ([string]$kvR[0]) $G_KEYZ $kw) + (Gd-Cell $gs $gs.R ($kw + 1) ([string]$kvR[1]) $kvSt ($kvN - $kw))
        $kvL = [Math]::Max((Gd-Lines ([string]$kvR[0]) (Gd-Pt $gs 1 $kw) 10 $true), (Gd-Lines ([string]$kvR[1]) (Gd-Pt $gs ($kw + 1) $kvN) 10 $false))
        Gd-Row $gs $kvX (Gd-Ht $kvL 10)
    }
    $gs.R = $gs.R + 1
}
function Gd-Abs([string]$ref) { $abM = [regex]::Match($ref, '^([A-Z]+)([0-9]+)$'); return '$' + $abM.Groups[1].Value + '$' + $abM.Groups[2].Value }
function Gd-SheetXml($gs, [int]$idx) {
    $sxN = $gs.W.Count
    $sx = New-Object System.Text.StringBuilder
    [void]$sx.Append((Ws-Begin $gs.Tab $true 0 $gs.Freeze ($idx -eq 1) 90))
    [void]$sx.Append('<cols>')
    for ($sxC = 1; $sxC -le $sxN; $sxC++) { [void]$sx.Append('<col min="' + $sxC + '" max="' + $sxC + '" width="' + ([double]$gs.W[$sxC - 1]).ToString($Inv) + '" customWidth="1"/>') }
    [void]$sx.Append('</cols><sheetData>'); [void]$sx.Append($gs.Sb.ToString()); [void]$sx.Append('</sheetData>')
    $sxE = ''
    if ($gs.Filter -ne '') {
        $sxE += '<autoFilter ref="' + $gs.Filter + '"/>'
        $sxA = $gs.Filter.Split(':')
        Add-DefName $idx '_xlnm._FilterDatabase' ((Quote-Sheet $gs.Name) + '!' + (Gd-Abs $sxA[0]) + ':' + (Gd-Abs $sxA[1]))
    }
    $sxE += (Merges $gs.Merges) + '<printOptions horizontalCentered="1"/>'
    if ($gs.Freeze -gt 0) { Add-DefName $idx '_xlnm.Print_Titles' ((Quote-Sheet $gs.Name) + '!$' + $gs.Freeze + ':$' + $gs.Freeze) }
    [void]$sx.Append((Ws-End $gs.Orient $true $false '性能試験メトリクス レポート 項目説明書' $sxE))
    return $sx.ToString()
}
# 凡例の文 ($LegendText) を見出しごとに (PIF / PNOT は、作成したブックのシート names で選ぶ)
function Gd-Legend([string[]]$names) {
    $lgR = @{}; $lgS = $null; $lgSkip = $false
    foreach ($lgLn in ($LegendText -split "`r?`n")) {
        if ($lgLn -eq '') { continue }
        $lgA = $lgLn.Split('|')
        # HIF / TIF は Write-LegendSheet と同じ (そのシートがあるときだけの見出し・表の行)
        if ($lgA[0] -eq 'HIF') {
            $lgSkip = -not @($lgA[1].Split(',') | Where-Object { $names -contains $_ }).Count
            if ($lgSkip) { continue }
            $lgA = @('H', $lgA[2])
        } elseif ($lgA[0] -eq 'H') { $lgSkip = $false }
        if ($lgSkip) { continue }
        if ($lgA[0] -eq 'TIF') {
            $lgIn = @($lgA[1].Split(',') | Where-Object { $names -contains $_ })
            if ($lgIn.Count -eq 0) { continue }
            $lgA = @('T', $lgA[2], $lgA[3], ($lgIn -join '・'))
        }
        if ($lgA[0] -eq 'PIF' -or $lgA[0] -eq 'PNOT') {
            $lgHit = $false; foreach ($lgNm in $lgA[1].Split(',')) { if ($names -contains $lgNm) { $lgHit = $true } }
            if ($lgHit -ne ($lgA[0] -eq 'PIF')) { continue }
            $lgA = @('P', $lgA[2])
        }
        switch ($lgA[0]) {
            'H' { $lgS = [pscustomobject]@{ Head = $null; Rows = (New-Object System.Collections.Generic.List[object]); Paras = (New-Object System.Collections.Generic.List[string]) }; $lgR[$lgA[1]] = $lgS }
            'TH' { $lgS.Head = @($lgA[1], $lgA[2], $lgA[3]) }
            'T' { $lgS.Rows.Add(@($lgA[1], $lgA[2], $lgA[3])) }
            'P' { $lgS.Paras.Add($lgA[1].TrimStart('・')) }
        }
    }
    return $lgR
}

# mans = ブックごとの出力した項目 (Get-GuideManifest)、cmp = 比較サマリー ($null = 作っていない)
function Write-GuideBook($gwMans, $gwCmp, [string]$gwPath) {
    $gwSw = [Diagnostics.Stopwatch]::StartNew()
    Write-Info ('項目説明書を作成しています (ブック ' + $gwMans.Count + ' 個に出力した項目)...')
    $DefNames.Clear()
    $gwN = $gwMans.Count; $gwMulti = ($gwN -ge 2)
    $gwMiss = New-Object System.Collections.Generic.List[string]
    # 「ブック」の列 (タスクのブックが 2 つ以上のとき): その項目があるブックの数 / 作成したブックの数
    function GwRow([object[]]$vals, [int]$n) { if ($gwMulti) { return , ($vals + @(([string]$n + ' / ' + $gwN))) }; return , $vals }
    $gwBkW = @(); $gwBkC = @(); if ($gwMulti) { $gwBkW = @(9); $gwBkC = @(, @('ブック', 'center', 1)) }

    # ==== 全ブックの和集合 (並びは最初に出てきたブックの順) ====
    $gwShO = New-Object System.Collections.Generic.List[string]; $gwSh = @{}
    $gwColO = @{}; $gwCol = @{}
    $gwChO = New-Object System.Collections.Generic.List[string]; $gwCh = @{}
    $gwSumN = @{ '見出し' = $gwN }; $gwSiN = @{}
    $gwKpO = New-Object System.Collections.Generic.List[string]; $gwKp = @{}
    $gwAuxO = New-Object System.Collections.Generic.List[string]; $gwAux = @{}
    $gwMetaO = New-Object System.Collections.Generic.List[string]; $gwMetaN = @{}
    $gwCeO = New-Object System.Collections.Generic.List[string]; $gwCe = @{}
    foreach ($gwM in $gwMans) {
        # シート
        Gd-Merge $gwShO ([string[]]@($gwM.Sheets | ForEach-Object { $_.Name }))
        foreach ($gwS in $gwM.Sheets) {
            if (-not $gwSh.ContainsKey($gwS.Name)) { $gwSh[$gwS.Name] = [pscustomobject]@{ Rec = $gwS; N = 0; Hid = 0; Src = (New-Object System.Collections.Generic.List[string]) } }
            $gwX = $gwSh[$gwS.Name]; $gwX.N = $gwX.N + 1; if ($gwS.Hidden) { $gwX.Hid = $gwX.Hid + 1 }
            foreach ($gwF in $gwS.Src) { if (-not [string]::IsNullOrEmpty($gwF) -and -not $gwX.Src.Contains($gwF)) { $gwX.Src.Add($gwF) } }
        }
        # データシートの列
        $gwBy = [ordered]@{}
        foreach ($gwC in $gwM.Cols) {
            if (-not $gwBy.Contains($gwC.Sheet)) { $gwBy[$gwC.Sheet] = New-Object System.Collections.Generic.List[string] }
            $gwBy[$gwC.Sheet].Add($gwC.Id)
            $gwK = $gwC.Sheet + "`t" + $gwC.Id
            if (-not $gwCol.ContainsKey($gwK)) { $gwCol[$gwK] = [pscustomobject]@{ Rec = $gwC; N = 0; Cf = (New-Object System.Collections.Generic.List[string]) } }
            $gwX = $gwCol[$gwK]; $gwX.N = $gwX.N + 1
            foreach ($gwF in $gwC.Cf) { if (-not $gwX.Cf.Contains($gwF)) { $gwX.Cf.Add($gwF) } }
        }
        foreach ($gwS in @($gwBy.Keys)) { if (-not $gwColO.ContainsKey($gwS)) { $gwColO[$gwS] = New-Object System.Collections.Generic.List[string] }; Gd-Merge $gwColO[$gwS] $gwBy[$gwS].ToArray() }
        # グラフ (データソース・ワーカーごとのグラフは、名前の型 (@CHART) ごとに 1 行)
        $gwSeen = @{}; $gwSeq = New-Object System.Collections.Generic.List[string]
        foreach ($gwC in $gwM.Charts) {
            $gwDef = Gd-ChartDef $gwC.Title
            $gwK = $gwC.Title; if ($null -ne $gwDef) { $gwK = [string]$gwDef[0] }
            if (-not $gwCh.ContainsKey($gwK)) { $gwCh[$gwK] = [pscustomobject]@{ Def = $gwDef; Sec = $gwC.Sec; Title = $gwC.Title; Unit = $gwC.Unit; N = 0; Names = (New-Object System.Collections.Generic.List[string]); Src = (New-Object System.Collections.Generic.List[string]); Titles = (New-Object System.Collections.Generic.List[string]) } }
            $gwX = $gwCh[$gwK]
            if (-not $gwSeen.ContainsKey($gwK)) { $gwSeen[$gwK] = 1; $gwX.N = $gwX.N + 1; $gwSeq.Add($gwK) }
            foreach ($gwF in $gwC.Series) { if (-not $gwX.Names.Contains($gwF)) { $gwX.Names.Add($gwF) } }
            foreach ($gwF in $gwC.Src) { if (-not $gwX.Src.Contains($gwF)) { $gwX.Src.Add($gwF) } }
            if (-not $gwX.Titles.Contains($gwC.Title)) { $gwX.Titles.Add($gwC.Title) }
            if ($null -eq $gwDef) { Gd-Miss $gwMiss ('グラフ「' + $gwC.Title + '」') }
        }
        Gd-Merge $gwChO $gwSeq.ToArray()
        # サマリーのセクションと、その項目 (表の見出し・1 列目)
        $gwSeen = @{}
        foreach ($gwS in $gwM.Sum) {
            $gwDef = Gd-SumDef $gwS.Title
            if ($null -eq $gwDef) { Gd-Miss $gwMiss ('サマリーのセクション「' + $gwS.Title + '」'); continue }
            $gwK = [string]$gwDef[0]
            if (-not $gwSeen.ContainsKey($gwK)) { $gwSeen[$gwK] = 1; $gwSumN[$gwK] = 1 + [int]$gwSumN[$gwK] }
            foreach ($gwI in $Gd.SumItem) {
                if (-not $gwS.Title.StartsWith($gwI[0], [StringComparison]::Ordinal)) { continue }
                if (($gwS.Heads -contains $gwI[2]) -or ($gwS.Keys -contains $gwI[2])) {
                    $gwK2 = $gwI[0] + "`t" + $gwI[2]
                    if (-not $gwSeen.ContainsKey($gwK2)) { $gwSeen[$gwK2] = 1; $gwSiN[$gwK2] = 1 + [int]$gwSiN[$gwK2] }
                }
            }
            foreach ($gwH in $gwS.Heads) {
                $gwHit = $false
                foreach ($gwI in $Gd.SumItem) { if ($gwS.Title.StartsWith($gwI[0], [StringComparison]::Ordinal) -and $gwI[2] -eq $gwH) { $gwHit = $true; break } }
                if (-not $gwHit) { Gd-Miss $gwMiss ('サマリー「' + $gwS.Title + '」の列「' + $gwH + '」') }
            }
        }
        # 主要指標の行
        $gwSeen = @{}; $gwSeq = New-Object System.Collections.Generic.List[string]
        foreach ($gwR in $gwM.Kpi) {
            $gwDef = Gd-KpiDef $gwR.Cat $gwR.Name
            $gwK = $gwR.Cat + "`t" + $gwR.Name; if ($null -ne $gwDef) { $gwK = [string]$gwDef[0] + "`t" + [string]$gwDef[1] }
            if (-not $gwKp.ContainsKey($gwK)) { $gwKp[$gwK] = [pscustomobject]@{ Def = $gwDef; Cat = $gwR.Cat; Name = $gwR.Name; Unit = $gwR.Unit; N = 0 } }
            if (-not $gwSeen.ContainsKey($gwK)) { $gwSeen[$gwK] = 1; $gwKp[$gwK].N = $gwKp[$gwK].N + 1; $gwSeq.Add($gwK) }
            if ($null -eq $gwDef) { Gd-Miss $gwMiss ('主要指標「' + $gwR.Cat + ' / ' + $gwR.Name + '」') }
        }
        Gd-Merge $gwKpO $gwSeq.ToArray()
        # 補助シート (②JFR上位・②JFR記録・④CPU判定・収集情報) のセクションと項目
        $gwSeen = @{}; $gwSeq = New-Object System.Collections.Generic.List[string]
        foreach ($gwS in $gwM.Aux) {
            $gwWhole = $false
            foreach ($gwI in $Gd.Aux) {
                if (-not (Gd-AuxHit $gwI $gwS.Sheet $gwS.Title)) { continue }
                if ($gwI[3] -eq '（全体）') { $gwWhole = $true }
                elseif (-not (($gwS.Heads -contains $gwI[3]) -or ($gwS.Keys -contains $gwI[3]))) { continue }
                $gwK = $gwI[0] + "`t" + $gwI[1] + "`t" + $gwI[3]
                if (-not $gwAux.ContainsKey($gwK)) { $gwAux[$gwK] = [pscustomobject]@{ Def = $gwI; N = 0 } }
                if (-not $gwSeen.ContainsKey($gwK)) { $gwSeen[$gwK] = 1; $gwAux[$gwK].N = $gwAux[$gwK].N + 1; $gwSeq.Add($gwK) }
            }
            if (-not $gwWhole -and -not $gwS.CsvHeaders) { Gd-Miss $gwMiss ($gwS.Sheet + ' のセクション「' + $gwS.Title + '」') }
            foreach ($gwH in $gwS.Heads) {
                $gwHit = $false
                foreach ($gwI in $Gd.Aux) { if ((Gd-AuxHit $gwI $gwS.Sheet $gwS.Title) -and $gwI[3] -eq $gwH) { $gwHit = $true; break } }
                if (-not $gwHit -and $gwS.CsvHeaders -contains $gwH) {
                    $gwK = $gwS.Sheet + "`t" + $gwS.Title + "`t" + $gwH
                    if (-not $gwAux.ContainsKey($gwK)) {
                        $gwAux[$gwK] = [pscustomobject]@{ Def = @($gwS.Sheet, $gwS.Title, $gwS.Title, $gwH, ('CSV の「' + $gwH + '」列の原文。'), ''); N = 0 }
                    }
                    if (-not $gwSeen.ContainsKey($gwK)) { $gwSeen[$gwK] = 1; $gwAux[$gwK].N++; $gwSeq.Add($gwK) }
                    $gwHit = $true
                }
                if (-not $gwHit) { Gd-Miss $gwMiss ($gwS.Sheet + '「' + $gwS.Title + '」の列「' + $gwH + '」') }
            }
        }
        Gd-Merge $gwAuxO $gwSeq.ToArray()
        # 収集情報 (perf_meta.csv) のキー・④CPU判定の収集した値 (cpu_env.csv)
        Gd-Merge $gwMetaO ([string[]]$gwM.Meta)
        $gwSeen = @{}; foreach ($gwF in $gwM.Meta) { if (-not $gwSeen.ContainsKey($gwF)) { $gwSeen[$gwF] = 1; $gwMetaN[$gwF] = 1 + [int]$gwMetaN[$gwF] } }
        $gwSeen = @{}; $gwSeq = New-Object System.Collections.Generic.List[string]
        foreach ($gwE in $gwM.Ce) {
            if (-not $gwCe.ContainsKey($gwE.Key)) { $gwCe[$gwE.Key] = [pscustomobject]@{ Note = $gwE.Note; N = 0 } }
            if (-not $gwSeen.ContainsKey($gwE.Key)) { $gwSeen[$gwE.Key] = 1; $gwCe[$gwE.Key].N = $gwCe[$gwE.Key].N + 1; $gwSeq.Add($gwE.Key) }
        }
        Gd-Merge $gwCeO $gwSeq.ToArray()
    }
    $gwNames = $gwShO.ToArray()
    $gwLeg = Gd-Legend $gwNames
    # 「追加を推奨するメトリクス」の欄がどのブックにも無いとき (-NoRecommendedMetrics、または追加で集めるデータが無い) は、
    # その欄を案内する文 (。で区切った文) を載せない (レポートの詳細分析・凡例と同じ扱い)
    $gwNeedOn = ([int]$gwSumN['追加を推奨するメトリクス'] -gt 0)
    function GwNeed([string]$text) {
        if ($gwNeedOn -or -not $text.Contains('追加を推奨するメトリクス')) { return $text }
        return (@($text -split '(?<=。)' | Where-Object { -not $_.Contains('追加を推奨するメトリクス') }) -join '')
    }
    $gwBook = New-Object System.Collections.Generic.List[object]
    $gwUse = New-Object System.Collections.Generic.List[object]   # 表紙の「この説明書のシート」
    function GwAdd($gs, [string]$what, [string]$use) { $gwBook.Add([pscustomobject]@{ Name = $gs.Name; Kind = 'guide'; Obj = $gs; Hidden = $false }); $gwUse.Add(@($gs.Name, $what, $use)) }

    # ==== シート一覧 ====
    $gwG = Gd-New 'シート一覧' (@(5, 7, 20, 46, 30, 26, 52) + $gwBkW) $G_NAVY 'landscape'
    Gd-Title $gwG 'シート一覧' '作成したブックにあるシートを、並び順に載せます。元のデータが無いシートは作られません。内容・元のファイルは、作成したブックの凡例と同じです。'
    $gwRows = New-Object System.Collections.Generic.List[object]; $gwI = 0
    foreach ($gwNm in $gwShO) {
        $gwI++; $gwX = $gwSh[$gwNm]; $gwDef = $Gd.Sheet[$gwNm]
        if ($null -eq $gwDef) { Gd-Miss $gwMiss ('シート「' + $gwNm + '」'); $gwDef = @($gwNm, '', '', '', '', '') }
        $gwKb = [string]$gwDef[1]
        if ($gwKb -eq '') { $gwKb = '共通'; foreach ($gwF in @('①', '②', '③', '④')) { if ($gwNm.StartsWith($gwF)) { $gwKb = $gwF } } }
        $gwDs = [string]$gwDef[2]; if ($gwDs -eq '') { $gwDs = $gwX.Rec.Desc }; if ($gwDs -eq '') { $gwDs = $G_NODESC }
        $gwFs = [string]$gwDef[3]; if ($gwFs -eq '') { $gwFs = ($gwX.Src -join '・') }
        $gwNt = GwNeed ([string]$gwDef[5])
        if ($gwX.Hid -gt 0) { $gwNt += $(if ($gwNt -ne '') { "`n" } else { '' }) + '作成したブックのうち ' + $gwX.Hid + ' 個では、期待されるデータが無いため非表示です。' }
        $gwRows.Add((GwRow @($gwI, $gwKb, $gwNm, $gwDs, $gwFs, [string]$gwDef[4], $gwNt) $gwX.N))
    }
    Gd-Table $gwG (@(@('No.', 'num', 1), @('区分', 'center', 1), @('シート名', 'key', 1), @('内容', 'text', 1), @('元のファイル', 'small', 1), @('作られる条件', 'text', 1), @('注意点', 'warn', 1)) + $gwBkC) $gwRows 1 $true $true
    Gd-Para $gwG '区分: ① jboss-cli (JBoss の統計)、② jstat・jcmd・JFR (JVM)、③ top・ps・/proc (OS から見たプロセス・スレッド・CPU の待ち)、④ CPU 数の判定 (-XX:ActiveProcessorCount)。' $G_FOOT
    GwAdd $gwG 'タスクのブックのシート (並び順)・内容・元のファイル・作られる条件・注意点。' 'どのシートを見ればよいかを探す'

    # ==== サマリーの項目 ====
    $gwG = Gd-New 'サマリーの項目' (@(5, 30, 44, 26, 52, 52) + $gwBkW) $G_NAVY 'landscape'
    Gd-Title $gwG 'サマリーの項目' 'サマリー (タスクのブックの先頭のシート) のセクションを上から順に載せます。データが無く作られなかったセクションは載せていません。'
    Gd-Heading $gwG 'セクション'
    $gwRows = New-Object System.Collections.Generic.List[object]; $gwI = 0
    foreach ($gwR in $Gd.Sum) {
        $gwNn = [int]$gwSumN[[string]$gwR[0]]; if ($gwNn -le 0) { continue }
        $gwI++; $gwRows.Add((GwRow @($gwI, [string]$gwR[1], [string]$gwR[2], [string]$gwR[3], (GwNeed ([string]$gwR[4])), (GwNeed ([string]$gwR[5]))) $gwNn))
    }
    Gd-Table $gwG (@(@('No.', 'num', 1), @('セクション', 'key', 1), @('内容', 'text', 1), @('列・表示', 'small', 1), @('読み方', 'text', 1), @('注意点', 'warn', 1)) + $gwBkC) $gwRows 0
    $gwRows = New-Object System.Collections.Generic.List[object]
    foreach ($gwR in $Gd.SumItem) {
        $gwNn = [int]$gwSiN[$gwR[0] + "`t" + $gwR[2]]; if ($gwNn -le 0) { continue }
        $gwRows.Add((GwRow @($gwR[1], $gwR[2], (GwNeed ([string]$gwR[3]))) $gwNn))
    }
    if ($gwRows.Count -gt 0) {
        Gd-Heading $gwG 'セクションの項目'
        Gd-Para $gwG 'セクションの表の列と、行の項目 (1 列目) です。'
        Gd-Table $gwG (@(@('セクション', 'key', 2), @('項目', 'text', 1), @('説明', 'text', 3)) + $gwBkC) $gwRows 0
    }
    if ($gwKpO.Count -gt 0) {
        Gd-Heading $gwG '主要指標の行'
        Gd-Para $gwG '主要指標の表に載せた指標です (値の無い指標は載せません)。< > の部分は、データソース・リスナーなどの名前になります。'
        $gwRows = New-Object System.Collections.Generic.List[object]
        foreach ($gwK in $gwKpO) {
            $gwX = $gwKp[$gwK]; $gwDef = $gwX.Def
            if ($null -ne $gwDef) {
                $gwNm = [string]$gwDef[2]; if ($gwNm -eq '') { $gwNm = [string]$gwDef[1] }
                $gwRows.Add((GwRow @($gwX.Cat, $gwNm, $(if ($gwX.Unit -ne '') { $gwX.Unit } else { '－' }), [string]$gwDef[3], [string]$gwDef[4]) $gwX.N))
            } else { $gwRows.Add((GwRow @($gwX.Cat, $gwX.Name, $(if ($gwX.Unit -ne '') { $gwX.Unit } else { '－' }), '', $G_NODESC) $gwX.N)) }
        }
        Gd-Table $gwG (@(@('分類', 'key', 2), @('指標', 'text', 1), @('単位', 'center', 1), @('元のシート', 'small', 1), @('説明', 'text', 1)) + $gwBkC) $gwRows 0
    }
    GwAdd $gwG 'サマリーのセクション・表の列と行・主要指標の行の見方。' '結論と改善案を読む'

    # ==== グラフの項目 ====
    if ($gwChO.Count -gt 0) {
        $gwG = Gd-New 'グラフの項目' (@(20, 30, 9, 36, 20, 50, 46) + $gwBkW) $G_NAVY 'landscape'
        Gd-Title $gwG 'グラフの項目' ('「グラフ」シートのグラフを並び順に載せます。モノトーンのため、線の種類で系列を区別します (1 本目から ' + ($G_LINES -join ' → ') + ')。各グラフの下の「概況」は、そのグラフのデータから自動で書いた文です。データが無いグラフ・線は作られません。< > の部分は、データソース・ワーカーの名前になります。')
        $gwRows = New-Object System.Collections.Generic.List[object]
        foreach ($gwK in $gwChO) {
            $gwX = $gwCh[$gwK]; $gwDef = $gwX.Def
            $gwNm = $gwX.Title; $gwHow = $G_NODESC; $gwWarn = ''; $gwDyn = ''
            if ($null -ne $gwDef) {
                $gwNm = [string]$gwDef[1]; if ($gwNm -eq '') { $gwNm = [string]$gwDef[0] }
                $gwDyn = [string]$gwDef[2]; $gwHow = [string]$gwDef[3]; $gwWarn = [string]$gwDef[4]
            }
            if ($gwNm.Contains('<')) { $gwNm += "`n(" + (@($gwX.Titles | Select-Object -First 4) -join '、') + $(if ($gwX.Titles.Count -gt 4) { ' ほか' } else { '' }) + ')' }
            $gwLn = @(); for ($gwJ = 0; $gwJ -lt $gwX.Names.Count -and $gwJ -lt 8; $gwJ++) { $gwLn += $(if ($gwDyn -ne '') { $gwX.Names[$gwJ] } else { $gwX.Names[$gwJ] + ' (' + $G_LINES[$gwJ % $G_LINES.Count] + ')' }) }
            $gwLt = ($gwLn -join '・') + $(if ($gwX.Names.Count -gt 8) { ' ほか' } else { '' })
            if ($gwDyn -ne '') { $gwLt = $gwDyn + "`n" + $gwLt }
            $gwRows.Add((GwRow @($gwX.Sec, $gwNm, $(if ($gwX.Unit -ne '') { $gwX.Unit } else { '－' }), $gwLt, ($gwX.Src -join '・'), $gwHow, $gwWarn) $gwX.N))
        }
        Gd-Table $gwG (@(@('セクション', 'key', 1), @('グラフ', 'text', 1), @('縦軸', 'center', 1), @('線 (系列と線の種類)', 'small', 1), @('元のシート', 'small', 1), @('見方', 'text', 1), @('注意する形', 'warn', 1)) + $gwBkC) $gwRows 0 $true $true
        GwAdd $gwG 'グラフのシートの各グラフの線・元のシート・見方・注意する形。' 'グラフを読む'
    }

    # ==== データシートの項目 ====
    $gwRows = New-Object System.Collections.Generic.List[object]
    foreach ($gwNm in $gwShO) {
        if (-not $gwColO.ContainsKey($gwNm)) { continue }
        foreach ($gwId in $gwColO[$gwNm]) {
            $gwX = $gwCol[$gwNm + "`t" + $gwId]; $gwC = $gwX.Rec
            $gwDs = Gd-ColDesc $gwNm $gwId $gwC.Label $gwC.Op
            if ($null -eq $gwDs) { Gd-Miss $gwMiss ($gwNm + ' の列「' + $gwC.Label + '」(' + $gwId + ')'); $gwDs = $G_NODESC }
            $gwEx = $Gd.Extra[$gwNm + '|' + $gwId]; if ($null -ne $gwEx) { $gwDs += "`n" + $gwEx }
            $gwFm = $G_FMT[$gwC.Fmt]; if ($null -eq $gwFm) { $gwFm = $gwC.Fmt }; if ($gwC.Bar) { $gwFm += '・データバー' }
            $gwRows.Add((GwRow @($gwNm, $gwC.Cat, $gwC.Label, $gwC.Key, $gwFm, $gwC.Calc, $gwDs, ($gwX.Cf -join "`n")) $gwX.N))
        }
    }
    if ($gwRows.Count -gt 0) {
        $gwG = Gd-New 'データシートの項目' (@(18, 16, 18, 24, 11, 30, 56, 28) + $gwBkW) $G_NAVY 'landscape'
        Gd-Title $gwG 'データシートの項目' 'データシート (時系列の表) の列を、レポートの並び順に載せます。分類 = 4 行目、項目 = 5 行目 (見出し)、元の列名・計算式 = 6 行目です。元の CSV に無い列・値の無い列は作られないため、ここにも載せていません。強調表示の条件は、レポートのセルが濃淡で表示される条件です。'
        Gd-Table $gwG (@(@('シート', 'key', 1), @('分類', 'text', 1), @('項目', 'text', 1), @('元の列名・計算式', 'small', 1), @('表示形式', 'center', 1), @('計算方法', 'small', 1), @('説明', 'text', 1), @('強調表示の条件', 'warn', 1)) + $gwBkC) $gwRows 0 $true $true
        Gd-Para $gwG '「区間」= 前回の取得からの増分 (Δ)、「÷ 経過秒」= 1 秒あたり。累計のカウンタが減ったとき (再起動・統計のクリア) は、その回の値をそのまま増分とします。' $G_FOOT
        GwAdd $gwG 'データシートの各列の分類・見出し・元の列名・計算方法・説明・強調表示の条件 (オートフィルターで絞り込めます)。' '列の意味・単位・計算方法を調べる'
    }

    # ==== 補助シートの項目 (②JFR上位・②JFR記録・④CPU判定・収集情報) ====
    if ($gwAuxO.Count -gt 0 -or $gwMetaO.Count -gt 0 -or $gwCeO.Count -gt 0) {
        $gwG = Gd-New '補助シートの項目' (@(14, 36, 26, 60, 40) + $gwBkW) $G_NAVY 'landscape'
        Gd-Title $gwG '補助シートの項目' 'セクション (小さな表) を縦に並べたシート (②JFR上位・②JFR記録・④CPU判定・収集情報) の、セクションと項目です。「（このセクション）」の行は、セクション全体の説明です。'
        if ($gwAuxO.Count -gt 0) {
            $gwRows = New-Object System.Collections.Generic.List[object]
            foreach ($gwK in $gwAuxO) {
                $gwX = $gwAux[$gwK]; $gwI = $gwX.Def
                $gwRows.Add((GwRow @($gwI[0], $gwI[2], $(if ($gwI[3] -eq '（全体）') { '（このセクション）' } else { $gwI[3] }), $gwI[4], $gwI[5]) $gwX.N))
            }
            Gd-Table $gwG (@(@('シート', 'key', 1), @('セクション', 'text', 1), @('項目', 'text', 1), @('説明', 'text', 1), @('注意点', 'warn', 1)) + $gwBkC) $gwRows 1
        }
        if ($gwMetaO.Count -gt 0) {
            Gd-Heading $gwG '収集情報（perf_meta.csv）の項目'
            Gd-Para $gwG '収集情報シートの perf_meta.csv のセクションに載せたキーです (perf-metrics.sh が収集開始時に書いた値)。'
            $gwRows = New-Object System.Collections.Generic.List[object]
            foreach ($gwK in $gwMetaO) {
                $gwP = $gwK.Split('.')[0]; $gwCl = $MetaCat[$gwP]; if ($null -eq $gwCl) { $gwCl = $gwP }
                $gwLb = $MetaLabel[$gwK]; if ($null -eq $gwLb) { $gwLb = $(if ($gwK.Length -gt $gwP.Length + 1) { $gwK.Substring($gwP.Length + 1) } else { $gwK }) }
                $gwDs = $Gd.Meta[$gwK]; if ($null -eq $gwDs) { $gwDs = 'perf_meta.csv の値 (この説明書に説明の無いキー)。' }
                $gwRows.Add((GwRow @($gwCl, $gwLb, $gwK, $gwDs) ([int]$gwMetaN[$gwK])))
            }
            Gd-Table $gwG (@(@('分類', 'key', 1), @('項目', 'text', 1), @('キー', 'small', 1), @('説明', 'text', 2)) + $gwBkC) $gwRows 0
        }
        if ($gwCeO.Count -gt 0) {
            Gd-Heading $gwG '④CPU判定の収集した値（cpu_env.csv）'
            Gd-Para $gwG '④CPU判定シートの「収集した値」に載せた項目です。説明の無い項目は、perf-metrics.sh が書いた説明 (cpu_env.csv の note) を載せます。'
            $gwRows = New-Object System.Collections.Generic.List[object]
            foreach ($gwK in $gwCeO) {
                $gwP = $gwK.Split('.', 2); $gwCl = $G_CECAT[$gwP[0]]; if ($null -eq $gwCl) { $gwCl = $gwP[0] }
                $gwDs = $Gd.CEnv[$gwK]; if ($null -eq $gwDs) { $gwDs = $gwCe[$gwK].Note }; if ([string]::IsNullOrEmpty($gwDs)) { $gwDs = 'cpu_env.csv の値。' }
                $gwRows.Add((GwRow @(($gwCl + ' / ' + $(if ($gwP.Count -gt 1) { $gwP[1] } else { '' })), $gwDs) $gwCe[$gwK].N))
            }
            Gd-Table $gwG (@(@('分類 / 項目', 'key', 2), @('説明', 'text', 3)) + $gwBkC) $gwRows 0
        }
        GwAdd $gwG 'セクションを縦に並べたシート (②JFR上位・②JFR記録・④CPU判定・収集情報) のセクションと項目。' 'JFR・CPU 判定・収集条件の項目を調べる'
    }

    # ==== 比較サマリーの項目 ====
    if ($null -ne $gwCmp) {
        $gwG = Gd-New '比較サマリーの項目' @(16, 34, 9, 10, 62, 16, 10, 16) $G_NAVY 'landscape'
        Gd-Title $gwG '比較サマリーの項目' ('この実行で作成した比較サマリー (' + $gwCmp.File + ') のシート・比べ方・指標です。ECS サービス内のタスク間の比較と、サービスごとのタスクの平均・中央値によるサービス間の比較を載せています。')
        Gd-Heading $gwG 'シート'
        $gwRows = New-Object System.Collections.Generic.List[object]
        foreach ($gwNm in $gwCmp.Sheets) {
            $gwDef = $null; foreach ($gwR in $Gd.CmpSheet) { if ($gwNm.StartsWith([string]$gwR[0], [StringComparison]::Ordinal)) { $gwDef = $gwR; break } }
            if ($null -eq $gwDef) { Gd-Miss $gwMiss ('比較サマリーのシート「' + $gwNm + '」'); $gwRows.Add(@($gwNm, $G_NODESC, '', '')) }
            else { $gwRows.Add(@($gwNm, [string]$gwDef[1], [string]$gwDef[2], [string]$gwDef[3])) }
        }
        Gd-Table $gwG @(@('シート', 'key', 2), @('内容', 'text', 3), @('作られる条件', 'text', 1), @('注意点', 'warn', 2)) $gwRows -1
        Gd-Heading $gwG '比べ方'
        foreach ($gwF in $Gd.CmpHow) { Gd-Para $gwG ('・' + $gwF) }
        $gwG.R = $gwG.R + 1
        Gd-Heading $gwG '指標'
        Gd-Para $gwG 'タスクごとに次の値を 1 つずつ求めます。向き: ↑ = 値が大きいほど負荷・問題が大きい。下限: 比べる値の大きいほうがこれより小さいときは差を比べません。グラフ: グラフのシートに載せる比較。'
        $gwRows = New-Object System.Collections.Generic.List[object]
        foreach ($gwD in $CmpDefs) {
            $gwRows.Add(@($gwD.Cat, $gwD.Label, (Unit-Text $gwD), $(if ($null -ne $G_FMT[$gwD.Fmt]) { $G_FMT[$gwD.Fmt] } else { $gwD.Fmt }), $gwD.Desc, $(if ($gwD.Dir -eq 1) { '↑ 大きいほど負荷' } else { '－' }), (CmpTxt $gwD.Floor $gwD.Fmt), $(switch ($gwD.Chart) { 2 { 'サービス間・タスク間' } 1 { 'サービス間' } default { '－' } })))
        }
        Gd-Table $gwG @(@('分類', 'key', 1), @('指標', 'text', 1), @('単位', 'center', 1), @('表示形式', 'center', 1), @('求め方', 'text', 1), @('向き', 'center', 1), @('下限', 'center', 1), @('グラフ', 'center', 1)) $gwRows 0 $false $true
        GwAdd $gwG '比較サマリー (別のブック) のシート・比べ方・指標 (求め方・向き・下限)。' 'サービス間・タスク間の差を読む'
    }

    # ==== 判定基準 ====
    $gwRows = New-Object System.Collections.Generic.List[object]
    foreach ($gwNm in $gwShO) {
        if (-not $gwColO.ContainsKey($gwNm)) { continue }
        foreach ($gwId in $gwColO[$gwNm]) { $gwX = $gwCol[$gwNm + "`t" + $gwId]; if ($gwX.Cf.Count -gt 0) { $gwRows.Add((GwRow @($gwNm, ($gwX.Rec.Cat + ' / ' + $gwX.Rec.Label), ($gwX.Cf -join "`n")) $gwX.N)) } }
    }
    # 強調表示の条件の表に「ブック」の列があるときは 4 列 (凡例の表の 3 列目は 2 列を結合)
    $gwJw = @(24, 74, 64); $gwJs = 1; if ($gwMulti -and $gwRows.Count -gt 0) { $gwJw = @(24, 74, 55, 9); $gwJs = 2 }
    $gwG = Gd-New '判定基準' $gwJw $G_BURG 'landscape'
    Gd-Title $gwG '判定基準' 'サマリーの所見の重要度・詳細分析の評価の基準と、データシートで強調表示される条件です (レポートの凡例と同じ基準)。'
    $gwT = $gwLeg['所見の判定']
    if ($null -ne $gwT -and $null -ne $gwT.Head) { Gd-Heading $gwG '所見の判定'; Gd-Table $gwG @(@($gwT.Head[0], 'key', 1), @($gwT.Head[1], 'text', 1), @($gwT.Head[2], 'warn', $gwJs)) $gwT.Rows -1 }
    $gwT = $gwLeg['詳細分析の考え方']
    if ($null -ne $gwT -and $null -ne $gwT.Head -and @($gwSumN.Keys | Where-Object { $_ -like '詳細分析*' }).Count -gt 0) { Gd-Heading $gwG '詳細分析の考え方'; Gd-Table $gwG @(@($gwT.Head[0], 'key', 1), @($gwT.Head[1], 'text', 1), @($gwT.Head[2], 'warn', $gwJs)) $gwT.Rows -1 }
    if ($gwRows.Count -gt 0) {
        Gd-Heading $gwG 'データシートで強調表示される条件'
        Gd-Para $gwG 'レポートのデータシートのセルが、次の条件で濃淡 (■ 要対応 = 濃いグレーに白い太字、▲ 注意 = グレーに太字、● 参考 = 薄いグレー) で表示されます。'
        Gd-Table $gwG (@(@('シート', 'key', 1), @('項目 (分類 / 見出し)', 'text', 1), @('条件 → 重要度', 'warn', 1)) + $gwBkC) $gwRows 0
    }
    GwAdd $gwG '所見の重要度・詳細分析の評価の基準・データシートで強調表示される条件。' '■ 要対応・▲ 注意 の根拠を確かめる'

    # ==== 用語集 ====
    $gwG = Gd-New '用語集' @(30, 86, 44) $G_NAVY 'landscape'
    Gd-Title $gwG '用語集' 'レポートで使う用語です。'
    $gwRows = New-Object System.Collections.Generic.List[object]
    foreach ($gwR in $Gd.Glos) {
        # 「追加を推奨するメトリクス」の欄でだけ使う用語 (ECS Exec) は、欄が無いときは載せない
        if (-not $gwNeedOn -and ([string]$gwR[2]).Contains('追加を推奨するメトリクス')) { continue }
        $gwRows.Add(@([string]$gwR[0], (GwNeed ([string]$gwR[1])), [string]$gwR[2]))
    }
    Gd-Table $gwG @(@('用語', 'key', 1), @('説明', 'text', 1), @('主なシート', 'small', 1)) $gwRows 0 $true $true
    GwAdd $gwG 'レポートで使う用語の説明。' '用語の意味を調べる'

    # ==== 表紙 (先頭) ====
    $gwG = Gd-New '表紙' @(24, 36, 36, 36) $G_NAVY 'portrait'
    Gd-Title $gwG '性能試験メトリクス レポート 項目説明書' ('New-PerfMetricsReport.ps1 ' + $Version + ' で作成したブック (タスクのブック ' + $gwN + ' 個' + $(if ($null -ne $gwCmp) { '・比較サマリー' } else { '' }) + ') に、実際に出力したシート・項目の一覧と説明です。元のデータが無く作られなかったシート・列・グラフは載せていません。')
    Gd-Heading $gwG 'この説明書について'
    $gwFiles = @($gwMans | ForEach-Object { $_.File })
    $gwKv = New-Object System.Collections.Generic.List[object]
    $gwKv.Add(@('対象のブック', ((@($gwFiles | Select-Object -First 30) -join "`n") + $(if ($gwFiles.Count -gt 30) { "`n…ほか " + ($gwFiles.Count - 30) + ' 個' } else { '' })), $false))
    if ($null -ne $gwCmp) { $gwKv.Add(@('比較サマリー', $gwCmp.File, $false)) }
    # (配列の中の + はかっこで囲む: カンマのほうが + より先に結び付く)
    $gwKv.Add(@('作成日時', ((Get-Date -Format 'yyyy/MM/dd HH:mm') + '　New-PerfMetricsReport.ps1 ' + $Version), $false))
    $gwKv.Add(@('入力', $InputPath, $false))
    $gwKv.Add(@('時刻の表示', $(if ($UseRecordedTime) { 'コンテナで記録した時刻 (-UseRecordedTime)' } else { 'この PC のタイムゾーン (' + [TimeZoneInfo]::Local.DisplayName + ')' }), $false))
    if ($From -ne '' -or $To -ne '') { $gwKv.Add(@('期間の指定', (Get-RangeArgText), $false)) }
    if ($SvcSel.Count -gt 0) { $gwKv.Add(@('ECS サービスの指定', ('-Service ' + ($SvcSel -join ',') + ' (指定した ECS サービスのタスクだけ)'), $false)) }
    if ($NoRecommendedMetrics) { $gwKv.Add(@('追加を推奨するメトリクス', 'サマリーに出力していません (-NoRecommendedMetrics)。', $false)) }
    if ($script:ChartTimeUnitEff -ne 'auto') { $gwKv.Add(@('グラフ横軸の時間単位', ((Get-ChartTimeUnitLabel $script:ChartTimeUnitEff) + ' (-ChartTimeUnit ' + $script:ChartTimeUnitEff + ')'), $false)) }
    if ($NoTxSeparatePool -ne 'auto') { $gwKv.Add(@('XA 接続プールの出力条件', ('no-tx-separate-pool=' + $NoTxSeparatePool), $false)) }
    if ($gwMulti) { $gwKv.Add(@('「ブック」の列', 'その項目があるブックの数 / 作成したタスクのブックの数。ブックによって元のデータが違うため、一部のブックにしか無い項目もあります。', $false)) }
    Gd-KV $gwG $gwKv
    Gd-Heading $gwG 'この説明書のシート'
    $gwRows = New-Object System.Collections.Generic.List[object]
    foreach ($gwR in $gwUse) { $gwRows.Add($gwR) }
    Gd-Table $gwG @(@('シート', 'key', 1), @('内容', 'text', 2), @('使いどころ', 'text', 1)) $gwRows -1
    Gd-Heading $gwG '表記'
    Gd-KV $gwG @(@('ミッドナイトネイビーの文字', 'シート名・項目名・見出し (表の見出しはミッドナイトネイビーの塗りに白い文字)', $false), @('バーガンディの文字', '警告・注意 (判定のしきい値・強調表示される条件・取り扱いの注意)', $true), @('濃いグレーの文字', '説明・値', $false), @('グレーの塗り', '区切り (シート・セクションなどが変わるたびに交互に塗ります)', $false))
    $gwT = $gwLeg['このブックの見方']
    if ($null -ne $gwT -and $gwT.Paras.Count -gt 0) { Gd-Heading $gwG 'レポートの共通の読み方'; foreach ($gwF in $gwT.Paras) { Gd-Para $gwG ('・' + $gwF) }; $gwG.R = $gwG.R + 1 }
    $gwT = $gwLeg['注意事項']
    if ($null -ne $gwT -and $gwT.Paras.Count -gt 0) { Gd-Heading $gwG '注意事項' $true; foreach ($gwF in $gwT.Paras) { Gd-Para $gwG ('・' + $gwF) $G_PARAW } }
    $gwBook.Insert(0, [pscustomobject]@{ Name = '表紙'; Kind = 'guide'; Obj = $gwG; Hidden = $false })

    [void](Write-Book $gwPath $gwBook {
            param($zip, $b, $idx, $ent)
            Add-TextEntry $zip $ent (Gd-SheetXml $b.Obj $idx)
        } '性能試験メトリクス レポート 項目説明書' 'item guide' $GuideStylesXml)
    Write-Info ("作成しました: {0} （項目説明書、シート {1}、{2:N1} 秒）" -f $gwPath, $gwBook.Count, $gwSw.Elapsed.TotalSeconds)
    if ($gwMiss.Count -gt 0) { Write-Info ('項目説明書: 説明の無い項目が ' + $gwMiss.Count + ' 個あります (「この項目の説明はまだありません」と表示): ' + (@($gwMiss | Select-Object -First 10) -join ' / ') + $(if ($gwMiss.Count -gt 10) { ' ほか' } else { '' })) }
    $script:Created.Add($gwPath)
}

#------------------------------------------------------------------------------
# 作成する perf/ を選ぶ (-LatestPerService)
#------------------------------------------------------------------------------
function Start-Key($x) { if ($null -ne $x.Who.Start) { return $x.Who.Start }; return [DateTime]::MinValue }
function Start-Text($x) { if ($null -ne $x.Who.Start) { return $x.Who.Start.ToString('yyyy/MM/dd HH:mm:ss', $Inv) }; return '日時不明' }
function Latest-Key($x) {
    if ($null -ne $x.Who -and $x.Who.PSObject.Properties['End'] -and $null -ne $x.Who.End) { return $x.Who.End }
    if ($null -ne $x.Who -and $x.Who.PSObject.Properties['SortEndLocal'] -and $null -ne $x.Who.SortEndLocal) { return $x.Who.SortEndLocal }
    if ($null -ne $x.Who -and $x.Who.PSObject.Properties['SortEndEp'] -and $null -ne $x.Who.SortEndEp) {
        return ([DateTime]::new(1970, 1, 1, 0, 0, 0, [DateTimeKind]::Unspecified)).AddSeconds([double]$x.Who.SortEndEp)
    }
    if ($null -ne $x.Who -and $null -ne $x.Who.Start) { return $x.Who.Start }
    return [DateTime]::MinValue
}
function Latest-Text($x) {
    $t = $(if ($null -ne $x.Who -and $x.Who.PSObject.Properties['End'] -and $null -ne $x.Who.End) { $x.Who.End } elseif ($null -ne $x.Who) { $x.Who.Start } else { $null })
    if ($null -ne $t) { return $t.ToString('yyyy/MM/dd HH:mm:ss', $Inv) }
    return '日時不明'
}
function Comp-Rank([string]$c) { if ($c -eq 'front') { return 0 }; if ($c -eq 'back') { return 1 }; return 2 }
# コンテナ (フロント / バック)・ECS サービスの組み合わせごとに、最終日時 (cpu_sched.csv 最終行の timestamp。無ければ perf_meta.csv の開始時刻) の新しいものから n 件 (0 = すべて) を選び、
# 作成する順 (フロント → バック、サービス名、最終日時の古い順) に並べて返す。日時が分からないものは最も古い扱い
function Select-Latest($all, [int]$n) {
    $groups = [ordered]@{}
    foreach ($x in $all) {
        $gk = $x.Who.Comp + '|' + $x.Who.Svc
        if (-not $groups.Contains($gk)) { $groups[$gk] = New-Object System.Collections.Generic.List[object] }
        $groups[$gk].Add($x)
    }
    $sel = New-Object System.Collections.Generic.List[object]
    if ($n -gt 0) { Write-Info ("ECS サービスごと (フロント / バックは別) に、最終日時 (cpu_sched.csv 最終行) の新しいものから {0} 件ずつ作成します (-LatestPerService {0})" -f $n) }
    foreach ($gk in $groups.Keys) {
        $g = @($groups[$gk] | Sort-Object -Property @{ Expression = { Latest-Key $_ }; Descending = $true }, @{ Expression = { Start-Key $_ }; Descending = $true }, @{ Expression = { $_.Label }; Descending = $true })
        $take = $g.Count; if ($n -gt 0 -and $n -lt $take) { $take = $n }
        for ($i = 0; $i -lt $take; $i++) { $sel.Add($g[$i]) }
        if ($n -gt 0) {
            $gl = $g[0].Who.Label; if ($gl -eq '') { $gl = '(コンテナ・サービス不明)' }
            Write-Info ("  {0}: {1} 件中 {2} 件 ({3} ～ {4}){5}" -f $gl, $g.Count, $take, (Latest-Text $g[$take - 1]), (Latest-Text $g[0]), $(if ($take -lt $g.Count) { '。古い ' + ($g.Count - $take) + ' 件は作成しません' } else { '' }))
        }
    }
    return , @($sel | Sort-Object -Property @{ Expression = { Comp-Rank $_.Who.Comp } }, @{ Expression = { $_.Who.Comp } }, @{ Expression = { $_.Who.Svc } }, @{ Expression = { Latest-Key $_ } }, @{ Expression = { Start-Key $_ } }, @{ Expression = { $_.Label } })
}

#------------------------------------------------------------------------------
# 対話モード (input/ の zip 自動認識・選択ダイアログ・出力条件設定ダイアログ)
#------------------------------------------------------------------------------
function Normalize-UserText([string]$s) {
    if ($null -eq $s) { return '' }
    $sb = New-Object System.Text.StringBuilder $s.Length
    foreach ($ch in $s.ToCharArray()) {
        $code = [int]$ch
        if ($code -ge 0xFF10 -and $code -le 0xFF19) { [void]$sb.Append([char]($code - 0xFF10 + 0x30)) }
        elseif ($code -eq 0xFF1A) { [void]$sb.Append(':') }
        elseif ($code -eq 0xFF0F) { [void]$sb.Append('/') }
        elseif ($code -eq 0xFF0D -or $code -eq 0x2212 -or $code -eq 0x30FC) { [void]$sb.Append('-') }
        elseif ($code -eq 0xFF0C) { [void]$sb.Append(',') }
        elseif ($code -eq 0x3000) { [void]$sb.Append(' ') }
        elseif ($code -eq 0xFF34 -or $code -eq 0xFF54) { [void]$sb.Append('T') }
        else { [void]$sb.Append($ch) }
    }
    return $sb.ToString().Trim()
}

function Format-ByteSize([long]$bytes) {
    if ($bytes -lt 1024) { return ('{0} B' -f $bytes) }
    if ($bytes -lt 1048576) { return ('{0:N1} KB' -f ($bytes / 1024.0)) }
    if ($bytes -lt 1073741824) { return ('{0:N2} MB' -f ($bytes / 1048576.0)) }
    return ('{0:N2} GB' -f ($bytes / 1073741824.0))
}

function Epoch-ToDisplayDateTime([double]$ep, [bool]$useRecorded, [double]$recOffset) {
    $PerfRpt::UseRecorded = $useRecorded
    $PerfRpt::RecOffset = $recOffset
    $PerfRpt::ResetTz()
    return [DateTime]::FromOADate($PerfRpt::XT($ep))
}

function Get-CsvTimeRangeFromStream([IO.Stream]$stream, [double]$recOffset, [string]$source) {
    $sr = New-Object IO.StreamReader($stream, $Utf8, $true)
    try {
        $PerfRpt::RecOffset = $recOffset
        return $PerfRpt::TimeRange($sr, $source)
    } finally { $sr.Dispose() }
}

$InspectTsOrder = @('cpu_sched.csv', 'cli_jvm.csv', 'jvm_jstat_gc.csv', 'cli_datasource.csv') + @($TsNames | Where-Object { @('cpu_sched', 'cli_jvm', 'jvm_jstat_gc', 'cli_datasource') -notcontains $_ } | ForEach-Object { $_ + '.csv' })

function Inspect-PerfDirEntryMap($fileMap, [string]$dirInZip, [string]$arcLabel, [bool]$hasJfrFiles) {
    $hasDataFile = $false
    foreach ($df in $DataFiles) {
        if ($fileMap.ContainsKey($df)) { $hasDataFile = $true; break }
    }
    if (-not $hasDataFile) { return $null }

    $meta = [ordered]@{}
    if ($fileMap.ContainsKey('perf_meta.csv')) {
        $es = $fileMap['perf_meta.csv'].Open()
        try { $meta = Get-PerfMeta (Read-MetaTable $es) } finally { $es.Dispose() }
    }
    $recOffset = Get-RecOffsetFromMeta $meta

    $hasTsData = $false; $minEp = $null; $maxEp = $null; $cpuTr = $null; $periodSrc = ''
    foreach ($csvName in $InspectTsOrder) {
        if (-not $fileMap.ContainsKey($csvName)) { continue }
        $es = $fileMap[$csvName].Open()
        try { $tr = Get-CsvTimeRangeFromStream $es $recOffset $csvName } finally { $es.Dispose() }
        if ($null -ne $tr) {
            $hasTsData = $true
            $minEp = $tr.MinEp; $maxEp = $tr.MaxEp; $periodSrc = $csvName
            if ($csvName -eq 'cpu_sched.csv') { $cpuTr = $tr }
            break
        }
    }
    if (-not $hasTsData) {
        if (-not ($ConvertJfr -and $hasJfrFiles)) { return $null }
    }

    $st = Resolve-StartTimeFromCpuRange $cpuTr $meta
    $fallbackLid = ''
    if ($dirInZip -ne '') {
        $segs = $dirInZip.Trim('/').Split('/')
        if ($segs.Length -ge 2) { $fallbackLid = $segs[$segs.Length - 2] } else { $fallbackLid = $segs[0] }
    } else { $fallbackLid = $arcLabel }
    $fullLabel = $(if ($dirInZip -ne '') { $arcLabel + ' > ' + $dirInZip } else { $arcLabel })
    $who = Get-WhoFromData $meta $dirInZip $fallbackLid $st $fullLabel
    return [pscustomobject]@{
        Who = $who
        IsCurrent = ($dirInZip -match '(^|/)current(/|$)')
        Label = $fullLabel
        MinEp = $minEp
        MaxEp = $maxEp
        PeriodSrc = $periodSrc
        RecOffset = $recOffset
    }
}

function Inspect-PerfDirOnDisk([string]$dir, [string]$label) {
    if (-not (Test-PerfDir $dir)) { return $null }
    $meta = Read-Meta $dir
    $recOffset = Get-RecOffsetFromMeta $meta
    $hasTsData = $false; $minEp = $null; $maxEp = $null; $periodSrc = ''
    foreach ($csvName in $InspectTsOrder) {
        $cp = Join-Path $dir $csvName
        if (-not (Test-Path -LiteralPath $cp)) { continue }
        $fs = [IO.File]::OpenRead($cp)
        try { $tr = Get-CsvTimeRangeFromStream $fs $recOffset $cp } finally { $fs.Dispose() }
        if ($null -ne $tr) {
            $hasTsData = $true
            $minEp = $tr.MinEp; $maxEp = $tr.MaxEp; $periodSrc = $csvName
            break
        }
    }
    if (-not $hasTsData) {
        $jfrDir = Join-Path $dir 'jfr'
        $hasJfr = $ConvertJfr -and (Test-Path -LiteralPath (Join-Path $jfrDir 'PerfJfrCsv.java')) -and (@(Get-ChildItem -LiteralPath $jfrDir -Recurse -File -Filter '*.jfr' -ErrorAction SilentlyContinue).Count -gt 0)
        if (-not $hasJfr) { return $null }
    }
    $who = Get-Who $meta $dir $label
    return [pscustomobject]@{
        Who = $who
        IsCurrent = ($dir -match '[\\/]current[\\/]')
        Label = $label
        MinEp = $minEp
        MaxEp = $maxEp
        PeriodSrc = $periodSrc
        RecOffset = $recOffset
    }
}

# 入れ子 zip をメモリに載せる上限 (8 MiB)。これを超えるか Length 不明 (<0) のときは一時ファイルへ退避する (P2)。
$NestedZipMemLimit = 8 * 1024 * 1024

function Test-ZipSiblingPackTar([string]$tarPath, [string]$arcName, [string]$parentDirInZip, [string[]]$sibZipDirs, [hashtable]$dirFiles) {
    $parentLeaf = ''
    if ($parentDirInZip -ne '') {
        $psl = $parentDirInZip.LastIndexOf('/')
        $parentLeaf = $(if ($psl -ge 0) { $parentDirInZip.Substring($psl + 1) } else { $parentDirInZip })
    }
    if (-not (Test-PackTarName $arcName $parentLeaf)) { return $false }
    $tarExe = Join-Path $env:SystemRoot 'System32\tar.exe'
    if (-not (Test-Path -LiteralPath $tarExe)) { return $false }
    try {
        $entries = List-TarEntries $tarExe $tarPath
        if ($null -eq $entries -or $entries.Count -eq 0) { return $false }
        $tops = @{}; $entryMap = @{}
        foreach ($raw in $entries) {
            $norm = $raw.Replace('\', '/') -replace '^\./', ''
            $normTrim = $norm.TrimEnd('/')
            if ($normTrim -eq '') { continue }
            $sl = $normTrim.IndexOf('/')
            $top = $(if ($sl -ge 0) { $normTrim.Substring(0, $sl) } else { $normTrim })
            $tops[$top.ToLowerInvariant()] = $top
            if (-not $norm.EndsWith('/')) { $entryMap[$norm.ToLowerInvariant()] = $raw }
        }
        if ($tops.Count -ne 1) { return $false }
        $topKey = @($tops.Keys)[0]
        $matchFmap = $null
        foreach ($sd in $sibZipDirs) {
            $ssl = $sd.LastIndexOf('/')
            $sleaf = $(if ($ssl -ge 0) { $sd.Substring($ssl + 1) } else { $sd })
            if ($sleaf.ToLowerInvariant() -eq $topKey) { $matchFmap = $dirFiles[$sd]; break }
        }
        if ($null -eq $matchFmap) { return $false }
        $metaKey = $topKey + '/perf_meta.csv'; $cpuKey = $topKey + '/cpu_sched.csv'
        $hasMetaA = $entryMap.ContainsKey($metaKey); $hasMetaB = $matchFmap.ContainsKey('perf_meta.csv')
        $metaA = $null; $metaB = $null
        if ($hasMetaA -and $hasMetaB) {
            $mb = Read-TarEntryBytes $tarExe $tarPath $entryMap[$metaKey]
            if ($null -eq $mb) { return $false }
            $ms = New-Object IO.MemoryStream(, $mb)
            try { $metaA = Get-PerfMeta (Read-MetaTable $ms) } finally { $ms.Dispose() }
            $es = $matchFmap['perf_meta.csv'].Open()
            try { $metaB = Get-PerfMeta (Read-MetaTable $es) } finally { $es.Dispose() }
        }
        $hasCpuA = $entryMap.ContainsKey($cpuKey); $hasCpuB = $matchFmap.ContainsKey('cpu_sched.csv')
        $trA = $null; $trB = $null
        if ($hasCpuA -and $hasCpuB) {
            $cb = Read-TarEntryBytes $tarExe $tarPath $entryMap[$cpuKey]
            if ($null -eq $cb) { return $false }
            $ms = New-Object IO.MemoryStream(, $cb)
            try { $trA = Get-CsvTimeRangeFromStream $ms (Get-RecOffsetFromMeta $metaA) 'cpu_sched.csv' } finally { $ms.Dispose() }
            $es = $matchFmap['cpu_sched.csv'].Open()
            try { $trB = Get-CsvTimeRangeFromStream $es (Get-RecOffsetFromMeta $metaB) 'cpu_sched.csv' } finally { $es.Dispose() }
        }
        return (Compare-PackIdentity $metaA $metaB $trA $trB $hasMetaA $hasMetaB $hasCpuA $hasCpuB)
    } catch {
        return $false
    }
}

function Inspect-ZipArchive([IO.Compression.ZipArchive]$za, [string]$arcLabel, [int]$depth, [System.Collections.Generic.List[object]]$tasks) {
    $dirFiles = @{}
    $nestedArcs = New-Object System.Collections.Generic.List[object]
    $jfrJavaDirs = @{}; $jfrFileDirs = @{}
    foreach ($e in $za.Entries) {
        if ([string]::IsNullOrEmpty($e.Name)) { continue }
        $full = $e.FullName.Replace('\', '/').TrimStart('/')
        $slash = $full.LastIndexOf('/')
        $dir = $(if ($slash -ge 0) { $full.Substring(0, $slash) } else { '' })
        $fname = $(if ($slash -ge 0) { $full.Substring($slash + 1) } else { $full })
        $fl = $fname.ToLowerInvariant()
        if (-not $dirFiles.ContainsKey($dir)) { $dirFiles[$dir] = @{} }
        $dirFiles[$dir][$fl] = $e
        if ($ArchiveRe.IsMatch($fname)) {
            $nestedArcs.Add([pscustomobject]@{ Entry = $e; Dir = $dir; Name = $fname; Full = $full })
        }
        if ($fl -eq 'perfjfrcsv.java' -and $dir -match '(?:^|/)jfr$') {
            $pdir = $(if ($dir -eq 'jfr') { '' } else { $dir.Substring(0, $dir.Length - 4) })
            $jfrJavaDirs[$pdir] = $true
        }
        if ($fl.EndsWith('.jfr') -and $dir -match '(?:^|/)jfr(?:/|$)') {
            $pdir = [regex]::Replace($dir, '(?:^|/)jfr(?:/.*)?$', '')
            $jfrFileDirs[$pdir] = $true
        }
    }

    $perfParents = @{}
    foreach ($dir in ($dirFiles.Keys | Sort-Object)) {
        $fmap = $dirFiles[$dir]
        $hasData = $false
        foreach ($df in $DataFiles) { if ($fmap.ContainsKey($df)) { $hasData = $true; break } }
        if (-not $hasData) { continue }
        $ps = $dir.LastIndexOf('/')
        $pdir = $(if ($ps -ge 0) { $dir.Substring(0, $ps) } else { '' })
        if (-not $perfParents.ContainsKey($pdir)) { $perfParents[$pdir] = New-Object System.Collections.Generic.List[string] }
        $perfParents[$pdir].Add($dir)
        $hasJfr = ($jfrJavaDirs.ContainsKey($dir) -and $jfrFileDirs.ContainsKey($dir))
        $tk = Inspect-PerfDirEntryMap $fmap $dir $arcLabel $hasJfr
        if ($null -ne $tk) { $tasks.Add($tk) }
    }

    foreach ($na in ($nestedArcs | Sort-Object -Property Full)) {
        if ($depth -ge $MaxArchiveDepth) { continue }
        $subLbl = $arcLabel + ' > ' + $na.Full
        if ($na.Name.EndsWith('.zip', [StringComparison]::OrdinalIgnoreCase)) {
            $es = $null; $ms = $null; $fs = $null; $innerZa = $null; $spillPath = $null
            try {
                $es = $na.Entry.Open()
                $entLen = -1L
                try { $entLen = [long]$na.Entry.Length } catch { $entLen = -1L }
                if ($entLen -ge 0 -and $entLen -le $NestedZipMemLimit) {
                    $ms = New-Object IO.MemoryStream ([int]$entLen)
                    $es.CopyTo($ms)
                    $ms.Position = 0
                    $innerZa = New-Object IO.Compression.ZipArchive($ms, [IO.Compression.ZipArchiveMode]::Read, $false)
                } else {
                    $spillPath = Join-Path ([IO.Path]::GetTempPath()) ('perfrpt_nzip_' + [Guid]::NewGuid().ToString('N') + '.zip')
                    $fs = New-Object IO.FileStream($spillPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None, 65536)
                    $es.CopyTo($fs)
                    $fs.Position = 0
                    $innerZa = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Read, $true)
                }
                Inspect-ZipArchive $innerZa $subLbl ($depth + 1) $tasks
            } catch [IO.IOException] {
                Write-Warning ("入れ子 zip を読み取れないため省略します: {0} ({1})" -f $subLbl, $_.Exception.Message)
            } catch {
                # 壊れた入れ子 zip は展開時と同様に省略する
            } finally {
                if ($null -ne $innerZa) { $innerZa.Dispose() }
                if ($null -ne $ms) { $ms.Dispose() }
                if ($null -ne $fs) { $fs.Dispose() }
                if ($null -ne $es) { $es.Dispose() }
                if ($null -ne $spillPath) { Remove-Item -LiteralPath $spillPath -Force -ErrorAction SilentlyContinue }
            }
        } else {
            $tmpStage = Join-Path ([IO.Path]::GetTempPath()) ('perfrpt_scan_' + [Guid]::NewGuid().ToString('N'))
            $tmpOut = $null
            try {
                New-Item -ItemType Directory -Path $tmpStage | Out-Null
                $tarPath = Join-Path $tmpStage $na.Name
                $es = $na.Entry.Open()
                $fs = [IO.File]::Open($tarPath, [IO.FileMode]::Create)
                try { $es.CopyTo($fs) } finally { $fs.Dispose(); $es.Dispose() }
                if ($perfParents.ContainsKey($na.Dir) -and (Test-ZipSiblingPackTar $tarPath $na.Name $na.Dir $perfParents[$na.Dir].ToArray() $dirFiles)) {
                    continue
                }
                $tmpOut = Expand-PerfArchive $tarPath
                $diskFound = New-Object System.Collections.Generic.List[object]
                Find-PerfDirs $tmpOut $subLbl $true ($depth + 1) $diskFound
                foreach ($dfItem in $diskFound) {
                    $tk = Inspect-PerfDirOnDisk $dfItem.Dir $dfItem.Label
                    if ($null -ne $tk) { $tasks.Add($tk) }
                }
            } catch {
                # 展開できないアーカイブは省略する
            } finally {
                if ($null -ne $tmpOut) { Remove-Item -LiteralPath $tmpOut -Recurse -Force -ErrorAction SilentlyContinue; [void]$TempDirs.Remove($tmpOut) }
                Remove-Item -LiteralPath $tmpStage -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
    }
}

function Format-PeriodText($minDt, $maxDt, [bool]$withSec = $false) {
    if ($null -eq $minDt -or $null -eq $maxDt) { return '期間不明' }
    $fmtFull = $(if ($withSec) { 'yyyy/MM/dd HH:mm:ss' } else { 'yyyy/MM/dd HH:mm' })
    $fmtTime = $(if ($withSec) { 'HH:mm:ss' } else { 'HH:mm' })
    if ($minDt.Date -eq $maxDt.Date) {
        return ($minDt.ToString($fmtFull, $Inv) + ' ～ ' + $maxDt.ToString($fmtTime, $Inv))
    }
    return ($minDt.ToString($fmtFull, $Inv) + ' ～ ' + $maxDt.ToString($fmtFull, $Inv))
}

function Format-ZipChoiceName($info) {
    $prefix = $(if ($info.SubDir -ne '') { '[' + $info.SubDir + '] ' } else { '' })
    $hasF = ($info.Containers -contains 'front')
    $hasB = ($info.Containers -contains 'back')
    $compTxt = ''
    if ($hasF -and $hasB) { $compTxt = 'フロント・バック' }
    elseif ($hasF) { $compTxt = 'フロントコンテナ' }
    elseif ($hasB) { $compTxt = 'バックコンテナ' }
    elseif ($info.Containers.Count -gt 0) { $compTxt = (($info.Containers | ForEach-Object { $_ + 'コンテナ' }) -join '・') }

    $svcParts = New-Object System.Collections.Generic.List[string]
    foreach ($sv in $SvcOrder) {
        if ($info.SvcCounts.Contains($sv) -and $info.SvcCounts[$sv] -gt 0) {
            if ($info.TaskCount -eq 1) { $svcParts.Add($sv) }
            else { $svcParts.Add($sv + '(' + $info.SvcCounts[$sv] + ')') }
        }
    }
    if ($info.UnknownSvcCount -gt 0) {
        if ($info.TaskCount -eq 1 -and $svcParts.Count -eq 0) { $svcParts.Add('サービス不明') }
        else { $svcParts.Add('不明(' + $info.UnknownSvcCount + ')') }
    }

    $body = ''
    if ($compTxt -ne '' -and $svcParts.Count -gt 0) { $body = $compTxt + ' | ' + ($svcParts.ToArray() -join '・') }
    elseif ($compTxt -ne '') { $body = $compTxt }
    elseif ($svcParts.Count -gt 0) { $body = ($svcParts.ToArray() -join '・') }
    else { $body = 'コンテナ・サービス不明' }

    $cntTxt = ''
    if ($info.TaskCount -eq 1) {
        $startStr = $(if ($null -ne $info.MinDt) { ' / ' + $info.MinDt.ToString('yyyy/MM/dd HH:mm', $Inv) } else { '' })
        $cntTxt = '[1件' + $startStr + ']'
    } else {
        $cntTxt = '[計' + $info.TaskCount + '件]'
    }
    return ($prefix + $body + ' ' + $cntTxt + ' (' + $info.FileName + ')')
}

function Inspect-PerfZipFile([string]$zipPath, [string]$inputRoot, [bool]$useRecorded = $false) {
    $fi = Get-Item -LiteralPath $zipPath
    $rootNorm = $inputRoot.TrimEnd('\', '/') + '\'
    $relPath = $fi.Name
    if ($fi.FullName.StartsWith($rootNorm, [StringComparison]::OrdinalIgnoreCase)) {
        $relPath = $fi.FullName.Substring($rootNorm.Length)
    }
    $subDir = Split-Path -Parent $relPath
    if ($null -eq $subDir) { $subDir = '' }

    $rawTasks = New-Object System.Collections.Generic.List[object]
    $za = $null
    try {
        $za = [IO.Compression.ZipFile]::OpenRead($fi.FullName)
        Inspect-ZipArchive $za $fi.Name 1 $rawTasks
    } catch {
        return [pscustomobject]@{
            IsReportable = $false; Path = $fi.FullName; RelPath = $relPath; SubDir = $subDir; FileName = $fi.Name
            SizeBytes = $fi.Length; SizeText = (Format-ByteSize $fi.Length)
            SkipReason = ('zip を読み取れません: ' + $_.Exception.Message)
        }
    } finally {
        if ($null -ne $za) { $za.Dispose() }
    }

    if ($rawTasks.Count -eq 0) {
        return [pscustomobject]@{
            IsReportable = $false; Path = $fi.FullName; RelPath = $relPath; SubDir = $subDir; FileName = $fi.Name
            SizeBytes = $fi.Length; SizeText = (Format-ByteSize $fi.Length)
            SkipReason = 'レポート出力可能な perf データ（時系列 CSV）が含まれていません'
        }
    }

    $sortedRaw = @($rawTasks | Sort-Object -Property @{ Expression = { $_.IsCurrent } }, @{ Expression = { $_.Label } })
    $dedup = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($tk in $sortedRaw) {
        $dk = $(if ($tk.Who.PSObject.Properties['DedupKey']) { $tk.Who.DedupKey } else { $tk.Who.Key })
        if ($seen.ContainsKey($dk)) { continue }
        $seen[$dk] = $true
        $dedup.Add($tk)
    }

    $compSet = New-Object System.Collections.Generic.List[string]
    $svcCounts = [ordered]@{}
    $compSvcCounts = [ordered]@{}
    $unknownSvcCount = 0
    $minDt = $null; $maxDt = $null
    foreach ($tk in $dedup) {
        $c = $tk.Who.Comp
        if ($c -ne '' -and -not $compSet.Contains($c)) { $compSet.Add($c) }
        $s = $tk.Who.Svc
        if ($SvcOrder -contains $s) {
            if ($svcCounts.Contains($s)) { $svcCounts[$s] = $svcCounts[$s] + 1 } else { $svcCounts[$s] = 1 }
            $ck = $c + '|' + $s
            if ($compSvcCounts.Contains($ck)) { $compSvcCounts[$ck] = $compSvcCounts[$ck] + 1 } else { $compSvcCounts[$ck] = 1 }
        } else {
            $unknownSvcCount++
        }
        $d1 = $null; $d2 = $null
        if ($null -ne $tk.MinEp) { $d1 = Epoch-ToDisplayDateTime ([double]$tk.MinEp) $useRecorded ([double]$tk.RecOffset) }
        elseif ($null -ne $tk.Who.Start) { $d1 = $tk.Who.Start }
        if ($null -ne $tk.MaxEp) { $d2 = Epoch-ToDisplayDateTime ([double]$tk.MaxEp) $useRecorded ([double]$tk.RecOffset) }
        elseif ($tk.Who.PSObject.Properties['End'] -and $null -ne $tk.Who.End) { $d2 = $tk.Who.End }
        elseif ($null -ne $d1) { $d2 = $d1 }
        if ($null -ne $d1 -and ($null -eq $minDt -or $d1 -lt $minDt)) { $minDt = $d1 }
        if ($null -ne $d2 -and ($null -eq $maxDt -or $d2 -gt $maxDt)) { $maxDt = $d2 }
    }

    $compArr = @($compSet | Sort-Object -Property @{ Expression = { Comp-Rank $_ } }, @{ Expression = { $_ } })
    $compOrder = 3
    if ($compArr.Count -eq 1 -and $compArr[0] -eq 'front') { $compOrder = 0 }
    elseif ($compArr.Count -eq 1 -and $compArr[0] -eq 'back') { $compOrder = 1 }
    elseif (($compArr -contains 'front') -and ($compArr -contains 'back')) { $compOrder = 2 }

    $info = [pscustomobject]@{
        IsReportable = $true
        Path = $fi.FullName
        RelPath = $relPath
        SubDir = $subDir
        FileName = $fi.Name
        SizeBytes = $fi.Length
        SizeText = (Format-ByteSize $fi.Length)
        Containers = $compArr
        CompOrder = $compOrder
        SvcCounts = $svcCounts
        CompSvcCounts = $compSvcCounts
        UnknownSvcCount = $unknownSvcCount
        TaskCount = $dedup.Count
        MinDt = $minDt
        MaxDt = $maxDt
        PeriodText = (Format-PeriodText $minDt $maxDt $false)
        Tasks = $dedup.ToArray()
        DisplayName = ''
        SkipReason = ''
    }
    $info.DisplayName = Format-ZipChoiceName $info
    return $info
}

function Find-ReportableZips([string]$inputDir, [bool]$useRecorded = $false) {
    $reportable = New-Object System.Collections.Generic.List[object]
    $skipped = New-Object System.Collections.Generic.List[object]
    if (-not (Test-Path -LiteralPath $inputDir -PathType Container)) {
        return [pscustomobject]@{ Reportable = @(); Skipped = @() }
    }
    $zipFiles = @(Get-ChildItem -LiteralPath $inputDir -Recurse -File -Filter '*.zip' -ErrorAction SilentlyContinue | Sort-Object FullName)
    foreach ($zf in $zipFiles) {
        $res = Inspect-PerfZipFile $zf.FullName $inputDir $useRecorded
        if ($res.IsReportable) { $reportable.Add($res) } else { $skipped.Add($res) }
    }
    # 同じ表示名になる zip が複数ある場合は相対パスを添えて必ず一意にする
    $nameCnt = @{}
    foreach ($r in $reportable) {
        if ($nameCnt.ContainsKey($r.DisplayName)) { $nameCnt[$r.DisplayName]++ } else { $nameCnt[$r.DisplayName] = 1 }
    }
    foreach ($r in $reportable) {
        if ($nameCnt[$r.DisplayName] -gt 1) { $r.DisplayName = $r.DisplayName + ' [' + $r.RelPath + ']' }
    }
    # 並び順: 新しい計測日 (日単位) 降順 → フォルダ名降順 → フロント→バック → 相対パス昇順
    $sorted = @($reportable | Sort-Object -Property `
            @{ Expression = { if ($null -ne $_.MaxDt) { $_.MaxDt.Date } else { [DateTime]::MinValue } }; Descending = $true }, `
            @{ Expression = { $_.SubDir }; Descending = $true }, `
            @{ Expression = { $_.CompOrder }; Descending = $false }, `
            @{ Expression = { $_.RelPath }; Descending = $false })
    return [pscustomobject]@{ Reportable = $sorted; Skipped = $skipped.ToArray() }
}

function Get-SelectionAggregate($selectedZips, [bool]$useRecorded = $false) {
    $allRaw = New-Object System.Collections.Generic.List[object]
    foreach ($z in @($selectedZips)) {
        foreach ($tk in @($z.Tasks)) { $allRaw.Add($tk) }
    }
    $sortedRaw = @($allRaw | Sort-Object -Property @{ Expression = { $_.IsCurrent } }, @{ Expression = { $_.Label } })
    $dedup = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($tk in $sortedRaw) {
        $dk = $(if ($tk.Who.PSObject.Properties['DedupKey']) { $tk.Who.DedupKey } else { $tk.Who.Key })
        if ($seen.ContainsKey($dk)) { continue }
        $seen[$dk] = $true
        $dedup.Add($tk)
    }

    $compSet = New-Object System.Collections.Generic.List[string]
    $svcCounts = [ordered]@{}
    $svcByComp = @{}
    foreach ($sv in $SvcOrder) { $svcCounts[$sv] = 0; $svcByComp[$sv] = [ordered]@{} }
    $compSvcMap = [ordered]@{}
    $unknownSvcCount = 0
    $minDt = $null; $maxDt = $null

    foreach ($tk in $dedup) {
        $c = $tk.Who.Comp
        $cDisp = $(if ($c -eq 'front') { 'フロント' } elseif ($c -eq 'back') { 'バック' } elseif ($c -ne '') { $c } else { '不明' })
        if ($c -ne '' -and -not $compSet.Contains($c)) { $compSet.Add($c) }
        $s = $tk.Who.Svc
        if ($SvcOrder -contains $s) {
            $svcCounts[$s] = $svcCounts[$s] + 1
            if ($svcByComp[$s].Contains($cDisp)) { $svcByComp[$s][$cDisp] = $svcByComp[$s][$cDisp] + 1 } else { $svcByComp[$s][$cDisp] = 1 }
            if (-not $compSvcMap.Contains($c)) { $compSvcMap[$c] = [ordered]@{} }
            if ($compSvcMap[$c].Contains($s)) { $compSvcMap[$c][$s] = $compSvcMap[$c][$s] + 1 } else { $compSvcMap[$c][$s] = 1 }
        } else {
            $unknownSvcCount++
        }
        $d1 = $null; $d2 = $null
        if ($null -ne $tk.MinEp) { $d1 = Epoch-ToDisplayDateTime ([double]$tk.MinEp) $useRecorded ([double]$tk.RecOffset) }
        elseif ($null -ne $tk.Who.Start) { $d1 = $tk.Who.Start }
        if ($null -ne $tk.MaxEp) { $d2 = Epoch-ToDisplayDateTime ([double]$tk.MaxEp) $useRecorded ([double]$tk.RecOffset) }
        elseif ($tk.Who.PSObject.Properties['End'] -and $null -ne $tk.Who.End) { $d2 = $tk.Who.End }
        elseif ($null -ne $d1) { $d2 = $d1 }
        if ($null -ne $d1 -and ($null -eq $minDt -or $d1 -lt $minDt)) { $minDt = $d1 }
        if ($null -ne $d2 -and ($null -eq $maxDt -or $d2 -gt $maxDt)) { $maxDt = $d2 }
    }

    $availSvcs = @($SvcOrder | Where-Object { $svcCounts[$_] -gt 0 })
    $svcDetails = @{}
    foreach ($sv in $SvcOrder) {
        if ($svcCounts[$sv] -eq 0) {
            $svcDetails[$sv] = 'データなし'
        } else {
            $parts = New-Object System.Collections.Generic.List[string]
            foreach ($cKey in @('フロント', 'バック')) {
                if ($svcByComp[$sv].Contains($cKey)) { $parts.Add($cKey + ' ' + $svcByComp[$sv][$cKey] + '件') }
            }
            foreach ($cKey in $svcByComp[$sv].Keys) {
                if ($cKey -ne 'フロント' -and $cKey -ne 'バック') { $parts.Add($cKey + ' ' + $svcByComp[$sv][$cKey] + '件') }
            }
            $svcDetails[$sv] = ($parts.ToArray() -join ' / ')
        }
    }

    $compParts = New-Object System.Collections.Generic.List[string]
    foreach ($ck in ($compSvcMap.Keys | Sort-Object -Property @{ Expression = { Comp-Rank $_ } }, @{ Expression = { $_ } })) {
        $cLbl = $(if ($ck -eq 'front') { 'フロント' } elseif ($ck -eq 'back') { 'バック' } elseif ($ck -ne '') { $ck } else { 'コンテナ不明' })
        $sp = @(foreach ($sv in $SvcOrder) { if ($compSvcMap[$ck].Contains($sv)) { $sv + ': ' + $compSvcMap[$ck][$sv] + '件' } })
        if ($sp.Count -gt 0) { $compParts.Add($cLbl + ' [' + ($sp -join ' / ') + ']') }
    }
    if ($unknownSvcCount -gt 0) { $compParts.Add('サービス不明: ' + $unknownSvcCount + '件') }

    $periodText = $(if ($null -ne $minDt -and $null -ne $maxDt) {
            $minDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv) + ' ～ ' + $maxDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv)
        } else { '期間不明' })

    return [pscustomobject]@{
        TaskCount = $dedup.Count
        Containers = @($compSet | Sort-Object -Property @{ Expression = { Comp-Rank $_ } }, @{ Expression = { $_ } })
        AvailableServices = $availSvcs
        ServiceCounts = $svcCounts
        ServiceDetails = $svcDetails
        CompSvcSummary = ($compParts.ToArray() -join '  ')
        UnknownSvcCount = $unknownSvcCount
        MinDt = $minDt
        MaxDt = $maxDt
        PeriodText = $periodText
    }
}

function Test-InteractiveOptions(
    [string[]]$availSvcs,
    [string[]]$checkedSvcs,
    [int]$latestPerService,
    [bool]$increaseMaxRows,
    [string]$maxRowsText,
    [int]$defaultMaxRows,
    [bool]$createItemGuide,
    [bool]$includeRecommendedMetrics,
    [bool]$specifyTimeRange,
    [string]$fromText,
    [string]$toText,
    $dataMinDt = $null,
    $dataMaxDt = $null,
    [string]$chartTimeUnit = 'auto',
    [string]$noTxSeparatePool = 'auto'
) {
    $fail = {
        param([string]$msg, [string]$field)
        return [pscustomobject]@{ Valid = $false; Error = $msg; FocusField = $field; OutOfRangeWarning = ''; Options = $null }
    }

    # 1. Service selection
    $normChecked = @($checkedSvcs | Where-Object { $availSvcs -contains $_ })
    if ($availSvcs.Count -gt 0 -and $normChecked.Count -eq 0) {
        return (& $fail '対象 ECS サービスを 1 つ以上選択してください。' 'Service')
    }
    $effService = @()
    if ($availSvcs.Count -gt 0 -and $normChecked.Count -lt $availSvcs.Count) {
        $effService = @($SvcOrder | Where-Object { $normChecked -contains $_ })
    }

    # 2. LatestPerService
    if ($latestPerService -lt 0 -or $latestPerService -gt 100000) {
        return (& $fail '-LatestPerService は 0 ～ 100,000 の整数で指定してください。' 'LatestPerService')
    }

    # 3. MaxRows (default 200,000; if increased, must be 200,001 .. 1,048,570)
    $effMaxRows = $defaultMaxRows
    if ($increaseMaxRows) {
        $normNum = (Normalize-UserText $maxRowsText).Replace(',', '').Replace(' ', '')
        $parsedLong = [long]0
        if ($normNum -eq '' -or $normNum -notmatch '^[0-9]+$' -or -not [long]::TryParse($normNum, [ref]$parsedLong) -or $parsedLong -le $DefaultMaxRows -or $parsedLong -gt $ExcelMaxDataRows) {
            return (& $fail ("1 シートの最大行数を増やす場合は、{0:N0} ～ {1:N0} の整数を入力してください（Excel の 1 シート上限: 1,048,576 行、見出し 6 行除く）。" -f ($DefaultMaxRows + 1), $ExcelMaxDataRows) 'MaxRows')
        }
        $effMaxRows = [int]$parsedLong
    }

    # 4. From / To
    $effFrom = ''; $effTo = ''; $outWarn = ''
    if ($specifyTimeRange) {
        $effFrom = Normalize-UserText $fromText
        $effTo = Normalize-UserText $toText
        if ($effFrom -eq '' -and $effTo -eq '') {
            return (& $fail '時刻範囲を指定する場合は、開始時刻 (-From) または終了時刻 (-To) の少なくとも一方を入力してください。' 'From')
        }
        $fromDt = [DateTime]::MinValue; $toDt = [DateTime]::MaxValue
        if ($effFrom -ne '') {
            if (-not [DateTime]::TryParse($effFrom, $Inv, [Globalization.DateTimeStyles]::None, [ref]$fromDt)) {
                return (& $fail ("開始時刻 (-From) の形式が正しくありません: {0}`n例: 2026-10-24 23:12 または 2026-10-24 23:12:00" -f $effFrom) 'From')
            }
        }
        if ($effTo -ne '') {
            if (-not [DateTime]::TryParse($effTo, $Inv, [Globalization.DateTimeStyles]::None, [ref]$toDt)) {
                return (& $fail ("終了時刻 (-To) の形式が正しくありません: {0}`n例: 2026-10-24 23:14 または 2026-10-24 23:14:00" -f $effTo) 'To')
            }
        }
        if ($effFrom -ne '' -and $effTo -ne '' -and $fromDt -gt $toDt) {
            return (& $fail '開始時刻 (-From) は終了時刻 (-To) 以前の時刻を指定してください。' 'From')
        }
        if ($null -ne $dataMinDt -and $null -ne $dataMaxDt) {
            if (($effFrom -ne '' -and $fromDt -gt $dataMaxDt) -or ($effTo -ne '' -and $toDt -lt $dataMinDt)) {
                $outWarn = ("指定した時刻範囲 ({0} ～ {1}) は、選択中データの計測期間 ({2} ～ {3}) の範囲外です。該当データが無いためレポートが出力されない可能性があります。" -f `
                        $(if ($effFrom -ne '') { $effFrom } else { '指定なし' }), $(if ($effTo -ne '') { $effTo } else { '指定なし' }), `
                        $dataMinDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv), $dataMaxDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv))
            }
        }
    }

    # 5. ChartTimeUnit
    $effChartUnit = Normalize-ChartTimeUnit $chartTimeUnit
    if ($effChartUnit -eq '') {
        return (& $fail ("グラフ横軸の時間単位 (-ChartTimeUnit) は {0} のいずれかを指定してください: {1}" -f ($ChartTimeUnitOrder -join ' / '), $chartTimeUnit) 'ChartTimeUnit')
    }
    if ($noTxSeparatePool -notin @('auto', 'true', 'false')) {
        return (& $fail 'XA 接続プールは「CSV の設定を使用」「true」「false」から選択してください。' 'NoTxSeparatePool')
    }

    return [pscustomobject]@{
        Valid = $true
        Error = ''
        FocusField = ''
        OutOfRangeWarning = $outWarn
        Options = [pscustomobject]@{
            Service = $effService
            LatestPerService = $latestPerService
            MaxRows = $effMaxRows
            NoItemGuide = (-not $createItemGuide)
            NoRecommendedMetrics = (-not $includeRecommendedMetrics)
            From = $effFrom
            To = $effTo
            ChartTimeUnit = $effChartUnit
            NoTxSeparatePool = $noTxSeparatePool.ToLowerInvariant()
        }
    }
}

$script:WinFormsReady = $false
$script:UiFontBase = $null
$script:UiFontBold = $null
$script:UiFontTitle = $null
$script:UiFontModeTitle = $null
$script:UiFontSmall = $null
function Initialize-WinForms() {
    if (-not $script:WinFormsReady) {
        Add-Type -AssemblyName System.Windows.Forms
        Add-Type -AssemblyName System.Drawing
        [System.Windows.Forms.Application]::EnableVisualStyles()
        $script:UiFontBase = New-Object System.Drawing.Font('Meiryo UI', 9.0)
        $script:UiFontBold = New-Object System.Drawing.Font('Meiryo UI', 9.0, [System.Drawing.FontStyle]::Bold)
        $script:UiFontTitle = New-Object System.Drawing.Font('Meiryo UI', 10.5, [System.Drawing.FontStyle]::Bold)
        $script:UiFontModeTitle = New-Object System.Drawing.Font('Meiryo UI', 11.0, [System.Drawing.FontStyle]::Bold)
        $script:UiFontSmall = New-Object System.Drawing.Font('Meiryo UI', 8.5)
        $script:WinFormsReady = $true
    }
}
function Register-FormCenterOnShown($form) {
    $form.Add_Shown({
        $wa = [System.Windows.Forms.Screen]::FromControl($this).WorkingArea
        if ($this.Width -gt ($wa.Width - 40)) { $this.Width = $wa.Width - 40 }
        if ($this.Height -gt ($wa.Height - 40)) { $this.Height = $wa.Height - 40 }
        $this.Location = New-Object System.Drawing.Point(([int]($wa.Left + ($wa.Width - $this.Width) / 2)), ([int]($wa.Top + ($wa.Height - $this.Height) / 2)))
        $this.TopMost = $false
        $this.Activate()
    })
}

function New-ZipSelectForm($reportable, $skipped, [string]$inputDir, [string[]]$preSelectedPaths = @(), [bool]$useRecorded = $false) {
    Initialize-WinForms
    $fontBase = $script:UiFontBase
    $fontTitle = $script:UiFontTitle
    $fontSmall = $script:UiFontSmall
    $colorSub = [System.Drawing.Color]::FromArgb(70, 70, 70)
    $colorHeaderBg = [System.Drawing.Color]::FromArgb(242, 244, 248)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = '性能試験メトリクス レポート - 対象 zip の選択 (1/2)'
    $form.Size = New-Object System.Drawing.Size(1020, 560)
    $form.MinimumSize = New-Object System.Drawing.Size(780, 420)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Font = $fontBase
    $form.TopMost = $true
    Register-FormCenterOnShown $form

    # Header
    $pnlTop = New-Object System.Windows.Forms.Panel
    $pnlTop.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlTop.AutoSize = $true
    $pnlTop.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlTop.BackColor = $colorHeaderBg
    $pnlTop.Padding = New-Object System.Windows.Forms.Padding(14, 10, 14, 10)
    $tlpTop = New-Object System.Windows.Forms.TableLayoutPanel
    $tlpTop.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlpTop.ColumnCount = 1
    $tlpTop.AutoSize = $true
    $tlpTop.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = 'レポートを作成する zip ファイルを選択してください（複数選択可）'
    $lblTitle.Font = $fontTitle
    $lblTitle.AutoSize = $true
    $lblTitle.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 4)
    $skipNote = $(if (@($skipped).Count -gt 0) { ' / 対象外除外: ' + @($skipped).Count + ' 件' } else { '' })
    $lblInfo = New-Object System.Windows.Forms.Label
    $lblInfo.Text = ("読込元フォルダ: {0}    （出力可能な zip: {1} 件{2}）" -f $inputDir, @($reportable).Count, $skipNote)
    $lblInfo.Font = $fontSmall
    $lblInfo.ForeColor = $colorSub
    $lblInfo.AutoSize = $true
    [void]$tlpTop.Controls.Add($lblTitle)
    [void]$tlpTop.Controls.Add($lblInfo)
    [void]$pnlTop.Controls.Add($tlpTop)

    # Bottom Buttons (docked Left/Right FlowLayoutPanels avoid off-screen anchoring across DPI/resizes)
    $pnlBtns = New-Object System.Windows.Forms.Panel
    $pnlBtns.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlBtns.Height = 52
    $pnlBtns.Padding = New-Object System.Windows.Forms.Padding(14, 10, 14, 10)

    $flBtnsLeft = New-Object System.Windows.Forms.FlowLayoutPanel
    $flBtnsLeft.Dock = [System.Windows.Forms.DockStyle]::Left
    $flBtnsLeft.AutoSize = $true
    $flBtnsLeft.WrapContents = $false

    $flBtnsRight = New-Object System.Windows.Forms.FlowLayoutPanel
    $flBtnsRight.Dock = [System.Windows.Forms.DockStyle]::Right
    $flBtnsRight.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $flBtnsRight.AutoSize = $true
    $flBtnsRight.WrapContents = $false

    $btnAll = New-Object System.Windows.Forms.Button
    $btnAll.Text = 'すべて選択'
    $btnAll.Size = New-Object System.Drawing.Size(96, 30)
    $btnAll.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)

    $btnNone = New-Object System.Windows.Forms.Button
    $btnNone.Text = 'すべて解除'
    $btnNone.Size = New-Object System.Drawing.Size(96, 30)
    $btnNone.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 0)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Size = New-Object System.Drawing.Size(100, 30)
    $btnCancel.Margin = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

    $btnNext = New-Object System.Windows.Forms.Button
    $btnNext.Text = '次へ (出力条件の設定) >'
    $btnNext.Size = New-Object System.Drawing.Size(185, 30)
    $btnNext.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 0)
    $btnNext.Enabled = $false

    [void]$flBtnsLeft.Controls.AddRange(@($btnAll, $btnNone))
    [void]$flBtnsRight.Controls.AddRange(@($btnCancel, $btnNext))
    [void]$pnlBtns.Controls.AddRange(@($flBtnsLeft, $flBtnsRight))

    # Selection Summary
    $pnlSum = New-Object System.Windows.Forms.Panel
    $pnlSum.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlSum.Height = 52
    $pnlSum.Padding = New-Object System.Windows.Forms.Padding(14, 6, 14, 4)
    $lblSummary = New-Object System.Windows.Forms.Label
    $lblSummary.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblSummary.Font = $fontSmall
    $lblSummary.ForeColor = $colorSub
    $lblSummary.Text = '対象 zip が未選択です。チェックボックスを 1 つ以上選択してください。'
    [void]$pnlSum.Controls.Add($lblSummary)

    # Center ListView
    $pnlCenter = New-Object System.Windows.Forms.Panel
    $pnlCenter.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlCenter.Padding = New-Object System.Windows.Forms.Padding(14, 10, 14, 4)

    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lv.View = [System.Windows.Forms.View]::Details
    $lv.CheckBoxes = $true
    $lv.FullRowSelect = $true
    $lv.GridLines = $true
    $lv.HideSelection = $false
    [void]$lv.Columns.Add('選択名', 540)
    [void]$lv.Columns.Add('計測期間', 210)
    [void]$lv.Columns.Add('ファイル (input 配下)', 160)
    $colSize = $lv.Columns.Add('サイズ', 70)
    $colSize.TextAlign = [System.Windows.Forms.HorizontalAlignment]::Right

    foreach ($z in @($reportable)) {
        $lvi = New-Object System.Windows.Forms.ListViewItem($z.DisplayName)
        [void]$lvi.SubItems.Add($z.PeriodText)
        [void]$lvi.SubItems.Add($z.RelPath)
        [void]$lvi.SubItems.Add($z.SizeText)
        $lvi.Tag = $z
        if ($preSelectedPaths.Count -gt 0) {
            if ($preSelectedPaths -contains $z.Path) { $lvi.Checked = $true }
        } elseif (@($reportable).Count -eq 1) {
            $lvi.Checked = $true
        }
        [void]$lv.Items.Add($lvi)
    }
    [void]$pnlCenter.Controls.Add($lv)

    # Dock order matters: Fill first, then Bottom/Top
    [void]$form.Controls.Add($pnlCenter)
    [void]$form.Controls.Add($pnlSum)
    [void]$form.Controls.Add($pnlBtns)
    [void]$form.Controls.Add($pnlTop)
    $form.AcceptButton = $btnNext
    $form.CancelButton = $btnCancel

    $getSelected = {
        param($c)
        $sel = New-Object System.Collections.Generic.List[object]
        foreach ($it in $c.ListView.Items) {
            if ($it.Checked) { $sel.Add($it.Tag) }
        }
        return $sel.ToArray()
    }
    $updateSummary = {
        param($c)
        $sel = @(& $c.GetSelected $c)
        $c.BtnNext.Enabled = ($sel.Count -gt 0)
        if ($sel.Count -eq 0) {
            $c.LblSummary.Text = '対象 zip が未選択です。チェックボックスを 1 つ以上選択してください。'
            return
        }
        $agg = Get-SelectionAggregate $sel $c.UseRecorded
        $c.LblSummary.Text = ("選択中: {0} ファイル / 合計 {1} タスク（{2}）`n計測期間: {3}" -f $sel.Count, $agg.TaskCount, $agg.CompSvcSummary, $agg.PeriodText)
    }

    $ctx = @{
        Form = $form; ListView = $lv; LblSummary = $lblSummary
        BtnAll = $btnAll; BtnNone = $btnNone; BtnNext = $btnNext; BtnCancel = $btnCancel
        UseRecorded = $useRecorded; GetSelected = $getSelected; UpdateSummary = $updateSummary
        Initializing = $false
    }
    $form.Tag = $ctx

    $lv.Add_ItemChecked({
        $c = $this.FindForm().Tag
        if ($null -ne $c -and -not $c.Initializing) { & $c.UpdateSummary $c }
    })
    $btnAll.Add_Click({
        $c = $this.FindForm().Tag
        $c.Initializing = $true
        foreach ($it in $c.ListView.Items) { $it.Checked = $true }
        $c.Initializing = $false
        & $c.UpdateSummary $c
    })
    $btnNone.Add_Click({
        $c = $this.FindForm().Tag
        $c.Initializing = $true
        foreach ($it in $c.ListView.Items) { $it.Checked = $false }
        $c.Initializing = $false
        & $c.UpdateSummary $c
    })
    $btnNext.Add_Click({
        $c = $this.FindForm().Tag
        $sel = @(& $c.GetSelected $c)
        if ($sel.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($c.Form, 'レポートを作成する zip を 1 つ以上選択してください。', '選択エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            return
        }
        $c.Form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $c.Form.Close()
    })

    & $updateSummary $ctx
    return $ctx
}

function Show-ZipSelectDialog($reportable, $skipped, [string]$inputDir, [string[]]$preSelectedPaths = @(), [bool]$useRecorded = $false) {
    $ctx = New-ZipSelectForm $reportable $skipped $inputDir $preSelectedPaths $useRecorded
    try {
        $dr = $ctx.Form.ShowDialog()
        if ($dr -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
        return @(& $ctx.GetSelected $ctx)
    } finally { $ctx.Form.Dispose() }
}

function New-ReportOptionsForm($selectedZips, $agg, [hashtable]$state, [string]$outputDir, [bool]$useRecorded = $false) {
    Initialize-WinForms
    $fontBase = $script:UiFontBase
    $fontBold = $script:UiFontBold
    $fontTitle = $script:UiFontTitle
    $fontSmall = $script:UiFontSmall
    $colorSub = [System.Drawing.Color]::FromArgb(75, 75, 75)
    $colorHeaderBg = [System.Drawing.Color]::FromArgb(242, 244, 248)

    $form = New-Object System.Windows.Forms.Form
    $form.Text = '性能試験メトリクス レポート - 出力条件の設定 (2/2)'
    $form.Size = New-Object System.Drawing.Size(800, 820)
    $form.MinimumSize = New-Object System.Drawing.Size(680, 560)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Font = $fontBase
    $form.TopMost = $true
    Register-FormCenterOnShown $form

    # Header summary
    $pnlTop = New-Object System.Windows.Forms.Panel
    $pnlTop.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlTop.AutoSize = $true
    $pnlTop.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlTop.BackColor = $colorHeaderBg
    $pnlTop.Padding = New-Object System.Windows.Forms.Padding(14, 10, 14, 10)
    $tlpTop = New-Object System.Windows.Forms.TableLayoutPanel
    $tlpTop.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlpTop.ColumnCount = 1
    $tlpTop.AutoSize = $true
    $tlpTop.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = '選択した zip に対するレポート出力条件を設定してください'
    $lblTitle.Font = $fontTitle
    $lblTitle.AutoSize = $true
    $lblTitle.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 4)
    $zipNames = (@($selectedZips | ForEach-Object { $_.RelPath }) -join ', ')
    if ($zipNames.Length -gt 110) { $zipNames = $zipNames.Substring(0, 107) + '...' }
    $lblSelZips = New-Object System.Windows.Forms.Label
    $lblSelZips.Text = ("対象 zip ({0} 件・合計 {1} タスク): {2}" -f @($selectedZips).Count, $agg.TaskCount, $zipNames)
    $lblSelZips.Font = $fontSmall
    $lblSelZips.ForeColor = $colorSub
    $lblSelZips.AutoSize = $true
    $lblOutInfo = New-Object System.Windows.Forms.Label
    $lblOutInfo.Text = ("出力先フォルダ: {0}" -f $outputDir)
    $lblOutInfo.Font = $fontSmall
    $lblOutInfo.ForeColor = $colorSub
    $lblOutInfo.AutoSize = $true
    [void]$tlpTop.Controls.Add($lblTitle)
    [void]$tlpTop.Controls.Add($lblSelZips)
    [void]$tlpTop.Controls.Add($lblOutInfo)
    [void]$pnlTop.Controls.Add($tlpTop)

    # Footer buttons (docked Left/Right FlowLayoutPanels avoid off-screen anchoring across DPI/resizes)
    $pnlBtns = New-Object System.Windows.Forms.Panel
    $pnlBtns.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlBtns.Height = 52
    $pnlBtns.Padding = New-Object System.Windows.Forms.Padding(14, 10, 14, 10)

    $flBtnsLeft = New-Object System.Windows.Forms.FlowLayoutPanel
    $flBtnsLeft.Dock = [System.Windows.Forms.DockStyle]::Left
    $flBtnsLeft.AutoSize = $true
    $flBtnsLeft.WrapContents = $false

    $flBtnsRight = New-Object System.Windows.Forms.FlowLayoutPanel
    $flBtnsRight.Dock = [System.Windows.Forms.DockStyle]::Right
    $flBtnsRight.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $flBtnsRight.AutoSize = $true
    $flBtnsRight.WrapContents = $false

    $btnBack = New-Object System.Windows.Forms.Button
    $btnBack.Text = '< 戻る (zip 選択)'
    $btnBack.Size = New-Object System.Drawing.Size(145, 32)
    $btnBack.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 0)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Size = New-Object System.Drawing.Size(100, 32)
    $btnCancel.Margin = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = 'レポート作成開始'
    $btnRun.Font = $fontBold
    $btnRun.Size = New-Object System.Drawing.Size(155, 32)
    $btnRun.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 0)

    [void]$flBtnsLeft.Controls.Add($btnBack)
    [void]$flBtnsRight.Controls.AddRange(@($btnCancel, $btnRun))
    [void]$pnlBtns.Controls.AddRange(@($flBtnsLeft, $flBtnsRight))

    # Scrollable options stack
    $pnlScroll = New-Object System.Windows.Forms.Panel
    $pnlScroll.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlScroll.AutoScroll = $true
    $pnlScroll.Padding = New-Object System.Windows.Forms.Padding(14, 8, 14, 8)

    $stack = New-Object System.Windows.Forms.TableLayoutPanel
    $stack.Dock = [System.Windows.Forms.DockStyle]::Top
    $stack.ColumnCount = 1
    $stack.AutoSize = $true
    $stack.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    [void]$stack.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))

    function New-OptGroup([string]$title) {
        $gb = New-Object System.Windows.Forms.GroupBox
        $gb.Text = $title
        $gb.Dock = [System.Windows.Forms.DockStyle]::Fill
        $gb.AutoSize = $true
        $gb.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
        $gb.Padding = New-Object System.Windows.Forms.Padding(10, 6, 10, 8)
        $gb.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
        $inner = New-Object System.Windows.Forms.TableLayoutPanel
        $inner.Dock = [System.Windows.Forms.DockStyle]::Fill
        $inner.ColumnCount = 1
        $inner.AutoSize = $true
        $inner.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
        [void]$inner.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
        [void]$gb.Controls.Add($inner)
        return [pscustomobject]@{ Box = $gb; Inner = $inner }
    }
    function New-FlowRow() {
        $fl = New-Object System.Windows.Forms.FlowLayoutPanel
        $fl.AutoSize = $true
        $fl.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
        $fl.WrapContents = $true
        $fl.Margin = New-Object System.Windows.Forms.Padding(0, 2, 0, 2)
        return $fl
    }

    # --- 1. -Service ---
    $g1 = New-OptGroup '1. 対象 ECS サービスの選択 (-Service、複数選択可)'
    $l1 = New-Object System.Windows.Forms.Label
    $l1.Text = 'レポートを作成する ECS サービスを選択してください（選択した zip に存在するサービスのみ選択可能）。'
    $l1.AutoSize = $true
    [void]$g1.Inner.Controls.Add($l1)

    $svcGrid = New-Object System.Windows.Forms.TableLayoutPanel
    $svcGrid.ColumnCount = 2
    $svcGrid.AutoSize = $true
    $svcGrid.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $svcGrid.Margin = New-Object System.Windows.Forms.Padding(4, 4, 0, 4)
    [void]$svcGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 320)))
    [void]$svcGrid.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, 320)))
    $svcChecks = [ordered]@{}
    $preSvcs = @($state.SelectedServices)
    $hasPreInAvail = (@($preSvcs | Where-Object { $agg.AvailableServices -contains $_ }).Count -gt 0)
    foreach ($sv in $SvcOrder) {
        $cb = New-Object System.Windows.Forms.CheckBox
        $cb.AutoSize = $true
        $cb.Margin = New-Object System.Windows.Forms.Padding(4, 3, 12, 3)
        $isAvail = ($agg.AvailableServices -contains $sv)
        $cb.Text = ($sv + ' （' + $agg.ServiceDetails[$sv] + '）')
        $cb.Enabled = $isAvail
        if ($isAvail) {
            $cb.Checked = $(if ($hasPreInAvail) { $preSvcs -contains $sv } else { $true })
        } else {
            $cb.Checked = $false
        }
        $svcChecks[$sv] = $cb
        [void]$svcGrid.Controls.Add($cb)
    }
    [void]$g1.Inner.Controls.Add($svcGrid)

    $fl1Btn = New-FlowRow
    $btnSvcAll = New-Object System.Windows.Forms.Button
    $btnSvcAll.Text = 'すべて選択'
    $btnSvcAll.Size = New-Object System.Drawing.Size(92, 26)
    $btnSvcAll.Enabled = ($agg.AvailableServices.Count -gt 0)
    $btnSvcNone = New-Object System.Windows.Forms.Button
    $btnSvcNone.Text = 'すべて解除'
    $btnSvcNone.Size = New-Object System.Drawing.Size(92, 26)
    $btnSvcNone.Enabled = ($agg.AvailableServices.Count -gt 0)
    [void]$fl1Btn.Controls.AddRange(@($btnSvcAll, $btnSvcNone))
    [void]$g1.Inner.Controls.Add($fl1Btn)
    if ($agg.UnknownSvcCount -gt 0) {
        $lUnk = New-Object System.Windows.Forms.Label
        $lUnk.Text = ("※ サービス名が特定できないタスクが {0} 件あります（利用可能な全サービスを選択した状態で同時に出力されます）。" -f $agg.UnknownSvcCount)
        $lUnk.Font = $fontSmall
        $lUnk.ForeColor = $colorSub
        $lUnk.AutoSize = $true
        [void]$g1.Inner.Controls.Add($lUnk)
    }
    [void]$stack.Controls.Add($g1.Box)

    # --- 2. -LatestPerService ---
    $g2 = New-OptGroup '2. サービスごとの最新取得件数 (-LatestPerService)'
    $l2 = New-Object System.Windows.Forms.Label
    $l2.Text = 'コンテナ・サービスごとに、最終日時 (cpu_sched.csv 最終行) の新しいものから何件のレポートを作成しますか？'
    $l2.AutoSize = $true
    [void]$g2.Inner.Controls.Add($l2)
    $fl2 = New-FlowRow
    $lblLat = New-Object System.Windows.Forms.Label
    $lblLat.Text = '最新件数:'
    $lblLat.AutoSize = $true
    $lblLat.Margin = New-Object System.Windows.Forms.Padding(4, 6, 4, 2)
    $numLatest = New-Object System.Windows.Forms.NumericUpDown
    $numLatest.Minimum = 0
    $numLatest.Maximum = 100000
    $numLatest.Width = 96
    $initLat = $(if ($state.ContainsKey('LatestPerService')) { [int]$state.LatestPerService } else { $DefaultInteractiveLatestPerService })
    if ($initLat -lt 0) { $initLat = 0 }; if ($initLat -gt 100000) { $initLat = 100000 }
    $numLatest.Value = $initLat
    $lblLatHint = New-Object System.Windows.Forms.Label
    $lblLatHint.Text = '件  （既定: 6 件 / 0 = すべて作成 / 1 以上 = 各サービスの最新 N 件のみ作成）'
    $lblLatHint.Font = $fontSmall
    $lblLatHint.ForeColor = $colorSub
    $lblLatHint.AutoSize = $true
    $lblLatHint.Margin = New-Object System.Windows.Forms.Padding(4, 6, 0, 2)
    [void]$fl2.Controls.AddRange(@($lblLat, $numLatest, $lblLatHint))
    [void]$g2.Inner.Controls.Add($fl2)
    $l2Note = New-Object System.Windows.Forms.Label
    $l2Note.Text = '※ サービスごとのタスク数が 6 のため、初期選択を 6 件としています（全件作成する場合は 0 を入力してください）。'
    $l2Note.Font = $fontSmall
    $l2Note.ForeColor = $colorSub
    $l2Note.AutoSize = $true
    $l2Note.Margin = New-Object System.Windows.Forms.Padding(4, 2, 0, 0)
    [void]$g2.Inner.Controls.Add($l2Note)
    if ($agg.CompSvcSummary -ne '') {
        $l2b = New-Object System.Windows.Forms.Label
        $l2b.Text = ('選択中の内訳: ' + $agg.CompSvcSummary)
        $l2b.Font = $fontSmall
        $l2b.ForeColor = $colorSub
        $l2b.AutoSize = $true
        $l2b.Margin = New-Object System.Windows.Forms.Padding(4, 2, 0, 0)
        [void]$g2.Inner.Controls.Add($l2b)
    }
    [void]$stack.Controls.Add($g2.Box)

    # --- 3. -MaxRows ---
    $g3 = New-OptGroup '3. 1 シートの最大行数 (-MaxRows)'
    $l3 = New-Object System.Windows.Forms.Label
    $l3.Text = ("1 シートの最大行数は既定 {0:N0} 行です。最大行数を増やしますか？" -f $DefaultMaxRows)
    $l3.AutoSize = $true
    [void]$g3.Inner.Controls.Add($l3)
    $fl3a = New-FlowRow
    $rbMaxDef = New-Object System.Windows.Forms.RadioButton
    $rbMaxDef.Text = ("既定のままにする ({0:N0} 行)" -f $DefaultMaxRows)
    $rbMaxDef.AutoSize = $true
    $rbMaxDef.Margin = New-Object System.Windows.Forms.Padding(4, 3, 16, 3)
    $rbMaxInc = New-Object System.Windows.Forms.RadioButton
    $rbMaxInc.Text = '最大行数を増やす'
    $rbMaxInc.AutoSize = $true
    $rbMaxInc.Margin = New-Object System.Windows.Forms.Padding(4, 3, 8, 3)
    [void]$fl3a.Controls.AddRange(@($rbMaxDef, $rbMaxInc))
    [void]$g3.Inner.Controls.Add($fl3a)

    $fl3b = New-FlowRow
    $lblMaxIn = New-Object System.Windows.Forms.Label
    $lblMaxIn.Text = '増やす場合の最大行数:'
    $lblMaxIn.AutoSize = $true
    $lblMaxIn.Margin = New-Object System.Windows.Forms.Padding(20, 6, 4, 2)
    $txtMaxRows = New-Object System.Windows.Forms.TextBox
    $txtMaxRows.Width = 120
    $txtMaxRows.Text = [string]$state.MaxRowsText
    $lblMaxHint = New-Object System.Windows.Forms.Label
    $lblMaxHint.Text = ("行  （{0:N0} ～ {1:N0} の整数を入力。例: 500000）" -f ($DefaultMaxRows + 1), $ExcelMaxDataRows)
    $lblMaxHint.Font = $fontSmall
    $lblMaxHint.ForeColor = $colorSub
    $lblMaxHint.AutoSize = $true
    $lblMaxHint.Margin = New-Object System.Windows.Forms.Padding(4, 6, 0, 2)
    [void]$fl3b.Controls.AddRange(@($lblMaxIn, $txtMaxRows, $lblMaxHint))
    [void]$g3.Inner.Controls.Add($fl3b)
    if ([bool]$state.IncreaseMaxRows) { $rbMaxInc.Checked = $true } else { $rbMaxDef.Checked = $true }
    $txtMaxRows.Enabled = $rbMaxInc.Checked
    [void]$stack.Controls.Add($g3.Box)

    # --- 4. -NoItemGuide ---
    $g4 = New-OptGroup '4. 項目説明書 (-NoItemGuide)'
    $l4 = New-Object System.Windows.Forms.Label
    $l4.Text = 'レポートと一緒に項目説明書 (perf_item_guide_*.xlsx) を作成しますか？'
    $l4.AutoSize = $true
    [void]$g4.Inner.Controls.Add($l4)
    $fl4 = New-FlowRow
    $rbGuideNo = New-Object System.Windows.Forms.RadioButton
    $rbGuideNo.Text = '作成しない（既定・-NoItemGuide）'
    $rbGuideNo.AutoSize = $true
    $rbGuideNo.Margin = New-Object System.Windows.Forms.Padding(4, 3, 20, 3)
    $rbGuideYes = New-Object System.Windows.Forms.RadioButton
    $rbGuideYes.Text = '作成する'
    $rbGuideYes.AutoSize = $true
    $rbGuideYes.Margin = New-Object System.Windows.Forms.Padding(4, 3, 8, 3)
    $initGuide = $(if ($state.ContainsKey('CreateItemGuide')) { [bool]$state.CreateItemGuide } else { $false })
    if ($initGuide) { $rbGuideYes.Checked = $true } else { $rbGuideNo.Checked = $true }
    [void]$fl4.Controls.AddRange(@($rbGuideNo, $rbGuideYes))
    [void]$g4.Inner.Controls.Add($fl4)
    [void]$stack.Controls.Add($g4.Box)

    # --- 5. -NoRecommendedMetrics ---
    $g5 = New-OptGroup '5. サマリーの「追加を推奨するメトリクス」欄 (-NoRecommendedMetrics)'
    $l5 = New-Object System.Windows.Forms.Label
    $l5.Text = 'サマリーに「追加を推奨するメトリクス」の欄を出力しますか？'
    $l5.AutoSize = $true
    [void]$g5.Inner.Controls.Add($l5)
    $fl5 = New-FlowRow
    $rbRecNo = New-Object System.Windows.Forms.RadioButton
    $rbRecNo.Text = '出力しない（既定・-NoRecommendedMetrics）'
    $rbRecNo.AutoSize = $true
    $rbRecNo.Margin = New-Object System.Windows.Forms.Padding(4, 3, 20, 3)
    $rbRecYes = New-Object System.Windows.Forms.RadioButton
    $rbRecYes.Text = '出力する'
    $rbRecYes.AutoSize = $true
    $rbRecYes.Margin = New-Object System.Windows.Forms.Padding(4, 3, 8, 3)
    $initRec = $(if ($state.ContainsKey('IncludeRecommendedMetrics')) { [bool]$state.IncludeRecommendedMetrics } else { $false })
    if ($initRec) { $rbRecYes.Checked = $true } else { $rbRecNo.Checked = $true }
    [void]$fl5.Controls.AddRange(@($rbRecNo, $rbRecYes))
    [void]$g5.Inner.Controls.Add($fl5)
    [void]$stack.Controls.Add($g5.Box)

    # --- 6. -From / -To ---
    $g6 = New-OptGroup '6. 時刻範囲の指定 (-From / -To)'
    $tzLbl = $(if ($useRecorded) { 'コンテナ記録時刻' } else { 'PC タイムゾーン' })
    $l6 = New-Object System.Windows.Forms.Label
    $l6.Text = '時刻範囲を指定してデータを絞り込みますか？（JMeter の実行時間帯のみ出力したい場合など）'
    $l6.AutoSize = $true
    [void]$g6.Inner.Controls.Add($l6)
    $l6p = New-Object System.Windows.Forms.Label
    $l6p.Text = ("選択中データの計測期間 ({0}): {1}" -f $tzLbl, $agg.PeriodText)
    $l6p.Font = $fontSmall
    $l6p.ForeColor = $colorSub
    $l6p.AutoSize = $true
    $l6p.Margin = New-Object System.Windows.Forms.Padding(4, 2, 0, 2)
    [void]$g6.Inner.Controls.Add($l6p)

    $fl6a = New-FlowRow
    $rbTimeAll = New-Object System.Windows.Forms.RadioButton
    $rbTimeAll.Text = '指定しない（全期間を出力・既定）'
    $rbTimeAll.AutoSize = $true
    $rbTimeAll.Margin = New-Object System.Windows.Forms.Padding(4, 3, 16, 3)
    $rbTimeRange = New-Object System.Windows.Forms.RadioButton
    $rbTimeRange.Text = '時刻範囲を指定する (-From / -To)'
    $rbTimeRange.AutoSize = $true
    $rbTimeRange.Margin = New-Object System.Windows.Forms.Padding(4, 3, 8, 3)
    [void]$fl6a.Controls.AddRange(@($rbTimeAll, $rbTimeRange))
    [void]$g6.Inner.Controls.Add($fl6a)

    $fl6b = New-FlowRow
    $lblFrom = New-Object System.Windows.Forms.Label
    $lblFrom.Text = '開始時刻 (-From):'
    $lblFrom.AutoSize = $true
    $lblFrom.Margin = New-Object System.Windows.Forms.Padding(20, 6, 4, 2)
    $txtFrom = New-Object System.Windows.Forms.TextBox
    $txtFrom.Width = 165
    $txtFrom.Text = [string]$state.From
    $lblTo = New-Object System.Windows.Forms.Label
    $lblTo.Text = '終了時刻 (-To):'
    $lblTo.AutoSize = $true
    $lblTo.Margin = New-Object System.Windows.Forms.Padding(12, 6, 4, 2)
    $txtTo = New-Object System.Windows.Forms.TextBox
    $txtTo.Width = 165
    $txtTo.Text = [string]$state.To
    $btnFillTime = New-Object System.Windows.Forms.Button
    $btnFillTime.Text = 'データ期間を入力'
    $btnFillTime.Size = New-Object System.Drawing.Size(116, 25)
    $btnFillTime.Margin = New-Object System.Windows.Forms.Padding(8, 2, 4, 2)
    $btnClearTime = New-Object System.Windows.Forms.Button
    $btnClearTime.Text = 'クリア'
    $btnClearTime.Size = New-Object System.Drawing.Size(60, 25)
    $btnClearTime.Margin = New-Object System.Windows.Forms.Padding(0, 2, 0, 2)
    [void]$fl6b.Controls.AddRange(@($lblFrom, $txtFrom, $lblTo, $txtTo, $btnFillTime, $btnClearTime))
    [void]$g6.Inner.Controls.Add($fl6b)

    $l6h = New-Object System.Windows.Forms.Label
    $l6h.Text = '入力形式の例: 2026-10-24 23:12 または 2026-10-24 23:12:00（開始のみ・終了のみの片方指定も可）'
    $l6h.Font = $fontSmall
    $l6h.ForeColor = $colorSub
    $l6h.AutoSize = $true
    $l6h.Margin = New-Object System.Windows.Forms.Padding(20, 2, 0, 0)
    [void]$g6.Inner.Controls.Add($l6h)

    if ([bool]$state.SpecifyTimeRange) { $rbTimeRange.Checked = $true } else { $rbTimeAll.Checked = $true }
    $txtFrom.Enabled = $rbTimeRange.Checked
    $txtTo.Enabled = $rbTimeRange.Checked
    $btnFillTime.Enabled = $rbTimeRange.Checked -and ($null -ne $agg.MinDt)
    $btnClearTime.Enabled = $rbTimeRange.Checked
    [void]$stack.Controls.Add($g6.Box)

    # --- 7. -ChartTimeUnit ---
    $g7 = New-OptGroup '7. グラフ横軸の時間単位 (-ChartTimeUnit)'
    $l7 = New-Object System.Windows.Forms.Label
    $l7.Text = "グラフの横軸（時間軸）の目盛り間隔を選択してください（データは元の計測間隔のまま描画します）。`n※ 1時間単位を選択した場合、見やすいようグラフの横幅を広げた 1 列レイアウトに調整します。"
    $l7.AutoSize = $true
    [void]$g7.Inner.Controls.Add($l7)
    $fl7 = New-FlowRow
    $chartUnitRadios = [ordered]@{}
    $unitDefs = @(
        @('auto', '自動（既定）'),
        @('1h',   '1時間単位'),
        @('3h',   '3時間単位'),
        @('6h',   '6時間単位'),
        @('12h',  '12時間単位')
    )
    $initUnit = 'auto'
    if ($state.ContainsKey('ChartTimeUnit')) {
        $nu = Normalize-ChartTimeUnit ([string]$state.ChartTimeUnit)
        if ($nu -ne '') { $initUnit = $nu }
    }
    foreach ($ud in $unitDefs) {
        $rbU = New-Object System.Windows.Forms.RadioButton
        $rbU.Text = $ud[1]
        $rbU.AutoSize = $true
        $rbU.Margin = New-Object System.Windows.Forms.Padding(4, 3, 14, 3)
        if ($ud[0] -eq $initUnit) { $rbU.Checked = $true }
        $chartUnitRadios[$ud[0]] = $rbU
        [void]$fl7.Controls.Add($rbU)
    }
    [void]$g7.Inner.Controls.Add($fl7)
    [void]$stack.Controls.Add($g7.Box)

    $poolGroup = New-OptGroup '8. XA 接続プール (no-tx-separate-pool)'
    $poolHint = New-Object System.Windows.Forms.Label
    $poolHint.Text = "true は、トランザクションに参加する接続と参加しない接続を別々のプールに保管します。`nCSV の設定を使用すると、設定が未記録の場合は false として扱います。"
    $poolHint.AutoSize = $true
    [void]$poolGroup.Inner.Controls.Add($poolHint)
    $poolFlow = New-FlowRow
    $poolRadios = [ordered]@{}
    $poolLabels = [ordered]@{ auto = 'CSV の設定を使用（既定）'; 'true' = 'true（分ける）'; 'false' = 'false（分けない）' }
    $poolMode = [string]$state.NoTxSeparatePool
    if ($poolMode -notin $poolLabels.Keys) { $poolMode = 'auto' }
    foreach ($mode in $poolLabels.Keys) {
        $rbPool = New-Object System.Windows.Forms.RadioButton
        $rbPool.Text = $poolLabels[$mode]
        $rbPool.AutoSize = $true
        $rbPool.Margin = New-Object System.Windows.Forms.Padding(4, 3, 14, 3)
        $rbPool.Checked = ($mode -eq $poolMode)
        $poolRadios[$mode] = $rbPool
        [void]$poolFlow.Controls.Add($rbPool)
    }
    [void]$poolGroup.Inner.Controls.Add($poolFlow)
    [void]$stack.Controls.Add($poolGroup.Box)

    [void]$pnlScroll.Controls.Add($stack)

    # Dock order: Fill first, then Bottom, then Top
    [void]$form.Controls.Add($pnlScroll)
    [void]$form.Controls.Add($pnlBtns)
    [void]$form.Controls.Add($pnlTop)
    $form.AcceptButton = $btnRun
    $form.CancelButton = $btnCancel

    $captureState = {
        param($c)
        $chkSvcs = @(foreach ($sv in $SvcOrder) { if ($c.SvcChecks[$sv].Enabled -and $c.SvcChecks[$sv].Checked) { $sv } })
        $latVal = 0
        if ($c.NumLatest.Text.Trim() -ne '') { $latVal = [int]$c.NumLatest.Value }
        $selUnit = 'auto'
        foreach ($uk in $c.ChartUnitRadios.Keys) { if ($c.ChartUnitRadios[$uk].Checked) { $selUnit = $uk; break } }
        $selPool = 'auto'
        foreach ($mode in $c.PoolRadios.Keys) { if ($c.PoolRadios[$mode].Checked) { $selPool = $mode; break } }
        return @{
            SelectedServices = $chkSvcs
            LatestPerService = $latVal
            IncreaseMaxRows = $c.RbMaxIncrease.Checked
            MaxRowsText = $c.TxtMaxRows.Text
            CreateItemGuide = $c.RbGuideYes.Checked
            IncludeRecommendedMetrics = $c.RbRecYes.Checked
            SpecifyTimeRange = $c.RbTimeRange.Checked
            From = $c.TxtFrom.Text
            To = $c.TxtTo.Text
            ChartTimeUnit = $selUnit
            NoTxSeparatePool = $selPool
        }
    }
    $validateAndCollect = {
        param($c)
        $st = & $c.CaptureState $c
        return Test-InteractiveOptions $c.Agg.AvailableServices $st.SelectedServices $st.LatestPerService `
            $st.IncreaseMaxRows $st.MaxRowsText $c.DefaultMaxRows $st.CreateItemGuide $st.IncludeRecommendedMetrics `
            $st.SpecifyTimeRange $st.From $st.To $c.Agg.MinDt $c.Agg.MaxDt $st.ChartTimeUnit $st.NoTxSeparatePool
    }

    $ctx = @{
        Form = $form; Agg = $agg; DefaultMaxRows = $DefaultMaxRows
        SvcChecks = $svcChecks; BtnSvcAll = $btnSvcAll; BtnSvcNone = $btnSvcNone
        NumLatest = $numLatest; LblLatestHint = $lblLatHint; LblLatestNote = $l2Note
        RbMaxDefault = $rbMaxDef; RbMaxIncrease = $rbMaxInc; TxtMaxRows = $txtMaxRows
        RbGuideYes = $rbGuideYes; RbGuideNo = $rbGuideNo
        RbRecYes = $rbRecYes; RbRecNo = $rbRecNo
        RbTimeAll = $rbTimeAll; RbTimeRange = $rbTimeRange; TxtFrom = $txtFrom; TxtTo = $txtTo
        BtnFillTime = $btnFillTime; BtnClearTime = $btnClearTime
        ChartUnitRadios = $chartUnitRadios
        PoolRadios = $poolRadios
        BtnBack = $btnBack; BtnRun = $btnRun; BtnCancel = $btnCancel
        CaptureState = $captureState; ValidateAndCollect = $validateAndCollect
        ResultOptions = $null; CapturedState = $null
    }
    $form.Tag = $ctx

    $btnSvcAll.Add_Click({
        $c = $this.FindForm().Tag
        foreach ($sv in $c.SvcChecks.Keys) { if ($c.SvcChecks[$sv].Enabled) { $c.SvcChecks[$sv].Checked = $true } }
    })
    $btnSvcNone.Add_Click({
        $c = $this.FindForm().Tag
        foreach ($sv in $c.SvcChecks.Keys) { if ($c.SvcChecks[$sv].Enabled) { $c.SvcChecks[$sv].Checked = $false } }
    })
    $numLatest.Add_Enter({
        $this.Select(0, $this.Text.Length)
    })
    $rbMaxInc.Add_CheckedChanged({
        $c = $this.FindForm().Tag
        if ($null -eq $c) { return }
        $on = $c.RbMaxIncrease.Checked
        $c.TxtMaxRows.Enabled = $on
        if ($on) { $c.TxtMaxRows.Focus(); $c.TxtMaxRows.SelectAll() }
    })
    $rbTimeRange.Add_CheckedChanged({
        $c = $this.FindForm().Tag
        if ($null -eq $c) { return }
        $on = $c.RbTimeRange.Checked
        $c.TxtFrom.Enabled = $on
        $c.TxtTo.Enabled = $on
        $c.BtnFillTime.Enabled = $on -and ($null -ne $c.Agg.MinDt)
        $c.BtnClearTime.Enabled = $on
        if ($on) {
            if ($c.TxtFrom.Text.Trim() -eq '' -and $c.TxtTo.Text.Trim() -eq '' -and $null -ne $c.Agg.MinDt -and $null -ne $c.Agg.MaxDt) {
                $c.TxtFrom.Text = $c.Agg.MinDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv)
                $c.TxtTo.Text = $c.Agg.MaxDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv)
            }
            $c.TxtFrom.Focus()
        }
    })
    $btnFillTime.Add_Click({
        $c = $this.FindForm().Tag
        if ($null -ne $c.Agg.MinDt -and $null -ne $c.Agg.MaxDt) {
            $c.TxtFrom.Text = $c.Agg.MinDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv)
            $c.TxtTo.Text = $c.Agg.MaxDt.ToString('yyyy-MM-dd HH:mm:ss', $Inv)
        }
    })
    $btnClearTime.Add_Click({
        $c = $this.FindForm().Tag
        $c.TxtFrom.Text = ''
        $c.TxtTo.Text = ''
        $c.TxtFrom.Focus()
    })
    $btnBack.Add_Click({
        $c = $this.FindForm().Tag
        $c.CapturedState = & $c.CaptureState $c
        $c.Form.DialogResult = [System.Windows.Forms.DialogResult]::Retry
        $c.Form.Close()
    })
    $btnRun.Add_Click({
        $c = $this.FindForm().Tag
        [void]$c.Form.ValidateChildren()
        $v = & $c.ValidateAndCollect $c
        if (-not $v.Valid) {
            [System.Windows.Forms.MessageBox]::Show($c.Form, $v.Error, '入力エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            if ($v.FocusField -eq 'MaxRows') { $c.TxtMaxRows.Focus(); $c.TxtMaxRows.SelectAll() }
            elseif ($v.FocusField -eq 'From') { $c.TxtFrom.Focus(); $c.TxtFrom.SelectAll() }
            elseif ($v.FocusField -eq 'To') { $c.TxtTo.Focus(); $c.TxtTo.SelectAll() }
            elseif ($v.FocusField -eq 'LatestPerService') { $c.NumLatest.Focus() }
            return
        }
        if ($v.OutOfRangeWarning -ne '') {
            $ans = [System.Windows.Forms.MessageBox]::Show($c.Form, ($v.OutOfRangeWarning + "`n`nこのままレポート作成を続行しますか？"), '時刻範囲の確認', [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question, [System.Windows.Forms.MessageBoxDefaultButton]::Button2)
            if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) {
                $c.TxtFrom.Focus()
                return
            }
        }
        $c.ResultOptions = $v.Options
        $c.CapturedState = & $c.CaptureState $c
        $c.Form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $c.Form.Close()
    })

    return $ctx
}

function Show-ReportOptionsDialog($selectedZips, $agg, [hashtable]$state, [string]$outputDir, [bool]$useRecorded = $false) {
    $ctx = New-ReportOptionsForm $selectedZips $agg $state $outputDir $useRecorded
    try {
        $dr = $ctx.Form.ShowDialog()
        if ($dr -eq [System.Windows.Forms.DialogResult]::OK) {
            return [pscustomobject]@{ Action = 'OK'; Options = $ctx.ResultOptions; State = $ctx.CapturedState }
        }
        if ($dr -eq [System.Windows.Forms.DialogResult]::Retry) {
            return [pscustomobject]@{ Action = 'Back'; Options = $null; State = $ctx.CapturedState }
        }
        return [pscustomobject]@{ Action = 'Cancel'; Options = $null; State = $null }
    } finally { $ctx.Form.Dispose() }
}

function Show-InteractiveWizard([string]$inputDir, [string]$outputDir, [hashtable]$initialState, [bool]$useRecorded = $false) {
    if (-not [Environment]::UserInteractive) {
        throw "対話ダイアログを表示できない環境です。-InputPath を指定して実行してください（既定の入力先: $inputDir）。"
    }
    Initialize-WinForms
    if (-not (Test-Path -LiteralPath $inputDir -PathType Container)) {
        New-Item -ItemType Directory -Path $inputDir -Force | Out-Null
        $msg = "input フォルダが存在しなかったため作成しました。`nレポート対象の zip ファイルを次のフォルダに配置してから再実行してください。`n`n" + $inputDir
        Write-Warning $msg
        [System.Windows.Forms.MessageBox]::Show($msg, '性能試験メトリクス レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
        return $null
    }

    Write-Info ("input フォルダ内の zip を自動認識しています: {0}" -f $inputDir)
    $scan = Find-ReportableZips $inputDir $useRecorded
    foreach ($sk in $scan.Skipped) {
        Write-Info ("  対象外のため除外: {0} ({1})" -f $sk.RelPath, $sk.SkipReason)
    }
    if ($scan.Reportable.Count -eq 0) {
        $detail = $(if ($scan.Skipped.Count -gt 0) { "`n`n対象外として除外された zip (" + $scan.Skipped.Count + " 件):`n・" + (@($scan.Skipped | Select-Object -First 10 | ForEach-Object { $_.RelPath + ' (' + $_.SkipReason + ')' }) -join "`n・") } else { '' })
        $msg = "input フォルダ内にレポート出力可能な zip ファイルが見つかりませんでした。`n`nフォルダ: " + $inputDir + $detail
        Write-Warning $msg
        [System.Windows.Forms.MessageBox]::Show($msg, '性能試験メトリクス レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
        return $null
    }
    Write-Info ("レポート出力可能な zip を {0} 件認識しました（対象外除外: {1} 件）" -f $scan.Reportable.Count, $scan.Skipped.Count)

    $step = 1
    $selectedZips = @()
    $prePaths = @()
    $curState = $initialState
    while ($true) {
        if ($step -eq 1) {
            $res1 = Show-ZipSelectDialog $scan.Reportable $scan.Skipped $inputDir $prePaths $useRecorded
            if ($null -eq $res1 -or @($res1).Count -eq 0) { return $null }
            $selectedZips = @($res1)
            $prePaths = @($selectedZips | ForEach-Object { $_.Path })
            $step = 2
        } else {
            $agg = Get-SelectionAggregate $selectedZips $useRecorded
            $res2 = Show-ReportOptionsDialog $selectedZips $agg $curState $outputDir $useRecorded
            if ($res2.Action -eq 'Cancel') { return $null }
            if ($res2.Action -eq 'Back') {
                if ($null -ne $res2.State) { $curState = $res2.State }
                $step = 1
                continue
            }
            return [pscustomobject]@{
                SelectedZips = $selectedZips
                Options = $res2.Options
            }
        }
    }
}

function New-InteractiveInitialState(
    [hashtable]$boundParams,
    [string[]]$svcSel,
    [int]$latestPerService,
    [int]$maxRows,
    [bool]$noItemGuide,
    [bool]$noRecommendedMetrics,
    [string]$from,
    [string]$to,
    [string]$chartTimeUnit = 'auto',
    [string]$noTxSeparatePool = 'auto'
) {
    $hasBound = ($null -ne $boundParams)
    $initLatest = $(if ($hasBound -and $boundParams.ContainsKey('LatestPerService')) { $latestPerService } else { $DefaultInteractiveLatestPerService })
    $initGuide = $(if ($hasBound -and $boundParams.ContainsKey('NoItemGuide')) { -not $noItemGuide } else { $false })
    $initRec = $(if ($hasBound -and $boundParams.ContainsKey('NoRecommendedMetrics')) { -not $noRecommendedMetrics } else { $false })
    $initUnit = 'auto'
    if ($hasBound -and $boundParams.ContainsKey('ChartTimeUnit')) {
        $nu = Normalize-ChartTimeUnit $chartTimeUnit
        if ($nu -ne '') { $initUnit = $nu }
    }
    return @{
        SelectedServices = @($svcSel)
        LatestPerService = $initLatest
        IncreaseMaxRows = ($maxRows -gt $DefaultMaxRows)
        MaxRowsText = $(if ($maxRows -gt $DefaultMaxRows) { [string]$maxRows } else { '' })
        CreateItemGuide = $initGuide
        IncludeRecommendedMetrics = $initRec
        SpecifyTimeRange = ($from -ne '' -or $to -ne '')
        From = $from
        To = $to
        ChartTimeUnit = $initUnit
        NoTxSeparatePool = $noTxSeparatePool
    }
}

#------------------------------------------------------------------------------
# 比較サマリーの再出力 (出力済みのタスクのレポートから、後で比較サマリーだけを作る)
# タスクのブックへ書く比較用の情報は customXml/item1.xml (シートには出さない)
#------------------------------------------------------------------------------
function Json-Escape([string]$s) {
    if ($null -eq $s) { return '' }
    $sb = New-Object System.Text.StringBuilder $s.Length
    foreach ($ch in $s.ToCharArray()) {
        $c = [int]$ch
        switch ($c) {
            34 { [void]$sb.Append('\"') }
            92 { [void]$sb.Append('\\') }
            8 { [void]$sb.Append('\b') }
            9 { [void]$sb.Append('\t') }
            10 { [void]$sb.Append('\n') }
            12 { [void]$sb.Append('\f') }
            13 { [void]$sb.Append('\r') }
            default {
                if ($c -lt 32) { [void]$sb.Append('\u' + $c.ToString('x4')) } else { [void]$sb.Append($ch) }
            }
        }
    }
    return $sb.ToString()
}
function ConvertTo-DigestJsonValue($obj, [int]$depth) {
    if ($depth -lt 0 -or $null -eq $obj) { return 'null' }
    if ($obj -is [bool]) { if ($obj) { return 'true' } else { return 'false' } }
    if ($obj -is [datetime]) { return '"' + $obj.ToString('yyyy-MM-ddTHH:mm:ss', $Inv) + '"' }
    if ($obj -is [byte] -or $obj -is [int16] -or $obj -is [int] -or $obj -is [int64] -or $obj -is [long] -or $obj -is [decimal] -or $obj -is [double] -or $obj -is [single] -or $obj -is [float]) {
        $d = [double]$obj
        if ([double]::IsNaN($d) -or [double]::IsInfinity($d)) { return 'null' }
        return $d.ToString('R', $Inv)
    }
    if ($obj -is [string]) { return '"' + (Json-Escape $obj) + '"' }
    if ($obj -is [System.Collections.IDictionary]) {
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($k in @($obj.Keys)) { $parts.Add(('"' + (Json-Escape ([string]$k)) + '":' + (ConvertTo-DigestJsonValue $obj[$k] ($depth - 1)))) }
        return '{' + ($parts -join ',') + '}'
    }
    if ($obj -is [System.Collections.IList]) {
        $parts = New-Object System.Collections.Generic.List[string]
        foreach ($it in $obj) { $parts.Add((ConvertTo-DigestJsonValue $it ($depth - 1))) }
        return '[' + ($parts -join ',') + ']'
    }
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($p in $obj.PSObject.Properties) {
        if ($p.MemberType -ne 'NoteProperty' -and $p.MemberType -ne 'Property') { continue }
        $parts.Add(('"' + (Json-Escape $p.Name) + '":' + (ConvertTo-DigestJsonValue $p.Value ($depth - 1))))
    }
    return '{' + ($parts -join ',') + '}'
}
function ConvertTo-DigestJson($obj) { return ConvertTo-DigestJsonValue $obj 16 }
function New-DigestPayload($d) {
    return [pscustomobject]@{
        digestVersion = 1
        kind = 'task'
        useRecorded = [bool]$d.UseRecorded
        who = $d.Who
        tMin = $d.TMin
        tMax = $d.TMax
        metrics = $d.V
        eval = $d.T
        findings = $d.Find
        ana = $d.Ana
    }
}
function ConvertFrom-JsonStrict([string]$json) {
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        return ConvertFrom-Json -InputObject $json
    }
    Add-Type -AssemblyName System.Web.Extensions
    $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
    $ser.MaxJsonLength = 67108864
    $ser.RecursionLimit = 64
    return $ser.DeserializeObject($json)
}
function Get-NodeProp($node, [string]$name) {
    if ($null -eq $node) { return $null }
    if ($node -is [System.Collections.IDictionary]) {
        foreach ($k in @($node.Keys)) { if ([string]$k -eq $name) { return , $node[$k] } }
        return $null
    }
    $p = $node.PSObject.Properties[$name]
    if ($null -eq $p) { return $null }
    return , $p.Value
}
function ConvertTo-PsNote($v) {
    if ($null -eq $v) { return $null }
    if ($v -is [string] -or $v -is [bool] -or $v -is [datetime]) { return $v }
    if ($v -is [decimal] -or $v -is [single] -or $v -is [float]) { return [double]$v }
    if ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [int64] -or $v -is [long] -or $v -is [double]) { return $v }
    if ($v -is [System.Collections.IDictionary]) {
        $h = [ordered]@{}
        foreach ($k in @($v.Keys)) { $h[[string]$k] = ConvertTo-PsNote $v[$k] }
        return [pscustomobject]$h
    }
    if ($v -is [System.Collections.IList]) {
        $a = New-Object System.Collections.Generic.List[object]
        foreach ($it in $v) { $a.Add((ConvertTo-PsNote $it)) }
        return , $a.ToArray()
    }
    if ($v -is [pscustomobject]) {
        $h = [ordered]@{}
        foreach ($p in $v.PSObject.Properties) {
            if ($p.MemberType -ne 'NoteProperty' -and $p.MemberType -ne 'Property') { continue }
            $h[$p.Name] = ConvertTo-PsNote $p.Value
        }
        return [pscustomobject]$h
    }
    return $v
}
function ConvertTo-MetricHash($v) {
    $h = @{}
    if ($null -ne $v) {
        if ($v -is [System.Collections.IDictionary]) {
            foreach ($k in @($v.Keys)) { if ($null -ne $v[$k]) { $h[[string]$k] = [double]$v[$k] } }
        } else {
            foreach ($p in $v.PSObject.Properties) { if ($null -ne $p.Value) { $h[$p.Name] = [double]$p.Value } }
        }
    }
    return , $h
}
function ConvertTo-TextHash($v) {
    $h = @{}
    if ($null -ne $v) {
        if ($v -is [System.Collections.IDictionary]) {
            foreach ($k in @($v.Keys)) { $h[[string]$k] = [string]$v[$k] }
        } else {
            foreach ($p in $v.PSObject.Properties) { $h[$p.Name] = [string]$p.Value }
        }
    }
    return , $h
}
function ConvertTo-FindingList($v) {
    $list = New-Object System.Collections.Generic.List[object]
    if ($null -ne $v -and $v -is [System.Collections.IList] -and $v -isnot [string]) {
        foreach ($f in $v) {
            if ($null -eq $f -or $f -is [string] -or $f -isnot [System.Collections.IList]) { continue }
            $row = New-Object 'object[]' $f.Count
            for ($i = 0; $i -lt $f.Count; $i++) { $row[$i] = $f[$i] }
            $list.Add($row)
        }
    }
    return , $list
}
function ConvertTo-WhoNote($v) {
    $parseDt = {
        param($raw)
        if ($raw -is [datetime]) { return $raw }
        if ($raw -is [string] -and $raw -ne '') {
            $parsed = [datetime]::MinValue
            if ([datetime]::TryParseExact($raw, 'yyyy-MM-ddTHH:mm:ss', $Inv, [Globalization.DateTimeStyles]::None, [ref]$parsed)) { return $parsed }
        }
        return $null
    }
    $start = & $parseDt (Get-NodeProp $v 'Start')
    $end = & $parseDt (Get-NodeProp $v 'End')
    $g = { param($n) $x = Get-NodeProp $v $n; if ($null -eq $x) { return '' }; return [string]$x }
    $logId = & $g 'LogId'
    $rawStab = Get-NodeProp $v 'HasStableId'
    $hasStab = $(if ($null -ne $rawStab) { [bool]$rawStab } else { (-not [string]::IsNullOrWhiteSpace($logId) -and $logId -notin @('perf', 'current')) })
    $keyStr = & $g 'Key'
    $inpStr = & $g 'Input'
    $dkRaw = & $g 'DedupKey'
    $dkStr = $(if ($dkRaw -ne '') { $dkRaw } elseif ($hasStab) { $keyStr } else { 'anon|' + (& $g 'Comp') + '|' + (& $g 'Svc') + '|' + $inpStr })
    return [pscustomobject]@{
        Comp = (& $g 'Comp'); CompLabel = (& $g 'CompLabel'); Svc = (& $g 'Svc'); SvcLabel = (& $g 'SvcLabel')
        LogId = $logId; HasStableId = $hasStab; From = (& $g 'From'); Start = $start; End = $end; StartSrc = (& $g 'StartSrc'); Stamp = (& $g 'Stamp')
        Input = $inpStr; Label = (& $g 'Label'); FileName = (& $g 'FileName'); Key = $keyStr; DedupKey = $dkStr
    }
}
function ConvertFrom-TaskDigestJson([string]$json) {
    $root = ConvertFrom-JsonStrict $json
    $ver = Get-NodeProp $root 'digestVersion'
    $kind = [string](Get-NodeProp $root 'kind')
    if ($kind -ne 'task' -or [int]$ver -ne 1) { return $null }
    $tMin = Get-NodeProp $root 'tMin'; $tMax = Get-NodeProp $root 'tMax'
    $ana = ConvertTo-PsNote (Get-NodeProp $root 'ana')
    return [pscustomobject]@{
        Who = (ConvertTo-WhoNote (Get-NodeProp $root 'who'))
        File = ''
        Path = ''
        TMin = $(if ($null -eq $tMin) { $null } else { [double]$tMin })
        TMax = $(if ($null -eq $tMax) { $null } else { [double]$tMax })
        V = (ConvertTo-MetricHash (Get-NodeProp $root 'metrics'))
        T = (ConvertTo-TextHash (Get-NodeProp $root 'eval'))
        Find = (ConvertTo-FindingList (Get-NodeProp $root 'findings'))
        Ana = $ana
        UseRecorded = [bool](Get-NodeProp $root 'useRecorded')
    }
}
# 比較用の情報もシートと同じ一時ブック内に書き、すべての書き込みが成功してから公開する。
function Add-TaskDigest([IO.Compression.ZipArchive]$zip, $digest) {
    $json = ConvertTo-DigestJson (New-DigestPayload $digest)
    $safe = $json.Replace(']]>', ']]]]><![CDATA[>')
    $itemXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<perfDigest xmlns="urn:perf-metrics:digest" version="1"><![CDATA[' + $safe + ']]></perfDigest>'
    $guid = '{' + [guid]::NewGuid().ToString().ToUpperInvariant() + '}'
    $propsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<ds:datastoreItem ds:itemID="' + $guid + '" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="urn:perf-metrics:digest"/></ds:schemaRefs></ds:datastoreItem>'
    $itemRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>'
    Add-TextEntry $zip 'customXml/item1.xml' $itemXml
    Add-TextEntry $zip 'customXml/itemProps1.xml' $propsXml
    Add-TextEntry $zip 'customXml/_rels/item1.xml.rels' $itemRels
}
function Read-TaskDigest([string]$xlsxPath) {
    $zip = $null
    try {
        $zip = [IO.Compression.ZipFile]::OpenRead($xlsxPath)
        $entry = $zip.GetEntry('customXml/item1.xml')
        if ($null -eq $entry) { return $null }
        # Excel 等で保存すると CDATA が通常のテキストに変わることがある。XML 上の文字列値を読む。
        $settings = New-Object Xml.XmlReaderSettings
        $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
        $settings.XmlResolver = $null
        $stream = $entry.Open()
        try {
            $reader = [Xml.XmlReader]::Create($stream, $settings)
            try {
                [void]$reader.MoveToContent()
                if ($reader.LocalName -ne 'perfDigest' -or $reader.NamespaceURI -ne 'urn:perf-metrics:digest') { return $null }
                $json = $reader.ReadElementContentAsString()
            } finally { $reader.Dispose() }
        } finally { $stream.Dispose() }
        return ConvertFrom-TaskDigestJson $json
    } catch {
        return $null
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
    }
}
function Get-RelPathFromDir([string]$baseDir, [string]$targetFile) {
    $baseFull = [IO.Path]::GetFullPath($baseDir)
    if (-not $baseFull.EndsWith('\') -and -not $baseFull.EndsWith('/')) { $baseFull += [IO.Path]::DirectorySeparatorChar }
    $targetFull = [IO.Path]::GetFullPath($targetFile)
    $baseUri = New-Object Uri ($baseFull)
    $targetUri = New-Object Uri ($targetFull)
    $rel = [Uri]::UnescapeDataString($baseUri.MakeRelativeUri($targetUri).ToString())
    return $rel.Replace('\', '/')
}
function Find-SummarySourceReports([string]$root) {
    $reportable = New-Object System.Collections.Generic.List[object]
    $skipped = New-Object System.Collections.Generic.List[object]
    $rootFull = [IO.Path]::GetFullPath($root).TrimEnd('\') + '\'
    if (-not (Test-Path -LiteralPath $root -PathType Container)) {
        return [pscustomobject]@{ Reportable = @(); Skipped = @() }
    }
    $files = @(Get-ChildItem -LiteralPath $root -Recurse -File -ErrorAction SilentlyContinue | Sort-Object FullName)
    foreach ($fi in $files) {
        $rel = $(if ($fi.FullName.StartsWith($rootFull, [StringComparison]::OrdinalIgnoreCase)) { $fi.FullName.Substring($rootFull.Length) } else { (Get-RelPathFromDir $root $fi.FullName).Replace('/', '\') })
        $name = $fi.Name
        $item = { param($kind, $reason) [pscustomobject]@{ Path = $fi.FullName; RelPath = $rel; FileName = $name; Kind = $kind; Reason = $reason } }
        if ($name.StartsWith('~$', [StringComparison]::OrdinalIgnoreCase)) { $skipped.Add((& $item 'lock' '一時ファイル')); continue }
        $isXlsx = $name.EndsWith('.xlsx', [StringComparison]::OrdinalIgnoreCase)
        if ($isXlsx -and $name.StartsWith('perf_summary_', [StringComparison]::OrdinalIgnoreCase)) { $skipped.Add((& $item 'summary' '比較サマリー')); continue }
        if ($isXlsx -and $name.StartsWith('perf_item_guide_', [StringComparison]::OrdinalIgnoreCase)) { $skipped.Add((& $item 'guide' '項目説明書')); continue }
        if (-not $isXlsx) { $skipped.Add((& $item 'other' 'レポート以外のファイル')); continue }
        $dg = Read-TaskDigest $fi.FullName
        $isReportName = $name.StartsWith('perf_report_', [StringComparison]::OrdinalIgnoreCase)
        if ($null -eq $dg -or $null -eq $dg.Who) {
            if ($isReportName) { $skipped.Add((& $item 'nodigest' '比較用の情報がありません (この機能より前のレポート、または別のブック)')) }
            else { $skipped.Add((& $item 'otherxlsx' 'タスクのレポートではありません')) }
            continue
        }
        $period = '期間不明'
        if ($null -ne $dg.TMin -and $null -ne $dg.TMax) { $period = Period-Text $dg.TMin $dg.TMax }
        $reportable.Add([pscustomobject]@{
            Path = $fi.FullName
            RelPath = $rel
            FileName = $name
            SizeBytes = $fi.Length
            SizeText = (Format-ByteSize $fi.Length)
            Who = $dg.Who
            TMin = $dg.TMin
            TMax = $dg.TMax
            PeriodText = $period
            Digest = $dg
        })
    }
    $sorted = @($reportable | Sort-Object -Property `
            @{ Expression = { Comp-Rank $_.Who.Comp } }, @{ Expression = { $_.Who.Comp } }, `
            @{ Expression = { Svc-Rank $_.Who.Svc } }, @{ Expression = { $_.Who.Svc } }, `
            @{ Expression = { if ($null -eq $_.Who.Start) { [datetime]::MinValue } else { $_.Who.Start } } }, `
            @{ Expression = { $_.RelPath } })
    return [pscustomobject]@{ Reportable = $sorted; Skipped = $skipped.ToArray() }
}
function Test-SummaryTokenHit($item, [string]$tok) {
    $norm = $tok.Replace('/', '\').Trim().TrimStart('\')
    $rel = ([string]$item.RelPath).Replace('/', '\')
    if ([string]::Equals($rel, $norm, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    if ([string]::Equals([string]$item.Path, $tok.Trim(), [StringComparison]::OrdinalIgnoreCase)) { return $true }
    $leaf = [IO.Path]::GetFileName($norm)
    if ($norm -notmatch '[\\/]' -and [string]::Equals([string]$item.FileName, $leaf, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    return $false
}
function Resolve-SummaryFileSelection($scan, [string[]]$tokens) {
    $picked = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($raw in @($tokens)) {
        $tok = ([string]$raw).Trim()
        if ($tok -eq '') { continue }
        $hits = @($scan.Reportable | Where-Object { Test-SummaryTokenHit $_ $tok })
        if ($hits.Count -eq 0) {
            $bad = @($scan.Skipped | Where-Object { Test-SummaryTokenHit $_ $tok } | Select-Object -First 1)
            if ($bad.Count -gt 0) { throw ("比較サマリーの対象にできないファイルです: {0} ({1})" -f $tok, $bad[0].Reason) }
            throw ("指定したレポートが対象ディレクトリにありません: {0}" -f $tok)
        }
        foreach ($h in $hits) {
            if ($seen.ContainsKey($h.Path)) { continue }
            $seen[$h.Path] = 1
            $picked.Add($h)
        }
    }
    return $picked.ToArray()
}
function Format-SummarySkipNote($skipped) {
    $labels = [ordered]@{ summary = '比較サマリー'; guide = '項目説明書'; nodigest = '比較情報なし'; otherxlsx = 'タスクのレポート以外'; lock = '一時ファイル'; unreadable = '読めないファイル'; other = 'その他' }
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($k in @($labels.Keys)) {
        $n = @($skipped | Where-Object { $_.Kind -eq $k }).Count
        if ($n -gt 0) { $parts.Add($labels[$k] + ' ' + $n) }
    }
    if ($parts.Count -eq 0) { return '除外なし' }
    return ($parts -join '、')
}
function New-ReportModeForm() {
    Initialize-WinForms
    $fontBase = $script:UiFontBase
    $fontTitle = $script:UiFontModeTitle
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '性能試験メトリクス レポート'
    $form.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $form.MaximizeBox = $false
    $form.MinimizeBox = $false
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.ClientSize = New-Object System.Drawing.Size(520, 250)
    $form.Font = $fontBase
    $form.TopMost = $true
    $form.Tag = 'Cancel'
    $form.Add_Shown({ $this.TopMost = $false; $this.Activate() })
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = '実行する処理を選んでください。'
    $lbl.Font = $fontTitle
    $lbl.AutoSize = $true
    $lbl.Location = New-Object System.Drawing.Point(24, 18)
    $hint = New-Object System.Windows.Forms.Label
    $hint.Text = "新規作成は、input フォルダの zip からタスクのレポートと比較サマリーを同時に作ります。`n再出力は、出力済みのレポートがあるフォルダーを選び、含めるレポートを指定して比較サマリーだけを作ります。"
    $hint.AutoSize = $false
    $hint.Size = New-Object System.Drawing.Size(472, 52)
    $hint.Location = New-Object System.Drawing.Point(24, 50)
    $btnNew = New-Object System.Windows.Forms.Button
    $btnNew.Text = 'レポートを新規作成'
    $btnNew.Size = New-Object System.Drawing.Size(472, 36)
    $btnNew.Location = New-Object System.Drawing.Point(24, 114)
    $btnSum = New-Object System.Windows.Forms.Button
    $btnSum.Text = '既存のレポートから比較サマリーを再出力'
    $btnSum.Size = New-Object System.Drawing.Size(472, 36)
    $btnSum.Location = New-Object System.Drawing.Point(24, 158)
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Size = New-Object System.Drawing.Size(120, 32)
    $btnCancel.Location = New-Object System.Drawing.Point(376, 206)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnNew.Add_Click({ $this.FindForm().Tag = 'New'; $this.FindForm().Close() })
    $btnSum.Add_Click({ $this.FindForm().Tag = 'Summary'; $this.FindForm().Close() })
    $form.CancelButton = $btnCancel
    [void]$form.Controls.AddRange(@($lbl, $hint, $btnNew, $btnSum, $btnCancel))
    return [pscustomobject]@{ Form = $form; BtnNew = $btnNew; BtnSum = $btnSum; BtnCancel = $btnCancel }
}
function Show-ReportModeDialog() {
    if (-not [Environment]::UserInteractive) {
        throw '対話ダイアログを表示できない環境です。-InputPath（レポート作成）または -SummaryFrom（比較サマリーの再出力）を指定してください。'
    }
    $ctx = New-ReportModeForm
    try {
        [void]$ctx.Form.ShowDialog()
        return [string]$ctx.Form.Tag
    } finally { $ctx.Form.Dispose() }
}
function Show-SummaryFolderDialog([string]$initialDir) {
    Initialize-WinForms
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = '比較サマリーの対象にするレポート (.xlsx) があるフォルダーを選んでください。'
    $dlg.ShowNewFolderButton = $false
    if (-not [string]::IsNullOrWhiteSpace($initialDir) -and (Test-Path -LiteralPath $initialDir -PathType Container)) {
        $dlg.SelectedPath = [IO.Path]::GetFullPath($initialDir)
    }
    $owner = New-Object System.Windows.Forms.Form
    $owner.TopMost = $true
    try { $dr = $dlg.ShowDialog($owner) } finally { $dlg.Dispose(); $owner.Dispose() }
    if ($dr -ne [System.Windows.Forms.DialogResult]::OK) { return '' }
    return [string]$dlg.SelectedPath
}
function New-SummarySelectForm($scan, [string]$rootDir) {
    Initialize-WinForms
    $fontBase = $script:UiFontBase
    $fontTitle = $script:UiFontTitle
    $fontSmall = $script:UiFontSmall
    $colorSub = [System.Drawing.Color]::FromArgb(70, 70, 70)
    $colorHeaderBg = [System.Drawing.Color]::FromArgb(242, 244, 248)
    $reportable = @($scan.Reportable)
    $skipped = @($scan.Skipped)
    $form = New-Object System.Windows.Forms.Form
    $form.Text = '性能試験メトリクス レポート - 比較サマリーに含めるレポート'
    $form.Size = New-Object System.Drawing.Size(1180, 640)
    $form.MinimumSize = New-Object System.Drawing.Size(860, 460)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Font = $fontBase
    $form.TopMost = $true
    Register-FormCenterOnShown $form
    $pnlTop = New-Object System.Windows.Forms.Panel
    $pnlTop.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlTop.AutoSize = $true
    $pnlTop.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $pnlTop.BackColor = $colorHeaderBg
    $pnlTop.Padding = New-Object System.Windows.Forms.Padding(14, 10, 14, 10)
    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = '比較サマリーに含めるレポートを選択してください（既定はすべて選択）'
    $lblTitle.Font = $fontTitle
    $lblTitle.AutoSize = $true
    $lblTitle.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblInfo = New-Object System.Windows.Forms.Label
    $lblInfo.Text = ("対象フォルダー: {0}`n含められるレポート: {1} 件    選択から除外: {2} 件（{3}）`n比較サマリー・項目説明書・比較用の情報が無いファイルは一覧に出しません。フォルダーにレポートを追加して再実行すると、範囲を変えて再出力できます。" -f $rootDir, $reportable.Count, $skipped.Count, (Format-SummarySkipNote $skipped))
    $lblInfo.Font = $fontSmall
    $lblInfo.ForeColor = $colorSub
    $lblInfo.AutoSize = $true
    $lblInfo.Dock = [System.Windows.Forms.DockStyle]::Top
    $lblInfo.Padding = New-Object System.Windows.Forms.Padding(0, 6, 0, 0)
    [void]$pnlTop.Controls.Add($lblInfo)
    [void]$pnlTop.Controls.Add($lblTitle)
    $pnlBtns = New-Object System.Windows.Forms.Panel
    $pnlBtns.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlBtns.Height = 52
    $pnlBtns.Padding = New-Object System.Windows.Forms.Padding(14, 10, 14, 10)
    $flLeft = New-Object System.Windows.Forms.FlowLayoutPanel
    $flLeft.Dock = [System.Windows.Forms.DockStyle]::Left
    $flLeft.AutoSize = $true
    $flLeft.WrapContents = $false
    $flRight = New-Object System.Windows.Forms.FlowLayoutPanel
    $flRight.Dock = [System.Windows.Forms.DockStyle]::Right
    $flRight.FlowDirection = [System.Windows.Forms.FlowDirection]::RightToLeft
    $flRight.AutoSize = $true
    $flRight.WrapContents = $false
    $btnAll = New-Object System.Windows.Forms.Button
    $btnAll.Text = 'すべて選択'
    $btnAll.Size = New-Object System.Drawing.Size(96, 30)
    $btnAll.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)
    $btnNone = New-Object System.Windows.Forms.Button
    $btnNone.Text = 'すべて解除'
    $btnNone.Size = New-Object System.Drawing.Size(96, 30)
    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Size = New-Object System.Drawing.Size(100, 30)
    $btnCancel.Margin = New-Object System.Windows.Forms.Padding(8, 0, 0, 0)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = '比較サマリーを作成'
    $btnRun.Size = New-Object System.Drawing.Size(170, 30)
    [void]$flLeft.Controls.AddRange(@($btnAll, $btnNone))
    [void]$flRight.Controls.AddRange(@($btnCancel, $btnRun))
    [void]$pnlBtns.Controls.AddRange(@($flLeft, $flRight))
    $pnlSum = New-Object System.Windows.Forms.Panel
    $pnlSum.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlSum.Height = 36
    $pnlSum.Padding = New-Object System.Windows.Forms.Padding(14, 6, 14, 4)
    $lblSummary = New-Object System.Windows.Forms.Label
    $lblSummary.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblSummary.Font = $fontSmall
    $lblSummary.ForeColor = $colorSub
    [void]$pnlSum.Controls.Add($lblSummary)
    $pnlCenter = New-Object System.Windows.Forms.Panel
    $pnlCenter.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlCenter.Padding = New-Object System.Windows.Forms.Padding(14, 8, 14, 4)
    $lv = New-Object System.Windows.Forms.ListView
    $lv.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lv.View = [System.Windows.Forms.View]::Details
    $lv.CheckBoxes = $true
    $lv.FullRowSelect = $true
    $lv.GridLines = $true
    $lv.HideSelection = $false
    [void]$lv.Columns.Add('レポート (フォルダーからの位置)', 420)
    [void]$lv.Columns.Add('コンテナ', 130)
    [void]$lv.Columns.Add('サービス', 110)
    [void]$lv.Columns.Add('タスク (LOG_ID)', 230)
    [void]$lv.Columns.Add('開始', 150)
    $colSize = $lv.Columns.Add('サイズ', 80)
    $colSize.TextAlign = [System.Windows.Forms.HorizontalAlignment]::Right
    foreach ($z in $reportable) {
        $lvi = New-Object System.Windows.Forms.ListViewItem($z.RelPath)
        $comp = $(if ($null -ne $z.Who -and $z.Who.CompLabel -ne '') { $z.Who.CompLabel } else { '－' })
        $svc = $(if ($null -ne $z.Who) { Svc-Name $z.Who.Svc } else { '－' })
        $lid = $(if ($null -ne $z.Who) { [string]$z.Who.LogId } else { '' })
        $st = $(if ($null -ne $z.Who -and $null -ne $z.Who.Start) { $z.Who.Start.ToString('yyyy/MM/dd HH:mm', $Inv) } else { '－' })
        [void]$lvi.SubItems.Add($comp)
        [void]$lvi.SubItems.Add($svc)
        [void]$lvi.SubItems.Add($lid)
        [void]$lvi.SubItems.Add($st)
        [void]$lvi.SubItems.Add($z.SizeText)
        $lvi.Tag = $z
        $lvi.Checked = $true
        [void]$lv.Items.Add($lvi)
    }
    [void]$pnlCenter.Controls.Add($lv)
    [void]$form.Controls.Add($pnlCenter)
    [void]$form.Controls.Add($pnlSum)
    [void]$form.Controls.Add($pnlBtns)
    [void]$form.Controls.Add($pnlTop)
    $form.AcceptButton = $btnRun
    $form.CancelButton = $btnCancel
    $getSelected = {
        param($c)
        $sel = New-Object System.Collections.Generic.List[object]
        foreach ($it in $c.ListView.Items) { if ($it.Checked) { $sel.Add($it.Tag) } }
        return $sel.ToArray()
    }
    $updateSummary = {
        param($c)
        $sel = @(& $c.GetSelected $c)
        $c.BtnRun.Enabled = ($sel.Count -gt 0)
        $keys = @{}; $dup = 0
        foreach ($it in $sel) {
            $k = $(if ($null -ne $it.Who -and $it.Who.PSObject.Properties['DedupKey']) { [string]$it.Who.DedupKey } elseif ($null -ne $it.Who) { [string]$it.Who.Key } else { '' })
            if ($k -ne '' -and $keys.ContainsKey($k)) { $dup++ } else { $keys[$k] = 1 }
        }
        $dupTxt = $(if ($dup -gt 0) { '    同じタスクのレポートが複数選ばれています。' } else { '' })
        if ($sel.Count -eq 0) { $c.LblSummary.Text = 'レポートが未選択です。比較サマリーに含めるレポートを 1 つ以上選択してください。' }
        else { $c.LblSummary.Text = ("選択中: {0} / {1} 件{2}" -f $sel.Count, $c.Total, $dupTxt) }
    }
    $ctx = @{ Form = $form; ListView = $lv; LblSummary = $lblSummary; BtnAll = $btnAll; BtnNone = $btnNone; BtnRun = $btnRun; BtnCancel = $btnCancel; GetSelected = $getSelected; UpdateSummary = $updateSummary; Total = $reportable.Count; Initializing = $true }
    $form.Tag = $ctx
    $lv.Add_ItemChecked({
        $c = $this.FindForm().Tag
        if ($null -ne $c -and -not $c.Initializing) { & $c.UpdateSummary $c }
    })
    $btnAll.Add_Click({
        $c = $this.FindForm().Tag
        $c.Initializing = $true
        foreach ($it in $c.ListView.Items) { $it.Checked = $true }
        $c.Initializing = $false
        & $c.UpdateSummary $c
    })
    $btnNone.Add_Click({
        $c = $this.FindForm().Tag
        $c.Initializing = $true
        foreach ($it in $c.ListView.Items) { $it.Checked = $false }
        $c.Initializing = $false
        & $c.UpdateSummary $c
    })
    $btnRun.Add_Click({
        $c = $this.FindForm().Tag
        $sel = @(& $c.GetSelected $c)
        if ($sel.Count -eq 0) {
            [System.Windows.Forms.MessageBox]::Show($c.Form, '比較サマリーに含めるレポートを 1 つ以上選択してください。', '選択エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
            return
        }
        $c.Form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $c.Form.Close()
    })
    $ctx.Initializing = $false
    & $updateSummary $ctx
    return $ctx
}
function Show-SummarySelectDialog($scan, [string]$rootDir) {
    $ctx = New-SummarySelectForm $scan $rootDir
    try {
        $dr = $ctx.Form.ShowDialog()
        if ($dr -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
        return @(& $ctx.GetSelected $ctx)
    } finally { $ctx.Form.Dispose() }
}
function Invoke-SummaryRebuild([string]$dir) {
    $script:SummaryCancelled = $false
    $script:SummaryTzTxt = $null
    $full = $dir
    if (-not [IO.Path]::IsPathRooted($full)) { $full = Join-Path (Get-Location).ProviderPath $full }
    $full = [IO.Path]::GetFullPath($full)
    if (-not (Test-Path -LiteralPath $full -PathType Container)) { throw "比較サマリーの対象ディレクトリがありません: $full" }
    Reset-ReportProgress
    Update-ReportProgress 5 'レポートの出力状況を確認しています' $full $true
    $scan = Find-SummarySourceReports $full
    Write-Info ("含められるレポート: {0} 件 / 選択から除外: {1} 件（{2}）" -f @($scan.Reportable).Count, @($scan.Skipped).Count, (Format-SummarySkipNote $scan.Skipped))
    foreach ($sk in @($scan.Skipped)) {
        if ($sk.Kind -eq 'other') { continue }
        Write-Info ("  除外: {0} ({1})" -f $sk.RelPath, $sk.Reason)
    }
    $otherN = @($scan.Skipped | Where-Object { $_.Kind -eq 'other' }).Count
    if ($otherN -gt 0) { Write-Info ("  除外: レポート以外のファイル {0} 件" -f $otherN) }
    if (@($scan.Reportable).Count -eq 0) {
        throw ("比較サマリーに含められるレポートがありません: {0} （比較用の情報を含むタスクのレポート .xlsx が必要です）" -f $full)
    }
    $chosen = @()
    if (@($script:SummaryFileTokens).Count -gt 0) {
        $chosen = @(Resolve-SummaryFileSelection $scan $script:SummaryFileTokens)
    } elseif ($SummaryAll) {
        $chosen = @($scan.Reportable)
    } else {
        if (-not [Environment]::UserInteractive) {
            throw '選択画面を表示できない環境です。-SummaryAll（すべて）または -SummaryFiles（ファイル指定）を付けて実行してください。'
        }
        try { Initialize-WinForms } catch { throw '選択画面を表示できません。-SummaryAll または -SummaryFiles を指定してください。' }
        $picked = Show-SummarySelectDialog $scan $full
        if ($null -eq $picked) { $script:SummaryCancelled = $true; return }
        $chosen = @($picked)
    }
    if ($chosen.Count -eq 0) { throw '比較サマリーに含めるレポートが選ばれていません。' }
    $digests = New-Object System.Collections.Generic.List[object]
    $recFlags = New-Object System.Collections.Generic.List[bool]
    foreach ($it in $chosen) {
        $d = $it.Digest
        $d.File = Get-RelPathFromDir $full $it.Path
        $d.Path = $it.Path
        $digests.Add($d)
        $recFlags.Add([bool]$d.UseRecorded)
    }
    $uniqRec = @($recFlags | Select-Object -Unique)
    if ($uniqRec.Count -le 1 -and ($recFlags.Count -eq 0 -or -not $recFlags[0])) { $script:SummaryTzTxt = 'この PC のタイムゾーン (' + [TimeZoneInfo]::Local.DisplayName + ')' }
    elseif ($uniqRec.Count -eq 1) { $script:SummaryTzTxt = 'コンテナで記録した時刻' }
    else { $script:SummaryTzTxt = 'タスクのブックを作成したときの表示時刻（記録時刻と PC のタイムゾーンが混在）' }
    $notSel = @($scan.Reportable).Count - $digests.Count
    $sourceNote = '出力済みのタスクのブック ' + $digests.Count + ' 個から、比較サマリーを再作成しました（対象ディレクトリ: ' + $full + '）。ディレクトリにレポートを追加し、含めるファイルを選び直すと、範囲を変えて再出力できます。フロントコンテナとバックコンテナは別々に比べます。'
    if ($notSel -gt 0) { $sourceNote += '同じディレクトリの対象レポートのうち、選ばなかった ' + $notSel + ' 個は含みません。' }
    Update-ReportProgress 25 '比較サマリーを作成中' ("タスク {0} 個" -f $digests.Count) $true
    $cmpBase = Get-CmpFileName $digests
    $fname = $cmpBase
    $no = 2
    $cmpDir = Join-Path $full $SummaryFolder
    while (Test-Path -LiteralPath (Join-Path $cmpDir $fname)) {
        $fname = [IO.Path]::GetFileNameWithoutExtension($cmpBase) + '_' + $no + '.xlsx'
        $no++
    }
    Write-Info ('比較サマリーの対象: ' + ((@($chosen | ForEach-Object { $_.RelPath })) -join ', '))
    Write-CmpBook $digests (Join-Path $cmpDir $fname) @() $sourceNote
    $script:SummaryTzTxt = $null
    Update-ReportProgress 100 '比較サマリーの再出力が完了しました' $fname $false
}

#------------------------------------------------------------------------------
# メイン
#------------------------------------------------------------------------------
$script:Created = New-Object System.Collections.Generic.List[string]
# 作成したタスクのブックの値 (比較サマリーに使う。Build-Report が足す)
$script:Digests = New-Object System.Collections.Generic.List[object]
# 作成したタスクのブックに実際に出力した項目 (項目説明書に使う。Build-Report が足す) と、比較サマリーのシート
$script:GuideMans = New-Object System.Collections.Generic.List[object]
$script:CmpBookInfo = $null
$failedList = New-Object System.Collections.Generic.List[string]

$script:SummaryFileTokens = New-Object System.Collections.Generic.List[string]
foreach ($svArg in @($SummaryFiles)) {
    foreach ($svPart in ([string]$svArg -split '[,;、]+')) {
        if ($svPart.Trim() -ne '') { $script:SummaryFileTokens.Add($svPart.Trim()) }
    }
}
$script:SummaryCancelled = $false
$script:SummaryTzTxt = $null
$InteractiveMode = [string]::IsNullOrWhiteSpace($InputPath) -and [string]::IsNullOrWhiteSpace($SummaryFrom)
if ($OutputPath -eq '') { $OutputPath = $DefaultOutputDir }
if (-not [string]::IsNullOrWhiteSpace($InputPath) -and -not [string]::IsNullOrWhiteSpace($SummaryFrom)) {
    throw '-SummaryFrom と -InputPath は同時に指定できません。比較サマリーの再出力は -SummaryFrom だけを指定してください。'
}
if (($SummaryAll -or $script:SummaryFileTokens.Count -gt 0) -and [string]::IsNullOrWhiteSpace($SummaryFrom)) {
    throw '-SummaryAll と -SummaryFiles は -SummaryFrom と一緒に指定してください。'
}

# -Service: 対象にする ECS サービス (カンマ区切りも可。-File で実行すると "intra-api,sf-api" は 1 つの文字列で届く)
$SvcSel = @()
foreach ($svArg in @($Service)) {
    foreach ($svPart in ([string]$svArg -split '[,;\s、]+')) {
        if ($svPart.Trim() -eq '') { continue }
        $svName = Normalize-Svc ($svPart -replace 'サービス$', '')
        if ($SvcOrder -notcontains $svName) { throw ("-Service に指定できるのは {0} です: {1}" -f ($SvcOrder -join ' / '), $svPart) }
        if ($SvcSel -notcontains $svName) { $SvcSel += $svName }
    }
}

# -ChartTimeUnit: グラフ横軸 (時間軸) の目盛り間隔 (auto / 1h / 3h / 6h / 12h)
$normChartUnit = Normalize-ChartTimeUnit $ChartTimeUnit
if ($normChartUnit -eq '') {
    throw ("-ChartTimeUnit に指定できるのは {0} です: {1}" -f ($ChartTimeUnitOrder -join ' / '), $ChartTimeUnit)
}
$ChartTimeUnit = $normChartUnit
$NoTxSeparatePool = $NoTxSeparatePool.ToLowerInvariant()

if ($InteractiveMode) {
    $modePick = Show-ReportModeDialog
    if ($modePick -eq 'Summary') {
        $pickedDir = Show-SummaryFolderDialog $(if (Test-Path -LiteralPath $DefaultOutputDir -PathType Container) { $DefaultOutputDir } else { $ScriptDir })
        if ([string]::IsNullOrWhiteSpace($pickedDir)) {
            Write-Info 'キャンセルされたため終了します。'
            return
        }
        $SummaryFrom = $pickedDir
    } elseif ($modePick -ne 'New') {
        Write-Info 'キャンセルされたため終了します。'
        return
    }
}
if (-not [string]::IsNullOrWhiteSpace($SummaryFrom)) {
    $totalSw = [Diagnostics.Stopwatch]::StartNew()
    try {
        Invoke-SummaryRebuild $SummaryFrom
    } catch {
        Complete-ReportProgress '' $false
        if ($InteractiveMode -and $script:WinFormsReady) {
            [System.Windows.Forms.MessageBox]::Show(("比較サマリーの再出力中にエラーが発生しました:`n`n" + $_.Exception.Message), '性能試験メトリクス レポート - エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
        }
        throw
    } finally {
        Complete-ReportProgress '' $false
    }
    if ($script:SummaryCancelled) {
        Write-Info 'キャンセルされたため終了します。'
        return
    }
    if ($Open) { foreach ($c in $script:Created) { Invoke-Item -LiteralPath $c } }
    if ($InteractiveMode -and $script:WinFormsReady -and $script:Created.Count -gt 0) {
        $finalOutDir = Split-Path -Parent $script:Created[0]
        $doneMsg = ("比較サマリーの再出力が完了しました。`n`n作成ファイル数: {0} 件`n出力先: {1}`n`n出力先フォルダを開きますか？" -f $script:Created.Count, $finalOutDir)
        $openAns = [System.Windows.Forms.MessageBox]::Show($doneMsg, '性能試験メトリクス レポート - 完了', [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Information)
        if ($openAns -eq [System.Windows.Forms.DialogResult]::Yes -and (Test-Path -LiteralPath $finalOutDir -PathType Container)) {
            Invoke-Item -LiteralPath $finalOutDir
        }
    }
    Write-Info ("比較サマリーの再出力が完了しました（{0:N1} 秒）" -f $totalSw.Elapsed.TotalSeconds)
    return
}

$InputPaths = @()
$InputLabels = @()
if ($InteractiveMode) {
    $initState = New-InteractiveInitialState $BootBoundParams $SvcSel $LatestPerService $MaxRows ([bool]$NoItemGuide) ([bool]$NoRecommendedMetrics) $From $To $ChartTimeUnit $NoTxSeparatePool
    $effOutPreview = $OutputPath
    if (-not [IO.Path]::IsPathRooted($effOutPreview)) { $effOutPreview = Join-Path (Get-Location).ProviderPath $effOutPreview }
    $wiz = Show-InteractiveWizard $DefaultInputDir $effOutPreview $initState ([bool]$UseRecordedTime)
    if ($null -eq $wiz) {
        Write-Info 'キャンセルされたか、対象 zip が無いため終了します。'
        return
    }
    $InputPaths = @($wiz.SelectedZips | ForEach-Object { $_.Path })
    $baseNameCnt = @{}
    foreach ($sz in $wiz.SelectedZips) {
        if ($baseNameCnt.ContainsKey($sz.FileName)) { $baseNameCnt[$sz.FileName]++ } else { $baseNameCnt[$sz.FileName] = 1 }
    }
    $InputLabels = @(foreach ($sz in $wiz.SelectedZips) { if ($baseNameCnt[$sz.FileName] -gt 1) { $sz.RelPath } else { $sz.FileName } })
    $InputPath = $(if ($wiz.SelectedZips.Count -eq 1) { $wiz.SelectedZips[0].Path } else { $DefaultInputDir + ' (' + ((@($wiz.SelectedZips | ForEach-Object { $_.RelPath })) -join ', ') + ')' })
    $SvcSel = @($wiz.Options.Service)
    $LatestPerService = [int]$wiz.Options.LatestPerService
    $MaxRows = [int]$wiz.Options.MaxRows
    $NoItemGuide = [switch]([bool]$wiz.Options.NoItemGuide)
    $NoRecommendedMetrics = [switch]([bool]$wiz.Options.NoRecommendedMetrics)
    $From = [string]$wiz.Options.From
    $To = [string]$wiz.Options.To
    $ChartTimeUnit = [string]$wiz.Options.ChartTimeUnit
    $NoTxSeparatePool = [string]$wiz.Options.NoTxSeparatePool

    Write-Info ('選択した zip: ' + ((@($wiz.SelectedZips | ForEach-Object { $_.RelPath })) -join ', '))
    Write-Info ('出力先: ' + $effOutPreview)
    Write-Info ('設定: -LatestPerService ' + $LatestPerService +
        ' / -Service ' + $(if ($SvcSel.Count -gt 0) { $SvcSel -join ',' } else { '(すべて)' }) +
        ' / -MaxRows ' + $MaxRows +
        ' / 項目説明書 ' + $(if ($NoItemGuide) { '作成しない' } else { '作成する' }) +
        ' / 追加推奨メトリクス ' + $(if ($NoRecommendedMetrics) { '出力しない' } else { '出力する' }) +
        $(if ($From -ne '' -or $To -ne '') { ' / 期間 ' + (Get-RangeArgText) } else { ' / 期間 全期間' }) +
        ' / グラフ時間軸 ' + (Get-ChartTimeUnitLabel $ChartTimeUnit) + ' / no-tx-separate-pool ' + $NoTxSeparatePool)
} else {
    $InputPaths = @($InputPath)
}
$script:ChartTimeUnitEff = $ChartTimeUnit

$totalSw = [Diagnostics.Stopwatch]::StartNew()
try {
    Reset-ReportProgress
    Update-ReportProgress 0 'レポート出力処理を開始します' '入力データを展開・検索しています...' $true
    $cands = Resolve-PerfInputs $InputPaths $InputLabels
    # mid/ ごとコピーすると current (最後に起動したタスクへのリンク) 経由で同じ perf/ が 2 回見つかるため、
    # 同じコンテナ・サービス・LOG_ID のものは 1 回だけ処理する
    # (current を通らないもの → アーカイブから展開したものよりディスク上のもの → パスの順で優先)
    $cands = @($cands | Sort-Object -Property @{ Expression = { $_.Dir -match '[\\/]current[\\/]' } }, @{ Expression = { $_.Extracted } }, @{ Expression = { $_.Label } })
    $all = New-Object System.Collections.Generic.List[object]; $seen = @{}
    foreach ($cand in $cands) {
        $who = Get-Who (Read-Meta $cand.Dir) $cand.Dir $cand.Label
        $dk = $(if ($who.PSObject.Properties['DedupKey']) { $who.DedupKey } else { $who.Key })
        if ($seen.ContainsKey($dk)) { Write-Info "同じタスクの perf/ が重複しているため省略します: $($cand.Label)"; continue }
        $seen[$dk] = 1
        $all.Add([pscustomobject]@{ Dir = $cand.Dir; Label = $cand.Label; Who = $who })
    }
    if ($all.Count -gt 1) { Write-Info ("perf/ ディレクトリが {0} 個見つかりました" -f $all.Count) }
    # -Service: 指定した ECS サービスの perf/ だけを対象にする (ほかのサービス・サービスの分からないものは作成しない)
    if ($SvcSel.Count -gt 0) {
        $kept = New-Object System.Collections.Generic.List[object]; $skipSvc = [ordered]@{}
        foreach ($svItem in $all) {
            if ($SvcSel -contains $svItem.Who.Svc) { $kept.Add($svItem); continue }
            $svName = Svc-Name $svItem.Who.Svc
            if ($skipSvc.Contains($svName)) { $skipSvc[$svName] = $skipSvc[$svName] + 1 } else { $skipSvc[$svName] = 1 }
        }
        $skipTx = @(foreach ($svName in $skipSvc.Keys) { $svName + ' ' + $skipSvc[$svName] + ' 個' }) -join '・'
        if ($kept.Count -eq 0) { throw ("指定した ECS サービス (-Service {0}) の perf/ がありません。見つかったサービス: {1}" -f ($SvcSel -join ','), $(if ($skipTx -ne '') { $skipTx } else { 'なし' })) }
        Write-Info ("指定した ECS サービスだけを作成します (-Service {0}): {1} 個中 {2} 個が対象{3}" -f ($SvcSel -join ','), $all.Count, $kept.Count, $(if ($skipTx -ne '') { '。対象外: ' + $skipTx } else { '' }))
        $all = $kept
    }
    $todo = Select-Latest $all $LatestPerService
    $multi = ($todo.Count -gt 1)
    if ($multi) { Write-Info ("{0} 個のブックを 1 つずつ作成します" -f $todo.Count) }
    $progPlan = Get-ReportProgressPlan $todo.Count ($todo.Count -ge 2) (-not [bool]$NoItemGuide)
    Update-ReportProgress ([Math]::Max(1.0, $progPlan.PrepEnd - 1.0)) '対象タスクを確定しました' ("出力対象: {0} 件" -f $todo.Count) $true
    $explicitFile = -not $multi -and $OutputPath.EndsWith('.xlsx', [StringComparison]::OrdinalIgnoreCase)
    if ($multi -and $OutputPath.EndsWith('.xlsx', [StringComparison]::OrdinalIgnoreCase)) {
        # .xlsx のファイル名は perf/ が 1 つのときだけ使える。複数のときは、そのパスを出力先のフォルダーとして使う (その旨を警告で知らせる)
        Write-Warning ("-OutputPath に .xlsx のファイル名を指定しましたが、作成するブックが {0} 個あるため、このパスを出力先のフォルダーとして使います: {1}" -f $todo.Count, $OutputPath)
    }
    $outputFull = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    $outputRoot = $(if ($explicitFile) { Split-Path -Parent $outputFull } else { $outputFull })
    $usedNames = @{}
    for ($ti = 0; $ti -lt $todo.Count; $ti++) {
        $item = $todo[$ti]
        $d = $item.Dir; $who = $item.Who
        # 同じファイル名になるとき (通常は LOG_ID で分かれる) は _2、_3 … を付ける
        $fname = $who.FileName; $no = 2
        while ($usedNames.ContainsKey($fname)) { $fname = [IO.Path]::GetFileNameWithoutExtension($who.FileName) + '_' + $no + '.xlsx'; $no++ }
        $usedNames[$fname] = 1
        $taskDir = $outputRoot
        if ($explicitFile) {
            $out = $outputFull
        } else {
            if ($TaskFolders.ContainsKey($who.Svc) -and $who.Comp -in @('front', 'back')) {
                $taskDir = Join-Path $outputRoot ($TaskFolders[$who.Svc] + '-' + (Comp-Short $who.Comp))
            }
            $out = Join-Path $taskDir $fname
        }
        $taskStartPct = $progPlan.PrepEnd + ($progPlan.TaskSpan * [double]$ti)
        $taskEndPct = $progPlan.PrepEnd + ($progPlan.TaskSpan * [double]($ti + 1))
        $taskDesc = $(if ($who.Label -ne '') { $who.Label } else { '－' }) + ' (' + $who.LogId + ')'
        $script:ProgressTaskIndex = $ti + 1
        $script:ProgressTaskTotal = $todo.Count
        $script:ProgressTaskBase = $taskStartPct
        $script:ProgressTaskSpan = $progPlan.TaskSpan
        $script:ProgressTaskLabel = $taskDesc
        Update-ReportProgress $taskStartPct ("レポート出力処理中 ({0}/{1})" -f ($ti + 1), $todo.Count) $taskDesc $true
        $timeInfo = $(if ($null -ne $who.Start -and $null -ne $who.End) {
                $who.Start.ToString('yyyy/MM/dd HH:mm:ss', $Inv) + ' ～ ' + $who.End.ToString('yyyy/MM/dd HH:mm:ss', $Inv) + ' ' + $who.StartSrc
            } elseif ($null -ne $who.Start) {
                $who.Start.ToString('yyyy/MM/dd HH:mm:ss', $Inv) + ' ' + $who.StartSrc
            } else { '不明' })
        Write-Info ("対象: {0}  (LOG_ID {1}、日時 {2})" -f $(if ($who.Label -ne '') { $who.Label } else { '－' }), $who.LogId, $timeInfo)
        if ($null -eq $who.Start -and $null -eq $who.End) { Write-Warning ("日時が分からないため、ファイル名に日時を入れません (cpu_sched.csv・perf_meta.csv): {0}" -f $item.Label) }
        $prevCreatedCnt = $script:Created.Count
        $taskFailed = $false
        try {
            [void][IO.Directory]::CreateDirectory($taskDir)
            Build-Report $d $out $who
        } catch {
            # 複数作るときは、1 つ失敗しても残りを作る (最後に失敗したものを示して終了コード 1)
            if (-not $multi) { throw }
            $taskFailed = $true
            $failedList.Add($item.Label)
            Write-Warning ("ブックを作成できませんでした: {0} ({1})" -f $item.Label, $_.Exception.Message)
        }
        $script:ProgressTaskSpan = 0.0
        $doneSt = $(if ($taskFailed) { "レポート出力失敗 ({0}/{1})" -f ($ti + 1), $todo.Count } elseif ($script:Created.Count -eq $prevCreatedCnt) { "対象データなし・スキップ ({0}/{1})" -f ($ti + 1), $todo.Count } else { "レポート出力完了 ({0}/{1})" -f ($ti + 1), $todo.Count })
        Update-ReportProgress $taskEndPct $doneSt $taskDesc ($taskFailed -or ($script:Created.Count -eq $prevCreatedCnt))
    }
    # 比較サマリー (別ブック): タスクのブックを 2 つ以上作成したとき、ECS サービス内のタスク間・サービス間の比較をまとめる
    if ($script:Digests.Count -ge 2) {
        Update-ReportProgress $progPlan.CmpStart '比較サマリーを作成中' ("タスク {0} 個" -f $script:Digests.Count) $true
        $cmpDir = Join-Path $outputRoot $SummaryFolder
        $cmpBase = Get-CmpFileName $script:Digests; $fname = $cmpBase; $no = 2
        while ($usedNames.ContainsKey($fname)) { $fname = [IO.Path]::GetFileNameWithoutExtension($cmpBase) + '_' + $no + '.xlsx'; $no++ }
        $usedNames[$fname] = 1
        $done = @{}; foreach ($dg in $script:Digests) { $done[$dg.Who.Key] = 1 }
        $missing = [string[]]@($todo | Where-Object { -not $done.ContainsKey($_.Who.Key) } | ForEach-Object { $_.Label })
        try {
            Write-CmpBook $script:Digests (Join-Path $cmpDir $fname) $missing
        } catch {
            $failedList.Add('比較サマリー')
            Write-Warning ("比較サマリーを作成できませんでした: {0}" -f $_.Exception.Message)
        }
        Update-ReportProgress $progPlan.CmpEnd '比較サマリーの作成を完了しました' '' $false
    }
    # 項目説明書 (別ブック): この実行で作成したブックに実際に出力したシート・列・グラフ・セクションの説明。
    # 出力先の直下に、比較サマリーと同じ規則の名前 (perf_item_guide_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx) で作る
    if (-not $NoItemGuide -and $script:GuideMans.Count -gt 0) {
        Update-ReportProgress $progPlan.GuideStart '項目説明書を作成中' ("ブック {0} 個" -f $script:GuideMans.Count) $true
        $guideBase = Get-CmpFileName $script:Digests 'perf_item_guide'; $fname = $guideBase; $no = 2
        while ($usedNames.ContainsKey($fname)) { $fname = [IO.Path]::GetFileNameWithoutExtension($guideBase) + '_' + $no + '.xlsx'; $no++ }
        $usedNames[$fname] = 1
        try {
            Write-GuideBook $script:GuideMans $script:CmpBookInfo (Join-Path $outputRoot $fname)
        } catch {
            $failedList.Add('項目説明書')
            Write-Warning ("項目説明書を作成できませんでした: {0}" -f $_.Exception.Message)
        }
    }
    if ($multi) { Write-Info ("完了: {0} 個のブックを作成しました{1}" -f $script:Created.Count, $(if ($failedList.Count -gt 0) { '。' + $failedList.Count + ' 個は作成できませんでした' } else { '' })) }
    $finMsg = $(if ($script:Created.Count -gt 0) {
            "レポート出力処理が完了しました（作成: {0} 件{1}、所要時間: {2:N1} 秒）" -f $script:Created.Count, $(if ($failedList.Count -gt 0) { ' / 失敗: ' + $failedList.Count + ' 件' } else { '' }), $totalSw.Elapsed.TotalSeconds
        } else {
            "レポート出力処理を終了しました（作成ファイルなし、所要時間: {0:N1} 秒）" -f $totalSw.Elapsed.TotalSeconds
        })
    Complete-ReportProgress $finMsg $true
} catch {
    Complete-ReportProgress '' $false
    if ($InteractiveMode -and $script:WinFormsReady) {
        [System.Windows.Forms.MessageBox]::Show(("レポート作成中にエラーが発生しました:`n`n" + $_.Exception.Message), '性能試験メトリクス レポート - エラー', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
    }
    throw
} finally {
    Complete-ReportProgress '' $false
    foreach ($t in $TempDirs) { Remove-Item -LiteralPath $t -Recurse -Force -ErrorAction SilentlyContinue }
}
if ($Open) { foreach ($c in $script:Created) { Invoke-Item -LiteralPath $c } }
if ($InteractiveMode -and $script:WinFormsReady) {
    $finalOutDir = $outputRoot
    if ($script:Created.Count -gt 0) {
        $failNote = $(if ($failedList.Count -gt 0) { "`n※ 作成できなかったブック: " + $failedList.Count + " 件" } else { '' })
        $doneMsg = ("レポートの作成が完了しました。`n`n作成ファイル数: {0} 件{1}`n出力先: {2}`n`n出力先フォルダを開きますか？" -f $script:Created.Count, $failNote, $finalOutDir)
        $openAns = [System.Windows.Forms.MessageBox]::Show($doneMsg, '性能試験メトリクス レポート - 完了', [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Information)
        if ($openAns -eq [System.Windows.Forms.DialogResult]::Yes -and (Test-Path -LiteralPath $finalOutDir -PathType Container)) {
            Invoke-Item -LiteralPath $finalOutDir
        }
    } else {
        [System.Windows.Forms.MessageBox]::Show("指定した条件（時刻範囲など）に一致するデータが無かったため、レポートは作成されませんでした。", '性能試験メトリクス レポート', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning) | Out-Null
    }
}
if ($failedList.Count -gt 0) { throw ("{0} 個のブックを作成できませんでした: {1}" -f $failedList.Count, ($failedList -join ' / ')) }
PERFRPT-MAIN#>
