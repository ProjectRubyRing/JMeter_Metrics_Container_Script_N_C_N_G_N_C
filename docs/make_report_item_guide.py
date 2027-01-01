"""Build the item guide of the Excel report (docs/report_item_guide.xlsx) and its Base64 text
(docs/report_item_guide_base64.txt) from report/New-PerfMetricsReport.ps1.

The columns of the data sheets (C <id> <category> <label> <source> <format> <width> <calc> ...), the highlight
rules (Add-CF), the sheet descriptions ($SheetDesc) and the judgement tables of the legend ($LegendText) are read
from the report script, so the guide follows the report. The explanation of each column is in DESC below; a column
without one is reported on stderr (exit code 1 with --strict) and gets a generic text.

Style: Meiryo UI, text dark gray #333333, accent midnight navy #1A2B4C, warnings / cautions burgundy #800020,
gray (monotone) fills and borders.

The Base64 text is the .xlsx file in Base64 (76 characters per line) so that it can be copied with the copy button of
GitHub and turned back into the .xlsx, e.g. in Windows PowerShell after copying:
    [IO.File]::WriteAllBytes((Join-Path $PWD 'report_item_guide.xlsx'), [Convert]::FromBase64String((Get-Clipboard -Raw)))

usage: python docs/make_report_item_guide.py [--out docs/report_item_guide.xlsx] [--strict]
"""
import argparse
import base64
import datetime
import hashlib
import math
import os
import re
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.worksheet.properties import PageSetupProperties

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPORT = os.path.join(ROOT, 'report', 'New-PerfMetricsReport.ps1')
DEFAULT_OUT = os.path.join(ROOT, 'docs', 'report_item_guide.xlsx')

FONT_NAME = 'Meiryo UI'
TEXT = '333333'        # 文字色 (濃いグレー)
ACCENT = '1A2B4C'      # アクセント (ミッドナイトネイビー)
WARN = '800020'        # 警告・注意 (バーガンディ)
WHITE = 'FFFFFF'
FILL_ZEBRA = 'F2F2F2'  # 交互の行・補足の塗り (モノトーン)
FILL_BAND = 'E4E4E4'   # 表の中の区切り
LINE = 'BFBFBF'

# ------------------------------------------------------------------------------------------------
# 説明 (シート名 -> 列 ID -> 説明)。列 ID・分類・見出し・元の列名・計算はレポートのスクリプトから読む
# ------------------------------------------------------------------------------------------------
T_DESC = '取得した日時。既定はレポートを作成した PC のタイムゾーンで表示します (-UseRecordedTime でコンテナで記録した時刻)。グラフの時間軸です。'
DESC = {
    '①DB接続プール': {
        'name': 'データソースの名前 (jboss-cli の data-source / xa-data-source)。',
        'type': 'ds = 通常のデータソース、xa = XA データソース (2 フェーズコミット)。',
        'in': '取得した瞬間に、アプリが借りて使っていた接続の数。',
        'ac': '計測時点でプールにある物理接続の数 (使用中 + アイドル)。',
        'id': '計測時点で使われず、プールで待機している物理接続の数。',
        'av': '計測時点の AvailableCount の CSV 値。既定の IronJacamar 実装では、統計のプール上限と使用中の差です。物理接続のアイドル数は IdleCount で読みます。',
        'mx': 'max-pool-size の設定値。XA を分ける場合は 1 サブプールの設定上限です。未設定は既定値 20。',
        'us': '使用中 ÷ max-pool-size の設定値。XA を分けた場合の合計上限に対する使用率は「サブプール考慮」欄で読みます。',
        'spn': '上限の計算に使うプール数。XA の no-tx-separate-pool=true は、トランザクションに参加する接続用と参加しない接続用で 2。それ以外は 1。',
        'spmx': 'max-pool-size × プール数。両サブプールが設定上限まで物理接続を保管した場合の合計です。',
        'spav': '合計上限 − 計測時点の使用中 (下限 0)。容量の比較用の推定値です。サブプール別の空き枠や、同時に貸し出せる数はこの計算から分かりません。',
        'spus': '計測時点の使用中 ÷ 合計上限。低い値でも、サブプールや同時貸出の上限により待ちが発生することがあります。',
        'wd': '前回の有効な計測から今回までに接続取得を待ったリクエストの件数 (Δ WaitCount)。',
        'fd': '取得タイムアウト (blocking-timeout-wait-millis) まで待っても接続を取れなかった回数。アプリでは例外 (IJ000453 など) になります。',
        'bw': '区間に空き接続を待った時間の合計 ÷ 経過時間 (2.0 = 平均して 2 スレッドが待っていた)。',
        'uc': '区間に接続を使っていた時間の合計 ÷ 経過時間 (区間の平均の同時使用数)。必要な接続数の計算に使います。',
        'gt': '区間に接続の取得 (待ちを含む) にかかった時間の合計。',
        'wc': '接続取得を待ったリクエストの件数 (統計の有効化またはリセットからの累計)。選択した計測期間の待ちを読む場合は「待ち発生（件）」を使います。',
        'fc': '統計の有効化からの取得失敗の回数 (累計)。',
        'mw': '同時に待っていたスレッドの最大 (累計)。',
        'mu': '同時に使われた接続の最大 (取得の合間を含む、累計)。',
        'ag': '接続の取得にかかった平均時間 (統計の有効化からの平均)。',
        'mg': '接続の取得にかかった最大時間。',
        'ab': '空き接続を待った平均時間。',
        'mwt': '空き接続を待った最大時間。',
        'au': '1 回の取得で接続を使っていた (借りていた) 平均時間。長いほど多くの接続が必要になります。',
        'mut': '1 回の取得で接続を使っていた最大時間。極端に長いときはクローズ漏れ・長いトランザクションの疑い。',
        'mc': '物理接続の作成にかかった最大時間。',
        'cr': '区間に作成した物理接続の数。負荷の立ち上がりで多いときは最小プール・prefill を検討。',
        'de': '区間に破棄した物理接続の数。',
        'to': '区間にアイドルのため破棄した物理接続の数 (idle-timeout-minutes)。',
        'xc': '区間の XA のコミットの回数。',
        'xr': '区間の XA のロールバックの回数。',
        'xp': '区間の XA のプリペア (2 フェーズコミットの第 1 段階) の回数。',
        'xcm': 'XA のコミットにかかった最大時間 (累計)。',
        'mn': '最小プール (min-pool-size)。空欄は未設定 (= 0)。',
        'bt': '取得タイムアウト (blocking-timeout-wait-millis)。空欄は既定値 30000 ms。',
        'vom': '貸出の直前に接続を検証するか (validate-on-match)。JBoss EAP 6.4・7.0 の公式ドキュメントでは background-validation と同時に有効にしないよう明記されています。EAP 8.1 の設定ガイドの例も、どちらか一方だけを true にしています。',
        'bgv': '一定周期でプール内の接続を検証するか (background-validation)。JBoss EAP 6.4・7.0 の公式ドキュメントでは validate-on-match と同時に有効にしないよう明記されています。',
        'bgm': '定期検証の周期 (background-validation-millis、ミリ秒)。',
        'idle': '使われない物理接続をプールに残す時間 (idle-timeout-minutes、分)。途中のプロキシの無通信タイムアウト時間より長いと、プール内の接続が先に切られることがあります。プロキシ側のタイムアウト設定値はこの列には記録されません。',
        'uff': '検証に失敗した接続を、待たずに捨てるか (use-fast-fail)。false のときは取得タイムアウトまで待つことがあります。',
        'nsp': 'トランザクションに参加しない接続を別プールにするか (no-tx-separate-pool)。true の XA では、max-pool-size がサブプールごとに適用されます。statistics=pool はこの内訳を分けません。',
        'jn': 'JNDI 名 (アプリが接続を探す名前)。',
        'se': 'プールの統計の有効 / 無効 (statistics-enabled)。false のときは使用数・待ちが 0 のままです。',
    },
    '①HTTP': {
        'l': 'Undertow のサーバー / リスナーの種類 (http・https・ajp) / リスナー名。',
        'rq': '区間に処理したリクエストの数。',
        'rps': '1 秒あたりのリクエスト数 (スループット)。',
        'er': '区間のエラー (Undertow が返した HTTP 500 応答、error-count。502/503/504 や LB 応答は含まない) の数。',
        'erp': '同じ区間の HTTP 500 応答数 ÷ リクエスト数。累計値のリセットをまたぐ区間や、両方の増分を確認できない区間は空欄です。',
        'avg': '区間の 1 リクエストあたりの平均処理時間。リスナーの record-request-start-time=true のときだけ値が入ります。',
        'max': '最大の処理時間 (統計の有効化から)。record-request-start-time=true のときだけ値が入ります。',
        'tot': 'リクエスト数の累計。',
        'etot': 'エラー数の累計。',
        'st': 'Undertow の統計の有効 / 無効 (statistics-enabled)。',
        'rr': '処理時間の記録 (record-request-start-time) の有効 / 無効。',
    },
    '①セッション': {
        'dep': 'デプロイメント (war・ear) の名前。',
        'ctx': 'コンテキストルート (URL のパス)。',
        'act': 'アクティブな HTTP セッションの数。',
        'hi': '同時セッション数の最大値 (累計)。',
        'mx': 'セッション数の上限 (max-active-sessions)。-1 は無制限。',
        'cr': '区間に作成したセッションの数。',
        'crs': '1 秒あたりのセッションの作成数。リクエスト数に近い場合は、リクエストごとに新規セッションが作成されている可能性があります。',
        'ex': '区間に期限切れになったセッションの数。',
        'rj': '区間に上限を超えて拒否したセッションの数。',
        'avg': '期限切れになったセッションの平均生存時間 (秒)。',
        'max': '期限切れになったセッションの最大生存時間 (秒)。',
        'ctot': 'セッションの作成の累計。',
    },
    '①スレッドプール': {
        'ty': 'ejb3 = EJB のスレッドプール、ee-executor = EE の管理エグゼキューター、ee-scheduled = EE のスケジュールエグゼキューター。',
        'pl': 'スレッドプールの名前。',
        'ac': 'タスクを実行しているスレッドの数。',
        'cu': 'プールにある (作成済みの) スレッドの数。',
        'lg': '同時スレッド数の最大値 (EJB = largest-thread-count、EE = max-thread-count)。',
        'mx': 'スレッド数の上限 (max-threads)。',
        'q': 'キューで実行を待っているタスクの数。',
        'hg': 'hung-task-threshold を超えて動き続けているスレッドの数 (EE だけ)。',
        'cp': '区間に完了したタスクの数。',
        'rj': '区間に拒否したタスクの数 (EJB だけ)。',
        'tk': '受け付けたタスクの累計。',
    },
    '①IOワーカー': {
        'wk': 'IO ワーカーの名前 (通常 default)。HTTP リクエストを処理するスレッドを持ちます。',
        'bt': 'HTTP リクエストを処理中のタスクスレッド (default task-N) の数。',
        'mp': 'タスクスレッドの上限 (max-pool-size。既定は JVM が認識した CPU 数 × 16)。',
        'tu': '使用中 ÷ 上限。上限に達するとリクエストはキューで待ちます。',
        'cp': 'タスクスレッドのコア数 (core-pool-size)。',
        'q': '処理を待っているリクエストの数 (キュー)。',
        'io': 'I/O スレッド (default I/O-N) の数。既定は CPU 数 × 2。',
        'cc': 'このワーカーの HTTP 接続の数。',
        'tmx': '設定の task-max-threads (空欄は既定値)。',
        'tcr': '設定の task-core-threads。',
        'ios': '設定の io-threads。',
    },
    '①トランザクション': {
        'n': '区間に開始したトランザクションの数。',
        'c': '区間にコミットしたトランザクションの数。',
        'tps': '1 秒あたりのコミット数。',
        'a': '区間に中断 (ロールバック) したトランザクションの数。',
        'to': '区間にタイムアウトしたトランザクションの数。',
        'ar': '区間にアプリの指示でロールバックした数。',
        'rr': '区間にリソース側 (DB など) の要因でロールバックした数。',
        'sr': '区間にシステム (Narayana) がロールバックした数。',
        'hs': '区間のヒューリスティック結果 (2 フェーズコミットでリソース間の結果が食い違った件数)。',
        'ns': '区間のネストしたトランザクションの数。',
        'inf': '実行中のトランザクションの数。',
        'act': '平均コミット時間 (統計の有効化からの平均。ナノ秒の値をミリ秒に換算)。',
        'tot': '開始したトランザクションの累計。',
        'se': 'トランザクションの統計の有効 / 無効。',
    },
    '①JVM（CLI）': {
        'ok': 'jboss-cli で値を取得できたか (1 = 成功、0 = 応答なし: 高負荷・長い GC 停止・停止中)。',
        'ms': 'jboss-cli の 1 回の取得にかかった時間。',
        'ss': 'サーバーの状態 (正規の値: starting / running / reload-required / restart-required / stopping)。',
        'sus': '一時停止の状態 (RUNNING / SUSPENDED)。',
        'ar': '同時に処理しているリクエストの数 (request-controller の active-requests)。',
        'rte': 'リトルの法則 (処理中のリクエスト数 = 毎秒のリクエスト × 平均応答時間) による、区間ごとのサーバーの中での平均応答時間の推定 (ミリ秒)。処理中のリクエスト ÷ 同じ時刻の全リスナーのリクエスト 毎秒 × 1000。負荷中 (リクエスト 毎秒が最大の 10% 以上) の区間だけ値が入ります。',
        'lt': 'JVM の Java スレッドの数。',
        'dt': 'デーモンスレッドの数。',
        'pt': 'JVM の起動からのスレッド数の最大。',
        'os': '同じ時刻の /proc/<pid>/status の Threads (JVM 内部のスレッドを含む)。',
        'st': '区間に開始したスレッドの数。多い場合はスレッドの生成と破棄が繰り返されています。',
        'cl': 'ロードされているクラスの数。',
        'clu': '区間にアンロードされたクラスの数。',
        'hu': 'ヒープの使用量。',
        'hc': 'ヒープの確保量 (committed)。',
        'hm': 'ヒープの上限 (-Xmx)。',
        'hi': 'ヒープの初期の大きさ (-Xms)。軽量版の perf-metrics.sh の heap_init_bytes 列があるときだけ (3.13.0)。',
        'hp': 'ヒープ使用 ÷ 上限。',
        'nu': 'ヒープ以外 (メタスペース・コードキャッシュなど) の使用量。',
        'nc': 'ヒープ以外の確保量。',
        'dbc': 'NIO のダイレクトバッファの個数。',
        'dbu': 'NIO のダイレクトバッファの使用量 (ヒープ外のメモリ)。',
        'mbc': 'NIO のマップドバッファの個数。',
        'mbu': 'NIO のマップドバッファの使用量。',
        'ap': 'JVM が認識した CPU 数 (availableProcessors。GC・JIT・Undertow のスレッド数の元になる)。',
        'la': 'OS のロードアベレージ (1 分)。',
    },
    '②ヒープ・GC（jstat）': {
        'up': 'JVM の起動からの経過秒。',
        'hu': 'ヒープの使用量の合計 (Eden + Survivor + Old)。',
        'hc': 'ヒープの容量の合計。',
        'eu': 'Eden (新しいオブジェクトを置く領域) の使用量。',
        'ec': 'Eden の容量。',
        'su': 'Survivor (Young GC を生き延びたオブジェクト) の使用量。',
        'sc': 'Survivor の容量。',
        'ou': 'Old (長く生きるオブジェクト) の使用量。',
        'oc': 'Old の容量。G1 は使用量に合わせて伸び縮みします。',
        'op': 'Old 使用 ÷ Old 容量 (G1 は容量が伸び縮みするため参考値)。',
        'opm': 'Old 使用 ÷ 最大ヒープ (最大ヒープが分かるときだけ)。G1 の Old の逼迫はこちらで見ます。',
        'mu': 'メタスペース (クラスの情報) の使用量。',
        'mc': 'メタスペースの容量。',
        'cu': '圧縮クラス空間 (Compressed Class Space) の使用量。',
        'yn': '区間の Young GC の回数。',
        'yt': '区間の Young GC の時間 (秒をミリ秒に換算)。',
        'ya': '区間の Young GC 1 回あたりの平均停止時間 (区間の Young GC の時間 ÷ 回数)。期間全体の平均停止は、サマリーの主要指標の備考 (期間の合計 ÷ 回数) にあります。',
        'fn': '区間の Full GC の回数。',
        'ft': '区間の Full GC の時間。',
        'cn': '区間の Concurrent GC の停止の回数 (jstat の CGC)。G1 では並行マーキングの中でアプリを止める Remark・Cleanup の回数で、1 回の並行マーキングで 2 回増えます (並行マーキングの回数ではありません)。',
        'ct': '区間の Concurrent GC の停止時間 (jstat の CGCT。G1 の Remark・Cleanup でアプリが止まった時間)。アプリと並行して動く時間は含みません (並行マーキングの所要時間は ②GC（JFR）の G1Old の「開始〜終了」)。',
        'gt': '区間の GC の時間の合計。',
        'gr': '区間の GC 時間 ÷ 経過時間 (アプリが止まっていた割合の目安)。経過時間は JVM の稼働秒 (uptime_s) の差です (GC 時間と同じ瞬間の値のため、1 秒単位の取得時刻の差より正確)。',
        'lc': '最後の GC の原因 (G1 Evacuation Pause・Allocation Failure・System.gc() など)。',
        'spn': '区間のセーフポイント (JVM が全スレッドを一時停止させるタイミング) の回数。',
        'spt': '区間のセーフポイントでの停止時間 (GC 以外の停止も含む)。',
        'sps': '区間のセーフポイントの同期待ち (全スレッドが止まるまで) の時間。',
        'spr': '区間のセーフポイント停止 ÷ 経過時間 (経過時間は JVM の稼働秒 uptime_s の差)。',
        'cmp': '区間に JIT でコンパイルしたメソッドの数。',
        'cmt': '区間の JIT コンパイルの時間。',
        'thr': 'ライブスレッドの数。',
        'cls': 'ロード済みのクラスの数。',
        'ucl': '区間にアンロードしたクラスの数。',
        'yc': 'Young GC の回数の累計。',
        'fc': 'Full GC の回数の累計。',
        'cc': 'Concurrent GC の停止 (G1 の Remark・Cleanup) の回数の累計。',
        'gc': 'GC の時間の累計 (秒)。',
    },
    '②ヒープ（jcmd）': {
        'gc': '使っている GC の種類 (G1・Parallel・Serial・ZGC など)。',
        'ht': 'ヒープの確保量 (total)。',
        'hu': 'ヒープの使用量。',
        'hcm': 'ヒープのコミット量 (ZGC などが出力)。',
        'hr': 'ヒープの予約量 (reserved)。',
        'rs': 'G1 のリージョン (区画) の大きさ。',
        'yr': 'Young に使っているリージョンの数 (G1 の young。Eden と Survivor の合計で、Survivor 数を含みます)。',
        'yk': 'Young に使っている量 (Eden + Survivor。Survivor の量を含みます)。',
        'sr': 'Survivor に使っているリージョンの数。',
        'sk': 'Survivor に使っている量。',
        'ygt': 'Young 世代の確保量 (Parallel・Serial)。',
        'ygu': 'Young 世代の使用量。',
        'ogt': 'Old 世代の確保量。',
        'ogu': 'Old 世代の使用量。',
        'mu': 'メタスペースの使用量。',
        'mc': 'メタスペースのコミット量。',
        'mr': 'メタスペースの予約量。',
        'cu': 'クラス空間 (メタスペースの一部) の使用量。',
        'cc': 'クラス空間のコミット量。',
        'cr': 'クラス空間の予約量。',
        'jm': 'jcmd GC.heap_info の応答時間。',
    },
    '②コードキャッシュ': {
        'sg': 'コードキャッシュのセグメント (profiled nmethods = 途中段階のコード、non-profiled nmethods = 最適化済みのコード、non-nmethods = JVM 内部のコード)。',
        'sz': 'セグメントの大きさ。',
        'us': '使用量。',
        'mu': '使用量の最大。',
        'fr': '空き。',
        'ur': '使用 ÷ サイズ。',
        'nm': 'コンパイル済みのメソッド (nmethod) の数。',
        'fc': 'コードキャッシュが満杯になった回数。満杯になると JIT コンパイルが止まり、処理が遅くなります。',
    },
    '②NMT': {
        'tr': 'JVM が予約したネイティブメモリの合計。',
        'tc': 'JVM が実際に確保 (コミット) したネイティブメモリの合計。',
    },
    '②スレッド状態': {
        'at': 'Java スレッドの合計。',
        'ar': 'RUNNABLE (実行中または CPU 待ち) のスレッド。',
        'ab': 'BLOCKED (synchronized のロックの取得待ち) のスレッド。',
        'aw': 'WAITING (別のスレッドの通知を待っている) のスレッド。',
        'atw': 'TIMED_WAITING (時間を区切って待っている) のスレッド。',
        'abz': 'スレッドプールで次の仕事を待っているスレッドを除いた数 (DB の応答待ち・ロックの取得待ちなど、処理の途中で待っているスレッドは含みます)。',
        'dbw': 'IronJacamar のプールで空き接続を待っているスレッド (DB 接続待ち)。',
    },
    '②GC（JFR）': {
        't': 'GC の開始日時 (JFR のイベントの時刻)。',
        'id': 'GC の通し番号 (gc_id)。',
        'nm': 'GC の種類 (G1New・G1Old・ParallelScavenge など)。',
        'cs': 'GC の原因 (G1 Evacuation Pause・Allocation Failure・System.gc()・Metadata GC Threshold・G1 Humongous Allocation など)。',
        'sp': 'アプリのスレッドが止まった時間の合計。',
        'lp': '1 回の停止の最大。',
        'du': 'GC の開始から終了まで (G1 の並行マーキングなど、アプリと並行して動く時間を含む)。',
        'hb': 'GC の前のヒープの使用量。',
        'ha': 'GC の後のヒープの使用量。期間の後半の最小値がライブデータ量 (最大ヒープを決める基準) の目安です。',
        'hf': 'GC で回収した量。',
        'hc': 'ヒープの確保量。',
        'mh': '最大ヒープ (グラフの基準線。最大ヒープが分かるときだけ)。',
        'jsm': 'JVM の起動時刻 (UNIX エポックミリ秒、jdk.JVMInformation の jvmStartTime。JVM 再起動時の GC 番号衝突・割り当て速度の誤結合を防ぐ識別子)。',
    },
    '②JVM統計（JFR）': {
        'ju': 'JVM プロセスの CPU 使用率 (user。この JVM が見ている CPU 全体を 100%)。',
        'js': 'JVM プロセスの CPU 使用率 (system)。',
        'jt': 'JVM プロセスの CPU 使用率 (user + system)。',
        'mt': 'マシン全体の CPU 使用率。',
        'ta': 'アクティブなスレッドの数。',
        'td': 'デーモンスレッドの数。',
        'tp': 'スレッド数の最大。',
        'tst': '区間に開始したスレッドの数。',
        'cl': 'ロードされているクラスの数 (ロード - アンロード)。',
        'cld': '区間にロードしたクラスの数。',
        'cmp': '区間の JIT コンパイルの数。',
        'osr': '区間の OSR コンパイル (ループの途中でコンパイル済みのコードに切り替える) の数。',
        'bo': '区間のコンパイルの中止 (bailout) の数。',
        'inv': '区間の最適化の取り消し (無効化) の数。',
        'ctm': '区間の JIT コンパイルの時間。',
        'ccf': 'コードキャッシュの空き。',
        'ccu': 'コードキャッシュが満杯になった回数。',
        'ex': '区間に作られた例外 (Throwable) の数。スタックトレースの作成は重い処理です。',
        'exs': '1 秒あたりの例外の数。',
        'cs': 'OS 全体の 1 秒あたりのコンテキストスイッチの回数。',
        'rss': 'JVM プロセスが実際に使っている物理メモリ (RSS)。',
        'rsp': 'RSS の最大。',
        'dbc': 'ダイレクトバッファの個数。',
        'dbu': 'ダイレクトバッファの使用量。',
        'nr': 'NMT の予約量の合計 (NMT が有効なときだけ)。',
        'nc': 'NMT のコミット量の合計 (NMT が有効なときだけ)。',
        'ths': '区間に cgroup の CPU 上限で止められた回数 (コンテナとして CPU の上限があるときだけ)。',
        'tms': '区間に cgroup の CPU 上限で止められた時間。',
    },
    '③top概要': {
        'l1': 'ロードアベレージ 1 分 (実行中・実行待ちのプロセス数の平均)。CPU 数より大きいと CPU の待ちがあります。',
        'l5': 'ロードアベレージ 5 分。',
        'l15': 'ロードアベレージ 15 分。',
        'tt': 'プロセス (タスク) の数。',
        'tr': '実行中のプロセスの数。',
        'ts': 'スリープ中のプロセスの数。',
        'tz': 'ゾンビ (終了したが回収されていない) プロセスの数。',
        'us': 'ユーザー空間 (アプリ) の CPU 時間の割合 (VM の全 CPU = 100%)。',
        'sy': 'カーネルの CPU 時間の割合。',
        'ni': 'nice 値を変えたプロセスの CPU 時間の割合。',
        'id': 'アイドルの割合。',
        'wa': 'I/O 待ちの割合。',
        'hi': 'ハードウェア割り込みの割合。',
        'si': 'ソフトウェア割り込みの割合。',
        'st': 'steal (ほかの VM に CPU を取られた時間) の割合。',
        'pj': 'JBoss の JVM の %CPU (1 コア = 100%)。',
        'pc': '収集処理 (jboss-cli・jstat・jcmd・perf-metrics) の %CPU の合計 (このレポートのための収集の負荷)。',
        'po': 'その他のプロセスの %CPU の合計。',
        't1': '時刻がいちばん近い「③topスレッド」(os_top_threads.csv) の取得のうち、最も CPU% が高かった 1 スレッドの値 (1 コア = 100%)。概要とスレッドは別の top で取得するため、時刻が 1〜数秒ずれます。取得間隔の半分より離れているときは空欄です。',
        'tsum': '時刻がいちばん近い「③topスレッド」(os_top_threads.csv) の取得に記録された、上位スレッドの CPU% の合計 (1 コア = 100%)。',
        'mt': 'VM 全体のメモリ (参考。Container Insights で確認できます)。',
        'mu': 'VM 全体の使用メモリ (参考)。',
        'ma': 'VM 全体の利用可能なメモリ (参考)。',
        'swu': 'スワップの使用量 (参考)。',
    },
    '③topプロセス': {
        'pid': 'プロセス ID。',
        'rl': '役割 (jboss = JBoss の JVM、jboss-cli・jstat・jcmd・perf-metrics = 収集処理、standalone.sh = 起動スクリプト、other = その他)。',
        'us': '実行ユーザー。',
        'st': 'プロセスの状態 (R = 実行中、S = スリープ、D = ディスク待ち、Z = ゾンビ)。',
        'pr': 'スケジューリングの優先度。',
        'ni': 'nice 値。',
        'cpu': '取得間隔の平均の CPU 使用率 (1 コア = 100%)。',
        'mem': 'メモリ使用率。',
        'res': '物理メモリの使用量 (RES)。',
        'shr': '共有メモリ (SHR)。',
        'virt': '仮想メモリ (VIRT)。',
        'tm': '起動からの CPU 時間。',
        'cmd': 'コマンド。',
    },
    '③topスレッド': {
        'rk': 'CPU 使用率の順位。',
        'tid': 'スレッド ID。スレッドダンプの nid (16 進) と突き合わせられます。',
        'nm': 'スレッド名 (Linux の制限で 15 文字まで)。',
        'gp': 'スレッド名から分類した用途 (HTTP 処理・HTTP I/O・GC・JIT など)。',
        'st': 'スレッドの状態 (R・S・D)。',
        'cpu': 'スレッドの CPU 使用率 (1 コア = 100%)。',
        'tm': 'スレッドの CPU 時間。',
    },
    '③ps': {
        'pid': 'プロセス ID。',
        'ppid': '親プロセスの ID。',
        'rl': '役割 (③topプロセス と同じ分類)。',
        'us': '実行ユーザー。',
        'st': 'プロセスの状態 (STAT)。',
        'nl': 'スレッド数 (NLWP)。',
        'rss': '物理メモリの使用量 (RSS)。',
        'vsz': '仮想メモリ (VSZ)。',
        'pc': 'ps の %CPU (起動からの平均。今の負荷は ③topプロセス を見ます)。',
        'pm': 'メモリ使用率。',
        'et': '起動からの経過秒。',
        'ct': '起動からの CPU 時間 (秒)。',
        'cmd': 'コマンドライン。',
    },
    '③JBossスレッド': {
        'at': 'JBoss の JVM のスレッドの数。',
        'ar': '実行中 (R) のスレッドの数。',
        'ad': 'ディスク待ち (D) のスレッドの数。',
        'ac': 'JBoss が区間に使った CPU 時間 ÷ 経過時間 (1.0 = 1 コアを使い切り)。',
        'av': '1 秒あたりの非自発的なコンテキストスイッチ (実行中に CPU の実行権を奪われた回数)。多いと CPU 不足です。',
    },
    '③FD・TCP': {
        'pid': 'JBoss の PID。',
        'th': 'JBoss のスレッドの数。',
        'fd': '開いているファイル記述子の数 (ソケットを含む)。',
        'fl': 'ファイル記述子の上限 (ulimit -n)。',
        'fr': '使用中 ÷ 上限。',
        'te': '確立 (ESTABLISHED) した TCP 接続の数。',
        'ti': '確立した接続のうち、JBoss が待ち受けているポートへの接続 (JMeter などから)。',
        'to': '確立した接続のうち、JBoss から外への接続 (DB など)。',
        'cw': 'CLOSE_WAIT (相手が切断したのに JBoss 側でまだ閉じていない) の接続の数。増え続けるならクローズ漏れ。',
        'li': '待ち受け (LISTEN) のソケットの数。',
        'ot': 'その他の状態の TCP ソケットの数。',
        'tsk': 'JBoss が持っている TCP ソケットの合計。',
        'tw': 'TIME_WAIT の接続の数 (紐づくプロセスが無いためタスク全体の数)。',
        'op': '送信側の接続の、相手のポートごとの数 (上位 5)。',
        'ip': '受信側の接続の、自分のポートごとの数 (上位 5)。',
        'rss': 'JBoss の物理メモリの使用量 (VmRSS、参考)。',
        'hwm': 'RSS の最大 (VmHWM、参考)。',
        'ra': 'RSS のうち匿名メモリ (ヒープなど)。',
        'rf': 'RSS のうちファイル (共有ライブラリ・jar など)。',
    },
    '③CPUスケジューリング': {
        'cpus': 'OS から見えるオンラインの CPU 数。',
        'jc': 'JBoss のプロセスが区間に使った CPU 時間 ÷ 経過時間 (コア)。',
        'ap': 'アプリのスレッド (HTTP 処理・HTTP I/O・EE・その他) の CPU (コア)。',
        'gc': 'GC スレッドの CPU (コア)。',
        'jit': 'JIT コンパイラーのスレッドの CPU (コア)。',
        'sh': 'タスク定義から求めたこのコンテナの CPU の取り分 (vCPU。グラフの基準線)。cpu_env.csv、無ければ perf_meta.csv・collector.log から求めたときだけ。',
        'jv': 'JVM が前提にしている CPU の数 (グラフの基準線。分かるときだけ)。',
        'jcr': 'JBoss の CPU 使用量 (合計、コア) ÷ 取り分 (vCPU) × 100。100% が取り分ちょうど (取り分が分かる場合のみ)。',
        'jr': 'JBoss のスレッドのうち実行中 (R) の数。',
        'pr': 'VM 全体の実行可能なスレッドの数 (CPU を使っている・待っている)。CPU 数を超えると CPU の待ちがあります。',
        'pb': 'VM 全体の I/O 待ち (D) のスレッドの数。',
        'l1': 'ロードアベレージ (1 分)。',
        'cu': 'user の割合 (VM の全 CPU = 100%)。',
        'cn': 'nice の割合。',
        'cs': 'system の割合。',
        'cw': 'iowait の割合。',
        'ci': 'irq の割合。',
        'csi': 'softirq の割合。',
        'cst': 'steal (ほかの VM に CPU を取られた時間) の割合。',
        'cid': 'idle の割合。',
        'ctx': 'OS 全体の 1 秒あたりのコンテキストスイッチの回数。',
        'ps': 'PSI some avg10: 直近 10 秒に、一部のタスクが CPU を待った時間の割合 (空欄 = この環境では取得できない)。',
        'pf': 'PSI full avg10: 直近 10 秒に、すべてのタスクが CPU を待った時間の割合。',
        'pm': '区間に CPU を待った時間 (PSI some の増分)。',
        'cp': '区間の cgroup の CPU の周期 (CFS period) の数。',
        'ct': '区間に CPU の上限で止められた周期の数。',
        'ctm': '区間に CPU の上限で止められた時間。',
        'pid': 'JBoss の JVM のプロセス ID。途中で変わったときは JBoss が再起動しています。軽量版の perf-metrics.sh の jboss_pid 列があるときだけ (3.13.0)。',
        'cgv': 'cgroup の版 (1 / 2)。軽量版の perf-metrics.sh の列があるときだけ (下の 3 つも同じ、3.13.0)。',
        'cgq': 'cgroup の CPU のクォータ (μs)。空欄は CPU の上限なし。クォータ ÷ 周期 = 使える CPU の上限 (コア)。',
        'cgp': 'cgroup の CPU の周期 (μs)。',
        'cgs': 'CPU の配分の比率で、上限ではありません。cgroup v1 は cpu.shares (コンテナ定義の cpu と同じ値)、v2 は cpu.weight の値です。',
    },
    '収集ログ': {
        'tm': '行の先頭の日時 (コンテナの時刻のまま)。',
        'cp': 'ログを書いた収集 (start・cli・jstat・jcmd・top・ps・proc・stop・threaddump など)。',
        'lv': 'INFO = 情報、WARN = 一時的な失敗や設定の注意 (収集は続けています)、ERROR = エラー、RESULT = ④ の判定結果。',
        'ms': 'ログのメッセージ。行の形式が違う行は、行全体をそのまま載せます。',
    },
}
# 列の説明の補足 (レポートの版による変化・表示の条件など)
EXTRA = {
    ('収集ログ', 'tm'): '3.4.0: すべての行で空欄なら、この列は載せません。',
    ('収集ログ', 'cp'): '3.4.0: すべての行で空欄なら、この列は載せません。',
    ('収集ログ', 'lv'): '3.4.0: すべての行で空欄なら、この列は載せません (そのときは WARN / ERROR の件数を所見に出しません)。',
    ('収集ログ', 'ms'): '時刻・収集・レベルの列がすべて空欄のときは、この列だけを載せます (3.4.0)。',
}
# 用途 (スレッド名からの分類)
GROUPS = [
    ('http-task', 'HTTP 処理', 'HTTP リクエストを処理するスレッド (default task-N)'),
    ('http-io', 'HTTP I/O', 'HTTP の通信 (I/O) のスレッド (default I/O-N)'),
    ('ee-ejb', 'EE・EJB', 'EE の管理エグゼキューター・EJB のスレッド'),
    ('jboss', 'JBoss 内部', 'JBoss 内部のスレッド (MSC・管理・デプロイ・トランザクションの回復など)'),
    ('gc', 'GC', 'GC のスレッド'),
    ('jit', 'JIT', 'JIT コンパイラーのスレッド (C1・C2)'),
    ('jfr', 'JFR', 'JFR (Flight Recorder) のスレッド'),
    ('vm', 'JVM 内部', 'JVM 内部のスレッド (VM Thread・Service Thread など)'),
    ('jvm', 'JVM 内部', 'JVM 内部のスレッド (VM Thread・GC・Service Thread など。3.2.0 以降では JIT・JFR は別区分)'),
    ('other', 'その他', 'その他 (アプリが作ったスレッドなど)'),
]
GL = {g: (lb, d) for g, lb, d in GROUPS}


def dynamic_rows(sheet):
    """列が実行時に決まるシートの列 (分類・用途ごとの列)"""
    rows = []
    if sheet == '②NMT':
        rows.append(dict(id='n*', cat='コミット（MB、大きい順）', label='<分類> (Java Heap・Class・Thread・Code・GC・Internal など)', key='<分類>', fmt='dec1',
                         calc='<分類>.committed_kb × 1/1024 (KB → MB)',
                         desc='分類ごとのコミット量。最後の時刻のコミットが大きい順に並びます。Java Heap = ヒープ、Class = クラスの情報 (メタスペース)、Thread = スレッドのスタック、Code = JIT のコード、GC = GC の管理領域、Internal・Other = JVM 内部・ダイレクトバッファなど。'))
    elif sheet == '②スレッド状態':
        for g in ('http-task', 'http-io', 'ee-ejb', 'jboss', 'jit', 'jfr', 'jvm', 'other'):
            lb, d = GL[g]
            rows.append(dict(id=g + '.t', cat=lb, label='合計', key=g + '.total', fmt='int', calc='取得した値そのまま', desc=d + ' の数。'))
            rows.append(dict(id=g + '.b', cat=lb, label='処理中', key=g + '.busy', fmt='int', calc='取得した値そのまま', desc=d + ' のうち、処理中の数 (スレッドプールで次の仕事を待っているものを除く)。'))
            if g in ('http-task', 'ee-ejb'):
                rows.append(dict(id=g + '.k', cat=lb, label='ブロック', key=g + '.blocked', fmt='int', calc='取得した値そのまま', desc=d + ' のうち、ロック (synchronized) の取得待ちの数。'))
    elif sheet == '③JBossスレッド':
        names = [g for g, _, _ in GROUPS if g != 'jvm']
        for g in names:
            lb, d = GL[g]
            rows.append(dict(id=g + '.c', cat='CPU（コア、用途別）', label=lb, key=g + '.cpu_pct÷100', fmt='dec2', calc='%CPU × 1/100 (% → コア)', desc=d + ' が区間に使った CPU (コア)。'))
        for g in names:
            lb, d = GL[g]
            rows.append(dict(id=g + '.n', cat='スレッド数（用途別）', label=lb, key=g + '.threads', fmt='int', calc='取得した値そのまま', desc=d + ' の数。'))
        for g in ('http-task', 'gc'):
            lb, d = GL[g]
            rows.append(dict(id=g + '.v', cat='非自発的切替/秒（用途別）', label=lb, key=g + '.nonvol_ctxsw_per_sec', fmt='dec1', calc='取得した値そのまま',
                             desc=d + ' が実行中に CPU の実行権を奪われた回数 (毎秒)。'))
    return rows


# 列が条件で入る位置 (直前の列 ID)・式や Add-ValCol で書かれていて読み取れない列
INSERT = {
    '①JVM（CLI）': [('ar', dict(id='rte', cat='状態', label='平均応答時間 推定(ms)', key='処理中÷リクエスト 毎秒', fmt='dec1',
                                calc='リトルの法則: 処理中のリクエスト ÷ 全リスナーのリクエスト 毎秒 × 1000 (負荷中のみ)', cond=True))],
    '②ヒープ・GC（jstat）': [('op', dict(id='opm', cat='ヒープ（MB）', label='Old ÷ 最大ヒープ', key='OU÷<最大ヒープ>MB', fmt='pct', op='ratio', src='OU,<最大ヒープ>', f=None, dv=None, cond=True))],
    '③top概要': [
        ('po', dict(id='t1', cat='上位スレッド CPU（%、1 コア = 100）', label='1 位スレッド', key='os_top_threads max(cpu_pct)', fmt='dec1',
                    calc='時刻がいちばん近い os_top_threads.csv の取得の cpu_pct の最大値', cond=True)),
        ('t1', dict(id='tsum', cat='上位スレッド CPU（%、1 コア = 100）', label='上位合計', key='os_top_threads sum(cpu_pct)', fmt='dec1',
                    calc='時刻がいちばん近い os_top_threads.csv の取得の cpu_pct の合計', cond=True)),
    ],
    '③CPUスケジューリング': [('jv', dict(id='jcr', cat='JBoss の CPU（対取り分）', label='使用率(%)', key='jboss_cpu_cores÷取り分×100', fmt='dec1',
                                       calc='jboss_cpu_cores ÷ 取り分 (vCPU) × 100', cond=True))],
}

# ------------------------------------------------------------------------------------------------
# レポートのスクリプトを読む
# ------------------------------------------------------------------------------------------------
C_RE = re.compile(r"\(CT\)|\(?C '([^']*)' '([^']*)' '([^']*)' '([^']*)' '([^']*)' ([0-9.]+) '([^']*)'(?: (?:'([^']*)'|(\$[A-Za-z0-9_.\[\]]+)))?(?: (\$?[A-Za-z0-9_.]+))?(?: (\$?[A-Za-z0-9_.]+))?\)?")
CF_RE = re.compile(r"Add-CF \$sh(?:Log)? (?:'([^']+)'|(\$dsUseCol)) '(\w+)' '([^']*)' (\d)")
# 比較サマリーの指標: CmpDef <ID> <分類> <指標> <単位> <書式> <向き> <グラフ> <下限> <求め方>
CMP_RE = re.compile(r"\(CmpDef '([^']*)' '([^']*)' '([^']*)' '([^']*)' '([^']*)' (\d+) (\d+) ([0-9.]+) '([^']*)'\)")


def read_report():
    with open(REPORT, encoding='utf-8-sig') as f:
        src = f.read().replace('\r\n', '\n')
    version = re.search(r"^\$Version = '([\d.]+)'", src, re.M).group(1)
    blocks = []
    for part in re.split(r"(?m)^\s*Write-(?:Info|BigInfo \$TB\['\w+'\]\.Rows\.Count) '集計: ", src)[1:]:
        end = part.find("Put '")
        b = part[:end] if end >= 0 else part
        m = re.search(r"Build-Sheet \S+ '([^']+)'", b)
        if m:
            blocks.append((m.group(1), b))
    i = src.index('$shLog = Build-Sheet')
    j = src.index("NotePropertyValue @('collector.log')", i)
    blocks.append(('収集ログ', src[i:j]))
    sheets = []
    for name, b in blocks:
        cols = []
        for m in C_RE.finditer(b):
            line = b[b.rfind('\n', 0, m.start()) + 1:m.start()]
            if m.group(0) == '(CT)':
                if 'if ($pv.Groups.Count -eq 0)' in line:
                    continue
                cols.append(dict(id='t', cat='基本', label='日時', key='timestamp', fmt='dt', op='time', src='', f=None, dv=None, cond=False))
                continue
            src_arg = m.group(8) if m.group(8) is not None else (m.group(9) or '')
            cols.append(dict(id=m.group(1), cat=m.group(2), label=m.group(3), key=m.group(4), fmt=m.group(5), op=m.group(7), src=src_arg,
                             f=m.group(10), dv=m.group(11), cond=('$(if' in line or m.group(1) in ('spn', 'spmx', 'spav', 'spus'))))
        if name == '①DB接続プール':
            # $splitSpecs はソース上 $specs より先に定義されるため、実際の出力順 (us の直後) に並べ替える
            split_ids = ('spn', 'spmx', 'spav', 'spus')
            split_cols = [c for c in cols if c['id'] in split_ids]
            if split_cols:
                cols = [c for c in cols if c['id'] not in split_ids]
                us_idx = [c['id'] for c in cols].index('us')
                cols[us_idx + 1:us_idx + 1] = split_cols
        for after, row in INSERT.get(name, []):
            k = [c['id'] for c in cols].index(after)
            cols.insert(k + 1, row)
        cfs = []
        for m in CF_RE.finditer(b):
            line = b[b.rfind('\n', 0, m.start()) + 1:m.start()]
            ids = ('us', 'spus') if m.group(2) else (m.group(1),)
            for cid in ids:
                cfs.append(dict(id=cid, kind=m.group(3), val=m.group(4), dxf=int(m.group(5)), g1only='-not $isG1' in line))
        sheets.append(dict(name=name, cols=cols, cfs=cfs, drops=('Drop-EmptyCols $sh ' in b)))
    # シートの一覧の内容 ($SheetDesc)
    k = src.index('$SheetDesc = @{')
    sd = dict(re.findall(r"^\s*'([^']+)' = '([^']*)'$", src[k:src.index('\n}', k)], re.M))
    # 凡例の文 ($LegendText)
    k = src.index("$LegendText = @'") + len("$LegendText = @'\n")
    legend = []
    sec = None
    for ln in src[k:src.index("\n'@", k)].split('\n'):
        a = ln.split('|')
        if a[0] == 'H':
            sec = dict(title=a[1], head=None, rows=[], paras=[])
            legend.append(sec)
        elif a[0] == 'HIF':
            sec = dict(title=a[2], head=None, rows=[], paras=[])
            legend.append(sec)
        elif a[0] == 'TH' and sec is not None:
            sec['head'] = a[1:4]
        elif a[0] == 'T' and sec is not None:
            sec['rows'].append(a[1:4])
        elif a[0] == 'TIF' and sec is not None:
            sec['rows'].append([a[2], a[3], a[1].replace(',', '・')])
        elif a[0] == 'P' and sec is not None:
            sec['paras'].append(a[1])
        elif a[0] == 'PIF' and sec is not None:
            sec['paras'].append(a[2])
    # 比較サマリー (別のブック) の指標 ($CmpDefs)
    k = src.index('$CmpDefs = @(')
    blk = src[k:src.index('\n)', k)]
    cmp_defs = [dict(id=m.group(1), cat=m.group(2), label=m.group(3), unit=m.group(4), fmt=m.group(5), dir=int(m.group(6)),
                     chart=int(m.group(7)), floor=float(m.group(8)), desc=m.group(9))
                for m in CMP_RE.finditer(blk)]
    # 読めなかった行・シート (書き方が変わった) は --strict で失敗にする
    cmp_unread = blk.count('(CmpDef ') - len(cmp_defs)
    got = {s['name'] for s in sheets}
    sheets_unread = sorted(set(re.findall(r"Build-Sheet \S+ '([^']+)'", src)) - got)
    return dict(version=version, sheets=sheets, sheet_desc=sd, legend={s['title']: s for s in legend}, cmp=cmp_defs, cmp_unread=cmp_unread,
                sheets_unread=sheets_unread)


# ------------------------------------------------------------------------------------------------
# 計算方法・表示形式・強調表示の文
# ------------------------------------------------------------------------------------------------
FACTOR = {'$MB': 'バイト → MB', '$KM': 'KB → MB', '0.000001': 'ナノ秒 → ミリ秒', '1000': '秒 → ミリ秒', '0.001': 'ミリ秒 → 秒', '0.01': '% → コア'}
FMT = {'int': '整数', 'dec1': '小数 1 桁', 'dec2': '小数 2 桁', 'dec3': '小数 3 桁', 'pct': '%', 'dt': '日時', 'dts': '日時', 'dtms': '日時（ミリ秒）', 'text': '文字', 'textc': '文字', 'wrap': '文字'}
SEV = {0: '要対応', 1: '注意', 2: '参考'}


def calc_text(c):
    op = c.get('op')
    if 'calc' in c:
        return c['calc']
    s = [x for x in (c.get('src') or '').split(',') if x]
    conv = FACTOR.get(c.get('f') or '', '')
    tail = ' (' + conv + ')' if conv else ''
    a = s[0] if s else ''
    b = s[1] if len(s) > 1 else ''
    if op == 'time':
        return 'epoch (UNIX 秒) を日時に換算'
    if op == 'timems':
        return a + ' (UNIX ミリ秒) を日時に換算'
    if op == 'raw':
        if a.startswith('$roleCols'):
            return 'os_top_process.csv の ' + c['key'] + ' の時刻別合計'
        return '取得した値そのまま'
    if op == 'dsPools':
        return 'XA かつ no_tx_separate_pool=true のとき 2、それ以外は 1'
    if op == 'dsCap':
        return 'max_pool_size (空欄は 20) × プール数'
    if op == 'dsAvail':
        return 'max(0, 最大プール（合計） - InUseCount)'
    if op == 'dsUse':
        return 'InUseCount ÷ 最大プール（合計）'
    if op == 'scale':
        return a + tail
    if op == 'sum':
        return ' + '.join(s) + tail
    if op == 'diff':
        return a + ' - ' + b + tail
    if op == 'ratio':
        if c.get('dv'):
            return a + ' ÷ ' + b + ' (' + b + ' が空欄のときは ' + c['dv'] + ')'
        return a + ' ÷ ' + b
    if op == 'delta':
        return '前回の取得からの ' + a + ' の増分' + tail
    if op == 'rate':
        if b:
            return '前回の取得からの ' + a + ' の増分 ÷ 経過秒 (' + b + ' の差。' + b + ' が戻ったとき (JVM の再起動) は今の ' + b + '、無いときは epoch の差)' + tail
        return '前回の取得からの ' + a + ' の増分 ÷ 経過秒' + tail
    if op == 'dratio':
        return a + ' の増分 ÷ ' + b + ' の増分' + tail
    if op == 'dflt':
        return a + ' (空欄のときは既定値 ' + (c.get('dv') or '') + ')'
    if op == 'const':
        return '定数 (期間を通して同じ値)'
    if op == 'join':
        return ' / '.join(s) + ' を連結'
    if op == 'tgroup':
        return a + ' (スレッド名) から用途を分類'
    return op or ''


def num_text(v, pct):
    x = float(v)
    if pct:
        x *= 100
    t = ('%g' % x)
    return t + ('%' if pct else '')


def cf_text(cf, fmt):
    pct = (fmt == 'pct')
    if cf['kind'] == 'bar':
        return None
    v = cf['val']
    if cf['kind'] == 'ge':
        cond = num_text(v, pct) + ' 以上'
    elif cf['kind'] == 'gt':
        cond = (num_text(v, pct) + ' より大きい') if float(v) != 0 else ('0% より大きい' if pct else '0 より大きい (1 件以上)')
    elif cf['kind'] == 'lt':
        cond = num_text(v, pct) + ' 未満'
    elif cf['kind'] == 'eq':
        cond = num_text(v, pct) + ' のとき'
    else:
        cond = '「' + v + '」のとき'
    pre = '(G1 以外) ' if cf.get('g1only') else ''
    return pre + cond + ' → ' + SEV.get(cf['dxf'], '強調')


# ------------------------------------------------------------------------------------------------
# 書式
# ------------------------------------------------------------------------------------------------
def F(size=10, bold=False, color=TEXT):
    return Font(name=FONT_NAME, size=size, bold=bold, color=color, family=3, charset=128)


THIN = Side(style='thin', color=LINE)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill('solid', fgColor=ACCENT)
ZEBRA = PatternFill('solid', fgColor=FILL_ZEBRA)
BAND = PatternFill('solid', fgColor=FILL_BAND)
NOFILL = PatternFill(fill_type=None)


# 行の高さ: 文字の幅を Meiryo UI の字形の幅で測り、Excel の折り返しをまねて行数を数える
# (Excel で測った値: 既定のフォントが Meiryo UI 10 のとき列幅 w = 6.6 w + 4.2 pt、1 行 = 14.4 pt (10 pt)・12.6 pt (9 pt))。
# 印刷 (PDF) では画面よりわずかに早く折り返すため、1 行に入る幅を 93% に見積もる。フォントが無い環境では文字の種類で概算する
try:
    from PIL import ImageFont
except ImportError:  # Pillow が無いときは概算
    ImageFont = None
TOKEN = re.compile(r'[!-~]+|\s|[^\s!-~]')
LINE_PT = {9: 12.6, 10: 14.4, 11: 15.9, 12: 17.4}


class Measure:
    def __init__(self):
        self.fonts = {}
        self.cache = {}
        fdir = os.path.join(os.environ.get('WINDIR', 'C:\\Windows'), 'Fonts')
        for bold, fn in ((False, 'meiryo.ttc'), (True, 'meiryob.ttc')):
            p = os.path.join(fdir, fn)
            if ImageFont is not None and os.path.exists(p):
                try:
                    self.fonts[bold] = ImageFont.truetype(p, 100, index=2)   # 2 = Meiryo UI
                except OSError:
                    pass

    def em(self, s, bold):
        """s の幅 (1.0 = フォントの大きさ)"""
        f = self.fonts.get(bold) or self.fonts.get(False)
        if f is None:
            return sum(0.58 if ord(ch) < 0x80 else (0.86 if 0x3040 <= ord(ch) <= 0x30FF else 1.0) for ch in s) * (1.05 if bold else 1.0)
        k = (s, bold)
        if k not in self.cache:
            self.cache[k] = f.getlength(s) / 100.0
        return self.cache[k]


MEASURE = Measure()


def col_pt(w):
    return 6.6 * w + 4.2


def nlines(text, width_pt, size=10, bold=False):
    if text is None or text == '':
        return 1
    cap = (width_pt - 4.0) * 0.93
    total = 0
    for para in str(text).split('\n'):
        n, cur = 1, 0.0
        for t in TOKEN.findall(para):
            w = MEASURE.em(t, bold) * size
            if t.isspace():
                cur += w
                continue
            if cur > 0 and cur + w > cap:
                n += 1
                cur = 0.0
            if w > cap:   # 1 行より長い語は文字の途中で折り返す
                extra = int(math.ceil(w / cap)) - 1
                n += extra
                cur = w - extra * cap
            else:
                cur += w
        total += n
    return total


def row_height(n, size=10):
    return round(n * LINE_PT.get(size, size * 1.44) + 6, 1)


class Sheet:
    def __init__(self, wb, title, widths, tab=ACCENT, landscape=True):
        self.ws = wb.create_sheet(title)
        self.widths = list(widths)
        for i, w in enumerate(widths, start=1):
            self.ws.column_dimensions[get_column_letter(i)].width = w
        sv = self.ws.sheet_view
        sv.showGridLines = False
        sv.zoomScale = 90
        self.ws.sheet_properties.tabColor = tab
        self.ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ps = self.ws.page_setup
        ps.paperSize = self.ws.PAPERSIZE_A4
        ps.orientation = 'landscape' if landscape else 'portrait'
        ps.fitToWidth = 1
        ps.fitToHeight = 0
        self.ws.print_options.horizontalCentered = True
        self.ws.page_margins.left = self.ws.page_margins.right = 0.4
        self.ws.page_margins.top = self.ws.page_margins.bottom = 0.6
        self.ws.oddHeader.left.text = '&"Meiryo UI,Regular"&9性能試験メトリクス レポート 項目説明書'
        self.ws.oddHeader.right.text = '&"Meiryo UI,Regular"&9&A'
        self.ws.oddFooter.center.text = '&"Meiryo UI,Regular"&9&P / &N'
        self.row = 1

    def width(self, c1, c2):
        """c1〜c2 列の幅 (pt)"""
        return sum(col_pt(w) for w in self.widths[c1 - 1:c2])

    def put(self, r, c, v, font=None, fill=None, align=None, border=None, span=1):
        cell = self.ws.cell(row=r, column=c, value=v)
        if font is not None:
            cell.font = font
        if fill is not None:
            cell.fill = fill
        if align is not None:
            cell.alignment = align
        if border is not None:
            cell.border = border
        if span > 1:
            for k in range(c + 1, c + span):
                o = self.ws.cell(row=r, column=k)
                if border is not None:
                    o.border = border
                if fill is not None:
                    o.fill = fill
            self.ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + span - 1)
        return cell

    def title(self, text, sub):
        last = len(self.widths)
        self.put(1, 1, text, F(18, True, ACCENT), align=Alignment(vertical='center'))
        self.ws.row_dimensions[1].height = 34
        self.put(2, 1, sub, F(10, False, TEXT), align=Alignment(vertical='top', wrap_text=True), span=last)
        self.ws.row_dimensions[2].height = row_height(nlines(sub, self.width(1, last)))
        # タイトルの下の線 (アクセント)
        for c in range(1, last + 1):
            self.ws.cell(row=2, column=c).border = Border(bottom=Side(style='medium', color=ACCENT))
        self.row = 4

    def heading(self, text, note=None, warn=False):
        last = len(self.widths)
        self.put(self.row, 1, '■ ' + text, F(12, True, ACCENT), align=Alignment(vertical='center'))
        self.ws.row_dimensions[self.row].height = 24
        for c in range(1, last + 1):
            self.ws.cell(row=self.row, column=c).border = Border(bottom=Side(style='thin', color=ACCENT))
        self.row += 1
        if note:
            self.para(note, warn=warn)

    def para(self, text, warn=False, bullet=False, size=10):
        last = len(self.widths)
        t = ('・' + text) if bullet else text
        self.put(self.row, 1, t, F(size, False, WARN if warn else TEXT), align=Alignment(vertical='top', wrap_text=True), span=last)
        self.ws.row_dimensions[self.row].height = row_height(nlines(t, self.width(1, last), size), size)
        self.row += 1

    def table(self, cols, rows, group=None, freeze=False, autofilter=False):
        """cols: [(見出し, 種類[, 結合する列の数])] 種類 = text / key / warn / center / small / num。
        rows: 値のリスト。group: 行 -> グループの値 (変わるたびに行の塗りを交互にする)。"""
        spec = []
        p = 1
        for c in cols:
            span = c[2] if len(c) > 2 else 1
            spec.append((c[0], c[1], p, span))
            p += span
        r0 = self.row
        hh = 1
        for h, _, c, span in spec:
            self.put(r0, c, h, F(10, True, WHITE), HEAD_FILL, Alignment(horizontal='center', vertical='center', wrap_text=True), BOX, span=span)
            hh = max(hh, nlines(h, self.width(c, c + span - 1), 10, True))
        self.ws.row_dimensions[r0].height = max(22, row_height(hh))
        r = r0 + 1
        prev = None
        shade = True
        for vals in rows:
            if group is not None:
                gv = group(vals)
                if gv != prev:
                    shade = not shade
                    prev = gv
            else:
                shade = False
            fill = ZEBRA if shade else None
            n = 1
            for i, (h, kind, c, span) in enumerate(spec):
                v = vals[i] if i < len(vals) else None
                size = 9 if kind == 'small' else 10
                if kind == 'key':
                    font, al = F(10, True, ACCENT), Alignment(vertical='top', wrap_text=True)
                elif kind == 'warn':
                    font, al = F(10, False, WARN), Alignment(vertical='top', wrap_text=True)
                elif kind == 'center':
                    font, al = F(10), Alignment(horizontal='center', vertical='top', wrap_text=True)
                elif kind == 'num':
                    font, al = F(10), Alignment(horizontal='right', vertical='top')
                else:
                    font, al = F(size), Alignment(vertical='top', wrap_text=True)
                self.put(r, c, v, font, fill, al, BOX, span=span)
                if v is not None and kind != 'num':
                    n = max(n, nlines(v, self.width(c, c + span - 1), size, kind == 'key'))
            self.ws.row_dimensions[r].height = row_height(n)
            r += 1
        last = spec[-1][2] + spec[-1][3] - 1
        if freeze:
            self.ws.freeze_panes = self.ws.cell(row=r0 + 1, column=1)
        if autofilter and r > r0 + 1:
            self.ws.auto_filter.ref = 'A%d:%s%d' % (r0, get_column_letter(last), r - 1)
        if freeze or autofilter:
            self.ws.print_title_rows = '%d:%d' % (r0, r0)
        self.row = r + 1
        return r0

    def kv(self, rows, kw=1):
        """見出し (アクセント) と値の 2 列の表。rows: (見出し, 値, 警告か)"""
        last = len(self.widths)
        for k, v, warn in rows:
            self.put(self.row, 1, k, F(10, True, ACCENT), ZEBRA, Alignment(vertical='top', wrap_text=True), BOX, span=kw)
            self.put(self.row, kw + 1, v, F(10, False, WARN if warn else TEXT), None, Alignment(vertical='top', wrap_text=True), BOX, span=last - kw)
            n = max(nlines(k, self.width(1, kw), 10, True), nlines(v, self.width(kw + 1, last)))
            self.ws.row_dimensions[self.row].height = row_height(n)
            self.row += 1
        self.row += 1


# ------------------------------------------------------------------------------------------------
# 内容
# ------------------------------------------------------------------------------------------------
SHEETS = [
    # (区分, シート名, 元のファイル, 作られる条件, 注意点)
    ('共通', 'サマリー', '作成に使ったすべてのファイル', '常に (先頭のシート)', 'まず先頭の「概要（要旨）・雑感」の要旨と雑感で主な結果をつかみ、そのあと所見の ■ 要対応・▲ 注意 を確認します。詳細分析の「判断の確度」が 中・低 のときは、「追加を推奨するメトリクス」の取得コマンドでデータを集めると確度が上がります。'),
    ('共通', 'グラフ', '各シートと同じ', '時系列のデータがあるとき', 'モノトーンのため線の種類で系列を区別します (実線 → 破線 → 点線 → 長破線 → 一点鎖線)。各グラフの下の「概況」は、グラフのデータから自動で書いた文です。'),
    ('共通', 'メモリリーク調査', 'perf_meta.csv', '-MemoryLeakGuide 指定時', '原因のプログラムを特定するためのコマンドと、perf-metrics.sh で集める実装のサンプル 2 通り (方法 1: perf-metrics.sh に組み込む / 方法 2: 別のシェル perf-leak.sh) を載せます。'),
    ('共通', 'メモリリーク分析', 'perf/ 配下の .txt (GC.class_histogram) / .hprof・.hprof.gz (GC.heap_dump)', '-MemoryLeakAnalysis 指定時かつ対象ファイルがあるとき', 'クラスヒストグラムの増分とヒープダンプの保持サイズ・GC Root パス・肥大化コレクション・重複 ClassLoader から、リークの疑いがあるプログラム・クラスファイルを自動解析して一覧化します (3.12.0)。'),
    ('①', '①DB接続プール', 'cli_datasource.csv', 'cli_datasource.csv があるとき', '「待ち発生（件）」は前回の有効な計測から今回までの発生件数です。XA を分ける場合の「サブプール考慮」は設定上の合計上限で計算します。最大プール未設定時は既定値 20 を使います。'),
    ('①', '①HTTP', 'cli_undertow.csv', 'cli_undertow.csv があるとき', '平均・最大処理時間は record-request-start-time=true のときだけ値が入ります (既定は空欄。応答時間は JMeter の結果で確認します)。'),
    ('①', '①セッション', 'cli_session.csv', 'cli_session.csv があるとき', 'セッションはヒープを使います。作成数が多いときは、ヒープの使用量と合わせて確認します。'),
    ('①', '①スレッドプール', 'cli_threadpool.csv', 'cli_threadpool.csv があるとき', '拒否は EJB だけ、ハングは EE だけの項目です。HTTP の処理スレッドは「①IOワーカー」で見ます。'),
    ('①', '①IOワーカー', 'cli_io_worker.csv', 'cli_io_worker.csv があるとき', 'タスクスレッドが上限に達すると、リクエストはキューで待ちます。上限・I/O スレッド数は JVM が認識した CPU 数から決まります (④)。'),
    ('①', '①トランザクション', 'cli_transactions.csv', 'cli_transactions.csv があるとき', 'タイムアウト・ヒューリスティックは要対応です。'),
    ('①', '①JVM（CLI）', 'cli_jvm.csv', 'cli_jvm.csv があるとき', '応答 0 の行は jboss-cli が応答しなかった回 (高負荷・長い GC 停止・停止中) で、OS スレッド数だけを記録しています。'),
    ('②', '②ヒープ・GC（jstat）', 'jvm_jstat_gc.csv', 'jvm_jstat_gc.csv があるとき', 'G1 は Old の容量が使用量に合わせて伸び縮みするため、Old の逼迫は「Old ÷ 最大ヒープ」で見ます。Full GC は要対応です。'),
    ('②', '②ヒープ（jcmd）', 'jvm_jcmd_heap.csv', 'jvm_jcmd_heap.csv があるとき', '使っている GC に無い項目の列は省きます。'),
    ('②', '②コードキャッシュ', 'jvm_codecache.csv', 'jvm_codecache.csv があるとき', '満杯の回数が 1 以上なら、JIT コンパイルが止まり処理が遅くなっています (要対応)。'),
    ('②', '②NMT', 'jvm_nmt.csv', 'PERF_NMT=summary で収集したとき', 'NMT は JVM が 5〜10% 重くなるため、確認の試験でだけ有効にします。'),
    ('②', '②スレッド状態', 'jvm_thread_states.csv', 'jvm_thread_states.csv があるとき', '用途はスレッド名で分類しています。DB 接続待ちのスレッドが 1 以上なら、接続プールの不足を示します。'),
    ('②', '②GC（JFR）', 'jfr_gc.csv', 'jfr_gc.csv があるとき (perf-metrics.sh jfr-csv、または -ConvertJfr)', '最長停止 200 ms 以上は、G1 の停止目標 (MaxGCPauseMillis の既定値 200 ms) を超えています。'),
    ('②', '②JVM統計（JFR）', 'jfr_stats.csv', 'jfr_stats.csv があるとき', '値の無い列は省きます。CPU 制限の列は、JVM がコンテナと判定したとき (cgroup に CPU の上限がある) だけ値が入ります。'),
    ('②', '②JFR上位', 'jfr_hot_methods.csv・jfr_contention.csv・jfr_io.csv・jfr_vm_operations.csv', 'いずれかがあるとき', 'JFR の記録全体の集計で、-From / -To の期間指定は反映されません。'),
    ('②', '②JFR記録', 'jfr_summary.csv・jfr_env.csv', 'いずれかがあるとき', '.jfr は JDK Mission Control で開くと、さらに詳しく分析できます。'),
    ('③', '③top概要', 'os_top_summary.csv・os_top_process.csv', 'os_top_summary.csv があるとき', '「収集処理」の列は、このレポートのための収集 (jboss-cli・jstat・jcmd・perf-metrics) の負荷です。メモリは参考値です。'),
    ('③', '③topプロセス', 'os_top_process.csv', 'os_top_process.csv があるとき', 'CPU% は取得間隔の平均 (1 コア = 100%) です。'),
    ('③', '③topスレッド', 'os_top_threads.csv', 'os_top_threads.csv があるとき', 'スレッド名は 15 文字までです。TID はスレッドダンプの nid (16 進) と対応します。'),
    ('③', '③ps', 'os_ps.csv', 'os_ps.csv があるとき', '%CPU は起動からの平均です (今の負荷は ③topプロセス を見ます)。'),
    ('③', '③JBossスレッド', 'os_jboss_threads.csv', 'os_jboss_threads.csv があるとき', '非自発的なコンテキストスイッチが多いと CPU 不足です。'),
    ('③', '③FD・TCP', 'os_jboss_proc.csv', 'os_jboss_proc.csv があるとき', 'CLOSE_WAIT が増え続けるならクローズ漏れです。ファイル記述子の使用率 80% 以上は要対応です。'),
    ('③', '③CPUスケジューリング', 'cpu_sched.csv (取り分・JVM の CPU 数は cpu_env.csv、無ければ perf_meta.csv・collector.log)', 'cpu_sched.csv があるとき', 'steal・PSI・スロットリングの空欄は、その環境では取得できない項目です。'),
    ('④', '④CPU判定', 'cpu_env.csv (軽量版では perf_meta.csv・jvm_info.txt)', 'cpu_env.csv があるとき。軽量版の perf-metrics.sh (cpu_env.csv を書かない) では、perf_meta.csv と jvm_info.txt から判定できたとき', 'cpu_env.csv が無い 3.x のデータでは、シートを作りません (判定はサマリーに collector.log の RESULT 行から表示します)。'),
    ('共通', '収集ログ', 'collector.log', 'collector.log があるとき', '行の形式が「日時 [perf-metrics] [収集] レベル 内容」でないとき、空欄になる時刻・収集・レベルの列は省き、「内容」の列だけを載せます (3.4.0)。'),
    ('共通', '収集情報', 'perf_meta.csv・jvm_info.txt', '常に。期待されるデータが無いときは非表示 (3.4.0)', '期待されるデータ (perf_meta.csv の perf・container・ecs などの値、jvm_info.txt) が無いときは、シートを非表示にして凡例にも載せません。Excel の「再表示」で中身を確認できます。'),
    ('共通', '凡例', '－', '常に (最後のシート)', 'このブックにあるシートと、作成に使ったファイルだけを載せます (非表示のシートは載せません)。'),
]

SUMMARY = [
    # (セクション, 内容, 列・表示, 読み方, 注意点)
    ('見出し', '対象 (コンテナ / サービス)・タスク (LOG_ID)・期間・時刻のタイムゾーン・作成日時・スクリプトの版。', '－', '期間は全データの最初と最後の取得時刻です。-From / -To を指定したときはその旨を表示します。', '時刻は既定で PC のタイムゾーンです。JMeter の結果と突き合わせるときは同じタイムゾーンで比べます。'),
    ('概要（要旨）・雑感', 'サマリーの先頭。所見・詳細分析・グラフの概況の値から自動でまとめた、この試験の要約 (要旨・雑感・総合評価・試験の概要・構成の前提・ボトルネックの推定・データの確からしさ・次の一手)。', '項目・内容', '最初に要旨と雑感を読み、気になる点を下の所見・詳細分析・グラフで確かめます。', '自動で作った文章です。根拠の値は下の各セクションとグラフで確認します。'),
    ('所見', '収集したデータから自動で判定した結果の一覧。', '重要度・分類・内容', '■ 要対応 → ▲ 注意 → ● 参考 → ○ 良好 の順に並びます。分類は判定の元 (DB 接続プール・GC・CPU など)。', '■ 要対応・▲ 注意 は性能の問題の可能性が高い項目です。判定基準は「判定基準」シートを参照します。'),
    ('④ -XX:ActiveProcessorCount の判定', 'JVM が前提にする CPU 数を指定する必要があるかの判定 (要・要検討・不要) と、推奨値・指定する場所。', '判定・内容', 'cpu_env.csv があれば「④CPU判定」シートに根拠があります。無いときは collector.log の RESULT 行から表示します。軽量版の perf-metrics.sh のデータは、perf_meta.csv・jvm_info.txt の値からこのレポートが同じ規則で判定します。', '「要」のときは PREPEND_JAVA_OPTS (軽量版の perf-metrics.sh を使うイメージでは JAVA_EXTRA_OPTS) に -XX:ActiveProcessorCount=N を追加します (JAVA_OPTS を丸ごと置き換えると standalone.conf の既定値が使われなくなります)。'),
    ('構成の前提とメトリクスの照合', '構成の前提 (ECS のタスク・コンテナの cpu と memory・ヒープ・JVM・負荷分散・DB) と、メトリクスで取得した値・評価に使った値の一覧。', '項目・構成の前提・メトリクス・評価に使った値', 'メトリクスで取得できた値を優先し、取得できない値だけ前提を評価に使います (-NoPremise で使わない)。', '「メトリクス（前提と異なる）」は試験環境のタスク定義・JVM オプションが前提どおりか確認します。'),
    ('詳細分析: CPU（推奨コア数と改善案）', '現在の割り当て・CPU 使用量・CPU の待ち・1 リクエストあたりの CPU・評価・推奨コア数・改善案・判断の確度。', '項目・結論・分析・根拠・改善案', '推奨コア数 = 負荷中の 95% 値 ÷ 目標使用率 70% (CPU の待ちがあれば × 1.2) を 0.25 vCPU 単位に切り上げた値です。', 'この試験の負荷のときの値です。本番の想定ピークが試験より高い場合は、その比率を掛けて判断します。'),
    ('詳細分析: ヒープメモリ（現在の設定と改善案）', '現在の設定 (-Xms・-Xmx・GC)・実測・GC・ライブデータ量・評価・推奨設定・改善案・判断の確度。', '項目・結論・分析・根拠・改善案', '最大ヒープはライブデータ量の 3〜4 倍を目安にし、ヒープ + ヒープ以外をコンテナのメモリ上限の 90% 以内に収めます。', 'JVM 全体のメモリがコンテナの上限以上は要対応 (OOM で強制終了の危険) です。'),
    ('詳細分析: DB 接続プール', 'データソースごとに、現在の設定・同時使用・待ち・失敗・接続の使い方・必要な接続数・評価・推奨設定 (jboss-cli のコマンド)・改善案・判断の確度。', '項目・結論・分析・根拠・改善案', '必要な接続数 = 区間ごとの「平均使用接続数 + 平均待ちスレッド数」の最大 (リトルの法則)。', 'プールを増やす前に、DB の最大接続数 (タスク数 × 最大プール) と DB の負荷を確認します。'),
    ('追加を推奨するメトリクス（判断の確度を上げるため）', 'このレポートのデータだけでは判断できない・推定になっている項目と、それを判断するために追加で集めるデータ。', '分析・追加する項目・優先度・理由・取得方法', '優先度 (3.6.0): 高 = 無いとその分析を判断できない (判断の確度が「低」)、または改善案を実施する前に確認が必要なデータ。中 = いまは推定で判断しており、集めると実測で判断できるデータ。低 = 判断はできており、原因の切り分け・本番の見積もりに役立つデータ。分析ごとに優先度の高い順に並びます。「理由・取得方法」の【取得コマンド】に、取得するときのコマンドを実行する場所ごとに載せます (3.4.0)。「コンテナ内」= ECS Exec でコンテナに入って実行、「タスク定義」= コンテナ定義の environment、「PC」= このスクリプトを動かす Windows、「AWS CLI」= AWS の CLI。', 'コマンドの <PID>・<perf>・<クラスター>・<タスク ID>・<コンテナ名> は、セクションの説明に従って読み替えます (分かる値はセクションの説明に「このタスクの値」として載せます。次の試験では新しいタスクの値になります)。収集の区分 (①〜④) は、そのブックにその区分のシートがあるときだけ載せます (例: ④CPU判定 シートの無いブックでは「cpu_env.csv（ActiveProcessorCount の判定材料）」)。-NoRecommendedMetrics を付けると、この欄を出力しません (3.6.0)。'),
    ('メモリリークの兆候（このブックのデータ）', 'このブックのデータで、使われ続けるメモリ (ヒープ・RSS・メタスペース・クラス数・スレッド数・ダイレクトバッファ・ファイル記述子) の増加傾向を観点ごとに確かめた結果 (-MemoryLeakGuide 指定時)。', '観点・前半の最小 → 後半の最小・判断・見方・疑われる原因', '期間の最初の 10% を除いた残りの前半・後半それぞれの最小値を比較します。', 'ランプアップを含む短い試験では見えにくいリークもあるため、1 時間以上の定常負荷で判断します。'),
    ('原因のプログラムを特定するために必要なメトリクス', 'どのクラスが増え、どのコードが生成し、どこから参照されて解放されないかを特定するために追加で集めるデータ (-MemoryLeakGuide 指定時)。', '優先度・追加で集めるデータ・分かること・取得のしかた', '「メモリリークの兆候」の結果から優先度を決めて並べます。', 'コマンドと実装サンプルは「メモリリーク調査」シートにあります。'),
    ('メモリリーク分析結果', '実ファイル (.txt / .hprof) の自動解析で特定したリーク候補の抜粋 (-MemoryLeakAnalysis 指定時かつ対象ファイルがあるとき)。', '重要度・区分・候補・プログラム・増分/保持サイズ・根拠', '詳細は「メモリリーク分析」シートに全件を載せます。', '対象ファイルが無いコンテナでは省略されます (3.12.0)。'),
    ('主要指標', '各シートの主な指標の最大・95% 値・平均・最小。値が 1 つの行は期間全体の値です。', '分類・指標・最大・95% 値・平均・最小・単位・備考', '最大は太字です。95% 値は取得値を小さい順に並べたときの 95% の位置にある値です。', '平均は各取得値の単純平均です。収集間隔や件数による重み付けはしていません。'),
    ('DB 接続プール（データソース別）', 'データソースごとの、使用中の最大 / 最大プール・使用率・待ち・取得失敗・平均待ちスレッドの最大・平均取得時間。', 'データソース・使用中 最大 / 最大プール など', '待ち・取得失敗が 1 件以上の値は太字です。', '取得失敗はアプリでは例外になります。'),
    ('HTTP（リスナー別）', 'リクエストを処理したリスナーごとの件数・処理速度・エラー・平均処理時間。', 'リスナー・リクエスト（件）など', '「毎秒（合計÷秒）」は、増分を計算できた区間のリクエスト合計を、その区間の合計秒数で割った値です。', '平均処理時間は record-request-start-time=true で、処理時間と件数の両方を計測できた区間から求めます。'),
    ('収集情報（抜粋）', '対象・タスク・ECS (ファミリー:リビジョン・コンテナ・起動タイプ・AZ)・CPU とメモリ (タスク定義)・JBoss / JVM・OS・収集間隔・JFR・出力先・収集開始。', '項目・値', '値の無い項目は載せません (3.4.0)。', '収集情報シートが非表示のとき (期待されるデータが無い) は、見出しを「収集情報（抜粋）」にして、シートを案内しません (3.4.0)。'),
]

# 比較サマリー (別のブック perf_summary_*.xlsx) のシート: (シート名, 内容, 作られる条件, 注意点)
CMP_SHEETS = [
    ('サマリー', '概要（要旨）・雑感・対象 (ECS サービスごとのタスク数・期間・所見のあるタスク・評価の内訳)・ECS サービス横断評価 (サービス単位で全タスク・コンテナの JVM ヒープ・DB 接続プール・CPU を横断確認した評価・問題点・改善提案)・構成の前提に基づく横断確認 (ALB・AZ・RDS Proxy・Aurora)・サービス間の主な差 (中央値で 1.25 倍以上の指標)・タスク間のばらつき (サービスの中央値から 50% 以上離れたタスク、最大 40 件)・要対応・注意の所見があるタスク。',
     '常に (先頭のシート)', '主な差は中央値で比べます。1 つのタスクだけ極端な値のときは中央値が動かないため、主な差には出ず、タスク間のばらつきに出ます。'),
    ('グラフ', 'サービス間の棒グラフ (サービスごとのタスクの平均 = 濃いグレー・中央値 = 薄いグレー) と、タスク間の棒グラフ (同じコンテナの全タスク、サービスごとに濃淡を交互に)。各グラフの下に概況。',
     'サービスが 2 つ以上、またはタスクが 2 つ以上のコンテナがあるとき', 'グラフにする指標は、指標の一覧の「グラフ」の列のものです。'),
    ('サービス間比較（フロント / バック）', 'コンテナごとに、ECS サービスのタスクの平均・中央値・相対値 (平均 ÷ 基準・中央値 ÷ 基準)・基準・最大 ÷ 最小 (中央値)。',
     'コンテナごとに 1 つ', 'フロントコンテナとバックコンテナは役割が違うため別々に比べます。サービスが 1 つのコンテナは相対値の列がありません。'),
    ('タスク比較（コンテナ・サービス）', 'サービスのタスクごとの値 (左から開始の古い順) と、サービス内の平均・中央値・最小・最大・ばらつき (CV = 標準偏差 ÷ 平均)。期間・評価 (CPU・ヒープ・DB 接続プール・ActiveProcessorCount) の行もあります。',
     'ECS サービス (コンテナ × サービス) ごとに 1 つ', 'タスクの見出しは開始日時とタスクの略称 (LOG_ID の先頭 8 文字。重なるときは末尾 8 文字)。6 行目に LOG_ID の全体。'),
    ('タスク一覧', '全タスクの値 (1 行 = 1 タスク)・所見の件数・評価と、タスクごとのブックへのリンク。オートフィルターで絞り込み・並べ替えができます。',
     '常に', 'リンクは相対パスです。レポートを移動するときは、出力先のフォルダー構成ごと移動してください。'),
    ('所見一覧', '全タスクの ■ 要対応・▲ 注意の所見 (サービスごと、タスクは開始の古い順)。', '常に', '根拠と改善案はタスクごとのブックのサマリー (詳細分析) にあります。'),
    ('凡例', 'このブックの見方 (平均・中央値・相対値・濃淡・下限)・シートの一覧・指標の一覧・元のブック。', '常に (最後のシート)', '－'),
]
CMP_HOW = [
    'タスクのブックを 2 つ以上作成したとき (同じ実行で作ったもの。-LatestPerService N のときはサービスごとに新しい N 件、-Service のときは指定した ECS サービスだけ) に、別のブック perf_summary_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx を作ります (フロントとバックの両方のときは perf_summary_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx)。',
    'タスクごとに、期間全体の値 (平均・95% 値・最大・合計など。下の表の「求め方」) を 1 つずつ求めます。値の無いタスク (元の CSV が無い・その期間にデータが無い) は、その指標の平均・中央値から除きます。',
    '平均 = サービス内のタスクの値の平均、中央値 = 小さい順に並べた真ん中の値 (偶数個なら真ん中の 2 つの平均)。中央値は 1 つのタスクだけ極端な値でも動きにくいため、サービスの代表値（通常時の水準）として比較するのに適しています。',
    '相対値 = サービスの平均 (または中央値) ÷ 基準。基準 = そのコンテナの全サービスの平均 (または中央値) の平均 (タスク数に関係なく、各サービスを同じ重みで扱う)。1.00 = 基準と同じ。',
    '濃淡: サービス間比較の相対値は 1.5 倍以上・0.67 倍以下をグレーに太字、1.2 倍以上・0.83 倍以下を薄いグレー (表示の小数 2 桁の値で判定)。タスク比較のタスクの値は、サービスの中央値から 50% 以上離れたもの (中央値が 0 のときは 0 以外) をグレーに太字、20% 以上を薄いグレー。',
    '下限: 比べる値の大きいほうが指標の下限より小さいときは、濃淡・サマリーの主な差・ばらつきの対象にしません (ごく小さい値どうしの倍率は意味が無いため)。',
]

GLOSSARY = [
    ('区間', '前回の取得から今回の取得までの間。累計のカウンターは前回からの増分 (Δ) を区間の値にします。値が減ったとき (再起動・統計のクリア) は、その回の値をそのまま増分とします。', 'データシート全般'),
    ('毎秒', '区間の増分 ÷ 経過秒。', 'データシート全般'),
    ('累計', '統計の有効化 (または JVM の起動) からの合計・最大。', 'データシート全般'),
    ('95% 値', '期間中の取得値を小さい順に並べたとき 95% の位置にある値。一時的なスパイク（突出値）に引きずられない「ほぼ最大」。', 'サマリー'),
    ('負荷中', 'JBoss の CPU 使用量が期間中の最大の 25% 以上 (かつ 0.05 コア以上) だった取得。推奨コア数の計算に使います。', 'サマリー (詳細分析: CPU)'),
    ('取り分', 'タスク定義から求めた、このコンテナが使える CPU (vCPU)。Fargate は CPU を上限 (クォータ) ではなくシェア (取り分の比率) で配分するため、ほかのコンテナが CPU を使っていないと取り分を超えて使えます。', '③CPUスケジューリング・④CPU判定'),
    ('vCPU・CPU ユニット', 'ECS の CPU の単位。1 vCPU = 1024 CPU ユニット。', 'サマリー・④CPU判定'),
    ('ActiveProcessorCount', 'JVM が前提にする CPU 数を指定する JVM オプション (-XX:ActiveProcessorCount=N)。GC・JIT・Undertow のスレッド数がこの数から決まります。', 'サマリー・④CPU判定'),
    ('ライブデータ量', 'GC で回収できない (使われ続けている) オブジェクトの量。期間の後半の GC 直後のヒープ・Old 使用量の最小値から推定します。最大ヒープはその 3〜4 倍が目安。', 'サマリー (詳細分析: ヒープ)・②GC（JFR）'),
    ('GC 時間率', '区間の GC の時間 ÷ 経過時間。アプリが止まっていた割合の目安で、5% 以上は注意。', '②ヒープ・GC（jstat）'),
    ('Young GC・Full GC・Concurrent GC', 'Young GC = 新しいオブジェクトの領域だけを回収、Full GC = ヒープ全体を回収 (長い停止、要対応)、Concurrent GC = アプリと並行して動く GC の処理 (G1 の並行マーキングなど)。jstat の CGC・CGCT はその中でアプリを止める停止 (G1 の Remark・Cleanup。1 回の並行マーキングで 2 回) の回数・時間で、並行して動く時間は含みません。', '②ヒープ・GC（jstat）・②GC（JFR）'),
    ('Humongous', 'G1 でリージョンの半分以上の大きさのオブジェクト。多いと GC が増えます。', '②GC（JFR）'),
    ('セーフポイント', 'JVM が全スレッドを一時停止させるタイミング (GC・最適化の取り消し・スレッドダンプなど)。停止はアプリの応答時間に表れます。', '②ヒープ・GC（jstat）・②JFR上位'),
    ('JIT・コードキャッシュ', 'JIT = 実行中にメソッドを機械語にコンパイルする仕組み (C1・C2)。コードキャッシュ = コンパイルしたコードの置き場。満杯になると JIT が止まります。', '②コードキャッシュ・②JVM統計（JFR）'),
    ('メタスペース', 'クラスの情報を置くヒープ外の領域。', '②ヒープ・GC（jstat）・②ヒープ（jcmd）'),
    ('NMT (Native Memory Tracking)', 'JVM のヒープ外を含むメモリの内訳を記録する機能。PERF_NMT=summary で有効になります (JVM が 5〜10% 重くなる)。', '②NMT'),
    ('RSS', 'プロセスが実際に使っている物理メモリ。コンテナのメモリ上限と比べます。', '③FD・TCP・②JVM統計（JFR）'),
    ('JFR (Java Flight Recorder)', 'JVM の記録機能。GC・CPU・ロック・I/O などのイベントを .jfr に記録します。perf-metrics.sh jfr-csv または -ConvertJfr で CSV にします。', '②GC（JFR）・②JVM統計（JFR）・②JFR上位・②JFR記録'),
    ('PSI', 'Pressure Stall Information。CPU を待った時間の割合 (some = 一部のタスクが待った、full = 全タスクが待った)。使える環境だけ。', '③CPUスケジューリング'),
    ('steal', 'ほかの VM に CPU を取られた時間の割合。多いとホストの CPU が混んでいます。', '③top概要・③CPUスケジューリング'),
    ('スロットリング', 'cgroup の CPU の上限 (クォータ) で止められた時間。', '③CPUスケジューリング・②JVM統計（JFR）'),
    ('非自発的なコンテキストスイッチ', 'スレッドが実行中に CPU の実行権を奪われた回数。多いと CPU が足りていません。', '③JBossスレッド'),
    ('ロードアベレージ', '実行中・実行待ち (・ディスク待ち) のプロセス数の平均 (1・5・15 分)。CPU 数より大きいと CPU の待ちがあります。', '③top概要・①JVM（CLI）'),
    ('IronJacamar', 'JBoss の JCA (接続プール) の実装。最大プールの既定値は 20、取得タイムアウトの既定値は 30000 ms。', '①DB接続プール'),
    ('Undertow・IO ワーカー', 'Undertow = JBoss の Web サーバー。IO ワーカー = その I/O スレッドと、リクエストを処理するタスクスレッド (default task-N)。', '①HTTP・①IOワーカー'),
    ('リトルの法則', '同時に使う数 = 取得の頻度 × 1 回の保持時間。必要な接続数の計算に使います。', 'サマリー (詳細分析: DB 接続プール)'),
    ('CLOSE_WAIT・TIME_WAIT', 'CLOSE_WAIT = 相手が切断したのに JBoss 側がまだ閉じていない接続 (増え続けるならクローズ漏れ)。TIME_WAIT = JBoss 側から閉じた後しばらく残る接続。', '③FD・TCP'),
    ('判断の確度', '詳細分析に使ったデータがそろっているか (高・中・低)。中・低のときは「追加を推奨するメトリクス」を集めると確度が上がります。', 'サマリー (詳細分析)'),
    ('ECS Exec', 'aws ecs execute-command で、動いているコンテナの中でコマンドを実行する機能。「追加を推奨するメトリクス」の「コンテナ内」のコマンドはこれで実行します (なお、標準運用の readonlyRootFilesystem: true のタスクでは ECS Exec を使用できません)。', 'サマリー (追加を推奨するメトリクス)'),
    ('perf-metrics.sh', 'コンテナの中で性能試験のメトリクスを集めるスクリプト。perf/ に CSV・collector.log・perf_meta.csv を書きます (status・cpu-check・jfr-csv・pack などのサブコマンドがあります)。', '全シート'),
]


def build(rep, out):
    wb = Workbook()
    # 既定のフォント (空のセル・既定の行の高さ) を Meiryo UI にする
    base = F(10)
    wb._fonts = IndexedList()
    wb._fonts.add(base)
    wb.remove(wb.active)
    ver = rep['version']
    today = datetime.date.today().strftime('%Y/%m/%d')

    # ---- 表紙 ----
    sh = Sheet(wb, '表紙', [26, 40, 40, 40], landscape=False)
    sh.title('性能試験メトリクス レポート 項目説明書',
             'New-PerfMetricsReport.ps1 ' + ver + ' が作成する Excel レポート (タスクごとの perf_report_<コンテナ>_<サービス>_<1行目の日時>-<最終行の日時>_<LOG_ID>.xlsx と、'
             'それらを比べる比較サマリー perf_summary_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx) の、シートと項目の説明です。')
    sh.heading('この説明書について')
    sh.kv([('対象のレポート', 'New-PerfMetricsReport.ps1 ' + ver + ' (perf-metrics.sh 3.0.0〜3.3.9 の収集結果を Excel にしたもの)', False),
           ('作成日', today, False),
           ('元のデータ', 'perf-metrics.sh がコンテナの perf/ に出力する CSV・collector.log・perf_meta.csv・jvm_info.txt', False),
           ('作り方', 'docs/make_report_item_guide.py がレポートのスクリプトから列の定義・強調表示の条件・凡例を読み、説明を付けて作成します。', False)])
    sh.heading('この説明書のシート')
    sh.table([('シート', 'key'), ('内容', 'text', 2), ('使いどころ', 'text')], [
        ('シート一覧', 'レポートのシート (最大 31) の内容・元のファイル・作られる条件・注意点。', 'どのシートを見ればよいかを探す'),
        ('サマリーの項目', 'サマリーの各セクション (所見・詳細分析・追加を推奨するメトリクスなど) の見方。', '結論と改善案を読む'),
        ('比較サマリーの項目', '別のブック (比較サマリー) のシート・比べ方・指標 (求め方・向き・下限)。', 'サービス間・タスク間の差を読む'),
        ('データシートの項目', '①〜③・収集ログの各列 (分類・見出し・元の列名・計算方法・説明・強調表示の条件)。オートフィルターで絞り込めます。', '列の意味・単位・計算方法を調べる'),
        ('判定基準', '所見の重要度・詳細分析の考え方・データシートで強調表示される条件。', '■ 要対応・▲ 注意の根拠を確かめる'),
        ('用語集', 'レポートで使う用語の説明。', '用語の意味を調べる'),
    ])
    sh.heading('表記')
    sh.kv([('ミッドナイトネイビーの見出し', 'シート名・区分・表の見出し (アクセント)', False),
           ('バーガンディの文字', '警告・注意 (判定のしきい値・強調表示される条件・取り扱いの注意)', True),
           ('濃いグレーの文字', '説明・値', False)])
    view = rep['legend'].get('このブックの見方')
    if view:
        sh.heading('レポートの共通の読み方')
        for p in view['paras']:
            sh.para(p.lstrip('・'), bullet=True)
        sh.row += 1
    cau = rep['legend'].get('注意事項')
    if cau:
        sh.heading('注意事項', warn=True)
        for p in cau['paras']:
            sh.para(p.lstrip('・'), warn=True, bullet=True)
        sh.row += 1
    sh.heading('最近の変更点 (' + ver + ' まで)')
    sh.table([('対象', 'key'), ('変更', 'text', 3)], [
        ('CSV の列とヘッダ (3.9.0)', '各 CSV のヘッダの列名で列を対応付けます (前後の空白・大文字小文字の違いを吸収し、列の並べ替え・列の追加があっても同じ項目を表示)。perf_meta.csv は perf-metrics.sh 3.1.0 から category,key,value の見出し付き (見出しの無い以前の形も読みます)。見出しが空・重複した列、閉じていない引用符は警告を出して読み続けます。'),
        ('ECS サービス横断評価', '比較サマリーの「サマリー」シートに「ECS サービス横断評価」を追加。サービス単位で全タスク・コンテナ (フロント・バック) の JVM ヒープ・DB 接続プール・CPU を横断確認し、同一タスク合算の競合・サービス全体の DB 最大接続数・設定不一致・タスク間の偏りを含めて評価・問題点・改善提案をまとめます。'),
        ('比較サマリーの再出力 (-SummaryFrom / -SummaryAll / -SummaryFiles)', '出力済みのタスクのレポート (.xlsx) に比較用の情報 (ダイジェスト) を埋め込み、後からフォルダー内のレポートを選び直して比較サマリーだけを再作成できるようにしました。'),
        ('対話モード・既定の出力先', '引数なしで実行すると対話ダイアログで新規作成 / 比較サマリー再出力・input/ 配下の zip・出力条件を選べます。-OutputPath 省略時の出力先はスクリプトと同じ階層の output/ です。'),
        ('-ChartTimeUnit・横広 1 列レイアウト', 'グラフ横軸の目盛り間隔を auto / 1h / 3h / 6h / 12h から指定可能。1h 指定時は時系列グラフを横広 1 列レイアウトで配置します。微小な正の値での Y 軸目盛り計算も堅牢化しました。'),
    ])

    # ---- シート一覧 ----
    sh = Sheet(wb, 'シート一覧', [5, 7, 20, 46, 30, 26, 52])
    sh.title('シート一覧', 'レポートのシートを並び順に載せます。元のファイルが無いシートは作られません (凡例のシートの一覧は、そのブックにあるシートだけ)。')
    rows = []
    for i, (kubun, name, files, cond, note) in enumerate(SHEETS, start=1):
        desc = rep['sheet_desc'].get(name)
        if name == 'サマリー':
            desc = '所見 (要対応・注意・参考)・④ の判定・詳細分析 (CPU・ヒープ・DB 接続プール)・追加を推奨するメトリクス・主要指標・データソース別・リスナー別・収集情報の抜粋'
        elif name == 'グラフ':
            desc = '①〜④ の時系列グラフ (時間軸は全グラフ共通) と、各グラフの下の概況 (グラフから読み取れる状況)'
        elif name == '凡例':
            desc = 'このブックの見方・シートの一覧・所見の判定・詳細分析の考え方・Container Insights との分担・注意事項'
        rows.append((i, kubun, name, desc or '', files, cond, note))
    sh.table([('No.', 'num'), ('区分', 'center'), ('シート名', 'key'), ('内容', 'text'), ('元のファイル', 'small'), ('作られる条件', 'text'), ('注意点', 'warn')],
             rows, group=lambda v: v[1], freeze=True, autofilter=True)
    sh.para('区分: ① jboss-cli (JBoss の統計)、② jstat・jcmd・JFR (JVM)、③ top・ps・/proc (OS から見たプロセス・スレッド・CPU の待ち)、④ CPU 数の判定 (-XX:ActiveProcessorCount)。', size=9)

    # ---- サマリーの項目 ----
    sh = Sheet(wb, 'サマリーの項目', [5, 30, 48, 26, 52, 52])
    sh.title('サマリーの項目', 'サマリー (先頭のシート) のセクションを上から順に載せます。データが無いセクションは作られません。')
    sh.table([('No.', 'num'), ('セクション', 'key'), ('内容', 'text'), ('列・表示', 'small'), ('読み方', 'text'), ('注意点', 'warn')],
             [(i,) + s for i, s in enumerate(SUMMARY, start=1)], group=lambda v: v[0], freeze=True)

    # ---- 比較サマリーの項目 (別のブック) ----
    sh = Sheet(wb, '比較サマリーの項目', [16, 34, 9, 10, 62, 16, 10, 16])
    sh.title('比較サマリーの項目', '比較サマリー (perf_summary_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx。タスクのブックを 2 つ以上作成したときに作る別のブック) のシート・比べ方・指標です。'
             'ECS サービス (intra-web / intra-api / inter-api / sf-api) 内のタスク間の比較と、サービスごとのタスクの平均・中央値によるサービス間の比較を載せます。')
    sh.heading('シート')
    sh.table([('シート', 'key', 2), ('内容', 'text', 3), ('作られる条件', 'text', 1), ('注意点', 'warn', 2)], CMP_SHEETS)
    sh.heading('比べ方')
    for p in CMP_HOW:
        sh.para(p, bullet=True)
    sh.row += 1
    sh.heading('指標', 'タスクごとに次の値を 1 つずつ求めます (レポートのスクリプトの $CmpDefs から読んでいます)。向き: ↑ = 値が大きいほど負荷・問題が大きい。グラフ: グラフのシートに載せる比較。')
    chart_text = {2: 'サービス間・タスク間', 1: 'サービス間', 0: '－'}
    rows = []
    for c in rep['cmp']:
        unit = c['unit'] or ('%' if c['fmt'] == 'pct' else '－')
        floor = ('%g%%' % (c['floor'] * 100)) if c['fmt'] == 'pct' else ('%g' % c['floor'])
        rows.append((c['cat'], c['label'], unit, FMT.get(c['fmt'], c['fmt']), c['desc'], '↑ 大きいほど負荷' if c['dir'] == 1 else '－', floor, chart_text.get(c['chart'], '－')))
    sh.table([('分類', 'key'), ('指標', 'text'), ('単位', 'center'), ('表示形式', 'center'), ('求め方', 'text'), ('向き', 'center'), ('下限', 'center'), ('グラフ', 'center')],
             rows, group=lambda v: v[0], freeze=False, autofilter=True)

    # ---- データシートの項目 ----
    sh = Sheet(wb, 'データシートの項目', [18, 16, 18, 24, 11, 30, 56, 26])
    sh.title('データシートの項目', 'データシート (時系列の表) の列を、レポートの並び順に載せます。分類 = 4 行目、項目 = 5 行目 (見出し)、元の列名・計算式 = 6 行目。元の CSV に無い列・値の無い列 (一部のシート) は作られません。強調表示の条件は、レポートのセルが濃淡で表示される条件です。')
    rows = []
    missing = []
    for s in rep['sheets']:
        name = s['name']
        cfs = {}
        bars = set()
        for cf in s['cfs']:
            if cf['kind'] == 'bar':
                bars.add(cf['id'])
            else:
                cfs.setdefault(cf['id'], []).append(cf)
        cols = list(s['cols'])
        cols += dynamic_rows(name)
        for c in cols:
            d = DESC.get(name, {}).get(c['id'])
            if c['id'] == 't' and d is None and c['op'] == 'time':
                d = T_DESC
            if d is None and 'desc' in c:
                d = c['desc']
            if d is None:
                missing.append(name + ' ' + c['id'])
                d = c['cat'] + 'の' + c['label'] + '。'
            ex = EXTRA.get((name, c['id']))
            if ex:
                d += '\n' + ex
            fm = FMT.get(c['fmt'], c['fmt'])
            if c['id'] in bars:
                fm += '・データバー'
            warn = '\n'.join(t for t in (cf_text(x, c['fmt']) for x in cfs.get(c['id'], [])) if t)
            rows.append((name, c['cat'], c['label'], c['key'], fm, calc_text(c), d, warn or None))
    sh.table([('シート', 'key'), ('分類', 'text'), ('項目', 'text'), ('元の列名・計算式', 'small'), ('表示形式', 'center'), ('計算方法', 'small'), ('説明', 'text'), ('強調表示の条件', 'warn')],
             rows, group=lambda v: v[0], freeze=True, autofilter=True)
    sh.para('「区間」= 前回の取得からの増分 (Δ)、「÷経過」= 1 秒あたり。累計のカウンターが減ったとき (再起動・統計のクリア) は、その回の値をそのまま増分とします。', size=9)
    sh.para('②NMT・②スレッド状態・③JBossスレッドの分類・用途ごとの列は、データにある分類・用途だけが作られます (この表には取りうるものを載せています)。', size=9)

    # ---- 判定基準 ----
    sh = Sheet(wb, '判定基準', [24, 74, 64], tab=WARN)
    sh.title('判定基準', 'サマリーの所見の重要度と詳細分析の評価の基準、データシートで強調表示される条件です (レポートの凡例と同じ内容)。')
    for title in ('所見の判定', '詳細分析の考え方'):
        sec = rep['legend'].get(title)
        if not sec:
            continue
        sh.heading(title)
        sh.table([(sec['head'][0], 'key'), (sec['head'][1], 'text'), (sec['head'][2], 'warn')], [tuple(r) for r in sec['rows']])
    sh.heading('データシートで強調表示される条件', 'レポートのデータシートのセルが、次の条件で濃淡 (要対応 = 濃いグレーに白い太字、注意 = グレーに太字、参考 = 薄いグレー) で表示されます。', warn=False)
    cf_rows = []
    for s in rep['sheets']:
        cols = {c['id']: c for c in list(s['cols']) + dynamic_rows(s['name'])}
        for cf in s['cfs']:
            c = cols.get(cf['id'])
            t = cf_text(cf, c['fmt'] if c else '')
            if t and c:
                cf_rows.append((s['name'], c['cat'] + ' / ' + c['label'], t))
    sh.table([('シート', 'key'), ('項目 (分類 / 見出し)', 'text'), ('条件 → 重要度', 'warn')], cf_rows, group=lambda v: v[0], freeze=False)

    # ---- 用語集 ----
    sh = Sheet(wb, '用語集', [30, 86, 44])
    sh.title('用語集', 'レポートで使う用語です。')
    sh.table([('用語', 'key'), ('説明', 'text'), ('主なシート', 'small')], GLOSSARY, group=lambda v: v[0], freeze=True, autofilter=True)

    wb.active = 0
    wb.properties.title = '性能試験メトリクス レポート 項目説明書'
    wb.properties.subject = 'New-PerfMetricsReport.ps1 ' + ver
    wb.properties.creator = 'make_report_item_guide.py'
    wb.properties.lastModifiedBy = 'make_report_item_guide.py'
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    wb.save(out)
    return missing


def write_base64(xlsx):
    with open(xlsx, 'rb') as f:
        data = f.read()
    b64 = base64.b64encode(data).decode('ascii')
    lines = [b64[i:i + 76] for i in range(0, len(b64), 76)]
    txt = os.path.splitext(xlsx)[0] + '_base64.txt'
    with open(txt, 'w', encoding='ascii', newline='\n') as f:
        f.write('\n'.join(lines) + '\n')
    # 復元の確認: 改行を含む Base64 から元のファイルに戻るか
    with open(txt, encoding='ascii') as f:
        back = base64.b64decode(''.join(f.read().split()))
    if hashlib.sha256(back).hexdigest() != hashlib.sha256(data).hexdigest():
        raise SystemExit('Base64 の復元の確認に失敗しました: ' + txt)
    return txt, hashlib.sha256(data).hexdigest().upper(), len(data)


def main():
    ap = argparse.ArgumentParser(description='Build the item guide of the report (.xlsx) and its Base64 text.')
    ap.add_argument('--out', default=DEFAULT_OUT)
    ap.add_argument('--strict', action='store_true', help='exit 1 when a column has no explanation in DESC')
    a = ap.parse_args()
    rep = read_report()
    missing = build(rep, a.out)
    txt, sha, size = write_base64(a.out)
    ncols = sum(len(s['cols']) for s in rep['sheets'])
    print('created: %s (%d bytes, SHA-256 %s)' % (a.out, size, sha))
    print('created: %s' % txt)
    print('report %s: %d data sheets, %d columns read' % (rep['version'], len(rep['sheets']), ncols))
    print('comparison summary: %d metrics read' % len(rep['cmp']))
    for m in missing:
        print('no explanation in DESC: ' + m, file=sys.stderr)
    if rep['cmp_unread']:
        print('CmpDef lines not read: %d' % rep['cmp_unread'], file=sys.stderr)
        missing.append('CmpDef')
    if rep['sheets_unread']:
        print('data sheets not read: %s' % ', '.join(rep['sheets_unread']), file=sys.stderr)
        missing.append('sheets')
    if missing and a.strict:
        sys.exit(1)


if __name__ == '__main__':
    main()
