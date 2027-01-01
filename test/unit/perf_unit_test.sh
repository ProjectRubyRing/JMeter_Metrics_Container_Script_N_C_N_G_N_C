#!/bin/bash
# =============================================================================
# perf_unit_test.sh : perf-metrics.sh の解析部分 (awk) と判定の単体試験 (Docker・JBoss 不要。Linux / WSL)
#
#   usage: test/unit/perf_unit_test.sh [awk...]
#          awk 既定: gawk (UBI 9 の awk) mawk "busybox awk" (入っているものだけ)
#
# 入力は test/fixtures の実物の出力 (WildFly 35 = EAP 8.1 と同じ WildFly Core 27 系の jboss-cli 応答、
# Red Hat OpenJDK 21.0.12.1 の jcmd、procps-ng 3.3.17 = RHEL 9 と同じ版の top / ps)。
# =============================================================================
# shellcheck disable=SC2034
set -u
REPO=$(cd "$(dirname "$0")/../.." && pwd)
PM="$REPO/docker/base/perf-metrics.sh"
FX="$REPO/test/fixtures"
AWKS=("$@")
if [ ${#AWKS[@]} -eq 0 ]; then
  for a in gawk mawk "busybox awk"; do command -v "${a%% *}" >/dev/null 2>&1 && AWKS+=("$a"); done
fi
PASS=0; FAIL=0
ok()   { PASS=$((PASS + 1)); echo "    ok   $*"; }
ng()   { FAIL=$((FAIL + 1)); echo "    FAIL $*"; }
check(){ if eval "$2"; then ok "$1"; else ng "$1   [cond: $2]"; fi; }
# CSV の列を見出しの名前で取る (引用符付きの列にも対応): col <file> <行番号(2=最初のデータ)> <列名>
col() { python3 - "$1" "$2" "$3" <<'PY'
import csv, sys
rows = list(csv.reader(open(sys.argv[1], encoding="utf-8")))
h = rows[0]; r = rows[int(sys.argv[2]) - 1]
print(r[h.index(sys.argv[3])] if sys.argv[3] in h else "<no-col>")
PY
}
rows() { echo $(( $(wc -l < "$1") - 1 )); }
wellformed() { python3 - "$1" <<'PY'
import csv, sys
rows = list(csv.reader(open(sys.argv[1], encoding="utf-8")))
sys.exit(0 if rows and all(len(r) == len(rows[0]) for r in rows) else 1)
PY
}

# perf-metrics.sh の変数 (awk プログラム) を読み込む (関数・既定値の定義だけで終わる)
# shellcheck disable=SC1090
. "$PM"

for AWK in "${AWKS[@]}"; do
  echo "################ awk: $AWK"
  T=$(mktemp -d /tmp/pmu.XXXXXX)

  echo "  [1] ① jboss-cli の応答 (WildFly 35) → CSV"
  printf '%s\n' "$PM_CLI_AWK" > "$T/cli.awk"
  $AWK -v mode=header -v dir="$T" -f "$T/cli.awk" /dev/null
  check "見出しだけの CSV を 7 つ作る" '[ "$(ls "$T"/cli_*.csv | wc -l)" = 7 ] && [ "$(rows "$T/cli_jvm.csv")" = 0 ]'
  $AWK -v ts="2026-10-24 22:13:00" -v epoch=1792847580 -v cli_ms=215 -v ok=1 -v pid=152 -v osthr=84 -v dir="$T" \
       -v enlist="$T/enable" -v failf="$T/fail" -v metaf="$T/meta.csv" -f "$T/cli.awk" "$FX/cli/sample_wildfly35.out"
  for f in "$T"/cli_*.csv; do wellformed "$f" || ng "$(basename "$f") の列数がそろっていない"; done
  check "データソース 2 行 (ExampleDS / ExampleXADS)" '[ "$(rows "$T/cli_datasource.csv")" = 2 ] && [ "$(col "$T/cli_datasource.csv" 2 ds_name)" = ExampleDS ] && [ "$(col "$T/cli_datasource.csv" 3 ds_type)" = xa ]'
  check "プール統計の値 (使用中 5・アクティブ 12・最大使用 12)" '[ "$(col "$T/cli_datasource.csv" 2 InUseCount)" = 5 ] && [ "$(col "$T/cli_datasource.csv" 2 ActiveCount)" = 12 ] && [ "$(col "$T/cli_datasource.csv" 2 MaxUsedCount)" = 12 ]'
  check "XA の commit 回数 (515)・L の付いた数値を数値に" '[ "$(col "$T/cli_datasource.csv" 3 XACommitCount)" = 515 ] && [ "$(col "$T/cli_datasource.csv" 3 AverageBlockingTime)" = 17 ]'
  check "属性ごとの読み取り (JNDI 名)・未定義 (最大プール) は空欄" '[ "$(col "$T/cli_datasource.csv" 2 jndi_name)" = java:jboss/datasources/ExampleDS ] && [ "$(col "$T/cli_datasource.csv" 2 max_pool_size)" = "" ]'
  check "HTTP リスナー (http 3106 件・https 0 件)、転送量の列は持たない" '[ "$(col "$T/cli_undertow.csv" 2 request-count)" = 3106 ] && [ "$(col "$T/cli_undertow.csv" 3 listener_type)" = https ] && ! head -1 "$T/cli_undertow.csv" | grep -q bytes'
  check "統計の有効化の状態 (式を解決した \"true\")" '[ "$(col "$T/cli_undertow.csv" 2 statistics_enabled)" = true ]'
  check "セッション (perftest.war 3230)" '[ "$(col "$T/cli_session.csv" 2 active-sessions)" = 3230 ] && [ "$(col "$T/cli_session.csv" 2 context-root)" = /perftest ]'
  check "IO ワーカー (I/O 8・最大 64・接続 0)" '[ "$(col "$T/cli_io_worker.csv" 2 io-thread-count)" = 8 ] && [ "$(col "$T/cli_io_worker.csv" 2 max-pool-size)" = 64 ] && [ "$(col "$T/cli_io_worker.csv" 2 connection-count)" = 0 ]'
  check "スレッドプール 3 行 (ejb3 の最大 10)" '[ "$(rows "$T/cli_threadpool.csv")" = 3 ] && [ "$(col "$T/cli_threadpool.csv" 2 pool_type)" = ejb3 ] && [ "$(col "$T/cli_threadpool.csv" 2 max)" = 10 ]'
  check "トランザクション (commit 808・統計 true)" '[ "$(col "$T/cli_transactions.csv" 2 number-of-committed-transactions)" = 808 ] && [ "$(col "$T/cli_transactions.csv" 2 statistics_enabled)" = true ]'
  check "JVM (running・ライブ 70・OS 84・ピーク 145・クラス 15487・ダイレクト 84)" '[ "$(col "$T/cli_jvm.csv" 2 server_state)" = running ] && [ "$(col "$T/cli_jvm.csv" 2 live_threads)" = 70 ] && [ "$(col "$T/cli_jvm.csv" 2 os_threads)" = 84 ] && [ "$(col "$T/cli_jvm.csv" 2 peak_threads)" = 145 ] && [ "$(col "$T/cli_jvm.csv" 2 loaded_classes)" = 15487 ] && [ "$(col "$T/cli_jvm.csv" 2 direct_count)" = 84 ]'
  check "ヒープ (MBean)・CPU 数・ロードアベレージ" '[ "$(col "$T/cli_jvm.csv" 2 heap_used)" = 196294416 ] && [ "$(col "$T/cli_jvm.csv" 2 available_processors)" = 4 ] && [ "$(col "$T/cli_jvm.csv" 2 system_load_average)" = 1.34 ]'
  check "失敗したブロック (thr.daemon) は空欄にして記録" '[ "$(col "$T/cli_jvm.csv" 2 daemon_threads)" = "" ] && grep -q "thr.daemon" "$T/fail"'
  check "統計が有効なデータソースは有効化リストに載らない" '[ ! -s "$T/enable" ]'
  : > "$T/empty"
  $AWK -v ts="2026-10-24 22:13:10" -v epoch=1792847590 -v cli_ms="" -v ok=0 -v pid=152 -v osthr=90 -v dir="$T" -v enlist="" -v failf="" -v metaf="$T/meta.csv" -f "$T/cli.awk" "$T/empty"
  check "応答が無い回は JVM の行だけ (OS スレッド数は書く)" '[ "$(rows "$T/cli_datasource.csv")" = 2 ] && [ "$(rows "$T/cli_jvm.csv")" = 2 ] && [ "$(col "$T/cli_jvm.csv" 3 os_threads)" = 90 ] && [ "$(col "$T/cli_jvm.csv" 3 cli_ok)" = 0 ]'
  sed -e 's/"statistics-enabled" => true/"statistics-enabled" => false/' "$FX/cli/sample_wildfly35.out" > "$T/off.out"
  $AWK -v ts=t -v epoch=1 -v cli_ms=1 -v ok=1 -v pid=1 -v osthr=1 -v dir="$T" -v enlist="$T/enable2" -v failf="" -v metaf="$T/meta.csv" -f "$T/cli.awk" "$T/off.out"
  check "統計が無効なデータソースを有効化リストへ (種類<TAB>名前)" 'grep -qx "data-source	ExampleDS" "$T/enable2" && grep -qx "xa-data-source	ExampleXADS" "$T/enable2"'
  # 実際の応答: 統計が無効なプールは InUseCount 等が undefined で返る (B7)
  mkdir -p "$T/undef"
  sed -e 's/"statistics-enabled" => true/"statistics-enabled" => false/' -e 's/"InUseCount" => [0-9]*/"InUseCount" => undefined/' "$FX/cli/sample_wildfly35.out" > "$T/undef.out"
  $AWK -v mode=header -v dir="$T/undef" -f "$T/cli.awk" /dev/null
  $AWK -v ts=t -v epoch=1 -v cli_ms=1 -v ok=1 -v pid=1 -v osthr=1 -v dir="$T/undef" -v enlist="$T/enable3" -v failf="" -v metaf="$T/meta.csv" -f "$T/cli.awk" "$T/undef.out"
  check "InUseCount が undefined で統計が無効なプールも有効化リストへ (CSV 行は書かない)" 'grep -qx "data-source	ExampleDS" "$T/enable3" && grep -qx "xa-data-source	ExampleXADS" "$T/enable3" && [ "$(rows "$T/undef/cli_datasource.csv")" = 0 ]'
  check "接続検証の列は末尾にあり、古い応答では空欄" '[ "$(col "$T/cli_datasource.csv" 2 validate_on_match)" = "" ] && [ "$(col "$T/cli_datasource.csv" 2 no_tx_separate_pool)" = "" ]'
  mkdir -p "$T/cfg"
  cat > "$T/cfg.out" <<'EOF'
PERF_B dsp.xa
{
    "outcome" => "success",
    "result" => [{
        "address" => [("subsystem" => "datasources"), ("xa-data-source" => "INF_DATA_SOURCE")],
        "outcome" => "success",
        "result" => { "InUseCount" => 1, "statistics-enabled" => true }
    }]
}
PERF_B dsa.xa.validate-on-match
{
    "outcome" => "success",
    "result" => [{
        "address" => [("subsystem" => "datasources"), ("xa-data-source" => "INF_DATA_SOURCE")],
        "outcome" => "success",
        "result" => true
    }]
}
PERF_B dsa.xa.background-validation
{
    "outcome" => "success",
    "result" => [{
        "address" => [("subsystem" => "datasources"), ("xa-data-source" => "INF_DATA_SOURCE")],
        "outcome" => "success",
        "result" => true
    }]
}
PERF_B dsa.xa.background-validation-millis
{
    "outcome" => "success",
    "result" => [{
        "address" => [("subsystem" => "datasources"), ("xa-data-source" => "INF_DATA_SOURCE")],
        "outcome" => "success",
        "result" => 60000L
    }]
}
PERF_B dsa.xa.idle-timeout-minutes
{
    "outcome" => "success",
    "result" => [{
        "address" => [("subsystem" => "datasources"), ("xa-data-source" => "INF_DATA_SOURCE")],
        "outcome" => "success",
        "result" => 300
    }]
}
PERF_B dsa.xa.use-fast-fail
{
    "outcome" => "success",
    "result" => [{
        "address" => [("subsystem" => "datasources"), ("xa-data-source" => "INF_DATA_SOURCE")],
        "outcome" => "success",
        "result" => false
    }]
}
PERF_B dsa.xa.no-tx-separate-pool
{
    "outcome" => "success",
    "result" => [{
        "address" => [("subsystem" => "datasources"), ("xa-data-source" => "INF_DATA_SOURCE")],
        "outcome" => "success",
        "result" => true
    }]
}
EOF
  $AWK -v mode=header -v dir="$T/cfg" -f "$T/cli.awk" /dev/null
  $AWK -v ts=t -v epoch=1 -v cli_ms=1 -v ok=1 -v pid=1 -v osthr=1 -v dir="$T/cfg" -v enlist="" -v failf="" -v metaf="$T/meta.csv" -f "$T/cli.awk" "$T/cfg.out"
  check "接続検証の設定をデータソース行へ書く" '[ "$(col "$T/cfg/cli_datasource.csv" 2 ds_name)" = INF_DATA_SOURCE ] && [ "$(col "$T/cfg/cli_datasource.csv" 2 validate_on_match)" = true ] && [ "$(col "$T/cfg/cli_datasource.csv" 2 background_validation)" = true ] && [ "$(col "$T/cfg/cli_datasource.csv" 2 background_validation_millis)" = 60000 ] && [ "$(col "$T/cfg/cli_datasource.csv" 2 idle_timeout_minutes)" = 300 ] && [ "$(col "$T/cfg/cli_datasource.csv" 2 use_fast_fail)" = false ] && [ "$(col "$T/cfg/cli_datasource.csv" 2 no_tx_separate_pool)" = true ]'
  printf 'PERF_S 1\nPERF_B m.product-version\n{\n    "outcome" => "success",\n    "result" => "8.1.0.GA"\n}\nPERF_B m.config-file\n{\n    "outcome" => "success",\n    "result" => "/opt/jboss-eap/standalone/configuration/standalone.xml"\n}\nPERF_E 1\n' > "$T/meta.out"
  $AWK -v mode=meta -v metaf="$T/meta.csv" -v dir="$T" -f "$T/cli.awk" "$T/meta.out"
  check "管理モデルの情報を perf_meta.csv の形で" 'grep -qx "jboss,product-version,8.1.0.GA" "$T/meta.csv" && grep -q "^jboss,config-file,/opt/jboss-eap" "$T/meta.csv"'
  cat > "$T/lex_esc.out" <<'EOF'
PERF_S 1
PERF_B m.server-name
{
    "outcome" => "success",
    "result" => "a\\\"b\\c"
}
PERF_E 1
EOF
  cat > "$T/meta_esc.exp" <<'EOF'
jboss,server-name,"a\""b\c"
EOF
  : > "$T/meta_esc.csv"
  $AWK -v mode=meta -v metaf="$T/meta_esc.csv" -v dir="$T" -f "$T/cli.awk" "$T/lex_esc.out"
  check "DMR 文字列中の連続バックスラッシュ+引用符 (\\\\\\\") を正しく解析" 'cmp -s "$T/meta_esc.csv" "$T/meta_esc.exp"'
  # srv.state 完了後や PERF_F 後に PERF_B 無しで別応答が続いても server_state を上書きしない
  mkdir -p "$T/iso"
  $AWK -v mode=header -v dir="$T/iso" -f "$T/cli.awk" /dev/null
  cat > "$T/iso/bleed.out" <<'EOF'
PERF_S 10
PERF_B srv.state
{
    "outcome" => "success",
    "result" => "running"
}
{
    "outcome" => "success",
    "result" => 1009L
}
PERF_E 10
EOF
  $AWK -v ts="2026-10-24 22:14:00" -v epoch=1792847640 -v cli_ms=200 -v ok=1 -v seq=10 -v pid=152 -v osthr=84 -v dir="$T/iso" -v enlist="" -v failf="" -v metaf="$T/iso/meta.csv" -f "$T/cli.awk" "$T/iso/bleed.out"
  check "PERF_B 無しの後続 DMR 応答で直前ブロック (srv.state) を上書きしない" 'wellformed "$T/iso/cli_jvm.csv" && [ "$(col "$T/iso/cli_jvm.csv" 2 server_state)" = running ]'
  cat > "$T/iso/fail_bleed.out" <<'EOF'
PERF_S 11
PERF_B srv.state
PERF_F srv.state
{
    "outcome" => "success",
    "result" => 1026L
}
PERF_E 11
EOF
  $AWK -v ts="2026-10-24 22:14:10" -v epoch=1792847650 -v cli_ms=200 -v ok=1 -v seq=11 -v pid=152 -v osthr=84 -v dir="$T/iso" -v enlist="" -v failf="" -v metaf="$T/iso/meta.csv" -f "$T/cli.awk" "$T/iso/fail_bleed.out"
  check "PERF_F 後の迷子 DMR 応答を失敗ブロック (srv.state) に取り込まない" 'wellformed "$T/iso/cli_jvm.csv" && [ "$(col "$T/iso/cli_jvm.csv" 3 server_state)" = "" ]'
  # ok=0 のときは cli.out に途中応答が残っていても cli_jvm.csv に CLI 解析値を出さず OS スレッド数のみ記録
  $AWK -v ts="2026-10-24 22:14:20" -v epoch=1792847660 -v cli_ms=30000 -v ok=0 -v seq=7 -v pid=152 -v osthr=91 -v dir="$T/iso" -v enlist="" -v failf="" -v metaf="$T/iso/meta.csv" -f "$T/cli.awk" "$FX/cli/sample_wildfly35.out"
  check "ok=0 のときは途中応答があっても server_state 等を空欄にし列数 28 を保つ" 'wellformed "$T/iso/cli_jvm.csv" && [ "$(col "$T/iso/cli_jvm.csv" 4 cli_ok)" = 0 ] && [ "$(col "$T/iso/cli_jvm.csv" 4 server_state)" = "" ] && [ "$(col "$T/iso/cli_jvm.csv" 4 live_threads)" = "" ] && [ "$(col "$T/iso/cli_jvm.csv" 4 pid)" = 152 ] && [ "$(col "$T/iso/cli_jvm.csv" 4 os_threads)" = 91 ]'
  # seq 指定時は該当シーケンス (PERF_S <seq> .. PERF_E <seq>) のみ解析する
  cat > "$T/iso/seq.out" <<'EOF'
PERF_S 6
PERF_B srv.state
{
    "outcome" => "success",
    "result" => "reload-required"
}
PERF_E 6
PERF_S 7
PERF_B srv.state
{
    "outcome" => "success",
    "result" => "running"
}
PERF_E 7
EOF
  $AWK -v ts="2026-10-24 22:14:30" -v epoch=1792847670 -v cli_ms=100 -v ok=1 -v seq=7 -v pid=152 -v osthr=85 -v dir="$T/iso" -v enlist="" -v failf="" -v metaf="$T/iso/meta.csv" -f "$T/cli.awk" "$T/iso/seq.out"
  check "seq 指定時は別シーケンスの残留応答を無視する" '[ "$(col "$T/iso/cli_jvm.csv" 5 server_state)" = running ]'
  # bytes { ... } を含む DMR 応答やカンマ付き文字列でも括弧ズレ・CSV 列ズレを起こさない
  cat > "$T/iso/bytes_comma.out" <<'EOF'
PERF_S 8
PERF_B tx
{
    "outcome" => "success",
    "result" => {
        "raw-bytes" => bytes { 0x01, 0x02 },
        "statistics-enabled" => "true",
        "number-of-transactions" => 12L
    }
}
PERF_B srv.state
{
    "outcome" => "success",
    "result" => "a,b"
}
PERF_E 8
EOF
  $AWK -v ts="2026-10-24 22:14:40" -v epoch=1792847680 -v cli_ms=100 -v ok=1 -v seq=8 -v pid=152 -v osthr=85 -v dir="$T/iso" -v enlist="" -v failf="" -v metaf="$T/iso/meta.csv" -f "$T/cli.awk" "$T/iso/bytes_comma.out"
  check "bytes { ... } やカンマを含む値でも DMR 解析・CSV 列数が崩れない" 'wellformed "$T/iso/cli_transactions.csv" && wellformed "$T/iso/cli_jvm.csv" && [ "$(col "$T/iso/cli_transactions.csv" 2 number-of-transactions)" = 12 ] && [ "$(col "$T/iso/cli_jvm.csv" 6 server_state)" = "a,b" ]'

  echo "  [2] ② jstat (カスタムオプション perfgc と標準の -gc) → CSV"
  (
    PATH="$(dirname "$(command -v ${AWK%% *})"):$PATH"
    printf '%s\n' \
      'Timestamp         S0C         S1C         S0U         S1U          EC           EU           OC           OU          MC         MU       CCSC      CCSU     YGC     YGCT     FGC    FGCT     CGC    CGCT       GCT       SPN       SPT        SPS     THR   DTHR   PTHR     CLS   UCLS     CMP      CMPT LGCC' \
      '           82.6         0.0      9216.0         0.0      9216.0      68608.0      58368.0     416768.0     285184.1    86272.0    83703.2   11072.0   10015.2    554     2.909     0     0.000   138     0.402     3.310      729     3.414      0.154     85     24    165   15517      0   11879    23.915 G1 Evacuation Pause' \
      '           87.6         0.0      9216.0         0.0      9216.0      68608.0      58368.0     416768.0     285184.1    86272.0    83703.2   11072.0   10015.2    554     2.909     1     0.120   138     0.402     3.430      731     3.534      0.155     85     24    165   15517      0   11879    23.915 Metadata GC Threshold' \
      | PM_JPID=152 pm_jstat_csv "$T/jstat.csv"
    # B2: 旧版で書き始めたファイル (見出しに pid が無い) には、見出しを変えず pid も書かない
    printf 'timestamp,epoch,uptime_s,S0C,GCT\n' > "$T/jstat_old.csv"
    printf '%s\n' 'Timestamp S0C GCT' '  5.0 1.0 0.5' | PM_JPID=152 pm_jstat_csv "$T/jstat_old.csv"
    printf '%s\n' \
      'Timestamp           S0C         S1C         S0U         S1U          EC           EU           OC           OU          MC         MU       CCSC      CCSU     YGC     YGCT     FGC    FGCT     CGC    CGCT       GCT   ' \
      '           10.8         0.0      2048.0         0.0      2048.0       7168.0       2048.0      67584.0      33238.7    12928.0    12701.9    1536.0    1432.7     36     0.095     0     0.000    20     0.019     0.113' \
      '           11.8         -           -           -           -       11264.0       1024.0      64512.0      39482.9    12928.0    12701.9    1536.0    1432.7     40     0.102     0     0.000    22     0.020     0.122' \
      | pm_jstat_csv "$T/jstat_gc.csv"
  )
  check "perfgc: 列数がそろい、GC の原因 (空白を含む) を 1 列に" 'wellformed "$T/jstat.csv" && [ "$(col "$T/jstat.csv" 2 LGCC)" = "G1 Evacuation Pause" ] && [ "$(col "$T/jstat.csv" 3 LGCC)" = "Metadata GC Threshold" ]'
  check "perfgc: セーフポイント・スレッド・JIT の列" '[ "$(col "$T/jstat.csv" 2 SPN)" = 729 ] && [ "$(col "$T/jstat.csv" 2 THR)" = 85 ] && [ "$(col "$T/jstat.csv" 2 CMPT)" = 23.915 ] && [ "$(col "$T/jstat.csv" 2 uptime_s)" = 82.6 ]'
  check "B2: 新しいファイルは見出しの末尾に pid、各行の末尾に JBoss の PID" '[ "$(head -n 1 "$T/jstat.csv" | awk -F, "{print \$NF}")" = pid ] && [ "$(col "$T/jstat.csv" 2 pid)" = 152 ] && [ "$(col "$T/jstat.csv" 3 pid)" = 152 ]'
  check "B2: 見出しに pid の無い既存ファイルは見出しを変えず、行にも pid を足さない" '[ "$(head -n 1 "$T/jstat_old.csv")" = "timestamp,epoch,uptime_s,S0C,GCT" ] && wellformed "$T/jstat_old.csv" && [ "$(col "$T/jstat_old.csv" 2 GCT)" = 0.5 ]'
  check "-gc (予備): 最後の列 GCT・値の無い列 (-) もずらさない" 'wellformed "$T/jstat_gc.csv" && [ "$(col "$T/jstat_gc.csv" 2 GCT)" = 0.113 ] && [ "$(col "$T/jstat_gc.csv" 3 S0C)" = - ] && [ "$(col "$T/jstat_gc.csv" 3 GCT)" = 0.122 ]'

  echo "  [3] ② jcmd -f (GC.heap_info・Compiler.codecache・VM.native_memory・Thread.print) → CSV"
  for h in "$PM_JCMD_HEAP_H:jvm_jcmd_heap" "$PM_JCMD_CC_H:jvm_codecache" "$PM_JCMD_NMT_H:jvm_nmt" "$PM_JCMD_TS_H:jvm_thread_states"; do
    printf '%s\n' "${h%%:*}" > "$T/${h##*:}.csv"
  done
  $AWK -v ts="2026-10-24 22:13:00" -v epoch=1792847580 -v ms=120 -v dir="$T" "$PM_JCMD_AWK" "$FX/jcmd/jcmd_f_wildfly35.out"
  for f in jvm_jcmd_heap jvm_codecache jvm_nmt jvm_thread_states; do wellformed "$T/$f.csv" || ng "$f.csv の列数がそろっていない"; done
  check "ヒープ (G1・合計 449536K・使用 225966K・リージョン 1024K・young 37)" '[ "$(col "$T/jvm_jcmd_heap.csv" 2 gc)" = G1 ] && [ "$(col "$T/jvm_jcmd_heap.csv" 2 heap_total_kb)" = 449536 ] && [ "$(col "$T/jvm_jcmd_heap.csv" 2 heap_used_kb)" = 225966 ] && [ "$(col "$T/jvm_jcmd_heap.csv" 2 region_size_kb)" = 1024 ] && [ "$(col "$T/jvm_jcmd_heap.csv" 2 young_regions)" = 37 ]'
  check "メタスペース (使用 83345K・class space 10008K)" '[ "$(col "$T/jvm_jcmd_heap.csv" 2 metaspace_used_kb)" = 83345 ] && [ "$(col "$T/jvm_jcmd_heap.csv" 2 class_used_kb)" = 10008 ]'
  check "コードキャッシュ (3 区画 + 合計 245760K・nmethods 8839・full 0)" '[ "$(rows "$T/jvm_codecache.csv")" = 4 ] && [ "$(col "$T/jvm_codecache.csv" 5 size_kb)" = 245760 ] && [ "$(col "$T/jvm_codecache.csv" 5 nmethods)" = 8839 ] && [ "$(col "$T/jvm_codecache.csv" 5 full_count)" = 0 ] && [ "$(col "$T/jvm_codecache.csv" 2 segment)" = "non-profiled nmethods" ]'
  check "NMT (Total 2171101K / 699649K・Java Heap 524288K)" '[ "$(col "$T/jvm_nmt.csv" 2 category)" = Total ] && [ "$(col "$T/jvm_nmt.csv" 2 reserved_kb)" = 2171101 ] && [ "$(col "$T/jvm_nmt.csv" 2 committed_kb)" = 699649 ] && [ "$(col "$T/jvm_nmt.csv" 3 category)" = "Java Heap" ] && [ "$(col "$T/jvm_nmt.csv" 3 reserved_kb)" = 524288 ]'
  check "スレッドの状態 (Java スレッド 72 本・default task 14 本)" '[ "$(col "$T/jvm_thread_states.csv" 2 group)" = all ] && [ "$(col "$T/jvm_thread_states.csv" 2 total)" = 72 ] && grep -q ",http-task,14," "$T/jvm_thread_states.csv"'
  check "状態の内訳の合計 = 全体" 'python3 -c "import csv,sys; r=[x for x in csv.DictReader(open(\"$T/jvm_thread_states.csv\")) if x[\"group\"]==\"all\"][0]; sys.exit(0 if sum(int(r[k]) for k in (\"runnable\",\"blocked\",\"waiting\",\"timed_waiting\"))<=int(r[\"total\"]) else 1)"'
  check "待機中のプールスレッドは busy に数えない (http-task の busy < 全体)" 'python3 -c "import csv,sys; r=[x for x in csv.DictReader(open(\"$T/jvm_thread_states.csv\")) if x[\"group\"]==\"http-task\"][0]; sys.exit(0 if int(r[\"busy\"])<int(r[\"total\"]) else 1)"'
  check "IdleRemover (プールの管理スレッド) を DB 接続待ちに数えない" '! grep -q ",db-pool-wait," "$T/jvm_thread_states.csv" || [ "$(grep ",db-pool-wait," "$T/jvm_thread_states.csv" | cut -d, -f4)" -lt 3 ]'
  # 3.2.0: JIT コンパイラ (C1・C2) と JFR のスレッドは /proc と同じく jit・jfr (以前は jvm)。
  # GC のスレッドは Thread.print では Java スレッドではない (#番号・状態が無い) ため数えない
  check "用途: C1・C2 CompilerThread は jit (2 本)、JFR のスレッドは jfr (2 本)" 'grep -q ",jit,2,2,0,0,0,2$" "$T/jvm_thread_states.csv" && grep -q ",jfr,2," "$T/jvm_thread_states.csv"'
  check "用途: GC のスレッド (Java スレッドではない) は数えず、gc の行を作らない" '! grep -q ",gc," "$T/jvm_thread_states.csv" && grep -q "^\"GC Thread#0\" os_prio" "$FX/jcmd/jcmd_f_wildfly35.out"'
  check "用途: 用途別の合計 = 全体 (jit・jfr を足しても数え漏れ・二重がない)" 'python3 -c "import csv,sys; r=list(csv.DictReader(open(\"$T/jvm_thread_states.csv\"))); a=sum(int(x[\"total\"]) for x in r if x[\"group\"]==\"all\"); g=sum(int(x[\"total\"]) for x in r if x[\"group\"] not in (\"all\",\"db-pool-wait\")); sys.exit(0 if a==g==72 else 1)"'
  check "G1 の予約 (ヒープ行のアドレスの範囲 0xe0000000〜0x100000000 = 524288K。NMT の Java Heap の予約と同じ)" '[ "$(col "$T/jvm_jcmd_heap.csv" 2 heap_reserved_kb)" = 524288 ] && [ "$(col "$T/jvm_nmt.csv" 3 reserved_kb)" = 524288 ]'
  mkdir -p "$T/noaddr"; printf '%s\n' "$PM_JCMD_HEAP_H" > "$T/noaddr/jvm_jcmd_heap.csv"
  printf 'garbage-first heap   total 449536K, used 225966K\n region size 1024K, 37 young (37888K), 1 survivors (1024K)\n' > "$T/noaddr/heap.out"
  $AWK -v ts=t -v epoch=1 -v ms=1 -v dir="$T/noaddr" "$PM_JCMD_AWK" "$T/noaddr/heap.out"
  check "G1 の予約: アドレスが無いヒープ行では空欄のまま" '[ "$(col "$T/noaddr/jvm_jcmd_heap.csv" 2 heap_total_kb)" = 449536 ] && [ "$(col "$T/noaddr/jvm_jcmd_heap.csv" 2 heap_reserved_kb)" = "" ]'
  # 用途の定義は 1 つ (tgroup)。Thread.print のフル名と /proc・top -H の 15 文字の名前で同じ用途になる
  cat > "$T/names.tsv" <<'EOF'
C2 CompilerThread0	jit
C1 CompilerThread12	jit
JVMCI-native CompilerThread0	jit
G1 Conc#0	gc
G1 Refine#0	gc
GC Thread#3	gc
JFR Recorder Thread	jfr
JFR Periodic Tasks	jfr
VM Thread	vm
VM Periodic Task Thread	vm
Reference Handler	vm
Monitor Deflation Thread	vm
Notification Thread	vm
Signal Dispatcher	vm
Attach Listener	vm
Common-Cleaner	vm
process reaper	vm
default task-100	http-task
default I/O-12	http-io
default Accept	http-io
management-handler-thread - 1	jboss
management task-1	jboss
ServerService Thread Pool -- 80	jboss
MSC service thread 1-8	jboss
Reference Reaper #3	jboss
Periodic Recovery	jboss
DeploymentScanner-threads - 1	jboss
Transaction Reaper Worker 0	jboss
EE-ManagedExecutorService-default-Thread-1	ee-ejb
EJB default - 1	ee-ejb
pool-10-thread-1	other
EOF
  $AWK -F '\t' "${PM_TGROUP_AWK}"'{ n++; full = tgroup($1); short = tgroup(substr($1, 1, 15)); if (full != $2 || short != $2) print $1 ": full=" full " 15=" short " expected=" $2 } END { print "checked " n }' "$T/names.tsv" > "$T/names.out" 2>&1
  check "用途: フル名 (jcmd) と 15 文字の名前 (/proc) が同じ用途になり、期待どおり" '[ "$(cat "$T/names.out")" = "checked $(wc -l < "$T/names.tsv")" ] || { cat "$T/names.out"; false; }'

  echo "  [4] ④ ECS タスクメタデータ (JSON) の解析"
  $AWK "$PM_JSON_AWK" "$FX/ecs/task.json" > "$T/task.flat"
  $AWK "$PM_JSON_AWK" "$FX/ecs/container.json" > "$T/cont.flat"
  check "タスクの CPU (vCPU)・メモリ" '[ "$(pm_jget "$(cat "$T/task.flat")" Limits.CPU)" = 2 ] && [ "$(pm_jget "$(cat "$T/task.flat")" Limits.Memory)" = 4096 ]'
  check "コンテナの配列 (名前・CPU ユニット・入れ子の配列)" '[ "$(pm_jget "$(cat "$T/task.flat")" Containers.0.Name)" = intra-web-front ] && [ "$(pm_jget "$(cat "$T/task.flat")" Containers.2.Limits.Memory)" = 256 ] && [ "$(pm_jget "$(cat "$T/task.flat")" Containers.0.Networks.0.IPv4Addresses.0)" = 10.0.1.23 ]'
  check "文字列中のエスケープ (\\\" と \\\\)" 'pm_jget "$(cat "$T/cont.flat")" Labels.note | grep -qF "quote \" and \\ inside"'

  echo "  [5] ④ ActiveProcessorCount の判定"
  J() { $AWK "$@" "$PM_JUDGE_AWK" | cut -f1,2,3; }
  check "クォータ無し・JVM 4 CPU・コンテナ 512 ユニット → 要 (推奨 1)" '[ "$(J -v tcpu=1 -v ccpu=512 -v napp=2 -v q= -v apc=-1 -v eff=4 -v gc=G1 -v gco={ergonomic})" = "要	1	0.5" ]'
  check "コンテナ未指定 (2)・タスク 2 vCPU・JVM 2 個・JVM 4 CPU → 要 (推奨 1)" '[ "$(J -v tcpu=2 -v ccpu=2 -v napp=2 -v q= -v apc=-1 -v eff=4)" = "要	1	1" ]'
  check "タスク 2 vCPU・JVM 1 個・JVM 2 CPU → 不要" '[ "$(J -v tcpu=2 -v ccpu= -v napp=1 -v q= -v apc=-1 -v eff=2)" = "不要	2	2" ]'
  check "ActiveProcessorCount=2 を指定済み → 設定済み" '[ "$(J -v tcpu=2 -v napp=2 -v apc=2 -v eff=2 | cut -f1)" = 設定済み ]'
  check "ActiveProcessorCount がタスクの vCPU を超える → 要確認" '[ "$(J -v tcpu=1 -v napp=1 -v apc=4 -v eff=4 | cut -f1)" = 要確認 ]'
  check "取り分より少ない → 要検討" '[ "$(J -v tcpu=4 -v napp=1 -v q= -v apc=-1 -v eff=2 | cut -f1,2)" = "要検討	4" ]'
  check "メタデータもクォータも無い → 判定不可" '[ "$(J -v tcpu= -v ccpu= -v napp= -v q= -v apc=-1 -v eff=4 | cut -f1)" = 判定不可 ]'
  check "128 CPU ユニットは 0.125 vCPU のまま記録" '[ "$(J -v ccpu=128 -v eff=1 | cut -f3)" = 0.125 ]'
  quota="$(printf '149900 100000\n' | $AWK "$PM_QUOTA_AWK")"
  check "クォータ 1.499 は 1.50 に丸めず推奨 1" '[ "$quota" = 1.499 ] && [ "$(J -v q="$quota" -v eff=1 | cut -f2)" = 1 ]'
  check "クォータなし・周期 0 は空欄" '[ -z "$(printf "max 100000\n-1 100000\n100 0\n" | $AWK "$PM_QUOTA_AWK")" ]'
  check "クォータ 1.5 → 推奨 2" '[ "$(J -v q=1.50 -v apc=-1 -v eff=2 | cut -f1,2)" = "不要	2" ]'
  check "CPU 1 と判定され SerialGC が自動選択 → 説明を足す" '$AWK -v tcpu=1 -v napp=1 -v apc=-1 -v eff=1 -v gc=Serial -v gco={ergonomic} "$PM_JUDGE_AWK" | grep -q SerialGC'
  check "R9: share_source (第 4 列) が container / task-split / cgroup-quota / 空欄 を返す" \
    '[ "$($AWK -v tcpu=1 -v ccpu=512 -v napp=2 -v q= -v apc=-1 -v eff=4 "$PM_JUDGE_AWK" | cut -f4)" = "container" ] && [ "$($AWK -v tcpu=2 -v ccpu=2 -v napp=2 -v q= -v apc=-1 -v eff=4 "$PM_JUDGE_AWK" | cut -f4)" = "task-split" ] && [ "$($AWK -v tcpu= -v ccpu= -v napp= -v q=1.50 -v apc=-1 -v eff=2 "$PM_JUDGE_AWK" | cut -f4)" = "cgroup-quota" ] && [ "$($AWK -v tcpu= -v ccpu= -v napp= -v q= -v apc=-1 -v eff=4 "$PM_JUDGE_AWK" | cut -f4)" = "" ]'

  echo "  [6] ③ top -b / top -H / ps (procps-ng 3.3.17) → CSV"
  printf '%s\n' "$PM_TOP_SUM_H" > "$T/sum.csv"; printf '%s\n' "$PM_TOP_PROC_H" > "$T/proc.csv"; printf '%s\n' "$PM_TOP_TH_H" > "$T/th.csv"; printf '%s\n' "$PM_PS_H" > "$T/ps.csv"
  # shellcheck disable=SC2154  # pm_role_awk は読み込んだ perf-metrics.sh で定義される
  $AWK -v rawf="$T/raw.log" -v sumf="$T/sum.csv" -v procf="$T/proc.csv" "${pm_role_awk}${PM_TOP_AWK}" "$FX/top/top_batch.txt" 2> "$T/top.stderr"
  $AWK -v top=10 -v outf="$T/th.csv" "$PM_TOPTH_AWK" "$FX/top/top_threads.txt"
  $AWK -v ts="2026-10-24 23:01:25" -v epoch=1792850485 "${pm_role_awk}${PM_PS_AWK}" "$FX/top/ps.txt" >> "$T/ps.csv"
  for f in sum proc th ps; do wellformed "$T/$f.csv" || ng "$f.csv の列数がそろっていない"; done
  check "存在しない /proc/<pid>/cmdline で標準エラーを出さない" '[ ! -s "$T/top.stderr" ]'
  check "要約は 2 フレーム目だけ (1 フレーム目の %CPU は起動からの平均のため)" '[ "$(rows "$T/sum.csv")" = 1 ]'
  check "要約の値 (タスク数・%Cpu・メモリ MiB)" 'grep -q "Tasks:" "$FX/top/top_batch.txt" && [ -n "$(col "$T/sum.csv" 2 tasks_total)" ] && [ -n "$(col "$T/sum.csv" 2 cpu_st)" ] && [ "$(col "$T/sum.csv" 2 mem_total_mib)" = 3920.9 ]'
  check "プロセス行は 2 フレーム目の分だけ" '[ "$(rows "$T/proc.csv")" -gt 0 ] && [ "$(cut -d, -f1 "$T/proc.csv" | sort -u | wc -l)" = 2 ]'
  check "スレッド行 (top -H)" '[ "$(rows "$T/th.csv")" -ge 1 ] && [ "$(col "$T/th.csv" 2 thread)" = systemd ]'
  check "ps の行数 = ps の出力行数" '[ "$(rows "$T/ps.csv")" = "$(wc -l < "$FX/top/ps.txt")" ]'
  check "raw ログを残す" '[ -s "$T/raw.log" ]'
  printf '  1     0 root     S        1  10  20  0.0  0.0     5 00:00:00 java -Dpassword=topsecret -Djavax.net.ssl.trustStorePassword=abc,def -Ddb.passwd=pw123 -Dapi.secret=sec456 -jar x.jar\n' > "$T/ps_secret.txt"
  $AWK -v ts=t -v epoch=1 "${pm_role_awk}${PM_PS_AWK}" "$T/ps_secret.txt" > "$T/ps_secret.csv"
  check "コマンド行の password / passwd / secret を伏せる" '! grep -q topsecret "$T/ps_secret.csv" && ! grep -q "abc" "$T/ps_secret.csv" && ! grep -q "pw123" "$T/ps_secret.csv" && ! grep -q "sec456" "$T/ps_secret.csv" && grep -q "trustStorePassword=\*\*\*\*\*\*\*\*" "$T/ps_secret.csv" && grep -q "db.passwd=\*\*\*\*\*\*\*\*" "$T/ps_secret.csv" && grep -q "api.secret=\*\*\*\*\*\*\*\*" "$T/ps_secret.csv"'

  echo "  [7] ③④ /proc からの算出 (この環境の /proc を 2 回読む)"
  (
    PM_W="$T"; PM_OUT="$T"; PERF_TOP_THREADS=5; PM_JPID=$$
    PATH="$(dirname "$(command -v ${AWK%% *})"):$PATH"
    pm_hz_page
    printf '%s\n' "$PM_TOP_SUM_H" > "$T/os_top_summary.csv"; printf '%s\n' "$PM_TOP_PROC_H" > "$T/os_top_process.csv"; printf '%s\n' "$PM_TOP_TH_H" > "$T/os_top_threads.csv"
    pm_proc_top_once; sleep 1; pm_proc_top_once
  )
  check "/proc 版 top: 要約 1 行 (2 回目)・プロセス行・列数" '[ "$(rows "$T/os_top_summary.csv")" = 1 ] && [ "$(rows "$T/os_top_process.csv")" -gt 0 ] && wellformed "$T/os_top_summary.csv" && wellformed "$T/os_top_process.csv"'
  ( PM_W="$T"; PM_OUT="$T"; PATH="$(dirname "$(command -v ${AWK%% *})"):$PATH"; pm_hz_page
    printf '%s\n' "$PM_PS_H" > "$T/os_ps.csv"
    pm_proc_list ps "" > "$T/procps.list"
    $AWK -v mode=ps -v ts=t -v epoch=1 -v hz="$PM_HZ" -v pagekb="$PM_PAGEKB" -v uptime="$(cut -d" " -f1 /proc/uptime)" -v procf="$T/os_ps.csv" -v newstate="" \
        "${pm_role_awk}${PM_PROCTOP_AWK}" "$T/procps.list" )
  check "/proc 版 ps: 自分のシェルの行があり、列数がそろう" 'wellformed "$T/os_ps.csv" && grep -q "^t,1,$$," "$T/os_ps.csv"'
  check "/proc 版 ps: cmdline の NUL 変換で引数・コマンド名が壊れない (busybox awk 対策)" 'grep "^t,1,$$," "$T/os_ps.csv" | grep -q "perf_unit_test.sh"'
  (
    PM_W="$T"; JP=$$
    PATH="$(dirname "$(command -v ${AWK%% *})"):$PATH"; pm_hz_page
    for f in os_jboss_threads:$PM_JBOSS_TH_H os_jboss_proc:$PM_JBOSS_PROC_H cpu_sched:$PM_SCHED_H; do printf '%s\n' "${f#*:}" > "$T/${f%%:*}.csv"; done
    for i in 1 2; do
      { [ -r "$T/proc.prev" ] && echo "prev $T/proc.prev"; echo "stat /proc/stat"; echo "loadavg /proc/loadavg"
        echo "pstat /proc/$JP/stat"; echo "pstatus /proc/$JP/status"; echo "limits /proc/$JP/limits"
        for t in /proc/$JP/task/[0-9]*; do echo "tstat $t/stat"; echo "tstatus $t/status"; done
        ls -l /proc/$JP/fd > "$T/proc.fd" 2>/dev/null; echo "fd $T/proc.fd"; echo "tcp /proc/net/tcp"; echo "tcp /proc/net/tcp6"; } > "$T/proc.list"
      $AWK -v ts=t$i -v epoch=$i -v nowms="$(date +%s%3N)" -v hz="$PM_HZ" -v cpus=4 -v jpid="$JP" -v thf="$T/os_jboss_threads.csv" -v procf="$T/os_jboss_proc.csv" \
          -v schedf="$T/cpu_sched.csv" -v newstate="$T/proc.new" "$PM_PROC_AWK" "$T/proc.list"
      mv -f "$T/proc.new" "$T/proc.prev"; sleep 1
    done
    # JBoss 再起動 (PID 変化・前回 pt が大きい値) でも負の jboss_cpu_cores を出さない
    sed -e 's/^pt .*/pt 999999 99999999/' "$T/proc.prev" > "$T/proc.prev.rst"
    mv -f "$T/proc.prev.rst" "$T/proc.prev"
    $AWK -v ts=t3 -v epoch=3 -v nowms="$(date +%s%3N)" -v hz="$PM_HZ" -v cpus=4 -v jpid="$JP" -v thf="$T/os_jboss_threads.csv" -v procf="$T/os_jboss_proc.csv" \
        -v schedf="$T/cpu_sched.csv" -v newstate="$T/proc.new" "$PM_PROC_AWK" "$T/proc.list"
  )
  check "スレッドの用途別 (all を含む)・列数" 'wellformed "$T/os_jboss_threads.csv" && grep -q ",all," "$T/os_jboss_threads.csv"'
  check "プロセスの FD・TCP の行・列数" 'wellformed "$T/os_jboss_proc.csv" && [ "$(rows "$T/os_jboss_proc.csv")" = 3 ] && [ "$(col "$T/os_jboss_proc.csv" 2 fd_count)" -gt 0 ]'
  check "CPU の待ち・steal は 2 回目から (区間の差分)" 'wellformed "$T/cpu_sched.csv" && [ "$(rows "$T/cpu_sched.csv")" = 2 ] && [ -n "$(col "$T/cpu_sched.csv" 2 cpu_steal_pct)" ]'
  check "JBoss PID 変化時に負の jboss_cpu_cores を出さない" '[ -z "$(col "$T/cpu_sched.csv" 3 jboss_cpu_cores)" ]'
  check "JBoss PID 変化時は GC・JIT・アプリ・用途別の CPU も空欄 (別の PID のスレッドとは差分を取らない)" '[ -z "$(col "$T/cpu_sched.csv" 3 gc_cpu_cores)" ] && [ -z "$(col "$T/cpu_sched.csv" 3 app_cpu_cores)" ] && [ -z "$(grep "^t3,.*,all," "$T/os_jboss_threads.csv" | cut -d, -f10)" ]'
  # 3.2.0: 前回の状態に JBoss の CPU 時間が無い区間 (JBoss の起動直後。前回は ms・cpu だけで pt・t が無い) は、
  # 合計と同じく GC・JIT・アプリ・用途別の CPU を空欄にする (以前は 0.000 を書いていた)。次の区間からは数値
  mkdir -p "$T/first"
  (
    JP=$$
    PATH="$(dirname "$(command -v ${AWK%% *})"):$PATH"; pm_hz_page
    for f in os_jboss_threads:$PM_JBOSS_TH_H cpu_sched:$PM_SCHED_H; do printf '%s\n' "${f#*:}" > "$T/first/${f%%:*}.csv"; done
    printf 'ms %s\ncpu 100 0 50 1000 10 5 5 0\nctxt 10\n' "$(( $(date +%s%3N) - 1000 ))" > "$T/first/prev"
    for i in 1 2; do
      { echo "prev $T/first/prev"; echo "stat /proc/stat"; echo "loadavg /proc/loadavg"
        echo "pstat /proc/$JP/stat"; echo "pstatus /proc/$JP/status"
        for t in /proc/$JP/task/[0-9]*; do echo "tstat $t/stat"; echo "tstatus $t/status"; done; } > "$T/first/list"
      $AWK -v ts=f$i -v epoch=$i -v nowms="$(date +%s%3N)" -v hz="$PM_HZ" -v cpus=4 -v jpid="$JP" -v thf="$T/first/os_jboss_threads.csv" -v procf=/dev/null \
          -v schedf="$T/first/cpu_sched.csv" -v newstate="$T/first/new" "$PM_PROC_AWK" "$T/first/list"
      mv -f "$T/first/new" "$T/first/prev"; sleep 1
    done
  )
  check "起動直後の区間: 合計・GC・JIT・アプリの CPU はすべて空欄 (0.000 にしない)・実行中スレッド数は書く" 'wellformed "$T/first/cpu_sched.csv" && [ "$(col "$T/first/cpu_sched.csv" 2 jboss_cpu_cores)|$(col "$T/first/cpu_sched.csv" 2 gc_cpu_cores)|$(col "$T/first/cpu_sched.csv" 2 jit_cpu_cores)|$(col "$T/first/cpu_sched.csv" 2 app_cpu_cores)" = "|||" ] && [ -n "$(col "$T/first/cpu_sched.csv" 2 jboss_threads_running)" ]'
  check "起動直後の区間: 用途別の CPU・非自発的切替も空欄 (スレッド数は書く)" 'wellformed "$T/first/os_jboss_threads.csv" && [ -z "$(grep "^f1,.*,all," "$T/first/os_jboss_threads.csv" | cut -d, -f10,11 | tr -d ,)" ] && [ -n "$(grep "^f1,.*,all," "$T/first/os_jboss_threads.csv" | cut -d, -f5)" ]'
  check "次の区間からは合計・GC・JIT・アプリ・用途別の CPU を計算する" '( for c in jboss_cpu_cores gc_cpu_cores jit_cpu_cores app_cpu_cores; do case "$(col "$T/first/cpu_sched.csv" 3 $c)" in [0-9]*.[0-9][0-9][0-9]) ;; *) exit 1 ;; esac; done ) && [ -n "$(grep "^f2,.*,all," "$T/first/os_jboss_threads.csv" | cut -d, -f10)" ]'
  # /proc/stat の 1 項目だけが戻っても、割合が負や 100% 超にならない (欠けた項目は 0 として除く)
  mkdir -p "$T/neg"
  printf 'ms 1000\ncpu 100 0 50 1000 10 5 5 0\nctxt 10\n' > "$T/neg/prev"
  printf 'cpu 200 0 80 900 12 6 6 1\nctxt 30\n' > "$T/neg/stat"
  printf '0.1 0.1 0.1 1/1 1\n' > "$T/neg/load"
  printf 'prev %s\nstat %s\nloadavg %s\n' "$T/neg/prev" "$T/neg/stat" "$T/neg/load" > "$T/neg/list"
  printf '%s\n' "$PM_SCHED_H" > "$T/neg/cpu_sched.csv"
  $AWK -v ts=t -v epoch=9 -v nowms=2000 -v hz=100 -v cpus=4 -v jpid="" -v thf=/dev/null -v procf=/dev/null \
      -v schedf="$T/neg/cpu_sched.csv" -v newstate="$T/neg/new" "$PM_PROC_AWK" "$T/neg/list"
  check "CPU カウンターが戻った項目は 0 にし、割合が負にならない" '[ "$(col "$T/neg/cpu_sched.csv" 2 cpu_idle_pct)" = 0.0 ] && ! grep -q "-" "$T/neg/cpu_sched.csv"'

  echo "  [8] JFR の起動オプション・cpu-check・pack"
  PM_JFR_DIR=/mnt/logs/front/logs/intra-web/mid/x/perf/jfr; PERF_JFR_INTERVAL=10; PERF_JFR_SETTINGS=default; PERF_JFR_MAXAGE=24h; PERF_JFR_MAXSIZE=1g
  JI="$(pm_jfr_items ,)"
  check "統計イベントの間隔・ファイル名 (%p %t)・終了時のダンプ" 'case "$JI" in name=perf-metrics,settings=default,jdk.CPULoad#period=10s,*,disk=true,maxage=24h,maxsize=1g,filename=$PM_JFR_DIR/perf_%p_%t.jfr,dumponexit=true) true ;; *) false ;; esac'
  check "空白区切り (jcmd JFR.start 用) も同じ項目" '[ "$(pm_jfr_items " " | tr " " ",")" = "$JI" ]'
  check "埋め込みの Java (JFR → CSV) に単一引用符が無い" '! printf "%s" "$PM_JFR_JAVA" | grep -q "'"'"'" && printf "%s" "$PM_JFR_JAVA" | grep -q "public class PerfJfrCsv"'
  # cpu-check: 値と備考の両方にカンマ・エスケープ引用符がある CSV を正しく整形
  mkdir -p "$T/cc/perf" "$T/cc/w"
  cat > "$T/cc/perf/cpu_env.csv" <<'EOF'
timestamp,epoch,pid,category,key,value,note
2026-10-24 23:11:44,1,100,ecs,old,"skip","old pid"
2026-10-24 23:12:44,2,200,ecs,containers,"a(cpu=512,mem=2048,app);b(cpu=512,mem=1536,app)","note, with comma, and ""quotes"""
2026-10-24 23:12:44,2,200,judgement,message,"JVM ""4"" CPUs, share 0.5","extra, comma"
EOF
  printf "PM_OUT='%s'\nPM_W='%s'\nPM_LOG_FILE='%s'\nPM_JFR_DIR='%s'\nPM_START_TS='t'\n" "$T/cc/perf" "$T/cc/w" "$T/cc/perf/collector.log" "$T/cc/perf/jfr" > "$T/cc/w/perf-metrics.state"
  cc_out="$(PERF_WORK_DIR="$T/cc/w" PATH="$(dirname "$(command -v ${AWK%% *})"):$PATH" pm_cpu_check)"
  check "cpu-check: 備考にカンマ・引用符があっても最後の PID の値だけ正しく表示" 'printf "%s\n" "$cc_out" | grep -q "a(cpu=512,mem=2048,app);b(cpu=512,mem=1536,app)$" && printf "%s\n" "$cc_out" | grep -q "JVM \"4\" CPUs, share 0.5$" && ! printf "%s\n" "$cc_out" | grep -q "extra" && ! printf "%s\n" "$cc_out" | grep -q "skip"'
  # 作業ディレクトリが出力先の下 (.work) になったとき: jboss-cli の FIFO (cli.in) を tar に入れると、
  # Windows の tar.exe (bsdtar) は FIFO を作れずに失敗し、レポートが展開できない
  mkdir -p "$T/cc/perf/.work"; mkfifo "$T/cc/perf/.work/cli.in"; echo x > "$T/cc/perf/.work/cli.out"
  mkdir -p "$T/cc/perf/leak/.heap-capture-test"
  mkdir -p "$T/cc/perf/.jfr-csv-test" "$T/cc/perf/.jfr-backup-test"
  touch "$T/cc/perf/.jfr-csv-test/jfr_gc.csv" "$T/cc/perf/.jfr-backup-test/jfr_gc.csv"
  for leak_artifact in done.hprof done.hprof.gz done.hprof.meta.tsv done.hprof.gz.meta.tsv pending.hprof.tmp pending.hprof.gz.partial pending.hprof.gz.part pending.hprof.inprogress; do
    touch "$T/cc/perf/leak/$leak_artifact"
  done
  touch "$T/cc/perf/leak/.heap-capture-test/dump.hprof.gz" "$T/cc/perf/leak/histo_before.txt" "$T/cc/perf/leak/histo_before.txt.meta.tsv"
  pack_out="$(PERF_WORK_DIR="$T/no_such_work" PERF_OUTPUT_DIR="$T/cc/perf" timeout 60 sh -c '. "$1"; pm_pack no-jfr-csv' sh "$PM")"
  check "pack: 状態ファイルが無くても PERF_OUTPUT_DIR でアーカイブ作成できる" '[ -f "$pack_out" ]'
  check "pack: 作業ディレクトリ .work (FIFO を含む) を tar に入れず、CSV は入れる" 'tar -tf "$pack_out" > "$T/pack.list" && ! grep -q "\.work" "$T/pack.list" && grep -qx "perf/cpu_env.csv" "$T/pack.list"'
  check "pack: HPROF とその来歴は既定で除外し、ヒストグラムと来歴は含める" \
    '! grep -q "hprof\|\.heap-capture-" "$T/pack.list" && grep -qx "perf/leak/histo_before.txt" "$T/pack.list" && grep -qx "perf/leak/histo_before.txt.meta.tsv" "$T/pack.list"'
  check "pack: 変換中の JFR CSV と復元用バックアップは除外する" \
    '! grep -Eq "/\.jfr-(csv|backup)-" "$T/pack.list"'
  pack_hprof="$(PERF_PACK_HPROF=true PERF_WORK_DIR="$T/no_such_work" PERF_OUTPUT_DIR="$T/cc/perf" timeout 60 sh -c '. "$1"; pm_pack no-jfr-csv' sh "$PM")"
  check "pack: 明示時だけ完成 HPROF とその来歴を含め、作業途中は除外する" \
    'tar -tf "$pack_hprof" > "$T/pack.hprof.list" && ! grep -q "pending\|\.heap-capture-" "$T/pack.hprof.list" && grep -qx "perf/leak/done.hprof" "$T/pack.hprof.list" && grep -qx "perf/leak/done.hprof.gz" "$T/pack.hprof.list" && grep -qx "perf/leak/done.hprof.meta.tsv" "$T/pack.hprof.list" && grep -qx "perf/leak/done.hprof.gz.meta.tsv" "$T/pack.hprof.list"'


  echo "  [9] B7 / I2 / I3 / P3 / A8 / I5 の回帰試験"
  # C1: VM.flags -all の 1 回の走査で、必要なフラグの値と由来を決まった順に取り出す (名前の一部が同じフラグ・2 回目の行は使わない)
  mkdir -p "$T/vf"
  printf '%s\n' '123:' '[Global flags]' '   size_t MaxHeapSize   = 4294967296   {product} {command line}' \
    '     bool UseG1GC   = true   {product} {ergonomic}  ' '      int ActiveProcessorCount   = -1   {product} {default}' \
    '     bool UseG1GCExtra   = true   {diagnostic} {default}' '      int ActiveProcessorCount   = 9   {product} {default}' > "$T/vf/flags.all"
  vf_prog="$(sed -n '/^ *awk -v keys="ActiveProcessorCount /,/flags\.sel"$/p' "$PM")"
  ( PM_W="$T/vf"; awk() { $AWK "$@"; }; eval "$vf_prog" )
  printf 'ActiveProcessorCount\t-1\t{default}\nUseG1GC\ttrue\t{ergonomic}\nMaxHeapSize\t4294967296\t{command line}\n' > "$T/vf/want"
  check "C1: VM.flags から必要なフラグの値と由来を 1 回の走査で取り出す" '[ -n "$vf_prog" ] && cmp -s "$T/vf/flags.sel" "$T/vf/want"'
  # I3: AWK / sed / pm_mask_args / pm_jcmd_run_masked の 9 語幹・引用符・空白区切り・空値・-p 非マスク
  printf '  2     0 root     S        1  10  20  0.0  0.0     5 00:00:00 java -Dpassword=v1 -Dpasswd=v2 -Dpassphrase=v3 -Dsecret=v4 -Dtoken=v5 -Dapikey=v6 -Dapi_key=v7 -Dapi-key=v8 -Dcredential=v9 --db-password v10 -Dapp.token="q tok" -Dempty.password= -Dempty2.secret="" -p 8080\n' > "$T/ps_i3.txt"
  $AWK -v ts=t -v epoch=1 "${pm_role_awk}${PM_PS_AWK}" "$T/ps_i3.txt" > "$T/ps_i3.csv"
  check "I3: AWK mask が 9 語幹・--db-password・引用符を伏せ、空値と -p 8080 を保持" \
    '( for v in v1 v2 v3 v4 v5 v6 v7 v8 v9 v10 "q tok"; do grep -qF "$v" "$T/ps_i3.csv" && exit 1; done; true ) && grep -qF -- "--db-password ********" "$T/ps_i3.csv" && grep -qF -- "-Dempty.password= " "$T/ps_i3.csv" && ! grep -qF -- "-Dempty.password=********" "$T/ps_i3.csv" && grep -qF -- "-p 8080" "$T/ps_i3.csv"'
  # B10: URL のユーザー情報は鍵の名前が無くても伏せる (ps の awk・sed・pm_mask_args)。password="a" は伏せ、"" は残す
  printf '  3     0 root     S        1  10  20  0.0  0.0     5 00:00:00 java -Djdbc.url=jdbc:mysql://app:S3cret@db:3306/app -Dpassword="a" -Dpassword=""\n' > "$T/ps_b10.txt"
  $AWK -v ts=t -v epoch=1 "${pm_role_awk}${PM_PS_AWK}" "$T/ps_b10.txt" > "$T/ps_b10.csv"
  b10_args="$(pm_mask_args java '-Djdbc.url=jdbc:mysql://app:S3cret@db:3306/app' '-Dpassword="a"' '-Dpassword=""')"
  b10_sed="$(printf '%s' '-Djdbc.url=jdbc:mysql://app:S3cret@db:3306/app' | sed "${PM_MASK_SED}")"
  check "B10: URL の user:password@ を awk mask・pm_mask_args・sed で伏せ、ホストとパスは残す" \
    '! grep -q S3cret "$T/ps_b10.csv" && grep -qF "mysql://********:********@db:3306/app" "$T/ps_b10.csv" && [ "$b10_args" = "java -Djdbc.url=jdbc:mysql://********:********@db:3306/app -Dpassword=******** -Dpassword=\"\"" ] && [ "$b10_sed" = "-Djdbc.url=jdbc:mysql://********:********@db:3306/app" ]'
  ma_out="$(pm_mask_args java '-Dsecret=has space,comma' --api-key k99 '-Dpassword=' -p 8080)"
  check "I3: pm_mask_args が空白/カンマ入り秘匿値・--api-key を伏せ、空値と -p を保持" \
    '! grep -qF "has space" <<<"$ma_out" && ! grep -qF "comma" <<<"$ma_out" && ! grep -qF "k99" <<<"$ma_out" && grep -qF -- "-Dsecret=********" <<<"$ma_out" && grep -qF -- "--api-key ********" <<<"$ma_out" && grep -qF -- "-Dpassword=" <<<"$ma_out" && ! grep -qF -- "-Dpassword=********" <<<"$ma_out" && grep -qF -- "-p 8080" <<<"$ma_out"'
  mkdir -p "$T/jm"
  ( PM_W="$T/jm"; PM_JPID=123; pm_tool_exec() { shift; printf '%s\n' "$@"; }
    pm_jcmd_run_masked "$T/jcmd_masked.txt" '-Djavax.net.ssl.trustStorePassword=mysec --token rawtok -p 9990' )
  ( PM_W="$T/jm"; PM_JPID=123; pm_tool_exec() { shift; printf '%s\n' "$@"; }; sed() { return 1; }
    pm_jcmd_run_masked "$T/jcmd_bad.txt" '-Dpassword=leak' ) && jcmd_bad_rc=0 || jcmd_bad_rc=$?
  check "I3: pm_jcmd_run_masked が生値を書かずにマスク済みファイルだけ残し、sed 失敗時は出力を破棄" \
    '[ -f "$T/jcmd_masked.txt" ] && ! grep -qF "mysec" "$T/jcmd_masked.txt" && ! grep -qF "rawtok" "$T/jcmd_masked.txt" && grep -qF "trustStorePassword=********" "$T/jcmd_masked.txt" && grep -qF -- "--token ********" "$T/jcmd_masked.txt" && grep -qF -- "-p 9990" "$T/jcmd_masked.txt" && [ "$jcmd_bad_rc" -ne 0 ] && [ ! -e "$T/jcmd_bad.txt" ]'

  # A8: PM_PROC_AWK は同一 PID でも starttime が変われば別プロセスとみなして CPU を空欄にする
  mkdir -p "$T/a8"
  (
    JP=$$
    PATH="$(dirname "$(command -v ${AWK%% *})"):$PATH"; pm_hz_page
    for f in os_jboss_threads:$PM_JBOSS_TH_H cpu_sched:$PM_SCHED_H; do printf '%s\n' "${f#*:}" > "$T/a8/${f%%:*}.csv"; done
    { echo "stat /proc/stat"; echo "loadavg /proc/loadavg"
      echo "pstat /proc/$JP/stat"; echo "pstatus /proc/$JP/status"
      for t in /proc/$JP/task/[0-9]*; do echo "tstat $t/stat"; echo "tstatus $t/status"; done; } > "$T/a8/list"
    $AWK -v ts=a1 -v epoch=1 -v nowms=1000 -v hz="$PM_HZ" -v cpus=4 -v jpid="$JP" -v thf="$T/a8/os_jboss_threads.csv" -v procf=/dev/null \
        -v schedf="$T/a8/cpu_sched.csv" -v newstate="$T/a8/prev" "$PM_PROC_AWK" "$T/a8/list"
    sed -e "s/^pt $JP \([0-9][0-9]*\).*/pt $JP \1 999999999/" "$T/a8/prev" > "$T/a8/prev.mod"
    mv -f "$T/a8/prev.mod" "$T/a8/prev"
    { echo "prev $T/a8/prev"; cat "$T/a8/list"; } > "$T/a8/list2"
    $AWK -v ts=a2 -v epoch=2 -v nowms=2000 -v hz="$PM_HZ" -v cpus=4 -v jpid="$JP" -v thf="$T/a8/os_jboss_threads.csv" -v procf=/dev/null \
        -v schedf="$T/a8/cpu_sched.csv" -v newstate="$T/a8/new" "$PM_PROC_AWK" "$T/a8/list2"
  )
  check "A8: 同一 PID でも starttime が異なれば jboss/gc/jit/app CPU を空欄にする" \
    '[ "$(col "$T/a8/cpu_sched.csv" 2 jboss_cpu_cores)|$(col "$T/a8/cpu_sched.csv" 2 gc_cpu_cores)|$(col "$T/a8/cpu_sched.csv" 2 app_cpu_cores)" = "||" ]'

  # 同じ TID でも開始時刻が異なるスレッドは CPU・コンテキスト切替の差分に含めない。
  (
    T="$T/tid"; mkdir -p "$T/task/22"
    printf 'ms 1000\ncpu 10 0 0 0 0 0 0 0\npt 1 10 1\nt 22 10 3 1\n' > "$T/prev"
    printf 'cpu 100 0 0 0 0 0 0 0\n' > "$T/stat"
    printf '1 (java) R 0 0 0 0 0 0 0 0 0 0 60 0 0 0 0 0 0 0 1 0 0\n' > "$T/pstat"
    printf '22 (GC Thread#1) R 0 0 0 0 0 0 0 0 0 0 35 0 0 0 0 0 0 0 9 0 0\n' > "$T/task/22/stat"
    printf 'nonvoluntary_ctxt_switches: 30\n' > "$T/task/22/status"
    printf 'prev %s/prev\nstat %s/stat\npstat %s/pstat\ntstat %s/task/22/stat\ntstatus %s/task/22/status\n' "$T" "$T" "$T" "$T" "$T" > "$T/list"
    $AWK -v ts=t -v epoch=2 -v nowms=2000 -v hz=100 -v cpus=4 -v jpid=1 -v thf="$T/threads.csv" -v procf=/dev/null \
        -v schedf="$T/sched.csv" -v newstate="$T/new" "$PM_PROC_AWK" "$T/list"
    printf 'ms 1000\ncpu 10 0 0 0 0 0 0 0\nt 22 10 1\n' > "$T/prev"
    $AWK -v mode=top -v ts=t -v epoch=2 -v nowms=2000 -v hz=100 -v topn=5 -v thf="$T/top.csv" -v sumf=/dev/null \
        -v procf=/dev/null -v newstate="$T/topstate" "${pm_role_awk}${PM_PROCTOP_AWK}" "$T/list"
  )
  check "TID 再利用: 別スレッドとの差分を用途別 CPU と切替回数に足さない" \
    'grep -q "^t 22 35 30 9$" "$T/tid/new" && grep -q ",gc,1,1,0,0,0,0.0,0.0$" "$T/tid/threads.csv"'
  check "TID 再利用: /proc 版 top の上位スレッドから除外" \
    'grep -q "^t 22 35 9$" "$T/tid/topstate" && [ ! -s "$T/tid/top.csv" ]'

  # P3: pcmd.cache ヒットで tr 呼び出しを抑止し、キャッシュにはマスク済みのみ保存・非キャッシュ出力と完全一致・PID 再利用時は行をスキップ
  mkdir -p "$T/p3/bin" "$T/p3/w"
  REAL_TR="$(command -v tr)"
  printf '#!/bin/sh\necho 1 >> "%s/tr.cnt"\nexec "%s" "$@"\n' "$T/p3" "$REAL_TR" > "$T/p3/bin/tr"
  chmod +x "$T/p3/bin/tr"
  # sh は最後のコマンドを exec で置き換えることがある (引数が消える) ため、sleep を子にして待つ。起動直後は exec 前の
  # コマンドラインが見えるため、引数が見えるまで待ってから始める (混んだ計算機で確認が落ちないようにする)
  sh -c 'trap "kill \$s; exit 0" TERM; sleep 30 & s=$!; wait "$s"; :' sh -Dpassword=cachedsecret &
  P3PID=$!
  p3n=0
  until tr '\0' ' ' < "/proc/$P3PID/cmdline" 2>/dev/null | grep -qF "cachedsecret" || [ "$p3n" -ge 100 ]; do p3n=$((p3n + 1)); sleep 0.1; done
  printf 'MemTotal: 1000000 kB\n' > "$T/p3/meminfo"
  printf 'cpu 100 0 50 1000 0 0 0 0\n' > "$T/p3/stat1"
  printf 'cpu 150 0 70 1100 0 0 0 0\n' > "$T/p3/stat2"
  printf '0.1 0.1 0.1 1/1 %s\n' "$P3PID" > "$T/p3/load"
  { echo "stat $T/p3/stat1"; echo "loadavg $T/p3/load"; echo "meminfo $T/p3/meminfo"
    echo "pstat /proc/$P3PID/stat"; echo "pstatm /proc/$P3PID/statm"; echo "pstatus /proc/$P3PID/status"; echo "pcmd /proc/$P3PID/cmdline"; } > "$T/p3/l1"
  { echo "pcache $T/p3/w/pcmd.cache"; echo "prev $T/p3/prev"; echo "stat $T/p3/stat2"; echo "loadavg $T/p3/load"; echo "meminfo $T/p3/meminfo"
    echo "pstat /proc/$P3PID/stat"; echo "pstatm /proc/$P3PID/statm"; echo "pstatus /proc/$P3PID/status"; echo "pcmd /proc/$P3PID/cmdline"; } > "$T/p3/l2"
  { echo "prev $T/p3/prev"; echo "stat $T/p3/stat2"; echo "loadavg $T/p3/load"; echo "meminfo $T/p3/meminfo"
    echo "pstat /proc/$P3PID/stat"; echo "pstatm /proc/$P3PID/statm"; echo "pstatus /proc/$P3PID/status"; echo "pcmd /proc/$P3PID/cmdline"; } > "$T/p3/l2_nocache"
  printf '%s\n' "$PM_TOP_SUM_H" > "$T/p3/sum.csv"; printf '%s\n' "$PM_TOP_PROC_H" > "$T/p3/proc.csv"; printf '%s\n' "$PM_TOP_PROC_H" > "$T/p3/proc_nocache.csv"
  PATH="$T/p3/bin:$PATH" $AWK -v mode=top -v ts=t1 -v epoch=100 -v nowms=100000 -v hz=100 -v pagekb=4 -v topn=0 -v sumf="$T/p3/sum.csv" -v procf="$T/p3/proc.csv" -v thf=/dev/null -v newstate="$T/p3/prev" -v cacheout="$T/p3/w/pcmd.cache" -v cachettl=60 "${pm_role_awk}${PM_PROCTOP_AWK}" "$T/p3/l1"
  tr1="$(wc -l < "$T/p3/tr.cnt" 2>/dev/null || echo 0)"
  PATH="$T/p3/bin:$PATH" $AWK -v mode=top -v ts=t2 -v epoch=105 -v nowms=105000 -v hz=100 -v pagekb=4 -v topn=0 -v sumf="$T/p3/sum.csv" -v procf="$T/p3/proc.csv" -v thf=/dev/null -v newstate="$T/p3/prev2" -v cacheout="$T/p3/w/pcmd.cache.2" -v cachettl=60 "${pm_role_awk}${PM_PROCTOP_AWK}" "$T/p3/l2"
  tr2="$(wc -l < "$T/p3/tr.cnt" 2>/dev/null || echo 0)"
  $AWK -v mode=top -v ts=t2 -v epoch=105 -v nowms=105000 -v hz=100 -v pagekb=4 -v topn=0 -v sumf=/dev/null -v procf="$T/p3/proc_nocache.csv" -v thf=/dev/null -v newstate="" "${pm_role_awk}${PM_PROCTOP_AWK}" "$T/p3/l2_nocache"
  check "P3: pcmd.cache ヒットで 2 回目の tr 呼び出しが 0 増、生パスワードは書かず非キャッシュ出力と一致" \
    '[ "$tr1" -eq 1 ] && [ "$tr2" -eq 1 ] && [ -s "$T/p3/w/pcmd.cache" ] && ! grep -qF "cachedsecret" "$T/p3/w/pcmd.cache" && grep -qF "password=********" "$T/p3/w/pcmd.cache" && [ "$(rows "$T/p3/proc.csv")" = 1 ] && cmp -s "$T/p3/proc.csv" "$T/p3/proc_nocache.csv"'
  # PID 再利用 (同一 PID で前回 starttime が異なる -> 区間差分行をスキップして CPU% をスパイクさせない)
  sed -e "s/^p $P3PID .*/p $P3PID 0 999999999/" "$T/p3/prev" > "$T/p3/prev.reuse"
  mv -f "$T/p3/prev.reuse" "$T/p3/prev"
  printf '%s\n' "$PM_TOP_PROC_H" > "$T/p3/proc_reuse.csv"
  $AWK -v mode=top -v ts=t3 -v epoch=110 -v nowms=110000 -v hz=100 -v pagekb=4 -v topn=0 -v sumf=/dev/null -v procf="$T/p3/proc_reuse.csv" -v thf=/dev/null -v newstate="$T/p3/prev3" "${pm_role_awk}${PM_PROCTOP_AWK}" "$T/p3/l2"
  kill "$P3PID" 2>/dev/null; wait "$P3PID" 2>/dev/null || true
  check "P3: proctop.prev の starttime 不一致 (PID 再利用) で CPU% 差分行をスキップ" \
    '[ "$(rows "$T/p3/proc_reuse.csv")" = 0 ]'

  # B7: pm_pack の同秒一意ファイル名・.perf-metrics.work 除外・壊れた .jfr の rc=4 と stderr/stdout 分離
  mkdir -p "$T/b7/perf/jfr"
  printf 'a,b\n1,2\n' > "$T/b7/perf/cpu_env.csv"
  printf '/tmp/dummy\n' > "$T/b7/perf/.perf-metrics.work"
  p1="$(PERF_WORK_DIR="$T/no" PERF_OUTPUT_DIR="$T/b7/perf" sh -c '. "$1"; pm_pack no-jfr-csv' sh "$PM")"
  p2="$(PERF_WORK_DIR="$T/no" PERF_OUTPUT_DIR="$T/b7/perf" sh -c '. "$1"; pm_pack no-jfr-csv' sh "$PM")"
  check "B7: 連続 pm_pack で衝突しない一意名・.perf-metrics.work を除外" \
    '[ -f "$p1" ] && [ -f "$p2" ] && [ "$p1" != "$p2" ] && ! tar -tf "$p1" | grep -q "\.perf-metrics\.work"'
  printf 'NOT_A_JFR' > "$T/b7/perf/jfr/broken.jfr"
  p_fail="$(PERF_WORK_DIR="$T/no" PERF_OUTPUT_DIR="$T/b7/perf" sh -c '. "$1"; pm_jfr_csv() { echo "jfr err"; return 3; }; pm_pack' sh "$PM" 2>"$T/b7/err1")"; rc_f=$?
  check "B7: JFR 変換失敗 (既存 CSV なし) は rc=4・stdout はパスのみ・stderr に jfr-csv-status=failed" \
    '[ "$rc_f" -eq 4 ] && [ -f "$p_fail" ] && [ "$(printf "%s\n" "$p_fail" | wc -l)" = 1 ] && grep -q "WARN: jfr-csv-status=failed" "$T/b7/err1"'
  printf 'epoch_ms,gc_id\n1000,1\n' > "$T/b7/perf/jfr_gc.csv"
  p_kept="$(PERF_WORK_DIR="$T/no" PERF_OUTPUT_DIR="$T/b7/perf" sh -c '. "$1"; pm_jfr_csv() { echo "jfr err"; return 3; }; pm_pack' sh "$PM" 2>"$T/b7/err2")"; rc_k=$?
  check "B7: JFR 変換失敗 (既存 CSV あり) は rc=4・stderr に jfr-csv-status=kept-previous" \
    '[ "$rc_k" -eq 4 ] && [ -f "$p_kept" ] && grep -q "WARN: jfr-csv-status=kept-previous" "$T/b7/err2"'
  check "I4: 終了コード 4 のとき、標準出力のアーカイブが作成済みで使えることを標準エラーに書く (tar も中身がある)" \
    'grep -q "アーカイブは作成済み" "$T/b7/err1" && grep -qF "$p_fail" "$T/b7/err1" && tar -tzf "$p_fail" > /dev/null 2>&1 && ! grep -q "アーカイブは作成済み" <<<"$p1"'
  # I6: 取り分が 0.5 vCPU 未満なら推奨 1 は「指定できる最小」と説明する (0.5 以上の丸めの文は変えない)
  i6a="$($AWK -v tcpu=0.25 -v ccpu=2 -v napp=1 -v q= -v apc= -v eff=2 "$PM_JUDGE_AWK")"
  i6b="$($AWK -v tcpu=1 -v ccpu=512 -v napp=1 -v q= -v apc= -v eff=4 "$PM_JUDGE_AWK")"
  check "I6: 0.25 vCPU・JVM 2 CPU は 要・推奨 1・説明に「最小」。512 ユニットは 要・推奨 1 で「最小」は付かない" \
    '[ "$(printf "%s" "$i6a" | cut -f1-2)" = "要	1" ] && printf "%s" "$i6a" | cut -f5 | grep -q "指定できる最小の値で、取り分 0.25 vCPU を四捨五入した値ではありません" && [ "$(printf "%s" "$i6b" | cut -f1-2)" = "要	1" ] && ! printf "%s" "$i6b" | grep -q "最小"'

  # I2: 空白入り PERF_WORK_DIR・.perf-metrics.work 再発見・重複コレクタ除去・再利用 PID 非 kill
  mkdir -p "$T/i2/work with space" "$T/i2/out"
  sleep 30 &
  SLPID=$!
  printf "PM_OUT='%s'\nPM_W='%s'\nPM_LOG_FILE='%s'\nPM_JFR_DIR='%s'\nPM_START_TS='t'\n" \
    "$T/i2/out" "$T/i2/work with space" "$T/i2/out/collector.log" "$T/i2/out/jfr" > "$T/i2/work with space/perf-metrics.state"
  printf '%s\n' "$T/i2/work with space" > "$T/i2/out/.perf-metrics.work"
  printf '%s\n' "$SLPID" > "$T/i2/work with space/cli.pid"
  printf '999999999\n' > "$T/i2/work with space/cli.start"
  # C2: status は見出しだけの CSV の列名 (timestamp) を「最終行の時刻」に出さず "-" にする
  printf 'timestamp,epoch\n' > "$T/i2/out/jvm_nmt.csv"
  printf 'timestamp,epoch\n2026-12-21 10:00:00,1797814800\n' > "$T/i2/out/cpu_sched.csv"
  # status の JFR の件数は、記録中の JVM の 0 バイトの終了時の書き出し先を別に数える (3.3.8)
  mkdir -p "$T/i2/out/jfr"
  printf 'x' > "$T/i2/out/jfr/perf_1_a.jfr"; : > "$T/i2/out/jfr/perf_2_b.jfr"
  st_i2="$(PERF_WORK_DIR="$T/none" PERF_OUTPUT_DIR="$T/i2/out" sh -c '. "$1"; pm_status' sh "$PM" 2>&1 || true)"
  sp_i2="$(PERF_WORK_DIR="$T/none" PERF_OUTPUT_DIR="$T/i2/out" sh -c '. "$1"; pm_stop' sh "$PM" 2>&1)"
  alive_after=0; kill -0 "$SLPID" 2>/dev/null && alive_after=1
  kill "$SLPID" 2>/dev/null; wait "$SLPID" 2>/dev/null || true
  check "I2: 空白入り作業領域を .perf-metrics.work から再発見し、再利用 PID を status 報告・stop で kill しない" \
    '[ "$alive_after" -eq 1 ] && grep -q "再利用" <<<"$st_i2" && grep -q "スキップしました: cli" <<<"$sp_i2" && [ ! -e "$T/i2/work with space/cli.pid" ]'
  check "C2: status の「最終行の時刻」は、見出しだけの CSV では - 、データのある CSV では時刻" \
    'grep -Eq "jvm_nmt\.csv +1  -$" <<<"$st_i2" && grep -Eq "cpu_sched\.csv +2  2026-12-21 10:00:00$" <<<"$st_i2"'
  check "3.3.8: status の JFR は中身のあるファイルを数え、0 バイトの終了時の書き出し先は別に示す" \
    'grep -q "JFR: 1 ファイル (ほかに記録中の JVM の終了時の書き出し先 (0 バイト) 1)" <<<"$st_i2"'
  # 重複 PERF_COLLECTORS と再 start 時の稼働中コレクタ維持
  mkdir -p "$T/i2r/w" "$T/i2r/out"
  sleep 30 &
  KEEPPID=$!
  KEEPST="$(pm_proc_start "$KEEPPID")"
  printf "PM_OUT='%s'\nPM_W='%s'\nPM_LOG_FILE='%s'\nPM_JFR_DIR='%s'\nPM_START_TS='t'\n" \
    "$T/i2r/out" "$T/i2r/w" "$T/i2r/out/collector.log" "$T/i2r/out/jfr" > "$T/i2r/w/perf-metrics.state"
  printf '%s\n' "$KEEPPID" > "$T/i2r/w/proc.pid"
  printf '%s\n' "$KEEPST" > "$T/i2r/w/proc.start"
  ( PERF_METRICS_ENABLED=true PERF_WORK_DIR="$T/i2r/w" PERF_OUTPUT_DIR="$T/i2r/out" PERF_COLLECTORS="proc proc" PERF_JFR=false \
      sh -c '. "$1"; pm_loop_proc() { sleep 30; }; perf_metrics_start' sh "$PM" >/dev/null 2>&1 )
  after_pid="$(cat "$T/i2r/w/proc.pid" 2>/dev/null || true)"
  kill "$KEEPPID" 2>/dev/null; wait "$KEEPPID" 2>/dev/null || true
  check "I2: 重複 PERF_COLLECTORS でも再 start 時に稼働中の一致 PID を維持する" \
    '[ "$after_pid" = "$KEEPPID" ] && grep -q "既に実行中のため維持します: proc" "$T/i2r/out/collector.log" && ! grep -q "不明な値" "$T/i2r/out/collector.log"'
  # 回帰: NC-01 (値内パスワードのマスク) & 空クォート保持 & pm_pack の "." 正規化
  nc01_masked="$(pm_mask_args '-Djdbc.url=jdbc:mysql://db/app?user=u&password=RealSecret123&ssl=true')"
  check "NC-01: pm_mask_args は値の中の password= も伏せる (グロブ *=******** 回帰)" \
    'case "$nc01_masked" in *RealSecret123*) false ;; *"password=********"*) true ;; *) false ;; esac'
  eq_masked="$(pm_mask_args '-Dempty.secret=""' "--db-password" "''" "-Dreal.secret=abc")"
  eq_exp="-Dempty.secret=\"\" --db-password '' -Dreal.secret=********"
  check "回帰: pm_mask_args は空クォート(\"\"/\'\')を伏せず実値のみ伏せる" '[ "$eq_masked" = "$eq_exp" ]'
  mkdir -p "$T/pack_dot/task1/perf"
  printf 'a,b\n1,2\n' > "$T/pack_dot/task1/perf/cpu_sched.csv"
  dot_arc="$(cd "$T/pack_dot/task1/perf" && PERF_OUTPUT_DIR=. sh "$PM" pack 2>/dev/null || true)"
  check "回帰: pm_pack に PERF_OUTPUT_DIR=. を渡しても正規化して親ディレクトリに正常作成する" \
    '[ -n "$dot_arc" ] && [ -s "$dot_arc" ] && [ "$(dirname "$dot_arc")" = "$(cd "$T/pack_dot/task1" && pwd -P)" ]'

  # I5: rootfs_it_inner.sh の col_max / col_max_gt / col_max_ge / csv_cpu_env_result を各 $AWK で検証
  python3 - "$REPO/test/e2e/rootfs_it_inner.sh" "$T/i5_fn.sh" <<'PY'
import sys
lines = open(sys.argv[1], encoding="utf-8").read().splitlines()
start = next(i for i, l in enumerate(lines) if l.startswith("    col_max() {"))
end = next(i for i in range(start, len(lines)) if lines[i].startswith("    col_max_gt \"${OUT}/"))
open(sys.argv[2], "w", encoding="utf-8").write("\n".join(l[4:] for l in lines[start:end]) + "\n")
PY
  cat > "$T/i5.csv" <<'EOF'
name,val,empty_num
"a,1","1.25","-"
"b,""2""","12.50","n/a"
"c",3.5,
EOF
  cat > "$T/i5_env.csv" <<'EOF'
timestamp,epoch,pid,category,key,value,note
t,1,10,ecs,info,"ok","judgement,result,要"
t,1,10,judgement,result,"不要","memo"
EOF
  i5_ok=0
  (
    awk() { $AWK "$@"; }
    # shellcheck disable=SC1090
    . "$T/i5_fn.sh"
    [ "$(col_max "$T/i5.csv" val)" = "12.50" ] || exit 1
    col_max_gt "$T/i5.csv" val 12.4 || exit 1
    ! col_max_gt "$T/i5.csv" val 12.5 || exit 1
    col_max_ge "$T/i5.csv" val 12.5 || exit 1
    ! col_max "$T/i5.csv" no_such_col >/dev/null || exit 1
    ! col_max "$T/i5.csv" empty_num >/dev/null || exit 1
    [ "$(csv_cpu_env_result "$T/i5_env.csv")" = "不要" ] || exit 1
  ) && i5_ok=1
  check "I5: rootfs_it_inner.sh の quote 対応 col_max / 欠損列 / 非数値 / csv_cpu_env_result" '[ "$i5_ok" -eq 1 ]'

  echo "  [11] 数値解析・境界条件の回帰テスト"
  # 11-1: PM_QUOTA_AWK の非数値周期 ($2) で 0 除算・inf にならない
  q_bad="$({ printf '100000 max\n100000 abc\n' | $AWK "$PM_QUOTA_AWK"; } 2>&1)"; q_rc=$?
  check "PM_QUOTA_AWK: 第 2 列が非数値でもエラー/inf にせず空欄" '[ "$q_rc" -eq 0 ] && [ -z "$q_bad" ]'
  # 11-2: PM_JUDGE_AWK の非数値 eff と SerialGC の -XX: プレフィックス
  j_bad="$($AWK -v tcpu=2 -v ccpu=512 -v napp=1 -v q= -v apc=-1 -v eff="not supported" "$PM_JUDGE_AWK")"
  check "PM_JUDGE_AWK: 非数値の eff は要検討ではなく判定不可" '[ "$(printf "%s" "$j_bad" | cut -f1)" = "判定不可" ]'
  j_ser="$($AWK -v tcpu=1 -v napp=1 -v apc=-1 -v eff=1 -v gc=Serial -v gco={ergonomic} "$PM_JUDGE_AWK")"
  check "PM_JUDGE_AWK: SerialGC 補足の提案に -XX:ActiveProcessorCount=2 が付く" 'printf "%s" "$j_ser" | grep -qF -- "-XX:ActiveProcessorCount=2"'
  # 11-3: pm_uint_or / pm_u0_or の先頭 0 正規化 (8 進エラー/誤算防止)
  check "pm_uint_or / pm_u0_or: 先頭 0 の 08 / 010 を 10 進の 8 / 10 に正規化" \
    '[ "$(pm_uint_or 08 10)" = 8 ] && [ "$(pm_uint_or 010 10)" = 10 ] && [ "$(pm_uint_or 00 15)" = 15 ] && [ "$(pm_u0_or 00 5)" = 0 ] && [ "$(pm_u0_or 09 5)" = 9 ]'
  # 11-4: PM_JCMD_AWK (小文字単位・ZGC・Shenandoah・Thread.print による上書き防止)
  mkdir -p "$T/jcmd_edge"
  printf '%s\n' "$PM_JCMD_HEAP_H" > "$T/jcmd_edge/jvm_jcmd_heap.csv"
  cat > "$T/jcmd_edge/zgc.out" <<'EOF'
 ZHeap           used 512M, capacity 1024M, max capacity 2048M
 Metaspace       used 100mb, committed 128mb, reserved 1gb
Full thread dump OpenJDK 64-Bit Server VM:
"ZHeap-monitor" #99 prio=5 os_prio=0 tid=0x1 nid=0x1 runnable
   java.lang.Thread.State: RUNNABLE
EOF
  $AWK -v ts=t -v epoch=1 -v ms=10 -v dir="$T/jcmd_edge" "$PM_JCMD_AWK" "$T/jcmd_edge/zgc.out"
  check "PM_JCMD_AWK: ZGC capacity/max capacity・小文字単位・Thread.print の ZHeap 名で上書きしない" \
    '[ "$(col "$T/jcmd_edge/jvm_jcmd_heap.csv" 2 gc)" = Z ] && [ "$(col "$T/jcmd_edge/jvm_jcmd_heap.csv" 2 heap_used_kb)" = 524288 ] && [ "$(col "$T/jcmd_edge/jvm_jcmd_heap.csv" 2 heap_committed_kb)" = 1048576 ] && [ "$(col "$T/jcmd_edge/jvm_jcmd_heap.csv" 2 heap_reserved_kb)" = 2097152 ] && [ "$(col "$T/jcmd_edge/jvm_jcmd_heap.csv" 2 metaspace_used_kb)" = 102400 ] && [ "$(col "$T/jcmd_edge/jvm_jcmd_heap.csv" 2 metaspace_reserved_kb)" = 1048576 ]'
  printf '%s\n' "$PM_JCMD_HEAP_H" > "$T/jcmd_edge/shen.csv"
  mkdir -p "$T/jcmd_edge/shd"; printf '%s\n' "$PM_JCMD_HEAP_H" > "$T/jcmd_edge/shd/jvm_jcmd_heap.csv"
  cat > "$T/jcmd_edge/shen.out" <<'EOF'
Shenandoah Heap
 2097152K max, 1048576K soft max, 524288K committed, 262144K used
EOF
  $AWK -v ts=t -v epoch=1 -v ms=10 -v dir="$T/jcmd_edge/shd" "$PM_JCMD_AWK" "$T/jcmd_edge/shen.out"
  check "PM_JCMD_AWK: Shenandoah の max/committed/used 行を解析" \
    '[ "$(col "$T/jcmd_edge/shd/jvm_jcmd_heap.csv" 2 gc)" = Shenandoah ] && [ "$(col "$T/jcmd_edge/shd/jvm_jcmd_heap.csv" 2 heap_reserved_kb)" = 2097152 ] && [ "$(col "$T/jcmd_edge/shd/jvm_jcmd_heap.csv" 2 heap_committed_kb)" = 524288 ] && [ "$(col "$T/jcmd_edge/shd/jvm_jcmd_heap.csv" 2 heap_used_kb)" = 262144 ]'
  # 11-5: PM_TOP_AWK (PiB Mem・大文字単位・欠損フィールドが空のまま)
  printf '%s\n' "$PM_TOP_SUM_H" > "$T/top_edge_sum.csv"
  printf '%s\n' "$PM_TOP_PROC_H" > "$T/top_edge_proc.csv"
  cat > "$T/top_edge.txt" <<'EOF'
top - 12:00:00 up 1 day,  0:00,  0 users,  load average: 0.10, 0.20, 0.30
Tasks:   1 total,   1 running,   0 sleeping,   0 stopped,   0 zombie
%Cpu(s):  1.0 us,  0.5 sy,  0.0 ni, 98.5 id,  0.0 wa,  0.0 hi,  0.0 si,  0.0 st
PiB Mem :    1.0 total,    0.5 free,    0.2 used,    0.3 buff/cache
PiB Swap:    0.0 total,    0.0 free,    0.0 used.

    PID USER      PR  NI    VIRT    RES    SHR S  %CPU  %MEM     TIME+ COMMAND
    100 root      20   0    1.5G   512M   128K S  10.0   5.0   0:01.00 java -Djboss.home.dir=/opt/jboss
top - 12:00:05 up 1 day,  0:00,  0 users,  load average: 0.15, 0.20, 0.30
Tasks:   1 total,   1 running,   0 sleeping,   0 stopped,   0 zombie
%Cpu(s):  2.0 us,  0.5 sy,  0.0 ni, 97.5 id,  0.0 wa,  0.0 hi,  0.0 si,  0.0 st
PiB Mem :    1.0 total,    0.5 free,    0.2 used,    0.3 buff/cache
PiB Swap:    0.0 total,    0.0 free,    0.0 used.

    PID USER      PR  NI    VIRT    RES    SHR S  %CPU  %MEM     TIME+ COMMAND
    100 root      20   0    1.5G   512M   128K S  10.0   5.0   0:01.00 java -Djboss.home.dir=/opt/jboss
EOF
  $AWK -v rawf=/dev/null -v sumf="$T/top_edge_sum.csv" -v procf="$T/top_edge_proc.csv" "${pm_role_awk}${PM_TOP_AWK}" "$T/top_edge.txt"
  check "PM_TOP_AWK: PiB Mem の MiB 換算・欠損 avail は空欄・大文字 G/M/K の tokb" \
    'wellformed "$T/top_edge_sum.csv" && [ "$(col "$T/top_edge_sum.csv" 2 mem_total_mib)" = 1073741824.0 ] && [ "$(col "$T/top_edge_sum.csv" 2 mem_avail_mib)" = "" ] && [ "$(col "$T/top_edge_proc.csv" 2 virt_kb)" = 1572864 ] && [ "$(col "$T/top_edge_proc.csv" 2 res_kb)" = 524288 ] && [ "$(col "$T/top_edge_proc.csv" 2 shr_kb)" = 128 ]'
  # 11-6: PM_JSON_AWK の空入力でタブのみの行を出さない
  j_empty="$(printf '   \n\t\n' | $AWK "$PM_JSON_AWK")"
  check "PM_JSON_AWK: 空/空白のみの入力では空出力 (タブ行を出さない)" '[ -z "$j_empty" ]'
  # 11-7: PM_PROC_AWK で JBoss 消失時 (pstat/pstatus なし) に偽の 0-FD 行を出さない
  mkdir -p "$T/gone"
  printf '%s\n' "$PM_JBOSS_PROC_H" > "$T/gone/os_jboss_proc.csv"
  printf '%s\n' "$PM_SCHED_H" > "$T/gone/cpu_sched.csv"
  printf 'stat /proc/stat\nloadavg /proc/loadavg\n' > "$T/gone/list"
  $AWK -v ts=t1 -v epoch=1 -v nowms=10000 -v hz=100 -v cpus=2 -v jpid=999999 -v thf=/dev/null -v procf="$T/gone/os_jboss_proc.csv" \
      -v schedf="$T/gone/cpu_sched.csv" -v newstate="$T/gone/new" "$PM_PROC_AWK" "$T/gone/list"
  check "PM_PROC_AWK: JBoss 消失時は os_jboss_proc.csv に 0-FD 行を書かない" '[ "$(rows "$T/gone/os_jboss_proc.csv")" = 0 ]'

  rm -rf "$T"
done

echo "################ I4: run_rootfs_it.sh の非破壊コピーと終了コード"
T4=$(mktemp -d /tmp/pmi4.XXXXXX)
mkdir -p "$T4/bin" "$T4/r/usr/bin" "$T4/r/opt/jboss-eap/bin" "$T4/r/opt/jboss-eap-standalone-pristine" "$T4/r/mnt/logs/task1/perf" "$T4/copy"
printf '#!/bin/sh\nexit 0\n' > "$T4/r/usr/bin/bash"
printf '#!/bin/sh\nexit 0\n' > "$T4/r/opt/jboss-eap/bin/standalone.sh"
chmod +x "$T4/r/usr/bin/bash" "$T4/r/opt/jboss-eap/bin/standalone.sh"
printf 'keep-me\n' > "$T4/copy/existing.txt"
printf 'a\n1\n' > "$T4/r/mnt/logs/task1/perf/cpu_env.csv"
cat > "$T4/bin/unshare" <<'EOF'
#!/bin/sh
printf 'OUT=%s\n' "${FAKE_OUT:-/mnt/logs/task1/perf}"
exit "${FAKE_RC:-0}"
EOF
chmod +x "$T4/bin/unshare"
PATH="$T4/bin:$PATH" ROOTFS="$T4/r" FAKE_OUT="/mnt/logs/task1/perf" FAKE_RC=0 bash "$REPO/test/e2e/run_rootfs_it.sh" 1 1 512 "$T4/copy" >/dev/null 2>&1; r4_ok=$?
sub_ok="$(find "$T4/copy" -mindepth 1 -maxdepth 1 -type d | head -n 1)"
check "I4: 既存ファイルを消さずにサブディレクトリへコピーし COMPLETE を書く (rc=0)" \
  '[ "$r4_ok" -eq 0 ] && [ "$(cat "$T4/copy/existing.txt")" = "keep-me" ] && [ -n "$sub_ok" ] && [ -f "$sub_ok/COMPLETE" ] && [ -f "$sub_ok/perf/cpu_env.csv" ]'
PATH="$T4/bin:$PATH" ROOTFS="$T4/r" FAKE_OUT="/mnt/logs/missing" FAKE_RC=0 bash "$REPO/test/e2e/run_rootfs_it.sh" 1 1 512 "$T4/copy" >/dev/null 2>&1; r4_cpfail=$?
check "I4: 試験成功・コピー失敗時は rc=2 かつ COMPLETE なし" \
  '[ "$r4_cpfail" -eq 2 ] && [ "$(find "$T4/copy" -name COMPLETE | wc -l)" = 1 ]'
PATH="$T4/bin:$PATH" ROOTFS="$T4/r" FAKE_OUT="/mnt/logs/missing" FAKE_RC=7 bash "$REPO/test/e2e/run_rootfs_it.sh" 1 1 512 "$T4/copy" >/dev/null 2>&1; r4_both=$?
check "I4: 試験失敗・コピー失敗時は元の試験終了コード (7) を優先" '[ "$r4_both" -eq 7 ]'
rm -rf "$T4"

echo "################ JFR の変換: 0 バイトの終了時ダンプ (記録中・異常終了した JVM) があっても止めない"
# -XX:StartFlightRecording:filename=... の JVM は起動時に 0 バイトのファイルを作り、正常終了時だけ中身を書く。
# 以前はこのファイルで変換全体が中止 (rc=3) になり、記録中に jfr-csv / pack を実行すると常に失敗していた。
TJ=$(mktemp -d /tmp/pmj.XXXXXX); mkdir -p "$TJ/jfr"
if command -v java >/dev/null 2>&1 && java -XX:StartFlightRecording:filename="$TJ/jfr/rec.jfr" -version >/dev/null 2>&1 && [ -s "$TJ/jfr/rec.jfr" ]; then
  printf '%s\n' "$PM_JFR_JAVA" > "$TJ/PerfJfrCsv.java"
  : > "$TJ/jfr/perf_99_2026_12_19_00_00_00.jfr"
  java "$TJ/PerfJfrCsv.java" "$TJ/out" 10 "$TJ/jfr" > "$TJ/log" 2>&1; jrc=$?
  check "JFR の変換: 0 バイトの .jfr を読み飛ばして変換する (rc=0)" '[ "$jrc" -eq 0 ] && [ -s "$TJ/out/jfr_env.csv" ] && grep -q "^files=1 " "$TJ/log"'
  # B9: 0 バイトではないが壊れた終了時ダンプは、同じ PID のリポジトリのチャンクがあれば読み飛ばし、集計に入れない
  mkdir -p "$TJ/b9a/2026_12_19_00_00_00_77" "$TJ/b9b/2026_12_19_00_00_00_77" "$TJ/b9c"
  cp "$TJ/jfr/rec.jfr" "$TJ/b9a/2026_12_19_00_00_00_77/c1.jfr"; cp "$TJ/jfr/rec.jfr" "$TJ/b9b/2026_12_19_00_00_00_77/c1.jfr"
  head -c 40000 "$TJ/jfr/rec.jfr" > "$TJ/b9b/perf_77_2026_12_19_00_00_01.jfr"; cp "$TJ/b9b/perf_77_2026_12_19_00_00_01.jfr" "$TJ/b9c/"
  java "$TJ/PerfJfrCsv.java" "$TJ/b9a.out" 10 "$TJ/b9a" > "$TJ/b9a.log" 2>&1
  java "$TJ/PerfJfrCsv.java" "$TJ/b9b.out" 10 "$TJ/b9b" > "$TJ/b9b.log" 2>&1; b9rc=$?
  java "$TJ/PerfJfrCsv.java" "$TJ/b9c.out" 10 "$TJ/b9c" > "$TJ/b9c.log" 2>&1; b9crc=$?
  check "JFR の変換: 壊れた終了時ダンプは skipped にしてリポジトリのチャンクで変換する (rc=0・イベント数はダンプ無しと同じ)" \
    '[ "$b9rc" -eq 0 ] && grep -q "skipped (truncated" "$TJ/b9b.out/jfr_summary.csv" && [ "$(sed -n "s/.* events=\([0-9]*\) .*/\1/p" "$TJ/b9a.log")" = "$(sed -n "s/.* events=\([0-9]*\) .*/\1/p" "$TJ/b9b.log")" ]'
  check "JFR の変換: 同じ PID のチャンクが無い壊れたダンプは、これまでどおり中止 (rc=3)" '[ "$b9crc" -eq 3 ]'
  # C3: 同じ PID のチャンクがあっても、完全な終了時ダンプに含まれている (= 集計に使わない) チャンクなら置き換えにならない。
  #     読み飛ばすと壊れたダンプの JVM の分が黙って欠けるため中止する
  mkdir -p "$TJ/c3/2026_12_19_00_00_00_77"; cp "$TJ/jfr/rec.jfr" "$TJ/c3/2026_12_19_00_00_00_77/c1.jfr"
  cp "$TJ/jfr/rec.jfr" "$TJ/c3/perf_77_2026_12_19_00_00_01.jfr"; cp "$TJ/b9c/perf_77_2026_12_19_00_00_01.jfr" "$TJ/c3/perf_77_2026_12_19_00_00_02.jfr"
  java "$TJ/PerfJfrCsv.java" "$TJ/c3.out" 10 "$TJ/c3" > "$TJ/c3.log" 2>&1; c3rc=$?
  check "JFR の変換: 同じ PID のチャンクが完全なダンプに含まれるときは、壊れたダンプを読み飛ばさずに中止 (rc=3)" '[ "$c3rc" -eq 3 ]'
  # B10: URL のユーザー情報 (://ユーザー:秘密@) を JFR の環境 (JVM 引数) でも伏せる
  mkdir -p "$TJ/b10"
  if java -Djdbc.url=jdbc:mysql://app:S3cret@db:3306/app -XX:StartFlightRecording:filename="$TJ/b10/rec.jfr" -version >/dev/null 2>&1; then
    java "$TJ/PerfJfrCsv.java" "$TJ/b10.out" 10 "$TJ/b10" > "$TJ/b10.log" 2>&1
    check "JFR の変換: JVM 引数の URL のパスワードを伏せる (jfr_env.csv に S3cret が無い)" '[ -s "$TJ/b10.out/jfr_env.csv" ] && ! grep -q S3cret "$TJ/b10.out/jfr_env.csv" && grep -qF "mysql://********:********@db:3306/app" "$TJ/b10.out/jfr_env.csv"'
  fi
else
  echo "    skip (JFR を記録できる java が無い)"
fi
rm -rf "$TJ"

echo "################ P4: ④ のプローブ JVM はヒープの上限だけ付ける (GC の種類は強制しない)"
p4_lines="$(grep -c '"\${_pm_java}" -XX:-UsePerfData \${PM_PROBE_HEAP} ' "$PM")"
p4_heap="$(sed -n 's/^ *PM_PROBE_HEAP="\(.*\)"$/\1/p' "$PM")"
check "P4: 3 つのプローブに -Xms8m -Xmx32m を付け、-XX:+UseSerialGC は付けない" '[ "$p4_lines" = 3 ] && [ "$p4_heap" = "-Xms8m -Xmx32m" ] && ! grep "UsePerfData \${PM_PROBE_HEAP} " "$PM" | grep -q -- "-XX:+UseSerialGC\|TieredStopAtLevel"'
if command -v java >/dev/null 2>&1; then
  p4_flags() { (unset JAVA_TOOL_OPTIONS _JAVA_OPTIONS JDK_JAVA_OPTIONS; java -XX:-UsePerfData "$@" -XX:+PrintFlagsFinal -version 2>/dev/null) | awk '$2 ~ /^(ActiveProcessorCount|ParallelGCThreads|ConcGCThreads|CICompilerCount|UseG1GC|UseSerialGC|UseParallelGC)$/ { printf "%s=%s ", $2, $4 }'; }
  # shellcheck disable=SC2086
  check "P4: ヒープを 32MB に制限しても、判定に使うフラグ (CPU 数・GC の種類) は制限無しと同じ" '[ -n "$(p4_flags)" ] && [ "$(p4_flags)" = "$(p4_flags $p4_heap)" ]'
fi

echo "################ pm_kill_tree: 走査中に終了するプロセスがあっても木全体を止める"
# 以前は /proc/[0-9]*/stat を awk に渡しており、走査中に終了したプロセスのファイルを開けずに awk が異常終了し、
# 何も止めずに戻っていた (stop が「停止しました」と表示しても収集が残る)。短命なプロセスを作り続けながら確かめる。
kt_alive() { [ -r "/proc/$1/stat" ] && ! grep -q ') Z ' "/proc/$1/stat"; }
( while :; do /bin/true; done ) & kt_churn=$!
kt_survived=0
for kt_i in 1 2 3 4 5 6 7 8; do
  sh -c 'sleep 300 & sleep 300 & wait' & kt_root=$!
  sleep 0.2
  sh -c '. "$1"; pm_kill_tree "$2"' sh "$PM" "$kt_root" >/dev/null 2>&1
  sleep 0.3
  if kt_alive "$kt_root"; then kt_survived=$((kt_survived + 1)); pkill -P "$kt_root" 2>/dev/null; kill "$kt_root" 2>/dev/null; fi
  wait "$kt_root" 2>/dev/null
done
kill "$kt_churn" 2>/dev/null; wait "$kt_churn" 2>/dev/null
check "pm_kill_tree: 短命なプロセスが出入りしていても 8 回とも止める" '[ "$kt_survived" -eq 0 ]'

echo "################ pm_kill_tree: starttime が記録と違う PID には SIGTERM も送らない (B8)"
# 走査のあとに PID が再利用された状態を、pm_proc_start のすり替えで作る
sleep 30 & kt_victim=$!
sh -c '. "$1"; pm_proc_start() { echo 1; }; pm_kill_tree "$2"' sh "$PM" "$kt_victim" >/dev/null 2>&1
sleep 0.2
check "pm_kill_tree: starttime が一致しないプロセスには SIGTERM を送らない" 'kt_alive "$kt_victim"'
kill "$kt_victim" 2>/dev/null; wait "$kt_victim" 2>/dev/null
sleep 30 & kt_match=$!
sh -c '. "$1"; pm_kill_tree "$2"' sh "$PM" "$kt_match" >/dev/null 2>&1
sleep 0.2
check "pm_kill_tree: starttime が一致するプロセスは SIGTERM で止める" '! kt_alive "$kt_match"'
kill "$kt_match" 2>/dev/null; wait "$kt_match" 2>/dev/null

echo "################ pm_run_top: 親 PID への単体 SIGTERM で top と top-threads の両子孫も孤児化せず停止する"
TTOP="$(mktemp -d)"
mkdir -p "$TTOP/bin" "$TTOP/out" "$TTOP/work"
cat > "$TTOP/bin/top" << 'EOF'
#!/bin/sh
case "$*" in
  *-n\ 1*)
    echo "top - 00:00:00 up 1 day,  0 users,  load average: 0.00, 0.00, 0.00"
    exit 0
    ;;
  *-v*)
    echo "procps-ng 4.0.0"
    exit 0
    ;;
  *-H*)
    echo "$$" > "$TTOP_DIR/top_h.pid"
    exec sleep 300
    ;;
  *)
    echo "$$" > "$TTOP_DIR/top_c.pid"
    exec sleep 300
    ;;
esac
EOF
chmod +x "$TTOP/bin/top"
sleep 300 & ttop_jboss=$!
PATH="$TTOP/bin:$PATH" TTOP_DIR="$TTOP" FakeJboss="$ttop_jboss" sh -c '
  . "$1"
  PM_OUT="$2/out"; PM_W="$2/work"; PM_LOG_FILE="$2/out/collector.log"
  PERF_TOP_INTERVAL=10; PERF_TOP_THREADS=5; PERF_TOP_RAW=false
  pm_wait_jboss() { PM_JPID="$FakeJboss"; return 0; }
  pm_jboss_alive() { kill -0 "$FakeJboss" 2>/dev/null; }
  pm_find_jboss_pid() { echo "$FakeJboss"; }
  pm_run_top
' sh "$PM" "$TTOP" >/dev/null 2>&1 &
ttop_runner=$!
ttop_wait=0
while [ "$ttop_wait" -lt 40 ]; do
  [ -s "$TTOP/top_c.pid" ] && [ -s "$TTOP/top_h.pid" ] && break
  sleep 0.1
  ttop_wait=$((ttop_wait + 1))
done
ttop_cpid="$(cat "$TTOP/top_c.pid" 2>/dev/null || true)"
ttop_hpid="$(cat "$TTOP/top_h.pid" 2>/dev/null || true)"
check "pm_run_top: top と top -H の両サブプロセスが起動している" '[ -n "$ttop_cpid" ] && [ -n "$ttop_hpid" ] && kt_alive "$ttop_cpid" && kt_alive "$ttop_hpid"'
kill -TERM "$ttop_runner" 2>/dev/null
# (止まらない版でも待ち続けないように、5 秒で打ち切って失敗にする)
ttop_wait=0
while kt_alive "$ttop_runner" && [ "$ttop_wait" -lt 50 ]; do sleep 0.1; ttop_wait=$((ttop_wait + 1)); done
kt_alive "$ttop_runner" && kill -KILL "$ttop_runner" 2>/dev/null
wait "$ttop_runner" 2>/dev/null
ttop_rc=$?
sleep 0.3
check "pm_run_top: SIGTERM で exit 0 し、top と top -H のどちらも孤児として残らない" '[ "$ttop_rc" -eq 0 ] && ! kt_alive "$ttop_cpid" && ! kt_alive "$ttop_hpid"'
check "pm_run_top: 正常停止時に異常終了の再開 WARN ログを出さない" '! grep -q "top が終了しました" "$TTOP/out/collector.log" 2>/dev/null'
kill "$ttop_jboss" "$ttop_cpid" "$ttop_hpid" 2>/dev/null || true
wait "$ttop_jboss" 2>/dev/null || true
rm -rf "$TTOP"

echo "################ pm_run_jstat: 親 PID への単体 SIGTERM で常駐の jstat も孤児化せず停止する (3.3.9)"
TJST="$(mktemp -d)"
mkdir -p "$TJST/out" "$TJST/work"
cat > "$TJST/jstat" << 'EOF'
#!/bin/sh
case "$*" in
  *" 1 1") echo "LGCC"; exit 0 ;;
esac
echo "$$" > "$TJST_DIR/jstat.pid"
exec sleep 300
EOF
chmod +x "$TJST/jstat"
sleep 300 & tjst_jboss=$!
TJST_DIR="$TJST" FakeJboss="$tjst_jboss" sh -c '
  . "$1"
  PM_OUT="$2/out"; PM_W="$2/work"; PM_LOG_FILE="$2/out/collector.log"
  PERF_JSTAT_INTERVAL=10
  pm_wait_jboss() { PM_JPID="$FakeJboss"; return 0; }
  pm_jboss_alive() { kill -0 "$FakeJboss" 2>/dev/null; }
  pm_find_jboss_pid() { echo "$FakeJboss"; }
  pm_resolve_tool() { return 0; }
  pm_tool_desc() { echo "fake jstat"; }
  pm_tool_exec() ( exec "$TJST_DIR/jstat" "$@" )
  pm_hsperf_exists() { return 0; }
  pm_hsperf_shared_check() { return 0; }
  pm_run_jstat
' sh "$PM" "$TJST" >/dev/null 2>&1 &
tjst_runner=$!
tjst_wait=0
while [ "$tjst_wait" -lt 40 ]; do
  [ -s "$TJST/jstat.pid" ] && break
  sleep 0.1
  tjst_wait=$((tjst_wait + 1))
done
tjst_pid="$(cat "$TJST/jstat.pid" 2>/dev/null || true)"
check "pm_run_jstat: 常駐の jstat が起動している" '[ -n "$tjst_pid" ] && kt_alive "$tjst_pid"'
kill -TERM "$tjst_runner" 2>/dev/null
# (止まらない版でも待ち続けないように、5 秒で打ち切って失敗にする)
tjst_wait=0
while kt_alive "$tjst_runner" && [ "$tjst_wait" -lt 50 ]; do sleep 0.1; tjst_wait=$((tjst_wait + 1)); done
tjst_intime=1
if kt_alive "$tjst_runner"; then tjst_intime=0; kill -KILL "$tjst_runner" 2>/dev/null; fi
wait "$tjst_runner" 2>/dev/null
tjst_rc=$?
sleep 0.3
check "pm_run_jstat: SIGTERM で 5 秒以内に exit 0 し、jstat が孤児として残らない" '[ "$tjst_intime" -eq 1 ] && [ "$tjst_rc" -eq 0 ] && ! kt_alive "$tjst_pid"'
check "pm_run_jstat: 正常停止時に「終了しました。5 秒後に再開」のログを出さない" '! grep -q "が終了しました" "$TJST/out/collector.log" 2>/dev/null'
kill "$tjst_jboss" "$tjst_pid" 2>/dev/null || true
wait "$tjst_jboss" 2>/dev/null || true
rm -rf "$TJST"

echo
echo "RESULT: PASS=$PASS FAIL=$FAIL"
[ "$FAIL" -eq 0 ]
