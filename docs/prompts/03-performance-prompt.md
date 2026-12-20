# プロンプト: 測ってから、収集と変換の負荷を下げる

あなたは `JMeter_Metrics_Container_Script_N_C_N_G_N_C` の実装担当です。このファイルの改善は、採用前と採用後の時間を同じ条件で測ったときだけ入れてください。測る前に、収集の間隔、CSV の列、レポートの数値を変えないでください。

速くするために、B1〜B3（`01-bugfix-prompt.md`）の正しさや、レポートの文言（`04-report-output-prompt.md`）を変えないでください。

すでに入っている高速化は、やり直さないでください。レポート 3.9.1 以降、行ごとの集計の多くは埋め込み C# です。3.12.9 の測定では、4 時間分（5 秒間隔）の 1 タスクが約 17.9 秒で、そのうち約 10 秒はシート XML の書き出しと圧縮です。グラフ概況は約 0.6 秒まで下がっています。この 10 秒を、アルゴリズムの推測だけで削らないでください。

ps1 は UTF-8 BOM、CRLF、タブなし。Java を変えたときは SHA-256 の追加とパッチの作り直しを、`00-index.md` の手順で行う。

---

## P1. JFR の起動時刻を知るために、同じチャンクを二度読んでいる

`readSelected` は、リポジトリごとに `peekJvmStartMs` で `RecordingFile` を開き、`jdk.JVMInformation` まで読みます。その後、採用したチャンクを `read` が最初から読み直します。

```2950:2958:docker/base/perf-metrics.sh
            Long dirStart = null;
            for (Path c : list) {
                dirStart = peekJvmStartMs(c);
                if (dirStart != null) break;
            }
            if (dirStart != null && coveredStarts.contains(dirStart)) continue;
            ...
                FileData cd = read(list.get(ci), pid == null ? "" : pid, dirStart);
```

終了ダンプが同じ JVM を覆っているときは、peek の結果でリポジトリ全体を飛ばせます。この比較は残してください。飛ばさないときの二度読みだけをやめてください。

### 実装

1. 最初のチャンクは `read` を一度だけ行い、そこから `jvmStartMs` を得る。
2. その起動時刻が、すでに成功した終了ダンプで覆われているなら、そのチャンクのイベントは集計へ混ぜず、続きのチャンクも読まない。`FILES` にも残さない（今の `continue` と同じ結果）。
3. 覆われていなければ、その `FileData` を今の `read` と同じように採用し、残りのチャンクも一度だけ読む。
4. 最後のチャンクを `ok (last chunk: ...)` にする条件は、今のままにする。B1 の PowerShell 側の採用条件とは独立です。Java の状態文字列は変えない。

### 測り方

同じ `.jfr`（目安として 200MB 以上。無ければ `test/fixtures` の小さい記録を繰り返し連結したものでよい）で、修正前と修正後の変換時間を 3 回ずつ測る。中央値を README の試験記録へ一行で残す。イベント数、`jfr_gc.csv` の行数、`jfr_hot_methods.csv` のハッシュが一致すること。遅くなる、または差が誤差の範囲なら、この変更は入れない。

---

## P2. `top` と `ps` と `proc` が、同じ 10 秒に `/proc` を別プロセスで歩いている

既定の `PERF_COLLECTORS` は `cli jstat jcmd top ps proc` です。`top` と `ps` が無いイメージでは、どちらも `/proc` からプロセス一覧を作り、`proc` が JBoss のスレッド、FD、TCP、`cpu_sched.csv` を作ります。e2e の記録では、収集全体で平均 1 コアの 1.7% です。ここが試験のボトルネックだと決めつけないでください。

### 実装してよい範囲

測って、収集プロセス自身の CPU 時間（`/proc/<pid>/stat` の utime+stime の増分）が明らかに減るときだけ、次を行う。

- `top`、`ps`、`proc` の三つのループを、一つのプロセスの一回の走査にまとめてよい。
- 出力する CSV のファイル名、列名、列順、空欄の意味は変えない。
- `status` と `stop` は、まとめたあとも三つの名前で状態を見せるか、一つの名前にまとめた理由を `collector.log` と README に書く。PID ファイルを一つにした場合、古い三つの PID ファイルが残っていても `stop` がそれらを止められること。
- jboss-cli の常駐 JVM と jstat の常駐 JVM は、この項目では触らない。間隔の既定値（10 秒、jcmd 60 秒）も変えない。

### 測り方

WSL で、JBoss の代わりに数秒眠る Java プロセスを対象に、60 秒間の収集を修正前と修正後で 3 回ずつ行う。比べるのは、収集プロセスの CPU 時間の合計と、`cpu_sched.csv` の行数と、`os_ps.csv` の列数です。CPU 時間が減らず、CSV が一行でも違うなら採用しない。

本番の Fargate では測れないので、その旨を README の未検証へ一行足す。1.7% という過去の e2e 値は書き換えない。

---

## P3. `jcmd` が 60 秒ごとに JVM を起動している

`PERF_JCMD_INTERVAL` の既定は 60 秒です。`jcmd` は呼び出しごとにプロセスを起動します。コメントどおり、ヒープ詳細とスレッド状態のための負荷です。

### やってよいこと

- 起動のたびに同じ `VM.flags -all` を読む処理が、`pm_jcmd_once` の外の周期ループにも入っていないか確認する。入っていれば、JVM の PID が変わるまで再実行しない。これは測定なしで直してよい。結果の `cpu_env.csv` のキーと値は変えない。
- 周期の `GC.heap_info`、`Compiler.codecache`、`Thread.print` を、常駐プロセスにまとめられるかは、試作の CPU 時間を P2 と同じ方法で測ってから決める。減らないなら常駐化しない。
- 既定の 60 秒は変えない。NMT を既定で有効にしない。

### 試験

`pm_jcmd_once` を PID ごとに一回へ寄せた場合、単体試験の「JVM ごとに ④ を一回判定する」が通ること。二回目のループで `flags.all` を読み直さないことを、コマンドログのスタブで確かめる。

---

## P4. ④ の判定プローブが、ツール用のヒープ上限を付けずに JVM を起動する

`jcmd` と `jstat` は `PERF_TOOL_JAVA_OPTS`（`-Xmx32m`、SerialGC）で起動します。`pm_cpu_env` の三つのプローブは、その変数を付けず、`JAVA_TOOL_OPTIONS` も外します。

```2124:2133:docker/base/perf-metrics.sh
        _pm_probe="$( (unset JAVA_TOOL_OPTIONS _JAVA_OPTIONS JDK_JAVA_OPTIONS; "${_pm_java}" -XX:-UsePerfData -Xshare:auto -XshowSettings:system -version 2>&1) )"
        ...
        _pm_pl="$( ... "${_pm_java}" -XX:-UsePerfData -Xlog:os+container=debug -version 2>&1) | ...
        _pm_pf="$( ... "${_pm_java}" -XX:-UsePerfData -XX:+PrintFlagsFinal -version 2>/dev/null) | ...
```

JDK 21 の既定ヒープはコンテナメモリの約 25% です。例のコンテナが 4096 MiB なら、プローブ 1 回で約 1 GiB を確保し得ます。三回続けて起動します。収集器の「RSS 合計 200MB 前後」には入っていません。試験開始直後の CSV に、このスパイクが混ざります。空きが少ないコンテナでは OOM の原因になります。

### 実装

三つのコマンドに `-Xms8m -Xmx32m` を付ける。`-XX:+UseSerialGC` と `-XX:TieredStopAtLevel=1` は付けない。`PrintFlagsFinal` は「オプション無しの JVM が選ぶ GC」を記録する場所なので、SerialGC を強制するとその記録が偽になります。

`-Xmx32m` だけで `UseG1GC` が変わるなら、プローブの注記に「ヒープを 32MB に制限した JVM のフラグ」と書き、ActiveProcessorCount と ParallelGCThreads が、ヒープ制限の無い JVM と一致することを単体試験で見る。一致しないフラグは、判定（`PM_JUDGE_AWK`）の入力に使わない。判定ロジックは変えない。

### 試験

三つの起動コマンドに `-Xmx32m` があり、`-XX:+UseSerialGC` が無いこと。既存の ④ の判定試験（コンテナ 512 ユニット、JVM 4 CPU → 要、推奨 1）が成功したままであること。時間の前後比較は不要です。目的はヒープの上限です。

---

## 採用しないこと

次は、このリポジトリの測定結果に対して効果が薄いので、実装しないでください。

- レポートの C# へすでに移した集計を、別の言語や別プロセスへ出さない。
- シートの XML を間引いて行や列を減らさない。数値の一致を壊す。
- 圧縮レベルを `Fastest` より遅くしない。
- 収集間隔の既定を 10 秒より大きくしない。試験の解像度が変わる。
- JFR の `settings=default` を `profile` にしない。負荷が増える。
