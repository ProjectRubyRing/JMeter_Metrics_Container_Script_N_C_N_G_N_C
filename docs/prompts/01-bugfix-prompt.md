# プロンプト: 収集と変換の不具合を直す

あなたは `JMeter_Metrics_Container_Script_N_C_N_G_N_C` の実装担当です。このファイルに書いた不具合だけを直してください。リファクタリング、文言の言い換え、性能のための作り替えはしないでください。文言と表示の修正は `04-report-output-prompt.md`、性能は `03-performance-prompt.md` です。

対象は収集器 `docker/base/perf-metrics.sh` 3.3.5 と、レポート `report/New-PerfMetricsReport.ps1` 3.12.9 です。`docs/proposals/` は古い版の文書なので、そこにある修正は入れないでください。

守ること:

- 累計が減った区間は、今どおり新しい累計を増分にする。
- G1 の GCT は停止時間の合計のままにする。並行マーキングの壁時計は足さない。
- 先頭区間の CPU は空欄のままにする。
- `entrypoint.sh` の `truststore` の綴りは変えない。
- コンテナ CPU が 64 ユニット未満なら未指定、という判定は変えない。
- JFR の Java を変えたときだけ、新しい SHA-256 を許可リストに足す。古いハッシュは残す。`test/report/check_report_script.py` も更新し、`python patches/make_patches.py <元リポジトリ>` で `pin_method.patch` と `container_link_method.patch` を作り直す。元リポジトリが手元に無いときは、パッチを推測で編集せず、作り直しが未実施だと報告する。
- ps1 は UTF-8 BOM、CRLF、タブなしを維持する。`python test/report/check_report_script.py` を通す。

完了条件は、各項目の回帰試験が、修正前は失敗し修正後は成功することです。通したコマンドと結果を報告してください。

---

## B1. Windows の `-ConvertJfr` が、3.3.5 の「最後のチャンクは読めたところまで」を捨てる

優先度は高です。標準の回収手順は、コンテナへ入らず Windows で `-ConvertJfr` することです。試験の途中や、JBoss が異常終了したあとの記録は、この経路で CSV になりません。

### いまの動き

収集器の Java は、リポジトリの最後のチャンクが途中でも、そこまで読めたイベントを残します。状態文字列は `ok` で始まります。

```2960:2963:docker/base/perf-metrics.sh
                // was killed. Keep the events read so far instead of aborting the whole conversion.
                if (ci == list.size() - 1 && !"ok".equals(cd.status) && (cd.events > 0 || list.size() > 1))
                    FILES.get(FILES.size() - 1)[3] = "ok (last chunk: " + cd.status + ")";
```

`main` は `f[3].startsWith("ok")` なら成功（終了コード 0）です。`jfr_summary.csv` の `detail` は `bytes=<サイズ> ok (last chunk: <元の状態>)` になります。

レポート側は、detail が末尾 `ok` で終わるときだけ採用します。

```4388:4391:report/New-PerfMetricsReport.ps1
                $det = [string][PerfRpt]::G($st, $r, 'detail')
                if ($det -notmatch '(?i)(?:^|\s)ok\s*$') {
                    $fn = [IO.Path]::GetFileName(([string][PerfRpt]::G($st, $r, 'name')).Replace('\', '/'))
                    $badFiles.Add($fn + ' (' + $det.Trim() + ')')
```

PowerShell で確認した事実:

- `bytes=482113 ok` は採用される。
- `bytes=482113 ok (last chunk: java.io.EOFException)` は採用されない。
- `bytes=482113 error: boom` は、今どおり不採用でよい。

そのため Java は終了コード 0 と CSV を出し、`Convert-Jfr` がそれを破棄します。警告は「不完全なファイル」です。既存 CSV が無いときは、JFR のシートができないままになります。コンテナ内の `jfr-csv` は Java の終了コードだけを見るので、同じ入力でも CSV が残ります。経路で結果が違います。

### 直し方

Java の「`ok` で始まる状態は公開してよい」に、PowerShell を合わせる。末尾が `ok` であることだけを成功にしない。

1. detail から状態トークンを取る。形は `bytes=<整数> <状態>`。状態が `ok` ちょうど、または `ok ` で始まる（`ok (last chunk: ...)` を含む）なら採用する。
2. `error`、`partial`、`truncated` だけで、`ok` で始まらないものは、今どおり変換結果を捨て、既存の `jfr_*.csv` を使う。
3. `ok (last chunk:` を含むファイルが一つでもあるときは、変換は採用したうえで、サマリーの所見に ● 参考 を一行出す。文は「JFR の最新チャンクは書き込み中か途中で切れていたため、読めたイベントまでを集計しました。件数は実際より少なくなり得ます。」とする。②JFR記録のファイル一覧には、今どおり detail を出す。
4. 完全な `ok` だけの変換では、この所見を出さない。

Java の文字列と許可リストは、この項目だけでは変えない。

### 試験

`test/report/` に、次を足す。

- detail が `bytes=10 ok (last chunk: java.io.EOFException)` の `jfr_summary.csv` と、対応する 8 個の CSV があるとき、`Convert-Jfr` の検証関数が結果を捨てない。
- detail が `bytes=10 error: boom` のときは捨てる。
- detail が `bytes=10 ok` のときは捨てない。
- 部分チャンクを採用したブックの所見に、上の ● 参考 があり、完全な `ok` だけのブックには無い。

検証関数が `Convert-Jfr` のローカル関数で直接呼べない場合は、同じ判定を `[PerfRpt]` の public メソッドに出し、既存の終了コード 3 の扱い（既存 CSV を保持）は変えない。

---

## B2. 時計が 6 秒より大きく進むと、jstat の期間合計が寿命全体の累計になる

優先度は中です。NTP が時計を進めた区間で、Young GC の回数や GC 時間が、その区間の増分ではなく JVM 起動からの累計になります。期間合計は、それまでの増分と二重に数えます。

### いまの動き

`CounterRestarted` は、稼働秒が戻ったときだけでなく、epoch の進みから稼働秒の進みを引いた差が 6 秒を超えるときも再起動とみなします。

```1183:1190:report/New-PerfMetricsReport.ps1
    public static bool CounterRestarted(string[] r, string[] p, int ui, int ei) {
        object a = V(r, ui), b = V(p, ui);
        if (a == null || b == null || (double)a < 0 || (double)b < 0) return false;
        if ((double)a < (double)b) return true;
        object e = V(r, ei), f = V(p, ei);
        return e != null && f != null && (double)e > (double)f &&
            ((double)e - (double)f) - ((double)a - (double)b) > 6.0;
    }
```

再起動とみなすと `CounterDelta` は差ではなく、その行の累計そのものを返します。`SumCounterDeltas` が GC 回数、GC 時間、セーフポイント、JIT の期間合計に使っています。jstat には `uptime_s` があるので、この経路に入ります。uptime 列の無い CLI の毎秒は、この第二条件には入りません。

数値例:

| 行 | epoch | uptime_s | YGC |
|---|---:|---:|---:|
| 前 | 1000 | 100 | 1000 |
| 後（時計だけ +30 秒） | 1040 | 110 | 1002 |

稼働秒は増えている。epoch の差 40 から稼働秒の差 10 を引くと 30 で、6 を超える。増分は 2 ではなく 1002 になる。期間の Young GC 回数は、約 1000 回多く出ます。

本当の再起動で、次の観測までに新しい JVM の累計が前の累計を超える場合は、差を取ると少なく数えます。稼働秒が戻る再起動は、今の第一条件で正しく拾えています。第二条件は「PID が変わった」のか「時計が進んだ」のかを区別できません。jstat の CSV に PID が無いためです。

### 直し方

1. `pm_jstat_csv` の見出しを `timestamp,epoch,uptime_s,...` から、末尾に `pid` を足した形にする。各データ行の末尾に、そのとき見ている JBoss の PID を書く。ファイルが既にあり見出しが古いときは、見出しを書き換えない（既存の収集を壊さない）。新しいプロセスが空のファイルへ書くときだけ新見出しにする。
2. レポートは、`pid` 列がある連続行で PID が同じなら、第二条件では再起動にしない。増分は普通の差、経過秒は稼働秒の差（稼働秒が増えていないときだけ epoch の差）にする。
3. PID が変わったとき、または稼働秒が戻ったときは、今どおり再起動として、その行の累計を増分にする。経過秒は新しい稼働秒にする。
4. `pid` 列が無い旧 CSV は、今の第二条件を残す。旧ファイルの期間合計の意味は変えない。項目説明書には、「pid がある記録では、PID が同じ間は時計の進みだけで再起動にしない」と一行足す。
5. シートの「CSV 原文」に `pid` を出さない。`Test-CsvOmitted` の `jvm_jstat_gc` に `pid` を足す。計算の材料だからです。

### 試験

- 収集器の単体試験: jstat の模した出力 1 行が、新見出しで末尾 PID になる。
- レポート: 上の数値例で、PID が同じなら Young GC の増分は 2、期間合計も 2。PID が変わった同じ数値なら増分は 1002。
- `pid` 列の無い同じ数値例は、今どおり増分 1002（旧 CSV の互換）。
- 稼働秒が戻る行は、PID 列の有無にかかわらず再起動。

収集器を変えるので、パッチの作り直し手順に従う。Java は変えない。

---

## B3. コードキャッシュの空き合計が、別の 10 秒区間の値を混ぜる

優先度は中です。②JVM統計（JFR）のコードキャッシュ空きは、その区間の合計であるべきゲージです。区間によってセグメントのイベントが欠けると、前の区間の空きを足します。

### いまの動き

`jdk.CodeCacheStatistics` はセグメントごとに `cc_free.<種別>` として、間隔のバケットへ入ります。書き出しで全セグメントが揃ったバケットだけ合計します。ただし「揃った」の判定に、バケットをまたいで残す `lastCcFree` を使っています。

```3386:3398:docker/base/perf-metrics.sh
                Map<String, Double> lastCcFree = new HashMap<>(), lastCcFull = new HashMap<>();
                for (Map.Entry<Long, Map<String, Double>> en : jd.stats.entrySet()) {
                    ...
                    if (hasFree && lastCcFree.size() == allCcFree.size()) {
                        double free = 0;
                        for (double d : lastCcFree.values()) free += d;
                        v.put("code_cache_free_mb", free);
                    }
```

`allCcFree` は記録全体で一度でも見たキーです。バケット 1 が NonNMethod=10 だけ、バケット 2 が NonProfiled=20 だけのとき、バケット 2 の合計は 10+20 になります。10 はその区間の測定ではありません。`cc_full` も同じです。

### 直し方

合計は、そのバケットのマップだけから計算する。そのバケットに全セグメントが揃っているときだけ `code_cache_free_mb` と `code_cache_full_count` を書く。一つでも欠けたら、そのバケットの合計は空欄にする。前のバケットの値は足さないし、繰り越さない。

これは埋め込み Java の変更です。SHA-256 の追加、`check_report_script.py`、二つのパッチの作り直しを、ファイル先頭の共通手順どおりに行う。3.3.5 までのハッシュは残し、`-ConvertJfr` は古い変換器も実行できるようにする。

### 試験

`test/fixtures/perf_sample/jfr/PerfJfrCsv.java` と同じ入力を、収集器が書く Java で動かし、次を見る。

- 同じ 10 秒バケットに全セグメントがある行は、空きの合計がセグメントの和と一致する。
- 次のバケットが 1 セグメントだけの行は、合計列が空である。前のバケットの空きが混ざらない。
- 既存の、全セグメントが揃うサンプルの合計値は変えない。

Java の単体は、収集器からソースを取り出して `java` で実行する既存のやり方に合わせる。新しい期待値を、直す前の Java で一度走らせ、今の誤った合計が出ることを確認してから直す。

---

## B4. `-To` で切ったあとの JVM の cpu_env が、期間中の取り分とヒープになる

優先度は高です。時系列は `-From` / `-To` で切れます。`cpu_env.csv` はファイル全体の最後の PID を使います。再起動の前で期間を切っても、再起動後の取り分と `-Xmx` で CPU とヒープを評価します。

### いまの動き

時系列は `Read-PerfCsv` が `$script:FromEpoch` と `$script:ToEpoch` を渡します。`cpu_env` は `$AllNames` 側で、範囲を付けずに読みます。

```4597:4599:report/New-PerfMetricsReport.ps1
    foreach ($n in $AllNames) {
        $src = $(if ($n.StartsWith('jfr_')) { $jfrDir } else { $dir })
        $t = Read-PerfTable (Join-Path $src ($n + '.csv')) $n ([double]::MinValue) ([double]::MaxValue) ($n -eq 'cpu_env')
```

その表の最終行の PID だけを残します。

```4657:4664:report/New-PerfMetricsReport.ps1
    # ---- ④ CPU 環境 (cpu_env.csv。JBoss が再起動していれば最後の JVM) ----
    ...
        $t = $envTable; $lastPid = $PerfRpt::G($t, $t.Rows[$t.Rows.Count - 1], 'pid')
        foreach ($r in $t.Rows) {
            if ($PerfRpt::G($t, $r, 'pid') -ne $lastPid) { continue }
```

`$share` と `jvm.MaxHeapSize` はこの `$CE` から出ます。JFR の上位は `Select-JfrJvm` が `-To` 以前の JVM を選びます。cpu_env だけが期間の外を見ます。

数値例:

| PID | epoch | share_vcpu | MaxHeapSize |
|---|---:|---:|---:|
| 111 | 1000 | 0.25 | 512 MB |
| 222 | 2000 | 2 | 4096 MB |

`-To` が epoch 1500 のとき、CPU の時系列は PID 111 の 0.24 コアです。レポートは share 2.0 で割り、使用率 12%（余裕が大きい）と出します。正しい分母は 0.25 で、使用率は 96%（不足）です。ヒープの推奨も 4096 MB 側になります。

`cpu_env` は JVM の起動のたびに追記されます。`-To` が無いときは、最後の JVM を使う今の動作で正しいです。

### 直し方

1. `epoch` 列があるときは、`epoch <= ToEpoch` の最後の行の PID を採用する。`-To` が無い（`ToEpoch` が最大値）ときは、今どおりファイルの最後の PID です。
2. その PID の行のうち、`epoch` が `FromEpoch` 以上 `ToEpoch` 以下のものだけを `$CE` に入れる。同じ PID で期間外の古い値を重ねない。
3. `epoch` 列が無い旧ファイルは、今どおり最終行の PID にする。
4. ④CPU判定シートと詳細分析の取り分・最大ヒープは、この PID の値だけを使う。期間内にその PID の行が無いときは、cpu_env が無いときと同じ「取り分不明」にする。後の JVM の値で埋めない。

### 試験

上の 2 行の `cpu_env.csv` と、epoch 1000〜1400 の `cpu_sched.csv`（JBoss の CPU 0.24 コア）で `-To` を epoch 1500 にする。詳細分析の取り分が 0.25 vCPU、使用率が約 96% であること。`-To` 無しでは取り分 2 vCPU のままであること。`epoch` 列の無い 1 PID の旧形式は、今の判定のままであること。

---

## B5. 起動時刻が空の JFR 行を捨て、期間の終わりの JVM だと書く

優先度は中です。`jvm_start_ms` が空の行は別の JVM として数えますが、選べる候補に入らず、選んだ数値の JVM だけを残すときに削除されます。どれも `-To` より前に起動していなくても、「対象期間の終わりに動いていた」と書きます。

### いまの動き

```4476:4498:report/New-PerfMetricsReport.ps1
function Select-JfrJvm([hashtable]$tables, [double]$toEpoch) {
    ...
        foreach ($r in $t.Rows) { $v = [PerfRpt]::V($r, $ci); if ($null -ne $v) { [void]$starts.Add([double]$v) } else { $hasBlank = $true } }
    ...
    foreach ($s in $starts) { if ($s / 1000.0 -le $toEpoch) { $pick = $s } }
    if ($null -eq $pick) { $pick = $starts.Min }
    ...
        foreach ($r in $t.Rows) { $v = [PerfRpt]::V($r, $ci); if ($null -ne $v -and [double]$v -eq $pick) { $keep.Add($r) } }
```

所見の文（4611 行）は、この pick を常に「対象期間の終わりに動いていた JVM」と呼びます。コメントは「無ければ最も古いもの」と書いています。文にはその但し書きがありません。

例:

- 起動時刻 1000000 の `oldMethod` と、起動時刻が空の `newMethod` が同じファイルにある。`-To` 無しでは pick が 1000000 になり、`newMethod` は消える。文は oldMethod の JVM が期間の終わりだと読む。
- 起動が epoch 2000 と 3000 だけで、`-To` が epoch 1000。どちらも期間の終わり以前ではない。pick は 2000（最小）なのに、文は期間の終わりに動いていたと読む。

二つの数値の起動時刻があり、`-To` がその間にあるケースは、今の試験が守っています。その結果は変えないでください。

### 直し方

1. `-To` 以前に起動した数値があるときは、今どおりその中で最も新しいものを残す。
2. 該当する起動が無く、最小の起動時刻へ落とすときは、所見と②JFR上位・②JFR記録の説明を「期間の終わり以前に起動した JVM が無いため、最も古い起動時刻の集計です」にする。「終わりに動いていた」とは書かない。
3. `jvm_start_ms` が空の行は、数値の起動時刻が一つも無いときだけ残す。数値の JVM を選んだときは空の行を載せない、という今の削除は維持してよい。そのときは所見に「起動時刻が空の行は、どの JVM か確定できないため載せていません」を足す。
4. `jvm_start_ms` 列が無いファイルはフィルタしない。そのファイルに「終わりに動いていた JVM」とは書かない。

### 試験

- 起動 1000 秒と 3000 秒、`-To` が 2000 秒のとき、選ぶのは 1000 秒。既存の `test_jfr_aggregates_use_the_jvm_running_at_the_end_of_the_period` が成功したままであること。
- 起動が 2000 秒と 3000 秒だけで `-To` が 1000 秒のとき、行は 2000 秒のままで、文に「最も古い起動時刻」とあり「終わりに動いていた」が無いこと。
- 数値の起動が一つと、空の起動の行があるとき、空の行はシートに無く、所見が空の行を載せていないと書くこと。

---

## B6. `-UseRecordedTime` が、収集開始時の UTC オフセットを期間全体に足す

優先度は中です。日本（夏時間なし）の表示は変わりません。夏時間があるタイムゾーンで、切り替えをまたぐ試験の時刻が 1 時間ずれます。

### いまの動き

`perf.utc_offset` は収集開始時の `date +%z` を 1 回だけ書きます。`-UseRecordedTime` は、すべての epoch にその秒数を足して Excel の日時にします。

```1223:1224:report/New-PerfMetricsReport.ps1
    public static double XT(double ep) {
        if (UseRecorded) return (ep + RecOffset) / 86400.0 + 25569.0;
```

CSV の `timestamp` は、その瞬間の現地時刻です。夏時間の切り替え後は、固定オフセットと 1 時間違います。

例: 収集開始が Europe/Berlin の `+0100`。切り替え後の行の `timestamp` が `2026-03-29 03:30:00`（CEST、UTC 01:30）でも、表示は `2026-03-29 02:30:00` になります。

### 直し方

`-UseRecordedTime` のとき、行の `timestamp` を現地壁時計として解釈できるなら、その壁時計を Excel のシリアルにする。`timestamp` が空の行だけ、`epoch + perf.utc_offset` を使う。オフセットの取り方（`+0900` と `+09:00`）は今の `Get-RecOffsetFromMeta` のままにする。

グラフの横軸も同じ関数を通るので、シートの日時とグラフの時刻が分かれないようにする。`-UseRecordedTime` 無し（PC のタイムゾーン）の経路は変えない。3.12.8 で直した、15 分キャッシュの夏時間処理は、PC のタイムゾーン側だけに残す。

### 試験

`utc_offset=+0100`、`timestamp=2026-03-29 03:30:00`、その UTC に合う `epoch` の 1 行を `-UseRecordedTime` で読む。表示が `2026-03-29 03:30:00` であること。`timestamp` が空で同じ epoch の行は、`+0100` を足した `02:30` のままでよい。`+0900` の既存の `Test-PerfTimestamp.ps1`（`epoch + 32400`）が成功したままであること。

---

## B7. 統計が無効なデータソースは、実行時の有効化リストに入らない

優先度は高です。プール統計が式で有効にならないデータソースは、① が実行時に `statistics-enabled=true` へ切り替える、と収集器の先頭に書いてあります。カウンタが `undefined` の応答では、その切り替えが走りません。レポートは統計無効を「判断できません」と出せますが、収集が自分で有効にする経路が止まっていると、試験のあいだ中そのデータソースは空のままです。

### いまの動き

プール統計の読み取りだけ、`resolve-expressions=true` がありません。

```1067:1067:docker/base/perf-metrics.sh
        pm_cli_q "dsp.${_pm_t}" "/subsystem=datasources/${_pm_r}=*/statistics=pool:read-resource(include-runtime=true)"
```

CSV へ書く直前に、`InUseCount` が空の要素を捨てます。有効化リストへの追加はその後です。

```1321:1331:docker/base/perf-metrics.sh
    # ① データソース (プール統計の無い要素は書かない)
    for (i = 1; i <= NO["ds"]; i++) {
      ent = ORD["ds", i]; split(ent, e, SUBSEP)
      if (g("ds", ent SUBSEP "p", "InUseCount") == "") continue
      st = g("ds", ent SUBSEP "p", "statistics-enabled")
      ...
      if (enlist != "" && st == "false") print ... > enlist
    }
```

`norm()` は DMR の `undefined` を空文字にします。統計が無効なプールは `InUseCount => undefined` かつ `statistics-enabled => false` です。`continue` が先なので `cli.enable` に名前が書かれず、`pm_cli_enable_stats` は何もしません。属性読み取り（jndi-name など）で要素自体は表に残ります。

式が解決されず `expression ${...}` のまま返ったときも、`st == "false"` にならないため、同じリストに入りません。Undertow とトランザクションの読み取りは、すでに `resolve-expressions=true` です。

単体試験は、`InUseCount` を数値のまま `statistics-enabled` だけ `false` にしています。この形ではリストに入るので、試験は通り、実応答は通りません。

### 直し方

1. プールの `read-resource` に `resolve-expressions=true` を足す。
2. `statistics-enabled` が `false` の要素は、`InUseCount` が空でも有効化リストへ書く。
3. その要素の CSV 行は、今どおり書かなくてよい（空の 0 を実測として並べない）。リストに入ることが目的です。
4. 統計がすでに `true` で `InUseCount` がある行は、今の CSV のままにする。

### 試験

`InUseCount => undefined` かつ `statistics-enabled => false` の ExampleDS と ExampleXADS を含む jboss-cli の応答で、両方の名前が enlist ファイルに出ること。今の数値つき ExampleDS の CSV 行は変えないこと。

---

## B8. `stop` の SIGTERM が、PID の再利用先へ飛ぶ

優先度は中です。SIGKILL の前だけ starttime を見ています。SIGTERM は、スナップショットの PID へ無条件です。

### いまの動き

```571:587:docker/base/perf-metrics.sh
    for _pm_e in ${_pm_pairs}; do
        kill -TERM "${_pm_e%%:*}" 2>/dev/null
    done
    ...
        if kill -0 "${_pm_p}" 2>/dev/null && [ "$(pm_proc_start "${_pm_p}" 2>/dev/null)" = "${_pm_s}" ]; then
            kill -KILL "${_pm_p}" 2>/dev/null
```

`/proc` を読んでから SIGTERM するまでのあいだに、収集器自身の短い子プロセスが終わり、同じ PID がコンテナ内で再利用されると、無関係なプロセスに SIGTERM が届きます。`pm_stop` と jboss-cli の応答打ち切りの両方が `pm_kill_tree` を使います。

### 直し方

SIGTERM の前にも `pm_proc_start` を呼び、記録した starttime と違う PID は送らない。SIGKILL の確認はそのまま。starttime が取れなかった古い状態ファイルは、今どおり PID だけで止めてよい（止められないよりは安全側が、ここで言う「記録と一致するときだけ殺す」です。starttime が空の組は、これまでどおり PID へ SIGTERM してよい）。

### 試験

記録した PID の starttime を別の値にすり替えたスタブで、その PID にシグナルを送らないこと。starttime が一致するプロセスは SIGTERM されること。既存の「`/bin/true` が大量に終了しても探索が落ちない」試験は維持する。

---

## B9. 0 バイトでない壊れた終了ダンプが、リポジトリの変換ごと止める

優先度は中です。3.3.5 は 0 バイトの `perf_<pid>_*.jfr` を読み飛ばします。サイズが 1 バイト以上で、途中で切れた終了ダンプは対象外です。リポジトリのチャンクが読めても、変換は終了コード 3 で CSV を書きません。

### いまの動き

終了ダンプは先に読み、状態が正確に `ok` のときだけ「この JVM はダンプで足りる」に入れます。`truncated` や `partial:` のダンプは `FILES` に残ります。

```2936:2944:docker/base/perf-metrics.sh
        for (Path f : dumps) {
            ...
            FileData fd = read(f, pid);
            count++;
            if ("ok".equals(fd.status)) {
                if (fd.jvmStartMs != null) coveredStarts.add(fd.jvmStartMs);
```

`ok (last chunk: ...)` への書き換えは、リポジトリの最後のチャンクだけです。終了ダンプにはかかりません。`main` は、状態が `ok` で始まらないファイルが一つでもあると終了コード 3 で、`writeAll` を呼びません。

`read` は失敗の前に `mergeGc` と `mergeAgg` を呼びます。終了コード 3 で書き出さないため、今は二重には残りません。ダンプを失敗扱いで残したままリポジトリも成功させると、壊れたダンプのイベントとチャンクのイベントが両方足されます。修正ではそれを禁止してください。

### 直し方

これは埋め込み Java の変更です。SHA-256 は B3 とまとめて 1 回でよい。古いハッシュは残す。

1. 終了ダンプの状態が `ok` でないときは、そのファイルのイベントをホットメソッド、競合、I/O、VM 操作、GC の集計へ入れない。
2. そのダンプの `jvmStartMs` を covered に入れない。同じ PID の `repo/` は今どおり読む。
3. `jfr_summary.csv` には、そのダンプを `skipped` と理由つきで書く。`main` の失敗判定には入れない。
4. リポジトリも含め、`ok` で始まらないファイルが残っているときは、今どおり終了コード 3 で既存 CSV を残す。0 バイトの終了ダンプを最初から候補に入れない動作は変えない。

B1 の「最後のリポジトリチャンクは `ok (last chunk: ...)` のまま公開する」は維持する。終了ダンプをその文字列に書き換えない。

### 試験

妥当なリポジトリチャンクの横に、中身が壊れていてサイズが 0 でない `perf_<pid>_*.jfr` を置く。終了コード 0。`jfr_summary.csv` にそのダンプが skipped とあり、チャンクのイベント数がダンプ無しのときと一致する。0 バイトの終了ダンプを置く既存の試験は維持する。

---

## B10. `user:password@host` の形が、CSV と JFR の環境に残る

優先度は中です。`-Dpassword=...` と `--password` は伏せられます。引用符 1 文字のパスワードも伏せられます。これは 3.3.5 で確認済みなので、その正規表現を弱めないでください。空の `""` を残す仕様も維持します。

伏せられない例は、鍵の名前が password ではない URL です。

`-Djdbc.url=jdbc:mysql://app:S3cret@db:3306/app`

この文字列は `os_ps.csv`、`os_top_*.csv`、`jvm_info.txt`、`jfr_env.csv` の JVM 引数に出ます。マスクは `password` や `secret` などの語幹が `=` または `:` の直前にあるときだけ動きます。`://app:S3cret@` はその形ではありません。

データソースのパスワード属性は読んでいません。その許可リストは変えないでください。

### 直し方

既存の鍵マスクのあと、シェルの `mask`、`PM_MASK_SED`、埋め込み Java の `MASK` の三か所で、`://ユーザー:秘密@` を `://********:********@` にする。ホスト名とパスは残す。`password=` を含む JDBC URL をすでに伏せる試験は、そのまま成功させる。

Java を変えるので、SHA-256 の追加は B3・B9 と同時でよい。

### 試験

上の URL を `pm_mask_args` と awk の `mask` と Java の `maskSecrets` に通し、`S3cret` が残らないこと。`-Dpassword="a"` は `********`、`-Dpassword=""` はそのまま、であること。
