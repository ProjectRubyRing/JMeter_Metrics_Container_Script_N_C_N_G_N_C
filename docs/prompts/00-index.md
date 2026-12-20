# 現行ソースの調査と、修正を頼むときのプロンプト

このフォルダは、収集器 3.3.5 とレポート 3.12.9 を読んだ結果です。ソース、試験、パッチ、エントリポイントは変えていません。

`docs/proposals/` はコミット `c7a4b24`（収集器 3.2.0、レポート 3.9.2）向けです。そこに書いてある不具合の多くは、その後の版で直っています。実装するときは、このフォルダのプロンプトを使い、`docs/proposals/` は履歴として扱ってください。

| ファイル | 渡し方 |
|---|---|
| [01-bugfix-prompt.md](01-bugfix-prompt.md) | 数値や変換結果が間違う 10 件。先に B1、B4、B7 |
| [02-implementation-prompt.md](02-implementation-prompt.md) | パスワード、ログの同時追記、0.25 vCPU の説明、pack の終了コード |
| [03-performance-prompt.md](03-performance-prompt.md) | 測ってから入れる負荷の削減。P4 のヒープ上限だけは測定なしでよい |
| [04-report-output-prompt.md](04-report-output-prompt.md) | レポートの項目が、別の計算と取り違えられる箇所 |

## 構成

```
docker/base/perf-metrics.sh     収集器。POSIX sh 3.3.5。① jboss-cli ② jstat/jcmd/JFR ③ top/ps/proc ④ CPU 判定
docker/base/entrypoint.sh       PERF_METRICS_ENABLED=true のときだけ読み、JBOSS_LOG_DIR の実体へ書く
docker/front|back/Dockerfile    true なら残して install、false なら削除。USER は雛形のままコメント
ecs/taskdef-perf.example.jsonc  試験用タスク定義の例（コメント付き。そのまま RegisterTaskDefinition はできない）
report/New-PerfMetricsReport.ps1  レポート 3.12.9。Excel を使わず OOXML を書く
report/New-PerfMetricsReport.bat  実行ポリシーを回避して ps1 を起動
patches/                        元リポジトリへ当てる差分。perf-metrics.sh を変えたら make_patches.py で作り直す
test/unit                       収集器（gawk / mawk / busybox awk）
test/report                     レポート（Windows PowerShell 5.1 と PowerShell 7）
```

処理の流れは次のとおりです。

1. エントリポイントが `mid/<LOG_ID>` を決め、`perf-metrics.sh` を読み、`perf_metrics_start` を呼ぶ。
2. `PERF_TZ` は収集プロセスにだけ渡す。関数から戻る前に、JBoss へ渡す `TZ` は元に戻す。
3. 収集は `cli` `jstat` `jcmd` `top` `ps` `proc` の別プロセス。JBoss の起動は止めない。
4. CSV は EFS の `.../mid/<LOG_ID>/perf/`。`mid/current` は書き込みに使わない。
5. JFR は JBoss 起動時から記録する。CSV 化は `jfr-csv` / `pack`、または Windows の `-ConvertJfr`。
6. レポートは CSV を読み、タスクごとのブックと比較サマリーと項目説明書を書く。

## 確認して、直さなくてよいと見たもの

- 比較指標は `CmpDef` が 49 個。README の「定義上 49 指標」と一致する。
- Fargate Linux のサイズ表は 32 vCPU（61440 / 122880 / 249856 MiB）まで入っている。
- G1 の CGC / CGCT は、並行マーキングの壁時計ではなく Remark / Cleanup の停止、とシートに書いてある。
- 累計カウンタが減った区間は、新しい累計をその区間の増分にする。意図した仕様。
- 先頭区間の CPU は 0 ではなく空欄。`/proc` の巻き戻しは 0 に抑える。
- `entrypoint.sh` の `-Djavax.net.ssl.truststore`（小文字の s）は本番と揃えるため残す。
- コンテナの CPU が 64 ユニット未満のときは未指定。AWS のメタデータは、未指定のコンテナに 2 を入れる。タスク側の `Limits.CPU` は vCPU、コンテナ側は CPU ユニット、という読み分けは AWS の説明と一致する。
- `pm_kill_tree` は `/proc/*/stat` を `cat` でまとめてから awk する。3.3.5 の停止失敗の修正は入っている。
- 方法 1 のメモリリーク調査サンプルが指す目印（`PM_JCMD_TS_H`、`PM_COLLECTOR_NAMES`、`pm_run_proc`、`PERF_ENABLE_STATISTICS`）は 3.3.5 に残っている。

## 実装するとき共通の制約

- 上の「直さなくてよい」を、別の仕様に変えない。
- `report/New-PerfMetricsReport.ps1` は UTF-8 BOM、CRLF、タブなし。先頭の ASCII 起動部を壊さない。
- 埋め込みの `PerfJfrCsv.java` を変えたときだけ、新しい SHA-256 を `$JfrJavaSha256` と `test/report/check_report_script.py` に足す。既存のハッシュは残す。`patches/make_patches.py` で二つのパッチを作り直す。Java の照合は外さない。
- 収集器の CSV は列を末尾に足す。既存の列名と意味は変えない。
- 試験が落ちたら、期待値を先に書き換えず、計算がどちらを正とするかソースで確かめる。
