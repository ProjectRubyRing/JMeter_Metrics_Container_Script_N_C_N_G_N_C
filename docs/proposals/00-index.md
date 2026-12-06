# 提案書の索引（c7a4b24）

`docs/review-prompts/` の依頼に対する提案書です。基準コミットは `c7a4b24`（収集器 3.2.0、レポート 3.9.2）です。行番号はその作業ツリーで確認しました。

この索引と次の 4 ファイルを追加しただけで、収集器・レポート・エントリポイント・試験・パッチの既存ファイルは変更していません。コミットもしていません。

| ファイル | 内容 |
|---|---|
| [01-bugs.md](01-bugs.md) | B1–B7。データの消失と取り違え |
| [02-implementation.md](02-implementation.md) | I1–I6。運用条件、状態、マスキング、試験、実行ユーザー |
| [03-performance.md](03-performance.md) | P1–P4。測定してから採用する性能案 |
| [04-report-output.md](04-report-output.md) | R1–R11。数値、期間、文言、説明書 |

先に実装するなら B1、B2、B7、B3、B4 です。回収済みの記録を壊す経路だからです。数値で性能を語る前に R1、R2、R5、R6 を直します。

収集器の Java を変える案（B1、B2）は、次を同時に更新します。

- `docker/base/perf-metrics.sh` の `PM_JFR_JAVA`
- `report/New-PerfMetricsReport.ps1` の `$JfrJavaSha256` に新しい SHA-256 を追加する。既存の `FF12E2218FF562D8E4F849FF0C749A757FC7E334F068121A845CC4A8BA5CCA7A`（3.0.0～3.2.0）は残す。`$JfrJavaFrom` に新しい版を足す
- `test/report/check_report_script.py` の照合
- `patches/make_patches.py` で `pin_method.patch` と `container_link_method.patch` を作り直す

Java の検証は外しません。古い入力に含まれる変換器は、許可リストに残したハッシュで従来どおり動きます。
