# JMeter 性能試験用メトリクス収集とモノトーン Excel レポート

ECS (Fargate) のコンテナで動く **UBI 9.8 + Red Hat build of OpenJDK 21 + JBoss EAP 8.1** から、
JMeter などの性能試験の間に **CloudWatch Container Insights (拡張) では見えない値だけ** を一定間隔で集め、
Windows 11 の PowerShell で **モノトーンの Excel レポート** にします。

| 区分 | 道具 | 何が分かるか |
|---|---|---|
| ① | jboss-cli | DB 接続プール (使用中・待ち・取得失敗・取得時間・XA、接続検証とアイドル保持の設定)、HTTP リスナー、セッション、IO ワーカー (HTTP 処理スレッド)、EE / EJB スレッドプール、トランザクション、JVM (スレッド・クラス・ヒープ・NIO バッファ・サーバーの状態) |
| ② | jstat / jcmd / JFR | ヒープ各領域・GC の回数と時間・GC の原因・セーフポイント・JIT、G1 のリージョン・メタスペース・コードキャッシュ・ネイティブメモリ、スレッドの状態 (DB 接続待ちを含む)、GC ごとの停止時間、CPU を使ったメソッド、ロック待ち、I/O 待ち |
| ③ | top / ps / proc | プロセス別・JBoss のスレッド別 CPU、JBoss のスレッドの用途別 (HTTP 処理・GC・JIT など) の CPU と状態、FD 数、TCP 接続 (状態・接続先) |
| ④ | ECS メタデータ・cgroup・jcmd | `-XX:ActiveProcessorCount` の要否の判定と根拠 (このコンテナの CPU の取り分 ⇔ JVM が認識した CPU 数)、CPU の待ち・steal・スロットリングの推移 |

Container Insights (拡張) で見られるタスク・コンテナの CPU 使用率 / 使用量・メモリ使用量・ネットワーク / ストレージの転送量・再起動回数は取得しません。

性能試験用の実装は **`docker/base/perf-metrics.sh` の 1 ファイル** にまとめてあります (POSIX sh、3.3.2)。
ビルド引数 `PERF_METRICS_ENABLED=true` でビルドしたイメージだけに入り、エントリポイントが起動時に読み込みます。
`false` (既定) でビルドすると、イメージから削除されて本番と同じ中身になります。

---

## 1. 構成

```
docker/base/perf-metrics.sh        性能試験用の実装 (①②③④ の収集・判定・JFR の CSV 変換・状態確認・まとめ)
docker/base/entrypoint.sh          pin 方式のエントリポイント + 6-B (有効なときだけ perf-metrics.sh を読み込むフック)
docker/base/Dockerfile             perf-metrics.sh を配置 (base では置くだけ)
docker/front/Dockerfile            ビルド引数 PERF_METRICS_ENABLED / PERF_INTERVAL / PERF_PROCPS
docker/back/Dockerfile             同上
report/New-PerfMetricsReport.ps1   Excel レポート (Windows PowerShell 5.1 / PowerShell 7。Excel 不要)
report/New-PerfMetricsReport.bat   起動用 (実行ポリシーを回避して .ps1 を起動。コマンドプロンプトから実行できる)
ecs/taskdef-perf.example.jsonc     性能試験用タスク定義の例 (/tmp のボリューム・メモリ・cpu・ECS Exec)
patches/                           元の ECS_EFS_Dockerfile_Symboliclink_lite へ当てるパッチ (pin 方式 / コンテナ専用リンク方式)
docs/EXPLANATION.md                解説 (仕組み・歴史・背景・小学生にもわかる説明)
docs/report_item_guide_base64.txt  以前の方式の固定の項目説明書 (.xlsx) を Base64 にしたテキスト (3.6.0 からはレポートと一緒に作成。2-6)
docs/make_report_item_guide.py     以前の方式の固定の項目説明書と、その Base64 のテキストを作るスクリプト
test/                              試験 (単体・エントリポイント・結合・レポート)
```

`docker/` は元のプロジェクト `ECS_EFS_Dockerfile_Symboliclink_lite/pin_method/docker` (正本・本番と同じ `CMD=eap`) と同じ中身に、
性能試験用の追加だけをしたものです。追加以外の動作は変えていません (元の試験 333 件が変更前後とも合格)。
`docker/` のコメントにある `docs/LOG_ROTATION.md`・`docs/TROUBLESHOOTING.md`・`docs/DESIGN.md` は元のプロジェクトの文書で、このリポジトリには含みません
(元のファイルと差分を小さく保つため、コメントはそのままにしています。GitHub の `ProjectRubyRing/ECS_EFS_Dockerfile_Symboliclink_lite` には
`docs/TROUBLESHOOTING.md` と、server.log の日付変更時のローテーションを扱う `docs/SERVER_LOG_DATE_ROLLOVER.md` があります。`LOG_ROTATION.md`・`DESIGN.md` は GitHub にはありません)。

## 2. 使い方

### 2-1. ビルド

```sh
# base (全サービス共通)
docker build -t myapp-base:latest --build-arg BASE_IMAGE=<UBI 9.8 + OpenJDK 21 + JBoss EAP 8.1 のイメージ> docker/base

# 性能試験用 (タグは本番と分ける。Service_Name / Component_name は本番と同じ値 = ログの出力先が本番と同じ)
docker build -t intra-web-front:perf \
  --build-arg BASE_IMAGE=myapp-base:latest \
  --build-arg Service_Name=intra-web \
  --build-arg Component_name=intra-web-front \
  --build-arg PERF_METRICS_ENABLED=true \
  --build-arg PERF_INTERVAL=10 \
  docker/front

# 本番用 (既定の false。perf-metrics.sh はイメージから削除される)
docker build -t intra-web-front:latest --build-arg BASE_IMAGE=myapp-base:latest \
  --build-arg Service_Name=intra-web --build-arg Component_name=intra-web-front docker/front
```

| ビルド引数 | 既定 | 意味 |
|---|---|---|
| `PERF_METRICS_ENABLED` | `false` | `true` で perf-metrics.sh を残して有効化。`true` / `false` 以外はビルドエラー |
| `PERF_INTERVAL` | `10` | 収集の既定の間隔 (秒)。タスク定義の environment でも上書きできる |
| `PERF_PROCPS` | `auto` | top / ps (procps-ng) が無ければ microdnf / dnf で入れる。入らなくてもビルドは続き、③ は /proc から同じ項目を算出する (`true` = 入らなければ失敗、`false` = 入れない) |

**実行ユーザー (UID/GID) の注意**: `docker/front/Dockerfile`・`docker/back/Dockerfile` 末尾の `# USER jboss` は雛形のためコメントアウトされています。本番・試験ともベースイメージ本来の実行ユーザー (`docker inspect --format '{{.Config.User}}' <base_image>` 等で確認) に合わせて `USER` を有効化するか、ECS タスク定義の `user` (`uid:gid`) を明示してください。EFS アクセスポイントの POSIX UID/GID (書き込み権限)、`configuration-seed` の読み取り権限、`/tmp` 経由で `jstat` / `jcmd` が JVM へアタッチできる同一ユーザー条件を確認してください (なお ECS Exec のシェルは通常 root で起動します)。

有効なイメージは、起動時のログ (CloudWatch Logs) に次の枠を出します。

```
[perf-metrics] [start] ======================================================================
[perf-metrics] [start]  性能試験用メトリクス収集: 有効  (perf-metrics.sh 3.3.2 / PERF_METRICS_ENABLED=true)
[perf-metrics] [start]  出力先 : /mnt/logs/<Component_name>/logs/<Service_Name>/mid/<LOG_ID>/perf
[perf-metrics] [start]  ① jboss-cli : 10 秒間隔  DB 接続プール・HTTP・セッション・スレッドプール・トランザクション・JVM
[perf-metrics] [start]  ② jstat     : 10 秒間隔  ヒープ・GC・GC 原因・セーフポイント   jcmd: 60 秒間隔  (...)
[perf-metrics] [start]     JFR       : JBoss の起動時から記録 (統計イベント 10 秒間隔、settings=default、最大 24h / 1g)
[perf-metrics] [start]  ③ top / ps  : 10 / 10 秒間隔  ...
[perf-metrics] [start]  ④ CPU 数    : JVM 起動後に ActiveProcessorCount の要否を判定 (cpu_env.csv) ...
[perf-metrics] [start]  ※ Container Insights (拡張) で見られる CPU・メモリ・ネットワーク・ストレージの使用量は取得しません
[perf-metrics] [start] ======================================================================
```

イメージに perf-metrics.sh が無いのに `PERF_METRICS_ENABLED=true` を渡した場合は警告だけを出し、JBoss はそのまま起動します。
収集側で何が起きても JBoss の起動は止めません。

### 2-2. タスク定義

[ecs/taskdef-perf.example.jsonc](ecs/taskdef-perf.example.jsonc) を参照してください。本番との違いは次のとおりです。

- **`/tmp` に書き込めるボリューム** (jstat / jcmd が JVM に接続するため)。フロント / バックで別のボリュームにする
- **メモリの余裕** (収集用の JVM などで RSS 合計 200MB 前後)
- **コンテナの `cpu`** (④ の判定で「このコンテナの取り分」を確実に求めるため。未指定ならタスクの cpu ÷ JVM のコンテナ数)
- **実行ユーザー (`user`)** (Dockerfile で `USER` をコメントアウトしたままにする場合、ベースイメージと EFS アクセスポイントの POSIX UID/GID に合わせて明示)
- **ECS Exec** (状態確認などの対話コマンドを使う試験専用時のみ。**注意**: AWS ECS Exec / SSM Agent は `readonlyRootFilesystem: true` をサポートしません。標準運用は `readonlyRootFilesystem: true` のまま自動収集 + EFS 回収 + Windows 側でのレポート生成 / `-ConvertJfr` とし、ECS Exec を使う場合のみ承認された非本番タスク定義で `readonlyRootFilesystem: false`、`--enable-execute-command`、タスクロールの `ssmmessages:*` 権限を設定してください)

### 2-3. 出力先

`readonlyRootFilesystem=true` でも書き込める EFS 上の、JBoss のログと同じタスク専用ディレクトリの下に書きます。

```
/mnt/logs/<Component_name>/logs/<Service_Name>/mid/<LOG_ID>/perf/
  (最後に起動したタスクの分は /mnt/logs/<Component_name>/logs/<Service_Name>/mid/current/perf/ から辿れる)
```

`mid/current` は全タスクが共有して張り替えるリンクなので、書き込みには使いません (pin 方式で server.log を実体パスへ固定しているのと同じ理由)。
FIFO などの作業ファイルは `/tmp/perf-metrics-<Component_name>` に置きます。

### 2-4. 試験中・試験後の操作 (ECS Exec — 非本番・`readonlyRootFilesystem: false` の試験時のみ)

> **注意 (AWS ECS Exec の制約)**: AWS ECS Exec は `readonlyRootFilesystem: true` をサポートしません。本番パリティを保つ標準運用では `readonlyRootFilesystem: true` のまま起動時の自動収集とタスク停止時の JFR ダンプを EFS へ書き出し、EFS から回収して Windows 側で `New-PerfMetricsReport.ps1` (`-ConvertJfr`) を実行してください。以下のコマンドをコンテナ内で直接実行する場合は、承認された試験用タスク定義でのみ対象コンテナの `readonlyRootFilesystem` を `false` にしてください。

```sh
aws ecs execute-command --cluster <クラスター> --task <タスク ID> --container intra-web-front --interactive \
  --command "/usr/local/bin/perf-metrics.sh status"
```

| コマンド | 内容 |
|---|---|
| `perf-metrics.sh status` | 収集プロセスと各 CSV の最終更新、JFR の状態 |
| `perf-metrics.sh cpu-check` | ④ の判定をその場で表示 |
| `perf-metrics.sh threaddump` | スレッドダンプを 1 回取得 (`perf/threaddump/`) |
| `perf-metrics.sh jfr-dump` | 記録中の JFR をファイルに書き出す (`perf/jfr/dump/`) |
| `perf-metrics.sh jfr-csv` | JFR を CSV (`jfr_*.csv`) に変換 (低い優先度で実行。試験の後に実行を推奨) |
| `perf-metrics.sh stop` | 収集を止める (JFR は JBoss 側で記録を続ける) |
| `perf-metrics.sh pack` | jfr-csv の後、perf/ を tar 1 ファイルにまとめる (.jfr は `PERF_PACK_JFR=true` のときだけ含める。作業ディレクトリ `.work` は含めない) |

JBoss を止めると、JFR の記録は `perf/jfr/perf_<pid>_<日時>.jfr` に書き出されます。

### 2-5. Excel レポート (Windows 11 の PowerShell)

perf/ ディレクトリ (または pack の tar、perf/ を zip にまとめたもの) を、EFS をマウントできる環境から Windows にコピーして実行します。

**既定の対話モード (引数なしで実行 / `New-PerfMetricsReport.bat` をダブルクリック)**:

`report\New-PerfMetricsReport.bat` / `report\New-PerfMetricsReport.ps1` と同階層の `report\input` に zip を配置して引数なしで実行すると、
レポートとして出力可能な zip のみを自動認識し、フォルダ・コンテナ・サービス (件数)・計測期間入りの選択ダイアログを表示します (複数選択可)。
選択した zip に対し、続けて出力条件ダイアログで `-LatestPerService` (サービスごとのタスク数が 6 のため既定 6 件)・`-Service` (複数選択可)・
`-MaxRows` (既定 200000 から増やすか)・項目説明書 (`-NoItemGuide`、既定は作成しない)・
サマリーの「追加を推奨するメトリクス」欄 (`-NoRecommendedMetrics`、既定は出力しない)・時刻範囲 (`-From` / `-To`)・
グラフ横軸の時間単位 (`-ChartTimeUnit`、既定は自動、1時間 / 3時間 / 6時間 / 12時間単位に切替可)・
XA 接続プールの `no-tx-separate-pool` (`-NoTxSeparatePool`)・**構成の前提** (評価項目・概要の記載に使う ECS・JVM・ALB・DB の構成。下の「構成の前提 (3.10.0)」。既定値を初期表示し、変更した値でレポートを作成)・
**メモリリーク調査の追記** (`-MemoryLeakGuide`、既定は追記しない。下の「メモリリーク調査 (3.11.0)」)・
**メモリリーク調査の実行** (`-MemoryLeakAnalysis`、既定は実行しない。下の「メモリリーク分析 (3.12.0)」) を指定でき、
既定で同階層の `report\output` にレポートを出力します。レポート出力処理中はコンソールに進捗率 (`[進捗 0%～100%]` およびプログレスバー) を表示します。

```powershell
# 対話モード (既定: 同階層の input\ から出力可能な zip を自動認識し、ダイアログで条件指定して output\ へ出力)
.\report\New-PerfMetricsReport.ps1

# perf/ ディレクトリ 1 つ (-OutputPath 省略時は同階層の output\ へ出力)
powershell -NoProfile -ExecutionPolicy Bypass -File .\report\New-PerfMetricsReport.ps1 D:\perf-results\perf -OutputPath D:\reports

# mid/ や logs/ ごとコピーした場合 (下にある perf/ をすべて探して 1 つずつ作成。mid/current 経由の重複は除く)
.\report\New-PerfMetricsReport.ps1 D:\efs-copy\logs -OutputPath D:\reports

# pack の tar、JMeter の実行時間帯に絞る、作成後に開く
.\report\New-PerfMetricsReport.ps1 .\perf_20261024141140-6jlezcax_20261024_231417.tar -From "2026-10-24 23:12" -To "2026-10-24 23:14" -Open

# perf/ の zip をまとめた zip (下記の形)。ECS サービスごとに、最終日時 (cpu_sched.csv 最終行) の新しいものから 6 件だけ作成する
.\report\New-PerfMetricsReport.ps1 C:\tools\JMeter_Container_Metrics_Report_Tool\input\20261106\front_perf_all.zip `
    -OutputPath C:\tools\JMeter_Container_Metrics_Report_Tool\output\20261106 -LatestPerService 6

# 作業日のフォルダーを指定すると、front_perf_all.zip と back_perf_all.zip の両方 (フロント・バックそれぞれ、サービスごとに 6 件)
.\report\New-PerfMetricsReport.ps1 C:\tools\JMeter_Container_Metrics_Report_Tool\input\20261106 `
    -OutputPath C:\tools\JMeter_Container_Metrics_Report_Tool\output\20261106 -LatestPerService 6

# ECS サービスを指定して、そのサービスのタスクだけを作成する (カンマ区切り。比較サマリーも指定したサービスだけ)
.\report\New-PerfMetricsReport.ps1 C:\tools\JMeter_Container_Metrics_Report_Tool\input\20261106 `
    -OutputPath C:\tools\JMeter_Container_Metrics_Report_Tool\output\20261106 -Service intra-api,sf-api -LatestPerService 6

# サマリーに「追加を推奨するメトリクス」の欄を出力しない
.\report\New-PerfMetricsReport.ps1 .\perf -NoRecommendedMetrics
```

**起動用の `report\New-PerfMetricsReport.bat`** を使うと、実行ポリシーで .ps1 の実行が制限されていても、
コマンドプロンプト (または PowerShell) から同じパラメーターで実行できます (その実行のプロセスだけ `-ExecutionPolicy Bypass` で起動します)。
終了コードは .ps1 と同じです (0 = 完了、1 = エラー)。`-Help` (`-h`・`/?`) でヘルプ (.ps1 のコメントのヘルプ) を表示します。

```bat
report\New-PerfMetricsReport.bat D:\perf-results\perf -OutputPath D:\reports
report\New-PerfMetricsReport.bat C:\tools\JMeter_Container_Metrics_Report_Tool\input\20261106 -OutputPath C:\tools\JMeter_Container_Metrics_Report_Tool\output\20261106 -Service intra-api,sf-api -LatestPerService 6
report\New-PerfMetricsReport.bat -Help
```

**zip にまとめた入力** は、次の形を想定しています (zip の中の zip は一時フォルダーに展開して読み、終わったら消します。入力は変更しません)。

```
input\20261106\                                         作業日
  front_perf_all.zip                                    フロントコンテナ
    front_logs_sf-api_mid_<ECS タスク ID>_perf.zip      タスク 1 つ分 (sf-api・intra-web・inter-api・intra-api の各サービス × タスク)
      front/logs/sf-api/mid/<ECS タスク ID>/perf/
        perf_meta.csv  cpu_sched.csv  jvm_jstat_gc.csv  cli_jvm.csv  cli_datasource.csv  collector.log
    front_logs_intra-web_mid_<ECS タスク ID>_perf.zip
    ...
  back_perf_all.zip                                     バックコンテナ (中は back_logs_<サービス>_mid_<ECS タスク ID>_perf.zip)
```

ディレクトリを指定したときは、下にある `.zip` / `.tar` も展開して perf/ を探します。ただし perf/ と同じ場所にある
pack の `.tar` (`mid/<LOG_ID>/perf_<LOG_ID>_<日時>.tar`) は、その perf/ と同じ内容のため展開しません。
同じタスクの perf/ が何度見つかっても (zip とディスクの両方にあるなど)、ブックは 1 つだけ作ります。
上の 6 ファイルだけの perf/ からは、サマリー・グラフ (26)・①DB接続プール・①JVM（CLI）・②ヒープ・GC（jstat）・③CPUスケジューリング・
収集ログ・収集情報・凡例の 9 シートを作ります (ほかの CSV があれば、そのシートも作ります)。cpu_env.csv が無いときの ④ の判定は、
collector.log の RESULT 行から読みます。perf_meta.csv に期待されるデータが無いときは、収集情報シートを非表示にします (3.4.0)。

**CSV の時刻** は数値の `epoch` 列（UNIX 秒）を優先します。`epoch` 列がない、または値が空・不正な行は `timestamp` 列から補完します。`2026-11-05T11:38:08+0900`、`2026-11-05T11:38:08+09:00`、`2026-11-05T02:38:08Z` は同じ時刻として処理され、小数秒にも対応します。`jfr_gc.csv` は `epoch_ms`（UNIX ミリ秒）だけでも期間を絞り込み、イベントの日時を表示できます。元の CSV ファイルは変更しません。

**CSV の列とレポートの対応 (3.9.0)**　各ファイルのヘッダから列名を読み取り、前後の空白と大文字・小文字の違いを吸収します。列を並べ替えても、同じ項目が時系列表・グラフ・サマリーに使われます。必要な列がそろった指標を計算し、表示定義のない列 (新しい収集スクリプトや手で追加した列) はヘッダ名を見出しにして「CSV 原文」として原文を載せます。標準の収集スクリプトが書く列のうち、レポートで計算の材料にだけ使う列や表示しない列は原文として追加しません。たとえば `request-count` だけを取得した場合もリクエストの増分を計算でき、エラー率は `error-count` もある場合に出力します。追加列の先頭ゼロや改行は文字列として保持し、項目説明書にも掲載します。

新しく収集する `perf_meta.csv` には `category,key,value` のヘッダが付きます。以前の収集スクリプトがこの順序で書いたヘッダなしのファイルも読み込めます。見出しが空の列は「(見出しなし N 列目)」、重複した見出しは 2 つ目以降を「名前 (N 列目)」として読み続け (同じ名前の列は最初の列を計算に使います)、ファイル名と列番号を警告に出します。見出しなしの列で値も空のもの (行末の余分なカンマなど) は載せません。引用符 (") が閉じていない行があると、その行からファイルの終わりまでを読み飛ばし、行番号を警告に出します。時系列 CSV で実際のヘッダと値の個数が異なる行は、警告に件数を出して読み飛ばします。

オフセットなしの旧形式 `yyyy-MM-dd HH:mm:ss` / `yyyy-MM-ddTHH:mm:ss` は `perf_meta.csv` の `perf.utc_offset`（未設定なら UTC）で解釈します。日時を解釈できない行は件数付きの警告を出して除外します。表示時刻は従来どおり PC のタイムゾーン、`-UseRecordedTime` 指定時は `perf.utc_offset` に従います。

出力先には、作成したレポートに応じて次のフォルダーができます。

| レポート | 出力フォルダー |
|---|---|
| 比較サマリー（新規・再出力） | `01_全体サマリーレポート` |
| intra-api | `02_イントラAPIコンテナ-フロント` / `02_イントラAPIコンテナ-バック` |
| sf-api | `03_salesforceAPIコンテナ-フロント` / `03_salesforceAPIコンテナ-バック` |
| inter-api | `04_インターネットAPIコンテナ-フロント` / `04_インターネットAPIコンテナ-バック` |
| intra-web | `05_イントラWEBコンテナ-フロント` / `05_イントラWEBコンテナ-バック` |

項目説明書と、上記の分類に当てはまらないタスクのブックは出力先の直下に作成します。
単一タスクで `-OutputPath` に `.xlsx` ファイルを指定した場合は、そのパスに保存します。

**ファイル名** は `perf_report_<コンテナ>_<サービス>_<1行目の日時>-<最終行の日時>_<LOG_ID>.xlsx` です。

- コンテナとサービス: ログの出力先 `/mnt/logs/<コンポーネント>/logs/<サービス>/mid/...` (perf_meta.csv の出力先、無ければ perf/ のパス) から決めます。

  | 出力先の値 | ファイル名に入る名前 |
  |---|---|
  | `front` / `back` (`intra-web-front`・`interapi-back` のように末尾が front / back のものも) | `フロントコンテナ` / `バックコンテナ` |
  | `intra-web` / `intra-api` / `inter-api` / `sf-api` (`interapi`・`sfapi`・`sf_api` などの表記ゆれも) | `intra-webサービス` / `intra-apiサービス` / `inter-apiサービス` / `sf-apiサービス` |

- 日時 (`1行目の日時-最終行の日時`): perf/ の **cpu_sched.csv の最初と最後の有効な timestamp** をそれぞれ `yyyyMMdd_HHmmss` にして `-` でつないだもの
  (コンテナで記録した時刻のまま。`2026-11-06 10:15:30` ～ `2026-11-06 11:30:45` → `20261106_101530-20261106_113045`)。cpu_sched.csv が無いときは perf_meta.csv の収集開始時刻のみを使います。
- LOG_ID: タスク専用ディレクトリの名前 (`LOG_ID_SOURCE=taskid` なら ECS タスク ID)。同じ秒に起動したタスクも別のファイルになります。

例: `perf_report_フロントコンテナ_sf-apiサービス_20261106_101530-20261106_113045_f2304907bc3421c9f3caf8fa55ac926.xlsx`

| パラメーター | 内容 |
|---|---|
| `-InputPath` | 省略時は対話モード (同階層の `input\` 配下の出力可能な `.zip` を自動認識してダイアログ表示)。指定時は perf/ ディレクトリ、その親 (mid/・logs/ など)、`.tar` / `.tar.gz` / `.zip`、perf/ の zip をまとめた zip、それらを置いたディレクトリ |
| `-OutputPath` | 出力先ディレクトリ (無ければ作成。省略時は同階層の `output\`)。`.xlsx` で終わるパスならそのファイル名 (perf/ が 1 つのとき) |
| `-LatestPerService` | ECS サービスごと (フロントコンテナ / バックコンテナは別に数える) に、最終日時 (cpu_sched.csv の最後の有効な timestamp。無ければ perf_meta.csv の開始時刻) の新しいものからこの件数だけ作成する (例: `6`・`12`)。CLI 直接実行時の `0` または省略ですべて (対話モードの出力条件画面ではサービスごとのタスク数が 6 のため既定 `6` 件)。比較サマリーも、作成したこの件数のタスクが対象 |
| `-Service` | ブックを作成する ECS サービス (`intra-web` / `intra-api` / `inter-api` / `sf-api`)。カンマ区切りで複数指定できる (例: `-Service intra-api,sf-api`)。指定したサービスの perf/ だけを対象にし、比較サマリー・項目説明書もそのタスクだけ。省略ですべてのサービス。`-LatestPerService` と合わせて指定できる (3.6.0) |
| `-NoRecommendedMetrics` | サマリーの「追加を推奨するメトリクス」の欄を出力しない (この欄を案内する文も、所見・詳細分析・凡例・項目説明書に載せない。CLI 直接実行時の省略時は出力する。対話モードの出力条件画面では既定は出力しない。3.6.0) |
| `-From` / `-To` | この時刻の範囲のデータだけを使う |
| `-UseRecordedTime` | 時刻を PC のタイムゾーンに換算せず、コンテナで記録した時刻のまま表示する |
| `-ConvertJfr` / `-JavaPath` | jfr_*.csv が無いとき、perf/jfr/ の .jfr を PC の JDK 17 以降で変換する (入力に含まれる変換プログラムが perf-metrics.sh 3.0.0 ～ 3.3.2 のものと一致するときだけ実行) |
| `-MaxRows` | 1 シートの最大行数 (既定 200000) |
| `-Title` / `-Open` | タイトル / 作成後に Excel で開く |
| `-ChartTimeUnit` | グラフ横軸 (時間軸) の目盛り間隔 (`auto` = 既定・自動 / `1h` = 1時間単位 / `3h` = 3時間単位 / `6h` = 6時間単位 / `12h` = 12時間単位。データは元の計測間隔のまま描画。`1h` 指定時は見やすいようグラフの横幅を広げた 1 列レイアウトに調整) |
| `-NoTxSeparatePool` | XA 接続プールの計算条件。`auto` (既定) は各行の `no_tx_separate_pool` を使用し、未記録は `false` 扱い。`true` / `false` は XA のレポート計算にその値を指定する。通常のデータソースには影響しない |
| `-NoItemGuide` | 項目説明書 (`perf_item_guide_*.xlsx`、2-6) を作らない (CLI 直接実行時の省略時は作成する。対話モードの出力条件画面では既定は作成しない) |
| `-NoPremise` | 構成の前提 (下の「構成の前提 (3.10.0)」) を使わず、メトリクスだけで評価する (CLI 直接実行時・対話モードとも省略時は既定の前提を使う。対話モードでは出力条件画面の「9. 構成の前提」で値を変更でき、このスイッチを付けると「この構成を前提にする」のチェックが外れた状態で表示する)。`-SummaryFrom` と一緒に付けると、比較サマリーの「構成の前提に基づく横断確認」を出さない |
| `-MemoryLeakGuide` | メモリリークを起こしているプログラムを特定するための追記を出力する (下の「メモリリーク調査 (3.11.0)」。サマリーに「メモリリークの兆候」「原因のプログラムを特定するために必要なメトリクス」を追記し、「メモリリーク調査」シートを足す)。CLI 直接実行時・対話モードとも省略時は出力しない (対話モードでは出力条件画面の「10. メモリリーク調査の追記」で選ぶ) |
| `-MemoryLeakAnalysis` | `perf/` 配下の実ファイル (`jcmd GC.class_histogram` の `.txt` / `jcmd GC.heap_dump` の `.hprof`・`.hprof.gz`) を自動解析し、メモリリークの疑いがあるプログラム・クラスファイルを特定する「メモリリーク分析」シートを出力する (下の「メモリリーク分析 (3.12.0)」)。対象ファイルが存在するコンテナにだけシートを追加し、存在しないコンテナでは省略する。CLI 直接実行時・対話モードとも省略時は実行しない (対話モードでは出力条件画面の「11. メモリリーク調査の実行」で選ぶ) |
| `-SummaryFrom` | 出力済みのタスクのレポートがあるディレクトリ。配下のレポートから比較サマリーだけを後から再出力する (タスクのブックは作り直さない。`-InputPath` とは同時に指定できない)。含めるレポートは画面で選ぶ (既定は対象をすべて選択)。比較サマリー・項目説明書・比較用の情報を含まないファイルは選択に出ない。比較サマリーはこのディレクトリに作成する (同名があるときは `_2`、`_3` …) |
| `-SummaryAll` | `-SummaryFrom` のとき、画面を出さず、含められるレポートをすべて対象にする |
| `-SummaryFiles` | `-SummaryFrom` のとき、含めるレポートのファイル名またはディレクトリからの相対パス (カンマ区切り。画面は出さない) |

**シート (最大 31)**: サマリー (概要（要旨）・雑感・所見・④ の判定・構成の前提とメトリクスの照合 (3.10.0)・詳細分析・追加を推奨するメトリクス・メモリリークの兆候と原因のプログラムを特定するために必要なメトリクス (3.11.0、`-MemoryLeakGuide` のとき)・メモリリーク分析結果 (3.12.0、`-MemoryLeakAnalysis` かつ対象ファイルがあるとき)・主要指標・データソース別・リスナー別) / グラフ (取得できた指標の時系列、時間軸は共通、各グラフの下に概況) / メモリリーク調査 (3.11.0、`-MemoryLeakGuide` のとき) / メモリリーク分析 (3.12.0、`-MemoryLeakAnalysis` かつ対象ファイルがあるとき) /
①DB接続プール・HTTP・セッション・スレッドプール・IOワーカー・トランザクション・JVM（CLI） /
②ヒープ・GC（jstat）・ヒープ（jcmd）・コードキャッシュ・NMT・スレッド状態・GC（JFR）・JVM統計（JFR）・JFR上位・JFR記録 /
③top概要・topプロセス・topスレッド・ps・JBossスレッド・FD・TCP・CPUスケジューリング / ④CPU判定 / 収集ログ・収集情報・凡例。
フォントは Meiryo UI、黒・グレーのモノトーンで、グラフは線の種類で系列を区別します。Excel のインストールは不要です (Office Open XML を直接生成)。

個別レポートでは、サマリーの先頭に **「概要（要旨）・雑感」** が出ます。「要旨」は CPU・ヒープ・DB 接続プールなどの実測値と所見、「雑感」はその値から優先して確認したい点です。その下に所見の件数、試験時間、負荷の推移、判断に使えたデータと不足しているデータを載せます。

- HTTP のピークは、同じ時刻に観測した全リスナーのリクエスト毎秒を合計して求めます。Undertow の平均処理時間は、処理時間とリクエスト件数の両カウンターを取得できた同じ観測区間の増分から算出します。記録設定が切り替わった後は、新しい基準値を取得してから集計を再開します。カウンターの増分が得られない場合は件数を「集計できません」と表示します。 HTTP 明細が `-MaxRows` で打ち切られた場合、リクエスト当たりの CPU 時間は算出しません。
- 「定常の時間帯」は、負荷中の中央値に近い観測値が 3 回以上続いた最も長い区間です。HTTP の毎秒値を優先し、無ければ JBoss の CPU 使用量を使います。収集間隔の 2.5 倍以上かつ 5 秒以上の空白と、その直後の区間平均は定常判定から除きます。行数制限でデータを打ち切った場合は「データの確からしさ」に対象シートを表示します。

**比較サマリー (別のブック、3.5.0)**: タスクのブックを 2 つ以上作成したときは、それらを比べる
`perf_summary_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx` も作ります (フロントとバックの両方を処理したときは `perf_summary_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx`)。全サービス・全タスクについて、タスクごとに期間全体の値を 1 つずつ求め
(JBoss の CPU 使用量の平均・95% 値、CPU 使用率 ÷ 取り分、1 リクエストあたりの CPU、ヒープ使用量、Old ÷ 最大ヒープ、ライブデータ量、GC 時間率、
Young GC の平均停止、DB 接続プールの使用中・使用率・待ち、HTTP の処理スレッド、リクエスト毎秒、所見の件数など定義上 49 指標、各ブックでは値が取得できた指標を表示)、次のように比べます。
フロントコンテナとバックコンテナは役割が違うため別々に比べます。

| シート | 内容 |
|---|---|
| サマリー | **概要（要旨）・雑感**（先頭。対象全体の所見、主なボトルネック候補、CPU の取り分超過・GC 時間率 5% 以上・DB 接続待ち・HTTP 500 エラー (`error-count`) の該当数、平均処理時間の差、サービス横断評価で要対応・注意になった観点）・対象 (サービスごとのタスク数・期間・所見のあるタスク・評価の内訳)・**ECS サービス横断評価** (ECS サービス単位で含まれる全タスク・コンテナの JVM ヒープ・DB 接続プール・CPU を横断確認した評価・問題点・改善提案)・**サービス間の主な差** (中央値で 1.25 倍以上の指標を差の大きい順)・**構成の前提に基づく横断確認** (3.10.0。ALB のラウンドロビン・AZ タスクバランシングに照らしたリクエスト・AZ の偏り、全サービス・全タスクの DB 接続プールの合計 = RDS Proxy へのクライアント接続、Aurora で確認する項目、前提と違うタスク)・**タスク間のばらつき** (サービスの中央値から 50% 以上離れたタスク)・要対応・注意の所見があるタスク |
| グラフ | サービス間 (タスクの平均・中央値の棒) とタスク間 (同じコンテナの全タスク、サービスごとに濃淡) の棒グラフと概況 |
| サービス間比較（フロント / バック） | 冒頭にそのコンテナの **概要（要旨）・雑感**。ECS サービス (intra-web / intra-api / inter-api / sf-api) ごとの **タスクの平均・中央値** と **相対値** (= 値 ÷ 基準。基準 = そのコンテナの全サービスの値の平均で、各サービスを同じ重みで扱う)・最大 ÷ 最小。相対値 1.5 倍以上・0.67 倍以下を濃く、1.2 倍以上・0.83 倍以下を薄く表示 |
| タスク比較（コンテナ・サービス） | 冒頭にそのコンテナ・サービスの **概要（要旨）・雑感**。サービス内のタスクごとの値 (開始の古い順) と平均・中央値・最小・最大・ばらつき (CV)。中央値から 50% 以上離れた値を濃く、20% 以上を薄く表示 |
| タスク一覧 | 全タスクの値・所見の件数・評価 (オートフィルター付き) と、タスクごとのブックへのリンク |
| 所見一覧・凡例 | 全タスクの ■ 要対応・▲ 注意 の所見 / 見方・指標の一覧 (求め方・向き・下限)・元のブック |

概要の件数は個別レポート単位です。同一 ECS タスクでもフロントとバックはそれぞれ 1 件と数えます。「要対応あり」と「注意のみ」は重複しません。指標別の分母はその指標を取得できたレポートの件数で、値の無いレポートは除きます。推定結果を含まない旧レポートも比較できます。

中央値は 1 つのタスクだけ極端な値でも動きにくいため、サービスの「ふだんの値」の比較に向きます (平均と中央値の差が大きいサービスはタスクによるばらつきがあります)。
ごく小さい値どうしの倍率で目立たないよう、指標ごとに下限 (例: CPU 0.05 コア) を決め、それより小さい値どうしの差は濃淡・主な差・ばらつきの対象にしません。

**XA 接続プールと区間の待ち件数**

- `no-tx-separate-pool=true` の XA では、トランザクションに参加する接続と参加しない接続を別々に保管します。`max-pool-size=20` なら、各サブプールの保管上限は 20 本、合計上限は 40 本です。[JBoss EAP 8.1 設定ガイド](https://docs.redhat.com/en/documentation/red_hat_jboss_enterprise_application_platform/8.1/html-single/configuration_guide/index)
- `①DB接続プール` に「サブプール考慮」の列が表示されます。設定上の最大プール（合計）は `max-pool-size × プール数`、取得可能枠（推定）は `合計上限 − InUseCount`（下限 0）、使用率は `InUseCount ÷ 合計上限` です。サマリー・グラフ・比較サマリーではこの合計上限を使用します。設定変更コマンドの `max-pool-size` はサブプールごとの値です。現在の CSV からはサブプール別の使用数や貸し出せる数を確認できません。合計に余裕があっても待ちが発生することがあります。
- **「待ち発生（件）」は区間の発生件数です。** たとえば 10 秒間隔で 5 と出たら、その 10 秒間に接続取得を待ったリクエストが 5 件あったことを示します。`InUseCount`、`ActiveCount`、`IdleCount`、`AvailableCount` は各計測時点の接続数です。期間の最初の有効な計測は比較元がないので、区間の待ち件数は空欄です。
- 出力済みの旧レポートから比較サマリーを再出力する場合は、保存済みの値を使います。サブプールを考慮した値を反映するには、元の CSV から個別レポートを作り直してください。

**構成の前提 (3.10.0、2026-12-13)**: 評価項目と概要の記載に使う、本番の構成を「構成の前提」としてレポートに組み込みました。
**メトリクス (perf_meta.csv・cpu_env.csv・jboss-cli・jvm_info.txt など) で取得できた値を優先し、取得できない値だけ前提の値を評価に使います。**
既定の前提は次のとおりです。対話モードでは出力条件画面の「9. 構成の前提」に初期値として表示し、値を変更するとその値でレポートを作ります
(数値の欄を空欄にすると、その値の前提は使いません。「既定値に戻す」で初期値に戻ります)。CLI 直接実行時も既定の前提を使い、`-NoPremise` で使わずに作成できます。

| 項目 | 既定の前提 |
|---|---|
| 負荷分散 | ECS の AZ タスクバランシング (タスク配置戦略) と併用している ALB のターゲットグループは **ラウンドロビン** (画面で 最小未処理リクエスト・加重ランダム も選べる) |
| イントラAPI (`intra-api`) / Salesforce API (`sf-api`) | ECS タスク 8,192 ユニット (8 vCPU)・20,480 MiB (20 GiB)。フロント・バックとも 3.711 vCPU (3,800 ユニット)・8 GiB・ヒープ `-Xms5460m -Xmx5460m` |
| インターネットAPI (`inter-api`) / イントラWEB (`intra-web`) | ECS タスク 4,096 ユニット (4 vCPU)・16,384 MiB (16 GiB)。フロント・バックとも 0.996 vCPU (1,020 ユニット)・6 GiB・ヒープ `-Xms4096m -Xmx4096m` |
| ヒープの指定 | コンテナ内の OpenJDK 21 (Red Hat build) で `-Xms`・`-Xmx` として指定し、`-XX:MaxRAMPercentage` は使わない |
| RDS Proxy | アプリ DB・インフラ DB とも同じ Proxy エンドポイントを使う |
| DB | Aurora Serverless v2 (MySQL 8.4.7 互換)・グローバルデータベース。プライマリ (ap-northeast-1): リーダー (AZ1)・ライター (AZ3)・リーダー (AZ4)、セカンダリ (ap-northeast-3): リーダー |

- **前提を使う所 (タスクのブック)**: 詳細分析: CPU の取り分・タスクのサイズ (ほかのコンテナ = 同じタスクのもう一方のコンテナ)、詳細分析: ヒープメモリの最大ヒープ・初期ヒープ・`-Xmx` の指定の有無・コンテナとタスクの memory、③CPUスケジューリングの取り分の列とグラフの基準線、②ヒープ・GC（jstat）の「Old ÷ 最大ヒープ」、詳細分析: DB 接続プールの接続先 (RDS Proxy → Aurora のライター)・アイドル接続 (RDS Proxy の IdleClientTimeout は既定 30 分)・プールを増やす前の確認 (Proxy が DB に張る接続 = MaxConnectionsPercent × Aurora の max_connections)・追加を推奨するメトリクス (Proxy・Aurora の CloudWatch メトリクス)。
- **前提とメトリクスの照合**: サマリーに「構成の前提とメトリクスの照合（評価に使った値）」を追加し、項目ごとに前提・メトリクス (取得した値と出典)・評価に使った値 (メトリクス / 構成の前提 / メトリクス（前提と異なる）) を載せます。「概要（要旨）・雑感」にも「構成の前提」の行を追加し、前提を使った値と前提と違う値を書きます。タスク・コンテナの cpu と memory・取り分のどれかがメトリクスと違うときは、そのタスクの ECS の構成は前提どおりではないとして、ECS の前提 (タスク・コンテナ・ほかのコンテナ) を 1 つも使いません (ヒープの前提は別に照合します)。最大ヒープは差が 5% (16 MB) 以内なら前提どおりとし、実測のヒープ (使用量・確保量) が前提の `-Xmx` を 3% 超えて上回るときは前提を使いません。初期ヒープは、確保量 (committed) の最小が前提の `-Xms` の 95% 未満なら前提どおりではありません (JVM は `-Xms` より小さく確保しないため)。
- **比較サマリー**: サマリーに「構成の前提に基づく横断確認（ALB・RDS Proxy・Aurora）」を追加しました。ラウンドロビン・AZ タスクバランシングに照らしたタスク間のリクエスト 毎秒の偏り (CV 20% 以上・中央値から 20% 以上) と AZ ごとのタスク数、リクエストが均等なのに処理の重さ・応答時間が 1.5 倍以上のタスク (最小未処理リクエストの検討)、全サービス・全タスクの DB 接続プールの上限の合計 (RDS Proxy へのクライアント接続)、Aurora で確認する項目 (ACU・CPU・待機イベント・グローバルデータベースのレプリケーションの遅れ)、前提と違うタスクをまとめます。比較サマリーの再出力 (`-SummaryFrom`) では、タスクのブックを作ったときの前提 (ブックの比較用の情報に保存) を使います (前提の無い以前のブックは既定の前提)。

**レポート 3.11.1 の修正**

- **HTTP とトランザクション**　期間全体の毎秒のコミット数は、コミット件数の増分を観測秒数で割ります。全リスナーの平均リクエスト数は観測の始点と終点がそろう場合に、ピークは全リスナーで開始・終了時刻が一致する区間から求めます。`-MaxRows` で HTTP の明細が途中で切れたときは、集計できた範囲の件数を示し、全体の平均・ピークや 1 件あたりの CPU 時間は出しません。
- **平均応答時間の推定**　ピークの 10% 以上の負荷があり、処理中のリクエスト数も取得できた区間が 3 つ以上あるときに推定します。各区間の終了時点の処理中の件数に区間の秒数を掛け、合計を対象区間のリクエスト総数で割ります。取得間隔にばらつきがあっても、各区間の長さが推定値に反映されます。通信時間などを含む JMeter の実測値とは区別してください。
- **CPU とヒープ**　GC・JIT の CPU 使用割合は、用途別の使用量と合計が同時に得られた時点だけで計算します。`top` に対象プロセスや使用率が記録されていない時点は平均から除き、実測の 0 は残します。負荷中の観測点がない場合は CPU の推奨値を、GC の観測が不十分な場合はヒープの推奨値を出しません。
- **DB 接続とスレッド**　接続のクローズ漏れを疑う条件は、最後に計測した時刻が一致する処理中のリクエスト数と使用中の接続数で確認します。接続待ちの件数が不明なときは、比較サマリーでも不明と示し、利用率の低さだけで縮小を勧めません。IO ワーカーとスレッドプールは、計測時点ごとの使用数と上限を比較して上限到達を判定します。
- **比較サマリー**　CPU やメモリの上限がタスクごとに異なる場合も、上限に対する割合が最も高かったタスクの使用量・上限・割合を一緒に示します。CPU の推奨値の合計が上限を超えるかどうかもタスクごとに判定します。GC のデータが不足していても、JVM 全体のメモリ見積もりとコンテナの上限は比較します。

**メモリリーク調査 (3.11.0、2026-12-13)**: メモリリークを起こしているプログラムを特定するための追記を、出力条件画面の「10. メモリリーク調査の追記」
(CLI では `-MemoryLeakGuide`) で選んだときだけ出力します (既定は追記しない)。

- **サマリー**: 「メモリリークの兆候（このブックのデータ）」で、使われ続けるメモリ (ヒープの GC の後に残る量・RSS・メタスペース・ロード済みのクラス数・スレッド数・ダイレクトバッファ・ファイル記述子) が期間の前半から後半に増えているかを観点ごとに判断します (期間の最初の 10% を除いた残りを 3 等分した最初と最後の部分の最小値を比べる。ヒープの基準は詳細分析の「メモリリークの確認」と同じ)。続く「原因のプログラムを特定するために必要なメトリクス」に、何が (どのクラスが) 増え、どのコードが作り、どこから参照されて離されないのかを特定するために追加で集めるデータ (クラス別ヒストグラムの時系列・JFR の OldObjectSample (GC ルートへの経路付き)・ヒープダンプ・NMT の差分・クラスローダーの内訳・スレッドダンプ・ファイル記述子の一覧) を、兆候から決めた優先度の順に載せます。リークの疑いか要確認のときは「次の一手」にも原因の特定を挙げます。
- **「メモリリーク調査」シート** (グラフの次): このタスクの値 (クラスター・タスク ID・コンテナ名・出力先・jcmd のパス)、必要なコマンド (1-1 標準運用 = タスク定義で自動で集める設定、1-2 試験環境だけ = ECS Exec で手で取る jcmd のコマンド、1-3 解析 = PC で調べる PowerShell・jfr・Eclipse MAT のコマンド)、perf-metrics.sh で集める実装のサンプル 2 通り、2 つの方法の比較、結果の読み方、注意事項を載せます。コードは等幅のフォントで 1 行 = 1 セル (B 列) に置き、範囲を選んでコピーできます。
  - **方法 1: いまの perf-metrics.sh に組み込む** — 収集 `leak` を追加する断片 (10 か所)。`PERF_COLLECTORS` に `leak` を足すと、`PERF_LEAK_INTERVAL` 秒 (既定 600) ごとに `GC.class_histogram` を取って `jvm_class_histo.csv`・`leak/histo_<epoch>.txt` に書き、`PERF_LEAK_JFR_EVERY` 回ごとに JFR (記録 perf-metrics) を GC ルートへの経路付きで `leak/` に書き出し、`PERF_LEAK_HEAPDUMP_AT` の時刻にヒープダンプ (`-gz=1`) を取り、`PERF_NMT` が有効なら NMT の差分も保存します。サブコマンド `heapdump`・`jfr-leak-dump` も足し、`pack` はヒープダンプを既定で含めません。
  - **方法 2: perf-metrics.sh と切り離した別のシェル `perf-leak.sh`** — メモリリークの調査に必要なデータだけを集める単独のスクリプト (全文)。エントリポイントの最後の `exec` の前に 4 行を足し、タスク定義の `PERF_LEAK_ENABLED=true` のときだけ `perf-leak.sh start` で JVM の起動を待ってから定期取得を始めます (出力は JBoss のログと同じ EFS のタスク専用ディレクトリの `leak/`)。`status`・`stop`・`histo`・`heapdump`・`jfr-dump`・`nmt-diff`・`report` (最初と最後のヒストグラムの比較。JVM は不要) を持ちます。
- どちらも標準運用 (`readonlyRootFilesystem: true` のまま ECS Exec を使わない) で、起動時から自動で集めて EFS に書き出せます。サンプルは、Red Hat build of OpenJDK 21 (21.0.12) の UBI 9 の rootfs で、メモリリークするテスト用の JVM に対して動かし (ヒストグラム・GC ルートへの経路付きの JFR・ヒープダンプ・NMT の差分・JVM の終了で止まること・`pack` がヒープダンプを除くこと)、`dash -n`・ShellCheck で確かめました。シートの 1-2 のコマンドも、書いてあるとおりに 1 つのシェルで順に実行して確かめています。方法 1 の断片は perf-metrics.sh 3.3.1 の写しに当てて確かめました (このリポジトリの perf-metrics.sh は変更していません)。
- 注意: `GC.class_histogram` は毎回 Full GC (アプリの停止) を伴い、ヒープダンプは JVM が止まり、利用者の個人情報を含み得ます。性能を評価する試験とは分けるか、取得の時刻を JMeter の結果と突き合わせて除いてください。

**メモリリーク分析 (3.12.0、2026-12-14)**: ECS Exec 等で性能テストの実施前後に特定コンテナの `/mnt/logs/<front|back>/logs/<サービス>/mid/<タスクID>/perf/` 配下へ出力した実ファイル (`jcmd <PID> GC.class_histogram` の `.txt` および `jcmd <PID> GC.heap_dump` の `.hprof` / `.hprof.gz`) を読み込み、メモリリークしている疑いのあるプログラム・クラスファイルを自動特定します。出力条件画面の「11. メモリリーク調査の実行」または CLI の `-MemoryLeakAnalysis` で実行有無を制御できます (既定は実行しない)。

- **対象コンテナの自動選別**: すべてのコンテナに出力するのではなく、対象ファイル (`GC.class_histogram` / `GC.heap_dump`) が存在するコンテナのブックにだけ「メモリリーク分析」シート・サマリー要約を追加し、対象ファイルがないコンテナでは自動で省略します。`-MemoryLeakAnalysis` が無効のときは `.hprof` / `.hprof.gz` のアーカイブ展開自体もスキップします。また CSV が無くヒストグラム・ヒープダンプだけが置かれた `perf/` ディレクトリも、`-MemoryLeakAnalysis` 指定時は単独で分析できます。
- **`before` / `after` の柔軟な自動判定**: ファイル名中の `before` / `after` (`pre` / `post`・`テスト前` / `テスト後` も可) がどの位置にあっても (例: `before_heap_histogram_...txt`・`heap_histogram_..._after.txt`・`heap_before_...hprof`・`heap_..._after.hprof`) 自動認識してテスト前・テスト後をペアリングします。ファイル名に前後語が無い場合は HPROF ヘッダーの生成タイムスタンプ → ファイル名中の日時 (`yyyyMMdd_HHmmss` 等) → 更新日時の順に時系列判定します (前後ラベルと時刻が逆転している場合は警告を表示)。テスト前のみ / テスト後のみの単独ファイルでもスナップショット解析を行います。
- **「メモリリーク分析」シートの内容**:
  - **総合判定・分析サマリー / 検出・分析対象ファイル一覧**: 総合判定 (`■ リーク疑い（高）` / `▲ 要確認（増加傾向）` / `○ 顕著な増加なし` / `単一時点分析（前後比較なし）`) とヒープ全体の前後増減・使用ファイル・警告。
  - **メモリリーク疑い候補（プログラム・クラスファイル特定）**: ヒストグラム差分とヒープダンプ解析を統合スコア化し、業務アプリ / ミドルウェア / JDK を分類してソースクラス (`OuterClass`・`.java` 推定) や保持元 Static フィールド・GC ルート参照経路を提示します。
  - **プログラム（ソースクラス）・パッケージ別 増加集計 / クラス別ヒストグラム前後比較**: 無名クラス・インナークラス (`$1`・`$$Lambda` 等) をソースクラス単位へ集約し、パッケージ別・クラス別のインスタンス数とバイト数の前後差分を表示します (複数 ClassLoader にまたがる同名クラス行も正しく合算)。
  - **ヒープダンプ解析（HPROF 1.0.2 / `.hprof.gz` 対応）**: 強参照グラフから Cooper-Harvey-Kennedy 法の Dominator Tree を構築し、保持サイズ (Retained Size) 上位オブジェクト・Static フィールド保持元・GC ルートからの最短参照経路 (`Path to GC Roots`)・増加クラスの直接参照元 (`クラス.フィールド`)・肥大化コレクション (`HashMap` / `ConcurrentHashMap` / `ArrayList` 等のテスト前後要素数増減)・ClassLoader / 重複ロードクラスを抽出します (`WeakReference` / `SoftReference` の弱参照を除外しつつ `ThreadLocalMap$Entry.value` の強参照リークは維持)。250 万オブジェクト超の巨大ヒープダンプではメモリ上限付きのストリーミング解析モードへ自動切替します。
  - **サマリー・比較サマリー・項目説明書との連携**: 対象コンテナのサマリーに「メモリリーク分析結果（ヒストグラム・ヒープダンプ）」と所見・次の一手を追加し、複数タスクの比較サマリーにも「メモリリーク分析結果（対象コンテナ一覧）」を掲載します (`-SummaryFrom` の再出力でも保持)。項目説明書にも全セクション・全列の説明を収録します。

**レポート 3.9.6 の修正 (2026-12-12)**: `test/fixtures/perf_sample` から作ったブックの期間の値を、元の CSV から別のプログラムで計算し直して照合しました (CPU・GC・HTTP・CPU の処理あたり・平均応答時間の推定・DB 接続プール・トランザクション・IO ワーカーの値はすべて一致)。食い違った次の点を直しました (収集側の perf-metrics.sh は変更なし)。

- **オブジェクトの割り当て速度 (JFR)**: G1 の並行マーキング (G1Old) は、GC 前のヒープを開始時、GC 後のヒープを終了時に記録します。並行マーキングの間に Young GC があると、開始時刻の順に「GC 前 − 直前の GC の後」をつないだとき「直前の GC の後」が後の時刻の値になり、多く数える区間と少なく数える区間ができていました (サンプルでは並行マーキング 125 回のうち 100 回が Young GC と重なり、327 MB/秒 と約 15% 多く出ていました。正しくは 285 MB/秒)。終了より前に次の GC が始まった並行の GC は差分に使わず、除いた回数を詳細分析に書きます。終了してから次の GC が始まったものは使い、Cleanup で空いた領域の回収も数えます。1 リクエストあたりの量・比較サマリーの「オブジェクトの割り当て速度」も同じ値になります。②GC（JFR）の「回収」(GC 前 − GC 後) は並行の GC では負の値にもなることを、シートの説明と項目説明書に書きました。
- **JBoss の CPU 使用率 (対取り分)**: ③CPUスケジューリングの「使用率(%)」を、小数 3 桁に丸めた取り分の列ではなく、丸める前の取り分で割るようにしました (タスクの 1 vCPU を JVM のコンテナ 3 つで分けた 0.3333… vCPU のとき、0.25 コアが 75.08% → 75.00%)。
- **-LatestPerService の並べ替え**: cpu_sched.csv に timestamp 列が無く、perf_meta.csv に収集開始時刻があるタスクは、最終日時を cpu_sched.csv の最後の epoch の UTC のままで比べていました。ほかのタスクの最終日時はコンテナの時刻のため、UTC オフセットの分 (日本時間なら 9 時間) 古い扱いになり、新しいタスクが選ばれないことがありました。perf_meta.csv の utc_offset でコンテナの時刻にそろえて比べます。

**レポート 3.9.5・収集器 3.3.1 の修正**

- **試験時間**　期間の表示と「10 分未満」の判定には、開始と終了の `epoch` の差を使います。Excel の日付値の丸め誤差で、ちょうど 10 分の試験に警告が出る問題を修正しました。
- **HTTP と CPU**　全体の毎秒の平均は、増分を計算できるリスナーの最初から最後の有効な `request-count` までの秒数で総件数を割ります。エラー率にはリクエスト・エラーの両方が観測できた区間だけを使い、リクエスト数が欠測した場合も取得できたエラー件数はグラフに反映します。1 件あたりの CPU 時間は、HTTP の観測期間に重なる CPU 時間をリクエスト数で割ります。両端は重なった秒数で按分し、100 件未満・CPU の欠測・HTTP 明細の打ち切り時は表示しません。
- **DB 接続プール**　必要接続数の推定には、使用時間と待ち時間が両方取れた区間の増分を使います。計測の合間に接続を使い終えた場合も、使用時間や累計最大の増加から使用を判定します。最大プールの縮小案は設定済みの最小プールを下回らず、拡大案の計算には複数の IO ワーカーの上限を合計して使います。
- **GC**　`-MaxRows` で明細を打ち切っても Full GC の回数・原因と JFR の最長停止は指定期間全体で集計します。JFR と jstat の Full GC は重複して数えず、JFR の記録件数が少ないときは jstat の増分で補います。jstat の最終原因だけから、同じ区間の複数の Full GC をすべて `System.gc()` と判定することはありません。
- **収集器**　CPU の取り分・クォータの小数精度を上げ、別のスレッドが同じ ID を使ったときは開始時刻で区別します。旧 CSV に CPU ユニット数などの根拠がある場合、レポート側でも丸め前の取り分を復元します。
- **互換性**　異なる .NET の版で作った DLL の混用を防ぐため、集計用 C# は実行プロセス内でコンパイルします。過去のブックの比較を再生成する場合は保存済みの数値を使うため、今回の計算修正を反映するには元の CSV から個別レポートを再作成してください。

**レポート 3.9.4 の修正 (2026-12-11)**: jboss-cli の DB 接続プールと、jstat・jcmd・JFR のヒープ・GC の値と計算を見直し、次の点を直しました (収集側の perf-metrics.sh は変更なし)。

- **プールの統計が無効なデータソース**: 期間を通して statistics-enabled=false のデータソースは、値がすべて 0 のため「使われなかったデータソース (分析の対象外)」になり、統計が無効なときの評価 (判断できません)・改善案・「追加を推奨するメトリクス」の統計の有効化に届いていませんでした。詳細分析を「判断できません (統計が無効)」とし、使用中・待ちの 0 を実測として載せず (データソース別の表は「名前 (統計無効)」で空欄)、統計の有効化のコマンドを載せます。比較サマリーも、そのタスクを使用状況の統計・推奨値から除き「プールの統計が無効 (n/m タスク)」と書き、統計が無効なデータソースだけのタスクは比較の値 (待ち・使用率など) を持ちません。
- **jstat の Concurrent (CGC・CGCT)**: G1 の CGC は並行マーキングの回数ではなく、その中でアプリを止める Remark・Cleanup の停止の回数 (1 回の並行マーキングで 2 回) で、CGCT は並行して動く時間を含みません (サンプルでは CGC 250 回 = JFR の G1Old 125 回 × 2、CGCT 0.810 秒 = G1Old の停止の合計)。詳細分析が「並行マーキング (Concurrent) 250 回」、項目説明が「アプリと並行して動く時間を含む」と書いていたのを直し、JFR があれば並行マーキングの回数 (G1Old) も書きます。
- **Young GC の平均停止**: 主要指標の備考とグラフの概況が、区間ごとの平均の単純平均 (GC の少ない区間を重く数える) を「平均停止」としていました。詳細分析・比較サマリーと同じ、Young GC の時間と回数を両方取得できた区間の増分合計から算出します (区間ごとの平均の最大も併記)。
- **jstat の GC 時間率・セーフポイント停止率**: 経過秒を、収集側が行を受け取った時刻 (epoch、1 秒単位) の差ではなく、同じ行の JVM の稼働秒 (uptime_s。値と同じ瞬間、0.1 秒単位) の差にします (サンプルでも区間の稼働秒は 4.9〜5.1 秒。10 秒間隔では区間ごとに最大 ±10% ずれていました)。稼働秒が戻った (JVM の再起動) ときは再起動後の累計値と稼働秒を使います。稼働秒を取得できない区間は epoch の差を使います。期間の率は、正の経過秒が得られる区間の増分合計 ÷ 経過秒の合計です。
- **JFR だけのときのライブデータ量**: jstat から求めるときは、期間中に Old の回収 (並行マーキング・Full GC) が無ければ上限として扱っていましたが、JFR の GC 直後のヒープから求めるときは確かめておらず、Young GC だけの期間の値 (回収前の古いオブジェクトを含む) をライブデータ量としていました。世代別の GC (G1・Parallel・Serial) では JFR・jstat のどちらかで Old の回収を確かめ、無ければ上限として扱います (グラフ「GC 直後のヒープ」の概況にも書きます)。
- **期間の値のそろえ方**: グラフの概況の GC の回数とセーフポイントの停止率を、サマリーと同じ打ち切り (-MaxRows) 前の全行の値にしました (以前はシートに載せた行の合計 ÷ GC の行の経過秒)。
- **項目説明**: ②ヒープ（jcmd）の Young (リージョン数・量) は Survivor を含むこと (G1 の young = Eden + Survivor) を書きました。

**レポート 3.9.2・perf-metrics.sh 3.2.0 の修正 (2026-12-05)**: 外部のレビューの指摘のうち、確かめて妥当だったものを直しました。

- **区間の増分 (レポート)**: jboss-cli が応答しなかった回 (cli_ok=0。値が空の行) の次の行は、直前の行と比べて「区間」(開始したスレッド・アンロードしたクラスなど) が空欄になり、応答しなかった間と次の区間の増分が失われていました。増分・毎秒は、その列の値が取れた最後の行と比べ、毎秒の経過秒もその行からの秒数にします (応答しなかった回の行は今までどおり空欄)。
- **JBoss の起動直後の CPU (収集・レポート)**: 前回の CPU 時間が無い区間 (JBoss の起動直後・再起動の直後) に、cpu_sched.csv が合計を空欄にしながら GC・JIT・アプリを 0.000 と書き、os_jboss_threads.csv も用途別の CPU を 0.0 と書いていたため、平均・95% 値・グラフに 0 が入っていました。3.2.0 は合計と同じく空欄にします。レポートも、3.1.0 までの cpu_sched.csv で合計が空の行の GC・JIT・アプリを空欄として扱います。
- **スレッドの用途 (収集・レポート)**: jcmd のスレッドダンプ (②スレッド状態) は JIT コンパイラー (C1・C2) と JFR のスレッドを「JVM 内部」に入れ、/proc (③JBossスレッド) と中身が違っていました。用途の定義を perf-metrics.sh の 1 つの awk 関数 (`tgroup`) にまとめて両方で使い、②にも JIT・JFR の列を出します (GC のスレッドはスレッドダンプでは Java スレッドではないため②には入りません。シートの説明に書きました)。レポートの top -H 用の分類も同じ型にし、`check_report_script.py` で食い違いを調べます。
- **G1 の予約 (収集)**: JDK 21 の `GC.heap_info` のヒープ行には reserved の語が無いため、②ヒープ（jcmd）の「予約」はいつも空でした。ヒープ行の `[開始, 終了)` のアドレスの差から求めます (サンプルでは 524,288 KB = NMT の Java Heap の予約と同じ)。
- **pack (収集・レポート)**: /tmp・standalone/tmp に書けず作業ディレクトリが perf/.work になったとき、pack の tar に jboss-cli の FIFO (`.work/cli.in`) が入り、Windows の tar.exe が FIFO を作れずに失敗して、レポートがその tar を使えませんでした。pack は `.work` を含めず、レポートも展開のときに `.work` を除きます (3.1.0 で作った tar も読めます)。jfr-csv の変換プログラムは、作業ディレクトリと /tmp に書けなければ jfr/ に書きます。
- **説明の文 (レポート)**: ③CPUスケジューリングに、アプリ・GC・JIT は用途の一部で合計と一致しないこと・空欄の意味を書きました。凡例に「CPU の値の単位」の表 (1 コア = 100 の % / 全 CPU = 100 の % / コア / JFR の % / ロードアベレージ。ブックにあるシートの行だけ) を足し、項目説明書の用語集にも同じ説明を載せます。グラフ「JVM の CPU」「CPU の steal・iowait」の見出しと②JVM統計（JFR）の分類を「（%、全 CPU）」にしました。②JFR上位の「CPU を使ったメソッド」は、スタックの先頭のメソッドで JDK 内部を含むことを見出しと説明に書き、-From / -To を付けたときはシートの説明にも反映されないことを書きます。
- **見直して変えなかった指摘**: GC 時間率 (jstat の GCT) は、G1 では停止時間だけの合計です (`sun.gc.collector.2` は Remark・Cleanup の停止。サンプルでは CGCT 0.810 秒 = JFR の G1Old の停止合計 810.5 ms で、並行マーキングの所要 11.7 秒は含みません)。そのため「アプリが止まっていた割合の目安」の説明と判定は変えていません。累計カウンタが減ったときは今までどおりその回の値を増分にします (減るのは再起動・統計のクリアだけで、半分以上残る減り方をリセットとみなさないと、再起動の直後に正しい増分を消してしまうため)。entrypoint.sh の `-Djavax.net.ssl.truststore` (JVM が読むのは大文字 S の `trustStore`) は、本番の entrypoint と同じ綴りのままにします (2026-12-06 に決定)。

**レポート 3.9.1 の修正 (2026-12-05)**: データシートの値とグラフは 3.9.0 と同じです。処理の速さと、サマリー・比較サマリー・凡例の一部の文と重要度が、次のように変わります。

- **処理の高速化**: 行ごとに PowerShell で回していた処理を、レポートの C# の部分に移しました。対象は、JFR の GC ごとの記録から求めるオブジェクトの割り当て速度 (GC の数だけの並べ替え)・全 CSV の時刻の範囲・グラフの基準線の列の差し込み・セルの書き出しです。速くなった度合いは「7. 試験と結果」に載せています。
- **説明文の欠け**: perf_meta.csv が無い (または古い版で値が無い) とき、データシートの説明が「③ 。」「( 秒間隔)」「上位  件」のように欠けていたのを、値の無い部分を省いた文にしました。主要指標の「ロードアベレージ（1 分）」の備考の CPU 数は、perf_meta.csv に無ければ cpu_sched.csv の値を使います。
- **詳細分析の重要度**: DB 接続プールの評価「余裕が大きい (減らせる)」を、CPU・ヒープの「減らせる」と同じ ● 参考 にしました (以前は ○ 良好。凡例の「詳細分析」の行の説明どおり)。
- **比較サマリーの DB 接続プールの改善提案**: 推奨の max-pool-size が今の値以下なのに「<今の値> → <推奨値> に拡大」と書くことがありました。タスクによって max-pool-size が違うときは「全タスクで <推奨値> に統一」と書きます。接続を使うスレッドの上限で頭打ちのときは「今の値のまま」と書き、保持時間の短縮を促します。CPU の改善提案も、取り分が分からないタスクだけのときは「引き上げ」ではなく「設定」と書きます。
- **表記**: 「推奨 =1」「…場合は =2」を「推奨値 1」「…場合は -XX:ActiveProcessorCount=2」に、比較サマリーの ActiveProcessorCount の欄の「要 (=1)」を「要 (推奨値 1)」にしました。凡例の「所見の判定」に、実際には判定しているのに載っていなかった条件を加えました (▲ 注意: セーフポイントの停止率 5% 以上・スレッドプールのハング、● 参考: XA のロールバック・Undertow の処理時間の記録なし・JFR の CSV 未変換・ActiveProcessorCount「要確認」「判定不可」)。③CPUスケジューリング の説明では、cpu_env.csv があって値だけが無いときに「cpu_env.csv が無いため」と書いていた点を直しました。
- **jboss-cli のコマンド**: 推奨設定・取得コマンドに載せる jboss-cli のアドレスで、データソース名に英数字・`_` `.` `-` 以外 (空白など) が含まれるときは `data-source="My DS"` のように引用符で囲みます (perf-metrics.sh の `pm_cli_quote` と同じ規則。シェルに渡す `--command=` は外側を `'` で囲みます)。
- **警告**: 作成するブックが 2 つ以上あるのに `-OutputPath` に `.xlsx` のファイル名を指定したときは、そのパスを出力先のフォルダーとして使うことを警告に出します (動作は以前と同じ)。

**比較サマリーの再出力 (3.7.0)**: タスクのブックと同時に出す比較サマリーに加え、出力済みのレポートから後で比較サマリーだけを作り直せます。
各タスクのブックには、比較に使う値をブック内 (`customXml/item1.xml`、シートには出ません) に書いてあります。
`-SummaryFrom <レポートのあるディレクトリ>` を付けると、その配下の `.xlsx` を見て、比較サマリーに含められるレポートを画面に出します
(既定はすべて選択。`perf_summary_*.xlsx`・`perf_item_guide_*.xlsx`・比較用の情報を含まないファイルは選択に出ません)。
ディレクトリにレポートを追加して、選び直して再実行すると、対象の範囲を変えて比較サマリーを再出力できます
(既存の比較サマリーは上書きせず、同名のときは `_2`、`_3` … を付けます)。
`-SummaryAll` は画面を出さずすべてを対象にし、`-SummaryFiles` はファイル名または相対パスで対象を指定します。
引数なしの対話モードでは、最初に「レポートを新規作成」か「既存のレポートから比較サマリーを再出力」を選びます。

```powershell
.\report\New-PerfMetricsReport.ps1 -SummaryFrom D:\reports\20261106
.\report\New-PerfMetricsReport.ps1 -SummaryFrom D:\reports\20261106 -SummaryAll
.\report\New-PerfMetricsReport.ps1 -SummaryFrom D:\reports\20261106 -SummaryFiles perf_report_フロントコンテナ_sf-apiサービス_20261106_101530-20261106_113045_abc.xlsx
```

**追加を推奨するメトリクスの優先度・シートとの整合・出力の制御、ECS サービスの指定 (3.6.0)**:

- **優先度**: 「追加を推奨するメトリクス」に「優先度」の列を追加しました (列は 分析・追加する項目・優先度・理由・取得方法)。
  分析ごと (CPU → ヒープ → DB 接続プール) に、優先度の高い順に並べます。

  | 優先度 | 意味 | 例 |
  |---|---|---|
  | 高 | 無いとその分析を判断できない (判断の確度が「低」)、または改善案を実施する前に確認が必要なデータ | cpu_sched.csv (推奨コア数を計算できない)・最大ヒープが分かるファイル・コンテナの memory・プールの統計・DB 側のメトリクス (プールを増やす前の確認) |
  | 中 | いまは推定で判断しており、集めると実測で判断できるデータ (判断の確度が「中」になる理由) | cpu_env.csv (取り分は分かっているとき)・os_jboss_threads.csv・jfr_gc.csv・os_jboss_proc.csv (RSS)・jvm_thread_states.csv |
  | 低 | 判断はできており、原因の切り分け・本番の見積もりに役立つデータ | cli_undertow.csv (1 リクエストあたりの CPU)・jvm_info.txt・jfr_io.csv |

  同じ項目でも状況で優先度が変わります (cpu_env.csv は、取り分がほかのファイルからも分からないときは 高)。
- **シートとの整合**: 「追加する項目」「理由・取得方法」に書く収集の区分 (①〜④) は、**そのブックにその区分のシートがあるときだけ** 載せます。
  以前は、cpu_env.csv の無い (= ④CPU判定 シートの無い) ブックでも `cpu_env.csv（④ の判定材料）` と ④ を表示していました。
  ④ のシートが無いブックでは `cpu_env.csv（ActiveProcessorCount の判定材料）` になります (①〜③ も同じ扱いで、
  例えば jboss-cli のファイルだけの perf/ では `cpu_sched.csv（CPU スケジューリング）` のように ②③④ を載せません)。
  また、詳細分析の「判断の確度」が「追加を推奨するメトリクス」を案内するのは、その分析の行がこの欄にあるときだけです。
- **出力の制御**: `-NoRecommendedMetrics` を付けると、「追加を推奨するメトリクス」の欄を出力しません。所見・詳細分析からこの欄を案内する文と、
  凡例のサマリーの内容からも除きます。項目説明書 (2-6) も、この欄とそれを案内する文を載せず、表紙に `-NoRecommendedMetrics` を表示します
  (省略時は、これまでどおり出力します)。
- **ECS サービスの指定**: `-Service intra-api,sf-api` のように指定すると、そのサービスの perf/ だけを対象にしてブックを作ります
  (`intra-web` / `intra-api` / `inter-api` / `sf-api`。`interapi`・`sf_api` などの表記ゆれも可)。フロント・バックの両方にあるサービスは両方を作り、
  比較サマリー・項目説明書も指定したサービスのタスクだけになります (比較サマリーの対象の説明・項目説明書の表紙に `-Service …` を表示)。`-LatestPerService` と合わせると、
  指定したサービスごとに新しい N 件です。4 つ以外の名前を指定したとき・指定したサービスの perf/ が 1 つも無いときは、何も作らずにエラーで終了します。

**追加を推奨するメトリクスの取得コマンド・収集ログ・収集情報 (3.4.0)**:

- サマリーの「追加を推奨するメトリクス」の「理由・取得方法」に、取得するときのコマンドを **【取得コマンド】** として、
  実行する場所ごと (コンテナ内 = ECS Exec で入って実行・タスク定義・PC・AWS CLI・JMeter・DB) に載せます。
  例: `コンテナ内: perf-metrics.sh cpu-check`、`コンテナ内 (材料を個別に見る): jcmd <PID> VM.flags -all | grep -E "ActiveProcessorCount|ParallelGCThreads|…"`、
  `タスク定義: environment に {"name": "PERF_NMT", "value": "summary"}`、`AWS CLI: aws cloudwatch get-metric-statistics --namespace AWS/RDS --metric-name DatabaseConnections …`。
  セクションの説明に ECS Exec の入り方 (`aws ecs execute-command … --interactive --command "/bin/sh"`) と `<PID>`・`<perf>` などの読み替え、
  分かればこのタスクの値 (クラスター・タスク ID・コンテナ名・perf/ の場所・jcmd) を載せます。
- **収集ログ**: collector.log の行の形式が「日時 [perf-metrics] [収集] レベル 内容」でないと、時刻・収集・レベルの列が空欄になります。
  空欄だけの列は載せず、すべて空欄なら「内容」の列だけにします (そのときは WARN / ERROR の件数を所見に出しません)。
- **収集情報**: 期待されるデータ (perf_meta.csv の perf・container・ecs などの分類の値、jvm_info.txt) が無いときは、シートを **非表示** にし
  (Excel の「再表示」で中身を確認できます)、凡例のシートの一覧にも載せません。サマリーの抜粋の見出しは「収集情報（抜粋）」にしてシートを案内せず、
  値の無い項目 (収集間隔・収集開始など) は載せません。この perf_meta.csv は「作成に使ったファイル」にも数えません。

**グラフの概況・Y 軸・凡例 (3.3.0)**:

- 各グラフのすぐ下に **概況** (そのグラフから読み取れる状況) を載せます。最大値とその時刻・平均・期間の前後の変化と、
  所見・詳細分析の判定 (上限との比較、CPU・ヒープの評価など) を文章にしたものです。
  例: 「JBoss 合計は最大 0.088 コア (23:11:55)・平均 0.061 コア です (1.00 = CPU 1 個を使い切った量)。このコンテナの取り分 0.50 vCPU に対して最大 18% …」
- **Y 軸の目盛り** は、間隔 (1・2・2.5・5 × 10 の n 乗、4～8 目盛り) と上限をレポートで決め、間隔に合った小数の桁数で表示します。
  以前は値が小さいと Excel の自動の目盛り (0.01 刻み) を小数 1 桁で表示して `0.0, 0.0, 0.0, 0.1, 0.1 …` のように同じ値が並びましたが、
  `0.00, 0.02, 0.04 … 0.10` になります。件数・スレッド数などの整数の系列は 1 より細かくしません。
- 「JBoss の CPU 使用量と取り分（コア）」は使用量と取り分だけを描き、「JVM の CPU 数」は「実行可能なスレッドと CPU 数」に移しました
  (CPU 数 4 などが入ると、使用量の線が 0 近くに潰れて読めないため)。cpu_env.csv が無いときも、取り分を詳細分析と同じ方法
  (perf_meta.csv のコンテナの cpu → collector.log の ④ の判定) で求めて線を引きます (③CPUスケジューリングの 6 行目に元を表示)。
- **凡例** の「シートの一覧」は、そのブックにあるシートと、作成に使ったファイルだけを載せます (6 ファイルの perf/ なら 8 シート・6 ファイル)。
  無いシートに触れる注意書き (③top概要・②JFR上位 など) も、そのシートがあるときだけ載せます。
- 印刷: グラフ 2 段 (4 個) と概況が 1 ページに入るように改ページします (グラフ・概況がページをまたぎません)。

**サマリーの詳細分析 (3.2.0)**: 所見に結論を 1 行ずつ出し、根拠・改善案を次のセクションに並べます (基準の詳細は「凡例」シートの「詳細分析の考え方」)。

| 分析 | 使うデータ | 出すもの |
|---|---|---|
| CPU (推奨コア数) | cpu_sched.csv (負荷中は JBoss の CPU 使用量が最大値の 25% 以上かつ 0.05 コア以上の時点)・取り分 (cpu_env.csv、無ければ perf_meta.csv のコンテナの cpu)・実行待ち・steal・PSI | 負荷中の 95% 値 ÷ 70% を基に、CPU 待ちの兆候があれば 1.2 倍し、0.25 vCPU 単位に切り上げて必要量を見積もります。CPU 待ちの兆候があれば減量を勧めず、現状の取り分で足りる場合も待ちの原因の確認を促します。タスクのサイズ (Fargate)、ActiveProcessorCount、1 リクエストあたりの CPU 時間も示します。 |
| ヒープメモリ | jvm_jstat_gc.csv・cli_jvm.csv (・jfr_gc.csv・jvm_info.txt・RSS) | ライブデータ量 (期間の後半の GC 直後のヒープ・Old の最小値)、GC 時間率・Full GC、JVM 全体のメモリとコンテナの上限、推奨 -Xms / -Xmx (ライブデータ量の 3〜4 倍)・コンテナの memory |
| DB 接続プール | cli_datasource.csv (データソースごと) | 必要な接続数 = 区間ごとの「平均使用接続数 + 平均待ちスレッド数」の最大 (リトルの法則)、推奨 max-pool-size / min-pool-size と jboss-cli のコマンド、保持時間・クローズ漏れ |
| 追加を推奨するメトリクス | 上の分析で足りなかったデータ | 判断できない・推定になった理由と、追加で集める CSV (cpu_env.csv・jfr_gc.csv・os_jboss_proc.csv など) や DB 側のメトリクス、その取得コマンド (3.4.0) と優先度 (高・中・低。3.6.0) |

### 2-6. 項目説明書 (Excel、レポートと一緒に作成、3.6.0)

どのシート・列・グラフができるかは入力の CSV で変わるため、レポートを作るときに、その実行で作成したブックに
**実際に出力したシート・列・グラフ・セクションだけ** を一覧で説明する項目説明書
`perf_item_guide_<コンテナ>_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx` も作ります (出力先の直下。名前の規則は比較サマリーと同じで、
フロントとバックの両方を処理したときは `perf_item_guide_<最も古い1行目の日時>-<最も新しい最終行の日時>.xlsx`。`-NoItemGuide` で省略)。
書式は Meiryo UI、文字は濃いグレー #333333、見出しと表の見出しはミッドナイトネイビー #1A2B4C、警告・注意はバーガンディ #800020、
塗りと罫線はグレーのモノトーンです (列幅・折り返し・行の高さ・見出しの固定・オートフィルター・印刷の設定 (A4・幅を 1 ページ・見出しの行を各ページに) 付き)。

| シート | 内容 |
|---|---|
| 表紙 | 対象のブック・作成日時・入力・時刻の表示 (指定したときは期間・`-Service`・`-NoRecommendedMetrics`)、この説明書のシート、表記、レポートの共通の読み方、注意事項 |
| シート一覧 | 作成したブックのシート (並び順)・内容・元のファイル・作られる条件・注意点 |
| サマリーの項目 | サマリーのセクション、表の列と行 (詳細分析の項目など)、主要指標の行 |
| グラフの項目 | グラフごとの縦軸・線 (系列と線の種類: 実線 → 破線 → 点線 …)・元のシート・見方・注意する形 |
| データシートの項目 | 列ごとの分類・見出し・元の列名・表示形式・計算方法・説明・強調表示の条件 |
| 補助シートの項目 | ②JFR上位・②JFR記録・④CPU判定・メモリリーク調査 (3.11.0)・メモリリーク分析 (3.12.0)・収集情報のセクションと項目、perf_meta.csv のキー、cpu_env.csv の値 |
| 比較サマリーの項目 | (比較サマリーを作ったとき) シート・比べ方・定義 49 指標 (実ブックでは取得できた指標) の求め方・向き・下限 |
| 判定基準 | 所見の判定・詳細分析の考え方・データシートで強調表示される条件 |
| 用語集 | レポートで使う用語 |

タスクのブックが 2 つ以上のときは、各表に「ブック」の列 (その項目があるブックの数 / 作成したブックの数) を付けます。
「追加を推奨するメトリクス」の欄がどのブックにも無いとき (`-NoRecommendedMetrics`、または追加で集めるデータが無いとき) は、
その欄を案内する文 (シート一覧の注意点・詳細分析の「判断の確度」・用語集) も載せません。
説明の文はレポートのスクリプトの `$GuideText` にまとめています。列・グラフ・セクションを足したときは、そこにも説明を足してください
(説明の無い項目は「この項目の説明はまだありません」と表示し、作成時のログに「項目説明書: 説明の無い項目が N 個あります」と出します。
回帰試験の 13 で、全ファイルの perf/ に説明の無い項目が無いことを確かめています)。

3.5.0 までは、全項目を載せた固定の説明書を `docs/make_report_item_guide.py` で作り、Base64 のテキスト `docs/report_item_guide_base64.txt` にしていました
(この 2 つはリポジトリに残しています。同梱の `docs/report_item_guide_base64.txt` は `3.7.0` 時点の固定スナップショットで、レポート実行時に出力内容に合わせて自動生成する説明書とは別のものです)。

## 3. 出力ファイル

| 区分 | ファイル | 主な列 |
|---|---|---|
| 共通 | `perf_meta.csv` `collector.log` | 収集条件・環境・ECS メタデータ / 収集プロセスのログ |
| ① | `cli_datasource.csv` | データソース別の InUse / Active / Idle / Wait / BlockingFailure / 取得・待ち・使用・作成時間 / XA の commit・rollback・prepare |
| ① | `cli_undertow.csv` `cli_session.csv` | リスナー別のリクエスト数・エラー数・処理時間 / デプロイメント別のセッション数 |
| ① | `cli_io_worker.csv` `cli_threadpool.csv` | IO ワーカーの使用中タスクスレッド・上限・キュー・接続数 / EE・EJB スレッドプール |
| ① | `cli_transactions.csv` `cli_jvm.csv` | コミット・中断・タイムアウト / スレッド・クラス・ヒープ・NIO バッファ・サーバーの状態・処理中のリクエスト |
| ② | `jvm_jstat_gc.csv` | jstat のカスタムオプション perfgc (-gc の全列 + セーフポイント・スレッド・クラス・JIT・直近の GC の原因) |
| ② | `jvm_jcmd_heap.csv` `jvm_codecache.csv` `jvm_thread_states.csv` `jvm_nmt.csv` | GC.heap_info / Compiler.codecache / Thread.print の用途別集計 / VM.native_memory (PERF_NMT=summary) |
| ② | `jfr/*.jfr` → `jfr_gc.csv` `jfr_stats.csv` `jfr_hot_methods.csv` `jfr_contention.csv` `jfr_io.csv` `jfr_vm_operations.csv` `jfr_env.csv` `jfr_summary.csv` | JFR (jfr-csv / pack で CSV に変換) |
| ③ | `os_top_summary.csv` `os_top_process.csv` `os_top_threads.csv` `os_ps.csv` | top の概要・プロセス・JBoss のスレッド上位 / ps |
| ③ | `os_jboss_threads.csv` `os_jboss_proc.csv` `cpu_sched.csv` | JBoss のスレッドの用途別 CPU・状態 / FD・TCP・RSS / CPU の内訳・実行待ち・PSI・スロットリング・JBoss の用途別 CPU (コア) |
| ④ | `cpu_env.csv` | 判定の材料と結果 |

## 4. ④ `-XX:ActiveProcessorCount` の判定

Fargate は CPU を上限 (CFS クォータ) ではなく **CPU シェア** (取り分の比率) で配分します。JVM (JDK 19 以降と、17.0.5・11.0.17 以降の更新版) は
CPU シェアを CPU 数の計算に使わない (JDK-8281181) ため、クォータの無い Fargate では **タスクの VM の CPU 数** をそのまま使います。
すると GC・JIT・Undertow のスレッド数が取り分より多い CPU を前提に作られ、CPU を奪い合います。

perf-metrics.sh は JVM の起動後に、ECS タスクメタデータ v4 から「このコンテナの取り分」を求め、JVM が認識した CPU 数と比べます。

| 取り分の求め方 (上から順に) | |
|---|---|
| コンテナ定義の `cpu` (64 ユニット以上) | ÷ 1024 = vCPU |
| タスクの `cpu` | ÷ JVM を動かすコンテナの数 (サイドカーは名前・イメージで除外。`PERF_JVM_CONTAINERS` で上書き可) |
| cgroup の CPU クォータ | (Fargate 以外) |

| 判定 | 条件 | 推奨値 |
|---|---|---|
| **要** | JVM の CPU 数 > 取り分 (四捨五入、最小 1) | `-XX:ActiveProcessorCount=<取り分>` |
| 要検討 | JVM の CPU 数 < 取り分 | 増やせる |
| 不要 | 一致 | ― |
| 設定済み | すでに指定されている (タスクの vCPU を超えていれば「要確認」) | ― |
| 判定不可 | 取り分または JVM の CPU 数が分からない | ― |

レポートの「④CPU判定」シートには、判定と一緒に、試験中の実測 (JBoss の CPU 使用量と取り分・GC / JIT の CPU・実行待ちのスレッド・
非自発的なコンテキストスイッチ) と、CPU 数から自動で決まる値 (ParallelGCThreads・ConcGCThreads・CICompilerCount・IO スレッド数など) を並べます。
指定する場所は JBoss の JVM オプションです (standalone.conf の `JAVA_OPTS`、またはタスク定義の環境変数 `PREPEND_JAVA_OPTS`)。

## 5. 主な環境変数 (タスク定義で上書き可。全項目は perf-metrics.sh の先頭)

| 変数 | 既定 | 意味 |
|---|---|---|
| `PERF_INTERVAL` | 10 | 各収集の既定の間隔 (秒) |
| `PERF_CLI_INTERVAL` `PERF_JSTAT_INTERVAL` `PERF_JFR_INTERVAL` `PERF_TOP_INTERVAL` `PERF_PS_INTERVAL` `PERF_PROC_INTERVAL` | `PERF_INTERVAL` | 収集ごとの間隔 |
| `PERF_JCMD_INTERVAL` | 60 | jcmd の間隔 (1 回ごとに JVM を起動するため長め) |
| `PERF_COLLECTORS` | `cli jstat jcmd top ps proc` | 動かす収集 (`none` で全停止) |
| `PERF_TZ` | コンテナの TZ | CSV の timestamp 列のタイムゾーン |
| `PERF_ENABLE_STATISTICS` | true | standalone.sh に `-Dwildfly.datasources / undertow / transactions .statistics-enabled=true` を足す |
| `PERF_JFR` / `PERF_JFR_SETTINGS` | true / default | JFR を記録するか / 設定 (default・profile・.jfc) |
| `PERF_NMT` | off | `summary` で Native Memory Tracking (JVM が数 % 重くなる) |
| `PERF_THREADDUMP` | summary | `full` でスレッドダンプの全文も保存 |
| `PERF_TOP_THREADS` | 10 | JBoss のスレッド別 CPU の上位件数 |
| `PERF_JVM_CONTAINERS` | 自動 | ④ タスク内で JVM を動かすコンテナの数 |

## 6. 既存プロジェクトへの適用

元の `ECS_EFS_Dockerfile_Symboliclink_lite` に当てるパッチを用意しています (このリポジトリの docker/ と同じ変更)。

```sh
# 元のリポジトリの直下で
git apply --check --directory=pin_method <このリポジトリ>/patches/pin_method.patch   # pin 方式 (正本)
git apply         --directory=pin_method <このリポジトリ>/patches/pin_method.patch
git apply --check <このリポジトリ>/patches/container_link_method.patch               # 直下の docker/ (コンテナ専用リンク方式)
git apply         <このリポジトリ>/patches/container_link_method.patch
```

パッチは `python patches/make_patches.py <元のリポジトリ>` で作り直せます。

## 7. 試験と結果

### レポートの再検証（2026-11-29）

同梱の `test/fixtures/perf_sample` はフロントコンテナ（intra-web）1 件、収集時間は 2 分 34 秒です。HTTP のカウンターを観測した 139 秒間のリクエストは 21,232 件、平均 152.7 件/秒、同時刻のリスナーを合計したピークは 187.4 件/秒、Undertow の HTTP 500 エラー (`error-count`) は 0 件でした。いずれも元の CSV の差分と一致しました。

負荷中の CPU 使用量の 95 パーセンタイルは 1.41 コアで、設定上の取り分 0.50 vCPU の約 2.8 倍です。DB 接続プール `ExampleXADS` は使用中の接続が上限の 5 本に達し、接続待ちのカウンターが 7,310 増えました。CPU の競合と DB 接続待ちが、応答時間と照合したい箇所です。このサンプルに JMeter の応答時間の実測は含まれていません。

回帰試験では、フロントとバックで異なる入力を使い、各比較シートの要旨・雑感がそのシートの対象だけを集計すること、保存済みレポートから同じ内容を再出力できることを確認しました。欠測をまたぐ定常時間帯、複数リスナーのピークと平均処理時間、出力先がロックされたときの元ファイルの保全も検証対象です。

### これまでの試験記録

| 試験 | 内容 | 結果 |
|---|---|---|
| 元の entrypoint 試験 (pin_method/test/local) | 変更前・変更後のエントリポイントを dash / bash --posix / busybox sh で | **PASS 333 / FAIL 0** (両方) |
| `test/unit/perf_unit_test.sh` | jboss-cli・jcmd・top・ps・ECS メタデータの解析と ④ の判定 (gawk・RHEL 9 の gawk・mawk・busybox awk) | **PASS 224 / FAIL 0** |
| `test/unit/perf_hook_test.sh` | エントリポイントのフック (有効 / 無効 / スクリプト無し / 値が不正 など) × 3 シェル | **PASS 135 / FAIL 0** |
| `test/unit/container_link_smoke_test.sh` | パッチを当てたコンテナ専用リンク方式のエントリポイント × 3 シェル | **PASS 36 / FAIL 0** |
| `test/e2e/run_rootfs_it.sh` | UBI 9.8 の rootfs + Red Hat OpenJDK 21.0.12.1 + WildFly 35.0.1 (EAP 8.1 に近い版) で XA の DB アクセスに負荷をかけ、偽の ECS メタデータ (タスク 1 vCPU・コンテナ 512 ユニット) で全 CSV の列と値を確認 | **すべて OK** (2 回)。④ は「要」(JVM 4 CPU ⇔ 取り分 0.5 vCPU → `ActiveProcessorCount=1`)。JFR 271,081 イベントを CSV 化。収集処理の CPU は平均 1 コアの 1.7% |
| `test/report/Test-PerfMetricsReport.ps1 -Excel` | レポート (3.6.0、2026-11-15): ディレクトリ・親ディレクトリ (front / back・mid/current の重複・pack の .tar)・名前の表記ゆれ・tar・期間指定・zip の中の zip (front_perf_all.zip / back_perf_all.zip、6 ファイルの perf/)・作業日のフォルダー・`-LatestPerService`・開始日時 (cpu_sched.csv が無いときは perf_meta.csv)、全ブックの XML の構造、Excel で修復なしに開けること、サマリーの詳細分析 (推奨コア数・-Xms / -Xmx・max-pool-size)・6 ファイルのときの追加を推奨するメトリクスと collector.log からの ④ の判定・③CPUスケジューリングのシート名、凡例のシートの一覧 (ブックにあるシート・使ったファイルだけ)・全グラフの概況・Y 軸の目盛りの表示が重ならないこと・低負荷 (0.1 コア未満) の CPU の軸が 0.00 / 0.02 … 0.10 になること・グラフのシートの印刷でグラフが切れないこと (自動の改ページなし)・追加を推奨するメトリクスの全行に取得コマンドと優先度があり、分析ごとに優先度の高い順であること・ブックにシートの無い収集の区分 (6 ファイルの perf/ の ④、jboss-cli のファイルだけの perf/ の ②③④) をこの欄に載せないこと・形式の違う collector.log で収集ログが「内容」の列だけになること・期待されるデータの無い perf_meta.csv で収集情報シートが非表示になり、凡例とサマリーの見出しに出ないこと・比較サマリー (タスクのブックが 1 つなら作らない・フロント + バックでコンテナごとのシート・sf-api の 1 タスクだけ CPU 2 倍で sf-api の相対値が平均 1.154 / 中央値 1.00 になり、そのタスクに濃淡が付きばらつきに載ること・CV 40%・タスクのブックへのリンク・-LatestPerService 1 の 5 タスク・棒グラフの Y 軸と概況・Excel で修復なし)・項目説明書 (Meiryo UI と 3 色・シート一覧 = 作成したブックのシート・データシートの全列・全グラフ・説明の無い項目が無いこと (追加を推奨するメトリクスの優先度の列を含む)・比較サマリーの項目と「ブック」の列 (7 / 7)・`-NoItemGuide`)・`-NoRecommendedMetrics` (サマリー・凡例・項目説明書に欄とその案内が無い)・`-Service` (指定したサービスだけのブックと比較サマリー・項目説明書・表記ゆれ・不明な名前と該当なしはエラー) | **PASS 113 / FAIL 0** (3.6.0、2026-11-15。Windows PowerShell 5.1 で `-Excel` なしの結果。2026-11-12 に PowerShell 7 で PR #2 の分 97 件も PASS。`-Excel` を付けた Excel での確認は 3.5.0 の PASS 103 が最後で、3.6.0 は未実施) |
| `test/report/Test-PerfTimestamp.ps1` | timestamp の形式 (ISO 8601 のオフセット・小数秒・epoch 列なし / 空) | **PASS 376 / FAIL 0** (2026-11-09、3.5.0) |
| 2026-12-04 の再確認 (Linux、PowerShell 7.4) | CSV ヘッダ名による列対応・perf_meta.csv のヘッダ・perf-metrics.sh 3.1.0・パッチの再生成のあと、上の単体・フック・スモーク試験と、レポートの試験を Linux の PowerShell 7.4 で (`-Excel` なし、WinForms を除く) | 単体 **PASS 204 / FAIL 0** (gawk・mawk・busybox awk。RHEL 9 の gawk は未実施)・フック **PASS 138 / FAIL 0**・スモーク **PASS 36 / FAIL 0** (dash・bash --posix・busybox sh)・`Test-PerfMetricsReport.ps1` **PASS 149 / FAIL 0**・`Test-PerfTimestamp.ps1` **PASS 379 / FAIL 0**・`test_csv_headers.py` 10 件 OK・`test_report_overview.py` 11 件 OK (1 件 skip)・`make_report_item_guide.py --strict` OK。Windows PowerShell 5.1・Excel・e2e は未実施 |
| 2026-12-05 の再確認 (Windows 11、レポート 3.9.1) | 「レポート 3.9.1 の修正」(2-5) のあと、レポートの試験を Windows PowerShell 5.1 と PowerShell 7.7 の両方で (`-Excel` なし)。`test_report_overview.py` に 3.9.1 の試験 3 件 (perf_meta.csv が無いときの説明文と「推奨値」の表記、DB 接続プールの「減らせる」の重要度と比較サマリーの「統一」の提案、空白を含むデータソース名の引用) を追加。`test_csv_headers.py` は、Windows PowerShell 5.1 が長い警告を折り返して入れる改行を除いてから比べるよう直した (修正前のスクリプトでも 5.1 では同じ位置で折り返され、引用符の閉じ忘れの試験が不合格になる)。収集側 (変更なし) は WSL の Ubuntu で | `Test-PerfMetricsReport.ps1` **PASS 149 / FAIL 0** (5.1・7 とも。修正前の 3.9.0 も 5.1 で PASS 149)・`Test-PerfTimestamp.ps1` **PASS 379 / FAIL 0**・`Test-PerfSummaryRebuild.ps1` **PASS 27 / FAIL 0**・`Test-PerfInteractive.ps1` **PASS 102 / FAIL 0** (いずれも 5.1・7 とも)・`test_report_overview.py` 15 件 OK・`test_csv_headers.py` 10 件 OK (5.1・7 とも)・`check_report_script.py` OK・`make_report_item_guide.py --strict` OK・単体 **PASS 204 / FAIL 0** (gawk・mawk・busybox awk)・フック **PASS 138 / FAIL 0**。Excel での確認・e2e は未実施 |
| 2026-12-05 の再確認 (Windows 11、レポート 3.9.2・perf-metrics.sh 3.2.0) | 「レポート 3.9.2・perf-metrics.sh 3.2.0 の修正」(2-5) のあと。`perf_unit_test.sh` に 11 件 (jcmd の JIT・JFR の用途と GC を数えないこと・G1 の予約・用途の定義がフル名と 15 文字で同じこと・JBoss の起動直後と PID の変化で CPU を空欄にすること・pack が .work を含めないこと)、`test_report_overview.py` に 5 件 (jboss-cli が応答しなかった回をはさんだ増分と毎秒・3.1.0 の cpu_sched.csv の内訳・②の JIT / JFR の列と注記・FIFO 入りの pack の tar・JFR の見出しと凡例の単位の表)、`check_report_script.py` にスレッドの用途の定義の照合を追加 (どれも修正前のスクリプトでは不合格になることを確認)。パッチは perf-metrics.sh の部分を作り直し、`git apply` で同じファイルになることを確認 | 単体 **PASS 237 / FAIL 0** (gawk・mawk・busybox awk)・フック **PASS 138 / FAIL 0**・`Test-PerfMetricsReport.ps1` **PASS 149 / FAIL 0**・`Test-PerfTimestamp.ps1` **PASS 379 / FAIL 0**・`Test-PerfSummaryRebuild.ps1` **PASS 27 / FAIL 0**・`Test-PerfInteractive.ps1` **PASS 102 / FAIL 0** (いずれも 5.1・7 とも)・`test_report_overview.py` 20 件 OK・`test_csv_headers.py` 10 件 OK (5.1・7 とも)・`check_report_script.py` OK・`make_report_item_guide.py --strict` OK。スモーク試験 (元のリポジトリが必要)・Excel での確認・e2e は未実施 |
| 2026-12-11 の再確認 (Windows 11、レポート 3.9.4) | 「レポート 3.9.4 の修正」(2-5) のあと。`test_report_overview.py` に 3 件 (統計が無効なデータソースを「未使用」にせず、比較サマリーでも使用状況に数えないこと・jstat の CGC を並行マーキングの回数と書かないこと・Young GC の平均停止を合計 ÷ 回数にすること・区間の GC 時間率とセーフポイント停止率を稼働秒で割ること・JFR だけのときに Old の回収が無ければライブデータ量を上限として扱うこと) を追加 (どれも修正前のスクリプトでは不合格になることを確認)。`test/fixtures/perf_sample` から作ったブックの DB 接続プール (使用中・平均待ちスレッド数・待ちの件数・必要な接続数と推奨値)・ヒープ (jstat・jboss-cli・jcmd)・GC (回数・時間率・平均停止・区間の時間率)・ライブデータ量を、CSV から別に計算した値と照合 (すべて一致) | `Test-PerfMetricsReport.ps1` **PASS 149 / FAIL 0**・`Test-PerfTimestamp.ps1` **PASS 412 / FAIL 0**・`Test-PerfSummaryRebuild.ps1` **PASS 27 / FAIL 0**・`Test-PerfInteractive.ps1` **PASS 102 / FAIL 0** (いずれも 5.1・7 とも)・`test_report_overview.py` 36 件 OK・`test_csv_headers.py` 10 件 OK (5.1・7 とも)・`check_report_script.py` OK・`make_report_item_guide.py --strict` OK・単体 **PASS 285 / FAIL 0** (WSL、gawk・mawk・busybox awk。収集側は変更なし)。Excel での確認・e2e は未実施 |
| 2026-12-13 の確認 (Windows 11、レポート 3.10.0) | 「構成の前提 (3.10.0)」(2-5) の追加のあと。`test_report_overview.py` に 6 件 (メトリクスに無い値を前提で評価すること・メトリクスを優先して前提との違いを示すこと・`-NoPremise`・前提の -Xmx / -Xms を実測のヒープと照合すること・ECS の値が 1 つでも違えば ECS の前提を使わないこと・比較サマリーの横断確認と、`-SummaryFrom` での再出力・`-SummaryFrom -NoPremise`)、`Test-PerfInteractive.ps1` に 24 件 (値の単位と全角・入力の検証・サービス・コンテナの前提の取り出し・出力条件画面の「9. 構成の前提」の既定値・変更・既定値に戻す・無効化・戻るボタン) を追加。最初の全体実行で、cpu_env.csv にタスクの cpu が無くコンテナの cpu だけがある旧形式で前提がコンテナの cpu を上書きする誤りを見つけて直した (既存の `test_legacy_cpu_share_keeps_unit_precision` が検出) | `Test-PerfMetricsReport.ps1` **PASS 149 / FAIL 0**・`test_report_overview.py` **54 件 OK**・`Test-PerfInteractive.ps1` **PASS 129 / FAIL 0**・`Test-PerfSummaryRebuild.ps1` **PASS 27 / FAIL 0**・`Test-PerfTimestamp.ps1` **PASS 412 / FAIL 0**・`test_csv_headers.py` 10 件 OK (いずれも Windows PowerShell 5.1・PowerShell 7.7 とも)・`check_report_script.py` OK。収集側 (perf-metrics.sh) は変更なし。Excel での確認・e2e は未実施 |
| 2026-12-13 の確認 (Windows 11、レポート 3.11.0) | 「メモリリーク調査 (3.11.0)」(2-5) の追加のあと。`test_report_overview.py` に 2 件 (`-MemoryLeakGuide` で、サマリーの兆候 (ヒープの増加 = リークの疑い・ファイル記述子の増加 = 要確認) と必要なメトリクスの優先度・次の一手・「メモリリーク調査」シート (このタスクの値を入れたコマンド・方法 1 の断片・方法 2 の全文を `sh -n`・等幅の書式)・項目説明書に説明の無い項目が無いこと。`-MemoryLeakGuide` なしでは何も足さないこと・増えていないデータでは「兆候なし」)、`Test-PerfInteractive.ps1` に 9 件 (出力条件画面の「10. メモリリーク調査の追記」の既定値・選択・戻るボタン) を追加。サンプルのシェルは、UBI 9 の rootfs の Red Hat OpenJDK 21 でメモリリークするテスト用の JVM に対して動かし、生成したシートの B 列から取り出したコードが確かめたファイルとバイト単位で同じことも確かめた。方法 1 を当てた perf-metrics.sh の写しで `perf_unit_test.sh` 300 件、方法 2 の 4 行を足したエントリポイントで `perf_hook_test.sh` 153 件が、元のものと同じく全件 PASS | `Test-PerfMetricsReport.ps1` **PASS 149 / FAIL 0**・`test_report_overview.py` **56 件 OK**・`Test-PerfInteractive.ps1` **PASS 138 / FAIL 0**・`Test-PerfSummaryRebuild.ps1` **PASS 27 / FAIL 0**・`Test-PerfTimestamp.ps1` **PASS 412 / FAIL 0**・`test_csv_headers.py` 10 件 OK (いずれも Windows PowerShell 5.1・PowerShell 7.7 とも)・`check_report_script.py` OK。6 つを同時に流した最初の全体実行は PC のメモリ不足で `Test-PerfMetricsReport.ps1`・`test_report_overview.py` が途中で止まったため、この 2 つは 1 本ずつ流し直した。収集側 (perf-metrics.sh)・エントリポイントは変更なし。Excel での確認・e2e は未実施 |
| 2026-12-14 の確認 (Windows 11、レポート 3.12.0) | 「メモリリーク分析 (3.12.0)」(2-5) の追加のあと。`test_report_overview.py` に 2 件 (`-MemoryLeakAnalysis` でのヒストグラム + `.hprof` / `.hprof.gz` 複合解析・`before` / `after` 語順違いファイル名・特定コンテナのみ出力・`-MemoryLeakAnalysis` 無効時は未出力・WeakReference 除外と `ThreadLocalMap$Entry.value` 強参照検出・肥大化コレクション・重複 ClassLoader・比較サマリーおよび `-SummaryFrom` 再出力連携・項目説明書の説明漏れ 0 件・日時順フォールバック・逆転警告・単一時点分析・増加なし・ヒストグラム単独 `perf/`)、`Test-PerfInteractive.ps1` に 13 件 (zip 内ヒストグラム / ヒープダンプ検出・出力条件画面の「11. メモリリーク調査の実行」の既定値・検出件数表示・選択・戻るボタン) を追加。あわせて実機 JDK 17 の `jcmd GC.class_histogram` / `GC.heap_dump` 出力に対して詳細グラフ解析モードと大規模ヒープ向けストリーミング解析モードの両方を実測検証 | `Test-PerfMetricsReport.ps1` **PASS 149 / FAIL 0**・`test_report_overview.py` **70 件 OK** (JDK 17 の `test_b1_b2` は `JAVA_TOOL_OPTIONS=-Dfile.encoding=UTF-8` で確認)・`Test-PerfInteractive.ps1` **PASS 151 / FAIL 0**・`Test-PerfSummaryRebuild.ps1` **PASS 27 / FAIL 0**・`Test-PerfTimestamp.ps1` **PASS 412 / FAIL 0**・`test_csv_headers.py` **10 件 OK** (いずれも Windows PowerShell 5.1・PowerShell 7 とも)・`check_report_script.py` OK。収集側 (perf-metrics.sh)・エントリポイントは変更なし。Excel アプリ (`-Excel`) での確認・e2e は未実施 |
| `test/report/check_report_script.py` | レポートの起動部が ASCII・ブロックコメントの終わり記号なし・PerfJfrCsv.java のハッシュが一致・スレッドの用途の定義 (C# の ThreadGroup) が perf-metrics.sh の tgroup と同じ (3.9.2) | OK |

レポートの処理時間 (Windows PowerShell 5.1): 2.5 分の試験結果で約 5 秒、約 12 万行 (1 時間の試験の 24 倍相当のデータ) で約 55 秒 (以前の版での計測)。
3.9.1 で同じ PC で 3.9.0 と比べると (2026-12-05、Windows 11・Windows PowerShell 5.1、`-NoItemGuide`、各 3 回)、`test/fixtures/perf_sample` を 24 回つなげた約 12.5 万行の perf/ は、全体 13.8〜15.9 秒 → 10.9〜11.1 秒 (うちブックの作成 12.2〜12.7 秒 → 9.3〜9.5 秒) でした。同梱の `perf_sample` (2.5 分) は約 7.5 秒 → 約 7.3 秒で、起動などの固定の時間が大半です。

2026-11-05 の timestamp 対応では、Windows 上の Windows PowerShell 5.1 / PowerShell 7 の両方で、既存のレポート試験（Excel 起動を除く）27 項目と `Test-PerfTimestamp.ps1` の 376 項目が成功しました。ISO 8601 の UTC オフセット・小数秒・地域設定・期間絞り込み・毎秒の計算、および `epoch` あり／なし／空の CSV から生成した Excel の数値セル・グラフ値の一致を確認しています。

### 試験の流し方

```sh
# 単体・フック (WSL / Linux。dash・busybox・mawk があれば全組み合わせ)
bash test/unit/perf_unit_test.sh gawk mawk "busybox awk"
bash test/unit/perf_hook_test.sh
# パッチを当てたコンテナ専用リンク方式
python patches/make_patches.py <ECS_EFS_Dockerfile_Symboliclink_lite> /tmp/pw
bash test/unit/container_link_smoke_test.sh /tmp/pw/container_link

# 結合試験 (Docker 不要。root 不要の unshare + chroot)
#   rootfs: Red Hat の ubi9/openjdk-21-runtime イメージの中身を展開したもの。Docker が使える場合の例:
#     cid=$(docker create registry.access.redhat.com/ubi9/openjdk-21-runtime:latest)
#     mkdir -p ~/rhjdk21/rootfs && docker export "$cid" | tar -x -C ~/rhjdk21/rootfs && docker rm "$cid"
#   WildFly: https://github.com/wildfly/wildfly/releases/download/35.0.1.Final/wildfly-35.0.1.Final.tar.gz
ROOTFS=~/rhjdk21/rootfs WILDFLY_TGZ=~/wildfly-35.0.1.Final.tar.gz bash test/e2e/run_rootfs_it.sh 120 1 512 /tmp/it-result
```

```powershell
# レポート (Windows PowerShell 5.1。-Excel で Excel に開かせて修復が出ないことも確かめる)
powershell -NoProfile -ExecutionPolicy Bypass -File .\test\report\Test-PerfMetricsReport.ps1 -Excel
python .\test\report\check_report_script.py
powershell -NoProfile -ExecutionPolicy Bypass -File .\test\report\Test-PerfTimestamp.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\test\report\Test-PerfInteractive.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\test\report\Test-PerfSummaryRebuild.ps1
python .\test\report\test_report_overview.py powershell.exe
python .\test\report\test_csv_headers.py powershell.exe
```

## 8. 未検証・制約

- **実際の AWS Fargate・JBoss EAP 8.1 の製品版では動かしていません。** 結合試験は WSL 上の UBI 9.8 rootfs (Red Hat OpenJDK 21.0.12.1) と
  WildFly 35.0.1 で行い、ECS タスクメタデータは偽のサーバーで代用しました。Fargate の cgroup・PSI・steal の値の出方は実環境で確認してください。
- 本物の UBI イメージへの procps-ng の導入 (`PERF_PROCPS=auto`) と top / ps の経路は、出力の解析だけを Ubuntu の procps-ng 3.3.17 の出力で試験しました
  (結合試験は top / ps の無い rootfs で /proc の代替経路を使用)。
- Docker の `--read-only` でのコンテナとしての起動試験 (Docker Desktop) は行っていません。
- レポートの自動回帰テストは Windows PowerShell 5.1 / PowerShell 7 で実施しています。timestamp 対応時の試験には Excel アプリでの表示確認は含みません。
- Undertow の処理時間は `record-request-start-time=true` のリスナーだけ記録されます (既定は false。応答時間は JMeter の結果で確認)。

## 9. 参考

- AWS Containers Blog「JVM memory, CPU, and classpath best practices for Java containers on AWS」(2026-07-20)
  https://aws.amazon.com/blogs/containers/jvm-memory-cpu-and-classpath-best-practices-for-java-containers-on-aws/
- JDK-8281181「Do not use CPU Shares to compute active processor count」(JDK 19、17.0.5・11.0.17・18.0.2 にバックポート)
  https://bugs.openjdk.org/browse/JDK-8281181
- Container Insights with enhanced observability for Amazon ECS (2024-12-02 提供開始)
  https://docs.aws.amazon.com/AmazonCloudWatch/latest/monitoring/container-insights-detailed-ecs-metrics.html
- Amazon ECS タスクメタデータエンドポイント v4
  https://docs.aws.amazon.com/AmazonECS/latest/developerguide/task-metadata-endpoint-v4-fargate.html
