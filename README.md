# Java Heap Dump & Leak Analysis Tool (OpenJDK 21 / JBoss EAP 8.1.9 / AWS ECS)

AWS ECS コンテナ上の **OpenJDK 21 + JBoss EAP 8.1.9** にデプロイされた **WAR アプリケーション** を対象に、性能試験の **試験前 (Before)・試験中 (During)・試験後 (After)** に `ecs exec` 経由で取得した以下のファイルを分析し、**リークしている原因プログラム（クラス・Staticフィールド・保持コレクション・ThreadLocal・ClassLoader・GC Root 最短経路）を特定する Excel レポート (`.xlsx`)** を自動生成するツールです。

- `jcmd <pid> GC.heap_dump` 出力ファイル (`.hprof` / `.hprof.gz`)
- `jcmd <pid> GC.class_histogram` リダイレクト出力ファイル (`.txt` / `.txt.gz` — PowerShell 5.1 の `>` リダイレクトによる UTF-16LE 出力や ECS Exec バナー・ANSI コード混入にも対応)

**Windows 11 標準の Windows PowerShell 5.1 + Microsoft Excel (COM)** でそのまま動作し、Eclipse MAT・JDK・Python 等の外部ツールを Windows PC に追加インストールする必要はありません。

---

## 主な特徴

1. **PowerShell 5.1 × 内蔵 C# 5.0 高速解析エンジン (500MB〜4GB HPROF 対応)**
   - Windows 11 標準の `.NET Framework 4.x` (`Add-Type`) でコアエンジンを JIT コンパイル＋SHA-256 キャッシュ。
   - **ページ分割配列 (`PagedIntArray` / `PagedLongArray`)** により .NET Framework の単一配列 2GB 制限を回避。
   - ヒープ規模に応じた自動最適化モード:
     - `Full-Graph`: 全オブジェクトを対象に **非再帰 Lengauer-Tarjan Dominator Tree** を構築し、Eclipse MAT 準拠の厳密な **Retained Size** と **GC Root 最短経路 (Java フィールド名付き)** を算出。
     - `Pruned-Leaf-Graph` (自動切替): 2GB〜4GB 超の大規模 HPROF で葉のプリミティブ配列を親へ集約し、メモリ使用量を大幅削減しつつ Dominator / GC Root 解析を維持。
     - `Streaming`: 超大規模ヒープ向けにクラス集計・WAR 帰属・Static 保持・肥大化コレクション・ThreadLocal 診断を省メモリ実行。
   - `.hprof.gz` / `.txt.gz` を一時展開せずに透過デコード。

2. **試験前・中・後の時系列比較＆リークスコア判定 (0〜100 点)**
   - HPROF 複数時点、ヒストグラム複数時点、または **ヒストグラム多点＋HPROF 数点のハイブリッド入力** に対応。
   - **試験後残存率 (`Unreclaimed Ratio = (After - Before) / (During Peak - Before)`)** と **単調増加率** により、一過性の負荷スパイクと真のメモリリークを高精度に分離。
   - HPROF から得た WAR 帰属・Retained Size・GC Root 経路をヒストグラム時系列テーブルへ自動統合。

3. **JBoss EAP 8.1.9 / WAR 特化診断**
   - `org.jboss.modules.ModuleClassLoader` (`module.name = deployment.<app>.war`) から **デプロイ済み WAR とそのクラスを自動判別**。
   - 同一 WAR の重複 `ModuleClassLoader` 検出 (**再デプロイ時の ClassLoader リーク**)。
   - WAR/APP の **Static フィールド保持**、**肥大化コレクション** (`HashMap` / `ConcurrentHashMap` / `ArrayList` 等の要素数・空きスロット率・格納サンプル型・保持元)。
   - JBoss Undertow ワーカースレッド (`default task-*` 等) 上の **`ThreadLocal.remove()` 漏れ**。
   - **Undertow HTTP Session (`InMemorySessionManager$SessionImpl`)**、**Weld CDI スコープ**、**Hibernate/JPA `PersistenceContext`**、**JDBC/IronJacamar リソース**、**ECS OOMKill 要因となる `DirectByteBuffer` オフヒープ容量** を自動診断。

4. **9シート構成・グラフ＆条件付き書式付き Excel レポート出力**
   - 既定は **Microsoft Excel COM (`-ExcelEngine Com`)** により、2次元配列一括書き込みで高速出力（ネイティブ折れ線/棒グラフ、データバー、リスク色分け、ウィンドウ枠固定、オートフィルタ、印刷設定付き、`try/finally` で `EXCEL.EXE` 残留ゼロ）。
   - Excel 未導入サーバ・CI 検証向けに純粋 .NET OpenXML エンジン (`-ExcelEngine OpenXml` / `-ExcelEngine Auto`) も同梱。

---

## ディレクトリ構成

```text
Java_Heap_Dump_Tool/
├── Analyze-HeapDumps.ps1                # メイン CLI エントリポイント (Windows 11 / PowerShell 5.1)
├── config/
│   └── analysis-config.sample.json      # 対象パッケージ・フェーズ正規表現・閾値・出力設定
├── src/
│   ├── core/
│   │   ├── HeapDumpEngine.cs            # C# 5.0 HPROF バイナリ解析・Dominator Tree・GC Root BFS・JBoss/WAR 診断
│   │   ├── HistogramParser.cs           # C# 5.0 GC.class_histogram 解析・時系列比較・リークスコアリング
│   │   ├── OpenXmlWorkbookWriter.cs     # C# 5.0 純粋 .NET OpenXML (.xlsx) + グラフ生成エンジン
│   │   └── OpenXmlReportBuilder.cs      # OpenXML バックエンド用 9 シートレポートビルダー
│   └── powershell/
│       ├── EngineLoader.psm1            # Add-Type コンパイル & SHA-256 DLL キャッシュローダー
│       ├── InputDiscovery.psm1          # フォルダ自動探索・フェーズ推定・タイムスタンプ整列
│       ├── ExcelComReport.psm1          # Microsoft Excel COM 9 シートレポート出力モジュール (既定)
│       └── OpenXmlReport.psm1           # OpenXML フォールバック出力モジュール
├── scripts/
│   ├── ecs/
│   │   ├── Capture-EcsHeapDump.ps1      # Windows 11 から ECS Exec でダンプ取得＆S3 回収する補助スクリプト
│   │   └── capture_in_container.sh      # ECS コンテナ内で直接実行できる bash ダンプ取得ヘルパー
│   └── test/
│       ├── Generate-SampleData.ps1      # Windows 11 用サンプルデータ生成＆動作確認スクリプト (JDK 不要でも動作)
│       ├── LeakSimulator.java           # OpenJDK 21 実機シミュレータ (JBoss WAR 各種リーク再現)
│       ├── sim_src/                     # シミュレータ用模擬 JBoss Modules / Undertow / WAR クラス群
│       └── Run-Verification.sh          # Linux/CI 向け OpenJDK 21 + C# 5.0 + XLSX 整合性検証スクリプト
└── tests/
    └── HeapDumpTool.Tests.ps1           # Windows PowerShell 5.1 向け統合テストスイート
```

---

## クイックスタート (Windows 11 / PowerShell 5.1)

> **重要:** 500MB〜4GB の HPROF 解析には **64bit 版 Windows PowerShell 5.1** (`C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe`) を使用してください（`(x86)` 版は不可）。

### 1. まずサンプルデータで動作確認する（JDK 不要）

リポジトリ直下で PowerShell 5.1 を開き、以下を実行します（初回のみ ExecutionPolicy バイパス可）:

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\test\Generate-SampleData.ps1 -RunAnalysis -OpenReport
```

- `.\sample-data\` に Before / During / After の HPROF およびヒストグラムが生成され、
- `.\output\Sample_HeapLeakReport.xlsx` が Excel COM で出力されて開きます。
- 自動テストを実行する場合:

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\HeapDumpTool.Tests.ps1
```

### 2. 実務の性能試験ダンプを分析する

#### パターン A: フォルダ自動認識（推奨）

ファイル名に `before` / `during` / `after`（または `pre` / `peak` / `post` 等）を含めて 1 フォルダに配置し、実行します:

```powershell
.\Analyze-HeapDumps.ps1 `
    -InputDir "C:\perf-tests\20261214_run01" `
    -AppPackagePrefixes "com.mycompany.order.","jp.co.mycompany." `
    -OutputPath "C:\perf-tests\Report_20261214_run01.xlsx" `
    -ExportJsonSummary `
    -OpenReport
```

#### パターン B: フェーズごとにファイルを明示指定

```powershell
.\Analyze-HeapDumps.ps1 `
    -BeforeFiles ".\01_before.hprof.gz", ".\01_before_histo.txt" `
    -DuringFiles ".\02_during_10min_histo.txt", ".\03_during_30min_histo.txt", ".\03_during.hprof.gz" `
    -AfterFiles  ".\04_after_postgc.hprof.gz", ".\04_after_histo.txt" `
    -AppPackagePrefixes "com.mycompany." `
    -OutputPath ".\output\PerfReport.xlsx"
```

#### パターン C: 設定ファイル / マニフェスト JSON 利用

`config\analysis-config.sample.json` をコピーしてプロジェクト固有パッケージ等を編集し、`-ConfigPath` で指定できます。

```powershell
.\Analyze-HeapDumps.ps1 -InputDir ".\dumps" -ConfigPath ".\config\my-project.json"
```

---

## AWS ECS Exec でのダンプ取得フロー (性能試験 前・中・後)

同梱の `scripts\ecs\Capture-EcsHeapDump.ps1` を使うと、JBoss EAP 8.1.9 の JVM PID 自動検出・ディスク空き容量チェック・`gzip -1` 圧縮・S3 経由回収を定型化できます。

```powershell
# 1) 試験前 (ベースライン): ヒストグラム + HPROF 取得
.\scripts\ecs\Capture-EcsHeapDump.ps1 `
    -Cluster my-ecs-cluster -Service my-jboss-svc -Container jboss-app `
    -Phase Before -Action Both `
    -S3Bucket my-perf-dumps -S3Prefix run20261214 `
    -LocalOutputDir .\dumps\run20261214

# 2) 試験中 (5〜10分おきに複数回): 低負荷な GC.class_histogram のみ取得 (S3 不要)
.\scripts\ecs\Capture-EcsHeapDump.ps1 `
    -Cluster my-ecs-cluster -Service my-jboss-svc -Container jboss-app `
    -Phase During -Action Histogram -Label "t10m" `
    -LocalOutputDir .\dumps\run20261214

# 3) 試験中 (ピーク時): 必要に応じて HPROF も取得
.\scripts\ecs\Capture-EcsHeapDump.ps1 `
    -Cluster my-ecs-cluster -Service my-jboss-svc -Container jboss-app `
    -Phase During -Action Both -Label "peak" `
    -S3Bucket my-perf-dumps -S3Prefix run20261214 `
    -LocalOutputDir .\dumps\run20261214

# 4) 試験後 (負荷停止・クールダウン後): Full GC 実行後にヒストグラム + HPROF 取得
.\scripts\ecs\Capture-EcsHeapDump.ps1 `
    -Cluster my-ecs-cluster -Service my-jboss-svc -Container jboss-app `
    -Phase After -Action Both -RunGcBeforeDump `
    -S3Bucket my-perf-dumps -S3Prefix run20261214 `
    -LocalOutputDir .\dumps\run20261214

# 5) まとめて Excel レポート出力
.\Analyze-HeapDumps.ps1 -InputDir .\dumps\run20261214 -AppPackagePrefixes "com.mycompany." -OpenReport
```

コンテナ内シェルへ直接 `ecs exec` して取得する場合は `scripts/ecs/capture_in_container.sh` を利用してください。

---

## 出力 Excel レポートの構成 (全 9 シート)

| # | シート名 | 内容・リーク特定での見方 |
|---|---|---|
| 1 | `01_エグゼクティブサマリー` | 総合判定・総ヒープ純増・試験後残存率・WAR 領域純増の KPI カード、最優先原因候補と推奨対策一覧、ヒープ推移グラフ＆容疑クラス TOP10 グラフ |
| 2 | `02_リーク容疑ランキング` | リークスコア (0-100) 順にランク付け。WAR/APP クラス、Before/Peak/After、純増、残存率、Retained Size、推定保持元 (Holder)、GC Root 最短経路を一望 |
| 3 | `03_ヒストグラム時系列推移` | 全スナップショット横並び比較表。Before→During、During→After、Before→After 差分と残存率・単調増加率をデータバー付きで表示 |
| 4 | `04_HPROF_Dominator分析` | Dominator Tree に基づく Retained Size 上位オブジェクト、**蓄積点 (Accumulation Point)**、支配子クラス構成、Java フィールド名付き GC Root 最短経路 |
| 5 | `05_WAR_ClassLoader分析` | JBoss EAP 8.1.9 `ModuleClassLoader` 一覧（同一 WAR 重複リーク検出）、レイヤー別内訳、パッケージ別占有 TOP |
| 6 | `06_Static保持_コレクション分析` | WAR/APP の Static フィールド保持 TOP、および肥大化した `HashMap` / `ConcurrentHashMap` / `ArrayList` 等の要素数・容量・空きスロット率・格納型・保持元経路 |
| 7 | `07_JBoss_WAR特化診断` | Undertow ワーカースレッド (`default task-*`) 上の ThreadLocal 残存、HTTP Session、Weld CDI、Hibernate JPA、JDBC/JCA、ECS OOMKill 要因の `DirectByteBuffer` オフヒープ診断 |
| 8 | `08_スナップショット比較一覧` | 入力ファイル一覧・サイズ・日時・総オブジェクト数・解析モード・所要時間（性能試験エビデンス監査ログ） |
| 9 | `09_分析ガイド・凡例` | Shallow/Retained Size・残存率・JBoss EAP 8.1.9 / ECS OOMKill 調査プレイブック |

---

## 主な CLI オプション (`Analyze-HeapDumps.ps1`)

| パラメータ | 既定値 | 説明 |
|---|---|---|
| `-InputDir` | — | ダンプ・ヒストグラム格納ディレクトリ（自動探索） |
| `-BeforeFiles` / `-DuringFiles` / `-AfterFiles` | — | 各フェーズのファイルを明示指定 |
| `-ManifestPath` | — | 順序・フェーズ・日時を明示する JSON マニフェスト |
| `-AppPackagePrefixes` | 設定 JSON 準拠 | 対象 WAR アプリのパッケージプレフィックス配列 |
| `-AnalysisMode` | `Auto` | `Auto` / `Full` / `Pruned` / `Streaming` |
| `-MaxGraphObjects` | `22000000` | Dominator Tree フル構築の上限オブジェクト数 (RAM 32GB 機なら `35000000` 等へ拡張可) |
| `-ExcelEngine` | `Com` | `Com` (Microsoft Excel COM) / `Auto` (COM→OpenXml 自動切替) / `OpenXml` (Excel 不要) |
| `-OutputPath` | `.\output\HeapLeakReport_<日時>.xlsx` | 出力 Excel パス |
| `-ExportJsonSummary` | `false` | CI/自動連携向けに `.summary.json` も出力 |
| `-OpenReport` | `false` | 生成後に Excel を自動起動 |

---

## 大規模 HPROF (2GB〜4GB) 実行時のヒント＆トラブルシューティング

- **メモリ不足 (OutOfMemoryException) が出る場合:**
  - 64bit PowerShell で実行しているか確認 (`[Environment]::Is64BitProcess` が `True`)。
  - `-AnalysisMode Pruned`（葉配列を親へ集約）または `-MaxGraphObjects 15000000` を指定してください。4GB 超または RAM 8GB 端末では `-AnalysisMode Streaming` を使用できます。
- **Excel COM 起動エラー / Office 未導入端末で実行したい場合:**
  - `-ExcelEngine OpenXml` または `-ExcelEngine Auto` を指定してください。Excel なしで同一構成の 9 シート `.xlsx`（グラフ付き）が生成されます。
- **日本語文字化けやスクリプト構文エラーを防ぐために:**
  - 本リポジトリ内の全 `.ps1` / `.psm1` ファイルは Windows PowerShell 5.1 向けに **UTF-8 (BOM 付き) + CRLF** で保存されています。編集時も UTF-8 BOM を維持してください。
- **ECS コンテナ内で `GC.heap_dump` 実行時の注意点:**
  - `GC.heap_dump` はヒープ使用量と同程度のディスク空き容量を一時消費し、数秒〜数十秒の STW が発生します。本番トラフィックのない性能試験環境・またはターゲットグループから切り離したタスクで実行し、`ephemeralStorage` の余裕を確保してください。
