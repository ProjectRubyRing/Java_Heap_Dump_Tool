# Java Heap Dump & Leak Analysis Tool (OpenJDK 21 / JBoss EAP 8.1.9 / AWS ECS)

AWS ECS コンテナ上の **OpenJDK 21 + JBoss EAP 8.1.9** にデプロイされた **WAR アプリケーション** を対象に、性能試験の **試験前 (Before)・試験中 (During)・試験後 (After)** に `ecs exec` 経由で取得した以下のファイルを分析し、**メモリリークの調査候補をクラス、static フィールド、コレクション、ThreadLocal、ClassLoader、GC Root 経路から絞り込む Excel レポート (`.xlsx`)** を自動生成するツールです。

- `jcmd <pid> GC.heap_dump` 出力ファイル (`.hprof` / `.hprof.gz`)
- `jcmd <pid> GC.class_histogram` リダイレクト出力ファイル (`.txt` / `.txt.gz` — PowerShell 5.1 の `>` リダイレクトによる UTF-16LE 出力や ECS Exec バナー・ANSI コード混入にも対応)

**Windows 11 標準の Windows PowerShell 5.1 + Microsoft Excel (COM)** でそのまま動作し、Eclipse MAT・JDK・Python 等の外部ツールを Windows PC に追加インストールする必要はありません。

---

## 主な特徴

1. **PowerShell 5.1 × 内蔵 C# 5.0 高速解析エンジン (500MB〜4GB HPROF 対応)**
   - Windows 11 標準の `.NET Framework 4.x` (`Add-Type`) でコアエンジンを JIT コンパイル＋SHA-256 キャッシュ。PowerShell 7 でも最適化 (`/optimize+`) を有効にしてコンパイルします（指定しないと JIT 最適化が無効になり、解析時間が約 2.5 倍になるため）。ソースの更新で不要になった古いキャッシュ DLL は自動で削除します。
   - **ページ分割配列 (`PagedArray`)** により .NET Framework の単一配列 2GB 制限を回避。
   - 複数の HPROF は、空き物理メモリに収まる件数まで**同時に解析**します。件数はコンソールに表示します。空きメモリが足りないときは、従来と同じく 1 件ずつ解析します。どちらでも結果は同じです。
   - ヒープ規模に応じた自動最適化モード:
     - `Full-Graph`: 全オブジェクトを対象に **非再帰 Lengauer-Tarjan Dominator Tree** を構築し、強参照グラフに基づいて **Retained Size** と **GC Root 最短経路 (Java フィールド名付き)** を算出。弱・ソフト・ファントム参照の `Reference.referent` は強参照経路に含めません。
     - GC Root 最短経路は、すべての GC Root からの幅優先探索を 1 回だけ行って求めます。インスタンスが数十万件あるクラスを経由する経路でも探索が打ち切られず、到達可能なオブジェクトには必ず経路を表示します。Java フレームのローカル変数がルートの場合は、スタック先頭ではなく該当フレームのメソッドと行番号を表示します。`report.maxGcRootPathDepth`（既定 25）を超える経路は、途中を `...(N 段省略)...` として GC Root 側と対象側を残します。
     - `Pruned-Leaf-Graph` (自動切替): オブジェクト数が上限を超える大規模 HPROF (目安 2GB〜4GB) 向け。`byte[]` などのプリミティブ配列はほかのオブジェクトを参照しないため、グラフには入れず、保持元だけを記録してメモリを節約します。保持量・GC Root 経路などの結果は `Full-Graph` と同じです。
     - `Streaming`: 超大規模ヒープ向けにクラス集計・WAR 帰属・Static 保持・肥大化コレクション（要素数・容量・空きスロット率）・ThreadLocal 診断を省メモリ実行。到達可能性、Retained Size、GC Root 経路は算出しません。シート 04～07 では未計測の項目を説明文または `N/A` で示します。
   - `.hprof.gz` / `.txt.gz` を一時展開せずに透過デコード（HPROF の展開は解析と並行して別スレッドで進めます）。

2. **試験前・中・後の時系列比較＆リークスコア判定 (0〜100 点)**
   - HPROF 複数時点、ヒストグラム複数時点、または **ヒストグラム多点＋HPROF 数点のハイブリッド入力** に対応。
   - **試験前 (Before)・試験後 (After) の 2 ファイルだけ** でも「2時点比較モード」で分析できます（[後述](#2ファイル-before--after-だけで分析する)）。
   - **ファイル名に `before` または `after` と日時が入った同じ形式の3件**は、[日時順の3点比較](#ファイル名の日時順で3点の推移を確認する)ができます。中間ファイルを `during` に変更する必要はありません。
   - **試験後残存率 (`Unreclaimed Ratio = (After - Before) / (During Peak - Before)`、算出値は 0.0〜2.0 にクランプ)** と **単調増加率** を使い、一時的な増加と継続的な増加を見分ける手掛かりを示します。During Peak が Before 以下で分母が成立しない場合や、対象クラスに During データがない場合は算出不能として **N/A** 表示になります（擬似的な 100% は出しません）。
   - 時系列の **試験後所見・Retained Size・GC Root 経路には After の HPROF** を使用します。Before / During しかない場合は履歴として監査表に残し、試験後の保持量は Excel で `N/A`、JSON で `null` になります。保持量の差分には比較可能な Before と After のグラフが必要です。
   - ヒストグラムの Total 行の欠落・合計不一致・不正なクラス行・見出しの重複を検出すると解析を中止します。件数とバイト数は桁区切りなし、または 3 桁ごとにコンマで区切った整数を受け付けます。入力を再取得してから比較してください。欠けた行を「インスタンス 0」として採点しません。
   - ラムダ式などのクラス名に付く一時的なアドレス（`/0x…`、`+0x…` など）は、HPROF とヒストグラムの照合前に除去します。クラス別の保持量では、同名の別クラスが同じオブジェクトを保持していても、その容量を一度だけ数えます。

3. **JBoss EAP 8.1.9 / WAR 特化診断**
   - `org.jboss.modules.ModuleClassLoader` (`module.name = deployment.<app>.war`) から **デプロイ済み WAR とそのクラスを自動判別**。文字列の多い大規模ヒープで名前解決用キャッシュが上限に達し、モジュール名を取得できなかった場合は、不足している文字列だけを HPROF から読み直して判別します（読み直しは必要なときだけ実行）。
   - 同一 WAR の重複 `ModuleClassLoader` 検出 (**再デプロイ時の ClassLoader リーク**)。
   - WAR/APP の **Static フィールド保持**、**肥大化コレクション** (`HashMap` / `ConcurrentHashMap` / `ArrayList` 等の要素数・空きスロット率・格納サンプル型・保持元)。
   - JBoss Undertow ワーカースレッド (`default task-*` 等) 上の **`ThreadLocal.remove()` 漏れ**。
   - **HTTP セッション**（Undertow の `io.undertow.server.session.*SessionImpl*`、WildFly / JBoss EAP の分散セッション `org.wildfly.clustering.*.session.*Session`）、**Weld CDI スコープ**、**Hibernate/JPA `PersistenceContext`**、**JDBC/IronJacamar リソース**、**ECS OOMKill 要因となる `DirectByteBuffer` オフヒープ容量** を自動診断。

4. **9シート構成・グラフ付き Excel レポート出力（モノトーン）**
   - シート名はすべて `番号_名称` に統一しています。番号はシートの種類ごとに固定で、任意のシート（10〜14）を出力しない場合も詰めません。「シート 08」は、どのレポートでも同じシートです。
   - 配色はグレーの濃淡だけです。リスクや変化は色だけに頼らず、文字・太字・線種・マーカーでも区別するため、白黒で印刷しても読めます。GUI ダイアログも同じ配色です。
   - グラフ、データバー、ウィンドウ枠の固定、オートフィルタ、印刷設定（印刷範囲・見出し行の繰り返し・ページ番号・グラフや図の途中で切れない改ページ）が付きます。
   - レポートの内容は内蔵の C# (OpenXML) エンジンが作ります。既定の **`-ExcelEngine Com`** は、そのブックを Microsoft Excel で開いて保存します。`-ExcelEngine OpenXml` は Excel なしで直接保存します。**どちらを選んでも、値・書式・グラフは同じ**です。

5. **Eclipse MAT・jhat の図解と、容疑対象の前後比較図**
   - MAT または jhat を指定すると、それぞれの結果を図で示すシートと、**容疑対象に何が入っているかを試験前後で並べた図**を追加します（[図の読み方](#mat--jhat-の図解と容疑対象の前後比較)）。
   - MAT と Java 8 のパスは、一度保存すれば次回から指定不要です（[初期設定](#eclipse-mat-と-java-8-のパスを初期設定に保存する)）。

---

## ディレクトリ構成

```text
Java_Heap_Dump_Tool/
├── Analyze-HeapDumps.bat                # ダブルクリック起動用ランチャー (64bit PS 5.1 / GUI 実行設定ダイアログ起動)
├── Analyze-HeapDumps.ps1                # メイン CLI エントリポイント (Windows 11 / PowerShell 5.1)
├── config/
│   ├── analysis-config.sample.json      # 対象パッケージ・フェーズ正規表現・閾値・出力設定
│   └── tool-paths.json                  # この PC の Eclipse MAT・Java 8 のパス (ダイアログで保存すると作成。Git 管理外)
├── src/
│   ├── core/
│   │   ├── HeapDumpEngine.cs            # C# 5.0 HPROF バイナリ解析・Dominator Tree・GC Root BFS・JBoss/WAR 診断
│   │   ├── LeafArrays.cs                # Pruned モードのプリミティブ配列の表と、保持元の特定
│   │   ├── HprofBatch.cs                # 空きメモリに合わせた複数 HPROF の同時解析
│   │   ├── HistogramParser.cs           # C# 5.0 GC.class_histogram 解析・時系列比較・リークスコアリング
│   │   ├── JhatComparison.cs            # jhat 集計の検証、クラス別差分
│   │   ├── EclipseMatParser.cs          # Eclipse MAT のレポート ZIP 解析
│   │   ├── EclipseMatSuspectDetails.cs  # MAT の容疑ページから GC Root までの経路・たまっているクラス・保持元を取得
│   │   ├── HeapObjectReader.cs          # HPROF 内のオブジェクトを ID で読み出す索引
│   │   ├── HeapContentInspector.cs      # コレクションの中身・フィールド値の読み取りと伏せ字
│   │   ├── SuspectDeepDive.cs           # 容疑対象の選定と、前後の中身の照合
│   │   ├── ReportDesign.cs              # シート名・配色・セル書式の定義 (全シート共通)
│   │   ├── OpenXmlWorkbookWriter.cs     # C# 5.0 純粋 .NET OpenXML (.xlsx) 出力エンジン
│   │   ├── OpenXmlDrawing.cs            # グラフと図形 (箱・矢印・文字) の OpenXML 出力
│   │   ├── OpenXmlReportBuilder.cs      # レポートの作成 (-ExcelEngine によらず共通)
│   │   ├── FigureReportBuilder.cs       # 図解シートの追加
│   │   ├── FigureSheet.cs               # 図解シート共通のレイアウト・グラフ
│   │   ├── MatFigureSheet.cs            # 12_Eclipse_MAT図解 シート
│   │   ├── JhatFigureSheet.cs           # 13_Java8_jhat図解 シート
│   │   └── SuspectFigureSheet.cs        # 14_容疑対象_前後比較図 シート
│   ├── java/
│   │   └── QueryListener.java           # jhat の解析モデルから HTTP を介さず集計値を出力
│   └── powershell/
│       ├── EngineLoader.psm1            # Add-Type コンパイル & SHA-256 DLL キャッシュローダー
│       ├── SnapshotFileName.ps1         # 通常ファイル・ZIP 共通のフェーズ判定と日時の読み取り
│       ├── InputDiscovery.psm1          # フォルダ自動探索・フェーズ推定・タイムスタンプ整列
│       ├── ZipInputDiscovery.psm1       # ZIP 内ダンプ自動認識・Windows Forms 選択ダイアログ・一時展開
│       ├── LauncherDialog.psm1          # 全 CLI 機能を選択・起動できる Windows Forms 実行設定ランチャーダイアログ
│       ├── DialogStyle.ps1              # 2 つのダイアログに共通の配色と状態表示
│       ├── ToolPathSettings.psm1        # Eclipse MAT・Java 8 のパス (初期設定) の保存と読み込み
│       ├── HprofComparison.ps1          # 補助解析用の HPROF 選択・gzip 展開
│       ├── Java8JhatRunner.psm1         # JDK 8 の検出、jhat の実行、一時ファイルの削除
│       ├── EclipseMatRunner.psm1        # Eclipse MAT の実行とレポート収集
│       ├── SuspectDeepDive.psm1         # 容疑対象の前後比較の実行、gzip 展開、一時ファイルの削除
│       ├── ExcelComReport.psm1          # レポートを Microsoft Excel (COM) で開いて保存 (既定)
│       └── OpenXmlReport.psm1           # レポートを Excel なしで保存
├── scripts/
│   ├── ecs/
│   │   ├── Capture-EcsHeapDump.ps1      # Windows 11 から ECS Exec でダンプ取得＆S3 回収する補助スクリプト
│   │   └── capture_in_container.sh      # ECS コンテナ内で直接実行できる POSIX sh ダンプ取得ヘルパー
│   └── test/
│       ├── Generate-SampleData.ps1      # Windows 11 用サンプルデータ生成＆動作確認スクリプト (JDK 不要でも動作)
│       ├── LeakSimulator.java           # OpenJDK 21 実機シミュレータ (JBoss WAR 各種リーク再現)
│       ├── sim_src/                     # シミュレータ用模擬 JBoss Modules / Undertow / WAR クラス群
│       └── Run-Verification.sh          # Linux/CI 向け OpenJDK 21 + C# 5.0 + XLSX 整合性検証スクリプト
└── tests/
    ├── HeapDumpTool.Tests.ps1           # Windows PowerShell 5.1 向け統合テストスイート (Excel COM 含む)
    ├── Chronology.Tests.ps1             # 同一フェーズの日時順と採取時刻の整合性・3時点比較テスト
    ├── RootPathAndNames.Tests.ps1       # GC Root 最短経路・保持元・WAR 名の解決・並び順・エンジンのコンパイル設定 (JDK・Excel 不要)
    ├── ObjectGraphScale.Tests.ps1       # 乱数で作った参照グラフの保持量を総当たりの計算と照合、Full / Pruned モードの一致、複数ダンプの同時解析 (JDK・Excel 不要)
    ├── TwoFileComparison.Tests.ps1      # 2ファイル (Before / After) 比較モードの回帰テスト (JDK・Excel 不要)
    ├── CollectionDiagnostics.Tests.ps1  # 肥大化コレクションの要素数・容量・N/A 表示・候補上限の回帰テスト (JDK・Excel 不要)
    ├── GraphRetention.Tests.ps1         # 強参照グラフ・弱参照除外・共有配列の保持量 (Full / Pruned モードの一致) の検証
    ├── LeakEvidence.Tests.ps1           # フェーズ不一致 HPROF・不完全ヒストグラム・採点根拠の検証
    ├── HprofIntegrity.Tests.ps1         # HPROF 破損検出・gzip CRC/サイズ検証・レコード境界チェック
    ├── MixedShallowSource.Tests.ps1     # HPROF とヒストグラム混在時の比較可否・REFERENCE_ONLY 判定
    ├── ReportBoundaries.Tests.ps1       # レポートの境界値・数値の書式・保存中のファイル保護
    ├── ZipInputDiscovery.Tests.ps1      # ZIP 自動認識・選択ダイアログ・E2E 検証テスト (JDK・Excel 不要)
    ├── EclipseMat.Tests.ps1             # Eclipse MAT の2時点・3時点比較およびパース検証
    ├── Java8Jhat.Tests.ps1              # jhat の集計・警告・実行・Excel 出力の確認
    ├── SuspectFigures.Tests.ps1         # 図解、前後比較、伏せ字、全シートの名前・配色・印刷範囲、Excel で保存した結果との一致 (JDK・MAT・Excel 不要)
    ├── java/HeldCollections.java        # 実 JVM の各種コレクションを照合するためのダンプ生成 (-JavaHome 指定時)
    ├── CaptureCommand.Tests.ps1         # ECS 取得コマンドの構築・失敗処理の検証
    ├── ToolPathSettings.Tests.ps1       # Eclipse MAT・Java 8 のパスの保存、ダイアログへの反映、引数を省略した実行の検証 (MAT・JDK・Excel 不要)
    └── LauncherDialog.Tests.ps1         # .bat 起動・GUI 実行設定ランチャーダイアログ検証テスト (JDK・Excel 不要)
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
- `.\output\Sample_HeapLeakReport.xlsx` が出力され、Excel で開きます。
- 自動テストを実行する場合:

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\HeapDumpTool.Tests.ps1
powershell -ExecutionPolicy Bypass -File .\tests\TwoFileComparison.Tests.ps1   # 2ファイル (Before / After) 比較モード
powershell -ExecutionPolicy Bypass -File .\tests\ZipInputDiscovery.Tests.ps1   # ZIP 自動認識・選択ダイアログ
powershell -ExecutionPolicy Bypass -File .\tests\LauncherDialog.Tests.ps1      # .bat 起動・GUI 実行設定ダイアログ
powershell -ExecutionPolicy Bypass -File .\tests\ToolPathSettings.Tests.ps1    # Eclipse MAT・Java 8 のパスの初期設定
powershell -ExecutionPolicy Bypass -File .\tests\LeakEvidence.Tests.ps1        # フェーズが異なるHPROF・不完全な入力を誤判定しない
powershell -ExecutionPolicy Bypass -File .\tests\GraphRetention.Tests.ps1      # 強参照と共有配列の保持量を確認
powershell -ExecutionPolicy Bypass -File .\tests\CollectionDiagnostics.Tests.ps1 # 肥大化コレクションの要素数・容量・N/A 表示を確認
powershell -ExecutionPolicy Bypass -File .\tests\RootPathAndNames.Tests.ps1    # GC Root 最短経路・保持元・WAR 名の解決を確認
powershell -ExecutionPolicy Bypass -File .\tests\ObjectGraphScale.Tests.ps1    # 保持量の計算と複数ダンプの同時解析を確認
powershell -ExecutionPolicy Bypass -File .\tests\CaptureCommand.Tests.ps1      # ECS取得コマンドの構築と失敗処理をAWS接続なしで確認
powershell -ExecutionPolicy Bypass -File .\tests\SuspectFigures.Tests.ps1      # MAT・jhat の図解と容疑対象の前後比較を確認
```

### 2. GUI ダイアログから起動して分析する（ダブルクリックで実行）

エクスプローラーで **`Analyze-HeapDumps.bat`** をダブルクリックすると、自動的に **64bit 版 Windows PowerShell 5.1** (`-ExecutionPolicy Bypass -STA`) で実行設定ダイアログが起動します。

- **入力ソース選択タブ**:
  - **ZIP アーカイブ (`-ZipPath` / `-NoDialog`)**: ZIP を選択し、実行後に ZIP 内対象選択ダイアログで Before/After や HPROF/Histogram を絞り込み（または `-NoDialog` で自動選択）
  - **フォルダ自動認識 (`-InputDir` / `-Recurse`)**: ダンプ格納フォルダを指定して自動探索
  - **フェーズ別ファイル指定 (`-BeforeFiles` / `-DuringFiles` / `-AfterFiles`)**: 各フェーズのファイルを複数指定（Before/After の2ファイル比較にも対応）
  - **マニフェスト JSON (`-ManifestPath`)**: JSON マニフェストを指定
- **解析オプション**: `-AppPackagePrefixes`、`-ConfigPath`、`-AnalysisMode`、`-MaxGraphObjects`、`-Java8Path`、`-EclipseMatPath`、`-ForceRecompile`。MAT と Java 8 のパスは「保存」を押すと、次回から自動で入力されます（[初期設定](#eclipse-mat-と-java-8-のパスを初期設定に保存する)）
- **レポート出力オプション**: `-OutputPath`、`-ExcelEngine`、`-OpenReport`、`-ExportJsonSummary`、`-NoCharts`
- **実行コマンドプレビュー**: 選択内容に対応する PowerShell コマンドラインをリアルタイム表示＆クリップボードへコピー可能
- **「解析実行」ボタン (処理開始)**: ダイアログ下部に常時表示される黒いボタンです。クリックすると入力内容を検証し、問題がなければそのまま解析を開始します。入力が不足している場合は、ステータス欄に `⚠` と不足内容を表示し、ダイアログは開いたままにします。ZIP 内対象選択ダイアログの「解析開始」ボタンも同じ動作で、未選択のままクリックしても閉じずに注意を表示します。
- **ドラッグ＆ドロップ対応**: ZIP ファイル・フォルダ・マニフェスト JSON・ダンプファイルを `Analyze-HeapDumps.bat` へドラッグ＆ドロップすると、該当タブにパスが入力された状態でダイアログが開きます。
- **CLI 引数パススルー**: `Analyze-HeapDumps.bat -InputDir .\dumps -ExcelEngine Auto` のようにオプション付きで呼び出した場合は、ダイアログを開かずそのまま `Analyze-HeapDumps.ps1` をバッチ実行します。

### 3. CLI から実務の性能試験ダンプを分析する

入力・出力に指定した相対パスは、PowerShell の現在のディレクトリを基準に解決します。マニフェスト内の相対パスは、その JSON ファイルがあるディレクトリを基準にします。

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

通常の Before と After の比較では、HPROF のヘッダーまたはヒストグラムの `timestampUtc` で採取時刻を照合します。Before が After より新しいか同時刻なら停止し、範囲外の During はピーク集計から除外します。**Before 同士・After 同士の 2 件**には、下記のファイル名の日時による判定を適用します。

メタ情報がなくても、Before / After を指定すれば同種ファイル同士を比較できます。ヒストグラムに別ファイルの HPROF の構造診断を追加するときだけ、同じタスク・JVM・試験で採取したことを確認し、両エントリーに同じ任意の `captureGroup`（文字列）と採取UTCを指定してください。同じフェーズで採取時刻が5分以内のものに限ります。未照合の HPROF はヒストグラムの Retained Size・GC Root の根拠に使用しません。


`config\analysis-config.sample.json` をコピーしてプロジェクト固有パッケージ等を編集し、`-ConfigPath` で指定できます。`analysis.mode`・`report.excelEngine`・`report.suspectValueDisplay` に選択肢以外の値を書いた場合は、解析を始める前にエラーで停止します。

```powershell
.\Analyze-HeapDumps.ps1 -InputDir ".\dumps" -ConfigPath ".\config\my-project.json"
```

#### パターン D: ZIP アーカイブからダイアログで解析対象を選択する

試験前後のダンプやヒストグラムをまとめた ZIP ファイルを指定すると、ZIP 内の以下の命名規則のファイルを自動認識し、Windows Forms ダイアログのチェックボックスから解析対象（Before/After の HPROF のみ・Histogram のみ・両方など）を選択して解析できます。

- `heap_before_<YYYYMMDD_HHMMSS>.hprof`（`.hprof.gz` 可）
- `heap_during_<YYYYMMDD_HHMMSS>.hprof`（`.hprof.gz` 可、`before` / `after` と同一フォルダまたは同一 `perf/` 配下にある場合に併せて認識）
- `heap_after_<YYYYMMDD_HHMMSS>.hprof`（`.hprof.gz` 可）
- `heap_histogram_before_<YYYYMMDD_HHMMSS>.txt`（`.txt.gz` 可）
- `heap_histogram_during_<YYYYMMDD_HHMMSS>.txt`（`.txt.gz` 可）
- `heap_histogram_after_<YYYYMMDD_HHMMSS>.txt`（`.txt.gz` 可）

`after_20261215_110000.txt` や `during_20261215_103000.txt` のように、`histo` がなくても `before` / `during` / `after` と日時を含むヒストグラムは候補に含めます（`.txt`、`.txt.gz`、`.histo`、`.log`）。選択したファイルは展開後に内容を検査します。通常のログも同じ命名規則を使っている場合は、選択画面か `-ZipEntryPaths` で対象を絞ってください。

**対応する ZIP 内フォルダ構成**

- 原則として取得元フォルダごとに分析します。同じ形式の Before 同士または After 同士の 2 件と、日時付きの Before / After 3 件は、別フォルダ間の参考比較もできます。ZIP と外部ファイルは混在できません。

- perf/ がある ZIP では、入れ子 ZIP も含め、最寄りの perf/ 単位で配下の対象をグループ化します。以下は perf/ がない場合のフォールバックです。

- ファイル名と親フォルダ名のどちらからも Before / During / After を判定できないファイルは、`-InputDir` で指定したフォルダ内のファイルと同じく、採取日時の順から推定します（After に固定しません）。`perf` フォルダ（`run01/perf/` や `perf_run01/` などのフォルダ名に含まれる `perf`）は採取単位のフォルダとして扱い、During の根拠にしません。ファイル名の `perf`・`peak` などや、`during/` などの他のフォルダ名は従来どおり使います。
- 入れ子 ZIP から複数のファイルを選んだ場合も、入れ子 ZIP の一時コピーは 1 回だけ作成して使い回します。

- `.hprof` ファイルが見つかったフォルダを起点に、同じフォルダ内の `heap_histogram_*.txt` を検出（例: `run01/heap_before_*.hprof` と `run01/heap_histogram_before_*.txt`）
- `hprof` サブフォルダが見つかった親フォルダを起点に、同じ親フォルダ内（および `hprof/` 内）の `heap_histogram_*.txt` を検出（例: `run01/hprof/heap_before_*.hprof` と `run01/heap_histogram_before_*.txt`）

```powershell
# ZIP ファイルを直接指定して解析対象選択ダイアログを表示
.\Analyze-HeapDumps.ps1 -ZipPath "C:\perf-tests\dumps_20261215.zip" -AppPackagePrefixes "com.mycompany." -OpenReport

# 引数なし (または -Interactive) で GUI 実行設定ダイアログを起動
.\Analyze-HeapDumps.ps1
.\Analyze-HeapDumps.ps1 -Interactive -AppPackagePrefixes "com.mycompany." -OpenReport

# バッチ実行 (ダイアログを出さず先頭フォルダの全対象ファイルを自動選択)
.\Analyze-HeapDumps.ps1 -ZipPath "C:\perf-tests\dumps_20261215.zip" -NoDialog -ExcelEngine OpenXml
```

選択したファイルのみ一時フォルダへ展開して解析し、処理終了時（エラー時を含む）に一時ファイルは自動削除されます。

---

## ファイル名の日時順で3点の推移を確認する

**同じ形式の3ファイル**にそれぞれ `before` または `after` と日時が含まれていれば、ファイル名の日時が古い順に **Before（初回）→ During（中間）→ After（最終）** として比較します。大文字・小文字の違い、指定順、ファイルの更新日時は問いません。3件とも同じラベルでも、両方のラベルが混在していても使えます。During は2回目の計測です。負荷のピークに採取したとは限りません。

例えば、次の3件を同じフォルダに入れて実行します。日時は同じ時刻基準でそろえてください。ツールはファイル名の日時を UTC として扱います。

| ファイル名 | 比較上の役割 | 総ヒープの例 | 直前からの増減 |
|---|---|---:|---:|
| `heap_after_20261214_235000.hprof` | Before（初回） | 10 MB | — |
| `heap_before_20261215_001000.hprof` | During（中間） | 16 MB | +6 MB |
| `heap_after_20261215_003000.hprof.gz` | After（最終） | 12 MB | −4 MB |

この例では、最終時点で初回より 2 MB 増えています。残存率は（12 − 10）÷（16 − 10）で約 33.3% です。

```powershell
# フォルダ内の3件を自動判定
.\Analyze-HeapDumps.ps1 -InputDir .\dumps\run01 -ExcelEngine OpenXml -ExportJsonSummary

# 同じ3件を個別に選ぶ場合（PowerShell から実行）
.\Analyze-HeapDumps.ps1 `
    -BeforeFiles .\dumps\run01\heap_before_20261215_001000.hprof `
    -AfterFiles .\dumps\run01\heap_after_20261215_003000.hprof.gz,.\dumps\run01\heap_after_20261214_235000.hprof `
    -ExcelEngine OpenXml -ExportJsonSummary
```

- HPROF 3件またはヒストグラム3件を選びます。GUI の同じ欄（または Before / After 欄）に3件追加する方法、対象の3件を入れた `-InputDir`、マニフェスト、ZIP 選択にも対応します。GUI ランチャーや ZIP 選択画面でも、条件を満たす3件を選択するとステータス欄に `3時点比較 (ファイル名の日時順)` と表示されます。2件の比較や、HPROF とヒストグラムを併用した2時点の比較は従来どおりです。
- 日時書式は下記の2件比較と共通です（`20261214_103045`、`2026-12-14_10-30-45`、`2026-12-14 10-30-45`、`20261214T103045`、秒省略の `20261214_1030` 等）。日時の一部が欠けている場合、不正な日時や同時刻がある場合、指定された `captureGroup` が異なる場合は中止します。採取時刻との順序の食い違いは全件分を警告し、ファイル名の日時を優先します。3件とも日時のない場合は従来のフェーズ判定を使います。
- Excel のシート 01 に総ヒープの推移と区間ごとの増減、03 にクラスごとの計測値と差分、08 に元ファイル名と時刻の出典を表示します。シート 03 は初回・中間・最終のうち最も大きい使用量でクラスを並べます。小さな差分も確認できるよう、MB の値は小数点以下最大6桁まで表示します。
- `-ExportJsonSummary` では `comparisonMode` が `TIME_SERIES` となり、`duringSnapshot`、`duringTotalMB`、`deltaBeforeToDuringBytes`、`deltaDuringToAfterBytes` が加わります。正確なバイト数は `baselineTotalBytes`、`duringTotalBytes`、`finalTotalBytes`、`netHeapGrowthBytes`（最終 − 初回）で確認できます。従来の MB 項目は小数点以下2桁に丸めた値です。
- ZIP 内で取得元フォルダをまたぐ3件を明示選択すると、参考差分（`INDEPENDENT_SERIES`）のみを出力します。リーク判定・残存率・単調増加率と MAT・jhat の追加分析は行いません。
- HPROF 3件で MAT または jhat を指定すると、各ツールで中間ダンプの単体解析結果を再利用し、前半と後半の結果をツールごとに1シートにまとめます。

## 2ファイル (Before / After) だけで分析する

試験中 (During) のダンプを取得していなくても、**試験前と試験後の 2 ファイル** だけでリーク調査ができます。

```powershell
# ヒストグラム 2 ファイル
.\Analyze-HeapDumps.ps1 -BeforeFiles .\dumps\01_before_histo.txt -AfterFiles .\dumps\02_after_histo.txt -AppPackagePrefixes "com.mycompany."

# HPROF 2 ファイル (Retained Size / GC Root 経路 / WAR・JBoss 診断も出力)
.\Analyze-HeapDumps.ps1 -BeforeFiles .\dumps\before.hprof.gz -AfterFiles .\dumps\after.hprof.gz -AppPackagePrefixes "com.mycompany."

# フォルダ自動認識 (ファイル名に before / after を含める)
.\Analyze-HeapDumps.ps1 -InputDir .\dumps\run01
```

**Before 同士・After 同士を日時順に比較する**

同じ形式の 2 ファイルにどちらも `before`、またはどちらも `after` が含まれる場合、**ファイル名の日時が古い方を Before、新しい方を After** とし、純増を「新しい方 − 古い方」で計算します。大文字と小文字は区別しません。HPROF 同士、またはヒストグラム同士で利用でき、gzip 圧縮の有無は問いません。

```powershell
# 新しい方を先に指定しても、12月14日 23:59:59 → 12月15日 00:00:00 の順で比較
.\Analyze-HeapDumps.ps1 -BeforeFiles .\heap_before_20261215_000000.hprof.gz,.\heap_before_20261214_235959.hprof

# 同日の試験後ヒストグラムを比較
.\Analyze-HeapDumps.ps1 -AfterFiles .\heap_histogram_after_20261215_153000.txt,.\heap_histogram_after_20261215_103000.txt
```

- GUI では同じ欄に 2 件追加できます。フォルダ自動認識では対象の 2 件だけを入れたフォルダを指定します。日時付きの同じラベルがファイル名にある場合は、Before 欄と After 欄に分けても、マニフェストの並び順が逆でも、ファイル名の日時を優先します。
- `20261214_103045`、`2026-12-14_10-30-45`、`2026-12-14 10-30-45`、`20261214T103045` や秒を省いた `20261214_1030` などを読み取ります。両ファイルの時刻基準をそろえてください。同時刻なら比較を中止します。
- ファイル名から決めた順序と HPROF ヘッダーまたはマニフェストの採取順が食い違う場合は警告します。比較の根拠とファイル名は Excel のシート 01 と JSON の `analysisNotes` に記録します。HPROF ヘッダーとマニフェスト自体の矛盾や、異なる `captureGroup` の検査も引き続き行います。
- このとき両方の行の「時刻 (UTC)」は順序を決めたファイル名の日時になり、「時刻の出典」は `ファイル名` です。確認できた HPROF ヘッダーまたはマニフェストの時刻は捨てずに、出典の欄に `ファイル名 / HPROF ヘッダー: 2026-12-15 12:00:00` のように併記します（片方だけヘッダー時刻が有効な場合も同じです）。JSON では `beforeSnapshot` / `afterSnapshot` の `timestampUtc`（順序に使った時刻）・`timestampSource`・`acquisitionTimestampUtc`（ヘッダーまたはマニフェストの時刻。ない場合は `null`）に残ります。
- ファイル名の日時がそろわない場合は、HPROF では両方のヘッダー、ヒストグラムでは両方の `timestampUtc` を使います。ヒストグラムでどちらにも日時情報がなく、ZIP の別フォルダ間の比較でもない場合に限り、更新日時を参考にします。不正な日時を含むヒストグラムは更新日時で代用しません。共通の時刻基準がない場合や同時刻の場合は中止します。
- 別フォルダの ZIP エントリを比較するには、選択画面の「すべてのフォルダ」から 2 件を選ぶか、PowerShell で `-ZipPath .\captures.zip -NoDialog -ZipEntryPaths 'run1/perf/heap_before_20261214_103000.hprof','run2/perf/heap_before_20261215_103000.hprof'` のように指定します。採取元が異なる場合は参考差分（`INDEPENDENT_PAIR`）を出力し、リーク判定と MAT・jhat の追加分析は行いません。JSON の `beforeSnapshot.zipEntry` と `afterSnapshot.zipEntry` に元のパスが残ります。

**それ以外の 2 ファイルでの判定**

| 入力方法 | 判定ルール |
|---|---|
| `-BeforeFiles` / `-AfterFiles` | 指定したフェーズを使います。 |
| `-InputDir` | ファイル名のキーワードから判定します。判定できない場合はファイル名の日時、次に更新日時を使います。 |
| `-ManifestPath` | `phase` の指定を優先し、After → Before の順に書かれていても Before → After に並べます。 |

片方だけが Before または After の場合は、そのラベルを優先し、もう片方を反対側にします。どちらにも該当しない場合は先頭を Before、次を After とします。

**2時点比較モードで出力される指標**

| 指標 | 2ファイル時 |
|---|---|
| クラス別 Before / After のサイズ・インスタンス数、純増 (MB・件数)、増加率、新規出現 (NEW) / 消滅クラス | 算出 |
| リークスコア・リスク・調査候補の順位・総合判定 | 試験前後の純増・増加率、新たに出現したクラス、WAR/APP への帰属などを基に判定。試験後の HPROF で保持量を計測できた場合は、その値も考慮します |
| HPROF の Retained Size・GC Root 経路・WAR/ClassLoader/Static/ThreadLocal/JBoss 診断 | HPROF を指定した場合に算出（After が HPROF なら試験後時点の値） |
| 試験後残存率・クラス別 During 最大・Before → During / During → After の増減・単調増加率 | **N/A**（試験中を含む 3 時点以上が必要なため。0 除算や擬似的な 100% は出しません） |

- Excel の `01_エグゼクティブサマリー` 6 行目に「分析モード注記」を表示し、`02` / `03` シートの該当列は `N/A` になります。
- JSON サマリー (`-ExportJsonSummary`) には `comparisonMode` (`BEFORE_AFTER` / `TIME_SERIES` / `SINGLE` / `REFERENCE_ONLY` / `INDEPENDENT_PAIR` / `INDEPENDENT_SERIES`)、`hasDuringPhase`、`hasTrendMetrics`、`beforeSnapshot` / `afterSnapshot`（ファイル名・フェーズ・種別・時刻と時刻の出典）、`analysisNotes` を追加しています。2時点比較では `unreclaimedRatio` と `topSuspects[].UnreclaimedRatio` は `null` です。
- JSON の残存率の単位: 全体の `unreclaimedRatio` と `topSuspects[].UnreclaimedRatio` は、どちらも 0〜2 の比率（1.0 = 100%、小数 6 桁以内）です。同じ値をパーセント（小数 1 桁）で読む場合は、全体の `unreclaimedPercent` と `topSuspects[].UnreclaimedPercent` を使います。During がない、During ピークが Before 以下、単一スナップショット、前後の入力種別が異なる、またはそのクラスに During の増加がないときは、比率とパーセントの両方が `null` です（0 は書きません）。`topSuspects[].ScoreBreakdown` には後述のリークスコアの項目別の点数が入ります。
- Before / After をそれぞれ HPROF とヒストグラムの両方で取得した場合 (4 ファイル・2 フェーズ) も、During がないため 2時点比較モードになります（従来は After 側のファイルを During と誤って扱い、残存率を算出していました）。
- 一時的な増加と継続的な増加を見分けるには、試験中のヒストグラム (`-DuringFiles`) を 1 点以上追加してください。同じ測定方式で、Before と After の間にある During だけをピーク・残存率の計算に使います。
- 両フェーズにヒストグラムがそろう場合は実測値を優先し、そろわず両フェーズに HPROF がある場合は推定値同士を比較します。異種の前後ファイルしかない場合は `REFERENCE_ONLY` とし、測定モデルの違いを純増と誤認しないよう、純増・増加率・残存率は Excel で `N/A`、JSON で対応する項目は `null` になります。同種の前後比較にマニフェストは必須ではありません。
- 時系列入力でも、During のピーク合計が Before 以下で分母が成立しない場合は、全体の試験後残存率は **N/A** になります（0.0% とは表示しません）。

**破損や矛盾が明らかな入力はエラーで停止します**（従来は単一スナップショット解析に黙って切り替わっていました）

- 同じファイルを 2 回以上指定した場合（`-BeforeFiles` と `-AfterFiles`、マニフェストの Before と After、マニフェストと `-AfterFiles` などの組み合わせ。`..` を含む表記や大文字小文字だけの違いも同じファイルとして扱います）。`-InputDir` に別の有効なファイルがあっても止まります。なお、明示指定したファイルが `-InputDir` にも含まれているだけの場合は 1 件として扱い、エラーにしません
- 指定したファイル（`-BeforeFiles` / `-DuringFiles` / `-AfterFiles`、`-ManifestPath` の各エントリ、`-InputDir` 内の `.hprof` / `.hprof.gz` / `.txt` / `.txt.gz` / `.histo` ファイル）が 2 件以上あるのに、空・未対応形式・ヒストグラムヘッダなしでスキップされ、有効な入力が 1 件になった場合
- Before / After のヒストグラムにクラス行が 1 件もない場合（3 時点以上の入力でも同じ）
- HPROF が空・破損している場合（ファイル名付きのエラーを表示）。分割 HPROF は末尾の終了レコード（`0x2C`）、gzip は展開時に末尾の CRC・サイズも検査します。HotSpot の `jcmd -gz` 形式を環境が展開できない場合は、信頼できる gzip ツールで全メンバーを検証・展開してから `.hprof` を渡してください。

**従来版 (main 6b383af) からの挙動変更**

| 対象 | 従来 | 本版 |
|---|---|---|
| During を含まない 3 件以上の入力（例: Before×2 / After×2 の 4 ファイル。上記の日時付き3件を除く） | 中間の Before / After を During と推定し、残存率・単調増加率を算出 | 2時点比較 (`BEFORE_AFTER`) として扱い、残存率・単調増加率は N/A。単調増加のスコア加点がなくなるため、スコア・所見が変わります（例: LeakSimulator が出力した実サンプルのダンプ（HPROF・ヒストグラム）を Before×2 / After×2 として入力した場合、所見 11 件 → 6 件、WarOrderDto のスコア 76 → 64） |
| 3 件以上の入力で、Before / After のスナップショットのクラス行が 0 件 | そのまま解析 | エラーで停止 |
| `-InputDir` / `-ManifestPath` で候補ファイルが 2 件以上あるのに有効な入力が 1 件 | 単一スナップショット解析（終了コード 0） | エラーで停止（`-BeforeFiles` / `-AfterFiles` 指定時と同じ）。ダンプ以外の `.txt`（メモ等）を同じフォルダに置いている場合も候補に数えるため、移動するか `-BeforeFiles` / `-AfterFiles` で指定してください |
| 入力 1 件（単一スナップショット解析） | 残存率・During Peak 等も数値で出力 | Excel は N/A、JSON の `unreclaimedRatio` / `topSuspects[].UnreclaimedRatio` は `null`。シート 01・02 の使用量は、入力したファイルのフェーズの列だけに表示し、反対側（After だけなら Before）は N/A |
| `09_分析ガイド・凡例` シート | — | 「2時点比較モード」の行を 1 行追加したため、それ以降の行が 1 行ずつ下にずれます（行番号で参照している場合は注意） |
| ZIP 内 `perf/` 配下の非標準名（例: `run01/perf/heap_20261214_100000.hprof` が 3 件） | フォルダ名の `perf` で全件 During。比較の端点も During と表示 | フェーズ不明として採取日時の順に Before / During / After を推定 |
| JSON の全体 `unreclaimedRatio` | パーセント（例: `33.8`）。`topSuspects[].UnreclaimedRatio` は比率で単位が不一致 | 比率（例: `0.337782`）に統一。パーセントは `unreclaimedPercent` / `topSuspects[].UnreclaimedPercent` |
| リークスコアの Static +8 / ThreadLocal +10（単一スナップショット時は +15 / +18） | static フィールドの参照先クラス（HashMap・byte[] 等）や ThreadLocal のキーのクラスにも加点 | README の配点表どおり Static 保持元（static フィールドを持つクラス）と ThreadLocal の値のクラスだけに加点（例: 合成サンプルの `java.util.concurrent.ConcurrentHashMap` 38 → 30）。純増 0 の保持元への加点は従来どおり |
| 肥大化コレクションの要素数 | 要素数が不明な ConcurrentHashMap / ArrayDeque を配列長で埋めて「満杯 (空き 0%)」と表示。ConcurrentHashMap は `baseCount` だけ | 要素数が不明なものは一覧に出さない（CopyOnWriteArrayList は配列長 = 要素数）。ConcurrentHashMap は `baseCount` + CounterCell の合計 |
| 肥大化コレクションの候補が 50,000 件を超える場合 | ダンプ内で先に現れた 50,000 件だけを残す | 要素数の多い順に 50,000 件を残し、除外件数を警告に表示 |
| シート 06 の配列容量・空きスロット率・Retained | 未計測でも `0` / `0.0%` / `0.00` | 未計測は `N/A`（LinkedList の容量、Streaming の Retained など） |
| シート 01 のスナップショット表・シート 08 の時刻 | 列名「取得日時(UTC)」。ファイル更新日時やファイル名の日時も区別なく表示し、HPROF ヘッダーが範囲外なら `1970-01-01` | 列名「時刻 (UTC)」の隣に「時刻の出典」列を追加。範囲外は `不明`。シート 08 は「時刻の出典」の挿入で H 列以降が 1 列ずつ右にずれます |
| シート 01・02 の「During Peak (MB)」、シート 02 最終列 | 「During Peak (MB)」「GC Root 最短経路 / 診断コメント」 | 「クラス別 During 最大 (MB)」「診断と GC Root 最短経路」。シート 09 の末尾に残存率の分母の説明行を追加 |
| シート 01 のクラス別所見の「次に確認すること」 | 診断文（残存率・純増）を表示 | 「対策は特定できていません。」に続けて、次の手順を案内（試験後の HPROF があれば「シート 02 の保持元と GC Root 経路を確認」、なければ「試験後（After）の HPROF を加えて再分析」）。診断の数値は「判定の根拠」に表示 |
| シート 01 の容疑クラス TOP10 グラフ | Retained を持つ行が 1 件でもあれば Retained 系列を表示（N/A の行は長さ 0 の棒） | TOP10 のすべての行が Retained を持つときだけ Retained 系列を表示 |
| コンソールの「試験後 残存率」が N/A のとき | 常に「During なし、または During ピークが Before 以下」 | シート 01 の KPI と同じ理由（単一スナップショット・前後の入力種別が異なる・During なし・During ピーク ≦ Before） |
| 任意のシートの名前 | `java8_jhat分析結果`・`MAT図解`・`jhat図解`・`容疑対象_前後比較図`（番号なし） | `11_Java8_jhat分析結果`・`12_Eclipse_MAT図解`・`13_Java8_jhat図解`・`14_容疑対象_前後比較図`。シート名で参照しているマクロや数式は変更してください |
| `-ExcelEngine Com` のレポート | Excel COM で 1 シートずつ組み立てるため、OpenXml と列幅・配色・一部の文言が異なる | OpenXml と同じブックを Excel で保存する。内容の違いはなく、保存も速い |
| Excel がない環境での `-ExcelEngine Com` | 解析が終わってから保存に失敗 | 解析を始める前にエラーで停止 |
| シート 01 の「優先して調べる項目」 | 同じ static フィールドを、フィールドとその保持元クラスの両方の行に表示することがある。「次に確認すること」は I 列 | 1 つの static フィールドは 1 行にまとめる。「次に確認すること」は J 列 |
| クラスの推定保持元（クラス自体が最も多く保持する場合） | クラスを参照しているもの（ClassLoader など） | そのクラスの static フィールドのうち、最も多く保持するもの |
| HTTP セッションの保持量の合計 | 先に見つかった 10 万件まで | 全件 |
| JDBC / JCA リソース | クラス名に `ResultSet`・`PreparedStatement` を含むものすべて（`ResultSetMapper` など無関係のクラスを含む） | JDBC ドライバの Statement・ResultSet とそのラッパーだけ |
| Static フィールド保持の一覧 | JVM 内部の項目（`<resolved_references>` など）も表示 | プログラムが宣言した static フィールドだけを表示 |
| 大規模 HPROF（Pruned モード）の結果 | 保持量は下限推計。static フィールド・ThreadLocal・ローカル変数が直接保持する `byte[]` などは表示しない | Full モードと同じ |
| 保持量の大きいオブジェクトの「支配下の主なクラス」 | 先頭の 5,000 個だけを数える（最大で `x5000`） | 全件を数える |

---

### リークスコア (0〜100) の算出方法

リークスコアは `LeakAnalyzer.ComputeLeakScore`（`src/core/HistogramParser.cs`）が以下の配点の合計として算出し、0〜100 にクランプします。クラスごとのリスク判定には設定 JSON の `analysis` を使います。`criticalLeakScoreThreshold`（既定 75）、`highLeakScoreThreshold`（55）、`mediumLeakScoreThreshold`（35）を高い順に適用し、いずれにも該当しない場合は 15 点以上を LOW、15 点未満を INFO とします。`analysis.highUnreclaimedRatioThreshold`（既定 0.70）は残存率の加点、クラス別の診断、サマリーの強調表示、分析ガイドに反映されます。

**複数スナップショット時**（クラスごとに加点）

| # | 観点 | 配点 |
|---|---|---|
| 1 | 純増の大きさ (Before → After) | 最大 32 点: 純増 ≥100MB または最終ヒープの 15% 以上で 32 点、≥30MB/8% で 26 点、≥10MB/3% で 20 点、≥2MB/1% で 14 点、≥0.5MB または純増インスタンス ≥1,000 で 8 点、WAR/APP クラスで純増インスタンス ≥50 の場合 5 点 |
| 2 | 試験後残存パターン | 最大 26 点: During がある場合は残存率 ≥0.90 で 26 点、≥0.70（`highUnreclaimedRatioThreshold`）で 20 点、≥0.45 で 11 点、<0.20 は一過性負荷とみなして **−22 点**。During がない場合は増加率で代替し、増加率 ≥200% で 22 点、≥50% で 15 点、≥15% で 8 点。新規クラスは増加率の対象にせず絶対量のみで判定し、≥1MB または After ≥500 インスタンスで 20 点（それ未満の新規クラスはこの項目では加点なし） |
| 3 | 単調増加 | 最大 14 点: 3 時点以上では単調増加率 ≥0.99 で 14 点、≥0.66 で 9 点、≥0.50 で 4 点。スナップショットが 2 件の場合のみ、増加していれば +6 点（During を含まない 3 件以上では加点なし） |
| 4 | HPROF Retained Size と保持パターン | Retained 占有率 ≥25% で 18 点、≥10% で 13 点、≥4% で 8 点、≥1% で 4 点。Shallow サイズの純増が 0 以下なのに Retained Delta が 1MB（`minGrowthBytesForAlert`）を超える場合は +12 点（コンテナ肥大化。Before/After 両方の HPROF がある場合のみ）。Static 保持元 +8 点（static フィールドを持つクラス。純増あり又は Retained 占有 ≥3% 時）、ThreadLocal 値 +10 点（ThreadLocal に格納された値のクラス。純増あり又は WAR/APP 時）、肥大化コレクション保持元 +6 点（Retained 占有 ≥3% 時）。static フィールドの参照先クラスと ThreadLocal のキーのクラスには加点しません |
| 5 | WAR/APP ボーナス | 最大 10 点: WAR/APP クラスで純増 > 0 または Retained 占有率 ≥2% の場合 +10 点 |

純増が 0 以下のクラスには項目 1〜3 の加点はありません（例外: WAR/APP かつ Retained 占有率 ≥25% の場合は +20 点）。項目 4・5 は表の条件どおりに加点するため、インスタンスが 1 個のまま保持量だけが大きいキャッシュやレジストリの保持元（例: 合成サンプルの `WarOrderCache`）も容疑ランキングに残ります。

**単一スナップショット時** は時系列が使えないため、Shallow / Retained 占有率の大きい方で 55 点満点（≥30% で 55 点、≥15% で 42 点、≥5% で 30 点、≥1% で 18 点、≥0.2% で 8 点）とし、Static 保持元 +15 点、ThreadLocal 値 +18 点、コレクション保持元 +12 点、WAR/APP かつ占有率 ≥0.5% で +15 点を加えます。

項目別の点数は JSON の `topSuspects[].ScoreBreakdown` に出力します。`GrowthPoints`（項目 1）、`RetentionPatternPoints`（項目 2。一過性負荷の −22 点を含む）、`MonotonicityPoints`（項目 3）、`NoGrowthAppRetainedPoints`（上記の +20 点）、`RetainedSharePoints` / `ContainerGrowthPoints`（項目 4）、`HeapSharePoints`（単一スナップショット時の占有率）、`StaticHolderPoints`、`ThreadLocalPoints`、`CollectionOwnerPoints`、`AppPoints` の合計が `Total`（クランプ前）で、0〜100 にクランプした `Score` が `LeakScore` と一致します。

---

## AWS ECS Exec でのダンプ取得フロー (性能試験 前・中・後)

同梱の `scripts\ecs\Capture-EcsHeapDump.ps1` を使うと、JBoss EAP 8.1.9 の JVM PID 自動検出・ディスク空き容量チェック・`gzip -1` 圧縮・S3 経由回収を定型化できます。

ダンプの必要空き容量は、指定した最低容量と `2 × MaxHeapSize + 256 MiB` の大きいほうを目安にします（gzip 完了までは未圧縮ファイルと圧縮ファイルが同居するため）。`VM.flags -all` や `df` から値を確認できない場合はダンプを開始しません。この計算は目安であり、HPROF のサイズや取得中の空き容量を保証するものではありません。

`jcmd GC.heap_dump` は作成失敗や書き込み途中の容量不足（`Dump file is incomplete`）でも終了コード 0 を返すため、両スクリプトとも jcmd の完了メッセージ `Heap dump file created` を確認できない場合は不完全なダンプを公開・アップロードせずに失敗終了します。出力ファイル名の日時（`YYYYMMDD_HHMMSS`）は、`Capture-EcsHeapDump.ps1`・`capture_in_container.sh` とも UTC です。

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

## 出力 Excel レポートの構成（基本 9 シートと任意の追加シート）

番号はシートの種類ごとに固定です。10〜14 は、Eclipse MAT や jhat の結果があるときだけ追加します（たとえば jhat だけを指定した場合、10 と 12 は欠番になります）。

| # | シート名 | 内容・リーク特定での見方 |
|---|---|---|
| 1 | `01_エグゼクティブサマリー` | 総合判定・総ヒープ純増・試験後残存率・WAR 領域純増の KPI カード、優先して調べる項目と確認方法、ヒープ推移と調査候補の上位 10 クラスのグラフ |
| 2 | `02_リーク容疑ランキング` | リークスコア (0-100) 順にランク付け。WAR/APP クラス、Before / クラス別 During 最大 / After、純増、残存率、Retained Size、推定保持元 (Holder)、診断と GC Root 最短経路を一望。「クラス別 During 最大」はそのクラス自身の During 各点の最大で、全体の残存率の分母（試験中の総ヒープの最大値 − 試験前の総ヒープ）に使う最大値とは、取得時点が異なることがあります |
| 3 | `03_ヒストグラム時系列推移` | 全スナップショット横並び比較表。Before → During、During → After、Before → After の増減と残存率・単調増加率をデータバー付きで表示 |
| 4 | `04_HPROF_Dominator分析` | Dominator Tree に基づく Retained Size 上位オブジェクト、**蓄積点 (Accumulation Point)**、支配子クラス構成、Java フィールド名付き GC Root 最短経路（表記の読み方はシート 09 の「GC Root 最短経路」行を参照） |
| 5 | `05_WAR_ClassLoader分析` | JBoss EAP 8.1.9 `ModuleClassLoader` 一覧（同一 WAR 重複リーク検出）、レイヤー別内訳、パッケージ別占有 TOP |
| 6 | `06_Static保持_コレクション分析` | WAR/APP の Static フィールド保持 TOP、および肥大化した `HashMap` / `ConcurrentHashMap` / `ArrayList` 等の要素数・配列容量・空きスロット率・格納型・保持元経路。配列容量・空きスロット率・Retained が未計測のセル（LinkedList の容量、Streaming モードの Retained など）は `N/A`。要素数が分からないコレクションは載せません |
| 7 | `07_JBoss_WAR特化診断` | Undertow ワーカースレッド (`default task-*`) 上の ThreadLocal 残存、HTTP Session、Weld CDI、Hibernate JPA、JDBC/JCA、ECS OOMKill 要因の `DirectByteBuffer` オフヒープ診断 |
| 8 | `08_スナップショット比較一覧` | 入力ファイル一覧・サイズ・時刻 (UTC) と時刻の出典（HPROF ヘッダー / マニフェスト / ファイル名 / ファイル更新日時 / 不明）・インスタンス数・解析モード・所要時間（性能試験エビデンス監査ログ） |
| 9 | `09_分析ガイド・凡例` | Shallow / Retained Size・残存率・GC Root 最短経路の読み方と、JBoss / ECS 環境での確認手順 |
| 10（任意） | `10_Eclipse_MAT分析結果` | Eclipse MAT の概要・リーク容疑・上位コンポーネント比較 |
| 11（任意） | `11_Java8_jhat分析結果` | Java 8 jhat のオブジェクト数、サイズ、GC Root 数、クラスごとの前後の増減 |
| 12（任意） | `12_Eclipse_MAT図解` | MAT の結果の図。容疑がヒープに占める割合、GC Root から蓄積点までの経路、たまっているオブジェクト、保持元ごとの前後の保持量 |
| 13（任意） | `13_Java8_jhat図解` | jhat の結果の図。クラス別の合計サイズと件数の前後比較、試験後に残った件数と解放された件数 |
| 14（任意） | `14_容疑対象_前後比較図` | 疑いのある対象ごとに、何が入っているかを試験前後で並べた図と表 |

---

## 主な CLI オプション (`Analyze-HeapDumps.ps1`)

| パラメータ | 既定値 | 説明 |
|---|---|---|
| `-InputDir` | — | ダンプ・ヒストグラム格納ディレクトリ（自動探索） |
| `-ZipPath` | — | ダンプ・ヒストグラム格納 ZIP アーカイブ（自動認識＋選択ダイアログ） |
| `-Interactive` | `false` | コマンドラインで指定可能な全機能を選択できる GUI 実行設定ダイアログを起動（`Analyze-HeapDumps.bat` のダブルクリック時や入力省略時にも自動起動） |
| `-NoDialog` | `false` | GUI ダイアログを省略してバッチ実行（`-ZipPath` 指定時は先頭フォルダの対象を自動選択） |
| `-BeforeFiles` / `-DuringFiles` / `-AfterFiles` | — | 各フェーズのファイルを明示指定 |
| `-ManifestPath` | — | 順序・フェーズ・日時を明示する JSON マニフェスト |
| `-AppPackagePrefixes` | 設定 JSON 準拠 | 対象 WAR アプリのパッケージプレフィックス配列 |
| `-AnalysisMode` | `Auto` | `Auto` / `Full` / `Pruned` / `Streaming` |
| `-MaxGraphObjects` | `22000000` | Dominator Tree フル構築の上限オブジェクト数 (RAM 32GB 機なら `35000000` 等へ拡張可) |
| `-Java8Path` | [初期設定](#eclipse-mat-と-java-8-のパスを初期設定に保存する)のパス | ローカルの JDK 8 の `bin\java.exe`。初期設定がなければ設定 JSON の `analysis.java8Path`。`''` を指定すると初期設定を使いません |
| `-EclipseMatPath` | [初期設定](#eclipse-mat-と-java-8-のパスを初期設定に保存する)のパス | Eclipse MAT の展開先。初期設定がなければ設定 JSON の `analysis.eclipseMatPath`。`''` を指定すると初期設定を使いません |
| `-ExcelEngine` | `Com` | 保存方法。`Com` (Microsoft Excel で保存) / `Auto` (Excel で保存できなければ OpenXml に切り替え) / `OpenXml` (Excel 不要)。レポートの内容は同じ |
| `-OutputPath` | `.\output\HeapLeakReport_<日時>.xlsx` | 出力 Excel パス |
| `-ExportJsonSummary` | `false` | CI/自動連携向けに `.summary.json` も出力 |
| `-OpenReport` | `false` | 生成後に Excel を自動起動 |

---

## 大規模 HPROF (2GB〜4GB) 実行時のヒント＆トラブルシューティング

- **メモリ不足 (OutOfMemoryException) が出る場合:**
  - 64bit PowerShell で実行しているか確認 (`[Environment]::Is64BitProcess` が `True`)。
  - `-AnalysisMode Pruned`（結果は Full と同じで、使用メモリが少ない）を指定してください。それでも足りないときや、4GB 超の HPROF・RAM 8GB の端末では、`-AnalysisMode Streaming`（保持量は算出しない）を使用できます。
- **解析に時間がかかる場合:**
  - HPROF が複数あるときは、空きメモリが多いほど同時に解析できる件数が増えます。ブラウザなど、メモリを多く使うアプリを閉じてから実行してください。
- **Excel COM 起動エラー / Office 未導入端末で実行したい場合:**
  - `-ExcelEngine OpenXml` または `-ExcelEngine Auto` を指定してください。Excel がなくても、同じ内容の `.xlsx` を出力します。
- **日本語文字化けやスクリプト構文エラーを防ぐために:**
  - 本リポジトリ内の全 `.ps1` / `.psm1` ファイルは Windows PowerShell 5.1 向けに **UTF-8 (BOM 付き) + CRLF** で保存されています。編集時も UTF-8 BOM を維持してください。
- **ECS コンテナ内で `GC.heap_dump` 実行時の注意点:**
  - `GC.heap_dump` はヒープ使用量と同程度のディスク空き容量を一時消費し、数秒〜数十秒の STW が発生します。本番トラフィックのない性能試験環境・またはターゲットグループから切り離したタスクで実行し、`ephemeralStorage` の余裕を確保してください。
- **`.hprof.gz` の読み込みで "heap dump end record (0x2C) is missing" 等の EOF エラーになる場合:**
  - `jcmd GC.heap_dump -gz` の出力は複数の gzip メンバーを連結した形式（マルチメンバー）になることがあり、Windows PowerShell 5.1（.NET Framework）の `GZipStream` は先頭メンバーしか展開できません。末尾メンバーの CRC / サイズ検証で弾かれるか、途中で EOF になります。採取は `-gz` なし（非圧縮）にするか、外部で展開してから `.hprof` を渡してください。

## Eclipse MAT と Java 8 のパスを初期設定に保存する

Eclipse MAT と Java 8 (jhat) のパスは、一度保存すれば、次回から指定しなくても使えます。

1. `Analyze-HeapDumps.bat` をダブルクリックして、実行設定ダイアログを開きます。
2. 「2. 解析オプション」の「Eclipse MAT パス」と「Java 8 パス」に、インストール先を指定します。片方だけでもかまいません。
3. その下の「パスの初期設定」で「保存」を押します。MAT や JDK 8 が見つからないパスは保存しません。

次回からは、保存したパスがダイアログの入力欄に入ります。CLI でも、`-EclipseMatPath` と `-Java8Path` を省略すると、保存したパスを使います。

| したいこと | 操作 |
|---|---|
| 今回だけ使わない | 入力欄を空にして実行する。CLI では `-EclipseMatPath ''` や `-Java8Path ''` を指定する（コマンドプロンプトから `.bat` を使う場合は `""`） |
| 今回だけ別のパスを使う | 入力欄を書き換えて、保存せずに実行する。CLI では引数で指定する |
| 保存したパスを変える | 入力欄を書き換えて「保存」を押す |
| 初期設定から外す | 入力欄を空にして「保存」を押す |

**使うパスの決まり方**

1. ダイアログの入力欄、または CLI の引数
2. 初期設定（入力欄や引数を空にした場合は使いません）
3. 設定 JSON の `analysis.eclipseMatPath` / `analysis.java8Path`

**保存先**

`config\tool-paths.json` に保存します。インストール先は PC ごとに異なるため、Git の管理対象にはしていません。次の形式で直接書くこともできます。パスの `\` は `\\` と書いてください。

```json
{
  "eclipseMatPath": "C:\\tools\\mat",
  "java8Path": "C:\\pleiades\\java\\8\\bin\\java.exe"
}
```

ツールを新しいフォルダに入れ替えるときは、このファイルをコピーすると設定を引き継げます。ツールを共有フォルダに置く場合など、保存先を変えたいときは、環境変数 `HEAP_TOOL_PATHS_FILE` にファイルのフルパスを指定します。

**使えない場合の動作**

- ヒストグラムだけの入力では、初期設定の MAT と jhat を使わずに通常の分析だけを行います。解析できる HPROF がないためで、警告は表示しません。
- 保存後に MAT や JDK 8 を移動・削除した場合は、警告を表示して通常の分析だけを行います。新しいパスを保存し直してください。
- `tool-paths.json` を読み込めない場合、ダイアログでは「パスの初期設定」の欄に表示します。CLI では、解析を始める前にエラーで停止します。

## MAT / jhat の図解と、容疑対象の前後比較

Eclipse MAT（`-EclipseMatPath`）または Java 8 jhat（`-Java8Path`）の結果があると、既存シートの後ろに図解シートを追加します。`-NoCharts` または `report.includeCharts: false` では追加しません。

| シート | 分かること |
|---|---|
| `12_Eclipse_MAT図解` | 容疑がヒープの何 % を占めるか、どの GC Root からどのフィールドを通って保持されているか、そこに何がたまっているか、保持元ごとの保持量が前後でどう変わったか |
| `13_Java8_jhat図解` | どのクラスが何件・何 MB 増えたか、試験後にどれだけ残り、どれだけ解放されたか |
| `14_容疑対象_前後比較図` | 容疑対象（例: `OrderCache.ORDERS`）に **何が入っているか** を Before / During / After で左右に並べたもの |

**`14_容疑対象_前後比較図` の読み方**

- 左から右へ時点が進みます。データは「どの時点で最初に現れたか」で段に分け、残存・消失・新規の件数を矢印に書きます。3 点比較では、試験中に入ったデータが試験後も残っているかを確認できます。
- 段ごとに、キーの形（`ORD-#`）、値の型、実際に入っている 1 件の例を示します。例は同じキーの項目を各時点で並べ、値が変わった項目があればそれを優先します。変わった値には網かけと「変化」の印を付けます。
- 図の下に、クラス別の容量と件数、キーの形ごとの件数、項目の例、保持元のほかのフィールド（上限設定など）の前後比較を表で示します。
- 対象は、MAT の容疑、jhat と本ツールの分析で増えたクラスの保持元、前後で中身が増えた static フィールド・ThreadLocal から選びます。リークの確定ではなく、既存のリークスコアと総合判定は変わりません。
- 件数・値・容量は同じ HPROF から直接読み取ります。容量は保持元からたどれるオブジェクトの合計で、ほかと共有する分も含むため、MAT の Retained Heap とは一致しません。
- HPROF が必要です。1 件だけの入力では、その時点の中身を表示します。1 つのコレクションが 100 万件を超える場合は 1 件ずつの照合を行わず、件数と種類だけを比較します。

**実データの表示**

このシートには、ヒープに入っていたキーや値の一部がそのまま載ります。レポートを共有する前に内容を確認してください。`password`・`token`・`sessionId` など機密情報を示す名前の値や、セッション ID のような生成された文字列は伏せ、文字列は先頭 40 文字までにしています。氏名やメールアドレスなど、名前から判断できない個人情報は伏せません。値を一切載せない場合は `hidden` を指定してください。JSON サマリーには値を出力しません。

| 設定 JSON のキー | 既定値 | 説明 |
|---|---|---|
| `analysis.topSuspectDetails` | `5` | 前後比較する容疑対象の数。`0` で `14_容疑対象_前後比較図` を作りません |
| `report.suspectValueDisplay` | `masked` | `masked`: 機密情報らしい値を伏せて表示 / `hidden`: 値を表示せず、型・長さ・件数だけを表示 |

検証には `.\tests\SuspectFigures.Tests.ps1` を使用します。`-JavaHome` に JDK 8 以降を指定すると、実際の JVM が作る 32 種類のコレクションも照合します。Excel がある環境では、Excel で保存したブックと直接保存したブックを全セルで比べます。

## Java 8 jhat による試験前後比較

1. `Analyze-HeapDumps.bat` を開き、同じ試験の Before と After の HPROF を選択します。フォルダ、ZIP、マニフェストからも読み込めます。
2. 「解析オプション」の「Java 8 パス (任意)」で「参照...」を押し、Eclipse に同梱された **JDK 8** の `java.exe` を指定します。配置例は `C:\pleiades\java\8\bin\java.exe` です。[初期設定に保存](#eclipse-mat-と-java-8-のパスを初期設定に保存する)しておけば、次回からこの手順は不要です。
3. 「解析実行」を押します。成功すると、通常シートの後に **`11_Java8_jhat分析結果`** が追加されます。Eclipse MAT も指定した場合は両方の結果を別シートに出力します。

```powershell
.\Analyze-HeapDumps.ps1 -BeforeFiles .\before.hprof -AfterFiles .\after.hprof.gz `
  -Java8Path 'C:\pleiades\java\8\bin\java.exe' -ExcelEngine OpenXml `
  -OutputPath .\output\comparison.xlsx -ExportJsonSummary
```

**パスの扱い**

JDK のルート、`bin`、`bin\javaw.exe`、`bin\jhat.exe`、JDK 内の `jre\bin\java.exe` も指定できます。GUI または CLI の指定を優先し、CLI で省略した場合は[初期設定](#eclipse-mat-と-java-8-のパスを初期設定に保存する)、それもなければ設定 JSON の `analysis.java8Path` を参照します。どれも空なら Java は起動しません。指定先の実行ファイルを起動するため、信頼できる JDK と設定ファイルを使用してください。`PATH` や `JAVA_HOME` の変更は不要です。

**結果の読み方**
- 全体のオブジェクト数、合計サイズ、インスタンスのあるクラス名数、クラス定義数、GC Root 数を比較します。同名クラスは ClassLoader をまたいで合算します。サイズは jhat の `getSize()` による推定値で、通常分析や `GC.class_histogram` とは算出方法が異なります。
- クラスごとに件数、合計サイズ、最大の 1 件のサイズ、件数とサイズの増減、サイズの増減率を表示します。2点では After − Before、3点では During − Before と After − During を計算します。サイズの増減の絶対値（3点では両区間の大きい方）が大きい順に `analysis.topHistogramClasses` 件（既定 500 件）まで表示します。集計は順位で絞る前に行います。ラムダ式のクラス名に付く、実行ごとに変わるアドレスは除いて照合します。
- 全時点の解析が完了した場合に限り、その時点で観測されなかったクラスの件数と合計サイズを 0 とします。新規出現時の増減率や、単一 HPROF 入力時の差分は `N/A` です。個体の追跡やリークの確定には使わず、通常のリークスコアも変更しません。

**動作条件と失敗時の扱い**
- `java.exe`、`jhat.exe`、`javac.exe`、`lib\tools.jar` が揃った JDK 8 が必要です。Eclipse 同梱の JRE 単体や JDK 9 以降では利用できません。ダイアログではファイルの有無を確認し、実行時に `java -version` と `jhat -version` を確認します。
- Before、3点比較時の During、After の HPROF を順番に処理します。jhat 2.0 の HTTP リスナーを子 JVM 内でのみ集計用の `QueryListener` に差し替え、待ち受けポートを開きません。JDK 自体は書き換えません。`.hprof.gz` は一時展開するため、非圧縮ファイル 1 件分のディスク空き容量が必要です。
- HPROF がない、比較対象の採取順や採取元が矛盾する、別フォルダの入力を参考比較する、jhat が失敗する、ダンプ 1 件につき 30 分を超える、通常分析と総オブジェクト数が一致しない、などの場合は jhat シートを追加しません。警告と通常分析への切り替え理由をコンソールとシート 01 の注記に表示します。`-ExportJsonSummary` では `java8Jhat` に実行状態と集計結果を記録します。3点比較の `java8Jhat` には中間集計 `during` と前半・後半のサイズ差（バイト）とオブジェクト数の差も入ります。
- 通常分析の入力自体が破損している場合は、不完全な差分を出さないよう処理を停止します。

検証には `.\tests\Java8Jhat.Tests.ps1 -Java8Path 'C:\pleiades\java\8\bin\java.exe'` を使用できます。パスを省略すると JDK 不要のテストだけを実行します。

## プラスアルファ機能: Eclipse MAT 連携詳細解析 (`-EclipseMatPath`)

Windows 11 環境に展開した **Eclipse MAT (Memory Analyzer Tool 1.17.0)** のフルパスを GUI ダイアログの「Eclipse MAT パス (任意)」または CLI オプション `-EclipseMatPath`（あるいは設定 JSON の `analysis.eclipseMatPath`）で指定すると、通常の 9 シート解析に加えて Eclipse MAT による詳細解析を実行し、試験前後の詳細比較をまとめた **`10_Eclipse_MAT分析結果`** シートを追加出力します。

- **ダウンロードリンク**: https://www.eclipse.org/downloads/download.php?file=/mat/1.17.0/rcp/MemoryAnalyzer-1.17.0.20260601-win32.win32.x86_64.zip
- **指定方法**: 展開先フォルダ（例: `C:\tools\mat`）または `ParseHeapDump.bat` / `MemoryAnalyzer.exe` のフルパスを指定してください。[初期設定に保存](#eclipse-mat-と-java-8-のパスを初期設定に保存する)しておけば、次回から指定は不要です。
- **実行内容**: 各 HPROF で `overview`・`suspects`・`top_components` を実行します。`suspects2` は2点では Before → After の1回、3点では Before → During と During → After の2回実行します。概要と上位コンポーネントは3点の値と両区間の差分を並べ、リーク候補は各時点・各区間を区別します。区間ごとの取得状況はシート 01、MAT シートと JSON に記録します。
- **差分の扱い**: MAT の一覧に片側しか出ていない項目は、ゼロ・新規・解消とはせず、差分を N/A と表示します。MAT の前後差分と標準分析は別の根拠であり、同じ JVM・同じ採取条件だったことを確認してください。
- **入力の確認**: 明示指定したファイルが解析できない場合、別フェーズのファイルで代用しません。マニフェストは省略できますが、記載した採取時刻が不正、または HPROF ヘッダーと矛盾する場合は確認を求めます。
- **作業領域**: MAT のインデックスなどは一時領域に出力します。元の HPROF と一時領域が別ドライブの場合はコピーを作るため、一時領域の空き容量を確認してください。
- **利用できない場合**: 指定パスに Eclipse MAT が配置されていない場合や実行に失敗した場合は、GUI ステータス・コンソール警告・Excel シート 01 の分析モード注記に利用不可である旨を明示したうえで、通常分析を続行します。Java 8 jhat の指定は独立して処理します。
