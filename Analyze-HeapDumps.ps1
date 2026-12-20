#Requires -Version 5.1
<#
.SYNOPSIS
    OpenJDK 21 + JBoss EAP 8.1.9 (ECS) 上の WAR アプリ向け ヒープダンプ (.hprof) /
    クラスヒストグラム (GC.class_histogram .txt) リーク分析＆Excelレポート出力ツール。

.DESCRIPTION
    性能試験の前後・中に ECS Exec 経由で取得した jcmd GC.heap_dump (.hprof / .hprof.gz)
    および jcmd GC.class_histogram (.txt / .txt.gz) を自動解析し、
    以下を含む 9シート構成の Excel レポート (.xlsx) を生成します。

    - 試験前・中・後の時系列推移比較＆リークスコア判定 (残存率・単調増加率)
    - HPROF Dominator Tree (Lengauer-Tarjan) による正確な Retained Size 算出
    - リーク容疑オブジェクトの蓄積点 (Accumulation Point) ＆ GC Root 最短経路 (フィールド名付き)
    - JBoss EAP 8.1.9 ModuleClassLoader からの WAR 自動判別・ClassLoader リーク検出
    - Static フィールド保持・肥大化コレクション・Undertow ThreadLocal・HTTP Session・
      Weld CDI・Hibernate JPA・JDBC・ECS オフヒープ (DirectByteBuffer) 診断

.PARAMETER InputDir
    .hprof / .hprof.gz / GC.class_histogram .txt を格納したフォルダパス。
    ファイル名から Before / During / After フェーズを自動判別します。
    同種の 2 件が Before 同士または After 同士なら、ファイル名の日時が古い方を比較基準にします。
    同種の 3 件がいずれも before または after と日時を含む場合、ファイル名の日時順に比較します。

.PARAMETER BeforeFiles
    試験前 (ベースライン) の .hprof または .txt ファイルパス (複数指定可)。
    Before 同士の 2 時点比較では、この引数に両方のファイルを指定できます。

.PARAMETER DuringFiles
    試験中 (ピーク/負荷中) の .hprof または .txt ファイルパス (複数指定可)。

.PARAMETER AfterFiles
    試験後 (クールダウン/GC後) の .hprof または .txt ファイルパス (複数指定可)。
    After 同士の 2 時点比較では、この引数に両方のファイルを指定できます。

.PARAMETER ManifestPath
    スナップショット順序・フェーズを明示定義する JSON マニフェストのパス。

.PARAMETER ZipPath
    ヒープダンプ (.hprof) / クラスヒストグラム (.txt) を含む ZIP アーカイブのパス。
    ZIP 内の perf ディレクトリ配下 (深い階層・入れ子 ZIP を含む) の
    heap_before_*.hprof / heap_after_*.hprof / heap_histogram_before_*.txt / heap_histogram_after_*.txt を
    自動認識し、ダイアログで解析対象を選択できます。

.PARAMETER Interactive
    コマンドラインで指定可能な全機能・オプションを GUI で選択できる実行設定ランチャーダイアログを表示します。
    Analyze-HeapDumps.bat のダブルクリック時、または入力パラメータ (-ZipPath / -InputDir / -BeforeFiles /
    -DuringFiles / -AfterFiles / -ManifestPath) をすべて省略して対話環境で起動した場合も自動的に表示されます。

.PARAMETER NoDialog
    GUI ダイアログを表示せずにバッチ実行します。-ZipPath 指定時は最初に検出された起点フォルダの
    全対象ファイルを自動選択して解析します (バッチ実行・自動テスト向け)。

.PARAMETER OutputPath
    出力する Excel (.xlsx) ファイルパス。省略時は .\output\HeapLeakReport_<日時>.xlsx。

.PARAMETER ConfigPath
    解析設定 JSON ファイルパス (省略時は config\analysis-config.sample.json)。

.PARAMETER AppPackagePrefixes
    分析対象 WAR アプリの Java パッケージプレフィックス (例: 'com.mycompany.','jp.co.example.')。
    HPROF 入力時は JBoss ModuleClassLoader (deployment.*.war) からも自動判別されます。

.PARAMETER AnalysisMode
    HPROF グラフ解析モード: Auto (推奨), Full, Pruned (葉配列省略), Streaming (超大規模向け)。

.PARAMETER MaxGraphObjects
    Dominator Tree をフル構築する最大オブジェクト数 (既定: 22,000,000)。

.PARAMETER EclipseMatPath
    Windows 11 環境に展開した Eclipse MAT (Memory Analyzer Tool 1.17.0) のフルパス (任意)。
    展開先フォルダまたは ParseHeapDump.bat / MemoryAnalyzer.exe のフルパスを指定すると、
    Eclipse MAT による詳細解析を実行して「10_Eclipse_MAT分析結果」シートを追加します。
    指定パスに Eclipse MAT が配置されていない場合は警告を出力し、通常分析のみへフォールバックします。

.PARAMETER Java8Path
    Eclipse 同梱の JDK 8 の bin\java.exe のフルパス (任意)。JDK ルート、bin、jhat.exe も指定可。
    jhat の集計結果を「java8_jhat分析結果」シートに追加します。利用できない場合は警告して通常分析を続行します。

.PARAMETER ExcelEngine
    Excel 出力エンジン: Com (既定・Microsoft Excel COM), Auto (COM試行→OpenXml自動切替), OpenXml (Excel不要)。

.PARAMETER ExportJsonSummary
    Excel と同じフォルダに解析サマリー JSON も併せて出力します。

.PARAMETER OpenReport
    完了後に生成した Excel ファイルを既定アプリで開きます。

.EXAMPLE
    .\Analyze-HeapDumps.ps1 -InputDir .\dumps\perf_run_01 -AppPackagePrefixes "com.example.","jp.co.myapp."

.EXAMPLE
    .\Analyze-HeapDumps.ps1 -BeforeFiles .\before.hprof,.\before_histo.txt -DuringFiles .\during_histo.txt -AfterFiles .\after.hprof,.\after_histo.txt -OutputPath .\report.xlsx

.EXAMPLE
    .\Analyze-HeapDumps.ps1 -ZipPath .\perf_dumps_20261215.zip -AppPackagePrefixes "com.example." -OpenReport

.EXAMPLE
    .\Analyze-HeapDumps.ps1 -Interactive
#>
[CmdletBinding()]
param(
    [string]$InputDir = '',
    [string[]]$BeforeFiles = @(),
    [string[]]$DuringFiles = @(),
    [string[]]$AfterFiles = @(),
    [string]$ManifestPath = '',
    [string]$ZipPath = '',
    [string[]]$ZipEntryPaths = @(),
    [switch]$Interactive,
    [switch]$NoDialog,
    [switch]$Recurse,
    [string]$OutputPath = '',
    [string]$ConfigPath = '',
    [string[]]$AppPackagePrefixes = @(),
    [ValidateSet('Auto', 'Full', 'Pruned', 'Streaming')]
    [string]$AnalysisMode = '',
    [int]$MaxGraphObjects = 0,
    [string]$EclipseMatPath = '',
    [ValidateSet('Com', 'Auto', 'OpenXml')]
    [string]$ExcelEngine = '',
    [switch]$NoCharts,
    [switch]$ExportJsonSummary,
    [switch]$OpenReport,
    [switch]$ForceRecompile,
    [string]$Java8Path = ''
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Get-SafeCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    if ($Value -is [System.Collections.ICollection]) { return $Value.Count }
    $p = $Value.PSObject.Properties['Count']
    if ($null -ne $p -and $null -ne $p.Value) { return [int]$p.Value }
    return @($Value).Count
}

function Get-OptionalProp {
    param($Object, [string]$Name, $Default = $null)
    if ($null -eq $Object) { return $Default }
    if ($Object -is [System.Collections.IDictionary]) {
        if ($Object.Contains($Name)) { return $Object[$Name] }
        return $Default
    }
    $p = $Object.PSObject.Properties[$Name]
    if ($null -ne $p) { return $p.Value }
    return $Default
}

function ConvertTo-SnapshotJson {
    # timestampUtc is the time that ordered the snapshot (null when the HPROF header was out of
    # range); timestampSource says where it came from; acquisitionTimestampUtc is the HPROF header
    # or manifest time, kept when a same-label pair was ordered by the file name times.
    param($Snapshot, [hashtable]$ZipEntries)
    $epoch = [DateTime]::new(1970, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)
    $hasTime = $Snapshot.TimestampSource -ne 'Unknown' -and $Snapshot.TimestampUtc -gt $epoch
    return [PSCustomObject]@{
        fileName                = $Snapshot.FileName
        phase                   = $Snapshot.Phase
        sourceType              = $Snapshot.SourceType
        zipEntry                = $ZipEntries[$Snapshot.FilePath]
        timestampUtc            = $(if ($hasTime) { $Snapshot.TimestampUtc.ToString('o') } else { $null })
        timestampSource         = $Snapshot.TimestampSource
        acquisitionTimestampUtc = $(if ($Snapshot.HasAcquisitionTimestamp) { $Snapshot.AcquisitionTimestampUtc.ToString('o') } else { $null })
    }
}

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$coreDir    = Join-Path $scriptRoot 'src\core'
$psModDir   = Join-Path $scriptRoot 'src\powershell'
$cacheDir   = Join-Path $scriptRoot '.cache'

# モジュールロード
Import-Module (Join-Path $psModDir 'EngineLoader.psm1')      -Force
Import-Module (Join-Path $psModDir 'InputDiscovery.psm1')    -Force
Import-Module (Join-Path $psModDir 'ZipInputDiscovery.psm1') -Force
Import-Module (Join-Path $psModDir 'Java8JhatRunner.psm1')  -Force
Import-Module (Join-Path $psModDir 'LauncherDialog.psm1')    -Force
Import-Module (Join-Path $psModDir 'ExcelComReport.psm1')    -Force
Import-Module (Join-Path $psModDir 'OpenXmlReport.psm1')     -Force
Import-Module (Join-Path $psModDir 'EclipseMatRunner.psm1')  -Force

Write-Host '========================================================================' -ForegroundColor Cyan
Write-Host ' Java Heap Dump & Leak Analyzer (OpenJDK 21 / JBoss EAP 8.1.9 / ECS)' -ForegroundColor Cyan
Write-Host '========================================================================' -ForegroundColor Cyan

$effectiveInputDir           = $InputDir
$effectiveBeforeFiles        = @($BeforeFiles)
$effectiveDuringFiles        = @($DuringFiles)
$effectiveAfterFiles         = @($AfterFiles)
# ZIP entries whose phase could not be determined (phase inferred during discovery)
$effectiveUnlabeledFiles     = @()
$effectiveManifestPath       = $ManifestPath
$effectiveZipPath            = $ZipPath
$effectiveNoDialog           = [bool]$NoDialog.IsPresent
$effectiveRecurse            = [bool]$Recurse.IsPresent
$effectiveOutputPath         = $OutputPath
$effectiveConfigPath         = $ConfigPath
$effectiveAppPackagePrefixes = @($AppPackagePrefixes)
$effectiveAnalysisMode       = $AnalysisMode
$effectiveMaxGraphObjects    = $MaxGraphObjects
$effectiveEclipseMatPath     = $EclipseMatPath
$effectiveJava8Path          = $Java8Path
$effectiveExcelEngine        = $ExcelEngine
$effectiveNoCharts           = [bool]$NoCharts.IsPresent
$effectiveExportJsonSummary  = [bool]$ExportJsonSummary.IsPresent
$effectiveOpenReport         = [bool]$OpenReport.IsPresent
$effectiveForceRecompile     = [bool]$ForceRecompile.IsPresent
$zipTempRoot = ''

$isWindowsDesktop = ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) -and [Environment]::UserInteractive
$waitOnExit = ($env:HEAP_TOOL_WAIT_ON_EXIT -eq '1') -and $isWindowsDesktop
$didStartWork = $false
$exitCode = 0

try {
    if ((Get-SafeCount $ZipEntryPaths) -gt 0 -and (-not $ZipPath -or -not $NoDialog)) {
        throw '-ZipEntryPaths には -ZipPath と -NoDialog を併用してください。'
    }
    # 対話ランチャーダイアログによる機能・オプション選択
    $hasExplicitInput = (-not [string]::IsNullOrEmpty($effectiveInputDir)) -or
        ((Get-SafeCount $effectiveBeforeFiles) -gt 0) -or
        ((Get-SafeCount $effectiveDuringFiles) -gt 0) -or
        ((Get-SafeCount $effectiveAfterFiles) -gt 0) -or
        (-not [string]::IsNullOrEmpty($effectiveManifestPath)) -or
        (-not [string]::IsNullOrEmpty($effectiveZipPath))

    $shouldShowLauncher = (-not $effectiveNoDialog) -and ($Interactive.IsPresent -or (-not $hasExplicitInput))

    if ($shouldShowLauncher) {
        if ($isWindowsDesktop) {
            Write-Host '実行設定ダイアログを表示しています...' -ForegroundColor Cyan
            $initOpts = @{
                InputDir           = $effectiveInputDir
                BeforeFiles        = $effectiveBeforeFiles
                DuringFiles        = $effectiveDuringFiles
                AfterFiles         = $effectiveAfterFiles
                ManifestPath       = $effectiveManifestPath
                ZipPath            = $effectiveZipPath
                NoDialog           = $effectiveNoDialog
                Recurse            = $effectiveRecurse
                OutputPath         = $effectiveOutputPath
                ConfigPath         = $effectiveConfigPath
                AppPackagePrefixes = $effectiveAppPackagePrefixes
                AnalysisMode       = $effectiveAnalysisMode
                MaxGraphObjects    = $effectiveMaxGraphObjects
                EclipseMatPath     = $effectiveEclipseMatPath
                Java8Path          = $effectiveJava8Path
                ExcelEngine        = $effectiveExcelEngine
                NoCharts           = $effectiveNoCharts
                ExportJsonSummary  = $effectiveExportJsonSummary
                OpenReport         = $effectiveOpenReport
                ForceRecompile     = $effectiveForceRecompile
            }
            $launcherParams = Show-AnalyzerLauncherDialog -InitialOptions $initOpts -ScriptRoot $scriptRoot -InitialDirectory (Get-Location).Path
            if ($null -eq $launcherParams) {
                Write-Host '実行がキャンセルされました。処理を終了します。' -ForegroundColor Yellow
                return
            }

            $effectiveInputDir           = [string]$launcherParams.InputDir
            $effectiveBeforeFiles        = if ($null -ne $launcherParams.BeforeFiles) { @($launcherParams.BeforeFiles) } else { @() }
            $effectiveDuringFiles        = if ($null -ne $launcherParams.DuringFiles) { @($launcherParams.DuringFiles) } else { @() }
            $effectiveAfterFiles         = if ($null -ne $launcherParams.AfterFiles) { @($launcherParams.AfterFiles) } else { @() }
            $effectiveManifestPath       = [string]$launcherParams.ManifestPath
            $effectiveZipPath            = [string]$launcherParams.ZipPath
            $effectiveNoDialog           = [bool]$launcherParams.NoDialog
            $effectiveRecurse            = [bool]$launcherParams.Recurse
            $effectiveOutputPath         = [string]$launcherParams.OutputPath
            $effectiveConfigPath         = [string]$launcherParams.ConfigPath
            $effectiveAppPackagePrefixes = if ($null -ne $launcherParams.AppPackagePrefixes) { @($launcherParams.AppPackagePrefixes) } else { @() }
            $effectiveAnalysisMode       = [string]$launcherParams.AnalysisMode
            $effectiveMaxGraphObjects    = [int]$launcherParams.MaxGraphObjects
            $effectiveEclipseMatPath     = [string](Get-OptionalProp -Object $launcherParams -Name 'EclipseMatPath' -Default '')
            $effectiveJava8Path          = [string]$launcherParams.Java8Path
            $effectiveExcelEngine        = [string]$launcherParams.ExcelEngine
            $effectiveNoCharts           = [bool]$launcherParams.NoCharts
            $effectiveExportJsonSummary  = [bool]$launcherParams.ExportJsonSummary
            $effectiveOpenReport         = [bool]$launcherParams.OpenReport
            $effectiveForceRecompile     = [bool]$launcherParams.ForceRecompile

            Write-Host ("実行オプション: {0}" -f (Format-AnalyzerCommandPreview -Parameters $launcherParams)) -ForegroundColor Gray
        }
        elseif ($Interactive) {
            throw '非対話環境のため実行設定ダイアログを表示できません。-ZipPath と -NoDialog、または -InputDir / -BeforeFiles / -AfterFiles / -ManifestPath を指定してください。'
        }
    }

    # 設定ファイル読み込み (ダイアログでの変更を反映させるためダイアログ後に読み込み)
    $resolvedConfigPath = $effectiveConfigPath
    if ([string]::IsNullOrEmpty($resolvedConfigPath)) {
        $defaultCfg = Join-Path $scriptRoot 'config\analysis-config.sample.json'
        if (Test-Path -LiteralPath $defaultCfg) { $resolvedConfigPath = $defaultCfg }
    }
    $cfg = $null
    if (-not [string]::IsNullOrEmpty($resolvedConfigPath)) {
        if (-not (Test-Path -LiteralPath $resolvedConfigPath)) {
            # この時点で $resolvedConfigPath が空でないのは「明示指定された」場合のみ
            # (既定パスは存在する場合にだけ上で代入される)。存在しない明示パスを
            # 黙って無視すると、パスのタイポに気づけないままデフォルト設定の
            # レポートが出てしまうため、明示的にエラーにする。
            throw "指定された設定ファイルが見つかりません: $resolvedConfigPath"
        }
        $cfg = Get-Content -LiteralPath $resolvedConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
        # 設定 JSON が一部のセクション・キーしか持たない場合でも、StrictMode 下で
        # 「プロパティが見つかりません」エラーにならないよう、既知のキーを null で補完する
        $cfgSchema = [ordered]@{
            target         = @('environmentName', 'appPackagePrefixes', 'warNames', 'jbossPackagePrefixes', 'thirdPartyPackagePrefixes')
            phaseDetection = @('beforePatterns', 'duringPatterns', 'afterPatterns')
            analysis       = @('mode', 'maxGraphObjects', 'topSuspects', 'topHistogramClasses', 'topDominators', 'topStaticHolders', 'topCollections', 'minCollectionElements', 'minGrowthBytesForAlert', 'highUnreclaimedRatioThreshold', 'criticalLeakScoreThreshold', 'highLeakScoreThreshold', 'mediumLeakScoreThreshold', 'eclipseMatPath', 'java8Path')
            report         = @('excelEngine', 'includeCharts', 'fontName', 'maxGcRootPathDepth')
        }
        if ($null -eq $cfg -or $cfg -isnot [System.Management.Automation.PSCustomObject]) {
            throw "設定ファイルの内容が JSON オブジェクトではありません: $resolvedConfigPath"
        }
        foreach ($secName in $cfgSchema.Keys) {
            if ($null -eq $cfg.PSObject.Properties[$secName] -or $null -eq $cfg.$secName) {
                $cfg | Add-Member -NotePropertyName $secName -NotePropertyValue ([PSCustomObject]@{}) -Force
            }
            foreach ($key in $cfgSchema[$secName]) {
                if ($null -eq $cfg.$secName.PSObject.Properties[$key]) {
                    $cfg.$secName | Add-Member -NotePropertyName $key -NotePropertyValue $null
                }
            }
        }
    }

    $zipInputByPath = @{}
    $isCrossFolderComparison = $false
    if (-not [string]::IsNullOrEmpty($effectiveZipPath)) {
        if ($effectiveInputDir -or $effectiveManifestPath -or (Get-SafeCount $effectiveBeforeFiles) -gt 0 -or
            (Get-SafeCount $effectiveDuringFiles) -gt 0 -or (Get-SafeCount $effectiveAfterFiles) -gt 0) {
            throw 'ZIP 入力と外部のスナップショットは同じレポートに混在できません。別々に解析してください。'
        }
        Write-Host ("ZIP アーカイブを走査しています: {0}" -f $effectiveZipPath) -ForegroundColor Cyan
        $zipDiscovery = Find-ZipHeapDumpTargets -ZipPath $effectiveZipPath
        if ((Get-SafeCount $zipDiscovery.AllItems) -eq 0) {
            throw ("ZIP 内に解析対象ファイルが見つかりませんでした: {0}。対象パターン: heap_before_YYYYMMDD_HHMMSS.hprof / heap_after_YYYYMMDD_HHMMSS.hprof および同一起点フォルダ内の heap_histogram_before_YYYYMMDD_HHMMSS.txt / heap_histogram_after_YYYYMMDD_HHMMSS.txt" -f $zipDiscovery.ZipPath)
        }

        Write-Host ("ZIP 内から {0} フォルダ / {1} ファイルを自動認識しました。" -f (Get-SafeCount $zipDiscovery.Groups), (Get-SafeCount $zipDiscovery.AllItems)) -ForegroundColor Green

        $selectedZipItems = $null
        if ((Get-SafeCount $ZipEntryPaths) -gt 0) {
            $selectedZipItems = @(Select-ZipTargetsByPath -DiscoveryResult $zipDiscovery -EntryPaths $ZipEntryPaths)
        }
        elseif ($effectiveNoDialog) {
            $selectedZipItems = @(Get-DefaultZipSelectedItems -DiscoveryResult $zipDiscovery)
        }
        else {
            if (-not $isWindowsDesktop) {
                throw '非対話環境のため解析対象選択ダイアログを表示できません。バッチ実行時は -NoDialog を指定してください。'
            }
            $selectedZipItems = Show-ZipTargetSelectionDialog -DiscoveryResult $zipDiscovery
            if ((Get-SafeCount $selectedZipItems) -eq 0) {
                Write-Host '解析対象の選択がキャンセルされました。処理を終了します。' -ForegroundColor Yellow
                return
            }
        }

        Assert-ZipSingleCaptureGroup -SelectedTargets $selectedZipItems
        $isCrossFolderComparison = @($selectedZipItems | ForEach-Object { $_.BaseDir } | Sort-Object -Unique).Count -gt 1
        $didStartWork = $true
        Write-Host ("選択された {0} 件を ZIP から一時展開しています..." -f (Get-SafeCount $selectedZipItems)) -ForegroundColor Cyan
        $zipExtract = Expand-ZipSelectedTargets -ZipPath $zipDiscovery.ZipPath -SelectedTargets @($selectedZipItems)
        $zipTempRoot = $zipExtract.TempRoot
        foreach ($extracted in $zipExtract.ExtractedFiles) {
            $zipInputByPath[$extracted.FilePath] = $extracted.NormalizedEntryPath
        }
        if ((Get-SafeCount $zipExtract.BeforeFiles) -gt 0) {
            $effectiveBeforeFiles = @($effectiveBeforeFiles + @($zipExtract.BeforeFiles))
        }
        $duringProp = $zipExtract.PSObject.Properties['DuringFiles']
        if ($null -ne $duringProp -and $null -ne $duringProp.Value -and (Get-SafeCount $duringProp.Value) -gt 0) {
            $effectiveDuringFiles = @($effectiveDuringFiles + @($duringProp.Value))
        }
        if ((Get-SafeCount $zipExtract.AfterFiles) -gt 0) {
            $effectiveAfterFiles = @($effectiveAfterFiles + @($zipExtract.AfterFiles))
        }
        $unlabeledProp = $zipExtract.PSObject.Properties['UnlabeledFiles']
        if ($null -ne $unlabeledProp -and $null -ne $unlabeledProp.Value -and (Get-SafeCount $unlabeledProp.Value) -gt 0) {
            $effectiveUnlabeledFiles = @($unlabeledProp.Value)
        }
    }

    $didStartWork = $true

    # 同じファイルをマニフェスト・-BeforeFiles/-DuringFiles/-AfterFiles で 2 回以上指定した場合は、件数に関係なく止める
    # (例: マニフェストの Before と After に同じ path、マニフェストの Before と -AfterFiles に同じファイル、
    #  -BeforeFiles B -AfterFiles B に別のファイルを含む -InputDir を加えた場合。黙って片方を無視しない)
    $dupFile = Find-DuplicateSnapshotPath `
        -BeforeFiles $effectiveBeforeFiles `
        -DuringFiles $effectiveDuringFiles `
        -AfterFiles $effectiveAfterFiles `
        -UnlabeledFiles $effectiveUnlabeledFiles `
        -ManifestPath $effectiveManifestPath
    if ($null -ne $dupFile) {
        throw ("同一のファイルが Before と After (または複数フェーズ) に指定されています: {0}。Before/After 比較には異なる 2 ファイルが必要です。" -f $dupFile)
    }

    # 入力ファイル探索
    $phaseCfg = Get-OptionalProp -Object $cfg -Name 'phaseDetection'
    $inputs = @(Get-SnapshotInputs `
        -InputDir $effectiveInputDir `
        -BeforeFiles $effectiveBeforeFiles `
        -DuringFiles $effectiveDuringFiles `
        -AfterFiles $effectiveAfterFiles `
        -UnlabeledFiles $effectiveUnlabeledFiles `
        -ManifestPath $effectiveManifestPath `
        -Recurse:$effectiveRecurse `
        -PhaseConfig $phaseCfg)

    $inputCount = Get-SafeCount $inputs
    if ($isCrossFolderComparison -and $inputCount -eq 3 -and -not $inputs[0].IsDatedTriple) {
        throw 'ZIP の複数フォルダをまたぐ3時点比較の順序を確認できません。ファイル名とフェーズ設定を確認してください。'
    }
    if ($inputCount -eq 0) {
        throw '解析対象の .hprof / .hprof.gz または GC.class_histogram (.txt) ファイルが見つかりませんでした。-ZipPath / -InputDir または -BeforeFiles/-DuringFiles/-AfterFiles を指定してください。'
    }

    # 解析候補を 2 件以上指定 (-BeforeFiles/-DuringFiles/-AfterFiles・-ManifestPath・-InputDir 内の候補ファイル) したのに
    # 有効な入力が 1 件しか残らない場合は、比較できない理由を示して中止する
    # (従来は単一スナップショット解析に黙って切り替わり、Before だけの結果が試験後の結果のように出力されていた)
    $requestedFiles = @(Get-SnapshotCandidatePaths `
        -InputDir $effectiveInputDir `
        -BeforeFiles $effectiveBeforeFiles `
        -DuringFiles $effectiveDuringFiles `
        -AfterFiles $effectiveAfterFiles `
        -UnlabeledFiles $effectiveUnlabeledFiles `
        -ManifestPath $effectiveManifestPath `
        -Recurse:$effectiveRecurse)
# マニフェスト・明示指定どうしの重複は冒頭の Find-DuplicateSnapshotPath で止めている。
# $requestedFiles は -InputDir 由来の重複だけ除去済み (同じファイルを明示指定と -InputDir の両方で指定しても 1 件)
$requestedCount = Get-SafeCount $requestedFiles
if ($requestedCount -ge 2 -and $inputCount -lt 2) {
    throw ("指定された {0} 件のうち解析できる入力が {1} 件のみのため、Before/After 比較ができません。空ファイル・未対応形式・ヒストグラムヘッダ未検出のファイルがないか、上記の警告を確認してください。" -f $requestedCount, $inputCount)
}

# Never substitute an inferred endpoint when an explicitly requested file was skipped.
$resolvedFiles = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
foreach ($it in $inputs) { [void]$resolvedFiles.Add($it.FilePath) }
$explicitFiles = @(Get-SnapshotRequestedPaths -BeforeFiles $effectiveBeforeFiles -DuringFiles $effectiveDuringFiles -AfterFiles $effectiveAfterFiles -UnlabeledFiles $effectiveUnlabeledFiles -ManifestPath $effectiveManifestPath)
foreach ($path in $explicitFiles) {
    if (-not $resolvedFiles.Contains($path)) {
        throw "明示指定した入力ファイルを解析できません: $path。比較対象を置き換えずに中止します。"
    }
}

Write-Host ("検出された入力スナップショット: {0} 件" -f $inputCount) -ForegroundColor Green
for ($i = 0; $i -lt $inputCount; $i++) {
    $it = $inputs[$i]
    $role = if ($it.PairPhase) { "$($it.PairPhase) (元ラベル)" } else { $it.Phase }
    Write-Host ("  [{0}] ({1,-6}) [{2,-9}] {3}" -f ($i + 1), $role, $it.SourceType, $it.FileName)
}

# Resolve destinations before opening a workbook or starting MAT. A report must not replace an input.
if ([string]::IsNullOrEmpty($effectiveOutputPath)) {
    $effectiveOutputPath = Join-Path (Join-Path $scriptRoot 'output') ("HeapLeakReport_{0}.xlsx" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
}
$effectiveOutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($effectiveOutputPath)
if (-not [string]::Equals([IO.Path]::GetExtension($effectiveOutputPath), '.xlsx', [StringComparison]::OrdinalIgnoreCase)) {
    throw "出力先には .xlsx ファイルを指定してください: $effectiveOutputPath"
}
$jsonOut = if ($effectiveExportJsonSummary) { [IO.Path]::ChangeExtension($effectiveOutputPath, '.summary.json') } else { '' }
foreach ($protected in @($inputs.FilePath) + @($resolvedConfigPath, $effectiveManifestPath, $effectiveZipPath)) {
    if ([string]::IsNullOrWhiteSpace([string]$protected)) { continue }
    $fullProtected = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath([string]$protected)
    if ([string]::Equals($fullProtected, $effectiveOutputPath, [StringComparison]::OrdinalIgnoreCase) -or
        [string]::Equals($fullProtected, $jsonOut, [StringComparison]::OrdinalIgnoreCase)) {
        throw "出力先と入力ファイルが同一です。別のレポート名を指定してください: $fullProtected"
    }
}

# コア C# 5.0 エンジンロード
Write-Host "`n[1/4] 高速解析エンジン (C# 5.0 / .NET Framework) を初期化しています..." -ForegroundColor Yellow
Initialize-HeapDumpEngine -CoreSourceDir $coreDir -CacheDir $cacheDir -ForceRecompile:$effectiveForceRecompile

# AnalysisOptions 構築
$aOpts = New-Object JavaHeapDumpTool.AnalysisOptions
$cfgAnalysis = Get-OptionalProp -Object $cfg -Name 'analysis'
if ($null -ne $cfgAnalysis) {
    $vMode = Get-OptionalProp -Object $cfgAnalysis -Name 'mode'
    if (-not [string]::IsNullOrEmpty([string]$vMode)) { $aOpts.Mode = [string]$vMode }
    $vMaxG = Get-OptionalProp -Object $cfgAnalysis -Name 'maxGraphObjects' -Default 0
    if ($vMaxG -gt 0) { $aOpts.MaxGraphObjects = [int]$vMaxG }
    $vTopD = Get-OptionalProp -Object $cfgAnalysis -Name 'topDominators' -Default 0
    if ($vTopD -gt 0) { $aOpts.TopDominators = [int]$vTopD }
    $vTopS = Get-OptionalProp -Object $cfgAnalysis -Name 'topStaticHolders' -Default 0
    if ($vTopS -gt 0) { $aOpts.TopStaticHolders = [int]$vTopS }
    $vTopC = Get-OptionalProp -Object $cfgAnalysis -Name 'topCollections' -Default 0
    if ($vTopC -gt 0) { $aOpts.TopCollections = [int]$vTopC }
    $vMinC = Get-OptionalProp -Object $cfgAnalysis -Name 'minCollectionElements' -Default 0
    if ($vMinC -gt 0) { $aOpts.MinCollectionElements = [int]$vMinC }
}
$cfgReport = Get-OptionalProp -Object $cfg -Name 'report'
$vMaxDepth = Get-OptionalProp -Object $cfgReport -Name 'maxGcRootPathDepth' -Default 0
if ($vMaxDepth -gt 0) {
    $aOpts.MaxGcRootPathDepth = [int]$vMaxDepth
}
$cfgTarget = Get-OptionalProp -Object $cfg -Name 'target'
if ($null -ne $cfgTarget) {
    $vAppP = Get-OptionalProp -Object $cfgTarget -Name 'appPackagePrefixes'
    if ($null -ne $vAppP) { $aOpts.AppPackagePrefixes = [string[]]@($vAppP) }
    $vJbossP = Get-OptionalProp -Object $cfgTarget -Name 'jbossPackagePrefixes'
    if ($null -ne $vJbossP) { $aOpts.JBossPackagePrefixes = [string[]]@($vJbossP) }
    $vThirdP = Get-OptionalProp -Object $cfgTarget -Name 'thirdPartyPackagePrefixes'
    if ($null -ne $vThirdP) { $aOpts.ThirdPartyPackagePrefixes = [string[]]@($vThirdP) }
}
if ((Get-SafeCount $effectiveAppPackagePrefixes) -gt 0) { $aOpts.AppPackagePrefixes = $effectiveAppPackagePrefixes }
if (-not [string]::IsNullOrEmpty($effectiveAnalysisMode)) { $aOpts.Mode = $effectiveAnalysisMode }
if ($effectiveMaxGraphObjects -gt 0) { $aOpts.MaxGraphObjects = $effectiveMaxGraphObjects }

# 各スナップショットの解析実行
Write-Host "`n[2/4] スナップショットを解析しています..." -ForegroundColor Yellow
$hprofAnalyzer = New-Object JavaHeapDumpTool.HprofAnalyzer($aOpts)
$snapshotList = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'

for ($i = 0; $i -lt $inputCount; $i++) {
    $it = $inputs[$i]
    $pct = [int](100.0 * $i / $inputCount)
    Write-Progress -Activity 'Java ヒープダンプ解析中' -Status ("[{0}/{1}] {2} ({3})" -f ($i + 1), $inputCount, $it.FileName, $it.SourceType) -PercentComplete $pct

    $inputPhase = if ($it.PairPhase) { $it.PairPhase } else { $it.Phase }
    if ($it.SourceType -eq 'HPROF') {
        Write-Host ("  -> HPROF解析開始: {0} (Phase={1}, Mode={2})..." -f $it.FileName, $inputPhase, $aOpts.Mode)
        try {
            $hRes = $hprofAnalyzer.Analyze($it.FilePath, $inputPhase, $it.SnapshotId)
        }
        catch {
            # 元の例外 (スタックトレース・型) を InnerException として保持する
            throw (New-Object System.Exception(("HPROF の解析に失敗しました: {0} (Phase={1}): {2}" -f $it.FilePath, $inputPhase, $_.Exception.Message), $_.Exception))
        }
        $snap = [JavaHeapDumpTool.HistogramParser]::FromHprofResult($hRes)
        $snap.CaptureGroup = [string]$it.CaptureGroup
        $snap.HasReliableTimestamp = $snap.TimestampUtc -gt [DateTime]::new(1970, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)
        if ($snap.HasReliableTimestamp -and $it.HasManifestTimestamp -and
            [Math]::Abs(($snap.TimestampUtc - $it.TimestampUtc).TotalMinutes) -gt 5) {
            throw ("HPROF ヘッダーとマニフェストの採取時刻に矛盾があります: {0}。取得元と timestampUtc を確認してください。" -f $it.FileName)
        }
        $snap.SequenceOrder = $i + 1
        $snapshotList.Add($snap)
        Write-Host ("     完了: {0:0.00}s | Objects={1:N0} | Heap={2:0.00} MB | Mode={3} | WARs=[{4}]" -f `
            $hRes.ParseSeconds, $hRes.TotalObjects, ($hRes.TotalShallowBytes / 1MB), $hRes.AnalysisModeUsed, ([string]::Join(', ', [string[]]@($hRes.DetectedWars)))) -ForegroundColor Gray
    }
    else {
        Write-Host ("  -> Histogram解析開始: {0} (Phase={1})..." -f $it.FileName, $inputPhase)
        try {
            $snap = [JavaHeapDumpTool.HistogramParser]::ParseFile($it.FilePath, $inputPhase, $it.SnapshotId, $it.TimestampUtc, $aOpts)
        }
        catch {
            throw (New-Object System.Exception(("ヒストグラムの解析に失敗しました: {0} (Phase={1}): {2}" -f $it.FilePath, $inputPhase, $_.Exception.Message), $_.Exception))
        }
        $snap.CaptureGroup = [string]$it.CaptureGroup
        $snap.HasReliableTimestamp = [bool]$it.HasManifestTimestamp
        # Discovery chose the time from the manifest, else the file name, else the file's modification time.
        $snap.TimestampSource = if ($it.HasManifestTimestamp) { 'Manifest' } elseif ($it.HasFileNameTimestamp) { 'FileName' } else { 'LastWriteTime' }
        $snap.HasAcquisitionTimestamp = [bool]$it.HasManifestTimestamp
        $snap.SequenceOrder = $i + 1
        $snapshotList.Add($snap)
        Write-Host ("     完了: {0:0.00}s | Classes={1:N0} | Instances={2:N0} | Heap={3:0.00} MB" -f `
            $snap.ParseSeconds, $snap.ClassCount, $snap.TotalInstances, ($snap.TotalBytes / 1MB)) -ForegroundColor Gray
    }
}
Write-Progress -Activity 'Java ヒープダンプ解析中' -Completed

$orderNote = ''
if ($inputs[0].IsDatedTriple) {
    $names = @()
    $lastAcquired = $null
    $conflict = ''
    for ($j = 0; $j -lt 3; $j++) {
        $point = $snapshotList[$j]
        if ($point.HasAcquisitionTimestamp) {
            if ($null -ne $lastAcquired -and $lastAcquired -ge $point.AcquisitionTimestampUtc) {
                $source = if ($point.SourceType -eq 'HPROF') { 'HPROF ヘッダー' } else { 'マニフェスト' }
                $conflict = "$source の採取時刻と順序が一致しないため、ファイル名の日時を優先しました。"
            }
            $lastAcquired = $point.AcquisitionTimestampUtc
        }
        # Retain the header/manifest time separately. All three rows use one clock.
        $point.TimestampUtc = $inputs[$j].FileNameTimestampUtc
        $point.TimestampSource = 'FileName'
        $point.HasReliableTimestamp = $false
        $names += $(if ($zipInputByPath.ContainsKey($point.FilePath)) { $zipInputByPath[$point.FilePath] } else { $point.FileName })
    }
    if ($conflict) { Write-Warning $conflict }
    $orderNote = "3時点比較はファイル名の日時順です。Before → During → After は計測順を表します。$($names -join ' → ')。$conflict"
}
elseif ($inputCount -eq 2 -and $inputs[0].PairPhase) {
    $pairPhase = $inputs[0].PairPhase
    $conflict = ''
    if ($inputs[0].HasFileNameTimestamp -and $inputs[1].HasFileNameTimestamp) {
        # Discovery already ordered both files by name. Preserve corroborating
        # acquisition times in the audit sheet; never mix clocks between rows.
        $orderEvidence = 'ファイル名の日時'
        $bothVerified = $snapshotList[0].HasReliableTimestamp -and $snapshotList[1].HasReliableTimestamp
        if ($bothVerified -and $snapshotList[0].TimestampUtc -ge $snapshotList[1].TimestampUtc) {
            $source = if ($inputs[0].SourceType -eq 'HPROF') { 'HPROF ヘッダー' } else { 'マニフェスト' }
            $conflict = ("{0}の採取時刻（{1:o} → {2:o}）と順序が一致しないため、ファイル名の日時を優先しました。" -f $source, $snapshotList[0].TimestampUtc, $snapshotList[1].TimestampUtc)
            Write-Warning $conflict
        }
        if (-not $bothVerified -or $conflict) {
            # Both rows show the file name time that decided the order. A header or manifest time
            # stays in AcquisitionTimestampUtc and is shown beside it, not discarded.
            for ($j = 0; $j -lt 2; $j++) {
                $snapshotList[$j].TimestampUtc = $inputs[$j].FileNameTimestampUtc
                $snapshotList[$j].HasReliableTimestamp = $false
                $snapshotList[$j].TimestampSource = 'FileName'
            }
        }
    }
    elseif ($inputs[0].SourceType -eq 'HPROF') {
        if (-not ($snapshotList[0].HasReliableTimestamp -and $snapshotList[1].HasReliableTimestamp)) {
            throw "$pairPhase 同士の HPROF ヘッダーから比較順を確認できません。採取時刻を確認してください。"
        }
        $orderEvidence = 'HPROF ヘッダー'
    }
    elseif ($inputs[0].HasManifestTimestamp -and $inputs[1].HasManifestTimestamp) {
        $orderEvidence = 'マニフェストの採取時刻'
    }
    elseif ($isCrossFolderComparison -or $inputs[0].HasManifestTimestamp -or $inputs[1].HasManifestTimestamp -or
            $inputs[0].HasFileNameTimestamp -or $inputs[1].HasFileNameTimestamp) {
        throw "$pairPhase 同士の比較順を同じ基準で確認できません。両方のファイル名の日時、または両方の timestampUtc を確認してください。"
    }
    else {
        $orderEvidence = 'ファイル更新日時（コピー時刻の可能性があるため要確認）'
    }
    if ($snapshotList[0].TimestampUtc -eq $snapshotList[1].TimestampUtc) {
        throw "$pairPhase 同士の採取時刻が同時刻のため比較順を決められません。時刻を確認してください。"
    }
    if ($snapshotList[0].TimestampUtc -gt $snapshotList[1].TimestampUtc) {
        $snapshotList.Reverse()
    }
    $pairNames = @()
    for ($j = 0; $j -lt 2; $j++) {
        $pairSnapshot = $snapshotList[$j]
        $pairSnapshot.Phase = if ($j -eq 0) { 'Before' } else { 'After' }
        $pairSnapshot.SequenceOrder = $j + 1
        if ($null -ne $pairSnapshot.HprofDetail) { $pairSnapshot.HprofDetail.Phase = $pairSnapshot.Phase }
        $pairNames += $(if ($zipInputByPath.ContainsKey($pairSnapshot.FilePath)) {
            $zipInputByPath[$pairSnapshot.FilePath]
        } else { $pairSnapshot.FileName })
    }
    $orderNote = "元ラベルは両方 $pairPhase です。${orderEvidence}で確認し、古い方を比較基準 Before ($($pairNames[0]))、新しい方を After ($($pairNames[1])) としました。${conflict}同じ JVM・負荷条件での比較か確認してください。"
}

# 時系列比較＆リークスコアリング
Write-Host "`n[3/4] 時系列比較・WAR帰属統合・リークスコアリングを実行しています..." -ForegroundColor Yellow
$sOpts = New-Object JavaHeapDumpTool.ScoringOptions
$vEnvName = Get-OptionalProp -Object $cfgTarget -Name 'environmentName'
if (-not [string]::IsNullOrEmpty([string]$vEnvName)) {
    $sOpts.EnvironmentName = [string]$vEnvName
}
if ($null -ne $cfgAnalysis) {
    $vTopSus = Get-OptionalProp -Object $cfgAnalysis -Name 'topSuspects' -Default 0
    if ($vTopSus -gt 0) { $sOpts.TopSuspects = [int]$vTopSus }
    $vTopHist = Get-OptionalProp -Object $cfgAnalysis -Name 'topHistogramClasses' -Default 0
    if ($vTopHist -gt 0) { $sOpts.TopHistogramClasses = [int]$vTopHist }
    $vMinG = Get-OptionalProp -Object $cfgAnalysis -Name 'minGrowthBytesForAlert' -Default 0
    if ($vMinG -gt 0) { $sOpts.MinGrowthBytesForAlert = [long]$vMinG }
    $vUnr = Get-OptionalProp -Object $cfgAnalysis -Name 'highUnreclaimedRatioThreshold' -Default 0
    if ($vUnr -gt 0) { $sOpts.HighUnreclaimedRatioThreshold = [double]$vUnr }
    $vCrit = Get-OptionalProp -Object $cfgAnalysis -Name 'criticalLeakScoreThreshold' -Default 0
    if ($vCrit -gt 0) { $sOpts.CriticalThreshold = [int]$vCrit }
    $vHigh = Get-OptionalProp -Object $cfgAnalysis -Name 'highLeakScoreThreshold' -Default 0
    if ($vHigh -gt 0) { $sOpts.HighThreshold = [int]$vHigh }
    $vMed = Get-OptionalProp -Object $cfgAnalysis -Name 'mediumLeakScoreThreshold' -Default 0
    if ($vMed -gt 0) { $sOpts.MediumThreshold = [int]$vMed }
}

$sOpts.IndependentCapturePair = $isCrossFolderComparison
try {
    $report = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($snapshotList, $sOpts)
}
catch {
    # Show the engine's own message (why the comparison stopped) instead of PowerShell's
    # generic "例外が発生しました" wrapper; keep the original exception as InnerException.
    $cause = if ($null -ne $_.Exception.InnerException) { $_.Exception.InnerException } else { $_.Exception }
    throw (New-Object System.Exception($cause.Message, $cause))
}
if ($orderNote) { $report.AnalysisNotes.Insert(0, $orderNote) }

# A missing middle measurement must not be reported as a drop to zero.
$middle = $null
if ($inputCount -eq 3 -and $report.HasDuringPhase) {
    $middle = $report.Snapshots[$report.PeakDuringSnapshotIndex]
}
if ((Get-SafeCount $report.Snapshots) -ge 2) {
    $indices = @($report.BeforeSnapshotIndex, $report.AfterSnapshotIndex)
    if ($null -ne $middle) { $indices += $report.PeakDuringSnapshotIndex }
    foreach ($chkIdx in $indices) {
        $chkSnap = $report.Snapshots[$chkIdx]
        if ($chkSnap.ClassCount -eq 0) {
            throw ("{0} スナップショット '{1}' からクラス行を 1 件も読み取れませんでした (空のヒストグラム・取得失敗の可能性)。Before/After を比較できないため中止します。" -f $chkSnap.Phase, $chkSnap.FileName)
        }
    }
}

# Eclipse MAT オプション詳細解析 (指定時のみ実行・未配置時は警告のうえ通常分析へフォールバック)
if ([string]::IsNullOrWhiteSpace($effectiveEclipseMatPath)) {
    $vMat = Get-OptionalProp -Object $cfgAnalysis -Name 'eclipseMatPath'
    if (-not [string]::IsNullOrWhiteSpace([string]$vMat)) {
        $effectiveEclipseMatPath = [string]$vMat
    }
}
if ($isCrossFolderComparison -and -not [string]::IsNullOrWhiteSpace($effectiveEclipseMatPath)) {
    $report.AnalysisNotes.Add('異なる ZIP フォルダの参考比較では Eclipse MAT のリーク差分判定も実行しません。')
}
elseif (-not [string]::IsNullOrWhiteSpace($effectiveEclipseMatPath)) {
    Write-Host ("`n[3.5/4] Eclipse MAT 詳細解析を実行しています: {0}" -f $effectiveEclipseMatPath) -ForegroundColor Yellow
    $matResult = Invoke-EclipseMatAnalysis -EclipseMatPath $effectiveEclipseMatPath -Report $report
    $report.EclipseMatResult = $matResult
    if ($null -ne $matResult -and $matResult.HasData) {
        $report.AnalysisNotes.Add(("Eclipse MAT 詳細比較分析を実行し、10_Eclipse_MAT分析結果 シートを追加しました (所要: {0:0.0}秒)。" -f $matResult.ExecutionSeconds))
        if ($matResult.IsSeries) {
            $report.AnalysisNotes.Add($matResult.IntervalStatus)
            if ($matResult.WarningMessage) {
                $report.AnalysisNotes.Add($matResult.WarningMessage)
                Write-Warning $matResult.WarningMessage
            }
        }
        Write-Host ("     Eclipse MAT 解析完了: 容疑者={0}件 / 上位コンポーネント比較={1}件 ({2:0.0}s)" -f $matResult.Suspects.Count, $matResult.Components.Count, $matResult.ExecutionSeconds) -ForegroundColor Green
    }
    elseif ($null -ne $matResult -and -not [string]::IsNullOrWhiteSpace($matResult.WarningMessage)) {
        $report.AnalysisNotes.Add(('【Eclipse MAT フォールバック】 ' + $matResult.WarningMessage))
    }
}

# Run against the validated HPROF endpoints, before ZIP cleanup. jhat is
# supplemental evidence and must never change the normal leak score.
if ([string]::IsNullOrWhiteSpace($effectiveJava8Path)) {
    $effectiveJava8Path = [string](Get-OptionalProp -Object $cfgAnalysis -Name 'java8Path')
}
if (-not [string]::IsNullOrWhiteSpace($effectiveJava8Path)) {
    Write-Host 'Java 8 jhat の追加分析を実行しています...' -ForegroundColor Yellow
    $jhat = Invoke-Java8JhatAnalysis -Java8Path $effectiveJava8Path -Report $report -TopClasses $sOpts.TopHistogramClasses
    $report.JhatResult = $jhat
    if ($jhat.HasData) {
        $report.AnalysisNotes.Add(('java8_jhat分析結果 シートを追加しました。' + $jhat.Subtitle))
        Write-Host ("  -> jhat 完了  {0}" -f $jhat.Section) -ForegroundColor Green
    } else {
        $report.AnalysisNotes.Insert(0, $jhat.WarningMessage)
    }
}

$effectiveEngine = $effectiveExcelEngine
if ([string]::IsNullOrEmpty($effectiveEngine)) {
    $vEng = Get-OptionalProp -Object $cfgReport -Name 'excelEngine'
    if (-not [string]::IsNullOrEmpty([string]$vEng)) {
        $effectiveEngine = [string]$vEng
    }
    else {
        $effectiveEngine = 'Com'
    }
}
$vFont = Get-OptionalProp -Object $cfgReport -Name 'fontName'
$fontName = if (-not [string]::IsNullOrEmpty([string]$vFont)) { [string]$vFont } else { 'Meiryo UI' }
$includeCharts = -not $effectiveNoCharts
$vIncCharts = Get-OptionalProp -Object $cfgReport -Name 'includeCharts'
if (-not $effectiveNoCharts -and $null -ne $vIncCharts) {
    $includeCharts = [bool]$vIncCharts
}

# Excel レポート生成
Write-Host ("`n[4/4] Excel レポートを出力しています (Engine={0})..." -f $effectiveEngine) -ForegroundColor Yellow
$finalExcelPath = ''
if ($effectiveEngine -eq 'Com') {
    $finalExcelPath = Export-HeapAnalysisExcelCom -Report $report -OutputPath $effectiveOutputPath -FontName $fontName -IncludeCharts $includeCharts
}
elseif ($effectiveEngine -eq 'OpenXml') {
    $finalExcelPath = Export-HeapAnalysisExcelOpenXml -Report $report -OutputPath $effectiveOutputPath -FontName $fontName -IncludeCharts $includeCharts
}
else {
    # Auto: COM を試し、Excel 未導入環境なら OpenXML へ自動フォールバック
    try {
        $finalExcelPath = Export-HeapAnalysisExcelCom -Report $report -OutputPath $effectiveOutputPath -FontName $fontName -IncludeCharts $includeCharts
    }
    catch {
        $posInfo = if ($null -ne $_.InvocationInfo -and -not [string]::IsNullOrEmpty($_.InvocationInfo.PositionMessage)) { ' | ' + ($_.InvocationInfo.PositionMessage.Trim() -replace '\r?\n', ' ') } else { '' }
        Write-Warning ("Excel COM で出力できなかったため OpenXML エンジンへフォールバックします: {0}{1}" -f $_.Exception.Message, $posInfo)
        $finalExcelPath = Export-HeapAnalysisExcelOpenXml -Report $report -OutputPath $effectiveOutputPath -FontName $fontName -IncludeCharts $includeCharts
    }
}

# オプション: JSON サマリー出力
if ($effectiveExportJsonSummary) {
    $summaryObj = [PSCustomObject]@{
        generatedAt        = $report.GeneratedAtLocal.ToString('o')
        environment        = $report.EnvironmentName
        overallVerdict     = $report.OverallVerdict
        overallVerdictJa   = $report.OverallVerdictJa
        detectedWars       = @($report.DetectedWars)
        baselineTotalMB    = [Math]::Round($report.BaselineTotalBytes / 1MB, 2)
        finalTotalMB       = [Math]::Round($report.FinalTotalBytes / 1MB, 2)
        netHeapGrowthMB    = $(if ($report.HasComparableShallow) { [Math]::Round($report.NetTotalHeapGrowthBytes / 1MB, 2) } else { $null })
        # Ratios are 0..2 (1.0 = 100%) here and in topSuspects; *Percent gives the same value in percent.
        unreclaimedRatio   = $(if ($report.HasTotalUnreclaimedRatio) { [Math]::Round($report.TotalUnreclaimedRatio, 6) } else { $null })
        unreclaimedPercent = $(if ($report.HasTotalUnreclaimedRatio) { [Math]::Round($report.TotalUnreclaimedRatio * 100.0, 1) } else { $null })
        retentionEvidenceSnapshot = $(if ($null -ne $report.PrimaryHprof) {
            [PSCustomObject]@{ fileName = $report.PrimaryHprof.FileName; phase = $report.PrimaryHprof.Phase; mode = $report.PrimaryHprof.AnalysisModeUsed }
        } else { $null })
        findingsCount      = (Get-SafeCount $report.Findings)
        topFindings        = @($report.Findings | Select-Object -First 10)
        topSuspects        = @($report.LeakSuspects | Select-Object -First 20 | Select-Object Rank, RiskLevel, LeakScore, ScoreBreakdown, Layer, ClassName, @{ Name = 'NetGrowthBytes'; Expression = { if ($report.HasComparableShallow) { $_.NetGrowthBytes } else { $null } } }, @{ Name = 'LatestRetainedBytes'; Expression = { if ($_.HasLatestRetained) { $_.LatestRetainedBytes } else { $null } } }, @{ Name = 'UnreclaimedRatio'; Expression = { if ($_.HasUnreclaimedRatio) { [Math]::Round($_.UnreclaimedRatio, 6) } else { $null } } }, @{ Name = 'UnreclaimedPercent'; Expression = { if ($_.HasUnreclaimedRatio) { [Math]::Round($_.UnreclaimedRatio * 100.0, 1) } else { $null } } }, SuspectedHolder, ShortestPathToGcRoot)
        comparisonMode     = $report.ComparisonMode
        hasDuringPhase     = $report.HasDuringPhase
        hasTrendMetrics    = $report.HasTrendMetrics
        hasComparableShallow = $report.HasComparableShallow
        beforeSnapshot     = $(if ((Get-SafeCount $report.Snapshots) -gt 0) { ConvertTo-SnapshotJson -Snapshot $report.Snapshots[$report.BeforeSnapshotIndex] -ZipEntries $zipInputByPath } else { $null })
        afterSnapshot      = $(if ((Get-SafeCount $report.Snapshots) -gt 0) { ConvertTo-SnapshotJson -Snapshot $report.Snapshots[$report.AfterSnapshotIndex] -ZipEntries $zipInputByPath } else { $null })
        analysisNotes      = @($report.AnalysisNotes)
        java8Jhat          = $(if ($null -ne $report.JhatResult) {
            [PSCustomObject]@{
                status         = $report.JhatResult.Status
                hasData        = $report.JhatResult.HasData
                version        = $report.JhatResult.Version
                before         = $report.JhatResult.Before
                after          = $report.JhatResult.After
                warningMessage = $report.JhatResult.WarningMessage
            }
        } else { $null })
        eclipseMat         = $(if ($null -ne $report.EclipseMatResult) {
            [PSCustomObject]@{
                status             = $report.EclipseMatResult.Status
                hasData            = $report.EclipseMatResult.HasData
                matInstallPath     = $report.EclipseMatResult.MatInstallPath
                hasSuspects2       = $report.EclipseMatResult.HasSuspects2Comparison
                suspectsCount      = (Get-SafeCount $report.EclipseMatResult.Suspects)
                componentsCount    = (Get-SafeCount $report.EclipseMatResult.Components)
                warningMessage     = $report.EclipseMatResult.WarningMessage
            }
        } else { $null })
    }
    if ($null -ne $middle) {
        $summaryObj | Add-Member -NotePropertyMembers ([ordered]@{
            duringSnapshot = ConvertTo-SnapshotJson -Snapshot $middle -ZipEntries $zipInputByPath
            duringTotalMB = [Math]::Round($middle.TotalBytes / 1MB, 2)
            deltaBeforeToDuringBytes = $middle.TotalBytes - $report.BaselineTotalBytes
            deltaDuringToAfterBytes = $report.FinalTotalBytes - $middle.TotalBytes
        })
    }
    if ($null -ne $report.JhatResult -and $null -ne $report.JhatResult.During) {
        $jhat = $report.JhatResult
        $summaryObj.java8Jhat | Add-Member -NotePropertyMembers ([ordered]@{
            during = $jhat.During
            deltaBeforeToDuringBytes = $jhat.During.Bytes - $jhat.Before.Bytes
            deltaDuringToAfterBytes = $jhat.After.Bytes - $jhat.During.Bytes
            deltaBeforeToDuringObjects = $jhat.During.Objects - $jhat.Before.Objects
            deltaDuringToAfterObjects = $jhat.After.Objects - $jhat.During.Objects
        })
    }
    if ($null -ne $report.EclipseMatResult -and $report.EclipseMatResult.IsSeries) {
        $mat = $report.EclipseMatResult
        $summaryObj.eclipseMat | Add-Member -NotePropertyMembers ([ordered]@{
            before = $mat.BeforeOverview
            during = $mat.DuringOverview
            after = $mat.AfterOverview
            hasBeforeToDuringSuspects2 = $mat.HasFirstSuspects2
            hasDuringToAfterSuspects2 = $mat.HasSecondSuspects2
            components = @($mat.Components | Select-Object Category, ComponentName, DetailNote, DeltaBeforeToDuringBytes, DeltaDuringToAfterBytes)
        })
    }
    $jsonStage = $jsonOut + '.' + [Guid]::NewGuid().ToString('N') + '.tmp'
    try {
        $summaryObj | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $jsonStage -Encoding UTF8 -ErrorAction Stop
        if ([IO.File]::Exists($jsonOut)) { [IO.File]::Replace($jsonStage, $jsonOut, [NullString]::Value) }
        else { [IO.File]::Move($jsonStage, $jsonOut) }
    }
    finally {
        if ([IO.File]::Exists($jsonStage)) {
            try { [IO.File]::Delete($jsonStage) } catch { Write-Warning "一時ファイルを削除できません: $jsonStage" }
        }
    }
    Write-Host ("JSON サマリー出力: {0}" -f $jsonOut) -ForegroundColor Gray
}

# コンソールサマリー表示
Write-Host "`n=========================================================================" -ForegroundColor Cyan
$vColor = switch ($report.OverallVerdict) {
    'CRITICAL' { 'Red' }
    'HIGH'     { 'Yellow' }
    'MEDIUM'   { 'DarkYellow' }
    default    { 'Green' }
}
Write-Host (" 総合判定        : {0}" -f $report.OverallVerdictJa) -ForegroundColor $vColor
$modeJa = switch ($report.ComparisonMode) {
    'BEFORE_AFTER' { '2時点比較 (Before → After)' }
    'INDEPENDENT_PAIR' { '参考差分 (異なる ZIP 採取元)' }
    'INDEPENDENT_SERIES' { '3時点の参考差分 (異なる ZIP 採取元)' }
    'REFERENCE_ONLY' { '参考表示 (同種の前後データなし)' }
    'TIME_SERIES'  { '時系列比較 (Before → During → After)' }
    default        { '単一スナップショット解析' }
}
Write-Host (" 比較モード      : {0}" -f $modeJa)
if ((Get-SafeCount $report.Snapshots) -ge 2) {
    Write-Host (" Before          : {0}" -f $report.Snapshots[$report.BeforeSnapshotIndex].FileName)
    if ($null -ne $middle) { Write-Host (" During          : {0}" -f $middle.FileName) }
    Write-Host (" After           : {0}" -f $report.Snapshots[$report.AfterSnapshotIndex].FileName)
}
if ($null -ne $middle) {
    Write-Host (" 総ヒープ推移    : {0} -> {1} ({2}) -> {3} ({4})  純増 {5}" -f `
        [JavaHeapDumpTool.ReportText]::FormatSize($report.BaselineTotalBytes, $false),
        [JavaHeapDumpTool.ReportText]::FormatSize($middle.TotalBytes, $false),
        [JavaHeapDumpTool.ReportText]::FormatSize(($middle.TotalBytes - $report.BaselineTotalBytes), $true),
        [JavaHeapDumpTool.ReportText]::FormatSize($report.FinalTotalBytes, $false),
        [JavaHeapDumpTool.ReportText]::FormatSize(($report.FinalTotalBytes - $middle.TotalBytes), $true),
        [JavaHeapDumpTool.ReportText]::FormatSize($report.NetTotalHeapGrowthBytes, $true))
}
elseif ($report.HasComparableShallow) {
    Write-Host (" 総ヒープ推移    : {0} -> {1} (純増 {2})" -f [JavaHeapDumpTool.ReportText]::FormatSize($report.BaselineTotalBytes, $false), [JavaHeapDumpTool.ReportText]::FormatSize($report.FinalTotalBytes, $false), [JavaHeapDumpTool.ReportText]::FormatSize($report.NetTotalHeapGrowthBytes, $true))
} else {
    Write-Host ' 総ヒープ純増    : N/A (比較可能な前後データなし)'
}
# Same text as the KPI on sheet 01, including the reason when it cannot be measured.
Write-Host (" 試験後 残存率   : {0}" -f [JavaHeapDumpTool.ReportText]::UnreclaimedKpi($report))
Write-Host (" 検出 WAR        : {0}" -f $(if ((Get-SafeCount $report.DetectedWars) -gt 0) { [string]::Join(', ', @($report.DetectedWars)) } else { '(なし)' }))
Write-Host (" 出力 Excel      : {0}" -f $finalExcelPath) -ForegroundColor Green
Write-Host "=========================================================================`n" -ForegroundColor Cyan

foreach ($note in $report.AnalysisNotes) {
    Write-Host ("[注記] {0}" -f $note) -ForegroundColor Yellow
}

if ((Get-SafeCount $report.Findings) -gt 0) {
    Write-Host '【最優先 調査対象 (TOP 5)】' -ForegroundColor White
    $topF = @($report.Findings | Select-Object -First 5)
    foreach ($f in $topF) {
        Write-Host ("  #{0} [{1}] {2} : {3}" -f $f.Priority, $f.Severity, $f.Category, $f.TargetProgram) -ForegroundColor $(if ($f.Severity -eq 'CRITICAL') { 'Red' } else { 'Yellow' })
        Write-Host ("     根拠: {0}" -f $f.EvidenceSummary) -ForegroundColor Gray
        Write-Host ("     経路: {0}" -f $f.RootCausePath) -ForegroundColor DarkGray
    }
}

if ($effectiveOpenReport) {
    try { Start-Process -FilePath $finalExcelPath }
    catch { Write-Warning ("レポートを開けませんでした: {0}" -f $_.Exception.Message) }
}
}
catch {
    if ($waitOnExit) {
        Write-Host ''
        Write-Host ('[ERROR] ' + $_.Exception.Message) -ForegroundColor Red
        if ($null -ne $_.Exception.InnerException -and $_.Exception.InnerException.Message -ne $_.Exception.Message) {
            Write-Host ('  詳細: ' + $_.Exception.InnerException.Message) -ForegroundColor DarkRed
        }
        if ($null -ne $_.InvocationInfo -and -not [string]::IsNullOrEmpty($_.InvocationInfo.PositionMessage)) {
            Write-Host ('  発生箇所: ' + $_.InvocationInfo.PositionMessage.Trim()) -ForegroundColor DarkGray
        }
        $exitCode = 1
    }
    else {
        throw
    }
}
finally {
    if (-not [string]::IsNullOrEmpty($zipTempRoot) -and (Test-Path -LiteralPath $zipTempRoot)) {
        Remove-Item -LiteralPath $zipTempRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}

if ($waitOnExit -and ($didStartWork -or $exitCode -ne 0)) {
    Write-Host ''
    Write-Host '何かキーを押すとウィンドウを閉じます...' -ForegroundColor DarkGray
    try {
        if (-not [Console]::IsInputRedirected) {
            [void][Console]::ReadKey($true)
        }
    }
    catch {
        # 非コンソールホスト等の場合は無視して終了
    }
}

if ($exitCode -ne 0) {
    exit $exitCode
}
