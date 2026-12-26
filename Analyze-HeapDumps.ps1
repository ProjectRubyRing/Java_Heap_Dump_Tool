#Requires -Version 5.1
<#
.SYNOPSIS
    OpenJDK 21 + JBoss EAP 8.1.9 (ECS) で動く WAR アプリのヒープダンプ (.hprof) と
    クラスヒストグラム (GC.class_histogram) から、メモリリークの調査レポートを Excel で出力します。

.DESCRIPTION
    性能試験の前・中・後に ECS Exec で取得した jcmd GC.heap_dump (.hprof / .hprof.gz) と
    jcmd GC.class_histogram (.txt / .txt.gz) を解析し、9 シートの Excel レポート (.xlsx) を作ります。
    Eclipse MAT や jhat を指定すると、その結果と図解のシート (10～14) も追加します。

    - 試験前・中・後の推移の比較と、リークスコアによる判定 (残存率・単調増加率)
    - HPROF の Dominator Tree (Lengauer-Tarjan) による保持量 (Retained Size) の算出
    - データの蓄積点 (Accumulation Point) と、GC Root からの最短経路 (フィールド名付き)
    - JBoss EAP 8.1.9 の ModuleClassLoader による WAR の自動判別と、ClassLoader リークの検出
    - static フィールドの保持、要素数の多いコレクション、Undertow の ThreadLocal、HTTP セッション、
      Weld CDI、Hibernate JPA、JDBC、ヒープ外メモリ (DirectByteBuffer) の診断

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
    HPROF グラフ解析モード: Auto (推奨), Full, Pruned (省メモリ・結果は Full と同じ),
    Streaming (超大規模向け・保持量は算出しない)。

.PARAMETER MaxGraphObjects
    Dominator Tree をフル構築する最大オブジェクト数 (既定: 22,000,000)。

.PARAMETER EclipseMatPath
    Windows 11 環境に展開した Eclipse MAT (Memory Analyzer Tool 1.17.0) のフルパス (任意)。
    展開先フォルダまたは ParseHeapDump.bat / MemoryAnalyzer.exe のフルパスを指定すると、
    Eclipse MAT による詳細解析を実行し、「10_Eclipse_MAT分析結果」シートを追加します。
    結果の図「12_Eclipse_MAT図解」と、容疑対象に何が入っているかを前後で並べた図「14_容疑対象_前後比較図」も追加します。
    指定したパスに Eclipse MAT がない場合は警告を表示し、通常の分析だけを行います。
    省略すると、実行設定ダイアログで保存した初期設定 (config\tool-paths.json) のパスを使います。
    初期設定もなければ、設定 JSON の analysis.eclipseMatPath を使います。'' を指定すると、初期設定を使いません。

.PARAMETER Java8Path
    Eclipse 同梱の JDK 8 の bin\java.exe のフルパス (任意)。JDK ルート、bin、jhat.exe も指定可。
    jhat の集計結果を「11_Java8_jhat分析結果」シートに追加します。利用できない場合は警告を表示し、通常の分析を続けます。
    結果の図「13_Java8_jhat図解」と、容疑対象に何が入っているかを前後で並べた図「14_容疑対象_前後比較図」も追加します。
    省略時の扱いは -EclipseMatPath と同じです (設定 JSON のキーは analysis.java8Path)。

.PARAMETER ExcelEngine
    レポートの保存方法: Com (既定。Microsoft Excel で保存), Auto (Excel で保存できなければ OpenXml に切り替え),
    OpenXml (Excel 不要)。どれを選んでも、レポートの内容は同じです。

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

function Get-ConfigChoice {
    # A mistyped setting must not silently select another behavior.
    param($Section, [string]$SectionName, [string]$Name, [string[]]$Allowed)
    $value = [string](Get-OptionalProp -Object $Section -Name $Name)
    if ($value -ne '' -and $value -notin $Allowed) {
        throw "設定 $SectionName.$Name には $($Allowed -join ' / ') のいずれかを指定してください: $value"
    }
    return $value
}

function ConvertTo-SnapshotJson {
    # timestampUtc is the time that ordered the snapshot (null when the HPROF header was out of
    # range); timestampSource says where it came from; acquisitionTimestampUtc is the HPROF header
    # or manifest time, kept when a pair or triple was ordered by the file names.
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
# The dialog uses the next three, so they are loaded before it.
Import-Module (Join-Path $psModDir 'ToolPathSettings.psm1')  -Force
Import-Module (Join-Path $psModDir 'Java8JhatRunner.psm1')   -Force
Import-Module (Join-Path $psModDir 'EclipseMatRunner.psm1')  -Force
Import-Module (Join-Path $psModDir 'LauncherDialog.psm1')    -Force
Import-Module (Join-Path $psModDir 'ExcelComReport.psm1')    -Force
Import-Module (Join-Path $psModDir 'OpenXmlReport.psm1')     -Force
Import-Module (Join-Path $psModDir 'SuspectDeepDive.psm1')   -Force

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

# The saved paths are the defaults of -EclipseMatPath and -Java8Path. An empty argument is not
# filled in: it says that the tool is not wanted this time.
$savedTools = Read-ToolPathSettings
$usesSavedMat = -not $PSBoundParameters.ContainsKey('EclipseMatPath')
$usesSavedJava8 = -not $PSBoundParameters.ContainsKey('Java8Path')
if ($usesSavedMat) { $effectiveEclipseMatPath = $savedTools.EclipseMatPath }
if ($usesSavedJava8) { $effectiveJava8Path = $savedTools.Java8Path }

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
            # The dialog may have changed or saved the paths.
            $savedTools = Read-ToolPathSettings
            $usesSavedMat = $effectiveEclipseMatPath -eq $savedTools.EclipseMatPath
            $usesSavedJava8 = $effectiveJava8Path -eq $savedTools.Java8Path

            Write-Host ("実行オプション: {0}" -f (Format-AnalyzerCommandPreview -Parameters $launcherParams)) -ForegroundColor Gray
        }
        elseif ($Interactive) {
            throw '非対話環境のため実行設定ダイアログを表示できません。-ZipPath と -NoDialog、または -InputDir / -BeforeFiles / -AfterFiles / -ManifestPath を指定してください。'
        }
    }
    elseif ($savedTools.Problem -and ($usesSavedMat -or $usesSavedJava8)) {
        # The dialog shows what is wrong with the file. Without it, stop here and not after a long
        # analysis that lacks the sheets of MAT and jhat.
        throw $savedTools.Problem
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
            analysis       = @('mode', 'maxGraphObjects', 'topSuspects', 'topHistogramClasses', 'topDominators', 'topStaticHolders', 'topCollections', 'minCollectionElements', 'minGrowthBytesForAlert', 'highUnreclaimedRatioThreshold', 'criticalLeakScoreThreshold', 'highLeakScoreThreshold', 'mediumLeakScoreThreshold', 'eclipseMatPath', 'java8Path', 'topSuspectDetails')
            report         = @('excelEngine', 'includeCharts', 'fontName', 'maxGcRootPathDepth', 'suspectValueDisplay')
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
            throw ("ZIP 内に解析対象ファイルが見つかりませんでした: {0}。HPROF またはヒストグラムのファイル名と格納先を確認してください。例: heap_before_20261215_100000.hprof、after_20261215_110000.txt" -f $zipDiscovery.ZipPath)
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

    # 探索と同時に明示指定の重複・読み飛ばしを検査し、同じマニフェストやフォルダの再読込を避ける。
    $phaseCfg = Get-OptionalProp -Object $cfg -Name 'phaseDetection'
    $inputs = @(Get-SnapshotInputs `
        -InputDir $effectiveInputDir `
        -BeforeFiles $effectiveBeforeFiles `
        -DuringFiles $effectiveDuringFiles `
        -AfterFiles $effectiveAfterFiles `
        -UnlabeledFiles $effectiveUnlabeledFiles `
        -ManifestPath $effectiveManifestPath `
        -Recurse:$effectiveRecurse `
        -ValidateRequestedFiles `
        -PhaseConfig $phaseCfg)

    $inputCount = Get-SafeCount $inputs
    if ($isCrossFolderComparison -and $inputCount -eq 3 -and -not $inputs[0].IsDatedTriple) {
        throw 'ZIP の複数フォルダをまたぐ3時点比較の順序を確認できません。ファイル名とフェーズ設定を確認してください。'
    }
    if ($inputCount -eq 0) {
        throw '解析対象の .hprof / .hprof.gz または GC.class_histogram (.txt) ファイルが見つかりませんでした。-ZipPath / -InputDir または -BeforeFiles/-DuringFiles/-AfterFiles を指定してください。'
    }

Write-Host ("検出された入力スナップショット: {0} 件" -f $inputCount) -ForegroundColor Green
for ($i = 0; $i -lt $inputCount; $i++) {
    $it = $inputs[$i]
    $role = if ($it.PairPhase) {
        "$($it.PairPhase) (元ラベル)"
    }
    elseif ($it.IsDatedTriple -and $it.FileName -match '(?i)(before|after)') {
        $origPhase = [Globalization.CultureInfo]::InvariantCulture.TextInfo.ToTitleCase($Matches[1].ToLowerInvariant())
        if ($origPhase -ne $it.Phase) { "$($it.Phase) (元:$origPhase)" } else { $it.Phase }
    }
    else {
        $it.Phase
    }
    Write-Host ("  [{0}] ({1,-6}) [{2,-9}] {3}" -f ($i + 1), $role, $it.SourceType, $it.FileName)
}

# 初期設定のパスは毎回使われるため、HPROF がない入力では使わない。MAT や jhat を呼ぶと、ヒストグラムだけの
# レポートにも毎回「利用できません」という注記が付く。今回だけ指定されたパスなら、従来どおり理由を示す。
if (@($inputs | Where-Object { $_.SourceType -eq 'HPROF' }).Count -eq 0) {
    if ($usesSavedMat) { $effectiveEclipseMatPath = '' }
    if ($usesSavedJava8) { $effectiveJava8Path = '' }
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
Write-Host "`n[1/4] 解析エンジンを準備しています..." -ForegroundColor Yellow
Initialize-HeapDumpEngine -CoreSourceDir $coreDir -CacheDir $cacheDir -ForceRecompile:$effectiveForceRecompile

# AnalysisOptions 構築
$aOpts = New-Object JavaHeapDumpTool.AnalysisOptions
$cfgAnalysis = Get-OptionalProp -Object $cfg -Name 'analysis'
if ($null -ne $cfgAnalysis) {
    $vMode = Get-ConfigChoice -Section $cfgAnalysis -SectionName 'analysis' -Name 'mode' -Allowed 'Auto', 'Full', 'Pruned', 'Streaming'
    if ($vMode) { $aOpts.Mode = $vMode }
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
$suspectValueDisplay = Get-ConfigChoice -Section $cfgReport -SectionName 'report' -Name 'suspectValueDisplay' -Allowed 'masked', 'hidden'
$configuredEngine = Get-ConfigChoice -Section $cfgReport -SectionName 'report' -Name 'excelEngine' -Allowed 'Com', 'Auto', 'OpenXml'
$effectiveEngine = if ($effectiveExcelEngine) { $effectiveExcelEngine } elseif ($configuredEngine) { $configuredEngine } else { 'Com' }
$excelInstalled = [Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT -and $null -ne [Type]::GetTypeFromProgID('Excel.Application')
if ($effectiveEngine -eq 'Com' -and -not $excelInstalled) {
    # The report could not be saved. Say so before the analysis, not after it.
    throw 'Microsoft Excel が見つからないため、-ExcelEngine Com では出力できません。Excel をインストールするか、-ExcelEngine OpenXml または Auto を指定してください。'
}
$suspectDetails = Get-OptionalProp -Object $cfgAnalysis -Name 'topSuspectDetails'
if ($null -eq $suspectDetails) { $suspectDetails = 5 }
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
$snapshotList = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
$hprofBatch = New-Object JavaHeapDumpTool.HprofBatch($aOpts)
$hprofInputs = @($inputs | Where-Object { $_.SourceType -eq 'HPROF' })
$hprofIndex = 0

try {
    foreach ($it in $hprofInputs) {
        $hprofBatch.Add($it.FilePath, $(if ($it.PairPhase) { $it.PairPhase } else { $it.Phase }), $it.SnapshotId)
    }
    $hprofBatch.Start()
    if ($hprofBatch.MaxParallel -gt 1) {
        Write-Host ("  -> HPROF {0} 件のうち最大 {1} 件を同時に解析します (空きメモリに合わせて調整)。" -f $hprofInputs.Count, $hprofBatch.MaxParallel) -ForegroundColor Gray
    }
    for ($i = 0; $i -lt $inputCount; $i++) {
        $it = $inputs[$i]
        $pct = [int](100.0 * $i / $inputCount)
        Write-Progress -Activity 'Java ヒープダンプ解析中' -Status ("[{0}/{1}] {2} ({3})" -f ($i + 1), $inputCount, $it.FileName, $it.SourceType) -PercentComplete $pct

        $inputPhase = if ($it.PairPhase) { $it.PairPhase } else { $it.Phase }
        if ($it.SourceType -eq 'HPROF') {
            Write-Host ("  -> HPROF: {0} ({1}, モード {2})..." -f $it.FileName, $inputPhase, $aOpts.Mode)
            try {
                # Waiting in short steps keeps Ctrl+C responsive.
                while (-not $hprofBatch.Wait($hprofIndex, 200)) { }
                $hRes = $hprofBatch.GetResult($hprofIndex++)
            }
            catch {
                # 元の例外 (スタックトレース・型) を InnerException として保持する
                $cause = if ($null -ne $_.Exception.InnerException) { $_.Exception.InnerException } else { $_.Exception }
                throw (New-Object System.Exception(("HPROF の解析に失敗しました: {0} (Phase={1}): {2}" -f $it.FilePath, $inputPhase, $cause.Message), $cause))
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
            Write-Host ("     完了: {0:0.00} 秒 | オブジェクト {1:N0} 件 | ヒープ {2:0.00} MB | {3} | WAR [{4}]" -f `
                $hRes.ParseSeconds, $hRes.TotalObjects, ($hRes.TotalShallowBytes / 1MB), $hRes.AnalysisModeUsed, ([string]::Join(', ', [string[]]@($hRes.DetectedWars)))) -ForegroundColor Gray
        }
        else {
            Write-Host ("  -> ヒストグラム: {0} ({1})..." -f $it.FileName, $inputPhase)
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
            Write-Host ("     完了: {0:0.00} 秒 | クラス {1:N0} 件 | インスタンス {2:N0} 件 | ヒープ {3:0.00} MB" -f `
                $snap.ParseSeconds, $snap.ClassCount, $snap.TotalInstances, ($snap.TotalBytes / 1MB)) -ForegroundColor Gray
        }
    }
}
finally { $hprofBatch.Dispose() }
Write-Progress -Activity 'Java ヒープダンプ解析中' -Completed

$orderNote = ''
$conflict = ''
$datedPair = $inputCount -eq 2 -and $inputs[0].PairPhase -and $inputs[0].HasFileNameTimestamp -and $inputs[1].HasFileNameTimestamp
if ($inputs[0].IsDatedTriple -or $datedPair) {
    $names = @()
    $conflicts = New-Object System.Collections.Generic.List[string]
    $lastAcquired = $null
    for ($j = 0; $j -lt $inputCount; $j++) {
        $point = $snapshotList[$j]
        if ($point.HasAcquisitionTimestamp) {
            if ($null -ne $lastAcquired -and $lastAcquired -ge $point.AcquisitionTimestampUtc) {
                $source = if ($point.SourceType -eq 'HPROF') { 'HPROF ヘッダー' } else { 'マニフェスト' }
                $conflicts.Add(("{0} の採取時刻（{1:yyyy-MM-ddTHH:mm:ss}Z → {2:yyyy-MM-ddTHH:mm:ss}Z）と順序が一致しないため、ファイル名の日時を優先しました。" -f $source, $lastAcquired, $point.AcquisitionTimestampUtc))
            }
            $lastAcquired = $point.AcquisitionTimestampUtc
        }
        # Keep the acquisition time separately, even if it confirms the filename order.
        $point.TimestampUtc = $inputs[$j].FileNameTimestampUtc
        $point.TimestampSource = 'FileName'
        $point.HasReliableTimestamp = $false
        if (-not $datedPair) {
            $names += $(if ($zipInputByPath.ContainsKey($point.FilePath)) { $zipInputByPath[$point.FilePath] } else { $point.FileName })
        }
    }
    if ($conflicts.Count -gt 0) {
        $conflict = [string]::Join(' ', $conflicts.ToArray())
        Write-Warning $conflict
    }
    if (-not $datedPair) {
        $orderNote = "ファイル名の日時順に 3 時点を比較しました（During は 2 回目の採取を指し、負荷のピークとは限りません）。比較した順: $($names -join ' → ')。$conflict"
    }
}
if ($inputCount -eq 2 -and $inputs[0].PairPhase) {
    $pairPhase = $inputs[0].PairPhase
    if ($datedPair) {
        $orderEvidence = 'ファイル名の日時'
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
        $orderEvidence = 'ファイル更新日時（コピーした時刻の可能性があるため、要確認）'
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
    $orderNote = "元ラベルは両方 $pairPhase です。${orderEvidence}で順序を確認し、古いほうを Before（$($pairNames[0])）、新しいほうを After（$($pairNames[1])）として比較しました。${conflict}同じ JVM・負荷条件で採取したものか確認してください。"
}

# 時系列比較＆リークスコアリング
Write-Host "`n[3/4] 時点間の比較とリークスコアの計算を実行しています..." -ForegroundColor Yellow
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
            throw ("{0} の '{1}' からクラス行を 1 件も読み取れませんでした（空のヒストグラム、または取得の失敗が考えられます）。前後を比較できないため中止します。" -f $chkSnap.Phase, $chkSnap.FileName)
        }
    }
}

# Eclipse MAT オプション詳細解析 (パスがあるときだけ実行・未配置時は警告のうえ通常分析へフォールバック)
if ([string]::IsNullOrWhiteSpace($effectiveEclipseMatPath)) {
    $vMat = Get-OptionalProp -Object $cfgAnalysis -Name 'eclipseMatPath'
    if (-not [string]::IsNullOrWhiteSpace([string]$vMat)) {
        $effectiveEclipseMatPath = [string]$vMat
    }
}
if ($isCrossFolderComparison -and -not [string]::IsNullOrWhiteSpace($effectiveEclipseMatPath)) {
    $report.AnalysisNotes.Add('ZIP 内の異なるフォルダを比べる参考比較のため、Eclipse MAT による差分の分析は行っていません。')
}
elseif (-not [string]::IsNullOrWhiteSpace($effectiveEclipseMatPath)) {
    Write-Host ("Eclipse MAT で詳細解析を実行しています: {0}" -f $effectiveEclipseMatPath) -ForegroundColor Yellow
    $matResult = Invoke-EclipseMatAnalysis -EclipseMatPath $effectiveEclipseMatPath -Report $report
    $report.EclipseMatResult = $matResult
    if ($null -ne $matResult -and $matResult.HasData) {
        $report.AnalysisNotes.Add(('Eclipse MAT の分析結果をシート「{0}」に追加しました（所要 {1:0.0} 秒）。' -f [JavaHeapDumpTool.ReportSheet]::Mat.Name, $matResult.ExecutionSeconds))
        if ($matResult.IsSeries) {
            $report.AnalysisNotes.Add($matResult.IntervalStatus)
            if ($matResult.WarningMessage) {
                $report.AnalysisNotes.Add($matResult.WarningMessage)
                Write-Warning $matResult.WarningMessage
            }
        }
        Write-Host ("  -> Eclipse MAT 完了: 容疑 {0} 件 / 保持量の比較 {1} 件 ({2:0.0} 秒)" -f $matResult.Suspects.Count, $matResult.Components.Count, $matResult.ExecutionSeconds) -ForegroundColor Green
    }
    elseif ($null -ne $matResult -and -not [string]::IsNullOrWhiteSpace($matResult.WarningMessage)) {
        $report.AnalysisNotes.Add('【Eclipse MAT の結果なし】' + $matResult.WarningMessage)
    }
}

# Run against the validated HPROF endpoints, before ZIP cleanup. jhat is
# supplemental evidence and must never change the normal leak score.
if ([string]::IsNullOrWhiteSpace($effectiveJava8Path)) {
    $effectiveJava8Path = [string](Get-OptionalProp -Object $cfgAnalysis -Name 'java8Path')
}
if (-not [string]::IsNullOrWhiteSpace($effectiveJava8Path)) {
    Write-Host ("Java 8 の jhat で集計しています: {0}" -f $effectiveJava8Path) -ForegroundColor Yellow
    $jhat = Invoke-Java8JhatAnalysis -Java8Path $effectiveJava8Path -Report $report -TopClasses $sOpts.TopHistogramClasses
    $report.JhatResult = $jhat
    if ($jhat.HasData) {
        $report.AnalysisNotes.Add(('jhat の集計結果をシート「{0}」に追加しました（{1}）。' -f [JavaHeapDumpTool.ReportSheet]::Jhat.Name, $jhat.Version))
        Write-Host ("  -> jhat 完了: {0}" -f $jhat.Section) -ForegroundColor Green
    } else {
        $report.AnalysisNotes.Insert(0, $jhat.WarningMessage)
    }
}

$vFont = Get-OptionalProp -Object $cfgReport -Name 'fontName'
$fontName = if (-not [string]::IsNullOrEmpty([string]$vFont)) { [string]$vFont } else { 'Meiryo UI' }
$includeCharts = -not $effectiveNoCharts
$vIncCharts = Get-OptionalProp -Object $cfgReport -Name 'includeCharts'
if (-not $effectiveNoCharts -and $null -ne $vIncCharts) {
    $includeCharts = [bool]$vIncCharts
}

# What the suspects of MAT and jhat hold before and after the test. Also before ZIP cleanup.
if ($includeCharts -and [JavaHeapDumpTool.FigureReportBuilder]::HasFigures($report)) {
    if ([int]$suspectDetails -gt 0) {
        Write-Host '容疑対象に入っているデータを前後で比較しています...' -ForegroundColor Yellow
        $report.SuspectDeepDive = Invoke-SuspectDeepDive -Report $report -MaxTargets ([int]$suspectDetails) -HideValues:($suspectValueDisplay -eq 'hidden')
        if ($null -ne $report.SuspectDeepDive) {
            Write-Host ("  -> 容疑対象の比較 完了: {0} 件 ({1:0.0} 秒)" -f $report.SuspectDeepDive.Targets.Count, $report.SuspectDeepDive.Seconds) -ForegroundColor Green
        }
    }
    $report.AnalysisNotes.Add([JavaHeapDumpTool.FigureReportBuilder]::Note($report))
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
    # Auto: Excel で保存できなければ OpenXML で保存する
    try {
        $finalExcelPath = Export-HeapAnalysisExcelCom -Report $report -OutputPath $effectiveOutputPath -FontName $fontName -IncludeCharts $includeCharts
    }
    catch {
        $posInfo = if ($null -ne $_.InvocationInfo -and -not [string]::IsNullOrEmpty($_.InvocationInfo.PositionMessage)) { ' | ' + ($_.InvocationInfo.PositionMessage.Trim() -replace '\r?\n', ' ') } else { '' }
        Write-Warning ("Excel で保存できなかったため、Excel を使わずに保存します (OpenXml): {0}{1}" -f $_.Exception.Message, $posInfo)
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
        baselineTotalBytes = $report.BaselineTotalBytes
        finalTotalBytes    = $report.FinalTotalBytes
        netHeapGrowthBytes = $(if ($report.HasComparableShallow) { $report.NetTotalHeapGrowthBytes } else { $null })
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
            duringTotalBytes = $middle.TotalBytes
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
    'INDEPENDENT_PAIR' { '2時点の参考比較 (ZIP 内の採取元が異なる)' }
    'INDEPENDENT_SERIES' { '3時点の参考比較 (ZIP 内の採取元が異なる)' }
    'REFERENCE_ONLY' { '参考表示 (前後で入力の種類が異なる)' }
    'TIME_SERIES'  { '時系列比較 (Before → During → After)' }
    default        { '単一時点の分析' }
}
Write-Host (" 比較モード      : {0}" -f $modeJa)
if ((Get-SafeCount $report.Snapshots) -ge 2) {
    Write-Host (" Before          : {0}" -f $report.Snapshots[$report.BeforeSnapshotIndex].FileName)
    if ($null -ne $middle) { Write-Host (" During          : {0}" -f $middle.FileName) }
    Write-Host (" After           : {0}" -f $report.Snapshots[$report.AfterSnapshotIndex].FileName)
}
if ($null -ne $middle) {
    Write-Host (" 総ヒープの推移  : {0}" -f [JavaHeapDumpTool.ReportText]::ThreePointTrend($report))
}
elseif ($report.HasComparableShallow) {
    Write-Host (" 総ヒープの推移  : {0} → {1} (増減 {2})" -f [JavaHeapDumpTool.ReportText]::FormatSize($report.BaselineTotalBytes, $false), [JavaHeapDumpTool.ReportText]::FormatSize($report.FinalTotalBytes, $false), [JavaHeapDumpTool.ReportText]::FormatSize($report.NetTotalHeapGrowthBytes, $true))
} else {
    Write-Host ' 総ヒープの増減  : N/A (比較できる前後のデータなし)'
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
    Write-Host '【優先して調べる項目（上位 5 件）】' -ForegroundColor White
    $topF = @($report.Findings | Select-Object -First 5)
    foreach ($f in $topF) {
        Write-Host ("  #{0} [{1}] {2} : {3}" -f $f.Priority, $f.Severity, $f.Category, $f.TargetProgram.Replace("`n", ' ')) -ForegroundColor $(if ($f.Severity -eq 'CRITICAL') { 'Red' } else { 'Yellow' })
        Write-Host ("     根拠: {0}" -f $f.EvidenceSummary.Replace("`n", ' ')) -ForegroundColor Gray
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
