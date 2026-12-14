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

.PARAMETER BeforeFiles
    試験前 (ベースライン) の .hprof または .txt ファイルパス (複数指定可)。

.PARAMETER DuringFiles
    試験中 (ピーク/負荷中) の .hprof または .txt ファイルパス (複数指定可)。

.PARAMETER AfterFiles
    試験後 (クールダウン/GC後) の .hprof または .txt ファイルパス (複数指定可)。

.PARAMETER ManifestPath
    スナップショット順序・フェーズを明示定義する JSON マニフェストのパス。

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
#>
[CmdletBinding()]
param(
    [string]$InputDir = '',
    [string[]]$BeforeFiles = @(),
    [string[]]$DuringFiles = @(),
    [string[]]$AfterFiles = @(),
    [string]$ManifestPath = '',
    [switch]$Recurse,
    [string]$OutputPath = '',
    [string]$ConfigPath = '',
    [string[]]$AppPackagePrefixes = @(),
    [ValidateSet('Auto', 'Full', 'Pruned', 'Streaming')]
    [string]$AnalysisMode = '',
    [int]$MaxGraphObjects = 0,
    [ValidateSet('Com', 'Auto', 'OpenXml')]
    [string]$ExcelEngine = '',
    [switch]$NoCharts,
    [switch]$ExportJsonSummary,
    [switch]$OpenReport,
    [switch]$ForceRecompile
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$coreDir    = Join-Path $scriptRoot 'src\core'
$psModDir   = Join-Path $scriptRoot 'src\powershell'
$cacheDir   = Join-Path $scriptRoot '.cache'

# 設定ファイル読み込み
if ([string]::IsNullOrEmpty($ConfigPath)) {
    $defaultCfg = Join-Path $scriptRoot 'config\analysis-config.sample.json'
    if (Test-Path -LiteralPath $defaultCfg) { $ConfigPath = $defaultCfg }
}

$cfg = $null
if (-not [string]::IsNullOrEmpty($ConfigPath) -and (Test-Path -LiteralPath $ConfigPath)) {
    $cfg = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
}

# モジュールロード
Import-Module (Join-Path $psModDir 'EngineLoader.psm1')   -Force
Import-Module (Join-Path $psModDir 'InputDiscovery.psm1') -Force
Import-Module (Join-Path $psModDir 'ExcelComReport.psm1') -Force
Import-Module (Join-Path $psModDir 'OpenXmlReport.psm1')  -Force

Write-Host '========================================================================' -ForegroundColor Cyan
Write-Host ' Java Heap Dump & Leak Analyzer (OpenJDK 21 / JBoss EAP 8.1.9 / ECS)' -ForegroundColor Cyan
Write-Host '========================================================================' -ForegroundColor Cyan

# 入力ファイル探索
$phaseCfg = if ($null -ne $cfg) { $cfg.phaseDetection } else { $null }
$inputs = @(Get-SnapshotInputs `
    -InputDir $InputDir `
    -BeforeFiles $BeforeFiles `
    -DuringFiles $DuringFiles `
    -AfterFiles $AfterFiles `
    -ManifestPath $ManifestPath `
    -Recurse:$Recurse `
    -PhaseConfig $phaseCfg)

if ($inputs.Count -eq 0) {
    throw '解析対象の .hprof / .hprof.gz または GC.class_histogram (.txt) ファイルが見つかりませんでした。-InputDir または -BeforeFiles/-DuringFiles/-AfterFiles を指定してください。'
}

Write-Host ("検出された入力スナップショット: {0} 件" -f $inputs.Count) -ForegroundColor Green
for ($i = 0; $i -lt $inputs.Count; $i++) {
    $it = $inputs[$i]
    Write-Host ("  [{0}] ({1,-6}) [{2,-9}] {3}" -f ($i + 1), $it.Phase, $it.SourceType, $it.FileName)
}

# コア C# 5.0 エンジンロード
Write-Host "`n[1/4] 高速解析エンジン (C# 5.0 / .NET Framework) を初期化しています..." -ForegroundColor Yellow
Initialize-HeapDumpEngine -CoreSourceDir $coreDir -CacheDir $cacheDir -ForceRecompile:$ForceRecompile

# AnalysisOptions 構築
$aOpts = New-Object JavaHeapDumpTool.AnalysisOptions
if ($null -ne $cfg -and $null -ne $cfg.analysis) {
    if (-not [string]::IsNullOrEmpty([string]$cfg.analysis.mode)) { $aOpts.Mode = [string]$cfg.analysis.mode }
    if ($cfg.analysis.maxGraphObjects -gt 0) { $aOpts.MaxGraphObjects = [int]$cfg.analysis.maxGraphObjects }
    if ($cfg.analysis.topDominators -gt 0) { $aOpts.TopDominators = [int]$cfg.analysis.topDominators }
    if ($cfg.analysis.topStaticHolders -gt 0) { $aOpts.TopStaticHolders = [int]$cfg.analysis.topStaticHolders }
    if ($cfg.analysis.topCollections -gt 0) { $aOpts.TopCollections = [int]$cfg.analysis.topCollections }
    if ($cfg.analysis.minCollectionElements -gt 0) { $aOpts.MinCollectionElements = [int]$cfg.analysis.minCollectionElements }
}
if ($null -ne $cfg -and $null -ne $cfg.report -and $cfg.report.maxGcRootPathDepth -gt 0) {
    $aOpts.MaxGcRootPathDepth = [int]$cfg.report.maxGcRootPathDepth
}
if ($null -ne $cfg -and $null -ne $cfg.target) {
    if ($null -ne $cfg.target.appPackagePrefixes) { $aOpts.AppPackagePrefixes = [string[]]$cfg.target.appPackagePrefixes }
    if ($null -ne $cfg.target.jbossPackagePrefixes) { $aOpts.JBossPackagePrefixes = [string[]]$cfg.target.jbossPackagePrefixes }
    if ($null -ne $cfg.target.thirdPartyPackagePrefixes) { $aOpts.ThirdPartyPackagePrefixes = [string[]]$cfg.target.thirdPartyPackagePrefixes }
}
if ($AppPackagePrefixes.Count -gt 0) { $aOpts.AppPackagePrefixes = $AppPackagePrefixes }
if (-not [string]::IsNullOrEmpty($AnalysisMode)) { $aOpts.Mode = $AnalysisMode }
if ($MaxGraphObjects -gt 0) { $aOpts.MaxGraphObjects = $MaxGraphObjects }

# 各スナップショットの解析実行
Write-Host "`n[2/4] スナップショットを解析しています..." -ForegroundColor Yellow
$hprofAnalyzer = New-Object JavaHeapDumpTool.HprofAnalyzer($aOpts)
$snapshotList = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'

for ($i = 0; $i -lt $inputs.Count; $i++) {
    $it = $inputs[$i]
    $pct = [int](100.0 * $i / $inputs.Count)
    Write-Progress -Activity 'Java ヒープダンプ解析中' -Status ("[{0}/{1}] {2} ({3})" -f ($i + 1), $inputs.Count, $it.FileName, $it.SourceType) -PercentComplete $pct

    if ($it.SourceType -eq 'HPROF') {
        Write-Host ("  -> HPROF解析開始: {0} (Phase={1}, Mode={2})..." -f $it.FileName, $it.Phase, $aOpts.Mode)
        $hRes = $hprofAnalyzer.Analyze($it.FilePath, $it.Phase, $it.SnapshotId)
        $snap = [JavaHeapDumpTool.HistogramParser]::FromHprofResult($hRes)
        $snap.SequenceOrder = $i + 1
        $snapshotList.Add($snap)
        Write-Host ("     完了: {0:0.00}s | Objects={1:N0} | Heap={2:0.00} MB | Mode={3} | WARs=[{4}]" -f `
            $hRes.ParseSeconds, $hRes.TotalObjects, ($hRes.TotalShallowBytes / 1MB), $hRes.AnalysisModeUsed, ([string]::Join(', ', $hRes.DetectedWars.ToArray()))) -ForegroundColor Gray
    }
    else {
        Write-Host ("  -> Histogram解析開始: {0} (Phase={1})..." -f $it.FileName, $it.Phase)
        $snap = [JavaHeapDumpTool.HistogramParser]::ParseFile($it.FilePath, $it.Phase, $it.SnapshotId, $it.TimestampUtc, $aOpts)
        $snap.SequenceOrder = $i + 1
        $snapshotList.Add($snap)
        Write-Host ("     完了: {0:0.00}s | Classes={1:N0} | Instances={2:N0} | Heap={3:0.00} MB" -f `
            $snap.ParseSeconds, $snap.ClassCount, $snap.TotalInstances, ($snap.TotalBytes / 1MB)) -ForegroundColor Gray
    }
}
Write-Progress -Activity 'Java ヒープダンプ解析中' -Completed

# 時系列比較＆リークスコアリング
Write-Host "`n[3/4] 時系列比較・WAR帰属統合・リークスコアリングを実行しています..." -ForegroundColor Yellow
$sOpts = New-Object JavaHeapDumpTool.ScoringOptions
if ($null -ne $cfg -and $null -ne $cfg.target -and -not [string]::IsNullOrEmpty([string]$cfg.target.environmentName)) {
    $sOpts.EnvironmentName = [string]$cfg.target.environmentName
}
if ($null -ne $cfg -and $null -ne $cfg.analysis) {
    if ($cfg.analysis.topSuspects -gt 0) { $sOpts.TopSuspects = [int]$cfg.analysis.topSuspects }
    if ($cfg.analysis.topHistogramClasses -gt 0) { $sOpts.TopHistogramClasses = [int]$cfg.analysis.topHistogramClasses }
    if ($cfg.analysis.minGrowthBytesForAlert -gt 0) { $sOpts.MinGrowthBytesForAlert = [long]$cfg.analysis.minGrowthBytesForAlert }
    if ($cfg.analysis.highUnreclaimedRatioThreshold -gt 0) { $sOpts.HighUnreclaimedRatioThreshold = [double]$cfg.analysis.highUnreclaimedRatioThreshold }
    if ($cfg.analysis.criticalLeakScoreThreshold -gt 0) { $sOpts.CriticalThreshold = [int]$cfg.analysis.criticalLeakScoreThreshold }
    if ($cfg.analysis.highLeakScoreThreshold -gt 0) { $sOpts.HighThreshold = [int]$cfg.analysis.highLeakScoreThreshold }
    if ($cfg.analysis.mediumLeakScoreThreshold -gt 0) { $sOpts.MediumThreshold = [int]$cfg.analysis.mediumLeakScoreThreshold }
}

$report = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($snapshotList, $sOpts)

# 出力パス決定
if ([string]::IsNullOrEmpty($OutputPath)) {
    $outDir = Join-Path $scriptRoot 'output'
    if (-not (Test-Path -LiteralPath $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
    $OutputPath = Join-Path $outDir ("HeapLeakReport_{0}.xlsx" -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
}

$effectiveEngine = $ExcelEngine
if ([string]::IsNullOrEmpty($effectiveEngine)) {
    if ($null -ne $cfg -and $null -ne $cfg.report -and -not [string]::IsNullOrEmpty([string]$cfg.report.excelEngine)) {
        $effectiveEngine = [string]$cfg.report.excelEngine
    }
    else {
        $effectiveEngine = 'Com'
    }
}
$fontName = if ($null -ne $cfg -and $null -ne $cfg.report -and -not [string]::IsNullOrEmpty([string]$cfg.report.fontName)) { [string]$cfg.report.fontName } else { 'Meiryo UI' }
$includeCharts = -not $NoCharts.IsPresent
if (-not $NoCharts.IsPresent -and $null -ne $cfg -and $null -ne $cfg.report -and $null -ne $cfg.report.includeCharts) {
    $includeCharts = [bool]$cfg.report.includeCharts
}

# Excel レポート生成
Write-Host ("`n[4/4] Excel レポートを出力しています (Engine={0})..." -f $effectiveEngine) -ForegroundColor Yellow
$finalExcelPath = ''
if ($effectiveEngine -eq 'Com') {
    $finalExcelPath = Export-HeapAnalysisExcelCom -Report $report -OutputPath $OutputPath -FontName $fontName -IncludeCharts $includeCharts
}
elseif ($effectiveEngine -eq 'OpenXml') {
    $finalExcelPath = Export-HeapAnalysisExcelOpenXml -Report $report -OutputPath $OutputPath -FontName $fontName -IncludeCharts $includeCharts
}
else {
    # Auto: COM を試し、Excel 未導入環境なら OpenXML へ自動フォールバック
    try {
        $finalExcelPath = Export-HeapAnalysisExcelCom -Report $report -OutputPath $OutputPath -FontName $fontName -IncludeCharts $includeCharts
    }
    catch {
        Write-Warning ("Excel COM が利用できないため OpenXML エンジンへフォールバックします: {0}" -f $_.Exception.Message)
        $finalExcelPath = Export-HeapAnalysisExcelOpenXml -Report $report -OutputPath $OutputPath -FontName $fontName -IncludeCharts $includeCharts
    }
}

# オプション: JSON サマリー出力
if ($ExportJsonSummary) {
    $jsonOut = [System.IO.Path]::ChangeExtension($finalExcelPath, '.summary.json')
    $summaryObj = [PSCustomObject]@{
        generatedAt        = $report.GeneratedAtLocal.ToString('o')
        environment        = $report.EnvironmentName
        overallVerdict     = $report.OverallVerdict
        overallVerdictJa   = $report.OverallVerdictJa
        detectedWars       = @($report.DetectedWars)
        baselineTotalMB    = [Math]::Round($report.BaselineTotalBytes / 1MB, 2)
        finalTotalMB       = [Math]::Round($report.FinalTotalBytes / 1MB, 2)
        netHeapGrowthMB    = [Math]::Round($report.NetTotalHeapGrowthBytes / 1MB, 2)
        unreclaimedRatio   = [Math]::Round($report.TotalUnreclaimedRatio * 100.0, 1)
        findingsCount      = $report.Findings.Count
        topFindings        = @($report.Findings | Select-Object -First 10)
        topSuspects        = @($report.LeakSuspects | Select-Object -First 20 | Select-Object Rank, RiskLevel, LeakScore, Layer, ClassName, NetGrowthBytes, LatestRetainedBytes, UnreclaimedRatio, SuspectedHolder, ShortestPathToGcRoot)
    }
    $summaryObj | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $jsonOut -Encoding UTF8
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
Write-Host (" 総ヒープ推移    : {0:0.00} MB -> {1:0.00} MB (純増 {2:+0.00;-0.00;0.00} MB)" -f ($report.BaselineTotalBytes / 1MB), ($report.FinalTotalBytes / 1MB), ($report.NetTotalHeapGrowthBytes / 1MB))
if ($report.HasDuringPhase) {
    Write-Host (" 試験後 残存率   : {0:0.0}%" -f ($report.TotalUnreclaimedRatio * 100.0))
}
Write-Host (" 検出 WAR        : {0}" -f $(if ($report.DetectedWars.Count -gt 0) { [string]::Join(', ', $report.DetectedWars.ToArray()) } else { '(なし)' }))
Write-Host (" 出力 Excel      : {0}" -f $finalExcelPath) -ForegroundColor Green
Write-Host "=========================================================================`n" -ForegroundColor Cyan

if ($report.Findings.Count -gt 0) {
    Write-Host '【最優先 調査対象 (TOP 5)】' -ForegroundColor White
    $topF = @($report.Findings | Select-Object -First 5)
    foreach ($f in $topF) {
        Write-Host ("  #{0} [{1}] {2} : {3}" -f $f.Priority, $f.Severity, $f.Category, $f.TargetProgram) -ForegroundColor $(if ($f.Severity -eq 'CRITICAL') { 'Red' } else { 'Yellow' })
        Write-Host ("     根拠: {0}" -f $f.EvidenceSummary) -ForegroundColor Gray
        Write-Host ("     経路: {0}" -f $f.RootCausePath) -ForegroundColor DarkGray
    }
}

if ($OpenReport) {
    Start-Process -FilePath $finalExcelPath
}
