#Requires -Version 5.1
<#
.SYNOPSIS
    Windows 11 / PowerShell 5.1 向け統合テストスイート (外部テストフレームワーク不要)。
    ヒストグラム解析・UTF-16LE/ANSIクリーニング・フェーズ判定・HPROF Dominator Tree・
    JBoss WAR診断・Excelレポート出力を一括検証します。

.EXAMPLE
    .\tests\HeapDumpTool.Tests.ps1
    .\tests\HeapDumpTool.Tests.ps1 -ExcelEngine OpenXml
#>
[CmdletBinding()]
param(
    [ValidateSet('Auto', 'Com', 'OpenXml')]
    [string]$ExcelEngine = 'Auto'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$coreDir  = Join-Path $repoRoot 'src\core'
$psModDir = Join-Path $repoRoot 'src\powershell'
$tmpRoot  = Join-Path $repoRoot 'test-output\ps_tests'

if (Test-Path -LiteralPath $tmpRoot) { Remove-Item -LiteralPath $tmpRoot -Recurse -Force }
New-Item -ItemType Directory -Path $tmpRoot -Force | Out-Null
# この PC に保存した初期設定 (Eclipse MAT / Java 8 のパス) が、テスト結果に影響しないようにする
$previousToolPaths = $env:HEAP_TOOL_PATHS_FILE
$env:HEAP_TOOL_PATHS_FILE = Join-Path $tmpRoot 'no-tool-paths.json'

$script:Passed = 0
$script:Failed = 0

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if ($Condition) {
        $script:Passed++
        Write-Host ("  [PASS] {0}" -f $Message) -ForegroundColor Green
    }
    else {
        $script:Failed++
        Write-Host ("  [FAIL] {0}" -f $Message) -ForegroundColor Red
    }
}

Import-Module (Join-Path $psModDir 'EngineLoader.psm1')   -Force
Import-Module (Join-Path $psModDir 'InputDiscovery.psm1') -Force
Import-Module (Join-Path $psModDir 'ExcelComReport.psm1') -Force
Import-Module (Join-Path $psModDir 'OpenXmlReport.psm1')  -Force

Write-Host '=== 1. C# 5.0 エンジンコンパイル・ロード検証 ===' -ForegroundColor Cyan
Initialize-HeapDumpEngine -CoreSourceDir $coreDir -CacheDir (Join-Path $tmpRoot 'cache') -ForceRecompile
Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'JavaHeapDumpTool.HprofAnalyzer').Type) 'HprofAnalyzer 型がロードされている'
Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'JavaHeapDumpTool.HistogramParser').Type) 'HistogramParser 型がロードされている'
Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'JavaHeapDumpTool.LeakAnalyzer').Type) 'LeakAnalyzer 型がロードされている'

Write-Host "`n=== 2. フェーズ自動判別テスト ===" -ForegroundColor Cyan
Assert-True ((Resolve-SnapshotPhase -FileName '20261214_before_task1.hprof') -eq 'Before') 'before ファイル名 → Before'
Assert-True ((Resolve-SnapshotPhase -FileName '20261214_during_peak.txt') -eq 'During') 'during ファイル名 → During'
Assert-True ((Resolve-SnapshotPhase -FileName '20261214_after_postgc.hprof.gz') -eq 'After') 'after ファイル名 → After'

Write-Host "`n=== 3. OpenJDK 21 GC.class_histogram パーステスト (ANSI + ECSバナー + UTF-16LE) ===" -ForegroundColor Cyan
$esc = [char]27
$sampleHisto = @"
The Session Manager plugin was installed successfully.
Starting session with SessionId: ecs-execute-command-012345
${esc}[?25l${esc}[32m1234:${esc}[0m${esc}[?25h
 num     #instances         #bytes  class name (module)
-------------------------------------------------------
${esc}[?2004l   1:         50000       12000000  [B (java.base@21.0.5)
   2:          1500        4800000  com.example.orderapp.WarOrderDto
   3:         12000         384000  java.lang.String (java.base@21.0.5)
Total         63500       17184000
Exiting session with sessionId: ecs-execute-command-012345.
"@
$utf16File = Join-Path $tmpRoot '01_before_utf16_histo.txt'
[System.IO.File]::WriteAllText($utf16File, $sampleHisto, [System.Text.Encoding]::Unicode)
Assert-True (Test-IsHistogramTextFile -FilePath $utf16File) 'UTF-16LE (PowerShell > リダイレクト出力) をヒストグラムと認識できる'

$opts = New-Object JavaHeapDumpTool.AnalysisOptions
$opts.AppPackagePrefixes = @('com.example.orderapp.')
$snapH = [JavaHeapDumpTool.HistogramParser]::ParseFile($utf16File, 'Before', 'utf16_test', $null, $opts)
Assert-True ($snapH.ClassCount -eq 3) ("クラス数 3 件パース (実際: {0})" -f $snapH.ClassCount)
Assert-True ($snapH.TotalBytes -eq 17184000) ("Total bytes = 17,184,000 (実際: {0})" -f $snapH.TotalBytes)
Assert-True ($snapH.Classes['byte[]'].Bytes -eq 12000000) '[B が byte[] へ正しく整形されている'
Assert-True ($snapH.Classes['com.example.orderapp.WarOrderDto'].Layer -eq 'APP') '対象パッケージが APP レイヤーに分類されている'

Write-Host "`n=== 4. サンプル生成 + フルパイプライン + Excel 出力検証 ===" -ForegroundColor Cyan
$sampleDir = Join-Path $tmpRoot 'samples'
$excelOut  = Join-Path $tmpRoot 'Test_HeapLeakReport.xlsx'
& (Join-Path $repoRoot 'scripts\test\Generate-SampleData.ps1') `
    -OutputDir $sampleDir `
    -SyntheticOnly
# The generator created these six files from the same synthetic snapshots.
# Record that provenance explicitly and use the HPROF header times for the paired histograms.
$entries = @()
foreach ($spec in @(@('01_before','Before'),@('02_during','During'),@('03_after','After'))) {
    $hprof = Join-Path $sampleDir ($spec[0] + '.hprof')
    $stream = [IO.File]::OpenRead($hprof)
    try {
        while (($next = $stream.ReadByte()) -gt 0) {}
        if ($next -lt 0) { throw 'Synthetic HPROF header was incomplete.' }
        [void]$stream.Seek(4, [IO.SeekOrigin]::Current)
        $bytes = [byte[]]::new(8)
        if ($stream.Read($bytes, 0, 8) -ne 8) { throw 'Synthetic HPROF timestamp was incomplete.' }
    } finally { $stream.Dispose() }
    if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($bytes) }
    $stamp = [DateTimeOffset]::FromUnixTimeMilliseconds([BitConverter]::ToInt64($bytes, 0)).UtcDateTime.ToString('o')
    foreach ($suffix in '.hprof','_histogram.txt') {
        $entries += @{ path = ($spec[0] + $suffix); phase = $spec[1]; timestampUtc = $stamp; captureGroup = 'synthetic-one-jvm' }
    }
}
$manifest = Join-Path $sampleDir 'paired-snapshots.json'
@{ snapshots = $entries } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $manifest -Encoding UTF8
$exportWarnings = @()
& (Join-Path $repoRoot 'Analyze-HeapDumps.ps1') -ManifestPath $manifest -NoDialog `
    -AppPackagePrefixes 'com.example.orderapp.' -ExcelEngine $ExcelEngine -OutputPath $excelOut -ExportJsonSummary `
    -WarningVariable +exportWarnings

Assert-True (Test-Path -LiteralPath $excelOut) 'Excel レポート (.xlsx) が生成された'
# Auto hides a failing COM export behind the OpenXML fallback; when Excel is installed the COM
# report itself must succeed (a Range returned from a helper used to break sheet 09).
$excelInstalled = $null -ne [Type]::GetTypeFromProgID('Excel.Application')
if ($ExcelEngine -eq 'Auto' -and $excelInstalled) {
    $fallback = @($exportWarnings | Where-Object { [string]$_ -like 'Excel で保存できなかったため*' })
    Assert-True ($fallback.Count -eq 0) ('Excel 導入環境では COM エンジンで出力できた (フォールバックなし){0}' -f $(if ($fallback.Count -gt 0) { ': ' + [string]$fallback[0] } else { '' }))
}
$jsonSummary = [System.IO.Path]::ChangeExtension($excelOut, '.summary.json')
Assert-True (Test-Path -LiteralPath $jsonSummary) 'JSON サマリーが出力された'

if (Test-Path -LiteralPath $jsonSummary) {
    $sum = Get-Content -LiteralPath $jsonSummary -Raw -Encoding UTF8 | ConvertFrom-Json
    Assert-True ($sum.overallVerdict -eq 'CRITICAL') ("総合判定が CRITICAL (実際: {0})" -f $sum.overallVerdict)
    Assert-True (@($sum.detectedWars) -contains 'order-app.war') 'JBoss ModuleClassLoader から order-app.war が自動検出された'
    $warSuspect = @($sum.topSuspects | Where-Object { $_.ClassName -eq 'com.example.orderapp.WarOrderDto' })
    Assert-True ($warSuspect.Count -gt 0 -and $warSuspect[0].LeakScore -ge 70) 'リーククラス WarOrderDto が高スコアで検出された'
    $transSuspect = @($sum.topSuspects | Where-Object { $_.ClassName -eq 'com.example.orderapp.TemporaryOrderBatch' -and ($_.RiskLevel -eq 'CRITICAL' -or $_.RiskLevel -eq 'HIGH') })
    Assert-True ($transSuspect.Count -eq 0) '一過性負荷 TemporaryOrderBatch が高リスクに誤検知されていない'
}

$env:HEAP_TOOL_PATHS_FILE = $previousToolPaths
Write-Host "`n=========================================" -ForegroundColor Cyan
Write-Host (" テスト結果: PASS={0}, FAIL={1}" -f $script:Passed, $script:Failed) -ForegroundColor $(if ($script:Failed -eq 0) { 'Green' } else { 'Red' })
Write-Host "=========================================" -ForegroundColor Cyan

if ($script:Failed -gt 0) { exit 1 }
