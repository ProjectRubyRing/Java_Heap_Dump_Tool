#Requires -Version 5.1
<#
.SYNOPSIS
    試験前 (Before) / 試験後 (After) の 2 ファイルだけで分析する「2時点比較モード」の回帰テスト。
    JDK・Excel 不要 (合成 GC.class_histogram + OpenXml エンジン) で、Windows PowerShell 5.1 / PowerShell 7 の両方で動作します。

.DESCRIPTION
    検証内容:
      - 2 ファイル (Before / After) で Before→After の純増・増加率・新規/消滅クラス・リーク容疑が算出されること
      - 3 時点以上が必要な指標 (試験後残存率・During Peak・単調増加率) が N/A になり、0 除算や例外が起きないこと
      - 同一内容ファイル、空の After、ヘッダのみの After、同一パス指定、逆順のファイル名・マニフェスト
      - 2 フェーズ (Before×2 / After×2) 入力で After を During と誤推定しないこと
      - 3 時点 (Before / During / After) 入力の結果が従来どおりであること

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\tests\TwoFileComparison.Tests.ps1
#>
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$coreDir  = Join-Path $repoRoot 'src\core'
$psModDir = Join-Path $repoRoot 'src\powershell'
$tmpRoot  = Join-Path $repoRoot 'test-output\two_file_tests'
$mainScript = Join-Path $repoRoot 'Analyze-HeapDumps.ps1'

if (Test-Path -LiteralPath $tmpRoot) { Remove-Item -LiteralPath $tmpRoot -Recurse -Force }
New-Item -ItemType Directory -Path $tmpRoot -Force | Out-Null

$script:Passed = 0
$script:Failed = 0

function Write-Section {
    param([string]$Title)
    Write-Host ''
    Write-Host $Title -ForegroundColor Cyan
}

function Test-Case {
    param([string]$Name, [scriptblock]$Condition)
    $ok = $false
    $err = ''
    try { $ok = [bool](& $Condition) }
    catch { $ok = $false; $err = $_.Exception.Message }
    if ($ok) {
        $script:Passed++
        Write-Host ("  [PASS] {0}" -f $Name) -ForegroundColor Green
    }
    else {
        $script:Failed++
        if ($err) { Write-Host ("  [FAIL] {0} (例外: {1})" -f $Name, $err) -ForegroundColor Red }
        else { Write-Host ("  [FAIL] {0}" -f $Name) -ForegroundColor Red }
    }
}

function New-HistogramFile {
    param([string]$Path, [object[]]$Rows)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('12345:')
    [void]$sb.AppendLine(' num     #instances         #bytes  class name (module)')
    [void]$sb.AppendLine('-------------------------------------------------------')
    $i = 1; $ti = [long]0; $tb = [long]0
    foreach ($r in $Rows) {
        [void]$sb.AppendLine(("{0,4}: {1,13} {2,14}  {3}" -f $i, $r[0], $r[1], $r[2]))
        $ti += [long]$r[0]; $tb += [long]$r[1]; $i++
    }
    [void]$sb.AppendLine(("Total {0,13} {1,14}" -f $ti, $tb))
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
    # ファイル名・タイムスタンプ以外の要因で順序が変わらないよう mtime を固定
    [System.IO.File]::SetLastWriteTimeUtc($Path, (New-Object DateTime(2026, 12, 14, 0, 0, 0, [System.DateTimeKind]::Utc)))
}

function Get-RowByName {
    param($Report, [string]$ClassName)
    foreach ($r in $Report.TimeSeriesRows) { if ($r.ClassName -eq $ClassName) { return $r } }
    foreach ($r in $Report.LeakSuspects) { if ($r.ClassName -eq $ClassName) { return $r } }
    return $null
}

function Invoke-Analyzer {
    param([string[]]$Arguments)
    $exe = (Get-Process -Id $PID).Path
    $argList = @('-NoProfile')
    if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) { $argList += @('-ExecutionPolicy', 'Bypass') }
    $argList += @('-File', $mainScript)
    $argList += $Arguments
    $prevEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { $out = & $exe @argList 2>&1 | Out-String }
    finally { $ErrorActionPreference = $prevEap }
    return [PSCustomObject]@{ ExitCode = $LASTEXITCODE; Output = $out }
}

function Get-XlsxSheetXml {
    param([string]$XlsxPath, [int]$SheetNo)
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::OpenRead($XlsxPath)
    try {
        $entry = $zip.GetEntry(("xl/worksheets/sheet{0}.xml" -f $SheetNo))
        $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
        try { return $sr.ReadToEnd() } finally { $sr.Dispose() }
    }
    finally { $zip.Dispose() }
}

function Get-XlsxCellText {
    param([string]$SheetXml, [string]$CellRef)
    # The summary notes and column headings can contain embedded line breaks.
    $m = [regex]::Match($SheetXml, ('(?s)<c r="{0}"[^>]*>(.*?)</c>' -f $CellRef))
    if (-not $m.Success) { return $null }
    $inner = $m.Groups[1].Value
    $t = [regex]::Match($inner, '(?s)<t[^>]*>(.*?)</t>')
    if ($t.Success) { return $t.Groups[1].Value }
    $v = [regex]::Match($inner, '<v>(.*?)</v>')
    if ($v.Success) { return $v.Groups[1].Value }
    return $inner
}

Import-Module (Join-Path $psModDir 'EngineLoader.psm1')   -Force
Import-Module (Join-Path $psModDir 'InputDiscovery.psm1') -Force

Write-Section '=== 0. エンジンロード ==='
Initialize-HeapDumpEngine -CoreSourceDir $coreDir -CacheDir (Join-Path $repoRoot '.cache')
Test-Case 'LeakAnalyzer 型がロードされている' { $null -ne ([System.Management.Automation.PSTypeName]'JavaHeapDumpTool.LeakAnalyzer').Type }

# 合成データ (jcmd GC.class_histogram 形式)
$beforeRows = @(
    @(1000, 1000000, '[B (java.base@21.0.5)'),
    @(500, 20000, 'java.lang.String (java.base@21.0.5)'),
    @(100, 10000, 'com.example.orderapp.WarOrderDto'),
    @(50, 5000, 'com.example.orderapp.RemovedOnlyBefore')
)
$duringRows = @(
    @(5000, 5000000, '[B (java.base@21.0.5)'),
    @(800, 32000, 'java.lang.String (java.base@21.0.5)'),
    @(30000, 3000000, 'com.example.orderapp.WarOrderDto'),
    @(1500, 1500000, 'com.example.orderapp.NewOnlyAfter')
)
$afterRows = @(
    @(1000, 1000000, '[B (java.base@21.0.5)'),
    @(500, 20000, 'java.lang.String (java.base@21.0.5)'),
    @(60000, 6000000, 'com.example.orderapp.WarOrderDto'),
    @(3000, 3000000, 'com.example.orderapp.NewOnlyAfter')
)

$d2 = Join-Path $tmpRoot 'two'
New-Item -ItemType Directory -Path $d2 -Force | Out-Null
$b2 = Join-Path $d2 'run01_before_histo.txt'
$a2 = Join-Path $d2 'run01_after_histo.txt'
New-HistogramFile -Path $b2 -Rows $beforeRows
New-HistogramFile -Path $a2 -Rows $afterRows

$aOpts = New-Object JavaHeapDumpTool.AnalysisOptions
$aOpts.AppPackagePrefixes = @('com.example.orderapp.')

function Invoke-Core {
    param([object[]]$Inputs)
    $list = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
    for ($i = 0; $i -lt $Inputs.Count; $i++) {
        $it = $Inputs[$i]
        $snap = [JavaHeapDumpTool.HistogramParser]::ParseFile($it.FilePath, $it.Phase, $it.SnapshotId, $it.TimestampUtc, $aOpts)
        $snap.HasReliableTimestamp = [bool]$it.HasManifestTimestamp
        $snap.CaptureGroup = [string]$it.CaptureGroup
        $snap.SequenceOrder = $i + 1
        $list.Add($snap)
    }
    return [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($list, (New-Object JavaHeapDumpTool.ScoringOptions))
}

Write-Section '=== 1. 2ファイル (Before / After) のコア分析 ==='
$in2 = @(Get-SnapshotInputs -InputDir $d2)
Test-Case '2 件検出・1件目 Before / 2件目 After' { $in2.Count -eq 2 -and $in2[0].Phase -eq 'Before' -and $in2[1].Phase -eq 'After' -and $in2[0].FileName -eq 'run01_before_histo.txt' }
$rep2 = Invoke-Core -Inputs $in2
Test-Case 'ComparisonMode = BEFORE_AFTER' { $rep2.ComparisonMode -eq 'BEFORE_AFTER' }
Test-Case 'During なし・トレンド指標なし (HasDuringPhase / HasTrendMetrics = False, PeakDuringSnapshotIndex = -1)' { (-not $rep2.HasDuringPhase) -and (-not $rep2.HasTrendMetrics) -and $rep2.PeakDuringSnapshotIndex -eq -1 }
Test-Case 'Before/After インデックス = 0 / 1' { $rep2.BeforeSnapshotIndex -eq 0 -and $rep2.AfterSnapshotIndex -eq 1 }
Test-Case '総ヒープ純増 = After合計 - Before合計 (8,985,000 bytes)' { $rep2.NetTotalHeapGrowthBytes -eq (10020000 - 1035000) }
$dto = Get-RowByName -Report $rep2 -ClassName 'com.example.orderapp.WarOrderDto'
Test-Case 'WarOrderDto の純増 = +5,990,000 bytes / +59,900 件' { $null -ne $dto -and $dto.NetGrowthBytes -eq 5990000 -and $dto.NetGrowthInstances -eq 59900 }
Test-Case 'WarOrderDto の増加率 = 59,900%' { $null -ne $dto -and [Math]::Abs($dto.GrowthPercent - 59900.0) -lt 0.01 }
Test-Case 'WarOrderDto が HIGH 以上のリーク容疑 (スコア >= 55)' { $null -ne $dto -and $dto.LeakScore -ge 55 -and ($dto.RiskLevel -eq 'HIGH' -or $dto.RiskLevel -eq 'CRITICAL') }
$newCls = Get-RowByName -Report $rep2 -ClassName 'com.example.orderapp.NewOnlyAfter'
Test-Case 'After のみのクラス = 新規 (IsNewClass, Before 0 bytes, 純増 +3,000,000)' { $null -ne $newCls -and $newCls.IsNewClass -and $newCls.BeforeBytes -eq 0 -and $newCls.NetGrowthBytes -eq 3000000 }
$rmCls = Get-RowByName -Report $rep2 -ClassName 'com.example.orderapp.RemovedOnlyBefore'
Test-Case 'Before のみのクラス: After 0 / 純増 -5,000 / スコア 0 (例外なし)' { $null -ne $rmCls -and $rmCls.AfterBytes -eq 0 -and $rmCls.NetGrowthBytes -eq -5000 -and $rmCls.LeakScore -eq 0 }
Test-Case 'リーク容疑 1位が WarOrderDto または NewOnlyAfter' { $rep2.LeakSuspects.Count -gt 0 -and ($rep2.LeakSuspects[0].ClassName -eq 'com.example.orderapp.WarOrderDto' -or $rep2.LeakSuspects[0].ClassName -eq 'com.example.orderapp.NewOnlyAfter') }
Test-Case '所見の根拠に「残存率 N/A」が出る (100% の擬似値を出さない)' {
    $okAll = $true; $any = $false
    foreach ($f in $rep2.Findings) {
        if ($f.EvidenceSummary -match '残存率') { $any = $true; if ($f.EvidenceSummary -notmatch '残存率 N/A') { $okAll = $false } }
    }
    $any -and $okAll
}
Test-Case '2時点比較の説明 (AnalysisNotes) が付与される' { $rep2.AnalysisNotes.Count -ge 1 -and ([string]::Join(' ', $rep2.AnalysisNotes.ToArray()) -match 'N/A') }
Test-Case '数値に NaN / Infinity が含まれない' {
    $bad = $false
    foreach ($r in $rep2.TimeSeriesRows) {
        if ([double]::IsNaN($r.UnreclaimedRatio) -or [double]::IsInfinity($r.UnreclaimedRatio) -or [double]::IsNaN($r.MonotonicityRatio) -or [double]::IsNaN($r.GrowthPercent)) { $bad = $true }
    }
    (-not $bad) -and (-not [double]::IsNaN($rep2.TotalUnreclaimedRatio))
}

Write-Section '=== 2. 2ファイルで片方が During と推定される名前 (t1) ==='
$dT1 = Join-Path $tmpRoot 't1'
New-Item -ItemType Directory -Path $dT1 -Force | Out-Null
New-HistogramFile -Path (Join-Path $dT1 'heap_before.txt') -Rows $beforeRows
New-HistogramFile -Path (Join-Path $dT1 'heap_t1.txt') -Rows $afterRows
$inT1 = @(Get-SnapshotInputs -InputDir $dT1 -WarningAction SilentlyContinue)
Test-Case '2件目が After として扱われる' { $inT1.Count -eq 2 -and $inT1[0].Phase -eq 'Before' -and $inT1[1].Phase -eq 'After' }
$repT1 = Invoke-Core -Inputs $inT1
Test-Case 'During なし (残存率 100% の擬似値を出さない)' { (-not $repT1.HasDuringPhase) -and $repT1.ComparisonMode -eq 'BEFORE_AFTER' }

Write-Section '=== 3. コア API に During ラベル付き 2 スナップショットを直接渡す ==='
$lst = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
$s1 = [JavaHeapDumpTool.HistogramParser]::ParseFile($b2, 'Before', 'b', $null, $aOpts); $s1.SequenceOrder = 1; $lst.Add($s1)
$s2 = [JavaHeapDumpTool.HistogramParser]::ParseFile($a2, 'During', 'd', $null, $aOpts); $s2.SequenceOrder = 2; $lst.Add($s2)
$repApi = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($lst, (New-Object JavaHeapDumpTool.ScoringOptions))
Test-Case '2 スナップショットでは During を使わず BEFORE_AFTER' { (-not $repApi.HasDuringPhase) -and $repApi.ComparisonMode -eq 'BEFORE_AFTER' -and $repApi.AfterSnapshotIndex -eq 1 }

Write-Section '=== 4. 逆順 (ファイル名順・タイムスタンプ・マニフェスト) ==='
$dRev = Join-Path $tmpRoot 'rev'
New-Item -ItemType Directory -Path $dRev -Force | Out-Null
New-HistogramFile -Path (Join-Path $dRev '1_after_histo.txt') -Rows $afterRows
New-HistogramFile -Path (Join-Path $dRev '2_before_histo.txt') -Rows $beforeRows
$inRev = @(Get-SnapshotInputs -InputDir $dRev)
Test-Case 'ファイル名順に関係なく before ファイルが Before' { $inRev.Count -eq 2 -and $inRev[0].FileName -eq '2_before_histo.txt' -and $inRev[0].Phase -eq 'Before' -and $inRev[1].Phase -eq 'After' }

$dTs = Join-Path $tmpRoot 'ts'
New-Item -ItemType Directory -Path $dTs -Force | Out-Null
New-HistogramFile -Path (Join-Path $dTs 'heap_a_20261214_090000.txt') -Rows $beforeRows
New-HistogramFile -Path (Join-Path $dTs 'heap_b_20261214_180000.txt') -Rows $afterRows
$inTs = @(Get-SnapshotInputs -InputDir $dTs)
Test-Case 'フェーズ名なし: タイムスタンプが早い方が Before' { $inTs.Count -eq 2 -and $inTs[0].FileName -eq 'heap_a_20261214_090000.txt' -and $inTs[0].Phase -eq 'Before' -and $inTs[1].Phase -eq 'After' }
$dTs2 = Join-Path $tmpRoot 'ts2'
New-Item -ItemType Directory -Path $dTs2 -Force | Out-Null
New-HistogramFile -Path (Join-Path $dTs2 'heap_a_20261214_180000.txt') -Rows $afterRows
New-HistogramFile -Path (Join-Path $dTs2 'heap_b_20261214_090000.txt') -Rows $beforeRows
$inTs2 = @(Get-SnapshotInputs -InputDir $dTs2)
Test-Case 'フェーズ名なし: ファイル名順が逆でもタイムスタンプ順で Before/After' { $inTs2.Count -eq 2 -and $inTs2[0].FileName -eq 'heap_b_20261214_090000.txt' -and $inTs2[0].Phase -eq 'Before' }

$manifest = Join-Path $dRev 'manifest.json'
$mObj = @{ snapshots = @(
    @{ path = '1_after_histo.txt'; phase = 'After' },
    @{ path = '2_before_histo.txt'; phase = 'Before' }
) }
[System.IO.File]::WriteAllText($manifest, ($mObj | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($false)))
$inMan = @()
$manErr = ''
try { $inMan = @(Get-SnapshotInputs -ManifestPath $manifest -WarningAction SilentlyContinue) } catch { $manErr = $_.Exception.Message }
Test-Case 'マニフェスト (phase のみ指定・timestampUtc 省略) を読み込める' { $manErr -eq '' -and $inMan.Count -eq 2 }
Test-Case 'マニフェストで After が先でも Before → After の順に並べ直す' { $inMan.Count -eq 2 -and $inMan[0].Phase -eq 'Before' -and $inMan[0].FileName -eq '2_before_histo.txt' }
Test-Case '逆順マニフェストでも純増 = After - Before (正の値)' { $repMan = Invoke-Core -Inputs $inMan; $repMan.NetTotalHeapGrowthBytes -eq 8985000 }

Write-Section '=== 5. 2フェーズ・4ファイル (Before×2 / After×2) ==='
$d4 = Join-Path $tmpRoot 'four'
New-Item -ItemType Directory -Path $d4 -Force | Out-Null
New-HistogramFile -Path (Join-Path $d4 'before_a.txt') -Rows $beforeRows
New-HistogramFile -Path (Join-Path $d4 'before_b.txt') -Rows $beforeRows
New-HistogramFile -Path (Join-Path $d4 'after_a.txt') -Rows $afterRows
New-HistogramFile -Path (Join-Path $d4 'after_b.txt') -Rows $afterRows
$in4 = @(Get-SnapshotInputs -InputDir $d4)
$rep4 = Invoke-Core -Inputs $in4
Test-Case 'After を During と誤推定しない (HasDuringPhase = False, BEFORE_AFTER)' { $in4.Count -eq 4 -and (-not $rep4.HasDuringPhase) -and $rep4.ComparisonMode -eq 'BEFORE_AFTER' -and (-not $rep4.HasTrendMetrics) }

Write-Section '=== 6. 3時点 (Before / During / After) は従来どおり ==='
$d3 = Join-Path $tmpRoot 'three'
New-Item -ItemType Directory -Path $d3 -Force | Out-Null
New-HistogramFile -Path (Join-Path $d3 'r_before.txt') -Rows $beforeRows
New-HistogramFile -Path (Join-Path $d3 'r_during.txt') -Rows $duringRows
New-HistogramFile -Path (Join-Path $d3 'r_after.txt') -Rows $afterRows
$in3 = @(Get-SnapshotInputs -InputDir $d3)
$rep3 = Invoke-Core -Inputs $in3
Test-Case 'TIME_SERIES / HasDuringPhase / HasTrendMetrics' { $rep3.ComparisonMode -eq 'TIME_SERIES' -and $rep3.HasDuringPhase -and $rep3.HasTrendMetrics -and $rep3.PeakDuringSnapshotIndex -eq 1 }
$b3 = Get-RowByName -Report $rep3 -ClassName 'byte[]'
Test-Case 'byte[] は一過性 (残存率 0%, 単調増加率 50%)' { $null -ne $b3 -and $b3.UnreclaimedRatio -eq 0.0 -and $b3.MonotonicityRatio -eq 0.5 }
$dto3 = Get-RowByName -Report $rep3 -ClassName 'com.example.orderapp.WarOrderDto'
Test-Case 'WarOrderDto 残存率 = 200% (上限), 単調増加率 = 100%' { $null -ne $dto3 -and $dto3.UnreclaimedRatio -eq 2.0 -and $dto3.MonotonicityRatio -eq 1.0 }
Test-Case '3時点では 2時点比較の注記を出さない' { @($rep3.AnalysisNotes | Where-Object { $_ -match '2時点比較モード' }).Count -eq 0 }

Write-Section '=== 7. クラス行がないスナップショットを拒否 (コア API) ==='
$hdrOnly = Join-Path $tmpRoot 'header_only.txt'
New-HistogramFile -Path $hdrOnly -Rows @()
$lstE = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
$e1 = [JavaHeapDumpTool.HistogramParser]::ParseFile($hdrOnly, 'Before', 'e1', $null, $aOpts); $e1.SequenceOrder = 1; $lstE.Add($e1)
$e2 = [JavaHeapDumpTool.HistogramParser]::ParseFile($hdrOnly, 'After', 'e2', $null, $aOpts); $e2.SequenceOrder = 2; $lstE.Add($e2)
Test-Case '両方にクラス行がなければ判定を中止する' {
    $message = ''
    try { $null = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($lstE, (New-Object JavaHeapDumpTool.ScoringOptions)) }
    catch { $message = $_.Exception.Message }
    $message -match 'header_only\.txt' -and $message -match 'クラス行'
}

Write-Section '=== 8. Analyze-HeapDumps.ps1 E2E (OpenXml + JSON) ==='
$x2 = Join-Path $tmpRoot 'e2e_two.xlsx'
$res2 = Invoke-Analyzer -Arguments @('-BeforeFiles', $b2, '-AfterFiles', $a2, '-AppPackagePrefixes', 'com.example.orderapp.', '-ExcelEngine', 'OpenXml', '-OutputPath', $x2, '-ExportJsonSummary')
Test-Case '2ファイル: 終了コード 0 で Excel 生成' { $res2.ExitCode -eq 0 -and (Test-Path -LiteralPath $x2) }
Test-Case '2ファイル: コンソールに Before / After のファイル名を表示' { $res2.Output -match 'Before\s*:\s*run01_before_histo\.txt' -and $res2.Output -match 'After\s*:\s*run01_after_histo\.txt' }
$j2Path = [System.IO.Path]::ChangeExtension($x2, '.summary.json')
$j2 = $null
if (Test-Path -LiteralPath $j2Path) { $j2 = Get-Content -LiteralPath $j2Path -Raw -Encoding UTF8 | ConvertFrom-Json }
Test-Case 'JSON: comparisonMode = BEFORE_AFTER / hasDuringPhase = false' { $null -ne $j2 -and $j2.comparisonMode -eq 'BEFORE_AFTER' -and $j2.hasDuringPhase -eq $false }
Test-Case 'JSON: unreclaimedRatio = null (N/A)' { $null -ne $j2 -and $null -eq $j2.unreclaimedRatio }
Test-Case 'JSON: beforeSnapshot / afterSnapshot のファイル名' { $null -ne $j2 -and $j2.beforeSnapshot.fileName -eq 'run01_before_histo.txt' -and $j2.afterSnapshot.fileName -eq 'run01_after_histo.txt' }
Test-Case 'JSON: 純増 MB と topSuspects (UnreclaimedRatio = null)' { $null -ne $j2 -and [Math]::Abs($j2.netHeapGrowthMB - 8.57) -lt 0.01 -and @($j2.topSuspects).Count -gt 0 -and $null -eq @($j2.topSuspects)[0].UnreclaimedRatio }
if (Test-Path -LiteralPath $x2) {
    $sh2 = Get-XlsxSheetXml -XlsxPath $x2 -SheetNo 2
    Test-Case 'Excel 02: During Peak / 試験後残存率 / 単調増加率 = N/A' { (Get-XlsxCellText $sh2 'H5') -eq 'N/A' -and (Get-XlsxCellText $sh2 'M5') -eq 'N/A' -and (Get-XlsxCellText $sh2 'N5') -eq 'N/A' }
    Test-Case 'Excel 02: 純増 (MB) は数値' { $v = Get-XlsxCellText $sh2 'J5'; $d = 0.0; [double]::TryParse($v, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$d) }
    $sh3 = Get-XlsxSheetXml -XlsxPath $x2 -SheetNo 3
    # 2 スナップショット: 6 + 2*2 = 10 列の後に Before→During(K), During→After(L), 純増(M), 残存率(N), 単調増加率(O)
    Test-Case 'Excel 03: Before→During / During→After / 残存率 / 単調増加率 = N/A, 純増は数値' { (Get-XlsxCellText $sh3 'K5') -eq 'N/A' -and (Get-XlsxCellText $sh3 'L5') -eq 'N/A' -and (Get-XlsxCellText $sh3 'N5') -eq 'N/A' -and (Get-XlsxCellText $sh3 'O5') -eq 'N/A' -and (Get-XlsxCellText $sh3 'M5') -ne 'N/A' }
    $sh1 = Get-XlsxSheetXml -XlsxPath $x2 -SheetNo 1
    Test-Case 'Excel 01: 2時点比較モードの注記行 (A6)' { (Get-XlsxCellText $sh1 'A6') -match '2時点' }
}
else {
    Test-Case 'Excel 02/03/01 の N/A 検証 (Excel 未生成)' { $false }
}

$xi = Join-Path $tmpRoot 'e2e_identical.xlsx'
$idAfter = Join-Path $d2 'identical_after.txt'
New-HistogramFile -Path $idAfter -Rows $beforeRows
$resI = Invoke-Analyzer -Arguments @('-BeforeFiles', $b2, '-AfterFiles', $idAfter, '-AppPackagePrefixes', 'com.example.orderapp.', '-ExcelEngine', 'OpenXml', '-OutputPath', $xi, '-ExportJsonSummary')
$jI = $null
$jIPath = [System.IO.Path]::ChangeExtension($xi, '.summary.json')
if (Test-Path -LiteralPath $jIPath) { $jI = Get-Content -LiteralPath $jIPath -Raw -Encoding UTF8 | ConvertFrom-Json }
Test-Case '同一内容: 終了コード 0・純増 0・CRITICAL/HIGH にならない' { $resI.ExitCode -eq 0 -and $null -ne $jI -and $jI.netHeapGrowthMB -eq 0 -and $jI.overallVerdict -ne 'CRITICAL' -and $jI.overallVerdict -ne 'HIGH' }

$emptyAfter = Join-Path $d2 'empty_after.txt'
[System.IO.File]::WriteAllText($emptyAfter, '')
$xE = Join-Path $tmpRoot 'e2e_empty.xlsx'
$resE = Invoke-Analyzer -Arguments @('-BeforeFiles', $b2, '-AfterFiles', $emptyAfter, '-ExcelEngine', 'OpenXml', '-OutputPath', $xE)
Test-Case '空の After: 0 以外の終了コードで比較できない理由を表示' { $resE.ExitCode -ne 0 -and $resE.Output -match '比較' -and -not (Test-Path -LiteralPath $xE) }

$xH = Join-Path $tmpRoot 'e2e_hdr.xlsx'
$resH = Invoke-Analyzer -Arguments @('-BeforeFiles', $b2, '-AfterFiles', $hdrOnly, '-ExcelEngine', 'OpenXml', '-OutputPath', $xH)
Test-Case 'ヘッダのみ (クラス行 0 件) の After: 0 以外の終了コード' { $resH.ExitCode -ne 0 -and $resH.Output -match 'クラス行' -and -not (Test-Path -LiteralPath $xH) }

$emptyHprof = Join-Path $d2 'empty_after.hprof'
[System.IO.File]::WriteAllText($emptyHprof, '')
$resEh = Invoke-Analyzer -Arguments @('-BeforeFiles', $b2, '-AfterFiles', $emptyHprof, '-ExcelEngine', 'OpenXml', '-OutputPath', (Join-Path $tmpRoot 'e2e_emptyhprof.xlsx'))
Test-Case '空の After HPROF: 0 以外の終了コードでファイル名付きのエラー' { $resEh.ExitCode -ne 0 -and $resEh.Output -match 'empty_after\.hprof' -and $resEh.Output -match '解析に失敗' }

$resS = Invoke-Analyzer -Arguments @('-BeforeFiles', $b2, '-AfterFiles', $b2, '-ExcelEngine', 'OpenXml', '-OutputPath', (Join-Path $tmpRoot 'e2e_same.xlsx'))
Test-Case 'Before と After に同一パス: 0 以外の終了コード' { $resS.ExitCode -ne 0 -and $resS.Output -match '同一' }

$x3 = Join-Path $tmpRoot 'e2e_three.xlsx'
$res3 = Invoke-Analyzer -Arguments @('-InputDir', $d3, '-AppPackagePrefixes', 'com.example.orderapp.', '-ExcelEngine', 'OpenXml', '-OutputPath', $x3, '-ExportJsonSummary')
$j3 = $null
$j3Path = [System.IO.Path]::ChangeExtension($x3, '.summary.json')
if (Test-Path -LiteralPath $j3Path) { $j3 = Get-Content -LiteralPath $j3Path -Raw -Encoding UTF8 | ConvertFrom-Json }
Test-Case '3時点 E2E: TIME_SERIES・残存率は数値' { $res3.ExitCode -eq 0 -and $null -ne $j3 -and $j3.comparisonMode -eq 'TIME_SERIES' -and $null -ne $j3.unreclaimedRatio }

Write-Section '=== 9. 再レビュー指摘 (RJ-01 / RJ-02 / RJ-03 / RJ-05) ==='
function New-ManifestFile {
    param([string]$Path, [object[]]$Entries)
    [System.IO.File]::WriteAllText($Path, (@{ snapshots = $Entries } | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($false)))
}
function Get-ManifestInputs {
    param([string]$Path)
    $wv = $null
    $res = @(Get-SnapshotInputs -ManifestPath $Path -WarningVariable wv -WarningAction SilentlyContinue)
    return [PSCustomObject]@{ Inputs = $res; Warnings = @($wv) }
}
# RJ-01: 片方だけに明示ラベルがあるマニフェストでも、明示ラベルを優先する
# ファイル名からフェーズを推定できない名前 (snap_p = 試験後の内容, snap_q = 試験前の内容) で再現する
Copy-Item -LiteralPath (Join-Path $dRev '1_after_histo.txt') -Destination (Join-Path $dRev 'snap_p.txt') -Force
Copy-Item -LiteralPath (Join-Path $dRev '2_before_histo.txt') -Destination (Join-Path $dRev 'snap_q.txt') -Force
$mfCases = @(
    @{ Name = '[phase なし(after), Before(before)]'; Entries = @(@{ path = 'snap_p.txt' }, @{ path = 'snap_q.txt'; phase = 'Before' }) },
    @{ Name = '[During(after), Before(before)]'; Entries = @(@{ path = 'snap_p.txt'; phase = 'During' }, @{ path = 'snap_q.txt'; phase = 'Before' }) },
    @{ Name = '[After(after), phase なし(before)]'; Entries = @(@{ path = 'snap_p.txt'; phase = 'After' }, @{ path = 'snap_q.txt' }) },
    @{ Name = '[phase なし(before), After(after)]'; Entries = @(@{ path = 'snap_q.txt' }, @{ path = 'snap_p.txt'; phase = 'After' }) },
    @{ Name = '[Before(before), During(after)]'; Entries = @(@{ path = 'snap_q.txt'; phase = 'Before' }, @{ path = 'snap_p.txt'; phase = 'During' }) },
    @{ Name = '[Before(before), Before(after)] (同一ラベル → 位置で判定)'; Entries = @(@{ path = 'snap_q.txt'; phase = 'Before' }, @{ path = 'snap_p.txt'; phase = 'Before' }) },
    @{ Name = '[During(before), During(after)] (Before/After ラベルなし → 位置で判定)'; Entries = @(@{ path = 'snap_q.txt'; phase = 'During' }, @{ path = 'snap_p.txt'; phase = 'During' }) }
)
$mfNo = 0
foreach ($mc in $mfCases) {
    $mfNo++
    $mfPath = Join-Path $dRev ("manifest_rj01_{0}.json" -f $mfNo)
    New-ManifestFile -Path $mfPath -Entries $mc.Entries
    $mr = $null
    $mErr = ''
    try { $mr = Get-ManifestInputs -Path $mfPath } catch { $mErr = $_.Exception.Message }
    Test-Case ("RJ-01 マニフェスト {0}: before ファイルが Before・after ファイルが After" -f $mc.Name) { $mErr -eq '' -and $mr.Inputs.Count -eq 2 -and $mr.Inputs[0].FileName -eq 'snap_q.txt' -and $mr.Inputs[0].Phase -eq 'Before' -and $mr.Inputs[1].FileName -eq 'snap_p.txt' -and $mr.Inputs[1].Phase -eq 'After' }
    Test-Case ("RJ-01 マニフェスト {0}: 純増が正 (+8,985,000 bytes) でリークを見逃さない" -f $mc.Name) { $rr = Invoke-Core -Inputs $mr.Inputs; $rr.NetTotalHeapGrowthBytes -eq 8985000 -and $rr.BeforeSnapshotIndex -eq 0 -and $rr.AfterSnapshotIndex -eq 1 }
    Test-Case ("RJ-01 マニフェスト {0}: ラベルの付け替え・並べ替えで警告を出す" -f $mc.Name) { $null -ne $mr -and $mr.Warnings.Count -ge 1 }
}
$mfOk = Join-Path $dRev 'manifest_rj01_ok.json'
New-ManifestFile -Path $mfOk -Entries @(@{ path = '2_before_histo.txt'; phase = 'Before' }, @{ path = '1_after_histo.txt'; phase = 'After' })
$mrOk = $null
try { $mrOk = Get-ManifestInputs -Path $mfOk } catch { Write-Host ("  (マニフェスト読み込み失敗: {0})" -f $_.Exception.Message) -ForegroundColor Yellow }
Test-Case 'RJ-01 マニフェスト [Before, After]: そのまま・警告なし' { $null -ne $mrOk -and $mrOk.Inputs[0].FileName -eq '2_before_histo.txt' -and $mrOk.Warnings.Count -eq 0 }

# RJ-02: timestampUtc / snapshotId / phase をすべて書いたマニフェスト (README の「日時を明示」)
$mfTs = Join-Path $dRev 'manifest_rj02.json'
New-ManifestFile -Path $mfTs -Entries @(
    @{ path = '2_before_histo.txt'; phase = 'Before'; snapshotId = 'B0'; timestampUtc = '2026-12-14T09:00:00Z' },
    @{ path = '1_after_histo.txt'; phase = 'After'; snapshotId = 'A1'; timestampUtc = '2026-12-14T18:30:00Z' }
)
$mrTs = $null
$tsErr = ''
try { $mrTs = Get-ManifestInputs -Path $mfTs } catch { $tsErr = $_.Exception.Message }
Test-Case 'RJ-02 timestampUtc 付きマニフェストを読み込める' { $tsErr -eq '' -and $null -ne $mrTs -and $mrTs.Inputs.Count -eq 2 }
Test-Case 'RJ-02 timestampUtc / snapshotId がそのまま使われる (UTC)' {
    $t0 = [DateTime]$mrTs.Inputs[0].TimestampUtc
    $t1 = [DateTime]$mrTs.Inputs[1].TimestampUtc
    $t0.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss') -eq '2026-12-14T09:00:00' -and $t1.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss') -eq '2026-12-14T18:30:00' -and $mrTs.Inputs[0].SnapshotId -eq 'B0' -and $mrTs.Inputs[1].SnapshotId -eq 'A1'
}
$xTs = Join-Path $tmpRoot 'e2e_manifest_ts.xlsx'
$resTs = Invoke-Analyzer -Arguments @('-ManifestPath', $mfTs, '-ExcelEngine', 'OpenXml', '-OutputPath', $xTs)
Test-Case 'RJ-02 timestampUtc 付きマニフェストで E2E が終了コード 0' { $resTs.ExitCode -eq 0 -and (Test-Path -LiteralPath $xTs) }

# RJ-03: -InputDir で 2 ファイルの片方が使えない場合も、明示指定と同じくエラーで止める
$dDirEmpty = Join-Path $tmpRoot 'dir_empty_after'
New-Item -ItemType Directory -Path $dDirEmpty -Force | Out-Null
New-HistogramFile -Path (Join-Path $dDirEmpty 'x_before.txt') -Rows $beforeRows
[System.IO.File]::WriteAllText((Join-Path $dDirEmpty 'x_after.txt'), '')
$xDE = Join-Path $tmpRoot 'e2e_dir_empty.xlsx'
$resDE = Invoke-Analyzer -Arguments @('-InputDir', $dDirEmpty, '-ExcelEngine', 'OpenXml', '-OutputPath', $xDE)
Test-Case 'RJ-03 InputDir の After が空: 0 以外の終了コードで比較できない理由を表示' { $resDE.ExitCode -ne 0 -and $resDE.Output -match '比較' -and -not (Test-Path -LiteralPath $xDE) }
$dDirOne = Join-Path $tmpRoot 'dir_single'
New-Item -ItemType Directory -Path $dDirOne -Force | Out-Null
New-HistogramFile -Path (Join-Path $dDirOne 'x_after.txt') -Rows $afterRows
$xD1 = Join-Path $tmpRoot 'e2e_dir_single.xlsx'
$resD1 = Invoke-Analyzer -Arguments @('-InputDir', $dDirOne, '-ExcelEngine', 'OpenXml', '-OutputPath', $xD1)
Test-Case 'RJ-03 InputDir に有効なファイルが 1 件だけ (候補も 1 件): 従来どおり単一解析で終了コード 0' { $resD1.ExitCode -eq 0 -and (Test-Path -LiteralPath $xD1) }

# RJ-05 (1): +6 の簡易加点は入力が厳密に 2 ファイルの場合のみ。4 ファイル・2 フェーズは加点なし。
$dto4 = Get-RowByName -Report $rep4 -ClassName 'com.example.orderapp.WarOrderDto'
Test-Case 'RJ-05 4 ファイル入力は 2 ファイル専用の +6 加点なし（純増は同じ）' { $null -ne $dto4 -and $null -ne $dto -and $dto4.LeakScore -eq ($dto.LeakScore - 6) -and $dto4.NetGrowthBytes -eq 5990000 }

# RJ-05 (2): COM 出力の値行列 (Excel 不要で検証できる部分)
Import-Module (Join-Path $psModDir 'ExcelComReport.psm1') -Force
$comMod = Get-Module ExcelComReport
function Invoke-ComMatrix {
    param([string]$FunctionName, $Report)
    return ,(& $comMod { param($fn, $rp) & $fn -Report $rp } $FunctionName $Report)
}
$cTop2 = $null; $cSus2 = $null; $cTs2 = $null; $cTop3 = $null; $cSus3 = $null; $cTs3 = $null
try {
    $cTop2 = Invoke-ComMatrix 'New-ComTopSuspectMatrix' $rep2
    $cSus2 = Invoke-ComMatrix 'New-ComSuspectRankingMatrix' $rep2
    $cTs2  = Invoke-ComMatrix 'New-ComTimeSeriesMatrix' $rep2
    $cTop3 = Invoke-ComMatrix 'New-ComTopSuspectMatrix' $rep3
    $cSus3 = Invoke-ComMatrix 'New-ComSuspectRankingMatrix' $rep3
    $cTs3  = Invoke-ComMatrix 'New-ComTimeSeriesMatrix' $rep3
}
catch { Write-Host ("  (COM 行列関数の呼び出しに失敗: {0})" -f $_.Exception.Message) -ForegroundColor Yellow }
Test-Case 'RJ-05 COM 01 TOP10 行列 (2ファイル): During Peak[7] / 残存率[9] = N/A, 純増[4] は数値' { $null -ne $cTop2 -and $cTop2[0, 7] -eq 'N/A' -and $cTop2[0, 9] -eq 'N/A' -and $cTop2[0, 4] -is [double] }
Test-Case 'RJ-05 COM 02 ランキング行列 (2ファイル): During Peak[7] / 残存率[12] / 単調増加率[13] = N/A' { $null -ne $cSus2 -and $cSus2[0, 7] -eq 'N/A' -and $cSus2[0, 12] -eq 'N/A' -and $cSus2[0, 13] -eq 'N/A' -and $cSus2[0, 9] -is [double] }
Test-Case 'RJ-05 COM 03 時系列行列 (2ファイル): Before→During / During→After / 残存率 / 単調増加率 = N/A, 純増は数値' { $null -ne $cTs2 -and $cTs2[0, 10] -eq 'N/A' -and $cTs2[0, 11] -eq 'N/A' -and $cTs2[0, 12] -is [double] -and $cTs2[0, 13] -eq 'N/A' -and $cTs2[0, 14] -eq 'N/A' }
Test-Case 'RJ-05 COM 行列 (3時点): N/A ではなく数値' { $null -ne $cTop3 -and $cTop3[0, 7] -is [double] -and $cTop3[0, 9] -is [double] -and $cSus3[0, 12] -is [double] -and $cSus3[0, 13] -is [double] -and $cTs3[0, 12] -is [double] -and $cTs3[0, 15] -is [double] -and $cTs3[0, 16] -is [double] }

# RJ-05 (3): OpenXml 01 シート TOP10 の During Peak (H) / 残存率 (J)
function Get-Top10FirstRow {
    param([string]$SheetXml)
    $m = [regex]::Match($SheetXml, '<c r="H(\d+)"[^>]*t="inlineStr"><is><t[^>]*>クラス別 During 最大 \(MB\)</t>')
    if (-not $m.Success) { return -1 }
    return ([int]$m.Groups[1].Value + 1)
}
if (Test-Path -LiteralPath $x2) {
    $s1x2 = Get-XlsxSheetXml -XlsxPath $x2 -SheetNo 1
    $tr2 = Get-Top10FirstRow $s1x2
    Test-Case 'RJ-05 Excel 01 TOP10 (2ファイル): H / J 列 = N/A, E 列は数値' { $tr2 -gt 0 -and (Get-XlsxCellText $s1x2 ("H{0}" -f $tr2)) -eq 'N/A' -and (Get-XlsxCellText $s1x2 ("J{0}" -f $tr2)) -eq 'N/A' -and (Get-XlsxCellText $s1x2 ("E{0}" -f $tr2)) -ne 'N/A' }
}
else { Test-Case 'RJ-05 Excel 01 TOP10 (2ファイル) (Excel 未生成)' { $false } }
if (Test-Path -LiteralPath $x3) {
    $s1x3 = Get-XlsxSheetXml -XlsxPath $x3 -SheetNo 1
    $tr3 = Get-Top10FirstRow $s1x3
    Test-Case 'RJ-05 Excel 01 TOP10 (3時点): H / J 列は数値' { $tr3 -gt 0 -and (Get-XlsxCellText $s1x3 ("H{0}" -f $tr3)) -ne 'N/A' -and (Get-XlsxCellText $s1x3 ("J{0}" -f $tr3)) -ne 'N/A' -and $null -ne (Get-XlsxCellText $s1x3 ("J{0}" -f $tr3)) }
}
else { Test-Case 'RJ-05 Excel 01 TOP10 (3時点) (Excel 未生成)' { $false } }

# RJ-08: 解析失敗時に元の例外を InnerException として保持するよう変更したため、表示メッセージが劣化していないことを確認する
Test-Case 'RJ-08 空 HPROF のエラー表示にファイル名と元の例外メッセージ (EOF) が残る' { $resEh.Output -match 'empty_after\.hprof' -and $resEh.Output -match 'EOF' }

Write-Section '=== 10. 第2回再レビュー指摘 (RJ2-01 / RJ2-02 / RJ2-05) ==='
function Invoke-PwshScript {
    # 子プロセスの PowerShell でスクリプトを実行する。Tz を指定すると環境変数 TZ を設定する (Linux/macOS で有効。Windows では無視される)
    param([string]$ScriptPath, [string[]]$ScriptArgs = @(), [string]$Tz = '')
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = (Get-Process -Id $PID).Path
    $argText = '-NoProfile '
    if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) { $argText += '-ExecutionPolicy Bypass ' }
    $argText += ('-File "{0}"' -f $ScriptPath)
    foreach ($sa in $ScriptArgs) { $argText += (' "{0}"' -f $sa) }
    $psi.Arguments = $argText
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    if (-not [string]::IsNullOrEmpty($Tz)) { $psi.EnvironmentVariables['TZ'] = $Tz }
    $proc = [System.Diagnostics.Process]::Start($psi)
    $stdout = $proc.StandardOutput.ReadToEnd()
    $stderr = $proc.StandardError.ReadToEnd()
    $proc.WaitForExit()
    return [PSCustomObject]@{ ExitCode = $proc.ExitCode; Output = ($stdout + $stderr) }
}
function Get-KeyValueLine {
    param([string]$Text, [string]$Key)
    $m = [regex]::Match($Text, ('(?m)^' + [regex]::Escape($Key) + '=(.*?)\s*$'))
    if ($m.Success) { return $m.Groups[1].Value }
    return $null
}
$isWindowsHost = ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT)

# RJ2-01 / RJ2-05: timestampUtc の UTC 変換 (オフセットなし = UTC とみなす)。UTC 以外のタイムゾーン (Asia/Tokyo) の子プロセスで確認する
$mfNoOff = Join-Path $dRev 'manifest_rj2_nooffset.json'
New-ManifestFile -Path $mfNoOff -Entries @(
    @{ path = 'snap_q.txt'; phase = 'Before'; timestampUtc = '2026-12-14T09:00:00' },
    @{ path = 'snap_p.txt'; phase = 'After'; timestampUtc = '2026-12-14T11:00:00' }
)
$tzScript = Join-Path $tmpRoot 'rj2_tz_check.ps1'
$tzBody = @'
param([string]$ModDir, [string]$Manifest)
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $ModDir 'InputDiscovery.psm1') -Force
$mod = Get-Module InputDiscovery
function Format-Ts { param($d) if ($null -eq $d) { return 'null' } if ($d -isnot [DateTime]) { return ('invalid:' + (@($d) -join ' ')) } return ($d.ToString('yyyy-MM-ddTHH:mm:ss') + '|' + $d.Kind) }
function Convert-Ts { param($v) try { return (& $mod { param($x) ConvertTo-ManifestUtcTimestamp -Value $x } $v) } catch { Write-Output ('ERROR: ' + $_.Exception.Message); return $null } }
# マニフェスト経由 (Get-SnapshotInputs) の確認を先に行う (内部関数がない旧版でも挙動を比較できるように)
$inp = @(Get-SnapshotInputs -ManifestPath $Manifest -WarningAction SilentlyContinue)
'M_BEFORE=' + (Format-Ts $inp[0].TimestampUtc)
'M_AFTER=' + (Format-Ts $inp[1].TimestampUtc)
'OFFSET=' + [TimeZoneInfo]::Local.GetUtcOffset((New-Object DateTime 2026, 12, 14)).TotalHours
'S_NOOFFSET=' + (Format-Ts (Convert-Ts '2026-12-14T09:00:00'))
'S_Z=' + (Format-Ts (Convert-Ts '2026-12-14T09:00:00Z'))
'S_PLUS9=' + (Format-Ts (Convert-Ts '2026-12-14T18:00:00+09:00'))
'S_EMPTY=' + (Format-Ts (Convert-Ts ''))
'D_UNSPEC=' + (Format-Ts (Convert-Ts ([DateTime]::SpecifyKind((New-Object DateTime 2026, 12, 14, 9, 0, 0), [System.DateTimeKind]::Unspecified))))
'D_UTC=' + (Format-Ts (Convert-Ts ([DateTime]::SpecifyKind((New-Object DateTime 2026, 12, 14, 9, 0, 0), [System.DateTimeKind]::Utc))))
$loc = [DateTime]::SpecifyKind((New-Object DateTime 2026, 12, 14, 18, 0, 0), [System.DateTimeKind]::Local)
$locRes = Convert-Ts $loc
'D_LOCAL_OK=' + ($null -ne $locRes -and $locRes -is [DateTime] -and $locRes.Kind -eq [System.DateTimeKind]::Utc -and $locRes.Ticks -eq $loc.ToUniversalTime().Ticks)
'@
[System.IO.File]::WriteAllText($tzScript, $tzBody, (New-Object System.Text.UTF8Encoding($true)))
$tzRes = Invoke-PwshScript -ScriptPath $tzScript -ScriptArgs @($psModDir, $mfNoOff) -Tz 'Asia/Tokyo'
$tzOut = $tzRes.Output
Test-Case 'RJ2-01 子プロセス (TZ=Asia/Tokyo) が終了コード 0' { $tzRes.ExitCode -eq 0 }
if (-not $isWindowsHost) {
    Test-Case 'RJ2-01 子プロセスのタイムゾーンが UTC 以外 (+9 時間) になっている (TZ が有効)' { (Get-KeyValueLine $tzOut 'OFFSET') -eq '9' }
}
Test-Case 'RJ2-01/05 文字列・オフセットなし → UTC とみなす (AssumeUniversal)' { (Get-KeyValueLine $tzOut 'S_NOOFFSET') -eq '2026-12-14T09:00:00|Utc' }
Test-Case 'RJ2-01 文字列・Z → 09:00 UTC' { (Get-KeyValueLine $tzOut 'S_Z') -eq '2026-12-14T09:00:00|Utc' }
Test-Case 'RJ2-01 文字列・+09:00 → 09:00 UTC に換算' { (Get-KeyValueLine $tzOut 'S_PLUS9') -eq '2026-12-14T09:00:00|Utc' }
Test-Case 'RJ2-01 空文字 → null (ファイル名・更新日時から推定)' { (Get-KeyValueLine $tzOut 'S_EMPTY') -eq 'null' }
Test-Case 'RJ2-01/05 DateTime (Kind=Unspecified, PS7 のオフセットなし) → ずらさず UTC (SpecifyKind)' { (Get-KeyValueLine $tzOut 'D_UNSPEC') -eq '2026-12-14T09:00:00|Utc' }
Test-Case 'RJ2-01 DateTime (Kind=Utc) → そのまま' { (Get-KeyValueLine $tzOut 'D_UTC') -eq '2026-12-14T09:00:00|Utc' }
Test-Case 'RJ2-05 DateTime (Kind=Local, PS7 のオフセット付き) → UTC に換算し Kind=Utc (ToUniversalTime)' { (Get-KeyValueLine $tzOut 'D_LOCAL_OK') -eq 'True' }
Test-Case 'RJ2-01 オフセットなしのマニフェスト (TZ=Asia/Tokyo) → 09:00 / 11:00 UTC のまま' { (Get-KeyValueLine $tzOut 'M_BEFORE') -eq '2026-12-14T09:00:00|Utc' -and (Get-KeyValueLine $tzOut 'M_AFTER') -eq '2026-12-14T11:00:00|Utc' }

# RJ2-02: 明示指定したファイルが -InputDir にもある場合は 1 件として数える (main と同じ単一解析・終了コード 0)
$dDup = Join-Path $tmpRoot 'dir_dup_explicit'
New-Item -ItemType Directory -Path $dDup -Force | Out-Null
$dupFile = Join-Path $dDup 'x_before.txt'
New-HistogramFile -Path $dupFile -Rows $beforeRows
$xDup = Join-Path $tmpRoot 'e2e_dup_explicit.xlsx'
$resDup = Invoke-Analyzer -Arguments @('-BeforeFiles', $dupFile, '-InputDir', $dDup, '-ExcelEngine', 'OpenXml', '-OutputPath', $xDup)
Test-Case 'RJ2-02 -BeforeFiles x と x だけの -InputDir: 単一スナップショット解析で終了コード 0' { $resDup.ExitCode -eq 0 -and (Test-Path -LiteralPath $xDup) -and $resDup.Output -match '単一スナップショット' -and $resDup.Output -notmatch '同一のファイル' }

# RJ2-05: HPROF の解析失敗で、元の例外が InnerException として保持される
$innerScript = Join-Path $tmpRoot 'rj2_inner_check.ps1'
$innerBody = @'
param([string]$Main, [string]$Before, [string]$After, [string]$Out)
try {
    & $Main -BeforeFiles $Before -AfterFiles $After -ExcelEngine OpenXml -OutputPath $Out *> $null
    'RESULT=NOEXCEPTION'
}
catch {
    $ex = $_.Exception
    'RESULT=EXCEPTION'
    'OUTER=' + $ex.Message
    'HASINNER=' + ($null -ne $ex.InnerException)
    if ($null -ne $ex.InnerException) { 'INNER=' + $ex.InnerException.Message }
}
'@
[System.IO.File]::WriteAllText($innerScript, $innerBody, (New-Object System.Text.UTF8Encoding($true)))
$innerRes = Invoke-PwshScript -ScriptPath $innerScript -ScriptArgs @($mainScript, $b2, $emptyHprof, (Join-Path $tmpRoot 'e2e_inner.xlsx'))
Test-Case 'RJ2-05 空 HPROF: 外側の例外メッセージにファイル名、InnerException に元の例外 (EOF)' {
    (Get-KeyValueLine $innerRes.Output 'RESULT') -eq 'EXCEPTION' -and
    (Get-KeyValueLine $innerRes.Output 'OUTER') -match 'empty_after\.hprof' -and
    (Get-KeyValueLine $innerRes.Output 'HASINNER') -eq 'True' -and
    (Get-KeyValueLine $innerRes.Output 'INNER') -match 'EOF'
}

Write-Section '=== 11. 第3回再レビュー指摘 (RJ3-01 / RJ3-02 / RJ3-03) ==='
$dR3 = Join-Path $tmpRoot 'rj3'
$dR3Other = Join-Path $tmpRoot 'rj3_other'
$dR3Only = Join-Path $tmpRoot 'rj3_only'
foreach ($dd in @($dR3, $dR3Other, $dR3Only)) { New-Item -ItemType Directory -Path $dd -Force | Out-Null }
$r3B = Join-Path $dR3 'B.txt'
New-HistogramFile -Path $r3B -Rows $beforeRows
$r3Y = Join-Path $dR3Other 'Y_after.txt'
New-HistogramFile -Path $r3Y -Rows $afterRows
$r3Only = Join-Path $dR3Only 'x_before.txt'
New-HistogramFile -Path $r3Only -Rows $beforeRows
$r3BRel = [System.IO.Path]::Combine($dR3, '..', 'rj3', 'B.txt')
$r3BCase = Join-Path $dR3 'b.TXT'

# RJ3-01 (a): マニフェストの Before と After に同じ path
$mfDup = Join-Path $dR3 'm_dup.json'
New-ManifestFile -Path $mfDup -Entries @(@{ path = 'B.txt'; phase = 'Before' }, @{ path = 'B.txt'; phase = 'After' })
$xM1 = Join-Path $tmpRoot 'e2e_rj3_manifest_dup.xlsx'
$resM1 = Invoke-Analyzer -Arguments @('-ManifestPath', $mfDup, '-ExcelEngine', 'OpenXml', '-OutputPath', $xM1)
Test-Case 'RJ3-01 マニフェストの Before / After に同じ path: 0 以外の終了コードで「同一のファイル」' { $resM1.ExitCode -ne 0 -and $resM1.Output -match '同一のファイル' -and -not (Test-Path -LiteralPath $xM1) }
# RJ3-01 (a'): マニフェスト内で表記だけ違う同じファイル (../ を含む相対パス)
$mfDupRel = Join-Path $dR3 'm_dup_rel.json'
New-ManifestFile -Path $mfDupRel -Entries @(@{ path = 'B.txt'; phase = 'Before' }, @{ path = '../rj3/B.txt'; phase = 'After' })
$resM1r = Invoke-Analyzer -Arguments @('-ManifestPath', $mfDupRel, '-ExcelEngine', 'OpenXml', '-OutputPath', (Join-Path $tmpRoot 'e2e_rj3_manifest_dup_rel.xlsx'))
Test-Case 'RJ3-01 マニフェストの B.txt と ../rj3/B.txt (同じファイル): 0 以外の終了コードで「同一のファイル」' { $resM1r.ExitCode -ne 0 -and $resM1r.Output -match '同一のファイル' }
# RJ3-01 (b): マニフェストの Before と -AfterFiles に同じファイル
$mfOne = Join-Path $dR3 'm_before_only.json'
New-ManifestFile -Path $mfOne -Entries @(@{ path = 'B.txt'; phase = 'Before' })
$xM2 = Join-Path $tmpRoot 'e2e_rj3_manifest_explicit.xlsx'
$resM2 = Invoke-Analyzer -Arguments @('-ManifestPath', $mfOne, '-AfterFiles', $r3B, '-ExcelEngine', 'OpenXml', '-OutputPath', $xM2)
Test-Case 'RJ3-01 マニフェスト Before=B と -AfterFiles B: 0 以外の終了コードで「同一のファイル」' { $resM2.ExitCode -ne 0 -and $resM2.Output -match '同一のファイル' -and -not (Test-Path -LiteralPath $xM2) }

# RJ3-02: -BeforeFiles B -AfterFiles B に別の有効ファイルを含む -InputDir を加えても、明示した After=B を黙って無視しない
$xM3 = Join-Path $tmpRoot 'e2e_rj3_dup_plus_dir.xlsx'
$resM3 = Invoke-Analyzer -Arguments @('-BeforeFiles', $r3B, '-AfterFiles', $r3B, '-InputDir', $dR3Other, '-ExcelEngine', 'OpenXml', '-OutputPath', $xM3)
Test-Case 'RJ3-02 -BeforeFiles B -AfterFiles B ＋ 別ファイルを含む -InputDir: 0 以外の終了コードで「同一のファイル」' { $resM3.ExitCode -ne 0 -and $resM3.Output -match '同一のファイル' -and -not (Test-Path -LiteralPath $xM3) }

# RJ3-03: パスの正規化 (../)・大文字小文字・-InputDir 由来の重複除去
$resM4 = Invoke-Analyzer -Arguments @('-BeforeFiles', $r3B, '-AfterFiles', $r3BRel, '-ExcelEngine', 'OpenXml', '-OutputPath', (Join-Path $tmpRoot 'e2e_rj3_rel.xlsx'))
Test-Case 'RJ3-03 -BeforeFiles x と -AfterFiles dir/../dir/x: 0 以外の終了コードで「同一のファイル」' { $resM4.ExitCode -ne 0 -and $resM4.Output -match '同一のファイル' }
$mfOnly = Join-Path $dR3Only 'm.json'
New-ManifestFile -Path $mfOnly -Entries @(@{ path = 'x_before.txt'; phase = 'Before' })
$xM5 = Join-Path $tmpRoot 'e2e_rj3_manifest_plus_dir.xlsx'
$resM5 = Invoke-Analyzer -Arguments @('-ManifestPath', $mfOnly, '-InputDir', $dR3Only, '-ExcelEngine', 'OpenXml', '-OutputPath', $xM5)
Test-Case 'RJ3-03 マニフェスト Before=x と x だけの -InputDir: 1 件として単一解析・終了コード 0' { $resM5.ExitCode -eq 0 -and (Test-Path -LiteralPath $xM5) -and $resM5.Output -match '単一スナップショット' }
$fdRel = $null; $fdCase = $null; $fdNone = 'unset'; $fdMf = $null; $fdMfEx = $null; $cpCase = @(); $cpMf = @()
try {
    $fdRel = Find-DuplicateSnapshotPath -BeforeFiles @($r3B) -AfterFiles @($r3BRel)
    $fdCase = Find-DuplicateSnapshotPath -BeforeFiles @($r3B) -AfterFiles @($r3BCase)
    $fdNone = Find-DuplicateSnapshotPath -BeforeFiles @($r3B) -AfterFiles @($r3Y)
    $fdMf = Find-DuplicateSnapshotPath -ManifestPath $mfDup
    $fdMfEx = Find-DuplicateSnapshotPath -ManifestPath $mfOne -AfterFiles @($r3B)
    $cpCase = @(Get-SnapshotCandidatePaths -BeforeFiles @((Join-Path $dR3Only 'X_BEFORE.TXT')) -InputDir $dR3Only)
    $cpMf = @(Get-SnapshotCandidatePaths -ManifestPath $mfDup)
}
catch { Write-Host ("  (重複チェック関数の呼び出しに失敗: {0})" -f $_.Exception.Message) -ForegroundColor Yellow }
Test-Case 'RJ3-03 Find-DuplicateSnapshotPath: x と dir/../dir/x を同じファイルとして正規化したパスを返す' { $fdRel -eq [System.IO.Path]::GetFullPath($r3B) }
Test-Case 'RJ3-03 Find-DuplicateSnapshotPath: 大文字小文字だけ違うパスも同じファイル扱い (Get-SnapshotInputs と同じ規則)' { $null -ne $fdCase }
Test-Case 'RJ3-03 Find-DuplicateSnapshotPath: 別ファイルなら $null' { $null -eq $fdNone }
Test-Case 'RJ3-03 Find-DuplicateSnapshotPath: マニフェスト内の重複、マニフェストと明示指定の重複を検出' { $fdMf -eq [System.IO.Path]::GetFullPath($r3B) -and $fdMfEx -eq [System.IO.Path]::GetFullPath($r3B) }
Test-Case 'RJ3-03 Get-SnapshotCandidatePaths: -InputDir 由来の重複は大文字小文字を区別せず除去 (1 件)' { $cpCase.Count -eq 1 }
Test-Case 'RJ3-03 Get-SnapshotCandidatePaths: マニフェスト・明示指定どうしの重複は除去しない (重複チェックで止めるため)' { $cpMf.Count -eq 2 }

Write-Section '=== 12. after 同士のペア比較 (同一日・別時刻 / 別日) ==='
$dPairDay = Join-Path $tmpRoot 'pair_same_day'
New-Item -ItemType Directory -Path $dPairDay -Force | Out-Null
New-HistogramFile -Path (Join-Path $dPairDay 'heap_histogram_after_20261214_103000.txt') -Rows $beforeRows
New-HistogramFile -Path (Join-Path $dPairDay 'heap_histogram_after_20261214_153000.txt') -Rows $afterRows
$inPairDay = @(Get-SnapshotInputs -InputDir $dPairDay)
$repPairDay = Invoke-Core -Inputs $inPairDay
Test-Case 'after 同士 (同一日・別時刻): 古い方が Before、新しい方が After として比較される' { $inPairDay.Count -eq 2 -and $inPairDay[0].Phase -eq 'Before' -and $inPairDay[0].FileName -eq 'heap_histogram_after_20261214_103000.txt' -and $inPairDay[1].Phase -eq 'After' -and $inPairDay[1].FileName -eq 'heap_histogram_after_20261214_153000.txt' }
Test-Case 'after 同士 (同一日・別時刻): 純増 = After - Before (正の値)' { $repPairDay.NetTotalHeapGrowthBytes -eq 8985000 }

$dPairDays = Join-Path $tmpRoot 'pair_diff_days'
New-Item -ItemType Directory -Path $dPairDays -Force | Out-Null
New-HistogramFile -Path (Join-Path $dPairDays 'heap_histogram_after_20261214_103000.txt') -Rows $beforeRows
New-HistogramFile -Path (Join-Path $dPairDays 'heap_histogram_after_20261215_103000.txt') -Rows $afterRows
$inPairDays = @(Get-SnapshotInputs -InputDir $dPairDays)
$repPairDays = Invoke-Core -Inputs $inPairDays
Test-Case 'after 同士 (別日): 日付の古い方が Before、新しい方が After として比較される' { $inPairDays.Count -eq 2 -and $inPairDays[0].Phase -eq 'Before' -and $inPairDays[0].FileName -eq 'heap_histogram_after_20261214_103000.txt' -and $inPairDays[1].Phase -eq 'After' -and $inPairDays[1].FileName -eq 'heap_histogram_after_20261215_103000.txt' }
Test-Case 'after 同士 (別日): 純増 = After - Before (正の値)' { $repPairDays.NetTotalHeapGrowthBytes -eq 8985000 }

Write-Section '=== 13. before 同士の比較でヒープが減少した場合の Excel・JSON ==='
$oldBefore = Join-Path $tmpRoot 'z_before_20261214_100000.txt'
$newBefore = Join-Path $tmpRoot 'a_BEFORE_20261214_100001.txt'
New-HistogramFile -Path $oldBefore -Rows $afterRows
New-HistogramFile -Path $newBefore -Rows $beforeRows
$pairOut = Join-Path $tmpRoot 'pair_decrease.xlsx'
& $mainScript -BeforeFiles @($newBefore,$oldBefore) -OutputPath $pairOut -NoDialog -ExcelEngine OpenXml -ExportJsonSummary -NoCharts | Out-Null
$audit = Get-XlsxSheetXml $pairOut 8
$pairSummary = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($pairOut, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
Test-Case 'before 同士: 1 秒差の日時順と比較フェーズが Excel・JSON で一致する' {
    (Get-XlsxCellText $audit 'C5') -eq 'Before' -and (Get-XlsxCellText $audit 'E5') -eq $pairSummary.beforeSnapshot.fileName -and
    (Get-XlsxCellText $audit 'C6') -eq 'After' -and (Get-XlsxCellText $audit 'E6') -eq $pairSummary.afterSnapshot.fileName -and
    $pairSummary.beforeSnapshot.fileName -eq [IO.Path]::GetFileName($oldBefore) -and $pairSummary.afterSnapshot.fileName -eq [IO.Path]::GetFileName($newBefore)
}
Test-Case 'before 同士: ヒープ減少時は純増が負の値になる' {
    $pairSummary.netHeapGrowthMB -eq [Math]::Round(-8985000 / 1MB, 2) -and
    (Get-XlsxCellText (Get-XlsxSheetXml $pairOut 1) 'C5') -match '^-'
}

Write-Section '=== 14. 時刻の出典 (ファイル名順の 2 件でも確認できた採取時刻を残す) ==='
function ConvertTo-UtcText {
    param($Value)
    if ($null -eq $Value) { return $null }
    if ($Value -is [DateTime]) { return $Value.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ss') }
    return ([DateTime]::Parse([string]$Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AdjustToUniversal)).ToString('yyyy-MM-ddTHH:mm:ss')
}
function Copy-HprofWithHeaderTime {
    # A zero header value is out of range, which the engine reports as an unknown time.
    param([string]$Source, [string]$Destination, $TimeUtc)
    $raw = [IO.File]::ReadAllBytes($Source)
    $pos = [Array]::IndexOf($raw, [byte]0) + 1 + 4
    $ms = if ($null -eq $TimeUtc) { [long]0 } else { ([DateTimeOffset][DateTime]$TimeUtc).ToUnixTimeMilliseconds() }
    $bytes = [BitConverter]::GetBytes([long]$ms)
    if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($bytes) }
    [Array]::Copy($bytes, 0, $raw, $pos, 8)
    [IO.File]::WriteAllBytes($Destination, $raw)
}
$synDir = Join-Path $tmpRoot 'synthetic'
& (Join-Path $repoRoot 'scripts\test\Generate-SampleData.ps1') -OutputDir $synDir -SyntheticOnly | Out-Null

# Reversed headers: the older file name carries the newer HPROF header time.
$dRevHdr = Join-Path $tmpRoot 'pair_reversed_headers'
New-Item -ItemType Directory -Path $dRevHdr -Force | Out-Null
$revOld = 'heap_after_20261215_100000.hprof'
$revNew = 'heap_after_20261215_110000.hprof'
Copy-HprofWithHeaderTime (Join-Path $synDir '01_before.hprof') (Join-Path $dRevHdr $revOld) ([DateTime]::new(2026, 12, 15, 12, 0, 0, [DateTimeKind]::Utc))
Copy-HprofWithHeaderTime (Join-Path $synDir '03_after.hprof') (Join-Path $dRevHdr $revNew) ([DateTime]::new(2026, 12, 15, 9, 0, 0, [DateTimeKind]::Utc))
$xRevHdr = Join-Path $tmpRoot 'pair_reversed_headers.xlsx'
& $mainScript -InputDir $dRevHdr -NoDialog -ExcelEngine OpenXml -ExportJsonSummary -NoCharts -OutputPath $xRevHdr -WarningAction SilentlyContinue | Out-Null
$jRevHdr = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($xRevHdr, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
Test-Case 'ヘッダーが逆順の After 同士: 順序はファイル名日時のまま、両方のヘッダー時刻と出典が JSON に残る' {
    $jRevHdr.beforeSnapshot.fileName -eq $revOld -and $jRevHdr.afterSnapshot.fileName -eq $revNew -and
    $jRevHdr.beforeSnapshot.timestampSource -eq 'FileName' -and $jRevHdr.afterSnapshot.timestampSource -eq 'FileName' -and
    (ConvertTo-UtcText $jRevHdr.beforeSnapshot.timestampUtc) -eq '2026-12-15T10:00:00' -and
    (ConvertTo-UtcText $jRevHdr.beforeSnapshot.acquisitionTimestampUtc) -eq '2026-12-15T12:00:00' -and
    (ConvertTo-UtcText $jRevHdr.afterSnapshot.acquisitionTimestampUtc) -eq '2026-12-15T09:00:00' -and
    ($jRevHdr.analysisNotes -join ' ') -like '*HPROF ヘッダー*順序が一致しない*'
}
$auditRev = Get-XlsxSheetXml $xRevHdr 8
Test-Case 'ヘッダーが逆順の After 同士: シート 08 に時刻の出典とヘッダー時刻の両方が出る' {
    (Get-XlsxCellText $auditRev 'G4') -eq '時刻(UTC)' -and (Get-XlsxCellText $auditRev 'H4') -eq '時刻の出典' -and
    (Get-XlsxCellText $auditRev 'G5') -eq '2026-12-15 10:00:00' -and
    (Get-XlsxCellText $auditRev 'H5') -eq 'ファイル名 / HPROFヘッダー: 2026-12-15 12:00:00' -and
    (Get-XlsxCellText $auditRev 'H6') -eq 'ファイル名 / HPROFヘッダー: 2026-12-15 09:00:00'
}

# Only one header is in range: it is kept although both rows show the file name times.
$dOneHdr = Join-Path $tmpRoot 'pair_one_header'
New-Item -ItemType Directory -Path $dOneHdr -Force | Out-Null
$oneOld = 'heap_before_20261214_100000.hprof'
$oneNew = 'heap_before_20261214_110000.hprof'
Copy-HprofWithHeaderTime (Join-Path $synDir '01_before.hprof') (Join-Path $dOneHdr $oneOld) ([DateTime]::new(2026, 12, 14, 10, 0, 5, [DateTimeKind]::Utc))
Copy-HprofWithHeaderTime (Join-Path $synDir '03_after.hprof') (Join-Path $dOneHdr $oneNew) $null
$xOneHdr = Join-Path $tmpRoot 'pair_one_header.xlsx'
& $mainScript -InputDir $dOneHdr -NoDialog -ExcelEngine OpenXml -ExportJsonSummary -NoCharts -OutputPath $xOneHdr -WarningAction SilentlyContinue | Out-Null
$jOneHdr = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($xOneHdr, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
Test-Case '片方だけヘッダー時刻がある Before 同士: 有効なヘッダー時刻を捨てず、もう片方は null' {
    $jOneHdr.beforeSnapshot.fileName -eq $oneOld -and $jOneHdr.afterSnapshot.fileName -eq $oneNew -and
    $jOneHdr.beforeSnapshot.timestampSource -eq 'FileName' -and $jOneHdr.afterSnapshot.timestampSource -eq 'FileName' -and
    (ConvertTo-UtcText $jOneHdr.beforeSnapshot.acquisitionTimestampUtc) -eq '2026-12-14T10:00:05' -and
    $null -eq $jOneHdr.afterSnapshot.acquisitionTimestampUtc
}
$auditOne = Get-XlsxSheetXml $xOneHdr 8
Test-Case '片方だけヘッダー時刻がある Before 同士: シート 08 の出典にヘッダー時刻が残る' {
    (Get-XlsxCellText $auditOne 'H5') -eq 'ファイル名 / HPROFヘッダー: 2026-12-14 10:00:05' -and (Get-XlsxCellText $auditOne 'H6') -eq 'ファイル名'
}

# A single HPROF whose header is out of range shows an unknown time instead of 1970-01-01.
$xNoHdr = Join-Path $tmpRoot 'single_no_header.xlsx'
& $mainScript -AfterFiles (Join-Path $dOneHdr $oneNew) -NoDialog -ExcelEngine OpenXml -ExportJsonSummary -NoCharts -OutputPath $xNoHdr -WarningAction SilentlyContinue | Out-Null
$auditNoHdr = Get-XlsxSheetXml $xNoHdr 8
$jNoHdr = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($xNoHdr, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
Test-Case '範囲外の HPROF ヘッダー: 1970-01-01 を採取時刻として出さず、不明と表示する' {
    (Get-XlsxCellText $auditNoHdr 'G5') -eq '不明' -and (Get-XlsxCellText $auditNoHdr 'H5') -eq '不明 (採取時刻としては未確認)' -and
    $null -eq $jNoHdr.afterSnapshot.timestampUtc -and $jNoHdr.afterSnapshot.timestampSource -eq 'Unknown'
}

# Histograms with neither a manifest time nor a file name time use the modification time.
if (Test-Path -LiteralPath $x2) {
    $audit2 = Get-XlsxSheetXml $x2 8
    Test-Case '更新日時しかないヒストグラム: シート 08 の出典が「ファイル更新日時 (採取時刻としては未確認)」' {
        (Get-XlsxCellText $audit2 'H5') -eq 'ファイル更新日時 (採取時刻としては未確認)' -and $null -ne $j2 -and $j2.beforeSnapshot.timestampSource -eq 'LastWriteTime'
    }
}
Test-Case 'ファイル名日時で並べたヒストグラム同士: シート 08 の出典が「ファイル名」' {
    (Get-XlsxCellText $audit 'H5') -eq 'ファイル名' -and $pairSummary.beforeSnapshot.timestampSource -eq 'FileName'
}

Write-Section '=== 15. レポート項目の単位・見出し・N/A の理由 ==='
# Ratios in the JSON are 0..2 for the whole heap and for each class; *Percent is the same value in percent.
Test-Case '3時点 JSON: 全体と suspect の残存率が同じ尺度 (比率 0〜2) で、percent はその 100 倍' {
    $sus = @($j3.topSuspects | Where-Object { $null -ne $_.UnreclaimedRatio })[0]
    $null -ne $j3 -and $j3.unreclaimedRatio -ge 0 -and $j3.unreclaimedRatio -le 2 -and
    $j3.unreclaimedPercent -eq [Math]::Round($j3.unreclaimedRatio * 100.0, 1) -and
    $null -ne $sus -and $sus.UnreclaimedRatio -ge 0 -and $sus.UnreclaimedRatio -le 2 -and
    $sus.UnreclaimedPercent -eq [Math]::Round($sus.UnreclaimedRatio * 100.0, 1)
}
Test-Case '2時点 JSON: 全体・suspect とも残存率の比率と percent は null' {
    $null -ne $j2 -and $null -eq $j2.unreclaimedRatio -and $null -eq $j2.unreclaimedPercent -and
    @($j2.topSuspects | Where-Object { $null -ne $_.UnreclaimedRatio -or $null -ne $_.UnreclaimedPercent }).Count -eq 0
}
Test-Case 'JSON topSuspects: スコア内訳の合計 (0〜100 にクランプ) が LeakScore と一致' {
    $all = @($j3.topSuspects) + @($j2.topSuspects)
    $bad = @($all | Where-Object {
        $b = $_.ScoreBreakdown
        $sum = $b.GrowthPoints + $b.RetentionPatternPoints + $b.MonotonicityPoints + $b.NoGrowthAppRetainedPoints + $b.RetainedSharePoints +
            $b.ContainerGrowthPoints + $b.HeapSharePoints + $b.StaticHolderPoints + $b.ThreadLocalPoints + $b.CollectionOwnerPoints + $b.AppPoints
        $b.Total -ne $sum -or $_.LeakScore -ne [Math]::Max(0, [Math]::Min(100, $sum))
    })
    $all.Count -gt 0 -and $bad.Count -eq 0
}
# The console prints the same reason as the KPI on sheet 01.
Test-Case 'コンソールの残存率: 2時点は「N/A (During なし)」、単一スナップショットは「N/A (単一スナップショット)」' {
    $res2.Output -match '試験後 残存率\s*:\s*N/A \(During なし\)' -and $resDup.Output -match '試験後 残存率\s*:\s*N/A \(単一スナップショット\)' -and
    $res2.Output -notmatch 'During なし、または'
}
if (Test-Path -LiteralPath $x2) {
    $hdr2 = Get-XlsxSheetXml -XlsxPath $x2 -SheetNo 2
    Test-Case 'シート 02 見出し: 「クラス別 During 最大 (MB)」と「診断と GC Root 最短経路」' {
        (Get-XlsxCellText $hdr2 'H4') -eq 'クラス別 During 最大 (MB)' -and (Get-XlsxCellText $hdr2 'R4') -eq '診断と GC Root 最短経路'
    }
    # WarOrderDto is HIGH on net growth alone: its action cell must not repeat the diagnosis numbers.
    $s1Actions = Get-XlsxSheetXml -XlsxPath $x2 -SheetNo 1
    $actionCells = @()
    for ($rowNo = 9; $rowNo -lt 30; $rowNo++) {
        $cat = Get-XlsxCellText $s1Actions ("C{0}" -f $rowNo)
        if ($null -eq $cat) { continue }
        if (-not ($cat -like '*クラスの増加・滞留*' -or $cat -like '*オブジェクト滞留*')) { continue }
        $actionCells += Get-XlsxCellText $s1Actions ("I{0}" -f $rowNo)
    }
    Test-Case 'シート 01 推奨対策: 容疑クラスの行に診断文 (純増・残存率) を入れず、対策未特定と案内する' {
        $actionCells.Count -gt 0 -and
        @($actionCells | Where-Object { $_ -ne '対策は特定できていません。シート 02 の保持元と GC Root 経路を確認してください。' }).Count -eq 0
    }
}
if (Test-Path -LiteralPath $x3) {
    $sub3 = Get-XlsxSheetXml -XlsxPath $x3 -SheetNo 3
    $guide3 = Get-XlsxSheetXml -XlsxPath $x3 -SheetNo 9
    Test-Case 'シート 03 サブタイトルとシート 09: 差分と残存率の分母がクラス別 During 最大であることを説明する' {
        (Get-XlsxCellText $sub3 'A2') -like '*クラスごとの During 最大との差分*' -and
        $guide3 -like '*総ヒープの最大値から試験前の総ヒープを引いた値*' -and $guide3 -like '*そのクラスの During 最大から同じクラスの Before を引いた値*'
    }
}

Write-Host ''
Write-Host '=========================================' -ForegroundColor Cyan
Write-Host (" 2ファイル比較テスト結果: PASS={0}, FAIL={1}" -f $script:Passed, $script:Failed) -ForegroundColor $(if ($script:Failed -eq 0) { 'Green' } else { 'Red' })
Write-Host '=========================================' -ForegroundColor Cyan

if ($script:Failed -gt 0) { exit 1 }
exit 0
