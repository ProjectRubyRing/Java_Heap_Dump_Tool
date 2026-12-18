#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$cli = Join-Path $repo 'Analyze-HeapDumps.ps1'
$core = Join-Path $repo 'src/core'
if (-not ('JavaHeapDumpTool.HprofAnalyzer' -as [type])) {
    if ($PSVersionTable.PSEdition -eq 'Core') {
        Add-Type -Path @(Get-ChildItem -LiteralPath $core -Filter '*.cs' | Select-Object -ExpandProperty FullName) -CompilerOptions '/langversion:5'
    } else {
        Import-Module (Join-Path $repo 'src/powershell/EngineLoader.psm1') -Force
        Initialize-HeapDumpEngine -CoreSourceDir $core
    }
}
$root = Join-Path ([IO.Path]::GetTempPath()) ('heap-time-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($root)
function Check($ok, [string]$title) {
    if (-not $ok) { throw "FAIL $title" }
    Write-Host "PASS $title"
}
function New-Entry([string]$name, [string]$phase, [DateTime]$stamp, [string]$group = '') {
    [ordered]@{ path = $name; phase = $phase; timestampUtc = $stamp.ToString('o'); captureGroup = $group }
}
function Invoke-Case([string]$name, [object[]]$entries, [bool]$shouldFail = $false, [string]$errorPattern = '*採取時刻が逆順*') {
    $manifest = Join-Path $root ($name + '.json')
    $out = Join-Path $root ($name + '.xlsx')
    @{ snapshots = $entries } | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $manifest -Encoding UTF8
    try {
        & $cli -ManifestPath $manifest -NoDialog -OutputPath $out -ExcelEngine OpenXml -ExportJsonSummary -NoCharts | Out-Host
    } catch {
        if (-not $shouldFail -or $_.Exception.Message -notlike $errorPattern) { throw }
        Check (-not (Test-Path -LiteralPath $out)) "$name rejected without report"
        return
    }
    if ($shouldFail) { throw "$name unexpectedly produced a report" }
    Check (Test-Path -LiteralPath $out) "$name produced XLSX"
    return (Get-Content -LiteralPath ([IO.Path]::ChangeExtension($out, '.summary.json')) -Raw | ConvertFrom-Json)
}
try {
    Import-Module (Join-Path $repo 'src/powershell/InputDiscovery.psm1') -Force
    $rules = (Get-Content -Raw -Encoding UTF8 (Join-Path $repo 'config/analysis-config.sample.json') | ConvertFrom-Json).phaseDetection
    $ecsName = '20261215_110000_after_taskB_before_12345678_histogram.txt'
    $phase = Resolve-SnapshotPhase $ecsName $rules.beforePatterns $rules.duringPatterns $rules.afterPatterns
    Check ($phase -eq 'After') 'sample config preserves ECS phase ahead of conflicting label'
    Check ((Resolve-SnapshotPhase $ecsName @('taskB')) -eq 'Before') 'custom phase rules still take priority'

    foreach ($pair in @(@('before.txt',16),@('during.txt',1600),@('after.txt',160),@('same.txt',16))) {
        [IO.File]::WriteAllLines((Join-Path $root $pair[0]), @('123:', 'num  #instances  #bytes  class name (module)', "1: 1 $($pair[1]) example.Payload", "Total 1 $($pair[1])"))
    }
    $before = [DateTime]::new(2026,12,14,9,0,0,[DateTimeKind]::Utc)
    $after = $before.AddHours(1)
    Invoke-Case 'reversed-time' @((New-Entry 'before.txt' Before $after),(New-Entry 'after.txt' After $before)) $true
    Invoke-Case 'equal-time' @((New-Entry 'before.txt' Before $before),(New-Entry 'after.txt' After $before)) $true
    $r = Invoke-Case 'reversed-list-valid-times' @((New-Entry 'after.txt' After $after),(New-Entry 'before.txt' Before $before))
    Check ($r.comparisonMode -eq 'BEFORE_AFTER' -and $r.beforeSnapshot.fileName -eq 'before.txt') 'valid times survive reversed manifest order'
    $r = Invoke-Case 'out-of-range-peak' @((New-Entry 'during.txt' During ($before.AddHours(-1))),(New-Entry 'before.txt' Before $before),(New-Entry 'after.txt' After $after))
    Check (-not $r.hasDuringPhase -and $null -eq $r.unreclaimedRatio -and ($r.analysisNotes -join ' ') -like '*ピーク集計から除外*') 'During outside the acquisition bounds is not a peak'
    $r = Invoke-Case 'valid-peak-last-in-list' @((New-Entry 'after.txt' After $after),(New-Entry 'before.txt' Before $before),(New-Entry 'during.txt' During ($before.AddMinutes(30))))
    Check ($r.hasDuringPhase -and $null -ne $r.unreclaimedRatio) 'a real During point is retained despite manifest order'
    $r = Invoke-Case 'no-sidecars' @(@{path='after.txt';phase='After'},@{path='before.txt';phase='Before'})
    Check ($r.comparisonMode -eq 'BEFORE_AFTER' -and $r.beforeSnapshot.fileName -eq 'before.txt') 'metadata-less same-type comparison still works'

    $r = Invoke-Case 'after-pair-reverse-manifest' @((New-Entry 'after.txt' After $after),(New-Entry 'before.txt' After $before))
    Check ($r.beforeSnapshot.fileName -eq 'before.txt' -and $r.afterSnapshot.fileName -eq 'after.txt' -and ($r.analysisNotes -join ' ') -like '*元ラベルは両方 After*') 'After pair uses manifest time, not row order'
    Invoke-Case 'after-pair-tie' @((New-Entry 'before.txt' After $before),(New-Entry 'after.txt' After $before)) $true '*同時刻*'
    Invoke-Case 'after-pair-different-clock-sources' @((New-Entry 'before.txt' After $before),@{path='after.txt';phase='After'}) $true '*同じ基準*'

    $fixture = Join-Path $root 'synthetic'
    & (Join-Path $repo 'scripts/test/Generate-SampleData.ps1') -SyntheticOnly -OutputDir $fixture | Out-Host
    $dumpPath = Join-Path $root 'after.hprof'
    Copy-Item -LiteralPath (Join-Path $fixture '03_after.hprof') -Destination $dumpPath
    $raw = [IO.File]::ReadAllBytes($dumpPath)
    $pos = [Array]::IndexOf($raw, [byte]0) + 1 + 4
    $stale = $before.AddDays(-1)
    $ts = [BitConverter]::GetBytes(([DateTimeOffset]$stale).ToUnixTimeMilliseconds())
    if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($ts) }
    [Array]::Copy($ts, 0, $raw, $pos, 8)
    [IO.File]::WriteAllBytes($dumpPath, $raw)
    $r = Invoke-Case 'old-after-hprof' @((New-Entry 'before.txt' Before $before 'same-jvm'),(New-Entry 'after.hprof' After $stale 'same-jvm'),(New-Entry 'same.txt' After $after 'same-jvm'))
    Check ($null -eq $r.retentionEvidenceSnapshot -and $r.afterSnapshot.fileName -eq 'same.txt') 'explicitly grouped but stale HPROF cannot become the After evidence'
    $ts = [BitConverter]::GetBytes(([DateTimeOffset]$after).ToUnixTimeMilliseconds())
    if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($ts) }
    [Array]::Copy($ts, 0, $raw, $pos, 8)
    [IO.File]::WriteAllBytes($dumpPath, $raw)
    Invoke-Case 'contradictory-hprof-metadata' @((New-Entry 'before.txt' Before $before 'same-jvm'),(New-Entry 'after.hprof' After $before 'other-jvm')) $true '*HPROF*採取時刻に矛盾*'
    $r = Invoke-Case 'verified-after-hprof' @((New-Entry 'before.txt' Before $before 'same-jvm'),(New-Entry 'same.txt' After $after 'same-jvm'),(New-Entry 'after.hprof' After $after 'same-jvm'))
    Check ($r.retentionEvidenceSnapshot.fileName -eq 'after.hprof') 'same captureGroup and close acquisition time permit supplemental evidence'
    $olderAsNewName = 'heap_after_20261216_100000.hprof'
    $newerAsOldName = 'heap_after_20261215_100000.hprof'
    [IO.File]::WriteAllBytes((Join-Path $root $newerAsOldName), $raw)
    $oldHeader = [BitConverter]::GetBytes(([DateTimeOffset]$before).ToUnixTimeMilliseconds())
    if ([BitConverter]::IsLittleEndian) { [Array]::Reverse($oldHeader) }
    [Array]::Copy($oldHeader, 0, $raw, $pos, 8)
    [IO.File]::WriteAllBytes((Join-Path $root $olderAsNewName), $raw)
    $r = Invoke-Case 'after-pair-hprof-use-header' @(@{path=$newerAsOldName;phase='After'},@{path=$olderAsNewName;phase='After'})
    Check ($r.beforeSnapshot.fileName -eq $olderAsNewName -and $r.afterSnapshot.fileName -eq $newerAsOldName -and $r.retentionEvidenceSnapshot.fileName -eq $newerAsOldName -and ($r.analysisNotes -join ' ') -like '*HPROF ヘッダーで確認*') 'After HPROF pair uses header even when filenames and manifest order disagree'
    $r = Invoke-Case 'different-group-hprof' @((New-Entry 'before.txt' Before $before 'same-jvm'),(New-Entry 'same.txt' After $after 'same-jvm'),(New-Entry 'after.hprof' After $after 'another-jvm'))
    Check ($null -eq $r.retentionEvidenceSnapshot) 'same time alone does not associate an unrelated JVM'
}
finally { Remove-Item -LiteralPath $root -Recurse -Force }
