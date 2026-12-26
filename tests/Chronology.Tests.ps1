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
        Check (-not (Test-Path -LiteralPath $out) -and -not (Test-Path -LiteralPath ([IO.Path]::ChangeExtension($out, '.summary.json')))) "$name rejected without report"
        return
    }
    if ($shouldFail) { throw "$name unexpectedly produced a report" }
    Check (Test-Path -LiteralPath $out) "$name produced XLSX"
    return (Get-Content -LiteralPath ([IO.Path]::ChangeExtension($out, '.summary.json')) -Raw | ConvertFrom-Json)
}
# Paths of Eclipse MAT and Java 8 that are saved on this PC must not take part in the tests.
$previousToolPaths = $env:HEAP_TOOL_PATHS_FILE
$env:HEAP_TOOL_PATHS_FILE = Join-Path $root 'no-tool-paths.json'
try {
    Import-Module (Join-Path $repo 'src/powershell/InputDiscovery.psm1') -Force
    $rules = (Get-Content -Raw -Encoding UTF8 (Join-Path $repo 'config/analysis-config.sample.json') | ConvertFrom-Json).phaseDetection
    $ecsName = '20261215_110000_after_taskB_before_12345678_histogram.txt'
    $phase = Resolve-SnapshotPhase $ecsName $rules.beforePatterns $rules.duringPatterns $rules.afterPatterns
    Check ($phase -eq 'After') 'sample config preserves ECS phase ahead of conflicting label'
    Check ((Resolve-SnapshotPhase $ecsName @('taskB')) -eq 'Before') 'custom phase rules still take priority'

    Check ((Resolve-SnapshotPhase 'during_2026-12-15_00-00-12.txt') -eq 'During') 'midnight is not a Before alias'
    Check ((Resolve-SnapshotPhase 'heap_2026-12-15_10-00-30.txt') -eq 'Unknown') 'zero minutes are not a Before alias'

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

    # Reverse the selection, manifest rows, lexical order and file modification times.
    foreach ($phase in 'Before', 'After') {
        $dir = [IO.Directory]::CreateDirectory((Join-Path $root $phase)).FullName
        $oldName = "z_heap$($phase.ToUpperInvariant())_20261231T235959.txt"
        $newName = "a_heap_${phase}_2027-01-01_00-00-00.txt"
        $old = Join-Path $dir $oldName
        $new = Join-Path $dir $newName
        Copy-Item -LiteralPath (Join-Path $root 'before.txt') -Destination $old
        [IO.File]::WriteAllLines($new, @('num #instances #bytes class name', '1: 1 1048592 example.Payload', 'Total 1 1048592'))
        [IO.File]::SetLastWriteTimeUtc($old, $after)
        [IO.File]::SetLastWriteTimeUtc($new, $before)
        $params = @{ ("${phase}Files") = @($new,$old) }
        foreach ($argsForPair in @(@{InputDir=$dir}, $params, @{BeforeFiles=$new;AfterFiles=$old})) {
            $pair = @(Get-SnapshotInputs @argsForPair)
            Check ($pair.Count -eq 2 -and $pair[0].FileName -eq $oldName -and $pair[0].Phase -eq 'Before' -and
                $pair[0].PhaseRank -eq 1 -and $pair[1].FileName -eq $newName -and $pair[1].Phase -eq 'After' -and
                $pair[1].PhaseRank -eq 3 -and $pair[0].PairPhase -eq $phase) "$phase filename order via $($argsForPair.Keys -join '/')"
        }
        $r = Invoke-Case "$phase-dated" @(@{path=$new},@{path=$old})
        Check ($r.comparisonMode -eq 'BEFORE_AFTER' -and -not $r.hasDuringPhase -and $r.netHeapGrowthMB -eq 1 -and
            $r.beforeSnapshot.fileName -eq $oldName -and $r.afterSnapshot.fileName -eq $newName -and
            ($r.analysisNotes -join ' ') -like "*元ラベルは両方 $phase*ファイル名の日時*") "$phase year boundary and delta"
        $r = Invoke-Case "$phase-conflict" @((New-Entry $new $phase $before),(New-Entry $old $phase $after))
        Check ($r.netHeapGrowthMB -eq 1 -and ($r.analysisNotes -join ' ') -like '*マニフェスト*順序が一致しない*') "$phase conflicting metadata is disclosed"
        $r = Invoke-Case "$phase-agree" @((New-Entry $new $phase $after),(New-Entry $old $phase $before))
        Check ($r.beforeSnapshot.timestampSource -eq 'FileName' -and $r.afterSnapshot.timestampSource -eq 'FileName' -and
            ([datetime]$r.beforeSnapshot.timestampUtc).ToUniversalTime().Year -eq 2026 -and
            ([datetime]$r.afterSnapshot.timestampUtc).ToUniversalTime().Year -eq 2027 -and
            ([datetime]$r.beforeSnapshot.acquisitionTimestampUtc).ToUniversalTime() -eq $before -and
            ($r.analysisNotes -join ' ') -notmatch '採取時刻を照合できない|採取時刻を確認できません|順序が一致しない') "$phase pair uses filename times even when metadata agrees on order"
        $last = Join-Path $dir ("last_{0}_20270101_0010.txt" -f $phase)
        [IO.File]::WriteAllLines($last, @('num #instances #bytes class name', '1: 1 524304 example.Payload', 'Total 1 524304'))
        foreach ($three in @(@{InputDir=$dir}, @{BeforeFiles=@($last,$new,$old)})) {
            $ordered = @(Get-SnapshotInputs @three)
            Check (($ordered.FilePath -join '|') -eq (@($old,$new,$last) -join '|') -and
                ($ordered.Phase -join '/') -eq 'Before/During/After' -and ($ordered.PhaseRank -join '/') -eq '1/2/3') "$phase triple follows filename time"
        }
        $r = Invoke-Case "$phase-triple" @((New-Entry $last $phase $before),(New-Entry $old $phase $after),@{path=$new})
        Check ($r.comparisonMode -eq 'TIME_SERIES' -and $r.hasTrendMetrics -and $r.duringSnapshot.fileName -eq $newName -and
            $r.duringSnapshot.timestampSource -eq 'FileName' -and $r.beforeSnapshot.acquisitionTimestampUtc -and
            $r.duringTotalMB -eq 1 -and $r.deltaBeforeToDuringBytes -eq 1048576 -and $r.deltaDuringToAfterBytes -eq -524288 -and
            $r.netHeapGrowthMB -eq 0.5 -and $r.unreclaimedRatio -eq 0.5 -and
            ($r.analysisNotes -join ' ') -like '*マニフェスト*順序が一致しない*') "$phase triple preserves acquisition times and both signed changes"
        Invoke-Case "$phase-triple-missing-date" @(@{path=$new},@{path=$old},@{path='after.txt'}) $true '*日時が不正*'
        if ($phase -eq 'After') {
            [IO.File]::WriteAllText($new, '')
            $failed = $false
            try { Get-SnapshotInputs -InputDir $dir | Out-Null }
            catch { $failed = $_.Exception.Message -like "*3時点*$newName*" }
            Check $failed 'an unreadable middle histogram cannot silently turn a dated triple into a pair'
            [IO.File]::WriteAllText((Join-Path $dir 'readme.txt'), 'unrelated')
            $failed = $false
            try { Get-SnapshotInputs -InputDir $dir | Out-Null }
            catch { $failed = $_.Exception.Message -like "*3時点*$newName*" }
            Check $failed 'unrelated files cannot mask a damaged middle histogram'
            Copy-Item -LiteralPath $last -Destination $new -Force
        }
        $tie = Join-Path $dir "tie_${phase}_20270101_0000.txt"
        $invalid = Join-Path $dir "invalid_${phase}_2026-12-31_23-59-99.txt"
        Copy-Item -LiteralPath $old -Destination $tie
        Copy-Item -LiteralPath $old -Destination $invalid
        Invoke-Case "$phase-triple-tie" @(@{path=$new},@{path=$old},@{path=$tie}) $true '*同時刻*'
        Invoke-Case "$phase-triple-invalid" @(@{path=$new},@{path=$old},@{path=$invalid}) $true '*日時が不正*'
        Invoke-Case "$phase-triple-group" @(@{path=$new;captureGroup='B'},@{path=$old;captureGroup='A'},@{path=$last}) $true '*captureGroup*'
        Invoke-Case "$phase-tie" @(@{path=$new},@{path=$tie}) $true '*同時刻*'
        Invoke-Case "$phase-invalid" @(@{path=$new},@{path=$invalid}) $true '*日時が不正*'
    }
    $r = Invoke-Case 'before-pair-reverse-manifest' @((New-Entry 'after.txt' Before $after),(New-Entry 'before.txt' Before $before))
    Check ($r.beforeSnapshot.fileName -eq 'before.txt' -and ($r.analysisNotes -join ' ') -like '*元ラベルは両方 Before*マニフェスト*') 'undated Before pair falls back to manifest timestamps'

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
    $r = Invoke-Case 'after-pair-hprof-dated' @(@{path=$olderAsNewName;phase='After'},@{path=$newerAsOldName;phase='After'})
    Check ($r.beforeSnapshot.fileName -eq $newerAsOldName -and $r.afterSnapshot.fileName -eq $olderAsNewName -and
        $r.retentionEvidenceSnapshot.fileName -eq $olderAsNewName -and $r.retentionEvidenceSnapshot.phase -eq 'After' -and
        ($r.analysisNotes -join ' ') -like '*HPROF ヘッダー*順序が一致しない*') 'After HPROFs use filename order and disclose reversed headers'
    [IO.File]::WriteAllBytes((Join-Path $root 'old_after.hprof'), $raw)
    $r = Invoke-Case 'after-pair-hprof-use-header' @(@{path='after.hprof'},@{path='old_after.hprof'})
    Check ($r.beforeSnapshot.fileName -eq 'old_after.hprof' -and $r.retentionEvidenceSnapshot.fileName -eq 'after.hprof' -and
        ($r.analysisNotes -join ' ') -like '*HPROF ヘッダーで順序を確認*') 'undated After HPROFs still use the header, independent of manifest order'
    $earlyDump = 'heap_before_20261214_105900.hprof'
    $lateDump = 'heap_before_20261214_110000.hprof'
    Copy-Item -LiteralPath (Join-Path $fixture '01_before.hprof') -Destination (Join-Path $root $earlyDump)
    Copy-Item -LiteralPath (Join-Path $fixture '03_after.hprof') -Destination (Join-Path $root $lateDump)
    $r = Invoke-Case 'before-pair-hprof' @(@{path=$lateDump},@{path=$earlyDump})
    Check ($r.beforeSnapshot.fileName -eq $earlyDump -and $r.afterSnapshot.fileName -eq $lateDump -and
        $r.netHeapGrowthMB -gt 0 -and $r.retentionEvidenceSnapshot.fileName -eq $lateDump -and
        $r.retentionEvidenceSnapshot.phase -eq 'After') 'Before HPROFs compare old to new and use the newer graph for retention'
    $middleDump = 'heap_before_20261215_120000.hprof'
    Copy-Item -LiteralPath (Join-Path $fixture '02_during.hprof') -Destination (Join-Path $root $middleDump)
    $r = Invoke-Case 'hprof-dated-triple' @(@{path=$olderAsNewName},@{path=$newerAsOldName},@{path=$middleDump})
    Check ($r.comparisonMode -eq 'TIME_SERIES' -and $r.beforeSnapshot.fileName -eq $newerAsOldName -and
        $r.duringSnapshot.fileName -eq $middleDump -and $r.duringSnapshot.timestampSource -eq 'FileName' -and
        $r.duringSnapshot.acquisitionTimestampUtc -and $r.retentionEvidenceSnapshot.fileName -eq $olderAsNewName -and
        ($r.analysisNotes -join ' ') -like '*HPROF ヘッダー*順序が一致しない*') 'three HPROFs retain original header evidence and take the final graph in filename order'
    $r = Invoke-Case 'different-group-hprof' @((New-Entry 'before.txt' Before $before 'same-jvm'),(New-Entry 'same.txt' After $after 'same-jvm'),(New-Entry 'after.hprof' After $after 'another-jvm'))
    Check ($null -eq $r.retentionEvidenceSnapshot) 'same time alone does not associate an unrelated JVM'

    # Space-separated date + time in filenames (e.g. "2026-12-14 09-30-00") for 3-point comparison,
    # while "20261214 2026" without time separators must NOT false-match a timestamp.
    . (Join-Path $repo 'src\powershell\SnapshotFileName.ps1')
    $parsedSpace = Resolve-TimestampFromName -FileName 'heap_after_2026-12-14 09-30-45.hprof'
    Check ($null -ne $parsedSpace -and $parsedSpace.ToString('yyyyMMddHHmmss') -eq '20261214093045') 'space-separated date and time parses cleanly'
    Check ($null -eq (Resolve-TimestampFromName -FileName 'heap_after_20261214 2026.txt')) 'space followed by bare year does not false-match a timestamp'
    $sp1 = 'heap_after_2026-12-14 09-00-00.txt'
    $sp2 = 'heap_before_2026-12-14 09-30-00.txt'
    $sp3 = 'heap_after_2026-12-14 10-00-00.txt'
    Copy-Item -LiteralPath (Join-Path $root 'before.txt') -Destination (Join-Path $root $sp1) -Force
    Copy-Item -LiteralPath (Join-Path $root 'during.txt') -Destination (Join-Path $root $sp2) -Force
    Copy-Item -LiteralPath (Join-Path $root 'after.txt') -Destination (Join-Path $root $sp3) -Force
    $r = Invoke-Case 'space-dated-triple' @(@{path=$sp3},@{path=$sp1},@{path=$sp2})
    Check ($r.comparisonMode -eq 'TIME_SERIES' -and $r.beforeSnapshot.fileName -eq $sp1 -and
        $r.duringSnapshot.fileName -eq $sp2 -and $r.afterSnapshot.fileName -eq $sp3) 'space-separated filenames sort into Before / During / After'

    # Two reversed acquisition timestamps in a 3-point dated triple disclose both conflicts.
    $r = Invoke-Case 'triple-double-conflict' @(
        @{path=$sp1; timestampUtc='2026-12-14T12:00:00Z'},
        @{path=$sp2; timestampUtc='2026-12-14T11:00:00Z'},
        @{path=$sp3; timestampUtc='2026-12-14T10:00:00Z'}
    )
    $noteAll = $r.analysisNotes -join ' '
    Check ($noteAll -like '*2026-12-14T12:00:00*2026-12-14T11:00:00*' -and
        $noteAll -like '*2026-12-14T11:00:00*2026-12-14T10:00:00*') '3-point triple discloses both timestamp conflicts instead of overwriting the first'
}
finally {
    $env:HEAP_TOOL_PATHS_FILE = $previousToolPaths
    Remove-Item -LiteralPath $root -Recurse -Force
}
