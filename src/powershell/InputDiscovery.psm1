#Requires -Version 5.1
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    HPROF (.hprof / .hprof.gz) および GC.class_histogram (.txt / .txt.gz) の
    自動探索・フェーズ推定 (Before/During/After)・時系列整列を行うモジュール。
#>

function Test-IsHistogramTextFile {
    param([Parameter(Mandatory = $true)][string]$FilePath)
    try {
        $fs = [System.IO.File]::OpenRead($FilePath)
        $stream = $fs
        if ($FilePath.EndsWith('.gz', [System.StringComparison]::OrdinalIgnoreCase)) {
            $stream = New-Object System.IO.Compression.GZipStream($fs, [System.IO.Compression.CompressionMode]::Decompress)
        }
        $sr = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8, $true)
        try {
            $linesChecked = 0
            while ($linesChecked -lt 80 -and (-not $sr.EndOfStream)) {
                $line = $sr.ReadLine()
                $linesChecked++
                if ($line -match '#instances\s+#bytes\s+class name' -or $line -match '^\s*1:\s+\d+\s+\d+\s+\S+') {
                    return $true
                }
            }
            return $false
        }
        finally {
            $sr.Dispose()
            if ($stream -ne $fs) { $stream.Dispose() }
            $fs.Dispose()
        }
    }
    catch {
        return $false
    }
}

function Resolve-SnapshotPhase {
    param(
        [Parameter(Mandatory = $true)][string]$FileName,
        [string[]]$BeforePatterns,
        [string[]]$DuringPatterns,
        [string[]]$AfterPatterns
    )
    if ($null -eq $BeforePatterns -or $BeforePatterns.Length -eq 0) {
        $BeforePatterns = @('(?i)(^|[_\-./\\])(before|pre|baseline|init|start|t0|00|01_before|mae)([_\-./\\.]|$)')
    }
    if ($null -eq $DuringPatterns -or $DuringPatterns.Length -eq 0) {
        $DuringPatterns = @('(?i)(^|[_\-./\\])(during|mid|load|peak|run|stress|perf|chu|t[1-9])([_\-./\\.]|$)')
    }
    if ($null -eq $AfterPatterns -or $AfterPatterns.Length -eq 0) {
        $AfterPatterns = @('(?i)(^|[_\-./\\])(after|post|end|final|soak|cooldown|postgc|ato)([_\-./\\.]|$)')
    }

    foreach ($p in $BeforePatterns) { if ($FileName -match $p) { return 'Before' } }
    foreach ($p in $AfterPatterns)  { if ($FileName -match $p) { return 'After' } }
    foreach ($p in $DuringPatterns) { if ($FileName -match $p) { return 'During' } }
    return 'Unknown'
}

function Get-PhaseSortRank {
    param([string]$Phase)
    switch ($Phase) {
        'Before'  { return 1 }
        'During'  { return 2 }
        'After'   { return 3 }
        default   { return 2 }
    }
}

function Resolve-TimestampFromName {
    param([string]$FilePath)
    $name = [System.IO.Path]::GetFileName($FilePath)
    # 20261214_103045 / 2026-12-14_10-30-45 / 20261214T103045
    if ($name -match '(20\d{2})[-_]?(\d{2})[-_]?(\d{2})[T_\-]?(\d{2})[-_:]?(\d{2})[-_:]?(\d{2})') {
        try {
            return (New-Object DateTime([int]$Matches[1], [int]$Matches[2], [int]$Matches[3], [int]$Matches[4], [int]$Matches[5], [int]$Matches[6], [System.DateTimeKind]::Utc))
        }
        catch {}
    }
    if ($name -match '(20\d{2})[-_]?(\d{2})[-_]?(\d{2})[T_\-]?(\d{2})[-_:]?(\d{2})') {
        try {
            return (New-Object DateTime([int]$Matches[1], [int]$Matches[2], [int]$Matches[3], [int]$Matches[4], [int]$Matches[5], 0, [System.DateTimeKind]::Utc))
        }
        catch {}
    }
    return ([System.IO.File]::GetLastWriteTimeUtc($FilePath))
}

function Resolve-InputFileType {
    param([Parameter(Mandatory = $true)][string]$FilePath)
    $lower = $FilePath.ToLowerInvariant()
    if ($lower.EndsWith('.hprof') -or $lower.EndsWith('.hprof.gz')) {
        return 'HPROF'
    }
    if ($lower.EndsWith('.txt') -or $lower.EndsWith('.txt.gz') -or $lower.EndsWith('.histo') -or $lower.EndsWith('.log')) {
        if (Test-IsHistogramTextFile -FilePath $FilePath) {
            return 'HISTOGRAM'
        }
    }
    return $null
}

function Get-SnapshotInputs {
    <#
    .SYNOPSIS
        ディレクトリ・明示指定ファイル群・マニフェストJSONから解析対象スナップショット一覧を構築する。
    #>
    [CmdletBinding()]
    param(
        [string]$InputDir = '',
        [string[]]$BeforeFiles = @(),
        [string[]]$DuringFiles = @(),
        [string[]]$AfterFiles = @(),
        [string]$ManifestPath = '',
        [switch]$Recurse,
        [psobject]$PhaseConfig = $null
    )

    $beforePats = if ($null -ne $PhaseConfig -and $null -ne $PhaseConfig.beforePatterns) { [string[]]$PhaseConfig.beforePatterns } else { @() }
    $duringPats = if ($null -ne $PhaseConfig -and $null -ne $PhaseConfig.duringPatterns) { [string[]]$PhaseConfig.duringPatterns } else { @() }
    $afterPats  = if ($null -ne $PhaseConfig -and $null -ne $PhaseConfig.afterPatterns)  { [string[]]$PhaseConfig.afterPatterns }  else { @() }

    $items = New-Object System.Collections.ArrayList
    $seenPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    $addEntry = {
        param([string]$Path, [string]$ExplicitPhase, [string]$ExplicitId, [Nullable[DateTime]]$ExplicitTs, [int]$ManualOrder)
        if (-not (Test-Path -LiteralPath $Path)) {
            throw "入力ファイルが存在しません: $Path"
        }
        $full = [System.IO.Path]::GetFullPath($Path)
        if (-not $seenPaths.Add($full)) { return }

        $srcType = Resolve-InputFileType -FilePath $full
        if ($null -eq $srcType) {
            Write-Warning "未対応形式またはヒストグラムヘッダ未検出のためスキップします: $full"
            return
        }

        $fname = [System.IO.Path]::GetFileName($full)
        $phase = if (-not [string]::IsNullOrEmpty($ExplicitPhase)) { $ExplicitPhase } else {
            Resolve-SnapshotPhase -FileName $fname -BeforePatterns $beforePats -DuringPatterns $duringPats -AfterPatterns $afterPats
        }
        $id = if (-not [string]::IsNullOrEmpty($ExplicitId)) { $ExplicitId } else {
            $base = [System.IO.Path]::GetFileNameWithoutExtension($fname)
            if ($base.EndsWith('.hprof', [System.StringComparison]::OrdinalIgnoreCase) -or $base.EndsWith('.txt', [System.StringComparison]::OrdinalIgnoreCase)) {
                $base = [System.IO.Path]::GetFileNameWithoutExtension($base)
            }
            $base
        }
        $ts = if ($null -ne $ExplicitTs) { $ExplicitTs.Value } else { Resolve-TimestampFromName -FilePath $full }

        [void]$items.Add([PSCustomObject]@{
            FilePath      = $full
            FileName      = $fname
            SourceType    = $srcType
            Phase         = $phase
            PhaseRank     = (Get-PhaseSortRank -Phase $phase)
            SnapshotId    = $id
            TimestampUtc  = $ts
            ManualOrder   = $ManualOrder
        })
    }

    # 1. Manifest JSON
    if (-not [string]::IsNullOrEmpty($ManifestPath)) {
        if (-not (Test-Path -LiteralPath $ManifestPath)) {
            throw "マニフェストファイルが見つかりません: $ManifestPath"
        }
        $manifestDir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($ManifestPath))
        $json = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
        $order = 1
        foreach ($entry in $json.snapshots) {
            $p = [string]$entry.path
            if (-not [System.IO.Path]::IsPathRooted($p)) {
                $p = Join-Path $manifestDir $p
            }
            $tsObj = $null
            if ($null -ne $entry.timestampUtc -and -not [string]::IsNullOrEmpty([string]$entry.timestampUtc)) {
                $tsObj = [DateTime]::Parse([string]$entry.timestampUtc, [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AdjustToUniversal)
            }
            $ph = if ($null -ne $entry.phase) { [string]$entry.phase } else { '' }
            $sid = if ($null -ne $entry.snapshotId) { [string]$entry.snapshotId } else { '' }
            & $addEntry $p $ph $sid $tsObj $order
            $order++
        }
    }

    # 2. Explicit phase file arrays
    $mOrd = 100
    foreach ($f in $BeforeFiles) {
        if (-not [string]::IsNullOrEmpty($f)) { & $addEntry $f 'Before' '' $null ($mOrd++) }
    }
    foreach ($f in $DuringFiles) {
        if (-not [string]::IsNullOrEmpty($f)) { & $addEntry $f 'During' '' $null ($mOrd++) }
    }
    foreach ($f in $AfterFiles) {
        if (-not [string]::IsNullOrEmpty($f)) { & $addEntry $f 'After' '' $null ($mOrd++) }
    }

    # 3. Directory auto-discovery
    if (-not [string]::IsNullOrEmpty($InputDir)) {
        if (-not (Test-Path -LiteralPath $InputDir)) {
            throw "入力ディレクトリが見つかりません: $InputDir"
        }
        $gciParams = @{ LiteralPath = $InputDir; File = $true }
        if ($Recurse) { $gciParams['Recurse'] = $true }
        $candidates = Get-ChildItem @gciParams | Sort-Object Name
        foreach ($fi in $candidates) {
            $low = $fi.Name.ToLowerInvariant()
            if ($low.EndsWith('.hprof') -or $low.EndsWith('.hprof.gz') -or
                $low.EndsWith('.txt') -or $low.EndsWith('.txt.gz') -or $low.EndsWith('.histo')) {
                & $addEntry $fi.FullName '' '' $null 1000
            }
        }
    }

    # Sort: Manifest explicit order -> PhaseRank (Before->During->After) -> TimestampUtc -> FileName
    $sorted = @($items | Sort-Object `
        @{ Expression = { if ($_.ManualOrder -lt 100) { $_.ManualOrder } else { 9999 } } }, `
        @{ Expression = { $_.PhaseRank } }, `
        @{ Expression = { $_.TimestampUtc } }, `
        @{ Expression = { $_.FileName } })

    # If all phases are Unknown and >= 2 snapshots exist, infer first=Before, middle=During, last=After
    if ($sorted.Count -ge 2) {
        $anyKnown = $false
        foreach ($it in $sorted) {
            if ($it.Phase -ne 'Unknown') { $anyKnown = $true; break }
        }
        if (-not $anyKnown) {
            $sorted[0].Phase = 'Before'
            $sorted[$sorted.Count - 1].Phase = 'After'
            for ($i = 1; $i -lt ($sorted.Count - 1); $i++) {
                $sorted[$i].Phase = 'During'
            }
        }
    }

    return $sorted
}

Export-ModuleMember -Function Get-SnapshotInputs, Resolve-SnapshotPhase, Test-IsHistogramTextFile
