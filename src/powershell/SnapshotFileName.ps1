#Requires -Version 5.1
# Shared by directory, explicit, manifest and ZIP discovery.
# Which rule decides the phase of each input:
#  - -BeforeFiles / -DuringFiles / -AfterFiles and a manifest "phase": the label given.
#  - -InputDir files and unlabeled manifest rows: the file name (Resolve-SnapshotPhase).
#  - ZIP entries: the strict names of Resolve-ZipHeapDumpFileName first (heap_before_*,
#    heap_histogram_before_*, ECS yyyyMMdd_HHmmss_before_*); other names by the file name,
#    and only when that is Unknown by the folder path (Resolve-SnapshotDirectoryPhase).
#  - Get-SnapshotInputs then handles pairs, dated Before/After triples and orders three or
#    more Unknown inputs by time as Before / During ... / After.
$script:SnapshotTimestampPattern = '(?<![0-9])20[0-9]{2}[-_]?[0-9]{2}[-_]?[0-9]{2}(?:[Tt_\-]?[0-9]{2}[-_:]?[0-9]{2}(?:[-_:]?[0-9]{2})?| [0-9]{2}[-_:][0-9]{2}(?:[-_:][0-9]{2})?)(?![0-9])'

function Resolve-SnapshotPhase {
    param(
        [Parameter(Mandatory = $true)][string]$FileName,
        [string[]]$BeforePatterns,
        [string[]]$DuringPatterns,
        [string[]]$AfterPatterns
    )
    $defaultBefore = '(?i)(^|[_\-./\\])(before|pre|baseline|init|start|t0|00|01_before|mae)([_\-./\\.]|$)'
    if (-not $BeforePatterns) { $BeforePatterns = @($defaultBefore) }
    $defaultDuring = '(?i)(^|[_\-./\\])(during|mid|load|peak|run|stress|perf|chu|t[1-9])([_\-./\\.]|$)'
    if (-not $DuringPatterns) { $DuringPatterns = @($defaultDuring) }
    $defaultAfter = '(?i)(^|[_\-./\\])(after|post|end|final|soak|cooldown|postgc|ato)([_\-./\\.]|$)'
    if (-not $AfterPatterns) { $AfterPatterns = @($defaultAfter) }

    # The sample JSON explicitly supplies the defaults. Only custom rules
    # should disable the collector-specific phase precedence.
    $usesDefaultPatterns = ($BeforePatterns.Length -eq 1 -and $BeforePatterns[0] -ceq $defaultBefore -and
        $DuringPatterns.Length -eq 1 -and $DuringPatterns[0] -ceq $defaultDuring -and
        $AfterPatterns.Length -eq 1 -and $AfterPatterns[0] -ceq $defaultAfter)

    # The ECS collectors encode the role before the host/task and optional label.
    # A label such as "before" or "00" must not replace that role.
    if ($usesDefaultPatterns -and $FileName -match '(?i)^\d{8}_\d{6}_(before|during|after)_') {
        return [Globalization.CultureInfo]::InvariantCulture.TextInfo.ToTitleCase($Matches[1].ToLowerInvariant())
    }
    if ($usesDefaultPatterns) {
        # "00" is a Before alias, but not when it is part of a timestamp.
        $FileName = $FileName -replace $script:SnapshotTimestampPattern, '_'
        if ($FileName -match '(before|after)') {
            if ($Matches[1] -ieq 'before') { return 'Before' }
            return 'After'
        }
    }
    foreach ($p in $BeforePatterns) { if ($FileName -match $p) { return 'Before' } }
    foreach ($p in $AfterPatterns)  { if ($FileName -match $p) { return 'After' } }
    foreach ($p in $DuringPatterns) { if ($FileName -match $p) { return 'During' } }
    return 'Unknown'
}

function Resolve-SnapshotDirectoryPhase {
    # Phase words in a ZIP folder path (e.g. run01/before/). A "perf" folder is where a
    # performance-test capture is kept (perf/ groups the files of one capture), so it is not
    # read as the During word that "perf" is in a file name. Other folder words still apply.
    param([string]$DirectoryPath)
    if ([string]::IsNullOrEmpty($DirectoryPath)) { return 'Unknown' }
    $withoutPerf = [regex]::Replace($DirectoryPath, '(?i)(?<=^|[_\-./\\])perf(?=$|[_\-./\\])', '')
    if ([string]::IsNullOrEmpty($withoutPerf.Trim('/', '\', '_', '-', '.'))) { return 'Unknown' }
    return Resolve-SnapshotPhase -FileName $withoutPerf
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
    param([string]$FileName)
    # Parse one complete candidate at a time. Invalid seconds in 10-30-99
    # must not be silently retried as a minute-only timestamp (10-30).
    $styles = [Globalization.DateTimeStyles]::AssumeUniversal -bor [Globalization.DateTimeStyles]::AdjustToUniversal
    foreach ($match in [regex]::Matches($FileName, $script:SnapshotTimestampPattern)) {
        $digits = $match.Value -replace '[^0-9]', ''
        $format = if ($digits.Length -eq 14) { 'yyyyMMddHHmmss' } else { 'yyyyMMddHHmm' }
        $parsed = [DateTime]::MinValue
        if ([DateTime]::TryParseExact($digits, $format, [Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed)) {
            return $parsed
        }
    }
    return $null
}
