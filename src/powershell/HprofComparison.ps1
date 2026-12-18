#Requires -Version 5.1
# Shared by Eclipse MAT and Java 8 jhat. Never substitute a During dump for a missing endpoint.
function Expand-ComparisonHprof {
    param(
        [Parameter(Mandatory = $true)][string]$SourcePath,
        [Parameter(Mandatory = $true)][string]$DestPath
    )
    $inStream = [System.IO.File]::OpenRead($SourcePath)
    try {
        $gzStream = New-Object System.IO.Compression.GZipStream($inStream, [System.IO.Compression.CompressionMode]::Decompress)
        try {
            $outStream = [System.IO.File]::Create($DestPath)
            try {
                $gzStream.CopyTo($outStream, 1048576)
            }
            finally { $outStream.Dispose() }
        }
        finally { $gzStream.Dispose() }
    }
    finally { $inStream.Dispose() }
}

function Select-ComparisonHprofs {
    param($Report)
    $all = $Report.Snapshots
    $hprofs = @($all | Where-Object {
        $_.SourceType -eq 'HPROF'
    })
    $before = $null
    $after = $null
    $note = ''
    if ($hprofs.Count -eq 1) {
        if ($hprofs[0].Phase -eq 'Before') { $before = $hprofs[0] }
        elseif ($hprofs[0].Phase -eq 'After' -or $all.Count -eq 1) { $after = $hprofs[0] }
        else { $note = '試験前後の HPROF がありません。' }
    }
    elseif ($hprofs.Count -gt 1) {
        $chosenBefore = $all[$Report.BeforeSnapshotIndex]
        $chosenAfter = $all[$Report.AfterSnapshotIndex]
        if ($chosenBefore -in $hprofs -and $chosenAfter -in $hprofs) {
            if ($chosenBefore.Phase -eq 'Before' -and $chosenAfter.Phase -eq 'After') {
                $before = $chosenBefore
                $after = $chosenAfter
            }
            else {
                $note = '通常分析の HPROF 比較対象が Before と After の組み合わせではありません。'
            }
        }
        else {
            $beforeOptions = @($hprofs | Where-Object { $_.Phase -eq 'Before' })
            $afterOptions = @($hprofs | Where-Object { $_.Phase -eq 'After' })
            # With histogram-selected endpoints, only use an unambiguous, independently
            # labeled HPROF pair. Do not infer a phase from an unrelated During dump.
            if ($beforeOptions.Count -eq 1 -and $afterOptions.Count -eq 1) {
                $before = $beforeOptions[0]
                $after = $afterOptions[0]
            }
            else {
                $note = '比較に使う HPROF の Before/After を一意に特定できません。'
            }
        }
        if ($null -ne $before -and $null -ne $after) {
            if (($before.CaptureGroup -and $after.CaptureGroup -and
                -not [string]::Equals($before.CaptureGroup, $after.CaptureGroup, [StringComparison]::Ordinal)) -or
                ($before.HasReliableTimestamp -and $after.HasReliableTimestamp -and $before.TimestampUtc -ge $after.TimestampUtc)) {
                $note = 'HPROF の採取順序または captureGroup が矛盾するため、差分比較を中止しました。'
                $before = $null
                $after = $null
            }
        }
    }
    foreach ($snap in @($before, $after)) {
        if ($null -ne $snap -and -not [IO.File]::Exists($snap.FilePath)) {
            throw "HPROF が見つかりません: $($snap.FilePath)"
        }
    }
    return [PSCustomObject]@{ Before = $before; After = $after; Warning = $note }
}
