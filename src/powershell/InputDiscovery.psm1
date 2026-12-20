#Requires -Version 5.1
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'SnapshotFileName.ps1')

function Get-InputSafeCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    if ($Value -is [System.Collections.ICollection]) { return $Value.Count }
    $p = $Value.PSObject.Properties['Count']
    if ($null -ne $p -and $null -ne $p.Value) { return [int]$p.Value }
    return @($Value).Count
}

<#
.SYNOPSIS
    HPROF (.hprof / .hprof.gz) および GC.class_histogram (.txt / .txt.gz) の
    自動探索・フェーズ推定 (Before/During/After)・時系列整列を行うモジュール。
#>

function Test-IsHistogramTextFile {
    param([Parameter(Mandatory = $true)][string]$FilePath)
    $fs = $null
    $stream = $null
    $sr = $null
    try {
        $fs = New-Object System.IO.FileStream($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        $stream = $fs
        if ($FilePath.EndsWith('.gz', [System.StringComparison]::OrdinalIgnoreCase)) {
            $stream = New-Object System.IO.Compression.GZipStream($fs, [System.IO.Compression.CompressionMode]::Decompress)
        }
        $sr = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8, $true)
        $linesChecked = 0
        while ($linesChecked -lt 80 -and (-not $sr.EndOfStream)) {
            $line = $sr.ReadLine()
            $linesChecked++
            if ($line -match '#instances\s+#bytes\s+class name' -or $line -match '^\s*1:\s+[0-9,]+\s+[0-9,]+\s+\S+') {
                return $true
            }
        }
        return $false
    }
    catch {
        return $false
    }
    finally {
        if ($null -ne $sr) { $sr.Dispose() }
        if ($null -ne $stream -and $stream -ne $fs) { $stream.Dispose() }
        if ($null -ne $fs) { $fs.Dispose() }
    }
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

function Get-OptionalJsonValue {
    # Set-StrictMode -Version Latest では存在しないプロパティ参照が例外になるため、マニフェストの任意項目はこの関数で読む
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    $prop = $Object.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $null }
    return $prop.Value
}

function Test-IsSnapshotCandidateName {
    # -InputDir 探索で解析候補とするファイル名 (拡張子) か (Resolve-InputFileType と一致させる)
    param([string]$FileName)
    $low = $FileName.ToLowerInvariant()
    return ($low.EndsWith('.hprof') -or $low.EndsWith('.hprof.gz') -or
        $low.EndsWith('.txt') -or $low.EndsWith('.txt.gz') -or
        $low.EndsWith('.histo') -or $low.EndsWith('.log'))
}

function ConvertTo-ManifestUtcTimestamp {
    # マニフェストの timestampUtc を UTC (Kind=Utc) の DateTime に変換する。未指定・空文字は $null
    #  - オフセット付き (Z / +09:00 など) はその時刻を UTC に換算する
    #  - オフセットなし (例: 2026-12-14T09:00:00) は項目名どおり UTC とみなし、実行マシンのタイムゾーンでずらさない
    param($Value)
    $tsRaw = $Value
    $tsObj = $null
    if ($tsRaw -is [DateTime]) {
        # PowerShell 7 の ConvertFrom-Json は ISO 8601 文字列を DateTime に変換済み (PS 5.1 は文字列のまま下の Parse を通る)
        if ($tsRaw.Kind -eq [System.DateTimeKind]::Unspecified) {
            # オフセットなしの値は Kind=Unspecified になる。ToUniversalTime() は現地時刻とみなしてずらすため使わない
            $tsObj = [DateTime]::SpecifyKind($tsRaw, [System.DateTimeKind]::Utc)
        }
        else {
            $tsObj = $tsRaw.ToUniversalTime()
        }
    }
    elseif ($null -ne $tsRaw -and -not [string]::IsNullOrEmpty([string]$tsRaw)) {
        # AssumeUniversal: オフセットなしの文字列を UTC とみなす (Kind=Utc になる)。AdjustToUniversal: オフセット付きは UTC に換算する
        try {
            $tsObj = [DateTime]::Parse([string]$tsRaw, [System.Globalization.CultureInfo]::InvariantCulture, ([System.Globalization.DateTimeStyles]::AdjustToUniversal -bor [System.Globalization.DateTimeStyles]::AssumeUniversal))
        }
        catch {
            throw "マニフェストの timestampUtc が不正です: '$tsRaw'。採取時刻を修正するか、時刻が不明なら項目を省略してください。"
        }
    }
    return $tsObj
}

function Get-SnapshotRequestedPaths {
    <#
    .SYNOPSIS
        マニフェストの各エントリと -BeforeFiles / -DuringFiles / -AfterFiles / -UnlabeledFiles で指定されたファイルを、
        正規化したフルパス (".." 等を解決) で指定順に返す。重複は除去しない。
    #>
    [CmdletBinding()]
    param(
        [string[]]$BeforeFiles = @(),
        [string[]]$DuringFiles = @(),
        [string[]]$AfterFiles = @(),
        [string]$ManifestPath = '',
        [string[]]$UnlabeledFiles = @()
    )
    $paths = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrEmpty($ManifestPath) -and (Test-Path -LiteralPath $ManifestPath)) {
        $manifestDir = [System.IO.Path]::GetDirectoryName($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ManifestPath))
        $json = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($entry in @(Get-OptionalJsonValue -Object $json -Name 'snapshots')) {
            $p = [string](Get-OptionalJsonValue -Object $entry -Name 'path')
            if ([string]::IsNullOrEmpty($p)) { continue }
            if (-not [System.IO.Path]::IsPathRooted($p)) { $p = Join-Path $manifestDir $p }
            $paths.Add($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($p))
        }
    }
    foreach ($f in @(@($BeforeFiles) + @($DuringFiles) + @($AfterFiles) + @($UnlabeledFiles))) {
        if (-not [string]::IsNullOrEmpty($f)) { $paths.Add($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($f)) }
    }
    return $paths.ToArray()
}

function Find-DuplicateSnapshotPath {
    <#
    .SYNOPSIS
        マニフェストと -BeforeFiles / -DuringFiles / -AfterFiles を合わせて、同じファイルが 2 回以上指定されていれば
        そのフルパスを返す (なければ $null)。-InputDir 由来のファイルは対象外。
        比較は Get-SnapshotInputs の重複除去と同じく、正規化したフルパスで大文字小文字を区別しない。
    #>
    [CmdletBinding()]
    param(
        [string[]]$BeforeFiles = @(),
        [string[]]$DuringFiles = @(),
        [string[]]$AfterFiles = @(),
        [string]$ManifestPath = '',
        [string[]]$UnlabeledFiles = @()
    )
    $dupSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($full in @(Get-SnapshotRequestedPaths -BeforeFiles $BeforeFiles -DuringFiles $DuringFiles -AfterFiles $AfterFiles -ManifestPath $ManifestPath -UnlabeledFiles $UnlabeledFiles)) {
        if (-not $dupSet.Add($full)) { return $full }
    }
    return $null
}

function Get-SnapshotCandidatePaths {
    <#
    .SYNOPSIS
        マニフェスト・明示指定ファイル群・-InputDir から、解析候補として要求されたファイルのフルパス一覧を返す (-InputDir 由来の重複だけ除去)。
        空ファイル・未対応形式などで有効な入力が減った場合に、要求件数と比較してエラーにするために使う。
    #>
    [CmdletBinding()]
    param(
        [string]$InputDir = '',
        [string[]]$BeforeFiles = @(),
        [string[]]$DuringFiles = @(),
        [string[]]$AfterFiles = @(),
        [string]$ManifestPath = '',
        [switch]$Recurse,
        [string[]]$UnlabeledFiles = @()
    )
    $paths = New-Object System.Collections.Generic.List[string]
    # マニフェスト・明示指定の重複は Find-DuplicateSnapshotPath で事前にエラーにするため、ここでは除去しない。
    # 除去するのは -InputDir 由来の重複 (例: -BeforeFiles x と x だけを含む -InputDir) だけで、1 件として数える
    # (Get-SnapshotInputs の重複除去と同じく大文字小文字を区別しない)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($full in @(Get-SnapshotRequestedPaths -BeforeFiles $BeforeFiles -DuringFiles $DuringFiles -AfterFiles $AfterFiles -ManifestPath $ManifestPath -UnlabeledFiles $UnlabeledFiles)) {
        [void]$seen.Add($full)
        $paths.Add($full)
    }
    if (-not [string]::IsNullOrEmpty($InputDir) -and (Test-Path -LiteralPath $InputDir)) {
        $gciParams = @{ LiteralPath = $InputDir; File = $true }
        if ($Recurse) { $gciParams['Recurse'] = $true }
        foreach ($fi in @(Get-ChildItem @gciParams)) {
            if ((Test-IsSnapshotCandidateName -FileName $fi.Name) -and $seen.Add($fi.FullName)) { $paths.Add($fi.FullName) }
        }
    }
    # 呼び出し側は @(...) で受ける (0 件・1 件でも配列になる)
    return $paths.ToArray()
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
        [psobject]$PhaseConfig = $null,
        # Files to include without an explicit phase (phase inferred like -InputDir files)
        [string[]]$UnlabeledFiles = @(),
        # CLI validation uses the same manifest and directory enumeration as discovery.
        [switch]$ValidateRequestedFiles
    )

    $bpVal = Get-OptionalJsonValue -Object $PhaseConfig -Name 'beforePatterns'
    $dpVal = Get-OptionalJsonValue -Object $PhaseConfig -Name 'duringPatterns'
    $apVal = Get-OptionalJsonValue -Object $PhaseConfig -Name 'afterPatterns'
    $beforePats = if ($null -ne $bpVal) { [string[]]$bpVal } else { @() }
    $duringPats = if ($null -ne $dpVal) { [string[]]$dpVal } else { @() }
    $afterPats  = if ($null -ne $apVal) { [string[]]$apVal } else { @() }

    $items = New-Object System.Collections.ArrayList
    $seenPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $skippedExplicit = New-Object 'System.Collections.Generic.List[string]'

    $addEntry = {
        param([string]$Path, [string]$ExplicitPhase, [string]$ExplicitId, [Nullable[DateTime]]$ExplicitTs, [int]$ManualOrder, [string]$CaptureGroup, [bool]$IsFromManifest = $false, [switch]$FromDirectory)
        if (-not (Test-Path -LiteralPath $Path)) {
            throw "入力ファイルが存在しません: $Path"
        }
        $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        if (-not $seenPaths.Add($full)) {
            if ($ValidateRequestedFiles -and -not $FromDirectory) {
                throw "同一のファイルが複数回指定されています: $full。各時点に異なるファイルを指定してください。"
            }
            return
        }

        $srcType = Resolve-InputFileType -FilePath $full
        if ($null -eq $srcType) {
            if (-not $FromDirectory) { $skippedExplicit.Add($full) }
            Write-Warning "未対応形式またはヒストグラムヘッダ未検出のためスキップします: $full"
            return
        }

        $fname = [System.IO.Path]::GetFileName($full)
        $namePhase = Resolve-SnapshotPhase -FileName $fname -BeforePatterns $beforePats -DuringPatterns $duringPats -AfterPatterns $afterPats
        $phase = if ($ExplicitPhase) { $ExplicitPhase } else { $namePhase }
        $id = if (-not [string]::IsNullOrEmpty($ExplicitId)) { $ExplicitId } else {
            $base = [System.IO.Path]::GetFileNameWithoutExtension($fname)
            if ($base.EndsWith('.hprof', [System.StringComparison]::OrdinalIgnoreCase) -or $base.EndsWith('.txt', [System.StringComparison]::OrdinalIgnoreCase)) {
                $base = [System.IO.Path]::GetFileNameWithoutExtension($base)
            }
            $base
        }
        $nameTs = Resolve-TimestampFromName -FileName $fname
        $ts = if ($null -ne $ExplicitTs) { [DateTime]$ExplicitTs } elseif ($null -ne $nameTs) { $nameTs } else { [IO.File]::GetLastWriteTimeUtc($full) }

        [void]$items.Add([PSCustomObject]@{
            FilePath      = $full
            FileName      = $fname
            SourceType    = $srcType
            Phase         = $phase
            PhaseRank     = (Get-PhaseSortRank -Phase $phase)
            SnapshotId    = $id
            TimestampUtc  = $ts
            HasManifestTimestamp = ($null -ne $ExplicitTs)
            HasFileNameTimestamp = ($null -ne $nameTs)
            FileNameTimestampUtc = $nameTs
            FileNamePhase = $namePhase
            IsDatedTriple = $false
            PairPhase     = ''
            IsAfterPair   = $false  # Compatibility for callers of Get-SnapshotInputs
            CaptureGroup = $CaptureGroup
            ManualOrder   = $ManualOrder
            ManifestOrder = if ($IsFromManifest) { $ManualOrder } else { [int]::MaxValue }
        })
    }

    # 1. Manifest JSON
    if (-not [string]::IsNullOrEmpty($ManifestPath)) {
        if (-not (Test-Path -LiteralPath $ManifestPath)) {
            throw "マニフェストファイルが見つかりません: $ManifestPath"
        }
        $manifestDir = [System.IO.Path]::GetDirectoryName($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ManifestPath))
        $json = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
        $manifestSnapshots = Get-OptionalJsonValue -Object $json -Name 'snapshots'
        if ($null -eq $manifestSnapshots) {
            throw "マニフェストに snapshots 配列がありません: $ManifestPath"
        }
        $order = 1
        foreach ($entry in @($manifestSnapshots)) {
            $p = [string](Get-OptionalJsonValue -Object $entry -Name 'path')
            if ([string]::IsNullOrEmpty($p)) {
                throw "マニフェストの snapshots[$($order - 1)] に path がありません: $ManifestPath"
            }
            if (-not [System.IO.Path]::IsPathRooted($p)) {
                $p = Join-Path $manifestDir $p
            }
            $tsObj = ConvertTo-ManifestUtcTimestamp -Value (Get-OptionalJsonValue -Object $entry -Name 'timestampUtc')
            $phRaw = Get-OptionalJsonValue -Object $entry -Name 'phase'
            $sidRaw = Get-OptionalJsonValue -Object $entry -Name 'snapshotId'
            $ph = ''
            if ($null -ne $phRaw) {
                # phase の表記ゆれ (大文字小文字・前後空白) を正規化し、許可値以外は
                # 警告のうえ未指定として扱う。正規化しないと並び順・フェーズ補正の
                # 前提 ('Before'/'After' の完全一致) が崩れ、誤った比較になる。
                $phTrimmed = ([string]$phRaw).Trim()
                if ($phTrimmed -ieq 'Before') { $ph = 'Before' }
                elseif ($phTrimmed -ieq 'During') { $ph = 'During' }
                elseif ($phTrimmed -ieq 'After') { $ph = 'After' }
                elseif ($phTrimmed -ieq 'Unknown' -or $phTrimmed -eq '') { $ph = '' }
                else {
                    Write-Warning "マニフェストの phase 値 '$phRaw' は未対応のため無視します (対象: $p)。フェーズはファイル名等から推定されます。"
                    $ph = ''
                }
            }
            $sid = if ($null -ne $sidRaw) { [string]$sidRaw } else { '' }
            $captureGroup = [string](Get-OptionalJsonValue -Object $entry -Name 'captureGroup')
            & $addEntry $p $ph $sid $tsObj $order $captureGroup.Trim() $true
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
    foreach ($f in $UnlabeledFiles) {
        if (-not [string]::IsNullOrEmpty($f)) { & $addEntry $f '' '' $null ($mOrd++) }
    }

    # 3. Directory auto-discovery
    if (-not [string]::IsNullOrEmpty($InputDir)) {
        if (-not (Test-Path -LiteralPath $InputDir)) {
            throw "入力ディレクトリが見つかりません: $InputDir"
        }
        $gciParams = @{ LiteralPath = $InputDir; File = $true }
        if ($Recurse) { $gciParams['Recurse'] = $true }
        $candidates = Get-ChildItem @gciParams | Sort-Object FullName
        foreach ($fi in $candidates) {
            if (Test-IsSnapshotCandidateName -FileName $fi.Name) {
                & $addEntry $fi.FullName '' '' $null 1000 -FromDirectory
            }
        }
    }

    if ($ValidateRequestedFiles) {
        if ($seenPaths.Count -ge 2 -and $items.Count -lt 2) {
            throw ("指定された {0} 件のうち解析できる入力が {1} 件のため、比較できません。空ファイルや未対応の形式がないか、上の警告を確認してください。" -f $seenPaths.Count, $items.Count)
        }
        if ($skippedExplicit.Count -gt 0) {
            throw "明示指定した入力ファイルを解析できません: $($skippedExplicit[0])。比較対象を置き換えずに中止します。"
        }
    }

    # Sort: Manifest explicit order -> PhaseRank (Before->During->After) -> TimestampUtc -> FileName
    $sorted = @($items | Sort-Object `
        @{ Expression = { $_.ManifestOrder } }, `
        @{ Expression = { $_.PhaseRank } }, `
        @{ Expression = { $_.TimestampUtc } }, `
        @{ Expression = { $_.FileName } }, `
        @{ Expression = { $_.FilePath } })

    $sortedCount = Get-InputSafeCount $sorted
    # A damaged histogram in a dated set must not silently downgrade a directory run to two points.
    if ($sortedCount -eq 2 -and $seenPaths.Count -gt 2 -and @($sorted | Where-Object {
        $_.SourceType -eq 'HISTOGRAM' -and $_.HasFileNameTimestamp -and $_.FileNamePhase -in @('Before','After') -and
        $_.FileName -match $_.FileNamePhase
    }).Count -eq 2) {
        foreach ($path in $seenPaths) {
            if ($path -in $sorted.FilePath) { continue }
            $name = [IO.Path]::GetFileName($path)
            if ($name -match '(before|after)' -and $name -match $script:SnapshotTimestampPattern) {
                throw "3時点比較のヒストグラムを読み取れません: $name。2時点に切り替えずに中止します。"
            }
        }
    }
    # Three collector files may repeat either label, even across a date boundary.
    # Never promote a second format from the same capture to a separate time point.
    if ($sortedCount -eq 3 -and @($sorted | Where-Object {
        $_.SourceType -ne $sorted[0].SourceType -or $_.FileNamePhase -notin @('Before','After') -or
        $_.FileName -notmatch $_.FileNamePhase
    }).Count -eq 0 -and @($sorted | Where-Object { $_.FileName -match $script:SnapshotTimestampPattern }).Count -gt 0) {
        $groups = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
        $times = New-Object 'System.Collections.Generic.HashSet[DateTime]'
        foreach ($item in $sorted) {
            if (-not $item.HasFileNameTimestamp) {
                throw "3時点比較のファイル名の日時が不正または未指定です: $($item.FileName)。3 件とも採取日時を含めてください。"
            }
            if (-not $times.Add($item.FileNameTimestampUtc)) {
                throw "3時点比較のファイル名に同時刻の入力があります: $($item.FileName)。比較順を決められません。"
            }
            if ($item.CaptureGroup) { [void]$groups.Add($item.CaptureGroup) }
        }
        if ($groups.Count -gt 1) { throw '3時点の captureGroup が異なるため比較できません。' }

        $sorted = @($sorted | Sort-Object FileNameTimestampUtc)
        for ($i = 0; $i -lt 3; $i++) {
            $sorted[$i].Phase = @('Before', 'During', 'After')[$i]
            $sorted[$i].PhaseRank = Get-PhaseSortRank $sorted[$i].Phase
            $sorted[$i].IsDatedTriple = $true
        }
    }

    # Two snapshots keep their existing phase rules, including same-label pairs.
    if ($sortedCount -eq 2) {
        $p0 = [string]$sorted[0].Phase
        $p1 = [string]$sorted[1].Phase
        $isBA0 = ($p0 -eq 'Before' -or $p0 -eq 'After')
        $isBA1 = ($p1 -eq 'Before' -or $p1 -eq 'After')
        # Both paths can be passed in the same list or in separate Before/After fields.
        # Only a dated pair bearing the same filename label overrides distinct roles.
        $pairPhase = ''
        $bothDated = $sorted[0].HasFileNameTimestamp -and $sorted[1].HasFileNameTimestamp
        if ($sorted[0].SourceType -eq $sorted[1].SourceType) {
            $label = $sorted[0].FileNamePhase
            if ($bothDated -and $label -in @('Before', 'After') -and $label -eq $sorted[1].FileNamePhase -and
                $sorted[0].FileName -match $label -and $sorted[1].FileName -match $label) {
                $pairPhase = $label
            }
            elseif ($isBA0 -and $p0 -eq $p1) {
                $pairPhase = $p0
            }
        }
        if ($pairPhase) {
            if ($bothDated -and $sorted[0].FileNameTimestampUtc -eq $sorted[1].FileNameTimestampUtc) {
                throw "$pairPhase 同士のファイル名の日時が同時刻のため比較順を決められません。ファイル名を確認してください。"
            }
            # Invalid dates must not turn a copied histogram's mtime into its capture date.
            if (-not $bothDated -and $sorted[0].SourceType -eq 'HISTOGRAM' -and
                -not ($sorted[0].HasManifestTimestamp -and $sorted[1].HasManifestTimestamp)) {
                foreach ($item in $sorted) {
                    if (-not $item.HasFileNameTimestamp -and $item.FileName -match $script:SnapshotTimestampPattern) {
                        throw "$pairPhase 同士の比較に使うファイル名の日時が不正です: $($item.FileName)。両方の日時を確認してください。"
                    }
                }
            }
            # Without two filename times the HPROF order is provisional until parsing.
            $orderKey = if ($bothDated) { 'FileNameTimestampUtc' } else { 'TimestampUtc' }
            if ($sorted[0].$orderKey -gt $sorted[1].$orderKey) { [array]::Reverse($sorted) }
            foreach ($item in $sorted) {
                $item.PairPhase = $pairPhase
                $item.IsAfterPair = $pairPhase -eq 'After'
            }
            $sorted[0].Phase = 'Before'
            $sorted[1].Phase = 'After'
            Write-Warning "元ラベルは両方 $pairPhase です。日時で前後を判定し、古い方を Before、新しい方を After として比較します。"
        }
        elseif ($p0 -eq 'After' -and $p1 -eq 'Before') {
            Write-Warning ("入力順序が After → Before になっているため、フェーズラベルに従って Before={0} / After={1} の順に並べ替えます。" -f $sorted[1].FileName, $sorted[0].FileName)
            $tmpItem = $sorted[0]
            $sorted[0] = $sorted[1]
            $sorted[1] = $tmpItem
        }
        elseif ($isBA0 -xor $isBA1) {
            # 片方だけに Before / After のラベル (マニフェスト・-BeforeFiles 等の明示指定、またはファイル名から判定) がある:
            # そのラベルを優先し、もう片方を反対側として扱う (位置で付け替えると Before/After が逆転し、リークを見逃すため)
            if ($isBA0) { $labeled = $sorted[0]; $other = $sorted[1] } else { $labeled = $sorted[1]; $other = $sorted[0] }
            $otherPhase = [string]$other.Phase
            if ([string]$labeled.Phase -eq 'Before') {
                $labeled.Phase = 'Before'
                $other.Phase = 'After'
                $sorted[0] = $labeled
                $sorted[1] = $other
            }
            else {
                $labeled.Phase = 'After'
                $other.Phase = 'Before'
                $sorted[0] = $other
                $sorted[1] = $labeled
            }
            Write-Warning ("入力が 2 件のため、フェーズ {0} が指定された {1} を優先し、{2} (判定フェーズ: {3}) を {4} として比較します (Before={5} / After={6})。" -f $labeled.Phase, $labeled.FileName, $other.FileName, $otherPhase, $other.Phase, $sorted[0].FileName, $sorted[1].FileName)
        }
        elseif (-not ($p0 -eq 'Before' -and $p1 -eq 'After')) {
            if ($p0 -ne 'Unknown' -or $p1 -ne 'Unknown') {
                Write-Warning ("入力が 2 件のため、{0} を Before (試験前)、{1} を After (試験後) として比較します (判定フェーズ: {2} / {3})。" -f $sorted[0].FileName, $sorted[1].FileName, $p0, $p1)
            }
            $sorted[0].Phase = 'Before'
            $sorted[1].Phase = 'After'
        }
        $sorted[0].PhaseRank = (Get-PhaseSortRank -Phase $sorted[0].Phase)
        $sorted[1].PhaseRank = (Get-PhaseSortRank -Phase $sorted[1].Phase)
    }

    # If all phases are Unknown and >= 2 snapshots exist, infer first=Before, middle=During, last=After
    if ($sortedCount -ge 2) {
        $anyKnown = $false
        foreach ($it in $sorted) {
            if ($it.Phase -ne 'Unknown') { $anyKnown = $true; break }
        }
        if (-not $anyKnown) {
            $sorted[0].Phase = 'Before'
            $sorted[0].PhaseRank = Get-PhaseSortRank 'Before'
            $sorted[$sortedCount - 1].Phase = 'After'
            $sorted[$sortedCount - 1].PhaseRank = Get-PhaseSortRank 'After'
            for ($i = 1; $i -lt ($sortedCount - 1); $i++) {
                $sorted[$i].Phase = 'During'
            }
        }
    }

    return $sorted
}

Export-ModuleMember -Function Get-SnapshotInputs, Get-SnapshotCandidatePaths, Get-SnapshotRequestedPaths, Find-DuplicateSnapshotPath, Resolve-SnapshotPhase, Test-IsHistogramTextFile
