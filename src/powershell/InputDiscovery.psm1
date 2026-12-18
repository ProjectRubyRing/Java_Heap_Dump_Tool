#Requires -Version 5.1
Set-StrictMode -Version Latest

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
            if ($line -match '#instances\s+#bytes\s+class name' -or $line -match '^\s*1:\s+\d+\s+\d+\s+\S+') {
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
    param([string]$FilePath, [switch]$NameOnly)
    $name = [System.IO.Path]::GetFileName($FilePath)
    # 20261214_103045 / 2026-12-14_10-30-45 / 20261214T103045
    foreach ($m in [regex]::Matches($name, '(?:^|[^0-9])(20\d{2})[-_]?(\d{2})[-_]?(\d{2})[T_\-]?(\d{2})[-_:]?(\d{2})[-_:]?(\d{2})(?![0-9])')) {
        try {
            return (New-Object DateTime([int]$m.Groups[1].Value, [int]$m.Groups[2].Value, [int]$m.Groups[3].Value, [int]$m.Groups[4].Value, [int]$m.Groups[5].Value, [int]$m.Groups[6].Value, [System.DateTimeKind]::Utc))
        }
        catch {}
    }
    foreach ($m in [regex]::Matches($name, '(?:^|[^0-9])(20\d{2})[-_]?(\d{2})[-_]?(\d{2})[T_\-]?(\d{2})[-_:]?(\d{2})(?![0-9])')) {
        try {
            return (New-Object DateTime([int]$m.Groups[1].Value, [int]$m.Groups[2].Value, [int]$m.Groups[3].Value, [int]$m.Groups[4].Value, [int]$m.Groups[5].Value, 0, [System.DateTimeKind]::Utc))
        }
        catch {}
    }
    if ($NameOnly) { return $null }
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
        マニフェストの各エントリと -BeforeFiles / -DuringFiles / -AfterFiles で指定されたファイルを、
        正規化したフルパス (".." 等を解決) で指定順に返す。重複は除去しない。
    #>
    [CmdletBinding()]
    param(
        [string[]]$BeforeFiles = @(),
        [string[]]$DuringFiles = @(),
        [string[]]$AfterFiles = @(),
        [string]$ManifestPath = ''
    )
    $paths = New-Object System.Collections.Generic.List[string]
    if (-not [string]::IsNullOrEmpty($ManifestPath) -and (Test-Path -LiteralPath $ManifestPath)) {
        $manifestDir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($ManifestPath))
        $json = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($entry in @(Get-OptionalJsonValue -Object $json -Name 'snapshots')) {
            $p = [string](Get-OptionalJsonValue -Object $entry -Name 'path')
            if ([string]::IsNullOrEmpty($p)) { continue }
            if (-not [System.IO.Path]::IsPathRooted($p)) { $p = Join-Path $manifestDir $p }
            $paths.Add([System.IO.Path]::GetFullPath($p))
        }
    }
    foreach ($f in @(@($BeforeFiles) + @($DuringFiles) + @($AfterFiles))) {
        if (-not [string]::IsNullOrEmpty($f)) { $paths.Add([System.IO.Path]::GetFullPath($f)) }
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
        [string]$ManifestPath = ''
    )
    $dupSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($full in @(Get-SnapshotRequestedPaths -BeforeFiles $BeforeFiles -DuringFiles $DuringFiles -AfterFiles $AfterFiles -ManifestPath $ManifestPath)) {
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
        [switch]$Recurse
    )
    $paths = New-Object System.Collections.Generic.List[string]
    # マニフェスト・明示指定の重複は Find-DuplicateSnapshotPath で事前にエラーにするため、ここでは除去しない。
    # 除去するのは -InputDir 由来の重複 (例: -BeforeFiles x と x だけを含む -InputDir) だけで、1 件として数える
    # (Get-SnapshotInputs の重複除去と同じく大文字小文字を区別しない)
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($full in @(Get-SnapshotRequestedPaths -BeforeFiles $BeforeFiles -DuringFiles $DuringFiles -AfterFiles $AfterFiles -ManifestPath $ManifestPath)) {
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
        [psobject]$PhaseConfig = $null
    )

    $bpVal = Get-OptionalJsonValue -Object $PhaseConfig -Name 'beforePatterns'
    $dpVal = Get-OptionalJsonValue -Object $PhaseConfig -Name 'duringPatterns'
    $apVal = Get-OptionalJsonValue -Object $PhaseConfig -Name 'afterPatterns'
    $beforePats = if ($null -ne $bpVal) { [string[]]$bpVal } else { @() }
    $duringPats = if ($null -ne $dpVal) { [string[]]$dpVal } else { @() }
    $afterPats  = if ($null -ne $apVal) { [string[]]$apVal } else { @() }

    $items = New-Object System.Collections.ArrayList
    $seenPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

    $addEntry = {
        param([string]$Path, [string]$ExplicitPhase, [string]$ExplicitId, [Nullable[DateTime]]$ExplicitTs, [int]$ManualOrder, [string]$CaptureGroup, [bool]$IsFromManifest = $false)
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
        $nameTs = Resolve-TimestampFromName -FilePath $full -NameOnly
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
            IsAfterPair   = $false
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
        $manifestDir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($ManifestPath))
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
                & $addEntry $fi.FullName '' '' $null 1000
            }
        }
    }

    # Sort: Manifest explicit order -> PhaseRank (Before->During->After) -> TimestampUtc -> FileName
    $sorted = @($items | Sort-Object `
        @{ Expression = { $_.ManifestOrder } }, `
        @{ Expression = { $_.PhaseRank } }, `
        @{ Expression = { $_.TimestampUtc } }, `
        @{ Expression = { $_.FileName } }, `
        @{ Expression = { $_.FilePath } })

    # 2 snapshots only (試験前・試験後の2ファイル比較): always Before -> After.
    #  - manifest order After -> Before is swapped back by phase label
    #  - only one side labelled Before/After: keep that label, the other side becomes the opposite
    #  - no Before/After label (Unknown / During) or duplicated labels: earlier = Before, later = After
    #  - a warning is written whenever a phase is relabelled or the order is changed
    $sortedCount = Get-InputSafeCount $sorted
    if ($sortedCount -eq 2) {
        $p0 = [string]$sorted[0].Phase
        $p1 = [string]$sorted[1].Phase
        $isBA0 = ($p0 -eq 'Before' -or $p0 -eq 'After')
        $isBA1 = ($p1 -eq 'Before' -or $p1 -eq 'After')
        if ($p0 -eq 'After' -and $p1 -eq 'Before') {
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
        elseif ($p0 -eq 'After' -and $p1 -eq 'After' -and $sorted[0].SourceType -eq $sorted[1].SourceType) {
            # A preliminary order for discovery clients. The CLI re-evaluates it
            # against the HPROF headers after parsing, not against manifest order.
            if ($sorted[0].TimestampUtc -gt $sorted[1].TimestampUtc) {
                $tmpItem = $sorted[0]; $sorted[0] = $sorted[1]; $sorted[1] = $tmpItem
            }
            $sorted[0].IsAfterPair = $true
            $sorted[1].IsAfterPair = $true
            $sorted[0].Phase = 'Before'
            $sorted[1].Phase = 'After'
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
            $sorted[$sortedCount - 1].Phase = 'After'
            for ($i = 1; $i -lt ($sortedCount - 1); $i++) {
                $sorted[$i].Phase = 'During'
            }
        }
    }

    return $sorted
}

Export-ModuleMember -Function Get-SnapshotInputs, Get-SnapshotCandidatePaths, Get-SnapshotRequestedPaths, Find-DuplicateSnapshotPath, Resolve-SnapshotPhase, Test-IsHistogramTextFile
