#Requires -Version 5.1
Set-StrictMode -Version Latest

function Get-ZipSafeCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    if ($Value -is [System.Collections.ICollection]) { return $Value.Count }
    $p = $Value.PSObject.Properties['Count']
    if ($null -ne $p -and $null -ne $p.Value) { return [int]$p.Value }
    return @($Value).Count
}

<#
.SYNOPSIS
    ZIP アーカイブ内のヒープダンプ (.hprof) / クラスヒストグラム (.txt) を自動認識し、
    Windows Forms ダイアログで解析対象を選択・一時展開するモジュール。

.DESCRIPTION
    以下の命名規則のファイルを自動認識します (タイムスタンプは date +%Y%m%d_%H%M%S 形式):
      - heap_before_YYYYMMDD_HHMMSS.hprof (.hprof.gz 可)
      - heap_after_YYYYMMDD_HHMMSS.hprof (.hprof.gz 可)
      - heap_histogram_before_YYYYMMDD_HHMMSS.txt (.txt.gz 可)
      - heap_histogram_after_YYYYMMDD_HHMMSS.txt (.txt.gz 可)

    探索起点 (アンカー) ルール:
      1. perf ディレクトリ配下 (深いサブフォルダ・入れ子 ZIP を含む) にある .hprof / histogram .txt を
         perf ディレクトリ単位で自動収集・グループ化します (hprof フォルダの有無は問いません)。
      2. ZIP 内に perf ディレクトリが存在しない場合は、.hprof ファイル (または複数ヒストグラム) が
         存在するフォルダを起点としてフォールバック探索します。
#>

function ConvertTo-NormalizedZipPath {
    param(
        [string]$RawPath,
        [switch]$TrimTrailingSlash
    )
    if ([string]::IsNullOrEmpty($RawPath)) { return '' }
    $p = $RawPath.Replace('\', '/')
    while ($p.StartsWith('./')) { $p = $p.Substring(2) }
    $p = $p.TrimStart('/')
    if ($TrimTrailingSlash) { $p = $p.TrimEnd('/') }
    return $p
}

function Test-IsUnsafeOrMetadataZipPath {
    param([string]$NormalizedPath)
    if ([string]::IsNullOrEmpty($NormalizedPath)) { return $false }
    $segments = $NormalizedPath.Split('/')
    foreach ($seg in $segments) {
        if ($seg -eq '..' -or $seg.Equals('__MACOSX', [System.StringComparison]::OrdinalIgnoreCase)) {
            return $true
        }
    }
    return $false
}

function Get-ZipEntryParentDir {
    param([string]$NormalizedFilePath)
    $idx = $NormalizedFilePath.LastIndexOf('/')
    if ($idx -lt 0) { return '' }
    return $NormalizedFilePath.Substring(0, $idx)
}

function Get-ZipDirLeafAndParent {
    param([string]$NormalizedDirPath)
    if ([string]::IsNullOrEmpty($NormalizedDirPath)) {
        return [PSCustomObject]@{ Leaf = ''; Parent = '' }
    }
    $trimmed = $NormalizedDirPath.TrimEnd('/')
    $idx = $trimmed.LastIndexOf('/')
    if ($idx -lt 0) {
        return [PSCustomObject]@{ Leaf = $trimmed; Parent = '' }
    }
    return [PSCustomObject]@{
        Leaf   = $trimmed.Substring($idx + 1)
        Parent = $trimmed.Substring(0, $idx)
    }
}

function Get-ZipFileNameFromPath {
    param([string]$NormalizedFilePath)
    $idx = $NormalizedFilePath.LastIndexOf('/')
    if ($idx -lt 0) { return $NormalizedFilePath }
    return $NormalizedFilePath.Substring($idx + 1)
}

function Resolve-ZipHeapDumpFileName {
    <#
    .SYNOPSIS
        ZIP 内エントリのファイル名が解析対象の命名規則に一致するか判定し、メタデータを返す。
        一致しない場合は $null を返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$FileName
    )

    $phaseRaw = $null
    $tsRaw = $null
    $srcType = $null

    if ($FileName -match '(?i)^heap_(before|after)_(\d{8}_\d{6})\.hprof(\.gz)?$') {
        $phaseRaw = $Matches[1]
        $tsRaw = $Matches[2]
        $srcType = 'HPROF'
    }
    elseif ($FileName -match '(?i)^heap_histogram_(before|after)_(\d{8}_\d{6})\.txt(\.gz)?$') {
        $phaseRaw = $Matches[1]
        $tsRaw = $Matches[2]
        $srcType = 'HISTOGRAM'
    }
    else {
        return $null
    }

    $phase = if ($phaseRaw.Equals('before', [System.StringComparison]::OrdinalIgnoreCase)) { 'Before' } else { 'After' }
    $phaseRank = if ($phase -eq 'Before') { 1 } else { 3 }
    $sourceTypeRank = if ($srcType -eq 'HPROF') { 1 } else { 2 }

    $tsUtc = $null
    $parsedDt = [DateTime]::MinValue
    $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal -bor [System.Globalization.DateTimeStyles]::AdjustToUniversal
    if ([DateTime]::TryParseExact($tsRaw, 'yyyyMMdd_HHmmss', [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsedDt)) {
        $tsUtc = $parsedDt
    }

    return [PSCustomObject]@{
        FileName       = $FileName
        Phase          = $phase
        PhaseRank      = $phaseRank
        SourceType     = $srcType
        SourceTypeRank = $sourceTypeRank
        TimestampRaw   = $tsRaw
        TimestampUtc   = $tsUtc
    }
}

function Format-ZipByteSize {
    param([long]$Bytes)
    if ($Bytes -ge 1GB) { return ('{0:0.00} GB' -f ($Bytes / 1GB)) }
    if ($Bytes -ge 1MB) { return ('{0:0.00} MB' -f ($Bytes / 1MB)) }
    if ($Bytes -ge 1KB) { return ('{0:0.0} KB' -f ($Bytes / 1KB)) }
    return ('{0} B' -f $Bytes)
}

function Open-ZipArchiveForRead {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath
    )

    if (-not (Test-Path -LiteralPath $ZipPath -PathType Leaf)) {
        throw ("ZIP ファイルが見つかりません: {0}" -f $ZipPath)
    }

    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $fullPath = [System.IO.Path]::GetFullPath($ZipPath)
    $zip = $null
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($fullPath)
    }
    catch [System.IO.InvalidDataException] {
        throw (New-Object System.Exception(("ZIP ファイルを開けませんでした (破損または非ZIP形式の可能性があります): {0}: {1}" -f $fullPath, $_.Exception.Message), $_.Exception))
    }

    # 非 UTF-8 (Shift-JIS / CP932) で作成された日本語フォルダ名 ZIP へのフォールバック
    $hasReplacementChar = $false
    foreach ($e in $zip.Entries) {
        if ($e.FullName.IndexOf([char]0xFFFD) -ge 0) {
            $hasReplacementChar = $true
            break
        }
    }
    if ($hasReplacementChar) {
        try {
            $cpType = [System.Type]::GetType('System.Text.CodePagesEncodingProvider, System.Text.Encoding.CodePages')
            if ($null -ne $cpType) {
                $instProp = $cpType.GetProperty('Instance', [System.Reflection.BindingFlags]'Public,Static')
                if ($null -ne $instProp) {
                    $provider = $instProp.GetValue($null, $null)
                    if ($null -ne $provider) { [System.Text.Encoding]::RegisterProvider($provider) }
                }
            }
            $sjis = [System.Text.Encoding]::GetEncoding(932)
            $zip.Dispose()
            $zip = [System.IO.Compression.ZipFile]::Open($fullPath, [System.IO.Compression.ZipArchiveMode]::Read, $sjis)
        }
        catch {
            if ($null -ne $zip) { $zip.Dispose() }
            $zip = [System.IO.Compression.ZipFile]::OpenRead($fullPath)
        }
    }

    return $zip
}

function Resolve-ZipHeapDumpFileNameFallback {
    <#
    .SYNOPSIS
        標準命名規則 (heap_before_YYYYMMDD_HHMMSS.hprof 等) に一致しない一般的な
        .hprof / .hprof.gz / ヒストグラムファイル名をフォールバック判定する。
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$FileName,
        [string]$NormalizedDirPath = ''
    )

    # macOS AppleDouble メタデータファイルは除外
    if ($FileName.StartsWith('._')) { return $null }

    $low = $FileName.ToLowerInvariant()
    $srcType = $null
    if ($low.EndsWith('.hprof') -or $low.EndsWith('.hprof.gz')) {
        $srcType = 'HPROF'
    }
    elseif (($low.EndsWith('.txt') -or $low.EndsWith('.txt.gz') -or $low.EndsWith('.histo') -or $low.EndsWith('.log')) -and
            ($low -match 'histo')) {
        $srcType = 'HISTOGRAM'
    }
    else {
        return $null
    }

    # フェーズ推定: ファイル名を優先し、不明なら親フォルダ階層から推定
    $resolvePhase = {
        param([string]$Text)
        if ([string]::IsNullOrEmpty($Text)) { return $null }
        if ($Text -match '(?i)(^|[_\-./\\])(before|pre|baseline|init|start|t0|00|01_before|mae)([_\-./\\]|$)') { return 'Before' }
        if ($Text -match '(?i)(^|[_\-./\\])(after|post|end|final|soak|cooldown|postgc|ato)([_\-./\\]|$)') { return 'After' }
        if ($Text -match '(?i)(^|[_\-./\\])(during|mid|load|peak|run|stress|perf|chu|t[1-9])([_\-./\\]|$)') { return 'During' }
        return $null
    }

    $phase = & $resolvePhase $FileName
    if ($null -eq $phase) { $phase = & $resolvePhase $NormalizedDirPath }
    if ($null -eq $phase) { $phase = 'Unknown' }

    $phaseRank = switch ($phase) {
        'Before' { 1 }
        'During' { 2 }
        'After'  { 3 }
        default  { 2 }
    }
    $sourceTypeRank = if ($srcType -eq 'HPROF') { 1 } else { 2 }

    $tsUtc = $null
    $tsRaw = ''
    foreach ($m in [regex]::Matches($FileName, '(?:^|[^0-9])(20\d{2})[-_]?(\d{2})[-_]?(\d{2})[T_\-]?(\d{2})[-_:]?(\d{2})[-_:]?(\d{2})(?![0-9])')) {
        try {
            $tsUtc = New-Object DateTime([int]$m.Groups[1].Value, [int]$m.Groups[2].Value, [int]$m.Groups[3].Value, [int]$m.Groups[4].Value, [int]$m.Groups[5].Value, [int]$m.Groups[6].Value, [System.DateTimeKind]::Utc)
            $tsRaw = $tsUtc.ToString('yyyyMMdd_HHmmss', [System.Globalization.CultureInfo]::InvariantCulture)
            break
        }
        catch {}
    }

    return [PSCustomObject]@{
        FileName       = $FileName
        Phase          = $phase
        PhaseRank      = $phaseRank
        SourceType     = $srcType
        SourceTypeRank = $sourceTypeRank
        TimestampRaw   = $tsRaw
        TimestampUtc   = $tsUtc
    }
}

function Get-ZipPerfAncestorDir {
    <#
    .SYNOPSIS
        ディレクトリパス内に 'perf' セグメントが含まれる場合、最も近い (最も深い) 'perf' ディレクトリパスを返す。
        含まれない場合は $null を返す。
    #>
    param([string]$NormalizedDirPath)
    if ([string]::IsNullOrEmpty($NormalizedDirPath)) { return $null }
    $segs = $NormalizedDirPath.Split('/')
    for ($i = $segs.Length - 1; $i -ge 0; $i--) {
        if ($segs[$i].Equals('perf', [System.StringComparison]::OrdinalIgnoreCase)) {
            return ($segs[0..$i] -join '/')
        }
    }
    return $null
}

function Open-NestedZipForRead {
    <#
    .SYNOPSIS
        親 ZipArchive 内の入れ子 .zip エントリを一時ファイルへ書き出し、読み取り用 ZipArchive と
        一時ファイルパスを返す (大容量の入れ子 ZIP でもメモリを圧迫しない)。
    #>
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Compression.ZipArchiveEntry]$Entry
    )
    $tmpPath = Join-Path ([System.IO.Path]::GetTempPath()) ('JavaHeapDumpTool_NestedZip_{0}.zip' -f ([Guid]::NewGuid().ToString('N').Substring(0, 12)))
    $inStream = $Entry.Open()
    try {
        $outStream = New-Object System.IO.FileStream($tmpPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None, 1048576)
        try {
            $inStream.CopyTo($outStream, 1048576)
        }
        finally {
            $outStream.Dispose()
        }
    }
    catch {
        if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue }
        throw
    }
    finally {
        $inStream.Dispose()
    }

    try {
        $nestedZip = Open-ZipArchiveForRead -ZipPath $tmpPath
        return [PSCustomObject]@{
            Zip      = $nestedZip
            TempPath = $tmpPath
        }
    }
    catch {
        if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue }
        return $null
    }
}

function Invoke-ZipArchiveScan {
    param(
        [Parameter(Mandatory = $true)]
        [System.IO.Compression.ZipArchive]$ZipArchive,
        [string]$PathPrefix = '',
        [string[]]$NestedZipChain = @(),
        [int]$Depth = 0,
        [int]$MaxNestedDepth = 5,
        [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]$StrictHprofByDir,
        [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]$StrictHistoByDir,
        [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]$FallbackHprofByDir,
        [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]$FallbackHistoByDir,
        [System.Collections.Generic.HashSet[string]]$PerfFolderDirs,
        [System.Collections.Generic.Dictionary[string, string]]$DirDisplayMap
    )

    $joinPrefix = {
        param([string]$LocalDir)
        if ([string]::IsNullOrEmpty($PathPrefix)) { return $LocalDir }
        if ([string]::IsNullOrEmpty($LocalDir)) { return $PathPrefix }
        return ($PathPrefix + '/' + $LocalDir)
    }

    $registerDirHierarchy = {
        param([string]$LocalDir)
        $cur = $LocalDir
        while (-not [string]::IsNullOrEmpty($cur)) {
            $fullDir = & $joinPrefix $cur
            if (-not $DirDisplayMap.ContainsKey($fullDir)) { $DirDisplayMap[$fullDir] = $fullDir }
            $lp = Get-ZipDirLeafAndParent -NormalizedDirPath $cur
            if ($lp.Leaf.Equals('perf', [System.StringComparison]::OrdinalIgnoreCase)) {
                [void]$PerfFolderDirs.Add($fullDir)
            }
            $cur = $lp.Parent
        }
        $rootKey = & $joinPrefix ''
        if (-not $DirDisplayMap.ContainsKey($rootKey)) { $DirDisplayMap[$rootKey] = $rootKey }
    }

    $addToMap = {
        param($Map, [string]$Key, $Item)
        if (-not $Map.ContainsKey($Key)) {
            $Map[$Key] = New-Object 'System.Collections.Generic.List[object]'
        }
        $Map[$Key].Add($Item)
    }

    foreach ($entry in $ZipArchive.Entries) {
        $rawName = $entry.FullName
        if ([string]::IsNullOrEmpty($rawName)) { continue }

        $isDirEntry = $rawName.EndsWith('/') -or $rawName.EndsWith('\')
        $norm = ConvertTo-NormalizedZipPath -RawPath $rawName -TrimTrailingSlash:$isDirEntry
        if ([string]::IsNullOrEmpty($norm)) { continue }
        if (Test-IsUnsafeOrMetadataZipPath -NormalizedPath $norm) { continue }

        if ($isDirEntry) {
            & $registerDirHierarchy $norm
            continue
        }

        $localDir = Get-ZipEntryParentDir -NormalizedFilePath $norm
        & $registerDirHierarchy $localDir

        $fileName = Get-ZipFileNameFromPath -NormalizedFilePath $norm
        if ([string]::IsNullOrEmpty($fileName)) { continue }

        # 入れ子 ZIP の再帰走査 (深い階層にさらに .zip が格納されている構成に対応)
        if ($fileName.EndsWith('.zip', [System.StringComparison]::OrdinalIgnoreCase) -and (-not $fileName.StartsWith('._')) -and $Depth -lt $MaxNestedDepth) {
            $opened = $null
            try {
                $opened = Open-NestedZipForRead -Entry $entry
                if ($null -ne $opened -and $null -ne $opened.Zip) {
                    $childPrefix = if ([string]::IsNullOrEmpty($PathPrefix)) { $norm + '!' } else { $PathPrefix + '/' + $norm + '!' }
                    $childChain = @($NestedZipChain) + @($entry.FullName)
                    Invoke-ZipArchiveScan `
                        -ZipArchive $opened.Zip `
                        -PathPrefix $childPrefix `
                        -NestedZipChain $childChain `
                        -Depth ($Depth + 1) `
                        -MaxNestedDepth $MaxNestedDepth `
                        -StrictHprofByDir $StrictHprofByDir `
                        -StrictHistoByDir $StrictHistoByDir `
                        -FallbackHprofByDir $FallbackHprofByDir `
                        -FallbackHistoByDir $FallbackHistoByDir `
                        -PerfFolderDirs $PerfFolderDirs `
                        -DirDisplayMap $DirDisplayMap
                }
            }
            catch {
                Write-Verbose ("入れ子 ZIP の走査をスキップしました ({0}): {1}" -f $norm, $_.Exception.Message)
            }
            finally {
                if ($null -ne $opened) {
                    if ($null -ne $opened.Zip) { try { $opened.Zip.Dispose() } catch {} }
                    if (-not [string]::IsNullOrEmpty($opened.TempPath) -and (Test-Path -LiteralPath $opened.TempPath)) {
                        Remove-Item -LiteralPath $opened.TempPath -Force -ErrorAction SilentlyContinue
                    }
                }
            }
            continue
        }

        $fullDir = & $joinPrefix $localDir
        $fullNormPath = if ([string]::IsNullOrEmpty($PathPrefix)) { $norm } else { $PathPrefix + '/' + $norm }
        $uniqueEntryKey = if ((Get-ZipSafeCount $NestedZipChain) -eq 0) { $entry.FullName } else { (($NestedZipChain -join '!') + '!' + $entry.FullName) }

        $mStrict = Resolve-ZipHeapDumpFileName -FileName $fileName
        if ($null -ne $mStrict) {
            $tsUtc = if ($null -ne $mStrict.TimestampUtc) { [DateTime]$mStrict.TimestampUtc } else { $entry.LastWriteTime.UtcDateTime }
            $itemObj = [PSCustomObject]@{
                EntryFullName       = $entry.FullName
                UniqueEntryKey      = $uniqueEntryKey
                NestedZipChain      = @($NestedZipChain)
                NormalizedEntryPath = $fullNormPath
                EntryDir            = $fullDir
                FileName            = $fileName
                Phase               = $mStrict.Phase
                PhaseRank           = $mStrict.PhaseRank
                SourceType          = $mStrict.SourceType
                SourceTypeRank      = $mStrict.SourceTypeRank
                TimestampRaw        = $mStrict.TimestampRaw
                TimestampUtc        = $tsUtc
                UncompressedBytes   = [long]$entry.Length
                CompressedBytes     = [long]$entry.CompressedLength
            }
            if ($mStrict.SourceType -eq 'HPROF') {
                & $addToMap $StrictHprofByDir $fullDir $itemObj
            }
            else {
                & $addToMap $StrictHistoByDir $fullDir $itemObj
            }
            continue
        }

        $mFallback = Resolve-ZipHeapDumpFileNameFallback -FileName $fileName -NormalizedDirPath $localDir
        if ($null -ne $mFallback) {
            $tsUtc = if ($null -ne $mFallback.TimestampUtc) { [DateTime]$mFallback.TimestampUtc } else { $entry.LastWriteTime.UtcDateTime }
            $itemObj = [PSCustomObject]@{
                EntryFullName       = $entry.FullName
                UniqueEntryKey      = $uniqueEntryKey
                NestedZipChain      = @($NestedZipChain)
                NormalizedEntryPath = $fullNormPath
                EntryDir            = $fullDir
                FileName            = $fileName
                Phase               = $mFallback.Phase
                PhaseRank           = $mFallback.PhaseRank
                SourceType          = $mFallback.SourceType
                SourceTypeRank      = $mFallback.SourceTypeRank
                TimestampRaw        = $mFallback.TimestampRaw
                TimestampUtc        = $tsUtc
                UncompressedBytes   = [long]$entry.Length
                CompressedBytes     = [long]$entry.CompressedLength
            }
            if ($mFallback.SourceType -eq 'HPROF') {
                & $addToMap $FallbackHprofByDir $fullDir $itemObj
            }
            else {
                & $addToMap $FallbackHistoByDir $fullDir $itemObj
            }
        }
    }
}

function Find-ZipHeapDumpTargets {
    <#
    .SYNOPSIS
        ZIP アーカイブ内 (深い階層および入れ子 ZIP を含む) のエントリを走査し、
        perf ディレクトリ配下にある解析対象ファイル群 (.hprof / histogram .txt) を
        perf ディレクトリ単位でグループ化して返す。
        (perf ディレクトリが存在しない ZIP では .hprof / 複数ヒストグラムの格納フォルダへフォールバック)
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath
    )

    $fullZipPath = [System.IO.Path]::GetFullPath($ZipPath)
    $zip = Open-ZipArchiveForRead -ZipPath $fullZipPath
    try {
        $strictHprofByDir   = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]' ([System.StringComparer]::OrdinalIgnoreCase)
        $strictHistoByDir   = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]' ([System.StringComparer]::OrdinalIgnoreCase)
        $fallbackHprofByDir = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]' ([System.StringComparer]::OrdinalIgnoreCase)
        $fallbackHistoByDir = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]' ([System.StringComparer]::OrdinalIgnoreCase)
        $perfFolderDirs     = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $dirDisplayMap      = New-Object 'System.Collections.Generic.Dictionary[string, string]' ([System.StringComparer]::OrdinalIgnoreCase)

        Invoke-ZipArchiveScan `
            -ZipArchive $zip `
            -StrictHprofByDir $strictHprofByDir `
            -StrictHistoByDir $strictHistoByDir `
            -FallbackHprofByDir $fallbackHprofByDir `
            -FallbackHistoByDir $fallbackHistoByDir `
            -PerfFolderDirs $perfFolderDirs `
            -DirDisplayMap $dirDisplayMap

        $buildGroups = {
            param(
                [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]$HprofMap,
                [System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]]$HistoMap,
                [bool]$AllowHistogramOnlyFallback
            )

            $anchors = New-Object 'System.Collections.Generic.Dictionary[string, object]' ([System.StringComparer]::OrdinalIgnoreCase)

            $ensureAnchor = {
                param([string]$BaseDir, [string]$SearchDir, [bool]$IsPerfLayout, [bool]$IsHprofSubfolder = $false)
                if (-not $anchors.ContainsKey($BaseDir)) {
                    $canonicalBase = if ($dirDisplayMap.ContainsKey($BaseDir)) { $dirDisplayMap[$BaseDir] } else { $BaseDir }
                    $anchors[$BaseDir] = [PSCustomObject]@{
                        BaseDir      = $canonicalBase
                        SearchDirs   = (New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase))
                        IsPerfLayout = $IsPerfLayout
                        IsHprofSubfolder = $IsHprofSubfolder
                    }
                }
                $anc = $anchors[$BaseDir]
                [void]$anc.SearchDirs.Add($BaseDir)
                if (-not [string]::IsNullOrEmpty($SearchDir)) {
                    [void]$anc.SearchDirs.Add($SearchDir)
                }
                if ($IsPerfLayout) { $anc.IsPerfLayout = $true }
                if ($IsHprofSubfolder) { $anc.IsHprofSubfolder = $true }
            }

            if ((Get-ZipSafeCount $perfFolderDirs) -gt 0) {
                # ルール 1: perf ディレクトリ配下 (階層深さを問わず) の全対象ファイルを最寄りの perf ディレクトリ単位で収集
                foreach ($hDir in $HprofMap.Keys) {
                    $perfBase = Get-ZipPerfAncestorDir -NormalizedDirPath $hDir
                    if ($null -ne $perfBase) {
                        & $ensureAnchor $perfBase $hDir $true
                    }
                }
                foreach ($tDir in $HistoMap.Keys) {
                    $perfBase = Get-ZipPerfAncestorDir -NormalizedDirPath $tDir
                    if ($null -ne $perfBase) {
                        & $ensureAnchor $perfBase $tDir $true
                    }
                }
            }
            else {
                # ルール 2 (perf ディレクトリが存在しない ZIP 向けフォールバック):
                # Restore the documented legacy hprof/ layout. Only that immediate
                # child shares its parent group; never merge arbitrary sibling folders.
                foreach ($hDir in $HprofMap.Keys) {
                    $lp = Get-ZipDirLeafAndParent -NormalizedDirPath $hDir
                    if ($lp.Leaf -ieq 'hprof') { & $ensureAnchor $lp.Parent $hDir $false $true }
                    else { & $ensureAnchor $hDir $hDir $false }
                }
                foreach ($dir in $dirDisplayMap.Keys) {
                    $lp = Get-ZipDirLeafAndParent -NormalizedDirPath $dir
                    if ($lp.Leaf -ieq 'hprof' -and
                        ($HistoMap.ContainsKey($lp.Parent) -or $HistoMap.ContainsKey($dir))) {
                        & $ensureAnchor $lp.Parent $dir $false $true
                    }
                }
                # .hprof が一切ない ZIP で同一フォルダに 2 件以上のヒストグラムがあれば比較対象とする
                if ($AllowHistogramOnlyFallback -and (Get-ZipSafeCount $anchors) -eq 0) {
                    foreach ($tDir in $HistoMap.Keys) {
                        if ((Get-ZipSafeCount $HistoMap[$tDir]) -ge 2) {
                            & $ensureAnchor $tDir $tDir $false
                        }
                    }
                }
            }

            $gList = New-Object 'System.Collections.Generic.List[object]'
            $sortedBaseDirs = @($anchors.Keys | Sort-Object @{ Expression = { if ([string]::IsNullOrEmpty($_)) { 0 } else { 1 } } }, @{ Expression = { $_.ToLowerInvariant() } })

            foreach ($baseKey in $sortedBaseDirs) {
                $anc = $anchors[$baseKey]
                $seenEntries = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
                $collected = New-Object 'System.Collections.Generic.List[object]'

                foreach ($sd in $anc.SearchDirs) {
                    if ($HprofMap.ContainsKey($sd)) {
                        foreach ($it in $HprofMap[$sd]) {
                            if ($seenEntries.Add($it.UniqueEntryKey)) { $collected.Add($it) }
                        }
                    }
                    if ($HistoMap.ContainsKey($sd)) {
                        foreach ($it in $HistoMap[$sd]) {
                            if ($seenEntries.Add($it.UniqueEntryKey)) { $collected.Add($it) }
                        }
                    }
                }

                if ((Get-ZipSafeCount $collected) -eq 0) { continue }

                $displayFolder = if ([string]::IsNullOrEmpty($anc.BaseDir)) { '(ZIPルート)' } else { $anc.BaseDir }
                $sortedItems = @($collected | Sort-Object `
                    @{ Expression = { $_.PhaseRank } }, `
                    @{ Expression = { $_.SourceTypeRank } }, `
                    @{ Expression = { $_.TimestampUtc } }, `
                    @{ Expression = { $_.FileName } })

                $enrichedItems = New-Object 'System.Collections.Generic.List[object]'
                $hprofCount = 0
                $histoCount = 0
                $beforeCount = 0
                $afterCount = 0
                $totalBytes = [long]0

                foreach ($it in $sortedItems) {
                    if ($it.SourceType -eq 'HPROF') { $hprofCount++ } else { $histoCount++ }
                    if ($it.Phase -eq 'Before') { $beforeCount++ } elseif ($it.Phase -eq 'After') { $afterCount++ }
                    $totalBytes += $it.UncompressedBytes

                    $enrichedItems.Add([PSCustomObject]@{
                        BaseDir             = $anc.BaseDir
                        DisplayFolder       = $displayFolder
                        EntryFullName       = $it.EntryFullName
                        NestedZipChain      = @($it.NestedZipChain)
                        NormalizedEntryPath = $it.NormalizedEntryPath
                        EntryDir            = $it.EntryDir
                        FileName            = $it.FileName
                        Phase               = $it.Phase
                        PhaseRank           = $it.PhaseRank
                        SourceType          = $it.SourceType
                        SourceTypeRank      = $it.SourceTypeRank
                        TimestampRaw        = $it.TimestampRaw
                        TimestampUtc        = $it.TimestampUtc
                        UncompressedBytes   = $it.UncompressedBytes
                        CompressedBytes     = $it.CompressedBytes
                    })
                }

                $layoutKind = if ($anc.IsPerfLayout) { 'PerfDirectory' } elseif ($anc.IsHprofSubfolder) { 'HprofSubfolder' } else { 'SameFolder' }

                $gList.Add([PSCustomObject]@{
                    BaseDir                = $anc.BaseDir
                    DisplayFolder          = $displayFolder
                    LayoutKind             = $layoutKind
                    HprofCount             = $hprofCount
                    HistogramCount         = $histoCount
                    BeforeCount            = $beforeCount
                    AfterCount             = $afterCount
                    TotalUncompressedBytes = $totalBytes
                    Items                  = $enrichedItems.ToArray()
                })
            }

            return $gList.ToArray()
        }

        # まず標準命名規則 (heap_before_YYYYMMDD_HHMMSS.hprof 等) で探索
        $groupList = @(& $buildGroups $strictHprofByDir $strictHistoByDir $false)

        # 標準命名規則で 0 件の場合、一般的な .hprof / .hprof.gz / ヒストグラムへフォールバック
        if ((Get-ZipSafeCount $groupList) -eq 0) {
            $mergedHprof = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]' ([System.StringComparer]::OrdinalIgnoreCase)
            $mergedHisto = New-Object 'System.Collections.Generic.Dictionary[string, System.Collections.Generic.List[object]]' ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($srcMap in @($strictHprofByDir, $fallbackHprofByDir)) {
                foreach ($k in $srcMap.Keys) {
                    if (-not $mergedHprof.ContainsKey($k)) { $mergedHprof[$k] = New-Object 'System.Collections.Generic.List[object]' }
                    foreach ($v in $srcMap[$k]) { $mergedHprof[$k].Add($v) }
                }
            }
            foreach ($srcMap in @($strictHistoByDir, $fallbackHistoByDir)) {
                foreach ($k in $srcMap.Keys) {
                    if (-not $mergedHisto.ContainsKey($k)) { $mergedHisto[$k] = New-Object 'System.Collections.Generic.List[object]' }
                    foreach ($v in $srcMap[$k]) { $mergedHisto[$k].Add($v) }
                }
            }
            $groupList = @(& $buildGroups $mergedHprof $mergedHisto $true)
        }

        $allItems = New-Object 'System.Collections.Generic.List[object]'
        foreach ($g in $groupList) {
            foreach ($it in $g.Items) { $allItems.Add($it) }
        }

        return [PSCustomObject]@{
            ZipPath     = $fullZipPath
            ZipFileName = [System.IO.Path]::GetFileName($fullZipPath)
            Groups      = @($groupList)
            AllItems    = $allItems.ToArray()
        }
    }
    finally {
        if ($null -ne $zip) { $zip.Dispose() }
    }
}

function Assert-ZipSingleCaptureGroup {
    param([object[]]$SelectedTargets)
    $folders = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $SelectedTargets) { [void]$folders.Add([string]$item.BaseDir) }
    if ($folders.Count -gt 1) {
        # 2 件だけの選択はペア比較 (例: 別日の after 同士の比較) として、フォルダをまたぐことを許可する。
        # 3 件以上の時系列解析は採取元が混ざると比較の前提が崩れるため、従来どおり単一フォルダのみとする。
        if ((Get-ZipSafeCount $SelectedTargets) -eq 2) { return }
        throw 'ZIP 内の複数フォルダをまたいで比較できません。採取元のフォルダを1つだけ選択してください (2 件だけの選択時はペア比較としてフォルダをまたげます)。'
    }
}

function Get-DefaultZipSelectedItems {
    <#
    .SYNOPSIS
        既定の選択対象 (最初に検出された起点フォルダの全対象ファイル) を返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $DiscoveryResult
    )
    if ($null -eq $DiscoveryResult -or (Get-ZipSafeCount $DiscoveryResult.Groups) -eq 0) {
        return @()
    }
    return @($DiscoveryResult.Groups[0].Items)
}

function Invoke-OnStaThread {
    param(
        [Parameter(Mandatory = $true)]
        [scriptblock]$ScriptBlock,
        [object[]]$ArgumentList = @()
    )
    if ([System.Threading.Thread]::CurrentThread.ApartmentState -eq [System.Threading.ApartmentState]::STA) {
        return (& $ScriptBlock @ArgumentList)
    }

    $rs = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = [System.Threading.ApartmentState]::STA
    $rs.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
    $ps = $null
    try {
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript($ScriptBlock.ToString())
        foreach ($arg in @($ArgumentList)) {
            [void]$ps.AddArgument($arg)
        }
        $res = $ps.Invoke()
        if ($ps.HadErrors -and (Get-ZipSafeCount $ps.Streams.Error) -gt 0) {
            throw $ps.Streams.Error[0]
        }
        $resCount = Get-ZipSafeCount $res
        if ($resCount -eq 0) { return $null }
        if ($resCount -eq 1) { return $res[0] }
        return @($res)
    }
    finally {
        if ($null -ne $ps) { $ps.Dispose() }
        if ($null -ne $rs) { $rs.Dispose() }
    }
}

function Show-ZipFileOpenDialog {
    <#
    .SYNOPSIS
        Windows Forms のファイル選択ダイアログを開き、解析対象の ZIP ファイルパスを返す。
        キャンセル時は $null を返す。
    #>
    [CmdletBinding()]
    param(
        [string]$InitialDirectory = ''
    )

    return (Invoke-OnStaThread -ArgumentList @($InitialDirectory) -ScriptBlock {
        param([string]$InitDir)
        Add-Type -AssemblyName System.Windows.Forms
        [System.Windows.Forms.Application]::EnableVisualStyles()

        $owner = New-Object System.Windows.Forms.Form
        $owner.TopMost = $true
        $owner.ShowInTaskbar = $false
        $owner.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
        $owner.Size = New-Object System.Drawing.Size(1, 1)

        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        try {
            $dlg.Title = '解析対象の ZIP ファイルを選択してください'
            $dlg.Filter = 'ZIP アーカイブ (*.zip)|*.zip|すべてのファイル (*.*)|*.*'
            $dlg.CheckFileExists = $true
            $dlg.CheckPathExists = $true
            $dlg.Multiselect = $false
            if (-not [string]::IsNullOrEmpty($InitDir) -and (Test-Path -LiteralPath $InitDir -PathType Container)) {
                $dlg.InitialDirectory = [System.IO.Path]::GetFullPath($InitDir)
            }
            $result = $dlg.ShowDialog($owner)
            if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
                return $dlg.FileName
            }
            return $null
        }
        finally {
            $dlg.Dispose()
            $owner.Dispose()
        }
    })
}

function New-ZipTargetSelectionForm {
    <#
    .SYNOPSIS
        ZIP 内で自動認識されたヒープダンプ / ヒストグラム一覧をチェックボックスで選択する
        Windows Forms ダイアログ (Form オブジェクト) を構築して返す。
        GUI 表示および自動テストの双方から利用可能。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $DiscoveryResult
    )

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $groups = if ($null -ne $DiscoveryResult.Groups) { @($DiscoveryResult.Groups) } else { @() }
    $allItems = if ($null -ne $DiscoveryResult.AllItems) { @($DiscoveryResult.AllItems) } else { @() }

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'ZIP 解析対象の選択 - Java Heap Dump Analyzer'
    $form.Size = New-Object System.Drawing.Size(960, 580)
    $form.MinimumSize = New-Object System.Drawing.Size(760, 440)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Font = New-Object System.Drawing.Font('Meiryo UI', 9)
    $form.TopMost = $true

    $toolTip = New-Object System.Windows.Forms.ToolTip

    # --- Header panel ---
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 56
    $pnlHeader.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 4)

    $lblZip = New-Object System.Windows.Forms.Label
    $lblZip.Text = ('ZIP ファイル: {0}' -f $DiscoveryResult.ZipFileName)
    $lblZip.Font = New-Object System.Drawing.Font('Meiryo UI', 9.5, [System.Drawing.FontStyle]::Bold)
    $lblZip.AutoSize = $true
    $lblZip.Location = New-Object System.Drawing.Point(12, 8)
    $toolTip.SetToolTip($lblZip, $DiscoveryResult.ZipPath)

    $lblInfo = New-Object System.Windows.Forms.Label
    $lblInfo.Text = ('検出結果: {0} フォルダ / {1} ファイル  (解析したいファイルにチェックを入れて「解析開始」をクリックしてください)' -f (Get-ZipSafeCount $groups), (Get-ZipSafeCount $allItems))
    $lblInfo.ForeColor = [System.Drawing.Color]::DimGray
    $lblInfo.AutoSize = $true
    $lblInfo.Location = New-Object System.Drawing.Point(12, 32)

    $pnlHeader.Controls.Add($lblZip)
    $pnlHeader.Controls.Add($lblInfo)

    # --- Toolbar panel (Folder filter + Quick selection buttons) ---
    $pnlToolbar = New-Object System.Windows.Forms.Panel
    $pnlToolbar.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlToolbar.Height = 42
    $pnlToolbar.Padding = New-Object System.Windows.Forms.Padding(12, 6, 12, 6)

    $lblFolder = New-Object System.Windows.Forms.Label
    $lblFolder.Text = '対象フォルダ:'
    $lblFolder.AutoSize = $true
    $lblFolder.Location = New-Object System.Drawing.Point(12, 11)

    $cmbFolder = New-Object System.Windows.Forms.ComboBox
    $cmbFolder.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbFolder.Location = New-Object System.Drawing.Point(100, 7)
    $cmbFolder.Width = 340
    $cmbFolder.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left)

    $folderFilterKeys = New-Object 'System.Collections.Generic.List[string]'
    if ((Get-ZipSafeCount $groups) -gt 1) {
        [void]$cmbFolder.Items.Add(('すべてのフォルダ ({0} 件)' -f (Get-ZipSafeCount $groups)))
        $folderFilterKeys.Add('__ALL__')
    }
    foreach ($g in $groups) {
        [void]$cmbFolder.Items.Add(('{0}  (HPROF:{1}, Histogram:{2})' -f $g.DisplayFolder, $g.HprofCount, $g.HistogramCount))
        $folderFilterKeys.Add($g.BaseDir)
    }

    $btnSelectAll = New-Object System.Windows.Forms.Button
    $btnSelectAll.Text = 'すべて選択'
    $btnSelectAll.Size = New-Object System.Drawing.Size(92, 27)
    $btnSelectAll.Location = New-Object System.Drawing.Point(454, 6)

    $btnClearAll = New-Object System.Windows.Forms.Button
    $btnClearAll.Text = 'すべて解除'
    $btnClearAll.Size = New-Object System.Drawing.Size(92, 27)
    $btnClearAll.Location = New-Object System.Drawing.Point(552, 6)

    $btnHprofOnly = New-Object System.Windows.Forms.Button
    $btnHprofOnly.Text = 'HPROF のみ'
    $btnHprofOnly.Size = New-Object System.Drawing.Size(102, 27)
    $btnHprofOnly.Location = New-Object System.Drawing.Point(650, 6)

    $btnHistoOnly = New-Object System.Windows.Forms.Button
    $btnHistoOnly.Text = 'Histogram のみ'
    $btnHistoOnly.Size = New-Object System.Drawing.Size(116, 27)
    $btnHistoOnly.Location = New-Object System.Drawing.Point(758, 6)

    $pnlToolbar.Controls.AddRange(@($lblFolder, $cmbFolder, $btnSelectAll, $btnClearAll, $btnHprofOnly, $btnHistoOnly))

    # --- Main ListView (grouped by anchor folder, with checkboxes) ---
    $pnlList = New-Object System.Windows.Forms.Panel
    $pnlList.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlList.Padding = New-Object System.Windows.Forms.Padding(12, 4, 12, 4)

    $listView = New-Object System.Windows.Forms.ListView
    $listView.Dock = [System.Windows.Forms.DockStyle]::Fill
    $listView.View = [System.Windows.Forms.View]::Details
    $listView.CheckBoxes = $true
    $listView.FullRowSelect = $true
    $listView.GridLines = $true
    $listView.ShowGroups = $true
    $listView.HideSelection = $false

    [void]$listView.Columns.Add('ファイル名', 400)
    [void]$listView.Columns.Add('フェーズ', 72)
    [void]$listView.Columns.Add('種別', 96)
    [void]$listView.Columns.Add('タイムスタンプ', 142)
    $colSize = $listView.Columns.Add('サイズ', 92)
    $colSize.TextAlign = [System.Windows.Forms.HorizontalAlignment]::Right
    [void]$listView.Columns.Add('ZIP 内パス', 220)

    $pnlList.Controls.Add($listView)

    # --- Bottom panel (Selection summary + OK/Cancel) ---
    $pnlBottom = New-Object System.Windows.Forms.Panel
    $pnlBottom.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlBottom.Height = 56
    $pnlBottom.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 8)

    $lblSummary = New-Object System.Windows.Forms.Label
    $lblSummary.AutoSize = $false
    $lblSummary.AutoEllipsis = $true
    $lblSummary.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblSummary.UseMnemonic = $false
    $lblSummary.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblSummary.Margin = New-Object System.Windows.Forms.Padding(0, 0, 8, 0)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = '解析開始'
    $btnOk.Size = New-Object System.Drawing.Size(110, 32)
    $btnOk.Anchor = [System.Windows.Forms.AnchorStyles]::None
    $btnOk.Margin = New-Object System.Windows.Forms.Padding(4, 0, 4, 0)
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    # 処理開始ボタンは常時有効にし、目立つ紺色にする。未選択のままクリックされた
    # 場合は、FormClosing の検証で閉じずにサマリー欄の注意表示で知らせる
    # (従来は 0 件選択時にボタンを無効化していた)
    $btnOk.BackColor = [System.Drawing.Color]::FromArgb(31, 78, 121)
    $btnOk.ForeColor = [System.Drawing.Color]::White
    $btnOk.UseVisualStyleBackColor = $false
    $toolTip.SetToolTip($btnOk, 'クリックすると選択内容を検証し、問題がなければ解析を開始します。未選択の場合はダイアログを開いたまま注意を表示します。')

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Size = New-Object System.Drawing.Size(100, 32)
    $btnCancel.Anchor = [System.Windows.Forms.AnchorStyles]::None
    $btnCancel.Margin = New-Object System.Windows.Forms.Padding(4, 0, 0, 0)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

    # ボタンは自動サイズ列に配置する。固定座標 + Anchor(Right) では、パネルが最終幅に広がる前の
    # 幅が基準になり、「解析開始」ボタンが画面外へずれていた。
    $tlpBottom = New-Object System.Windows.Forms.TableLayoutPanel
    $tlpBottom.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlpBottom.ColumnCount = 3
    $tlpBottom.RowCount = 1
    $tlpBottom.Margin = New-Object System.Windows.Forms.Padding(0)
    [void]$tlpBottom.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    [void]$tlpBottom.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$tlpBottom.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)))
    [void]$tlpBottom.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
    $tlpBottom.Controls.Add($lblSummary, 0, 0)
    $tlpBottom.Controls.Add($btnOk, 1, 0)
    $tlpBottom.Controls.Add($btnCancel, 2, 0)
    $pnlBottom.Controls.Add($tlpBottom)
    # Dock 順序: Fill を先に追加し、Top / Bottom を追加すると正しくレイアウトされる
    $form.Controls.Add($pnlList)
    $form.Controls.Add($pnlToolbar)
    $form.Controls.Add($pnlHeader)
    $form.Controls.Add($pnlBottom)

    $form.AcceptButton = $btnOk
    $form.CancelButton = $btnCancel

    # 状態オブジェクトを Form.Tag および各コントロールの Tag に共有
    $state = [PSCustomObject]@{
        DiscoveryResult      = $DiscoveryResult
        Groups               = $groups
        FolderFilterKeys     = $folderFilterKeys.ToArray()
        IsUpdating           = $false
        IsShown              = $false
        ListView             = $listView
        FolderCombo          = $cmbFolder
        SelectAllButton      = $btnSelectAll
        ClearAllButton       = $btnClearAll
        HprofOnlyButton      = $btnHprofOnly
        HistogramOnlyButton  = $btnHistoOnly
        SummaryLabel         = $lblSummary
        OkButton             = $btnOk
        CancelButton         = $btnCancel
        ToolTip              = $toolTip
        UpdateSummary        = $null
        PopulateList         = $null
    }

    $updateSummary = {
        param($st)
        $checked = New-Object 'System.Collections.Generic.List[object]'
        foreach ($lvi in $st.ListView.Items) {
            if ($null -eq $lvi -or $null -eq $lvi.Tag) { continue }
            if ($lvi.Checked) { $checked.Add($lvi) }
        }
        $cnt = Get-ZipSafeCount $checked
        if ($cnt -eq 0) {
            $st.SummaryLabel.Text = '解析対象を 1 件以上選択してください'
            $st.SummaryLabel.ForeColor = [System.Drawing.Color]::Firebrick
            # 「解析開始」ボタンは常時有効に保つ (クリック時に FormClosing で検証する)
            return
        }

        $bCnt = 0
        $dCnt = 0
        $aCnt = 0
        $uCnt = 0
        $hCnt = 0
        $tCnt = 0
        $totalBytes = [long]0
        $folderSet = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

        foreach ($lvi in $checked) {
            $it = $lvi.Tag
            switch ($it.Phase) {
                'Before' { $bCnt++ }
                'During' { $dCnt++ }
                'After'  { $aCnt++ }
                default  { $uCnt++ }
            }
            if ($it.SourceType -eq 'HPROF') { $hCnt++ } else { $tCnt++ }
            $totalBytes += [long]$it.UncompressedBytes
            [void]$folderSet.Add($it.BaseDir)
        }

        $sizeText = Format-ZipByteSize -Bytes $totalBytes
        $phaseParts = New-Object System.Collections.Generic.List[string]
        $phaseParts.Add(('Before: {0}' -f $bCnt))
        if ($dCnt -gt 0) { $phaseParts.Add(('During: {0}' -f $dCnt)) }
        $phaseParts.Add(('After: {0}' -f $aCnt))
        if ($uCnt -gt 0) { $phaseParts.Add(('Unknown: {0}' -f $uCnt)) }
        $msg = '選択中: {0} 件 ({1} | HPROF: {2}, Histogram: {3} | 展開サイズ: {4})' -f $cnt, ($phaseParts -join ' / '), $hCnt, $tCnt, $sizeText
        if ((Get-ZipSafeCount $folderSet) -gt 1) {
            if ($cnt -eq 2) {
                $msg += '  ※ 2 件のペア比較としてフォルダをまたいで解析します (古い方が Before、新しい方が After として扱われます)。'
                $st.SummaryLabel.ForeColor = [System.Drawing.Color]::FromArgb(31, 78, 121)
            }
            else {
                $msg += '  ※ 複数フォルダをまたいだ解析はできません。1フォルダを選択してください (2 件だけの選択時はペア比較としてフォルダをまたげます)。'
                $st.SummaryLabel.ForeColor = [System.Drawing.Color]::DarkOrange
            }
        }
        else {
            $st.SummaryLabel.ForeColor = [System.Drawing.Color]::FromArgb(31, 78, 121)
        }
        $st.SummaryLabel.Text = $msg
        $st.OkButton.Enabled = $true
    }

    $populateList = {
        param($st, [string]$FilterKey, [string]$DefaultCheckedBaseDir)
        $st.IsUpdating = $true
        $st.ListView.BeginUpdate()
        try {
            $st.ListView.Items.Clear()
            $st.ListView.Groups.Clear()

            foreach ($g in $st.Groups) {
                if ($FilterKey -ne '__ALL__' -and (-not $g.BaseDir.Equals($FilterKey, [System.StringComparison]::OrdinalIgnoreCase))) {
                    continue
                }
                $hdr = 'フォルダ: {0}   (HPROF: {1} 件, Histogram: {2} 件)' -f $g.DisplayFolder, $g.HprofCount, $g.HistogramCount
                $lvGroup = New-Object System.Windows.Forms.ListViewGroup($g.BaseDir, $hdr)
                [void]$st.ListView.Groups.Add($lvGroup)

                $shouldCheckGroup = ($FilterKey -ne '__ALL__') -or ($null -ne $DefaultCheckedBaseDir -and $g.BaseDir.Equals($DefaultCheckedBaseDir, [System.StringComparison]::OrdinalIgnoreCase))

                foreach ($it in $g.Items) {
                    $lvi = New-Object System.Windows.Forms.ListViewItem($it.FileName)
                    [void]$lvi.SubItems.Add($it.Phase)
                    [void]$lvi.SubItems.Add($(if ($it.SourceType -eq 'HPROF') { 'HPROF' } else { 'Histogram' }))
                    $tsDisplay = if ($null -ne $it.TimestampUtc) { ([DateTime]$it.TimestampUtc).ToString('yyyy-MM-dd HH:mm:ss') } else { $it.TimestampRaw }
                    [void]$lvi.SubItems.Add($tsDisplay)
                    [void]$lvi.SubItems.Add((Format-ZipByteSize -Bytes $it.UncompressedBytes))
                    [void]$lvi.SubItems.Add($it.NormalizedEntryPath)
                    $lvi.Group = $lvGroup
                    $lvi.Tag = $it
                    $lvi.Checked = $shouldCheckGroup
                    [void]$st.ListView.Items.Add($lvi)
                }
            }
        }
        finally {
            $st.ListView.EndUpdate()
            $st.IsUpdating = $false
        }
        & $st.UpdateSummary $st
    }

    $state.UpdateSummary = $updateSummary
    $state.PopulateList = $populateList
    $form.Tag = $state
    $listView.Tag = $state
    $cmbFolder.Tag = $state
    $btnSelectAll.Tag = $state
    $btnClearAll.Tag = $state
    $btnHprofOnly.Tag = $state
    $btnHistoOnly.Tag = $state

    # イベントハンドラ (.Tag 経由で状態参照するため PS 5.1 で安全に動作)
    $listView.Add_ItemChecked({
        param($sender, $e)
        $st = $sender.Tag
        if ((-not $st.IsUpdating) -and $st.IsShown) {
            & $st.UpdateSummary $st
        }
    })

    $cmbFolder.Add_SelectedIndexChanged({
        param($sender, $e)
        $st = $sender.Tag
        if ($st.IsUpdating) { return }
        $idx = $sender.SelectedIndex
        if ($idx -lt 0 -or $idx -ge (Get-ZipSafeCount $st.FolderFilterKeys)) { return }
        $key = @($st.FolderFilterKeys)[$idx]
        $defBase = if ((Get-ZipSafeCount $st.Groups) -gt 0) { @($st.Groups)[0].BaseDir } else { '' }
        & $st.PopulateList $st $key $defBase
    })

    $btnSelectAll.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $st.IsUpdating = $true
        try {
            foreach ($lvi in $st.ListView.Items) {
                if ($null -ne $lvi) { $lvi.Checked = $true }
            }
        }
        finally { $st.IsUpdating = $false }
        & $st.UpdateSummary $st
    })

    $btnClearAll.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $st.IsUpdating = $true
        try {
            foreach ($lvi in $st.ListView.Items) {
                if ($null -ne $lvi) { $lvi.Checked = $false }
            }
        }
        finally { $st.IsUpdating = $false }
        & $st.UpdateSummary $st
    })

    $selectBySourceType = {
        param($st, [string]$TargetSourceType)
        # すでに単一フォルダの項目だけが選択されている場合、そのフォルダ内だけで種別を絞り込む
        $checkedDirs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($lvi in $st.ListView.Items) {
            if ($null -eq $lvi -or $null -eq $lvi.Tag) { continue }
            if ($lvi.Checked) { [void]$checkedDirs.Add($lvi.Tag.BaseDir) }
        }
        $scopeDir = $null
        if ((Get-ZipSafeCount $checkedDirs) -eq 1) {
            foreach ($d in $checkedDirs) { $scopeDir = $d }
            $hasTargetInScope = $false
            foreach ($lvi in $st.ListView.Items) {
                if ($null -eq $lvi -or $null -eq $lvi.Tag) { continue }
                if ($lvi.Tag.BaseDir.Equals($scopeDir, [System.StringComparison]::OrdinalIgnoreCase) -and $lvi.Tag.SourceType -eq $TargetSourceType) {
                    $hasTargetInScope = $true
                    break
                }
            }
            if (-not $hasTargetInScope) { $scopeDir = $null }
        }

        $st.IsUpdating = $true
        try {
            foreach ($lvi in $st.ListView.Items) {
                if ($null -eq $lvi -or $null -eq $lvi.Tag) { continue }
                $matchType = ($lvi.Tag.SourceType -eq $TargetSourceType)
                if ($null -ne $scopeDir) {
                    $lvi.Checked = ($matchType -and $lvi.Tag.BaseDir.Equals($scopeDir, [System.StringComparison]::OrdinalIgnoreCase))
                }
                else {
                    $lvi.Checked = $matchType
                }
            }
        }
        finally { $st.IsUpdating = $false }
        & $st.UpdateSummary $st
    }
    $state | Add-Member -NotePropertyName 'SelectBySourceType' -NotePropertyValue $selectBySourceType

    $btnHprofOnly.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        & $st.SelectBySourceType $st 'HPROF'
    })

    $btnHistoOnly.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        & $st.SelectBySourceType $st 'HISTOGRAM'
    })

    # 初期表示: すべてのフォルダを表示しつつ、先頭フォルダのファイル群を既定選択
    $state.IsUpdating = $true
    if ((Get-ZipSafeCount $cmbFolder.Items) -gt 0) { $cmbFolder.SelectedIndex = 0 }
    $state.IsUpdating = $false

    $initialFilter = if ((Get-ZipSafeCount $state.FolderFilterKeys) -gt 0) { @($state.FolderFilterKeys)[0] } else { '__ALL__' }
    $firstBase = if ((Get-ZipSafeCount $groups) -gt 0) { $groups[0].BaseDir } else { $null }
    & $populateList $state $initialFilter $firstBase

    $form.Add_Shown({
        param($sender, $e)
        $st = $sender.Tag
        $st.IsShown = $true
        # 最終列 (ZIP 内パス) は残り幅いっぱいに広げ、長いパスが切れないようにする
        try { $colCnt = Get-ZipSafeCount $st.ListView.Columns; if ($colCnt -gt 0) { $st.ListView.Columns[$colCnt - 1].Width = -2 } } catch {}
        & $st.UpdateSummary $st
        $sender.Activate()
        $sender.TopMost = $false
    })

    $form.Add_FormClosing({
        param($sender, $e)
        if ($sender.DialogResult -eq [System.Windows.Forms.DialogResult]::OK) {
            $st = $sender.Tag
            $blocked = (Get-ZipSafeCount $st.ListView.CheckedItems) -eq 0
            if (-not $blocked) {
                try { Assert-ZipSingleCaptureGroup -SelectedTargets @(Get-ZipSelectionFormSelectedItems -Form $sender) }
                catch { $blocked = $true }
            }
            if ($blocked) {
                # Keep the dialog open for an empty or cross-folder selection.
                & $st.UpdateSummary $st
                $sender.DialogResult = [System.Windows.Forms.DialogResult]::None
                $e.Cancel = $true
            }
        }
    })

    return $form
}

function Get-ZipSelectionFormSelectedItems {
    <#
    .SYNOPSIS
        New-ZipTargetSelectionForm で作成したフォームから現在チェックされている解析対象オブジェクト配列を返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Form
    )
    $st = $Form.Tag
    $result = New-Object 'System.Collections.Generic.List[object]'
    foreach ($lvi in $st.ListView.Items) {
        if ($null -eq $lvi -or $null -eq $lvi.Tag) { continue }
        if ($lvi.Checked) {
            $result.Add($lvi.Tag)
        }
    }
    return $result.ToArray()
}

function Show-ZipTargetSelectionDialog {
    <#
    .SYNOPSIS
        解析対象選択ダイアログをモーダル表示し、選択された解析対象オブジェクト配列を返す。
        キャンセル時は $null を返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $DiscoveryResult
    )

    return (Invoke-OnStaThread -ArgumentList @($DiscoveryResult) -ScriptBlock {
        param($Disc)
        $form = New-ZipTargetSelectionForm -DiscoveryResult $Disc
        try {
            $res = $form.ShowDialog()
            if ($res -eq [System.Windows.Forms.DialogResult]::OK) {
                return @(Get-ZipSelectionFormSelectedItems -Form $form)
            }
            return $null
        }
        finally {
            if ($null -ne $form.Tag -and $null -ne $form.Tag.ToolTip) {
                $form.Tag.ToolTip.Dispose()
            }
            $form.Dispose()
        }
    })
}

function Expand-ZipSelectedTargets {
    <#
    .SYNOPSIS
        選択された ZIP エントリのみを一時作業ディレクトリへ安全にストリーミング展開する。
        ZipSlip・MAX_PATH・異なるフォルダ間の同名ファイル衝突を回避し、元のファイル名を維持する。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ZipPath,

        [Parameter(Mandatory = $true)]
        [object[]]$SelectedTargets,

        [string]$DestinationRoot = ''
    )

    $targets = @($SelectedTargets)
    if ((Get-ZipSafeCount $targets) -eq 0) {
        throw '展開する解析対象が選択されていません。'
    }

    $createdRoot = $false
    if ([string]::IsNullOrEmpty($DestinationRoot)) {
        $dirName = 'JavaHeapDumpTool_Zip_{0}_{1}' -f (Get-Date -Format 'yyyyMMdd_HHmmss'), ([Guid]::NewGuid().ToString('N').Substring(0, 8))
        $DestinationRoot = Join-Path ([System.IO.Path]::GetTempPath()) $dirName
    }

    # 展開前の空き容量チェック: 数GB級の hprof を展開し切れずに途中失敗すると原因の
    # 分かりにくい I/O エラーになるため、必要量を確保できない場合は明確な理由で停止する。
    $totalUncompressedBytes = [long]0
    foreach ($t in $targets) {
        $ubProp = $t.PSObject.Properties['UncompressedBytes']
        if ($null -ne $ubProp -and $null -ne $ubProp.Value) { $totalUncompressedBytes += [long]$ubProp.Value }
    }
    if ($totalUncompressedBytes -gt 0) {
        $driveRoot = [System.IO.Path]::GetPathRoot([System.IO.Path]::GetFullPath($DestinationRoot))
        if (-not [string]::IsNullOrEmpty($driveRoot) -and (-not $driveRoot.StartsWith('\\'))) {
            $drive = $null
            try { $drive = New-Object System.IO.DriveInfo($driveRoot) } catch { $drive = $null }
            if ($null -ne $drive -and $drive.IsReady -and $drive.AvailableFreeSpace -lt $totalUncompressedBytes) {
                throw ("展開先ドライブ ({0}) の空き容量が不足しています。必要: 約 {1} MB / 空き: 約 {2} MB。不要なファイルを削除するか、TEMP の向き先を変更してください。" -f $driveRoot, [Math]::Ceiling($totalUncompressedBytes / 1MB), [Math]::Floor($drive.AvailableFreeSpace / 1MB))
            }
        }
    }

    if (-not (Test-Path -LiteralPath $DestinationRoot)) {
        New-Item -ItemType Directory -Path $DestinationRoot -Force | Out-Null
        $createdRoot = $true
    }
    $destRootFull = [System.IO.Path]::GetFullPath($DestinationRoot).TrimEnd('\', '/')
    $destRootPrefix = $destRootFull + [System.IO.Path]::DirectorySeparatorChar

    $zip = $null
    $extracted = New-Object 'System.Collections.Generic.List[object]'
    $beforeFiles = New-Object 'System.Collections.Generic.List[string]'
    $duringFiles = New-Object 'System.Collections.Generic.List[string]'
    $afterFiles = New-Object 'System.Collections.Generic.List[string]'

    try {
        $zip = Open-ZipArchiveForRead -ZipPath $ZipPath
        # エントリを FullName でインデックス化 (重複名がある場合は最初のエントリを保持)
        $entryMap = New-Object 'System.Collections.Generic.Dictionary[string, System.IO.Compression.ZipArchiveEntry]' ([System.StringComparer]::Ordinal)
        foreach ($e in $zip.Entries) {
            if (-not $entryMap.ContainsKey($e.FullName)) {
                $entryMap[$e.FullName] = $e
            }
        }

        $invalidChars = [System.IO.Path]::GetInvalidFileNameChars()
        $idx = 0
        foreach ($t in $targets) {
            $idx++
            $chainProp = $t.PSObject.Properties['NestedZipChain']
            $nestedChain = if ($null -ne $chainProp -and $null -ne $chainProp.Value) { @($chainProp.Value) } else { @() }

            $safeName = [System.IO.Path]::GetFileName([string]$t.FileName)
            if ([string]::IsNullOrEmpty($safeName) -or $safeName -eq '.' -or $safeName -eq '..' -or $safeName.IndexOfAny($invalidChars) -ge 0) {
                throw ("不正なファイル名のため展開を中止しました: {0}" -f $t.EntryFullName)
            }

            $itemDir = Join-Path $destRootFull ('{0:D3}' -f $idx)
            New-Item -ItemType Directory -Path $itemDir -Force | Out-Null
            $outPath = [System.IO.Path]::GetFullPath((Join-Path $itemDir $safeName))
            if (-not $outPath.StartsWith($destRootPrefix, [System.StringComparison]::OrdinalIgnoreCase)) {
                throw ("展開先パスが作業ディレクトリ外を指しているため中止しました: {0}" -f $t.EntryFullName)
            }

            $openedNested = New-Object 'System.Collections.Generic.List[object]'
            try {
                $entry = $null
                if ((Get-ZipSafeCount $nestedChain) -eq 0) {
                    if (-not $entryMap.ContainsKey($t.EntryFullName)) {
                        throw ("ZIP 内にエントリが見つかりません: {0}" -f $t.EntryFullName)
                    }
                    $entry = $entryMap[$t.EntryFullName]
                }
                else {
                    $curZip = $zip
                    foreach ($zName in $nestedChain) {
                        $zEntry = $null
                        foreach ($cand in $curZip.Entries) {
                            if ($cand.FullName -ceq $zName) { $zEntry = $cand; break }
                        }
                        if ($null -eq $zEntry) {
                            throw ("入れ子 ZIP エントリが見つかりません: {0}" -f $zName)
                        }
                        $opened = Open-NestedZipForRead -Entry $zEntry
                        if ($null -eq $opened -or $null -eq $opened.Zip) {
                            throw ("入れ子 ZIP を開けませんでした: {0}" -f $zName)
                        }
                        $openedNested.Add($opened)
                        $curZip = $opened.Zip
                    }
                    foreach ($cand in $curZip.Entries) {
                        if ($cand.FullName -ceq $t.EntryFullName) { $entry = $cand; break }
                    }
                    if ($null -eq $entry) {
                        throw ("入れ子 ZIP 内にエントリが見つかりません: {0}" -f $t.EntryFullName)
                    }
                }

                $inStream = $entry.Open()
                try {
                    $outStream = New-Object System.IO.FileStream($outPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None, 1048576)
                    try {
                        $inStream.CopyTo($outStream, 1048576)
                    }
                    finally {
                        $outStream.Dispose()
                    }
                }
                finally {
                    $inStream.Dispose()
                }
            }
            finally {
                for ($oi = (Get-ZipSafeCount $openedNested) - 1; $oi -ge 0; $oi--) {
                    $o = $openedNested[$oi]
                    if ($null -ne $o.Zip) { try { $o.Zip.Dispose() } catch {} }
                    if (-not [string]::IsNullOrEmpty($o.TempPath) -and (Test-Path -LiteralPath $o.TempPath)) {
                        Remove-Item -LiteralPath $o.TempPath -Force -ErrorAction SilentlyContinue
                    }
                }
            }

            if ($null -ne $t.TimestampUtc) {
                try { [System.IO.File]::SetLastWriteTimeUtc($outPath, [DateTime]$t.TimestampUtc) } catch {}
            }

            $extracted.Add([PSCustomObject]@{
                FilePath      = $outPath
                FileName      = $safeName
                Phase         = $t.Phase
                SourceType    = $t.SourceType
                BaseDir       = $t.BaseDir
                EntryFullName = $t.EntryFullName
            })

            if ($t.Phase -eq 'Before') {
                $beforeFiles.Add($outPath)
            }
            elseif ($t.Phase -eq 'During') {
                $duringFiles.Add($outPath)
            }
            else {
                $afterFiles.Add($outPath)
            }
        }

        return [PSCustomObject]@{
            TempRoot       = $destRootFull
            ExtractedFiles = $extracted.ToArray()
            BeforeFiles    = $beforeFiles.ToArray()
            DuringFiles    = $duringFiles.ToArray()
            AfterFiles     = $afterFiles.ToArray()
        }
    }
    catch {
        if ($createdRoot -and (Test-Path -LiteralPath $destRootFull)) {
            Remove-Item -LiteralPath $destRootFull -Recurse -Force -ErrorAction SilentlyContinue
        }
        throw
    }
    finally {
        if ($null -ne $zip) { $zip.Dispose() }
    }
}

Export-ModuleMember -Function `
    Resolve-ZipHeapDumpFileName, `
    Find-ZipHeapDumpTargets, `
    Assert-ZipSingleCaptureGroup, Get-DefaultZipSelectedItems, `
    Show-ZipFileOpenDialog, `
    New-ZipTargetSelectionForm, `
    Get-ZipSelectionFormSelectedItems, `
    Show-ZipTargetSelectionDialog, `
    Expand-ZipSelectedTargets
