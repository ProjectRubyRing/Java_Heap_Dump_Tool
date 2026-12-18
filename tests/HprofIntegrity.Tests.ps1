#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$core = Join-Path $repo 'src/core'
if (-not ('JavaHeapDumpTool.HprofAnalyzer' -as [type])) {
    if ($PSVersionTable.PSEdition -eq 'Core') {
        Add-Type -Path @(Get-ChildItem -LiteralPath $core -Filter '*.cs' | Select-Object -ExpandProperty FullName) -CompilerOptions '/langversion:5'
    } else {
        Import-Module (Join-Path $repo 'src/powershell/EngineLoader.psm1') -Force
        Initialize-HeapDumpEngine -CoreSourceDir $core
    }
}

function Add-Record([IO.Stream]$Stream, [byte]$Tag, [byte[]]$Body) {
    $Stream.WriteByte($Tag)
    $Stream.Write([byte[]](0,0,0,0,0,0,0,$Body.Length), 0, 8)
    $Stream.Write($Body, 0, $Body.Length)
}

function New-Dump([string]$Case) {
    $mem = [IO.MemoryStream]::new()
    try {
        $header = [Text.Encoding]::ASCII.GetBytes("JAVA PROFILE 1.0.2`0")
        if ($Case -eq 'BadHeader') { $header[0] = 0x5a }
        $mem.Write($header, 0, $header.Length)
        $mem.Write([byte[]](0,0,0,4,0,0,0,0,0,0,0,0), 0, 12)
        # One primitive byte[]: tag, object ID, stack serial, count, type, value.
        [byte[]]$item = 0x23,0,0,0,1,0,0,0,0,0,0,0,1,8,42
        if ($Case -eq 'UnknownAfterObject') { $item += 0x99 }
        if ($Case -eq 'UnknownSubrecord') { $item[0] = 0x99 }
        if ($Case -eq 'Overrun') { $item[12] = 2 }
        if ($Case -eq 'InvalidLength') { $item[9] = 255 }
        if ($Case -eq 'Monolithic') {
            Add-Record $mem 0x0c $item
        } elseif ($Case -ne 'NoHeap') {
            Add-Record $mem 0x1c $item
            if ($Case -eq 'NonzeroEnd') { Add-Record $mem 0x2c ([byte[]](42)) }
            elseif ($Case -ne 'MissingEnd') { Add-Record $mem 0x2c ([byte[]]@()) }
            if ($Case -eq 'TrailingData') { Add-Record $mem 0x77 ([byte[]]@()) }
        }
        return ,($mem.ToArray())
    } finally { $mem.Dispose() }
}

function Compress-Bytes([byte[]]$Bytes) {
    $mem = [IO.MemoryStream]::new()
    try {
        $gz = [IO.Compression.GZipStream]::new($mem, [IO.Compression.CompressionMode]::Compress, $true)
        try { $gz.Write($Bytes, 0, $Bytes.Length) } finally { $gz.Dispose() }
        return ,($mem.ToArray())
    } finally { $mem.Dispose() }
}

$testDir = Join-Path ([IO.Path]::GetTempPath()) ('heap-integrity-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testDir)
$analyzer = [JavaHeapDumpTool.HprofAnalyzer]::new([JavaHeapDumpTool.AnalysisOptions]::new())
$script:passed = 0
function Assert-Case([string]$Name, [byte[]]$Bytes, [bool]$Valid, [bool]$Gzip = $false) {
    $path = Join-Path $testDir ($Name + $(if ($Gzip) { '.hprof.gz' } else { '.hprof' }))
    [IO.File]::WriteAllBytes($path, $Bytes)
    try { $result = $analyzer.Analyze($path, 'After', $Name) } catch {
        if ($Valid -or ($_.Exception.GetBaseException() -isnot [IO.InvalidDataException] -and $_.Exception.GetBaseException() -isnot [IO.EndOfStreamException])) { throw }
        $script:passed++
        return
    }
    if (-not $Valid -or $result.TotalObjects -ne 1) { throw "Unexpected HPROF result: $Name" }
    $script:passed++
}

try {
    $valid = New-Dump 'Segmented'
    Assert-Case 'Complete' $valid $true
    Assert-Case 'Monolithic' (New-Dump 'Monolithic') $true
    foreach ($case in 'MissingEnd','NonzeroEnd','UnknownSubrecord','UnknownAfterObject','Overrun','InvalidLength','TrailingData','NoHeap','BadHeader') {
        Assert-Case $case (New-Dump $case) $false
    }
    Assert-Case 'TruncatedRawRecord' ([byte[]]$valid[0..($valid.Length - 5)]) $false
    $zip = Compress-Bytes $valid
    Assert-Case 'CompleteGzip' $zip $true $true
    Assert-Case 'MissingGzipTrailer' ([byte[]]$zip[0..($zip.Length - 9)]) $false $true
    Assert-Case 'CompleteGzipWithMissingHprofEnd' (Compress-Bytes (New-Dump 'MissingEnd')) $false $true
    $badCrc = [byte[]]$zip.Clone()
    $badCrc[$zip.Length - 8] = $badCrc[$zip.Length - 8] -bxor 1
    Assert-Case 'BadGzipCrc' $badCrc $false $true
    $badSize = [byte[]]$zip.Clone()
    $badSize[$zip.Length - 4] = $badSize[$zip.Length - 4] -bxor 1
    Assert-Case 'BadGzipSize' $badSize $false $true

    # Blocked gzip as produced by HotSpot: only the first member has the marker.
    $head = Compress-Bytes ([byte[]]$valid[0..31])
    $head[3] = $head[3] -bor 16
    $comment = [Text.Encoding]::ASCII.GetBytes("HPROF BLOCKSIZE=32`0")
    $tail = Compress-Bytes ([byte[]]$valid[32..($valid.Length - 1)])
    [byte[]]$multi = $head[0..9] + $comment + $head[10..($head.Length - 1)] + $tail
    if ($PSVersionTable.PSEdition -eq 'Core') {
        Assert-Case 'BlockedGzip' $multi $true $true
    }
    Assert-Case 'MissingBlockedGzipTrailer' ([byte[]]$multi[0..($multi.Length - 9)]) $false $true
    Write-Host "HPROF integrity regressions: $script:passed PASS"
} finally {
    Remove-Item -LiteralPath $testDir -Recurse -Force
}
