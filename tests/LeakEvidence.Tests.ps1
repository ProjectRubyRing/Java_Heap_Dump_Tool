#Requires -Version 5.1
# Regression suite for phase-correct HPROF evidence and incomplete histograms.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$coreDir = Join-Path $repo 'src/core'
if ($PSVersionTable.PSEdition -eq 'Core') {
    if ($null -eq ([System.Management.Automation.PSTypeName]'JavaHeapDumpTool.HprofAnalyzer').Type) {
        Add-Type -Path @(Get-ChildItem -LiteralPath $coreDir -Filter '*.cs' | Select-Object -ExpandProperty FullName) -CompilerOptions '/langversion:5'
    }
} else {
    Import-Module (Join-Path $repo 'src/powershell/EngineLoader.psm1') -Force
    Initialize-HeapDumpEngine -CoreSourceDir $coreDir
}

function Assert-Case([bool]$Ok, [string]$Label) {
    if (-not $Ok) { throw "FAIL: $Label" }
    Write-Host "PASS: $Label"
}
function New-EvidenceSnapshot([string]$Phase, [int]$Order, [bool]$Dump, [string]$Mode = 'Full-Graph') {
    $s = New-Object JavaHeapDumpTool.SnapshotData
    $s.Phase = $Phase
    $s.SequenceOrder = $Order
    $s.FileName = "$Phase-$Order.txt"
    $s.SourceType = 'HISTOGRAM'
    $s.TotalBytes = 100MB
    $entry = New-Object JavaHeapDumpTool.HistogramEntry
    $entry.ClassName = 'example.Subject'
    $entry.Layer = 'APP'
    $entry.Instances = 1
    $entry.Bytes = 32
    $s.Classes.Add($entry.ClassName, $entry)
    if ($Dump) {
        $h = New-Object JavaHeapDumpTool.HprofAnalysisResult
        $h.FileName = "$Phase-$Order.hprof"
        $h.Phase = $Phase
        $h.AnalysisModeUsed = $Mode
        $h.TotalShallowBytes = 100MB
        $h.ReachableShallowBytes = 100MB
        $cs = New-Object JavaHeapDumpTool.HprofClassStat
        $cs.ClassName = $entry.ClassName
        $cs.Layer = 'APP'
        $cs.RetainedBytes = $Order * 2MB
        $h.ClassStats.Add($cs)
        $h.ClassSampleGcRootPaths.Add($entry.ClassName, "$Phase-root")
        if ($Phase -eq 'During') {
            $cl = New-Object JavaHeapDumpTool.ClassLoaderDiagnostic
            $cl.IsWarDeployment = $true
            $cl.DuplicateCountForSameModule = 2
            $cl.ModuleName = 'deployment.historical.war'
            $h.ClassLoaders.Add($cl)
        }
        $s.FileName = $h.FileName
        $s.SourceType = 'HPROF'
        $s.HprofDetail = $h
    }
    return $s
}
function Invoke-TestCompare([object[]]$Items) {
    $list = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
    foreach ($item in $Items) { $list.Add($item) }
    return [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($list, $null)
}

$before = New-EvidenceSnapshot Before 1 $true
$during = New-EvidenceSnapshot During 2 $true
$afterText = New-EvidenceSnapshot After 4 $false
$r = Invoke-TestCompare @($before, $during, $afterText)
$entry = @($r.TimeSeriesRows | Where-Object ClassName -eq 'example.Subject')[0]
Assert-Case ($null -eq $r.PrimaryHprof -and -not $r.HasHprof -and $r.Snapshots.Count -eq 3) 'Historical HPROF remains in audit, not the After evidence'
Assert-Case ($r.OverallVerdict -ne 'CRITICAL' -and -not $entry.HasLatestRetained -and -not $entry.HasRetainedDelta -and [string]::IsNullOrEmpty($entry.ShortestPathToGcRoot)) 'Before/During structure cannot escalate the After verdict'
Assert-Case (($r.AnalysisNotes -join ' ') -match 'After.*HPROF') 'Missing After dump is explained'

$afterDump = New-EvidenceSnapshot After 3 $true
$timestamp = [DateTime]::new(2026,12,15,10,0,0,[DateTimeKind]::Utc)
$afterDump.TimestampUtc = $timestamp
$afterDump.HasReliableTimestamp = $true
$afterDump.CaptureGroup = 'same-jvm'
$afterText.TimestampUtc = $timestamp.AddSeconds(10)
$afterText.HasReliableTimestamp = $true
$afterText.CaptureGroup = 'same-jvm'
$r = Invoke-TestCompare @($before, $during, $afterDump, $afterText)
$entry = @($r.TimeSeriesRows | Where-Object ClassName -eq 'example.Subject')[0]
Assert-Case ($r.PrimaryHprof.FileName -eq $afterDump.FileName -and $r.BaselineHprof.FileName -eq $before.FileName) 'An explicit After HPROF is used when a separate After histogram is present'
Assert-Case ($entry.HasLatestRetained -and $entry.HasRetainedDelta -and $entry.RetainedDeltaBytes -eq 4MB -and $entry.ShortestPathToGcRoot -eq 'After-root') 'Both graph endpoints allow a measured retained delta'
$beforeText = New-EvidenceSnapshot Before 1 $false
$r = Invoke-TestCompare @($beforeText, $during, $afterDump)
$entry = @($r.TimeSeriesRows | Where-Object ClassName -eq 'example.Subject')[0]
Assert-Case ($null -eq $r.BaselineHprof -and -not $entry.HasRetainedDelta) 'A During dump is not substituted for a missing Before dump'
$afterStream = New-EvidenceSnapshot After 3 $true 'Streaming'
$r = Invoke-TestCompare @($before, $afterStream)
$entry = @($r.TimeSeriesRows | Where-Object ClassName -eq 'example.Subject')[0]
Assert-Case (-not $entry.HasLatestRetained -and -not $entry.HasRetainedDelta) 'Streaming is not a zero-retained measurement'
$r = Invoke-TestCompare @($before)
Assert-Case ($null -ne $r.PrimaryHprof -and $r.ComparisonMode -eq 'SINGLE') 'Single-dump postmortem still works'

$work = Join-Path ([IO.Path]::GetTempPath()) ('heap-evidence-test-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
try {
    $valid = Join-Path $work 'after.txt'
    $invalid = Join-Path $work 'before.txt'
    $header = 'num  #instances  #bytes  class name (module)'
    $row = '1: 10 160 example.Subject'
    [IO.File]::WriteAllLines($valid, @('12345:', $header, $row, 'Total 10 160'))
    foreach ($case in @(
        @{ Name='missing Total'; Lines=@($header,$row) },
        @{ Name='mismatched Total'; Lines=@($header,$row,'Total 11 176') },
        @{ Name='malformed class row'; Lines=@($header,$row,'2: 3 broken example.Other','Total 10 160') },
        @{ Name='duplicate Total'; Lines=@($header,$row,'Total 10 160','Total 10 160') },
        @{ Name='blank class row'; Lines=@($header,$row,'2:','Total 10 160') }
    )) {
        [IO.File]::WriteAllLines($invalid, [string[]]$case.Lines)
        $inputBad = [JavaHeapDumpTool.HistogramParser]::ParseFile($invalid, 'Before', 'b', $null, $null)
        $inputGood = [JavaHeapDumpTool.HistogramParser]::ParseFile($valid, 'After', 'a', $null, $null)
        $errorText = ''
        try { $null = Invoke-TestCompare @($inputBad,$inputGood) } catch { $errorText = $_.Exception.Message }
        Assert-Case ($inputBad.IsIncompleteHistogram -and -not $inputGood.IsIncompleteHistogram -and $errorText.Contains('before.txt')) ("No misleading comparison for " + $case.Name)
    }
    # The command-line entry point must fail without creating an XLSX or JSON.
    [IO.File]::WriteAllLines($invalid, @($header,$row))
    $outFile = Join-Path $work 'must-not-exist.xlsx'
    $err = ''
    try {
        & (Join-Path $repo 'Analyze-HeapDumps.ps1') -BeforeFiles $invalid -AfterFiles $valid -ExcelEngine OpenXml -OutputPath $outFile -ExportJsonSummary
    } catch { $err = $_.Exception.Message }
    Assert-Case ($err.Contains('before.txt') -and -not (Test-Path -LiteralPath $outFile) -and -not (Test-Path -LiteralPath ([IO.Path]::ChangeExtension($outFile, '.summary.json')))) 'CLI rejects incomplete input before creating reports'
    # End-to-end OpenXML / JSON path using the committed synthetic HPROF builder.
    $fixture = Join-Path $work 'generated'
    & (Join-Path $repo 'scripts/test/Generate-SampleData.ps1') -SyntheticOnly -OutputDir $fixture
    $outFile = Join-Path $work 'hybrid.xlsx'
    & (Join-Path $repo 'Analyze-HeapDumps.ps1') `
        -BeforeFiles (Join-Path $fixture '01_before_histogram.txt') `
        -DuringFiles (Join-Path $fixture '02_during.hprof') `
        -AfterFiles (Join-Path $fixture '03_after_histogram.txt') `
        -ExcelEngine OpenXml -OutputPath $outFile -ExportJsonSummary
    $json = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($outFile, '.summary.json')) -Raw | ConvertFrom-Json
    Assert-Case ($null -eq $json.retentionEvidenceSnapshot -and @($json.topSuspects).Count -gt 0) 'CLI JSON has no stale evidence provenance'
    Assert-Case (@($json.topSuspects | Where-Object { $null -ne $_.LatestRetainedBytes -or $_.ShortestPathToGcRoot }).Count -eq 0) 'CLI JSON marks each unmeasured retained value null and does not emit old root paths'
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($outFile)
    try {
        $reader = New-Object IO.StreamReader($zip.GetEntry('xl/worksheets/sheet2.xml').Open())
        try { [xml]$xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $retainedCell = $xml.SelectSingleNode("//*[local-name()='c' and @r='O6']")
        Assert-Case ($null -ne $retainedCell -and $retainedCell.InnerText -eq 'N/A') 'Ranked XLSX retained-size cell shows N/A'
    } finally { $zip.Dispose() }
} finally {
    Remove-Item -LiteralPath $work -Recurse -Force
}
