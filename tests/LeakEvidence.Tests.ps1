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
$stream = $afterStream.HprofDetail
$stream.ClassLoaders.Add((New-Object JavaHeapDumpTool.ClassLoaderDiagnostic))
$stream.LayerSummaries.Add((New-Object JavaHeapDumpTool.LayerSummary))
$stream.PackageSummaries.Add((New-Object JavaHeapDumpTool.PackageSummary))
$stream.StaticHolders.Add((New-Object JavaHeapDumpTool.StaticHolderDiagnostic))
$stream.ThreadLocals.Add((New-Object JavaHeapDumpTool.ThreadLocalDiagnostic))
$stream.JBossDiagnostics.Add((New-Object JavaHeapDumpTool.JBossResourceDiagnostic))
$streamFile = Join-Path ([IO.Path]::GetTempPath()) ('heap-stream-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($r, $streamFile, 'Meiryo UI', $false)
    $archive = [IO.Compression.ZipFile]::OpenRead($streamFile)
    try {
        $cells = @{ 5 = 'I6','J6','F10','G14'; 6 = 'H6','I6','J6'; 7 = 'G6','F10' }
        foreach ($num in 4..7) {
            $reader = New-Object IO.StreamReader($archive.GetEntry("xl/worksheets/sheet$num.xml").Open())
            try { [xml]$sheet = $reader.ReadToEnd() } finally { $reader.Dispose() }
            if ($num -eq 4) {
                Assert-Case ($sheet.DocumentElement.InnerText -match '到達可能性.*未計測' -and $sheet.DocumentElement.InnerText -notmatch '0.00 MB') 'Streaming does not claim all objects are reachable'
                continue
            }
            foreach ($cell in $cells[$num]) {
                $value = $sheet.SelectSingleNode("//*[local-name()='c' and @r='$cell']")
                Assert-Case ($null -ne $value -and $value.InnerText -eq 'N/A') "Streaming sheet $num $cell is unmeasured"
            }
        }
    } finally { $archive.Dispose() }
} finally { [IO.File]::Delete($streamFile) }

$r = Invoke-TestCompare @($before)
Assert-Case ($null -ne $r.PrimaryHprof -and $r.ComparisonMode -eq 'SINGLE') 'Single-dump postmortem still works'

# --- Leak score: credited classes and the per-rule breakdown ---
function New-ScoreSnapshot([string]$Phase, [int]$Order, [hashtable]$Bytes, [hashtable]$Retained, [long]$Heap, [string[]]$NoStat = @()) {
    $s = New-Object JavaHeapDumpTool.SnapshotData
    $s.Phase = $Phase
    $s.SequenceOrder = $Order
    $s.SourceType = 'HPROF'
    $s.FileName = "score-$Phase-$Order.hprof"
    $s.TotalBytes = $Heap
    $h = New-Object JavaHeapDumpTool.HprofAnalysisResult
    $h.FileName = $s.FileName
    $h.Phase = $Phase
    $h.AnalysisModeUsed = 'Full-Graph'
    $h.TotalShallowBytes = $Heap
    $h.ReachableShallowBytes = $Heap
    foreach ($name in $Bytes.Keys) {
        $e = New-Object JavaHeapDumpTool.HistogramEntry
        $e.ClassName = $name
        $e.Layer = $(if ($name -like 'app.*') { 'APP' } else { 'JDK' })
        $e.Instances = 1
        $e.Bytes = [long]$Bytes[$name]
        $s.Classes.Add($name, $e)
        if ($NoStat -contains $name) { continue }
        $cs = New-Object JavaHeapDumpTool.HprofClassStat
        $cs.ClassName = $name
        $cs.Layer = $e.Layer
        $cs.RetainedBytes = $(if ($Retained.ContainsKey($name)) { [long]$Retained[$name] } else { 0 })
        $h.ClassStats.Add($cs)
    }
    $s.HprofDetail = $h
    return $s
}
function Get-ScoreRow($Report, [string]$Name) { return @($Report.TimeSeriesRows | Where-Object { $_.ClassName -eq $Name })[0] }

# A large class can disappear before the second measurement. It must not drop out of the top N.
$background = @{}
foreach ($i in 1..50) { $background["java.test.Fixed$i"] = 1024 }
$initial = $background.Clone()
$initial['java.test.Released'] = 1MB
$series = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
$series.Add((New-ScoreSnapshot Before 1 $initial @{} (1MB + 50KB)))
$series.Add((New-ScoreSnapshot During 2 $background @{} 50KB))
$series.Add((New-ScoreSnapshot After 3 $background @{} 50KB))
$limited = New-Object JavaHeapDumpTool.ScoringOptions
$limited.TopHistogramClasses = 50
$largest = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($series, $limited).TimeSeriesRows[0]
Assert-Case ($largest.ClassName -eq 'java.test.Released' -and $largest.DeltaBeforeToDuringBytes -eq -1MB -and
    $largest.DeltaDuringToAfterBytes -eq 0 -and $largest.PackagePrefix -eq 'java.test') 'Before-only footprint participates in the three-point ranking'

function Test-BreakdownMatchesScore($Report) {
    foreach ($row in $Report.TimeSeriesRows) {
        $b = $row.ScoreBreakdown
        $sum = $b.GrowthPoints + $b.RetentionPatternPoints + $b.MonotonicityPoints + $b.NoGrowthAppRetainedPoints +
            $b.RetainedSharePoints + $b.ContainerGrowthPoints + $b.HeapSharePoints + $b.StaticHolderPoints +
            $b.ThreadLocalPoints + $b.CollectionOwnerPoints + $b.AppPoints
        if ($b.Total -ne $sum -or $b.Score -ne [Math]::Max(0, [Math]::Min(100, $sum)) -or $row.LeakScore -ne $b.Score) { return $false }
    }
    return $true
}
function Get-BarChartSeriesCount([string]$Xlsx) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $z = [IO.Compression.ZipFile]::OpenRead($Xlsx)
    try {
        foreach ($entry in $z.Entries) {
            if ($entry.FullName -notlike 'xl/charts/*.xml') { continue }
            $rd = New-Object IO.StreamReader($entry.Open())
            try { $xml = $rd.ReadToEnd() } finally { $rd.Dispose() }
            if ($xml -like '*<c:barChart>*') { return ([regex]::Matches($xml, '<c:ser>')).Count }
        }
    } finally { $z.Dispose() }
    return -1
}

$smallBefore = New-ScoreSnapshot Before 1 @{ 'app.Cache' = 16 } @{} 16
$smallAfter = New-ScoreSnapshot After 2 @{ 'app.Cache' = 32 } @{} 32
foreach ($snap in $smallBefore, $smallAfter) {
    $snap.Classes['app.Cache'].Layer = 'APP_CANDIDATE'
    $snap.HprofDetail.ClassStats[0].Layer = 'APP_CANDIDATE'
}
$small = Invoke-TestCompare @($smallBefore, $smallAfter)
Assert-Case ($small.Findings[0].Category -match '推定' -and $small.Findings[0].Category -notmatch 'WAR') 'An inferred application class is not a confirmed WAR'
Assert-Case ($small.Findings[0].EvidenceSummary.Contains('+16 バイト') -and $small.LeakSuspects[0].Diagnosis.Contains(' 16 バイト増えました')) 'Small nonzero growth is not displayed as 0.00 MB'

# The next step must be possible with the input: no holder and no path without a graph.
$nextSteps = @{}
foreach ($kind in 'Full-Graph', 'Streaming', 'HISTOGRAM') {
    $one = New-ScoreSnapshot After 1 @{ 'app.Cache' = 60MB } @{ 'app.Cache' = 60MB } 100MB
    if ($kind -eq 'HISTOGRAM') { $one.SourceType = $kind; $one.HprofDetail = $null } else { $one.HprofDetail.AnalysisModeUsed = $kind }
    $nextSteps[$kind] = (Invoke-TestCompare @($one)).Findings[0].RecommendedAction
}
Assert-Case ($nextSteps['Full-Graph'] -like '対策は特定できていません。シート 02 の*' -and $nextSteps['Streaming'] -like '対策は特定できていません。Full または Pruned モードで*' -and
    $nextSteps['HISTOGRAM'] -like '対策は特定できていません。試験後（After）の HPROF を加えて*') 'The next step for a suspect class fits the input'

# One file is one end of the test. Its value must not appear as a measurement of the other end.
foreach ($case in @(@{ Phase = 'After'; Own = 'I'; Other = 'G' }, @{ Phase = 'Before'; Own = 'G'; Other = 'I' })) {
    $oneFile = Join-Path ([IO.Path]::GetTempPath()) ('heap-one-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
    try {
        $oneReport = Invoke-TestCompare @(New-ScoreSnapshot $case.Phase 1 @{ 'app.Cache' = 60MB } @{ 'app.Cache' = 60MB } 100MB)
        Assert-Case ([JavaHeapDumpTool.ReportText]::TimeSeriesSubtitle($oneReport) -like '入力が単一時点のため*') "A single $($case.Phase) file is not called a pair of different inputs"
        [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($oneReport, $oneFile, 'Meiryo UI', $true)
        $archive = [IO.Compression.ZipFile]::OpenRead($oneFile)
        try {
            $values = @{}
            foreach ($part in 'worksheets/sheet1', 'worksheets/sheet2', 'charts/chart1') {
                $reader = New-Object IO.StreamReader($archive.GetEntry("xl/$part.xml").Open())
                try { [xml]$values[$part] = $reader.ReadToEnd() } finally { $reader.Dispose() }
            }
        } finally { $archive.Dispose() }
        $top = $values['worksheets/sheet1'].SelectSingleNode("//*[local-name()='c' and starts-with(@r, 'A') and .='Cache']").GetAttribute('r').Substring(1)
        $read = { param($Sheet, $Cell) $values["worksheets/$Sheet"].SelectSingleNode("//*[local-name()='c' and @r='$Cell']").InnerText }
        Assert-Case ((& $read sheet1 ($case.Own + $top)) -eq '60' -and (& $read sheet1 ($case.Other + $top)) -eq 'N/A' -and
            (& $read sheet2 ($case.Own + '5')) -eq '60' -and (& $read sheet2 ($case.Other + '5')) -eq 'N/A' -and
            $values['charts/chart1'].DocumentElement.InnerText.Contains('!$' + $case.Own + '$' + $top)) "A single $($case.Phase) file fills the $($case.Phase) column only, and the chart uses it"
    } finally { [IO.File]::Delete($oneFile) }
}

$sb = New-ScoreSnapshot Before 1 @{ 'app.Owner' = 32; 'byte[]' = 10MB; 'app.TlKey' = 16; 'app.TlValue' = 16; 'app.Holder' = 32 } @{ 'app.Holder' = 10MB } 100MB
$sa = New-ScoreSnapshot After 2 @{ 'app.Owner' = 64; 'byte[]' = 20MB; 'app.TlKey' = 32; 'app.TlValue' = 48; 'app.Holder' = 32; 'app.HistogramOnly' = 5MB } @{ 'app.Holder' = 10MB } 100MB @('app.HistogramOnly')
foreach ($pair in @(@('app.Owner', 'byte[]'), @('app.Holder', 'java.util.HashMap'))) {
    $sh = New-Object JavaHeapDumpTool.StaticHolderDiagnostic
    $sh.OwnerClassName = $pair[0]
    $sh.TargetClassName = $pair[1]
    $sa.HprofDetail.StaticHolders.Add($sh)
}
$tl = New-Object JavaHeapDumpTool.ThreadLocalDiagnostic
$tl.ThreadLocalKeyClass = 'app.TlKey'
$tl.ValueClassName = 'app.TlValue'
$sa.HprofDetail.ThreadLocals.Add($tl)
$rs = Invoke-TestCompare @($sb, $sa)
Assert-Case ((Get-ScoreRow $rs 'byte[]').ScoreBreakdown.StaticHolderPoints -eq 0 -and (Get-ScoreRow $rs 'app.Owner').ScoreBreakdown.StaticHolderPoints -eq 8) 'Static points go to the owner class with growth, not to the byte[] it references'
Assert-Case ((Get-ScoreRow $rs 'app.TlKey').ScoreBreakdown.ThreadLocalPoints -eq 0 -and (Get-ScoreRow $rs 'app.TlValue').ScoreBreakdown.ThreadLocalPoints -eq 10) 'ThreadLocal points go to the value class with growth, not to the key class'
$holder = (Get-ScoreRow $rs 'app.Holder').ScoreBreakdown
Assert-Case ($holder.GrowthPoints -eq 0 -and $holder.RetainedSharePoints -eq 13 -and $holder.StaticHolderPoints -eq 8 -and $holder.AppPoints -eq 10 -and $holder.Score -eq 31) 'A holder without net growth keeps the retained, static owner and WAR/APP points of the README table'
Assert-Case (Test-BreakdownMatchesScore $rs) 'Each breakdown adds up to its score (two snapshots)'
$pairXlsx = Join-Path ([IO.Path]::GetTempPath()) ('heap-score-pair-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
try {
    [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($rs, $pairXlsx, 'Meiryo UI', $true)
    Assert-Case (-not [JavaHeapDumpTool.ReportText]::TopSuspectChartHasRetained($rs) -and (Get-BarChartSeriesCount $pairXlsx) -eq 1) 'TOP10 chart has no Retained series when a row lacks Retained (N/A is not drawn as 0)'
} finally { if (Test-Path -LiteralPath $pairXlsx) { Remove-Item -LiteralPath $pairXlsx -Force } }

$b3 = New-ScoreSnapshot Before 1 @{ 'app.Leak' = 1MB; 'java.util.Transient' = 1MB } @{} 200MB
$d3 = New-ScoreSnapshot During 2 @{ 'app.Leak' = 50MB; 'java.util.Transient' = 50MB } @{} 300MB
$a3 = New-ScoreSnapshot After 3 @{ 'app.Leak' = 120MB; 'java.util.Transient' = 2MB } @{ 'app.Leak' = 120MB } 400MB
$sh3 = New-Object JavaHeapDumpTool.StaticHolderDiagnostic
$sh3.OwnerClassName = 'app.Leak'
$sh3.TargetClassName = 'java.util.HashMap'
$a3.HprofDetail.StaticHolders.Add($sh3)
$tl3 = New-Object JavaHeapDumpTool.ThreadLocalDiagnostic
$tl3.ThreadLocalKeyClass = 'java.lang.ThreadLocal'
$tl3.ValueClassName = 'app.Leak'
$a3.HprofDetail.ThreadLocals.Add($tl3)
$cd3 = New-Object JavaHeapDumpTool.CollectionDiagnostic
$cd3.OwnerClassName = 'app.Leak'
$a3.HprofDetail.OversizedCollections.Add($cd3)
$rt = Invoke-TestCompare @($b3, $d3, $a3)
$leak = Get-ScoreRow $rt 'app.Leak'
$transient = Get-ScoreRow $rt 'java.util.Transient'
Assert-Case ($rt.ComparisonMode -eq 'TIME_SERIES' -and $leak.ScoreBreakdown.Total -eq 124 -and $leak.ScoreBreakdown.Score -eq 100 -and $leak.LeakScore -eq 100) 'Breakdown keeps the unclamped total (124) and the score is clamped to 100'
Assert-Case ($transient.ScoreBreakdown.RetentionPatternPoints -eq -22 -and $transient.ScoreBreakdown.Total -eq -10 -and $transient.LeakScore -eq 0) 'Transient-load penalty stays in the breakdown and the score is clamped to 0'
Assert-Case (Test-BreakdownMatchesScore $rt) 'Each breakdown adds up to its score (time series)'
$a3.HprofDetail.ClassSampleHolders['app.Leak'] = 'app.Leak.cache'
$sh3.FieldName = 'cache'
$sh3.Layer = 'APP'
$sh3.RetainedPercent = 6
$dedup = Invoke-TestCompare @($b3, $d3, $a3)
Assert-Case ($dedup.Findings.Count -eq 1 -and $dedup.Findings[0].Severity -eq 'HIGH' -and $dedup.OverallVerdict -eq 'CRITICAL') 'A duplicate target in the findings does not hide a CRITICAL class risk'
$custom = New-Object JavaHeapDumpTool.ScoringOptions
$custom.HighUnreclaimedRatioThreshold = 0.85
$points = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
$points.Add((New-ScoreSnapshot Before 1 @{ 'app.Cache' = 1MB } @{} 10MB))
$points.Add((New-ScoreSnapshot During 2 @{ 'app.Cache' = 5MB } @{} 14MB))
$points.Add((New-ScoreSnapshot After 3 @{ 'app.Cache' = 4MB } @{} 13MB))
$customReport = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($points, $custom)
$customRow = Get-ScoreRow $customReport 'app.Cache'
Assert-Case ($customRow.UnreclaimedRatio -eq 0.75 -and $customRow.ScoreBreakdown.RetentionPatternPoints -eq 11 -and
    $customRow.Diagnosis -notmatch '強いリーク|基準以上' -and $customRow.Diagnosis -match '75.0%') 'class diagnosis respects the configured 85% threshold'
$guide = [JavaHeapDumpTool.ReportText]::GuideRows($customReport)
Assert-Case (-not $customReport.IsTotalUnreclaimedHigh -and $guide[2,2] -match '85%') 'summary and guide use the same threshold'
$custom.HighUnreclaimedRatioThreshold = 0.75
$atThreshold = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($points, $custom)
Assert-Case ($atThreshold.IsTotalUnreclaimedHigh -and (Get-ScoreRow $atThreshold 'app.Cache').Diagnosis -match '基準以上') 'highlight at the exact configured threshold'
$seriesXlsx = Join-Path ([IO.Path]::GetTempPath()) ('heap-score-series-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
try {
    [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($rt, $seriesXlsx, 'Meiryo UI', $true)
    Assert-Case ([JavaHeapDumpTool.ReportText]::TopSuspectChartHasRetained($rt) -and (Get-BarChartSeriesCount $seriesXlsx) -eq 2) 'TOP10 chart keeps the Retained series when every row has Retained'
} finally { if (Test-Path -LiteralPath $seriesXlsx) { Remove-Item -LiteralPath $seriesXlsx -Force } }

$work = Join-Path ([IO.Path]::GetTempPath()) ('heap-evidence-test-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
# Paths of Eclipse MAT and Java 8 that are saved on this PC must not take part in the tests.
$previousToolPaths = $env:HEAP_TOOL_PATHS_FILE
$env:HEAP_TOOL_PATHS_FILE = Join-Path $work 'no-tool-paths.json'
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
        @{ Name='malformed count'; Lines=@($header,'1: 1,,0 160 example.Subject','Total 10 160') },
        @{ Name='malformed total'; Lines=@($header,$row,'Total 10 1,60') },
        @{ Name='damaged headerless row'; Lines=@($row,'2: 3 broken example.Other','Total 10 160') },
        @{ Name='damaged first headerless row'; Lines=@('1: 3 broken example.Other','2: 10 160 example.Subject','Total 10 160') },
        @{ Name='repeated header'; Lines=@($header,$row,$header,'Total 10 160') },
        @{ Name='overflow'; Lines=@($header,$row,'2: 1 9223372036854775807 example.Other','Total 10 160') },
        @{ Name='blank class row'; Lines=@($header,$row,'2:','Total 10 160') }
    )) {
        [IO.File]::WriteAllLines($invalid, [string[]]$case.Lines)
        $inputBad = [JavaHeapDumpTool.HistogramParser]::ParseFile($invalid, 'Before', 'b', $null, $null)
        $inputGood = [JavaHeapDumpTool.HistogramParser]::ParseFile($valid, 'After', 'a', $null, $null)
        $errorText = ''
        try { $null = Invoke-TestCompare @($inputBad,$inputGood) } catch { $errorText = $_.Exception.Message }
        Assert-Case ($inputBad.IsIncompleteHistogram -and -not $inputGood.IsIncompleteHistogram -and $errorText.Contains('before.txt')) ("No misleading comparison for " + $case.Name)
    }
    [IO.File]::WriteAllLines($valid, @('12:30:45 ready','12345:', $header, $row, 'Total 10 160', 'Total time: 1.234 s'))
    $logged = [JavaHeapDumpTool.HistogramParser]::ParseFile($valid, 'After', 'a', $null, $null)
    Assert-Case (-not $logged.IsIncompleteHistogram) 'Ignore timestamp and timing log around a complete histogram'
    [IO.File]::WriteAllLines($invalid, @($header,
        '1: 1,000 16,000 example/Factory$$Lambda$23/0x0000000000abcd12 (app@1)',
        '2: 10 160 example.Factory$$Lambda$23+0x0000000000ef3456',
        '3: 1 16 [Ljava/lang/invoke/LambdaForm$MH/0xaaaa;',
        '4: 1 16 [B (java.base@21)', 'Total 1,012 16,192'))
    $parsed = [JavaHeapDumpTool.HistogramParser]::ParseFile($invalid, 'Before', 'b', $null, $null)
    $lambda = $parsed.Classes['example.Factory$$Lambda$23']
    Assert-Case (-not $parsed.IsIncompleteHistogram -and $parsed.ClassCount -eq 3 -and $lambda.Instances -eq 1010 -and
        $lambda.Bytes -eq 16160 -and $lambda.ModuleName -eq 'app@1' -and $parsed.Classes.ContainsKey('java.lang.invoke.LambdaForm$MH[]')) 'merge hidden classes by logical name, including descriptors and grouped numbers'
    Assert-Case ([JavaHeapDumpTool.ClassClassifier]::FormatJvmClassName('example.Foo$$Lambda$0xabc') -ceq 'example.Foo$$Lambda$' -and
        [JavaHeapDumpTool.ClassClassifier]::FormatJvmClassName('example.Foo$$Lambda+0x123') -ceq 'example.Foo$$Lambda$' -and
        [JavaHeapDumpTool.ClassClassifier]::FormatJvmClassName('example.Foo$Lambda$0xabc') -ceq 'example.Foo$Lambda$0xabc') 'only JVM lambda address variants share a key'
    Assert-Case ([JavaHeapDumpTool.ClassClassifier]::FormatJvmClassName('org/sample/Foo/0xBAD_suffix') -ceq 'org.sample.Foo.0xBAD_suffix') 'keep names without a terminal hexadecimal address'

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
    $env:HEAP_TOOL_PATHS_FILE = $previousToolPaths
    Remove-Item -LiteralPath $work -Recurse -Force
}
