#Requires -Version 5.1
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$out = Join-Path ([IO.Path]::GetTempPath()) ('mixed-shallow-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($out)
if ($PSVersionTable.PSEdition -eq 'Core') {
    if (-not ('JavaHeapDumpTool.HprofAnalyzer' -as [type])) {
        Add-Type -Path @((Get-ChildItem (Join-Path $repo 'src/core') -Filter '*.cs').FullName) -CompilerOptions '/langversion:5'
    }
} else {
    Import-Module (Join-Path $repo 'src/powershell/EngineLoader.psm1') -Force
    # Compile in memory: Windows locks a loaded cache DLL until this process exits.
    Initialize-HeapDumpEngine -CoreSourceDir (Join-Path $repo 'src/core')
}
function Assert-Case($Condition, $Message) { if (-not $Condition) { throw $Message } }
function Snap($Phase, $Source, $Order, $Bytes) {
    $s = New-Object JavaHeapDumpTool.SnapshotData
    $s.SourceType=$Source; $s.Phase=$Phase; $s.SequenceOrder=$Order
    $s.TimestampUtc=([datetime]'2026-01-01T00:00:00Z').AddSeconds($Order)
    $s.TotalBytes=$Bytes; $s.WarAppBytes=$Bytes
    $r=New-Object JavaHeapDumpTool.HistogramEntry
    $r.ClassName='fixture.Payload'; $r.Layer='APP'; $r.Instances=10000; $r.Bytes=$Bytes
    $s.Classes.Add($r.ClassName,$r)
    return $s
}
function Report-For($Points) {
    $list=New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
    foreach ($s in $Points) { $list.Add($s) }
    return [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($list, (New-Object JavaHeapDumpTool.ScoringOptions))
}
try {
    $before=Snap 'Before' 'HISTOGRAM' 1 80000000
    $mixedAfter=Snap 'After' 'HPROF' 4 140000000
    $r=Report-For @($before,$mixedAfter)
    Assert-Case ($r.ComparisonMode -eq 'REFERENCE_ONLY' -and -not $r.HasComparableShallow -and $r.NetTotalHeapGrowthBytes -eq 0 -and $r.TimeSeriesRows[0].NetGrowthBytes -eq 0 -and $r.LeakSuspects.Count -eq 0) 'Mixed pair must not create a growth verdict'
    $file=Join-Path $out 'mixed.xlsx'
    [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($r,$file,'Arial',$true)
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip=[IO.Compression.ZipFile]::OpenRead($file)
    try {
        Assert-Case ($null -eq $zip.GetEntry('xl/charts/chart1.xml')) 'Mixed reference sizes must not be connected into a trend chart'
        $reader=New-Object IO.StreamReader($zip.GetEntry('xl/worksheets/sheet1.xml').Open())
        try { $xml=$reader.ReadToEnd() } finally { $reader.Dispose() }
        Assert-Case ($xml -match '<c r="C5"[^>]*>.*?N/A.*?</c>') 'Mixed XLSX summary must say N/A'
    } finally { $zip.Dispose() }

    $sameAfter=Snap 'After' 'HISTOGRAM' 3 85000000
    $mixedDuring=Snap 'During' 'HPROF' 2 500000000
    $r=Report-For @($before,$mixedDuring,$sameAfter)
    Assert-Case ($r.HasComparableShallow -and -not $r.HasTrendMetrics -and -not $r.HasTotalUnreclaimedRatio -and $r.NetTotalHeapGrowthBytes -eq 5000000) 'Exclude a different-source During and retain same-source endpoint difference'
    $sameDuring=Snap 'During' 'HISTOGRAM' 2 100000000
    $r=Report-For @($before,$sameDuring,$sameAfter,$mixedAfter)
    Assert-Case ($r.HasComparableShallow -and $r.HasTrendMetrics -and $r.NetTotalHeapGrowthBytes -eq 5000000 -and [Math]::Abs($r.TotalUnreclaimedRatio - 0.25) -lt 0.00001) 'Recover explicit measured points without mixing model'
    Write-Host 'Mixed-source shallow analysis and XLSX passed'
} finally {
    Remove-Item -LiteralPath $out -Recurse -Force
}
