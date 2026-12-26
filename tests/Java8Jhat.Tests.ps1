#Requires -Version 5.1
param([string]$Java8Path = '')
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$cli = Join-Path $repo 'Analyze-HeapDumps.ps1'
$mod = Join-Path $repo 'src/powershell'
Import-Module (Join-Path $mod 'EngineLoader.psm1') -Force
$launcher = Import-Module (Join-Path $mod 'LauncherDialog.psm1') -Force -PassThru
$zipMod = Import-Module (Join-Path $mod 'ZipInputDiscovery.psm1') -Force -PassThru
$runner = Import-Module (Join-Path $mod 'Java8JhatRunner.psm1') -Force -PassThru
Initialize-HeapDumpEngine (Join-Path $repo 'src/core')
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Check($ok, $name) {
    if (-not $ok) { throw "FAIL $name" }
    Write-Host "PASS $name"
}

function Read-XlsxXml($file, $part) {
    $zip = [IO.Compression.ZipFile]::OpenRead($file)
    try {
        $reader = New-Object IO.StreamReader($zip.GetEntry($part).Open())
        try { return [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
    } finally { $zip.Dispose() }
}

$root = Join-Path ([IO.Path]::GetTempPath()) ('jhat test ' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($root)
# Paths of Eclipse MAT and Java 8 that are saved on this PC must not take part in the tests.
$previousToolPaths = $env:HEAP_TOOL_PATHS_FILE
$env:HEAP_TOOL_PATHS_FILE = Join-Path $root 'no-tool-paths.json'
try {
    $ext = if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) { '.exe' } else { '' }
    $bin = Join-Path $root 'java 8/bin'
    $exe = Join-Path $bin "java$ext"
    [void][IO.Directory]::CreateDirectory($bin)
    [IO.File]::WriteAllText($exe, '')
    Check ((Resolve-Java8JhatInstallation '').State -eq 'Empty') 'empty path is optional'
    Check ((Resolve-Java8JhatInstallation $exe).State -eq 'Missing') 'JRE without jhat is unavailable'
    $launcherCommand = & $launcher { Invoke-LauncherOnStaThread { (Get-Command New-AnalyzerLauncherForm).Name } }
    $zipCommand = & $zipMod { Invoke-OnStaThread { (Get-Command New-ZipTargetSelectionForm).Name } }
    Check ($launcherCommand -eq 'New-AnalyzerLauncherForm' -and $zipCommand -eq 'New-ZipTargetSelectionForm') 'form builders are available on the GUI thread'
    $preview = Format-AnalyzerCommandPreview @{ Java8Path = $exe }
    Check ($preview.Contains("-Java8Path '$exe'")) 'launcher preview quotes executable paths with spaces'
    foreach ($tool in @('jhat','javac')) { [IO.File]::WriteAllText((Join-Path $bin "$tool$ext"), '') }
    $lib = [IO.Directory]::CreateDirectory((Join-Path $root 'java 8/lib')).FullName
    [IO.File]::WriteAllText((Join-Path $lib 'tools.jar'), '')
    foreach ($path in @($exe, $bin, (Split-Path $bin -Parent), (Join-Path $bin "jhat$ext"))) {
        Check ((Resolve-Java8JhatInstallation $path).Java -eq $exe) "locate sibling binaries without executing them ($path)"
    }

    $tsv = Join-Path $root 'fixture.tsv'
    $s = New-Object JavaHeapDumpTool.SnapshotData
    $s.Phase = 'Before'
    $s.TotalInstances = 3
    [IO.File]::WriteAllText($tsv, "JHAT1|1|1|2~sample.A|2|32|16~sample.a|1|24|24~".Replace('|',[char]9).Replace('~',[char]10))
    $before = [JavaHeapDumpTool.JhatSnapshot]::Read($tsv, $s)
    $s.Phase = 'After'
    $s.TotalInstances = 5
    [IO.File]::WriteAllText($tsv, "JHAT1|2|2|2~sample.A|4|96|48~sample.B|1|20|20~".Replace('|',[char]9).Replace('~',[char]10))
    $after = [JavaHeapDumpTool.JhatSnapshot]::Read($tsv, $s)
    $both = [JavaHeapDumpTool.JhatComparison]::Build($before, $after, 'test', 10)
    $rows = $both.ClassRows
    Check ($rows.GetLength(0) -eq 3 -and $rows[0,4] -eq 2 -and $rows[0,7] -eq 64 -and $rows[0,8] -eq 2 -and $rows[0,10] -eq 48) 'case-sensitive union, numeric deltas, growth fraction and largest object'
    Check ($rows[1,1] -eq '消失' -and $rows[1,8] -eq -1 -and $rows[2,1] -eq '新規出現' -and $rows[2,8] -eq 'N/A') 'disappeared and newly observed classes'
    $single = [JavaHeapDumpTool.JhatComparison]::Build($before, $null, 'test', 1)
    Check ($single.ClassRows.GetLength(0) -eq 1 -and $single.ClassRows[0,7] -eq 'N/A' -and $single.SummaryRows[0,2] -eq 'N/A') 'no invented endpoint for a single dump'
    $s.Phase = 'During'
    $s.TotalInstances = 6
    [IO.File]::WriteAllText($tsv, "JHAT1|3|2|2~sample.A|5|120|24~temporary|1|200|200~".Replace('|',[char]9).Replace('~',[char]10))
    $during = [JavaHeapDumpTool.JhatSnapshot]::Read($tsv, $s)
    $three = [JavaHeapDumpTool.JhatComparison]::BuildSeries($before, $during, $after, 'test', 2)
    $rows = $three.ClassRows
    Check ($three.SummaryRows[0,4] -eq 3 -and $three.SummaryRows[0,5] -eq -1 -and $rows[0,0] -eq 'temporary' -and
        $rows[0,1] -eq '新規出現' -and $rows[0,2] -eq '消失' -and $rows[0,11] -eq 200 -and $rows[0,12] -eq -200 -and
        $rows[0,13] -eq 'N/A' -and $rows[0,14] -eq -1) 'both intervals include a class found only during the run before applying the row limit'
    Check ($rows[1,0] -ceq 'sample.A' -and $rows[1,6] -eq 3 -and $rows[1,7] -eq -1 -and $rows[1,11] -eq 88 -and
        $rows[1,12] -eq -24 -and $rows[1,14] -eq -0.2) 'jhat computes signed size and count changes against the same middle point'
    $s.TotalInstances = 7
    $failed = $false
    try { [JavaHeapDumpTool.JhatSnapshot]::Read($tsv, $s) | Out-Null } catch { $failed = $true }
    Check $failed 'partial jhat output rejected even with valid header and row count'

    # Simulate the native process boundary without requiring Java on test PCs.
    # A usable first dump must never produce a partial comparison on second-dump failure.
    $testReport = [pscustomobject]@{
        ComparisonMode='BEFORE_AFTER'; BeforeSnapshotIndex=0; AfterSnapshotIndex=1
        Snapshots=@()
    }
    foreach ($phase in @('Before','After')) {
        $snap = New-Object JavaHeapDumpTool.SnapshotData
        $snap.FilePath = Join-Path $root "$phase.hprof"
        $snap.FileName = "$phase.hprof"
        $snap.SourceType = 'HPROF'
        $snap.Phase = $phase
        $snap.TotalInstances = 1
        [IO.File]::WriteAllText($snap.FilePath, $phase)
        $testReport.Snapshots += $snap
    }
    foreach ($scenario in @('WrongJava','WrongJhat','AfterFailed','MissingOutput','Independent')) {
        $testReport.ComparisonMode = if ($scenario -eq 'Independent') { 'INDEPENDENT_PAIR' } else { 'BEFORE_AFTER' }
        $trace = @{ Work=''; Dumps=0 }
        $failedRun = & $runner {
            param($path, $report, $scenario, $trace)
            function Invoke-JhatProcess {
                param($File, $Arguments, $WorkDir, $TimeoutSeconds, [switch]$Version)
                $trace.Work = $WorkDir
                if ($Version) {
                    if ($scenario -eq 'WrongJava') { return 'openjdk version "21.0.2"' }
                    if ($File -match 'jhat(\.exe)?$') {
                        if ($scenario -eq 'WrongJhat') { return 'jhat version 2.0 (java version 1.7.0_40)' }
                        return 'jhat version 2.0 (java version 1.8.0_402)'
                    }
                    return 'openjdk version "1.8.0_402"'
                }
                if ($File -match 'javac(\.exe)?$') { return }
                $trace.Dumps++
                if ($trace.Dumps -gt 1) { throw 'After failed' }
                if ($scenario -ne 'MissingOutput') {
                    [IO.File]::WriteAllText((Join-Path $WorkDir 'histogram.tsv'), "JHAT1|1|1|1~X|1|8|8~".Replace('|',[char]9).Replace('~',[char]10))
                }
            }
            Invoke-Java8JhatAnalysis $path $report -WarningAction SilentlyContinue
        } $exe $testReport $scenario $trace
        $expectedDumps = if ($scenario -eq 'AfterFailed') { 2 } elseif ($scenario -eq 'MissingOutput') { 1 } else { 0 }
        Check (-not $failedRun.HasData -and $failedRun.WarningMessage -match '通常の分析だけ' -and
            $trace.Dumps -eq $expectedDumps -and -not [IO.Directory]::Exists($trace.Work)) "$scenario skips incomplete analysis and cleans up"
    }

    $dumps = Join-Path $root 'samples'
    & (Join-Path $repo 'scripts/test/Generate-SampleData.ps1') -SyntheticOnly -OutputDir $dumps | Out-Null
    $common = @{ NoDialog=$true; ExcelEngine='OpenXml'; ExportJsonSummary=$true; NoCharts=$true }
    # Each check reads its own output so it cannot pass on a stale report.
    function Set-TestOutput([string]$name) {
        $script:out = Join-Path $root "$name.xlsx"
        $script:json = [IO.Path]::ChangeExtension($script:out, '.summary.json')
        $common.OutputPath = $script:out
    }
    Set-TestOutput 'normal'
    $pair = @{ BeforeFiles=(Join-Path $dumps '01_before.hprof'); AfterFiles=(Join-Path $dumps '03_after.hprof') }
    & $cli @common @pair | Out-Null
    $normal = Get-Content -Raw -Encoding UTF8 -LiteralPath $json | ConvertFrom-Json
    Check ($null -eq $normal.java8Jhat -and (Read-XlsxXml $out 'xl/workbook.xml').workbook.sheets.sheet.Count -eq 9) 'omitted option keeps nine sheets'
    foreach ($bad in @((Join-Path $root 'missing'), $exe)) {
        Set-TestOutput ([IO.Path]::GetFileName($bad))
        $warnings = @(& $cli @common @pair -Java8Path $bad 3>&1 | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
        $result = Get-Content -Raw -Encoding UTF8 -LiteralPath $json | ConvertFrom-Json
        Check (($warnings -join ' ') -match 'jhat.*通常の分析だけ' -and -not $result.java8Jhat.hasData -and
            $result.overallVerdict -eq $normal.overallVerdict -and (Read-XlsxXml $out 'xl/workbook.xml').workbook.sheets.sheet.Count -eq 9 -and
            (Read-XlsxXml $out 'xl/worksheets/sheet1.xml').DocumentElement.InnerText -match 'jhat.*通常の分析だけ') 'missing and non-executable tools warn without corrupting the normal workbook'
    }

    if ($Java8Path) {
        $jdk = Resolve-Java8JhatInstallation $Java8Path
        Check ($jdk.State -eq 'Available') 'provided JDK 8'
        $config = Join-Path $root 'settings.json'
        @{ analysis=@{ java8Path=$jdk.Java } } | ConvertTo-Json | Set-Content -LiteralPath $config -Encoding UTF8
        $path = Join-Path $root 'samples.zip'
        $zip = [IO.Compression.ZipFile]::Open($path, [IO.Compression.ZipArchiveMode]::Create)
        try {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $pair.BeforeFiles, 'perf/heap_before_20261201_100000.hprof')
            $entry = $zip.CreateEntry('perf/heap_after_20261201_103000.hprof.gz').Open()
            $gzip = [IO.Compression.GZipStream]::new($entry, [IO.Compression.CompressionMode]::Compress)
            $src = [IO.File]::OpenRead($pair.AfterFiles)
            try { $src.CopyTo($gzip) } finally { $src.Dispose(); $gzip.Dispose() }
        } finally { $zip.Dispose() }
        Set-TestOutput 'pair'
        & $cli @common -ConfigPath $config -ZipPath $path | Out-Null
        $result = Get-Content -Raw -Encoding UTF8 -LiteralPath $json | ConvertFrom-Json
        Check ($result.java8Jhat.hasData -and $result.java8Jhat.version -match '1\.8' -and $result.overallVerdict -eq $normal.overallVerdict) 'actual jhat on a ZIP pair with gzip and JSON configuration'
        $sheets = (Read-XlsxXml $out 'xl/workbook.xml').workbook.sheets.sheet
        Check ($sheets.Count -eq 10 -and $sheets[9].name -ceq '11_Java8_jhat分析結果') 'exact additional worksheet name'
        $xml = Read-XlsxXml $out 'xl/worksheets/sheet10.xml'
        $war = $xml.SelectSingleNode("//*[local-name()='row'][*[local-name()='c'][1]='com.example.orderapp.WarOrderDto']")
        Check ($null -ne $war -and $war.c[2].InnerText -eq '100' -and $war.c[3].InnerText -eq '1450' -and $war.c[4].InnerText -eq '1350') 'jhat numbers reach XLSX in Before/After order'
        $triple = Join-Path $root 'three.zip'
        $zip = [IO.Compression.ZipFile]::Open($triple, [IO.Compression.ZipArchiveMode]::Create)
        try {
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $pair.AfterFiles, 'perf/heap_before_20261201_103000.hprof')
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $pair.BeforeFiles, 'perf/heap_after_20261201_100000.hprof')
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, (Join-Path $dumps '02_during.hprof'), 'perf/heap_after_20261201_101500.hprof')
        } finally { $zip.Dispose() }
        Set-TestOutput 'triple'
        & $cli @common -ConfigPath $config -ZipPath $triple | Out-Null
        $result = Get-Content -Raw -Encoding UTF8 -LiteralPath $json | ConvertFrom-Json
        Check ($result.comparisonMode -eq 'TIME_SERIES' -and $result.java8Jhat.during.Phase -eq 'During' -and
            $result.duringSnapshot.zipEntry -eq 'perf/heap_after_20261201_101500.hprof' -and
            $result.java8Jhat.during.FileName -eq $result.duringSnapshot.fileName -and
            $result.java8Jhat.deltaBeforeToDuringObjects -eq ($result.java8Jhat.during.Objects - $result.java8Jhat.before.Objects) -and
            $result.java8Jhat.deltaDuringToAfterBytes -eq ($result.java8Jhat.after.Bytes - $result.java8Jhat.during.Bytes) -and
            $result.retentionEvidenceSnapshot.fileName -eq 'heap_before_20261201_103000.hprof') 'jhat and standard analysis use the three ZIP files in timestamp order'
        $xml = Read-XlsxXml $out 'xl/worksheets/sheet10.xml'
        $war = $xml.SelectSingleNode("//*[local-name()='row'][*[local-name()='c'][1]='com.example.orderapp.WarOrderDto']")
        Check ($war.c[3].InnerText -eq '100' -and $war.c[4].InnerText -eq '1200' -and $war.c[5].InnerText -eq '1450' -and
            $war.c[6].InnerText -eq '1100' -and $war.c[7].InnerText -eq '250' -and $xml.worksheet.autoFilter.ref -like 'A12:R*') 'both jhat intervals appear on one worksheet'
        Set-TestOutput 'no-heap'
        & $cli @common -Java8Path $jdk.Java -BeforeFiles (Join-Path $dumps '01_before_histogram.txt') | Out-Null
        $noHeap = Get-Content -Raw -Encoding UTF8 -LiteralPath $json | ConvertFrom-Json
        Check (-not $noHeap.java8Jhat.hasData -and $noHeap.java8Jhat.warningMessage -match 'HPROF') 'histogram-only input falls back'
        [IO.File]::WriteAllText($env:HEAP_TOOL_PATHS_FILE, (@{ java8Path=$jdk.Java } | ConvertTo-Json))
        Set-TestOutput 'saved-path'
        & $cli @common @pair | Out-Null
        [IO.File]::Delete($env:HEAP_TOOL_PATHS_FILE)
        $result = Get-Content -Raw -Encoding UTF8 -LiteralPath $json | ConvertFrom-Json
        Check ($result.java8Jhat.hasData -and (Read-XlsxXml $out 'xl/workbook.xml').workbook.sheets.sheet[9].name -ceq '11_Java8_jhat分析結果') 'the path saved on this PC is enough to run jhat'

        $common.NoCharts = $false
        Set-TestOutput 'figures'
        & $cli @common -ConfigPath $config @pair | Out-Null
        $result = Get-Content -Raw -Encoding UTF8 -LiteralPath $json | ConvertFrom-Json
        $names = @((Read-XlsxXml $out 'xl/workbook.xml').workbook.sheets.sheet | ForEach-Object { $_.name })
        $suspects = (Read-XlsxXml $out 'xl/worksheets/sheet12.xml').DocumentElement.InnerText
        Check (($names[9..11] -join ',') -ceq '11_Java8_jhat分析結果,13_Java8_jhat図解,14_容疑対象_前後比較図' -and $names.Count -eq 12 -and
            $suspects -match 'WarOrderCache\.WAR_STATIC_MAP' -and $suspects -match '1,350 件加わって、After は 1,450 件' -and
            $result.overallVerdict -eq $normal.overallVerdict -and ($result.analysisNotes -join '') -match '14_容疑対象_前後比較図') 'figures of jhat and of what the suspects hold, with the same verdict'
        @{ analysis=@{ java8Path=$jdk.Java; topSuspectDetails=0 } } | ConvertTo-Json | Set-Content -LiteralPath $config -Encoding UTF8
        Set-TestOutput 'no-details'
        & $cli @common -ConfigPath $config @pair | Out-Null
        $names = @((Read-XlsxXml $out 'xl/workbook.xml').workbook.sheets.sheet | ForEach-Object { $_.name })
        Check ($names.Count -eq 11 -and $names[10] -ceq '13_Java8_jhat図解') 'topSuspectDetails 0 leaves out the comparison of the contents'
    }
} finally {
    $env:HEAP_TOOL_PATHS_FILE = $previousToolPaths
    Remove-Item -LiteralPath $root -Recurse -Force
}
