#Requires -Version 5.1
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$mat = Import-Module (Join-Path $repo 'src/powershell/EclipseMatRunner.psm1') -Force -PassThru
Import-Module (Join-Path $repo 'src/powershell/EngineLoader.psm1') -Force
Initialize-HeapDumpEngine -CoreSourceDir (Join-Path $repo 'src/core')

function Assert-Case($Pass, $Description) {
    if (-not $Pass) { throw $Description }
    Write-Host "PASS: $Description"
}

function Write-Report($Path, $Html) {
    $z = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $writer = New-Object IO.StreamWriter($z.CreateEntry('index.html').Open())
        try { $writer.Write($Html) } finally { $writer.Dispose() }
    } finally { $z.Dispose() }
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$dir = Join-Path ([IO.Path]::GetTempPath()) ('heap-mat-tests-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $dir | Out-Null
try {
    $before = Join-Path $dir 'sample before.hprof'
    $after = Join-Path $dir 'sample after.hprof'
    $old = Join-Path $dir 'old.hprof'
    [IO.File]::WriteAllText($before, 'before')
    [IO.File]::WriteAllText($after, 'after')
    [IO.File]::WriteAllText($old, 'older')
    $pair = & $mat {
        param($b, $a, $o)
        $items = @(
            [pscustomobject]@{ SourceType='HPROF'; Phase='After'; FilePath=$o; CaptureGroup='A'; HasReliableTimestamp=$true; TimestampUtc=[datetime]'2026-01-01T01:00:00Z' }
            [pscustomobject]@{ SourceType='HPROF'; Phase='Before'; FilePath=$b; CaptureGroup='A'; HasReliableTimestamp=$true; TimestampUtc=[datetime]'2026-01-01T00:00:00Z' }
            [pscustomobject]@{ SourceType='HPROF'; Phase='After'; FilePath=$a; CaptureGroup='A'; HasReliableTimestamp=$true; TimestampUtc=[datetime]'2026-01-01T02:00:00Z' }
        )
        $r = [pscustomobject]@{ Snapshots=$items; BeforeSnapshotIndex=1; AfterSnapshotIndex=2 }
        $valid = Select-EclipseMatSnapshots $r
        $items[2].CaptureGroup = 'B'
        $badGroup = Select-EclipseMatSnapshots $r
        $items[2].CaptureGroup = 'A'
        $items[2].TimestampUtc = $items[1].TimestampUtc
        $badClock = Select-EclipseMatSnapshots $r
        $items[2].CaptureGroup = ''
        $items[1].CaptureGroup = ''
        $items[2].HasReliableTimestamp = $false
        $items[1].HasReliableTimestamp = $false
        $noMeta = Select-EclipseMatSnapshots $r
        $singleton = Select-EclipseMatSnapshots ([pscustomobject]@{ Snapshots=@($items[1]); BeforeSnapshotIndex=0; AfterSnapshotIndex=0 })
        $items[2].Phase = 'During'
        $invalid = Select-EclipseMatSnapshots $r
        if ($invalid.After -or $invalid.Before) { throw 'During must not replace the missing After dump' }
        [pscustomobject]@{ Valid=$valid; BadGroup=$badGroup; BadClock=$badClock; NoMeta=$noMeta; Singleton=$singleton }
    } $before $after $old
    Assert-Case ($pair.Valid.After.FilePath -eq $after -and $pair.Valid.Before.FilePath -eq $before) 'MAT uses the validated main comparison endpoints'
    Assert-Case ($null -eq $pair.BadGroup.Before -and $null -eq $pair.BadGroup.After) 'Do not compare a different capture group'
    Assert-Case ($null -eq $pair.BadClock.Before -and $null -eq $pair.BadClock.After) 'Do not compare equal or reversed reliable acquisition times'
    Assert-Case ($pair.NoMeta.Before.FilePath -eq $before -and $pair.NoMeta.After.FilePath -eq $after) 'Same-kind pairs without metadata remain usable'
    Assert-Case ($null -ne $pair.Singleton.Before -and $null -eq $pair.Singleton.After) 'An input labeled Before is not renamed to After'

    $private = Join-Path $dir 'private'
    New-Item -ItemType Directory -Path $private | Out-Null
    $prepared = & $mat { param($p, $w) Prepare-HprofForMatWorkspace $p $w 'before' } $before $private
    Assert-Case ((Split-Path -Parent $prepared) -eq $private -and [IO.File]::ReadAllText($prepared) -eq 'before') 'Run MAT on a private workspace input, not on the source path'
    $stale = Join-Path $private 'before_sample before-stale_Leak_Suspects_Delta.zip'
    [IO.File]::WriteAllText($stale, '')
    $none = & $mat { param($p) Find-MatReportZip $p '_Leak_Suspects_Delta.zip' } $prepared
    Assert-Case (-not $none) 'Do not pick up an unrelated prefix-matching ZIP'
    $delta = Join-Path $private 'before_sample before_Leak_Suspects_Delta.zip'
    Write-Report $delta '<html><h2>Problem Suspect 1</h2><p>Retains 1024 bytes</p></html>'
    $found = & $mat { param($p) Find-MatReportZip $p '_Leak_Suspects_Delta.zip' } $prepared
    Assert-Case ($found -eq $delta) 'Find the official MAT suspects2 output name'

    $br = Join-Path $dir 'before-components.zip'
    $ar = Join-Path $dir 'after-components.zip'
    $opaque = Join-Path $dir 'unrecognized.zip'
    Write-Report $br '<table><tr><th>Class</th><th>Shallow Heap</th></tr><tr><td>example.Payload</td><td>400</td></tr><tr><td>example.Common</td><td>500</td></tr></table>'
    Write-Report $ar '<table><tr><th>Class</th><th>Retained Heap</th></tr><tr><td>example.Payload</td><td>1600</td></tr></table><table><tr><th>Class</th><th>Shallow Heap</th></tr><tr><td>example.Common</td><td>750</td></tr></table>'
    Write-Report $opaque '<html><p>Unexpected layout</p></html>'
    $report = [JavaHeapDumpTool.EclipseMatReportParser]::BuildComparison('', '', 'b', 'a', '', '', $br, '', '', $ar, $delta, '', 0)
    Assert-Case ($report.HasSuspects2Comparison -and $report.Suspects.Count -eq 1) 'Read a recognized suspects2 report'
    $payload = @($report.Components | Where-Object { $_.ComponentName -eq 'example.Payload' })
    $common = @($report.Components | Where-Object { $_.ComponentName -eq 'example.Common' })
    Assert-Case ($payload.Count -eq 2 -and @($payload | Where-Object HasDelta).Count -eq 0) 'Never subtract retained and shallow heap or treat an unlisted component as zero'
    Assert-Case ($common.Count -eq 1 -and $common[0].HasDelta -and $common[0].DeltaBytes -eq 250) 'Subtract matched measurements'
    $unknown = [JavaHeapDumpTool.EclipseMatReportParser]::BuildComparison('', '', '', '', '', '', '', '', '', '', $opaque, '', 0)
    Assert-Case (-not $unknown.HasData -and -not $unknown.HasSuspects2Comparison) 'Unknown report format is not proof that no leak suspects exist'

    # Simulate only MAT's native command. Use the real workspace, ZIP parser, merge and workbook writer.
    $snapshots = New-Object 'System.Collections.Generic.List[JavaHeapDumpTool.SnapshotData]'
    foreach ($phase in 'Before','During','After') {
        $snap = New-Object JavaHeapDumpTool.SnapshotData
        $snap.FileName = "$phase.hprof"
        $snap.FilePath = Join-Path $dir $snap.FileName
        $snap.SourceType = 'HPROF'
        $snap.Phase = $phase
        $snap.SequenceOrder = $snapshots.Count + 1
        $snap.SnapshotId = $phase
        [IO.File]::WriteAllText($snap.FilePath, $phase)
        $snapshots.Add($snap)
    }
    $analysis = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($snapshots, $null)
    [IO.File]::WriteAllText((Join-Path $dir 'ParseHeapDump.bat'), '')
    foreach ($scenario in 'Complete','MissingSecond','Pair') {
        $trace = New-Object 'System.Collections.Generic.List[string]'
        if ($scenario -eq 'Pair') {
            $snapshots.RemoveAt(1)
            $analysis = [JavaHeapDumpTool.LeakAnalyzer]::AnalyzeSnapshots($snapshots, $null)
        }
        $merged = & $mat {
            param($report, $path, $calls, $mode, $writeReport)
            function Invoke-EclipseMatCli {
                param($Installation, $MatArguments, $TimeoutMinutes)
                $inputPath = $MatArguments[0]
                $name = [IO.File]::ReadAllText($inputPath)
                $base = [IO.Path]::ChangeExtension($inputPath, [NullString]::Value)
                if ($MatArguments[-1] -eq 'org.eclipse.mat.api:suspects2') {
                    $from = [IO.File]::ReadAllText($MatArguments[1].Substring('-baseline='.Length))
                    $calls.Add("$from-$name")
                    if ($mode -eq 'MissingSecond' -and $name -eq 'After') {
                        return [pscustomobject]@{ Success=$false; ExitCode=2 }
                    }
                    & $writeReport ($base + '_Leak_Suspects_Delta.zip') '<h2>Problem Suspect 1</h2><p>Retains 100 bytes</p>'
                } else {
                    $calls.Add($name)
                    $n = @{Before=1; During=4; After=2}[$name]
                    & $writeReport ($base + '_System_Overview.zip') "<table><tr><td>Objects</td><td>$n</td></tr></table>"
                    & $writeReport ($base + '_Leak_Suspects.zip') '<h2>Problem Suspect 2</h2><p>Retains 1024 bytes</p>'
                    $other = if ($name -ne 'During') { '<tr><td>example.MissingMiddle</td><td>123456</td></tr>' } else { '' }
                    & $writeReport ($base + '_Top_Components.zip') "<table><tr><th>Class</th><th>Shallow Heap</th></tr><tr><td>example.Common</td><td>$($n * 1MB)</td></tr>$other</table>"
                }
                return [pscustomobject]@{ Success=$true }
            }
            Invoke-EclipseMatAnalysis -Report $report -EclipseMatPath $path
        } $analysis $dir $trace $scenario ${function:Write-Report}
        if ($scenario -eq 'Pair') {
            Assert-Case (($trace -join ',') -eq 'Before,After,Before-After' -and $merged.HasData -and
                -not $merged.IsSeries -and $merged.Components[0].DeltaBytes -eq 1MB) 'two inputs still run one MAT comparison'
            continue
        }
        Assert-Case (($trace -join ',') -eq 'Before,During,Before-During,After,During-After') 'MAT processes each dump once and uses two consecutive baselines'
        Assert-Case ($merged.IsSeries -and $merged.Components[0].DeltaBeforeToDuringBytes -eq 3MB -and
            $merged.Components[0].DeltaDuringToAfterBytes -eq -2MB -and $null -eq $merged.Components[1].DuringBytes -and
            $null -eq $merged.Components[1].DeltaBeforeToDuringBytes -and $null -eq $merged.Components[1].DeltaDuringToAfterBytes) 'MAT merges signed component changes without inventing a missing measurement'
        if ($scenario -eq 'MissingSecond') {
            Assert-Case ($merged.Status -eq 'PartialSuccess' -and $merged.HasFirstSuspects2 -and -not $merged.HasSecondSuspects2 -and
                -not $merged.HasSuspects2Comparison -and $merged.WarningMessage) 'missing second suspects2 is disclosed without discarding the first interval'
            continue
        }
        Assert-Case ($merged.Suspects.Count -eq 5 -and $merged.HasSuspects2Comparison -and
            ($merged.SeriesOverviewRow(0)[1..5] -join ',') -eq '1,4,2,+3,-2') 'one middle suspect and both overview changes'
        Assert-Case ((@($merged.Suspects | ForEach-Object { $_.SourceReport }) -join '|') -eq
            '前半の差分 (suspects2)|後半の差分 (suspects2)|試験後 (After)|中間 (During)|試験前 (Before)') 'the comparisons come first, then the dumps from the last to the first'
        $analysis.EclipseMatResult = $merged
        $xlsx = Join-Path $dir 'series.xlsx'
        [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($analysis, $xlsx, 'Meiryo UI', $false)
        $z = [IO.Compression.ZipFile]::OpenRead($xlsx)
        try {
            $r = New-Object IO.StreamReader($z.GetEntry('xl/worksheets/sheet10.xml').Open())
            try { $sheet = [xml]$r.ReadToEnd() } finally { $r.Dispose() }
        } finally { $z.Dispose() }
        $row = $sheet.SelectSingleNode("//*[local-name()='row'][*[local-name()='c'][3]='example.Common']")
        Assert-Case ($row.c[3].InnerText -eq '1' -and $row.c[4].InnerText -eq '4' -and $row.c[5].InnerText -eq '2' -and
            $row.c[6].InnerText -eq '3' -and $row.c[7].InnerText -eq '-2') 'MAT workbook shows all three measurements and both differences'
        $row = $sheet.SelectSingleNode("//*[local-name()='row'][*[local-name()='c'][3]='example.MissingMiddle']")
        Assert-Case ($row.c[4].InnerText -eq 'N/A' -and $row.c[6].InnerText -eq 'N/A' -and $row.c[7].InnerText -eq 'N/A') 'MAT workbook does not show a missing measurement as a number'
    }

    # One dump: no comparison was asked for, so the sheet neither announces nor misses one.
    foreach ($case in @(@{ Phase = 'Before'; Column = 3 }, @{ Phase = 'After'; Column = 4 })) {
        $top = Join-Path $dir "$($case.Phase)-only.zip"
        Write-Report $top '<table><tr><th>Class</th><th>Shallow Heap</th></tr><tr><td>example.A</td><td>100</td></tr><tr><td>example.B</td><td>900</td></tr></table>'
        $side = @{ Before = @('', ''); After = @('', '') }
        $side[$case.Phase] = @("$($case.Phase).hprof", $top)
        $alone = [JavaHeapDumpTool.EclipseMatReportParser]::BuildComparison('', '', $side.Before[0], $side.After[0], '', '', $side.Before[1], '', '', $side.After[1], '', '', 0)
        $analysis.EclipseMatResult = $alone
        $xlsx = Join-Path $dir "$($case.Phase)-only.xlsx"
        [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($analysis, $xlsx, 'Meiryo UI', $false)
        $z = [IO.Compression.ZipFile]::OpenRead($xlsx)
        try {
            $r = New-Object IO.StreamReader($z.GetEntry('xl/worksheets/sheet10.xml').Open())
            try { $sheet = [xml]$r.ReadToEnd() } finally { $r.Dispose() }
        } finally { $z.Dispose() }
        $text = $sheet.DocumentElement.InnerText
        $row = $sheet.SelectSingleNode("//*[local-name()='row'][*[local-name()='c'][3]='example.B']")
        Assert-Case ($alone.Status -eq 'Success' -and ($alone.Components.ComponentName -join ',') -eq 'example.B,example.A' -and
            $text -match '単一時点の集計' -and $text -notmatch '試験前後の|取得できませんでした。  \|' -and $row.c[7].InnerText -like '比較対象なし*' -and
            $row.c[$case.Column].InnerText -ne 'N/A' -and $row.c[7 - $case.Column].InnerText -eq 'N/A') "a single $($case.Phase) dump is shown without a comparison, the largest component first"
    }

    # A component that only one dump lists has no change. Such components are ranked by size, not by name.
    $rank = @(foreach ($interval in 1, 2) {
        $part = New-Object JavaHeapDumpTool.EclipseMatComparisonResult
        $part.HasData = $true; $part.BeforeHprofFile = "$interval.hprof"; $part.AfterHprofFile = "$($interval + 1).hprof"
        if ($interval -eq 2) {
            foreach ($entry in @(@('example.Aa', 10), @('example.Zz', 5000))) {
                $new = New-Object JavaHeapDumpTool.EclipseMatComponentItem
                $new.Category = 'Top Component'; $new.ComponentName = $entry[0]; $new.HasAfter = $true; $new.AfterBytes = $entry[1]
                $part.Components.Add($new)
            }
        }
        $part
    })
    $ranked = [JavaHeapDumpTool.EclipseMatReportParser]::MergeSeries($rank[0], $rank[1])
    Assert-Case (($ranked.Components.ComponentName -join ',') -eq 'example.Zz,example.Aa') 'components without a measured change are ranked by size'

    # Regression: MergeSeries keeps sub-0.01MB non-zero precision and preserves valid DuringDisplay when interval 2 has N/A.
    $m1 = New-Object JavaHeapDumpTool.EclipseMatComparisonResult
    $m1.Status = 'Success'; $m1.HasData = $true; $m1.BeforeHprofFile = 'b.hprof'; $m1.AfterHprofFile = 'd.hprof'; $m1.ExecutionSeconds = 1.5
    $d1 = New-Object JavaHeapDumpTool.EclipseMatMetricDelta
    $d1.MetricName = 'Objects'; $d1.Unit = '件'; $d1.BeforeDisplay = '100'; $d1.AfterDisplay = '150'; $d1.DeltaDisplay = '+50'; $d1.ChangePercentDisplay = '+50.0%'
    $m1.OverviewDeltas.Add($d1)
    $c1 = New-Object JavaHeapDumpTool.EclipseMatComponentItem
    $c1.Category = 'Top Component'; $c1.DetailNote = 'Retained Heap (MAT)'; $c1.ComponentName = 'example.Small'
    $c1.HasBefore = $true; $c1.BeforeBytes = 1024; $c1.HasAfter = $true; $c1.AfterBytes = 2048; $c1.HasDelta = $true; $c1.DeltaBytes = 1024
    $m1.Components.Add($c1)

    $m2 = New-Object JavaHeapDumpTool.EclipseMatComparisonResult
    $m2.Status = 'PartialSuccess'; $m2.HasData = $true; $m2.BeforeHprofFile = 'd.hprof'; $m2.AfterHprofFile = 'a.hprof'; $m2.ExecutionSeconds = 2.5
    $d2 = New-Object JavaHeapDumpTool.EclipseMatMetricDelta
    $d2.MetricName = 'Objects'; $d2.Unit = '件'; $d2.BeforeDisplay = 'N/A'; $d2.AfterDisplay = '200'; $d2.DeltaDisplay = 'N/A'; $d2.ChangePercentDisplay = 'N/A'
    $m2.OverviewDeltas.Add($d2)

    $ms = [JavaHeapDumpTool.EclipseMatReportParser]::MergeSeries($m1, $m2)
    Assert-Case ($ms.SeriesOverviewRow(0)[2] -eq '150' -and $ms.ExecutionSeconds -eq 4.0) 'MergeSeries preserves valid DuringDisplay when interval 2 has N/A and sums ExecutionSeconds'
    $small = $ms.Components[0]
    Assert-Case ($small.BeforeBytes -eq 1024 -and $small.DuringBytes -eq 2048 -and $small.DeltaBeforeToDuringBytes -eq 1024 -and $null -eq $small.DeltaDuringToAfterBytes) 'MergeSeries preserves sub-0.01MB non-zero changes without rounding to zero'

    # A page as MAT 1.17 writes it: the title inside other tags, an address that looks like a size, several keywords.
    $page = Join-Path $dir 'real_Leak_Suspects.zip'
    Write-Report $page (@'
<html><body><ul><li><a href="#s1">Problem Suspect 1</a></li><li><a href="#s2">Problem Suspect 2</a></li></ul>
<h2><a href="#"><img src="x.gif" alt=""></a> <a name="s1"><strong>Problem Suspect 1</strong></a></h2>
<div><p>The class <strong>"com.example.shop.OrderCache"</strong>, loaded by <strong>"app &amp; test"</strong>, occupies <strong>120,628 (99.69%)</strong> bytes.
The memory is accumulated in one instance of <strong>"java.util.HashMap$Node[]"</strong> at 0x7600000b, loaded by <strong>"&lt;system class loader&gt;"</strong>.</p>
<p><strong>Keywords</strong></p><ul><li>com.example.shop.OrderCache</li><li>java.util.HashMap$Node[]</li></ul><p><a href="pages/d.html">Details &raquo;</a></p></div>
<h2><a name="s2">Problem Suspect 2</a></h2>
<div><p>300 instances of <strong>"byte[]"</strong> occupy <strong>2.5 MB (12.5%)</strong> bytes.</p></div></body></html>
'@)
    $read = [JavaHeapDumpTool.EclipseMatReportParser]::BuildComparison('', '', '', 'a', '', '', '', '', $page, '', '', '', 0)
    $first = $read.Suspects[0]
    Assert-Case ($read.Suspects.Count -eq 2 -and $first.OccupiedBytes -eq 120628 -and $first.OccupiedPercent -eq 99.69 -and
        ($first.Keywords -split "\n") -contains 'java.util.HashMap$Node[]' -and ($first.Keywords -split "\n") -contains 'com.example.shop.OrderCache') 'size, share and all keywords of a suspect are read, and an address is not taken for a size'
    Assert-Case ($first.Description -match 'app & test' -and $first.Description -match '<system class loader>' -and $first.Description -notmatch 'Keywords|Details|&\w+;') 'the description is plain text without the parts that follow it'
    Assert-Case ($read.Suspects[1].OccupiedBytes -eq 2.5MB -and $read.Suspects[1].OccupiedPercent -eq 12.5) 'a size with a unit is read'

    # A timed-out ParseHeapDump.bat must not leave MemoryAnalyzer.exe (a child of cmd.exe) running.
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        $pidFile = Join-Path $dir 'child.pid'
        $psi = New-Object Diagnostics.ProcessStartInfo
        $psi.FileName = '/bin/sh'
        $psi.Arguments = ('-c "sleep 300 & echo $! > ''{0}''; wait"' -f $pidFile)
        $psi.UseShellExecute = $false
        $launcher = [Diagnostics.Process]::Start($psi)
        try {
            for ($i = 0; $i -lt 50 -and -not (Test-Path -LiteralPath $pidFile); $i++) { Start-Sleep -Milliseconds 100 }
            $childId = [int]([IO.File]::ReadAllText($pidFile).Trim())
            & $mat { param($p) Stop-EclipseMatProcessTree -Process $p } $launcher
            Start-Sleep -Milliseconds 300
            # 親 (sh) が先に終了すると子は init に引き取られる。init が回収しないコンテナでは
            # ゾンビ (State: Z) として残るが、実行は止まっているので終了扱いにする。
            $statusPath = "/proc/$childId/status"
            $childAlive = (Test-Path -LiteralPath $statusPath) -and
                -not ((Get-Content -LiteralPath $statusPath -ErrorAction SilentlyContinue) -match '^State:\s+Z')
            if ($childAlive) { Stop-Process -Id $childId -Force -ErrorAction SilentlyContinue }
            Assert-Case ($launcher.HasExited -and -not $childAlive) 'MAT timeout stops the launcher and its child processes'
        } finally {
            if (-not $launcher.HasExited) { $launcher.Kill() }
            $launcher.Dispose()
        }
    }
} finally {
    Remove-Item -LiteralPath $dir -Recurse -Force
}
