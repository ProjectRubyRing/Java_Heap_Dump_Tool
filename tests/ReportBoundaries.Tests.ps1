#Requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$entry = Join-Path $repo 'Analyze-HeapDumps.ps1'
Import-Module (Join-Path $repo 'src/powershell/ZipInputDiscovery.psm1') -Force
Import-Module (Join-Path $repo 'src/powershell/EngineLoader.psm1') -Force
Initialize-HeapDumpEngine -CoreSourceDir (Join-Path $repo 'src/core')
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Check($value, [string]$name) { if (-not $value) { throw "FAIL: $name" }; Write-Host "PASS: $name" }
function Expect-Rejection([scriptblock]$script, [string]$pattern, [string]$name) {
    $message = ''
    try { & $script | Out-Null } catch { $message = $_.Exception.Message }
    Check ($message -like $pattern) "$name (observed: $message)"
}
function Write-Histogram([string]$path, [int]$size) {
    [IO.File]::WriteAllLines($path, @('num  #instances  #bytes  class name', "1: 1 $size fixture.Payload", "Total 1 $size"))
}
$root = Join-Path ([IO.Path]::GetTempPath()) ('heap-boundaries-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($root)
try {
    $before = Join-Path $root 'before.txt'
    $during = Join-Path $root 'during.txt'
    $after = Join-Path $root 'after.txt'
    $damaged = Join-Path $root 'damaged_after.txt'
    $out = Join-Path $root 'report.xlsx'
    $manifest = Join-Path $root 'report.summary.json'
    Write-Histogram $before 16
    Write-Histogram $during 64
    Write-Histogram $after 32
    [IO.File]::WriteAllText($damaged, 'not a histogram')
    $common = @{ NoDialog = $true; ExcelEngine = 'OpenXml' }

    Expect-Rejection { & $entry @common -BeforeFiles $before -AfterFiles $after -OutputPath $before } '*.xlsx*' 'report cannot overwrite input histogram'
    Check ([IO.File]::ReadAllText($before) -match 'Total 1 16') 'original histogram left intact'
    Expect-Rejection { & $entry @common -BeforeFiles $before -DuringFiles $during -AfterFiles $damaged -OutputPath $out } '*damaged_after.txt*' 'missing explicit After cannot be replaced by During'
    Check (-not [IO.File]::Exists($out)) 'no report published with a missing explicit input'

    $validJson = @{ snapshots = @(@{path='before.txt';phase='Before'},@{path='after.txt';phase='After'}) } | ConvertTo-Json -Depth 4
    [IO.File]::WriteAllText($manifest, $validJson)
    Expect-Rejection { & $entry @common -ManifestPath $manifest -OutputPath $out -ExportJsonSummary } "*report.summary.json*" 'summary cannot overwrite its manifest'
    Check ([IO.File]::ReadAllText($manifest) -ceq $validJson -and -not [IO.File]::Exists($out)) 'input manifest preserved without partial XLSX'
    & $entry @common -ManifestPath $manifest -OutputPath $out | Out-Null
    Check ([IO.File]::Exists($out)) 'metadata-less explicit Before/After stays supported'
    $badJson = @{ snapshots = @(@{path='before.txt';phase='Before';timestampUtc='NOT-A-TIMESTAMP'},@{path='after.txt';phase='After'}) } | ConvertTo-Json -Depth 4
    [IO.File]::WriteAllText($manifest, $badJson)
    Expect-Rejection { & $entry @common -ManifestPath $manifest -OutputPath $out } '*timestampUtc*NOT-A-TIMESTAMP*' 'malformed supplied timestamp is not treated as absent'

    $same = @([pscustomobject]@{ BaseDir = 'front/taskA/perf' }, [pscustomobject]@{ BaseDir = 'front/taskA/perf' })
    Assert-ZipSingleCaptureGroup -SelectedTargets $same
    $many = $same + @([pscustomobject]@{ BaseDir = 'back/taskB/perf' })
    Expect-Rejection { Assert-ZipSingleCaptureGroup -SelectedTargets $many } '*ZIP*' 'different ZIP source groups cannot be combined'
    Expect-Rejection { & $entry @common -ZipPath (Join-Path $root 'capture.zip') -AfterFiles $after -OutputPath $out } '*ZIP*' 'ZIP and direct files cannot be merged implicitly'

    [IO.File]::WriteAllText($manifest, $validJson)
    Push-Location -LiteralPath $root
    try {
        & $entry @common -ManifestPath './report.summary.json' -OutputPath './relative.xlsx' | Out-Null
        Check ([IO.File]::Exists((Join-Path $root 'relative.xlsx'))) 'relative manifest, input and report follow the PowerShell location'
        & $entry @common -BeforeFiles './before.txt' -AfterFiles './after.txt' -OutputPath './direct.xlsx' -ExportJsonSummary | Out-Null
        Check ([IO.File]::Exists((Join-Path $root 'direct.summary.json'))) 'relative explicit files and summary follow the PowerShell location'
    } finally { Pop-Location }

    $com = Import-Module (Join-Path $repo 'src/powershell/ExcelComReport.psm1') -PassThru -Force
    & $com {
        $cell = [pscustomobject]@{ Value2 = $null }
        $wrapped = [psobject]::AsPSObject([long]1234)
        Set-ExcelCellValueSafe -TargetRange $cell -Value $wrapped
        if ($cell.Value2 -ne 1234) { throw 'Wrapped numeric COM value was lost' }
        foreach ($name in '=formula', '+formula', '-formula', '@formula') {
            if (-not (Protect-ExcelCellText $name).StartsWith("'")) { throw 'Unsafe Excel text' }
        }
    }

    $w = New-Object JavaHeapDumpTool.OpenXmlWorkbookWriter('Arial')
    $sheet = $w.AddSheet('Report', 'FF556677')
    $spec = New-Object JavaHeapDumpTool.XlsxChartSpec
    $spec.Title = 'Color'; $spec.ChartType = 'line'; $spec.ToCol = 6; $spec.ToRow = 10
    $spec.CategoryRangeFormula = 'Report!$A$1:$A$3'
    $spec.SeriesValueFormulas.Add('Report!$B$1:$B$3')
    $spec.SeriesColorsHex.Add('FF112233')
    $sheet.Charts.Add($spec)
    $w.Save($out)
    $z = [IO.Compression.ZipFile]::OpenRead($out)
    try {
        $rd = New-Object IO.StreamReader($z.GetEntry('xl/charts/chart1.xml').Open())
        try { $xml = $rd.ReadToEnd() } finally { $rd.Dispose() }
        Check ($xml -match 'srgbClr val="112233"' -and $xml -notmatch 'srgbClr val="FF112233"') 'DrawingML chart color is RGB, not ARGB'
    } finally { $z.Dispose() }

    if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
        $hash = (Get-FileHash -LiteralPath $out).Hash
        $locked = [IO.File]::Open($out, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
        try {
            $threw = $false
            try { $w.Save($out) } catch { $threw = $true }
            Check $threw 'open prior workbook is not replaced'
        } finally { $locked.Dispose() }
        Check ((Get-FileHash -LiteralPath $out).Hash -eq $hash) 'failed publication preserves prior XLSX'
    }
} finally { Remove-Item -LiteralPath $root -Recurse -Force }
