#Requires -Version 5.1
<#
.SYNOPSIS
    ZIP 内ヒープダンプ (.hprof) / ヒストグラム (.txt) 自動認識・Windows Forms 選択ダイアログ・
    Analyze-HeapDumps.ps1 -ZipPath E2E パイプラインの自動テストスイート (JDK・Excel 不要)。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\tests\ZipInputDiscovery.Tests.ps1
#>
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot   = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$psModDir   = Join-Path $repoRoot 'src\powershell'
$tmpRoot    = Join-Path $repoRoot 'test-output\zip_tests'
$mainScript = Join-Path $repoRoot 'Analyze-HeapDumps.ps1'

if (Test-Path -LiteralPath $tmpRoot) { Remove-Item -LiteralPath $tmpRoot -Recurse -Force }
New-Item -ItemType Directory -Path $tmpRoot -Force | Out-Null
# この PC に保存した初期設定 (Eclipse MAT / Java 8 のパス) が、テスト結果に影響しないようにする
$previousToolPaths = $env:HEAP_TOOL_PATHS_FILE
$env:HEAP_TOOL_PATHS_FILE = Join-Path $tmpRoot 'no-tool-paths.json'

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:Passed = 0
$script:Failed = 0

function Write-Section {
    param([string]$Title)
    Write-Host ''
    Write-Host $Title -ForegroundColor Cyan
}

function Test-Case {
    param([string]$Name, [scriptblock]$Condition)
    $ok = $false
    $err = ''
    try { $ok = [bool](& $Condition) }
    catch { $ok = $false; $err = $_.Exception.Message }
    if ($ok) {
        $script:Passed++
        Write-Host ("  [PASS] {0}" -f $Name) -ForegroundColor Green
    }
    else {
        $script:Failed++
        if ($err) { Write-Host ("  [FAIL] {0} (例外: {1})" -f $Name, $err) -ForegroundColor Red }
        else { Write-Host ("  [FAIL] {0}" -f $Name) -ForegroundColor Red }
    }
}

# Colors of a form and of everything in it that are no shade of gray.
function Get-ColoredControl {
    param($Control)
    $parts = @($Control)
    if ($Control -is [System.Windows.Forms.ListView]) { $parts += @($Control.Items) }
    foreach ($part in $parts) {
        foreach ($color in $part.ForeColor, $part.BackColor) {
            if ($color.R -ne $color.G -or $color.G -ne $color.B) { '{0}: {1}' -f $part.GetType().Name, $color.Name }
        }
    }
    foreach ($child in $Control.Controls) { Get-ColoredControl $child }
}

function New-TestZip {
    <#
    .SYNOPSIS
        指定したエントリ定義配列 (@{ Name='a/b.txt'; Text='...' } または @{ Name='a/b.hprof'; FilePath='...' } または @{ Name='a/hprof/'; IsDir=$true })
        から ZIP ファイルを生成する。
    #>
    param(
        [Parameter(Mandatory = $true)][string]$ZipPath,
        [Parameter(Mandatory = $true)][hashtable[]]$Entries
    )
    if (Test-Path -LiteralPath $ZipPath) { Remove-Item -LiteralPath $ZipPath -Force }
    $fs = New-Object System.IO.FileStream($ZipPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false, [System.Text.Encoding]::UTF8)
    try {
        foreach ($ent in $Entries) {
            $eName = [string]$ent['Name']
            if ($ent.ContainsKey('IsDir') -and $ent['IsDir']) {
                [void]$zip.CreateEntry($eName)
                continue
            }
            $ze = $zip.CreateEntry($eName)
            $es = $ze.Open()
            try {
                if ($ent.ContainsKey('FilePath')) {
                    $srcBytes = [System.IO.File]::ReadAllBytes([string]$ent['FilePath'])
                    $es.Write($srcBytes, 0, $srcBytes.Length)
                }
                elseif ($ent.ContainsKey('Bytes')) {
                    $b = [byte[]]$ent['Bytes']
                    $es.Write($b, 0, $b.Length)
                }
                else {
                    $txt = if ($ent.ContainsKey('Text')) { [string]$ent['Text'] } else { '' }
                    $b = [System.Text.Encoding]::UTF8.GetBytes($txt)
                    $es.Write($b, 0, $b.Length)
                }
            }
            finally {
                $es.Dispose()
            }
        }
    }
    finally {
        $zip.Dispose()
        $fs.Dispose()
    }
}

function Invoke-Analyzer {
    param([string[]]$Arguments)
    $exe = (Get-Process -Id $PID).Path
    $argList = @('-NoProfile')
    if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) { $argList += @('-ExecutionPolicy', 'Bypass') }
    $argList += @('-File', $mainScript)
    $argList += $Arguments
    $prevEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try { $out = & $exe @argList 2>&1 | Out-String }
    finally { $ErrorActionPreference = $prevEap }
    return [PSCustomObject]@{ ExitCode = $LASTEXITCODE; Output = $out }
}

Import-Module (Join-Path $psModDir 'ZipInputDiscovery.psm1') -Force -WarningAction Stop

Write-Section '=== 1. ファイル名パターン認識 (Resolve-ZipHeapDumpFileName) ==='
$m1 = Resolve-ZipHeapDumpFileName -FileName 'heap_before_20261215_035554.hprof'
Test-Case 'heap_before_YYYYMMDD_HHMMSS.hprof を Before / HPROF として認識' {
    $null -ne $m1 -and $m1.Phase -eq 'Before' -and $m1.SourceType -eq 'HPROF' -and
    $m1.TimestampUtc.ToString('yyyy-MM-ddTHH:mm:ss') -eq '2026-12-15T03:55:54'
}

$m2 = Resolve-ZipHeapDumpFileName -FileName 'heap_after_20261215_045554.hprof'
Test-Case 'heap_after_YYYYMMDD_HHMMSS.hprof を After / HPROF として認識' {
    $null -ne $m2 -and $m2.Phase -eq 'After' -and $m2.SourceType -eq 'HPROF' -and
    $m2.TimestampUtc.ToString('yyyy-MM-ddTHH:mm:ss') -eq '2026-12-15T04:55:54'
}

$m3 = Resolve-ZipHeapDumpFileName -FileName 'heap_histogram_before_20261215_035550.txt'
Test-Case 'heap_histogram_before_YYYYMMDD_HHMMSS.txt を Before / HISTOGRAM として認識' {
    $null -ne $m3 -and $m3.Phase -eq 'Before' -and $m3.SourceType -eq 'HISTOGRAM' -and
    $m3.TimestampUtc.ToString('yyyy-MM-ddTHH:mm:ss') -eq '2026-12-15T03:55:50'
}

$m4 = Resolve-ZipHeapDumpFileName -FileName 'heap_histogram_after_20261215_045550.txt'
Test-Case 'heap_histogram_after_YYYYMMDD_HHMMSS.txt を After / HISTOGRAM として認識' {
    $null -ne $m4 -and $m4.Phase -eq 'After' -and $m4.SourceType -eq 'HISTOGRAM' -and
    $m4.TimestampUtc.ToString('yyyy-MM-ddTHH:mm:ss') -eq '2026-12-15T04:55:50'
}

$mGz1 = Resolve-ZipHeapDumpFileName -FileName 'HEAP_BEFORE_20261215_100000.HPROF.GZ'
$mGz2 = Resolve-ZipHeapDumpFileName -FileName 'Heap_Histogram_After_20261215_110000.txt.gz'
Test-Case '.hprof.gz / .txt.gz および大文字小文字混在を認識' {
    $null -ne $mGz1 -and $mGz1.Phase -eq 'Before' -and $mGz1.SourceType -eq 'HPROF' -and
    $null -ne $mGz2 -and $mGz2.Phase -eq 'After' -and $mGz2.SourceType -eq 'HISTOGRAM'
}

$mBadDate = Resolve-ZipHeapDumpFileName -FileName 'heap_before_20269999_999999.hprof'
Test-Case '不正日時でも例外にならず TimestampUtc = $null でフォールバック可能' {
    $null -ne $mBadDate -and $mBadDate.Phase -eq 'Before' -and $null -eq $mBadDate.TimestampUtc
}

$nonMatching = @(
    'heap_during_20261215_100000.hprof',
    'heap_before_20261215.hprof',
    'heap_before_20261215_10000.hprof',
    'heap_before_20261215_100000.txt',
    'heap_histogram_before_20261215_100000.hprof',
    'notes.txt',
    '._heap_before_20261215_100000.hprof'
)
Test-Case '命名規則に一致しないファイルはすべて $null (誤認識なし)' {
    $allNull = $true
    foreach ($nm in $nonMatching) {
        if ($null -ne (Resolve-ZipHeapDumpFileName -FileName $nm)) { $allNull = $false }
    }
    $allNull
}

Write-Section '=== 2. ZIP フォルダ自動認識: 同フォルダ構成 & ルート直下 ==='
$zipSame = Join-Path $tmpRoot 'layout_same_folder.zip'
New-TestZip -ZipPath $zipSame -Entries @(
    @{ Name = 'perf_run01/heap_before_20261215_100000.hprof'; Text = 'HPROF_B' },
    @{ Name = 'perf_run01/heap_histogram_before_20261215_100005.txt'; Text = 'HISTO_B' },
    @{ Name = 'perf_run01/heap_after_20261215_110000.hprof'; Text = 'HPROF_A' },
    @{ Name = 'perf_run01/heap_histogram_after_20261215_110005.txt'; Text = 'HISTO_A' },
    @{ Name = 'perf_run01/readme.txt'; Text = 'unrelated' },
    @{ Name = 'perf_run01/other_sub/heap_histogram_before_20261215_090000.txt'; Text = 'different_folder' },
    @{ Name = 'logs_only/heap_histogram_before_20261215_090000.txt'; Text = 'no_hprof_anchor' },
    @{ Name = 'logs_only/heap_histogram_after_20261215_095000.txt'; Text = 'no_hprof_anchor' }
)
$dSame = Find-ZipHeapDumpTargets -ZipPath $zipSame
Test-Case '同フォルダ構成: .hprof がある perf_run01 のみ 1 グループ検出・4 ファイル認識' {
    @($dSame.Groups).Count -eq 1 -and
    $dSame.Groups[0].BaseDir -eq 'perf_run01' -and
    $dSame.Groups[0].LayoutKind -eq 'SameFolder' -and
    $dSame.Groups[0].HprofCount -eq 2 -and
    $dSame.Groups[0].HistogramCount -eq 2 -and
    @($dSame.AllItems).Count -eq 4
}
Test-Case '同フォルダ構成: 並び順は Before(HPROF -> HISTOGRAM) -> After(HPROF -> HISTOGRAM)' {
    $its = @($dSame.Groups[0].Items)
    $its[0].FileName -eq 'heap_before_20261215_100000.hprof' -and
    $its[1].FileName -eq 'heap_histogram_before_20261215_100005.txt' -and
    $its[2].FileName -eq 'heap_after_20261215_110000.hprof' -and
    $its[3].FileName -eq 'heap_histogram_after_20261215_110005.txt'
}

$zipRoot = Join-Path $tmpRoot 'layout_root.zip'
New-TestZip -ZipPath $zipRoot -Entries @(
    @{ Name = 'heap_before_20261215_100000.hprof'; Text = 'HPROF_B' },
    @{ Name = 'heap_histogram_before_20261215_100001.txt'; Text = 'HISTO_B' },
    @{ Name = 'heap_after_20261215_110000.hprof'; Text = 'HPROF_A' },
    @{ Name = 'heap_histogram_after_20261215_110001.txt'; Text = 'HISTO_A' },
    @{ Name = 'memo.txt'; Text = 'ignore' }
)
$dRoot = Find-ZipHeapDumpTargets -ZipPath $zipRoot
Test-Case 'ZIP ルート直下構成: DisplayFolder = (ZIPルート)・4 ファイル検出' {
    @($dRoot.Groups).Count -eq 1 -and
    $dRoot.Groups[0].BaseDir -eq '' -and
    $dRoot.Groups[0].DisplayFolder -eq '(ZIPルート)' -and
    @($dRoot.AllItems).Count -eq 4
}

Write-Section '=== 3. ZIP フォルダ自動認識: hprof サブフォルダ構成 ==='
$zipSub = Join-Path $tmpRoot 'layout_hprof_subfolder.zip'
New-TestZip -ZipPath $zipSub -Entries @(
    @{ Name = 'envA/run01/hprof/heap_before_20261215_100000.hprof'; Text = 'HPROF_B' },
    @{ Name = 'envA/run01/hprof/heap_after_20261215_110000.hprof'; Text = 'HPROF_A' },
    @{ Name = 'envA/run01/heap_histogram_before_20261215_100005.txt'; Text = 'HISTO_B' },
    @{ Name = 'envA/run01/heap_histogram_after_20261215_110005.txt'; Text = 'HISTO_A' },
    @{ Name = 'envA/run01/app.txt'; Text = 'ignore' },
    @{ Name = 'envA/other/heap_histogram_before_20261215_090000.txt'; Text = 'ignore_other' }
)
$dSub = Find-ZipHeapDumpTargets -ZipPath $zipSub
Test-Case 'hprof サブフォルダ構成: 親フォルダ envA/run01 を起点に 4 ファイル検出・他フォルダ除外' {
    @($dSub.Groups).Count -eq 1 -and
    $dSub.Groups[0].BaseDir -eq 'envA/run01' -and
    $dSub.Groups[0].LayoutKind -eq 'HprofSubfolder' -and
    $dSub.Groups[0].HprofCount -eq 2 -and
    $dSub.Groups[0].HistogramCount -eq 2 -and
    @($dSub.AllItems).Count -eq 4
}

$zipRootSub = Join-Path $tmpRoot 'layout_root_hprof_sub.zip'
New-TestZip -ZipPath $zipRootSub -Entries @(
    @{ Name = 'hprof/heap_before_20261215_100000.hprof'; Text = 'HPROF_B' },
    @{ Name = 'hprof/heap_after_20261215_110000.hprof'; Text = 'HPROF_A' },
    @{ Name = 'heap_histogram_before_20261215_100005.txt'; Text = 'HISTO_B' },
    @{ Name = 'heap_histogram_after_20261215_110005.txt'; Text = 'HISTO_A' }
)
$dRootSub = Find-ZipHeapDumpTargets -ZipPath $zipRootSub
Test-Case 'ルート直下の hprof/ フォルダ: 親の (ZIPルート) にヒストグラムと統合して 4 ファイル検出' {
    @($dRootSub.Groups).Count -eq 1 -and
    $dRootSub.Groups[0].BaseDir -eq '' -and
    $dRootSub.Groups[0].DisplayFolder -eq '(ZIPルート)' -and
    @($dRootSub.AllItems).Count -eq 4
}

$zipEmptyHprofDir = Join-Path $tmpRoot 'layout_empty_hprof_dir.zip'
New-TestZip -ZipPath $zipEmptyHprofDir -Entries @(
    @{ Name = 'run_histo_only/hprof/'; IsDir = $true },
    @{ Name = 'run_histo_only/heap_histogram_before_20261215_100000.txt'; Text = 'HISTO_B' },
    @{ Name = 'run_histo_only/heap_histogram_after_20261215_110000.txt'; Text = 'HISTO_A' },
    @{ Name = 'totally_empty/hprof/'; IsDir = $true }
)
$dEmptyHprofDir = Find-ZipHeapDumpTargets -ZipPath $zipEmptyHprofDir
Test-Case '空の hprof/ フォルダ: 親フォルダにヒストグラムがあれば検出し、完全に空のグループは除外' {
    @($dEmptyHprofDir.Groups).Count -eq 1 -and
    $dEmptyHprofDir.Groups[0].BaseDir -eq 'run_histo_only' -and
    $dEmptyHprofDir.Groups[0].HistogramCount -eq 2 -and
    $dEmptyHprofDir.Groups[0].HprofCount -eq 0
}

$zipInsideHprof = Join-Path $tmpRoot 'layout_inside_hprof.zip'
New-TestZip -ZipPath $zipInsideHprof -Entries @(
    @{ Name = 'runX/hprof/heap_before_20261215_100000.hprof'; Text = 'HPROF_B' },
    @{ Name = 'runX/hprof/heap_histogram_before_20261215_100005.txt'; Text = 'HISTO_B' },
    @{ Name = 'runX/hprof/heap_after_20261215_110000.hprof'; Text = 'HPROF_A' },
    @{ Name = 'runX/hprof/heap_histogram_after_20261215_110005.txt'; Text = 'HISTO_A' }
)
$dInside = Find-ZipHeapDumpTargets -ZipPath $zipInsideHprof
Test-Case 'hprof/ サブフォルダ内にヒストグラムが同居している場合も 4 ファイルすべて検出' {
    @($dInside.Groups).Count -eq 1 -and
    $dInside.Groups[0].BaseDir -eq 'runX' -and
    @($dInside.AllItems).Count -eq 4
}

Write-Section '=== 4. 複数フォルダ・混在構成・特殊パス・セキュリティ ==='
$zipMulti = Join-Path $tmpRoot 'layout_multi_mixed.zip'
New-TestZip -ZipPath $zipMulti -Entries @(
    @{ Name = 'task_01/heap_before_20261215_100000.hprof'; Text = 'T1_HB' },
    @{ Name = 'task_01/heap_histogram_before_20261215_100005.txt'; Text = 'T1_TB' },
    @{ Name = 'task_01/heap_after_20261215_110000.hprof'; Text = 'T1_HA' },
    @{ Name = 'task_01/heap_histogram_after_20261215_110005.txt'; Text = 'T1_TA' },
    @{ Name = 'task_02/HPROF/heap_before_20261215_100000.hprof'; Text = 'T2_HB' },
    @{ Name = 'task_02/HPROF/heap_after_20261215_110000.hprof'; Text = 'T2_HA' },
    @{ Name = 'task_02/heap_histogram_before_20261215_100005.txt'; Text = 'T2_TB' },
    @{ Name = 'task_02/heap_histogram_after_20261215_110005.txt'; Text = 'T2_TA' },
    @{ Name = 'task_03\heap_before_20261215_120000.hprof'; Text = 'T3_HB' },
    @{ Name = 'task_03\heap_histogram_before_20261215_120005.txt'; Text = 'T3_TB' },
    @{ Name = '性能試験_01/hprof/heap_before_20261215_130000.hprof'; Text = 'JP_HB' },
    @{ Name = '性能試験_01/heap_histogram_before_20261215_130005.txt'; Text = 'JP_TB' },
    @{ Name = '__MACOSX/task_01/hprof/heap_before_20261215_100000.hprof'; Text = 'MAC_JUNK' },
    @{ Name = '../evil/heap_before_20261215_100000.hprof'; Text = 'TRAVERSAL' }
)
$dMulti = Find-ZipHeapDumpTargets -ZipPath $zipMulti
Test-Case '複数フォルダ混在: 4 グループ検出 (__MACOSX・../evil を除外、Windows バックスラッシュと日本語フォルダを認識)' {
    $dirs = @($dMulti.Groups | ForEach-Object { $_.BaseDir })
    @($dMulti.Groups).Count -eq 4 -and
    ($dirs -contains 'task_01') -and
    ($dirs -contains 'task_02') -and
    ($dirs -contains 'task_03') -and
    ($dirs -contains '性能試験_01') -and
    @($dMulti.AllItems).Count -eq 12
}

$defItems = @(Get-DefaultZipSelectedItems -DiscoveryResult $dMulti)
Test-Case '既定選択 (Get-DefaultZipSelectedItems) は先頭フォルダ task_01 の 4 ファイルのみ' {
    $defItems.Count -eq 4 -and (@($defItems | Where-Object { $_.BaseDir -ne 'task_01' }).Count -eq 0)
}

$deepZip = Join-Path $tmpRoot 'nested_perf.zip'
$innerZip = Join-Path $tmpRoot 'inner_capture.zip'
New-TestZip -ZipPath $innerZip -Entries @(
    @{ Name = 'front/intra-api/task09/perf/hprof/deep/heap_before_20261215_100000.hprof'; Text = 'INNER_B' },
    @{ Name = 'front/intra-api/task09/perf/heap_histogram_after_20261215_110005.txt'; Text = 'INNER_A' }
)
New-TestZip -ZipPath $deepZip -Entries @(
    @{ Name = 'archive/capture.zip'; FilePath = $innerZip },
    @{ Name = 'back/intra-api/task10/perf/heap_before_20261215_100000.hprof'; Text = 'OUTER_B' }
)
$discoveredDeep = Find-ZipHeapDumpTargets -ZipPath $deepZip
Test-Case '入れ子ZIPの深い perf 配下もまとめ、別タスクの perf とは混ぜない' {
    $nestedGroup = @($discoveredDeep.Groups | Where-Object { $_.BaseDir -like '*task09/perf' })
    $nestedGroup.Count -eq 1 -and $nestedGroup[0].LayoutKind -eq 'PerfDirectory' -and
    $nestedGroup[0].Items.Count -eq 2 -and $discoveredDeep.Groups.Count -eq 2
}

Write-Section '=== 5. 選択項目の一時展開 (Expand-ZipSelectedTargets) ==='
# task_01 と task_02 から同名ファイル (heap_before_20261215_100000.hprof) を同時に展開しても衝突しないこと
$sameNamePair = @(
    ($dMulti.Groups | Where-Object { $_.BaseDir -eq 'task_01' }).Items[0],
    ($dMulti.Groups | Where-Object { $_.BaseDir -eq 'task_02' }).Items[0]
)
$extractDir = Join-Path $tmpRoot 'extract_collision'
$extRes = Expand-ZipSelectedTargets -ZipPath $zipMulti -SelectedTargets $sameNamePair -DestinationRoot $extractDir
Test-Case '異なるフォルダの同名ファイルを衝突せず個別パスに展開し、元のファイル名と内容を保持' {
    @($extRes.ExtractedFiles).Count -eq 2 -and
    $extRes.ExtractedFiles[0].FilePath -ne $extRes.ExtractedFiles[1].FilePath -and
    $extRes.ExtractedFiles[0].FileName -eq 'heap_before_20261215_100000.hprof' -and
    $extRes.ExtractedFiles[1].FileName -eq 'heap_before_20261215_100000.hprof' -and
    ([System.IO.File]::ReadAllText($extRes.ExtractedFiles[0].FilePath) -eq 'T1_HB') -and
    ([System.IO.File]::ReadAllText($extRes.ExtractedFiles[1].FilePath) -eq 'T2_HB') -and
    @($extRes.BeforeFiles).Count -eq 2 -and @($extRes.AfterFiles).Count -eq 0
}

Test-Case '既存の展開先ファイルを上書きしない' {
    $path = $extRes.ExtractedFiles[0].FilePath
    [IO.File]::WriteAllText($path, 'existing')
    $rejected = $false
    try { $null = Expand-ZipSelectedTargets -ZipPath $zipMulti -SelectedTargets $sameNamePair -DestinationRoot $extractDir }
    catch { $rejected = $true }
    $rejected -and [IO.File]::ReadAllText($path) -ceq 'existing'
}

if ([Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT) {
    Write-Section '=== 6. Windows Forms 解析対象選択ダイアログ (New-ZipTargetSelectionForm) ==='
    $form = New-ZipTargetSelectionForm -DiscoveryResult $dMulti
    try {
        # Button.PerformClick() は Form.Visible=$true (CanSelect=$true) のときのみ Click イベントを発火するため、
        # 画面外・透明で実際に Win32 ハンドルを生成して実 UI イベントを検証する
        $form.ShowInTaskbar = $false
        $form.TopMost = $false
        $form.Opacity = 0
        $form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
        $form.Location = New-Object System.Drawing.Point(-32000, -32000)
        $form.Show()
        [System.Windows.Forms.Application]::DoEvents()

        $st = $form.Tag
        $colored = @(Get-ColoredControl $form)
        $okText = $st.SummaryLabel.Text
        $initSel = @(Get-ZipSelectionFormSelectedItems -Form $form)
        Test-Case '初期表示: 全 4 グループ / 12 項目を表示し、先頭フォルダ task_01 の 4 件が既定チェック済み' {
            $st.ListView.Groups.Count -eq 4 -and
            $st.ListView.Items.Count -eq 12 -and
            $initSel.Count -eq 4 -and
            (@($initSel | Where-Object { $_.BaseDir -ne 'task_01' }).Count -eq 0) -and
            $st.OkButton.Enabled -eq $true -and
            $st.SummaryLabel.Text -match '選択中:\s*4\s*件'
        }

        $st.HprofOnlyButton.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        $hprofSel = @(Get-ZipSelectionFormSelectedItems -Form $form)
        Test-Case '「HPROF のみ」ボタン: task_01 内の HPROF 2 件のみ選択 (他フォルダを混ぜない)' {
            $hprofSel.Count -eq 2 -and
            (@($hprofSel | Where-Object { $_.SourceType -ne 'HPROF' -or $_.BaseDir -ne 'task_01' }).Count -eq 0)
        }

        $st.HistogramOnlyButton.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        $histoSel = @(Get-ZipSelectionFormSelectedItems -Form $form)
        Test-Case '「Histogram のみ」ボタン: task_01 内の Histogram 2 件のみ選択' {
            $histoSel.Count -eq 2 -and
            (@($histoSel | Where-Object { $_.SourceType -ne 'HISTOGRAM' -or $_.BaseDir -ne 'task_01' }).Count -eq 0)
        }

        # 個別チェックボックスの切替でも ItemChecked イベントが動作しサマリーが更新されること
        $st.ListView.Items[0].Checked = $true
        [System.Windows.Forms.Application]::DoEvents()
        $manualSel = @(Get-ZipSelectionFormSelectedItems -Form $form)
        Test-Case '個別チェックボックス切替: ItemChecked により 3 件選択・サマリー更新' {
            $manualSel.Count -eq 3 -and $st.SummaryLabel.Text -match '選択中:\s*3\s*件'
        }

        $st.ClearAllButton.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        $emptySel = @(Get-ZipSelectionFormSelectedItems -Form $form)
        Test-Case '「すべて解除」ボタン: 0 件になり注意メッセージ表示 (「解析開始」ボタンは常時有効のまま)' {
            $emptySel.Count -eq 0 -and
            $st.OkButton.Enabled -eq $true -and
            $st.SummaryLabel.Text -match '1 件以上選択'
        }
        $colored += @(Get-ColoredControl $form)
        Test-Case ('配色: 選択の状態によらずグレーの濃淡だけを使い、✓ と ⚠ で区別する ' + ($colored -join ', ')) {
            $colored.Count -eq 0 -and $okText.StartsWith('✓') -and $st.SummaryLabel.Text.StartsWith('⚠')
        }

        # 未選択のまま DialogResult=OK で閉じようとしても FormClosing でキャンセルされること
        $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
        $form.Close()
        [System.Windows.Forms.Application]::DoEvents()
        Test-Case 'FormClosing ガード: 未選択状態で OK 確定しても閉じず開始を阻止する' {
            $form.IsDisposed -eq $false -and $form.Visible -eq $true -and $st.OkButton.Enabled -eq $true
        }
        $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

        $st.SelectAllButton.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        $allSel = @(Get-ZipSelectionFormSelectedItems -Form $form)
        Test-Case '「すべて選択」ボタン: 全 12 件選択・複数フォルダ注意メッセージ表示・OK 有効' {
            $allSel.Count -eq 12 -and
            $st.OkButton.Enabled -eq $true -and
            $st.SummaryLabel.Text -match '複数フォルダ'
        }

        # フォルダコンボで task_02 (Index 2: 0=All, 1=task_01, 2=task_02) を選択
        $st.FolderCombo.SelectedIndex = 2
        [System.Windows.Forms.Application]::DoEvents()
        $t2Sel = @(Get-ZipSelectionFormSelectedItems -Form $form)
        Test-Case '対象フォルダ切替 (task_02): task_02 の 4 件のみ表示・すべてチェック済み' {
            $st.ListView.Items.Count -eq 4 -and
            $t2Sel.Count -eq 4 -and
            (@($t2Sel | Where-Object { $_.BaseDir -ne 'task_02' }).Count -eq 0) -and
            $st.SummaryLabel.Text -notmatch '複数フォルダ'
        }

        $st.HistogramOnlyButton.PerformClick()
        [System.Windows.Forms.Application]::DoEvents()
        $t2HistoSel = @(Get-ZipSelectionFormSelectedItems -Form $form)
        Test-Case '対象フォルダ task_02 で「Histogram のみ」: task_02 の Histogram 2 件のみ返る' {
            $t2HistoSel.Count -eq 2 -and
            $t2HistoSel[0].Phase -eq 'Before' -and $t2HistoSel[0].SourceType -eq 'HISTOGRAM' -and
            $t2HistoSel[1].Phase -eq 'After'  -and $t2HistoSel[1].SourceType -eq 'HISTOGRAM' -and
            $t2HistoSel[0].BaseDir -eq 'task_02'
        }
    }
    finally {
        $form.Close()
        if ($null -ne $form.Tag -and $null -ne $form.Tag.ToolTip) { $form.Tag.ToolTip.Dispose() }
        $form.Dispose()
    }
}

Write-Section '=== 7. Analyze-HeapDumps.ps1 -ZipPath E2E 検証 (実 HPROF + Histogram) ==='
# 合成の有効な Before / After HPROF とヒストグラムを生成
$sampleDir = Join-Path $tmpRoot 'synthetic_samples'
& (Join-Path $repoRoot 'scripts\test\Generate-SampleData.ps1') -OutputDir $sampleDir -SyntheticOnly | Out-Null

$synBeforeHprof = Join-Path $sampleDir '01_before.hprof'
$synAfterHprof  = Join-Path $sampleDir '03_after.hprof'
$synBeforeHisto = Join-Path $sampleDir '01_before_histogram.txt'
$synAfterHisto  = Join-Path $sampleDir '03_after_histogram.txt'

# 一時展開フォルダ残留チェック用のベースライン取得
$tempSystemDir = [System.IO.Path]::GetTempPath()
$beforeTempCount = @(Get-ChildItem -LiteralPath $tempSystemDir -Directory -Filter 'JavaHeapDumpTool_Zip_*' -ErrorAction SilentlyContinue).Count

# E2E A: 同フォルダ構成 (4 ファイル: Before/After HPROF + Histogram)
$e2eSameZip = Join-Path $tmpRoot 'e2e_same_folder.zip'
New-TestZip -ZipPath $e2eSameZip -Entries @(
    @{ Name = 'perf_20261215/heap_before_20261215_100000.hprof'; FilePath = $synBeforeHprof },
    @{ Name = 'perf_20261215/heap_histogram_before_20261215_100005.txt'; FilePath = $synBeforeHisto },
    @{ Name = 'perf_20261215/heap_after_20261215_110000.hprof'; FilePath = $synAfterHprof },
    @{ Name = 'perf_20261215/heap_histogram_after_20261215_110005.txt'; FilePath = $synAfterHisto },
    @{ Name = 'perf_20261215/memo.txt'; Text = 'not a histogram' }
)
$e2eSameXlsx = Join-Path $tmpRoot 'e2e_same_report.xlsx'
$resSame = Invoke-Analyzer -Arguments @(
    '-ZipPath', $e2eSameZip,
    '-NoDialog',
    '-AppPackagePrefixes', 'com.example.orderapp.',
    '-ExcelEngine', 'OpenXml',
    '-OutputPath', $e2eSameXlsx,
    '-ExportJsonSummary'
)
$jSamePath = [System.IO.Path]::ChangeExtension($e2eSameXlsx, '.summary.json')
$jSame = if (Test-Path -LiteralPath $jSamePath) { Get-Content -LiteralPath $jSamePath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
Test-Case 'E2E (同フォルダ構成 4 ファイル): 終了コード 0 で Excel & JSON 生成' {
    $resSame.ExitCode -eq 0 -and (Test-Path -LiteralPath $e2eSameXlsx) -and $null -ne $jSame
}
Test-Case 'E2E (同フォルダ構成): メタデータなしで4件を検出し、ヒストグラム差分は比較してHPROF保持量の統合は保留' {
    $resSame.Output -match '検出された入力スナップショット:\s*4\s*件' -and
    $null -ne $jSame -and
    $jSame.comparisonMode -eq 'BEFORE_AFTER' -and
    (@($jSame.topSuspects | Where-Object { $_.ClassName -eq 'com.example.orderapp.WarOrderDto' -and
        $_.NetGrowthBytes -gt 0 -and $null -eq $_.LatestRetainedBytes }).Count -eq 1) -and
    (@($jSame.detectedWars) -contains 'order-app.war')
}

# E2E B: hprof サブフォルダ構成 (4 ファイル)
$e2eSubZip = Join-Path $tmpRoot 'e2e_hprof_subfolder.zip'
New-TestZip -ZipPath $e2eSubZip -Entries @(
    @{ Name = 'prod_ecs/run02/hprof/heap_before_20261215_100000.hprof'; FilePath = $synBeforeHprof },
    @{ Name = 'prod_ecs/run02/hprof/heap_after_20261215_110000.hprof'; FilePath = $synAfterHprof },
    @{ Name = 'prod_ecs/run02/heap_histogram_before_20261215_100005.txt'; FilePath = $synBeforeHisto },
    @{ Name = 'prod_ecs/run02/heap_histogram_after_20261215_110005.txt'; FilePath = $synAfterHisto }
)
$e2eSubXlsx = Join-Path $tmpRoot 'e2e_sub_report.xlsx'
$resSub = Invoke-Analyzer -Arguments @(
    '-ZipPath', $e2eSubZip,
    '-NoDialog',
    '-AppPackagePrefixes', 'com.example.orderapp.',
    '-ExcelEngine', 'OpenXml',
    '-OutputPath', $e2eSubXlsx,
    '-ExportJsonSummary'
)
$jSubPath = [System.IO.Path]::ChangeExtension($e2eSubXlsx, '.summary.json')
$jSub = if (Test-Path -LiteralPath $jSubPath) { Get-Content -LiteralPath $jSubPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
Test-Case 'E2E (hprof サブフォルダ構成 4 ファイル): 終了コード 0・order-app.war 検出・WarOrderDto リーク検出' {
    $resSub.ExitCode -eq 0 -and
    (Test-Path -LiteralPath $e2eSubXlsx) -and
    $null -ne $jSub -and
    $jSub.comparisonMode -eq 'BEFORE_AFTER' -and
    (@($jSub.detectedWars) -contains 'order-app.war') -and
    (@($jSub.topSuspects | Where-Object { $_.ClassName -eq 'com.example.orderapp.WarOrderDto' }).Count -gt 0)
}

Write-Section '=== 8. 異常系・境界値・一時ファイルクリーンアップ検証 ==='
$resMissing = Invoke-Analyzer -Arguments @('-ZipPath', (Join-Path $tmpRoot 'no_such.zip'), '-NoDialog', '-ExcelEngine', 'OpenXml')
Test-Case '異常系: 存在しない ZIP パスで非 0 終了・「見つかりません」表示' {
    $resMissing.ExitCode -ne 0 -and $resMissing.Output -match '見つかりません'
}

$corruptZip = Join-Path $tmpRoot 'corrupt.zip'
[System.IO.File]::WriteAllText($corruptZip, 'not a real zip archive')
$resCorrupt = Invoke-Analyzer -Arguments @('-ZipPath', $corruptZip, '-NoDialog', '-ExcelEngine', 'OpenXml')
Test-Case '異常系: 破損 ZIP で非 0 終了・「開けませんでした」表示' {
    $resCorrupt.ExitCode -ne 0 -and $resCorrupt.Output -match '開けませんでした'
}

$emptyTargetsZip = Join-Path $tmpRoot 'no_targets.zip'
New-TestZip -ZipPath $emptyTargetsZip -Entries @(
    @{ Name = 'logs/app.txt'; Text = 'hello' },
    @{ Name = 'logs/heap_histogram_before_20261215_100000.txt'; Text = 'no hprof anchor here' }
)
$resNoTarget = Invoke-Analyzer -Arguments @('-ZipPath', $emptyTargetsZip, '-NoDialog', '-ExcelEngine', 'OpenXml')
Test-Case '異常系: 起点となる hprof がない ZIP で非 0 終了・「解析対象ファイルが見つかりませんでした」表示' {
    $resNoTarget.ExitCode -ne 0 -and $resNoTarget.Output -match '解析対象ファイルが見つかりませんでした'
}

# 解析エラー発生時も一時展開ディレクトリが削除されること
$badHprofZip = Join-Path $tmpRoot 'bad_hprof.zip'
New-TestZip -ZipPath $badHprofZip -Entries @(
    @{ Name = 'run_bad/heap_before_20261215_100000.hprof'; Text = '' },
    @{ Name = 'run_bad/heap_after_20261215_110000.hprof'; Text = '' }
)
$resBad = Invoke-Analyzer -Arguments @('-ZipPath', $badHprofZip, '-NoDialog', '-ExcelEngine', 'OpenXml', '-OutputPath', (Join-Path $tmpRoot 'e2e_bad.xlsx'))
$afterTempCount = @(Get-ChildItem -LiteralPath $tempSystemDir -Directory -Filter 'JavaHeapDumpTool_Zip_*' -ErrorAction SilentlyContinue).Count
Test-Case '異常系: 空 HPROF の解析失敗で非 0 終了かつ一時展開フォルダが自動削除されている' {
    $resBad.ExitCode -ne 0 -and $resBad.Output -match '解析に失敗' -and $afterTempCount -eq $beforeTempCount
}

Write-Section '=== 9. ペア比較 (フォルダをまたぐ 2 件選択) の検証 ==='
$pairA1 = [PSCustomObject]@{ BaseDir = 'task_01/perf'; Phase = 'After'; SourceType = 'HISTOGRAM' }
$pairA2 = [PSCustomObject]@{ BaseDir = 'task_01/perf'; Phase = 'After'; SourceType = 'HISTOGRAM' }
$pairB1 = [PSCustomObject]@{ BaseDir = 'task_02/perf'; Phase = 'After'; SourceType = 'HISTOGRAM' }
Test-Case 'ペア比較: 同一フォルダの 2 件は許可される' { Assert-ZipSingleCaptureGroup -SelectedTargets @($pairA1, $pairA2); $true }
Test-Case 'ペア比較: フォルダをまたぐ 2 件はペア比較として許可される' { Assert-ZipSingleCaptureGroup -SelectedTargets @($pairA1, $pairB1); $true }
Test-Case 'フォルダをまたぐ日時不明の 3 件は拒否される' {
    try { Assert-ZipSingleCaptureGroup -SelectedTargets @($pairA1, $pairA2, $pairB1); $false } catch { $true }
}
Test-Case 'ペア比較: 単一フォルダの 3 件は許可される' { Assert-ZipSingleCaptureGroup -SelectedTargets @($pairA1, $pairA2, $pairA1); $true }

$zipPair = Join-Path $tmpRoot 'independent-pair.zip'
$pathOld = 'back/taskA/perf/heap_histogram_after_20261214_100000.txt'
$pathNew = 'front/taskB/perf/20261215_110000_after_taskB_before_12345678_histogram.txt'
$pathBefore = 'back/taskA/perf/heap_histogram_before_20261214_090000.txt'
$pathBeforeNew = 'front/taskB/perf/heap_histogram_BEFORE_2026-12-15_00-00-01.txt'
$pathDump = 'front/taskB/perf/heap_after_20261215_110000.hprof'
$pathTie = 'front/taskB/perf/heap_histogram_after_20261214_100000.txt'
$histSmall = "num #instances #bytes class name`n1: 1 16 com.example.Payload`nTotal 1 16`n"
$histLarge = "num #instances #bytes class name`n1: 1 16000000 com.example.Payload`nTotal 1 16000000`n"
$plainZip = Join-Path $tmpRoot 'plain-text-triple.zip'
$plainOut = Join-Path $tmpRoot 'plain-text-triple.xlsx'
$plainEntries = @(
    @{Name='task/perf/z_AFTER_20261231_235000.txt';Text=$histSmall},
    @{Name='task/perf/aBefore_2027-01-01_00-10-00.txt';Text=$histLarge},
    @{Name='task/perf/heap_histogram_after_20270101_003000.txt';Text=$histSmall},
    @{Name='task/perf/readme.txt';Text='unrelated'}
)
New-TestZip -ZipPath $plainZip -Entries $plainEntries
& $mainScript -ZipPath $plainZip -NoDialog -ExcelEngine OpenXml -ExportJsonSummary -NoCharts -OutputPath $plainOut | Out-Null
$plain = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($plainOut, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
Test-Case 'ZIP mixes plain dated text histograms with standard names without losing the middle measurement' {
    $plain.comparisonMode -eq 'TIME_SERIES' -and $plain.beforeSnapshot.zipEntry -eq $plainEntries[0].Name -and
    $plain.duringSnapshot.zipEntry -eq $plainEntries[1].Name -and $plain.afterSnapshot.zipEntry -eq $plainEntries[2].Name -and
    $plain.deltaBeforeToDuringBytes -eq 15999984 -and $plain.deltaDuringToAfterBytes -eq -15999984
}
foreach ($badName in 'aBefore_2027-02-30_00-10-00.txt', 'heap_histogram_before.txt') {
    $plainEntries[1].Name = "task/perf/$badName"
    New-TestZip -ZipPath $plainZip -Entries $plainEntries
    Test-Case "ZIP must not drop a measurement with a missing or invalid date ($badName)" {
        $out = Join-Path $tmpRoot "$badName.xlsx"
        try { & $mainScript -ZipPath $plainZip -NoDialog -ExcelEngine OpenXml -OutputPath $out | Out-Null }
        catch { return $_.Exception.Message -like '*日時が不正*' -and -not (Test-Path -LiteralPath $out) }
        return $false
    }
}
New-TestZip -ZipPath $zipPair -Entries @(
    @{Name=$pathNew;Text=$histLarge}, @{Name=$pathOld;Text=$histSmall},
    @{Name=$pathBefore;Text=$histSmall}, @{Name=$pathBeforeNew;Text=$histLarge},
    @{Name=$pathDump;Text='dummy'}, @{Name=$pathTie;Text=$histSmall}
)
$foundPair = Find-ZipHeapDumpTargets -ZipPath $zipPair
Test-Case 'ECS collector names coexist with classic matches; a Before label cannot change the After phase' {
    $fromEcs = Select-ZipTargetsByPath -DiscoveryResult $foundPair -EntryPaths $pathNew
    $fromEcs.SourceType -eq 'HISTOGRAM' -and $fromEcs.Phase -eq 'After' -and $foundPair.AllItems.Count -eq 6
}
$cmdPair = @{ ZipPath=$zipPair; NoDialog=$true; ExcelEngine='OpenXml'; ExportJsonSummary=$true; NoCharts=$true; AppPackagePrefixes=@('com.example.') }
$pairOut = Join-Path $tmpRoot 'independent.xlsx'
& $mainScript @cmdPair -ZipEntryPaths @($pathNew,$pathOld) -OutputPath $pairOut | Out-Null
$pairReport = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($pairOut, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
Test-Case 'independent ZIP pair preserves positive delta and exact source paths but does not diagnose a leak' {
    (Test-Path -LiteralPath $pairOut) -and $pairReport.comparisonMode -eq 'INDEPENDENT_PAIR' -and
    $pairReport.beforeSnapshot.zipEntry -eq $pathOld -and $pairReport.afterSnapshot.zipEntry -eq $pathNew -and
    $pairReport.netHeapGrowthMB -eq 15.26 -and $pairReport.overallVerdict -eq 'INFO' -and
    $pairReport.findingsCount -eq 0 -and @($pairReport.topSuspects).Count -eq 0
}
$beforeOut = Join-Path $tmpRoot 'independent-before.xlsx'
& $mainScript @cmdPair -ZipEntryPaths @($pathBeforeNew,$pathBefore) -OutputPath $beforeOut | Out-Null
$beforeReport = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($beforeOut, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
Test-Case 'Before pair across ZIP folders uses both filename formats and preserves the independent comparison safeguards' {
    $beforeReport.comparisonMode -eq 'INDEPENDENT_PAIR' -and $beforeReport.netHeapGrowthMB -eq 15.26 -and
    $beforeReport.beforeSnapshot.zipEntry -eq $pathBefore -and $beforeReport.afterSnapshot.zipEntry -eq $pathBeforeNew -and
    $beforeReport.overallVerdict -eq 'INFO' -and $beforeReport.findingsCount -eq 0 -and
    ($beforeReport.analysisNotes -join ' ') -like '*元ラベルは両方 Before*ファイル名の日時*'
}
$tripleOut = Join-Path $tmpRoot 'independent-three.xlsx'
& $mainScript @cmdPair -ZipEntryPaths @($pathNew,$pathBefore,$pathOld) -OutputPath $tripleOut | Out-Null
$tripleReport = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($tripleOut, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
Test-Case 'dated ZIP triple spanning folders preserves order and differences without a leak verdict' {
    $tripleReport.comparisonMode -eq 'INDEPENDENT_SERIES' -and $tripleReport.beforeSnapshot.zipEntry -eq $pathBefore -and
    $tripleReport.duringSnapshot.zipEntry -eq $pathOld -and $tripleReport.afterSnapshot.zipEntry -eq $pathNew -and
    $tripleReport.deltaBeforeToDuringBytes -eq 0 -and $tripleReport.deltaDuringToAfterBytes -eq 15999984 -and
    $tripleReport.overallVerdict -eq 'INFO' -and $tripleReport.findingsCount -eq 0 -and -not $tripleReport.hasTrendMetrics
}
$tripleZip = Join-Path $tmpRoot 'dated-histograms.zip'
New-TestZip -ZipPath $tripleZip -Entries @(
    @{Name='a/heap_histogram_before_20261215_000001.txt';Text=$histLarge},
    @{Name='z/heap_histogram_before_20261214_235959.txt';Text=$histSmall},
    @{Name='0/heap_histogram_after_20261215_001500.txt';Text=$histSmall}
)
$tripleOnly = Find-ZipHeapDumpTargets -ZipPath $tripleZip
Test-Case 'three dated histograms in separate ZIP folders remain separately selectable' {
    $tripleOnly.Groups.Count -eq 3 -and $tripleOnly.AllItems.Count -eq 3 -and
    @(Get-DefaultZipSelectedItems -DiscoveryResult $tripleOnly).Count -eq 1 -and
    (Get-DefaultZipSelectedItems -DiscoveryResult $tripleOnly).BaseDir -eq 'a'
}
$zipHistOnly = Join-Path $tmpRoot 'before-only.zip'
New-TestZip -ZipPath $zipHistOnly -Entries @(
    @{Name='a/heap_histogram_before_20261215_000001.txt';Text=$histLarge},
    @{Name='z/heap_histogram_before_20261214_235959.txt';Text=$histSmall}
)
$beforeOnly = Find-ZipHeapDumpTargets -ZipPath $zipHistOnly
Test-Case 'two single-histogram folders can be selected separately without merging their sources' {
    $beforeOnly.Groups.Count -eq 2 -and $beforeOnly.AllItems.Count -eq 2 -and
    @(Get-DefaultZipSelectedItems -DiscoveryResult $beforeOnly).Count -eq 1
}
foreach ($rejection in @(
    @{ paths=@($pathNew,$pathBefore); pattern='*同じ形式の After*'; label='cross-folder Before/After' },
    @{ paths=@($pathDump,$pathOld); pattern='*同じ形式の After*'; label='cross-folder mixed formats' },
    @{ paths=@($pathTie,$pathOld); pattern='*同時刻*'; label='cross-folder equal timestamps' },
    @{ paths=@($pathNew,$pathNew); pattern='*重複*'; label='duplicate ZIP paths' },
    @{ paths=@($pathNew,'does/not/exist.txt'); pattern='*一意に特定*'; label='unresolved ZIP path' }
)) {
    Test-Case $rejection.label {
        $rejectOut = Join-Path $tmpRoot 'rejected-pair.xlsx'
        try { & $mainScript @cmdPair -ZipEntryPaths $rejection.paths -OutputPath $rejectOut | Out-Null; $false }
        catch { $_.Exception.Message -like $rejection.pattern -and -not (Test-Path -LiteralPath $rejectOut) }
    }
}

Write-Section '=== 10. 入れ子 ZIP の再利用とフェーズ不明ファイル ==='
# 同じ入れ子 ZIP から 2 件を展開するとき、入れ子 ZIP の一時コピーは 1 回だけ作り、展開後に削除すること
$nestedItems = @(($discoveredDeep.Groups | Where-Object { $_.BaseDir -like '*task09/perf' }).Items)
$zipMod = Get-Module ZipInputDiscovery
& $zipMod {
    $script:TestNestedOpenCount = 0
    $script:TestOrigOpenNested = ${function:Open-NestedZipForRead}
    Set-Item -Path function:script:Open-NestedZipForRead -Value { param($Entry) $script:TestNestedOpenCount++; & $script:TestOrigOpenNested -Entry $Entry }
}
$nestedTempFilter = 'JavaHeapDumpTool_NestedZip_*.zip'
$nestedTempBefore = @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter $nestedTempFilter -ErrorAction SilentlyContinue).Count
$nestedRes = $null
try {
    $nestedRes = Expand-ZipSelectedTargets -ZipPath $deepZip -SelectedTargets $nestedItems -DestinationRoot (Join-Path $tmpRoot 'extract_nested')
}
finally {
    $nestedOpens = & $zipMod { $script:TestNestedOpenCount }
    & $zipMod { Set-Item -Path function:script:Open-NestedZipForRead -Value $script:TestOrigOpenNested }
}
$nestedTempAfter = @(Get-ChildItem -LiteralPath ([IO.Path]::GetTempPath()) -Filter $nestedTempFilter -ErrorAction SilentlyContinue).Count
Test-Case '入れ子 ZIP の 2 件を 1 回の一時コピーから展開し、一時コピーを残さない' {
    $nestedItems.Count -eq 2 -and $nestedOpens -eq 1 -and $null -ne $nestedRes -and
    @($nestedRes.ExtractedFiles).Count -eq 2 -and
    ((@($nestedRes.ExtractedFiles | ForEach-Object { [System.IO.File]::ReadAllText($_.FilePath) }) | Sort-Object) -join ',') -eq 'INNER_A,INNER_B' -and
    @($nestedRes.BeforeFiles).Count -eq 1 -and @($nestedRes.AfterFiles).Count -eq 1 -and
    $nestedTempAfter -eq $nestedTempBefore
}

# ファイル名にもフォルダ名にもフェーズがないファイルは After に固定せず、日時順で Before / After を推定すること
$zipUnknown = Join-Path $tmpRoot 'unknown_phase.zip'
$pathUnkOld = 'run05/heap_histogram_20261215_100000.txt'
$pathUnkNew = 'run05/heap_histogram_20261215_120000.txt'
New-TestZip -ZipPath $zipUnknown -Entries @(
    @{ Name = $pathUnkNew; Text = $histLarge },
    @{ Name = $pathUnkOld; Text = $histSmall }
)
$foundUnknown = Find-ZipHeapDumpTargets -ZipPath $zipUnknown
$unknownItems = @($foundUnknown.AllItems)
$unknownRes = Expand-ZipSelectedTargets -ZipPath $zipUnknown -SelectedTargets $unknownItems -DestinationRoot (Join-Path $tmpRoot 'extract_unknown')
Test-Case 'フェーズ不明のファイルは UnlabeledFiles として返し、After に入れない' {
    $unknownItems.Count -eq 2 -and @($unknownItems | Where-Object { $_.Phase -ne 'Unknown' }).Count -eq 0 -and
    @($unknownRes.UnlabeledFiles).Count -eq 2 -and @($unknownRes.AfterFiles).Count -eq 0 -and @($unknownRes.BeforeFiles).Count -eq 0
}
$unknownOut = Join-Path $tmpRoot 'unknown-phase.xlsx'
$unknownReport = $null
try {
    $cmdUnknown = $cmdPair.Clone()
    $cmdUnknown.ZipPath = $zipUnknown
    & $mainScript @cmdUnknown -ZipEntryPaths @($pathUnkNew, $pathUnkOld) -OutputPath $unknownOut | Out-Null
    $unknownReport = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($unknownOut, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
}
catch { Write-Host ("  フェーズ不明 ZIP の解析で例外: {0}" -f $_.Exception.Message) -ForegroundColor Yellow }
Test-Case 'フェーズ不明の 2 ファイルをファイル名の日時順に Before / After として比較する' {
    $null -ne $unknownReport -and $unknownReport.comparisonMode -eq 'BEFORE_AFTER' -and
    $unknownReport.beforeSnapshot.zipEntry -eq $pathUnkOld -and $unknownReport.afterSnapshot.zipEntry -eq $pathUnkNew -and
    $unknownReport.netHeapGrowthMB -eq 15.26
}

Write-Section '=== 11. perf フォルダ配下の非標準名 (perf フォルダを During の根拠にしない) ==='
Import-Module (Join-Path $psModDir 'InputDiscovery.psm1') -Force
$zipMod = Get-Module ZipInputDiscovery
Test-Case 'フォールバック名: perf フォルダだけでは During にせず、ファイル名・他のフォルダ名のフェーズ語は従来どおり使う' {
    $phases = & $zipMod {
        @(
            (Resolve-ZipHeapDumpFileNameFallback -FileName 'heap_20261214_100000.hprof' -NormalizedDirPath 'run01/perf').Phase,
            (Resolve-ZipHeapDumpFileNameFallback -FileName 'heap_20261214_100000.hprof' -NormalizedDirPath 'run01/PERF/hprof').Phase,
            (Resolve-ZipHeapDumpFileNameFallback -FileName 'heap_peak_20261214_100000.hprof' -NormalizedDirPath 'run01/perf').Phase,
            (Resolve-ZipHeapDumpFileNameFallback -FileName 'heap_20261214_100000.hprof' -NormalizedDirPath 'run01/during/perf').Phase,
            (Resolve-ZipHeapDumpFileNameFallback -FileName 'heap_20261214_100000.hprof' -NormalizedDirPath 'run01/after/perf').Phase
        )
    }
    ($phases -join ',') -eq 'Unknown,Unknown,During,During,After'
}
# The three synthetic dumps are stored under perf/ with dated names that carry no phase word.
$zipPerfUnknown = Join-Path $tmpRoot 'perf_unknown_phase.zip'
$perfPaths = @('run01/perf/heap_20261214_103000.hprof', 'run01/perf/heap_20261214_100000.hprof', 'run01/perf/heap_20261214_101500.hprof')
New-TestZip -ZipPath $zipPerfUnknown -Entries @(
    @{ Name = $perfPaths[0]; FilePath = $synAfterHprof },
    @{ Name = $perfPaths[1]; FilePath = $synBeforeHprof },
    @{ Name = $perfPaths[2]; FilePath = (Join-Path $sampleDir '02_during.hprof') }
)
$foundPerf = Find-ZipHeapDumpTargets -ZipPath $zipPerfUnknown
$perfRes = Expand-ZipSelectedTargets -ZipPath $zipPerfUnknown -SelectedTargets @($foundPerf.AllItems) -DestinationRoot (Join-Path $tmpRoot 'extract_perf_unknown')
Test-Case 'perf 配下の日時付き非標準名 3 件は During に固定されず、フェーズ不明 (UnlabeledFiles) として返る' {
    @($foundPerf.AllItems).Count -eq 3 -and @($foundPerf.AllItems | Where-Object { $_.Phase -ne 'Unknown' }).Count -eq 0 -and
    @($perfRes.UnlabeledFiles).Count -eq 3 -and @($perfRes.DuringFiles).Count -eq 0
}
$perfInputs = @(Get-SnapshotInputs -UnlabeledFiles @($perfRes.UnlabeledFiles))
Test-Case 'perf 配下の 3 件はファイル名の日時の古い順に Before / During / After になる' {
    $perfInputs.Count -eq 3 -and
    $perfInputs[0].FileName -eq 'heap_20261214_100000.hprof' -and $perfInputs[0].Phase -eq 'Before' -and
    $perfInputs[1].FileName -eq 'heap_20261214_101500.hprof' -and $perfInputs[1].Phase -eq 'During' -and
    $perfInputs[2].FileName -eq 'heap_20261214_103000.hprof' -and $perfInputs[2].Phase -eq 'After'
}
$perfOut = Join-Path $tmpRoot 'perf-unknown.xlsx'
$perfReport = $null
try {
    & $mainScript -ZipPath $zipPerfUnknown -NoDialog -ExcelEngine OpenXml -ExportJsonSummary -NoCharts -AppPackagePrefixes 'com.example.orderapp.' -OutputPath $perfOut | Out-Null
    $perfReport = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($perfOut, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
}
catch { Write-Host ("  perf 配下 ZIP の解析で例外: {0}" -f $_.Exception.Message) -ForegroundColor Yellow }
Test-Case 'perf 配下の 3 件の E2E: 比較の端点が Before / After と表示され、中間だけが During になる' {
    $null -ne $perfReport -and $perfReport.comparisonMode -eq 'TIME_SERIES' -and $perfReport.hasDuringPhase -and
    $perfReport.beforeSnapshot.phase -eq 'Before' -and $perfReport.beforeSnapshot.zipEntry -eq $perfPaths[1] -and
    $perfReport.afterSnapshot.phase -eq 'After' -and $perfReport.afterSnapshot.zipEntry -eq $perfPaths[0]
}
$zipPerfStrict = Join-Path $tmpRoot 'perf_strict_phase.zip'
New-TestZip -ZipPath $zipPerfStrict -Entries @(
    @{ Name = 'run02/perf/heap_before_20261214_090000.hprof'; Text = 'STRICT_B' },
    @{ Name = 'run02/perf/heap_after_20261214_100000.hprof'; Text = 'STRICT_A' }
)
$foundStrict = Find-ZipHeapDumpTargets -ZipPath $zipPerfStrict
Test-Case 'perf 配下の heap_before_ / heap_after_ 形式は従来どおり Before / After' {
    $its = @($foundStrict.AllItems)
    $its.Count -eq 2 -and $its[0].FileName -eq 'heap_before_20261214_090000.hprof' -and $its[0].Phase -eq 'Before' -and
    $its[1].Phase -eq 'After'
}

$zipCompanionDuring = Join-Path $tmpRoot 'companion_during.zip'
New-TestZip -ZipPath $zipCompanionDuring -Entries @(
    @{ Name = 'run03/heap_before_20261214_090000.hprof'; Text = 'B' },
    @{ Name = 'run03/heap_during_20261214_093000.hprof'; Text = 'D' },
    @{ Name = 'run03/heap_after_20261214_100000.hprof'; Text = 'A' },
    @{ Name = 'run03/before_20261214_090000.txt'; Text = 'HB' },
    @{ Name = 'run03/during_20261214_093000.txt'; Text = 'HD' },
    @{ Name = 'run03/after_20261214_100000.txt'; Text = 'HA' }
)
$foundCompanion = Find-ZipHeapDumpTargets -ZipPath $zipCompanionDuring
Test-Case '同フォルダに標準 Before/After と同居する During ファイル (HPROF/Histogram) を取りこぼさない' {
    $its = @($foundCompanion.AllItems)
    $its.Count -eq 6 -and
    (@($its | Where-Object { $_.Phase -eq 'During' -and $_.SourceType -eq 'HPROF' }).Count -eq 1) -and
    (@($its | Where-Object { $_.Phase -eq 'During' -and $_.SourceType -eq 'HISTOGRAM' }).Count -eq 1)
}

$zipPerfDuring = Join-Path $tmpRoot 'perf_companion_during.zip'
New-TestZip -ZipPath $zipPerfDuring -Entries @(
    @{ Name = 'run04/perf/before/heap_before_20261214_090000.hprof'; Text = 'B' },
    @{ Name = 'run04/perf/during/heap_during_20261214_093000.hprof'; Text = 'D' },
    @{ Name = 'run04/perf/after/heap_after_20261214_100000.hprof'; Text = 'A' }
)
$foundPerfDuring = Find-ZipHeapDumpTargets -ZipPath $zipPerfDuring
Test-Case 'perf 配下のサブフォルダに分かれた Before / During / After を 1 グループにまとめる' {
    $foundPerfDuring.Groups.Count -eq 1 -and
    $foundPerfDuring.Groups[0].BaseDir -eq 'run04/perf' -and
    (@($foundPerfDuring.AllItems | Where-Object { $_.Phase -eq 'During' }).Count -eq 1) -and
    @($foundPerfDuring.AllItems).Count -eq 3
}

$env:HEAP_TOOL_PATHS_FILE = $previousToolPaths
Write-Host ''
Write-Host '=========================================' -ForegroundColor Cyan
Write-Host (" ZIP 機能テスト結果: PASS={0}, FAIL={1}" -f $script:Passed, $script:Failed) -ForegroundColor $(if ($script:Failed -eq 0) { 'Green' } else { 'Red' })
Write-Host '=========================================' -ForegroundColor Cyan

if ($script:Failed -gt 0) { exit 1 }
exit 0
