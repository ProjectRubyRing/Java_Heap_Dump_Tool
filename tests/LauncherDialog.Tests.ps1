#Requires -Version 5.1
<#
.SYNOPSIS
    Analyze-HeapDumps.bat 起動ラッパーおよび GUI 実行設定ランチャーダイアログ (LauncherDialog.psm1) の
    自動テストスイート (JDK・Excel 不要)。

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\tests\LauncherDialog.Tests.ps1
#>
[CmdletBinding()]
param()

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$repoRoot   = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$psModDir   = Join-Path $repoRoot 'src\powershell'
$tmpRoot    = Join-Path $repoRoot 'test-output\launcher_tests'
$mainScript = Join-Path $repoRoot 'Analyze-HeapDumps.ps1'
$batScript  = Join-Path $repoRoot 'Analyze-HeapDumps.bat'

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

function New-HistogramFile {
    param([string]$Path, [object[]]$Rows)
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('12345:')
    [void]$sb.AppendLine(' num     #instances         #bytes  class name (module)')
    [void]$sb.AppendLine('-------------------------------------------------------')
    $i = 1; $ti = [long]0; $tb = [long]0
    foreach ($r in $Rows) {
        [void]$sb.AppendLine(("{0,4}: {1,13} {2,14}  {3}" -f $i, $r[0], $r[1], $r[2]))
        $ti += [long]$r[0]; $tb += [long]$r[1]; $i++
    }
    [void]$sb.AppendLine(("Total {0,13} {1,14}" -f $ti, $tb))
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($false)))
}

function New-SimpleZip {
    param([string]$ZipPath, [hashtable[]]$Entries)
    if (Test-Path -LiteralPath $ZipPath) { Remove-Item -LiteralPath $ZipPath -Force }
    $fs = New-Object System.IO.FileStream($ZipPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create, $false, [System.Text.Encoding]::UTF8)
    try {
        foreach ($ent in $Entries) {
            $ze = $zip.CreateEntry([string]$ent['Name'])
            $es = $ze.Open()
            try {
                if ($ent.ContainsKey('FilePath')) {
                    $b = [System.IO.File]::ReadAllBytes([string]$ent['FilePath'])
                    $es.Write($b, 0, $b.Length)
                }
                else {
                    $b = [System.Text.Encoding]::UTF8.GetBytes([string]$ent['Text'])
                    $es.Write($b, 0, $b.Length)
                }
            }
            finally { $es.Dispose() }
        }
    }
    finally {
        $zip.Dispose()
        $fs.Dispose()
    }
}

function Invoke-Bat {
    param([string[]]$Arguments)
    $prevNoPause = $env:HEAP_TOOL_NO_PAUSE
    $env:HEAP_TOOL_NO_PAUSE = '1'
    $prevEap = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $out = & cmd.exe /c $batScript @Arguments 2>&1 | Out-String
        return [PSCustomObject]@{ ExitCode = $LASTEXITCODE; Output = $out }
    }
    finally {
        $ErrorActionPreference = $prevEap
        if ($null -eq $prevNoPause) { Remove-Item Env:HEAP_TOOL_NO_PAUSE -ErrorAction SilentlyContinue }
        else { $env:HEAP_TOOL_NO_PAUSE = $prevNoPause }
    }
}

Import-Module (Join-Path $psModDir 'LauncherDialog.psm1') -Force -WarningAction Stop

# テスト用フィクスチャ準備
$fixtureDir = Join-Path $tmpRoot 'run (sample & test)'
New-Item -ItemType Directory -Path $fixtureDir -Force | Out-Null

$beforeHisto = Join-Path $fixtureDir '01_before_histogram.txt'
$duringHisto = Join-Path $fixtureDir '02_during_histogram.txt'
$afterHisto  = Join-Path $fixtureDir '03_after_histogram.txt'

New-HistogramFile -Path $beforeHisto -Rows @(
    @(1000,   1000000, 'com.example.orderapp.WarOrderDto'),
    @(5000,   2000000, '[B (java.base@21.0.5)')
)
New-HistogramFile -Path $duringHisto -Rows @(
    @(4000,   4000000, 'com.example.orderapp.WarOrderDto'),
    @(10000,  4000000, '[B (java.base@21.0.5)')
)
New-HistogramFile -Path $afterHisto -Rows @(
    @(3800,   3800000, 'com.example.orderapp.WarOrderDto'),
    @(5200,   2080000, '[B (java.base@21.0.5)')
)

$manifestPath = Join-Path $tmpRoot 'manifest.json'
$manifestObj = [PSCustomObject]@{
    snapshots = @(
        [PSCustomObject]@{ path = $beforeHisto; phase = 'Before'; timestampUtc = '2026-12-15T10:00:00Z' },
        [PSCustomObject]@{ path = $afterHisto;  phase = 'After';  timestampUtc = '2026-12-15T11:00:00Z' }
    )
}
$manifestObj | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $manifestPath -Encoding UTF8

$customCfgPath = Join-Path $tmpRoot 'custom-config.json'
$baseCfg = Get-Content -LiteralPath (Join-Path $repoRoot 'config\analysis-config.sample.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$baseCfg.target.environmentName = 'LauncherDialog-Custom-Env'
$baseCfg.target.appPackagePrefixes = @('com.example.orderapp.')
$baseCfg | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $customCfgPath -Encoding UTF8

$sampleDir = Join-Path $tmpRoot 'synthetic_samples'
& (Join-Path $repoRoot 'scripts\test\Generate-SampleData.ps1') -OutputDir $sampleDir -SyntheticOnly | Out-Null

$zipFixture = Join-Path $tmpRoot 'sample_dumps.zip'
New-SimpleZip -ZipPath $zipFixture -Entries @(
    @{ Name = 'run01/heap_before_20261215_100000.hprof'; FilePath = (Join-Path $sampleDir '01_before.hprof') },
    @{ Name = 'run01/heap_after_20261215_110000.hprof';  FilePath = (Join-Path $sampleDir '03_after.hprof') },
    @{ Name = 'run01/heap_histogram_before_20261215_100005.txt'; FilePath = (Join-Path $sampleDir '01_before_histogram.txt') },
    @{ Name = 'run01/heap_histogram_after_20261215_110005.txt';  FilePath = (Join-Path $sampleDir '03_after_histogram.txt') }
)

Write-Section '=== 1. 純粋ヘルパー関数 (パッケージ解析 / コマンドプレビュー / バリデーション) ==='

$pkgs = @(ConvertFrom-PackagePrefixText -Text " com.example., jp.co.app.; COM.EXAMPLE.`r`norg.demo. , ")
Test-Case 'ConvertFrom-PackagePrefixText: カンマ/セミコロン/改行の分割・トリム・重複排除' {
    $pkgs.Count -eq 3 -and $pkgs[0] -eq 'com.example.' -and $pkgs[1] -eq 'jp.co.app.' -and $pkgs[2] -eq 'org.demo.'
}

$emptyPkgs = @(ConvertFrom-PackagePrefixText -Text '   ')
Test-Case 'ConvertFrom-PackagePrefixText: 空文字は空配列' {
    $emptyPkgs.Count -eq 0
}

$singlePkg = @(ConvertFrom-PackagePrefixText -Text ' com.single. ')
Test-Case 'ConvertFrom-PackagePrefixText: 単一要素も1件配列として返す' {
    $singlePkg.Count -eq 1 -and $singlePkg[0] -eq 'com.single.'
}

$cmdZip = Format-AnalyzerCommandPreview -Parameters @{
    InputMode          = 'Zip'
    ZipPath            = "C:\perf\O'Reilly\dumps.zip"
    NoDialog           = $true
    AppPackagePrefixes = @('com.a.', 'jp.co.b.')
    ConfigPath         = 'C:\cfg\my.json'
    AnalysisMode       = 'Pruned'
    MaxGraphObjects    = 15000000
    Java8Path          = "C:\O'Reilly Java\8\bin\java.exe"
    OutputPath         = 'C:\out\rep.xlsx'
    ExcelEngine        = 'OpenXml'
    NoCharts           = $true
    ExportJsonSummary  = $true
    OpenReport         = $true
    ForceRecompile     = $true
}
Test-Case 'Format-AnalyzerCommandPreview: ZIP モード＋全オプション＋シングルクォートエスケープ' {
    $cmdZip -match "-ZipPath 'C:\\perf\\O''Reilly\\dumps\.zip'" -and
    $cmdZip -match '-NoDialog' -and
    $cmdZip -match "-AppPackagePrefixes 'com\.a\.','jp\.co\.b\.'" -and
    $cmdZip -match "-ConfigPath 'C:\\cfg\\my\.json'" -and
    $cmdZip -match '-AnalysisMode Pruned' -and
    $cmdZip -match '-MaxGraphObjects 15000000' -and
    $cmdZip.Contains("-Java8Path 'C:\O''Reilly Java\8\bin\java.exe'") -and
    $cmdZip -match "-OutputPath 'C:\\out\\rep\.xlsx'" -and
    $cmdZip -match '-ExcelEngine OpenXml' -and
    $cmdZip -match '-NoCharts' -and
    $cmdZip -match '-ExportJsonSummary' -and
    $cmdZip -match '-OpenReport' -and
    $cmdZip -match '-ForceRecompile'
}

$cmdPhase = Format-AnalyzerCommandPreview -Parameters @{
    InputMode   = 'PhaseFiles'
    BeforeFiles = @('C:\a\before.hprof', 'C:\a\before.txt')
    DuringFiles = @('C:\a\during.txt')
    AfterFiles  = @('C:\a\after.hprof')
}
Test-Case 'Format-AnalyzerCommandPreview: フェーズ別ファイル指定の複数ファイル書式' {
    $cmdPhase -match "-BeforeFiles 'C:\\a\\before\.hprof','C:\\a\\before\.txt'" -and
    $cmdPhase -match "-DuringFiles 'C:\\a\\during\.txt'" -and
    $cmdPhase -match "-AfterFiles 'C:\\a\\after\.hprof'"
}

$vZipQuoted = Test-LauncherParameters -Parameters @{ InputMode = 'Zip'; ZipPath = ('"{0}"' -f $zipFixture) }
Test-Case 'Test-LauncherParameters: エクスプローラー「パスのコピー」の二重引用符付きパスを有効として受理' {
    $vZipQuoted.IsValid -eq $true -and $vZipQuoted.InfoMessage -match 'ZIP 解析'
}

$vZipMissing = Test-LauncherParameters -Parameters @{ InputMode = 'Zip'; ZipPath = (Join-Path $tmpRoot 'missing.zip') }
Test-Case 'Test-LauncherParameters: 存在しない ZIP パスはエラー' {
    $vZipMissing.IsValid -eq $false -and $vZipMissing.ErrorMessage -match '見つかりません'
}

$vDirFile = Test-LauncherParameters -Parameters @{ InputMode = 'InputDir'; InputDir = $beforeHisto }
Test-Case 'Test-LauncherParameters: InputDir にファイルパスを指定した場合はエラー' {
    $vDirFile.IsValid -eq $false -and $vDirFile.ErrorMessage -match '入力フォルダが見つかりません'
}

$vPhaseDup = Test-LauncherParameters -Parameters @{
    InputMode   = 'PhaseFiles'
    BeforeFiles = @($beforeHisto)
    AfterFiles  = @($beforeHisto.ToUpperInvariant())
}
Test-Case 'Test-LauncherParameters: Before と After に同一ファイル (大文字小文字違い) で重複エラー' {
    $vPhaseDup.IsValid -eq $false -and $vPhaseDup.ErrorMessage -match '重複指定'
}

$vOutDir = Test-LauncherParameters -Parameters @{
    InputMode  = 'InputDir'
    InputDir   = $fixtureDir
    OutputPath = $fixtureDir
}
Test-Case 'Test-LauncherParameters: OutputPath に既存フォルダを指定した場合はエラー' {
    $vOutDir.IsValid -eq $false -and $vOutDir.ErrorMessage -match 'フォルダではなくファイルパス'
}

$vOutExt = Test-LauncherParameters -Parameters @{
    InputMode  = 'InputDir'
    InputDir   = $fixtureDir
    OutputPath = (Join-Path $tmpRoot 'report.csv')
}
Test-Case 'Test-LauncherParameters: OutputPath の拡張子が .xlsx 以外はエラー' {
    $vOutExt.IsValid -eq $false -and $vOutExt.ErrorMessage -match '\.xlsx'
}

$vBadCfg = Test-LauncherParameters -Parameters @{
    InputMode  = 'InputDir'
    InputDir   = $fixtureDir
    ConfigPath = (Join-Path $tmpRoot 'no_cfg.json')
}
Test-Case 'Test-LauncherParameters: 存在しない ConfigPath はエラー' {
    $vBadCfg.IsValid -eq $false -and $vBadCfg.ErrorMessage -match '設定 JSON が見つかりません'
}

Write-Section '=== 2. Windows Forms ランチャーダイアログ UI イベント検証 (New-AnalyzerLauncherForm) ==='

$form = New-AnalyzerLauncherForm -ScriptRoot $repoRoot -InitialDirectory $tmpRoot
try {
    $form.ShowInTaskbar = $false
    $form.TopMost = $false
    $form.Opacity = 0
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
    $form.Location = New-Object System.Drawing.Point(-32000, -32000)
    $form.Show()
    [System.Windows.Forms.Application]::DoEvents()

    $st = $form.Tag
    Test-Case '初期状態: ZIP タブ選択・解析実行ボタンは常時有効・ガイダンスメッセージ表示' {
        $st.InputTabControl.SelectedIndex -eq 0 -and
        $st.RunButton.Enabled -eq $true -and
        $st.StatusLabel.Text -match 'ZIP ファイルを選択'
    }

    # レイアウト検証: 実行/キャンセル/リセットと各タブの入力欄・ボタンが画面外へはみ出さないこと
    # (固定座標 + Anchor では DPI 拡大時に実行ボタンが画面外へずれていた)
    $isInsideForm = {
        param($ctrl)
        $r = $ctrl.RectangleToScreen($ctrl.ClientRectangle)
        $fr = $form.RectangleToScreen($form.ClientRectangle)
        return ($r.Width -gt 0 -and $r.Height -gt 0 -and $r.Left -ge $fr.Left -and $r.Right -le $fr.Right -and $r.Top -ge $fr.Top -and $r.Bottom -le $fr.Bottom)
    }
    $bottomOk = $true
    foreach ($c in @($st.RunButton, $st.CancelButton, $st.ResetButton)) {
        if (-not (& $isInsideForm $c)) { $bottomOk = $false }
    }
    Test-Case 'レイアウト: 解析実行・キャンセル・リセットボタンがフォーム内に表示される' { $bottomOk }
    $tabLayoutOk = $true
    $tabLayoutMsg = ''
    $tabCtrls = @(
        @($st.ZipPathTextBox, $st.BrowseZipButton),
        @($st.InputDirTextBox, $st.BrowseInputDirButton),
        @($st.BeforeListBox, $st.BeforeAddButton, $st.BeforeClearButton, $st.AfterListBox, $st.AfterClearButton),
        @($st.ManifestPathTextBox, $st.BrowseManifestButton)
    )
    for ($ti = 0; $ti -lt 4; $ti++) {
        $st.InputTabControl.SelectedIndex = $ti
        [System.Windows.Forms.Application]::DoEvents()
        foreach ($c in $tabCtrls[$ti]) {
            $tabPageRect = $st.InputTabControl.SelectedTab.RectangleToScreen($st.InputTabControl.SelectedTab.ClientRectangle)
            $cr = $c.RectangleToScreen($c.ClientRectangle)
            if (-not (& $isInsideForm $c) -or $cr.Right -gt $tabPageRect.Right -or $cr.Bottom -gt $tabPageRect.Bottom) {
                $tabLayoutOk = $false
                $tabLayoutMsg += (' [tab{0}:{1}]' -f $ti, $c.GetType().Name)
            }
        }
    }
    $st.InputTabControl.SelectedIndex = 0
    [System.Windows.Forms.Application]::DoEvents()
    Test-Case ('レイアウト: 全タブの入力欄・ボタンがタブ領域内に収まる' + $tabLayoutMsg) { $tabLayoutOk }

    # 文字の大きさに合わせて拡大された後の高さが画面を超えると、下端の解析実行ボタンに届かない
    $screenHeight = ([System.Windows.Forms.Screen]::AllScreens | ForEach-Object { $_.WorkingArea.Height } | Measure-Object -Maximum).Maximum
    Test-Case ('レイアウト: フォームの高さ {0} が作業領域 {1} に収まる' -f $form.Height, $screenHeight) { $form.Height -le $screenHeight }

    $defaultWidth = $form.Width
    $form.Width = $form.MinimumSize.Width
    [System.Windows.Forms.Application]::DoEvents()
    $analysisGroup = $st.GroupBoxes[1]
    $analysisTable = $analysisGroup.Controls[0]
    $cutOff = @($analysisTable.Controls | Where-Object { $analysisTable.Top + $_.Bottom -gt $analysisGroup.DisplayRectangle.Bottom } | ForEach-Object { $_.Text })
    Test-Case ('レイアウト: 狭い幅で折り返しても、解析オプションの下端が切れない ' + ($cutOff -join ', ')) { $cutOff.Count -eq 0 }
    $form.Width = $defaultWidth
    [System.Windows.Forms.Application]::DoEvents()

    # ZIP パス入力 (二重引用符付き) + NoDialog チェック
    $st.ZipPathTextBox.Text = ('"{0}"' -f $zipFixture)
    $st.NoDialogCheckBox.Checked = $true
    [System.Windows.Forms.Application]::DoEvents()
    $pZip = Get-AnalyzerLauncherParameters -Form $form
    Test-Case 'ZIP タブ入力: 二重引用符除去・NoDialog 反映・解析実行ボタン有効・プレビュー更新' {
        $st.RunButton.Enabled -eq $true -and
        $pZip.InputMode -eq 'Zip' -and
        $pZip.ZipPath -eq $zipFixture -and
        $pZip.NoDialog -eq $true -and
        $st.PreviewTextBox.Text -match '-ZipPath' -and
        $st.PreviewTextBox.Text -match '-NoDialog'
    }

    # レポートと同じくグレーの濃淡だけを使い、入力の状態は色ではなく記号で示す
    $colored = @(Get-ColoredControl $form)
    $okText = $st.StatusLabel.Text
    $st.ZipPathTextBox.Text = Join-Path $tmpRoot 'missing.zip'
    [System.Windows.Forms.Application]::DoEvents()
    $colored += @(Get-ColoredControl $form)
    $problemText = $st.StatusLabel.Text
    $st.ZipPathTextBox.Text = ('"{0}"' -f $zipFixture)
    [System.Windows.Forms.Application]::DoEvents()
    Test-Case ('配色: 入力の状態によらずグレーの濃淡だけを使い、✓ と ⚠ で区別する ' + ($colored -join ', ')) {
        $colored.Count -eq 0 -and $okText.StartsWith('✓') -and $problemText.StartsWith('⚠')
    }

    # InputDir タブへ切替 → 前の ZIP パスは抽出結果に混入しないこと
    $st.InputTabControl.SelectedIndex = 1
    [System.Windows.Forms.Application]::DoEvents()
    $pEmptyDir = Get-AnalyzerLauncherParameters -Form $form
    Test-Case 'フォルダタブへ切替: 未入力時も解析実行は常時有効・ZIP 値が混入しない' {
        $st.RunButton.Enabled -eq $true -and
        $pEmptyDir.InputMode -eq 'InputDir' -and
        [string]::IsNullOrEmpty($pEmptyDir.ZipPath)
    }

    $st.InputDirTextBox.Text = $fixtureDir
    $st.RecurseCheckBox.Checked = $true
    [System.Windows.Forms.Application]::DoEvents()
    $pDir = Get-AnalyzerLauncherParameters -Form $form
    Test-Case 'フォルダタブ入力: InputDir + Recurse 有効・コマンドプレビュー反映' {
        $st.RunButton.Enabled -eq $true -and
        $pDir.InputDir -eq $fixtureDir -and
        $pDir.Recurse -eq $true -and
        $st.PreviewTextBox.Text -match '-InputDir' -and
        $st.PreviewTextBox.Text -match '-Recurse'
    }

    # フェーズ別ファイル指定タブ
    $st.InputTabControl.SelectedIndex = 2
    & $st.AddFilesToList $st $st.BeforeListBox @($beforeHisto, $beforeHisto) # 重複追加は1件になる
    & $st.AddFilesToList $st $st.DuringListBox @($duringHisto)
    & $st.AddFilesToList $st $st.AfterListBox  @($afterHisto)
    & $st.RefreshUi $st
    [System.Windows.Forms.Application]::DoEvents()
    $pPhase = Get-AnalyzerLauncherParameters -Form $form
    Test-Case 'フェーズ別指定タブ: 重複追加排除・Before/During/After 抽出・時系列比較メッセージ' {
        $st.RunButton.Enabled -eq $true -and
        @($pPhase.BeforeFiles).Count -eq 1 -and
        @($pPhase.DuringFiles).Count -eq 1 -and
        @($pPhase.AfterFiles).Count -eq 1 -and
        $st.StatusLabel.Text -match '時系列比較'
    }

    # During を削除 → 2時点比較へ変化すること
    $st.DuringClearButton.PerformClick()
    [System.Windows.Forms.Application]::DoEvents()
    $pPhase2 = Get-AnalyzerLauncherParameters -Form $form
    Test-Case 'フェーズ別指定: During クリアボタンで 2時点比較 (Before → After) に切り替わる' {
        @($pPhase2.DuringFiles).Count -eq 0 -and
        $st.RunButton.Enabled -eq $true -and
        $st.StatusLabel.Text -match '2時点比較'
    }

    # Before の項目を選択して削除ボタン
    $st.BeforeListBox.SetSelected(0, $true)
    $st.BeforeRemoveButton.PerformClick()
    [System.Windows.Forms.Application]::DoEvents()
    $pPhase1 = Get-AnalyzerLauncherParameters -Form $form
    Test-Case 'フェーズ別指定: Before 削除ボタンで選択項目が除去され単一スナップショット表示' {
        @($pPhase1.BeforeFiles).Count -eq 0 -and
        @($pPhase1.AfterFiles).Count -eq 1 -and
        $st.StatusLabel.Text -match '単一スナップショット'
    }

    # マニフェストタブ + 解析オプション・出力オプション全般
    $st.InputTabControl.SelectedIndex = 3
    $st.ManifestPathTextBox.Text = $manifestPath
    $st.AppPackagesTextBox.Text = 'com.example.orderapp., jp.co.demo.'
    $st.ConfigPathTextBox.Text = $customCfgPath
    $st.AnalysisModeCombo.SelectedIndex = 3 # Pruned
    $st.MaxGraphObjectsCheckBox.Checked = $true
    $st.MaxGraphObjectsNumeric.Value = [decimal]12345678
    $st.ForceRecompileCheckBox.Checked = $true
    $st.OutputPathTextBox.Text = (Join-Path $tmpRoot 'ui_out.xlsx')
    $st.ExcelEngineCombo.SelectedIndex = 3 # OpenXml
    $st.NoChartsCheckBox.Checked = $true
    $st.ExportJsonCheckBox.Checked = $true
    $st.OpenReportCheckBox.Checked = $true
    [System.Windows.Forms.Application]::DoEvents()

    $pAll = Get-AnalyzerLauncherParameters -Form $form
    Test-Case 'マニフェスト＋全解析・出力オプション: すべての値が正確に抽出される' {
        $st.RunButton.Enabled -eq $true -and
        $pAll.InputMode -eq 'Manifest' -and
        $pAll.ManifestPath -eq $manifestPath -and
        @($pAll.AppPackagePrefixes).Count -eq 2 -and
        $pAll.AppPackagePrefixes[0] -eq 'com.example.orderapp.' -and
        $pAll.ConfigPath -eq $customCfgPath -and
        $pAll.AnalysisMode -eq 'Pruned' -and
        $st.MaxGraphObjectsNumeric.Enabled -eq $true -and
        $pAll.MaxGraphObjects -eq 12345678 -and
        $pAll.ForceRecompile -eq $true -and
        $pAll.OutputPath -eq (Join-Path $tmpRoot 'ui_out.xlsx') -and
        $pAll.ExcelEngine -eq 'OpenXml' -and
        $pAll.NoCharts -eq $true -and
        $pAll.ExportJsonSummary -eq $true -and
        $pAll.OpenReport -eq $true
    }

    $missingJava = Join-Path $tmpRoot 'missing Java 8\bin\java.exe'
    $st.Java8PathTextBox.Text = '"' + $missingJava + '"'
    [System.Windows.Forms.Application]::DoEvents()
    Test-Case 'Java 8 未検出でも警告を表示し、通常分析を開始できる' {
        $st.RunButton.Enabled -and $st.Java8HintLabel.Text -match '通常の分析だけ' -and
        $st.StatusLabel.Text -match 'jhat' -and $st.PreviewTextBox.Text.Contains('-Java8Path') -and
        (Get-AnalyzerLauncherParameters -Form $form).Java8Path -eq $missingJava
    }

    # リセットボタン
    $st.ResetButton.PerformClick()
    [System.Windows.Forms.Application]::DoEvents()
    $pReset = Get-AnalyzerLauncherParameters -Form $form
    Test-Case 'リセットボタン: 全項目が初期値へ戻る (解析実行ボタンは常時有効のまま)' {
        $st.InputTabControl.SelectedIndex -eq 0 -and
        $st.RunButton.Enabled -eq $true -and
        [string]::IsNullOrEmpty($pReset.ZipPath) -and
        [string]::IsNullOrEmpty($pReset.ConfigPath) -and
        [string]::IsNullOrEmpty($pReset.Java8Path) -and
        [string]::IsNullOrEmpty($pReset.AnalysisMode) -and
        $pReset.MaxGraphObjects -eq 0 -and
        $st.MaxGraphObjectsNumeric.Enabled -eq $false -and
        [string]::IsNullOrEmpty($pReset.ExcelEngine) -and
        $pReset.OpenReport -eq $false -and
        $pReset.ExportJsonSummary -eq $false -and
        $pReset.NoCharts -eq $false -and
        $pReset.ForceRecompile -eq $false
    }

    # 未入力状態のまま DialogResult=OK で閉じようとしても FormClosing でキャンセルされること
    $form.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $form.Close()
    [System.Windows.Forms.Application]::DoEvents()
    Test-Case 'FormClosing ガード: 未入力状態で OK 確定しても閉じず実行を阻止する' {
        $form.IsDisposed -eq $false -and $form.Visible -eq $true -and $st.RunButton.Enabled -eq $true
    }
    $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
}
finally {
    $form.Close()
    if ($null -ne $form.Tag -and $null -ne $form.Tag.ToolTip) { $form.Tag.ToolTip.Dispose() }
    $form.Dispose()
}

Write-Section '=== 3. InitialOptions プリフィル検証 (CLI・ドラッグ＆ドロップ引き継ぎ) ==='

$initForm = New-AnalyzerLauncherForm -ScriptRoot $repoRoot -InitialOptions @{
    InputDir           = $fixtureDir
    Recurse            = $true
    AppPackagePrefixes = @('com.example.orderapp.')
    ConfigPath         = $customCfgPath
    AnalysisMode       = 'Streaming'
    MaxGraphObjects    = 50000
    ExcelEngine        = 'Auto'
    ExportJsonSummary  = $true
    NoCharts           = $true
    OpenReport         = $true
    ForceRecompile     = $true
}
try {
    $pInit = Get-AnalyzerLauncherParameters -Form $initForm
    Test-Case 'InitialOptions (InputDir + 全オプション): 該当タブ自動選択・全値復元・実行可能状態' {
        $initForm.Tag.InputTabControl.SelectedIndex -eq 1 -and
        $initForm.Tag.RunButton.Enabled -eq $true -and
        $pInit.InputDir -eq $fixtureDir -and
        $pInit.Recurse -eq $true -and
        $pInit.AnalysisMode -eq 'Streaming' -and
        $pInit.MaxGraphObjects -eq 50000 -and
        $pInit.ExcelEngine -eq 'Auto' -and
        $pInit.ExportJsonSummary -eq $true -and
        $pInit.NoCharts -eq $true -and
        $pInit.OpenReport -eq $true -and
        $pInit.ForceRecompile -eq $true
    }
}
finally {
    if ($null -ne $initForm.Tag -and $null -ne $initForm.Tag.ToolTip) { $initForm.Tag.ToolTip.Dispose() }
    $initForm.Dispose()
}

$initPhaseForm = New-AnalyzerLauncherForm -ScriptRoot $repoRoot -InitialOptions @{
    BeforeFiles = @($beforeHisto)
    AfterFiles  = @($afterHisto)
}
try {
    $pInitPhase = Get-AnalyzerLauncherParameters -Form $initPhaseForm
    Test-Case 'InitialOptions (BeforeFiles + AfterFiles): フェーズ別タブ自動選択・2時点比較準備完了' {
        $initPhaseForm.Tag.InputTabControl.SelectedIndex -eq 2 -and
        $initPhaseForm.Tag.RunButton.Enabled -eq $true -and
        @($pInitPhase.BeforeFiles).Count -eq 1 -and
        @($pInitPhase.AfterFiles).Count -eq 1
    }
}
finally {
    if ($null -ne $initPhaseForm.Tag -and $null -ne $initPhaseForm.Tag.ToolTip) { $initPhaseForm.Tag.ToolTip.Dispose() }
    $initPhaseForm.Dispose()
}

$t3a = Join-Path $tmpRoot 'heap_after_20261214_100000.txt'
$t3b = Join-Path $tmpRoot 'heap_before_20261214_103000.txt'
$t3c = Join-Path $tmpRoot 'heap_after_20261214_110000.txt'
foreach ($tf in @($t3a, $t3b, $t3c)) { Copy-Item -LiteralPath $beforeHisto -Destination $tf -Force }
$vDatedTriple = Test-LauncherParameters -Parameters ([PSCustomObject]@{
    InputMode   = 'PhaseFiles'
    BeforeFiles = @($t3b)
    DuringFiles = @()
    AfterFiles  = @($t3a, $t3c)
})
Test-Case 'Test-LauncherParameters: 日時付き before/after 同種3件は 3時点比較 (ファイル名の日時順) と表示する' {
    $vDatedTriple.IsValid -and $vDatedTriple.InfoMessage -match '3時点比較 \(ファイル名の日時順\)'
}

Write-Section '=== 4. Analyze-HeapDumps.bat 経由 E2E 検証 (CLI パススルー・特殊パス・エラー伝播) ==='

$batOutDir = Join-Path $tmpRoot 'bat_dir_report.xlsx'
$resBatDir = Invoke-Bat -Arguments @(
    '-InputDir', $fixtureDir,
    '-AppPackagePrefixes', 'com.example.orderapp.',
    '-ExcelEngine', 'OpenXml',
    '-OutputPath', $batOutDir,
    '-ExportJsonSummary'
)
$batDirJsonPath = [System.IO.Path]::ChangeExtension($batOutDir, '.summary.json')
$batDirJson = if (Test-Path -LiteralPath $batDirJsonPath) { Get-Content -LiteralPath $batDirJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
Test-Case 'bat 経由 E2E (スペース・括弧・& を含む InputDir + OpenXml + JSON): 終了コード 0・TIME_SERIES 生成' {
    $resBatDir.ExitCode -eq 0 -and
    (Test-Path -LiteralPath $batOutDir) -and
    $null -ne $batDirJson -and
    $batDirJson.comparisonMode -eq 'TIME_SERIES'
}

$batOutZip = Join-Path $tmpRoot 'bat_zip_report.xlsx'
$resBatZip = Invoke-Bat -Arguments @(
    '-ZipPath', $zipFixture,
    '-NoDialog',
    '-AppPackagePrefixes', 'com.example.orderapp.',
    '-ExcelEngine', 'OpenXml',
    '-OutputPath', $batOutZip,
    '-ExportJsonSummary'
)
$batZipJsonPath = [System.IO.Path]::ChangeExtension($batOutZip, '.summary.json')
$batZipJson = if (Test-Path -LiteralPath $batZipJsonPath) { Get-Content -LiteralPath $batZipJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
Test-Case 'bat 経由 E2E (ZipPath + NoDialog): 終了コード 0・order-app.war 検出・BEFORE_AFTER' {
    $resBatZip.ExitCode -eq 0 -and
    (Test-Path -LiteralPath $batOutZip) -and
    $null -ne $batZipJson -and
    $batZipJson.comparisonMode -eq 'BEFORE_AFTER' -and
    (@($batZipJson.detectedWars) -contains 'order-app.war')
}

$batOutManifest = Join-Path $tmpRoot 'bat_manifest_report.xlsx'
$resBatManifest = Invoke-Bat -Arguments @(
    '-ManifestPath', $manifestPath,
    '-ConfigPath', $customCfgPath,
    '-ExcelEngine', 'OpenXml',
    '-NoCharts',
    '-OutputPath', $batOutManifest,
    '-ExportJsonSummary'
)
$batManJsonPath = [System.IO.Path]::ChangeExtension($batOutManifest, '.summary.json')
$batManJson = if (Test-Path -LiteralPath $batManJsonPath) { Get-Content -LiteralPath $batManJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
Test-Case 'bat 経由 E2E (ManifestPath + カスタム ConfigPath + NoCharts): カスタム設定環境名が反映される' {
    $resBatManifest.ExitCode -eq 0 -and
    (Test-Path -LiteralPath $batOutManifest) -and
    $null -ne $batManJson -and
    $batManJson.environment -eq 'LauncherDialog-Custom-Env' -and
    $batManJson.comparisonMode -eq 'BEFORE_AFTER'
}

$resBatErr = Invoke-Bat -Arguments @('-ZipPath', (Join-Path $tmpRoot 'no_such.zip'), '-NoDialog', '-ExcelEngine', 'OpenXml')
Test-Case 'bat 経由異常系: 存在しない ZIP 指定で非 0 終了コードが正しく伝播する' {
    $resBatErr.ExitCode -ne 0 -and $resBatErr.Output -match '見つかりません'
}

$resBatNoInput = Invoke-Bat -Arguments @('-NoDialog')
Test-Case 'bat 経由異常系: -NoDialog のみ (入力なし) はダイアログを出さず非 0 終了' {
    $resBatNoInput.ExitCode -ne 0 -and $resBatNoInput.Output -match '見つかりませんでした'
}

Write-Section '=== 5. ダイアログ選択値 -> Analyze-HeapDumps.ps1 実行ラウンドトリップ検証 ==='

$rtForm = New-AnalyzerLauncherForm -ScriptRoot $repoRoot
$rtOutXlsx = Join-Path $tmpRoot 'roundtrip_report.xlsx'
try {
    $rtForm.Tag.InputTabControl.SelectedIndex = 2 # PhaseFiles
    & $rtForm.Tag.AddFilesToList $rtForm.Tag $rtForm.Tag.BeforeListBox @($beforeHisto)
    & $rtForm.Tag.AddFilesToList $rtForm.Tag $rtForm.Tag.AfterListBox  @($afterHisto)
    $rtForm.Tag.ConfigPathTextBox.Text = $customCfgPath
    $rtForm.Tag.AppPackagesTextBox.Text = 'com.example.orderapp.'
    $rtForm.Tag.ExcelEngineCombo.SelectedIndex = 3 # OpenXml
    $rtForm.Tag.OutputPathTextBox.Text = $rtOutXlsx
    $rtForm.Tag.ExportJsonCheckBox.Checked = $true
    & $rtForm.Tag.RefreshUi $rtForm.Tag

    $extracted = Get-AnalyzerLauncherParameters -Form $rtForm
}
finally {
    if ($null -ne $rtForm.Tag -and $null -ne $rtForm.Tag.ToolTip) { $rtForm.Tag.ToolTip.Dispose() }
    $rtForm.Dispose()
}

$splat = @{
    BeforeFiles        = $extracted.BeforeFiles
    AfterFiles         = $extracted.AfterFiles
    ConfigPath         = $extracted.ConfigPath
    AppPackagePrefixes = $extracted.AppPackagePrefixes
    ExcelEngine        = $extracted.ExcelEngine
    OutputPath         = $extracted.OutputPath
    ExportJsonSummary  = $extracted.ExportJsonSummary
}
& $mainScript @splat | Out-Null
$rtJsonPath = [System.IO.Path]::ChangeExtension($rtOutXlsx, '.summary.json')
$rtJson = if (Test-Path -LiteralPath $rtJsonPath) { Get-Content -LiteralPath $rtJsonPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
Test-Case 'GUI 選択パラメータ -> Analyze-HeapDumps.ps1 実行: Excel・JSON 生成・カスタム ConfigPath 反映' {
    (Test-Path -LiteralPath $rtOutXlsx) -and
    $null -ne $rtJson -and
    $rtJson.environment -eq 'LauncherDialog-Custom-Env' -and
    $rtJson.comparisonMode -eq 'BEFORE_AFTER'
}

Write-Section '=== 6. 文字コード・改行コード整合性検証 ==='

$batBytes = [System.IO.File]::ReadAllBytes($batScript)
$batHasBom = ($batBytes.Length -ge 3 -and $batBytes[0] -eq 0xEF -and $batBytes[1] -eq 0xBB -and $batBytes[2] -eq 0xBF)
$batAsciiOnly = ($null -eq ($batBytes | Where-Object { $_ -gt 127 }))
$batText = [System.IO.File]::ReadAllText($batScript)
Test-Case 'Analyze-HeapDumps.bat: BOM なし・純粋 ASCII・CRLF' {
    (-not $batHasBom) -and $batAsciiOnly -and $batText.Contains("`r`n")
}

$psFiles = @(
    $mainScript,
    (Join-Path $psModDir 'LauncherDialog.psm1'),
    (Join-Path $psModDir 'ToolPathSettings.psm1'),
    (Join-Path $repoRoot 'tests\LauncherDialog.Tests.ps1')
)
$allPsValid = $true
foreach ($pf in $psFiles) {
    $b = [System.IO.File]::ReadAllBytes($pf)
    $hasBom = ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF)
    $t = [System.IO.File]::ReadAllText($pf)
    if (-not $hasBom -or (-not $t.Contains("`r`n"))) { $allPsValid = $false }
}
Test-Case 'PowerShell スクリプト/モジュール: Windows PowerShell 5.1 向け UTF-8 BOM + CRLF' {
    $allPsValid
}

$env:HEAP_TOOL_PATHS_FILE = $previousToolPaths
Write-Host ''
Write-Host '=========================================' -ForegroundColor Cyan
Write-Host (" ランチャー・BAT テスト結果: PASS={0}, FAIL={1}" -f $script:Passed, $script:Failed) -ForegroundColor $(if ($script:Failed -eq 0) { 'Green' } else { 'Red' })
Write-Host '=========================================' -ForegroundColor Cyan

if ($script:Failed -gt 0) { exit 1 }
exit 0
