#Requires -Version 5.1
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'SnapshotFileName.ps1')
. (Join-Path $PSScriptRoot 'DialogStyle.ps1')
Import-Module (Join-Path $PSScriptRoot 'Java8JhatRunner.psm1') -Scope Local
Import-Module (Join-Path $PSScriptRoot 'EclipseMatRunner.psm1') -Scope Local
Import-Module (Join-Path $PSScriptRoot 'ToolPathSettings.psm1') -Scope Local

function Get-LauncherSafeCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    if ($Value -is [System.Collections.ICollection]) { return $Value.Count }
    $p = $Value.PSObject.Properties['Count']
    if ($null -ne $p -and $null -ne $p.Value) { return [int]$p.Value }
    return @($Value).Count
}

<#
.SYNOPSIS
    Analyze-HeapDumps.ps1 のコマンドライン機能を選択・設定して実行できる
    Windows Forms ランチャーダイアログモジュール。

.DESCRIPTION
    Analyze-HeapDumps.bat のダブルクリック時や Analyze-HeapDumps.ps1 -Interactive 起動時に
    コマンドラインで指定可能なすべての入力方式・解析オプション・出力オプションを GUI で選択し、
    バリデーションと実行コマンドプレビューを確認した上で解析処理へ引き渡します。
#>

function ConvertTo-TrimmedPath {
    param([string]$RawPath)
    if ([string]::IsNullOrWhiteSpace($RawPath)) { return '' }
    $p = $RawPath.Trim()
    if ($p.Length -ge 2 -and $p.StartsWith('"') -and $p.EndsWith('"')) {
        $p = $p.Substring(1, $p.Length - 2).Trim()
    }
    return $p
}

function Get-SafeParentDirectory {
    param([string]$PathValue)
    if ([string]::IsNullOrWhiteSpace($PathValue)) { return '' }
    try {
        $p = Split-Path -Parent $PathValue
        if (-not [string]::IsNullOrWhiteSpace($p) -and (Test-Path -LiteralPath $p -PathType Container)) {
            return $p
        }
    }
    catch {}
    return ''
}

function Get-LauncherOptionValue {
    param(
        $Options,
        [Parameter(Mandatory = $true)]
        [string]$Name,
        $Default = $null
    )
    if ($null -eq $Options) { return $Default }
    if ($Options -is [System.Collections.IDictionary]) {
        if ($Options.Contains($Name)) { return $Options[$Name] }
        return $Default
    }
    $prop = $Options.PSObject.Properties[$Name]
    if ($null -ne $prop) { return $prop.Value }
    return $Default
}

function ConvertFrom-PackagePrefixText {
    <#
    .SYNOPSIS
        カンマ・セミコロン・改行区切りのパッケージプレフィックス文字列を文字列配列へ正規化する。
    #>
    [CmdletBinding()]
    param(
        [string]$Text = ''
    )
    if ([string]::IsNullOrWhiteSpace($Text)) { return @() }

    $parts = $Text -split '[,;\r\n]+'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $list = New-Object 'System.Collections.Generic.List[string]'
    foreach ($raw in $parts) {
        $trimmed = $raw.Trim()
        if ([string]::IsNullOrEmpty($trimmed)) { continue }
        if ($seen.Add($trimmed)) {
            $list.Add($trimmed)
        }
    }
    return $list.ToArray()
}

function Format-PowerShellSingleQuoted {
    param([string]$Value)
    if ($null -eq $Value) { return "''" }
    return ("'{0}'" -f $Value.Replace("'", "''"))
}

function Format-AnalyzerCommandPreview {
    <#
    .SYNOPSIS
        ランチャーダイアログの選択内容から Analyze-HeapDumps.ps1 の等価 CLI コマンド文字列を生成する。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Parameters,

        [string]$ScriptName = '.\Analyze-HeapDumps.ps1'
    )

    $tokens = New-Object 'System.Collections.Generic.List[string]'
    $tokens.Add($ScriptName)

    $mode = [string](Get-LauncherOptionValue -Options $Parameters -Name 'InputMode' -Default 'Zip')
    $zipPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'ZipPath' -Default ''))
    $noDialog = [bool](Get-LauncherOptionValue -Options $Parameters -Name 'NoDialog' -Default $false)
    $inputDir = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'InputDir' -Default ''))
    $recurse = [bool](Get-LauncherOptionValue -Options $Parameters -Name 'Recurse' -Default $false)
    $beforeFiles = @((Get-LauncherOptionValue -Options $Parameters -Name 'BeforeFiles' -Default @()) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    $duringFiles = @((Get-LauncherOptionValue -Options $Parameters -Name 'DuringFiles' -Default @()) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    $afterFiles = @((Get-LauncherOptionValue -Options $Parameters -Name 'AfterFiles' -Default @()) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    $manifestPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'ManifestPath' -Default ''))

    switch ($mode) {
        'Zip' {
            if (-not [string]::IsNullOrEmpty($zipPath)) {
                $tokens.Add('-ZipPath')
                $tokens.Add((Format-PowerShellSingleQuoted $zipPath))
            }
            if ($noDialog) {
                $tokens.Add('-NoDialog')
            }
        }
        'InputDir' {
            if (-not [string]::IsNullOrEmpty($inputDir)) {
                $tokens.Add('-InputDir')
                $tokens.Add((Format-PowerShellSingleQuoted $inputDir))
            }
            if ($recurse) {
                $tokens.Add('-Recurse')
            }
        }
        'PhaseFiles' {
            if ((Get-LauncherSafeCount $beforeFiles) -gt 0) {
                $tokens.Add('-BeforeFiles')
                $tokens.Add((($beforeFiles | ForEach-Object { Format-PowerShellSingleQuoted (ConvertTo-TrimmedPath ([string]$_)) }) -join ','))
            }
            if ((Get-LauncherSafeCount $duringFiles) -gt 0) {
                $tokens.Add('-DuringFiles')
                $tokens.Add((($duringFiles | ForEach-Object { Format-PowerShellSingleQuoted (ConvertTo-TrimmedPath ([string]$_)) }) -join ','))
            }
            if ((Get-LauncherSafeCount $afterFiles) -gt 0) {
                $tokens.Add('-AfterFiles')
                $tokens.Add((($afterFiles | ForEach-Object { Format-PowerShellSingleQuoted (ConvertTo-TrimmedPath ([string]$_)) }) -join ','))
            }
        }
        'Manifest' {
            if (-not [string]::IsNullOrEmpty($manifestPath)) {
                $tokens.Add('-ManifestPath')
                $tokens.Add((Format-PowerShellSingleQuoted $manifestPath))
            }
        }
    }

    $prefixes = @((Get-LauncherOptionValue -Options $Parameters -Name 'AppPackagePrefixes' -Default @()) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
    if ((Get-LauncherSafeCount $prefixes) -gt 0) {
        $tokens.Add('-AppPackagePrefixes')
        $tokens.Add((($prefixes | ForEach-Object { Format-PowerShellSingleQuoted ([string]$_) }) -join ','))
    }

    $configPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'ConfigPath' -Default ''))
    if (-not [string]::IsNullOrEmpty($configPath)) {
        $tokens.Add('-ConfigPath')
        $tokens.Add((Format-PowerShellSingleQuoted $configPath))
    }

    $analysisMode = [string](Get-LauncherOptionValue -Options $Parameters -Name 'AnalysisMode' -Default '')
    if (-not [string]::IsNullOrEmpty($analysisMode)) {
        $tokens.Add('-AnalysisMode')
        $tokens.Add($analysisMode)
    }

    $maxGraphObjects = [int](Get-LauncherOptionValue -Options $Parameters -Name 'MaxGraphObjects' -Default 0)
    if ($maxGraphObjects -gt 0) {
        $tokens.Add('-MaxGraphObjects')
        $tokens.Add([string]$maxGraphObjects)
    }

    $clearedPaths = @(Get-LauncherOptionValue -Options $Parameters -Name 'ClearedToolPaths' -Default @())
    foreach ($name in 'EclipseMatPath', 'Java8Path') {
        $toolPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name $name -Default ''))
        if (-not [string]::IsNullOrEmpty($toolPath) -or $name -in $clearedPaths) {
            $tokens.Add("-$name")
            $tokens.Add((Format-PowerShellSingleQuoted $toolPath))
        }
    }

    $outputPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'OutputPath' -Default ''))
    if (-not [string]::IsNullOrEmpty($outputPath)) {
        $tokens.Add('-OutputPath')
        $tokens.Add((Format-PowerShellSingleQuoted $outputPath))
    }

    $excelEngine = [string](Get-LauncherOptionValue -Options $Parameters -Name 'ExcelEngine' -Default '')
    if (-not [string]::IsNullOrEmpty($excelEngine)) {
        $tokens.Add('-ExcelEngine')
        $tokens.Add($excelEngine)
    }

    if ([bool](Get-LauncherOptionValue -Options $Parameters -Name 'NoCharts' -Default $false)) {
        $tokens.Add('-NoCharts')
    }
    if ([bool](Get-LauncherOptionValue -Options $Parameters -Name 'ExportJsonSummary' -Default $false)) {
        $tokens.Add('-ExportJsonSummary')
    }
    if ([bool](Get-LauncherOptionValue -Options $Parameters -Name 'OpenReport' -Default $false)) {
        $tokens.Add('-OpenReport')
    }
    if ([bool](Get-LauncherOptionValue -Options $Parameters -Name 'ForceRecompile' -Default $false)) {
        $tokens.Add('-ForceRecompile')
    }

    return ($tokens -join ' ')
}

function Test-LauncherPathSyntax {
    param([string]$PathValue)
    if ([string]::IsNullOrWhiteSpace($PathValue)) { return $true }
    $invalidPathChars = [System.IO.Path]::GetInvalidPathChars()
    if ($PathValue.IndexOfAny($invalidPathChars) -ge 0) { return $false }
    if ($PathValue.IndexOfAny([char[]]@('*', '?', '"', '<', '>', '|')) -ge 0) { return $false }
    try {
        $leaf = [System.IO.Path]::GetFileName($PathValue)
        if (-not [string]::IsNullOrEmpty($leaf)) {
            $invalidFileChars = [System.IO.Path]::GetInvalidFileNameChars()
            if ($leaf.IndexOfAny($invalidFileChars) -ge 0) { return $false }
        }
        [void][System.IO.Path]::GetFullPath($PathValue)
        return $true
    }
    catch {
        return $false
    }
}

function Test-LauncherParameters {
    <#
    .SYNOPSIS
        ランチャーダイアログの入力・オプション値を検証し、実行可否と状態メッセージを返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Parameters
    )

    $mode = [string](Get-LauncherOptionValue -Options $Parameters -Name 'InputMode' -Default 'Zip')
    $infoMsg = ''

    switch ($mode) {
        'Zip' {
            $zipPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'ZipPath' -Default ''))
            if ([string]::IsNullOrEmpty($zipPath)) {
                return [PSCustomObject]@{ IsValid = $false; ErrorMessage = 'ZIP ファイルを選択してください。'; InfoMessage = '' }
            }
            if (-not (Test-LauncherPathSyntax -PathValue $zipPath) -or (-not (Test-Path -LiteralPath $zipPath -PathType Leaf))) {
                return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('指定された ZIP ファイルが見つかりません: {0}' -f $zipPath); InfoMessage = '' }
            }
            $noDlg = [bool](Get-LauncherOptionValue -Options $Parameters -Name 'NoDialog' -Default $false)
            if ($noDlg) {
                $infoMsg = '準備完了: ZIP 解析 (先頭フォルダを自動選択)'
            }
            else {
                $infoMsg = '準備完了: ZIP 解析 (実行後に ZIP 内ファイル選択ダイアログを表示)'
            }
        }
        'InputDir' {
            $inputDir = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'InputDir' -Default ''))
            if ([string]::IsNullOrEmpty($inputDir)) {
                return [PSCustomObject]@{ IsValid = $false; ErrorMessage = '入力フォルダを選択してください。'; InfoMessage = '' }
            }
            if (-not (Test-LauncherPathSyntax -PathValue $inputDir) -or (-not (Test-Path -LiteralPath $inputDir -PathType Container))) {
                return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('指定された入力フォルダが見つかりません: {0}' -f $inputDir); InfoMessage = '' }
            }
            $rec = [bool](Get-LauncherOptionValue -Options $Parameters -Name 'Recurse' -Default $false)
            $infoMsg = if ($rec) { '準備完了: フォルダ自動認識 (サブフォルダ含む)' } else { '準備完了: フォルダ自動認識' }
        }
        'PhaseFiles' {
            $bFiles = @((Get-LauncherOptionValue -Options $Parameters -Name 'BeforeFiles' -Default @()) | ForEach-Object { ConvertTo-TrimmedPath ([string]$_) } | Where-Object { -not [string]::IsNullOrEmpty($_) })
            $dFiles = @((Get-LauncherOptionValue -Options $Parameters -Name 'DuringFiles' -Default @()) | ForEach-Object { ConvertTo-TrimmedPath ([string]$_) } | Where-Object { -not [string]::IsNullOrEmpty($_) })
            $aFiles = @((Get-LauncherOptionValue -Options $Parameters -Name 'AfterFiles' -Default @()) | ForEach-Object { ConvertTo-TrimmedPath ([string]$_) } | Where-Object { -not [string]::IsNullOrEmpty($_) })

            $allFiles = @($bFiles + $dFiles + $aFiles)
            if ((Get-LauncherSafeCount $allFiles) -eq 0) {
                return [PSCustomObject]@{ IsValid = $false; ErrorMessage = 'Before / During / After のいずれかに 1 件以上のファイルを追加してください。'; InfoMessage = '' }
            }

            $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($fp in $allFiles) {
                if (-not (Test-LauncherPathSyntax -PathValue $fp)) {
                    return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('ファイルパスが不正です: {0}' -f $fp); InfoMessage = '' }
                }
                $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($fp)
                if (-not $seen.Add($full)) {
                    return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('同一のファイルが重複指定されています: {0}' -f $full); InfoMessage = '' }
                }
            }
            foreach ($fp in $allFiles) {
                if (-not (Test-Path -LiteralPath $fp -PathType Leaf)) {
                    return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('指定されたファイルが見つかりません: {0}' -f $fp); InfoMessage = '' }
                }
            }

            $isDatedTriple = $false
            if ((Get-LauncherSafeCount $allFiles) -eq 3 -and (Get-LauncherSafeCount $dFiles) -eq 0) {
                $hprofCnt = 0
                $tsSet = New-Object 'System.Collections.Generic.HashSet[long]'
                $allDatedBA = $true
                foreach ($fp in $allFiles) {
                    $fn = [System.IO.Path]::GetFileName($fp)
                    if ($fn -match '\.(hprof|hprof\.gz)$') { $hprofCnt++ }
                    $fnTs = Resolve-TimestampFromName -FileName $fn
                    if ($null -eq $fnTs -or ($fn -notmatch '(?i)(before|after)') -or (-not $tsSet.Add($fnTs.Ticks))) {
                        $allDatedBA = $false
                        break
                    }
                }
                if ($allDatedBA -and ($hprofCnt -eq 0 -or $hprofCnt -eq 3)) {
                    $isDatedTriple = $true
                }
            }

            $modeLabel = if ((Get-LauncherSafeCount $allFiles) -eq 1) {
                '単一スナップショット解析'
            }
            elseif ($isDatedTriple) {
                '3時点比較 (ファイル名の日時順)'
            }
            elseif ((Get-LauncherSafeCount $dFiles) -gt 0) {
                '時系列比較'
            }
            else {
                '2時点比較 (Before → After)'
            }
            $infoMsg = ('準備完了: フェーズ別指定 (Before:{0} / During:{1} / After:{2} — {3})' -f (Get-LauncherSafeCount $bFiles), (Get-LauncherSafeCount $dFiles), (Get-LauncherSafeCount $aFiles), $modeLabel)
        }
        'Manifest' {
            $manifestPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'ManifestPath' -Default ''))
            if ([string]::IsNullOrEmpty($manifestPath)) {
                return [PSCustomObject]@{ IsValid = $false; ErrorMessage = 'マニフェスト JSON ファイルを選択してください。'; InfoMessage = '' }
            }
            if (-not (Test-LauncherPathSyntax -PathValue $manifestPath) -or (-not (Test-Path -LiteralPath $manifestPath -PathType Leaf))) {
                return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('指定されたマニフェストファイルが見つかりません: {0}' -f $manifestPath); InfoMessage = '' }
            }
            $infoMsg = '準備完了: マニフェスト JSON 解析'
        }
        default {
            return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('未対応の入力モードです: {0}' -f $mode); InfoMessage = '' }
        }
    }

    $configPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'ConfigPath' -Default ''))
    if (-not [string]::IsNullOrEmpty($configPath)) {
        if (-not (Test-LauncherPathSyntax -PathValue $configPath) -or (-not (Test-Path -LiteralPath $configPath -PathType Leaf))) {
            return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('指定された設定 JSON が見つかりません: {0}' -f $configPath); InfoMessage = '' }
        }
    }

    $outputPath = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $Parameters -Name 'OutputPath' -Default ''))
    if (-not [string]::IsNullOrEmpty($outputPath)) {
        if (-not (Test-LauncherPathSyntax -PathValue $outputPath)) {
            return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('出力 Excel パスに無効な文字が含まれています: {0}' -f $outputPath); InfoMessage = '' }
        }
        if (Test-Path -LiteralPath $outputPath -PathType Container) {
            return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('出力 Excel パスにはフォルダではなくファイルパスを指定してください: {0}' -f $outputPath); InfoMessage = '' }
        }
        $outExt = [System.IO.Path]::GetExtension($outputPath)
        if (-not [string]::Equals($outExt, '.xlsx', [System.StringComparison]::OrdinalIgnoreCase)) {
            return [PSCustomObject]@{ IsValid = $false; ErrorMessage = ('出力 Excel パスの拡張子は .xlsx を指定してください: {0}' -f $outputPath); InfoMessage = '' }
        }
    }

    $maxObj = [int](Get-LauncherOptionValue -Options $Parameters -Name 'MaxGraphObjects' -Default 0)
    if ($maxObj -lt 0) {
        return [PSCustomObject]@{ IsValid = $false; ErrorMessage = 'MaxGraphObjects には 0 以上の整数を指定してください。'; InfoMessage = '' }
    }

    return [PSCustomObject]@{
        IsValid      = $true
        ErrorMessage = ''
        InfoMessage  = $infoMsg
    }
}

function Invoke-LauncherOnStaThread {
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
        # A fresh STA runspace has no access to the caller's form builders.
        [void]$ps.AddCommand('Import-Module').AddParameter('Name', $PSCommandPath).AddStatement()
        [void]$ps.AddScript($ScriptBlock.ToString())
        foreach ($arg in @($ArgumentList)) {
            [void]$ps.AddArgument($arg)
        }
        $res = $ps.Invoke()
        if ($ps.HadErrors -and (Get-LauncherSafeCount $ps.Streams.Error) -gt 0) {
            throw $ps.Streams.Error[0]
        }
        $resCount = Get-LauncherSafeCount $res
        if ($resCount -eq 0) { return $null }
        if ($resCount -eq 1) { return $res[0] }
        return @($res)
    }
    finally {
        if ($null -ne $ps) { $ps.Dispose() }
        if ($null -ne $rs) { $rs.Dispose() }
    }
}

function New-LauncherTable {
    <#
    .SYNOPSIS
        列・行スタイルを簡易指定して TableLayoutPanel を生成する。
        指定: 'A' = AutoSize / '50%' = 割合 / '120' = 絶対ピクセル。
    #>
    param(
        [string[]]$Columns,
        [string[]]$Rows
    )
    $t = New-Object System.Windows.Forms.TableLayoutPanel
    $t.ColumnCount = Get-LauncherSafeCount $Columns
    $t.RowCount = Get-LauncherSafeCount $Rows
    $t.Margin = New-Object System.Windows.Forms.Padding(0)
    $makeStyle = {
        param([string]$Spec, [bool]$IsColumn)
        if ($Spec -eq 'A') {
            if ($IsColumn) { return (New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::AutoSize)) }
            return (New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::AutoSize))
        }
        if ($Spec.EndsWith('%')) {
            $v = [single]($Spec.TrimEnd('%'))
            if ($IsColumn) { return (New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, $v)) }
            return (New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, $v))
        }
        $v = [single]$Spec
        if ($IsColumn) { return (New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Absolute, $v)) }
        return (New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Absolute, $v))
    }
    foreach ($c in $Columns) { [void]$t.ColumnStyles.Add((& $makeStyle $c $true)) }
    foreach ($r in $Rows) { [void]$t.RowStyles.Add((& $makeStyle $r $false)) }
    return ,$t
}

function New-LauncherFlow {
    <#
    .SYNOPSIS
        コンボ + チェックボックス等を横並びにし、幅不足時は折り返す FlowLayoutPanel を生成する。
    #>
    $f = New-Object System.Windows.Forms.FlowLayoutPanel
    $f.AutoSize = $true
    $f.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $f.WrapContents = $true
    $f.FlowDirection = [System.Windows.Forms.FlowDirection]::LeftToRight
    $f.Anchor = ([System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $f.Margin = New-Object System.Windows.Forms.Padding(0)
    return ,$f
}

function Test-LauncherEclipseMatPath {
    # The same check as at run time, with a message that fits below the input field.
    param([string]$PathValue)
    $mat = Resolve-EclipseMatInstallation -Path (ConvertTo-TrimmedPath $PathValue)
    if (-not $mat.IsConfigured) {
        return [PSCustomObject]@{ State = 'Empty'; Message = '任意。Eclipse MAT 1.17.0 を展開したフォルダを指定します (例: C:\tools\mat)。空欄時は設定 JSON に従います。' }
    }
    if (-not $mat.IsAvailable) {
        return [PSCustomObject]@{ State = 'Missing'; Message = '指定先に Eclipse MAT (ParseHeapDump.bat / MemoryAnalyzer.exe) がありません。通常の分析だけを行います。' }
    }
    return [PSCustomObject]@{ State = 'Available'; Message = ('Eclipse MAT を検出しました ({0})。「10_Eclipse_MAT分析結果」シートを追加します。' -f (Split-Path -Leaf $mat.LauncherPath)) }
}

function Get-LauncherToolCheck {
    # What the two path fields point to, and the names of the tools that are not there.
    param([Parameter(Mandatory = $true)]$Parameters)
    $mat = Test-LauncherEclipseMatPath -PathValue $Parameters.EclipseMatPath
    $java8 = Resolve-Java8JhatInstallation -Path $Parameters.Java8Path
    $missing = @()
    if ($mat.State -eq 'Missing') { $missing += 'Eclipse MAT' }
    if ($java8.State -eq 'Missing') { $missing += 'Java 8 jhat' }
    return [PSCustomObject]@{ Mat = $mat; Java8 = $java8; Missing = $missing }
}

function New-AnalyzerLauncherForm {
    <#
    .SYNOPSIS
        Analyze-HeapDumps.ps1 のコマンドライン機能を GUI で選択・設定できる
        Windows Forms ダイアログ (Form オブジェクト) を構築して返す。
        GUI 表示および自動テストの双方から利用可能。
    #>
    [CmdletBinding()]
    param(
        $InitialOptions = $null,
        [string]$ScriptRoot = '',
        [string]$InitialDirectory = ''
    )

    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $baseDir = $InitialDirectory
    if ([string]::IsNullOrWhiteSpace($baseDir) -or (-not (Test-Path -LiteralPath $baseDir -PathType Container))) {
        if (-not [string]::IsNullOrWhiteSpace($ScriptRoot) -and (Test-Path -LiteralPath $ScriptRoot -PathType Container)) {
            $baseDir = $ScriptRoot
        }
        else {
            $baseDir = (Get-Location).Path
        }
    }

    $defaultConfigHint = 'config\analysis-config.sample.json'
    if (-not [string]::IsNullOrWhiteSpace($ScriptRoot)) {
        $sampleCfgPath = Join-Path $ScriptRoot 'config\analysis-config.sample.json'
        if (Test-Path -LiteralPath $sampleCfgPath -PathType Leaf) {
            $defaultConfigHint = $sampleCfgPath
        }
    }

    $savedTools = Read-ToolPathSettings

    $form = New-Object System.Windows.Forms.Form
    $form.Text = 'Java Heap Dump & Leak Analyzer - 実行設定'
    # 全セクションが無理なく収まる高さ。小さい画面では、この関数の最後で作業領域に収める
    $form.Size = New-Object System.Drawing.Size(860, 820)
    $form.MinimumSize = New-Object System.Drawing.Size(780, 560)
    $form.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterScreen
    $form.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::Font
    $form.Font = New-Object System.Drawing.Font('Meiryo UI', 9)
    $form.TopMost = $true

    $toolTip = New-Object System.Windows.Forms.ToolTip
    $toolTip.AutoPopDelay = 12000

    $anchorLR  = ([System.Windows.Forms.AnchorStyles]::Left -bor [System.Windows.Forms.AnchorStyles]::Right)
    $anchorLeft = [System.Windows.Forms.AnchorStyles]::Left

    # レイアウト方針:
    #   位置・幅を固定ピクセルで指定すると、DPI 拡大 (AutoScaleMode.Font) やコンテナのリサイズ時に
    #   Anchor の基準サイズがずれ、ボタン・入力欄が画面外へ押し出される (実行ボタンが見えない等)。
    #   そのため、すべてのコンテナを TableLayoutPanel / FlowLayoutPanel で構成し、
    #   サイズ・位置の決定を WinForms のレイアウトエンジンに任せる。

    # --- Header panel ---
    $pnlHeader = New-Object System.Windows.Forms.Panel
    $pnlHeader.Dock = [System.Windows.Forms.DockStyle]::Top
    $pnlHeader.Height = 54
    $pnlHeader.BackColor = Get-DialogColor 'Ink'

    $lblTitle = New-Object System.Windows.Forms.Label
    $lblTitle.Text = 'Java Heap Dump & Leak Analyzer'
    $lblTitle.UseMnemonic = $false
    $lblTitle.Font = New-Object System.Drawing.Font('Meiryo UI', 11, [System.Drawing.FontStyle]::Bold)
    $lblTitle.ForeColor = Get-DialogColor 'White'
    $lblTitle.AutoSize = $true
    $lblTitle.Location = New-Object System.Drawing.Point(14, 6)

    $lblSubtitle = New-Object System.Windows.Forms.Label
    $lblSubtitle.Text = '入力・解析・出力の方法を設定し、「解析実行」を押してください (OpenJDK 21 / JBoss EAP 8.1.9)'
    $lblSubtitle.UseMnemonic = $false
    $lblSubtitle.ForeColor = Get-DialogColor 'Light'
    $lblSubtitle.AutoSize = $true
    $lblSubtitle.Location = New-Object System.Drawing.Point(15, 31)

    $pnlHeader.Controls.AddRange(@($lblTitle, $lblSubtitle))

    # --- Scrollable body panel ---
    $pnlBody = New-Object System.Windows.Forms.Panel
    $pnlBody.Dock = [System.Windows.Forms.DockStyle]::Fill
    $pnlBody.AutoScroll = $true
    $pnlBody.Padding = New-Object System.Windows.Forms.Padding(12, 8, 12, 8)

    # 4 セクションを縦に並べる 1 列テーブル (幅は本体パネルに追従、高さは内容に追従)
    $tlpBody = New-LauncherTable -Columns @('100%') -Rows @('A', 'A', 'A', 'A')
    $tlpBody.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpBody.AutoSize = $true
    $tlpBody.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink

    # =========================================================================
    # Section 1: 入力ソース選択 (TabControl: Zip / InputDir / PhaseFiles / Manifest)
    # =========================================================================
    $grpInput = New-Object System.Windows.Forms.GroupBox
    $grpInput.Text = '1. 入力 (選択中のタブの方法で読み込みます)'
    $grpInput.Height = 272
    $grpInput.Anchor = $anchorLR
    $grpInput.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
    $grpInput.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 8)

    $tabInput = New-Object System.Windows.Forms.TabControl
    $tabInput.Dock = [System.Windows.Forms.DockStyle]::Fill

    # --- Tab 1: ZIP アーカイブ (-ZipPath / -NoDialog) ---
    $tabZip = New-Object System.Windows.Forms.TabPage
    $tabZip.Name = 'Zip'
    $tabZip.Text = 'ZIP アーカイブ (-ZipPath)'
    $tabZip.Padding = New-Object System.Windows.Forms.Padding(8)

    $lblZipPath = New-Object System.Windows.Forms.Label
    $lblZipPath.Text = 'ZIP ファイル:'
    $lblZipPath.AutoSize = $true
    $lblZipPath.Anchor = $anchorLeft

    $txtZipPath = New-Object System.Windows.Forms.TextBox
    $txtZipPath.Anchor = $anchorLR
    $toolTip.SetToolTip($txtZipPath, '解析対象の .zip ファイルパス (-ZipPath)。ZIP 内の heap_before_*.hprof / heap_after_*.hprof / heap_histogram_*.txt を自動認識します。')

    $btnBrowseZip = New-Object System.Windows.Forms.Button
    $btnBrowseZip.Text = '参照...'
    $btnBrowseZip.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseZip.Anchor = $anchorLeft

    $chkNoDialog = New-Object System.Windows.Forms.CheckBox
    $chkNoDialog.Text = 'ZIP 内の選択ダイアログを省略し、先頭フォルダの全対象を自動選択する (-NoDialog)'
    $chkNoDialog.AutoSize = $true
    $chkNoDialog.Anchor = $anchorLeft
    $toolTip.SetToolTip($chkNoDialog, 'チェックを入れると -NoDialog が有効になり、ZIP 内の解析対象選択ダイアログを表示せず自動選択して実行します。')

    $lblZipHint = New-Object System.Windows.Forms.Label
    $lblZipHint.Text = "※ チェックしない場合は、実行後に ZIP 内の解析対象を選ぶダイアログを表示します。`r`n※ perf フォルダ以下 (深いサブフォルダや入れ子の ZIP を含む) の .hprof とヒストグラム (.txt) を自動認識します。"
    $lblZipHint.ForeColor = Get-DialogColor 'Muted'
    $lblZipHint.AutoSize = $false
    $lblZipHint.Dock = [System.Windows.Forms.DockStyle]::Fill

    $tlpZip = New-LauncherTable -Columns @('A', '100%', 'A') -Rows @('A', 'A', '100%')
    $tlpZip.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlpZip.Controls.Add($lblZipPath, 0, 0)
    $tlpZip.Controls.Add($txtZipPath, 1, 0)
    $tlpZip.Controls.Add($btnBrowseZip, 2, 0)
    $tlpZip.Controls.Add($chkNoDialog, 1, 1)
    $tlpZip.SetColumnSpan($chkNoDialog, 2)
    $tlpZip.Controls.Add($lblZipHint, 1, 2)
    $tlpZip.SetColumnSpan($lblZipHint, 2)
    $tabZip.Controls.Add($tlpZip)

    # --- Tab 2: フォルダ自動認識 (-InputDir / -Recurse) ---
    $tabInputDir = New-Object System.Windows.Forms.TabPage
    $tabInputDir.Name = 'InputDir'
    $tabInputDir.Text = 'フォルダ自動認識 (-InputDir)'
    $tabInputDir.Padding = New-Object System.Windows.Forms.Padding(8)

    $lblInputDir = New-Object System.Windows.Forms.Label
    $lblInputDir.Text = '入力フォルダ:'
    $lblInputDir.AutoSize = $true
    $lblInputDir.Anchor = $anchorLeft

    $txtInputDir = New-Object System.Windows.Forms.TextBox
    $txtInputDir.Anchor = $anchorLR
    $toolTip.SetToolTip($txtInputDir, '.hprof / .hprof.gz / GC.class_histogram (.txt) が格納されたフォルダ (-InputDir)。')

    $btnBrowseInputDir = New-Object System.Windows.Forms.Button
    $btnBrowseInputDir.Text = '参照...'
    $btnBrowseInputDir.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseInputDir.Anchor = $anchorLeft

    $chkRecurse = New-Object System.Windows.Forms.CheckBox
    $chkRecurse.Text = 'サブフォルダも再帰的に探索する (-Recurse)'
    $chkRecurse.AutoSize = $true
    $chkRecurse.Anchor = $anchorLeft
    $toolTip.SetToolTip($chkRecurse, '配下のサブディレクトリも含めて .hprof / .txt ファイルを探索します (-Recurse)。')

    $lblInputDirHint = New-Object System.Windows.Forms.Label
    $lblInputDirHint.Text = "※ フォルダ内の .hprof / .hprof.gz / .txt / .txt.gz / .histo を自動探索し、ファイル名の before / during / after 等からフェーズを判別します。`r`n※ 同じ形式の Before 同士・After 同士の 2 件、または Before / After を含む 3 件はファイル名の日時順に比較します。"
    $lblInputDirHint.ForeColor = Get-DialogColor 'Muted'
    $lblInputDirHint.AutoSize = $false
    $lblInputDirHint.Dock = [System.Windows.Forms.DockStyle]::Fill

    $tlpInputDir = New-LauncherTable -Columns @('A', '100%', 'A') -Rows @('A', 'A', '100%')
    $tlpInputDir.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlpInputDir.Controls.Add($lblInputDir, 0, 0)
    $tlpInputDir.Controls.Add($txtInputDir, 1, 0)
    $tlpInputDir.Controls.Add($btnBrowseInputDir, 2, 0)
    $tlpInputDir.Controls.Add($chkRecurse, 1, 1)
    $tlpInputDir.SetColumnSpan($chkRecurse, 2)
    $tlpInputDir.Controls.Add($lblInputDirHint, 1, 2)
    $tlpInputDir.SetColumnSpan($lblInputDirHint, 2)
    $tabInputDir.Controls.Add($tlpInputDir)

    # --- Tab 3: フェーズ別ファイル指定 (-BeforeFiles / -DuringFiles / -AfterFiles) ---
    $tabPhaseFiles = New-Object System.Windows.Forms.TabPage
    $tabPhaseFiles.Name = 'PhaseFiles'
    $tabPhaseFiles.Text = 'フェーズ別ファイル指定'
    $tabPhaseFiles.Padding = New-Object System.Windows.Forms.Padding(8)

    # 1 フェーズ分 (ラベル + ファイル一覧 + 追加/削除/クリア) の部品を生成するローカル関数
    $newPhaseRow = {
        param([string]$LabelText, [string]$TipText)
        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = $LabelText
        $lbl.AutoSize = $true
        $lbl.Anchor = $anchorLeft
        $lst = New-Object System.Windows.Forms.ListBox
        $lst.Dock = [System.Windows.Forms.DockStyle]::Fill
        $lst.SelectionMode = [System.Windows.Forms.SelectionMode]::MultiExtended
        $lst.HorizontalScrollbar = $true
        $lst.IntegralHeight = $false
        $toolTip.SetToolTip($lst, $TipText)
        $bAdd = New-Object System.Windows.Forms.Button
        $bAdd.Text = '追加...'
        $bAdd.Size = New-Object System.Drawing.Size(76, 26)
        $bAdd.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left)
        $bRem = New-Object System.Windows.Forms.Button
        $bRem.Text = '削除'
        $bRem.Size = New-Object System.Drawing.Size(60, 26)
        $bRem.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left)
        $bClr = New-Object System.Windows.Forms.Button
        $bClr.Text = 'クリア'
        $bClr.Size = New-Object System.Drawing.Size(68, 26)
        $bClr.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left)
        return @($lbl, $lst, $bAdd, $bRem, $bClr)
    }

    $rowBefore = & $newPhaseRow "Before`r`n(試験前)" '試験前 (ベースライン) の .hprof / .txt ファイル一覧 (-BeforeFiles)。'
    $rowDuring = & $newPhaseRow "During`r`n(試験中・任意)" '試験中 (負荷/ピーク時) の .hprof / .txt ファイル一覧 (-DuringFiles)。省略時は 2時点比較になります。'
    $rowAfter  = & $newPhaseRow "After`r`n(試験後)" '試験後 (クールダウン/GC後) の .hprof / .txt ファイル一覧 (-AfterFiles)。'
    $lblBefore = $rowBefore[0]; $lstBefore = $rowBefore[1]; $btnBeforeAdd = $rowBefore[2]; $btnBeforeRemove = $rowBefore[3]; $btnBeforeClear = $rowBefore[4]
    $lblDuring = $rowDuring[0]; $lstDuring = $rowDuring[1]; $btnDuringAdd = $rowDuring[2]; $btnDuringRemove = $rowDuring[3]; $btnDuringClear = $rowDuring[4]
    $lblAfter  = $rowAfter[0];  $lstAfter  = $rowAfter[1];  $btnAfterAdd  = $rowAfter[2];  $btnAfterRemove  = $rowAfter[3];  $btnAfterClear  = $rowAfter[4]

    $lblPhaseHint = New-Object System.Windows.Forms.Label
    $lblPhaseHint.Text = '※ 同じ欄に 2～3 件追加できます。日時付きの Before / After が同じ形式で 3 件あれば、古い順に比較します。'
    $lblPhaseHint.ForeColor = Get-DialogColor 'Muted'
    $lblPhaseHint.AutoSize = $true
    $lblPhaseHint.Anchor = $anchorLeft

    $tlpPhase = New-LauncherTable -Columns @('A', '100%', 'A', 'A', 'A') -Rows @('33%', '33%', '34%', 'A')
    $tlpPhase.Dock = [System.Windows.Forms.DockStyle]::Fill
    $phaseRows = @($rowBefore, $rowDuring, $rowAfter)
    for ($r = 0; $r -lt 3; $r++) {
        for ($c = 0; $c -lt 5; $c++) {
            $tlpPhase.Controls.Add($phaseRows[$r][$c], $c, $r)
        }
    }
    $tlpPhase.Controls.Add($lblPhaseHint, 1, 3)
    $tlpPhase.SetColumnSpan($lblPhaseHint, 4)
    $tabPhaseFiles.Controls.Add($tlpPhase)

    # --- Tab 4: マニフェスト JSON (-ManifestPath) ---
    $tabManifest = New-Object System.Windows.Forms.TabPage
    $tabManifest.Name = 'Manifest'
    $tabManifest.Text = 'マニフェスト JSON (-ManifestPath)'
    $tabManifest.Padding = New-Object System.Windows.Forms.Padding(8)

    $lblManifest = New-Object System.Windows.Forms.Label
    $lblManifest.Text = 'マニフェスト:'
    $lblManifest.AutoSize = $true
    $lblManifest.Anchor = $anchorLeft

    $txtManifestPath = New-Object System.Windows.Forms.TextBox
    $txtManifestPath.Anchor = $anchorLR
    $toolTip.SetToolTip($txtManifestPath, 'スナップショット順序・フェーズ・日時を明示定義した JSON マニフェストのパス (-ManifestPath)。')

    $btnBrowseManifest = New-Object System.Windows.Forms.Button
    $btnBrowseManifest.Text = '参照...'
    $btnBrowseManifest.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseManifest.Anchor = $anchorLeft

    $lblManifestHint = New-Object System.Windows.Forms.Label
    $lblManifestHint.Text = '※ snapshots 配列 (path, phase, timestampUtc, snapshotId) を含む JSON ファイルを指定します。相対パスは、マニフェストがあるフォルダを基準にします。'
    $lblManifestHint.ForeColor = Get-DialogColor 'Muted'
    $lblManifestHint.AutoSize = $false
    $lblManifestHint.Dock = [System.Windows.Forms.DockStyle]::Fill

    $tlpManifest = New-LauncherTable -Columns @('A', '100%', 'A') -Rows @('A', '100%')
    $tlpManifest.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlpManifest.Controls.Add($lblManifest, 0, 0)
    $tlpManifest.Controls.Add($txtManifestPath, 1, 0)
    $tlpManifest.Controls.Add($btnBrowseManifest, 2, 0)
    $tlpManifest.Controls.Add($lblManifestHint, 1, 1)
    $tlpManifest.SetColumnSpan($lblManifestHint, 2)
    $tabManifest.Controls.Add($tlpManifest)

    [void]$tabInput.TabPages.Add($tabZip)
    [void]$tabInput.TabPages.Add($tabInputDir)
    [void]$tabInput.TabPages.Add($tabPhaseFiles)
    [void]$tabInput.TabPages.Add($tabManifest)
    $grpInput.Controls.Add($tabInput)

    # =========================================================================
    # Section 2: 解析オプション
    # =========================================================================
    $grpAnalysis = New-Object System.Windows.Forms.GroupBox
    $grpAnalysis.Text = '2. 解析オプション'
    $grpAnalysis.AutoSize = $true
    $grpAnalysis.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $grpAnalysis.Anchor = $anchorLR
    $grpAnalysis.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
    $grpAnalysis.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 8)

    $lblPkg = New-Object System.Windows.Forms.Label
    $lblPkg.Text = '対象パッケージ:'
    $lblPkg.AutoSize = $true
    $lblPkg.Anchor = $anchorLeft

    $txtAppPackages = New-Object System.Windows.Forms.TextBox
    $txtAppPackages.Anchor = $anchorLR
    $toolTip.SetToolTip($txtAppPackages, '対象 WAR アプリの Java パッケージプレフィックス (-AppPackagePrefixes)。カンマかセミコロンで区切って複数指定できます (例: com.mycompany., jp.co.myapp.)。空欄時は設定 JSON に従います。')

    $lblPkgHint = New-Object System.Windows.Forms.Label
    $lblPkgHint.Text = '※ カンマ / セミコロン区切り (例: com.mycompany., jp.co.myapp.)。空欄時は設定 JSON に従います (HPROF は WAR を自動判別)。'
    $lblPkgHint.ForeColor = Get-DialogColor 'Muted'
    $lblPkgHint.AutoSize = $true
    $lblPkgHint.Anchor = $anchorLeft

    $lblConfig = New-Object System.Windows.Forms.Label
    $lblConfig.Text = '設定 JSON:'
    $lblConfig.AutoSize = $true
    $lblConfig.Anchor = $anchorLeft

    $txtConfigPath = New-Object System.Windows.Forms.TextBox
    $txtConfigPath.Anchor = $anchorLR
    $toolTip.SetToolTip($txtConfigPath, ('解析設定 JSON のパス (-ConfigPath)。空欄時は既定設定 ({0}) を使用します。' -f $defaultConfigHint))

    $btnBrowseConfig = New-Object System.Windows.Forms.Button
    $btnBrowseConfig.Text = '参照...'
    $btnBrowseConfig.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseConfig.Anchor = $anchorLeft

    $lblAnalysisMode = New-Object System.Windows.Forms.Label
    $lblAnalysisMode.Text = 'HPROF 解析モード:'
    $lblAnalysisMode.AutoSize = $true
    $lblAnalysisMode.Anchor = $anchorLeft

    $cmbAnalysisMode = New-Object System.Windows.Forms.ComboBox
    $cmbAnalysisMode.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbAnalysisMode.Width = 270
    $analysisModeKeys = @('', 'Auto', 'Full', 'Pruned', 'Streaming')
    [void]$cmbAnalysisMode.Items.Add('(設定ファイル既定)')
    [void]$cmbAnalysisMode.Items.Add('Auto (自動選択・推奨)')
    [void]$cmbAnalysisMode.Items.Add('Full (すべてのオブジェクト)')
    [void]$cmbAnalysisMode.Items.Add('Pruned (大規模向け・省メモリ)')
    [void]$cmbAnalysisMode.Items.Add('Streaming (超大規模向け・保持量は算出しない)')
    $toolTip.SetToolTip($cmbAnalysisMode, 'HPROF グラフ解析モード (-AnalysisMode)。Full と Pruned の結果は同じです。Pruned のほうが使用メモリが少なくて済みます。')

    $chkMaxGraphObjects = New-Object System.Windows.Forms.CheckBox
    $chkMaxGraphObjects.Text = 'Dominator 上限を指定 (-MaxGraphObjects):'
    $chkMaxGraphObjects.AutoSize = $true
    $chkMaxGraphObjects.Anchor = $anchorLeft
    $toolTip.SetToolTip($chkMaxGraphObjects, 'Dominator Tree フル構築の上限オブジェクト数を上書き指定します (-MaxGraphObjects)。既定は 22,000,000。')

    $nudMaxGraphObjects = New-Object System.Windows.Forms.NumericUpDown
    $nudMaxGraphObjects.Width = 112
    $nudMaxGraphObjects.Minimum = [decimal]1
    $nudMaxGraphObjects.Maximum = [decimal]200000000
    $nudMaxGraphObjects.Increment = [decimal]1000000
    $nudMaxGraphObjects.ThousandsSeparator = $true
    $nudMaxGraphObjects.Value = [decimal]22000000
    $nudMaxGraphObjects.Enabled = $false
    $nudMaxGraphObjects.Anchor = $anchorLeft

    $flowAnalysisMode = New-LauncherFlow
    $flowAnalysisMode.Controls.AddRange(@($cmbAnalysisMode, $chkMaxGraphObjects, $nudMaxGraphObjects))

    $lblEclipseMat = New-Object System.Windows.Forms.Label
    $lblEclipseMat.Text = 'Eclipse MAT パス (任意):'
    $lblEclipseMat.AutoSize = $true
    $lblEclipseMat.Anchor = $anchorLeft

    $txtEclipseMatPath = New-Object System.Windows.Forms.TextBox
    $txtEclipseMatPath.Anchor = $anchorLR
    $toolTip.SetToolTip($txtEclipseMatPath, 'Windows 11 に展開した Eclipse MAT 1.17.0 のフルパス (-EclipseMatPath)。MAT フォルダまたは ParseHeapDump.bat / MemoryAnalyzer.exe のフルパスを指定可。DL: https://www.eclipse.org/downloads/download.php?file=/mat/1.17.0/rcp/MemoryAnalyzer-1.17.0.20260601-win32.win32.x86_64.zip')

    $btnBrowseEclipseMat = New-Object System.Windows.Forms.Button
    $btnBrowseEclipseMat.Text = '参照...'
    $btnBrowseEclipseMat.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseEclipseMat.Anchor = $anchorLeft

    $lblEclipseMatHint = New-Object System.Windows.Forms.Label
    $lblEclipseMatHint.AutoSize = $true
    $lblEclipseMatHint.Anchor = $anchorLeft

    $lblJava8 = New-Object System.Windows.Forms.Label
    $lblJava8.Text = 'Java 8 パス (任意):'
    $lblJava8.AutoSize = $true
    $lblJava8.Anchor = $anchorLeft
    $txtJava8Path = New-Object System.Windows.Forms.TextBox
    $txtJava8Path.Anchor = $anchorLR
    $toolTip.SetToolTip($txtJava8Path, 'Eclipse 同梱の JDK 8 のフルパス (-Java8Path)。例 C:\pleiades\java\8\bin\java.exe。JRE 単体は対象外です。')
    $btnBrowseJava8 = New-Object System.Windows.Forms.Button
    $btnBrowseJava8.Text = '参照...'
    $btnBrowseJava8.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseJava8.Anchor = $anchorLeft
    $lblJava8Hint = New-Object System.Windows.Forms.Label
    $lblJava8Hint.AutoSize = $true
    $lblJava8Hint.Anchor = $anchorLeft

    $lblToolPaths = New-Object System.Windows.Forms.Label
    $lblToolPaths.Text = 'パスの初期設定:'
    $lblToolPaths.AutoSize = $true
    $lblToolPaths.Anchor = $anchorLeft
    $lblToolPathsHint = New-Object System.Windows.Forms.Label
    $lblToolPathsHint.AutoSize = $true
    $lblToolPathsHint.Anchor = $anchorLeft
    $btnSaveToolPaths = New-Object System.Windows.Forms.Button
    $btnSaveToolPaths.Text = '保存'
    $btnSaveToolPaths.Size = New-Object System.Drawing.Size(92, 26)
    $btnSaveToolPaths.Anchor = $anchorLeft
    $toolTip.SetToolTip($btnSaveToolPaths, ('Eclipse MAT と Java 8 のパスを、この PC の初期設定として保存します。次回からは指定しなくても使えます。空欄にして保存すると、初期設定から外れます。保存先: {0}' -f $savedTools.File))

    $chkForceRecompile = New-Object System.Windows.Forms.CheckBox
    $chkForceRecompile.Text = 'C# の解析エンジンをコンパイルし直す (-ForceRecompile)'
    $chkForceRecompile.AutoSize = $true
    $chkForceRecompile.Anchor = $anchorLeft
    $toolTip.SetToolTip($chkForceRecompile, '保存済みの DLL を使わず、src\core\*.cs をコンパイルし直します (-ForceRecompile)。')

    $tlpAnalysis = New-LauncherTable -Columns @('A', '100%', 'A') -Rows @('A', 'A', 'A', 'A', 'A', 'A', 'A', 'A', 'A', 'A')
    $tlpAnalysis.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpAnalysis.AutoSize = $true
    $tlpAnalysis.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpAnalysis.Controls.Add($lblPkg, 0, 0)
    $tlpAnalysis.Controls.Add($txtAppPackages, 1, 0)
    $tlpAnalysis.SetColumnSpan($txtAppPackages, 2)
    $tlpAnalysis.Controls.Add($lblPkgHint, 1, 1)
    $tlpAnalysis.SetColumnSpan($lblPkgHint, 2)
    $tlpAnalysis.Controls.Add($lblConfig, 0, 2)
    $tlpAnalysis.Controls.Add($txtConfigPath, 1, 2)
    $tlpAnalysis.Controls.Add($btnBrowseConfig, 2, 2)
    $tlpAnalysis.Controls.Add($lblAnalysisMode, 0, 3)
    $tlpAnalysis.Controls.Add($flowAnalysisMode, 1, 3)
    $tlpAnalysis.SetColumnSpan($flowAnalysisMode, 2)
    $tlpAnalysis.Controls.Add($lblEclipseMat, 0, 4)
    $tlpAnalysis.Controls.Add($txtEclipseMatPath, 1, 4)
    $tlpAnalysis.Controls.Add($btnBrowseEclipseMat, 2, 4)
    $tlpAnalysis.Controls.Add($lblEclipseMatHint, 1, 5)
    $tlpAnalysis.SetColumnSpan($lblEclipseMatHint, 2)
    $tlpAnalysis.Controls.Add($lblJava8, 0, 6)
    $tlpAnalysis.Controls.Add($txtJava8Path, 1, 6)
    $tlpAnalysis.Controls.Add($btnBrowseJava8, 2, 6)
    $tlpAnalysis.Controls.Add($lblJava8Hint, 1, 7)
    $tlpAnalysis.SetColumnSpan($lblJava8Hint, 2)
    $tlpAnalysis.Controls.Add($lblToolPaths, 0, 8)
    $tlpAnalysis.Controls.Add($lblToolPathsHint, 1, 8)
    $tlpAnalysis.Controls.Add($btnSaveToolPaths, 2, 8)
    $tlpAnalysis.Controls.Add($chkForceRecompile, 1, 9)
    $tlpAnalysis.SetColumnSpan($chkForceRecompile, 2)
    $grpAnalysis.Controls.Add($tlpAnalysis)

    # =========================================================================
    # Section 3: レポート出力オプション
    # =========================================================================
    $grpOutput = New-Object System.Windows.Forms.GroupBox
    $grpOutput.Text = '3. レポート出力'
    $grpOutput.AutoSize = $true
    $grpOutput.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $grpOutput.Anchor = $anchorLR
    $grpOutput.Margin = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
    $grpOutput.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 8)

    $lblOutputPath = New-Object System.Windows.Forms.Label
    $lblOutputPath.Text = '出力 Excel (.xlsx):'
    $lblOutputPath.AutoSize = $true
    $lblOutputPath.Anchor = $anchorLeft

    $txtOutputPath = New-Object System.Windows.Forms.TextBox
    $txtOutputPath.Anchor = $anchorLR
    $toolTip.SetToolTip($txtOutputPath, '出力先 Excel ファイルパス (-OutputPath)。空欄時は .\output\HeapLeakReport_<日時>.xlsx へ出力されます。')

    $btnBrowseOutput = New-Object System.Windows.Forms.Button
    $btnBrowseOutput.Text = '参照...'
    $btnBrowseOutput.Size = New-Object System.Drawing.Size(92, 26)
    $btnBrowseOutput.Anchor = $anchorLeft

    $lblExcelEngine = New-Object System.Windows.Forms.Label
    $lblExcelEngine.Text = '保存方法:'
    $lblExcelEngine.AutoSize = $true
    $lblExcelEngine.Anchor = $anchorLeft

    $cmbExcelEngine = New-Object System.Windows.Forms.ComboBox
    $cmbExcelEngine.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList
    $cmbExcelEngine.Width = 270
    $excelEngineKeys = @('', 'Com', 'Auto', 'OpenXml')
    [void]$cmbExcelEngine.Items.Add('(設定ファイル既定)')
    [void]$cmbExcelEngine.Items.Add('Com (Microsoft Excel で保存)')
    [void]$cmbExcelEngine.Items.Add('Auto (Excel で保存できなければ OpenXml)')
    [void]$cmbExcelEngine.Items.Add('OpenXml (Excel 不要)')
    $toolTip.SetToolTip($cmbExcelEngine, 'レポートの保存方法 (-ExcelEngine)。どれを選んでも内容は同じです。Excel がない PC では OpenXml または Auto を選択してください。')

    $chkOpenReport = New-Object System.Windows.Forms.CheckBox
    $chkOpenReport.Text = '完了後に Excel レポートを自動で開く (-OpenReport)'
    $chkOpenReport.AutoSize = $true
    $chkOpenReport.Anchor = $anchorLeft
    $toolTip.SetToolTip($chkOpenReport, '生成完了後に既定アプリで Excel ファイルを開きます (-OpenReport)。')

    $flowEngine = New-LauncherFlow
    $flowEngine.Controls.AddRange(@($cmbExcelEngine, $chkOpenReport))

    $chkExportJson = New-Object System.Windows.Forms.CheckBox
    $chkExportJson.Text = 'JSON サマリー (.summary.json) も出力する (-ExportJsonSummary)'
    $chkExportJson.AutoSize = $true
    $chkExportJson.Anchor = $anchorLeft
    $toolTip.SetToolTip($chkExportJson, 'Excel と同じフォルダに解析サマリー JSON も出力します (-ExportJsonSummary)。')

    $chkNoCharts = New-Object System.Windows.Forms.CheckBox
    $chkNoCharts.Text = 'グラフを出力しない (-NoCharts)'
    $chkNoCharts.AutoSize = $true
    $chkNoCharts.Anchor = $anchorLeft
    $toolTip.SetToolTip($chkNoCharts, 'Excel レポート内のグラフ出力を省略します (-NoCharts)。')

    $flowOutputFlags = New-LauncherFlow
    $flowOutputFlags.Controls.AddRange(@($chkExportJson, $chkNoCharts))

    $tlpOutput = New-LauncherTable -Columns @('A', '100%', 'A') -Rows @('A', 'A', 'A')
    $tlpOutput.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpOutput.AutoSize = $true
    $tlpOutput.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpOutput.Controls.Add($lblOutputPath, 0, 0)
    $tlpOutput.Controls.Add($txtOutputPath, 1, 0)
    $tlpOutput.Controls.Add($btnBrowseOutput, 2, 0)
    $tlpOutput.Controls.Add($lblExcelEngine, 0, 1)
    $tlpOutput.Controls.Add($flowEngine, 1, 1)
    $tlpOutput.SetColumnSpan($flowEngine, 2)
    $tlpOutput.Controls.Add($flowOutputFlags, 1, 2)
    $tlpOutput.SetColumnSpan($flowOutputFlags, 2)
    $grpOutput.Controls.Add($tlpOutput)

    # =========================================================================
    # Section 4: 実行コマンドプレビュー
    # =========================================================================
    $grpPreview = New-Object System.Windows.Forms.GroupBox
    $grpPreview.Text = '同じ設定で実行するコマンド'
    $grpPreview.AutoSize = $true
    $grpPreview.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $grpPreview.Anchor = $anchorLR
    $grpPreview.Margin = New-Object System.Windows.Forms.Padding(0)
    $grpPreview.Padding = New-Object System.Windows.Forms.Padding(8, 4, 8, 8)

    # 長いコマンドラインが 1 行で切れないよう、複数行・折り返し表示にする
    $txtPreview = New-Object System.Windows.Forms.TextBox
    $txtPreview.ReadOnly = $true
    $txtPreview.Multiline = $true
    $txtPreview.WordWrap = $true
    $txtPreview.ScrollBars = [System.Windows.Forms.ScrollBars]::Vertical
    $txtPreview.BackColor = Get-DialogColor 'Soft'
    $txtPreview.Font = New-Object System.Drawing.Font('Consolas', 8.5)
    $txtPreview.Height = 64
    $txtPreview.Anchor = $anchorLR

    $btnCopyCmd = New-Object System.Windows.Forms.Button
    $btnCopyCmd.Text = 'コピー'
    $btnCopyCmd.Size = New-Object System.Drawing.Size(92, 26)
    $btnCopyCmd.Anchor = ([System.Windows.Forms.AnchorStyles]::Top -bor [System.Windows.Forms.AnchorStyles]::Left)
    $toolTip.SetToolTip($btnCopyCmd, '表示中の PowerShell コマンドラインをクリップボードへコピーします。')

    $tlpPreview = New-LauncherTable -Columns @('100%', 'A') -Rows @('A')
    $tlpPreview.Dock = [System.Windows.Forms.DockStyle]::Top
    $tlpPreview.AutoSize = $true
    $tlpPreview.AutoSizeMode = [System.Windows.Forms.AutoSizeMode]::GrowAndShrink
    $tlpPreview.Controls.Add($txtPreview, 0, 0)
    $tlpPreview.Controls.Add($btnCopyCmd, 1, 0)
    $grpPreview.Controls.Add($tlpPreview)

    $tlpBody.Controls.Add($grpInput, 0, 0)
    $tlpBody.Controls.Add($grpAnalysis, 0, 1)
    $tlpBody.Controls.Add($grpOutput, 0, 2)
    $tlpBody.Controls.Add($grpPreview, 0, 3)
    $pnlBody.Controls.Add($tlpBody)

    # --- Bottom panel (Status + Reset / Execute / Cancel) ---
    # ボタンは右端から順に配置される列 (AutoSize) に入れる。固定座標 + Anchor では、
    # パネルが最終サイズに広がる前の幅が基準となり、ボタンが画面外へずれていた。
    $pnlBottom = New-Object System.Windows.Forms.Panel
    $pnlBottom.Dock = [System.Windows.Forms.DockStyle]::Bottom
    $pnlBottom.Height = 60
    $pnlBottom.BackColor = Get-DialogColor 'Soft'

    $lblStatus = New-Object System.Windows.Forms.Label
    $lblStatus.AutoSize = $false
    $lblStatus.AutoEllipsis = $true
    $lblStatus.UseMnemonic = $false
    $lblStatus.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    $lblStatus.Dock = [System.Windows.Forms.DockStyle]::Fill
    $lblStatus.Margin = New-Object System.Windows.Forms.Padding(14, 0, 8, 0)

    $btnReset = New-Object System.Windows.Forms.Button
    $btnReset.Text = 'リセット'
    $btnReset.Size = New-Object System.Drawing.Size(88, 34)
    $btnReset.Anchor = [System.Windows.Forms.AnchorStyles]::None
    $btnReset.Margin = New-Object System.Windows.Forms.Padding(4, 3, 4, 3)
    $toolTip.SetToolTip($btnReset, 'すべての入力項目・オプションを初期状態に戻します。')

    $btnRun = New-Object System.Windows.Forms.Button
    $btnRun.Text = '解析実行'
    $btnRun.Font = New-Object System.Drawing.Font('Meiryo UI', 9, [System.Drawing.FontStyle]::Bold)
    $btnRun.Size = New-Object System.Drawing.Size(124, 34)
    $btnRun.Anchor = [System.Windows.Forms.AnchorStyles]::None
    $btnRun.Margin = New-Object System.Windows.Forms.Padding(4, 3, 4, 3)
    $btnRun.DialogResult = [System.Windows.Forms.DialogResult]::OK
    # 処理開始ボタンは常時有効にし、ヘッダーと同じ濃い色で目立たせる。入力が不足する
    # 状態でクリックされた場合は、FormClosing の検証で理由をステータス欄に表示して
    # ダイアログを開いたままにする (従来は検証が通るまでボタンを無効化していたため、
    # 起動方法が分からない・実行ボタンが見当たらないという状態になっていた)
    $btnRun.BackColor = Get-DialogColor 'Ink'
    $btnRun.ForeColor = Get-DialogColor 'White'
    $btnRun.UseVisualStyleBackColor = $false
    $toolTip.SetToolTip($btnRun, 'クリックすると入力内容を検証し、問題がなければ解析を開始します。未入力の項目がある場合は、ステータス欄に理由を表示します。')

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = 'キャンセル'
    $btnCancel.Size = New-Object System.Drawing.Size(102, 34)
    $btnCancel.Anchor = [System.Windows.Forms.AnchorStyles]::None
    $btnCancel.Margin = New-Object System.Windows.Forms.Padding(4, 3, 14, 3)
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel

    $tlpBottom = New-LauncherTable -Columns @('100%', 'A', 'A', 'A') -Rows @('100%')
    $tlpBottom.Dock = [System.Windows.Forms.DockStyle]::Fill
    $tlpBottom.Controls.Add($lblStatus, 0, 0)
    $tlpBottom.Controls.Add($btnReset, 1, 0)
    $tlpBottom.Controls.Add($btnRun, 2, 0)
    $tlpBottom.Controls.Add($btnCancel, 3, 0)
    $pnlBottom.Controls.Add($tlpBottom)

    # Dock 順序: Fill を先に追加し、Top / Bottom を追加
    $form.Controls.Add($pnlBody)
    $form.Controls.Add($pnlHeader)
    $form.Controls.Add($pnlBottom)

    $form.AcceptButton = $btnRun
    $form.CancelButton = $btnCancel

    # 状態オブジェクトを Form.Tag / 各コントロール.Tag 経由で共有 (PS 5.1 安全パターン)
    $state = [PSCustomObject]@{
        Form                    = $form
        BodyPanel               = $pnlBody
        GroupBoxes              = @($grpInput, $grpAnalysis, $grpOutput, $grpPreview)
        InputTabControl         = $tabInput
        ZipPathTextBox          = $txtZipPath
        BrowseZipButton         = $btnBrowseZip
        NoDialogCheckBox        = $chkNoDialog
        InputDirTextBox         = $txtInputDir
        BrowseInputDirButton    = $btnBrowseInputDir
        RecurseCheckBox         = $chkRecurse
        BeforeListBox           = $lstBefore
        BeforeAddButton         = $btnBeforeAdd
        BeforeRemoveButton      = $btnBeforeRemove
        BeforeClearButton       = $btnBeforeClear
        DuringListBox           = $lstDuring
        DuringAddButton         = $btnDuringAdd
        DuringRemoveButton      = $btnDuringRemove
        DuringClearButton       = $btnDuringClear
        AfterListBox            = $lstAfter
        AfterAddButton          = $btnAfterAdd
        AfterRemoveButton       = $btnAfterRemove
        AfterClearButton        = $btnAfterClear
        ManifestPathTextBox     = $txtManifestPath
        BrowseManifestButton    = $btnBrowseManifest
        AppPackagesTextBox      = $txtAppPackages
        ConfigPathTextBox       = $txtConfigPath
        BrowseConfigButton      = $btnBrowseConfig
        AnalysisModeCombo       = $cmbAnalysisMode
        AnalysisModeKeys        = $analysisModeKeys
        MaxGraphObjectsCheckBox = $chkMaxGraphObjects
        MaxGraphObjectsNumeric  = $nudMaxGraphObjects
        EclipseMatPathTextBox   = $txtEclipseMatPath
        BrowseEclipseMatButton  = $btnBrowseEclipseMat
        EclipseMatHintLabel     = $lblEclipseMatHint
        Java8PathTextBox        = $txtJava8Path
        BrowseJava8Button       = $btnBrowseJava8
        Java8HintLabel          = $lblJava8Hint
        ToolPathsHintLabel      = $lblToolPathsHint
        SaveToolPathsButton     = $btnSaveToolPaths
        SavedToolPaths          = $savedTools
        ForceRecompileCheckBox  = $chkForceRecompile
        OutputPathTextBox       = $txtOutputPath
        BrowseOutputButton      = $btnBrowseOutput
        ExcelEngineCombo        = $cmbExcelEngine
        ExcelEngineKeys         = $excelEngineKeys
        OpenReportCheckBox      = $chkOpenReport
        ExportJsonCheckBox      = $chkExportJson
        NoChartsCheckBox        = $chkNoCharts
        PreviewTextBox          = $txtPreview
        CopyCommandButton       = $btnCopyCmd
        StatusLabel             = $lblStatus
        ResetButton             = $btnReset
        RunButton               = $btnRun
        CancelButton            = $btnCancel
        ToolTip                 = $toolTip
        OwnedFonts              = @($form.Font, $lblTitle.Font, $txtPreview.Font, $btnRun.Font)
        LastBrowseDir           = $baseDir
        ScriptRoot              = $ScriptRoot
        IsUpdating              = $false
        SetStatus               = $null
        RefreshUi               = $null
        AddFilesToList          = $null
        ResetAll                = $null
        ResizeGroups            = $null
    }

    $addFilesToList = {
        param($st, [System.Windows.Forms.ListBox]$ListBox, [string[]]$Paths)
        $existing = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($item in $ListBox.Items) {
            [void]$existing.Add((ConvertTo-TrimmedPath ([string]$item)))
        }
        foreach ($rawPath in @($Paths)) {
            $p = ConvertTo-TrimmedPath ([string]$rawPath)
            if ([string]::IsNullOrEmpty($p)) { continue }
            if ($existing.Add($p)) {
                [void]$ListBox.Items.Add($p)
            }
        }
    }

    $setStatus = {
        param($st, [string]$Text, [string]$State)
        Set-DialogStatus -Label $st.StatusLabel -Text $Text -State $State -ProblemFont $st.RunButton.Font -ToolTip $st.ToolTip
    }

    $refreshUi = {
        param($st)
        if ($st.IsUpdating) { return }
        $params = Get-AnalyzerLauncherParameters -Form $st.Form
        $st.PreviewTextBox.Text = Format-AnalyzerCommandPreview -Parameters $params
        $validation = Test-LauncherParameters -Parameters $params
        $tools = Get-LauncherToolCheck -Parameters $params
        foreach ($pair in @(@($tools.Mat, $st.EclipseMatHintLabel), @($tools.Java8, $st.Java8HintLabel))) {
            $check, $label = $pair
            $state = switch ($check.State) { 'Available' { 'Ok' } 'Missing' { 'Problem' } default { 'Info' } }
            Set-DialogStatus -Label $label -Text $check.Message -State $state -ToolTip $st.ToolTip
        }
        $saved = $st.SavedToolPaths
        $text, $state = if ($saved.Problem) {
            '初期設定を読み込めません。パスを指定して、保存し直してください。', 'Problem'
        }
        elseif (-not $saved.EclipseMatPath -and -not $saved.Java8Path) {
            '上の 2 つのパスを保存すると、次回から自動で入力します。', 'Info'
        }
        elseif ($params.EclipseMatPath -eq $saved.EclipseMatPath -and $params.Java8Path -eq $saved.Java8Path) {
            '保存済みです。次回も自動で入力します。', 'Ok'
        }
        else {
            '保存した内容と異なります。保存しなければ、変更は今回だけです。', 'Info'
        }
        Set-DialogStatus -Label $st.ToolPathsHintLabel -Text $text -State $state -ToolTip $st.ToolTip
        if ($saved.Problem) { $st.ToolTip.SetToolTip($st.ToolPathsHintLabel, $saved.Problem) }
        # 長い説明は、狭い幅では折り返す
        if ($st.Form.Visible) { & $st.ResizeGroups $st }
        if ($validation.IsValid) {
            if ($tools.Missing.Count -gt 0) {
                & $st.SetStatus $st (($tools.Missing -join ' / ') + ' が見つかりません。通常の分析だけを行います。 ' + $validation.InfoMessage) 'Problem'
            }
            else {
                & $st.SetStatus $st $validation.InfoMessage 'Ok'
            }
        }
        else {
            & $st.SetStatus $st $validation.ErrorMessage 'Problem'
        }
        # 「解析実行」ボタンは常時有効に保つ (無効化すると開始手段が見えなくなる)。
        # ここでは検証結果をステータス欄へ表示するのみとし、確定可否は FormClosing で判定する
    }

    $resizeGroups = {
        param($st)
        # 各セクションの幅は TableLayoutPanel が本体パネルに合わせる。高さは、GroupBox が中の表を幅なしで
        # 測るため、折り返す行があると合わない (余白が残るか、下端が切れる)。実際の幅で測った高さに固定する
        foreach ($group in $st.GroupBoxes[1, 2]) {
            $table = $group.Controls[0]
            $needed = $table.GetPreferredSize((New-Object System.Drawing.Size($table.Width, 0))).Height
            $height = New-Object System.Drawing.Size(0, ($needed + $group.Height - $group.DisplayRectangle.Height))
            $group.MinimumSize = $height
            $group.MaximumSize = $height
        }
    }

    $resetAll = {
        param($st)
        $st.IsUpdating = $true
        try {
            $st.InputTabControl.SelectedIndex = 0
            $st.ZipPathTextBox.Text = ''
            $st.NoDialogCheckBox.Checked = $false
            $st.InputDirTextBox.Text = ''
            $st.RecurseCheckBox.Checked = $false
            $st.BeforeListBox.Items.Clear()
            $st.DuringListBox.Items.Clear()
            $st.AfterListBox.Items.Clear()
            $st.ManifestPathTextBox.Text = ''
            $st.AppPackagesTextBox.Text = ''
            $st.ConfigPathTextBox.Text = ''
            $st.AnalysisModeCombo.SelectedIndex = 0
            $st.MaxGraphObjectsCheckBox.Checked = $false
            $st.MaxGraphObjectsNumeric.Value = [decimal]22000000
            $st.MaxGraphObjectsNumeric.Enabled = $false
            $st.EclipseMatPathTextBox.Text = $st.SavedToolPaths.EclipseMatPath
            $st.Java8PathTextBox.Text = $st.SavedToolPaths.Java8Path
            $st.ForceRecompileCheckBox.Checked = $false
            $st.OutputPathTextBox.Text = ''
            $st.ExcelEngineCombo.SelectedIndex = 0
            $st.OpenReportCheckBox.Checked = $false
            $st.ExportJsonCheckBox.Checked = $false
            $st.NoChartsCheckBox.Checked = $false
        }
        finally {
            $st.IsUpdating = $false
        }
        & $st.RefreshUi $st
    }

    $state.AddFilesToList = $addFilesToList
    $state.SetStatus = $setStatus
    $state.RefreshUi = $refreshUi
    $state.ResetAll = $resetAll
    $state.ResizeGroups = $resizeGroups

    # Tag 設定
    $form.Tag = $state
    $pnlBody.Tag = $state
    $tabInput.Tag = $state
    $txtZipPath.Tag = $state
    $btnBrowseZip.Tag = $state
    $chkNoDialog.Tag = $state
    $txtInputDir.Tag = $state
    $btnBrowseInputDir.Tag = $state
    $chkRecurse.Tag = $state
    $lstBefore.Tag = $state
    $lstDuring.Tag = $state
    $lstAfter.Tag = $state
    $btnBeforeAdd.Tag    = [PSCustomObject]@{ State = $state; ListBox = $lstBefore; Label = 'Before (試験前)' }
    $btnBeforeRemove.Tag = [PSCustomObject]@{ State = $state; ListBox = $lstBefore }
    $btnBeforeClear.Tag  = [PSCustomObject]@{ State = $state; ListBox = $lstBefore }
    $btnDuringAdd.Tag    = [PSCustomObject]@{ State = $state; ListBox = $lstDuring; Label = 'During (試験中)' }
    $btnDuringRemove.Tag = [PSCustomObject]@{ State = $state; ListBox = $lstDuring }
    $btnDuringClear.Tag  = [PSCustomObject]@{ State = $state; ListBox = $lstDuring }
    $btnAfterAdd.Tag     = [PSCustomObject]@{ State = $state; ListBox = $lstAfter;  Label = 'After (試験後)' }
    $btnAfterRemove.Tag  = [PSCustomObject]@{ State = $state; ListBox = $lstAfter }
    $btnAfterClear.Tag   = [PSCustomObject]@{ State = $state; ListBox = $lstAfter }
    $txtManifestPath.Tag = $state
    $btnBrowseManifest.Tag = $state
    $txtAppPackages.Tag = $state
    $txtConfigPath.Tag = $state
    $btnBrowseConfig.Tag = $state
    $cmbAnalysisMode.Tag = $state
    $chkMaxGraphObjects.Tag = $state
    $nudMaxGraphObjects.Tag = $state
    $txtEclipseMatPath.Tag = $state
    $txtJava8Path.Tag = $state
    $btnBrowseEclipseMat.Tag = $state
    $btnBrowseJava8.Tag = $state
    $btnSaveToolPaths.Tag = $state
    $chkForceRecompile.Tag = $state
    $txtOutputPath.Tag = $state
    $btnBrowseOutput.Tag = $state
    $cmbExcelEngine.Tag = $state
    $chkOpenReport.Tag = $state
    $chkExportJson.Tag = $state
    $chkNoCharts.Tag = $state
    $btnCopyCmd.Tag = $state
    $btnReset.Tag = $state

    # --- 変更監視イベント ---
    $onRefresh = {
        param($sender, $e)
        $st = $sender.Tag
        & $st.RefreshUi $st
    }

    $tabInput.Add_SelectedIndexChanged($onRefresh)
    $txtZipPath.Add_TextChanged($onRefresh)
    $chkNoDialog.Add_CheckedChanged($onRefresh)
    $txtInputDir.Add_TextChanged($onRefresh)
    $chkRecurse.Add_CheckedChanged($onRefresh)
    $txtManifestPath.Add_TextChanged($onRefresh)
    $txtAppPackages.Add_TextChanged($onRefresh)
    $txtConfigPath.Add_TextChanged($onRefresh)
    $cmbAnalysisMode.Add_SelectedIndexChanged($onRefresh)
    $nudMaxGraphObjects.Add_ValueChanged($onRefresh)
    $txtEclipseMatPath.Add_TextChanged($onRefresh)
    $txtJava8Path.Add_TextChanged($onRefresh)
    $chkForceRecompile.Add_CheckedChanged($onRefresh)
    $txtOutputPath.Add_TextChanged($onRefresh)
    $cmbExcelEngine.Add_SelectedIndexChanged($onRefresh)
    $chkOpenReport.Add_CheckedChanged($onRefresh)
    $chkExportJson.Add_CheckedChanged($onRefresh)
    $chkNoCharts.Add_CheckedChanged($onRefresh)

    $chkMaxGraphObjects.Add_CheckedChanged({
        param($sender, $e)
        $st = $sender.Tag
        $st.MaxGraphObjectsNumeric.Enabled = $sender.Checked
        & $st.RefreshUi $st
    })

    # --- Browse ボタンイベント ---
    $btnBrowseZip.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        try {
            $dlg.Title = '解析対象の ZIP ファイルを選択してください'
            $dlg.Filter = 'ZIP アーカイブ (*.zip)|*.zip|すべてのファイル (*.*)|*.*'
            $dlg.CheckFileExists = $true
            $dlg.Multiselect = $false
            $cur = ConvertTo-TrimmedPath $st.ZipPathTextBox.Text
            $curParent = Get-SafeParentDirectory -PathValue $cur
            $initDir = if (-not [string]::IsNullOrEmpty($curParent)) { $curParent } else { $st.LastBrowseDir }
            if (-not [string]::IsNullOrEmpty($initDir) -and (Test-Path -LiteralPath $initDir -PathType Container)) { $dlg.InitialDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($initDir) }
            if ($dlg.ShowDialog($st.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $st.ZipPathTextBox.Text = $dlg.FileName
                $st.LastBrowseDir = Split-Path -Parent $dlg.FileName
            }
        }
        finally { $dlg.Dispose() }
    })

    $btnBrowseEclipseMat.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        try {
            $dlg.Description = 'Eclipse MAT 1.17.0 を展開したフォルダを選択してください (ParseHeapDump.bat / MemoryAnalyzer.exe を含むフォルダ)'
            $dlg.ShowNewFolderButton = $false
            $cur = ConvertTo-TrimmedPath $st.EclipseMatPathTextBox.Text
            if (-not [string]::IsNullOrEmpty($cur)) {
                if (Test-Path -LiteralPath $cur -PathType Container) {
                    $dlg.SelectedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($cur)
                }
                else {
                    $pDir = Get-SafeParentDirectory -PathValue $cur
                    if (-not [string]::IsNullOrEmpty($pDir) -and (Test-Path -LiteralPath $pDir -PathType Container)) {
                        $dlg.SelectedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($pDir)
                    }
                }
            }
            if ($dlg.ShowDialog($st.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $st.EclipseMatPathTextBox.Text = $dlg.SelectedPath
            }
        }
        finally { $dlg.Dispose() }
    })

    $btnBrowseJava8.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        try {
            $dlg.Title = 'Eclipse 同梱の JDK 8 から java.exe を選択してください'
            $dlg.Filter = 'Java 8 (java.exe, javaw.exe, jhat.exe)|java.exe;javaw.exe;jhat.exe|実行ファイル (*.exe)|*.exe'
            $dlg.CheckFileExists = $true
            $dir = Get-SafeParentDirectory (ConvertTo-TrimmedPath $st.Java8PathTextBox.Text)
            $dlg.InitialDirectory = if ($dir) { $dir } else { $st.LastBrowseDir }
            if ($dlg.ShowDialog($st.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $st.Java8PathTextBox.Text = $dlg.FileName
            }
        }
        finally { $dlg.Dispose() }
    })

    $btnSaveToolPaths.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $params = Get-AnalyzerLauncherParameters -Form $st.Form
        # A saved path takes part in every later run, so a wrong one is not accepted.
        $missing = (Get-LauncherToolCheck -Parameters $params).Missing
        if ($missing.Count -gt 0) {
            & $st.SetStatus $st (($missing -join ' / ') + ' が見つからないため、初期設定を保存していません。パスを確認してください。') 'Problem'
            return
        }
        try {
            $st.SavedToolPaths = Save-ToolPathSettings -EclipseMatPath $params.EclipseMatPath -Java8Path $params.Java8Path
        }
        catch {
            & $st.SetStatus $st ('初期設定を保存できませんでした: {0}' -f $_.Exception.Message) 'Problem'
            return
        }
        $st.EclipseMatPathTextBox.Text = $st.SavedToolPaths.EclipseMatPath
        $st.Java8PathTextBox.Text = $st.SavedToolPaths.Java8Path
        & $st.RefreshUi $st
        & $st.SetStatus $st ('初期設定を保存しました: {0}' -f $st.SavedToolPaths.File) 'Ok'
    })

    $btnBrowseInputDir.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
        try {
            $dlg.Description = 'ヒープダンプ (.hprof) / ヒストグラム (.txt) が格納されたフォルダを選択してください'
            $dlg.ShowNewFolderButton = $false
            $cur = ConvertTo-TrimmedPath $st.InputDirTextBox.Text
            if (-not [string]::IsNullOrEmpty($cur) -and (Test-Path -LiteralPath $cur -PathType Container)) {
                $dlg.SelectedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($cur)
            }
            elseif (-not [string]::IsNullOrEmpty($st.LastBrowseDir) -and (Test-Path -LiteralPath $st.LastBrowseDir -PathType Container)) {
                $dlg.SelectedPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($st.LastBrowseDir)
            }
            if ($dlg.ShowDialog($st.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $st.InputDirTextBox.Text = $dlg.SelectedPath
                $st.LastBrowseDir = $dlg.SelectedPath
            }
        }
        finally { $dlg.Dispose() }
    })

    $onPhaseAddClick = {
        param($sender, $e)
        $ctx = $sender.Tag
        $st = $ctx.State
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        try {
            $dlg.Title = ('{0} の解析ファイルを選択してください (複数選択可)' -f $ctx.Label)
            $dlg.Filter = 'ダンプ / ヒストグラム (*.hprof;*.hprof.gz;*.txt;*.txt.gz;*.histo;*.log)|*.hprof;*.hprof.gz;*.txt;*.txt.gz;*.histo;*.log|HPROF ファイル (*.hprof;*.hprof.gz)|*.hprof;*.hprof.gz|ヒストグラム (*.txt;*.txt.gz;*.histo;*.log)|*.txt;*.txt.gz;*.histo;*.log|すべてのファイル (*.*)|*.*'
            $dlg.CheckFileExists = $true
            $dlg.Multiselect = $true
            if (-not [string]::IsNullOrEmpty($st.LastBrowseDir) -and (Test-Path -LiteralPath $st.LastBrowseDir -PathType Container)) {
                $dlg.InitialDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($st.LastBrowseDir)
            }
            if ($dlg.ShowDialog($st.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $picked = @($dlg.FileNames)
                if ((Get-LauncherSafeCount $picked) -gt 0) {
                    & $st.AddFilesToList $st $ctx.ListBox $picked
                    $st.LastBrowseDir = Split-Path -Parent $picked[0]
                    & $st.RefreshUi $st
                }
            }
        }
        finally { $dlg.Dispose() }
    }

    $onPhaseRemoveClick = {
        param($sender, $e)
        $ctx = $sender.Tag
        $lb = $ctx.ListBox
        $selIdxCnt = Get-LauncherSafeCount $lb.SelectedIndices
        if ($selIdxCnt -eq 0) { return }
        for ($i = $selIdxCnt - 1; $i -ge 0; $i--) {
            $lb.Items.RemoveAt($lb.SelectedIndices[$i])
        }
        & $ctx.State.RefreshUi $ctx.State
    }

    $onPhaseClearClick = {
        param($sender, $e)
        $ctx = $sender.Tag
        $ctx.ListBox.Items.Clear()
        & $ctx.State.RefreshUi $ctx.State
    }

    $btnBeforeAdd.Add_Click($onPhaseAddClick)
    $btnDuringAdd.Add_Click($onPhaseAddClick)
    $btnAfterAdd.Add_Click($onPhaseAddClick)
    $btnBeforeRemove.Add_Click($onPhaseRemoveClick)
    $btnDuringRemove.Add_Click($onPhaseRemoveClick)
    $btnAfterRemove.Add_Click($onPhaseRemoveClick)
    $btnBeforeClear.Add_Click($onPhaseClearClick)
    $btnDuringClear.Add_Click($onPhaseClearClick)
    $btnAfterClear.Add_Click($onPhaseClearClick)

    $btnBrowseManifest.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        try {
            $dlg.Title = 'マニフェスト JSON ファイルを選択してください'
            $dlg.Filter = 'JSON ファイル (*.json)|*.json|すべてのファイル (*.*)|*.*'
            $dlg.CheckFileExists = $true
            $dlg.Multiselect = $false
            $cur = ConvertTo-TrimmedPath $st.ManifestPathTextBox.Text
            $curParent = Get-SafeParentDirectory -PathValue $cur
            $initDir = if (-not [string]::IsNullOrEmpty($curParent)) { $curParent } else { $st.LastBrowseDir }
            if (-not [string]::IsNullOrEmpty($initDir) -and (Test-Path -LiteralPath $initDir -PathType Container)) { $dlg.InitialDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($initDir) }
            if ($dlg.ShowDialog($st.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $st.ManifestPathTextBox.Text = $dlg.FileName
                $st.LastBrowseDir = Split-Path -Parent $dlg.FileName
            }
        }
        finally { $dlg.Dispose() }
    })

    $btnBrowseConfig.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $dlg = New-Object System.Windows.Forms.OpenFileDialog
        try {
            $dlg.Title = '解析設定 JSON ファイルを選択してください'
            $dlg.Filter = 'JSON ファイル (*.json)|*.json|すべてのファイル (*.*)|*.*'
            $dlg.CheckFileExists = $true
            $dlg.Multiselect = $false
            $cur = ConvertTo-TrimmedPath $st.ConfigPathTextBox.Text
            $curParent = Get-SafeParentDirectory -PathValue $cur
            $initDir = if (-not [string]::IsNullOrEmpty($curParent)) {
                $curParent
            }
            elseif (-not [string]::IsNullOrWhiteSpace($st.ScriptRoot) -and (Test-Path -LiteralPath (Join-Path $st.ScriptRoot 'config') -PathType Container)) {
                Join-Path $st.ScriptRoot 'config'
            }
            else {
                $st.LastBrowseDir
            }
            if (-not [string]::IsNullOrEmpty($initDir) -and (Test-Path -LiteralPath $initDir -PathType Container)) { $dlg.InitialDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($initDir) }
            if ($dlg.ShowDialog($st.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $st.ConfigPathTextBox.Text = $dlg.FileName
            }
        }
        finally { $dlg.Dispose() }
    })

    $btnBrowseOutput.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $dlg = New-Object System.Windows.Forms.SaveFileDialog
        try {
            $dlg.Title = '出力 Excel ファイルの保存先を指定してください'
            $dlg.Filter = 'Excel ブック (*.xlsx)|*.xlsx|すべてのファイル (*.*)|*.*'
            $dlg.DefaultExt = 'xlsx'
            $dlg.AddExtension = $true
            $dlg.OverwritePrompt = $true
            $cur = ConvertTo-TrimmedPath $st.OutputPathTextBox.Text
            if (-not [string]::IsNullOrEmpty($cur)) {
                $pDir = Get-SafeParentDirectory -PathValue $cur
                if (-not [string]::IsNullOrEmpty($pDir)) {
                    $dlg.InitialDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($pDir)
                }
                try { $dlg.FileName = [System.IO.Path]::GetFileName($cur) } catch {}
            }
            else {
                if (-not [string]::IsNullOrEmpty($st.LastBrowseDir) -and (Test-Path -LiteralPath $st.LastBrowseDir -PathType Container)) {
                    $dlg.InitialDirectory = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($st.LastBrowseDir)
                }
                $dlg.FileName = ('HeapLeakReport_{0}.xlsx' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
            }
            if ($dlg.ShowDialog($st.Form) -eq [System.Windows.Forms.DialogResult]::OK) {
                $st.OutputPathTextBox.Text = $dlg.FileName
            }
        }
        finally { $dlg.Dispose() }
    })

    $btnCopyCmd.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        $cmd = $st.PreviewTextBox.Text
        if ([string]::IsNullOrEmpty($cmd)) { return }
        try {
            [System.Windows.Forms.Clipboard]::SetText($cmd)
            & $st.SetStatus $st '実行コマンドをクリップボードにコピーしました。' 'Ok'
        }
        catch {
            & $st.SetStatus $st ('クリップボードへコピーできませんでした: {0}' -f $_.Exception.Message) 'Problem'
        }
    })

    $btnReset.Add_Click({
        param($sender, $e)
        $st = $sender.Tag
        & $st.ResetAll $st
    })

    $pnlBody.Add_Resize({
        param($sender, $e)
        $st = $sender.Tag
        & $st.ResizeGroups $st
    })

    $form.Add_FormClosing({
        param($sender, $e)
        if ($sender.DialogResult -eq [System.Windows.Forms.DialogResult]::OK) {
            $st = $sender.Tag
            $params = Get-AnalyzerLauncherParameters -Form $sender
            $validation = Test-LauncherParameters -Parameters $params
            if (-not $validation.IsValid) {
                & $st.SetStatus $st $validation.ErrorMessage 'Problem'
                $sender.DialogResult = [System.Windows.Forms.DialogResult]::None
                $e.Cancel = $true
            }
        }
    })

    $form.Add_Shown({
        param($sender, $e)
        $st = $sender.Tag
        & $st.ResizeGroups $st
        & $st.RefreshUi $st
        $sender.Activate()
        $sender.TopMost = $false
    })

    # --- 初期値反映 ---
    $state.IsUpdating = $true
    try {
        $cmbAnalysisMode.SelectedIndex = 0
        $cmbExcelEngine.SelectedIndex = 0
        # 引数で渡されたパス (空文字を含む) がなければ、初期設定のパスを入力しておく
        $txtEclipseMatPath.Text = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $InitialOptions -Name 'EclipseMatPath' -Default $savedTools.EclipseMatPath))
        $txtJava8Path.Text = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $InitialOptions -Name 'Java8Path' -Default $savedTools.Java8Path))

        if ($null -ne $InitialOptions) {
            $initZip      = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $InitialOptions -Name 'ZipPath' -Default ''))
            $initNoDialog = [bool](Get-LauncherOptionValue -Options $InitialOptions -Name 'NoDialog' -Default $false)
            $initInputDir = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $InitialOptions -Name 'InputDir' -Default ''))
            $initRecurse  = [bool](Get-LauncherOptionValue -Options $InitialOptions -Name 'Recurse' -Default $false)
            $initBefore   = @(Get-LauncherOptionValue -Options $InitialOptions -Name 'BeforeFiles' -Default @())
            $initDuring   = @(Get-LauncherOptionValue -Options $InitialOptions -Name 'DuringFiles' -Default @())
            $initAfter    = @(Get-LauncherOptionValue -Options $InitialOptions -Name 'AfterFiles' -Default @())
            $initManifest = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $InitialOptions -Name 'ManifestPath' -Default ''))
            $initConfig   = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $InitialOptions -Name 'ConfigPath' -Default ''))
            $initOutput   = ConvertTo-TrimmedPath ([string](Get-LauncherOptionValue -Options $InitialOptions -Name 'OutputPath' -Default ''))
            $initPkgs     = @((Get-LauncherOptionValue -Options $InitialOptions -Name 'AppPackagePrefixes' -Default @()) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) })
            $initMode     = [string](Get-LauncherOptionValue -Options $InitialOptions -Name 'AnalysisMode' -Default '')
            $initMaxObj   = [int](Get-LauncherOptionValue -Options $InitialOptions -Name 'MaxGraphObjects' -Default 0)
            $initEngine   = [string](Get-LauncherOptionValue -Options $InitialOptions -Name 'ExcelEngine' -Default '')
            $initNoCharts = [bool](Get-LauncherOptionValue -Options $InitialOptions -Name 'NoCharts' -Default $false)
            $initJson     = [bool](Get-LauncherOptionValue -Options $InitialOptions -Name 'ExportJsonSummary' -Default $false)
            $initOpen     = [bool](Get-LauncherOptionValue -Options $InitialOptions -Name 'OpenReport' -Default $false)
            $initRecomp   = [bool](Get-LauncherOptionValue -Options $InitialOptions -Name 'ForceRecompile' -Default $false)

            $txtZipPath.Text = $initZip
            $chkNoDialog.Checked = $initNoDialog
            $txtInputDir.Text = $initInputDir
            $chkRecurse.Checked = $initRecurse
            & $addFilesToList $state $lstBefore $initBefore
            & $addFilesToList $state $lstDuring $initDuring
            & $addFilesToList $state $lstAfter  $initAfter
            $txtManifestPath.Text = $initManifest

            if ((Get-LauncherSafeCount $initPkgs) -gt 0) { $txtAppPackages.Text = ($initPkgs -join ', ') }
            $txtConfigPath.Text = $initConfig
            $txtOutputPath.Text = $initOutput

            for ($i = 0; $i -lt $analysisModeKeys.Length; $i++) {
                if ($analysisModeKeys[$i].Equals($initMode, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $cmbAnalysisMode.SelectedIndex = $i
                    break
                }
            }
            if ($initMaxObj -gt 0) {
                $chkMaxGraphObjects.Checked = $true
                $nudMaxGraphObjects.Enabled = $true
                $clamped = [Math]::Min([decimal]$nudMaxGraphObjects.Maximum, [Math]::Max([decimal]$nudMaxGraphObjects.Minimum, [decimal]$initMaxObj))
                $nudMaxGraphObjects.Value = $clamped
            }
            $chkForceRecompile.Checked = $initRecomp

            for ($i = 0; $i -lt $excelEngineKeys.Length; $i++) {
                if ($excelEngineKeys[$i].Equals($initEngine, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $cmbExcelEngine.SelectedIndex = $i
                    break
                }
            }
            $chkNoCharts.Checked = $initNoCharts
            $chkExportJson.Checked = $initJson
            $chkOpenReport.Checked = $initOpen

            # 初期入力が渡されている場合は該当タブを選択
            if (-not [string]::IsNullOrEmpty($initManifest)) {
                $tabInput.SelectedIndex = 3
            }
            elseif (((Get-LauncherSafeCount $lstBefore.Items) + (Get-LauncherSafeCount $lstDuring.Items) + (Get-LauncherSafeCount $lstAfter.Items)) -gt 0) {
                $tabInput.SelectedIndex = 2
            }
            elseif (-not [string]::IsNullOrEmpty($initInputDir)) {
                $tabInput.SelectedIndex = 1
            }
            else {
                $tabInput.SelectedIndex = 0
            }
        }
    }
    finally {
        $state.IsUpdating = $false
    }

    & $refreshUi $state

    # 文字の大きさに合わせてフォームが拡大された後の高さで、表示先の作業領域に収める。はみ出すと、
    # 下端の「解析実行」が画面の外になる。隠れた項目には本体パネルの縦スクロールで到達できる
    $workArea = [System.Windows.Forms.Screen]::FromPoint([System.Windows.Forms.Control]::MousePosition).WorkingArea
    if ($form.Height -gt $workArea.Height) { $form.Height = $workArea.Height }
    return $form
}

function Get-AnalyzerLauncherParameters {
    <#
    .SYNOPSIS
        New-AnalyzerLauncherForm で作成したフォームから現在の選択パラメータを抽出して返す。
        選択中のタブに対応する入力ソースのみを有効値として返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Form
    )

    $st = $Form.Tag
    $tabPage = $st.InputTabControl.SelectedTab
    $inputMode = if ($null -ne $tabPage -and -not [string]::IsNullOrEmpty($tabPage.Name)) { $tabPage.Name } else { 'Zip' }

    $zipPath = ''
    $noDialog = $false
    $inputDir = ''
    $recurse = $false
    $beforeFiles = @()
    $duringFiles = @()
    $afterFiles = @()
    $manifestPath = ''

    switch ($inputMode) {
        'Zip' {
            $zipPath = ConvertTo-TrimmedPath $st.ZipPathTextBox.Text
            $noDialog = [bool]$st.NoDialogCheckBox.Checked
        }
        'InputDir' {
            $inputDir = ConvertTo-TrimmedPath $st.InputDirTextBox.Text
            $recurse = [bool]$st.RecurseCheckBox.Checked
        }
        'PhaseFiles' {
            $beforeFiles = @($st.BeforeListBox.Items | ForEach-Object { ConvertTo-TrimmedPath ([string]$_) } | Where-Object { -not [string]::IsNullOrEmpty($_) })
            $duringFiles = @($st.DuringListBox.Items | ForEach-Object { ConvertTo-TrimmedPath ([string]$_) } | Where-Object { -not [string]::IsNullOrEmpty($_) })
            $afterFiles  = @($st.AfterListBox.Items  | ForEach-Object { ConvertTo-TrimmedPath ([string]$_) } | Where-Object { -not [string]::IsNullOrEmpty($_) })
        }
        'Manifest' {
            $manifestPath = ConvertTo-TrimmedPath $st.ManifestPathTextBox.Text
        }
    }

    $amIdx = $st.AnalysisModeCombo.SelectedIndex
    $analysisMode = if ($amIdx -ge 0 -and $amIdx -lt $st.AnalysisModeKeys.Length) { $st.AnalysisModeKeys[$amIdx] } else { '' }

    $eeIdx = $st.ExcelEngineCombo.SelectedIndex
    $excelEngine = if ($eeIdx -ge 0 -and $eeIdx -lt $st.ExcelEngineKeys.Length) { $st.ExcelEngineKeys[$eeIdx] } else { '' }

    $maxGraphObjects = if ($st.MaxGraphObjectsCheckBox.Checked) { [int]$st.MaxGraphObjectsNumeric.Value } else { 0 }

    $matPath = ConvertTo-TrimmedPath $st.EclipseMatPathTextBox.Text
    $java8Path = ConvertTo-TrimmedPath $st.Java8PathTextBox.Text
    # 初期設定があるのに空欄にした項目。コマンドでは '' を明示しないと、初期設定のパスが使われる
    $clearedPaths = @()
    if (-not $matPath -and $st.SavedToolPaths.EclipseMatPath) { $clearedPaths += 'EclipseMatPath' }
    if (-not $java8Path -and $st.SavedToolPaths.Java8Path) { $clearedPaths += 'Java8Path' }

    return [PSCustomObject]@{
        InputMode          = $inputMode
        ZipPath            = $zipPath
        NoDialog           = $noDialog
        InputDir           = $inputDir
        Recurse            = $recurse
        BeforeFiles        = @($beforeFiles)
        DuringFiles        = @($duringFiles)
        AfterFiles         = @($afterFiles)
        ManifestPath       = $manifestPath
        ConfigPath         = (ConvertTo-TrimmedPath $st.ConfigPathTextBox.Text)
        AppPackagePrefixes = [string[]]@(ConvertFrom-PackagePrefixText -Text $st.AppPackagesTextBox.Text)
        AnalysisMode       = $analysisMode
        MaxGraphObjects    = $maxGraphObjects
        EclipseMatPath     = $matPath
        Java8Path          = $java8Path
        ClearedToolPaths   = $clearedPaths
        ForceRecompile     = [bool]$st.ForceRecompileCheckBox.Checked
        OutputPath         = (ConvertTo-TrimmedPath $st.OutputPathTextBox.Text)
        ExcelEngine        = $excelEngine
        NoCharts           = [bool]$st.NoChartsCheckBox.Checked
        ExportJsonSummary  = [bool]$st.ExportJsonCheckBox.Checked
        OpenReport         = [bool]$st.OpenReportCheckBox.Checked
    }
}

function Show-AnalyzerLauncherDialog {
    <#
    .SYNOPSIS
        実行設定ランチャーダイアログをモーダル表示し、確定時は選択パラメータオブジェクトを返す。
        キャンセル時は $null を返す。
    #>
    [CmdletBinding()]
    param(
        $InitialOptions = $null,
        [string]$ScriptRoot = '',
        [string]$InitialDirectory = ''
    )

    return (Invoke-LauncherOnStaThread -ArgumentList @($InitialOptions, $ScriptRoot, $InitialDirectory) -ScriptBlock {
        param($InitOpts, $RootDir, $InitDir)
        $form = New-AnalyzerLauncherForm -InitialOptions $InitOpts -ScriptRoot $RootDir -InitialDirectory $InitDir
        try {
            $res = $form.ShowDialog()
            if ($res -eq [System.Windows.Forms.DialogResult]::OK) {
                return (Get-AnalyzerLauncherParameters -Form $form)
            }
            return $null
        }
        finally {
            $ownedFonts = @()
            if ($null -ne $form.Tag) {
                $ownedFontsProp = $form.Tag.PSObject.Properties['OwnedFonts']
                if ($null -ne $ownedFontsProp -and $null -ne $ownedFontsProp.Value) {
                    $ownedFonts = @($ownedFontsProp.Value)
                }
                $toolTipProp = $form.Tag.PSObject.Properties['ToolTip']
                if ($null -ne $toolTipProp -and $null -ne $toolTipProp.Value) {
                    $toolTipProp.Value.Dispose()
                }
            }
            $form.Dispose()
            foreach ($fnt in @($ownedFonts)) {
                if ($null -ne $fnt) { try { $fnt.Dispose() } catch {} }
            }
        }
    })
}

Export-ModuleMember -Function `
    ConvertFrom-PackagePrefixText, `
    Format-AnalyzerCommandPreview, `
    Test-LauncherParameters, `
    New-AnalyzerLauncherForm, `
    Get-AnalyzerLauncherParameters, `
    Show-AnalyzerLauncherDialog
