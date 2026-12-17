#Requires -Version 5.1
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Windows 11 環境に展開された Eclipse MAT (Memory Analyzer Tool) をバッチモードで呼び出し、
    HPROF ダンプの詳細解析結果 (System Overview / Leak Suspects / Top Components / suspects2 差分比較)
    を取得して C# モデルへ統合するモジュール。

.NOTES
    Eclipse MAT ダウンロードリンク:
    https://www.eclipse.org/downloads/download.php?file=/mat/1.17.0/rcp/MemoryAnalyzer-1.17.0.20260601-win32.win32.x86_64.zip
    指定パスに Eclipse MAT が配置されていない場合や実行に失敗した場合は、
    例外で停止せず警告を出力して通常分析へフォールバックする。
#>

$script:ECLIPSE_MAT_DOWNLOAD_URL = 'https://www.eclipse.org/downloads/download.php?file=/mat/1.17.0/rcp/MemoryAnalyzer-1.17.0.20260601-win32.win32.x86_64.zip'

function Get-EclipseMatDownloadUrl {
    [CmdletBinding()]
    param()
    return $script:ECLIPSE_MAT_DOWNLOAD_URL
}

function Resolve-EclipseMatInstallation {
    [CmdletBinding()]
    param(
        [string]$Path = ''
    )

    $raw = if ($null -ne $Path) { $Path.Trim().Trim('"') } else { '' }
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return [PSCustomObject]@{
            IsConfigured   = $false
            IsAvailable    = $false
            InputPath      = ''
            MatDirectory   = ''
            LauncherPath   = ''
            LauncherType   = ''
            WarningMessage = ''
        }
    }

    if (-not (Test-Path -LiteralPath $raw)) {
        return [PSCustomObject]@{
            IsConfigured   = $true
            IsAvailable    = $false
            InputPath      = $raw
            MatDirectory   = ''
            LauncherPath   = ''
            LauncherType   = ''
            WarningMessage = ("指定されたパスに Eclipse MAT が見つかりません: '{0}'。Eclipse MAT 詳細分析は利用できないため、通常の分析のみへフォールバックします。(導入リンク: {1})" -f $raw, $script:ECLIPSE_MAT_DOWNLOAD_URL)
        }
    }

    $item = Get-Item -LiteralPath $raw -ErrorAction SilentlyContinue
    if ($null -eq $item) {
        return [PSCustomObject]@{
            IsConfigured   = $true
            IsAvailable    = $false
            InputPath      = $raw
            MatDirectory   = ''
            LauncherPath   = ''
            LauncherType   = ''
            WarningMessage = ("指定された Eclipse MAT パスにアクセスできません: '{0}'。通常の分析のみへフォールバックします。" -f $raw)
        }
    }

    # 直接 ParseHeapDump.bat または MemoryAnalyzer.exe が指定された場合
    if (-not $item.PSIsContainer) {
        $leaf = $item.Name
        if ($leaf -ieq 'ParseHeapDump.bat') {
            return [PSCustomObject]@{
                IsConfigured   = $true
                IsAvailable    = $true
                InputPath      = $raw
                MatDirectory   = $item.DirectoryName
                LauncherPath   = $item.FullName
                LauncherType   = 'ParseHeapDumpBat'
                WarningMessage = ''
            }
        }
        if ($leaf -ieq 'MemoryAnalyzer.exe') {
            $siblingBat = Join-Path $item.DirectoryName 'ParseHeapDump.bat'
            if (Test-Path -LiteralPath $siblingBat) {
                return [PSCustomObject]@{
                    IsConfigured   = $true
                    IsAvailable    = $true
                    InputPath      = $raw
                    MatDirectory   = $item.DirectoryName
                    LauncherPath   = $siblingBat
                    LauncherType   = 'ParseHeapDumpBat'
                    WarningMessage = ''
                }
            }
            return [PSCustomObject]@{
                IsConfigured   = $true
                IsAvailable    = $true
                InputPath      = $raw
                MatDirectory   = $item.DirectoryName
                LauncherPath   = $item.FullName
                LauncherType   = 'MemoryAnalyzerExe'
                WarningMessage = ''
            }
        }

        return [PSCustomObject]@{
            IsConfigured   = $true
            IsAvailable    = $false
            InputPath      = $raw
            MatDirectory   = ''
            LauncherPath   = ''
            LauncherType   = ''
            WarningMessage = ("指定されたファイルは Eclipse MAT の実行ファイル (ParseHeapDump.bat / MemoryAnalyzer.exe) ではありません: '{0}'。Eclipse MAT 詳細分析は利用できないため、通常の分析のみへフォールバックします。" -f $raw)
        }
    }

    # フォルダ指定の場合: 直下および 1階層下の mat フォルダを探索
    $candidateDirs = @($item.FullName, (Join-Path $item.FullName 'mat'))
    foreach ($dir in $candidateDirs) {
        if (-not (Test-Path -LiteralPath $dir)) { continue }
        $batPath = Join-Path $dir 'ParseHeapDump.bat'
        if (Test-Path -LiteralPath $batPath) {
            return [PSCustomObject]@{
                IsConfigured   = $true
                IsAvailable    = $true
                InputPath      = $raw
                MatDirectory   = $dir
                LauncherPath   = $batPath
                LauncherType   = 'ParseHeapDumpBat'
                WarningMessage = ''
            }
        }
        $exePath = Join-Path $dir 'MemoryAnalyzer.exe'
        if (Test-Path -LiteralPath $exePath) {
            return [PSCustomObject]@{
                IsConfigured   = $true
                IsAvailable    = $true
                InputPath      = $raw
                MatDirectory   = $dir
                LauncherPath   = $exePath
                LauncherType   = 'MemoryAnalyzerExe'
                WarningMessage = ''
            }
        }
    }

    return [PSCustomObject]@{
        IsConfigured   = $true
        IsAvailable    = $false
        InputPath      = $raw
        MatDirectory   = ''
        LauncherPath   = ''
        LauncherType   = ''
        WarningMessage = ("指定されたフォルダ内に Eclipse MAT (ParseHeapDump.bat または MemoryAnalyzer.exe) が配置されていません: '{0}'。Eclipse MAT 詳細分析は利用できないため、通常の分析のみへフォールバックします。(導入リンク: {1})" -f $raw, $script:ECLIPSE_MAT_DOWNLOAD_URL)
    }
}

function Expand-HprofGzipForMat {
    param(
        [Parameter(Mandatory = $true)][string]$SourcePath,
        [Parameter(Mandatory = $true)][string]$DestPath
    )
    $inStream = [System.IO.File]::OpenRead($SourcePath)
    try {
        $gzStream = New-Object System.IO.Compression.GZipStream($inStream, [System.IO.Compression.CompressionMode]::Decompress)
        try {
            $outStream = [System.IO.File]::Create($DestPath)
            try {
                $gzStream.CopyTo($outStream, 1048576)
            }
            finally { $outStream.Dispose() }
        }
        finally { $gzStream.Dispose() }
    }
    finally { $inStream.Dispose() }
}

function Prepare-HprofForMatWorkspace {
    param(
        [Parameter(Mandatory = $true)][string]$SourcePath,
        [Parameter(Mandatory = $true)][string]$WorkDir,
        [Parameter(Mandatory = $true)][string]$Prefix
    )

    $fileName = [System.IO.Path]::GetFileName($SourcePath)
    if ($fileName.EndsWith('.hprof.gz', [System.StringComparison]::OrdinalIgnoreCase)) {
        $plainName = $Prefix + '_' + $fileName.Substring(0, $fileName.Length - 3)
        $destPath = Join-Path $WorkDir $plainName
        Write-Host ("  -> Eclipse MAT 用に .hprof.gz を一時展開しています: {0}" -f $fileName) -ForegroundColor Gray
        Expand-HprofGzipForMat -SourcePath $SourcePath -DestPath $destPath
        return $destPath
    }

    # Keep report ZIPs, indexes and extracted content in the private work directory,
    # even when the source and the temporary directory are on separate volumes.
    $dest = Join-Path $WorkDir ($Prefix + '_' + $fileName)
    try {
        New-Item -ItemType HardLink -Path $dest -Target $SourcePath -ErrorAction Stop | Out-Null
    }
    catch {
        [System.IO.File]::Copy($SourcePath, $dest, $false)
    }
    return $dest
}

function Select-EclipseMatSnapshots {
    param($Report)
    $all = $Report.Snapshots
    $hprofs = @($all | Where-Object {
        $_.SourceType -eq 'HPROF' -and $_.FilePath -and (Test-Path -LiteralPath $_.FilePath -PathType Leaf)
    })
    $before = $null
    $after = $null
    $note = ''
    if ($hprofs.Count -eq 1) {
        if ($hprofs[0].Phase -eq 'Before') { $before = $hprofs[0] }
        else { $after = $hprofs[0] }
    }
    elseif ($hprofs.Count -gt 1) {
        $chosenBefore = $all[$Report.BeforeSnapshotIndex]
        $chosenAfter = $all[$Report.AfterSnapshotIndex]
        if ($chosenBefore -in $hprofs -and $chosenAfter -in $hprofs -and $chosenBefore -ne $chosenAfter) {
            $before = $chosenBefore
            $after = $chosenAfter
        }
        else {
            $beforeOptions = @($hprofs | Where-Object { $_.Phase -eq 'Before' })
            $afterOptions = @($hprofs | Where-Object { $_.Phase -eq 'After' })
            # With histogram-selected endpoints, only use an unambiguous, independently
            # labeled HPROF pair. Do not infer a phase from an unrelated During dump.
            if ($beforeOptions.Count -eq 1 -and $afterOptions.Count -eq 1) {
                $before = $beforeOptions[0]
                $after = $afterOptions[0]
            }
            else {
                $note = 'Eclipse MAT: 比較に使う HPROF の Before/After を一意に特定できません。'
            }
        }
        if ($null -ne $before -and $null -ne $after) {
            if (($before.CaptureGroup -and $after.CaptureGroup -and
                -not [string]::Equals($before.CaptureGroup, $after.CaptureGroup, [StringComparison]::Ordinal)) -or
                ($before.HasReliableTimestamp -and $after.HasReliableTimestamp -and $before.TimestampUtc -ge $after.TimestampUtc)) {
                $note = 'Eclipse MAT: HPROF の採取順序または captureGroup が矛盾するため、差分比較を中止しました。'
                $before = $null
                $after = $null
            }
        }
    }
    return [PSCustomObject]@{ Before = $before; After = $after; Warning = $note }
}

function Invoke-EclipseMatCli {
    param(
        [Parameter(Mandatory = $true)]$Installation,
        [Parameter(Mandatory = $true)][string[]]$MatArguments,
        [int]$TimeoutMinutes = 30
    )

    $timeoutMs = [Math]::Max(60000, $TimeoutMinutes * 60 * 1000)
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.WorkingDirectory = $Installation.MatDirectory
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true

    $quotedArgs = @()
    foreach ($a in $MatArguments) {
        if ($a -match '["\r\n]') { throw 'Eclipse MAT: 引数に利用できない文字が含まれています。' }
        $quotedArgs += ('"' + $a + '"')
    }
    $joinedArgs = [string]::Join(' ', $quotedArgs)

    if ($Installation.LauncherType -eq 'ParseHeapDumpBat') {
        if ($Installation.LauncherPath -match '["%!\r\n]' -or $joinedArgs -match '[%!]') {
            throw 'Eclipse MAT: バッチ起動で展開される可能性のある文字をパスに使用できません。'
        }
        $psi.FileName = 'cmd.exe'
        $psi.Arguments = ('/d /v:off /s /c ""{0}" {1}"' -f $Installation.LauncherPath, $joinedArgs)
    }
    else {
        $psi.FileName = $Installation.LauncherPath
        $psi.Arguments = ('-consolelog -nosplash -application org.eclipse.mat.api.parse {0}' -f $joinedArgs)
    }

    $proc = New-Object System.Diagnostics.Process
    $proc.StartInfo = $psi
    try {
        [void]$proc.Start()
        $stdOutTask = $proc.StandardOutput.ReadToEndAsync()
        $stdErrTask = $proc.StandardError.ReadToEndAsync()
        $exited = $proc.WaitForExit($timeoutMs)
        if (-not $exited) {
            try { $proc.Kill() } catch {}
            return [PSCustomObject]@{
                Success  = $false
                ExitCode = -1
                TimedOut = $true
                StdOut   = ''
                StdErr   = ("タイムアウト ({0} 分超過)" -f $TimeoutMinutes)
            }
        }
        $proc.WaitForExit()
        $outText = if ($stdOutTask.Wait(5000)) { $stdOutTask.Result } else { '' }
        $errText = if ($stdErrTask.Wait(5000)) { $stdErrTask.Result } else { '' }
        return [PSCustomObject]@{
            Success  = ($proc.ExitCode -eq 0)
            ExitCode = $proc.ExitCode
            TimedOut = $false
            StdOut   = $outText
            StdErr   = $errText
        }
    }
    finally {
        $proc.Dispose()
    }
}

function Find-MatReportZip {
    param(
        [Parameter(Mandatory = $true)][string]$HprofPath,
        [Parameter(Mandatory = $true)][string]$SuffixPattern
    )
    $dir = [System.IO.Path]::GetDirectoryName($HprofPath)
    $base = [System.IO.Path]::GetFileNameWithoutExtension($HprofPath)
    if ([string]::IsNullOrEmpty($dir) -or -not (Test-Path -LiteralPath $dir)) { return '' }

    foreach ($prefix in @($base, [System.IO.Path]::GetFileName($HprofPath))) {
        $exact = Join-Path $dir ($prefix + $SuffixPattern)
        if (Test-Path -LiteralPath $exact -PathType Leaf) { return $exact }
    }
    return ''
}

function Invoke-EclipseMatAnalysis {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$EclipseMatPath,
        [Parameter(Mandatory = $true)]$Report,
        [int]$TimeoutMinutes = 30
    )

    $result = New-Object JavaHeapDumpTool.EclipseMatComparisonResult
    $result.MatInstallPath = $EclipseMatPath

    $sw = $null
    $workDir = $null
    try {
        # 1. Eclipse MAT 配置チェック (存在しない場合は警告して通常分析へフォールバック)
        $resolved = Resolve-EclipseMatInstallation -Path $EclipseMatPath
        if (-not $resolved.IsAvailable) {
            $result.Status = 'FallbackUnavailable'
            $result.HasData = $false
            $result.WarningMessage = $resolved.WarningMessage
            Write-Warning $resolved.WarningMessage
            return $result
        }

        $result.LauncherUsed = $resolved.LauncherType

        # Reuse validated analysis endpoints where they are both HPROFs.
        $selected = Select-EclipseMatSnapshots -Report $Report
        $beforeSnap = $selected.Before
        $afterSnap = $selected.After
        if ($null -eq $beforeSnap -and $null -eq $afterSnap) {
            $msg = $selected.Warning
            if (-not $msg) { $msg = '入力に Eclipse MAT で解析できる HPROF がありません。通常の分析のみを行います。' }
            $result.Status = 'FallbackUnavailable'
            $result.WarningMessage = $msg
            Write-Warning $msg
            return $result
        }

        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $workDir = Join-Path ([System.IO.Path]::GetTempPath()) ('JavaHeapDumpTool_MAT_' + [Guid]::NewGuid().ToString('N').Substring(0, 10))
        New-Item -ItemType Directory -Path $workDir -ErrorAction Stop | Out-Null
        $beforeOk = $false
        $afterOk = $false
        $beforeMatHprof = ''
        $afterMatHprof  = ''
        $beforeFileName = ''
        $afterFileName  = ''

        $bOvZip = ''; $bSusZip = ''; $bTopZip = ''
        $aOvZip = ''; $aSusZip = ''; $aTopZip = ''
        $s2Zip  = ''; $cmpZip  = ''

        if ($null -ne $beforeSnap) {
            $beforeFileName = $beforeSnap.FileName
            $beforeMatHprof = Prepare-HprofForMatWorkspace -SourcePath $beforeSnap.FilePath -WorkDir $workDir -Prefix 'before'
            Write-Host ("  -> Eclipse MAT 解析中 (Before): {0}..." -f $beforeFileName) -ForegroundColor Cyan
            $rBefore = Invoke-EclipseMatCli -Installation $resolved -MatArguments @($beforeMatHprof, 'org.eclipse.mat.api:overview', 'org.eclipse.mat.api:suspects', 'org.eclipse.mat.api:top_components') -TimeoutMinutes $TimeoutMinutes
            if (-not $rBefore.Success) {
                Write-Warning ("Eclipse MAT の Before 解析が非ゼロ終了しました (ExitCode={0}): {1}" -f $rBefore.ExitCode, $rBefore.StdErr)
            }
            else {
                $beforeOk = $true
                $bOvZip  = Find-MatReportZip -HprofPath $beforeMatHprof -SuffixPattern '_System_Overview.zip'
                $bSusZip = Find-MatReportZip -HprofPath $beforeMatHprof -SuffixPattern '_Leak_Suspects.zip'
                $bTopZip = Find-MatReportZip -HprofPath $beforeMatHprof -SuffixPattern '_Top_Components.zip'
            }
        }

        if ($null -ne $afterSnap) {
            $afterFileName = $afterSnap.FileName
            $afterMatHprof = Prepare-HprofForMatWorkspace -SourcePath $afterSnap.FilePath -WorkDir $workDir -Prefix 'after'
            Write-Host ("  -> Eclipse MAT 解析中 (After): {0}..." -f $afterFileName) -ForegroundColor Cyan
            $rAfter = Invoke-EclipseMatCli -Installation $resolved -MatArguments @($afterMatHprof, 'org.eclipse.mat.api:overview', 'org.eclipse.mat.api:suspects', 'org.eclipse.mat.api:top_components') -TimeoutMinutes $TimeoutMinutes
            if (-not $rAfter.Success) {
                Write-Warning ("Eclipse MAT の After 解析が非ゼロ終了しました (ExitCode={0}): {1}" -f $rAfter.ExitCode, $rAfter.StdErr)
            }
            else {
                $afterOk = $true
                $aOvZip  = Find-MatReportZip -HprofPath $afterMatHprof -SuffixPattern '_System_Overview.zip'
                $aSusZip = Find-MatReportZip -HprofPath $afterMatHprof -SuffixPattern '_Leak_Suspects.zip'
                $aTopZip = Find-MatReportZip -HprofPath $afterMatHprof -SuffixPattern '_Top_Components.zip'
            }
        }

        # Before と After の両方の HPROF がある場合は suspects2 (2スナップショット差分リーク比較) を実行
        if ($beforeOk -and $afterOk) {
            Write-Host '  -> Eclipse MAT 前後差分比較 (suspects2) を実行中...' -ForegroundColor Cyan
            $rDiff = Invoke-EclipseMatCli -Installation $resolved -MatArguments @($afterMatHprof, ('-baseline=' + $beforeMatHprof), 'org.eclipse.mat.api:suspects2') -TimeoutMinutes $TimeoutMinutes
            if (-not $rDiff.Success) {
                Write-Warning ("Eclipse MAT の suspects2 差分解析が非ゼロ終了しました (ExitCode={0})。単体レポートの前後比較で継続します。" -f $rDiff.ExitCode)
            }
            else {
                $s2Zip = Find-MatReportZip -HprofPath $afterMatHprof -SuffixPattern '_Leak_Suspects_Delta.zip'
            }
        }

        $sw.Stop()
        $parsed = [JavaHeapDumpTool.EclipseMatReportParser]::BuildComparison(
            $resolved.MatDirectory,
            $resolved.LauncherType,
            $beforeFileName,
            $afterFileName,
            $bOvZip,
            $bSusZip,
            $bTopZip,
            $aOvZip,
            $aSusZip,
            $aTopZip,
            $s2Zip,
            $cmpZip,
            $sw.Elapsed.TotalSeconds
        )

        if (-not $parsed.HasData) {
            if ([string]::IsNullOrEmpty($parsed.WarningMessage)) {
                $parsed.WarningMessage = 'Eclipse MAT の実行が完了しましたが、解析レポート ZIP を取得できませんでした。通常の分析結果のみを出力します。'
            }
            Write-Warning $parsed.WarningMessage
        }
        return $parsed
    }
    catch {
        if ($null -ne $sw) { $sw.Stop() }
        $errMsg = ("Eclipse MAT の実行中にエラーが発生したため、通常の分析のみへフォールバックしました: {0}" -f $_.Exception.Message)
        Write-Warning $errMsg
        $result.Status = 'FallbackError'
        $result.HasData = $false
        if ($null -ne $sw) { $result.ExecutionSeconds = $sw.Elapsed.TotalSeconds }
        $result.WarningMessage = $errMsg
        return $result
    }
    finally {
        if (-not [string]::IsNullOrEmpty($workDir) -and (Test-Path -LiteralPath $workDir)) {
            try { Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue } catch {}
        }
    }
}

Export-ModuleMember -Function Get-EclipseMatDownloadUrl, Resolve-EclipseMatInstallation, Invoke-EclipseMatAnalysis
