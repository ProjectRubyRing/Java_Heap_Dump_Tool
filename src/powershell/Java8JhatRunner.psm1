#Requires -Version 5.1
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'HprofComparison.ps1')

# Called on every edit in the launcher. Never run a program just because a
# path was pasted. Check both VM versions separately at analysis time.
function Resolve-Java8JhatInstallation {
    [CmdletBinding()]
    param([string]$Path = '')

    $raw = $Path.Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($raw)) {
        return [PSCustomObject]@{ State='Empty'; Message='任意。Eclipse 同梱 JDK 8 の bin\java.exe を指定します。空欄時は設定 JSON に従います。' }
    }
    $missing = [PSCustomObject]@{ State='Missing'; Message='JDK 8 の java・jhat・javac・lib\tools.jar が必要です。通常の分析だけを行います。' }
    try {
        $windows = [Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT
        if (-not [IO.Path]::IsPathRooted($raw) -or ($windows -and $raw -notmatch '^[a-z]:[\\/]')) { return $missing }
        $ext = if ($windows) { '.exe' } else { '' }
        $item = Get-Item -LiteralPath $raw -ErrorAction Stop
        if ($item.PSIsContainer) {
            $bin = if ($item.Name -eq 'bin') { $item.FullName } else { Join-Path $item.FullName 'bin' }
        }
        else {
            if ($item.Name -notin @("java$ext", "javaw$ext", "jhat$ext")) { return $missing }
            $bin = $item.DirectoryName
        }
        # Eclipse can point at <jdk>\jre\bin\javaw.exe. Only use its enclosing
        # JDK, never an unrelated Java installation on PATH or in JAVA_HOME.
        $jdk = Split-Path -Parent $bin
        if ((Split-Path -Leaf $jdk) -eq 'jre') {
            if (-not [IO.File]::Exists((Join-Path $bin "java$ext"))) { return $missing }
            $jdk = Split-Path -Parent $jdk
            $bin = Join-Path $jdk 'bin'
        }
        $java = Join-Path $bin "java$ext"
        $javac = Join-Path $bin "javac$ext"
        $jhat = Join-Path $bin "jhat$ext"
        $jar = Join-Path $jdk 'lib/tools.jar'
        if ($jar.Contains([IO.Path]::PathSeparator)) { return $missing }
        foreach ($file in @($java, $javac, $jhat, $jar)) {
            if (-not [IO.File]::Exists($file)) { return $missing }
        }
        return [PSCustomObject]@{
            State='Available'; Java=$java; Javac=$javac; Jhat=$jhat; ToolsJar=$jar
            Message='jhat を検出しました。実行時に Java 8 であることを確かめ、「11_Java8_jhat分析結果」シートを追加します。'
        }
    }
    catch { return $missing }
}

function Invoke-JhatProcess {
    param([string]$File, [string[]]$Arguments, [string]$WorkDir, [int]$TimeoutSeconds, [switch]$Version)
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = $File
    $psi.WorkingDirectory = $WorkDir
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    foreach ($name in @('JAVA_TOOL_OPTIONS','_JAVA_OPTIONS','JDK_JAVA_OPTIONS','CLASSPATH')) {
        $psi.EnvironmentVariables.Remove($name)
    }
    # ProcessStartInfo.ArgumentList is unavailable in Windows PowerShell 5.1.
    $quoted = foreach ($arg in $Arguments) {
        if ($arg -match '["\r\n]|\\$') { throw '引数に使用できない文字が含まれています。' }
        '"' + $arg + '"'
    }
    $psi.Arguments = $quoted -join ' '
    $proc = New-Object Diagnostics.Process
    $proc.StartInfo = $psi
    $started = $false
    try {
        $started = $proc.Start()
        # Drain both pipes even when jhat prints a warning per object. Do not
        # accumulate dump-derived diagnostics in memory or copy them into Excel.
        if ($Version) {
            $stdout = $proc.StandardOutput.ReadToEndAsync()
            $stderr = $proc.StandardError.ReadToEndAsync()
        } else {
            $stdout = $proc.StandardOutput.BaseStream.CopyToAsync([IO.Stream]::Null)
            $stderr = $proc.StandardError.BaseStream.CopyToAsync([IO.Stream]::Null)
        }
        if (-not $proc.WaitForExit($TimeoutSeconds * 1000)) {
            throw "$([IO.Path]::GetFileName($File)) がタイムアウトしました ($TimeoutSeconds 秒)。"
        }
        # Ensure redirected stdout/stderr async streams flush before reading ExitCode/output.
        $proc.WaitForExit()
        if ($proc.ExitCode -ne 0) {
            throw "$([IO.Path]::GetFileName($File)) の実行に失敗しました (終了コード $($proc.ExitCode))。"
        }
        if (-not $stdout.Wait(5000) -or -not $stderr.Wait(5000)) { throw 'プロセス出力を取得できません。' }
        if ($Version) { return ($stdout.Result + [Environment]::NewLine + $stderr.Result) }
    }
    finally {
        if ($started -and -not $proc.HasExited) {
            $proc.Kill()
            [void]$proc.WaitForExit(5000)
        }
        $proc.Dispose()
    }
}

function Read-JhatSnapshot {
    param($Snapshot, $Jdk, [string]$WorkDir, [int]$TimeoutSeconds)
    if ($null -eq $Snapshot) { return $null }
    Write-Host ("  -> jhat ({0}) {1}" -f $Snapshot.Phase, $Snapshot.FileName) -ForegroundColor Cyan
    $dump = $Snapshot.FilePath
    $tempDump = Join-Path $WorkDir 'input.hprof'
    $tsv = Join-Path $WorkDir 'histogram.tsv'
    try {
        if ($dump.EndsWith('.gz', [StringComparison]::OrdinalIgnoreCase)) {
            Expand-ComparisonHprof -SourcePath $dump -DestPath $tempDump
            $dump = 'input.hprof'
        }
        elseif ($dump.Contains('#')) {
            # jhat interprets # as a snapshot number even in a directory name.
            [IO.File]::Copy($dump, $tempDump)
            $dump = 'input.hprof'
        }
        # Even if a vendor's jhat does not load our offline listener, an
        # invalid port prevents its normal unauthenticated HTTP server starting.
        $boot = '-J-Xbootclasspath/p:classes' + [IO.Path]::PathSeparator + $Jdk.ToolsJar
        Invoke-JhatProcess -File $Jdk.Jhat -Arguments @($boot, '-stack', 'false', '-refs', 'false', '-port', '-1', $dump) -WorkDir $WorkDir -TimeoutSeconds $TimeoutSeconds
        if (-not [IO.File]::Exists($tsv)) { throw 'jhat から集計結果を取得できません。' }
        return [JavaHeapDumpTool.JhatSnapshot]::Read($tsv, $Snapshot)
    }
    finally {
        [IO.File]::Delete($tsv)
        [IO.File]::Delete($tempDump)
    }
}

function Invoke-Java8JhatAnalysis {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Java8Path,
        [Parameter(Mandatory = $true)]$Report,
        [int]$TopClasses = 500,
        [int]$TimeoutSeconds = 1800
    )
    $ErrorActionPreference = 'Stop'
    $work = $null
    $status = 'FallbackUnavailable'
    try {
        $jdk = Resolve-Java8JhatInstallation -Path $Java8Path
        if ($jdk.State -ne 'Available') { throw '指定先に JDK 8 の java・jhat・javac・lib\tools.jar がそろっていません。' }
        if ($Report.ComparisonMode -in @('INDEPENDENT_PAIR','INDEPENDENT_SERIES')) { throw '異なる ZIP 採取元の参考比較は対象外です。' }
        $selected = Select-ComparisonHprofs -Report $Report
        if ($selected.Warning) { throw $selected.Warning }
        if ($null -eq $selected.Before -and $null -eq $selected.After) { throw '分析対象の HPROF がありません。' }

        if ([Environment]::Version.Major -ge 7) {
            $work = [IO.Directory]::CreateTempSubdirectory('JavaHeapDumpTool_Jhat_').FullName
        } else {
            $dir = Join-Path ([IO.Path]::GetTempPath()) ('JavaHeapDumpTool_Jhat_' + [Guid]::NewGuid().ToString('N'))
            $work = (New-Item -ItemType Directory -Path $dir).FullName
        }
        $vm = Invoke-JhatProcess -File $jdk.Java -Arguments @('-version') -WorkDir $work -TimeoutSeconds 15 -Version
        if ($vm -notmatch '(?im)^(?:java|openjdk) version "1\.8(?:[._"-])') { throw '指定された Java は Java 8 ではありません。' }
        $hat = Invoke-JhatProcess -File $jdk.Jhat -Arguments @('-version') -WorkDir $work -TimeoutSeconds 15 -Version
        if ($hat -notmatch '(?im)^jhat version 2\.0 \(java version 1\.8[._-][\w.+-]+\)') { throw 'Java 8 版 jhat 2.0 を確認できません。' }
        $version = $Matches[0]
        $status = 'FallbackError'
        [void][IO.Directory]::CreateDirectory((Join-Path $work 'classes'))
        $source = Join-Path $PSScriptRoot '../java/QueryListener.java'
        Invoke-JhatProcess -File $jdk.Javac -Arguments @('-proc:none','-encoding','UTF-8','-classpath',$jdk.ToolsJar,'-d','classes',$source) -WorkDir $work -TimeoutSeconds 60
        $before = Read-JhatSnapshot $selected.Before $jdk $work $TimeoutSeconds
        $during = Read-JhatSnapshot $selected.During $jdk $work $TimeoutSeconds
        $after = Read-JhatSnapshot $selected.After $jdk $work $TimeoutSeconds
        if ($null -ne $during) {
            return [JavaHeapDumpTool.JhatComparison]::BuildSeries($before, $during, $after, $version, $TopClasses)
        }
        return [JavaHeapDumpTool.JhatComparison]::Build($before, $after, $version, $TopClasses)
    }
    catch {
        $result = New-Object JavaHeapDumpTool.JhatComparison
        $result.Status = $status
        $result.WarningMessage = "Java 8 の jhat を利用できません。$($_.Exception.Message) 通常の分析だけを行い、jhat のシートは追加しません。"
        Write-Warning $result.WarningMessage
        return $result
    }
    finally {
        if ($work) {
            try { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Stop }
            catch { Write-Warning "jhat の一時フォルダを削除できません: $work" }
        }
    }
}

Export-ModuleMember -Function Resolve-Java8JhatInstallation, Invoke-Java8JhatAnalysis
