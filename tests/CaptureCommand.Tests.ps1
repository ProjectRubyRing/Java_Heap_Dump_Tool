#Requires -Version 5.1
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$root = Split-Path -Parent $PSScriptRoot
$entry = Join-Path $root 'scripts/ecs/Capture-EcsHeapDump.ps1'
$work = Join-Path ([IO.Path]::GetTempPath()) ('HeapDumpCaptureTests-' + [guid]::NewGuid().ToString('n'))
[void][IO.Directory]::CreateDirectory($work)
$mock = @{
    Calls = New-Object 'System.Collections.Generic.List[object]'
    Reply = 'success'
    Tasks = @()
    Warning = ''
    Table = @(' num  #instances  #bytes class name (module)', '-----', ' 1: 1 16 example.Test', 'Total 1 16')
}

function Assert-True($Value, [string]$Name) {
    if (-not $Value) { throw "FAIL: $Name" }
    Write-Host "PASS: $Name"
}

# Exercise app-side AWS CLI argv and responses without AWS credentials, network, or an ECS task.
Set-Item -Path Function:aws -Value ({
    $mock.Calls.Add(@($args))
    $global:LASTEXITCODE = 0
    # A redirected stderr of a native program arrives as error records too, blank lines included.
    if ($mock.Warning) { foreach ($line in '', $mock.Warning) { Write-Error -Exception (New-Object Exception($line)) -ErrorAction Continue } }
    if ($args[0] -eq 's3') { return }
    if ($args[1] -eq 'list-tasks') { return (@{ taskArns = $mock.Tasks } | ConvertTo-Json -Compress) }
    $command = [string]$args[[Array]::IndexOf($args, '--command') + 1]
    if ($command.Contains('GC.class_histogram')) { $mock.Table }
    switch ($mock.Reply) {
        'success' { '__CAPTURE_EXIT__=0' }
        'missing' { 'Session ended unexpectedly' }
        'remote-failure' { 'ERR: synthetic failure'; '__CAPTURE_EXIT__=7' }
        'aws-failure' { $global:LASTEXITCODE = 254 }
    }
}.GetNewClosure())

try {
    $parseTokens = $null
    $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($entry, [ref]$parseTokens, [ref]$parseErrors)
    Assert-True ($parseErrors.Count -eq 0) 'PowerShell syntax'

    $common = @{
        Cluster = 'test'; TaskId = 'arn:aws:ecs:ap-northeast-1:123456789012:task/test/0123456789abcdef'
        Container = 'front'; Phase = 'After'; Force = $true
    }
    $dry = Join-Path $work 'does-not-exist'
    $dryMessages = @(& $entry @common -Action Both -RunGcBeforeDump -DryRun -LocalOutputDir $dry 6>&1 | ForEach-Object { $_.ToString() })
    Assert-True ($mock.Calls.Count -eq 0 -and -not (Test-Path -LiteralPath $dry)) 'dry run makes no AWS calls or files'
    Assert-True (@($dryMessages | Where-Object { $_ -match '^\[DryRun\] aws ecs execute-command' }).Count -eq 3) 'dry run builds all three commands'

    $local = Join-Path $work 'local output'
    $remote = (Join-Path $work "remote file's 日本語").Replace('\', '/')
    if (-not $remote.StartsWith('/')) { $remote = "/tmp/remote file's 日本語" }
    & $entry @common -Action Both -RunGcBeforeDump -KeepContainerFile -IncludeUnreachableInHistogram -LocalOutputDir $local -ContainerDumpDir $remote -S3Bucket 'test-bucket' -S3Prefix "result's 日本語"
    Assert-True ($mock.Calls.Count -eq 4) 'three execute-command calls and one S3 download'
    Assert-True (@(Get-ChildItem -LiteralPath $local -Filter '*01234567_*_histogram.txt').Count -eq 1) 'full task ARN yields a safe local basename'
    # The analyzer reads YYYYMMDD_HHMMSS in collector names as UTC, like capture_in_container.sh (date -u).
    $histoName = (Get-ChildItem -LiteralPath $local -Filter '*_histogram.txt' | Select-Object -First 1).Name
    $nameUtc = [DateTime]::ParseExact($histoName.Substring(0, 15), 'yyyyMMdd_HHmmss', [Globalization.CultureInfo]::InvariantCulture)
    Assert-True ([Math]::Abs(([DateTime]::UtcNow - $nameUtc).TotalMinutes) -lt 5) 'collector file name timestamp is UTC'
    $commands = @(0..2 | ForEach-Object {
        $argv = $mock.Calls[$_]
        [string]$argv[[Array]::IndexOf($argv, '--command') + 1]
    })

    Assert-True (@($commands | Where-Object { $_ -notmatch '^sh -c ' -or $_ -match '["\r\n]' }).Count -eq 0) 'command transport contains no raw inner double quotes or line breaks'

    $service = @{ Cluster = 'test'; Service = 'orders'; Container = 'front'; Phase = 'After'; Force = $true }
    $mock.Calls.Clear()
    $failure = ''
    try { & $entry @service -LocalOutputDir $local } catch { $failure = $_.Exception.Message }
    Assert-True ($failure -like '*実行中の ECS タスクが見つかりません*' -and $mock.Calls.Count -eq 1) 'empty service stops before execute-command'
    $mock.Calls.Clear()
    $mock.Tasks = @($common.TaskId)
    & $entry @service -LocalOutputDir (Join-Path $work 'from service')
    $callArgs = $mock.Calls[1]
    Assert-True ($mock.Calls.Count -eq 2 -and $callArgs[[Array]::IndexOf($callArgs, '--task') + 1] -eq '0123456789abcdef') 'use the entire task ID of a single running task'

    # A warning of the AWS CLI is shown, but is no part of its answer.
    $mock.Warning = 'a newer version of the AWS CLI is available'
    $mock.Calls.Clear()
    $warned = Join-Path $work 'with warnings'
    $shown = @()
    & $entry @service -LocalOutputDir $warned -WarningVariable shown -WarningAction SilentlyContinue
    Assert-True ($mock.Calls.Count -eq 2 -and @(Get-ChildItem -LiteralPath $warned -Filter '*_histogram.txt').Count -eq 1 -and
        $shown.Count -eq 2 -and [string]$shown[0] -eq 'aws: a newer version of the AWS CLI is available') 'a warning on stderr does not spoil the task list or the histogram'
    $mock.Reply = 'aws-failure'
    $failure = ''
    try { & $entry @service -LocalOutputDir $warned -WarningAction SilentlyContinue } catch { $failure = $_.Exception.Message }
    Assert-True ($failure -match 'ExitCode=254\): a newer version') 'an error of the AWS CLI is reported without blank lines in front of it'
    $mock.Warning = ''

    foreach ($case in @(
        @{ Reply = 'missing'; Pattern = '終了マーカー 0 件' },
        @{ Reply = 'remote-failure'; Pattern = 'exit 7' },
        @{ Reply = 'aws-failure'; Pattern = 'ExitCode=254' }
    )) {
        $mock.Reply = $case.Reply
        $mock.Calls.Clear()
        $failure = $null
        try {
            & $entry @common -Action HeapDump -LocalOutputDir $local -S3Bucket 'test-bucket'
        }
        catch { $failure = $_.Exception.Message }
        Assert-True ($failure -match $case.Pattern -and $mock.Calls.Count -eq 1) "$($case.Reply): stop before S3 download"
    }

    $mock.Reply = 'success'
    $mock.Table = @('num #instances #bytes class name', 'Total 0 0')
    $failure = $null
    try { & $entry @common -Action Histogram -LocalOutputDir $local }
    catch { $failure = $_.Exception.Message }
    Assert-True ($failure -match 'クラス行' -and @(Get-ChildItem -LiteralPath $local -Filter '*_histogram.txt').Count -eq 1) 'exit zero with zero histogram rows does not publish a new file'

    # Linux verification of the actual remote POSIX command with stub executables.
    # Standalone Windows invocation still tests native-safe argument shape and response handling.
    if ([Environment]::OSVersion.Platform -ne [PlatformID]::Win32NT) {
        $bin = Join-Path $work 'stub-bin'
        [void][IO.Directory]::CreateDirectory($bin)
        $stubs = @{
            jcmd = @'
#!/bin/sh
printf '<%s>' "$@" >> "$TRACE_FILE"
printf '\n' >> "$TRACE_FILE"
if [ "$#" -eq 0 ]; then
    printf '%s\n' '123 org.jboss.as.standalone' '456 jdk.jcmd/sun.tools.jcmd.JCmd'
    exit 0
fi
case "$2" in
    GC.run) [ "$MODE" != fail-gc ] || exit 7 ;;
    GC.class_histogram) printf '%s\n' 'num #instances #bytes class name' '1: 1 16 example.Test' 'Total 1 16' ;;
    VM.flags)
        printf '%s\n' '   size_t MaxHeapSize = 5725224960 {product} {command line}'
        if [ "$MODE" = duplicate ]; then printf '%s\n' 'size_t MaxHeapSize := 10'; fi ;;
    GC.heap_dump)
        case "$MODE" in
            empty-dump) : > "$3"; printf '%s\n' 'Heap dump file created [0 bytes in 0.001 secs]' ;;
            incomplete-dump) printf 'partial' > "$3"; printf '%s\n' 'Dump file is incomplete: No space left on device' ;;
            *) printf 'stub dump' > "$3"; printf '%s\n' 'Heap dump file created [9 bytes in 0.001 secs]' ;;
        esac ;;
    *) exit 98 ;;
esac
'@
            df = @'
#!/bin/sh
case "$DISK_FREE" in
    ''|*[!0-9]*) avail="$DISK_FREE" ;;
    *) avail=$(( DISK_FREE / 1024 )) ;;
esac
printf 'Filesystem 1024-blocks Used Available Capacity Mounted on\n'
printf '/dev/root 99999999 0 %s 1%% /\n' "$avail"
'@
            sleep = "#!/bin/sh`nexit 0"
            aws = @'
#!/bin/sh
printf '<%s>\n' "$@" >> "$TRACE_FILE"
[ -f "$3" ]
'@
        }
        foreach ($name in $stubs.Keys) {
            $file = Join-Path $bin $name
            [IO.File]::WriteAllText($file, ($stubs[$name].Replace("`r`n", "`n") + "`n"), (New-Object Text.UTF8Encoding($false)))
            & chmod +x $file
            if ($LASTEXITCODE -ne 0) { throw "chmod failed: $file" }
        }
        $oldPath = $env:PATH
        $oldMode = $env:MODE
        $oldTrace = $env:TRACE_FILE
        $oldDisk = $env:DISK_FREE
        try {
            $env:PATH = "$bin$([IO.Path]::PathSeparator)$oldPath"
            $env:TRACE_FILE = Join-Path $work 'trace.log'
            $env:MODE = 'fail-gc'
            $result = @(& /bin/sh -c $commands[0] 2>&1)
            Assert-True ($LASTEXITCODE -eq 7 -and $result -contains '__CAPTURE_EXIT__=7') 'first Full GC failure propagates'
            Assert-True (@(Get-Content -LiteralPath $env:TRACE_FILE | Where-Object { $_ -match 'GC\.run' }).Count -eq 1) 'second GC is skipped after first GC failure'

            $env:MODE = 'success'
            $result = @(& /bin/sh -c $commands[1] 2>&1)
            Assert-True ($LASTEXITCODE -eq 0 -and $result -contains '__CAPTURE_EXIT__=0') 'actual POSIX histogram command succeeds'
            Assert-True ((Get-Content -LiteralPath $env:TRACE_FILE -Raw).Contains('<123><GC.class_histogram><-all>')) 'JVM PID and -all survive transport'

            $env:DISK_FREE = '6000000000'
            $result = @(& /bin/sh -c $commands[2] 2>&1)
            $diskError = $LASTEXITCODE
            Assert-True ($diskError -eq 3 -and $result -contains '__CAPTURE_EXIT__=3') 'available space for raw alone is rejected before dump'
            Assert-True ((Get-Content -LiteralPath $env:TRACE_FILE -Raw) -notmatch 'GC\.heap_dump') 'no dump when disk space is insufficient'

            $env:DISK_FREE = 'unknown'
            $result = @(& /bin/sh -c $commands[2] 2>&1)
            Assert-True ($LASTEXITCODE -eq 3 -and $result -contains '__CAPTURE_EXIT__=3') 'untrustworthy df is rejected'
            $env:DISK_FREE = '12000000000'
            $env:MODE = 'duplicate'
            $result = @(& /bin/sh -c $commands[2] 2>&1)
            Assert-True ($LASTEXITCODE -eq 3 -and $result -contains '__CAPTURE_EXIT__=3') 'duplicate MaxHeapSize is rejected'
            Assert-True ((Get-Content -LiteralPath $env:TRACE_FILE -Raw) -notmatch 'GC\.heap_dump') 'invalid disk and flag output prevented actual dump'
            $env:MODE = 'success'
            $result = @(& /bin/sh -c $commands[2] 2>&1)
            Assert-True ($LASTEXITCODE -eq 0 -and $result -contains '__CAPTURE_EXIT__=0') 'actual POSIX heap dump and S3 upload succeed under stubs'
            Assert-True ((Get-Content -LiteralPath $env:TRACE_FILE -Raw).Contains("<s3://test-bucket/result's 日本語/")) 'S3 key apostrophe, whitespace and UTF-8 survive as one argument'
            Assert-True (@(Get-ChildItem -LiteralPath $remote -Filter '*.hprof.gz').Count -eq 1) 'dump path apostrophe, whitespace and UTF-8 survive; KeepContainerFile preserves gzip'

            Remove-Item -LiteralPath (Get-ChildItem -LiteralPath $remote -Filter '*.hprof.gz').FullName -Force
            $env:MODE = 'empty-dump'
            $result = @(& /bin/sh -c $commands[2] 2>&1)
            Assert-True ($LASTEXITCODE -eq 1 -and $result -contains '__CAPTURE_EXIT__=1' -and
                @(Get-ChildItem -LiteralPath $remote -Filter '*.hprof*').Count -eq 0) 'exit zero from jcmd with empty dump cannot gzip or publish'

            $env:MODE = 'incomplete-dump'
            $result = @(& /bin/sh -c $commands[2] 2>&1)
            Assert-True ($LASTEXITCODE -eq 1 -and $result -contains '__CAPTURE_EXIT__=1' -and
                @(Get-ChildItem -LiteralPath $remote -Filter '*.hprof*').Count -eq 0) 'exit zero from jcmd with a truncated (incomplete) dump cannot gzip or publish'

        }
        finally {
            $env:PATH = $oldPath
            $env:MODE = $oldMode
            $env:TRACE_FILE = $oldTrace
            $env:DISK_FREE = $oldDisk
        }
    }
}
finally { Remove-Item -LiteralPath $work -Recurse -Force }


# Failure stubs intentionally set LASTEXITCODE. Report the suite result, not the stub exit.
exit 0
