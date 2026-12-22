#Requires -Version 5.1
<#
.SYNOPSIS
    AWS ECS Exec を使用して OpenJDK 21 + JBoss EAP 8.1.9 コンテナから
    jcmd GC.class_histogram (.txt) および GC.heap_dump (.hprof.gz) を安全に取得・回収する補助スクリプト。

.DESCRIPTION
    性能試験の「試験前 (Before)」「試験中 (During)」「試験後 (After)」に実行することで、
    Analyze-HeapDumps.ps1 がそのまま自動認識できる命名規則でダンプ群をローカルへ保存します。

    前提:
    - Windows 11 に AWS CLI v2 および Session Manager Plugin がインストール済み
    - 対象 ECS タスクで EnableExecuteCommand=true が有効
    - HPROF 回収時 (-Action HeapDump / Both) は、コンテナ内から S3 へアップロード可能な IAM タスクロール
      または EFS 共有マウント経由での回収を想定 (S3 経由時は -S3Bucket / -S3Prefix を指定)

.EXAMPLE
    # 試験前: ヒストグラムとHPROF両方取得 (S3経由でローカルへ回収)
    .\scripts\ecs\Capture-EcsHeapDump.ps1 -Cluster my-ecs-cluster -Service my-jboss-svc -Container jboss-app -Phase Before -Action Both -S3Bucket my-perf-dumps -S3Prefix run20261214 -LocalOutputDir .\dumps\run20261214

.EXAMPLE
    # 試験中: 必要なタイミングでクラスヒストグラムを取得 (JVM への負荷に注意) (S3不要・標準出力から直接保存)
    .\scripts\ecs\Capture-EcsHeapDump.ps1 -Cluster my-ecs-cluster -Service my-jboss-svc -Container jboss-app -Phase During -Action Histogram -LocalOutputDir .\dumps\run20261214

.EXAMPLE
    # 試験後: GC実行後にヒストグラムとHPROF取得
    .\scripts\ecs\Capture-EcsHeapDump.ps1 -Cluster my-ecs-cluster -Service my-jboss-svc -Container jboss-app -Phase After -Action Both -RunGcBeforeDump -S3Bucket my-perf-dumps -S3Prefix run20261214 -LocalOutputDir .\dumps\run20261214
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$Cluster,

    [string]$Service = '',

    [string]$TaskId = '',

    [Parameter(Mandatory = $true)]
    [string]$Container,

    [Parameter(Mandatory = $true)]
    [ValidateSet('Before', 'During', 'After')]
    [string]$Phase,

    [ValidateSet('Histogram', 'HeapDump', 'Both')]
    [string]$Action = 'Histogram',

    [string]$Label = '',

    [string]$Region = '',

    [string]$Profile = '',

    [string]$S3Bucket = '',

    [string]$S3Prefix = 'heap-dumps',

    [string]$ContainerDumpDir = '/tmp/heapdump',

    [ValidateRange(1, 2147483647)]
    [int]$MinFreeSpaceMB = 4096,

    [switch]$RunGcBeforeDump,

    [switch]$IncludeUnreachableInHistogram,

    [switch]$KeepContainerFile,

    [string]$LocalOutputDir = '.\dumps',

    [switch]$DryRun,

    # JVM に高負荷をかける取得コマンドの実行前確認をスキップする (非対話実行用)
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

function Invoke-AwsCli {
    param([string[]]$Arguments)
    $allArgs = New-Object System.Collections.Generic.List[string]
    foreach ($a in $Arguments) { $allArgs.Add($a) }
    if (-not [string]::IsNullOrEmpty($Region))  { $allArgs.Add('--region');  $allArgs.Add($Region) }
    if (-not [string]::IsNullOrEmpty($Profile)) { $allArgs.Add('--profile'); $allArgs.Add($Profile) }

    if ($DryRun) {
        Write-Host ("[DryRun] aws {0}" -f ($allArgs -join ' ')) -ForegroundColor DarkCyan
        return ''
    }
    # Windows PowerShell 5.1 ではリダイレクトしたネイティブ stderr が ErrorRecord になる。
    # stderr の有無で中断せず、AWS CLI の終了コードと対象コンテナの完了マーカーを確認する。
    $savedEap = $ErrorActionPreference
    try {
        $ErrorActionPreference = 'Continue'
        $nativeArgs = $allArgs.ToArray()
        $out = & aws @nativeArgs 2>&1
        $awsExit = $LASTEXITCODE
    }
    finally { $ErrorActionPreference = $savedEap }
    # 警告 (stderr) が結果に混ざると、list-tasks の JSON を読めなくなる。
    $text = New-Object System.Collections.Generic.List[string]
    $messages = New-Object System.Collections.Generic.List[string]
    foreach ($line in $out) {
        if ($line -isnot [System.Management.Automation.ErrorRecord]) { $text.Add([string]$line) }
        elseif (-not [string]::IsNullOrWhiteSpace($line.Exception.Message)) { $messages.Add($line.Exception.Message) }
    }
    if ($awsExit -ne 0) {
        throw ("aws コマンド失敗 (ExitCode={0}): {1}" -f $awsExit, (($messages.ToArray() + $text.ToArray()) -join "`n"))
    }
    if ($messages.Count -gt 0) { Write-Warning ("aws: {0}" -f ($messages -join "`n")) }
    return ($text -join "`n")
}

function ConvertTo-ShLiteral {
    param([AllowEmptyString()][string]$Value)
    $quote = [string][char]39
    return $quote + $Value.Replace($quote, $quote + '\' + $quote + $quote) + $quote
}

function New-CaptureCommand {
    param([string]$Body)

    # Windows PowerShell 5.1 のネイティブ引数処理で内部の二重引用符を失わないよう、
    # 生のシェル本文を渡さない。POSIX printf の %b で UTF-8 を復元するため追加ツールは不要。
    $source = ($script:remotePreamble + "`n" + $Body).Replace("`r`n", "`n")
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($source)
    $data = New-Object System.Text.StringBuilder
    foreach ($b in $bytes) {
        if ($b -ge 32 -and $b -le 126 -and $b -ne 34 -and $b -ne 39 -and $b -ne 92) {
            [void]$data.Append([char]$b)
        }
        else {
            [void]$data.Append('\0').Append([Convert]::ToString([int]$b, 8).PadLeft(3, '0'))
        }
    }
    $decode = 'printf %b ' + (ConvertTo-ShLiteral $data.ToString()) + ' | sh'
    return 'sh -c ' + (ConvertTo-ShLiteral $decode)
}

function Assert-CaptureExitCode {
    param([string]$Output, [string]$Context)
    if ($DryRun) { return }
    $plain = [regex]::Replace([string]$Output, '\x1B\[[0-9;?]*[A-Za-z]', '')
    $markers = [regex]::Matches($plain, '(?m)^__CAPTURE_EXIT__=([0-9]+)[ \t]*\r*$')
    if ($markers.Count -ne 1) {
        throw ("{0}: コンテナ内コマンドの終了を確認できませんでした (終了マーカー {1} 件)。取得結果は保存・回収しません。" -f $Context, $markers.Count)
    }
    $rc = [int]$markers[0].Groups[1].Value
    if ($rc -ne 0) {
        $err = [regex]::Match($plain, '(?m)^ERR:[^\r\n]*')
        $detail = if ($err.Success) { ' ' + $err.Value } else { '' }
        throw ("{0}: コンテナ内コマンドが失敗しました (exit {1})。{2}" -f $Context, $rc, $detail)
    }
}

if (-not $DryRun -and -not (Get-Command aws -ErrorAction SilentlyContinue)) {
    throw 'AWS CLI (aws) が見つかりません。AWS CLI v2 と Session Manager Plugin をインストールしてください。'
}

# TaskId 自動解決 (Service 指定時)
if ([string]::IsNullOrEmpty($TaskId)) {
    if ([string]::IsNullOrEmpty($Service)) {
        throw '-TaskId または -Service のいずれかを指定してください。'
    }
    Write-Host ("ECS サービス [{0}] の実行中タスクを検索しています..." -f $Service) -ForegroundColor Yellow
    if ($DryRun) {
        $TaskId = '0123456789abcdef0123456789abcdef'
    }
    else {
        $tasksJson = Invoke-AwsCli @('ecs', 'list-tasks', '--cluster', $Cluster, '--service-name', $Service, '--desired-status', 'RUNNING', '--output', 'json')
        $tasksObj = $tasksJson | ConvertFrom-Json
        # Capture the whole conditional so zero and one task still produce an array under StrictMode.
        $taskArnList = @(
            if ($null -ne $tasksObj -and $null -ne $tasksObj.PSObject.Properties['taskArns']) {
                $tasksObj.taskArns
            }
        )
        if ($taskArnList.Count -eq 0) {
            throw "実行中の ECS タスクが見つかりません (Cluster=$Cluster, Service=$Service)"
        }
        $selectedArn = [string]$taskArnList[0]
        if ($taskArnList.Count -gt 1) {
            # 先頭タスクの無条件採用は、意図しない (トラフィック処理中の) タスクへ
            # STW を発生させ得るため、複数稼働時は明示的に選択させる。
            if (-not [Environment]::UserInteractive) {
                throw ("複数の ECS タスクが稼働しています ({0} 件)。対象を特定できないため -TaskId を明示指定してください。" -f $taskArnList.Count)
            }
            Write-Host '複数のタスクが稼働しています。対象を選択してください:' -ForegroundColor Yellow
            for ($ti = 0; $ti -lt $taskArnList.Count; $ti++) {
                Write-Host ("  [{0}] {1}" -f $ti, [string]$taskArnList[$ti])
            }
            $sel = Read-Host '番号を入力してください'
            $selIdx = -1
            if (-not [int]::TryParse($sel, [ref]$selIdx) -or $selIdx -lt 0 -or $selIdx -ge $taskArnList.Count) {
                throw "タスク選択が不正です: '$sel'"
            }
            $selectedArn = [string]$taskArnList[$selIdx]
        }
        $TaskId = $selectedArn.Split('/')[-1]
        Write-Host ("対象タスク: {0} (稼働タスク数: {1})" -f $TaskId, $taskArnList.Count) -ForegroundColor Green
    }
}

$taskName = $TaskId.Split('/')[-1]
if ($taskName -notmatch '^[a-zA-Z0-9-]+$') { throw '-TaskId の末尾が有効なタスクIDではありません。' }
if ($Label -match '[<>:"/\\|?*\x00-\x1f]') { throw '-Label にファイル名として使えない文字が含まれています。' }
$taskShort = if ($taskName.Length -gt 8) { $taskName.Substring(0, 8) } else { $taskName }
# capture_in_container.sh (date -u) と同じく UTC で命名する。解析側はファイル名の日時を UTC として扱う。
$ts = [DateTime]::UtcNow.ToString('yyyyMMdd_HHmmss', [Globalization.CultureInfo]::InvariantCulture)
$phaseLower = $Phase.ToLowerInvariant()
$suffix = if (-not [string]::IsNullOrEmpty($Label)) { "_$Label" } else { '' }
$baseName = "{0}_{1}_{2}{3}_{4}" -f $ts, $phaseLower, $taskShort, $suffix, [Guid]::NewGuid().ToString('N').Substring(0, 12)

$absLocalDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LocalOutputDir)

# コンテナ内だけで実行する POSIX シェル。最初の失敗で中止し、すべての経路で終了値を返す。
$script:remotePreamble = @'
set -e
trap 'rc=$?; printf "\n__CAPTURE_EXIT__=%s\n" "$rc"' 0
processes=$(jcmd)
matches=$(printf '%s\n' "$processes" | awk '$1 ~ /^[0-9]+$/ && $0 !~ /jdk\.jcmd/ && $0 ~ /jboss-modules\.jar|org\.jboss\.as\.standalone|wildfly/ { print $1 }')
if [ -z "$matches" ]; then
    matches=$(printf '%s\n' "$processes" | awk '$1 ~ /^[0-9]+$/ && $0 !~ /jdk\.jcmd/ { print $1 }')
fi
case "$matches" in
    ''|*[!0-9]*) printf '%s\n' 'ERR: JVM PID cannot be determined uniquely' >&2; exit 2 ;;
esac
PID=$matches
'@

# GC.class_histogram も大型ヒープでは JVM への影響が大きいため、すべての取得を確認する。
if (-not $Force -and -not $DryRun) {
    Write-Host ("対象: Cluster={0} / Task={1} / Container={2} / Phase={3} / Action={4}{5}" -f $Cluster, $TaskId, $Container, $Phase, $Action, $(if ($RunGcBeforeDump) { ' / GC.run あり' } else { '' })) -ForegroundColor Yellow
    if (-not [Environment]::UserInteractive) {
        throw '取得コマンドは JVM に高負荷をかけます。非対話環境で実行する場合は内容を確認のうえ -Force を指定してください。'
    }
    $ans = Read-Host '取得コマンドは対象 JVM の処理を停止させる可能性があります。実行してよいですか？ (y/N)'
    if ($ans -notmatch '^(y|yes)$') {
        Write-Host '中止しました。' -ForegroundColor Yellow
        return
    }
}

if (-not $DryRun -and -not (Test-Path -LiteralPath $absLocalDir -PathType Container)) {
    New-Item -ItemType Directory -Path $absLocalDir -Force | Out-Null
}

# オプション: 試験後ダンプ前の Full GC 実行
if ($RunGcBeforeDump) {
    Write-Host "コンテナ内 JBoss JVM に対して GC.run を実行しています..." -ForegroundColor Yellow
    $gcCmd = New-CaptureCommand @'
printf 'Running GC on PID=%s\n' "$PID"
jcmd "$PID" GC.run
sleep 3
jcmd "$PID" GC.run
'@
    $gcOut = Invoke-AwsCli @('ecs', 'execute-command', '--cluster', $Cluster, '--task', $TaskId, '--container', $Container, '--interactive', '--command', $gcCmd)
    Assert-CaptureExitCode -Output $gcOut -Context 'GC.run'
}

# 1. GC.class_histogram 取得
if ($Action -eq 'Histogram' -or $Action -eq 'Both') {
    $histoFlag = if ($IncludeUnreachableInHistogram) { '-all' } else { '' }
    $localHistoPath = Join-Path $absLocalDir ("{0}_histogram.txt" -f $baseName)
    Write-Host ("GC.class_histogram を取得しています -> {0}" -f $localHistoPath) -ForegroundColor Cyan

    $histoCmd = New-CaptureCommand ('jcmd "$PID" GC.class_histogram ' + $histoFlag)
    $rawOut = Invoke-AwsCli @('ecs', 'execute-command', '--cluster', $Cluster, '--task', $TaskId, '--container', $Container, '--interactive', '--command', $histoCmd)
    # PID 特定失敗 (exit 2) などを「ヘッダ未検出のため生出力を保存」という正常系に化けさせない
    Assert-CaptureExitCode -Output $rawOut -Context 'GC.class_histogram'

    if (-not $DryRun) {
        # Session Manager バナー・ANSIコードを除去し UTF-8 (BOMなし) で保存
        $cleanLines = New-Object System.Collections.Generic.List[string]
        $inTable = $false
        $hasTotal = $false
        $hasRows = $false
        foreach ($line in ($rawOut -split "`r?`n")) {
            $stripped = [regex]::Replace($line, '\x1B\[[0-9;?]*[A-Za-z]', '').TrimEnd("`r")
            if ($stripped -match '^\s*num\s+#instances\s+#bytes') { $inTable = $true }
            if ($inTable) {
                $cleanLines.Add($stripped)
                if ($stripped -match '^\s*\d+:\s+[0-9,]+\s+[0-9,]+\s+\S') { $hasRows = $true }
                if ($stripped -match '^\s*Total\s+[0-9,]+\s+[0-9,]+\s*$') { $hasTotal = $true; break }
            }
        }
        if (-not $hasTotal -or -not $hasRows) {
            throw 'GC.class_histogram のヘッダ、クラス行、または Total 行を確認できませんでした。解析対象ファイルは保存しません。'
        }
        [System.IO.File]::WriteAllLines($localHistoPath, $cleanLines.ToArray(), (New-Object System.Text.UTF8Encoding($false)))
        Write-Host ("保存完了: {0} ({1} 行)" -f $localHistoPath, $cleanLines.Count) -ForegroundColor Green
    }
}

# 2. GC.heap_dump (.hprof.gz) 取得＆回収
if ($Action -eq 'HeapDump' -or $Action -eq 'Both') {
    if (-not $ContainerDumpDir.StartsWith('/') -or $ContainerDumpDir -match '[\x00-\x1f]' -or $ContainerDumpDir -match '(^|/)\.\.(/|$)') {
        throw '-ContainerDumpDir は制御文字や .. を含まないコンテナ内の絶対パスを指定してください。'
    }
    if (-not [string]::IsNullOrEmpty($S3Bucket) -and ($S3Bucket -match '[\s/\\]' -or $S3Bucket.StartsWith('s3://', [System.StringComparison]::OrdinalIgnoreCase))) {
        throw '-S3Bucket には s3:// を除いたバケット名のみを指定してください。'
    }
    $remoteRaw = "{0}/{1}.hprof" -f $ContainerDumpDir.TrimEnd('/'), $baseName
    $remoteGz  = "{0}.gz" -f $remoteRaw
    $localGz   = Join-Path $absLocalDir ("{0}.hprof.gz" -f $baseName)

    $s3Uri = ''
    if (-not [string]::IsNullOrEmpty($S3Bucket)) {
        $cleanPrefix = $S3Prefix.Trim('/')
        $s3Uri = if ([string]::IsNullOrEmpty($cleanPrefix)) {
            "s3://{0}/{1}.hprof.gz" -f $S3Bucket, $baseName
        }
        else {
            "s3://{0}/{1}/{2}.hprof.gz" -f $S3Bucket, $cleanPrefix, $baseName
        }
    }

    $dumpSettings = @(
        'dump_dir=' + (ConvertTo-ShLiteral $ContainerDumpDir)
        'raw=' + (ConvertTo-ShLiteral $remoteRaw)
        'gz=' + (ConvertTo-ShLiteral $remoteGz)
        's3_uri=' + (ConvertTo-ShLiteral $s3Uri)
        'keep=' + $(if ($KeepContainerFile) { '1' } else { '0' })
        'minimum=' + $MinFreeSpaceMB.ToString([Globalization.CultureInfo]::InvariantCulture)
    ) -join "`n"
    $dumpBody = @'
trap 'rc=$?; if [ "$rc" -ne 0 ]; then rm -f "$raw" 2>/dev/null || true; if [ "$keep" -eq 0 ] && [ -n "$s3_uri" ]; then rm -f "$gz" 2>/dev/null || true; fi; fi; printf "\n__CAPTURE_EXIT__=%s\n" "$rc"' 0
if [ -n "$s3_uri" ] && ! command -v aws >/dev/null 2>&1; then
    printf '%s\n' 'ERR: aws CLI not found inside container' >&2; exit 2
fi
mkdir -p "$dump_dir"
if ! flags=$(jcmd "$PID" VM.flags -all) ||
   ! heap_bytes=$(printf '%s\n' "$flags" | awk '
       $2 == "MaxHeapSize" {
           seen++
           if (($3 == "=" || $3 == ":=") && $4 ~ /^[1-9][0-9]*$/ && length($4) <= 18) value=$4
       }
       END { if (seen != 1 || value == "") exit 1; print value }'); then
    printf '%s\n' 'ERR: Unable to read MaxHeapSize' >&2; exit 3
fi
if ! disk_info=$(LC_ALL=C df -P -k -- "$dump_dir") ||
   ! free_kb=$(printf '%s\n' "$disk_info" | awk '
       NR == 2 && NF >= 6 && ($4 == "0" || $4 ~ /^[1-9][0-9]*$/) && length($4) <= 15 { value=$4 }
       END { if (NR != 2 || value == "") exit 1; print value }'); then
    printf '%s\n' 'ERR: Unable to read available disk space' >&2; exit 3
fi
free_bytes=$(( free_kb * 1024 ))
# raw と gzip は一時共存する。2 * Xmx + 256 MiB は必要量の保守的な目安。
required_bytes=$(( heap_bytes * 2 + 256 * 1048576 ))
minimum_bytes=$(( minimum * 1048576 ))
if [ "$minimum_bytes" -gt "$required_bytes" ]; then required_bytes=$minimum_bytes; fi
printf 'Free space on %s: %s bytes (estimated requirement: %s bytes)\n' "$dump_dir" "$free_bytes" "$required_bytes"
if [ "$free_bytes" -lt "$required_bytes" ]; then printf '%s\n' 'ERR: Insufficient free space' >&2; exit 3; fi
if ! command -v gzip >/dev/null 2>&1; then printf '%s\n' 'ERR: gzip not found' >&2; exit 3; fi
printf 'Capturing heap dump from PID=%s to %s ...\n' "$PID" "$raw"
# jcmd exits 0 even for "Unable to create" and "Dump file is incomplete"
# (disk exhausted mid-write leaves a truncated file). Require its completion line.
if ! dump_log=$(jcmd "$PID" GC.heap_dump "$raw" 2>&1); then
    printf '%s\n' "$dump_log" >&2; printf '%s\n' 'ERR: GC.heap_dump failed' >&2; exit 1
fi
printf '%s\n' "$dump_log"
case "$dump_log" in
    *"Dump file is incomplete"*|*"Unable to create"*)
        printf '%s\n' 'ERR: GC.heap_dump reported an incomplete or failed dump' >&2; exit 1 ;;
    *"Heap dump file created"*) ;;
    *) printf '%s\n' 'ERR: GC.heap_dump completion message not found' >&2; exit 1 ;;
esac
if [ ! -s "$raw" ]; then printf '%s\n' 'ERR: No nonempty heap dump was written' >&2; exit 1; fi
gzip -1 -f "$raw"
ls -lh "$gz"
if [ -n "$s3_uri" ]; then
    aws s3 cp "$gz" "$s3_uri" --only-show-errors
    if [ "$keep" -eq 0 ]; then rm -f "$gz"; fi
else
    printf 'Saved in container: %s\n' "$gz"
fi
'@
    $dumpCmd = New-CaptureCommand ($dumpSettings + "`n" + $dumpBody)

    Write-Host ("コンテナ内で GC.heap_dump + gzip を実行しています (Phase={0})..." -f $Phase) -ForegroundColor Cyan
    $dumpOut = Invoke-AwsCli @('ecs', 'execute-command', '--cluster', $Cluster, '--task', $TaskId, '--container', $Container, '--interactive', '--command', $dumpCmd)
    Assert-CaptureExitCode -Output $dumpOut -Context 'GC.heap_dump'
    if (-not [string]::IsNullOrEmpty($dumpOut)) {
        Write-Host $dumpOut -ForegroundColor Gray
    }

    if (-not [string]::IsNullOrEmpty($s3Uri)) {
        Write-Host ("S3 からローカルへダウンロードしています: {0} -> {1}" -f $s3Uri, $localGz) -ForegroundColor Cyan
        [void](Invoke-AwsCli @('s3', 'cp', $s3Uri, $localGz))
        Write-Host ("回収完了: {0}" -f $localGz) -ForegroundColor Green
    }
    else {
        Write-Warning ("-S3Bucket が未指定のため自動ダウンロードはスキップしました。コンテナ内 {0} (または EFS マウント先) から手動回収してください。" -f $remoteGz)
    }
}

Write-Host "`n完了しました。すべてのフェーズ取得後、以下でExcel分析を実行できます:" -ForegroundColor Green
Write-Host ("  .\Analyze-HeapDumps.ps1 -InputDir `"{0}`"" -f $absLocalDir) -ForegroundColor White
