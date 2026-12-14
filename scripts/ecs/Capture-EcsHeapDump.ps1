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
    # 試験中: 低負荷なクラスヒストグラムのみ繰り返し取得 (S3不要・標準出力から直接保存)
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

    [int]$MinFreeSpaceMB = 4096,

    [switch]$RunGcBeforeDump,

    [switch]$IncludeUnreachableInHistogram,

    [switch]$KeepContainerFile,

    [string]$LocalOutputDir = '.\dumps',

    [switch]$DryRun,

    # STW を伴う操作 (GC.run / GC.heap_dump) の実行前確認をスキップする (非対話実行用)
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
    $out = & aws @($allArgs.ToArray()) 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw ("aws コマンド失敗 (ExitCode={0}): {1}" -f $LASTEXITCODE, ($out -join "`n"))
    }
    return ($out -join "`n")
}

function Assert-CaptureExitCode {
    param([string]$Output, [string]$Context)
    if ($DryRun) { return }
    if ([string]::IsNullOrEmpty($Output)) { return }
    $m = [regex]::Match($Output, '__CAPTURE_EXIT__=(\d+)')
    if ($m.Success) {
        $rc = [int]$m.Groups[1].Value
        if ($rc -ne 0) {
            throw ("{0}: コンテナ内コマンドが失敗しました (exit {1})。出力内容を確認してください。" -f $Context, $rc)
        }
        return
    }
    # マーカーが無い場合でも、コンテナ側スクリプトの ERR 行があれば失敗として扱う
    # (PID 特定失敗時は exit で即終了するためマーカー自体が出力されない)。
    $errMatch = [regex]::Match($Output, '(?m)^.*ERR:.*$')
    if ($errMatch.Success) {
        throw ("{0}: コンテナ内コマンドが失敗しました: {1}" -f $Context, $errMatch.Value.Trim())
    }
    Write-Warning ("{0}: コンテナ内コマンドの終了マーカーを確認できませんでした。Session Manager の出力が途中で切断された可能性があります。" -f $Context)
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
        if ($null -eq $tasksObj.taskArns -or $tasksObj.taskArns.Count -eq 0) {
            throw "実行中の ECS タスクが見つかりません (Cluster=$Cluster, Service=$Service)"
        }
        $selectedArn = [string]$tasksObj.taskArns[0]
        if ($tasksObj.taskArns.Count -gt 1) {
            # 先頭タスクの無条件採用は、意図しない (トラフィック処理中の) タスクへ
            # STW を発生させ得るため、複数稼働時は明示的に選択させる。
            if (-not [Environment]::UserInteractive) {
                throw ("複数の ECS タスクが稼働しています ({0} 件)。対象を特定できないため -TaskId を明示指定してください。" -f $tasksObj.taskArns.Count)
            }
            Write-Host '複数のタスクが稼働しています。対象を選択してください:' -ForegroundColor Yellow
            for ($ti = 0; $ti -lt $tasksObj.taskArns.Count; $ti++) {
                Write-Host ("  [{0}] {1}" -f $ti, [string]$tasksObj.taskArns[$ti])
            }
            $sel = Read-Host '番号を入力してください'
            $selIdx = -1
            if (-not [int]::TryParse($sel, [ref]$selIdx) -or $selIdx -lt 0 -or $selIdx -ge $tasksObj.taskArns.Count) {
                throw "タスク選択が不正です: '$sel'"
            }
            $selectedArn = [string]$tasksObj.taskArns[$selIdx]
        }
        $TaskId = $selectedArn.Split('/')[-1]
        Write-Host ("対象タスク: {0} (稼働タスク数: {1})" -f $TaskId, $tasksObj.taskArns.Count) -ForegroundColor Green
    }
}

$taskShort = if ($TaskId.Length -gt 8) { $TaskId.Substring(0, 8) } else { $TaskId }
$ts = Get-Date -Format 'yyyyMMdd_HHmmss'
$phaseLower = $Phase.ToLowerInvariant()
$suffix = if (-not [string]::IsNullOrEmpty($Label)) { "_$Label" } else { '' }
$baseName = "{0}_{1}_{2}{3}" -f $ts, $phaseLower, $taskShort, $suffix

if (-not (Test-Path -LiteralPath $LocalOutputDir)) {
    New-Item -ItemType Directory -Path $LocalOutputDir -Force | Out-Null
}
$absLocalDir = [System.IO.Path]::GetFullPath($LocalOutputDir)

# コンテナ内で JBoss EAP 8.1.9 の JVM PID を自動特定する POSIX シェル断片
$pidSnippet = 'PID=$(jcmd | grep -E "jboss-modules\.jar|org\.jboss\.as\.standalone|wildfly" | head -n 1 | awk "{print \$1}"); if [ -z "$PID" ]; then PID=$(jcmd | grep -v "jdk.jcmd" | head -n 1 | awk "{print \$1}"); fi; if [ -z "$PID" ]; then echo "ERR: JVM PID not found" >&2; exit 2; fi'

# STW を伴う操作 (GC.run / GC.heap_dump) の実行前確認
$needsStwConfirm = $RunGcBeforeDump -or ($Action -eq 'HeapDump' -or $Action -eq 'Both')
if ($needsStwConfirm -and -not $Force -and -not $DryRun) {
    Write-Host ("対象: Cluster={0} / Task={1} / Container={2} / Phase={3} / Action={4}{5}" -f $Cluster, $TaskId, $Container, $Phase, $Action, $(if ($RunGcBeforeDump) { ' / GC.run あり' } else { '' })) -ForegroundColor Yellow
    if (-not [Environment]::UserInteractive) {
        throw 'GC.run / GC.heap_dump は対象タスクに STW を発生させます。非対話環境で実行する場合は内容を確認のうえ -Force を指定してください。'
    }
    $ans = Read-Host 'GC.run / GC.heap_dump は対象タスクに STW (処理停止) を発生させます。実行してよいですか？ (y/N)'
    if ($ans -notmatch '^(y|yes)$') {
        Write-Host '中止しました。' -ForegroundColor Yellow
        return
    }
}

# オプション: 試験後ダンプ前の Full GC 実行
if ($RunGcBeforeDump) {
    Write-Host "コンテナ内 JBoss JVM に対して GC.run を実行しています..." -ForegroundColor Yellow
    $gcCmd = "sh -c '$pidSnippet; echo \"Running GC on PID=\$PID\"; jcmd \$PID GC.run; sleep 3; jcmd \$PID GC.run; echo \"__CAPTURE_EXIT__=\$?\""
    $gcOut = Invoke-AwsCli @('ecs', 'execute-command', '--cluster', $Cluster, '--task', $TaskId, '--container', $Container, '--interactive', '--command', $gcCmd)
    Assert-CaptureExitCode -Output $gcOut -Context 'GC.run'
}

# 1. GC.class_histogram 取得
if ($Action -eq 'Histogram' -or $Action -eq 'Both') {
    $histoFlag = if ($IncludeUnreachableInHistogram) { '-all' } else { '' }
    $localHistoPath = Join-Path $absLocalDir ("{0}_histogram.txt" -f $baseName)
    Write-Host ("GC.class_histogram を取得しています -> {0}" -f $localHistoPath) -ForegroundColor Cyan

    $histoCmd = "sh -c '$pidSnippet; jcmd \$PID GC.class_histogram $histoFlag; echo \"__CAPTURE_EXIT__=\$?\""
    $rawOut = Invoke-AwsCli @('ecs', 'execute-command', '--cluster', $Cluster, '--task', $TaskId, '--container', $Container, '--interactive', '--command', $histoCmd)
    # PID 特定失敗 (exit 2) などを「ヘッダ未検出のため生出力を保存」という正常系に化けさせない
    Assert-CaptureExitCode -Output $rawOut -Context 'GC.class_histogram'

    if (-not $DryRun) {
        # Session Manager バナー・ANSIコードを除去し UTF-8 (BOMなし) で保存
        $cleanLines = New-Object System.Collections.Generic.List[string]
        $inTable = $false
        foreach ($line in ($rawOut -split "`r?`n")) {
            $stripped = [regex]::Replace($line, '\x1B\[[0-9;]*[A-Za-z]', '')
            if ($stripped -match '^\s*num\s+#instances\s+#bytes') { $inTable = $true }
            if ($inTable) {
                $cleanLines.Add($stripped)
                if ($stripped -match '^\s*Total\s+\d+\s+\d+') { break }
            }
        }
        if ($cleanLines.Count -eq 0) {
            # ヘッダが見つからない場合も生出力を保存してデバッグ可能にする
            Write-Warning 'ヒストグラムヘッダを検出できなかったため生出力を保存します。出力内容を確認してください。'
            [System.IO.File]::WriteAllText($localHistoPath, $rawOut, (New-Object System.Text.UTF8Encoding($false)))
        }
        else {
            [System.IO.File]::WriteAllLines($localHistoPath, $cleanLines.ToArray(), (New-Object System.Text.UTF8Encoding($false)))
            Write-Host ("保存完了: {0} ({1} 行)" -f $localHistoPath, $cleanLines.Count) -ForegroundColor Green
        }
    }
}

# 2. GC.heap_dump (.hprof.gz) 取得＆回収
if ($Action -eq 'HeapDump' -or $Action -eq 'Both') {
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

    $uploadPart = if (-not [string]::IsNullOrEmpty($s3Uri)) {
        $cleanupPart = if ($KeepContainerFile) { '' } else { "; rm -f $remoteGz" }
        "aws s3 cp $remoteGz $s3Uri --only-show-errors$cleanupPart"
    }
    else {
        "echo ""S3Bucket未指定のためコンテナ内に保存しました: $remoteGz"""
    }

    $dumpCmd = "sh -c 'trap \"echo __CAPTURE_EXIT__=\$?\" EXIT; set -e; mkdir -p $ContainerDumpDir; " +
        "$pidSnippet; " +
        "FREE_MB=\$(df -Pm $ContainerDumpDir | tail -1 | awk \"{print \\\$4}\"); " +
        "HEAP_BYTES=\$(jcmd \$PID VM.flags -all | grep -o \"MaxHeapSize *:= *[0-9]*\" | grep -o \"[0-9]*\$\" || true); " +
        "HEAP_MB=\$(( \${HEAP_BYTES:-0} / 1048576 )); " +
        "REQ_MB=$MinFreeSpaceMB; if [ \"\$HEAP_MB\" -gt \"\$REQ_MB\" ]; then REQ_MB=\$HEAP_MB; fi; " +
        "echo \"Free space on ${ContainerDumpDir}: \${FREE_MB}MB (required: \${REQ_MB}MB = max(MinFreeSpaceMB=${MinFreeSpaceMB}MB, MaxHeap=\${HEAP_MB}MB))\"; " +
        "if [ \"\$FREE_MB\" -lt \"\$REQ_MB\" ]; then echo \"ERR: Insufficient free space (\${FREE_MB}MB < \${REQ_MB}MB)\" >&2; exit 3; fi; " +
        "echo \"Capturing heap dump from PID=\$PID to $remoteRaw ...\"; " +
        "jcmd \$PID GC.heap_dump $remoteRaw; " +
        "echo \"Compressing with gzip -1 ...\"; " +
        "gzip -1 -f $remoteRaw; " +
        "ls -lh $remoteGz; " +
        "$uploadPart'"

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
