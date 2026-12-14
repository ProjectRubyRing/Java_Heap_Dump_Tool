#Requires -Version 5.1
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    C# 5.0 コア解析エンジン (HeapDumpEngine / HistogramParser / OpenXml) を
    PowerShell 5.1 の Add-Type でコンパイル・キャッシュ・ロードするモジュール。
#>

function Initialize-HeapDumpEngine {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$CoreSourceDir,

        [string]$CacheDir = '',

        [switch]$ForceRecompile
    )

    if (-not [Environment]::Is64BitProcess) {
        Write-Warning "現在 32bit PowerShell (x86) で実行されています。500MB〜4GB の HPROF 解析には 64bit PowerShell (C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe) の使用を強く推奨します。"
    }

    # すでにロード済みなら再ロードしない
    if (-not $ForceRecompile -and ([System.Management.Automation.PSTypeName]'JavaHeapDumpTool.HprofAnalyzer').Type -ne $null) {
        return
    }

    $sourceFiles = @(
        (Join-Path $CoreSourceDir 'HeapDumpEngine.cs'),
        (Join-Path $CoreSourceDir 'HistogramParser.cs'),
        (Join-Path $CoreSourceDir 'OpenXmlWorkbookWriter.cs'),
        (Join-Path $CoreSourceDir 'OpenXmlReportBuilder.cs')
    )

    foreach ($sf in $sourceFiles) {
        if (-not (Test-Path -LiteralPath $sf)) {
            throw "コアエンジンソースファイルが見つかりません: $sf"
        }
    }

    # ソース群の SHA-256 ハッシュを計算して DLL キャッシュキーを生成
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $hashBuilder = New-Object System.Text.StringBuilder
    $combinedSource = New-Object System.Text.StringBuilder
    try {
        foreach ($sf in $sourceFiles) {
            $bytes = [System.IO.File]::ReadAllBytes($sf)
            $hBytes = $sha.ComputeHash($bytes)
            [void]$hashBuilder.Append(([BitConverter]::ToString($hBytes) -replace '-', ''))
            $text = [System.IO.File]::ReadAllText($sf, [System.Text.Encoding]::UTF8)
            [void]$combinedSource.AppendLine($text)
        }
        $finalHashBytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($hashBuilder.ToString()))
        $shortHash = ([BitConverter]::ToString($finalHashBytes) -replace '-', '').Substring(0, 12)
    }
    finally {
        $sha.Dispose()
    }

    # .NET Framework 4.5+ 標準アセンブリ (.NET 4.8 Windows 11 標準搭載)
    $refAssemblies = @(
        'System',
        'System.Core',
        'System.Xml',
        'System.IO.Compression',
        'System.IO.Compression.FileSystem'
    )

    # キャッシュ DLL が利用可能なら即座にロード (2回目以降は <50ms)
    $dllPath = $null
    if (-not [string]::IsNullOrEmpty($CacheDir)) {
        try {
            if (-not (Test-Path -LiteralPath $CacheDir)) {
                New-Item -ItemType Directory -Path $CacheDir -Force | Out-Null
            }
            $dllPath = Join-Path $CacheDir ("JavaHeapDumpTool.Core.{0}.dll" -f $shortHash)
            if ((-not $ForceRecompile) -and (Test-Path -LiteralPath $dllPath)) {
                [void][System.Reflection.Assembly]::LoadFrom($dllPath)
                return
            }
        }
        catch {
            $dllPath = $null
        }
    }

    # コンパイラ最適化 (/optimize+) を有効にして Add-Type 実行
    $compilerParams = New-Object System.CodeDom.Compiler.CompilerParameters
    $compilerParams.CompilerOptions = '/optimize+ /nologo'
    $compilerParams.TreatWarningsAsErrors = $false
    foreach ($ra in $refAssemblies) {
        if ($ra -eq 'System.IO.Compression' -or $ra -eq 'System.IO.Compression.FileSystem') {
            try {
                $asm = [System.Reflection.Assembly]::LoadWithPartialName($ra)
                if ($null -ne $asm) { [void]$compilerParams.ReferencedAssemblies.Add($asm.Location) }
                else { [void]$compilerParams.ReferencedAssemblies.Add($ra + '.dll') }
            }
            catch {
                [void]$compilerParams.ReferencedAssemblies.Add($ra + '.dll')
            }
        }
        else {
            [void]$compilerParams.ReferencedAssemblies.Add($ra + '.dll')
        }
    }

    if (-not [string]::IsNullOrEmpty($dllPath)) {
        try {
            $compilerParams.GenerateInMemory = $false
            $compilerParams.OutputAssembly = $dllPath
            Add-Type -TypeDefinition $combinedSource.ToString() -CompilerParameters $compilerParams -Language CSharp -ErrorAction Stop
            [void][System.Reflection.Assembly]::LoadFrom($dllPath)
            return
        }
        catch {
            # DLL書き出しに失敗した場合(権限等)はインメモリコンパイルへフォールバック
            Write-Verbose "キャッシュDLL生成をスキップしインメモリコンパイルを実行します: $($_.Exception.Message)"
        }
    }

    $compilerParams.GenerateInMemory = $true
    $compilerParams.OutputAssembly = $null
    Add-Type -TypeDefinition $combinedSource.ToString() -CompilerParameters $compilerParams -Language CSharp -ErrorAction Stop
}

Export-ModuleMember -Function Initialize-HeapDumpEngine
