#Requires -Version 5.1
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    C# 5.0 コア解析エンジン (HeapDumpEngine / HistogramParser / OpenXml) を
    PowerShell 5.1 (.NET Framework 4.x) および PowerShell 7 (.NET) の
    Add-Type でコンパイル・キャッシュ・ロードするモジュール。
#>

function Remove-StaleEngineCache {
    # A new DLL is written whenever the engine sources change. Delete the older builds for the
    # same runtime (and DLL names from versions without a runtime tag) so .cache does not grow
    # without limit. Files still loaded by another PowerShell process are locked and skipped.
    param(
        [Parameter(Mandatory = $true)][string]$CacheDir,
        [Parameter(Mandatory = $true)][string]$RuntimeTag,
        [Parameter(Mandatory = $true)][string]$KeepPath
    )
    try {
        $keepName = [System.IO.Path]::GetFileName($KeepPath)
        $sameRuntime = '^JavaHeapDumpTool\.Core\.' + [regex]::Escape($RuntimeTag) + '\.[0-9A-F]{12}\.dll$'
        $legacyName = '^JavaHeapDumpTool\.Core\.[0-9A-F]{12}\.dll$'
        foreach ($file in @(Get-ChildItem -LiteralPath $CacheDir -Filter 'JavaHeapDumpTool.Core.*.dll' -File -ErrorAction Stop)) {
            if ($file.Name -eq $keepName) { continue }
            $stale = ($file.Name -match $sameRuntime) -or ($file.Name -match $legacyName) -or
                ($file.Name -like '*.tmp.dll' -and $file.LastWriteTimeUtc -lt [DateTime]::UtcNow.AddDays(-1))
            if ($stale) {
                try { Remove-Item -LiteralPath $file.FullName -Force -ErrorAction Stop } catch { Write-Verbose "古いキャッシュ DLL を削除できません (使用中の可能性): $($file.FullName)" }
            }
        }
    }
    catch {
        Write-Verbose "キャッシュフォルダの整理をスキップしました: $($_.Exception.Message)"
    }
}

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

    # すでにロード済みの場合、同一 AppDomain では型のアンロード不可
    $alreadyLoaded = ([System.Management.Automation.PSTypeName]'JavaHeapDumpTool.HprofAnalyzer').Type -ne $null
    if ($alreadyLoaded) {
        if ($ForceRecompile) {
            Write-Warning 'JavaHeapDumpTool.HprofAnalyzer は現在の PowerShell セッションにロード済みのため、同一プロセス内での再ロードはできません。ソース変更を反映するには新しい PowerShell セッションで -ForceRecompile を実行してください。'
        }
        return
    }

    $sourceFiles = @(
        (Join-Path $CoreSourceDir 'HeapDumpEngine.cs'),
        (Join-Path $CoreSourceDir 'HprofBatch.cs'),
        (Join-Path $CoreSourceDir 'LeafArrays.cs'),
        (Join-Path $CoreSourceDir 'HistogramParser.cs'),
        (Join-Path $CoreSourceDir 'EclipseMatParser.cs'),
        (Join-Path $CoreSourceDir 'EclipseMatSuspectDetails.cs'),
        (Join-Path $CoreSourceDir 'JhatComparison.cs'),
        (Join-Path $CoreSourceDir 'ReportDesign.cs'),
        (Join-Path $CoreSourceDir 'HeapObjectReader.cs'),
        (Join-Path $CoreSourceDir 'HeapContentInspector.cs'),
        (Join-Path $CoreSourceDir 'SuspectDeepDive.cs'),
        (Join-Path $CoreSourceDir 'OpenXmlWorkbookWriter.cs'),
        (Join-Path $CoreSourceDir 'OpenXmlDrawing.cs'),
        (Join-Path $CoreSourceDir 'FigureSheet.cs'),
        (Join-Path $CoreSourceDir 'MatFigureSheet.cs'),
        (Join-Path $CoreSourceDir 'JhatFigureSheet.cs'),
        (Join-Path $CoreSourceDir 'SuspectFigureSheet.cs'),
        (Join-Path $CoreSourceDir 'FigureReportBuilder.cs'),
        (Join-Path $CoreSourceDir 'OpenXmlReportBuilder.cs')
    )

    foreach ($sf in $sourceFiles) {
        if (-not (Test-Path -LiteralPath $sf)) {
            throw "コアエンジンソースファイルが見つかりません: $sf"
        }
    }

    $isCoreRuntime = ($PSVersionTable.ContainsKey('PSEdition') -and $PSVersionTable.PSEdition -eq 'Core')
    $runtimeTag = if ($isCoreRuntime) {
        "Core_$($PSVersionTable.PSVersion.Major)_$([System.Environment]::Version.Major)"
    }
    else {
        "Desktop_$([System.Environment]::Version.Major).$([System.Environment]::Version.Minor)"
    }

    # ソース群 + ランタイム識別子の SHA-256 ハッシュを計算して DLL キャッシュキーを生成
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $hashBuilder = New-Object System.Text.StringBuilder
    try {
        [void]$hashBuilder.Append($runtimeTag).Append('|')
        foreach ($sf in $sourceFiles) {
            $bytes = [System.IO.File]::ReadAllBytes($sf)
            $hBytes = $sha.ComputeHash($bytes)
            [void]$hashBuilder.Append(([BitConverter]::ToString($hBytes) -replace '-', ''))
        }
        $finalHashBytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($hashBuilder.ToString()))
        $shortHash = ([BitConverter]::ToString($finalHashBytes) -replace '-', '').Substring(0, 12)
    }
    finally {
        $sha.Dispose()
    }

    # 標準アセンブリ参照 (.NET Framework 4.8 / .NET 6+)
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
            $dllPath = Join-Path $CacheDir ("JavaHeapDumpTool.Core.{0}.{1}.dll" -f $runtimeTag, $shortHash)
            if ((-not $ForceRecompile) -and (Test-Path -LiteralPath $dllPath)) {
                [void][System.Reflection.Assembly]::LoadFrom($dllPath)
                return
            }
        }
        catch {
            $dllPath = $null
        }
    }

    if ($isCoreRuntime) {
        # PowerShell 7+ (.NET): -ReferencedAssemblies replaces the default framework reference set.
        # Keep the defaults so generic collections and other framework types remain available.
        # Add-Type on PowerShell 7 compiles a debuggable assembly with JIT optimization disabled
        # unless /optimize+ is passed explicitly (measured: about 2.5x slower HPROF analysis).
        $coreCompilerOptions = @('/langversion:5', '/optimize+')
        if (-not [string]::IsNullOrEmpty($dllPath)) {
            $tmpDll = "{0}.{1}.tmp.dll" -f $dllPath, ([Guid]::NewGuid().ToString('N').Substring(0, 8))
            try {
                Add-Type -LiteralPath $sourceFiles -CompilerOptions $coreCompilerOptions -OutputAssembly $tmpDll -OutputType Library -ErrorAction Stop
                if (Test-Path -LiteralPath $dllPath) {
                    if ($ForceRecompile) {
                        Move-Item -LiteralPath $tmpDll -Destination $dllPath -Force
                    }
                    else {
                        Remove-Item -LiteralPath $tmpDll -Force -ErrorAction SilentlyContinue
                    }
                }
                else {
                    try {
                        Move-Item -LiteralPath $tmpDll -Destination $dllPath -ErrorAction Stop
                    }
                    catch {
                        Remove-Item -LiteralPath $tmpDll -Force -ErrorAction SilentlyContinue
                    }
                }
                if (Test-Path -LiteralPath $dllPath) {
                    [void][System.Reflection.Assembly]::LoadFrom($dllPath)
                    Remove-StaleEngineCache -CacheDir $CacheDir -RuntimeTag $runtimeTag -KeepPath $dllPath
                    return
                }
            }
            catch {
                Remove-Item -LiteralPath $tmpDll -Force -ErrorAction SilentlyContinue
                Write-Verbose "キャッシュDLL生成をスキップしインメモリコンパイルを実行します: $($_.Exception.Message)"
            }
        }

        Add-Type -LiteralPath $sourceFiles -CompilerOptions $coreCompilerOptions -ErrorAction Stop
        return
    }

    # Windows PowerShell 5.1 (.NET Framework): コンパイラ最適化 (/optimize+) を有効にして Add-Type 実行
    $compilerParams = New-Object System.CodeDom.Compiler.CompilerParameters
    $compilerParams.CompilerOptions = '/optimize+ /nologo'
    $compilerParams.TreatWarningsAsErrors = $false
    foreach ($ra in $refAssemblies) {
        if ($ra -eq 'System.IO.Compression' -or $ra -eq 'System.IO.Compression.FileSystem') {
            try {
                Add-Type -AssemblyName $ra -ErrorAction Stop
                $asm = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq $ra } | Select-Object -First 1
                if ($null -ne $asm -and -not [string]::IsNullOrEmpty($asm.Location)) {
                    [void]$compilerParams.ReferencedAssemblies.Add($asm.Location)
                }
                else {
                    [void]$compilerParams.ReferencedAssemblies.Add($ra + '.dll')
                }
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
        $tmpDll = "{0}.{1}.tmp.dll" -f $dllPath, ([Guid]::NewGuid().ToString('N').Substring(0, 8))
        try {
            $compilerParams.GenerateInMemory = $false
            $compilerParams.OutputAssembly = $tmpDll
            Add-Type -LiteralPath $sourceFiles -CompilerParameters $compilerParams -ErrorAction Stop
            if (Test-Path -LiteralPath $dllPath) {
                if ($ForceRecompile) {
                    Move-Item -LiteralPath $tmpDll -Destination $dllPath -Force
                }
                else {
                    Remove-Item -LiteralPath $tmpDll -Force -ErrorAction SilentlyContinue
                }
            }
            else {
                try {
                    Move-Item -LiteralPath $tmpDll -Destination $dllPath -ErrorAction Stop
                }
                catch {
                    Remove-Item -LiteralPath $tmpDll -Force -ErrorAction SilentlyContinue
                }
            }
            if (Test-Path -LiteralPath $dllPath) {
                [void][System.Reflection.Assembly]::LoadFrom($dllPath)
                Remove-StaleEngineCache -CacheDir $CacheDir -RuntimeTag $runtimeTag -KeepPath $dllPath
                return
            }
        }
        catch {
            Remove-Item -LiteralPath $tmpDll -Force -ErrorAction SilentlyContinue
            # DLL書き出しに失敗した場合(権限等)はインメモリコンパイルへフォールバック
            Write-Verbose "キャッシュDLL生成をスキップしインメモリコンパイルを実行します: $($_.Exception.Message)"
        }
    }

    $compilerParams.GenerateInMemory = $true
    $compilerParams.OutputAssembly = $null
    Add-Type -LiteralPath $sourceFiles -CompilerParameters $compilerParams -ErrorAction Stop
}

Export-ModuleMember -Function Initialize-HeapDumpEngine
