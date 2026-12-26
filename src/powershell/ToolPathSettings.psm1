#Requires -Version 5.1
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Eclipse MAT と Java 8 (jhat) のパスを、この PC の初期設定として保存・読み込みするモジュール。

.NOTES
    保存先は config\tool-paths.json。インストール先は PC ごとに異なるため、解析設定の JSON とは
    ファイルを分け、Git の管理対象にもしない。保存先は環境変数 HEAP_TOOL_PATHS_FILE で変更できる
    (ツールを共有フォルダに置く場合や、自動テストで使う)。
#>

function Get-ToolPathSettingsFile {
    $file = "$env:HEAP_TOOL_PATHS_FILE".Trim().Trim('"')
    if ($file) { return $file }
    return [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../../config/tool-paths.json'))
}

function Read-ToolPathSettings {
    <#
    .SYNOPSIS
        保存されたパスを返す。未保存なら空文字。ファイルを読めない場合は、Problem に理由を入れて返す。
    #>
    [CmdletBinding()]
    param()

    $file = Get-ToolPathSettingsFile
    $settings = [PSCustomObject]@{ File = $file; EclipseMatPath = ''; Java8Path = ''; Problem = '' }
    if (-not [IO.File]::Exists($file)) { return $settings }
    try {
        $json = [IO.File]::ReadAllText($file) | ConvertFrom-Json
        if ($json -isnot [System.Management.Automation.PSCustomObject]) { throw 'JSON オブジェクトではありません。' }
        $paths = @{}
        foreach ($name in 'EclipseMatPath', 'Java8Path') {
            $property = $json.PSObject.Properties[$name]
            $paths[$name] = if ($null -ne $property) { ([string]$property.Value).Trim() } else { '' }
            # "C:\new\bin" is valid JSON: \n and \b are control characters, not folders.
            if ($paths[$name] -match '[\x00-\x1f]') { throw "$($property.Name) に制御文字が含まれています。" }
        }
        $settings.EclipseMatPath = $paths.EclipseMatPath
        $settings.Java8Path = $paths.Java8Path
    }
    catch {
        $settings.Problem = "初期設定のファイルを読み込めません: $file。パスの \ は \\ と書いてください。直せない場合は、ファイルを削除して保存し直してください。詳細: $($_.Exception.Message)"
    }
    return $settings
}

function Save-ToolPathSettings {
    <#
    .SYNOPSIS
        2 つのパスを保存し、読み直した内容を返す。空文字で保存したパスは、次回から使わない。
    #>
    [CmdletBinding()]
    param(
        [string]$EclipseMatPath = '',
        [string]$Java8Path = ''
    )

    $values = [ordered]@{ eclipseMatPath = $EclipseMatPath; java8Path = $Java8Path }
    foreach ($name in @($values.Keys)) {
        # A relative path would name another folder when the tool is started from elsewhere.
        if ($values[$name]) { $values[$name] = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($values[$name]) }
    }
    $file = Get-ToolPathSettingsFile
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $file))
    [IO.File]::WriteAllText($file, ($values | ConvertTo-Json) + [Environment]::NewLine)
    return Read-ToolPathSettings
}

Export-ModuleMember -Function Read-ToolPathSettings, Save-ToolPathSettings
