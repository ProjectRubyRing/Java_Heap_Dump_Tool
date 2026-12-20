#Requires -Version 5.1
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    Excel 未導入環境 / 自動検証用の純粋 .NET OpenXML (.xlsx) レポート出力ラッパー。
#>

function Export-HeapAnalysisExcelOpenXml {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [JavaHeapDumpTool.CombinedAnalysisReport]$Report,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [string]$FontName = 'Meiryo UI',

        [bool]$IncludeCharts = $true
    )

    $fullOutPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
    [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($Report, $fullOutPath, $FontName, $IncludeCharts)
    return $fullOutPath
}

Export-ModuleMember -Function Export-HeapAnalysisExcelOpenXml
