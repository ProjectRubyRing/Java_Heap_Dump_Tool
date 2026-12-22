#Requires -Version 5.1
Set-StrictMode -Version Latest

<#
.SYNOPSIS
    分析レポートを Microsoft Excel (COM) で保存するモジュール。

.NOTES
    - シートの内容・書式・グラフは C# の OpenXmlReportBuilder が作り、Excel はそのブックを開いて保存する。
      どちらのエンジンで出力しても、レポートの内容は同じになる。
    - 出力先のファイルは、保存が終わってから置き換える。途中で失敗した場合、以前のファイルはそのまま残る。
    - 使った COM 参照はすべて解放し、EXCEL.EXE が残らないようにする。
#>

# xlOpenXMLWorkbook (.xlsx)
$script:XL_OPENXML_WORKBOOK = 51

function Remove-ComReference {
    param([object]$ComObject)
    if ($null -ne $ComObject -and [Runtime.InteropServices.Marshal]::IsComObject($ComObject)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObject)
    }
}

function Save-WorkbookByExcel {
    param(
        [Parameter(Mandatory = $true)][object]$Excel,
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)][string]$Destination
    )
    $books = $null
    $book = $null
    $culture = [Threading.Thread]::CurrentThread.CurrentCulture
    try {
        $books = $Excel.Workbooks
        try {
            $book = $books.Open($Path, 0, $true)
        }
        catch {
            # Excel refuses calls in a culture that its language pack does not cover (0x80028018).
            [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo('en-US')
            $book = $books.Open($Path, 0, $true)
        }
        $book.SaveAs($Destination, $script:XL_OPENXML_WORKBOOK)
    }
    finally {
        [Threading.Thread]::CurrentThread.CurrentCulture = $culture
        if ($null -ne $book) {
            try { $book.Close($false) } catch { Write-Verbose $_.Exception.Message }
        }
        Remove-ComReference $book
        Remove-ComReference $books
    }
}

function Export-HeapAnalysisExcelCom {
    <#
    .SYNOPSIS
        CombinedAnalysisReport を Excel で .xlsx に保存し、保存先のフルパスを返す。
    #>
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
    $outDir = [IO.Path]::GetDirectoryName($fullOutPath)
    if (-not [string]::IsNullOrEmpty($outDir)) { [void][IO.Directory]::CreateDirectory($outDir) }
    $id = [Guid]::NewGuid().ToString('N')
    $builtPath = Join-Path ([IO.Path]::GetTempPath()) "JavaHeapDumpTool_Report_$id.xlsx"
    $stagedPath = Join-Path $outDir ".heap-report-$id.xlsx"
    $excel = $null

    try {
        # Excel first: without it, -ExcelEngine Auto falls back before the report is built.
        try {
            $excel = New-Object -ComObject Excel.Application
        }
        catch {
            throw "Microsoft Excel COM (Excel.Application) の起動に失敗しました。Excel がインストールされているか確認するか、-ExcelEngine OpenXml を使用してください。詳細: $($_.Exception.Message)"
        }
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.ScreenUpdating = $false
        $excel.EnableEvents = $false

        [JavaHeapDumpTool.OpenXmlReportBuilder]::Generate($Report, $builtPath, $FontName, $IncludeCharts)
        Write-Host '  -> Excel で保存しています...' -ForegroundColor Gray
        Save-WorkbookByExcel -Excel $excel -Path $builtPath -Destination $stagedPath
        if ([IO.File]::Exists($fullOutPath)) {
            [IO.File]::Replace($stagedPath, $fullOutPath, [NullString]::Value)
        }
        else {
            [IO.File]::Move($stagedPath, $fullOutPath)
        }
        return $fullOutPath
    }
    finally {
        if ($null -ne $excel) {
            try { $excel.Quit() } catch { Write-Verbose $_.Exception.Message }
            Remove-ComReference $excel
        }
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        foreach ($path in $builtPath, $stagedPath) {
            try { [IO.File]::Delete($path) } catch { Write-Warning "一時ファイルを削除できません: $path" }
        }
    }
}

Export-ModuleMember -Function Export-HeapAnalysisExcelCom
