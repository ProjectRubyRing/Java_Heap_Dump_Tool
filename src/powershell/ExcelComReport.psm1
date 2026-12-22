#Requires -Version 5.1
Set-StrictMode -Version Latest

function Get-ComSafeCount {
    param($Value)
    if ($null -eq $Value) { return 0 }
    if ($Value -is [System.Collections.ICollection]) { return $Value.Count }
    $p = $Value.PSObject.Properties['Count']
    if ($null -ne $p -and $null -ne $p.Value) { return [int]$p.Value }
    return @($Value).Count
}

<#
.SYNOPSIS
    Windows 11 / PowerShell 5.1 向け Microsoft Excel COM オートメーションによる
    9シート構成ヒープダンプ分析レポート出力モジュール。

.NOTES
    - 2次元配列 (object[,]) 一括書き込みによる高速出力
    - Excel COM カラーは BGR (R + G*256 + B*65536) へ自動変換
    - 関数名・書式はロケール非依存の英語指定 (Formula / NumberFormat) を使用
    - try / finally で全 COM 参照を FinalReleaseComObject + GC 解放し EXCEL.EXE 残留を防止
#>

# Excel COM 定数 (PIA 未ロード環境でも PowerShell 5.1 で確実に動作させるため明示定義)
$script:XL_OPENXML_WORKBOOK      = 51
$script:XL_CALC_MANUAL           = -4135
$script:XL_CALC_AUTOMATIC        = -4105
$script:XL_HALIGN_LEFT           = -4131
$script:XL_HALIGN_CENTER         = -4108
$script:XL_HALIGN_RIGHT          = -4152
$script:XL_VALIGN_CENTER         = -4108
$script:XL_CONTINUOUS            = 1
$script:XL_THIN                  = 2
$script:XL_MEDIUM                = -4138
$script:XL_LANDSCAPE             = 2
$script:XL_LINE_MARKERS          = 65
$script:XL_BAR_CLUSTERED         = 57
$script:XL_LEGEND_BOTTOM         = -4107
$script:XL_CELL_VALUE            = 1
$script:XL_EQUAL                 = 3
$script:XL_MB                    = 1048576.0
$script:BF_SET_PROP              = [System.Reflection.BindingFlags]::SetProperty -bor [System.Reflection.BindingFlags]::Public -bor [System.Reflection.BindingFlags]::Instance

function ConvertTo-ExcelBgrColor {
    param([Parameter(Mandatory = $true)][string]$Hex)
    $clean = $Hex.TrimStart('#')
    if ($clean.Length -eq 8) { $clean = $clean.Substring(2) }
    $r = [Convert]::ToInt32($clean.Substring(0, 2), 16)
    $g = [Convert]::ToInt32($clean.Substring(2, 2), 16)
    $b = [Convert]::ToInt32($clean.Substring(4, 2), 16)
    return ($r + ($g * 256) + ($b * 65536))
}

function ConvertTo-MbValue {
    param([long]$Bytes)
    return [double]$Bytes / $script:XL_MB
}

function Protect-ExcelCellText {
    param([object]$Value)
    if ($null -eq $Value) { return "" }
    $s = [string]$Value
    if ($s.Length -gt 32000) {
        $s = $s.Substring(0, 32000) + "..."
    }
    # 先頭が数式記号の文字列が意図せず数式評価されるのを防ぐ (明示的Formula以外)
    if ($s -match '^\s*[=+@-]') {
        $s = "'" + $s
    }
    return $s
}

function Release-ComObjectSafe {
    param([object]$ComObj)
    if ($null -ne $ComObj) {
        try {
            if ([System.Runtime.InteropServices.Marshal]::IsComObject($ComObj)) {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ComObj)
            }
        }
        catch {
            # Ignore cleanup errors
        }
    }
}

function Release-ComObjectFinal {
    param([object]$ComObj)
    if ($null -ne $ComObj) {
        try {
            if ([System.Runtime.InteropServices.Marshal]::IsComObject($ComObj)) {
                [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($ComObj)
            }
        }
        catch {
            # Ignore cleanup errors
        }
    }
}

function Set-ExcelBanner {
    param(
        [object]$Sheet,
        [string]$Title,
        [string]$Subtitle,
        [int]$SpanCols,
        [string]$FontName
    )
    $navyBg  = ConvertTo-ExcelBgrColor '#1F1F1F'
    $whiteFg = ConvertTo-ExcelBgrColor '#FFFFFF'
    $subFg   = ConvertTo-ExcelBgrColor '#D4D4D4'

    # 中間 COM オブジェクト (Cells / Font / Interior / Rows 等) も変数に保持して解放する。
    # 解放しない RCW は Excel プロセスへの参照を保持し続けるため、共有ヘルパーでは徹底する。
    $cells = $null; $c1a = $null; $c1b = $null; $c2a = $null; $c2b = $null
    $r1 = $null; $r2 = $null; $f1 = $null; $i1 = $null; $f2 = $null; $i2 = $null
    $rows = $null; $row1 = $null; $row2 = $null
    try {
        $cells = $Sheet.Cells
        $c1a = $cells.Item(1, 1); $c1b = $cells.Item(1, $SpanCols)
        $r1 = $Sheet.Range($c1a, $c1b)
        $r1.Merge()
        Set-ExcelCellValueSafe -TargetRange $r1 -Value (Protect-ExcelCellText $Title)
        $i1 = $r1.Interior; $i1.Color = $navyBg
        $f1 = $r1.Font; $f1.Name = $FontName; $f1.Size = 15; $f1.Bold = $true; $f1.Color = $whiteFg
        $r1.HorizontalAlignment = $script:XL_HALIGN_LEFT
        $r1.VerticalAlignment = $script:XL_VALIGN_CENTER

        $c2a = $cells.Item(2, 1); $c2b = $cells.Item(2, $SpanCols)
        $r2 = $Sheet.Range($c2a, $c2b)
        $r2.Merge()
        # Subtitle には環境名・検出WAR名 (ファイル名由来) が含まれるため数式インジェクション対策を適用する
        Set-ExcelCellValueSafe -TargetRange $r2 -Value (Protect-ExcelCellText $Subtitle)
        $i2 = $r2.Interior; $i2.Color = $navyBg
        $f2 = $r2.Font; $f2.Name = $FontName; $f2.Size = 9.5; $f2.Color = $subFg
        $r2.HorizontalAlignment = $script:XL_HALIGN_LEFT
        $r2.VerticalAlignment = $script:XL_VALIGN_CENTER

        $rows = $Sheet.Rows
        $row1 = $rows.Item(1); $row1.RowHeight = 28
        $row2 = $rows.Item(2); $row2.RowHeight = 19
    }
    finally {
        Release-ComObjectSafe $row2; Release-ComObjectSafe $row1; Release-ComObjectSafe $rows
        Release-ComObjectSafe $f2; Release-ComObjectSafe $i2; Release-ComObjectSafe $r2
        Release-ComObjectSafe $c2b; Release-ComObjectSafe $c2a
        Release-ComObjectSafe $f1; Release-ComObjectSafe $i1; Release-ComObjectSafe $r1
        Release-ComObjectSafe $c1b; Release-ComObjectSafe $c1a; Release-ComObjectSafe $cells
    }
}

function Set-ExcelSectionBar {
    param(
        [object]$Sheet,
        [int]$Row,
        [string]$Title,
        [int]$SpanCols,
        [string]$FontName
    )
    $cells = $null; $ca = $null; $cb = $null; $rng = $null
    $font = $null; $interior = $null; $borders = $null; $rows = $null; $rowObj = $null
    try {
        $cells = $Sheet.Cells
        $ca = $cells.Item($Row, 1); $cb = $cells.Item($Row, $SpanCols)
        $rng = $Sheet.Range($ca, $cb)
        $rng.Merge()
        Set-ExcelCellValueSafe -TargetRange $rng -Value (Protect-ExcelCellText $Title)
        $interior = $rng.Interior; $interior.Color = ConvertTo-ExcelBgrColor '#E5E5E5'
        $font = $rng.Font; $font.Name = $FontName; $font.Size = 11; $font.Bold = $true; $font.Color = ConvertTo-ExcelBgrColor '#171717'
        $rng.HorizontalAlignment = $script:XL_HALIGN_LEFT
        $rng.VerticalAlignment = $script:XL_VALIGN_CENTER
        $borders = $rng.Borders; $borders.LineStyle = $script:XL_CONTINUOUS; $borders.Weight = $script:XL_THIN; $borders.Color = ConvertTo-ExcelBgrColor '#BDBDBD'
        $rows = $Sheet.Rows; $rowObj = $rows.Item($Row); $rowObj.RowHeight = 22
    }
    finally {
        Release-ComObjectSafe $rowObj; Release-ComObjectSafe $rows; Release-ComObjectSafe $borders
        Release-ComObjectSafe $font; Release-ComObjectSafe $interior; Release-ComObjectSafe $rng
        Release-ComObjectSafe $cb; Release-ComObjectSafe $ca; Release-ComObjectSafe $cells
    }
}

function Set-ExcelCellValueSafe {
    param(
        [object]$TargetRange,
        [object]$Value
    )
    $v = $Value
    if ($null -ne $v -and $v -is [psobject]) {
        $v = $v.PSObject.BaseObject
    }
    if ($v -is [long] -or $v -is [uint64] -or $v -is [float] -or $v -is [decimal] -or $v -is [uint32]) {
        $v = [double]$v
    }
    elseif ($v -is [int16] -or $v -is [uint16] -or $v -is [byte] -or $v -is [sbyte]) {
        $v = [int]$v
    }
    $target = $TargetRange.PSObject.BaseObject
    try {
        $invokeArgs = New-Object 'object[]' 1
        $invokeArgs[0] = $v
        [void]$target.GetType().InvokeMember(
            'Value2',
            $script:BF_SET_PROP,
            $null,
            $target,
            $invokeArgs
        )
        return
    }
    catch {
        # PowerShell 5.1 の DLR COM バインダは同一代入式で先頭要素の型 (例: String) をキャッシュし、
        # 後続の Double/Int 代入時に InvalidCastException を投げるため、型別に独立した CallSite で代入する
        if ($null -eq $v) {
            $TargetRange.Value2 = $null
        }
        elseif ($v -is [double]) {
            $TargetRange.Value2 = [double]$v
        }
        elseif ($v -is [int]) {
            $TargetRange.Value2 = [int]$v
        }
        elseif ($v -is [bool]) {
            $TargetRange.Value2 = [bool]$v
        }
        else {
            $TargetRange.Value2 = [string]$v
        }
    }
}

function Set-ExcelSheetCellValueSafe {
    param(
        [object]$Sheet,
        [int]$Row,
        [int]$Col,
        [object]$Value
    )
    $cells = $null; $cell = $null
    try {
        $cells = $Sheet.Cells
        $cell = $cells.Item($Row, $Col)
        Set-ExcelCellValueSafe -TargetRange $cell -Value $Value
    }
    finally {
        Release-ComObjectSafe $cell
        Release-ComObjectSafe $cells
    }
}

function Set-ExcelRangeMatrixSafe {
    param(
        [object]$Sheet,
        [object]$Range,
        [int]$StartRow,
        [int]$StartCol,
        [object[,]]$Matrix
    )
    $rows = $Matrix.GetLength(0)
    $cols = $Matrix.GetLength(1)
    if ($rows -le 0 -or $cols -le 0) { return }

    # PSObject ラッパーや Int64 (32bit Excel COM で失敗し得る) を正規化した純粋な object[,] を構築
    if (([System.Management.Automation.PSTypeName]'JavaHeapDumpTool.OpenXmlWorkbookWriter').Type -ne $null) {
        $clean = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::NormalizeComMatrix($Matrix)
    }
    else {
        $clean = New-Object 'object[,]' $rows, $cols
        for ($r = 0; $r -lt $rows; $r++) {
            for ($c = 0; $c -lt $cols; $c++) {
                $v = $Matrix[$r, $c]
                if ($null -ne $v -and $v -is [psobject]) {
                    $v = $v.PSObject.BaseObject
                }
                if ($v -is [long] -or $v -is [uint64] -or $v -is [float] -or $v -is [decimal] -or $v -is [uint32]) {
                    $v = [double]$v
                }
                elseif ($v -is [int16] -or $v -is [uint16] -or $v -is [byte] -or $v -is [sbyte]) {
                    $v = [int]$v
                }
                $clean[$r, $c] = $v
            }
        }
    }

    if ($rows -eq 1 -and $cols -eq 1) {
        Set-ExcelCellValueSafe -TargetRange $Range -Value $clean[0, 0]
        return
    }

    # PowerShell 5.1 の COM プロパティバインダが object[,] を string に誤キャストする不具合を回避するため、
    # BaseObject をアンラップした上で Reflection.InvokeMember (IDispatch SetProperty) で直接 Value2 を設定する
    $target = $Range.PSObject.BaseObject
    try {
        $invokeArgs = New-Object 'object[]' 1
        $invokeArgs[0] = $clean
        [void]$target.GetType().InvokeMember(
            'Value2',
            $script:BF_SET_PROP,
            $null,
            $target,
            $invokeArgs
        )
        return
    }
    catch {
        # 第2手段: object[,] 専用 CallSite で一括代入 (文字列代入と CallSite を分離しているため誤キャストしない)
        try {
            $Range.Value2 = [object[,]]$clean
            return
        }
        catch {
            # 環境依存で配列一括設定がいずれも失敗した場合のみセル単位書き込みへフォールバック
        }
    }

    $cells = $null
    try {
        $cells = $Sheet.Cells
        for ($r = 0; $r -lt $rows; $r++) {
            for ($c = 0; $c -lt $cols; $c++) {
                $cell = $null
                try {
                    $cell = $cells.Item($StartRow + $r, $StartCol + $c)
                    Set-ExcelCellValueSafe -TargetRange $cell -Value $clean[$r, $c]
                }
                finally {
                    Release-ComObjectSafe $cell
                }
            }
        }
    }
    finally {
        Release-ComObjectSafe $cells
    }
}

function Set-ExcelTableHeader {
    param(
        [object]$Sheet,
        [int]$Row,
        [string[]]$Headers,
        [string]$FontName,
        [double]$RowHeight = 26
    )
    $cols = Get-ComSafeCount $Headers
    if ($cols -le 0) { return }
    $matrix = New-Object 'object[,]' 1, $cols
    for ($c = 0; $c -lt $cols; $c++) {
        $matrix[0, $c] = $Headers[$c]
    }
    $cells = $null; $ca = $null; $cb = $null; $rng = $null
    $font = $null; $interior = $null; $borders = $null; $rows = $null; $rowObj = $null
    try {
        $cells = $Sheet.Cells
        $ca = $cells.Item($Row, 1); $cb = $cells.Item($Row, $cols)
        $rng = $Sheet.Range($ca, $cb)
        Set-ExcelRangeMatrixSafe -Sheet $Sheet -Range $rng -StartRow $Row -StartCol 1 -Matrix $matrix
        $interior = $rng.Interior; $interior.Color = ConvertTo-ExcelBgrColor '#1F1F1F'
        $font = $rng.Font; $font.Name = $FontName; $font.Size = 9.5; $font.Bold = $true; $font.Color = ConvertTo-ExcelBgrColor '#FFFFFF'
        $rng.HorizontalAlignment = $script:XL_HALIGN_CENTER
        $rng.VerticalAlignment = $script:XL_VALIGN_CENTER
        $rng.WrapText = $true
        $borders = $rng.Borders; $borders.LineStyle = $script:XL_CONTINUOUS; $borders.Weight = $script:XL_THIN; $borders.Color = ConvertTo-ExcelBgrColor '#D4D4D4'
        $rows = $Sheet.Rows; $rowObj = $rows.Item($Row); $rowObj.RowHeight = $RowHeight
    }
    finally {
        Release-ComObjectSafe $rowObj; Release-ComObjectSafe $rows; Release-ComObjectSafe $borders
        Release-ComObjectSafe $font; Release-ComObjectSafe $interior; Release-ComObjectSafe $rng
        Release-ComObjectSafe $cb; Release-ComObjectSafe $ca; Release-ComObjectSafe $cells
    }
}

function Write-ExcelBulkMatrix {
    param(
        [object]$Sheet,
        [int]$StartRow,
        [int]$StartCol,
        [object[,]]$Matrix,
        [string]$FontName
    )
    $rows = $Matrix.GetLength(0)
    $cols = $Matrix.GetLength(1)
    if ($rows -le 0 -or $cols -le 0) { return $null }

    $cells = $null; $ca = $null; $cb = $null; $rng = $null; $font = $null; $borders = $null
    $succeeded = $false
    try {
        $cells = $Sheet.Cells
        $ca = $cells.Item($StartRow, $StartCol)
        $cb = $cells.Item($StartRow + $rows - 1, $StartCol + $cols - 1)
        $rng = $Sheet.Range($ca, $cb)
        Set-ExcelRangeMatrixSafe -Sheet $Sheet -Range $rng -StartRow $StartRow -StartCol $StartCol -Matrix $Matrix
        $font = $rng.Font
        $font.Name = $FontName
        $font.Size = 9.5
        $font.Color = ConvertTo-ExcelBgrColor '#1F1F1F'
        $rng.VerticalAlignment = $script:XL_VALIGN_CENTER
        $borders = $rng.Borders
        $borders.LineStyle = $script:XL_CONTINUOUS
        $borders.Weight = $script:XL_THIN
        $borders.Color = ConvertTo-ExcelBgrColor '#D4D4D4'
        $succeeded = $true
        # A Range is enumerable: a plain "return $rng" makes PowerShell unroll it into one COM
        # object per cell (slow for large tables, and the caller gets an array instead of the
        # Range, so setting a property such as WrapText on the result fails).
        return ,$rng
    }
    finally {
        Release-ComObjectSafe $borders
        Release-ComObjectSafe $font
        Release-ComObjectSafe $cb
        Release-ComObjectSafe $ca
        Release-ComObjectSafe $cells
        if (-not $succeeded) { Release-ComObjectSafe $rng }
    }
}

function Add-ExcelRiskConditionalFormatting {
    param(
        [object]$Sheet,
        [int]$Col,
        [int]$StartRow,
        [int]$EndRow
    )
    if ($EndRow -lt $StartRow) { return }
    $cells = $null; $ca = $null; $cb = $null; $rng = $null; $fcs = $null
    try {
        $cells = $Sheet.Cells
        $ca = $cells.Item($StartRow, $Col)
        $cb = $cells.Item($EndRow, $Col)
        $rng = $Sheet.Range($ca, $cb)
        $rng.HorizontalAlignment = $script:XL_HALIGN_CENTER
        $fcs = $rng.FormatConditions

        $rules = @(
            @{ Text = '="CRITICAL"'; Bg = '#262626'; Fg = '#FFFFFF' },
            @{ Text = '="HIGH"';     Bg = '#595959'; Fg = '#FFFFFF' },
            @{ Text = '="MEDIUM"';   Bg = '#D4D4D4'; Fg = '#1F1F1F' },
            @{ Text = '="LOW"';      Bg = '#EDEDED'; Fg = '#404040' }
        )
        foreach ($rule in $rules) {
            $fc = $null; $fcInterior = $null; $fcFont = $null
            try {
                $fc = $fcs.Add($script:XL_CELL_VALUE, $script:XL_EQUAL, $rule.Text)
                $fcInterior = $fc.Interior
                $fcInterior.Color = ConvertTo-ExcelBgrColor $rule.Bg
                $fcFont = $fc.Font
                $fcFont.Color = ConvertTo-ExcelBgrColor $rule.Fg
                $fcFont.Bold = $true
            }
            finally {
                Release-ComObjectSafe $fcFont
                Release-ComObjectSafe $fcInterior
                Release-ComObjectSafe $fc
            }
        }
    }
    finally {
        Release-ComObjectSafe $fcs
        Release-ComObjectSafe $rng
        Release-ComObjectSafe $cb
        Release-ComObjectSafe $ca
        Release-ComObjectSafe $cells
    }
}

function Add-ExcelDataBarSafe {
    param(
        [object]$Sheet,
        [int]$Col,
        [int]$StartRow,
        [int]$EndRow,
        [string]$BarHexColor
    )
    if ($EndRow -le $StartRow) { return }
    $rng = $null
    $db = $null
    $fcs = $null
    try {
        $cells = $Sheet.Cells
        $ca = $cells.Item($StartRow, $Col)
        $cb = $cells.Item($EndRow, $Col)
        $rng = $Sheet.Range($ca, $cb)
        Release-ComObjectSafe $cb
        Release-ComObjectSafe $ca
        Release-ComObjectSafe $cells
        $fcs = $rng.FormatConditions
        $db = $fcs.AddDatabar()
        $dbc = $db.BarColor
        $dbc.Color = ConvertTo-ExcelBgrColor $BarHexColor
        Release-ComObjectSafe $dbc
    }
    catch {
        # Some older Office configurations restrict AddDatabar; ignore gracefully
    }
    finally {
        Release-ComObjectSafe $db
        Release-ComObjectSafe $fcs
        Release-ComObjectSafe $rng
    }
}

function Set-ExcelColumnWidths {
    param([object]$Sheet, [double[]]$Widths)
    $colsObj = $Sheet.Columns
    try {
        $wCount = Get-ComSafeCount $Widths
        for ($c = 0; $c -lt $wCount; $c++) {
            $colObj = $colsObj.Item($c + 1)
            $colObj.ColumnWidth = $Widths[$c]
            Release-ComObjectSafe $colObj
        }
    }
    finally {
        Release-ComObjectSafe $colsObj
    }
}

function Set-ExcelZebraShading {
    param([object]$Sheet, [int]$StartRow, [int]$EndRow, [int]$LastCol)
    if ($EndRow -lt $StartRow) { return }
    $zebraColor = ConvertTo-ExcelBgrColor '#F7F7F7'
    # 行数が多い場合は条件付き書式 (=MOD(ROW(),2)=0) で一括ストライプ適用 (高速!)
    $cells = $Sheet.Cells
    $ca = $cells.Item($StartRow, 1)
    $cb = $cells.Item($EndRow, $LastCol)
    $rng = $Sheet.Range($ca, $cb)
    Release-ComObjectSafe $cb
    Release-ComObjectSafe $ca
    Release-ComObjectSafe $cells
    $fcs = $rng.FormatConditions
    $fc = $null
    try {
        $fc = $fcs.Add(2, [System.Reflection.Missing]::Value, '=MOD(ROW(),2)=0') # xlExpression = 2
        $fcInterior = $fc.Interior
        $fcInterior.Color = $zebraColor
        Release-ComObjectSafe $fcInterior
    }
    catch {
        # Fallback: direct row fill for small tables
        if (($EndRow - $StartRow) -le 200) {
            for ($r = $StartRow + 1; $r -le $EndRow; $r += 2) {
                $rcells = $Sheet.Cells
                $ra = $rcells.Item($r, 1)
                $rb = $rcells.Item($r, $LastCol)
                $rr = $Sheet.Range($ra, $rb)
                $rrInterior = $rr.Interior
                $rrInterior.Color = $zebraColor
                Release-ComObjectSafe $rrInterior
                Release-ComObjectSafe $rr
                Release-ComObjectSafe $rb
                Release-ComObjectSafe $ra
                Release-ComObjectSafe $rcells
            }
        }
    }
    finally {
        Release-ComObjectSafe $fc
        Release-ComObjectSafe $fcs
        Release-ComObjectSafe $rng
    }
}

function Set-ExcelSheetPrintAndView {
    param(
        [object]$Excel,
        [object]$Sheet,
        [string]$TabColorHex,
        [int]$FreezeRow = 0,
        [int]$FreezeCol = 0,
        [int]$FilterHeaderRow = 0,
        [int]$FilterLastCol = 0,
        [int]$FilterLastRow = 0
    )
    if (-not [string]::IsNullOrEmpty($TabColorHex)) {
        $tab = $null
        try { $tab = $Sheet.Tab; $tab.Color = ConvertTo-ExcelBgrColor $TabColorHex } catch {}
        finally { Release-ComObjectSafe $tab }
    }

    if ($FilterHeaderRow -gt 0 -and $FilterLastRow -ge $FilterHeaderRow -and $FilterLastCol -gt 0) {
        $fcells = $Sheet.Cells
        $fa = $fcells.Item($FilterHeaderRow, 1)
        $fb = $fcells.Item($FilterLastRow, $FilterLastCol)
        $fr = $Sheet.Range($fa, $fb)
        Release-ComObjectSafe $fb
        Release-ComObjectSafe $fa
        Release-ComObjectSafe $fcells
        try { [void]$fr.AutoFilter() } catch {}
        Release-ComObjectSafe $fr
    }

    if ($FreezeRow -gt 0 -or $FreezeCol -gt 0) {
        $win = $null
        try {
            $Sheet.Activate()
            $win = $Excel.ActiveWindow
            $win.SplitRow = $FreezeRow
            $win.SplitColumn = $FreezeCol
            $win.FreezePanes = $true
        }
        catch {}
        finally { Release-ComObjectSafe $win }
    }

    $ps = $null
    try {
        $ps = $Sheet.PageSetup
        $ps.Orientation = $script:XL_LANDSCAPE
        $ps.Zoom = $false
        $ps.FitToPagesWide = 1
        $ps.FitToPagesTall = $false
    }
    catch {}
    finally { Release-ComObjectSafe $ps }
}

# ---------------------------------------------------------------------------
# 値行列の組み立て (Excel COM に依存しない部分。Excel なしでテストできるよう関数化)
#  During (試験中) がない場合は During Peak / 残存率 / Before→During / During→After を 'N/A'、
#  トレンド指標がない場合 (HasTrendMetrics=false) は単調増加率を 'N/A' にする
# ---------------------------------------------------------------------------
function New-ComTopSuspectMatrix {
    param([Parameter(Mandatory = $true)]$Report)
    $topN = [Math]::Min(10, (Get-ComSafeCount $Report.LeakSuspects))
    if ($topN -le 0) { return $null }
    $mat2 = New-Object 'object[,]' $topN, 10
    for ($i = 0; $i -lt $topN; $i++) {
        $x = $Report.LeakSuspects[$i]
        $clsName = if ($null -ne $x.ClassName) { [string]$x.ClassName } else { '' }; $sn = if ($clsName.Length -gt 42) { '...' + $clsName.Substring($clsName.Length - 39) } else { $clsName }
        $mat2[$i, 0] = Protect-ExcelCellText $sn
        $mat2[$i, 1] = $x.Layer
        $mat2[$i, 2] = $x.LeakScore
        $mat2[$i, 3] = $x.RiskLevel
        $mat2[$i, 4] = if ($Report.HasComparableShallow) { ConvertTo-MbValue $x.NetGrowthBytes } else { 'N/A' }
        $mat2[$i, 5] = if ($x.HasLatestRetained) { ConvertTo-MbValue $x.LatestRetainedBytes } else { 'N/A' }
        $mat2[$i, 6] = ConvertTo-MbValue $x.BeforeBytes
        $mat2[$i, 7] = if ($Report.HasDuringPhase) { ConvertTo-MbValue $x.PeakDuringBytes } else { 'N/A' }
        $mat2[$i, 8] = ConvertTo-MbValue $x.AfterBytes
        $mat2[$i, 9] = if ($Report.HasDuringPhase -and $x.HasUnreclaimedRatio) { $x.UnreclaimedRatio } else { 'N/A' }
    }
    return ,$mat2
}

function New-ComSuspectRankingMatrix {
    param([Parameter(Mandatory = $true)]$Report)
    $susCnt = Get-ComSafeCount $Report.LeakSuspects
    if ($susCnt -le 0) { return $null }
    $mat = New-Object 'object[,]' $susCnt, 18
    for ($i = 0; $i -lt $susCnt; $i++) {
        $s = $Report.LeakSuspects[$i]
        $mat[$i, 0]  = $s.Rank
        $mat[$i, 1]  = $s.RiskLevel
        $mat[$i, 2]  = $s.LeakScore
        $mat[$i, 3]  = Protect-ExcelCellText $s.Layer
        $mat[$i, 4]  = Protect-ExcelCellText $s.ClassName
        $mat[$i, 5]  = Protect-ExcelCellText $s.ClassLoaderName
        $mat[$i, 6]  = ConvertTo-MbValue $s.BeforeBytes
        $mat[$i, 7]  = if ($Report.HasDuringPhase) { ConvertTo-MbValue $s.PeakDuringBytes } else { 'N/A' }
        $mat[$i, 8]  = ConvertTo-MbValue $s.AfterBytes
        $mat[$i, 9]  = if ($Report.HasComparableShallow) { ConvertTo-MbValue $s.NetGrowthBytes } else { 'N/A' }
        $mat[$i, 10] = if ($Report.HasComparableShallow) { [double]$s.NetGrowthInstances } else { 'N/A' }
        $mat[$i, 11] = if (-not $Report.HasComparableShallow) { 'N/A' } elseif ($s.IsNewClass) { 'NEW' } else { $s.GrowthPercent / 100.0 }
        $mat[$i, 12] = if ($Report.HasDuringPhase -and $s.HasUnreclaimedRatio) { $s.UnreclaimedRatio } else { 'N/A' }
        $mat[$i, 13] = if ($Report.HasTrendMetrics) { $s.MonotonicityRatio } else { 'N/A' }
        $mat[$i, 14] = if ($s.HasLatestRetained) { ConvertTo-MbValue $s.LatestRetainedBytes } else { 'N/A' }
        $mat[$i, 15] = if ($s.HasLatestRetained) { $s.LatestRetainedPercent / 100.0 } else { 'N/A' }
        $mat[$i, 16] = Protect-ExcelCellText $(if ([string]::IsNullOrEmpty($s.SuspectedHolder)) { '-' } else { $s.SuspectedHolder })
        $detail = if ([string]::IsNullOrEmpty($s.ShortestPathToGcRoot)) { $s.Diagnosis } else { $s.Diagnosis + "`n[GC Root] " + $s.ShortestPathToGcRoot }
        $mat[$i, 17] = Protect-ExcelCellText $detail
    }
    return ,$mat
}

function New-ComTimeSeriesMatrix {
    param([Parameter(Mandatory = $true)]$Report)
    $sCount = Get-ComSafeCount $Report.Snapshots
    $tsCnt = Get-ComSafeCount $Report.TimeSeriesRows
    if ($tsCnt -le 0) { return $null }
    $tsTotalCols = 6 + ($sCount * 2) + 5
    $mat3 = New-Object 'object[,]' $tsCnt, $tsTotalCols
    for ($i = 0; $i -lt $tsCnt; $i++) {
        $t = $Report.TimeSeriesRows[$i]
        $mat3[$i, 0] = $t.RiskLevel
        $mat3[$i, 1] = if ($Report.IsIndependentComparison) { "N/A" } else { $t.LeakScore }
        $mat3[$i, 2] = Protect-ExcelCellText $t.Layer
        $mat3[$i, 3] = Protect-ExcelCellText $t.ClassName
        $mat3[$i, 4] = Protect-ExcelCellText $t.PackagePrefix
        $mat3[$i, 5] = Protect-ExcelCellText $t.ClassLoaderName
        $colIdx = 6
        for ($s = 0; $s -lt $sCount; $s++) {
            $mat3[$i, $colIdx++] = ConvertTo-MbValue $t.SnapshotBytes[$s]
            $mat3[$i, $colIdx++] = [double]$t.SnapshotInstances[$s]
        }
        $mat3[$i, $colIdx++] = if ($Report.HasDuringPhase) { ConvertTo-MbValue $t.DeltaBeforeToDuringBytes } else { 'N/A' }
        $mat3[$i, $colIdx++] = if ($Report.HasDuringPhase) { ConvertTo-MbValue $t.DeltaDuringToAfterBytes } else { 'N/A' }
        $mat3[$i, $colIdx++] = if ($Report.HasComparableShallow) { ConvertTo-MbValue $t.NetGrowthBytes } else { 'N/A' }
        $mat3[$i, $colIdx++] = if ($Report.HasDuringPhase -and $t.HasUnreclaimedRatio) { $t.UnreclaimedRatio } else { 'N/A' }
        $mat3[$i, $colIdx++] = if ($Report.HasTrendMetrics) { $t.MonotonicityRatio } else { 'N/A' }
    }
    return ,$mat3
}

# The figures are drawn once, by the OpenXML engine, and copied into the workbook here, so that
# both engines show the same ones.
function Add-ExcelFigureSheets {
    param(
        [Parameter(Mandatory = $true)][object]$Excel,
        [Parameter(Mandatory = $true)][object]$Workbook,
        [Parameter(Mandatory = $true)]$Report,
        [string]$FontName = 'Meiryo UI'
    )
    $path = Join-Path ([IO.Path]::GetTempPath()) ('JavaHeapDumpTool_Figures_' + [Guid]::NewGuid().ToString('N') + '.xlsx')
    $books = $null; $source = $null; $figures = $null; $sheets = $null; $last = $null; $first = $null
    try {
        [JavaHeapDumpTool.FigureReportBuilder]::Save($Report, $path, $FontName)
        $books = $Excel.Workbooks
        $source = $books.Open($path, 0, $true)
        $figures = $source.Worksheets
        $sheets = $Workbook.Worksheets
        $last = $sheets.Item((Get-ComSafeCount $sheets))
        # In one step: a link from one figure sheet to another then leads to the copy.
        [void]$figures.Copy([System.Reflection.Missing]::Value, $last)
        # The copies are selected as a group. Left like that, an edit would change all of them.
        $first = $sheets.Item(1)
        [void]$first.Select()
    }
    finally {
        if ($null -ne $source) { try { [void]$source.Close($false) } catch {} }
        foreach ($item in $first, $last, $sheets, $figures, $source, $books) { Release-ComObjectSafe $item }
        try { [IO.File]::Delete($path) } catch { Write-Warning "一時ファイルを削除できません: $path" }
    }
}

function Export-HeapAnalysisExcelCom {
    <#
    .SYNOPSIS
        CombinedAnalysisReport オブジェクトから Excel COM 経由で 9シート .xlsx レポートを出力する。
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
    $outDir = [System.IO.Path]::GetDirectoryName($fullOutPath)
    if (-not [string]::IsNullOrEmpty($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }
    $stagedPath = Join-Path $outDir ('.heap-report-' + [Guid]::NewGuid().ToString('N') + '.xlsx')
    $excel = $null
    $wb = $null
    $sheetsToRelease = New-Object System.Collections.ArrayList
    $prevCulture = [System.Threading.Thread]::CurrentThread.CurrentCulture

    try {
        try {
            $excel = New-Object -ComObject Excel.Application
        }
        catch {
            throw "Microsoft Excel COM (Excel.Application) の起動に失敗しました。Excelがインストールされているか確認するか、-ExcelEngine OpenXml を使用してください。詳細: $($_.Exception.Message)"
        }

        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $excel.ScreenUpdating = $false
        $excel.EnableEvents = $false
        try { $excel.PrintCommunication = $false } catch {}

        # ロケール不一致 (0x80028018) 対策
        try {
            $wb = $excel.Workbooks.Add()
        }
        catch {
            [System.Threading.Thread]::CurrentThread.CurrentCulture = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
            $wb = $excel.Workbooks.Add()
        }

        try { $excel.Calculation = $script:XL_CALC_MANUAL } catch {}

        # 初期シート1枚目を再利用し、残り8シートを追加
        $ws01 = $wb.Worksheets.Item(1)
        $ws01.Name = '01_エグゼクティブサマリー'
        [void]$sheetsToRelease.Add($ws01)

        # デフォルトの余分なシートがあれば削除
        while ((Get-ComSafeCount $wb.Worksheets) -gt 1) {
            $extra = $wb.Worksheets.Item((Get-ComSafeCount $wb.Worksheets))
            $extra.Delete()
            Release-ComObjectSafe $extra
        }

        $addSheet = {
            param([string]$Name, [object]$AfterSheet)
            $s = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $AfterSheet)
            $s.Name = $Name
            [void]$sheetsToRelease.Add($s)
            return $s
        }

        $ws02 = & $addSheet '02_リーク容疑ランキング' $ws01
        $ws03 = & $addSheet '03_ヒストグラム時系列推移' $ws02
        $ws04 = & $addSheet '04_HPROF_Dominator分析' $ws03
        $ws05 = & $addSheet '05_WAR_ClassLoader分析' $ws04
        $ws06 = & $addSheet '06_Static保持_コレクション分析' $ws05
        $ws07 = & $addSheet '07_JBoss_WAR特化診断' $ws06
        $ws08 = & $addSheet '08_スナップショット比較一覧' $ws07
        $ws09 = & $addSheet '09_分析ガイド・凡例' $ws08
        $hasMatSheet = ($null -ne $Report.EclipseMatResult -and $Report.EclipseMatResult.HasData)
        $ws10 = $null
        if ($hasMatSheet) {
            $ws10 = & $addSheet '10_Eclipse_MAT分析結果' $ws09
        }

        # Before sheet 01 is written: its notes say whether the figures are there.
        if ($IncludeCharts -and [JavaHeapDumpTool.FigureReportBuilder]::HasFigures($Report)) {
            Write-Host '  -> 図解シート 作成中...' -ForegroundColor Gray
            try {
                Add-ExcelFigureSheets -Excel $excel -Workbook $wb -Report $Report -FontName $FontName
            }
            catch {
                $figureError = "図解シートを追加できませんでした。-ExcelEngine OpenXml で出力すると追加できます。詳細: $($_.Exception.Message)"
                Write-Warning $figureError
                [void]$Report.AnalysisNotes.Remove([JavaHeapDumpTool.FigureReportBuilder]::Note($Report))
                $Report.AnalysisNotes.Add($figureError)
            }
        }

        # =====================================================================
        # Sheet 01: エグゼクティブサマリー
        # =====================================================================
        Write-Host '  -> [Excel 1/9] 01_エグゼクティブサマリー 作成中...' -ForegroundColor Gray
        $warListStr = if ((Get-ComSafeCount $Report.DetectedWars) -gt 0) { [string]::Join(', ', @($Report.DetectedWars)) } else { '(自動検出なし / パッケージ指定判定)' }
        Set-ExcelBanner -Sheet $ws01 `
            -Title 'Java ヒープダンプ / メモリリーク分析レポート (エグゼクティブサマリー)' `
            -Subtitle ("対象環境: {0} | 出力日時: {1} | 検出WAR: {2}" -f $Report.EnvironmentName, $Report.GeneratedAtLocal.ToString('yyyy-MM-dd HH:mm:ss'), $warListStr) `
            -SpanCols 11 -FontName $FontName

        # KPI カード (Rows 4-5)
        $kpiDefs = @(
            @{ C1 = 1; C2 = 2; Label = '総合判定'; Value = $Report.OverallVerdictJa; Verdict = $Report.OverallVerdict },
            @{ C1 = 3; C2 = 4; Label = '総ヒープ純増 (Before→After)'; Value = [JavaHeapDumpTool.ReportText]::HeapGrowthKpi($Report); Verdict = '' },
            @{ C1 = 5; C2 = 6; Label = '試験後 残存率 (Unreclaimed)'; Value = [JavaHeapDumpTool.ReportText]::UnreclaimedKpi($Report); Verdict = $(if ($Report.IsTotalUnreclaimedHigh) { 'CRITICAL' } else { '' }) },
            @{ C1 = 7; C2 = 8; Label = 'WAR/APP領域 純増'; Value = [JavaHeapDumpTool.ReportText]::WarGrowthKpi($Report); Verdict = '' },
            @{ C1 = 9; C2 = 10; Label = '検出された主要リスク件数'; Value = ("{0} 件 (分析対象: {1} 件)" -f (Get-ComSafeCount $Report.Findings), (Get-ComSafeCount $Report.Snapshots)); Verdict = '' }
        )
        $ws01.Rows.Item(4).RowHeight = 20
        $ws01.Rows.Item(5).RowHeight = 36

        foreach ($kpi in $kpiDefs) {
            $c4a = $ws01.Cells.Item(4, $kpi.C1); $c4b = $ws01.Cells.Item(4, $kpi.C2)
            $lbl = $ws01.Range($c4a, $c4b)
            $lbl.Merge()
            Set-ExcelCellValueSafe -TargetRange $lbl -Value $kpi.Label
            $lblInt = $lbl.Interior; $lblInt.Color = ConvertTo-ExcelBgrColor '#E5E5E5'
            $lblFnt = $lbl.Font; $lblFnt.Name = $FontName; $lblFnt.Size = 9.5; $lblFnt.Bold = $true; $lblFnt.Color = ConvertTo-ExcelBgrColor '#1F1F1F'
            $lbl.HorizontalAlignment = $script:XL_HALIGN_CENTER
            $lbl.VerticalAlignment = $script:XL_VALIGN_CENTER
            $lblBdr = $lbl.Borders; $lblBdr.LineStyle = $script:XL_CONTINUOUS; $lblBdr.Color = ConvertTo-ExcelBgrColor '#404040'

            $c5a = $ws01.Cells.Item(5, $kpi.C1); $c5b = $ws01.Cells.Item(5, $kpi.C2)
            $val = $ws01.Range($c5a, $c5b)
            $val.Merge()
            # KPI values are display text; without the text format Excel turns "64.3%" into a number
            # shown as "64.30%" (the OpenXML report keeps the text as written).
            $val.NumberFormat = '@'
            Set-ExcelCellValueSafe -TargetRange $val -Value $kpi.Value
            $valFnt = $val.Font; $valFnt.Name = $FontName; $valFnt.Size = 11.5; $valFnt.Bold = $true
            $val.WrapText = $true
            $val.HorizontalAlignment = $script:XL_HALIGN_CENTER
            $val.VerticalAlignment = $script:XL_VALIGN_CENTER
            $valBdr = $val.Borders; $valBdr.LineStyle = $script:XL_CONTINUOUS; $valBdr.Color = ConvertTo-ExcelBgrColor '#404040'
            $valInt = $val.Interior

            if ($kpi.Verdict -eq 'CRITICAL') {
                $valInt.Color = ConvertTo-ExcelBgrColor '#262626'
                $valFnt.Color = ConvertTo-ExcelBgrColor '#FFFFFF'
            }
            elseif ($kpi.Verdict -eq 'HIGH') {
                $valInt.Color = ConvertTo-ExcelBgrColor '#595959'
                $valFnt.Color = ConvertTo-ExcelBgrColor '#FFFFFF'
            }
            elseif ($kpi.Verdict -eq 'LOW') {
                $valInt.Color = ConvertTo-ExcelBgrColor '#EDEDED'
                $valFnt.Color = ConvertTo-ExcelBgrColor '#404040'
            }
            else {
                $valInt.Color = ConvertTo-ExcelBgrColor '#F5F5F5'
                $valFnt.Color = ConvertTo-ExcelBgrColor '#171717'
            }
            Release-ComObjectSafe $lblBdr; Release-ComObjectSafe $lblFnt; Release-ComObjectSafe $lblInt
            Release-ComObjectSafe $valBdr; Release-ComObjectSafe $valFnt; Release-ComObjectSafe $valInt
            Release-ComObjectSafe $lbl; Release-ComObjectSafe $val
            Release-ComObjectSafe $c4a; Release-ComObjectSafe $c4b; Release-ComObjectSafe $c5a; Release-ComObjectSafe $c5b
        }

        $notes = [JavaHeapDumpTool.ReportText]::SummaryNotes($Report)
        if ($notes.Length -gt 0) {
            $noteRng = $ws01.Range('A6:K6')
            $noteRng.Merge()
            Set-ExcelCellValueSafe -TargetRange $noteRng -Value (Protect-ExcelCellText $notes)
            $noteFnt = $noteRng.Font; $noteFnt.Name = $FontName; $noteFnt.Size = 9.5; $noteFnt.Color = ConvertTo-ExcelBgrColor '#1F1F1F'
            $noteRng.WrapText = $true
            $noteRng.VerticalAlignment = $script:XL_VALIGN_CENTER
            $noteInt = $noteRng.Interior; $noteInt.Color = ConvertTo-ExcelBgrColor '#EDEDED'
            $noteBdr = $noteRng.Borders; $noteBdr.LineStyle = $script:XL_CONTINUOUS; $noteBdr.Color = ConvertTo-ExcelBgrColor '#BDBDBD'
            $row6 = $ws01.Rows.Item(6); $row6.RowHeight = [JavaHeapDumpTool.ReportText]::SummaryNoteHeight($notes)
            Release-ComObjectSafe $row6; Release-ComObjectSafe $noteBdr; Release-ComObjectSafe $noteInt; Release-ComObjectSafe $noteFnt; Release-ComObjectSafe $noteRng
        }

        # Section 1: Priority Findings
        Set-ExcelSectionBar -Sheet $ws01 -Row 7 -Title '1. 優先して調べる項目と確認方法' -SpanCols 10 -FontName $FontName
        $fHeaders = @('優先度', '重要度', '分類', '調査対象（クラス・モジュール等）', '判定の根拠', '', '保持経路 / GC Root (抜粋)', '', '次に確認すること', '')
        Set-ExcelTableHeader -Sheet $ws01 -Row 8 -Headers $fHeaders -FontName $FontName -RowHeight 24
        $ws01.Range('E8:F8').Merge()
        $ws01.Range('G8:H8').Merge()
        $ws01.Range('I8:J8').Merge()

        $r01 = 9
        if ((Get-ComSafeCount $Report.Findings) -eq 0) {
            $m = $ws01.Range("A${r01}:J${r01}")
            $m.Merge()
            $emptyFindings = [JavaHeapDumpTool.ReportText]::EmptyFindings($Report)
            Set-ExcelCellValueSafe -TargetRange $m -Value $emptyFindings
            $m.Font.Name = $FontName
            $m.Font.Size = 9.5
            $m.Borders.LineStyle = $script:XL_CONTINUOUS
            Release-ComObjectSafe $m
            $r01++
        }
        else {
            $fStart = $r01
            foreach ($f in $Report.Findings) {
                Set-ExcelSheetCellValueSafe -Sheet $ws01 -Row $r01 -Col 1 -Value $f.Priority
                Set-ExcelSheetCellValueSafe -Sheet $ws01 -Row $r01 -Col 2 -Value $f.Severity
                Set-ExcelSheetCellValueSafe -Sheet $ws01 -Row $r01 -Col 3 -Value (Protect-ExcelCellText $f.Category)
                Set-ExcelSheetCellValueSafe -Sheet $ws01 -Row $r01 -Col 4 -Value (Protect-ExcelCellText $f.TargetProgram)
                Set-ExcelSheetCellValueSafe -Sheet $ws01 -Row $r01 -Col 5 -Value (Protect-ExcelCellText $f.EvidenceSummary)
                Set-ExcelSheetCellValueSafe -Sheet $ws01 -Row $r01 -Col 7 -Value (Protect-ExcelCellText $f.RootCausePath)
                Set-ExcelSheetCellValueSafe -Sheet $ws01 -Row $r01 -Col 9 -Value (Protect-ExcelCellText $f.RecommendedAction)
                $ws01.Range("E${r01}:F${r01}").Merge()
                $ws01.Range("G${r01}:H${r01}").Merge()
                $ws01.Range("I${r01}:J${r01}").Merge()
                $ws01.Rows.Item($r01).RowHeight = 40
                $r01++
            }
            $fRng = $ws01.Range("A${fStart}:J$($r01 - 1)")
            $fRng.Font.Name = $FontName
            $fRng.Font.Size = 9.5
            $fRng.WrapText = $true
            $fRng.VerticalAlignment = $script:XL_VALIGN_CENTER
            $fRng.Borders.LineStyle = $script:XL_CONTINUOUS
            $fRng.Borders.Weight = $script:XL_THIN
            $fRng.Borders.Color = ConvertTo-ExcelBgrColor '#D4D4D4'
            Release-ComObjectSafe $fRng
            Add-ExcelRiskConditionalFormatting -Sheet $ws01 -Col 2 -StartRow $fStart -EndRow ($r01 - 1)
        }

        # Section 2: Snapshot Heap Trend Table (Chart 1 source)
        $r01++
        Set-ExcelSectionBar -Sheet $ws01 -Row $r01 -Title ([JavaHeapDumpTool.ReportText]::SnapshotSectionTitle) -SpanCols 11 -FontName $FontName
        $r01++
        Set-ExcelTableHeader -Sheet $ws01 -Row $r01 -Headers @('スナップショット', 'フェーズ', '種別', '総ヒープ(MB)', 'WAR/APP(MB)', 'JBoss EAP(MB)', '3rdParty(MB)', 'JDK(MB)', 'インスタンス数', [JavaHeapDumpTool.ReportText]::TimestampHeader, [JavaHeapDumpTool.ReportText]::TimestampSourceHeader) -FontName $FontName -RowHeight 24
        $r01++
        $trendStart = $r01
        $sCount = Get-ComSafeCount $Report.Snapshots
        if ($sCount -gt 0) {
            $mat = New-Object 'object[,]' $sCount, 11
            for ($i = 0; $i -lt $sCount; $i++) {
                $s = $Report.Snapshots[$i]
                $mat[$i, 0] = Protect-ExcelCellText $s.SnapshotId
                $mat[$i, 1] = $s.Phase
                $mat[$i, 2] = $s.SourceType
                $mat[$i, 3] = ConvertTo-MbValue $s.TotalBytes
                $mat[$i, 4] = ConvertTo-MbValue $s.WarAppBytes
                $mat[$i, 5] = ConvertTo-MbValue $s.JBossBytes
                $mat[$i, 6] = ConvertTo-MbValue $s.ThirdPartyBytes
                $mat[$i, 7] = ConvertTo-MbValue $s.JdkBytes
                $mat[$i, 8] = [double]$s.TotalInstances
                $mat[$i, 9] = [JavaHeapDumpTool.ReportText]::SnapshotTimestamp($s)
                $mat[$i, 10] = [JavaHeapDumpTool.ReportText]::SnapshotTimestampSource($s)
            }
            $tr = Write-ExcelBulkMatrix -Sheet $ws01 -StartRow $trendStart -StartCol 1 -Matrix $mat -FontName $FontName
            Release-ComObjectSafe $tr
            $trendEnd = $trendStart + $sCount - 1
            $ws01.Range("D${trendStart}:H${trendEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws01.Range("I${trendStart}:I${trendEnd}").NumberFormat = '#,##0'
            Set-ExcelZebraShading -Sheet $ws01 -StartRow $trendStart -EndRow $trendEnd -LastCol 11
            $r01 = $trendEnd + 1
        }
        else { $trendEnd = $trendStart - 1 }

        # Section 3: Top 10 Suspects (Chart 2 source)
        $r01++
        Set-ExcelSectionBar -Sheet $ws01 -Row $r01 -Title ([JavaHeapDumpTool.ReportText]::TopSuspectSectionTitle) -SpanCols 10 -FontName $FontName
        $r01++
        Set-ExcelTableHeader -Sheet $ws01 -Row $r01 -Headers @('クラス名(短縮)', 'レイヤー', 'スコア', 'リスク', '純増(MB)', 'Retained(MB)', 'Before(MB)', [JavaHeapDumpTool.ReportText]::ClassDuringMaxHeader, 'After(MB)', '残存率') -FontName $FontName -RowHeight 24
        $r01++
        $topStart = $r01
        $topN = [Math]::Min(10, (Get-ComSafeCount $Report.LeakSuspects))
        if ($topN -gt 0) {
            $mat2 = New-ComTopSuspectMatrix -Report $Report
            $tr2 = Write-ExcelBulkMatrix -Sheet $ws01 -StartRow $topStart -StartCol 1 -Matrix $mat2 -FontName $FontName
            Release-ComObjectSafe $tr2
            $topEnd = $topStart + $topN - 1
            $ws01.Range("C${topStart}:C${topEnd}").NumberFormat = '#,##0'
            $ws01.Range("E${topStart}:E${topEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeDeltaFormat
            $ws01.Range("F${topStart}:I${topEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws01.Range("J${topStart}:J${topEnd}").NumberFormat = '0.0%'
            Add-ExcelRiskConditionalFormatting -Sheet $ws01 -Col 4 -StartRow $topStart -EndRow $topEnd
            Set-ExcelZebraShading -Sheet $ws01 -StartRow $topStart -EndRow $topEnd -LastCol 10
            $r01 = $topEnd + 1
        }
        else { $topEnd = $topStart - 1 }

        # Native Excel Charts on Summary Sheet
        if ($IncludeCharts) {
            $rowsObj = $ws01.Rows
            $rowObj = $rowsObj.Item($r01 + 1)
            $chartTopPt = $rowObj.Top
            Release-ComObjectSafe $rowObj
            Release-ComObjectSafe $rowsObj
            if ($Report.CanChartShallowTrend -and $trendEnd -ge $trendStart) {
                $chObj1 = $null; $chartObjs1 = $null; $ch1 = $null; $ct1 = $null; $lg1 = $null; $sc1 = $null
                $s1 = $null; $s2 = $null; $s3 = $null
                try {
                    $chartObjs1 = $ws01.ChartObjects()
                    $chObj1 = $chartObjs1.Add(10, $chartTopPt, 460, 270)
                    $ch1 = $chObj1.Chart
                    $ch1.ChartType = $script:XL_LINE_MARKERS
                    $ch1.HasTitle = $true
                    $ct1 = $ch1.ChartTitle
                    $ct1.Text = 'スナップショット別 ヒープ使用量推移 (MB)'
                    $ch1.HasLegend = $true
                    $lg1 = $ch1.Legend
                    $lg1.Position = $script:XL_LEGEND_BOTTOM
                    $sc1 = $ch1.SeriesCollection()

                    $s1 = $sc1.NewSeries()
                    $s1.Name = '総ヒープ(MB)'
                    $xr = $ws01.Range("A${trendStart}:A${trendEnd}"); $s1.XValues = $xr; Release-ComObjectSafe $xr
                    $vr = $ws01.Range("D${trendStart}:D${trendEnd}"); $s1.Values = $vr; Release-ComObjectSafe $vr
                    $fmt = $s1.Format; $ln = $fmt.Line; $fcObj = $ln.ForeColor
                    $fcObj.RGB = ConvertTo-ExcelBgrColor '#1F1F1F'
                    Release-ComObjectSafe $fcObj; Release-ComObjectSafe $ln; Release-ComObjectSafe $fmt

                    $s2 = $sc1.NewSeries()
                    $s2.Name = 'WAR/APP(MB)'
                    $xr = $ws01.Range("A${trendStart}:A${trendEnd}"); $s2.XValues = $xr; Release-ComObjectSafe $xr
                    $vr = $ws01.Range("E${trendStart}:E${trendEnd}"); $s2.Values = $vr; Release-ComObjectSafe $vr
                    $fmt = $s2.Format; $ln = $fmt.Line; $fcObj = $ln.ForeColor
                    $fcObj.RGB = ConvertTo-ExcelBgrColor '#666666'
                    Release-ComObjectSafe $fcObj; Release-ComObjectSafe $ln; Release-ComObjectSafe $fmt

                    $s3 = $sc1.NewSeries()
                    $s3.Name = 'JDK(MB)'
                    $xr = $ws01.Range("A${trendStart}:A${trendEnd}"); $s3.XValues = $xr; Release-ComObjectSafe $xr
                    $vr = $ws01.Range("H${trendStart}:H${trendEnd}"); $s3.Values = $vr; Release-ComObjectSafe $vr
                    $fmt = $s3.Format; $ln = $fmt.Line; $fcObj = $ln.ForeColor
                    $fcObj.RGB = ConvertTo-ExcelBgrColor '#A3A3A3'
                    Release-ComObjectSafe $fcObj; Release-ComObjectSafe $ln; Release-ComObjectSafe $fmt
                }
                catch {}
                finally {
                    Release-ComObjectSafe $s3; Release-ComObjectSafe $s2; Release-ComObjectSafe $s1
                    Release-ComObjectSafe $sc1; Release-ComObjectSafe $lg1; Release-ComObjectSafe $ct1
                    Release-ComObjectSafe $ch1; Release-ComObjectSafe $chObj1; Release-ComObjectSafe $chartObjs1
                }
            }

            $hasTrendChart = ($Report.CanChartShallowTrend -and $trendEnd -ge $trendStart)
            if ($topEnd -ge $topStart) {
                $chObj2 = $null; $chartObjs2 = $null; $ch2 = $null; $ct2 = $null; $lg2 = $null; $sc2 = $null
                $b1 = $null; $b2 = $null
                try {
                    $chartObjs2 = $ws01.ChartObjects()
                    $chart2Left = if ($hasTrendChart) { 485 } else { 10 }
                    $chObj2 = $chartObjs2.Add($chart2Left, $chartTopPt, 470, 270)
                    $ch2 = $chObj2.Chart
                    $ch2.ChartType = $script:XL_BAR_CLUSTERED
                    $ch2.HasTitle = $true
                    $ct2 = $ch2.ChartTitle
                    # Same condition as the OpenXML chart: every TOP10 row must have a Retained value.
                    $hasRetainedSeries = [JavaHeapDumpTool.ReportText]::TopSuspectChartHasRetained($Report)
                    if ($Report.HasComparableShallow) {
                        $ct2.Text = if ($hasRetainedSeries) { [JavaHeapDumpTool.ReportText]::TopSuspectChartComparableRetained } else { [JavaHeapDumpTool.ReportText]::TopSuspectChartComparable }
                    }
                    else {
                        $ct2.Text = if ($hasRetainedSeries) { [JavaHeapDumpTool.ReportText]::TopSuspectChartAfterRetained } else { [JavaHeapDumpTool.ReportText]::TopSuspectChartAfter }
                    }
                    $ch2.HasLegend = $true
                    $lg2 = $ch2.Legend
                    $lg2.Position = $script:XL_LEGEND_BOTTOM
                    $sc2 = $ch2.SeriesCollection()

                    $b1 = $sc2.NewSeries()
                    if ($Report.HasComparableShallow) {
                        $b1.Name = '純増(MB)'
                        $b1Col = 'E'
                    }
                    else {
                        $b1.Name = 'After(MB)'
                        $b1Col = 'I'
                    }
                    $xr = $ws01.Range("A${topStart}:A${topEnd}"); $b1.XValues = $xr; Release-ComObjectSafe $xr
                    $vr = $ws01.Range("${b1Col}${topStart}:${b1Col}${topEnd}"); $b1.Values = $vr; Release-ComObjectSafe $vr
                    $fmt = $b1.Format; $fl = $fmt.Fill; $fcObj = $fl.ForeColor
                    $fcObj.RGB = ConvertTo-ExcelBgrColor '#262626'
                    Release-ComObjectSafe $fcObj; Release-ComObjectSafe $fl; Release-ComObjectSafe $fmt

                    if ($hasRetainedSeries) {
                        $b2 = $sc2.NewSeries()
                        $b2.Name = 'Retained(MB)'
                        $xr = $ws01.Range("A${topStart}:A${topEnd}"); $b2.XValues = $xr; Release-ComObjectSafe $xr
                        $vr = $ws01.Range("F${topStart}:F${topEnd}"); $b2.Values = $vr; Release-ComObjectSafe $vr
                        $fmt = $b2.Format; $fl = $fmt.Fill; $fcObj = $fl.ForeColor
                        $fcObj.RGB = ConvertTo-ExcelBgrColor '#737373'
                        Release-ComObjectSafe $fcObj; Release-ComObjectSafe $fl; Release-ComObjectSafe $fmt
                    }
                }
                catch {}
                finally {
                    Release-ComObjectSafe $b2; Release-ComObjectSafe $b1
                    Release-ComObjectSafe $sc2; Release-ComObjectSafe $lg2; Release-ComObjectSafe $ct2
                    Release-ComObjectSafe $ch2; Release-ComObjectSafe $chObj2; Release-ComObjectSafe $chartObjs2
                }
            }
        }

        Set-ExcelColumnWidths -Sheet $ws01 -Widths @(22, 13, 18, 30, 16, 16, 18, 18, 18, 18, 34)
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws01 -TabColorHex '#1A1A1A'

        # =====================================================================
        # Sheet 02: リーク容疑ランキング
        # =====================================================================
        Write-Host '  -> [Excel 2/9] 02_リーク容疑ランキング 作成中...' -ForegroundColor Gray
        Set-ExcelBanner -Sheet $ws02 `
            -Title 'メモリリークの調査候補（スコア順）' `
            -Subtitle 'スコアは調査の優先度を示します。増減や保持量が大きいクラスから、右端の診断と GC Root 経路を確認してください。' `
            -SpanCols 18 -FontName $FontName

        Set-ExcelTableHeader -Sheet $ws02 -Row 4 -Headers @(
            '順位', 'リスク', 'スコア', 'レイヤー', 'クラス名', 'ClassLoader / Module',
            'Before (MB)', [JavaHeapDumpTool.ReportText]::ClassDuringMaxHeader, 'After (MB)', '純増 (MB)', '純増インスタンス',
            '増加率(%)', '試験後残存率', '単調増加率', 'Retained (MB)', 'Retained占有(%)',
            '推定保持元 (Holder)', [JavaHeapDumpTool.ReportText]::DiagnosisAndRootPathHeader
        ) -FontName $FontName -RowHeight 28

        $susCnt = Get-ComSafeCount $Report.LeakSuspects
        if ($susCnt -gt 0) {
            $mat = New-ComSuspectRankingMatrix -Report $Report
            $r02End = 4 + $susCnt
            $rng02 = Write-ExcelBulkMatrix -Sheet $ws02 -StartRow 5 -StartCol 1 -Matrix $mat -FontName $FontName
            Release-ComObjectSafe $rng02

            $ws02.Range("A5:A${r02End}").NumberFormat = '#,##0'
            $ws02.Range("C5:C${r02End}").NumberFormat = '#,##0'
            $ws02.Range("G5:I${r02End}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws02.Range("J5:J${r02End}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeDeltaFormat
            $ws02.Range("K5:K${r02End}").NumberFormat = '+#,##0;-#,##0;0'
            $ws02.Range("L5:N${r02End}").NumberFormat = '0.0%'
            $ws02.Range("O5:O${r02End}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws02.Range("P5:P${r02End}").NumberFormat = '0.0%'
            $ws02.Range("Q5:R${r02End}").WrapText = $true

            Add-ExcelRiskConditionalFormatting -Sheet $ws02 -Col 2 -StartRow 5 -EndRow $r02End
            Add-ExcelDataBarSafe -Sheet $ws02 -Col 10 -StartRow 5 -EndRow $r02End -BarHexColor '#525252'
            Add-ExcelDataBarSafe -Sheet $ws02 -Col 15 -StartRow 5 -EndRow $r02End -BarHexColor '#8C8C8C'
            Set-ExcelZebraShading -Sheet $ws02 -StartRow 5 -EndRow $r02End -LastCol 18
        }
        else { $r02End = 4 }

        Set-ExcelColumnWidths -Sheet $ws02 -Widths @(7, 11, 8, 18, 40, 24, 12, 14, 12, 13, 14, 11, 12, 11, 13, 13, 34, 58)
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws02 -TabColorHex '#2E2E2E' -FreezeRow 4 -FreezeCol 5 -FilterHeaderRow 4 -FilterLastCol 18 -FilterLastRow $r02End

        # =====================================================================
        # Sheet 03: ヒストグラム時系列推移
        # =====================================================================
        Write-Host '  -> [Excel 3/9] 03_ヒストグラム時系列推移 作成中...' -ForegroundColor Gray
        $tsTotalCols = 6 + ($sCount * 2) + 5
        $sub03 = [JavaHeapDumpTool.ReportText]::TimeSeriesSubtitle($Report)
        Set-ExcelBanner -Sheet $ws03 `
            -Title 'クラスごとの使用量とインスタンス数の推移' `
            -Subtitle $sub03 `
            -SpanCols $tsTotalCols -FontName $FontName

        $tsHeaders = New-Object System.Collections.Generic.List[string]
        foreach ($h in @('リスク', 'スコア', 'レイヤー', 'クラス名', 'パッケージ', 'ClassLoader')) { $tsHeaders.Add($h) }
        for ($s = 0; $s -lt $sCount; $s++) {
            $lbl = "[{0}] {1}" -f $Report.Snapshots[$s].Phase, $Report.Snapshots[$s].SnapshotId
            $tsHeaders.Add($lbl + "`n(MB)")
            $tsHeaders.Add($lbl + "`n(件数)")
        }
        foreach ($h in @("Before→During`n差分(MB)", "During→After`n差分(MB)", "Before→After`n純増(MB)", '試験後残存率', '単調増加率')) { $tsHeaders.Add($h) }
        Set-ExcelTableHeader -Sheet $ws03 -Row 4 -Headers $tsHeaders.ToArray() -FontName $FontName -RowHeight 30

        $tsCnt = Get-ComSafeCount $Report.TimeSeriesRows
        if ($tsCnt -gt 0) {
            $mat3 = New-ComTimeSeriesMatrix -Report $Report
            $r03End = 4 + $tsCnt
            $rng03 = Write-ExcelBulkMatrix -Sheet $ws03 -StartRow 5 -StartCol 1 -Matrix $mat3 -FontName $FontName
            Release-ComObjectSafe $rng03

            $ws03.Range("B5:B${r03End}").NumberFormat = '#,##0'
            for ($s = 0; $s -lt $sCount; $s++) {
                $mbCol = 7 + ($s * 2)
                $inCol = 8 + ($s * 2)
                $ws03.Range($ws03.Cells.Item(5, $mbCol), $ws03.Cells.Item($r03End, $mbCol)).NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
                $ws03.Range($ws03.Cells.Item(5, $inCol), $ws03.Cells.Item($r03End, $inCol)).NumberFormat = '#,##0'
            }
            $dBase = 7 + ($sCount * 2)
            $ws03.Range($ws03.Cells.Item(5, $dBase), $ws03.Cells.Item($r03End, $dBase + 2)).NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeDeltaFormat
            $ws03.Range($ws03.Cells.Item(5, $dBase + 3), $ws03.Cells.Item($r03End, $dBase + 4)).NumberFormat = '0.0%'
            Add-ExcelRiskConditionalFormatting -Sheet $ws03 -Col 1 -StartRow 5 -EndRow $r03End
            Add-ExcelDataBarSafe -Sheet $ws03 -Col ($dBase + 2) -StartRow 5 -EndRow $r03End -BarHexColor '#525252'
            Set-ExcelZebraShading -Sheet $ws03 -StartRow 5 -EndRow $r03End -LastCol $tsTotalCols
        }
        else { $r03End = 4 }

        $w03 = New-Object double[] $tsTotalCols
        $w03[0] = 10; $w03[1] = 8; $w03[2] = 18; $w03[3] = 44; $w03[4] = 24; $w03[5] = 22
        for ($c = 6; $c -lt $tsTotalCols; $c++) { $w03[$c] = 14 }
        Set-ExcelColumnWidths -Sheet $ws03 -Widths $w03
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws03 -TabColorHex '#424242' -FreezeRow 4 -FreezeCol 4 -FilterHeaderRow 4 -FilterLastCol $tsTotalCols -FilterLastRow $r03End

        # =====================================================================
        # Sheet 04: HPROF_Dominator分析
        # =====================================================================
        Write-Host '  -> [Excel 4/9] 04_HPROF_Dominator分析 作成中...' -ForegroundColor Gray
        $hp = $Report.PrimaryHprof
        $sub04 = [JavaHeapDumpTool.ReportText]::DominatorSubtitle($Report)
        Set-ExcelBanner -Sheet $ws04 -Title 'HPROF Dominator Tree 分析 (Retained Size 上位オブジェクト / 蓄積点 / GC Root 経路)' -Subtitle $sub04 -SpanCols 13 -FontName $FontName
        Set-ExcelTableHeader -Sheet $ws04 -Row 4 -Headers @(
            '順位', 'Object ID', 'レイヤー', 'Dominator クラス名', 'ClassLoader',
            'Shallow (MB)', 'Retained (MB)', 'ヒープ占有(%)', '蓄積点 (Accumulation Point)',
            '支配子オブジェクト数', '主な保持子クラス', 'GC Root種別', 'GC Root 最短経路 & 診断'
        ) -FontName $FontName -RowHeight 26

        $r04End = 4
        $n04 = if ($null -ne $hp) { Get-ComSafeCount $hp.TopDominators } else { 0 }
        if ($n04 -gt 0) {
            $mat4 = New-Object 'object[,]' $n04, 13
            for ($i = 0; $i -lt $n04; $i++) {
                $d = $hp.TopDominators[$i]
                $mat4[$i, 0]  = $d.Rank
                $mat4[$i, 1]  = $d.ObjectIdHex
                $mat4[$i, 2]  = Protect-ExcelCellText $d.Layer
                $mat4[$i, 3]  = Protect-ExcelCellText $d.ClassName
                $mat4[$i, 4]  = Protect-ExcelCellText $d.ClassLoaderName
                $mat4[$i, 5]  = ConvertTo-MbValue $d.ShallowBytes
                $mat4[$i, 6]  = ConvertTo-MbValue $d.RetainedBytes
                $mat4[$i, 7]  = $d.RetainedPercent / 100.0
                $mat4[$i, 8]  = Protect-ExcelCellText $d.AccumulationPointClass
                $mat4[$i, 9]  = $d.DominatedChildCount
                $mat4[$i, 10] = Protect-ExcelCellText $d.TopDominatedSummary
                $mat4[$i, 11] = $d.GcRootType
                $pathWithHint = if ([string]::IsNullOrEmpty($d.DiagnosisHint)) { $d.ShortestPathToGcRoot } else { $d.ShortestPathToGcRoot + "`n[" + $d.DiagnosisHint + "]" }
                $mat4[$i, 12] = Protect-ExcelCellText $pathWithHint
            }
            $r04End = 4 + $n04
            $rng04 = Write-ExcelBulkMatrix -Sheet $ws04 -StartRow 5 -StartCol 1 -Matrix $mat4 -FontName $FontName
            Release-ComObjectSafe $rng04
            $ws04.Range("F5:G${r04End}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws04.Range("H5:H${r04End}").NumberFormat = '0.0%'
            $ws04.Range("J5:J${r04End}").NumberFormat = '#,##0'
            $ws04.Range("K5:M${r04End}").WrapText = $true
            Add-ExcelDataBarSafe -Sheet $ws04 -Col 7 -StartRow 5 -EndRow $r04End -BarHexColor '#525252'
            Set-ExcelZebraShading -Sheet $ws04 -StartRow 5 -EndRow $r04End -LastCol 13
        }
        else {
            $ws04.Range('A5:M5').Merge()
            Set-ExcelSheetCellValueSafe -Sheet $ws04 -Row 5 -Col 1 -Value ([JavaHeapDumpTool.ReportText]::DominatorEmpty($Report))
        }
        Set-ExcelColumnWidths -Sheet $ws04 -Widths @(7, 16, 18, 38, 22, 12, 13, 12, 34, 14, 30, 18, 60)
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws04 -TabColorHex '#575757' -FreezeRow 4 -FilterHeaderRow 4 -FilterLastCol 13 -FilterLastRow $r04End

        # =====================================================================
        # Sheet 05: WAR_ClassLoader分析
        # =====================================================================
        Write-Host '  -> [Excel 5/9] 05_WAR_ClassLoader分析 作成中...' -ForegroundColor Gray
        Set-ExcelBanner -Sheet $ws05 `
            -Title 'JBoss EAP 8.1.9 WAR / ModuleClassLoader・レイヤー・パッケージ別 ヒープ内訳' `
            -Subtitle 'org.jboss.modules.ModuleClassLoader (deployment.<app>.war) を自動検出し、WAR 別のメモリ占有と ClassLoader リークを診断します。' `
            -SpanCols 11 -FontName $FontName

        $r05 = 4
        Set-ExcelSectionBar -Sheet $ws05 -Row $r05 -Title 'A. ClassLoader / JBoss ModuleClassLoader 一覧 (同一WARの重複検出)' -SpanCols 11 -FontName $FontName
        $r05++
        Set-ExcelTableHeader -Sheet $ws05 -Row $r05 -Headers @('Module / WAR名', 'WAR判定', '重複インスタンス数', 'ClassLoaderクラス', 'Object ID', 'ロード済クラス数', 'インスタンス数', 'Shallow (MB)', 'Retained (MB)', '占有(%)', '診断 / GC Root経路') -FontName $FontName -RowHeight 24
        $r05++

        $nClRaw = if ($null -ne $hp) { Get-ComSafeCount $hp.ClassLoaders } else { 0 }
        if ($nClRaw -gt 0) {
            $nCl = [Math]::Min($nClRaw, 150)
            $matCl = New-Object 'object[,]' $nCl, 11
            for ($i = 0; $i -lt $nCl; $i++) {
                $cl = $hp.ClassLoaders[$i]
                $matCl[$i, 0]  = Protect-ExcelCellText $cl.ModuleName
                $matCl[$i, 1]  = if ($cl.IsWarDeployment) { 'WAR' } else { '-' }
                $matCl[$i, 2]  = $cl.DuplicateCountForSameModule
                $matCl[$i, 3]  = Protect-ExcelCellText $cl.ClassLoaderClassName
                $matCl[$i, 4]  = $cl.ClassLoaderObjectIdHex
                $matCl[$i, 5]  = $cl.LoadedClassCount
                $matCl[$i, 6]  = [double]$cl.TotalInstances
                $matCl[$i, 7]  = ConvertTo-MbValue $cl.TotalShallowBytes
                $matCl[$i, 8]  = if ($hp.HasComputedRetained) { ConvertTo-MbValue $cl.RetainedBytes } else { 'N/A' }
                $matCl[$i, 9]  = if ($hp.HasComputedRetained) { $cl.RetainedPercent / 100.0 } else { 'N/A' }
                $warn = if ([string]::IsNullOrEmpty($cl.GcRootPath)) { $cl.Warning } else { $cl.Warning + "`n" + $cl.GcRootPath }
                $matCl[$i, 10] = Protect-ExcelCellText $warn
            }
            $clEnd = $r05 + $nCl - 1
            $rngCl = Write-ExcelBulkMatrix -Sheet $ws05 -StartRow $r05 -StartCol 1 -Matrix $matCl -FontName $FontName
            Release-ComObjectSafe $rngCl
            $ws05.Range("F${r05}:G${clEnd}").NumberFormat = '#,##0'
            $ws05.Range("H${r05}:I${clEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws05.Range("J${r05}:J${clEnd}").NumberFormat = '0.0%'
            $ws05.Range("K${r05}:K${clEnd}").WrapText = $true
            Set-ExcelZebraShading -Sheet $ws05 -StartRow $r05 -EndRow $clEnd -LastCol 11
            $r05 = $clEnd + 2
        }
        else {
            $ws05.Range("A${r05}:K${r05}").Merge()
            Set-ExcelSheetCellValueSafe -Sheet $ws05 -Row $r05 -Col 1 -Value ([JavaHeapDumpTool.ReportText]::ClassLoaderEmpty($Report))
            $r05 += 2
        }

        Set-ExcelSectionBar -Sheet $ws05 -Row $r05 -Title 'B. レイヤー別 (WAR / JBoss EAP / 3rdParty / JDK) メモリ内訳' -SpanCols 11 -FontName $FontName
        $r05++
        Set-ExcelTableHeader -Sheet $ws05 -Row $r05 -Headers @('レイヤー', 'クラス数', 'インスタンス数', 'Shallow (MB)', 'Shallow占有(%)', 'Retained (MB)') -FontName $FontName -RowHeight 24
        $r05++
        $nL = if ($null -ne $hp) { Get-ComSafeCount $hp.LayerSummaries } else { 0 }
        if ($nL -gt 0) {
            $matL = New-Object 'object[,]' $nL, 6
            for ($i = 0; $i -lt $nL; $i++) {
                $ls = $hp.LayerSummaries[$i]
                $matL[$i, 0] = Protect-ExcelCellText $ls.Layer
                $matL[$i, 1] = $ls.ClassCount
                $matL[$i, 2] = [double]$ls.InstanceCount
                $matL[$i, 3] = ConvertTo-MbValue $ls.ShallowBytes
                $matL[$i, 4] = $ls.ShallowPercent / 100.0
                $matL[$i, 5] = if ($hp.HasComputedRetained) { ConvertTo-MbValue $ls.RetainedBytes } else { 'N/A' }
            }
            $lEnd = $r05 + $nL - 1
            $rngL = Write-ExcelBulkMatrix -Sheet $ws05 -StartRow $r05 -StartCol 1 -Matrix $matL -FontName $FontName
            Release-ComObjectSafe $rngL
            $ws05.Range("B${r05}:C${lEnd}").NumberFormat = '#,##0'
            $ws05.Range("D${r05}:D${lEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws05.Range("E${r05}:E${lEnd}").NumberFormat = '0.0%'
            $ws05.Range("F${r05}:F${lEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $r05 = $lEnd + 2
        }
        else {
            $ws05.Range("A${r05}:K${r05}").Merge()
            Set-ExcelSheetCellValueSafe -Sheet $ws05 -Row $r05 -Col 1 -Value ([JavaHeapDumpTool.ReportText]::LayerEmpty($Report))
            $r05 += 2
        }

        Set-ExcelSectionBar -Sheet $ws05 -Row $r05 -Title 'C. パッケージ別 ヒープ占有 TOP (アプリ内のリーク箇所特定用)' -SpanCols 11 -FontName $FontName
        $r05++
        Set-ExcelTableHeader -Sheet $ws05 -Row $r05 -Headers @('パッケージプレフィックス', 'レイヤー', 'クラス数', 'インスタンス数', 'Shallow (MB)', 'Shallow占有(%)', 'Retained (MB)') -FontName $FontName -RowHeight 24
        $r05++
        $nP = if ($null -ne $hp) { Get-ComSafeCount $hp.PackageSummaries } else { 0 }
        if ($nP -gt 0) {
            $matP = New-Object 'object[,]' $nP, 7
            for ($i = 0; $i -lt $nP; $i++) {
                $ps = $hp.PackageSummaries[$i]
                $matP[$i, 0] = Protect-ExcelCellText $ps.PackagePrefix
                $matP[$i, 1] = Protect-ExcelCellText $ps.Layer
                $matP[$i, 2] = $ps.ClassCount
                $matP[$i, 3] = [double]$ps.InstanceCount
                $matP[$i, 4] = ConvertTo-MbValue $ps.ShallowBytes
                $matP[$i, 5] = $ps.ShallowPercent / 100.0
                $matP[$i, 6] = if ($hp.HasComputedRetained) { ConvertTo-MbValue $ps.RetainedBytes } else { 'N/A' }
            }
            $pEnd = $r05 + $nP - 1
            $rngP = Write-ExcelBulkMatrix -Sheet $ws05 -StartRow $r05 -StartCol 1 -Matrix $matP -FontName $FontName
            Release-ComObjectSafe $rngP
            $ws05.Range("C${r05}:D${pEnd}").NumberFormat = '#,##0'
            $ws05.Range("E${r05}:E${pEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws05.Range("F${r05}:F${pEnd}").NumberFormat = '0.0%'
            $ws05.Range("G${r05}:G${pEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            Set-ExcelZebraShading -Sheet $ws05 -StartRow $r05 -EndRow $pEnd -LastCol 7
        }
        else {
            $ws05.Range("A${r05}:K${r05}").Merge()
            Set-ExcelSheetCellValueSafe -Sheet $ws05 -Row $r05 -Col 1 -Value ([JavaHeapDumpTool.ReportText]::PackageEmpty($Report))
        }
        Set-ExcelColumnWidths -Sheet $ws05 -Widths @(34, 14, 14, 34, 16, 14, 14, 13, 13, 12, 46)
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws05 -TabColorHex '#6B6B6B'

        # =====================================================================
        # Sheet 06: Static保持_コレクション分析
        # =====================================================================
        Write-Host '  -> [Excel 6/9] 06_Static保持_コレクション分析 作成中...' -ForegroundColor Gray
        Set-ExcelBanner -Sheet $ws06 `
            -Title 'Static フィールド保持 & 肥大化コレクション (Map / List / Set) 分析' `
            -Subtitle 'WAR アプリの Static 変数・シングルトンキャッシュおよび要素数が肥大化したコレクションと保持元 GC Root を一覧表示します。' `
            -SpanCols 11 -FontName $FontName

        $r06 = 4
        Set-ExcelSectionBar -Sheet $ws06 -Row $r06 -Title 'A. Static フィールドによるヒープ保持 TOP (WAR/APPクラス優先表示)' -SpanCols 11 -FontName $FontName
        $r06++
        Set-ExcelTableHeader -Sheet $ws06 -Row $r06 -Headers @('順位', 'レイヤー', '保持元クラス', 'Staticフィールド名', 'ClassLoader', '保持対象クラス', 'Object ID', 'Shallow (MB)', 'Retained (MB)', '占有(%)', '診断コメント') -FontName $FontName -RowHeight 24
        $r06++
        $nS = if ($null -ne $hp) { Get-ComSafeCount $hp.StaticHolders } else { 0 }
        if ($nS -gt 0) {
            $matS = New-Object 'object[,]' $nS, 11
            for ($i = 0; $i -lt $nS; $i++) {
                $sh = $hp.StaticHolders[$i]
                $matS[$i, 0]  = $sh.Rank
                $matS[$i, 1]  = Protect-ExcelCellText $sh.Layer
                $matS[$i, 2]  = Protect-ExcelCellText $sh.OwnerClassName
                $matS[$i, 3]  = Protect-ExcelCellText $sh.FieldName
                $matS[$i, 4]  = Protect-ExcelCellText $sh.ClassLoaderName
                $matS[$i, 5]  = Protect-ExcelCellText $sh.TargetClassName
                $matS[$i, 6]  = $sh.TargetObjectIdHex
                $matS[$i, 7]  = if ($hp.HasComputedRetained) { ConvertTo-MbValue $sh.TargetShallowBytes } else { 'N/A' }
                $matS[$i, 8]  = if ($hp.HasComputedRetained) { ConvertTo-MbValue $sh.TargetRetainedBytes } else { 'N/A' }
                $matS[$i, 9]  = if ($hp.HasComputedRetained) { $sh.RetainedPercent / 100.0 } else { 'N/A' }
                $matS[$i, 10] = Protect-ExcelCellText $sh.Detail
            }
            $sEnd = $r06 + $nS - 1
            $rngS = Write-ExcelBulkMatrix -Sheet $ws06 -StartRow $r06 -StartCol 1 -Matrix $matS -FontName $FontName
            Release-ComObjectSafe $rngS
            $ws06.Range("H${r06}:I${sEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws06.Range("J${r06}:J${sEnd}").NumberFormat = '0.0%'
            $ws06.Range("K${r06}:K${sEnd}").WrapText = $true
            Add-ExcelDataBarSafe -Sheet $ws06 -Col 9 -StartRow $r06 -EndRow $sEnd -BarHexColor '#525252'
            Set-ExcelZebraShading -Sheet $ws06 -StartRow $r06 -EndRow $sEnd -LastCol 11
            $r06 = $sEnd + 2
        }
        else {
            $ws06.Range("A${r06}:K${r06}").Merge()
            Set-ExcelSheetCellValueSafe -Sheet $ws06 -Row $r06 -Col 1 -Value ([JavaHeapDumpTool.ReportText]::StaticHolderEmpty($Report))
            $r06 += 2
        }

        Set-ExcelSectionBar -Sheet $ws06 -Row $r06 -Title 'B. 肥大化コレクション一覧 (HashMap / ConcurrentHashMap / ArrayList 等)' -SpanCols 11 -FontName $FontName
        $r06++
        Set-ExcelTableHeader -Sheet $ws06 -Row $r06 -Headers ([JavaHeapDumpTool.ReportText]::CollectionHeaders) -FontName $FontName -RowHeight 24
        $r06++
        $nC = if ($null -ne $hp) { Get-ComSafeCount $hp.OversizedCollections } else { 0 }
        if ($nC -gt 0) {
            $matC = New-Object 'object[,]' $nC, 11
            for ($i = 0; $i -lt $nC; $i++) {
                $cd = $hp.OversizedCollections[$i]
                $matC[$i, 0]  = $cd.Rank
                $matC[$i, 1]  = $cd.ObjectIdHex
                $matC[$i, 2]  = Protect-ExcelCellText $cd.CollectionClassName
                $matC[$i, 3]  = $cd.ElementCount
                # Same N/A conditions as the OpenXML sheet: values that were not measured are not 0.
                $matC[$i, 4]  = if ($cd.HasBackingCapacity) { $cd.BackingCapacity } else { 'N/A' }
                $matC[$i, 5]  = if ($cd.HasEmptySlotRatio) { $cd.EmptySlotRatio / 100.0 } else { 'N/A' }
                $matC[$i, 6]  = if ($cd.HasRetainedBytes) { ConvertTo-MbValue $cd.RetainedBytes } else { 'N/A' }
                $matC[$i, 7]  = if ($cd.HasRetainedBytes) { $cd.RetainedPercent / 100.0 } else { 'N/A' }
                $matC[$i, 8]  = Protect-ExcelCellText $cd.OwnerClassName
                $matC[$i, 9]  = Protect-ExcelCellText $cd.SampleContentTypes
                $matC[$i, 10] = Protect-ExcelCellText $cd.OwnerGcRootPath
            }
            $cEnd = $r06 + $nC - 1
            $rngC = Write-ExcelBulkMatrix -Sheet $ws06 -StartRow $r06 -StartCol 1 -Matrix $matC -FontName $FontName
            Release-ComObjectSafe $rngC
            $ws06.Range("D${r06}:E${cEnd}").NumberFormat = '#,##0'
            $ws06.Range("F${r06}:F${cEnd}").NumberFormat = '0.0%'
            $ws06.Range("G${r06}:G${cEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws06.Range("H${r06}:H${cEnd}").NumberFormat = '0.0%'
            $ws06.Range("I${r06}:K${cEnd}").WrapText = $true
            Set-ExcelZebraShading -Sheet $ws06 -StartRow $r06 -EndRow $cEnd -LastCol 11
        }
        else {
            $ws06.Range("A${r06}:K${r06}").Merge()
            Set-ExcelSheetCellValueSafe -Sheet $ws06 -Row $r06 -Col 1 -Value ([JavaHeapDumpTool.ReportText]::CollectionEmpty($Report))
        }
        Set-ExcelColumnWidths -Sheet $ws06 -Widths @(7, 16, 36, 22, 18, 30, 15, 12, 30, 26, 52)
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws06 -TabColorHex '#808080'

        # =====================================================================
        # Sheet 07: JBoss_WAR特化診断
        # =====================================================================
        Write-Host '  -> [Excel 7/9] 07_JBoss_WAR特化診断 作成中...' -ForegroundColor Gray
        Set-ExcelBanner -Sheet $ws07 `
            -Title 'JBoss EAP 8.1.9 / OpenJDK 21 / ECS 特化リーク診断 (ThreadLocal・Session・CDI・Hibernate・JDBC・Off-Heap)' `
            -Subtitle 'ThreadLocal、HTTP セッション、CDI・JPA・JDBC 関連のオブジェクトと、ヒープ外のメモリ使用に関わるクラスを確認します。' `
            -SpanCols 9 -FontName $FontName

        $r07 = 4
        Set-ExcelSectionBar -Sheet $ws07 -Row $r07 -Title 'A. スレッド / ThreadLocal リーク診断 (Undertow default task-* 等)' -SpanCols 9 -FontName $FontName
        $r07++
        Set-ExcelTableHeader -Sheet $ws07 -Row $r07 -Headers @('リスク', 'スレッド名', 'ワーカースレッド', 'ThreadLocal Key クラス', '保持値（Value）クラス', '値のレイヤー', 'Retained (MB)', 'スレッド実行スタック先頭', '診断・対策') -FontName $FontName -RowHeight 24
        $r07++
        $nTl = if ($null -ne $hp) { Get-ComSafeCount $hp.ThreadLocals } else { 0 }
        if ($nTl -gt 0) {
            $matTl = New-Object 'object[,]' $nTl, 9
            for ($i = 0; $i -lt $nTl; $i++) {
                $tl = $hp.ThreadLocals[$i]
                $matTl[$i, 0] = $tl.RiskLevel
                $matTl[$i, 1] = Protect-ExcelCellText $tl.ThreadName
                $matTl[$i, 2] = if ($tl.IsUndertowOrWorkerThread) { 'YES (Pooled)' } else { 'NO' }
                $matTl[$i, 3] = Protect-ExcelCellText $tl.ThreadLocalKeyClass
                $matTl[$i, 4] = Protect-ExcelCellText $tl.ValueClassName
                $matTl[$i, 5] = Protect-ExcelCellText $tl.ValueLayer
                $matTl[$i, 6] = if ($hp.HasComputedRetained) { ConvertTo-MbValue $tl.ValueRetainedBytes } else { 'N/A' }
                $matTl[$i, 7] = Protect-ExcelCellText $tl.ThreadTopFrame
                $matTl[$i, 8] = Protect-ExcelCellText $tl.Note
            }
            $tlEnd = $r07 + $nTl - 1
            $rngTl = Write-ExcelBulkMatrix -Sheet $ws07 -StartRow $r07 -StartCol 1 -Matrix $matTl -FontName $FontName
            Release-ComObjectSafe $rngTl
            $ws07.Range("G${r07}:G${tlEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws07.Range("I${r07}:I${tlEnd}").WrapText = $true
            Add-ExcelRiskConditionalFormatting -Sheet $ws07 -Col 1 -StartRow $r07 -EndRow $tlEnd
            Set-ExcelZebraShading -Sheet $ws07 -StartRow $r07 -EndRow $tlEnd -LastCol 9
            $r07 = $tlEnd + 2
        }
        else {
            $ws07.Range("A${r07}:I${r07}").Merge()
            Set-ExcelSheetCellValueSafe -Sheet $ws07 -Row $r07 -Col 1 -Value ([JavaHeapDumpTool.ReportText]::ThreadLocalEmpty($Report))
            $r07 += 2
        }

        Set-ExcelSectionBar -Sheet $ws07 -Row $r07 -Title 'B. JBoss EAP 8.1.9 コンテナ / リソース / ECS オフヒープ診断' -SpanCols 9 -FontName $FontName
        $r07++
        Set-ExcelTableHeader -Sheet $ws07 -Row $r07 -Headers @('リスク', 'カテゴリ', '対象クラス / モジュール', 'インスタンス数', 'Shallow (MB)', 'Retained (MB)', 'Direct 論理容量 (MB)', '検出詳細', '推奨対策') -FontName $FontName -RowHeight 24
        $r07++
        $nJ = if ($null -ne $hp) { Get-ComSafeCount $hp.JBossDiagnostics } else { 0 }
        if ($nJ -gt 0) {
            $matJ = New-Object 'object[,]' $nJ, 9
            for ($i = 0; $i -lt $nJ; $i++) {
                $jd = $hp.JBossDiagnostics[$i]
                $matJ[$i, 0] = $jd.RiskLevel
                $matJ[$i, 1] = [JavaHeapDumpTool.ReportText]::JBossCategoryLabel($jd.Category)
                $matJ[$i, 2] = Protect-ExcelCellText $jd.ClassName
                $matJ[$i, 3] = [double]$jd.InstanceCount
                $matJ[$i, 4] = ConvertTo-MbValue $jd.ShallowBytes
                $matJ[$i, 5] = if ($hp.HasComputedRetained) { ConvertTo-MbValue $jd.RetainedBytes } else { 'N/A' }
                $matJ[$i, 6] = if ($jd.ExtraMetricBytes -gt 0) { ConvertTo-MbValue $jd.ExtraMetricBytes } else { '-' }
                $matJ[$i, 7] = Protect-ExcelCellText $jd.Detail
                $matJ[$i, 8] = Protect-ExcelCellText $jd.Remediation
            }
            $jEnd = $r07 + $nJ - 1
            $rngJ = Write-ExcelBulkMatrix -Sheet $ws07 -StartRow $r07 -StartCol 1 -Matrix $matJ -FontName $FontName
            Release-ComObjectSafe $rngJ
            $ws07.Range("D${r07}:D${jEnd}").NumberFormat = '#,##0'
            $ws07.Range("E${r07}:G${jEnd}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws07.Range("H${r07}:I${jEnd}").WrapText = $true
            Add-ExcelRiskConditionalFormatting -Sheet $ws07 -Col 1 -StartRow $r07 -EndRow $jEnd
            Set-ExcelZebraShading -Sheet $ws07 -StartRow $r07 -EndRow $jEnd -LastCol 9
        }
        else {
            $ws07.Range("A${r07}:I${r07}").Merge()
            Set-ExcelSheetCellValueSafe -Sheet $ws07 -Row $r07 -Col 1 -Value ([JavaHeapDumpTool.ReportText]::JBossEmpty($Report))
        }
        Set-ExcelColumnWidths -Sheet $ws07 -Widths @(11, 24, 34, 24, 30, 16, 15, 36, 46)
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws07 -TabColorHex '#949494'

        # =====================================================================
        # Sheet 08: スナップショット比較一覧
        # =====================================================================
        Write-Host '  -> [Excel 8/9] 08_スナップショット比較一覧 作成中...' -ForegroundColor Gray
        Set-ExcelBanner -Sheet $ws08 `
            -Title '解析に使用したファイルと採取時刻の記録' `
            -Subtitle '入力ファイルごとに、時刻の出典、解析方法、所要時間、警告を表示します。' `
            -SpanCols 14 -FontName $FontName
        Set-ExcelTableHeader -Sheet $ws08 -Row 4 -Headers @('順', 'スナップショットID', 'フェーズ', '入力種別', 'ファイル名', 'ファイルサイズ(MB)', [JavaHeapDumpTool.ReportText]::TimestampHeader, [JavaHeapDumpTool.ReportText]::TimestampSourceHeader, '総オブジェクト数', '総ヒープ(MB)', 'WAR/APP(MB)', 'クラス数', '解析モード / 所要(秒)', '警告・備考') -FontName $FontName -RowHeight 26

        if ($sCount -gt 0) {
            $mat8 = New-Object 'object[,]' $sCount, 14
            for ($i = 0; $i -lt $sCount; $i++) {
                $s = $Report.Snapshots[$i]
                $mat8[$i, 0]  = $i + 1
                $mat8[$i, 1]  = Protect-ExcelCellText $s.SnapshotId
                $mat8[$i, 2]  = $s.Phase
                $mat8[$i, 3]  = $s.SourceType
                $mat8[$i, 4]  = Protect-ExcelCellText $s.FileName
                $mat8[$i, 5]  = ConvertTo-MbValue $s.FileSizeBytes
                $mat8[$i, 6]  = [JavaHeapDumpTool.ReportText]::SnapshotTimestamp($s)
                $mat8[$i, 7]  = [JavaHeapDumpTool.ReportText]::SnapshotTimestampSource($s)
                $mat8[$i, 8]  = [double]$s.TotalInstances
                $mat8[$i, 9]  = ConvertTo-MbValue $s.TotalBytes
                $mat8[$i, 10] = ConvertTo-MbValue $s.WarAppBytes
                $mat8[$i, 11] = $s.ClassCount
                $mat8[$i, 12] = "{0} ({1:0.00}s)" -f $s.AnalysisMode, $s.ParseSeconds
                $mat8[$i, 13] = if ((Get-ComSafeCount $s.Warnings) -gt 0) { Protect-ExcelCellText ([string]::Join(' / ', @($s.Warnings))) } else { '-' }
            }
            $r08End = 4 + $sCount
            $rng8 = Write-ExcelBulkMatrix -Sheet $ws08 -StartRow 5 -StartCol 1 -Matrix $mat8 -FontName $FontName
            Release-ComObjectSafe $rng8
            $ws08.Range("F5:F${r08End}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws08.Range("H5:H${r08End}").WrapText = $true
            $ws08.Range("I5:I${r08End}").NumberFormat = '#,##0'
            $ws08.Range("J5:K${r08End}").NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $ws08.Range("L5:L${r08End}").NumberFormat = '#,##0'
            $ws08.Range("N5:N${r08End}").WrapText = $true

            # 集計行 (英語Formula使用: 日本語Excelでも自動ローカライズされる)
            $sumRow = $r08End + 1
            Set-ExcelSheetCellValueSafe -Sheet $ws08 -Row $sumRow -Col 1 -Value '集計'
            Set-ExcelSheetCellValueSafe -Sheet $ws08 -Row $sumRow -Col 2 -Value ([JavaHeapDumpTool.ReportText]::AuditSummaryLabel)
            $ws08.Cells.Item($sumRow, 6).Formula = "=SUM(F5:F${r08End})"
            $ws08.Cells.Item($sumRow, 10).Formula = "=MAX(J5:J${r08End})"
            $ws08.Cells.Item($sumRow, 11).Formula = "=MAX(K5:K${r08End})"
            $sumRng = $ws08.Range("A${sumRow}:N${sumRow}")
            $sumFnt = $sumRng.Font; $sumFnt.Name = $FontName; $sumFnt.Bold = $true; $sumFnt.Color = ConvertTo-ExcelBgrColor '#171717'
            $sumInt = $sumRng.Interior; $sumInt.Color = ConvertTo-ExcelBgrColor '#E5E5E5'
            $sumBdr = $sumRng.Borders; $sumBdr.LineStyle = $script:XL_CONTINUOUS; $sumBdr.Color = ConvertTo-ExcelBgrColor '#BDBDBD'
            $rF = $ws08.Range("F${sumRow}:F${sumRow}"); $rF.NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            $rJK = $ws08.Range("J${sumRow}:K${sumRow}"); $rJK.NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
            Release-ComObjectSafe $rJK; Release-ComObjectSafe $rF
            Release-ComObjectSafe $sumBdr; Release-ComObjectSafe $sumInt; Release-ComObjectSafe $sumFnt; Release-ComObjectSafe $sumRng
        }
        Set-ExcelColumnWidths -Sheet $ws08 -Widths @(6, 22, 12, 13, 30, 15, 20, 30, 16, 13, 13, 11, 24, 38)
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws08 -TabColorHex '#A8A8A8' -FreezeRow 4

        # =====================================================================
        # Sheet 09: 分析ガイド・凡例
        # =====================================================================
        Write-Host '  -> [Excel 9/9] 09_分析ガイド・凡例 作成中...' -ForegroundColor Gray
        Set-ExcelBanner -Sheet $ws09 `
            -Title '指標の読み方とメモリリークの調べ方' `
            -Subtitle '判定は調査の目安です。試験条件やアプリの動作と照らし合わせてください。N/A は未計測または算出できない項目です。' `
            -SpanCols 4 -FontName $FontName
        Set-ExcelTableHeader -Sheet $ws09 -Row 4 -Headers ([JavaHeapDumpTool.ReportText]::GuideHeaders) -FontName $FontName -RowHeight 24
        # Shared with the OpenXML engine (ReportText.GuideRows) so both reports read the same.
        $mat9 = [JavaHeapDumpTool.ReportText]::GuideRows($Report)
        $guideRowCount = $mat9.GetLength(0)
        $r09End = 4 + $guideRowCount
        $rng9 = Write-ExcelBulkMatrix -Sheet $ws09 -StartRow 5 -StartCol 1 -Matrix $mat9 -FontName $FontName
        $rng9.WrapText = $true
        Release-ComObjectSafe $rng9
        $rng9A = $ws09.Range("A5:A${r09End}")
        $rng9AFnt = $rng9A.Font; $rng9AFnt.Bold = $true
        $rng9AInt = $rng9A.Interior; $rng9AInt.Color = ConvertTo-ExcelBgrColor '#F7F7F7'
        Release-ComObjectSafe $rng9AInt; Release-ComObjectSafe $rng9AFnt; Release-ComObjectSafe $rng9A
        $ws09.Range("A5:D${r09End}").RowHeight = 68
        Set-ExcelColumnWidths -Sheet $ws09 -Widths @(34, 44, 38, 52)
        Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws09 -TabColorHex '#BFBFBF'

        # =====================================================================
        # Sheet 10: Eclipse MAT 詳細比較分析結果 (Before vs. After)
        # =====================================================================
        if ($hasMatSheet -and $null -ne $ws10) {
            Write-Host '  -> [Excel 10/10] 10_Eclipse_MAT分析結果 作成中...' -ForegroundColor Gray
            $matRes = $Report.EclipseMatResult
            $matSub = ("実行エンジン: Eclipse MAT ({0}) | Before: {1} | After: {2} | 所要時間: {3:0.0}秒 | suspects2差分比較: {4}" -f `
                $(if ([string]::IsNullOrEmpty($matRes.LauncherUsed)) { 'Batch' } else { $matRes.LauncherUsed }),
                $(if ([string]::IsNullOrEmpty($matRes.BeforeHprofFile)) { '(なし)' } else { $matRes.BeforeHprofFile }),
                $(if ([string]::IsNullOrEmpty($matRes.AfterHprofFile)) { '(なし)' } else { $matRes.AfterHprofFile }),
                $matRes.ExecutionSeconds,
                $(if ($matRes.HasSuspects2Comparison) { '実施済' } else { '未実施' }))

            $matTitle = 'Eclipse MAT (Memory Analyzer Tool) 詳細解析・試験前後比較レポート'
            if ($matRes.IsSeries) {
                $matTitle = [JavaHeapDumpTool.EclipseMatComparisonResult]::SeriesTitle
                $matSub = $matRes.SeriesSubtitle
            }
            Set-ExcelBanner -Sheet $ws10 `
                -Title $matTitle `
                -Subtitle $matSub `
                -SpanCols 8 -FontName $FontName

            $r10 = 4
            $matNoteText = ("Eclipse MAT 配置パス: {0} | ステータス: {1}" -f $matRes.MatInstallPath, $matRes.Status)
            if ((Get-ComSafeCount $matRes.Notes) -gt 0) {
                $matNoteText += ' | ' + [string]::Join(' / ', [string[]]@($matRes.Notes))
            }
            $mNoteRng = $ws10.Range("A${r10}:H${r10}")
            $mNoteRng.Merge()
            Set-ExcelCellValueSafe -TargetRange $mNoteRng -Value (Protect-ExcelCellText $matNoteText)
            $mNoteFnt = $mNoteRng.Font; $mNoteFnt.Name = $FontName; $mNoteFnt.Size = 9.5; $mNoteFnt.Color = ConvertTo-ExcelBgrColor '#1F1F1F'
            $mNoteRng.WrapText = $true
            $mNoteRng.VerticalAlignment = $script:XL_VALIGN_CENTER
            $mNoteInt = $mNoteRng.Interior; $mNoteInt.Color = ConvertTo-ExcelBgrColor '#EDEDED'
            $mNoteBdr = $mNoteRng.Borders; $mNoteBdr.LineStyle = $script:XL_CONTINUOUS; $mNoteBdr.Color = ConvertTo-ExcelBgrColor '#BDBDBD'
            $mRow4 = $ws10.Rows.Item($r10); $mRow4.RowHeight = 26
            Release-ComObjectSafe $mRow4; Release-ComObjectSafe $mNoteBdr; Release-ComObjectSafe $mNoteInt; Release-ComObjectSafe $mNoteFnt; Release-ComObjectSafe $mNoteRng
            $r10 += 2

            # Section 1: System Overview Before vs. After
            $overviewTitle = if ($matRes.IsSeries) { [JavaHeapDumpTool.EclipseMatComparisonResult]::SeriesOverviewTitle } else { '1. Eclipse MAT システム概要 試験前後比較 (System Overview: Before vs. After)' }
            $overviewHeaders = if ($matRes.IsSeries) { [JavaHeapDumpTool.EclipseMatComparisonResult]::SeriesOverviewHeaders } else { @('指標名 (Eclipse MAT)', '単位', '試験前 (Before)', '試験後 (After)', '差分 (After - Before)', '増減率', '評価・所見', '') }
            Set-ExcelSectionBar -Sheet $ws10 -Row $r10 -Title $overviewTitle -SpanCols 8 -FontName $FontName
            $r10++
            Set-ExcelTableHeader -Sheet $ws10 -Row $r10 -Headers $overviewHeaders -FontName $FontName -RowHeight 24
            if (-not $matRes.IsSeries) {
                $mH1 = $ws10.Range("G${r10}:H${r10}"); $mH1.Merge(); Release-ComObjectSafe $mH1
            }
            $r10++

            $ovCount = Get-ComSafeCount $matRes.OverviewDeltas
            if ($ovCount -eq 0) {
                $mEmpty1 = $ws10.Range("A${r10}:H${r10}"); $mEmpty1.Merge()
                Set-ExcelCellValueSafe -TargetRange $mEmpty1 -Value 'System Overview の比較指標は取得されませんでした。'
                $mEmpty1.Font.Name = $FontName; $mEmpty1.Font.Size = 9.5; $mEmpty1.Borders.LineStyle = $script:XL_CONTINUOUS
                Release-ComObjectSafe $mEmpty1
                $r10++
            }
            else {
                $ovStart = $r10
                for ($i = 0; $i -lt $ovCount; $i++) {
                    if ($matRes.IsSeries) {
                        $values = $matRes.SeriesOverviewRow($i)
                        for ($c = 0; $c -lt $values.Length; $c++) {
                            Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col ($c + 1) -Value (Protect-ExcelCellText $values[$c])
                        }
                        $ws10.Rows.Item($r10).RowHeight = 22
                        $r10++
                        continue
                    }
                    $d = $matRes.OverviewDeltas[$i]
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 1 -Value (Protect-ExcelCellText $d.MetricName)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 2 -Value (Protect-ExcelCellText $d.Unit)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 3 -Value (Protect-ExcelCellText $d.BeforeDisplay)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 4 -Value (Protect-ExcelCellText $d.AfterDisplay)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 5 -Value (Protect-ExcelCellText $d.DeltaDisplay)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 6 -Value (Protect-ExcelCellText $d.ChangePercentDisplay)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 7 -Value (Protect-ExcelCellText $d.Assessment)
                    $mOvM = $ws10.Range("G${r10}:H${r10}"); $mOvM.Merge(); Release-ComObjectSafe $mOvM
                    $ws10.Rows.Item($r10).RowHeight = 22
                    $r10++
                }
                $ovEnd = $r10 - 1
                $ovRng = $ws10.Range("A${ovStart}:H${ovEnd}")
                $ovFnt = $ovRng.Font; $ovFnt.Name = $FontName; $ovFnt.Size = 9.5
                $ovRng.VerticalAlignment = $script:XL_VALIGN_CENTER
                $ovBdr = $ovRng.Borders; $ovBdr.LineStyle = $script:XL_CONTINUOUS; $ovBdr.Weight = $script:XL_THIN; $ovBdr.Color = ConvertTo-ExcelBgrColor '#D4D4D4'
                $ovColA = $ws10.Range("A${ovStart}:A${ovEnd}"); $ovColAFnt = $ovColA.Font; $ovColAFnt.Bold = $true
                $ovCenter = $ws10.Range("B${ovStart}:F${ovEnd}"); $ovCenter.HorizontalAlignment = $script:XL_HALIGN_CENTER
                Set-ExcelZebraShading -Sheet $ws10 -StartRow $ovStart -EndRow $ovEnd -LastCol 8
                Release-ComObjectSafe $ovCenter; Release-ComObjectSafe $ovColAFnt; Release-ComObjectSafe $ovColA
                Release-ComObjectSafe $ovBdr; Release-ComObjectSafe $ovFnt; Release-ComObjectSafe $ovRng
            }

            $r10++
            # Section 2: Leak Suspects (suspects2 + After + Before)
            $suspectTitle = if ($matRes.IsSeries) { '2. Eclipse MAT のリーク候補（各時点と前半・後半の差分）' } else { '2. Eclipse MAT のリーク候補 (Leak Suspects / suspects2 試験前後比較)' }
            Set-ExcelSectionBar -Sheet $ws10 -Row $r10 -Title $suspectTitle -SpanCols 8 -FontName $FontName
            $r10++
            Set-ExcelTableHeader -Sheet $ws10 -Row $r10 -Headers @('解析元レポート', '重要度', '容疑タイトル', '占有率(%)', '占有サイズ(MB)', '詳細説明 (Eclipse MAT 原文抜粋)', '', 'キーワード / 関連クラス') -FontName $FontName -RowHeight 24
            $mH2 = $ws10.Range("F${r10}:G${r10}"); $mH2.Merge(); Release-ComObjectSafe $mH2
            $r10++

            $susCount = Get-ComSafeCount $matRes.Suspects
            if ($susCount -eq 0) {
                $mEmpty2 = $ws10.Range("A${r10}:H${r10}"); $mEmpty2.Merge()
                Set-ExcelCellValueSafe -TargetRange $mEmpty2 -Value 'Eclipse MAT のレポートからリーク候補を取得できませんでした。元のレポートも確認してください。'
                $mEmpty2.Font.Name = $FontName; $mEmpty2.Font.Size = 9.5; $mEmpty2.Borders.LineStyle = $script:XL_CONTINUOUS
                Release-ComObjectSafe $mEmpty2
                $r10++
            }
            else {
                $susStart = $r10
                for ($i = 0; $i -lt $susCount; $i++) {
                    $s = $matRes.Suspects[$i]
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 1 -Value (Protect-ExcelCellText $s.SourceReport)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 2 -Value $s.Severity
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 3 -Value (Protect-ExcelCellText $s.Title)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 4 -Value $(if ($s.HasOccupiedPercent) { $s.OccupiedPercent / 100.0 } else { 'N/A' })
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 5 -Value $(if ($s.HasOccupiedBytes) { ConvertTo-MbValue $s.OccupiedBytes } else { 'N/A' })
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 6 -Value (Protect-ExcelCellText $s.Description)
                    Set-ExcelSheetCellValueSafe -Sheet $ws10 -Row $r10 -Col 8 -Value (Protect-ExcelCellText $(if ([string]::IsNullOrEmpty($s.Keywords)) { '-' } else { $s.Keywords }))
                    $mSusM = $ws10.Range("F${r10}:G${r10}"); $mSusM.Merge(); Release-ComObjectSafe $mSusM
                    $ws10.Rows.Item($r10).RowHeight = 66
                    $r10++
                }
                $susEnd = $r10 - 1
                $susRng = $ws10.Range("A${susStart}:H${susEnd}")
                $susFnt = $susRng.Font; $susFnt.Name = $FontName; $susFnt.Size = 9.5
                $susRng.WrapText = $true
                $susRng.VerticalAlignment = $script:XL_VALIGN_CENTER
                $susBdr = $susRng.Borders; $susBdr.LineStyle = $script:XL_CONTINUOUS; $susBdr.Weight = $script:XL_THIN; $susBdr.Color = ConvertTo-ExcelBgrColor '#D4D4D4'
                $susD = $ws10.Range("D${susStart}:D${susEnd}"); $susD.NumberFormat = '0.0%'
                $susE = $ws10.Range("E${susStart}:E${susEnd}"); $susE.NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
                Set-ExcelZebraShading -Sheet $ws10 -StartRow $susStart -EndRow $susEnd -LastCol 8
                Add-ExcelRiskConditionalFormatting -Sheet $ws10 -Col 2 -StartRow $susStart -EndRow $susEnd
                Release-ComObjectSafe $susE; Release-ComObjectSafe $susD
                Release-ComObjectSafe $susBdr; Release-ComObjectSafe $susFnt; Release-ComObjectSafe $susRng
            }

            $r10++
            # Section 3: Top Components / Top Consumers Before vs. After
            $componentTitle = if ($matRes.IsSeries) { [JavaHeapDumpTool.EclipseMatComparisonResult]::SeriesComponentsTitle } else { '3. Eclipse MAT 上位コンポーネント / Top Consumers 試験前後比較 (純増順)' }
            $componentHeaders = if ($matRes.IsSeries) { [JavaHeapDumpTool.EclipseMatComparisonResult]::SeriesComponentHeaders } else { @('順位', '分類', 'コンポーネント / クラス名', '試験前 (MB)', '試験後 (MB)', '純増 (MB)', '試験後占有率', '変化判定 / 備考') }
            Set-ExcelSectionBar -Sheet $ws10 -Row $r10 -Title $componentTitle -SpanCols 8 -FontName $FontName
            $r10++
            Set-ExcelTableHeader -Sheet $ws10 -Row $r10 -Headers $componentHeaders -FontName $FontName -RowHeight 24
            $r10++

            $cmpCount = Get-ComSafeCount $matRes.Components
            if ($cmpCount -eq 0) {
                $mEmpty3 = $ws10.Range("A${r10}:H${r10}"); $mEmpty3.Merge()
                Set-ExcelCellValueSafe -TargetRange $mEmpty3 -Value 'Top Components / Top Consumers の比較データは取得されませんでした。'
                $mEmpty3.Font.Name = $FontName; $mEmpty3.Font.Size = 9.5; $mEmpty3.Borders.LineStyle = $script:XL_CONTINUOUS
                Release-ComObjectSafe $mEmpty3
                $r10++
            }
            else {
                $cmpStart = $r10
                $mat10 = New-Object 'object[,]' $cmpCount, 8
                for ($i = 0; $i -lt $cmpCount; $i++) {
                    if ($matRes.IsSeries) {
                        $values = $matRes.SeriesComponentRow($i)
                        for ($c = 0; $c -lt $values.Length; $c++) {
                            $mat10[$i, $c] = if ($values[$c] -is [string]) { Protect-ExcelCellText $values[$c] } else { $values[$c] }
                        }
                        continue
                    }
                    $ci = $matRes.Components[$i]
                    $mat10[$i, 0] = [double]$ci.Rank
                    $mat10[$i, 1] = Protect-ExcelCellText $ci.Category
                    $mat10[$i, 2] = Protect-ExcelCellText $ci.ComponentName
                    $mat10[$i, 3] = $(if ($ci.HasBefore) { ConvertTo-MbValue $ci.BeforeBytes } else { 'N/A' })
                    $mat10[$i, 4] = $(if ($ci.HasAfter) { ConvertTo-MbValue $ci.AfterBytes } else { 'N/A' })
                    $mat10[$i, 5] = $(if ($ci.HasDelta) { ConvertTo-MbValue $ci.DeltaBytes } else { 'N/A' })
                    $mat10[$i, 6] = $(if ($ci.HasAfterShare) { $ci.AfterSharePercent / 100.0 } else { 'N/A' })
                    $noteStr = if ([string]::IsNullOrEmpty($ci.DetailNote)) { $ci.Status } else { ("{0} ({1})" -f $ci.Status, $ci.DetailNote) }
                    $mat10[$i, 7] = Protect-ExcelCellText $noteStr
                }
                $cmpRng = Write-ExcelBulkMatrix -Sheet $ws10 -StartRow $cmpStart -StartCol 1 -Matrix $mat10 -FontName $FontName
                $cmpEnd = $cmpStart + $cmpCount - 1
                $cmpA = $ws10.Range("A${cmpStart}:A${cmpEnd}"); $cmpA.NumberFormat = '#,##0'
                if ($matRes.IsSeries) {
                    $cmpDE = $ws10.Range("D${cmpStart}:F${cmpEnd}")
                    $cmpF = $ws10.Range("G${cmpStart}:H${cmpEnd}")
                    $cmpG = $ws10.Range("B${cmpStart}:C${cmpEnd}")
                    $cmpG.WrapText = $true
                    $cmpG.RowHeight = 42
                } else {
                    $cmpDE = $ws10.Range("D${cmpStart}:E${cmpEnd}")
                    $cmpF = $ws10.Range("F${cmpStart}:F${cmpEnd}")
                    $cmpG = $ws10.Range("G${cmpStart}:G${cmpEnd}")
                    $cmpG.NumberFormat = '0.0%'
                }
                $cmpDE.NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeFormat
                $cmpF.NumberFormat = [JavaHeapDumpTool.OpenXmlWorkbookWriter]::SizeDeltaFormat
                Set-ExcelZebraShading -Sheet $ws10 -StartRow $cmpStart -EndRow $cmpEnd -LastCol 8
                Release-ComObjectSafe $cmpG; Release-ComObjectSafe $cmpF; Release-ComObjectSafe $cmpDE; Release-ComObjectSafe $cmpA; Release-ComObjectSafe $cmpRng
            }

            $matCategoryWidth = if ($matRes.IsSeries) { 24 } else { 14 }
            Set-ExcelColumnWidths -Sheet $ws10 -Widths @(30, $matCategoryWidth, 36, 15, 16, 24, 22, 34)
            Set-ExcelSheetPrintAndView -Excel $excel -Sheet $ws10 -TabColorHex '#D4D4D4'
        }

        if ($null -ne $Report.JhatResult -and $Report.JhatResult.HasData) {
            $jhat = $Report.JhatResult
            $lastSheet = $ws09
            if ($hasMatSheet) { $lastSheet = $ws10 }
            $wsJhat = & $addSheet ([JavaHeapDumpTool.JhatComparison]::SheetName) $lastSheet
            Write-Host '  -> java8_jhat分析結果 作成中...' -ForegroundColor Gray
            $jhatColumns = $jhat.ClassHeaders.Length
            $isSeries = $null -ne $jhat.During
            Set-ExcelBanner -Sheet $wsJhat -Title $jhat.Title -Subtitle $jhat.Subtitle -SpanCols $jhatColumns -FontName $FontName
            Set-ExcelSectionBar -Sheet $wsJhat -Row 3 -Title $jhat.MeasurementNote -SpanCols $jhatColumns -FontName $FontName
            Set-ExcelTableHeader -Sheet $wsJhat -Row 4 -Headers $jhat.SummaryHeaders -FontName $FontName -RowHeight 28
            $summaryRange = Write-ExcelBulkMatrix -Sheet $wsJhat -StartRow 5 -StartCol 1 -Matrix $jhat.SummaryRows -FontName $FontName
            Release-ComObjectSafe $summaryRange
            $summaryCells = if ($isSeries) { 'B5:F9' } else { 'B5:D9' }
            $wsJhat.Range($summaryCells).NumberFormat = '#,##0'
            Set-ExcelZebraShading -Sheet $wsJhat -StartRow 5 -EndRow 9 -LastCol $jhat.SummaryHeaders.Length

            Set-ExcelSectionBar -Sheet $wsJhat -Row 11 -Title $jhat.Section -SpanCols $jhatColumns -FontName $FontName
            Set-ExcelTableHeader -Sheet $wsJhat -Row 12 -Headers $jhat.ClassHeaders -FontName $FontName -RowHeight 28
            $classes = $jhat.ClassRows.Clone()
            $classCount = $classes.GetLength(0)
            $lastRow = 12 + $classCount
            if ($classCount -gt 0) {
                for ($i = 0; $i -lt $classCount; $i++) {
                    $classes[$i, 0] = Protect-ExcelCellText $classes[$i, 0]
                }
                $classRange = Write-ExcelBulkMatrix -Sheet $wsJhat -StartRow 13 -StartCol 1 -Matrix $classes -FontName $FontName
                Release-ComObjectSafe $classRange
                $numbers = if ($isSeries) { "D13:R$lastRow" } else { "C13:K$lastRow" }
                $rates = if ($isSeries) { "N13:O$lastRow" } else { "I13:I$lastRow" }
                $rNum = $wsJhat.Range($numbers); $rNum.NumberFormat = '#,##0'; Release-ComObjectSafe $rNum
                $rRat = $wsJhat.Range($rates); $rRat.NumberFormat = '0.0%'; Release-ComObjectSafe $rRat
                Set-ExcelZebraShading -Sheet $wsJhat -StartRow 13 -EndRow $lastRow -LastCol $jhatColumns
            }
            Set-ExcelColumnWidths -Sheet $wsJhat -Widths $jhat.ColumnWidths
            Set-ExcelSheetPrintAndView -Excel $excel -Sheet $wsJhat -TabColorHex '#35736B' -FreezeRow 12 -FreezeCol 1 -FilterHeaderRow 12 -FilterLastCol $jhatColumns -FilterLastRow $lastRow
        }

        # 先頭シートをアクティブ化して保存
        Write-Host '  -> Excel ファイルを保存しています...' -ForegroundColor Gray
        $ws01.Activate()
        try { $excel.Calculation = $script:XL_CALC_AUTOMATIC } catch {}
        $wb.SaveAs($stagedPath, $script:XL_OPENXML_WORKBOOK)
        $wb.Close($false)
        $wbClosed = $true
        if ([IO.File]::Exists($fullOutPath)) {
            [IO.File]::Replace($stagedPath, $fullOutPath, [NullString]::Value)
        }
        else {
            [IO.File]::Move($stagedPath, $fullOutPath)
        }

        return $fullOutPath
    }
    finally {
        [System.Threading.Thread]::CurrentThread.CurrentCulture = $prevCulture
        foreach ($s in $sheetsToRelease) { Release-ComObjectFinal $s }
        if ($null -ne $wb) {
            if (-not (Get-Variable -Name wbClosed -Scope Local -ErrorAction SilentlyContinue | ForEach-Object { $_.Value })) {
                try { $wb.Close($false) } catch {}
            }
            Release-ComObjectFinal $wb
        }
        if ($null -ne $excel) {
            try { $excel.Quit() } catch {}
            Release-ComObjectFinal $excel
        }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
        if ([IO.File]::Exists($stagedPath)) {
            try { [IO.File]::Delete($stagedPath) } catch { Write-Warning "一時ファイルを削除できません: $stagedPath" }
        }
    }
}

Export-ModuleMember -Function Export-HeapAnalysisExcelCom
