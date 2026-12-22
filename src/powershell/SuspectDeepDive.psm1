#Requires -Version 5.1
Set-StrictMode -Version Latest
. (Join-Path $PSScriptRoot 'HprofComparison.ps1')

# Compares what the suspects hold in the HPROF files that MAT and jhat compared.
# Supplemental evidence: a failure is reported and must never stop the normal report.
function Invoke-SuspectDeepDive {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Report,
        [int]$MaxTargets = 5,
        [switch]$HideValues
    )
    $ErrorActionPreference = 'Stop'
    $work = $null
    try {
        $selected = Select-ComparisonHprofs -Report $Report
        if ($selected.Warning) { throw $selected.Warning }
        $paths = @{ Before = ''; During = ''; After = '' }
        foreach ($phase in 'Before', 'During', 'After') {
            $snapshot = $selected.$phase
            if ($null -eq $snapshot) { continue }
            $paths[$phase] = $snapshot.FilePath
            if ($snapshot.FilePath.EndsWith('.gz', [StringComparison]::OrdinalIgnoreCase)) {
                # Objects are read in any order, which a compressed file does not allow.
                if (-not $work) {
                    $dir = Join-Path ([IO.Path]::GetTempPath()) ('JavaHeapDumpTool_Suspects_' + [Guid]::NewGuid().ToString('N'))
                    $work = (New-Item -ItemType Directory -Path $dir).FullName
                }
                $paths[$phase] = Join-Path $work ($phase + '.hprof')
                Expand-ComparisonHprof -SourcePath $snapshot.FilePath -DestPath $paths[$phase]
            }
        }
        $options = New-Object JavaHeapDumpTool.SuspectDeepDiveOptions
        $options.MaxTargets = $MaxTargets
        $options.HideValues = [bool]$HideValues
        return [JavaHeapDumpTool.SuspectDeepDiveAnalyzer]::Analyze($Report, $paths.Before, $paths.During, $paths.After, $options)
    }
    catch {
        $cause = if ($null -ne $_.Exception.InnerException) { $_.Exception.InnerException } else { $_.Exception }
        $message = "容疑対象の中身を比較できませんでした。シート「$([JavaHeapDumpTool.ReportSheet]::SuspectFigures.Name)」は追加しません。理由: $($cause.Message)"
        Write-Warning $message
        $Report.AnalysisNotes.Add($message)
        return $null
    }
    finally {
        if ($work) {
            try { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction Stop }
            catch { Write-Warning "容疑対象の分析に使った一時フォルダを削除できません: $work" }
        }
    }
}

Export-ModuleMember -Function Invoke-SuspectDeepDive
