#Requires -Version 5.1
# What the dialogs have in common. They use the shades of gray of the report, so a state is shown
# by a sign (✓ or ⚠) and by bold text instead of a color.

function Get-DialogColor {
    param([Parameter(Mandatory = $true)][ValidateSet('Ink', 'Muted', 'Light', 'Soft', 'White')][string]$Name)
    $level = @{ Ink = 31; Muted = 89; Light = 212; Soft = 245; White = 255 }[$Name]
    return [System.Drawing.Color]::FromArgb($level, $level, $level)
}

function Set-DialogStatus {
    param(
        [Parameter(Mandatory = $true)]$Label,
        [string]$Text,
        [ValidateSet('Info', 'Ok', 'Problem')][string]$State = 'Info',
        $ProblemFont = $null,
        $ToolTip = $null
    )
    $sign = switch ($State) { 'Ok' { '✓ ' } 'Problem' { '⚠ ' } default { '' } }
    $Label.Text = $sign + $Text
    $Label.ForeColor = Get-DialogColor $(if ($State -eq 'Info') { 'Muted' } else { 'Ink' })
    # Without a font of its own the label takes the one of the form.
    if ($null -ne $ProblemFont) { $Label.Font = if ($State -eq 'Problem') { $ProblemFont } else { $null } }
    if ($null -ne $ToolTip) { $ToolTip.SetToolTip($Label, $Label.Text) }
}
