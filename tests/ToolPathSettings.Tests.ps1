#Requires -Version 5.1
# The saved paths of Eclipse MAT and Java 8: the file, the launcher dialog, and runs that name no path.
# Needs neither MAT, Java nor Excel. A batch file that hands out prepared reports stands in for MAT.
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$mod = Join-Path $repo 'src/powershell'
$cli = Join-Path $repo 'Analyze-HeapDumps.ps1'
$windows = [Environment]::OSVersion.Platform -eq [PlatformID]::Win32NT
Import-Module (Join-Path $mod 'ToolPathSettings.psm1') -Force
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Check($Pass, $Description) {
    if (-not $Pass) { throw "FAIL: $Description" }
    Write-Host "PASS: $Description"
}

function Write-Report($Path, $Html) {
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $writer = New-Object IO.StreamWriter($zip.CreateEntry('index.html').Open())
        try { $writer.Write($Html) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
}

# Also an existing file is replaced, as if the user had edited it.
function Set-SavedFile([string]$Text) {
    [void][IO.Directory]::CreateDirectory((Split-Path -Parent $savedFile))
    [IO.File]::WriteAllText($savedFile, $Text)
}

$work = Join-Path ([IO.Path]::GetTempPath()) ('heap tool paths ' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($work)
$savedFile = Join-Path $work 'settings/tool-paths.json'
$previousFile = $env:HEAP_TOOL_PATHS_FILE
$env:HEAP_TOOL_PATHS_FILE = $savedFile
try {
    $mat = Join-Path $work "MAT 解析 & 'x'"
    $otherMat = Join-Path $work 'other mat'
    foreach ($folder in $mat, $otherMat) {
        [void][IO.Directory]::CreateDirectory($folder)
        Write-Report (Join-Path $folder 'overview.zip') '<table><tr><td>Objects</td><td>4</td></tr></table>'
        Write-Report (Join-Path $folder 'suspects.zip') '<h2>Problem Suspect 1</h2><p>Retains 1024 bytes</p>'
        Write-Report (Join-Path $folder 'components.zip') '<table><tr><th>Class</th><th>Shallow Heap</th></tr><tr><td>example.Common</td><td>4096</td></tr></table>'
        [IO.File]::WriteAllText((Join-Path $folder 'ParseHeapDump.bat'), (@(
            '@echo off'
            'copy /y "%~dp0overview.zip" "%~dpn1_System_Overview.zip" >nul'
            'copy /y "%~dp0suspects.zip" "%~dpn1_Leak_Suspects.zip" >nul'
            'copy /y "%~dp0components.zip" "%~dpn1_Top_Components.zip" >nul'
            'exit /b 0'
            '') -join "`r`n"))
    }
    $ext = if ($windows) { '.exe' } else { '' }
    $java8 = Join-Path $work "java 8/bin/java$ext"
    foreach ($file in "bin/java$ext", "bin/javac$ext", "bin/jhat$ext", 'lib/tools.jar') {
        $path = Join-Path (Join-Path $work 'java 8') $file
        [void][IO.Directory]::CreateDirectory((Split-Path -Parent $path))
        [IO.File]::WriteAllText($path, '')
    }
    $java8 = (Get-Item -LiteralPath $java8).FullName

    # ----- The file -----
    $saved = Read-ToolPathSettings
    Check ($saved.File -eq $savedFile -and $saved.EclipseMatPath -eq '' -and $saved.Java8Path -eq '' -and $saved.Problem -eq '' -and
        -not [IO.File]::Exists($savedFile)) 'without a file no path is set, and reading does not write one'
    Push-Location -LiteralPath $work
    try { $saved = Save-ToolPathSettings -EclipseMatPath './other mat' -Java8Path $java8 } finally { Pop-Location }
    Check ($saved.EclipseMatPath -eq (Get-Item -LiteralPath $otherMat).FullName -and $saved.Java8Path -eq $java8) 'a relative path is saved as a full one'
    $null = Save-ToolPathSettings -EclipseMatPath $mat -Java8Path $java8
    $written = [IO.File]::ReadAllText($savedFile) | ConvertFrom-Json
    $saved = Read-ToolPathSettings
    Check ($written.eclipseMatPath -ceq $mat -and $written.java8Path -ceq $java8 -and $saved.EclipseMatPath -ceq $mat -and $saved.Java8Path -ceq $java8) 'spaces, quotes and Japanese characters are read back as they were saved'
    [IO.File]::WriteAllText($savedFile, '{ "Java8Path": " C:\\java\\8 " }', (New-Object Text.UTF8Encoding($true)))
    $saved = Read-ToolPathSettings
    Check ($saved.Java8Path -eq 'C:\java\8' -and $saved.EclipseMatPath -eq '' -and $saved.Problem -eq '') 'a file written by hand may hold one path only'
    foreach ($text in '{ "java8Path": "C:\\java", "eclipseMatPath": "C:\tools\mat" }', '{ "java8Path": "C:\\java", "eclipseMatPath": "C:\new\bin" }', '[]', '"C:\\mat"', '') {
        Set-SavedFile $text
        $saved = Read-ToolPathSettings
        Check ($saved.Problem.Contains($savedFile) -and $saved.EclipseMatPath -eq '' -and $saved.Java8Path -eq '') "reported as unreadable: $text"
    }

    # ----- The dialog -----
    if ($windows) {
        Import-Module (Join-Path $mod 'LauncherDialog.psm1') -Force
        function Use-Dialog([scriptblock]$Test, $Options = $null) {
            $form = New-AnalyzerLauncherForm -ScriptRoot $repo -InitialDirectory $work -InitialOptions $Options
            try {
                $form.ShowInTaskbar = $false
                $form.TopMost = $false
                $form.Opacity = 0
                $form.StartPosition = [System.Windows.Forms.FormStartPosition]::Manual
                $form.Location = New-Object System.Drawing.Point(-32000, -32000)
                $form.Show()
                [System.Windows.Forms.Application]::DoEvents()
                & $Test $form.Tag
            }
            finally {
                $form.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
                $form.Close()
                $form.Tag.ToolTip.Dispose()
                $form.Dispose()
            }
        }

        # The file is still the unreadable one of the last check.
        Use-Dialog {
            param($st)
            Check ($st.ToolPathsHintLabel.Text -match '^⚠.*保存し直して' -and $st.ToolTip.GetToolTip($st.ToolPathsHintLabel).Contains($savedFile) -and
                $st.EclipseMatPathTextBox.Text -eq '') 'the dialog opens with an unreadable file and says so'
            $st.EclipseMatPathTextBox.Text = '"' + $mat + '"'
            $st.Java8PathTextBox.Text = $java8
            $st.SaveToolPathsButton.PerformClick()
            $now = Read-ToolPathSettings
            Check ($now.EclipseMatPath -eq $mat -and $now.Java8Path -eq $java8 -and $st.ToolPathsHintLabel.Text -match '^✓ 保存済み' -and
                $st.StatusLabel.Text.Contains($savedFile)) 'saving writes both paths and replaces the unreadable file'
        }
        Use-Dialog {
            param($st)
            $params = Get-AnalyzerLauncherParameters -Form $st.Form
            Check ($params.EclipseMatPath -eq $mat -and $params.Java8Path -eq $java8 -and $st.ToolPathsHintLabel.Text -match '^✓' -and
                $st.EclipseMatHintLabel.Text -match '^✓' -and $st.Java8HintLabel.Text -match '^✓' -and
                $st.PreviewTextBox.Text.Contains("-EclipseMatPath '$($mat.Replace("'", "''"))' -Java8Path '$java8'")) 'the next dialog starts with the saved paths'

            $st.EclipseMatPathTextBox.Text = ''
            $params = Get-AnalyzerLauncherParameters -Form $st.Form
            Check ($params.EclipseMatPath -eq '' -and $st.PreviewTextBox.Text -match "-EclipseMatPath '' -Java8Path '" -and
                $st.ToolPathsHintLabel.Text -match '変更は今回だけ' -and (Read-ToolPathSettings).EclipseMatPath -eq $mat) 'an emptied field is for this run only, and the command says it as well'
            $st.ResetButton.PerformClick()
            Check ($st.EclipseMatPathTextBox.Text -eq $mat -and $st.Java8PathTextBox.Text -eq $java8) 'reset returns to the saved paths'

            $st.EclipseMatPathTextBox.Text = Join-Path $work 'no such folder'
            $st.SaveToolPathsButton.PerformClick()
            Check ($st.StatusLabel.Text -match '^⚠ Eclipse MAT が見つからない' -and (Read-ToolPathSettings).EclipseMatPath -eq $mat) 'a path without MAT is not saved'

            $env:HEAP_TOOL_PATHS_FILE = $work
            try {
                $st.EclipseMatPathTextBox.Text = $otherMat
                $st.SaveToolPathsButton.PerformClick()
                Check ($st.StatusLabel.Text -match '^⚠ 初期設定を保存できませんでした' -and $st.EclipseMatPathTextBox.Text -eq $otherMat) 'a file that cannot be written is reported'
            } finally { $env:HEAP_TOOL_PATHS_FILE = $savedFile }

            $st.EclipseMatPathTextBox.Text = ''
            $st.SaveToolPathsButton.PerformClick()
            Check ((Read-ToolPathSettings).EclipseMatPath -eq '' -and (Read-ToolPathSettings).Java8Path -eq $java8 -and
                $st.PreviewTextBox.Text -notmatch 'EclipseMatPath') 'saving an empty field removes that path only'
        }
        $null = Save-ToolPathSettings -EclipseMatPath $mat -Java8Path $java8
        Use-Dialog -Options @{ EclipseMatPath = $otherMat; Java8Path = '' } -Test {
            param($st)
            Check ($st.EclipseMatPathTextBox.Text -eq $otherMat -and $st.Java8PathTextBox.Text -eq '') 'arguments, also an empty one, go before the saved paths'
        }
    }

    # ----- Runs that name no path -----
    $dumps = Join-Path $work 'dumps'
    & (Join-Path $repo 'scripts/test/Generate-SampleData.ps1') -SyntheticOnly -OutputDir $dumps 6> $null | Out-Null
    $heaps = @{ BeforeFiles = (Join-Path $dumps '01_before.hprof'); AfterFiles = (Join-Path $dumps '03_after.hprof') }
    $histograms = @{ BeforeFiles = (Join-Path $dumps '01_before_histogram.txt'); AfterFiles = (Join-Path $dumps '03_after_histogram.txt') }
    function Read-Run([string]$Name, [object[]]$Warnings = @()) {
        $xlsx = Join-Path $work "$Name.xlsx"
        $zip = [IO.Compression.ZipFile]::OpenRead($xlsx)
        try {
            $reader = New-Object IO.StreamReader($zip.GetEntry('xl/workbook.xml').Open())
            try { $sheets = @(([xml]$reader.ReadToEnd()).workbook.sheets.sheet | ForEach-Object { $_.name }) } finally { $reader.Dispose() }
        } finally { $zip.Dispose() }
        $json = Get-Content -LiteralPath ([IO.Path]::ChangeExtension($xlsx, '.summary.json')) -Raw -Encoding UTF8 | ConvertFrom-Json
        [PSCustomObject]@{ Json = $json; Sheets = $sheets; Warnings = $Warnings }
    }
    $common = @{ NoDialog = $true; ExcelEngine = 'OpenXml'; NoCharts = $true; ExportJsonSummary = $true }
    function Invoke-Run([string]$Name, [hashtable]$Arguments) {
        $warnings = @(& $cli @common @Arguments -OutputPath (Join-Path $work "$Name.xlsx") 3>&1 6> $null)
        Read-Run $Name $warnings
    }

    $null = Save-ToolPathSettings -EclipseMatPath $mat -Java8Path $java8
    $run = Invoke-Run 'saved' $heaps
    Check ($run.Json.eclipseMat.matInstallPath -eq $mat -and $null -ne $run.Json.java8Jhat) 'MAT and jhat are used without naming them'
    if ($windows) { Check ($run.Json.eclipseMat.hasData -and $run.Sheets -contains '10_Eclipse_MAT分析結果') 'the report has the sheet of MAT' }

    # No warning and no note in the report: nobody asked for MAT or jhat this time.
    $run = Invoke-Run 'histograms' $histograms
    Check ($null -eq $run.Json.eclipseMat -and $null -eq $run.Json.java8Jhat -and $run.Sheets.Count -eq 9 -and $run.Warnings.Count -eq 0 -and
        ($run.Json.analysisNotes -join '') -notmatch 'MAT|jhat') 'saved paths leave a report without heap dumps as it was'

    $config = Join-Path $work 'config.json'
    [IO.File]::WriteAllText($config, (@{ analysis = @{ eclipseMatPath = $otherMat } } | ConvertTo-Json))
    $run = Invoke-Run 'config' ($heaps + @{ ConfigPath = $config; Java8Path = '' })
    Check ($run.Json.eclipseMat.matInstallPath -eq $mat -and $null -eq $run.Json.java8Jhat) 'the saved path goes before the one of the configuration'
    $run = Invoke-Run 'config-only' ($heaps + @{ ConfigPath = $config; EclipseMatPath = ''; Java8Path = '' })
    Check ($run.Json.eclipseMat.matInstallPath -eq $otherMat) 'an empty argument leaves out the saved path, not the configuration'
    $run = Invoke-Run 'argument' ($heaps + @{ EclipseMatPath = $otherMat; Java8Path = '' })
    Check ($run.Json.eclipseMat.matInstallPath -eq $otherMat) 'an argument goes before the saved path'

    if ($windows -and [Environment]::UserInteractive) {
        # A run that starts from the dialog: the real form and what its fields hold, only without its window.
        function global:Get-HiddenDialogResult($InitialOptions, $ScriptRoot, $InitialDirectory) {
            $form = New-AnalyzerLauncherForm @PSBoundParameters
            try { Get-AnalyzerLauncherParameters -Form $form } finally { $form.Dispose() }
        }
        Set-Alias -Name Show-AnalyzerLauncherDialog -Value Get-HiddenDialogResult -Scope Global
        $common.Remove('NoDialog')
        try {
            $run = Invoke-Run 'dialog' ($heaps + @{ Interactive = $true })
            Check ($run.Json.eclipseMat.matInstallPath -eq $mat -and $null -ne $run.Json.java8Jhat) 'a run from the dialog uses the paths that it was opened with'
            $run = Invoke-Run 'dialog-histograms' ($histograms + @{ Interactive = $true })
            Check ($null -eq $run.Json.eclipseMat -and $null -eq $run.Json.java8Jhat -and $run.Warnings.Count -eq 0) 'and leaves them out without heap dumps'
        } finally {
            Remove-Item -LiteralPath Alias:\Show-AnalyzerLauncherDialog, Function:\Get-HiddenDialogResult
            $common.NoDialog = $true
        }
    }

    if ($windows) {
        # An empty argument has to get through cmd.exe and the batch file.
        [IO.File]::WriteAllText((Join-Path $work 'run.cmd'), "@echo off`r`ncall %1 -BeforeFiles dumps\01_before.hprof -AfterFiles dumps\03_after.hprof -EclipseMatPath `"`" -Java8Path `"`" -NoDialog -ExcelEngine OpenXml -NoCharts -ExportJsonSummary -OutputPath batch.xlsx`r`n")
        Push-Location -LiteralPath $work
        try { & cmd.exe /d /c .\run.cmd (Join-Path $repo 'Analyze-HeapDumps.bat') | Out-Null } finally { Pop-Location }
        Check ($LASTEXITCODE -eq 0) 'the batch file runs with empty paths'
        $run = Read-Run 'batch'
        Check ($null -eq $run.Json.eclipseMat -and $null -eq $run.Json.java8Jhat) 'and uses neither MAT nor jhat'
    }

    Set-SavedFile '{ "eclipseMatPath": "C:\tools\mat" }'
    $message = ''
    try { $null = Invoke-Run 'unreadable' $heaps } catch { $message = $_.Exception.Message }
    Check ($message.Contains($savedFile) -and -not [IO.File]::Exists((Join-Path $work 'unreadable.xlsx'))) 'an unreadable file stops the run before the analysis'
    $run = Invoke-Run 'not-needed' ($heaps + @{ EclipseMatPath = ''; Java8Path = '' })
    Check ($null -eq $run.Json.eclipseMat -and $null -eq $run.Json.java8Jhat -and $run.Sheets.Count -eq 9) 'but not a run that names both paths'
}
finally {
    $env:HEAP_TOOL_PATHS_FILE = $previousFile
    Remove-Item -LiteralPath $work -Recurse -Force
}
