@echo off
setlocal EnableExtensions

set "SCRIPT_DIR=%~dp0"
set "SCRIPT_PATH=%SCRIPT_DIR%Analyze-HeapDumps.ps1"

if exist "%SCRIPT_PATH%" goto :script_found
echo [ERROR] Script not found: "%SCRIPT_PATH%"
if not "%HEAP_TOOL_NO_PAUSE%"=="1" pause
exit /b 1
:script_found

rem Always prefer 64-bit Windows PowerShell 5.1 (required for large HPROF analysis)
set "PS_EXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if exist "%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe" set "PS_EXE=%SystemRoot%\Sysnative\WindowsPowerShell\v1.0\powershell.exe"

set "FIRST_ARG=%~1"
if not defined FIRST_ARG goto :launch_interactive
if "%FIRST_ARG:~0,1%"=="-" goto :launch_cli

rem Drag-and-drop convenience: a single folder/ZIP/JSON/dump file opens the dialog pre-filled
set "SECOND_ARG=%~2"
if defined SECOND_ARG goto :launch_cli

set "DROP_PATH=%~1"
if not "%DROP_PATH:~-1%"=="\" goto :after_strip_slash
if "%DROP_PATH:~-2,1%"==":" goto :append_dot_root
set "DROP_PATH=%DROP_PATH:~0,-1%"
goto :after_strip_slash
:append_dot_root
set "DROP_PATH=%DROP_PATH%."
:after_strip_slash

if exist "%DROP_PATH%\" goto :drop_folder
if /i "%~x1"==".zip" goto :drop_zip
if /i "%~x1"==".json" goto :drop_manifest
if /i "%~x1"==".hprof" goto :drop_before
if /i "%~x1"==".gz" goto :drop_before
if /i "%~x1"==".txt" goto :drop_before
if /i "%~x1"==".histo" goto :drop_before
if /i "%~x1"==".log" goto :drop_before
goto :launch_cli

:drop_folder
call :set_wait_flag
"%PS_EXE%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT_PATH%" -Interactive -InputDir "%DROP_PATH%"
exit /b %ERRORLEVEL%

:drop_zip
call :set_wait_flag
"%PS_EXE%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT_PATH%" -Interactive -ZipPath "%DROP_PATH%"
exit /b %ERRORLEVEL%

:drop_manifest
call :set_wait_flag
"%PS_EXE%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT_PATH%" -Interactive -ManifestPath "%DROP_PATH%"
exit /b %ERRORLEVEL%

:drop_before
call :set_wait_flag
"%PS_EXE%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT_PATH%" -Interactive -BeforeFiles "%DROP_PATH%"
exit /b %ERRORLEVEL%

:launch_interactive
call :set_wait_flag
"%PS_EXE%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT_PATH%" -Interactive
exit /b %ERRORLEVEL%

:launch_cli
"%PS_EXE%" -NoProfile -STA -ExecutionPolicy Bypass -File "%SCRIPT_PATH%" %*
exit /b %ERRORLEVEL%

:set_wait_flag
if not "%HEAP_TOOL_NO_PAUSE%"=="1" set "HEAP_TOOL_WAIT_ON_EXIT=1"
exit /b 0
