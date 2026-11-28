@echo off
setlocal EnableExtensions
rem Offline DWG probe: accoreconsole reads a COPY of the drawing, never the original.
rem Usage: dwg-probe.cmd [path-to-a-dwg]
rem   Target: %~1 or XUNITHOST_DWG (required; no built-in customer drawing).
rem   Console: XUNITHOST_ACCORECONSOLE (defaults to AutoCAD 2020 accoreconsole.exe)
rem   Output: %TEMP%\AccoreConsole-dwgprobe\report.txt (plus .lsp/.scr/stdout/stderr)
set "ROOT=%~dp0"
set "EXE=%ROOT%bin\Debug\net10.0\AccoreConsole.exe"
if not exist "%EXE%" echo [dwg-probe] build first: dotnet build xUnitHost.slnx & exit /b 2
if "%~1" NEQ "" set "XUNITHOST_DWG=%~1"
set "XUNITHOST_RUN_FACTS=1"
"%EXE%" -method "*DwgProbeTest*" -noColor -showLiveOutput
exit /b %ERRORLEVEL%
