@echo off
setlocal EnableExtensions
rem AcadHost merged-plugin smoke: build first, then run this file.
rem Usage: run.cmd [path-to-a-dwg]
rem   NETLOAD must use the DLL in its OWN output dir: System.Memory / System.Buffers live there.
rem   Loading AcadHost.dll from xUnitHost\bin will fail silently (no log, unknown commands).
rem   /i is mandatory; /s only accepts an ABSOLUTE path.
rem   _.quit _y means DISCARD in accoreconsole (opposite of full acad.exe).
set "ACAD_DIR=C:\Program Files\Autodesk\AutoCAD 2020"
set "EXE=%ACAD_DIR%\accoreconsole.exe"
for %%I in ("%~dp0..") do set "ROOT=%%~fI"
set "DLL=%ROOT%\bin\Debug\netstandard2.0\AcadHost.dll"
rem Console.Out goes to accoreconsole's own accc*.tmp; plugin writes a separate readable log.
set "LOG=%TEMP%\AcadHost.log"
set "ACADMGDHOST_LOG=%LOG%"
if exist "%LOG%" del /q "%LOG%"
rem Default seed lives under Program Files (read-only) -> copy to TEMP, never touch the original.
set "SEED=%~1"
if not defined SEED (
  set "SEED=%TEMP%\AcadHost-seed.dwg"
  copy /y "%ACAD_DIR%\Express\brkline.dwg" "%TEMP%\AcadHost-seed.dwg" >nul
)
set "SCR=%TEMP%\AcadHost-netload.scr"
set "DLLPOSIX=%DLL:\=/%"

if not exist "%DLL%" echo [AcadHost] build first: dotnet build xUnitHost.slnx & exit /b 2
if not exist "%EXE%" echo [AcadHost] accoreconsole.exe not found: %EXE% & exit /b 2
if not exist "%SEED%" echo [AcadHost] seed DWG not found: %SEED% & exit /b 2

>  "%SCR%" echo (setvar "secureload" 0)
>> "%SCR%" echo (setvar "filedia" 0)
>> "%SCR%" echo (command "_.netload" "%DLLPOSIX%")
>> "%SCR%" echo XH_HELLO
>> "%SCR%" echo XH_DB
>> "%SCR%" echo XH_XD_DUMP
>> "%SCR%" echo _.quit _y

echo [AcadHost] script = %SCR%
type "%SCR%"
echo.
"%EXE%" /i "%SEED%" /s "%SCR%"
set "RC=%ERRORLEVEL%"
echo [AcadHost] accoreconsole exit = %RC%
echo [AcadHost] log = %LOG%
if exist "%LOG%" type "%LOG%"
exit /b %RC%
