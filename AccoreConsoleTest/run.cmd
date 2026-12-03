@echo off
setlocal EnableExtensions
rem AccoreConsole plugin smoke: build first, then run this file.
rem Usage: run.cmd [path-to-a-dwg]
rem   NETLOAD must use the DLL in the PLUGIN's own output dir (..\AccoreConsole\bin\Debug\netstandard2.0):
rem   System.Memory / System.Buffers live there. Loading from a test project's bin fails silently
rem   (no log, unknown commands).
rem   /i is mandatory; /s only accepts an ABSOLUTE path.
rem   _.quit _y means DISCARD in accoreconsole (opposite of full acad.exe).
set "ACAD_DIR=C:\Program Files\Autodesk\AutoCAD 2020"
set "EXE=%ACAD_DIR%\accoreconsole.exe"
for %%I in ("%~dp0..") do set "ROOT=%%~fI"
set "DLL=%ROOT%\AccoreConsole\bin\Debug\netstandard2.0\AccoreConsole.dll"
rem Console.Out goes to accoreconsole's own accc*.tmp; plugin writes a separate readable log.
set "LOG=%TEMP%\AccoreConsole.log"
set "ACADMGDHOST_LOG=%LOG%"
if exist "%LOG%" del /q "%LOG%"
rem Default seed lives under Program Files (read-only) -> copy to TEMP, never touch the original.
set "SEED=%~1"
if not defined SEED (
  set "SEED=%TEMP%\AccoreConsole-seed.dwg"
  copy /y "%ACAD_DIR%\Express\brkline.dwg" "%TEMP%\AccoreConsole-seed.dwg" >nul
)
set "SCR=%TEMP%\AccoreConsole-netload.scr"
set "DLLPOSIX=%DLL:\=/%"

if not exist "%DLL%" echo [AccoreConsole] build first: dotnet build xUnitHost.slnx & exit /b 2
if not exist "%EXE%" echo [AccoreConsole] accoreconsole.exe not found: %EXE% & exit /b 2
if not exist "%SEED%" echo [AccoreConsole] seed DWG not found: %SEED% & exit /b 2

>  "%SCR%" echo (setvar "secureload" 0)
>> "%SCR%" echo (setvar "filedia" 0)
>> "%SCR%" echo (command "_.netload" "%DLLPOSIX%")
>> "%SCR%" echo XH_HELLO
>> "%SCR%" echo XH_DB
>> "%SCR%" echo XH_XD_DUMP
>> "%SCR%" echo _.quit _y

echo [AccoreConsole] script = %SCR%
type "%SCR%"
echo.
"%EXE%" /i "%SEED%" /s "%SCR%"
set "RC=%ERRORLEVEL%"
echo [AccoreConsole] accoreconsole exit = %RC%
echo [AccoreConsole] log = %LOG%
rem plugin log is UTF-8 with BOM -> switch console codepage so Chinese shows correctly
if exist "%LOG%" (chcp 65001 >nul & type "%LOG%")
exit /b %RC%
