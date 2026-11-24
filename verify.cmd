@echo off
setlocal
cd /d "%~dp0"

rem Headless regression check for the diff-apply core logic.
rem Probe sources and fixtures live under tests\ so a fresh clone can run this.
set "CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
set "BIN=%CD%\ExcelMerge.GUI\bin\Debug"
set "PROBES=%CD%\tests\probes"
set "FIXTURES=%CD%\tests\fixtures"

if not exist "%BIN%\ExcelMerge.dll" (
  echo [ERROR] Run build.cmd first.
  exit /b 1
)

if not exist "%PROBES%\ApplyVerify.cs" (
  echo [ERROR] Missing tests\probes\ApplyVerify.cs
  exit /b 1
)

echo [1/2] Compile verifier ...
"%CSC%" /nologo /out:%BIN%\apply_verify.exe /reference:%BIN%\ExcelMerge.dll /reference:%BIN%\NPOI.dll /reference:%BIN%\NPOI.OOXML.dll /reference:%BIN%\NPOI.OpenXml4Net.dll /reference:%BIN%\NPOI.OpenXmlFormats.dll "%PROBES%\ApplyVerify.cs"
if errorlevel 1 exit /b 1

rem ApplyVerify writes scratch files next to its input, so run it in a temp copy.
set "WORK=%TEMP%\em_verify_%RANDOM%%RANDOM%"
mkdir "%WORK%" >nul 2>nul
xcopy /y /q "%FIXTURES%\*.csv" "%WORK%\" >nul
if errorlevel 1 (
  echo [ERROR] Missing CSV fixtures under tests\fixtures
  rmdir /s /q "%WORK%" >nul 2>nul
  exit /b 1
)

echo [2/2] Run verifier ...
"%BIN%\apply_verify.exe" "%WORK%"
set "RC=%ERRORLEVEL%"

rmdir /s /q "%WORK%" >nul 2>nul
exit /b %RC%
