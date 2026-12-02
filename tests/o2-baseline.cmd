@echo off
setlocal
cd /d "%~dp0.."

rem O2 phase-0 baseline: read-only measurement + behavior snapshots.
rem Does not modify any product code. Requires a prior build.cmd.
rem Usage: tests\o2-baseline.cmd [NpcDir] [SheetName]
rem   NpcDir  defaults to %CD%\.smoketest
rem   SheetName defaults to NpcTagEnemy
rem Output goes to tests\baseline\ (o2-dense-model.txt, o2-snapshot-*.txt).

set "CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
set "FW=C:\Windows\Microsoft.NET\Framework64\v4.0.30319"
set "WPF=%FW%\WPF"
set "BIN=%CD%\ExcelMerge.GUI\bin\Debug"
set "PROBES=%CD%\tests\probes"
set "FIX=%CD%\tests\fixtures"
set "OUT=%CD%\tests\baseline"

set "NPC=%~1"
if "%NPC%"=="" set "NPC=%CD%\.smoketest"
set "NPC_SHEET=%~2"
if "%NPC_SHEET%"=="" set "NPC_SHEET=NpcTagEnemy"

if not exist "%BIN%\ExcelMerge.dll" (
  echo [ERROR] Run build.cmd first.
  exit /b 1
)

if not exist "%OUT%" mkdir "%OUT%"

echo [1/4] Compile DenseModelProbe ...
set "REFS=/r:"%BIN%\ExcelMerge.GUI.exe" /r:"%BIN%\ExcelMerge.dll" /r:"%BIN%\FastWpfGrid.dll" /r:"%BIN%\NetDiff.dll" /r:"%BIN%\NPOI.dll" /r:"%BIN%\NPOI.OOXML.dll" /r:"%BIN%\NPOI.OpenXml4Net.dll" /r:"%BIN%\NPOI.OpenXmlFormats.dll" /r:"%BIN%\ICSharpCode.SharpZipLib.dll" /r:"%BIN%\ExcelDataReader.dll" /r:"%BIN%\SKCore.dll" /r:"%BIN%\Microsoft.Practices.Unity.dll" /r:"%FW%\System.Xaml.dll" /r:"%WPF%\PresentationFramework.dll" /r:"%WPF%\PresentationCore.dll" /r:"%WPF%\WindowsBase.dll" /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll"
"%CSC%" /nologo /t:exe /out:"%BIN%\DenseModelProbe.exe" "%PROBES%\DenseModelProbe.cs" %REFS%
if errorlevel 1 exit /b 1

echo [2/4] Measure dense model ...
if exist "%NPC%\NpcL.xlsx" if exist "%NPC%\NpcR.xlsx" (
  "%BIN%\DenseModelProbe.exe" model "%NPC%\NpcL.xlsx" "%NPC%\NpcR.xlsx" "%NPC_SHEET%" > "%OUT%\o2-dense-model.txt"
  if errorlevel 1 exit /b 1
  echo       wrote %OUT%\o2-dense-model.txt
) else (
  echo [SKIP] %NPC%\NpcL.xlsx or NpcR.xlsx not found; model baseline not recorded.
)

echo [3/4] Write fixture snapshots ...
"%BIN%\DenseModelProbe.exe" fixtures "%OUT%" "%FIX%"
if errorlevel 1 exit /b 1

echo [4/4] Validate explicit column layout ...
"%BIN%\DenseModelProbe.exe" validate-layout "%FIX%"
if errorlevel 1 exit /b 1

echo [OK] O2 baseline written to %OUT%
exit /b 0
