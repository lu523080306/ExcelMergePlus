@echo off
setlocal
cd /d "%~dp0.."

rem Headless regression entry: build and run every probe under tests\probes.
rem Requires a prior build.cmd.
set "CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
set "FW=C:\Windows\Microsoft.NET\Framework64\v4.0.30319"
set "WPF=%FW%\WPF"
set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
if not exist "%MSBUILD%" set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\MSBuild.exe"

set "BIN=%CD%\ExcelMerge.GUI\bin\Debug"
set "PROBES=%CD%\tests\probes"
set "FIX=%CD%\tests\fixtures"

if not exist "%BIN%\ExcelMerge.dll" (
  echo [ERROR] Run build.cmd first.
  exit /b 1
)

echo ============================================================
echo  [1/4] Apply / write-back regression
echo ============================================================
call "%CD%\verify.cmd"
if errorlevel 1 exit /b 1

echo ============================================================
echo  [2/4] Compile probes
echo ============================================================
set "REFS=/r:"%BIN%\ExcelMerge.GUI.exe" /r:"%BIN%\ExcelMerge.dll" /r:"%BIN%\FastWpfGrid.dll" /r:"%BIN%\NetDiff.dll" /r:"%BIN%\NPOI.dll" /r:"%BIN%\NPOI.OOXML.dll" /r:"%BIN%\NPOI.OpenXml4Net.dll" /r:"%BIN%\NPOI.OpenXmlFormats.dll" /r:"%BIN%\ICSharpCode.SharpZipLib.dll" /r:"%BIN%\ExcelDataReader.dll" /r:"%BIN%\SKCore.dll" /r:"%BIN%\Microsoft.Practices.Unity.dll" /r:"%FW%\System.Xaml.dll" /r:"%WPF%\PresentationFramework.dll" /r:"%WPF%\PresentationCore.dll" /r:"%WPF%\WindowsBase.dll" /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll"

for %%P in (
  MergeSessionProbe
  MergeBlockProbe
  FormulaProbe
  EqualityProbe
  SummaryProbe
  SheetCacheProbe
  SaveBackupProbe
  MiniMapProbe
  OverlayProbe
  ReaderEquivalenceProbe
  MySaveProbe
  MirrorAttributeProbe
  SheetReuseProbe
  XlsxDirectWriteProbe
  CreateRowProbe
  CompareOptionsProbe
  StructureXmlProbe
  SearchProbe
  SparseReadProbe
  SheetSwitchLeakProbe
) do (
  "%CSC%" /nologo /t:exe /out:"%BIN%\%%P.exe" "%PROBES%\%%P.cs" %REFS% >nul
  if errorlevel 1 (
    echo [ERROR] Compile failed: %%P
    exit /b 1
  )
)

if not exist "%MSBUILD%" (
  echo [ERROR] MSBuild not found; cannot build selection_sync_probe.
  exit /b 1
)
"%MSBUILD%" "%PROBES%\selection_sync_probe.csproj" /nologo /t:Build /p:Configuration=Debug /v:minimal >nul
if errorlevel 1 (
  echo [ERROR] Compile failed: selection_sync_probe
  exit /b 1
)

echo ============================================================
echo  [3/4] Run probes
echo ============================================================
set "RC=0"

for %%P in (
  MergeSessionProbe
  MergeBlockProbe
  FormulaProbe
  EqualityProbe
  SummaryProbe
  SheetCacheProbe
  SaveBackupProbe
  MiniMapProbe
  OverlayProbe
  XlsxDirectWriteProbe
  CompareOptionsProbe
  StructureXmlProbe
) do (
  echo --- %%P ---
  "%BIN%\%%P.exe"
  if errorlevel 1 set "RC=1"
)

echo --- ReaderEquivalenceProbe ---
"%BIN%\ReaderEquivalenceProbe.exe" "%FIX%\probe_myL.xlsx" "%FIX%\probe_myR.xlsx" "%FIX%\axis_col.xlsx" "%FIX%\date_src.xlsx"
if errorlevel 1 set "RC=1"

echo --- MySaveProbe ---
"%BIN%\MySaveProbe.exe" "%FIX%\probe_myL.xlsx" "%FIX%\probe_myR.xlsx"
if errorlevel 1 set "RC=1"

echo --- MirrorAttributeProbe ---
"%BIN%\MirrorAttributeProbe.exe" "%FIX%\probe_myL.xlsx" "%FIX%\probe_myR.xlsx"
if errorlevel 1 set "RC=1"

echo --- SheetReuseProbe ---
"%BIN%\SheetReuseProbe.exe" "%FIX%\axis_col.xlsx" "%FIX%\axis_col_E.xlsx"
if errorlevel 1 set "RC=1"

echo --- selection_sync_probe ---
"%BIN%\selection_sync_probe.exe"
if errorlevel 1 set "RC=1"

echo --- SearchProbe (sparse equal-cell search) ---
"%BIN%\SearchProbe.exe" "%FIX%"
if errorlevel 1 set "RC=1"

echo --- SparseReadProbe (empty cells + string pool) ---
"%BIN%\SparseReadProbe.exe"
if errorlevel 1 set "RC=1"

echo --- SheetSwitchLeakProbe (model detach / sheet switch) ---
"%BIN%\SheetSwitchLeakProbe.exe"
if errorlevel 1 set "RC=1"

echo --- CreateRowProbe (48k rows, threshold 500ms) ---
"%BIN%\CreateRowProbe.exe" 48000 500
if errorlevel 1 set "RC=1"

echo ============================================================
echo  [4/4] Result
echo ============================================================
if not "%RC%"=="0" (
  echo [FAIL] Some probes failed.
  exit /b 1
)

echo [OK] ALL PROBES PASS
exit /b 0
