@echo off
setlocal
cd /d "%~dp0.."
set "CSC=C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
set "FW=C:\Windows\Microsoft.NET\Framework64\v4.0.30319"
set "WPF=%FW%\WPF"
set "BIN=%CD%\ExcelMerge.GUI\bin\Debug"
if not exist "%BIN%\ExcelMerge.dll" (
  echo [ERROR] Run build.cmd first.
  exit /b 1
)
"%CSC%" /nologo /t:exe /out:"%BIN%\ReadProfileProbe.exe" "%CD%\tests\probes\ReadProfileProbe.cs" /r:"%BIN%\ExcelMerge.GUI.exe" /r:"%BIN%\ExcelMerge.dll" /r:"%BIN%\FastWpfGrid.dll" /r:"%BIN%\NetDiff.dll" /r:"%BIN%\NPOI.dll" /r:"%BIN%\NPOI.OOXML.dll" /r:"%BIN%\NPOI.OpenXml4Net.dll" /r:"%BIN%\NPOI.OpenXmlFormats.dll" /r:"%BIN%\ICSharpCode.SharpZipLib.dll" /r:"%BIN%\ExcelDataReader.dll" /r:"%BIN%\SKCore.dll" /r:"%BIN%\Microsoft.Practices.Unity.dll" /r:"%FW%\System.Xaml.dll" /r:"%WPF%\PresentationFramework.dll" /r:"%WPF%\PresentationCore.dll" /r:"%WPF%\WindowsBase.dll" /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll
if errorlevel 1 exit /b 1
"%BIN%\ReadProfileProbe.exe" %*
