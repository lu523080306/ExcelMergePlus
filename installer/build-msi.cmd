@echo off
setlocal
cd /d "%~dp0.."
set "ROOT=%CD%"

rem Build the MSI with WiX 3.11 (restored under tools\WiX.3.11.2).
rem Usage: installer\build-msi.cmd
set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
if not exist "%MSBUILD%" set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
set "WIX=%ROOT%\tools\WiX.3.11.2\tools"
set "REL=%ROOT%\ExcelMerge.GUI\bin\Release"
set "OBJ=%ROOT%\Build\Msi"
set "STAGE=%OBJ%\files"

if not exist "%WIX%\candle.exe" (
  echo [ERROR] WiX not found. Run:
  echo   .nuget\nuget.exe install WiX -Version 3.11.2 -OutputDirectory tools -Source https://api.nuget.org/v3/index.json
  exit /b 1
)
if not exist "%MSBUILD%" (
  echo [ERROR] MSBuild not found.
  exit /b 1
)

echo [1/4] Build Release ...
"%MSBUILD%" ExcelMerge.GUI\ExcelMerge.GUI.csproj /nologo /t:Rebuild /p:Configuration=Release /m /v:minimal
if errorlevel 1 exit /b 1

echo [2/4] Stage files ...
if exist "%OBJ%" rmdir /s /q "%OBJ%" >nul 2>nul
mkdir "%OBJ%" >nul 2>nul
robocopy "%REL%" "%STAGE%" /MIR /XF *.pdb /NFL /NDL /NJH /NJS /NP >nul
if errorlevel 8 (
  echo [ERROR] robocopy failed.
  exit /b 1
)
copy /y "%ROOT%\LICENSE" "%STAGE%\LICENSE.txt" >nul
copy /y "%ROOT%\THIRD-PARTY-NOTICES.txt" "%STAGE%\THIRD-PARTY-NOTICES.txt" >nul
if errorlevel 1 (
  echo [ERROR] Failed to stage license files.
  exit /b 1
)

echo [3/4] Harvest and compile ...
"%WIX%\heat.exe" dir "%STAGE%" -nologo -cg AppFiles -dr INSTALLDIR -gg -scom -sreg -srd -sfrag -var var.SourceDir -out "%OBJ%\AppFiles.wxs"
if errorlevel 1 exit /b 1

pushd "%OBJ%"
"%WIX%\candle.exe" -nologo -arch x86 -ext WixUIExtension -dSourceDir="%STAGE%" "%ROOT%\installer\Product.wxs" "%OBJ%\AppFiles.wxs"
set "CANDLE_RC=%ERRORLEVEL%"
popd
if not "%CANDLE_RC%"=="0" exit /b 1

echo [4/4] Link MSI ...
if not exist "%ROOT%\Build\Release" mkdir "%ROOT%\Build\Release" >nul 2>nul
"%WIX%\light.exe" -nologo -ext WixUIExtension -cultures:en-us -out "%ROOT%\Build\Release\ExcelMergeSetup.msi" "%OBJ%\Product.wixobj" "%OBJ%\AppFiles.wixobj"
if errorlevel 1 exit /b 1

echo.
echo [OK] %ROOT%\Build\Release\ExcelMergeSetup.msi
exit /b 0
