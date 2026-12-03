@echo off
setlocal
cd /d "%~dp0"

set "CONFIG=Debug"
set "BUILD_TARGET=Build"
if /I "%~1"=="rebuild" set "BUILD_TARGET=Rebuild"

set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\18\BuildTools\MSBuild\Current\Bin\MSBuild.exe"
if not exist "%MSBUILD%" set "MSBUILD=C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\MSBuild\Current\Bin\MSBuild.exe"

echo ============================================================
echo  ExcelMerge build
echo  Target: %BUILD_TARGET%    Configuration: %CONFIG%
echo ============================================================

if not exist "%MSBUILD%" (
  echo [ERROR] MSBuild not found. Update the MSBUILD path at the top of build.cmd.
  echo.
  pause
  exit /b 1
)

rem ---- A running ExcelMerge.GUI.exe locks the exe/dll under bin\Debug ----
tasklist /FI "IMAGENAME eq ExcelMerge.GUI.exe" 2>nul | findstr /I /C:"ExcelMerge.GUI.exe" >nul
if not errorlevel 1 (
  echo.
  echo [ERROR] ExcelMerge.GUI.exe is running; build outputs are locked.
  echo         Close the application and run build.cmd again.
  echo.
  pause
  exit /b 1
)

set "NU=%CD%\.nuget\nuget.exe"

if not exist "%NU%" (
  echo [setup] Downloading nuget.exe ...
  powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; $url='https://dist.nuget.org/win-x86-commandline/v8.0.0/nuget.exe'; $out='%NU%'; $expected='D4DDB222CB8FCA8200B59E82286C0CBA9C29B4FCE6F9835FDFA54E67C9483D07'; (New-Object Net.WebClient).DownloadFile($url,$out); $actual=(Get-FileHash -Algorithm SHA256 $out).Hash.ToUpperInvariant(); if($actual -ne $expected){ Remove-Item $out -Force; throw 'nuget.exe SHA256 mismatch' }"
  if not exist "%NU%" (
    echo [ERROR] Failed to download nuget.exe.
    echo         Download it manually and save it to: .nuget\nuget.exe
    echo         https://dist.nuget.org/win-x86-commandline/v8.0.0/nuget.exe
    pause
    exit /b 1
  )
)

echo [1/4] Preparing .NET Framework reference assemblies ...
"%NU%" install Microsoft.NETFramework.ReferenceAssemblies.net452 -Version 1.0.3 -OutputDirectory packages >nul
"%NU%" install Microsoft.NETFramework.ReferenceAssemblies.net45  -Version 1.0.3 -OutputDirectory packages >nul
"%NU%" install Microsoft.NETFramework.ReferenceAssemblies.net40  -Version 1.0.3 -OutputDirectory packages >nul
if errorlevel 1 (
  echo [ERROR] Failed to prepare reference assemblies.
  pause
  exit /b 1
)

echo [2/4] Restoring NuGet packages ...
"%NU%" restore ExcelMerge.sln -ConfigFile .nuget\NuGet.Config >nul || (
  echo [ERROR] NuGet restore failed.
  pause
  exit /b 1
)

set "LOG=%CD%\build.log"
echo [3/4] Building ExcelMerge.GUI %CONFIG% ...
echo       Log: %LOG%
"%MSBUILD%" ExcelMerge.GUI\ExcelMerge.GUI.csproj /t:%BUILD_TARGET% /p:Configuration=%CONFIG% /m /v:m > "%LOG%" 2>&1
set "MSBUILD_EXIT=%ERRORLEVEL%"

if not "%MSBUILD_EXIT%"=="0" (
  echo.
  echo [ERROR] Build failed with exit code %MSBUILD_EXIT%.
  echo         Opening log: %LOG%
  echo.
  start "" notepad "%LOG%"
  pause
  exit /b %MSBUILD_EXIT%
)

echo [4/4] Build finished
for %%F in ("ExcelMerge.GUI\bin\%CONFIG%\ExcelMerge.GUI.exe") do echo   exe : %%~fF
for %%F in ("ExcelMerge.GUI\bin\%CONFIG%\ExcelMerge.GUI.exe") do echo   time: %%~tF
echo   log : %LOG%

if /I "%BUILD_TARGET%"=="Build" (
  echo.
  echo   Note: this is an incremental build. If no source changed, the exe
  echo         timestamp will not change; that does not mean the build failed.
  echo         To force a full rebuild, run: build.cmd rebuild
)

echo.
echo Build finished. Press any key to close this window...
pause >nul
exit /b 0
