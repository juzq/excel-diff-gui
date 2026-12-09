@echo off
setlocal DisableDelayedExpansion
set "result=1"
pushd "%~dp0.." || goto done

set "dotnet=dotnet.exe"
"%dotnet%" --version >nul 2>&1
if "%errorlevel%"=="0" goto build

rem Reuse the SDK from the sibling ConfigSync checkout when available.
set "dotnet=%~dp0..\..\config-sync\.tools\dotnet\dotnet.exe"
if not exist "%dotnet%" goto missing_sdk
"%dotnet%" --version >nul 2>&1
if "%errorlevel%"=="0" goto build

:missing_sdk
>&2 echo The .NET 10 SDK specified by global.json is required. Install it and run this script again.
goto finish

:build
set "staging=tmp\publish-exe-%RANDOM%-%RANDOM%"
mkdir "%staging%" || goto finish
echo Publishing ExcelDiff.exe for Windows x64...
"%dotnet%" publish "src\ExcelDiff.App\ExcelDiff.App.csproj" -c Release -r win-x64 --self-contained true ^
    -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true ^
    -p:EnableCompressionInSingleFile=true -p:DebugType=embedded ^
    --disable-build-servers -m:1 -nr:false -o "%staging%"
if not "%errorlevel%"=="0" (
    >&2 echo Publish failed.
    goto cleanup
)
move /y "%staging%\ExcelDiff.exe" "ExcelDiff.exe" >nul
if not "%errorlevel%"=="0" (
    >&2 echo Could not replace ExcelDiff.exe. Close the application if it is running.
    goto cleanup
)
set "result=0"
echo Built "%CD%\ExcelDiff.exe".

:cleanup
if exist "%staging%\ExcelDiff.exe" del /q "%staging%\ExcelDiff.exe"
rmdir "%staging%" 2>nul
:finish
popd
:done
pause
exit /b %result%
