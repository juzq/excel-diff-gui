@echo off
setlocal DisableDelayedExpansion
if "%~1"=="" goto usage
if "%~2"=="" goto usage
if not "%~3"=="" goto usage
set "app=%~dp0release\ExcelDiff.exe"
if not exist "%app%" set "app=%~dp0ExcelDiff.exe"
if not exist "%app%" (
    >&2 echo ExcelDiff.exe was not found. Publish or place the release beside this script.
    exit /b 2
)
start "" /wait "%app%" diff --left "%~1" --right "%~2"
exit /b %errorlevel%

:usage
>&2 echo Usage: excel_diff.bat "left.xlsx" "right.xlsx"
exit /b 2
