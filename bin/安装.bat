@echo off
setlocal DisableDelayedExpansion
set "app=%~dp0release\ExcelDiff.exe"
if not exist "%app%" set "app=%~dp0ExcelDiff.exe"
if not exist "%app%" (
    >&2 echo ExcelDiff.exe was not found. Keep the complete release directory next to this script.
    pause
    exit /b 2
)
echo.
echo In TortoiseSVN Settings, open External Programs and Advanced.
echo Add the .xlsx extension under Diff Viewer and Merge Tool, respectively:
echo.
echo Diff Viewer
echo "%app%" diff --left %%base --right %%mine
echo.
echo Merge Tool
echo "%app%" merge --base %%base --mine %%mine --theirs %%theirs --output %%merged
echo.
where TortoiseProc.exe >nul 2>&1
if not errorlevel 1 start "" TortoiseProc.exe /command:settings
pause
exit /b 0
