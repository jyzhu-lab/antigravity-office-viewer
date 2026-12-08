@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion

echo ========================================================
echo   Antigravity Office Viewer v1.3.0 - Windows Installer
echo   Supports: .docx / .doc / .xlsx / .xlsm / .xls / .pptx / .ppt
echo ========================================================
echo.

set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"

if exist "%ROOT%\office-viewer\plugin.json" (
    set "SRC=%ROOT%\office-viewer"
) else if exist "%ROOT%\plugin.json" (
    set "SRC=%ROOT%"
) else (
    echo [Error] plugin.json not found in "%ROOT%" or "%ROOT%\office-viewer".
    echo Please extract the full archive or run this script from the repository root.
    echo.
    pause
    exit /b 1
)

set "DEST=%USERPROFILE%\.gemini\config\plugins\office-viewer"
for %%I in ("%SRC%") do set "SRC_CANON=%%~fI"
for %%I in ("%DEST%") do set "DEST_CANON=%%~fI"
if "%SRC_CANON:~-1%"=="\" set "SRC_CANON=%SRC_CANON:~0,-1%"
if "%DEST_CANON:~-1%"=="\" set "DEST_CANON=%DEST_CANON:~0,-1%"

if /i "%SRC_CANON%"=="%DEST_CANON%" (
    echo [1/3] Plugin is already located at "%DEST%".
    echo       Skipping delete/copy to preserve your in-place installation.
    goto :validate
)

echo [1/3] Installing plugin files to: "%DEST%"
if not exist "%USERPROFILE%\.gemini\config\plugins" (
    mkdir "%USERPROFILE%\.gemini\config\plugins"
)

if exist "%DEST%" (
    echo       Existing installation detected, replacing...
    rmdir /s /q "%DEST%"
)

mkdir "%DEST%"
copy /y "%SRC%\plugin.json" "%DEST%\plugin.json" >nul
copy /y "%SRC%\mcp_config.json" "%DEST%\mcp_config.json" >nul
if exist "%SRC%\README.md" copy /y "%SRC%\README.md" "%DEST%\README.md" >nul
if exist "%SRC%\LICENSE" copy /y "%SRC%\LICENSE" "%DEST%\LICENSE" >nul
xcopy "%SRC%\assets" "%DEST%\assets" /E /I /H /Y /Q >nul
xcopy "%SRC%\server" "%DEST%\server" /E /I /H /Y /Q >nul
xcopy "%SRC%\ui" "%DEST%\ui" /E /I /H /Y /Q >nul

if not exist "%DEST%\server\server.mjs" (
    echo [Error] Installation incomplete: missing server\server.mjs.
    pause
    exit /b 1
)

:validate
echo [2/3] Validating installed plugin...
where agy >nul 2>nul
if %errorlevel%==0 (
    agy plugin validate "%DEST%" --strict
    if errorlevel 1 (
        echo [Warning] agy strict validation reported an issue. See output above.
    )
) else (
    echo       agy CLI not found in PATH; skipped CLI validation (Antigravity App will still load the plugin).
)

echo.
echo [3/3] Installation complete!
echo.
echo Next steps:
echo   1. Launch or return to Antigravity App (the plugin is discovered automatically).
echo   2. If Antigravity was already open, restart the MCP server under Customizations ^> Installed ^> Office Viewer, or reopen Antigravity.
echo   3. Click any .docx / .doc / .xlsx / .xlsm / .xls / .pptx / .ppt file to preview it in the side panel.
echo   4. To uninstall: remove it in Antigravity Customizations or delete "%DEST%".
echo.
pause
endlocal
