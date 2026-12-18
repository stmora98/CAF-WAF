@echo off
setlocal

title Azure WAF/CAF Workshop
cd /d "%~dp0"

where pwsh.exe >nul 2>&1
if errorlevel 1 (
    powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0powershell\Workshop.Preflight.ps1" -ShowMissingPowerShell
    exit /b 1
)

pwsh.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0powershell\Launch-AzureWorkshop.ps1" %*
set "EXIT_CODE=%ERRORLEVEL%"

echo.
if not "%EXIT_CODE%"=="0" (
    echo The workshop ended with exit code %EXIT_CODE%.
) else (
    echo The workshop finished. Review the assessment summary above for warnings and missing data.
    if exist "%~dp0AzureWorkshop\07_Dashboard\WAF_Dashboard.html" (
        echo Opening the consolidated dashboard...
        start "" "%~dp0AzureWorkshop\07_Dashboard\WAF_Dashboard.html"
    )
)

echo.
echo Press any key to close this window.
pause >nul
exit /b %EXIT_CODE%