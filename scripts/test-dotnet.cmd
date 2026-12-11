@echo off
setlocal

echo.
echo ========================================
echo  Add-on Manager Tests
echo ========================================
echo.

dotnet test "%~dp0..\source\addonManager.sln" -v normal

echo.
if errorlevel 1 (
    echo Tests FAILED
) else (
    echo Tests PASSED
)
echo.

if not "%1"=="/nopause" pause
