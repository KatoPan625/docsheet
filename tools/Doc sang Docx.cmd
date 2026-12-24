@echo off
setlocal DisableDelayedExpansion
chcp 65001 >nul
set "WSP_SCRIPT=%~dp0word-sang-pdf.ps1"
if not exist "%WSP_SCRIPT%" (
    echo ERROR: word-sang-pdf.ps1 not found.
    echo.
    pause
    exit /b 1
)
set "WSP_ARGC=1"
set "WSP_ARG_1=-Docx"
:collect
if "%~1"=="" goto run
set /a WSP_ARGC+=1
set "WSP_ARG_%WSP_ARGC%=%~1"
shift
goto collect
:run
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%WSP_SCRIPT%"
set "WSP_EXIT=%ERRORLEVEL%"
echo.
pause
exit /b %WSP_EXIT%
