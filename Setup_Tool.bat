@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
    echo Install Python 3.10 or newer from python.org, then run this setup again.
    pause
    exit /b 1
)
py -3 -m venv .venv
if errorlevel 1 goto failed
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto failed
echo.
echo Setup complete. Open Fusion_Siting_Tool.xlsm in desktop Excel.
echo Enable this workbook's macros, enter your inputs and click Refresh results.
pause
exit /b 0
:failed
echo Setup failed. Review the message above and try again.
pause
exit /b 1
