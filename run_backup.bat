@echo off
chcp 65001 >nul
REM ===== Backup =====
cd /d "D:\backup"
if not exist "D:\backup" exit /b 9001

set PYEXE=D:\Program Files\Python312\python.exe
if not exist "%PYEXE%" exit /b 9002

set XLSX=D:\backup\resource.xlsx
set LOGDIR=D:\backup\logs
if not exist "%LOGDIR%" mkdir "%LOGDIR%"

for /f %%i in ('powershell -NoProfile -Command "Get-Date -Format yyyyMMdd_HHmm"') do set STAMP=%%i

echo ===== START %DATE% %TIME% ===== >> "%LOGDIR%\backup_%STAMP%.log"
"%PYEXE%" "D:\backup\net_backup.py" --threads 5 --delay 1 --outdir "D:\backup" "%XLSX%" >> "%LOGDIR%\backup_%STAMP%.log" 2>&1
set RC=%ERRORLEVEL%
echo ExitCode=%RC% >> "%LOGDIR%\backup_%STAMP%.log"
echo ===== END ===== >> "%LOGDIR%\backup_%STAMP%.log"

REM forfiles /p "%LOGDIR%" /m *.log /d -30 /c "cmd /c del @path" >nul 2>&1

exit /b 0