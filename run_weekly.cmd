@echo off
REM ---------------------------------------------------------------------------
REM  The weekly reconciliation run. A weekly scheduled task calls this file, e.g.
REM      run_weekly.cmd --region MX
REM  It downloads the MercadoLibre Conciliacion reports of the last closed week
REM  and of the month to date, then builds the reconciliation workbooks.
REM  Arguments are passed through (see run_weekly.py).
REM
REM  The window's tab (the 5th one) starts the same run and can register the task.
REM
REM  Log: logs\runs\DATE_TIME_ENTRANCE.log, shown live in the window.
REM  Exit codes: 0 ok / 1 needs attention / 2 Ziniao client / 3 allowlist /
REM              4 config or dates / 5 another run holds the lock / 6 stopped
REM  ASCII on purpose (see launcher\README.txt).
REM ---------------------------------------------------------------------------
chcp 65001 >nul 2>&1
cd /d "%~dp0"
set "PYTHONIOENCODING=utf-8"
if not exist ".venv\Scripts\python.exe" (
  echo .venv not found - run bootstrap first
  exit /b 4
)
".venv\Scripts\python.exe" -u run_weekly.py %*
exit /b %ERRORLEVEL%
