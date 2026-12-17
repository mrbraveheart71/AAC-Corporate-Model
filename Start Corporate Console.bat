@echo off
rem Starts the AAC Corporate Model console (localhost only). The Excel model is never written. Close this window to stop it.
cd /d "%~dp0"
where python >nul 2>nul && (python scripts\corp_console.py %*) || (py scripts\corp_console.py %*)
pause
