@echo off
setlocal
cd /d "%~dp0" || exit /b 1
python -X utf8 release.py publish
set "rv=%errorlevel%"
pause
exit /b %rv%
