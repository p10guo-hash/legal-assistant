@echo off
chcp 65001 >nul
title JieFangYouFang Scraper
cd /d "%~dp0"
set "PY=C:\Users\maitian\.workbuddy\binaries\python\versions\3.13.12\python.exe"
if not exist "%PY%" set "PY=python"
"%PY%" "%~dp0scrape_jiefangyoufang.py"
echo.
echo ===== Finished. Press any key to close. =====
pause >nul
