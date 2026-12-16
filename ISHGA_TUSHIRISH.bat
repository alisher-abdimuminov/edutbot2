@echo off
chcp 65001 >nul
cd /d "%~dp0"
title SamDPI Talim sifati boti
set PY=python
where python >nul 2>nul || set PY=py
echo Kutubxonalar ornatilmoqda...
%PY% -m pip install -q -r requirements.txt
if errorlevel 1 (
  echo XATO: kutubxonalarni ornatib bolmadi. Internetni va Python ornatilganini tekshiring.
  pause
  exit /b 1
)
echo.
echo Bot ishga tushdi. Bu oynani YOPMANG. Toxtatish: Ctrl+C
echo.
%PY% bot.py
pause
