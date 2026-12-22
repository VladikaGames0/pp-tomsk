@echo off
chcp 1251 >nul
title Калибровка координат кнопок Mango (один раз)
cd /d "%~dp0"
echo Откройте Mango на экране «История вызовов», окно разверните как обычно.
echo Дальше скрипт попросит по очереди навести мышь на поля и кнопки.
echo.
python mango_auto_export.py --calibrate
echo.
pause
