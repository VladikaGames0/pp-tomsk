@echo off
chcp 1251 >nul
title Автовыгрузка Mango Office - период в месячные CSV
cd /d "%~dp0"

rem === ДАТЫ ПЕРИОДА (правите при необходимости) ===
set START=2026-07-01
set END=2026-09-30
set CHUNK_DAYS=2

echo Mango должен быть открыт на экране «История вызовов».
echo Не трогайте мышь и клавиатуру, пока скрипт работает.
echo Стоп в любой момент: мышь в угол экрана или Ctrl+C.
echo.
python mango_auto_export.py --start %START% --end %END% --chunk-days %CHUNK_DAYS%
echo.
echo === Готово. Если работа прервалась - запустите этот файл снова, скрипт продолжит с места ===
pause
