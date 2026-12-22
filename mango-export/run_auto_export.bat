@echo off
chcp 65001 >nul
title Автовыгрузка Mango Office: период -> месячные CSV
cd /d "%~dp0"

rem === ДАТЫ ПЕРИОДА (правите при необходимости) ===
set START=2026-07-01
set END=2026-09-30
set CHUNK_DAYS=2

echo Сначала откроется план кусочков. Mango должен быть открыт на экране
echo «История вызовов». Не трогайте мышь и клавиатуру, пока скрипт работает.
echo Стоп в любой момент: мышь в угол экрана или Ctrl+C.
echo.
python mango_auto_export.py --start %START% --end %END% --chunk-days %CHUNK_DAYS%
echo.
echo === Готово (или прервано; повторный запуск продолжит с места) ===
pause
