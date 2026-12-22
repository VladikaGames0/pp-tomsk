@echo off
chcp 1251 >nul
title Проверка полей дат Mango
cd /d "%~dp0"
if not exist debug mkdir debug
echo Идёт проверка полей дат (около минуты). Не трогайте мышь и клавиатуру.
echo Лог проверки: debug\probe_log.txt — пришлите его сюда целиком.
echo.
python mango_auto_export.py --probe-date > debug\probe_log.txt 2>&1
type debug\probe_log.txt
echo.
pause
